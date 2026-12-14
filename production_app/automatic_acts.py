"""Automatic DESIGN characteristics for UZK from current VOM and Stage4 profiles.

Separates WHAT must be inspected (mark, length, wall thickness, frequency and
angle according to approved profile geometry) from WHETHER a weld passed.

The current UZK.xlsm supplies only planned inspected item quantities. It does
not prove an actual inspection result. This module NEVER assigns defects,
conclusion 'ГОДЕН', welders, inspection date or an evidence/protocol number.

Profile geometry uses the verified 'Профили.xlsx' and accepted Stage4 rules.
An explicit round-pipe designation supplies dimensions independently of the
standard, while matching workbook rows must agree with those dimensions.
"""
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from profiles_stage4.model import (
    normalize_profile,calculate_uzk,ProfileError,
    SUPPORTED_RULES,frequency_angle,profile_family_matches,validate_geometry,
)
from .storage import Stop,sha,safe
from .shipment_input import EXCEL_MAX,EXCEL_MIN

PROFILE_HEADINGS=(
    'Профиль','Ключ','Тип','НД','h','b','b2','s','t','D','r',
    'Источник','Дата получения','Статус','УЗК правило','Радиус R',
)
DIMENSIONS={'h':4,'b':5,'b2':6,'s':7,'t':8,'D':9,'r':10,'R':15}
PROFILE_READ_ERRORS=(Stop,OSError,BadZipFile,InvalidFileException,ParseError,XMLSyntaxError,KeyError,ValueError)
ROUND_PIPE_RULE='КРУГЛАЯ_ТРУБА_КОЛЬЦО'
ROUND_PIPE_DESIGNATION=re.compile(
    r'(?:(?:труба\s*)?[Ø⌀∅ФΦD]\s*|круглая\s+труба\s*(?:[Ø⌀∅ФΦD]\s*)?)'
    r'([0-9]+(?:[.,][0-9]+)?)\s*[×XХ*]\s*([0-9]+(?:[.,][0-9]+)?)',re.IGNORECASE)
PI=Decimal('3.141592653589793238462643383')
GEOMETRY_ORIGIN_LABELS={'REGISTRY':'Реестровый УЗК','MANUAL':'Ручной УЗК'}


def _decimal(value,what):
    try: n=Decimal(str(value))
    except Exception as exc:raise Stop('УЗК: неверное число '+what) from exc
    if not n.is_finite() or not EXCEL_MIN<=n<=EXCEL_MAX:
        raise Stop('УЗК: неверное положительное число '+what)
    return n


def _string_decimal(n):
    return format(Decimal(str(n)).normalize(),'f')


def round_pipe_dimensions(profile):
    """Parse a single, explicitly round designation, without guessing its standard."""
    match=ROUND_PIPE_DESIGNATION.fullmatch(str(profile or '').strip())
    if match:
        return tuple(Decimal(value.replace(',','.')) for value in match.groups())
    return None


def geometry_profile_key(profile):
    dimensions=round_pipe_dimensions(profile)
    return '×'.join(map(_string_decimal,dimensions)) if dimensions else normalize_profile(profile)


def _round_pipe_geometry(diameter,wall):
    diameter=_decimal(diameter,'наружного диаметра трубы')
    wall=_decimal(wall,'толщины стенки трубы')
    if 2*wall>=diameter:
        raise Stop('УЗК: противоречивые размеры круглой трубы. Наружный диаметр должен быть больше двух толщин стенки.')
    length=_multiply_lengths(PI,diameter)
    return {'status':'CALCULATED','diameter_mm':diameter,
            'rows':[{'L':length,'S':wall,'parts':['кольцевой шов']}]}


def _geometry_identity(profile):
    """All dimensions and the rule must agree, not just today's S/L result."""
    geometry=tuple(sorted((field,Decimal(str(value)))
                          for field,value in profile['geometry'].items()))
    if any(not value.is_finite() for _,value in geometry):
        raise ValueError('non-finite geometry')
    return profile['family'],profile['uzk_rule'],geometry


def _approved_rows(workbook):
    """Read only profile geometry and unambiguous user-approved rule rows."""
    if not workbook.is_file() or workbook.suffix.lower()!='.xlsx':
        raise Stop('УЗК: не найден проверенный справочник геометрии Профили.xlsx.')
    w=load_workbook(workbook,read_only=True,data_only=True,keep_links=False)
    try:
        if 'Профили' not in w.sheetnames:
            raise Stop('УЗК: в Профили.xlsx отсутствует лист «Профили».')
        sheet=w['Профили']
        data=sheet.iter_rows(values_only=True)
        headers=next(data,None)
        if headers is None or tuple(headers[:len(PROFILE_HEADINGS)])!=PROFILE_HEADINGS:
            raise Stop('УЗК: изменилась структура профилей Stage4.')
        index=defaultdict(list)
        for n,row in enumerate(data,2):
            if not row[1]:continue
            if len(row)<=15 or not isinstance(row[1],str):
                raise Stop('УЗК: некорректная строка справочника '+str(n))
            rule=ROUND_PIPE_RULE if row[2]=='Круглая труба' else row[14]
            if rule not in SUPPORTED_RULES and rule!=ROUND_PIPE_RULE:
                continue  # No accepted UZK geometry rule for this profile.
            conflict=row[13]=='КОНФЛИКТ'
            if conflict and rule!=ROUND_PIPE_RULE:
                continue
            profile={
                'key':geometry_profile_key(row[1]) if rule==ROUND_PIPE_RULE else normalize_profile(row[1]),
                'family':row[2], 'standard':row[3],
                'uzk_rule':rule,
                'geometry':{
                    field:row[col] for field,col in DIMENSIONS.items()
                    if row[col] is not None
                },
            }
            if conflict:profile['conflict']=True
            index[profile['key']].append((n,profile))
        return dict(index)
    finally:w.close()


def find_approved_geometry(cfg,*,require=False):
    """Only a verified current working or preinstalled copy is acceptable.

    No new user-facing path: accepted 'Профили.xlsx' may be next to the
    company working registry under Справочники, or inside installed
    clean-form storage. An explicit internal pin may specify a different
    approved copy. Ambiguous different matches require review.
    """
    candidates=[]
    pinned=cfg.get('profiles_workbook')
    if pinned:
        candidates=[safe(pinned)]
    else:
        if cfg.get('registry'):
            candidates.append(safe(Path(cfg['registry']).parent/
                                   'Справочники'/'Профили.xlsx'))
        if cfg.get('documents'):
            candidates.append(safe(Path(cfg['documents'])/'Профили.xlsx'))
    found=[p for p in candidates if p.is_file()]
    if not found:
        if require:
            raise Stop('УЗК: отсутствует утверждённый справочник геометрии '
                       '«Профили.xlsx» в рабочих Справочниках или во '
                       'внутреннем комплекте программы. '
                       'Справочник марок не содержит размеров профиля.',
                       geometry_source_missing=True,
                       file=str(candidates[0]) if len(candidates)==1 else None,
                       geometry_paths='; '.join(map(str,candidates)) if len(candidates)>1 else None)
        return None
    hashes={sha(p) for p in found}
    if len(hashes)!=1:
        raise Stop('УЗК: найдено несколько различных справочников '
                   '«Профили.xlsx». Выберите один проверенный источник.')
    path=found[0]
    expected=cfg.get('profiles_workbook_sha256')
    if expected and sha(path)!=expected:
        raise Stop('УЗК: контрольная сумма Профили.xlsx изменилась.')
    return path


def has_manual_geometry(row):
    return bool(row.get('uzk_geometry_overrides')) or any(row.get(key) is not None and str(row[key]).strip()
               for key in ('uzk_length_mm','uzk_thickness_mm'))


def manual_geometry_issue(row, cause, *, fields='L и S'):
    profile = str(row.get('profile') or '').strip() or 'не указан'
    standard = str(row.get('standard') or '').strip() or 'не выбран'
    return Stop(f"УЗК: марка {row['mark']}, профиль {profile}, ГОСТ / НД {standard}. {cause} "
                'Проверьте профиль и ГОСТ в «Фактических результатах» или укажите '
                'подтверждённые L и S вручную.',
                diagnostic_code='GEOMETRY', mark=row['mark'], profile=profile,
                standard=standard, geometry_fields=fields)


def geometry_workbook_issue(row,path,error):
    location=getattr(error,'diagnostic_details',{})
    path=location.get('file') or getattr(error,'filename',None) or path
    if isinstance(error,FileNotFoundError) or location.get('geometry_source_missing'):
        reason='По проверенному пути отсутствует утверждённый справочник «Профили.xlsx».'
    elif isinstance(error,PermissionError) or getattr(error,'winerror',None) in (5,32,33):
        reason='Нет доступа для чтения справочника «Профили.xlsx».'
    elif isinstance(error,(BadZipFile,InvalidFileException,ParseError,XMLSyntaxError,KeyError,ValueError)):
        reason='Справочник «Профили.xlsx» повреждён или имеет нечитаемый формат XLSX.'
    elif isinstance(error,OSError):
        reason='Windows не смогла прочитать справочник «Профили.xlsx».'
    else:
        reason=str(error)
    return Stop(f"УЗК: для марки {row['mark']} расчёт L и S остановлен. {reason}",
                diagnostic_code='GEOMETRY', mark=row['mark'],
                profile=str(row.get('profile') or '').strip() or None,
                standard=str(row.get('standard') or '').strip() or None,
                geometry_fields='L и S', file=str(path) if path else None,
                geometry_paths=location.get('geometry_paths'),
                technical_error=f'{type(error).__name__}: {error}')


def _manual_dimension(row,key,label,*,diameter=None):
    value=row.get(key)
    raw='' if value is None else str(value).strip()
    if not raw:
        raise manual_geometry_issue(row,f'Для ручных размеров отсутствует {label} (мм).',fields=label)
    numeric=re.fullmatch(r'\+?\d+(?:[.,]\d+)?',raw)
    decimal_text=raw.replace(',','.')
    if diameter is not None:
        with localcontext() as context:
            context.prec=max(context.prec,len(diameter.as_tuple().digits)+1)
            if not numeric or not 0<Decimal(decimal_text)<diameter/2:
                shown_diameter=_string_decimal(diameter).replace('.',',')
                raise Stop(f'УЗК: марка {row["mark"]}, круглая труба, D = {shown_diameter} мм, '
                           f'введено {label} = {raw} мм. Требуется 0 < 2 × {label} < D.',
                           diagnostic_code='GEOMETRY',mark=row['mark'],geometry_fields=label)
    if not numeric:
        raise Stop('УЗК: для марки '+row['mark']+' введите положительное число '+label+' в мм.')
    return _decimal(decimal_text,label+' марки '+row['mark'])


def manual_dimensions(row):
    dimensions=round_pipe_dimensions(row.get('profile'))
    return (_manual_dimension(row,'uzk_length_mm','L'),
            _manual_dimension(row,'uzk_thickness_mm','S1' if dimensions else 'S',
                              diameter=dimensions[0] if dimensions else None))


def geometry_overrides(row):
    """Read per-origin groups for a current control allocation."""
    origins=row.get('uzk_geometry_overrides') or {}
    if not isinstance(origins,dict) or origins.keys()-{'REGISTRY','MANUAL'}:
        raise manual_geometry_issue(row,'Неверно указано происхождение ручных размеров.')
    groups=origins.get(row.get('control_source','REGISTRY'),{})
    if not isinstance(groups,dict):
        raise manual_geometry_issue(row,'Неверно указаны группы ручных размеров.')
    for index,values in groups.items():
        if (not isinstance(index,str) or not re.fullmatch(r'[1-9][0-9]*',index)
                or not isinstance(values,dict) or not values
                or values.keys()-{'length_mm','thickness_mm','standalone'}
                or ('standalone' in values and values['standalone'] is not True)):
            raise manual_geometry_issue(row,'Неверно указана группа ручных размеров.')
    return groups


def standalone_geometry(row):
    if row.get('uzk_geometry_overrides') is not None:
        groups=geometry_overrides(row)
        return (groups.keys()=={'1'} and {'length_mm','thickness_mm'}<=groups['1'].keys()
                and (groups['1'].get('standalone') or
                     (not row.get('standard') and round_pipe_dimensions(row.get('profile')) is None)))
    return has_manual_geometry(row)


def requires_geometry_catalog(rows):
    return any(row.get('uzk_quantity',0) not in (0,'0') and not standalone_geometry(row)
               for row in rows)


def current_geometry_source(cfg, registry, manual):
    if not requires_geometry_catalog(registry) and not requires_geometry_catalog(manual):
        return None
    try:
        return find_approved_geometry(cfg,require=True)
    except (Stop,OSError) as exc:
        affected=next((row for row in manual if requires_geometry_catalog([row])),None)
        if affected is None:
            raise
        raise geometry_workbook_issue(affected,cfg.get('profiles_workbook'),exc) from exc


def length_multiplier(row):
    text=str(row.get('uzk_length_multiplier',1)).strip()
    if re.fullmatch(r'[0-9]+',text):
        try:
            value=int(text)
            if value>0:return value
        except ValueError:
            pass
    raise Stop('УЗК: множитель длины марки '+row['mark']+' должен быть положительным целым числом.')


def current_geometry_inputs(rows,plan):
    registry=[];manual=[]
    for row in rows:
        control=plan[row['mark']]
        count=int(row.get('uzk_manual_requested',0))
        automatic=control.get('registry_added',control['uzk_quantity'])
        assigned={**row,'uzk_quantity':automatic,'control_source':'REGISTRY'}
        if count and automatic:
            assigned.update(uzk_length_mm='',uzk_thickness_mm='')
        registry.append(assigned)
        manual.append({**row,'uzk_quantity':count,'control_source':'MANUAL'})
    return registry,manual


def calculate_current_geometry(vom,registry,manual,geometry,**kwargs):
    ordered=defaultdict(list)
    for origin,rows in (('REGISTRY',registry),('MANUAL',manual)):
        if any(row['uzk_quantity'] for row in rows):
            auto=requires_geometry_catalog(rows)
            for part in calculate_design_characteristics(
                    vom,{'marks':rows},geometry if auto else None,
                    manual_auto=origin=='MANUAL',**(kwargs if auto else {})):
                ordered[part['mark']].append({**part,'control_source':origin,'control_quantity':part['quantity']})
    return [part for mark in dict.fromkeys(str(r[0]).strip() for r in vom.rows) for part in ordered[mark]]


def apply_length_multipliers(parts,rows,*,preserve_marks=()):
    factors={row['mark']:length_multiplier(row) for row in rows}
    result=[]
    for part in parts:
        if part['mark'] in preserve_marks:
            result.append(part)
            continue
        original=part.get('base_length_mm',part['length_mm'])
        factor=factors[part['mark']]
        raw=_decimal(original,'L марки '+part['mark'])
        length=_length_text(_decimal(_multiply_lengths(raw,Decimal(factor)),'итоговая L марки '+part['mark']))
        result.append({**part,'base_length_mm':original,'length_multiplier':factor,'length_mm':length})
    return result


def _multiply_lengths(value,factor):
    with localcontext() as context:
        context.prec=max(context.prec,len(value.as_tuple().digits)+len(factor.as_tuple().digits))
        return value*factor


def _length_text(value):
    plain=format(value,'f')
    return plain.rstrip('0').rstrip('.') if '.' in plain else plain


def calculate_design_characteristics(vom,facts,profile_workbook,*,expected_sha=None,
                                     approved_rows=None,manual_auto=False,verify_source=True,
                                     project_assignments=None):
    """For every actually selected UZK mark: rows of independent S/L.

    No summation between marks. Repeated VOM rows of SAME mark are already
    aggregated into a single inspected quantity by the shared UZK system.
    The Stage4 rule calculates per-item joined portions by equal thickness,
    and this module multiplies each per-item length by the inspected count.
    """
    def source_issue(exc):
        row=next(item for item in facts.get('marks',[]) if requires_geometry_catalog([item]))
        return manual_geometry_issue(row,'Невозможно рассчитать L и S (мм). '+str(exc))

    try:
        path=safe(profile_workbook) if profile_workbook else None
        before=(sha(path) if verify_source else expected_sha) if path else None
        if expected_sha and before!=expected_sha:
            raise Stop('УЗК: справочник геометрии изменился после выбора.')
        known=approved_rows if approved_rows is not None else _approved_rows(path) if path else {}
    except (Stop,OSError,BadZipFile,InvalidFileException) as exc:
        if not manual_auto:
            raise
        raise source_issue(exc) from exc
    mark_facts={}
    for item in facts.get('marks',[]):
        mark=str(item.get('mark') or '').strip()
        if not mark or mark in mark_facts:
            raise Stop('УЗК: отсутствует/повторяется отправочная марка.')
        mark_facts[mark]=item
    expected={str(r[0]).strip() for r in vom.rows}
    if set(mark_facts)!=expected:
        raise Stop('УЗК: назначенные марки отличаются от текущей ВОМ.')
    output=[]
    for mark in dict.fromkeys(str(r[0]).strip() for r in vom.rows):
        item=mark_facts[mark]
        quantity=Decimal(str(item.get('uzk_quantity',0)))
        if quantity!=quantity.to_integral_value() or quantity<0:
            raise Stop('УЗК: неверное количество изделий по марке '+mark)
        if quantity==0:
            continue
        assigned=item.get('profile')
        overrides=geometry_overrides(item)
        if standalone_geometry(item):
            if overrides:
                dimensions=round_pipe_dimensions(assigned)
                length=_manual_dimension(overrides['1']|{'mark':mark},'length_mm','L1')
                thickness=_manual_dimension(overrides['1']|{'mark':mark},'thickness_mm','S1',
                                            diameter=dimensions[0] if dimensions else None)
            else:
                length,thickness=manual_dimensions(item)
            settings=frequency_angle(thickness)
            output.append({
                'mark':mark, 'profile':str(assigned or ''), 'quantity':int(quantity),
                'length_mm':_length_text(length), 'thickness_mm':_string_decimal(thickness),
                'segments':(), 'frequency_mhz':str(settings['frequency_mhz']),
                'angle_deg':str(settings['angle_degrees']),
                'geometry_reference':{'source':'MANUAL'},
                **({'geometry_group':1,'geometry_override':dict(overrides['1'])} if overrides else {}),
            })
            continue
        try:
            designation=(project_assignments or {}).get(mark,{}).get('profile')
            line,profile,calculated=_approved_geometry(mark,assigned,item.get('standard'),path,known,designation)
        except Stop as exc:
            if not manual_auto:
                raise
            raise manual_geometry_issue(item,'Невозможно рассчитать L и S (мм). '+str(exc)) from exc
        reference=({'path':str(path),'sha256':before,'sheet':'Профили','row':line,
                    'standard':profile['standard'],'uzk_rule':profile['uzk_rule']} if line is not None else
                   {'source':'PROJECT_CATALOG_PROFILE','designation':designation or assigned,'standard':None,
                    'uzk_rule':ROUND_PIPE_RULE})
        if line is None and 'applicable_standards' in calculated:
            reference['applicable_standards']=calculated['applicable_standards']
        groups=calculated['rows']
        if overrides.keys()-{str(i) for i in range(1,len(groups)+1)}:
            raise manual_geometry_issue(item,'Ручные размеры относятся к отсутствующей группе профиля.')
        for index,part in enumerate(groups,1):
            automatic_s=_decimal(part['S'],'S профиля '+assigned)
            one_item=_decimal(part['L'],'L профиля '+assigned)
            automatic_l=_decimal(_multiply_lengths(one_item,quantity),'L профиля '+assigned)
            override=overrides.get(str(index),{})
            values=override|{'mark':mark}
            s=(_manual_dimension(values,'thickness_mm','S'+str(index),diameter=calculated.get('diameter_mm'))
               if 'thickness_mm' in override else automatic_s)
            l=_manual_dimension(values,'length_mm','L'+str(index)) if 'length_mm' in override else automatic_l
            settings=frequency_angle(s)
            output.append({
                'mark':mark,
                'profile':str(assigned),
                'quantity':int(quantity),
                'thickness_mm':_string_decimal(s),
                'length_mm':_length_text(l),
                'segments':tuple(part['parts']),
                'frequency_mhz':str(settings['frequency_mhz']),
                'angle_deg':str(settings['angle_degrees']),
                'geometry_group':index,
                'automatic_length_mm':_length_text(automatic_l),
                'automatic_thickness_mm':_string_decimal(automatic_s),
                **({'geometry_override':dict(override)} if override else {}),
                'geometry_reference':reference,
            })
    if path and verify_source and sha(path)!=before:
        issue=Stop('УЗК: Профили.xlsx изменился во время расчёта.')
        raise source_issue(issue) if manual_auto else issue
    return output


def _round_pipe_from_designation(mark,assigned,standard,rows,dimensions,designation):
    if (not rows or designation is not None) and round_pipe_dimensions(designation)!=dimensions:
        raise Stop('УЗК: размеры круглой трубы '+assigned+' для марки '+mark+
                   ' не подтверждены однозначным обозначением в справочнике марок объекта.')
    if any(row.get('conflict') for _,row in rows):
        raise Stop('УЗК: конфликт геометрии круглой трубы '+assigned+' (марка '+mark+') в Профили.xlsx.')
    candidates=[(line,row) for line,row in rows if row['family']=='Круглая труба']
    if rows and not candidates:
        raise Stop('УЗК: для марки '+mark+' профиль '+assigned+' не имеет подтверждённой геометрии круглой трубы.')
    for line,row in candidates:
        try:
            checked=validate_geometry(row['family'],row['geometry'])
        except ProfileError as exc:
            raise Stop('УЗК: неверная геометрия '+assigned+' в Профили.xlsx, строка '+str(line)+': '+str(exc)+'.') from exc
        if dimensions!=tuple(Decimal(str(checked[field])) for field in ('D','s')):
            raise Stop('УЗК: размеры круглой трубы '+assigned+' (марка '+mark+
                       ') противоречат размерам в Профили.xlsx, строка '+str(line)+'.')
    calculated=_round_pipe_geometry(*dimensions)
    if standard:
        for line,row in candidates:
            if row['standard']==standard:
                return line,row,calculated
        raise Stop('УЗК: для марки '+mark+' не подтверждён указанный ГОСТ «'+standard+'».')
    if candidates:
        calculated['applicable_standards']=tuple(dict.fromkeys(
            row['standard'] for _,row in candidates if row['standard']))
    return None,None,calculated


def _approved_geometry(mark, assigned, standard, path, known, designation=None):
    if path is None:
        raise Stop('УЗК: для марки '+mark+' укажите L и S вручную или выберите профиль из Профили.xlsx.')
    if not isinstance(assigned,str) or not assigned.strip():
        raise Stop('УЗК: у выбранной марки '+mark+' не указан профиль в справочнике проекта.')
    dimensions=round_pipe_dimensions(assigned)
    profile_key=geometry_profile_key(assigned)
    rows=known.get(profile_key,[])
    standard=str(standard or '').strip()
    if dimensions:
        return _round_pipe_from_designation(mark,assigned,standard,rows,dimensions,designation)
    candidates=[(line,p) for line,p in rows
                if not p.get('conflict') and profile_family_matches(assigned,p['family'])]
    # Stage4 accepted channel alias: [16П => 16П, but ONLY when its
    # profile is the unique unambiguous channel identity.
    if not candidates and profile_key.startswith('['):
        alt=known.get(profile_key[1:],[])
        if alt and all(p['family']=='Швеллер' for _,p in alt):
            candidates=alt
    if standard:
        candidates=[(line,p) for line,p in candidates if p['standard']==standard]
        # Repeated rows may collapse only when all dimensions, family and rule agree.
        if len(candidates)>1:
            lines=', '.join(str(line) for line,_ in candidates)
            try:identities={_geometry_identity(p) for _,p in candidates}
            except (ValueError,ArithmeticError,TypeError) as exc:
                raise Stop('УЗК: неверная геометрия в Профили.xlsx, строки '+lines+'.') from exc
            if len(identities)!=1:
                raise Stop('УЗК: неоднозначная геометрия марки '+mark+
                           ', профиль '+assigned+', ГОСТ «'+standard+'». '
                           'Профили.xlsx, строки '+lines+
                           ': отличаются размеры, тип или правило расчёта. '
                           'Требуется однозначный утверждённый источник.')
            candidates=candidates[:1]
    if len(candidates)!=1:
        if len(candidates)>1 and not standard:
            raise Stop('Для марки '+mark+' выберите ГОСТ в столбце ГОСТ / НД.')
        raise Stop('УЗК: для марки '+mark+' профиль '+assigned+
                   ' не имеет единственной подтверждённой геометрии. '
                   'Найдено вариантов: '+str(len(candidates))+'.')
    line,profile=candidates[0]
    if not str(profile['standard'] or '').strip():
        raise Stop('УЗК: не определён применимый ГОСТ / НД для марки '+mark+'.')
    try:
        if profile['uzk_rule']==ROUND_PIPE_RULE:
            checked=validate_geometry(profile['family'],profile['geometry'])
            workbook_dimensions=tuple(Decimal(str(checked[field])) for field in ('D','s'))
            calculated=_round_pipe_geometry(*workbook_dimensions)
        else:
            calculated=calculate_uzk({'status':'FOUND','profile':profile},exact_lengths=True)
    except ProfileError as exc:
        raise Stop('УЗК: неверная геометрия '+assigned+
                   ' в Профили.xlsx, строка '+str(line)+': '+str(exc)) from exc
    if calculated['status']!='CALCULATED':
        raise Stop('УЗК: у '+assigned+' отсутствует принятое правило.')
    return line,profile,calculated


def profile_standards(path,assigned):
    known=_approved_rows(Path(path));key=geometry_profile_key(assigned)
    explicit_round=round_pipe_dimensions(assigned) is not None
    found=[(line,p) for line,p in known.get(key,[]) if not p.get('conflict')
           and profile_family_matches(assigned,p['family'])
           and (not explicit_round or p['family']=='Круглая труба')]
    if not found and key.startswith('['):
        found=[x for x in known.get(key[1:],[]) if x[1]['family']=='Швеллер']
    return list(dict.fromkeys(p['standard'] for _,p in found))


def format_uzk_length(length):
    value=Decimal(str(length).replace(',','.'))
    with localcontext() as context:
        context.prec=max(context.prec,value.adjusted()+4)
        return format(value.quantize(Decimal('.01'),rounding=ROUND_HALF_UP),'f').replace('.',',')


def require_release_geometry_standards(facts,*,training):
    if training:
        return
    for part in facts.get('uzk_design',()):
        reference=part.get('geometry_reference',{})
        options=reference.get('applicable_standards')
        if options is not None and len(options)!=1 and not reference.get('standard'):
            reason=('Подтвердите ГОСТ / НД из вариантов: '+', '.join(options)+'.' if options
                    else 'В утверждённой строке профиля отсутствует ГОСТ / НД.')
            raise Stop(f"УЗК: для выпуска по марке {part['mark']} ({part['profile']}) требуется ГОСТ / НД. "
                       f"{reason} Откройте «Фактические результаты».",
                       diagnostic_code='GEOMETRY',mark=part['mark'],profile=part['profile'])


def joint_dimensions(length,thickness):
    return f"L={format_uzk_length(length)}х{thickness.replace('.',',')} мм"


def joint_text(record):
    """Descriptive geometry for a report, independent of the control result."""
    dimensions=joint_dimensions(record['length_mm'],record['thickness_mm'])
    if record['geometry_reference'].get('source')=='MANUAL':
        return dimensions
    return ('Профиль '+record['profile']+'; '+
            '/'.join(record['segments'])+
            '; '+dimensions)


def valid_control_group(record):
    """Validate internal provenance and group size for continuation rows."""
    count=record.get('control_quantity')
    quantity=record.get('quantity')
    return (record.get('control_source') in ('MANUAL','REGISTRY')
            and type(count) is int and type(quantity) is int and 0<count<=quantity)


def ordered_vik_names(vom):
    """Only current visible VOM, exact mark spelling and order."""
    return tuple(dict.fromkeys(str(row[0]).strip() for row in vom.rows))
