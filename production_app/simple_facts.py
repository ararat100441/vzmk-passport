"""RC3 small facts screen: preserve draft inputs without issuing a passport.

Only mark/profile/AKZ/UZK quantity and currently measured climate ranges are
visible. Back is always allowed, even when fields are incomplete. A subsequent
Draft preparation can consume partial saved inputs without certifying them.
Official issue still independently validates facts, protocols and forms;
never assert VIK/UZK/AKZ 'ГОДЕН' from VOM or registry quantities.
"""
from copy import deepcopy
from pathlib import Path

from .storage import Stop
from .measurement_ranges import interval_inputs, measurements_from_ranges,verify_midrange_provenance


def save_screen_draft(previous, project, number, training, visible_marks,
                      hidden_by_mark, climate_drafts):
    """Retain all existing certified source data, but never certify new data."""
    previous=deepcopy(previous or {})
    if not isinstance(visible_marks,list):
        raise Stop('Некорректные строки ВОМ в окне.')
    seen=set()
    rows=[]
    previous_marks={str(r['mark']):r for r in previous.get('marks',[])}
    for item in visible_marks:
        if not isinstance(item,dict):
            raise Stop('Неизвестная строка ВОМ.')
        mark=str(item.get('mark','')).strip()
        if not mark or mark in seen:
            raise Stop('В окне дублируется или отсутствует марка.')
        seen.add(mark)
        old=previous_marks.get(mark,{})
        hidden=hidden_by_mark.get(mark,{})
        # Keep only known prior facts plus currently visible values; a
        # disappearing column must never create a positive verdict.
        row={
            **old,
            **hidden,
            'mark':mark,
            'profile':str(item.get('profile') or '').strip(),
            'akz':item.get('akz',''),
            'uzk_quantity':item.get('uzk_quantity',0),
            'standard':str(item.get('standard',old.get('standard')) or '').strip(),
        }
        for field in ('uzk_length_mm','uzk_thickness_mm'):
            if field in item:
                row[field]=str(item[field] or '').strip()
        if 'uzk_geometry_overrides' in item:
            row['uzk_geometry_overrides']=deepcopy(item['uzk_geometry_overrides'])
        if 'uzk_length_multiplier' in item:
            row['uzk_length_multiplier']=item['uzk_length_multiplier']
        if 'uzk_manual_requested' in item:
            row['uzk_manual_requested']=item['uzk_manual_requested']
        rows.append(row)
    draft={
        **previous,
        'project':str(project),
        'number':str(number),
        'kind':'TRAINING' if training else 'ACTUAL',
        'auto_registry_dates':True,
        'no_responsible_input':True,
        'responsible':'',
        'simple_ui':True,
        'marks':rows,
        'akz_drafts':deepcopy(climate_drafts),
    }
    # The operator must explicitly approve final documents AFTER PDF
    # preview, not upon using Back. Draft cannot authorize anything.
    draft['confirmed']=False
    draft['authorized']=False
    draft['forms_approved']=False
    draft.pop('documents_reviewed',None)
    for climate in previous.get('climates',[]):
        if climate.get('calculation_samples'):
            draft.setdefault('akz_preview',{}).setdefault(str(climate['variant']),
                                                           climate['calculation_samples'])
    draft['climates']=[]
    return draft


def prepare_for_check(saved):
    """Validate supplied current ranges for actually assigned AKZ only.

    No writes; the returned facts may still lack genuinely performed
    inspections. Independent core validation must reject those gaps.
    """
    if not isinstance(saved,dict) or not saved.get('simple_ui'):
        return deepcopy(saved)
    data=deepcopy(saved)
    variants=set()
    for row in data.get('marks',[]):
        raw=row.get('akz')
        if raw is None or isinstance(raw,str) and not raw.strip():
            row['akz']=None
        else:
            if isinstance(raw,bool) or str(raw).strip() not in ('0','1','2','3'):
                raise Stop('Марке '+str(row['mark'])+
                           ' назначен некорректный № АКЗ. Допустимы 0–3 '
                           'или пустое поле.')
            row['akz']=int(raw)
            variants.add(row['akz'])
    from .draft_values import interval_fields,numeric_bounds,sample_scope

    previews=data.pop('akz_preview',{})
    prior={row['variant']:row for row in data.get('climates',[]) if 'calculation_samples' in row}
    retained={row['variant']:row for row in data.pop('akz_retained_climates',[])
              if row.get('measurement_intervals')}
    drafts=data.get('akz_drafts') or {}
    climates=[]
    for number in sorted(variants):
        inputs=drafts.get(str(number))
        archived=retained.get(number)
        if not isinstance(inputs,dict) and not archived:
            raise Stop('Не введён климат АКЗ №'+str(number)+
                       '. Откройте «Фактические результаты».')
        if archived:
            verify_midrange_provenance(archived)
            if isinstance(inputs,dict):
                original=interval_fields(interval_inputs(archived['measurement_intervals']))
                submitted={key:pair for key,pair in interval_fields(inputs).items()
                           if any(str(pair.get(edge) or '').strip() for edge in ('min','max'))}
                if (submitted.keys()!=original.keys() or
                        any(numeric_bounds(key,submitted[key])[2]!=numeric_bounds(key,pair)[2]
                            for key,pair in original.items())):
                    raise Stop('АКЗ №'+str(number)+': нельзя менять сохранённые диапазоны при корректировке отгрузки.')
            climate=deepcopy(archived)
        else:
            coats=inputs.get('coats')
            if type(coats) is not int or coats not in (1,2,3):
                raise Stop('Не определён утверждённый 1/2/3-слойный формат '
                           'АКЗ №'+str(number)+'.')
            scope=sample_scope(data.get('project'),data.get('number'),number)
            previous=previews.get(str(number)) or prior.get(number,{}).get('calculation_samples')
            climate=measurements_from_ranges(number,inputs,coats=coats,sample_scope=scope,previous=previous)
        # Paint type comes from the CURRENT project's catalogue, never
        # hidden first-passport findings. Do not make up missing paint.
        colors=sorted({
            str(row.get('paint') or '').strip()
            for row in data['marks']
            if row['akz']==number and str(row.get('paint') or '').strip()
        })
        climate['material']=', '.join(colors)
        # Preserve an explicitly confirmed/current AKZ source from an
        # earlier entered session; never synthesize protocol filenames.
        specific=[
            proof for proof in (data.get('akz_proofs') or {}).get(str(number),[])
            if proof.get('role')=='AKZ' and proof.get('variant')==number
        ]
        climate['basis']='; '.join(
            Path(proof['path']).name for proof in specific
        )
        details=inputs.get('layer_details') if inputs else None
        if details:
            climate['layer_details']=deepcopy(details)
        climates.append(climate)
    data['climates']=climates
    return data
