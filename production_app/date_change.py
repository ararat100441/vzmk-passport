"""Correct the date of a verifiable issued package through coordinated accounting."""
import re
from datetime import date,datetime
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from uuid import uuid4
from zipfile import ZipFile

from . import model
from .storage import Stop,digest,local_root,pins,read,safe,save,sha


def checked_day(value,current):
    try:proposed=date.fromisoformat(value)
    except (TypeError,ValueError) as exc:
        raise Stop('Укажите действительную новую дату паспорта.') from exc
    if not 2000<=proposed.year<=2099 or proposed==current:
        raise Stop('Укажите другую дату паспорта в пределах 2000–2099 годов.')
    return proposed


def plan(cfg,project,number,new_date):
    from passport_app.excel import load_book
    from . import core
    from .amendment import checked_shipment
    from .catalog_ledger import validate_stock
    from .project_visibility import ensure_open
    from .registry_dates import row_dates
    from .shared_uzk import find_shared_uzk
    from .print_pdf import ordered_sources

    registry,_,_=model.validate_paths(cfg)
    core.training_guard(cfg);ensure_open(cfg,project)
    if core.pending(registry):raise Stop('Сначала завершите незавершённую операцию.')
    reg=model.read_registry(registry)
    profile=model.profile(cfg,project)
    previous,documents,vom,facts,quantities,sources,release_pins=checked_shipment(
        cfg,project,number,profile,reg,for_date=True)
    [entry]=[e for e in reg.projects[project] if e['number']==number]
    book=load_book(registry,values=True)
    try: dates=row_dates(book,reg,entry['row'])
    finally:book.close()
    old=date.fromisoformat(dates['date'])
    proposed=checked_day(new_date,old)
    if proposed<date.fromisoformat(dates['start_date']):
        raise Stop('Новая дата раньше начала изготовления.')
    if any(facts.get(k)!=v for k,v in dates.items()):
        raise Stop('Даты исходного выпуска в ISSUE.json и реестре не совпали.')
    target=safe(previous.with_name(model.filename(number)+' от '+proposed.strftime('%d.%m.%Y')))
    if target.exists():raise Stop('Папка с новой датой уже существует.')
    catalog=safe(profile['catalog']);uzk=find_shared_uzk(cfg,require=True)
    if len({registry,catalog,uzk})!=3:raise Stop('Учётные файлы должны быть разными.')
    if cfg.get('training') and any(not p.is_relative_to(registry.parent) for p in (catalog,uzk,previous)):
        raise Stop('Учебная корректировка допускается только на копиях внутри учебной папки.')
    issue=read(previous/'ISSUE.json')
    verified=(number,previous/vom.path.name,vom.path)
    checked=validate_stock(catalog,project,number,{},reg.projects[project],
                           original_quantities=quantities,final_quantities=quantities,
                           verified_appendix=verified if verified[1]!=verified[2] else None)
    changed=sorted(name for name in (documents.keys()|sources.keys())-{'ISSUE.json'}
                   if documents.get(name)!=issue['files'].get(name))
    pdf=previous.name+'.pdf'
    if pdf not in issue['files']:raise Stop('В исходном выпуске нет подтверждённого итогового PDF.')
    outputs=[]
    prefix=model.filename(number)+' - '
    for name,source in sources.items():
        if name==pdf:continue
        if not name.startswith(prefix):raise Stop('Неизвестное имя выпущенного документа: '+name)
        outputs.append({'role':Path(name).stem[len(prefix):],'path':str(source)})
    uzk_required=any(int(row['uzk_quantity']) for row in facts['marks'])
    outputs=ordered_sources(outputs,uzk_required=uzk_required)
    history={h['source']:h['sha256'] for h in checked['history'] if h.get('source')}
    hashes=pins([registry,catalog,uzk,*release_pins,*[previous/name for name in documents],*sources.values(),*history])
    if (hashes[str(registry)]!=reg.digest or
            any(hashes[str(previous/name)]!=h for name,h in documents.items()) or
            any(hashes[str(p)]!=issue['files'].get(name) for name,p in sources.items()) or
            any(hashes[p]!=h for p,h in release_pins.items()) or
            any(hashes[p]!=h for p,h in history.items())):
        raise Stop('Данные исходного выпуска изменились во время чтения.')
    new_dates=recalculate_registry_dates(registry,reg,entry['row'],proposed,dates)
    new_facts={**facts,**new_dates}
    if 'shipment_date' in facts:new_facts['shipment_date']=proposed.isoformat()
    token=uuid4().hex
    run=local_root()/'jobs'/token;run.mkdir(parents=True,exist_ok=False)
    d={'schema':'VZMK_PRODUCTION_PLAN_1','id':token,'run':str(run),'cfg':cfg,
       'project':project,'number':number,'new':False,'facts':new_facts,'date':proposed.isoformat(),
       'registry':str(registry),'target':str(target),'vom':str(vom.path),'fingerprints':hashes,
       'marks':len(vom.rows),'quantity':str(vom.quantity),'mass_kg':str(vom.mass),'area_m2':str(vom.area),
       'accounting':{'catalog':str(catalog),'uzk':str(uzk),'quantities':{},'controls':{},'refunds':{},
                     'final_quantities':quantities,'history_fingerprints':history},
       'amendment':{'documents':documents,'quantities':quantities},'uzk_required':uzk_required,
       'date_change':{'old_date':old.isoformat(),'old_dates':dates,'previous_target':str(previous),
                      'outputs':outputs,'changed_documents':changed,'release_journals':release_pins}}
    d['seal']=digest(d);save(run/'plan.json',d)
    return {'status':'PASS','plan':str(run/'plan.json'),'data':d}


CONTROL_DATES=(('vik_date','ВИК'),('uzk_date','УЗК'),('akz_date','АКЗ'))


def changed_controls(plan):
    old=plan['date_change']['old_dates']
    return [(key,label) for key,label in CONTROL_DATES if old[key]!=plan['facts'][key]]


def require_owner_confirmation(plan,confirmation):
    if confirmation.get('approved') is not True:
        raise Stop('Нет подтверждения изменения даты паспорта.')
    if plan['date_change'].get('changed_documents') and confirmation.get('replace_edited_documents') is not True:
        raise Stop('Подтвердите создание нового комплекта без ручных правок.')
    if changed_controls(plan) and confirmation.get('confirmed_control_dates') is not True:
        raise Stop('Подтвердите достоверность новых дат фактического контроля.')


def _heading_date_span(text,number,old):
    matches=list(re.finditer(r'(№\s*'+re.escape(number)+r'\s+от\s+)'+re.escape(old)+r'(?!\d)',text))
    if len(matches)!=1:raise Stop('Не найдено единственное поле даты паспорта в заголовке.')
    return matches[0].end(1),matches[0].end()


def changed_heading(text,number,old,new):
    start,end=_heading_date_span(text,number,old)
    return text[:start]+new+text[end:]


def _date_text(element,start,replacement):
    from docx.oxml.ns import qn
    cursor=0;end=start+len(replacement)
    for node in element.iter(qn('w:t')):
        text=node.text or ''
        stop=cursor+len(text)
        low=max(cursor,start);high=min(stop,end)
        if low<high:node.text=text[:low-cursor]+replacement[low-start:high-start]+text[high-cursor:]
        cursor=stop
    if cursor<end:raise Stop('Неполное поле даты Word.')


def _tagged_date(doc,tag,old,new):
    from docx.oxml.ns import qn
    from .highlighted_reference import _plain
    count=0
    for node in doc.element.body.iter(qn('w:sdt')):
        key=node.find(qn('w:sdtPr')+'/'+qn('w:tag'))
        if key is None or key.get(qn('w:val'))!=tag:continue
        content=node.find(qn('w:sdtContent'))
        if content is None or _plain(content).strip()!=old:
            raise Stop('Не подтверждена исходная дата в поле '+tag+'.')
        _date_text(content,_plain(content).index(old),new)
        picker=node.find(qn('w:sdtPr')+'/'+qn('w:date'))
        if picker is not None and picker.get(qn('w:fullDate')):
            stamp=picker.get(qn('w:fullDate'))
            old_iso=datetime.strptime(old,'%d.%m.%Y').date().isoformat()
            if stamp[:10]!=old_iso:raise Stop('Не совпала сохранённая дата поля '+tag+'.')
            picker.set(qn('w:fullDate'),datetime.strptime(new,'%d.%m.%Y').date().isoformat()+stamp[10:])
        count+=1
    return count


def _replace_date_fields(element,pattern,old,new):
    from .highlighted_reference import _plain
    matches=list(re.finditer(pattern,_plain(element)))
    for match in matches:
        if match['day']!=old:raise Stop('Не совпала дата в выпущенной форме: '+match[0]+'.')
        _date_text(element,match.start('day'),new)
    return len(matches)


def _quality_references(paragraph,number,dates):
    kind={'vik_date':r'Акт ВИК','uzk_date':r'Акт УЗК',
          'akz_date':r'Сертификат качества (?:антикоррозийной обработки|АКЗ)'}
    counter={}
    for key,(old,new) in dates.items():
        if key not in kind:continue
        suffix={'vik_date':r'(?:-1)?','uzk_date':'',
                'akz_date':r'(?:-[1-3]| \(вариант [1-3]\))?'}[key]
        pattern=(kind[key]+r' №\s*'+re.escape(number)+suffix+
                 r'\s+от\s+(?P<day>\d{2}\.\d{2}\.20\d{2})(?!\d)')
        counter[key]=_replace_date_fields(paragraph,pattern,old,new)
    return counter


def _word(source,target,role,number,dates):
    from docx import Document
    from docx.oxml.ns import qn
    from .highlighted_reference import (_save_preserving_parts,_plain,_phosphorit_uzk_layout,
                                        supports_uzk_first,supports_vik_first)
    from .office import UZK_SUMMARY_TITLE
    from .quality_from_first import _one_highlighted_cell,EXACT_DATE
    doc=Document(source)
    old,new=dates['date']
    vik=role=='vik' and supports_vik_first(source)
    uzk=role=='uzk' and supports_uzk_first(source)
    exact_quality=role=='quality' and len(doc.tables)>=2 and len(doc.tables[0].rows)>=54
    found_end=_tagged_date(doc,'END_DATE',old,new)
    known={'quality':'Документ о качестве','uzk':UZK_SUMMARY_TITLE,'vik':'Акты визуального и измерительного контроля'}
    first=doc.paragraphs[0] if doc.paragraphs else None
    standard=first is not None and first.text.startswith(known[role]+' № ')
    if exact_quality:
        number_run=_one_highlighted_cell(doc.tables[0],1,9,re.escape(number))
        if number_run.text.strip()!=number:raise Stop('Номер документа о качестве не совпал.')
        for table,row,column in ((doc.tables[0],18,8),(doc.tables[1],4,0)):
            run=_one_highlighted_cell(table,row,column,EXACT_DATE)
            if run.text.strip()!=old:raise Stop('Дата документа о качестве не совпала с исходным выпуском.')
            run.text=run.text.replace(old,new,1)
        for row in (50,53):
            p=doc.tables[0].rows[row].cells[0].paragraphs[0]._p
            refs=_quality_references(p,number,dates)
            if (refs.get('vik_date')!=2 or not refs.get('akz_date') or
                    ('Акт УЗК №' in _plain(p) and refs.get('uzk_date')!=1)):
                raise Stop('Не подтверждены даты ссылок на акты в документе о качестве.')
    elif standard and not found_end:
        start,_=_heading_date_span(first.text,number,old)
        _date_text(first._p,start,new)
    elif not (found_end or vik or uzk or standard):
        raise Stop('Не подтверждена структура дат в форме '+role+'.')
    if role=='quality' and not exact_quality:
        for p in doc.element.body.iter(qn('w:p')):
            _quality_references(p,number,dates)
    for key,(previous,updated) in dates.items():
        if key=='date' or previous==updated:continue
        count=_tagged_date(doc,key.upper(),previous,updated)
        if vik and key=='vik_date' and count!=2:
            raise Stop('Не подтверждены обе даты ВИК.')
        if uzk and key=='uzk_date':
            heading,=[p for p in doc.paragraphs if p.text.startswith('Акт № ') and ' от ' in p.text]
            start,_=_heading_date_span(heading.text,number,previous)
            _date_text(heading._p,start,updated)
            for row in doc.tables[0].rows[4 if _phosphorit_uzk_layout(doc) else 5:]:
                cell=row.cells[4]._tc
                text=_plain(cell)
                if text.strip()!=previous:raise Stop('Не подтверждена дата строки акта УЗК.')
                _date_text(cell,text.index(previous),updated)
        elif key==role+'_date' and not count:
            label={'vik':'ВИК','uzk':'УЗК'}[role]
            pattern=r'^'+label+r':\s*(?P<day>\d{2}\.\d{2}\.20\d{2})\s*$'
            if sum(_replace_date_fields(p,pattern,previous,updated)
                   for p in doc.element.body.iter(qn('w:p')))!=1:
                raise Stop('Не найдено единственное поле даты '+label+'.')
    if (vik or uzk) and all(a==b for key,(a,b) in dates.items() if key!='date') and not found_end:
        copyfile(source,target);return
    _save_preserving_parts(doc,source,target)


def _xlsx_text(source,target,coordinate,update):
    from lxml import etree
    x='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    with ZipFile(source) as original:
        [part]=[n for n in original.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',n)]
        sheet=etree.fromstring(original.read(part))
        [cell]=[c for c in sheet.iter(x+'c') if c.get('r')==coordinate]
        if cell.get('t')=='s':
            index=cell.findtext(x+'v')
            if sum(c.get('t')=='s' and c.findtext(x+'v')==index for c in sheet.iter(x+'c'))!=1:
                raise Stop('Заголовок Приложения №1 используется в нескольких ячейках.')
            part='xl/sharedStrings.xml'
            root=etree.fromstring(original.read(part))
            element=root.findall(x+'si')[int(index)]
        elif cell.get('t')=='inlineStr':
            root=sheet;element=cell.find(x+'is')
        else:raise Stop('Не определена текстовая шапка '+source.name+'.')
        [node]=list(element.iter(x+'t'))
        node.text=update(node.text)
        with ZipFile(target,'x') as copy:
            for item in original.infolist():
                copy.writestr(item,etree.tostring(root) if item.filename==part else original.read(item.filename))


def _appendix(source,target,number,old_date,new_date,object_name):
    from passport_app.appendix import inspect_template
    from openpyxl import load_workbook
    layout,header,_=inspect_template(source,SimpleNamespace(
        first_number=number,first_date=old_date,object_name=object_name))
    _xlsx_text(source,target,header,lambda text:changed_heading(
        text,number,old_date.strftime('%d.%m.%Y'),new_date.strftime('%d.%m.%Y')))
    inspect_template(target,SimpleNamespace(first_number=number,first_date=new_date,object_name=object_name))
    before=load_workbook(source,read_only=True);after=load_workbook(target,read_only=True)
    try:
        for left,right in zip(before[layout.sheet].iter_rows(),after[layout.sheet].iter_rows(),strict=True):
            for a,b in zip(left,right,strict=True):
                if a.value!=b.value and getattr(a,'coordinate',None)!=header:
                    raise Stop('Изменилась посторонняя ячейка Приложения №1.')
    finally:before.close();after.close()


def _akz_numeric(source,target,number,old,new,coats):
    from passport_app.excel import excel_session,open_excel,load_book
    copyfile(source,target)
    with excel_session() as app:
        book=open_excel(app,target)
        try:
            sheet=book.Worksheets(1)
            cell=sheet.Range('H4')
            epoch=date(1904,1,1) if book.Date1904 else date(1899,12,30)
            if str(sheet.Range('E4').Value2).strip()!=number+' от' or cell.HasFormula or cell.Value2!=(old-epoch).days:
                raise Stop('АКЗ: номер или дата исходного акта не совпали.')
            cell.Value2=(new-epoch).days
            app.CalculateFullRebuild()
            book.Save()
        finally:
            cell=sheet=None
            book.Close(SaveChanges=False)
    columns={1:('E',),2:('E','I'),3:('E','H','J')}[coats]
    derived={'H4','I8','D49',*(col+row for col in columns for row in ('22','30'))}
    before=load_book(source,values=True);after=load_book(target,values=True)
    try:
        for a,b in zip(before.worksheets[0].rows,after.worksheets[0].rows,strict=True):
            for ca,cb in zip(a,b,strict=True):
                if ca.value!=cb.value and getattr(ca,'coordinate',None) not in derived:
                    raise Stop('АКЗ: изменилась независимая ячейка '+str(ca.coordinate)+'.')
        if after.worksheets[0]['H4'].value.date()!=new:
            raise Stop('АКЗ: не подтверждена пересчитанная дата акта.')
    finally:before.close();after.close()


def _akz(source,target,role,number,old,new):
    from .akz_from_first import TITLE,act_number,is_first_akz,reference_coats
    actual=act_number(number,int(role[-1]))
    if role.startswith('akz_appendix'):
        def heading(text):
            title=TITLE.fullmatch(text)
            if title and title.group(1)==title.group(2)==actual:
                return changed_heading(text,actual,old,new)
            if text.startswith('Приложение к АКЗ № '):return changed_heading(text,number,old,new)
            raise Stop('АКЗ: не подтверждена шапка приложения.')
        _xlsx_text(source,target,'A1',heading)
    elif is_first_akz(source):
        _akz_numeric(source,target,actual,datetime.strptime(old,'%d.%m.%Y').date(),
                     datetime.strptime(new,'%d.%m.%Y').date(),reference_coats(source))
    else:
        def heading(text):
            if not text.startswith('Акт АКЗ № '):raise Stop('АКЗ: не подтверждена шапка акта.')
            return changed_heading(text,number,old,new)
        _xlsx_text(source,target,'A1',heading)


def prepare_documents(d,outputs,object_name):
    correction=d['date_change']
    old=date.fromisoformat(correction['old_date']);new=date.fromisoformat(d['date'])
    dates={key:tuple(date.fromisoformat(value).strftime('%d.%m.%Y') for value in (before,d['facts'][key]))
           for key,before in correction['old_dates'].items() if key!='start_date'}
    result=[]
    for item in correction['outputs']:
        role=item['role'];source=Path(item['path']);target=outputs/source.name
        with ZipFile(source) as package:
            if any(name.startswith('_xmlsignatures/') for name in package.namelist()):
                raise Stop('Выпущенный документ содержит цифровую подпись: '+source.name)
        if role=='appendix':
            _appendix(source,target,d['number'],old,new,object_name)
        elif source.suffix=='.docx':
            _word(source,target,role,d['number'],dates)
        elif role.startswith('akz') and dates['akz_date'][0]!=dates['akz_date'][1]:
            _akz(source,target,role,d['number'],*dates['akz_date'])
        else:copyfile(source,target)
        result.append({'role':role,'path':str(target)})
    return result


def write_registry_date(excel,book,registry,row,new_day):
    from .registry_dates import MAP
    columns=model.columns(registry);sheet=book.Worksheets(registry.sheet)
    control=[sheet.Cells(row,columns[k]) for k in ('START_DATE','VIK_DATE','UZK_DATE','AKZ_DATE')]
    independent=[cell.Value2 for cell in control]
    cell=sheet.Cells(row,columns[MAP['date']])
    if cell.HasFormula:raise Stop('Дата паспорта в реестре задана формулой.')
    epoch=date(1904,1,1) if book.Date1904 else date(1899,12,30)
    cell.Value2=(date.fromisoformat(new_day)-epoch).days
    excel.CalculateFullRebuild()
    if control[0].Value2!=independent[0]:raise Stop('Изменилась дата начала изготовления.')
    if any(item.Value2!=original and not item.HasFormula for item,original in zip(control[1:],independent[1:])):
        raise Stop('Изменилась независимая дата реестра.')


def recalculate_registry_dates(source,registry,row,proposed,before):
    from passport_app.excel import excel_session,open_excel,load_book
    from .registry_dates import row_dates
    with TemporaryDirectory(prefix='vzmk-passport-date-') as tmp:
        candidate=Path(tmp)/'registry.xlsx'
        copyfile(source,candidate)
        if sha(candidate)!=registry.digest:raise Stop('Реестр изменился до пересчёта дат.')
        with excel_session() as app:
            book=open_excel(app,candidate)
            try:
                write_registry_date(app,book,registry,row,proposed.isoformat())
                book.Save()
            finally:book.Close(SaveChanges=False)
        b=load_book(candidate,values=True)
        try:dates=row_dates(b,registry,row)
        finally:b.close()
    if sha(source)!=registry.digest:raise Stop('Реестр изменился во время пересчёта дат.')
    if dates['start_date']!=before['start_date'] or dates['date']!=proposed.isoformat():
        raise Stop('Не подтверждены даты начала изготовления и паспорта.')
    return dates


def catalog_candidate(d,source,target,appendix):
    from openpyxl import load_workbook
    from .catalog_ledger import META,metadata,validate_stock,write_metadata
    from .storage import sha
    counts=d['amendment']['quantities']
    trusted=Path(d['vom'])
    published=Path(d['date_change']['previous_target'])/trusted.name
    checked=validate_stock(source,d['project'],d['number'],{},model.read_registry(d['registry']).projects[d['project']],
                           original_quantities=counts,final_quantities=counts,
                           verified_appendix=(d['number'],published,trusted) if published!=trusted else None)
    book=load_workbook(source)
    try:
        history=metadata(book)
        [index]=[i for i,h in enumerate(history['history']) if h['number']==d['number']]
        entry=history['history'][index]
        if entry['date']!=d['date_change']['old_date']:raise Stop('Изменилась дата в истории справочника.')
        entry.update(date=d['date'],source=str(Path(d['target'])/Path(appendix).name),sha256=sha(appendix))
        book.worksheets[0].cell(1,index+6,
            'Паспорт '+d['number']+' от '+date.fromisoformat(d['date']).strftime('%d.%m.%Y'))
        write_metadata(book[META],history)
        book.save(target)
    finally:book.close()
    return {'history_binding_updates':[],'stock_warnings':checked.get('stock_warnings',[])}
