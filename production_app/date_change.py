"""Correct the date of a verifiable issued package through coordinated accounting."""
import re
from datetime import date,datetime
from pathlib import Path
from shutil import copyfile
from types import SimpleNamespace
from uuid import uuid4
from zipfile import ZipFile

from . import model
from .storage import Stop,digest,local_root,pins,read,safe,save


def checked_day(value,current,*,keep_number=False):
    try:proposed=date.fromisoformat(value)
    except (TypeError,ValueError) as exc:
        raise Stop('Укажите действительную новую дату паспорта.') from exc
    if not 2000<=proposed.year<=2099 or proposed==current:
        raise Stop('Укажите другую дату паспорта в пределах 2000–2099 годов.')
    if proposed.year!=current.year and keep_number is not True:
        raise Stop('Переход на другой календарный год требует решения владельца о сохранении номера.')
    return proposed


def plan(cfg,project,number,new_date,keep_number=False):
    from passport_app.excel import load_book
    from . import core
    from .amendment import original_shipment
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
    previous,documents,vom,facts,quantities=original_shipment(cfg,project,number,profile,reg,allow_first=True)
    [entry]=[e for e in reg.projects[project] if e['number']==number]
    book=load_book(registry,values=True)
    try: dates=row_dates(book,reg,entry['row'])
    finally:book.close()
    old=date.fromisoformat(dates['date'])
    proposed=checked_day(new_date,old,keep_number=keep_number)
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
    checked=validate_stock(catalog,project,number,{},reg.projects[project],
                           original_quantities=quantities,final_quantities=quantities)
    issue=read(previous/'ISSUE.json')
    if any(documents.get(name)!=h for name,h in issue['files'].items()):
        raise Stop('Документы выпущенного комплекта изменились после выпуска.')
    pdf=previous.name+'.pdf'
    if pdf not in issue['files']:raise Stop('В исходном выпуске нет подтверждённого итогового PDF.')
    outputs=[]
    prefix=model.filename(number)+' - '
    for name in issue['files']:
        if name==pdf:continue
        if not name.startswith(prefix):raise Stop('Неизвестное имя выпущенного документа: '+name)
        outputs.append({'role':Path(name).stem[len(prefix):],'path':str(previous/name)})
    uzk_required=any(int(row['uzk_quantity']) for row in facts['marks'])
    outputs=ordered_sources(outputs,uzk_required=uzk_required)
    history={h['source']:h['sha256'] for h in checked['history'] if h.get('source')}
    hashes=pins([registry,catalog,uzk,*[previous/name for name in documents],*history])
    if (hashes[str(registry)]!=reg.digest or
            any(hashes[str(previous/name)]!=h for name,h in documents.items()) or
            any(hashes[p]!=h for p,h in history.items())):
        raise Stop('Данные исходного выпуска изменились во время чтения.')
    new_facts={**facts,'date':proposed.isoformat()}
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
       'date_change':{'old_date':old.isoformat(),'previous_target':str(previous),'outputs':outputs}}
    d['seal']=digest(d);save(run/'plan.json',d)
    return {'status':'PASS','plan':str(run/'plan.json'),'data':d}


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


def _word(source,target,role,number,old,new):
    from docx import Document
    from docx.oxml.ns import qn
    from .highlighted_reference import (_save_preserving_parts,_plain,
                                        supports_uzk_first,supports_vik_first)
    from .office import UZK_SUMMARY_TITLE
    from .quality_from_first import _one_highlighted_cell,EXACT_DATE
    doc=Document(source)
    tagged=[]
    for node in doc.element.body.iter(qn('w:sdt')):
        key=node.find(qn('w:sdtPr')+'/'+qn('w:tag'))
        if key is not None and key.get(qn('w:val'))=='END_DATE':
            content=node.find(qn('w:sdtContent'))
            if content is None or _plain(content).strip()!=old:
                raise Stop('Не подтверждена исходная дата в поле END_DATE.')
            tagged.append(content)
    if tagged:
        for item in tagged:
            text=_plain(item);start=text.index(old)
            _date_text(item,start,new)
    elif role=='quality' and len(doc.tables)>=2 and len(doc.tables[0].rows)>=54:
        number_run=_one_highlighted_cell(doc.tables[0],1,9,re.escape(number))
        if number_run.text.strip()!=number:raise Stop('Номер документа о качестве не совпал.')
        for table,row,column in ((doc.tables[0],18,8),(doc.tables[1],4,0)):
            run=_one_highlighted_cell(table,row,column,EXACT_DATE)
            if run.text.strip()!=old:raise Stop('Дата документа о качестве не совпала с исходным выпуском.')
            run.text=run.text.replace(old,new,1)
    else:
        known={'quality':'Документ о качестве','uzk':UZK_SUMMARY_TITLE,'vik':'Акты визуального и измерительного контроля'}
        first=doc.paragraphs[0] if doc.paragraphs else None
        if first is not None and first.text.startswith(known[role]+' № '):
            start,_=_heading_date_span(first.text,number,old)
            _date_text(first._p,start,new)
        elif ((role=='vik' and supports_vik_first(source)) or (role=='uzk' and supports_uzk_first(source))):
            copyfile(source,target);return
        else:
            raise Stop('Не подтверждена структура дат в форме '+role+'.')
    _save_preserving_parts(doc,source,target)


def _appendix(source,target,number,old_date,new_date,object_name):
    from lxml import etree
    from passport_app.appendix import inspect_template
    from openpyxl import load_workbook
    layout,header,_=inspect_template(source,SimpleNamespace(
        first_number=number,first_date=old_date,object_name=object_name))
    x='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    with ZipFile(source) as original:
        [part]=[n for n in original.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',n)]
        sheet=etree.fromstring(original.read(part))
        [cell]=[c for c in sheet.iter(x+'c') if c.get('r')==header]
        if cell.get('t')=='s':
            index=cell.findtext(x+'v')
            if sum(c.get('t')=='s' and c.findtext(x+'v')==index for c in sheet.iter(x+'c'))!=1:
                raise Stop('Заголовок Приложения №1 используется в нескольких ячейках.')
            part='xl/sharedStrings.xml'
            root=etree.fromstring(original.read(part))
            element=root.findall(x+'si')[int(index)]
        elif cell.get('t')=='inlineStr':
            root=sheet;element=cell.find(x+'is')
        else:raise Stop('Не определена текстовая шапка Приложения №1.')
        [node]=list(element.iter(x+'t'))
        node.text=changed_heading(node.text,number,old_date.strftime('%d.%m.%Y'),new_date.strftime('%d.%m.%Y'))
        with ZipFile(target,'x') as copy:
            for item in original.infolist():
                copy.writestr(item,etree.tostring(root) if item.filename==part else original.read(item.filename))
    inspect_template(target,SimpleNamespace(first_number=number,first_date=new_date,object_name=object_name))
    before=load_workbook(source,read_only=True);after=load_workbook(target,read_only=True)
    try:
        for left,right in zip(before[layout.sheet].iter_rows(),after[layout.sheet].iter_rows(),strict=True):
            for a,b in zip(left,right,strict=True):
                if a.value!=b.value and getattr(a,'coordinate',None)!=header:
                    raise Stop('Изменилась посторонняя ячейка Приложения №1.')
    finally:before.close();after.close()


def prepare_documents(d,outputs,object_name):
    correction=d['date_change']; old=date.fromisoformat(correction['old_date']);new=date.fromisoformat(d['date'])
    result=[]
    for item in correction['outputs']:
        role=item['role'];source=Path(item['path']);target=outputs/source.name
        with ZipFile(source) as package:
            if any(name.startswith('_xmlsignatures/') for name in package.namelist()):
                raise Stop('Выпущенный документ содержит цифровую подпись: '+source.name)
        if role=='appendix':
            _appendix(source,target,d['number'],old,new,object_name)
        elif source.suffix=='.docx':
            _word(source,target,role,d['number'],old.strftime('%d.%m.%Y'),new.strftime('%d.%m.%Y'))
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
    for item,original in zip(control,independent):
        if item.Value2!=original:
            if not item.HasFormula:raise Stop('Изменилась независимая дата реестра.')
            # Pin the recorded control date if it had been derived from the old shipment date.
            item.Value2=original
    excel.CalculateFullRebuild()
    if [item.Value2 for item in control]!=independent:raise Stop('Не сохранены исходные даты реестра.')


def catalog_candidate(d,source,target,appendix):
    from openpyxl import load_workbook
    from .catalog_ledger import META,metadata,validate_stock,write_metadata
    from .storage import sha
    counts=d['amendment']['quantities']
    checked=validate_stock(source,d['project'],d['number'],{},model.read_registry(d['registry']).projects[d['project']],
                           original_quantities=counts,final_quantities=counts)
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
