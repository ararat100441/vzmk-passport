from pathlib import Path
from dataclasses import replace
from datetime import date,datetime,timezone
from uuid import uuid4
from decimal import Decimal
from stat import S_ISDIR
import hashlib,os,shutil
from copy import copy
from passport_app.registry import read_registry,append_row
from passport_app.excel import excel_session,open_excel,locked_file,atomic_replace,load_book
from . import model,facts as factual,office
from .progress import report
from .storage import Stop,safe,contained,sha,digest,save,read,local_root,pins,verify_pins,mutex,post_commit_path
from stage8_closure.storage import frozen

def journal_write(path,state):save(path,state|{'seal':digest(state)})

def journal_read(path):
    try:
        d=read(path)
        if not isinstance(d,dict):raise ValueError('expected an object')
    except (OSError,ValueError) as exc:
        raise Stop('Журнал не читается, автоматическая запись и восстановление остановлены: '+str(path)+'; '+str(exc)) from exc
    seal=d.pop('seal',None)
    if digest(d)!=seal:raise Stop('Журнал повреждён, автоматическая запись/восстановление запрещены: '+str(path))
    phases={'STARTED','BACKUP_VERIFIED','PUBLISH_INTENT','DOCUMENTS_PUBLISHED','DOCUMENTS_UNPUBLISHED',
            'REPLACE_INTENT','REGISTRY_REPLACED','REPLACED','NEEDS_READBACK','COMPLETE','ROLLED_BACK',
            'ABORTED','COMPENSATING','COMPENSATED'}
    phases.update(prefix+role for prefix in ('REPLACE_INTENT_','REPLACED_') for role in ('REGISTRY','CATALOG','UZK'))
    if d.get('phase') not in phases:
        raise Stop('Неизвестная фаза журнала '+str(d.get('phase'))+': '+str(path))
    if d.get('phase')=='COMPENSATED':
        from .compensation import validate_closed
        validate_closed(path,d)
    return d

def require_current_journal(path, expected):
    if journal_read(path) != expected:
        raise Stop('Состояние операции изменилось. Откройте журнал повторно.')


def recovery_archive(stage, path, filename):
    # Windows rename/ReplaceFileW require the backup on the same volume.
    # Preserve the historical journal location whenever that is possible.
    stage, path = Path(stage), Path(path)
    if stage.stat().st_dev == path.parent.stat().st_dev:
        return stage / filename
    directory = safe(path.parent / '.vzmk-service-archive' / stage.name / 'recovery')
    directory.mkdir(parents=True, exist_ok=True)
    return directory / filename


def unpublish_for_recovery(stage, state, target, published):
    if not published and not state.get('issue_sha256'):
        return  # The durable transaction had not reached publication.
    expected = state.get('output_hashes', {}) | state.get('extra_hashes', {})
    expected['ISSUE.json'] = state.get('issue_sha256')
    if not expected['ISSUE.json'] or any(Path(name).name != name for name in expected):
        raise Stop('Не подтверждён манифест документов восстановления.')

    def verify_folder(folder):
        folder = safe(folder)
        if (not folder.is_dir() or {p.name for p in folder.iterdir()} != set(expected)
                or any(sha(safe(folder/name)) != h for name, h in expected.items())):
            raise Stop('Комплект или архив изменён после сбоя; откат запрещён.')

    archive = recovery_archive(stage, target, 'unpublished_documents')
    if published:
        verify_folder(target)
        if archive.exists():raise Stop('Архив восстановления уже существует.')
        target.rename(archive)
    if archive.exists():
        verify_folder(archive)
    elif state['phase'] == 'PUBLISH_INTENT':
        # Crash before the pending directory was renamed to its public name.
        verify_folder(target.parent/('.pending-'+state['id']))
    else:
        raise Stop('Не найден опубликованный комплект или его проверяемый архив.')



def training_copy(cfg,parent):
    """A dedicated, explicitly chosen copy. Never infer production destinations."""
    source,documents,output=model.validate_paths(cfg)
    root=safe(parent)/('Учебный_'+uuid4().hex[:8]);root.mkdir(exist_ok=False)
    target=root/'COPY_ВЗМК.xlsx'
    with locked_file(source) as payload:target.write_bytes(payload)
    mark={'schema':'VZMK_TRAINING_COPY_1','registry':str(target),'source':str(source),'original_sha256':sha(source),'id':root.name}
    save(root/'TRAINING_COPY.json',mark)
    # Preserve the separately selected historical source root READ ONLY.
    # Before training, `output` is a user-selected folder containing the
    # original passports; after creating the sandbox, output points to TEMP.
    archive=cfg.get('first_passport_documents') or cfg['output']
    additions={}
    if cfg.get('use_shared_uzk'):
        from .shared_uzk import find_shared_uzk
        source_uzk=find_shared_uzk(cfg);copy_uzk=root/'УЗК.xlsm'
        with locked_file(source_uzk) as payload:copy_uzk.write_bytes(payload)
        additions['uzk_registry']=str(copy_uzk)
        name=cfg.get('last_project')
        if name:
            original_profile=model.profile(cfg,name);catalog=original_profile.get('catalog')
            if catalog:
                private=root/'Accounting'/name;private.mkdir(parents=True)
                destination=private/'Справочник марок.xlsx'
                with locked_file(catalog) as payload:destination.write_bytes(payload)
                additions['accounting_catalogs']={name:str(destination)}
    return cfg|{'registry':str(target),'output':str(root),
                'first_passport_documents':str(archive),'training':True,**additions}

def training_guard(cfg):
    if not cfg.get('training'):return
    p=safe(cfg['registry']);mark=read(p.parent/'TRAINING_COPY.json')
    if p.name!='COPY_ВЗМК.xlsx' or mark.get('registry')!=str(p) or safe(mark['source'])==p:raise Stop('Учебный режим разрешён только на отдельной созданной программой копии реестра.')
    if safe(cfg['output'])!=p.parent:raise Stop('Учебные документы должны оставаться в папке учебной копии.')

def pending(registry):
    root=safe(registry).parent/'.vzmk-operations'
    directory=root
    try:
        try:
            root.lstat()
        except FileNotFoundError:
            return []
        journals=[]
        # Check access to both levels explicitly. Globbing can skip unreadable
        # directories and make unresolved transactions look absent.
        for directory in sorted(root.iterdir()):
            if not S_ISDIR(directory.stat().st_mode):
                continue
            journal=directory/'journal.json'
            if journal in directory.iterdir():
                journals.append(journal)
    except OSError as exc:
        raise Stop('Не удалось прочитать каталог операций; подготовка и запись остановлены: '
                   +str(directory)+'; '+str(exc),diagnostic_code='JOURNAL',file=str(directory)) from exc

    waiting=[];damaged=[]
    for path in journals:
        try:state=journal_read(path)
        except Stop as exc:
            damaged.append((path,str(exc)))
            continue
        if state['phase'] not in ('COMPLETE','ROLLED_BACK','ABORTED','COMPENSATED'):
            waiting.append((path,state))
    if damaged:
        # An unreadable journal cannot prove which shared books it protects.
        journal_paths=[str(path) for path,_ in damaged]
        messages=[message for _,message in damaged]
        for path,state in waiting:
            messages.append('Ожидает восстановления: '+str(state.get('project') or '')+' '
                           +str(state.get('number') or '')+' ('+state['phase']+'), '+str(path))
        raise Stop('\n'.join(messages),file=journal_paths[0],damaged_journals=journal_paths)
    return [path for path,_ in waiting]

def plan(cfg,project,number,vom,facts,new,amend=False,amendment_rows=None,retention_confirmation=None):
    if retention_confirmation is not None and (new or not amend or not cfg.get('use_shared_uzk')):
        raise Stop('Подтверждение сохранения УЗК доступно только при корректировке выпущенного паспорта.')
    registry,documents,output=model.validate_paths(cfg);training_guard(cfg)
    from .project_visibility import ensure_open
    ensure_open(cfg,project)
    unfinished=pending(registry)
    if unfinished:
        journal=unfinished[0];state=journal_read(journal)
        identity=' · '.join(str(state[k]) for k in ('project','number') if state.get(k))
        raise Stop('Есть незавершённая операция '+identity+' ('+state['phase']+'). Откройте «Восстановление»: '+str(journal),
                   diagnostic_code='PENDING',journal=str(journal),phase=state['phase'])
    r=read_registry(registry);p=model.select(r,project)
    if amend and new:raise Stop('Добавление марок требует существующего паспорта.')
    if new:
        chosen=date.fromisoformat(facts['shipment_date']) if facts.get('shipment_date') else None
        issue_day=(chosen or date.today()) if facts.get('auto_registry_dates') else date.fromisoformat(facts['date'])
        p=model.for_issue(p,issue_day)
        if number!=p.next_number:raise Stop('Следующий номер изменился: '+p.next_number)
    if not new and number==p.first_number:raise Stop('Первый паспорт оформляется владельцем самостоятельно и не выпускается программой повторно.')
    existing=[e for e in r.projects[project] if e['number']==number]
    if new and existing or not new and len(existing)!=1:raise Stop('Дубль/не найден паспорт: '+number)
    profile=model.profile(cfg,project)
    facts={**facts,'marks':[dict(row) for row in facts.get('marks',[])]}
    for row in facts['marks']:
        choice=cfg.get('geometry_choices',{}).get(project,{}).get(str(row['mark']))
        if choice:row['standard']=choice
    v=model.visible_vom(safe(vom))
    if v.area is None:raise Stop('Для Приложения №1 и приложений АКЗ заполните площадь текущей ВОМ. Неизвестная площадь не равна нулю.')
    previous=None
    retain_registry=set()
    retention=None
    facts.pop('retained_registry_uzk',None)
    if amend:
        from .measurement_ranges import verify_retained_samples
        from .amendment import checked_shipment,added_rows
        from .catalog_ledger import shipment_quantities
        old_target,old_hashes,old_vom,old_facts,old_quantities,_,journal_pins=checked_shipment(
            cfg,project,number,profile,r)
        delta=added_rows(old_vom,v,amendment_rows)
        final_quantities=shipment_quantities(v)
        previous={'documents':old_hashes,'quantities':old_quantities}
    shared_uzk=None;shared_uzk_sha=None
    if cfg.get('use_shared_uzk'):
        from .shared_uzk import (
            current_design_quantity,find_shared_uzk,planned_control,verify_planned_quantities,
        )
        shared_uzk=find_shared_uzk(cfg)
        shared_uzk_sha=sha(shared_uzk)
        if amend:
            from .amendment import control_plan,refund_sources,retention_scope,require_retention
            retention=retention_scope(
                old_facts,delta,old_quantities,final_quantities,project=project,number=number,
                training=cfg.get('training'),issue_sha=old_hashes['ISSUE.json'],journal_pins=journal_pins,
                vom_sha=v.digest,source=shared_uzk,source_sha=shared_uzk_sha,origins=amendment_rows)
            retain_registry=require_retention(retention,retention_confirmation)
            if retention:
                facts.update(retained_registry_uzk=retention,owner_confirmation_required=True)
            expected,new_controls,refunds=control_plan(
                shared_uzk,project,delta,old_facts,old_quantities,final_quantities,allow_manual=True,
                retain_registry=retain_registry)
            refund_rows,refund_pins=refund_sources(
                registry,old_target,shared_uzk,project,old_hashes['ISSUE.json'],refunds)
        else:
            expected=planned_control(shared_uzk,project,v)
        verify_planned_quantities(facts,expected,accept_manual=True)
    if not new and not amend and abs(v.mass-Decimal(str(existing[0]['mass'])))>Decimal('.005'):
        raise Stop('Масса ВОМ не совпадает с существующим паспортом.')
    # Derive UZK DESIGN characteristics from current marks and the accepted
    # Stage4 profile geometry when its approved workbook is available.
    # Calculated S/L/frequency/angle NEVER imply inspection GОДЕН.
    uzk_required=not facts.get('marks') or any(row.get('uzk_quantity') not in (0,'0') for row in facts['marks'])
    profile_geometry_source=None;profile_geometry_sha=None
    from .word_controls import inspect_word_fields
    from .working_facts import selected_form
    effective_uzk=selected_form(profile,'uzk')
    tokens,controls=inspect_word_fields(effective_uzk['path'])
    historical_uzk=effective_uzk.get('exact_reference',False)
    wants_design=('UZK_DESIGN' in (tokens|controls) or 'UZK_NATIVE_ROW' in tokens or
                  cfg.get('auto_uzk_characteristics') is True or
                  historical_uzk)
    from .automatic_acts import (current_geometry_source,calculate_design_characteristics,calculate_current_geometry,
                                 current_geometry_inputs,apply_length_multipliers,has_manual_geometry,
                                 length_multiplier,round_pipe_dimensions)
    geometry_facts=facts
    facts.pop('uzk_retained_design',None)
    facts.pop('uzk_retained_marks',None)
    if amend:
        original_marks={x['mark']:x for x in old_facts['marks']}
        for row in facts['marks']:
            if row['mark'] in original_marks:
                old=original_marks[row['mark']]
                fields=('profile','akz','paint')
                if expected[row['mark']].get('amendment_original') and not current_design_quantity(row,expected[row['mark']]):
                    fields+=('standard','uzk_length_mm','uzk_thickness_mm')
                for field in fields:row[field]=old.get(field,'')
                row.setdefault('uzk_length_multiplier',old.get('uzk_length_multiplier',1))
                if row['mark'] in retain_registry and length_multiplier(row)!=length_multiplier(old):
                    raise Stop('УЗК: множитель длины ранее проверенных изделий должен сохраниться: '+row['mark'])
        current_rows=[{**row,'uzk_quantity':current_design_quantity(row,expected[row['mark']])}
                      for row in facts['marks']]
        # New manual control may cover retained VOM rows. The pinned plan
        # still limits new registry geometry and debits to additions.
        geometry_vom=v if shared_uzk is not None else delta
        geometry_marks={row[0] for row in geometry_vom.rows}
        geometry_facts={'marks':[row for row in current_rows if row['mark'] in geometry_marks]}
    for row in facts['marks']:
        row['uzk_length_multiplier']=length_multiplier(row)
    if amend:
        verify_retained_samples(old_facts.get('climates',[]),facts.get('climates',[]),
                                {row.get('akz') for row in facts['marks']})
    manual=any(has_manual_geometry(row) and row.get('uzk_quantity') not in (0,'0')
               for row in geometry_facts['marks'])
    if uzk_required and (wants_design or shared_uzk is not None or manual):
        # A shipment using the shared plan must validate its positive UZK.
        # Only compatible forms consume the calculated design rows.
        registry_geometry,manual_geometry=(
            current_geometry_inputs(geometry_facts['marks'],expected) if shared_uzk is not None
            else (geometry_facts['marks'],[]))
        profile_geometry_source=current_geometry_source(cfg,registry_geometry,manual_geometry)
        if profile_geometry_source:
            profile_geometry_sha=sha(profile_geometry_source)
        design_vom=geometry_vom if amend else v
        options={'expected_sha':cfg.get('profiles_workbook_sha256') or profile_geometry_sha} if profile_geometry_source else {}
        pipe_marks=[row['mark'] for row in geometry_facts['marks']
                    if row['uzk_quantity'] not in (0,'0') and round_pipe_dimensions(row.get('profile'))]
        if pipe_marks and profile.get('catalog'):
            from .catalog_assignments import current_assignments
            options['project_assignments']=current_assignments(profile['catalog'],profile['catalog_sha256'],pipe_marks)
        if shared_uzk is not None:
            from .geometry_selection import manual_geometry_options
            options.update(manual_geometry_options(profile_geometry_source,cfg,project,manual_geometry,
                                                    expected_sha=options.get('expected_sha')))
            computed=calculate_current_geometry(design_vom,registry_geometry,manual_geometry,profile_geometry_source,**options)
        else:
            computed=calculate_design_characteristics(design_vom,geometry_facts,profile_geometry_source,**options)
        computed=apply_length_multipliers(computed,facts['marks'])
        if amend:
            from .amendment import retained_design
            computed=[*retained_design(old_facts,expected),*computed]
        if shared_uzk is not None:
            totals={row['mark']:row for row in facts['marks']}
            computed=[{**row,'quantity':int(totals[row['mark']]['uzk_quantity'])} for row in computed]
        if wants_design or manual or shared_uzk is not None:facts={**facts,'uzk_design':computed}
    if amend and not uzk_required:facts={**facts,'uzk_design':[]}
    accounting=None
    if new or amend:
        from .coordinated import accounting_plan
        planned_debits=({m:x['uzk_quantity'] for m,x in new_controls.items()} if amend else
                        {m:x['uzk_quantity'] for m,x in expected.items()} if shared_uzk is not None else None)
        accounting=accounting_plan(cfg,project,number,delta if amend else v,facts,profile,r.projects[project],
                                   original_quantities=old_quantities if amend else None,controls=planned_debits,
                                   final_quantities=final_quantities if amend else None,
                                   refunds=refunds if amend else None,refund_rows=refund_rows if amend else None)
    # Reject missing or locked inputs before Excel opens a temporary registry.
    first_refs=profile.get('first_passport_sources',{}).get('sources',{})
    inputs=[registry,v.path,*[t['path'] for t in profile['templates'].values()],
            *[t['path'] for t in first_refs.values()],*[e['path'] for e in facts.get('evidence',[])]]
    if profile.get('catalog'):inputs.append(profile['catalog'])
    if shared_uzk is not None:inputs.append(shared_uzk)
    if accounting:inputs.extend(accounting.get('history_sources',[]))
    if profile_geometry_source is not None:inputs.append(profile_geometry_source)
    if amend:
        inputs.extend(old_target/name for name in old_hashes)
        inputs.extend(refund_pins)
        if retention:
            inputs.extend(journal_pins)
    inputs=list(dict.fromkeys(safe(p) for p in inputs))
    for path in inputs:
        with locked_file(path):pass
    if facts.get('auto_registry_dates'):
        report('Проверяются даты на копии реестра')
        from .registry_dates import resolve_registry_dates
        # For a new row, today's ending date is a PROPOSAL.
        # Manufacturing START_DATE intentionally stays equal to the
        # FIRST passport of this project, including when H353 is a fixed
        # date. Current VIK/UZK/AKZ dates require valid formulas in the
        # private registry copy; don't copy historical control results.
        # The ending date is displayed for final confirmation.
        resolved=resolve_registry_dates(cfg,project,number,v,new,day=issue_day if new else None)
        facts={**facts,**resolved}
    variants=factual.validate(
        facts,v,project,number,cfg.get('training',False),
        defer_approvals=bool(facts.get('simple_ui')),
        preparing=bool(facts.get('simple_ui') and facts.get('owner_confirmation_required')),
    )
    if shared_uzk is not None and sha(shared_uzk)!=shared_uzk_sha:
        raise Stop('Общий УЗК изменился после расчёта количества. Повторите проверку.')
    for n in variants:
        for role in (f'akz{n}',f'akz_appendix{n}'):
            if role not in profile['templates']:raise Stop('Нет собственного шаблона '+role)
    from .templates import validate as validate_templates
    validate_templates(profile,p,variants,cfg.get('training',False))
    # The historically detailed UZK form requires each real welded-joint row.
    from .real_forms import validate_uzk_details
    uzk_tokens=set() if historical_uzk else tokens
    validate_uzk_details(facts,v,required=uzk_required and bool({'UZK_DETAILS_TABLE','UZK_NATIVE_ROW'} & uzk_tokens))
    if uzk_required and 'UZK_NATIVE_ROW' in uzk_tokens:
        from .native_acts import native_rows
        native_rows(facts)
    from .real_forms import require_form_inputs
    require_form_inputs(profile,facts)
    from .real_forms import require_akz_form_inputs
    require_akz_form_inputs(profile,facts,variants)
    # Frozen human entries supply explicitly confirmed assignments when no catalog exists.
    passport_folder=model.output_passport_directory(cfg,project,profile)
    target=passport_folder/(model.filename(number)+' от '+date.fromisoformat(facts['date']).strftime('%d.%m.%Y'))
    safe(target)
    if amend:
        if target!=old_target:raise Stop('Дата или путь исходного паспорта изменились.')
    elif target.exists():raise Stop('Папка готового комплекта уже существует: '+str(target))
    hashes=pins(inputs)
    if amend and any(hashes.get(str(target/name))!=h for name,h in old_hashes.items()):
        raise Stop('Исходный комплект изменился во время проверки.')
    if amend and any(hashes.get(p)!=h for p,h in refund_pins.items()):
        raise Stop('История списания УЗК изменилась во время проверки.')
    if retention and any(hashes.get(p)!=h for p,h in journal_pins.items()):
        raise Stop('Журнал исходного УЗК изменился во время проверки.')
    if accounting:
        for path,expected in accounting.get('history_fingerprints',{}).items():
            if hashes.get(path)!=expected:raise Stop('Историческое приложение изменилось после проверки: '+path)
    if profile_geometry_source is not None and hashes[str(profile_geometry_source)]!=profile_geometry_sha:
        raise Stop('Справочник геометрии изменился после расчёта УЗК. Повторите проверку.')
    if shared_uzk is not None and hashes[str(shared_uzk)]!=shared_uzk_sha:
        raise Stop('Общий УЗК изменился после расчёта количества. Повторите проверку текущих данных.')
    if hashes[str(registry)]!=r.digest or hashes[str(v.path)]!=v.digest:raise Stop('Источник изменился во время проверки.')
    model.profile(cfg,project)
    data={'schema':'VZMK_PRODUCTION_PLAN_1','id':uuid4().hex,'cfg':cfg,'project':project,'number':number,
          'new':bool(new),'facts':facts,'vom':str(v.path),'fingerprints':hashes,'target':str(target),
          'marks':len(v.rows),'quantity':str(v.quantity),'mass_kg':str(v.mass),'area_m2':str(v.area),
          'variants':variants,'registry':str(registry),'date':facts['date'],'accounting':accounting,'uzk_required':uzk_required}
    if amend:data['amendment']=previous
    run=local_root()/'jobs'/data['id'];run.mkdir(parents=True,exist_ok=False)
    data['run']=str(run);data['seal']=digest(data)
    save(run/'plan.json',data)
    return {'plan':str(run/'plan.json'),'data':data,'status':'PASS'}

def load_plan(path):
    d=read(path)
    if d.get('schema')!='VZMK_PRODUCTION_PLAN_1':
        raise Stop('Черновой пакет не является планом официального выпуска.')
    seal=d.pop('seal')
    if digest(d)!=seal:raise Stop('План повреждён.')
    d['seal']=seal
    if safe(path)!=local_root()/'jobs'/d['id']/'plan.json':raise Stop('План вне частной рабочей папки.')
    verify_pins(d['fingerprints']);training_guard(d['cfg'])
    return d

def prepare(path):
    d=load_plan(path)
    with frozen(d['fingerprints']):
        verify_pins(d['fingerprints'])
        result=_prepare(d)
        verify_pins(d['fingerprints'])
        return result

def _prepare(d):
    run=safe(d['run']);outputs=run/'documents'
    outputs.mkdir(exist_ok=False)
    registry=Path(d['registry']);snapshot=run/'registry.xlsx'
    hasher=hashlib.sha256()
    with registry.open('rb') as source, snapshot.open('xb') as output:
        for block in iter(lambda:source.read(1024*1024),b''):
            hasher.update(block)
            output.write(block)
    if hasher.hexdigest()!=d['fingerprints'][str(registry)]:
        snapshot.unlink(missing_ok=True)
        raise Stop('SHA реестра изменился.')
    v=model.visible_vom(d['vom']);r=read_registry(snapshot);p=model.select(r,d['project'])
    from .coordinated import prepare_candidates
    report('Готовятся кандидаты справочника и общего УЗК')
    correcting=d.get('date_change')
    accounting=prepare_candidates(d) if not correcting else None
    # Recalculate formulas only in the private registry.
    report('Excel проверяет строку реестра')
    with excel_session() as app:
        if d['new']:
            day=date.fromisoformat(d['date'])
            p=model.for_issue(p,day)
            if d['number']!=p.next_number:raise Stop('Следующий номер изменился: '+p.next_number)
            start=(model.columns(r)['START_DATE'],date.fromisoformat(d['facts']['start_date']))
            row,_=append_row(app,snapshot,r,p,v,day,fixed_start=start)
        else:
            row=next(e['row'] for e in r.projects[d['project']] if e['number']==d['number'])
            b=open_excel(app,snapshot)
            try:
                if correcting:
                    from .date_change import write_registry_date
                    write_registry_date(app,b,r,row,d['date'])
                elif d.get('amendment'):
                    sheet=b.Worksheets(r.sheet)
                    for key,value in (('mass',float(v.mass)),('connections',v.connections)):
                        cell=sheet.Cells(row,r.columns[key])
                        if cell.HasFormula:raise Stop('Корректировка не заменяет формулы реестра.')
                        cell.Value2=value
                app.CalculateFullRebuild();b.Save()
            finally:b.Close(SaveChanges=False)
    staged=read_registry(snapshot)
    if d['new'] or d.get('amendment'):
        verify_registry(registry,snapshot,d['project'],d['number'],v,date.fromisoformat(d['date']),
                        amend=bool(d.get('amendment')),date_facts=d['facts'] if correcting else None)
    report('Word и Excel формируют документы паспорта')
    if correcting:
        from .date_change import prepare_documents
        out=prepare_documents(d,outputs,p.object_name)
        appendix=next(x['path'] for x in out if x['role']=='appendix')
        accounting=prepare_candidates(d,date_appendix=appendix)
    else:
        out=office.render(model.profile(d['cfg'],d['project']),p,staged,row,v,d['facts'],outputs,d['cfg'].get('training',False))
    save(run/'prepared.json',{'plan_seal':d['seal'],'outputs':out,'output_fingerprints':pins([o['path'] for o in out]),'registry':str(snapshot),'row':row,'snapshot_sha256':sha(snapshot),'accounting':accounting})
    return {'status':'PASS','folder':str(outputs),'files':len(out)}

def verify_registry(original,after,project,number,vom,expected_date=None,*,amend=False,date_facts=None):
    r0=read_registry(original);r1=read_registry(after)
    entries=[e for e in r1.projects[project] if e['number']==number]
    if len(entries)!=1 or sum(map(len,r1.projects.values()))!=sum(map(len,r0.projects.values()))+(0 if amend else 1):
        raise Stop('Неверное число записей реестра после операции.')
    e=entries[0]
    editable=set()
    if amend:
        old,=[entry for entry in r0.projects[project] if entry['number']==number]
        if old['row']!=e['row']:raise Stop('Изменилась строка исправляемого паспорта.')
        if date_facts is None:
            editable={r0.columns['mass'],r0.columns['connections']}
        else:
            from .registry_dates import MAP,row_dates
            cols=model.columns(r0)
            editable={cols[MAP['date']]}
            cached=load_book(after,values=True)
            try:
                if row_dates(cached,r1,e['row'])!={key:date_facts[key] for key in MAP}:
                    raise Stop('Не подтверждены даты исправленной строки реестра.')
            finally:cached.close()
    if abs(Decimal(str(e['mass']))-vom.mass)>Decimal('.000001') or e['connections']!=vom.connections:raise Stop('Неверные масса/соединения новой строки.')
    if expected_date is not None:
        actual=e['date'].date() if isinstance(e['date'],datetime) else e['date']
        if actual!=expected_date:raise Stop('Дата новой строки не совпала с подтверждённой датой паспорта.')
    a=load_book(original);b=load_book(after)
    try:
        if a.sheetnames!=b.sheetnames:raise Stop('Изменилась структура листов реестра.')
        for sa in a.worksheets:
            sb=b[sa.title]
            def print_ranges(sheet,extend=False):
                from openpyxl.worksheet.print_settings import PrintArea
                ranges=[]
                for area in PrintArea.from_string(str(sheet.print_area)).ranges if sheet.print_area else []:
                    bounds=list(area.bounds)
                    # Excel extends an existing print area ending at the last
                    # table row when ListRows.Add inserts the single new row.
                    if extend and not amend and sa.title==r0.sheet and bounds[3]==e['row']-1:bounds[3]+=1
                    ranges.append(tuple(bounds))
                return sorted(ranges)
            if print_ranges(sa,True)!=print_ranges(sb) or sa.print_title_rows!=sb.print_title_rows or sa.print_title_cols!=sb.print_title_cols:
                raise Stop('Изменилась область печати/повторяемые строки реестра: '+sa.title)
            for row in sa:
                for ca in row:
                    # Insertion must not change any pre-existing cell's value/formula/style.
                    cb=sb.cell(ca.row,ca.column)
                    changed_value=ca.value!=cb.value and not (sa.title==r0.sheet and ca.row==e['row'] and ca.column in editable)
                    if changed_value or ca.number_format!=cb.number_format or copy(ca.font)!=copy(cb.font) or copy(ca.border)!=copy(cb.border) or copy(ca.alignment)!=copy(cb.alignment) or copy(ca.fill)!=copy(cb.fill) or copy(ca.protection)!=copy(cb.protection):
                        raise Stop('Изменилась исходная ячейка реестра: '+sa.title+'!'+ca.coordinate)
        source=model.select(r0,project)
        s0=a[r0.sheet];s1=b[r1.sheet]
        for col in range(1,r0.width+1):
            c=s0.cell(source.first_row,col);n=s1.cell(e['row'],col)
            if not amend and c.data_type=='f' and n.data_type!='f':raise Stop('Утрачена формула новой строки.')
        if len(b[r1.sheet].tables)!=len(a[r0.sheet].tables):raise Stop('Утрачена Excel-таблица.')
        from openpyxl.utils.cell import range_boundaries
        for sa in a.worksheets:
            sb=b[sa.title]
            if set(sa.tables)!=set(sb.tables):raise Stop('Изменён набор Excel-таблиц.')
            for name,table in sa.tables.items():
                old=sa.tables[name];new=sb.tables[name]
                bounds=list(range_boundaries(old.ref))
                if not amend and sa.title==r0.sheet and name==r0.table:bounds[3]+=1
                if tuple(bounds)!=range_boundaries(new.ref) or old.tableStyleInfo!=new.tableStyleInfo:
                    raise Stop('Неверное расширение/оформление Excel-таблицы: '+name)
    finally:a.close();b.close()
    return e['row']

def verify(path,preview=False):
    d=load_plan(path);run=Path(d['run']);prepared_path=run/'prepared.json'
    prepared_sha=sha(prepared_path);prepared=read(prepared_path)
    if prepared['plan_seal']!=d['seal'] or sha(prepared['registry'])!=prepared['snapshot_sha256']:
        raise Stop('Изменена подготовленная копия реестра.')
    if not prepared.get('output_fingerprints'):
        raise Stop('Комплект подготовлен предыдущей версией. Повторите подготовку новой заявкой.')
    verify_pins(prepared['output_fingerprints'])
    options={'draft':False} if d.get('date_change') else {}
    report=office.verify_documents(prepared['outputs'],d['number'],d['cfg'].get('training',False),**options)
    hashes=pins([o['path'] for o in prepared['outputs']])
    checked_summaries=[item['file'] for item in report if item.get('owner_uzk_summary')]
    if any(hashes[path]!=prepared['output_fingerprints'][path] for path in checked_summaries):
        raise Stop('УЗК: подготовленный документ изменился во время проверки Word.')
    preview_path=None
    if preview:
        from .print_pdf import create_print_pdf
        draft=run/'preview'
        draft.mkdir(exist_ok=False)
        copied=[]
        for item in prepared['outputs']:
            source=Path(item['path'])
            target=draft/source.name
            if target.exists():
                raise Stop('Дублирующийся документ чернового PDF: '+target.name)
            shutil.copyfile(source,target)
            if item['path'] in checked_summaries and sha(target)!=hashes[item['path']]:
                raise Stop('УЗК: документ изменился при копировании для просмотра.')
            copied.append({'role':item['role'],'path':str(target)})
        # PDF marking is applied after pagination, on every preview page.
        printout=create_print_pdf(copied,draft,Path(d['target']).name,preview=True,uzk_required=d.get('uzk_required',True))
        preview_path=printout['output']['path']
        hashes.update(pins([preview_path]))
    verification={
        'plan_seal':d['seal'],'documents':report,'fingerprints':hashes,
        'preview_pdf':preview_path,
    }
    if checked_summaries:
        verification['owner_uzk_preparation']={str(prepared_path):prepared_sha}
        verify_pins(verification['owner_uzk_preparation'])
    save(run/'verified.json',verification)
    return {'status':'PASS','files':len(report),'documents':report,
            'preview_pdf':preview_path,'ready_to_confirm':True}

def preview(path):
    """Read-only PDF of verified drafts before the operator authorizes release."""
    d=load_plan(path);run=Path(d['run']);prepared=read(run/'prepared.json');verified=read(run/'verified.json')
    if prepared['plan_seal']!=d['seal'] or verified['plan_seal']!=d['seal']:raise Stop('Другой подготовленный комплект.')
    verify_pins(prepared['output_fingerprints']);verify_pins(verified['fingerprints'])
    folder=run/('preview-'+uuid4().hex[:8]);folder.mkdir(exist_ok=False)
    from .print_pdf import create_print_pdf
    copies=[]
    for item in prepared['outputs']:
        target=folder/Path(item['path']).name;shutil.copyfile(item['path'],target)
        if sha(target)!=verified['fingerprints'][item['path']]:raise Stop('Изменилась копия для просмотра.')
        copies.append(item|{'path':str(target)})
    result=create_print_pdf(copies,folder,Path(d['target']).name,preview=True,uzk_required=d.get('uzk_required',True))
    data={'plan_seal':d['seal'],'verified_sha256':sha(run/'verified.json'),
          'pdf':result['output']['path'],'sha256':result['output']['sha256'] if 'sha256' in result['output'] else sha(result['output']['path']),
          'pages':result['manifest']['pages']}
    save(run/'preview.json',data)
    return {'status':'PASS',**data}

def confirm(path,responsible,reviewed,approved=False,current_control=False,direct_issue=False,
            replace_edited_documents=False,confirmed_control_dates=False):
    d=load_plan(path);run=Path(d['run']);verified=read(run/'verified.json')
    from .automatic_acts import require_release_geometry_standards
    require_release_geometry_standards(d['facts'],training=d['cfg'].get('training',False))
    if responsible!=d['facts']['responsible'] or not (reviewed is True or direct_issue is True):
        raise Stop('Подтвердите ответственного и разрешение на выпуск.')
    if direct_issue:
        if reviewed is True or approved is not True:
            raise Stop('Прямой выпуск требует отдельного явного согласия без просмотра PDF.')
        if (run/'preview.json').exists() or verified.get('preview_pdf'):
            raise Stop('Прямой выпуск запрещён для заявки с предварительным PDF.')
        if verified.get('plan_seal')!=d['seal'] or not verified.get('documents'):
            raise Stop('Перед прямым выпуском проверьте подготовленные Word и Excel.')
    if d['facts'].get('simple_ui') and approved is not True:
        raise Stop('Не подтверждены достоверность текущих результатов, '
                   'полномочия и утверждённые формы.')
    verify_pins(verified['fingerprints'])
    verify_pins(verified.get('owner_uzk_preparation',{}))
    if (run/'preview.json').exists():
        shown=read(run/'preview.json')
        if shown['plan_seal']!=d['seal'] or shown['verified_sha256']!=sha(run/'verified.json'):raise Stop('Просмотрен другой комплект. Сформируйте PDF снова.')
        verify_pins({shown['pdf']:shown['sha256']})
    confirmation={'plan_seal':d['seal'],'verified_sha256':sha(run/'verified.json'),'responsible':responsible,
                  'reviewed':reviewed is True,'direct_issue_confirmed':direct_issue is True,
                  'approved':approved is True,'created_at':datetime.now(timezone.utc).isoformat()}
    if d.get('date_change'):
        from .date_change import require_owner_confirmation
        confirmation.update(replace_edited_documents=replace_edited_documents is True,
                            confirmed_control_dates=confirmed_control_dates is True)
        require_owner_confirmation(d,confirmation)
    if d['facts'].get('owner_confirmation_required') and not d.get('date_change'):
        if current_control is not True:raise Stop('Явно подтвердите выполненный текущий контроль. Старый образец не является подтверждением.')
        from .owner_control import declaration
        confirmation['current_control']=declaration(d,confirmation['verified_sha256'])
    save(run/'confirmation.json',confirmation)
    return {'status':'PASS','confirmation':str(run/'confirmation.json')}

def supervisor_proof(result_path,task,path):
    result=read(result_path)
    if result.get('status')!='PASS' or result.get('task')!=task or result.get('plan')!=str(path):raise Stop('Нет PASS завершённого Office-запуска '+task)
    sup_path=safe(result['office_supervisor']);summary=read(sup_path)
    request=read(sup_path.parent/'JOB_REQUEST.json')
    arguments=request['arguments']
    if '--task' not in arguments or arguments[arguments.index('--task')+1]!=task:raise Stop('Office-доказательство другой операции.')
    if summary.get('owned_orphans')!=0 or summary.get('ownership_errors') or summary.get('worker_returncode')!=0:raise Stop('Office не закрыт корректно.')
    if any(r.get('exit_code')!=0 or r.get('still_running') or r.get('forced_termination_attempted') for r in summary['instances']):raise Stop('Office: аварийное завершение/остаточный процесс.')
    return result

def check_release_graphics(outputs):
    """A DOCX drawing is not evidence that it is a signature or an approved logo.

    Without an independently approved classification keep the release barrier.
    Include headers/footers: an old signature must not bypass it by location.
    This is a read-only check and never strips objects from a source/output.
    """
    from zipfile import ZipFile
    from xml.etree import ElementTree
    namespace='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    blocked=[]
    for item in outputs:
        if Path(item['path']).suffix.lower()!='.docx':continue
        count=0
        with ZipFile(item['path']) as package:
            for name in package.namelist():
                if not (name in ('word/document.xml','word/footnotes.xml','word/endnotes.xml')
                        or name.startswith(('word/header','word/footer')) and name.endswith('.xml')):continue
                root=ElementTree.fromstring(package.read(name))
                count+=len(list(root.iter(namespace+'drawing')))+len(list(root.iter(namespace+'pict')))
        if count:blocked.append('«'+Path(item['path']).name+'» ('+item['role']+'): '+str(count))
    if blocked:
        raise Stop('Назначение графических объектов не подтверждено: '+
                   '; '.join(blocked)+'. Объект может быть логотипом, схемой, '
                   'подписью или печатью; автоматическое распознавание ненадёжно. '
                   'Выпуск остановлен. Требуется утверждённый образец без '
                   'старых графических подписей и непроверенных объектов. '
                   'Изображения автоматически не удаляются.')


def release(path):
    d=load_plan(path);run=Path(d['run']);prepared=read(run/'prepared.json');verified=read(run/'verified.json');confirmation=read(run/'confirmation.json')
    from .automatic_acts import require_release_geometry_standards
    require_release_geometry_standards(d['facts'],training=d['cfg'].get('training',False))
    if confirmation['plan_seal']!=d['seal'] or confirmation['verified_sha256']!=sha(run/'verified.json'):raise Stop('Нет подтверждения.')
    if d.get('date_change'):
        from .date_change import require_owner_confirmation
        require_owner_confirmation(d,confirmation)
    preparation=verified.get('owner_uzk_preparation',{})
    verify_pins(preparation)
    release_options={}
    if d['facts'].get('owner_confirmation_required') and not d.get('date_change'):
        from .owner_control import require_declaration
        require_declaration(d,confirmation)
        summaries=[item['path'] for item in prepared['outputs'] if item.get('owner_uzk_summary')]
        inspected=[item['file'] for item in verified.get('documents',()) if item.get('owner_uzk_summary')]
        if summaries!=inspected or len(summaries)>1 or summaries and not preparation:
            raise Stop('УЗК: состав выпускной копии отличается от проверенного комплекта.')
        if summaries:
            release_options['owner_uzk_sha256']=verified['fingerprints'][summaries[0]]
        check_release_graphics(prepared['outputs'])
    verify_pins(verified['fingerprints'])
    output=run/'release';output.mkdir(exist_ok=False)
    if d.get('date_change'):
        files=[]
        for item in prepared['outputs']:
            src=Path(item['path']);dst=output/src.name
            shutil.copyfile(src,dst)
            if sha(dst)!=verified['fingerprints'][str(src)]:raise Stop('Изменилась проверенная копия документа.')
            files.append({**item,'path':str(dst)})
    else:
        files=office.release_copies(prepared['outputs'],output,d['cfg'].get('training',False),**release_options)
    office.verify_documents(files,d['number'],d['cfg'].get('training',False),draft=False)
    # Only the FINAL, unwatermarked release copies enter the printable PDF.
    # A failed native Office export stops before any registry modification.
    from .print_pdf import create_print_pdf, verify_package_print
    report('Word и Excel печатают документы в сводный PDF')
    printed=create_print_pdf(files,output,Path(d['target']).name,uzk_required=d.get('uzk_required',True))
    files.append(printed['output'])
    result={'plan_seal':d['seal'],'outputs':files,
            'fingerprints':pins([o['path'] for o in files]),
            'print_pdf':printed['manifest']}
    verify_package_print(result,Path(d['target']).name,uzk_required=d.get('uzk_required',True))
    save(run/'release.json',result)
    return {'status':'PASS','plan':str(path),'task':'release',
            'print_pdf':printed['manifest']['filename'],
            'print_pdf_pages':printed['manifest']['pages']}

def commit(path,release_result):
    d=load_plan(path);run=Path(d['run']);registry=safe(d['registry']);target=safe(d['target'])
    prepared=read(run/'prepared.json');verified=read(run/'verified.json');confirmation=read(run/'confirmation.json')
    supervisor_proof(release_result,'release',path)
    released=read(run/'release.json')
    if released['plan_seal']!=d['seal']:raise Stop('Другой выпуск.')
    verify_pins(released['fingerprints'])
    from .print_pdf import verify_package_print
    verify_package_print(released,target.name,uzk_required=d.get('uzk_required',True))
    if (confirmation['plan_seal']!=d['seal'] or confirmation['verified_sha256']!=sha(run/'verified.json')
            or not (confirmation.get('reviewed') is True or confirmation.get('direct_issue_confirmed') is True)):
        raise Stop('Нет действительного подтверждения выпуска.')
    verify_pins(verified['fingerprints']);v=model.visible_vom(d['vom'])
    if d.get('date_change'):
        from .date_change import require_owner_confirmation
        require_owner_confirmation(d,confirmation)
        from .coordinated import commit as commit_accounting
        try:
            return commit_accounting(d,prepared,released,confirmation,d['facts'])
        except Exception:
            journal=registry.parent/'.vzmk-operations'/d['id']/'journal.json'
            if journal.is_file():recover(journal)
            raise
    approved_facts=d['facts']|{'documents_reviewed':confirmation.get('reviewed') is True,
                               'direct_issue_confirmed':confirmation.get('direct_issue_confirmed') is True}
    if d['facts'].get('simple_ui'):
        if confirmation.get('approved') is not True:
            raise Stop('Нет итогового подтверждения полномочий и текущих результатов.')
        approved_facts.update(confirmed=True,authorized=True,forms_approved=True)
    owner=None
    if d['facts'].get('owner_confirmation_required'):
        from .owner_control import require_declaration
        owner=require_declaration(d,confirmation)
        approved_facts['owner_control_confirmation']=owner
    factual.validate(approved_facts,v,d['project'],d['number'],
                     d['cfg'].get('training',False),True,control_confirmation=owner)
    if d.get('accounting'):
        from .coordinated import commit as commit_accounting
        try:
            return commit_accounting(d,prepared,released,confirmation,approved_facts)
        except Exception:
            if d.get('amendment'):
                journal=Path(d['registry']).parent/'.vzmk-operations'/d['id']/'journal.json'
                if journal.is_file():recover(journal)
            raise
    with mutex(registry),frozen(p for p in d['fingerprints'] if p!=str(registry)):
        from .project_visibility import ensure_open
        ensure_open(d['cfg'],d['project'])
        if pending(registry):raise Stop('Незавершённая операция: используйте восстановление.')
        if target.exists():raise Stop('Папка уже существует, перезапись запрещена.')
        token=d['id'];stage=registry.parent/'.vzmk-operations'/token
        from .service_archive import operation_evidence_writes,require_disk_space,retain_operation_evidence
        publication=target.parent/('.pending-'+token)
        writes=[(stage/'backup.xlsx',registry.stat().st_size),*operation_evidence_writes(stage,run)]
        if d['new']:writes.append((stage/'candidate.xlsx',Path(prepared['registry']).stat().st_size))
        writes.extend((publication/Path(o['path']).name,Path(o['path']).stat().st_size) for o in released['outputs'])
        require_disk_space(writes)
        stage.mkdir(parents=True,exist_ok=False)
        backup=stage/'backup.xlsx';candidate=stage/'candidate.xlsx';journal=stage/'journal.json'
        state={'id':token,'phase':'STARTED','registry':str(registry),'target':str(target),
            'backup':str(backup),'original_sha256':d['fingerprints'][str(registry)],'new':d['new'],'plan':str(path),
            'project':d['project'],'number':d['number'],
            'evidence':retain_operation_evidence(stage,run,d,prepared=prepared,confirmation=confirmation,released=released)}
        journal_write(journal,state)
        try:
            with locked_file(registry,writable=d['new']) as original:
                if hashlib.sha256(original).hexdigest()!=state['original_sha256']:raise Stop('SHA реестра изменился перед выпуском.')
                verify_pins({p:h for p,h in d['fingerprints'].items() if p!=str(registry)})
                with backup.open('xb') as f:f.write(original);f.flush();os.fsync(f.fileno())
                if sha(backup)!=state['original_sha256']:raise Stop('SHA резервной копии не совпал.')
                state['phase']='BACKUP_VERIFIED';journal_write(journal,state)
                target.parent.mkdir(parents=True,exist_ok=True)
                private=target.parent/('.pending-'+token);private.mkdir(exist_ok=False)
                out=[]
                for o in released['outputs']:
                    destination=private/Path(o['path']).name;shutil.copyfile(o['path'],destination)
                    if sha(destination)!=released['fingerprints'][o['path']]:raise Stop('Изменилась копия документа.')
                    out.append(o|{'path':str(destination)})
                state['output_hashes']={Path(o['path']).name:sha(o['path']) for o in out}
                state['pending']=str(private)
                if d['new']:
                    shutil.copyfile(prepared['registry'],candidate)
                    if sha(candidate)!=prepared['snapshot_sha256']:raise Stop('Копия реестра изменилась.')
                    verify_registry(backup,candidate,d['project'],d['number'],v,date.fromisoformat(d['date']))
                    state['candidate_sha256']=sha(candidate)
                save(private/'ISSUE.json',{'project':d['project'],'number':d['number'],'training':bool(d['cfg'].get('training')),
                    'facts':approved_facts if d['facts'].get('simple_ui') else d['facts'],
                    'approved_at':confirmation['created_at'],
                    'files':state['output_hashes'],'source_registry_sha256':state['original_sha256']})
                state['issue_sha256']=sha(private/'ISSUE.json')
                state['phase']='PUBLISH_INTENT';journal_write(journal,state)
                private.rename(target)
                state['phase']='DOCUMENTS_PUBLISHED';journal_write(journal,state)
                if d['new']:
                    state['phase']='REPLACE_INTENT';journal_write(journal,state)
                    atomic_replace(candidate,registry,backup=stage/'replaced_original.xlsx')
                    state['phase']='REGISTRY_REPLACED';journal_write(journal,state)
            if d['new']:verify_registry(backup,registry,d['project'],d['number'],v,date.fromisoformat(d['date']))
            elif sha(registry)!=state['original_sha256']:raise Stop('Изменился реестр существующего паспорта.')
            state['phase']='NEEDS_READBACK';journal_write(journal,state)
            return {'status':'PASS','state':'ТРЕБУЕТСЯ ПРОВЕРКА OFFICE','folder':str(target),'backup':str(backup),'journal':str(journal),'training':bool(d['cfg'].get('training'))}
        except BaseException as exc:
            state['error']=str(exc)
            if state['phase']=='STARTED':state['phase']='ABORTED'
            # Keep intent: a crash at ANY boundary is recoverable by hash inspection.
            journal_write(journal,state)
            raise Stop('Выпуск не завершён. Используйте восстановление: '+str(journal)+'; '+str(exc)) from exc

def post_commit_context(journal):
    """Bind the after-write exception to this sealed, confirmed transaction.

    load_plan intentionally cannot be used here: its source pins describe
    the originals, which the confirmed commit has already replaced.
    """
    # This exception is provisional until the sealed NEEDS_READBACK context,
    # exact journal location and confirmed plan below have all been validated.
    journal=post_commit_path(journal);s=journal_read(journal)
    if s['phase']!='NEEDS_READBACK':raise Stop('Неверная фаза проверки.')
    from .service_archive import operation_evidence
    files=operation_evidence(journal,s,legacy_post_commit=True)
    plan=Path(s['plan']);d=read(files['plan.json']);seal=d.get('seal')
    if d.get('schema')!='VZMK_PRODUCTION_PLAN_1' or digest({k:v for k,v in d.items() if k!='seal'})!=seal:
        raise Stop('План повреждён.')
    if (s['id']!=d['id'] or not plan.is_absolute() or plan.name!='plan.json'
            or ('evidence' not in s and plan!=local_root()/'jobs'/d['id']/'plan.json')
            or str(plan.parent)!=d['run'] or s['registry']!=d['registry']
            or s['registry']!=d['cfg']['registry'] or s['target']!=d['target']):
        raise Stop('Пути транзакции не совпадают с защищённым планом.')
    if s.get('previous_target')!=(d.get('date_change') or {}).get('previous_target'):
        raise Stop('Прежний путь документа не совпадает с защищённым планом.')
    registry=Path(s['registry'])
    if not registry.is_absolute() or journal!=registry.parent/'.vzmk-operations'/s['id']/'journal.json':
        raise Stop('Журнал вне папки операций выбранного реестра.')
    prepared=read(files['prepared.json']);verified=read(files['verified.json'])
    confirmation=read(files['confirmation.json']);released=read(files['release.json'])
    if (any(v.get('plan_seal')!=seal for v in (prepared,verified,confirmation,released))
            or confirmation.get('verified_sha256')!=sha(files['verified.json'])
            or not (confirmation.get('reviewed') is True or confirmation.get('direct_issue_confirmed') is True)
            or (confirmation.get('direct_issue_confirmed') is True and confirmation.get('approved') is not True)
            or d['facts'].get('simple_ui') and confirmation.get('approved') is not True):
        raise Stop('Нет действительного подтверждения транзакции.')
    if 'changed_documents' in (d.get('date_change') or {}):
        from .date_change import require_owner_confirmation
        require_owner_confirmation(d,confirmation)
    if s.get('participants'):
        expected={'registry':d['registry'],'catalog':d['accounting']['catalog'],'uzk':d['accounting']['uzk']}
        items=s['participants']
        if (len(items)!=3 or {i['role'] for i in items}!=set(expected)
                or len({i['path'] for i in items})!=3):raise Stop('Повреждены участники транзакции.')
        candidates={i['role']:i for i in prepared['accounting']}
        candidates['registry']={'path':d['registry'],'candidate':prepared['registry'],
            'original_sha256':d['fingerprints'][d['registry']], 'candidate_sha256':prepared['snapshot_sha256']}
        for item in items:
            bound=candidates[item['role']];p=Path(item['path'])
            if (item['path']!=expected[item['role']] or not p.is_absolute()
                    or item['backup']!=str(journal.parent/('backup-'+item['role']+p.suffix))
                    or any(item[k]!=bound[k] for k in ('path','candidate','original_sha256','candidate_sha256'))
                    or item['original_sha256']!=d['fingerprints'][item['path']]):
                raise Stop('Участник не совпадает с защищённым планом.')
        reg=next(i for i in items if i['role']=='registry')
        if s.get('candidate_sha256')!=reg['candidate_sha256'] or s.get('new') is not True:
            raise Stop('Кандидат реестра не совпадает с журналом.')
    elif s.get('candidate_sha256',s['original_sha256'])!=(prepared['snapshot_sha256'] if s['new'] else d['fingerprints'][d['registry']]):
        raise Stop('Кандидат реестра не совпадает с планом.')
    # Only the confirmed journal and participant files use the after-write
    # exception. Plan, documents and backups retain strict hardlink checks.
    registry=post_commit_path(registry);target=safe(s['target'])
    if str(registry)!=s['registry']:raise Stop('Неточный путь участника транзакции.')
    for item in s.get('participants',[]):
        if str(post_commit_path(item['path']))!=item['path']:raise Stop('Неточный путь участника транзакции.')
        if sha(post_commit_path(item['backup']))!=item['original_sha256']:raise Stop('Резервная копия повреждена '+item['role'])
    if any(Path(name).name!=name for name in s['output_hashes']):raise Stop('Неверный путь документа.')
    if sha(post_commit_path(target/'ISSUE.json'))!=s.get('issue_sha256'):raise Stop('Изменены сведения о выпуске.')
    return s,d,registry,target


def readback(journal, *, expected_state=None):
    report('Проверяются хеши опубликованного комплекта и учёта')
    s,d,registry,target=post_commit_context(journal)
    if expected_state is not None and digest(s)!=expected_state:
        raise Stop('Состояние изменилось после подтверждения. Откройте диагностику заново.')
    if s.get('participants'):
        from .coordinated import verify_current,native_readback
        verify_current(s);native_readback(s,d)
    if sha(registry)!=(s['candidate_sha256'] if s['new'] else s['original_sha256']):raise Stop('Реестр изменился после записи.')
    for name,h in s['output_hashes'].items():
        if sha(post_commit_path(target/name))!=h:raise Stop('Изменён документ: '+name)
    with excel_session() as app:
        b=app.Workbooks.Open(str(registry),UpdateLinks=0,ReadOnly=True,AddToMru=False)
        try:
            r=read_registry(registry)
            found=[e for e in r.projects[d['project']] if e['number']==d['number']]
            if len(found)!=1 or b.Worksheets(r.sheet).Cells(found[0]['row'],r.columns['number']).Value2!=d['number']:raise Stop('Excel: новая строка не подтверждена.')
            if d.get('date_change'):
                from .history_binding import appendix_accounting
                expected=d['amendment']['quantities']
                appendix=target/(model.filename(d['number'])+' - appendix.xlsx')
                if appendix_accounting(appendix,found[0])['quantities']!=expected:
                    raise Stop('После изменения даты исходный состав отгрузки не совпал.')
        finally:b.Close(SaveChanges=False)
    from .service_archive import operation_evidence
    released=read(operation_evidence(journal,s,names=('release.json',))['release.json'])
    from .print_pdf import verify_package_print,verify_print_pdf
    if 'evidence' in s:
        outputs=released['outputs']
        names=[Path(item['path']).name for item in outputs]
        if len(set(names))!=len(names) or set(names)!=set(s['output_hashes']):
            raise Stop('Опубликованные документы не совпадают с защищённым манифестом.')
        released={**released,'outputs':[item|{'path':str(target/name)} for item,name in zip(outputs,names)]}
    print_manifest=verify_package_print(released,target.name,uzk_required=d.get('uzk_required',True))
    name=print_manifest['filename']
    if name not in s['output_hashes'] or s['output_hashes'][name]!=print_manifest['sha256']:
        raise Stop('Сводный PDF не совпадает с манифестом выпуска.')
    if 'evidence' not in s:verify_print_pdf(target/name,expected_pages=print_manifest['pages'])
    docs=[{'path':str(target/name),'role':name.rsplit(' - ',1)[-1].rsplit('.',1)[0]}
          for name in s['output_hashes'] if not name.lower().endswith('.pdf')]
    report('Word и Excel повторно открывают опубликованные документы')
    office.verify_documents(docs,d['number'],d['cfg'].get('training',False),False)
    return {'status':'PASS','task':'readback','plan':s['plan'],'journal':str(journal),
            'print_pdf_pages':print_manifest['pages']}

def complete(journal,readback_result,*,expected_state=None):
    journal=post_commit_path(journal);s,d,registry,target=post_commit_context(journal)
    if expected_state is not None and digest(s)!=expected_state:
        raise Stop('Состояние изменилось после подтверждения. Откройте диагностику заново.')
    supervisor_proof(readback_result,'readback',s['plan'])
    if s.get('participants'):
        if s['phase']!='NEEDS_READBACK':raise Stop('Неверная фаза завершения.')
        from .coordinated import complete as complete_accounting
        return complete_accounting(journal,s)
    with mutex(registry,post_commit=True),locked_file(registry) as current:
        require_current_journal(journal, s)
        if s['phase']!='NEEDS_READBACK':raise Stop('Неверная фаза завершения.')
        if hashlib.sha256(current).hexdigest()!=(s['candidate_sha256'] if s['new'] else s['original_sha256']):raise Stop('Реестр изменился после проверки.')
        for name,h in s['output_hashes'].items():
            if sha(post_commit_path(safe(s['target'])/name))!=h:raise Stop('Документ изменился после проверки.')
        print_name=Path(s['target']).name+'.pdf'
        if print_name not in s['output_hashes']:
            raise Stop('Не найден проверенный сводный PDF. Завершение запрещено.')
        s['phase']='COMPLETE';journal_write(journal,s)
    return {'status':'PASS','state':'ГОТОВО','folder':s['target'],'journal':str(journal),
            'backup':s['backup'],'print_pdf':str(Path(s['target'])/print_name)}

def recover(journal, *, expected_state=None, expected_hashes=None, expected_folders=None):
    journal=safe(journal);s=journal_read(journal);registry=safe(s['registry'])
    if expected_state is not None and digest(s)!=expected_state:
        raise Stop('Состояние изменилось после подтверждения. Откройте диагностику заново.')
    if journal.parent.parent!=registry.parent/'.vzmk-operations' or journal.parent.name!=s['id']:raise Stop('Журнал вне папки операций выбранного реестра.')
    if s['phase']=='COMPENSATED':return {'status':'PASS','phase':'COMPENSATED'}
    if s['phase']=='COMPENSATING':
        from .compensation import recover_interrupted
        return recover_interrupted(journal)
    if s.get('participants'):
        from .coordinated import recover as recover_accounting
        if expected_hashes is None:return recover_accounting(journal,s)
        return recover_accounting(journal,s,expected_hashes=expected_hashes,expected_folders=expected_folders)
    if s['phase'] in ('COMPLETE','ROLLED_BACK','ABORTED'):return {'status':'PASS','phase':s['phase']}
    backup=journal.parent/'backup.xlsx'
    if not backup.exists() and s['phase']=='STARTED':
        with mutex(registry),locked_file(registry,writable=True) as current:
            require_current_journal(journal, s)
            if hashlib.sha256(current).hexdigest()!=s['original_sha256'] or Path(s['target']).exists():raise Stop('Неизвестное состояние до резервного копирования.')
            s['phase']='ABORTED';journal_write(journal,s)
        return {'status':'PASS','phase':'ABORTED'}
    if safe(s['backup'])!=backup or not backup.is_file() or sha(backup)!=s['original_sha256']:raise Stop('Резервная копия отсутствует/повреждена. Ручная проверка; запись запрещена.')
    with mutex(registry),locked_file(registry,writable=True) as current:
        require_current_journal(journal, s)
        h=hashlib.sha256(current).hexdigest()
        if h not in (s['original_sha256'],s.get('candidate_sha256')):raise Stop('Реестр изменён другим пользователем. Откат запрещён.')
        target=safe(s['target'])
        unpublish_for_recovery(journal.parent, s, target, target.exists())
        if h!=s['original_sha256']:
            restore=journal.parent/('restore_'+uuid4().hex+'.xlsx');shutil.copyfile(backup,restore)
            atomic_replace(restore,registry,backup=journal.parent/('pre_restore_'+uuid4().hex+'.xlsx'))
        if h!=s['original_sha256'] and sha(registry)!=s['original_sha256']:raise Stop('Не совпал SHA восстановленного реестра.')
        s['phase']='ROLLED_BACK';journal_write(journal,s)
        return {'status':'PASS','phase':'ROLLED_BACK','journal':str(journal),'registry_sha256':s['original_sha256']}
