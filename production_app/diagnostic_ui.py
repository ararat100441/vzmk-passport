"""Connect typed diagnostic proposals to the existing Passport window."""

from pathlib import Path
from tkinter import filedialog, messagebox, TclError

from . import core, diagnostic_actions, diagnostic_dialog, diagnostic_history, diagnostic_recovery, model
from . import VERSION
from .diagnostics import accounting_state, diagnose, request_details
from .storage import Stop, read


def _variable(app, name, default=''):
    value = getattr(app, name, None)
    return value.get() if value is not None and hasattr(value, 'get') else default


def _context(app, request, extra):
    data = {
        'version': VERSION, 'project': _variable(app, 'project'),
        'number': _variable(app, 'number'),
    }
    data.update(request_details(request))
    data.update(extra or {})
    return {key: value for key, value in data.items() if value is not None and value != ''}


def _known_journal(cfg, details, request, task):
    if not cfg.get('registry'):
        return None
    selected = details.get('journal') or request.get('journal')
    if not selected and request.get('diagnostic_plan'):
        selected = request['diagnostic_plan'].get('journal')
    if selected:
        path = Path(selected)
        if path.parent.parent != Path(cfg['registry']).absolute().parent/'.vzmk-operations':
            return None
        return path
    pending = core.pending(cfg['registry'])
    if len(pending) == 1:
        candidate=core.journal_read(pending[0])
        if (task in {'check', 'check-date', 'readback', 'complete', 'commit', 'recover'}
                or details.get('project') and details['project']==candidate.get('project')):
            return pending[0]
    return None


def propose(app, diagnosis, request, task):
    cfg = getattr(app, 'cfg', None)
    if not isinstance(cfg, dict) or getattr(app, 'active', None):
        return None, None, None
    details = diagnosis['details']
    project = details.get('project') or _variable(app, 'project')
    key = diagnosis['code']
    base = {'cfg': cfg, 'project': project, 'settings': app.settings_path()}
    recovery_errors = {'PENDING', 'TRANSACTION', 'TRANSACTION_READBACK', 'HARDLINK', 'FILE_LOCK'}
    if (key in recovery_errors or key == 'OFFICE' and task in {'readback','complete'}) and cfg.get('registry'):
        journal = _known_journal(cfg, details, request, task)
        if journal is not None:
            state = core.journal_read(journal)
            phase = state['phase']
            details.update(journal=str(journal), phase=phase)
            for field in ('project', 'number'):
                if state.get(field):
                    details[field] = state[field]
            if phase in {'COMPLETE', 'ROLLED_BACK', 'COMPENSATED', 'ABORTED'}:
                return None, None, None
            action = 'resume' if phase == 'NEEDS_READBACK' else 'rollback'
            plan = diagnostic_recovery.preview(cfg['registry'], journal, action)
            return 'A8', plan, None
        if key != 'FILE_LOCK':
            return None, None, None
    if key in {'CATALOG_COLUMNS_MISSING', 'CATALOG_STRUCTURE', 'CATALOG_HISTORY'} and project:
        path = details.get('catalog') or model.profile(cfg, project).get('catalog')
        if not path:
            return None, None, None
        if key == 'CATALOG_COLUMNS_MISSING':
            if details.get('repairable_suffix') is not True:
                return None, None, None
            plan = diagnostic_history.preview(cfg, project, path)
            return 'history', plan, None
        return 'A6', diagnostic_actions.preview('A6', **base, path=path), None
    if key == 'CATALOG_MISSING' and project:
        return 'A5', diagnostic_actions.preview('A5', **base), None
    if key == 'PROJECT_CLOSED' and project:
        return 'A2', diagnostic_actions.preview('A2', **base), None
    if key == 'CATALOG_SELECTION' and project:
        return None, None, 'catalog'
    if key == 'SETTINGS_PATH':
        return None, None, 'settings'
    if key == 'SOURCE_SELECTION' and project:
        return None, None, 'passport'
    if key in {'INPUT_CHANGED', 'NEXT_NUMBER', 'FILE_LOCK'} and project:
        if task not in {None, 'check', 'prepare', 'verify', 'preview', 'release', 'draft'}:
            return None, None, None
        raw_date = _variable(app, 'shipment_date')
        from datetime import datetime
        day = datetime.strptime(raw_date, '%d.%m.%Y').date().isoformat() if raw_date else ''
        plan = diagnostic_actions.preview(
            'A3', **base, number=_variable(app, 'number'), new=_variable(app, 'new', False),
            shipment_date=day, vom=_variable(app, 'vom'))
        return 'A3', plan, None
    if key == 'PDF_OPEN' and details.get('file'):
        path = Path(details['file'])
        draft = path.parent/'DRAFT.json'
        journal = details.get('journal')
        if draft.is_file():
            plan = diagnostic_actions.preview('A7', **base, path=str(path), draft=str(draft))
        elif journal:
            plan = diagnostic_actions.preview('A7', **base, path=str(path), journal=journal)
        elif app.plan:
            plan = diagnostic_actions.preview('A7', **base, path=str(path), plan=app.plan)
        else:
            return None, None, None
        return 'A7', plan, None
    return None, None, None


def execute(app, action, plan, parent, *, success=None):
    if app.active or getattr(app, '_diagnostic_action_running', False):
        return
    app._diagnostic_action_running = True
    task = None
    try:
        if action == 'A8':
            task = 'recovery'
            journal = plan['journal']
            worker = diagnostic_recovery.RECOVERY_TASKS[plan['action']]

            def finished(report):
                if plan['action'] == 'resume':
                    app.invalidate()
                    text='Контрольное чтение завершено. Выпуск подтверждён. '+str(report['folder'])
                    app.write(text)
                    messagebox.showinfo('Восстановление', text, parent=app.root)
                    app.refresh()
                else:
                    app.invalidate()
                    app.write('Откат подтверждён. Откройте новую проверку. '+str(report.get('journal', '')))
                    messagebox.showinfo('Восстановление', 'Откат подтверждён. Можно выполнить новую проверку.',
                                        parent=app.root)
                    app.refresh()

            if worker == 'readback':
                app.run(worker, {'diagnostic_plan': plan},
                        lambda result: app.run('complete', {'journal': journal, 'readback_result': app.result_path,
                                                            'expected_state': plan['state_digest']}, finished))
            else:
                app.run(worker, {'diagnostic_plan': plan}, finished)
            return
        task = 'repair-apply' if action in {'A1', 'A2', 'A5', 'A6', 'history'} else 'repair-plan'
        if action == 'history':
            result = diagnostic_history.apply(plan)
        else:
            result = diagnostic_actions.apply(plan)
        if success is not None:
            success(result)
        else:
            apply_to_app(app, action, result)
        text = result['message']
        app.write(text)
        messagebox.showinfo('Результат исправления', text, parent=parent if parent.winfo_exists() else app.root)
    except Exception as exc:
        details = {'file': plan.get('path'), 'journal': plan.get('journal')}
        app.error(exc, parent=parent, task=task, context=details, allow_repair=False)
    finally:
        app._diagnostic_action_running = False


def apply_to_app(app, action, result):
    if action in {'A1', 'A2'} and 'cfg' in result:
        app.cfg = result['cfg']
    if action == 'A7':
        return
    if action == 'A4':
        from .shipment_input import normalize
        shipment = normalize(result['shipment'])
        app.vom.set(result['path'])
        app.shipment_rows = shipment.rows
        app.vom_summary.set(shipment.summary())
    app.invalidate()
    if action in {'A1', 'A2'}:
        app.refresh()
    elif action == 'A3':
        requested = result.get('number')
        registry = app.refresh()
        if registry is not None and not app.new.get() and requested in app.numbers['values']:
            app.number.set(requested)


def confirm(app, action, parent, *, project=None, success=None, before_apply=None, **data):
    project = project or _variable(app, 'project')
    try:
        plan = diagnostic_actions.preview(action, cfg=app.cfg, settings=app.settings_path(),
                                          project=project, **data)
    except Exception as exc:
        problem=diagnose(exc, task='repair-plan', context={'catalog':data.get('path')})
        app.error(problem, parent=parent, task='repair-plan',
                  context={'project':project, 'catalog':data.get('path')},
                  allow_repair=problem['code']=='PENDING' or action=='A6' and problem['code']=='CATALOG_COLUMNS_MISSING')
        return
    if diagnostic_dialog.show_action(parent, plan):
        try:
            if before_apply is not None:
                before_apply()
        except (Stop, TclError) as exc:
            app.error(exc, parent=parent, task='repair-plan', allow_repair=False)
            return
        execute(app, action, plan, parent, success=success)


def guarded_recovery(app, journal, phase):
    action = 'resume' if phase == 'NEEDS_READBACK' else 'rollback'
    try:
        diagnostic_recovery.preview(app.cfg['registry'], journal, action)
    except Exception:
        # This journal remains available in the original recovery workflow.
        return False
    issue = Stop('Есть незавершённая операция. Откройте восстановление: '+str(journal),
                 diagnostic_code='PENDING', journal=str(journal), phase=phase)
    present(app, issue, app.root, task='recover', request={'journal':str(journal)})
    return True


def present(app, error, parent, *, task=None, context=None, request=None, allow_repair=True):
    request = request or {}
    data = _context(app, request, context)
    diagnosis = diagnose(error, task=task, context=data)
    app.write(diagnosis['raw'])
    action = plan = chooser = None
    if allow_repair and diagnosis['code'] != 'UNKNOWN':
        try:
            action, plan, chooser = propose(app, diagnosis, request, task)
        except Exception as exc:
            if diagnosis['code'] in {'CATALOG_COLUMNS_MISSING', 'PENDING', 'TRANSACTION', 'HARDLINK'}:
                diagnosis['details']['Почему исправление недоступно'] = str(exc)
    diagnosis['state'] = accounting_state(diagnosis['code'], task, diagnosis['details'])
    options = []
    rollback = None
    if plan:
        options.append('Согласен, исправить')
        if action == 'A8' and plan['action'] == 'resume':
            try:
                rollback = diagnostic_recovery.preview(plan['registry'], plan['journal'], 'rollback')
            except (OSError, ValueError, KeyError, Stop):
                pass
            if rollback:
                options.append('Показать условия отката…')
    if chooser == 'settings' and parent is not app.root:
        chooser = None
    if chooser:
        options.append({'catalog': 'Выбрать справочник…', 'passport': 'Выбрать паспорт…',
                        'settings': 'Настройки путей…'}[chooser])
    response = diagnostic_dialog.show_diagnosis(parent, diagnosis, offers=options, plan=plan)
    if response == 1 and rollback:
        if diagnostic_dialog.show_action(parent, rollback):
            execute(app, 'A8', rollback, parent)
        return
    if response != 0:
        return
    if plan:
        execute(app, action, plan, parent)
    elif chooser == 'settings':
        if parent is app.root:
            app.settings()
    elif chooser == 'passport':
        from tkinter import simpledialog
        selected = simpledialog.askstring('Исходный паспорт', 'Номер утверждённого исходного паспорта этого объекта.',
                                          parent=parent)
        if selected:
            confirm(app, 'A1', parent, passport=selected.strip())
    elif chooser == 'catalog':
        chosen = filedialog.askopenfilename(parent=parent, title='Действующий справочник объекта',
                                            filetypes=[('Справочник XLSX', '*.xlsx')])
        if chosen:
            confirm(app, 'A1', parent, catalog=chosen)
