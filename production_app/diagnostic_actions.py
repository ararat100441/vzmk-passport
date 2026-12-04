"""Confirmed local repair commands. No release, debit or return entry point."""
import hashlib
import os
import tempfile
from contextlib import ExitStack
from datetime import date
from pathlib import Path
from uuid import uuid4
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from passport_app.excel import atomic_replace, locked_file
from stage8_closure.storage import frozen

from . import catalog_ledger, core, model, project_catalog
from .diagnostic_guard import check_repair_records, settings_snapshot
from .external_open import open_external
from .first_passport import archive_root_for_project, discover_first_passport_for_config
from .history_binding import appendix_accounting
from .path_config import apply_settings
from .print_pdf import verify_print_pdf
from .project_visibility import closed_projects, ensure_open
from .shared_uzk import planned_control, read_shared_uzk
from .shipment_input import parse_tsv, write_internal
from .storage import Stop, digest, local_root, mutex, pins, read, safe, save, sha, verify_pins

SCHEMA = 'VZMK_DIAGNOSTIC_REPAIR_1'
_SETTINGS = ('registry', 'output', 'uzk_registry')
_CHANGED = 'Данные изменились после показа. Проверьте новое предложение и подтвердите его заново.'


def _no_pending(registries):
    for registry in registries:
        waiting = core.pending(registry)
        if waiting:
            raise Stop('Есть незавершённая операция. Откройте восстановление: ' + str(waiting[0]),
                       diagnostic_code='PENDING', journal=str(waiting[0]))


def _root(cfg, project):
    base = archive_root_for_project(cfg.get('first_passport_documents') or cfg['output'], project)
    if not safe(base).is_dir():
        raise Stop('Папка рабочих документов не найдена.')
    candidates = [safe(p) for p in base.iterdir() if p.name.casefold() == project.casefold() and p.is_dir()]
    if len(candidates) != 1 or candidates[0].parent != base:
        raise Stop('Не найдена единственная существующая папка выбранного проекта.')
    return candidates[0]


def _project(cfg, project):
    registry = model.read_registry(cfg['registry'])
    if project not in registry.projects:
        raise Stop('Выберите зарегистрированный объект.')
    return registry, model.select(registry, project)


def _same_path(left, right):
    return left and right and safe(left) == safe(right)


def _pin(plan, path):
    plan['pins'].update(pins([path]))


def _add_change(plan, field, old, new):
    if old != new:
        plan['changes'].append(f'{field}: {old or "(не задано)"} → {new or "(не задано)"}')


def _settings_plan(plan, cfg, data):
    setting = safe(plan['settings'])
    check_repair_records(setting)
    present = setting.is_file()
    if setting.exists() and not present:
        raise Stop('Рабочие настройки недоступны.')
    if present:
        _pin(plan, setting)
        old = read(setting)
        if not isinstance(old, dict):
            raise Stop('Рабочие настройки не прочитаны.')
        if any(old.get(k) != cfg.get(k) for k in ('registry', 'uzk_registry', 'training')):
            raise Stop('Рабочие настройки изменились. Сначала откройте окно настроек заново.')
    else:
        old = dict(cfg)
    new = dict(old)
    action, project = plan['action'], plan['project']

    if action == 'A2':
        _project(cfg, project)
        if project not in closed_projects(old):
            raise Stop('Объект уже доступен в рабочем списке.')
        registry = safe(old['registry'])
        scope = str(registry).casefold()
        values = dict(old['closed_projects'])
        values[scope] = sorted(set(values[scope]) - {project})
        new['closed_projects'] = values
        plan['changes'].append(f'Восстановить видимость объекта «{project}» в списке реестра {registry}.')
    elif data.get('catalog'):
        root = _root(cfg, project)
        _project(cfg, project)
        chosen = safe(data['catalog'])
        catalog = project_catalog.resolve_catalog(root, project, chosen)
        _pin(plan, catalog)
        catalog_ledger.read_assignments(catalog, plan['pins'][str(catalog)])
        book = load_workbook(catalog, read_only=True)
        try:
            if catalog_ledger.is_ledger(book) and catalog_ledger.metadata(book)['project'] != project:
                raise Stop('Справочник учёта другого проекта.')
        finally:
            book.close()
        new['catalog_choices'] = {**old.get('catalog_choices', {}), project: str(catalog)}
        _add_change(plan, 'Справочник объекта', old.get('catalog_choices', {}).get(project), str(catalog))
    elif data.get('passport'):
        _, selected = _project(cfg, project)
        number = str(data['passport'])
        proposed = {**cfg, 'source_passports': {**cfg.get('source_passports', {}), project: number}}
        inventory = discover_first_passport_for_config(proposed, selected)
        if not inventory['sources'].get('appendix'):
            raise Stop('Приложение №1 выбранного исходного паспорта не подтверждено.')
        for ref in inventory['sources'].values():
            _pin(plan, ref['path'])
        new['source_passports'] = {**old.get('source_passports', {}), project: number}
        _add_change(plan, 'Исходный паспорт', old.get('source_passports', {}).get(project), number)
        plan['changes'].append('Папка источника: ' + str(inventory['passport_root']))
    else:
        if not all(data.get(key) for key in _SETTINGS):
            raise Stop('Требуются три явно выбранных рабочих пути.')
        if cfg.get('training') and _same_path(old.get('registry'), data['registry']):
            raise Stop('Для выхода из учебного режима явно выберите рабочий реестр.')
        new = apply_settings(old, **{key: data[key] for key in _SETTINGS},
                             installed_root=data.get('installed_root'))
        for key in ('registry', 'uzk_registry'):
            _pin(plan, new[key])
        model.validate_paths(new)
        registry = model.read_registry(new['registry'])
        model.columns(registry)
        read_shared_uzk(new['uzk_registry'])
        for key, label in (('registry', 'Реестр ВЗМК'), ('output', 'Рабочие документы'),
                           ('uzk_registry', 'Общий УЗК'), ('first_passport_documents', 'Архив паспортов'),
                           ('documents', 'Служебные формы'), ('training', 'Учебный режим'),
                           ('auto_first_passport', 'Поиск исходного паспорта'),
                           ('use_shared_uzk', 'Использовать общий УЗК')):
            _add_change(plan, label, old.get(key), new[key])

    if not plan['changes'] or old == new and present:
        raise Stop('Выбранные настройки уже сохранены.')
    registries = {str(safe(c['registry'])) for c in (old, new) if c.get('registry')}
    for registry in registries:
        if Path(registry).is_file():
            _pin(plan, registry)
    plan['registries'] = sorted(registries)
    plan['after'] = new
    plan['settings_request'] = {
        key: str(value) for key, value in data.items()
        if key in (*_SETTINGS, 'catalog', 'passport', 'installed_root') and value is not None
    }
    plan['target'] = str(setting)
    plan['files'] = [str(setting)]


def _refresh_plan(plan, cfg, data):
    request = data.get('request') or {}
    project = plan['project']
    raw, selected = _project(cfg, project)
    number = data.get('number') or request.get('number')
    is_new = bool(data.get('new', request.get('new', True)))
    if is_new:
        if any(str(entry['number']) == number for entry in raw.projects[project]):
            raise Stop('Паспорт '+str(number)+' уже записан. Проверьте журнал выпуска.')
        stamp = data.get('shipment_date') or request.get('facts', {}).get('shipment_date')
        if stamp:
            selected = model.for_issue(selected, date.fromisoformat(stamp))
        plan['number'] = selected.next_number
        _add_change(plan, 'Номер новой заявки', number, selected.next_number)
    else:
        if sum(str(e['number']) == number for e in raw.projects[project]) != 1:
            raise Stop('Не найден единственный выпущенный паспорт.')
        plan['number'] = number
    plan['changes'].append('Повторно прочитать реестр и сбросить прежнюю проверку заявки.')
    vom = data.get('vom') or request.get('vom')
    if vom:
        _pin(plan, vom)
        shipment = model.visible_vom(vom)
        _add_change(plan, 'Количество в проверенной ВОМ', data.get('previous_quantity'), str(shipment.quantity))
        uzk = cfg.get('uzk_registry')
        if cfg.get('use_shared_uzk') and uzk:
            _pin(plan, uzk)
            control = planned_control(uzk, project, shipment)
            plan['control'] = {mark: value['uzk_quantity'] for mark, value in control.items()}
            if plan['control']:
                plan['changes'].append('Пересчитать план УЗК (шт.): ' + '; '.join(
                    f'{mark} — {count}' for mark, count in plan['control'].items()))
    plan['changes'].append('Следующую подготовку и подтверждение выпуска оператор запускает отдельно.')


def _vom_plan(plan, clipboard):
    shipment = parse_tsv(clipboard)
    plan['clipboard'] = clipboard
    plan['shipment'] = [[None if value is None else str(value) for value in row] for row in shipment.rows]
    path = safe(local_root() / 'vom-inputs' / plan['id'] / 'shipment.xlsx')
    plan['target'] = str(path)
    plan['files'] = [str(path)]
    plan['changes'].append('Создать локальный снимок в схеме: марка, наименование, количество, масса и площадь на 1 шт. и всего. Служебный столбец «Лист №» в снимок не переносится.')
    plan['changes'].append(shipment.summary())
    plan['changes'].extend(
        f'{i}. {row[0]} · {row[1]} · {row[2]} шт. · масса {row[3]} / {row[4]} · площадь {row[5] or "—"} / {row[6] or "—"}'
        for i, row in enumerate(plan['shipment'], 1)
    )


def _history(plan, cfg, *, require_complete):
    project = plan['project']
    registry = model.read_registry(cfg['registry'])
    registered = registry.projects.get(project)
    if registered is None:
        raise Stop('Выберите зарегистрированный объект.')
    expected = {str(e['number']): e for e in registered}
    history = catalog_ledger.registered_history(cfg, project)
    if len(history) != len(expected) or set(h['number'] for h in history) != set(expected):
        raise Stop('Нельзя однозначно сопоставить историю и строки реестра.')
    for h in history:
        if not h.get('complete'):
            if require_complete:
                raise Stop('Не подтверждена история паспорта ' + h['number'])
            continue
        source = safe(h['source'])
        if not source.is_relative_to(_root(cfg, project)):
            raise Stop('Источник истории находится вне папки выбранного объекта.')
        _pin(plan, source)
        checked = appendix_accounting(source, expected[h['number']])
        if checked['quantities'] != h['quantities'] or checked['sha256'] != h['sha256']:
            raise Stop('Приложение №1 не подтвердило историю: ' + h['number'])
    return history


def _history_changes(plan, history, *, first_column=6):
    for column, record in enumerate(history, first_column):
        counts = '; '.join(f'{mark} — {qty}' for mark, qty in sorted(record['quantities'].items()))
        state = ('из ' + record['source'] + ' · ' + (counts or 'нет строк')
                 if record['complete'] else 'доказательство неполное. Количество останется пустым')
        plan['changes'].append(f'{get_column_letter(column)} · Паспорт {record["number"]} от {record["date"]}: {state}')


def _catalog_path(plan, cfg, data, *, create):
    if cfg.get('training'):
        raise Stop('В учебном режиме исправление справочника из рабочего архива недоступно.')
    project = plan['project']
    ensure_open(cfg, project)
    root = _root(cfg, project)
    if data.get('folder') and safe(data['folder']) != root:
        raise Stop('Выбрана папка другого объекта.')
    if create:
        target = safe(root / project_catalog.catalog_name(project))
        _absent_catalog(root, project)
        return target
    pinned = cfg.get('catalog_choices', {}).get(project)
    chosen = project_catalog.resolve_catalog(root, project, pinned)
    if not chosen or data.get('path') and safe(data['path']) != chosen:
        raise Stop('Выберите действующий справочник этого объекта.')
    chosen = safe(chosen)
    check_repair_records(chosen)
    return chosen


def _absent_catalog(root, project):
    allowed = {project_catalog.catalog_name(project).casefold(), 'справочник марок.xlsx'}
    if any(p.name.casefold() in allowed for p in root.iterdir()):
        raise Stop('Справочник или одноимённый элемент уже существует.')


def _plain_catalog(path):
    # openpyxl round-trips basic sheet content. Refuse ancillary parts that it
    # can silently discard or rewrite during a diagnostic operation.
    with ZipFile(path) as archive:
        allowed = {'docProps/app.xml', 'docProps/core.xml', 'xl/theme/theme1.xml', 'xl/styles.xml',
                   'xl/sharedStrings.xml', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels',
                   '_rels/.rels', '[Content_Types].xml'}
        if any(n not in allowed and not (n.startswith('xl/worksheets/sheet') and n.endswith('.xml') and
                                         n.removeprefix('xl/worksheets/sheet').removesuffix('.xml').isdigit())
               for n in archive.namelist()):
            raise Stop('Справочник содержит неподдерживаемые части книги. Автоматическое исправление недоступно.')
    book = load_workbook(path)
    try:
        if book.defined_names or any(s.defined_names or s.protection.sheet or
                                     s.merged_cells.ranges or s.conditional_formatting or
                                     s.data_validations.dataValidation or s.tables or
                                     s.auto_filter.filterColumn or s.auto_filter.sortState
                                     for s in book.worksheets):
            raise Stop('В справочнике обнаружены зависимости, требующие отдельной проверки.')
        main = book.worksheets[0]
        if not catalog_ledger.is_ledger(book):
            headers = tuple(cell.value for cell in main[1])
            if len(book.worksheets) != 1 or headers not in (
                    ('Марка', 'Профиль', '№ АКЗ'), ('Марка', 'Профиль', 'Краска', '№ АКЗ')):
                raise Stop('Исходная структура справочника не поддерживается автоматической подготовкой.')
            if any(cell.data_type == 'f' for row in main for cell in row):
                raise Stop('Исходный справочник содержит формулы.')
            return None
        metadata = catalog_ledger.metadata(book)
        if book.sheetnames != ['Марки и отгрузки', '_VZMK_SOURCE', '_VZMK_LEDGER']:
            raise Stop('Структура листов справочника требует отдельной проверки.')
        marks = [str(main.cell(r, 1).value or '').strip() for r in range(2, main.max_row + 1)]
        if not all(marks) or len(set(marks)) != len(marks):
            raise Stop('Не подтверждён однозначный список марок справочника.')
        catalog_ledger.verify_history_columns(
            main, metadata['history'], path=path, project=metadata['project'],
            rows={mark: row for row, mark in enumerate(marks, 2)}, strict_values=True,
        )
        return metadata
    finally:
        book.close()


def _preserve_confirmed_history(old, observed):
    result = list(observed)
    for index, (previous, record) in enumerate(zip(old, observed)):
        if (previous['number'], previous['date']) != (record['number'], record['date']):
            raise Stop('Изменилась последовательность подтверждённых паспортов справочника.')
        if not previous['complete']:
            continue
        current_issue = not previous.get('source') and previous.get('origin') == 'CONFIRMED_CURRENT_ISSUE'
        provenance = ('quantities',) if current_issue else ('quantities', 'source', 'sha256')
        if any(previous.get(key) != record.get(key) for key in provenance):
            raise Stop('Изменилась подтверждённая история паспорта ' + previous['number'])
        result[index] = previous
    return result


def _catalog_plan(plan, cfg, data):
    create = plan['action'] == 'A5'
    target = _catalog_path(plan, cfg, data, create=create)
    if not create:
        _pin(plan, target)
        metadata = _plain_catalog(target)
    history = _history(plan, cfg, require_complete=not create)
    plan['history'] = history
    plan['target'] = str(target)
    plan['files'] = [str(target)]
    if create:
        plan['changes'].append('Создать справочник с пустыми проектными количествами и назначениями.')
        _history_changes(plan, history)
        return
    if metadata is None:
        plan['changes'].append('Добавить лист «Марки и отгрузки»; сохранить исходные назначения на служебном листе. Проектное количество B будет пустым.')
        _history_changes(plan, history)
    else:
        old = metadata['history']
        if metadata['project'] != plan['project'] or len(history) < len(old):
            raise Stop('Выбранный справочник не соответствует истории объекта.')
        plan['history'] = _preserve_confirmed_history(old, history)
        for index, record in enumerate(history):
            if index >= len(old) or not old[index]['complete']:
                _history_changes(plan, [record], first_column=6 + index)
        if not plan['changes']:
            raise Stop('Подтверждённая история уже записана в справочнике.')
    plan['legacy'] = metadata is None
    # Build the private candidate before consent to show every exact E edit.
    with tempfile.TemporaryDirectory(prefix='vzmk-diagnostic-preview-') as temporary:
        changes, _ = _build_catalog(target, Path(temporary) / 'candidate.xlsx', plan)
    plan['balance_changes'] = changes
    for edit in changes:
        before = 'пусто' if edit['before'] is None else edit['before']
        plan['changes'].append(f"Марка {edit['mark']}, {edit['cell']}: {before} → {edit['after']}. {edit['basis']}")


def _pdf_plan(plan, cfg, data):
    path = safe(data['path'])
    _pin(plan, path)
    if data.get('plan'):
        official = core.load_plan(data['plan'])
        owner = official.get('project')
        for name, fingerprint in official['fingerprints'].items():
            plan['pins'][name] = fingerprint
        _pin(plan, data['plan'])
        run = Path(official['run'])
        evidence = safe(run / 'preview.json')
        verified = safe(run / 'verified.json')
        _pin(plan, evidence)
        _pin(plan, verified)
        current = read(evidence)
        if (safe(current['pdf']) != path or not path.is_relative_to(run)
                or current['plan_seal'] != official['seal'] or current['verified_sha256'] != sha(verified)
                or current['sha256'] != plan['pins'][str(path)]):
            raise Stop('PDF не подтверждён для выбранного комплекта.')
        pages, status = current['pages'], 'предварительный просмотр'
    elif data.get('draft'):
        evidence = safe(data['draft'])
        _pin(plan, evidence)
        current = read(evidence)
        owner = current.get('project')
        draft_root = safe(local_root() / 'drafts')
        if (evidence.name != 'DRAFT.json' or not evidence.is_relative_to(draft_root)
                or current.get('schema') != 'VZMK_DRAFT_PACKAGE_1'
                or current.get('status') != 'DRAFT_READY' or current.get('official_issue') is not False
                or path.parent != evidence.parent or safe(current['preview_pdf']) != path
                or current['output_fingerprints'].get(str(path)) != plan['pins'][str(path)]):
            raise Stop('PDF не подтверждён как локальный черновик этой заявки.')
        pages, status = current['print_pdf']['pages'], 'черновик'
    elif data.get('journal'):
        evidence = safe(data['journal'])
        _pin(plan, evidence)
        current = core.journal_read(evidence)
        owner = current.get('project')
        path_expected = safe(cfg['registry']).parent / '.vzmk-operations' / current['id'] / 'journal.json'
        folder = safe(current['target'])
        if (current['phase'] != 'COMPLETE' or evidence != path_expected or
                not _same_path(current['registry'], cfg['registry']) or path != folder / (folder.name + '.pdf')
                or current['output_hashes'].get(path.name) != plan['pins'][str(path)]):
            raise Stop('PDF не подтверждён журналом завершённого выпуска.')
        pages, status = None, 'подтверждённый выпуск'
    else:
        raise Stop('Нет проверенного источника PDF.')
    if plan['project'] and owner != plan['project']:
        raise Stop('Проверенный PDF относится к другому объекту.')
    verify_print_pdf(path, expected_pages=pages)
    plan['target'] = str(path)
    plan['changes'].append(f'Открыть {path} ({status}). Команда сохраняет состояние выпуска без изменений.')


def preview(action, *, cfg, project='', settings=None, **data):
    """Prepare a serializable snapshot, including exact paths and proposed changes."""
    if action not in ('A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7'):
        raise Stop('Неизвестное автоматическое исправление.')
    expected_settings = safe(local_root() / 'rc3-marked-settings.json')
    if settings and safe(settings) != expected_settings:
        raise Stop('Путь локальных настроек не соответствует текущему профилю.')
    plan = {'schema': SCHEMA, 'action': action, 'id': uuid4().hex,
            'project': project, 'settings': str(expected_settings), 'registries': [], 'cfg': cfg,
            'changes': [], 'files': [], 'pins': {}}
    registry = cfg.get('registry')
    if registry:
        path = safe(registry)
        plan['registries'] = [str(path)]
        if action != 'A7':
            _no_pending(plan['registries'])
        if path.is_file():
            _pin(plan, path)
    if action not in ('A1', 'A2') and expected_settings.is_file():
        _pin(plan, expected_settings)
    if action in ('A1', 'A2'):
        _settings_plan(plan, cfg, data)
    elif action == 'A3':
        _refresh_plan(plan, cfg, data)
    elif action == 'A4':
        _vom_plan(plan, data.get('clipboard'))
    elif action in ('A5', 'A6'):
        plan['routing'] = settings_snapshot(cfg)
        _catalog_plan(plan, cfg, data)
    else:
        _pdf_plan(plan, cfg, data)
    if action != 'A7':
        _no_pending(plan['registries'])
    if action in ('A1', 'A2', 'A6') and plan['target'] in plan['pins']:
        backup = safe(Path(plan['target']).parent / '.vzmk-service-archive' / 'diagnostic-repair' / plan['id'] / Path(plan['target']).name)
        plan['backup'] = str(backup)
        plan['files'].append(str(backup))
    verify_pins(plan['pins'])
    return {**plan, 'seal': digest(plan)}


def _balance_formula(row, count, *, blank_total=False):
    expression = f'B{row}'
    if count:
        expression += f'-SUM(F{row}:{get_column_letter(5+count)}{row})'
    return f'=IF(ISNUMBER(B{row}),{expression},"")' if blank_total else '='+expression


def _catalog_balance_changes(source, old_rows, new_rows, old_history, history, sheet):
    """Bind approved E edits to the validated workbook inputs and exact formula."""
    edits = []
    for row, values in enumerate(new_rows, 1):
        if row == 1:
            continue
        mark, total = values[0].value, values[1].value
        new_cell = values[4]
        new = new_cell.value
        old_cell = old_rows[row-1][4] if row <= len(old_rows) else None
        old = old_cell.value if old_cell is not None else None
        if total is not None and (values[1].data_type != 'n' or type(total) not in (int, float)):
            raise Stop(f'Марка {mark}, B{row}: проектное количество должно быть числом Excel.',
                       diagnostic_code='CATALOG_BALANCE_CONFLICT', file=str(source), sheet=sheet,
                       cell=f'B{row}', mark=mark, actual=str(total), expected='Проектное количество числом')
        known_total = None if total is None else catalog_ledger.quantity(
            total, f'Марка {mark}: проектное количество B{row}', True)
        expected = _balance_formula(row, len(history), blank_total=known_total is None)
        address = f'E{row}'
        if new_cell.data_type != 'f' or new != expected:
            raise Stop(f'Кандидат содержит непредусмотренную формулу остатка {address}, марка {mark}.',
                       diagnostic_code='CATALOG_BALANCE_CONFLICT', file=str(source), sheet=sheet,
                       cell=address, mark=mark, expected=expected, actual=str(new))
        incomplete = any(not entry['complete'] for entry in old_history)
        if old_cell is not None:
            # B may have been filled or cleared since the native formula was
            # created. Verify the exact earlier expression and the Excel cell type.
            allowed = {(None, 'n')} if incomplete else {
                (_balance_formula(row, len(old_history), blank_total=True), 'f'),
                (_balance_formula(row, len(old_history)), 'f'),
                ('НЕИЗВЕСТНО: проверьте B', 's'),
            }
            if not isinstance(old, (str, type(None))) or (old, old_cell.data_type) not in allowed:
                raise Stop(f'Марка {mark}, {address}: текущее значение или формула остатка '
                           f'{getattr(old, "text", old)!r} не подтверждены штатным расчётом.',
                           diagnostic_code='CATALOG_BALANCE_CONFLICT', file=str(source), sheet=sheet,
                           cell=address, mark=mark, actual=str(getattr(old, 'text', old)),
                           expected='Пустая ячейка при неполной истории или штатная формула по проверенной истории')
        if old == new:
            continue

        counts = [(entry['number'], entry['date'], entry['quantities'].get(mark, 0)) for entry in history]
        total_shipped = sum(count for _, _, count in counts)
        listed = ', '.join(f'{number} от {day} — {count} шт.' for number, day, count in counts if count)
        previous = 'До исправления неполная история; остаток не был подтверждён. ' if incomplete and row <= len(old_rows) else ''
        basis = (f'{previous}B{row} — {"проектное количество не заполнено" if known_total is None else str(known_total)+" шт."}. '
                 f'Подтверждённая история по Приложениям №1 — {total_shipped} шт.'
                 + (f' ({listed})' if listed else '') + '. '
                 + ('Остаток остаётся неизвестным.' if known_total is None
                    else f'Остаток {known_total} − {total_shipped} = {known_total-total_shipped} шт.'))
        edits.append({'mark': str(mark), 'cell': address, 'before': old, 'after': new, 'basis': basis})
    return edits


def _build_catalog(source, candidate, plan):
    builder = catalog_ledger.create_migrated if plan['legacy'] else catalog_ledger.refresh_history
    builder(source, candidate, plan['project'], plan['history'])
    candidate_sha = sha(candidate)
    readback = _plain_catalog(candidate)
    if readback is None or readback['project'] != plan['project'] or readback['history'] != plan['history']:
        raise Stop('Не подтверждён состав истории в подготовленном справочнике.')
    source_book = load_workbook(source, read_only=True)
    result_book = load_workbook(candidate, read_only=True)
    try:
        original_sheet = source_book.worksheets[0] if plan['legacy'] else source_book['_VZMK_SOURCE']
        if list(original_sheet.values) != list(result_book['_VZMK_SOURCE'].values):
            raise Stop('Кандидат изменил данные исходного листа назначений.')
        new_sheet = result_book.worksheets[0]
        new_rows = list(new_sheet.iter_rows(max_col=5))
        old_rows = []
        old_history = []
        if not plan['legacy']:
            old_rows = list(source_book.worksheets[0].iter_rows(max_col=5))
            old_history = catalog_ledger.metadata(source_book)['history']
            old_values = [tuple(cell.value for cell in row[:4]) for row in old_rows]
            new_values = [tuple(cell.value for cell in row[:4]) for row in new_rows[:len(old_rows)]]
            if new_values != old_values:
                raise Stop('Кандидат изменил марки, количества или назначения.')
        edits = _catalog_balance_changes(source, old_rows, new_rows, old_history,
                                         plan['history'], new_sheet.title)
    finally:
        source_book.close()
        result_book.close()
    if sha(candidate) != candidate_sha:
        raise Stop('Кандидат справочника изменился во время проверки.')
    return edits, candidate_sha


def _write_backup(backup, before, expected):
    backup.parent.mkdir(parents=True, exist_ok=False)
    with backup.open('xb') as stream:
        stream.write(before)
        stream.flush()
        os.fsync(stream.fileno())
    if sha(backup) != expected:
        raise Stop('Резервная копия исправления не совпала: ' + str(backup))


def _replace_verified(target, candidate, plan, *, verified_candidate_sha=None):
    backup = safe(plan['backup'])
    prior = plan['pins'][str(target)]
    after = sha(candidate)
    if verified_candidate_sha is not None and after != verified_candidate_sha:
        raise Stop('Проверенный кандидат справочника изменился перед записью.')
    # Keep both the independent backup and the displaced file when Windows
    # reports an unknown replacement result. Never repeat a write on error.
    displaced = backup.with_name('до-замены-' + target.name)
    with locked_file(target, writable=True) as before:
        if hashlib.sha256(before).hexdigest() != prior:
            raise Stop(_CHANGED)
        _write_backup(backup, before, prior)
        staged = safe(backup.with_name('кандидат-'+target.name))
        candidate.rename(staged)
        if sha(staged) != after:
            raise Stop('Хэш сохранённого кандидата не совпал.')
        receipt = safe(backup.with_name('repair.json'))
        state = {'target': str(target), 'backup': str(backup), 'candidate': str(staged),
                 'before': prior, 'after': after, 'status': 'INTENT'}
        save(receipt, state)
        try:
            atomic_replace(staged, target, backup=displaced)
            with locked_file(safe(target), writable=True) as current:
                if hashlib.sha256(current).hexdigest() != after:
                    raise Stop('Хэш итогового файла отличается от кандидата.')
                save(receipt, {**state, 'status': 'COMPLETE'})
        except Exception as exc:
            raise Stop(f'Результат замены не подтверждён. Повторять запись нельзя. Файл: {target}. Резервная копия: {backup}. {exc}') from exc
    return str(backup)


def _same_rows(expected, actual):
    # The native input writer stores numbers as Excel's double precision values.
    return len(expected) == len(actual) and all(
        left[:2] == right[:2] and all(
            a is None and b is None or a is not None and b is not None and float(a) == float(b)
            for a, b in zip(left[2:], right[2:])
        ) for left, right in zip(expected, actual)
    )


def _apply(plan, target):
    action = plan['action']
    if action == 'A3':
        return {'message': 'Источники проверки перечитаны. Выполните новую проверку заявки.',
                'number': plan['number'], 'verification': plan.get('control', {})}
    if action == 'A7':
        open_external(target)
        return {'message': 'Проверенный PDF передан локальному просмотрщику.', 'path': str(target)}
    if action == 'A4':
        if target.exists():
            raise Stop('Этот снимок ВОМ уже создан.')
        shipment = parse_tsv(plan['clipboard'])
        stage = target.with_name('checking.xlsx')
        write_internal(shipment, stage)
        result = model.visible_vom(stage)
        if not _same_rows(shipment.rows, result.rows):
            raise Stop('Данные записанной ВОМ не совпали с показанным снимком.')
        stage.rename(target)
        return {'message': 'Локальная ВОМ проверена. Проверьте её строки и продолжите работу.',
                'path': str(target), 'shipment': plan['shipment'], 'summary': shipment.summary()}
    if action in ('A1', 'A2'):
        target.parent.mkdir(parents=True, exist_ok=True)
    elif _catalog_path(plan, plan['cfg'], {'path': str(target)}, create=action=='A5') != target:
        raise Stop(_CHANGED)
    with tempfile.TemporaryDirectory(dir=target.parent, prefix='.vzmk-diagnostic-') as temporary:
        candidate = Path(temporary) / target.name
        if action in ('A1', 'A2'):
            checked = {'settings': plan['settings'], 'project': plan['project'], 'action': action,
                       'pins': {}, 'changes': []}
            _settings_plan(checked, plan['cfg'], plan['settings_request'])
            if checked['after'] != plan['after'] or checked['pins'] != plan['pins']:
                raise Stop(_CHANGED)
            save(candidate, plan['after'])
            if read(candidate) != plan['after']:
                raise Stop('Кандидат настроек не прошёл контрольное чтение.')
            if plan.get('backup'):
                backup = _replace_verified(target, candidate, plan)
            elif not target.exists():
                candidate.rename(target)
                backup = None
            else:
                raise Stop(_CHANGED)
            if read(target) != plan['after']:
                raise Stop('Сохранённые настройки не прошли контрольное чтение.')
            return {'message': 'Локальные настройки проверены. Можно продолжить работу.',
                    'cfg': plan['after'], 'backup': backup, 'path': str(target)}
        if action == 'A5':
            if _catalog_path(plan, plan['cfg'], {}, create=True) != target:
                raise Stop(_CHANGED)
            # Use the normal catalog creator and compare its output with the
            # selected and frozen history before publication to the project.
            temporary_root = Path(temporary)
            cfg = plan['cfg']
            created = project_catalog.create_catalog(temporary_root, plan['project'], cfg)
            check = catalog_ledger.read_assignments(created['path'])
            expected = {m: {} for h in plan['history'] for m in h['quantities']}
            if check != expected:
                raise Stop('Начальные марки или назначения нового справочника не подтверждены.')
            book = load_workbook(created['path'], read_only=True)
            try:
                if catalog_ledger.metadata(book)['history'] != plan['history']:
                    raise Stop('Подготовленная история расходится с показанным списком.')
            finally:
                book.close()
            _absent_catalog(target.parent, plan['project'])
            if settings_snapshot(cfg) != plan['routing']:
                raise Stop(_CHANGED)
            Path(created['path']).rename(target)
            if sha(target) != created['sha256']:
                raise Stop('Новый справочник не прошёл контрольное чтение. Запись не повторять.')
            return {'message': 'Справочник создан и проверен. Заполните подтверждённые назначения и количества.',
                    'path': str(target)}
        if _catalog_path(plan, plan['cfg'], {'path': str(target)}, create=False) != target:
            raise Stop(_CHANGED)
        checked = {'project': plan['project'], 'pins': {}}
        observed = _history(checked, plan['cfg'], require_complete=True)
        if not plan['legacy']:
            observed = _preserve_confirmed_history(_plain_catalog(target)['history'], observed)
        if observed != plan['history']:
            raise Stop(_CHANGED)
        verify_pins({path: plan['pins'][path] for path in checked['pins'].keys()})
        balance_changes, verified_candidate_sha = _build_catalog(target, candidate, plan)
        if balance_changes != plan['balance_changes']:
            raise Stop(_CHANGED)
        if _catalog_path(plan, plan['cfg'], {'path': str(target)}, create=False) != target:
            raise Stop(_CHANGED)
        if settings_snapshot(plan['cfg']) != plan['routing']:
            raise Stop(_CHANGED)
        backup = _replace_verified(target, candidate, plan, verified_candidate_sha=verified_candidate_sha)
        return {'message': 'Структура и история справочника проверены. Выполните новую проверку заявки.',
                'path': str(target), 'backup': backup}


def apply(plan):
    """Authorize the previously displayed snapshot once, with fresh checks."""
    plan = dict(plan)
    if plan.get('schema') != SCHEMA or plan.pop('seal', None) != digest(plan):
        raise Stop('Предложение исправления изменилось. Получите новое предложение.')
    target = safe(plan['target']) if 'target' in plan else None
    action = plan['action']
    keys = set(plan['pins'])
    if target is not None and action in ('A1', 'A2', 'A6'):
        keys.discard(str(target))
    with ExitStack() as stack:
        if action != 'A7':
            scoped = set(plan['registries']) | ({str(target)} if target is not None else set())
            if action in ('A5', 'A6'):
                scoped.add(plan['settings'])
            for path in sorted(scoped):
                stack.enter_context(mutex(path))
            _no_pending(plan['registries'])
        stack.enter_context(frozen(keys))
        verify_pins(plan['pins'])
        if action in ('A5', 'A6') and settings_snapshot(plan['cfg']) != plan['routing']:
            raise Stop(_CHANGED)
        return _apply(plan, target)
