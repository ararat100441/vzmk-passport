"""Restore only missing trailing ledger columns, from independently checked history."""
from contextlib import ExitStack
from copy import deepcopy
from datetime import date, datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from uuid import UUID, uuid4
from zipfile import ZipFile
import os

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from passport_app.excel import atomic_replace, locked_file
from stage8_closure.storage import frozen

from . import catalog_ledger as ledger, core, model
from .diagnostic_guard import check_repair_records, settings_snapshot
from .history_binding import appendix_accounting
from .project_visibility import ensure_open
from .service_archive import require_disk_space
from .storage import Stop, digest, local_root, mutex, safe, save, sha, verify_pins


NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
SHEET = 'xl/worksheets/sheet1.xml'
SIMPLE_PARTS = {
    '[Content_Types].xml', '_rels/.rels', 'docProps/app.xml', 'docProps/core.xml',
    'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml',
    'xl/theme/theme1.xml', 'xl/sharedStrings.xml', SHEET,
    'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml',
}
SHEET_ELEMENTS = {
    'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData',
    'autoFilter', 'printOptions', 'pageMargins', 'pageSetup',
}
MAX_EXCEL_INTEGER = 999_999_999_999_999


def _receipt_directory(target, receipt_id):
    return safe(target.parent / '.vzmk-service-archive' / 'catalog-history-repairs' / receipt_id)


def _guard(cfg, project, target):
    registry = safe(cfg['registry'])
    if target.suffix.lower() != '.xlsx' or not target.is_file() or target == registry:
        raise Stop('Не найден действующий XLSX справочника выбранного объекта.')
    core.training_guard(cfg)
    if cfg.get('training') and not target.is_relative_to(registry.parent):
        raise Stop('Для учебной работы требуется локальная копия справочника.')
    ensure_open(cfg, project)
    check_repair_records(target)
    safe(registry.parent / '.vzmk-operations')
    if core.pending(registry):
        raise Stop('Есть незавершённая операция. Сначала используйте восстановление.')
    return registry


def _history(cfg, registry, project, data):
    entries = model.read_registry(registry).projects.get(project, [])
    registered = {str(entry['number']): entry for entry in entries}
    documented = ledger.registered_history(cfg, project)
    actual = {item['number']: item for item in documented}
    internal = data['history']
    if (not registered or len(entries) != len(registered) or len(documented) != len(actual)
            or {item['number'] for item in internal} != set(registered) or set(actual) != set(registered)):
        raise Stop('Состав внутренней истории, реестра и приложений №1 должен совпадать.')
    fingerprints = {}
    for item in internal:
        number = item['number']
        entry = registered[number]
        reference = actual[number]
        day = entry['date']
        date_value = day.date() if isinstance(day, datetime) else day
        if (not isinstance(date_value, date) or item.get('date') != date_value.isoformat()
                or reference.get('date') != item['date'] or item.get('complete') is not True
                or reference.get('complete') is not True or not isinstance(item.get('quantities'), dict)
                or not item['quantities'] or reference.get('quantities') != item['quantities']):
            raise Stop('Не совпали номер, дата или подтверждённые количества из приложения №1: ' + number)
        if any(not isinstance(mark, str) or mark != mark.strip() or not mark
               or type(amount) is not int or not 0 < amount <= MAX_EXCEL_INTEGER
               for mark, amount in item['quantities'].items()):
            raise Stop('Недопустимая марка или количество во внутренней истории: ' + number)
        source = safe(reference['source'])
        checked = appendix_accounting(source, entry)
        if (checked['quantities'] != item['quantities'] or checked['sha256'] != reference['sha256']
                or (item.get('mass_by_mark') and item['mass_by_mark'] != checked['mass_by_mark'])
                or (item.get('source') and (safe(item['source']) != source or item.get('sha256') != checked['sha256']))
                or (not item.get('source') and item.get('origin') != 'CONFIRMED_CURRENT_ISSUE')
                or str(source) in fingerprints):
            raise Stop('Не подтверждена однозначная привязка приложения №1: ' + number)
        fingerprints[str(source)] = checked['sha256']
    return fingerprints


def _header(item):
    return f"Паспорт {item['number']} от {date.fromisoformat(item['date']):%d.%m.%Y}"


def _balance_formula(row, last, total):
    expression = f'B{row}'
    if last >= 6:
        expression += f'-SUM(F{row}:{get_column_letter(last)}{row})'
    return f'=IF(ISNUMBER(B{row}),{expression},"")' if total is None else '=' + expression


def _changes(book, history):
    sheet = book.active
    last = sheet.max_column
    expected = 5 + len(history)
    if not 5 <= last < expected:
        raise Stop('Восстановление допустимо только для отсутствующих правых столбцов истории.')
    for col, item in enumerate(history[:last - 5], 6):
        if sheet.cell(1, col).value != _header(item):
            raise Stop('Заголовок существующей отгрузки отличается: ' + sheet.cell(1, col).coordinate)
    edits = {}
    for col in range(last + 1, expected + 1):
        edits[f'{get_column_letter(col)}1'] = (None, _header(history[col - 6]), None)
    marks = set()
    for row in range(2, sheet.max_row + 1):
        values = [sheet.cell(row, col).value for col in range(1, last + 1)]
        raw, total, profile, akz, balance = values[:5]
        if not isinstance(raw, str) or not raw.strip() or sheet.cell(row, 1).data_type == 'f':
            raise Stop('В строке нет однозначной марки: A' + str(row))
        mark = raw.strip()
        if mark in marks:
            raise Stop('Дублирующаяся марка в справочнике: ' + mark)
        marks.add(mark)
        if (total is not None and (type(total) is not int or not 0 <= total <= MAX_EXCEL_INTEGER)
                or (profile is not None and not isinstance(profile, str))
                or sheet.cell(row, 3).data_type == 'f'
                or (akz is not None and str(akz).strip() not in ('0', '1', '2', '3'))):
            raise Stop('Не подтверждены проектное количество или назначения марки: ' + mark)
        amounts = [item['quantities'].get(mark, 0) for item in history]
        for col, (old, amount) in enumerate(zip(values[5:], amounts), 6):
            if type(old) is not int or old != amount:
                raise Stop('Количество существующей отгрузки отличается: '
                           + sheet.cell(row, col).coordinate + ', марка ' + mark)
        supported = {None, _balance_formula(row, expected, total), _balance_formula(row, last, total)}
        if total is None:
            supported.add('НЕИЗВЕСТНО: проверьте B')
        if not isinstance(balance, (str, type(None))) or balance not in supported:
            raise Stop('В колонке E обнаружено значение или формула, которые нельзя заменить: E' + str(row))
        remaining = None if total is None else total - sum(amounts)
        if remaining is not None and remaining < 0:
            raise Stop('Подтверждённая история превышает проектное количество марки: ' + mark)
        edits[f'E{row}'] = (balance, _balance_formula(row, expected, total), remaining)
        for col in range(last + 1, expected + 1):
            edits[f'{get_column_letter(col)}{row}'] = (None, amounts[col - 6], None)
    if set().union(*(set(item['quantities']) for item in history)) - marks:
        raise Stop('В справочнике отсутствуют марки из подтверждённых приложений №1.')
    return last, expected, edits


def _xml(payload):
    root = etree.fromstring(payload, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise Stop('Не поддерживается XML со ссылками на внешние определения.')
    return root


def _fill_cell(cell, value, calculable):
    for child in list(cell):
        cell.remove(child)
    if type(value) is int:
        cell.set('t', 'n')
        etree.SubElement(cell, NS + 'v').text = str(value)
    elif value.startswith('='):
        cell.set('t', 'str' if calculable is None else 'n')
        etree.SubElement(cell, NS + 'f').text = value[1:]
        etree.SubElement(cell, NS + 'v').text = '' if calculable is None else str(calculable)
    else:
        cell.set('t', 'inlineStr')
        container = etree.SubElement(cell, NS + 'is')
        etree.SubElement(container, NS + 't').text = value


def _candidate(payload, last, expected, max_row, edits):
    before_range = f'A1:{get_column_letter(last)}{max_row}'
    after_range = f'A1:{get_column_letter(expected)}{max_row}'
    buffer = BytesIO()
    with ZipFile(BytesIO(payload)) as original:
        names = original.namelist()
        if len(set(names)) != len(names) or set(names) - SIMPLE_PARTS:
            raise Stop('Обнаружены нестандартные части XLSX, безопасное восстановление не подтверждено.')
        workbook_xml = _xml(original.read('xl/workbook.xml'))
        if workbook_xml.find(NS + 'definedNames/' + NS + 'definedName') is not None:
            raise Stop('В справочнике есть именованные диапазоны. Требуется техническая проверка.')
        for part in ('xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml'):
            if next(_xml(original.read(part)).iter(NS + 'f'), None) is not None:
                raise Stop('Обнаружены формулы на скрытых листах справочника.')
        root = _xml(original.read(SHEET))
        dimension = root.find(NS + 'dimension')
        if (any(child.tag not in {NS + label for label in SHEET_ELEMENTS} for child in root)
                or dimension is None or dimension.get('ref') != before_range):
            raise Stop('Нестандартная структура видимого листа справочника.')
        filter_element = root.find(NS + 'autoFilter')
        if filter_element is not None:
            if len(filter_element) or filter_element.get('ref') not in (before_range, after_range):
                raise Stop('Не подтверждён диапазон автофильтра справочника.')
            filter_element.set('ref', after_range)
        dimension.set('ref', after_range)
        rows = root.find(NS + 'sheetData')
        if (rows is None or any(row.tag != NS + 'row' for row in rows)
                or [row.get('r') for row in rows] != list(map(str, range(1, max_row + 1)))):
            raise Stop('Строки XML не совпадают с видимыми строками справочника.')
        for row in rows:
            number = int(row.get('r'))
            cells = {cell.get('r'): cell for cell in row}
            if len(cells) != len(row) or any(cell.tag != NS + 'c' for cell in row):
                raise Stop('Неоднозначные ячейки в строке ' + str(number))
            spans = row.get('spans')
            if spans is not None:
                start, separator, end = spans.partition(':')
                if start != '1' or not separator or not end.isascii() or not end.isdigit() or not 1 <= int(end) <= expected:
                    raise Stop('Нестандартный диапазон XML строки ' + str(number))
                row.set('spans', f'1:{expected}')
            if number > 1:
                address = f'E{number}'
                cell = cells.get(address)
                if cell is None:
                    cell = etree.Element(NS + 'c', r=address)
                    preceding = {f'{get_column_letter(col)}{number}' for col in range(1, 5)}
                    row.insert(sum(child.get('r') in preceding for child in row), cell)
                formula = cell.find(NS + 'f')
                if (set(cell.attrib) - {'r', 's', 't'}
                        or any(child.tag not in {NS + tag for tag in ('f', 'v', 'is')} for child in cell)
                        or (formula is not None and formula.attrib)):
                    raise Stop('Нестандартная формула остатка: ' + address)
                _, value, calculated = edits[address]
                _fill_cell(cell, value, calculated)
            for col in range(last + 1, expected + 1):
                address = f'{get_column_letter(col)}{number}'
                if address in cells:
                    raise Stop('В восстанавливаемой области обнаружена ячейка: ' + address)
                cell = etree.SubElement(row, NS + 'c', r=address)
                _fill_cell(cell, edits[address][1], None)
        with ZipFile(buffer, 'w') as result:
            for part in original.infolist():
                result.writestr(part, etree.tostring(root) if part.filename == SHEET else original.read(part))
    return buffer.getvalue()


def _inspect(cfg, project, target):
    registry = _guard(cfg, project, target)
    registry_hash = sha(registry)
    selected = model.profile(cfg, project).get('catalog')
    if not selected or safe(selected) != target:
        raise Stop('Восстановление допустимо только для действующего справочника выбранного объекта.')
    original = target.read_bytes()
    original_hash = sha256(original).hexdigest()
    book = load_workbook(BytesIO(original), keep_links=False)
    try:
        if (book.sheetnames != ['Марки и отгрузки', ledger.SOURCE, ledger.META]
                or book.active != book.worksheets[0]
                or [sheet.sheet_state for sheet in book.worksheets] != ['visible', 'hidden', 'veryHidden']
                or book[ledger.META].max_column != 1 or book.active.protection.sheet):
            raise Stop('Структура листов справочника не поддерживает безопасное восстановление.')
        data = ledger.metadata(book)
        if data.get('project') != project or not data.get('history'):
            raise Stop('Не найдена внутренняя история выбранного объекта.')
        last, expected, edits = _changes(book, data['history'])
        fingerprints = _history(cfg, registry, project, data)
        max_row = book.active.max_row
        expected_range = f'A1:{get_column_letter(expected)}{max_row}'
        structure = [f'Диапазон листа: A1:{get_column_letter(last)}{max_row} → {expected_range}']
        filter_ref = book.active.auto_filter.ref
        if filter_ref and filter_ref != expected_range:
            structure.append(f'Диапазон автофильтра: {filter_ref} → {expected_range}')
        candidate = _candidate(original, last, expected, max_row, edits)
        confirmed = load_workbook(BytesIO(candidate), keep_links=False)
        try:
            if (confirmed.sheetnames != book.sheetnames or ledger.metadata(confirmed) != data
                    or confirmed.active.max_column != expected
                    or confirmed.active.max_row != book.active.max_row):
                raise Stop('Не подтверждены структура и служебная история кандидата.')
            for row in range(1, book.active.max_row + 1):
                for col in range(1, expected + 1):
                    reference = confirmed.active.cell(row, col)
                    change = edits.get(reference.coordinate)
                    value = change[1] if change is not None else book.active.cell(row, col).value
                    if reference.value != value:
                        raise Stop('Расходится значение кандидата: ' + reference.coordinate)
        finally:
            confirmed.close()
    finally:
        book.close()
    if str(target) in fingerprints or str(registry) in fingerprints:
        raise Stop('Пути справочника, реестра и приложений должны быть разными.')
    fingerprints.update({str(registry): registry_hash, str(target): original_hash})
    verify_pins(fingerprints)
    return fingerprints, structure, edits, original, candidate


def preview(cfg, project, path):
    """Prepare a human-verifiable plan without changing Windows or any file."""
    target = safe(path)
    settings = settings_snapshot(cfg)
    try:
        fingerprints, structure, edits, _, _ = _inspect(cfg, project, target)
    except (AttributeError, KeyError, IndexError, TypeError, ValueError) as exc:
        raise Stop('Неподдерживаемый формат внутренней истории справочника.') from exc
    receipt_id = uuid4().hex
    archive = _receipt_directory(target, receipt_id)
    plan = {
        'cfg': deepcopy(cfg), 'project': project, 'path': str(target), 'receipt_id': receipt_id,
        'files': [str(target)], 'backup': str(archive / 'backup.xlsx'), 'fingerprints': fingerprints,
        'settings': settings,
        'changes': structure + [
            f'{cell}: {old if old is not None else "пусто"} → {new}'
            + (f' (остаток {calculated if calculated is not None else "неизвестен"})'
               if isinstance(new, str) and new.startswith('=') else '')
            for cell, (old, new, calculated) in edits.items()
        ],
    }
    return {**plan, 'seal': digest(plan)}


def _write_new(path, payload):
    with path.open('xb') as stream:
        stream.write(payload)
        stream.flush()
        os.fsync(stream.fileno())


def _restore_missing(target, backup, staged, displaced, state, receipt):
    """Restore only the proven partial ReplaceFileW outcome on a vacant path."""
    if target.exists():
        return False
    try:
        with frozen((safe(displaced), safe(staged), safe(backup))):
            if (sha(displaced) != state['before'] or sha(staged) != state['after']
                    or sha(backup) != state['before']):
                return False
            restored = receipt.with_name('restore.xlsx')
            _write_new(restored, backup.read_bytes())
            # Windows rename fails if a concurrent writer has occupied target.
            restored.rename(target)
            with locked_file(safe(target)) as contents:
                if sha256(contents).hexdigest() != state['before']:
                    return False
                save(receipt, {**state, 'status': 'ROLLED_BACK'})
                return True
    except Exception:
        # Preserve all artifacts when the exact recovery predicate cannot be proven.
        return False


def apply(plan):
    """Publish the whole validated candidate atomically, without executing a shipment."""
    if digest({key: value for key, value in plan.items() if key != 'seal'}) != plan.get('seal'):
        raise Stop('Изменился план исправления. Требуется новое согласие.')
    cfg, project = plan['cfg'], plan['project']
    target = safe(plan['path'])
    registry = _guard(cfg, project, target)
    archive = _receipt_directory(target, UUID(plan['receipt_id']).hex)
    backup = archive / 'backup.xlsx'
    staged = archive / 'candidate.xlsx'
    displaced = archive / 'replaced.xlsx'
    receipt = archive / 'repair.json'
    inputs = {path: value for path, value in plan['fingerprints'].items() if path != str(target)}
    if plan['backup'] != str(backup) or plan['files'] != [str(target)]:
        raise Stop('Файлы операции отличаются от показанного плана.')
    with ExitStack() as stack:
        settings = plan['settings']
        settings_path = safe(local_root()/'rc3-marked-settings.json')
        if settings['path'] != str(settings_path):
            raise Stop('Путь настроек изменился. Требуется новое согласие.')
        for file in sorted((target, registry, settings_path), key=lambda path: str(path).casefold()):
            stack.enter_context(mutex(file))
        protected = [*inputs, str(settings_path)] if settings['sha256'] is not None else list(inputs)
        stack.enter_context(frozen(protected))
        if settings_snapshot(cfg) != settings:
            raise Stop('Рабочие настройки изменились. Требуется новое согласие.')
        verify_pins(plan['fingerprints'])
        fingerprints, _, _, original, candidate = _inspect(cfg, project, target)
        if fingerprints != plan['fingerprints']:
            raise Stop('Исходные данные изменились. Сформируйте новое предложение исправления.')
        before_hash, after_hash = sha256(original).hexdigest(), sha256(candidate).hexdigest()
        state = {'target': str(target), 'backup': str(backup), 'before': before_hash, 'after': after_hash}
        started = False
        try:
            with locked_file(target, writable=True) as writable:
                if writable != original:
                    raise Stop('Справочник изменился. Требуется новое согласие.')
                require_disk_space([(backup, 2 * len(original)), (staged, len(candidate))])
                safe(archive).mkdir(parents=True, exist_ok=False)
                safe(archive)
                _write_new(backup, original)
                _write_new(staged, candidate)
                save(receipt, {**state, 'status': 'INTENT'})
                stack.enter_context(frozen((safe(backup),)))
                if sha(backup) != before_hash or sha(safe(staged)) != after_hash:
                    raise Stop('Не подтверждена резервная копия или кандидат справочника.')
                if settings_snapshot(cfg) != settings:
                    raise Stop('Рабочие настройки изменились. Требуется новое согласие.')
                started = True
                atomic_replace(staged, target, backup=displaced)
                with locked_file(safe(target)) as saved:
                    if sha256(saved).hexdigest() != after_hash:
                        raise Stop('Содержимое не совпало с проверенным кандидатом.')
                    save(receipt, {**state, 'status': 'COMPLETE'})
        except Exception as exc:
            if not started:
                raise
            if _restore_missing(target, backup, staged, displaced, state, receipt):
                raise Stop('Исходный справочник восстановлен из проверенной копии: ' + str(backup)) from exc
            raise Stop('Запись справочника не подтверждена. Сохраните файлы, не повторяйте запись. '
                       f'Резерв: {backup}. Запись исправления: {receipt}. Причина: {exc}') from exc
    return {'message': 'Столбцы подтверждённой истории восстановлены. Выполните новую проверку отгрузки.',
            'path': str(target), 'backup': str(backup), 'receipt': str(receipt)}
