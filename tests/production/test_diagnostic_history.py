"""Isolated DEV proofs for the missing-history-column diagnostic action."""
from datetime import date
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

from production_app import catalog_ledger, core, diagnostic_history, model
from production_app.project_catalog import create_catalog
from production_app.storage import Stop, sha


PROJECT = 'Опора DEV'
OBJECT = 'Опора на стенде DEV'
DATE = date(2026, 12, 3)


def write_appendix(root, number, quantity):
    folder = root / PROJECT / 'Паспорт' / f'{number}_2026 от 03.12.2026'
    folder.mkdir(parents=True)
    path = folder / f'{number}_2026 - Приложение № 1.xlsx'
    book = Workbook()
    sheet = book.active
    sheet.title = 'Приложение №1'
    sheet['A1'] = f'Приложение № 1 к паспорту № {number}/2026 от 03.12.2026 г.'
    sheet['A2'] = 'Объект: ' + OBJECT
    headers = {
        'A3': 'Марка', 'B3': 'Наименование', 'C3': 'Количество',
        'D3': 'Масса', 'F3': 'Площадь', 'D4': '1 шт', 'E4': 'Всех',
        'F4': '1 шт', 'G4': 'Всех',
    }
    for address, value in headers.items():
        sheet[address] = value
    for address in ('A3:A4', 'B3:B4', 'C3:C4', 'D3:E3', 'F3:G3'):
        sheet.merge_cells(address)
    sheet.append(['M', 'Опора', quantity, 2, 2 * quantity, 1, quantity])
    sheet.append(['Итого', None, '=SUM(C5:C5)', None, '=SUM(E5:E5)'])
    book.save(path)
    book.close()
    return path


def edit(path, edits):
    book = load_workbook(path)
    try:
        edits(book)
        book.save(path)
    finally:
        book.close()


@pytest.fixture
def workspace(tmp_path, monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'local'))
    output = tmp_path / 'Документы'
    registry = tmp_path / 'ВЗМК.xlsx'
    writer = Workbook()
    sheet = writer.active
    headers = list(model.HEADERS)
    sheet.append(['Примечание', *model.HEADERS.values()])
    for number, count in ((1, 2), (2, 3)):
        values = {
            'NUMBER': f'{number}/2026', 'CONTRACT': 'Договор DEV',
            'CUSTOMER': 'Заказчик DEV', 'OBJECT': OBJECT, 'CIPHER': 'КМД DEV',
            'MASS': 2 * count, 'START_DATE': DATE, 'END_DATE': DATE, 'CONNECTIONS': 0,
        }
        sheet.append([PROJECT, *(values.get(key) for key in headers)])
        write_appendix(output, number, count)
    sheet.add_table(Table(displayName='PassportRegistry', ref=sheet.dimensions))
    writer.save(registry)
    writer.close()
    cfg = {'registry': str(registry), 'output': str(output), 'documents': str(output),
           'first_passport_documents': str(output), 'auto_first_passport': True}
    target = Path(create_catalog(output / PROJECT, PROJECT, cfg)['path'])

    def damage(book):
        sheet = book.active
        sheet['B2'], sheet['C2'], sheet['D2'] = 10, '30К1', 0
        sheet['E2'] = None
        sheet.delete_cols(7)
    edit(target, damage)
    return cfg, target


def test_preview_and_apply_missing_suffix_preserves_existing_values_and_parts(workspace):
    cfg, target = workspace
    original = sha(target)
    registry_sha = sha(cfg['registry'])
    plan = diagnostic_history.preview(cfg, PROJECT, target)
    assert sha(target) == original
    assert any('G1' in line and '2/2026' in line for line in plan['changes'])
    assert any('G2' in line and '3' in line for line in plan['changes'])
    assert not Path(plan['backup']).exists()
    result = diagnostic_history.apply(plan)
    assert sha(cfg['registry']) == registry_sha
    assert sha(result['backup']) == original
    book = load_workbook(target)
    assert list(book.active.values)[1] == ('M', 10, '30К1', 0, '=B2-SUM(F2:G2)', 2, 3)
    book.close()
    assert catalog_ledger.validate_stock(target, PROJECT, '3/2026', {'M': 5})
    with ZipFile(result['backup']) as before, ZipFile(target) as after:
        assert set(before.namelist()) == set(after.namelist())
        assert [name for name in before.namelist() if before.read(name) != after.read(name)] == [
            'xl/worksheets/sheet1.xml']
    with pytest.raises(Stop):
        diagnostic_history.apply(plan)


def test_missing_entire_history_suffix_with_excel_row_spans(workspace):
    cfg, target = workspace
    edit(target, lambda book: book.active.delete_cols(6))
    original = BytesIO(target.read_bytes())
    with ZipFile(original) as src, ZipFile(target, 'w') as dest:
        for entry in src.infolist():
            data = src.read(entry)
            if entry.filename == 'xl/worksheets/sheet1.xml':
                tree = etree.fromstring(data)
                tree.find('.//{*}row[@r="1"]').set('spans', '1:5')
                tree.find('.//{*}row[@r="2"]').set('spans', '1:4')
                data = etree.tostring(tree)
            dest.writestr(entry, data)
    plan = diagnostic_history.preview(cfg, PROJECT, target)
    assert 'A1:E2 → A1:G2' in plan['changes'][0]
    diagnostic_history.apply(plan)
    book = load_workbook(target, data_only=True)
    try:
        assert list(book.active.values)[1] == ('M', 10, '30К1', 0, 5, 2, 3)
    finally:
        book.close()


@pytest.mark.parametrize('damage', [
    lambda book: setattr(book.active['F2'], 'value', 5),
    lambda book: setattr(book.active['F1'], 'value', 'Прочие данные'),
    lambda book: setattr(book.active['G1'], 'value', 'Неизвестный столбец'),
    lambda book: setattr(book.active['E2'], 'value', '=42'),
    lambda book: setattr(book.active['B2'], 'value', 4),
    lambda book: setattr(book[catalog_ledger.SOURCE]['B2'], 'value', '=MAIN!E2'),
    lambda book: catalog_ledger.write_metadata(book[catalog_ledger.META], {
        **catalog_ledger.metadata(book), 'history': [
            {**item, 'quantities': {'M': 9}} for item in catalog_ledger.metadata(book)['history']]}),
])
def test_forbidden_repairs_leave_original_bytes(workspace, damage):
    cfg, target = workspace
    edit(target, damage)
    original = sha(target)
    with pytest.raises(Stop):
        diagnostic_history.preview(cfg, PROJECT, target)
    assert sha(target) == original


@pytest.mark.parametrize('changed', ['catalog', 'appendix'])
def test_change_after_preview_refuses_before_backup_or_write(workspace, changed):
    cfg, target = workspace
    plan = diagnostic_history.preview(cfg, PROJECT, target)
    if changed == 'catalog':
        edit(target, lambda book: setattr(book.active['B2'], 'value', 11))
    else:
        appendix = next(Path(cfg['output']).glob(f'{PROJECT}/Паспорт/2*/*.xlsx'))
        edit(appendix, lambda book: setattr(book.active['C5'], 'value', 4))
    original = sha(target)
    with pytest.raises(Stop):
        diagnostic_history.apply(plan)
    assert sha(target) == original
    assert not Path(plan['backup']).exists()


def test_pending_operation_blocks_preview_and_apply(workspace):
    cfg, target = workspace
    initial = sha(target)
    plan = diagnostic_history.preview(cfg, PROJECT, target)
    journal = target.parent.parent.parent / '.vzmk-operations' / 'demo' / 'journal.json'
    core.journal_write(journal, {'phase': 'NEEDS_READBACK', 'project': PROJECT})
    with pytest.raises(Stop, match='незавершённая'):
        diagnostic_history.preview(cfg, PROJECT, target)
    with pytest.raises(Stop, match='незавершённая'):
        diagnostic_history.apply(plan)
    assert initial == sha(target)
    assert not Path(plan['backup']).exists()


def test_early_rename_failure_leaves_verified_original_and_backup(workspace, monkeypatch):
    cfg, target = workspace
    initial = sha(target)
    plan = diagnostic_history.preview(cfg, PROJECT, target)

    def partial_replace(candidate, destination, *, backup):
        destination.rename(backup)
        raise OSError('DEV simulated replacement moved only original')

    monkeypatch.setattr(diagnostic_history, 'atomic_replace', partial_replace)
    with pytest.raises(Stop, match='восстановлен'):
        diagnostic_history.apply(plan)
    assert initial == sha(target) == sha(plan['backup'])


def test_new_unknown_target_is_not_overwritten_on_failure(workspace, monkeypatch):
    cfg, target = workspace
    initial = sha(target)
    plan = diagnostic_history.preview(cfg, PROJECT, target)

    def ambiguous_replace(candidate, destination, *, backup):
        destination.rename(backup)
        destination.write_bytes(b'DEV unknown contents')
        raise OSError('DEV simulated third-party file')

    monkeypatch.setattr(diagnostic_history, 'atomic_replace', ambiguous_replace)
    with pytest.raises(Stop, match='не подтверждена'):
        diagnostic_history.apply(plan)
    assert target.read_bytes() == b'DEV unknown contents'
    assert initial == sha(plan['backup'])


def test_settings_switch_invalidates_missing_column_repair(workspace):
    from production_app.storage import local_root, save
    cfg, target = workspace
    settings = local_root()/'rc3-marked-settings.json'
    save(settings, cfg)
    preview = diagnostic_history.preview(cfg, PROJECT, target)
    original = sha(target)
    save(settings, {**cfg, 'catalog_choices': {PROJECT: str(target.with_name('другой.xlsx'))}})
    with pytest.raises(Stop, match='изменил'):
        diagnostic_history.apply(preview)
    assert sha(target) == original
