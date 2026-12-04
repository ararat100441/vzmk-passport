"""The Work R4 acceptance cases for history columns and exact consent."""

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from production_app import catalog_ledger, diagnostic_actions as actions, diagnostic_history
from production_app.diagnostics import diagnose
from production_app.storage import Stop, sha
from test_diagnostic_actions import data, plan
from test_diagnostic_history import PROJECT, edit, workspace


def _result(callback):
    with pytest.raises(Stop) as failure:
        callback()
    return diagnose(failure.value, task='check')


def _ledger_check(target):
    return _result(lambda: catalog_ledger.validate_stock(target, PROJECT, '4/2026', {'M': 1}))


def test_missing_history_has_same_coordinates_in_check_and_a6(workspace):
    cfg, target = workspace
    for result in (_ledger_check(target), _result(lambda: actions.preview('A6', cfg=cfg, project=PROJECT, path=target))):
        assert result['code'] == 'CATALOG_COLUMNS_MISSING'
        assert result['details']['column'] == 'G'
        assert result['details']['cell'] == 'G1'
        assert result['details']['history_number'] == '2/2026'
        assert result['details']['history_date'] == '03.12.2026'
        assert 'Паспорт 2/2026 от 03.12.2026' in result['cause']
    assert any('G1' in line for line in diagnostic_history.preview(cfg, PROJECT, target)['changes'])


def test_extra_history_describes_unrecognized_column(workspace):
    _, target = workspace
    def damage(book):
        sheet = book.active
        sheet['G1'], sheet['G2'] = 'Паспорт 2/2026 от 03.12.2026', 3
        sheet['H1'], sheet['H2'] = 'Паспорт 3/Б/2026 от 04.12.2026', 20
    edit(target, damage)
    result = _ledger_check(target)
    assert result['code'] == 'CATALOG_COLUMNS_EXTRA'
    assert result['details']['cell'] == 'H1'
    assert result['details']['history_number'] == '3/Б/2026'
    assert result['details']['history_date'] == '04.12.2026'
    assert 'Паспорт 3/Б/2026 от 04.12.2026' in result['cause']


@pytest.mark.parametrize(('cell','value'), [('F1','Паспорт 1/2026 от 04.12.2026'), ('F2',3), ('F1',None)])
def test_conflicting_retained_column_takes_priority_over_missing_suffix(workspace, cell, value):
    _, target = workspace
    edit(target, lambda book: setattr(book.active[cell], 'value', value))
    result = _ledger_check(target)
    assert result['code'] == 'CATALOG_COLUMNS_CONFLICT'
    assert result['details']['cell'] == cell
    assert result['details']['history_number'] == '1/2026'
    assert result['details']['history_date'] == '03.12.2026'
    assert 'G1' in result['cause']


@pytest.fixture
def three_history_columns(tmp_path):
    source = tmp_path/'legacy.xlsx'
    target = tmp_path/'catalog.xlsx'
    book = Workbook()
    book.active.append(('Марка', 'Профиль', '№ АКЗ'))
    book.active.append(('M', 'Балка', 1))
    book.save(source)
    book.close()
    history = [
        {'number': f'{number}/2026', 'date': f'2026-12-0{number}', 'complete': True,
         'quantities': {'M': number}}
        for number in range(1, 4)
    ]
    catalog_ledger.create_migrated(source, target, PROJECT, history)
    edit(target, lambda book: setattr(book.active['B2'], 'value', 10))
    return target


@pytest.mark.parametrize('column', [6, 7, 8])
def test_missing_column_is_identified_by_passport_not_position(three_history_columns, column):
    target = three_history_columns
    edit(target, lambda book: book.active.delete_cols(column))
    result = _ledger_check(target)
    index = column - 5
    assert result['code'] == 'CATALOG_COLUMNS_MISSING'
    assert result['details']['history_number'] == f'{index}/2026'
    assert result['details']['history_date'] == f'0{index}.12.2026'
    assert result['details']['cell'] == f'{chr(64 + column)}1'
    assert result['details']['repairable_suffix'] is (column == 8)
    assert result['cause'].count('отсутствует столбец') == 1
    assert 'Количество истории не совпало' not in result['cause']


@pytest.mark.parametrize(('headings', 'values', 'code', 'cell', 'passport', 'phrases'), [
    (('9/2026 от 04.12.2026', '2/2026 от 02.12.2026', '3/2026 от 03.12.2026'),
     (9, 2, 3), 'EXTRA', 'F1', '9/2026', ('лишний столбец', '1/2026 от 01.12.2026')),
    (('1/2026 от 01.12.2026', '2/2026 от 04.12.2026', '3/2026 от 03.12.2026'),
     (1, 2, 3), 'CONFLICT', 'G1', '2/2026', ('02.12.2026', '04.12.2026')),
    (('1/2026 от 01.12.2026', '1/2026 от 01.12.2026', '3/2026 от 03.12.2026'),
     (1, 1, 3), 'DUPLICATE', 'G1', '1/2026', ('F1', 'G1', '02.12.2026')),
    (('2/2026 от 02.12.2026', '1/2026 от 01.12.2026', '3/2026 от 03.12.2026'),
     (2, 1, 3), 'ORDER', 'F1', '2/2026', ('F1', 'G1', '01.12.2026', '02.12.2026')),
])
def test_history_heading_anomalies_are_distinct(three_history_columns, headings, values,
                                                code, cell, passport, phrases):
    target = three_history_columns
    def edit_columns(book):
        for col, (heading, value) in enumerate(zip(headings, values, strict=True), 6):
            book.active.cell(1, col, 'Паспорт ' + heading)
            book.active.cell(2, col, value)
    edit(target, edit_columns)
    result = _ledger_check(target)
    assert result['code'] == 'CATALOG_COLUMNS_' + code
    assert result['details']['cell'] == cell
    assert result['details']['history_number'] == passport
    assert result['details']['repairable_suffix'] is False
    assert all(phrase in result['cause'] for phrase in phrases)
    assert 'Количество истории не совпало' not in result['cause']


@pytest.mark.parametrize('heading', [None, 'Случайная запись'])
def test_unidentified_column_is_extra_when_all_confirmed_passports_exist(three_history_columns, heading):
    target = three_history_columns
    def add_column(book):
        book.active['I1'], book.active['I2'] = heading, 5
    edit(target, add_column)
    result = _ledger_check(target)
    assert result['code'] == 'CATALOG_COLUMNS_EXTRA'
    assert result['details']['cell'] == 'I1'
    assert result['details']['repairable_suffix'] is False
    assert (heading or 'заголовок пуст') in result['cause']


def test_sparse_book_does_not_materialize_empty_history_cells(three_history_columns):
    target = three_history_columns
    book = load_workbook(target)
    try:
        sheet = book.active
        sheet['KN1'], sheet['A300'] = 'Примечание', 'Другая марка'
        before = len(sheet._cells)
        history = catalog_ledger.metadata(book)['history']
        result = _result(lambda: catalog_ledger.verify_history_columns(sheet, history, path=target))
        assert result['code'] == 'CATALOG_COLUMNS_EXTRA'
        assert result['details']['cell'] == 'KN1'
        assert len(sheet._cells) == before
    finally:
        book.close()


def test_middle_gap_does_not_offer_suffix_repair(three_history_columns, monkeypatch):
    from types import SimpleNamespace
    from production_app import diagnostic_ui
    from production_app.diagnostic_dialog import format_diagnosis

    target = three_history_columns
    edit(target, lambda book: book.active.delete_cols(7))
    proposal_calls = []
    monkeypatch.setattr(diagnostic_history, 'preview', lambda *args: proposal_calls.append(args))
    app = SimpleNamespace(cfg={}, settings_path=lambda: target.parent/'settings.json')
    result = _ledger_check(target)
    assert 'repairable_suffix' not in format_diagnosis(result)
    assert diagnostic_ui.propose(app, result, {}, 'check') == (None, None, None)
    assert not proposal_calls


def _prepare_a6(data, monkeypatch, *, current_e='=B2-SUM(F2:F2)', current_b=10,
                incomplete=False, extra_marks=False):
    legacy = data.root/'legacy.xlsx'
    source = data.root/'Справочник марок.xlsx'
    raw = Workbook()
    raw.active.append(('Марка', 'Профиль', '№ АКЗ'))
    raw.active.append(('A', 'Балка', 1))
    raw.save(legacy)
    raw.close()
    first = {'number':'1/2026', 'date':'2026-10-15', 'complete':True, 'quantities':{'A':2},
             'source':str(data.root/'one.xlsx'), 'sha256':'one'}
    extra = {'number':'2/2026', 'date':'2026-10-16', 'complete':True,
             'quantities':{'A':3, **({'B':1} if extra_marks else {})},
             'source':str(data.root/'two.xlsx'), 'sha256':'two'}
    old = [first] if not incomplete else [{**first,'complete':False,'quantities':{}}]
    catalog_ledger.create_migrated(legacy, source, 'Тест', old)
    def populate(book):
        book.active['B2'], book.active['E2'] = current_b, current_e
    edit(source, populate)
    monkeypatch.setattr(actions, '_history', lambda *_args, **_kwargs: [first, extra])
    return source


def test_a6_preview_seals_every_balance_change_and_checks_result(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch, extra_marks=True)
    original = sha(source)
    preview = plan('A6', data, path=str(source))
    assert sha(source) == original and not Path(preview['backup']).exists()
    from production_app.diagnostic_dialog import action_text
    shown = action_text(preview)
    assert 'Марка A, E2: =B2-SUM(F2:F2) → =B2-SUM(F2:G2)' in shown
    assert 'Остаток 10 − 5 = 5 шт.' in shown
    changes = preview['balance_changes']
    first, new_mark = changes
    assert (first['mark'], first['cell'], first['before'], first['after']) == (
        'A','E2','=B2-SUM(F2:F2)','=B2-SUM(F2:G2)')
    assert 'B2' in first['basis'] and '2/2026' in first['basis'] and '5' in first['basis']
    assert (new_mark['mark'], new_mark['cell'], new_mark['before']) == ('B','E3',None)
    result=actions.apply(preview)
    assert sha(result['backup'])==original
    book=load_workbook(source)
    try:
        assert book.active['E2'].value==first['after']
        assert book.active['E3'].value==new_mark['after']
    finally:
        book.close()


@pytest.mark.parametrize('current_e', [8,'=B2-F2','=IFERROR(B2-F2,0)',None])
def test_a6_rejects_unproved_value_or_formula_before_backup(data, monkeypatch, current_e):
    source = _prepare_a6(data, monkeypatch, current_e=current_e)
    original = sha(source)
    result = _result(lambda: plan('A6', data, path=str(source)))
    assert result['code'] == 'CATALOG_BALANCE_CONFLICT'
    assert result['details']['cell'] == 'E2'
    assert result['details']['mark'] == 'A'
    assert sha(source) == original
    assert not list(source.parent.glob('.vzmk-service-archive/diagnostic-repair/*'))


def test_a6_allows_blank_balance_when_previously_incomplete(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch, current_e=None, incomplete=True)
    preview = plan('A6', data, path=str(source))
    assert preview['balance_changes'][0]['before'] is None
    assert 'неполная история' in preview['balance_changes'][0]['basis'].casefold()
    actions.apply(preview)


def test_a6_rejects_changed_e_and_rebuilt_candidate_without_touching_target(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch)
    preview = plan('A6', data, path=str(source))
    original = sha(source)
    stock = catalog_ledger.refresh_history
    def E_drift(*args, **kwargs):
        result = stock(*args, **kwargs)
        edit(Path(args[1]), lambda book: setattr(book.active['E2'], 'value', '=B2-F2-G2'))
        return result
    monkeypatch.setattr(catalog_ledger,'refresh_history',E_drift)
    with pytest.raises(Stop):
        actions.apply(preview)
    assert sha(source)==original and not Path(preview['backup']).exists()
    monkeypatch.setattr(catalog_ledger,'refresh_history',stock)
    edit(source, lambda book: setattr(book.active['E2'], 'value',8))
    altered=sha(source)
    with pytest.raises(Stop):
        actions.apply(preview)
    assert sha(source)==altered and not Path(preview['backup']).exists()


@pytest.mark.parametrize('stored_type', ['s', 'f'])
def test_a6_checks_equal_old_e_before_skipping_value(data, monkeypatch, stored_type):
    formula = '=B2-SUM(F2:F2)'
    source = _prepare_a6(data, monkeypatch, current_e=formula, incomplete=True)
    observed = actions._history()[0]
    monkeypatch.setattr(actions, '_history', lambda *_args, **_kwargs: [observed])
    edit(source, lambda book: setattr(book.active['E2'], 'data_type', stored_type))
    original = sha(source)
    result = _result(lambda: plan('A6', data, path=str(source)))
    assert result['code'] == 'CATALOG_BALANCE_CONFLICT'
    assert result['details']['cell'] == 'E2'
    assert sha(source) == original


def test_a6_rejects_text_that_only_looks_like_a_native_formula(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch)
    edit(source, lambda book: setattr(book.active['E2'], 'data_type', 's'))
    result = _result(lambda: plan('A6', data, path=str(source)))
    assert result['code'] == 'CATALOG_BALANCE_CONFLICT'
    assert result['details']['cell'] == 'E2'


def test_a6_rejects_target_formula_stored_as_text(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch)
    approved = plan('A6', data, path=str(source))
    before = sha(source)
    stock = catalog_ledger.refresh_history
    def text_instead_of_formula(*args, **kwargs):
        result = stock(*args, **kwargs)
        edit(Path(args[1]), lambda book: setattr(book.active['E2'], 'data_type', 's'))
        return result
    monkeypatch.setattr(catalog_ledger, 'refresh_history', text_instead_of_formula)
    with pytest.raises(Stop):
        actions.apply(approved)
    assert sha(source)==before and not Path(approved['backup']).exists()


def test_a6_replace_uses_hash_of_the_already_verified_candidate(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch)
    approved = plan('A6', data, path=str(source))
    before = sha(source)
    verified_build = actions._build_catalog

    def tampered_after_verification(*args):
        verification = verified_build(*args)
        edit(Path(args[1]), lambda book: setattr(book.active['E2'], 'value', 0))
        return verification

    monkeypatch.setattr(actions, '_build_catalog', tampered_after_verification)
    with pytest.raises(Stop):
        actions.apply(approved)
    assert sha(source)==before and not Path(approved['backup']).exists()


def test_a6_refuses_locale_dependent_project_quantity_text(data, monkeypatch):
    source = _prepare_a6(data, monkeypatch, current_b='10,0')
    before = sha(source)
    result = _result(lambda: plan('A6', data, path=str(source)))
    assert result['code'] == 'CATALOG_BALANCE_CONFLICT'
    assert result['details']['cell'] == 'B2'
    assert sha(source) == before
