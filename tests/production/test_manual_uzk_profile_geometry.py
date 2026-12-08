"""Manual selection uses approved geometry without becoming registry control."""

from types import SimpleNamespace

import pytest
from openpyxl import load_workbook

from production_app import automatic_acts as acts
from production_app.diagnostics import diagnose
from production_app.geometry_selection import GeometrySelection
from production_app.storage import Stop, sha
from test_automatic_acts import make_book


STANDARD = 'ГОСТ 26020-83'


@pytest.fixture
def profiles(tmp_path):
    path = tmp_path / 'Профили.xlsx'
    make_book(path)
    book = load_workbook(path)
    book.active.append(['40Б1', '40Б1', 'Двутавр', STANDARD, 392, 165, None, 7, 9.5,
                        None, None, 'DEV', None, 'ПРОВЕРЕНО', 'ДВУТАВР_ПРОКАТНЫЙ_1', None])
    book.save(path)
    book.close()
    return path


def calculate(path, *, registry_count=0, manual_count=1, **fields):
    row = {
        'mark': 'Б8-24', 'profile': '40Б1', 'standard': STANDARD,
        'uzk_quantity': registry_count + manual_count, 'uzk_manual_requested': manual_count,
    } | fields
    plan = {row['mark']: {'uzk_quantity': registry_count}}
    registry, manual = acts.current_geometry_inputs([row], plan)
    vom = SimpleNamespace(rows=[(row['mark'], 'Балка', 4)])
    parts = acts.calculate_current_geometry(vom, registry, manual, path)
    return acts.apply_length_multipliers(parts, [row])


def dimensions(parts):
    return [(p['control_source'], p['control_quantity'], p['length_mm'], p['thickness_mm'])
            for p in parts]


def test_missing_manual_dimensions_use_approved_both_sections(profiles):
    before = sha(profiles)
    parts = calculate(profiles)
    assert dimensions(parts) == [('MANUAL', 1, '373', '7'), ('MANUAL', 1, '330', '9.5')]
    assert all(p['geometry_reference']['standard'] == STANDARD for p in parts)
    assert sha(profiles) == before


def test_explicit_pair_takes_priority_and_empty_pair_restores_automatic(profiles):
    override = calculate(None, uzk_length_mm='201', uzk_thickness_mm='8', uzk_length_multiplier=2)
    assert dimensions(override) == [('MANUAL', 1, '402', '8')]
    assert override[0]['geometry_reference'] == {'source': 'MANUAL'}
    restored = calculate(profiles, uzk_length_mm='', uzk_thickness_mm='', uzk_length_multiplier=2)
    assert dimensions(restored) == [('MANUAL', 1, '746', '7'), ('MANUAL', 1, '660', '9.5')]
    assert calculate(None, manual_count=0, profile='', standard='') == []


def test_mixed_geometry_uses_shared_catalog_but_separate_counts(profiles):
    parts = calculate(profiles, registry_count=2, uzk_length_multiplier=2)
    assert dimensions(parts) == [
        ('REGISTRY', 2, '1492', '7'), ('REGISTRY', 2, '1320', '9.5'),
        ('MANUAL', 1, '746', '7'), ('MANUAL', 1, '660', '9.5'),
    ]
    explicit = calculate(profiles, registry_count=1, uzk_length_mm='250', uzk_thickness_mm='8')
    assert dimensions(explicit) == [
        ('REGISTRY', 1, '373', '7'), ('REGISTRY', 1, '330', '9.5'), ('MANUAL', 1, '250', '8'),
    ]


def test_partial_override_reports_missing_value_with_context(profiles):
    with pytest.raises(Stop) as failure:
        calculate(profiles, uzk_length_mm='201')
    issue = diagnose(failure.value)
    assert issue['code'] == 'GEOMETRY'
    assert {key: issue['details'][key] for key in ('mark', 'profile', 'standard', 'geometry_fields')} == {
        'mark': 'Б8-24', 'profile': '40Б1', 'standard': STANDARD, 'geometry_fields': 'S',
    }


def test_incompatible_profile_standard_does_not_invent_geometry(profiles):
    with pytest.raises(Stop) as failure:
        calculate(profiles, standard='ДРУГОЙ ГОСТ')
    issue = diagnose(failure.value)
    assert issue['code'] == 'GEOMETRY'
    assert issue['details']['standard'] == 'ДРУГОЙ ГОСТ'
    assert issue['details']['geometry_fields'] == 'L и S'
    assert 'Найдено вариантов: 0' in issue['cause']
    assert 'подтверждённые L и S' in issue['cause']


def test_ambiguous_rows_with_same_standard_report_coordinates(profiles):
    book = load_workbook(profiles)
    book.active.append([*list(cell.value for cell in book.active[3])])
    book.active['E4'] = 400
    book.save(profiles)
    book.close()
    with pytest.raises(Stop, match='строки 3, 4') as failure:
        calculate(profiles)
    assert diagnose(failure.value)['details']['mark'] == 'Б8-24'


def test_missing_source_requires_dimensions_with_exact_mark_context(tmp_path):
    registry = [{'mark': 'М', 'uzk_quantity': 0}]
    manual = [{'mark': 'М', 'profile': '40Б1', 'standard': STANDARD, 'uzk_quantity': 1}]
    with pytest.raises(Stop, match='отсутствует утверждённый справочник') as failure:
        acts.current_geometry_source({'registry': str(tmp_path / 'ВЗМК.xlsx')}, registry, manual)
    assert diagnose(failure.value)['details']['mark'] == 'М'


def test_manual_selection_does_not_guess_between_standards(profiles):
    add_other_standard(profiles)
    selection = GeometrySelection(profiles, {}, 'DEV')
    assert selection.resolve('Б8-24', '40Б1', allow_default=False) == ''
    assert selection.resolve('Б8-24', '40Б1', saved_standard=STANDARD, allow_default=False) == STANDARD
    assert selection.resolve('Б8-24', '40Б1') == STANDARD
    assert selection.resolve('М', '16П', allow_default=False) == 'ГОСТ 8240-97'


@pytest.mark.parametrize('new', [True, False])
def test_gui_shipment_facts_accept_automatic_manual_geometry(profiles, monkeypatch, new):
    from production_app import gui, shared_uzk

    vom = SimpleNamespace(rows=[('Б8-24', 'Балка', 1)])
    plan = {'Б8-24': {'uzk_quantity': 0, 'manual_limit': 1}}
    saved = {'marks': [{'mark': 'Б8-24', 'profile': '40Б1', 'standard': STANDARD,
                        'uzk_manual_requested': 1, 'uzk_length_mm': '', 'uzk_thickness_mm': ''}]}
    monkeypatch.setattr(gui.model, 'visible_vom', lambda _: vom)
    monkeypatch.setattr(gui.model, 'profile', lambda *_: {})
    monkeypatch.setattr(shared_uzk, 'find_shared_uzk', lambda *_args, **_kwargs: profiles.parent/'УЗК.xlsm')
    app = SimpleNamespace(
        cfg={'profiles_workbook': str(profiles), 'training': True},
        project=SimpleNamespace(get=lambda: 'DEV'), number=SimpleNamespace(get=lambda: '2/2026'),
        new=SimpleNamespace(get=lambda: new), vom=SimpleNamespace(get=lambda: 'DEV'),
        project_facts=lambda _: saved, control_for_shipment=lambda *_args, **_kwargs: plan,
    )
    app.synchronized_facts = lambda **kwargs: gui.App.synchronized_facts(app, **kwargs)
    row, = gui.App.shipment_facts(app)['marks']
    assert row['standard'] == STANDARD and row['uzk_manual_requested'] == 1
    assert not acts.has_manual_geometry(row)


def test_worker_gate_validates_source_and_skips_manual_override(profiles):
    from production_app.geometry_selection import manual_geometry_options

    add_other_standard(profiles)
    row = {'mark': 'М', 'profile': '40Б1', 'standard': STANDARD, 'uzk_quantity': 1}
    with pytest.raises(Stop, match='справочник геометрии изменился'):
        manual_geometry_options(profiles, {}, 'DEV', [row], expected_sha='wrong')
    with pytest.raises(Stop) as failure:
        manual_geometry_options(profiles, {}, 'DEV', [row], expected_sha=sha(profiles))
    assert failure.value.diagnostic_code == 'GEOMETRY_MANUAL_STANDARD'
    overrides = {**row, 'uzk_length_mm': '100', 'uzk_thickness_mm': '7'}
    assert manual_geometry_options(None, {}, 'DEV', [overrides], expected_sha=None) == {}
    assert manual_geometry_options(None, {}, 'DEV', [{**row, 'uzk_quantity': 0}],
                                   expected_sha=None) == {}


def test_confirmation_remains_scoped_and_must_still_be_available(profiles):
    selector = GeometrySelection(profiles, {}, 'DEV')
    row = {'mark': 'М', 'profile': '16П', 'standard': 'АВТО', 'uzk_quantity': 1}
    selector.apply_manual_standards([row])
    assert row['standard'] == 'ГОСТ 8240-97'
    add_other_standard(profiles)
    selector = GeometrySelection(profiles, {}, 'DEV')
    selector.choose('М', '40Б1', 'ГОСТ Р 57837-2017', individual=False)
    other = {**row, 'mark': 'N', 'profile': '40Б1'}
    selector.apply_manual_standards([other])
    assert other['standard'] == 'ГОСТ Р 57837-2017'
    book = load_workbook(profiles)
    book.active.delete_rows(4)
    book.save(profiles)
    book.close()
    with pytest.raises(Stop, match='Ранее выбранный ГОСТ') as failure:
        GeometrySelection(profiles, selector.settings(), 'DEV').apply_manual_standards([other])
    assert failure.value.diagnostic_code == 'GEOMETRY_MANUAL_STANDARD'


def add_other_standard(path):
    book = load_workbook(path)
    second = [cell.value for cell in book.active[3]]
    second[3], second[4] = 'ГОСТ Р 57837-2017', 396
    book.active.append(second)
    book.save(path)
    book.close()


def test_registry_default_or_cached_standard_cannot_confirm_manual(profiles):
    add_other_standard(profiles)
    selector = GeometrySelection(profiles, {}, 'DEV')
    assert selector.resolve('Б8-24', '40Б1') == STANDARD
    manual = {'mark': 'Б8-24', 'profile': '40Б1', 'uzk_quantity': 1, 'standard': STANDARD}
    with pytest.raises(Stop) as failure:
        selector.apply_manual_standards([manual])
    issue = diagnose(failure.value)
    assert issue['code'] == 'GEOMETRY_MANUAL_STANDARD'
    assert issue['details']['profile'] == '40Б1'
    assert issue['details']['mark'] == 'Б8-24'
    assert STANDARD in issue['cause']
    assert not selector.exceptions and not selector.shared
    selector.choose('Б8-24', '40Б1', STANDARD, individual=True)
    reloaded = GeometrySelection(profiles, selector.settings(), 'DEV')
    reloaded.apply_manual_standards([manual])
    assert manual['standard'] == STANDARD


def test_manual_standard_requires_approval_in_normal_gui_issue(profiles,monkeypatch):
    from production_app import gui, shared_uzk

    add_other_standard(profiles)
    vom = SimpleNamespace(rows=[('Б8-24', 'Балка', 2)])
    plan = {'Б8-24': {'uzk_quantity': 1, 'manual_limit': 1}}
    saved = {'marks': [{'mark': 'Б8-24', 'profile': '40Б1', 'standard': STANDARD,
                        'uzk_manual_requested': 1, 'uzk_length_mm': '', 'uzk_thickness_mm': ''}]}
    monkeypatch.setattr(gui.model, 'visible_vom', lambda _: vom)
    monkeypatch.setattr(gui.model, 'profile', lambda *_: {})
    monkeypatch.setattr(shared_uzk, 'find_shared_uzk', lambda *_args, **_kwargs: profiles.parent/'УЗК.xlsm')
    app = SimpleNamespace(
        cfg={'profiles_workbook': str(profiles), 'training': True},
        project=SimpleNamespace(get=lambda: 'DEV'), number=SimpleNamespace(get=lambda: '2/2026'),
        new=SimpleNamespace(get=lambda: True), vom=SimpleNamespace(get=lambda: 'DEV'),
        project_facts=lambda _: saved, control_for_shipment=lambda *_args, **_kwargs: plan,
    )
    app.synchronized_facts = lambda **kwargs: gui.App.synchronized_facts(app, **kwargs)
    with pytest.raises(Stop) as failure:
        gui.App.shipment_facts(app)
    assert diagnose(failure.value)['code'] == 'GEOMETRY_MANUAL_STANDARD'
    app.cfg['geometry_mark_exceptions'] = {'DEV': {'Б8-24': {'profile': '40Б1', 'standard': STANDARD}}}
    row, = gui.App.shipment_facts(app)['marks']
    assert row['standard'] == STANDARD and row['uzk_manual_requested'] == 1
    assert not acts.has_manual_geometry(row)
