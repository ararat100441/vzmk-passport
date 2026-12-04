from copy import deepcopy
from dataclasses import dataclass
from types import SimpleNamespace

import pytest

from production_app import amendment, core, owner_control
from production_app.storage import Stop, sha


def shipment():
    mark = 'ФПС2-2'
    history = {
        'marks': [{'mark': mark, 'uzk_quantity': 1,
                   'uzk_registry_quantity': 1, 'uzk_manual_quantity': 0}],
        'uzk_design': [{'mark': mark, 'control_source': 'REGISTRY',
                        'quantity': 1, 'control_quantity': 1, 'profile': '180×140×8',
                        'length_mm': '640', 'thickness_mm': '8', 'segments': ['периметр'],
                        'geometry_reference': {'sha256': 'c' * 64},
                        'frequency_mhz': '5', 'angle_deg': '70'}],
    }
    delta = SimpleNamespace(rows=())
    counts = {mark: 4}, {mark: 2}
    return mark, history, delta, counts


@pytest.fixture
def ledger(tmp_path):
    source = tmp_path / 'uzk.xlsm'
    source.write_bytes(b'registry-snapshot')
    journal = tmp_path / 'journal.json'
    core.journal_write(journal, {'phase': 'COMPLETE', 'participants': [
        {'role': 'uzk', 'path': str(source)}]})
    return {'source': source, 'journal_pins': {str(journal): sha(journal)}}


def scope(history, delta, counts, ledger, **changes):
    values = dict(project='Миндаль', number='19/2026', training=False,
                  issue_sha='a' * 64, vom_sha='d' * 64, source_sha='f' * 64,
                  origins={'appendix_sha256': 'e' * 64, 'indices': [0, 2]}) | ledger
    return amendment.retention_scope(history, delta, *counts, **(values | changes))


def test_confirmed_retention_keeps_geometry_and_makes_no_uzk_movement(ledger):
    mark, history, delta, counts = shipment()
    selection = scope(history, delta, counts, ledger)
    plan, debits, refunds = amendment.control_plan(
        None, 'Миндаль', delta, history, *counts, allow_manual=True,
        retain_registry=amendment.require_retention(selection, selection))
    assert debits == refunds == {}
    assert plan[mark]['registry_retained'] == 1
    assert plan[mark]['manual_limit'] == 0
    row, = amendment.retained_design(history, plan)
    assert (row['control_quantity'], row['length_mm'], row['thickness_mm']) == (1, '640', '8')
    statement = owner_control.statement_for({'retained_registry_uzk': selection})
    assert all(value in statement for value in (mark, '4 → 2', '640×8', 'возврат — 0'))


@pytest.mark.parametrize('change', [
    {'vom_sha': '0' * 64}, {'issue_sha': '0' * 64}, {'training': True},
    {'number': '20/2026'},
    {'source_sha': '0' * 64}, {'origins': {'appendix_sha256': 'e' * 64, 'indices': [1, 2]}},
])
def test_scope_rejects_replayed_confirmation(change, ledger):
    _, history, delta, counts = shipment()
    with pytest.raises(Stop):
        amendment.require_retention(scope(history, delta, counts, ledger, **change), scope(history, delta, counts, ledger))


def test_without_explicit_confirmation_and_without_provenance_stops(ledger):
    _, history, delta, counts = shipment()
    with pytest.raises(Stop):
        amendment.require_retention(scope(history, delta, counts, ledger), None)
    for change in ({'origins': None}, {'journal_pins': {}}):
        with pytest.raises(Stop):
            scope(history, delta, counts, ledger, **change)


@pytest.mark.parametrize('change', ['manual', 'geometry', 'new_items', 'too_few'])
def test_ambiguous_or_unsupported_retention_stays_blocked(change, ledger):
    mark, history, delta, counts = shipment()
    if change == 'manual':
        history['marks'][0].update(uzk_manual_quantity=1, uzk_registry_quantity=0)
    elif change == 'geometry':
        history['uzk_design'][0]['length_mm'] = '0'
    elif change == 'new_items':
        delta.rows = ((mark, 'Профиль', 1),)
    else:
        history['marks'][0].update(uzk_quantity=3, uzk_registry_quantity=3)
    with pytest.raises(Stop):
        scope(history, delta, counts, ledger)


def test_changed_geometry_is_not_authorized_by_prior_scope(ledger):
    _, history, delta, counts = shipment()
    old = scope(history, delta, counts, ledger)
    changed = deepcopy(history)
    changed['uzk_design'][0]['length_mm'] = '641'
    with pytest.raises(Stop):
        amendment.require_retention(scope(changed, delta, counts, ledger), old)



def test_identical_ledger_at_another_path_is_rejected(ledger):
    _, history, delta, counts = shipment()
    source = ledger['source']
    alternate = source.with_name('other.xlsm')
    alternate.write_bytes(source.read_bytes())
    assert sha(source) == sha(alternate)
    with pytest.raises(Stop, match='той же книге УЗК'):
        scope(history, delta, counts, ledger, source=alternate)
    journal, = ledger['journal_pins']
    with pytest.raises(Stop, match='завершённому журналу'):
        scope(history, delta, counts, ledger, journal_pins={journal: '0' * 64})


def test_gui_requires_fresh_consent_for_changed_vom(ledger, monkeypatch):
    from production_app import gui
    mark, history, _, counts = shipment()

    @dataclass
    class VomDraft:
        rows: tuple
        digest: str

    previous = VomDraft(((mark, 'Профиль', 2), (mark, 'Профиль', 2)), 'e' * 64)
    vom = VomDraft(previous.rows[:1], 'd' * 64)
    source = ledger['source']
    app = SimpleNamespace(
        project=SimpleNamespace(get=lambda: 'Миндаль'),
        number=SimpleNamespace(get=lambda: '19/2026'),
        adding_marks=lambda: True,
        amendment_rows={'appendix_sha256': previous.digest, 'indices': [0]},
        cfg={'training': False}, root=None,
    )
    monkeypatch.setattr(amendment, 'checked_shipment', lambda *_: (
        None, {'ISSUE.json': 'a' * 64}, previous, history, counts[0], {},
        ledger['journal_pins']))
    answers = iter([False, True, False])
    prompts = []

    def question(title, message, **options):
        prompts.append((title, message, options['default']))
        return next(answers)

    monkeypatch.setattr(gui.messagebox, 'askyesno', question)
    with pytest.raises(Stop):
        gui.App.control_for_shipment(app, source, vom, ask_retention=True)
    assert app.retention_confirmation is None
    plan = gui.App.control_for_shipment(app, source, vom, ask_retention=True)
    assert plan[mark]['registry_retained'] == 1
    assert '640×8' in prompts[-1][1] and prompts[-1][2] == 'no'
    assert gui.App.control_for_shipment(app, source, vom, ask_retention=True) == plan
    assert len(prompts) == 2
    vom.digest = 'f' * 64
    with pytest.raises(Stop):
        gui.App.control_for_shipment(app, source, vom, ask_retention=True)
    assert app.retention_confirmation is None and len(prompts) == 3


def test_frozen_historical_dimensions_are_not_recalculated():
    from production_app.automatic_acts import apply_length_multipliers
    mark, history, _, _ = shipment()
    part = history['uzk_design'][0] | {'base_length_mm': '320', 'length_multiplier': 2}
    result = apply_length_multipliers([part], [{'mark': mark}], preserve_marks={mark})
    assert result == [part]
