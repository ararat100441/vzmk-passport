"""AKZ uses one range selection; the approved intervals remain authoritative."""

from copy import deepcopy
from decimal import Decimal

import pytest

from production_app.draft_values import preview_values
from production_app.measurement_ranges import (
    magnus_dew_point,verify_midrange_provenance,verify_retained_samples,
)
from production_app.simple_facts import prepare_for_check
from production_app.storage import Stop


def ranges():
    return {
        'coats': 1,
        'air': {'min': '24', 'max': '28'},
        'surface': {'min': '18', 'max': '21'},
        'humidity': {'min': '30', 'max': '38'},
        'wet': {'min': '105', 'max': '125'},
        'layer_intervals': [{'layer': 1, 'min': '42', 'max': '56'}],
    }


def draft():
    return {'simple_ui': True, 'project': 'DEV-АКЗ', 'number': '2/2026',
            'marks': [{'mark': 'М', 'akz': 0, 'paint': 'DEV'}],
            'akz_drafts': {'0': ranges()}}


def test_preview_and_release_share_samples_and_magnus():
    data = draft()
    previous = preview_values(data['akz_drafts']['0'], {}, ['DEV-АКЗ', '2/2026', '0'])
    data['akz_preview'] = {'0': previous}
    climate, = prepare_for_check(data)['climates']
    assert climate['calculation_method'] == 'RANGE_SAMPLE_V1'
    assert climate['calculation_samples'] == previous
    assert climate['measurement_intervals']['air'] == data['akz_drafts']['0']['air']
    assert Decimal(climate['dew']) == magnus_dew_point(climate['air'], climate['humidity'])
    assert climate['thickness'] == previous['layer_1']['value']
    assert climate['wet_thickness'] == previous['wet']['value']
    assert verify_midrange_provenance(climate)


@pytest.mark.parametrize(('field', 'bad_value'), [
    ('surface', {'min': '19', 'max': '35'}),
    ('humidity', {'min': '48', 'max': '100'}),
])
def test_safety_rejects_range_even_if_a_candidate_point_would_pass(field, bad_value):
    data = draft()
    data['akz_drafts']['0'][field] = bad_value
    with pytest.raises(Stop, match='АКЗ'):
        prepare_for_check(data)


def test_unsafe_selected_values_stay_blocked_without_reroll(monkeypatch):
    from production_app import draft_values

    data=draft()
    source=data['akz_drafts']['0']
    source['humidity']['max']='65'
    samples=preview_values(source,{},['DEV-АКЗ','2/2026','0'])
    for key,value in (('air','28'),('surface','18'),('humidity','65')):
        samples[key]['value']=value
    data['akz_preview']={'0':samples}
    monkeypatch.setattr(draft_values,'Random',lambda *args:pytest.fail('No retry for unsafe choice'))
    before=deepcopy(data)
    for _ in range(2):
        with pytest.raises(Stop,match='на 3 °C выше точки росы'):
            prepare_for_check(data)
        assert data==before


def test_relaunch_amendment_preserves_issued_selection():
    data = draft()
    climate, = prepare_for_check(data)['climates']
    changed = draft()
    changed['facts_scope'] = 'different VOM after correction'
    changed['akz_retained_climates'] = [climate]
    changed['akz_preview'] = {'0': {'air': {'min': '24', 'max': '28', 'value': '24'}}}
    assert prepare_for_check(changed)['climates'] == [climate]
    changed['akz_drafts']['0']['air']['max'] = '29'
    with pytest.raises(Stop, match='сохранённые диапазоны'):
        prepare_for_check(changed)


def test_reusing_saved_values_and_amending_never_draw_again(monkeypatch):
    from production_app import draft_values
    from production_app.draft_package import draft_climates

    data=draft()
    climate,=prepare_for_check(data)['climates']
    data['akz_preview']={'0':deepcopy(climate['calculation_samples'])}

    def forbidden(*args):
        pytest.fail('No regeneration for a saved range')

    monkeypatch.setattr(draft_values,'Random',forbidden)
    assert prepare_for_check(data)['climates']==[climate]
    preview,notes=draft_climates(data,data['marks'],project='DEV-АКЗ',number='2/2026')
    assert any('расчётные' in note for note in notes)
    for key in ('air','surface','humidity','dew','wet_thickness','thickness'):
        assert preview[0][key]==climate[key]
    data.pop('akz_preview')
    data['akz_retained_climates']=[climate]
    assert prepare_for_check(data)['climates']==[climate]
    altered=deepcopy(climate)
    altered['calculation_samples']['air']['value']='24'
    with pytest.raises(Stop,match='изменены сохранённые'):
        verify_retained_samples([climate],[altered],{0})


def test_two_coats_keep_independent_ranges_and_cumulative_totals():
    from production_app.draft_package import draft_climates

    data=draft()
    inputs=data['akz_drafts']['0']
    inputs['coats']=2
    inputs['wet_intervals']=[{'layer':1,**inputs.pop('wet')},{'layer':2,'min':'125','max':'155'}]
    inputs['layer_intervals'].append({'layer':2,'min':'56','max':'65'})
    climate,=prepare_for_check(data)['climates']
    values={key:Decimal(row['value']) for key,row in climate['calculation_samples'].items()}
    assert Decimal(climate['dry_averages'][1]['average'])==values['layer_1']+values['layer_2']
    assert Decimal(climate['wet_total'])==values['wet_1']+values['wet_2']
    assert climate['measurement_intervals']['wet_layers']==inputs['wet_intervals']
    assert verify_midrange_provenance(climate)
    preview,_=draft_climates(data,data['marks'],project='DEV-АКЗ',number='2/2026')
    for key in ('air','surface','humidity','dew','dry_averages','wet_averages','wet_total','thickness'):
        assert preview[0][key]==climate[key]


def test_equivalent_spelling_of_narrow_range_never_draws_again(monkeypatch):
    from production_app import draft_values

    key='layer_1'
    saved={'min':'10.01','max':'10.02','value':'10.019'}
    monkeypatch.setattr(draft_values,'Random',lambda *args:pytest.fail('No draw for identical bounds'))
    assert draft_values.sample_interval(key,{'min':'10.01','max':'10.020'},saved,
                                        ['DEV','2/2026','0'])==saved
    assert draft_values.sample_interval(key,{'min':'10,010','max':'10,02'},saved,
                                        ['DEV','2/2026','0'])==saved
    assert draft_values.sample_interval(key,{'min':'10.01','max':'10.02'},saved,
                                        ['DEV','2/2026','0'])==saved


@pytest.mark.parametrize(('field', 'value'), [('air', '25'), ('thickness', '999'), ('dew', '0')])
def test_changed_result_rejected_against_saved_samples(field, value):
    climate, = prepare_for_check(draft())['climates']
    changed = deepcopy(climate)
    changed[field] = value if value != climate[field] else '27'
    with pytest.raises(Stop):
        verify_midrange_provenance(changed)
