from decimal import Decimal

import pytest
from production_app.akz_from_first import fill_first_akz
from production_app.draft_package import _akz_draft
from production_app.draft_values import draft_climate
from production_app.measurement_ranges import measurements_from_ranges
from production_app.office import tokens_excel

from test_akz_from_first import AKZ_FORMULAS, Sheet
import test_akz_two_reference
from test_gpt6_akz_wet_dry_layers import source_inputs
from test_historical_akz import Sheet as TokenSheet


def coating(coats):
    inputs = source_inputs(coats)
    inputs['air'] = {'min': '24.13', 'max': '24.17'}
    inputs['layer_intervals'][0].update(min='93.12', max='93.16')
    if coats == 1:
        inputs['wet'] = {'min': '117.10', 'max': '117.20'}
    else:
        for i, pair in enumerate(inputs['wet_intervals']):
            pair.update(min=f'{117+i}.10', max=f'{117+i}.20')
    return measurements_from_ranges(0,inputs,coats=coats,sample_scope=['DEV','20/2026','0'])


def layout(coats):
    columns = {1:'E', 2:'EI', 3:'EHJ'}[coats]
    if coats==2:
        sheet=test_akz_two_reference.TwoReference().sheet()
    else:
        sheet=Sheet()
        sheet.data['E4']='1/2026 от '
        formulas=AKZ_FORMULAS if coats==1 else {
            **AKZ_FORMULAS,'E22':'=H22-1','H22':'=J22-1','J22':'=H4-1',
            'H30':'=H22','J30':'=J22','H27':'=H28*100/L27','J27':'=J28*100/L27',
        }
        for coordinate, formula in formulas.items():
            sheet.Range(coordinate).Formula=formula
        if coats==3:
            sheet.data.update(E17=1,H17=2,J17=3)
    for column in columns:
        for row in (27,28,31,32,33,34):
            sheet.Range(f'{column}{row}').NumberFormat='0'
    return sheet, columns


@pytest.mark.parametrize('coats',[1,2,3])
@pytest.mark.parametrize('draft',[False,True])
def test_all_calculated_cells_show_the_saved_precision(coats,draft):
    climate=coating(coats)
    sheet,columns=layout(coats)
    sheet.Range('E29').NumberFormat='0.000'
    sheet.Range('E34').NumberFormat='0.00'
    if draft:
        _akz_draft(sheet,'20/2026',None,draft_climate(climate['calculation_samples'],coats),coats=coats)
    else:
        fill_first_akz(sheet,number='20/2026',akz_date='2026-12-06',climate=climate)
    for i,col in enumerate(columns):
        wet=climate['wet_thickness'] if coats==1 else climate['wet_averages'][i]['average']
        dry=climate['thickness'] if coats==1 else climate['dry_averages'][i]['average']
        for row,expected in {27:wet,28:dry,31:climate['surface'],32:climate['air'],
                             33:climate['humidity'],34:climate['dew']}.items():
            cell=sheet.Range(f'{col}{row}')
            assert Decimal(str(cell.Value2))==Decimal(expected)
            assert Decimal(cell.Text.replace(',','.'))==Decimal(expected), (cell.name,cell.Text,expected)
    assert sheet.Range('E29').NumberFormat=='0.000'
    assert sheet.Range('E34').NumberFormat=='0.00'


def test_native_act_stops_if_excel_cannot_hold_the_saved_precision():
    from production_app.storage import Stop
    inputs=source_inputs(1)
    inputs['wet']={'min':'117.123456789012345','max':'117.123456789012345'}
    climate=measurements_from_ranges(0,inputs,sample_scope=['DEV','20/2026','0'])
    sheet,_=layout(1)
    with pytest.raises(Stop,match='E27'):
        fill_first_akz(sheet,number='20/2026',akz_date='2026-12-06',climate=climate)


def test_calculated_numeric_tokens_get_precision_but_measured_fields_keep_their_format():
    sheet=TokenSheet(['{{WET_THICKNESS}}','{{AIR}}','{{LAYER_2_DRY_AVG}}',
                      '{{AKZ_LAYER_1_WET_AVG}}','{{LAYER_1_MIN}}'])
    cells=[sheet.Cells(row,1) for row in range(1,6)]
    for cell in cells:
        cell.NumberFormat='0'
    tokens_excel(sheet,{
        'WET_THICKNESS':'117.14','AIR':'24.123','LAYER_2_DRY_AVG':'188.14',
        'AKZ_LAYER_1_WET_AVG':'217.14','LAYER_1_MIN':'93.12',
    },calculated_akz=True)
    assert [cell.NumberFormat for cell in cells]==['0.00','0.000','0.00','0','0']
    assert all(isinstance(cell.Value2,float) for cell in cells)
