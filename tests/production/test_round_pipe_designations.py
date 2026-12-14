from types import SimpleNamespace

import pytest
from openpyxl import Workbook

from production_app.automatic_acts import (
    PROFILE_HEADINGS, apply_length_multipliers, calculate_current_geometry, current_geometry_inputs,
)
from production_app.geometry_selection import GeometrySelection, manual_geometry_options
from production_app.storage import Stop, sha


def profiles(tmp_path, *extra):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Профили'
    sheet.append(PROFILE_HEADINGS)
    sheet.append(('40Б1', '40Б1', 'Двутавр', 'НД-1', 400, 200, None, 8, 13,
                  None, None, 'DEV', None, 'ИЗ ИСТОЧНИКА', 'ДВУТАВР_ПРОКАТНЫЙ_1', None))
    for item in extra:
        sheet.append(item)
    path = tmp_path / 'Профили.xlsx'
    workbook.save(path)
    workbook.close()
    return path


def pipe_row(name, standard, diameter, wall, *, status='ИЗ ИСТОЧНИКА'):
    return (name, name, 'Круглая труба', standard, None, None, None, wall, None, diameter,
            None, 'DEV', None, status, 'НЕ НАСТРОЕНО', None)


def calculate(path, row, registered, *, catalogue_profile=None):
    registry, manual = current_geometry_inputs([row], {row['mark']: {'uzk_quantity': registered}})
    pin = sha(path)
    options = manual_geometry_options(path, {}, 'DEV', manual, expected_sha=pin)
    parts = calculate_current_geometry(SimpleNamespace(rows=[(row['mark'],)]), registry, manual,
                                       path, expected_sha=pin, **options,
                                       project_assignments={
                                           row['mark']: {'profile': catalogue_profile or row['profile']},
                                       })
    return apply_length_multipliers(parts, [row])


@pytest.mark.parametrize('designation,length,wall', [
    ('Труба Ø89×5', '279.602', '5'),
    ('труба ⌀ 108 x 5', '339.292', '5'),
    ('Труба ∅273х6', '857.655', '6'),
    ('ТРУБА Ф325*8', '1021.018', '8'),
    ('Круглая труба D 630 X 8,0', '1979.203', '8'),
])
@pytest.mark.parametrize('registered', [0, 1])
def test_round_pipe_missing_from_workbook(tmp_path, designation, length, wall, registered):
    path = profiles(tmp_path)
    row = {'mark': 'M', 'profile': designation, 'standard': '', 'uzk_quantity': 1,
           'uzk_manual_requested': 1 - registered}
    choice = GeometrySelection(path, {}, 'DEV')
    assert choice.options(designation) == []
    assert choice.resolve('M', designation) == ''
    assert choice.manual_standard(row) == ''
    [part] = calculate(path, row, registered)
    assert (part['length_mm'], part['thickness_mm']) == (length, wall)
    assert part['control_source'] == ('REGISTRY' if registered else 'MANUAL')
    assert part['geometry_reference']['source'] == 'PROJECT_CATALOG_PROFILE'
    assert part['geometry_reference']['standard'] is None


def test_mixed_quantities_and_length_override_stay_independent(tmp_path):
    path = profiles(tmp_path)
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'uzk_quantity': 3,
           'uzk_manual_requested': 1, 'uzk_length_multiplier': 2,
           'uzk_geometry_overrides': {'MANUAL': {'1': {'length_mm': '130'}}}}
    registry, manual = calculate(path, row, registered=2)
    assert (registry['quantity'], registry['base_length_mm'], registry['length_mm']) == (2, '559.204', '1118.408')
    assert (manual['quantity'], manual['length_mm'], manual['thickness_mm']) == (1, '260', '5')
    row['uzk_geometry_overrides'] = {}
    assert calculate(path, row, registered=2)[1]['length_mm'] == '559.204'


def test_dimensions_are_checked_against_the_project_assignment(tmp_path):
    path = profiles(tmp_path)
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'uzk_quantity': 1}
    with pytest.raises(Stop, match='не подтверждены.*справочнике марок'):
        calculate(path, row, registered=1, catalogue_profile='Труба Ø108×5')
    [part] = calculate(path, row, registered=1, catalogue_profile='Труба ⌀89 x 5')
    assert part['geometry_reference']['designation'] == 'Труба ⌀89 x 5'


@pytest.mark.parametrize('designation', [
    'Труба Ø89×5 / Ø108×5', 'Труба Ø89×0', 'Труба Ø10×5',
    '89×5', 'Труба 89×5', 'Труба 100×100×6', 'Профильная труба 100×6',
])
def test_ambiguous_or_invalid_designations_require_existing_approved_geometry(tmp_path, designation):
    row = {'mark': 'M', 'profile': designation, 'uzk_quantity': 1}
    with pytest.raises(Stop):
        calculate(profiles(tmp_path), row, registered=1)


def test_matching_round_pipe_row_and_confirmed_standard_have_priority(tmp_path):
    path = profiles(tmp_path, pipe_row('89×5', 'НД-2', 89, 5))
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': 'НД-2', 'uzk_quantity': 1}
    [part] = calculate(path, row, registered=1)
    assert part['length_mm'] == '279.602'
    assert part['geometry_reference']['standard'] == 'НД-2'
    assert part['geometry_reference']['row'] == 3


@pytest.mark.parametrize('rows,standard,match', [
    ([], 'Неподтверждённый', 'ГОСТ'),
    ([pipe_row('89×5', 'НД-2', 89, 6)], 'НД-2', 'размер'),
    ([pipe_row('89×5', 'НД-2', 89, 5, status='КОНФЛИКТ')], '', 'конфликт'),
    ([pipe_row('89×5', 'НД-2', 89, 5), pipe_row('89×5', 'НД-3', 89, 5)], '', 'ГОСТ'),
])
def test_fallback_does_not_hide_workbook_conflicts_or_confirm_a_standard(tmp_path, rows, standard, match):
    path = profiles(tmp_path, *rows)
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': standard, 'uzk_quantity': 1}
    with pytest.raises(Stop, match=match):
        calculate(path, row, registered=1)


@pytest.mark.parametrize('registered,origin', [(1, 'REGISTRY'), (0, 'MANUAL')])
@pytest.mark.parametrize('source', ['designation', 'workbook', 'standalone', 'legacy'])
def test_round_pipe_wall_override_uses_strict_diameter_limit(tmp_path, registered, origin, source):
    path = profiles(tmp_path, *([pipe_row('89×5', 'НД-2', 89, 5)] if source == 'workbook' else []))
    row = {'mark': 'M-89', 'profile': '89×5' if source == 'workbook' else 'Труба Ø89×5',
           'standard': 'НД-2' if source == 'workbook' else '', 'uzk_quantity': 1,
           'uzk_manual_requested': 1 - registered, 'uzk_length_multiplier': 2}
    for thickness in ('45', '44,5', '0', '-1', '44,49'):
        if source == 'legacy':
            row.update(uzk_length_mm='100', uzk_thickness_mm=thickness)
        else:
            override = {'thickness_mm': thickness, 'length_mm': '100'}
            if source == 'standalone':
                override['standalone'] = True
            row['uzk_geometry_overrides'] = {origin: {'1': override}}
        if thickness == '44,49':
            [part] = calculate(path, row, registered)
            assert (part['length_mm'], part['thickness_mm'], part['control_source']) == ('200', '44.49', origin)
        else:
            with pytest.raises(Stop, match=r'марка M-89.*D = 89 мм.*S1 = '+thickness+r' мм'):
                calculate(path, row, registered)
    row.pop('uzk_thickness_mm', None)
    row.pop('uzk_length_mm', None)
    row['uzk_geometry_overrides'] = {}
    [part] = calculate(path, row, registered)
    assert (part['thickness_mm'], part['length_mm']) == ('5', '559.204')
