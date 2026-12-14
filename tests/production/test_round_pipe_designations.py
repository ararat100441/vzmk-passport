from types import SimpleNamespace

import pytest
from openpyxl import Workbook

from production_app.automatic_acts import (
    PROFILE_HEADINGS, apply_length_multipliers, calculate_current_geometry, current_geometry_inputs,
    format_uzk_length, joint_dimensions, require_release_geometry_standards,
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
    ('Труба Ø89×5', '279,60', '5'),
    ('труба ⌀ 108 x 5', '339,29', '5'),
    ('Труба ∅273х6', '857,65', '6'),
    ('ТРУБА Ф325*8', '1021,02', '8'),
    ('Круглая труба D 630 X 8,0', '1979,20', '8'),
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
    assert (format_uzk_length(part['length_mm']), part['thickness_mm']) == (length, wall)
    assert part['control_source'] == ('REGISTRY' if registered else 'MANUAL')
    assert part['geometry_reference']['source'] == 'PROJECT_CATALOG_PROFILE'
    assert part['geometry_reference']['standard'] is None


def test_mixed_quantities_and_length_override_stay_independent(tmp_path):
    path = profiles(tmp_path)
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'uzk_quantity': 3,
           'uzk_manual_requested': 1, 'uzk_length_multiplier': 2,
           'uzk_geometry_overrides': {'MANUAL': {'1': {'length_mm': '130'}}}}
    registry, manual = calculate(path, row, registered=2)
    assert (registry['quantity'], format_uzk_length(registry['base_length_mm']),
            format_uzk_length(registry['length_mm'])) == (2, '559,20', '1118,41')
    assert (manual['quantity'], manual['length_mm'], manual['thickness_mm']) == (1, '260', '5')
    row['uzk_geometry_overrides'] = {}
    assert format_uzk_length(calculate(path, row, registered=2)[1]['length_mm']) == '559,20'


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
    path = profiles(tmp_path, pipe_row('89×5', 'НД-2', 89, 5), pipe_row('89×5', 'НД-3', 89, 5))
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': 'НД-2', 'uzk_quantity': 1}
    [part] = calculate(path, row, registered=1)
    assert format_uzk_length(part['length_mm']) == '279,60'
    assert part['geometry_reference']['standard'] == 'НД-2'
    assert part['geometry_reference']['row'] == 3
    require_release_geometry_standards({'uzk_design': [part]}, training=False)


@pytest.mark.parametrize('rows,standard,match', [
    ([], 'Неподтверждённый', 'ГОСТ'),
    ([pipe_row('89×5', 'НД-2', 89, 6)], 'НД-2', 'размер'),
    ([pipe_row('89×5', 'НД-2', 89, 5, status='КОНФЛИКТ')], '', 'конфликт'),
])
def test_fallback_does_not_hide_workbook_conflicts_or_confirm_a_standard(tmp_path, rows, standard, match):
    path = profiles(tmp_path, *rows)
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': standard, 'uzk_quantity': 1}
    with pytest.raises(Stop, match=match):
        calculate(path, row, registered=1)


@pytest.mark.parametrize('registered,origin', [(1, 'REGISTRY'), (0, 'MANUAL')])
@pytest.mark.parametrize('standards', [(), ('НД-1',), ('НД-1', 'НД-2'), ('НД-1', 'НД-1')])
def test_round_pipe_dimensions_do_not_select_a_standard(tmp_path, registered, origin, standards):
    path = profiles(tmp_path, *(pipe_row('89×5', standard, 89, 5) for standard in standards))
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': '', 'uzk_quantity': 11,
           'uzk_manual_requested': 0 if registered else 11, 'uzk_length_multiplier': 3}
    chosen = GeometrySelection(path, {}, 'DEV')
    assert chosen.resolve('M', row['profile']) == ''
    assert chosen.manual_standard(row) == ''
    [part] = calculate(path, row, registered=11 if registered else 0)
    assert part['control_source'] == origin
    assert part['geometry_reference']['standard'] is None
    assert tuple(part['geometry_reference'].get('applicable_standards', ())) == tuple(dict.fromkeys(standards))
    assert joint_dimensions(part['length_mm'], part['thickness_mm']) == 'L=9226,86х5 мм'
    facts = {'uzk_design': [part]}
    require_release_geometry_standards(facts, training=True)
    if len(set(standards)) > 1:
        with pytest.raises(Stop, match='для выпуска по марке M'):
            require_release_geometry_standards(facts, training=False)
    else:
        require_release_geometry_standards(facts, training=False)


@pytest.mark.parametrize('chosen', ['', 'НД-1'])
def test_round_pipe_reports_conflict_even_when_a_standard_is_chosen(tmp_path, chosen):
    path = profiles(tmp_path, pipe_row('89×5', 'НД-1', 89, 5), pipe_row('89×5', 'НД-2', 89, 6))
    row = {'mark': 'M', 'profile': 'Труба Ø89×5', 'standard': chosen, 'uzk_quantity': 1}
    with pytest.raises(Stop, match='противоречат'):
        calculate(path, row, registered=1)


def test_only_the_display_rounds_final_lengths(tmp_path):
    path = profiles(tmp_path)
    row = {'mark':'M', 'profile':'40Б1', 'standard':'НД-1', 'uzk_quantity':2, 'uzk_length_multiplier':2,
           'uzk_geometry_overrides':{'REGISTRY': {'2': {'length_mm':'12,3425','thickness_mm':'13,7'}}}}
    parts = calculate(path, row, registered=2)
    assert [joint_dimensions(p['length_mm'], p['thickness_mm']) for p in parts] == [
        'L=1496,00х8 мм', 'L=24,69х13,7 мм',
    ]
    assert parts[1]['base_length_mm'] == '12.3425'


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
    assert (part['thickness_mm'], format_uzk_length(part['length_mm'])) == ('5', '559,20')
