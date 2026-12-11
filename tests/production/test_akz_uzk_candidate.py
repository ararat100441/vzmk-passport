from decimal import Decimal
from types import SimpleNamespace

import pytest
from openpyxl import Workbook

from production_app.automatic_acts import (
    PROFILE_HEADINGS, apply_length_multipliers, calculate_current_geometry,
    current_geometry_inputs,
)
from production_app.draft_values import preview_values
from production_app.storage import Stop


def test_vis_118_temperature_pairs_are_ordered_and_persistent():
    ranges = {'air': {'min': '19', 'max': '23'},
              'surface': {'min': '18', 'max': '22'}}
    pairs = set()
    for number in range(100):
        scope = ['ВИС 118', str(number), '0']
        choice = preview_values(ranges, {}, scope, strict=True)
        air, surface = (Decimal(choice[key]['value']) for key in ('air', 'surface'))
        assert 19 <= air <= 23 and 18 <= surface <= 22 and air > surface
        assert preview_values(ranges, choice, scope, strict=True) == choice
        pairs.add((air, surface))
    assert len(pairs) > 10
    ranges['surface'] = {'min': '23', 'max': '26'}
    with pytest.raises(Stop, match='допустимой пары'):
        preview_values(ranges, {}, ['ВИС 118', '101', '0'], strict=True)


def test_profile_geometry_and_overrides_keep_groups_and_control_origins(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Профили'
    sheet.append(PROFILE_HEADINGS)
    sheet.append(('40Б1', '40Б1', 'Двутавр', 'НД-1', 400, 200, None, 8, 13,
                  None, None, 'DEV', None, 'ИЗ ИСТОЧНИКА', 'ДВУТАВР_ПРОКАТНЫЙ_1', None))
    for diameter, wall in [(325, 8), (630, 8), (273, 6)]:
        name = f'{diameter}×{wall}'
        sheet.append((name, name, 'Круглая труба', 'НД-2', None, None, None, wall,
                      None, diameter, None, 'DEV', None, 'ИЗ ИСТОЧНИКА', 'НЕ НАСТРОЕНО', None))
    path = tmp_path / 'Профили.xlsx'
    workbook.save(path)
    workbook.close()
    rows = [{'mark': 'Б', 'profile': '40Б1', 'standard': 'НД-1', 'uzk_quantity': 2,
             'uzk_manual_requested': 1, 'uzk_length_multiplier': 2,
             'uzk_geometry_overrides': {'REGISTRY': {'2': {'length_mm': '375.125'}},
                                        'MANUAL': {'1': {'length_mm': '350'}}}}]
    rows += [{'mark': name, 'profile': name, 'standard': 'НД-2', 'uzk_quantity': 1,
              'uzk_manual_requested': int(name == '630×8')}
             for name in ['325×8', '630×8', '273×6']]
    plan = {row['mark']: {'uzk_quantity': row['uzk_quantity'] - row['uzk_manual_requested']} for row in rows}
    vom = SimpleNamespace(rows=tuple((row['mark'],) for row in rows))

    def calculate():
        registry, manual = current_geometry_inputs(rows, plan)
        return apply_length_multipliers(calculate_current_geometry(vom, registry, manual, path), rows)

    result = calculate()
    assert [(p['control_source'], p['length_mm'], p['thickness_mm']) for p in result] == [
        ('REGISTRY', '748', '8'), ('REGISTRY', '750.25', '13'),
        ('MANUAL', '700', '8'), ('MANUAL', '800', '13'),
        ('REGISTRY', '1021.018', '8'), ('MANUAL', '1979.203', '8'),
        ('REGISTRY', '857.655', '6'),
    ]
    assert apply_length_multipliers(result, rows) == result
    assert result[1]['automatic_length_mm'] == '400'
    rows[0]['uzk_geometry_overrides']['REGISTRY'].clear()
    assert calculate()[1]['length_mm'] == '800'


def test_diagnostic_uses_active_nested_owner_with_posted_combobox():
    import tkinter as tk
    from tkinter import ttk

    from production_app.gui import App

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(str(exc))
    try:
        app = App.__new__(App)
        app.root = root
        app.write = lambda _: None
        owner = tk.Toplevel(root)
        choice = ttk.Combobox(owner, values=('ГОСТ 1', 'ГОСТ 2'))
        choice.pack()
        choice.set('ГОСТ 2')
        root.update()
        owner.grab_set()
        choice.focus_force()
        choice.tk.call('ttk::combobox::Post', str(choice))
        root.update()
        diagnostics = []

        def dismiss():
            candidates = [child for parent in (owner, root) for child in parent.winfo_children()
                          if isinstance(child, tk.Toplevel) and 'диагностика' in child.title()]
            for dialog in candidates:
                diagnostics.append(str(dialog.transient()))
                dialog.event_generate('<Escape>')
                if dialog.winfo_exists():
                    dialog.tk.call(dialog.protocol('WM_DELETE_WINDOW'))

        timer = root.after(150, dismiss)
        try:
            app.error('Ошибка проверки')
        finally:
            root.after_cancel(timer)
        assert diagnostics == [str(owner)]
        assert owner.grab_current() == owner
        assert choice.get() == 'ГОСТ 2'
    finally:
        root.destroy()
