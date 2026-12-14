from pathlib import Path
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch

from production_app import automatic_acts as geometry, shared_uzk
from production_app.amendment import retained_design
from production_app.native_acts import native_rows
from production_app.storage import Stop


class UzkGeometry(TestCase):
    def test_share_the_shipment_between_registry_and_manual(self):
        vom = SimpleNamespace(rows=[('M', '', 4), ('N', '', 2)])
        with patch.object(shared_uzk, 'read_shared_uzk', return_value={
            ('p', 'm'): {'remaining': 2, 'rows': [8]},
        }):
            plan = shared_uzk.planned_control(Path('dev.xlsm'), 'P', vom)
        self.assertEqual([plan[m]['manual_limit'] for m in ('M', 'N')], [2, 2])
        row = dict(mark='M', uzk_quantity=4, uzk_manual_requested=2,
                   uzk_length_mm='1280', uzk_thickness_mm='6', uzk_length_multiplier='2')
        automatic, manual = geometry.current_geometry_inputs([row], plan)
        self.assertEqual(automatic[0]['uzk_quantity'], 2)
        self.assertEqual(automatic[0]['uzk_length_mm'], '')
        self.assertEqual(manual[0]['uzk_quantity'], 2)
        self.assertEqual(geometry.manual_dimensions(manual[0]), (1280, 6))
        with self.assertRaises(Stop):
            shared_uzk.manual_control_input(5, 'M', plan['M'])

    def test_repeat_changes_the_factor_once_for_each_group(self):
        parts = [
            {'mark': 'M', 'length_mm': '1280', 'thickness_mm': '6'},
            {'mark': 'M', 'length_mm': '96.5', 'thickness_mm': '8'},
        ]
        for factor, expected in (
            (1, ['1280', '96.5']), (2, ['2560', '193']), (3, ['3840', '289.5']),
        ):
            parts = geometry.apply_length_multipliers(parts, [
                {'mark': 'M', 'uzk_length_multiplier': factor},
            ])
            self.assertEqual([r['length_mm'] for r in parts], expected)
            self.assertEqual([r['base_length_mm'] for r in parts], ['1280', '96.5'])
            self.assertEqual([r['thickness_mm'] for r in parts], ['6', '8'])
        for invalid in (False, 0, -1, '1.5', '2.0'):
            with self.subTest(invalid=invalid), self.assertRaises(Stop):
                geometry.length_multiplier({'mark': 'M', 'uzk_length_multiplier': invalid})

    def test_existing_act_prints_scaled_registry_and_manual_groups_after_amendment(self):
        common = dict(mark='M', profile='Швеллер 16П', quantity=2, frequency_mhz='5',
                      angle_deg='70', control_quantity=1, geometry_reference={})
        design = [
            dict(common, control_source='REGISTRY', length_mm='160', thickness_mm='5',
                 segments=('стенка',)),
            dict(common, control_source='REGISTRY', length_mm='128', thickness_mm='8.4',
                 segments=('полки',)),
            dict(common, control_source='MANUAL', length_mm='201', thickness_mm='10',
                 segments=()),
        ]
        marks = [dict(mark='M', uzk_quantity=2, uzk_registry_quantity=1, uzk_manual_quantity=1,
                      uzk_length_multiplier=2)]
        details = [dict(mark='M', welders='DEV', date='2026-11-26', defects='DEV',
                        conclusion='DEV', basis='DEV', frequency_mhz='5', angle_deg='70')]
        first = geometry.apply_length_multipliers(design, marks)
        kept = retained_design({'uzk_design': first, 'marks': marks},
                               {'M': {'registry_retained': 1, 'manual_retained': 1}})
        second = geometry.apply_length_multipliers(kept, marks)
        self.assertEqual(second, first)
        row, = native_rows({'marks': marks, 'uzk_design': second, 'uzk_details': details})
        self.assertEqual(row[1].splitlines(), [
            'Швеллер 16П; 2 шт.', 'L=320,00х5 мм', 'L=256,00х8,4 мм', 'L=402,00х10 мм',
        ])
