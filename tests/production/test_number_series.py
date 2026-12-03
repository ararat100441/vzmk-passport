"""Number series, historical identity, and downstream document adapters."""
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from docx.enum.text import WD_COLOR_INDEX

from production_app import akz_from_first, model
from production_app.first_passport import _first_roots, _read_word_identity
from production_app.quality_from_first import _appendix_acts
from production_app.storage import Stop


class PassportSeries(TestCase):
    def select_project(self, numbers):
        registry = SimpleNamespace(path='unused.xlsx', sheet='DEV', projects={'DEV': [
            dict(number=number, row=i, date=date(2025, 12, 1), object='DEV')
            for i, number in enumerate(numbers, 2)
        ]})
        fields = dict(CONTRACT=1, CUSTOMER=2, OBJECT=3, CIPHER=4)
        sheet = SimpleNamespace(cell=lambda row, col: SimpleNamespace(value=str(col)))
        class Book(dict):
            def close(self):
                pass
        with patch.object(model, 'columns', return_value=fields), \
                patch.object(model, 'load_book', return_value=Book(DEV=sheet)):
            return model.select(registry, 'DEV')

    def test_preserve_series_and_choose_shipment_year(self):
        for first, last, expected in (
            ('1/2025', '11/2026', '12/2026'),
            ('11/Б/2025', '11/Б/2025', '12/Б/2026'),
            ('7/1.2/2026', '7/1.2/2026', '8/1.2/2026'),
            ('7/1.2/2026', '11/1.2/2026', '12/1.2/2026'),
            ('1/250/2025', '9/250/2026', '10/250/2026'),
            ('1/Б-1/2025', '4/Б-1/2026', '5/Б-1/2026'),
            ('1/1оч/2025', '3/1оч/2026', '4/1оч/2026'),
        ):
            with self.subTest(first=first, last=last):
                values = [last, first] if last != first else [last]
                project = self.select_project(values)
                self.assertEqual((project.first_number, project.last_number), (first, last))
                self.assertEqual(model.for_issue(project, date(2026, 1, 1)).next_number, expected)
                self.assertEqual(model.filename(first), first.replace('/', '_'))

    def test_reject_ambiguous_or_unsafe_numbers(self):
        for numbers, error in (
            (('11/Б/2025', '12/б/2026'), 'КОНФЛИКТ СЕРИИ'),
            (('7/1.2/2025', '7/1.2/2026'), 'Дубли порядковых'),
            (('7/1.2/2026', '7/1.2/2026'), 'Дубли номеров'),
            (('7/1.2/2026', '8/1.2/2025'), 'КОНФЛИКТ ГОДА'),
            (('8/2025', '9/2026'), 'Нет единственного первого'),
        ):
            with self.subTest(numbers=numbers), self.assertRaisesRegex(Stop, error):
                self.select_project(numbers)
        for token in ('1Р/2026', '11-1/2/2026', '0/2026', '1/0/2026',
                      '1/../2026', '1/1..2/2026', '1/1_2/2026', '1/Б\\1/2026'):
            with self.subTest(token=token), self.assertRaises(Stop):
                model.parse_number(token)

    def test_historical_number_in_folder_and_split_word_runs(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            project = self.select_project(['7/1.2/2026', '9/1.2/2026'])
            first = root / '7_1.2_2026 от 01.12.2025'
            first.mkdir()
            wrong = root / '7_1.1_2026 от 01.12.2025'
            wrong.mkdir()
            self.assertEqual(_first_roots(root, project), [root, first])
            doc = Document()
            p = doc.add_paragraph('Акт № 7/1.')
            p.add_run('2/2026-1')
            doc.add_paragraph('Данные исходного акта')
            path = first / 'act.docx'
            doc.save(path)
            self.assertTrue(_read_word_identity(path, project.first_number))
            with self.assertRaisesRegex(Stop, 'другой номер'):
                _read_word_identity(path, '7/1/2026')

    def test_akz_suffix_does_not_cut_hyphenated_series(self):
        number = '4/Б-1/2025'
        p = Document().add_paragraph()
        for label in ('ВИК', 'ВИК', 'УЗК', 'АКЗ'):
            p.add_run(label + ' № ')
            p.add_run(number + ('-1' if label == 'АКЗ' else '')).font.highlight_color = WD_COLOR_INDEX.YELLOW
            p.add_run(' от ')
            p.add_run('01.12.2025').font.highlight_color = WD_COLOR_INDEX.YELLOW
        p.add_run('; Сертификат качества антикоррозийной обработки № 4/Б-1/2025-2 от 01.12.2025 г.')
        _appendix_acts(p, number, '5/Б-1/2026', '02.12.2026', '02.12.2026', '02.12.2026', variants=[1, 2])
        self.assertEqual(p.text.count('5/Б-1/2026'), 5)
        self.assertNotIn(number, p.text)
        self.assertEqual(akz_from_first.act_number('5/Б-1/2026', 2), '5/Б-1/2026-2')
        self.assertTrue(akz_from_first.TITLE.fullmatch(
            'Приложение № 5/Б-1/2026-2 к акту АКЗ № 5/Б-1/2026-2 от 02.12.2026 г.'))
