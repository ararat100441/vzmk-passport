from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import Mock, patch

from docx import Document

from production_app import date_change
from production_app.amendment import confirmed_release_sources, latest_release
from production_app.core import journal_write
from production_app.storage import Stop, sha


class DateChange(TestCase):
    def test_latest_release_follows_amendments_and_date_changes_without_timestamps(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            registry = root/'registry.xlsx'
            old = root/'passport'/'2_2026 от 30.11.2026'
            current = old.with_name('2_2026 от 12.01.2027')
            operations = root/'.vzmk-operations'

            def record(number, target, *, predecessor=None, previous_target=None, phase='COMPLETE'):
                token = format(number,'032x')
                path = operations/token/'journal.json'
                path.parent.mkdir(parents=True)
                data = dict(id=token,phase=phase,registry=str(registry),project='P',number='2/2026',
                            target=str(target),issue_sha256=format(number,'064x'))
                if predecessor is not None:
                    data['original_documents']={'ISSUE.json':format(predecessor,'064x')}
                if previous_target is not None:
                    data['previous_target']=str(previous_target)
                journal_write(path,data)
                return path

            first=record(9,old)
            amend=record(8,old,predecessor=9)
            date=record(7,current,predecessor=8,previous_target=old)
            head=record(6,current,predecessor=7)
            record(5,current,predecessor=6,phase='ROLLED_BACK')
            with self.assertRaisesRegex(Stop,'устарел'):
                latest_release(registry,'P','2/2026',current,date.parent.name,format(7,'064x'))
            state, hashes=latest_release(registry,'P','2/2026',current,head.parent.name,format(6,'064x'))
            self.assertEqual(state['id'],head.parent.name)
            self.assertEqual(hashes,{str(p):sha(p) for p in (first,amend,date,head)})
            with self.assertRaises(Stop):
                latest_release(registry,'P','2/2026',current,head.parent.name,format(7,'064x'))
            for number, kwargs in (
                (4, {'predecessor':7}),      # fork from the prior date change
                (3, {'predecessor':123}),    # predecessor missing
                (2, {}),                    # second initial issue
                (1, {'predecessor':6,'previous_target':old}), # wrong directory
            ):
                with self.subTest(number=number):
                    inconsistent=record(number,current,**kwargs)
                    with self.assertRaises(Stop):
                        latest_release(registry,'P','2/2026',current,head.parent.name,format(6,'064x'))
                    inconsistent.unlink()

    def test_edited_files_use_the_last_sealed_release(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            target = root/'issued'
            target.mkdir()
            journal = root/'operation'/'journal.json'
            retained = journal.parent/'issued_documents'
            retained.mkdir(parents=True)
            fname = '2_2026 - appendix.xlsx'
            (target/fname).write_bytes(b'edited user data')
            (retained/fname).write_bytes(b'confirmed data')
            snapshot = {fname:sha(retained/fname)}
            issue = {'files':snapshot}
            state = {'target':str(target), 'output_hashes':snapshot, 'plan':str(root/'run'/'plan.json')}
            live = {fname:sha(target/fname)}
            selected = confirmed_release_sources(target,live,issue,journal,state)
            self.assertEqual(selected,{fname:retained/fname})
            (retained/fname).write_bytes(b'bad retained data')
            with self.assertRaises(Stop):
                confirmed_release_sources(target,live,issue,journal,state)

    def test_date_owner_must_accept_replacement_and_confirm_changed_control_dates(self):
        plan = {
            'date_change': {'changed_documents':['uzk.docx'], 'old_dates': {
                'vik_date':'2026-11-23','uzk_date':'2026-11-25','akz_date':'2026-11-29'}},
            'facts': {'vik_date':'2026-11-23','uzk_date':'2026-11-23','akz_date':'2026-11-29'},
        }
        for flags in ({}, {'replace_edited_documents':True}, {'confirmed_control_dates':True}):
            with self.subTest(flags=flags), self.assertRaises(Stop):
                date_change.require_owner_confirmation(plan, {'approved':True, **flags})
        date_change.require_owner_confirmation(plan, {
            'approved':True,'replace_edited_documents':True,'confirmed_control_dates':True})

    def test_year_transition_uses_the_original_number_policy(self):
        old = date(2026, 12, 30)
        self.assertEqual(date_change.checked_day('2027-01-03', old), date(2027, 1, 3))
        with self.assertRaises(Stop):
            date_change.checked_day('2026-12-30', old)

    def test_changes_only_the_date_after_the_selected_number(self):
        heading = 'Приложение № 1 к паспорту № 8/2026 от 30.12.2026 г. Ссылка от 30.12.2026'
        self.assertEqual(
            date_change.changed_heading(heading, '8/2026', '30.12.2026', '31.12.2026'),
            'Приложение № 1 к паспорту № 8/2026 от 31.12.2026 г. Ссылка от 30.12.2026',
        )
        with self.assertRaises(Stop):
            date_change.changed_heading('Приложение № 9/2026 от 30.12.2026', '8/2026', '30.12.2026', '31.12.2026')

    def test_recalculates_control_formulas_without_writing_their_values(self):
        names = ('START_DATE', 'END_DATE', 'VIK_DATE', 'UZK_DATE', 'AKZ_DATE')
        cells = [SimpleNamespace(Value2=n, HasFormula=(n>=3)) for n in range(1, 6)]
        sheet = SimpleNamespace(Cells=lambda _, col: cells[col-1])
        book = SimpleNamespace(Worksheets=lambda _: sheet, Date1904=False)
        excel = Mock()
        def recalc():
            for cell, days in zip(cells[2:], (7, 5, 1)):
                cell.Value2 = cells[1].Value2-days
        excel.CalculateFullRebuild.side_effect = recalc
        with patch.object(date_change.model, 'columns', return_value=dict(zip(names, range(1, 6)))):
            date_change.write_registry_date(excel, book, SimpleNamespace(sheet='Registry'), 1, '2027-01-12')
        self.assertEqual(cells[0].Value2, 1)
        self.assertEqual([c.Value2 for c in cells[2:]], [cells[1].Value2-n for n in (7, 5, 1)])
        self.assertEqual(excel.CalculateFullRebuild.call_count, 1)

    def test_word_updates_act_date_and_leaves_the_source_certificate_date(self):
        with TemporaryDirectory() as directory:
            source, target = (Path(directory)/name for name in ('source.docx', 'target.docx'))
            doc = Document()
            doc.add_paragraph('Акты визуального и измерительного контроля № 2/2026 от 30.11.2026')
            doc.add_paragraph('ВИК: 23.11.2026')
            doc.add_paragraph('Сертификат поставщика от 23.11.2026')
            doc.save(source)
            date_change._word(source, target, 'vik', '2/2026',
                              {'date': ('30.11.2026', '12.01.2027'),
                               'vik_date': ('23.11.2026', '05.01.2027')})
            self.assertEqual([p.text for p in Document(target).paragraphs], [
                'Акты визуального и измерительного контроля № 2/2026 от 12.01.2027',
                'ВИК: 05.01.2027', 'Сертификат поставщика от 23.11.2026',
            ])
