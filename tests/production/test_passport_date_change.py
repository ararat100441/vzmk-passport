from datetime import date
from unittest import TestCase

from production_app import date_change
from production_app.storage import Stop


class DateChange(TestCase):
    def test_year_transition_requires_explicit_owner_choice(self):
        old = date(2026, 12, 30)
        with self.assertRaises(Stop):
            date_change.checked_day('2027-01-03', old)
        self.assertEqual(date_change.checked_day('2027-01-03', old, keep_number=True), date(2027, 1, 3))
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
