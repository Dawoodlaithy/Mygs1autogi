import unittest
from datetime import date, datetime, timedelta
from io import BytesIO
from openpyxl import Workbook, load_workbook
from converter.modes.pharma import parse_registration_date, normalize_registration_date, registration_date_error, format_registration_date
from converter.pharma_conversion import validation_errors


class RegistrationDateTests(unittest.TestCase):
    def test_serial_dates_validate_and_round_trip(self):
        from openpyxl.utils.datetime import MAC_EPOCH
        from converter.routing import save_routed
        from test_mygs1_review import TemporaryDirectory
        book = Workbook()
        sheet = book.active
        for i, value in enumerate((43776, 43534, 60, 9999999), 1):
            error = None if i <= 2 else 'Invalid Drug Registration Date'
            self.assertEqual(registration_date_error(value), error)
            sheet.cell(i, 1, value)
            format_registration_date(sheet.cell(i, 1))
        sheet['A5'] = 42314
        format_registration_date(sheet['A5'], MAC_EPOCH)
        expected = [[datetime(2019, 11, 7)], [datetime(2019, 3, 10)], [60],
                    [9999999], [datetime(2019, 11, 7)]]
        with TemporaryDirectory() as root:
            save_routed(book, root / 'dates.xlsx', sheet.title, 1, expected, 1, diagnostics=False)
        book.close()

    def test_numeric_dates_before_validation(self):
        from openpyxl.utils.datetime import to_excel
        row = [None] * 22
        for value in (43776, 43534.0):
            row[17] = value
            self.assertEqual(validation_errors(row), [])
        for value in (2019, True, 43776.5, '43534', -1):
            self.assertEqual(registration_date_error(value), 'Invalid Drug Registration Date')
        tomorrow = to_excel(date.today() + timedelta(days=1))
        self.assertEqual(registration_date_error(tomorrow), 'Drug Registration Date exceeds today')

    def test_day_first_normalization(self):
        for value in ('21-8-2025', '21.08.2025', '21/8/2025', '21\\8\\2025',
                      '21 August 2025', '21 Aug 2025', '2025-08-21', '21a8b2025',
                      date(2025, 8, 21), datetime(2025, 8, 21, 12, 45)):
            with self.subTest(value=value):
                self.assertEqual(parse_registration_date(value), datetime(2025, 8, 21))
        self.assertEqual(parse_registration_date('3/4/2025'), datetime(2025, 4, 3))
        self.assertEqual(parse_registration_date('29-2-2024'), datetime(2024, 2, 29))

    def test_invalid_and_unknown_keep_evidence(self):
        for value in ('unknown', '31/02/2025', '29-2-2025', '21/13/2025', '1/2/25', 12345):
            with self.subTest(value=value):
                self.assertEqual(registration_date_error(value), 'Invalid Drug Registration Date')
                self.assertEqual(normalize_registration_date(value), value)
        self.assertIsNone(parse_registration_date(None))
        self.assertIsNone(registration_date_error(''))

    def test_today_allowed_future_rejected(self):
        today = date.today()
        self.assertIsNone(registration_date_error(today))
        self.assertIsNone(registration_date_error(today - timedelta(days=1)))
        self.assertEqual(registration_date_error(today + timedelta(days=1)), 'Drug Registration Date exceeds today')
        row = [None] * 22
        row[17] = '21-8-2025'
        self.assertNotIn('Invalid Drug Registration Date', validation_errors(row))
        row[17] = 'unknown'
        self.assertIn('Invalid Drug Registration Date', validation_errors(row))
        row[17] = today + timedelta(days=1)
        self.assertIn('Drug Registration Date exceeds today', validation_errors(row))

    def test_excel_date_and_display_format(self):
        book = Workbook()
        book.active['A1'] = '21-8-2025'
        format_registration_date(book.active['A1'])
        buffer = BytesIO()
        book.save(buffer)
        book.close()
        buffer.seek(0)
        saved = load_workbook(buffer)
        self.assertEqual(saved.active['A1'].value, datetime(2025, 8, 21))
        self.assertEqual(saved.active['A1'].number_format, 'dd/mm/yyyy')
        saved.close()
