import unittest
from datetime import date, datetime, timedelta
from io import BytesIO
from openpyxl import Workbook, load_workbook
from converter.modes.pharma import parse_registration_date, normalize_registration_date, registration_date_error, format_registration_date
from converter.pharma_conversion import validation_errors


class RegistrationDateTests(unittest.TestCase):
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
