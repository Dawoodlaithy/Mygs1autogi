import unittest
from openpyxl import Workbook
from converter.text import replace_fractions
from converter.source import Source
from converter.flexible import FlexibleSource


class FractionTests(unittest.TestCase):
    def test_fraction_symbols_and_mixed_numbers(self):
        self.assertEqual(replace_fractions('\u00bd \u00be \u00bc \u2153 \u2154 \u215b \u215c \u215d \u215e'),
                         '1/2 3/4 1/4 1/3 2/3 1/8 3/8 5/8 7/8')
        self.assertEqual(replace_fractions('Pipe 2\u00bd inch / \u00bd"'), 'Pipe 2 1/2 inch / 1/2"')
        self.assertEqual(replace_fractions('1\u20442'), '1/2')
        self.assertEqual(replace_fractions('1/2 unchanged'), '1/2 unchanged')
        self.assertEqual(replace_fractions('Pipe \u2014 2\u00bd inch'), 'Pipe - 2 1/2 inch')
        for value in (None, 2, 0.5):
            self.assertEqual(replace_fractions(value), value)

    def test_both_source_readers_clean_values_without_editing_cells(self):
        for cls in (Source, FlexibleSource):
            with self.subTest(reader=cls.__name__):
                source = cls.__new__(cls)
                source.book = Workbook()
                source.sheet = source.book.active
                source.values_sheet = source.sheet
                source.sheet['A1'] = 'Pipe \u00be inch'
                self.assertEqual(source.value(1, 1), 'Pipe 3/4 inch')
                self.assertEqual(source.sheet['A1'].value, 'Pipe \u00be inch')
                source.book.close()
