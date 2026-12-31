import csv
from dataclasses import replace
import unittest
from openpyxl import load_workbook

import test_combined_batch as fixtures
from converter.attachments import validate_attachments
from converter.flexible import FlexibleSource
from converter.readers import read_book
from converter.routing import run_files
from test_mygs1_review import TemporaryDirectory


class CsvTests(unittest.TestCase):
    def test_text_and_encoding(self):
        with TemporaryDirectory() as root:
            path = root / 'codes.CSV'
            for encoding in ('utf-8-sig', 'utf-16', 'cp1256'):
                with self.subTest(encoding=encoding):
                    path.write_text('SKU;Brand;Name\n001;"\u0645\u0635\u0631; test";=1+2', encoding=encoding)
                    self.assertEqual(validate_attachments([path]).added, [path])
                    book = read_book(path)
                    self.assertEqual(list(book.active.values)[1], ('001', '\u0645\u0635\u0631; test', '=1+2'))
                    self.assertEqual(book.active['C2'].data_type, 's')
                    book.close()

    def test_gs1_export(self):
        with TemporaryDirectory() as root:
            path = root / 'codes.csv'
            path.write_text('SKU,Vairant English,Barcode,Functional Name English,Unit of Measure,Net,Target,Brand,GPC\n'
                            '003,"Model, A",8.00653E+12,Device,Piece,1,Egypt,Demo,10005844')
            source = FlexibleSource(path, routing=True)
            self.addCleanup(source.close)
            self.assertIn('scientific notation', source.gtin_reviews[2])
            self.assertEqual(source.products[0].values[7], 'Model, A')
            self.assertEqual(source.products[0].values[13], '003')

    def test_mixed_batch(self):
        for combined in (False, True):
            with self.subTest(combined=combined), TemporaryDirectory() as root:
                files, options = fixtures.CombinedBatchTests().fixtures(root)
                path = files[0].with_suffix('.csv')
                book = load_workbook(files[0])
                with path.open('w', newline='', encoding='utf-8') as stream:
                    csv.writer(stream).writerows(book.active.values)
                book.close()
                events = []
                failures = run_files([path, files[1]], replace(options, combine_files=combined), events.append)
                self.assertEqual(failures, 0, events)
                results = [e['result'] for e in events if e['kind'] == 'result']
                self.assertEqual([r.gi_count for r in results], [3] if combined else [2, 2])
