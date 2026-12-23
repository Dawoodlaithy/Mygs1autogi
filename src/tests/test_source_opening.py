from io import BytesIO
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from converter.config import SOURCE_HEADERS
from converter.source import Source, SourceError
from converter.flexible import FlexibleSource
from converter.readers import read_book
from converter.mapping import semantic
from test_mygs1_review import TemporaryDirectory


class SourceOpeningTests(unittest.TestCase):
    def workbook(self, root, formula=False, cached=False):
        path = root / 'input.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = 'Original Sheet'
        sheet.append(SOURCE_HEADERS)
        values = [None] * 16
        values[1], values[3], values[9] = '00123456', 'Brand', '=1+1' if formula else 2
        sheet.append(values)
        book.save(path)
        book.close()
        if cached:
            with ZipFile(path) as original:
                files = {info.filename: original.read(info.filename) for info in original.infolist()}
            ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
            xml = ET.fromstring(files['xl/worksheets/sheet1.xml'])
            cell = next(c for c in xml.iter(ns + 'c') if c.attrib['r'] == 'J2')
            value = cell.find(ns + 'v')
            value.text = '2'
            files['xl/worksheets/sheet1.xml'] = ET.tostring(xml)
            buffer = BytesIO()
            with ZipFile(buffer, 'w') as output:
                for name, data in files.items():
                    output.writestr(name, data)
            path.write_bytes(buffer.getvalue())
        return path

    def test_value_only_sources_are_read_once(self):
        for cls, tool, reader in ((Source, 'converter.source.load_workbook', load_workbook),
                                  (FlexibleSource, 'converter.flexible.read_book', read_book)):
            with self.subTest(reader=cls.__name__), TemporaryDirectory() as root:
                path = self.workbook(root)
                with patch(tool, wraps=reader) as reads:
                    source = cls(path)
                self.assertEqual(reads.call_count, 1)
                self.assertIs(source.book, source.cached)
                self.assertEqual(source.products[0].values[9], 2)
                source.close()

    def test_formulas_still_load_and_use_cached_values(self):
        for cls, tool, reader in ((Source, 'converter.source.load_workbook', load_workbook),
                                  (FlexibleSource, 'converter.flexible.read_book', read_book)):
            with self.subTest(reader=cls.__name__), TemporaryDirectory() as root:
                path = self.workbook(root, formula=True, cached=True)
                with patch(tool, wraps=reader) as reads:
                    source = cls(path)
                self.assertEqual(reads.call_count, 2)
                self.assertIsNot(source.book, source.cached)
                self.assertEqual(source.products[0].values[9], 2)
                self.assertEqual(source.sheet['J2'].value, '=1+1')
                source.close()

    def test_missing_formula_cache_still_requires_recalculation(self):
        for cls in (Source, FlexibleSource):
            with self.subTest(reader=cls.__name__), TemporaryDirectory() as root:
                path = self.workbook(root, formula=True)
                with self.assertRaisesRegex(SourceError, 'cache'):
                    cls(path)

    def test_cached_header_analysis_does_not_share_mutable_sets(self):
        families, _ = semantic('Brand Name English')
        families.clear()
        self.assertEqual(semantic('Brand Name English'), ({'brand'}, 'en'))
