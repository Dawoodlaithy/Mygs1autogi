import unittest
from types import SimpleNamespace
from unittest.mock import patch
from openpyxl import Workbook, load_workbook
from converter.config import SOURCE_HEADERS
from converter.routing import export_upload, Configuration, Layout
from converter.source import Product
from test_mygs1_review import TemporaryDirectory


class ConversionHighlights(unittest.TestCase):
    def test_review_cells_are_yellow_and_ready_is_unchanged(self):
        with TemporaryDirectory() as root:
            template = root / 'template.xlsx'
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.append(SOURCE_HEADERS)
            book.active.cell(5, 1, 'Examples')
            book.save(template)
            book.close()
            config = Configuration(template, Layout('Barcodes', 1, 6, {i:i+1 for i in range(16)}, 16, ()))
            source = SimpleNamespace(sheet=SimpleNamespace(title='Source'))
            values = [None] * 16
            values[1], values[12], values[11] = '062200001', 'Microfluidics Chip', 'Unknown market'
            products = [Product(42, values)]
            issues = {42:['GPC Review', 'GPC: Similarity below minimum score', 'Mapping Review']}
            audit = [dict(row=42, worksheet='Source', field=field, status='review')
                     for field in ('GPC', 'Target Market')]
            def diagnostics(book, *args):
                sheet = book.create_sheet('Routing Diagnostics')
                sheet.append(['Source row'])
                sheet.append([42])
            with patch('converter.routing.add_diagnostics', side_effect=diagnostics):
                for feedback in (True, False):
                    out = root / ('errors.xlsx' if feedback else 'ready.xlsx')
                    export_upload(out, config, source, products, {42:values}, 'MyGS1', issues, audit, feedback=feedback)
                    saved = load_workbook(out)
                    sheet = saved['Barcodes']
                    for coordinate in ('M6', 'L6'):
                        self.assertEqual(sheet[coordinate].fill.fgColor.rgb == 'FFFFFF00', feedback)
                    if feedback:
                        self.assertEqual(sheet['Q6'].fill.fgColor.rgb, 'FFFFFF00')
                    self.assertNotEqual(sheet['B6'].fill.fgColor.rgb, 'FFFFFF00')
                    self.assertEqual(sheet['M6'].value, 'Microfluidics Chip')
                    saved.close()
