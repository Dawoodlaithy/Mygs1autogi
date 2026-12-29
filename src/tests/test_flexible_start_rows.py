"""Input position changes must preserve products and their original Excel rows."""
from pathlib import Path
from contextlib import contextmanager
from uuid import uuid4
import shutil
import unittest

from openpyxl import Workbook, load_workbook

from converter.config import SOURCE_HEADERS
from converter.flexible import FlexibleSource, MappingChoice, SheetChoice
from converter.mapping import detect, data_start
from converter.modes.pharma import HEADERS


@contextmanager
def folder():
    path = Path(__file__).resolve().parents[1] / '.cache' / ('start-rows-' + uuid4().hex)
    path.mkdir(parents=True)
    try:
        yield path
    finally:
        shutil.rmtree(path)


class FlexibleStartRows(unittest.TestCase):
    def test_abbreviated_invoice_headers(self):
        with folder() as root:
            book = Workbook()
            sheet = book.active
            sheet.append(['Mandatory?', 'Barocode', 'Type', 'Brand En', 'Brand arabi',
                          'Func En', 'Fync Ara', 'Variant En', 'Variant Aran', 'Net',
                          'UOM', 'Tam', 'GPC', 'No', 'No', 'No'])
            sheet.append(['Examples', 6221234567891, 'GTIN'])
            codes = [8721103729712, 8721103728302, 8721103318671, 8710163251530]
            for code in codes:
                sheet.append([None, code, 'GTIN', 'Philips', None, 'LED', None,
                              None, None, 1, 'Piece', 'Egypt', 'Built-in Lighting'])
            path = root / 'invoice.xlsx'
            book.save(path)
            source = FlexibleSource(path, routing=True)
            try:
                self.assertEqual((source.header_row, source.start), (1, 3))
                self.assertEqual(source.columns[1:13], list(range(2, 14)))
                self.assertEqual([p.values[1] for p in source.products], list(map(str, codes)))
            finally:
                source.close()
            sheet['B1'], sheet['C1'] = 'Unknown', 'GTIN'
            book.save(path)
            with self.assertRaisesRegex(MappingChoice, 'product type labels'):
                FlexibleSource(path, routing=True)

    def test_customer_exports_skip_headers_and_use_row_level_fallbacks(self):
        with folder() as root:
            for repeats in (1, 5):
                book = Workbook()
                lookup = book.active
                lookup.append(['GPC English', 'GPC Arabic', 'GPC Code'])
                lookup.append(['Conditioner', '????', '123'])
                sheet = book.create_sheet('Customer')
                labels = ['GPC Arabic', 'Brand English', 'Barcode', 'Functional Name English',
                          'Brand Arabic', 'Net Content', 'Target Market Arabic', 'Unit Of Measures Arabic',
                          'Unit Of Measures English', 'GPC English', 'Target Market English']
                if repeats == 1:
                    labels += ['Description English', 'Description Arabic', 'Sharing Status En']
                for _ in range(repeats):
                    sheet.append(labels)
                product = ['????', 'Dabur', None, 'Hair Mask', '????', 250, '???', '????']
                sheet.append(product + ['Gram', 'Conditioner', 'Egypt'])
                sheet.append(labels)
                sheet.append(product + [' ', None, None])
                path = root / f'customer-{repeats}.xlsx'
                book.save(path)
                book.close()
                source = FlexibleSource(path, routing=True, allow_empty=True)
                try:
                    self.assertEqual(source.sheet.title, 'Customer')
                    self.assertEqual([p.row for p in source.products], [repeats+1, repeats+3])
                    first, second = source.products
                    self.assertEqual(first.values[1], '')
                    self.assertEqual(first.values[3:6], ['Dabur', '????', 'Hair Mask'])
                    self.assertEqual(first.values[10:13], ['Gram', 'Egypt', 'Conditioner'])
                    self.assertEqual(second.values[10:13], ['????', '???', '????'])
                    self.assertIsNone(source.raw_rows[second.row][9])
                finally:
                    source.close()


    def test_example_gtin_is_excluded_without_losing_other_products(self):
        with folder() as root:
            for labels in (SOURCE_HEADERS, HEADERS):
                for importing in (False, True):
                    with self.subTest(columns=len(labels), importing=importing):
                        book = Workbook()
                        sheet = book.active
                        sheet.append(list(labels))
                        for row, gtin in enumerate(('6221234567891', 6221234567891, ' 6221234567891.0 ',
                                                    '6221234567892', '06221234567891', None), 2):
                            sheet.cell(row, 2, gtin)
                            sheet.cell(row, 4, 'Product')
                        path = root / 'input.xlsx'
                        book.save(path)
                        book.close()
                        source = FlexibleSource(path, routing=True, import_mode=importing)
                        try:
                            self.assertEqual([p.row for p in source.products], [5, 6, 7])
                            self.assertEqual(len(source.warnings), 3)
                        finally:
                            source.close()

    def test_arbitrary_header_and_product_positions(self):
        with folder() as root:
            for labels in (SOURCE_HEADERS, HEADERS):
                for header_row, product_row in ((1, 2), (1, 60), (80, 81), (80, 130)):
                    with self.subTest(columns=len(labels), header=header_row, product=product_row):
                        book = Workbook()
                        sheet = book.active
                        sheet.title = 'Customer data'
                        if header_row > 1:
                            sheet.cell(1, 1, '=1+1')
                            sheet.cell(2, 1, 'Dropdown instructions')
                            # A weak preliminary header must not hide the actual table.
                            for col, value in enumerate(('Barcode', 'Brand Name English', 'Sku Number'), 1):
                                sheet.cell(4, col, value)
                        for col, value in enumerate(labels, 1):
                            sheet.cell(header_row, col, value)
                        if product_row > header_row + 1:
                            sheet.cell(header_row + 1, 1, 'Instructions')
                            sheet.cell(product_row - 1, 1, 'Mandatory?')
                            for col in range(2, 14):
                                sheet.cell(product_row - 1, col, 'Yes')
                        sheet.cell(product_row, 2, '6220000000001')
                        sheet.cell(product_row, 4, 'First product')
                        # Partial product with no barcode must survive the blank gap.
                        sheet.cell(product_row + 4, 4, 'Import product')
                        sheet.cell(product_row + 6, 1, 'Examples:')
                        sheet.cell(product_row + 6, 4, 'Do not import')
                        sheet.row_dimensions[product_row + 4].hidden = True
                        path = root / 'input.xlsx'
                        book.save(path)
                        book.close()
                        source = FlexibleSource(path, routing=True)
                        try:
                            self.assertEqual(source.header_row, header_row)
                            self.assertEqual(source.start, product_row)
                            self.assertEqual([p.row for p in source.products], [product_row, product_row + 4])
                            self.assertEqual(source.products[1].values[1], '')
                        finally:
                            source.close()

    def test_shared_detection_beyond_row_30_and_no_lost_first_product(self):
        book = Workbook()
        sheet = book.active
        for col, value in enumerate(SOURCE_HEADERS, 1):
            sheet.cell(75, col, value)
        sheet.cell(76, 1, 'Mandatory?')
        for col in range(2, 14):
            sheet.cell(76, col, 'Yes')
        sheet.cell(77, 2, '6220000000001')
        mapped = detect(sheet)
        self.assertEqual(mapped.row, 75)
        self.assertEqual(data_start(sheet, mapped), 77)
        book.close()

    def test_metadata_without_first_column_labels_is_not_product_data(self):
        reference = load_workbook(Path(__file__).resolve().parents[1] / 'Reference' / 'Upload Mygs1.xlsx')
        metadata = [[cell.value for cell in row] for row in reference['Barcodes'].iter_rows(min_row=2, max_row=5, max_col=16)]
        reference.close()
        with folder() as root:
            for headers in (SOURCE_HEADERS, HEADERS):
                for header_row in (1, 70):
                    with self.subTest(width=len(headers), header_row=header_row):
                        book = Workbook()
                        sheet = book.active
                        sheet.title = 'Issues Sheet'
                        for col, label in enumerate(headers, 1):
                            sheet.cell(header_row, col, label)
                        for offset, row in enumerate(metadata, 1):
                            for col, value in enumerate(row, 1):
                                sheet.cell(header_row + offset, col, None if col == 1 else value)
                        for offset, gtin in ((5, '5060405293390'), (6, '5060405294270'), (7, 'INVALID-ACTUAL-GTIN')):
                            sheet.cell(header_row + offset, 2, gtin)
                            sheet.cell(header_row + offset, 4, 'Product')
                            sheet.cell(header_row + offset, 10, 1)
                        path = root / 'metadata.xlsx'
                        book.save(path)
                        book.close()
                        source = FlexibleSource(path)
                        try:
                            self.assertEqual(source.start, header_row + 5)
                            self.assertEqual([p.row for p in source.products], [header_row + 5, header_row + 6, header_row + 7])
                            self.assertEqual(source.products[-1].values[1], 'INVALID-ACTUAL-GTIN')
                        finally:
                            source.close()

    def test_ambiguous_worksheets_require_selection(self):
        with folder() as root:
            book = Workbook()
            for name in ('One', 'Two'):
                sheet = book.create_sheet(name)
                for col, value in enumerate(HEADERS, 1):
                    sheet.cell(40, col, value)
                sheet.cell(70, 4, 'Partial product')
            path = root / 'input.xlsx'
            book.save(path)
            book.close()
            with self.assertRaises(SheetChoice):
                FlexibleSource(path, routing=True)


if __name__ == '__main__':
    unittest.main()
