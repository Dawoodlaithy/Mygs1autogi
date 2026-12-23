from pathlib import Path
from dataclasses import replace
import unittest
from openpyxl import Workbook, load_workbook
from converter.companies import company_ids, select_company_ids
from converter.config import GI_COLUMNS
from converter.modes.pharma import HEADERS
from converter.routing import convert_file
from converter.runner import RunOptions
from test_mygs1_review import TemporaryDirectory


class CompanyAndPharmaGITests(unittest.TestCase):
    def test_pharma_mixed_routes_drop_last_four_only_for_gi(self):
        from types import SimpleNamespace
        from converter.routing import read_pharma_extras
        book = Workbook()
        book.active.append(HEADERS)
        products = [SimpleNamespace(row=i, values=[None, gtin])
                    for i, gtin in enumerate(('6251599003055', '6221234567890', ''), 2)]
        source = SimpleNamespace(sheet=book.active, header_row=1, width=22, columns=list(range(1, 17)),
                                 products=products, gtin_reviews={}, value=lambda row, col: col)
        extras = read_pharma_extras(source, None)
        self.assertEqual(extras[2], [17, 18, None, None, None, None])
        feedback = read_pharma_extras(source, None, feedback_rows={2})
        self.assertEqual(feedback, {2: list(range(17, 23))})
        for row in (3, 4):
            self.assertEqual(extras[row], list(range(17, 23)))
        book.close()

    def test_pharma_barcode_reference_for_gi_feedback(self):
        from converter.routing import template_paths
        with TemporaryDirectory() as root:
            template = root / 'src' / 'Reference' / 'Products-with-Barcode-Pharma.xlsx'
            template.parent.mkdir(parents=True)
            template.touch()
            options = RunOptions(root=root, output_dir=root / 'out', gpc=root / 'gpc.xlsx', mode='pharma')
            self.assertEqual(template_paths(options, 'pharma')['MyGS1'], template)

    def test_company_list_validation_and_precedence(self):
        self.assertEqual(company_ids(' 32276 , 19082912 '), '32276,19082912')
        self.assertEqual(company_ids('0032,0032,0042'), '0032,0042')
        for value in ('32276,,19082912', 'ABC', '32;42', ',32', '32,'):
            with self.subTest(value=value), self.assertRaises(ValueError):
                company_ids(value)
        path = Path('69597.xlsx').resolve()
        self.assertEqual(select_company_ids(path), '69597')
        self.assertEqual(select_company_ids(path, '32276,19082912'), '32276,19082912')
        self.assertEqual(select_company_ids(path, '32,42', {str(path): '10,20'}), '10,20')
        self.assertEqual(select_company_ids('description.xlsx'), '')
        with self.assertRaises(ValueError):
            select_company_ids(path, 'bad')

    def test_pharma_gi_maps_base_fields_and_company_list(self):
        with TemporaryDirectory() as root:
            reference = root / 'gsync.xlsx'
            book = Workbook()
            book.active.title = 'GI_template'
            book.active.append(GI_COLUMNS)
            for name, headers, values in (
                ('units', ['UnitOfMeasure English', 'UnitOfMeasure Arabic', 'UnitOfMeasure Code'], ['Piece', '\u0642\u0637\u0639\u0647', 'H87']),
                ('countries', ['country name English', 'country name Arabic', 'country code'], ['Egypt', '\u0645\u0635\u0631', 'EG']),
                ('gpc', ['GPC English', 'GPC Arabic', 'GPC code'], ['Medical Devices', '\u0627\u062c\u0647\u0632\u0629', '10005844'])):
                sheet = book.create_sheet(name)
                sheet.append(headers)
                sheet.append(values)
            book.save(reference)
            book.close()
            source = root / '69597.xlsx'
            book = Workbook()
            book.active.title = 'Input'
            book.active.append(HEADERS)
            values = [None] * 22
            values[1:4] = ['06971821403001', 'GTIN', 'Brand']
            values[5], values[7] = 'Device', 'Brand Device model'
            values[9:16] = [1, 'Piece', 'Egypt', 'Medical Devices', 'SKU01', 'https://example.com/a.jpg', 'active']
            # Pharma-only fields are not part of GI mapping or validation.
            values[17], values[20] = 'invalid date', 'EXTRA PACK INFO'
            book.active.append(values)
            book.save(source)
            book.close()
            options = RunOptions(root=root, output_dir=root / 'out', gpc=root / 'absent.xlsx',
                                 mode='pharma', ticket_id='test', gi_template=reference,
                                 company_id='32276,19082912')
            result = convert_file(source, options)
            self.assertEqual(result.ready_counts['GI'], 1, result.source_trace)
            saved = load_workbook(result.outputs['GI'])
            record = dict(zip(GI_COLUMNS, next(saved['GI_template'].iter_rows(min_row=2, max_row=2, values_only=True))))
            self.assertEqual(record['companies_to_be_added'], '32276,19082912')
            self.assertEqual(record['brand_name_en'], 'Brand')
            self.assertEqual(record['variant_name'], 'Brand Device model')
            self.assertEqual(record['sku_part_number'], 'SKU01')
            self.assertEqual(record['image_remote_url'], 'https://example.com/a.jpg')
            self.assertEqual(saved['GI_template'].max_column, len(GI_COLUMNS))
            saved.close()
            # General cleans repeated brand phrases before assembling the GI name.
            book = load_workbook(source)
            book.active.cell(2, 4, 'TRIO PRO')
            book.active.cell(2, 6, 'Tri Pro Body')
            book.active.cell(2, 8, 'Trio Pro Body Whisper')
            book.save(source)
            book.close()
            for mode in ('general', 'gsync', 'import'):
                result = convert_file(source, replace(options, mode=mode, import_type='general' if mode == 'import' else None))
                self.assertEqual(result.ready_counts['GI'], 1, result.source_trace)
                saved = load_workbook(result.outputs['GI'])
                record = dict(zip(GI_COLUMNS, next(saved['GI_template'].iter_rows(min_row=2, max_row=2, values_only=True))))
                self.assertEqual(record['functional_name'], 'Body')
                self.assertEqual(record['variant_name'], 'Whisper')
                self.assertEqual(record['name'], ('Trio pro' if mode == 'import' else 'TRIO PRO') + ' Body Whisper 1 Piece')
                saved.close()
            book = load_workbook(source)
            book.active.cell(2, 6, 'Tri Pr Body')
            book.active.cell(2, 8, 'Model')
            book.save(source)
            book.close()
            uncertain = convert_file(source, replace(options, mode='general'))
            self.assertEqual(uncertain.ready_counts['GI'], 0)
            self.assertIn('Brand Functional Review', uncertain.row_issues[2])
            gsync = convert_file(source, replace(options, mode='gsync'))
            self.assertEqual(gsync.ready_counts['GI'], 0)
            self.assertIn('Brand Functional Review', gsync.row_issues[2])
            bad = convert_file(source, replace(options, company_id='32,,42'))
            self.assertEqual(bad.ready_counts['GI'], 0)
            self.assertIn('Configuration Review', bad.row_issues[2])
