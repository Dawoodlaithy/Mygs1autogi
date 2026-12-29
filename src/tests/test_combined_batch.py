import hashlib
import json
from dataclasses import replace
from pathlib import Path
import unittest
from openpyxl import Workbook, load_workbook
from converter.config import GI_COLUMNS, SOURCE_HEADERS
from converter.modes.pharma import HEADERS as PHARMA_HEADERS
from converter.routing import run_files
from converter.runner import RunOptions
from converter.paths import organize_result
from converter.batch import merge_ready
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime
from test_mygs1_review import TemporaryDirectory


class CombinedBatchTests(unittest.TestCase):
    def test_padded_duplicate_gtins(self):
        for across_files in (False, True):
            with self.subTest(across_files=across_files), TemporaryDirectory() as root:
                files, options = self.fixtures(root, conflicting=True)
                selected = files if across_files else files[:1]
                for path, cell, value in [(files[0], 'B3', 6970341685027),
                                          (selected[-1], 'B3' if across_files else 'B2', '06970341685027')]:
                    book = load_workbook(path)
                    book.active[cell] = value
                    book.save(path)
                    book.close()
                result = self.collect(selected, options)
                self.assertEqual(result.category_counts['Duplicate GTINs'], 2)
                self.assertEqual(result.gi_count, 2 if across_files else 0)

    def test_cancel_during_product_processing(self):
        from queue import Queue
        from threading import Event, Lock
        from unittest.mock import Mock, patch
        from converter.gui import ConverterApp
        from converter.routing import correct

        for count in (1, 2):
            with self.subTest(count=count), TemporaryDirectory() as root:
                files, options = self.fixtures(root)
                app = ConverterApp.__new__(ConverterApp)
                app.running, app.finalizing = True, False
                app.cancel_requested, app.cancel_lock = Event(), Lock()
                app.run_button, app.status = Mock(), Mock()
                app.events, app.runner = Queue(), run_files

                def cancel_on_row(values):
                    app.cancel_run()
                    return correct(values)

                with patch('converter.routing.correct', side_effect=cancel_on_row):
                    app.work(files[:count], replace(options, checkpoint=app.checkpoint))
                events = list(app.events.queue)
                self.assertTrue(events[-1]['cancelled'], events)
                self.assertFalse(any(e['kind'] in ('file_error', 'fatal', 'result') for e in events))
                self.assertFalse(options.output_dir.exists())

    def fixtures(self, root, pharma=False, conflicting=False):
        reference = root / 'gi.xlsx'
        book = Workbook()
        book.active.title = 'GI_template'
        book.active.append(GI_COLUMNS)
        for name, headers, value in (
            ('units', ['UnitOfMeasure English', 'UnitOfMeasure Arabic', 'UnitOfMeasure Code'], ['Piece', '\u0642\u0637\u0639\u0647', 'H87']),
            ('countries', ['country name English', 'country name Arabic', 'country code'], ['Egypt', '\u0645\u0635\u0631', 'EG']),
            ('gpc', ['GPC English', 'GPC Arabic', 'GPC code'], ['Medical Devices', '\u0627\u062c\u0647\u0632\u0629', '10005844'])):
            sheet = book.create_sheet(name)
            sheet.append(headers)
            sheet.append(value)
        book.save(reference)
        book.close()
        files = []
        for index, stem in enumerate(('101', '202'), 1):
            path = root / (stem + '.xlsx')
            book = Workbook()
            book.active.title = 'Input'
            book.active.append(PHARMA_HEADERS if pharma else SOURCE_HEADERS)
            for gtin in (f'012345678900{index}', '0123456789099'):
                values = [None] * (22 if pharma else 16)
                values[1:4] = [gtin, 'GTIN', 'Brand']
                values[5], values[7] = 'Device', 'Model ' + gtin
                if conflicting and gtin == '0123456789099':
                    values[7] += f' revision {index}'
                values[9:16] = [1, 'Piece', 'Egypt', 'Medical Devices', 'SKU' + gtin, None, 'active']
                book.active.append(values)
            book.save(path)
            book.close()
            files.append(path)
        options = RunOptions(root=root, output_dir=root / 'out', gpc=root / 'absent.xlsx',
                             gi_template=reference, ticket_id='batch')
        return files, options

    def collect(self, files, options):
        events = []
        failures = run_files(files, options, events.append)
        self.assertEqual(failures, 0, [e for e in events if e['kind'] == 'file_error'])
        results = [e['result'] for e in events if e['kind'] == 'result']
        self.assertEqual(len(results), 1)
        return results[0]

    def test_combined_gi_all_modes_and_cross_file_duplicates(self):
        modes = [('general', False, None), ('gsync', False, None), ('md', False, None),
                 ('md', True, None), ('import', False, 'general'), ('import', False, 'md'),
                 ('pharma', False, None)]
        for mode, general, import_type in modes:
            with self.subTest(mode=mode, general=general, import_type=import_type), TemporaryDirectory() as root:
                files, options = self.fixtures(root, pharma=mode == 'pharma', conflicting=True)
                hashes = [hashlib.sha256(p.read_bytes()).digest() for p in files]
                result = self.collect(files, replace(options, mode=mode, general=general, import_type=import_type))
                self.assertEqual((result.input_count, result.gi_count, result.rejected_count), (4, 2, 2))
                self.assertEqual(result.category_counts['Duplicate GTINs'], 2)
                self.assertEqual(result.outputs['GI'].name, 'GI_Ready_2_batch.xlsx')
                self.assertEqual(len(list(result.run_dir.rglob('*Ready*.xlsx'))), 1)
                saved = load_workbook(result.outputs['GI'])
                sheet = saved['GI_template']
                self.assertEqual([sheet.cell(r, 1).value for r in (2, 3)], ['0123456789001', '0123456789002'])
                self.assertEqual([sheet.cell(r, 14).value for r in (2, 3)], ['101', '202'])
                self.assertEqual(sheet['A2'].number_format, '@')
                identities = list(saved['Routing Diagnostics'].iter_rows(min_row=2, values_only=True))
                self.assertEqual([row[0] for row in identities], [str(p.resolve()) for p in files])
                saved.close()
                for issue_file in result.issue_files.values():
                    issue = load_workbook(issue_file)
                    self.assertIn('Routing Diagnostics', issue.sheetnames)
                    self.assertEqual(issue['Routing Diagnostics'].max_row, 2)
                    issue.close()
                self.assertEqual([hashlib.sha256(p.read_bytes()).digest() for p in files], hashes)
                audit = json.loads(result.audit_path.read_text(encoding='utf-8'))
                self.assertEqual(len(audit['sources']), 2)
                self.assertEqual(audit['cross_file_duplicate_gtins'], ['0123456789099'])
                organized = organize_result(result, options.output_dir)
                self.assertTrue(result.outputs['GI'].is_file())
                self.assertTrue(organized.is_dir())

    def test_identical_duplicates_in_single_and_combined_runs_for_all_modes(self):
        modes = [('general', False, None), ('gsync', False, None), ('md', False, None),
                 ('md', True, None), ('import', False, 'general'), ('import', False, 'md'),
                 ('pharma', False, None)]
        for mode, general, import_type in modes:
            with self.subTest(mode=mode, general=general, import_type=import_type), TemporaryDirectory() as root:
                files, options = self.fixtures(root, pharma=mode == 'pharma')
                options = replace(options, mode=mode, general=general, import_type=import_type)
                book = load_workbook(files[0])
                book.active.append([cell.value for cell in book.active[3]])
                book.active['H4'] = '  Model   0123456789099  '
                book.save(files[0])
                book.close()
                for paths, expected, rows in ((files[:1], (3, 2, 1), [4]), (files, (5, 3, 2), [4, 3])):
                    result = self.collect(paths, options)
                    self.assertEqual((result.input_count, result.gi_count, result.identical_duplicate_count), expected)
                    self.assertEqual(result.rejected_count, 0)
                    self.assertFalse(result.issue_files)
                    organize_result(result, options.output_dir)
                    book = load_workbook(result.identical_duplicate_file)
                    try:
                        sheet = book['Identical Duplicates']
                        copies = list(sheet.iter_rows(min_row=2, values_only=True))
                        self.assertEqual([row[2] for row in copies], rows)
                        self.assertEqual([row[3:7] for row in copies],
                                         [(str(files[0]), 'Input', 3, '0123456789099')] * len(rows))
                        self.assertEqual(sheet['G2'].number_format, '@')
                    finally:
                        book.close()

    def test_upload_import_and_pharma_template_merge(self):
        for destination, width in (('MyGS1', 16), ('Import', 14), ('MyGS1', 22)):
            with self.subTest(destination=destination, width=width), TemporaryDirectory() as root:
                paths = []
                for index in (1, 2):
                    book = Workbook()
                    sheet = book.active
                    sheet.title = 'Barcodes'
                    for col in range(1, width + 1):
                        sheet.cell(1, col, 'Header ' + str(col))
                    sheet.cell(5, 1, 'Examples')
                    sheet.cell(6, 2, '000' + str(index)).number_format = '@'
                    sheet.cell(6, 3, 'Product ' + str(index)).font = Font(bold=True)
                    if width == 22:
                        sheet.cell(6, 18, datetime(2025, 8, 21)).number_format = 'dd/mm/yyyy'
                    sheet.column_dimensions['B'].width = 25
                    validation = DataValidation(type='list', formula1='"one,two"')
                    validation.add('B6')
                    sheet.add_data_validation(validation)
                    diagnostics = book.create_sheet('Routing Diagnostics')
                    diagnostics.append(['Source File', 'Source Worksheet', 'Original Row', 'Intended Destination'])
                    diagnostics.append([f'source{index}.xlsx', 'Original', 100 + index, destination])
                    path = root / f'{index}.xlsx'
                    book.save(path)
                    book.close()
                    paths.append(path)
                output = root / 'combined.xlsx'
                self.assertEqual(merge_ready(paths, destination, output), 2)
                saved = load_workbook(output)
                sheet = saved['Barcodes']
                self.assertEqual(sheet['B6'].value, '0001')
                self.assertEqual(sheet['B7'].value, '0002')
                self.assertTrue(sheet['C7'].font.bold)
                self.assertEqual(sheet['B7'].number_format, '@')
                self.assertEqual(sheet.column_dimensions['B'].width, 25)
                self.assertEqual(str(sheet.data_validations.dataValidation[0].sqref), 'B6:B7')
                self.assertEqual(saved['Routing Diagnostics'].max_row, 3)
                self.assertEqual(sheet.max_column, width)
                if width == 22:
                    self.assertEqual(sheet['R7'].value, datetime(2025, 8, 21))
                    self.assertEqual(sheet['R7'].number_format, 'dd/mm/yyyy')
                saved.close()

    def test_mixed_destinations_get_one_combined_file_each(self):
        with TemporaryDirectory() as root:
            files, options = self.fixtures(root)
            templates = {}
            for dest in ('MyGS1', 'Import'):
                book = load_workbook(options.gi_template)
                book.remove(book['GI_template'])
                for old, new in (('units', 'UnitOfMeasure DropDown Values'), ('countries', 'countries DeopDownValues'),
                                 ('gpc', 'GPC DropDown Values')):
                    book[old].title = new
                sheet = book.create_sheet('Barcodes', 0)
                headers = ['Enter Data Below:'] + (SOURCE_HEADERS[1:] if dest == 'MyGS1' else SOURCE_HEADERS[2:15])
                sheet.append(headers)
                sheet.cell(4, 1, 'Mandatory?')
                for col in range(2, len(headers) + 1):
                    sheet.cell(4, col, 'No')
                sheet.cell(5, 1, 'Examples')
                path = root / (dest + '.xlsx')
                book.save(path)
                book.close()
                templates[dest] = path
            for index, path in enumerate(files, 1):
                book = load_workbook(path)
                sheet = book.active
                sheet.delete_rows(2, sheet.max_row)
                for kind, gtin in enumerate((f'622111111110{index}', f'012345678900{index}', None)):
                    values = [None] * 16
                    values[1:4] = [gtin, 'GTIN', 'Brand']
                    values[4:9] = ['\u0645\u0627\u0631\u0643\u0629', 'Device', '\u062c\u0647\u0627\u0632',
                                   f'Model {index}{kind}', '\u0635\u0641\u0629 ' + str(index) + str(kind)]
                    values[9:13] = [1, 'Piece', 'Egypt', 'Medical Devices']
                    sheet.append(values)
                book.save(path)
                book.close()
            result = self.collect(files, replace(options, mode='general', upload_template=templates['MyGS1'],
                                                  import_template=templates['Import']))
            self.assertEqual(result.input_count, 6)
            self.assertEqual(result.rejected_count, 0)
            self.assertEqual(result.ready_counts, {'MyGS1': 2, 'GI': 2, 'Import': 2})
            self.assertEqual(len(result.outputs), 3)
            for destination, path in result.outputs.items():
                book = load_workbook(path)
                sheet = book['GI_template' if destination == 'GI' else 'Barcodes']
                self.assertEqual(sheet.max_row, 3 if destination == 'GI' else 7)
                self.assertEqual(book['Routing Diagnostics'].max_row, 3)
                book.close()

    def test_single_file_stays_on_existing_flow(self):
        with TemporaryDirectory() as root:
            files, options = self.fixtures(root)
            result = self.collect(files[:1], options)
            self.assertNotIn('combined', result.source_trace)
            self.assertEqual(result.gi_count, 2)
            self.assertEqual(result.rejected_count, 0)

    def test_bad_input_is_reported_without_hiding_successful_sources(self):
        with TemporaryDirectory() as root:
            files, options = self.fixtures(root)
            events = []
            failures = run_files([files[0], root / 'missing.xlsx'], options, events.append)
            self.assertEqual(failures, 1)
            self.assertEqual(len([e for e in events if e['kind'] == 'file_error']), 1)
            result = next(e['result'] for e in events if e['kind'] == 'result')
            self.assertEqual(result.gi_count, 2)
            self.assertEqual(len(result.source_trace['failed_sources']), 1)
            self.assertTrue(result.outputs['GI'].exists())

    def test_exception_keeps_cross_file_gtins_and_explicit_company_ids(self):
        with TemporaryDirectory() as root:
            files, options = self.fixtures(root, conflicting=True)
            result = self.collect(files, replace(options, exception=True, company_id='32,42',
                                                  company_ids={str(files[1].resolve()): '99,88'}))
            self.assertEqual((result.gi_count, result.rejected_count), (4, 0))
            saved = load_workbook(result.outputs['GI'])
            self.assertEqual([saved['GI_template'].cell(r, 14).value for r in range(2, 6)],
                             ['32,42', '32,42', '99,88', '99,88'])
            saved.close()
