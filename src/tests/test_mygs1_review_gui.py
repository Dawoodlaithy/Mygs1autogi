from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from converter.gui import ConverterApp
from test_mygs1_review import TemporaryDirectory
from openpyxl import Workbook


class ReviewFlowTests(unittest.TestCase):
    def test_paste_then_workbook_and_two_exports(self):
        with TemporaryDirectory() as root:
            ready = root / 'submitted.xlsx'
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.cell(1, 1, 'Barcode')
            book.active.cell(6, 1, '00123456')
            book.active.cell(7, 1, '00123457')
            book.create_sheet('Lookup')
            book.save(ready)
            book.close()
            app = SimpleNamespace(running=False, root=None, options=SimpleNamespace(output_dir=root),
                                  paste_mygs1_errors=Mock(return_value=[('6', '1', 'Name', 'Invalid')]),
                                  choose_sheet=Mock(), append_log=Mock(), status=Mock())
            with patch('converter.gui.filedialog.askopenfilename', return_value=str(ready)) as choose_file, \
                 patch('converter.gui.filedialog.askdirectory', return_value=str(root)), \
                 patch('converter.gui.messagebox.showinfo') as info, \
                 patch('converter.gui.messagebox.showerror') as error:
                ConverterApp.review_mygs1_issues(app)
            app.paste_mygs1_errors.assert_called_once()
            choose_file.assert_called_once()
            app.choose_sheet.assert_not_called()
            error.assert_not_called()
            info.assert_called_once()
            self.assertTrue((root / 'Invalid_1.xlsx').exists())
            self.assertTrue((root / 'Clean_1.xlsx').exists())

    def test_cancelling_paste_does_not_open_files(self):
        app = SimpleNamespace(running=False, paste_mygs1_errors=Mock(return_value=None))
        with patch('converter.gui.filedialog.askopenfilename') as choose_file:
            ConverterApp.review_mygs1_issues(app)
        choose_file.assert_not_called()
