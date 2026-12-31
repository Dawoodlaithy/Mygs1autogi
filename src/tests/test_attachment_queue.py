from dataclasses import replace
from time import monotonic, sleep
import tkinter as tk
import unittest
from unittest.mock import patch

import test_combined_batch as fixtures
from converter.gui import ConverterApp
from converter.routing import run_files
from test_mygs1_review import TemporaryDirectory


class AttachmentQueueTests(unittest.TestCase):
    def test_independent_processing_continues_after_bad_file(self):
        with TemporaryDirectory() as root:
            files, options = fixtures.CombinedBatchTests().fixtures(root)
            broken = root / 'broken.xlsx'
            broken.write_bytes(b'invalid workbook')
            events = []
            failures = run_files([files[0],broken,files[1]], replace(options,combine_files=False),events.append)
            self.assertEqual(failures, 1)
            self.assertEqual([e['path'] for e in events if e['kind']=='result'],files)
            self.assertEqual([e['path'] for e in events if e['kind']=='file_error'],[broken])
            self.assertEqual([e['result'].gi_count for e in events if e['kind']=='result'],[2,2])

    @patch('converter.gui.messagebox.showinfo')
    @patch('converter.gui.messagebox.showwarning')
    def test_new_drop_failure_retry_and_clear_completed(self, warning, info):
        try:
            window = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        window.withdraw()
        self.addCleanup(window.destroy)
        with TemporaryDirectory() as root:
            (first,second), options = fixtures.CombinedBatchTests().fixtures(root)
            results = []
            def runner(files, settings, emit):
                def capture(event):
                    if event['kind'] == 'result':
                        results.append(event['result'])
                    emit(event)
                return run_files(files, settings, capture)
            app = ConverterApp(window,root,options,runner=runner,drop_initialization_error='test')
            app.ticket_id.set('1234')
            def run(action='pending'):
                app.start_run(action)
                deadline = monotonic()+20
                while app.running and monotonic()<deadline:
                    window.update()
                    sleep(.01)
                self.assertFalse(app.running)
            app.add_files([first])
            run()
            self.assertEqual(app.file_states[first],'Completed')
            original = second.read_bytes()
            second.write_bytes(b'bad file')
            app.add_files([second])
            self.assertEqual(app.run_targets('pending'),(second,))
            run()
            warning.assert_called_once()
            self.assertEqual(app.file_states[second],'Failed')
            self.assertEqual(len(results),1)
            app.clear_completed()
            self.assertEqual(app.files,[second])
            second.write_bytes(original)
            run('retry')
            self.assertEqual(app.file_states[second],'Completed')
            self.assertFalse(app.run_targets('pending'))
            self.assertEqual(len(app.results.get_children()),3)
            app.file_list.selection_set(str(second))
            self.assertEqual(app.run_targets('reprocess'),(second,))
            app.clear_completed()
            self.assertFalse(app.files)
            self.assertEqual(len(list(options.output_dir.rglob('GI_Ready*.xlsx'))),2)
            app.combine_files.set(True)
            app.add_files([first,second])
            run()
            self.assertEqual(len(results),3)
            combined = results[-1]
            self.assertTrue(combined.source_trace['combined'])
            self.assertEqual(combined.identical_duplicate_count,1)
            self.assertEqual(combined.ready_counts['GI'],3)
            self.assertEqual(set(app.file_states.values()),{'Completed'})
            self.assertFalse(app.run_targets('pending'))
            window.after_cancel(app.poll_id)

    def test_dashboard_fits_window(self):
        try:
            window = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        self.addCleanup(window.destroy)
        window.attributes('-alpha', 0)
        with TemporaryDirectory() as root:
            _, options = fixtures.CombinedBatchTests().fixtures(root)
            app = ConverterApp(window, root, options, drop_initialization_error='test')
            body = app.attachments.master
            for width, height in [(1366, 720), (480, 600), (1024, 768), (1920, 980)]:
                with self.subTest(width=width):
                    window.geometry(f'{width}x{height}+0+0')
                    window.update()
                    self.assertEqual(body.winfo_width(), body.master.winfo_width())
                    for widget in (app.restart_button, app.file_list, app.run_button, app.action_bar):
                        self.assertTrue(widget.winfo_ismapped())
                        right = widget.winfo_rootx() + widget.winfo_width()
                        self.assertLessEqual(right, window.winfo_rootx() + window.winfo_width())
                    self.assertLessEqual(app.run_button.winfo_rooty() + app.run_button.winfo_height(),
                                         window.winfo_rooty() + window.winfo_height())
            window.after_cancel(app.poll_id)
