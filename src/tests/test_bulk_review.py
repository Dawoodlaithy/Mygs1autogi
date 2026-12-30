import tkinter as tk
import unittest
from tkinter import ttk
from unittest.mock import patch

from converter.bulk_review import BulkReview


class BulkReviewTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(str(error))
        self.root.withdraw()
        self.addCleanup(self.root.destroy)
        self.tree = ttk.Treeview(self.root, columns=('Check',), show='headings')
        self.decisions = {}
        self.bulk = BulkReview(self.root, self.tree, self.decisions, 4, lambda: None, pharma=True)
        self.options = {
            1: [((6,19,0),6,'Cream',95), ((7,19,0),7,'Cream',95)],
            2: [((6,10,0),6,'Box',82)],
            3: [],
        }
        for i in self.options:
            self.tree.insert('', 'end', iid=str(i))
        self.bulk.reset(self.options)

    @patch('converter.bulk_review.messagebox.askokcancel')
    def test_select_all_and_cancel(self, confirm):
        self.assertFalse(self.bulk.checked)
        self.bulk.select.invoke()
        self.assertEqual(self.bulk.checked, {'1','2'})
        self.assertEqual(self.bulk.products(), {6,7})
        confirm.return_value = False
        self.assertFalse(self.bulk.apply())
        self.assertFalse(self.decisions)
        self.assertEqual(len(self.bulk.checked),2)
        confirm.reset_mock()
        confirm.return_value = True
        self.assertTrue(self.bulk.apply())
        confirm.assert_called_once()
        self.assertIn('formulation',confirm.call_args.args[1])
        self.assertEqual(len(self.decisions),3)

    def test_high_confidence_filter_and_manual_rows(self):
        self.bulk.high()
        self.assertEqual(self.bulk.checked,{'1'})
        self.bulk.toggle('3')
        self.assertEqual(self.bulk.checked,{'1'})
        self.tree.delete('1')
        self.bulk.reset({2:self.options[2],3:[]})
        self.assertFalse(self.bulk.checked)
        self.bulk.select.invoke()
        self.assertEqual(self.bulk.checked,{'2'})
        self.bulk.clear()
        self.assertFalse(self.bulk.checked)
