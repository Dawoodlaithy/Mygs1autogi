import unittest
from converter.text import pack_arabic_text
from converter.language import english_issues


class PackArabicTests(unittest.TestCase):
    def test_original_letter_order_and_case(self):
        expected = '\u0628\u064a \u0641\u064a \u062f\u064a \u0633\u064a'
        self.assertEqual(pack_arabic_text('PVDC'), expected)
        self.assertEqual(pack_arabic_text('pvdc'), expected)
        self.assertNotEqual(pack_arabic_text('PVCD'), expected)
        self.assertEqual(pack_arabic_text('Al/Al'), '\u0625\u064a \u0625\u0644/\u0625\u064a \u0625\u0644')

    def test_arabic_numbers_punctuation_and_dimensions(self):
        original = '\u0639\u0628\u0648\u0629 PVDC / 10 (2x3)'
        result = pack_arabic_text(original)
        self.assertEqual(result, '\u0639\u0628\u0648\u0629 \u0628\u064a \u0641\u064a \u062f\u064a \u0633\u064a / 10 (2*3)')
        self.assertEqual(english_issues([result], ['Pack Info Arabic']), {})
        self.assertTrue(english_issues(['PVDC'], ['Variant Arabic']))
        self.assertEqual(pack_arabic_text(result), result)
        self.assertIsNone(pack_arabic_text(None))
        self.assertEqual(pack_arabic_text(12), 12)

    def test_all_26_letters_have_names(self):
        result = pack_arabic_text('ABCDEFGHIJKLMNOPQRSTUVWXYZ')
        self.assertEqual(len(result.split()), 26)
        self.assertEqual(english_issues([result], ['Pack Info Arabic']), {})
