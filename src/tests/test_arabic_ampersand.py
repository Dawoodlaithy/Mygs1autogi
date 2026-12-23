import unittest
from converter.text import arabic_text, pack_arabic_text, clean_descriptions


class ArabicAmpersandTests(unittest.TestCase):
    def test_arabic_fields_replace_ampersand_with_waw(self):
        value = '\u0634\u0627\u0645\u0628\u0648&\u0628\u0644\u0633\u0645'
        expected = '\u0634\u0627\u0645\u0628\u0648 \u0648 \u0628\u0644\u0633\u0645'
        self.assertEqual(arabic_text(value), expected)
        self.assertEqual(pack_arabic_text(value), expected)
        for family in ('general', 'md', 'pharma'):
            values = [None] * 16
            values[3:9] = ['Brand & Co', value, 'Shampoo & Conditioner', value, 'A & B', value]
            result = clean_descriptions(values, family)
            for index in (4, 6, 8):
                self.assertNotIn('&', result[index])
            for index in (3, 5, 7):
                self.assertIn('&', result[index])
        self.assertEqual(arabic_text('  \u0623  &   \u0628 '), '\u0623 \u0648 \u0628')
