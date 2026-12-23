import unittest
from datetime import date
from converter.text import clean_variant, clean_variants, clean_descriptions
from converter.source import Product
from converter.conversion import assemble
from converter.config import GI_COLUMNS


class VariantCleanupTests(unittest.TestCase):
    def test_english_whole_phrases_keep_specifications(self):
        self.assertEqual(clean_variant('Hitachi 4-Door Refrigerator, 638 Liters', 'HITACHI', 'Refrigerator'),
                         '4-Door 638 Liters')
        self.assertEqual(clean_variant('Hitachi Hitachi Refrigerator', 'HITACHI', 'Refrigerator'), '')
        self.assertEqual(clean_variant('Cooler refrigerator-safe 4-Door', 'Cool', 'Fridge'),
                         'Cooler refrigerator-safe 4-Door')
        self.assertEqual(clean_variant('Air Conditioner ACME 220 V', 'Acme', 'Air Conditioner'), '220 V')
        self.assertEqual(clean_variant('Air filter 220 V', 'Acme', 'Air Conditioner'), 'Air filter 220 V')

    def test_arabic_spelling_equivalence(self):
        self.assertEqual(clean_variant('\u062b\u0644\u0627\u062c\u0647 \u0647\u064a\u062a\u0627\u0634\u0649 4 \u0628\u0627\u0628 638 \u0644\u062a\u0631',
                                      '\u0647\u064a\u062a\u0627\u0634\u064a', '\u062b\u0644\u0627\u062c\u0647'),
                         '4 \u0628\u0627\u0628 638 \u0644\u062a\u0631')
        self.assertEqual(clean_variant('\u062b\u0644\u0627\u062c\u0629 4', '', '\u062b\u0644\u0627\u062c\u0647'), '4')

    def test_input_products_and_generated_names(self):
        values = [None] * 16
        values[1:9] = ['8850207538811', 'GTIN', 'HITACHI', '\u0647\u064a\u062a\u0627\u0634\u064a',
                       'Refrigerator', '\u062b\u0644\u0627\u062c\u0647', 'Hitachi 4-Door Refrigerator, 638 Liters',
                       '\u062b\u0644\u0627\u062c\u0647 \u0647\u064a\u062a\u0627\u0634\u0649 4 \u0628\u0627\u0628']
        values[9:12] = [1, 'Piece', 'Egypt']
        p = Product(6, values)
        self.assertEqual(p.values[7], values[7])
        self.assertEqual(clean_descriptions(p.values, 'general')[7], '4-Door 638 Liters')
        self.assertEqual(values[7], 'Hitachi 4-Door Refrigerator, 638 Liters')
        result = dict(zip(GI_COLUMNS, assemble(values, '36014', '10003695', date(2026, 11, 16),
                                               {'piece': '\u0642\u0637\u0639\u0647'}, set(), canonical_values=True)))
        self.assertEqual(result['name'], 'HITACHI Refrigerator 4-Door 638 Liters 1 Piece')
        self.assertEqual(result['variant_name'], '4-Door 638 Liters')
        self.assertEqual(result['arabic_name'], '\u0647\u064a\u062a\u0627\u0634\u064a \u062b\u0644\u0627\u062c\u0647 4 \u0628\u0627\u0628 1 \u0642\u0637\u0639\u0647')
        for family in ('md', 'pharma'):
            with self.subTest(family=family):
                self.assertEqual(clean_descriptions(p.values, family)[7:9], values[7:9])
                result = dict(zip(GI_COLUMNS, assemble(values, '36014', '10003695', date(2026, 11, 16),
                                                       {'piece': '\u0642\u0637\u0639\u0647'}, set(),
                                                       mode=family, canonical_values=True)))
                self.assertEqual(result['variant_name'], values[7])
                self.assertEqual(result['variant_name_arabic'], values[8])
