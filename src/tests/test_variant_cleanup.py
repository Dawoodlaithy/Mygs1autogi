import unittest
from datetime import date
from converter.text import clean_variant, clean_variants, clean_descriptions, remove_brand_phrase, brand_function_review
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

    def test_general_brand_removed_from_function_exact_and_fuzzy(self):
        values = [None] * 16
        values[3:9] = ['TRIO PRO', '\u062a\u0631\u064a\u0648 \u0628\u0631\u0648',
                       'Tri Pro Body Makhmaria Soft Whisper 6 gm',
                       '\u062a\u0631\u064a \u0628\u0631\u0648 \u0645\u062e\u0645\u0631\u064a\u0629',
                       'Trio Pro Body Makhmaria Soft Whisper 6 gm Model',
                       '\u062a\u0631\u064a\u0648 \u0628\u0631\u0648 \u0645\u062e\u0645\u0631\u064a\u0629']
        cleaned = clean_descriptions(values, 'general')
        self.assertEqual(cleaned[5], 'Body Makhmaria Soft Whisper 6 gm')
        self.assertEqual(cleaned[6], '\u0645\u062e\u0645\u0631\u064a\u0629')
        self.assertEqual(cleaned[7], 'Model')
        self.assertEqual(cleaned[8], '')
        self.assertEqual(cleaned[3:5], values[3:5])
        self.assertFalse(brand_function_review(values))
        self.assertEqual(clean_descriptions(cleaned, 'general'), cleaned)
        for family in ('md', 'pharma'):
            self.assertEqual(clean_descriptions(values, family)[5:9], values[5:9])
        self.assertEqual(remove_brand_phrase('Trio Pro Body', 'TRIO PRO')[0], 'Body')

    def test_fuzzy_brand_matching_does_not_remove_uncertain_or_unrelated_text(self):
        self.assertEqual(remove_brand_phrase('Tri Pr Body', 'TRIO PRO'), ('Tri Pr Body', True))
        for value, brand in (('2M Body', '3M'), ('Cooler Body', 'Cool'), ('Fruit Pro Body', 'TRIO PRO')):
            self.assertEqual(remove_brand_phrase(value, brand)[0], value)

    def test_mienta_gsync_join_and_md_pharma_exclusions(self):
        values = [None] * 16
        values[3], values[4] = 'Mienta', '\u0645\u064a\u0627\u0646\u062a\u0627'
        values[5] = 'Mienta - Air Fryer-8L-Digital-with Window-AF47935A'
        values[6] = '\u0642\u0644\u0627\u064a\u0629 \u0645\u064a\u0627\u0646\u062a\u0627 - 2000'
        values[9:12] = [1, 'Piece', 'Egypt']
        for mode in ('gsync', 'md', 'pharma'):
            result = dict(zip(GI_COLUMNS, assemble(values, '123', '10002034', date(2026, 11, 23),
                                                  {}, set(), mode=mode, canonical_values=True)))
            if mode == 'gsync':
                self.assertEqual(result['name'].casefold().count('mienta'), 1)
                self.assertEqual(result['arabic_name'].count(values[4]), 1)
            else:
                self.assertEqual(result['functional_name'], values[5])
                self.assertEqual(result['functional_name_arabic'], values[6])

    def test_general_import_sentence_case_only_descriptions(self):
        values = [None] * 16
        values[1], values[3], values[5], values[7] = '00123456', 'MY BRAND', 'BODY LOTION', 'SOFT SKIN'
        values[13], values[14] = 'MODEL-ABC', 'https://example.com/ABC'
        result = clean_descriptions(values, 'general', lowercase=True)
        self.assertEqual([result[i] for i in (3, 5, 7)], ['My brand', 'Body lotion', 'Soft skin'])
        for i in (1, 13, 14):
            self.assertEqual(result[i], values[i])
        self.assertEqual(clean_descriptions(values, 'general')[5], 'BODY LOTION')
        self.assertEqual(clean_descriptions(values, 'md', lowercase=True)[5], 'BODY LOTION')
        self.assertEqual(clean_descriptions(values, 'pharma', lowercase=True)[5], 'BODY LOTION')

    def test_packaging_is_not_a_brand_typo(self):
        values = [None] * 16
        values[3:9] = ['Vyalev', 'فياليف', 'Treatment', 'لعلاج التقلبات',
                       '120/2400MG Vial 7x10ml US/PR', '١٢٠/٢٤٠٠ مجم، فيال ٧ * ١٠ مل']
        self.assertFalse(brand_function_review(values))
        self.assertEqual(clean_descriptions(values, 'general')[8], values[8])
        self.assertEqual(remove_brand_phrase('VIALS 10ml', 'VialsX'), ('VIALS 10ml', False))
        self.assertEqual(remove_brand_phrase('فياليف فيال', 'فياليف'), ('فيال', False))
        self.assertEqual(remove_brand_phrase('Vial 10ml', 'Vial'), ('10ml', False))
        self.assertEqual(remove_brand_phrase('Vial Tri Pr', 'Trio Pro'), ('Vial Tri Pr', True))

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
