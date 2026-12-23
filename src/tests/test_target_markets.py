import unittest
from converter.dropdowns import Dropdown, Entry, References, country_values


class TargetMarketTests(unittest.TestCase):
    def setUp(self):
        self.refs = References.__new__(References)
        self.refs.unit = Dropdown([Entry('Count', 'count', 'C62')], 'unit')
        self.refs.country = Dropdown([Entry(name) for name in (
            'United Arab Emirates', 'Qatar', 'Oman', 'Egypt', 'Trinidad and Tobago',
            'Bonaire, Sint Eustatius and Saba')], 'country')

    def resolve(self, market):
        values = [None] * 16
        values[10], values[11] = 'Count', market
        return self.refs.resolve(values, 'Barcodes', 6, upload=True)

    def test_requested_cases_and_deduplication(self):
        for source, expected in (
            ('Dubai, Qatar, and Oman', 'United Arab Emirates,Qatar,Oman'),
            ('Dubai', 'United Arab Emirates'), ('Dubar', 'United Arab Emirates'),
            ('DUBAI; Qatar and Oman', 'United Arab Emirates,Qatar,Oman'),
            ('Dubai, UAE, Qatar; Qatar', 'United Arab Emirates,Qatar'),
            ('Egypt\u060cOman', 'Egypt,Oman')):
            with self.subTest(source=source):
                mapped, _, _, records = self.resolve(source)
                self.assertEqual(mapped[11], expected)
                self.assertFalse(any(r['status'] == 'review' for r in records))
                self.assertEqual(mapped[10], 'Count')

    def test_country_names_containing_separators_stay_whole(self):
        for source in ('Trinidad and Tobago', 'Bonaire, Sint Eustatius and Saba'):
            mapped, _, _, _ = self.resolve(source + ', Qatar')
            self.assertEqual(mapped[11], source + ',Qatar')

    def test_unknown_country_preserves_original_for_review(self):
        source = 'Dubai, Atlantis, Oman'
        mapped, _, _, records = self.resolve(source)
        self.assertEqual(mapped[11], source)
        self.assertTrue(any(r['field'] == 'Target Market' and r['status'] == 'review' for r in records))

    def test_blank_market(self):
        self.assertEqual(country_values(None, self.refs.country), [''])
        mapped, _, _, _ = self.resolve(None)
        self.assertEqual(mapped[11], '')
