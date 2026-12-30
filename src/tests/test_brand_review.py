import unittest
from unittest.mock import Mock
from openpyxl import Workbook, load_workbook

from converter.mygs1_review import create_review, parse_pasted_errors
from converter.brand_review import read_brands
from test_mygs1_review import TemporaryDirectory


MESSAGE = 'English trade name is duplicated in Database with other arabic trade name'
REVERSE = 'Arabic trade name is duplicated in Database with other English trade name'


def save(file, title, rows):
    book = Workbook()
    book.active.title = title
    for row in rows:
        book.active.append(row)
    book.save(file)
    book.close()
    return file


def reference(folder):
    return save(folder/'Brand Names.xlsx','Trade Name',[
        ['Trade Name ID','Trade Name Arabic','trade Name English ','number of products','Sector Name'],
        ['1','أمريز','Amrase',1,'Pharma'],['2','نور','Noor',5,'General']])


class BrandReviewTests(unittest.TestCase):
    def test_all_layouts_and_mixed_errors(self):
        for title, headers in [
            ('Barcodes',['Barcode','Trade Name English','Trade Name Arabic']),
            ('Barcodes',['Barcode','Brand Name English','Brand Name Arabic']),
            ('Barcodes',['SKU','Brand Name English','Brand Name Arabic']),
            ('GI_template',['gtin','brand_name_en','brand_name_ar'])]:
            with self.subTest(headers=headers), TemporaryDirectory() as folder:
                start = 6 if title=='Barcodes' else 2
                ready = save(folder/'submitted.xlsx',title,[headers]+[[]]*(start-2)+[
                    ['001','Amrase','أمراز'],['002','Nor','نور'],['003','Amrase','أمراز'],
                    ['004','Amrase','أمراز'],['005','Amrase','أمراز']])
                brands = reference(folder)
                originals = [f.read_bytes() for f in (ready, brands)]
                entries = parse_pasted_errors('Row number\tError Count\tColumn Name\tError Type\n'
                    f'{start}\t1\tProduct english trade name\t{MESSAGE}\n'
                    f'{start+1}\t1\tProduct arabic trade name\t{REVERSE}\n'
                    f'{start+2}\t2\tProduct english trade name\t{MESSAGE}\n'
                    'SKU\tInvalid SKU\n'
                    f'{start+3}\t1\tProduct english trade name\t{MESSAGE}')
                def decide(rows, choices):
                    self.assertEqual([p.row for p in rows],list(range(start,start+4)))
                    self.assertTrue(rows[0].matches(choices[0]))
                    self.assertTrue(rows[1].matches(choices[1]))
                    return {r.row:next(b for b in choices if r.matches(b)) for r in rows[:3]}
                result = create_review(ready,None,folder/'issues.xlsx',entries=entries,
                    clean_output_path=folder/'clean.xlsx',strict_rows=True,name_by_error=True,
                    brand_names_path=brands,brand_reviewer=decide)
                self.assertEqual((result.approved,result.corrected,result.ready,result.matched),(3,2,3,2))
                def products(path):
                    book = load_workbook(path,read_only=True)
                    try:
                        return [r for r in book.active.iter_rows(min_row=start,values_only=True) if r[0]]
                    finally:
                        book.close()
                self.assertEqual(products(result.clean_path),[('001','Amrase','أمريز'),('002','Noor','نور'),
                                                            ('005','Amrase','أمراز')])
                self.assertFalse(list(folder.glob('MyGS1 Brand Corrections*.xlsx')))
                self.assertEqual([f.name for f in result.error_paths],
                                 ['Invalid SKU_1.xlsx','English Trade Name Conflict_1.xlsx'])
                self.assertEqual(products(result.error_paths[0]),[('003','Amrase','أمريز','Invalid SKU')])
                self.assertEqual(products(result.error_paths[1]),[('004','Amrase','أمراز','English Trade Name Conflict')])
                self.assertEqual(originals,[f.read_bytes() for f in (ready,brands)])

    def test_optional_attachment_and_cancel(self):
        with TemporaryDirectory() as folder:
            ready = save(folder/'input.xlsx','GI_template',[['gtin','brand_name_en','brand_name_ar'],['001','Amrase','أمراز']])
            brands = reference(folder)
            review = Mock(return_value=None)
            entries = [(2,1,'Product english trade name',MESSAGE)]
            with self.assertRaises(InterruptedError):
                create_review(ready,None,folder/'cancel.xlsx',entries=entries,
                              brand_names_path=brands,brand_reviewer=review)
            self.assertFalse((folder/'cancel.xlsx').exists())
            create_review(ready,None,folder/'no-reference.xlsx',entries=entries,brand_reviewer=review)
            create_review(ready,None,folder/'unrelated.xlsx',entries=[(2,1,'Brand','Duplicate product')],
                          brand_names_path=brands,brand_reviewer=review)
            review.assert_called_once()
            with self.assertRaises(ValueError):
                read_brands(ready)
