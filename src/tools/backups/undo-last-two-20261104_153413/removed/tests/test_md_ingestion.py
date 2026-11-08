from dataclasses import replace
from pathlib import Path
import hashlib

import pytest
from openpyxl import Workbook, load_workbook

from converter.config import SOURCE_HEADERS
from converter.flexible import FlexibleSource, SheetChoice
from converter.mapping import data_start, map_row
from converter.routing import convert_file, result_lines
from converter.text import gtin_issues
from test_general import product
from test_routing import configured

REAL = Path(__file__).parent / 'fixtures' / 'md-ingestion' / '36450.xlsx'


def source_file(path, header=1, start=5, barcode='6934175011551', col=2, example=False):
    book=Workbook();sheet=book.active;sheet.title='Barcodes'
    labels=list(SOURCE_HEADERS);values=product(**{'1':barcode})
    labels[1]='  gTiN  '
    labels[1],labels[col-1]=labels[col-1],labels[1]
    values[1],values[col-1]=values[col-1],values[1]
    for c,v in enumerate(labels,1):sheet.cell(header,c,v)
    for r in range(header+1,start):
        sheet.cell(r,1,'Mandatory?' if r==start-1 else 'Field Description')
        if r==start-1:
            for c in range(2,17):sheet.cell(r,c,'Yes')
    if example:
        sheet.cell(start,1,'Examples');sheet.cell(start,col,'6221234567891');start+=1
    for c,v in enumerate(values,1):sheet.cell(start,c,v)
    book.save(path);book.close();return path


@pytest.mark.skipif(not REAL.exists(),reason='Supplied 36450.xlsx unavailable')
def test_supplied_workbook(configured):
    before=hashlib.sha256(REAL.read_bytes()).hexdigest()
    source=FlexibleSource(REAL,routing=True,allow_empty=True)
    try:
        assert source.sheet.title=='Barcodes' and source.header_row==1
        assert len(source.products)==1 and source.products[0].values[1]=='6934175011551'
        # The supplied copy has a repeated header at row 5 and its product at 6.
        assert source.products[0].row==6
    finally:source.close()
    result=convert_file(REAL,replace(configured,mode='md',ticket_id='114562'))
    assert result.input_count==1 and result.gi_count+result.rejected_count==1
    assert hashlib.sha256(REAL.read_bytes()).hexdigest()==before
    log='\n'.join(result_lines(result))
    assert 'Barcode column detected: B' in log and 'Total product records detected: 1' in log


@pytest.mark.skipif(not REAL.exists(),reason='Supplied 36450.xlsx unavailable')
def test_supplied_product_at_row_five(tmp_path):
    book=load_workbook(REAL);book['Barcodes'].delete_rows(5)
    path=tmp_path/'row-five.xlsx';book.save(path);book.close()
    source=FlexibleSource(path,routing=True,allow_empty=True)
    try:
        assert source.header_row==1 and source.start==5
        assert [(p.row,p.values[1]) for p in source.products]==[(5,'6934175011551')]
        assert source.skipped_rows['Barcodes'][4]=='Template metadata'
    finally:source.close()


@pytest.mark.parametrize('start',[2,3,4,5,6,7])
@pytest.mark.parametrize('col',[1,2,3,11])
def test_product_start_and_column(tmp_path,start,col):
    path=source_file(tmp_path/'input.xlsx',start=start,col=col)
    source=FlexibleSource(path,routing=True)
    try:
        assert [(p.row,p.values[1]) for p in source.products]==[(start,'6934175011551')]
        assert source.start==start
        mapped=map_row([c.value for c in source.sheet[1]])
        assert data_start(source.sheet,mapped)==start
    finally:source.close()


@pytest.mark.parametrize('header',[2,7,10,19])
def test_delayed_header_and_examples(tmp_path,header):
    source=FlexibleSource(source_file(tmp_path/'input.xlsx',header=header,start=header+4,example=True),routing=True)
    try:
        assert source.header_row==header
        assert [p.row for p in source.products]==[header+5]
    finally:source.close()


def test_leading_zero(tmp_path):
    source=FlexibleSource(source_file(tmp_path/'input.xlsx',barcode='00012345600012'),routing=True)
    assert source.products[0].values[1]=='00012345600012'
    source.close()


def test_example_word_in_real_brand_is_not_metadata(tmp_path):
    book=Workbook();sheet=book.active
    sheet.append(['Brand Name English','Barcode','Functional Name English'])
    sheet.append(['Examples','6934175011551','Analyzer'])
    path=tmp_path/'brand.xlsx';book.save(path);book.close()
    source=FlexibleSource(path,routing=True)
    assert len(source.products)==1 and source.products[0].values[3]=='Examples'
    source.close()


@pytest.mark.parametrize('gtin,reason',[('123','Invalid GTIN length'),('6934175011552','Invalid GTIN check digit'),('invalid','Invalid GTIN characters')])
def test_invalid_gtin_counted_and_rejected(tmp_path,configured,gtin,reason):
    result=convert_file(source_file(tmp_path/'input.xlsx',barcode=gtin),replace(configured,mode='md'))
    assert result.input_count==1 and result.rejected_count==1 and result.gi_count==0
    assert reason in result.row_issues[5]
    assert any('[REJECTED] Row 5 - '+reason in line for line in result_lines(result))


@pytest.mark.parametrize('gtin',['96385074','036000291452','6934175011551','00012345600012'])
def test_supported_lengths(gtin):
    assert gtin_issues(gtin)==[]


def test_empty_template_warning(tmp_path,configured):
    book=Workbook();book.active.append(SOURCE_HEADERS);book.active.append(['Mandatory?']+['Yes']*15)
    path=tmp_path/'empty.xlsx';book.save(path);book.close()
    result=convert_file(path,replace(configured,mode='md'))
    assert result.input_count==0
    assert any('[WARNING] No product records' in line for line in result_lines(result))
