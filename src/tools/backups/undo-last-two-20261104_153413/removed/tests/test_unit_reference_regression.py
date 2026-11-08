from pathlib import Path
import json

import pytest
from openpyxl import load_workbook

from converter.dropdowns import ALIASES, Dropdown, Entry, References
from converter.flexible import FlexibleSource
from converter.routing import convert_file
from converter.runner import RunOptions
from converter.units import UnitLookup

SRC = Path(__file__).resolve().parents[1]


def test_exact_box():
    match=Dropdown([Entry('Box','صندوق','BX'),Entry('Book'),Entry('Base box')],'unit').match('  bOx ')
    assert (match.status,match.english,match.method)==('accepted','Box','Exact English')


def test_approved_box_alias_and_missing_target(monkeypatch):
    # Test a supplied approval; production does not contain this invented approval.
    monkeypatch.setitem(ALIASES['unit'],'box','Approved shipping container')
    match=Dropdown([Entry('Approved shipping container','صندوق')],'unit').match('Box')
    assert (match.status,match.english,match.method)==('accepted','Approved shipping container','Alias')
    assert Dropdown([Entry('Base box'),Entry('Book')],'unit').match('Box').status=='review'


@pytest.mark.parametrize('minimum',[0,90,100])
def test_missing_box_never_maps_to_similar_unit(minimum):
    result=Dropdown([Entry('Book'),Entry('Base box'),Entry('Piece')],'unit',minimum=minimum,lead=0).match('Box')
    assert result.status=='review' and not result.english
    assert result.reason=='Unit of Measure not in reference: Box'
    assert 'abbreviation' not in result.reason


def test_precedence_canonical_code_arabic_alias(monkeypatch):
    monkeypatch.setitem(ALIASES['unit'],'token','Alias target')
    entries=[Entry('Token'),Entry('Code target',code='token'),Entry('Arabic target',arabic='token'),Entry('Alias target')]
    for expected,method in [('Token','Exact English'),('Code target','Exact Code'),('Arabic target','Exact Arabic'),('Alias target','Alias')]:
        result=Dropdown(entries,'unit').match('token')
        assert (result.english,result.method)==(expected,method)
        entries.pop(0)


@pytest.mark.parametrize('value',['Pc','Pcs','Pece','قطعة','قطعه','قِطْعـه'])
def test_existing_approved_aliases_shared(value):
    assert Dropdown([Entry('Piece','قطعه','H87')],'unit').match(value).english=='Piece'
    assert UnitLookup([('Piece','قطعه')]).match(value).english=='Piece'
    assert Dropdown([Entry('Book')],'unit').match(value).status=='review'


def test_short_code_and_conflict_safeguards():
    assert Dropdown([Entry('Book'),Entry('Base box')],'unit',0,0).match('bxz').status=='review'
    assert Dropdown([Entry('Piece',code='PC'),Entry('Pack',code='PC')],'unit').match('PC').status=='review'


def test_supplied_rejection_evidence():
    folder=SRC/'tests'/'fixtures'/'unit-reference'
    audit=json.loads((folder/'routing_audit.json').read_text(encoding='utf-8'))
    unit=next(d for d in audit['reference_value_mappings'] if d['field']=='Unit Of Measures')
    assert unit['original']=='Box' and unit['row']==6
    assert unit['reason']=='Short abbreviations require an exact reference code or approved alias'
    assert {s['english'] for s in unit['suggestions']} >= {'Book','Base box'}
    report=load_workbook(folder/'Mapping Review_GI_1_114562.xlsx',read_only=True)
    try:
        sheet=report['Source Issues'];headers=list(next(sheet.values))
        assert sheet.cell(2,headers.index('Unit Of Measures')+1).value=='Box'
    finally:report.close()


@pytest.mark.skipif(not (SRC/'Reference'/'Gysnc Sheet.xlsx').exists(),reason='Active reference not available')
def test_actual_md_row_and_destination_reference(tmp_path):
    source_path=SRC/'tests'/'fixtures'/'md-ingestion'/'36450.xlsx'
    reference=SRC/'Reference'/'Gysnc Sheet.xlsx'
    source=FlexibleSource(source_path,routing=True)
    try:
        assert source.header_row==1 and source.start==6 and len(source.products)==1
        assert source.products[0].values[10]=='Box'
        assert all(d['method']=='exact' for label,d in source.mapping_details.items()
                   if label in ('Barcode','Unit Of Measures','GPC','Target Market'))
    finally:source.close()
    result=convert_file(source_path,RunOptions(SRC.parent,tmp_path/'Output',tmp_path/'unused.xlsx',
                        mode='md',ticket_id='114562',gi_template=reference))
    assert result.input_count==1 and result.rejected_count==1 and result.gi_count==0
    audit=json.loads(result.audit_path.read_text(encoding='utf-8'))
    records={d['field']:d for d in audit['reference_value_mappings']}
    assert records['GPC']['code']=='10005844' and records['GPC']['status']=='accepted'
    assert records['Target Market']['code']=='EG' and records['Target Market']['status']=='accepted'
    unit=records['Unit Of Measures']
    assert unit['reason']=='Unit of Measure not in reference: Box'
    assert unit['original']=='Box' and unit['canonical_result'] is None
    assert Path(unit['reference_file'])==reference
    assert unit['reference_sheets'][0]['sheet']=='UnitOfMeasure DropDown Values'
    assert unit['method']=='Unresolved' and unit['score']<90
    report=load_workbook(next(iter(result.issue_files.values())))
    try:
        sheet=report['Source Issues'];headers=[c.value for c in sheet[1]]
        assert headers[0]=='Issue'
        assert sheet.cell(2,1).value=='Unit of Measure not in reference: Box'
        assert sheet.cell(2,headers.index('Unit Of Measures')+1).value=='Box'
        assert sheet.cell(2,headers.index('Net Content')+1).value==1
    finally:report.close()
