"""One-time, backed-up rollback of the November 3 MD ingestion and unit updates."""
import ast
from datetime import datetime
import hashlib
import json
from pathlib import Path
import zipfile


ROOT = Path(__file__).resolve().parents[1]


def function(source, name):
    node = next(n for n in ast.parse(source).body if isinstance(n, ast.FunctionDef) and n.name == name)
    return '\n'.join(source.splitlines()[node.lineno-1:node.end_lineno])


def replace(source, old, new):
    if source.count(old) != 1:
        raise ValueError(f'Rollback expects exactly one matching block: {old[:100]!r}')
    return source.replace(old, new, 1)


def main():
    files = ['converter/mapping.py', 'converter/flexible.py', 'converter/text.py',
             'converter/routing.py', 'converter/gui.py', 'converter/dropdowns.py',
             'converter/units.py', 'tests/test_routing.py', 'tests/test_modes.py']
    removed = ['tests/test_md_ingestion.py', 'tests/test_unit_reference_regression.py',
               'tests/fixtures/md-ingestion', 'tests/fixtures/unit-reference',
               'tests/artifacts/unit-reference']
    original = {name: (ROOT/name).read_text(encoding='utf-8') for name in files}
    updated = dict(original)
    with zipfile.ZipFile(ROOT.parent/'src.zip') as history:
        for name in ('converter/dropdowns.py', 'converter/units.py'):
            updated[name] = history.read('src/'+name).decode('utf-8')
        mapping_history = history.read('src/converter/mapping.py').decode('utf-8')
        routing_history = history.read('src/converter/routing.py').decode('utf-8')
    s = updated['converter/mapping.py']
    s = replace(s, function(s, 'data_start'), function(mapping_history, 'data_start'))
    s = replace(s, '\n\n'+function(s, 'row_skip_reason'), '')
    updated['converter/mapping.py'] = s
    s = updated['converter/text.py']
    updated['converter/text.py'] = replace(s, '\n\n'+function(s, 'gtin_issues'), '')
    s = updated['converter/flexible.py']
    s = replace(s, 'data_start, row_skip_reason, APPROVED', 'data_start, APPROVED')
    s = replace(s, '        self.skipped_rows = {}\n', '')
    s = replace(s, '''                start = data_start_row or mapped.row + 1
                rows = self.actual_rows(sheet, start, mapped.columns)
                if rows and data_start_row is None:
                    start = rows[0]''', '''                start = data_start_row or data_start(sheet, mapped)
                if data_start_row is None:
                    while start <= sheet.max_row:
                        values = [c.value for c in sheet[start]]
                        marker = normalized(values[0]).rstrip(':?')
                        if not any(text(v) for v in values) or marker in {'field description','remark','remarks','mandatory','example','examples'}:
                            start += 1
                        else:
                            break
                rows = self.actual_rows(sheet, start)''')
    tree = ast.parse(s)
    cls = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == 'FlexibleSource')
    node = next(n for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == 'actual_rows')
    lines = s.splitlines(keepends=True)
    restored = '''    def actual_rows(self, sheet, start):
        rows = []
        cached = self.cached[sheet.title]
        for cells in sheet.iter_rows(min_row=start):
            marker = normalized(cells[0].value).rstrip(':?')
            if marker in {'field description', 'field descriptions', 'description', 'remarks', 'remark', 'mandatory', 'mandatory field', 'examples', 'example', 'instructions', 'instruction', 'enter data below', 'technical', 'data type', 'field type', 'template placeholder', 'sample', 'sample data'}:
                continue
            if sum(normalized(c.value) in {'yes','no','mandatory','optional'} for c in cells) >= 3:
                continue
            if any(text(cached.cell(c.row,c.column).value if c.data_type == 'f' else c.value) for c in cells):
                rows.append(cells[0].row)
            elif any(c.data_type == 'f' for c in cells):
                self.warnings.append(f'{sheet.title}!{cells[0].row}: ignored formula-only row without cached data.')
        return rows
'''
    s = ''.join(lines[:node.lineno-1]) + restored + ''.join(lines[node.end_lineno:])
    updated['converter/flexible.py'] = s
    s = updated['converter/routing.py']
    s = replace(s, 'from .text import clean_gtin, normalize, text, gtin_issues', 'from .text import clean_gtin, normalize, text')
    s = replace(s, ',reference_file=config.path', '')
    s = replace(s, '''            field_issues = [f'Unit of Measure not in reference: {text(d["original"])}'
                            if d['field']=='Unit Of Measures' else f'{d["field"]} needs review'
                            for d in audit if d['row']==p.row and d['status']=='review' and d['field']!='GPC']
            labels = [i for i in issues[p.row] if i!='Mapping Review' or not field_issues]
            row[0]='; '.join(dict.fromkeys(labels+field_issues))''', "            row[0]='; '.join(dict.fromkeys(issues[p.row]))")
    s = replace(s, "        if options.mode == 'md' and not options.general:\n            found.extend(gtin_issues(p.values[1]))\n", '')
    s = replace(s, '''               skipped_rows=source.skipped_rows.get(source.sheet.title, {}),
               zero_record_reason=('No readable formula caches; recalculate and save source.' if source.warnings else
                                   'Empty template: only headers, metadata, examples and empty rows.') if not source.products else '',
''', '')
    s = replace(s, function(s, 'result_lines'), function(routing_history, 'result_lines'))
    updated['converter/routing.py'] = s
    updated['converter/gui.py'] = replace(updated['converter/gui.py'], "                    if not r.input_count:\n                        status='Warning: no products detected'\n", '')
    s = updated['tests/test_routing.py']
    s = replace(s, '''    strict_md = mode=='md' and not general
    check(result,(0,1,2) if strict_md else (1,2,2))
    assert result.input_count==5 and result.rejected_count==(2 if strict_md else 0)
    if strict_md:assert result.issues['Invalid GTIN length']==2''', '    check(result,(1,2,2));assert result.input_count==5 and result.rejected_count==0')
    s = replace(s, "    if not strict_md:assert sheet['A3'].value=='0'", "    assert sheet['A3'].value=='0'")
    s = replace(s, '''    allowed=convert_file(path,replace(configured,mode='md',exception=True));check(allowed,(0,0,1))
    assert allowed.issues['Invalid GTIN length']==3
    assert 'Duplicate Data' not in allowed.issues''', "    allowed=convert_file(path,replace(configured,mode='md',exception=True));check(allowed,(2,1,1))")
    updated['tests/test_routing.py'] = s
    updated['tests/test_modes.py'] = replace(updated['tests/test_modes.py'], "    valid_product=synthetic_md();valid_product[1]='6934175011551'\n    fixture(valid, [valid_product])", '    fixture(valid, [synthetic_md()])')
    for name, source in updated.items():
        ast.parse(source, filename=name)
    backup = ROOT/'tools'/'backups'/('undo-last-two-'+datetime.now().strftime('%Y%m%d_%H%M%S'))
    backup.mkdir(parents=True)
    manifest = dict(restored_files=files, archived_additions=removed, before_sha256={})
    with zipfile.ZipFile(backup/'before-rollback.zip', 'w', zipfile.ZIP_DEFLATED) as archive:
        for name in files:
            path = ROOT/name
            archive.write(path, name)
            manifest['before_sha256'][name] = hashlib.sha256(path.read_bytes()).hexdigest()
        for name in removed:
            path = ROOT/name
            for item in ([path] if path.is_file() else path.rglob('*')):
                if item.is_file():
                    archive.write(item, str(item.relative_to(ROOT)))
    for name, source in updated.items():
        (ROOT/name).write_text(source, encoding='utf-8')
    for name in removed:
        path = (ROOT/name).resolve()
        destination = (backup/'removed'/name).resolve()
        if not path.is_relative_to(ROOT) or not destination.is_relative_to(backup):
            raise ValueError('Unsafe archive move')
        destination.parent.mkdir(parents=True, exist_ok=True)
        path.rename(destination)
    (backup/'manifest.json').write_text(json.dumps(manifest, indent=2), encoding='utf-8')
    print(backup)


if __name__ == '__main__':
    main()
