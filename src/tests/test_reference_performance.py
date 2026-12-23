from dataclasses import replace
from unittest.mock import patch
from openpyxl import Workbook

from converter.gpc import GPCMatcher
from converter.routing import Configuration, cached_configuration
from converter.runner import RunOptions
from test_flexible_start_rows import folder


def test_cache_rechecks_all_gi_dependencies_and_thresholds():
    with folder() as root:
        reference = root / 'src' / 'Reference'
        reference.mkdir(parents=True)
        template = reference / 'GI.xlsx'
        supplemental = reference / 'Upload Mygs1.xlsx'
        template.touch()
        options = RunOptions(root, root / 'output', root / 'gpc.xlsx')
        with patch('converter.routing.configure', side_effect=lambda *args: Configuration(template)) as build:
            def lookup(settings=options):
                return cached_configuration(template, settings, 'general', 'GI', {})[1]

            assert not lookup()
            assert lookup()
            for path in (options.gpc, supplemental, template):
                path.write_bytes(b'changed')
                assert not lookup()
                assert lookup()
            assert not lookup(replace(options, minimum_score=91))
            assert build.call_count == 5


def test_gpc_loader_keeps_conflicting_codes_and_leading_zeroes():
    with folder() as root:
        path = root / 'gpc.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = 'Schema'
        sheet.append(['metadata'])
        sheet.append(['BrickTitle', 'BrickCode'])
        for code in ('00123', '00123', 456):
            sheet.append(['Sample', code])
        book.save(path)
        book.close()
        matcher = GPCMatcher.load(path)
        assert matcher.codes == {'00123', '456'}
        assert len(matcher.entries) == 2
        assert matcher.match('Sample').code is None
