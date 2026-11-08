"""Desktop by default; explicit batch mode and legacy single-file CLI."""
import argparse
from datetime import date
from pathlib import Path
import sys
import json

from converter.config import GPC_FILENAME, PROJECT_ROOT, ProjectPaths
from converter.modes import HANDLERS, get_handler
from converter.runner import RunOptions, run_files
from converter.paths import require_ticket

ROOT = PROJECT_ROOT


def main(argv=None):
    paths = ProjectPaths(ROOT)
    parser = argparse.ArgumentParser(description="Local MyGS1-to-GI desktop and batch converter.")
    parser.add_argument("input", nargs="?", type=Path, help="One Excel input (.xlsx, .xlsm, .xls, .xlsb)")
    parser.add_argument("--batch", action="store_true", help="Process Input without opening the desktop interface")
    parser.add_argument("--mode", choices=HANDLERS, default="gsync")
    parser.add_argument("--general", action="store_true", help="MD only: validate and export using the MD upload template")
    parser.add_argument('--import-type',choices=('general','md'),help='Required for Import: General or MD template')
    parser.add_argument("--ticket-id", default="", help="Required run Ticket ID, preserved as text")
    parser.add_argument("--exception", action="store_true", help="Allow duplicate GTINs and product names; other errors still apply")
    parser.add_argument("--input-dir", type=Path, default=paths.input)
    parser.add_argument("--output-dir", type=Path, default=paths.output)
    parser.add_argument("--gpc", type=Path, default=paths.reference / GPC_FILENAME)
    parser.add_argument("--template", type=Path, help="Mode-specific template (General: Upload Mygs1.xlsx)")
    parser.add_argument('--pharma-output', choices=('upload','gi'), help='Compatibility option; automatic GTIN routing determines every output')
    parser.add_argument('--upload-template',type=Path,help='Family-specific MyGS1 destination template')
    parser.add_argument('--import-template',type=Path,help='Family-specific barcode-free Import destination template')
    parser.add_argument('--gi-template',type=Path,help='GI destination lookup/style reference')
    parser.add_argument('--company-ids',type=Path,help='JSON object mapping absolute source paths to explicit Company IDs')
    parser.add_argument("--sheet", help="Gsync/General source worksheet; required when ambiguous")
    parser.add_argument("--company-id", help="Explicit Company ID default for GI candidates in descriptive filenames")
    parser.add_argument("--mapping-profile", type=Path, help="Confirmed source column mapping JSON profile for any product family")
    parser.add_argument("--processing-date", type=date.fromisoformat, default=None, metavar="YYYY-MM-DD")
    parser.add_argument("--minimum-score", type=float, default=90)
    parser.add_argument("--minimum-lead", type=float, default=5)
    parser.add_argument("--header-minimum-score", type=float, default=95)
    parser.add_argument("--header-minimum-lead", type=float, default=5)
    parser.add_argument("--unit-minimum-score", type=float, default=None, help="Default: 90 for all workflows")
    parser.add_argument("--unit-minimum-lead", type=float, default=5)
    parser.add_argument("--country-minimum-score", type=float, default=90)
    parser.add_argument("--country-minimum-lead", type=float, default=5)
    parser.add_argument("--data-start-row", type=int)
    args = parser.parse_args(argv)
    if args.import_type and args.mode!='import':
        parser.error('--import-type requires --mode import')
    if args.mode=='import' and (args.batch or args.input) and not args.import_type:
        parser.error('--mode import requires --import-type general|md')
    if args.mode=='import' and args.import_type=='md' and args.exception:
        from converter.modes.import_mode import EXCEPTION_ERROR
        parser.error(EXCEPTION_ERROR)
    if args.general and args.mode != "md":
        parser.error("--general is supported only with --mode md")
    if args.mode == "md" and args.general and args.exception:
        from converter.modes.md_general import EXCEPTION_ERROR
        parser.error(EXCEPTION_ERROR)
    try:
        args.input_dir.mkdir(parents=True, exist_ok=True)
        args.output_dir.mkdir(parents=True, exist_ok=True)
        options = RunOptions(ROOT, args.output_dir, args.gpc, args.mode, args.template,
                             args.processing_date, args.minimum_score, args.minimum_lead, args.data_start_row, args.ticket_id, args.exception, args.sheet,
                             general=args.general, header_minimum=args.header_minimum_score,
                             header_lead=args.header_minimum_lead, unit_minimum=args.unit_minimum_score,
                             unit_lead=args.unit_minimum_lead, company_id=args.company_id, mapping_profile=args.mapping_profile,
                             country_minimum=args.country_minimum_score,country_lead=args.country_minimum_lead,import_type=args.import_type,pharma_output=args.pharma_output,
                             upload_template=args.upload_template,import_template=args.import_template,gi_template=args.gi_template,
                             company_ids=json.loads(args.company_ids.read_text(encoding='utf-8')) if args.company_ids else None)
        if not args.batch and args.input is None:
            from converter.gui import launch
            return launch(args.input_dir, options)
        get_handler(args.mode)
        require_ticket(args.ticket_id)
        files = [args.input] if args.input else sorted(
            p for p in args.input_dir.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".xlsb"))
        files = [p for p in files if not p.name.startswith("~$")]
        if not files:
            print(f"No supported Excel files found in {args.input_dir}.", file=sys.stderr)
            return 1

        def emit(event):
            if event["kind"] == "log":
                print(event["message"], flush=True)
            elif event["kind"] == "file_error":
                print(f"ERROR {event['path'].name}: {event['message']}", file=sys.stderr)

        return 1 if run_files(files, options, emit) else 0
    except Exception as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    raise SystemExit(main())
