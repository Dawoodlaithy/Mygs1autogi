from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class ProjectPaths:
    root: Path

    @property
    def app(self):
        return self.root / "src"

    @property
    def input(self):
        return self.root / "Input"

    @property
    def output(self):
        return self.root / "Output"

    @property
    def reference(self):
        return self.app / "Reference"

    @property
    def cache(self):
        return self.app / ".cache"

    @property
    def fixtures(self):
        return self.app / "tests" / "fixtures"


APP_DIR = Path(__file__).resolve().parents[1]
PROJECT_ROOT = APP_DIR.parent
PATHS = ProjectPaths(PROJECT_ROOT)
INPUT_DIR = PATHS.input
OUTPUT_DIR = PATHS.output
REFERENCE_DIR = PATHS.reference
CACHE_DIR = PATHS.cache

GCP_CODE = "622301170"
GPC_FILENAME = "GPC as of May 2026 v20260520 GB.xlsx"
GI_COLUMNS = (
    "gtin functional_name functional_name_arabic variant_name variant_name_arabic "
    "name arabic_name net_content net_content_arabic gcp_code category_code "
    "brand_name_en brand_name_ar companies_to_be_added target_market active_from "
    "discontinued_at sku_part_number translated image_remote_url supplier_code "
    "acid companies_to_be_removed product_type"
).split()
SOURCE_HEADERS = [
    "# Issues Margin", "Barcode", "Type", "Brand Name English", "Brand Name Arabic",
    "Functional Name English", "Functional Name Arabic", "Variant English", "Variant Arabic",
    "Net Content", "Unit Of Measures", "Target Market", "GPC", "Sku Number", "Image URL", "Product Status",
]
ALIASES = [
    ["issues_margin", "issue_margin", "issues"], ["gtin"], ["product_type"],
    ["brand_name", "brand_name_en"], ["brand_name_arabic", "brand_name_ar"],
    ["functional_name"], ["functional_name_arabic"], ["variant_name", "variant"],
    ["variant_name_arabic", "variant_arabic"], ["net_content"],
    ["unit_of_measure", "unit_of_measures", "unitofmeasure", "uom"], ["target_market"],
    ["gpc", "gpc_name", "category"], ["sku_number", "sku", "sku_part_number"],
    ["image_url", "image_remote_url"], ["product_status", "status"],
]
