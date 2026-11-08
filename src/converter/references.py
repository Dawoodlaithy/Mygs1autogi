"""Explicit reference roles; no filename fuzziness or product-example lookups."""
from dataclasses import dataclass
from .config import GPC_FILENAME


@dataclass(frozen=True)
class ReferencePolicy:
    templates: tuple
    output_sheet: str
    gpc_reference: str | None = None
    units_required: bool = False
    upload_values: str = "canonical_reference_fields"
    units_reference: str | None = None
    lookup_reference: str | None = None
    gpc_translation_reference: str | None = None


WORKFLOWS = {
    "import_general": ReferencePolicy(("Import General.xlsx",), "Barcodes"),
    "import_md": ReferencePolicy(("Import MD.xlsx",), "Barcodes"),
    "general": ReferencePolicy(("Upload Mygs1.xlsx",), "Barcodes"),
    "md_general": ReferencePolicy(("MD General Sheet.xlsx",), "Barcodes"),
    "md": ReferencePolicy(("MD Gysnc Sheet (1).xlsx", "MD Gysnc Sheet .xlsx"), "GI_template", GPC_FILENAME, True, units_reference="Gysnc Sheet.xlsx", lookup_reference="Gysnc Sheet.xlsx", gpc_translation_reference="Upload Mygs1.xlsx"),
    "gsync": ReferencePolicy(("Gysnc Sheet.xlsx",), "GI_template", GPC_FILENAME, True, units_reference="Gysnc Sheet.xlsx", gpc_translation_reference="Upload Mygs1.xlsx"),
}
LOOKUP_SHEETS = {"units": "UnitOfMeasure DropDown Values", "gpc": "GPC DropDown Values",
                 "countries": "countries DeopDownValues", "gi_gpc_codes": "Schema"}
UNASSIGNED = {
    "Products-with-Barcode-Exporter-UnderCreation.xlsx": "Exporter draft/example; no configured workflow",
    "Products-with-Barcode-Pharma.xlsx": "Inspected Pharma example; select explicitly as an authoritative reference before use",
}
