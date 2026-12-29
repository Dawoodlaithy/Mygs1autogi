from .text import header_key, normalize, text
from dataclasses import dataclass
import re
from rapidfuzz.fuzz import ratio
from .mapping import normalized


ALIASES = {"mg": "milligram", "g": "gram", "kg": "kilogram", "ml": "millilitre", "l": "litre",
           "meter": "metre", "liter": "litre", "milliliter": "millilitre", "kiloliter": "kilolitre",
           "box": "base box", "pcs": "piece", "pieces": "piece", "inch": "inches",
           "غرام": "gram", "جرام": "gram"}


@dataclass(frozen=True)
class UnitMatch:
    english: str | None
    arabic: str | None
    method: str
    suggestion: str = ""
    score: float = 0
    runner_up: float = 0
    reason: str = ""


def scale(value):
    value = normalized(value)
    prefixes = ("milli", "micro", "nano", "pico", "femto", "centi", "deci", "deca", "hecto", "kilo", "mega")
    prefix = next((p for p in prefixes if value.startswith(p)), "base")
    dimension = "mass" if "gram" in value else "volume" if "litr" in value or "liter" in value else "count"
    # Pack/Piece and compound dimensions require exact/approved aliases.
    if value in {"piece", "pack", "package"} or " " in value or "/" in value:
        return value
    return prefix, dimension


class UnitLookup(dict):
    def __init__(self, entries, minimum=95, lead=5):
        if not 0 <= minimum <= 100 or not 0 <= lead <= 100:
            raise ValueError("Unit score and margin must be between 0 and 100.")
        super().__init__((normalize(en), ar) for en, ar in entries)
        self.entries = {normalized(en): (en, ar) for en, ar in entries}
        self.minimum, self.lead = minimum, lead

    def match(self, value):
        norm = normalized(value)
        if not norm:
            return UnitMatch(None, None, "blank")
        arabic = [(en, ar) for en, ar in self.entries.values() if normalized(ar) == norm]
        if len(arabic) == 1:
            en, ar = arabic[0]
            return UnitMatch(en, ar, "exact", en, 100)
        if len(arabic) > 1:
            return UnitMatch(None, None, "unresolved", arabic[0][0], 100, 100, "Ambiguous exact Arabic unit label")
        key = norm if norm in self.entries else ALIASES.get(norm)
        if key in self.entries:
            en, ar = self.entries[key]
            if ar:
                return UnitMatch(en, ar, "exact" if key == norm else "alias", en, 100)
        ranked = sorted(((ratio(norm, key), en, ar) for key, (en, ar) in self.entries.items()), reverse=True)
        best, en, ar = ranked[0] if ranked else (0, "", "")
        second = ranked[1][0] if len(ranked)>1 else 0
        reason = "Similarity below minimum score"
        if norm in ALIASES and key not in self.entries:
            reason = "Approved alias target is absent from the configured unit table"
        elif len(norm) < 5:
            reason = "Short unit symbols require an exact match or approved alias"
        elif scale(norm) != scale(en) or re.findall(r"\d+", norm) != re.findall(r"\d+", normalized(en)):
            reason = "Unit dimension, scale, count type or compound meaning differs"
        elif best >= self.minimum and best > second and best-second >= self.lead and ar:
            return UnitMatch(en, ar, "fuzzy", en, best, second)
        elif best >= self.minimum:
            reason = "Ambiguous unit match or missing authoritative Arabic wording"
        return UnitMatch(None, None, "unresolved", en, best, second, reason)


def load_units(book, minimum=95, lead=5):
    """Find reference headers even when Excel truncates the lookup sheet name."""
    result = {normalize("gram"): "جرام"}
    english_labels = {normalize("gram"): "gram"}
    for sheet in book:
        found = None
        for row in sheet.iter_rows(max_row=min(sheet.max_row, 30), values_only=True):
            keys = [header_key(v) for v in row]
            if "unitofmeasureenglish" in keys and "unitofmeasurearabic" in keys:
                found = (keys.index("unitofmeasureenglish"), keys.index("unitofmeasurearabic"))
                header_row = row
                break
        if found is None:
            continue
        # Iterate once from the located header onwards; retain exact Arabic wording.
        past_header = False
        for row in sheet.iter_rows(values_only=True):
            if not past_header:
                past_header = row == header_row
                continue
            english, arabic = row[found[0]], row[found[1]]
            if not text(english) or not text(arabic):
                continue
            key = normalize(english)
            value = "جرام" if key == normalize("gram") else text(arabic)
            if key in result and result[key] != value:
                raise ValueError(f"Conflicting Arabic unit translations for {english!r}.")
            result[key] = value
            english_labels[key] = text(english)
    return UnitLookup([(english_labels[key], arabic) for key, arabic in result.items()], minimum, lead)
