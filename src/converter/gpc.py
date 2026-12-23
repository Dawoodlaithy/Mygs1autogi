from dataclasses import dataclass
import re

from openpyxl import load_workbook
from python_calamine import CalamineWorkbook, CalamineError
from rapidfuzz.fuzz import ratio

from .text import header_key, normalize, text


@dataclass(frozen=True)
class Suggestion:
    title: str
    code: str
    score: float


@dataclass(frozen=True)
class Match:
    code: str | None
    method: str
    reason: str = ""
    suggestions: tuple = ()


class GPCMatcher:
    def __init__(self, pairs, minimum=90, lead=5):
        if not 0 <= minimum <= 100 or not 0 <= lead <= 100:
            raise ValueError("GPC minimum score and lead must be between 0 and 100.")
        self.minimum, self.lead = minimum, lead
        self.entries = sorted({(text(code), text(title), normalize(title))
                               for code, title in pairs if text(code) and text(title)})
        if not self.entries:
            raise ValueError("GPC reference contains no BrickCode/BrickTitle pairs.")
        self.codes = {code for code, _, _ in self.entries}
        self.exact = {}
        for code, title, norm in self.entries:
            self.exact.setdefault(norm, set()).add(code)
        self.cache = {}

    @classmethod
    def load(cls, path, minimum=90, lead=5):
        # Schema repeats the same brick for each attribute. Keep only unique pairs.
        try:
            book = CalamineWorkbook.from_path(str(path))
            try:
                if "Schema" not in book.sheet_names:
                    raise ValueError("GPC reference has no Schema worksheet.")
                pairs = cls._brick_pairs(book.get_sheet_by_name("Schema").iter_rows())
            finally:
                book.close()
        except (CalamineError, MemoryError):
            book = load_workbook(path, read_only=True, data_only=True)
            try:
                if "Schema" not in book:
                    raise ValueError("GPC reference has no Schema worksheet.")
                pairs = cls._brick_pairs(book["Schema"].iter_rows(values_only=True))
            finally:
                book.close()
        return cls(pairs, minimum, lead)

    @staticmethod
    def _brick_pairs(rows):
        for n, row in enumerate(rows, 1):
            keys = [header_key(v) for v in row]
            if "brickcode" in keys and "bricktitle" in keys:
                code, title = keys.index("brickcode"), keys.index("bricktitle")
                return {(text(r[code]), text(r[title])) for r in rows if len(r) > max(code, title)}
            if n >= 30:
                break
        raise ValueError("Cannot locate BrickCode and BrickTitle headers.")

    @staticmethod
    def distinctions(value):
        numbers = tuple(re.findall(r"\d+(?:\.\d+)?", value))
        nonpowered = bool(re.search(r"non[\s-]*powered|unpowered", value))
        powered = bool(re.search(r"\bpowered\b", value)) and not nonpowered
        return numbers, "non-powered" if nonpowered else "powered" if powered else ""

    def match(self, value):
        norm = normalize(value)
        if norm not in self.cache:
            self.cache[norm] = self._match(norm)
        return self.cache[norm]

    def _match(self, norm):
        if not norm:
            return Match(None, "unresolved", "Missing GPC value")
        exact = self.exact.get(norm, set())
        if len(exact) == 1:
            return Match(next(iter(exact)), "exact")
        by_code = {}
        for code, title, candidate in self.entries:
            score = ratio(norm, candidate)
            if code not in by_code or score > by_code[code].score:
                by_code[code] = Suggestion(title, code, score)
        ranked = sorted(by_code.values(), key=lambda s: (-s.score, s.code))
        suggestions = tuple(ranked[:3])
        best = ranked[0]
        second = ranked[1].score if len(ranked) > 1 else 0
        if len(exact) > 1:
            reason = "Conflicting exact matches"
        elif best.score < self.minimum:
            reason = "Similarity below minimum score"
        elif best.score == second or best.score - second < self.lead:
            reason = "Ambiguous match: insufficient lead over next distinct BrickCode"
        elif self.distinctions(norm) != self.distinctions(normalize(best.title)):
            reason = "Meaningful number or powered/non-powered distinction differs"
        else:
            return Match(best.code, "fuzzy", suggestions=suggestions)
        return Match(None, "unresolved", reason, suggestions)
