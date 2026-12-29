from converter.dropdowns import Dropdown, Entry
from converter.units import UnitLookup


def test_arabic_gram_alias():
    units = Dropdown([Entry("Gram", "غرام", "GRM"), Entry("Decigram", "ديسيغرام", "DG")],
                     "unit", minimum=100)
    match = units.match("جرام")
    assert (match.status, match.english, match.code, match.score) == ("accepted", "Gram", "GRM", 100)
    assert UnitLookup([("Gram", "غرام")], minimum=100).match("جرام").english == "Gram"
