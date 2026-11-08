from ..text import trim

LABEL = "MD"
ENABLED = True
DESCRIPTION = "MD preserves description capitalization; Arabic name requires an Arabic functional name."
TEMPLATES = ("MD Gysnc Sheet (1).xlsx", "MD Gysnc Sheet .xlsx")


def descriptions(brand, brand_ar, function, function_ar, variant, variant_ar):
    return tuple(trim(value) for value in (brand, brand_ar, function, function_ar, variant, variant_ar))


def arabic_name(brand, function, variant, net):
    return " ".join(filter(None, (brand, function, variant, net))) if function else ""
