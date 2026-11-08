from ..text import proper, trim

LABEL = "Gsync"
ENABLED = True
DESCRIPTION = "Flexible Excel input with reviewed column mapping and title-cased English GI output. Numeric filenames supply Company ID automatically."
TEMPLATES = ("Gysnc Sheet.xlsx",)


def descriptions(brand, brand_ar, function, function_ar, variant, variant_ar):
    return proper(brand), trim(brand_ar), proper(function), trim(function_ar), proper(variant), trim(variant_ar)


def arabic_name(brand, function, variant, net):
    return " ".join(filter(None, (brand, function, variant, net)))
