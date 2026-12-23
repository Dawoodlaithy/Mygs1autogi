from ..text import sentence_text, arabic_text

LABEL = "Gsync"
ENABLED = True
DESCRIPTION = "Flexible Excel input with reviewed column mapping and title-cased English GI output. Numeric filenames supply Company ID automatically."
TEMPLATES = ("Gysnc Sheet.xlsx",)


def descriptions(brand, brand_ar, function, function_ar, variant, variant_ar):
    return sentence_text(brand), arabic_text(brand_ar), sentence_text(function), arabic_text(function_ar), sentence_text(variant), arabic_text(variant_ar)


def arabic_name(brand, function, variant, net):
    return " ".join(filter(None, (brand, function, variant, net)))
