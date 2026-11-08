"""Explicit, stateless conversion mode selection."""
from . import general, gsync, md, pharma, import_mode

HANDLERS = {"general": general, "md": md, "gsync": gsync, "import": import_mode, "pharma": pharma}


def get_handler(mode):
    if mode not in HANDLERS:
        raise ValueError(f"Unknown conversion mode: {mode}")
    handler = HANDLERS[mode]
    if not handler.ENABLED:
        raise ValueError(handler.DESCRIPTION)
    return handler
