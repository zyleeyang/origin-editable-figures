"""Disabled: raw OGGU files are not serialized Origin OLE Contents."""
raise RuntimeError(
    'This packaging method caused Origin to crash when activated from PowerPoint. '
    'Use embed_native_origin.py: native Origin Copy Page -> PowerPoint PasteSpecial(10). '
    'Do not wrap an OGGU file as OLE Contents or remove this guard.'
)
