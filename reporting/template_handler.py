"""
reporting/template_handler.py
──────────────────────────────
Lightweight Jinja2-style DOCX template handler using docxtpl.

If docxtpl is not available, falls back to the report_builder.

Public API
----------
populate_template(template_bytes, context) -> bytes | None
"""

from __future__ import annotations

import io
from typing import Any

try:
    from docxtpl import DocxTemplate
    _HAS_DOCXTPL = True
except ImportError:
    _HAS_DOCXTPL = False


def populate_template(
    template_bytes: bytes,
    context: dict[str, Any],
) -> bytes | None:
    """
    Populate a Jinja2-tagged DOCX template with the given context.

    Returns the populated DOCX as bytes, or None if docxtpl is unavailable.
    """
    if not _HAS_DOCXTPL:
        return None

    tpl = DocxTemplate(io.BytesIO(template_bytes))
    tpl.render(context)
    buf = io.BytesIO()
    tpl.save(buf)
    return buf.getvalue()


def is_available() -> bool:
    """Return True if docxtpl is installed."""
    return _HAS_DOCXTPL
