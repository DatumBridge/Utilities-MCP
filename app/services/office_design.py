"""Workspace document-design tokens and layouts for Office create tools.

Utilities MCP stays stateless: callers pass a ``design`` object. When absent,
the Weaver fallback palette is used.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from app.core.exceptions import OfficeDocumentError

_HEX = re.compile(r"(?i)^#[0-9A-Fa-f]{6}$")
_ALLOWED_FONTS = {"Calibri", "Calibri Light", "Aptos", "Arial", "Times New Roman"}
_LAYOUTS = {
    "docx": {"full", "compact"},
    "xlsx": {"table"},
    "pptx": {"title", "section", "bullets"},
}
_DEFAULT_LAYOUT = {"docx": "full", "xlsx": "table", "pptx": "bullets"}

WEAVER_INK = "#0F172A"
WEAVER_ACCENT = "#0F766E"
WEAVER_SOFT = "#F8FAFC"
WEAVER_LINE = "#E2E8F0"
WEAVER_FONT = "Calibri"


@dataclass(frozen=True)
class OfficeDesign:
    ink: str
    accent: str
    accent_soft: str
    line: str
    font: str
    layout: str
    display_name: str = ""
    footer: str = ""
    emphasis: str = ""
    template_id: str = ""
    master_content_base64: str | None = None

    @property
    def ink_hex(self) -> str:
        return self.ink.lstrip("#")

    @property
    def accent_hex(self) -> str:
        return self.accent.lstrip("#")

    @property
    def soft_hex(self) -> str:
        return self.accent_soft.lstrip("#")

    @property
    def line_hex(self) -> str:
        return self.line.lstrip("#")


def weaver_design(kind: str) -> OfficeDesign:
    layout = _DEFAULT_LAYOUT.get(kind, "full")
    return OfficeDesign(
        ink=WEAVER_INK,
        accent=WEAVER_ACCENT,
        accent_soft=WEAVER_SOFT,
        line=WEAVER_LINE,
        font=WEAVER_FONT,
        layout=layout,
    )


def parse_design(raw, *, kind: str) -> OfficeDesign:
    """Parse an optional design object. Invalid values fall back to Weaver tokens."""
    base = weaver_design(kind)
    if raw is None:
        return base
    if hasattr(raw, "model_dump"):
        raw = raw.model_dump()
    if not isinstance(raw, dict):
        raise OfficeDocumentError("VALIDATION_ERROR", "design must be an object")
    tokens = raw.get("tokens") or {}
    if not isinstance(tokens, dict):
        tokens = {}

    def color(key: str, fallback: str) -> str:
        value = tokens.get(key) or raw.get(key) or fallback
        if not isinstance(value, str) or not _HEX.match(value.strip()):
            return fallback
        return value.strip().upper()

    font = tokens.get("font") or raw.get("font") or base.font
    if not isinstance(font, str) or font.strip() not in _ALLOWED_FONTS:
        font = base.font
    else:
        font = font.strip()

    layout = raw.get("layout") or base.layout
    if not isinstance(layout, str):
        layout = base.layout
    layout = layout.strip().lower()
    if layout not in _LAYOUTS.get(kind, set()):
        layout = base.layout

    def text(key: str) -> str:
        value = raw.get(key) or ""
        return value.strip() if isinstance(value, str) else ""

    master = raw.get("master_content_base64") or raw.get("masterContentBase64")
    if master is not None and not isinstance(master, str):
        raise OfficeDocumentError("VALIDATION_ERROR", "master_content_base64 must be a string")
    if isinstance(master, str):
        master = master.strip() or None

    return OfficeDesign(
        ink=color("ink", base.ink),
        accent=color("accent", base.accent),
        accent_soft=color("accent_soft", base.accent_soft),
        line=color("line", base.line),
        font=font,
        layout=layout,
        display_name=text("display_name") or text("displayName"),
        footer=text("footer"),
        emphasis=text("emphasis"),
        template_id=text("template_id") or text("templateId"),
        master_content_base64=master,
    )
