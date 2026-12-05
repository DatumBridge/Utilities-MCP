"""Registry docs are attached to tools/list from registry_docs/<tool>.md."""

from pathlib import Path

from app.capability_bind import bind_declared_capabilities

ROOT = Path(__file__).resolve().parents[1]
CODEC = (
    "encode_base64",
    "decode_base64",
    "json_stringify",
    "json_parse",
)


class _Tool:
    def __init__(self) -> None:
        self.name = "encode_base64"
        self.description = "Capabilities: utilities.encode_base64"
        self.parameters = {}


class _Manager:
    def __init__(self, tool: _Tool) -> None:
        self._tools = {"encode_base64": tool}


class _MCP:
    def __init__(self, tool: _Tool) -> None:
        self._tool_manager = _Manager(tool)


def test_bind_loads_registry_docs() -> None:
    tool = _Tool()
    bind_declared_capabilities(_MCP(tool))
    docs = tool.parameters["x-datumbridge-docs"]
    assert "Encode plaintext" in docs
    assert "aGVsbG8=" in docs
    assert tool.parameters["x-datumbridge-capabilities"] == ["utilities.encode_base64"]


def test_codec_guides_follow_vibe_contract() -> None:
    required = (
        "## Audience",
        "## Agent rules",
        "## When to call",
        "## Parameters",
        "## Success fields",
        "## Error codes",
        "## Cases",
        "| Name | Required | Type | Sample | Related tool | Meaning |",
        "| staff | none |",
        "Do not invent a token",
        "-32602",
    )
    for name in CODEC:
        text = (ROOT / "registry_docs" / f"{name}.md").read_text(encoding="utf-8")
        assert text.startswith(f"# {name}\n")
        lowered = text.lower()
        assert "untrusted" in lowered
        assert len(text) <= 24000
        for needle in required:
            assert needle in text, name
        cases = text.split("## Cases", 1)[1]
        assert "credentials_json" not in cases
        assert "```json" in cases
