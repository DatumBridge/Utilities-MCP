"""
Utilities MCP Server (ADR-0097)

Side-effect-free catalog tools for Design / Work Item reshape:
encode_base64, decode_base64, json_stringify, json_parse.

Usage:
    python -m app.mcp_server
    uvicorn app.mcp_server:http_app --host 0.0.0.0 --port 8000
"""

from __future__ import annotations

import logging

from fastmcp import FastMCP
from starlette.applications import Starlette
from starlette.responses import JSONResponse
from starlette.routing import Mount, Route

from app.tools import register_all
from app.capability_bind import bind_declared_capabilities

logger = logging.getLogger(__name__)

mcp = FastMCP(
    name="utilities",
    instructions="""
    Weaver Utilities MCP provides mechanical reshape tools (no cloud I/O, no disk writes):
    - encode_base64: UTF-8 string or JSON → standard Base64 (for Drive/Office upload_file.content_base64)
    - decode_base64: Base64 → text or JSON
    - json_stringify / json_parse: deterministic JSON text ↔ value
    - create_docx / update_docx, create_xlsx / update_xlsx, create_pptx / update_pptx:
      build or edit Office Open XML in memory and return content_base64.
    - merge_office_template: replace {{key}} in a .docx or .xlsx master and, for Excel, append rows under the header.
      Spreadsheet strings are text, not formulas.
      Store with Google Drive upload_file, or Office 365 create_file (confirm=true, 4 MiB).

    Prefer these over LLM-invented Base64 or Office bytes. Typical chains:
    articlesText → encode_base64 → Drive upload_file.content_base64 or Office 365 create_file.content_base64
    create_docx → Drive upload_file.content_base64 or Office 365 create_file.content_base64
    """,
)

register_all(mcp)


bind_declared_capabilities(mcp)

_base_app = mcp.http_app()


async def health(request):
    return JSONResponse({"status": "ok", "service": "utilities-mcp"})


http_app = Starlette(
    routes=[
        Route("/health", health),
        Mount("/", _base_app),
    ],
    lifespan=getattr(_base_app, "lifespan", None),
)


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO)
    logger.info("Starting Utilities MCP Server (stdio mode)")
    mcp.run()
