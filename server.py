#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PowerPoint MCP Server — improved fork of GongRzhe/Office-PowerPoint-MCP-Server.

Key improvements over the original:
  - Thread-safe state management (RLock + per-mutation context manager)
  - Auto-save to temp file on every write (survives crashes)
  - Standardised tool responses: always {ok, ...} or {ok, error_code, error}
  - Full UTF-8 support throughout
  - Missing tools added: delete_slide, duplicate_slide, reorder_slides, move_slide,
    set_speaker_notes/get/append, find_replace_text, set_slide_size,
    export_to_pdf, export_slide_thumbnail
  - Temp file cleanup via context managers (no orphaned files)
  - HTTP + stdio transports supported
"""
import argparse
import sys
import os

# Ensure the project root is on the path so relative imports resolve
sys.path.insert(0, os.path.dirname(__file__))

from mcp.server.fastmcp import FastMCP
from mcp.server.fastmcp.server import TransportSecuritySettings
from utils import PresentationStore
import tools.presentation as presentation_module
import tools.slides as slides_module
import tools.content as content_module
import tools.notes as notes_module
import tools.shapes as shapes_module
import tools.export as export_module
import tools.infographics as infographics_module
import tools.icons as icons_module
import tools.media as media_module
import tools.theme as theme_module


def build_server() -> FastMCP:
    app = FastMCP(
        name="ppt-mcp",
        instructions=(
            "PowerPoint MCP Server. All tool responses include an 'ok' boolean. "
            "When ok=false, check 'error_code' and 'error' for details. "
            "presentation_id is optional on most tools — it defaults to the currently "
            "active presentation. Use list_presentations to see open presentations."
        ),
    )
    store = PresentationStore()

    presentation_module.register(app, store)
    slides_module.register(app, store)
    content_module.register(app, store)
    notes_module.register(app, store)
    shapes_module.register(app, store)
    export_module.register(app, store)
    infographics_module.register(app, store)
    icons_module.register(app, store)
    media_module.register(app, store)
    theme_module.register(app, store)

    return app


def main():
    parser = argparse.ArgumentParser(description="PowerPoint MCP Server")
    parser.add_argument("--transport", choices=["stdio", "http"], default="stdio")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--host", type=str, default="0.0.0.0")
    args = parser.parse_args()

    app = build_server()

    if args.transport == "http":
        import logging
        logging.basicConfig(level=logging.DEBUG, stream=sys.stderr,
                            format="%(asctime)s [%(levelname)s] %(message)s")
        app.settings.port = args.port
        app.settings.host = args.host
        app.settings.transport_security = TransportSecuritySettings(
            enable_dns_rebinding_protection=False,
        )
        print(f"Starting HTTP server on {args.host}:{args.port}", flush=True)
        app.run(transport="streamable-http")
    else:
        app.run(transport="stdio")


if __name__ == "__main__":
    main()
