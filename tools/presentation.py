# -*- coding: utf-8 -*-
"""Presentation lifecycle tools: create, open, save, info, properties, close."""
from typing import Optional
from mcp.server.fastmcp import FastMCP
from pptx.util import Emu
from utils import PresentationStore, ok, err, NOT_FOUND, INVALID_PARAM, IO_ERROR, INTERNAL


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def create_presentation(
        title: Optional[str] = None,
        width_inches: float = 13.333,
        height_inches: float = 7.5,
    ) -> dict:
        """Create a new blank presentation.

        Args:
            title: Optional title stored in core properties.
            width_inches: Slide width (default 13.333 = widescreen 16:9).
            height_inches: Slide height (default 7.5 = widescreen 16:9).

        Returns presentation_id used in subsequent calls.
        """
        try:
            pres_id = store.create()
            _, pres = store.get(pres_id)
            pres.slide_width = Emu(int(width_inches * 914400))
            pres.slide_height = Emu(int(height_inches * 914400))
            if title:
                pres.core_properties.title = title
            store.save  # autosave already happened in store.create
            return ok({"presentation_id": pres_id, "width_inches": width_inches, "height_inches": height_inches})
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def open_presentation(path: str) -> dict:
        """Open an existing .pptx file.

        Args:
            path: Absolute or relative path to the .pptx file.
        """
        import os
        if not os.path.exists(path):
            return err(IO_ERROR, f"File not found: {path}")
        try:
            pres_id = store.open(path)
            _, pres = store.get(pres_id)
            return ok({
                "presentation_id": pres_id,
                "path": path,
                "slide_count": len(pres.slides),
                "width_inches": round(pres.slide_width.inches, 3),
                "height_inches": round(pres.slide_height.inches, 3),
            })
        except Exception as e:
            return err(IO_ERROR, f"Failed to open file: {e}")

    @app.tool()
    def save_presentation(
        path: str,
        presentation_id: Optional[str] = None,
        include_base64: bool = False,
    ) -> dict:
        """Save the current (or specified) presentation to disk.

        Args:
            path: Destination file path (must end in .pptx).
            presentation_id: Target presentation; uses current if omitted.
            include_base64: If true, also return the file contents as a base64 string.
        """
        import base64
        if not path.endswith(".pptx"):
            return err(INVALID_PARAM, "Path must end in .pptx")
        try:
            saved = store.save(presentation_id, path)
            result = {"saved_to": saved}
            if include_base64:
                with open(saved, "rb") as f:
                    result["base64"] = base64.b64encode(f.read()).decode("utf-8")
            return ok(result)
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(IO_ERROR, str(e))

    @app.tool()
    def get_presentation_info(presentation_id: Optional[str] = None) -> dict:
        """Return metadata and layout info for a presentation.

        Args:
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            cp = pres.core_properties
            slides_info = []
            for i, slide in enumerate(pres.slides):
                title_shape = next(
                    (s for s in slide.shapes if s.has_text_frame and s.name.lower().startswith("title")),
                    None
                )
                title_text = title_shape.text_frame.text.strip() if title_shape else ""
                slides_info.append({
                    "index": i,
                    "shape_count": len(slide.shapes),
                    "title": title_text,
                    "has_notes": bool(slide.notes_slide.notes_text_frame.text.strip())
                    if slide.has_notes_slide else False,
                })
            return ok({
                "presentation_id": pid,
                "slide_count": len(pres.slides),
                "width_inches": round(pres.slide_width.inches, 3),
                "height_inches": round(pres.slide_height.inches, 3),
                "title": cp.title or "",
                "author": cp.author or "",
                "subject": cp.subject or "",
                "keywords": cp.keywords or "",
                "slides": slides_info,
                "open_presentations": store.list_ids(),
            })
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def set_presentation_properties(
        title: Optional[str] = None,
        author: Optional[str] = None,
        subject: Optional[str] = None,
        keywords: Optional[str] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Set core document properties (title, author, subject, keywords).

        Args:
            title: Presentation title.
            author: Author name.
            subject: Subject / category.
            keywords: Comma-separated keywords.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                cp = pres.core_properties
                if title is not None:
                    cp.title = title
                if author is not None:
                    cp.author = author
                if subject is not None:
                    cp.subject = subject
                if keywords is not None:
                    cp.keywords = keywords
            return ok({"updated": {"title": title, "author": author, "subject": subject, "keywords": keywords}})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def set_slide_size(
        width_inches: float,
        height_inches: float,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Change slide dimensions (e.g. 13.333×7.5 for 16:9, 10×7.5 for 4:3).

        Args:
            width_inches: New slide width in inches.
            height_inches: New slide height in inches.
            presentation_id: Target presentation; uses current if omitted.
        """
        if width_inches <= 0 or height_inches <= 0:
            return err(INVALID_PARAM, "Dimensions must be positive.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                pres.slide_width = Emu(int(width_inches * 914400))
                pres.slide_height = Emu(int(height_inches * 914400))
            return ok({"width_inches": width_inches, "height_inches": height_inches})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def close_presentation(presentation_id: Optional[str] = None) -> dict:
        """Remove a presentation from memory (temp autosave file is deleted).

        Args:
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, _ = store.get(presentation_id)
            store.close(pid)
            return ok({"closed": pid, "remaining": store.list_ids()})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def list_presentations() -> dict:
        """List all currently open presentations and which one is active."""
        return ok({
            "current_id": store.current_id(),
            "open": store.list_ids(),
        })

    @app.tool()
    def switch_presentation(presentation_id: str) -> dict:
        """Make a different open presentation the current active one.

        Args:
            presentation_id: ID returned by create_presentation or open_presentation.
        """
        try:
            store.set_current(presentation_id)
            return ok({"current_id": presentation_id})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
