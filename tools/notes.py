# -*- coding: utf-8 -*-
"""Speaker notes tools — missing entirely from the original server."""
from typing import Optional
from mcp.server.fastmcp import FastMCP
from pptx.util import Pt
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INTERNAL


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def set_speaker_notes(
        slide_index: int,
        text: str,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Set (overwrite) speaker notes on a slide.

        Args:
            slide_index: 0-based slide index.
            text: Notes content (UTF-8 supported, may include newlines).
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                n = len(pres.slides)
                if slide_index < 0 or slide_index >= n:
                    return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")
                notes_slide = pres.slides[slide_index].notes_slide
                tf = notes_slide.notes_text_frame
                tf.text = text
            return ok({"slide_index": slide_index, "character_count": len(text)})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def get_speaker_notes(
        slide_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Retrieve speaker notes from a slide.

        Args:
            slide_index: 0-based slide index.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            n = len(pres.slides)
            if slide_index < 0 or slide_index >= n:
                return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")
            slide = pres.slides[slide_index]
            text = ""
            if slide.has_notes_slide:
                text = slide.notes_slide.notes_text_frame.text.strip()
            return ok({"slide_index": slide_index, "notes": text, "has_notes": bool(text)})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def get_all_speaker_notes(presentation_id: Optional[str] = None) -> dict:
        """Return speaker notes for every slide in the presentation.

        Useful for agents that need to audit or rewrite all narration at once.

        Args:
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            results = []
            for i, slide in enumerate(pres.slides):
                text = ""
                if slide.has_notes_slide:
                    text = slide.notes_slide.notes_text_frame.text.strip()
                results.append({"slide_index": i, "notes": text, "has_notes": bool(text)})
            return ok({"slides": results, "total": len(results)})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def append_speaker_notes(
        slide_index: int,
        text: str,
        separator: str = "\n",
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Append text to existing speaker notes without overwriting them.

        Args:
            slide_index: 0-based slide index.
            text: Text to append.
            separator: Separator between existing notes and new text (default newline).
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                n = len(pres.slides)
                if slide_index < 0 or slide_index >= n:
                    return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")
                notes_slide = pres.slides[slide_index].notes_slide
                tf = notes_slide.notes_text_frame
                existing = tf.text.strip()
                tf.text = (existing + separator + text) if existing else text
            return ok({"slide_index": slide_index})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))
