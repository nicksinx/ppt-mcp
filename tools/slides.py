# -*- coding: utf-8 -*-
"""Slide management: add, delete, duplicate, reorder, copy across presentations."""
import copy
from typing import Optional
from mcp.server.fastmcp import FastMCP
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INVALID_PARAM, INTERNAL


def _slide_count(pres) -> int:
    return len(pres.slides)


def _validate_index(pres, index: int) -> Optional[str]:
    n = _slide_count(pres)
    if n == 0:
        return "Presentation has no slides."
    if index < 0 or index >= n:
        return f"Slide index {index} out of range 0–{n - 1}."
    return None


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def add_slide(
        layout_index: int = 1,
        title: Optional[str] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a new slide using the specified layout.

        Args:
            layout_index: Index into the slide master's layout list (0-based). Use
                          get_presentation_info to see available layouts. Default 1 is
                          typically the title+content layout.
            title: Optional title text to populate the title placeholder.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                layouts = pres.slide_layouts
                if layout_index < 0 or layout_index >= len(layouts):
                    return err(INVALID_PARAM,
                               f"layout_index {layout_index} out of range 0–{len(layouts) - 1}.")
                layout = layouts[layout_index]
                slide = pres.slides.add_slide(layout)
                if title:
                    for ph in slide.placeholders:
                        if ph.placeholder_format.idx == 0:
                            ph.text = title
                            break
                new_index = _slide_count(pres) - 1
            return ok({"slide_index": new_index, "layout_index": layout_index})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def delete_slide(
        slide_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Delete a slide by index.

        Args:
            slide_index: 0-based index of the slide to delete.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                msg = _validate_index(pres, slide_index)
                if msg:
                    return err(SLIDE_OOB, msg)
                xml_slides = pres.slides._sldIdLst
                xml_slides.remove(xml_slides[slide_index])
            return ok({"deleted_index": slide_index, "remaining_slides": _slide_count(pres)})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def duplicate_slide(
        slide_index: int,
        insert_at: Optional[int] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Duplicate a slide, inserting the copy immediately after the original (or at a
        specific position).

        Args:
            slide_index: 0-based index of the slide to copy.
            insert_at: Position for the new slide (0-based). Defaults to slide_index + 1.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                msg = _validate_index(pres, slide_index)
                if msg:
                    return err(SLIDE_OOB, msg)

                template_slide = pres.slides[slide_index]
                layout = template_slide.slide_layout
                new_slide = pres.slides.add_slide(layout)

                # Deep-copy the XML from the template onto the new slide
                new_slide.shapes._spTree[:] = []
                for elem in template_slide.shapes._spTree:
                    new_slide.shapes._spTree.append(copy.deepcopy(elem))

                # Move to desired position
                n = _slide_count(pres)
                target = insert_at if insert_at is not None else slide_index + 1
                target = max(0, min(target, n - 1))
                current_pos = n - 1  # new slide appended at end
                xml_slides = pres.slides._sldIdLst
                elem = xml_slides[current_pos]
                xml_slides.remove(elem)
                xml_slides.insert(target, elem)

            return ok({"source_index": slide_index, "new_index": target})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def reorder_slides(
        order: list,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Reorder all slides by providing the desired index sequence.

        Args:
            order: List of current 0-based slide indices in the desired new order.
                   Example: [2, 0, 1] moves slide 2 to position 0.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                n = _slide_count(pres)
                if sorted(order) != list(range(n)):
                    return err(INVALID_PARAM,
                               f"order must be a permutation of 0–{n - 1}. Got: {order}")
                xml_slides = pres.slides._sldIdLst
                elems = [xml_slides[i] for i in order]
                for elem in list(xml_slides):
                    xml_slides.remove(elem)
                for elem in elems:
                    xml_slides.append(elem)
            return ok({"new_order": order})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def move_slide(
        from_index: int,
        to_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Move a single slide from one position to another.

        Args:
            from_index: Current 0-based index of the slide.
            to_index: Desired 0-based index after the move.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                n = _slide_count(pres)
                for idx, label in [(from_index, "from_index"), (to_index, "to_index")]:
                    if idx < 0 or idx >= n:
                        return err(SLIDE_OOB, f"{label} {idx} out of range 0–{n - 1}.")
                xml_slides = pres.slides._sldIdLst
                elem = xml_slides[from_index]
                xml_slides.remove(elem)
                xml_slides.insert(to_index, elem)
            return ok({"moved_from": from_index, "moved_to": to_index})
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))

    @app.tool()
    def get_slide_info(
        slide_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Return detailed information about a single slide including all shapes.

        Args:
            slide_index: 0-based slide index.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            msg = _validate_index(pres, slide_index)
            if msg:
                return err(SLIDE_OOB, msg)
            slide = pres.slides[slide_index]
            shapes = []
            for i, shape in enumerate(slide.shapes):
                info = {
                    "index": i,
                    "name": shape.name,
                    "shape_type": str(shape.shape_type),
                    "left": round(shape.left / 914400, 3),
                    "top": round(shape.top / 914400, 3),
                    "width": round(shape.width / 914400, 3),
                    "height": round(shape.height / 914400, 3),
                    "has_text": shape.has_text_frame,
                }
                if shape.has_text_frame:
                    info["text"] = shape.text_frame.text
                if shape.has_table:
                    info["table_rows"] = len(shape.table.rows)
                    info["table_cols"] = len(shape.table.columns)
                shapes.append(info)
            has_notes = False
            notes_text = ""
            if slide.has_notes_slide:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
                has_notes = bool(notes_text)
            return ok({
                "slide_index": slide_index,
                "shape_count": len(shapes),
                "shapes": shapes,
                "has_notes": has_notes,
                "notes_text": notes_text,
            })
        except KeyError as e:
            return err(NOT_FOUND, str(e))
        except Exception as e:
            return err(INTERNAL, str(e))
