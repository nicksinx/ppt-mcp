# -*- coding: utf-8 -*-
"""Content tools: text boxes, bullet points, images, placeholders, find/replace."""
import contextlib
import os
import base64
import tempfile
from typing import Optional, List
from mcp.server.fastmcp import FastMCP
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, SHAPE_OOB, INVALID_PARAM, IO_ERROR, INTERNAL

_ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}


def _validate_slide(pres, index: int):
    n = len(pres.slides)
    if n == 0 or index < 0 or index >= n:
        return err(SLIDE_OOB, f"Slide index {index} out of range 0–{n - 1}.")
    return None


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def add_text_box(
        slide_index: int,
        text: str,
        left: float = 1.0,
        top: float = 1.0,
        width: float = 8.0,
        height: float = 1.5,
        font_size: int = 18,
        bold: bool = False,
        italic: bool = False,
        color_rgb: Optional[List[int]] = None,
        alignment: str = "left",
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a text box to a slide.

        Args:
            slide_index: 0-based slide index.
            text: Text content (UTF-8 supported).
            left/top/width/height: Position and size in inches.
            font_size: Font size in points.
            bold/italic: Style flags.
            color_rgb: [R, G, B] list, e.g. [255, 0, 0] for red.
            alignment: 'left', 'center', 'right', or 'justify'.
            presentation_id: Target presentation; uses current if omitted.
        """
        if alignment not in _ALIGN_MAP:
            return err(INVALID_PARAM, f"alignment must be one of {list(_ALIGN_MAP)}")
        if color_rgb is not None and (len(color_rgb) != 3 or not all(0 <= v <= 255 for v in color_rgb)):
            return err(INVALID_PARAM, "color_rgb must be [R, G, B] with values 0–255.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                txBox = slide.shapes.add_textbox(
                    Inches(left), Inches(top), Inches(width), Inches(height)
                )
                tf = txBox.text_frame
                tf.word_wrap = True
                para = tf.paragraphs[0]
                para.alignment = _ALIGN_MAP[alignment]
                run = para.add_run()
                run.text = text
                run.font.size = Pt(font_size)
                run.font.bold = bold
                run.font.italic = italic
                if color_rgb:
                    run.font.color.rgb = RGBColor(*color_rgb)
                shape_index = len(slide.shapes) - 1
            return ok({"slide_index": slide_index, "shape_index": shape_index})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_bullet_points(
        slide_index: int,
        title: Optional[str],
        bullets: List[str],
        left: float = 1.0,
        top: float = 2.0,
        width: float = 8.0,
        height: float = 4.0,
        font_size: int = 18,
        title_font_size: int = 28,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a title and bullet-point list to a slide.

        Args:
            slide_index: 0-based slide index.
            title: Optional heading above the bullets.
            bullets: List of bullet strings (UTF-8 supported).
            left/top/width/height: Bounding box in inches.
            font_size: Bullet text size in points.
            title_font_size: Title text size in points.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                top_offset = top
                if title:
                    title_box = slide.shapes.add_textbox(
                        Inches(left), Inches(top_offset), Inches(width), Inches(0.6)
                    )
                    tf = title_box.text_frame
                    run = tf.paragraphs[0].add_run()
                    run.text = title
                    run.font.size = Pt(title_font_size)
                    run.font.bold = True
                    top_offset += 0.7

                bullet_box = slide.shapes.add_textbox(
                    Inches(left), Inches(top_offset), Inches(width), Inches(height)
                )
                tf = bullet_box.text_frame
                tf.word_wrap = True
                for i, bullet in enumerate(bullets):
                    if i == 0:
                        para = tf.paragraphs[0]
                    else:
                        para = tf.add_paragraph()
                    para.text = f"\u2022 {bullet}"
                    para.font.size = Pt(font_size)

                shape_index = len(slide.shapes) - 1
            return ok({
                "slide_index": slide_index,
                "bullet_count": len(bullets),
                "shape_index": shape_index,
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def populate_placeholder(
        slide_index: int,
        placeholder_idx: int,
        text: str,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Write text into a slide's built-in placeholder (e.g. title=0, body=1).

        Args:
            slide_index: 0-based slide index.
            placeholder_idx: Placeholder index (0 = title, 1 = body in most layouts).
            text: Text to set (UTF-8 supported).
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                ph_map = {ph.placeholder_format.idx: ph for ph in slide.placeholders}
                if placeholder_idx not in ph_map:
                    available = sorted(ph_map.keys())
                    return err(INVALID_PARAM,
                               f"Placeholder {placeholder_idx} not found. Available: {available}")
                ph = ph_map[placeholder_idx]
                if not ph.has_text_frame:
                    return err(INVALID_PARAM,
                               f"Placeholder {placeholder_idx} does not support text.")
                ph.text_frame.text = text
            return ok({"slide_index": slide_index, "placeholder_idx": placeholder_idx})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_image(
        slide_index: int,
        image_path: Optional[str] = None,
        image_base64: Optional[str] = None,
        left: float = 1.0,
        top: float = 1.0,
        width: Optional[float] = None,
        height: Optional[float] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add an image to a slide from a file path or base64-encoded data.

        Args:
            slide_index: 0-based slide index.
            image_path: Path to image file (PNG, JPG, GIF, etc.).
            image_base64: Base64-encoded image data (alternative to image_path).
            left/top: Position in inches.
            width/height: Optional size in inches; omit to use natural image size.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not image_path and not image_base64:
            return err(INVALID_PARAM, "Provide either image_path or image_base64.")

        @contextlib.contextmanager
        def _image_source():
            if image_path:
                if not os.path.exists(image_path):
                    raise FileNotFoundError(f"Image not found: {image_path}")
                yield image_path
            else:
                data = base64.b64decode(image_base64)
                with tempfile.NamedTemporaryFile(suffix=".png", delete=True) as tmp:
                    tmp.write(data)
                    tmp.flush()
                    yield tmp.name

        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                with _image_source() as src:
                    kwargs = dict(left=Inches(left), top=Inches(top))
                    if width:
                        kwargs["width"] = Inches(width)
                    if height:
                        kwargs["height"] = Inches(height)
                    pic = slide.shapes.add_picture(src, **kwargs)
                shape_index = len(slide.shapes) - 1
            return ok({
                "slide_index": slide_index,
                "shape_index": shape_index,
                "width_inches": round(pic.width / 914400, 3),
                "height_inches": round(pic.height / 914400, 3),
            })
        except FileNotFoundError as e2:
            return err(IO_ERROR, str(e2))
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def extract_text(
        slide_index: Optional[int] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Extract all text from a single slide or the entire presentation.

        Args:
            slide_index: 0-based slide index. Omit to extract from all slides.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            if slide_index is not None:
                n = len(pres.slides)
                if slide_index < 0 or slide_index >= n:
                    return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")
                slides_to_scan = [(slide_index, pres.slides[slide_index])]
            else:
                slides_to_scan = list(enumerate(pres.slides))

            result = []
            for idx, slide in slides_to_scan:
                texts = [s.text_frame.text for s in slide.shapes if s.has_text_frame]
                result.append({"slide_index": idx, "texts": texts, "combined": "\n".join(texts)})

            return ok({"slides": result, "total_slides_scanned": len(result)})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def find_replace_text(
        find: str,
        replace: str,
        case_sensitive: bool = False,
        slide_index: Optional[int] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Find and replace text across the entire presentation or a single slide.

        Args:
            find: Text to search for.
            replace: Replacement text (UTF-8 supported).
            case_sensitive: Whether the match is case-sensitive.
            slide_index: Limit to one slide; omit to search all slides.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not find:
            return err(INVALID_PARAM, "'find' cannot be empty.")
        replacements = 0
        try:
            with store.mutate(presentation_id) as (pid, pres):
                if slide_index is not None:
                    n = len(pres.slides)
                    if slide_index < 0 or slide_index >= n:
                        return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")
                    slides_to_scan = [pres.slides[slide_index]]
                else:
                    slides_to_scan = list(pres.slides)

                for slide in slides_to_scan:
                    for shape in slide.shapes:
                        if not shape.has_text_frame:
                            continue
                        for para in shape.text_frame.paragraphs:
                            for run in para.runs:
                                src = run.text
                                if case_sensitive:
                                    if find in src:
                                        run.text = src.replace(find, replace)
                                        replacements += src.count(find)
                                else:
                                    lower = src.lower()
                                    lower_find = find.lower()
                                    if lower_find in lower:
                                        # Rebuild preserving case structure of original
                                        import re
                                        new_text = re.sub(re.escape(find), replace, src, flags=re.IGNORECASE)
                                        replacements += len(re.findall(re.escape(find), src, flags=re.IGNORECASE))
                                        run.text = new_text
            return ok({"find": find, "replace": replace, "replacements_made": replacements})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))
