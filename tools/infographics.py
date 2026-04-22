# -*- coding: utf-8 -*-
"""High-level infographic elements composed entirely from python-pptx primitives.

Each tool returns ok()/err() like the rest of the server.  All visual elements
are built from shapes, connectors, and text-boxes — no matplotlib or external
render dependency required.
"""
import math
from typing import Optional, List, Dict, Any
from mcp.server.fastmcp import FastMCP
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR_TYPE
from pptx.oxml.ns import qn
from lxml import etree
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INVALID_PARAM, INTERNAL

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


# ── Low-level helpers ─────────────────────────────────────────────────────────

def _rgb(c: List[int]) -> RGBColor:
    return RGBColor(c[0], c[1], c[2])


def _validate_slide(pres, index: int):
    n = len(pres.slides)
    if n == 0 or index < 0 or index >= n:
        return err(SLIDE_OOB, f"Slide index {index} out of range 0–{n - 1}.")
    return None


def _solid_shape(slide, shape_type, left_in, top_in, w_in, h_in,
                 fill_rgb: List[int], no_line: bool = True):
    """Create a shape with solid fill and optionally no border."""
    shp = slide.shapes.add_shape(
        shape_type,
        Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in)
    )
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(fill_rgb)
    if no_line:
        shp.line.fill.background()
    return shp


def _label_box(slide, text: str, left: float, top: float,
               width: float, height: float,
               font_size: int = 12, bold: bool = False,
               color: Optional[List[int]] = None,
               align: str = "center") -> object:
    """Add a styled text-box with a single run."""
    _align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                  "right": PP_ALIGN.RIGHT}
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = _align_map.get(align, PP_ALIGN.CENTER)
    run = para.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = _rgb(color)
    return tb


def _set_block_arc_xml(shape, start_deg: float, end_deg: float,
                       inner_frac: float = 0.70) -> None:
    """Directly set BLOCK_ARC geometry via lxml to avoid the unreliable
    adjustments API.  Angles increase clockwise; 0° = 3 o'clock."""
    geom = shape._element.find(f".//{{{_A_NS}}}prstGeom")
    if geom is None:
        return
    avLst = geom.find(f"{{{_A_NS}}}avLst")
    if avLst is not None:
        geom.remove(avLst)
    avLst = etree.SubElement(geom, f"{{{_A_NS}}}avLst")
    # inner_frac 0–1 maps to 0–100000 (50000 = halfway from rim to centre)
    inner_val = int(inner_frac * 100000 / 2)
    # angles: 60000 units per degree; 21600000 = full circle
    start_val = int(start_deg * 60000) % 21600000
    end_val   = int(end_deg   * 60000) % 21600000
    for name, val in [("adj1", inner_val), ("adj2", start_val), ("adj3", end_val)]:
        gd = etree.SubElement(avLst, f"{{{_A_NS}}}gd")
        gd.set("name", name)
        gd.set("fmla", f"val {val}")


# ── Private builders (called by both individual tools and create_infographic_slide) ──

def _build_progress_bar(slide, value: float, left: float, top: float,
                         width: float, height: float, style: str,
                         fill_color: List[int], track_color: List[int],
                         show_label: bool, label_font_size: int,
                         background_color: Optional[List[int]]) -> int:
    """Returns number of shapes added."""
    count = 0
    if style == "horizontal":
        _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                     left, top, width, height, track_color)
        count += 1
        if value > 0:
            _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                         left, top, width * value, height, fill_color)
            count += 1
        if show_label:
            pct = f"{int(round(value * 100))}%"
            _label_box(slide, pct,
                       left + width + 0.1, top - 0.05, 0.6, height + 0.1,
                       font_size=label_font_size, bold=True, color=fill_color)
            count += 1

    else:  # circular
        d = width  # treat width as diameter
        # Track (full oval)
        _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.OVAL,
                     left, top, d, d, track_color)
        count += 1
        # Progress arc (BLOCK_ARC)
        capped = min(value, 0.9999)
        start_deg = 270.0  # top of circle
        end_deg = (start_deg + capped * 360.0) % 360.0
        arc = _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.BLOCK_ARC,
                           left, top, d, d, fill_color)
        _set_block_arc_xml(arc, start_deg, end_deg, inner_frac=0.70)
        count += 1
        # Center mask
        pad = d * 0.15
        _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.OVAL,
                     left + pad, top + pad, d - 2 * pad, d - 2 * pad,
                     background_color or [255, 255, 255])
        count += 1
        # Label
        if show_label:
            pct = f"{int(round(value * 100))}%"
            _label_box(slide, pct, left, top + d * 0.38, d, d * 0.24,
                       font_size=label_font_size, bold=True, color=fill_color,
                       align="center")
            count += 1
    return count


def _build_stat_card(slide, value: str, label: str,
                     left: float, top: float, width: float, height: float,
                     icon_glyph: Optional[str],
                     value_color: List[int], label_color: List[int],
                     card_fill: List[int], value_font_size: int,
                     label_font_size: int, icon_font_size: int,
                     corner_style: str) -> int:
    count = 0
    shape_type = (MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE
                  if corner_style == "rounded" else MSO_AUTO_SHAPE_TYPE.RECTANGLE)
    bg = _solid_shape(slide, shape_type, left, top, width, height, card_fill)
    if corner_style == "rounded":
        try:
            bg.adjustments[0] = 0.05
        except Exception:
            pass
    count += 1

    top_offset = top + 0.12
    if icon_glyph:
        _label_box(slide, icon_glyph,
                   left + 0.05, top_offset, width - 0.1, 0.5,
                   font_size=icon_font_size, color=value_color, align="center")
        count += 1
        top_offset += 0.52

    actual_vfs = min(value_font_size, 28) if icon_glyph else value_font_size
    _label_box(slide, value,
               left + 0.05, top_offset, width - 0.1, 0.65,
               font_size=actual_vfs, bold=True, color=value_color, align="center")
    count += 1

    _label_box(slide, label,
               left + 0.05, top + height - 0.42, width - 0.1, 0.35,
               font_size=label_font_size, color=label_color, align="center")
    count += 1
    return count


def _build_timeline(slide, events: List[Dict],
                    left: float, top: float, width: float, height: float,
                    orientation: str, line_color: List[int], dot_color: List[int],
                    dot_size: float, label_font_size: int,
                    desc_font_size: int) -> int:
    count = 0
    n = len(events)
    # Axis connector
    if orientation == "horizontal":
        mid_y = top + height / 2
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR_TYPE.STRAIGHT,
            Inches(left), Inches(mid_y),
            Inches(left + width), Inches(mid_y)
        )
        conn.line.color.rgb = _rgb(line_color)
        conn.line.width = Pt(1.5)
        count += 1
        for i, event in enumerate(events):
            x = left + (i / max(n - 1, 1)) * width if n > 1 else left + width / 2
            # Dot
            _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.OVAL,
                         x - dot_size / 2, mid_y - dot_size / 2,
                         dot_size, dot_size,
                         event.get("color") or dot_color)
            count += 1
            # Label (alternates above/below to reduce overlap)
            alt = (i % 2 == 0)
            if alt:
                _label_box(slide, event.get("label", ""),
                           x - 0.75, mid_y - 0.58, 1.5, 0.36,
                           font_size=label_font_size, bold=True, align="center")
            else:
                _label_box(slide, event.get("label", ""),
                           x - 0.75, mid_y + dot_size + 0.12, 1.5, 0.36,
                           font_size=label_font_size, bold=True, align="center")
            count += 1
            if event.get("description"):
                if alt:
                    _label_box(slide, event["description"],
                               x - 0.85, mid_y + dot_size + 0.12, 1.7, 0.42,
                               font_size=desc_font_size, align="center",
                               color=[100, 100, 100])
                else:
                    _label_box(slide, event["description"],
                               x - 0.85, mid_y - 0.58 - 0.44, 1.7, 0.42,
                               font_size=desc_font_size, align="center",
                               color=[100, 100, 100])
                count += 1
    else:  # vertical
        mid_x = left + width / 3
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR_TYPE.STRAIGHT,
            Inches(mid_x), Inches(top),
            Inches(mid_x), Inches(top + height)
        )
        conn.line.color.rgb = _rgb(line_color)
        conn.line.width = Pt(1.5)
        count += 1
        for i, event in enumerate(events):
            y = top + (i / max(n - 1, 1)) * height if n > 1 else top + height / 2
            _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.OVAL,
                         mid_x - dot_size / 2, y - dot_size / 2,
                         dot_size, dot_size,
                         event.get("color") or dot_color)
            count += 1
            # Label to the left
            _label_box(slide, event.get("label", ""),
                       left, y - 0.2, mid_x - left - 0.15, 0.36,
                       font_size=label_font_size, bold=True, align="right")
            count += 1
            if event.get("description"):
                _label_box(slide, event["description"],
                           mid_x + dot_size * 0.7, y - 0.2,
                           width - width / 3 - dot_size, 0.36,
                           font_size=desc_font_size, align="left",
                           color=[100, 100, 100])
                count += 1
    return count


def _build_callout_box(slide, text: str, title: Optional[str],
                       left: float, top: float, width: float, height: float,
                       accent_color: List[int], box_fill: List[int],
                       text_color: List[int], accent_width: float,
                       font_size: int, title_font_size: int) -> int:
    count = 0
    # Accent bar
    _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                 left, top, accent_width, height, accent_color)
    count += 1
    # Body box
    body = _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                        left + accent_width, top,
                        width - accent_width, height, box_fill)
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    if title:
        p0 = tf.paragraphs[0]
        r0 = p0.add_run()
        r0.text = title
        r0.font.size = Pt(title_font_size)
        r0.font.bold = True
        r0.font.color.rgb = _rgb(text_color)
        p1 = tf.add_paragraph()
        r1 = p1.add_run()
        r1.text = text
        r1.font.size = Pt(font_size)
        r1.font.color.rgb = _rgb(text_color)
    else:
        r = tf.paragraphs[0].add_run()
        r.text = text
        r.font.size = Pt(font_size)
        r.font.color.rgb = _rgb(text_color)
    count += 1
    return count


def _build_icon_text_grid(slide, items: List[Dict], cols: int,
                           left: float, top: float, width: float, height: float,
                           icon_style: str, icon_font_size: int,
                           label_font_size: int, sublabel_font_size: int,
                           icon_bg_color: List[int], icon_fg_color: List[int],
                           label_color: List[int]) -> int:
    count = 0
    rows = math.ceil(len(items) / cols)
    cell_w = width / cols
    cell_h = height / rows
    icon_d = min(cell_w * 0.45, cell_h * 0.55, 1.0)

    for i, item in enumerate(items):
        col = i % cols
        row = i // cols
        x = left + col * cell_w
        y = top + row * cell_h
        cx = x + (cell_w - icon_d) / 2
        cy = y + 0.08
        item_color = item.get("color") or icon_bg_color

        if icon_style == "circle":
            _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.OVAL,
                         cx, cy, icon_d, icon_d, item_color)
            count += 1
        elif icon_style == "square":
            bg = _solid_shape(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                              cx, cy, icon_d, icon_d, item_color)
            try:
                bg.adjustments[0] = 0.15
            except Exception:
                pass
            count += 1

        # Icon glyph overlay
        tb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(icon_d), Inches(icon_d))
        tf = tb.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = item.get("icon", "")
        run.font.size = Pt(icon_font_size)
        run.font.color.rgb = _rgb(icon_fg_color)
        count += 1

        # Label
        _label_box(slide, item.get("label", ""),
                   x, cy + icon_d + 0.06, cell_w, 0.32,
                   font_size=label_font_size, color=label_color, align="center")
        count += 1

        if item.get("sublabel"):
            _label_box(slide, item["sublabel"],
                       x, cy + icon_d + 0.06 + 0.34, cell_w, 0.28,
                       font_size=sublabel_font_size,
                       color=[130, 130, 130], align="center")
            count += 1
    return count


# ── MCP Tool Registration ─────────────────────────────────────────────────────

def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def add_progress_bar(
        slide_index: int,
        value: float,
        left: float = 1.0,
        top: float = 3.5,
        width: float = 8.0,
        height: float = 0.35,
        style: str = "horizontal",
        fill_color: Optional[List[int]] = None,
        track_color: Optional[List[int]] = None,
        show_label: bool = True,
        label_font_size: int = 14,
        background_color: Optional[List[int]] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a progress bar (horizontal or circular) to a slide.

        Args:
            slide_index: 0-based slide index.
            value: Progress as a float 0.0–1.0.
            left/top: Position in inches.
            width: Bar length (horizontal) or diameter (circular) in inches.
            height: Bar thickness in inches (horizontal only).
            style: 'horizontal' or 'circular'.
            fill_color: [R,G,B] for the filled portion. Default blue [0,112,192].
            track_color: [R,G,B] for the empty track. Default light grey [220,220,220].
            show_label: Whether to render a percentage label.
            label_font_size: Font size for the percentage label.
            background_color: [R,G,B] for the circular centre mask. Default white.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not 0.0 <= value <= 1.0:
            return err(INVALID_PARAM, "value must be between 0.0 and 1.0.")
        if style not in ("horizontal", "circular"):
            return err(INVALID_PARAM, "style must be 'horizontal' or 'circular'.")
        fill   = fill_color   or [0, 112, 192]
        track  = track_color  or [220, 220, 220]
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                n = _build_progress_bar(slide, value, left, top, width, height,
                                        style, fill, track, show_label,
                                        label_font_size, background_color)
            return ok({"slide_index": slide_index, "shape_count_added": n, "value": value})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_stat_card(
        slide_index: int,
        value: str,
        label: str,
        left: float = 1.0,
        top: float = 1.5,
        width: float = 2.8,
        height: float = 1.8,
        icon_glyph: Optional[str] = None,
        value_color: Optional[List[int]] = None,
        label_color: Optional[List[int]] = None,
        card_fill: Optional[List[int]] = None,
        value_font_size: int = 36,
        label_font_size: int = 12,
        icon_font_size: int = 22,
        corner_style: str = "rounded",
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a KPI stat card (big number + descriptive label + optional icon glyph).

        Args:
            slide_index: 0-based slide index.
            value: The headline value, e.g. '94%', '$2.4M', '+18'.
            label: Descriptive label beneath the value, e.g. 'Conversion Rate'.
            left/top/width/height: Card position and size in inches.
            icon_glyph: Optional Unicode character shown above the value, e.g. '★'.
            value_color: [R,G,B] for the value text. Default [0,112,192].
            label_color: [R,G,B] for the label text. Default [80,80,80].
            card_fill: [R,G,B] card background. Default [240,242,247].
            value_font_size: Points for the headline value. Capped at 28 if icon_glyph is set.
            label_font_size: Points for the label.
            icon_font_size: Points for the icon glyph.
            corner_style: 'rounded' or 'square'.
            presentation_id: Target presentation; uses current if omitted.
        """
        if corner_style not in ("rounded", "square"):
            return err(INVALID_PARAM, "corner_style must be 'rounded' or 'square'.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                n = _build_stat_card(
                    slide, value, label, left, top, width, height,
                    icon_glyph,
                    value_color  or [0, 112, 192],
                    label_color  or [80, 80, 80],
                    card_fill    or [240, 242, 247],
                    value_font_size, label_font_size, icon_font_size,
                    corner_style,
                )
            return ok({"slide_index": slide_index, "shape_count_added": n})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_timeline(
        slide_index: int,
        events: List[Dict],
        left: float = 0.5,
        top: float = 2.5,
        width: float = 12.0,
        height: float = 2.5,
        orientation: str = "horizontal",
        line_color: Optional[List[int]] = None,
        dot_color: Optional[List[int]] = None,
        dot_size: float = 0.22,
        label_font_size: int = 10,
        desc_font_size: int = 11,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a timeline to a slide.

        Args:
            slide_index: 0-based slide index.
            events: List of dicts, each requiring 'label' and optionally
                    'description' and 'color' ([R,G,B]).
            left/top/width/height: Bounding area in inches.
            orientation: 'horizontal' or 'vertical'.
            line_color: [R,G,B] for the axis line. Default [180,180,180].
            dot_color: [R,G,B] for event dots (overridden per-event by 'color').
            dot_size: Diameter of each event dot in inches.
            label_font_size: Points for event labels.
            desc_font_size: Points for event descriptions.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not events:
            return err(INVALID_PARAM, "'events' list cannot be empty.")
        for i, ev in enumerate(events):
            if "label" not in ev:
                return err(INVALID_PARAM, f"Event at index {i} is missing 'label'.")
        if orientation not in ("horizontal", "vertical"):
            return err(INVALID_PARAM, "orientation must be 'horizontal' or 'vertical'.")
        if len(events) > 12:
            return err(INVALID_PARAM, "Maximum 12 events per timeline. Split into multiple slides for more.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                n = _build_timeline(
                    slide, events, left, top, width, height, orientation,
                    line_color  or [180, 180, 180],
                    dot_color   or [0, 112, 192],
                    dot_size, label_font_size, desc_font_size,
                )
            return ok({"slide_index": slide_index, "event_count": len(events),
                       "shape_count_added": n})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_callout_box(
        slide_index: int,
        text: str,
        left: float = 1.0,
        top: float = 2.0,
        width: float = 10.0,
        height: float = 1.2,
        title: Optional[str] = None,
        accent_color: Optional[List[int]] = None,
        box_fill: Optional[List[int]] = None,
        text_color: Optional[List[int]] = None,
        accent_width: float = 0.12,
        font_size: int = 12,
        title_font_size: int = 13,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a callout / info box with a coloured left accent bar.

        Args:
            slide_index: 0-based slide index.
            text: Main body text (UTF-8 supported).
            title: Optional bold heading inside the box.
            left/top/width/height: Position and size in inches.
            accent_color: [R,G,B] left sidebar colour. Default [0,112,192].
            box_fill: [R,G,B] background colour. Default [235,242,250].
            text_color: [R,G,B] for all text. Default [30,30,30].
            accent_width: Width of the left colour accent bar in inches.
            font_size: Body text size in points.
            title_font_size: Title text size in points.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                n = _build_callout_box(
                    slide, text, title, left, top, width, height,
                    accent_color or [0, 112, 192],
                    box_fill     or [235, 242, 250],
                    text_color   or [30, 30, 30],
                    accent_width, font_size, title_font_size,
                )
            return ok({"slide_index": slide_index, "shape_count_added": n})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_icon_text_grid(
        slide_index: int,
        items: List[Dict],
        cols: int = 4,
        left: float = 0.3,
        top: float = 1.5,
        width: float = 12.5,
        height: float = 3.5,
        icon_style: str = "circle",
        icon_font_size: int = 26,
        label_font_size: int = 12,
        sublabel_font_size: int = 10,
        icon_bg_color: Optional[List[int]] = None,
        icon_fg_color: Optional[List[int]] = None,
        label_color: Optional[List[int]] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a grid of icon + label pairs.

        Args:
            slide_index: 0-based slide index.
            items: List of dicts with required 'icon' (Unicode/glyph) and 'label',
                   optional 'sublabel' and 'color' ([R,G,B] for that item's icon bg).
            cols: Number of columns (1–8).
            left/top/width/height: Bounding area in inches.
            icon_style: 'circle', 'square', or 'none' (no background shape).
            icon_font_size: Size of the icon glyph in points.
            label_font_size: Size of the label text in points.
            sublabel_font_size: Size of the optional sublabel in points.
            icon_bg_color: [R,G,B] default background for icon shapes.
            icon_fg_color: [R,G,B] icon glyph colour. Default white.
            label_color: [R,G,B] label text colour. Default near-black.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not items:
            return err(INVALID_PARAM, "'items' list cannot be empty.")
        if not 1 <= cols <= 8:
            return err(INVALID_PARAM, "cols must be between 1 and 8.")
        if icon_style not in ("circle", "square", "none"):
            return err(INVALID_PARAM, "icon_style must be 'circle', 'square', or 'none'.")
        for i, item in enumerate(items):
            if "icon" not in item or "label" not in item:
                return err(INVALID_PARAM,
                           f"Item at index {i} must have both 'icon' and 'label' keys.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                n = _build_icon_text_grid(
                    slide, items, cols, left, top, width, height,
                    icon_style, icon_font_size, label_font_size, sublabel_font_size,
                    icon_bg_color or [0, 112, 192],
                    icon_fg_color or [255, 255, 255],
                    label_color   or [30, 30, 30],
                )
            return ok({"slide_index": slide_index, "item_count": len(items),
                       "shape_count_added": n})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def create_infographic_slide(
        spec: Dict[str, Any],
        slide_index: Optional[int] = None,
        layout_index: int = 6,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Compose a complete infographic slide from a declarative spec dict.

        The spec must contain a 'type' key. Supported types and their required keys:

        - "kpi_row":       items=[{value, label, icon?}]
        - "progress_list": items=[{label, value (0.0-1.0)}], optional title
        - "timeline":      events=[{label, description?}], optional orientation
        - "icon_grid":     items=[{icon, label, sublabel?}], optional cols
        - "callout":       text, optional title

        Optional in all: 'title' (str) adds a heading at the top of the slide.

        Args:
            spec: Declarative dict describing the infographic content.
            slide_index: Use an existing slide (0-based). If None, adds a new slide.
            layout_index: Slide layout to use when creating a new slide (default 6 = blank).
            presentation_id: Target presentation; uses current if omitted.
        """
        supported = ("kpi_row", "progress_list", "timeline", "icon_grid", "callout")
        spec_type = spec.get("type")
        if spec_type not in supported:
            return err(INVALID_PARAM,
                       f"Unknown spec type '{spec_type}'. Supported: {list(supported)}")

        try:
            with store.mutate(presentation_id) as (pid, pres):
                # Resolve slide
                if slide_index is None:
                    layouts = pres.slide_layouts
                    li = min(layout_index, len(layouts) - 1)
                    new_slide = pres.slides.add_slide(layouts[li])
                    resolved_index = len(pres.slides) - 1
                else:
                    e = _validate_slide(pres, slide_index)
                    if e:
                        return e
                    resolved_index = slide_index
                slide = pres.slides[resolved_index]

                shapes_added = 0
                # Optional title
                if spec.get("title"):
                    _label_box(slide, spec["title"],
                               0.3, 0.2, 12.5, 0.6,
                               font_size=28, bold=True, color=[30, 30, 30],
                               align="left")
                    shapes_added += 1
                    content_top = 1.0
                else:
                    content_top = 0.4

                # Dispatch
                if spec_type == "kpi_row":
                    items = spec.get("items", [])
                    if not items:
                        return err(INVALID_PARAM, "kpi_row spec requires 'items'.")
                    n = len(items)
                    card_w = min(12.0 / n, 3.2)
                    card_h = 1.8
                    start_x = (13.333 - card_w * n - 0.2 * (n - 1)) / 2
                    for i, item in enumerate(items):
                        x = start_x + i * (card_w + 0.2)
                        shapes_added += _build_stat_card(
                            slide, str(item.get("value", "")),
                            str(item.get("label", "")),
                            x, content_top, card_w, card_h,
                            item.get("icon"),
                            item.get("value_color") or [0, 112, 192],
                            item.get("label_color") or [80, 80, 80],
                            item.get("card_fill")   or [240, 242, 247],
                            item.get("value_font_size", 32),
                            item.get("label_font_size", 11),
                            item.get("icon_font_size", 20),
                            "rounded",
                        )

                elif spec_type == "progress_list":
                    items = spec.get("items", [])
                    if not items:
                        return err(INVALID_PARAM, "progress_list spec requires 'items'.")
                    bar_h = 0.32
                    gap   = 0.6
                    for i, item in enumerate(items):
                        y = content_top + i * gap
                        _label_box(slide, str(item.get("label", "")),
                                   0.5, y - 0.02, 3.5, 0.32,
                                   font_size=12, color=[40, 40, 40], align="left")
                        shapes_added += 1
                        shapes_added += _build_progress_bar(
                            slide, float(item.get("value", 0)),
                            4.2, y, 8.0, bar_h,
                            "horizontal",
                            item.get("color") or [0, 112, 192],
                            [220, 220, 220],
                            True, 12, None,
                        )

                elif spec_type == "timeline":
                    events = spec.get("events", [])
                    if not events:
                        return err(INVALID_PARAM, "timeline spec requires 'events'.")
                    orient = spec.get("orientation", "horizontal")
                    shapes_added += _build_timeline(
                        slide, events,
                        0.5, content_top, 12.3, 7.5 - content_top - 0.3,
                        orient,
                        [180, 180, 180], [0, 112, 192],
                        0.22, 10, 10,
                    )

                elif spec_type == "icon_grid":
                    items = spec.get("items", [])
                    if not items:
                        return err(INVALID_PARAM, "icon_grid spec requires 'items'.")
                    shapes_added += _build_icon_text_grid(
                        slide, items,
                        spec.get("cols", 4),
                        0.3, content_top, 12.5, 7.5 - content_top - 0.3,
                        spec.get("icon_style", "circle"),
                        spec.get("icon_font_size", 26),
                        spec.get("label_font_size", 12),
                        spec.get("sublabel_font_size", 10),
                        spec.get("icon_bg_color") or [0, 112, 192],
                        spec.get("icon_fg_color") or [255, 255, 255],
                        spec.get("label_color")   or [30, 30, 30],
                    )

                elif spec_type == "callout":
                    text = spec.get("text", "")
                    shapes_added += _build_callout_box(
                        slide, text, spec.get("title"),
                        0.5, content_top, 12.3, 1.4,
                        spec.get("accent_color") or [0, 112, 192],
                        spec.get("box_fill")     or [235, 242, 250],
                        spec.get("text_color")   or [30, 30, 30],
                        0.12, 13, 14,
                    )

            return ok({"slide_index": resolved_index, "type": spec_type,
                       "shapes_added": shapes_added})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))
