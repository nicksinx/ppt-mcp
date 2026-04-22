# -*- coding: utf-8 -*-
"""Icon insertion tools.

Three approaches — no exotic dependencies required:
  1. Unicode glyphs rendered as styled text boxes.
  2. MSO_AUTO_SHAPE_TYPE shapes used as icon-style visuals.
  3. Local SVG files rasterised to PNG via Pillow and inserted as images.
"""
import io
import os
import re
import tempfile
import xml.etree.ElementTree as ET
from typing import Optional, List, Dict
from mcp.server.fastmcp import FastMCP
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INVALID_PARAM, IO_ERROR, UNSUPPORTED, INTERNAL

# ── Icon catalogues ───────────────────────────────────────────────────────────

_UNICODE_ICONS: Dict[str, str] = {
    "checkmark":        "\u2713",   # ✓
    "check-heavy":      "\u2714",   # ✔
    "cross":            "\u2717",   # ✗
    "cross-heavy":      "\u2718",   # ✘
    "star":             "\u2605",   # ★
    "star-outline":     "\u2606",   # ☆
    "heart":            "\u2665",   # ♥
    "arrow-right":      "\u2192",   # →
    "arrow-left":       "\u2190",   # ←
    "arrow-up":         "\u2191",   # ↑
    "arrow-down":       "\u2193",   # ↓
    "arrow-right-bold": "\u279c",   # ➜
    "arrow-up-bold":    "\u2b06",   # ⬆
    "arrow-down-bold":  "\u2b07",   # ⬇
    "arrow-left-bold":  "\u2b05",   # ⬅
    "arrow-right-white": "\u27a1",  # ➡
    "warning":          "\u26a0",   # ⚠
    "info":             "\u2139",   # ℹ
    "circle":           "\u25cf",   # ●
    "circle-outline":   "\u25cb",   # ○
    "square":           "\u25a0",   # ■
    "square-outline":   "\u25a1",   # □
    "diamond":          "\u25c6",   # ◆
    "diamond-outline":  "\u25c7",   # ◇
    "triangle-up":      "\u25b2",   # ▲
    "triangle-down":    "\u25bc",   # ▼
    "plus":             "\u271a",   # ✚
    "minus":            "\u2013",   # –
    "bullet":           "\u2022",   # •
    "number-1":         "\u2460",   # ①
    "number-2":         "\u2461",   # ②
    "number-3":         "\u2462",   # ③
    "number-4":         "\u2463",   # ④
    "number-5":         "\u2464",   # ⑤
    "flag":             "\u2691",   # ⚑
    "settings":         "\u2699",   # ⚙
    "refresh":          "\u27f3",   # ⟳
    "phone":            "\u260e",   # ☎
    "email":            "\u2709",   # ✉
    "home":             "\u2302",   # ⌂
    # Emoji — render reliably on macOS and modern Windows with Segoe UI Emoji
    "thumbs-up":        "\U0001f44d",
    "thumbs-down":      "\U0001f44e",
    "lock":             "\U0001f512",
    "search":           "\U0001f50d",
    "chart-bar":        "\U0001f4ca",
    "chart-up":         "\U0001f4c8",
    "chart-down":       "\U0001f4c9",
}

_SHAPE_ICONS: Dict[str, str] = {
    "star":             "STAR_5_POINT",
    "star-4":           "STAR_4_POINT",
    "star-6":           "STAR_6_POINT",
    "star-8":           "STAR_8_POINT",
    "star-10":          "STAR_10_POINT",
    "star-12":          "STAR_12_POINT",
    "arrow-right":      "RIGHT_ARROW",
    "arrow-left":       "LEFT_ARROW",
    "arrow-up":         "UP_ARROW",
    "arrow-down":       "DOWN_ARROW",
    "arrow-notched":    "NOTCHED_RIGHT_ARROW",
    "chevron":          "CHEVRON",
    "heart":            "HEART",
    "diamond":          "DIAMOND",
    "cross":            "CROSS",
    "lightning":        "LIGHTNING_BOLT",
    "sun":              "SUN",
    "cloud":            "CLOUD",
    "moon":             "MOON",
    "hexagon":          "HEXAGON",
    "pentagon":         "REGULAR_PENTAGON",
    "octagon":          "OCTAGON",
    "triangle":         "ISOSCELES_TRIANGLE",
    "callout":          "OVAL_CALLOUT",
    "no-symbol":        "NO_SYMBOL",
    "smiley":           "SMILEY_FACE",
    "donut":            "DONUT",
    "funnel":           "FUNNEL",
    "gear-6":           "GEAR_6",
    "gear-9":           "GEAR_9",
    "explosion":        "EXPLOSION1",
    "ribbon-up":        "UP_RIBBON",
    "ribbon-down":      "DOWN_RIBBON",
    "rectangle":        "RECTANGLE",
    "oval":             "OVAL",
    "rounded-rect":     "ROUNDED_RECTANGLE",
}


# ── SVG rasteriser (pure stdlib + Pillow) ──────────────────────────────────────

def _parse_svg_color(s: str) -> Optional[tuple]:
    """Parse an SVG colour string into an (R,G,B) tuple, or None for transparent."""
    if not s or s in ("none", "transparent"):
        return None
    s = s.strip()
    # #rrggbb / #rgb
    if s.startswith("#"):
        h = s[1:]
        if len(h) == 3:
            h = h[0]*2 + h[1]*2 + h[2]*2
        if len(h) == 6:
            try:
                return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))
            except ValueError:
                pass
    # rgb(r,g,b)
    m = re.match(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", s)
    if m:
        return tuple(int(x) for x in m.groups())
    # Named colours (minimal subset)
    _named = {
        "black": (0,0,0), "white": (255,255,255), "red": (255,0,0),
        "green": (0,128,0), "blue": (0,0,255), "yellow": (255,255,0),
        "orange": (255,165,0), "purple": (128,0,128), "gray": (128,128,128),
        "grey": (128,128,128), "silver": (192,192,192), "navy": (0,0,128),
        "teal": (0,128,128), "maroon": (128,0,0), "lime": (0,255,0),
        "cyan": (0,255,255), "magenta": (255,0,255), "pink": (255,192,203),
    }
    return _named.get(s.lower())


def _strip_ns(tag: str) -> str:
    """Remove XML namespace prefix from tag name."""
    return re.sub(r"\{[^}]*\}", "", tag)


def _draw_svg_elements(draw, elem, scale: float, inherit: dict) -> None:
    """Recursively draw supported SVG elements onto a Pillow ImageDraw."""
    tag = _strip_ns(elem.tag)

    # Merge inherited style attributes
    style_str = elem.get("style", "")
    style_attrs = {}
    for part in style_str.split(";"):
        kv = part.strip().split(":", 1)
        if len(kv) == 2:
            style_attrs[kv[0].strip()] = kv[1].strip()

    def _get(attr, default=None):
        return style_attrs.get(attr) or elem.get(attr) or inherit.get(attr, default)

    fill_s   = _get("fill",         "black")
    stroke_s = _get("stroke",       "none")
    sw_s     = _get("stroke-width", "1")
    fill_rgb   = _parse_svg_color(fill_s)
    stroke_rgb = _parse_svg_color(stroke_s)
    try:
        sw = max(1, int(float(sw_s) * scale))
    except (ValueError, TypeError):
        sw = 1

    new_inherit = dict(inherit)
    new_inherit.update({"fill": fill_s, "stroke": stroke_s, "stroke-width": sw_s})

    def _coord(v):
        try:
            return float(re.sub(r"[^0-9.\-]", "", str(v))) * scale
        except (ValueError, TypeError):
            return 0.0

    if tag == "rect":
        x  = _coord(elem.get("x", 0))
        y  = _coord(elem.get("y", 0))
        w  = _coord(elem.get("width", 0))
        h  = _coord(elem.get("height", 0))
        box = [x, y, x + w, y + h]
        if fill_rgb:
            draw.rectangle(box, fill=fill_rgb)
        if stroke_rgb:
            draw.rectangle(box, outline=stroke_rgb, width=sw)

    elif tag == "circle":
        cx = _coord(elem.get("cx", 0))
        cy = _coord(elem.get("cy", 0))
        r  = _coord(elem.get("r",  0))
        box = [cx - r, cy - r, cx + r, cy + r]
        if fill_rgb:
            draw.ellipse(box, fill=fill_rgb)
        if stroke_rgb:
            draw.ellipse(box, outline=stroke_rgb, width=sw)

    elif tag == "ellipse":
        cx = _coord(elem.get("cx", 0))
        cy = _coord(elem.get("cy", 0))
        rx = _coord(elem.get("rx", 0))
        ry = _coord(elem.get("ry", 0))
        box = [cx - rx, cy - ry, cx + rx, cy + ry]
        if fill_rgb:
            draw.ellipse(box, fill=fill_rgb)
        if stroke_rgb:
            draw.ellipse(box, outline=stroke_rgb, width=sw)

    elif tag == "line":
        x1 = _coord(elem.get("x1", 0))
        y1 = _coord(elem.get("y1", 0))
        x2 = _coord(elem.get("x2", 0))
        y2 = _coord(elem.get("y2", 0))
        if stroke_rgb:
            draw.line([x1, y1, x2, y2], fill=stroke_rgb, width=sw)

    elif tag in ("polyline", "polygon"):
        raw = elem.get("points", "")
        nums = [float(v) for v in re.findall(r"[\-\d.]+", raw)]
        pts  = [(nums[i] * scale, nums[i+1] * scale) for i in range(0, len(nums)-1, 2)]
        if len(pts) >= 2:
            if fill_rgb and tag == "polygon":
                draw.polygon(pts, fill=fill_rgb)
            if stroke_rgb:
                draw.line(pts + ([pts[0]] if tag == "polygon" else []),
                          fill=stroke_rgb, width=sw)

    elif tag == "path":
        # Only handle simple M/L/Z paths (no curves)
        d = elem.get("d", "")
        if re.search(r"[cCqQaAsS]", d):
            return  # skip complex paths
        pts = []
        for cmd, args_str in re.findall(r"([MLZ])\s*([\d\s,.\-]*)", d, re.IGNORECASE):
            nums = [float(v) for v in re.findall(r"[\-\d.]+", args_str)]
            if cmd.upper() in ("M", "L") and len(nums) >= 2:
                pts.append((nums[0] * scale, nums[1] * scale))
        if len(pts) >= 2:
            if fill_rgb:
                draw.polygon(pts, fill=fill_rgb)
            if stroke_rgb:
                draw.line(pts, fill=stroke_rgb, width=sw)

    elif tag == "g":
        for child in elem:
            _draw_svg_elements(draw, child, scale, new_inherit)

    # All other tags (text, defs, symbol, use, filter, etc.) are silently skipped


def _has_complex_svg(svg_bytes: bytes) -> bool:
    """Return True if the SVG uses features we can't render."""
    d = svg_bytes
    has_curves = bool(re.search(rb"d=[\"'][^\"']*[cCqQaAsS]", d))
    has_unsupported = bool(re.search(rb"<(?:text|use|filter|mask|clipPath)\b", d))
    return has_curves or has_unsupported


def _rasterize_svg(svg_bytes: bytes, target_px: int) -> bytes:
    """Rasterise simple SVG to PNG bytes using Pillow."""
    from PIL import Image, ImageDraw as ID

    tree = ET.fromstring(svg_bytes)

    def _dim(attr, fallback):
        v = tree.get(attr, "")
        v = re.sub(r"[^0-9.\-]", "", v)
        try:
            return float(v) if v else fallback
        except ValueError:
            return fallback

    W = _dim("width", 0)
    H = _dim("height", 0)
    if W == 0 or H == 0:
        vb = tree.get("viewBox", "").split()
        if len(vb) == 4:
            W, H = float(vb[2]), float(vb[3])
    if W == 0:
        W = 100.0
    if H == 0:
        H = 100.0

    scale = target_px / max(W, H, 1)
    iW, iH = max(1, int(W * scale)), max(1, int(H * scale))
    img  = Image.new("RGBA", (iW, iH), (255, 255, 255, 0))
    draw = ID.Draw(img)
    _draw_svg_elements(draw, tree, scale, {})
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


# ── Helpers shared by tools ───────────────────────────────────────────────────

def _validate_slide(pres, index: int):
    n = len(pres.slides)
    if n == 0 or index < 0 or index >= n:
        return err(SLIDE_OOB, f"Slide index {index} out of range 0–{n - 1}.")
    return None


def _rgb(c: List[int]) -> RGBColor:
    return RGBColor(c[0], c[1], c[2])


# ── MCP Tool Registration ─────────────────────────────────────────────────────

def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def list_unicode_icons() -> dict:
        """Return the catalogue of named Unicode icons.

        Use the returned 'icons' dict to pass a name as 'glyph' to
        add_unicode_icon, or use the Unicode character directly.

        Note: Emoji characters (U+1F000+) render correctly in PowerPoint only
        when the system has an emoji-capable font such as Segoe UI Emoji
        (Windows) or Apple Color Emoji (macOS).
        """
        return ok({
            "icons": _UNICODE_ICONS,
            "count": len(_UNICODE_ICONS),
            "emoji_note": (
                "Emoji (thumbs-up, lock, search, chart-*) require an emoji "
                "font installed on the system rendering the file."
            ),
        })

    @app.tool()
    def list_shape_icons() -> dict:
        """Return the catalogue of named shape icons.

        Use any name from 'icons' as the shape_name argument to add_shape_icon.
        You can also pass an MSO_AUTO_SHAPE_TYPE name directly (e.g. 'STAR_5_POINT').
        """
        return ok({"icons": _SHAPE_ICONS, "count": len(_SHAPE_ICONS)})

    @app.tool()
    def add_unicode_icon(
        slide_index: int,
        glyph: str,
        left: float = 1.0,
        top: float = 1.0,
        size: float = 0.7,
        font_size: int = 32,
        color: Optional[List[int]] = None,
        bg_color: Optional[List[int]] = None,
        bg_style: str = "circle",
        bg_padding: float = 0.08,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Insert a Unicode glyph as an icon on a slide.

        Call list_unicode_icons() to see named icons, or pass any Unicode
        character directly as glyph (e.g. '★', '✓', '⚠').

        Args:
            slide_index: 0-based slide index.
            glyph: Unicode character or named icon (e.g. 'checkmark', 'star').
            left/top: Position in inches.
            size: Width and height of the icon area in inches (square).
            font_size: Glyph size in points.
            color: [R,G,B] for the glyph. Default [0,112,192].
            bg_color: [R,G,B] for the background shape. Required for bg_style != 'none'.
            bg_style: 'circle', 'square', or 'none'.
            bg_padding: Extra padding around the glyph in inches.
            presentation_id: Target presentation; uses current if omitted.
        """
        if bg_style not in ("circle", "square", "none"):
            return err(INVALID_PARAM, "bg_style must be 'circle', 'square', or 'none'.")
        # Resolve named icons.
        # If the glyph looks like an icon name (only ASCII word chars) but is
        # not in the catalogue, reject it so agents get a clear error instead of
        # inserting a literal unrecognised string.
        import re as _re
        is_name_like = bool(_re.fullmatch(r"[a-zA-Z][a-zA-Z0-9_\-]{3,}", glyph))
        if is_name_like and glyph not in _UNICODE_ICONS:
            return err(INVALID_PARAM,
                       f"Unknown icon name '{glyph}'. "
                       f"Call list_unicode_icons() to see valid names.")
        resolved = _UNICODE_ICONS.get(glyph, glyph)
        total = size + bg_padding * 2 if bg_style != "none" else size
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                bg = bg_color or [0, 112, 192]
                if bg_style == "circle":
                    shp = slide.shapes.add_shape(
                        MSO_AUTO_SHAPE_TYPE.OVAL,
                        Inches(left), Inches(top), Inches(total), Inches(total)
                    )
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = _rgb(bg)
                    shp.line.fill.background()
                elif bg_style == "square":
                    shp = slide.shapes.add_shape(
                        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                        Inches(left), Inches(top), Inches(total), Inches(total)
                    )
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = _rgb(bg)
                    shp.line.fill.background()
                    try:
                        shp.adjustments[0] = 0.15
                    except Exception:
                        pass
                # Glyph text-box
                tb = slide.shapes.add_textbox(
                    Inches(left), Inches(top), Inches(total), Inches(total)
                )
                tf = tb.text_frame
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                para = tf.paragraphs[0]
                para.alignment = PP_ALIGN.CENTER
                run = para.add_run()
                run.text = resolved
                run.font.size = Pt(font_size)
                run.font.color.rgb = _rgb(color or [0, 112, 192])
                shape_index = len(slide.shapes) - 1
            return ok({"slide_index": slide_index, "glyph": resolved,
                       "shape_index": shape_index})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_shape_icon(
        slide_index: int,
        shape_name: str,
        left: float = 1.0,
        top: float = 1.0,
        size: float = 0.6,
        aspect_ratio: float = 1.0,
        color: Optional[List[int]] = None,
        line_color: Optional[List[int]] = None,
        line_width_pt: float = 0.0,
        label: Optional[str] = None,
        label_font_size: int = 10,
        label_color: Optional[List[int]] = None,
        label_position: str = "below",
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Insert a shape (from MSO_AUTO_SHAPE_TYPE) styled as an icon.

        Call list_shape_icons() to see friendly names, or pass an
        MSO_AUTO_SHAPE_TYPE name directly (e.g. 'STAR_5_POINT').

        Args:
            slide_index: 0-based slide index.
            shape_name: Friendly name ('star', 'heart', 'lightning') or MSO type name.
            left/top: Position in inches.
            size: Width in inches. Height = size × aspect_ratio.
            aspect_ratio: Height multiplier (1.0 = square).
            color: [R,G,B] fill colour. Default [0,112,192].
            line_color: [R,G,B] border colour. Default no border.
            line_width_pt: Border width in points.
            label: Optional text below (or above/right of) the icon.
            label_font_size: Label size in points.
            label_color: [R,G,B] label colour. Default near-black.
            label_position: 'below', 'above', or 'right'.
            presentation_id: Target presentation; uses current if omitted.
        """
        if label_position not in ("below", "above", "right"):
            return err(INVALID_PARAM, "label_position must be 'below', 'above', or 'right'.")
        # Resolve shape type
        mso_name = _SHAPE_ICONS.get(shape_name.lower()) or shape_name.upper()
        shape_int = getattr(MSO_AUTO_SHAPE_TYPE, mso_name, None)
        if shape_int is None:
            return err(INVALID_PARAM,
                       f"Unknown shape_name '{shape_name}'. "
                       f"Call list_shape_icons() to see valid names.")
        h = size * aspect_ratio
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                shp = slide.shapes.add_shape(
                    shape_int,
                    Inches(left), Inches(top), Inches(size), Inches(h)
                )
                shp.fill.solid()
                shp.fill.fore_color.rgb = _rgb(color or [0, 112, 192])
                if line_color:
                    shp.line.color.rgb = _rgb(line_color)
                    shp.line.width = Pt(line_width_pt) if line_width_pt else Pt(0.75)
                else:
                    shp.line.fill.background()

                if label:
                    lc = label_color or [30, 30, 30]
                    lw = size + 0.4
                    if label_position == "below":
                        lx, ly = left - 0.2, top + h + 0.05
                    elif label_position == "above":
                        lx, ly = left - 0.2, top - 0.35
                    else:  # right
                        lx, ly = left + size + 0.1, top + (h - 0.3) / 2
                        lw = 1.5
                    tb = slide.shapes.add_textbox(
                        Inches(lx), Inches(ly), Inches(lw), Inches(0.32)
                    )
                    tf = tb.text_frame
                    para = tf.paragraphs[0]
                    para.alignment = (PP_ALIGN.LEFT if label_position == "right"
                                      else PP_ALIGN.CENTER)
                    run = para.add_run()
                    run.text = label
                    run.font.size = Pt(label_font_size)
                    run.font.color.rgb = _rgb(lc)

                shape_index = len(slide.shapes) - 1
            return ok({"slide_index": slide_index, "shape_name": shape_name,
                       "mso_type": mso_name, "shape_index": shape_index})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_svg_icon(
        slide_index: int,
        svg_path: str,
        left: float = 1.0,
        top: float = 1.0,
        width: Optional[float] = None,
        height: Optional[float] = None,
        max_size_px: int = 256,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Rasterise a local SVG file and insert it as a PNG image on a slide.

        Works offline with no extra dependencies (uses stdlib xml + Pillow).
        Supports simple SVGs with rect, circle, ellipse, line, polyline, polygon,
        and straight-path segments.  Complex SVGs with Bezier curves, text, <use>,
        <filter>, or <mask> elements return an UNSUPPORTED error — simplify the
        SVG first (e.g. with Inkscape's "Save as plain SVG").

        Args:
            slide_index: 0-based slide index.
            svg_path: Absolute path to a local .svg file.
            left/top: Insertion position in inches.
            width/height: Optional size in inches (preserves aspect ratio if
                          only one is given).
            max_size_px: Rasterisation resolution (longest edge). Default 256.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not svg_path.lower().endswith(".svg"):
            return err(INVALID_PARAM, "svg_path must point to a .svg file.")
        if not os.path.exists(svg_path):
            return err(IO_ERROR, f"SVG file not found: {svg_path}")

        try:
            svg_bytes = open(svg_path, "rb").read()
        except OSError as e2:
            return err(IO_ERROR, f"Cannot read SVG file: {e2}")

        # Parse XML first to catch malformed SVGs
        try:
            ET.fromstring(svg_bytes)
        except ET.ParseError as e2:
            return err(IO_ERROR, f"SVG is not valid XML: {e2}")

        if _has_complex_svg(svg_bytes):
            return err(UNSUPPORTED,
                       "SVG contains Bezier curves, <text>, <use>, <filter>, or <mask> — "
                       "too complex for the built-in rasteriser. "
                       "Convert to a plain PNG first, or simplify the SVG.")

        # Rasterise outside the lock (pure computation)
        try:
            png_bytes = _rasterize_svg(svg_bytes, max_size_px)
        except Exception as e2:
            return err(INTERNAL, f"SVG rasterisation failed: {e2}")

        # Insert into slide (inside lock)
        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                tmp.write(png_bytes)
                tmp_path = tmp.name

            with store.mutate(presentation_id) as (pid, pres):
                e = _validate_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                kwargs: dict = {"left": Inches(left), "top": Inches(top)}
                if width:
                    kwargs["width"] = Inches(width)
                if height:
                    kwargs["height"] = Inches(height)
                pic = slide.shapes.add_picture(tmp_path, **kwargs)
                shape_index = len(slide.shapes) - 1

            return ok({
                "slide_index": slide_index,
                "shape_index": shape_index,
                "width_inches":  round(pic.width  / 914400, 3),
                "height_inches": round(pic.height / 914400, 3),
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.unlink(tmp_path)
                except OSError:
                    pass
