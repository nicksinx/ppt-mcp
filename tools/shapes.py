# -*- coding: utf-8 -*-
"""Shape, table, and chart tools."""
from typing import Optional, List, Dict
from mcp.server.fastmcp import FastMCP
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import ChartData
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INVALID_PARAM, INTERNAL

try:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.enum.shapes import PP_PLACEHOLDER
except ImportError:
    pass

_CHART_TYPES = {
    "column":         XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar":            XL_CHART_TYPE.BAR_CLUSTERED,
    "line":           XL_CHART_TYPE.LINE,
    "pie":            XL_CHART_TYPE.PIE,
    "area":           XL_CHART_TYPE.AREA,
    "scatter":        XL_CHART_TYPE.XY_SCATTER,
    "doughnut":       XL_CHART_TYPE.DOUGHNUT,
}


def _check_slide(pres, index):
    n = len(pres.slides)
    if index < 0 or index >= n:
        return err(SLIDE_OOB, f"Slide index {index} out of range 0–{n - 1}.")
    return None


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def add_shape(
        slide_index: int,
        shape_type: str = "ROUNDED_RECTANGLE",
        left: float = 1.0,
        top: float = 1.0,
        width: float = 3.0,
        height: float = 1.5,
        fill_color: Optional[List[int]] = None,
        line_color: Optional[List[int]] = None,
        line_width_pt: float = 1.0,
        text: Optional[str] = None,
        font_size: int = 14,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add an auto-shape to a slide.

        Args:
            slide_index: 0-based slide index.
            shape_type: Shape name from MSO_AUTO_SHAPE_TYPE, e.g. 'ROUNDED_RECTANGLE',
                        'OVAL', 'RIGHT_ARROW', 'DIAMOND'. Default: 'ROUNDED_RECTANGLE'.
            left/top/width/height: Position and size in inches.
            fill_color: [R, G, B] fill colour; omit for transparent.
            line_color: [R, G, B] border colour; omit for no border.
            line_width_pt: Border line width in points.
            text: Optional text inside the shape.
            font_size: Font size for shape text.
            presentation_id: Target presentation; uses current if omitted.
        """
        from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
        shape_int = getattr(MSO_AUTO_SHAPE_TYPE, shape_type.upper(), None)
        if shape_int is None:
            available = sorted(m for m in dir(MSO_AUTO_SHAPE_TYPE) if not m.startswith("_"))
            return err(INVALID_PARAM, f"Unknown shape_type '{shape_type}'. "
                       f"Valid examples: ROUNDED_RECTANGLE, OVAL, RIGHT_ARROW, DIAMOND. "
                       f"Full list has {len(available)} entries.")

        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                shape = slide.shapes.add_shape(
                    shape_int,
                    Inches(left), Inches(top), Inches(width), Inches(height)
                )
                if fill_color:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGBColor(*fill_color)
                else:
                    shape.fill.background()
                if line_color:
                    shape.line.color.rgb = RGBColor(*line_color)
                    shape.line.width = Pt(line_width_pt)
                else:
                    shape.line.fill.background()
                if text and shape.has_text_frame:
                    shape.text_frame.text = text
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.size = Pt(font_size)
                shape_index = len(slide.shapes) - 1
            return ok({"slide_index": slide_index, "shape_index": shape_index, "shape_type": shape_type})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except AttributeError:
            return err(INVALID_PARAM, f"Shape type '{shape_type}' not found in MSO_AUTO_SHAPE_TYPE.")
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_table(
        slide_index: int,
        rows: int,
        cols: int,
        data: Optional[List[List[str]]] = None,
        left: float = 1.0,
        top: float = 2.0,
        width: float = 8.0,
        height: float = 3.0,
        header_fill: Optional[List[int]] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a table to a slide and optionally populate it with data.

        Args:
            slide_index: 0-based slide index.
            rows/cols: Table dimensions.
            data: 2-D list of strings [row][col]. Pad with "" for empty cells.
            left/top/width/height: Position and size in inches.
            header_fill: [R, G, B] background colour for the first row header.
            presentation_id: Target presentation; uses current if omitted.
        """
        if rows < 1 or cols < 1:
            return err(INVALID_PARAM, "rows and cols must be >= 1.")
        if data:
            for r_idx, row in enumerate(data):
                if len(row) != cols:
                    return err(INVALID_PARAM,
                               f"data row {r_idx} has {len(row)} cells, expected {cols}.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                table_shape = slide.shapes.add_table(
                    rows, cols, Inches(left), Inches(top), Inches(width), Inches(height)
                )
                table = table_shape.table
                if data:
                    for r_idx, row in enumerate(data):
                        for c_idx, cell_text in enumerate(row):
                            table.cell(r_idx, c_idx).text = str(cell_text)
                if header_fill and rows > 0:
                    for c_idx in range(cols):
                        cell = table.cell(0, c_idx)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(*header_fill)
                shape_index = len(slide.shapes) - 1
            return ok({"slide_index": slide_index, "shape_index": shape_index, "rows": rows, "cols": cols})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def add_chart(
        slide_index: int,
        chart_type: str,
        categories: List[str],
        series: List[Dict],
        left: float = 1.0,
        top: float = 2.0,
        width: float = 8.0,
        height: float = 4.5,
        title: Optional[str] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Add a chart to a slide.

        Args:
            slide_index: 0-based slide index.
            chart_type: One of: column, bar, line, pie, area, scatter, doughnut.
            categories: X-axis category labels, e.g. ["Q1", "Q2", "Q3"].
            series: List of {"name": "Sales", "values": [10, 20, 30]}.
            left/top/width/height: Position and size in inches.
            title: Optional chart title.
            presentation_id: Target presentation; uses current if omitted.
        """
        if chart_type not in _CHART_TYPES:
            return err(INVALID_PARAM,
                       f"chart_type must be one of: {list(_CHART_TYPES.keys())}")
        if not series:
            return err(INVALID_PARAM, "series list cannot be empty.")
        for s in series:
            if "name" not in s or "values" not in s:
                return err(INVALID_PARAM, "Each series must have 'name' and 'values' keys.")
            if len(s["values"]) != len(categories):
                return err(INVALID_PARAM,
                           f"Series '{s['name']}' has {len(s['values'])} values but "
                           f"{len(categories)} categories.")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                chart_data = ChartData()
                chart_data.categories = categories
                for s in series:
                    chart_data.add_series(s["name"], s["values"])
                chart_shape = slide.shapes.add_chart(
                    _CHART_TYPES[chart_type],
                    Inches(left), Inches(top), Inches(width), Inches(height),
                    chart_data
                )
                if title:
                    chart_shape.chart.has_title = True
                    chart_shape.chart.chart_title.text_frame.text = title
                shape_index = len(slide.shapes) - 1
            return ok({
                "slide_index": slide_index,
                "shape_index": shape_index,
                "chart_type": chart_type,
                "series_count": len(series),
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))
