#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Local tests for the improved PowerPoint MCP server.
Runs directly against the tool functions (no MCP transport needed).
"""
import sys
import os
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(__file__))

from mcp.server.fastmcp import FastMCP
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

# ── Helpers ──────────────────────────────────────────────────────────────────

PASS = "\033[32mPASS\033[0m"
FAIL = "\033[31mFAIL\033[0m"

results = []

def check(label: str, result: dict, expect_ok: bool = True, **assertions):
    ok_val = result.get("ok")
    status = (ok_val is True) if expect_ok else (ok_val is False)
    for key, expected in assertions.items():
        if result.get(key) != expected:
            status = False
            break
    symbol = PASS if status else FAIL
    results.append(status)
    detail = ""
    if not status:
        detail = f"\n    result={result}"
    print(f"  [{symbol}] {label}{detail}")

# ── Build isolated server + store ────────────────────────────────────────────

def make_server():
    app = FastMCP("test")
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
    # Extract tool functions by name for direct invocation
    tools = {t.name: t.fn for t in app._tool_manager.list_tools()}
    return tools, store

# ── Test suites ──────────────────────────────────────────────────────────────

def test_presentation_lifecycle(T):
    print("\n── Presentation lifecycle ──")
    r = T["create_presentation"](title="Test Deck", width_inches=13.333, height_inches=7.5)
    check("create_presentation", r)
    pid = r.get("presentation_id")

    r = T["get_presentation_info"](presentation_id=pid)
    check("get_presentation_info", r)
    check("  title in info", r, title="Test Deck")

    r = T["set_presentation_properties"](title="Updated", author="Agent", presentation_id=pid)
    check("set_presentation_properties", r)

    r = T["set_slide_size"](width_inches=10.0, height_inches=7.5, presentation_id=pid)
    check("set_slide_size 4:3", r)
    check("  width stored", r, width_inches=10.0)

    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
        tmp_path = tmp.name
    r = T["save_presentation"](path=tmp_path, presentation_id=pid)
    check("save_presentation", r)
    assert os.path.exists(tmp_path), "File not written!"
    os.unlink(tmp_path)

    r = T["list_presentations"]()
    check("list_presentations", r)

    r2 = T["create_presentation"]()
    pid2 = r2["presentation_id"]
    r = T["switch_presentation"](presentation_id=pid)
    check("switch_presentation", r)

    r = T["close_presentation"](presentation_id=pid2)
    check("close_presentation", r)

    return pid


def test_slide_operations(T, pid):
    print("\n── Slide operations ──")
    r = T["add_slide"](layout_index=1, title="Slide One", presentation_id=pid)
    check("add_slide", r)

    r = T["add_slide"](layout_index=1, title="Slide Two", presentation_id=pid)
    check("add_slide #2", r)

    r = T["add_slide"](layout_index=1, title="Slide Three", presentation_id=pid)
    check("add_slide #3", r)

    r = T["get_slide_info"](slide_index=0, presentation_id=pid)
    check("get_slide_info", r)

    r = T["duplicate_slide"](slide_index=0, presentation_id=pid)
    check("duplicate_slide", r)

    r = T["get_presentation_info"](presentation_id=pid)
    check("  4 slides after duplicate", r, slide_count=4)

    r = T["move_slide"](from_index=3, to_index=1, presentation_id=pid)
    check("move_slide", r)

    r = T["reorder_slides"](order=[0, 2, 1, 3], presentation_id=pid)
    check("reorder_slides", r)

    r = T["delete_slide"](slide_index=3, presentation_id=pid)
    check("delete_slide", r)

    r = T["get_presentation_info"](presentation_id=pid)
    check("  3 slides after delete", r, slide_count=3)

    # Error cases
    r = T["add_slide"](layout_index=999, presentation_id=pid)
    check("bad layout_index → error", r, expect_ok=False)

    r = T["delete_slide"](slide_index=99, presentation_id=pid)
    check("bad slide_index → error", r, expect_ok=False)


def test_content_tools(T, pid):
    print("\n── Content tools ──")
    r = T["add_text_box"](
        slide_index=0,
        text="Hello, UTF-8: ä ö ü 你好 🎉",
        left=1.0, top=1.0, width=8.0, height=1.5,
        font_size=24, bold=True, alignment="center",
        color_rgb=[0, 112, 192],
        presentation_id=pid,
    )
    check("add_text_box (UTF-8)", r)

    r = T["add_bullet_points"](
        slide_index=0,
        title="Key Points",
        bullets=["First point", "Second point with ü", "Third point"],
        presentation_id=pid,
    )
    check("add_bullet_points", r)

    r = T["populate_placeholder"](
        slide_index=1, placeholder_idx=0, text="Populated Title",
        presentation_id=pid,
    )
    check("populate_placeholder", r)

    r = T["extract_text"](slide_index=0, presentation_id=pid)
    check("extract_text single slide", r)
    combined = r.get("slides", [{}])[0].get("combined", "")
    check("  UTF-8 text extracted", {"ok": True, "found": "ä" in combined}, found=True)

    r = T["extract_text"](presentation_id=pid)
    check("extract_text all slides", r)

    r = T["find_replace_text"](find="Key Points", replace="Agenda", presentation_id=pid)
    check("find_replace_text", r)
    check("  1 replacement", r, replacements_made=1)

    r = T["find_replace_text"](find="nonexistent_xyz", replace="x", presentation_id=pid)
    check("find_replace no match", r, replacements_made=0)

    r = T["add_text_box"](
        slide_index=0, text="bad", alignment="diagonal",
        presentation_id=pid,
    )
    check("bad alignment → error", r, expect_ok=False)


def test_speaker_notes(T, pid):
    print("\n── Speaker notes ──")
    r = T["set_speaker_notes"](
        slide_index=0,
        text="Introduce the topic here.\nMention the Q3 results.",
        presentation_id=pid,
    )
    check("set_speaker_notes", r)

    r = T["get_speaker_notes"](slide_index=0, presentation_id=pid)
    check("get_speaker_notes", r)
    check("  has_notes true", r, has_notes=True)
    check("  notes contain UTF-8 phrase", {"ok": True, "found": "Q3" in r.get("notes", "")}, found=True)

    r = T["append_speaker_notes"](
        slide_index=0, text="Also cover the roadmap.", presentation_id=pid
    )
    check("append_speaker_notes", r)

    r = T["get_speaker_notes"](slide_index=0, presentation_id=pid)
    check("  appended text present", {"ok": True, "found": "roadmap" in r.get("notes", "")}, found=True)

    r = T["get_all_speaker_notes"](presentation_id=pid)
    check("get_all_speaker_notes", r)


def test_shapes(T, pid):
    print("\n── Shapes ──")
    r = T["add_shape"](
        slide_index=0,
        shape_type="ROUNDED_RECTANGLE",
        left=1.0, top=5.0, width=3.0, height=1.0,
        fill_color=[0, 112, 192],
        line_color=[0, 70, 127],
        text="Click me",
        presentation_id=pid,
    )
    check("add_shape ROUNDED_RECT", r)

    r = T["add_table"](
        slide_index=1,
        rows=3, cols=3,
        data=[["Name", "Q1", "Q2"], ["Alice", "100", "120"], ["Bob", "80", "95"]],
        header_fill=[0, 112, 192],
        presentation_id=pid,
    )
    check("add_table", r)

    r = T["add_chart"](
        slide_index=2,
        chart_type="column",
        categories=["Q1", "Q2", "Q3"],
        series=[{"name": "Revenue", "values": [100, 120, 150]},
                {"name": "Cost", "values": [80, 90, 95]}],
        title="Revenue vs Cost",
        presentation_id=pid,
    )
    check("add_chart column", r)

    r = T["add_chart"](
        slide_index=2,
        chart_type="pie",
        categories=["A", "B", "C"],
        series=[{"name": "Share", "values": [30, 50, 20]}],
        presentation_id=pid,
    )
    check("add_chart pie", r)

    # Error: wrong series length
    r = T["add_chart"](
        slide_index=0,
        chart_type="line",
        categories=["X", "Y"],
        series=[{"name": "Bad", "values": [1, 2, 3]}],
        presentation_id=pid,
    )
    check("mismatched series → error", r, expect_ok=False)


def test_thread_safety(T):
    """Hammer the state manager with concurrent creates to verify no data races."""
    print("\n── Thread safety ──")
    import threading
    ids = []
    errors = []
    lock = threading.Lock()

    def worker():
        try:
            r = T["create_presentation"]()
            if r.get("ok"):
                with lock:
                    ids.append(r["presentation_id"])
        except Exception as e:
            with lock:
                errors.append(str(e))

    threads = [threading.Thread(target=worker) for _ in range(20)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    check("20 concurrent creates, no errors", {"ok": not errors}, **({} if not errors else {}))
    check(f"  got 20 unique IDs", {"ok": len(set(ids)) == 20})
    # Cleanup
    for pid in ids:
        T["close_presentation"](presentation_id=pid)


def test_error_codes(T):
    print("\n── Error codes ──")
    r = T["get_presentation_info"](presentation_id="nonexistent_id")
    check("unknown pres_id → NOT_FOUND", r, expect_ok=False, error_code="PRESENTATION_NOT_FOUND")

    r = T["save_presentation"](path="/tmp/test.pptx", presentation_id="bad")
    check("save unknown pres → NOT_FOUND", r, expect_ok=False)

    # Create a fresh pres to test slide OOB
    r0 = T["create_presentation"]()
    pid_tmp = r0["presentation_id"]
    T["add_slide"](layout_index=1, presentation_id=pid_tmp)
    r = T["get_slide_info"](slide_index=99, presentation_id=pid_tmp)
    check("slide OOB → SLIDE_OUT_OF_BOUNDS", r, expect_ok=False, error_code="SLIDE_OUT_OF_BOUNDS")
    T["close_presentation"](presentation_id=pid_tmp)


def test_media(T, pid):
    print("\n── Media (image / audio / video / transitions) ──")

    # ── insert_image ──────────────────────────────────────────────────────────
    # Create a tiny PNG in memory (1×1 white pixel)
    import struct, zlib
    def _tiny_png():
        def chunk(name, data):
            c = struct.pack(">I", len(data)) + name + data
            return c + struct.pack(">I", zlib.crc32(c[4:]) & 0xffffffff)
        sig = b"\x89PNG\r\n\x1a\n"
        ihdr = chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        idat = chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff"))
        iend = chunk(b"IEND", b"")
        return sig + ihdr + idat + iend
    png_bytes = _tiny_png()
    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
        f.write(png_bytes)
        img_path = f.name

    r = T["insert_image"](slide_index=0, image_path=img_path,
                           left=0.5, top=0.5, width=2.0, presentation_id=pid)
    check("insert_image from file", r)

    r = T["insert_image"](slide_index=0,
                           image_base64=__import__("base64").b64encode(png_bytes).decode(),
                           left=3.0, top=0.5, height=1.5, presentation_id=pid)
    check("insert_image from base64", r)

    r = T["insert_image"](slide_index=0, image_path=img_path,
                           left=6.0, top=0.5, presentation_id=pid)
    check("insert_image natural size", r)

    r = T["insert_image"](slide_index=0, image_path="/tmp/no_such_image_xyz.png",
                           presentation_id=pid)
    check("insert_image missing file → IO_ERROR", r, expect_ok=False,
          error_code="IO_ERROR")

    r = T["insert_image"](slide_index=0, presentation_id=pid)
    check("insert_image no source → error", r, expect_ok=False)

    os.unlink(img_path)

    # ── insert_audio ──────────────────────────────────────────────────────────
    # Minimal valid-ish MP3 (ID3 + silence frame header bytes)
    mp3_bytes = b"ID3" + b"\x03\x00\x00" + b"\x00" * 4 + b"\xff\xfb\x90\x00" + b"\x00" * 400
    with tempfile.NamedTemporaryFile(suffix=".mp3", delete=False) as f:
        f.write(mp3_bytes)
        audio_path = f.name

    r = T["insert_audio"](slide_index=0, audio_path=audio_path,
                           left=0.2, top=6.5, presentation_id=pid)
    check("insert_audio MP3", r)
    check("  mime_type correct", {"ok": r.get("mime_type") == "audio/mpeg"})

    r = T["insert_audio"](slide_index=0, audio_path=audio_path,
                           autoplay=True, loop=False, presentation_id=pid)
    check("insert_audio autoplay=True", r, autoplay=True)

    r = T["insert_audio"](slide_index=0, audio_path=audio_path,
                           hide_icon=True, presentation_id=pid)
    check("insert_audio hide_icon=True", r)

    r = T["insert_audio"](slide_index=0,
                           audio_path="/tmp/no_such_audio_xyz.mp3",
                           presentation_id=pid)
    check("insert_audio missing file → IO_ERROR", r, expect_ok=False,
          error_code="IO_ERROR")

    r = T["insert_audio"](slide_index=0, audio_path=audio_path,
                           mime_type=None, presentation_id=pid)
    check("insert_audio auto mime-type from ext", r)

    # unknown extension without explicit mime_type
    with tempfile.NamedTemporaryFile(suffix=".xyz", delete=False) as f:
        f.write(mp3_bytes)
        unknown_ext_path = f.name
    r = T["insert_audio"](slide_index=0, audio_path=unknown_ext_path,
                           presentation_id=pid)
    check("insert_audio unknown ext → INVALID_PARAMETER", r, expect_ok=False,
          error_code="INVALID_PARAMETER")
    os.unlink(unknown_ext_path)
    os.unlink(audio_path)

    # ── insert_video ──────────────────────────────────────────────────────────
    # Minimal fake MP4 (ftyp box header)
    mp4_bytes = struct.pack(">I", 20) + b"ftypmp42" + b"\x00" * 12 + b"\x00" * 256
    with tempfile.NamedTemporaryFile(suffix=".mp4", delete=False) as f:
        f.write(mp4_bytes)
        video_path = f.name

    r = T["insert_video"](slide_index=1, video_path=video_path,
                           left=1.0, top=1.5, width=8.0, height=4.5,
                           presentation_id=pid)
    check("insert_video MP4", r)
    check("  mime_type correct", {"ok": r.get("mime_type") == "video/mp4"})

    r = T["insert_video"](slide_index=1, video_path=video_path,
                           left=1.0, top=1.5, width=8.0, height=4.5,
                           mime_type="video/mp4", presentation_id=pid)
    check("insert_video explicit mime_type", r)

    r = T["insert_video"](slide_index=1,
                           video_path="/tmp/no_such_video_xyz.mp4",
                           left=1.0, top=1.5, width=4.0, height=3.0,
                           presentation_id=pid)
    check("insert_video missing file → IO_ERROR", r, expect_ok=False,
          error_code="IO_ERROR")

    with tempfile.NamedTemporaryFile(suffix=".xyz", delete=False) as f:
        f.write(mp4_bytes)
        unknown_vid_path = f.name
    r = T["insert_video"](slide_index=1, video_path=unknown_vid_path,
                           left=1.0, top=1.5, width=4.0, height=3.0,
                           presentation_id=pid)
    check("insert_video unknown ext → INVALID_PARAMETER", r, expect_ok=False,
          error_code="INVALID_PARAMETER")
    os.unlink(unknown_vid_path)
    os.unlink(video_path)

    # ── Transitions ───────────────────────────────────────────────────────────
    r = T["list_transitions"]()
    check("list_transitions", r)
    check("  contains fade", {"ok": "fade" in r.get("transitions", [])})
    check("  contains push", {"ok": "push" in r.get("transitions", [])})

    r = T["set_slide_transition"](slide_index=0, transition="fade",
                                   speed="med", presentation_id=pid)
    check("set_transition fade med", r, transition="fade")

    r = T["get_slide_transition"](slide_index=0, presentation_id=pid)
    check("get_transition after set", r, has_transition=True)
    check("  transition_type is fade", {"ok": r.get("transition_type") == "fade"})

    for t_name in ["push", "wipe-right", "dissolve", "zoom-in", "split-v",
                   "blinds-h", "checker", "circle", "strips"]:
        r = T["set_slide_transition"](slide_index=0, transition=t_name,
                                       presentation_id=pid)
        check(f"set_transition {t_name}", r)

    r = T["set_slide_transition"](slide_index=0, transition="fade",
                                   duration_ms=800, advance_on_click=True,
                                   advance_after_ms=5000, presentation_id=pid)
    check("set_transition with duration_ms + advance_after", r, duration_ms=800)

    r = T["set_slide_transition"](slide_index=0, transition="none",
                                   presentation_id=pid)
    check("set_transition none (removes)", r)

    r = T["get_slide_transition"](slide_index=0, presentation_id=pid)
    check("get_transition after none", r, has_transition=False)

    r = T["remove_slide_transition"](slide_index=1, presentation_id=pid)
    check("remove_transition (no-op when none)", r, had_transition=False)

    r = T["set_slide_transition"](slide_index=1, transition="push",
                                   presentation_id=pid)
    r = T["remove_slide_transition"](slide_index=1, presentation_id=pid)
    check("remove_transition after set", r, had_transition=True)

    r = T["set_slide_transition"](slide_index=0, transition="unknown_xyz",
                                   presentation_id=pid)
    check("set_transition unknown → error", r, expect_ok=False,
          error_code="INVALID_PARAMETER")

    r = T["set_slide_transition"](slide_index=0, transition="fade",
                                   speed="turbo", presentation_id=pid)
    check("set_transition bad speed → error", r, expect_ok=False)


def test_infographics(T, pid):
    print("\n── Infographics ──")

    # Progress bars
    r = T["add_progress_bar"](slide_index=0, value=0.75, presentation_id=pid)
    check("progress_bar horizontal 75%", r, value=0.75)

    r = T["add_progress_bar"](slide_index=0, value=0.42, style="circular",
                               left=5.0, top=3.0, width=2.0, presentation_id=pid)
    check("progress_bar circular 42%", r)

    r = T["add_progress_bar"](slide_index=0, value=0.0, presentation_id=pid)
    check("progress_bar value=0.0 edge case", r)

    r = T["add_progress_bar"](slide_index=0, value=1.0, presentation_id=pid)
    check("progress_bar value=1.0 full", r)

    r = T["add_progress_bar"](slide_index=0, value=1.5, presentation_id=pid)
    check("progress_bar value>1.0 → error", r, expect_ok=False, error_code="INVALID_PARAMETER")

    r = T["add_progress_bar"](slide_index=0, value=0.5, style="diagonal", presentation_id=pid)
    check("progress_bar bad style → error", r, expect_ok=False)

    # Stat cards
    r = T["add_stat_card"](slide_index=1, value="94%", label="Score",
                            left=1.0, top=1.0, presentation_id=pid)
    check("stat_card basic", r)

    r = T["add_stat_card"](slide_index=1, value="$2.4M", label="Revenue",
                            icon_glyph="\u2605", left=4.5, top=1.0, presentation_id=pid)
    check("stat_card with star icon", r)

    r = T["add_stat_card"](slide_index=1, value="+18", label="Growth",
                            corner_style="square", left=8.0, top=1.0, presentation_id=pid)
    check("stat_card square corner", r)

    r = T["add_stat_card"](slide_index=1, value="x", label="x",
                            corner_style="triangle", presentation_id=pid)
    check("stat_card bad corner → error", r, expect_ok=False)

    # Timeline
    events_4 = [
        {"label": "Q1 2024", "description": "Kickoff"},
        {"label": "Q2 2024", "description": "MVP launch"},
        {"label": "Q3 2024", "description": "Scale"},
        {"label": "Q4 2024", "description": "Review"},
    ]
    r = T["add_timeline"](slide_index=2, events=events_4, presentation_id=pid)
    check("timeline horizontal 4 events", r, event_count=4)

    r = T["add_timeline"](slide_index=2, events=events_4[:3],
                           orientation="vertical", presentation_id=pid)
    check("timeline vertical 3 events", r, event_count=3)

    r = T["add_timeline"](slide_index=2, events=[{"label": "Solo"}], presentation_id=pid)
    check("timeline single event", r, event_count=1)

    r = T["add_timeline"](slide_index=2, events=[], presentation_id=pid)
    check("timeline empty events → error", r, expect_ok=False)

    r = T["add_timeline"](slide_index=2, events=[{"description": "no label"}],
                           presentation_id=pid)
    check("timeline missing label → error", r, expect_ok=False)

    # Callout box
    r = T["add_callout_box"](slide_index=0, text="Remember to review before shipping.",
                              presentation_id=pid)
    check("callout_box basic", r)

    r = T["add_callout_box"](slide_index=0, text="Check the data pipeline.",
                              title="Action Required:", top=4.5, presentation_id=pid)
    check("callout_box with title", r)

    # Icon text grid
    grid_items = [
        {"icon": "\u2713", "label": "Done"},
        {"icon": "\u2605", "label": "Featured", "sublabel": "top pick"},
        {"icon": "\u26a0", "label": "Warning"},
        {"icon": "\u2192", "label": "Next step"},
    ]
    r = T["add_icon_text_grid"](slide_index=1, items=grid_items, cols=4,
                                 top=3.5, presentation_id=pid)
    check("icon_text_grid 4 items 4 cols", r, item_count=4)

    r = T["add_icon_text_grid"](slide_index=1,
                                 items=grid_items + grid_items[:2], cols=3,
                                 top=5.5, presentation_id=pid)
    check("icon_text_grid 6 items 3 cols (2 rows)", r, item_count=6)

    r = T["add_icon_text_grid"](slide_index=1, items=grid_items[:2], cols=2,
                                 icon_style="square", top=6.5, presentation_id=pid)
    check("icon_text_grid icon_style=square", r)

    r = T["add_icon_text_grid"](slide_index=1, items=grid_items[:2], cols=2,
                                 icon_style="none", presentation_id=pid)
    check("icon_text_grid icon_style=none", r)

    r = T["add_icon_text_grid"](slide_index=1, items=[], cols=2, presentation_id=pid)
    check("icon_text_grid empty → error", r, expect_ok=False)

    r = T["add_icon_text_grid"](slide_index=1, items=grid_items, cols=0, presentation_id=pid)
    check("icon_text_grid cols=0 → error", r, expect_ok=False)

    # create_infographic_slide
    r = T["create_infographic_slide"](
        spec={"type": "kpi_row", "title": "Q3 KPIs",
              "items": [{"value": "94%", "label": "NPS", "icon": "\u2605"},
                        {"value": "$2.4M", "label": "ARR"},
                        {"value": "+18%", "label": "Growth"}]},
        presentation_id=pid,
    )
    check("create_infographic_slide kpi_row", r, type="kpi_row")

    r = T["create_infographic_slide"](
        spec={"type": "progress_list",
              "items": [{"label": "Python", "value": 0.9},
                        {"label": "Design", "value": 0.6}]},
        presentation_id=pid,
    )
    check("create_infographic_slide progress_list", r, type="progress_list")

    r = T["create_infographic_slide"](
        spec={"type": "timeline", "events": events_4},
        presentation_id=pid,
    )
    check("create_infographic_slide timeline", r, type="timeline")

    r = T["create_infographic_slide"](
        spec={"type": "icon_grid", "cols": 4,
              "items": [{"icon": "\u2713", "label": "Step 1"},
                        {"icon": "\u2605", "label": "Step 2"},
                        {"icon": "\u2192", "label": "Step 3"},
                        {"icon": "\u26a0", "label": "Step 4"}]},
        presentation_id=pid,
    )
    check("create_infographic_slide icon_grid", r, type="icon_grid")

    r = T["create_infographic_slide"](
        spec={"type": "callout", "title": "Note:", "text": "Review before deploy."},
        presentation_id=pid,
    )
    check("create_infographic_slide callout", r, type="callout")

    # Should add a new slide when slide_index is None
    before = T["get_presentation_info"](presentation_id=pid).get("slide_count", 0)
    r = T["create_infographic_slide"](
        spec={"type": "callout", "text": "New slide auto-created."},
        slide_index=None, presentation_id=pid,
    )
    after = T["get_presentation_info"](presentation_id=pid).get("slide_count", 0)
    check("create_infographic_slide new slide added", r)
    check("  slide count increased", {"ok": after == before + 1})

    r = T["create_infographic_slide"](
        spec={"type": "pie_chart", "data": []}, presentation_id=pid
    )
    check("create_infographic_slide bad type → error", r, expect_ok=False)


def test_icons(T, pid):
    print("\n── Icons ──")

    r = T["list_unicode_icons"]()
    check("list_unicode_icons", r)
    check("  has checkmark", {"ok": "checkmark" in r.get("icons", {})})
    check("  count > 0", {"ok": r.get("count", 0) > 0})

    r = T["list_shape_icons"]()
    check("list_shape_icons", r)
    check("  has star", {"ok": "star" in r.get("icons", {})})

    # Unicode icons
    r = T["add_unicode_icon"](slide_index=0, glyph="\u2713",
                               bg_style="circle", presentation_id=pid)
    check("add_unicode_icon by char (circle bg)", r)

    r = T["add_unicode_icon"](slide_index=0, glyph="checkmark",
                               left=2.0, bg_style="circle", presentation_id=pid)
    check("add_unicode_icon by name 'checkmark'", r)

    r = T["add_unicode_icon"](slide_index=0, glyph="star",
                               left=3.0, bg_style="square", presentation_id=pid)
    check("add_unicode_icon by name 'star' (square bg)", r)

    r = T["add_unicode_icon"](slide_index=0, glyph="\u26a0",
                               left=4.0, bg_style="none", presentation_id=pid)
    check("add_unicode_icon bg_style=none", r)

    r = T["add_unicode_icon"](slide_index=0, glyph="totally_unknown_icon_xyz_abc",
                               presentation_id=pid)
    check("add_unicode_icon unknown name → error", r, expect_ok=False)

    r = T["add_unicode_icon"](slide_index=0, glyph="check", bg_style="invalid",
                               presentation_id=pid)
    check("add_unicode_icon bad bg_style → error", r, expect_ok=False)

    # Shape icons
    r = T["add_shape_icon"](slide_index=1, shape_name="star",
                             left=1.0, top=0.5, size=0.6, presentation_id=pid)
    check("add_shape_icon friendly name 'star'", r, mso_type="STAR_5_POINT")

    r = T["add_shape_icon"](slide_index=1, shape_name="HEART",
                             left=2.0, top=0.5, presentation_id=pid)
    check("add_shape_icon MSO name 'HEART'", r)

    r = T["add_shape_icon"](slide_index=1, shape_name="lightning",
                             left=3.0, top=0.5, label="Fast",
                             label_position="below", presentation_id=pid)
    check("add_shape_icon with label below", r)

    r = T["add_shape_icon"](slide_index=1, shape_name="arrow-right",
                             left=5.0, top=0.5, label="Next",
                             label_position="right", presentation_id=pid)
    check("add_shape_icon with label right", r)

    r = T["add_shape_icon"](slide_index=1, shape_name="star",
                             left=6.5, top=0.5,
                             line_color=[0, 0, 0], line_width_pt=1.5,
                             presentation_id=pid)
    check("add_shape_icon with border", r)

    r = T["add_shape_icon"](slide_index=1, shape_name="flying_pig",
                             presentation_id=pid)
    check("add_shape_icon unknown → error", r, expect_ok=False)

    r = T["add_shape_icon"](slide_index=1, shape_name="star",
                             label_position="diagonal", presentation_id=pid)
    check("add_shape_icon bad label_position → error", r, expect_ok=False)

    # SVG icons
    r = T["add_svg_icon"](slide_index=0, svg_path="/tmp/does_not_exist.svg",
                           presentation_id=pid)
    check("add_svg_icon missing file → IO_ERROR", r, expect_ok=False,
          error_code="IO_ERROR")

    r = T["add_svg_icon"](slide_index=0, svg_path="/tmp/test.png",
                           presentation_id=pid)
    check("add_svg_icon non-.svg → INVALID_PARAMETER", r, expect_ok=False,
          error_code="INVALID_PARAMETER")

    # Write a simple valid SVG
    simple_svg = b"""<?xml version="1.0"?>
<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">
  <rect x="10" y="10" width="80" height="80" fill="#0070C0"/>
  <circle cx="50" cy="50" r="25" fill="#FFFFFF"/>
</svg>"""
    with tempfile.NamedTemporaryFile(suffix=".svg", delete=False) as f:
        f.write(simple_svg)
        simple_svg_path = f.name

    complex_svg = b"""<?xml version="1.0"?>
<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">
  <path d="M 10 80 C 40 10, 65 10, 95 80" stroke="black" fill="none"/>
</svg>"""
    with tempfile.NamedTemporaryFile(suffix=".svg", delete=False) as f:
        f.write(complex_svg)
        complex_svg_path = f.name

    try:
        r = T["add_svg_icon"](slide_index=0, svg_path=simple_svg_path,
                               left=6.0, top=1.0, width=1.0, presentation_id=pid)
        check("add_svg_icon simple SVG", r)

        r = T["add_svg_icon"](slide_index=0, svg_path=complex_svg_path,
                               presentation_id=pid)
        check("add_svg_icon complex SVG → UNSUPPORTED", r, expect_ok=False,
              error_code="UNSUPPORTED_OPERATION")
    finally:
        for p in (simple_svg_path, complex_svg_path):
            try:
                os.unlink(p)
            except OSError:
                pass


def test_theme(T, pid):
    print("\n── Theme ──")

    # get_current_theme before any define — should return defaults, is_defined=False
    r = T["get_current_theme"](presentation_id=pid)
    check("get_current_theme (no spec → defaults)", r)
    check("  is_defined=False before define", {"ok": r.get("is_defined") is False})
    check("  theme dict present", {"ok": isinstance(r.get("theme"), dict)})

    # define_theme with basic brand colors
    spec = {
        "primary_color": [0, 70, 127],
        "accent_color": [255, 165, 0],
        "header_text": "Acme Corp",
        "footer_text": "Confidential",
        "heading_font": "Calibri",
        "body_font": "Arial",
    }
    r = T["define_theme"](spec=spec, presentation_id=pid)
    check("define_theme basic spec", r)
    check("  theme returned", {"ok": "theme" in r})

    # get_current_theme now shows defined spec
    r = T["get_current_theme"](presentation_id=pid)
    check("get_current_theme after define", r)
    check("  is_defined=True", {"ok": r.get("is_defined") is True})
    check("  header_text propagated", {"ok": r["theme"].get("header_text") == "Acme Corp"})

    # update_theme — partial merge
    r = T["update_theme"](spec={"accent_color": [200, 0, 0]}, presentation_id=pid)
    check("update_theme partial", r)
    check("  accent_color updated", {"ok": r["theme"]["accent_color"] == [200, 0, 0]})
    check("  header_text still present", {"ok": r["theme"].get("header_text") == "Acme Corp"})

    # Invalid color → INVALID_PARAMETER
    r = T["define_theme"](spec={"primary_color": [300, 0, 0]}, presentation_id=pid)
    check("define_theme bad color → error", r, expect_ok=False, error_code="INVALID_PARAMETER")

    # Invalid logo_position → INVALID_PARAMETER
    r = T["define_theme"](spec={"logo_position": "center"}, presentation_id=pid)
    check("define_theme bad logo_position → error", r, expect_ok=False, error_code="INVALID_PARAMETER")

    # Restore a good spec before apply tests
    T["define_theme"](spec=spec, presentation_id=pid)

    # apply_theme_to_slide — slide 0 should get chrome shapes
    r = T["apply_theme_to_slide"](slide_index=0, presentation_id=pid)
    check("apply_theme_to_slide(0)", r)
    check("  chrome_shapes non-empty", {"ok": len(r.get("chrome_shapes", [])) > 0})

    # Applying twice should replace (removed > 0 on second call)
    r2 = T["apply_theme_to_slide"](slide_index=0, presentation_id=pid)
    check("apply_theme_to_slide idempotent (removed>0)", {"ok": r2.get("removed", 0) > 0})

    # Out-of-bounds slide → SLIDE_OUT_OF_BOUNDS
    r = T["apply_theme_to_slide"](slide_index=9999, presentation_id=pid)
    check("apply_theme_to_slide OOB → error", r, expect_ok=False, error_code="SLIDE_OUT_OF_BOUNDS")

    # apply_theme_to_presentation — all slides
    r = T["apply_theme_to_presentation"](presentation_id=pid)
    check("apply_theme_to_presentation", r)
    check("  slides_updated > 0", {"ok": r.get("slides_updated", 0) > 0})

    # apply_theme_selective — specific slides
    r = T["apply_theme_selective"](slide_indices=[0, 1], presentation_id=pid)
    check("apply_theme_selective [0,1]", r)
    check("  slides_updated=2", r, slides_updated=2)

    r = T["apply_theme_selective"](slide_indices=[9999], presentation_id=pid)
    check("apply_theme_selective OOB → error", r, expect_ok=False, error_code="SLIDE_OUT_OF_BOUNDS")

    # list_theme_chrome
    r = T["list_theme_chrome"](slide_index=0, presentation_id=pid)
    check("list_theme_chrome", r)
    check("  count > 0", {"ok": r.get("count", 0) > 0})

    # remove_theme_chrome
    r = T["remove_theme_chrome"](slide_index=0, presentation_id=pid)
    check("remove_theme_chrome", r)
    check("  removed > 0", {"ok": r.get("removed", 0) > 0})

    # After removal, list_theme_chrome should return 0
    r = T["list_theme_chrome"](slide_index=0, presentation_id=pid)
    check("list_theme_chrome after remove → count=0", r, count=0)

    # create_theme_slide — append new slide with chrome
    slide_count_before = len([])  # track via info
    r_info = T["get_presentation_info"](presentation_id=pid)
    n_before = r_info.get("slide_count", 0)

    r = T["create_theme_slide"](presentation_id=pid)
    check("create_theme_slide (append)", r)
    check("  returns slide_index", {"ok": "slide_index" in r})
    check("  chrome_shapes present", {"ok": len(r.get("chrome_shapes", [])) > 0})

    new_idx = r.get("slide_index", 0)

    # stamp_slide_as_theme on the new slide
    r = T["stamp_slide_as_theme"](slide_index=new_idx, presentation_id=pid)
    check("stamp_slide_as_theme", r)

    # Re-apply chrome to slide 1 so propagate has something to copy
    T["apply_theme_to_slide"](slide_index=new_idx, presentation_id=pid)

    # propagate_theme_slide — from new_idx to slide 1 only
    r = T["propagate_theme_slide"](
        source_index=new_idx,
        target_indices=[1],
        presentation_id=pid,
    )
    check("propagate_theme_slide (explicit targets)", r)
    check("  targets_updated=1", r, targets_updated=1)
    check("  chrome_count > 0", {"ok": r.get("chrome_count", 0) > 0})

    # propagate with bad source → SLIDE_OUT_OF_BOUNDS
    r = T["propagate_theme_slide"](source_index=9999, presentation_id=pid)
    check("propagate_theme_slide bad source → error", r, expect_ok=False,
          error_code="SLIDE_OUT_OF_BOUNDS")

    # set_master_background
    r = T["set_master_background"](presentation_id=pid)
    check("set_master_background", r)

    # set_master_theme_colors
    r = T["set_master_theme_colors"](presentation_id=pid)
    check("set_master_theme_colors", r)

    # clear_theme — resets to no spec
    r = T["clear_theme"](presentation_id=pid)
    check("clear_theme", r, theme_cleared=True)

    r = T["get_current_theme"](presentation_id=pid)
    check("get_current_theme after clear → is_defined=False",
          {"ok": r.get("is_defined") is False})


# ── Runner ───────────────────────────────────────────────────────────────────

def main():
    print("=" * 60)
    print("PowerPoint MCP Server — local test suite")
    print("=" * 60)

    try:
        T, store = make_server()

        pid = test_presentation_lifecycle(T)
        test_slide_operations(T, pid)
        test_content_tools(T, pid)
        test_speaker_notes(T, pid)
        test_shapes(T, pid)
        test_thread_safety(T)
        test_error_codes(T)
        test_infographics(T, pid)
        test_icons(T, pid)
        test_media(T, pid)
        test_theme(T, pid)

        # Save final test output
        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
            out_path = tmp.name
        T["save_presentation"](path=out_path, presentation_id=pid)
        print(f"\n  Final .pptx written to: {out_path}")

    except Exception:
        print("\n\033[31mUnhandled exception in test runner:\033[0m")
        traceback.print_exc()
        results.append(False)

    passed = sum(results)
    total = len(results)
    failed = total - passed
    print("\n" + "=" * 60)
    color = "\033[32m" if failed == 0 else "\033[31m"
    print(f"{color}{passed}/{total} tests passed, {failed} failed\033[0m")
    print("=" * 60)
    sys.exit(0 if failed == 0 else 1)


if __name__ == "__main__":
    main()
