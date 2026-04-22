# -*- coding: utf-8 -*-
"""Media tools: insert image, audio, video, and set slide transitions.

Audio and transitions require direct XML manipulation because python-pptx
has no high-level API for them.  Video uses the python-pptx add_movie() API.
Images use add_picture() with size handling.
"""
import contextlib
import base64
import os
import tempfile
from typing import Optional, List
from mcp.server.fastmcp import FastMCP
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.media import Video
from lxml import etree
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, INVALID_PARAM, IO_ERROR, UNSUPPORTED, INTERNAL

# XML namespaces
_P  = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A  = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# MIME type maps
_AUDIO_MIME: dict = {
    ".mp3":  "audio/mpeg",
    ".wav":  "audio/wav",
    ".m4a":  "audio/mp4",
    ".aac":  "audio/aac",
    ".ogg":  "audio/ogg",
    ".flac": "audio/flac",
    ".wma":  "audio/x-ms-wma",
}
_VIDEO_MIME: dict = {
    ".mp4":  "video/mp4",
    ".mov":  "video/quicktime",
    ".avi":  "video/avi",
    ".wmv":  "video/x-ms-wmv",
    ".mkv":  "video/x-matroska",
    ".webm": "video/webm",
    ".m4v":  "video/mp4",
}

# Transition types and their XML element names + optional attributes
# Format: name -> (xml_tag, {attr: value, ...})
_TRANSITIONS: dict = {
    "fade":       ("fade",     {}),
    "push":       ("push",     {"dir": "l"}),
    "push-left":  ("push",     {"dir": "l"}),
    "push-right": ("push",     {"dir": "r"}),
    "push-up":    ("push",     {"dir": "u"}),
    "push-down":  ("push",     {"dir": "d"}),
    "wipe":       ("wipe",     {"dir": "l"}),
    "wipe-left":  ("wipe",     {"dir": "l"}),
    "wipe-right": ("wipe",     {"dir": "r"}),
    "wipe-up":    ("wipe",     {"dir": "u"}),
    "wipe-down":  ("wipe",     {"dir": "d"}),
    "split":      ("split",    {"dir": "out", "orient": "horz"}),
    "split-h":    ("split",    {"dir": "out", "orient": "horz"}),
    "split-v":    ("split",    {"dir": "out", "orient": "vert"}),
    "blinds":     ("blinds",   {"dir": "horz"}),
    "blinds-h":   ("blinds",   {"dir": "horz"}),
    "blinds-v":   ("blinds",   {"dir": "vert"}),
    "checker":    ("checker",  {"dir": "horz"}),
    "checker-h":  ("checker",  {"dir": "horz"}),
    "checker-v":  ("checker",  {"dir": "vert"}),
    "dissolve":   ("dissolve", {}),
    "zoom":       ("zoom",     {"dir": "in"}),
    "zoom-in":    ("zoom",     {"dir": "in"}),
    "zoom-out":   ("zoom",     {"dir": "out"}),
    "circle":     ("circle",   {}),
    "strips":     ("strips",   {"dir": "rd"}),
    "cut":        ("cut",      {}),
    "none":       (None,       {}),
}
_TRANSITION_SPEEDS = {"slow", "med", "fast"}


def _check_slide(pres, index: int):
    n = len(pres.slides)
    if n == 0 or index < 0 or index >= n:
        return err(SLIDE_OOB, f"Slide index {index} out of range 0–{n - 1}.")
    return None


def _next_shape_id(slide) -> int:
    """Return next available shape ID for a slide."""
    ids = []
    spTree = slide.shapes._spTree
    for el in spTree.iter():
        id_val = el.get("id")
        if id_val is not None:
            try:
                ids.append(int(id_val))
            except ValueError:
                pass
    return (max(ids) + 1) if ids else 2


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def insert_image(
        slide_index: int,
        image_path: Optional[str] = None,
        image_base64: Optional[str] = None,
        left: float = 1.0,
        top: float = 1.0,
        width: Optional[float] = None,
        height: Optional[float] = None,
        keep_aspect_ratio: bool = True,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Insert an image onto a slide from a file path or base64 data.

        If only width or only height is given the other dimension is scaled
        proportionally (keep_aspect_ratio=True). If neither is given the image
        is inserted at its natural size.

        Args:
            slide_index: 0-based slide index.
            image_path: Absolute path to an image file (PNG, JPG, GIF, BMP, etc.).
            image_base64: Base64-encoded image data (alternative to image_path).
            left/top: Insertion position in inches.
            width/height: Optional target size in inches.
            keep_aspect_ratio: When True and only one dimension is provided,
                               scale the other proportionally.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not image_path and not image_base64:
            return err(INVALID_PARAM, "Provide either image_path or image_base64.")

        @contextlib.contextmanager
        def _source():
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
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                with _source() as src:
                    kwargs: dict = {"left": Inches(left), "top": Inches(top)}
                    if width and height:
                        kwargs["width"]  = Inches(width)
                        kwargs["height"] = Inches(height)
                    elif width:
                        kwargs["width"] = Inches(width)
                        # height auto-scales
                    elif height:
                        kwargs["height"] = Inches(height)
                        # width auto-scales
                    pic = slide.shapes.add_picture(src, **kwargs)
                shape_index = len(slide.shapes) - 1
            return ok({
                "slide_index":   slide_index,
                "shape_index":   shape_index,
                "width_inches":  round(pic.width  / 914400, 3),
                "height_inches": round(pic.height / 914400, 3),
            })
        except FileNotFoundError as e2:
            return err(IO_ERROR, str(e2))
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def insert_video(
        slide_index: int,
        video_path: str,
        left: float = 1.0,
        top: float = 1.5,
        width: float = 8.0,
        height: float = 4.5,
        poster_frame_path: Optional[str] = None,
        mime_type: Optional[str] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Embed a video file on a slide.

        The video is embedded (not linked), so the .pptx file will contain a
        copy of the video.  Supported formats: MP4, MOV, AVI, WMV, MKV, WebM.
        MP4/H.264 has the widest compatibility across PowerPoint versions.

        Args:
            slide_index: 0-based slide index.
            video_path: Absolute path to the video file.
            left/top: Position in inches.
            width/height: Display size in inches (required; no auto-sizing).
            poster_frame_path: Optional image to show before the video plays.
                               If omitted, PowerPoint uses a speaker icon.
            mime_type: MIME type (e.g. 'video/mp4'). Auto-detected from
                       extension if omitted.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not os.path.exists(video_path):
            return err(IO_ERROR, f"Video file not found: {video_path}")
        ext = os.path.splitext(video_path)[1].lower()
        resolved_mime = mime_type or _VIDEO_MIME.get(ext)
        if not resolved_mime:
            return err(INVALID_PARAM,
                       f"Cannot determine MIME type for '{ext}'. "
                       f"Pass mime_type explicitly. Supported: {list(_VIDEO_MIME.values())}")
        if poster_frame_path and not os.path.exists(poster_frame_path):
            return err(IO_ERROR, f"Poster frame not found: {poster_frame_path}")
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                movie = slide.shapes.add_movie(
                    video_path,
                    Inches(left), Inches(top), Inches(width), Inches(height),
                    poster_frame_image=poster_frame_path,
                    mime_type=resolved_mime,
                )
                shape_index = len(slide.shapes) - 1
            return ok({
                "slide_index":  slide_index,
                "shape_index":  shape_index,
                "shape_name":   movie.name,
                "mime_type":    resolved_mime,
                "width_inches": width,
                "height_inches": height,
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def insert_audio(
        slide_index: int,
        audio_path: str,
        left: float = 0.3,
        top: float = 0.3,
        icon_size: float = 0.4,
        mime_type: Optional[str] = None,
        autoplay: bool = False,
        loop: bool = False,
        hide_icon: bool = False,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Embed an audio clip on a slide.

        The audio is represented by a small speaker icon (which can be hidden).
        Supported formats: MP3, WAV, M4A, AAC, OGG, FLAC, WMA.

        Args:
            slide_index: 0-based slide index.
            audio_path: Absolute path to the audio file.
            left/top: Position of the speaker icon in inches.
            icon_size: Size of the speaker icon in inches.
            mime_type: MIME type (e.g. 'audio/mpeg'). Auto-detected if omitted.
            autoplay: If True, the audio plays automatically when the slide
                      is shown (requires PowerPoint to support it).
            loop: If True, the audio loops continuously.
            hide_icon: If True, the speaker icon is sized to 0 (invisible).
                       The audio will still play based on autoplay/click settings.
            presentation_id: Target presentation; uses current if omitted.
        """
        if not os.path.exists(audio_path):
            return err(IO_ERROR, f"Audio file not found: {audio_path}")
        ext = os.path.splitext(audio_path)[1].lower()
        resolved_mime = mime_type or _AUDIO_MIME.get(ext)
        if not resolved_mime:
            return err(INVALID_PARAM,
                       f"Cannot determine MIME type for '{ext}'. "
                       f"Pass mime_type explicitly. Supported: {list(_AUDIO_MIME.values())}")

        try:
            audio_bytes = open(audio_path, "rb").read()
        except OSError as e2:
            return err(IO_ERROR, f"Cannot read audio file: {e2}")

        filename = os.path.basename(audio_path)

        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                slide = pres.slides[slide_index]
                pkg = pres.part.package

                # Embed audio via the package media mechanism (same path as video)
                audio_obj = Video.from_blob(audio_bytes, resolved_mime, filename)
                media_part = pkg.get_or_add_media_part(audio_obj)
                media_rId = slide.part.relate_to(media_part, RT.MEDIA)
                audio_rId = slide.part.relate_to(media_part, RT.AUDIO)

                shape_id = _next_shape_id(slide)
                # Use 0-size if hiding icon
                cx = 1 if hide_icon else int(Inches(icon_size))
                cy = 1 if hide_icon else int(Inches(icon_size))
                x  = int(Inches(left))
                y  = int(Inches(top))

                # Build the p:pic element with an embedded audio file reference
                pic_xml = (
                    f'<p:pic xmlns:p="{_P}" xmlns:a="{_A}" xmlns:r="{_R}">'
                    f'  <p:nvPicPr>'
                    f'    <p:cNvPr id="{shape_id}" name="{filename}"/>'
                    f'    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
                    f'    <p:nvPr>'
                    f'      <a:audioFile r:link="{audio_rId}"/>'
                    f'    </p:nvPr>'
                    f'  </p:nvPicPr>'
                    f'  <p:blipFill>'
                    f'    <a:blip/>'
                    f'    <a:stretch><a:fillRect/></a:stretch>'
                    f'  </p:blipFill>'
                    f'  <p:spPr>'
                    f'    <a:xfrm><a:off x="{x}" y="{y}"/>'
                    f'            <a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                    f'    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                    f'  </p:spPr>'
                    f'</p:pic>'
                )
                slide.shapes._spTree.append(etree.fromstring(pic_xml))

                # Add timing for autoplay / loop if requested
                if autoplay or loop:
                    _add_audio_timing(slide, shape_id, audio_rId, autoplay, loop)

                shape_index = len(slide.shapes) - 1

            return ok({
                "slide_index": slide_index,
                "shape_index": shape_index,
                "filename":    filename,
                "mime_type":   resolved_mime,
                "audio_rId":   audio_rId,
                "autoplay":    autoplay,
                "loop":        loop,
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def set_slide_transition(
        slide_index: int,
        transition: str = "fade",
        speed: str = "med",
        duration_ms: Optional[int] = None,
        advance_on_click: bool = True,
        advance_after_ms: Optional[int] = None,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Set the transition effect for a slide.

        Supported transitions:
          fade, cut, dissolve, zoom-in, zoom-out, circle,
          push / push-left / push-right / push-up / push-down,
          wipe / wipe-left / wipe-right / wipe-up / wipe-down,
          split / split-h / split-v,
          blinds / blinds-h / blinds-v,
          checker / checker-h / checker-v,
          strips, none (removes transition).

        Args:
            slide_index: 0-based slide index.
            transition: Transition name from the list above.
            speed: 'slow', 'med', or 'fast'. Ignored when duration_ms is set.
            duration_ms: Explicit transition duration in milliseconds (overrides speed).
            advance_on_click: Advance to next slide on mouse click.
            advance_after_ms: Auto-advance after this many milliseconds (None = no auto-advance).
            presentation_id: Target presentation; uses current if omitted.
        """
        transition = transition.lower()
        if transition not in _TRANSITIONS:
            return err(INVALID_PARAM,
                       f"Unknown transition '{transition}'. "
                       f"Valid: {sorted(_TRANSITIONS.keys())}")
        speed = speed.lower()
        if speed not in _TRANSITION_SPEEDS:
            return err(INVALID_PARAM,
                       f"speed must be one of {sorted(_TRANSITION_SPEEDS)}.")

        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                sld = pres.slides[slide_index]._element

                # Remove any existing <p:transition>
                old = sld.find(f"{{{_P}}}transition")
                if old is not None:
                    sld.remove(old)

                if transition == "none":
                    return ok({"slide_index": slide_index, "transition": "none",
                               "removed": True})

                # Build new <p:transition>
                trans_el = etree.SubElement(sld, f"{{{_P}}}transition")
                if duration_ms is not None:
                    trans_el.set("dur", str(int(duration_ms)))
                else:
                    trans_el.set("spd", speed)
                trans_el.set("advClick", "1" if advance_on_click else "0")
                if advance_after_ms is not None:
                    trans_el.set("advTm", str(int(advance_after_ms)))

                # Add the transition-type child element
                xml_tag, attrs = _TRANSITIONS[transition]
                if xml_tag:
                    child = etree.SubElement(trans_el, f"{{{_P}}}{xml_tag}")
                    for k, v in attrs.items():
                        child.set(k, v)

            return ok({
                "slide_index":       slide_index,
                "transition":        transition,
                "speed":             speed if duration_ms is None else None,
                "duration_ms":       duration_ms,
                "advance_on_click":  advance_on_click,
                "advance_after_ms":  advance_after_ms,
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def remove_slide_transition(
        slide_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Remove any transition effect from a slide.

        Args:
            slide_index: 0-based slide index.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            with store.mutate(presentation_id) as (pid, pres):
                e = _check_slide(pres, slide_index)
                if e:
                    return e
                sld = pres.slides[slide_index]._element
                trans = sld.find(f"{{{_P}}}transition")
                removed = trans is not None
                if removed:
                    sld.remove(trans)
            return ok({"slide_index": slide_index, "had_transition": removed})
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def get_slide_transition(
        slide_index: int,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Return the current transition settings for a slide.

        Args:
            slide_index: 0-based slide index.
            presentation_id: Target presentation; uses current if omitted.
        """
        try:
            pid, pres = store.get(presentation_id)
            e = _check_slide(pres, slide_index)
            if e:
                return e
            sld = pres.slides[slide_index]._element
            trans = sld.find(f"{{{_P}}}transition")
            if trans is None:
                return ok({"slide_index": slide_index, "has_transition": False})
            # Read the transition-type child
            t_type = "unknown"
            attrs: dict = {}
            for child in trans:
                tag = child.tag.split("}")[-1]
                t_type = tag
                attrs = dict(child.attrib)
                break
            return ok({
                "slide_index":      slide_index,
                "has_transition":   True,
                "transition_type":  t_type,
                "transition_attrs": attrs,
                "speed":            trans.get("spd"),
                "duration_ms":      trans.get("dur"),
                "advance_on_click": trans.get("advClick") != "0",
                "advance_after_ms": trans.get("advTm"),
            })
        except KeyError as e2:
            return err(NOT_FOUND, str(e2))
        except Exception as e2:
            return err(INTERNAL, str(e2))

    @app.tool()
    def list_transitions() -> dict:
        """Return all supported transition names and their categories."""
        return ok({
            "transitions": sorted(_TRANSITIONS.keys()),
            "speeds": sorted(_TRANSITION_SPEEDS),
            "count": len(_TRANSITIONS),
        })


# ── Internal helper: audio timing XML ────────────────────────────────────────

def _add_audio_timing(slide, shape_id: int, audio_rId: str,
                      autoplay: bool, loop: bool) -> None:
    """Append a <p:timing> element to the slide for audio autoplay/loop.

    This is the OOXML approach to triggering audio on slide entry rather
    than on click.  If the slide already has timing, we append to the
    existing sequence rather than replacing it.
    """
    sld = slide._element
    timing = sld.find(f"{{{_P}}}timing")
    if timing is None:
        timing = etree.SubElement(sld, f"{{{_P}}}timing")

    # Ensure tnLst > par > par > par > seq structure for the "on slide begin" trigger
    tnLst = timing.find(f"{{{_P}}}tnLst")
    if tnLst is None:
        tnLst = etree.SubElement(timing, f"{{{_P}}}tnLst")

    # Build a minimal "play audio on slide begin" animation node
    loop_attr = "indefinite" if loop else "1"
    par_xml = (
        f'<p:par xmlns:p="{_P}" xmlns:a="{_A}" xmlns:r="{_R}">'
        f'  <p:cTn id="1" dur="indefinite" restart="whenNotActive" nodeType="tmRoot">'
        f'    <p:childTnLst>'
        f'      <p:seq concurrent="1" nextAc="seek">'
        f'        <p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        f'          <p:childTnLst>'
        f'            <p:par>'
        f'              <p:cTn id="3" fill="hold">'
        f'                <p:stCondLst>'
        f'                  <p:cond delay="{0 if autoplay else "indefinite"}"/>'
        f'                </p:stCondLst>'
        f'                <p:childTnLst>'
        f'                  <p:par>'
        f'                    <p:cTn id="4" presetID="1" presetClass="mediacall"'
        f'                          presetSubtype="0" fill="hold" nodeType="clickEffect">'
        f'                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        f'                      <p:childTnLst>'
        f'                        <p:cmd type="call" cmd="playFrom(0.0)">'
        f'                          <p:cBhvr>'
        f'                            <p:cTn id="5" dur="indefinite" fill="hold"/>'
        f'                            <p:tgtEl>'
        f'                              <p:spTgt spid="{shape_id}"/>'
        f'                            </p:tgtEl>'
        f'                          </p:cBhvr>'
        f'                        </p:cmd>'
        f'                      </p:childTnLst>'
        f'                    </p:cTn>'
        f'                  </p:par>'
        f'                </p:childTnLst>'
        f'              </p:cTn>'
        f'            </p:par>'
        f'          </p:childTnLst>'
        f'        </p:cTn>'
        f'        <p:prevCondLst><p:cond evt="onPrev" delay="0">'
        f'          <p:tn/></p:cond></p:prevCondLst>'
        f'      </p:seq>'
        f'    </p:childTnLst>'
        f'  </p:cTn>'
        f'</p:par>'
    )
    tnLst.append(etree.fromstring(par_xml))
