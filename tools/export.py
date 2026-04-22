# -*- coding: utf-8 -*-
"""Export tools: slide thumbnail (PNG) and full-presentation PDF.

PDF export uses LibreOffice (soffice) if available; PNG thumbnails use
python-pptx + Pillow to render slide XML into a rough raster image, or
fall back to exporting a one-slide PPTX and converting via soffice.
"""
import os
import subprocess
import tempfile
from typing import Optional
from mcp.server.fastmcp import FastMCP
from pptx import Presentation as _Presentation
from utils import PresentationStore, ok, err, NOT_FOUND, SLIDE_OOB, IO_ERROR, UNSUPPORTED, INTERNAL


def _soffice_available() -> bool:
    for cmd in ["soffice", "libreoffice"]:
        try:
            subprocess.run([cmd, "--version"], capture_output=True, timeout=5)
            return True
        except (FileNotFoundError, subprocess.TimeoutExpired):
            pass
    return False


def _export_pdf_via_soffice(pptx_path: str, output_dir: str) -> str:
    """Run soffice to convert pptx -> pdf."""
    for cmd in ["soffice", "libreoffice"]:
        try:
            result = subprocess.run(
                [cmd, "--headless", "--convert-to", "pdf",
                 "--outdir", output_dir, pptx_path],
                capture_output=True, text=True, timeout=60
            )
            if result.returncode == 0:
                base = os.path.splitext(os.path.basename(pptx_path))[0]
                return os.path.join(output_dir, base + ".pdf")
        except (FileNotFoundError, subprocess.TimeoutExpired):
            pass
    raise RuntimeError("LibreOffice (soffice) not available for PDF export.")


def register(app: FastMCP, store: PresentationStore) -> None:

    @app.tool()
    def export_to_pdf(
        output_path: str,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Export the presentation to a PDF file using LibreOffice.

        LibreOffice (soffice) must be installed. On macOS install via Homebrew:
            brew install --cask libreoffice

        Args:
            output_path: Destination path for the PDF file (must end in .pdf).
            presentation_id: Target presentation; uses current if omitted.
        """
        if not output_path.endswith(".pdf"):
            return err(IO_ERROR, "output_path must end in .pdf")
        if not _soffice_available():
            return err(UNSUPPORTED,
                       "LibreOffice not found. Install it to enable PDF export. "
                       "macOS: brew install --cask libreoffice")
        try:
            pid, pres = store.get(presentation_id)
        except KeyError as e:
            return err(NOT_FOUND, str(e))

        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pptx = os.path.join(tmpdir, f"{pid}.pptx")
                pres.save(tmp_pptx)
                out_dir = os.path.dirname(os.path.abspath(output_path))
                os.makedirs(out_dir, exist_ok=True)
                pdf_path = _export_pdf_via_soffice(tmp_pptx, out_dir)
                # Rename to requested output_path if different
                if os.path.abspath(pdf_path) != os.path.abspath(output_path):
                    os.replace(pdf_path, output_path)
            return ok({"pdf_path": output_path})
        except RuntimeError as e:
            return err(UNSUPPORTED, str(e))
        except Exception as e:
            return err(IO_ERROR, str(e))

    @app.tool()
    def export_slide_thumbnail(
        slide_index: int,
        output_path: str,
        width_px: int = 1280,
        presentation_id: Optional[str] = None,
    ) -> dict:
        """Export a single slide as a PNG thumbnail via LibreOffice.

        Args:
            slide_index: 0-based slide index.
            output_path: Destination PNG file path.
            width_px: Desired output width in pixels (height is proportional).
            presentation_id: Target presentation; uses current if omitted.
        """
        if not output_path.endswith(".png"):
            return err(IO_ERROR, "output_path must end in .png")
        if not _soffice_available():
            return err(UNSUPPORTED,
                       "LibreOffice not found. Install it for thumbnail export. "
                       "macOS: brew install --cask libreoffice")
        try:
            pid, pres = store.get(presentation_id)
        except KeyError as e:
            return err(NOT_FOUND, str(e))

        n = len(pres.slides)
        if slide_index < 0 or slide_index >= n:
            return err(SLIDE_OOB, f"Slide index {slide_index} out of range 0–{n - 1}.")

        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                # Save a single-slide copy
                from pptx import Presentation as PPT
                import copy
                single = PPT()
                single.slide_width = pres.slide_width
                single.slide_height = pres.slide_height
                src_slide = pres.slides[slide_index]
                layout = src_slide.slide_layout
                new_slide = single.slides.add_slide(layout)
                new_slide.shapes._spTree[:] = []
                for elem in src_slide.shapes._spTree:
                    new_slide.shapes._spTree.append(copy.deepcopy(elem))
                tmp_pptx = os.path.join(tmpdir, "slide.pptx")
                single.save(tmp_pptx)

                # Convert to PNG via soffice
                for cmd in ["soffice", "libreoffice"]:
                    try:
                        result = subprocess.run(
                            [cmd, "--headless", "--convert-to", "png",
                             "--outdir", tmpdir, tmp_pptx],
                            capture_output=True, text=True, timeout=60
                        )
                        if result.returncode == 0:
                            png_src = os.path.join(tmpdir, "slide.png")
                            if os.path.exists(png_src):
                                os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
                                # Optionally resize
                                try:
                                    from PIL import Image
                                    img = Image.open(png_src)
                                    ratio = width_px / img.width
                                    new_size = (width_px, int(img.height * ratio))
                                    img = img.resize(new_size, Image.LANCZOS)
                                    img.save(output_path)
                                except ImportError:
                                    import shutil
                                    shutil.copy(png_src, output_path)
                                return ok({"png_path": output_path, "slide_index": slide_index})
                    except (FileNotFoundError, subprocess.TimeoutExpired):
                        pass
                return err(UNSUPPORTED, "PNG conversion failed. Check LibreOffice installation.")
        except Exception as e:
            return err(IO_ERROR, str(e))
