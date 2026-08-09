"""PPTX → PDF → per-slide PNG render pipeline.

Render pipeline:
    1. Try a warm `unoserver` daemon at 127.0.0.1:2003 (env override
       SDDC_PPT_UNOSERVER_PORT). Fast path: <1s per render.
    2. Fall back to `libreoffice --headless --convert-to pdf` with an
       isolated UserInstallation profile (avoids lock collisions on
       concurrent renders).
    3. `pdftoppm -png -r 150` per page, atomic rename.

This module never spawns unoserver - it only probes for one. The
standalone fallback UI uses these renders for thumbnail previews; the
Office.js taskpane gets per-slide PNGs from PowerPoint via
`Slide.getImageAsBase64()` (PowerPointApi 1.8) and doesn't need this.
"""

from __future__ import annotations

import logging
import os
import shutil
import socket
import subprocess
import tempfile
import uuid
from collections.abc import Callable
from pathlib import Path

logger = logging.getLogger(__name__)

UNOSERVER_HOST = "127.0.0.1"
UNOSERVER_PORT_ENV = "SDDC_PPT_UNOSERVER_PORT"
UNOSERVER_DEFAULT_PORT = 2003
LIBREOFFICE_TIMEOUT_S = 60
PDFTOPPM_TIMEOUT_S = 60
PNG_DPI = 150  # plan §P3: previews don't need 300dpi


ProgressCb = Callable[[int, int], None]  # (page_idx_0based, total_pages)

FALLBACK_SIZE = (1280, 720)  # 16:9


def render_fallback_png(
    png_path: Path, *, title: str, lines: list[str], bg_hex: str = "1B1B1F", accent_hex: str = "1F4E79"
) -> Path:
    """Draw a lightweight title+body PNG with Pillow (no LibreOffice needed).

    Used when neither unoserver nor libreoffice is available, so the UI still
    gets a thumbnail. Pillow is already a dependency (icon generation).
    """
    from PIL import Image, ImageDraw

    png_path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", FALLBACK_SIZE, f"#{bg_hex.lstrip('#')}")
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, 18, FALLBACK_SIZE[1]], fill=f"#{accent_hex.lstrip('#')}")  # accent rail
    margin = 70
    draw.text((margin, 80), title[:80], fill="#FFFFFF")
    y = 190
    for line in lines[:8]:
        draw.text((margin, y), f"- {line[:90]}", fill="#D8D8DC")
        y += 46
    draw.text((margin, FALLBACK_SIZE[1] - 60), "(text preview - LibreOffice not available)", fill="#7A7A82")
    tmp = png_path.with_suffix(".tmp.png")
    img.save(tmp, "PNG")
    os.replace(tmp, png_path)
    return png_path


def unoserver_endpoint() -> tuple[str, int] | None:
    """Return `(host, port)` of a reachable unoserver daemon, else None."""
    port_env = os.environ.get(UNOSERVER_PORT_ENV, str(UNOSERVER_DEFAULT_PORT))
    try:
        port = int(port_env)
    except ValueError:
        return None
    try:
        with socket.create_connection((UNOSERVER_HOST, port), timeout=0.2):
            return (UNOSERVER_HOST, port)
    except TimeoutError, OSError:
        return None


def pptx_to_pdf(pptx_path: Path, out_dir: Path) -> Path:
    """Convert PPTX → PDF, preferring warm unoserver, falling back to subprocess."""
    out_dir.mkdir(parents=True, exist_ok=True)
    dest_pdf = out_dir / (pptx_path.stem + ".pdf")

    endpoint = unoserver_endpoint()
    if endpoint is not None:
        host, port = endpoint
        try:
            subprocess.run(
                [
                    "unoconvert",
                    "--host",
                    host,
                    "--port",
                    str(port),
                    "--convert-to",
                    "pdf",
                    str(pptx_path),
                    str(dest_pdf),
                ],
                capture_output=True,
                text=True,
                timeout=LIBREOFFICE_TIMEOUT_S,
                check=True,
            )
            if dest_pdf.exists():
                return dest_pdf
        except (subprocess.CalledProcessError, subprocess.TimeoutExpired, FileNotFoundError) as exc:
            logger.debug("unoserver path failed (%s); falling back to subprocess", exc)

    # Subprocess fallback. Each invocation gets its OWN UserInstallation
    # profile dir so two concurrent libreoffice processes don't fight
    # over the lock and silently kill one another.
    user_dir = Path(tempfile.gettempdir()) / f"lo_user_{uuid.uuid4().hex[:12]}"
    user_dir.mkdir(parents=True, exist_ok=True)
    user_install_uri = "file://" + str(user_dir)
    try:
        result = subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--norestore",
                "--nolockcheck",
                "--nologo",
                "-env:UserInstallation=" + user_install_uri,
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_dir),
                str(pptx_path),
            ],
            capture_output=True,
            text=True,
            timeout=LIBREOFFICE_TIMEOUT_S,
        )
        if result.returncode != 0:
            tail = (result.stderr or result.stdout or "").strip()
            raise RuntimeError(
                f"LibreOffice conversion failed (rc={result.returncode}): {tail[:500] or 'process killed (no output)'}"
            )
        # LibreOffice names the output after the input stem, so target that
        # exact file. Globbing *.pdf would pick the wrong PDF when several
        # slides render concurrently into the same shared out_dir.
        if not dest_pdf.exists():
            raise RuntimeError("LibreOffice produced no PDF output")
        return dest_pdf
    finally:
        shutil.rmtree(user_dir, ignore_errors=True)


def pdf_page_count(pdf_path: Path) -> int:
    """Return the number of pages in a PDF using `pdfinfo`."""
    result = subprocess.run(
        ["pdfinfo", str(pdf_path)],
        capture_output=True,
        text=True,
        check=True,
        timeout=15,
    )
    for line in result.stdout.splitlines():
        if line.startswith("Pages:"):
            return int(line.split(":", 1)[1].strip())
    raise RuntimeError("pdfinfo did not report page count")


def _render_one_page(pdf_path: Path, page_num: int, dest_png: Path) -> None:
    """Render `page_num` of `pdf_path` to `dest_png` via pdftoppm, atomic."""
    tmp_prefix = dest_png.with_suffix(f".{uuid.uuid4().hex[:12]}.tmp")
    subprocess.run(
        [
            "pdftoppm",
            "-png",
            "-r",
            str(PNG_DPI),
            "-f",
            str(page_num),
            "-l",
            str(page_num),
            "-singlefile",
            str(pdf_path),
            str(tmp_prefix),
        ],
        capture_output=True,
        text=True,
        timeout=PDFTOPPM_TIMEOUT_S,
        check=True,
    )
    candidates = [tmp_prefix.with_suffix(".png"), Path(str(tmp_prefix) + ".png")]
    tmp_png = next((c for c in candidates if c.exists()), None)
    if tmp_png is None:
        raise RuntimeError(f"pdftoppm produced no PNG for page {page_num}")
    tmp_png.replace(dest_png)


def pptx_to_pngs(pptx_path: Path, output_dir: Path, progress_cb: ProgressCb | None = None) -> int:
    """Render each slide of `pptx_path` to `output_dir/slide_NNN.png`. Returns count.

    Slide 1 first so the standalone UI can show something quickly; the rest
    follow in order. `progress_cb(0-based-page-idx, total)` fires after each
    PNG lands on disk via atomic rename.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.gettempdir()) / f"sddc_ppt_render_{uuid.uuid4().hex[:8]}"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    try:
        pdf_path = pptx_to_pdf(pptx_path, tmp_dir)
        shutil.copy2(str(pdf_path), str(output_dir / "deck.pdf"))
        total = pdf_page_count(pdf_path)
        if total == 0:
            raise RuntimeError("PDF reports zero pages")

        def _render(idx_1based: int) -> None:
            dest = output_dir / f"slide_{idx_1based:03d}.png"
            _render_one_page(pdf_path, idx_1based, dest)
            if progress_cb is not None:
                try:
                    progress_cb(idx_1based - 1, total)
                except Exception:  # never let cb crash the render
                    logger.debug("progress_cb raised", exc_info=True)

        _render(1)
        for n in range(2, total + 1):
            _render(n)
        return total
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
