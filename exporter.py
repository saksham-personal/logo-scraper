"""
Data Layer — Excel exporter with images placed inside cells.
Downloads images, removes solid-color background via corner flood-fill,
auto-crops to bounding box, and anchors them within cells using TwoCellAnchor.
"""

import base64
import io

import fitz  # PyMuPDF — SVG → PNG conversion
import requests
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image as PILImage

COL_WIDTH_CHARS = 22  # column B width in character units (~150px)
ROW_HEIGHT_PTS = 70   # row height in points (~93px)

# Color distance tolerance for flood-fill background removal
BG_TOLERANCE = 40


def _color_distance(c1, c2):
    return sum((a - b) ** 2 for a, b in zip(c1[:3], c2[:3])) ** 0.5


def _flood_fill_transparent(img, start_x, start_y, tolerance):
    pixels = img.load()
    w, h = img.size
    target_color = pixels[start_x, start_y]
    if len(target_color) == 4 and target_color[3] == 0:
        return
    visited = set()
    stack = [(start_x, start_y)]
    while stack:
        x, y = stack.pop()
        if (x, y) in visited or x < 0 or x >= w or y < 0 or y >= h:
            continue
        visited.add((x, y))
        px = pixels[x, y]
        if _color_distance(px, target_color) <= tolerance:
            pixels[x, y] = (px[0], px[1], px[2], 0)
            stack.extend([(x+1, y), (x-1, y), (x, y+1), (x, y-1)])


def _maybe_convert_svg(raw_bytes):
    """If raw_bytes is SVG, rasterise to PNG via PyMuPDF; otherwise return as-is."""
    stripped = raw_bytes.lstrip()
    if stripped.startswith(b"<svg") or stripped.startswith(b"<?xml"):
        doc = fitz.open(stream=raw_bytes, filetype="svg")
        pix = doc[0].get_pixmap(matrix=fitz.Matrix(3, 3))
        return pix.tobytes("png")
    return raw_bytes


def _remove_bg_and_crop(img_bytes):
    """
    Remove solid-color background by flood-filling from all 4 corners,
    then auto-crop to the visible bounding box.
    Original resolution is preserved — no downscaling.
    """
    img = PILImage.open(io.BytesIO(img_bytes)).convert("RGBA")
    w, h = img.size
    for cx, cy in [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1)]:
        _flood_fill_transparent(img, cx, cy, BG_TOLERANCE)
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _download_image(url, thumb_base64=None):
    """Download raw image bytes from URL. Falls back to base64 thumbnail.
    Returns (bytes, used_thumbnail: bool)."""
    if url:
        try:
            resp = requests.get(url, timeout=15, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0"
            })
            resp.raise_for_status()
            return resp.content, False
        except Exception:
            pass

    if thumb_base64 and thumb_base64.startswith("data:image"):
        try:
            b64_data = thumb_base64.split(",", 1)[1]
            return base64.b64decode(b64_data), True
        except Exception:
            pass

    return None, False


def export_with_images(selections, filename="logos.xlsx", progress_cb=None):
    """
    Build an Excel file with logo images anchored inside cells.

    selections: dict {query: [{"highResUrl": ..., "thumbSrc": ...}, ...]}
    progress_cb: optional callback(done, total, query) for UI progress
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Logos"

    # Headers
    ws["A1"] = "Company"
    ws["B1"] = "Logo"
    ws["C1"] = "Image URL"
    for cell in [ws["A1"], ws["B1"], ws["C1"]]:
        cell.font = cell.font.copy(bold=True)

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = COL_WIDTH_CHARS
    ws.column_dimensions["C"].width = 80

    row = 2
    total = sum(len(imgs) for imgs in selections.values())
    done = 0
    query_idx = 0
    image_names = []  # track desired names in insertion order

    for query, images in selections.items():
        query_idx += 1
        for img_data in images:
            done += 1
            url = img_data.get("highResUrl", "")
            thumb = img_data.get("thumbSrc", "")

            ws.cell(row=row, column=1, value=query)

            msg = f"  [{done}/{total}] Downloading & processing '{query}'..."
            print(msg, flush=True)
            if progress_cb:
                progress_cb(done, total, query)

            raw_bytes, used_thumbnail = _download_image(url, thumb)

            url_cell_value = url
            if used_thumbnail:
                url_cell_value = f"{url} [thumbnail fallback — high-res URL failed]"
            ws.cell(row=row, column=3, value=url_cell_value)

            if raw_bytes:
                try:
                    # Convert SVG → PNG if needed
                    raw_bytes = _maybe_convert_svg(raw_bytes)

                    # Validate that it's actually an image
                    PILImage.open(io.BytesIO(raw_bytes)).verify()

                    img_buf = _remove_bg_and_crop(raw_bytes)

                    xl_img = XlImage(img_buf)
                    image_names.append(f"Image_{query_idx}")

                    # TwoCellAnchor: locks image between cell boundaries
                    anchor = TwoCellAnchor(
                        editAs="oneCell",
                        _from=AnchorMarker(
                            col=1, colOff=pixels_to_EMU(5),
                            row=row - 1, rowOff=pixels_to_EMU(5),
                        ),
                        to=AnchorMarker(
                            col=2, colOff=pixels_to_EMU(-5),
                            row=row, rowOff=pixels_to_EMU(-5),
                        ),
                    )
                    xl_img.anchor = anchor
                    ws.add_image(xl_img)
                    ws.row_dimensions[row].height = ROW_HEIGHT_PTS
                except Exception as e:
                    ws.cell(row=row, column=2, value=f"Error: {e}")
            else:
                ws.cell(row=row, column=2, value="(download failed)")

            row += 1

    wb.save(filename)

    # Step 2: reload to access DrawingML XML and rename images in Selection Pane
    if image_names:
        wb2 = load_workbook(filename)
        ws2 = wb2.active
        for img, name in zip(ws2._images, image_names):
            img.anchor.pic.nvPicPr.cNvPr.name = name
        wb2.save(filename)

    print(f"Excel saved: {filename}", flush=True)
    return filename
