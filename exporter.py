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
ALPHA_CROP_THRESHOLD = 10


def _color_distance(c1, c2):
    return sum((a - b) ** 2 for a, b in zip(c1[:3], c2[:3])) ** 0.5


def _is_whitish(color):
    """Check if color is transparent or close to white/light gray."""
    if len(color) == 4 and color[3] < 20: 
        return True
    return all(c > 220 for c in color[:3])


def _flood_fill_transparent(img, start_x, start_y, tolerance):
    pixels = img.load()
    w, h = img.size
    target_color = pixels[start_x, start_y]
    if len(target_color) == 4 and target_color[3] == 0:
        return 0
    visited = set()
    stack = [(start_x, start_y)]
    filled = 0
    while stack:
        x, y = stack.pop()
        if (x, y) in visited or x < 0 or x >= w or y < 0 or y >= h:
            continue
        visited.add((x, y))
        px = pixels[x, y]
        if _color_distance(px, target_color) <= tolerance:
            pixels[x, y] = (px[0], px[1], px[2], 0)
            filled += 1
            stack.extend([(x+1, y), (x-1, y), (x, y+1), (x, y-1)])
    return filled


def _sample_dominant_edge_color(img):
    """
    Sample pixels along all 4 edges and find the dominant color group.
    Returns the dominant color and what fraction of edge pixels match it.
    This tells us what the "real" background color is, regardless of corners.
    """
    w, h = img.size
    pixels = img.load()
    edge_pixels = []

    # Top and bottom rows
    for x in range(w):
        edge_pixels.append(pixels[x, 0])
        edge_pixels.append(pixels[x, h - 1])
    # Left and right columns (skip corners to avoid double-counting)
    for y in range(1, h - 1):
        edge_pixels.append(pixels[0, y])
        edge_pixels.append(pixels[w - 1, y])

    if not edge_pixels:
        return None, 0.0

    # Group edge pixels by similarity — find the largest cluster
    # Use a simple approach: pick each unique-ish color, count how many are close
    best_color = edge_pixels[0]
    best_count = 0

    # Sample up to 20 candidates to avoid O(n²) on huge images
    step = max(1, len(edge_pixels) // 20)
    candidates = edge_pixels[::step]

    for candidate in candidates:
        count = sum(1 for px in edge_pixels if _color_distance(px, candidate) <= BG_TOLERANCE)
        if count > best_count:
            best_count = count
            best_color = candidate

    fraction = best_count / len(edge_pixels)
    return best_color, fraction


import re
def _inline_svg_css(svg_bytes):
    try:
        text = svg_bytes.decode('utf-8')
        style_match = re.search(r'<style[^>]*>(.*?)</style>', text, re.DOTALL | re.IGNORECASE)
        if style_match:
            css = style_match.group(1)
            rules = re.findall(r'\.(cls-\d+|st\d+|[a-zA-Z0-9_\-]+)\s*\{\s*fill\s*:\s*([^;\}]+)', css)
            for cls_name, fill_val in rules:
                text = text.replace(f'class="{cls_name}"', f'fill="{fill_val.strip()}"')
            return text.encode('utf-8')
    except Exception:
        pass
    return svg_bytes


def _maybe_convert_svg(raw_bytes):
    """If raw_bytes is SVG, rasterise to PNG via PyMuPDF; otherwise return as-is."""
    stripped = raw_bytes.lstrip()
    if stripped.startswith(b"<svg") or stripped.startswith(b"<?xml"):
        raw_bytes = _inline_svg_css(raw_bytes)
        doc = fitz.open(stream=raw_bytes, filetype="svg")
        pix = doc[0].get_pixmap(matrix=fitz.Matrix(3, 3))
        return pix.tobytes("png")
    return raw_bytes


def _remove_bg_and_crop(img_bytes, do_edit=True):
    if not do_edit:
        # No processing — return the raw downloaded image as-is
        buf = io.BytesIO(img_bytes)
        buf.seek(0)
        return buf

    img = PILImage.open(io.BytesIO(img_bytes)).convert("RGBA")
    w, h = img.size
    pixels = img.load()
    total_pixels = w * h

    # ── Step 1: Find dominant edge color via perimeter consensus ──────────
    dominant_color, edge_fraction = _sample_dominant_edge_color(img)

    # Only proceed if at least 40% of the border shares a similar color
    # (otherwise the image likely has no uniform background)
    if dominant_color and edge_fraction >= 0.40:
        corners = [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1)]

        for cx, cy in corners:
            corner_px = pixels[cx, cy]

            # ── Safety check: does this corner match the dominant bg color?
            # If not, the logo is probably touching this corner — skip it!
            if _color_distance(corner_px, dominant_color) > BG_TOLERANCE:
                continue

            # ── Only flood-fill whitish / light backgrounds
            if not _is_whitish(corner_px):
                continue

            filled = _flood_fill_transparent(img, cx, cy, BG_TOLERANCE)

            # ── Sanity check: if we just erased > 85% of the image,
            # something went wrong (the logo IS the background color).
            # This is a rare edge case but worth guarding against.
            if filled > total_pixels * 0.85:
                # Undo by reloading — this corner was bad
                img = PILImage.open(io.BytesIO(img_bytes)).convert("RGBA")
                pixels = img.load()
                break

    # ── Step 2: Alpha-threshold crop ──────────────────────────────────────
    alpha = img.split()[-1]
    mask = alpha.point(lambda p: 255 if p > ALPHA_CROP_THRESHOLD else 0)
    bbox = mask.getbbox()
    if bbox and (bbox[2]-bbox[0]) > 5 and (bbox[3]-bbox[1]) > 5:
        img = img.crop(bbox)

    # ── Step 3: Save as transparent PNG (no white composite) ──────────────
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf



import time
import random

def _download_image(url, thumb_base64=None):
    if url:
        for attempt in range(3):
            try:
                resp = requests.get(url, timeout=15, headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0"
                })
                resp.raise_for_status()
                return resp.content, False
            except Exception:
                if attempt < 2:
                    time.sleep(random.uniform(0.25, 0.5))

    if thumb_base64 and thumb_base64.startswith("data:image"):
        try:
            b64_data = thumb_base64.split(",", 1)[1]
            return base64.b64decode(b64_data), True
        except Exception:
            pass

    return None, False




import concurrent.futures
import os

def export_with_images(selections, filename="logos.xlsx", progress_cb=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Logos"

    ws["A1"] = "Company"
    ws["B1"] = "Logo"
    ws["C1"] = "Image URL"
    for cell in [ws["A1"], ws["B1"], ws["C1"]]:
        cell.font = cell.font.copy(bold=True)

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = COL_WIDTH_CHARS
    ws.column_dimensions["C"].width = 80

    tasks_list = []
    for query, images in selections.items():
        img_counter = 1
        for img_data in images:
            img_data['query_name'] = query
            # Rename label as {QUERY}_{No} 
            safe_q = re.sub(r'[^a-zA-Z0-9_]', '', query.strip().replace(' ', '_'))
            img_data['xl_name'] = f"{safe_q}_{img_counter}"
            img_counter += 1
            tasks_list.append(img_data)

    total = len(tasks_list)
    done_count = 0

    def process_item(item):
        raw_bytes, used_thumb = _download_image(item.get("highResUrl"), item.get("thumbSrc"))
        if not raw_bytes:
            return item, None, used_thumb
            
        try:
            raw_bytes = _maybe_convert_svg(raw_bytes)
            PILImage.open(io.BytesIO(raw_bytes)).verify()
            img_buf = _remove_bg_and_crop(raw_bytes, do_edit=item.get("editImage", True))
            return item, img_buf, used_thumb
        except Exception as e:
            return item, e, used_thumb

    results = []
    max_workers = os.cpu_count() or 4
    
    print(f"[INFO] Starting {max_workers} concurrent download threads...", flush=True)
    with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
        for item, img_buf_or_err, used_thumb in executor.map(process_item, tasks_list):
            done_count += 1
            query = item["query_name"]
            msg = f"[DEBUG]   [{done_count}/{total}] Processed '{query}'"
            print(msg, flush=True)
            if progress_cb:
                progress_cb(done_count, total, query)
                
            results.append((item, img_buf_or_err, used_thumb))

    row = 2
    image_names = []
    
    for item, img_buf_or_err, used_thumb in results:
        query = item["query_name"]
        url = item.get("highResUrl", "")
        
        ws.cell(row=row, column=1, value=query)
        
        url_val = f"{url} [thumbnail fallback]" if used_thumb else url
        ws.cell(row=row, column=3, value=url_val)
        
        if isinstance(img_buf_or_err, Exception):
            ws.cell(row=row, column=2, value=f"Error: {img_buf_or_err}")
        elif img_buf_or_err is None:
            ws.cell(row=row, column=2, value="(download failed)")
        else:
            xl_img = XlImage(img_buf_or_err)
            image_names.append(item["xl_name"])
            
            # Aspect ratio check
            w, h = xl_img.width, xl_img.height
            aspect = w / h if (w > 0 and h > 0) else 1
            
            # Constrain to 140px width to fit Column B (150px)
            target_w = 140
            target_h = target_w / aspect
            
            # Vertical cap at 200px so row heights aren't absurd
            if target_h > 200:
                target_h = 200
                target_w = target_h * aspect

            xl_img.width = target_w
            xl_img.height = target_h
            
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
            
            # Row height (pts = px * 0.75) + 10px pad
            ws.row_dimensions[row].height = (target_h + 10) * 0.75
            
        row += 1

    wb.save(filename)

    if image_names:
        wb2 = load_workbook(filename)
        ws2 = wb2.active
        for img, name in zip(ws2._images, image_names):
            img.anchor.pic.nvPicPr.cNvPr.name = name
        wb2.save(filename)

    print(f"[INFO] Excel export complete: {filename}", flush=True)
    return filename

