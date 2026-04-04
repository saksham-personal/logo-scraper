"""
Data Layer — Excel exporter with images placed inside cells.
Downloads images, removes solid-color background via corner flood-fill,
auto-crops to bounding box, and anchors them within cells using TwoCellAnchor.
"""

import base64
import io

import fitz  # PyMuPDF — SVG → PNG conversion
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.styles import PatternFill, Font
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
    """Scanline flood fill — O(height) memory instead of O(pixels)."""
    pixels = img.load()
    w, h = img.size
    target_color = pixels[start_x, start_y]
    if len(target_color) == 4 and target_color[3] == 0:
        return 0

    filled = 0
    visited = set()
    # Stack contains (x, y) seed points; we expand horizontally from each
    stack = [(start_x, start_y)]

    while stack:
        sx, sy = stack.pop()
        if sy < 0 or sy >= h or (sx, sy) in visited:
            continue

        # Find leftmost pixel in this row that matches
        lx = sx
        while lx > 0 and _color_distance(pixels[lx - 1, sy], target_color) <= tolerance:
            lx -= 1

        # Find rightmost pixel in this row that matches
        rx = sx
        while rx < w - 1 and _color_distance(pixels[rx + 1, sy], target_color) <= tolerance:
            rx += 1

        # Fill the entire span and look for seeds in rows above/below
        above_seed = False
        below_seed = False

        for x in range(lx, rx + 1):
            if (x, sy) in visited:
                continue
            px = pixels[x, sy]
            if _color_distance(px, target_color) > tolerance:
                above_seed = False
                below_seed = False
                continue

            visited.add((x, sy))
            pixels[x, sy] = (px[0], px[1], px[2], 0)
            filled += 1

            # Check row above — only push a seed at span transitions
            if sy > 0:
                above_px = pixels[x, sy - 1]
                if _color_distance(above_px, target_color) <= tolerance and (x, sy - 1) not in visited:
                    if not above_seed:
                        stack.append((x, sy - 1))
                        above_seed = True
                else:
                    above_seed = False

            # Check row below
            if sy < h - 1:
                below_px = pixels[x, sy + 1]
                if _color_distance(below_px, target_color) <= tolerance and (x, sy + 1) not in visited:
                    if not below_seed:
                        stack.append((x, sy + 1))
                        below_seed = True
                else:
                    below_seed = False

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
        with fitz.open(stream=raw_bytes, filetype="svg") as doc:
            pix = doc[0].get_pixmap(matrix=fitz.Matrix(3, 3))
            return pix.tobytes("png")
    return raw_bytes


def _remove_bg_and_crop(img_bytes, do_edit=True, min_tolerance=18):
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
            if _color_distance(corner_px, dominant_color) > min_tolerance:
                continue

            # ── Only flood-fill whitish / light backgrounds
            if not _is_whitish(corner_px):
                continue

            filled = _flood_fill_transparent(img, cx, cy, min_tolerance)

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

import asyncio
import aiohttp
import time
import random
import zipfile

DOWNLOAD_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0"}


async def _download_image_async(session, url, thumb_base64=None):
    """Download image with 3 retries, fallback to thumbnail."""
    if url:
        for attempt in range(3):
            try:
                async with session.get(url, timeout=aiohttp.ClientTimeout(total=15),
                                       headers=DOWNLOAD_HEADERS) as resp:
                    resp.raise_for_status()
                    return await resp.read(), False
            except Exception:
                if attempt < 2:
                    await asyncio.sleep(random.uniform(0.25, 0.5))

    if thumb_base64 and thumb_base64.startswith("data:image"):
        try:
            b64_data = thumb_base64.split(",", 1)[1]
            return base64.b64decode(b64_data), True
        except Exception:
            pass

    return None, False


def _process_image(raw_bytes, do_edit, bg_tolerance=18):
    """CPU-bound image processing (SVG conversion, bg removal, crop)."""
    raw_bytes = _maybe_convert_svg(raw_bytes)
    PILImage.open(io.BytesIO(raw_bytes)).verify()
    return _remove_bg_and_crop(raw_bytes, do_edit=do_edit, min_tolerance=bg_tolerance)


async def _download_and_process(session, item, loop, bg_tolerance=18):
    """Download one image and process it. Returns (item, result, used_thumb)."""
    raw_bytes, used_thumb = await _download_image_async(
        session, item.get("highResUrl"), item.get("thumbSrc")
    )
    if not raw_bytes:
        return item, None, used_thumb

    try:
        # Run CPU-heavy image processing in a thread to avoid blocking the event loop
        img_buf = await loop.run_in_executor(
            None, _process_image, raw_bytes, item.get("editImage", True), bg_tolerance
        )
        return item, img_buf, used_thumb
    except Exception as e:
        return item, e, used_thumb


import os

def export_with_images(selections, filename="logos.xlsx", progress_cb=None, export_formats=None, max_workers=None, bg_tolerance=18):
    if export_formats is None:
        export_formats = ["excel"]
    if max_workers is None or int(max_workers) < 1:
        max_workers = os.cpu_count() or 12
    else:
        max_workers = int(max_workers)
    bg_tolerance = int(bg_tolerance)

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
            safe_q = re.sub(r'[^a-zA-Z0-9_]', '', query.strip().replace(' ', '_'))
            img_data['xl_name'] = f"{safe_q}_{img_counter}"
            img_counter += 1
            tasks_list.append(img_data)

    total = len(tasks_list)

    async def _run_all():
        connector = aiohttp.TCPConnector(limit=max_workers)
        async with aiohttp.ClientSession(connector=connector) as session:
            loop = asyncio.get_event_loop()
            tasks = [_download_and_process(session, item, loop, bg_tolerance) for item in tasks_list]
            results = []
            done_count = 0
            for coro in asyncio.as_completed(tasks):
                result = await coro
                done_count += 1
                item = result[0]
                query = item["query_name"]
                print(f"[DEBUG]   [{done_count}/{total}] Processed '{query}'", flush=True)
                if progress_cb:
                    progress_cb(done_count, total, query)
                results.append(result)
            return results

    print(f"[INFO] Starting async downloads ({max_workers} concurrent) | BG Tol: {bg_tolerance}...", flush=True)

    # Run the async event loop from this sync context
    try:
        loop = asyncio.get_event_loop()
        if loop.is_running():
            # We're inside an existing loop (shouldn't happen, but handle it)
            import concurrent.futures
            with concurrent.futures.ThreadPoolExecutor(1) as pool:
                results = pool.submit(lambda: asyncio.run(_run_all())).result()
        else:
            results = loop.run_until_complete(_run_all())
    except RuntimeError:
        results = asyncio.run(_run_all())

    row = 2
    image_names = []
    stats = {"success": 0, "thumb_fallback": 0, "errors": 0, "failed_queries": []}

    YELLOW_FILL = PatternFill(start_color="FFFFCC00", end_color="FFFFCC00", fill_type="solid")
    RED_FILL = PatternFill(start_color="FFFF4444", end_color="FFFF4444", fill_type="solid")
    WHITE_FONT = Font(color="FFFFFFFF", bold=True)
    
    base_path = os.path.splitext(filename)[0]
    zip_path = base_path + ".zip"
    zf = None
    if "zip" in export_formats:
        zf = zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED)
    
    for item, img_buf_or_err, used_thumb in results:
        query = item["query_name"]
        url = item.get("highResUrl", "")
        
        ws.cell(row=row, column=1, value=query)
        
        url_val = f"{url} [thumbnail fallback]" if used_thumb else url
        ws.cell(row=row, column=3, value=url_val)
        
        if isinstance(img_buf_or_err, Exception):
            ws.cell(row=row, column=2, value=f"Error: {img_buf_or_err}")
            # Red background for errors
            for col in range(1, 4):
                ws.cell(row=row, column=col).fill = RED_FILL
                ws.cell(row=row, column=col).font = WHITE_FONT
            stats["errors"] += 1
            stats["failed_queries"].append(query)
            print(f"[ERROR] Failed to process '{query}': {img_buf_or_err}", flush=True)
        elif img_buf_or_err is None:
            ws.cell(row=row, column=2, value="(download failed)")
            for col in range(1, 4):
                ws.cell(row=row, column=col).fill = RED_FILL
                ws.cell(row=row, column=col).font = WHITE_FONT
            stats["errors"] += 1
            stats["failed_queries"].append(query)
            print(f"[ERROR] Download completely failed for '{query}'", flush=True)
        else:
            # Yellow background for thumbnail fallback
            if used_thumb:
                for col in range(1, 4):
                    ws.cell(row=row, column=col).fill = YELLOW_FILL
                stats["thumb_fallback"] += 1
                print(f"[WARN] Used thumbnail fallback for '{query}'", flush=True)
            else:
                stats["success"] += 1

            if zf:
                try:
                    img_name = f"{item['xl_name']}.png"
                    img_buf_or_err.seek(0)
                    zf.writestr(img_name, img_buf_or_err.read())
                    img_buf_or_err.seek(0)
                except Exception as e:
                    print(f"[WARN] Failed to write {item['xl_name']} to ZIP: {e}")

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

    if zf:
        zf.close()

    if "excel" in export_formats:
        wb.save(filename)
        if image_names:
            wb2 = load_workbook(filename)
            ws2 = wb2.active
            for img, name in zip(ws2._images, image_names):
                img.anchor.pic.nvPicPr.cNvPr.name = name
            wb2.save(filename)

    # Print summary
    print(f"[INFO] ── Export Summary ──", flush=True)
    print(f"[INFO]   ✅ Success: {stats['success']}", flush=True)
    if stats['thumb_fallback']:
        print(f"[WARN]   ⚠️  Thumbnail fallback: {stats['thumb_fallback']}", flush=True)
    if stats['errors']:
        print(f"[ERROR]   ❌ Failed: {stats['errors']} ({', '.join(stats['failed_queries'])})", flush=True)
    print(f"[INFO] Excel export complete: {filename}", flush=True)
    return filename, stats

