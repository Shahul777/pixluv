import hashlib
import json
import logging
import shutil
import zipfile
import tempfile
import zipfile
import fitz
from PIL import Image, ImageOps
import math
import os
import queue
import re
import threading
import time
from pathlib import Path
import tempfile
from natsort import natsorted
from flask import Blueprint, Response, jsonify, request , send_file
from concurrent.futures import ThreadPoolExecutor, as_completed
from db import get_setting, set_setting, log_activity
from flipkart_orders import REPORT_FILENAME as FLIPKART_REPORT_FILENAME
from flipkart_orders import read_report_entries as read_flipkart_report
import uuid

# --- Import image-placement engine from imageplacer.py ---
from imageplacer import (LAYOUTS, SUPPORTED_EXTENSIONS, generate_pdf,generate_poster_pdf,prepare_preview,PAGE_W,PAGE_H,lower_thread_priority,_open_image,_flatten_alpha)

polaroid_bp = Blueprint("polaroid", __name__)
log = logging.getLogger("polaroid")
# --- Progress infrastructure (same pattern as Module 1 in app.py) ---
_pq: dict[str, queue.Queue] = {}
_pq_lock = threading.Lock()
# --- Preview handshake infrastructure -------------------------
# Per-task: preview images stored temporarily, and a threading.
# that the background thread waits on while the user adjusts th
_preview_data: dict[str, dict] = {}  # task_id -> {images, even
_preview_lock = threading.Lock()
_preview_tmp_dirs: dict[str, str] = {}  # task_id -> temp dir pa
SETTING_BASE_FOLDER = "polaroid_base_folder"
_pdf_executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix="pdf-gen", initializer=lower_thread_priority)

_preview_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="pv-prep")
# Variant regex: ends with -3x2 or -3x3 (case-insensitive)
_VARIANT_SUFFIX_RE = re.compile(r"-(3x[23]|4x[46]|5x7|magnet|poster)\s*$", re.IGNORECASE)

# Ship-folder pattern: contains "ship" and "image" (flexible date formats)
_SHIP_FOLDER_RE = re.compile(r"ship.*image", re.IGNORECASE)

# Special multi-set indicators in folder name
_SPECIAL_RE = re.compile(r"(q\d+|set\d+)", re.IGNORECASE)

# Four-digit order-id extractor from folder name
_ORDER_ID_RE = re.compile(r"-(\d{4})(?:-|$)")

# Layout keys mapped by variant shorthand
_VARIANT_TO_LAYOUT = {
    "4x3": "4x3_polaroid_18",
    "3x2": "3x2_polaroid_36",
    "3x3": "3x3_square_24",
    "4x6": "4x6_frame_9",
    "4x4": "4x4_square_12",
    "5x7": "5x7_frame_4",
    "magnet": "magnet_18",
    "poster": "poster_4x6",
}

_UPS = {
    "4x3": 18,
    "3x2": 36,
    "3x3": 24,
    "4x6": 9,
    "4x4": 12,
    "5x7": 4,
    "magnet": 18,
    "poster": 100
}
_SKIP_VARIANTS = {"4x6"}

import random

def _crop_to_2x3(img: Image.Image) -> Image.Image:
    """Crop image to 2:3 aspect ratio (portrait) from center."""
    w, h = img.size
    target_ratio = 2 / 3
    current_ratio = w / h
    if current_ratio > target_ratio:
        # Too wide - crop sides
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        img = img.crop((left, 0, left + new_w, h))
    elif current_ratio < target_ratio:
        # Too tall - crop top/bottom
        new_h = int(w / target_ratio)
        top = (h - new_h) // 2
        img = img.crop((0, top, w, top + new_h))
    return img

def generate_poster_collages(image_paths: list[str], output_dir: Path,
                             folder_name: str) -> list[str]:

    OUTPUT_SIZE = 1024
    output_files: list[str] = []

    # Load and crop all images to 2:3
    thumbs: list[Image.Image] = []
    for p in image_paths:
        try:
            img = Image.open(p)
            img = img.convert("RGB")
            img = _crop_to_2x3(img)
            thumbs.append(img)
        except Exception:
            continue

    if not thumbs:
        return output_files

    num = len(thumbs)

    # --- Style 1: Tight grid (no gaps) ---
    cols1, rows1 = 9, 6
    cell_w1 = OUTPUT_SIZE / cols1
    cell_h1 = OUTPUT_SIZE / rows1
    canvas1 = Image.new("RGB", (OUTPUT_SIZE, OUTPUT_SIZE), (255, 255, 255))
    for i, thumb in enumerate(thumbs[:cols1 * rows1]):
        row, col = divmod(i, cols1)
        resized = thumb.resize((int(cell_w1), int(cell_h1)), Image.LANCZOS)
        canvas1.paste(resized, (int(col * cell_w1), int(row * cell_h1)))
    out1 = str(output_dir / f"{folder_name}-collage-grid.jpg")
    canvas1.save(out1, "JPEG", quality=92)
    output_files.append(out1)

    # --- Style 2: Spaced grid (with gaps) ---
    cols2, rows2 = 9, 6
    gap = 3
    avail_w = OUTPUT_SIZE - (cols2 + 1) * gap
    avail_h = OUTPUT_SIZE - (rows2 + 1) * gap
    cell_w2 = avail_w / cols2
    cell_h2 = avail_h / rows2
    canvas2 = Image.new("RGB", (OUTPUT_SIZE, OUTPUT_SIZE), (30, 30, 30))
    for i, thumb in enumerate(thumbs[:cols2 * rows2]):
        row, col = divmod(i, cols2)
        resized = thumb.resize((int(cell_w2), int(cell_h2)), Image.LANCZOS)
        x = int(gap + col * (cell_w2 + gap))
        y = int(gap + row * (cell_h2 + gap))
        canvas2.paste(resized, (x, y))
    out2 = str(output_dir / f"{folder_name}-collage-spaced.jpg")
    canvas2.save(out2, "JPEG", quality=92)
    output_files.append(out2)

    # --- Style 3: Scattered overlap ---
    canvas3 = Image.new("RGB", (OUTPUT_SIZE, OUTPUT_SIZE), (240, 240, 240))
    # Each image is roughly 140x210 (2:3), placed with random offset/rotation
    scatter_w, scatter_h = 140, 210
    # Shuffle order for natural overlap
    indices = list(range(num))
    random.shuffle(indices)
    # Place images in a rough grid with random jitter and slight rotation
    approx_cols = 8
    approx_rows = math.ceil(num / approx_cols)
    spacing_x = (OUTPUT_SIZE - scatter_w) / max(approx_cols - 1, 1)
    spacing_y = (OUTPUT_SIZE - scatter_h) / max(approx_rows - 1, 1)

    for seq, idx in enumerate(indices):
        if idx >= num:
            continue
        thumb = thumbs[idx]
        resized = thumb.resize((scatter_w, scatter_h), Image.LANCZOS)
        # Random rotation ±5 degrees
        angle = random.uniform(-5, 5)
        rotated = resized.rotate(angle, expand=True, fillcolor=(240, 240, 240))
        # Grid position with jitter
        grid_row, grid_col = divmod(seq, approx_cols)
        base_x = int(grid_col * spacing_x)
        base_y = int(grid_row * spacing_y)
        jitter_x = random.randint(-15, 15)
        jitter_y = random.randint(-15, 15)
        x = max(0, min(OUTPUT_SIZE - rotated.width, base_x + jitter_x))
        y = max(0, min(OUTPUT_SIZE - rotated.height, base_y + jitter_y))
        canvas3.paste(rotated, (x, y))
    out3 = str(output_dir / f"{folder_name}-collage-scatter.jpg")
    canvas3.save(out3, "JPEG", quality=92)
    output_files.append(out3)

    return output_files
def _new_q(task_id: str) -> queue.Queue:
    q: queue.Queue = queue.Queue()
    with _pq_lock:
        _pq[task_id] = q
    return q

def _get_q(task_id: str) -> queue.Queue | None:
    with _pq_lock:
        return _pq.get(task_id)

def _del_q(task_id: str):
    with _pq_lock:
        _pq.pop(task_id, None)

def _emit(q: queue.Queue, **kw):
    q.put(kw)

def _detect_variant(folder_name: str) -> str:
    """Return '3x2', '3x3', or '4x3' based on folder name suffix."""
    m = _VARIANT_SUFFIX_RE.search(folder_name)
    if m:
        return m.group(1).lower()
    return "4x3"

def _extract_order_id(folder_name: str) -> str | None:
    m = _ORDER_ID_RE.search(folder_name)
    return m.group(1) if m else None

def _is_special(folder_name: str) -> bool:
    """True if folder name contains q1, q2, set1, set2 etc."""
    return bool(_SPECIAL_RE.search(folder_name))
def _extract_pdf_images(pdf_path: Path, dest_dir: Path) -> list[Path]:
    """Extract images embedded in a PDF into dest_dir. If a page has no
    embedded images, render the whole page as a 300dpi PNG instead.
    Output filenames are deterministic so re-runs are idempotent."""
    out: list[Path] = []
    stem = pdf_path.stem
    try:
        doc = fitz.open(pdf_path)
    except Exception as e:
        log.warning("Could not open PDF %s: %s", pdf_path, e)
        return out
    try:
        for pno in range(len(doc)):
            page = doc[pno]
            try:
                images = page.get_images(full=True)
            except Exception:
                images = []
            if images:
                for idx, info in enumerate(images, 1):
                    xref = info[0]
                    try:
                        ext_img = doc.extract_image(xref)
                    except Exception:
                        continue
                    ext = (ext_img.get("ext") or "png").lower()
                    if ext in {"jpx", "jb2", "jpeg2000"}:
                        ext = "png"
                    if f".{ext}" not in SUPPORTED_EXTENSIONS:
                        ext = "png"
                    out_path = dest_dir / f"_pdf_{stem}_p{pno+1:03d}_{idx:02d}.{ext}"
                    if not out_path.exists():
                        try:
                            out_path.write_bytes(ext_img["image"])
                        except Exception as e:
                            log.warning("Failed writing %s: %s", out_path, e)
                            continue
                    out.append(out_path)
            else:
                out_path = dest_dir / f"_pdf_{stem}_p{pno+1:03d}.png"
                if not out_path.exists():
                    try:
                        pix = page.get_pixmap(dpi=300)
                        pix.save(out_path)
                    except Exception as e:
                        log.warning("Failed rendering %s page %d: %s", pdf_path, pno+1, e)
                        continue
                out.append(out_path)
    finally:
        doc.close()
    return out
def _collect_images(folder: Path) -> list[str]:
    """Return sorted list of image file paths inside a folder. Also extracts
    images from any PDF files in the folder and includes them."""
    imgs: list[str] = []
    pdfs: list[Path] = []
    for f in folder.iterdir():
        if not f.is_file():
            continue
        suf = f.suffix.lower()
        if suf in SUPPORTED_EXTENSIONS:
            imgs.append(str(f))
        elif suf == ".pdf":
            pdfs.append(f)
    for pdf in pdfs:
        for p in _extract_pdf_images(pdf, folder):
            sp = str(p)
            if sp not in imgs:
                imgs.append(sp)
    imgs = natsorted(imgs, key=lambda p: Path(p).name.lower())
    return imgs
def _output_folder_for(ship_folder: Path) -> Path:
    """ship-30-4-image -> ship-30-4-output (sibling folder)."""
    name = ship_folder.name
    # Replace last occurrence of "image" with "output"
    if "image" in name.lower():
        idx = name.lower().rfind("image")
        out_name = name[:idx] + "output" + name[idx + 5:]
    else:
        out_name = name + "-output"
    return ship_folder.parent / out_name
def _extract_name_part(folder_name: str) -> str | None:
    """Extract the name portion before the 4-digit order ID.
    E.g. 'john-1234-3x2' -> 'john', 'mike-doe-5678' -> 'mike-doe'."""
    m = _ORDER_ID_RE.search(folder_name)
    if not m:
        return None
    prefix = folder_name[:m.start()]
    # Remove trailing dash if present
    return prefix.rstrip("-").lower() if prefix else None
def _pdf_already_exists(output_dir: Path, order_id: str | None, folder_name: str, is_special: bool) -> bool:
    """Check if output PDF for this order already exists.
    Skip only if NOT a special (q/set) order and a matching PDF is present."""
    if is_special or order_id is None:
        return False
    name_part = _extract_name_part(folder_name)
    for f in output_dir.iterdir():
        if not f.is_file() or f.suffix.lower() != ".pdf":
            continue
        stem_lower = f.stem.lower()
        if order_id in f.stem:
            # If we can extract a name, also verify the name matches
            if name_part:
                if name_part in stem_lower:
                    return True
            else:
                # No name to compare, fall back to ID-only match
                return True
    return False

# --- Core processing thread ---
# ── Core processing thread ──────────────────────────────────────────────────

def _build_preview_files(batch: list[str], layout: dict, oi: int, pi: int,
                         task_id: str):
    """Render preview thumbnails for one PDF batch into a fresh temp dir.
    Returns (preview_dir, preview_urls, preview_overflows)."""
    preview_items = prepare_preview(batch, layout)
    preview_dir = tempfile.mkdtemp(prefix="basa_preview_")
    preview_urls = []
    preview_overflows = []
    for pv in preview_items:
        fname = f"prev_o{oi}_p{pi}_{pv['index']:02d}.jpg"
        pv_path = os.path.join(preview_dir, fname)
        pv["img"].save(pv_path, "JPEG", quality=70)
        preview_urls.append(f"/polaroid/preview-img/{task_id}/{fname}")
        preview_overflows.append({
            "index": pv["index"],
            "overflow_x": pv["overflow_x"],
            "overflow_y": pv["overflow_y"],
        })
    return preview_dir, preview_urls, preview_overflows


def _discard_prefetched(fut) -> None:
    """Remove the temp dir of a prefetched preview that was never shown."""
    def _cleanup(f):
        try:
            shutil.rmtree(f.result()[0], ignore_errors=True)
        except Exception:
            pass
    if not fut.cancel():
        fut.add_done_callback(_cleanup)
def _run_polaroid(ship_folder_path: str, task_id: str):
    q = _get_q(task_id)
    if q is None:
        return

    t0 = time.perf_counter()
    _prefetch: dict[tuple[int, int], object] = {}

    try:
        ship_folder = Path(ship_folder_path)
        if not ship_folder.is_dir():
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Folder not found: {ship_folder_path}")
            return

        # --- Stage: scan -----------------------------------------
        _emit(q, stage="scan", pct=0, detail="Scanning order folders...", done=False)

        order_dirs = []
        for d in sorted(ship_folder.iterdir(), key=lambda x: x.name.lower()):
            if d.is_dir() and d.name.lower() != "whatsapp":
                order_dirs.append(d)

        if not order_dirs:
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="No order folders found inside the selected ship folder.")
            return

        _emit(q, stage="scan", pct=5,
              detail=f"Found {len(order_dirs)} order folders.", done=False)

        # --- Stage: prepare output folder ------------------------
        output_dir = _output_folder_for(ship_folder)
        output_dir.mkdir(parents=True, exist_ok=True)

        _emit(q, stage="prepare", pct=8,
              detail=f"Output folder: {output_dir.name}", done=False)


        _emit(q, stage="prepare", pct=9,
      detail="Counting PDFs to review...", done=False)

        total_preview_pdfs = 0
        scanned_images: dict[str, list[str]] = {}

        for pre_dir in order_dirs:
            pre_name = pre_dir.name
            if pre_name.lower().rstrip().endswith("sticker"):
                continue

            if _detect_variant(pre_name) in _SKIP_VARIANTS:
                continue
            if _pdf_already_exists(output_dir, _extract_order_id(pre_name),
                           pre_name, _is_special(pre_name)):
                continue
            try:
                pre_imgs = _collect_images(pre_dir)
            except Exception:
                pre_imgs = []
            if not pre_imgs:
                continue
            scanned_images[str(pre_dir)] = pre_imgs
            total_preview_pdfs += math.ceil(
                len(pre_imgs) / _UPS[_detect_variant(pre_name)])

        _emit(q, stage="prepare", pct=10,
      detail=f"{total_preview_pdfs} PDF"
             f"{'' if total_preview_pdfs == 1 else 's'} to review.",
      done=False)
        





        preview_plan: list[tuple[int, int, list[str], dict]] = []
        for plan_oi, plan_dir in enumerate(order_dirs):
            plan_imgs = scanned_images.get(str(plan_dir))
            if not plan_imgs:
                continue
            plan_variant = _detect_variant(plan_dir.name)
            plan_layout = LAYOUTS[_VARIANT_TO_LAYOUT[plan_variant]]
            plan_ups = _UPS[plan_variant]
            for plan_pi in range(math.ceil(len(plan_imgs) / plan_ups)):
                preview_plan.append((
                plan_oi, plan_pi,
                plan_imgs[plan_pi * plan_ups:(plan_pi + 1) * plan_ups],
                plan_layout,
            ))
        plan_pos = {(j[0], j[1]): n for n, j in enumerate(preview_plan)}

        def _prefetch_at(n: int) -> None:
            if 0 <= n < len(preview_plan):
                p_oi, p_pi, p_batch, p_layout = preview_plan[n]
                if (p_oi, p_pi) not in _prefetch:
                    _prefetch[(p_oi, p_pi)] = _preview_executor.submit(
                    _build_preview_files, p_batch, p_layout,
                    p_oi, p_pi, task_id)

        _prefetch_at(0)



# --- Stage: process orders ----------------------------------------

        

        # --- Stage: process orders -------------------------------
        total_orders = len(order_dirs)
        processed_count = 0
        skipped_count = 0
        pdf_count = 0

        preview_pdf_no =0
        results: list[dict] = []
        _pdf_futures: list =[]

        for oi, order_dir in enumerate(order_dirs):
            folder_name = order_dir.name
            variant = _detect_variant(folder_name)
            order_id = _extract_order_id(folder_name)
            special = _is_special(folder_name)



            if variant in _SKIP_VARIANTS:
                skipped_count += 1
                pct = 10 + int((oi + 1) / total_orders * 85)
                _emit(q, stage="process", pct=pct,
                  detail=f"Skipped ({variant} order): {folder_name}",
                  done=False, order_index=oi, order_total=total_orders,
                  order_name=folder_name, status="skipped")
                results.append({
                "folder": folder_name, "variant": variant,
                "order_id": order_id or "—", "status": "skipped",
                "pdfs": 0, "photos": 0,
            })
                continue




            layout_key = _VARIANT_TO_LAYOUT[variant]
            layout = LAYOUTS[layout_key]
            ups = _UPS[variant]

            # Check if already processed
            if _pdf_already_exists(output_dir, order_id, folder_name, special):
                skipped_count += 1
                pct = 10 + int((oi + 1) / total_orders * 85)
                _emit(q, stage="process", pct=pct,
                      detail=f"Skipped (already exists): {folder_name}",
                      done=False, order_index=oi, order_total=total_orders,
                      order_name=folder_name, status="skipped")
                results.append({
                    "folder": folder_name, "variant": variant,
                    "order_id": order_id or "", "status": "skipped",
                    "pdfs": 0, "photos": 0,
                })
                continue

            # Collect images
            # images = _collect_images(order_dir)

            images = scanned_images.get(str(order_dir))
            if not images:
                skipped_count += 1
                pct = 10 + int((oi + 1) / total_orders * 85)
                _emit(q, stage="process", pct=pct,
                      detail=f"Skipped (no images): {folder_name}",
                      done=False, order_index=oi, order_total=total_orders,
                      order_name=folder_name, status="empty")
                results.append({
                    "folder": folder_name, "variant": variant,
                    "order_id": order_id or "", "status": "no images",
                })
                continue
            num_photos = len(images)
            num_pdfs = math.ceil(num_photos / ups)

            _emit(q, stage="process", pct=10 + int(oi / total_orders * 85),
                  detail=f"Processing: {folder_name} ({num_photos} photos, {num_pdfs} PDF{'s' if num_pdfs > 1 else ''})",
                  done=False, order_index=oi, order_total=total_orders,
                  order_name=folder_name, status="processing")

            for pi in range(num_pdfs):
                start_idx = pi * ups
                end_idx = min(start_idx + ups, num_photos)
                batch = images[start_idx:end_idx]

                # Build label & filename
                if num_pdfs == 1:
                    label = folder_name
                    pdf_filename = f"{folder_name}.pdf"
                else:
                    label = f"{folder_name}-({pi + 1}/{num_pdfs})"
                    pdf_filename = f"{folder_name}-({pi + 1}_{num_pdfs}).pdf"

                pdf_out = str(output_dir / pdf_filename)
                # --- Preview step: prepare images and wait for user ---

              
                preview_pdf_no += 1


                preview_dir = None
                fut = _prefetch.pop((oi, pi), None)
                if fut is not None:
                    try:
                        preview_dir, preview_urls, preview_overflows = fut.result()
                    except Exception:
                        log.exception("Preview prefetch failed for %s; "
                      "rendering directly", label)
                        preview_dir = None
                if preview_dir is None:
                    preview_dir, preview_urls, preview_overflows = \
                        _build_preview_files(batch, layout, oi, pi, task_id)

# Render the following preview while the user reviews this one
                cur_pos = plan_pos.get((oi, math.pi))
                if cur_pos is not None:
                    _prefetch_at(cur_pos + 1)
      

        # Store preview data and create wait event
                confirm_event = threading.Event()
                with _preview_lock:
                    _preview_tmp_dirs[task_id] = preview_dir
                    _preview_data[task_id] = {
                         "event": confirm_event,
                         "offsets": None,  # will be filled by confirm endpoint
                         "layout": layout,
                         "layout_key": layout_key,
                         "label": label,
                             "order_name": folder_name,
                             }

        # Send preview SSE event to frontend
                _emit(q, stage="preview", pct=10 + int(oi / total_orders * 85),
                    detail=f"Review: {label}",
                    done=False, order_index=oi, order_total=total_orders,
                    order_name=folder_name, status="preview",
                    preview={
                        "images": preview_urls,
                        "overflows": preview_overflows,
                        "label": label,
                        "pdf_index": pi,
                        "pdf_total": num_pdfs,
                        "variant": variant,
                        "layout": layout_key,
                        "rotate": bool(layout.get("rotate", False)),
                        "cols": layout["cols"],
                        "rows": layout["rows"],
                        "cell_w": layout["cell_w"],
                        "cell_h": layout["cell_h"],
                        "photo_w": layout["photo_w"],
                        "photo_h": layout["photo_h"],
                        "grid_left": layout["grid_left"],
                        "grid_bottom": layout["grid_bottom"],
                        "offset_x": layout["offset_x"],
                        "offset_y": layout["offset_y"],
                        "page_w": PAGE_W,
                        "page_h": PAGE_H,
                        "frame_w_px": layout["frame_w_px"],
                        "frame_h_px": layout["frame_h_px"],
                        "num_images": len(batch),
                        "preview_pdf_seq": preview_pdf_no,
                        "preview_pdf_total": total_preview_pdfs,
                    })

        # Wait for user confirmation (no timeout - user takes as long as needed)
                confirm_event.wait()

        # Retrieve offsets from user
                with _preview_lock:
                    user_offsets = _preview_data.get(task_id, {}).get("offsets")
            # Cleanup preview data
                    _preview_data.pop(task_id, None)

        # Clean up preview temp dir
                try:
                    shutil.rmtree(preview_dir, ignore_errors=True)
                except Exception:
                    pass
                with _preview_lock:
                    _preview_tmp_dirs.pop(task_id, None)
                    # Generate final PDF in background thread so next preview loads instantly
                # _pdf_futures.append(_pdf_executor.submit(
                #          generate_pdf, batch, pdf_out, label, layout, layout_key,
                #                     offsets=user_offsets
                #                                 ))


                if variant == "poster":
                    _pdf_futures.append(_pdf_executor.submit(
                generate_poster_pdf, batch, pdf_out,
                offsets=user_offsets
                                 ))
                else:
                    _pdf_futures.append(_pdf_executor.submit(
                generate_pdf, batch, pdf_out, label, layout, layout_key,
                   offsets=user_offsets
                        ))

   
                pdf_count += 1

 
            processed_count += 1
            results.append({
                "folder": folder_name, "variant": variant,
                "order_id": order_id or "", "status": "done",
                "pdfs": num_pdfs, "photos": num_photos,
            })





            # --- Generate collages for poster orders -----------------------
            if variant == "poster":
                _emit(q, stage="process", pct=10 + int((oi + 1) / total_orders * 85),
                  detail=f"Generating collages: {folder_name}",
                  done=False, order_index=oi, order_total=total_orders,
                  order_name=folder_name, status="collage")
                try:
                    collage_files = generate_poster_collages(
                    images, output_dir, folder_name)
                    log.info("Generated %d collages for %s",
                         len(collage_files), folder_name)
                except Exception as exc:
                    log.warning("Collage generation failed for %s: %s",
                            folder_name, exc)

        # --- Stage: done -----------------------------------------
        
        
        # — Wait for all background PDF generations to finish ———
        if _pdf_futures:
            _emit(q, stage="process", pct=96,
                detail="Waiting for remaining PDFs to finish...",
                done=False)
            for fut in as_completed(_pdf_futures):
                try:
                    fut.result()  # raise if PDF gen failed
                except Exception as exc:
                    log.warning("Background PDF generation failed: %s", exc)
        elapsed = round(time.perf_counter() - t0, 1)

        log_activity("polaroid", "bulk_process", json.dumps({
            "ship_folder": ship_folder_path,
            "processed": processed_count,
            "skipped": skipped_count,
            "pdfs": pdf_count,
            "elapsed": elapsed,
        }))

        _emit(q, stage="done", pct=100, done=True,
              detail=f"Completed in {elapsed}s",
              result={
                  "orders": results,
                  "processed": processed_count,
                  "skipped": skipped_count,
                  "total_pdfs": pdf_count,
                  "output_folder": str(output_dir),
                  "elapsed": elapsed,
              })

    except Exception as exc:
        _emit(q, stage="error", pct=0, detail="", done=True,
              error=str(exc))

    finally:
        for leftover in _prefetch.values():
            _discard_prefetched(leftover)
        _prefetch.clear()

# --- Routes ------------------------------------------------------

# --- Routes ------------------------------------------------------

@polaroid_bp.route("/polaroid/base-folder", methods=["GET"])
def get_base_folder():
    folder = get_setting(SETTING_BASE_FOLDER, "")
    return jsonify({"folder": folder})


@polaroid_bp.route("/polaroid/base-folder", methods=["POST"])
def set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = data.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    set_setting(SETTING_BASE_FOLDER, str(p))
    log_activity("polaroid", "set_base_folder", str(p))
    return jsonify({"ok": True, "folder": str(p)})

@polaroid_bp.route("/polaroid/ship-folders",methods=["GET"])
def list_ship_folders():
    base = get_setting(SETTING_BASE_FOLDER, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    folders = []
    for d in sorted(Path(base).iterdir(), key=lambda x: x.name.lower()):
        if d.is_dir() and _SHIP_FOLDER_RE.search(d.name):
            # Count order sub-folders
            order_count = sum(1 for sub in d.iterdir() if sub.is_dir())
            folders.append({"name": d.name, "path": str(d), "order_count": order_count})

    return jsonify({"folders": folders})


@polaroid_bp.route("/polaroid/start", methods=["POST"])
def start_processing():
    data = request.get_json(silent=True) or {}
    ship_folder = data.get("ship_folder", "").strip()
    if not ship_folder:
        return jsonify({"error": "ship_folder is required."}), 400

    ship_folder = os.path.normpath(ship_folder)
    if not Path(ship_folder).is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    task_id = f"pol_{int(time.time() * 1000)}"
    _new_q(task_id)

    thread = threading.Thread(
        target=_run_polaroid, args=(ship_folder, task_id), daemon=True,
    )
    thread.start()

    return jsonify({"task_id": task_id})


@polaroid_bp.route("/polaroid/progress/<task_id>")
def polaroid_progress(task_id: str):
    def generate():
        q = _get_q(task_id)
        if q is None:
            yield f"data: {json.dumps({'error': 'Unknown task_id', 'done': True})}\n\n"
            return
        while True:
            try:
                msg = q.get(timeout=30)
            except queue.Empty:
                yield ": keepalive\n\n"
                continue
            yield f"data: {json.dumps(msg)}\n\n"
            if msg.get("done"):
                _del_q(task_id)
                break

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache",
                             "X-Accel-Buffering": "no"})

# --- Order Search (cancelled-order lookup) -----------------------

# Pattern to match output folders (sibling of ship-image folders)
_OUTPUT_FOLDER_RE = re.compile(r"ship.*output", re.IGNORECASE)

@polaroid_bp.route("/polaroid/order-search", methods=["POST"])
def order_search():
    """Search the entire base folder for a 4-digit order ID in both
    ship-image (order sub-folders) and ship-output (PDF filenames)."""
    data = request.get_json(silent=True) or {}
    order_id = data.get("order_id", "").strip()

    if not re.fullmatch(r"\d{4}", order_id):
        return jsonify({"error": "Please enter a valid 4-digit order ID."}), 400

    base = get_setting(SETTING_BASE_FOLDER, "")
    if not base or not Path(base).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    base_path = Path(base)
    results: list[dict] = []

    for d in sorted(base_path.iterdir(), key=lambda x: x.name.lower()):
        if not d.is_dir():
            continue

        is_image_folder = bool(_SHIP_FOLDER_RE.search(d.name))
        is_output_folder = bool(_OUTPUT_FOLDER_RE.search(d.name))

        if not is_image_folder and not is_output_folder:
            continue

        if is_image_folder:
            # Search for order sub-folders containing the order ID
            for sub in sorted(d.iterdir(), key=lambda x: x.name.lower()):
                if not sub.is_dir():
                    continue
                if order_id in sub.name:
                    img_count = sum(
                        1 for f in sub.iterdir()
                        if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
                    )
                    variant = _detect_variant(sub.name)
                    results.append({
                        "ship_folder": d.name,
                        "type": "input",
                        "name": sub.name,
                        "variant": variant,
                        "photos": img_count,
                        "path": str(sub),
                    })

        if is_output_folder:
            # Search for PDFs containing the order ID in filename
            for f in sorted(d.iterdir(), key=lambda x: x.name.lower()):
                if not f.is_file() or f.suffix.lower() != ".pdf":
                    continue
                if order_id in f.stem:
                    results.append({
                        "ship_folder": d.name,
                        "type": "output",
                        "name": f.name,
                        "variant": _detect_variant(f.stem),
                        "photos": None,
                        "path": str(f),
                    })

    found_input = sum(1 for r in results if r["type"] == "input")
    found_output = sum(1 for r in results if r["type"] == "output")

    return jsonify({
        "order_id": order_id,
        "results": results,
        "summary": {
            "total": len(results),
            "input_folders": found_input,
            "output_pdfs": found_output,
        },
    })
@polaroid_bp.route("/polaroid/preview-img/<task_id>/<filename>")
def serve_preview_image(task_id: str, filename: str):
    """Serve a temporary preview image to the browser."""
    with _preview_lock:
        tmp_dir = _preview_tmp_dirs.get(task_id)
    if not tmp_dir:
        return "Not found", 404
    # Sanitise filename
    safe = os.path.basename(filename)
    fpath = os.path.join(tmp_dir, safe)
    if not os.path.isfile(fpath):
        return "Not found", 404
    from flask import send_file as _sf
    resp = _sf(fpath, mimetype="image/jpeg")
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return resp

@polaroid_bp.route("/polaroid/preview-confirm/<task_id>", methods=["POST"])
def confirm_preview(task_id: str):
    """User confirms the preview with optional per-image offsets.

    Body JSON: `{"offsets": [{"x": 0.5, "y": 0.3}, ...]}`
    Each offset is 0.0..1.0 controlling the crop anchor.
    """
    data = request.get_json(silent=True) or {}
    offsets = data.get("offsets")  # list[{x, y}] or None

    with _preview_lock:
        pd = _preview_data.get(task_id)
    if not pd:
        return jsonify({"error": "No pending preview for this task."}), 404

    pd["offsets"] = offsets
    pd["event"].set()  # unblock the background thread

    return jsonify({"ok": True})
_log = logging.getLogger("extract-image")
_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".heic", ".heif", ".webp" , ".dng"}

_OCR_KEYWORDS = re.compile(r"(Note\s*:|PIXLUV|contact|\bOrder\b|#\s*OD)", re.IGNORECASE)

_ocr_engine = None
_ocr_lock = threading.Lock()
_OCR_SKIP_SIZE = 60 * 1024  # skip files > 100KB (real photos, not promo cards)

def _get_ocr():
    global _ocr_engine
    if _ocr_engine is None:
        with _ocr_lock:
            if _ocr_engine is None:
                from rapidocr_onnxruntime import RapidOCR
                _ocr_engine = RapidOCR()
    return _ocr_engine

def _has_ocr_keyword(image_path: str) -> bool:
    """Fast OCR check: skip large files, then detect keywords."""
    try:
        # Large files are real photos - promo/note images are under 1MB
        if os.path.getsize(image_path) > _OCR_SKIP_SIZE:
            return False
        
        from imageplacer import _open_image


        # img = Image.open(image_path)
        img = _open_image(image_path)
        img = img.convert("RGB")
        import numpy as np
        img_array = np.array(img)
        ocr = _get_ocr()
        result, _ = ocr(img_array)
        if result:
            text = " ".join(line[1] for line in result)
            return bool(_OCR_KEYWORDS.search(text))
        return False
    except Exception as exc:
        _log.warning("OCR failed for %s: %s", image_path, exc)
        return False

def _is_image_file(p: Path) -> bool:
    return p.is_file() and p.suffix.lower() in _IMAGE_EXTS

def _run_extract_images(ship_folder_path: str, task_id: str):
    """Worker thread: move WhatsApp folder contents to ship-3-3-image, then
    clean up order folders, extract zips, OCR-filter, and write report."""
    q = _get_q(task_id)
    if q is None:
        return

    t0 = time.perf_counter()

    try:
        ship_folder = Path(ship_folder_path)
        if not ship_folder.is_dir():
            _emit(q, stage="error", pct=0, detail="", done=True,
                  error=f"Folder not found: {ship_folder_path}")
            return

        # --- Stage: move WhatsApp contents before extracting ----------------
        wa_moved = 0
        wa_dirs = [
            d for d in ship_folder.iterdir()
            if d.is_dir() and d.name.lower() == "whatsapp"
        ]
        if wa_dirs:
            wa_dest = ship_folder.parent / "ship-3-3-image"
            wa_dest.mkdir(parents=True, exist_ok=True)
            _emit(q, stage="whatsapp", pct=2,
                  detail="Moving WhatsApp contents to ship-3-3-image...",
                  done=False)

            for wa_dir in wa_dirs:
                move_failed = False
                for item in sorted(wa_dir.iterdir(), key=lambda x: x.name.lower()):
                    try:
                        target = _unique_path(wa_dest / item.name, is_dir=item.is_dir())
                        shutil.move(str(item), str(target))
                        wa_moved += 1
                        _log.info("Moved WhatsApp item: %s -> %s", item.name, target)
                    except Exception as exc:
                        move_failed = True
                        _log.warning("Failed to move WhatsApp item %s: %s", item, exc)

                # Delete the WhatsApp folder only after all items are moved out
                if not move_failed and not any(wa_dir.iterdir()):
                    try:
                        wa_dir.rmdir()
                        _log.info("Deleted WhatsApp folder: %s", wa_dir)
                    except OSError as exc:
                        _log.warning("Could not delete WhatsApp folder %s: %s", wa_dir, exc)
                else:
                    _log.warning(
                        "Kept WhatsApp folder %s because some items could not be moved",
                        wa_dir,
                    )

        # --- Stage: scan ----------------------------------------------------
        _emit(q, stage="scan", pct=4, detail="Scanning order folders...", done=False)

        order_dirs = []
        for d in sorted(ship_folder.iterdir(), key=lambda x: x.name.lower()):
            if d.is_dir() and d.name.lower() != "whatsapp":
                order_dirs.append(d)

        if not order_dirs:
            if wa_moved > 0:
                elapsed = round(time.perf_counter() - t0, 1)
                _emit(q, stage="done", pct=100, done=True,
                      detail=f"Moved {wa_moved} WhatsApp item(s) to ship-3-3-image. No other order folders found.",
                      result={
                          "orders": [],
                          "total_orders": 0,
                          "total_images": 0,
                          "zips_extracted": 0,
                          "files_deleted": 0,
                          "ocr_removed": 0,
                          "non_multiple_9": [],
                          "not_multiple_9_count": 0,
                          "wa_moved": wa_moved,
                          "report_path": "",
                          "elapsed": elapsed,
                      })
                return

            _emit(q, stage="error", pct=0, detail="", done=True,
                  error="No order folders found inside the selected ship folder.")
            return

        total = len(order_dirs)

        def _scan_single_order(order_dir: Path) -> tuple[Path, list[Path], list[Path]]:
            all_files = [f for f in order_dir.iterdir() if f.is_file()]
            zip_files = sorted(
                [f for f in all_files if f.suffix.lower() == ".zip"],
                key=lambda p: p.name.lower(),
            )
            image_files = [f for f in all_files if _is_image_file(f)]
            return order_dir, zip_files, image_files

        scan_workers = min(max((os.cpu_count() or 4) * 2, 8), 16, max(total, 1))
        with ThreadPoolExecutor(max_workers=scan_workers, thread_name_prefix="ext-scan") as scan_pool:
            scanned_orders: list[tuple[Path, list[Path], list[Path]]] = list(
                scan_pool.map(_scan_single_order, order_dirs)
            )
        zip_order_total = sum(1 for _, zfs, _ in scanned_orders if zfs)

        skipped_existing_total = total - zip_order_total
        _emit(q, stage="scan", pct=5,
              detail=(
                  f"Found {total} order folders "
                  f"({zip_order_total} with zip(s), {skipped_existing_total} already extracted — skipping)."
              ),
              done=False)

        # --- Stage: extract & cleanup (only zip-containing folders, parallel) ---
        results: list[dict | None] = [None] * total

        def _process_zip_order(
            ri: int,
            order_dir: Path,
            zip_files: list[Path],
            image_files: list[Path],
        ) -> tuple[int, dict, list[Path]]:
            folder_name = order_dir.name
            order_id = _extract_order_id(folder_name) or ""
            extracted_zip = False
            deleted_files: list[str] = []

            if len(image_files) == 0:
                multi_zip = len(zip_files) > 1
                for zi, zf_path in enumerate(zip_files, 1):
                    max_retries = 3
                    for attempt in range(max_retries):
                        written_paths: list[Path] = []
                        try:
                            with zipfile.ZipFile(str(zf_path), 'r') as zf:
                                # Security: skip entries with path traversal
                                for info in zf.infolist():
                                    if info.is_dir():
                                        continue
                                    member_name = Path(info.filename.replace("\\", "/")).name
                                    if not member_name or '..' in info.filename:
                                        continue
                                    # Keep every file from multi-zip folders uniquely named so same-named entries never overwrite
                                    base_name = f"z{zi}_{member_name}" if multi_zip else member_name
                                    target = _unique_path(order_dir / base_name)
                                    with zf.open(info) as src, open(str(target), 'wb') as dst:
                                        shutil.copyfileobj(src, dst)
                                    written_paths.append(target)
                            extracted_zip = True
                            _log.info("Extracted zip (%d/%d): %s", zi, len(zip_files), zf_path.name)
                            break  # success, no retry needed
                        except Exception as exc:
                            for wp in written_paths:
                                try:
                                    wp.unlink(missing_ok=True)
                                except OSError:
                                    pass
                            _log.warning("Attempt %d/%d failed to extract %s: %s",
                                         attempt + 1, max_retries, zf_path, exc)
                            if attempt < max_retries - 1:
                                time.sleep(1)  # wait before retry (file lock release)

                    # Delete the zip after extraction (or failed attempts)
                    try:
                        zf_path.unlink()
                        deleted_files.append(zf_path.name)
                    except OSError:
                        _log.warning("Could not delete zip: %s", zf_path.name)

            # Case 2 & 3: images already exist alongside zips -> keep images, delete zips
            else:
                for zf in zip_files:
                    try:
                        zf.unlink()
                        deleted_files.append(zf.name)
                    except OSError:
                        pass

            # Delete all non-image files remaining in the folder
            for f in order_dir.iterdir():
                if f.is_file() and not _is_image_file(f):
                    try:
                        f.unlink()
                        deleted_files.append(f.name)
                    except OSError:
                        pass

            # Also remove any subdirectories that zip might have created
            for d in order_dir.iterdir():
                if d.is_dir():
                    # Move images from subdirs up to order folder without overwriting collisions
                    for sub_f in d.rglob("*"):
                        if sub_f.is_file() and _is_image_file(sub_f):
                            dest = _unique_path(order_dir / sub_f.name)
                            sub_f.rename(dest)
                    try:
                        shutil.rmtree(str(d))
                    except OSError:
                        pass

            # Count images after cleanup
            final_images = sorted(
                [f for f in order_dir.iterdir() if f.is_file() and _is_image_file(f)],
                key=lambda x: x.name.lower(),
            )

            res = {
                "folder": folder_name,
                "order_id": order_id,
                "extracted_zip": extracted_zip,
                "deleted": deleted_files,
                "images_before_ocr": len(final_images),
                "ocr_removed": [],
                "final_count": len(final_images),
            }
            return ri, res, (final_images if extracted_zip else [])

        zip_items: list[tuple[int, Path, list[Path], list[Path]]] = []
        for ri, (order_dir, zip_files, image_files) in enumerate(scanned_orders):
            if not zip_files:
                # Already extracted / no zips -> retain existing images and skip extraction & OCR
                results[ri] = {
                    "folder": order_dir.name,
                    "order_id": _extract_order_id(order_dir.name) or "",
                    "extracted_zip": False,
                    "deleted": [],
                    "images_before_ocr": len(image_files),
                    "ocr_removed": [],
                    "final_count": len(image_files),
                }
            else:
                zip_items.append((ri, order_dir, zip_files, image_files))

        ocr_workers = min(os.cpu_count() or 4, 8)
        extract_workers = min(max(os.cpu_count() or 4, 6), 12, max(len(zip_items), 1))
        ocr_future_map = {}
        ocr_warmed = False

        with ThreadPoolExecutor(max_workers=ocr_workers, thread_name_prefix="ext-ocr") as ocr_pool:
            if zip_items:
                with ThreadPoolExecutor(max_workers=extract_workers, thread_name_prefix="ext-zip") as ext_pool:
                    ext_futures = {
                        ext_pool.submit(_process_zip_order, ri, od, zfs, imgs): od.name
                        for ri, od, zfs, imgs in zip_items
                    }
                    zip_done_idx = 0
                    for fut in as_completed(ext_futures):
                        ri, res, ocr_files = fut.result()
                        results[ri] = res
                        zip_done_idx += 1
                        pct = 5 + int((zip_done_idx / max(zip_order_total, 1)) * 60)
                        _emit(q, stage="extract", pct=pct,
                              detail=f"Extracted ({zip_done_idx}/{zip_order_total}): {res['folder']}",
                              done=False, order_name=res["folder"],
                              order_index=zip_done_idx - 1, order_total=zip_order_total)
                        if ocr_files and not ocr_warmed:
                            ocr_warmed = True
                            ocr_pool.submit(_get_ocr)
                        for fp in ocr_files:
                            ocr_future_map[ocr_pool.submit(_has_ocr_keyword, str(fp))] = (ri, fp)

            # --- Stage: OCR check (overlapped with extraction, wait for completion) ---
            total_ocr = len(ocr_future_map)
            if total_ocr > 0:
                _emit(q, stage="ocr", pct=65,
                      detail=f"Running OCR check on {total_ocr} newly extracted image(s)...",
                      done=False)

                ocr_done_count = 0
                ocr_to_remove: dict[int, list[Path]] = {}  # result_index -> files to delete

                for future in as_completed(ocr_future_map):
                    ri, fp = ocr_future_map[future]
                    ocr_done_count += 1
                    try:
                        if future.result():
                            ocr_to_remove.setdefault(ri, []).append(fp)
                    except Exception:
                        pass

                    # Progress update every few images
                    if ocr_done_count % 5 == 0 or ocr_done_count == total_ocr:
                        pct = 65 + int((ocr_done_count / max(total_ocr, 1)) * 30)
                        _emit(q, stage="ocr", pct=pct,
                              detail=f"OCR checked {ocr_done_count}/{total_ocr} images",
                              done=False)

                # Delete flagged images and update results
                for ri, files in ocr_to_remove.items():
                    removed_names = []
                    for fp in files:
                        try:
                            fp.unlink()
                            removed_names.append(fp.name)
                            _log.info("OCR removed: %s", fp)
                        except OSError:
                            pass
                    results[ri]["ocr_removed"] = removed_names

                # Recount final images for newly extracted orders
                for res in results:
                    if not res or not res.get("extracted_zip"):
                        continue
                    order_dir = ship_folder / res["folder"]
                    final_count = sum(1 for f in order_dir.iterdir()
                                      if f.is_file() and _is_image_file(f))
                    res["final_count"] = final_count
            else:
                _emit(q, stage="ocr", pct=95,
                      detail="Skipped OCR (no newly zip-extracted folders).",
                      done=False)

        # --- Stage: report --------------------------------------------------
        _emit(q, stage="report", pct=96,
              detail="Generating report...", done=False)

        report_lines = ["Extract Image Report", "=" * 50, ""]
        report_lines.append(f"Ship Folder: {ship_folder.name}")
        report_lines.append(f"Date: {time.strftime('%Y-%m-%d %H:%M:%S')}")
        report_lines.append(f"Total Orders: {total}")
        if wa_moved > 0:
            report_lines.append(f"WhatsApp Items Moved to ship-3-3-image: {wa_moved}")
        report_lines.append("")
        report_lines.append(f"{'Order Folder':<45} {'Order ID':<12} {'Images':>8}")
        report_lines.append("-" * 70)

        total_images = 0
        for res in results:
            report_lines.append(
                f"{res['folder']:<45} {res['order_id']:<12} {res['final_count']:>8}"
            )
            total_images += res["final_count"]

        report_lines.append("-" * 70)
        report_lines.append(f"{'TOTAL':<45} {'':<12} {total_images:>8}")

        report_lines.append("")

        # Orders whose photo count doesn't fill complete sets of 9
        odd_counts = []
        for res in results:
            cnt = res["final_count"]
            if cnt % 9 != 0:
                odd_counts.append({
                    "folder": res["folder"],
                    "order_id": res["order_id"],
                    "count": cnt,
                    "remainder": cnt % 9,
                    "short_by": 9 - (cnt % 9),
                })
        if odd_counts:
            report_lines.append("⚠ PHOTO COUNT NOT A MULTIPLE OF 9:")
            report_lines.append("-" * 70)
            report_lines.append(
                f"{'Order Folder':<45} {'Order ID':<12} {'Images':>7} {'Short By':>9}"
            )
            for o in odd_counts:
                report_lines.append(
                    f"{o['folder']:<45} {o['order_id']:<12} "
                    f"{o['count']:>7} {o['short_by']:>9}"
                )
            report_lines.append("-" * 70)
            report_lines.append(f"Orders needing attention: {len(odd_counts)}")
            report_lines.append("")

        oid_to_folders: dict[str, list[str]] = {}
        for res in results:
            oid = res["order_id"]
            if oid and oid != "":
                oid_to_folders.setdefault(oid, []).append(res["folder"])
        repeated_ids: dict[str, list[str]] = {}
        for oid, folders in oid_to_folders.items():
            distinct_names = set()
            for fn in folders:
                name_part = _extract_name_part(fn)
                distinct_names.add(name_part or fn)
            if len(distinct_names) > 1:
                repeated_ids[oid] = folders
        if repeated_ids:
            report_lines.append("⚠ REPEATED ORDER IDs (same 4-digit ID, different names):")
            report_lines.append("-" * 50)
            for oid, folders in repeated_ids.items():
                report_lines.append(f"  Order ID {oid}:")
                for fn in folders:
                    report_lines.append(f"    - {fn}")
            report_lines.append("")

        # Details section
        has_details = any(r["extracted_zip"] or r["deleted"] or r["ocr_removed"]
                          for r in results)
        if has_details:
            report_lines.append("Details:")
            report_lines.append("-" * 50)
            for res in results:
                if res["extracted_zip"] or res["deleted"] or res["ocr_removed"]:
                    report_lines.append(f"\n  {res['folder']}:")
                    if res["extracted_zip"]:
                        report_lines.append("    - Zip extracted")
                    if res["deleted"]:
                        report_lines.append(f"    - Deleted: {', '.join(res['deleted'])}")
                    if res["ocr_removed"]:
                        report_lines.append(f"    - OCR removed: {', '.join(res['ocr_removed'])}")

        report_path = ship_folder / "extract_image_report.txt"
        report_path.write_text("\n".join(report_lines), encoding="utf-8")



        try:
            from amazon_empty_report import is_amazon_image_folder, generate_amazon_empty_report
            if is_amazon_image_folder(ship_folder):
                generate_amazon_empty_report(
                    ship_folder.parent,
                    triggered_by=f"Extract Image ({ship_folder.name})",
                )
        except Exception as exc:
            _log.warning("Could not update amazon_EmptyOrder.txt: %s", exc)

        # --- Stage: done ----------------------------------------------------
        elapsed = round(time.perf_counter() - t0, 1)

        orders_with_zip = sum(1 for r in results if r["extracted_zip"])
        total_ocr_removed = sum(len(r["ocr_removed"]) for r in results)
        total_deleted = sum(len(r["deleted"]) for r in results)

        log_activity("polaroid", "extract_images", json.dumps({
            "ship_folder": ship_folder_path,
            "total_orders": total,
            "wa_moved": wa_moved,
            "elapsed": elapsed,
        }))

        _emit(q, stage="done", pct=100, done=True,
              detail=f"Completed in {elapsed}s",
              result={
                  "orders": results,
                  "total_orders": total,
                  "total_images": total_images,
                  "zips_extracted": orders_with_zip,
                  "files_deleted": total_deleted,
                  "ocr_removed": total_ocr_removed,
                  "non_multiple_9": odd_counts,
                  "not_multiple_9_count": len(odd_counts),
                  "wa_moved": wa_moved,
                  "report_path": str(report_path),
                  "elapsed": elapsed,
              })

    except Exception as exc:
        _log.exception("Extract image failed")
        _emit(q, stage="error", pct=0, detail="", done=True,
              error=str(exc))

@polaroid_bp.route("/polaroid/extract-start", methods=["POST"])
def start_extract():
    data = request.get_json(silent=True) or {}
    ship_folder = data.get("ship_folder", "").strip()
    if not ship_folder:
        return jsonify({"error": "ship_folder is required."}), 400
    
    ship_folder = os.path.normpath(ship_folder)
    if not Path(ship_folder).is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    task_id = f"ext_{int(time.time() * 1000)}"
    _new_q(task_id)

    thread = threading.Thread(
        target=_run_extract_images, args=(ship_folder, task_id), daemon=True,
    )
    thread.start()

    return jsonify({"task_id": task_id})


@polaroid_bp.route("/polaroid/extract-progress/<task_id>")
def extract_progress(task_id: str):
    def generate():
        q = _get_q(task_id)
        if q is None:
            yield f"data: {json.dumps({'error': 'Unknown task_id', 'done': True})}\n\n"
            return
        while True:
            try:
                msg = q.get(timeout=30)
            except queue.Empty:
                yield ": keepalive\n\n"
                continue
            yield f"data: {json.dumps(msg)}\n\n"
            if msg.get("done"):
                _del_q(task_id)
                break

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache",
                             "X-Accel-Buffering": "no"})
                             


# Order-folder suffix -> destination folder name (created in the base folder)
_SORT_DESTINATIONS = {
    "magnet": "magnet",
    "3x2": "3x2",
    "4x6": "ship-4-6-image",
}

# Suffix must be the whole name or follow a separator, so "13x2" won't match
_SORT_SUFFIX_RE = re.compile(r"(?:^|[-_ ])(3x2|4x6|magnet)\s*$", re.IGNORECASE)

# Destinations whose order folders get sequential letter-based image names
_LETTER_RENAME_DESTS = ("magnet", "3x2")


def _sort_destination_for(folder_name: str) -> str | None:
    m = _SORT_SUFFIX_RE.search(folder_name.strip())
    return _SORT_DESTINATIONS[m.group(1).lower()] if m else None


def _letter_label(idx: int) -> str:
    """0 -> a, 25 -> z, 26 -> aa, 27 -> ab ..."""
    label = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        label = chr(97 + rem) + label
    return label


def _unique_path(target: Path, is_dir: bool = False) -> Path:
    if not target.exists():
        return target
    stem, suffix = (target.name, "") if is_dir else (target.stem, target.suffix)
    n = 2
    while True:
        cand = target.with_name(f"{stem}_{n}{suffix}")
        if not cand.exists():
            return cand
        n += 1


def _letter_rename_folder(root: Path) -> list[dict]:
    """Rename images inside each order folder of *root* to a(1), a(2), b(1)..."""
    renamed = []
    order_dirs = natsorted([d for d in root.iterdir() if d.is_dir()],
                           key=lambda p: p.name.lower())
    seq = 0
    for order_dir in order_dirs:
        images = natsorted([f for f in order_dir.iterdir()
                            if f.is_file() and _is_image_file(f)],
                           key=lambda p: p.name.lower())
        if not images:
            continue
        letter = _letter_label(seq)
        seq += 1
        # Two-phase rename so existing names can't collide with new ones
        staged = []
        for img in images:
            tmp = order_dir / f"__tmp_{uuid.uuid4().hex[:8]}{img.suffix.lower()}"
            img.rename(tmp)
            staged.append(tmp)
        for n, tmp in enumerate(staged, start=1):
            tmp.rename(_unique_path(order_dir / f"{letter}({n}){tmp.suffix}"))
        renamed.append({"folder": order_dir.name, "letter": letter,
                        "images": len(staged)})
    return renamed


@polaroid_bp.route("/polaroid/sort-variants", methods=["POST"])
def sort_variants():
    """Move 3x2 / 4x6 / magnet order folders out of the selected ship folder
    into sibling category folders, then letter-rename magnet & 3x2 images."""
    data = request.get_json(silent=True) or {}
    ship_folder = data.get("ship_folder", "").strip()
    if not ship_folder:
        return jsonify({"error": "ship_folder is required."}), 400

    ship = Path(os.path.normpath(ship_folder))
    if not ship.is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    base = ship.parent
    moved: list[dict] = []
    failed: list[dict] = []
    
    for order_dir in sorted([d for d in ship.iterdir() if d.is_dir()],
                            key=lambda p: p.name.lower()):
        dest_name = _sort_destination_for(order_dir.name)
        if not dest_name:
            continue
        dest_root = base / dest_name
        try:
            dest_root.mkdir(exist_ok=True)
            target = _unique_path(dest_root / order_dir.name, is_dir=True)
            shutil.move(str(order_dir), str(target))
            moved.append({"folder": order_dir.name, "category": dest_name,
                          "dest": str(target)})
        except Exception as exc:
            log.exception("Sort move failed for %s", order_dir)
            failed.append({"folder": order_dir.name, "error": str(exc)})

    renamed: dict[str, list[dict]] = {}
    for dest_name in _LETTER_RENAME_DESTS:
        dest_root = base / dest_name
        if not dest_root.is_dir():
            continue
        try:
            renamed[dest_name] = _letter_rename_folder(dest_root)
        except Exception as exc:
            log.exception("Letter rename failed for %s", dest_root)
            failed.append({"folder": dest_name, "error": str(exc)})

    log_activity("polaroid", "sort_variants", json.dumps({
        "ship_folder": str(ship), "moved": len(moved), "failed": len(failed),
    }))

    counts = {dest: sum(1 for m in moved if m["category"] == dest)
              for dest in _SORT_DESTINATIONS.values()}
    return jsonify({
        "ok": True,
        "base_folder": str(base),
        "moved": moved,
        "moved_count": len(moved),
        "counts": counts,
        "renamed": renamed,
        "renamed_count": sum(len(v) for v in renamed.values()),
        "failed": failed,
    })


# ========================== BASE FOLDER RESET (recycle bin) ==========================

_RESET_FIXED_FOLDERS = ["3x2", "magnet", "ship-1-1-image",
                        "ship-3-3-image", "ship-4-6-image"]


EMPTY_ORDER_FILENAME = "flipkart_EmptyOrder.txt"

# OS junk files that don't count as order content
_IGNORED_FILES = {"thumbs.db", "desktop.ini", ".ds_store"}


def _is_empty_order_dir(folder: Path) -> bool:
    """True when the folder (including subfolders) holds no real files."""
    for p in folder.rglob("*"):
        if p.is_file() and p.name.lower() not in _IGNORED_FILES:
            return False
    return True


def _report_rows_for_folder(index: dict, folder_name: str) -> list[dict]:
    """Report rows whose 4-digit order code AND buyer name match the folder.

    Exact (normalised) buyer-name matches win; otherwise a prefix match is
    accepted, e.g. folder 'shahul-1234' vs buyer 'Shahul M'.
    """
    digits = _extract_order_id(folder_name)
    folder_buyer = _norm_name(_extract_name_part(folder_name) or "")
    if not digits or not folder_buyer:
        return []
    candidates = index.get(digits) or []
    exact = [c for c in candidates if _norm_name(c.get("buyer_name")) == folder_buyer]
    if exact:
        return exact
    return [c for c in candidates
            if (rb := _norm_name(c.get("buyer_name")))
            and (rb.startswith(folder_buyer) or folder_buyer.startswith(rb))]


def _format_report_row(entry: dict) -> str:
    fields = [entry.get("order_id", ""), entry.get("buyer_name", ""),
              entry.get("quantity", "")]
    if entry.get("product"):
        fields.append(entry["product"])
    if entry.get("date"):
        fields.append(entry["date"])
    return " | ".join(fields)


@polaroid_bp.route("/polaroid/filter-empty-orders", methods=["POST"])
def filter_empty_orders():
    """Find empty order folders in the selected ship folder and write their
    Flipkart_Orders_Report.txtrows (matched by 4-digit order code + buyer name)
    to flipkart_EmptyOrder.txt inside the ship folder."""
    data = request.get_json(silent=True) or {}
    ship_folder = (data.get("ship_folder") or "").strip()
    if not ship_folder:
        return jsonify({"error": "ship_folder is required."}), 400

    ship = Path(os.path.normpath(ship_folder))
    if not ship.is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    report_found = any((f / FLIPKART_REPORT_FILENAME).is_file()
                       for f in (ship, ship.parent))
    index = _flipkart_report_index(ship)

    try:
        order_dirs = natsorted(
            [d for d in ship.iterdir()
             if d.is_dir() and _extract_order_id(d.name)],
            key=lambda p: p.name.lower())
    except OSError as exc:
        return jsonify({"error": f"Cannot read folder: {exc}"}), 400

    matched: list[dict] = []
    not_found: list[str] = []
    for d in order_dirs:
        try:
            if not _is_empty_order_dir(d):
                continue
        except OSError:
            continue
        rows = _report_rows_for_folder(index, d.name)
        if rows:
            for r in rows:
                matched.append({"folder": d.name, "row": _format_report_row(r),
                                "order_id": r.get("order_id", ""),
                                "buyer_name": r.get("buyer_name", "")})
        else:
            not_found.append(d.name)

    empty_count = len({m["folder"] for m in matched}) + len(not_found)
    out_path = ship / EMPTY_ORDER_FILENAME
    lines = [
        "# Empty Order Report",
        f"# Ship folder: {ship}",
        f"# Generated: {time.strftime('%Y-%m-%d %H:%M:%S')}",
        "# Format: OrderID | BuyerName | Quantity | Product | ProcessedDate",
        f"# {'=' * 60}",
    ]
    lines += [m["row"] for m in matched]
    if not_found:
        lines.append("")
        lines.append(f"# Empty folders NOT found in {FLIPKART_REPORT_FILENAME}:")
        lines += [f"#   {name}" for name in not_found]
    lines += ["", f"# {'=' * 60}", f"Total empty orders: {empty_count}"]

    try:
        out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    except OSError as exc:
        return jsonify({"error": f"Cannot write {EMPTY_ORDER_FILENAME}: {exc}"}), 500

    log_activity("polaroid", "filter_empty_orders", json.dumps({
        "ship_folder": str(ship), "empty": empty_count,
        "matched": len(matched), "not_found": len(not_found),
    }))

    return jsonify({
        "ok": True,
        "file": str(out_path),
        "report_found": report_found,
        "empty_count": empty_count,
        "matched": matched,
        "not_found": not_found,
    })


def _send_to_recycle_bin(paths: list[Path]) -> None:
    """Move paths to the Windows Recycle Bin via SHFileOperationW."""
    if not paths:
        return
    if os.name != "nt":
        raise OSError("Recycle bin deletion is only supported on Windows.")

    import ctypes
    from ctypes import wintypes

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [
            ("hwnd", wintypes.HWND),
            ("wFunc", wintypes.UINT),
            ("pFrom", wintypes.LPCWSTR),
            ("pTo", wintypes.LPCWSTR),
            ("fFlags", ctypes.c_uint),
            ("fAnyOperationsAborted", wintypes.BOOL),
            ("hNameMappings", ctypes.c_void_p),
            ("lpszProgressTitle", wintypes.LPCWSTR),
        ]

    FO_DELETE = 3
    FOF_SILENT = 0x0004
    FOF_NOCONFIRMATION = 0x0010
    FOF_ALLOWUNDO = 0x0040
    FOF_NOERRORUI = 0x0400

    src = "\0".join(os.path.abspath(str(p)) for p in paths) + "\0\0"
    op = SHFILEOPSTRUCTW(
        None, FO_DELETE, src, None,
        FOF_SILENT | FOF_NOCONFIRMATION | FOF_ALLOWUNDO | FOF_NOERRORUI,
        False, None, None,
    )
    result = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if result != 0:
        raise OSError(f"Recycle bin delete failed (code {result}).")
    if op.fAnyOperationsAborted:
        raise OSError("Recycle bin delete was aborted.")


@polaroid_bp.route("/polaroid/reset-base", methods=["POST"])
def reset_base_folder():
    """Recycle everything inside the base folder, then recreate the
    5 fixed category folders plus ship-<n1>-<n2>-image."""
    data = request.get_json(silent=True) or {}
    base_str = get_setting(SETTING_BASE_FOLDER, "")
    if not base_str or not Path(base_str).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    try:
        n1 = int(str(data.get("n1", "")).strip())
        n2 = int(str(data.get("n2", "")).strip())
    except ValueError:
        return jsonify({"error": "Both ship-folder numbers are required."}), 400
    if not (0 <= n1 <= 999 and 0 <= n2 <= 999):
        return jsonify({"error": "Numbers must be between 0 and 999."}), 400

    base = Path(base_str)
    children = list(base.iterdir())
    try:
        _send_to_recycle_bin(children)
    except Exception as exc:
        log.exception("Base folder reset failed")
        return jsonify({"error": str(exc)}), 500

    created = _RESET_FIXED_FOLDERS + [f"ship-{n1}-{n2}-image"]
    for name in created:
        (base / name).mkdir(exist_ok=True)

    log_activity("polaroid", "reset_base_folder", json.dumps({
        "base": str(base), "recycled": len(children), "created": created,
    }))

    return jsonify({"ok": True, "base_folder": str(base),
                    "recycled": len(children), "created": created})

# ========================== WHATSAPP CHAT IMPORT ==========================                                                         
# Regex to match WhatsApp exported chat lines (various date/time formats)
_WA_MSG_RE = re.compile(
    r"^\[?\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4},?\s+\d{1,2}[:.]\d{2}"
    r"(?:[:.]\d{2})?\s*(?:AM|PM|am|pm)?\]?\s*-?\s*"
    r"([^:]+):\s*(.*)"
)

# Regex to detect order header messages: name-id or name-id-variant
_WA_ORDER_RE = re.compile(
    r"^([A-Za-z0-9_ ]+?)\s*-\s*(\d{3,5})(?:\s*-\s*(3x[23]|4x[36]))?\s*$",
    re.IGNORECASE
)

# Regex to detect attached media filenames in message text
_WA_MEDIA_RE = re.compile(
    r"([\w\-]+\.(jpg|jpeg|png|heic|heif|bmp|tiff|tif|pdf|mp4|mov|avi|mkv|webp|gif|doc|docx|zip))",
    re.IGNORECASE
)

@polaroid_bp.route("/polaroid/wa-import", methods=["POST"])
def wa_import():
    """Import WhatsApp exported chat ZIP -> create order folders with media."""
    dest_folder = request.form.get("dest_folder", "").strip()
    if not dest_folder or not os.path.isdir(dest_folder):
        return jsonify({"error": "Invalid destination folder"}), 400

    zip_file = request.files.get("zip")
    if not zip_file:
        return jsonify({"error": "No ZIP file uploaded"}), 400

    tmp_dir = tempfile.mkdtemp(prefix="wa_import_")
    try:
        zip_path = os.path.join(tmp_dir, "chat.zip")
        zip_file.save(zip_path)

        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(tmp_dir)

        # Find the chat text file (_chat.txt or chat.txt)
        chat_txt = None
        for name in os.listdir(tmp_dir):
            if name.lower().endswith(".txt") and "chat" in name.lower():
                chat_txt = os.path.join(tmp_dir, name)
                break

        if not chat_txt:
            return jsonify({"error": "No chat .txt file found in ZIP"}), 400

        # Parse the chat file
        orders = []
        current_order = None

        with open(chat_txt, "r", encoding="utf-8", errors="replace") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue

                msg_match = _WA_MSG_RE.match(line)
                if msg_match:
                    msg_text = msg_match.group(2).strip()
                    order_match = _WA_ORDER_RE.match(msg_text)

                    if order_match:
                        folder_name = msg_text.replace(" ", "")
                        current_order = {"name": folder_name, "media": []}
                        orders.append(current_order)
                        continue

                    if current_order is not None:
                        media_match = _WA_MEDIA_RE.search(msg_text)
                        if media_match:
                            current_order["media"].append(media_match.group(1))

        if not orders:
            return jsonify({"error": "No orders found in chat"}), 400

        # Create folders and copy media
        created = []
        for order in orders:
            order_dir = os.path.join(dest_folder, order["name"])
            os.makedirs(order_dir, exist_ok=True)

            copied = 0
            for media_name in order["media"]:
                src = _find_media_file(tmp_dir, media_name)
                if src:
                    dst = os.path.join(order_dir, os.path.basename(src))
                    if not os.path.exists(dst):
                        shutil.copy2(src, dst)
                        copied += 1
            created.append({"order": order["name"], "files": copied})

        return jsonify({"ok": True, "orders": created, "total": len(created)})

    except zipfile.BadZipFile:
        return jsonify({"error": "Invalid ZIP file"}), 400
    except Exception as e:
        log.exception("WhatsApp import failed")
        return jsonify({"error": str(e)}), 500
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

def _find_media_file(base_dir: str, filename: str) -> str | None:
    """Recursively search for a media file in the extracted ZIP directory."""
    for root, dirs, files in os.walk(base_dir):
        for f in files:
            if f == filename or f.lower() == filename.lower():
                return os.path.join(root, f)
    return None
_gallery_lock = threading.Lock()
_gallery_sessions: dict[str, dict] = {}
_GALLERY_TTL = 6 * 3600         # drop a scan after 6 hours
_GALLERY_MAX_SESSIONS = 12

_THUMB_DIR = os.path.join(tempfile.gettempdir(), "basa_gallery_thumbs")
os.makedirs(_THUMB_DIR, exist_ok=True)

_THUMB_PX = 360     # grid tile longest edge
_FULL_PX = 1600     # lightbox longest edge

_GALLERY_WORKERS = min(8, max(2, os.cpu_count() or 4))
_gallery_prewarm_executor = ThreadPoolExecutor(
    max_workers=_GALLERY_WORKERS,
    thread_name_prefix="gal-warm",
    initializer=lower_thread_priority,
)
_thumb_inflight_lock = threading.Lock()
_thumb_inflight: dict[str, threading.Event] = {}


def _gallery_prune_locked() -> None:
    now = time.time()
    for sid in [s for s, v in _gallery_sessions.items()
                if now - v["created"] > _GALLERY_TTL]:
        sess = _gallery_sessions.pop(sid, None)
        if sess and sess.get("cancel"):
            sess["cancel"].set()
    while len(_gallery_sessions) > _GALLERY_MAX_SESSIONS:
        oldest = min(_gallery_sessions, key=lambda k: _gallery_sessions[k]["created"])
        sess = _gallery_sessions.pop(oldest, None)
        if sess and sess.get("cancel"):
            sess["cancel"].set()


def _gallery_resolve(scan_id: str, fid: str) -> Path | None:
    """Map an opaque file id back to its path, rejecting anything outside the scan root."""
    resolved, _ = _gallery_resolve_with_stat(scan_id, fid)
    return resolved


def _gallery_resolve_with_stat(scan_id: str, fid: str) -> tuple[Path | None, tuple[int, int] | None]:
    """Resolve file path and cached (mtime_ns, size) for a scan item."""
    with _gallery_lock:
        sess = _gallery_sessions.get(scan_id)
        raw = sess["files"].get(fid) if sess else None
        stat_info = sess.get("stats", {}).get(fid) if sess else None
        root_resolved = sess.get("resolved_root") if sess else None
        root = sess["root"] if sess else None
    if not raw:
        return None, None
    p = Path(raw)
    try:
        base_resolved = Path(root_resolved) if root_resolved else Path(root).resolve()
        p.resolve().relative_to(base_resolved)
    except (ValueError, OSError):
        return None, None
    return p, stat_info

def _norm_name(value: str) -> str:
    """Lower-case and strip every non-alphanumeric char, for buyer-name matching."""
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def _flipkart_report_index(root: Path) -> dict:
    """Build {4-digit-order-code: [report entries]} from Flipkart_Orders_Report.txt.

    Looks for the report inside the scanned folder first, then in its parent,
    so a ship-date subfolder of the Flipkart base folder still resolves.
    Returns an empty dict when no report is present.
    """
    entries = []
    for folder in (root, root.parent):
        try:
            if (folder / FLIPKART_REPORT_FILENAME).is_file():
                entries = read_flipkart_report(folder)
                break
        except OSError:
            continue

    index: dict[str, list] = {}
    for e in entries:
        digits = (e.get("digits") or "").strip()
        if digits:
            index.setdefault(digits, []).append(e)
    return index


def _flipkart_match(index: dict, folder_name: str) -> dict | None:
    """Find the report row for an order folder via its 4-digit order code.

    When several orders share the same 4 digits, the buyer name in the folder
    name decides; if it matches none of them the row is treated as ambiguous
    and nothing is returned.
    """
    if not index:
        return None
    digits = _extract_order_id(folder_name)
    if not digits:
        return None
    candidates = index.get(digits) or []
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]

    folder_buyer = _norm_name(_extract_name_part(folder_name) or "")
    if folder_buyer:
        for c in candidates:
            report_buyer = _norm_name(c.get("buyer_name"))
            if report_buyer and (report_buyer == folder_buyer
                                 or report_buyer.startswith(folder_buyer)
                                 or folder_buyer.startswith(report_buyer)):
                return c
    return None
def _gallery_thumb_cache_path(src: Path, max_px: int,
                              stat_info: tuple[int, int] | None = None) -> str | None:
    """Compute a deterministic cache file path that survives server restarts."""
    if stat_info is not None:
        mtime_ns, fsize = stat_info
    else:
        try:
            st = src.stat()
            mtime_ns, fsize = st.st_mtime_ns, st.st_size
        except OSError:
            return None
    raw_key = f"{src}|{mtime_ns}|{fsize}|{max_px}".encode("utf-8", errors="surrogateescape")
    digest = hashlib.blake2b(raw_key, digest_size=12).hexdigest()
    return os.path.join(_THUMB_DIR, f"{digest}_{max_px}.jpg")


def _gallery_preview(src: Path, max_px: int,
                     stat_info: tuple[int, int] | None = None) -> str | None:
    """Return a cached downscaled JPEG for `src`, generating it fast & safely."""
    cache_path = _gallery_thumb_cache_path(src, max_px, stat_info=stat_info)
    if cache_path is None:
        return None
    if os.path.isfile(cache_path):
        return cache_path

    # Deduplicate concurrent requests/pre-warms for the exact same thumbnail
    owner = False
    with _thumb_inflight_lock:
        if os.path.isfile(cache_path):
            return cache_path
        evt = _thumb_inflight.get(cache_path)
        if evt is None:
            evt = threading.Event()
            _thumb_inflight[cache_path] = evt
            owner = True

    if not owner:
        evt.wait(timeout=30)
        return cache_path if os.path.isfile(cache_path) else None

    tmp_path = f"{cache_path}.{threading.get_ident()}.tmp"
    try:
        with _open_image(str(src)) as img:
            # Fast libjpeg DCT downscale decode before full pixel load
            if getattr(img, "format", None) == "JPEG":
                draft_px = max_px if max_px <= _THUMB_PX else int(max_px * 0.75)
                img.draft("RGB", (draft_px, draft_px))
            img = ImageOps.exif_transpose(img)
            img = _flatten_alpha(img)
            if img.mode != "RGB":
                img = img.convert("RGB")
            resample = (Image.Resampling.BILINEAR if max_px <= _THUMB_PX
                        else Image.Resampling.BICUBIC)
            img.thumbnail((max_px, max_px), resample)
            quality = 75 if max_px <= _THUMB_PX else 85
            img.save(tmp_path, "JPEG", quality=quality)
        os.replace(tmp_path, cache_path)
        return cache_path
    except Exception as exc:
        log.warning("Gallery preview failed for %s: %s", src, exc)
        try:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
        except OSError:
            pass
        return None
    finally:
        with _thumb_inflight_lock:
            _thumb_inflight.pop(cache_path, None)
        evt.set()


def _start_gallery_prewarm(scan_id: str, items: list[tuple[Path, tuple[int, int]]],
                           cancel_evt: threading.Event) -> None:
    """Pre-generate grid thumbnails in parallel in display order."""
    if not items:
        return

    def _warm_one(src: Path, stat_info: tuple[int, int]) -> None:
        if cancel_evt.is_set():
            return
        _gallery_preview(src, _THUMB_PX, stat_info=stat_info)

    def _coordinator() -> None:
        batch_size = _GALLERY_WORKERS * 4
        for i in range(0, len(items), batch_size):
            if cancel_evt.is_set():
                break
            batch = items[i:i + batch_size]
            futs = [_gallery_prewarm_executor.submit(_warm_one, src, st_info)
                    for src, st_info in batch]
            for fut in futs:
                if cancel_evt.is_set():
                    break
                try:
                    fut.result()
                except Exception:
                    pass

    threading.Thread(target=_coordinator, daemon=True,
                     name=f"gal-prewarm-{scan_id[:8]}").start()


@polaroid_bp.route("/polaroid/gallery-scan", methods=["POST"])
def gallery_scan():
    """Index every photo inside each order folder of a ship-date-image folder."""
    data = request.get_json(silent=True) or {}
    ship_folder = (data.get("ship_folder") or "").strip()
    if not ship_folder:
        return jsonify({"error": "ship_folder is required."}), 400

    root = Path(os.path.normpath(ship_folder))
    if not root.is_dir():
        return jsonify({"error": f"Folder not found: {ship_folder}"}), 400

    scan_id = uuid.uuid4().hex
    resolved_root = str(root.resolve())
    files: dict[str, str] = {}
    stats_map: dict[str, tuple[int, int]] = {}
    prewarm_items: list[tuple[Path, tuple[int, int]]] = []
    orders: list[dict] = []
    report_index = _flipkart_report_index(root)

    try:
        order_dirs = [
            Path(entry.path)
            for entry in sorted(os.scandir(root), key=lambda e: e.name.lower())
            if entry.is_dir() and entry.name.lower() != "whatsapp"
        ]
    except OSError as exc:
        return jsonify({"error": f"Cannot read folder: {exc}"}), 400

    for d in order_dirs:
        try:
            img_entries = natsorted(
                [e for e in os.scandir(d)
                 if e.is_file() and os.path.splitext(e.name)[1].lower() in _IMAGE_EXTS],
                key=lambda e: e.name.lower(),
            )
        except OSError:
            continue
        if not img_entries:
            continue
        entries = []
        for entry in img_entries:
            fid = uuid.uuid4().hex[:16]
            fpath = Path(entry.path)
            files[fid] = entry.path
            try:
                st = entry.stat()
                size = st.st_size
                stat_info = (st.st_mtime_ns, st.st_size)
                stats_map[fid] = stat_info
                prewarm_items.append((fpath, stat_info))
            except OSError:
                size = 0
            entries.append({"id": fid, "name": entry.name, "size": size})
        entry_meta = _flipkart_match(report_index, d.name)
        orders.append({
            "folder": d.name,
            "order_id": _extract_order_id(d.name) or "",
            "count": len(entries),
            "buyer_name": (entry_meta or {}).get("buyer_name", ""),
            "quantity": (entry_meta or {}).get("quantity", ""),
            "product": (entry_meta or {}).get("product", ""),
            "files": entries,
        })

    cancel_evt = threading.Event()
    with _gallery_lock:
        _gallery_sessions[scan_id] = {
            "root": str(root),
            "resolved_root": resolved_root,
            "files": files,
            "stats": stats_map,
            "cancel": cancel_evt,
            "created": time.time(),
        }
        _gallery_prune_locked()

    _start_gallery_prewarm(scan_id, prewarm_items, cancel_evt)

    return jsonify({
        "scan_id": scan_id,
        "ship_folder": root.name,
        "orders": orders,
        "total_orders": len(orders),
        "total_photos": len(files),
        "has_flipkart_report" : bool(report_index),
    })


@polaroid_bp.route("/polaroid/gallery-close/<scan_id>", methods=["POST"])
def gallery_close(scan_id: str):
    """Cancel background thumbnail pre-warming when the user closes Gallery."""
    with _gallery_lock:
        sess = _gallery_sessions.get(scan_id)
        if sess and sess.get("cancel"):
            sess["cancel"].set()
    return jsonify({"ok": True})


@polaroid_bp.route("/polaroid/gallery-thumb/<scan_id>/<fid>")
def gallery_thumb(scan_id: str, fid: str):
    src, stat_info = _gallery_resolve_with_stat(scan_id, fid)
    if src is None or not src.is_file():
        return jsonify({"error": "Not found"}), 404
    size = _FULL_PX if request.args.get("full") == "1" else _THUMB_PX
    out = _gallery_preview(src, size, stat_info=stat_info)
    if out is None:
        return jsonify({"error": "Preview failed"}), 500
    return send_file(out, mimetype="image/jpeg", conditional=True, max_age=3600)


@polaroid_bp.route("/polaroid/gallery-delete", methods=["POST"])
def gallery_delete():
    """Permanently delete the selected photos from their order folders."""
    data = request.get_json(silent=True) or {}
    scan_id = (data.get("scan_id") or "").strip()
    ids = data.get("ids") or []
    if not scan_id or not isinstance(ids, list) or not ids:
        return jsonify({"error": "scan_id and ids are required."}), 400

    deleted, failed = [], []
    for fid in ids:
        src = _gallery_resolve(scan_id, str(fid))
        if src is None:
            failed.append({"id": fid, "reason": "not in this scan"})
            continue
        try:
            src.unlink()
            deleted.append(fid)
            log.info("Gallery deleted: %s", src)
        except FileNotFoundError:
            deleted.append(fid)    # already gone - treat as success
        except OSError as exc:
            failed.append({"id": fid, "reason": str(exc)})

    if deleted:
        with _gallery_lock:
            sess = _gallery_sessions.get(scan_id)
            if sess:
                for fid in deleted:
                    sess["files"].pop(fid, None)
                    sess.get("stats", {}).pop(fid, None)
            log_activity("polaroid", "gallery_delete", f"{len(deleted)} photo(s)")

    return jsonify({"ok": True, "deleted": deleted,
                    "deleted_count": len(deleted), "failed": failed})