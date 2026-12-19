import logging
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from flask import Blueprint, jsonify, request

from db import get_setting, log_activity
from flipkart_orders import REPORT_FILENAME as FK_REPORT_FILENAME
from flipkart_orders import read_report_entries

fk_final_report_bp = Blueprint("fk_final_report", __name__)
log = logging.getLogger("fk_final_report")

FINAL_REPORT_FILENAME = "Final_FLIPKART_PROCESSED_REPORT.txt"

_IGNORED_FILES = {"thumbs.db", "desktop.ini", ".ds_store"}
_ORDER_ID_RE = re.compile(r"-(\d{4})(?:-|_|$)")
_VARIANT_RE = re.compile(r"(4x6|3x2|3x3|4x4|5x7|magnet|poster|4x3)", re.IGNORECASE)
_DIM_RE = re.compile(r"(\d)\s*[xX×]\s*(\d)")

# Display order for Type-Wise Split-Up
_TYPE_ORDER = {
    "18 Photo": 0,
    "36 Photo": 1,
    "54 Photo": 2,
    "4x6 - 27 Photo": 3,
}


def _norm_name(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def _extract_oid4(folder_name: str) -> str | None:
    m = _ORDER_ID_RE.search(folder_name)
    return m.group(1) if m else None


def _extract_buyer_part(folder_name: str) -> str:
    clean = re.sub(r"^flipkart[-_\s]*", "", folder_name, flags=re.IGNORECASE)
    m = _ORDER_ID_RE.search(clean)
    if not m:
        return clean.strip("-_ ")
    return clean[:m.start()].strip("-_ ")


def _count_real_files(folder: Path) -> int:
    count = 0
    try:
        for p in folder.rglob("*"):
            if p.is_file() and p.name.lower() not in _IGNORED_FILES:
                count += 1
    except OSError:
        pass
    return count


def _detect_variant(folder_name: str, product_text: str = "", in_4x6_folder: bool = False) -> str:
    if in_4x6_folder:
        return "4x6"

    for src in (product_text or "", folder_name or ""):
        norm = _DIM_RE.sub(r"\1x\2", src)
        low = norm.lower()
        if "magnet" in low:
            return "magnet"
        if "poster" in low:
            return "poster"
        m = _VARIANT_RE.search(low)
        if m:
            return m.group(1).lower()

    return "4x3"


def _detect_product_type(product_text: str = "", variant: str = "4x3") -> str:
    """Map Flipkart product title + variant to business pack type."""
    norm = _DIM_RE.sub(r"\1x\2", product_text or "").strip()
    low = norm.lower()

    if variant == "4x6" or "4x6" in low:
        return "4x6 - 27 Photo"
    if "paper wall" in low or "pixluv paper" in low:
        return "18 Photo"
    if re.search(r"\b54\b", low):
        return "54 Photo"
    if re.search(r"\b36\b", low):
        return "36 Photo"
    if re.search(r"\b18\b", low):
        return "18 Photo"
    if re.search(r"\b27\b", low):
        return "27 Photo"

    # Generic fallback for any other numeric pack size in title
    m = re.search(r"\b(\d+)\b", re.sub(r"\b\d+x\d+\b", " ", low))
    if m:
        return f"{m.group(1)} Photo"
    return norm if norm else "Other"


def _load_fk_report_index(base_folder: Path, ship_1_1: Path) -> tuple[dict[str, list[dict]], Path | None]:
    """Load Flipkart_Orders_Report.txt from ship-1-1-image or base_folder."""
    for candidate in (ship_1_1, base_folder):
        rpt = candidate / FK_REPORT_FILENAME
        if rpt.is_file():
            entries = read_report_entries(candidate)
            idx: dict[str, list[dict]] = defaultdict(list)
            for e in entries:
                d = (e.get("digits") or "").strip()
                if d:
                    idx[d].append(e)
            return idx, rpt
    return {}, None


def _match_report_entry(index: dict[str, list[dict]], folder_name: str) -> dict | None:
    digits = _extract_oid4(folder_name)
    if not digits:
        return None
    candidates = index.get(digits) or []
    if not candidates:
        return None

    buyer_norm = _norm_name(_extract_buyer_part(folder_name))
    if buyer_norm:
        for c in candidates:
            if _norm_name(c.get("buyer_name", "")) == buyer_norm:
                return c
        for c in candidates:
            rb = _norm_name(c.get("buyer_name", ""))
            if rb and (rb.startswith(buyer_norm) or buyer_norm.startswith(rb)):
                return c

    if len(candidates) == 1:
        return candidates[0]
    return None


def _resolve_base_folder(explicit_base: str = "") -> Path | None:
    if explicit_base and Path(explicit_base).is_dir():
        return Path(explicit_base)
    for key in ("reports_base_folder", "polaroid_base_folder", "m1_base_folder"):
        val = get_setting(key, "")
        if val and Path(val).is_dir():
            return Path(val)
    return None


def generate_final_flipkart_report(base_folder: Path | str) -> dict:
    """Scan ship-1-1-image & Flipkart folders in ship-4-6-image, match against
    Flipkart_Orders_Report.txt, and write Final_FLIPKART_PROCESSED_REPORT.txt."""
    base = Path(base_folder)
    ship_1_1 = base / "ship-1-1-image"
    ship_4_6 = base / "ship-4-6-image"
    ship_1_1_out = base / "ship-1-1-output"

    report_index, fk_report_path = _load_fk_report_index(base, ship_1_1)

    records: dict[str, dict] = {}

    def _add_folder(d: Path, source_folder: str, is_4x6_dir: bool):
        fname = d.name
        if fname.lower() == "whatsapp":
            return

        entry = _match_report_entry(report_index, fname)
        if is_4x6_dir and entry is None and not fname.lower().startswith("flipkart"):
            return

        file_count = _count_real_files(d)
        is_processed = file_count > 0
        oid4 = _extract_oid4(fname) or (entry.get("digits") if entry else "") or "—"
        full_oid = (entry or {}).get("order_id", "") or oid4
        buyer = (entry or {}).get("buyer_name", "") or _extract_buyer_part(fname) or fname
        product = (entry or {}).get("product", "")
        qty = (entry or {}).get("quantity", "1")
        variant = _detect_variant(fname, product, in_4x6_folder=is_4x6_dir)
        product_type = _detect_product_type(product, variant)

        key = full_oid if full_oid != "—" else f"{oid4}:{_norm_name(buyer)}"
        rec = {
            "order_id": full_oid,
            "oid4": oid4,
            "buyer": buyer,
            "variant": variant,
            "product_type": product_type,
            "quantity": qty,
            "product": product or "—",
            "folder": fname,
            "source": source_folder,
            "file_count": file_count,
            "status": "PROCESSED" if is_processed else "EMPTY_CANCELLED",
            "matched_in_report": entry is not None,
        }

        if key in records:
            if not is_processed and records[key]["status"] == "PROCESSED":
                return
        records[key] = rec

    if ship_1_1.is_dir():
        for d in sorted(ship_1_1.iterdir(), key=lambda p: p.name.lower()):
            if d.is_dir():
                _add_folder(d, "ship-1-1-image", is_4x6_dir=False)

    if ship_4_6.is_dir():
        for d in sorted(ship_4_6.iterdir(), key=lambda p: p.name.lower()):
            if d.is_dir():
                _add_folder(d, "ship-4-6-image", is_4x6_dir=True)

    all_orders = list(records.values())
    processed_orders = [r for r in all_orders if r["status"] == "PROCESSED"]
    empty_orders = [r for r in all_orders if r["status"] == "EMPTY_CANCELLED"]

    # Variant-wise split-up
    variant_stats: dict[str, dict[str, int]] = defaultdict(lambda: {"processed": 0, "empty": 0, "total": 0})
    # Type-wise split-up (18 Photo, 36 Photo, 54 Photo, 4x6 - 27 Photo, etc.)
    type_stats: dict[str, dict[str, int]] = defaultdict(lambda: {"processed": 0, "empty": 0, "total": 0})

    for r in all_orders:
        v = r["variant"]
        t = r["product_type"]
        variant_stats[v]["total"] += 1
        type_stats[t]["total"] += 1
        if r["status"] == "PROCESSED":
            variant_stats[v]["processed"] += 1
            type_stats[t]["processed"] += 1
        else:
            variant_stats[v]["empty"] += 1
            type_stats[t]["empty"] += 1

    out_dir = ship_1_1_out if ship_1_1_out.is_dir() else (ship_1_1 if ship_1_1.is_dir() else base)
    out_path = out_dir / FINAL_REPORT_FILENAME

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        "=" * 78,
        "       FINAL FLIPKART PROCESSED REPORT",
        "=" * 78,
        f"  Generated          : {now_str}",
        f"  Base Folder        : {base}",
        f"  FK Report Source   : {fk_report_path.name if fk_report_path else 'Not Found'}",
        "",
        "-" * 78,
        "  DAILY SUMMARY",
        "-" * 78,
        f"  Total Flipkart Orders      : {len(all_orders)}",
        f"  Total Processed Orders     : {len(processed_orders)}",
        f"  Total Empty / Cancelled    : {len(empty_orders)}",
        "",
        "-" * 78,
        "  VARIANT-WISE SPLIT-UP",
        "-" * 78,
        f"  {'Variant':<16} | {'Processed':>10} | {'Empty/Cancel':>12} | {'Total':>8}",
        "  " + "-" * 56,
    ]

    for v in sorted(variant_stats.keys()):
        s = variant_stats[v]
        lines.append(f"  {v:<16} | {s['processed']:>10} | {s['empty']:>12} | {s['total']:>8}")
    lines.append("  " + "-" * 56)
    lines.append(f"  {'TOTAL':<16} | {len(processed_orders):>10} | {len(empty_orders):>12} | {len(all_orders):>8}")
    lines.append("")

    lines.extend([
        "-" * 78,
        "  TYPE-WISE SPLIT-UP",
        "-" * 78,
        f"  {'Product Type':<22} | {'Processed':>10} | {'Empty/Cancel':>12} | {'Total':>8}",
        "  " + "-" * 62,
    ])
    sorted_types = sorted(type_stats.keys(), key=lambda k: (_TYPE_ORDER.get(k, 99), k.lower()))
    for t in sorted_types:
        s = type_stats[t]
        lines.append(f"  {t:<22} | {s['processed']:>10} | {s['empty']:>12} | {s['total']:>8}")
    lines.append("  " + "-" * 62)
    lines.append(f"  {'TOTAL':<22} | {len(processed_orders):>10} | {len(empty_orders):>12} | {len(all_orders):>8}")
    lines.append("")

    lines.append("-" * 78)
    lines.append(f"  PROCESSED ORDERS ({len(processed_orders)})")
    lines.append("-" * 78)
    for i, r in enumerate(processed_orders, 1):
        lines.append(
            f"  {i:3}. {r['order_id']} | {r['buyer']} | {r['variant']} | "
            f"{r['product_type']} | {r['file_count']} files | {r['source']}/{r['folder']}"
        )
    if not processed_orders:
        lines.append("  (none)")
    lines.append("")

    lines.append("-" * 78)
    lines.append(f"  EMPTY / CANCELLED ORDERS ({len(empty_orders)})")
    lines.append("-" * 78)
    for i, r in enumerate(empty_orders, 1):
        lines.append(
            f"  {i:3}. {r['order_id']} | {r['buyer']} | {r['variant']} | "
            f"{r['product_type']} | 0 files | {r['source']}/{r['folder']}"
        )
    if not empty_orders:
        lines.append("  (none)")
    lines.append("")
    lines.append("=" * 78)

    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    log.info("Generated %s (%d processed, %d empty)", out_path, len(processed_orders), len(empty_orders))

    log_activity("reports", "generate_final_flipkart_report",
                 f"{len(processed_orders)} processed, {len(empty_orders)} empty -> {out_path}")

    return {
        "ok": True,
        "report_path": str(out_path),
        "rel_path": out_path.relative_to(base).as_posix(),
        "total_orders": len(all_orders),
        "processed": len(processed_orders),
        "empty_cancelled": len(empty_orders),
        "variants": dict(variant_stats),
        "types": dict(type_stats),
    }


@fk_final_report_bp.route("/reports/generate-flipkart-final", methods=["POST"])
def route_generate_fk_final():
    data = request.get_json(silent=True) or {}
    base = _resolve_base_folder((data.get("base_folder") or "").strip())
    if base is None:
        return jsonify({"error": "Base folder not set or not found."}), 400
    try:
        res = generate_final_flipkart_report(base)
        return jsonify(res)
    except Exception as exc:
        log.exception("Failed to generate Final Flipkart Processed Report")
        return jsonify({"error": str(exc)}), 500