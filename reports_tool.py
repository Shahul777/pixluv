import os
import re
from datetime import datetime
from pathlib import Path

from flask import Blueprint, jsonify, request, send_file

from db import get_setting, set_setting

reports_bp = Blueprint("reports", __name__)

SETTING_BASE_FOLDER = "reports_base_folder"

# Report filename -> metadata
REPORT_TYPES = {
    "amazondownload_report.txt": {
        "type": "amazon_download",
        "title": "Amazon Download Report",
        "module": "amazon_download.py",
        "icon": "ri-amazon-line",
        "color": "#fbbf24",
    },
    "extract_image_report.txt": {
        "type": "extract_image",
        "title": "Extract Image Report",
        "module": "polaroid_tool.py",
        "icon": "ri-archive-drawer-line",
        "color": "#fda4af",
    },
    "pdf_output_report.txt": {
        "type": "pdf_output",
        "title": "PDF Output & Boards Report",
        "module": "app.py",
        "icon": "ri-file-copy-2-line",
        "color": "#38bdf8",
    },
    "amazon_label_report.txt": {
        "type": "amazon_label",
        "title": "Amazon Label Matching Report",
        "module": "app.py",
        "icon": "ri-barcode-box-line",
        "color": "#34d399",
    },
    "flipkart_label_report.txt": {
        "type": "flipkart_label",
        "title": "Flipkart Label Matching Report",
        "module": "app.py",
        "icon": "ri-barcode-box-line",
        "color": "#60a5fa",
    },
    "flipkart_orders_report.txt": {
        "type": "flipkart_orders",
        "title": "Flipkart Orders Report",
        "module": "flipkart_orders.py",
        "icon": "ri-shopping-bag-3-line",
        "color": "#60a5fa",
    },
    "flipkart_emptyorder.txt": {
        "type": "flipkart_empty",
        "title": "Flipkart Empty Orders Report",
        "module": "polaroid_tool.py",
        "icon": "ri-inbox-unarchive-line",
        "color": "#f87171",
    },
    "final_flipkart_processed_report.txt": {
        "type": "flipkart_final_processed",
        "title": "Final Flipkart Processed Report",
        "module": "flipkart_final_report.py",
        "icon": "ri-checkbox-multiple-line",
        "color": "#34d399",
    },
    "amazon_emptyorder.txt": {
        "type": "amazon_empty",
        "title": "Amazon Empty / Not Processed Orders",
        "module": "amazon_empty_report.py",
        "icon": "ri-inbox-unarchive-line",
        "color": "#f87171",
    },
    "wetransfer_report.txt": {
        "type": "wetransfer",
        "title": "WeTransfer Upload Report",
        "module": "wetransfer_upload.py",
        "icon": "ri-upload-cloud-2-line",
        "color": "#a78bfa",
    },
}

CATEGORIES = {
    "flipkart": {"label": "Flipkart Orders", "tag": "ship-1-1", "color": "#60a5fa"},
    "amazon": {"label": "Amazon Orders", "tag": "ship-DD-MM", "color": "#fbbf24"},
    "amazon_wa": {"label": "Amazon WhatsApp", "tag": "ship-3-3", "color": "#4ade80"},
    "orders_4x6": {"label": "4x6 Orders", "tag": "ship-4-6", "color": "#c084fc"},
    "other": {"label": "Other / Base", "tag": "base", "color": "#94a3b8"},
}

_SHIP_NUM_RE = re.compile(r"^ship[-_](\d+)[-_](\d+)[-_](image|output)$", re.IGNORECASE)


def _get_effective_base() -> str:
    for key in (SETTING_BASE_FOLDER, "polaroid_base_folder", "m1_base_folder"):
        val = get_setting(key, "")
        if val and Path(val).is_dir():
            return val
    return get_setting(SETTING_BASE_FOLDER, "")


def _classify_folder(rel_parts: tuple[str, ...], report_type: str) -> tuple[str, str]:
    """Return (category_key, top_folder_name) from path parts relative to base."""
    top = rel_parts[0] if len(rel_parts) > 1 else "(Base Folder)"
    low = top.lower()

    m = _SHIP_NUM_RE.match(low)
    if m:
        pair = f"{int(m.group(1))}-{int(m.group(2))}"
        if pair == "1-1":
            return "flipkart", top
        if pair == "3-3":
            return "amazon_wa", top
        if pair == "4-6":
            return "orders_4x6", top
        return "amazon", top

    # Fallback based on report type when stored directly in base folder
    if report_type in ("flipkart_orders", "flipkart_empty", "flipkart_label", "flipkart_final_processed"):
        return "flipkart", top
    if report_type in ("amazon_download", "amazon_label", "amazon_empty"):
        return "amazon", top
    return "other", top


def _safe_int(val: str, default: int = 0) -> int:
    try:
        return int(re.sub(r"[^\d-]", "", str(val)))
    except Exception:
        return default


# ==================== INDIVIDUAL REPORT PARSERS ====================

def _parse_pdf_output(text: str) -> dict:
    lines = text.splitlines()
    stats = {"orders": 0, "total_boards": 0, "4x3": 0, "3x2": 0, "3x3": 0, "4x6": 0}
    rows = []
    repeated = []
    in_table = False
    in_repeated = False
    cur_rep_oid = None

    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        if line.startswith("Orders:"):
            stats["orders"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Total Boards:"):
            stats["total_boards"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("4x3 Boards:"):
            stats["4x3"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("3x2 Boards:"):
            stats["3x2"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("3x3 Boards:"):
            stats["3x3"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("4x6 Boards:"):
            stats["4x6"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Order ID\t"):
            in_table = True
            in_repeated = False
            continue
        elif "REPEATED ORDER ID" in line.upper():
            in_table = False
            in_repeated = True
            continue
        elif in_repeated:
            if line.startswith("---"):
                continue
            if line.startswith("Order ID"):
                cur_rep_oid = line.replace("Order ID", "").replace(":", "").strip()
            elif line.startswith("-") and cur_rep_oid:
                repeated.append(f"Order {cur_rep_oid}: {line.lstrip('- ').strip()}")
        elif in_table and "\t" in raw:
            parts = raw.split("\t")
            if len(parts) >= 3:
                rows.append([parts[0].strip(), parts[1].strip(), parts[2].strip()])

    alerts = []
    if repeated:
        alerts.append({
            "level": "warn",
            "title": f"Repeated Order IDs ({len(repeated)} files)",
            "items": repeated,
        })

    return {
        "kpis": [
            {"label": "Unique Orders", "value": stats["orders"], "color": "#38bdf8"},
            {"label": "Total Boards", "value": stats["total_boards"], "color": "#a78bfa"},
            {"label": "4x3 Boards", "value": stats["4x3"], "color": "#34d399"},
            {"label": "3x2 / 3x3 / 4x6", "value": f"{stats['3x2']} / {stats['3x3']} / {stats['4x6']}", "color": "#fbbf24"},
        ],
        "quick_summary": f"{stats['orders']} orders · {stats['total_boards']} boards",
        "metrics": stats,
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Board Variant Distribution",
            "labels": ["4x3", "3x2", "3x3", "4x6"],
            "values": [stats["4x3"], stats["3x2"], stats["3x3"], stats["4x6"]],
            "colors": ["#8b5cf6", "#38bdf8", "#34d399", "#fbbf24"],
        },
        "tables": [
            {"title": "Orders & Board Counts", "columns": ["Order ID", "Variant", "Boards"], "rows": rows}
        ],
    }


def _build_amazon_buyer_lookup(base_path: Path | None) -> dict[str, str]:
    """Build {oid4: buyer_name} from amazonDownload_report.txt & Amazon ship folders."""
    lookup: dict[str, str] = {}
    if not base_path or not base_path.is_dir():
        return lookup

    oid_full_re = re.compile(r"\d{3}-\d{7}-\d{7}")
    oid4_re = re.compile(r"-(\d{4})(?:-|_|$)")

    rpts = [base_path / "amazonDownload_report.txt"]
    try:
        for sub in base_path.iterdir():
            if sub.is_dir() and "image" in sub.name.lower() and not sub.name.lower().startswith("ship-1-1"):
                rpts.append(sub / "amazonDownload_report.txt")
                for od in sub.iterdir():
                    if not od.is_dir():
                        continue
                    m = oid4_re.search(od.name)
                    if m:
                        oid4 = m.group(1)
                        buyer = od.name[:m.start()].replace("_", " ").strip("-_ ")
                        if buyer and oid4 not in lookup:
                            lookup[oid4] = buyer
    except OSError:
        pass

    for rpt in rpts:
        if not rpt.is_file():
            continue
        try:
            for line in rpt.read_text(encoding="utf-8", errors="replace").splitlines():
                m = oid_full_re.search(line)
                if not m:
                    continue
                oid4 = m.group(0)[-4:]
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 2 and parts[1] and parts[1] != "?":
                    lookup[oid4] = parts[1]
        except OSError:
            continue
    return lookup


def _format_unique_repeated_entry(oid: str, filename: str) -> tuple[str, str]:
    """Convert '64_Nikita vishnoi-5906-8955524212-72 Photos-(1_4).pdf'
    -> (buyer_norm_key, 'Order 5906: 64_Nikita vishnoi-5906')."""
    stem = Path(filename).stem
    m = re.search(rf"-{re.escape(oid)}(?:-|_|$)", stem)
    short = stem[:m.end()].rstrip("-_") if m else stem
    buyer_only = re.sub(r"^\d+_", "", short)
    buyer_only = re.sub(rf"-{re.escape(oid)}$", "", buyer_only)
    buyer_key = re.sub(r"[^a-z0-9]", "", buyer_only.lower()) or short.lower()
    return buyer_key, f"Order {oid}: {short}"


def _parse_label_report(text: str, report_type: str = "amazon_label", base_path: Path | None = None) -> dict:
    lines = text.splitlines()
    meta = {
        "date": "", "label_pdf": "", "output_folder": "",
        "processed": 0, "output_ids": 0, "matched": 0, "missed": 0, "excess": 0,
    }
    matched_rows, missed_rows, excess_rows, unreadable_rows = [], [], [], []
    repeated_items: list[str] = []
    seen_repeated_buyers: set[tuple[str, str]] = set()
    section = None
    cur_rep_oid = None

    buyer_lookup = _build_amazon_buyer_lookup(base_path) if report_type == "amazon_label" else {}

    for raw in lines:
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue
        if line.startswith("Date:"):
            meta["date"] = line.split(":", 1)[1].strip()
        elif line.startswith("Label PDF:"):
            meta["label_pdf"] = line.split(":", 1)[1].strip()
        elif line.startswith("Output Folder:"):
            meta["output_folder"] = line.split(":", 1)[1].strip()
        elif line.startswith("Total labels processed:"):
            meta["processed"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Total output order IDs:"):
            meta["output_ids"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Matched (numbered):"):
            meta["matched"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Missed (no label found):"):
            meta["missed"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Excess (label only):"):
            meta["excess"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("MATCHED ORDERS"):
            section = "matched"
        elif line.startswith("MISSED ORDERS"):
            section = "missed"
        elif line.startswith("EXCESS LABELS"):
            section = "excess"
        elif line.startswith("UNREADABLE LABEL POSITIONS"):
            section = "unreadable"
        elif "REPEATED ORDER ID" in line.upper():
            section = "repeated"
        elif section == "matched":
            m = re.match(r"(\d+)\.\s*->\s*(\S+)", line)
            if m:
                matched_rows.append([m.group(1), m.group(2), "Matched"])
        elif section == "missed":
            m = re.match(r"(\d+)\.\s*->\s*(\S+)", line)
            if m:
                missed_rows.append([m.group(1), m.group(2), "NO LABEL"])
        elif section == "excess":
            oid = line.split()[0]
            buyer = buyer_lookup.get(oid, "")
            excess_rows.append([oid, buyer or "—", "NO OUTPUT PDF"])
        elif section == "unreadable":
            unreadable_rows.append([line])
        elif section == "repeated":
            if line.startswith("Order ID"):
                cur_rep_oid = line.replace("Order ID", "").replace(":", "").strip()
            elif line.startswith("-") and cur_rep_oid:
                fname = line.lstrip("- ").strip()
                if report_type == "amazon_label":
                    buyer_key, label_str = _format_unique_repeated_entry(cur_rep_oid, fname)
                    if (cur_rep_oid, buyer_key) not in seen_repeated_buyers:
                        seen_repeated_buyers.add((cur_rep_oid, buyer_key))
                        repeated_items.append(label_str)
                else:
                    repeated_items.append(f"Order {cur_rep_oid}: {fname}")

    alerts = []
    # For Amazon label reports, only show Excess Labels (with buyer name) & Repeated Order IDs (unique buyers)
    if report_type != "amazon_label" and missed_rows:
        alerts.append({
            "level": "danger",
            "title": f"Missed Labels ({len(missed_rows)}) — Output PDF exists, no label found",
            "items": [f"#{r[0]} → Order {r[1]}" for r in missed_rows],
        })
    if excess_rows:
        alerts.append({
            "level": "warn",
            "title": f"Excess Labels ({len(excess_rows)}) — Label exists, no output PDF",
            "items": [
                f"Order {r[0]} — {r[1]}" if r[1] != "—" else f"Order {r[0]}"
                for r in excess_rows
            ],
        })
    if report_type != "amazon_label" and unreadable_rows:
        alerts.append({
            "level": "warn",
            "title": f"Unreadable Label Positions ({len(unreadable_rows)})",
            "items": [r[0] for r in unreadable_rows],
        })
    if repeated_items:
        alerts.append({
            "level": "warn",
            "title": f"Repeated Order IDs ({len(repeated_items)})",
            "items": repeated_items,
        })

    rate = round((meta["matched"] / meta["output_ids"]) * 100, 1) if meta["output_ids"] else 0.0
    tables = [
        {"title": f"Matched ({len(matched_rows)})", "columns": ["Serial #", "Order ID", "Status"], "rows": matched_rows},
    ]
    if report_type != "amazon_label" and missed_rows:
        tables.append({"title": f"Missed ({len(missed_rows)})", "columns": ["Serial #", "Order ID", "Issue"], "rows": missed_rows})
    if excess_rows:
        tables.append({"title": f"Excess ({len(excess_rows)})", "columns": ["Order ID", "Buyer Name", "Issue"], "rows": excess_rows})

    return {
        "kpis": [
            {"label": "Matched", "value": meta["matched"], "color": "#34d399"},
            {"label": "Missed", "value": meta["missed"], "color": "#f87171" if meta["missed"] else "#94a3b8"},
            {"label": "Excess", "value": meta["excess"], "color": "#fbbf24" if meta["excess"] else "#94a3b8"},
            {"label": "Match Rate", "value": f"{rate}%", "color": "#38bdf8"},
        ],
        "quick_summary": f"{meta['matched']}/{meta['output_ids']} matched · {meta['excess']} excess",
        "metrics": meta,
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Label Matching Breakdown",
            "labels": ["Matched", "Missed", "Excess", "Unreadable"],
            "values": [meta["matched"], meta["missed"], meta["excess"], len(unreadable_rows)],
            "colors": ["#10b981", "#ef4444", "#f59e0b", "#64748b"],
        },
        "tables": tables,
    }


def _parse_extract_image(text: str) -> dict:
    lines = text.splitlines()
    total_orders = 0
    total_images = 0
    wa_moved = 0
    order_rows = []
    odd_rows = []
    repeated_items = []
    section = "header"
    cur_rep_oid = None

    for raw in lines:
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue
        if line.startswith("Total Orders:"):
            total_orders = _safe_int(line.split(":", 1)[1])
        elif line.startswith("WhatsApp Items Moved"):
            wa_moved = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Order Folder") and "Short By" not in line:
            section = "orders"
            continue
        elif "PHOTO COUNT NOT A MULTIPLE OF 9" in line.upper():
            section = "odd"
            continue
        elif "REPEATED ORDER ID" in line.upper():
            section = "repeated"
            continue
        elif line == "Details:":
            section = "details"
            continue
        elif section == "orders":
            if line.startswith("TOTAL"):
                parts = line.split()
                total_images = _safe_int(parts[-1]) if parts else total_images
                section = "after_orders"
                continue
            m = re.match(r"^(\S.+?)\s+(\d{4}|)\s*(\d+)\s*$", line)
            if m:
                order_rows.append([m.group(1).strip(), m.group(2).strip() or "—", m.group(3).strip()])
        elif section == "odd":
            if line.startswith("Order Folder") or line.startswith("Orders needing"):
                continue
            m = re.match(r"^(\S.+?)\s+(\d{4}|)\s*(\d+)\s+(\d+)\s*$", line)
            if m:
                odd_rows.append([m.group(1).strip(), m.group(2).strip() or "—", m.group(3).strip(), m.group(4).strip()])
        elif section == "repeated":
            if line.startswith("Order ID"):
                cur_rep_oid = line.replace("Order ID", "").replace(":", "").strip()
            elif line.startswith("-") and cur_rep_oid:
                repeated_items.append(f"Order {cur_rep_oid}: {line.lstrip('- ').strip()}")

    if not total_images and order_rows:
        total_images = sum(_safe_int(r[2]) for r in order_rows)

    alerts = []
    if odd_rows:
        alerts.append({
            "level": "warn",
            "title": f"Photo Count Not a Multiple of 9 ({len(odd_rows)} orders)",
            "items": [f"{r[0]} ({r[2]} photos, short by {r[3]})" for r in odd_rows],
        })
    if repeated_items:
        alerts.append({
            "level": "danger",
            "title": f"Repeated Order IDs ({len(repeated_items)})",
            "items": repeated_items,
        })

    ok_orders = max(0, len(order_rows) - len(odd_rows))
    tables = [
        {"title": f"All Orders ({len(order_rows)})", "columns": ["Order Folder", "Order ID", "Images"], "rows": order_rows},
    ]
    if odd_rows:
        tables.insert(0, {"title": f"Not Multiple of 9 ({len(odd_rows)})", "columns": ["Order Folder", "Order ID", "Images", "Short By"], "rows": odd_rows})

    return {
        "kpis": [
            {"label": "Total Orders", "value": total_orders or len(order_rows), "color": "#38bdf8"},
            {"label": "Total Images", "value": total_images, "color": "#a78bfa"},
            {"label": "Odd Counts (!= 9x)", "value": len(odd_rows), "color": "#fbbf24" if odd_rows else "#34d399"},
            {"label": "WA Moved", "value": wa_moved, "color": "#4ade80"},
        ],
        "quick_summary": f"{total_orders or len(order_rows)} orders · {total_images} images · {len(odd_rows)} odd",
        "metrics": {"orders": total_orders or len(order_rows), "images": total_images, "odd": len(odd_rows)},
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Photo Count Health (Multiple of 9)",
            "labels": ["Complete Sets (9x)", "Needs Attention (Odd)"],
            "values": [ok_orders, len(odd_rows)],
            "colors": ["#10b981", "#f59e0b"],
        },
        "tables": tables,
    }


def _parse_amazon_download(text: str) -> dict:
    lines = text.splitlines()
    stats = {
        "total_run": 0, "downloaded": 0, "skipped": 0, "errors": 0,
        "unresolved_errors": 0, "total_runs": 1, "ship_day": "", "all_processed": 0,
    }
    processed_rows = []
    new_rows = []
    unresolved_rows = []
    error_log_rows = []
    run_history_rows = []
    wa_rows = []
    special_items = []
    folder_alert_items = []
    section = None
    has_combined = False

    for raw in lines:
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue
        if line.startswith("Ship Day"):
            stats["ship_day"] = line.split(":", 1)[1].strip()
        elif line.startswith("Total Runs"):
            stats["total_runs"] = max(1, _safe_int(line.split(":", 1)[1], 1))
            has_combined = True
        elif line.startswith("Total orders this run"):
            stats["total_run"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Downloaded (new)"):
            stats["downloaded"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Skipped (already in report)"):
            stats["skipped"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Errors") and not line.startswith("Errors:"):
            stats["errors"] = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Unresolved errors"):
            stats["unresolved_errors"] = _safe_int(line.split(":", 1)[1])
            has_combined = True
        elif line.startswith("LAST RUN SUMMARY") or line.startswith("COMBINED SUMMARY"):
            section = None
            if line.startswith("COMBINED SUMMARY"):
                has_combined = True
            continue
        elif line.startswith("RUN HISTORY"):
            section = "history"
            has_combined = True
            continue
        elif line.startswith("UNRESOLVED ERRORS"):
            section = "unresolved"
            has_combined = True
            continue
        elif line.startswith("ERROR LOG ACROSS ALL RUNS"):
            section = "error_log"
            has_combined = True
            continue
        elif line.startswith("ALL PROCESSED ORDERS"):
            section = "all"
            continue
        elif line.startswith("THIS RUN - NEWLY PROCESSED"):
            section = "new"
            continue
        elif line.startswith("SPECIAL ATTENTION"):
            section = "special"
            continue
        elif line.startswith("WHATSAPP ORDERS"):
            section = "wa"
            continue
        elif line.startswith("FOLDER ALERTS"):
            section = "alerts"
            continue
        elif line.startswith("END OF REPORT"):
            section = None
            continue

        if section == "history":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                run_history_rows.append([
                    parts[0] if len(parts) > 0 else "—",
                    parts[1] if len(parts) > 1 else "—",
                    " · ".join(parts[2:9]) if len(parts) > 2 else "—",
                    parts[-1] if len(parts) > 9 else "—",
                ])
        elif section == "unresolved":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                unresolved_rows.append([
                    parts[0] if len(parts) > 0 else "",
                    parts[1] if len(parts) > 1 else "—",
                    parts[2] if len(parts) > 2 else "—",
                    parts[4].replace("Failed in:", "").strip() if len(parts) > 4 else "—",
                    parts[5].replace("Reason:", "").strip() if len(parts) > 5 else "—",
                ])
        elif section == "error_log":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                error_log_rows.append([
                    parts[0] if len(parts) > 0 else "",
                    parts[1] if len(parts) > 1 else "—",
                    parts[4] if len(parts) > 4 else "—",
                    parts[5] if len(parts) > 5 else "—",
                    parts[6].replace("Status:", "").strip() if len(parts) > 6 else "—",
                ])
        elif section == "all":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                processed_rows.append([
                    parts[0] if len(parts) > 0 else "",
                    parts[1] if len(parts) > 1 else "—",
                    parts[2] if len(parts) > 2 else "—",
                    parts[4] if len(parts) > 4 else "—",
                ])
        elif section == "new":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                new_rows.append([
                    parts[0] if len(parts) > 0 else "",
                    parts[1] if len(parts) > 1 else "—",
                    parts[2] if len(parts) > 2 else "—",
                    parts[3] if len(parts) > 3 else "—",
                ])
        elif section == "wa":
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                wa_rows.append([m.group(1).strip()])
        elif section == "special":
            if line.startswith("•") or re.match(r"^\d{3}-\d{7}-\d{7}", line):
                special_items.append(line.lstrip("• ").strip())
        elif section == "alerts":
            if line.startswith("•") or line.startswith("⚠"):
                folder_alert_items.append(line.lstrip("• ").strip())

    stats["all_processed"] = len(processed_rows)
    if unresolved_rows and stats["unresolved_errors"] == 0:
        stats["unresolved_errors"] = len(unresolved_rows)
    active_err_cnt = stats["unresolved_errors"] if has_combined else stats["errors"]

    alerts = []
    if unresolved_rows:
        alerts.append({
            "level": "danger",
            "title": f"Unresolved Download Errors ({len(unresolved_rows)})",
            "items": [f"{r[0]} ({r[1]}) — {r[4]} [Failed in: {r[3]}]" for r in unresolved_rows],
        })
    elif stats["errors"] > 0:
        alerts.append({"level": "danger", "title": f"Download Errors ({stats['errors']})", "items": ["Check raw report or retry failed orders."]})
    if special_items:
        alerts.append({"level": "warn", "title": f"Special Attention ({len(special_items)})", "items": special_items})
    if folder_alert_items:
        alerts.append({"level": "warn", "title": "Folder Alerts (Empty / Multi-Zip)", "items": folder_alert_items})

    tables = []
    if unresolved_rows:
        tables.append({"title": f"Unresolved Errors ({len(unresolved_rows)})", "columns": ["Order ID", "Buyer", "Variants", "Failed Runs", "Reason"], "rows": unresolved_rows})
    if run_history_rows:
        tables.append({"title": f"Run History ({len(run_history_rows)})", "columns": ["Run", "Time", "Summary", "Report File"], "rows": run_history_rows})
    if error_log_rows:
        tables.append({"title": f"Error Log All Runs ({len(error_log_rows)})", "columns": ["Order ID", "Buyer", "Run", "Reason", "Resolution"], "rows": error_log_rows})
    if new_rows:
        tables.append({"title": f"This Run ({len(new_rows)})", "columns": ["Order ID", "Buyer", "Variants", "Status"], "rows": new_rows})
    tables.append({"title": f"All Processed ({len(processed_rows)})", "columns": ["Order ID", "Buyer", "Variants", "Run"], "rows": processed_rows})
    if wa_rows:
        tables.append({"title": f"WhatsApp Folders ({len(wa_rows)})", "columns": ["Folder Name"], "rows": wa_rows})

    runs_tag = f" · {stats['total_runs']} runs" if stats["total_runs"] > 1 else ""
    return {
        "kpis": [
            {"label": "Total Processed", "value": stats["all_processed"], "color": "#a78bfa"},
            {"label": "Downloaded (Run)", "value": stats["downloaded"], "color": "#34d399"},
            {"label": "Skipped", "value": stats["skipped"], "color": "#fbbf24"},
            {"label": "Unresolved Errors" if has_combined else "Errors", "value": active_err_cnt, "color": "#f87171" if active_err_cnt else "#94a3b8"},
        ],
        "quick_summary": f"Ship {stats['ship_day'] or '?'}{runs_tag} · {stats['all_processed']} total · {stats['downloaded']} new · {active_err_cnt} err",
        "metrics": stats,
        "alerts": alerts,
        "chart": {
            "type": "bar",
            "title": "Last Run Outcome",
            "labels": ["Downloaded", "Skipped", "Errors", "WhatsApp"],
            "values": [stats["downloaded"], stats["skipped"], stats["errors"], len(wa_rows)],
            "colors": ["#10b981", "#f59e0b", "#ef4444", "#4ade80"],
        },
        "tables": tables,
    }


def _parse_flipkart_orders(text: str) -> dict:
    rows = []
    product_counts: dict[str, int] = {}
    total_qty = 0

    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split("|")]
        if len(parts) < 3:
            continue
        oid, buyer, qty = parts[0], parts[1], parts[2]
        rest = parts[3:]
        date_val = ""
        product = ""
        if rest and re.match(r"^\d{4}-\d{2}-\d{2}", rest[-1]):
            date_val = rest[-1]
            rest = rest[:-1]
        if rest:
            product = rest[0]
        total_qty += _safe_int(qty, 1)
        prod_key = product or "Unspecified"
        product_counts[prod_key] = product_counts.get(prod_key, 0) + 1
        rows.append([oid, buyer, qty, product or "—", date_val or "—"])

    top_products = sorted(product_counts.items(), key=lambda x: x[1], reverse=True)[:6]

    return {
        "kpis": [
            {"label": "Total Orders", "value": len(rows), "color": "#60a5fa"},
            {"label": "Total Quantity", "value": total_qty, "color": "#34d399"},
            {"label": "Product Types", "value": len(product_counts), "color": "#a78bfa"},
        ],
        "quick_summary": f"{len(rows)} orders · {total_qty} total qty",
        "metrics": {"orders": len(rows), "quantity": total_qty},
        "alerts": [],
        "chart": {
            "type": "doughnut",
            "title": "Top Product Breakdown",
            "labels": [p[0] for p in top_products] or ["No Data"],
            "values": [p[1] for p in top_products] or [0],
            "colors": ["#3b82f6", "#8b5cf6", "#10b981", "#f59e0b", "#ec4899", "#06b6d4"],
        },
        "tables": [
            {"title": f"Flipkart Orders ({len(rows)})", "columns": ["Order ID", "Buyer Name", "Qty", "Product", "Date"], "rows": rows}
        ],
    }


def _parse_flipkart_empty(text: str) -> dict:
    matched_rows = []
    not_found = []
    total_empty = 0
    in_not_found = False

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("Total empty orders:"):
            total_empty = _safe_int(line.split(":", 1)[1])
        elif "NOT found in" in line:
            in_not_found = True
        elif line.startswith("#"):
            if in_not_found:
                item = line.lstrip("#").strip()
                if item and not set(item) <= {"="}:
                    not_found.append(item)
        elif "|" in line:
            parts = [p.strip() for p in line.split("|")]
            while len(parts) < 5:
                parts.append("—")
            matched_rows.append(parts[:5])

    total_empty = total_empty or (len(matched_rows) + len(not_found))
    alerts = []
    if total_empty > 0:
        alerts.append({
            "level": "danger",
            "title": f"{total_empty} Empty Order Folder(s) Pending Customer Photos / Tickets",
            "items": [f"{r[0]} — {r[1]} (Qty {r[2]})" for r in matched_rows[:15]] + ([f"...and {len(matched_rows) - 15} more"] if len(matched_rows) > 15 else []),
        })
    if not_found:
        alerts.append({
            "level": "warn",
            "title": f"Empty Folders Not Matched in Flipkart_Orders_Report ({len(not_found)})",
            "items": not_found,
        })

    return {
        "kpis": [
            {"label": "Total Empty Orders", "value": total_empty, "color": "#f87171" if total_empty else "#34d399"},
            {"label": "Matched in Report", "value": len(matched_rows), "color": "#fbbf24"},
            {"label": "Unmatched Folders", "value": len(not_found), "color": "#94a3b8"},
        ],
        "quick_summary": f"{total_empty} empty orders ({len(matched_rows)} matched)",
        "metrics": {"empty": total_empty, "matched": len(matched_rows), "not_found": len(not_found)},
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Empty Orders Status",
            "labels": ["Matched in Report", "Unmatched Folders"],
            "values": [len(matched_rows), len(not_found)],
            "colors": ["#f59e0b", "#ef4444"],
        },
        "tables": [
            {"title": f"Empty Orders ({len(matched_rows)})", "columns": ["Order ID", "Buyer Name", "Qty", "Product", "Date"], "rows": matched_rows}
        ],
    }


def _parse_flipkart_final_processed(text: str) -> dict:
    total = processed = empty = 0
    variant_rows, type_rows, proc_rows, empty_rows = [], [], [], []
    section = None

    for raw in text.splitlines():
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue
        if line.startswith("Total Flipkart Orders"):
            total = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Total Processed Orders"):
            processed = _safe_int(line.split(":", 1)[1])
        elif line.startswith("Total Empty / Cancelled"):
            empty = _safe_int(line.split(":", 1)[1])
        elif line.startswith("VARIANT-WISE SPLIT-UP"):
            section = "variants"
            continue
        elif line.startswith("TYPE-WISE SPLIT-UP"):
            section = "types"
            continue
        elif line.startswith("PROCESSED ORDERS"):
            section = "processed"
            continue
        elif line.startswith("EMPTY / CANCELLED ORDERS"):
            section = "empty"
            continue

        if section == "variants":
            if line.startswith("Variant") or line.startswith("TOTAL"):
                continue
            parts = [p.strip() for p in line.split("|")] if "|" in line else line.split()
            if len(parts) >= 4:
                variant_rows.append([parts[0], parts[1], parts[2], parts[3]])
        elif section == "types":
            if line.startswith("Product Type") or line.startswith("TOTAL"):
                continue
            parts = [p.strip() for p in line.split("|")]
            if len(parts) >= 4:
                type_rows.append([parts[0], parts[1], parts[2], parts[3]])
        elif section in ("processed", "empty"):
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                while len(parts) < 6:
                    parts.append("—")
                (proc_rows if section == "processed" else empty_rows).append(parts[:6])

    alerts = []
    if empty > 0:
        alerts.append({
            "level": "danger",
            "title": f"{empty} Empty / Cancelled Flipkart Order(s)",
            "items": [f"{r[0]} — {r[1]} ({r[3]})" for r in empty_rows[:15]],
        })

    rate = round((processed / total) * 100, 1) if total else 0.0
    chart_source = type_rows if type_rows else variant_rows
    return {
        "kpis": [
            {"label": "Total Orders", "value": total, "color": "#60a5fa"},
            {"label": "Processed", "value": processed, "color": "#34d399"},
            {"label": "Empty / Cancelled", "value": empty, "color": "#f87171" if empty else "#94a3b8"},
            {"label": "Fulfillment Rate", "value": f"{rate}%", "color": "#a78bfa"},
        ],
        "quick_summary": f"{processed} processed · {empty} cancelled ({total} total)",
        "metrics": {"orders": total, "processed": processed, "empty": empty},
        "alerts": alerts,
        "chart": {
            "type": "bar",
            "title": "Processed Orders by Type",
            "labels": [r[0] for r in chart_source] or ["No Data"],
            "values": [_safe_int(r[1]) for r in chart_source] or [0],
            "colors": ["#38bdf8", "#10b981", "#8b5cf6", "#f59e0b", "#ec4899"],
        },
        "tables": [
            {"title": f"Type Split-Up ({len(type_rows)})", "columns": ["Product Type", "Processed", "Empty / Cancelled", "Total"], "rows": type_rows},
            {"title": f"Variant Split-Up ({len(variant_rows)})", "columns": ["Variant", "Processed", "Empty / Cancelled", "Total"], "rows": variant_rows},
            {"title": f"Processed ({len(proc_rows)})", "columns": ["Order ID", "Buyer", "Variant", "Type", "Files", "Folder"], "rows": proc_rows},
            {"title": f"Empty / Cancelled ({len(empty_rows)})", "columns": ["Order ID", "Buyer", "Variant", "Type", "Files", "Folder"], "rows": empty_rows},
        ],
    }


def _parse_amazon_empty(text: str) -> dict:
    triggered_by = ""
    total_empty = 0
    rows = []
    regular_count = 0
    wa_count = 0

    for raw in text.splitlines():
        line = raw.strip()
        if not line or set(line) <= {"=", "-"}:
            continue
        if line.startswith("Triggered By"):
            triggered_by = line.split(":", 1)[1].strip()
        elif line.startswith("Total Empty"):
            total_empty = _safe_int(line.split(":", 1)[1])
        else:
            m = re.match(r"^\d+\.\s*(.+)$", line)
            if m:
                parts = [p.strip() for p in m.group(1).split("|")]
                while len(parts) < 4:
                    parts.append("—")
                if "whatsapp" in parts[2].lower():
                    wa_count += 1
                else:
                    regular_count += 1
                rows.append(parts[:4])

    total_empty = total_empty or len(rows)
    alerts = []
    if total_empty > 0:
        alerts.append({
            "level": "danger",
            "title": f"{total_empty} Empty / Not Processed Amazon Order(s)",
            "items": [f"{r[0]} — {r[1]} ({r[2]})" for r in rows[:20]],
        })

    return {
        "kpis": [
            {"label": "Total Empty", "value": total_empty, "color": "#f87171" if total_empty else "#34d399"},
            {"label": "Regular Amazon", "value": regular_count, "color": "#fbbf24"},
            {"label": "Amazon WhatsApp", "value": wa_count, "color": "#4ade80"},
            {"label": "Last Trigger", "value": triggered_by or "—", "color": "#38bdf8"},
        ],
        "quick_summary": f"{total_empty} empty ({regular_count} regular · {wa_count} WA)",
        "metrics": {"empty": total_empty, "regular": regular_count, "wa": wa_count},
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Empty Orders by Source",
            "labels": ["Amazon Regular", "Amazon WhatsApp"],
            "values": [regular_count, wa_count],
            "colors": ["#fbbf24", "#4ade80"],
        },
        "tables": [
            {"title": f"Empty Amazon Orders ({len(rows)})", "columns": ["Order ID", "Buyer Name", "Source", "Folder"], "rows": rows}
        ],
    }


def _parse_wetransfer(text: str) -> dict:
    rows = []
    runs = 0
    sent = 0
    failed = 0
    needs_action = 0
    cur_run = "—"

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("# WeTransfer run"):
            runs += 1
            cur_run = line.replace("# WeTransfer run", "").split("→")[0].strip()
            continue
        if "|" in line:
            parts = [p.strip() for p in line.split("|")]
            fname = parts[0] if len(parts) > 0 else ""
            size = parts[1] if len(parts) > 1 else ""
            status = parts[2] if len(parts) > 2 else ""
            note = parts[3] if len(parts) > 3 else ""
            st_low = status.lower()
            if st_low == "failed":
                failed += 1
            elif st_low == "needs_action":
                needs_action += 1
            else:
                sent += 1
            rows.append([cur_run, fname, size, status, note])

    alerts = []
    if failed:
        alerts.append({
            "level": "danger",
            "title": f"{failed} Failed WeTransfer Upload(s)",
            "items": [f"{r[1]} — {r[4]}" for r in rows if r[3].lower() == "failed"],
        })
    if needs_action:
        alerts.append({
            "level": "warn",
            "title": f"{needs_action} Transfer(s) Needed Verification",
            "items": [f"{r[1]} — {r[4]}" for r in rows if r[3].lower() == "needs_action"],
        })

    return {
        "kpis": [
            {"label": "Upload Runs", "value": runs, "color": "#a78bfa"},
            {"label": "Parts Sent", "value": sent, "color": "#34d399"},
            {"label": "Failed", "value": failed, "color": "#f87171" if failed else "#94a3b8"},
            {"label": "Needs Action", "value": needs_action, "color": "#fbbf24" if needs_action else "#94a3b8"},
        ],
        "quick_summary": f"{runs} run(s) · {sent} sent · {failed} failed",
        "metrics": {"runs": runs, "sent": sent, "failed": failed},
        "alerts": alerts,
        "chart": {
            "type": "doughnut",
            "title": "Transfer Status",
            "labels": ["Uploading / Sent", "Needs Action", "Failed"],
            "values": [sent, needs_action, failed],
            "colors": ["#10b981", "#f59e0b", "#ef4444"],
        },
        "tables": [
            {"title": f"Transfer Parts ({len(rows)})", "columns": ["Run Time", "File", "Size", "Status", "Note"], "rows": rows}
        ],
    }


def _parse_report_file(path: Path, report_type: str, base_path: Path | None = None) -> dict:
    text = path.read_text(encoding="utf-8", errors="replace")
    if report_type in ("amazon_label", "flipkart_label"):
        parsed = _parse_label_report(text, report_type=report_type, base_path=base_path)
    else:
        parsers = {
            "pdf_output": _parse_pdf_output,
            "extract_image": _parse_extract_image,
            "amazon_download": _parse_amazon_download,
            "flipkart_orders": _parse_flipkart_orders,
            "flipkart_empty": _parse_flipkart_empty,
            "flipkart_final_processed": _parse_flipkart_final_processed,
            "amazon_empty": _parse_amazon_empty,
            "wetransfer": _parse_wetransfer,
        }
        parsed = parsers[report_type](text)
    parsed["raw_text"] = text
    return parsed


def _discover_reports(base_path: Path) -> list[dict]:
    """Scan base folder (root, ship-*, ship-*/label) for known report files."""
    found: list[dict] = []

    def _check_dir(d: Path):
        if not d.is_dir():
            return
        try:
            entries = list(d.iterdir())
        except OSError:
            return
        for f in entries:
            if not f.is_file():
                continue
            meta = REPORT_TYPES.get(f.name.lower())
            if not meta:
                continue
            try:
                rel = f.relative_to(base_path)
                st = f.stat()
            except OSError:
                continue

            cat_key, folder_label = _classify_folder(rel.parts, meta["type"])
            parsed = _parse_report_file(f, meta["type"], base_path=base_path)
            alert_count = len(parsed.get("alerts", []))
            has_danger = any(a.get("level") == "danger" for a in parsed.get("alerts", []))

            found.append({
                "id": rel.as_posix(),
                "rel_path": rel.as_posix(),
                "filename": f.name,
                "folder": folder_label,
                "category": cat_key,
                "category_label": CATEGORIES[cat_key]["label"],
                "type": meta["type"],
                "title": meta["title"],
                "module": meta["module"],
                "icon": meta["icon"],
                "color": meta["color"],
                "modified": datetime.fromtimestamp(st.st_mtime).strftime("%d %b %Y, %I:%M %p"),
                "mtime": st.st_mtime,
                "size_kb": round(st.st_size / 1024, 1),
                "quick_summary": parsed.get("quick_summary", ""),
                "alert_count": alert_count,
                "has_danger": has_danger,
                "metrics": parsed.get("metrics", {}),
            })

    # 1. Base folder itself
    _check_dir(base_path)
    # 2. Immediate subfolders & their 'label' subfolder
    try:
        for sub in sorted(base_path.iterdir(), key=lambda p: p.name.lower()):
            if not sub.is_dir():
                continue
            _check_dir(sub)
            label_sub = sub / "label"
            if label_sub.is_dir():
                _check_dir(label_sub)
    except OSError:
        pass

    found.sort(key=lambda r: (r["category"], r["folder"].lower(), -r["mtime"]))
    return found


def _resolve_report_path(rel_path: str) -> Path | None:
    base_str = _get_effective_base()
    if not base_str:
        return None
    base = Path(base_str).resolve()
    target = (base / rel_path).resolve()
    try:
        target.relative_to(base)
    except ValueError:
        return None
    if not target.is_file() or target.name.lower() not in REPORT_TYPES:
        return None
    return target


# ==================== ROUTES ====================

@reports_bp.route("/reports/base-folder", methods=["GET"])
def rpt_get_base_folder():
    return jsonify({"folder": _get_effective_base()})


@reports_bp.route("/reports/base-folder", methods=["POST"])
def rpt_set_base_folder():
    data = request.get_json(silent=True) or {}
    folder = (data.get("folder") or "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    p = Path(folder)
    if not p.is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    set_setting(SETTING_BASE_FOLDER, str(p))
    return jsonify({"ok": True, "folder": str(p)})


@reports_bp.route("/reports/scan", methods=["GET"])
def rpt_scan():
    base_str = _get_effective_base()
    if not base_str or not Path(base_str).is_dir():
        return jsonify({"error": "Base folder not set or not found."}), 400

    reports = _discover_reports(Path(base_str))

    # Build executive overview metrics
    total_boards = sum(r["metrics"].get("total_boards", 0) for r in reports if r["type"] == "pdf_output")
    total_pdf_orders = sum(r["metrics"].get("orders", 0) for r in reports if r["type"] == "pdf_output")
    lbl_matched = sum(r["metrics"].get("matched", 0) for r in reports if r["type"] in ("amazon_label", "flipkart_label"))
    lbl_total = sum(r["metrics"].get("output_ids", 0) for r in reports if r["type"] in ("amazon_label", "flipkart_label"))
    lbl_rate = round((lbl_matched / lbl_total) * 100, 1) if lbl_total else None
    total_alerts = sum(r["alert_count"] for r in reports)

    cat_counts = {}
    for k, meta in CATEGORIES.items():
        items = [r for r in reports if r["category"] == k]
        cat_counts[k] = {
            **meta,
            "count": len(items),
            "alerts": sum(r["alert_count"] for r in items),
            "has_danger": any(r["has_danger"] for r in items),
        }

    return jsonify({
        "base_folder": base_str,
        "reports": reports,
        "categories": cat_counts,
        "overview": {
            "total_reports": len(reports),
            "total_boards": total_boards,
            "total_pdf_orders": total_pdf_orders,
            "label_match_rate": lbl_rate,
            "label_matched": lbl_matched,
            "label_total": lbl_total,
            "total_alerts": total_alerts,
        },
    })


@reports_bp.route("/reports/view", methods=["POST"])
def rpt_view():
    data = request.get_json(silent=True) or {}
    rel_path = (data.get("rel_path") or "").strip()
    target = _resolve_report_path(rel_path)
    if target is None:
        return jsonify({"error": "Report file not found."}), 404

    meta = REPORT_TYPES[target.name.lower()]
    base = Path(_get_effective_base()).resolve()
    parsed = _parse_report_file(target, meta["type"], base_path=base)
    st = target.stat()
    rel = target.relative_to(base)
    cat_key, folder_label = _classify_folder(rel.parts, meta["type"])

    return jsonify({
        "rel_path": rel.as_posix(),
        "filename": target.name,
        "folder": folder_label,
        "category": cat_key,
        "category_label": CATEGORIES[cat_key]["label"],
        "title": meta["title"],
        "module": meta["module"],
        "icon": meta["icon"],
        "color": meta["color"],
        "modified": datetime.fromtimestamp(st.st_mtime).strftime("%d %b %Y, %I:%M %p"),
        "size_kb": round(st.st_size / 1024, 1),
        **parsed,
    })


@reports_bp.route("/reports/download")
def rpt_download():
    rel_path = (request.args.get("rel_path") or "").strip()
    target = _resolve_report_path(rel_path)
    if target is None:
        return jsonify({"error": "Report file not found."}), 404
    return send_file(str(target), mimetype="text/plain", as_attachment=True, download_name=target.name)