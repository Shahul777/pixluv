import logging
import re
from datetime import datetime
from pathlib import Path

from db import log_activity

log = logging.getLogger("amazon_empty_report")

AMAZON_EMPTY_FILENAME = "amazon_EmptyOrder.txt"
AMAZON_DL_REPORT = "amazonDownload_report.txt"
_IGNORED_FILES = {"thumbs.db", "desktop.ini", ".ds_store"}
_ORDER_ID_RE = re.compile(r"-(\d{4})(?:-|_|$)")
_FULL_AMZ_OID_RE = re.compile(r"\d{3}-\d{7}-\d{7}")


def _sibling_image_dir(output_dir: Path) -> Path:
    """Map ship-17-12-output -> ship-17-12-image."""
    name = output_dir.name
    if "output" in name.lower():
        idx = name.lower().rfind("output")
        img_name = name[:idx] + "image" + name[idx + 6:]
        return output_dir.parent / img_name
    return output_dir


def is_amazon_image_folder(folder: Path | str) -> bool:
    """True if the folder contains amazonDownload_report.txt OR is ship-3-3-image."""
    p = Path(folder)
    if not p.is_dir():
        return False
    if p.name.lower() == "ship-3-3-image":
        return True
    return (p / AMAZON_DL_REPORT).is_file()


def is_amazon_output_folder(folder: Path | str) -> bool:
    """True if the folder is ship-3-3-output OR its sibling *-image folder has amazonDownload_report.txt."""
    p = Path(folder)
    if not p.is_dir():
        return False
    if p.name.lower() == "ship-3-3-output":
        return True
    sibling_img = _sibling_image_dir(p)
    return sibling_img.is_dir() and (sibling_img / AMAZON_DL_REPORT).is_file()


def _is_empty_dir(folder: Path) -> bool:
    try:
        for p in folder.rglob("*"):
            if p.is_file() and p.name.lower() not in _IGNORED_FILES:
                return False
    except OSError:
        return False
    return True


def _extract_oid4(folder_name: str) -> str:
    m = _ORDER_ID_RE.search(folder_name)
    return m.group(1) if m else ""


def _extract_buyer_from_folder(folder_name: str) -> str:
    m = _ORDER_ID_RE.search(folder_name)
    if not m:
        return folder_name.strip("-_ ")
    return folder_name[:m.start()].replace("_", " ").strip("-_ ")


def _load_amazon_buyer_map(ship_dirs: list[Path], base: Path) -> dict[str, tuple[str, str]]:
    """Read amazonDownload_report.txt from the detected Amazon ship folders -> {oid4: (full_oid, buyer_name)}."""
    lookup: dict[str, tuple[str, str]] = {}
    candidates = [d / AMAZON_DL_REPORT for d in ship_dirs] + [base / AMAZON_DL_REPORT]

    for rpt in candidates:
        if not rpt.is_file():
            continue
        try:
            for raw in rpt.read_text(encoding="utf-8", errors="replace").splitlines():
                m = _FULL_AMZ_OID_RE.search(raw)
                if not m:
                    continue
                full_oid = m.group(0)
                oid4 = full_oid[-4:]
                parts = [p.strip() for p in raw.split("|")]
                buyer = parts[1] if len(parts) >= 2 and parts[1] != "?" else ""
                if oid4 not in lookup or (buyer and not lookup[oid4][1]):
                    lookup[oid4] = (full_oid, buyer)
        except OSError:
            continue
    return lookup


def generate_amazon_empty_report(base_folder: Path | str, triggered_by: str = "manual") -> dict:
    """Scan ship folders containing amazonDownload_report.txt plus ship-3-3-image
    for empty order folders and overwrite amazon_EmptyOrder.txt in base_folder."""
    base = Path(base_folder)

    try:
        ship_dirs = sorted(
            [d for d in base.iterdir() if d.is_dir() and is_amazon_image_folder(d)],
            key=lambda p: p.name.lower(),
        )
    except OSError:
        ship_dirs = []

    buyer_map = _load_amazon_buyer_map(ship_dirs, base)
    empty_items: list[dict] = []
    scanned_folders: list[str] = []

    for ship_dir in ship_dirs:
        scanned_folders.append(ship_dir.name)
        source_type = "Amazon WhatsApp" if ship_dir.name.lower() == "ship-3-3-image" else "Amazon Regular"
        try:
            order_dirs = sorted(
                [d for d in ship_dir.iterdir() if d.is_dir() and d.name.lower() != "whatsapp"],
                key=lambda p: p.name.lower(),
            )
        except OSError:
            continue

        for d in order_dirs:
            if not _is_empty_dir(d):
                continue
            oid4 = _extract_oid4(d.name)
            full_oid, rpt_buyer = buyer_map.get(oid4, ("", ""))
            buyer = rpt_buyer or _extract_buyer_from_folder(d.name)
            empty_items.append({
                "order_id": full_oid or oid4 or "—",
                "oid4": oid4 or "—",
                "buyer": buyer or "—",
                "source_type": source_type,
                "ship_folder": ship_dir.name,
                "folder": d.name,
            })

    out_path = base / AMAZON_EMPTY_FILENAME
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        "=" * 76,
        "       AMAZON EMPTY / NOT PROCESSED ORDERS REPORT",
        "=" * 76,
        f"  Last Updated   : {now_str}",
        f"  Triggered By   : {triggered_by}",
        f"  Scanned Folders: {', '.join(scanned_folders) if scanned_folders else '(none)'}",
        f"  Total Empty    : {len(empty_items)}",
        "",
        "-" * 76,
        "  EMPTY ORDER FOLDERS",
        "-" * 76,
    ]

    if empty_items:
        for i, item in enumerate(empty_items, 1):
            lines.append(
                f"  {i:3}. {item['order_id']} | {item['buyer']} | "
                f"{item['source_type']} | {item['ship_folder']}/{item['folder']}"
            )
    else:
        lines.append("  (none — all Amazon order folders have files)")

    lines.append("")
    lines.append("=" * 76)

    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    log.info("Updated %s (%d empty, triggered by %s)", out_path, len(empty_items), triggered_by)
    log_activity("reports", "amazon_empty_report", f"{len(empty_items)} empty ({triggered_by})")

    return {
        "ok": True,
        "report_path": str(out_path),
        "empty_count": len(empty_items),
        "scanned_folders": scanned_folders,
        "triggered_by": triggered_by,
    }