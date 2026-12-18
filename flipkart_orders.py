import csv
import io
import os
import re
from datetime import datetime
from pathlib import Path

from flask import Blueprint, jsonify, request

from db import get_setting, set_setting

flipkart_bp = Blueprint("flipkart_orders", __name__)

SETTING_BASE_FOLDER = "flipkart_orders_base_folder"
REPORT_FILENAME = "Flipkart_Orders_Report.txt"
# Number of leading words kept from the CSV "Product" column
PRODUCT_WORD_COUNT = 3

# Accepted header names for the product/title column (lower-cased)
_PRODUCT_COLUMNS = ("product", "product title", "product name",
                   "product description", "title", "item")

_REPORT_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

def _sanitize_name(name: str) -> str:
    """Clean buyer name for folder naming: strip, replace spaces with _, remove invalid chars."""
    name = name.strip()
    name = re.sub(r"\s+", " ", name)
    name = re.sub(r'[<>:"/\\|?*]', "", name)
    return name.replace(" ", "_")

def _extract_order_digits(order_id: str) -> str:
    # Remove OD prefix and any quotes/spaces
    clean = order_id.strip().strip('"').strip()
    if clean.upper().startswith("OD"):
        clean = clean[2:]
    # Skip first 4, take next 4
    if len(clean) >= 8:
        return clean[4:8]
    return clean[:4] if len(clean) >= 4 else clean

def _first_words(text: str, count: int = PRODUCT_WORD_COUNT) -> str:
    """Return the first `count` words of a product title.

    '36 Customised Mini Photo Print' -> '36 Customised Mini'
    """
    words = [w for w in re.sub(r"\s+", " ", (text or "").strip()).split(" ") if w]
    # '|' is the report field separator, keep it out of the value
    return " ".join(words[:count]).replace("|", "/")


def _find_product_column(fieldnames) -> str | None:
    """Locate the product/title column in the CSV header, case-insensitively."""
    lookup = {}
    for key in fieldnames or []:
        if key:
            lookup.setdefault(key.strip().lower(), key)
    for cand in _PRODUCT_COLUMNS:
        if cand in lookup:
            return lookup[cand]
    for low, original in lookup.items():
        if "product" in low:
            return original
    return None


def read_report_entries(base_folder) -> list:
    """Parse Flipkart_Orders_Report.txtinto structured entries.

    Handles both the legacy 4-field layout
       OrderID | BuyerName | Quantity | ProcessedDate
    and the current 5-field layout
       OrderID | BuyerName | Quantity | Product | ProcessedDate
    """
    report_path = Path(base_folder) / REPORT_FILENAME
    if not report_path.is_file():
        return []

    entries = []
    try:
        lines = report_path.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return []

    for line in lines:
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split("|")]
        if len(parts) < 3 or not parts[0]:
            continue

        order_id, buyer_name, quantity = parts[0], parts[1], parts[2]
        rest = parts[3:]
        date = ""
        product = ""
        if rest and _REPORT_DATE_RE.match(rest[-1]):
            date = rest[-1]
            rest = rest[:-1]
        if rest:
            product = rest[0]

        entries.append({
            "order_id": order_id,
            "buyer_name": buyer_name,
            "quantity": quantity,
            "product": product,
            "date": date,
            "digits": _extract_order_digits(order_id),
            "folder_key": f"{_sanitize_name(buyer_name)}-{_extract_order_digits(order_id)}",
        })
    return entries


def _parse_report(base_folder: Path) -> set:
    """Return the set of order IDs already recorded in Flipkart_Orders_Report.txt."""
    return {e["order_id"] for e in read_report_entries(base_folder)
            if e["order_id"].upper().startswith("OD")}


def _append_report(base_folder: Path, entries: list):
    """Append processed order entries to Flipkart_Orders_Report.txt."""
    report_path = base_folder / REPORT_FILENAME
    is_new = not report_path.exists() or report_path.stat().st_size == 0
    with open(report_path, "a", encoding="utf-8") as f:
        if is_new:
            f.write("# Flipkart Order Report\n")
            f.write("# Format: OrderID | BuyerName | Quantity | Product | ProcessedDate\n")
            f.write(f"# {'='*60}\n")
        for entry in entries:
            f.write(f"{entry['order_id']} | {entry['buyer_name']} | {entry['quantity']} | "
                    f"{entry['product']} | {entry['date']}\n")

# --- Routes
# --- Routes -----------------------------------------------------------

@flipkart_bp.route("/flipkart-orders/base-folder", methods=["GET"])
def get_base_folder():
    folder = get_setting(SETTING_BASE_FOLDER) or ""
    return jsonify({"folder": folder})


@flipkart_bp.route("/flipkart-orders/base-folder", methods=["POST"])
def set_base_folder():
    data = request.get_json(force=True)
    folder = data.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "Folder path is required."}), 400
    if not os.path.isdir(folder):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception as e:
            return jsonify({"error": f"Cannot create folder: {e}"}), 400
    set_setting(SETTING_BASE_FOLDER, folder)
    return jsonify({"ok": True, "folder": folder})


@flipkart_bp.route("/flipkart-orders/process-csv", methods=["POST"])
def process_csv():
    """Upload and process Flipkart Order CSV."""
    base_folder_str = get_setting(SETTING_BASE_FOLDER)
    if not base_folder_str:
        return jsonify({"error": "Base folder not set. Please set it first."}), 400
    base_folder = Path(base_folder_str)
    if not base_folder.is_dir():
        return jsonify({"error": f"Base folder does not exist: {base_folder_str}"}), 400

    # Get uploaded CSV
    f = request.files.get("csv")
    if not f or f.filename == "":
        return jsonify({"error": "No CSV file uploaded."}), 400

    # Parse CSV
    try:
        content = f.read().decode("utf-8-sig")
        reader = csv.DictReader(io.StringIO(content))
        rows = list(reader)
    except Exception as e:
        return jsonify({"error": f"Failed to parse CSV: {e}"}), 400

    if not rows:
        return jsonify({"error": "CSV is empty."}), 400

    # Check required columns
    required = {"Order Id", "Buyer name", "Quantity"}
    if not required.issubset(set(rows[0].keys())):
        missing = required - set(rows[0].keys())
        return jsonify({"error": f"CSV missing columns: {', '.join(missing)}"}), 400

    # Load already processed orders
    processed_ids = _parse_report(base_folder)
    product_col = _find_product_column(rows[0].keys())

    # Process each order
    results = []
    created = 0
    skipped = 0

    for row in rows:
        order_id = row["Order Id"].strip().strip('"')
        buyer_name = row["Buyer name"].strip()
        quantity = row["Quantity"].strip()
        product = _first_words(row.get(product_col, "")) if product_col else ""

        # Skip if already processed
        if order_id in processed_ids:
            results.append({
                "order_id": order_id,
                "buyer_name": buyer_name,
                "quantity": quantity,
                "product": product,
                "status": "skipped",
                "folder": ""
            })
            skipped += 1
            continue

        # Build folder name
        digits = _extract_order_digits(order_id)
        safe_name = _sanitize_name(buyer_name)
        folder_name = f"{safe_name}-{digits}"

        # Create folder
        folder_path = base_folder / folder_name
        try:
            folder_path.mkdir(parents=True, exist_ok=True)
            created += 1
            status = "created"
        except Exception as e:
            status = f"error: {e}"

        results.append({
            "order_id": order_id,
            "buyer_name": buyer_name,
            "quantity": quantity,
            "product": product,
            "status": status,
            "folder": folder_name
        })

    # Update report with newly processed orders
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    new_entries = [
        {
            "order_id": r["order_id"],
            "buyer_name": r["buyer_name"],
            "quantity": r["quantity"],
            "product": r["product"],
            "date": now
        }
        for r in results if r["status"] == "created"
    ]
    if new_entries:
        _append_report(base_folder, new_entries)

    return jsonify({
        "ok": True,
        "total": len(rows),
        "created": created,
        "skipped": skipped,
        "product_column": product_col or "",
        "results": results
    })