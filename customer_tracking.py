"""
Customer Tracking Module for PIXLUV
===================================
Extracts, normalizes, merges, stores, analyzes, and maps customer order details
across Amazon and Flipkart workflows inside ``C:\\PIXLUVREPORTS\\CUSTOMER TRACK``.

Fields tracked per ``(platform, order_id)``:
    - platform   : 'amazon' | 'flipkart'
    - order_id   : Full normalized Order ID (e.g. '403-7337635-4303549' / 'OD3394...')
    - oid4       : 4-digit tracking code matching label stamping & image folders
    - buyer_name : Recipient / buyer name
    - mobile     : 10-digit mobile / WhatsApp number, or '-' if unavailable
    - ship_date  : Normalized YYYY-MM-DD shipping/dispatch date
    - city       : Cleaned destination city/district
    - state      : Canonical Indian State / UT name matching static/india_states.json
    - pincode    : 6-digit Indian PIN code
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import json
import os
import re
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import zipfile
import hashlib
from collections import defaultdict
from concurrent.futures import Future, ThreadPoolExecutor
from functools import lru_cache
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
import atexit

from flask import Blueprint, Response, jsonify, request, stream_with_context


# ── Storage paths (shared PIXLUVREPORTS root) ─────────────────────────────
REPORTS_ROOT = Path(r"C:\PIXLUVREPORTS")
CUSTOMER_TRACK_DIR = REPORTS_ROOT / "CUSTOMER TRACK"
DAILY_DIR = CUSTOMER_TRACK_DIR / "daily"
DB_PATH = CUSTOMER_TRACK_DIR / "customer_tracking.db"
SUMMARY_PATH = CUSTOMER_TRACK_DIR / "summary.json"

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
GEO_LOOKUP_PATH = STATIC_DIR / "india_geo_lookup.json"
INDIA_STATES_GEO_PATH = STATIC_DIR / "india_states.json"
WORKER_SCRIPT = BASE_DIR / "customer_track_worker.py"

CSV_COLUMNS = [
    "platform",
    "order_id",
    "oid4",
    "buyer_name",
    "mobile",
    "ship_date",
    "purchase_date",
    "ship_by_date",
    "deliver_by_date",
    "city",
    "state",
    "pincode",
    "full_address",
    "source",
    "updated_at",
]

CANONICAL_STATES = [
    "Andaman and Nicobar Islands",
    "Andhra Pradesh",
    "Arunachal Pradesh",
    "Assam",
    "Bihar",
    "Chandigarh",
    "Chhattisgarh",
    "Dadra and Nagar Haveli and Daman and Diu",
    "Delhi",
    "Goa",
    "Gujarat",
    "Haryana",
    "Himachal Pradesh",
    "Jammu and Kashmir",
    "Jharkhand",
    "Karnataka",
    "Kerala",
    "Ladakh",
    "Lakshadweep",
    "Madhya Pradesh",
    "Maharashtra",
    "Manipur",
    "Meghalaya",
    "Mizoram",
    "Nagaland",
    "Odisha",
    "Puducherry",
    "Punjab",
    "Rajasthan",
    "Sikkim",
    "Tamil Nadu",
    "Telangana",
    "Tripura",
    "Uttar Pradesh",
    "Uttarakhand",
    "West Bengal",
]

# Maps lowercase alphanumeric keys (punctuation/spaces stripped) + ISO codes to CANONICAL_STATES
_STATE_ALIAS_RAW: dict[str, str] = {
    # ISO 3166-2:IN codes (used in Flipkart labels e.g. IN-AP, IN-KA, IN-CT, IN-UT)
    "inap": "Andhra Pradesh",
    "inar": "Arunachal Pradesh",
    "inas": "Assam",
    "inbr": "Bihar",
    "inct": "Chhattisgarh",
    "incg": "Chhattisgarh",
    "inga": "Goa",
    "ingj": "Gujarat",
    "inhr": "Haryana",
    "inhp": "Himachal Pradesh",
    "injh": "Jharkhand",
    "inka": "Karnataka",
    "inkl": "Kerala",
    "inmp": "Madhya Pradesh",
    "inmh": "Maharashtra",
    "inmn": "Manipur",
    "inml": "Meghalaya",
    "inmz": "Mizoram",
    "innl": "Nagaland",
    "inor": "Odisha",
    "inod": "Odisha",
    "inpb": "Punjab",
    "inrj": "Rajasthan",
    "insk": "Sikkim",
    "intn": "Tamil Nadu",
    "ints": "Telangana",
    "intg": "Telangana",
    "intr": "Tripura",
    "inup": "Uttar Pradesh",
    "inut": "Uttarakhand",
    "inuk": "Uttarakhand",
    "inua": "Uttarakhand",
    "inwb": "West Bengal",
    "inan": "Andaman and Nicobar Islands",
    "inch": "Chandigarh",
    "indn": "Dadra and Nagar Haveli and Daman and Diu",
    "indd": "Dadra and Nagar Haveli and Daman and Diu",
    "indh": "Dadra and Nagar Haveli and Daman and Diu",
    "indl": "Delhi",
    "injk": "Jammu and Kashmir",
    "inla": "Ladakh",
    "inld": "Lakshadweep",
    "inpy": "Puducherry",
    # Full / legacy / OCR variant names (lowercased alpha only)
    "andamanandnicobarislands": "Andaman and Nicobar Islands",
    "andamannicobarislands": "Andaman and Nicobar Islands",
    "andamanandnicobar": "Andaman and Nicobar Islands",
    "andhra": "Andhra Pradesh",
    "andhrapradesh": "Andhra Pradesh",
    "arunachalpradesh": "Arunachal Pradesh",
    "assam": "Assam",
    "bihar": "Bihar",
    "chandigarh": "Chandigarh",
    "chhattisgarh": "Chhattisgarh",
    "chattisgarh": "Chhattisgarh",
    "chhatisgarh": "Chhattisgarh",
    "dadraandnagarhaveli": "Dadra and Nagar Haveli and Daman and Diu",
    "dadranagarhaveli": "Dadra and Nagar Haveli and Daman and Diu",
    "damananddiu": "Dadra and Nagar Haveli and Daman and Diu",
    "damandiu": "Dadra and Nagar Haveli and Daman and Diu",
    "dadraandnagarhavelianddamananddiu": "Dadra and Nagar Haveli and Daman and Diu",
    "delhi": "Delhi",
    "newdelhi": "Delhi",
    "nctofdelhi": "Delhi",
    "delhincr": "Delhi",
    "goa": "Goa",
    "gujarat": "Gujarat",
    "gujrat": "Gujarat",
    "haryana": "Haryana",
    "himachalpradesh": "Himachal Pradesh",
    "jammuandkashmir": "Jammu and Kashmir",
    "jammukashmir": "Jammu and Kashmir",
    "jharkhand": "Jharkhand",
    "karnataka": "Karnataka",
    "kerala": "Kerala",
    "kerla": "Kerala",
    "ladakh": "Ladakh",
    "lakshadweep": "Lakshadweep",
    "madhyapradesh": "Madhya Pradesh",
    "maharashtra": "Maharashtra",
    "maharastra": "Maharashtra",
    "manipur": "Manipur",
    "meghalaya": "Meghalaya",
    "mizoram": "Mizoram",
    "nagaland": "Nagaland",
    "odisha": "Odisha",
    "0disha": "Odisha",
    "orissa": "Odisha",
    "puducherry": "Puducherry",
    "pondicherry": "Puducherry",
    "punjab": "Punjab",
    "rajasthan": "Rajasthan",
    "sikkim": "Sikkim",
    "tamilnadu": "Tamil Nadu",
    "tamiinadu": "Tamil Nadu",
    "tamilnad": "Tamil Nadu",
    "telangana": "Telangana",
    "telengana": "Telangana",
    "tripura": "Tripura",
    "uttarpradesh": "Uttar Pradesh",
    "uttarakhand": "Uttarakhand",
    "uttranchal": "Uttarakhand",
    "uttaranchal": "Uttarakhand",
    "westbengal": "West Bengal",
}

_STATE_NAME_SET = set(CANONICAL_STATES)
# Sorted longest-first for substring matching inside noisy OCR lines
_STATE_SUBSTRING_PATTERNS: list[tuple[str, str]] = sorted(
    [(k, v) for k, v in _STATE_ALIAS_RAW.items() if len(k) >= 5 and not k.startswith("in")],
    key=lambda x: len(x[0]),
    reverse=True,
)
_STATE_SUBSTRING_PATTERNS.extend([("goa", "Goa")])

_DB_LOCK = threading.RLock()
_JOBS_LOCK = threading.Lock()
_IMPORT_JOBS: dict[str, dict[str, Any]] = {}
_CLUSTER_CACHE_LOCK = threading.Lock()
_DB_VERSION = 0
_CLUSTER_CACHE: dict[tuple, dict[str, Any]] = {}


# ── Geo lookup ────────────────────────────────────────────────────────────
@lru_cache(maxsize=1)
def load_geo_lookup() -> dict[str, Any]:
    """Load packed Indian states, districts, 6-digit pincodes, and 3-digit PIN prefixes."""
    if not GEO_LOOKUP_PATH.exists():
        return {"states": {}, "districts": {}, "pins": {}, "pin3": {}}
    try:
        with open(GEO_LOOKUP_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"states": {}, "districts": {}, "pins": {}, "pin3": {}}


def _alpha_key(s: str) -> str:
    """Lowercase alphanumeric key (maps OCR '0' -> 'o' only separately when needed)."""
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def normalize_indian_state(raw: str) -> str:
    """Map an Indian state name, OCR variant, or ISO IN-XX code to a canonical GeoJSON name."""
    if not raw:
        return ""
    text = raw.strip()
    # Extract explicit IN-XX code if present anywhere in text
    iso_m = re.search(r"\b(IN[-\s]?[A-Z]{2})\b", text, re.IGNORECASE)
    if iso_m:
        key = _alpha_key(iso_m.group(1))
        if key in _STATE_ALIAS_RAW:
            return _STATE_ALIAS_RAW[key]

    key = _alpha_key(text)
    if key in _STATE_ALIAS_RAW:
        return _STATE_ALIAS_RAW[key]
    key_o = key.replace("0", "o").replace("1", "l")
    if key_o in _STATE_ALIAS_RAW:
        return _STATE_ALIAS_RAW[key_o]

    # Exact substring check inside longer line (e.g. 'KARNATAKA INDIA')
    alpha_only = re.sub(r"[^a-z]", "", text.lower().replace("0", "o"))
    for needle, canonical in _STATE_SUBSTRING_PATTERNS:
        if needle == "goa":
            if re.search(r"\bgoa\b", text, re.IGNORECASE):
                return canonical
        elif needle in alpha_only:
            return canonical
    return ""


# ── Field normalizers ─────────────────────────────────────────────────────
def normalize_mobile(raw: str) -> str:
    """Normalize an Indian phone number to 10 digits or '-' if missing/invalid."""
    if not raw:
        return "-"
    digits = re.sub(r"\D", "", str(raw))
    if not digits:
        return "-"
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    elif len(digits) > 10 and digits.startswith("91") and len(digits[-10:]) == 10:
        # Handle concatenated +91 formatting noise
        if digits[-11:-10] in ("1", "0"):
            digits = digits[-10:]
    if len(digits) == 10 and digits[0] in "6789":
        return digits
    if len(digits) == 10 and not digits.startswith(("0000", "1234")):
        return digits
    return "-"


def normalize_order_id(platform: str, raw: str) -> str:
    """Normalize an Amazon (3-7-7) or Flipkart (OD...) Order ID."""
    text = (raw or "").strip().lstrip("'").upper()
    if not text:
        return ""
    if platform == "amazon":
        m = re.search(r"(\d{3})[-\s]?(\d{7})[-\s]?(\d{7})", text)
        if m:
            return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
        digits = re.sub(r"\D", "", text)
        if len(digits) == 17:
            return f"{digits[:3]}-{digits[3:10]}-{digits[10:]}"
        return text
    if platform == "flipkart":
        m = re.search(r"(OD\d{12,24})", re.sub(r"\s+", "", text))
        if m:
            return m.group(1)
        digits = re.sub(r"\D", "", text)
        if len(digits) >= 14:
            return f"OD{digits}"
        return text
    return text


def compute_oid4(platform: str, order_id: str) -> str:
    """Compute the 4-digit code matching the label indexer & image folders."""
    clean = re.sub(r"[^A-Za-z0-9]", "", order_id or "")
    if not clean:
        return ""
    if platform == "flipkart":
        if clean.upper().startswith("OD"):
            clean = clean[2:]
        if len(clean) >= 8:
            return clean[4:8]
        return clean[:4] if len(clean) >= 4 else ""
    digits = re.sub(r"\D", "", clean)
    return digits[-4:] if len(digits) >= 4 else ""


def normalize_ship_date(raw: Any, prefer_mdy: bool = False) -> str:
    """Normalize a shipping/dispatch date into 'YYYY-MM-DD', or '' if invalid."""
    if raw is None:
        return ""
    if isinstance(raw, (dt.date, dt.datetime)):
        return raw.strftime("%Y-%m-%d")

    s = str(raw).strip()
    if not s:
        return ""

    # Strip "Printed at 2138 hrs, 18/12/26" wrapper if present
    printed_m = re.search(r"Printed\s+at\s+\d{3,4}\s*hrs,\s*([0-9/\-]+)", s, re.IGNORECASE)
    if printed_m:
        s = printed_m.group(1).strip()

    # Excel serial date (e.g. '46307' from Flipkart XLSX)
    if re.fullmatch(r"\d{5}(?:\.\d+)?", s):
        serial = int(float(s))
        if 36500 <= serial <= 70000:
            base = dt.date(1899, 12, 30)
            return (base + dt.timedelta(days=serial)).strftime("%Y-%m-%d")

    # Compact MM-DDYYYY or MMDDYYYY seen in Amazon label bottom box (e.g. '12-162026', '12162026')
    m_amz_inv = re.fullmatch(r"(\d{2})-?(\d{2})-?(20\d{2})", s)
    if m_amz_inv:
        mo, dy, yr = int(m_amz_inv.group(1)), int(m_amz_inv.group(2)), int(m_amz_inv.group(3))
        if 1 <= mo <= 12 and 1 <= dy <= 31:
            try:
                return dt.date(yr, mo, dy).strftime("%Y-%m-%d")
            except ValueError:
                pass

    # YYYY-MM-DD or YYYY/MM/DD
    m_iso = re.search(r"\b(20\d{2})[/\-](\d{1,2})[/\-](\d{1,2})\b", s)
    if m_iso:
        try:
            return dt.date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))).strftime("%Y-%m-%d")
        except ValueError:
            pass

    # Numeric slash/hyphen D/M/Y or M/D/Y
    m_num = re.search(r"\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})\b", s)
    if m_num:
        a, b, c = int(m_num.group(1)), int(m_num.group(2)), int(m_num.group(3))
        yr = (2000 + c) if c < 100 else c
        if 2015 <= yr <= 2099:
            orders = [(b, a), (a, b)] if prefer_mdy else [(a, b), (b, a)]
            for d_val, m_val in orders:
                if 1 <= m_val <= 12 and 1 <= d_val <= 31:
                    try:
                        return dt.date(yr, m_val, d_val).strftime("%Y-%m-%d")
                    except ValueError:
                        continue

    # Month name strings e.g. 'Dec 15, 2026 14:00:00', 'Mon, 6 Apr, 2026 IST'
    s_clean = re.sub(r"^(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*,?\s*", "", s, flags=re.IGNORECASE).strip()
    s_clean = re.sub(r"[,]?\s*(?:\d{1,2}:\d{2}(?::\d{2})?.*|\bIST\b.*)$", "", s_clean, flags=re.IGNORECASE).strip()
    for fmt in ("%b %d, %Y", "%b %d %Y", "%B %d, %Y", "%d %b %Y", "%d %b, %Y", "%d-%b-%Y", "%d %B %Y", "%d %B, %Y"):
        try:
            return dt.datetime.strptime(s_clean, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    return ""


def _extract_labeled_date_value(text: str, label_pattern: str) -> str:
    """Find the first normalized YYYY-MM-DD value following a Seller Central field label."""
    if not text:
        return ""
    for m in re.finditer(rf"(?:^|[\n\r\t]){label_pattern}\s*[:\t ]+([^\n\r]+)", text, re.IGNORECASE | re.MULTILINE):
        raw_val = m.group(1).strip()
        # Multi-column table rows render adjacent columns separated by tabs or 2+ spaces
        first_cell = re.split(r"\t|\s{2,}", raw_val)[0].strip()
        dt_val = normalize_ship_date(first_cell) or normalize_ship_date(raw_val)
        if dt_val:
            return dt_val
    # Wrapped next-line layout fallback (e.g. 'Ship by:\nSat, 19 Dec, 2026 IST')
    for m in re.finditer(rf"(?:^|[\n\r]){label_pattern}\s*:?\s*[\r\n]+\s*([^\n\r]+)", text, re.IGNORECASE | re.MULTILINE):
        first_cell = re.split(r"\t|\s{2,}", m.group(1).strip())[0].strip()
        dt_val = normalize_ship_date(first_cell)
        if dt_val:
            return dt_val
    return ""


def extract_amazon_order_dates(text: str) -> dict[str, str]:
    """Extract normalized purchase_date, ship_by_date, deliver_by_date, and ship_date from Seller Central text."""
    if not text:
        return {"purchase_date": "", "ship_by_date": "", "deliver_by_date": "", "ship_date": ""}
    purchase_date = _extract_labeled_date_value(text, r"\bPurchase\s+date\b")
    ship_by_date = _extract_labeled_date_value(text, r"\bShip\s+by(?:\s+date)?\b")
    deliver_by_date = _extract_labeled_date_value(text, r"\bDeliver\s+by(?:\s+date)?\b")
    pkg_ship_date = _extract_labeled_date_value(text, r"\bShip\s+date\b")
    return {
        "purchase_date": purchase_date,
        "ship_by_date": ship_by_date,
        "deliver_by_date": deliver_by_date,
        "ship_date": pkg_ship_date or ship_by_date or purchase_date,
    }


def get_known_amazon_order_ids(include_incomplete: bool = False, skip_mode: str = "") -> set[str]:
    """Return stored Amazon order_ids so bulk Seller Central scrapers can skip duplicates fast."""
    if not DB_PATH.exists():
        return set()
    init_db()
    with _DB_LOCK:
        with _connect() as conn:
            if skip_mode == "missing_dates":
                cur = conn.execute(
                    "SELECT order_id FROM customers WHERE platform='amazon' "
                    "AND purchase_date != '' AND ship_by_date != '' AND deliver_by_date != ''"
                )
            elif include_incomplete:
                cur = conn.execute("SELECT order_id FROM customers WHERE platform='amazon'")
            else:
                cur = conn.execute(
                    "SELECT order_id FROM customers WHERE platform='amazon' "
                    "AND mobile != '' AND mobile != '-' "
                    "AND ship_date != '' AND state != '' AND (full_address != '' OR pincode != '')"
                )
            return {row["order_id"] for row in cur}


def normalize_pincode(raw: str) -> str:
    """Extract valid 6-digit Indian PIN code (starts with 1..8)."""
    if not raw:
        return ""
    m = re.search(r"(?:^|\D)([1-8]\d{5})(?:\D|$)", str(raw))
    return m.group(1) if m else ""


def clean_buyer_name(raw: str) -> str:
    """Clean OCR/CSV whitespace and trailing punctuation from buyer names."""
    s = re.sub(r"\s+", " ", (raw or "")).strip(" ,:;|\t\r\n")
    # Remove accidental Amazon '19/12 ' prefix if leaked before name
    s = re.sub(r"^\d{1,2}/\d{1,2}\s+", "", s).strip()
    if len(s) > 80:
        s = s[:80].rstrip()
    return s


def clean_full_address(raw: str) -> str:
    """Normalize a customer's street/landmark/city/state/pin address into a compact single line."""
    if not raw:
        return ""
    s = re.sub(r"[\r\n|]+", ", ", str(raw))
    s = re.sub(r"\b(?:PREPAID|COD|POD|ETP[A-Z0-9]{4,}|BOX\s+\d+\s+of\s+\d+|Not\s+for\s+resale\.?)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*,\s*,+", ", ", s)
    s = re.sub(r"\s+", " ", s).strip(" ,.;:-")
    if len(s) > 320:
        s = s[:320].rstrip(" ,")
    return s


_NOISE_CITY_RE = re.compile(
    r"\b(PREPAID|COD|POD|ETP\w+|AWB\w*|PDD|NDL|BOX|INDIA|ROAD|RD|STREET|ST|"
    r"NAGAR|COLONY|PHASE|SECTOR|FLOOR|FLAT|NEAR|OPPOSITE|OPP|BEHIND|CROSS|MAIN|LAYOUT)\b",
    re.IGNORECASE,
)


def clean_city_name(raw_city: str, pincode: str = "", state: str = "") -> str:
    """Clean a noisy city string using GeoJSON districts & Indian pincode DB."""
    geo = load_geo_lookup()
    districts = geo.get("districts", {})
    pins = geo.get("pins", {})

    s = re.sub(r"\b[1-8]\d{5}\b", " ", raw_city or "")
    s = re.sub(r"\s+", " ", s).strip(" ,.;:-")

    # Handle OCR glued repetition e.g. 'VakkomVAKKOM' -> 'Vakkom'
    glued_m = re.search(r"([A-Za-z]{3,24})\1$", s, re.IGNORECASE)
    if glued_m:
        s = glued_m.group(1)

    # Common RapidOCR city tail misreads (trailing I/1/l confusion)
    if re.search(r"chenna[l1]$", s, re.IGNORECASE):
        s = re.sub(r"chenna[l1]$", "Chennai", s, flags=re.IGNORECASE)
    elif re.search(r"mumba[l1]$", s, re.IGNORECASE):
        s = re.sub(r"mumba[l1]$", "Mumbai", s, flags=re.IGNORECASE)
    elif re.search(r"delh[l1]$", s, re.IGNORECASE):
        s = re.sub(r"delh[l1]$", "Delhi", s, flags=re.IGNORECASE)

    if s:
        low = s.lower()
        # Direct match against known district
        if low in districts:
            return districts[low]["name"]
        # Handle glued suffix inside OCR token e.g. 'Sector32BCHANDIGARH'
        for d_key, d_val in districts.items():
            if len(d_key) >= 5 and low.endswith(d_key):
                return d_val["name"]

        # Check right-most comma segments or word combinations against known districts
        parts = [p.strip() for p in re.split(r"[,/|]+", s) if p.strip()]
        for seg in reversed(parts):
            words = re.findall(r"[A-Za-z]+", seg)
            for span in (3, 2, 1):
                if len(words) >= span:
                    cand = " ".join(words[-span:]).lower()
                    if cand in districts:
                        return districts[cand]["name"]

        # Fallback: take clean trailing segment without street keywords
        tail = parts[-1] if parts else s
        words = [w for w in re.findall(r"[A-Za-z]+", tail) if len(w) > 1]
        # Drop trailing state name if accidentally included
        if state and words and normalize_indian_state(words[-1]) == state:
            words = words[:-1]
        while words and _NOISE_CITY_RE.fullmatch(words[-1]):
            words.pop()
        if words:
            picked = " ".join(words[-2:] if len(words) >= 2 and words[-2].lower() in ("new", "navi", "south", "north", "east", "west", "port", "pondicherry", "greater") else words[-1:])
            if len(picked) >= 3 and not _NOISE_CITY_RE.fullmatch(picked):
                return picked.title()

    # Fallback to pincode place_name
    if pincode and pincode in pins:
        place = (pins[pincode][2] or "").strip()
        if place:
            return place.title()
    return ""


def enrich_location_fields(city: str, state: str, pincode: str) -> tuple[str, str, str]:
    """Normalize (city, state, pincode) cross-referencing India GeoJSON + pincode table."""
    geo = load_geo_lookup()
    pins = geo.get("pins", {})
    districts = geo.get("districts", {})

    pin = normalize_pincode(pincode)
    st = normalize_indian_state(state)
    ct = clean_city_name(city, pincode=pin, state=st)

    if not st and pin and pin in pins:
        st = normalize_indian_state(pins[pin][3] or "")
    if not st and ct and ct.lower() in districts:
        st = districts[ct.lower()].get("state", "")
    if not st and pin:
        st = _infer_state_from_pincode(pin)
    if not ct and pin and pin in pins:
        ct = (pins[pin][2] or "").strip().title()
    if not ct and st in ("Chandigarh", "Delhi", "Puducherry"):
        ct = st

    return ct, st, pin


_PIN2_STATE_MAP: dict[str, str] = {
    "11": "Delhi", "12": "Haryana", "13": "Haryana",
    "14": "Punjab", "15": "Punjab", "17": "Himachal Pradesh",
    "20": "Uttar Pradesh", "21": "Uttar Pradesh", "22": "Uttar Pradesh",
    "23": "Uttar Pradesh", "25": "Uttar Pradesh", "27": "Uttar Pradesh", "28": "Uttar Pradesh",
    "30": "Rajasthan", "31": "Rajasthan", "32": "Rajasthan", "33": "Rajasthan", "34": "Rajasthan",
    "36": "Gujarat", "37": "Gujarat", "38": "Gujarat", "39": "Gujarat",
    "41": "Maharashtra", "42": "Maharashtra", "43": "Maharashtra", "44": "Maharashtra",
    "45": "Madhya Pradesh", "46": "Madhya Pradesh", "47": "Madhya Pradesh", "48": "Madhya Pradesh",
    "49": "Chhattisgarh", "50": "Telangana",
    "51": "Andhra Pradesh", "52": "Andhra Pradesh", "53": "Andhra Pradesh",
    "56": "Karnataka", "57": "Karnataka", "58": "Karnataka", "59": "Karnataka",
    "61": "Tamil Nadu", "62": "Tamil Nadu", "63": "Tamil Nadu", "64": "Tamil Nadu",
    "67": "Kerala", "68": "Kerala", "69": "Kerala",
    "70": "West Bengal", "71": "West Bengal", "72": "West Bengal",
    "75": "Odisha", "76": "Odisha", "77": "Odisha", "78": "Assam",
}


def _infer_state_from_pincode(pin: str) -> str:
    if len(pin) != 6 or not pin.isdigit():
        return ""
    if pin.startswith("160"):
        return "Chandigarh"
    if pin.startswith("403"):
        return "Goa"
    if pin.startswith(("400", "401", "402", "404")):
        return "Maharashtra"
    if pin.startswith("605"):
        return "Puducherry"
    if pin.startswith(("600", "601", "602", "603", "604", "606", "607", "608", "609")):
        return "Tamil Nadu"
    if pin.startswith("194"):
        return "Ladakh"
    if pin.startswith(("18", "19")):
        return "Jammu and Kashmir"
    return _PIN2_STATE_MAP.get(pin[:2], "")


def resolve_coordinates(city: str, state: str, pincode: str) -> tuple[float, float, str] | None:
    """Resolve [lon, lat, source] for a customer order using Pin -> City -> Pin3 -> State."""
    geo = load_geo_lookup()
    pins = geo.get("pins", {})
    pin3 = geo.get("pin3", {})
    districts = geo.get("districts", {})
    states = geo.get("states", {})

    if pincode and pincode in pins:
        lon, lat = pins[pincode][0], pins[pincode][1]
        return float(lon), float(lat), "pincode"
    if city:
        low = city.strip().lower()
        if low in districts:
            lon, lat = districts[low]["coord"]
            return float(lon), float(lat), "district"
    if pincode and len(pincode) >= 3 and pincode[:3] in pin3:
        lon, lat = pin3[pincode[:3]]
        return float(lon), float(lat), "pin3"
    if state and state in states:
        lon, lat = states[state]
        return float(lon), float(lat), "state"
    return None


# ── Seller Central & PDF Label Parsers ────────────────────────────────────
_AMAZON_CUSTOM_PHONE_RE = re.compile(
    r"(?:Please\s+)?Share\s+Your\s+Whatsapp\s+Number[^:]{0,160}:[\s\r\n]*(?:\+?91[\s-]*)?(0?[6-9]\d{9})\b",
    re.IGNORECASE,
)
_AMAZON_CUSTOM_PHONE_ALT_RE = re.compile(
    r"(?:Whatsapp\s+Number|alignment\s+doubts[^:]{0,100}|contact\s+you\s+easily)[^:]{0,100}:[\s\r\n]*(?:\+?91[\s-]*)?(0?[6-9]\d{9})\b",
    re.IGNORECASE,
)


def extract_amazon_custom_phone(page_text: str) -> str:
    """Extract customer WhatsApp/mobile number from Amazon Seller Central Customisations."""
    if not page_text:
        return "-"
    for rx in (_AMAZON_CUSTOM_PHONE_RE, _AMAZON_CUSTOM_PHONE_ALT_RE):
        for m in rx.finditer(page_text):
            norm = normalize_mobile(m.group(1))
            if norm != "-":
                return norm
    return "-"


_AMZ_SKIP_NAME_LINE_RE = re.compile(
    r"^(?:\d{1,2}/\d{1,2}|PDD\b.*|PREPAID|COD|POD|SUR|CLOSED|SAT/?SUN|SUN|AWB\d*|[\d.]+\s*kgs?)$",
    re.IGNORECASE,
)


def parse_amazon_label_text(text: str) -> dict[str, str] | None:
    """Parse buyer_name, order_id, ship_date, city, state, pincode from one Amazon label quadrant."""
    if not text or not text.strip():
        return None

    # Normalize delimiter variants ('|' joined by OCR vs '\n' from PyMuPDF text)
    raw_lines = [ln.strip() for ln in re.split(r"[\r\n|]+", text) if ln.strip()]
    joined = "\n".join(raw_lines)

    # 1. Full Amazon Order ID (tolerate OCR '0rderld:404...' and missing hyphens)
    order_id = ""
    oid_m = re.search(
        r"[O0]rder\s*[Iil1]d\s*:?\s*(\d{3}[-\s]?\d{7}[-\s]?\d{7}|\d{17})",
        joined,
        re.IGNORECASE,
    )
    if oid_m:
        order_id = normalize_order_id("amazon", oid_m.group(1))
    else:
        oid_fb = re.search(r"\b(\d{3}-\d{7}-\d{7})\b", joined)
        if oid_fb:
            order_id = oid_fb.group(1)
    if not order_id:
        return None

    # 2. Ship Date (primary: 'Ship Date: DD/MM/YYYY', fallback: bottom DATE '12-162026')
    ship_date = ""
    sd_m = re.search(r"Ship\s*Date\s*:?\s*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})", joined, re.IGNORECASE)
    if sd_m:
        ship_date = normalize_ship_date(sd_m.group(1), prefer_mdy=False)
    if not ship_date:
        inv_m = re.search(r"\bIN\d+\s*\n\s*(\d{2}-?\d{2}-?20\d{2})\b", joined)
        if inv_m:
            ship_date = normalize_ship_date(inv_m.group(1), prefer_mdy=True)

    # 3. Isolate customer destination zone BEFORE seller's Ship From / Return Address!
    #    (Seller address in Chennai always has TAMIL NADU 600087 which must NEVER leak into buyer location.)
    end_idx = len(joined)
    for boundary_rx in (
        r"[O0]rder\s*[Iil1]d",
        r"Ship\s*Date",
        r"Ship\s*From",
        r"Return\s*Address",
        r"Customer\s*Self\s*Declaration",
        r"Sold\s*on\s*:",
    ):
        bm = re.search(boundary_rx, joined, re.IGNORECASE)
        if bm and bm.start() < end_idx:
            end_idx = bm.start()

    start_m = re.search(r"Ship\s*To\s*:?", joined, re.IGNORECASE)
    buyer_zone = joined[start_m.end():end_idx] if start_m else joined[:end_idx]
    b_lines = [ln.strip() for ln in buyer_zone.splitlines() if ln.strip()]

    # 4. Buyer Name: first valid non-metadata line after Ship To:
    buyer_name = ""
    for ln in b_lines:
        if _AMZ_SKIP_NAME_LINE_RE.match(ln):
            continue
        if re.match(r"^(?:Landmark|NDL|BOX|DELIVERY|SECTOR|SORTZONE)\b", ln, re.IGNORECASE):
            continue
        # Strip inline date tokens like '19/12 '
        cand = clean_buyer_name(ln)
        if cand and re.search(r"[A-Za-z]{2,}", cand):
            buyer_name = cand
            break

    # 5. State, Pincode & City inside buyer_zone
    #    Filter out routing/metadata lines for pincode/city detection, keeping BOX/NDL out of address
    state = ""
    pincode = ""
    pin_line_idx = -1
    addr_lines: list[str] = []

    for ln in b_lines:
        st_cand = normalize_indian_state(ln)
        if st_cand and not state:
            state = st_cand
        # Skip ONLY pure standalone state lines (never discard address lines containing pincodes!)
        if st_cand and not re.search(r"\d{4,6}", ln) and len(re.sub(r"[^A-Za-z]", "", ln)) <= len(re.sub(r"[^A-Za-z]", "", st_cand)) + 4:
            continue
        if re.match(r"^(?:DELIVERY\s*STATION|SECTOR|SORTZONE)$|^(?:NDL\s*:|BOX\s+\d+\s+of\s+\d+|Landmark\s*:)", ln, re.IGNORECASE):
            continue
        if _AMZ_SKIP_NAME_LINE_RE.match(ln):
            continue
        addr_lines.append(ln)

    # Search from bottom up inside addr_lines for Indian 6-digit pincode (even glued e.g. BENGALURU560076)
    for idx in range(len(addr_lines) - 1, -1, -1):
        pm = re.search(r"(?:^|[A-Za-z\s,])([1-8]\d{5})\b", addr_lines[idx])
        if pm:
            pincode = pm.group(1)
            pin_line_idx = idx
            break

    raw_city = ""
    if pin_line_idx >= 0:
        line_with_pin = addr_lines[pin_line_idx]
        glued_m = re.search(r"([A-Za-z][A-Za-z\s]{1,30}?)\s*" + re.escape(pincode), line_with_pin)
        if glued_m and not _NOISE_CITY_RE.fullmatch(glued_m.group(1).strip()):
            raw_city = glued_m.group(1)
        elif pin_line_idx > 0:
            # Look backwards past courier noise tokens like 'PREPAID' / 'ETPDBL2HT'
            for prev_i in range(pin_line_idx - 1, -1, -1):
                prev_ln = addr_lines[prev_i]
                if re.fullmatch(r"[A-Z0-9]{6,12}", prev_ln):
                    continue
                raw_city = prev_ln
                break

    city, state, pincode = enrich_location_fields(raw_city, state, pincode)
    dest_slice = addr_lines[: pin_line_idx + 1] if pin_line_idx >= 0 else addr_lines
    raw_addr_lines: list[str] = []
    for ln in dest_slice:
        if buyer_name and ln.strip().lower() == buyer_name.strip().lower():
            continue
        if re.fullmatch(r"[A-Za-z0-9]{7,12}", ln.strip()) and any(c.isdigit() for c in ln) and any(c.isalpha() for c in ln):
            continue
        raw_addr_lines.append(ln.strip())
    if state and not any(state.lower() in x.lower() for x in raw_addr_lines):
        raw_addr_lines.append(state)
    full_address = clean_full_address(", ".join(raw_addr_lines))
    return {
        "platform": "amazon",
        "order_id": order_id,
        "oid4": compute_oid4("amazon", order_id),
        "buyer_name": buyer_name,
        "mobile": "-",
        "ship_date": ship_date,
        "city": city,
        "state": state,
        "pincode": pincode,
        "full_address": full_address,
    }


def parse_flipkart_label_text(text: str) -> dict[str, str] | None:
    """Parse buyer_name, order_id, ship_date, city, state, pincode from one Flipkart quadrant."""
    if not text or not text.strip():
        return None

    # Ignore leaked Tax Invoice fragments from adjacent vertically overlapping quadrant
    start_m = re.search(r"(?:E-?Kart\s+Logistics|Use\s+Transparent\s+Packaging)", text, re.IGNORECASE)
    body = text[start_m.start():] if start_m else text
    tax_m = re.search(r"\bTax\s+Invoice\b", body, re.IGNORECASE)
    if tax_m:
        body = body[:tax_m.start()]

    oid_m = re.search(r"\b(OD\d{14,24})\b", body)
    if not oid_m:
        return None
    order_id = normalize_order_id("flipkart", oid_m.group(1))

    # Ship date: "Printed at 2138 hrs, 18/12/26"
    ship_date = ""
    sd_m = re.search(r"Printed\s+at\s+\d{3,4}\s*hrs,\s*(\d{1,2}/\d{1,2}/\d{2,4})", body, re.IGNORECASE)
    if sd_m:
        ship_date = normalize_ship_date(sd_m.group(1), prefer_mdy=False)

    # Buyer block starts at Shipping/Customer address:
    addr_start = re.search(r"Shipping/Customer\s+address\s*:", body, re.IGNORECASE)
    addr_zone = body[addr_start.end():] if addr_start else body

    # Buyer Name between 'Name:' and first comma (allowing line wrap across up to 2 lines)
    buyer_name = ""
    nm_m = re.search(r"Name\s*:\s*([^\n]{1,70}(?:\n[^\n]{1,40})?)", addr_zone, re.IGNORECASE)
    if nm_m:
        chunk = nm_m.group(1)
        if "," in chunk:
            chunk = chunk.split(",", 1)[0]
        else:
            chunk = chunk.splitlines()[0]
        buyer_name = clean_buyer_name(chunk)

    # Destination line: e.g. "Chittoor - 517425, IN-AP" OR clipped "P\n412105 IN MH"
    raw_city, state, pincode = "", "", ""
    loc_m = re.search(
        r"([A-Za-z][A-Za-z\s.&()'-]{1,50}?)\s*[-–]\s*([1-8]\d{5})\s*,\s*(IN[-\s]?[A-Z]{2}|[A-Za-z\s&]{2,40})",
        addr_zone,
    )
    if loc_m:
        raw_city = loc_m.group(1).strip()
        pincode = loc_m.group(2).strip()
        state = normalize_indian_state(loc_m.group(3).strip())
    else:
        pin_iso_m = re.search(r"\b([1-8]\d{5})\s*[,]?\s*(IN[-\s]?[A-Z]{2})\b", addr_zone)
        if pin_iso_m:
            pincode = pin_iso_m.group(1).strip()
            state = normalize_indian_state(pin_iso_m.group(2).strip())
        else:
            pin_m = re.search(r"\b([1-8]\d{5})\b", addr_zone)
            if pin_m:
                pincode = pin_m.group(1)

        # Recover known Indian district/city name from the address lines when trailing city line was clipped
        districts = load_geo_lookup().get("districts", {})
        tokens = re.findall(r"[A-Za-z]+", addr_zone)
        for tok in reversed(tokens):
            tl = tok.lower()
            if tl in districts and (not state or districts[tl].get("state") == state):
                raw_city = districts[tl]["name"]
                break

    city, state, pincode = enrich_location_fields(raw_city, state, pincode)
    # Extract clean street/location portion after Name: ... up to Not for resale
    addr_clean_src = re.sub(r"^\s*Name\s*:.*?(?:,|\n)", "", addr_zone, count=1, flags=re.IGNORECASE | re.DOTALL)
    nfr_m = re.search(r"Not\s+for\s+resale|Printed\s+at\s+\d", addr_clean_src, re.IGNORECASE)
    if nfr_m:
        addr_clean_src = addr_clean_src[:nfr_m.start()]
    full_address = clean_full_address(addr_clean_src)
    if state and state.lower() not in full_address.lower():
        full_address = clean_full_address(f"{full_address}, {state}")
    return {
        "platform": "flipkart",
        "order_id": order_id,
        "oid4": compute_oid4("flipkart", order_id),
        "buyer_name": buyer_name,
        "mobile": "-",
        "ship_date": ship_date,
        "city": city,
        "state": state,
        "pincode": pincode,
        "full_address": full_address,
    }


# ── Folder / Report Mobile Enrichment Helpers ─────────────────────────────
def collect_mobiles_from_folder_tree(folder_path: str | Path, platform: str) -> tuple[dict[str, str], dict[str, str]]:
    """Scan a working folder and sibling image folders/reports for customer mobile numbers.

    Returns ``(by_order_id, by_oid4)`` dicts mapping ID -> normalized 10-digit mobile.
    Designed to never raise on missing/unreadable files.
    """
    by_order_id: dict[str, str] = {}
    by_oid4: dict[str, str] = {}
    try:
        base = Path(folder_path).resolve()
    except Exception:
        return by_order_id, by_oid4

    search_roots: list[Path] = []
    for candidate in (base, base.parent):
        if candidate.exists() and candidate not in search_roots:
            search_roots.append(candidate)

    # 1. Scan ship-1-1-image / ship-4-6-image folder names for <Name>-<oid4>-<phone>-...
    #    and <Name>-<oid4>-<count>p-<phone> (both Amazon WhatsApp & Flipkart whatsapp_flipkart folders)
    img_dir_names = {"ship-1-1-image", "ship-4-6-image", "ship_1_1_image", "ship_4_6_image", "whatsapp"}
    seen_dirs: set[Path] = set()
    for root in search_roots:
        for child in [root] + [p for p in root.iterdir() if p.is_dir()]:
            if child.name.lower() in img_dir_names or child == base:
                if child in seen_dirs:
                    continue
                seen_dirs.add(child)
                try:
                    for entry in os.scandir(child):
                        if not entry.is_dir():
                            continue
                        name = entry.name
                        # Amazon WhatsApp format: <name>-<4digits>-<phone>-<qty>p or <name>-<oid4>-<phone>
                        # Flipkart format: <name>-<4digits>-<qty>p-<phone> or <name>-<4digits>-<phone>
                        m_oid = re.search(r"-(\d{4})(?:-|$)", name)
                        m_ph = re.search(r"(?:^|-)((?:\+?91)?[6-9]\d{9})(?:-|$)", name)
                        if m_oid and m_ph:
                            mob = normalize_mobile(m_ph.group(1))
                            if mob != "-":
                                by_oid4.setdefault(m_oid.group(1), mob)
                except OSError:
                    continue

    # 2. Scan Flipkart WhatsAppMediaReport.csv for Order ID / OID4 -> Mobile
    if platform == "flipkart":
        for root in search_roots:
            csv_path = root / "WhatsAppMediaReport.csv"
            if csv_path.is_file():
                try:
                    with open(csv_path, encoding="utf-8-sig", errors="replace") as f:
                        reader = csv.DictReader(f)
                        for row in reader:
                            mob = normalize_mobile(row.get("Sender_Mobile") or row.get("Mobile") or row.get("Phone") or "")
                            if mob == "-":
                                continue
                            oid = normalize_order_id("flipkart", row.get("Order_ID") or row.get("Order Id") or "")
                            if oid.startswith("OD"):
                                by_order_id[oid] = mob
                                oid4 = compute_oid4("flipkart", oid)
                                if oid4:
                                    by_oid4.setdefault(oid4, mob)
                            folder_col = row.get("Renamed_Folder") or row.get("Folder") or ""
                            m_oid = re.search(r"-(\d{4})(?:-|$)", folder_col)
                            if m_oid:
                                by_oid4.setdefault(m_oid.group(1), mob)
                except Exception:
                    pass

    return by_order_id, by_oid4


# ── SQLite Persistence & Daily CSV Files ──────────────────────────────────
def _connect() -> sqlite3.Connection:
    CUSTOMER_TRACK_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(DB_PATH), timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    return conn


def init_db() -> None:
    """Create customer_tracking SQLite tables, migrate legacy columns, then build indexes."""
    with _DB_LOCK:
        with _connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS customers (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    platform TEXT NOT NULL,
                    order_id TEXT NOT NULL,
                    oid4 TEXT DEFAULT '',
                    buyer_name TEXT DEFAULT '',
                    mobile TEXT DEFAULT '-',
                    ship_date TEXT DEFAULT '',
                    purchase_date TEXT DEFAULT '',
                    ship_by_date TEXT DEFAULT '',
                    deliver_by_date TEXT DEFAULT '',
                    city TEXT DEFAULT '',
                    state TEXT DEFAULT '',
                    pincode TEXT DEFAULT '',
                    full_address TEXT DEFAULT '',
                    source TEXT DEFAULT '',
                    updated_at TEXT NOT NULL,
                    UNIQUE(platform, order_id)
                )
                """
            )
            cols = {r[1] for r in conn.execute("PRAGMA table_info(customers)").fetchall()}
            if "full_address" not in cols:
                conn.execute("ALTER TABLE customers ADD COLUMN full_address TEXT DEFAULT ''")
            if "purchase_date" not in cols:
                conn.execute("ALTER TABLE customers ADD COLUMN purchase_date TEXT DEFAULT ''")
            if "ship_by_date" not in cols:
                conn.execute("ALTER TABLE customers ADD COLUMN ship_by_date TEXT DEFAULT ''")
            if "deliver_by_date" not in cols:
                conn.execute("ALTER TABLE customers ADD COLUMN deliver_by_date TEXT DEFAULT ''")

            # Remove any duplicate order_id rows from legacy imports before enforcing strict uniqueness
            dup_cnt = conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT order_id) FROM customers"
            ).fetchone()[0]
            if dup_cnt:
                conn.execute(
                    """
                    DELETE FROM customers
                    WHERE id NOT IN (
                        SELECT MAX(id) FROM customers GROUP BY order_id
                    )
                    """
                )

            conn.executescript(
                """
                CREATE INDEX IF NOT EXISTS idx_ct_platform_date ON customers(platform, ship_date);
                CREATE INDEX IF NOT EXISTS idx_ct_ship_date ON customers(ship_date);
                CREATE INDEX IF NOT EXISTS idx_ct_purchase_date ON customers(purchase_date);
                CREATE INDEX IF NOT EXISTS idx_ct_ship_by_date ON customers(ship_by_date);
                CREATE INDEX IF NOT EXISTS idx_ct_deliver_by_date ON customers(deliver_by_date);
                CREATE INDEX IF NOT EXISTS idx_ct_oid4 ON customers(oid4);
                CREATE INDEX IF NOT EXISTS idx_ct_state ON customers(state);
                CREATE INDEX IF NOT EXISTS idx_ct_city ON customers(city);
                CREATE INDEX IF NOT EXISTS idx_ct_pincode ON customers(pincode);
                CREATE INDEX IF NOT EXISTS idx_ct_mobile ON customers(mobile);
                CREATE UNIQUE INDEX IF NOT EXISTS idx_ct_order_id_uniq ON customers(order_id);
                """
            )


def _prepare_record(raw: dict[str, Any], default_source: str = "") -> tuple | None:
    platform = (raw.get("platform") or "").strip().lower()
    if platform not in ("amazon", "flipkart"):
        return None
    order_id = normalize_order_id(platform, raw.get("order_id") or "")
    if not order_id:
        return None

    oid4 = (raw.get("oid4") or "").strip() or compute_oid4(platform, order_id)
    buyer_name = clean_buyer_name(raw.get("buyer_name") or "")
    mobile = normalize_mobile(raw.get("mobile") or "-")
    purchase_date = normalize_ship_date(raw.get("purchase_date") or "")
    ship_by_date = normalize_ship_date(raw.get("ship_by_date") or "")
    deliver_by_date = normalize_ship_date(raw.get("deliver_by_date") or "")
    ship_date = normalize_ship_date(raw.get("ship_date") or "") or ship_by_date
    city, state, pincode = enrich_location_fields(
        raw.get("city") or "",
        raw.get("state") or "",
        raw.get("pincode") or "",
    )
    full_address = clean_full_address(raw.get("full_address") or "")
    if not full_address and any((city, state, pincode)):
        full_address = ", ".join(p for p in (city, pincode, state) if p)
    source = (raw.get("source") or default_source or "").strip()
    now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return (
        platform, order_id, oid4, buyer_name, mobile,
        ship_date, purchase_date, ship_by_date, deliver_by_date,
        city, state, pincode, full_address, source, now_iso,
    )


_UPSERT_SQL = """
INSERT INTO customers (
    platform, order_id, oid4, buyer_name, mobile,
    ship_date, purchase_date, ship_by_date, deliver_by_date,
    city, state, pincode, full_address, source, updated_at
) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
ON CONFLICT(platform, order_id) DO UPDATE SET
    oid4 = CASE WHEN excluded.oid4 != '' THEN excluded.oid4 ELSE customers.oid4 END,
    buyer_name = CASE WHEN excluded.buyer_name != '' THEN excluded.buyer_name ELSE customers.buyer_name END,
    mobile = CASE
        WHEN excluded.mobile NOT IN ('', '-') THEN excluded.mobile
        WHEN customers.mobile NOT IN ('', '-') THEN customers.mobile
        ELSE '-'
    END,
    ship_date = CASE WHEN excluded.ship_date != '' THEN excluded.ship_date ELSE customers.ship_date END,
    purchase_date = CASE WHEN excluded.purchase_date != '' THEN excluded.purchase_date ELSE customers.purchase_date END,
    ship_by_date = CASE WHEN excluded.ship_by_date != '' THEN excluded.ship_by_date ELSE customers.ship_by_date END,
    deliver_by_date = CASE WHEN excluded.deliver_by_date != '' THEN excluded.deliver_by_date ELSE customers.deliver_by_date END,
    city = CASE WHEN excluded.city != '' THEN excluded.city ELSE customers.city END,
    state = CASE WHEN excluded.state != '' THEN excluded.state ELSE customers.state END,
    pincode = CASE WHEN excluded.pincode != '' THEN excluded.pincode ELSE customers.pincode END,
    full_address = CASE
        WHEN excluded.full_address != '' AND LENGTH(excluded.full_address) >= LENGTH(customers.full_address) THEN excluded.full_address
        WHEN customers.full_address != '' THEN customers.full_address
        ELSE excluded.full_address
    END,
    source = CASE WHEN excluded.source != '' THEN excluded.source ELSE customers.source END,
    updated_at = excluded.updated_at
"""


def _merge_tuple(existing: tuple, incoming: tuple) -> tuple:
    """Combine two prepared record tuples for the same order_id without losing richer fields."""
    # tuple: (platform, order_id, oid4, buyer_name, mobile, ship_date, purchase_date, ship_by_date, deliver_by_date, city, state, pincode, full_address, source, now_iso)
    plat = existing[0] or incoming[0]
    oid = existing[1] or incoming[1]
    oid4 = existing[2] or incoming[2]
    bname = existing[3] or incoming[3]
    mob = existing[4] if existing[4] not in ("", "-") else incoming[4]
    sdate = existing[5] or incoming[5]
    pdate = existing[6] or incoming[6]
    sbdate = existing[7] or incoming[7]
    dbdate = existing[8] or incoming[8]
    city = existing[9] or incoming[9]
    state = existing[10] or incoming[10]
    pin = existing[11] or incoming[11]
    addr = incoming[12] if len(incoming[12]) > len(existing[12]) else (existing[12] or incoming[12])
    src = existing[13] or incoming[13]
    return (plat, oid, oid4, bname, mob, sdate, pdate, sbdate, dbdate, city, state, pin, addr, src, incoming[14])


def upsert_orders(
    records: list[dict[str, Any]],
    source: str = "",
    sync_daily: bool = True,
) -> dict[str, Any]:
    """Batch upsert unique customer records by order_id, skipping exact duplicate repeats."""
    global _DB_VERSION
    init_db()

    # Step 1: Normalize and deduplicate inside the incoming batch by order_id
    by_oid: dict[str, tuple] = {}
    batch_dups = 0
    for r in records:
        tup = _prepare_record(r, default_source=source)
        if not tup:
            continue
        oid = tup[1]
        if oid in by_oid:
            batch_dups += 1
            by_oid[oid] = _merge_tuple(by_oid[oid], tup)
        else:
            by_oid[oid] = tup

    if not by_oid:
        return {
            "processed": 0,
            "inserted": 0,
            "updated": 0,
            "skipped_duplicates": 0,
            "touched_dates": [],
        }

    to_insert: list[tuple] = []
    to_update: list[tuple] = []
    db_dups = 0
    touched_dates: set[str] = set()
    oid_keys = list(by_oid.keys())

    with _DB_LOCK:
        with _connect() as conn:
            existing_map: dict[str, sqlite3.Row] = {}
            for chunk_start in range(0, len(oid_keys), 500):
                chunk = oid_keys[chunk_start:chunk_start + 500]
                placeholders = ",".join("?" for _ in chunk)
                cur = conn.execute(
                    f"""
                    SELECT order_id, oid4, buyer_name, mobile, ship_date,
                           purchase_date, ship_by_date, deliver_by_date,
                           city, state, pincode, full_address
                    FROM customers
                    WHERE order_id IN ({placeholders})
                    """,
                    chunk,
                )
                for row in cur:
                    existing_map[row["order_id"]] = row

            for oid, tup in by_oid.items():
                ex = existing_map.get(oid)
                if ex is None:
                    to_insert.append(tup)
                    touched_dates.add(tup[5] or "undated")
                    continue

                # Already exists in DB: only update if incoming record contributes missing/richer data!
                adds_oid4 = bool(tup[2] and not ex["oid4"])
                adds_name = bool(tup[3] and not ex["buyer_name"])
                adds_mob = bool(tup[4] not in ("", "-") and ex["mobile"] in ("", "-"))
                adds_date = bool(tup[5] and not ex["ship_date"])
                adds_pdate = bool(tup[6] and not ex["purchase_date"])
                adds_sbdate = bool(tup[7] and not ex["ship_by_date"])
                adds_dbdate = bool(tup[8] and not ex["deliver_by_date"])
                adds_city = bool(tup[9] and not ex["city"])
                adds_state = bool(tup[10] and not ex["state"])
                adds_pin = bool(tup[11] and not ex["pincode"])
                adds_addr = bool(tup[12] and len(tup[12]) > len(ex["full_address"] or ""))

                if (
                    adds_oid4 or adds_name or adds_mob or adds_date
                    or adds_pdate or adds_sbdate or adds_dbdate
                    or adds_city or adds_state or adds_pin or adds_addr
                ):
                    to_update.append(tup)
                    if ex["ship_date"] and tup[5] and ex["ship_date"] != tup[5]:
                        touched_dates.add(ex["ship_date"])
                    elif not ex["ship_date"] and tup[5]:
                        touched_dates.add("undated")
                    touched_dates.add(tup[5] or ex["ship_date"] or "undated")
                else:
                    db_dups += 1

            if to_insert:
                conn.executemany(_UPSERT_SQL, to_insert)
            if to_update:
                conn.executemany(_UPSERT_SQL, to_update)
            if to_insert or to_update:
                conn.commit()

        if to_insert or to_update:
            with _CLUSTER_CACHE_LOCK:
                _DB_VERSION += 1
                _CLUSTER_CACHE.clear()

    if sync_daily and touched_dates:
        sync_daily_csvs(touched_dates)

    return {
        "processed": len(to_insert) + len(to_update),
        "inserted": len(to_insert),
        "updated": len(to_update),
        "skipped_duplicates": batch_dups + db_dups,
        "touched_dates": sorted(touched_dates),
    }


def upsert_single_order(
    platform: str,
    order_id: str,
    buyer_name: str = "",
    mobile: str = "-",
    ship_date: str = "",
    purchase_date: str = "",
    ship_by_date: str = "",
    deliver_by_date: str = "",
    city: str = "",
    state: str = "",
    pincode: str = "",
    full_address: str = "",
    source: str = "",
    sync_daily: bool = True,
) -> None:
    """Convenience single-order recorder safe to call from live download hooks."""
    upsert_orders(
        [{
            "platform": platform,
            "order_id": order_id,
            "buyer_name": buyer_name,
            "mobile": mobile,
            "ship_date": ship_date,
            "purchase_date": purchase_date,
            "ship_by_date": ship_by_date,
            "deliver_by_date": deliver_by_date,
            "city": city,
            "state": state,
            "pincode": pincode,
            "full_address": full_address,
            "source": source,
        }],
        source=source,
        sync_daily=sync_daily,
    )


# ── Non-Blocking Background Dispatchers (Zero Latency on Active Modules) ─
_BG_LOCK = threading.Lock()
_BG_EXECUTOR = ThreadPoolExecutor(max_workers=2, thread_name_prefix="ct_bg")
_BG_FUTURES: list[Future] = []


def _submit_bg(fn, *args, **kwargs) -> Future:
    fut = _BG_EXECUTOR.submit(fn, *args, **kwargs)
    with _BG_LOCK:
        _BG_FUTURES[:] = [f for f in _BG_FUTURES if not f.done()]
        _BG_FUTURES.append(fut)
    return fut


def wait_for_bg_tasks(timeout: float = 60.0) -> None:
    """Block until queued background tracking jobs complete (used on exit/tests)."""
    deadline = time.perf_counter() + timeout
    while True:
        with _BG_LOCK:
            pending = [f for f in _BG_FUTURES if not f.done()]
        if not pending:
            return
        rem = deadline - time.perf_counter()
        if rem <= 0:
            return
        try:
            pending[0].result(timeout=min(rem, 1.0))
        except Exception:
            pass


atexit.register(wait_for_bg_tasks, 10.0)


def enqueue_single_order(
    platform: str,
    order_id: str,
    buyer_name: str = "",
    mobile: str = "-",
    ship_date: str = "",
    purchase_date: str = "",
    ship_by_date: str = "",
    deliver_by_date: str = "",
    city: str = "",
    state: str = "",
    pincode: str = "",
    full_address: str = "",
    source: str = "",
) -> None:
    """Queue a single-order upsert asynchronously without blocking live downloaders."""
    _submit_bg(
        upsert_single_order,
        platform=platform,
        order_id=order_id,
        buyer_name=buyer_name,
        mobile=mobile,
        ship_date=ship_date,
        purchase_date=purchase_date,
        ship_by_date=ship_by_date,
        deliver_by_date=deliver_by_date,
        city=city,
        state=state,
        pincode=pincode,
        full_address=full_address,
        source=source,
        sync_daily=True,
    )


def _infer_ship_date_fallback(folder_path: str | Path) -> str:
    try:
        from wholesome_report import infer_date_from_base_folder
        return infer_date_from_base_folder(folder_path) or ""
    except Exception:
        return ""


def _bg_process_flipkart_labels(texts: list[str], output_folder: str | Path) -> None:
    by_oid_m, by_oid4_m = collect_mobiles_from_folder_tree(output_folder, "flipkart")
    fallback_date = _infer_ship_date_fallback(output_folder)
    fk_records: list[dict[str, Any]] = []
    for qt in texts:
        rec = parse_flipkart_label_text(qt)
        if not rec:
            continue
        if fallback_date and not rec.get("ship_date"):
            rec["ship_date"] = fallback_date
        mob = by_oid_m.get(rec["order_id"]) or by_oid4_m.get(rec["oid4"]) or "-"
        if mob != "-":
            rec["mobile"] = mob
        rec["source"] = "flipkart_label_pdf"
        fk_records.append(rec)
    if fk_records:
        upsert_orders(fk_records, source="flipkart_label_pdf", sync_daily=True)


def enqueue_flipkart_label_tracking(texts: list[str], output_folder: str | Path) -> None:
    """Parse and store Flipkart label customers asynchronously after PDF stamping finishes."""
    if not texts:
        return
    _submit_bg(_bg_process_flipkart_labels, list(texts), str(output_folder))


def _bg_process_amazon_label_pdf(label_pdf_path: str, output_folder: str) -> None:
    import fitz

    doc = fitz.open(label_pdf_path)
    total_pages = len(doc)
    doc.close()
    if total_pages == 0:
        return

    cpu_n = os.cpu_count() or 4
    n_workers = min(max(1, cpu_n), total_pages, 4)
    worker_pages: list[list[int]] = [[] for _ in range(n_workers)]
    for pno in range(total_pages):
        worker_pages[pno % n_workers].append(pno)

    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    parsed_records: list[dict[str, Any]] = []
    rec_lock = threading.Lock()
    procs: list[subprocess.Popen] = []

    def _run_worker(pages: list[int]) -> None:
        proc = subprocess.Popen(
            [sys.executable, str(WORKER_SCRIPT)],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=creation_flags,
        )
        procs.append(proc)
        proc.stdin.write(json.dumps({"pdf_path": label_pdf_path, "pages": pages}) + "\n")
        proc.stdin.close()
        assert proc.stdout is not None
        for raw_line in proc.stdout:
            line = raw_line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError:
                continue
            if msg.get("type") == "page":
                page_recs = []
                for qt in (msg.get("texts") or []):
                    rec = parse_amazon_label_text(qt)
                    if rec:
                        rec["source"] = "amazon_label_pdf"
                        page_recs.append(rec)
                if page_recs:
                    with rec_lock:
                        parsed_records.extend(page_recs)
        proc.wait()

    ths = [threading.Thread(target=_run_worker, args=(pgs,), daemon=True) for pgs in worker_pages if pgs]
    for th in ths:
        th.start()
    for th in ths:
        th.join()

    if not parsed_records:
        return

    by_oid_m, by_oid4_m = collect_mobiles_from_folder_tree(output_folder, "amazon")
    fallback_date = _infer_ship_date_fallback(output_folder)
    for rec in parsed_records:
        if fallback_date and not rec.get("ship_date"):
            rec["ship_date"] = fallback_date
        mob = by_oid_m.get(rec["order_id"]) or by_oid4_m.get(rec["oid4"]) or "-"
        if mob != "-":
            rec["mobile"] = mob
    enrich_amazon_records_from_db(parsed_records)
    upsert_orders(parsed_records, source="amazon_label_pdf", sync_daily=True)


def enqueue_amazon_label_tracking(label_pdf: str | Path, output_folder: str | Path) -> None:
    """Queue asynchronous Amazon customer tracking after label stamping PDF saves."""
    _submit_bg(_bg_process_amazon_label_pdf, str(label_pdf), str(output_folder))


def enrich_amazon_records_from_db(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Fill missing mobile numbers on scanned Amazon label records from DB if matched by order_id or oid4."""
    need = [r for r in records if normalize_mobile(r.get("mobile") or "") == "-"]
    if not need or not DB_PATH.exists():
        return records

    init_db()
    oid_list = list({normalize_order_id("amazon", r["order_id"]) for r in need if r.get("order_id")})
    with _DB_LOCK:
        with _connect() as conn:
            oid_map: dict[str, str] = {}
            for chunk_start in range(0, len(oid_list), 500):
                chunk = oid_list[chunk_start:chunk_start + 500]
                placeholders = ",".join("?" for _ in chunk)
                cur = conn.execute(
                    f"SELECT order_id, mobile FROM customers WHERE platform='amazon' AND mobile NOT IN ('','-') AND order_id IN ({placeholders})",
                    chunk,
                )
                for row in cur:
                    oid_map[row["order_id"]] = row["mobile"]
    for r in records:
        if normalize_mobile(r.get("mobile") or "") == "-":
            oid = normalize_order_id("amazon", r.get("order_id") or "")
            if oid in oid_map:
                r["mobile"] = oid_map[oid]
    return records


def sync_daily_csvs(dates: set[str] | list[str]) -> None:
    """Write/refresh daily CSV files in ``C:\\PIXLUVREPORTS\\CUSTOMER TRACK\\daily``."""
    init_db()
    DAILY_DIR.mkdir(parents=True, exist_ok=True)
    with _DB_LOCK:
        with _connect() as conn:
            for d_str in sorted(set(dates)):
                if d_str == "undated" or not d_str:
                    cur = conn.execute(
                        "SELECT platform, order_id, oid4, buyer_name, mobile, ship_date, "
                        "purchase_date, ship_by_date, deliver_by_date, city, state, pincode, full_address, source, updated_at "
                        "FROM customers WHERE ship_date = '' ORDER BY platform, order_id"
                    )
                    out_file = DAILY_DIR / "customers_undated.csv"
                else:
                    cur = conn.execute(
                        "SELECT platform, order_id, oid4, buyer_name, mobile, ship_date, "
                        "purchase_date, ship_by_date, deliver_by_date, city, state, pincode, full_address, source, updated_at "
                        "FROM customers WHERE ship_date = ? ORDER BY platform, order_id",
                        (d_str,),
                    )
                    out_file = DAILY_DIR / f"customers_{d_str}.csv"
                rows = cur.fetchall()
                if not rows:
                    if d_str == "undated" and out_file.exists():
                        out_file.unlink(missing_ok=True)
                    continue
                tmp_path = out_file.with_suffix(".csv.tmp")
                with open(tmp_path, "w", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f)
                    w.writerow(CSV_COLUMNS)
                    for row in rows:
                        w.writerow([row[col] for col in CSV_COLUMNS])
                os.replace(tmp_path, out_file)

            # Update lightweight summary file
            stats = conn.execute(
                """
                SELECT
                    COUNT(*) AS total,
                    SUM(CASE WHEN platform='amazon' THEN 1 ELSE 0 END) AS amazon,
                    SUM(CASE WHEN platform='flipkart' THEN 1 ELSE 0 END) AS flipkart,
                    SUM(CASE WHEN mobile NOT IN ('','-') THEN 1 ELSE 0 END) AS with_mobile,
                    MIN(NULLIF(ship_date, '')) AS min_date,
                    MAX(NULLIF(ship_date, '')) AS max_date
                FROM customers
                """
            ).fetchone()
            summary = {
                "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "total": int(stats["total"] or 0),
                "amazon": int(stats["amazon"] or 0),
                "flipkart": int(stats["flipkart"] or 0),
                "with_mobile": int(stats["with_mobile"] or 0),
                "min_date": stats["min_date"] or "",
                "max_date": stats["max_date"] or "",
            }
            tmp_sum = SUMMARY_PATH.with_suffix(".json.tmp")
            with open(tmp_sum, "w", encoding="utf-8") as sf:
                json.dump(summary, sf, indent=2)
            os.replace(tmp_sum, SUMMARY_PATH)


# ── Flipkart Historical CSV / XLSX Importer ───────────────────────────────
def _read_xlsx_rows(raw_bytes: bytes) -> list[dict[str, str]]:
    """Zero-dependency XLSX worksheet reader using stdlib zipfile + ElementTree."""
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root:
                shared_strings.append("".join(t.text or "" for t in si.iter() if t.tag.endswith("}t")))

        sheet_name = "xl/worksheets/sheet1.xml"
        if sheet_name not in zf.namelist():
            sheets = sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not sheets:
                return []
            sheet_name = sheets[0]

        ws_root = ET.fromstring(zf.read(sheet_name))
        table_rows: list[list[str]] = []
        for row_el in ws_root.iter():
            if not row_el.tag.endswith("}row"):
                continue
            row_map: dict[int, str] = {}
            max_idx = -1
            for cell in row_el:
                if not cell.tag.endswith("}c"):
                    continue
                ref = cell.attrib.get("r", "")
                col_letters = "".join(ch for ch in ref if ch.isalpha()).upper()
                col_idx = 0
                for ch in col_letters:
                    col_idx = col_idx * 26 + (ord(ch) - ord("A") + 1)
                col_idx = max(0, col_idx - 1) if col_letters else (max_idx + 1)
                max_idx = max(max_idx, col_idx)

                cell_type = cell.attrib.get("t", "")
                val = ""
                if cell_type == "inlineStr":
                    val = "".join(t.text or "" for t in cell.iter() if t.tag.endswith("}t"))
                else:
                    v_el = next((c for c in cell if c.tag.endswith("}v")), None)
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                        if cell_type == "s":
                            try:
                                val = shared_strings[int(val)]
                            except (ValueError, IndexError):
                                pass
                row_map[col_idx] = val
            if row_map:
                table_rows.append([row_map.get(i, "") for i in range(max_idx + 1)])

    if len(table_rows) < 2:
        return []
    headers = [h.strip() for h in table_rows[0]]
    out: list[dict[str, str]] = []
    for vals in table_rows[1:]:
        if not any(v.strip() for v in vals):
            continue
        row_dict = {headers[i]: (vals[i] if i < len(vals) else "") for i in range(len(headers)) if headers[i]}
        out.append(row_dict)
    return out


def _pick_col(row: dict[str, str], normalized_headers: dict[str, str], *candidates: str) -> str:
    for cand in candidates:
        key = normalized_headers.get(cand.lower())
        if key is not None:
            val = (row.get(key) or "").strip()
            if val:
                return val
    return ""


def import_flipkart_tabular(file_bytes: bytes, filename: str) -> dict[str, Any]:
    """Import historical Flipkart customer orders from CSV or XLSX.

    Extracts ``Order Id``, ``Buyer name`` (fallback ``Ship to name``),
    ``City``, ``State``, ``PIN Code``, and ship/dispatch date with ``mobile = '-'``.
    """
    t0 = time.perf_counter()
    ext = Path(filename or "flipkart.csv").suffix.lower()
    if ext == ".xlsx":
        raw_rows = _read_xlsx_rows(file_bytes)
    else:
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                text = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = file_bytes.decode("utf-8", errors="replace")
        reader = csv.DictReader(io.StringIO(text))
        raw_rows = [dict(r) for r in reader]

    if not raw_rows:
        return {"rows_read": 0, "imported": 0, "skipped": 0, "elapsed_sec": 0.0, "touched_dates": []}

    norm_headers = {re.sub(r"\s+", " ", str(k).strip()).lower(): k for k in raw_rows[0].keys() if k}

    records: list[dict[str, Any]] = []
    skipped = 0
    for row in raw_rows:
        oid_raw = _pick_col(row, norm_headers, "order id", "order_id", "orderid")
        order_id = normalize_order_id("flipkart", oid_raw)
        if not order_id or not order_id.startswith("OD"):
            skipped += 1
            continue

        buyer_name = _pick_col(row, norm_headers, "buyer name", "buyer_name", "ship to name", "customer name")
        city = _pick_col(row, norm_headers, "city", "destination city")
        state = _pick_col(row, norm_headers, "state", "destination state")
        pincode = _pick_col(row, norm_headers, "pin code", "pincode", "pin", "postal code")
        addr1 = _pick_col(row, norm_headers, "address line 1", "address 1", "address1", "address")
        addr2 = _pick_col(row, norm_headers, "address line 2", "address 2", "address2")
        addr3 = _pick_col(row, norm_headers, "address line 3", "landmark")
        full_address = clean_full_address(", ".join(p for p in (addr1, addr2, addr3, city, pincode, state) if p))

        # Ship date priority: explicit Ship Date > Dispatch After > Dispatch by > Invoice Date (mm/dd/yy) > Ordered On
        ship_date = ""
        for col_names, mdy in (
            (("ship date", "ship_date", "shipped date"), False),
            (("dispatch after date", "dispatch after"), False),
            (("dispatch by date", "dispatch by"), False),
            (("invoice date (mm/dd/yy)", "invoice date"), True),
            (("ordered on", "order date"), False),
        ):
            raw_d = _pick_col(row, norm_headers, *col_names)
            if raw_d:
                ship_date = normalize_ship_date(raw_d, prefer_mdy=mdy)
                if ship_date:
                    break

        # Also extract purchase_date / ship_by_date / deliver_by_date when columns exist
        purchase_date = normalize_ship_date(_pick_col(row, norm_headers, "ordered on", "order date", "purchase date"), prefer_mdy=False)
        ship_by_date = normalize_ship_date(_pick_col(row, norm_headers, "dispatch by date", "dispatch by", "ship by date", "ship by"), prefer_mdy=False)
        deliver_by_date = normalize_ship_date(_pick_col(row, norm_headers, "deliver by date", "deliver by", "delivery date", "delivered on"), prefer_mdy=False)

        records.append({
            "platform": "flipkart",
            "order_id": order_id,
            "oid4": compute_oid4("flipkart", order_id),
            "buyer_name": buyer_name,
            "mobile": "-",
            "ship_date": ship_date,
            "purchase_date": purchase_date,
            "ship_by_date": ship_by_date,
            "deliver_by_date": deliver_by_date,
            "city": city,
            "state": state,
            "pincode": pincode,
            "full_address": full_address,
            "source": "flipkart_csv_import",
        })

    res = upsert_orders(records, source="flipkart_csv_import", sync_daily=True)
    return {
        "rows_read": len(raw_rows),
        "imported": res["processed"],
        "inserted": res["inserted"],
        "updated": res["updated"],
        "skipped_duplicates": res["skipped_duplicates"],
        "skipped_invalid": skipped,
        "skipped": res["skipped_duplicates"] + skipped,
        "elapsed_sec": round(time.perf_counter() - t0, 2),
        "touched_dates": res["touched_dates"],
    }


# ── Multi-Core Amazon Historical PDF Importer ─────────────────────────────
def _run_amazon_pdf_import_job(task_id: str, pdf_path: str, cleanup_file: bool) -> None:
    """Spawn multi-core subprocess workers to parse up to 10,000+ pages cleanly."""
    import fitz

    job = _IMPORT_JOBS[task_id]
    t0 = time.perf_counter()
    procs: list[subprocess.Popen] = []

    def _update(**kw: Any) -> None:
        with _JOBS_LOCK:
            job.update(kw)
            job["elapsed_sec"] = round(time.perf_counter() - t0, 1)

    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)
        doc.close()

        if total_pages == 0:
            _update(status="error", error="PDF has 0 pages.", message="PDF has 0 pages.")
            return

        cpu_n = os.cpu_count() or 4
        # Optimal workers: up to 8 processes (matching P/E cores without memory thrash)
        n_workers = min(max(1, cpu_n), max(1, total_pages), 8)
        _update(
            status="running",
            total_pages=total_pages,
            workers=n_workers,
            message=f"Starting {n_workers} parallel CPU cores across {total_pages:,} pages...",
        )

        # Partition pages into interleaved strided slices so OCR/text cost stays balanced across cores
        worker_pages: list[list[int]] = [[] for _ in range(n_workers)]
        for pno in range(total_pages):
            worker_pages[pno % n_workers].append(pno)

        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        for pages in worker_pages:
            if not pages:
                continue
            proc = subprocess.Popen(
                [sys.executable, str(WORKER_SCRIPT)],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=creation_flags,
            )
            payload = json.dumps({"pdf_path": str(pdf_path), "pages": pages}) + "\n"
            proc.stdin.write(payload)
            proc.stdin.close()
            procs.append(proc)

        with _JOBS_LOCK:
            job["_procs"] = procs

        batch: list[dict[str, Any]] = []
        all_touched: set[str] = set()
        pages_done = 0
        extracted_total = 0

        def _drain_worker(proc: subprocess.Popen) -> None:
            nonlocal pages_done, extracted_total
            assert proc.stdout is not None
            local_buf: list[dict[str, Any]] = []
            for raw_line in proc.stdout:
                if job.get("cancelled"):
                    break
                line = raw_line.strip()
                if not line:
                    continue
                try:
                    msg = json.loads(line)
                except json.JSONDecodeError:
                    continue
                if msg.get("type") == "page":
                    texts = msg.get("texts") or []
                    parsed_rows: list[dict[str, Any]] = []
                    for qt in texts:
                        rec = parse_amazon_label_text(qt)
                        if rec:
                            rec["source"] = "amazon_bulk_pdf"
                            parsed_rows.append(rec)

                    with _JOBS_LOCK:
                        pages_done += 1
                        extracted_total += len(parsed_rows)
                        local_buf.extend(parsed_rows)
                        elapsed = max(0.1, time.perf_counter() - t0)
                        rate = pages_done / elapsed
                        eta = int((total_pages - pages_done) / rate) if rate > 0 else 0
                        job["pages_done"] = pages_done
                        job["extracted"] = extracted_total
                        job["eta_sec"] = eta
                        job["elapsed_sec"] = round(elapsed, 1)
                        job["message"] = (
                            f"Scanning pages {pages_done:,}/{total_pages:,} "
                            f"({extracted_total:,} orders found • {rate:.1f} pages/s)"
                        )
                    if len(local_buf) >= 200:
                        res = upsert_orders(local_buf, source="amazon_bulk_pdf", sync_daily=False)
                        all_touched.update(res["touched_dates"])
                        with _JOBS_LOCK:
                            job["imported"] = job.get("imported", 0) + res["processed"]
                            job["inserted"] = job.get("inserted", 0) + res["inserted"]
                            job["updated"] = job.get("updated", 0) + res["updated"]
                            job["skipped_duplicates"] = job.get("skipped_duplicates", 0) + res["skipped_duplicates"]
                        local_buf.clear()

            if local_buf:
                res = upsert_orders(local_buf, source="amazon_bulk_pdf", sync_daily=False)
                all_touched.update(res["touched_dates"])
                with _JOBS_LOCK:
                    job["imported"] = job.get("imported", 0) + res["processed"]
                    job["inserted"] = job.get("inserted", 0) + res["inserted"]
                    job["updated"] = job.get("updated", 0) + res["updated"]
                    job["skipped_duplicates"] = job.get("skipped_duplicates", 0) + res["skipped_duplicates"]

        threads = [threading.Thread(target=_drain_worker, args=(p,), daemon=True) for p in procs]
        for th in threads:
            th.start()
        for th in threads:
            th.join()

        for p in procs:
            p.wait()

        if job.get("cancelled"):
            _update(status="cancelled", message=f"Cancelled at {pages_done:,}/{total_pages:,} pages.")
            return

        _update(message="Syncing daily CUSTOMER TRACK CSV files...")
        if all_touched:
            sync_daily_csvs(all_touched)

        _update(
            status="done",
            pages_done=total_pages,
            extracted=extracted_total,
            eta_sec=0,
            message=(
                f"Done! Scanned {total_pages:,} pages ({n_workers} cores) in "
                f"{time.perf_counter() - t0:.1f}s — {job.get('inserted', 0):,} new, "
                f"{job.get('updated', 0):,} enriched, {job.get('skipped_duplicates', 0):,} duplicate orders skipped."
            ),
        )
    except Exception as exc:
        _update(status="error", error=str(exc), message=f"Import failed: {exc}")
    finally:
        for p in procs:
            if p.poll() is None:
                try:
                    p.terminate()
                except Exception:
                    pass
        if cleanup_file:
            try:
                Path(pdf_path).unlink(missing_ok=True)
            except Exception:
                pass


def start_amazon_pdf_import_job(pdf_path: str, cleanup_file: bool = False) -> str:
    """Start an asynchronous multi-core Amazon shipping label PDF import job."""
    task_id = uuid.uuid4().hex[:12]
    with _JOBS_LOCK:
        _IMPORT_JOBS[task_id] = {
            "task_id": task_id,
            "status": "starting",
            "pages_done": 0,
            "total_pages": 0,
            "extracted": 0,
            "imported": 0,
            "inserted": 0,
            "updated": 0,
            "skipped_duplicates": 0,
            "workers": 0,
            "elapsed_sec": 0.0,
            "eta_sec": 0,
            "cancelled": False,
            "message": "Initializing PDF import...",
        }
    t = threading.Thread(
        target=_run_amazon_pdf_import_job,
        args=(task_id, pdf_path, cleanup_file),
        daemon=True,
    )
    t.start()
    return task_id


_DATE_FILTER_COLS = {
    "ship_date": "ship_date",
    "purchase_date": "purchase_date",
    "ship_by_date": "ship_by_date",
    "deliver_by_date": "deliver_by_date",
}


def _resolve_date_col(args: dict[str, Any]) -> str:
    raw = (args.get("date_field") or "ship_date").strip().lower()
    return _DATE_FILTER_COLS.get(raw, "ship_date")


# ── Query Builder & Map Analytics ─────────────────────────────────────────
def _build_where_clause(args: dict[str, Any], include_geo: bool = True) -> tuple[str, list[Any]]:
    clauses: list[str] = ["1=1"]
    params: list[Any] = []

    platform = (args.get("platform") or "all").strip().lower()
    if platform in ("amazon", "flipkart"):
        clauses.append("platform = ?")
        params.append(platform)

    date_col = _resolve_date_col(args)
    date_mode = (args.get("date_mode") or "all").strip().lower()
    if date_mode == "year":
        yr = (args.get("year") or "").strip()
        if re.fullmatch(r"\d{4}", yr):
            clauses.append(f"{date_col} LIKE ?")
            params.append(f"{yr}-%")
    elif date_mode == "month":
        ym = (args.get("month") or "").strip()
        if re.fullmatch(r"\d{4}-\d{2}", ym):
            clauses.append(f"{date_col} LIKE ?")
            params.append(f"{ym}-%")
    elif date_mode == "day":
        dy = (args.get("day") or "").strip()
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", dy):
            clauses.append(f"{date_col} = ?")
            params.append(dy)
    elif date_mode == "range":
        sd = (args.get("start_date") or "").strip()
        ed = (args.get("end_date") or "").strip()
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", sd):
            clauses.append(f"{date_col} >= ?")
            params.append(sd)
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", ed):
            clauses.append(f"{date_col} <= ?")
            params.append(ed)

    mobile_filter = (args.get("mobile_only") or "all").strip().lower()
    if mobile_filter == "with":
        clauses.append("mobile NOT IN ('', '-')")
    elif mobile_filter == "without":
        clauses.append("mobile IN ('', '-')")

    if include_geo:
        st_filter = normalize_indian_state(args.get("state") or "")
        if st_filter:
            clauses.append("state = ?")
            params.append(st_filter)
        city_filter = (args.get("city") or "").strip()
        if city_filter:
            clauses.append("LOWER(city) = ?")
            params.append(city_filter.lower())

    q = (args.get("q") or "").strip()
    if q:
        like = f"%{q}%"
        clauses.append(
            "(order_id LIKE ? OR oid4 LIKE ? OR buyer_name LIKE ? OR mobile LIKE ? "
            "OR ship_date LIKE ? OR purchase_date LIKE ? OR ship_by_date LIKE ? OR deliver_by_date LIKE ? "
            "OR city LIKE ? OR state LIKE ? OR pincode LIKE ? OR full_address LIKE ?)"
        )
        params.extend([like] * 12)

    return " AND ".join(clauses), params


# ── Regular Customer Multi-Signal Clustering ──────────────────────────────
_ADDR_STOPWORDS = frozenset({
    "near", "opp", "opposite", "behind", "front", "next", "beside", "road", "rd",
    "street", "st", "lane", "main", "cross", "phase", "floor", "flr", "building",
    "bldg", "flat", "house", "plot", "no", "india", "post", "dist", "district",
})


def _parse_match_config(args: dict[str, Any]) -> tuple[tuple[str, ...], str]:
    """Parse match_fields & match_logic from request args."""
    valid = ("name", "mobile", "address", "pincode")
    raw_fields = (args.get("match_fields") or "name,mobile,address,pincode").strip().lower()
    picked = tuple(f for f in valid if f in [x.strip() for x in raw_fields.split(",") if x.strip()])
    if not picked:
        picked = valid
    logic = (args.get("match_logic") or "smart").strip().lower()
    if logic not in ("smart", "all"):
        logic = "smart"
    return picked, logic


def _normalize_name_key(name: str) -> str:
    s = re.sub(r"^(?:mr|mrs|ms|miss|dr|smt|shri)\.?\s+", "", (name or "").strip().lower())
    s = re.sub(r"[^a-z0-9]", "", s)
    return s if len(s) >= 3 else ""


def _normalize_street_parts(full_address: str, city: str = "", state: str = "", pincode: str = "") -> tuple[str, frozenset[str]]:
    """Extract normalized alphanumeric street core + distinctive tokens (excluding city/state/pin tail)."""
    s = (full_address or "").lower()
    if pincode:
        s = s.replace(pincode, " ")
    if state:
        s = s.replace(state.lower(), " ")
    if city:
        s = re.sub(r"\b" + re.escape(city.lower()) + r"\b", " ", s)
    tokens = [
        tok for tok in re.findall(r"[a-z0-9]+", s)
        if tok not in _ADDR_STOPWORDS and (len(tok) >= 2 or tok.isdigit())
    ]
    joined = "".join(tokens)
    tok_set = frozenset(t for t in tokens if len(t) >= 3 or (len(t) >= 2 and any(c.isdigit() for c in t)))
    return (joined if len(joined) >= 10 else ""), tok_set


def _address_tokens_match(a_key: str, a_toks: frozenset[str], b_key: str, b_toks: frozenset[str]) -> bool:
    if not a_key or not b_key:
        return False
    if a_key == b_key:
        return True
    if not a_toks or not b_toks:
        return False
    inter = len(a_toks & b_toks)
    if inter < 2:
        return False
    dice = (2.0 * inter) / (len(a_toks) + len(b_toks))
    return dice >= 0.68


def _get_cluster_index(platform_scope: str, fields: tuple[str, ...], logic: str) -> dict[str, Any]:
    """Compute/cache Union-Find customer clusters over the selected platform scope."""
    init_db()
    scope_key = platform_scope if platform_scope in ("amazon", "flipkart") else "all"
    with _CLUSTER_CACHE_LOCK:
        cache_key = (str(DB_PATH), _DB_VERSION, scope_key, fields, logic)
        cached = _CLUSTER_CACHE.get(cache_key)
        if cached is not None:
            return cached

    with _DB_LOCK:
        with _connect() as conn:
            if scope_key in ("amazon", "flipkart"):
                rows = conn.execute(
                    "SELECT id, platform, order_id, oid4, buyer_name, mobile, ship_date, "
                    "city, state, pincode, full_address FROM customers WHERE platform = ? ORDER BY id ASC",
                    (scope_key,),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT id, platform, order_id, oid4, buyer_name, mobile, ship_date, "
                    "city, state, pincode, full_address FROM customers ORDER BY id ASC"
                ).fetchall()

    n = len(rows)
    if n == 0:
        empty = {"row_to_cluster": {}, "clusters": {}}
        with _CLUSTER_CACHE_LOCK:
            _CLUSTER_CACHE[cache_key] = empty
        return empty

    parent = list(range(n))

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            if ra < rb:
                parent[rb] = ra
            else:
                parent[ra] = rb

    feats: list[dict[str, Any]] = []
    for r in rows:
        nk = _normalize_name_key(r["buyer_name"] or "")
        mob = normalize_mobile(r["mobile"] or "-")
        if mob == "-":
            mob = ""
        pin = normalize_pincode(r["pincode"] or "")
        addr_raw = r["full_address"] or ""
        ak, atoks = _normalize_street_parts(addr_raw, r["city"] or "", r["state"] or "", pin)
        feats.append({"name": nk, "mobile": mob, "address": ak, "toks": atoks, "pincode": pin})

    def union_bucket(bucket: dict[Any, list[int]]) -> None:
        for idxs in bucket.values():
            if len(idxs) > 1:
                head = idxs[0]
                for other in idxs[1:]:
                    union(head, other)

    def union_fuzzy_addr_group(idxs: list[int]) -> None:
        if len(idxs) < 2:
            return
        exact_b: dict[str, list[int]] = defaultdict(list)
        inv: dict[str, list[int]] = defaultdict(list)
        for idx in idxs:
            exact_b[feats[idx]["address"]].append(idx)
            for tok in feats[idx]["toks"]:
                inv[tok].append(idx)
        union_bucket(exact_b)
        pair_shared: dict[tuple[int, int], int] = defaultdict(int)
        for postings in inv.values():
            if 2 <= len(postings) <= 12:
                for pi in range(len(postings)):
                    for pj in range(pi + 1, len(postings)):
                        a, b_i = postings[pi], postings[pj]
                        if a > b_i:
                            a, b_i = b_i, a
                        pair_shared[(a, b_i)] += 1
        for (a, b_i), cnt in pair_shared.items():
            if cnt >= 2 and find(a) != find(b_i):
                if _address_tokens_match(feats[a]["address"], feats[a]["toks"], feats[b_i]["address"], feats[b_i]["toks"]):
                    union(a, b_i)

    fset = set(fields)
    if logic == "all":
        if "address" not in fset:
            strict_bucket: dict[tuple[str, ...], list[int]] = defaultdict(list)
            for i, f in enumerate(feats):
                vals = tuple(f[col] for col in fields)
                if all(vals):
                    strict_bucket[vals].append(i)
            union_bucket(strict_bucket)
        else:
            other_cols = tuple(c for c in fields if c != "address")
            sub_buckets: dict[tuple[str, ...], list[int]] = defaultdict(list)
            for i, f in enumerate(feats):
                vals = tuple(f[col] for col in other_cols)
                if f["address"] and all(vals):
                    sub_buckets[vals].append(i)
            for sub_idxs in sub_buckets.values():
                union_fuzzy_addr_group(sub_idxs)
    else:
        # Smart multi-signal matching across any chosen subset of {name, mobile, address, pincode}
        if len(fset) == 1:
            only = next(iter(fset))
            b: dict[str, list[int]] = defaultdict(list)
            for i, f in enumerate(feats):
                if f[only]:
                    b[f[only]].append(i)
            union_bucket(b)
        else:
            if "mobile" in fset:
                mob_b: dict[str, list[int]] = defaultdict(list)
                for i, f in enumerate(feats):
                    if f["mobile"]:
                        mob_b[f["mobile"]].append(i)
                union_bucket(mob_b)

            if "name" in fset and "pincode" in fset:
                np_b: dict[tuple[str, str], list[int]] = defaultdict(list)
                for i, f in enumerate(feats):
                    if f["name"] and f["pincode"]:
                        np_b[(f["name"], f["pincode"])].append(i)
                union_bucket(np_b)

            if "address" in fset and "pincode" in fset:
                ap_b: dict[tuple[str, str], list[int]] = defaultdict(list)
                pin_groups: dict[str, list[int]] = defaultdict(list)
                for i, f in enumerate(feats):
                    if f["address"] and f["pincode"]:
                        ap_b[(f["address"], f["pincode"])].append(i)
                        pin_groups[f["pincode"]].append(i)
                union_bucket(ap_b)

                # Fuzzy street token overlap within each pincode using rare inverted tokens (O(N))
                for pin_val, idxs in pin_groups.items():
                    if len(idxs) < 2:
                        continue
                    inv: dict[str, list[int]] = defaultdict(list)
                    for idx in idxs:
                        for tok in feats[idx]["toks"]:
                            inv[tok].append(idx)
                    pair_shared: dict[tuple[int, int], int] = defaultdict(int)
                    for postings in inv.values():
                        if 2 <= len(postings) <= 12:
                            for pi in range(len(postings)):
                                for pj in range(pi + 1, len(postings)):
                                    a, b_i = postings[pi], postings[pj]
                                    if a > b_i:
                                        a, b_i = b_i, a
                                    pair_shared[(a, b_i)] += 1
                    for (a, b_i), cnt in pair_shared.items():
                        if cnt >= 2 and find(a) != find(b_i):
                            if _address_tokens_match(feats[a]["address"], feats[a]["toks"], feats[b_i]["address"], feats[b_i]["toks"]):
                                union(a, b_i)

            if "name" in fset and "address" in fset:
                na_b: dict[tuple[str, str], list[int]] = defaultdict(list)
                name_groups: dict[str, list[int]] = defaultdict(list)
                for i, f in enumerate(feats):
                    if f["name"] and f["address"]:
                        na_b[(f["name"], f["address"])].append(i)
                        name_groups[f["name"]].append(i)
                union_bucket(na_b)
                for nm_idxs in name_groups.values():
                    if 2 <= len(nm_idxs) <= 25:
                        for pi in range(len(nm_idxs)):
                            for pj in range(pi + 1, len(nm_idxs)):
                                a, b_i = nm_idxs[pi], nm_idxs[pj]
                                if find(a) != find(b_i):
                                    if _address_tokens_match(feats[a]["address"], feats[a]["toks"], feats[b_i]["address"], feats[b_i]["toks"]):
                                        union(a, b_i)

            # Fallback if user chose ONLY {"name", "mobile"} (still try exact name within same city)
            if fset == {"name", "mobile"}:
                nc_b: dict[tuple[str, str], list[int]] = defaultdict(list)
                for i, f in enumerate(feats):
                    ct_l = (rows[i]["city"] or "").strip().lower()
                    if f["name"] and ct_l:
                        nc_b[(f["name"], ct_l)].append(i)
                union_bucket(nc_b)

    groups: dict[int, list[int]] = defaultdict(list)
    for i in range(n):
        groups[find(i)].append(i)

    row_to_cluster: dict[int, str] = {}
    clusters: dict[str, dict[str, Any]] = {}

    for idxs in groups.values():
        first_row = rows[idxs[0]]
        cid = "rc_" + hashlib.blake2b(
            f"{first_row['platform']}:{first_row['order_id']}".encode("utf-8"),
            digest_size=6,
        ).hexdigest()

        for i in idxs:
            row_to_cluster[int(rows[i]["id"])] = cid

        if len(idxs) == 1:
            r = first_row
            mob = normalize_mobile(r["mobile"] or "-")
            clusters[cid] = {
                "cluster_id": cid,
                "count": 1,
                "matched_by": [],
                "platforms": [r["platform"]],
                "display_name": r["buyer_name"] or "",
                "all_names": [r["buyer_name"]] if r["buyer_name"] else [],
                "mobiles": [mob] if mob != "-" else [],
                "pincode": r["pincode"] or "",
                "city": r["city"] or "",
                "state": r["state"] or "",
                "full_address": r["full_address"] or "",
                "amazon_count": 1 if r["platform"] == "amazon" else 0,
                "flipkart_count": 1 if r["platform"] == "flipkart" else 0,
                "first_ship_date": r["ship_date"] or "",
                "latest_ship_date": r["ship_date"] or "",
                "member_ids": [int(r["id"])],
            }
            continue

        # Multi-order Regular Customer cluster: detect which signals actually matched!
        matched_signals: list[str] = []
        seen_names: dict[str, int] = defaultdict(int)
        seen_mobs: dict[str, int] = defaultdict(int)
        seen_pins: dict[str, int] = defaultdict(int)
        seen_addrs: list[tuple[str, frozenset[str]]] = []
        display_names: list[str] = []
        display_mobs: list[str] = []
        best_addr = ""
        best_city = ""
        best_state = ""
        best_pin = ""
        amz_cnt = 0
        fk_cnt = 0
        dates: list[str] = []

        for i in idxs:
            r = rows[i]
            f = feats[i]
            if r["platform"] == "amazon":
                amz_cnt += 1
            elif r["platform"] == "flipkart":
                fk_cnt += 1
            if r["ship_date"]:
                dates.append(r["ship_date"])
            if f["name"]:
                seen_names[f["name"]] += 1
            if f["mobile"]:
                seen_mobs[f["mobile"]] += 1
                if f["mobile"] not in display_mobs:
                    display_mobs.append(f["mobile"])
            if f["pincode"]:
                seen_pins[f["pincode"]] += 1
                if not best_pin:
                    best_pin = f["pincode"]
            if f["address"]:
                seen_addrs.append((f["address"], f["toks"]))
            if r["buyer_name"] and r["buyer_name"] not in display_names:
                display_names.append(r["buyer_name"])
            if len(r["full_address"] or "") > len(best_addr):
                best_addr = r["full_address"]
            if r["city"] and not best_city:
                best_city = r["city"]
            if r["state"] and not best_state:
                best_state = r["state"]

        if "mobile" in fset and any(v >= 2 for v in seen_mobs.values()):
            matched_signals.append("Mobile")
        if "name" in fset and any(v >= 2 for v in seen_names.values()):
            matched_signals.append("Full Name")
        if "address" in fset and len(seen_addrs) >= 2:
            addr_hit = False
            for ai in range(len(seen_addrs)):
                for aj in range(ai + 1, len(seen_addrs)):
                    if _address_tokens_match(seen_addrs[ai][0], seen_addrs[ai][1], seen_addrs[aj][0], seen_addrs[aj][1]):
                        addr_hit = True
                        break
                if addr_hit:
                    break
            if addr_hit:
                matched_signals.append("Full Address")
        if "pincode" in fset and any(v >= 2 for v in seen_pins.values()):
            matched_signals.append("Pincode")

        platforms_used = []
        if amz_cnt:
            platforms_used.append("amazon")
        if fk_cnt:
            platforms_used.append("flipkart")

        clusters[cid] = {
            "cluster_id": cid,
            "count": len(idxs),
            "matched_by": matched_signals,
            "platforms": platforms_used,
            "display_name": display_names[0] if display_names else "",
            "all_names": display_names,
            "mobiles": display_mobs,
            "pincode": best_pin,
            "city": best_city,
            "state": best_state,
            "full_address": best_addr,
            "amazon_count": amz_cnt,
            "flipkart_count": fk_cnt,
            "first_ship_date": min(dates) if dates else "",
            "latest_ship_date": max(dates) if dates else "",
            "member_ids": [int(rows[i]["id"]) for i in idxs],
        }

    result = {"row_to_cluster": row_to_cluster, "clusters": clusters}
    with _CLUSTER_CACHE_LOCK:
        if len(_CLUSTER_CACHE) >= 16:
            _CLUSTER_CACHE.clear()
        _CLUSTER_CACHE[cache_key] = result
    return result


def query_customers(args: dict[str, Any]) -> dict[str, Any]:
    """Run filtered KPI + paginated customer rows query with Regular Customer annotations."""
    init_db()
    where_sql, params = _build_where_clause(args, include_geo=True)
    fields, logic = _parse_match_config(args)
    platform_scope = (args.get("platform") or "all").strip().lower()
    cluster_idx = _get_cluster_index(platform_scope, fields, logic)
    row_to_cid = cluster_idx["row_to_cluster"]
    clusters = cluster_idx["clusters"]

    regular_only = str(args.get("regular_only") or "").strip().lower() in ("1", "true", "yes")
    filter_cid = (args.get("cluster_id") or "").strip()

    date_col = _resolve_date_col(args)
    sort_cols = {
        "ship_date": "ship_date",
        "purchase_date": "purchase_date",
        "ship_by_date": "ship_by_date",
        "deliver_by_date": "deliver_by_date",
        "buyer_name": "LOWER(buyer_name)",
        "order_id": "order_id",
        "city": "LOWER(city)",
        "state": "LOWER(state)",
        "platform": "platform",
        "updated_at": "updated_at",
    }
    sort_by = sort_cols.get((args.get("sort_by") or "ship_date").strip(), "ship_date")
    sort_dir = "ASC" if (args.get("sort_dir") or "desc").strip().lower() == "asc" else "DESC"

    try:
        page = max(1, int(args.get("page") or 1))
    except ValueError:
        page = 1
    try:
        per_page = min(200, max(10, int(args.get("per_page") or 50)))
    except ValueError:
        per_page = 50
    offset = (page - 1) * per_page

    with _DB_LOCK:
        with _connect() as conn:
            order_clause = f"{sort_by} {sort_dir}, id DESC"
            matched_meta = conn.execute(
                f"""
                SELECT id, platform, mobile, state, LOWER(city) AS lcity, pincode, {date_col} AS active_dt
                FROM customers
                WHERE {where_sql}
                ORDER BY {order_clause}
                """,
                params,
            ).fetchall()

            kept_ids: list[int] = []
            amz_cnt = 0
            fk_cnt = 0
            mob_cnt = 0
            states_set: set[str] = set()
            cities_set: set[str] = set()
            pins_set: set[str] = set()
            min_date = ""
            max_date = ""
            reg_cids: set[str] = set()
            reg_orders = 0

            for mr in matched_meta:
                rid = int(mr["id"])
                cid = row_to_cid.get(rid, "")
                cl = clusters.get(cid)
                is_reg = bool(cl and cl["count"] >= 2)
                if filter_cid and cid != filter_cid:
                    continue
                if regular_only and not is_reg:
                    continue
                kept_ids.append(rid)
                if mr["platform"] == "amazon":
                    amz_cnt += 1
                elif mr["platform"] == "flipkart":
                    fk_cnt += 1
                if mr["mobile"] not in ("", "-"):
                    mob_cnt += 1
                if mr["state"]:
                    states_set.add(mr["state"])
                if mr["lcity"]:
                    cities_set.add(mr["lcity"])
                if mr["pincode"]:
                    pins_set.add(mr["pincode"])
                sd = mr["active_dt"] or ""
                if sd:
                    if not min_date or sd < min_date:
                        min_date = sd
                    if not max_date or sd > max_date:
                        max_date = sd
                if is_reg and cid:
                    reg_cids.add(cid)
                    reg_orders += 1

            total = len(kept_ids)
            pages = max(1, (total + per_page - 1) // per_page)
            if page > pages:
                page = pages
                offset = (page - 1) * per_page

            page_ids = kept_ids[offset:offset + per_page]
            rows_out: list[dict[str, Any]] = []
            if page_ids:
                placeholders = ",".join("?" for _ in page_ids)
                raw_page_rows = conn.execute(
                    f"""
                    SELECT id, platform, order_id, oid4, buyer_name, mobile, ship_date,
                           purchase_date, ship_by_date, deliver_by_date,
                           city, state, pincode, full_address, source, updated_at
                    FROM customers
                    WHERE id IN ({placeholders})
                    """,
                    page_ids,
                ).fetchall()
                by_id = {int(r["id"]): dict(r) for r in raw_page_rows}
                for rid in page_ids:
                    item = by_id.get(rid)
                    if not item:
                        continue
                    cid = row_to_cid.get(rid, "")
                    cl = clusters.get(cid)
                    item["cluster_id"] = cid
                    item["customer_order_count"] = cl["count"] if cl else 1
                    item["is_regular"] = bool(cl and cl["count"] >= 2)
                    item["matched_by"] = cl["matched_by"] if cl else []
                    item["matched_by_platforms"] = cl["platforms"] if cl else [item["platform"]]
                    item.pop("id", None)
                    rows_out.append(item)

            years_rows = conn.execute(
                f"SELECT DISTINCT SUBSTR({date_col}, 1, 4) AS yr FROM customers "
                f"WHERE LENGTH({date_col}) >= 4 ORDER BY yr DESC"
            ).fetchall()

    top_regular = None
    if reg_cids:
        best_cl = max((clusters[c] for c in reg_cids), key=lambda c: (c["count"], c["latest_ship_date"]))
        top_regular = {
            "cluster_id": best_cl["cluster_id"],
            "name": best_cl["display_name"],
            "count": best_cl["count"],
            "mobile": best_cl["mobiles"][0] if best_cl["mobiles"] else "-",
            "city": best_cl["city"],
        }

    return {
        "kpis": {
            "total": total,
            "amazon": amz_cnt,
            "flipkart": fk_cnt,
            "with_mobile": mob_cnt,
            "states_count": len(states_set),
            "cities_count": len(cities_set),
            "pincodes_count": len(pins_set),
            "regular_customers": len(reg_cids),
            "regular_orders": reg_orders,
            "top_regular": top_regular,
            "min_date": min_date,
            "max_date": max_date,
        },
        "rows": rows_out,
        "total": total,
        "page": page,
        "per_page": per_page,
        "pages": pages,
        "available_years": [r["yr"] for r in years_rows if r["yr"]],
        "match_fields": list(fields),
        "match_logic": logic,
    }


def query_regular_customers(args: dict[str, Any]) -> dict[str, Any]:
    """Return grouped repeat/regular customer clusters (count >= 2) with order timelines."""
    init_db()
    where_sql, params = _build_where_clause(args, include_geo=True)
    fields, logic = _parse_match_config(args)
    platform_scope = (args.get("platform") or "all").strip().lower()
    cluster_idx = _get_cluster_index(platform_scope, fields, logic)
    row_to_cid = cluster_idx["row_to_cluster"]
    clusters = cluster_idx["clusters"]

    try:
        min_orders = max(2, int(args.get("min_orders") or 2))
    except ValueError:
        min_orders = 2
    try:
        page = max(1, int(args.get("page") or 1))
    except ValueError:
        page = 1
    try:
        per_page = min(100, max(10, int(args.get("per_page") or 30)))
    except ValueError:
        per_page = 30

    with _DB_LOCK:
        with _connect() as conn:
            matched_ids = conn.execute(
                f"SELECT id FROM customers WHERE {where_sql}",
                params,
            ).fetchall()

            active_cids: list[str] = []
            seen_cids: set[str] = set()
            for mr in matched_ids:
                cid = row_to_cid.get(int(mr["id"]), "")
                if not cid or cid in seen_cids:
                    continue
                cl = clusters.get(cid)
                if cl and cl["count"] >= min_orders:
                    seen_cids.add(cid)
                    active_cids.append(cid)

            sorted_clusters = sorted(
                (clusters[cid] for cid in active_cids),
                key=lambda c: (c["count"], c["latest_ship_date"], c["amazon_count"] + c["flipkart_count"]),
                reverse=True,
            )
            total = len(sorted_clusters)
            pages = max(1, (total + per_page - 1) // per_page)
            if page > pages:
                page = pages
            offset = (page - 1) * per_page
            page_clusters = sorted_clusters[offset:offset + per_page]

            member_ids = [mid for cl in page_clusters for mid in cl["member_ids"]]
            orders_by_id: dict[int, dict[str, Any]] = {}
            if member_ids:
                placeholders = ",".join("?" for _ in member_ids)
                order_rows = conn.execute(
                    f"""
                    SELECT id, platform, order_id, buyer_name, mobile, ship_date,
                           purchase_date, ship_by_date, deliver_by_date,
                           city, state, pincode, full_address
                    FROM customers
                    WHERE id IN ({placeholders})
                    ORDER BY ship_date DESC, id DESC
                    """,
                    member_ids,
                ).fetchall()
                orders_by_id = {int(r["id"]): dict(r) for r in order_rows}

    profiles: list[dict[str, Any]] = []
    for cl in page_clusters:
        cl_orders = [orders_by_id[mid] for mid in cl["member_ids"] if mid in orders_by_id]
        cl_orders.sort(key=lambda o: (o.get("ship_date") or "", o.get("id") or 0), reverse=True)
        for o in cl_orders:
            o.pop("id", None)
        profiles.append({
            "cluster_id": cl["cluster_id"],
            "display_name": cl["display_name"],
            "all_names": cl["all_names"],
            "mobiles": cl["mobiles"],
            "city": cl["city"],
            "state": cl["state"],
            "pincode": cl["pincode"],
            "full_address": cl["full_address"],
            "order_count": cl["count"],
            "amazon_count": cl["amazon_count"],
            "flipkart_count": cl["flipkart_count"],
            "platforms": cl["platforms"],
            "matched_by": cl["matched_by"],
            "first_ship_date": cl["first_ship_date"],
            "latest_ship_date": cl["latest_ship_date"],
            "orders": cl_orders,
        })

    return {
        "regulars": profiles,
        "total": total,
        "page": page,
        "per_page": per_page,
        "pages": pages,
        "match_fields": list(fields),
        "match_logic": logic,
    }


def query_map_data(args: dict[str, Any]) -> dict[str, Any]:
    """Compute India choropleth states, dense city bubbles, pincode clusters, and trend series."""
    init_db()
    # Apply platform/date/search filters; keep geo uncollapsed so the full map renders cleanly
    where_sql, params = _build_where_clause(args, include_geo=False)
    date_col = _resolve_date_col(args)
    st_selected = normalize_indian_state(args.get("state") or "")
    city_selected = (args.get("city") or "").strip().lower()

    with _DB_LOCK:
        with _connect() as conn:
            state_rows = conn.execute(
                f"""
                SELECT
                    state,
                    COUNT(*) AS cnt,
                    SUM(CASE WHEN platform='amazon' THEN 1 ELSE 0 END) AS amz,
                    SUM(CASE WHEN platform='flipkart' THEN 1 ELSE 0 END) AS fk,
                    SUM(CASE WHEN mobile NOT IN ('', '-') THEN 1 ELSE 0 END) AS mob,
                    COUNT(DISTINCT NULLIF(LOWER(city), '')) AS cities
                FROM customers
                WHERE {where_sql} AND state != ''
                GROUP BY state
                ORDER BY cnt DESC
                """,
                params,
            ).fetchall()

            city_rows = conn.execute(
                f"""
                SELECT
                    city,
                    state,
                    MAX(pincode) AS sample_pin,
                    COUNT(*) AS cnt,
                    SUM(CASE WHEN platform='amazon' THEN 1 ELSE 0 END) AS amz,
                    SUM(CASE WHEN platform='flipkart' THEN 1 ELSE 0 END) AS fk,
                    SUM(CASE WHEN mobile NOT IN ('', '-') THEN 1 ELSE 0 END) AS mob
                FROM customers
                WHERE {where_sql} AND (city != '' OR pincode != '')
                GROUP BY LOWER(city), state
                ORDER BY cnt DESC
                LIMIT 600
                """,
                params,
            ).fetchall()

            pin_rows = conn.execute(
                f"""
                SELECT
                    pincode,
                    MAX(city) AS city,
                    MAX(state) AS state,
                    COUNT(*) AS cnt,
                    SUM(CASE WHEN platform='amazon' THEN 1 ELSE 0 END) AS amz,
                    SUM(CASE WHEN platform='flipkart' THEN 1 ELSE 0 END) AS fk
                FROM customers
                WHERE {where_sql} AND pincode != ''
                GROUP BY pincode
                ORDER BY cnt DESC
                LIMIT 1200
                """,
                params,
            ).fetchall()

            trend_rows = conn.execute(
                f"""
                SELECT
                    {date_col} AS dt_key,
                    SUM(CASE WHEN platform='amazon' THEN 1 ELSE 0 END) AS amz,
                    SUM(CASE WHEN platform='flipkart' THEN 1 ELSE 0 END) AS fk,
                    COUNT(*) AS cnt
                FROM customers
                WHERE {where_sql} AND {date_col} != ''
                GROUP BY {date_col}
                ORDER BY {date_col} ASC
                LIMIT 366
                """,
                params,
            ).fetchall()

    # Build state map values including 0 for untouched states so ECharts hover always responds
    by_state_name = {r["state"]: dict(r) for r in state_rows if r["state"] in _STATE_NAME_SET}
    states_out: list[dict[str, Any]] = []
    max_state = 0
    for st_name in CANONICAL_STATES:
        row = by_state_name.get(st_name)
        val = int(row["cnt"]) if row else 0
        if val > max_state:
            max_state = val
        states_out.append({
            "name": st_name,
            "value": val,
            "amazon": int(row["amz"]) if row else 0,
            "flipkart": int(row["fk"]) if row else 0,
            "with_mobile": int(row["mob"]) if row else 0,
            "cities": int(row["cities"]) if row else 0,
        })

    # City scatter bubbles with resolved coordinates
    cities_out: list[dict[str, Any]] = []
    for r in city_rows:
        st_name = r["state"] or ""
        if st_selected and st_name != st_selected:
            continue
        ct_name = (r["city"] or "").strip() or (f"PIN {r['sample_pin']}" if r["sample_pin"] else st_name)
        if city_selected and ct_name.lower() != city_selected:
            continue
        coords = resolve_coordinates(r["city"] or "", st_name, r["sample_pin"] or "")
        if not coords:
            continue
        lon, lat, coord_src = coords
        cities_out.append({
            "name": ct_name,
            "state": st_name,
            "pincode": r["sample_pin"] or "",
            "value": [lon, lat, int(r["cnt"])],
            "count": int(r["cnt"]),
            "amazon": int(r["amz"]),
            "flipkart": int(r["fk"]),
            "with_mobile": int(r["mob"]),
            "coord_src": coord_src,
        })

    # Pincode dense signal points
    pins_out: list[dict[str, Any]] = []
    for r in pin_rows:
        st_name = r["state"] or ""
        if st_selected and st_name != st_selected:
            continue
        coords = resolve_coordinates(r["city"] or "", st_name, r["pincode"])
        if not coords:
            continue
        lon, lat, _ = coords
        pins_out.append({
            "name": f"{r['city'] or 'Area'} ({r['pincode']})",
            "pincode": r["pincode"],
            "city": r["city"] or "",
            "state": st_name,
            "value": [lon, lat, int(r["cnt"])],
            "count": int(r["cnt"]),
            "amazon": int(r["amz"]),
            "flipkart": int(r["fk"]),
        })

    top_states = [s for s in sorted(states_out, key=lambda x: x["value"], reverse=True) if s["value"] > 0][:12]
    top_cities = sorted(cities_out, key=lambda x: x["count"], reverse=True)[:15]

    return {
        "states": states_out,
        "max_state_count": max_state,
        "cities": cities_out[:450],
        "pincodes": pins_out[:1000],
        "top_states": top_states,
        "top_cities": top_cities,
        "daily_trend": [
            {"date": r["dt_key"], "amazon": int(r["amz"]), "flipkart": int(r["fk"]), "total": int(r["cnt"])}
            for r in trend_rows
        ],
        "delivery_insights": query_delivery_insights(args),
    }


def _stat_bundle(vals: list[int]) -> dict[str, Any]:
    if not vals:
        return {"count": 0, "avg": None, "median": None, "common": None, "max": None}
    s = sorted(vals)
    n = len(s)
    mid = s[n // 2] if n % 2 else round((s[n // 2 - 1] + s[n // 2]) / 2.0, 1)
    freq: dict[int, int] = {}
    for v in s:
        freq[v] = freq.get(v, 0) + 1
    common_v = max(freq.keys(), key=lambda k: (freq[k], -k))
    return {
        "count": n,
        "avg": round(sum(s) / n, 1),
        "median": mid,
        "common": common_v,
        "max": s[-1],
    }


def query_delivery_insights(args: dict[str, Any] | None = None) -> dict[str, Any]:
    """Compute purchase->ship dispatch lead time, courier transit time, and slowest states."""
    init_db()
    where_sql, params = _build_where_clause(args or {}, include_geo=True)
    with _DB_LOCK:
        with _connect() as conn:
            rows = conn.execute(
                f"""
                SELECT state, purchase_date, ship_by_date, deliver_by_date, ship_date
                FROM customers
                WHERE {where_sql}
                  AND (
                    deliver_by_date != ''
                    OR (purchase_date != '' AND (ship_date != '' OR ship_by_date != ''))
                  )
                """,
                params,
            ).fetchall()

    ord_cache: dict[str, int | None] = {}

    def _to_ord(ds: str) -> int | None:
        if not ds:
            return None
        if ds in ord_cache:
            return ord_cache[ds]
        try:
            val = dt.date.fromisoformat(ds).toordinal()
        except ValueError:
            val = None
        ord_cache[ds] = val
        return val

    all_disp: list[int] = []
    all_trans: list[int] = []
    all_tot: list[int] = []
    by_state: dict[str, dict[str, list[int]]] = {}

    for r in rows:
        p_ord = _to_ord(r["purchase_date"] or "")
        s_ord = _to_ord((r["ship_date"] or "") or (r["ship_by_date"] or ""))
        d_ord = _to_ord(r["deliver_by_date"] or "")
        st = (r["state"] or "").strip()

        disp = (s_ord - p_ord) if (s_ord is not None and p_ord is not None) else None
        if disp is not None and not (0 <= disp <= 45):
            disp = None
        trans = (d_ord - s_ord) if (d_ord is not None and s_ord is not None) else None
        if trans is not None and not (0 <= trans <= 45):
            trans = None
        tot = (d_ord - p_ord) if (d_ord is not None and p_ord is not None) else None
        if tot is not None and not (0 <= tot <= 60):
            tot = None

        if disp is None and trans is None and tot is None:
            continue
        if disp is not None:
            all_disp.append(disp)
        if trans is not None:
            all_trans.append(trans)
        if tot is not None:
            all_tot.append(tot)
        if st:
            bucket = by_state.setdefault(st, {"dispatch": [], "transit": [], "total": []})
            if disp is not None:
                bucket["dispatch"].append(disp)
            if trans is not None:
                bucket["transit"].append(trans)
            if tot is not None:
                bucket["total"].append(tot)

    state_stats: list[dict[str, Any]] = []
    for st, b in by_state.items():
        sb_d = _stat_bundle(b["dispatch"])
        sb_t = _stat_bundle(b["transit"])
        sb_a = _stat_bundle(b["total"])
        cnt = max(sb_t["count"], sb_a["count"], sb_d["count"])
        state_stats.append({
            "state": st,
            "orders": cnt,
            "avg_dispatch_days": sb_d["avg"],
            "avg_transit_days": sb_t["avg"],
            "common_transit_days": sb_t["common"],
            "max_transit_days": sb_t["max"],
            "avg_total_days": sb_a["avg"],
            "common_total_days": sb_a["common"],
            "max_total_days": sb_a["max"],
        })

    slowest_states = sorted(
        [s for s in state_stats if (s["avg_transit_days"] is not None or s["avg_total_days"] is not None)],
        key=lambda s: (
            s["avg_transit_days"] if s["avg_transit_days"] is not None else -1.0,
            s["avg_total_days"] if s["avg_total_days"] is not None else -1.0,
            s["orders"],
        ),
        reverse=True,
    )
    fastest_states = sorted(
        [s for s in state_stats if (s["avg_transit_days"] is not None or s["avg_total_days"] is not None)],
        key=lambda s: (
            s["avg_transit_days"] if s["avg_transit_days"] is not None else 999.0,
            s["avg_total_days"] if s["avg_total_days"] is not None else 999.0,
            -s["orders"],
        ),
    )

    ov_d = _stat_bundle(all_disp)
    ov_t = _stat_bundle(all_trans)
    ov_a = _stat_bundle(all_tot)
    return {
        "orders_analyzed": max(ov_t["count"], ov_a["count"], ov_d["count"]),
        "dispatch": ov_d,
        "transit": ov_t,
        "total_delivery": ov_a,
        "slowest_states": slowest_states[:15],
        "fastest_states": fastest_states[:10],
    }


# ── Flask Blueprint ───────────────────────────────────────────────────────
customer_tracking_bp = Blueprint("customer_tracking", __name__, url_prefix="/customer-track")


@customer_tracking_bp.route("/query", methods=["GET"])
def api_query():
    return jsonify(query_customers(request.args))


@customer_tracking_bp.route("/regular-customers", methods=["GET"])
def api_regular_customers():
    return jsonify(query_regular_customers(request.args))


@customer_tracking_bp.route("/map-data", methods=["GET"])
def api_map_data():
    return jsonify(query_map_data(request.args))


@customer_tracking_bp.route("/delivery-insights", methods=["GET"])
def api_delivery_insights():
    return jsonify(query_delivery_insights(request.args))


@customer_tracking_bp.route("/pick-file", methods=["GET"])
def api_pick_file():
    """Open native Windows file dialog for large PDF or CSV/XLSX selection without uploading over HTTP."""
    kind = (request.args.get("kind") or "pdf").strip().lower()
    if kind == "csv":
        title = "Select Flipkart Customer Details CSV / XLSX"
        filetypes = [("CSV / Excel Files", "*.csv;*.xlsx"), ("CSV Files", "*.csv"), ("All Files", "*.*")]
    else:
        title = "Select Amazon optimized_shipping_labels.pdf"
        filetypes = [("PDF Files", "*.pdf"), ("All Files", "*.*")]

    try:
        ps_filter = "|".join(f"{label}|{pat}" for label, pat in filetypes)
        ps_script = (
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$dlg = New-Object System.Windows.Forms.OpenFileDialog; "
            f"$dlg.Title = '{title}'; "
            f"$dlg.Filter = '{ps_filter}'; "
            "$dlg.Multiselect = $false; "
            "$null = $dlg.ShowDialog(); "
            "Write-Output $dlg.FileName"
        )
        res = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=120,
        )
        picked = (res.stdout or "").strip()
        return jsonify({"path": picked, "name": Path(picked).name if picked else ""})
    except Exception as exc:
        return jsonify({"path": "", "error": str(exc)}), 500


@customer_tracking_bp.route("/import-flipkart-csv", methods=["POST"])
def api_import_flipkart_csv():
    file = request.files.get("file")
    path_str = (request.form.get("file_path") or (request.json.get("file_path") if request.is_json else "") or "").strip()
    try:
        if file and file.filename:
            raw_bytes = file.read()
            result = import_flipkart_tabular(raw_bytes, file.filename)
            return jsonify({"ok": True, **result})
        if path_str:
            p = Path(path_str)
            if not p.is_file():
                return jsonify({"ok": False, "error": f"File not found: {path_str}"}), 400
            result = import_flipkart_tabular(p.read_bytes(), p.name)
            return jsonify({"ok": True, **result})
        return jsonify({"ok": False, "error": "No CSV/XLSX file or path provided."}), 400
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@customer_tracking_bp.route("/import-amazon-pdf", methods=["POST"])
def api_import_amazon_pdf():
    path_str = ""
    if request.is_json:
        path_str = (request.json.get("pdf_path") or "").strip()
    else:
        path_str = (request.form.get("pdf_path") or "").strip()

    if path_str:
        p = Path(path_str)
        if not p.is_file():
            return jsonify({"ok": False, "error": f"PDF file not found: {path_str}"}), 400
        task_id = start_amazon_pdf_import_job(str(p), cleanup_file=False)
        return jsonify({"ok": True, "task_id": task_id, "filename": p.name})

    file = request.files.get("file")
    if file and file.filename:
        CUSTOMER_TRACK_DIR.mkdir(parents=True, exist_ok=True)
        tmp = tempfile.NamedTemporaryFile(
            prefix="amz_bulk_", suffix=".pdf", dir=str(CUSTOMER_TRACK_DIR), delete=False
        )
        file.save(tmp.name)
        tmp.close()
        task_id = start_amazon_pdf_import_job(tmp.name, cleanup_file=True)
        return jsonify({"ok": True, "task_id": task_id, "filename": file.filename})

    return jsonify({"ok": False, "error": "Select or upload an Amazon shipping labels PDF."}), 400


@customer_tracking_bp.route("/import-progress/<task_id>", methods=["GET"])
def api_import_progress(task_id: str):
    def generate():
        last_payload = None
        while True:
            with _JOBS_LOCK:
                job = _IMPORT_JOBS.get(task_id)
                snapshot = {k: v for k, v in job.items() if not k.startswith("_")} if job else None
            if snapshot is None:
                yield f"data: {json.dumps({'status': 'error', 'error': 'Unknown task'})}\n\n"
                break
            payload = json.dumps(snapshot)
            if payload != last_payload:
                yield f"data: {payload}\n\n"
                last_payload = payload
            if snapshot.get("status") in ("done", "error", "cancelled"):
                break
            time.sleep(0.25)

    return Response(stream_with_context(generate()), mimetype="text/event-stream")


@customer_tracking_bp.route("/import-amazon-cancel/<task_id>", methods=["POST"])
def api_import_cancel(task_id: str):
    with _JOBS_LOCK:
        job = _IMPORT_JOBS.get(task_id)
        if not job:
            return jsonify({"ok": False}), 404
        job["cancelled"] = True
        for p in job.get("_procs") or []:
            if p.poll() is None:
                try:
                    p.terminate()
                except Exception:
                    pass
    return jsonify({"ok": True})


@customer_tracking_bp.route("/export-csv", methods=["GET"])
def api_export_csv():
    init_db()
    where_sql, params = _build_where_clause(request.args, include_geo=True)
    with _DB_LOCK:
        with _connect() as conn:
            rows = conn.execute(
                f"""
                SELECT platform, order_id, oid4, buyer_name, mobile, ship_date,
                       purchase_date, ship_by_date, deliver_by_date,
                       city, state, pincode, full_address, source, updated_at
                FROM customers
                WHERE {where_sql}
                ORDER BY ship_date DESC, platform, order_id
                """,
                params,
            ).fetchall()

    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(CSV_COLUMNS)
    for row in rows:
        w.writerow([row[col] for col in CSV_COLUMNS])

    fname = f"customer_track_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    return Response(
        buf.getvalue().encode("utf-8-sig"),
        mimetype="text/csv",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )
