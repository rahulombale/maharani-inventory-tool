"""
Maharani Inventory Tool — zoho_inventory_manager.py
======================================================
Streamlit app to create and update Items and Composite Packs
directly in Zoho Inventory (India) via REST API.

Run: streamlit run zoho_inventory_manager.py

ANTI-CIRCULAR-LOOP ARCHITECTURE
─────────────────────────────────
• st.session_state["items_list"] / ["composites_list"] written ONLY on form submit.
• st.data_editor with key="tbl_*" — edits live inside Streamlit's own key.
• Push buttons consume the data_editor return value directly at click time.
• "push_log" is append-only; cleared only by an explicit "Clear Log" button.
• NO DELETE endpoints are called anywhere in this file.

REQUIRED OAUTH SCOPE
─────────────────────
ZohoInventory.items.CREATE,ZohoInventory.items.READ,ZohoInventory.items.UPDATE,
ZohoInventory.compositeitems.CREATE,ZohoInventory.compositeitems.READ,
ZohoInventory.compositeitems.UPDATE,ZohoInventory.salesorders.READ,
ZohoInventory.salesorders.UPDATE,ZohoInventory.contacts.READ,
ZohoInventory.invoices.READ,ZohoInventory.packages.CREATE,
ZohoInventory.packages.READ,ZohoInventory.packages.UPDATE
"""

import os
import re
import time
import json
import random
import zipfile
from datetime import datetime, date, timedelta
from io import BytesIO

import base64
import uuid
import requests
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.graphics.barcode import code128 as bc_code128
from reportlab.pdfbase.pdfmetrics import stringWidth as bc_stringWidth

# ── PAGE CONFIG ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Maharani Inventory Tool",
    page_icon="🏺",
    layout="wide",
)

# ── CONSTANTS ─────────────────────────────────────────────────────────────────
# Looks for zoho_config.json next to this file, then falls back to parent dir
_HERE        = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE  = os.path.join(_HERE, "zoho_config.json")
if not os.path.exists(CONFIG_FILE):
    CONFIG_FILE = os.path.join(os.path.dirname(_HERE), "zoho_config.json")

ORG_ID         = "60056515070"
ZOHO_TOKEN_URL = "https://accounts.zoho.in/oauth/v2/token"
API_BASE       = "https://www.zohoapis.in/inventory/v1"
REQUIRED_SCOPE = (
    "ZohoInventory.items.CREATE,ZohoInventory.items.READ,ZohoInventory.items.UPDATE,"
    "ZohoInventory.compositeitems.CREATE,ZohoInventory.compositeitems.READ,"
    "ZohoInventory.compositeitems.UPDATE,"
    "ZohoInventory.salesorders.READ,ZohoInventory.salesorders.UPDATE,"
    "ZohoInventory.contacts.READ,ZohoInventory.invoices.READ,"
    "ZohoInventory.packages.CREATE,ZohoInventory.packages.READ,"
    "ZohoInventory.packages.UPDATE,"
    "ZohoInventory.shipmentorders.CREATE,ZohoInventory.shipmentorders.READ"
)

# ── LABEL CONSTANTS ───────────────────────────────────────────────────────────
LBL_FROM_HEADER = "From,"
LBL_FROM_NAME   = "Maharani Shrungar Material,"
LBL_FROM_LINES  = [
    "201, Ashashankar Plaza,",
    "Vidyanagar, Pimple Gurav,",
    "Pune - 411061",
    "Mob: 9429535959",
]
LBL_ALL_FROM = [LBL_FROM_HEADER, LBL_FROM_NAME] + LBL_FROM_LINES

_PAGE_W, _PAGE_H = A4
_LBL_MARGIN = 6 * mm
_LBL_W = (_PAGE_W - 2 * _LBL_MARGIN) / 2
_LBL_H = (_PAGE_H - 2 * _LBL_MARGIN) / 2
_LBL_POSITIONS = [
    (_LBL_MARGIN,           _LBL_MARGIN + _LBL_H),
    (_LBL_MARGIN + _LBL_W, _LBL_MARGIN + _LBL_H),
    (_LBL_MARGIN,           _LBL_MARGIN),
    (_LBL_MARGIN + _LBL_W, _LBL_MARGIN),
]

LBL_TABLE_COLS = ["✓", "Date", "Order #", "Name", "Address", "City/State", "Pincode", "Phone", "Courier", "Amount"]

# ── Customer Preferences — Google Sheets ─────────────────────────────────────
COURIER_CODES   = ["", "DEL", "TRK", "MAR", "POS", "ANJ", "MAH", "PRO", "DTC"]
_GS_HEADERS = ["Phone", "Name", "Courier", "Last Order #", "Last Updated"]
_GS_SCOPES  = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/drive",
]


def _normalize_phone(phone: str) -> str:
    """
    Normalize Indian phone numbers to 10 digits.
    Handles: +919876543210 / 919876543210 / 9876543210 / spaces / dashes.
    Returns empty string if cannot extract 10 digits.
    """
    digits = re.sub(r"\D", "", (phone or "").strip())
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 13 and digits.startswith("091"):
        digits = digits[3:]
    return digits if len(digits) == 10 else ""


def _gs_configured() -> bool:
    """True if Google Sheets secrets are present and filled in."""
    try:
        return (
            "gcp_service_account" in st.secrets
            and "google_sheets" in st.secrets
            and st.secrets["google_sheets"].get("sheet_id", "").strip()
            not in ("", "YOUR_GOOGLE_SHEET_ID_HERE")
        )
    except Exception:
        return False


@st.cache_resource
def _gs_client():
    """Cached gspread client — authenticates once per app session."""
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=_GS_SCOPES,
    )
    return gspread.authorize(creds)


def _gs_worksheet():
    """Return the CustomerPrefs worksheet; cached in session state to avoid repeated reads."""
    if st.session_state.get("_cp_ws_obj") is not None:
        return st.session_state["_cp_ws_obj"]
    gc  = _gs_client()
    sid = st.secrets["google_sheets"]["sheet_id"]
    ws  = gc.open_by_key(sid).sheet1
    if not ws.row_values(1):
        ws.append_row(_GS_HEADERS)
    st.session_state["_cp_ws_obj"] = ws
    return ws


def _gs_with_retry(fn, retries: int = 3, backoff: int = 20):
    """Call fn(); retry up to `retries` times on 429 quota errors with backoff."""
    import gspread.exceptions as _gse
    for attempt in range(retries):
        try:
            return fn()
        except _gse.APIError as _e:
            if "429" in str(_e) and attempt < retries - 1:
                time.sleep(backoff * (attempt + 1))
            else:
                raise


def _cp_load_cache(force: bool = False) -> bool:
    """
    Load all rows from Google Sheet into st.session_state['cp_sheet_cache'].
    Returns True on success, False if Sheets not configured.
    Cache is reused across reruns unless force=True.
    """
    if not _gs_configured():
        st.session_state["cp_sheet_cache"] = {}
        return False
    if not force and st.session_state.get("cp_sheet_cache") is not None:
        return True
    try:
        ws      = _gs_worksheet()
        records = ws.get_all_records(expected_headers=_GS_HEADERS)
        cache   = {}
        for r in records:
            ph = _normalize_phone(str(r.get("Phone", "")))
            if ph:
                cache[ph] = {
                    "phone":        ph,
                    "name":         r.get("Name", "") or "",
                    "courier":      r.get("Courier", "") or "",
                    "last_order":   r.get("Last Order #", "") or "",
                    "last_updated": r.get("Last Updated", "") or "",
                }
        st.session_state["cp_sheet_cache"] = cache
        return True
    except Exception:
        st.session_state.setdefault("cp_sheet_cache", {})
        return False


def _db_get_pref(phone: str) -> dict | None:
    """Return stored pref dict for a normalized 10-digit phone, or None if unknown."""
    phone = _normalize_phone(phone)
    if not phone:
        return None
    _cp_load_cache()
    return st.session_state.get("cp_sheet_cache", {}).get(phone)


def _db_upsert_pref(phone: str, name: str, courier: str, order_id: str = ""):
    """Insert or update a customer's courier preference in Google Sheet + cache."""
    phone = _normalize_phone(phone)
    if not phone:
        return
    courier = (courier or "").upper().strip()
    if courier not in COURIER_CODES or courier == "":
        return
    now      = datetime.now().strftime("%Y-%m-%d %H:%M")
    row_data = [phone, (name or "").strip(), courier, order_id, now]
    # Update in-memory cache immediately (no sheet round-trip needed for reads)
    st.session_state.setdefault("cp_sheet_cache", {})[phone] = {
        "phone": phone, "name": (name or "").strip(),
        "courier": courier, "last_order": order_id, "last_updated": now,
    }
    if not _gs_configured():
        return
    # Write to Google Sheet (find existing row or append) — retry on 429
    try:
        ws    = _gs_worksheet()
        cells = _gs_with_retry(lambda: ws.findall(phone, in_column=1))
        if cells:
            ws.update(f"A{cells[0].row}:E{cells[0].row}", [row_data])
        else:
            ws.append_row(row_data)
    except Exception as _gs_err:
        st.warning(f"⚠️ Courier pref saved to cache but Google Sheet write failed: {_gs_err}")


def _db_upsert_prefs_batch(records: list[dict]) -> int:
    """
    Upsert multiple courier prefs in one GSheets round-trip (batch).
    records: list of {"phone", "name", "courier", "order_id"}
    Returns count of valid records saved.
    """
    now   = datetime.now().strftime("%Y-%m-%d %H:%M")
    cache = st.session_state.setdefault("cp_sheet_cache", {})
    valid = []
    for rec in records:
        phone   = _normalize_phone(rec.get("phone", ""))
        courier = (rec.get("courier", "") or "").upper().strip()
        if not phone or courier not in COURIER_CODES or courier == "":
            continue
        row_data = [phone, (rec.get("name", "") or "").strip(),
                    courier, rec.get("order_id", ""), now]
        cache[phone] = {
            "phone": phone, "name": row_data[1], "courier": courier,
            "last_order": rec.get("order_id", ""), "last_updated": now,
        }
        valid.append((phone, row_data))

    if not valid or not _gs_configured():
        return len(valid)

    try:
        ws = _gs_worksheet()
        # Single read: fetch all existing phones in column A
        existing = _gs_with_retry(lambda: ws.col_values(1))
        phone_to_row = {
            _normalize_phone(str(p)): i + 1
            for i, p in enumerate(existing)
            if _normalize_phone(str(p))
        }
        updates, appends = [], []
        for phone, row_data in valid:
            if phone in phone_to_row:
                updates.append({
                    "range":  f"A{phone_to_row[phone]}:E{phone_to_row[phone]}",
                    "values": [row_data],
                })
            else:
                appends.append(row_data)
        if updates:
            _gs_with_retry(lambda: ws.batch_update(updates))
        for rd in appends:
            _gs_with_retry(lambda r=rd: ws.append_row(r))
    except Exception as _gs_err:
        st.warning(f"⚠️ Courier prefs saved to cache but Google Sheet write failed: {_gs_err}")

    return len(valid)


def _db_all_prefs() -> list[dict]:
    """Return all customer preference records from cache (loads if needed)."""
    _cp_load_cache()
    return sorted(
        [
            {
                "Phone":        v["phone"],
                "Name":         v["name"],
                "Courier":      v["courier"],
                "Last Order #": v["last_order"],
                "Last Updated": v["last_updated"],
            }
            for v in st.session_state.get("cp_sheet_cache", {}).values()
        ],
        key=lambda r: r["Last Updated"],
        reverse=True,
    )


RATE_DELAY     = 0.25  # seconds between API calls — 0.25s delay + ~0.3s network ≈ 55s/100 calls, safely under Zoho's 100/min limit
CALL_WARN      = 85    # warn in sidebar above this many calls
CALL_HARD_STOP = 200   # internal guard only — Zoho's actual limit is 100/min; sliding window handles safety

def _gen_sku() -> int:
    """
    Generate a 10-digit SKU matching Maharani's existing format (14xxxxxxxx).
    Uses 8 random digits after the '14' prefix.
    Collision probability for a batch of 100 items: ~0.0006% — negligible.
    The SKU is editable in the table before push.
    """
    return int(f"14{random.randint(10_000_000, 99_999_999)}")

# ── COLUMN DEFINITIONS ────────────────────────────────────────────────────────
ITEM_COLS = [
    "Item Name", "SKU", "Unit", "Selling Price (₹)", "Purchase Price (₹)",
    "Product Type", "Item Type", "HSN/SAC", "Sales Description",
    "Sales Account", "Purchase Account", "Inventory Account",
    "Preferred Vendor", "Reorder Level",
]

COMP_COLS = [
    "Composite Item Name", "SKU", "Unit", "Selling Price (₹)", "Purchase Price (₹)",
    "Mapped Item Name", "Mapped Item SKU", "Mapped Quantity", "Combo Type",
]

# ── SESSION STATE INIT ────────────────────────────────────────────────────────
_defaults: dict = {
    "items_list":      [],
    "composites_list": [],
    "push_log":        [],
    "item_id_map":     {},    # item_name → zoho_item_id
    "check_items":     None,
    "check_comps":     None,
    "lbl_order_df":    None,  # label tab: loaded order DataFrame
    "lbl_oid_list":    [],    # label tab: salesorder_id per row (parallel to lbl_order_df)
    "lbl_fetch_dates": (date.today(), date.today()),
    "api_call_times":  [],  # sliding window: list of timestamps (float) for last 60s
    "token":           None,
    "token_expiry":    0.0,
    # ── Existing Zoho Item search (czf_ prefix) ──
    "czf_results":     [],    # cached search results
    "czf_query":       "",    # last search query shown
    "czf_selected":    [],    # list of selected base item dicts (multi-select)
    # ── Restock Intelligence (ri_ prefix) ──
    "ri_cache":        None,  # {items, fetched_at}
    "ri_lead_time":    2,     # supplier lead time in days
    "ri_safety_days":  3,     # safety buffer in days
    "ri_csv_sales":    None,  # {item_key: qty} from uploaded Sales by Item CSV
    "ri_csv_days":     30,    # how many days the CSV covers
    "ri_min_buffer":        20,    # minimum stock to always hold (protects against single bulk orders)
    "ri_vendors_cache":     None,  # {vendor_name: {"lead_time": int, "contact": str}} — GSheets backed
    "ri_item_vendor_cache": None,  # {item_id: vendor_name} — populated from Zoho Items export CSV
    "ri_po_hidden":         {},    # {item_id: reason} — items hidden from PO Draft (session only)
}
for _k, _v in _defaults.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v


# ════════════════════════════════════════════════════════════════════════════════
# AUTH LAYER
# ════════════════════════════════════════════════════════════════════════════════
def load_cfg() -> dict:
    # Session-state override — set by save_cfg when filesystem is read-only (Streamlit Cloud)
    if st.session_state.get("_cfg_override"):
        return st.session_state["_cfg_override"]
    # Try local JSON file (local dev / Windows install)
    if os.path.exists(CONFIG_FILE):
        raw = open(CONFIG_FILE).read().strip()
        if raw:
            try:
                return json.loads(raw)
            except Exception:
                pass
    # Fall back to Streamlit Cloud secrets
    try:
        sec = st.secrets.get("zoho", {})
        if sec:
            return {
                "client_id":     sec.get("client_id", ""),
                "client_secret": sec.get("client_secret", ""),
                "refresh_token": sec.get("refresh_token", ""),
            }
    except Exception:
        pass
    return {}


def save_cfg(cfg: dict):
    try:
        with open(CONFIG_FILE, "w") as f:
            json.dump(cfg, f, indent=2)
    except Exception:
        # Streamlit Cloud has a read-only filesystem — persist in session state for this session
        st.session_state["_cfg_override"] = cfg
        st.warning(
            "⚠️ Running on Streamlit Cloud — credentials saved for this session only. "
            "To make permanent, go to your app's **Manage app → Secrets** and update: "
            f" under .",
            icon="⚠️",
        )


_TOKEN_FAIL: dict = {"until": 0.0}   # back-off after Zoho rate-limits token refresh (retrying extends the block)
_TOKEN_CACHE: dict = {}      # shared by all sessions of this server process (refresh_token -> (token, expiry))


def get_token() -> str:
    """Return a valid Zoho access token. Cached per session AND per server process, because Zoho
    rate-limits refresh calls (too many sessions refreshing = 'Token refresh failed')."""
    if (st.session_state["token"]
            and time.time() < st.session_state["token_expiry"] - 120):
        return st.session_state["token"]

    cfg = load_cfg()
    missing = [k for k in ("client_id", "client_secret", "refresh_token") if not cfg.get(k)]
    if missing:
        raise ValueError(
            f"zoho_config.json is missing: {missing}. "
            "Configure credentials in the sidebar → Setup / Re-authorize."
        )

    cached = _TOKEN_CACHE.get(cfg["refresh_token"])
    if cached and time.time() < cached[1] - 120:
        st.session_state["token"], st.session_state["token_expiry"] = cached
        return cached[0]

    if time.time() < _TOKEN_FAIL["until"]:
        mins = int((_TOKEN_FAIL["until"] - time.time()) // 60) + 1
        raise ValueError(f"Zoho is rate-limiting token refresh. Not retrying for ~{mins} more min "
                         "(each retry extends the block). Wait, then reload.")
    resp = requests.post(ZOHO_TOKEN_URL, data={
        "refresh_token": cfg["refresh_token"],
        "client_id":     cfg["client_id"],
        "client_secret": cfg["client_secret"],
        "grant_type":    "refresh_token",
    }, timeout=15)
    data = resp.json()
    if "access_token" not in data:
        if "too many requests" in str(data).lower():
            _TOKEN_FAIL["until"] = time.time() + 15 * 60
        raise ValueError(f"Token refresh failed: {data}")

    st.session_state["token"]        = data["access_token"]
    st.session_state["token_expiry"] = time.time() + 3600  # Zoho tokens live 1 hr
    _TOKEN_CACHE[cfg["refresh_token"]] = (st.session_state["token"], st.session_state["token_expiry"])
    return st.session_state["token"]


def _hdrs(token: str) -> dict:
    return {
        "Authorization": f"Zoho-oauthtoken {token}",
        "Content-Type":  "application/json",
    }


def _is_auth_error(resp_json: dict) -> bool:
    """Detect Zoho 'not authorized' errors regardless of how they're phrased."""
    msg = str(resp_json.get("message", "")).lower()
    code = resp_json.get("code", 0)
    return "not authorized" in msg or "unauthorized" in msg or code == 57


def _raise_if_auth_error(resp_json: dict, context: str = ""):
    """Raise a clear, actionable error when the token lacks required scopes."""
    if _is_auth_error(resp_json):
        raise PermissionError(
            f"❌ Not authorized{f' ({context})' if context else ''}. "
            "The saved token is missing write scopes.\n\n"
            "**Fix:** Sidebar → Setup / Re-authorize → generate a new code at "
            "api-console.zoho.in with the full scope shown there → Exchange Code."
        )


def _tick():
    """Track one API call and enforce rate-limit delay."""
    st.session_state["api_call_times"].append(time.time())
    time.sleep(RATE_DELAY)


def _call_guard():
    """Block if >= CALL_HARD_STOP calls were made in the last 60 seconds (sliding window)."""
    now    = time.time()
    recent = [t for t in st.session_state["api_call_times"] if now - t < 60]
    st.session_state["api_call_times"] = recent          # prune expired entries
    if len(recent) >= CALL_HARD_STOP:
        wait_s = max(1, int(60 - (now - min(recent))) + 1)
        raise RuntimeError(
            f"Rate limit: {len(recent)} calls in the last 60 s (max {CALL_HARD_STOP}). "
            f"Wait ~{wait_s}s and try again, or click Reset in the sidebar."
        )


# ════════════════════════════════════════════════════════════════════════════════
# ZOHO API — READ (GET)
# ════════════════════════════════════════════════════════════════════════════════
def find_item(token: str, name: str) -> tuple:
    """Returns (item_id, item_dict) or (None, None)."""
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/items",
        params={"organization_id": ORG_ID, "name": name},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    for item in resp.json().get("items", []):
        if item.get("name", "").strip().lower() == name.strip().lower():
            return item["item_id"], item
    return None, None


def find_composite(token: str, name: str) -> tuple:
    """Returns (composite_item_id, item_dict) or (None, None)."""
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/compositeitems",
        params={"organization_id": ORG_ID, "name": name},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    for item in resp.json().get("composite_items", []):
        if item.get("name", "").strip().lower() == name.strip().lower():
            return item["composite_item_id"], item
    return None, None


def find_item_by_sku(token: str, sku: str) -> str | None:
    """Returns item_id by SKU lookup."""
    if not sku or sku == "nan":
        return None
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/items",
        params={"organization_id": ORG_ID, "sku": str(sku)},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    items = resp.json().get("items", [])
    return items[0]["item_id"] if items else None


# ════════════════════════════════════════════════════════════════════════════════
# ZOHO API — WRITE (POST / PUT)   ← NO DELETE anywhere
# ════════════════════════════════════════════════════════════════════════════════
def create_item(token: str, payload: dict) -> dict:
    _call_guard()
    resp = requests.post(
        f"{API_BASE}/items",
        params={"organization_id": ORG_ID},
        json=payload, headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "POST /items")
    return data


def update_item(token: str, item_id: str, payload: dict) -> dict:
    _call_guard()
    resp = requests.put(
        f"{API_BASE}/items/{item_id}",
        params={"organization_id": ORG_ID},
        json=payload, headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "PUT /items")
    return data


def create_composite(token: str, payload: dict) -> dict:
    _call_guard()
    resp = requests.post(
        f"{API_BASE}/compositeitems",
        params={"organization_id": ORG_ID},
        json=payload, headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "POST /compositeitems")
    return data


def update_composite(token: str, comp_id: str, payload: dict) -> dict:
    _call_guard()
    resp = requests.put(
        f"{API_BASE}/compositeitems/{comp_id}",
        params={"organization_id": ORG_ID},
        json=payload, headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "PUT /compositeitems")
    return data


def get_item_basic(token: str, item_id: str) -> dict:
    """name + sku of an item or composite item (needed in the grouping payload)."""
    for path, key in ((f"/items/{item_id}", "item"), (f"/compositeitems/{item_id}", "composite_item")):
        _call_guard()
        resp = requests.get(f"{API_BASE}{path}", params={"organization_id": ORG_ID},
                            headers=_hdrs(token), timeout=15)
        _tick()
        it = resp.json().get(key)
        if it:
            return {"name": it.get("name", ""), "sku": it.get("sku", "")}
    return {}


def search_item_groups(token: str, text: str) -> list:
    """[(group_id, group_name, [attribute names])] matching text."""
    _call_guard()
    resp = requests.get(f"{API_BASE}/itemgroups",
                        params={"organization_id": ORG_ID, "search_text": text, "per_page": 25},
                        headers=_hdrs(token), timeout=15)
    _tick()
    out = []
    for g in resp.json().get("itemgroups", []):
        attrs = [g.get(f"attribute_name{n}") for n in (1, 2, 3) if g.get(f"attribute_name{n}")]
        out.append((str(g.get("group_id", "")), g.get("group_name", ""), attrs))
    return out


def group_items_api(token: str, variants: list, group_name: str = "", attribute_names: list | None = None,
                    unit: str = "nos", existing_group_id: str = "") -> dict:
    """
    Group existing items as variants (Zoho 'Add Variants to an Item').
    variants: [{"item_id": str, "options": [opt1, opt2, ...]}]  (options ordered like the group's attributes)
    New group      -> POST /items/grouping     (group_name + attribute_names + unit)
    Existing group -> PUT  /items/grouping/{id}
    Format mirrors the request Zoho's own web app sends (recorded from the UI).
    Returns {"ok": bool, "group_id": str, "message": str}.
    """
    items = []
    for v in variants:
        info = get_item_basic(token, v["item_id"])
        if not info:
            return {"ok": False, "group_id": "", "message": f"Item {v['item_id']} not found"}
        row = {"item_id": v["item_id"], "sku": info["sku"], "name": info["name"]}
        for n in (1, 2, 3):
            row[f"attribute_option_name{n}"] = v["options"][n - 1] if n <= len(v["options"]) else ""
            row[f"attribute_option_data{n}"] = ""
        items.append(row)

    if existing_group_id:
        payload = {"group_name": group_name, "items": items}
        method, url = "PUT", f"{API_BASE}/items/grouping/{existing_group_id}"
    else:
        payload = {"group_name": group_name, "unit": unit, "items": items}
        for n, a in enumerate(attribute_names or [], 1):
            payload[f"attribute_name{n}"] = a
        method, url = "POST", f"{API_BASE}/items/grouping"

    params = {"organization_id": ORG_ID}
    _call_guard()
    r1 = requests.request(method, url, params=params, json=payload, headers=_hdrs(token), timeout=30).json()
    _tick()
    data = r1
    if r1.get("code", 0) != 0:
        # fall back to the form-encoded format Zoho's web app uses
        h = _hdrs(token); h["Content-Type"] = "application/x-www-form-urlencoded"
        _call_guard()
        r2 = requests.request(method, url, params=params, data={"JSONString": json.dumps(payload)},
                              headers=h, timeout=30).json()
        _tick()
        if r2.get("code", 0) != 0:
            return {"ok": False, "group_id": "",
                    "message": f"{r1.get('message', r1)} | form retry: {r2.get('message', r2)}"}
        data = r2
    grp = data.get("item_group") or data.get("itemgroup") or data
    gid = str(grp.get("group_id") or grp.get("item_group_id") or existing_group_id or "")
    return {"ok": True, "group_id": gid, "message": data.get("message", "Grouped")}


def search_items_for_group(token: str, text: str) -> list:
    """Search standard + composite items. Returns [{id,name,sku,kind,group}] (kind: Standard/Composite)."""
    out = []
    for path, key, idk, kind in (("/items", "items", "item_id", "Standard"),
                                 ("/compositeitems", "composite_items", "composite_item_id", "Composite")):
        _call_guard()
        resp = requests.get(f"{API_BASE}{path}",
                            params={"organization_id": ORG_ID, "search_text": text, "per_page": 100},
                            headers=_hdrs(token), timeout=15)
        _tick()
        for it in resp.json().get(key, []):
            out.append({"id": str(it.get(idk, "")), "name": it.get("name", ""), "sku": it.get("sku", ""),
                        "kind": kind, "group": it.get("group_name", "") or ""})
    return sorted(out, key=lambda r: r["name"].lower())


def fetch_salesorders_by_date(token: str, d: date, status: str) -> list:
    """Fetch sales orders for a single calendar date (label tab uses this)."""
    _call_guard()
    params: dict = {"organization_id": ORG_ID, "date": d.isoformat(), "per_page": 200}
    if status.lower() != "all":
        params["status"] = status.lower()
    resp = requests.get(f"{API_BASE}/salesorders", params=params,
                        headers=_hdrs(token), timeout=15)
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "GET /salesorders (by date)")
    return data.get("salesorders", [])


def fetch_salesorders(token: str, status: str = "confirmed", per_page: int = 50) -> list:
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/salesorders",
        params={
            "organization_id": ORG_ID,
            "status":          status,
            "per_page":        per_page,
            "sort_column":     "date",
            "sort_order":      "D",
        },
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "GET /salesorders")
    return data.get("salesorders", [])


def get_salesorder_detail(token: str, order_id: str) -> dict:
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/salesorders/{order_id}",
        params={"organization_id": ORG_ID},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"GET /salesorders/{order_id}")
    return data.get("salesorder", {})


def get_packages_for_order(token: str, salesorder_id: str) -> list:
    """GET /packages?filter_by=salesorder_id — returns packages for a specific SO.
    Zoho ignores salesorder_id as a bare param on the list endpoint; use filter_by.
    Falls back to checking each package's salesorder_id field if needed.
    """
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/packages",
        params={
            "organization_id": ORG_ID,
            "filter_by":       f"SalesOrder.salesorder_id={salesorder_id}",
        },
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"GET /packages (filter so_id={salesorder_id})")
    pkgs = data.get("packages", [])
    # Extra safety: filter locally in case filter_by returns unrelated packages
    return [p for p in pkgs if str(p.get("salesorder_id", "")) == str(salesorder_id)]


def create_package(token: str, salesorder_id: str, line_items: list,
                   pkg_date: str = "", notes: str = "") -> dict:
    """POST /packages — salesorder_id is a URL query param, NOT a body field (per Zoho docs)."""
    _call_guard()
    payload: dict = {
        "date":       pkg_date or datetime.now().strftime("%Y-%m-%d"),
        "line_items": line_items,
    }
    if notes:
        payload["notes"] = notes
    resp = requests.post(
        f"{API_BASE}/packages",
        params={"organization_id": ORG_ID, "salesorder_id": salesorder_id},
        json=payload,
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"POST /packages (so_id={salesorder_id})")
    return data


def fetch_packages_for_salesorder(token: str, salesorder_id: str) -> list:
    """Fetch all packages for a sales order. Used as fallback when detail packages are empty."""
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/packages",
        params={"organization_id": ORG_ID, "salesorder_id": salesorder_id},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "GET /packages")
    return data.get("packages", [])


def fetch_shipments_for_salesorder(token: str, salesorder_id: str) -> list:
    """Fetch all shipment orders for a sales order."""
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/shipmentorders",
        params={"organization_id": ORG_ID, "salesorder_id": salesorder_id},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "GET /shipmentorders")
    return data.get("shipmentorders", [])


def mark_shipment_shipped(token: str, shipmentorder_id: str) -> dict:
    """Mark a shipment order as shipped (Open → Shipped)."""
    _call_guard()
    resp = requests.post(
        f"{API_BASE}/shipmentorders/{shipmentorder_id}/status/shipped",
        params={"organization_id": ORG_ID},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"POST /shipmentorders/{shipmentorder_id}/status/shipped")
    return data


def mark_shipment_delivered(token: str, shipmentorder_id: str) -> dict:
    """Mark a shipment as delivered (Shipped → Delivered)."""
    _call_guard()
    resp = requests.post(
        f"{API_BASE}/shipmentorders/{shipmentorder_id}/status/delivered",
        params={"organization_id": ORG_ID},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"POST /shipmentorders/{shipmentorder_id}/status/delivered")
    return data


def mark_salesorder_fulfilled(token: str, salesorder_id: str) -> dict:
    """Fallback: mark a sales order as fulfilled directly via status endpoint."""
    _call_guard()
    resp = requests.post(
        f"{API_BASE}/salesorders/{salesorder_id}/status/fulfilled",
        params={"organization_id": ORG_ID},
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"POST /salesorders/{salesorder_id}/status/fulfilled")
    return data


def create_shipment(token: str, salesorder_id: str, package_id: str,
                    carrier: str = "", tracking_number: str = "",
                    shipping_charge: float = 0.0, ship_date: str = "",
                    notes: str = "") -> dict:
    """POST /shipmentorders.
    package_ids must be a plain ID string in the URL query param (no JSON encoding).
    salesorder_id also in query params. organization_id required.
    """
    _call_guard()
    today = datetime.now().strftime("%Y-%m-%d")
    payload: dict = {
        "date":            ship_date or today,
        "delivery_method": carrier or "Others",
        "tracking_number": tracking_number or "",
    }
    if shipping_charge > 0:
        payload["shipping_charge"] = shipping_charge
    if notes:
        payload["notes"] = notes
    resp = requests.post(
        f"{API_BASE}/shipmentorders",
        params={
            "organization_id": ORG_ID,
            "salesorder_id":   salesorder_id,
            "package_ids":     package_id,   # plain ID string — confirmed correct format
        },
        json=payload,
        headers=_hdrs(token), timeout=15,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, f"POST /shipmentorders (pkg={package_id})")
    return data


# ════════════════════════════════════════════════════════════════════════════════
# PAYLOAD BUILDERS
# ════════════════════════════════════════════════════════════════════════════════
def _f(v) -> float:
    """Safe float from any value (strips INR, commas etc.)."""
    return float(re.sub(r"[^\d.]", "", str(v or 0)) or 0)


def build_item_payload(row: dict) -> dict:
    return {
        "name":          str(row.get("Item Name", "")).strip(),
        "sku":           str(row.get("SKU", "")).strip(),
        "unit":          str(row.get("Unit", "pcs")).strip(),
        "rate":          _f(row.get("Selling Price (₹)", 0)),
        "purchase_rate": _f(row.get("Purchase Price (₹)", 0)),
        "product_type":  str(row.get("Product Type", "goods")).strip().lower(),
        "item_type":     str(row.get("Item Type", "inventory")).strip().lower(),
        "description":   str(row.get("Sales Description", "")).strip(),
        "hsn_or_sac":    str(row.get("HSN/SAC", "")).strip(),
        "reorder_level": int(row.get("Reorder Level", 0) or 0),
    }


def build_composite_payload(row: dict, component_item_id: str) -> dict:
    # Zoho item_type rules for composite items:
    #   kit      → "sales"     (bundle; component stock deducted on sale)
    #   assembly → "inventory" (finished good tracked as its own stock)
    combo_type = str(row.get("Combo Type", "Kit")).strip().lower()
    item_type  = "sales" if combo_type == "kit" else "inventory"
    return {
        "name":          str(row.get("Composite Item Name", "")).strip(),
        "sku":           str(row.get("SKU", "")).strip(),
        "unit":          str(row.get("Unit", "pack size")).strip(),
        "rate":          _f(row.get("Selling Price (₹)", 0)),
        "purchase_rate": _f(row.get("Purchase Price (₹)", 0)),
        "item_type":     item_type,
        "combo_type":    combo_type,
        "mapped_items": [
            {
                "item_id":  component_item_id,
                "quantity": float(row.get("Mapped Quantity", 1) or 1),
            }
        ],
    }


# ════════════════════════════════════════════════════════════════════════════════
# PUSH LOG
# ════════════════════════════════════════════════════════════════════════════════
_STATUS_COLORS = {
    "✅ Created":  "#d4edda",
    "✅ Updated":  "#cce5ff",
    "⏭️ Skipped": "#fff3cd",
    "❌ Error":    "#f8d7da",
    "🔬 Dry Run":  "#ede0f5",
}


def _log(name: str, action: str, status: str, item_id: str = "", note: str = ""):
    st.session_state["push_log"].append({
        "Time":    datetime.now().strftime("%H:%M:%S"),
        "Item":    name,
        "Action":  action,
        "Status":  status,
        "Item ID": item_id,
        "Note":    note,
    })


def _show_log():
    if not st.session_state["push_log"]:
        return
    df = pd.DataFrame(st.session_state["push_log"])

    def _color(row):
        c = _STATUS_COLORS.get(row["Status"], "")
        return [f"background-color: {c}"] * len(row)

    st.dataframe(
        df.style.apply(_color, axis=1),
        use_container_width=True,
        hide_index=True,
    )


# ════════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ════════════════════════════════════════════════════════════════════════════════
def _sidebar() -> tuple:
    """Returns (auth_ok: bool, dry_run: bool)."""
    st.sidebar.title("🏺 Maharani Inventory Tool")

    # ── Auth status ──
    cfg      = load_cfg()
    auth_ok  = all(cfg.get(k) for k in ("client_id", "client_secret", "refresh_token"))
    if auth_ok:
        st.sidebar.success("✅ Zoho credentials loaded")
    else:
        st.sidebar.error("❌ Not configured — see Setup below")

    # ── Dry Run toggle ──
    dry_run = st.sidebar.toggle("🔬 Dry Run (simulate, no writes)", value=False)

    # ── API call counter (sliding 60-second window) ──
    _now    = time.time()
    _recent = [t for t in st.session_state["api_call_times"] if _now - t < 60]
    st.session_state["api_call_times"] = _recent
    n = len(_recent)
    color = "green" if n < CALL_WARN else ("orange" if n < CALL_HARD_STOP else "red")
    st.sidebar.markdown(f"**API calls (last 60 s):** :{color}[{n} / {CALL_HARD_STOP}]")
    if n >= CALL_WARN:
        st.sidebar.warning(f"Approaching rate limit — {CALL_HARD_STOP - n} calls remaining this window.")
    if st.sidebar.button("🔄 Reset call counter"):
        st.session_state["api_call_times"] = []
        st.rerun()

    st.sidebar.divider()

    # ── Auth setup ──
    with st.sidebar.expander("🔧 Setup / Re-authorize", expanded=not auth_ok):
        st.caption(
            "Generate a Self Client at [api-console.zoho.in](https://api-console.zoho.in) "
            "with the scope below and paste the one-time code here."
        )
        st.code(REQUIRED_SCOPE, language=None)

        cid   = st.text_input("Client ID",     value=cfg.get("client_id", ""),     key="sb_cid")
        csec  = st.text_input("Client Secret", value=cfg.get("client_secret", ""), key="sb_cs", type="password")
        rtoken = st.text_input("Refresh Token (if you have one)", value="",          key="sb_rt", type="password")
        code  = st.text_input("One-time Code",                    value="",          key="sb_code")

        if st.button("🔑 Exchange Code → Refresh Token"):
            if cid and csec and code:
                try:
                    r = requests.post(ZOHO_TOKEN_URL, data={
                        "code":         code,
                        "client_id":    cid,
                        "client_secret":csec,
                        "redirect_uri": "https://www.zoho.in",
                        "grant_type":   "authorization_code",
                    }, timeout=15)
                    d = r.json()
                    if "refresh_token" in d:
                        save_cfg({"client_id": cid, "client_secret": csec, "refresh_token": d["refresh_token"]})
                        st.success("✅ Authorized! Refresh token saved.")
                        st.rerun()
                    else:
                        st.error(f"Exchange failed: {d}")
                except Exception as exc:
                    st.error(str(exc))
            else:
                st.warning("Fill in Client ID, Client Secret, and the one-time Code.")

        if st.button("💾 Save Credentials (refresh token already known)"):
            if cid and csec and rtoken:
                save_cfg({"client_id": cid, "client_secret": csec, "refresh_token": rtoken})
                st.success("Saved.")
                st.rerun()
            else:
                st.warning("All three fields are required.")

    # ── Gemini API key ──
    st.sidebar.divider()
    with st.sidebar.expander("🤖 Gemini AI Key (for AI Agent tab)", expanded=False):
        st.caption("Get a free key at [aistudio.google.com](https://aistudio.google.com/apikey)")
        existing_key = st.session_state.get("gemini_key_input", "")
        # Pre-fill from secrets if available
        if not existing_key:
            try:
                existing_key = _secret("gemini_api_key")
            except Exception:
                existing_key = ""
        gemini_key_input = st.text_input(
            "Gemini API Key",
            value=existing_key,
            type="password",
            key="gemini_key_input",
            placeholder="AIzaSy...",
        )
        if gemini_key_input:
            st.sidebar.success("✅ Gemini key set")

    return auth_ok, dry_run


# ════════════════════════════════════════════════════════════════════════════════
# ITEM-ID RESOLVER (used by composite & group push)
# ════════════════════════════════════════════════════════════════════════════════
def _resolve_item_id(token: str, item_name: str, item_sku: str) -> str | None:
    """
    Get the Zoho item_id for a base item.
    Priority: in-memory map → name lookup → SKU lookup.
    """
    item_name = (item_name or "").strip()
    item_sku  = str(item_sku or "").strip()

    if item_name and item_name in st.session_state["item_id_map"]:
        return st.session_state["item_id_map"][item_name]

    if item_name:
        iid, _ = find_item(token, item_name)
        if iid:
            st.session_state["item_id_map"][item_name] = iid
            return iid

    if item_sku and item_sku not in ("", "nan"):
        iid = find_item_by_sku(token, item_sku)
        if iid:
            if item_name:
                st.session_state["item_id_map"][item_name] = iid
            return iid

    return None


def _resolve_composite_id(token: str, comp_name: str) -> str | None:
    """
    Get the Zoho composite_item_id by name (used for composite CRUD operations).
    Cached with '__comp__' prefix.
    """
    comp_name = (comp_name or "").strip()
    if not comp_name:
        return None
    cache_key = f"__comp__{comp_name}"
    if cache_key in st.session_state["item_id_map"]:
        return st.session_state["item_id_map"][cache_key]
    cid, _ = find_composite(token, comp_name)
    if cid:
        st.session_state["item_id_map"][cache_key] = cid
    return cid




# ════════════════════════════════════════════════════════════════════════════════
# TAB 5 — BARCODE GENERATOR
# Self-contained: no Zoho auth needed. Upload any CSV, map columns, print labels.
# ════════════════════════════════════════════════════════════════════════════════

_BC_OVERRIDES_FILE     = "bc_label_overrides.json"
_BC_PRESETS_FILE       = "bc_layout_presets.json"
_BC_Y_RANGE            = (-5.0, 5.0)
_BC_DEFAULT_THRESHOLD  = 28
_BC_SHORT_PRESET = {
    "item_name_size": 9.0, "price_size": 8.5, "barcode_text_size": 7.5,
    "bar_width": 0.25, "bar_height": 7.0,
    "item_name_y": 1.0, "price_y": 1.5, "barcode_y": 2.75,
    "barcode_text_y": 1.75, "company_y": 1.25,
}
_BC_LONG_PRESET = {
    "item_name_size": 9.0, "price_size": 8.0, "barcode_text_size": 7.5,
    "bar_width": 0.27, "bar_height": 7.0,
    "item_name_y": 1.0, "price_y": 0.5, "barcode_y": 2.75,
    "barcode_text_y": 1.75, "company_y": 1.25,
}
_BC_MAPPING_FIELDS = [
    ("item_name",          "Item Name",       "Unknown Item", "text"),
    ("rate",               "Price / Rate",    "0",            "text"),
    ("unit",               "Unit",            "pcs",          "text"),
    ("sku",                "Barcode / SKU",   "",             "text"),
    ("quantity_purchased", "Print Count",     "1",            "number"),
]
_BC_COL_ALIASES = {
    "item_name":          ["item_name", "name", "product", "product_name", "description", "item"],
    "rate":               ["rate", "price", "mrp", "selling_price", "amount", "cost"],
    "unit":               ["unit", "uom", "unit_of_measure", "measure"],
    "sku":                ["sku", "barcode", "code", "product_code", "item_code", "upc", "ean"],
    "quantity_purchased": ["quantity_purchased", "qty", "quantity", "count", "print_count", "units"],
}


def _bc_load_overrides():
    if os.path.exists(_BC_OVERRIDES_FILE):
        try:
            return json.load(open(_BC_OVERRIDES_FILE))
        except Exception:
            pass
    return {}


def _bc_save_overrides(ov):
    try:
        json.dump(ov, open(_BC_OVERRIDES_FILE, "w"), indent=2)
    except Exception as e:
        st.warning(f"Could not save barcode overrides: {e}")


def _bc_load_presets():
    if os.path.exists(_BC_PRESETS_FILE):
        try:
            d = json.load(open(_BC_PRESETS_FILE))
            if "threshold" in d and "short" in d and "long" in d:
                return d
        except Exception:
            pass
    return {"threshold": _BC_DEFAULT_THRESHOLD,
            "short": dict(_BC_SHORT_PRESET),
            "long":  dict(_BC_LONG_PRESET)}


def _bc_save_presets(p):
    try:
        json.dump(p, open(_BC_PRESETS_FILE, "w"), indent=2)
    except Exception as e:
        st.warning(f"Could not save layout presets: {e}")


def _bc_fit_font(text, font, max_w, floor_s, ceil_s, step=0.5):
    s = ceil_s
    while s >= floor_s:
        if bc_stringWidth(text, font, s) <= max_w:
            return s
        s -= step
    return floor_s


def _bc_auto_defaults(item_name):
    p = st.session_state["bc_presets"]
    bucket = "short" if len(str(item_name)) <= p["threshold"] else "long"
    return dict(p[bucket])


def _bc_resolve_size(text, font, max_w, preferred, floor_s):
    if bc_stringWidth(text, font, preferred) <= max_w:
        return preferred
    return _bc_fit_font(text, font, max_w, floor_s, preferred)


def _bc_draw_item_name(c, name, pw, mw, font, floor_s, ceil_s,
                       forced=None, y_off=0.0):
    base_s = (19.5 + y_off) * mm
    base_1 = (20.5 + y_off) * mm
    base_2 = (17.5 + y_off) * mm

    if forced is not None:
        if bc_stringWidth(name, font, forced) <= mw:
            c.setFont(font, forced)
            c.drawCentredString(pw / 2.0, base_s, name)
            return
        wrap = forced
    else:
        best = _bc_fit_font(name, font, mw, floor_s, ceil_s)
        if best > floor_s and bc_stringWidth(name, font, best) <= mw:
            c.setFont(font, best); c.drawCentredString(pw / 2.0, base_s, name); return
        elif bc_stringWidth(name, font, floor_s) <= mw:
            c.setFont(font, floor_s); c.drawCentredString(pw / 2.0, base_s, name); return
        wrap = floor_s

    words, line1_w, split_i = name.split(), [], len(name.split())
    for i, w in enumerate(words):
        cand = " ".join(line1_w + [w])
        if bc_stringWidth(cand, font, wrap) <= mw:
            line1_w.append(w)
        else:
            split_i = i; break
    else:
        split_i = len(words)

    line2_w = []
    for w in words[split_i:]:
        cand = " ".join(line2_w + [w])
        if bc_stringWidth(cand, font, wrap) <= mw:
            line2_w.append(w)
        else:
            line2_w.append(".."); break

    c.setFont(font, wrap)
    c.drawCentredString(pw / 2.0, base_1, " ".join(line1_w))
    c.drawCentredString(pw / 2.0, base_2, " ".join(line2_w))


def _bc_generate_pdf(data, single_preview=False, overrides=None, live_override=None):
    overrides = overrides or {}
    buf = BytesIO()
    pw, ph = 38 * mm, 25 * mm
    c = rl_canvas.Canvas(buf, pagesize=(pw, ph))

    for _, row in data.iterrows():
        count   = 1 if single_preview else int(row["Print Count"])
        bkey    = str(row["Barcode Number"]).strip()
        iname   = str(row["Item Name"])
        if single_preview and live_override is not None:
            sett = live_override
        else:
            sett = overrides.get(bkey) or _bc_auto_defaults(iname)

        for _ in range(count):
            font, mw = "Helvetica", pw - 2 * mm
            _bc_draw_item_name(c, iname, pw, mw, font, 7.5, 11.0,
                               forced=sett["item_name_size"],
                               y_off=sett.get("item_name_y", 0.0))

            price_str  = str(row["Price"])
            price_size = _bc_resolve_size(price_str, font, mw, sett["price_size"], 6.0)
            c.setFont(font, price_size)
            c.drawCentredString(pw / 2.0, (15.0 + sett.get("price_y", 0.0)) * mm, price_str)

            bstr = bkey if (bkey and bkey.lower() != "nan") else "000000"
            bar  = bc_code128.Code128(bstr,
                                      barHeight=sett["bar_height"] * mm,
                                      barWidth=sett["bar_width"] * mm)
            bar.drawOn(c, (pw - bar.width) / 2.0, (4.8 + sett.get("barcode_y", 0.0)) * mm)

            bt_size = _bc_resolve_size(bstr, font, mw, sett["barcode_text_size"], 5.5)
            c.setFont(font, bt_size)
            c.drawCentredString(pw / 2.0, (3.0 + sett.get("barcode_text_y", 0.0)) * mm, bstr)

            co_size = _bc_fit_font("Maharani Shrungar", font, mw, 5.0, 7.5)
            c.setFont(font, co_size)
            c.drawCentredString(pw / 2.0, (1.0 + sett.get("company_y", 0.0)) * mm, "Maharani Shrungar")
            c.showPage()

    c.save(); buf.seek(0); return buf


def _bc_show_pdf_preview(buf):
    """Render a single-page PDF label as a PNG image via pymupdf.
    Avoids all sandbox/plugin restrictions in Streamlit's iframe.
    """
    try:
        import fitz  # pymupdf
        pdf_bytes = buf.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        page = doc[0]
        pix = page.get_pixmap(matrix=fitz.Matrix(5, 5))  # 5x zoom → crisp preview
        img_bytes = pix.tobytes("png")
        doc.close()
        st.image(img_bytes, use_container_width=True)
    except Exception as e:
        st.warning(f"Preview unavailable: {e}")


def _bc_apply_mapping(raw_df, mapping):
    def gcol(fk):
        m = mapping[fk]
        if m["col"] and m["col"] in raw_df.columns:
            return raw_df[m["col"]].astype(str)
        return pd.Series([m["default"]] * len(raw_df))

    iname = gcol("item_name").fillna("Unknown")
    rate  = gcol("rate").fillna("0")
    unit  = gcol("unit").fillna("pcs")
    sku   = gcol("sku").fillna("").str.replace(r"\.0$", "", regex=True)

    qm = mapping["quantity_purchased"]
    if qm["col"] and qm["col"] in raw_df.columns:
        try:
            pcount = raw_df[qm["col"]].fillna(1).astype(float).astype(int)
        except Exception:
            pcount = pd.Series([1] * len(raw_df))
    else:
        try:
            pcount = pd.Series([int(float(qm["default"]))] * len(raw_df))
        except Exception:
            pcount = pd.Series([1] * len(raw_df))

    return pd.DataFrame({
        "Select":         False,
        "Preview":        False,
        "Item Name":      iname.values,
        "Price":          ("Rs." + rate + " / " + unit).values,
        "Barcode Number": sku.values,
        "Print Count":    pcount.values,
    })


def _bc_auto_detect(field_key, csv_cols):
    for alias in _BC_COL_ALIASES.get(field_key, []):
        for col in csv_cols:
            if col.strip().lower() == alias:
                return col
    return None


@st.dialog("🎛️ Customize Barcode Label", width="large")
def _bc_customize_dialog(row):
    bkey  = str(row["Barcode Number"]).strip()
    saved = st.session_state["bc_overrides"].get(bkey)
    auto  = _bc_auto_defaults(row["Item Name"])
    defs  = dict(saved) if saved else dict(auto)
    for k, v in auto.items():
        defs.setdefault(k, v)

    rev  = st.session_state["bc_dialog_rev"]
    skeys = {k: f"bcov_{k}_{bkey}_{rev}" for k in auto}
    st.caption(f"**{row['Item Name']}**  •  Barcode: `{bkey or '000000'}`")
    sc, pc = st.columns([3, 2])

    with sc:
        st.markdown("##### Size")
        ns  = st.slider("Item Name Size",       6.0, 14.0, defs["item_name_size"],    0.5,  key=skeys["item_name_size"])
        ps  = st.slider("Price Size",           5.0, 12.0, defs["price_size"],        0.5,  key=skeys["price_size"])
        bts = st.slider("Barcode Number Size",  4.0, 10.0, defs["barcode_text_size"], 0.5,  key=skeys["barcode_text_size"])
        bw  = st.slider("Bar Width (mm)",       0.15, 0.40, defs["bar_width"],        0.01, key=skeys["bar_width"])
        bh  = st.slider("Bar Height (mm)",      5.0, 12.0, defs["bar_height"],        0.5,  key=skeys["bar_height"])
        st.markdown("##### Position (mm)")
        iny = st.slider("Item Name Y",  *_BC_Y_RANGE, defs["item_name_y"],    0.25, key=skeys["item_name_y"])
        py  = st.slider("Price Y",      *_BC_Y_RANGE, defs["price_y"],        0.25, key=skeys["price_y"])
        by  = st.slider("Barcode Y",    *_BC_Y_RANGE, defs["barcode_y"],      0.25, key=skeys["barcode_y"])
        bty = st.slider("Barcode Txt Y",*_BC_Y_RANGE, defs["barcode_text_y"], 0.25, key=skeys["barcode_text_y"])
        cy  = st.slider("Company Y",    *_BC_Y_RANGE, defs["company_y"],      0.25, key=skeys["company_y"])

    live = {"item_name_size": ns, "price_size": ps, "barcode_text_size": bts,
            "bar_width": bw, "bar_height": bh,
            "item_name_y": iny, "price_y": py, "barcode_y": by,
            "barcode_text_y": bty, "company_y": cy}

    with pc:
        st.markdown("##### Live Preview")
        _bc_show_pdf_preview(_bc_generate_pdf(pd.DataFrame([row]), single_preview=True, live_override=live))
        st.caption("🎨 Custom saved" if bkey in st.session_state["bc_overrides"] else "⚙️ Auto layout")

    st.divider()
    s1, s2, s3 = st.columns(3)
    with s1:
        if st.button("💾 Save", type="primary", use_container_width=True):
            st.session_state["bc_overrides"][bkey] = live
            _bc_save_overrides(st.session_state["bc_overrides"])
            st.toast(f"Saved for {row['Item Name']}")
            st.rerun()
    with s2:
        def _bc_reset(bk=bkey, ks=skeys, ad=auto):
            st.session_state["bc_overrides"].pop(bk, None)
            _bc_save_overrides(st.session_state["bc_overrides"])
            for f, kn in ks.items():
                st.session_state[kn] = ad[f]
        st.button("↺ Reset to Auto", use_container_width=True, on_click=_bc_reset)
    with s3:
        if st.button("✖️ Close", use_container_width=True):
            st.rerun()


def tab_barcode_generator():
    st.subheader("🏷️ Barcode Label Generator")
    st.caption("Upload any CSV, map columns to label fields, generate & download a printable PDF.")

    # ── Init session state ────────────────────────────────────────────────────
    bc_defaults = {
        "bc_inventory":   pd.DataFrame(),
        "bc_uploaded_df": None,
        "bc_uploaded_name": "",
        "bc_editor_key":  0,
        "bc_master_sel":  False,
        "bc_overrides":   None,
        "bc_presets":     None,
        "bc_dialog_rev":  0,
    }
    for k, v in bc_defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v
    if st.session_state["bc_overrides"] is None:
        st.session_state["bc_overrides"] = _bc_load_overrides()
    if st.session_state["bc_presets"] is None:
        st.session_state["bc_presets"] = _bc_load_presets()

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 1+2 — Upload & column mapping
    # ══════════════════════════════════════════════════════════════════════════
    if st.session_state["bc_inventory"].empty:
        uploaded = st.file_uploader("📂 Upload CSV", type=["csv"],
                                    help="Any CSV — Zoho export, Excel save-as-CSV, etc.")
        if uploaded is not None:
            try:
                st.session_state["bc_uploaded_df"]   = pd.read_csv(uploaded)
                st.session_state["bc_uploaded_name"] = uploaded.name
            except Exception as e:
                st.error(f"Could not read CSV: {e}"); return

        if st.session_state["bc_uploaded_df"] is None:
            st.info("Upload a CSV to get started — any column layout works.")
            return

        raw_df   = st.session_state["bc_uploaded_df"]
        csv_cols = list(raw_df.columns)
        none_opt = "(none — use default)"
        col_opts = [none_opt] + csv_cols

        st.subheader("🗂️ Map Columns")
        st.caption(
            f"**{st.session_state['bc_uploaded_name']}** — {len(raw_df)} rows, "
            f"{len(csv_cols)} columns. Pick the CSV column for each label field. "
            "If a column doesn't exist, leave it as '(none)' and set a default."
        )
        with st.expander("👁️ Preview CSV (first 5 rows)", expanded=False):
            st.dataframe(raw_df.head(5), use_container_width=True)

        st.divider()
        mapping = {}
        for (fk, label, default_val, input_type) in _BC_MAPPING_FIELDS:
            auto = _bc_auto_detect(fk, csv_cols)
            st.markdown(f"**{label}**")
            c1, c2 = st.columns([2, 2])
            with c1:
                idx = col_opts.index(auto) if auto and auto in col_opts else 0
                sel = st.selectbox(f"col_{fk}", col_opts, index=idx,
                                   key=f"bc_map_col_{fk}", label_visibility="collapsed")
                chosen = None if sel == none_opt else sel
            with c2:
                if chosen is None:
                    if input_type == "number":
                        dv = st.number_input(f"def_{fk}", min_value=1,
                                             value=int(default_val), step=1,
                                             key=f"bc_map_def_{fk}", label_visibility="collapsed")
                        default_used = str(int(dv))
                    else:
                        default_used = st.text_input(f"def_{fk}", value=default_val,
                                                     key=f"bc_map_def_{fk}",
                                                     placeholder=f"Default for {label}",
                                                     label_visibility="collapsed")
                else:
                    sample = raw_df[chosen].dropna().astype(str)
                    st.caption(f"Sample: `{sample.iloc[0] if not sample.empty else '—'}`")
                    default_used = default_val
            mapping[fk] = {"col": chosen, "default": default_used}

        st.divider()
        ca, cb = st.columns([2, 1])
        with ca:
            if st.button("✅ Apply Mapping & Generate Labels", type="primary", use_container_width=True):
                try:
                    st.session_state["bc_inventory"]  = _bc_apply_mapping(raw_df, mapping)
                    st.session_state["bc_editor_key"] += 1
                    st.rerun()
                except Exception as e:
                    st.error(f"Mapping error: {e}")
        with cb:
            if st.button("🔄 Upload Different File", use_container_width=True):
                st.session_state["bc_uploaded_df"]   = None
                st.session_state["bc_uploaded_name"] = ""
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 3 — Label editor
    # ══════════════════════════════════════════════════════════════════════════
    tb1, tb2, tb3 = st.columns([4, 2, 2])
    with tb1:
        if st.session_state["bc_uploaded_name"]:
            st.caption(f"📄 **{st.session_state['bc_uploaded_name']}**")
    with tb2:
        if st.button("⚙️ Layout Presets", use_container_width=True, key="bc_presets_btn"):
            st.session_state["bc_dialog_rev"] += 1
            _bc_presets_dialog()
    with tb3:
        if st.button("📂 Upload New CSV", use_container_width=True, key="bc_upload_new"):
            st.session_state["bc_inventory"]    = pd.DataFrame()
            st.session_state["bc_uploaded_df"]  = None
            st.session_state["bc_uploaded_name"] = ""
            st.session_state["bc_editor_key"]   += 1
            st.rerun()

    st.write("1. Check **Preview** to see a label. 2. Check **Select** + set **Quantity**. 3. Click Generate.")

    master = st.checkbox("☑️ Select / Unselect All", value=st.session_state["bc_master_sel"],
                         key="bc_master_chk")

    edited = st.data_editor(
        st.session_state["bc_inventory"],
        key=f"bc_editor_{st.session_state['bc_editor_key']}",
        num_rows="dynamic",
        column_config={
            "Select":         st.column_config.CheckboxColumn("Print?",     width="small",  default=False),
            "Preview":        st.column_config.CheckboxColumn("Preview",    width="small",  default=False),
            "Print Count":    st.column_config.NumberColumn("Qty",          width="small",  min_value=0, step=1, format="%d", default=1),
            "Item Name":      st.column_config.TextColumn("Item Name",      width="large",  default="New Item"),
            "Price":          st.column_config.TextColumn("Price",          width="small",  default="Rs.0 / pcs"),
            "Barcode Number": st.column_config.TextColumn("Barcode Number", width="medium", default=""),
        },
        hide_index=True, use_container_width=True, height=380,
    )

    needs_rerun = False
    if master != st.session_state["bc_master_sel"]:
        st.session_state["bc_master_sel"] = master
        st.session_state["bc_inventory"]  = edited.copy()
        st.session_state["bc_inventory"]["Select"] = master
        st.session_state["bc_editor_key"] += 1
        needs_rerun = True

    ac, _ = st.columns([1, 5])
    with ac:
        if st.button("➕ Add Row", key="bc_add_row"):
            st.session_state["bc_inventory"] = pd.concat(
                [edited.copy(), pd.DataFrame([{
                    "Select": False, "Preview": False,
                    "Item Name": "New Item", "Price": "Rs.0 / pcs",
                    "Barcode Number": "", "Print Count": 1,
                }])], ignore_index=True)
            st.session_state["bc_editor_key"] += 1
            needs_rerun = True

    # Previews
    previews = edited[edited["Preview"] == True]
    if not previews.empty:
        st.subheader("👁️ Previews")
        cols = st.columns(3)
        for i, (idx, row) in enumerate(previews.iterrows()):
            with cols[i % 3]:
                h1, h2 = st.columns([5, 1])
                with h1:
                    st.caption(f"**{row['Item Name']}**")
                with h2:
                    if st.button("❌", key=f"bc_close_{idx}"):
                        st.session_state["bc_inventory"] = edited.copy()
                        st.session_state["bc_inventory"].loc[idx, "Preview"] = False
                        st.session_state["bc_editor_key"] += 1
                        needs_rerun = True
                bkey = str(row["Barcode Number"]).strip()
                saved = st.session_state["bc_overrides"].get(bkey)
                _bc_show_pdf_preview(_bc_generate_pdf(pd.DataFrame([row]), single_preview=True, live_override=saved))
                st.caption("🎨 Custom" if saved else "⚙️ Auto")
                if st.button("🎛️ Customize", key=f"bc_cust_{idx}", use_container_width=True):
                    st.session_state["bc_dialog_rev"] += 1
                    _bc_customize_dialog(row)

    if needs_rerun:
        st.rerun()

    st.divider()
    if st.button("🖨️ Generate PDF Labels", type="primary", key="bc_gen_pdf"):
        to_print = edited[(edited["Select"] == True) & (edited["Print Count"] > 0)]
        if to_print.empty:
            st.warning("Select at least one item with Qty > 0.")
        else:
            with st.spinner("Generating PDF..."):
                buf = _bc_generate_pdf(to_print, overrides=st.session_state["bc_overrides"])
                total = to_print["Print Count"].sum()
            st.success(f"✅ {total} stickers generated!")
            st.download_button("⬇️ Download Barcodes PDF", data=buf,
                               file_name="maharani_barcodes.pdf", mime="application/pdf",
                               key="bc_dl_btn")


@st.dialog("⚙️ Barcode Label Layout Presets", width="large")
def _bc_presets_dialog():
    p   = st.session_state["bc_presets"]
    rev = st.session_state["bc_dialog_rev"]
    st.caption("Items without a saved per-barcode override use one of these presets, chosen by name length.")
    thr = st.slider("Name-length cutoff", 10, 60, p["threshold"], step=1, key=f"bc_thr_{rev}",
                    help="Names ≤ this length → Short preset; longer → Long preset.")
    sc, lc = st.columns(2)
    with sc:
        st.markdown("###### Short Names")
        sv = {f: st.slider(f, *((6.0,14.0) if "size" in f and "bar" not in f else
                                (5.0,12.0) if f=="price_size" else
                                (4.0,10.0) if f=="barcode_text_size" else
                                (0.15,0.40) if f=="bar_width" else
                                (5.0,12.0) if f=="bar_height" else
                                _BC_Y_RANGE),
                           value=p["short"][f],
                           step=(0.5 if "size" in f or "height" in f else 0.01 if "width" in f else 0.25),
                           key=f"bc_sp_{f}_{rev}") for f in p["short"]}
    with lc:
        st.markdown("###### Long Names")
        lv = {f: st.slider(f, *((6.0,14.0) if "size" in f and "bar" not in f else
                                (5.0,12.0) if f=="price_size" else
                                (4.0,10.0) if f=="barcode_text_size" else
                                (0.15,0.40) if f=="bar_width" else
                                (5.0,12.0) if f=="bar_height" else
                                _BC_Y_RANGE),
                           value=p["long"][f],
                           step=(0.5 if "size" in f or "height" in f else 0.01 if "width" in f else 0.25),
                           key=f"bc_lp_{f}_{rev}") for f in p["long"]}

    st.divider()
    s1, s2, s3 = st.columns(3)
    with s1:
        if st.button("💾 Save Presets", type="primary", use_container_width=True, key=f"bc_save_p_{rev}"):
            st.session_state["bc_presets"] = {"threshold": thr, "short": sv, "long": lv}
            _bc_save_presets(st.session_state["bc_presets"])
            st.toast("Presets saved"); st.rerun()
    with s2:
        def _bc_reset_p(r=rev):
            st.session_state["bc_presets"] = {"threshold": _BC_DEFAULT_THRESHOLD,
                                               "short": dict(_BC_SHORT_PRESET),
                                               "long":  dict(_BC_LONG_PRESET)}
            _bc_save_presets(st.session_state["bc_presets"])
        st.button("↺ Factory Defaults", use_container_width=True, on_click=_bc_reset_p, key=f"bc_rst_p_{rev}")
    with s3:
        if st.button("✖️ Close", use_container_width=True, key=f"bc_cls_p_{rev}"):
            st.rerun()


# ════════════════════════════════════════════════════════════════════════════════
# TAB 1 — STANDARD ITEMS
# ════════════════════════════════════════════════════════════════════════════════
def tab_standard_items(auth_ok: bool, dry_run: bool):
    st.subheader("Generate & Push Base Item Variations")

    # ── Build form ──
    with st.form("item_form", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            base_name  = st.text_input("Base Item Name", placeholder="e.g., Stone Lotus")
            attributes = st.text_area("Variants (comma separated)", placeholder="Red, Blue, Green")
        with c2:
            s_price = st.number_input("Selling Price (₹)", min_value=0.0, step=1.0)
            p_price = st.number_input("Purchase Price (₹)", min_value=0.0, step=1.0)
        with c3:
            unit          = st.text_input("Unit", value="pcs")
            vendor        = st.text_input("Preferred Vendor")
            hsn           = st.text_input("HSN/SAC", placeholder="e.g. 7117 (optional for GST)")
            reorder_point = st.number_input("Reorder Point", min_value=0, value=48, step=1,
                                            help="Zoho will alert when stock falls below this.")

        if st.form_submit_button("➕ Add Variations to List"):
            if base_name and attributes:
                count = 0
                for attr in [a.strip() for a in attributes.split(",") if a.strip()]:
                    st.session_state["items_list"].append({
                        "Item Name":          f"{base_name} {attr}",
                        "SKU":                _gen_sku(),
                        "Unit":               unit,
                        "Selling Price (₹)":  s_price,
                        "Purchase Price (₹)": p_price,
                        "Product Type":       "goods",
                        "Item Type":          "inventory",
                        "HSN/SAC":            hsn,
                        "Sales Description":  "",
                        "Sales Account":      "Sales",
                        "Purchase Account":   "Cost of Goods Sold",
                        "Inventory Account":  "Inventory Asset",
                        "Preferred Vendor":   vendor,
                        "Reorder Level":      reorder_point,
                    })
                    count += 1
                st.success(f"✅ {count} variation(s) added.")
            else:
                st.warning("Enter a base name and at least one variant.")

    if not st.session_state["items_list"]:
        return

    st.divider()
    st.write("### Review & Edit Before Push")
    edited_df = st.data_editor(
        pd.DataFrame(st.session_state["items_list"]),
        key="tbl_items",
        num_rows="dynamic",
        use_container_width=True,
    )

    ba, bb, bc = st.columns([2, 2, 2])
    with ba:
        check_btn = st.button(
            "🔍 Check Zoho (existence)",
            disabled=not auth_ok,
            help="Checks each item name against Zoho before you push.",
        )
    with bb:
        st.download_button(
            "📥 Download CSV",
            edited_df.to_csv(index=False).encode("utf-8"),
            "items.csv", "text/csv",
        )
    with bc:
        if st.button("🗑️ Clear Items List"):
            st.session_state["items_list"]  = []
            st.session_state["check_items"] = None
            st.rerun()

    if check_btn:
        _check_items(edited_df)

    # ── Check results & push buttons ──
    if st.session_state["check_items"] is not None:
        checks  = st.session_state["check_items"]
        new_c   = sum(1 for r in checks if "New"    in r["status"])
        exist_c = sum(1 for r in checks if "Exists" in r["status"])
        st.info(f"🟢 **{new_c} new** &nbsp;|&nbsp; 🟡 **{exist_c} already in Zoho**")
        st.dataframe(pd.DataFrame(checks), use_container_width=True, hide_index=True)

        pa, pb = st.columns(2)
        with pa:
            if st.button(
                f"🚀 Push {new_c} New Item(s) to Zoho",
                disabled=not auth_ok or new_c == 0,
                type="primary",
            ):
                _push_items(edited_df, overwrite=False, dry_run=dry_run)

        with pb:
            if exist_c > 0 and st.button(
                f"♻️ Overwrite {exist_c} Existing Item(s)",
                disabled=not auth_ok,
                help="Calls PUT /items — updates in place, nothing is deleted.",
            ):
                _push_items(edited_df, overwrite=True, dry_run=dry_run)


def _check_items(df: pd.DataFrame):
    try:
        token   = get_token()
        rows    = df.to_dict("records")
        results = []
        prog    = st.progress(0, "Checking existence in Zoho…")
        for i, row in enumerate(rows):
            name = str(row.get("Item Name", "")).strip()
            if not name:
                continue
            item_id, _ = find_item(token, name)
            if item_id:
                st.session_state["item_id_map"][name] = item_id
            results.append({
                "name":    name,
                "status":  "🟢 New" if not item_id else "🟡 Exists",
                "item_id": item_id or "",
            })
            prog.progress((i + 1) / max(len(rows), 1), f"Checked: {name}")
        prog.empty()
        st.session_state["check_items"] = results
    except Exception as exc:
        st.error(str(exc))


def _push_items(df: pd.DataFrame, overwrite: bool, dry_run: bool):
    try:
        token = get_token()
        rows  = df.to_dict("records")
        prog  = st.progress(0, "Pushing items…")
        for i, row in enumerate(rows):
            name = str(row.get("Item Name", "")).strip()
            if not name:
                continue
            payload = build_item_payload(row)
            item_id, _ = find_item(token, name)

            if item_id:
                if overwrite:
                    if dry_run:
                        _log(name, "UPDATE", "🔬 Dry Run", item_id, "Would PUT /items")
                    else:
                        resp = update_item(token, item_id, payload)
                        if resp.get("code") == 0:
                            _log(name, "UPDATE", "✅ Updated", item_id)
                        else:
                            _log(name, "UPDATE", "❌ Error", item_id, str(resp.get("message", resp)))
                else:
                    _log(name, "SKIP", "⏭️ Skipped", item_id, "Already exists — use Overwrite to update")
            else:
                if dry_run:
                    _log(name, "CREATE", "🔬 Dry Run", "", "Would POST /items")
                else:
                    resp = create_item(token, payload)
                    if resp.get("code") == 0:
                        new_id = resp.get("item", {}).get("item_id", "")
                        st.session_state["item_id_map"][name] = new_id
                        _log(name, "CREATE", "✅ Created", new_id)
                    else:
                        _log(name, "CREATE", "❌ Error", "", str(resp.get("message", resp)))

            prog.progress((i + 1) / max(len(rows), 1))

        prog.empty()
        st.session_state["check_items"] = None
        st.success("Push complete — check the Push Log tab for details.")
        st.rerun()
    except Exception as exc:
        st.error(str(exc))


# ════════════════════════════════════════════════════════════════════════════════
# TAB 2 — COMPOSITE PACKS
# ════════════════════════════════════════════════════════════════════════════════
def tab_composite_items(auth_ok: bool, dry_run: bool):
    st.subheader("Create Composite Packs")

    # ── Direct composite CSV loader ───────────────────────────────────────────
    # NOTE: parsed on every upload event (not on button click) to avoid
    # Streamlit's file-uploader-loses-reference-on-rerun bug.
    with st.expander("📂 Load composites from existing CSV",
                     expanded=not st.session_state["composites_list"]):
        comp_csv_upload = st.file_uploader(
            "Upload composites.csv — columns needed: "
            "'Composite Item Name', 'Mapped Item Name', 'Mapped Quantity'",
            type="csv", key="direct_comp_upf",
        )

        if comp_csv_upload is not None:
            # Parse immediately while the file reference is valid
            try:
                df_in = pd.read_csv(comp_csv_upload)

                # Rename "Name" → "Composite Item Name" if needed
                if "Composite Item Name" not in df_in.columns and "Name" in df_in.columns:
                    df_in = df_in.rename(columns={"Name": "Composite Item Name"})

                # Normalise price columns (handles both "26.0" and "INR 26.00")
                for src_col, dst_col in [
                    ("Selling Price",   "Selling Price (₹)"),
                    ("Purchase Price",  "Purchase Price (₹)"),
                ]:
                    if src_col in df_in.columns and dst_col not in df_in.columns:
                        df_in[dst_col] = (
                            df_in[src_col].astype(str)
                            .apply(lambda x: re.sub(r"[^\d.]", "", x))
                            .apply(lambda x: float(x) if x else 0.0)
                        )
                    elif dst_col in df_in.columns:
                        df_in[dst_col] = (
                            df_in[dst_col].astype(str)
                            .apply(lambda x: re.sub(r"[^\d.]", "", x))
                            .apply(lambda x: float(x) if x else 0.0)
                        )

                # Fill missing columns with sensible defaults
                for col in COMP_COLS:
                    if col not in df_in.columns:
                        df_in[col] = 1 if col == "Mapped Quantity" else ""

                parsed_rows = df_in[COMP_COLS].to_dict("records")

                # Show preview so user can verify before committing
                st.write(f"**{len(parsed_rows)} row(s) detected — preview:**")
                st.dataframe(df_in[COMP_COLS].head(5), use_container_width=True, hide_index=True)

                if st.button("⬆️ Confirm & load into table", type="primary"):
                    st.session_state["composites_list"] = parsed_rows
                    st.success(f"✅ {len(parsed_rows)} row(s) loaded.")
                    st.rerun()

            except Exception as exc:
                st.error(f"Could not read CSV: {exc}")

    st.divider()

    # ── Existing Zoho Item Search (feeds the generator below as a source) ────────
    with st.expander("🔗 Existing Zoho Item Search", expanded=False):
        if not auth_ok:
            st.warning("⚠️ Connect Zoho credentials first (sidebar) to use this feature.")
        else:
            st.caption(
                "Search Zoho for existing base items and tick the ones you want. "
                "Then select **Existing Zoho Item** below to feed them into the composite generator."
            )

            # ── Search bar ────────────────────────────────────────────────────
            sc1, sc2 = st.columns([5, 1])
            with sc1:
                czf_query_input = st.text_input(
                    "Search item name (min 2 chars)",
                    key="czf_query_input",
                    placeholder="e.g. moti pearl, kundan, crystal...",
                )
            with sc2:
                st.write("")
                st.write("")
                czf_search_btn = st.button(
                    "🔍 Search",
                    key="czf_search_btn",
                    disabled=len(czf_query_input.strip()) < 2,
                    use_container_width=True,
                )

            if czf_search_btn and len(czf_query_input.strip()) >= 2:
                try:
                    _call_guard()
                    _tok = get_token()
                    _resp = requests.get(
                        f"{API_BASE}/items",
                        params={
                            "organization_id": ORG_ID,
                            "search_text":     czf_query_input.strip(),
                            "per_page":        25,
                            "filter_by":       "Status.Active",
                        },
                        headers=_hdrs(_tok), timeout=15,
                    )
                    _tick()
                    _data = _resp.json()
                    _raise_if_auth_error(_data, "GET /items (search)")
                    st.session_state["czf_results"] = _data.get("items", [])
                    st.session_state["czf_query"]   = czf_query_input.strip()
                    # Keep existing selections that are still in the new results
                    prev_ids = {r["item_id"] for r in st.session_state["czf_selected"]}
                    st.session_state["czf_selected"] = [
                        r for r in st.session_state["czf_results"]
                        if r["item_id"] in prev_ids
                    ]
                    if not st.session_state["czf_results"]:
                        st.info(f"No active items found for '{czf_query_input}'. Try a different search.")
                except Exception as _e:
                    st.error(f"Search failed: {_e}")

            # ── Checkbox results ──────────────────────────────────────────────
            czf_results = st.session_state["czf_results"]
            if czf_results:
                _q = st.session_state["czf_query"]
                st.caption(
                    f"🔎 **{len(czf_results)} result(s)** for `{_q}`"
                    + ("  ·  showing first 25" if len(czf_results) == 25 else "")
                )
                _selected_ids = {r["item_id"] for r in st.session_state["czf_selected"]}
                _new_selected = []
                for _r in czf_results:
                    _label = (
                        f"**{_r['name']}**  ·  "
                        f"SKU: `{_r.get('sku') or '—'}`  ·  "
                        f"₹{_r.get('rate', 0)}"
                    )
                    _checked = st.checkbox(
                        _label,
                        value=_r["item_id"] in _selected_ids,
                        key=f"czf_cb_{_r['item_id']}",
                    )
                    if _checked:
                        _new_selected.append(_r)
                st.session_state["czf_selected"] = _new_selected

                if _new_selected:
                    st.success(
                        f"✅ **{len(_new_selected)} item(s) selected** — "
                        "choose *Existing Zoho Item* below to generate composite rows."
                    )

    st.divider()
    # ── Source for base items (used by the generator form below) ─────────────
    source = st.radio(
        "Base items source:",
        ["Current Session (Tab 1)", "Upload Items CSV", "Existing Zoho Item"],
        horizontal=True, key="comp_src",
    )
    source_df = pd.DataFrame()
    if source == "Current Session (Tab 1)":
        source_df = pd.DataFrame(st.session_state["items_list"])
    elif source == "Upload Items CSV":
        upf = st.file_uploader("Upload Items CSV (must have 'Item Name' column)", type="csv", key="comp_upf")
        if upf:
            source_df = pd.read_csv(upf)
            # Normalize price column from Zoho export ("INR 35.00" → 35.0)
            for price_col in ("Selling Price", "Selling Price (₹)"):
                if price_col in source_df.columns:
                    source_df["Selling Price (₹)"] = (
                        source_df[price_col].astype(str)
                        .apply(lambda x: re.sub(r"[^\d.]", "", x))
                        .apply(lambda x: float(x) if x else 0.0)
                    )
    else:  # Existing Zoho Item
        czf_sel_list = st.session_state["czf_selected"]
        if not czf_sel_list:
            st.info(
                "No Zoho items selected yet. "
                "Open the **🔗 Existing Zoho Item Search** expander above, "
                "search, and tick the base items you want to pack."
            )
        else:
            # Build source_df so the generator form below works unchanged
            source_df = pd.DataFrame([
                {
                    "Item Name":        r["name"],
                    "SKU":              r.get("sku", "") or "",
                    "Selling Price (₹)": float(r.get("rate", 0)),
                }
                for r in czf_sel_list
            ])
            # Pre-populate item_id_map → _resolve_item_id finds IDs instantly (0 extra API calls)
            for r in czf_sel_list:
                st.session_state["item_id_map"][r["name"]] = r["item_id"]
            st.caption(
                f"Using **{len(czf_sel_list)} Zoho item(s)**: "
                + ", ".join(f"`{r['name']}`" for r in czf_sel_list)
            )

    # ── Generator form (only shown when a base-items source is available) ────────
    # If composites were already loaded via the CSV expander above, we skip
    # straight to the table.  If nothing is loaded at all, we show the hint.
    has_source = not source_df.empty and "Item Name" in source_df.columns

    if has_source:
        selected_bases = st.multiselect(
            "Select base items to pack:",
            source_df["Item Name"].unique().tolist(),
        )

        with st.form("comp_builder", clear_on_submit=True):
            cc1, cc2, cc3 = st.columns(3)
            with cc1:
                pack_types = st.text_input(
                    "Pack Types (suffix, comma separated)",
                    value="pack 6, pack 12",
                    help="The number inside each suffix becomes Mapped Quantity.",
                )
            with cc2:
                comp_s = st.number_input("Selling Price per Pack (₹)", min_value=0.0, step=1.0)
                comp_p = st.number_input("Purchase Price per Pack (₹)", min_value=0.0, step=1.0)
            with cc3:
                comp_unit = st.text_input("Unit", value="pack size")

            if st.form_submit_button("➕ Generate Composite Rows"):
                if not selected_bases or not pack_types:
                    st.warning("Select at least one base item and enter pack types.")
                else:
                    # Build lookup of existing names so we overwrite instead of duplicate
                    existing = {r["Composite Item Name"]: i
                                for i, r in enumerate(st.session_state["composites_list"])}
                    added = updated = 0
                    for b_name in selected_bases:
                        b_row = source_df[source_df["Item Name"] == b_name].iloc[0]
                        b_sku = str(b_row.get("SKU", "")).strip()
                        for pt in [p.strip() for p in pack_types.split(",") if p.strip()]:
                            qty_m = re.search(r"\d+", pt)
                            qty   = int(qty_m.group()) if qty_m else 1
                            comp_name = f"{b_name} {pt}"
                            new_row = {
                                "Composite Item Name": comp_name,
                                "SKU":                 _gen_sku(),
                                "Unit":                comp_unit,
                                "Selling Price (₹)":   comp_s,
                                "Purchase Price (₹)":  comp_p,
                                "Mapped Item Name":    b_name,
                                "Mapped Item SKU":     b_sku,
                                "Mapped Quantity":     qty,
                                "Combo Type":          "Kit",
                            }
                            if comp_name in existing:
                                # Overwrite existing row (keep original SKU)
                                idx = existing[comp_name]
                                new_row["SKU"] = st.session_state["composites_list"][idx]["SKU"]
                                st.session_state["composites_list"][idx] = new_row
                                updated += 1
                            else:
                                st.session_state["composites_list"].append(new_row)
                                existing[comp_name] = len(st.session_state["composites_list"]) - 1
                                added += 1
                    msg = []
                    if added:   msg.append(f"✅ {added} added")
                    if updated: msg.append(f"♻️ {updated} updated (duplicate names overwritten)")
                    st.success(" · ".join(msg))

    elif not st.session_state["composites_list"]:
        # No generator source AND nothing loaded from CSV — nothing to show
        st.info("No items available. Add items in Tab 1, upload a CSV above, or load composites via the CSV expander.")
        return

    st.divider()
    st.write("### Review & Edit Before Push")
    edited_comp = st.data_editor(
        pd.DataFrame(st.session_state["composites_list"]),
        key="tbl_comp",
        num_rows="dynamic",
        use_container_width=True,
    )

    ca, cb, cc = st.columns([2, 2, 2])
    with ca:
        check_comp_btn = st.button("🔍 Check Zoho (composites)", disabled=not auth_ok)
    with cb:
        st.download_button(
            "📥 Download CSV",
            edited_comp.to_csv(index=False).encode("utf-8"),
            "composites.csv", "text/csv",
        )
    with cc:
        if st.button("🗑️ Clear Composites List"):
            st.session_state["composites_list"] = []
            st.session_state["check_comps"]     = None
            st.rerun()

    if check_comp_btn:
        _check_composites(edited_comp)

    if st.session_state["check_comps"] is not None:
        checks  = st.session_state["check_comps"]
        new_c   = sum(1 for r in checks if "New"    in r["status"])
        exist_c = sum(1 for r in checks if "Exists" in r["status"])
        st.info(f"🟢 **{new_c} new** &nbsp;|&nbsp; 🟡 **{exist_c} already in Zoho**")
        st.dataframe(pd.DataFrame(checks), use_container_width=True, hide_index=True)

        pa, pb = st.columns(2)
        with pa:
            if st.button(
                f"🚀 Push {new_c} New Composite(s) to Zoho",
                disabled=not auth_ok or new_c == 0,
                type="primary",
            ):
                _push_composites(edited_comp, overwrite=False, dry_run=dry_run)
        with pb:
            if exist_c > 0 and st.button(
                f"♻️ Overwrite {exist_c} Existing Composite(s)",
                disabled=not auth_ok,
                help="Calls PUT /compositeitems — no deletion.",
            ):
                _push_composites(edited_comp, overwrite=True, dry_run=dry_run)


def _check_composites(df: pd.DataFrame):
    try:
        token   = get_token()
        rows    = df.to_dict("records")
        results = []
        prog    = st.progress(0, "Checking composites in Zoho…")
        for i, row in enumerate(rows):
            name = str(row.get("Composite Item Name", "")).strip()
            if not name:
                continue
            comp_id, _ = find_composite(token, name)
            results.append({
                "name":    name,
                "status":  "🟢 New" if not comp_id else "🟡 Exists",
                "comp_id": comp_id or "",
            })
            prog.progress((i + 1) / max(len(rows), 1), f"Checked: {name}")
        prog.empty()
        st.session_state["check_comps"] = results
    except Exception as exc:
        st.error(str(exc))


def _push_composites(df: pd.DataFrame, overwrite: bool, dry_run: bool):
    try:
        token = get_token()
        rows  = df.to_dict("records")
        prog  = st.progress(0, "Pushing composites…")
        for i, row in enumerate(rows):
            name = str(row.get("Composite Item Name", "")).strip()
            if not name:
                continue

            # Resolve base item's Zoho item_id
            base_item_id = _resolve_item_id(
                token,
                str(row.get("Mapped Item Name", "")),
                str(row.get("Mapped Item SKU", "")),
            )
            if not base_item_id:
                _log(name, "CREATE", "❌ Error", "",
                     f"Base item not found in Zoho: '{row.get('Mapped Item Name')}' "
                     f"(SKU: {row.get('Mapped Item SKU')}). Push base items first.")
                prog.progress((i + 1) / max(len(rows), 1))
                continue

            payload = build_composite_payload(row, base_item_id)
            comp_id, _ = find_composite(token, name)

            if comp_id:
                if overwrite:
                    if dry_run:
                        _log(name, "UPDATE", "🔬 Dry Run", comp_id, "Would PUT /compositeitems")
                    else:
                        resp = update_composite(token, comp_id, payload)
                        if resp.get("code") == 0:
                            _log(name, "UPDATE", "✅ Updated", comp_id)
                        else:
                            _log(name, "UPDATE", "❌ Error", comp_id, str(resp.get("message", resp)))
                else:
                    _log(name, "SKIP", "⏭️ Skipped", comp_id, "Already exists")
            else:
                if dry_run:
                    _log(name, "CREATE", "🔬 Dry Run", "", "Would POST /compositeitems")
                else:
                    resp = create_composite(token, payload)
                    if resp.get("code") == 0:
                        new_id = resp.get("composite_item", {}).get("composite_item_id", "")
                        _log(name, "CREATE", "✅ Created", new_id)
                    else:
                        _log(name, "CREATE", "❌ Error", "", str(resp.get("message", resp)))

            prog.progress((i + 1) / max(len(rows), 1))

        prog.empty()
        st.session_state["check_comps"] = None
        st.success("Push complete — check the Push Log tab.")
        st.rerun()
    except Exception as exc:
        st.error(str(exc))


# ════════════════════════════════════════════════════════════════════════════════
# TAB 3 — PUSH LOG
# ════════════════════════════════════════════════════════════════════════════════
def tab_push_log():
    st.subheader("Push Log")
    if not st.session_state["push_log"]:
        st.info("Nothing pushed yet. Log appears here after any Zoho operation.")
        return

    col1, col2 = st.columns([1, 5])
    with col1:
        if st.button("🗑️ Clear Log"):
            st.session_state["push_log"] = []
            st.rerun()
    with col2:
        log_df = pd.DataFrame(st.session_state["push_log"])
        st.download_button(
            "📥 Download Log CSV",
            log_df.to_csv(index=False).encode("utf-8"),
            f"push_log_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
            "text/csv",
        )

    _show_log()

    # Summary counts
    log_df = pd.DataFrame(st.session_state["push_log"])
    st.divider()
    sc = st.columns(5)
    for col, label in zip(sc, ["✅ Created", "✅ Updated", "⏭️ Skipped", "❌ Error", "🔬 Dry Run"]):
        col.metric(label, int((log_df["Status"] == label).sum()))



# ════════════════════════════════════════════════════════════════════════════════
# TAB 4 — LABELS & SHIPPING
# ════════════════════════════════════════════════════════════════════════════════

# ── Label helpers (ported from label_app.py) ──────────────────────────────────
def _lbl_s(v) -> str:
    return str(v).strip() if v is not None else ""


def _lbl_wrap(text: str, max_chars: int) -> list:
    if not text:
        return []
    words, lines, cur = str(text).split(), [], ""
    for w in words:
        cand = (cur + " " + w) if cur else w
        if len(cand) <= max_chars:
            cur = cand
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def _lbl_order_to_row(o: dict) -> dict:
    addr  = o.get("shipping_address") or {}
    st1   = _lbl_s(addr.get("address") or addr.get("street1"))
    st2   = _lbl_s(addr.get("street2"))
    full  = " ".join(filter(None, [st1, st2])).strip()
    cs    = ", ".join(filter(None, [_lbl_s(addr.get("city")), _lbl_s(addr.get("state"))]))
    phone = _lbl_s(addr.get("phone") or o.get("phone") or o.get("contact_phone"))
    name  = _lbl_s(addr.get("attention") or o.get("customer_name"))
    # Look up stored courier preference by phone (empty if unknown)
    pref    = _db_get_pref(phone)
    courier = pref["courier"] if pref else ""
    return {
        "✓":          True,
        "Date":       _lbl_s(o.get("_fetch_date") or o.get("date")),
        "Order #":    _lbl_s(o.get("salesorder_number")),
        "Name":       name,
        "Address":    full,
        "City/State": cs,
        "Pincode":    _lbl_s(addr.get("zip")),
        "Phone":      phone,
        "Courier":    courier,
        "Amount":     f"₹{float(o.get('total') or 0):,.0f}",
    }


def _lbl_draw_label(c, x: float, y: float, row: dict, fs: int = 8):
    PAD     = 4 * mm
    LS_TO   = (fs + 1.5) * 0.42 * mm
    LS_FROM = max(3.5 * mm, fs * 0.42 * mm)
    MC      = max(20, int(40 * 8 / max(fs, 6)))

    c.setStrokeColor(colors.black)
    c.setLineWidth(1)
    c.rect(x, y, _LBL_W, _LBL_H)

    div_y = y + _LBL_H * 0.40
    c.setLineWidth(0.5)
    c.line(x, div_y, x + _LBL_W, div_y)

    # ── Courier name — centered on the dividing line ──────────────────────────
    courier_code = (_lbl_s(row.get("Courier")) or "").upper()
    if courier_code:
        _cn_fs = 9
        c.setFont("Helvetica-Bold", _cn_fs)
        _cn_w = bc_stringWidth(courier_code, "Helvetica-Bold", _cn_fs)
        _cn_x = x + (_LBL_W - _cn_w) / 2
        _cn_y = div_y - 3.5 * mm
        # white background pill so text sits cleanly on the line
        c.setFillColor(colors.white)
        c.rect(_cn_x - 2 * mm, _cn_y - 1 * mm, _cn_w + 4 * mm, _cn_fs * 0.45 * mm + 3 * mm, fill=1, stroke=0)
        c.setFillColor(colors.black)
        c.drawString(_cn_x, _cn_y, courier_code)

    cy = y + _LBL_H - 8 * mm
    # ── Courier code — top-right corner (small badge) ────────────────────────
    _badge_fs    = 8
    c.setFont("Helvetica", _badge_fs)
    _bw = bc_stringWidth(courier_code, "Helvetica", _badge_fs)
    c.drawString(x + _LBL_W - PAD - _bw, cy, courier_code)
    # ── To label ─────────────────────────────────────────────────────────────
    c.setFont("Helvetica-Bold", fs + 2)
    c.drawString(x + PAD, cy, "To,")
    cy -= LS_TO + 1 * mm

    c.setFont("Helvetica-Bold", fs + 1)
    c.drawString(x + PAD, cy, _lbl_s(row.get("Name")))
    cy -= LS_TO

    c.setFont("Helvetica-Bold", fs)
    for field in ["Address", "City/State", "Pincode", "Phone"]:
        val = _lbl_s(row.get(field))
        if not val:
            continue
        for line in _lbl_wrap(val, MC):
            if cy > div_y + 3 * mm:
                c.drawString(x + PAD, cy, line)
                cy -= LS_TO
            else:
                break

    fs_from = max(6, fs - 1)
    c.setFont("Helvetica-Bold", fs_from)
    fy = div_y - 5 * mm
    for line in LBL_ALL_FROM:
        c.drawString(x + 18 * mm, fy, line)
        fy -= LS_FROM


def _lbl_generate_pdf(rows: list, fs: int = 8) -> bytes:
    buf = BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    for i, row in enumerate(rows):
        _lbl_draw_label(c, *_LBL_POSITIONS[i % 4], row, fs)
        if i % 4 == 3 and i < len(rows) - 1:
            c.showPage()
    c.save()
    buf.seek(0)
    return buf.read()


def _lbl_preview_html(row: dict, fs: int = 8) -> str:
    courier_code = (_lbl_s(row.get("Courier")) or "").upper()
    to_lines = "<br>".join(filter(None, [
        f"<strong>{_lbl_s(row.get('Name'))}</strong>",
        _lbl_s(row.get("Address")),
        _lbl_s(row.get("City/State")),
        _lbl_s(row.get("Pincode")),
        _lbl_s(row.get("Phone")),
    ]))
    from_block = "<br>".join(LBL_ALL_FROM)
    px = fs + 2
    px_from = max(8, fs)
    return f"""
<div style="border:2px solid #333;width:390px;height:270px;
  font-family:'Courier New',monospace;background:white;
  display:flex;flex-direction:column;border-radius:4px;
  overflow:hidden;box-shadow:0 2px 10px rgba(0,0,0,.18);">
  <div style="flex:0 0 58%;padding:12px 14px 6px 14px;
    border-bottom:1px solid #666;font-size:{px}px;line-height:1.6;overflow:hidden;
    position:relative;">
    <span style="color:#555">To,</span><br>{to_lines}
    <span style="position:absolute;top:10px;right:12px;font-size:{px+4}px;
      font-weight:bold;color:#111;">{courier_code}</span>
  </div>
  <div style="flex:0 0 42%;padding:8px 14px 6px 50px;
    font-size:{px_from}px;line-height:1.5;color:#444;overflow:hidden;">
    {from_block}
  </div>
</div>
<p style="font-size:11px;color:#999;margin-top:5px;">
  Order: {row.get('Order #', '—')} &nbsp;|&nbsp; Font: {fs}pt &nbsp;|&nbsp; Courier: <strong>{courier_code}</strong>
</p>"""


def _extract_line_items(order_dict: dict) -> list:
    """Extract shippable line_items from any order dict (list or detail response)."""
    return [
        {
            "so_line_item_id": li.get("line_item_id"),
            "quantity":        float(li.get("quantity") or 0),
        }
        for li in order_dict.get("line_items", [])
        if float(li.get("quantity") or 0) > 0
    ]


def _mark_orders_shipped(
    order_ids: list,
    order_nums: list,
    carrier: str,
    tracking_number: str,
    shipping_charge: float,
    dispatch_date: str,
    pkg_notes: str,
    dry_run: bool,
    order_list_data: dict = None,
):
    """Create package + shipment for each selected order via Zoho API.

    Optimised flow:
    1. Use pre-fetched list data for line_items when available (skips detail fetch).
    2. Try create_package directly — handle 36012 (already exists) without detail fetch.
    3. Only fall back to get_salesorder_detail when absolutely needed.
    """
    order_list_data = order_list_data or {}
    prog  = st.progress(0, "Marking orders as shipped…")
    total = max(len(order_ids), 1)
    try:
        token = get_token()
        for idx, (oid, onum) in enumerate(zip(order_ids, order_nums)):
            try:
                if dry_run:
                    _log(onum, "SHIP", "\U0001f52c Dry Run", "",
                         f"Would ship via {carrier or 'manual'} | "
                         f"Track: {tracking_number or '—'} | "
                         f"Date: {dispatch_date} | Charge: ₹{shipping_charge:.0f}")
                    prog.progress((idx + 1) / total)
                    continue

                # Fast path: use list data if available (avoids detail fetch)
                list_order  = order_list_data.get(oid, {})
                list_status = list_order.get("status", "")
                line_items  = _extract_line_items(list_order)
                detail_fetched = False
                detail = {}

                # Skip check using list status (no API call needed)
                if list_status in ("fulfilled", "shipped"):
                    _log(onum, "SHIP", "⏭️ Skipped", oid, f"Already {list_status}.")
                    prog.progress((idx + 1) / total)
                    continue

                # Fetch detail only if line_items missing from list data
                if not line_items:
                    detail = get_salesorder_detail(token, oid)
                    detail_fetched = True
                    order_status = detail.get("status", "")
                    if order_status in ("fulfilled", "shipped") or detail.get("is_manually_fulfilled"):
                        _log(onum, "SHIP", "⏭️ Skipped", oid, f"Already {order_status}.")
                        prog.progress((idx + 1) / total)
                        continue
                    line_items = _extract_line_items(detail)

                if not line_items:
                    _log(onum, "SHIP", "⏭️ Skipped", "", "No shippable quantities.")
                    prog.progress((idx + 1) / total)
                    continue

                # Try create_package directly
                pkg_resp = create_package(
                    token, oid, line_items,
                    pkg_date=dispatch_date,
                    notes=pkg_notes,
                )
                if pkg_resp.get("code") == 0:
                    pkg_id = (pkg_resp.get("package") or {}).get("package_id", "")
                    _log(onum, "SHIP", "✅ Package Created", pkg_id)
                elif pkg_resp.get("code") == 36012 or "already" in str(pkg_resp.get("message", "")).lower():
                    # Package already exists — try to get pkg_id from response first
                    pkg_id = str((pkg_resp.get("package") or {}).get("package_id", ""))
                    if not pkg_id:
                        if not detail_fetched:
                            detail = get_salesorder_detail(token, oid)
                            detail_fetched = True
                        detail_pkgs = detail.get("packages", [])
                        pkg_id = detail_pkgs[0].get("package_id", "") if detail_pkgs else ""
                    _log(onum, "SHIP", "ℹ️ Reusing Package", pkg_id, "Package already existed.")
                else:
                    _log(onum, "SHIP", "❌ Error", "", f"Package: {pkg_resp.get('message')}")
                    prog.progress((idx + 1) / total)
                    continue

                if not pkg_id:
                    _log(onum, "SHIP", "❌ Error", "", "No package_id found.")
                    prog.progress((idx + 1) / total)
                    continue

                shp_resp = create_shipment(
                    token,
                    salesorder_id=oid,
                    package_id=pkg_id,
                    carrier=carrier,
                    tracking_number=tracking_number,
                    shipping_charge=shipping_charge,
                    ship_date=dispatch_date,
                    notes=pkg_notes,
                )
                if shp_resp.get("code") == 0:
                    _log(onum, "SHIP", "✅ Shipped", pkg_id,
                         f"{carrier or 'manual'} | ₹{shipping_charge:.0f} | {dispatch_date}")
                else:
                    _log(onum, "SHIP", "❌ Error", pkg_id,
                         f"Shipment: {shp_resp.get('message')}")
            except Exception as row_exc:
                _log(onum, "SHIP", "❌ Error", "", str(row_exc))
            prog.progress((idx + 1) / total)

        prog.empty()
        st.success("Done — check the Push Log tab.")
        st.rerun()
    except Exception as exc:
        st.error(str(exc))



def _mark_orders_delivered(
    order_ids: list,
    order_nums: list,
    carrier: str,
    tracking_number: str,
    shipping_charge: float,
    dispatch_date: str,
    pkg_notes: str,
    dry_run: bool,
):
    """Create package + shipment (if needed) then mark as delivered for each order."""
    prog  = st.progress(0, "Marking orders as delivered…")
    total = max(len(order_ids), 1)
    try:
        token = get_token()
        for idx, (oid, onum) in enumerate(zip(order_ids, order_nums)):
            try:
                if dry_run:
                    _log(onum, "DELIVER", "🔬 Dry Run", "",
                         f"Would deliver via {carrier or 'manual'} | "
                         f"Track: {tracking_number or '—'} | Date: {dispatch_date}")
                    prog.progress((idx + 1) / total)
                    continue

                _log(onum, "DELIVER", "🔄 Attempting", oid)
                detail       = get_salesorder_detail(token, oid)
                order_status = detail.get("status", "")
                is_fulfilled = detail.get("is_manually_fulfilled", False)
                shipment_status = detail.get("shipment_status", "")

                if order_status == "fulfilled" or is_fulfilled:
                    _log(onum, "DELIVER", "⏭️ Skipped", oid, "Already fulfilled.")
                    prog.progress((idx + 1) / total)
                    continue

                # ── Step 1: Ensure a shipment exists ──────────────────────────
                detail_pkgs = detail.get("packages", [])
                shipment_id = ""

                # If order is already shipped — find existing shipment_id directly
                # This skips create_package + create_shipment (saves 2 API calls)
                if order_status == "shipped" or shipment_status in ("shipped", "delivered"):
                    for pkg in detail_pkgs:
                        sid = pkg.get("shipmentorder_id") or pkg.get("shipment_id", "")
                        if sid:
                            shipment_id = str(sid)
                            _log(onum, "DELIVER", "ℹ️ Already Shipped — reusing shipment", shipment_id)
                            break

                # Not yet shipped — check if any package has a shipment
                if not shipment_id:
                    for pkg in detail_pkgs:
                        sid = pkg.get("shipment_id") or pkg.get("shipmentorder_id", "")
                        if sid:
                            shipment_id = str(sid)
                            _log(onum, "DELIVER", "ℹ️ Found Shipment", shipment_id)
                            break

                if not shipment_id:
                    # Need to create package + shipment first
                    line_items = [
                        {
                            "so_line_item_id": li.get("line_item_id"),
                            "quantity":        float(li.get("quantity") or 0),
                        }
                        for li in detail.get("line_items", [])
                        if float(li.get("quantity") or 0) > 0
                    ]
                    if not line_items:
                        _log(onum, "DELIVER", "⏭️ Skipped", "", "No shippable quantities.")
                        prog.progress((idx + 1) / total)
                        continue

                    # Get or create package
                    if detail_pkgs:
                        pkg_id = detail_pkgs[0].get("package_id", "")
                        _log(onum, "DELIVER", "ℹ️ Reusing Package", pkg_id)
                    else:
                        pkg_resp = create_package(
                            token, oid, line_items,
                            pkg_date=dispatch_date, notes=pkg_notes,
                        )
                        if pkg_resp.get("code") != 0:
                            # Package creation failed — order likely already has a package
                            # Zoho ignores salesorder_id filter on /packages, so fetch pages
                            # and filter locally until we find the right package
                            _log(onum, "DELIVER", "⚠️ Package create failed", "",
                                 f"{pkg_resp.get('message')} — searching packages for this SO")
                            pkg_id = ""
                            for pkg_page in range(1, 10):   # max 9 pages = 1800 packages
                                _call_guard()
                                raw_pkg_resp = requests.get(
                                    f"{API_BASE}/packages",
                                    params={"organization_id": ORG_ID, "per_page": 200, "page": pkg_page},
                                    headers=_hdrs(token), timeout=15,
                                )
                                _tick()
                                raw_pkg_data = raw_pkg_resp.json()
                                all_pkgs = raw_pkg_data.get("packages", [])
                                matched = [p for p in all_pkgs if str(p.get("salesorder_id", "")) == str(oid)]
                                if matched:
                                    pkg_id = str(matched[0].get("package_id", ""))
                                    _log(onum, "DELIVER", "ℹ️ Found Existing Package", pkg_id,
                                         f"page={pkg_page}")
                                    break
                                if len(all_pkgs) < 200:   # last page, not found
                                    break
                            if not pkg_id:
                                _log(onum, "DELIVER", "❌ Error", "",
                                     f"Package: {pkg_resp.get('message')} — no package found for this SO")
                                prog.progress((idx + 1) / total)
                                continue
                        else:
                            pkg_id = (pkg_resp.get("package") or {}).get("package_id", "")
                            _log(onum, "DELIVER", "✅ Package Created", pkg_id)

                    if not pkg_id:
                        _log(onum, "DELIVER", "❌ Error", "", "No package_id — skipped.")
                        prog.progress((idx + 1) / total)
                        continue

                    # Create shipment
                    shp_resp = create_shipment(
                        token,
                        salesorder_id=oid,
                        package_id=pkg_id,
                        carrier=carrier,
                        tracking_number=tracking_number,
                        shipping_charge=shipping_charge,
                        ship_date=dispatch_date,
                        notes=pkg_notes,
                    )
                    def _extract_shipment_id(obj: dict) -> str:
                        """Try all known field names Zoho uses for shipment ID."""
                        for key in ("shipmentorder_id", "shipment_id", "id"):
                            val = obj.get(key, "")
                            if val:
                                return str(val)
                        return ""

                    if shp_resp.get("code") != 0:
                        # Shipment creation failed — may already exist
                        # Zoho ignores salesorder_id filter on /shipmentorders too,
                        # so paginate and filter locally
                        _log(onum, "DELIVER", "⚠️ Shipment create failed", "",
                             f"{shp_resp.get('message')} — searching shipments for this SO")
                        shipment_id = ""
                        for shp_page in range(1, 10):   # max 9 pages = 1800 shipments
                            _call_guard()
                            raw_shp_resp = requests.get(
                                f"{API_BASE}/shipmentorders",
                                params={"organization_id": ORG_ID, "per_page": 200, "page": shp_page},
                                headers=_hdrs(token), timeout=15,
                            )
                            _tick()
                            raw_shp_data = raw_shp_resp.json()
                            all_shps = raw_shp_data.get("shipmentorders", [])
                            matched_shps = [s for s in all_shps if str(s.get("salesorder_id", "")) == str(oid)]
                            if matched_shps:
                                shipment_id = _extract_shipment_id(matched_shps[0])
                                _log(onum, "DELIVER", "ℹ️ Found Existing Shipment", shipment_id,
                                     f"page={shp_page}")
                                break
                            if len(all_shps) < 200:   # last page, not found
                                break
                        if not shipment_id:
                            _log(onum, "DELIVER", "❌ Error", "",
                                 f"Shipment: {shp_resp.get('message')} — no shipment found for this SO")
                            prog.progress((idx + 1) / total)
                            continue
                    else:
                        # Try nested shipmentorder object first, then top-level keys
                        so_obj = shp_resp.get("shipmentorder") or shp_resp.get("shipment_order") or {}
                        shipment_id = _extract_shipment_id(so_obj) or _extract_shipment_id(shp_resp)
                        if not shipment_id:
                            # Created OK but can't find ID in response — fetch it
                            _log(onum, "DELIVER", "⚠️ Shipment created but ID missing", "",
                                 f"Response keys: {list(shp_resp.keys())} — fetching from API")
                            fallback_shps = fetch_shipments_for_salesorder(token, oid)
                            if fallback_shps:
                                shipment_id = _extract_shipment_id(fallback_shps[0])
                        _log(onum, "DELIVER", "✅ Shipment Created", shipment_id or "[id unknown]")

                    # New shipment is Open — must mark Shipped before Delivered
                    if shipment_id:
                        shp_status_resp = mark_shipment_shipped(token, shipment_id)
                        if shp_status_resp.get("code") == 0:
                            _log(onum, "DELIVER", "✅ Marked Shipped", shipment_id)
                        else:
                            _log(onum, "DELIVER", "⚠️ Ship step failed", shipment_id,
                                 f"{shp_status_resp.get('message')} — will still try Delivered")

                if not shipment_id:
                    _log(onum, "DELIVER", "❌ Error", "", "No shipment_id — cannot deliver.")
                    prog.progress((idx + 1) / total)
                    continue

                # ── Step 2: Mark shipment as delivered ────────────────────────
                del_resp = mark_shipment_delivered(token, shipment_id)
                if del_resp.get("code") == 0:
                    _log(onum, "DELIVER", "✅ Delivered", shipment_id,
                         f"{carrier or 'manual'} | Track: {tracking_number or '—'} | {dispatch_date}")
                elif del_resp.get("code") in (5, 4) or "invalid url" in str(del_resp.get("message", "")).lower():
                    # Shipment endpoint failed — fall back to marking SO as fulfilled directly
                    fb_resp = mark_salesorder_fulfilled(token, oid)
                    if fb_resp.get("code") == 0:
                        _log(onum, "DELIVER", "✅ Fulfilled (via SO)", oid,
                             "Shipment endpoint unavailable — marked SO as fulfilled directly.")
                    else:
                        _log(onum, "DELIVER", "❌ Error", oid,
                             f"Both endpoints failed. Shipment: {del_resp.get('message')} | SO: {fb_resp.get('message')}")
                else:
                    _log(onum, "DELIVER", "❌ Error", shipment_id,
                         f"Deliver: {del_resp.get('message')} | {del_resp}")

            except Exception as row_exc:
                _log(onum, "DELIVER", "❌ Error", "", str(row_exc))
            prog.progress((idx + 1) / total)

        prog.empty()
        st.success("Done — check the Push Log tab for results.")
        st.rerun()
    except Exception as exc:
        st.error(str(exc))


def tab_labels_shipping(auth_ok: bool, dry_run: bool):
    st.subheader("\U0001f4ee Label Generator & Shipping")
    st.caption("Zoho Inventory → edit table → preview → 4-up A4 PDF → mark as shipped")

    # ── Controls ──────────────────────────────────────────────────────────────
    with st.expander("\U0001f50d Fetch Orders", expanded=st.session_state["lbl_order_df"] is None):
        fc1, fc2, fc3 = st.columns([2, 1, 1])
        with fc1:
            raw_dates = st.date_input(
                "Date Range",
                value=st.session_state["lbl_fetch_dates"],
                help="Select same date twice for a single day.",
                key="lbl_date_range",
            )
            if isinstance(raw_dates, date):
                sel_dates = (raw_dates, raw_dates)
            elif len(raw_dates) == 1:
                sel_dates = (raw_dates[0], raw_dates[0])
            else:
                sel_dates = (raw_dates[0], raw_dates[1])
        with fc2:
            sel_status = st.selectbox(
                "Status",
                ["All", "Confirmed", "Invoiced", "Draft", "Void"],
                index=1, key="lbl_status",
            )
            font_size = st.slider("Font size (pt)", 6, 14, 13, 1, key="lbl_fs")
        with fc3:
            st.write(""); st.write("")
            if st.button("\U0001f504 Fetch from Zoho", type="primary",
                         disabled=not auth_ok, use_container_width=True):
                start_d, end_d = sel_dates
                all_dates, d = [], start_d
                while d <= end_d:
                    all_dates.append(d)
                    d += timedelta(days=1)
                lbl = (f"{start_d.strftime('%d %b')} – {end_d.strftime('%d %b %Y')}"
                       if start_d != end_d else start_d.strftime("%d %b %Y"))
                with st.spinner(f"Fetching {lbl}…"):
                    try:
                        token   = get_token()
                        all_raw = []
                        for dd in all_dates:
                            for o in fetch_salesorders_by_date(token, dd, sel_status):
                                o["_fetch_date"] = dd.isoformat()
                                all_raw.append(o)

                        # Auto-fetch full details if any order is missing street address
                        needs = [o for o in all_raw
                                 if not (o.get("shipping_address") or {}).get("address")]
                        if needs:
                            prog2 = st.progress(0, "Loading full order details…")
                            detailed = []
                            for idx2, o in enumerate(all_raw):
                                try:
                                    det = get_salesorder_detail(token, o["salesorder_id"])
                                    det["_fetch_date"] = o.get("_fetch_date", "")
                                    detailed.append(det)
                                except Exception:
                                    detailed.append(o)
                                prog2.progress((idx2 + 1) / len(all_raw),
                                               text=f"Loading {idx2+1}/{len(all_raw)}…")
                            prog2.empty()
                            all_raw = detailed

                        oid_list = [o.get("salesorder_id", "") for o in all_raw]
                        rows     = [_lbl_order_to_row(o) for o in all_raw]
                        st.session_state["lbl_order_df"]    = (
                            pd.DataFrame(rows) if rows
                            else pd.DataFrame(columns=LBL_TABLE_COLS)
                        )
                        st.session_state["lbl_oid_list"]    = oid_list
                        st.session_state["lbl_fetch_dates"] = sel_dates
                        st.rerun()
                    except Exception as exc:
                        st.error(str(exc))

    order_df = st.session_state["lbl_order_df"]
    if order_df is None:
        st.info(
            "\U0001f448 Pick a date range and click **Fetch from Zoho**.\n\n"
            "Or click Fetch once (even with 0 results) then use the ➕ "
            "in the table to enter orders manually."
        )
        return

    fd         = st.session_state["lbl_fetch_dates"]
    date_label = (f"{fd[0].strftime('%d %b')} – {fd[1].strftime('%d %b %Y')}"
                  if fd[0] != fd[1] else fd[0].strftime("%d %b %Y"))
    file_sfx   = (f"{fd[0].isoformat()}_{fd[1].isoformat()}"
                  if fd[0] != fd[1] else fd[0].isoformat())
    font_size  = st.session_state.get("lbl_fs", 8)

    st.success(f"✅ **{len(order_df)} order(s)** loaded · {date_label}")

    # ── Editable table ────────────────────────────────────────────────────────
    st.subheader("\U0001f4cb Orders — Edit, Add, Select")
    st.caption(
        "• Edit any cell  |  "
        "• ➕ at table bottom to add a manual row  |  "
        "• Uncheck **Print?** to exclude a row from PDF  |  "
        "• Unchecked rows also excluded from Mark as Shipped"
    )


    # Bulk select / deselect
    ba1, ba2, _ = st.columns([1, 1, 6])
    with ba1:
        if st.button("☑️ Select All", use_container_width=True):
            st.session_state["lbl_order_df"] = st.session_state["lbl_order_df"].copy()
            st.session_state["lbl_order_df"]["✓"] = True
            st.session_state.pop("tbl_lbl", None)  # clear editor delta
            st.rerun()
    with ba2:
        if st.button("⬜ Deselect All", use_container_width=True):
            st.session_state["lbl_order_df"] = st.session_state["lbl_order_df"].copy()
            st.session_state["lbl_order_df"]["✓"] = False
            st.session_state.pop("tbl_lbl", None)  # clear editor delta
            st.rerun()
    edited_df = st.data_editor(
        order_df,
        key="tbl_lbl",
        hide_index=True,
        use_container_width=True,
        num_rows="dynamic",
        column_config={
            "✓":          st.column_config.CheckboxColumn("Print?",     default=True,  width=60),
            "Date":       st.column_config.TextColumn("Date",            width=100),
            "Order #":    st.column_config.TextColumn("Order #",         width=110),
            "Name":       st.column_config.TextColumn("Name",            width=170),
            "Address":    st.column_config.TextColumn("Address",         width=260),
            "City/State": st.column_config.TextColumn("City / State",    width=160),
            "Pincode":    st.column_config.TextColumn("Pincode",         width=90),
            "Phone":      st.column_config.TextColumn("Phone",           width=140),
            "Courier":    st.column_config.SelectboxColumn(
                              "Courier", options=COURIER_CODES,
                              default="DEL", width=90,
                          ),
            "Amount":     st.column_config.TextColumn("Amount",          width=90),
        },
    )

    # ── Label preview ─────────────────────────────────────────────────────────
    valid = (edited_df
             .dropna(subset=["Name"])
             .query("Name.str.strip() != ''", engine="python")
             .reset_index(drop=True))

    if not valid.empty:
        st.divider()
        st.subheader("\U0001f50d Label Preview")
        st.caption("Select any order to see exactly how its label will look.")
        options  = [f"{r.get('Order #', '—') or 'Manual'} — {r.get('Name', '')}"
                    for _, r in valid.iterrows()]
        sel_idx  = st.selectbox("Preview order:", range(len(options)),
                                format_func=lambda i: options[i], key="lbl_prev_sel")
        col_prev, col_detail = st.columns([1, 1])
        with col_prev:
            st.markdown(_lbl_preview_html(valid.iloc[sel_idx].to_dict(), font_size),
                        unsafe_allow_html=True)
        with col_detail:
            st.markdown("**Fields that will print:**")
            pr = valid.iloc[sel_idx]
            for field in ["Name", "Address", "City/State", "Pincode", "Phone"]:
                val  = str(pr.get(field, "")).strip()
                icon = "✅" if val else "⚠️ empty"
                st.markdown(f"`{field}` {icon}  {val}")
            st.caption(f"Font: **{font_size}pt**")

    # ── PDF generation ────────────────────────────────────────────────────────
    st.divider()
    st.subheader("\U0001f5a8️ Generate PDF Labels")

    selected_df = (edited_df[edited_df.get("✓", True) == True]
                   .dropna(subset=["Name"])
                   .query("Name.str.strip() != ''", engine="python"))
    selected_rows = selected_df.to_dict("records")
    n_pages = max(1, (len(selected_rows) + 3) // 4)

    if not selected_rows:
        st.warning("No rows checked (Print? column), or all checked rows have empty Name.")
    else:
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Labels",   len(selected_rows))
        m2.metric("A4 Pages", n_pages)
        m3.metric("Font",     f"{font_size}pt")
        m4.metric("Date",     date_label)

        confirmed = st.checkbox(
            f"✅ Confirm — generate **{len(selected_rows)} label(s)** "
            f"across **{n_pages} page(s)** at **{font_size}pt**",
            value=False, key="lbl_confirm",
        )
        if confirmed:
            if st.button("\U0001f4c4 Generate PDF", type="primary", use_container_width=True):
                with st.spinner("Building PDF…"):
                    pdf_bytes = _lbl_generate_pdf(selected_rows, font_size)
                # ── Auto-save courier preferences — single batch GSheet write ──
                _batch_records = [
                    {
                        "phone":    str(_r.get("Phone", "")).strip(),
                        "name":     str(_r.get("Name", "")).strip(),
                        "courier":  str(_r.get("Courier", "")).strip().upper(),
                        "order_id": str(_r.get("Order #", "")).strip(),
                    }
                    for _r in selected_rows
                    if str(_r.get("Courier", "")).strip().upper() in COURIER_CODES
                    and str(_r.get("Courier", "")).strip() != ""
                ]
                _saved = _db_upsert_prefs_batch(_batch_records)
                st.success(
                    f"✅ PDF ready — {len(selected_rows)} labels, "
                    f"{n_pages} page(s), font {font_size}pt."
                    + (f"  ·  💾 {_saved} courier pref(s) saved." if _saved else "")
                )
                st.download_button(
                    label=f"⬇️ Download shipping_labels_{file_sfx}.pdf",
                    data=pdf_bytes,
                    file_name=f"shipping_labels_{file_sfx}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                )
        else:
            st.info("Tick the confirmation checkbox above to enable PDF generation.")

    # ── Mark as Shipped ───────────────────────────────────────────────────────
    st.divider()
    st.subheader("✅ Mark as Shipped in Zoho")
    st.caption(
        "Checked rows with a valid Order # will be packaged and marked as shipped. "
        "Manually added rows (no Order #) are skipped automatically."
    )

    oid_list = st.session_state["lbl_oid_list"]

    # Use positional index (enumerate) — iterrows() idx label can diverge from
    # oid_list position after edits/adds, causing wrong or empty salesorder_id.
    ship_oids  = []
    ship_onums = []
    rows_list  = list(edited_df.iterrows())
    for pos, (_, row) in enumerate(rows_list):
        if not row.get("✓", False):
            continue
        onum = str(row.get("Order #", "")).strip()
        if not onum:
            continue                         # manually added row — no Zoho ID
        oid = oid_list[pos] if pos < len(oid_list) else ""
        if oid:
            ship_oids.append(oid)
            ship_onums.append(onum)
        else:
            st.warning(f"Row {pos+1} (Order {onum}): no salesorder_id found — skipped.")

    if not ship_oids:
        st.info("No checked rows have a valid Order # to ship.")
    else:
        # ── Row 1: Carrier + Dispatch Date ────────────────────────────────────
        sc1, sc2, sc3 = st.columns([3, 2, 2])
        with sc1:
            carrier = st.text_input(
                "Carrier",
                placeholder="Delhivery / Trackon / Shree Maruti",
                key="ship_carrier",
            )
        with sc2:
            dispatch_date = st.date_input(
                "Dispatch Date",
                value=date.today(),
                key="ship_dispatch_date",
                help="Package date + shipment date sent to Zoho. Default: today.",
            )
        with sc3:
            shipping_charge = st.number_input(
                "Shipping Charge (₹)",
                min_value=0.0, value=0.0, step=10.0,
                key="ship_charge",
                help="Optional. Logged against the shipment in Zoho.",
            )

        # ── Row 2: Tracking + Notes ───────────────────────────────────────────
        sn1, sn2 = st.columns([2, 3])
        with sn1:
            tracking_number = st.text_input(
                "Tracking / Docket No.",
                placeholder="e.g. 123456789012",
                key="ship_tracking",
                help="Delhivery / Trackon docket number — stored in Zoho shipment.",
            )
        with sn2:
            pkg_notes = st.text_input(
                "Package Notes (optional)",
                placeholder="e.g. Handle with care",
                key="ship_notes",
            )

        st.write("")
        btn_col1, btn_col2 = st.columns(2)
        with btn_col1:
            if st.button(
                f"🚚 Mark {len(ship_oids)} Order(s) as Shipped",
                disabled=not auth_ok,
                type="secondary",
                use_container_width=True,
                key="btn_mark_shipped",
                help="Creates package + shipment in Zoho. Stock remains committed until delivered.",
            ):
                _mark_orders_shipped(
                    ship_oids, ship_onums,
                    carrier=carrier,
                    tracking_number=tracking_number,
                    shipping_charge=float(shipping_charge),
                    dispatch_date=dispatch_date.isoformat(),
                    pkg_notes=pkg_notes,
                    dry_run=dry_run,
                )
        with btn_col2:
            if st.button(
                f"✅ Mark {len(ship_oids)} Order(s) as Delivered",
                disabled=not auth_ok,
                type="primary",
                use_container_width=True,
                key="btn_mark_delivered",
                help="Creates package + shipment (if needed) then marks as DELIVERED. This releases committed stock back to available.",
            ):
                _mark_orders_delivered(
                    ship_oids, ship_onums,
                    carrier=carrier,
                    tracking_number=tracking_number,
                    shipping_charge=float(shipping_charge),
                    dispatch_date=dispatch_date.isoformat(),
                    pkg_notes=pkg_notes,
                    dry_run=dry_run,
                )
        st.caption(
            "💡 **Mark as Delivered** releases committed stock → fixes Out of Stock on website. "
            "Use this for old orders already physically delivered."
        )


# ════════════════════════════════════════════════════════════════════════════════
# MAIN
# ════════════════════════════════════════════════════════════════════════════════
def tab_quick_status_update(auth_ok: bool, dry_run: bool):
    """⚡ Quick Status Update — bulk mark orders as Shipped or Delivered by date range.
    No table preview. Fetches order list only (fast), then processes in one shot.
    Use this to fix committed stock / Out of Stock issues quickly.
    """
    st.subheader("⚡ Quick Status Update")
    st.caption(
        "Bulk mark orders as **Shipped** or **Delivered** by date range — no table preview needed. "
        "Fastest way to release committed stock and fix Out of Stock on the website."
    )

    st.info(
        "**When to use:**  \n"
        "• Website shows Out of Stock despite having physical inventory  \n"
        "• Old unshipped orders are tying up committed stock  \n"
        "• You want to bulk-close past orders quickly without loading a full table",
        icon="💡",
    )

    st.divider()

    # ── Quick date shortcut buttons ───────────────────────────────────────────
    st.markdown("**Quick Select:**")
    qb1, qb2, qb3, qb4 = st.columns(4)
    with qb1:
        if st.button("📅 Today", use_container_width=True, key="qsu_today"):
            st.session_state["qsu_date_override"] = (date.today(), date.today())
            st.rerun()
    with qb2:
        if st.button("📅 Yesterday", use_container_width=True, key="qsu_yesterday"):
            st.session_state["qsu_date_override"] = (date.today() - timedelta(days=1), date.today() - timedelta(days=1))
            st.rerun()
    with qb3:
        if st.button("📅 Last 7 Days", use_container_width=True, key="qsu_7days"):
            st.session_state["qsu_date_override"] = (date.today() - timedelta(days=7), date.today())
            st.rerun()
    with qb4:
        if st.button("📅 Last 30 Days", use_container_width=True, key="qsu_30days"):
            st.session_state["qsu_date_override"] = (date.today() - timedelta(days=30), date.today())
            st.rerun()

    # ── Inputs ────────────────────────────────────────────────────────────────
    _date_default = st.session_state.pop("qsu_date_override", None) or (date.today() - timedelta(days=30), date.today())
    c1, c2 = st.columns([2, 1])
    with c1:
        raw_dates = st.date_input(
            "Date Range",
            value=_date_default,
            help="Pick the range covering your old unshipped/undelivered orders.",
            key="qsu_date_range",
        )
        if not raw_dates:
            sel_dates = (date.today(), date.today())
        elif isinstance(raw_dates, date):
            sel_dates = (raw_dates, raw_dates)
        elif len(raw_dates) == 1:
            sel_dates = (raw_dates[0], raw_dates[0])
        else:
            sel_dates = (raw_dates[0], raw_dates[1])

    with c2:
        fetch_status = st.selectbox(
            "Fetch Orders with Status",
            ["All", "Confirmed", "Invoiced"],
            index=0,
            key="qsu_fetch_status",
            help="Use 'All' when marking as Delivered — SO status stays 'confirmed' even after shipment is created.",
        )
        action = st.selectbox(
            "Action to Apply",
            ["Mark as Delivered", "Mark as Shipped"],
            index=0,
            key="qsu_action",
            help="'Mark as Delivered' fully releases committed stock. Use this to fix Out of Stock.",
        )

    carrier = st.text_input(
        "Carrier (optional)",
        placeholder="Delhivery / Trackon / Manual",
        key="qsu_carrier",
    )
    dispatch_date = st.date_input(
        "Dispatch / Delivery Date",
        value=date.today(),
        key="qsu_dispatch_date",
    )

    st.divider()

    # ── Diagnostic: fetch first page ignoring date/status ────────────────────
    if st.button("🔬 Debug — Show Latest 5 Orders (no filter)", disabled=not auth_ok,
                 key="qsu_debug_btn"):
        try:
            token = get_token()
            _call_guard()
            resp = requests.get(
                f"{API_BASE}/salesorders",
                params={"organization_id": ORG_ID, "per_page": 5, "sort_column": "date", "sort_order": "D"},
                headers=_hdrs(token), timeout=15,
            )
            _tick()
            raw = resp.json()
            orders = raw.get("salesorders", [])
            if orders:
                st.info(f"Latest {len(orders)} orders from Zoho (no filter):")
                for o in orders:
                    st.write(f"  • {o.get('salesorder_number')} | date={o.get('date')} | status={o.get('status')}")
            else:
                st.warning(f"API returned 0 orders. Full response: `{raw}`")
        except Exception as exc:
            st.error(str(exc))

    # ── Preview count before running ─────────────────────────────────────────
    if st.button("🔍 Preview — Count Orders in Range", disabled=not auth_ok,
                 key="qsu_preview_btn"):
        start_d, end_d = sel_dates
        with st.spinner(f"Counting orders ({fetch_status})…"):
            try:
                token   = get_token()
                all_raw = []
                page = 1
                while True:
                    _call_guard()
                    params = {
                        "organization_id": ORG_ID,
                        "date_start": start_d.isoformat(),
                        "date_end":   end_d.isoformat(),
                        "per_page":   200,
                        "page":       page,
                        "sort_column": "date",
                        "sort_order":  "A",
                    }
                    if fetch_status.lower() != "all":
                        params["status"] = fetch_status.lower()
                    resp = requests.get(f"{API_BASE}/salesorders",
                                        params=params, headers=_hdrs(token), timeout=15)
                    _tick()
                    data = resp.json()
                    _raise_if_auth_error(data, "GET /salesorders (range)")
                    batch = data.get("salesorders", [])
                    all_raw.extend(batch)
                    if len(batch) < 200:   # last page
                        break
                    page += 1
                st.session_state["qsu_preview_orders"] = all_raw
                st.session_state["qsu_preview_dates"]  = sel_dates
            except Exception as exc:
                st.error(f"{exc}")

    preview = st.session_state.get("qsu_preview_orders")
    if preview is not None:
        pd_dates = st.session_state.get("qsu_preview_dates", sel_dates)
        st.success(
            f"**{len(preview)} orders** found  ·  "
            f"{pd_dates[0].strftime('%d %b')} – {pd_dates[1].strftime('%d %b %Y')}  ·  "
            f"Status: {fetch_status}"
        )
        if preview:
            # Show compact list
            with st.expander("👁️ See order numbers", expanded=False):
                st.write(", ".join(
                    o.get("salesorder_number", o.get("salesorder_id", "?"))
                    for o in preview[:50]
                ) + ("…" if len(preview) > 50 else ""))

    st.divider()

    # ── Run ───────────────────────────────────────────────────────────────────
    run_disabled = not auth_ok or not preview
    confirm = st.checkbox(
        f"✅ Confirm — apply **{action}** to all fetched orders",
        value=False, key="qsu_confirm",
        disabled=run_disabled,
    )

    if confirm:
        if st.button(
            f"⚡ Run: {action} ({len(preview or [])} orders)",
            type="primary",
            disabled=run_disabled,
            use_container_width=True,
            key="qsu_run_btn",
        ):
            orders     = st.session_state.get("qsu_preview_orders", [])
            order_ids  = [o.get("salesorder_id", "") for o in orders if o.get("salesorder_id")]
            order_nums = [
                o.get("salesorder_number", o.get("salesorder_id", "?"))
                for o in orders if o.get("salesorder_id")
            ]
            # Build lookup dict for fast path — avoids detail fetch when list has line_items
            order_list_data = {
                o["salesorder_id"]: o
                for o in orders if o.get("salesorder_id")
            }
            dispatch_str = dispatch_date.isoformat()

            if action == "Mark as Delivered":
                _mark_orders_delivered(
                    order_ids, order_nums,
                    carrier=carrier,
                    tracking_number="",
                    shipping_charge=0.0,
                    dispatch_date=dispatch_str,
                    pkg_notes="Bulk status update via Quick Status Update tab",
                    dry_run=dry_run,
                )
            else:
                _mark_orders_shipped(
                    order_ids, order_nums,
                    carrier=carrier,
                    tracking_number="",
                    shipping_charge=0.0,
                    dispatch_date=dispatch_str,
                    pkg_notes="Bulk status update via Quick Status Update tab",
                    dry_run=dry_run,
                    order_list_data=order_list_data,
                )
            # Clear preview after run
            st.session_state["qsu_preview_orders"] = None

    elif run_disabled and not auth_ok:
        st.warning("Configure Zoho credentials in the sidebar first.")
    elif run_disabled:
        st.info("Click **Preview** first to count orders, then confirm and run.")


# ── Session state for Quick Status Update ─────────────────────────────────────
if "qsu_preview_orders" not in st.session_state:
    st.session_state["qsu_preview_orders"] = None
if "qsu_preview_dates" not in st.session_state:
    st.session_state["qsu_preview_dates"] = None
if "qsu_date_override" not in st.session_state:
    st.session_state["qsu_date_override"] = None


# ══════════════════════════════════════════════════════════════════════════════
# TAB 11 — INDIA POST BOOKING (Daakly API)
# ══════════════════════════════════════════════════════════════════════════════
DAKLY_BASE = "https://api.daakly.com/api/v1"
_DK_COLS = ["✓ India Post", "Order #", "Courier", "Name", "Address", "City/State", "Phone", "Pincode", "Weight (g)",
            "L (cm)", "B (cm)", "H (cm)", "Contents", "Service"]


def _dk_key() -> str:
    k = st.session_state.get("dk_api_key", "").strip()
    if k:
        return k
    return _secret("daakly_api_key")


def _dk_call(method: str, path: str, body: dict | None = None, idem: str | None = None):
    """Returns (http_status, json). Never raises on API errors."""
    headers = {"X-API-Key": _dk_key(), "Content-Type": "application/json"}
    if idem:
        headers["Idempotency-Key"] = idem
    try:
        r = requests.request(method, f"{DAKLY_BASE}{path}", json=body,
                             headers=headers, timeout=30)
        try:
            return r.status_code, r.json()
        except Exception:
            return r.status_code, {"error": {"code": "bad_response", "message": r.text[:200]}}
    except Exception as e:
        return 0, {"error": {"code": "network", "message": str(e)}}


def _dk_err(js: dict) -> str:
    e = (js or {}).get("error", {})
    msg = e.get("message", "Unknown error")
    f = (e.get("details") or {}).get("fields")
    return f"{msg} {f}" if f else msg


def _dk_phone(p: str) -> str:
    return re.sub(r"\D", "", str(p or ""))[-10:]


def _dk_party(name, line, city, state, pin, phone) -> dict:
    line = (line or "").strip()
    parts = [line[i:i + 80] for i in range(0, min(len(line), 240), 80)] or [""]
    p = {"name": (name or "")[:80], "line1": parts[0],
         "city": (city or "")[:80], "state": (state or "")[:80],
         "pincode": str(pin or "").strip(), "phone": _dk_phone(phone)}
    if len(parts) > 1: p["line2"] = parts[1]
    if len(parts) > 2: p["line3"] = parts[2]
    return p


def _dk_order_rows(token: str, dates, status: str):
    start_d, end_d = dates
    orders, d = [], start_d
    while d <= end_d:
        for o in fetch_salesorders_by_date(token, d, status):
            if not (o.get("shipping_address") or {}).get("address"):
                try:
                    o = get_salesorder_detail(token, o["salesorder_id"])
                except Exception:
                    pass
            orders.append(o)
        d += timedelta(days=1)
    rows, meta = [], {}
    for o in orders:
        a = o.get("shipping_address") or {}
        num = _lbl_s(o.get("salesorder_number"))
        street = " ".join(filter(None, [_lbl_s(a.get("address") or a.get("street1")),
                                        _lbl_s(a.get("street2"))])).strip()
        phone = _dk_phone(a.get("phone") or o.get("phone") or o.get("contact_phone"))
        pref = _db_get_pref(phone) if phone else None
        courier = (pref or {}).get("courier", "") or ""
        rows.append({"✓ India Post": courier == "POS",   # only pre-ticked if saved courier pref is POS
                     "Order #": num, "Courier": courier,
                     "Name": _lbl_s(a.get("attention") or o.get("customer_name")),
                     "Address": street,
                     "City/State": ", ".join(filter(None, [_lbl_s(a.get("city")), _lbl_s(a.get("state"))])),
                     "Phone": phone,
                     "Pincode": _lbl_s(a.get("zip")),
                     "Weight (g)": 500, "L (cm)": 23, "B (cm)": 18, "H (cm)": 5,
                     "Contents": "Jewellery making raw materials",
                     "Service": "business_parcel"})
        meta[num] = {"so_id": o.get("salesorder_id", ""), "street": street,
                     "city": _lbl_s(a.get("city")), "state": _lbl_s(a.get("state"))}
    return pd.DataFrame(rows, columns=_DK_COLS), meta


def tab_india_post(auth_ok: bool, dry_run: bool):
    st.subheader("🇮🇳 India Post Booking (Daakly)")
    st.caption("Zoho orders → weigh & edit → quote → book Speed Post / Business Parcel → labels. "
               "You still hand parcels in at a post office (no doorstep pickup, no COD).")

    ss = st.session_state
    ss.setdefault("dk_df", None); ss.setdefault("dk_meta", {})
    ss.setdefault("dk_results", {}); ss.setdefault("dk_quotes", {})
    ss.setdefault("dk_ver", 0)

    ss.setdefault("dk_s_phone", "9429535959")
    ss.setdefault("dk_s_line", "Flat 201, Ashashankar Plaza, Near ICICI bank, Vidyanagar")
    ss.setdefault("dk_s_pin", "411061")
    ss.setdefault("dk_s_name", "Maharani Shrungar")
    ss.setdefault("dk_s_city", "Pune")
    ss.setdefault("dk_s_state", "Maharashtra")
    key = _dk_key()
    mode = "—" if not key else ("🧪 TEST (sandbox, nothing real)" if key.startswith("dk_test_")
                                else "🟢 LIVE (real bookings, wallet debited)")
    with st.expander(f"⚙️ Daakly setup — mode: {mode}", expanded=not key):
        _from_secrets = bool(_secret("daakly_api_key"))
        if _from_secrets and not st.session_state.get("dk_api_key", "").strip():
            st.success("🔐 Key loaded from Streamlit secrets — nothing to enter here.")
        st.text_input("Override API key (optional)", type="password", key="dk_api_key",
                      placeholder="Leave blank to use the key from secrets",
                      help="Only for temporary testing. Overrides `daakly_api_key` in secrets.")
        with st.popover("🩺 Secrets diagnostic"):
            st.caption("Secret names the app can see (values never shown):")
            st.code("\n".join(_secret_names()) or "(none found)")
        c1, c2 = st.columns(2)
        with c1:
            st.text_input("Sender name", key="dk_s_name")
            st.text_input("Sender phone", key="dk_s_phone")
            st.text_input("Sender address line", key="dk_s_line")
        with c2:
            st.text_input("City", key="dk_s_city")
            st.text_input("State", key="dk_s_state")
            st.text_input("Pincode of the post office you hand parcels in at", key="dk_s_pin",
                          help="Used as the quote origin pincode.")
        if key and st.button("🔌 Test connection"):
            s, js = _dk_call("GET", "/auth/me")
            st.success(f"Connected: {js}") if s == 200 else st.error(_dk_err(js))

    if not key:
        st.info("No Daakly key found. Add `daakly_api_key` to Streamlit secrets (exact name, in quotes) or paste one above.")
        return

    with st.expander("🔍 Fetch orders from Zoho", expanded=ss["dk_df"] is None):
        f1, f2, f3 = st.columns([2, 1, 1])
        with f1:
            raw = st.date_input("Date range", value=(date.today(), date.today()), key="dk_dates")
            dates = (raw, raw) if isinstance(raw, date) else (
                (raw[0], raw[0]) if len(raw) == 1 else (raw[0], raw[1]))
        with f2:
            status = st.selectbox("Status", ["Confirmed", "All", "Invoiced"], key="dk_status")
        with f3:
            st.write(""); st.write("")
            if st.button("🔄 Fetch", type="primary", disabled=not auth_ok, use_container_width=True):
                with st.spinner("Fetching orders…"):
                    try:
                        df, meta = _dk_order_rows(get_token(), dates, status)
                        ss["dk_df"], ss["dk_meta"], ss["dk_quotes"] = df, meta, {}
                        st.rerun()
                    except Exception as e:
                        st.error(str(e))

    df = ss["dk_df"]
    if df is None:
        return
    if df.empty:
        st.warning("No orders found for that range.")
        return

    st.markdown("**Tick the parcels going via India Post**, then set weight, size and service (use real packed weight — India Post surcharges mismatches):")
    edited = st.data_editor(
        df, hide_index=True, use_container_width=True, key=f"dk_editor_{ss['dk_ver']}",
        column_config={
            "✓ India Post": st.column_config.CheckboxColumn(
                width="small", help="Tick only the parcels going via India Post"),
            "Order #": st.column_config.TextColumn(disabled=True),
            "Courier": st.column_config.SelectboxColumn(
                options=COURIER_CODES, width="small",
                help="Preferred courier for this customer (POS = India Post). "
                     "Saved to Customer Prefs when you book or click Save."),
            "Name": st.column_config.TextColumn(disabled=True),
            "Address": st.column_config.TextColumn(disabled=True, width="large"),
            "City/State": st.column_config.TextColumn(disabled=True),
            "Weight (g)": st.column_config.NumberColumn(min_value=1, max_value=35000, step=10),
            "Service": st.column_config.SelectboxColumn(options=["business_parcel", "speed_post"]),
        })
    sel = edited[edited["✓ India Post"]]

    # ── Courier preference helpers ───────────────────────────────────────────
    def _dk_pref_records(frame, force_pos=False):
        return [{"phone": _dk_phone(r["Phone"]), "name": str(r["Name"]).strip(),
                 "courier": "POS" if force_pos else str(r["Courier"]).strip().upper(),
                 "order_id": str(r["Order #"]).strip()}
                for _, r in frame.iterrows()
                if force_pos or str(r["Courier"]).strip()]

    pc1, pc2 = st.columns(2)
    with pc1:
        if st.button("☑️ Tick all rows with Courier = POS", use_container_width=True):
            nd = edited.copy()
            nd["✓ India Post"] = nd["Courier"].astype(str).str.upper().eq("POS")
            ss["dk_df"] = nd
            ss["dk_ver"] += 1
            st.rerun()
    with pc2:
        if st.button("💾 Save courier preferences", use_container_width=True,
                     help="Saves the Courier column for all rows to Customer Prefs"):
            n = _db_upsert_prefs_batch(_dk_pref_records(edited))
            st.success(f"💾 {n} courier preference(s) saved.")
    origin = ss.get("dk_s_pin", "").strip()

    def _row_problems(r) -> list:
        p = []
        if not re.fullmatch(r"\d{6}", str(r["Pincode"]).strip()): p.append("pincode")
        if len(_dk_phone(r["Phone"])) != 10: p.append("phone")
        if not str(r["Name"]).strip(): p.append("name")
        if not str(r["Contents"]).strip(): p.append("contents")
        m = ss["dk_meta"].get(r["Order #"], {})
        if not m.get("street") or not m.get("city") or not m.get("state"): p.append("address")
        return p

    bad = {r["Order #"]: _row_problems(r) for _, r in sel.iterrows() if _row_problems(r)}
    if bad:
        st.warning("Fix before booking: " + "; ".join(f"{k}: {', '.join(v)}" for k, v in bad.items()))
    sender_ok = bool(origin) and len(_dk_phone(ss.get("dk_s_phone", ""))) == 10 and ss.get("dk_s_line", "").strip()
    if not sender_ok:
        st.warning("Complete the sender details (phone, address, hand-in pincode) in Daakly setup.")

    qc, bc = st.columns(2)
    # ── Quote ────────────────────────────────────────────────────────────────
    with qc:
        if st.button("💰 Get quotes", disabled=sel.empty or not origin, use_container_width=True):
            for _, r in sel.iterrows():
                s, js = _dk_call("POST", "/quotes", {
                    "origin_pincode": origin, "destination_pincode": str(r["Pincode"]).strip(),
                    "weight_g": int(r["Weight (g)"]), "length_cm": float(r["L (cm)"]),
                    "breadth_cm": float(r["B (cm)"]), "height_cm": float(r["H (cm)"]),
                    "service": r["Service"]})
                if s == 200 and js.get("quotes"):
                    q = js["quotes"][0]
                    ss["dk_quotes"][r["Order #"]] = {
                        "total": q["total_paise"] / 100, "billable_g": q["billable_weight_g"],
                        "est": q.get("is_estimate"), "id": q.get("quote_id")}
                else:
                    ss["dk_quotes"][r["Order #"]] = {"error": js.get("error", {}).get("message") or
                                                     js.get("unserviceable_explanation") or "No quote"}
    if ss["dk_quotes"]:
        qrows = [{"Order #": k, **({"Error": v["error"]} if "error" in v else
                  {"Total ₹": v["total"], "Billable g": v["billable_g"],
                   "Estimate": "yes" if v["est"] else ""})} for k, v in ss["dk_quotes"].items()]
        st.dataframe(pd.DataFrame(qrows), hide_index=True, use_container_width=True)
        tot = sum(v.get("total", 0) for v in ss["dk_quotes"].values())
        st.caption(f"Total postage for quoted parcels: **₹{tot:,.2f}** (final charge, GST included)")

    # ── Book ─────────────────────────────────────────────────────────────────
    with bc:
        label = f"📮 Book {len(sel)} parcel(s)" + (" (dry run — no booking)" if dry_run else "")
        if st.button(label, type="primary", use_container_width=True,
                     disabled=sel.empty or bool(bad) or not sender_ok):
            sender = _dk_party(ss.get("dk_s_name"), ss.get("dk_s_line"), ss.get("dk_s_city"),
                               ss.get("dk_s_state"), origin, ss.get("dk_s_phone"))
            prog = st.progress(0.0)
            for i, (_, r) in enumerate(sel.iterrows()):
                num = r["Order #"]
                if num in ss["dk_results"] and ss["dk_results"][num].get("consignment"):
                    continue  # already booked
                if dry_run:
                    ss["dk_results"][num] = {"status": "🔬 Dry run", "consignment": "", "id": ""}
                    continue
                m = ss["dk_meta"][num]
                body = {
                    "service": r["Service"], "sender": sender,
                    "receiver": _dk_party(r["Name"], m["street"], m["city"], m["state"],
                                          r["Pincode"], r["Phone"]),
                    "weight_g": int(r["Weight (g)"]), "length_cm": float(r["L (cm)"]),
                    "breadth_cm": float(r["B (cm)"]), "height_cm": float(r["H (cm)"]),
                    "contents": str(r["Contents"])[:200], "client_reference": str(num)[:24],
                    "office_pincode": origin,
                }
                # Same Zoho order → same key, so retries can never double-book
                idem = str(uuid.uuid5(uuid.NAMESPACE_URL, f"maharani-{m['so_id'] or num}"))
                s, js = _dk_call("POST", "/shipments", body, idem)
                if s == 201:
                    ss["dk_results"][num] = {"status": "✅ Booked", "consignment": js.get("consignment", ""),
                                             "id": js.get("id", ""), "paise": js.get("postage_paise", 0)}
                else:
                    ss["dk_results"][num] = {"status": f"❌ {_dk_err(js)}", "consignment": "", "id": ""}
                    if (js.get("error") or {}).get("code") == "insufficient_balance":
                        st.error("Wallet too low — top up at daakly.com/app/wallet, then book again.")
                        break
                time.sleep(0.3)
                prog.progress((i + 1) / len(sel))
            # Remember India Post as these customers' preferred courier
            _ok = [n for n, v in ss["dk_results"].items() if v.get("consignment")]
            if _ok:
                _db_upsert_prefs_batch(_dk_pref_records(sel[sel["Order #"].isin(_ok)], force_pos=True))

    # ── Results & labels ─────────────────────────────────────────────────────
    if ss["dk_results"]:
        st.divider()
        st.markdown("**Bookings**")
        res = pd.DataFrame([{"Order #": k, "Status": v["status"], "Article no.": v["consignment"],
                             "Postage ₹": round(v.get("paise", 0) / 100, 2)}
                            for k, v in ss["dk_results"].items()])
        st.dataframe(res, hide_index=True, use_container_width=True)
        st.download_button("⬇️ Download as CSV", res.to_csv(index=False), "india_post_bookings.csv", "text/csv")

        booked = {k: v for k, v in ss["dk_results"].items() if v.get("id")}
        def _dk_fetch_pdf(path, method="GET", body=None):
            st_, js_ = _dk_call(method, path, body)
            if st_ == 200 and js_.get("url"):
                return requests.get(js_["url"], timeout=30).content, ""
            return None, _dk_err(js_)

        def _dk_merge(pdfs: list) -> bytes:
            import fitz  # PyMuPDF
            out = fitz.open()
            for b_ in pdfs:
                with fitz.open(stream=b_, filetype="pdf") as d_:
                    out.insert_pdf(d_)
            data = out.tobytes()
            out.close()
            return data

        if booked and st.button("🏷️ Fetch labels (single PDF)", type="primary"):
            ss["dk_labels"], ss["dk_combined"] = {}, None
            with st.spinner("Fetching labels…"):
                ids = [v["id"] for v in booked.values()]
                parts, err = [], ""
                if key.startswith("dk_live_"):   # 4-up A4 sheet, max 50 per call
                    for i in range(0, len(ids), 50):
                        pdf, err = _dk_fetch_pdf("/shipments/labels", "POST",
                                                 {"shipment_ids": ids[i:i + 50]})
                        if pdf is None:
                            break
                        parts.append(pdf)
                if not parts:  # test key, or sheet failed → merge individual labels
                    if err:
                        st.warning(f"Label sheet unavailable ({err}) — merging individual labels.")
                    for num, v in booked.items():
                        pdf, e_ = _dk_fetch_pdf(f"/shipments/{v['id']}/label")
                        if pdf is None:
                            st.error(f"{num}: {e_}")
                        else:
                            ss["dk_labels"][num] = pdf
                            parts.append(pdf)
                try:
                    if parts:
                        ss["dk_combined"] = parts[0] if len(parts) == 1 else _dk_merge(parts)
                except Exception as e:
                    st.error(f"Could not merge labels: {e}")
        if ss.get("dk_combined"):
            st.download_button(f"⬇️ Download all labels (1 PDF, {len(booked)} parcels)",
                               ss["dk_combined"], f"india_post_labels_{date.today():%Y%m%d}.pdf",
                               "application/pdf", type="primary", use_container_width=True)
        if ss.get("dk_labels"):
            with st.expander("Individual labels"):
                for num, pdf in ss["dk_labels"].items():
                    st.download_button(f"⬇️ Label {num}", pdf, f"label_{num}.pdf",
                                       "application/pdf", key=f"dk_lbl_{num}")
        st.caption("⚠️ Don't cancel after downloading a label — the postage is not refunded. "
                   "Hand the parcels in at the post office you chose.")


def main():
    st.title("🏺 Maharani Inventory Tool")
    st.caption(
        "Build standard items, composite packs, and item groups — "
        "review them in an editable table, check against Zoho, then push directly via API."
    )

    auth_ok, dry_run = _sidebar()

    if dry_run:
        st.warning(
            "🔬 **Dry Run mode is ON.** "
            "All write operations are simulated — nothing will be created or changed in Zoho.",
            icon="🔬",
        )

    t1, t2, tg, t3, t4, t5, t6, t7, t8, t9, t10, t11, t12 = st.tabs([
        "📦 Standard Items",
        "🏗️ Composite Packs",
        "🗂️ Item Groups",
        "📮 Labels & Shipping",
        "📋 Push Log",
        "🏷️ Barcode Generator",
        "👤 Customer Prefs",
        "📊 Restock Intel",
        "🖼️ WebP Converter",
        "⚡ Quick Status Update",
        "🤖 AI Agent",
        "🇮🇳 India Post",
        "🧠 Claude Agent",
    ])

    with t1: tab_standard_items(auth_ok=auth_ok, dry_run=dry_run)
    with t2: tab_composite_items(auth_ok=auth_ok, dry_run=dry_run)
    with tg: tab_item_groups(auth_ok=auth_ok, dry_run=dry_run)
    with t3: tab_labels_shipping(auth_ok=auth_ok, dry_run=dry_run)
    with t4: tab_push_log()
    with t5: tab_barcode_generator()
    with t6: tab_customer_prefs()
    with t7: tab_restock_intelligence(auth_ok=auth_ok, dry_run=dry_run)
    with t8: tab_webp_converter()
    with t9: tab_quick_status_update(auth_ok=auth_ok, dry_run=dry_run)
    with t10: tab_ai_agent(auth_ok=auth_ok, dry_run=dry_run)
    with t11: tab_india_post(auth_ok=auth_ok, dry_run=dry_run)
    with t12: tab_claude_agent(auth_ok=auth_ok, dry_run=dry_run)


# ══════════════════════════════════════════════════════════════════════════════
# TAB — ITEM GROUPS (add standard items / composite packs as variants)
# ══════════════════════════════════════════════════════════════════════════════
def tab_item_groups(auth_ok: bool, dry_run: bool):
    st.subheader("Item Groups — add items as variants")
    st.caption("Select standard items and/or composite packs, name the attributes, fill each item's option, and group them. "
               "Attribute names are never assumed. Colour options are saved in CAPITALS. An item can be in only one group.")
    if not auth_ok:
        st.info("Connect to Zoho in the sidebar first.")
        return
    try:
        token = get_token()
    except Exception as e:
        st.error(f"Could not get a Zoho token: {e}")
        return
    ss = st.session_state
    ss.setdefault("ig_selected", {})      # id -> {name, sku, kind}
    ss.setdefault("ig_results", [])

    # 1 ─ search & pick items
    st.markdown("##### 1. Find items")
    c1, c2 = st.columns([4, 1])
    q = c1.text_input("Search (name or SKU)", key="ig_q", placeholder="e.g. Bati Money")
    if c2.button("🔍 Search", use_container_width=True) and q.strip():
        try:
            ss["ig_results"] = search_items_for_group(token, q.strip())
        except Exception as e:
            st.error(f"Search failed: {e}")
    res = ss["ig_results"]
    if res:
        df = pd.DataFrame([{"Add": r["id"] in ss["ig_selected"], "Item": r["name"], "Type": r["kind"],
                            "SKU": r["sku"], "Already in group": r["group"], "_id": r["id"]} for r in res])
        ed = st.data_editor(df, hide_index=True, use_container_width=True, key="ig_pick",
                            column_config={"_id": None, "Add": st.column_config.CheckboxColumn("Add")},
                            disabled=["Item", "Type", "SKU", "Already in group"])
        if st.button("➕ Add ticked items to selection"):
            by_id = {r["id"]: r for r in res}
            for _, row in ed.iterrows():
                if row["Add"]:
                    r = by_id[row["_id"]]
                    ss["ig_selected"].setdefault(r["id"], {"name": r["name"], "sku": r["sku"], "kind": r["kind"],
                                                           "group": r["group"], "o1": "", "o2": "", "o3": ""})
            st.rerun()
    elif q:
        st.caption("No results yet — press Search.")

    sel = ss["ig_selected"]
    if not sel:
        return

    # 2 ─ group target + attributes
    st.markdown("##### 2. Group & attributes")
    mode = st.radio("Target", ["Create a new group", "Add to an existing group"], horizontal=True, key="ig_mode")
    attr_names, gid, gname, unit = [], "", "", "nos"
    if mode == "Create a new group":
        gname = st.text_input("Group name *", key="ig_gname")
        unit = st.text_input("Unit", value="nos", key="ig_unit")
        n_attr = st.radio("Number of attributes", [1, 2, 3], index=1, horizontal=True, key="ig_nattr")
        cols = st.columns(n_attr)
        for i in range(n_attr):
            attr_names.append(cols[i].text_input(f"Attribute {i+1} name *", key=f"ig_attr{i}",
                                                 placeholder="type the attribute name").strip())
    else:
        gq = st.text_input("Search existing group", key="ig_gq")
        matches = search_item_groups(token, gq.strip()) if gq.strip() else []
        if matches:
            pick = st.selectbox("Group", range(len(matches)), key="ig_gpick",
                                format_func=lambda i: f"{matches[i][1]}  ({', '.join(matches[i][2])})")
            gid, gname, attr_names = matches[pick][0], matches[pick][1], list(matches[pick][2])
            st.caption(f"Attributes of this group (fixed): {', '.join(attr_names)}")
        elif gq.strip():
            st.warning("No group found.")

    # 3 ─ options per item
    st.markdown("##### 3. Options for each item")
    if attr_names and all(attr_names):
        rows = [{"Item": v["name"], "Type": v["kind"], "_id": k,
                 **{a: v.get(f"o{i+1}", "") for i, a in enumerate(attr_names)}} for k, v in sel.items()]
        cfg = {"_id": None}
        ed2 = st.data_editor(pd.DataFrame(rows), hide_index=True, use_container_width=True, key="ig_opts",
                             column_config=cfg, disabled=["Item", "Type"])
        colour_idx = [i for i, a in enumerate(attr_names) if a.strip().lower() in ("color", "colour")]
        variants, problems = [], []
        seen = set()
        for _, r in ed2.iterrows():
            opts = []
            for i, a in enumerate(attr_names):
                o = str(r[a] or "").strip()
                if i in colour_idx:
                    o = o.upper()
                opts.append(o)
            if any(not o for o in opts):
                problems.append(f"{r['Item']}: fill every option.")
            if tuple(o.lower() for o in opts) in seen:
                problems.append(f"{r['Item']}: duplicate option combination {opts}.")
            seen.add(tuple(o.lower() for o in opts))
            if sel[r["_id"]].get("group") and mode == "Create a new group":
                problems.append(f"{r['Item']} is already in group “{sel[r['_id']]['group']}”.")
            variants.append({"item_id": r["_id"], "options": opts})
            for i in range(len(attr_names)):
                sel[r["_id"]][f"o{i+1}"] = str(r[attr_names[i]] or "")
        if mode == "Create a new group" and not gname.strip():
            problems.append("Group name is required.")
        if colour_idx:
            st.caption("Colour options will be saved in CAPITALS: " + ", ".join(sorted({v["options"][colour_idx[0]] for v in variants if v["options"][colour_idx[0]]})))
        for p_ in problems:
            st.error(p_)

        b1, b2 = st.columns(2)
        if b1.button("🗑️ Clear selection"):
            ss["ig_selected"] = {}
            st.rerun()
        if b2.button("✅ Create / update group", type="primary", disabled=bool(problems)):
            if dry_run:
                st.success(f"🔬 Dry run: would group {len(variants)} items into “{gname}” with {attr_names}.")
            else:
                r = group_items_api(token, variants, group_name=gname.strip(),
                                    attribute_names=attr_names if mode == "Create a new group" else None,
                                    unit=unit or "nos", existing_group_id=gid)
                if r["ok"]:
                    st.success(f"Grouped {len(variants)} items in “{gname}” (group id {r['group_id']}).")
                    ss["ig_selected"] = {}
                else:
                    st.error(f"Zoho rejected the grouping: {r['message']}")
    else:
        st.info("Enter all attribute names (or choose a group) to fill options.")


def _transcribe_model(genai) -> str:
    """Fastest suitable Gemini model for speech-to-text: prefers a Flash-Lite model (no heavy reasoning).
    Override with `gemini_transcribe_model` in secrets. Cached per session."""
    override = _secret("gemini_transcribe_model")
    if override:
        return override
    if st.session_state.get("gemini_tx_model"):
        return st.session_state["gemini_tx_model"]
    try:
        names = [m.name.split("/")[-1] for m in genai.list_models()
                 if "generateContent" in getattr(m, "supported_generation_methods", [])]
        lite = sorted([n for n in names if "flash-lite" in n and "preview" not in n and "exp" not in n],
                      reverse=True)
        if lite:
            st.session_state["gemini_tx_model"] = lite[0]
            return lite[0]
    except Exception:
        pass
    return _gemini_pick_model(genai)


def _transcribe_audio(audio_bytes: bytes, mime: str = "audio/wav") -> str:
    """Speech -> text with Gemini (English, Hindi, Marathi, Hinglish). Returns transcript."""
    import google.generativeai as genai
    key = _get_gemini_key()
    if not key:
        raise RuntimeError("Dictation needs a Gemini key (sidebar or `gemini_api_key` secret).")
    genai.configure(api_key=key)
    model = genai.GenerativeModel(_transcribe_model(genai))
    resp = model.generate_content(
        ["Transcribe this voice note exactly as spoken. It is an instruction to create inventory items "
         "(item names, colours, rupee prices, pack sizes) in English, Hindi, Marathi or a mix. "
         "Numbers as digits. Return ONLY the transcript.",
         {"mime_type": mime, "data": audio_bytes}],
        generation_config={"temperature": 0, "max_output_tokens": 600},
        request_options={"timeout": 40},
    )
    return (resp.text or "").strip()


def tab_claude_agent(auth_ok: bool, dry_run: bool):
    """Tool-calling Claude agent (see claude_agent.py). Claude can only read/propose; this app writes after Confirm."""
    try:
        import claude_agent
    except Exception as e:
        st.error(f"Could not load claude_agent.py: {e}")
        return
    tk = {
        "get_token": get_token, "find_item": find_item, "find_composite": find_composite,
        "create_item": create_item, "create_composite": create_composite,
        "search_items_for_group": search_items_for_group, "search_item_groups": search_item_groups,
        "group_items_api": group_items_api, "gen_sku": _gen_sku, "secret": _secret,
        "transcribe": _transcribe_audio,
    }
    claude_agent.render_agent_tab(tk, auth_ok=auth_ok, dry_run=dry_run)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 6 — CUSTOMER PREFERENCES
# ══════════════════════════════════════════════════════════════════════════════
def tab_customer_prefs():
    st.subheader("👤 Customer Courier Preferences")
    st.caption(
        "Courier preference is saved automatically every time you generate a PDF. "
        "Edit any row below and click **Save Changes** to update manually. "
        "Phone number is the unique key — same across guest & registered orders."
    )

    if not _gs_configured():
        st.warning(
            "⚠️ **Google Sheets not configured.** "
            "Fill in `.streamlit/secrets.toml` with your service account credentials "
            "and Sheet ID, then restart the app. "
            "Until then, preferences are stored in memory only (lost on restart)."
        )
        return

    rc1, rc2 = st.columns([1, 5])
    with rc1:
        if st.button("🔄 Refresh from Sheet", use_container_width=True):
            _cp_load_cache(force=True)
            st.success("Cache refreshed from Google Sheet.")

    all_prefs = _db_all_prefs()

    # ── Stats ─────────────────────────────────────────────────────────────────
    if all_prefs:
        _active_codes = [c for c in COURIER_CODES if c]
        _stat_cols = st.columns(len(_active_codes) + 2)
        _stat_cols[0].metric("Total Customers", len(all_prefs))
        _no_pref = sum(1 for r in all_prefs if not r["Courier"])
        _stat_cols[1].metric("No Preference", _no_pref)
        for _ci, code in enumerate(_active_codes):
            cnt = sum(1 for r in all_prefs if r["Courier"] == code)
            _stat_cols[_ci + 2].metric(code, cnt)
        st.divider()

    # ── Add new entry manually ────────────────────────────────────────────────
    with st.expander("➕ Add / Update Customer Manually", expanded=False):
        ac1, ac2, ac3 = st.columns([2, 2, 1])
        with ac1:
            new_phone = st.text_input("Phone Number", key="cp_new_phone",
                                      placeholder="9876543210")
            new_name  = st.text_input("Customer Name", key="cp_new_name")
        with ac2:
            new_courier = st.selectbox("Preferred Courier", COURIER_CODES,
                                       key="cp_new_courier")
            new_order   = st.text_input("Last Order # (optional)", key="cp_new_order")
        with ac3:
            st.write(""); st.write(""); st.write("")
            if st.button("💾 Save", type="primary",
                         use_container_width=True, key="cp_save_new"):
                if new_phone.strip():
                    _db_upsert_pref(new_phone.strip(), new_name.strip(),
                                    new_courier, new_order.strip())
                    st.success(f"Saved: {new_phone} → {new_courier}")
                    st.rerun()
                else:
                    st.warning("Phone number is required.")

    # ── Search ────────────────────────────────────────────────────────────────
    search_q = st.text_input("🔍 Search by phone or name", key="cp_search",
                             placeholder="Type to filter…")
    if search_q.strip():
        q = search_q.strip().lower()
        all_prefs = [r for r in all_prefs
                     if q in r["Phone"].lower() or q in r["Name"].lower()]
        st.caption(f"{len(all_prefs)} match(es)")

    if not all_prefs:
        st.info(
            "No customer preferences stored yet. "
            "They are saved automatically when you generate a PDF label."
        )
        return

    # ── Editable table ────────────────────────────────────────────────────────
    edited_prefs = st.data_editor(
        pd.DataFrame(all_prefs),
        key="tbl_cp",
        hide_index=True,
        use_container_width=True,
        column_config={
            "Phone":        st.column_config.TextColumn("Phone",       width=130),
            "Name":         st.column_config.TextColumn("Name",        width=200),
            "Courier":      st.column_config.SelectboxColumn(
                                "Courier", options=COURIER_CODES,
                                default="DEL", width=100,
                            ),
            "Last Order #": st.column_config.TextColumn("Last Order #", width=130),
            "Last Updated": st.column_config.TextColumn("Last Updated", width=140,
                                                         disabled=True),
        },
    )

    sc1, sc2 = st.columns([1, 5])
    with sc1:
        if st.button("💾 Save Changes", type="primary",
                     use_container_width=True, key="cp_save_all"):
            updated = 0
            for _, row in edited_prefs.iterrows():
                ph = str(row.get("Phone", "")).strip()
                if ph:
                    _db_upsert_pref(
                        phone=ph,
                        name=str(row.get("Name", "")).strip(),
                        courier=str(row.get("Courier", "DEL")).strip(),
                        order_id=str(row.get("Last Order #", "")).strip(),
                    )
                    updated += 1
            st.success(f"✅ {updated} record(s) saved.")
            st.rerun()
    with sc2:
        st.download_button(
            "📥 Export CSV",
            pd.DataFrame(all_prefs).to_csv(index=False).encode("utf-8"),
            "customer_prefs.csv", "text/csv",
            use_container_width=False,
            key="cp_export",
        )


# ══════════════════════════════════════════════════════════════════════════════
# TAB 7 — RESTOCK INTELLIGENCE
# ══════════════════════════════════════════════════════════════════════════════

def _ri_fetch_items(token: str) -> list:
    """
    GET /items  +  GET /itemgroups  —  all active items including variants.

    Zoho Inventory's /items endpoint (even with filter_by=Status.All) does NOT
    return items that belong to an Item Group (e.g. Fancy Swan PAIR-Red/Green).
    Those exist only under /itemgroups → each group's "items" array.
    We fetch both endpoints, normalise the variant shape, and merge by item_id.
    """
    excluded = {"inactive", "discontinued"}

    # ── Phase 1: standalone items (/items?filter_by=Status.All) ──────────────
    results: list = []
    page = 1
    while True:
        _call_guard()
        resp = requests.get(
            f"{API_BASE}/items",
            params={
                "organization_id": ORG_ID,
                "filter_by": "Status.All",
                "per_page": 200,
                "page": page,
            },
            headers=_hdrs(token), timeout=20,
        )
        _tick()
        data = resp.json()
        _raise_if_auth_error(data, f"GET /items (Status.All page {page})")
        batch = data.get("items", [])
        results.extend(batch)
        if not data.get("has_more_page", False) or len(batch) < 200:
            break
        page += 1

    results = [i for i in results if str(i.get("status", "active")).lower() not in excluded]
    seen_ids: set = {str(i.get("item_id", "")) for i in results}
    # Build index for fast lookup so we can back-tag standalone items with _group_id
    iid_to_result: dict = {str(i.get("item_id", "")): i for i in results}

    # ── Phase 2: item-group list (/itemgroups) ────────────────────────────────
    grp_page = 1
    variants_added = 0

    while True:
        _call_guard()
        resp = requests.get(
            f"{API_BASE}/itemgroups",
            params={
                "organization_id": ORG_ID,
                "per_page": 200,
                "page": grp_page,
            },
            headers=_hdrs(token), timeout=20,
        )
        _tick()
        gdata = resp.json()
        _raise_if_auth_error(gdata, f"GET /itemgroups page {grp_page}")
        groups = gdata.get("itemgroups", [])
        for grp in groups:
            if str(grp.get("status", "active")).lower() in excluded:
                continue
            grp_name = grp.get("group_name", "")
            group_id = str(grp.get("group_id", ""))
            raw_items = grp.get("items", [])
            if isinstance(raw_items, dict):
                raw_items = [raw_items]
            for variant in raw_items:
                if str(variant.get("status", "active")).lower() in excluded:
                    continue
                vid = str(variant.get("item_id", ""))
                if not vid:
                    continue
                if vid in seen_ids:
                    # Already fetched as standalone — back-tag it with group_id
                    # so the vendor propagation map in _ri_compute can use it
                    existing = iid_to_result.get(vid)
                    if existing is not None:
                        existing["_group_id"] = group_id
                    continue
                seen_ids.add(vid)
                variant = dict(variant)
                if not variant.get("name"):
                    variant["name"] = grp_name
                variant["_group_id"] = group_id
                results.append(variant)
                iid_to_result[vid] = variant
                variants_added += 1
        if not gdata.get("has_more_page", False) or len(groups) < 200:
            break
        grp_page += 1

    return results


def _ri_parse_items_export(uploaded_file) -> "dict[str, str]":
    """
    Parse Zoho Inventory Items export CSV.
    Returns {item_id: vendor_name} for every row that has a Preferred Vendor set.
    Also indexes by SKU so callers can fall back when item_id doesn't match.
    Returned dict keys are BOTH item_id strings AND sku strings.
    """
    df = pd.read_csv(uploaded_file, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    id_col     = next((c for c in df.columns if c.lower() == "item id"), None)
    sku_col    = next((c for c in df.columns if c.lower() == "sku"), None)
    vendor_col = next((c for c in df.columns if "preferred vendor" in c.lower()), None)
    name_col   = next((c for c in df.columns if c.lower() == "item name"), None)

    if not vendor_col:
        raise ValueError(
            f"'Preferred Vendor' column not found. Columns: {list(df.columns)}"
        )

    result: dict = {}
    for _, row in df.iterrows():
        vname = str(row.get(vendor_col, "") or "").strip()
        if not vname or vname.lower() in {"nan", "none", ""}:
            continue
        iid = str(row.get(id_col, "") or "").strip().split(".")[0] if id_col else ""
        sku = str(row.get(sku_col, "") or "").strip().split(".")[0] if sku_col else ""
        if iid and iid != "nan":
            result[iid] = vname
        if sku and sku != "nan":
            result[sku] = vname
    return result


def _ri_fetch_zoho_vendors(token: str) -> list:
    """GET /contacts?contact_type=vendor — returns list of vendor dicts with name & phone."""
    _call_guard()
    resp = requests.get(
        f"{API_BASE}/contacts",
        params={"organization_id": ORG_ID, "contact_type": "vendor", "per_page": 200},
        headers=_hdrs(token), timeout=20,
    )
    _tick()
    data = resp.json()
    _raise_if_auth_error(data, "GET /contacts (vendors)")
    raw = data.get("contacts", [])
    return [
        {
            "name":    c.get("contact_name", "").strip(),
            "phone":   (c.get("mobile") or c.get("phone") or "").strip(),
            "email":   c.get("email", "").strip(),
        }
        for c in raw
        if c.get("contact_name", "").strip()
    ]


def _ri_parse_sales_csv(uploaded_file) -> "dict[str, float]":
    """
    Parse Zoho Inventory / Zoho Commerce 'Sales by Item' CSV export.

    Zoho CSV columns: item_id, item_name, unit, is_combo_product,
                      group_name, quantity_sold, amount, average_price, sku

    Zoho Commerce exports use the Commerce item-group variant IDs which differ
    from Zoho Inventory base-item IDs for the same physical item.  To handle
    this we key the result dict by BOTH item_id AND sku so that _ri_compute
    can always find a match via whichever key is consistent with the /items API.
    Returns {item_id_or_sku: qty_sold}.
    """
    df = pd.read_csv(uploaded_file)
    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]

    # ── Zoho standard export: has item_id + quantity_sold ────────────────────
    if "item_id" in df.columns and "quantity_sold" in df.columns:
        result: dict = {}
        for _, row in df.iterrows():
            iid = str(row["item_id"]).strip().split(".")[0]  # strip float .0
            sku = str(row.get("sku", "") or "").strip().split(".")[0]
            try:
                qty = float(str(row["quantity_sold"]).replace(",", "") or 0)
            except Exception:
                qty = 0.0
            if iid and iid != "nan":
                result[iid] = result.get(iid, 0) + qty
            # Also key by SKU — fallback for Commerce vs Inventory ID mismatch
            if sku and sku != "nan":
                result[sku] = result.get(sku, 0) + qty
        return result

    # ── Fallback: generic qty + name/sku CSV ─────────────────────────────────
    qty_col  = next((c for c in df.columns if "qty" in c or "quantity" in c), None)
    name_col = next((c for c in df.columns if "name" in c), None)
    sku_col  = next((c for c in df.columns if "sku" in c), None)
    if not qty_col or not (name_col or sku_col):
        raise ValueError(
            f"Could not find Item Name / Quantity columns. Got: {list(df.columns)}"
        )
    result = {}
    for _, row in df.iterrows():
        key = str(row.get(sku_col) or row.get(name_col) or "").strip().lower()
        if not key or key == "nan":
            continue
        try:
            qty = float(str(row[qty_col]).replace(",", "") or 0)
        except Exception:
            qty = 0.0
        result[key] = result.get(key, 0) + qty
    return result


def _ri_compute(
    items: list,
    lead_time: int,
    safety_days: int,
    csv_sales: "dict[str, float] | None" = None,
    csv_days: int = 30,
    min_buffer: int = 20,
    item_vendor_map: "dict[str, str] | None" = None,
    vendor_lead_times: "dict[str, int] | None" = None,
) -> pd.DataFrame:
    """
    Compute stock health per item.

    Mode A — committed_stock (default, 1 API call, always works):
      Priority = committed / max(stock, 1).  Status based on shortfall vs reorder level.

    Mode B — CSV velocity overlay (when user uploads Zoho Sales by Item export):
      Velocity = csv_qty / csv_days.  Days Left, Trend, Sugg.Reorder added.
      csv_sales keys are SKU.lower() or item_name.lower().

    min_buffer: floor for Sugg.Reorder — protects against a single bulk B2B order
      wiping out stock before the velocity-based formula would trigger a reorder.
      Sugg.Reorder = max(velocity_formula_result, min_buffer).
    """
    has_csv = bool(csv_sales)

    # ── Build group→vendor propagation map ───────────────────────────────────
    # Zoho India API returns NO vendor info in /itemgroups.  Instead, siblings in
    # the same item group (tagged with _group_id) share a vendor.  If any variant
    # already has a vendor (from GSheets), propagate it to all siblings in the group.
    group_vendor_map: dict = {}   # _group_id → vendor_name
    for item in items:
        gid  = item.get("_group_id", "")
        iid  = str(item.get("item_id", ""))
        vname = (item.get("vendor_name") or "").strip()
        if not vname:
            vname = (item_vendor_map or {}).get(iid, "")
        if gid and vname and gid not in group_vendor_map:
            group_vendor_map[gid] = vname

    rows = []
    for item in items:
        iid       = str(item.get("item_id", ""))
        name      = item.get("name", "")
        sku       = item.get("sku", "") or ""
        stock     = float(item.get("available_stock") or item.get("actual_available_stock") or 0)
        committed = float(item.get("committed_stock") or 0)
        reorder   = float(item.get("reorder_level") or 0)
        shortfall = max(0.0, committed - stock)

        # ── Per-item vendor: GSheets → group sibling propagation ─────────────
        vendor = (item.get("vendor_name") or "").strip()
        if not vendor:
            vendor = (item_vendor_map or {}).get(iid, "")
        if not vendor:
            gid = item.get("_group_id", "")
            vendor = group_vendor_map.get(gid, "")
        item_lead = (vendor_lead_times or {}).get(vendor, lead_time) if vendor else lead_time

        vel = 0.0
        days_stock: "float | str" = "—"
        sugg_reorder = max(int(reorder), min_buffer)  # floor even without velocity data
        if has_csv and csv_sales is not None:
            # 1) Match by Zoho Inventory item_id (exact)
            qty_csv = csv_sales.get(iid, 0.0)
            # 2) Match by SKU — handles Zoho Commerce vs Inventory ID mismatch
            #    (Commerce export uses group-variant IDs; Inventory uses base-item IDs)
            if qty_csv == 0.0 and sku:
                qty_csv = csv_sales.get(sku, 0.0)
            # 3) Fallback: name (for non-Zoho CSVs)
            if qty_csv == 0.0:
                qty_csv = csv_sales.get(name.lower(), 0.0)
            vel = round(qty_csv / max(csv_days, 1), 2)
            days_stock = round(stock / vel, 1) if vel > 0 else "—"
            vel_based    = round(vel * (item_lead + safety_days)) if vel > 0 else 0
            sugg_reorder = max(vel_based, min_buffer) if vel_based > 0 else max(int(reorder), min_buffer)

        # ── Status ────────────────────────────────────────────────────────────
        if has_csv and vel > 0:
            # Mode B: velocity-based — but ALSO honour reorder_level
            ds = days_stock if isinstance(days_stock, float) else 999
            thresh = lead_time + safety_days
            if ds <= thresh or stock <= 0:
                status = "🔴 Critical"
            elif ds <= 14:
                status = "🟡 Watch"
            else:
                status = "🟢 Safe"
            # Bug 1 fix: if stock is below reorder level, never let it be Safe —
            # days-left alone is not enough; the buffer is already depleted.
            if status == "🟢 Safe" and reorder > 0 and stock < reorder:
                status = "🟡 Watch"
        else:
            # Mode A: committed_stock-based
            if stock <= 0 and committed == 0 and reorder > 0:
                status = "🔴 Critical"      # zero/negative stock with a reorder level set
            elif stock == 0 and committed == 0:
                status = "⚫ Inactive"       # truly dormant — no stock, no orders, no reorder level
            elif committed > stock:
                status = "🔴 Critical"      # can't fulfil current open orders
            elif reorder > 0 and stock < reorder:
                status = "🟡 Watch"          # below configured reorder level
            else:
                status = "🟢 Safe"

        # ── Priority score ────────────────────────────────────────────────────
        if has_csv and vel > 0:
            ds = days_stock if isinstance(days_stock, float) else 999
            priority = round(100 / max(ds, 0.1), 1) if ds < 999 else 0.0
        elif reorder > 0 and stock < reorder:
            # Bug 2 fix: zero-velocity Ghost OOS items — priority from reorder deficit
            # so they sort above healthy items, not buried at the bottom
            deficit_pct = round((reorder - stock) / max(reorder, 1) * 100, 1)
            priority = deficit_pct
        else:
            priority = round((committed / max(stock, 1)) * 100, 1) if committed > 0 else 0.0

        row: dict = {
            "Status":       status,
            "Item Name":    name,
            "SKU":          sku,
            "Vendor":       vendor,
            "Stock":        int(stock),
            "Pending Ord.": int(committed),
            "Shortfall":    int(shortfall) if shortfall > 0 else "",
            "Reorder Pt":   int(reorder),
            "Sugg.Reorder": sugg_reorder,
            "Priority":     priority,
            "_item_id":     iid,
        }
        if has_csv:
            row["Vel/Day"]   = vel
            row["Days Left"] = days_stock
        rows.append(row)

    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values("Priority", ascending=False).reset_index(drop=True)
    return df


def _ri_update_reorder_points(df: pd.DataFrame, dry_run: bool):
    """PUT /items/{id} for each row — N API calls (one per item)."""
    token = get_token()
    prog  = st.progress(0, "Updating reorder points in Zoho…")
    ok = err = 0
    rows = df.to_dict("records")
    for i, row in enumerate(rows):
        iid  = str(row.get("_item_id", "")).strip()
        name = str(row.get("Item Name", ""))
        sugg = int(row.get("Sugg.Reorder", 0))
        if not iid:
            continue
        if dry_run:
            _log(name, "UPDATE", "🔬 Dry Run", iid, f"Reorder level → {sugg}")
            ok += 1
        else:
            try:
                _call_guard()
                resp = requests.put(
                    f"{API_BASE}/items/{iid}",
                    json={"organization_id": ORG_ID, "reorder_level": sugg},
                    headers=_hdrs(token), timeout=15,
                )
                _tick()
                data = resp.json()
                if data.get("code") == 0:
                    _log(name, "UPDATE", "✅ Updated", iid, f"Reorder level → {sugg}")
                    ok += 1
                else:
                    _log(name, "UPDATE", "❌ Error", iid, str(data.get("message", data)))
                    err += 1
            except Exception as _e:
                _log(name, "UPDATE", "❌ Error", iid, str(_e))
                err += 1
        prog.progress((i + 1) / max(len(rows), 1))
    prog.empty()
    if ok:
        st.success(f"✅ {ok} reorder point(s) updated in Zoho.")
    if err:
        st.error(f"❌ {err} failed — check Push Log tab.")
    st.session_state["ri_cache"] = None   # force refresh next time
    st.rerun()


# ── Vendor management helpers ──────────────────────────────────────────────────
_RI_VENDORS_HEADERS = ["Vendor Name", "Lead Time (Days)", "Contact"]


def _ri_vendors_ws():
    gc = _gs_client()
    sh = gc.open_by_key(st.secrets["google_sheets"]["sheet_id"])
    try:
        ws = sh.worksheet("ri_vendors")
    except Exception:
        ws = sh.add_worksheet("ri_vendors", rows=100, cols=3)
    if not ws.row_values(1):
        ws.append_row(_RI_VENDORS_HEADERS)
    return ws


def _ri_load_vendors(force: bool = False) -> None:
    if not force and st.session_state.get("ri_vendors_cache") is not None:
        return
    if not _gs_configured():
        st.session_state["ri_vendors_cache"] = {}
        return
    try:
        rows = _ri_vendors_ws().get_all_records()
        cache = {}
        for r in rows:
            name = str(r.get("Vendor Name", "")).strip()
            if name:
                cache[name] = {
                    "lead_time": int(r.get("Lead Time (Days)", 2) or 2),
                    "contact":   str(r.get("Contact", "") or ""),
                }
        st.session_state["ri_vendors_cache"] = cache
    except Exception:
        st.session_state["ri_vendors_cache"] = {}


def _ri_save_vendor(name: str, lead_time: int, contact: str) -> None:
    ws    = _ri_vendors_ws()
    cache = dict(st.session_state.get("ri_vendors_cache") or {})
    row   = [name, lead_time, contact]
    cells = ws.findall(name, in_column=1)
    if cells:
        ws.update(f"A{cells[0].row}:C{cells[0].row}", [row])
    else:
        ws.append_row(row)
    cache[name] = {"lead_time": lead_time, "contact": contact}
    st.session_state["ri_vendors_cache"] = cache


def _ri_save_vendors_batch(vendors: "list[dict]") -> None:
    """
    Upsert multiple vendors in ONE sheet open + ONE read.
    vendors: list of {"name": str, "lead_time": int, "contact": str}
    """
    ws        = _ri_vendors_ws()                        # 1 open
    all_rows  = ws.get_all_values()                     # 1 read — headers + data
    # Build row-number index: name → row index in all_rows (0-based)
    name_to_row: dict = {}
    for i, r in enumerate(all_rows):
        if i == 0:
            continue   # skip header
        cell_name = str(r[0]).strip() if r else ""
        if cell_name:
            name_to_row[cell_name] = i  # 0-based

    updates: list = []      # for batch_update
    appends: list = []      # rows to append at the end
    cache = dict(st.session_state.get("ri_vendors_cache") or {})

    for v in vendors:
        name      = v["name"]
        lead_time = v["lead_time"]
        contact   = v.get("contact", "")
        row_data  = [name, lead_time, contact]
        if name in name_to_row:
            sheet_row = name_to_row[name] + 1   # 1-based sheet row
            updates.append({
                "range":  f"A{sheet_row}:C{sheet_row}",
                "values": [row_data],
            })
        else:
            appends.append(row_data)
        cache[name] = {"lead_time": lead_time, "contact": contact}

    if updates:
        ws.batch_update(updates)         # 1 write for all updates
    for row_data in appends:
        ws.append_row(row_data)          # 1 write per new vendor (rare)

    st.session_state["ri_vendors_cache"] = cache


def _ri_delete_vendor(name: str) -> None:
    ws    = _ri_vendors_ws()
    cache = dict(st.session_state.get("ri_vendors_cache") or {})
    for cell in reversed(ws.findall(name, in_column=1)):
        ws.delete_rows(cell.row)
    cache.pop(name, None)
    st.session_state["ri_vendors_cache"] = cache
    iv = dict(st.session_state.get("ri_item_vendor_cache") or {})
    for iid, v in list(iv.items()):
        if v == name:
            iv.pop(iid)
    st.session_state["ri_item_vendor_cache"] = iv



def _ri_sync_tk() -> dict:
    """Toolkit for sales_sync.py (keeps that module independent of this file)."""
    def _gs_open():
        return _gs_client().open_by_key(st.secrets["google_sheets"]["sheet_id"])
    return {
        "api_base": API_BASE, "org_id": ORG_ID, "hdrs": _hdrs, "call_guard": _call_guard, "tick": _tick,
        "gs_ready": _gs_configured, "gs_open": _gs_open, "session": st.session_state,
    }



_RI_NEW_HEADERS = ["ItemID", "Name", "LaunchDate"]


def _ri_new_items_load() -> dict:
    """item_id -> launch date (iso). Google Sheet 'ri_new_items' if configured, else session only."""
    ss = st.session_state
    if ss.get("ri_new_items") is not None:
        return ss["ri_new_items"]
    out: dict = {}
    if _gs_configured():
        try:
            sh = _gs_client().open_by_key(st.secrets["google_sheets"]["sheet_id"])
            try:
                ws = sh.worksheet("ri_new_items")
            except Exception:
                ws = sh.add_worksheet("ri_new_items", rows=200, cols=3)
                ws.append_row(_RI_NEW_HEADERS)
            for r in ws.get_all_records():
                if r.get("ItemID") and r.get("LaunchDate"):
                    out[str(r["ItemID"])] = str(r["LaunchDate"])
        except Exception:
            pass
    ss["ri_new_items"] = out
    return out


def _ri_new_items_save(mapping: dict, names: dict):
    st.session_state["ri_new_items"] = mapping
    if not _gs_configured():
        return
    sh = _gs_client().open_by_key(st.secrets["google_sheets"]["sheet_id"])
    try:
        ws = sh.worksheet("ri_new_items")
    except Exception:
        ws = sh.add_worksheet("ri_new_items", rows=200, cols=3)
    ws.clear()
    ws.append_rows([_RI_NEW_HEADERS] + [[k, names.get(k, ""), v] for k, v in mapping.items()],
                   value_input_option="RAW")


def _ri_simple_order_list(df: pd.DataFrame, vendor_lead_times: dict, lead_time: int, safety_days: int):
    """Simple view: which BASE items to order, how many, and how urgent."""
    st.markdown("### 🛒 What to order")
    if "Vel/Day" not in df.columns:
        st.info("To see the order list, sync sales first: open **☁️ Sync sales from Zoho** above -> "
                "Sync new orders -> Use synced data for restock -> Fetch Stock Data.")
        return
    meta = st.session_state.get("ri_demand_meta") or {}
    window = int(st.session_state.get("ri_sync_days_used", 30))
    new_map = _ri_new_items_load()
    names_by_id = {str(r["_item_id"]): r["Item Name"] for _, r in df.iterrows()}

    with st.expander(f"🆕 New items - tell me how many days they have been selling"
                     + (f" ({len(new_map)} saved)" if new_map else "")):
        st.caption("A new item has not had a full window of sales yet, so its speed looks too low. "
                   "Enter how many days it has been on sale and I will divide by that instead.")
        today = date.today()
        cur = pd.DataFrame([{"Item": names_by_id[i], "Days selling": (today - date.fromisoformat(d)).days + 1}
                            for i, d in new_map.items() if i in names_by_id])
        if cur.empty:
            cur = pd.DataFrame({"Item": pd.Series(dtype="str"), "Days selling": pd.Series(dtype="int")})
        ed = st.data_editor(
            cur, num_rows="dynamic", hide_index=True, use_container_width=True, key="ri_new_editor",
            column_config={
                "Item": st.column_config.SelectboxColumn("Item", options=sorted(names_by_id.values()), required=True),
                "Days selling": st.column_config.NumberColumn("Days selling", min_value=1, max_value=max(window - 1, 1),
                                                              step=1, required=True)})
        if st.button("💾 Save new items", key="ri_new_save"):
            id_by_name = {v: k for k, v in names_by_id.items()}
            mapping = {id_by_name[r["Item"]]: (today - timedelta(days=int(r["Days selling"]) - 1)).isoformat()
                       for _, r in ed.dropna().iterrows() if r["Item"] in id_by_name}
            try:
                _ri_new_items_save(mapping, names_by_id)
                st.success(f"Saved {len(mapping)} new item(s).")
                st.rerun()
            except Exception as e:
                st.error(f"Could not save: {e}")

    cover = st.slider("Stock up to how many days of sales?", 7, 60, 21, key="ri_cover_days",
                      help="When an item is ordered, order enough to last this many days.")
    rows = []
    for _, r in df.iterrows():
        vel = float(r.get("Vel/Day") or 0)
        if vel <= 0:
            continue
        iid_ = str(r.get("_item_id", ""))
        new_note = ""
        if iid_ in new_map:
            sold_days = (date.today() - date.fromisoformat(new_map[iid_])).days + 1
            if sold_days < window:
                vel = vel * window / max(sold_days, 3)          # units / days actually on sale (min 3)
                new_note = f"New item ({sold_days} days)"
        stock = float(r["Stock"])
        lead = int(vendor_lead_times.get(r.get("Vendor", ""), lead_time))
        trigger = lead + safety_days                     # order when stock lasts less than this many days
        days_left = stock / vel
        if days_left > trigger + 7:
            continue
        qty = vel * cover - stock
        qty = int(qty) + (1 if qty > int(qty) else 0)
        if qty <= 0:
            continue
        m = meta.get(str(r.get("_item_id", ""))) or {}
        rows.append({
            "Urgency":   "🔴 Order now" if days_left <= trigger else "🟡 This week",
            "Item":      r["Item Name"],
            "Vendor":    r.get("Vendor", "") or "",
            "In stock":  int(stock),
            "Sells/day": round(vel, 1),
            "Lasts (days)": round(days_left, 1),
            "Order qty": qty,
            "Note":      new_note or ("Sales are spiky - order less" if m.get("xyz") == "Z"
                                      else ("Top seller" if m.get("abc") == "A" else "")),
            "_d": days_left,
        })
    if not rows:
        st.success("Nothing to order right now - every selling item has enough stock.")
        return
    out = pd.DataFrame(rows)
    out["_u"] = (out["Urgency"] != "🔴 Order now").astype(int)       # 0 = order now, 1 = this week
    out = out.sort_values(["_u", "_d"]).drop(columns=["_u", "_d"])
    n_now = int((out["Urgency"] == "🔴 Order now").sum())
    st.caption(f"{n_now} to order now, {len(out) - n_now} this week. Pack items are not listed - orders are for base items only.")
    st.dataframe(out, hide_index=True, use_container_width=True)
    st.download_button("⬇️ Download order list (CSV)", out.sort_values(["Vendor", "Lasts (days)"]).to_csv(index=False),
                       file_name="order_list.csv", mime="text/csv", key="ri_order_dl")


def _ri_sales_sync_panel(token_fn):
    """☁️ Pull sales straight from Zoho (no CSV). Feeds the same velocity logic as the CSV upload."""
    try:
        import sales_sync
    except Exception as e:
        st.error(f"Could not load sales_sync.py: {e}")
        return
    ss = st.session_state
    with st.expander("☁️ Sync sales from Zoho (no CSV needed)", expanded=False):
        st.caption("First run: fetches your recent orders in batches (resumable). After that only NEW orders are fetched. "
                   "Packs are converted into base-item demand, and one-off spikes are capped.")
        c1, c2, c3 = st.columns([1, 1, 1])
        days = c1.selectbox("Demand window", [30, 60, 90], index=0, key="ri_sync_days")
        cap = c2.toggle("Cap spikes", value=True, key="ri_sync_cap",
                        help="Each day is capped at 4x that item's typical sales day, so a viral day or one bulk order "
                             "doesn't inflate the reorder point.")
        batch = c3.number_input("Orders per click", 20, 300, 120, 20, key="ri_sync_batch")
        b1, b2 = st.columns(2)
        run_sync = b1.button("🔄 Sync new orders", key="ri_sync_go", type="primary")
        run_calc = b2.button("📈 Use synced data for restock", key="ri_sync_calc")
        tk = _ri_sync_tk()
        try:
            if run_sync:
                bar = st.progress(0.0, "Starting...")
                res = sales_sync.sync_orders(tk, token_fn(), date.today() - timedelta(days=int(days)),
                                             limit=int(batch), progress=lambda f, t: bar.progress(min(f, 1.0), t))
                bar.empty()
                st.success(f"Fetched {res['fetched']} orders ({res['lines_saved']} lines). "
                           f"{res['remaining']} still to fetch" + (" - click again to continue." if res["remaining"] else "."))
                if res["stopped"]:
                    st.warning(f"Paused: {res['stopped']}")
                if res["errors"]:
                    st.warning(f"{res['errors']} orders failed and will be retried next time.")
            if run_calc:
                with st.spinner("Calculating demand..."):
                    rows = sales_sync.load_store(tk)
                    if not rows:
                        st.warning("No synced orders yet - click 'Sync new orders' first.")
                    else:
                        _bar2 = st.progress(0.0, "Mapping packs to base items...")
                        cmap = sales_sync.ensure_composites(tk, token_fn(), rows,
                                                            progress=lambda f, t: _bar2.progress(min(f, 1.0), t))
                        _bar2.empty()
                        _left = int(ss.get("ri_comp_unmapped", 0))
                        if _left:
                            st.warning(f"{_left} packs still need mapping - click 'Use synced data' again.")
                        dem = sales_sync.build_demand(rows, cmap, int(days), cap=cap,
                                                      comp_ids=ss.get("ri_comp_ids") or set())
                        ss["ri_sync_sales"] = {k: v["units"] for k, v in dem.items()}
                        ss["ri_sync_days_used"] = int(days)  # not a widget key (widget keys can't be assigned after creation)
                        ss["ri_demand_meta"] = dem
                        ss["ri_incoming"] = {}      # open-PO read postponed (needs purchaseorders.READ scope)
                        st.success(f"Demand ready for {len(dem)} items. Now click 'Fetch Stock Data' below / scroll to the ranking.")
        except Exception as e:
            st.error(f"Sync failed: {e}")


def tab_restock_intelligence(auth_ok: bool, dry_run: bool):
    st.subheader("📊 Restock Intelligence")

    if not auth_ok:
        st.warning("⚠️ Connect Zoho credentials first (sidebar).")
        return

    # Load vendor lead-time config from GSheets (once per session)
    _ri_load_vendors()

    # ── Upload bar (always visible at top) ────────────────────────────────────
    uc1, uc2 = st.columns(2)
    with uc1:
        items_export_file = st.file_uploader(
            "📦 Zoho Items Export CSV",
            type=["csv"], key="ri_items_export_upload",
            help=(
                "Zoho Inventory → Items → Export. "
                "Loads Preferred Vendor for every item — no API calls, no rate limits."
            ),
        )
        if items_export_file:
            try:
                export_map = _ri_parse_items_export(items_export_file)
                st.session_state["ri_item_vendor_cache"] = export_map
                st.success(f"✅ Vendor info loaded for {len(export_map) // 2} items.")
            except Exception as _e:
                st.error(f"Parse error: {_e}")
        elif st.session_state.get("ri_item_vendor_cache"):
            n = len(st.session_state["ri_item_vendor_cache"]) // 2
            st.caption(f"📦 Items export active — {n} items mapped to vendors.")

    with uc2:
        sales_csv_file = st.file_uploader(
            "📈 Sales by Item CSV",
            type=["csv"], key="ri_csv_upload",
            help="Zoho Inventory → Reports → Sales by Item → Export.",
        )
        csv_days_inp = st.number_input(
            "Report covers (days)", min_value=1, max_value=365,
            value=st.session_state.get("ri_csv_days", 30), step=1, key="ri_csv_days",
        )
        if sales_csv_file is not None:
            try:
                csv_sales_parsed = _ri_parse_sales_csv(sales_csv_file)
                st.session_state["ri_csv_sales"] = csv_sales_parsed
                st.success(f"✅ Velocity loaded for {len(csv_sales_parsed)} items.")
            except Exception as _ce:
                st.error(f"CSV parse error: {_ce}")
        elif st.session_state.get("ri_csv_sales"):
            n = len(st.session_state["ri_csv_sales"])
            d = st.session_state.get("ri_csv_days", 30)
            st.caption(f"📈 Velocity active — {n} items over {d} days.")

    st.divider()

    # ── Settings (compact inline row) ─────────────────────────────────────────
    s1, s2, s3 = st.columns(3)
    with s1:
        st.number_input(
            "Lead Time (days)", min_value=1, max_value=30,
            value=st.session_state.get("ri_lead_time", 2),
            step=1, key="ri_lead_time",
            help="Days from order placed to stock arriving.",
        )
    with s2:
        st.number_input(
            "Safety Buffer (days)", min_value=1, max_value=30,
            value=st.session_state.get("ri_safety_days", 3),
            step=1, key="ri_safety_days",
            help="Extra buffer days on top of lead time.",
        )
    with s3:
        st.number_input(
            "Min Stock Buffer (units)", min_value=0, max_value=500,
            value=st.session_state.get("ri_min_buffer", 20),
            step=5, key="ri_min_buffer",
            help="Minimum units always kept in stock. Sugg.Reorder = max(velocity formula, this).",
        )

    # ── Vendor lead times expander ────────────────────────────────────────────
    vendors_cache = st.session_state.get("ri_vendors_cache") or {}
    with st.expander(
        f"🏭 Vendor Lead Times — {len(vendors_cache)} configured",
        expanded=not vendors_cache,
    ):
        if not _gs_configured():
            st.warning("Google Sheets not configured. Set up in Tab 6 first.")
        else:
            vm_left, vm_right = st.columns([2, 3])

            with vm_left:
                st.caption(
                    "Fetch vendors from Zoho Inventory, set lead times, then save. "
                    "Each item's Sugg.Reorder will use its vendor's lead time."
                )
                if st.button("🔄 Fetch Vendors from Zoho", key="ri_vfetch"):
                    with st.spinner("Fetching vendors from Zoho…"):
                        zoho_vendors = _ri_fetch_zoho_vendors(get_token())
                    st.session_state["ri_zoho_vendors_raw"] = zoho_vendors
                    if not zoho_vendors:
                        st.warning("No vendors found. Add contacts with type 'Vendor' in Zoho Inventory first.")

                zoho_vendors_raw = st.session_state.get("ri_zoho_vendors_raw", [])
                if zoho_vendors_raw:
                    st.markdown("**Set lead times & save:**")
                    for i, zv in enumerate(zoho_vendors_raw):
                        vname = zv["name"]
                        contact_hint = zv["phone"] or zv["email"] or ""
                        existing_lt = (vendors_cache.get(vname) or {}).get("lead_time", 2)
                        row_cols = st.columns([3, 2])
                        with row_cols[0]:
                            st.markdown(
                                f"**{vname}**"
                                + (f"  \n`{contact_hint}`" if contact_hint else "")
                            )
                        with row_cols[1]:
                            lt_val = st.number_input(
                                "Lead days", min_value=0, max_value=60,
                                value=existing_lt, step=1,
                                key=f"ri_vlt_{i}", label_visibility="collapsed",
                            )
                        st.session_state[f"ri_vlt_val_{vname}"] = int(lt_val)

                    if st.button("💾 Save All Vendors", key="ri_vsave_all", type="primary"):
                        batch = [
                            {
                                "name":      zv["name"],
                                "lead_time": st.session_state.get(f"ri_vlt_val_{zv['name']}", 2),
                                "contact":   zv["phone"] or zv["email"] or "",
                            }
                            for zv in zoho_vendors_raw
                        ]
                        with st.spinner("Saving to Google Sheets…"):
                            _ri_save_vendors_batch(batch)
                        st.success(f"✅ {len(batch)} vendor(s) saved.")
                        st.session_state.pop("ri_zoho_vendors_raw", None)
                        st.rerun()

                st.divider()
                del_opts = list(vendors_cache.keys())
                if del_opts:
                    to_del = st.selectbox("Remove vendor:", ["—"] + del_opts, key="ri_vdel")
                    if to_del != "—" and st.button("🗑️ Remove", key="ri_vdelbtn"):
                        with st.spinner("Deleting…"):
                            _ri_delete_vendor(to_del)
                        st.rerun()

            with vm_right:
                st.markdown("**Configured Vendors**")
                if not vendors_cache:
                    st.caption("Fetch from Zoho on the left to get started.")
                else:
                    st.dataframe(
                        pd.DataFrame([
                            {"Vendor": k, "Lead Time (days)": v["lead_time"], "Contact": v["contact"]}
                            for k, v in vendors_cache.items()
                        ]),
                        use_container_width=True, hide_index=True,
                    )

    _ri_sales_sync_panel(get_token)

    # ── Fetch ─────────────────────────────────────────────────────────────────
    fc1, fc2 = st.columns([2, 5])
    with fc1:
        fetch_btn = st.button("🔄 Fetch Stock Data", type="primary", use_container_width=True)
    with fc2:
        ri_cache = st.session_state.get("ri_cache")
        if ri_cache:
            st.caption(f"Last fetched: **{ri_cache['fetched_at']}** · Click to refresh")
        else:
            st.caption("Fetches all active items + item group variants from Zoho.")

    if fetch_btn:
        with st.spinner("Fetching items from Zoho (items + item groups)…"):
            try:
                items = _ri_fetch_items(get_token())
                st.session_state["ri_cache"] = {
                    "items":      items,
                    "fetched_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
                }
                st.rerun()
            except Exception as _e:
                st.error(f"Fetch failed: {_e}")

    ri_cache = st.session_state.get("ri_cache")
    if not ri_cache:
        return

    # ── Compute ───────────────────────────────────────────────────────────────
    lead_time         = int(st.session_state.get("ri_lead_time",   2))
    safety_days       = int(st.session_state.get("ri_safety_days", 3))
    min_buffer        = int(st.session_state.get("ri_min_buffer",  20))
    csv_sales         = st.session_state.get("ri_csv_sales")
    csv_days          = int(st.session_state.get("ri_csv_days",    30))
    if st.session_state.get("ri_sync_sales"):           # synced Zoho demand wins over a CSV upload
        csv_sales = st.session_state["ri_sync_sales"]
        csv_days  = int(st.session_state.get("ri_sync_days_used", 30))
    item_vendor_cache = st.session_state.get("ri_item_vendor_cache") or {}
    vendor_lead_times = {n: v["lead_time"] for n, v in vendors_cache.items()}

    _comp_ids = {str(x) for x in (st.session_state.get("ri_comp_ids") or set())}
    _hide_names = st.checkbox("Also hide items whose name ends in 'pack N' / 'pair N' (packs)", value=True,
                              key="ri_hide_pack_names")
    _pack_re = re.compile(r"\b(pack|pair)\s*(of\s*)?\d+\s*$", re.I)
    _items_base = [i for i in ri_cache["items"]
                   if not i.get("is_combo_product") and str(i.get("item_id", "")) not in _comp_ids
                   and not (_hide_names and _pack_re.search(str(i.get("name", "")).strip()))]
    df = _ri_compute(
        _items_base, lead_time, safety_days,
        csv_sales=csv_sales, csv_days=csv_days, min_buffer=min_buffer,
        item_vendor_map=item_vendor_cache,
        vendor_lead_times=vendor_lead_times,
    )

    if df.empty:
        st.info("No active items found in Zoho Inventory.")
        return

    # ── Synced-demand enrichment: ABC / XYZ, spike-adjusted, incoming PO, inventory position ──
    _meta = st.session_state.get("ri_demand_meta") or {}
    _inc  = st.session_state.get("ri_incoming") or {}
    if _meta or _inc:
        df["ABC"]      = df["_item_id"].map(lambda i: (_meta.get(str(i)) or {}).get("abc", ""))
        df["XYZ"]      = df["_item_id"].map(lambda i: (_meta.get(str(i)) or {}).get("xyz", ""))
        df["Raw Sold"] = df["_item_id"].map(lambda i: (_meta.get(str(i)) or {}).get("raw", 0.0))
        df["Incoming"] = df["_item_id"].map(lambda i: float(_inc.get(str(i), 0.0)))
        df["Position"] = df["Stock"].astype(float) + df["Incoming"] - df["Pending Ord."].astype(float)
        # items whose position already covers the suggested reorder level are "on order"
        _cov = (df["Incoming"] > 0) & (df["Position"] >= df["Sugg.Reorder"].astype(float)) \
               & df["Status"].isin(["🔴 Critical", "🟡 Watch"])
        df.loc[_cov, "Status"] = "📦 On order"

    _ri_simple_order_list(df, vendor_lead_times, lead_time, safety_days)
    if not st.toggle("🔧 Show detailed table (advanced)", value=False, key="ri_show_detail"):
        return
    st.divider()

    # ── Summary metrics ────────────────────────────────────────────────────────
    n_critical = int((df["Status"] == "🔴 Critical").sum())
    n_watch    = int((df["Status"] == "🟡 Watch").sum())
    n_safe     = int((df["Status"] == "🟢 Safe").sum())
    n_inactive = int((df["Status"] == "⚫ Inactive").sum())

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("🔴 Critical", n_critical, help="Open orders exceed stock")
    m2.metric("🟡 Watch",    n_watch,    help="Stock below reorder level")
    m3.metric("🟢 Safe",     n_safe,     help="Stock healthy")
    m4.metric("⚫ Inactive", n_inactive, help="No stock, no pending orders")

    st.divider()

    # ── Filter + table ─────────────────────────────────────────────────────────
    fa, fb = st.columns([3, 2])
    with fa:
        search_q = st.text_input(
            "🔍 Search items", value="", placeholder="e.g. Fancy Swan, wire, kundan…",
            key="ri_search", label_visibility="collapsed",
        )
    with fb:
        all_statuses = sorted(df["Status"].unique().tolist())
        default_show = [s for s in all_statuses if s in ("🔴 Critical", "🟡 Watch")]
        show = st.multiselect("Show status:", all_statuses, default=default_show, key="ri_filter")

    disp = df.copy()
    if search_q:
        q = search_q.strip().lower()
        disp = disp[
            disp["Item Name"].str.lower().str.contains(q, na=False) |
            disp["SKU"].astype(str).str.lower().str.contains(q, na=False)
        ]
    elif show:
        disp = disp[disp["Status"].isin(show)]

    _PO_HIDE_REASONS = [
        "Placeholder (old name)",
        "Coming Soon",
        "Discontinued",
        "Out of Season",
        "Other",
    ]
    po_hidden: dict = st.session_state.get("ri_po_hidden") or {}

    # Pre-populate Hide? from current hidden state
    disp.insert(0, "Hide?", disp["_item_id"].isin(po_hidden))

    vendor_opts   = [""] + list(vendors_cache.keys())
    editable_cols = {"Hide?", "Vendor"}
    view_cols     = ["Hide?", "Vendor"] + [
        c for c in disp.columns if not c.startswith("_") and c not in editable_cols
    ]
    # ABC / XYZ right next to the item name (easy to see), hide empty PO columns
    if "ABC" in view_cols:
        view_cols = [c for c in view_cols if c not in ("ABC", "XYZ")]
        _i = view_cols.index("Item Name") + 1 if "Item Name" in view_cols else len(view_cols)
        view_cols[_i:_i] = ["ABC", "XYZ"]
        if not (st.session_state.get("ri_incoming") or {}):
            view_cols = [c for c in view_cols if c not in ("Incoming", "Position")]
    else:
        st.info("ABC / XYZ classes appear after you sync: open **☁️ Sync sales from Zoho** above → "
                "**Sync new orders** → **Use synced data for restock**, then Fetch Stock Data again.")
    disabled_cols = [c for c in view_cols if c not in editable_cols]

    col_cfg: dict = {
        "Hide?":        st.column_config.CheckboxColumn("Hide?",        width=60),
        "Vendor":       st.column_config.SelectboxColumn(
                            "Vendor", options=vendor_opts, width=140,
                            help="Assign vendor — their lead time applies to Sugg.Reorder"),
        "Status":       st.column_config.TextColumn("Status",           width=120),
        "Item Name":    st.column_config.TextColumn("Item Name",        width=210),
        "SKU":          st.column_config.TextColumn("SKU",              width=100),
        "Stock":        st.column_config.NumberColumn("Stock",          width=70),
        "Pending Ord.": st.column_config.NumberColumn("Pending Ord.",   width=100,
                        help="Units in confirmed open orders (committed stock)"),
        "Shortfall":    st.column_config.TextColumn("Shortfall",        width=85,
                        help="Units you can't ship from current stock"),
        "Reorder Pt":   st.column_config.NumberColumn("Reorder Pt",    width=95),
        "Sugg.Reorder": st.column_config.NumberColumn("Sugg.Reorder",  width=110),
        "Priority":     st.column_config.NumberColumn("Priority",       width=80),
    }
    if "ABC" in df.columns:
        col_cfg["ABC"] = st.column_config.TextColumn("ABC", width=50, help="A = top 80% of revenue, B = next 15%, C = last 5%")
        col_cfg["XYZ"] = st.column_config.TextColumn("XYZ", width=50, help="X steady, Y uneven, Z erratic weekly sales")
        col_cfg["Raw Sold"] = st.column_config.NumberColumn("Raw Sold", width=80, help="Units sold before the spike cap")
    if csv_sales:
        col_cfg["Vel/Day"]   = st.column_config.NumberColumn("Vel/Day",  width=80)
        col_cfg["Days Left"] = st.column_config.TextColumn("Days Left",  width=80)

    edited = st.data_editor(
        disp,
        column_order=view_cols,
        column_config=col_cfg,
        disabled=disabled_cols,
        use_container_width=True,
        hide_index=True,
        key="ri_main_table",
    )

    # ── Hide action bar (below table) ─────────────────────────────────────────
    checked_mask = edited["Hide?"] == True
    n_checked    = int(checked_mask.sum())
    n_hidden     = len(po_hidden)

    ab1, ab2, ab3 = st.columns([2, 2, 3])
    with ab1:
        hide_reason = st.selectbox(
            "Reason for hiding:",
            _PO_HIDE_REASONS,
            key="ri_hide_reason",
            label_visibility="collapsed",
            disabled=n_checked == 0,
        )
    with ab2:
        if st.button(
            f"🙈 Hide {n_checked} selected" if n_checked else "🙈 Hide Selected",
            key="ri_hide_apply",
            type="primary",
            disabled=n_checked == 0,
        ):
            new_hidden = dict(po_hidden)
            for _, row in edited[checked_mask].iterrows():
                new_hidden[row["_item_id"]] = hide_reason
            st.session_state["ri_po_hidden"] = new_hidden
            st.rerun()
    with ab3:
        if n_hidden:
            hidden_names = [
                next(
                    (i.get("name", iid) for i in (ri_cache.get("items") or [])
                     if str(i.get("item_id", "")) == iid),
                    iid,
                )
                for iid in po_hidden
            ]
            st.caption(
                f"🙈 **{n_hidden} hidden from PO:** {', '.join(hidden_names[:3])}"
                + (f" +{n_hidden - 3} more" if n_hidden > 3 else "")
                + " — uncheck & re-apply to restore, or "
            )

    if n_hidden:
        if st.button("↩️ Unhide All", key="ri_unhide_all"):
            st.session_state["ri_po_hidden"] = {}
            st.rerun()

    # ── Vendor override (session only — CSV is source of truth) ───────────────
    orig_vendor = disp["Vendor"].fillna("").tolist()
    new_vendor  = edited["Vendor"].fillna("").tolist()
    vendor_changes: dict = {}
    for idx, (orig, new_v) in enumerate(zip(orig_vendor, new_vendor)):
        if orig != new_v:
            iid   = edited.iloc[idx]["_item_id"]
            new_v = str(new_v or "").strip()
            vendor_changes[iid] = new_v
    if vendor_changes:
        if st.button(
            f"💾 Apply {len(vendor_changes)} vendor change(s)",
            key="ri_save_vendor_assign", type="primary",
        ):
            iv = dict(st.session_state.get("ri_item_vendor_cache") or {})
            for iid, vname in vendor_changes.items():
                iv[iid] = vname
                for item in (ri_cache.get("items") or []):
                    if str(item.get("item_id", "")) == iid:
                        item["vendor_name"] = vname
            st.session_state["ri_item_vendor_cache"] = iv
            st.success("✅ Vendor updated for this session.")
            st.rerun()
    else:
        st.caption("📌 Edit the **Vendor** column to assign, or re-upload the Items Export CSV to bulk-load.")

    # ── Purchase Order Draft ───────────────────────────────────────────────────
    urgent_all = df[df["Status"].isin(["🔴 Critical", "🟡 Watch"])].copy()
    if not urgent_all.empty:
        st.divider()
        st.subheader("🛒 Purchase Order Draft")

        # Filter out items hidden via the main table checkboxes
        po_hidden = st.session_state.get("ri_po_hidden") or {}
        urgent = urgent_all[~urgent_all["_item_id"].isin(po_hidden)].copy()

        if urgent.empty:
            st.info("All urgent items are hidden from PO. Uncheck them in the table above to restore.")
        else:
            def _build_po(rows: pd.DataFrame) -> pd.DataFrame:
                po_cols = ["Item Name", "SKU", "Vendor", "Stock", "Pending Ord.", "Shortfall",
                           "Reorder Pt", "Sugg.Reorder", "Status"]
                po = rows[[c for c in po_cols if c in rows.columns]].copy()
                if csv_sales and "Vel/Day" in rows.columns:
                    po["Vel/Day"]   = rows["Vel/Day"]
                    po["Order Qty"] = (
                        rows["Vel/Day"] * (lead_time + safety_days + 14)
                    ).round().clip(lower=1).astype(int)
                else:
                    po["Order Qty"] = rows.apply(
                        lambda r: max(
                            int(r["Sugg.Reorder"]) if r["Sugg.Reorder"] else 0,
                            int(r["Shortfall"]) if r["Shortfall"] != "" else 0,
                            1,
                        ),
                        axis=1,
                    )
                return po

            today_str = date.today().isoformat()

            all_vendors_in_po  = sorted(urgent["Vendor"].fillna("").unique().tolist())
            named_vendors      = [v for v in all_vendors_in_po if v]
            unassigned_present = "" in all_vendors_in_po or urgent["Vendor"].isna().any()

            tab_labels = [f"🏭 {v}" for v in named_vendors]
            if unassigned_present:
                tab_labels.append("❓ Unassigned")
            tab_labels.append("📋 All Items")

            po_tabs = st.tabs(tab_labels)
            tab_idx = 0

            for vendor in named_vendors:
                vinfo  = vendors_cache.get(vendor, {})
                vlt    = vinfo.get("lead_time", lead_time)
                vcont  = vinfo.get("contact", "")
                v_rows = urgent[urgent["Vendor"] == vendor].copy()
                po     = _build_po(v_rows)
                with po_tabs[tab_idx]:
                    st.caption(
                        f"**{vendor}** · Lead time: **{vlt} days**"
                        + (f" · Contact: {vcont}" if vcont else "")
                    )
                    st.dataframe(po, use_container_width=True, hide_index=True)
                    st.download_button(
                        f"📥 Download PO — {vendor}",
                        po.to_csv(index=False).encode("utf-8"),
                        f"PO_{vendor.replace(' ', '_')}_{today_str}.csv",
                        "text/csv",
                        key=f"ri_po_dl_{vendor}",
                    )
                tab_idx += 1

            if unassigned_present:
                u_rows = urgent[urgent["Vendor"].fillna("") == ""].copy()
                po     = _build_po(u_rows)
                with po_tabs[tab_idx]:
                    st.caption("⚠️ These items have no vendor assigned. Edit the Vendor column above.")
                    st.dataframe(po, use_container_width=True, hide_index=True)
                    st.download_button(
                        "📥 Download PO — Unassigned",
                        po.to_csv(index=False).encode("utf-8"),
                        f"PO_Unassigned_{today_str}.csv",
                        "text/csv",
                        key="ri_po_dl_unassigned",
                    )
                tab_idx += 1

            po_all = _build_po(urgent)
            with po_tabs[tab_idx]:
                st.caption("Combined PO — all visible urgent items across all vendors.")
                st.dataframe(po_all, use_container_width=True, hide_index=True)
                st.download_button(
                    "📥 Download Combined PO (All Vendors)",
                    po_all.to_csv(index=False).encode("utf-8"),
                    f"PO_All_{today_str}.csv",
                    "text/csv",
                    key="ri_po_dl_all",
                )

    # ── Update reorder points in Zoho ─────────────────────────────────────────
    changed = df[df["Sugg.Reorder"] != df["Reorder Pt"]].copy()
    if not changed.empty and csv_sales:
        st.divider()
        with st.expander(
            f"🔧 Update Reorder Points in Zoho ({len(changed)} items differ)",
            expanded=False,
        ):
            st.caption(f"**{len(changed)} API calls** — one PUT per item.")
            st.dataframe(
                changed[["Item Name", "SKU", "Reorder Pt", "Sugg.Reorder", "Status"]],
                use_container_width=True, hide_index=True,
            )
            if st.button(
                f"⚡ Update {len(changed)} Reorder Point(s) in Zoho",
                type="primary", key="ri_update_btn",
            ):
                _ri_update_reorder_points(changed, dry_run)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 8 — WEBP CONVERTER
# ══════════════════════════════════════════════════════════════════════════════

def tab_webp_converter():
    """Convert PNG / JPG images to WebP — single image or batch ZIP."""
    from PIL import Image as _PILImage, ImageOps as _PILImageOps

    st.header("🖼️ WebP Converter")
    st.caption(
        "Convert PNG or JPG images to WebP for faster website loading. "
        "Single image → download .webp. Multiple images → download ZIP."
    )

    mode = st.radio(
        "Conversion mode",
        ["🖼️ Single Image", "📁 Batch (Multiple Images)"],
        horizontal=True,
        key="wc_mode",
    )

    quality = st.slider(
        "WebP Quality",
        min_value=1, max_value=100, value=80,
        key="wc_quality",
        help="80 = recommended for product images (great quality, ~60% smaller than PNG).",
    )

    st.divider()

    # ── SINGLE IMAGE ──────────────────────────────────────────────────────────
    if mode == "🖼️ Single Image":
        uploaded = st.file_uploader(
            "Upload image — drag & drop or browse",
            type=["png", "jpg", "jpeg"],
            key="wc_single_upload",
        )

        if uploaded:
            # Read bytes once — prevents file-pointer exhaustion when PIL opens
            # the same stream that st.image() already consumed
            raw_bytes = uploaded.read()
            orig_size  = len(raw_bytes)

            # Apply EXIF rotation before showing the original preview too
            _prev_img = _PILImageOps.exif_transpose(_PILImage.open(BytesIO(raw_bytes)))
            _prev_buf = BytesIO()
            _prev_fmt = "PNG" if _prev_img.mode in ("RGBA", "LA") else "JPEG"
            _prev_img.save(_prev_buf, format=_prev_fmt)

            col_orig, col_conv = st.columns(2)
            with col_orig:
                st.caption(f"**Original:** `{uploaded.name}`  ·  {orig_size / 1024:.1f} KB")
                st.image(_prev_buf.getvalue(), use_container_width=True)

            if st.button("⚡ Convert to WebP", type="primary", key="wc_single_btn"):
                try:
                    img = _PILImage.open(BytesIO(raw_bytes))   # fresh BytesIO — no pointer issue
                    img = _PILImageOps.exif_transpose(img)     # fix phone camera EXIF rotation
                    buf = BytesIO()
                    # Preserve transparency for PNG, otherwise convert to RGB
                    if img.mode in ("RGBA", "LA"):
                        img.save(buf, format="WEBP", quality=quality, lossless=False)
                    else:
                        img.convert("RGB").save(buf, format="WEBP", quality=quality)
                    webp_bytes = buf.getvalue()

                    out_name    = os.path.splitext(uploaded.name)[0] + ".webp"
                    saving_pct  = (1 - len(webp_bytes) / orig_size) * 100

                    with col_conv:
                        st.caption(
                            f"**Converted:** `{out_name}`  ·  {len(webp_bytes) / 1024:.1f} KB"
                        )
                        st.image(webp_bytes, use_container_width=True)

                    st.success(
                        f"✅ Done!  Size reduced by **{saving_pct:.1f}%** "
                        f"({orig_size // 1024} KB → {len(webp_bytes) // 1024} KB)"
                    )
                    st.download_button(
                        label=f"⬇️ Download {out_name}",
                        data=webp_bytes,
                        file_name=out_name,
                        mime="image/webp",
                        type="primary",
                        key="wc_single_dl",
                    )
                except Exception as e:
                    st.error(f"Conversion failed: {e}")

    # ── BATCH MODE ────────────────────────────────────────────────────────────
    else:
        uploaded_files = st.file_uploader(
            "Upload images — drag & drop multiple files or browse",
            type=["png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key="wc_batch_upload",
            help="All converted files will be bundled in a ZIP named {folder}_webp.zip",
        )

        if uploaded_files:
            total_kb = sum(f.size for f in uploaded_files) / 1024
            st.caption(
                f"📁 **{len(uploaded_files)} file(s)** selected  ·  {total_kb:.1f} KB total"
            )

            folder_name = st.text_input(
                "Output name (ZIP will be saved as: {name}_webp.zip)",
                value="images",
                key="wc_folder_name",
            )

            with st.expander(f"📋 Files queued for conversion ({len(uploaded_files)})", expanded=True):
                for f in uploaded_files:
                    st.write(f"• `{f.name}` — {f.size / 1024:.1f} KB")

            if st.button("⚡ Convert All to WebP", type="primary", key="wc_batch_btn"):
                try:
                    zip_buf   = BytesIO()
                    converted = 0
                    skipped   = []
                    progress  = st.progress(0, text="Starting conversion…")

                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for i, f in enumerate(uploaded_files):
                            try:
                                img     = _PILImage.open(BytesIO(f.read()))  # BytesIO avoids pointer exhaustion
                                img     = _PILImageOps.exif_transpose(img)   # fix phone camera EXIF rotation
                                img_buf = BytesIO()
                                if img.mode in ("RGBA", "LA"):
                                    img.save(img_buf, format="WEBP", quality=quality)
                                else:
                                    img.convert("RGB").save(img_buf, format="WEBP", quality=quality)
                                out_name = os.path.splitext(f.name)[0] + ".webp"
                                zf.writestr(out_name, img_buf.getvalue())
                                converted += 1
                            except Exception as ex:
                                skipped.append(f"{f.name} ({ex})")
                            progress.progress(
                                (i + 1) / len(uploaded_files),
                                text=f"Converting {i + 1}/{len(uploaded_files)}: {f.name}",
                            )

                    zip_buf.seek(0)
                    progress.empty()
                    zip_name = f"{folder_name}_webp.zip"

                    if skipped:
                        st.warning(f"Skipped {len(skipped)} file(s): {', '.join(skipped)}")
                    st.success(f"✅ Converted {converted}/{len(uploaded_files)} images!")

                    st.download_button(
                        label=f"⬇️ Download {zip_name}",
                        data=zip_buf.getvalue(),
                        file_name=zip_name,
                        mime="application/zip",
                        type="primary",
                        key="wc_batch_dl",
                    )
                except Exception as e:
                    st.error(f"Batch conversion failed: {e}")


# ══════════════════════════════════════════════════════════════════════════════
# AI AGENT CHATBOT — Gemini-powered conversational item creator
# ══════════════════════════════════════════════════════════════════════════════

# ── Chat state constants ──────────────────────────────────────────────────────
_AC_IDLE          = "idle"
_AC_CONFIRM_BASE  = "confirm_base"
_AC_EDIT          = "edit"
_AC_ATTR_MODE     = "attr_mode"
_AC_ATTR_PRICE    = "attr_price"
_AC_ATTR_PRICE_N  = "attr_price_n"
_AC_STOCK         = "stock"
_AC_CUSTOM_N      = "custom_n"
_AC_COMP_COVER    = "comp_cover"
_AC_COMP_PRICE_N  = "comp_price_n"
_AC_CONFIRM       = "confirm"
_AC_CHECK_DUPES   = "check_dupes"
_AC_HANDLE_DUPES  = "handle_dupes"
_AC_CREATING      = "creating"
_AC_DONE          = "done"


def _secret(name: str) -> str:
    """Find a secret at top level or inside any [section] of Streamlit secrets."""
    try:
        v = st.secrets.get(name)
        if isinstance(v, str) and v.strip():
            return v.strip()
        for sec in list(st.secrets.keys()):
            sub = st.secrets[sec]
            if hasattr(sub, "get") and not isinstance(sub, str):
                v = sub.get(name)
                if isinstance(v, str) and v.strip():
                    return v.strip()
    except Exception:
        pass
    return ""


def _secret_names() -> list:
    """Names only (never values) of secrets, for diagnostics."""
    out = []
    try:
        for k in st.secrets.keys():
            sub = st.secrets[k]
            if hasattr(sub, "keys") and not isinstance(sub, str):
                out += [f"[{k}] {x}" for x in sub.keys()]
            else:
                out.append(str(k))
    except Exception:
        pass
    return out


def _gemini_configured() -> bool:
    """True if Gemini API key is set (session state input or Streamlit secrets)."""
    # 1. Check sidebar input first
    key = st.session_state.get("gemini_key_input", "").strip()
    if key and key != "YOUR_GEMINI_API_KEY_HERE":
        return True
    # 2. Fall back to Streamlit secrets
    key = _secret("gemini_api_key")
    return bool(key and key != "YOUR_GEMINI_API_KEY_HERE")


def _get_gemini_key() -> str:
    """Return the active Gemini API key (session state → secrets)."""
    key = st.session_state.get("gemini_key_input", "").strip()
    if key and key != "YOUR_GEMINI_API_KEY_HERE":
        return key
    return _secret("gemini_api_key")


def _gemini_pick_model(genai, force_refresh: bool = False) -> str:
    """Pick a currently-available Gemini Flash model for this API key.
    Override with `gemini_model` in secrets. Result is cached per session."""
    override = _secret("gemini_model")
    if override:
        return override
    if not force_refresh and st.session_state.get("gemini_model_name"):
        return st.session_state["gemini_model_name"]
    cands = []
    for m in genai.list_models():
        name = m.name.replace("models/", "")
        if "generateContent" not in getattr(m, "supported_generation_methods", []):
            continue
        if "flash" not in name or any(x in name for x in ("image", "tts", "live", "audio", "thinking", "exp")):
            continue
        ver = re.search(r"gemini-(\d+(?:\.\d+)?)", name)
        v = float(ver.group(1)) if ver else 0
        # prefer: newest version, stable over preview, plain flash over lite
        cands.append((v, "preview" not in name, "lite" not in name, name))
    if not cands:
        raise RuntimeError("No Gemini Flash model available for this API key.")
    cands.sort(reverse=True)
    st.session_state["gemini_model_name"] = cands[0][3]
    return cands[0][3]


def _ac_gemini_extract(prompt: str) -> dict:
    """Use Gemini Flash to extract structured item data from a natural language prompt."""
    import google.generativeai as genai
    genai.configure(api_key=_get_gemini_key())

    sys_p = r"""You extract inventory item data for Maharani Shrungar (imitation jewellery raw materials, Pune, India).
Return ONLY valid JSON (no markdown, no explanation):
{
  "base_name": "item name without color/attribute/variant",
  "attributes": ["Purple", "Black"],
  "sell_price": 480.0,
  "purchase_price": 250.0,
  "unit": "nos",
  "hsn": "71179090",
  "initial_stock": 0,
  "has_composites": true,
  "grouping_type": "count",
  "grouping_values": ["Pack of 6", "Pack of 12"],
  "grouping_unit": "",
  "ambiguous_units": []
}

Rules:
- base_name: strip colors/attributes. "Saraswati Pendent Purple Black" → "Saraswati Pendent", attributes=["Purple","Black"]
- sell_price / purchase_price: 0.0 if not mentioned
- unit: "nos" for beads/pendants/stones, "mtr"/"feet" for wire/thread, "g"/"kg" for weight-sold items
- hsn: default "71179090" (imitation jewellery); "50592900" for wire, "70181090" for glass beads
- has_composites: true if any packing/grouping mentioned
- grouping_type: "count" (pack of N / N-pack), "weight" (gm/kg), "length" (feet/mtr/cm), "custom" (dozen/roll/bundle/thaan), "none"
- grouping_values: normalized names e.g. "Pack of 6", "Pack of 12", "50gm", "100gm", "1kg", "5 feet", "50 feet"
- grouping_unit: "" for count, "gm" for weight, "feet"/"mtr" for length, unit name for custom
- ambiguous_units: custom unit names needing quantity clarification (dozen, roll, bundle, thaan, etc.)
- Hinglish common: "pack 6 mein dono color ke liye" = pack of 6 for all colors"""

    try:
        model = genai.GenerativeModel(_gemini_pick_model(genai))
        try:
            r = model.generate_content(f"{sys_p}\n\nInput: {prompt}")
        except Exception as e1:
            if "404" not in str(e1) and "not found" not in str(e1).lower():
                raise
            model = genai.GenerativeModel(_gemini_pick_model(genai, force_refresh=True))
            r = model.generate_content(f"{sys_p}\n\nInput: {prompt}")
        raw = re.sub(r"^```[a-z]*\n?", "", r.text.strip())
        raw = re.sub(r"\n?```$", "", raw)
        d = json.loads(raw)
        for k, v in {
            "base_name": "", "attributes": [], "sell_price": 0.0,
            "purchase_price": 0.0, "unit": "nos", "hsn": "71179090",
            "initial_stock": 0, "has_composites": False,
            "grouping_type": "none", "grouping_values": [],
            "grouping_unit": "", "ambiguous_units": [],
        }.items():
            d.setdefault(k, v)
        d["sell_price"]     = float(d["sell_price"])
        d["purchase_price"] = float(d["purchase_price"])
        d["initial_stock"]  = int(d["initial_stock"])
        return d
    except Exception as e:
        return {"error": str(e)}


def _ac_build_pack_defs(d: dict):
    """
    Build d['pack_defs'] from grouping_values.
    For weight/length, also appends the first denomination to d['base_name'].
    """
    gtype       = d.get("grouping_type", "none")
    gvalues     = d.get("grouping_values", [])
    custom_qtys = d.get("custom_unit_qtys", {})

    if not gvalues or gtype == "none":
        d["pack_defs"] = []
        return

    pack_defs = []

    if gtype == "count":
        for label in gvalues:
            nums = re.findall(r"\d+", label)
            qty  = int(nums[0]) if nums else 1
            pack_defs.append({"label": label, "qty": qty, "sell": 0.0, "purchase": 0.0})

    elif gtype in ("weight", "length"):
        if not gvalues:
            d["pack_defs"] = []
            return
        first         = gvalues[0]
        first_num_m   = re.findall(r"[\d.]+", first)
        first_val     = float(first_num_m[0]) if first_num_m else 1.0
        if gtype == "weight" and "kg" in first.lower():
            first_val = first_val * 1000
        elif gtype == "length" and "km" in first.lower():
            first_val = first_val * 1000
        # Append first denomination to base_name
        d["root_name"] = d["base_name"]          # name without the denomination, for pack names
        d["base_name"] = f"{d['base_name']} {first}".strip()
        # Remaining values become composites
        for label in gvalues[1:]:
            nums = re.findall(r"[\d.]+", label)
            val  = float(nums[0]) if nums else 1.0
            if gtype == "weight" and "kg" in label.lower():
                val = val * 1000
            elif gtype == "length" and "km" in label.lower():
                val = val * 1000
            qty = max(1, round(val / first_val))
            pack_defs.append({"label": label, "qty": qty, "sell": 0.0, "purchase": 0.0})

    elif gtype == "custom":
        for label in gvalues:
            nums       = re.findall(r"\d+", label)
            multiplier = int(nums[0]) if nums else 1
            unit_match = next(
                (u for u in custom_qtys if u.lower() in label.lower()), None
            )
            base_qty = custom_qtys.get(unit_match, 1) if unit_match else 1
            qty = multiplier * base_qty
            pack_defs.append({"label": label, "qty": qty, "sell": 0.0, "purchase": 0.0})

    d["pack_defs"] = pack_defs


def _ac_base_item_names(d: dict) -> list:
    """Return all base item names based on collected data."""
    base  = d.get("base_name", "")
    attrs = d.get("attributes", [])
    if attrs and d.get("attribute_handling") == "separate":
        return [f"{base} {a}".strip() for a in attrs]
    return [base]


def _ac_composite_defs(d: dict) -> list:
    """Return (comp_name, base_name, qty) tuples for all composites to create."""
    out   = []
    bases = _ac_base_item_names(d)
    packs = d.get("pack_defs", [])
    cover = d.get("composite_coverage", "all")
    for base in bases:
        if cover != "all" and base not in cover:
            continue
        for pk in packs:
            root = d.get("root_name")
            if root and d.get("grouping_type") in ("weight", "length") and base.startswith(d.get("base_name", "")):
                # "Glass Moti White 10gm" + pack "50gm" -> "Glass Moti White 50gm"
                cname = f"{root}{base[len(d['base_name']):]} {pk['label']}".strip()
            else:
                cname = f"{base} {pk['label']}".strip()
            out.append((cname, base, pk["qty"]))
    return out


def _ac_label_of(d: dict, comp_name: str) -> str:
    """Pack label a composite name ends with (names are no longer base+label for weight packs)."""
    for pk in d.get("pack_defs", []):
        if comp_name.endswith(pk["label"]):
            return pk["label"]
    return ""


def _ac_validate_plan(d: dict) -> list:
    """Return list of blocking error strings for the current plan."""
    errors = []
    if not d.get("base_name"):
        errors.append("Item name is missing.")
    attrs  = d.get("attributes", [])
    prices = d.get("attr_prices", {})
    if attrs and d.get("attribute_handling") == "separate":
        for a in attrs:
            px   = prices.get(a, prices.get("default", {}))
            sell = float(px.get("sell", 0))
            buy  = float(px.get("purchase", 0))
            if sell == 0:
                errors.append(f"Sell price for '{a}' is ₹0.")
            elif buy > sell:
                errors.append(f"Purchase (₹{buy}) > sell (₹{sell}) for '{a}'.")
    else:
        sell = float(d.get("sell_price", 0))
        buy  = float(d.get("purchase_price", 0))
        if sell == 0:
            errors.append("Sell price is ₹0.")
        elif buy > sell:
            errors.append(f"Purchase price (₹{buy}) > sell price (₹{sell}).")
    hsn = str(d.get("hsn", ""))
    if hsn and not re.match(r"^\d{4,8}$", hsn):
        errors.append(f"HSN '{hsn}' must be 4–8 digits.")
    for pk in d.get("pack_defs", []):
        if float(pk.get("sell", 0)) == 0:
            errors.append(f"Sell price for '{pk['label']}' is ₹0.")
    return errors


def _ac_md_table(headers: list, rows: list) -> str:
    """Markdown table for st.markdown()."""
    head = "| " + " | ".join(headers) + " |"
    sep  = "|" + "|".join(["---"] * len(headers)) + "|"
    body = ["| " + " | ".join(str(c).replace("|", "/") for c in r) + " |" for r in rows]
    return "\n".join([head, sep] + body)


def _ac_format_plan(d: dict) -> str:
    """Full plan summary as markdown tables."""
    prices = d.get("attr_prices", {})
    gtype  = d.get("grouping_type", "none")
    base   = d.get("base_name", "")

    rows = []
    for name in _ac_base_item_names(d):
        attr = name[len(base):].strip() if name.startswith(base) else ""
        px   = prices.get(attr) or prices.get("default") or {
            "sell": d.get("sell_price", 0), "purchase": d.get("purchase_price", 0)}
        rows.append([name, f"₹{px.get('sell',0):g}", f"₹{px.get('purchase',0):g}",
                     d.get("initial_stock", 0), d.get("reorder_point", 48),
                     d.get("unit", "nos"), d.get("hsn", ""), d.get("vendor") or "—"])
    out = ["📋 **Full creation plan**\n", "**1️⃣ Base items** *(created first)*\n",
           _ac_md_table(["Item", "Sell", "Buy", "Stock", "Reorder", "Unit", "HSN", "Vendor"], rows)]

    if d.get("pack_defs"):
        crow = []
        for comp_name, base_name, qty in _ac_composite_defs(d):
            lbl = _ac_label_of(d, comp_name)
            pk  = next((p for p in d["pack_defs"] if p["label"] == lbl), {})
            crow.append([comp_name, f"{qty} × {base_name}", f"₹{pk.get('sell',0):g}",
                         f"₹{pk.get('purchase',0):g}", "Kit"])
        out += ["\n**2️⃣ Composite packs** *(created after base items)*\n",
                _ac_md_table(["Composite", "Contains", "Sell", "Buy", "Type"], crow)]

    total = len(_ac_base_item_names(d)) + len(_ac_composite_defs(d))
    out.append(f"\n**Total items to create: {total}** · SKUs are auto-generated")
    errors = _ac_validate_plan(d)
    if errors:
        out.append("\n⚠️ **Fix before creating:**\n" + "\n".join(f"- ❌ {e}" for e in errors))
    return "\n".join(out)


def _ac_group_variants(d: dict, ids: dict) -> list:
    """
    Build [{"item_id","name","opts": {"Color": .., "Pack": ..}}] for grouping.
    ids: item name -> Zoho id (base items + composites that exist in Zoho).
    Pack option: "Single" for the base item (weight/length: its denomination, e.g. "10gm"),
    the pack label for composites.
    """
    base_name = d.get("base_name", "")
    gtype     = d.get("grouping_type", "none")
    gvals     = d.get("grouping_values") or []
    single    = gvals[0] if gtype in ("weight", "length") and gvals else "Single"
    split     = bool(d.get("attributes")) and d.get("attribute_handling") == "separate"
    out = []
    def color_of(item_base):
        # item_base = base item name (e.g. "Bati Money Red"); colour = text after base_name
        return item_base[len(base_name):].strip() if item_base.startswith(base_name) else ""
    for name in _ac_base_item_names(d):
        if name in ids:
            opts = {"Pack": single}
            if split:
                opts["Color"] = color_of(name).upper()      # colour options are always CAPITALS
            out.append({"item_id": ids[name], "name": name, "opts": opts})
    for comp_name, b_name, _q in _ac_composite_defs(d):
        if comp_name in ids:
            lbl = _ac_label_of(d, comp_name)
            opts = {"Pack": lbl}
            if split:
                opts["Color"] = color_of(b_name).upper()    # colour options are always CAPITALS
            out.append({"item_id": ids[comp_name], "name": comp_name, "opts": opts})
    return out


def _ac_group_problems(d: dict) -> list:
    """Validation of the grouping choice (before creation)."""
    g = d.get("group") or {}
    if g.get("mode", "none") == "none":
        return []
    probs = []
    if not str(g.get("name", "")).strip():
        probs.append("Group name is required.")
    _fake = {n: n for n in _ac_base_item_names(d)}
    _fake.update({c[0]: c[0] for c in _ac_composite_defs(d)})
    _roles = set()
    for _v in _ac_group_variants(d, _fake):
        _roles |= set(_v["opts"])
    if g["mode"] == "new":
        if "Color" in _roles and not str(g.get("attr_color", "")).strip():
            probs.append("Enter the attribute name that holds the colour (e.g. the name you use in Zoho).")
        if "Pack" in _roles and not str(g.get("attr_pack", "")).strip():
            probs.append("Enter the attribute name that holds the pack/size option.")
        _a, _b = str(g.get("attr_color", "")).strip().lower(), str(g.get("attr_pack", "")).strip().lower()
        if _a and _a == _b:
            probs.append("Colour and pack attributes must have different names.")
    else:
        amap = g.get("attr_map") or []
        gattrs = g.get("group_attrs") or []
        if len(amap) != len(gattrs) or any(r not in ("Color", "Pack") for r in amap):
            probs.append("Map each attribute of the selected group to Color or Pack.")
        elif set(amap) != _roles:
            probs.append(f"The group's attributes ({', '.join(gattrs)}) don't match what these items provide "
                         f"({', '.join(sorted(_roles))}).")
    seen = set()
    fake_ids = {n: n for n in _ac_base_item_names(d)}
    fake_ids.update({c[0]: c[0] for c in _ac_composite_defs(d)})
    for v in _ac_group_variants(d, fake_ids):
        key = tuple(sorted(v["opts"].items()))
        if key in seen:
            probs.append(f"Two items would have the same variant options: {dict(key)}")
        seen.add(key)
    if len(fake_ids) < 2:
        probs.append("Grouping needs at least 2 items.")
    return probs


def _ac_do_create(token: str, d: dict, overwrite_names: set, dry_run: bool) -> list:
    """Create all items in Zoho. Base items first, then composites. Returns list of result dicts."""
    results  = []
    id_map   = {}
    prices   = d.get("attr_prices", {})
    base_str = d.get("base_name", "")

    # ── STEP 1: Base items ───────────────────────────────────────────────────
    for name in _ac_base_item_names(d):
        attr = name[len(base_str):].strip() if name.startswith(base_str) else ""
        px   = prices.get(attr) or prices.get("default") or {
            "sell": d.get("sell_price", 0), "purchase": d.get("purchase_price", 0)
        }
        sell = float(px.get("sell", 0))
        buy  = float(px.get("purchase", 0))

        payload = {
            "name":               name,
            "sku":                str(_gen_sku()),
            "rate":               sell,
            "purchase_rate":      buy,
            "unit":               d.get("unit", "nos"),
            "hsn_or_sac":         d.get("hsn", "71179090"),
            "product_type":       "goods",
            "item_type":          "inventory",
            "initial_stock":      d.get("initial_stock", 0),
            "initial_stock_rate": sell,
            "reorder_level":      d.get("reorder_point", 48),
        }

        if dry_run:
            results.append({"name": name, "status": "🔬 Dry run", "item_id": ""})
            id_map[name] = "DRY"
            continue

        try:
            existing_id, _ = find_item(token, name)
            if existing_id:
                if name in overwrite_names:
                    r = update_item(token, existing_id, payload)
                    if r.get("code") == 0:
                        id_map[name] = existing_id
                        results.append({"name": name, "status": "♻️ Updated", "item_id": existing_id})
                    else:
                        results.append({"name": name, "status": f"❌ {r.get('message','Error')}", "item_id": ""})
                else:
                    id_map[name] = existing_id
                    results.append({"name": name, "status": "⏭️ Skipped (exists)", "item_id": existing_id})
            else:
                r = create_item(token, payload)
                if r.get("code") == 0:
                    new_id = r.get("item", {}).get("item_id", "")
                    id_map[name] = new_id
                    results.append({"name": name, "status": "✅ Created", "item_id": new_id})
                else:
                    results.append({"name": name, "status": f"❌ {r.get('message','Error')}", "item_id": ""})
            time.sleep(0.3)
        except Exception as e:
            results.append({"name": name, "status": f"❌ {e}", "item_id": ""})

    # ── STEP 2: Composite items ──────────────────────────────────────────────
    comp_ids: dict = {}
    for comp_name, base_name, qty in _ac_composite_defs(d):
        pk_label = _ac_label_of(d, comp_name)
        pk       = next((p for p in d.get("pack_defs", []) if p["label"] == pk_label), {})
        sell     = float(pk.get("sell", 0))
        buy      = float(pk.get("purchase", round(sell * 0.6, 2)))

        base_id = id_map.get(base_name)
        if not base_id:
            results.append({
                "name":    comp_name,
                "status":  f"❌ Base item '{base_name}' not created — skipping composite",
                "item_id": "",
            })
            continue

        # Same shape as Tab 2 (known to work): Kit = item_type "sales"
        payload = {
            "name":          comp_name,
            "sku":           str(_gen_sku()),
            "unit":          d.get("unit", "nos"),
            "rate":          sell,
            "purchase_rate": buy,
            "item_type":     "sales",
            "combo_type":    "kit",
            "mapped_items":  [{"item_id": base_id, "quantity": float(qty)}],
        }

        if dry_run:
            results.append({"name": comp_name, "status": "🔬 Dry run", "item_id": ""})
            continue

        try:
            existing_id, _ = find_composite(token, comp_name)
            if existing_id and comp_name not in overwrite_names:
                results.append({"name": comp_name, "status": "⏭️ Skipped (exists)", "item_id": existing_id})
                comp_ids[comp_name] = existing_id
                continue
            if existing_id and comp_name in overwrite_names:
                r = update_composite(token, existing_id, payload)
            else:
                r = create_composite(token, payload)

            if r.get("code") == 0:
                ci     = r.get("composite_item") or r.get("item") or {}
                new_id = ci.get("composite_item_id") or ci.get("item_id", "")
                results.append({"name": comp_name, "status": f"✅ Created ({qty}× base)", "item_id": new_id})
                comp_ids[comp_name] = new_id or existing_id or ""
            else:
                results.append({"name": comp_name, "status": f"❌ {r.get('message','Error')}", "item_id": ""})
            time.sleep(0.3)
        except Exception as e:
            results.append({"name": comp_name, "status": f"❌ {e}", "item_id": ""})

    # ── STEP 3: Group as variants (optional) ─────────────────────────────────
    g = d.get("group") or {}
    if g.get("mode", "none") != "none":
        gname = str(g.get("name", "")).strip()
        label = f"Item group: {gname}"
        if dry_run:
            results.append({"name": label, "status": "🔬 Dry run", "item_id": ""})
            return results
        ids = {k: v for k, v in id_map.items() if v and v != "DRY"}
        ids.update({k: v for k, v in comp_ids.items() if v})
        variants = _ac_group_variants(d, ids)
        if len(variants) < (1 if g["mode"] == "existing" else 2):
            results.append({"name": label, "status": "❌ Not enough created items to group", "item_id": ""})
            return results
        try:
            if g["mode"] == "existing":
                gid = g.get("group_id", "")
                order = list(g.get("attr_map") or [])       # role of each group attribute, in group order
                vlist = [{"item_id": v["item_id"], "options": [v["opts"].get(k, "") for k in order]}
                         for v in variants]
                res = group_items_api(token, vlist, group_name=gname, existing_group_id=gid)
            else:
                names = []
                if any("Color" in v["opts"] for v in variants):
                    names.append(str(g.get("attr_color", "")).strip())
                names.append(str(g.get("attr_pack", "")).strip())
                vlist = [{"item_id": v["item_id"],
                          "options": ([v["opts"]["Color"]] if "Color" in v["opts"] else []) + [v["opts"]["Pack"]]}
                         for v in variants]
                res = group_items_api(token, vlist, group_name=gname, attribute_names=names,
                                      unit=d.get("unit", "nos"))
            results.append({"name": label,
                            "status": (f"✅ Grouped {len(variants)} variants" if res["ok"] else f"❌ {res['message']}"),
                            "item_id": res.get("group_id", "")})
        except Exception as e:
            results.append({"name": label, "status": f"❌ {e}", "item_id": ""})

    return results


# ══════════════════════════════════════════════════════════════════════════════
# TAB 10 — AI AGENT CHATBOT
# ══════════════════════════════════════════════════════════════════════════════

def tab_ai_agent(auth_ok: bool, dry_run: bool):
    """AI Agent Chatbot — Gemini-powered conversational item creator."""

    # ── Init session state ────────────────────────────────────────────────────
    for k, v in {
        "ac_state":        _AC_IDLE,
        "ac_history":      [],
        "ac_data":         {},
        "ac_pack_queue":   [],
        "ac_attr_queue":   [],
        "ac_custom_queue": [],
        "ac_dupes":        [],
        "ac_overwrite":    set(),
    }.items():
        st.session_state.setdefault(k, v)

    # ── Header ────────────────────────────────────────────────────────────────
    st.subheader("🤖 AI Agent — Add Items by Conversation")
    if _gemini_configured():
        st.caption("✨ Gemini AI active — describe items in English, Hindi, or Marathi")
    else:
        st.warning("⚠️ Gemini not configured. Add `gemini_api_key` to Streamlit Secrets.")
        return

    if not auth_ok:
        st.warning("⚠️ Zoho not connected. Configure credentials in the sidebar.")

    col_reset, col_info = st.columns([1, 5])
    with col_reset:
        if st.button("🔄 Start over", key="ac_reset_btn"):
            for k in ["ac_state", "ac_history", "ac_data", "ac_pack_queue",
                      "ac_attr_queue", "ac_custom_queue", "ac_dupes", "ac_overwrite"]:
                st.session_state.pop(k, None)
            st.rerun()
    with col_info:
        with st.expander("💡 Example prompts", expanded=False):
            st.markdown("""
- `Saraswati Pendent purple aur black dono color ke liye, sell ₹480, purchase ₹250, pack of 6 aur pack of 12 bhi chahiye`
- `Add Glass Moti White, ₹60 sell, groups: 10gm 50gm 100gm 1kg`
- `Gear Wire 0.5mm, rate 180, groups 5 feet 50 feet 100 feet, unit feet`
- `Kundan 3mm, ₹120 sell ₹80 purchase, pack of 6 and pack of 12`
            """)

    st.divider()

    # ── Render chat history ───────────────────────────────────────────────────
    for msg in st.session_state["ac_history"]:
        with st.chat_message("user" if msg["role"] == "user" else "assistant"):
            st.markdown(msg["text"])

    # ── Helpers to append + immediately render messages ───────────────────────
    def bot(text: str):
        st.session_state["ac_history"].append({"role": "bot", "text": text})
        with st.chat_message("assistant"):
            st.markdown(text)

    def usr(text: str):
        st.session_state["ac_history"].append({"role": "user", "text": text})
        with st.chat_message("user"):
            st.markdown(text)

    state = st.session_state["ac_state"]
    d     = st.session_state["ac_data"]

    # ══════════════════════════════════════════════════════════════════════════
    # IDLE — wait for initial prompt
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_IDLE:
        with st.chat_message("assistant"):
            st.markdown(
                "What item(s) would you like to add to Zoho?\n\n"
                "Describe naturally — name, colors, sell price, purchase price, packing groups.\n"
                "I'll extract the details and guide you step by step."
            )
        prompt = st.chat_input(
            "e.g. Saraswati Pendent purple black, sell ₹480, buy ₹250, pack of 6 and 12",
            key="ac_chat_input",
        )
        if prompt:
            usr(prompt)
            with st.spinner("Gemini is reading your prompt…"):
                extracted = _ac_gemini_extract(prompt)
            if "error" in extracted:
                bot(f"⚠️ Could not parse your prompt: {extracted['error']}\n\nPlease try again with more detail.")
                st.rerun()
                return
            st.session_state["ac_data"] = extracted
            d = extracted
            nd = "⚠️ not detected"
            trows = [
                ["Item", d["base_name"] or nd],
                ["Colors / variants", ", ".join(d["attributes"]) or "—"],
                ["Sell price", f"₹{d['sell_price']:g}" if d["sell_price"] else nd],
                ["Purchase price", f"₹{d['purchase_price']:g}" if d["purchase_price"] else nd],
                ["Unit", d["unit"]], ["HSN", d["hsn"]],
                ["Packs / groups", (", ".join(d["grouping_values"]) + f" ({d.get('grouping_type','')})")
                 if d.get("grouping_values") else "—"],
            ]
            msg = ("Here's what I understood:\n\n"
                   + _ac_md_table(["Field", "Value"], trows)
                   + "\n\nDoes this look right?")
            bot(msg)
            st.session_state["ac_state"] = _AC_CONFIRM_BASE
            st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # CONFIRM_BASE — confirm or edit extracted details
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_CONFIRM_BASE:
        c1, c2 = st.columns(2)
        with c1:
            if st.button("✅ Looks correct, continue", key="ac_cb_ok"):
                usr("Looks correct, continue")
                attrs = d.get("attributes", [])
                if attrs:
                    bot(
                        f"I see **{len(attrs)} color/variant(s):** {', '.join(attrs)}\n\n"
                        "Should I create **separate items per color** (different stock per color) "
                        "or **one combined item**?"
                    )
                    st.session_state["ac_state"] = _AC_ATTR_MODE
                else:
                    bot("What is the **initial stock** quantity, reorder point, and vendor?")
                    st.session_state["ac_state"] = _AC_STOCK
                st.rerun()
        with c2:
            if st.button("✏️ Edit details first", key="ac_cb_edit"):
                usr("I want to edit the details")
                st.session_state["ac_state"] = _AC_EDIT
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # EDIT — quick edit form
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_EDIT:
        with st.form("ac_edit_form"):
            st.markdown("**Edit item details:**")
            fc1, fc2, fc3 = st.columns(3)
            with fc1:
                new_name  = st.text_input("Item name", value=d.get("base_name", ""))
                new_attrs = st.text_input(
                    "Colors/variants (comma-separated)",
                    value=", ".join(d.get("attributes", [])),
                    help="Leave blank if no variants"
                )
            with fc2:
                new_sell = st.number_input("Sell price (₹)", value=float(d.get("sell_price", 0)), min_value=0.0, step=1.0)
                new_buy  = st.number_input("Purchase price (₹)", value=float(d.get("purchase_price", 0)), min_value=0.0, step=1.0)
            with fc3:
                new_unit = st.text_input("Unit", value=d.get("unit", "nos"))
                new_hsn  = st.text_input("HSN", value=d.get("hsn", "71179090"))

            if st.form_submit_button("✅ Save and continue"):
                attrs_new = [a.strip() for a in new_attrs.split(",") if a.strip()]
                st.session_state["ac_data"].update({
                    "base_name":      new_name.strip(),
                    "attributes":     attrs_new,
                    "sell_price":     float(new_sell),
                    "purchase_price": float(new_buy),
                    "unit":           new_unit.strip(),
                    "hsn":            new_hsn.strip(),
                })
                d = st.session_state["ac_data"]
                warns = []
                if new_buy > new_sell > 0:
                    warns.append(f"⚠️ Purchase (₹{new_buy}) > sell (₹{new_sell}) — please double-check.")
                if new_sell == 0:
                    warns.append("⚠️ Sell price is ₹0.")
                usr(f"Updated: {new_name}, sell ₹{new_sell}, buy ₹{new_buy}, unit {new_unit}")
                if warns:
                    bot("\n".join(warns))
                if attrs_new:
                    bot(
                        f"I see **{len(attrs_new)} variant(s):** {', '.join(attrs_new)}\n\n"
                        "Separate items per color, or one combined item?"
                    )
                    st.session_state["ac_state"] = _AC_ATTR_MODE
                else:
                    bot("What is the **initial stock**, reorder point, and vendor?")
                    st.session_state["ac_state"] = _AC_STOCK
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # ATTR_MODE — separate variants or combined?
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_ATTR_MODE:
        c1, c2 = st.columns(2)
        with c1:
            if st.button("📦 Separate item per color", key="ac_am_sep"):
                usr("Separate item per color")
                st.session_state["ac_data"]["attribute_handling"] = "separate"
                bot(
                    f"Do all colors ({', '.join(d.get('attributes', []))}) have the "
                    f"**same sell price (₹{d['sell_price']})** and **purchase price (₹{d['purchase_price']})**?"
                )
                st.session_state["ac_state"] = _AC_ATTR_PRICE
                st.rerun()
        with c2:
            if st.button("🗂️ One combined item", key="ac_am_comb"):
                usr("One combined item")
                st.session_state["ac_data"]["attribute_handling"] = "combined"
                new_name = f"{d['base_name']} {' '.join(d.get('attributes', []))}".strip()
                st.session_state["ac_data"]["base_name"]  = new_name
                st.session_state["ac_data"]["attributes"] = []
                bot(f"Item will be created as: **{new_name}**\n\nWhat is the **initial stock**, reorder point, and vendor?")
                st.session_state["ac_state"] = _AC_STOCK
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # ATTR_PRICE — same or different prices per variant?
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_ATTR_PRICE:
        c1, c2 = st.columns(2)
        with c1:
            if st.button("✅ Yes, same price for all", key="ac_ap_same"):
                usr("Yes, same price for all")
                attr_prices = {}
                for a in d.get("attributes", []):
                    attr_prices[a] = {"sell": d["sell_price"], "purchase": d["purchase_price"]}
                attr_prices["default"] = {"sell": d["sell_price"], "purchase": d["purchase_price"]}
                st.session_state["ac_data"]["attr_prices"] = attr_prices
                bot("What is the **initial stock per color**, reorder point, and vendor?")
                st.session_state["ac_state"] = _AC_STOCK
                st.rerun()
        with c2:
            if st.button("🔢 No, different price per color", key="ac_ap_diff"):
                usr("Different price per color")
                st.session_state["ac_attr_queue"] = list(d.get("attributes", []))
                st.session_state["ac_data"]["attr_prices"] = {}
                current = st.session_state["ac_attr_queue"][0] if st.session_state["ac_attr_queue"] else ""
                bot(f"Enter prices for **{current}**:")
                st.session_state["ac_state"] = _AC_ATTR_PRICE_N
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # ATTR_PRICE_N — collect price per variant one at a time
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_ATTR_PRICE_N:
        queue = st.session_state.get("ac_attr_queue", [])
        if not queue:
            bot("Got all prices. What is the **initial stock**, reorder point, and vendor?")
            st.session_state["ac_state"] = _AC_STOCK
            st.rerun()
            return

        current_attr = queue[0]
        with st.form(f"ac_apn_{current_attr.replace(' ','_')}_form"):
            st.markdown(f"**{current_attr}** — set prices:")
            ac1, ac2 = st.columns(2)
            with ac1:
                a_sell = st.number_input("Sell price (₹)", min_value=0.0, step=1.0, key=f"ac_sell_{current_attr}")
            with ac2:
                a_buy = st.number_input("Purchase price (₹)", min_value=0.0, step=1.0, key=f"ac_buy_{current_attr}")
            if st.form_submit_button(f"Set {current_attr} price →"):
                if a_sell == 0:
                    st.warning("⚠️ Sell price is ₹0 — please enter a valid price.")
                    return
                if a_buy > a_sell:
                    st.warning(f"⚠️ Purchase (₹{a_buy}) > sell (₹{a_sell}) — check for typos.")
                st.session_state["ac_data"]["attr_prices"][current_attr] = {
                    "sell": a_sell, "purchase": a_buy
                }
                usr(f"{current_attr}: sell ₹{a_sell}, buy ₹{a_buy}")
                st.session_state["ac_attr_queue"].pop(0)
                remaining = st.session_state["ac_attr_queue"]
                if remaining:
                    bot(f"Now enter prices for **{remaining[0]}**:")
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # STOCK — initial stock, reorder point, vendor
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_STOCK:
        with st.form("ac_stock_form"):
            sc1, sc2, sc3 = st.columns(3)
            with sc1:
                stock_val   = st.number_input("Initial stock (units)", min_value=0, value=int(d.get("initial_stock", 0)))
            with sc2:
                reorder_val = st.number_input("Reorder point (default 48)", min_value=0, value=d.get("reorder_point", 48))
            with sc3:
                vendor_val  = st.text_input("Preferred vendor (optional)", value=d.get("vendor", ""))

            if st.form_submit_button("Next →"):
                st.session_state["ac_data"].update({
                    "initial_stock": int(stock_val),
                    "reorder_point": int(reorder_val),
                    "vendor":        vendor_val.strip(),
                })
                d = st.session_state["ac_data"]
                usr(
                    f"Stock: {stock_val}, reorder: {reorder_val}"
                    + (f", vendor: {vendor_val}" if vendor_val else "")
                )

                has_composites = d.get("has_composites") and d.get("grouping_values")
                if has_composites:
                    ambig = d.get("ambiguous_units", [])
                    if ambig:
                        st.session_state["ac_custom_queue"] = list(ambig)
                        bot(f"I see a custom unit: **{ambig[0]}**. How many base pieces is 1 {ambig[0]}?")
                        st.session_state["ac_state"] = _AC_CUSTOM_N
                    else:
                        _ac_build_pack_defs(st.session_state["ac_data"])
                        d     = st.session_state["ac_data"]
                        packs = d.get("pack_defs", [])
                        if not packs:
                            # Weight/length with only 1 value → no composites
                            bot(_ac_format_plan(d))
                            st.session_state["ac_state"] = _AC_CONFIRM
                        else:
                            attrs = d.get("attributes", [])
                            if attrs and d.get("attribute_handling") == "separate" and len(attrs) > 1:
                                bot(
                                    f"Should composites be created for **all {len(attrs)} colors** "
                                    f"({', '.join(attrs)}), or only specific ones?"
                                )
                                st.session_state["ac_state"] = _AC_COMP_COVER
                            else:
                                st.session_state["ac_data"]["composite_coverage"] = "all"
                                st.session_state["ac_pack_queue"] = [p["label"] for p in packs]
                                first = packs[0]
                                bot(
                                    f"Composites detected ({len(packs)} type(s)).\n\n"
                                    f"**{first['label']}** = {first['qty']}× base. "
                                    f"What is the **sell price**? *(Leave purchase at 0 to auto-set at 60% of sell)*"
                                )
                                st.session_state["ac_state"] = _AC_COMP_PRICE_N
                else:
                    st.session_state["ac_data"]["pack_defs"] = []
                    bot(_ac_format_plan(d))
                    st.session_state["ac_state"] = _AC_CONFIRM
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # CUSTOM_N — quantity per custom/ambiguous unit
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_CUSTOM_N:
        queue = st.session_state.get("ac_custom_queue", [])
        if not queue:
            _ac_build_pack_defs(st.session_state["ac_data"])
            d     = st.session_state["ac_data"]
            packs = d.get("pack_defs", [])
            if packs:
                attrs = d.get("attributes", [])
                if attrs and d.get("attribute_handling") == "separate" and len(attrs) > 1:
                    bot(f"Should composites be for **all {len(attrs)} colors** or specific ones?")
                    st.session_state["ac_state"] = _AC_COMP_COVER
                else:
                    st.session_state["ac_data"]["composite_coverage"] = "all"
                    st.session_state["ac_pack_queue"] = [p["label"] for p in packs]
                    bot(f"**{packs[0]['label']}** = {packs[0]['qty']}× base. Sell price?")
                    st.session_state["ac_state"] = _AC_COMP_PRICE_N
            else:
                bot(_ac_format_plan(d))
                st.session_state["ac_state"] = _AC_CONFIRM
            st.rerun()
            return

        unit_name = queue[0]
        with st.form(f"ac_cu_{unit_name.replace(' ','_')}_form"):
            st.markdown(f"How many base pieces is **1 {unit_name}**?")
            cu_qty = st.number_input("Quantity per unit", min_value=1, value=12)
            if st.form_submit_button(f"Set {unit_name} quantity →"):
                custom_qtys = st.session_state["ac_data"].setdefault("custom_unit_qtys", {})
                custom_qtys[unit_name] = int(cu_qty)
                usr(f"1 {unit_name} = {cu_qty} pieces")
                st.session_state["ac_custom_queue"].pop(0)
                remaining = st.session_state["ac_custom_queue"]
                if remaining:
                    bot(f"How many base pieces is **1 {remaining[0]}**?")
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # COMP_COVER — which variants get composites
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_COMP_COVER:
        attrs = d.get("attributes", [])
        base  = d.get("base_name", "")
        c1, c2 = st.columns(2)
        with c1:
            if st.button(f"✅ All {len(attrs)} colors", key="ac_cc_all"):
                usr(f"All {len(attrs)} colors")
                st.session_state["ac_data"]["composite_coverage"] = "all"
                packs = d.get("pack_defs", [])
                st.session_state["ac_pack_queue"] = [p["label"] for p in packs]
                bot(
                    f"**{packs[0]['label']}** = {packs[0]['qty']}× base, applies to all colors. "
                    f"Sell price?"
                )
                st.session_state["ac_state"] = _AC_COMP_PRICE_N
                st.rerun()
        with c2:
            st.markdown("Or pick specific colors:")
            selected = st.multiselect("Select colors:", attrs, key="ac_cc_select")
            if st.button("✅ Confirm selection", key="ac_cc_specific") and selected:
                usr(f"Specific colors: {', '.join(selected)}")
                st.session_state["ac_data"]["composite_coverage"] = [
                    f"{base} {a}".strip() for a in selected
                ]
                packs = d.get("pack_defs", [])
                st.session_state["ac_pack_queue"] = [p["label"] for p in packs]
                bot(f"**{packs[0]['label']}** = {packs[0]['qty']}× base. Sell price?")
                st.session_state["ac_state"] = _AC_COMP_PRICE_N
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # COMP_PRICE_N — collect sell + purchase price per pack type
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_COMP_PRICE_N:
        queue = st.session_state.get("ac_pack_queue", [])
        if not queue:
            bot(_ac_format_plan(d))
            st.session_state["ac_state"] = _AC_CONFIRM
            st.rerun()
            return

        current_label = queue[0]
        pk  = next((p for p in d.get("pack_defs", []) if p["label"] == current_label), {})
        qty = pk.get("qty", 1)

        with st.form(f"ac_csp_{current_label.replace(' ','_')}_form"):
            st.markdown(f"**{current_label}** ({qty}× base) — set prices:")
            pp1, pp2 = st.columns(2)
            with pp1:
                p_sell = st.number_input("Sell price (₹)", min_value=0.0, step=1.0, key=f"ac_ps_{current_label}")
            with pp2:
                p_buy = st.number_input(
                    "Purchase price (₹) — 0 = auto (60% of sell)",
                    min_value=0.0, step=1.0, key=f"ac_pb_{current_label}"
                )
            if st.form_submit_button(f"Set {current_label} price →"):
                if p_sell == 0:
                    st.warning("⚠️ Sell price is ₹0 — please enter a valid price.")
                    return
                auto_buy = round(p_sell * 0.6, 2) if p_buy == 0 else p_buy
                if auto_buy > p_sell:
                    st.warning(f"⚠️ Purchase (₹{auto_buy}) > sell (₹{p_sell}) — check for typos.")
                for pk2 in st.session_state["ac_data"]["pack_defs"]:
                    if pk2["label"] == current_label:
                        pk2["sell"]     = p_sell
                        pk2["purchase"] = auto_buy
                usr(f"{current_label}: sell ₹{p_sell}, buy ₹{auto_buy}")
                st.session_state["ac_pack_queue"].pop(0)
                remaining = st.session_state["ac_pack_queue"]
                if remaining:
                    next_pk = next((p for p in d.get("pack_defs", []) if p["label"] == remaining[0]), {})
                    bot(f"**{remaining[0]}** ({next_pk.get('qty',1)}× base). Sell price?")
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # CONFIRM — full plan review + create button
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_CONFIRM:
        errors = _ac_validate_plan(d)

        # ── Optional: group the items as variants of one item group ─────────
        with st.expander("🗂️ Group items as variants (website dropdown)", expanded=bool(d.get("group", {}).get("mode", "none") != "none")):
            g = d.setdefault("group", {"mode": "none"})
            labels = {"none": "No grouping", "new": "Create a new group", "existing": "Add to an existing group"}
            g["mode"] = next(k for k, v in labels.items() if v == st.radio(
                "Grouping", list(labels.values()),
                index=list(labels).index(g.get("mode", "none")), key="ac_grp_mode", horizontal=True))
            if g["mode"] == "new":
                g["name"] = st.text_input("Group name", value=g.get("name") or d.get("base_name", ""), key="ac_grp_name")
                gc1, gc2 = st.columns(2)
                _has_colour = bool(d.get("attributes")) and d.get("attribute_handling") == "separate"
                with gc1:
                    if _has_colour:
                        g["attr_color"] = st.text_input("Attribute name for colour *", value=g.get("attr_color", ""),
                                                        key="ac_grp_ac", placeholder="type the attribute name")
                with gc2:
                    g["attr_pack"] = st.text_input("Attribute name for pack / size *", value=g.get("attr_pack", ""),
                                                   key="ac_grp_ap", placeholder="type the attribute name")
                st.caption("Attribute names are not assumed - enter exactly what you want in Zoho. "
                           "Colour options are always saved in CAPITALS.")
            elif g["mode"] == "existing":
                q = st.text_input("Search existing group by name", value=g.get("q", d.get("base_name", "")), key="ac_grp_q")
                g["q"] = q
                if st.button("🔎 Find group", key="ac_grp_find", disabled=not auth_ok):
                    try:
                        g["matches"] = search_item_groups(get_token(), q.strip())
                    except Exception as e:
                        st.error(f"Group search failed: {e}")
                matches = g.get("matches") or []
                if matches:
                    pick = st.selectbox("Select group", range(len(matches)), key="ac_grp_pick",
                                        format_func=lambda i: f"{matches[i][1]}  ·  attributes: {', '.join(matches[i][2])}")
                    g["group_id"], g["name"], g["group_attrs"] = matches[pick][0], matches[pick][1], matches[pick][2]
                    st.caption("What does each attribute of this group hold?")
                    _amap = []
                    for _i, _a in enumerate(g["group_attrs"]):
                        _guess = 1 if "colo" in _a.lower() else (2 if ("pack" in _a.lower() or "size" in _a.lower()) else 0)
                        _opts = ["— choose —", "Color", "Pack"]
                        _amap.append(st.selectbox(f"Attribute “{_a}” holds", _opts, index=_guess,
                                                  key=f"ac_grp_map_{g['group_id']}_{_i}"))
                    g["attr_map"] = _amap
                else:
                    g.pop("group_id", None)
                    st.caption("Search and select the group first.")
            if g["mode"] != "none":
                fake = {n: n for n in _ac_base_item_names(d)}
                fake.update({c[0]: c[0] for c in _ac_composite_defs(d)})
                prev = _ac_group_variants(d, fake)
                _cn = (g.get("attr_color") or "Colour") if g["mode"] == "new" else "Colour"
                _pn = (g.get("attr_pack") or "Pack / size") if g["mode"] == "new" else "Pack / size"
                st.markdown(_ac_md_table(["Item", _cn, _pn],
                            [[v["name"], v["opts"].get("Color", "—"), v["opts"].get("Pack", "")] for v in prev]))
                st.caption("Reuse the group's exact option spellings when adding to an existing group.")
        errors = errors + _ac_group_problems(d)
        if d.get("group", {}).get("mode") == "existing" and not d["group"].get("group_id"):
            errors.append("Select an existing group (or choose another grouping option).")
        total  = len(_ac_base_item_names(d)) + len(_ac_composite_defs(d))

        c1, c2, c3 = st.columns(3)
        with c1:
            label = f"🚀 Create {total} item(s)" + (" (Dry Run)" if dry_run else "")
            if st.button(label, key="ac_conf_go", type="primary", disabled=(bool(errors) or not auth_ok)):
                usr(label)
                bot("Checking Zoho for existing items…")
                st.session_state["ac_state"] = _AC_CHECK_DUPES
                st.rerun()
        with c2:
            if st.button("✏️ Edit something", key="ac_conf_edit"):
                usr("Edit something")
                st.session_state["ac_state"] = _AC_EDIT
                st.rerun()
        with c3:
            if st.button("❌ Cancel", key="ac_conf_cancel"):
                for k in ["ac_state", "ac_history", "ac_data", "ac_pack_queue",
                          "ac_attr_queue", "ac_custom_queue", "ac_dupes", "ac_overwrite"]:
                    st.session_state.pop(k, None)
                st.rerun()

        if errors:
            for err in errors:
                st.error(err)
        if not auth_ok:
            st.warning("⚠️ Zoho not connected — cannot create items.")
        return

    # ══════════════════════════════════════════════════════════════════════════
    # CHECK_DUPES — auto-check Zoho for duplicates
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_CHECK_DUPES:
        with st.spinner("Checking Zoho for existing items…"):
            try:
                token = get_token()
                dupes = []
                for name in _ac_base_item_names(d):
                    item_id, _ = find_item(token, name)
                    if item_id:
                        dupes.append({"name": name, "item_id": item_id})
                    time.sleep(0.2)
                for comp_name, _, _ in _ac_composite_defs(d):
                    comp_id, _ = find_composite(token, comp_name)
                    if comp_id:
                        dupes.append({"name": comp_name, "item_id": comp_id})
                    time.sleep(0.2)

                st.session_state["ac_dupes"] = dupes
                if dupes:
                    bot(
                        f"Found **{len(dupes)} item(s)** already in Zoho:\n\n"
                        + _ac_md_table(["Item", "Zoho ID"], [[x["name"], x["item_id"]] for x in dupes])
                        + "\n\nWhat should I do with these?"
                    )
                    st.session_state["ac_state"] = _AC_HANDLE_DUPES
                else:
                    bot("No duplicates found ✅ — creating all items now…")
                    st.session_state["ac_state"] = _AC_CREATING
                st.rerun()
            except Exception as e:
                st.error(f"Duplicate check failed: {e}")
        return

    # ══════════════════════════════════════════════════════════════════════════
    # HANDLE_DUPES — user chooses what to do with existing items
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_HANDLE_DUPES:
        dupes = st.session_state.get("ac_dupes", [])
        c1, c2, c3 = st.columns(3)
        with c1:
            if st.button("⏭️ Skip existing, create new only", key="ac_d_skip"):
                usr("Skip existing, create new only")
                st.session_state["ac_overwrite"] = set()
                st.session_state["ac_state"] = _AC_CREATING
                st.rerun()
        with c2:
            if st.button("♻️ Overwrite all existing", key="ac_d_overwrite"):
                usr("Overwrite all existing")
                st.session_state["ac_overwrite"] = {x["name"] for x in dupes}
                st.session_state["ac_state"] = _AC_CREATING
                st.rerun()
        with c3:
            if st.button("❌ Cancel", key="ac_d_cancel"):
                usr("Cancel")
                for k in ["ac_state", "ac_history", "ac_data", "ac_pack_queue",
                          "ac_attr_queue", "ac_custom_queue", "ac_dupes", "ac_overwrite"]:
                    st.session_state.pop(k, None)
                st.rerun()
        return

    # ══════════════════════════════════════════════════════════════════════════
    # CREATING — execute item creation in Zoho
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_CREATING:
        overwrite = st.session_state.get("ac_overwrite", set())
        with st.spinner("Creating items in Zoho… please wait"):
            try:
                token   = get_token()
                results = _ac_do_create(token, d, overwrite, dry_run)

                created = [r for r in results if "✅" in r["status"]]
                updated = [r for r in results if "♻️" in r["status"]]
                skipped = [r for r in results if "⏭️" in r["status"]]
                dryruns = [r for r in results if "🔬" in r["status"]]
                errors  = [r for r in results if "❌" in r["status"]]

                rrows = [[r["name"], r["status"],
                          r["item_id"] if r.get("item_id") not in (None, "", "DRY") else "—"]
                         for r in results]

                summary = (
                    f"{len(created)} created, {len(updated)} updated, "
                    f"{len(skipped)} skipped, {len(errors)} failed"
                    + (f", {len(dryruns)} dry run" if dryruns else "")
                )
                bot(_ac_md_table(["Item", "Result", "Zoho ID"], rrows) + f"\n\n**Summary:** {summary}")
                st.session_state["ac_state"] = _AC_DONE
                st.rerun()
            except Exception as e:
                st.error(f"Creation failed: {e}")
        return

    # ══════════════════════════════════════════════════════════════════════════
    # DONE — offer to start over
    # ══════════════════════════════════════════════════════════════════════════
    if state == _AC_DONE:
        if st.button("➕ Add another item", key="ac_done_new", type="primary"):
            for k in ["ac_state", "ac_history", "ac_data", "ac_pack_queue",
                      "ac_attr_queue", "ac_custom_queue", "ac_dupes", "ac_overwrite"]:
                st.session_state.pop(k, None)
            st.rerun()
        return


if __name__ == "__main__":
    main()
