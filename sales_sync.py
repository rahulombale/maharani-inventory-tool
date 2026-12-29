"""
Sales sync + demand analytics for Restock Intelligence (no CSV export needed).

- Pulls Zoho sales orders incrementally (only orders not yet stored), saves their line items
  in a Google Sheet worksheet (`ri_sales_lines`), so every later run only fetches NEW orders.
- Expands composite packs into base-item demand (Pack of 12 x 3 sold = 36 base units).
- Caps one-off spikes (viral days / bulk orders) so reorder points aren't inflated.
- Computes ABC (revenue) and XYZ (demand consistency) classes.
- Reads open purchase orders (incoming stock).

All Zoho/Sheets access goes through the toolkit dict `tk` supplied by zoho_inventory_manager.py,
so this module has no import dependency on the main file.
"""
import statistics
import time
from collections import defaultdict
from datetime import date, datetime, timedelta

import requests

SALES_HEADERS = ["OrderID", "Date", "ItemID", "SKU", "Name", "Qty", "Amount"]
COMP_HEADERS = ["CompositeID", "BaseID", "Qty"]
SALES_WS, COMP_WS = "ri_sales_lines", "ri_composite_map"
EXCLUDED_ORDER_STATUS = {"void", "draft", "cancelled", "canceled"}
OPEN_PO_STATUS = {"open", "issued", "partially_received", "partially received", "sent", "billed"}


# ───────────────────────── Zoho reads ─────────────────────────
def _get(tk, token: str, path: str, params: dict) -> dict:
    tk["call_guard"]()
    p = {"organization_id": tk["org_id"], **params}
    r = requests.get(f"{tk['api_base']}{path}", params=p, headers=tk["hdrs"](token), timeout=20)
    tk["tick"]()
    data = r.json()
    if data.get("code", 0) != 0:
        raise RuntimeError(f"Zoho {path}: {data.get('message', data)}")
    return data


def list_recent_orders(tk, token: str, since: date, max_pages: int = 15) -> list:
    """[{id, date, status}] for orders dated >= since (newest first, stops once older)."""
    out = []
    for page in range(1, max_pages + 1):
        d = _get(tk, token, "/salesorders", {"per_page": 200, "page": page,
                                              "sort_column": "date", "sort_order": "D"})
        rows = d.get("salesorders", [])
        stop = False
        for o in rows:
            od = str(o.get("date", ""))[:10]
            if od and od < since.isoformat():
                stop = True
                continue
            if str(o.get("status", "")).lower() in EXCLUDED_ORDER_STATUS:
                continue
            out.append({"id": str(o.get("salesorder_id", "")), "date": od})
        if stop or not d.get("page_context", {}).get("has_more_page", len(rows) == 200):
            break
    return out


def fetch_order_lines(tk, token: str, order_id: str, order_date: str) -> list:
    d = _get(tk, token, f"/salesorders/{order_id}", {})
    so = d.get("salesorder") or {}
    rows = []
    for li in so.get("line_items", []):
        rows.append([order_id, order_date or str(so.get("date", ""))[:10], str(li.get("item_id", "")),
                     li.get("sku", "") or "", li.get("name", "") or "",
                     float(li.get("quantity") or 0),
                     float(li.get("item_total") or (float(li.get("rate") or 0) * float(li.get("quantity") or 0)))])
    return rows


def list_composite_ids(tk, token: str) -> set:
    ids, page = set(), 1
    while page <= 20:
        d = _get(tk, token, "/compositeitems", {"per_page": 200, "page": page})
        rows = d.get("composite_items", [])
        ids |= {str(c.get("composite_item_id") or c.get("item_id") or "") for c in rows}
        if not d.get("page_context", {}).get("has_more_page", len(rows) == 200):
            break
        page += 1
    ids.discard("")
    return ids


def fetch_composite_components(tk, token: str, comp_id: str) -> list:
    """[[comp_id, base_id, qty], ...] from the item's mapped_items."""
    d = _get(tk, token, f"/items/{comp_id}", {})
    it = d.get("item") or {}
    out = []
    for m in it.get("mapped_items", []) or []:
        out.append([comp_id, str(m.get("item_id", "")), float(m.get("mapped_quantity") or m.get("quantity") or 1)])
    return out


def fetch_incoming(tk, token: str, max_pos: int = 40) -> dict:
    """item_id -> units still to be received on open purchase orders."""
    incoming: dict = defaultdict(float)
    d = _get(tk, token, "/purchaseorders", {"per_page": 100, "sort_column": "date", "sort_order": "D"})
    pos = [p for p in d.get("purchaseorders", [])
           if str(p.get("status", "")).lower() in OPEN_PO_STATUS][:max_pos]
    for p in pos:
        det = _get(tk, token, f"/purchaseorders/{p.get('purchaseorder_id')}", {}).get("purchaseorder") or {}
        for li in det.get("line_items", []):
            qty = float(li.get("quantity") or 0)
            got = float(li.get("quantity_received") or 0)
            if qty - got > 0:
                incoming[str(li.get("item_id", ""))] += qty - got
    return dict(incoming)


# ───────────────────────── persistence (Google Sheet) ─────────────────────────
def _ws(tk, name: str, headers: list):
    sh = tk["gs_open"]()
    try:
        ws = sh.worksheet(name)
    except Exception:
        ws = sh.add_worksheet(name, rows=1000, cols=len(headers))
    if not ws.row_values(1):
        ws.append_row(headers)
    return ws


def load_store(tk) -> list:
    """All stored sales line rows as dicts. Empty if Sheets not configured."""
    if not tk["gs_ready"]():
        return tk["session"].get("ri_sales_rows_mem", [])
    recs = _ws(tk, SALES_WS, SALES_HEADERS).get_all_records()
    return [{"OrderID": str(r["OrderID"]), "Date": str(r["Date"]), "ItemID": str(r["ItemID"]),
             "SKU": str(r["SKU"]), "Name": str(r["Name"]), "Qty": float(r["Qty"] or 0),
             "Amount": float(r["Amount"] or 0)} for r in recs]


def append_rows(tk, rows: list):
    if not rows:
        return
    if not tk["gs_ready"]():
        mem = tk["session"].setdefault("ri_sales_rows_mem", [])
        mem.extend(dict(zip(SALES_HEADERS, r)) for r in rows)
        return
    _ws(tk, SALES_WS, SALES_HEADERS).append_rows(rows, value_input_option="RAW")


def load_comp_map(tk) -> dict:
    """composite_id -> [(base_id, qty)]"""
    if not tk["gs_ready"]():
        return tk["session"].get("ri_comp_map_mem", {})
    out: dict = defaultdict(list)
    for r in _ws(tk, COMP_WS, COMP_HEADERS).get_all_records():
        out[str(r["CompositeID"])].append((str(r["BaseID"]), float(r["Qty"] or 1)))
    return dict(out)


def save_comp_rows(tk, rows: list):
    if not rows:
        return
    if not tk["gs_ready"]():
        m = tk["session"].setdefault("ri_comp_map_mem", {})
        for c, b, q in rows:
            m.setdefault(c, []).append((b, q))
        return
    _ws(tk, COMP_WS, COMP_HEADERS).append_rows(rows, value_input_option="RAW")


# ───────────────────────── sync ─────────────────────────
def sync_orders(tk, token: str, since: date, limit: int = 120, progress=None) -> dict:
    """
    Fetch up to `limit` NEW orders (not already stored) and store their lines.
    Resumable: run again to continue. Returns a summary dict.
    """
    stored = load_store(tk)
    done_ids = {r["OrderID"] for r in stored}
    orders = [o for o in list_recent_orders(tk, token, since) if o["id"] not in done_ids]
    total_new = len(orders)
    batch = orders[:limit]
    new_rows, errors = [], 0
    stopped = ""
    for i, o in enumerate(batch, 1):
        try:
            new_rows += fetch_order_lines(tk, token, o["id"], o["date"])
        except RuntimeError as e:          # rate-limit guard etc. -> save progress and stop
            stopped = str(e)
            break
        except Exception:
            errors += 1
        if progress:
            progress(i / max(len(batch), 1), f"{i}/{len(batch)} orders")
        time.sleep(0.15)
    append_rows(tk, new_rows)
    return {"new_orders_found": total_new, "fetched": len({r[0] for r in new_rows}),
            "remaining": max(0, total_new - len({r[0] for r in new_rows}) - errors),
            "errors": errors, "stopped": stopped, "lines_saved": len(new_rows)}


def ensure_composites(tk, token: str, rows: list, max_fetch: int = 250, progress=None) -> dict:
    """
    Make sure the component map exists for every composite pack that appears in `rows`.
    Fetches up to `max_fetch` unmapped packs per call (click again if some remain; progress is saved).
    Also records all pack ids in session 'ri_comp_ids' and the unmapped count in 'ri_comp_unmapped'.
    """
    sold_ids = {r["ItemID"] for r in rows}
    cmap = load_comp_map(tk)
    comp_ids = list_composite_ids(tk, token)
    missing = [c for c in sold_ids if c in comp_ids and c not in cmap]
    new = []
    for i, c in enumerate(missing[:max_fetch], 1):
        try:
            rows_c = fetch_composite_components(tk, token, c)
        except RuntimeError:
            break                                   # rate-limit guard: keep what we have, user clicks again
        if rows_c:
            new += rows_c
        if progress:
            progress(i / max(min(len(missing), max_fetch), 1), f"mapping packs {i}/{min(len(missing), max_fetch)}")
        time.sleep(0.15)
    save_comp_rows(tk, new)
    for c, b, q in new:
        cmap.setdefault(c, []).append((b, q))
    tk["session"]["ri_comp_ids"] = set(comp_ids) | set(cmap.keys())
    tk["session"]["ri_comp_unmapped"] = len([c for c in sold_ids if c in comp_ids and c not in cmap])
    return cmap


# ───────────────────────── analytics (pure functions) ─────────────────────────
def daily_base_demand(rows: list, comp_map: dict, since: date, skip_ids: set | None = None) -> tuple:
    """
    Expand packs into base units. Returns (per_item_daily, per_item_amount, names)
      per_item_daily[item_id][date_str] = units
      per_item_amount[item_id] = revenue allocated
    """
    daily: dict = defaultdict(lambda: defaultdict(float))
    amount: dict = defaultdict(float)
    names: dict = {}
    for r in rows:
        if r["Date"] < since.isoformat():
            continue
        comps = comp_map.get(r["ItemID"])
        if not comps and skip_ids and r["ItemID"] in skip_ids:
            continue                      # a pack we couldn't map yet: never count it as its own stock item
        if comps:
            share = r["Amount"] / len(comps)
            for base_id, q in comps:
                daily[base_id][r["Date"]] += r["Qty"] * q
                amount[base_id] += share
        else:
            daily[r["ItemID"]][r["Date"]] += r["Qty"]
            amount[r["ItemID"]] += r["Amount"]
            names[r["ItemID"]] = r["Name"]
    return daily, amount, names


def cap_spikes(daily_for_item: dict, factor: float = 4.0, min_days: int = 5) -> tuple:
    """Cap each day at factor x median(non-zero days). Returns (capped_total, raw_total)."""
    vals = [v for v in daily_for_item.values() if v > 0]
    raw = sum(vals)
    if len(vals) < min_days:
        return raw, raw
    cap = factor * statistics.median(vals)
    return sum(min(v, cap) for v in vals), raw


def weekly_cv(daily_for_item: dict, since: date, days: int) -> float:
    """Coefficient of variation of weekly units (lower = steadier demand)."""
    weeks = max(days // 7, 1)
    buckets = [0.0] * weeks
    for ds, v in daily_for_item.items():
        idx = min((datetime.fromisoformat(ds).date() - since).days // 7, weeks - 1)
        if idx >= 0:
            buckets[idx] += v
    m = statistics.mean(buckets)
    if m <= 0:
        return 99.0
    return statistics.pstdev(buckets) / m


def build_demand(rows: list, comp_map: dict, days: int, today: date | None = None,
                 cap: bool = True, cap_factor: float = 4.0, comp_ids: set | None = None) -> dict:
    """
    Returns {item_id: {"units": float (spike-capped if cap), "raw": float, "amount": float,
                       "xyz": "X|Y|Z", "abc": "A|B|C"}} for the last `days` days.
    """
    today = today or date.today()
    since = today - timedelta(days=days)
    daily, amount, _ = daily_base_demand(rows, comp_map, since, comp_ids)
    out = {}
    for iid, d in daily.items():
        capped, raw = cap_spikes(d, cap_factor) if cap else (sum(d.values()), sum(d.values()))
        cv = weekly_cv(d, since, days)
        out[iid] = {"units": round(capped, 2), "raw": round(raw, 2), "amount": round(amount.get(iid, 0.0), 2),
                    "xyz": "X" if cv < 0.5 else ("Y" if cv < 1.0 else "Z")}
    # ABC by revenue share
    total = sum(v["amount"] for v in out.values()) or 1.0
    run = 0.0
    for iid, v in sorted(out.items(), key=lambda kv: kv[1]["amount"], reverse=True):
        v["abc"] = "A" if run < 0.80 else ("B" if run < 0.95 else "C")   # class by share BEFORE this item
        run += v["amount"] / total
    return out
