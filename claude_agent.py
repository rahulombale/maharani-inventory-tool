"""
Claude Agent tab for the Maharani Inventory Tool.

A tool-calling agent (Anthropic API) that behaves like the 'maharani-item-creator'
skill in Claude chat:
  - Claude may only READ Zoho (search_items, search_item_groups) and PROPOSE a plan.
  - Nothing is written to Zoho until the user edits/confirms the plan in the editable
    tables and clicks "Confirm & create". Creation is done by this code, not by the model.

zoho_inventory_manager.py passes in a toolkit dict `tk` with its own Zoho functions,
so this module has no import dependency on the main file.
"""
import json
import time

import pandas as pd
import streamlit as st

DEFAULT_MODEL = "claude-sonnet-5-5"
MAX_LOOP = 8

SYSTEM_PROMPT = """You are the Maharani Item Agent for Maharani Shrungar (Pune), an imitation-jewellery raw-materials business. You help the team create standard (base) items, composite packs (Kits) and item groups in Zoho Inventory.

YOU CANNOT WRITE TO ZOHO. You can only: search_items, search_item_groups (read-only), and propose_plan. When the plan is ready, call propose_plan. The app then shows the user an editable table; the user edits and clicks Confirm, and the app creates everything. Never claim anything was created until a message tells you the results.

Work in the user's language (English / Hinglish / Marathi). Be brief.

INPUT: a sentence, pasted table or list. Rows of the same product with different colours are variants.
- Default: a separate base item per colour, named "<Item name> <Color>" (e.g. "AD Drop Large Red"). Stock is per colour. Keep the user's spelling and capitalisation.
- Weight/length variants append to the name ("Glass Moti White 50gm").
- Never create or rename anything that was not asked for.

DEFAULTS (state them in `notes`, don't ask): unit nos, HSN 71179090 (wire 50592900, glass beads 70181090 only if the user says so), reorder point 48, stock 0 if not given. SKU is generated automatically. Pack names are "<Base item> Pack of N" (never "6-Pack"). Pack purchase price defaults to 60% of the pack sell price unless given. Composites are always Kits.

BEFORE PROPOSING:
1. search_items for every base and composite name. If one already exists, tell the user and leave it out of the plan (or ask if they want to update it).
2. Validate: sell > 0; purchase > sell is probably a typo - ask; HSN 4-8 digits; stock a whole number. Missing prices: ask once, in one message. Ambiguous units (dozen, roll, thaan): ask how many pieces; never guess.

GROUPING (only when the user asks for grouping/variants/website dropdown):
NEVER assume any grouping detail. Ask the user in plain questions (offering examples only): new or existing group; the group name; the number of attributes (max 3) and the NAME of each attribute; which items go in (base items and/or packs); each item's option per attribute (you may propose values derived from names, e.g. RED, "1 PC", "12 PC", but the user must confirm via the editable table).
- Colour options (any attribute named Color/Colour) are always CAPITALS (RED, GREEN, BLUE+GREEN).
- Attribute names must be different. Every item needs an option for every attribute; no two items share the same option combination.
- Existing group: use search_item_groups to get its group_id and its attribute names; add only the NEW items; never add or rename attributes.
- An item can be in only one group.

propose_plan: base_items = new base items; composites = new packs (base_name = a base item in this plan or an existing item); group.variants reference items by exact name (items in this plan or existing items). Put assumptions and warnings in `notes`.
After results arrive, summarise them in one or two sentences."""

TOOLS = [
    {
        "name": "search_items",
        "description": "Search Zoho for standard items AND composite packs by name or SKU. Returns name, type, sku, rate, current group.",
        "input_schema": {"type": "object", "properties": {"query": {"type": "string"}}, "required": ["query"]},
    },
    {
        "name": "search_item_groups",
        "description": "Search existing Zoho item groups by name. Returns group_id, group_name and the group's attribute names.",
        "input_schema": {"type": "object", "properties": {"query": {"type": "string"}}, "required": ["query"]},
    },
    {
        "name": "propose_plan",
        "description": "Show the user an editable confirmation table. Call this once the plan is complete. Creation happens only after the user clicks Confirm.",
        "input_schema": {
            "type": "object",
            "properties": {
                "notes": {"type": "string", "description": "Assumptions, defaults used, warnings."},
                "base_items": {"type": "array", "items": {"type": "object", "properties": {
                    "name": {"type": "string"}, "sell": {"type": "number"}, "buy": {"type": "number"},
                    "stock": {"type": "integer"}, "reorder": {"type": "integer"},
                    "unit": {"type": "string"}, "hsn": {"type": "string"}},
                    "required": ["name", "sell"]}},
                "composites": {"type": "array", "items": {"type": "object", "properties": {
                    "name": {"type": "string"}, "base_name": {"type": "string"},
                    "qty": {"type": "integer"}, "sell": {"type": "number"}, "buy": {"type": "number"}},
                    "required": ["name", "base_name", "qty", "sell"]}},
                "group": {"type": "object", "properties": {
                    "mode": {"type": "string", "enum": ["none", "new", "existing"]},
                    "name": {"type": "string"}, "unit": {"type": "string"},
                    "existing_group_id": {"type": "string"},
                    "attribute_names": {"type": "array", "items": {"type": "string"}},
                    "variants": {"type": "array", "items": {"type": "object", "properties": {
                        "item_name": {"type": "string"},
                        "options": {"type": "array", "items": {"type": "string"}}},
                        "required": ["item_name", "options"]}}},
                    "required": ["mode"]},
            },
            "required": ["base_items", "composites", "group"],
        },
    },
]


# ───────────────────────── helpers ─────────────────────────
def _blocks_to_dicts(content) -> list:
    out = []
    for b in content:
        if b.type == "text":
            out.append({"type": "text", "text": b.text})
        elif b.type == "tool_use":
            out.append({"type": "tool_use", "id": b.id, "name": b.name, "input": b.input})
    return out


def _is_colour(attr: str) -> bool:
    return attr.strip().lower() in ("color", "colour")


def _num(v, default=0.0):
    try:
        return float(v)
    except Exception:
        return default


def _run_read_tool(tk, name: str, args: dict) -> str:
    try:
        token = tk["get_token"]()
        if name == "search_items":
            rows = tk["search_items_for_group"](token, str(args.get("query", "")).strip())[:40]
            return json.dumps([{"name": r["name"], "type": r["kind"], "sku": r["sku"],
                                "group": r["group"]} for r in rows]) if rows else "[]"
        if name == "search_item_groups":
            rows = tk["search_item_groups"](token, str(args.get("query", "")).strip())[:15]
            return json.dumps([{"group_id": g[0], "group_name": g[1], "attributes": g[2]} for g in rows])
    except Exception as e:
        return f"ERROR: {e}"
    return "ERROR: unknown tool"


# ───────────────────────── validation ─────────────────────────
def validate_plan(plan: dict) -> list:
    """Validate the (user-edited) plan. Mutates colour options to CAPITALS. Returns error strings."""
    errs = []
    base_names = []
    for b in plan.get("base_items", []):
        n = str(b.get("name", "")).strip()
        if not n:
            errs.append("A base item has no name.")
            continue
        base_names.append(n.lower())
        if _num(b.get("sell")) <= 0:
            errs.append(f"{n}: sell price must be above 0.")
        if _num(b.get("buy")) > _num(b.get("sell")):
            errs.append(f"{n}: buy price is higher than sell price.")
        if not str(b.get("hsn", "")).strip().isdigit() or not 4 <= len(str(b.get("hsn", "")).strip()) <= 8:
            errs.append(f"{n}: HSN must be 4-8 digits.")
        if _num(b.get("stock")) != int(_num(b.get("stock"))) or _num(b.get("stock")) < 0:
            errs.append(f"{n}: stock must be a whole number.")
    for c in plan.get("composites", []):
        n = str(c.get("name", "")).strip()
        if not n:
            errs.append("A composite has no name.")
            continue
        if _num(c.get("sell")) <= 0:
            errs.append(f"{n}: sell price must be above 0.")
        if _num(c.get("buy")) > _num(c.get("sell")):
            errs.append(f"{n}: buy price is higher than sell price.")
        if int(_num(c.get("qty"))) < 1:
            errs.append(f"{n}: quantity must be at least 1.")
        if not str(c.get("base_name", "")).strip():
            errs.append(f"{n}: base item is missing.")
    g = plan.get("group") or {}
    if g.get("mode", "none") != "none":
        attrs = [str(a).strip() for a in g.get("attribute_names", [])]
        if g["mode"] == "new":
            if not str(g.get("name", "")).strip():
                errs.append("Group name is required.")
            if not attrs or any(not a for a in attrs) or len(attrs) > 3:
                errs.append("Enter 1-3 attribute names (none are assumed).")
            if len({a.lower() for a in attrs}) != len(attrs):
                errs.append("Attribute names must be different.")
        elif not str(g.get("existing_group_id", "")).strip():
            errs.append("Existing group id is missing.")
        seen = set()
        for v in g.get("variants", []):
            opts = [str(o).strip() for o in v.get("options", [])]
            opts = [o.upper() if i < len(attrs) and _is_colour(attrs[i]) else o for i, o in enumerate(opts)]
            v["options"] = opts
            if len(opts) != len(attrs) or any(not o for o in opts):
                errs.append(f"{v.get('item_name')}: fill an option for every attribute.")
            key = tuple(o.lower() for o in opts)
            if key in seen:
                errs.append(f"Duplicate option combination: {' / '.join(opts)}")
            seen.add(key)
        if not g.get("variants"):
            errs.append("The group has no items.")
    return errs


# ───────────────────────── execution (code, not the model) ─────────────────────────
def execute_plan(tk, plan: dict, dry_run: bool) -> list:
    """Create base items -> composites -> group. Returns [{item, result, id, note}]."""
    token = tk["get_token"]()
    res, ids = [], {}          # ids: lower name -> (id, kind)

    def lookup(name):
        k = name.strip().lower()
        if k in ids:
            return ids[k][0]
        i, _ = tk["find_item"](token, name.strip())
        if i:
            return i
        i, _ = tk["find_composite"](token, name.strip())
        return i or ""

    for b in plan.get("base_items", []):
        name = str(b["name"]).strip()
        sell, buy = _num(b.get("sell")), _num(b.get("buy"))
        if dry_run:
            res.append({"item": name, "result": "dry run", "id": "", "note": ""}); ids[name.lower()] = ("DRY", "std"); continue
        try:
            ex, _ = tk["find_item"](token, name)
            if ex:
                ids[name.lower()] = (ex, "std")
                res.append({"item": name, "result": "skipped (exists)", "id": ex, "note": ""}); continue
            r = tk["create_item"](token, {
                "name": name, "sku": str(tk["gen_sku"]()), "rate": sell, "purchase_rate": buy,
                "unit": b.get("unit") or "nos", "hsn_or_sac": str(b.get("hsn") or "71179090"),
                "product_type": "goods", "item_type": "inventory",
                "initial_stock": int(_num(b.get("stock"))), "initial_stock_rate": sell,
                "reorder_level": int(_num(b.get("reorder"), 48)),
            })
            if r.get("code") == 0:
                nid = r.get("item", {}).get("item_id", "")
                ids[name.lower()] = (nid, "std")
                res.append({"item": name, "result": "created", "id": nid, "note": f"sell {sell:g}, buy {buy:g}"})
            else:
                res.append({"item": name, "result": "failed", "id": "", "note": r.get("message", "error")})
            time.sleep(0.3)
        except Exception as e:
            res.append({"item": name, "result": "failed", "id": "", "note": str(e)})

    for c in plan.get("composites", []):
        name = str(c["name"]).strip()
        qty, sell = int(_num(c.get("qty"), 1)), _num(c.get("sell"))
        buy = _num(c.get("buy"), round(sell * 0.6, 2))
        if dry_run:
            res.append({"item": name, "result": "dry run", "id": "", "note": ""}); ids[name.lower()] = ("DRY", "comp"); continue
        try:
            base_id = lookup(str(c["base_name"]))
            if not base_id:
                res.append({"item": name, "result": "failed", "id": "", "note": f"base item '{c['base_name']}' not found"}); continue
            ex, _ = tk["find_composite"](token, name)
            if ex:
                ids[name.lower()] = (ex, "comp")
                res.append({"item": name, "result": "skipped (exists)", "id": ex, "note": ""}); continue
            r = tk["create_composite"](token, {
                "name": name, "sku": str(tk["gen_sku"]()), "unit": "nos", "rate": sell,
                "purchase_rate": buy, "item_type": "sales", "combo_type": "kit",
                "mapped_items": [{"item_id": base_id, "quantity": float(qty)}],
            })
            if r.get("code") == 0:
                ci = r.get("composite_item") or r.get("item") or {}
                nid = ci.get("composite_item_id") or ci.get("item_id", "")
                ids[name.lower()] = (nid, "comp")
                res.append({"item": name, "result": "created", "id": nid, "note": f"{qty} x {c['base_name']}"})
            else:
                res.append({"item": name, "result": "failed", "id": "", "note": r.get("message", "error")})
            time.sleep(0.3)
        except Exception as e:
            res.append({"item": name, "result": "failed", "id": "", "note": str(e)})

    g = plan.get("group") or {}
    if g.get("mode", "none") != "none":
        label = f"Item group: {g.get('name', '')}"
        if dry_run:
            res.append({"item": label, "result": "dry run", "id": "", "note": f"{len(g.get('variants', []))} variants"})
        else:
            try:
                variants, missing = [], []
                for v in g.get("variants", []):
                    iid = lookup(str(v["item_name"]))
                    if not iid:
                        missing.append(v["item_name"])
                    else:
                        variants.append({"item_id": iid, "options": v["options"]})
                if missing:
                    res.append({"item": label, "result": "failed", "id": "", "note": "items not found: " + ", ".join(missing)})
                else:
                    r = tk["group_items_api"](
                        token, variants, group_name=str(g.get("name", "")).strip(),
                        attribute_names=[a.strip() for a in g.get("attribute_names", [])] if g["mode"] == "new" else None,
                        unit=g.get("unit") or "nos",
                        existing_group_id=str(g.get("existing_group_id", "")) if g["mode"] == "existing" else "")
                    res.append({"item": label, "result": "grouped" if r["ok"] else "failed",
                                "id": r.get("group_id", ""),
                                "note": f"{len(variants)} variants" if r["ok"] else r["message"]})
            except Exception as e:
                res.append({"item": label, "result": "failed", "id": "", "note": str(e)})
    return res


# ───────────────────────── Anthropic loop ─────────────────────────
def _client(key: str):
    import anthropic
    return anthropic.Anthropic(api_key=key)


def _run_agent(tk, key: str, model: str):
    """Call Claude until it answers or proposes a plan. Appends to session messages."""
    ss = st.session_state
    client = _client(key)
    for _ in range(MAX_LOOP):
        resp = client.messages.create(model=model, max_tokens=2500, system=SYSTEM_PROMPT,
                                      tools=TOOLS, messages=ss["ca_msgs"])
        content = _blocks_to_dicts(resp.content)
        ss["ca_msgs"].append({"role": "assistant", "content": content})
        uses = [b for b in content if b["type"] == "tool_use"]
        if not uses:
            return
        results, proposed = [], False
        for u in uses:
            if u["name"] == "propose_plan":
                ss["ca_plan"] = u["input"]
                ss["ca_plan_n"] = ss.get("ca_plan_n", 0) + 1
                ss["ca_pending_id"] = u["id"]
                proposed = True
            else:
                results.append({"type": "tool_result", "tool_use_id": u["id"],
                                "content": _run_read_tool(tk, u["name"], u["input"])})
        if proposed:
            # remaining read-tool results (if any) are added with the next user turn
            ss["ca_carry_results"] = results
            return
        ss["ca_msgs"].append({"role": "user", "content": results})
    st.warning("The agent used too many steps. Please rephrase or try again.")


def _add_user_turn(text: str, tool_result_text: str = ""):
    """Append a user message; if a plan tool_use is pending, answer it first (API requirement)."""
    ss = st.session_state
    content = list(ss.pop("ca_carry_results", []))
    pid = ss.pop("ca_pending_id", None)
    if pid:
        content.append({"type": "tool_result", "tool_use_id": pid,
                        "content": tool_result_text or "The user replied in chat instead of confirming."})
    if text:
        content.append({"type": "text", "text": text})
    ss["ca_msgs"].append({"role": "user", "content": content})


# ───────────────────────── UI ─────────────────────────
def _plan_editor(tk, plan: dict, n: int, dry_run: bool):
    """Editable tables. Returns edited plan dict when the user presses Confirm, else None."""
    st.markdown("#### Review & edit — then confirm")
    if plan.get("notes"):
        st.caption(plan["notes"])

    base_df = pd.DataFrame([{
        "Include": True, "Item": b.get("name", ""), "Sell": _num(b.get("sell")), "Buy": _num(b.get("buy")),
        "Stock": int(_num(b.get("stock"))), "Reorder": int(_num(b.get("reorder"), 48)),
        "Unit": b.get("unit") or "nos", "HSN": str(b.get("hsn") or "71179090")}
        for b in plan.get("base_items", [])])
    comp_df = pd.DataFrame([{
        "Include": True, "Pack name": c.get("name", ""), "Base item": c.get("base_name", ""),
        "Qty": int(_num(c.get("qty"), 1)), "Sell": _num(c.get("sell")),
        "Buy": _num(c.get("buy"), round(_num(c.get("sell")) * 0.6, 2))}
        for c in plan.get("composites", [])])

    base_ed = comp_ed = grp_ed = None
    if not base_df.empty:
        st.markdown("**Base items**")
        base_ed = st.data_editor(base_df, hide_index=True, use_container_width=True, key=f"ca_b_{n}")
    if not comp_df.empty:
        st.markdown("**Composite packs (Kits)**")
        comp_ed = st.data_editor(comp_df, hide_index=True, use_container_width=True, key=f"ca_c_{n}")

    g = plan.get("group") or {"mode": "none"}
    gname = gunit = ""
    attrs = []
    if g.get("mode", "none") != "none":
        st.markdown("**Item group**")
        c1, c2 = st.columns([2, 1])
        gname = c1.text_input("Group name", value=g.get("name", ""), key=f"ca_gn_{n}",
                              disabled=g["mode"] == "existing")
        gunit = c2.text_input("Unit", value=g.get("unit") or "nos", key=f"ca_gu_{n}",
                              disabled=g["mode"] == "existing")
        n_attr = max(1, min(3, len(g.get("attribute_names") or [""])))
        cols = st.columns(n_attr)
        for i in range(n_attr):
            given = (g.get("attribute_names") or [""] * n_attr)[i] if i < len(g.get("attribute_names") or []) else ""
            attrs.append(cols[i].text_input(f"Attribute {i+1} name", value=given, key=f"ca_an_{n}_{i}",
                                            disabled=g["mode"] == "existing",
                                            placeholder="type the attribute name").strip())
        rows = []
        for v in g.get("variants", []):
            r = {"Include": True, "Item": v.get("item_name", "")}
            for i in range(n_attr):
                r[f"opt{i}"] = (v.get("options") or [])[i] if i < len(v.get("options") or []) else ""
            rows.append(r)
        gdf = pd.DataFrame(rows)
        cfg = {f"opt{i}": st.column_config.TextColumn(attrs[i] or f"Attribute {i+1}") for i in range(n_attr)}
        if any(_is_colour(a) for a in attrs):
            st.caption("Colour options are saved in CAPITALS.")
        grp_ed = st.data_editor(gdf, hide_index=True, use_container_width=True, key=f"ca_g_{n}",
                                column_config=cfg, disabled=["Item"])

    b1, b2 = st.columns(2)
    go = b1.button("✅ Confirm & create" + (" (dry run)" if dry_run else ""), type="primary", key=f"ca_ok_{n}")
    cancel = b2.button("✖ Cancel", key=f"ca_no_{n}")
    if cancel:
        return "cancel"
    if not go:
        return None

    edited = {"notes": plan.get("notes", ""), "base_items": [], "composites": [], "group": {"mode": "none"}}
    if base_ed is not None:
        for _, r in base_ed.iterrows():
            if r["Include"]:
                edited["base_items"].append({"name": str(r["Item"]).strip(), "sell": r["Sell"], "buy": r["Buy"],
                                             "stock": r["Stock"], "reorder": r["Reorder"],
                                             "unit": str(r["Unit"]).strip(), "hsn": str(r["HSN"]).strip()})
    if comp_ed is not None:
        for _, r in comp_ed.iterrows():
            if r["Include"]:
                edited["composites"].append({"name": str(r["Pack name"]).strip(), "base_name": str(r["Base item"]).strip(),
                                             "qty": r["Qty"], "sell": r["Sell"], "buy": r["Buy"]})
    if grp_ed is not None:
        n_attr = len(attrs)
        edited["group"] = {
            "mode": g["mode"], "name": gname.strip(), "unit": gunit.strip() or "nos",
            "existing_group_id": g.get("existing_group_id", ""),
            "attribute_names": attrs if g["mode"] == "new" else (g.get("attribute_names") or attrs),
            "variants": [{"item_name": str(r["Item"]).strip(),
                          "options": [str(r[f"opt{i}"] or "").strip() for i in range(n_attr)]}
                         for _, r in grp_ed.iterrows() if r["Include"]]}
    return edited


def render_agent_tab(tk, auth_ok: bool, dry_run: bool):
    ss = st.session_state
    st.subheader("🧠 Claude Agent")
    st.caption("Chat like in Claude: describe the items, packs and groups you want. The agent searches Zoho, asks what it "
               "needs (nothing is assumed for groups), then shows an editable table. Nothing is created until you click Confirm.")

    key = tk["secret"]("anthropic_api_key") or ss.get("ca_key", "")
    default_model = tk["secret"]("anthropic_model") or DEFAULT_MODEL
    choices = list(dict.fromkeys([default_model, "claude-sonnet-5-5", "claude-haiku-5-5"]))
    model = st.selectbox("Model (Sonnet = default; Haiku is ~20x cheaper - test it before relying on it)",
                         choices, key="ca_model")
    if not key:
        with st.expander("🔑 Anthropic API key", expanded=True):
            k = st.text_input("Paste key (kept only in this session — add `anthropic_api_key` to Streamlit secrets to make it permanent)",
                              type="password", key="ca_key_in")
            if k:
                ss["ca_key"] = k
                st.rerun()
        st.stop()
    if not auth_ok:
        st.info("Connect to Zoho in the sidebar first.")
        return

    ss.setdefault("ca_msgs", [])
    top = st.columns([6, 1])
    if top[1].button("🗑️ New chat"):
        for k in ("ca_msgs", "ca_plan", "ca_pending_id", "ca_carry_results", "ca_results"):
            ss.pop(k, None)
        st.rerun()

    # history
    for m in ss["ca_msgs"]:
        texts = [b["text"] for b in m["content"] if b["type"] == "text"] if isinstance(m["content"], list) else [m["content"]]
        if texts and any(t.strip() for t in texts):
            with st.chat_message(m["role"]):
                for t in texts:
                    st.markdown(t)

    if ss.get("ca_results"):
        st.markdown("#### Results")
        st.dataframe(pd.DataFrame(ss["ca_results"]), hide_index=True, use_container_width=True)

    # pending plan -> editable tables
    if ss.get("ca_plan") and ss.get("ca_pending_id"):
        out = _plan_editor(tk, ss["ca_plan"], ss.get("ca_plan_n", 0), dry_run)
        if out == "cancel":
            _add_user_turn("", "The user cancelled. Nothing was created.")
            ss.pop("ca_plan", None)
            st.rerun()
        elif out:
            errs = validate_plan(out)
            if errs:
                for e in errs:
                    st.error(e)
            else:
                try:
                    with st.spinner("Creating in Zoho..."):
                        results = execute_plan(tk, out, dry_run)
                except Exception as e:
                    st.error(f"Could not create items: {e}")
                    st.stop()
                ss["ca_results"] = results
                _add_user_turn("", "The user confirmed and the app executed the plan. Results: " + json.dumps(results))
                ss.pop("ca_plan", None)
                try:
                    _run_agent(tk, key, model)
                except Exception as e:
                    st.error(f"Agent error: {e}")
                st.rerun()

    prompt = None
    if hasattr(st, "audio_input") and tk.get("transcribe"):
        with st.expander("🎤 Dictate (English / Hindi / Marathi)"):
            audio = st.audio_input("Record your instruction (keep it short, under ~30 s)", sample_rate=16000,
                                   key=f"ca_audio_{ss.get('ca_audio_n', 0)}")
            if audio is not None:
                data = audio.getvalue()
                sig = hash(data)
                if ss.get("ca_audio_sig") != sig:
                    with st.spinner("Transcribing..."):
                        try:
                            t0 = time.time()
                            ss["ca_transcript"] = tk["transcribe"](data, getattr(audio, "type", None) or "audio/wav")
                            ss["ca_tx_secs"] = round(time.time() - t0, 1)
                            ss["ca_audio_sig"] = sig
                        except Exception as e:
                            st.error(f"Transcription failed: {e}")
            if ss.get("ca_transcript"):
                st.caption(f"Transcribed in {ss.get('ca_tx_secs', '?')} s")
                txt = st.text_area("Check / fix what I heard, then send", value=ss["ca_transcript"], key="ca_tx_edit")
                c1, c2 = st.columns(2)
                if c1.button("Send ↗", key="ca_tx_send") and txt.strip():
                    prompt = txt.strip()
                    ss.pop("ca_transcript", None)
                    ss["ca_audio_n"] = ss.get("ca_audio_n", 0) + 1
                    ss.pop("ca_audio_sig", None)
                if c2.button("Discard", key="ca_tx_drop"):
                    ss.pop("ca_transcript", None)
                    ss["ca_audio_n"] = ss.get("ca_audio_n", 0) + 1
                    ss.pop("ca_audio_sig", None)
                    st.rerun()
    typed = st.chat_input("e.g. Create AD Drop Large in red, green, white, buy 30, sell 55, pack of 12 at 600, and group them")
    prompt = prompt or typed
    if prompt:
        ss.pop("ca_results", None)
        if ss.get("ca_plan"):
            ss.pop("ca_plan", None)
        _add_user_turn(prompt)
        with st.spinner("Thinking..."):
            try:
                _run_agent(tk, key, model)
            except Exception as e:
                st.error(f"Agent error: {e}")
        st.rerun()
