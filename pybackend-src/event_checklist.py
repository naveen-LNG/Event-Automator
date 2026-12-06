"""
event_checklist.py - per-event checklist: which modules an event still needs, read from the branch itself.

Required = what the previous event of the same type has rows in (Tiles2701 needs what Tiles2611 has), so the
matrix follows the event type without a hand-kept list. Each workbook is scanned for rows naming the event
(its name, case-insensitive, or its 8-digit event ID). Status per item:
  done   - the event has rows       todo - the previous event had rows, this one has none
  extra  - rows the previous lacked n/a  - neither has rows
  manual - not readable from data: who does it, where
Read-only.
"""
import datetime as dt
import json
import os
import re
import sys

import openpyxl

# (workbook, sheets to scan or None = all, label, where it is done)
WORKBOOKS = [
    ("events.xlsx", None, "Event registration, buffs", "Main Events step 10"),
    ("bi.xlsx", None, "BI tracking", "Main Events step 9"),
    ("event_shop.xlsx", None, "Event shop", "Main Events step 11"),
    ("item.xlsx", None, "Items", "Main Events step 12"),
    ("icon.xlsx", None, "Icons", "Main Events step 13"),
    ("localization.xlsx", None, "Localization", "Main Events step 14, Localization tab"),
    ("asset_ref.xlsx", None, "Asset references", "Main Events step 15"),
    ("store.xlsx", None, "Store, event packs", "Main Events step 16, Event Packs tab"),
    ("condition.xlsx", None, "Gift slot condition", "Event Packs tab"),
    ("ui_dec.xlsx", None, "Gift style (ui_dec)", "Event Packs tab"),
    ("pack.xlsx", None, "Packs", "Main Events step 18"),
    ("guide.xlsx", None, "Guide / FTUE", "Main Events step 19"),
    ("sys.xlsx", ("DeepLink",), "DeepLink", "Main Events step 20; check the CDN image names by hand"),
    ("notification.xlsx", ("server_notification",), "Launch push", "Main Events step 26"),
    ("social.xlsx", ("research",), "Survey", "Main Events step 27"),
    ("drop_emitter3.xlsx", None, "Drop emitters", "manual: economy designer (formula sheets)"),
]
CODE = [   # (path under Assets with {E} = event name, label, where)
    ("Lua/Game/Panel/UIEventHub/Core{E}", "Event code (Core)", "Main Events step 23"),
    ("Lua/Game/Panel/UIEventHub/UI{E}Panel", "Event code (UI panel)", "Main Events step 23"),
    ("ResourcesAb/Events/{E}", "Event resources", "Main Events step 24"),
]
MANUAL = [
    ("PackSetting / AtlasSetting for the event's assets", "dev, in Unity"),
    ("Server copy of storagedata.proto", "tell the server owner when a bucket or field is added"),
    ("default_filter_map retired ranges (only when an event name is reused)", "dev"),
    ("coder_convert, play-test, svn commit", "designer"),
]
EVENT_RE = re.compile(r"^([A-Za-z]+)(\d{4})活动$")


def hdr(v):
    return str(v or "").split("\n")[0].strip()


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(v or "").strip())
    return dt.date(int(m[1]), int(m[2]), int(m[3])) if m else None


def events_table(design_dir):
    """{name: {id, type, start, end, on}} from events!events."""
    rows = openpyxl.load_workbook(os.path.join(design_dir, "events.xlsx"), read_only=True)["events"].iter_rows(values_only=True)
    h = {hdr(v): i for i, v in enumerate(next(rows))}
    out = {}
    for r in rows:
        m = EVENT_RE.match(str(r[1] or "").strip())
        if m and not str(r[0] or "").startswith("//"):
            out[m[1] + m[2]] = {"id": str(r[0]).strip(), "type": m[1].lower(), "start": to_date(r[h["开始时间"]]),
                                "end": to_date(r[h["结束时间"]]), "on": str(r[h["控制开关"]]) if "控制开关" in h else ""}
    return out


def previous(table, evt):
    me = table.get(evt)
    same = [(v["start"], k) for k, v in table.items()
            if me and k != evt and v["type"] == me["type"] and v["start"] and me["start"] and v["start"] < me["start"]]
    return max(same)[1] if same else None


def scan(design_dir, file, sheets, events):
    """{event: {sheet: rows naming it}} for each event (name or id)."""
    path = os.path.join(design_dir, file)
    out = {e: {} for e in events}
    if not os.path.exists(path):
        return None
    rx = {e: re.compile(rf"{re.escape(e)}(?!\d)|(?<!\d){i}(?!\d)" if i else rf"{re.escape(e)}(?!\d)", re.I)
          for e, i in events.items()}
    wb = openpyxl.load_workbook(path, read_only=True)
    for ws in wb.worksheets:
        if sheets and ws.title not in sheets:
            continue
        for r in ws.iter_rows(min_row=2, values_only=True):
            s = " ".join(str(v) for v in r if v is not None)
            for e, x in rx.items():
                if x.search(s):
                    out[e][ws.title] = out[e].get(ws.title, 0) + 1
    wb.close()
    return out


def status(mine, theirs, has_prev):
    if mine:
        return "done" if theirs or not has_prev else "extra"
    return "todo" if theirs else "n/a"


def sale_consts(design_dir, evt):
    """event_sales' const rules, read-only: [(ok, text)]."""
    import event_sales
    path = os.path.join(design_dir, evt.lower() + ".xlsx")
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True)
    sheet = evt.lower() + "_const"
    if sheet not in wb.sheetnames:
        return []
    rows = wb[sheet].iter_rows(values_only=True)
    h = {hdr(v): i for i, v in enumerate(next(rows))}
    const = {str(r[h["程序枚举"]] or "").strip(): r[h["常量值"]] for r in rows if r}
    up, out = evt.upper(), []
    keys = [k for k in (f"{up}_RANDOM_GIFT_PACK_ID", f"{up}_CATCHUP_RECHARGE") if k in const]
    if not keys:
        return []
    store = openpyxl.load_workbook(os.path.join(design_dir, "store.xlsx"))
    if keys[0].endswith("PACK_ID"):
        want = event_sales.knock_gift(store["recommend_gift"], evt)
        have = event_sales.branch_ids.to_int(const[keys[0]])
        out.append((want is not None and have == want, f"{keys[0]} = {have}" + ("" if have == want else
                    f", knock gift is {want}" if want else ", no knock gift (栏位归属 4) for the event yet")))
    k = f"{up}_CATCHUP_RECHARGE"
    if k in const:
        rid = event_sales.branch_ids.to_int(const[k])
        alias = next((str(store["store_recharge"].cell(r, 2).value) for r in range(2, store["store_recharge"].max_row + 1)
                      if event_sales.branch_ids.to_int(store["store_recharge"].cell(r, 1).value) == rid), "")
        out.append((evt.lower() in alias.lower(), f"{k} = {rid} '{alias or 'not in store_recharge'}'"))
    return out


def stage_rows(ws_dir, evt):
    """(ok, text, main holder) for the shared stage-reward rows the event uses, or None when it uses none."""
    import stage_rewards as sr
    rids, _used = sr.reward_ids(ws_dir, evt)
    if not rids:
        return None
    d = os.path.join(ws_dir, "design")
    packs = {sr.branch_ids.to_int(r[0]): str(r[1]) for r in openpyxl.load_workbook(os.path.join(d, "pack.xlsx"), read_only=True)
             ["pack"].iter_rows(min_row=2, max_col=2, values_only=True)}
    rx, held = sr.stage_pack_rx(None), {}
    for r in openpyxl.load_workbook(os.path.join(d, "events.xlsx"), read_only=True)["event_stage_reward"].iter_rows(
            min_row=2, values_only=True):
        rid = sr.branch_ids.to_int(r[0])
        if rid in rids:
            m = rx.match(packs.get(sr.branch_ids.to_int(r[1]), ""))
            held[m[1] if m else "?"] = held.get(m[1] if m else "?", 0) + 1
    ok = set(held) == {evt}
    holder = max(held, key=held.get) if held else None
    return ok, f"rows {rids[0]}-{rids[-1]} pay " + ", ".join(f"{e} ({n})" for e, n in held.items()), holder


def run(design_dir, evt):
    design_dir = os.path.abspath(design_dir)
    ws_dir = os.path.dirname(design_dir)
    assets = os.path.join(ws_dir, "..", "..", "..", "develop", "client", "Skipbo", "Assets")
    table = events_table(design_dir)
    evt = next((k for k in table if k.lower() == evt.lower()), evt)
    me, prev = table.get(evt), previous(table, evt)
    items = []
    if not me:
        items.append({"label": "events!events row", "status": "todo", "detail": f"no '{evt}活动' row", "where": "Main Events step 10"})
    events = {evt: me["id"] if me else None}
    if prev:
        events[prev] = table[prev]["id"]

    exists = lambda e: os.path.exists(os.path.join(design_dir, e.lower() + ".xlsx"))
    items.append({"label": f"Event workbook {evt.lower()}.xlsx", "status": "done" if exists(evt) else "todo",
                  "detail": "", "where": "Main Events step 6"})
    for file, sheets, label, where in WORKBOOKS:
        hits = scan(design_dir, file, sheets, events)
        if hits is None:
            continue
        mine, theirs = hits[evt], hits.get(prev, {}) if prev else {}
        detail = ", ".join(f"{s} {n}" for s, n in mine.items())
        if not mine and theirs:
            detail = f"{prev} has " + ", ".join(f"{s} {n}" for s, n in theirs.items())
        items.append({"label": f"{label} ({file})", "status": status(mine, theirs, bool(prev)), "detail": detail, "where": where})

    for ok, text in sale_consts(design_dir, evt):
        items.append({"label": "Event sale const", "status": "done" if ok else "todo", "detail": text,
                      "where": "Main Events step 16 or Event Packs Apply re-points it"})
    sr = stage_rows(ws_dir, evt)
    if sr:
        ok, text, holder = sr
        later = me and holder in table and table[holder]["start"] and me["end"] and table[holder]["start"] > me["end"]
        items.append({"label": "Stage reward rows (events!event_stage_reward)",
                      "status": "done" if ok or later else "todo",
                      "detail": text + (" (a later event: handed over)" if later else ""), "where": "Main Events step 28"})

    proto = os.path.join(ws_dir, "..", "..", "..", "develop", "protocol", "storagedata.proto")
    if os.path.exists(proto):
        txt = open(proto, encoding="utf-8", errors="ignore").read().lower()
        items.append({"label": "Save bucket (storagedata.proto)", "status": "done" if evt.lower() in txt else "todo",
                      "detail": "", "where": "Main Events steps 1-2 (ProtoToLua in Unity)"})
    for rel, label, where in CODE:
        here = os.path.isdir(os.path.join(assets, rel.format(E=evt)))
        there = prev and os.path.isdir(os.path.join(assets, rel.format(E=prev)))
        items.append({"label": label, "status": status(here, there, bool(prev)),
                      "detail": rel.format(E=evt), "where": where})
    items += [{"label": label, "status": "manual", "detail": "", "where": who} for label, who in MANUAL]
    return {"event": evt, "event_id": me["id"] if me else None, "previous": prev,
            "start": str(me["start"]) if me else None, "end": str(me["end"]) if me else None,
            "switch": me["on"] if me else None, "items": items,
            "todo": sum(i["status"] == "todo" for i in items)}


def rows_naming(design_dir, evt, files=None, limit=200):
    """Rows in the given workbooks (default: the checklist's) that name the event or its ID."""
    table = events_table(design_dir)
    evt = next((k for k in table if k.lower() == evt.lower()), evt)
    eid = table.get(evt, {}).get("id")
    rx = re.compile(rf"{re.escape(evt)}(?!\d)|(?<!\d){eid}(?!\d)" if eid else rf"{re.escape(evt)}(?!\d)", re.I)
    out, total = [], 0
    for f in files or [w[0] for w in WORKBOOKS] + [evt.lower() + ".xlsx"]:
        path = os.path.join(design_dir, f)
        if not os.path.exists(path):
            continue
        wb = openpyxl.load_workbook(path, read_only=True)
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            head = [hdr(v) for v in next(it, ())]
            for n, r in enumerate(it, start=2):
                cells = [f"{head[i] if i < len(head) and head[i] else i + 1}={v}" for i, v in enumerate(r) if v not in (None, "")]
                text = " | ".join(cells)
                if rx.search(text):
                    total += 1
                    if len(out) < limit:
                        out.append({"file": f, "sheet": ws.title, "row": n, "text": text[:400]})
        wb.close()
    return {"event": evt, "event_id": eid, "total": total, "rows": out, "truncated": total > len(out)}


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    try:
        if a and a[0] == "rows":         # rows <design> <Event> [file,file]
            print(json.dumps(rows_naming(a[1], a[2], a[3].split(",") if len(a) > 3 and a[3] else None),
                             ensure_ascii=False, default=str))
            return
        if len(a) < 2:
            raise ValueError("usage: event_checklist.py <design dir> <Event> | rows <design dir> <Event> [files]")
        print(json.dumps(run(a[0], a[1]), ensure_ascii=False, default=str))
    except Exception as e:
        print(json.dumps({"error": f"{type(e).__name__}: {e}"}, ensure_ascii=False))
        sys.exit(1)


if __name__ == "__main__":
    main()
