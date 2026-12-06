"""
event_sales.py - the event sales the recommend-gift packs leave out.

repoint(): runs at the end of the store step (16), after the store clone and the event packs. It points the
event's own const rows at the target's rows: <TGT>_RANDOM_GIFT_PACK_ID -> the knock gift (栏位归属 4) and
<TGT>_CATCHUP_RECHARGE -> the catch-up recharge the store clone made ("<Tgt>追赶礼包").

popcorn(): clones the Wonder Tree popcorn sale for the next scene: const!玩法常量表 POPCORN_*_S<n+1>,
the 9 recommend_gift rows (IDs +10 per scene), their 63 store_recharge / store_package rows (+100), theme
word and card-back / frame item swapped. The client falls back to the newest scene, so S<n+1> is data only.
"""
import os
import re
import stat

import openpyxl

import branch_ids
import event_pipeline as ep
from event_packs import KNOCK_SLOT, ID_TOKEN, ID_REF_COLS, as_str, evt_name, headers

POPCORN_KEYS = ("POPCORN_GIFT_3", "POPCORN_GIFT_CARD_2", "POPCORN_GIFT_NO_SKIN_2", "POPCORN_GIFT_CARD_1",
                "POPCORN_GIFT_NO_CARD_1", "POPCORN_CARD_ID", "POPCORN_FRAME_ID")
EVT_TOKEN = re.compile(r"[A-Za-z]+\d{4}")
LABEL_RX = re.compile(r"^(\d{2})([A-Za-z]+)")          # gift alias '26Christmas三选一1' -> 26, Christmas


def live(v):
    return branch_ids.to_int(v) is not None and not as_str(v).startswith("//")


def open_book(design_dir, name, log_dir=None, step_index=None):
    path = os.path.join(design_dir, name)
    if log_dir is not None:
        ep.record_file_backup(log_dir, step_index, path)
        os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
    return path, openpyxl.load_workbook(path)


# ---------------------------------------------------------------- flash + catch-up const re-point

def knock_gift(rg, tgt):
    h = headers(rg)
    ids = [branch_ids.to_int(rg.cell(r, 1).value) for r in range(2, rg.max_row + 1)
           if live(rg.cell(r, 1).value) and evt_name(rg.cell(r, h["依赖活动"]).value).lower() == tgt.lower()
           and as_str(rg.cell(r, h["栏位归属"]).value) == KNOCK_SLOT]
    return min(ids) if ids else None


def catchup_recharge(rc, old_id, tgt):
    """The recharge whose alias is old_id's alias with the event name swapped to tgt."""
    alias = next((as_str(rc.cell(r, 2).value) for r in range(2, rc.max_row + 1)
                  if branch_ids.to_int(rc.cell(r, 1).value) == old_id and live(rc.cell(r, 1).value)), "")
    if not EVT_TOKEN.search(alias):
        return None, alias
    want = EVT_TOKEN.sub(tgt[0].upper() + tgt[1:], alias, count=1).lower()
    hit = next((branch_ids.to_int(rc.cell(r, 1).value) for r in range(2, rc.max_row + 1)
                if live(rc.cell(r, 1).value) and as_str(rc.cell(r, 2).value).lower() == want), None)
    return hit, want


def repoint(design_dir, tgt, log_dir=None, step_index=None, backup_dir=None):
    """Point <TGT>_RANDOM_GIFT_PACK_ID / <TGT>_CATCHUP_RECHARGE at the target's own rows. Returns log lines.
    Pipeline: backed up for the step's Undo (log_dir); Event Packs tab: copied into its backup_dir."""
    ev_path = os.path.join(design_dir, tgt.lower() + ".xlsx")
    sheet = tgt.lower() + "_const"
    if not os.path.exists(ev_path):
        return [f"{tgt.lower()}.xlsx not found - run step 6 first."]
    store = openpyxl.load_workbook(os.path.join(design_dir, "store.xlsx"), read_only=False)
    wb = openpyxl.load_workbook(ev_path)
    if sheet not in wb.sheetnames:
        return [f"{tgt.lower()}.xlsx has no {sheet} sheet; no sale consts to point."]
    ws = wb[sheet]
    h = headers(ws)
    c_key, vals = h["程序枚举"], [c for n, c in h.items() if n == "常量值" or n.startswith("常量值$")]
    row = {as_str(ws.cell(r, c_key).value): r for r in range(2, ws.max_row + 1)}
    out, changed = [], False

    def put(key, new, why):
        nonlocal changed
        r = row.get(key)
        if r is None:
            return
        old = ws.cell(r, h["常量值"]).value
        if new is None:
            out.append(f"WARNING {key} = {old}: {why}")
            return
        if branch_ids.to_int(old) == new:
            out.append(f"{key} = {new} already ({why})")
            return
        for c in vals:          # variant columns follow when they held the same old value
            if c == h["常量值"] or as_str(ws.cell(r, c).value) == as_str(old):
                ws.cell(r, c).value = str(new) if isinstance(old, str) else new
        changed = True
        out.append(f"{key}: {old} -> {new} ({why})")

    up = tgt.upper()
    gid = knock_gift(store["recommend_gift"], tgt)
    put(f"{up}_RANDOM_GIFT_PACK_ID", gid,
        f"{tgt} knock gift, 栏位归属 {KNOCK_SLOT}" if gid else f"no recommend_gift row for {tgt} in slot {KNOCK_SLOT}; "
        f"build the gifts in the Event Packs tab, then run this step again")
    r = row.get(f"{up}_CATCHUP_RECHARGE")
    if r is not None:
        new, want = catchup_recharge(store["store_recharge"], branch_ids.to_int(ws.cell(r, h["常量值"]).value), tgt)
        put(f"{up}_CATCHUP_RECHARGE", new, f"store_recharge '{want}'" if new else
            f"store_recharge has no '{want}' row - the store clone did not copy the catch-up pack")
    if changed:
        if log_dir:
            ep.record_file_backup(log_dir, step_index, ev_path)
        elif backup_dir:
            import shutil
            os.makedirs(backup_dir, exist_ok=True)
            shutil.copy2(ev_path, os.path.join(backup_dir, os.path.basename(ev_path)))
        os.chmod(ev_path, stat.S_IWRITE | stat.S_IREAD)
        wb.save(ev_path)
    return out


# ---------------------------------------------------------------- popcorn next scene

def const_rows(ws):
    h = headers(ws)
    return h, {as_str(ws.cell(r, 1).value): r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}


def last_scene(keys):
    ns = [int(m[1]) for k in keys for m in [re.match(r"^POPCORN_GIFT_3_S(\d+)$", k)] if m]
    return max(ns) if ns else None


def item_alias(design_dir, ids):
    ws = openpyxl.load_workbook(os.path.join(design_dir, "item.xlsx"), read_only=True)["item"]
    out = {branch_ids.to_int(r[0]): as_str(r[1]) for r in ws.iter_rows(min_row=2, max_col=2, values_only=True)
           if branch_ids.to_int(r[0]) in ids}
    return out


def free_offset(step, ids, taken, xlsx_sheets):
    """Smallest k*step (k >= 1) that moves every id onto ids free here and on every other branch."""
    foreign = set()
    for x, s in xlsx_sheets:
        foreign |= {n for _l, n in branch_ids.foreign_ints(x, s, lo=min(ids), hi=max(ids) + 50 * step)}
    k = step
    while any(i + k in taken or i + k in foreign for i in ids):
        k += step
    return k


def swap_ids(v, m):
    if v is None:
        return v
    if isinstance(v, (int, float)) and branch_ids.to_int(v) in m:
        return m[branch_ids.to_int(v)]
    return ID_TOKEN.sub(lambda t: str(m.get(int(t[0]), t[0])), v) if isinstance(v, str) else v


def popcorn_info(design_dir):
    ws = openpyxl.load_workbook(os.path.join(design_dir, "const.xlsx"), read_only=True)["玩法常量表"]
    keys = {as_str(r[0]): r[1] for r in ws.iter_rows(min_row=2, max_col=2, values_only=True) if r[0]}
    n = last_scene(keys)
    if n is None:
        return None
    rg = openpyxl.load_workbook(os.path.join(design_dir, "store.xlsx"), read_only=True)["recommend_gift"]
    first = branch_ids.to_int(str(keys[f"POPCORN_GIFT_3_S{n}"]).split(",")[0])
    alias = next((as_str(r[1]) for r in rg.iter_rows(min_row=2, max_col=2, values_only=True)
                  if branch_ids.to_int(r[0]) == first), "")
    m = LABEL_RX.match(alias)
    return {"scene": n, "label": m[0] if m else "", "card": branch_ids.to_int(keys.get(f"POPCORN_CARD_ID_S{n}")),
            "frame": branch_ids.to_int(keys.get(f"POPCORN_FRAME_ID_S{n}"))}


def popcorn(design_dir, label, card, frame, apply=True, backup_dir=None):
    """Clone the newest popcorn scene as the next one. label like '27NewYear'. Returns a result dict."""
    if not LABEL_RX.fullmatch(label or ""):
        raise ValueError(f"label '{label}' must look like 27NewYear (year + theme word)")
    cpath = os.path.join(design_dir, "const.xlsx")
    spath = os.path.join(design_dir, "store.xlsx")
    if apply:
        for p in (cpath, spath):
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
            if backup_dir:
                os.makedirs(backup_dir, exist_ok=True)
                import shutil
                shutil.copy2(p, os.path.join(backup_dir, os.path.basename(p)))
    cwb, swb = openpyxl.load_workbook(cpath), openpyxl.load_workbook(spath)
    cws, rg, rc, pk = cwb["玩法常量表"], swb["recommend_gift"], swb["store_recharge"], swb["store_package"]
    ch, crow = const_rows(cws)
    n = last_scene(crow)
    if n is None:
        raise ValueError("const!玩法常量表 has no POPCORN_GIFT_3_S<n> row")
    nxt = n + 1
    others = [lab for lab, v in branch_ids.foreign_values("const.xlsx", "玩法常量表") if as_str(v) == f"POPCORN_GIFT_3_S{nxt}"]
    old = {k: crow[f"{k}_S{n}"] for k in POPCORN_KEYS if f"{k}_S{n}" in crow}
    gifts = sorted({int(t) for k, r in old.items() if "GIFT" in k for t in ID_TOKEN.findall(as_str(cws.cell(r, ch["常量值"]).value))})

    gh = headers(rg)
    grow = {branch_ids.to_int(rg.cell(r, 1).value): r for r in range(2, rg.max_row + 1) if live(rg.cell(r, 1).value)}
    missing = [g for g in gifts if g not in grow]
    if missing:
        raise ValueError(f"recommend_gift has no rows {missing} for scene {n}")
    m = LABEL_RX.match(as_str(rg.cell(grow[gifts[0]], 2).value))
    old_label, old_theme, theme = m[0], m[2], LABEL_RX.match(label)[2]
    recharges = sorted({int(t) for g in gifts for t in ID_TOKEN.findall(as_str(rg.cell(grow[g], gh["充值列表"]).value))})
    rrow = {branch_ids.to_int(rc.cell(r, 1).value): r for r in range(2, rc.max_row + 1) if live(rc.cell(r, 1).value)}
    prow = {branch_ids.to_int(pk.cell(r, 1).value): r for r in range(2, pk.max_row + 1) if live(pk.cell(r, 1).value)}
    missing = [i for i in recharges if i not in rrow or i not in prow]
    if missing:
        raise ValueError(f"store_recharge/store_package have no rows {missing[:8]} for scene {n}")

    g_off = free_offset(10, gifts, set(grow), [("store.xlsx", "recommend_gift")])
    r_off = free_offset(100, recharges, set(rrow) | set(prow), [("store.xlsx", "store_recharge"), ("store.xlsx", "store_package")])
    idm = {g: g + g_off for g in gifts}
    idm.update({i: i + r_off for i in recharges})

    old_card, old_frame = branch_ids.to_int(cws.cell(old["POPCORN_CARD_ID"], ch["常量值"]).value), \
        branch_ids.to_int(cws.cell(old["POPCORN_FRAME_ID"], ch["常量值"]).value)
    names = item_alias(design_dir, {old_card, old_frame, card, frame})
    warnings = [f"item.xlsx has no item {i}" for i in (card, frame) if i not in names]
    if others:
        warnings.append(f"POPCORN_*_S{nxt} already exists on {', '.join(others)}: whichever merges later wins")
    item_swap = [(names[o], names[w]) for o, w in ((old_card, card), (old_frame, frame)) if o in names and w in names]

    def items(v):
        for a, b in item_swap if isinstance(v, str) else ():
            v = re.sub(rf"(?<![A-Za-z]){re.escape(a)}(?![A-Za-z])", b, v)
        return v

    def text(v):        # names only: package 内容 lists items, where the theme word is part of item aliases
        return v.replace(old_label, label).replace(old_theme, theme) if isinstance(v, str) else v

    def append(ws, src_rows, cell_fn):
        at = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value not in (None, "")) + 1
        width = max(headers(ws).values())
        for i, s in enumerate(src_rows):
            for c in range(1, width + 1):
                sc, dc = ws.cell(s, c), ws.cell(at + i, c)
                dc.value = cell_fn(c, sc.value)
                ep.copy_cell_format(sc, dc)
        return at

    id_cols = {gh[k] for k in ID_REF_COLS + ("充值列表",) if k in gh}
    g_at = append(rg, [grow[g] for g in gifts],
                  lambda c, v: swap_ids(v, idm) if c == 1 or c in id_cols else (text(v) if c == 2 else v))
    rc_t = {c for n_, c in headers(rc).items() if n_ in ("Alias", "内容")}
    pk_a = headers(pk)["Alias"]
    pk_i = {c for n_, c in headers(pk).items() if n_.startswith("内容") and n_ != "内容补充公式"}
    append(rc, [rrow[i] for i in recharges], lambda c, v: swap_ids(v, idm) if c == 1 else (text(v) if c in rc_t else v))
    append(pk, [prow[i] for i in recharges],
           lambda c, v: swap_ids(v, idm) if c == 1 else text(v) if c == pk_a else items(v) if c in pk_i else v)

    at = max(old.values()) + 1
    cws.insert_rows(at, amount=len(old))
    for i, (k, r) in enumerate(sorted(old.items(), key=lambda kv: kv[1])):
        r = r if r < at else r + len(old)
        for c in range(1, max(ch.values()) + 1):
            sc, dc = cws.cell(r, c), cws.cell(at + i, c)
            v = sc.value
            if c == 1:
                v = f"{k}_S{nxt}"
            elif c == ch["常量值"]:
                v = card if k == "POPCORN_CARD_ID" else frame if k == "POPCORN_FRAME_ID" else swap_ids(v, idm)
                v = str(v) if isinstance(sc.value, str) else v
            elif isinstance(v, str):
                v = v.replace(f"场景{n}", f"场景{nxt}")
            dc.value = v
            ep.copy_cell_format(sc, dc)
    if apply:
        cwb.save(cpath)
        swb.save(spath)
    return {"scene": nxt, "from_scene": n, "label": label, "from_label": old_label,
            "gifts": f"{gifts[0] + g_off}-{gifts[-1] + g_off}", "recharges": f"{recharges[0] + r_off}-{recharges[-1] + r_off}",
            "gift_offset": g_off, "recharge_offset": r_off, "rows": {"const": len(old), "recommend_gift": len(gifts),
            "store_recharge": len(recharges), "store_package": len(recharges)}, "gift_row": g_at,
            "items": [f"{a} -> {b}" for a, b in item_swap], "warnings": warnings, "applied": apply}


def main():
    import argparse
    import json
    p = argparse.ArgumentParser()
    p.add_argument("cmd", choices=("popcorn-info", "popcorn"))
    p.add_argument("--design", required=True)
    p.add_argument("--label")
    p.add_argument("--card", type=int)
    p.add_argument("--frame", type=int)
    p.add_argument("--apply", action="store_true")
    p.add_argument("--backup-dir")
    a = p.parse_args()
    branch_ids.set_active(a.design)
    try:
        res = popcorn_info(a.design) if a.cmd == "popcorn-info" else \
            popcorn(a.design, a.label, a.card, a.frame, apply=a.apply, backup_dir=a.backup_dir)
        print(json.dumps({"ok": True, "result": res}, ensure_ascii=False))
    except Exception as e:
        print(json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
