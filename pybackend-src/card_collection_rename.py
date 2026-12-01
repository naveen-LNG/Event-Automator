"""Album card collection: dry run of the per-cycle card-pack rename.

Each collection cycle gets new card-pack items (e.g. 2611四星卡包 -> 2701四星卡包, 12073 -> 12078).
Every reward in the other workbooks that hands out a pack must then point at the new one. Most
cells use the item Alias; a few (battle_pass chest_rewards, big_wheel_draw Pack, merge_mini const)
use the raw ID. This scans every design workbook and lists each cell that would change, tagged
"shared" (reused each cycle, rename in place) or "per_event" (history rows: new rows only). It
writes nothing.

Usage: card_collection_rename.py <design_dir> [--new-prefix 2701] [--ids 12076,12077,...]
Prints JSON: old/new prefix, id_map, alias_map, warnings, changes[], summary[].
"""
import datetime
import glob
import json
import os
import re
import sys

import openpyxl

import branch_ids

# Where the old packs are defined: the writer clones these rows instead of renaming them.
DEFINITION_SHEETS = {("item.xlsx", "item"), ("card_collection.xlsx", "卡包"),
                     ("card_collection.xlsx", "card_collection")}
SEP = r"\s,:;|"      # separators inside reward strings ("2611四星卡包:1 免费金币:50")

# Rows reused every cycle (PDF checklist): renamed in place. Value = row-id ranges, None = whole sheet.
# Anything else (events, per-event packs, pass seasons, event workbooks) keeps one row per event,
# and live cycle rows must not change, so those hits are tagged "per_event": new rows only.
SHARED = {
    ("card_collection.xlsx", "卡包商店"): None,
    ("pack.xlsx", "pack"): [(20479, 20489), (20656, 20658), (20999, 21055)],
    ("events.xlsx", "event_stage_reward"): None,
    ("store.xlsx", "store_package"): [(59510, 59525)],
    ("endless_treasure.xlsx", "折扣链阶段数据"): [(24801, 25324)],
    ("resident_task.xlsx", "任务列表"): [(1601, 1630), (1701, 1740)],
    ("big_wheel_draw.xlsx", "Pack"): [(1001, 1001), (1007, 1007)],
    ("sky_island.xlsx", "奖励详情"): None,
    ("merge_mini.xlsx", "merge_mini_const"): None,
}


def scope_of(f, sheet, row_id):
    key = (f, sheet)
    if key not in SHARED:
        return "per_event"
    ranges = SHARED[key]
    n = branch_ids.to_int(row_id)
    if ranges is None or (n is not None and any(a <= n <= b for a, b in ranges)):
        return "shared"
    return "per_event"


def _hdr(v):
    return str(v or "").split("\n")[0].strip()


def _col(header_row, prefix):
    for i, h in enumerate(header_row):
        if _hdr(h).startswith(prefix):
            return i
    raise ValueError(f"column '{prefix}' not found")


def latest_cycle(design, cycle_id=None):
    """(pack ids, token id, end datetime) of the last row in card_collection/card_collection,
    or of row `cycle_id` (used to replay an older cycle)."""
    wb = openpyxl.load_workbook(os.path.join(design, "card_collection.xlsx"), read_only=True, data_only=True)
    try:
        rows = list(wb["card_collection"].iter_rows(values_only=True))
    finally:
        wb.close()
    h = rows[0]
    c_packs, c_end, c_token = _col(h, "卡包列表"), _col(h, "结束时间"), _col(h, "卡包商店代币ID")
    last = [r for r in rows[1:] if branch_ids.to_int(r[0]) is not None
            and (cycle_id is None or branch_ids.to_int(r[0]) == cycle_id)][-1]
    packs = [int(x) for x in str(last[c_packs]).split(",") if x.strip()]
    end = datetime.datetime.strptime(str(last[c_end]).strip(), "%Y-%m-%d %H:%M:%S")
    return packs, branch_ids.to_int(last[c_token]), end


def item_aliases(design):
    wb = openpyxl.load_workbook(os.path.join(design, "item.xlsx"), read_only=True, data_only=True)
    try:
        out = {}
        for r in list(wb["item"].iter_rows(values_only=True))[1:]:
            n = branch_ids.to_int(r[0])
            if n is not None:
                out[n] = str(r[1] or "").strip()
        return out
    finally:
        wb.close()


def propose_ids(design, old_ids, taken):
    """Next free id per band (120xx / 125xx), past every branch and every local item id."""
    out, used = [], set(taken)
    for old in old_ids:
        lo = 12500 if old >= 12500 else 12000
        hi = lo + 500
        n = max([i for i in used if lo <= i < hi] + [lo]) + 1
        n = branch_ids.bump(n, "card_collection.xlsx", "卡包", 1, lo=lo, hi=hi, what=f"pack after {old}")
        n = branch_ids.bump(n, "item.xlsx", "item", 1, header="物品ID", lo=lo, hi=hi, what=f"pack after {old}")
        while n in used:
            n += 1
        used.add(n)
        out.append(n)
    return out


def make_subst(alias_map, id_map):
    """subst(text, raw_ids, key) -> text with old pack aliases (and, if raw_ids, raw pack ids) replaced.
    Raw ids only as a reward pair "12073,1" / "12073:1" (so level lists like "12050,12075,13000"
    and level-number columns stay untouched), or as the whole value of a *PACK* constant `key`."""
    alias_rx = [(re.compile(rf"(?<![^{SEP}]){re.escape(a)}(?![^{SEP}])"), b) for a, b in alias_map.items()]
    id_rx = [(re.compile(rf"(?<!\S){o}(?=[,:]\d+(?:\s|$))"), str(n)) for o, n in id_map.items()]
    bare = {str(o): str(n) for o, n in id_map.items()}

    def subst(s, raw_ids=True, key=""):
        for rx, b in alias_rx:
            s = rx.sub(b, s)
        if raw_ids:
            for rx, b in id_rx:
                s = rx.sub(b, s)
            if s.strip() in bare and "PACK" in str(key).upper():
                s = bare[s.strip()]
        return s
    return subst


def scan(design, alias_map, id_map):
    subst = make_subst(alias_map, id_map)
    changes = []
    for path in sorted(glob.glob(os.path.join(design, "*.xlsx"))):
        f = os.path.basename(path)
        if f.startswith("~$"):
            continue
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                if (f, ws.title) in DEFINITION_SHEETS:
                    continue
                rows = ws.iter_rows(values_only=True)
                header = next(rows, None) or ()
                for ri, row in enumerate(rows, start=2):
                    for ci, v in enumerate(row):
                        if v is None:
                            continue
                        s = str(v)
                        # column A is the row's own id, never a raw pack reference
                        new = subst(s, raw_ids=ci > 0, key=row[0])
                        if new != s:
                            changes.append({"file": f, "sheet": ws.title, "row": ri, "col": ci + 1,
                                            "row_id": str(row[0]),
                                            "scope": scope_of(f, ws.title, row[0]),
                                            "header": _hdr(header[ci] if ci < len(header) else ci),
                                            "old": s, "new": new})
        finally:
            wb.close()
    return changes


def build(design, new_prefix=None, ids=None):
    packs, token, end = latest_cycle(design)
    aliases = item_aliases(design)
    olds = packs + ([token] if token else [])
    missing = [i for i in olds if not aliases.get(i)]
    if missing:
        raise ValueError(f"item.xlsx has no alias for {missing}")
    m = re.search(r"(\d{4})", aliases[packs[0]])
    if not m:
        raise ValueError(f"no YYMM prefix in alias '{aliases[packs[0]]}'")
    old_prefix = m.group(1)
    start = end + datetime.timedelta(seconds=6)       # cycles start at 00:00:05 the next day
    new_prefix = new_prefix or start.strftime("%y%m")
    if new_prefix == old_prefix:
        raise ValueError(f"new prefix equals old prefix {old_prefix}")

    branch_ids.set_active(design)
    new_ids = ids or propose_ids(design, packs, aliases.keys())
    if len(new_ids) != len(packs):
        raise ValueError(f"--ids needs {len(packs)} ids, got {len(new_ids)}")
    id_map = dict(zip(packs, new_ids))
    alias_map = {aliases[i]: aliases[i].replace(old_prefix, new_prefix, 1) for i in olds}

    warnings = []
    for i in new_ids:
        if i in aliases:
            warnings.append(f"id {i} already used in item.xlsx by '{aliases[i]}'")
    existing = set(aliases.values())
    for a, b in alias_map.items():
        if b in existing:
            warnings.append(f"alias '{b}' already exists in item.xlsx")

    changes = scan(design, alias_map, id_map)
    summary = {}
    for c in changes:
        k = (c["scope"], c["file"], c["sheet"], c["header"])
        summary.setdefault(k, []).append(c["row_id"])
    return {
        "old_prefix": old_prefix, "new_prefix": new_prefix, "next_start": start.strftime("%Y-%m-%d %H:%M:%S"),
        "token_item": token, "id_map": {str(k): v for k, v in id_map.items()}, "alias_map": alias_map,
        "warnings": warnings, "change_count": len(changes),
        "shared_cells": sum(1 for c in changes if c["scope"] == "shared"),
        "summary": [{"scope": sc, "file": f, "sheet": s, "header": h, "cells": len(r), "row_ids": r}
                    for (sc, f, s, h), r in sorted(summary.items())],
        "changes": changes,
    }


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    args = sys.argv[1:]
    if not args:
        print("Error: Missing design folder path")
        sys.exit(1)
    opts = dict(zip(args[1::2], args[2::2]))
    ids = [int(x) for x in opts["--ids"].split(",")] if "--ids" in opts else None
    try:
        print(json.dumps(build(args[0], opts.get("--new-prefix"), ids), ensure_ascii=False))
    except Exception as e:
        print(f"Python Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
