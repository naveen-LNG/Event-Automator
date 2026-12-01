"""Album card collection: write the next cycle into the design workbooks.

Puts together the three dry runs (card_collection_plan / _rename / _calc_copy):
  card_collection  new cycle row, 8 cloned card packs, calc blocks, card pack shop
  item             8 cloned card-pack items + the shop token item, renamed
  difficulty_control  card_collection_active_level_v2 (calc), refresh_by_day event 2-4 times
  store            recommend_gift windows (+ shared rename cells)
  every "shared" rename cell (rows reused each cycle), and events/events rows of events that
  start in the new cycle. Other per-event rows (live events, pass seasons, event workbooks) are
  only reported: they get new packs when their own tabs clone them.

Without --apply nothing is saved: every edit runs in memory and the plan is printed.
Usage: update_card_collection.py <design_dir> <calc.xlsx> [--weeks N] [--event-starts d1,..,d4]
                                 [--apply] [--backup-dir DIR]
"""
import copy
import datetime as dt
import json
import os
import shutil
import sys
import tempfile
from collections import defaultdict

import openpyxl

import branch_ids
import card_collection_calc_copy as ccc
import card_collection_plan as ccp
import card_collection_rename as ccr
from xlsx_safe import load_workbook_frozen

ALWAYS = ["card_collection.xlsx", "item.xlsx", "difficulty_control.xlsx", "store.xlsx"]


def hdr(v):
    return str(v or "").split("\n")[0].strip()


def col(ws, prefix):
    """1-based column whose row-1 header starts with prefix (exact match preferred)."""
    names = [hdr(c.value) for c in ws[1]]
    if prefix in names:
        return names.index(prefix) + 1
    for i, n in enumerate(names):
        if n.startswith(prefix):
            return i + 1
    raise ValueError(f"{ws.title}: no column '{prefix}'")


def last_row(ws):
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, 1).value not in (None, ""):
            return r
    return 1


def row_of(ws, rid):
    for r in range(2, ws.max_row + 1):
        if branch_ids.to_int(ws.cell(r, 1).value) == rid or str(ws.cell(r, 1).value).strip() == str(rid):
            return r
    raise ValueError(f"{ws.title}: no row with id {rid}")


def like(value, template):
    """value in the template cell's type: '15' stays text, 12071 stays a number."""
    if value is None:
        return None
    if isinstance(template, str):
        return ccc.norm(value) if not isinstance(value, str) else value
    n = branch_ids.to_int(value)
    if n is not None and isinstance(template, (int, float)) and not isinstance(template, bool):
        return n
    if isinstance(template, float):
        try:
            return float(value)
        except (TypeError, ValueError):
            pass
    return value


def snapshot(ws, r):
    return [(c.value, copy.copy(c._style)) for c in ws[r]]


def paste(ws, r, snap, values=None):
    """Write a captured row at r (style + values), then overwrite {col: value}."""
    for i, (v, st) in enumerate(snap, start=1):
        c = ws.cell(r, i)
        c.value, c._style = v, copy.copy(st)
    for ci, v in (values or {}).items():
        ws.cell(r, ci).value = like(v, snap[ci - 1][0] if ci <= len(snap) else v)


class Run:
    def __init__(self, design, calc, weeks=None, starts=None):
        self.design, self.calc = design, calc
        if not os.path.isfile(calc):            # fail before the minute-long scan
            raise ValueError(f"calc workbook not found: {calc}")
        self.plan = ccp.plan(design, weeks, starts)
        old_ids = [int(k) for k in self.plan["pack_ids"]]
        self.rename = ccr.build(design, ids=[self.plan["pack_ids"][str(k)] for k in old_ids])
        self.id_map = {int(k): v for k, v in self.plan["pack_ids"].items()}
        self.subst = ccr.make_subst(self.rename["alias_map"], self.id_map)
        self.start = dt.date.fromisoformat(self.plan["cycle_start"][:10])
        self.log = defaultdict(list)
        self.warnings = list(self.plan["warnings"]) + list(self.rename["warnings"])
        self.skipped = defaultdict(int)
        self.calc_wb = openpyxl.load_workbook(calc, data_only=True)

    # ---- which workbooks, and are they writable ----
    def books(self):
        files = set(ALWAYS)
        for c in self.rename["changes"]:
            if c["scope"] == "shared" or (c["file"], c["sheet"]) == ("events.xlsx", "events"):
                files.add(c["file"])
        return sorted(files)

    def locked(self):
        return [f for f in self.books() if not os.access(os.path.join(self.design, f), os.W_OK)]

    # ---- edits ----
    def calc_block(self, wb, xlsx, sheet, resize=False):
        spec = next(b for b in ccc.BLOCKS if b[2] == xlsx and b[3] == sheet)
        ws = wb[sheet]
        width = max(i for i, c in enumerate(ws[1], start=1) if c.value not in (None, ""))
        t_header = [ws.cell(1, j + 1).value for j in range(width)]
        c_header, rows = ccc.read_block(self.calc_wb[spec[0]], spec[1], width)
        cols = ccc.owned_cols(xlsx, sheet, t_header, c_header)
        if rows and all(r[j] is None for r in rows for j in cols[1:]):
            raise ValueError(f"{spec[0]}!{spec[1]}: no cached values - open the calc workbook in Excel and save it")
        have = last_row(ws) - 1
        if len(rows) != have and not resize:
            raise ValueError(f"{xlsx}/{sheet}: calc has {len(rows)} rows, sheet {have}; fix the calc block first")
        tmpl = snapshot(ws, last_row(ws))
        for i in range(have + 1, len(rows) + 1):          # more weeks: clone the last row
            paste(ws, i + 1, tmpl)
        if len(rows) < have:                               # fewer weeks: drop the tail
            ws.delete_rows(len(rows) + 2, have - len(rows))
        changed = 0
        for i, row in enumerate(rows):
            for j in cols:
                c = ws.cell(i + 2, j + 1)
                new = like(row[j], c.value if c.value is not None else row[j])
                if ccc.norm(new) != ccc.norm(c.value):
                    c.value = new
                    changed += 1
        self.log[xlsx].append(f"{sheet}: {changed} cells from calc ({len(rows)} rows, was {have})")
        return rows

    def card_collection(self, wb):
        p = self.plan
        ws = wb["card_collection"]
        src = row_of(ws, p["after_cycle"])
        snap = snapshot(ws, src)
        r = last_row(ws) + 1
        c_first, c_firstseq = col(ws, "首次开启弹框的奖励内容"), col(ws, "首次开启弹框的奖励序列")
        paste(ws, r, snap, {
            1: p["cycle_id"], col(ws, "开始时间"): p["cycle_start"], col(ws, "结束时间"): p["cycle_end"],
            col(ws, "卡包列表"): ",".join(str(v) for v in self.id_map.values()),
            col(ws, "卡包商店代币ID"): p["token_item"]["new"],
            c_first: self.subst(str(snap[c_first - 1][0] or ""), raw_ids=False),
            c_firstseq: self.subst(str(snap[c_firstseq - 1][0] or ""), raw_ids=False)})
        self.log["card_collection.xlsx"].append(f"card_collection: cycle {p['cycle_id']} at row {r} "
                                                f"(cloned from cycle {p['after_cycle']}; its 活动开关 left as is)")
        ws = wb["卡包"]
        c_conv = col(ws, "转化卡包Id")
        r = last_row(ws)
        for old, new in self.id_map.items():
            snap = snapshot(ws, row_of(ws, old))
            conv = branch_ids.to_int(snap[c_conv - 1][0])
            r += 1
            paste(ws, r, snap, {1: new, c_conv: self.id_map.get(conv, conv) if conv else None})
        self.log["card_collection.xlsx"].append(f"卡包: {len(self.id_map)} packs cloned")
        for sheet in ("抽卡_新旧", "抽卡_新旧_效率区间", "新卡卡包修正"):
            self.calc_block(wb, "card_collection.xlsx", sheet)
        ws = wb["卡包商店"]
        c_list = col(ws, "商品列表")
        lists = [ws.cell(i, c_list).value for i in range(2, last_row(ws) + 1)]
        rows = self.calc_block(wb, "card_collection.xlsx", "卡包商店", resize=True)
        for i in range(len(rows)):
            ws.cell(i + 2, c_list).value = self.subst(str(lists[min(i, len(lists) - 1)]), raw_ids=False)
        self.log["card_collection.xlsx"].append(f"卡包商店: 商品列表 renamed on {len(rows)} rows")

    def item(self, wb):
        ws = wb["item"]
        aliases = {}
        ids = {}
        for r in range(2, ws.max_row + 1):
            n = branch_ids.to_int(ws.cell(r, 1).value)
            if n is not None:
                ids[r] = n
                aliases[n] = r
        clones = list(self.id_map.items()) + [(self.plan["token_item"]["old"], self.plan["token_item"]["new"])]
        snaps = {old: snapshot(ws, aliases[old]) for old, _ in clones}   # before any insert moves rows
        c_alias = col(ws, "Alias")

        def anchor(new):
            return max((r for r, n in ids.items() if n < new), key=lambda r: ids[r])
        for old, new in sorted(clones, key=lambda x: (anchor(x[1]), x[1]), reverse=True):
            a = anchor(new)
            ws.insert_rows(a + 1)
            snap = snaps[old]
            paste(ws, a + 1, snap, {1: new, c_alias: self.subst(str(snap[c_alias - 1][0]), raw_ids=False)})
        self.log["item.xlsx"].append(f"item: {len(clones)} items inserted (8 packs + shop token "
                                     f"{self.plan['token_item']['new']})")

    def difficulty_control(self, wb):
        self.calc_block(wb, "difficulty_control.xlsx", "card_collection_active_level_v2")
        ws = wb["refresh_by_day"]
        c = col(ws, "集卡活动V2刷新时间")
        for rid, when in self.plan["refresh_by_day"].items():
            ws.cell(row_of(ws, int(rid)), c).value = when
        self.log["difficulty_control.xlsx"].append("refresh_by_day: 集卡活动V2刷新时间 for events 2-4")

    def store(self, wb):
        ws = wb["recommend_gift"]
        cs, ce = col(ws, "开始时间"), col(ws, "结束时间")
        for gid, (s, e) in self.plan["recommend_gift"].items():
            r = row_of(ws, int(gid))
            ws.cell(r, cs).value, ws.cell(r, ce).value = s, e
        self.log["store.xlsx"].append(f"recommend_gift: {len(self.plan['recommend_gift'])} windows")

    def renames(self, f, wb):
        drift = []
        n = 0
        for c in self.rename["changes"]:
            if c["file"] != f or (f, c["sheet"]) == ("card_collection.xlsx", "卡包商店"):
                continue
            ws = wb[c["sheet"]]
            if c["scope"] != "shared":
                when = ws.cell(c["row"], col(ws, "开始时间")).value if (f, c["sheet"]) == ("events.xlsx", "events") else None
                if not when or ccp._date(when) < self.start:     # live or past event: leave it
                    self.skipped[f"{f}/{c['sheet']}"] += 1
                    continue
            cell = ws.cell(c["row"], c["col"])
            if str(cell.value) != c["old"]:
                drift.append(f"{f}/{c['sheet']}!{cell.coordinate}")
                continue
            cell.value = like(c["new"], cell.value)
            n += 1
        if drift:
            raise ValueError(f"cells changed since the scan: {', '.join(drift[:10])}")
        if n:
            self.log[f].append(f"rename: {n} cells")

    def run(self, apply=False, backup_dir=None):
        locked = self.locked()
        if locked:
            raise ValueError("read-only (svn:needs-lock, take a lock first): " + ", ".join(locked))
        opened = {}
        for f in self.books():
            wb = load_workbook_frozen(os.path.join(self.design, f))
            opened[f] = wb
            if f == "card_collection.xlsx":
                self.card_collection(wb)
            elif f == "item.xlsx":
                self.item(wb)
            elif f == "difficulty_control.xlsx":
                self.difficulty_control(wb)
            elif f == "store.xlsx":
                self.store(wb)
            self.renames(f, wb)
        for c in self.rename["changes"]:          # per-event hits in workbooks this run never opens
            if c["file"] not in opened:
                self.skipped[f"{c['file']}/{c['sheet']}"] += 1
        if apply:                       # every edit succeeded in memory before the first save
            backup_dir = backup_dir or os.path.join(
                tempfile.gettempdir(), "EventAutomator_backups", f"album_{dt.datetime.now():%Y%m%d_%H%M%S}")
            os.makedirs(backup_dir, exist_ok=True)
            for f in opened:
                shutil.copy2(os.path.join(self.design, f), os.path.join(backup_dir, f))
            for f, wb in opened.items():
                wb.save(os.path.join(self.design, f))
        return {"applied": apply, "backup_dir": backup_dir if apply else None,
                "plan": {k: v for k, v in self.plan.items() if k != "warnings"},
                "alias_map": self.rename["alias_map"], "books": dict(self.log),
                "per_event_left": dict(self.skipped), "warnings": self.warnings,
                "next": ["coder_convert.bat in this workspace", "server convert for difficulty_control "
                         "(tell the server owner)", "switch off the previous cycle row when it ends, if that is the practice"]}


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    if len(a) < 2:
        print("Error: usage update_card_collection.py <design_dir> <calc.xlsx> [--weeks N] "
              "[--event-starts d1,..,d4] [--apply] [--backup-dir DIR]")
        sys.exit(1)
    flags = {"--apply"} & set(a)
    rest = [x for x in a[2:] if x not in flags]
    o = dict(zip(rest[::2], rest[1::2]))
    try:
        starts = [ccp._date(x) for x in o["--event-starts"].split(",")] if "--event-starts" in o else None
        run = Run(a[0], a[1], int(o["--weeks"]) if "--weeks" in o else None, starts)
        print(json.dumps(run.run("--apply" in flags, o.get("--backup-dir")), ensure_ascii=False, default=str))
    except Exception as e:
        print(f"Python Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
