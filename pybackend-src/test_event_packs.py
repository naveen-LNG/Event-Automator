"""event_packs.py checks on sandbox copies of a real workspace (default: trunk WorkSpcae3).

  a  refresh of the live event changes nothing
  b  a same-type clone keeps its letter, rewrites the slot, 19 gifts, 12+12 style rows
  c  a clone onto the previous event's letter is blocked; letter=auto moves it to the partner + its prices
  d  a 4-pack clone: 21 conditions, 25 gifts, 16+16 style rows
  e  a gift ID planted in another branch pushes the new IDs past it
  g  Main Events step 15 (event_pipeline.run_event_packs): same-type source, auto letter, undo backups
  f  re-running an event that owns its slot changes nothing; one whose slot moved on is refused
Usage: test_event_packs.py [design_dir]   (skips when the workspace is missing)
"""
import json
import os
import shutil
import sys
import tempfile

import openpyxl

import branch_ids
import event_packs as ep
from xlsx_safe import load_workbook_frozen

SRC = sys.argv[1] if len(sys.argv) > 1 else r"D:\Work\SkipBo\trunk\design\DesignData\WorkSpcae3\design"
BOOKS = ep.BOOKS + ("events.xlsx",)


def sandbox(root, name):
    d = os.path.join(root, name)
    os.makedirs(d)
    for f in BOOKS:
        shutil.copy2(os.path.join(SRC, f), d)
        os.chmod(os.path.join(d, f), 0o666)
    return d


def add_event(d, name, eid, start, end, like="Blocks2612"):
    p = os.path.join(d, "events.xlsx")
    wb = load_workbook_frozen(p)
    ws = wb["events"]
    h = ep.headers(ws)
    src = next(r for r in range(2, ws.max_row + 1) if ep.as_str(ws.cell(r, 2).value) == like + "活动")
    r = ws.max_row + 1
    for c in range(1, ws.max_column + 1):
        ws.cell(r, c).value = ws.cell(src, c).value
    ws.cell(r, 1).value, ws.cell(r, 2).value = eid, name + "活动"
    ws.cell(r, h["开始时间"]).value, ws.cell(r, h["结束时间"]).value = start + " 00:00:00", end + " 23:59:59"
    wb.save(p)


def run(d, target, apply=True, **kw):
    return ep.Run(d, target, **kw).run(apply=apply, backup_dir=os.path.join(d, "_bak"))


def cond(d, letter):
    wb = openpyxl.load_workbook(os.path.join(d, "condition.xlsx"), read_only=True)
    out = {ep.as_str(r[1]): ep.as_str(r[4]) for r in wb["condition"].iter_rows(values_only=True)
           if ep.as_str(r[1]).startswith(f"{letter}-活动礼包模板条件-")}
    wb.close()
    return out


def gifts(d, evt):
    bk = ep.Book(d, writable=False)
    b = bk.blocks[evt]
    h = bk.h
    rows = {bk.rg.cell(r, 1).value: {k: bk.rg.cell(r, h[k]).value for k in ("Alias", "充值列表", "开放条件", "开始时间", "开关")}
            for r in b["rows"]}
    styles = {f: sum(1 for r in range(2, bk.wb[f]["event_gift_style"].max_row + 1)
                     if branch_ids.to_int(bk.wb[f]["event_gift_style"].cell(r, 1).value) in b["ids"])
              for f in ("store.xlsx", "ui_dec.xlsx")}
    return b, rows, styles


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if not os.path.isdir(SRC):
        print(f"SKIP: {SRC} not found")
        return
    fails = []

    def check(name, ok, info=""):
        print(("PASS " if ok else "FAIL ") + name + (f"  {info}" if not ok else ""))
        if not ok:
            fails.append(name)

    root = tempfile.mkdtemp(prefix="event_packs_test_")
    os.environ.pop(branch_ids.ENV, None)
    try:
        d = sandbox(root, "main")
        # a
        r = run(d, "Blocks2612", apply=False)
        check("a refresh live event: no changes", not r["blockers"] and all(" 0 " in x or "all present" in x or ", 0 cells" in x
                                                                            for v in r["books"].values() for x in v), r["books"])
        # b: Merge2612 (3-pack, from Merge2608 on B) then Blocks2701 (same type as Blocks2612, keeps A)
        add_event(d, "Merge2612", 20261202, "2026-12-17", "2026-12-30")
        add_event(d, "Blocks2701", 20270101, "2026-12-31", "2027-01-13")
        add_event(d, "Sort2701", 20270102, "2027-01-14", "2027-01-27")
        add_event(d, "Merge2702", 20270201, "2027-01-28", "2027-02-15")
        r = run(d, "Merge2612", source="Merge2608", progress=[4, 17, 29], days=[1, 5, 9])
        check("b0 Merge2612 on B", r["letter"] == "B" and r["applied"], r)
        r = run(d, "Blocks2701")
        b, rows, st = gifts(d, "Blocks2701")
        c = cond(d, "A")
        check("b1 Blocks2701 keeps A, source Blocks2612", r["letter"] == "A" and r["source"] == "Blocks2612", r)
        check("b2 thresholds carried from the source's slot", r["progress"] == [300, 1500, 2700] and r["days"] == [1, 5, 9], r)
        check("b3 19 gifts, 12+12 styles", len(b["ids"]) == 19 and st == {"store.xlsx": 12, "ui_dec.xlsx": 12}, (len(b["ids"]), st))
        g = sorted(b["ids"])
        check("b4 slot A points at Blocks2701", c["A-活动礼包模板条件-活动完成"] == "20270101"
              and c["A-活动礼包模板条件-出现条件阶段礼包2"] == "20270101,2,1500,5"
              and c["A-活动礼包模板条件-双-阶段礼包1触发过"] == f"{g[1]},{g[2]}"
              and c["A-活动礼包模板条件-通用-阶段礼包1消失超过1天"] == f"1,{g[1]},{g[2]},{g[3]},{g[4]}", c)
        first = next(v for v in rows.values() if v["Alias"].endswith("初期有骰低"))
        check("b5 dates, alias, prices on A", ep.as_str(first["开始时间"]) == "2026-12-31 00:00:00"
              and "Blocks2701" in first["Alias"] and str(first["充值列表"]).startswith("55001,"), first)
        # c: Sort2701 clones Sort2609 (A) but Blocks2701 holds A
        r = run(d, "Sort2701", apply=False, progress=[300, 1500, 2700], days=[1, 5, 9])
        check("c1 same letter as previous event is blocked", [x["code"] for x in r["blockers"]] == ["same_letter"], r["blockers"])
        r = run(d, "Sort2701", letter="auto", progress=[300, 1500, 2700], days=[1, 5, 9])
        b, rows, st = gifts(d, "Sort2701")
        low = next(v for v in rows.values() if v["Alias"].endswith("初期有骰低"))
        check("c2 auto moves to B with B prices", r["letter"] == "B" and str(low["充值列表"]).startswith("55145,")
              and low["开放条件"].startswith("B-活动礼包模板条件"), (r["letter"], low))
        check("c3 slot B points at Sort2701", cond(d, "B")["B-活动礼包模板条件-活动完成"] == "20270102")
        # d: 4-pack from Merge2610 (C), previous Sort2701 on B
        r = run(d, "Merge2702", source="Merge2610")
        b, rows, st = gifts(d, "Merge2702")
        c = cond(d, "C")
        check("d1 4-pack on C: 25 gifts, 16+16 styles, 21 conditions", r["letter"] == "C" and len(b["ids"]) == 25
              and st == {"store.xlsx": 16, "ui_dec.xlsx": 16} and len(c) == 21
              and c["C-活动礼包模板条件-活动完成"] == "20270201", (r["letter"], len(b["ids"]), st, len(c)))
        # e: a gift ID planted in another "branch"
        other = sandbox(root, "other")
        wb = load_workbook_frozen(os.path.join(other, "store.xlsx"))
        ws = wb["recommend_gift"]
        ws.cell(ws.max_row + 1, 1).value = 11950
        wb.save(os.path.join(other, "store.xlsx"))
        os.environ[branch_ids.ENV] = json.dumps({"other / ws": other})
        add_event(d, "Dessert2702", 20270202, "2027-02-16", "2027-03-01")
        r = run(d, "Dessert2702", source="Dessert2611", progress=[575, 1725, 2875], days=[1, 5, 9])
        check("e  new IDs continue after another branch's 11950", r["gift_ids"][0] == 11951, r["gift_ids"])
        os.environ.pop(branch_ids.ENV, None)
        # f: events that still own their slot re-run with no changes; the others are refused
        for evt in ("Merge2612", "Blocks2701"):
            r = run(d, evt, apply=False, progress=[1, 2, 3], days=[1, 5, 9])
            check(f"f  {evt}: slot taken by a later event, refused", [x["code"] for x in r["blockers"]] == ["owner_live"], r["blockers"])
        for evt in ("Sort2701", "Merge2702", "Dessert2702"):
            r = run(d, evt, apply=False)
            quiet = all((", 0 cells" in x) or (": 0 条件参数" in x) or ("all present" in x) for v in r["books"].values() for x in v)
            check(f"f  re-run {evt}: no changes", not r["blockers"] and quiet, (r["blockers"], r["books"]))
        # g: the step-15 entry point on a fresh copy
        g = sandbox(root, "g")
        add_event(g, "Merge2612", 20261202, "2026-12-17", "2026-12-30")
        import event_pipeline
        logd = os.path.join(root, "glog")
        os.makedirs(logd)
        ok = event_pipeline.run_event_packs(g, "Merge2610", "Merge2612", logd, 14)
        b, rows, st = gifts(g, "Merge2612")
        c = cond(g, "C")
        check("g1 step 15 writes the pack via event_packs", ok and len(b["ids"]) == 25 and b["letter"] == "C"
              and st == {"store.xlsx": 16, "ui_dec.xlsx": 16} and c["C-活动礼包模板条件-活动完成"] == "20261202",
              (ok, len(b["ids"]), b["letter"], st))
        check("g2 condition + ui_dec registered for revert",
              {os.path.basename(m["orig"]) for m in event_pipeline.load_undo_log(logd)["14"]["modified"]}
              == {"condition.xlsx", "ui_dec.xlsx"})
        ok = event_pipeline.run_event_packs(g, "Merge2610", "Merge2612", logd, 14)
        check("g3 re-running step 15 is harmless", ok and len(gifts(g, "Merge2612")[0]["ids"]) == 25)
    finally:
        shutil.rmtree(root, ignore_errors=True)
    print("ALL PASS" if not fails else f"{len(fails)} FAILED: {fails}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
