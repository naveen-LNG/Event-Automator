"""Column (schema) check before an xlsx branch -> target merge.

Compares every sheet of every workbook the source changed since BASE in three versions:
base (source@BASE), source (working copy) and target (working copy), and classifies column changes
that xlsx_merge.py does not decide on its own (it matches columns by first-line header name and only
appends source-only columns at the end of the target sheet).

Usage:
  py -3 xlsx_schema_check.py --branch-ws <source WS> --trunk-ws <target WS> [--base REV] [--files a.xlsx,b.xlsx] [--out DIR]
Writes <out>/schema_report.md and schema_report.json; exit code 0 even when decisions are needed.
"""
import argparse, datetime, glob, json, os, sys
from collections import defaultdict
import xlsx_merge as xm

AB_MARK = "$"   # A/B variant columns carry a $suffix, e.g. "关卡$Z01", "礼包Id$LNFF2"

def descriptor_fields(ws_root):
    """(xlsx, sheet) -> set of descriptor field names (first line)."""
    out = defaultdict(set)
    for fam in xm.DESC_FAMILIES:
        for p in glob.glob(os.path.join(ws_root, "descriptor", fam, "*.json")):
            try: d = xm.lenient_json(p)
            except Exception: continue
            for dr in d.get("Directors", []):
                names = {xm.first_line(f.get("Name")) for f in dr.get("Fields", []) if f.get("Name")}
                for s in dr.get("ExcelSheets", []):
                    out[(s.get("ExcelName"), s.get("SheetName"))] |= names
    return out

def similarity(a_sheet, a_col, b_sheet, b_col):
    """Share of common keyed rows whose values in a_col (sheet a) and b_col (sheet b) are equal."""
    keys = [k for k in a_sheet.rows if k[0] == "K" and k in b_sheet.rows
            and (a_sheet.rows[k]["vals"].get(a_col) is not None or b_sheet.rows[k]["vals"].get(b_col) is not None)]
    if not keys: return 0.0   # ponytail: blank-on-both rows ignored, else sparse columns all look "equal"
    same = sum(1 for k in keys if xm.eq(a_sheet.rows[k]["vals"].get(a_col), b_sheet.rows[k]["vals"].get(b_col)))
    return same / len(keys)

def filled(sheet, col):
    return sum(1 for r in sheet.rows.values() if r["vals"].get(col) is not None)

def check_sheet(xlsx, sname, base, src, tgt, dfields_src, dfields_tgt):
    """Return list of findings for one sheet. Each: dict(kind, column, detail, action, ask)."""
    F = []
    def add(kind, col, detail, action, ask=False):
        F.append({"kind": kind, "column": col, "detail": detail, "action": action, "ask": ask})
    bcols = base.named if base else []
    scols, tcols = src.named, tgt.named
    s_added = [c for c in scols if c not in bcols] if base else []
    s_removed = [c for c in bcols if c not in scols]
    t_added = [c for c in tcols if c not in bcols] if base else []
    t_removed = [c for c in bcols if c not in tcols]

    # renames on the source side: removed + added column with mostly equal values (tool would duplicate it)
    renamed_src = {}
    for rc in s_removed:
        best = max(((similarity(base, rc, src, ac), ac) for ac in s_added), default=(0, None))
        if best[1] and best[0] >= 0.8:
            renamed_src[rc] = best[1]
            in_tgt = "target still has the OLD name" if rc in tcols else ("target already has the NEW name" if best[1] in tcols else "target has neither")
            add("renamed-in-source", f"{rc} -> {best[1]}", f"{best[0]:.0%} of shared rows equal; {in_tgt}",
                "rename the target header to the new name before merging (else the tool appends a duplicate column)", ask=rc in tcols)
    renamed_tgt = {}
    for rc in t_removed:
        best = max(((similarity(base, rc, tgt, ac), ac) for ac in t_added), default=(0, None))
        if best[1] and best[0] >= 0.8:
            renamed_tgt[rc] = best[1]
            add("renamed-in-target", f"{rc} -> {best[1]}", f"{best[0]:.0%} equal; source still uses '{rc}'",
                "source edits to this column will be appended as a duplicate old-named column: map them to the target name", ask=True)

    # both sides added the same column under different names (e.g. EN vs CN header)
    paired = {}
    for c in s_added:
        if c in tcols or c in renamed_src.values(): continue
        cands = [tc for tc in t_added if tc not in scols and tc not in renamed_tgt.values()]
        best = max(((similarity(src, c, tgt, tc), tc) for tc in cands), default=(0, None))
        same_pos = [tc for tc in cands if tgt.named.index(tc) == src.named.index(c)]
        if best[1] and (best[0] >= 0.8 or (same_pos and best[1] in same_pos and best[0] > 0)):
            paired[c] = best[1]
            add("same-column-different-name", f"{c} (source) = {best[1]} (target)", f"{best[0]:.0%} of filled shared rows equal",
                "merge source values INTO the target column (rename the source header to the target name first); else a duplicate column is appended", ask=True)

    for c in s_added:
        if c in renamed_src.values() or c in paired: continue
        ab = AB_MARK in c
        if c in tcols:
            add("added-both-sides", c, "source and target both added it", "matched by name; overlapping cells go through normal conflict rules")
        else:
            nodesc = (xlsx, sname) in dfields_tgt and c not in dfields_tgt[(xlsx, sname)] and c not in dfields_src.get((xlsx, sname), set())
            add("added-in-source", c, ("A/B variant column; " if ab else "") + f"{filled(src, c)} rows filled" + ("; NOT in any descriptor (c_data will ignore it)" if nodesc else ""),
                "tool appends it at the END of the target sheet" + ("; id values in $ columns are NOT remapped by --remap" if ab else ""),
                ask=ab or nodesc)
    for c in s_removed:
        if c in renamed_src: continue
        if c in tcols:
            add("removed-in-source", c, f"target still has it ({filled(tgt, c)} rows filled)" + ("; A/B column (test ended?)" if AB_MARK in c else ""),
                "tool keeps the target column (it never deletes columns): decide keep, or delete it in the target + descriptor", ask=True)
    for c in t_added:
        if c in renamed_tgt.values() or c in s_added or c in paired.values(): continue
        add("added-in-target", c, ("A/B variant column; " if AB_MARK in c else "") + f"{filled(tgt, c)} rows filled in target",
            "rows the source ADDS will have this column blank: decide blank, copy a default, or copy from a sibling row", ask=True)
    for c in t_removed:
        if c in renamed_tgt: continue
        if c in scols:
            changed = 0
            if base:
                changed = sum(1 for k, r in src.rows.items() if k in base.rows and not xm.eq(r["vals"].get(c), base.rows[k]["vals"].get(c)))
                changed += sum(1 for k, r in src.rows.items() if k not in base.rows and r["vals"].get(c) is not None)
            add("removed-in-target", c, f"source still uses it; {changed} source cells changed/added since base",
                "those values would be LOST (or re-add the column): decide drop, or re-add it in the target + descriptor", ask=changed > 0)

    # order-only change: harmless for the tool (by name), but positional pastes break
    if base and not (s_added or s_removed) and scols != bcols:
        add("reordered-in-source", "", "same columns, new order", "merged by name; no action")
    if base and not (t_added or t_removed) and tcols != bcols:
        add("reordered-in-target", "", "same columns, new order", "merged by name; no action")
    # duplicate header names (tool suffixes them #2: fragile)
    for c in set(scols) | set(tcols):
        if "#" in c and c.split("#")[-1].isdigit():
            add("duplicate-header", c, "two columns share one header", "merged positionally by occurrence: check by hand", ask=True)
    return F

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--branch-ws", required=True); ap.add_argument("--trunk-ws", required=True)
    ap.add_argument("--base", type=int); ap.add_argument("--files"); ap.add_argument("--out")
    a = ap.parse_args()
    src_ws, tgt_ws = os.path.abspath(a.branch_ws), os.path.abspath(a.trunk_ws)
    url = xm.svn_item(src_ws, "url")
    try: turl = xm.svn_item(tgt_ws, "url")
    except Exception: turl = tgt_ws
    base_rev = a.base or xm.load_state().get(f"{url} -> {turl}", {}).get("merged_branch_rev") or xm.copy_point(url)
    out = a.out or os.path.join(xm.DATA_DIR, "out", "schema_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
    os.makedirs(out, exist_ok=True)
    only = set(a.files.split(",")) if a.files else None
    desc = xm.Descriptors(src_ws, tgt_ws)
    df_src, df_tgt = descriptor_fields(src_ws), descriptor_fields(tgt_ws)
    xl = [r for s, r in xm.branch_changes(src_ws, base_rev) if r.startswith("design/") and r.lower().endswith(".xlsx") and s != "D"]
    res = {"source": src_ws, "target": tgt_ws, "base_rev": base_rev, "sheets": []}
    print(f"base r{base_rev}; {len(xl)} changed workbooks", flush=True)
    for rel in xl:
        x = os.path.basename(rel)
        if only and x not in only: continue
        tp = os.path.join(tgt_ws, rel)
        if not os.path.isfile(tp):
            res["sheets"].append({"xlsx": x, "sheet": "*", "findings": [{"kind": "new-workbook", "column": "", "detail": "target lacks the workbook", "action": "copied verbatim by the tool; --remap does NOT touch it", "ask": False}]}); continue
        bp = xm.fetch_base(url, base_rev, rel)
        S = xm.load_workbook_sheets(os.path.join(src_ws, rel), desc, x)
        T = xm.load_workbook_sheets(tp, desc, x)
        B = xm.load_workbook_sheets(bp, desc, x) if bp else {}
        for sn, s in S.items():
            if sn not in T:
                res["sheets"].append({"xlsx": x, "sheet": sn, "findings": [{"kind": "new-sheet", "column": "", "detail": "target lacks the sheet", "action": "tool adds it", "ask": False}]}); continue
            f = check_sheet(x, sn, B.get(sn), s, T[sn], df_src, df_tgt)
            if f: res["sheets"].append({"xlsx": x, "sheet": sn, "findings": f})
        for sn in T:
            if sn not in S and sn in B:
                res["sheets"].append({"xlsx": x, "sheet": sn, "findings": [{"kind": "sheet-removed-in-source", "column": "", "detail": "source deleted the sheet", "action": "tool keeps it in target: decide", "ask": True}]})
    json.dump(res, open(os.path.join(out, "schema_report.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    asks = [(e["xlsx"], e["sheet"], f) for e in res["sheets"] for f in e["findings"] if f["ask"]]
    lines = [f"# Column check {os.path.basename(src_ws)} -> {os.path.basename(tgt_ws)} (base r{base_rev})", "",
             f"Sheets with column changes: {len(res['sheets'])}; decisions needed: {len(asks)}", "",
             "| Decide | Workbook!Sheet | Kind | Column | Detail | Default action |", "|---|---|---|---|---|---|"]
    for e in res["sheets"]:
        for f in e["findings"]:
            lines.append(f"| {'**YES**' if f['ask'] else ''} | {e['xlsx']}!{e['sheet']} | {f['kind']} | {f['column']} | {f['detail']} | {f['action']} |")
    open(os.path.join(out, "schema_report.md"), "w", encoding="utf-8").write("\n".join(lines) + "\n")
    print(f"{len(res['sheets'])} sheets with column changes, {len(asks)} need a decision -> {out}", flush=True)

if __name__ == "__main__":
    sys.exit(main())
