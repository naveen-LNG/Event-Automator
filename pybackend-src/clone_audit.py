"""
clone_audit.py - what each pipeline step wrote, and what it left behind.

Diff: every workbook a step backed up (undo_log.json "modified", or a "<file>.bak" in "created") is compared
with the file now; a workbook the step created counts as all-new rows. Rows are keyed by column A.

Flags, on added/changed rows only (the rows the clone is responsible for):
  source-name    the source event's name (any case)
  other-event    another event of the same type, e.g. BLOCKS2605_* left over from an older clone
  other-id       a known event ID that is neither the target's nor reused on purpose
  dup-key        a key the step made duplicate (the converter stops on these)
  no-package     a store_recharge row added without its store_package row
Read-only. The step's Undo is the way back.
"""
import json
import os
import re
import sys

import openpyxl

import event_checklist

MAX_ROWS = 40           # rows listed per sheet; counts are always full


def pairs(log_dir, step):
    """[(current path, pre-step copy or None when the step created the file)] for the step's xlsx files."""
    path = os.path.join(log_dir, "undo_log.json")
    entry = json.load(open(path, encoding="utf-8")).get(str(step), {}) if os.path.exists(path) else {}
    out = [(m["orig"], m["backup"]) for m in entry.get("modified", []) if isinstance(m, dict)]
    for f in entry.get("created", []):
        if f.lower().endswith(".xlsx.bak"):
            out.append((f[:-4], f))
        elif f.lower().endswith(".xlsx"):
            out.append((f, None))
    return [(o, b) for o, b in out if o.lower().endswith(".xlsx") and os.path.exists(o)]


def read(path):
    """{sheet: (headers, {key: [row, ...]})}; rows whose key cell is empty are skipped."""
    out = {}
    fh = open(path, "rb")          # a handle: openpyxl refuses a ".bak" name
    wb = openpyxl.load_workbook(fh, read_only=True, data_only=False)
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        head = [str(v or "").split("\n")[0].strip() for v in next(it, ())]
        rows = {}
        for r in it:
            if r and r[0] not in (None, ""):
                rows.setdefault(str(r[0]).strip(), []).append(r)
        out[ws.title] = (head, rows)
    wb.close()
    fh.close()
    return out


def cell_text(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def diff_sheet(old, new):
    """[(key, kind, [(header, old, new)])] plus the keys the change made duplicate."""
    head, nrows = new
    orows = old[1] if old else {}
    out, dups = [], []
    for k, rs in nrows.items():
        if len(rs) > len(orows.get(k, [])) and len(rs) > 1:
            dups.append(k)
        if k not in orows:
            out.append((k, "added", [(head[i] if i < len(head) else str(i + 1), "", cell_text(v))
                                     for i, v in enumerate(rs[0]) if v not in (None, "")]))
            continue
        a, b = orows[k][0], rs[0]
        cells = [(head[i] if i < len(head) else str(i + 1), cell_text(a[i] if i < len(a) else None), cell_text(b[i] if i < len(b) else None))
                 for i in range(max(len(a), len(b)))]
        cells = [c for c in cells if c[1] != c[2]]
        if cells:
            out.append((k, "changed", cells))
    out += [(k, "removed", []) for k in orows if k not in nrows]
    return out, dups


def flaggers(design_dir, src, tgt):
    table = event_checklist.events_table(design_dir)
    by = {k.lower(): v for k, v in table.items()}
    t = by.get(tgt.lower(), {})
    typ = (t.get("type") or re.match(r"[A-Za-z]+", tgt)[0]).lower()
    src_rx = re.compile(rf"{re.escape(src)}(?!\d)", re.I) if src and src.lower() != tgt.lower() else None
    same_rx = re.compile(rf"(?<![A-Za-z]){typ}(\d{{4}})(?!\d)", re.I)
    ids = {v["id"]: k for k, v in table.items() if v["id"] != t.get("id")}
    id_rx = re.compile(r"(?<!\d)(20\d{6})(?!\d)")

    def flags(text):
        out = []
        if src_rx and src_rx.search(text):
            out.append(("source-name", src))
        for m in same_rx.finditer(text):
            name = m[0]
            if name.lower() != tgt.lower() and (not src_rx or not src_rx.fullmatch(name)):
                out.append(("other-event", name))
        for m in id_rx.finditer(text):
            if m[1] in ids:
                out.append(("other-id", f"{m[1]} ({ids[m[1]]})"))
        return out
    return flags


def audit_step(log_dir, step, design_dir, src, tgt):
    flags = flaggers(design_dir, src, tgt)
    files, findings = [], []
    for cur, backup in pairs(log_dir, step):
        new = read(cur)
        old = read(backup) if backup else {}
        fname = os.path.basename(cur)
        sheets = []
        for sheet, data in new.items():
            changes, dups = diff_sheet(old.get(sheet), data)
            if not changes and not dups:
                continue
            for k in dups:
                findings.append({"check": "dup-key", "file": fname, "sheet": sheet, "key": k, "detail": f"key {k} now appears {len(data[1][k])} times"})
            for k, kind, cells in changes:
                if kind == "removed":
                    continue
                for h, _o, n in cells:
                    for check, tok in flags(n):
                        findings.append({"check": check, "file": fname, "sheet": sheet, "key": k, "detail": f"{h} = {n[:120]} ({tok})"})
            sheets.append({"sheet": sheet, **{kind: sum(c[1] == kind for c in changes) for kind in ("added", "changed", "removed")},
                           "rows": [{"key": k, "kind": kind, "cells": cells[:12]} for k, kind, cells in changes[:MAX_ROWS]]})
        if "store_recharge" in new and "store_package" in new:
            had = set(old.get("store_recharge", ((), {}))[1])
            for k in new["store_recharge"][1]:
                if k not in had and not k.startswith("//") and k not in new["store_package"][1]:
                    findings.append({"check": "no-package", "file": fname, "sheet": "store_recharge", "key": k,
                                     "detail": "new recharge row has no store_package row with the same ID"})
        files.append({"file": fname, "created": backup is None, "sheets": sheets})
    # one line per (check, file, sheet, key, token): a token repeated across cells of one row is one finding
    seen, uniq = set(), []
    for f in findings:
        sig = (f["check"], f["file"], f["sheet"], f["key"], f["detail"].rsplit("(", 1)[-1])
        if sig not in seen:
            seen.add(sig)
            uniq.append(f)
    return {"step": step, "files": files, "findings": uniq}


def run(log_dir, design_dir, src, tgt, step=None):
    path = os.path.join(log_dir, "undo_log.json")
    steps = [step] if step is not None else sorted(int(k) for k in (json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {})
                                                 if k.isdigit())       # other tabs log under names (trivia_challenge)
    res = [audit_step(log_dir, s, design_dir, src, tgt) for s in steps]
    res = [r for r in res if r["files"]]
    return {"source": src, "target": tgt, "steps": res, "findings": sum(len(r["findings"]) for r in res)}


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument("--log-dir", required=True)
    p.add_argument("--design", required=True)
    p.add_argument("--src", default="")
    p.add_argument("--tgt", required=True)
    p.add_argument("--step", type=int)
    a = p.parse_args()
    try:
        print(json.dumps(run(a.log_dir, a.design, a.src, a.tgt, a.step), ensure_ascii=False))
    except Exception as e:
        print(json.dumps({"error": f"{type(e).__name__}: {e}"}, ensure_ascii=False))
        sys.exit(1)


if __name__ == "__main__":
    main()
