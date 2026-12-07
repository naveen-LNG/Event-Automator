"""Dry run for the cycle-tab writers: run the real writer on a scratch copy of the design folder,
then report every cell it changed. The real workspace is only read.

  python dry_run.py <writer> <design dir> <payload.json>                       payload writers (update_*)
  python dry_run.py trivia_challenge_cycle <branch root> <workspace> <dirs json> [questions source]
  python dry_run.py update_chapter <branch root> <payload.json>                  workbook steps only
  python dry_run.py --selfcheck

JSON on stdout: {success, changes:[{workbook, sheet, key, column, old, new}], warnings, workbooks, log, error?}
Rows are matched by their column-A ID (n-th occurrence when repeated), columns by row-1 header.
"""
import contextlib
import hashlib
import importlib
import io
import json
import os
import shutil
import stat
import sys
import tempfile

import openpyxl

import branch_ids

PAYLOAD_WRITERS = {"update_minigames", "update_bp", "update_hbp", "update_decoration_shop", "update_robot_pvp",
                   "update_resident_task", "update_weekly_gift", "update_full_screen_gift", "update_endless_treasure"}
MAX_CHANGES = 5000
# Chapter steps that only write inside the design folder; the rest touch the client, svn, Unity or tools.
CHAPTER_PREVIEW_STEPS = ("validate", "reward", "asset", "qa")


class _Out(io.StringIO):
    def reconfigure(self, **kw):  # writers call sys.stdout.reconfigure
        pass


def _sha(p):
    with open(p, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def _files(root):
    out = {}
    for d, _, fs in os.walk(root):
        for f in fs:
            p = os.path.join(d, f)
            out[os.path.relpath(p, root)] = p
    return out


def _header(v):
    return str(v if v is not None else "").split("\n")[0].strip()


def _jsonable(v):
    return v if v is None or isinstance(v, (int, float, bool, str)) else str(v)


def _sheet_rows(ws):
    """{(id, n): (row values)} plus {column name: index}; names are row-1 headers made unique."""
    rows = list(ws.iter_rows(values_only=True))
    # Trailing all-empty columns are save artefacts (sheet dimension), not data.
    width = max((i + 1 for r in rows for i, v in enumerate(r) if v not in (None, "")), default=0)
    first = rows[0] if rows else ()
    cols = {}
    for i in range(width):
        name = _header(first[i]) if i < len(first) else ""
        letter = openpyxl.utils.get_column_letter(i + 1)
        name = name or letter
        cols[name if name not in cols else f"{name} [{letter}]"] = i
    keyed, seen = {}, {}
    for r in rows[1:]:
        if not any(v not in (None, "") for v in r):
            continue
        k = _header(r[0]) if r else ""
        seen[k] = seen.get(k, 0) + 1
        keyed[(k, seen[k])] = r
    return cols, keyed


def diff_workbook(old_path, new_path, label):
    """Cell changes old -> new. A formula the writer kept compares as formula text, else as its cached value."""
    changes, warnings = [], []
    old_f = openpyxl.load_workbook(old_path, read_only=True)
    old_v = openpyxl.load_workbook(old_path, read_only=True, data_only=True)
    new_f = openpyxl.load_workbook(new_path, read_only=True)
    try:
        for name in new_f.sheetnames:
            if name not in old_f.sheetnames:
                warnings.append(f"{label}: new sheet {name}")
                continue
            cols_n, rows_n = _sheet_rows(new_f[name])
            cols_o, rows_o = _sheet_rows(old_f[name])
            _, vals_o = _sheet_rows(old_v[name])
            if list(cols_n) != list(cols_o):
                warnings.append(f"{label}/{name}: header row changed")
            cols = list(cols_n) + [c for c in cols_o if c not in cols_n]
            at = lambda r, i: r[i] if i is not None and i < len(r) else None

            for key in list(rows_n) + [k for k in rows_o if k not in rows_n]:
                rn, ro, rv = rows_n.get(key, ()), rows_o.get(key, ()), vals_o.get(key, ())
                if rn == ro and list(cols_n) == list(cols_o):
                    continue
                for c in cols:
                    nv, i_o = at(rn, cols_n.get(c)), cols_o.get(c)
                    if isinstance(nv, str) and nv.startswith("="):
                        ov = at(ro, i_o)
                    else:
                        ov = at(rv, i_o) if at(rv, i_o) is not None else at(ro, i_o)
                    if ov != nv and not (ov in (None, "") and nv in (None, "")):
                        key_txt = key[0] if key[1] == 1 else f"{key[0]} (#{key[1]})"
                        changes.append({"workbook": label, "sheet": name, "key": key_txt, "column": c,
                                        "old": _jsonable(ov), "new": _jsonable(nv)})
        for name in old_f.sheetnames:
            if name not in new_f.sheetnames:
                warnings.append(f"{label}: sheet {name} removed")
    finally:
        old_f.close(); old_v.close(); new_f.close()
    return changes, warnings


def _run_module(script, argv):
    out = _Out()
    code = 0
    old_argv = sys.argv
    sys.argv = [script] + argv
    try:
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
            importlib.import_module(script).main()
    except SystemExit as e:
        code = e.code if isinstance(e.code, int) else (0 if e.code is None else 1)
    except Exception as e:
        out.write(f"\nPython Error: {e}")
        code = 1
    finally:
        sys.argv = old_argv
    return code, out.getvalue()


def dry_run(script, args):
    if script == "trivia_challenge_cycle":
        branch, ws = args[0], args[1]
        design = os.path.join(branch, "design", "DesignData", ws, "design")
    elif script == "update_chapter":
        with open(args[1], "r", encoding="utf-8-sig") as f:
            ws = json.load(f)["workspace"]
        design = os.path.join(args[0], "design", "DesignData", ws, "design")
    elif script in PAYLOAD_WRITERS:
        design, ws = args[0], os.path.basename(os.path.dirname(os.path.normpath(args[0])))
    else:
        return {"success": False, "error": f"no dry run for {script}", "changes": [], "warnings": [], "workbooks": []}
    if not os.path.isdir(design):
        return {"success": False, "error": f"design folder not found: {design}", "changes": [], "warnings": [], "workbooks": []}

    tmp = tempfile.mkdtemp(prefix="ea_dry_")
    try:
        # Same <branch>/design/DesignData/<ws>/design shape, so writers that walk up stay in the sandbox.
        fake_branch = os.path.join(tmp, "branch")
        box = os.path.join(fake_branch, "design", "DesignData", ws, "design")
        shutil.copytree(design, box, ignore=shutil.ignore_patterns(".svn", "~$*"))
        originals = {rel: os.path.join(design, rel) for rel in _files(box)}
        for p in _files(box).values():
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
        extra = {}      # sandbox path -> (real path, label) for files outside the design folder

        skipped = []
        restore = []
        if script == "trivia_challenge_cycle":
            argv = [fake_branch, ws, "run"] + list(args[2:])
        elif script == "update_chapter":
            import chapter_core
            from pathlib import Path
            with open(args[1], "r", encoding="utf-8-sig") as f:
                payload = json.load(f)
            skipped = [s for s in payload.get("steps", []) if s not in CHAPTER_PREVIEW_STEPS]
            payload["steps"] = [s for s in payload.get("steps", []) if s in CHAPTER_PREVIEW_STEPS]
            box_payload = os.path.join(tmp, "payload.json")
            with open(box_payload, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            # Real branch for reads (client art, ids); design writes land in the sandbox.
            restore = [(chapter_core.Cfg, "design", chapter_core.Cfg.design),
                       (chapter_core.Cfg, "design_root", chapter_core.Cfg.design_root)]
            chapter_core.Cfg.design = lambda self: Path(box)
            chapter_core.Cfg.design_root = lambda self: Path(box).parent
            argv = ["run", args[0], box_payload]
            script = "chapter_update"
        else:
            with open(args[1], "r", encoding="utf-8-sig") as f:
                payload = json.load(f)
            calc = payload.get("robot_calc_path")
            if script == "update_robot_pvp" and calc and os.path.isfile(calc):
                box_calc = os.path.join(tmp, os.path.basename(calc))
                shutil.copy2(calc, box_calc)
                os.chmod(box_calc, stat.S_IWRITE | stat.S_IREAD)
                extra[box_calc] = (calc, os.path.basename(calc))
                payload["robot_calc_path"] = box_calc
            box_payload = os.path.join(tmp, "payload.json")
            with open(box_payload, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            argv = [box, box_payload]

        # Allocators must still treat the REAL folder as "this one", not as a foreign branch.
        real_set_active = branch_ids.set_active
        branch_ids.set_active = lambda d: real_set_active(design)
        try:
            if script == "chapter_update" and not payload["steps"]:
                code, log = 0, ""
            else:
                code, log = _run_module(script, argv)
        finally:
            branch_ids.set_active = real_set_active
            for obj, name, fn in restore:
                setattr(obj, name, fn)

        changes, warnings, workbooks = [], [], []
        pairs = [(originals.get(rel), p, rel.replace("\\", "/")) for rel, p in _files(box).items()]
        pairs += [(real, p, label) for p, (real, label) in extra.items()]
        for real, p, label in pairs:
            if real is None or not os.path.exists(real):
                if not label.lower().endswith(".bak"):
                    warnings.append(f"would create {label}")
                continue
            if label.lower().endswith(".bak") or _sha(real) == _sha(p):
                continue    # writers refresh their own .bak copies
            workbooks.append(label)
            if not os.access(real, os.W_OK):
                warnings.append(f"{label} is read-only (svn:needs-lock): take a lock before applying")
            if label.lower().endswith(".xlsx"):
                c, w = diff_workbook(real, p, label)
                changes += c
                warnings += w
        warnings += [l.strip() for l in log.splitlines() if l.strip().upper().startswith("WARNING")]
        warnings += [f"step '{s}' is not simulated: it writes outside the design folder or needs Unity/svn" for s in skipped]
        if script == "update_decoration_shop":
            warnings.append("placeholder PNG copies in ResourcesAb/Icon are not simulated")
        if len(changes) > MAX_CHANGES:
            warnings.append(f"{len(changes)} changes, first {MAX_CHANGES} listed")
            changes = changes[:MAX_CHANGES]
        res = {"success": code == 0, "changes": changes, "warnings": warnings, "workbooks": workbooks, "log": log}
        if code != 0:
            res["error"] = (log.strip().splitlines() or ["writer failed"])[-1]
        return res
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def selfcheck():
    tmp = tempfile.mkdtemp()
    try:
        a, b = os.path.join(tmp, "a.xlsx"), os.path.join(tmp, "b.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "s"
        for r in (["ID", "Name\nnote", "N"], [1, "x", 5], ["//", "div", None], [2, "y", 6]):
            ws.append(r)
        wb.save(a)
        ws.insert_rows(3)                       # shifted rows still match by ID
        ws.cell(3, 1, 9); ws.cell(3, 2, "new")
        ws.cell(5, 3, 7)                        # ID 2: N 6 -> 7
        wb.save(b)
        ch, _ = diff_workbook(a, b, "a.xlsx")
        got = sorted((c["key"], c["column"], c["old"], c["new"]) for c in ch)
        assert got == [("2", "N", 6, 7), ("9", "ID", None, 9), ("9", "Name", None, "new")], got
        assert dry_run("nope", [])["success"] is False

        # End to end with a stand-in writer: it edits the sandbox, the real folder stays byte-identical.
        import types
        design = os.path.join(tmp, "WS", "design")
        os.makedirs(design)
        shutil.copy2(a, os.path.join(design, "a.xlsx"))
        os.chmod(os.path.join(design, "a.xlsx"), stat.S_IREAD)
        pl = os.path.join(tmp, "p.json")
        with open(pl, "w") as f:
            f.write("{}")

        def fake_main():
            p = os.path.join(sys.argv[1], "a.xlsx")
            w = openpyxl.load_workbook(p)
            w.active.cell(2, 3, 99)
            w.save(p)
            print("WARNING: stand-in")
        sys.modules["fake_writer"] = types.SimpleNamespace(main=fake_main)
        PAYLOAD_WRITERS.add("fake_writer")
        before = _sha(os.path.join(design, "a.xlsx"))
        r = dry_run("fake_writer", [design, pl])
        assert r["success"] and r["workbooks"] == ["a.xlsx"], r
        assert [(c["key"], c["column"], c["old"], c["new"]) for c in r["changes"]] == [("1", "N", 5, 99)], r["changes"]
        assert any("read-only" in w for w in r["warnings"]) and "WARNING: stand-in" in r["warnings"]
        assert _sha(os.path.join(design, "a.xlsx")) == before
        os.chmod(os.path.join(design, "a.xlsx"), stat.S_IWRITE | stat.S_IREAD)
        print("dry_run selfcheck OK")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    real_out = sys.stdout
    if sys.argv[1:] == ["--selfcheck"]:
        selfcheck()
        return
    if len(sys.argv) < 4:
        print("usage: dry_run.py <writer> <args...> | --selfcheck")
        sys.exit(1)
    res = dry_run(sys.argv[1], sys.argv[2:])
    real_out.write(json.dumps(res, ensure_ascii=False, default=str) + "\n")
    sys.exit(0 if res["success"] else 1)


if __name__ == "__main__":
    main()
