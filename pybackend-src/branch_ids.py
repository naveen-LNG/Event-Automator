"""Cross-branch ID awareness.

Several branches (trunk, Misc, Feature) each have several workspaces, and events are reopened in
parallel in different ones before everything is merged into trunk. Every place that picks a new
ID therefore has to see the IDs the OTHER branch/workspaces already use, or two branches hand out
the same ID and clash on merge.

The app passes every configured branch x workspace design folder in the environment variable
EA_ALL_DESIGN_DIRS (JSON {"Feature / WorkSpcae_NE": "<...>/design", ...}). Allocators keep their
own local rule (max+1, band, section) and ask this module for the highest ID the other folders
use in the same column and range, then take whichever is higher.

Columns are matched by their row-1 header text, not by position, because branches can differ by an
inserted A/B variant column. Commented rows ("//123") still count: the row exists and will be
merged.
"""
import json
import os
import re
import sys

import openpyxl

ENV = "EA_ALL_DESIGN_DIRS"
_active = None          # normalised path of the design folder being edited (excluded from scans)
_cache = {}             # (path, mtime, sheet, header) -> [values]
_log = lambda m: print(m, file=sys.stderr)      # stdout of most callers is JSON


def set_logger(fn):
    global _log
    _log = fn


def set_active(design_dir):
    """Mark the design folder being edited; it is left out of the foreign scan."""
    global _active
    _active = _norm(design_dir) if design_dir else None


def _norm(p):
    return os.path.normcase(os.path.realpath(p))


def design_dirs():
    """{label: design dir} for every other configured branch x workspace that exists on disk."""
    try:
        raw = json.loads(os.environ.get(ENV) or "{}")
    except ValueError:
        raw = {}
    out = {}
    for label, d in raw.items():
        if d and os.path.isdir(d) and _norm(d) != _active:
            out[label] = d
    return out


def to_int(v):
    """'//1095', ' 1095 ', 1095.0 -> 1095; anything else -> None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().lstrip("/").strip()
    return int(s) if re.fullmatch(r"-?\d+", s) else None


def _header(text):
    return str(text or "").split("\n")[0].strip()


def header_of(ws, col):
    """Row-1 header of a column in an open worksheet (used to find the same column elsewhere)."""
    return _header(ws.cell(1, col).value)


def _column(path, sheet, col, header, until=None):
    key = (path, os.path.getmtime(path), sheet, col, header, until)
    if key in _cache:
        return _cache[key]
    vals = []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        _cache[key] = vals
        return vals
    try:
        if sheet in wb.sheetnames:
            rows = wb[sheet].iter_rows(values_only=True)
            first = next(rows, None) or ()
            idx = col - 1
            if header:
                names = [_header(h) for h in first]
                if header in names:
                    idx = names.index(header)
                elif idx >= len(names) or names[idx] != header:
                    idx = None      # column renamed/absent in that branch: skip rather than guess
            if idx is not None:
                for r in rows:
                    if r is None:
                        continue
                    if until and str(r[0] or "").replace(" ", "") == until:
                        break       # e.g. a section divider row: ids below it are another range
                    if idx < len(r):
                        vals.append(r[idx])
    finally:
        wb.close()
    _cache[key] = vals
    return vals


def foreign_values(xlsx, sheet, col=1, header=None, until=None):
    """[(label, raw value)] of one column in every other branch/workspace."""
    out = []
    for label, d in design_dirs().items():
        p = os.path.join(d, xlsx)
        if os.path.isfile(p):
            out.extend((label, v) for v in _column(p, sheet, col, header, until) if v is not None)
    return out


def foreign_ints(xlsx, sheet, col=1, header=None, lo=None, hi=None, pred=None, until=None):
    """[(label, int)] of one column elsewhere, kept to lo <= id < hi and pred(id)."""
    out = []
    for label, v in foreign_values(xlsx, sheet, col, header, until):
        n = to_int(v)
        if n is None or (lo is not None and n < lo) or (hi is not None and n >= hi):
            continue
        if pred and not pred(n):
            continue
        out.append((label, n))
    return out


def foreign_max(xlsx, sheet, col=1, header=None, lo=None, hi=None, pred=None, until=None):
    """(highest id, label it came from) elsewhere, or (None, None)."""
    best = (None, None)
    for label, n in foreign_ints(xlsx, sheet, col, header, lo, hi, pred, until):
        if best[0] is None or n > best[0]:
            best = (n, label)
    return best


def foreign_set(xlsx, sheet, col=1, header=None, lo=None, hi=None, pred=None):
    return {n for _, n in foreign_ints(xlsx, sheet, col, header, lo, hi, pred)}


def bump(next_id, xlsx, sheet, col=1, header=None, lo=None, hi=None, pred=None, what="", until=None):
    """Return max(next_id, highest id elsewhere + 1) and log when another branch moved it."""
    fmax, label = foreign_max(xlsx, sheet, col, header, lo, hi, pred, until)
    if fmax is not None and fmax + 1 > next_id:
        _log(f"[branch IDs] {what or xlsx + ' ' + sheet}: {label} already uses up to {fmax}; "
             f"using {fmax + 1} instead of {next_id}.")
        return fmax + 1
    return next_id


def bump_band(next_id, band, xlsx, sheet, col=1, header=None, what=""):
    """Same as bump() but only looks at ids in the same block of `band` (e.g. id//100 groups)."""
    lo = (next_id // band) * band if band else None
    return bump(next_id, xlsx, sheet, col, header, lo=lo, hi=lo + band if band else None, what=what)


def free_after(next_id, xlsx, sheet, col=1, header=None, taken=(), what=""):
    """next_id moved past anything used elsewhere, then past ids already taken locally."""
    n = bump(next_id, xlsx, sheet, col, header, what=what)
    taken = set(taken)
    while n in taken:
        n += 1
    return n


def foreign_max_suffix(xlsx, sheet, col, pattern, header=None):
    """Highest number captured by `pattern` (one group) in a text column elsewhere, e.g.
    r'^FRAME_SHOP_(\\d+)$'. Returns (n, label) or (None, None)."""
    rx = re.compile(pattern)
    best = (None, None)
    for label, v in foreign_values(xlsx, sheet, col, header):
        m = rx.search(str(v).strip().lstrip("/").strip())
        if m:
            n = int(m.group(1))
            if best[0] is None or n > best[0]:
                best = (n, label)
    return best


def next_event_id(design, start_date=None):
    """Next free events.xlsx events ID (yyyymmNN) here and in every other branch/workspace.
    start_date 'yyyy-mm-dd' picks the month; without it, the month of the highest ID."""
    set_active(design)
    p = os.path.join(design, "events.xlsx")
    header = None
    local = []
    if os.path.isfile(p):
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        try:
            ws = wb["events"]
            rows = ws.iter_rows(values_only=True)
            header = _header((next(rows, None) or (None,))[0])
            local = [n for n in (to_int(r[0]) for r in rows if r) if n is not None]
        finally:
            wb.close()
    ids = [("this workspace", n) for n in local] + foreign_ints("events.xlsx", "events", 1, header)
    ids = [(lab, n) for lab, n in ids if 10 ** 7 <= n < 10 ** 8 and 1 <= n // 100 % 100 <= 12]   # yyyymmNN only
    if start_date:
        m = re.fullmatch(r"(\d{4})-(\d{2})-\d{2}", start_date.strip())
        if not m:
            raise ValueError(f"start date must be yyyy-mm-dd: {start_date}")
        month = int(m.group(1) + m.group(2))
    elif ids:
        month = max(n for _, n in ids) // 100
    else:
        raise ValueError("no events IDs found and no start date given")
    same = [(lab, n) for lab, n in ids if n // 100 == month]
    top = max(same, key=lambda t: t[1]) if same else (None, None)
    nxt = (top[1] + 1) if top[1] else month * 100 + 1
    if nxt % 100 == 0:
        raise ValueError(f"month {month} already has 99 events")
    return {"next_id": str(nxt), "month": str(month), "highest": str(top[1]) if top[1] else None,
            "highest_in": top[0], "used": sorted({str(n) for _, n in same})}


def next_event_id_main():
    """CLI: next_event_id <design dir> [yyyy-mm-dd] -> JSON {success, next_id, ...}."""
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        res = {"success": True, **next_event_id(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 and sys.argv[2] else None)}
    except Exception as e:
        res = {"success": False, "error": str(e)}
    print(json.dumps(res, ensure_ascii=False))


def _selfcheck():
    import shutil
    import tempfile
    tmp = tempfile.mkdtemp()
    try:
        def ws_dir(name, rows, header=("ID", "Name")):
            d = os.path.join(tmp, name, "design")
            os.makedirs(d)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "item"
            ws.append(list(header))
            for r in rows:
                ws.append(r)
            wb.save(os.path.join(d, "item.xlsx"))
            return d
        mine = ws_dir("mine", [[100, "a"], [101, "b"]])
        feat = ws_dir("feat", [[100, "a"], ["//105", "c"], [230, "x"]])
        shifted = ws_dir("shifted", [["n", 999]], header=("Alias", "ID"))   # ID moved to column B
        os.environ[ENV] = json.dumps({"Mine": mine, "Feature / WorkSpcae_NE": feat, "Shifted": shifted})
        set_active(mine)
        logs = []
        set_logger(logs.append)
        assert set(design_dirs()) == {"Feature / WorkSpcae_NE", "Shifted"}
        assert bump(102, "item.xlsx", "item", 1, "ID", lo=100, hi=200) == 106     # commented row counts
        assert bump(102, "item.xlsx", "item", 1, "ID") == 1000                    # header found in col B
        assert bump(102, "item.xlsx", "item", 1, "ID", lo=100, hi=110) == 106
        assert bump_band(102, 100, "item.xlsx", "item", 1, "ID") == 106
        assert bump(500, "item.xlsx", "item", 1, "ID", lo=100, hi=300) == 500     # already higher
        assert free_after(102, "item.xlsx", "item", 1, "ID", taken={1000, 1001}) == 1002
        assert foreign_max_suffix("item.xlsx", "item", 2, r"^(\d+)$", header="Name") == (None, None)
        assert bump(102, "item.xlsx", "item", 1, "ID", lo=100, hi=200, until="//105") == 102   # stops at divider
        assert "Feature / WorkSpcae_NE" in logs[0] and "106" in logs[0]
        os.environ[ENV] = ""
        assert design_dirs() == {} and bump(7, "item.xlsx", "item") == 7          # no env = old behaviour

        def events(d, ids):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "events"
            ws.append(["活动ID\nyyyymmNN", "Alias"])
            for i in ids:
                ws.append([i, "x"])
            wb.save(os.path.join(d, "events.xlsx"))
        events(mine, ["// 下方为正常双周活动", "10000001", "20261201", 20261101])
        events(feat, ["//20261202", 20270101])
        os.environ[ENV] = json.dumps({"Mine": mine, "Feature / WorkSpcae_NE": feat})
        assert next_event_id(mine, "2026-12-15")["next_id"] == "20261203"           # commented foreign row counts
        assert next_event_id(mine, "2026-12-15")["highest_in"] == "Feature / WorkSpcae_NE"
        assert next_event_id(mine, "2027-02-01")["next_id"] == "20270201"
        assert next_event_id(mine)["next_id"] == "20270102"                          # month of the highest ID
        # A user-added 4th branch counts like the built-ins; one not checked out is skipped.
        live = ws_dir("liveops1", [[100, "a"], [150, "z"]])
        events(live, [20270105])
        os.environ[ENV] = json.dumps({"Mine": mine, "Feature / WorkSpcae_NE": feat, "LiveOps1 / WorkSpcae3": live,
                                      "QE / WorkSpcae3": os.path.join(tmp, "not_checked_out", "design")})
        assert set(design_dirs()) == {"Feature / WorkSpcae_NE", "LiveOps1 / WorkSpcae3"}
        assert next_event_id(mine)["next_id"] == "20270106"
        assert next_event_id(mine)["highest_in"] == "LiveOps1 / WorkSpcae3"
        assert bump(102, "item.xlsx", "item", 1, "ID", lo=100, hi=200) == 151
        os.environ[ENV] = ""
        print("branch_ids selfcheck OK")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    _selfcheck()
