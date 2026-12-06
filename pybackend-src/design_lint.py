"""
design_lint.py - read-only pre-convert check of one DesignData workspace.

Finds, in one pass, what c_data / the client would otherwise report one error at a time:
  dup-key, dup-alias      two exported rows share a key / Alias in one json table   (c_data: key duplicate)
  dangling-ref            a descriptor Ref cell names a key/Alias that no exported row has (c_data: check ref error)
  retired-ref, retired    a live row points at (or an event owns) an ID default_filter_map.lua drops from the client
  date                    end <= start, unparsable times; events: warning/entrance-close times outside the window
  switch                  two events of one 活动归属 switched on with overlapping dates; a switch left on after the end
  formula-cache           formula cells without a cached value (an openpyxl save blanks them in the export)
  leftover                with --event/--src: the new event's rows still carry the source event's name or ID
  foreign-event           names of other events inside the new event's own workbook (stale keys from an older clone)

    python design_lint.py --ws <workspace dir> [--changed | --all | --files a.xlsx,b.xlsx]
                          [--event Tiles2701 [--src Tiles2611]] [--json]
Default scope: workbooks svn reports modified/added; with none, the event's workbooks; else all.
Never writes anything.
"""
import argparse, datetime, glob, json, os, re, subprocess, sys
from collections import defaultdict

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import xlsx_merge as xm

# Workbooks the Main Events pipeline writes, plus <event>.xlsx.
EVENT_WORKBOOKS = ("answer_challenge", "asset_ref", "bi", "condition", "event_shop", "events", "guide", "icon",
                   "item", "localization_quiz", "pack", "store", "sys", "ui_dec")
TIME_FMTS = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d")
LEFTOVER_OK = {"标签刷新前置活动"}     # names the previous event on purpose
NUM = re.compile(r"-?\d+(\.\d+)?")


def finding(level, check, xlsx, sheet, row, key, detail):
    return {"level": level, "check": check, "xlsx": xlsx, "sheet": sheet, "row": row, "key": str(key), "detail": detail}


# ----------------------------------------------------------------------------- descriptors (app_client only)
class Tables:
    """json table <-> (xlsx, sheet), key column, and every Ref column (plain, map Key, map Value)."""
    def __init__(self, ws):
        self.sheets = defaultdict(list)        # "item.json" -> [(xlsx, sheet)]
        self.json_of = {}                      # (xlsx, sheet) -> "item.json"
        self.keyed = set()                     # json tables c_data builds a key map for (descriptor has a Key)
        self.refs = defaultdict(list)          # (xlsx, sheet) -> [(header, part, "target.json")]; part: None|"key"|"value"
        self.bad = []
        for p in sorted(glob.glob(os.path.join(ws, "descriptor", "app_client", "*.json"))):
            try:
                d = xm.lenient_json(p)
            except Exception as e:
                self.bad.append(f"{os.path.basename(p)}: {e}")
                continue
            for dr in d.get("Directors", []):
                fn = dr.get("FileName")
                xs_list = [(s.get("ExcelName"), s.get("SheetName")) for s in dr.get("ExcelSheets", [])]
                for xs in xs_list:
                    if fn:
                        self.sheets[fn].append(xs)       # one sheet can feed several json tables
                        self.json_of.setdefault(xs, fn)
                        if dr.get("Key"):
                            self.keyed.add(fn)
                for f in dr.get("Fields", []):
                    name = xm.first_line(f.get("Name"))
                    if not name:
                        continue
                    for part, ref in ((None, f.get("Ref")), ("key", (f.get("Key") or {}).get("Ref")),
                                      ("value", (f.get("Value") or {}).get("Ref"))):
                        if ref:
                            for xs in xs_list:
                                self.refs[xs].append((name, part, ref))


class Workspace:
    def __init__(self, ws):
        self.ws, self.t = ws, Tables(ws)
        self._wb = {}
        self._ids = {}

    def path(self, x):
        return os.path.join(self.ws, "design", x + ".xlsx")

    def workbook(self, x, formulas=False):
        k = (x, formulas)
        if k not in self._wb:
            self._wb[k] = xm.load_workbook_sheets(self.path(x), self, x, want_formulas=formulas) \
                if os.path.isfile(self.path(x)) else {}
        return self._wb[k]

    # xm.load_workbook_sheets reads desc.key: empty = column A, which is what c_data keys rows by
    key = {}

    def table_ids(self, j):
        """(keys, aliases) of the exported (non-comment) rows of json table j."""
        if j not in self._ids:
            keys, aliases = set(), set()
            for x, s in self.t.sheets.get(j, ()):
                sd = self.workbook(x).get(s)
                if not sd:
                    continue
                for k, r in sd.rows.items():
                    if k[0] != "K":
                        continue
                    keys.add(k[1])
                    al = r["vals"].get("Alias")
                    if al is not None:
                        aliases.add(str(al).strip())
            self._ids[j] = (keys, aliases)
        return self._ids[j]


def exported(sd):
    """(key tuple, row dict) of rows c_data exports: keyed, not // comments."""
    return [(k, r) for k, r in sd.rows.items() if k[0] == "K"]


def ref_tokens(v, part):
    if v is None or isinstance(v, bool):
        return []
    out = []
    sep = r"[,;|\n]" if part is None else r"[,;|\s]+"     # map cells: "k:v k:v"
    for t in re.split(sep, str(xm.norm(v))):
        t = t.strip()
        if not t:
            continue
        if part == "value":
            if ":" not in t:
                continue
            t = t.split(":", 1)[1].strip()
        else:
            t = t.split(":")[0].strip()
        if t and not (NUM.fullmatch(t) and float(t) == 0):
            out.append(t)
    return out


def as_int(v):
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def parse_time(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, False
    if isinstance(v, datetime.datetime):
        return v, True
    for f in TIME_FMTS:
        try:
            return datetime.datetime.strptime(str(v).strip(), f), True
        except ValueError:
            pass
    return None, True


# ----------------------------------------------------------------------------- checks
def check_dups(W, scope):
    out = []
    for j, sheets in W.t.sheets.items():
        if j not in W.t.keyed or not any(x in scope for x, _ in sheets):
            continue
        by_key, by_alias = defaultdict(list), defaultdict(list)
        for x, s in sheets:
            sd = W.workbook(x).get(s)
            if not sd:
                continue
            for k, r in exported(sd):
                by_key[k[1]].append((x, s, r["row"]))
                al = r["vals"].get("Alias")
                if al is not None and str(al).strip():
                    by_alias[str(al).strip()].append((x, s, r["row"]))
        for key, locs in by_key.items():
            if len(locs) > 1:
                x, s, row = locs[-1]
                out.append(finding("error", "dup-key", x + ".xlsx", s, row, key,
                                   f"{len(locs)} rows of {j} share this key (rows {', '.join(str(l[2]) for l in locs[:5])})"))
        for al, locs in by_alias.items():
            if len(locs) > 1:
                x, s, row = locs[-1]
                out.append(finding("error", "dup-alias", x + ".xlsx", s, row, al,
                                   f"Alias used by {len(locs)} rows of {j} (rows {', '.join(str(l[2]) for l in locs[:5])})"))
    return out


def check_refs(W, scope, ranges, owner=None):
    out = []
    for x in scope:
        for s, sd in W.workbook(x).items():
            refs = W.t.refs.get((x, s))
            if not refs:
                continue
            own_j = W.t.json_of.get((x, s))
            for k, r in exported(sd):
                row_retired = own_j in ranges and _in(ranges[own_j], as_int(k[1]))
                mine = owner is not None and owner(x, r)   # retired-ref only for the event's own rows
                for h, part, tj in refs:
                    for tok in ref_tokens(r["vals"].get(h), part):
                        keys, aliases = W.table_ids(tj)
                        if tok not in keys and tok not in aliases:
                            out.append(finding("error", "dangling-ref", x + ".xlsx", s, r["row"], k[1],
                                               f"{h} = {tok!r} not found in {tj}"))
                        elif mine and not row_retired and tj in ranges and tok in keys and _in(ranges[tj], as_int(tok)):
                            out.append(finding("warn", "retired-ref", x + ".xlsx", s, r["row"], k[1],
                                               f"{h} = {tok} is dropped from the client export by default_filter_map ({tj})"))
    return out


def _in(rng, n):
    return n is not None and any(a <= n <= b for a, b in rng)


def check_dates(W, scope, today):
    out = []
    for x in scope:
        for s, sd in W.workbook(x).items():
            hs = sd.headers
            pairs = [(a, a.replace("开始", "结束")) for a in hs if "开始时间" in a and a.replace("开始", "结束") in hs]
            if not pairs:
                continue
            for k, r in exported(sd):
                v = r["vals"]
                for a, b in pairs:
                    st, has_a = parse_time(v.get(a))
                    en, has_b = parse_time(v.get(b))
                    for col, val, ok, has in ((a, v.get(a), st, has_a), (b, v.get(b), en, has_b)):
                        if has and ok is None:
                            out.append(finding("error", "date", x + ".xlsx", s, r["row"], k[1], f"{col} = {val!r} is not a date/time"))
                    if st and en and en <= st:
                        out.append(finding("error", "date", x + ".xlsx", s, r["row"], k[1], f"{b} {en} is not after {a} {st}"))
                if x == "events" and s == "events":
                    st, _ = parse_time(v.get("开始时间"))
                    en, _ = parse_time(v.get("结束时间"))
                    near, _ = parse_time(v.get("临近结束提示时间"))
                    close, _ = parse_time(v.get("入口关闭时间"))
                    if st and en and near and not (st <= near <= en):
                        out.append(finding("warn", "date", x + ".xlsx", s, r["row"], k[1], f"临近结束提示时间 {near} is outside {st} .. {en}"))
                    if en and close and close < en:
                        out.append(finding("warn", "date", x + ".xlsx", s, r["row"], k[1], f"入口关闭时间 {close} is before 结束时间 {en}"))
    return out


def is_true(v):
    return str(v).strip().upper() in ("TRUE", "1") if v is not None else False


def check_switches(W, today):
    sd = W.workbook("events").get("events")
    if not sd or "控制开关" not in sd.headers:
        return []
    out, on = [], defaultdict(list)
    for k, r in exported(sd):
        v = r["vals"]
        if not is_true(v.get("控制开关")):
            continue
        st, _ = parse_time(v.get("开始时间"))
        en, _ = parse_time(v.get("结束时间"))
        on[str(v.get("活动归属"))].append((k[1], r["row"], st, en, v.get("Alias")))
        if en and en < today:
            out.append(finding("warn", "switch", "events.xlsx", "events", r["row"], k[1],
                               f"控制开关 is TRUE but {v.get('Alias')} ended {en:%Y-%m-%d}"))
    for slot, evs in on.items():
        for i, a in enumerate(evs):
            for b in evs[i + 1:]:
                if a[2] and a[3] and b[2] and b[3] and a[2] <= b[3] and b[2] <= a[3]:
                    out.append(finding("error", "switch", "events.xlsx", "events", b[1], b[0],
                                       f"{b[4]} and {a[4]} (活动归属 {slot}) are both switched on with overlapping dates"))
    return out


def check_formula_caches(W, scope):
    out = []
    for x in scope:
        for s, sd in W.workbook(x, formulas=True).items():
            if not sd.formulas:
                continue
            by_row = {r["row"]: (k, r) for k, r in sd.rows.items()}
            blank = defaultdict(list)
            for (row, c) in sd.formulas:
                if row == 1 or row not in by_row or c >= len(sd.headers) or sd.headers[c].startswith("_col"):
                    continue
                k, r = by_row[row]
                if k[0] == "K" and r["vals"].get(sd.headers[c]) is None:
                    blank[sd.headers[c]].append(row)
            for h, rows in blank.items():
                out.append(finding("warn", "formula-cache", x + ".xlsx", s, rows[0], "",
                                   f"{len(rows)} formula cell(s) in {h} have no cached value; the export will read them as empty. "
                                   f"Open and save the workbook in Excel"))
    return out


def event_names(W):
    sd = W.workbook("events").get("events")
    names = set()
    for _, r in (exported(sd) if sd else []):
        al = str(r["vals"].get("Alias") or "")
        m = re.match(r"([A-Za-z]+\d{4})活动$", al)
        if m:
            names.add(m.group(1))
    return names


def event_id(W, evt):
    sd = W.workbook("events").get("events")
    for k, r in (exported(sd) if sd else []):
        if str(r["vals"].get("Alias") or "").lower() == evt.lower() + "活动":
            return as_int(k[1])
    return None


def check_leftovers(W, scope, evt, src):
    out = []
    tgt_l, src_l = evt.lower(), src.lower()
    tid, sid = event_id(W, evt), event_id(W, src)
    src_pat = re.compile(re.escape(src_l) + (r"|\b" + str(sid) + r"\b" if sid else ""), re.I)
    for x in scope:
        own_wb = x.lower() == tgt_l
        for s, sd in W.workbook(x).items():
            for k, r in exported(sd):
                vals = list(r["vals"].values())
                head = " ".join(str(c) for c in vals[:2] if c is not None).lower()
                if not own_wb and tgt_l not in head and not (tid and str(tid) in head):
                    continue
                for h, c in r["vals"].items():
                    if h in LEFTOVER_OK:
                        continue
                    if c is not None and not isinstance(c, bool) and src_pat.search(str(c)):
                        out.append(finding("warn", "leftover", x + ".xlsx", s, r["row"], k[1],
                                           f"{h} = {str(c)[:60]!r} still names the source event {src}"))
    return out


def check_foreign_events(W, evt):
    """Other events' names inside <evt>.xlsx, one finding per (sheet, name)."""
    names = {n for n in event_names(W) if n.lower() != evt.lower()}
    if not names:
        return []
    pat = re.compile("|".join(sorted(map(re.escape, names), key=len, reverse=True)), re.I)
    hits = defaultdict(list)
    for s, sd in W.workbook(evt.lower()).items():
        for k, r in exported(sd):
            for c in r["vals"].values():
                if c is None or isinstance(c, bool):
                    continue
                for m in set(x.lower() for x in pat.findall(str(c))):
                    hits[(s, m)].append((r["row"], k[1]))
    return [finding("warn", "foreign-event", evt.lower() + ".xlsx", s, rows[0][0], rows[0][1],
                    f"{len(rows)} exported row(s) mention {m}; stale keys from an older clone if not intended")
            for (s, m), rows in sorted(hits.items())]


# ----------------------------------------------------------------------------- scope + main
def svn_changed(ws):
    try:
        p = subprocess.run(["svn", "status", "-q", os.path.join(ws, "design")], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=60)
    except Exception:
        return None
    if p.returncode != 0:
        return None
    out = []
    for line in p.stdout.splitlines():
        if line[:1] in "MAR" and line.lower().endswith(".xlsx"):
            out.append(os.path.basename(line[8:].strip())[:-5])
    return out


def resolve_scope(W, args):
    have = {os.path.basename(p)[:-5] for p in glob.glob(os.path.join(W.ws, "design", "*.xlsx"))
            if not os.path.basename(p).startswith("~$")}
    if args.files:
        names = [f.strip()[:-5] if f.strip().lower().endswith(".xlsx") else f.strip() for f in args.files.split(",") if f.strip()]
        return [n for n in names if n in have], "files"
    if args.all:
        return sorted(have), "all"
    ch = svn_changed(W.ws)
    if ch:
        return sorted(set(ch) & have), "svn-changed"
    if args.event:
        return sorted((set(EVENT_WORKBOOKS) | {args.event.lower()}) & have), "event"
    return sorted(have), "all"


def lint(ws, scope, event=None, src=None, today=None):
    import event_pipeline as ep   # filter-map parser + event-own retired IDs
    W = Workspace(ws)
    today = today or datetime.datetime.now()
    ranges = ep.filter_ranges(ws)
    found = []
    found += [finding("error", "descriptor", d.split(":")[0], "", 0, "", d) for d in W.t.bad]
    found += check_dups(W, scope)
    owner = None
    if event:
        eid, ev_l = event_id(W, event), event.lower()

        def owner(x, r):
            head = " ".join(str(c) for c in list(r["vals"].values())[:2] if c is not None).lower()
            return x.lower() == ev_l or ev_l in head or (eid is not None and str(eid) in head)
    found += check_refs(W, scope, ranges, owner)
    found += check_dates(W, scope, today)
    found += check_switches(W, today)
    found += check_formula_caches(W, scope)
    if event:
        eid = event_id(W, event)
        for j, ids in ep.retired_export_ids(ws, event, eid).items():
            found.append(finding("error", "retired", j, "", 0, ",".join(map(str, ids[:8])),
                                 f"{len(ids)} {event} row(s) in {j} sit inside default_filter_map ranges: the client never loads them"))
        if os.path.isfile(W.path(event.lower())):
            found += check_foreign_events(W, event)
        if src:
            found += check_leftovers(W, scope, event, src)
    order = {"error": 0, "warn": 1, "info": 2}
    found.sort(key=lambda f: (order[f["level"]], f["check"], f["xlsx"], f["sheet"], f["row"]))
    return found


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--ws", required=True, help="workspace dir (…/DesignData/WorkSpcae_X)")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--all", action="store_true")
    g.add_argument("--changed", action="store_true", help="default")
    g.add_argument("--files", help="comma list of workbooks")
    ap.add_argument("--event")
    ap.add_argument("--src")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    if not os.path.isdir(os.path.join(a.ws, "design")):
        print(f"Fatal Error: no design folder under {a.ws}"); sys.exit(2)
    W0 = Workspace(a.ws)
    scope, how = resolve_scope(W0, a)
    t0 = datetime.datetime.now()
    found = lint(a.ws, scope, a.event, a.src)
    summary = {"workspace": a.ws, "scope": how, "workbooks": scope,
               "errors": sum(f["level"] == "error" for f in found),
               "warnings": sum(f["level"] == "warn" for f in found),
               "seconds": round((datetime.datetime.now() - t0).total_seconds(), 1)}
    if a.json:
        print(json.dumps({"summary": summary, "findings": found}, ensure_ascii=False))
    else:
        print(f"Scope ({how}): {len(scope)} workbook(s): {', '.join(scope[:20])}{' …' if len(scope) > 20 else ''}")
        for f in found:
            print(f"[{f['level']}] {f['check']:<13} {f['xlsx']}!{f['sheet']} row {f['row']} key {f['key']}: {f['detail']}")
        print(f"{summary['errors']} error(s), {summary['warnings']} warning(s) in {summary['seconds']} s")
    sys.exit(1 if summary["errors"] else 0)


if __name__ == "__main__":
    main()
