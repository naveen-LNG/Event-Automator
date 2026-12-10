"""Localization > Since last release.

Diffs the working copy of localization.xlsx + localization_quiz.xlsx (uncommitted edits
included) against a baseline SVN revision and lists the rows that need translating;
writes approved translations back through Excel COM with a backup, a journal and Undo.

Commands (payload = JSON file in argv[1], one JSON object printed):
  loc_diff         scan          {design_path, cache_dir, state_path, base?, corrections_root?}
  loc_diff_export  1:1 xlsx      {rows, out_path}
  loc_diff_write   write         {design_path, edits, journal_root}
  loc_diff_undo    undo last     {design_path, journal_root}

Columns are found by header (row 1, first line): 文本枚举 / 英语 / 德语..丹麦语.
"""
import collections, datetime, hashlib, io, json, os, re, shutil, subprocess, sys, unicodedata
import xml.etree.ElementTree as ET

import openpyxl

FILES = ["localization.xlsx", "localization_quiz.xlsx"]
KEY_H, EN_H = "文本枚举", "英语"
LANG_H = {"德语": "DE", "西班牙语": "ES", "荷兰语": "NL", "瑞典语": "SV", "法语": "FR", "丹麦语": "DA"}
LANGS = list(LANG_H.values())
ARCHIVE_SHEETS = {"localize_旧活动备份", "localize_零使用", "Quiz_备份"}
SHARED_SHEETS = {"localize_event_fixed"}
TICKET_RE = re.compile(r"MN04-(\d+)")
EVENT_RE = re.compile(r"([A-Z]+[A-Z_]*?)(\d{4})")
UNIFY = [("’", "'"), ("‘", "'"), ("“", '"'), ("”", '"'), ("…", "..."), (" ", " ")]
KEEP_FILE = "keep_english.json"
SVN_TIMEOUT = 90   # svn cat of a revision where the file did not exist hangs forever


def norm(v):
    t = unicodedata.normalize("NFKC", str(v))
    for a, b in UNIFY:
        t = t.replace(a, b)
    return re.sub(r"\s+", " ", t).strip()


def strip_accents(v):
    return "".join(c for c in unicodedata.normalize("NFKD", str(v)) if not unicodedata.combining(c))


def text(v):
    return None if v in (None, "") else str(v)


def event_of(key):
    m = EVENT_RE.search(key.upper())
    return (m.group(1).split("_")[-1] + m.group(2)) if m else ""


LOOSE_RE = re.compile(r"<[^<>]*>|[^\w\s]")
PH_RE = re.compile(r"%\d+\$[sd]|%[sd%]|\{\w*\}|\\n")


def loose(v):
    """Case, tags and punctuation ignored: 'GOOD' == 'Good!', '<b>Tap</b>' == 'Tap'."""
    return re.sub(r"\s+", " ", LOOSE_RE.sub(" ", norm(v).lower())).strip()


def nothing_to_translate(en):
    return not re.search(r"[^\W\d_]{3,}", PH_RE.sub(" ", en))


def looks_like_name(en):
    # ponytail: Title-Case, <= 4 words; a heuristic, so the row is only marked "keep EN?", never skipped
    words = en.split()
    return 0 < len(words) <= 4 and all(w[:1].isupper() or w[:1].isdigit() for w in words)


# ---------------------------------------------------------------- reading

def headers(row):
    return [str(h).split("\n")[0].strip() if h is not None else "" for h in row]


def load(src, file_name):
    """{(file, sheet): {"rows": {key: (en, {lang: text}, excel_row)}, "dups": [key]}}"""
    wb = openpyxl.load_workbook(src if isinstance(src, str) else io.BytesIO(src), read_only=True, data_only=True)
    out = {}
    try:
        for ws in wb.worksheets:
            it = ws.iter_rows()
            hdr = headers(c.value for c in next(it, ()))
            if KEY_H not in hdr or EN_H not in hdr:
                continue
            ki, ei = hdr.index(KEY_H), hdr.index(EN_H)
            li = {LANG_H[h]: i for i, h in enumerate(hdr) if h in LANG_H}
            rows, dups = {}, []
            for cells in it:
                if len(cells) <= ki or cells[ki].value in (None, ""):
                    continue
                k = str(cells[ki].value).strip()
                if k in rows:
                    dups.append(k)
                get = lambda i: text(cells[i].value) if len(cells) > i else None
                rows[k] = (get(ei), {l: get(i) for l, i in li.items()}, cells[ki].row)
            out[(file_name, ws.title)] = {"rows": rows, "dups": dups}
    finally:
        wb.close()
    return out


def load_dir(design_path):
    data = {}
    for f in FILES:
        p = os.path.join(design_path, f)
        if os.path.exists(p):
            data.update(load(p, f))
    return data


# ---------------------------------------------------------------- svn + baseline

def _cache_name(design_path, tail):
    return hashlib.sha1(os.path.abspath(design_path).lower().encode("utf-8")).hexdigest()[:12] + "_" + tail


def svn_log(design_path, cache_dir, limit=300):
    """Newest-first [{rev, author, date, msg, ticket}] for localization.xlsx; cached copy when SVN is unreachable."""
    cache = os.path.join(cache_dir, _cache_name(design_path, "svnlog.json"))
    try:
        r = subprocess.run(["svn", "log", "--xml", "--non-interactive", "-l", str(limit), FILES[0]],
                           cwd=design_path, capture_output=True, timeout=120, stdin=subprocess.DEVNULL)
        if r.returncode:
            raise RuntimeError(r.stderr.decode("utf-8", "ignore").strip())
        log = []
        for e in ET.fromstring(r.stdout).iter("logentry"):
            msg = (e.findtext("msg") or "").strip()
            m = TICKET_RE.search(msg)
            log.append({"rev": int(e.get("revision")), "author": (e.findtext("author") or "").split("@")[0],
                        "date": (e.findtext("date") or "")[:10], "msg": msg.splitlines()[0][:120] if msg else "",
                        "ticket": int(m.group(1)) if m else None})
        os.makedirs(cache_dir, exist_ok=True)
        json.dump({"at": datetime.datetime.now().isoformat(timespec="seconds"), "log": log},
                  open(cache, "w", encoding="utf-8"), ensure_ascii=False)
        return log, None
    except Exception as exc:  # noqa: BLE001 - reported to the user with the cached fallback
        if os.path.exists(cache):
            c = json.load(open(cache, encoding="utf-8"))
            return c["log"], "SVN unreachable (%s); using the log cached %s." % (str(exc)[:80], c["at"])
        return [], "SVN unreachable and no cached log: %s" % str(exc)[:160]


def auto_baseline(log):
    """Last commit carrying the previous release ticket (MN04-237xx): 12.17 on trunk -> r136170."""
    current = next((e["ticket"] for e in log if e["ticket"]), None)
    if current is None:
        return None
    return next((e for e in log if e["ticket"] and e["ticket"] < current), None)


def svn_cat(design_path, file_name, rev, cache_dir):
    out = os.path.join(cache_dir, _cache_name(design_path, "r%s_%s" % (rev, file_name)))
    if os.path.exists(out):
        return open(out, "rb").read()
    r = subprocess.run(["svn", "cat", "-r", str(rev), "--non-interactive", file_name], cwd=design_path,
                       capture_output=True, timeout=SVN_TIMEOUT, stdin=subprocess.DEVNULL)
    if r.returncode:
        raise RuntimeError(r.stderr.decode("utf-8", "ignore").strip()[:200])
    tmp = out + ".tmp"
    open(tmp, "wb").write(r.stdout)
    os.replace(tmp, out)
    return r.stdout


def load_rev(design_path, rev, cache_dir):
    data = {}
    for f in FILES:
        if os.path.exists(os.path.join(design_path, f)):
            data.update(load(svn_cat(design_path, f, rev, cache_dir), f))
    return data


# ---------------------------------------------------------------- the rules

def diff(base, head, keep=frozenset()):
    """Rows of live sheets that need work, plus reports. Pure: no I/O."""
    base_where = {}
    for (f, s), d in base.items():
        for k in d["rows"]:
            base_where.setdefault(k, (f, s))
    head_keys = {k for d in head.values() for k in d["rows"]}

    tm, by_tr = {}, {}          # English -> real translation set; translation set -> English (baseline)
    for side in (base, head):
        for (f, s), d in side.items():
            for k, (en, langs, _) in d["rows"].items():
                full = tuple(langs.get(l) for l in LANGS)
                if en and all(full) and not all(v == en for v in full):
                    tm.setdefault(norm(en), dict(langs))
                    if side is base:
                        by_tr.setdefault(full, en)

    rows, rep = [], collections.defaultdict(list)
    for (f, s), d in head.items():
        live = s not in ARCHIVE_SHEETS
        for k in d["dups"]:
            rep["dup_keys"].append({"file": f, "sheet": s, "key": k, "live": live})
        if not live:
            continue
        dup = set(d["dups"])
        for k, (en, langs, xrow) in d["rows"].items():
            if k.startswith("//") or not en:
                continue
            if (f, s) in base and k in base[(f, s)]["rows"]:
                bf, bs = f, s
            else:
                bf, bs = base_where.get(k, (None, None))
            old_en, old_langs = (base[(bf, bs)]["rows"][k][:2] if bf else (None, {}))
            st = []
            if bf is None:
                st.append("new")
            elif old_en != en:
                if norm(old_en or "") == norm(en):
                    rep["en_typo_only"].append({"sheet": s, "key": k})
                else:
                    st.append("en_changed")
                    if any(langs.get(l) and langs.get(l) == old_langs.get(l) for l in LANGS):
                        st.append("stale")
            elif bs != s:
                rep["moved"].append({"sheet": s, "key": k, "from": bs})
            if bf and old_en == en:
                ch = [l for l in LANGS if langs.get(l) != old_langs.get(l)]
                if ch:
                    acc = [l for l in ch if langs.get(l) and old_langs.get(l)
                           and strip_accents(langs[l]) == strip_accents(old_langs[l])]
                    lost = [l for l in acc if strip_accents(langs[l]) == langs[l]]
                    rep["lang_only"].append({"sheet": s, "key": k, "langs": ch, "accents_lost": lost})
            empty = [l for l in LANGS if not langs.get(l)]
            if empty:
                st.append("gap")
            all_en = all(langs.get(l) == en for l in LANGS)
            if all_en:
                st.append("placeholder")
            full = tuple(langs.get(l) for l in LANGS)
            src = by_tr.get(full) if all(full) and not all_en else None
            if src and loose(src) != loose(en) and "stale" not in st:
                st.append("clone_stale")  # advisory: translations equal another English string's
            needs_work = any(x in st for x in ("gap", "placeholder", "stale"))
            if all_en and (k in keep or looks_like_name(en) or nothing_to_translate(en)):
                st.append("keep_en")      # confirmed keys stop needing work; guesses still ask
            if not st:
                continue
            if not (needs_work or {"new", "en_changed", "clone_stale"} & set(st)):
                continue
            if s in SHARED_SHEETS:
                st.append("shared")
            if k in dup:
                st.append("dup_key")
            proposed = {}
            hit = tm.get(norm(en))
            if needs_work and hit and k not in keep:
                proposed = {l: hit[l] for l in LANGS if hit.get(l) != langs.get(l)}
                if proposed:
                    st.append("tm")
            rows.append({"id": "%s|%s|%s" % (f, s, k), "file": f, "sheet": s, "key": k, "row": xrow,
                         "event": event_of(k), "en": en, "old_en": old_en if old_en != en else None,
                         "langs": langs, "old_langs": old_langs if bf else {}, "status": st,
                         "needs": needs_work and k not in keep, "proposed": proposed})
    for (f, s), d in base.items():
        for k, (en, _, _) in d["rows"].items():
            if not k.startswith("//") and k not in head_keys and s not in ARCHIVE_SHEETS:
                rep["deleted"].append({"sheet": s, "key": k, "en": en})
    return rows, dict(rep)


def counts(rows, rep):
    c = collections.Counter()
    for r in rows:
        c.update(r["status"])
        c["needs"] += r["needs"]
    c.update({k: len(v) for k, v in rep.items()})
    return dict(c)


# ---------------------------------------------------------------- commands

def load_keep(corrections_root):
    p = os.path.join(corrections_root or "", KEEP_FILE)
    try:
        return frozenset(json.load(open(p, encoding="utf-8-sig")).get("keys", []))
    except (OSError, ValueError, AttributeError):
        return frozenset()


def scan(p):
    design, cache = p["design_path"], p["cache_dir"]
    if not os.path.exists(os.path.join(design, FILES[0])):
        return {"error": "localization.xlsx not found in %s" % design}
    os.makedirs(cache, exist_ok=True)
    log, warn = svn_log(design, cache)
    state = {}
    if p.get("state_path") and os.path.exists(p["state_path"]):
        state = json.load(open(p["state_path"], encoding="utf-8"))
    wskey = os.path.abspath(design).lower()
    if p.get("base") == "auto":            # forget a chosen baseline
        state.pop(wskey, None)
        p = {**p, "base": None}
        if p.get("state_path"):
            json.dump(state, open(p["state_path"], "w", encoding="utf-8"))
    remembered = state.get(wskey)
    auto = auto_baseline(log)
    if p.get("base"):
        base_rev, source = int(p["base"]), "chosen"
    elif remembered:
        base_rev, source = int(remembered), "remembered"
    elif auto:
        base_rev, source = auto["rev"], "release ticket"
    else:
        return {"error": "No baseline: the log has no earlier release ticket. Pick a revision.",
                "log": log, "warning": warn}
    if p.get("base") and p.get("state_path"):
        state[wskey] = base_rev
        json.dump(state, open(p["state_path"], "w", encoding="utf-8"))
    try:
        base = load_rev(design, base_rev, cache)
    except Exception as exc:  # noqa: BLE001
        return {"error": "Could not fetch r%s: %s" % (base_rev, exc), "log": log, "warning": warn}
    head = load_dir(design)
    rows, rep = diff(base, head, load_keep(p.get("corrections_root")))
    entry = next((e for e in log if e["rev"] == base_rev), None)
    mtimes = {f: datetime.datetime.fromtimestamp(os.path.getmtime(os.path.join(design, f))).isoformat(timespec="seconds")
              for f in FILES if os.path.exists(os.path.join(design, f))}
    return {"design_path": design, "baseline": {"rev": base_rev, "source": source, "entry": entry,
                         "auto_rev": auto["rev"] if auto else None},
            "current_ticket": next((e["ticket"] for e in log if e["ticket"]), None),
            "log": log[:80], "warning": warn, "mtimes": mtimes,
            "rows": rows, "reports": rep, "counts": counts(rows, rep)}


EXPORT_HEAD = ["#", "File", "Sheet", "Key", "Status", "Old English", "English"] + LANGS


def export(p):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "since_last_release"
    ws.append(EXPORT_HEAD)
    for i, r in enumerate(p["rows"], 1):
        vals = {**r.get("langs", {}), **{k: v for k, v in (r.get("edit") or {}).items()}}
        ws.append([i, r["file"], r["sheet"], r["key"], " ".join(r["status"]), r.get("old_en") or "", r["en"]]
                  + [vals.get(l) or "" for l in LANGS])
    wb.save(p["out_path"])
    back = list(openpyxl.load_workbook(p["out_path"], read_only=True).active.iter_rows(min_row=2, values_only=True))
    bad = [i for i, (row, r) in enumerate(zip(back, p["rows"]), 1) if row[0] != i or row[3] != r["key"]]
    return {"path": p["out_path"], "rows": len(back), "expected": len(p["rows"]), "mismatches": bad[:10]}


# ---------------------------------------------------------------- write-back

def _resolve(design, edits):
    """Check every edit against the file as it is now. Returns (ok, skipped); ok carries row/col."""
    by_file = collections.defaultdict(list)
    for e in edits:
        if e.get("lang") not in LANGS or e.get("file") not in FILES:
            raise ValueError("bad edit %r" % (e,))
        by_file[e["file"]].append(e)
    ok, skipped = [], []
    for f, es in by_file.items():
        cur = load(os.path.join(design, f), f)
        for e in es:
            d = cur.get((f, e["sheet"]))
            row = d and d["rows"].get(e["key"])
            if not row:
                skipped.append({**e, "why": "key not found"}); continue
            if e["key"] in d["dups"]:
                skipped.append({**e, "why": "duplicate key in sheet"}); continue
            now = row[1].get(e["lang"])
            if (now or None) != (e.get("expect") or None):
                skipped.append({**e, "why": "changed since the scan", "now": now}); continue
            if (now or None) == (e.get("value") or None):
                skipped.append({**e, "why": "already this value"}); continue
            ok.append({**e, "row": row[2]})
    return ok, skipped


def _com_apply(design, edits):
    """edits: [{file, sheet, key, lang, row, expect, value}]; re-checks each cell under COM before writing."""
    from xlsx_merge import Excel, write_cell
    by_file = collections.defaultdict(list)
    for e in edits:
        by_file[e["file"]].append(e)
    done, skipped = [], []
    xl = Excel()
    try:
        for f, es in by_file.items():
            wb = xl.open(os.path.join(design, f))
            try:
                for sheet, ss in _group(es, "sheet").items():
                    ws = wb.Worksheets(sheet)
                    width = ws.UsedRange.Columns.Count
                    hdr = headers(ws.Cells(1, c).Value2 for c in range(1, width + 1))
                    kc, col = hdr.index(KEY_H) + 1, {LANG_H[h]: i + 1 for i, h in enumerate(hdr) if h in LANG_H}
                    for e in ss:
                        r = e["row"]
                        if str(ws.Cells(r, kc).Value2 or "").strip() != e["key"]:
                            skipped.append({**e, "why": "row moved under Excel"}); continue
                        now = text(ws.Cells(r, col[e["lang"]]).Value2)
                        if (now or None) != (e.get("expect") or None):
                            skipped.append({**e, "why": "changed since the scan", "now": now}); continue
                        write_cell(ws, r, col[e["lang"]], e.get("value") or None)
                        done.append(e)
                wb.Save()
            finally:
                wb.Close(False)
    finally:
        xl.quit()
    return done, skipped


def _group(items, field):
    g = collections.defaultdict(list)
    for i in items:
        g[i[field]].append(i)
    return g


def _verify(design, done, backup_dir):
    """Written cells hold the new value; every other cell of the touched sheets equals the backup."""
    bad, other = [], []
    target = {(e["file"], e["sheet"], e["row"], e["lang"]) for e in done}
    for f, es in _group(done, "file").items():
        new_wb = openpyxl.load_workbook(os.path.join(design, f), read_only=True, data_only=True)
        old_wb = openpyxl.load_workbook(os.path.join(backup_dir, f), read_only=True, data_only=True)
        try:
            for sheet in {e["sheet"] for e in es}:
                nw, ow = list(new_wb[sheet].iter_rows(values_only=True)), list(old_wb[sheet].iter_rows(values_only=True))
                hdr = headers(nw[0])
                lang_of = {i: LANG_H[h] for i, h in enumerate(hdr) if h in LANG_H}
                for r in range(max(len(nw), len(ow))):
                    a = nw[r] if r < len(nw) else ()
                    b = ow[r] if r < len(ow) else ()
                    for c in range(max(len(a), len(b))):
                        x, y = (a[c] if c < len(a) else None), (b[c] if c < len(b) else None)
                        if (f, sheet, r + 1, lang_of.get(c)) in target:
                            continue
                        if text(x) != text(y):
                            other.append({"file": f, "sheet": sheet, "row": r + 1, "col": c + 1})
                col_of = {l: i for i, l in lang_of.items()}
                for e in [e for e in es if e["sheet"] == sheet]:
                    line = nw[e["row"] - 1] if e["row"] - 1 < len(nw) else ()
                    c = col_of[e["lang"]]
                    got = text(line[c]) if c < len(line) else None
                    if (got or None) != (e.get("value") or None):
                        bad.append({**e, "got": got})
        finally:
            new_wb.close(); old_wb.close()
    return bad, other


def write(p):
    design, root = p["design_path"], p["journal_root"]
    edits = p.get("edits") or []
    if not edits:
        return {"error": "Nothing to write."}
    ok, skipped = _resolve(design, edits)
    files = sorted({e["file"] for e in ok})
    locked = [f for f in files if not os.access(os.path.join(design, f), os.W_OK)]
    if locked:
        return {"error": "Read-only (svn needs-lock, not locked by you): %s. Lock first." % ", ".join(locked),
                "read_only": locked}
    if not ok:
        return {"written": 0, "skipped": skipped}
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    jdir = os.path.join(root, stamp)
    os.makedirs(jdir)
    for f in files:
        shutil.copy2(os.path.join(design, f), os.path.join(jdir, f))
    done, skipped2 = _com_apply(design, ok)
    bad, other = _verify(design, done, jdir) if done else ([], [])
    journal = {"stamp": stamp, "design_path": design, "files": files, "written": done,
               "skipped": skipped + skipped2, "verify_failed": bad, "other_cells_changed": other[:50],
               "other_cells_changed_count": len(other), "undone": False}
    json.dump(journal, open(os.path.join(jdir, "journal.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return {"written": len(done), "skipped": journal["skipped"], "verify_failed": bad,
            "other_cells_changed_count": len(other), "journal": jdir}


def last_journal(root, design):
    if not os.path.isdir(root):
        return None
    for name in sorted(os.listdir(root), reverse=True):
        p = os.path.join(root, name, "journal.json")
        if os.path.exists(p):
            j = json.load(open(p, encoding="utf-8"))
            if not j.get("undone") and os.path.abspath(j["design_path"]).lower() == os.path.abspath(design).lower():
                return p, j
    return None


def undo(p):
    found = last_journal(p["journal_root"], p["design_path"])
    if not found:
        return {"error": "No write to undo for this workspace."}
    path, j = found
    back = [{**e, "expect": e.get("value"), "value": e.get("expect")} for e in j["written"]]
    ok, skipped = _resolve(p["design_path"], back)
    locked = [f for f in {e["file"] for e in ok} if not os.access(os.path.join(p["design_path"], f), os.W_OK)]
    if locked:
        return {"error": "Read-only: %s. Lock first." % ", ".join(locked), "read_only": locked}
    done, skipped2 = _com_apply(p["design_path"], ok) if ok else ([], [])
    j["undone"] = True
    j["undo"] = {"restored": len(done), "skipped": skipped + skipped2}
    json.dump(j, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return {"restored": len(done), "skipped": skipped + skipped2, "stamp": j["stamp"]}


def has_undo(p):
    found = last_journal(p["journal_root"], p["design_path"])
    return {"undo": bool(found), "stamp": found[1]["stamp"] if found else None,
            "count": len(found[1]["written"]) if found else 0}


# ---------------------------------------------------------------- entry points

def _run(handler):
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        payload = json.load(open(sys.argv[1], encoding="utf-8-sig"))
        out = handler(payload)
    except Exception as exc:  # noqa: BLE001 - one JSON line out, always
        out = {"error": "%s: %s" % (type(exc).__name__, exc)}
    print(json.dumps(out, ensure_ascii=False))


def scan_main(): _run(scan)
def export_main(): _run(export)
def write_main(): _run(write)
def undo_main(): _run(undo)
def has_undo_main(): _run(has_undo)


def selfcheck():
    def side(rows):
        return {("localization.xlsx", "localize_event"): {
            "rows": {k: (en, dict(zip(LANGS, ls)), i + 2) for i, (k, en, ls) in enumerate(rows)}, "dups": []}}
    de = ["Hallo", "Hola", "Hallo", "Hej", "Bonjour", "Hej"]
    base = side([("A", "Hello", de), ("B", "Shopping Coins", ["x1", "x2", "x3", "x4", "x5", "x6"]),
                 ("C", "Old text", ["o1", "o2", "o3", "o4", "o5", "o6"])])
    en6 = ["Snow fun"] * 6
    head = side([("A", "Hello", de), ("B", "Restore Materials", ["x1", "x2", "x3", "x4", "x5", "x6"]),
                 ("D", "Snow fun", en6), ("E", "Hello", ["", "", "", "", "", ""]),
                 ("F", "Nancy Reagan", ["Nancy Reagan"] * 6), ("G", "New words", ["o1", "o2", "o3", "o4", "o5", "o6"])])
    rows, rep = diff(base, head)
    st = {r["key"]: r for r in rows}
    assert "A" not in st, st.get("A")
    assert st["B"]["status"][:2] == ["en_changed", "stale"] and st["B"]["needs"]
    assert "placeholder" in st["D"]["status"] and st["D"]["needs"] and "new" in st["D"]["status"]
    assert "gap" in st["E"]["status"] and "tm" in st["E"]["status"] and st["E"]["proposed"]["DE"] == "Hallo"
    assert "keep_en" in st["F"]["status"]
    assert "clone_stale" in st["G"]["status"] and not st["G"]["needs"]
    assert nothing_to_translate("-%s%%") and nothing_to_translate("%d") and not nothing_to_translate("Chapter %s")
    assert loose("GOOD") == loose("Good!") and loose("<b>Tap</b> here") == loose("Tap here")
    assert [d["key"] for d in rep["deleted"]] == ["C"]
    rows, _ = diff(base, head, keep=frozenset({"F"}))
    assert not [r for r in rows if r["key"] == "F" and r["needs"]]
    assert auto_baseline([{"rev": 3, "ticket": 23773}, {"rev": 2, "ticket": None}, {"rev": 1, "ticket": 23772}])["rev"] == 1
    print("loc_diff selfcheck OK")


if __name__ == "__main__":
    selfcheck()
