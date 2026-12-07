"""Workspace status for the app's status strip and pre-flight: read-only, local svn only (no server calls).

  python ws_status.py <design dir>            -> JSON on stdout
  python ws_status.py <design dir> --workbooks a.xlsx,b.xlsx   -> same, plus readonly [of those]
  python ws_status.py --selfcheck

JSON: rev, modified [{file, status, locked}], locked [file], open [workbook], needs_lock [workbook], svn_error.
needs_lock = workbooks the event pipeline writes that are read-only on disk (svn:needs-lock, not locked by you).
"""
import json
import os
import stat
import subprocess
import sys
import xml.etree.ElementTree as ET

from design_lint import EVENT_WORKBOOKS


def _svn(args, timeout=60):
    p = subprocess.run(["svn"] + args, capture_output=True, text=True, encoding="utf-8", errors="replace",
                       timeout=timeout)
    if p.returncode != 0:
        raise RuntimeError((p.stderr or p.stdout).strip()[:300])
    return p.stdout


def open_workbooks(design):
    return sorted(f[2:] for f in os.listdir(design) if f.startswith("~$") and f.lower().endswith(".xlsx"))


def read_only_event_workbooks(design, names=None):
    out = []
    for name in names if names is not None else [n + ".xlsx" for n in EVENT_WORKBOOKS]:
        p = os.path.join(design, os.path.basename(name))
        if os.path.isfile(p) and not os.stat(p).st_mode & stat.S_IWRITE:
            out.append(os.path.basename(name))
    return out


def parse_status(xml_text, design):
    modified, locked = [], []
    for e in ET.fromstring(xml_text).iter("entry"):
        st = e.find("wc-status")
        if st is None:
            continue
        rel = os.path.relpath(e.get("path"), design).replace("\\", "/")
        is_locked = st.find("lock") is not None
        if is_locked:
            locked.append(rel)
        if st.get("item") in ("modified", "added", "deleted", "replaced", "conflicted", "unversioned"):
            if st.get("item") == "unversioned" and (rel.startswith("~$") or not rel.lower().endswith(".xlsx")):
                continue
            modified.append({"file": rel, "status": st.get("item"), "locked": is_locked})
    return modified, locked


def status(design, workbooks=None):
    res = {"design": design, "rev": None, "modified": [], "locked": [], "svn_error": None,
           "open": open_workbooks(design), "needs_lock": read_only_event_workbooks(design)}
    try:
        res["rev"] = _svn(["info", "--show-item", "last-changed-revision", design]).strip()
        res["modified"], res["locked"] = parse_status(_svn(["status", "--xml", design]), design)
    except Exception as e:      # no svn, not a working copy, timeout: the strip says so
        res["svn_error"] = str(e)
    if workbooks is not None:
        res["readonly"] = read_only_event_workbooks(design, workbooks)
    return res


def selfcheck():
    import tempfile
    d = tempfile.mkdtemp()
    for n in ("events.xlsx", "store.xlsx", "~$store.xlsx", "notes.txt"):
        open(os.path.join(d, n), "w").close()
    os.chmod(os.path.join(d, "events.xlsx"), stat.S_IREAD)
    assert open_workbooks(d) == ["store.xlsx"], open_workbooks(d)
    assert read_only_event_workbooks(d) == ["events.xlsx"], read_only_event_workbooks(d)
    assert read_only_event_workbooks(d, ["store.xlsx", "events.xlsx", "gone.xlsx"]) == ["events.xlsx"]
    assert "readonly" not in status(d) and status(d, ["events.xlsx"])["readonly"] == ["events.xlsx"]
    os.chmod(os.path.join(d, "events.xlsx"), stat.S_IWRITE | stat.S_IREAD)
    xml = f"""<status><target path="{d}">
      <entry path="{os.path.join(d, 'events.xlsx')}"><wc-status item="modified"><lock><token>t</token></lock></wc-status></entry>
      <entry path="{os.path.join(d, 'store.xlsx')}"><wc-status item="normal"><lock><token>u</token></lock></wc-status></entry>
      <entry path="{os.path.join(d, '~$store.xlsx')}"><wc-status item="unversioned"/></entry>
      <entry path="{os.path.join(d, 'new.xlsx')}"><wc-status item="unversioned"/></entry></target></status>"""
    mod, locked = parse_status(xml, d)
    assert mod == [{"file": "events.xlsx", "status": "modified", "locked": True},
                   {"file": "new.xlsx", "status": "unversioned", "locked": False}], mod
    assert locked == ["events.xlsx", "store.xlsx"], locked
    print("ws_status selfcheck OK")


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if sys.argv[1:] == ["--selfcheck"]:
        selfcheck()
    elif len(sys.argv) == 2:
        print(json.dumps(status(sys.argv[1]), ensure_ascii=False))
    elif len(sys.argv) == 4 and sys.argv[2] == "--workbooks":
        print(json.dumps(status(sys.argv[1], [w for w in sys.argv[3].split(",") if w]), ensure_ascii=False))
    else:
        print("usage: ws_status.py <design dir> [--workbooks a.xlsx,b.xlsx] | --selfcheck")
        sys.exit(1)


if __name__ == "__main__":
    main()
