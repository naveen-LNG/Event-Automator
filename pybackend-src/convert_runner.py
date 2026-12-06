"""
convert_runner.py - run the design-data convert for one workspace without coder_convert's `svn up` and `pause`,
and turn the converter's errors into `workbook!sheet key` lines.

    python convert_runner.py --ws <workspace dir> [--svn-up] [--no-copy] [--json]

Steps (what coder_convert_not_pause.bat + convert_to_lua.bat do):
  1. clear convert/RawJson + convert/GameData
  2. python Tools/suffix_handle/suffix_handle_core.py -t suffix_convert_core   (descriptor/app_client -> app_client_new)
  3. c_data.exe -convert -c descriptor/app_client_new   (GOMAXPROCS=1; retried once on its Go map race)
  4. lua53.exe PostConvert/Lua/lua_converter.lua descriptor/app_client_new
  5. lua.exe ./PostConvert/Lua/submeter_converter.lua
  6. copy_data.bat (deletes every *.lua in the target Config folder, then copies) - only when 1-5 all passed
     and GameData holds at least COPY_MIN_RATIO of the target's current files
  7. remove descriptor/app_client_new
On a c_data failure it also runs design_lint on the changed workbooks, which lists every bad cell at once
(c_data stops at the first).
"""
import argparse, datetime, json, os, re, shutil, subprocess, sys, time

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

COPY_MIN_RATIO = 0.9      # refuse copy_data when GameData is this much smaller than the target folder
GO_RACE = "concurrent map"
STEP_TIMEOUT = 1800


def decode(b):
    for enc in ("utf-8", "gbk"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode("utf-8", errors="replace")


def child_env():
    env = dict(os.environ, GOMAXPROCS="1", PYTHONUTF8="1")
    for k in list(env):
        if k.lower() == "nodefaultcurrentdirectoryinexepath":   # the bats call exes by bare name
            env.pop(k)
    return env


def python_exe():
    """The bat calls `python` from PATH; the app's bundled interpreter has the same packages."""
    return sys.executable or "python"


def copy_target(ws):
    bat = open(os.path.join(ws, "copy_data.bat"), encoding="utf-8", errors="replace").read()
    m = re.search(r'xcopy\s+"convert/GameData"\s+"([^"]+)"', bat, re.I)
    return os.path.normpath(os.path.join(ws, m.group(1))) if m else None


def count_lua(d):
    n = 0
    for _, _, files in os.walk(d):
        n += sum(f.endswith(".lua") for f in files)
    return n


# ----------------------------------------------------------------------------- error parsing
# Each rule: (kind, regex). Named groups: table (json), key, col, value, target (json), char.
RULES = [   # specific first: each output line is reported once, by the first rule that matches it
    ("go-race", re.compile(r"concurrent map (?:read and map write|writes)")),
    ("missing-asset", re.compile(r"not found asset:(?P<value>\S+) in json file:(?P<table>\w+)")),
    ("missing-file", re.compile(r"(?:no found json raw data|no found convert data|no found post data|Not found json set! convert)\s*:\s*(?P<table>\S+)")),
    ("dup-merge", re.compile(r"merge_to table have same key config: (?P<target>\S+) @(?P<key>\S+)")),
    ("layout", re.compile(r"(?P<detail>merge_(?:as|to|suffix) must set like .*?: (?P<table>\S+))")),
    ("tag", re.compile(r"Illegal Tag=(?P<value>\S+)")),
    ("dup-alias", re.compile(r"key alias duplicate\s*\[?(?P<key>[^\]\r\n]*)\]?.*?(?P<table>[\w.]+\.json)?", re.I)),
    ("dup-key", re.compile(r"key duplicate\s*\[?(?P<key>[^\]\r\n]*)\]?(?:.*?(?P<table>[\w.]+\.json))?", re.I)),
    ("bad-ref", re.compile(r"check ref error ->\s+Excel:\s+(?P<xlsx>\S+?)\.xlsx\s+Sheet:\s+(?P<sheet>\S+)\s+column:\s+(?P<col>\S+)"
                           r"\s+value:(?P<value>\S*)\s+not exist in\s+(?P<target>[\w.]+\.json)")),
    ("bad-ref", re.compile(r"check ref error.*?(?P<value>\S+)\s+not exist in\s+(?P<target>[\w.]+\.json)", re.I)),
    ("bad-json", re.compile(r"(?P<detail>Expected .*? at character (?P<char>\d+))", re.I)),
    ("missing-file", re.compile(r"cannot open (?:file\s*)?['\"]?(?P<value>[^'\"\r\n]+\.json)", re.I)),
    ("header", re.compile(r"(?:can not find|cannot find|not find)\s+(?:field|column|header)\s*\[?(?P<col>[^\]\r\n]+)\]?", re.I)),
    ("data", re.compile(r"Excel:\s+\S+\s+Sheet:\s+\S+\s+line\s+\d+\s+(?P<detail>.+)")),   # any other c_data row error
    ("panic", re.compile(r"^panic: (?P<detail>.+)$", re.M)),
    ("lua", re.compile(r"lua53?(?:\.exe)?: (?P<detail>.+)$", re.M)),
    ("python", re.compile(r"^(?P<detail>\w*Error: .+)$", re.M)),
]
# c_data prefixes row errors with `Excel:  drop_draw.xlsx Sheet:  奖池  line  3  ...`
EXCEL_AT = re.compile(r"Excel:\s+(?P<xlsx>\S+?)(?:\.xlsx)?\s+Sheet:\s+(?P<sheet>\S+)\s+line\s+(?P<row>\d+)")


class Locator:
    """json table -> workbook!sheet, via the app_client descriptors (design_lint.Tables)."""
    def __init__(self, ws):
        try:
            import design_lint
            self.t = design_lint.Tables(ws).sheets
        except Exception:
            self.t = {}

    def where(self, table):
        if not table:
            return ""
        j = table if table.endswith(".json") else table + ".json"
        return ", ".join(f"{x}.xlsx!{s}" for x, s in self.t.get(j, [])[:3])


def parse_errors(text, ws, raw_json_dir=None):
    loc, out, seen = Locator(ws), [], set()
    for kind, rx in RULES:
        for m in rx.finditer(text):
            g = {k: (v or "").strip() for k, v in m.groupdict().items()}
            line = text[text.rfind("\n", 0, m.start()) + 1: (text.find("\n", m.end()) + 1 or len(text) + 1) - 1].strip()
            if line in seen:
                continue
            seen.add(line)
            e = {"kind": kind, "where": loc.where(g.get("table")), "key": g.get("key", ""), "column": g.get("col", ""),
                 "value": g.get("value", ""), "target": g.get("target", ""), "raw": line[:300]}
            at = EXCEL_AT.search(line)
            if g.get("xlsx"):
                e.update(where=f"{g['xlsx']}.xlsx!{g['sheet']} column {g.get('col', '')}", xlsx=g["xlsx"], sheet=g["sheet"])
            elif at:
                e.update(where=f"{at['xlsx']}.xlsx!{at['sheet']} row {at['row']}", xlsx=at["xlsx"], sheet=at["sheet"],
                         row=int(at["row"]))
            if kind == "data":
                e["hint"] = g["detail"][:200]
            elif kind == "bad-ref":
                e["target_where"] = loc.where(e["target"])
                e["hint"] = f"{e['value']!r} is not a key or Alias of {e['target']} ({e['target_where'] or '?'})"
            elif kind in ("dup-key", "dup-alias"):
                e["hint"] = f"Key {e['key']!r} is on two exported rows; comment one out (//) or give it a free ID"
            elif kind == "bad-json":
                e.update(bad_json_context(raw_json_dir, g.get("char")))
            elif kind == "go-race":
                e["hint"] = "c_data's own race, not a data error: re-run (already retried once with GOMAXPROCS=1)"
            elif kind == "missing-file":
                e["hint"] = "A table is in convert_layout.lua but its descriptor/sheet is missing (or the reverse)"
            elif kind == "missing-asset":
                e["value"] = e["value"].split("/Skipbo/", 1)[-1]
                e["hint"] = f"{e['value']} does not exist in the client project (svn up, add the art, or fix the path)"
            elif kind == "dup-merge":
                e["hint"] = f"Two tables merged into {e['target']} both define key {e['key']}"
            out.append(e)
    return out


def missing_assets(ws):
    """post_check stops at the first missing path; list them all from RawJson (key_asset.assetPath, audio.resPath)."""
    client = os.path.normpath(os.path.join(ws, "..", "..", "..", "develop", "client", "Skipbo"))
    loc, out = Locator(ws), []
    for table, field in (("key_asset", "assetPath"), ("audio", "resPath")):
        try:
            rows = json.load(open(os.path.join(ws, "convert", "RawJson", table + ".json"), encoding="utf-8"))
        except (OSError, ValueError):
            continue
        for r in rows:
            p = r.get(field)
            if p and not os.path.exists(os.path.join(client, p)):
                out.append({"kind": "missing-asset", "where": loc.where(table), "key": str(r.get("id", "")), "value": p,
                            "hint": f"{p} does not exist in the client project (svn up, add the art, or fix the path)",
                            "raw": f"{table} {r.get('id')}: {p}"})
    return out


def bad_json_context(raw_dir, char):
    """cjson reports a character offset; find which RawJson file and show the text around it."""
    if not raw_dir or not char or not os.path.isdir(raw_dir):
        return {"hint": "A cell holds a bare \" or a bad backslash; use \\\" or typographic quotes"}
    n = int(char)
    newest = sorted((os.path.getmtime(os.path.join(raw_dir, f)), f) for f in os.listdir(raw_dir) if f.endswith(".json"))
    for _, f in reversed(newest[-3:]):
        try:
            txt = open(os.path.join(raw_dir, f), encoding="utf-8", errors="replace").read()
            json.loads(txt)
        except json.JSONDecodeError:
            return {"where": f, "hint": f"near: {txt[max(0, n - 60):n + 20]!r} - a cell holds a bare \" or a bad backslash"}
        except OSError:
            continue
    return {"hint": "A cell holds a bare \" or a bad backslash; use \\\" or typographic quotes"}


# ----------------------------------------------------------------------------- run
def run_step(name, cmd, cwd, log, stream):
    log.append(f"$ {' '.join(cmd)}")
    if stream:
        print(f"== {name}", flush=True)
    t0 = time.time()
    try:
        p = subprocess.run(cmd, cwd=cwd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                           timeout=STEP_TIMEOUT, env=child_env())
        code, text = p.returncode, decode(p.stdout)
    except subprocess.TimeoutExpired:
        code, text = 124, f"timed out after {STEP_TIMEOUT}s"
    except OSError as e:
        code, text = 127, f"could not start {cmd[0]}: {e}"
    log.append(text)
    log.append(f"[exit {code} after {time.time() - t0:.1f}s]")
    if stream:
        tail = "\n".join(l[:200] for l in text.strip().splitlines()[-6:])   # suffix_handle prints huge dicts
        print((tail + "\n" if tail else "") + f"   exit {code} ({time.time() - t0:.0f}s)", flush=True)
    return code, text


def convert(ws, svn_up=False, copy=True, stream=True):
    res = {"workspace": ws, "ok": False, "failed_step": None, "errors": [], "retried": False,
           "copied": False, "target": copy_target(ws), "lint": None}
    missing = [f for f in ("c_data.exe", "lua53.exe", "lua.exe", "copy_data.bat") if not os.path.exists(os.path.join(ws, f))]
    if missing:
        res["failed_step"] = "check"
        res["errors"] = [{"kind": "setup", "raw": f"missing {', '.join(missing)} in {ws}"}]
        return res, []
    res["open_workbooks"] = sorted(f[2:] for f in os.listdir(os.path.join(ws, "design")) if f.startswith("~$"))
    log = []
    if svn_up:
        run_step("svn update (workspace only)", ["svn", "update", ws], ws, log, stream)
    for d in ("RawJson", "GameData"):
        shutil.rmtree(os.path.join(ws, "convert", d), ignore_errors=True)
    os.makedirs(os.path.join(ws, "convert", "GameData"), exist_ok=True)

    lua53, luaexe = os.path.join(ws, "lua53.exe"), os.path.join(ws, "lua.exe")
    steps = [
        ("suffix_handle", [python_exe(), "./Tools/suffix_handle/suffix_handle_core.py", "-t", "suffix_convert_core"]),
        ("c_data", [os.path.join(ws, "c_data.exe"), "-convert", "-c", "descriptor/app_client_new"]),
        ("lua_converter", [lua53, "PostConvert/Lua/lua_converter.lua", "descriptor/app_client_new"]),
        ("submeter", [luaexe, "./PostConvert/Lua/submeter_converter.lua"]),
    ]
    raw_dir = os.path.join(ws, "convert", "RawJson")
    for name, cmd in steps:
        code, text = run_step(name, cmd, ws, log, stream)
        if name == "c_data" and GO_RACE in text:
            res["retried"] = True
            code, text = run_step("c_data (retry after Go map race)", cmd, ws, log, stream)
        hard = code != 0 or re.search(r"stack traceback|^panic:|Traceback \(most recent", text, re.M)
        if hard:
            res["failed_step"] = name
            res["exit_code"] = code
            res["errors"] = parse_errors(text, ws, raw_dir) or [{"kind": "unknown", "raw": l.strip()}
                                                                  for l in text.strip().splitlines()[-8:]]
            if name == "c_data":
                named = sorted({e["xlsx"] for e in res["errors"] if e.get("xlsx")})
                res["lint"] = run_lint(ws, stream, named)
            scan = any(e["kind"] == "missing-asset" for e in res["errors"]) and missing_assets(ws)
            if scan:
                res["errors"] = [e for e in res["errors"] if e["kind"] != "missing-asset"] + scan
            break
    else:
        target = res["target"]
        produced = count_lua(os.path.join(ws, "convert", "GameData"))
        current = count_lua(target) if target and os.path.isdir(target) else 0
        res["gamedata_files"], res["target_files_before"] = produced, current
        if not copy:
            res["ok"] = True
        elif current and produced < current * COPY_MIN_RATIO:
            res["failed_step"] = "copy_data (refused)"
            res["errors"] = [{"kind": "copy-guard", "raw": f"GameData has {produced} lua files but {target} has {current}; "
                              f"copy_data would delete the difference. Nothing was copied."}]
        else:
            code, text = run_step("copy_data", ["cmd", "/c", os.path.join(ws, "copy_data.bat")], ws, log, stream)
            res["copied"] = code == 0
            res["ok"] = code == 0
            if code:
                res["failed_step"] = "copy_data"
                res["errors"] = [{"kind": "copy", "raw": l} for l in text.strip().splitlines()[-5:]]
            else:
                res["target_files_after"] = count_lua(target)
    shutil.rmtree(os.path.join(ws, "descriptor", "app_client_new"), ignore_errors=True)
    return res, log


def run_lint(ws, stream, named=()):
    """c_data stops at its first bad row; lint the changed workbooks (or the one it named) for the rest."""
    try:
        import design_lint
        scope = sorted(set(design_lint.svn_changed(ws) or []) | set(named))
        if not scope:
            return None
        if stream:
            print(f"== design_lint on {len(scope)} changed workbook(s)", flush=True)
        found = design_lint.lint(ws, scope)
        return [f for f in found if f["level"] == "error"][:200]
    except Exception as e:
        return [{"level": "error", "check": "lint-failed", "detail": str(e)}]


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--ws", required=True)
    ap.add_argument("--svn-up", action="store_true", help="svn update this workspace folder first (never all of trunk)")
    ap.add_argument("--no-copy", action="store_true", help="stop before copy_data (Config untouched)")
    ap.add_argument("--json", action="store_true", help="print the result as JSON on the last line")
    ap.add_argument("--log-dir", default=os.path.join(os.environ.get("LOCALAPPDATA") or ".", "EventAutomator", "convert_logs"))
    a = ap.parse_args()
    t0 = time.time()
    res, log = convert(os.path.abspath(a.ws), a.svn_up, not a.no_copy, stream=True)
    res["seconds"] = round(time.time() - t0, 1)
    os.makedirs(a.log_dir, exist_ok=True)
    lp = os.path.join(a.log_dir, f"{datetime.datetime.now():%Y%m%d_%H%M%S}_{os.path.basename(a.ws)}.log")
    open(lp, "w", encoding="utf-8").write("\n".join(log))
    res["log"] = lp
    print()
    if res["ok"]:
        print(f"CONVERT OK in {res['seconds']} s" + (f" - copied to {res['target']}" if res["copied"] else " (copy skipped)"))
    else:
        print(f"CONVERT FAILED at {res['failed_step']} - Config was {'NOT ' if not res['copied'] else ''}touched")
        for e in res["errors"]:
            print(f"  [{e['kind']}] {e.get('where') or ''} {e.get('hint') or e.get('raw')}")
        for f in res.get("lint") or []:
            print(f"  [lint {f['check']}] {f.get('xlsx', '')}!{f.get('sheet', '')} row {f.get('row', '')}: {f['detail']}")
    if res.get("open_workbooks"):
        print(f"Note: open in Excel (unsaved edits were not converted): {', '.join(res['open_workbooks'])}")
    print(f"log: {lp}")
    if a.json:
        print("RESULT_JSON " + json.dumps(res, ensure_ascii=False))
    sys.exit(0 if res["ok"] else 1)


if __name__ == "__main__":
    main()
