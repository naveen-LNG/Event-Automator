"""Self-check for design_lint.py: a tiny fake workspace, one planted defect per check, plus a clean twin.
Runs without any real checkout:  python test_design_lint.py"""
import datetime, json, os, shutil, sys, tempfile
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import design_lint

DESC = {"Directors": [
    {"FileName": "item.json", "Key": "物品ID", "ExcelSheets": [{"ExcelName": "item", "SheetName": "item"}],
     "Fields": [{"Name": "物品ID", "Type": "int"}, {"Name": "Alias", "Type": "string"}]},
    {"FileName": "shop.json", "Key": "ID", "ExcelSheets": [{"ExcelName": "tst2701", "SheetName": "shop"}],
     "Fields": [{"Name": "ID", "Type": "int"}, {"Name": "物品", "Type": "int", "Ref": "item.json"},
                {"Name": "奖励", "Type": "map", "Key": {"Type": "int", "Ref": "item.json"}, "Value": {"Type": "int"}},
                {"Name": "开始时间", "Type": "Time"}, {"Name": "结束时间", "Type": "Time"}, {"Name": "备注", "Type": "string"}]},
    {"FileName": "events.json", "Key": "活动ID", "ExcelSheets": [{"ExcelName": "events", "SheetName": "events"}],
     "Fields": [{"Name": "活动ID", "Type": "int"}]},
]}
FILTER = 'local filterConf = {\n    ["item.json"] = {\n        { 100, 199 },\n    },\n}\n'
EV_HDR = ["活动ID", "Alias", "活动归属", "控制开关", "开始时间", "结束时间", "临近结束提示时间", "入口关闭时间", "标签刷新前置活动"]


def build(root, broken):
    ws = os.path.join(root, "WS")
    os.makedirs(os.path.join(ws, "design"))
    os.makedirs(os.path.join(ws, "descriptor", "app_client"))
    os.makedirs(os.path.join(ws, "PostConvert", "Lua", "convert"))
    json.dump(DESC, open(os.path.join(ws, "descriptor", "app_client", "t_convert.json"), "w", encoding="utf-8"), ensure_ascii=False)
    open(os.path.join(ws, "PostConvert", "Lua", "convert", "default_filter_map.lua"), "w", encoding="utf-8").write(FILTER)

    def save(name, sheets):
        wb = openpyxl.Workbook(); wb.remove(wb.active)
        for title, rows in sheets.items():
            sh = wb.create_sheet(title)
            for r in rows:
                sh.append(r)
        wb.save(os.path.join(ws, "design", name + ".xlsx"))

    items = [["物品ID", "Alias"], [100, "OldCoin"], [1001, "Tst2701Token"], [1002, "Coin"], ["//1003", "commented"]]
    if broken:
        items += [[1002, "CoinAgain"], [1004, "Coin"]]                       # dup-key, dup-alias
    save("item", {"item": items})
    shop = [["ID", "物品", "奖励", "开始时间", "结束时间", "备注"],
            [1, 1001, "1001:5 1002:1", "2027-01-14 00:00:00", "2027-01-27 23:59:59", "Tst2701 shop"]]
    if broken:
        shop += [[2, 1003, "1001:5 9999:2", "2027-01-27 00:00:00", "2027-01-14 00:00:00", "copied from Old2611 shop"],  # dangling x2, date
                 [3, 100, None, "soon", None, "Tst2701 legacy"]]                                                  # retired-ref, bad date
    save("tst2701", {"shop": shop})
    ev = [EV_HDR,
          [20261101, "Old2611活动", "1", "FALSE", "2026-11-01 00:00:00", "2026-11-14 23:59:59", "2026-11-14 00:00:00", "2026-11-14 23:59:59", None],
          [20270101, "Tst2701活动", "1", "TRUE", "2027-01-14 00:00:00", "2027-01-27 23:59:59", "2027-01-27 00:00:00", "2027-01-27 23:59:59", "Old2611活动"]]
    if broken:
        ev[1][3] = "TRUE"                                                     # stale switch
        ev.append([20270102, "Other2701活动", "1", "TRUE", "2027-01-20 00:00:00", "2027-02-02 23:59:59", "2027-02-05 00:00:00", "2027-02-02 23:59:59", None])  # overlap, near-end outside
    save("events", {"events": ev})
    if broken:   # formula without a cached value (what an openpyxl save leaves behind)
        wb = openpyxl.load_workbook(os.path.join(ws, "design", "tst2701.xlsx"))
        wb["shop"].cell(row=2, column=6).value = '=CONCAT("Tst2701"," shop")'
        wb.save(os.path.join(ws, "design", "tst2701.xlsx"))
    return ws


def main():
    root = tempfile.mkdtemp(prefix="lint_test_")
    try:
        today = datetime.datetime(2027, 1, 15)
        scope = ["events", "item", "tst2701"]
        clean = design_lint.lint(build(os.path.join(root, "a"), False), scope, "Tst2701", "Old2611", today)
        assert not clean, f"clean workspace should have no findings: {clean}"
        got = design_lint.lint(build(os.path.join(root, "b"), True), scope, "Tst2701", "Old2611", today)
        checks = {}
        for f in got:
            checks.setdefault(f["check"], []).append(f)
        def has(check, text, level=None):
            hit = [f for f in checks.get(check, []) if text in f["detail"] or text == f["key"]]
            assert hit, f"{check} with {text!r} not reported; got {json.dumps(got, ensure_ascii=False, indent=1)}"
            if level:
                assert hit[0]["level"] == level, hit[0]
        has("dup-key", "1002", "error")
        has("dup-alias", "Coin", "error")
        has("dangling-ref", "'1003'", "error")           # commented row is not exported
        has("dangling-ref", "'9999'", "error")           # map key part
        has("date", "is not after", "error")
        has("date", "'soon'", "error")
        has("date", "临近结束提示时间", "warn")
        has("switch", "overlapping", "error")
        has("switch", "ended 2026-11-14", "warn")
        has("retired-ref", "= 100 ", "warn")
        has("leftover", "Old2611", "warn")
        has("formula-cache", "no cached value", "warn")
        assert not any(f["check"] == "leftover" and "标签刷新前置活动" in f["detail"] for f in got), "前置活动 column must be ignored"
        print(f"test_design_lint: OK ({len(got)} findings, {len(checks)} checks)")
    finally:
        shutil.rmtree(root, ignore_errors=True)


if __name__ == "__main__":
    main()
