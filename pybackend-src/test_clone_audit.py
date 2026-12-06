"""Self-test for clone_audit: modified / .bak / created pairs, diff kinds, and every flag."""
import json
import os
import shutil
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import clone_audit as ca  # noqa: E402

tmp = tempfile.mkdtemp()
EV_H = ["活动ID", "Alias", "活动归属", "控制开关", "开始时间", "结束时间"]


def book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(path)


def main():
    d, log = os.path.join(tmp, "design"), os.path.join(tmp, "log")
    os.makedirs(d)
    os.makedirs(os.path.join(log, "undo_backups~", "15"))
    events = [EV_H, ["20261201", "Blocks2612活动", "1", "TRUE", "2026-12-03", "2026-12-16"],
              ["20260501", "Blocks2605活动", "1", "FALSE", "2026-05-01", "2026-05-14"],
              ["20270101", "Blocks2701活动", "1", "TRUE", "2027-01-14", "2027-01-27"]]
    book(os.path.join(d, "events.xlsx"), {"events": events})

    store, bk = os.path.join(d, "store.xlsx"), os.path.join(log, "undo_backups~", "15", "0_store.xlsx")
    book(bk, {"store_recharge": [["ID", "Alias"], [1, "Blocks2612追赶礼包"], [2, "gone"]],
              "store_package": [["ID", "内容"], [1, "x"], [3, "y"]]})
    book(store, {"store_recharge": [["ID", "Alias"], [1, "Blocks2612追赶礼包"], [4, "Blocks2701追赶礼包"], [5, "Blocks2612触发礼包"],
                                    [5, "dup"]],
                 "store_package": [["ID", "内容"], [1, "x changed"], [3, "y"], [4, "id 20261201 left"]]})
    pack, pack_bak = os.path.join(d, "pack.xlsx"), os.path.join(d, "pack.xlsx.bak")
    book(pack_bak, {"pack": [["ID", "Alias"], [10, "a"]]})
    book(pack, {"pack": [["ID", "Alias"], [10, "a"], [11, "Blocks2701活动-1"]]})
    wbk = os.path.join(d, "blocks2701.xlsx")
    book(wbk, {"blocks2701_const": [["程序枚举", "常量值"], ["BLOCKS2701_A", 1], ["BLOCKS2605_OLD", 2], ["//c", "20270101"]]})
    json.dump({"5": {"created": [wbk], "modified": []}, "15": {"created": [], "modified": [{"orig": store, "backup": bk}]},
               "17": {"created": [pack_bak], "modified": []}, "9": {"created": [], "modified": []},
               "trivia_challenge": {"created": [], "modified": []}},
              open(os.path.join(log, "undo_log.json"), "w"))

    r = ca.run(log, d, "Blocks2612", "Blocks2701")
    by = {s["step"]: s for s in r["steps"]}
    assert sorted(by) == [5, 15, 17], sorted(by)                           # step 9 wrote nothing
    s15 = {x["sheet"]: x for x in by[15]["files"][0]["sheets"]}
    assert (s15["store_recharge"]["added"], s15["store_recharge"]["changed"], s15["store_recharge"]["removed"]) == (2, 0, 1)
    assert (s15["store_package"]["added"], s15["store_package"]["changed"]) == (1, 1)
    chg = next(x for x in s15["store_package"]["rows"] if x["kind"] == "changed")
    assert chg["key"] == "1" and chg["cells"] == [("内容", "x", "x changed")], chg
    got = {(f["check"], f["key"]) for f in by[15]["findings"]}
    assert ("source-name", "5") in got and ("dup-key", "5") in got and ("no-package", "5") in got, got
    assert ("other-id", "4") in got and ("no-package", "4") not in got, got
    assert not any(k == "1" for _c, k in got)                              # an unchanged row is not audited
    assert by[17]["files"][0]["sheets"][0]["added"] == 1 and not by[17]["findings"]
    f5 = by[5]["files"][0]
    assert f5["created"] and f5["sheets"][0]["added"] == 3
    assert {(f["check"], f["key"]) for f in by[5]["findings"]} == {("other-event", "BLOCKS2605_OLD")}   # own id is fine
    assert r["findings"] == sum(len(s["findings"]) for s in r["steps"])
    assert ca.run(log, d, "Blocks2612", "Blocks2701", step=17)["steps"][0]["step"] == 17
    shutil.rmtree(tmp, ignore_errors=True)
    print("test_clone_audit: OK")


if __name__ == "__main__":
    main()
