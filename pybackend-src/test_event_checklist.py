"""Self-test for event_checklist: previous-event matrix, id matching, statuses, code folders, handed-over stage rows."""
import json
import os
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
tmp = tempfile.mkdtemp()
os.environ["EA_ALL_DESIGN_DIRS"] = "{}"
import event_checklist as ec  # noqa: E402

EV_H = ["活动ID", "Alias", "活动归属", "控制开关", "开始时间", "结束时间"]


def book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


def main():
    root = os.path.join(tmp, "branch")
    ws = os.path.join(root, "design", "DesignData", "WS")
    d = os.path.join(ws, "design")
    os.makedirs(os.path.join(ws, "descriptor", "app_client"))
    json.dump({"Directors": []}, open(os.path.join(ws, "descriptor", "app_client", "x_convert.json"), "w"))
    book(os.path.join(d, "events.xlsx"), {
        "events": [EV_H, ["20261001", "Old2610活动", "1", "FALSE", "2026-10-01 00:00:00", "2026-10-14 23:59:59"],
                   ["20261201", "Old2612活动", "1", "TRUE", "2026/12/03 00:00:00", "2026/12/16 23:59:59"],
                   ["20261101", "Other2611活动", "1", "TRUE", "2026-11-01 00:00:00", "2026-11-14 23:59:59"]],
        "event_stage_reward": [["阶段ID", "礼包Id"]]})
    book(os.path.join(d, "item.xlsx"), {"item": [["ID", "Alias"], [1, "Old2610Token"], [2, "old2612token"]]})
    book(os.path.join(d, "condition.xlsx"), {"condition": [["ID", "参数"], [1, "20261001,300"]]})   # by event id only
    book(os.path.join(d, "social.xlsx"), {"research": [["ID", "Alias"], [1, "Old2610问卷"]], "event": [["ID"], ["Old2612x"]]})
    book(os.path.join(d, "pack.xlsx"), {"pack": [["ID", "Alias"], [1, "Old26120"]]})   # Old26120 is not Old2612
    book(os.path.join(d, "store.xlsx"), {"recommend_gift": [["礼包ID", "Alias", "栏位归属", "依赖活动"]],
                                         "store_recharge": [["商店项目ID", "Alias"]]})
    book(os.path.join(d, "old2612.xlsx"), {"x": [["a"]]})
    assets = os.path.join(root, "develop", "client", "Skipbo", "Assets")
    os.makedirs(os.path.join(assets, "Lua", "Game", "Panel", "UIEventHub", "CoreOld2610"))
    os.makedirs(os.path.join(assets, "Lua", "Game", "Panel", "UIEventHub", "CoreOld2612"))
    os.makedirs(os.path.join(assets, "ResourcesAb", "Events", "Old2612"))

    r = ec.run(d, "old2612")
    assert (r["event"], r["previous"], r["event_id"]) == ("Old2612", "Old2610", "20261201"), r     # Other2611: other type
    st = {i["label"]: i for i in r["items"]}
    assert st["Event workbook old2612.xlsx"]["status"] == "done"
    assert st["Items (item.xlsx)"]["status"] == "done"                      # case-insensitive name
    assert st["Gift slot condition (condition.xlsx)"]["status"] == "todo"   # Old2610 had it by id; Old2612 none
    assert st["Survey (social.xlsx)"]["status"] == "todo" and "Old2610 has research 1" in st["Survey (social.xlsx)"]["detail"]
    assert st["Packs (pack.xlsx)"]["status"] == "n/a"                       # Old26120 must not match
    assert st["Event code (Core)"]["status"] == "done" and st["Event code (UI panel)"]["status"] == "n/a"
    assert st["Event resources"]["status"] == "extra"
    assert sum(i["status"] == "manual" for i in r["items"]) == len(ec.MANUAL)
    assert r["todo"] == 2, [(i["label"], i["status"]) for i in r["items"]]
    assert "Gift style (ui_dec) (ui_dec.xlsx)" not in st                    # missing workbook: no row

    first = ec.run(d, "Old2610")            # first of its type: only the always-required workbook can be "todo"
    assert first["previous"] is None and [i["label"] for i in first["items"] if i["status"] == "todo"] ==         ["Event workbook old2610.xlsx"], first["items"]
    missing = ec.run(d, "New2701")
    assert missing["items"][0]["label"] == "events!events row" and missing["items"][0]["status"] == "todo"
    print("test_event_checklist: OK")


if __name__ == "__main__":
    main()
