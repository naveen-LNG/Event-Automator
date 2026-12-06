"""Self-test for stage_rewards (step 28): re-point, card columns, overlap guard, missing packs, other branch, undo."""
import json
import os
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
tmp = tempfile.mkdtemp()
other = os.path.join(tmp, "other", "design")
os.environ["EA_ALL_DESIGN_DIRS"] = json.dumps({"Feature / WS": other})
import branch_ids          # noqa: E402
import event_pipeline as ep  # noqa: E402
import stage_rewards as sr  # noqa: E402

DESC = {"Directors": [
    {"FileName": "event_stage_reward.json", "Key": "阶段ID", "ExcelSheets": [{"ExcelName": "events", "SheetName": "event_stage_reward"}],
     "Fields": [{"Name": "阶段ID", "Type": "int"}, {"Name": "礼包Id", "Type": "int", "Ref": "pack.json"}]},
    {"FileName": "pack.json", "Key": "礼包ID", "ExcelSheets": [{"ExcelName": "pack", "SheetName": "pack"}],
     "Fields": [{"Name": "礼包ID", "Type": "int"}]},
    {"FileName": "new2701_stage.json", "Key": "ID", "ExcelSheets": [{"ExcelName": "new2701", "SheetName": "stage"}],
     "Fields": [{"Name": "ID", "Type": "int"}, {"Name": "奖励ID", "Type": "int", "Ref": "event_stage_reward.json"}]},
]}
SR_H = ["阶段ID", "礼包Id", "BP礼包Id", "是否有BP奖励", "宝箱样式", "皮肤代币数量", "集卡卡包", "入口展示卡包"]
PK_H = ["礼包ID", "Alias", "内容"]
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


def stage_rows(path):
    return {str(r[0]): r for r in openpyxl.load_workbook(path)["event_stage_reward"].iter_rows(min_row=2, values_only=True)}


def main():
    root = os.path.join(tmp, "branch")
    ws = os.path.join(root, "design", "DesignData", "WS")
    d = os.path.join(ws, "design")
    os.makedirs(os.path.join(ws, "descriptor", "app_client"))
    json.dump(DESC, open(os.path.join(ws, "descriptor", "app_client", "x_convert.json"), "w", encoding="utf-8"), ensure_ascii=False)
    log_dir = os.path.join(tmp, "log")
    os.makedirs(log_dir)
    args = lambda start: json.dump({"start_time": start, "end_time": "2027-02-01 23:59:59"}, open(os.path.join(log_dir, "extra_args.json"), "w"))

    sr_rows = [SR_H, ["//正常双周活动"], ["1001", 500, None, None, 3, None, "2611二星卡包", "2611二星卡包"],
               ["1002", 501, None, None, "4", 5, "2611二星卡包", "2611二星卡包"], ["1003", 502, None, None, 3, None, None, None]]
    book(os.path.join(d, "events.xlsx"), {"events": [EV_H, ["20261201", "Old2612活动", "1", "TRUE", "2026-12-03 00:00:00", "2026-12-16 23:59:59"]],
                                         "event_stage_reward": sr_rows})
    book(os.path.join(d, "pack.xlsx"), {"pack": [PK_H,
        [500, "Old2612活动-1", "免费金币:1 2611二星卡包:1"], [501, "Old2612活动-2", "免费金币:1"], [502, "Old2612活动-3", "免费金币:1"],
        [600, "New2701活动-1", "免费金币:2 2611三星卡包:1 "], [601, "New2701活动-2", "免费金币:2"], [602, "New2701活动最终奖励", "x:1"]]})
    book(os.path.join(d, "new2701.xlsx"), {"stage": [["ID", "经验值", "奖励ID"], [1, 100, 1001], [2, 200, 1002], ["//3", 300, 1003]]})
    book(os.path.join(other, "events.xlsx"), {"event_stage_reward": [SR_H, ["1001", 900], ["1002", 901]]})
    book(os.path.join(other, "pack.xlsx"), {"pack": [PK_H, [900, "Merge2612活动-1"], [901, "Merge2612活动-2"]]})
    branch_ids.set_active(d)
    logged = []
    real_log = ep.log
    ep.log = lambda m: (logged.append(m), real_log(m))

    assert sr.reward_ids(ws, "New2701") == ([1001, 1002], ["stage!奖励ID"])      # the // row is not used

    args("2026-12-10 00:00:00")                       # Old2612 still running: refuse, change nothing
    before = stage_rows(os.path.join(d, "events.xlsx"))
    assert not sr.run(root, "WS", "Old2612", "New2701", log_dir, 27)
    assert stage_rows(os.path.join(d, "events.xlsx")) == before and any("STOPPED" in m for m in logged)

    args("2027-01-14 00:00:00")
    assert sr.run(root, "WS", "Old2612", "New2701", log_dir, 27)
    got = stage_rows(os.path.join(d, "events.xlsx"))
    assert got["1001"][1] == 600 and got["1001"][6] == got["1001"][7] == "2611三星卡包", got["1001"]   # card from the pack
    assert got["1002"][1] == 601 and got["1002"][6] is None and got["1002"][4] == "4" and got["1002"][5] == 5, got["1002"]
    assert got["1003"][1] == 502                                     # row the event does not use: untouched
    assert any("Feature / WS: Merge2612 (2 rows)" in m for m in logged), logged

    ep.revert_step(log_dir, 27)
    assert stage_rows(os.path.join(d, "events.xlsx")) == before

    wb = openpyxl.load_workbook(os.path.join(d, "pack.xlsx"))   # a stage with no matching pack: refuse
    wb["pack"].delete_rows(6)
    wb.save(os.path.join(d, "pack.xlsx"))
    assert not sr.run(root, "WS", "Old2612", "New2701", log_dir, 27)
    assert any("no 'New2701活动-N' pack for rows [1002]" in m for m in logged)
    ep.log = real_log
    print("test_stage_rewards: OK")


if __name__ == "__main__":
    main()
