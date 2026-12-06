"""Self-test for notif_survey (steps 26/27): rows, dates, ID tail, cutoff, switch-off, cross-branch ID, re-run, undo."""
import datetime as dt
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
import notif_survey as ns  # noqa: E402

NOTI_H = ["推送ID", "Alias", "推送类型", "开关", "开始时间", "结束时间", "标题", "内容"]
RES_H = ["问卷ID", "Alias", "开启标志", "生效时间", "失效时间", "玩家ID尾号", "国家", "语言", "匹配公式"]


def book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


def rows(path, sheet):
    return [list(r) for r in openpyxl.load_workbook(path)[sheet].iter_rows(values_only=True)]


def main():
    root = os.path.join(tmp, "branch")
    d = os.path.join(root, "design", "DesignData", "WS", "design")
    log_dir = os.path.join(tmp, "log")
    os.makedirs(log_dir)
    json.dump({"start_time": "2027-01-14 00:00:00", "end_time": "2027-01-27 23:59:59"}, open(os.path.join(log_dir, "extra_args.json"), "w"))
    book(os.path.join(d, "notification.xlsx"), {
        "noti_scene": [["id"], [1]],
        "server_notification": [NOTI_H,
                                [1164, "Tiles611上线", "新活动开放", False, "2026/11/19 00:00:00", "2026/11/21 00:00:00", "PUSH_NEW_ACTIVITY_TILES2611_TITLE", "PUSH_NEW_ACTIVITY_TILES2611"],
                                [1166, "90章节上线", "新关卡章节开放 ", True, "2026/12/04 00:00:00", "2026/12/06 00:00:00", "PUSH_NOTE_TITLE", "PUSH_NOTE_NEW_CHAPTER2"]]})
    book(os.path.join(d, "social.xlsx"), {"research": [RES_H,
        ["10129", "Dessert2611问卷", "TRUE", "2026/11/17 00:00:00", "2026/11/19 00:00:00", "4", "US", "EN", 'CreateTime < date(\\"2026-10-20\\") '],
        ["10130", "Tiles2611问卷", "TRUE", "2026/12/01 00:00:00", "2026/12/03 00:00:00", "5", "US", "EN", 'CreateTime < date(\\"2026-11-04\\") '],
        ["10132", "Future问卷", "TRUE", "2027/03/01 00:00:00", "2027/03/03 00:00:00", "7", "US", "EN", None]]})
    book(os.path.join(d, "localization.xlsx"), {"localize_server": [["key"], ["PUSH_NEW_ACTIVITY_TILES2701_TITLE"]]})
    book(os.path.join(other, "social.xlsx"), {"research": [RES_H, ["10200", "Merge2612问卷", "FALSE"]]})
    branch_ids.set_active(d)
    noti_before = rows(os.path.join(d, "notification.xlsx"), "noti_scene")

    for step in (25, 26):
        assert ns.run(root, "WS", "Tiles2611", "Tiles2701", log_dir, step)

    n = rows(os.path.join(d, "notification.xlsx"), "server_notification")
    assert n[-1] == [1167, "Tiles2701上线", "新活动开放", True, "2027/01/14 00:00:00", "2027/01/16 00:00:00",
                     "PUSH_NEW_ACTIVITY_TILES2701_TITLE", "PUSH_NEW_ACTIVITY_TILES2701"], n[-1]
    assert rows(os.path.join(d, "notification.xlsx"), "noti_scene") == noti_before   # never touched
    assert ns.missing_loc_keys(d, n[-1][6:]) == ["PUSH_NEW_ACTIVITY_TILES2701"]

    r = rows(os.path.join(d, "social.xlsx"), "research")
    # ID 10201: past the other branch's 10200; tail from the highest-ID row (7) + 1; cutoff = start - 14 days
    assert r[-1] == ["10201", "Tiles2701问卷", "TRUE", "2027/01/26 00:00:00", "2027/01/28 00:00:00", "8", "US", "EN",
                     'CreateTime < date(\\"2026-12-31\\") '], r[-1]
    flags = {row[1]: row[2] for row in r[1:]}
    assert flags == {"Dessert2611问卷": "FALSE", "Tiles2611问卷": "FALSE", "Future问卷": "TRUE", "Tiles2701问卷": "TRUE"}, flags

    for step in (25, 26):   # re-run adds nothing
        assert ns.run(root, "WS", "Tiles2611", "Tiles2701", log_dir, step)
    assert len(rows(os.path.join(d, "social.xlsx"), "research")) == len(r)

    for step in (26, 25):   # undo restores both files
        ep.revert_step(log_dir, step)
    assert len(rows(os.path.join(d, "notification.xlsx"), "server_notification")) == 3
    assert rows(os.path.join(d, "social.xlsx"), "research")[2][2] == "TRUE"

    os.remove(os.path.join(log_dir, "extra_args.json"))
    assert not ns.run(root, "WS", "Tiles2611", "Tiles2701", log_dir, 25)   # no dates: refuse
    assert ns.parse_day("2027/1/5 00:00:00") == dt.date(2027, 1, 5)
    print("test_notif_survey: OK")


if __name__ == "__main__":
    main()
