"""Self-test for event_sales: flash/catch-up const re-point (+ undo) and the popcorn next-scene clone."""
import json
import os
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
tmp = tempfile.mkdtemp()
other = os.path.join(tmp, "other")
os.environ["EA_ALL_DESIGN_DIRS"] = json.dumps({"Feature / WS": other})
import branch_ids          # noqa: E402
import event_pipeline as ep  # noqa: E402
import event_sales as es    # noqa: E402

RG_H = ["礼包ID", "Alias", "充值列表", "合并购买关系", "开关", "栏位归属", "依赖活动", "公式"]
RC_H = ["商店项目ID", "Alias", "内容", "购买价格"]
PK_H = ["礼包ID", "Alias", "内容", "内容序列", "内容补充公式"]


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
    return {str(r[0]): r for r in openpyxl.load_workbook(path)[sheet].iter_rows(min_row=2, values_only=True) if r[0]}


def main():
    d = os.path.join(tmp, "design")
    # popcorn scene 1: gifts 18000,18001 -> recharges 60000-60003
    rg = [RG_H, [11, "New2701触发礼包", "1", None, "TRUE", "4", "New2701活动", None],
          [12, "Old2612触发礼包", "1", None, "TRUE", "4", "Old2612活动", None],
          [18000, "26Xmas三选一1", "60000,60001", None, "FALSE", "99", None, "iif(1,2.99,highest_charge_before([GiftID],[P1]))"],
          [18001, "26Xmas卡背单档", "60002,60003", "18000", "FALSE", "99", None, "same_index_with([GiftID],18000,[Labels],[GiftInfo])"]]
    rc = [RC_H, [40, "Old2612追赶礼包", "Old2612追赶礼包", 4.99], [41, "New2701追赶礼包", "New2701追赶礼包", 4.99],
          [60000, "2.99Xmas三选一金币", "2.99Xmas三选一金币", 2.99], [60001, "3.99Xmas三选一金币", "3.99Xmas三选一金币", 3.99],
          [60002, "2.99Xmas卡背单档", "2.99Xmas卡背单档", 2.99], [60003, "3.99Xmas卡背单档", "3.99Xmas卡背单档", 3.99],
          [60210, "taken", "x", 1]]                                        # the +100 block is free; 60210 is not in it
    pk = [PK_H] + [[i, a, "万能牌道具:1 ", "充值金币,万能牌道具,", 5469] for i, a, *_ in rc[1:]]
    pk[-2][2], pk[-2][3] = "XmasCardBack:1 万能牌道具:3 ", "充值金币,XmasCardBack,万能牌道具,"
    book(os.path.join(d, "store.xlsx"), {"recommend_gift": rg, "store_recharge": rc, "store_package": pk})
    book(os.path.join(d, "const.xlsx"), {"玩法常量表": [["程序枚举", "常量值", "常量类型", "策划备注"],
        ["POPCORN_GIFT_3_S1", "18000", "[]int", "场景1 三选一"], ["POPCORN_GIFT_CARD_1_S1", 18001, "int", "场景1 卡背单档"],
        ["POPCORN_CARD_ID_S1", 7001, "int", "场景1 卡背"], ["POPCORN_FRAME_ID_S1", 8001, "int", "场景1 头像框"],
        ["POPCORN_GIFT_LIVE_TIME", "216000", "int", "持续"]]})
    book(os.path.join(d, "item.xlsx"), {"item": [["ID", "Alias"], [7001, "XmasCardBack"], [8001, "XmasFrame"],
                                                 [7002, "NewYearCardBack"], [8002, "NewYearFrame"]]})
    book(os.path.join(d, "new2701.xlsx"), {"new2701_const": [["程序枚举", "常量类型", "说明", "常量值", "常量值$DC01"],
        ["NEW2701_RANDOM_GIFT_PACK_ID", "int", "", "12", "12"], ["NEW2701_CATCHUP_RECHARGE", "int", "", "40", None],
        ["NEW2701_OTHER", "int", "", "40", None]]})
    book(os.path.join(other, "store.xlsx"), {"recommend_gift": [RG_H, [18010, "x"]]})   # other branch took 18010: gifts move +20
    branch_ids.set_active(d)

    # flash + catch-up re-point, undone through the pipeline's backup
    log_dir = os.path.join(tmp, "log")
    os.makedirs(log_dir)
    ev = os.path.join(d, "new2701.xlsx")
    before = rows(ev, "new2701_const")
    out = es.repoint(d, "New2701", log_dir, 15)
    got = rows(ev, "new2701_const")
    assert got["NEW2701_RANDOM_GIFT_PACK_ID"][3:5] == ("11", "11"), (got, out)    # variant with the same old value follows
    assert got["NEW2701_CATCHUP_RECHARGE"][3] == "41" and got["NEW2701_OTHER"][3] == "40", got
    assert es.repoint(d, "New2701", log_dir, 15) == ["NEW2701_RANDOM_GIFT_PACK_ID = 11 already (New2701 knock gift, 栏位归属 4)",
                                                     "NEW2701_CATCHUP_RECHARGE = 41 already (store_recharge 'new2701追赶礼包')"]
    ep.revert_step(log_dir, 15)
    assert rows(ev, "new2701_const") == before

    # popcorn: info, dry run saves nothing, apply
    assert es.popcorn_info(d) == {"scene": 1, "label": "26Xmas", "card": 7001, "frame": 8001}
    store_before = rows(os.path.join(d, "store.xlsx"), "store_recharge")
    dry = es.popcorn(d, "27NewYear", 7002, 8002, apply=False)
    assert rows(os.path.join(d, "store.xlsx"), "store_recharge") == store_before
    assert (dry["gift_offset"], dry["recharge_offset"]) == (20, 100), dry
    res = es.popcorn(d, "27NewYear", 7002, 8002, backup_dir=os.path.join(tmp, "bk"))
    assert res["scene"] == 2 and not res["warnings"] and os.path.exists(os.path.join(tmp, "bk", "store.xlsx")), res
    g = rows(os.path.join(d, "store.xlsx"), "recommend_gift")
    assert g["18020"][1:4] == ("27NewYear三选一1", "60100,60101", None) and "highest_charge_before" in g["18020"][7], g["18020"]
    assert g["18021"][2:4] == ("60102,60103", "18020") and g["18021"][7] == "same_index_with([GiftID],18020,[Labels],[GiftInfo])"
    r = rows(os.path.join(d, "store.xlsx"), "store_recharge")
    assert r["60103"][1:4] == ("3.99NewYear卡背单档", "3.99NewYear卡背单档", 3.99), r["60103"]
    p = rows(os.path.join(d, "store.xlsx"), "store_package")
    assert p["60103"][1:5] == ("3.99NewYear卡背单档", "NewYearCardBack:1 万能牌道具:3 ", "充值金币,NewYearCardBack,万能牌道具,", 5469), p["60103"]
    c = rows(os.path.join(d, "const.xlsx"), "玩法常量表")
    assert c["POPCORN_GIFT_3_S2"][1:] == ("18020", "[]int", "场景2 三选一") and c["POPCORN_GIFT_CARD_1_S2"][1] == 18021
    assert c["POPCORN_CARD_ID_S2"][1] == 7002 and c["POPCORN_FRAME_ID_S2"][1] == 8002
    keys = [k for k in c]
    assert keys.index("POPCORN_FRAME_ID_S2") == keys.index("POPCORN_FRAME_ID_S1") + 4 < keys.index("POPCORN_GIFT_LIVE_TIME")
    assert es.popcorn_info(d)["scene"] == 2

    try:                                                     # bad label refused before anything is read
        es.popcorn(d, "NewYear", 7002, 8002)
        raise AssertionError("bad label accepted")
    except ValueError:
        pass
    print("test_event_sales: OK")


if __name__ == "__main__":
    main()
