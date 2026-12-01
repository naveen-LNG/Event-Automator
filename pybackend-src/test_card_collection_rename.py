"""Self-check for card_collection_rename on a tiny synthetic design folder."""
import os
import shutil
import tempfile

import openpyxl

import card_collection_rename as ccr


def _book(d, name, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(r)
    wb.save(os.path.join(d, name))


def test_rename():
    d = tempfile.mkdtemp()
    os.environ.pop(ccr.branch_ids.ENV, None)
    try:
        _book(d, "item.xlsx", {"item": [("物品ID", "Alias"), (1045, "卡包商店代币2611"),
                                        (12071, "2611二星卡包"), (12072, "2611三星卡包"),
                                        (12516, "2611三星新卡卡包"), (12519, "Blocks2612FrostKey")]})
        _book(d, "card_collection.xlsx", {
            "card_collection": [("周期ID", "结束时间", "卡包列表", "卡包商店代币ID"),
                                (15, "2027-01-13 23:59:59", "12071,12072,12516", 1045)],
            "卡包": [("ID",), (12071,), (12072,), (12516,)],
            "卡包商店": [("ID", "商品列表"), (1, "2611三星卡包,2611三星新卡卡包")]})
        _book(d, "pack.xlsx", {"pack": [("ID", "内容"),
                                        (20479, "免费金币:1000 2611三星卡包:1 "),
                                        (21743, "2611二星卡包:1"),          # per-event pack
                                        (20480, "2611三星新卡卡包:2")]})
        _book(d, "battle_pass.xlsx", {"chest_rewards": [("宝箱ID", "宝箱内容"), (227005, "12071,1")]})
        _book(d, "merge_mini.xlsx", {"merge_mini_const": [("key", "常量值"), ("X_REWARD_PACK_ID", "12072"),
                                                         ("LEVELS", "12072")]})
        _book(d, "login_reward.xlsx", {"c": [("key", "常量值"), ("LIST", "12050,12071,13000")]})
        _book(d, "pve_layout.xlsx", {"layout": [("ID", "选用关卡号"), (1, 12071), (2, "12071,1")]})

        r = ccr.build(d)
        assert r["old_prefix"] == "2611" and r["new_prefix"] == "2701", r
        assert r["next_start"] == "2027-01-14 00:00:05", r["next_start"]
        assert r["id_map"] == {"12071": 12073, "12072": 12074, "12516": 12520}, r["id_map"]   # 12519 taken
        got = {(c["file"], c["row_id"], c["scope"]): c["new"] for c in r["changes"]}
        assert got[("pack.xlsx", "20479", "shared")] == "免费金币:1000 2701三星卡包:1 "
        assert got[("pack.xlsx", "20480", "shared")] == "2701三星新卡卡包:2"
        assert got[("pack.xlsx", "21743", "per_event")] == "2701二星卡包:1"
        assert got[("battle_pass.xlsx", "227005", "per_event")] == "12073,1"
        assert got[("merge_mini.xlsx", "X_REWARD_PACK_ID", "shared")] == "12074"
        assert got[("card_collection.xlsx", "1", "shared")] == "2701三星卡包,2701三星新卡卡包"
        # pve_layout "12071,1" is a pair and does match; a lone level number or a level list does not
        files = {c["file"] for c in r["changes"]}
        assert "login_reward.xlsx" not in files
        assert not any(c["row_id"] == "LEVELS" for c in r["changes"])
        assert not any(c["file"] == "pve_layout.xlsx" and c["row_id"] == "1" for c in r["changes"])
        assert len(r["changes"]) == 7, [(c["file"], c["row_id"]) for c in r["changes"]]
    finally:
        shutil.rmtree(d)


if __name__ == "__main__":
    test_rename()
    print("ok")
