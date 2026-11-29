"""End-to-end check that every tab continues IDs after the other branches' IDs (branch_ids.py).

Builds a sandbox from copies of REAL workbooks: Misc/WorkSpcae_Design is the workspace being edited,
Feature/WorkSpcae_NE plays the parallel branch. Higher IDs are planted in the Feature copy for every
range each tab allocates from, then each tab's real backend script runs against the Misc copy with
EA_ALL_DESIGN_DIRS set the way main.js sets it. Nothing in SVN is touched.

    python test_branch_ids_tabs.py [--keep] [tab ...]      tabs: minigames bp hbp deco streak weekly fsg endless chapter events
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timedelta

import openpyxl

import branch_ids

HERE = os.path.dirname(os.path.abspath(__file__))
REAL = r"C:\SkipBo\branches"
MINE_SRC = os.path.join(REAL, "Misc", "design", "DesignData", "WorkSpcae_Design", "design")
OTHER_SRC = os.path.join(REAL, "Feature", "design", "DesignData", "WorkSpcae_NE", "design")
FILES = ["mini_mgr.xlsx", "battle_pass.xlsx", "festivals_bp.xlsx", "item.xlsx", "store.xlsx", "icon.xlsx",
         "asset_ref.xlsx", "card.xlsx", "skin_shop.xlsx", "resident_task.xlsx", "endless_treasure.xlsx",
         "pve_chapter.xlsx", "notification.xlsx", "events.xlsx", "event_shop.xlsx", "pack.xlsx", "guide.xlsx",
         "sys.xlsx"]

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + (f"  [{detail}]" if detail else ""))


# ---------------------------------------------------------------- sandbox
class Sandbox:
    def __init__(self):
        self.root = tempfile.mkdtemp(prefix="ea_branch_ids_")
        self.misc_root = os.path.join(self.root, "Misc")
        self.mine = os.path.join(self.misc_root, "design", "DesignData", "WorkSpcae_Design", "design")
        self.other = os.path.join(self.root, "Feature", "design", "DesignData", "WorkSpcae_NE", "design")
        for src, dst in ((MINE_SRC, self.mine), (OTHER_SRC, self.other)):
            os.makedirs(dst)
            for f in FILES:
                if os.path.exists(os.path.join(src, f)):
                    shutil.copy2(os.path.join(src, f), os.path.join(dst, f))
                    os.chmod(os.path.join(dst, f), 0o666)   # SVN needs-lock copies arrive read-only
        self.env = dict(os.environ, PYTHONUTF8="1", EA_ALL_DESIGN_DIRS=json.dumps(
            {"Misc / WorkSpcae_Design": self.mine, "Feature / WorkSpcae_NE": self.other}))

    def run(self, script, *args, env=True):
        r = subprocess.run([sys.executable, os.path.join(HERE, script + ".py"), *args], cwd=HERE,
                           env=self.env if env else dict(os.environ, PYTHONUTF8="1", EA_ALL_DESIGN_DIRS=""),
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900)
        return r.returncode, r.stdout, r.stderr

    def payload(self, obj):
        p = os.path.join(self.root, f"payload_{len(os.listdir(self.root))}.json")
        with open(p, "w", encoding="utf-8") as f:
            json.dump(obj, f)
        return p

    def json_of(self, script, env=True):
        code, out, err = self.run(script, self.mine, env=env)
        try:
            return json.loads(out.strip().splitlines()[-1])
        except Exception:
            raise AssertionError(f"{script} gave no JSON (code {code}): {out[-400:]} {err[-400:]}")


def col_ints(path, sheet, col=1, lo=None, hi=None, pred=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        out = []
        for r in wb[sheet].iter_rows(min_row=2, values_only=True):
            if not r or col - 1 >= len(r):
                continue
            n = branch_ids.to_int(r[col - 1])
            if n is None or (lo is not None and n < lo) or (hi is not None and n >= hi) or (pred and not pred(n)):
                continue
            out.append(n)
        return out
    finally:
        wb.close()


def col_strings(path, sheet, col=1):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [str(r[col - 1]).strip() for r in wb[sheet].iter_rows(min_row=2, values_only=True)
                if r and col - 1 < len(r) and r[col - 1] is not None]
    finally:
        wb.close()


def plant(path, sheet, values):
    """Append one row to a sandbox copy. values = {col: value}."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    r = ws.max_row + 1
    for r_ in range(ws.max_row, 1, -1):
        if any(ws.cell(r_, c).value not in (None, "") for c in range(1, 4)):
            r = r_ + 1
            break
    for c, v in values.items():
        ws.cell(r, c).value = v
    wb.save(path)


def new_values(before, after):
    """Values present after a run that were not there before (multiset difference)."""
    left = list(before)
    out = []
    for v in after:
        if v in left:
            left.remove(v)
        else:
            out.append(v)
    return out


def header_col(path, sheet, name):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        first = next(wb[sheet].iter_rows(max_row=1, values_only=True))
        names = [str(h or "").split("\n")[0].strip() for h in first]
        return names.index(name) + 1
    finally:
        wb.close()


# ---------------------------------------------------------------- tabs
def t_minigames(sb):
    base = sb.json_of("get_minigames_info", env=False)["max_id"]
    real_other = max(col_ints(os.path.join(sb.other, "mini_mgr.xlsx"), "活动数据"))
    planted = max(base, real_other) + 7
    plant(os.path.join(sb.other, "mini_mgr.xlsx"), "活动数据", {1: planted})
    got = sb.json_of("get_minigames_info")
    check("minigames: getter continues after Feature", got["max_id"] == planted and got.get("max_id_from") == "Feature / WorkSpcae_NE",
          f"local {base}, Feature {planted}, getter {got['max_id']} from {got.get('max_id_from')}")
    row = {"id": planted, "start_time": "2026-12-17 00:00:00", "end_time": "2026-12-18 23:59:59", "minigame": "气球狗",
           "discount_id": -1}
    code, out, _ = sb.run("update_minigames", sb.mine, sb.payload({"rows": [row]}))
    check("minigames: commit refuses an ID Feature already uses", code != 0 and "Feature / WorkSpcae_NE" in out, out.strip()[-160:])
    code, out, _ = sb.run("update_minigames", sb.mine, sb.payload({"rows": [dict(row, id=planted + 1)]}))
    ids = col_ints(os.path.join(sb.mine, "mini_mgr.xlsx"), "活动数据")
    check("minigames: commit writes the next free ID", code == 0 and planted + 1 in ids, out.strip()[-160:])


def t_bp(sb):
    base = sb.json_of("get_bp_info", env=False)
    bp_o = os.path.join(sb.other, "battle_pass.xlsx")
    cyc, item, scheme = base["last_cycle_id"] + 3, base["last_item_id"] + 3, base["last_scheme_id"] + 3
    plant(bp_o, "battle_pass", {1: cyc, 9: item})
    plant(bp_o, "chest_plan", {1: scheme})
    got = sb.json_of("get_bp_info")
    check("pet BP: getter cycle/item/scheme continue after Feature",
          (got["last_cycle_id"], got["last_item_id"], got["last_scheme_id"]) == (cyc, item, scheme),
          f"local {base['last_cycle_id']}/{base['last_item_id']}/{base['last_scheme_id']} -> "
          f"{got['last_cycle_id']}/{got['last_item_id']}/{got['last_scheme_id']}")
    pay = {"cycle_id": cyc, "start_time": "2026-12-17 00:00:00", "end_time": "2027-01-14 00:00:00",
           "bg_limit": 800, "template_cycle": base["last_800_cycle"] or base["last_cycle_id"]}
    code, out, _ = sb.run("update_bp", sb.mine, sb.payload(pay))
    check("pet BP: commit refuses a cycle Feature already uses", code != 0 and "Feature" in out, out.strip()[-160:])
    pay["cycle_id"] = cyc + 1
    code, out, _ = sb.run("update_bp", sb.mine, sb.payload(pay))
    mine_bp = os.path.join(sb.mine, "battle_pass.xlsx")
    check("pet BP: new cycle written", code == 0 and cyc + 1 in col_ints(mine_bp, "battle_pass"), out.strip()[-200:])
    check("pet BP: unlock item ID continues after Feature", max(col_ints(mine_bp, "battle_pass", 9)) == item + 1,
          f"item {max(col_ints(mine_bp, 'battle_pass', 9))}, expected {item + 1}")
    check("pet BP: chest_plan scheme continues after Feature", max(col_ints(mine_bp, "chest_plan")) == scheme + 1,
          f"scheme {max(col_ints(mine_bp, 'chest_plan'))}")
    check("pet BP: item.xlsx row added with that ID", item + 1 in col_ints(os.path.join(sb.mine, "item.xlsx"), "item"))


def t_hbp(sb):
    base = sb.json_of("get_hbp_info", env=False)
    fb_m, fb_o = os.path.join(sb.mine, "festivals_bp.xlsx"), os.path.join(sb.other, "festivals_bp.xlsx")
    # Feature has added holiday cycle(s) after this workspace's last one (real data may already be ahead).
    oc = max(col_ints(fb_o, "festivals_bp") + [base["last_cycle_id"]]) + 1
    orc = max(col_ints(fb_o, "festivals_bp", 9) + [base["last_recommend_id"]]) + 1
    oit = max(col_ints(fb_o, "扩展表", 5) + [base["last_item_id"]]) + 1
    plant(fb_o, "festivals_bp", {1: oc, 9: orc})
    plant(fb_o, "扩展表", {5: oit})
    ahead = oc - base["last_cycle_id"]
    got = sb.json_of("get_hbp_info")
    check("holiday BP: getter shows Feature's cycle/recommend/item",
          (got["last_cycle_id"], got["last_recommend_id"], got["last_item_id"]) == (oc, orc, oit),
          f"local {base['last_cycle_id']}/{base['last_recommend_id']}/{base['last_item_id']} -> "
          f"{got['last_cycle_id']}/{got['last_recommend_id']}/{got['last_item_id']}")
    ext_before = col_ints(fb_m, "扩展表")
    cond_before = col_ints(fb_m, "chest_conditions")
    code, out, _ = sb.run("update_hbp", sb.mine, sb.payload({"holiday_id": "261299", "start_time": "2026-12-20 00:00:00",
                                                             "end_time": "2026-12-27 23:59:59"}))
    check("holiday BP: commit ran", code == 0 and "Successfully" in out, out.strip()[-300:])
    if code != 0:
        return
    check("holiday BP: new cycle skips Feature's", max(col_ints(fb_m, "festivals_bp")) == oc + 1,
          f"{max(col_ints(fb_m, 'festivals_bp'))} vs {oc + 1}")
    check("holiday BP: recommend ID skips Feature's", max(col_ints(fb_m, "festivals_bp", 9)) >= orc + 1)
    check("holiday BP: pass item ID skips Feature's", max(col_ints(fb_m, "扩展表", 5)) >= oit + 1)
    new_ext = new_values(ext_before, col_ints(fb_m, "扩展表"))
    check(f"holiday BP: 扩展表 IDs advance {ahead + 1} cycles (+{4 * (ahead + 1)})",
          len(new_ext) == 4 and min(new_ext) == max(ext_before) + 1 + 4 * ahead,
          f"new {sorted(new_ext)}, previous max {max(ext_before)}")
    new_cond = new_values(cond_before, col_ints(fb_m, "chest_conditions"))
    check(f"holiday BP: chest_conditions advance {ahead + 1} cycles", new_cond and min(new_cond) > max(cond_before),
          f"new {min(new_cond) if new_cond else None}..{max(new_cond) if new_cond else None}, previous max {max(cond_before)}")
    check("holiday BP: no clash warning", "WARNING [branch IDs]" not in out, out.strip()[-200:])


def t_deco(sb):
    o = sb.other
    frames = [int(s.split("_")[-1]) for s in col_strings(os.path.join(sb.mine, "icon.xlsx"), "icon_skin")
              if s.startswith("FRAME_SHOP_") and s.split("_")[-1].isdigit()]
    cards = [int(s.split("_")[-1]) for s in col_strings(os.path.join(sb.mine, "icon.xlsx"), "icon_skin")
             if s.startswith("CARD_SKIN_MID_") and s.split("_")[-1].isdigit()]
    shops = [int(s.split("_")[-1]) for s in col_strings(os.path.join(sb.mine, "asset_ref.xlsx"), "key_asset")
             if s.startswith("CARD_SHOP_") and s.split("_")[-1].isdigit()]
    it = col_ints(os.path.join(sb.mine, "item.xlsx"), "item")
    i5 = max(n for n in it if 5000 <= n < 6000) + 5
    i6 = max(n for n in it if 6000 <= n < 7000) + 5
    base = max(col_ints(os.path.join(sb.mine, "card.xlsx"), "card_skin_atlas")) + 30000
    sk = col_ints(os.path.join(sb.mine, "skin_shop.xlsx"), "皮肤Item")
    s10 = max(n for n in sk if 10000 <= n < 20000) + 5
    s20 = max(n for n in sk if 20000 <= n < 30000) + 5
    fr, cd, sh = max(frames) + 5, max(cards) + 5, max(shops) + 5
    plant(os.path.join(o, "icon.xlsx"), "icon_skin", {1: f"FRAME_SHOP_{fr:02d}"})
    plant(os.path.join(o, "icon.xlsx"), "icon_skin", {1: f"CARD_SKIN_MID_{cd:03d}"})
    plant(os.path.join(o, "asset_ref.xlsx"), "key_asset", {1: f"CARD_SHOP_{sh}"})
    plant(os.path.join(o, "item.xlsx"), "item", {1: i5})
    plant(os.path.join(o, "item.xlsx"), "item", {1: i6})
    plant(os.path.join(o, "card.xlsx"), "card_skin_atlas", {1: base})
    plant(os.path.join(o, "skin_shop.xlsx"), "皮肤Item", {1: str(s10)})
    plant(os.path.join(o, "skin_shop.xlsx"), "皮肤Item", {1: str(s20)})
    code, out, err = sb.run("update_decoration_shop", sb.mine, sb.payload(
        {"event_id": "20261217", "event_name": "WoodlandKingdom", "game_mode_1": "Merge", "game_mode_2": "Blocks",
         "event_id_2": "20261217", "event_name_2": "Holiday", "price_cardback": "10", "price_frame": "4"}))
    check("deco shop: commit ran", code == 0, (out + err).strip()[-600:])
    if code != 0:
        return
    icon = col_strings(os.path.join(sb.mine, "icon.xlsx"), "icon_skin")
    check("deco shop: FRAME_SHOP continues after Feature", f"FRAME_SHOP_{fr + 1:02d}" in icon and f"FRAME_SHOP_{fr + 2:02d}" in icon)
    check("deco shop: CARD_SKIN continues after Feature", f"CARD_SKIN_MID_{cd + 1:03d}" in icon)
    check("deco shop: CARD_SHOP continues after Feature",
          f"CARD_SHOP_{sh + 1}" in col_strings(os.path.join(sb.mine, "asset_ref.xlsx"), "key_asset"))
    it2 = col_ints(os.path.join(sb.mine, "item.xlsx"), "item")
    check("deco shop: 5xxx frame items continue after Feature", i5 + 1 in it2 and i5 + 2 in it2)
    check("deco shop: 6xxx card back item continues after Feature", i6 + 1 in it2)
    atlas = col_ints(os.path.join(sb.mine, "card.xlsx"), "card_skin_atlas")
    check("deco shop: card_skin_atlas base continues after Feature", max(atlas) == (base // 10000) * 10000 + 10000,
          f"new base {max(atlas)}")
    sk2 = col_ints(os.path.join(sb.mine, "skin_shop.xlsx"), "皮肤Item")
    check("deco shop: skin shop SKUs continue after Feature", s10 + 1 in sk2 and s20 + 1 in sk2 and s20 + 2 in sk2)


def t_streak(sb):
    rt_m = os.path.join(sb.mine, "resident_task.xlsx")
    before = col_ints(rt_m, "任务链")
    planted = max(before + col_ints(os.path.join(sb.other, "resident_task.xlsx"), "任务链")) + 5
    plant(os.path.join(sb.other, "resident_task.xlsx"), "任务链", {1: planted})
    code, out, _ = sb.run("update_resident_task", sb.mine, sb.payload(
        {"event_id": "20261217", "event_name": "Merge2612", "start_time": "2026-12-17 00:00:00",
         "end_time": "2026-12-30 23:59:59"}))
    new = new_values(before, col_ints(rt_m, "任务链"))
    check("streak: new 任务链 IDs continue after Feature", code == 0 and new and min(new) == planted + 1,
          f"new {new}, Feature {planted}; {out.strip()[-200:]}")


def t_weekly(sb):
    st_m, st_o = os.path.join(sb.mine, "store.xlsx"), os.path.join(sb.other, "store.xlsx")
    wb = openpyxl.load_workbook(st_m, read_only=True, data_only=True)
    rows = [r for r in wb["weekly_gift"].iter_rows(min_row=2, max_col=5, values_only=True)
            if branch_ids.to_int(r[0]) is not None and r[4]]
    wb.close()
    last_id = branch_ids.to_int(rows[-1][0])
    last_end = rows[-1][4] if isinstance(rows[-1][4], datetime) else datetime.strptime(str(rows[-1][4]), "%Y-%m-%d %H:%M:%S")
    wk1 = last_end + timedelta(seconds=1)
    fid = last_id + 40   # Feature added next week with its own (different) ID
    plant(st_o, "weekly_gift", {1: str(fid), 3: "FALSE", 4: wk1.strftime("%Y-%m-%d %H:%M:%S"),
                                5: (wk1 + timedelta(days=7, seconds=-1)).strftime("%Y-%m-%d %H:%M:%S")})
    before = col_ints(st_m, "weekly_gift")
    evt_end = wk1 + timedelta(days=13)
    code, out, _ = sb.run("update_weekly_gift", sb.mine, sb.payload(
        {"event_id": "20261217", "start_time": wk1.strftime("%Y-%m-%d %H:%M:%S"),
         "end_time": evt_end.strftime("%Y-%m-%d %H:%M:%S")}))
    new = new_values(before, col_ints(st_m, "weekly_gift"))
    check("weekly gift: a week Feature already added keeps Feature's ID", code == 0 and fid in new, f"new {new}; {out.strip()[-200:]}")
    check("weekly gift: the following week continues after it", fid + 1 in new, f"new {new}")


def t_fsg(sb):
    st_m, st_o = os.path.join(sb.mine, "store.xlsx"), os.path.join(sb.other, "store.xlsx")
    got0 = sb.json_of("get_full_screen_gift_info", env=False)
    nid0 = got0.get("next_id") or got0.get("new_id")
    band = (nid0 - 1) - (nid0 - 1) % 100
    other_max = max(col_ints(st_o, "recommend_gift", lo=band, hi=band + 100) or [band])
    planted = max(nid0, other_max) + 4
    plant(st_o, "recommend_gift", {1: planted})
    got = sb.json_of("get_full_screen_gift_info")
    nid = got.get("next_id") or got.get("new_id")
    check("full screen gift: getter continues after Feature", nid == planted + 1, f"local next {nid0}, Feature {planted}, getter {nid}")
    before = col_ints(st_m, "recommend_gift")
    start = got.get("next_start") or got.get("suggested_start") or "2027-01-10"
    code, out, _ = sb.run("update_full_screen_gift", sb.mine, sb.payload({"start_date": str(start)[:10]}))
    new = new_values(before, col_ints(st_m, "recommend_gift"))
    check("full screen gift: commit writes the next free ID", code == 0 and new == [planted + 1], f"new {new}; {out.strip()[-200:]}")


def t_endless(sb):
    et_m, et_o = os.path.join(sb.mine, "endless_treasure.xlsx"), os.path.join(sb.other, "endless_treasure.xlsx")
    got0 = sb.json_of("get_endless_treasure_info", env=False)
    c0, r0 = got0["next_chain_ids"][0], got0["next_rec_id"]
    band = (c0 - 1) - (c0 - 1) % 1000
    pc = max([c0] + col_ints(et_o, "折扣链数据", lo=band, hi=band + 1000)) + 6
    pr = max([r0] + col_ints(et_o, "折扣链推荐", lo=10000, hi=20000)) + 6
    plant(et_o, "折扣链数据", {1: pc})
    plant(et_o, "折扣链推荐", {1: pr})
    got = sb.json_of("get_endless_treasure_info")
    check("endless treasure: getter chain IDs continue after Feature", got["next_chain_ids"] == [pc + 1, pc + 2, pc + 3],
          f"{got['next_chain_ids']}")
    check("endless treasure: getter recommend ID continues after Feature", got["next_rec_id"] == pr + 1, f"{got['next_rec_id']}")
    cb, rb = col_ints(et_m, "折扣链数据"), col_ints(et_m, "折扣链推荐")
    start = got.get("next_start") or got.get("suggested_start") or "2027-01-10"
    code, out, _ = sb.run("update_endless_treasure", sb.mine, sb.payload({"start_date": str(start)[:10], "event_name": "Merge2612"}))
    nc, nr = new_values(cb, col_ints(et_m, "折扣链数据")), new_values(rb, col_ints(et_m, "折扣链推荐"))
    check("endless treasure: commit writes them", code == 0 and sorted(nc) == [pc + 1, pc + 2, pc + 3] and nr == [pr + 1],
          f"chain {nc}, rec {nr}; {out.strip()[-200:]}")


def t_chapter(sb):
    import chapter_update
    os.environ["EA_ALL_DESIGN_DIRS"] = ""
    base = chapter_update._detect_latest_chapter(sb.mine)
    plant(os.path.join(sb.other, "pve_chapter.xlsx"), "chapter", {1: (base["old_chapter"] + 1) * 1000, 3: base["display_old"] + 1})
    os.environ["EA_ALL_DESIGN_DIRS"] = sb.env["EA_ALL_DESIGN_DIRS"]
    got = chapter_update._detect_latest_chapter(sb.mine)
    os.environ["EA_ALL_DESIGN_DIRS"] = ""
    check("chapter: new chapter skips the one Feature already added",
          got["old_chapter"] == base["old_chapter"] and got["new_chapter"] == base["old_chapter"] + 2
          and got["display_new"] == base["display_old"] + 2 and got["new_map_id"] == (base["old_chapter"] + 2) * 1000,
          f"clone {got['old_chapter']}, new {got['new_chapter']} (display {got['display_new']}, map {got['new_map_id']})")
    from chapter_core import Cfg
    cfg = Cfg(sb.misc_root, "WorkSpcae_Design", got["old_chapter"], got["display_offset"], new_ch=got["new_chapter"])
    check("chapter: Cfg numbers the new chapter after Feature's", cfg.new_ch == got["new_chapter"] and cfg.disp_new == got["display_new"])


def t_events(sb):
    """Main Events UI steps 10/11/12/15/16/18/19 (backend indices 9/10/11/14/15/17/18) on a real source event."""
    src, tgt = "Merge2610", "Merge2699"
    m, o = sb.mine, sb.other
    for f in (f"{src}.xlsx",):
        if os.path.exists(os.path.join(MINE_SRC, f)):
            shutil.copy2(os.path.join(MINE_SRC, f), os.path.join(m, f))
    ev_o = os.path.join(o, "events.xlsx")
    plan = {}
    for sheet in ("event_type", "event_entrance", "event_score"):
        p = max(col_ints(os.path.join(m, "events.xlsx"), sheet) + col_ints(ev_o, sheet)) + 5
        plant(ev_o, sheet, {1: p})
        plan[sheet] = p
    dl = max(col_ints(os.path.join(m, "events.xlsx"), "活动成就", 6) + col_ints(ev_o, "活动成就", 6)) + 5
    plant(ev_o, "活动成就", {1: "20991231", 6: dl})
    shop_p = max(col_ints(os.path.join(m, "event_shop.xlsx"), "物品") + col_ints(os.path.join(o, "event_shop.xlsx"), "物品")) + 150
    plant(os.path.join(o, "event_shop.xlsx"), "物品", {1: shop_p})
    gift_p = max(col_ints(os.path.join(m, "store.xlsx"), "recommend_gift", hi=18000) +
                 col_ints(os.path.join(o, "store.xlsx"), "recommend_gift", hi=18000)) + 5
    plant(os.path.join(o, "store.xlsx"), "recommend_gift", {1: gift_p})
    pack_p = max(col_ints(os.path.join(m, "pack.xlsx"), "pack") + col_ints(os.path.join(o, "pack.xlsx"), "pack")) + 5
    plant(os.path.join(o, "pack.xlsx"), "pack", {1: pack_p})
    guide_p = max(col_ints(os.path.join(m, "guide.xlsx"), "guide_section", hi=100000) +
                  col_ints(os.path.join(o, "guide.xlsx"), "guide_section", hi=100000)) + 5
    plant(os.path.join(o, "guide.xlsx"), "guide_section", {1: guide_p})

    def step(n):
        code, out, err = sb.run("event_pipeline", str(n), src, tgt, sb.misc_root, "0", "WorkSpcae_Design")
        return code, out + err

    ev_m = os.path.join(m, "events.xlsx")
    before = {s: col_ints(ev_m, s) for s in plan}
    dl_before = col_ints(ev_m, "活动成就", 6)
    code, out = step(9)
    check("events step 10 ran", code == 0, out.strip()[-300:])
    for s, p in plan.items():
        new = new_values(before[s], col_ints(ev_m, s))
        check(f"events step 10: {s} ID continues after Feature", new == [p + 1], f"new {new}, Feature {p}")
    new = new_values(dl_before, col_ints(ev_m, "活动成就", 6))
    check("events step 10: achievement DeepLink continues after Feature", new == [dl + 1], f"new {new}, Feature {dl}")

    shop_b = col_ints(os.path.join(m, "event_shop.xlsx"), "物品")
    code, out = step(10)
    new = new_values(shop_b, col_ints(os.path.join(m, "event_shop.xlsx"), "物品"))
    check("events step 11: event_shop group starts after Feature's",
          code == 0 and (not new or min(new) == (shop_p // 100 + 1) * 100 + 1), f"new {new[:3]}..., Feature {shop_p}; {out.strip()[-200:]}")

    item_b = col_ints(os.path.join(m, "item.xlsx"), "item")
    item_o = col_ints(os.path.join(o, "item.xlsx"), "item")
    code, out = step(11)
    new = new_values(item_b, col_ints(os.path.join(m, "item.xlsx"), "item"))
    clash = [n for n in new if n in item_o]
    check("events step 12: new item IDs don't clash with Feature", code == 0 and not clash,
          f"new {sorted(new)[:6]}, clashes {clash}; {out.strip()[-160:]}")

    ar_m, ar_o = os.path.join(m, "asset_ref.xlsx"), os.path.join(o, "asset_ref.xlsx")
    import re as _re
    chron = lambda path: [int(x) for s in col_strings(path, "key_asset", 3) for x in _re.findall(r"(?i)icon_Chronicle(\d+)", s)]
    ch_p = max(chron(ar_m) + chron(ar_o)) + 5
    plant(ar_o, "key_asset", {1: "ACHIEVEMENT_E_TESTPLANT", 3: f"Assets/x/icon_Chronicle{ch_p}"})
    ch_b = chron(ar_m)
    code, out = step(14)
    new = new_values(ch_b, chron(ar_m))
    check("events step 15: icon_Chronicle number continues after Feature", code == 0 and (not new or new == [ch_p + 1]),
          f"new {new}, Feature {ch_p}; {out.strip()[-160:]}")

    g_b = col_ints(os.path.join(m, "store.xlsx"), "recommend_gift", hi=18000)
    sr_b = col_ints(os.path.join(m, "store.xlsx"), "store_recharge")
    sr_o = set(col_ints(os.path.join(o, "store.xlsx"), "store_recharge"))
    code, out = step(15)
    new_sr = new_values(sr_b, col_ints(os.path.join(m, "store.xlsx"), "store_recharge"))
    check("events step 16: store_recharge IDs don't clash with Feature", code == 0 and not [n for n in new_sr if n in sr_o],
          f"new {sorted(new_sr)[:4]}, clashes {[n for n in new_sr if n in sr_o][:4]}")
    new = new_values(g_b, col_ints(os.path.join(m, "store.xlsx"), "recommend_gift", hi=18000))
    check("events step 16: recommend_gift event IDs continue after Feature", code == 0 and (not new or min(new) == gift_p + 1),
          f"new {sorted(new)[:4]}, Feature {gift_p}; {out.strip()[-200:]}")

    p_b = col_ints(os.path.join(m, "pack.xlsx"), "pack")
    code, out = step(17)
    new = new_values(p_b, col_ints(os.path.join(m, "pack.xlsx"), "pack"))
    check("events step 18: pack IDs continue after Feature", code == 0 and (not new or min(new) == pack_p + 1),
          f"new {sorted(new)[:4]}, Feature {pack_p}; {out.strip()[-200:]}")

    gs_b = col_ints(os.path.join(m, "guide.xlsx"), "guide_section", hi=100000)
    code, out = step(18)
    new = new_values(gs_b, col_ints(os.path.join(m, "guide.xlsx"), "guide_section", hi=100000))
    check("events step 19: guide_section IDs continue after Feature", code == 0 and (not new or min(new) == guide_p + 1),
          f"new {sorted(new)[:4]}, Feature {guide_p}; {out.strip()[-200:]}")


def t_sys(sb):
    """Main Events UI step 20 (backend 19): sys DeepLink Share IDs count only rows above '// 活动成就'."""
    m, o = sb.mine, sb.other
    shutil.copy2(os.path.join(MINE_SRC, "merge2610.xlsx"), os.path.join(m, "Merge2699.xlsx"))
    os.chmod(os.path.join(m, "Merge2699.xlsx"), 0o666)
    code, out, err = sb.run("event_pipeline", "9", "Merge2610", "Merge2699", sb.misc_root, "0", "WorkSpcae_Design")
    check("sys: step 10 prepared the achievement row", code == 0, (out + err).strip()[-160:])

    def share_ids(path):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ids = []
        for r in wb["DeepLink"].iter_rows(min_row=2, max_col=1, values_only=True):
            if str(r[0] or "").replace(" ", "") == "//活动成就":
                break
            n = branch_ids.to_int(r[0])
            if n is not None and n < 20000:
                ids.append(n)
        wb.close()
        return ids
    so = os.path.join(o, "sys.xlsx")
    p = max(share_ids(os.path.join(m, "sys.xlsx")) + share_ids(so)) + 9
    wb = openpyxl.load_workbook(so)
    ws = wb["DeepLink"]
    div = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").replace(" ", "") == "//活动成就")
    ws.insert_rows(div)
    ws.cell(div, 1).value = p                 # a Share id ABOVE the divider: must be continued after
    ws.cell(ws.max_row + 1, 1).value = 19990  # below the divider (another range): must be ignored
    wb.save(so)
    code, out, err = sb.run("event_pipeline", "19", "Merge2610", "Merge2699", sb.misc_root, "0", "WorkSpcae_Design")
    import re as _re
    m_ = _re.search(r"Mapping Share IDs: \d+\.\.\d+ -> (\d+)", out + err)
    check("events step 20: sys DeepLink Share IDs continue after Feature (above the divider only)",
          code == 0 and m_ and int(m_.group(1)) == p + 1,
          f"first new {m_.group(1) if m_ else None}, Feature {p}; {(out + err).strip()[-200:]}")


def t_guide(sb):
    """Main Events UI step 19 (backend 18) with a source event that has guide sections."""
    m, o = sb.mine, sb.other
    gm, go = os.path.join(m, "guide.xlsx"), os.path.join(o, "guide.xlsx")
    p = max(col_ints(gm, "guide_section", hi=100000) + col_ints(go, "guide_section", hi=100000)) + 5
    plant(go, "guide_section", {1: p})
    before = col_ints(gm, "guide_section", hi=100000)
    g_before = col_ints(gm, "guide")
    code, out, err = sb.run("event_pipeline", "18", "Blocks2610", "Blocks2699", sb.misc_root, "0", "WorkSpcae_Design")
    new = sorted(new_values(before, col_ints(gm, "guide_section", hi=100000)))
    check("events step 19: guide_section IDs continue after Feature", code == 0 and new and new[0] == p + 1,
          f"new {new[:4]}..., Feature {p}; {(out + err).strip()[-160:]}")
    new_g = new_values(g_before, col_ints(gm, "guide"))
    check("events step 19: guide step IDs follow the new sections", new_g and all(n // 100 in new for n in new_g),
          f"{sorted(new_g)[:4]}...")


TABS = {"sys": t_sys, "guide": t_guide, "minigames": t_minigames, "bp": t_bp, "hbp": t_hbp, "deco": t_deco, "streak": t_streak, "weekly": t_weekly,
        "fsg": t_fsg, "endless": t_endless, "chapter": t_chapter, "events": t_events}


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    keep = "--keep" in sys.argv
    want = [a for a in sys.argv[1:] if not a.startswith("--")] or list(TABS)
    for name in want:
        sb = Sandbox()   # fresh copies per tab so tabs can't hide each other's effects
        try:
            TABS[name](sb)
        except Exception as e:
            import traceback
            check(f"{name}: crashed", False, f"{e}\n{traceback.format_exc()[-600:]}")
        finally:
            if keep:
                print(f"  sandbox kept: {sb.root}")
            else:
                shutil.rmtree(sb.root, ignore_errors=True)
    bad = [r for r in results if not r[1]]
    print(f"\n{len(results) - len(bad)}/{len(results)} checks passed")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
