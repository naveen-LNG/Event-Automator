"""
stage_rewards.py - pipeline step 28: point the shared stage-reward rows at the new event's packs.

events!event_stage_reward 1001.. is ONE table every event overwrites: row R gives pack "<Event>活动-(R-1000)"
plus the card pack that pack grants. Step 18 already cloned the packs under the new name and step 6 the event
workbook's stage sheet; this re-points the rows the event's stage sheet uses (found through the descriptors'
Ref to event_stage_reward.json), so stage N pays out the new event's pack N.

It refuses when the event that holds those rows now is still running at the new event's start (two live events
cannot share the table), and reports which event holds them on the other branches (a merge-time decision).
宝箱样式 / 皮肤代币数量 are left as they are: tuning, not cloning.
"""
import datetime as dt
import os
import re
import stat

import openpyxl

import branch_ids
import event_pipeline as ep

STAGE_JSON = "event_stage_reward.json"
PACK_BASE = 1000                       # row 1001 -> pack "<Event>活动-1"
CARD_RX = re.compile(r"\d{4}[一二三四五六七]星卡包")


def stage_pack_rx(evt):
    return re.compile(rf"^({re.escape(evt)})活动-(\d+)$" if evt else r"^(.+?)活动-(\d+)$", re.I)


def parse_dt(s):
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(s or "").strip())
    return dt.date(int(m[1]), int(m[2]), int(m[3])) if m else None


def reward_ids(ws_dir, tgt):
    """Stage-reward IDs the event's own workbook uses (every column whose descriptor Ref is event_stage_reward)."""
    import design_lint
    T = design_lint.Tables(ws_dir)
    path = os.path.join(ws_dir, "design", tgt.lower() + ".xlsx")
    if not os.path.exists(path):
        return None, []
    wb = openpyxl.load_workbook(path, read_only=True)
    ids, used = set(), []
    for (x, sheet), refs in T.refs.items():
        if x.lower() != tgt.lower() or sheet not in wb.sheetnames:
            continue
        for header, _part, target in refs:
            if target != STAGE_JSON:
                continue
            used.append(f"{sheet}!{header}")
            rows = wb[sheet].iter_rows(values_only=True)
            head = [str(v or "").split("\n")[0].strip() for v in next(rows, ())]
            if header not in head:
                continue
            c = head.index(header)
            for r in rows:
                first = str(r[0] or "").strip()
                n = branch_ids.to_int(r[c]) if c < len(r) and not first.startswith("//") else None
                if n:
                    ids.add(n)
    wb.close()
    return sorted(ids), used


def pack_index(pack_ws, evt=None):
    """{(event lower, N): (pack id, alias, content)} for '<Event>活动-N' packs."""
    rx, out = stage_pack_rx(evt), {}
    c_content = ep.header_col(pack_ws, "内容")
    for r in range(2, pack_ws.max_row + 1):
        m = rx.match(str(pack_ws.cell(r, 2).value or "").strip())
        pid = branch_ids.to_int(pack_ws.cell(r, 1).value)
        if m and pid and not str(pack_ws.cell(r, 1).value).strip().startswith("//"):
            out[(m[1].lower(), int(m[2]))] = (pid, pack_ws.cell(r, 2).value, str(pack_ws.cell(r, c_content).value or ""))
    return out


def owners(stage_ws, c_pack, rids, packs_by_id):
    """{event name: [row ids]} currently holding these rows."""
    out = {}
    for r in range(2, stage_ws.max_row + 1):
        rid = branch_ids.to_int(stage_ws.cell(r, 1).value)
        if rid in rids:
            alias = packs_by_id.get(branch_ids.to_int(stage_ws.cell(r, c_pack).value), "")
            m = stage_pack_rx(None).match(str(alias))
            out.setdefault(m[1] if m else f"pack {stage_ws.cell(r, c_pack).value}", []).append(rid)
    return out


def other_branch_owners(rids):
    lines = []
    for label, d in branch_ids.design_dirs().items():
        try:
            ev = openpyxl.load_workbook(os.path.join(d, "events.xlsx"), read_only=True)["event_stage_reward"]
            pk = openpyxl.load_workbook(os.path.join(d, "pack.xlsx"), read_only=True)["pack"]
        except Exception:
            continue
        by_id = {branch_ids.to_int(r[0]): r[1] for r in pk.iter_rows(min_row=2, max_col=2, values_only=True)}
        held = {}
        for r in ev.iter_rows(min_row=2, max_col=2, values_only=True):
            rid = branch_ids.to_int(r[0])
            if rid in rids:
                m = stage_pack_rx(None).match(str(by_id.get(branch_ids.to_int(r[1]), "")))
                held[m[1] if m else "?"] = held.get(m[1] if m else "?", 0) + 1
        if held:
            lines.append(f"{label}: " + ", ".join(f"{e} ({n} rows)" for e, n in held.items()))
    return lines


def run(proj_root, workspace, src, tgt, log_dir, step_index):
    ep.WORKSPACE_NAME = workspace   # run as a script, event_pipeline is __main__; this import is a second copy
    ws_dir = os.path.join(proj_root, "design", "DesignData", workspace)
    design_dir = os.path.join(ws_dir, "design")
    rids, used = reward_ids(ws_dir, tgt)
    if rids is None:
        ep.log(f"stage rewards: {tgt.lower()}.xlsx not found - run step 6 first.")
        return False
    if not rids:
        ep.log(f"stage rewards: {tgt.lower()}.xlsx has no column referencing {STAGE_JSON}; nothing to point.")
        return True
    ep.log(f"stage rewards: {tgt} uses rows {rids[0]}-{rids[-1]} ({len(rids)}) via {', '.join(sorted(set(used)))}")

    ev_path, pk_path = os.path.join(design_dir, "events.xlsx"), os.path.join(design_dir, "pack.xlsx")
    pack_ws = openpyxl.load_workbook(pk_path, read_only=False)["pack"]
    packs = pack_index(pack_ws, tgt)
    by_id = {branch_ids.to_int(pack_ws.cell(r, 1).value): pack_ws.cell(r, 2).value for r in range(2, pack_ws.max_row + 1)}
    missing = [r for r in rids if (tgt.lower(), r - PACK_BASE) not in packs]
    if missing:
        ep.log(f"stage rewards: pack.xlsx has no '{tgt}活动-N' pack for rows {missing} - run step 18 (pack clone) first, "
               f"or the source has fewer stage packs than {tgt} has stages.")
        return False

    os.chmod(ev_path, stat.S_IWRITE | stat.S_IREAD)
    wb = openpyxl.load_workbook(ev_path)
    ws = wb["event_stage_reward"]
    c_pack, c_card, c_show = (ep.header_col(ws, h) for h in ("礼包Id", "集卡卡包", "入口展示卡包"))
    rows = {branch_ids.to_int(ws.cell(r, 1).value): r for r in range(2, ws.max_row + 1)
            if not str(ws.cell(r, 1).value or "").strip().startswith("//")}
    absent = [r for r in rids if r not in rows]
    if absent:
        ep.log(f"stage rewards: event_stage_reward has no rows {absent}; add them (shared table) and run again.")
        return False

    held = owners(ws, c_pack, set(rids), by_id)
    start = parse_dt(ep.load_extra_args(log_dir).get("start_time"))
    for owner, ids in held.items():
        if owner.lower() == tgt.lower():
            continue
        o_start, o_end = ep.get_event_time_range(proj_root, owner)
        o_end_d = parse_dt(o_end)
        ep.log(f"stage rewards: rows {ids[0]}-{ids[-1]} now pay {owner}'s packs ({o_start or '?'} .. {o_end or '?'})")
        if start and o_end_d and o_end_d >= start:
            ep.log(f"stage rewards: STOPPED - {owner} is still running on {start} when {tgt} starts; both would read "
                   f"the same rows and {owner}'s players would get {tgt}'s rewards. Nothing was changed.")
            return False
    for line in other_branch_owners(set(rids)):
        ep.log(f"stage rewards: other branch holds these rows too - {line}. Whichever merges later wins: decide at merge.")

    ep.record_file_backup(log_dir, step_index, ev_path)
    changed_cards = []
    for rid in rids:
        r = rows[rid]
        pid, _alias, content = packs[(tgt.lower(), rid - PACK_BASE)]
        ws.cell(r, c_pack).value = pid
        card = CARD_RX.search(content)
        card = card[0] if card else None
        before = ws.cell(r, c_card).value
        if before != card or ws.cell(r, c_show).value != card:
            changed_cards.append(f"{rid}:{before}->{card}")
        ws.cell(r, c_card).value = ws.cell(r, c_show).value = card
    wb.save(ev_path)
    ep.log(f"stage rewards: rows {rids[0]}-{rids[-1]} now give {tgt}活动-{rids[0] - PACK_BASE}..{rids[-1] - PACK_BASE} "
           f"(packs {packs[(tgt.lower(), rids[0] - PACK_BASE)][0]}..{packs[(tgt.lower(), rids[-1] - PACK_BASE)][0]}). "
           f"宝箱样式 / 皮肤代币数量 kept: review them.")
    if changed_cards:
        ep.log(f"stage rewards: card-pack columns set from what each pack grants ({len(changed_cards)} cells): "
               f"{', '.join(changed_cards[:12])}{' ...' if len(changed_cards) > 12 else ''}")
    return True
