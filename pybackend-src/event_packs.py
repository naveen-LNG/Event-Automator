"""Event Packs: an event's stage gift packs and the A/B/C/D condition slot they read.

store!recommend_gift links a gift block to its slot by condition ALIAS text in 开放条件
(`A-活动礼包模板条件-…`). The letter written there is the slot: this module rewrites that
slot's condition params (condition!condition), clones or refreshes the gift block, and fills
both event_gift_style sheets (store + ui_dec). A/B hold 3 stages, C/D hold 4; each letter owns
a fixed store_recharge price block that 充值列表 follows.

Guard: the letter must differ from the previous event's (the next event's config ships while
the previous one is live). letter="auto" switches to the partner letter; otherwise it blocks.

Usage:
  event_packs.py info <design_dir>
  event_packs.py run  <design_dir> --target EVT [--source EVT] [--letter L|auto]
                      [--progress p1,p2,..] [--days d1,d2,..] [--ranges r1;r2;..] [--apply] [--backup-dir DIR]
Without --apply nothing is saved. Prints JSON.
"""
import datetime as dt
import json
import os
import re
import shutil
import sys
import tempfile

import openpyxl

import branch_ids
from xlsx_safe import load_workbook_frozen

LETTERS = "ABCD"
PARTNER = {"A": "B", "B": "A", "C": "D", "D": "C"}
SLOT_PREFIX = "{}-活动礼包模板条件-"
SLOT_RE = re.compile(r"^([ABCD])-活动礼包模板条件")
EVENT_RE = re.compile(r"^([A-Za-z]+)(\d{4})$")
ID_TOKEN = re.compile(r"(?<![\d.])\d{4,6}(?![\d.])")
GIFT_ID_CEILING = 18000            # 18xxx+ are non-event gifts (weekly, full screen, ...)
KNOCK_SLOT = "4"                   # 栏位归属 of the 触发礼包 (knock) gift
ID_REF_COLS = ("合并购买关系", "互斥组", "属性继承", "公式", "标签公式")
BOOKS = ("store.xlsx", "condition.xlsx", "ui_dec.xlsx")


def hdr(v):
    return str(v or "").split("\n")[0].strip()


def headers(ws):
    out = {}
    for c in range(1, ws.max_column + 1):
        out.setdefault(hdr(ws.cell(1, c).value), c)
    return out


def need(h, name, sheet):
    if name not in h:
        raise KeyError(f"{sheet}: no '{name}' column")
    return h[name]


def variants(h, name):
    """The column and its A/B variants (开放条件, 开放条件$A8, ...)."""
    return [c for n, c in h.items() if n == name or n.startswith(name + "$")]


def as_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def like(new, old):
    """Keep the cell's type: an int cell stays int when the new text is one number."""
    if isinstance(old, (int, float)) and not isinstance(old, bool) and re.fullmatch(r"\d+", str(new)):
        return int(new)
    return new


def to_dt(v):
    if isinstance(v, dt.datetime):
        return v
    try:
        return dt.datetime.strptime(as_str(v), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def evt_name(v):
    s = as_str(v)
    return s[:-2] if s.endswith("活动") else s


def suggest_days(duration, stages):
    # 1/5/9 for 14 d x 3, 1/5/9/13 for 19 d x 4 (matches the live history); a suggestion only
    step = max(1, (duration - 2) // stages)
    return [1 + step * i for i in range(stages)]


# ---------------------------------------------------------------- reading
class Book:
    """The workbooks plus everything parsed from them."""

    def __init__(self, design, writable):
        self.design = design
        load = load_workbook_frozen if writable else (lambda p: openpyxl.load_workbook(p, data_only=True))
        self.wb = {f: load(os.path.join(design, f)) for f in BOOKS}
        self.events = self._events()
        self.rg = self.wb["store.xlsx"]["recommend_gift"]
        self.h = headers(self.rg)
        self.blocks = self._blocks()
        self.cond = self.wb["condition.xlsx"]["condition"]
        self.slots = self._slots()
        self.recharge = self._recharge()

    def _events(self):
        p = os.path.join(self.design, "events.xlsx")
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        rows = wb["events"].iter_rows(values_only=True)
        names = [hdr(x) for x in next(rows)]
        cs, ce = names.index("开始时间"), names.index("结束时间")
        out = {}
        for r in rows:
            name = evt_name(r[1] if len(r) > 1 else None)
            eid = branch_ids.to_int(r[0])
            if eid and EVENT_RE.match(name) and not as_str(r[0]).startswith("//"):
                out[name] = {"id": eid, "start": to_dt(r[cs]), "end": to_dt(r[ce])}
        wb.close()
        return out

    def _blocks(self):
        ws, h = self.rg, self.h
        c_dep, c_open = need(h, "依赖活动", "recommend_gift"), need(h, "开放条件", "recommend_gift")
        c_slot, c_stage = need(h, "栏位归属", "recommend_gift"), need(h, "第几阶段礼包", "recommend_gift")
        out = {}
        for r in range(2, ws.max_row + 1):
            gid = ws.cell(r, 1).value
            if branch_ids.to_int(gid) is None or as_str(gid).startswith("//"):
                continue
            name = evt_name(ws.cell(r, c_dep).value)
            if not EVENT_RE.match(name):
                continue
            b = out.setdefault(name, {"knock": [], "purch": [], "bundle": [], "letters": set()})
            m = SLOT_RE.match(as_str(ws.cell(r, c_open).value))
            if as_str(ws.cell(r, c_slot).value) == KNOCK_SLOT:
                b["knock"].append(r)
            elif m:
                b["purch"].append(r)
                b["letters"].add(m.group(1))
            else:
                b["bundle"].append(r)
        for name, b in list(out.items()):
            if not b["purch"]:
                del out[name]           # not a stage-pack event (holiday gifts etc.)
                continue
            for k in ("knock", "purch", "bundle"):
                b[k].sort(key=lambda r: branch_ids.to_int(ws.cell(r, 1).value))
            b["rows"] = sorted(b["knock"] + b["purch"] + b["bundle"],
                               key=lambda r: branch_ids.to_int(ws.cell(r, 1).value))
            b["stages"] = max(int(as_str(ws.cell(r, c_stage).value) or 0) for r in b["purch"])
            b["letter"] = "".join(sorted(b["letters"]))
            b["ids"] = [branch_ids.to_int(ws.cell(r, 1).value) for r in b["rows"]]
            start = (self.events.get(name) or {}).get("start") or to_dt(ws.cell(b["purch"][0], need(h, "开始时间", "")).value)
            b["start"] = start
        return out

    def stage_gifts(self, b):
        """{stage: [4 purchasable gift ids in ID order: 有低, 有高, 无低, 无高]}"""
        c_stage = self.h["第几阶段礼包"]
        out = {}
        for r in b["purch"]:
            out.setdefault(int(as_str(self.rg.cell(r, c_stage).value)), []).append(branch_ids.to_int(self.rg.cell(r, 1).value))
        return out

    def _slots(self):
        ws, out = self.cond, {}
        h = headers(ws)
        c_par = need(h, "条件参数", "condition")
        for r in range(2, ws.max_row + 1):
            alias = as_str(ws.cell(r, 2).value)
            m = SLOT_RE.match(alias)
            if not m or as_str(ws.cell(r, 1).value).startswith("//"):
                continue
            s = out.setdefault(m.group(1), {"rows": {}, "stages": 0})
            s["rows"][alias[len(SLOT_PREFIX.format(m.group(1))):]] = r
        for L, s in out.items():
            s["stages"] = sum(1 for k in s["rows"] if k.startswith("出现条件阶段礼包"))
            done = s["rows"].get("活动完成")
            s["event_id"] = branch_ids.to_int(ws.cell(done, c_par).value) if done else None
            s["owner"] = next((n for n, e in self.events.items() if e["id"] == s["event_id"]), None)
            s["params"] = {}
            for k, r in s["rows"].items():
                m = re.match(r"出现条件阶段礼包(\d)$", k)
                if m:
                    p = as_str(ws.cell(r, c_par).value).split(",")
                    s["params"][int(m.group(1))] = (int(p[2]), int(p[3])) if len(p) == 4 else None
        return out

    def _recharge(self):
        ws = self.wb["store.xlsx"]["store_recharge"]
        out = {L: [] for L in LETTERS}
        trig = {}
        for r in range(2, ws.max_row + 1):
            rid, alias = branch_ids.to_int(ws.cell(r, 1).value), as_str(ws.cell(r, 2).value)
            if rid is None or as_str(ws.cell(r, 1).value).startswith("//"):
                continue
            m = re.match(r"^([ABCD])-", alias)
            if m:
                out[m.group(1)].append(rid)
            t = re.match(r"^[\d.]+([A-Za-z]+\d{4})\S*触发礼包", alias)
            if t:
                trig.setdefault(t.group(1), []).append(rid)
        self.trigger = {k: sorted(v) for k, v in trig.items()}
        return out

    def prev_event(self, target, start):
        """The stage-pack event that starts last before `start` (other than the target)."""
        best = None
        for n, b in self.blocks.items():
            if n != target and b["start"] and start and b["start"] < start:
                if best is None or b["start"] > self.blocks[best]["start"]:
                    best = n
        return best

    def latest_same_type(self, target, start):
        kind = EVENT_RE.match(target).group(1)
        cands = [n for n, b in self.blocks.items() if n != target and EVENT_RE.match(n).group(1) == kind
                 and b["start"] and (start is None or b["start"] < start)]
        return max(cands, key=lambda n: self.blocks[n]["start"]) if cands else None


def stage_params_anywhere(design, event_id, stages):
    """[(progress, day)] the slot held for event_id, looked up in this and every other branch x workspace."""
    dirs = [("this workspace", design)] + list(branch_ids.design_dirs().items())
    for label, d in dirs:
        p = os.path.join(d, "condition.xlsx")
        if not os.path.isfile(p):
            continue
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        found = {}
        try:
            rows = wb["condition"].iter_rows(values_only=True)
            names = [hdr(x) for x in next(rows)]
            ci = names.index("条件参数")
            for r in rows:
                m = re.match(r"^[ABCD]-活动礼包模板条件-出现条件阶段礼包(\d)$", as_str(r[1]))
                p4 = as_str(r[ci]).split(",") if m else []
                if m and len(p4) == 4 and p4[0] == str(event_id):
                    found[int(m.group(1))] = (int(p4[2]), int(p4[3]))
        finally:
            wb.close()
        if len(found) == stages:
            return [found[i] for i in range(1, stages + 1)], label
    return None, None


# ---------------------------------------------------------------- planning + writing
class Run:
    def __init__(self, design, target, source=None, letter=None, progress=None, days=None, ranges=None,
                 others_off=False, writable=True, skip_condition_if_unknown=False):
        self.design = design
        self.target = evt_name(target)
        if not EVENT_RE.match(self.target):
            raise ValueError(f"target '{target}' is not an event name like Merge2612")
        self.args = dict(source=evt_name(source) if source else None, letter=letter,
                         progress=progress, days=days, ranges=ranges)
        self.others_off = others_off
        self.skip_cond = skip_condition_if_unknown
        branch_ids.set_active(design)
        self.bk = Book(design, writable)
        self.warnings, self.blockers, self.log = [], [], {}

    def plan(self):
        bk, t = self.bk, self.target
        ev = bk.events.get(t)
        if not ev:
            raise ValueError(f"{t}活动 is not in events.xlsx (events): add the event first")
        self.ev = ev
        self.duration = (ev["end"].date() - ev["start"].date()).days + 1 if ev["start"] and ev["end"] else None
        own = bk.blocks.get(t)
        self.reopen = own is not None
        src = self.args["source"] or (None if own else bk.latest_same_type(t, ev["start"]))
        if not own and not src:
            src = bk.prev_event(t, ev["start"])
            self.warnings.append(f"no earlier {EVENT_RE.match(t).group(1)} event with packs: cloning {src} "
                                 f"(thresholds must be entered)")
        if src and src not in bk.blocks:
            raise ValueError(f"source {src} has no stage-pack gifts in recommend_gift")
        self.source = None if own else src
        base = own or bk.blocks[src]
        if len(base["letters"]) != 1:
            raise ValueError(f"{'target' if own else 'source'} gift rows use more than one slot letter: {base['letters']}")
        self.stages = base["stages"]
        self.from_letter = base["letter"]

        # letter: the one already in column S (开放条件), unless the guard or the user moves it
        want = self.args["letter"]
        letter = want if want in tuple(LETTERS) else self.from_letter
        self.prev = bk.prev_event(t, ev["start"])
        if want == "auto" and self.conflicts(letter) and not self.conflicts(PARTNER[letter]):
            self.warnings.append(f"slot {letter}: {self.conflicts(letter)[0]['msg']}; switched to {PARTNER[letter]}")
            letter = PARTNER[letter]
        self.letter = letter
        self.blockers += self.conflicts(letter)
        slot = self.slot = bk.slots[letter]
        if len(bk.recharge[self.from_letter]) != len(bk.recharge[letter]):
            raise ValueError(f"store_recharge price blocks differ in size: {self.from_letter} "
                             f"{len(bk.recharge[self.from_letter])}, {letter} {len(bk.recharge[letter])}")

        # thresholds: given > the slot already pointing at this event > where the source's slot held them
        self.params_from = "input"
        prog, days = self.args["progress"], self.args["days"]
        if not (prog and days):
            known, where = None, None
            if slot["owner"] == t and all(slot["params"].get(i) for i in range(1, self.stages + 1)):
                known, where = [slot["params"][i] for i in range(1, self.stages + 1)], "this slot"
            else:
                ref = t if own else src
                known, where = stage_params_anywhere(self.design, bk.events.get(ref, {}).get("id"), self.stages)
                if where:
                    where = f"{ref}'s slot in {where}"
            if known:
                self.params_from = where
                prog = prog or [p for p, _ in known]
                same_len = own or (self.duration and bk.events[src]["start"] and bk.events[src]["end"] and
                                   (bk.events[src]["end"].date() - bk.events[src]["start"].date()).days + 1 == self.duration)
                if not days:
                    days = [d for _, d in known] if same_len else suggest_days(self.duration, self.stages)
                    if not same_len:
                        self.warnings.append(f"days suggested for {self.duration} d: {days} (source ran a different length)")
            else:
                self.params_from = None
                days = days or (suggest_days(self.duration, self.stages) if self.duration else None)
        self.progress, self.days = prog, days
        if not prog or len(prog) != self.stages or not days or len(days) != self.stages:
            self.blockers.append({"code": "thresholds", "msg": f"enter {self.stages} progress thresholds and "
                                  f"{self.stages} day triggers (none found for the source event)"})

        # client duration range per stage: given > the block being cloned / refreshed
        c_rng, c_stage = bk.h.get("客户端持续时间区间"), bk.h["第几阶段礼包"]
        cur = {}
        for r in base["purch"]:
            cur.setdefault(int(as_str(bk.rg.cell(r, c_stage).value)), as_str(bk.rg.cell(r, c_rng).value) if c_rng else "")
        self.ranges = self.args["ranges"] or [cur.get(i, "") for i in range(1, self.stages + 1)]
        if len(self.ranges) != self.stages:
            self.blockers.append({"code": "ranges", "msg": f"give {self.stages} client ranges"})
        return self

    def conflicts(self, letter):
        """Why `letter` cannot take the target: wrong size, previous event's letter, or still held by a live event."""
        bk, t, ev, out = self.bk, self.target, self.ev, []
        slot = bk.slots.get(letter)
        if not slot:
            raise ValueError(f"condition sheet has no {letter}-活动礼包模板条件 rows")
        if slot["stages"] != self.stages:
            out.append({"code": "size", "msg": f"slot {letter} has {slot['stages']} stages, "
                        f"the gift block has {self.stages} (A/B = 3, C/D = 4)"})
        prev = self.prev
        if prev and bk.blocks[prev]["letter"] == letter:
            out.append({"code": "same_letter", "partner": PARTNER[letter],
                        "msg": f"{prev} (the previous event) also uses slot {letter}; switch {t} to {PARTNER[letter]}"})
        owner = slot["owner"]
        oe = bk.events.get(owner, {}).get("end") if owner and owner != t else None
        if oe and ev["start"] and oe >= ev["start"]:
            out.append({"code": "owner_live", "partner": PARTNER[letter],
                        "msg": f"slot {letter} points at {owner}, which runs until {oe:%Y-%m-%d}"})
        return out

    # ---- recommend_gift
    def gift_rows(self):
        bk, ws, h = self.bk, self.bk.rg, self.bk.h
        t, own = self.target, self.bk.blocks.get(self.target)
        id_map = {}
        if own:
            rows = own["rows"]
            write_rows = rows
        else:
            src = bk.blocks[self.source]
            local_ids = {branch_ids.to_int(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)} - {None}
            nxt = max(i for i in local_ids if i < GIFT_ID_CEILING) + 1
            nxt = branch_ids.bump(nxt, "store.xlsx", "recommend_gift", 1, branch_ids.header_of(ws, 1),
                                  hi=GIFT_ID_CEILING, what="recommend_gift event gift ID")
            new = list(range(nxt, nxt + len(src["ids"])))
            clash = sorted(set(new) & local_ids)
            if clash:
                raise ValueError(f"new gift IDs {clash} already used in recommend_gift")
            id_map = {str(o): str(n) for o, n in zip(src["ids"], new)}
            rows = src["rows"]
            last = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value not in (None, ""))
            write_rows = list(range(last + 1, last + 1 + len(rows)))
        self.id_map = {int(k): int(v) for k, v in id_map.items()}
        self.new_ids = [self.id_map.get(i, i) for i in (own or bk.blocks[self.source])["ids"]]
        return rows, write_rows

    def apply_gifts(self):
        bk, ws, h = self.bk, self.bk.rg, self.bk.h
        t, ev = self.target, self.ev
        own = bk.blocks.get(t)
        src_name = self.source
        rows, write_rows = self.gift_rows()
        knock_rows = set((own or bk.blocks[src_name])["knock"])
        old_rc, new_rc = bk.recharge[self.from_letter], bk.recharge[self.letter]
        rc_map = {str(o): str(n) for o, n in zip(old_rc, new_rc)}
        trig_new = bk.trigger.get(t, [])
        c = lambda n: h.get(n)
        ref_cols = {c(n) for n in ID_REF_COLS if c(n)}
        cond_cols = set(variants(h, "开放条件") + variants(h, "关闭条件"))
        c_rc, c_start, c_end, c_sw = c("充值列表"), c("开始时间"), c("结束时间"), c("开关")
        c_rng, c_stage = c("客户端持续时间区间"), c("第几阶段礼包")
        start_s = ev["start"].strftime("%Y-%m-%d %H:%M:%S") if ev["start"] else None
        end_d = ev["end"].strftime("%Y-%m-%d") if ev["end"] else None
        swaps = []
        if src_name:
            for a, b in ((src_name, t), (src_name.lower(), t.lower()), (src_name.upper(), t.upper())):
                swaps.append((a, b))
        changed, fresh = 0, not own
        for src_r, dst_r in zip(rows, write_rows):
            for col in range(1, ws.max_column + 1):
                old = ws.cell(src_r, col).value
                v = old
                if fresh:
                    if col == 1:
                        v = self.id_map[branch_ids.to_int(old)]
                    elif isinstance(v, str):
                        for a, b in swaps:
                            v = v.replace(a, b)
                        if col in ref_cols:
                            v = ID_TOKEN.sub(lambda m: str(self.id_map.get(int(m.group(0)), m.group(0))), v)
                    elif col in ref_cols and isinstance(v, (int, float)) and branch_ids.to_int(v) in self.id_map:
                        v = self.id_map[branch_ids.to_int(v)]
                if col in cond_cols and isinstance(v, str) and self.letter != self.from_letter:
                    v = v.replace(SLOT_PREFIX.format(self.from_letter)[:-1], SLOT_PREFIX.format(self.letter)[:-1])
                if col == c_rc and v is not None:
                    if src_r in knock_rows:
                        toks = ID_TOKEN.findall(as_str(v))
                        if trig_new and len(trig_new) == len(toks):
                            v = like(",".join(map(str, trig_new)), v)
                        elif not set(map(int, toks)) <= set(trig_new):
                            self.warnings.append(f"knock gift: no '{t}…触发礼包' rows in store_recharge with "
                                                 f"{len(toks)} prices; 充值列表 left as {as_str(v)}")
                    else:
                        v = like(ID_TOKEN.sub(lambda m: rc_map.get(m.group(0), m.group(0)), as_str(v)), v)
                if col == c_start and old is not None and start_s:
                    v = start_s
                if col == c_end and old is not None and end_d:
                    s = as_str(old)
                    v = f"{end_d} {s.split(' ')[-1]}" if " " in s else end_d
                if col == c_rng and old is not None and src_r in (own or bk.blocks[src_name])["purch"]:
                    stage = int(as_str(ws.cell(src_r, c_stage).value))
                    if self.ranges[stage - 1]:
                        v = self.ranges[stage - 1]
                if col == c_sw:
                    v = "TRUE"
                dst = ws.cell(dst_r, col)
                if fresh:
                    dst._style = ws.cell(src_r, col)._style
                if dst.value != v:
                    dst.value = v
                    changed += 1
        # the moved block must not still point at the old price block
        if self.letter != self.from_letter:
            left = [r for r in write_rows if r not in knock_rows and
                    set(ID_TOKEN.findall(as_str(ws.cell(r, c_rc).value))) & set(map(str, old_rc))]
            if left:
                raise ValueError(f"rows {left} still use slot {self.from_letter} prices after the move")
        if self.others_off and c_sw:
            mine, off, live = set(write_rows), 0, set()
            for n, b in bk.blocks.items():
                for r in b["rows"]:
                    if r not in mine and as_str(ws.cell(r, c_sw).value).upper() == "TRUE":
                        ws.cell(r, c_sw).value = "FALSE"
                        off += 1
                        e = bk.events.get(n, {}).get("end")
                        if e and ev["start"] and e >= ev["start"]:
                            live.add(n)
            if off:
                self.log.setdefault("store.xlsx", []).append(f"recommend_gift 开关: {off} other event row(s) set FALSE")
            if live:
                self.warnings.append(f"switched off {sorted(live)} although they run past {t}'s start")
        self.gift_write_rows = write_rows
        self.log.setdefault("store.xlsx", []).append(
            f"recommend_gift: {'refreshed' if own else 'cloned from ' + src_name} {len(write_rows)} rows "
            f"({min(self.new_ids)}-{max(self.new_ids)}), {changed} cells")

    # ---- condition slot
    def condition_values(self):
        stages = {}
        c_stage = self.bk.h["第几阶段礼包"]
        ws = self.bk.rg
        purch = [r for r in self.gift_write_rows
                 if SLOT_RE.match(as_str(ws.cell(r, self.bk.h["开放条件"]).value))
                 and as_str(ws.cell(r, self.bk.h["栏位归属"]).value) != KNOCK_SLOT]
        for r in sorted(purch, key=lambda r: branch_ids.to_int(ws.cell(r, 1).value)):
            stages.setdefault(int(as_str(ws.cell(r, c_stage).value)), []).append(str(branch_ids.to_int(ws.cell(r, 1).value)))
        bad = [s for s, g in stages.items() if len(g) != 4]
        if bad or len(stages) != self.stages:
            raise ValueError(f"expected 4 purchasable gifts in each of {self.stages} stages, got "
                             f"{ {s: len(g) for s, g in stages.items()} }")
        eid, out = str(self.ev["id"]), {}
        for key, r in self.slot["rows"].items():
            old = as_str(self.bk.cond.cell(r, self.c_par).value)
            if key in ("活动完成", "活动未完成"):
                out[key] = eid
            elif (m := re.match(r"出现条件阶段礼包(\d)$", key)):
                i = int(m.group(1))
                out[key] = f"{eid},{i},{self.progress[i - 1]},{self.days[i - 1]}"
            elif (m := re.match(r"通用-阶段礼包(\d)消失超过\d+天$", key)):
                out[key] = ",".join([old.split(",")[0]] + stages[int(m.group(1))])
            elif (m := re.match(r"双-阶段礼包(\d)触发过$", key)):
                out[key] = ",".join(stages[int(m.group(1))][:2])
            elif (m := re.match(r"通用-阶段礼包(\d)(未)?触发过$", key)):
                out[key] = ",".join(stages[int(m.group(1))])
            else:
                raise ValueError(f"unknown slot row '{SLOT_PREFIX.format(self.letter)}{key}'")
        return out

    def apply_condition(self):
        ws = self.bk.cond
        h = headers(ws)
        self.c_par = need(h, "条件参数", "condition")
        alt = [c for n, c in h.items() if n.startswith("条件参数$")]
        vals = self.condition_values()
        changed, self.cond_changes = 0, []
        for key, new in vals.items():
            r = self.slot["rows"][key]
            for c in alt:
                if ws.cell(r, c).value not in (None, ""):
                    raise ValueError(f"condition row {ws.cell(r, 1).value} has a value in "
                                     f"{hdr(ws.cell(1, c).value)}; this tool only writes 条件参数")
            cell = ws.cell(r, self.c_par)
            if as_str(cell.value) != new:
                self.cond_changes.append({"id": as_str(ws.cell(r, 1).value), "row": key,
                                          "old": as_str(cell.value), "new": new})
                cell.value = like(new, cell.value)
                changed += 1
        self.log.setdefault("condition.xlsx", []).append(
            f"slot {self.letter} ({len(vals)} rows): {changed} 条件参数 changed")

    # ---- event_gift_style (store + ui_dec)
    def apply_styles(self):
        bk = self.bk
        order = []                      # target gift ids in stage / position order
        sg_new = {}
        ws = bk.rg
        for r in self.gift_write_rows:
            if SLOT_RE.match(as_str(ws.cell(r, bk.h["开放条件"]).value)) and as_str(ws.cell(r, bk.h["栏位归属"]).value) != KNOCK_SLOT:
                sg_new.setdefault(int(as_str(ws.cell(r, bk.h["第几阶段礼包"]).value)), []).append(branch_ids.to_int(ws.cell(r, 1).value))
        for s in sorted(sg_new):
            order += [(s, j, g) for j, g in enumerate(sorted(sg_new[s]))]
        # templates: the source first, then every event with this many stages, newest first
        cands = ([self.source] if self.source else []) + sorted(
            (n for n, b in bk.blocks.items() if b["stages"] >= 1 and n != self.target),
            key=lambda n: (bk.blocks[n]["stages"] != self.stages, -(bk.blocks[n]["start"] or dt.datetime.min).timestamp()))
        for f in ("store.xlsx", "ui_dec.xlsx"):
            sh = bk.wb[f]["event_gift_style"]
            at = {branch_ids.to_int(sh.cell(r, 1).value): r for r in range(2, sh.max_row + 1)
                  if branch_ids.to_int(sh.cell(r, 1).value) is not None}
            last = max(r for r in range(1, sh.max_row + 1) if sh.cell(r, 1).value not in (None, ""))
            added = []
            for s, j, g in order:
                if g in at:
                    continue
                tpl = None
                for n in cands:
                    ids = bk.stage_gifts(bk.blocks[n]).get(s, [])
                    if len(ids) == 4 and ids[j] in at:
                        tpl = at[ids[j]]
                        break
                if tpl is None:
                    raise ValueError(f"{f} event_gift_style: no row to copy for stage {s} gift {j + 1}")
                last += 1
                for col in range(1, sh.max_column + 1):
                    src, dst = sh.cell(tpl, col), sh.cell(last, col)
                    dst.value = g if col == 1 else src.value
                    dst._style = src._style
                at[g] = last
                added.append(g)
            self.log.setdefault(f, []).append(f"event_gift_style: {len(added)} row(s) added"
                                              + (f" ({added[0]}-{added[-1]})" if added else ", all present"))

    # ---- run
    def run(self, apply=False, backup_dir=None):
        self.plan()
        cond_skipped = False
        if self.skip_cond and [b["code"] for b in self.blockers] == ["thresholds"]:
            # pipeline use: gifts + styles now, the slot once thresholds are entered in the tab
            self.blockers, cond_skipped = [], True
            self.warnings.append(f"condition slot {self.letter} NOT updated (no thresholds known for the source): "
                                 f"set them in the Event Packs tab and run it for {self.target}")
        if not self.blockers:
            self.apply_gifts()
            if not cond_skipped:
                self.apply_condition()
            self.apply_styles()
        result = {
            "target": self.target, "event_id": self.ev["id"], "duration_days": self.duration,
            "start": str(self.ev["start"]), "end": str(self.ev["end"]),
            "mode": "refresh" if self.reopen else "clone", "source": self.source, "previous_event": self.prev,
            "letter": self.letter, "letter_from": self.from_letter, "stages": self.stages,
            "slot_owner_before": self.slot["owner"],
            "progress": self.progress, "days": self.days, "params_from": self.params_from, "ranges": self.ranges,
            "gift_ids": [min(self.new_ids), max(self.new_ids)] if getattr(self, "new_ids", None) else None,
            "blockers": self.blockers, "warnings": self.warnings, "books": self.log,
            "condition_changes": getattr(self, "cond_changes", []), "applied": False,
        }
        if apply:
            if self.blockers:
                raise ValueError("not applied: " + "; ".join(b["msg"] for b in self.blockers))
            locked = [f for f in BOOKS if not os.access(os.path.join(self.design, f), os.W_OK)]
            if locked:
                raise ValueError("read-only (svn:needs-lock, take a lock first): " + ", ".join(locked))
            backup_dir = backup_dir or os.path.join(tempfile.gettempdir(), "EventAutomator_backups",
                                                    f"event_packs_{dt.datetime.now():%Y%m%d_%H%M%S}")
            os.makedirs(backup_dir, exist_ok=True)
            for f in BOOKS:
                shutil.copy2(os.path.join(self.design, f), os.path.join(backup_dir, f))
            for f in BOOKS:
                self.bk.wb[f].save(os.path.join(self.design, f))
            result.update(applied=True, backup_dir=backup_dir,
                          next=["coder_convert.bat in this workspace (condition, store, ui_dec)"])
        return result


def info(design):
    branch_ids.set_active(design)
    bk = Book(design, writable=False)
    evs = sorted(bk.events.items(), key=lambda kv: kv[1]["start"] or dt.datetime.min)[-40:]
    return {
        "slots": {L: {"owner": s["owner"], "event_id": s["event_id"], "stages": s["stages"],
                      "params": [s["params"].get(i) for i in range(1, s["stages"] + 1)]}
                  for L, s in sorted(bk.slots.items())},
        "events": [{"name": n, "id": e["id"], "start": str(e["start"]), "end": str(e["end"]),
                    "letter": bk.blocks[n]["letter"] if n in bk.blocks else None,
                    "stages": bk.blocks[n]["stages"] if n in bk.blocks else None,
                    "gift_ids": [bk.blocks[n]["ids"][0], bk.blocks[n]["ids"][-1]] if n in bk.blocks else None}
                   for n, e in reversed(evs)],
    }


def _ints(s):
    return [int(x) for x in re.split(r"[,\s]+", s.strip()) if x] if s else None


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    branch_ids.set_logger(lambda m: print(m, file=sys.stderr))       # stdout is JSON
    a = sys.argv[1:]
    try:
        if len(a) >= 2 and a[0] == "info":
            out = info(a[1])
        elif len(a) >= 2 and a[0] == "run":
            flags = {"--apply"} & set(a)
            rest = [x for x in a[2:] if x not in flags]
            o = dict(zip(rest[::2], rest[1::2]))
            if "--target" not in o:
                raise ValueError("--target is required")
            out = Run(a[1], o["--target"], o.get("--source"), o.get("--letter"),
                      _ints(o.get("--progress")), _ints(o.get("--days")),
                      [r.strip() for r in o["--ranges"].split(";")] if o.get("--ranges") else None,
                      writable=True).run("--apply" in flags, o.get("--backup-dir"))
            if out.get("applied"):          # knock gift now exists: point the event's sale consts at it
                import event_sales
                out["sales"] = event_sales.repoint(a[1], o["--target"], backup_dir=out.get("backup_dir"))
        else:
            raise ValueError("usage: event_packs.py info <design> | run <design> --target EVT [...] [--apply]")
        print(json.dumps(out, ensure_ascii=False, default=str))
    except Exception as e:
        print(json.dumps({"error": f"{type(e).__name__}: {e}"}, ensure_ascii=False))
        sys.exit(1)


if __name__ == "__main__":
    main()
