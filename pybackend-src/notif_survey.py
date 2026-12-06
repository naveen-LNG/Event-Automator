"""
notif_survey.py - pipeline steps 26 and 27: the launch push and the event survey.

  notification.xlsx!server_notification  one "<Event>上线" row: 新活动开放, on, start .. start+2 days,
                                         PUSH_NEW_ACTIVITY_<EVENT>(_TITLE) (step 14 clones those keys).
  social.xlsx!research                   one "<Event>问卷" row: on, event end-1 day .. +2 days,
                                         ID tail digit = previous +1, CreateTime cutoff = event start-14 days;
                                         earlier surveys still on but already over are switched off.
noti_scene / noti_content are never touched (user rule). Rules match the 2026-07..11 shipped rows.
"""
import datetime as dt
import os
import re
import stat

import openpyxl

import branch_ids
import event_pipeline as ep

NOTI_DAYS = 2           # push window
SURVEY_BEFORE_END = 1   # survey opens this many days before the event's last day
SURVEY_DAYS = 2
CUTOFF_DAYS = 14        # survey goes to players created this long before the event start
NEW_EVENT_TYPE = "新活动开放"


def parse_day(s):
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(s or "").strip())
    return dt.date(int(m[1]), int(m[2]), int(m[3])) if m else None


def fmt(day, like, time="00:00:00"):
    """Write a date the way the template cell does (the sheets use 2026/12/03 00:00:00)."""
    sep = "-" if "-" in str(like or "")[:10] else "/"
    return f"{day:%Y}{sep}{day:%m}{sep}{day:%d} {time}"


def same_type(template, value):
    """Keep a cell's type: research stores IDs and flags as text ('10130', 'TRUE')."""
    if isinstance(template, str):
        return ("TRUE" if value else "FALSE") if isinstance(value, bool) else str(value)
    return value


def names(evt):
    return evt, evt.lower(), evt.upper(), evt[0].upper() + evt[1:]


def swap(val, src, tgt):
    if not isinstance(val, str):
        return val
    for a, b in zip(names(src), names(tgt)):
        val = val.replace(a, b)
    return val


def last_row(ws):
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, 1).value not in (None, ""):
            return r
    return 1


def max_id(ws):
    return max([n for n in (branch_ids.to_int(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)) if n] or [0])


def open_sheet(design_dir, xlsx, sheet, log_dir, step_index):
    path = os.path.join(design_dir, xlsx)
    if not os.path.exists(path):
        ep.log(f"Error: {xlsx} not found at {path}")
        return None, None, None
    os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
    wb = openpyxl.load_workbook(path)
    if sheet not in wb.sheetnames:
        ep.log(f"Error: {xlsx} has no sheet {sheet}")
        return None, None, None
    ep.record_file_backup(log_dir, step_index, path)
    return path, wb, wb[sheet]


def find_alias_row(ws, c_alias, evt, extra=None):
    hits = [r for r in range(2, ws.max_row + 1)
            if evt.lower() in str(ws.cell(r, c_alias).value or "").lower() and (extra is None or extra(r))]
    return hits[-1] if hits else None


def write_row(ws, src_r, dst_r, values):
    for c in range(1, ws.max_column + 1):
        s, d = ws.cell(src_r, c), ws.cell(dst_r, c)
        d.value = values.get(c, s.value)
        ep.copy_cell_format(s, d)


def add_server_notification(design_dir, src, tgt, start, log_dir, step_index):
    path, wb, ws = open_sheet(design_dir, "notification.xlsx", "server_notification", log_dir, step_index)
    if not ws:
        return False
    if ep.check_and_handle_existing(ws, "server_notification", tgt)[0]:
        wb.save(path)
        return True
    c = dict(zip(("id", "alias", "type", "on", "start", "end", "title", "body"),
                 ep.header_cols(ws, "推送ID", "Alias", "推送类型", "开关", "开始时间", "结束时间", "标题", "内容").values()))
    is_launch = lambda r: str(ws.cell(r, c["type"]).value or "").strip() == NEW_EVENT_TYPE
    tpl = find_alias_row(ws, c["alias"], src, is_launch)
    from_src = tpl is not None
    if not from_src:
        tpl = next((r for r in range(last_row(ws), 1, -1) if is_launch(r)), None)
        if not tpl:
            ep.log("server_notification: no 新活动开放 row to copy from")
            return False
    _, _, up, pascal = names(tgt)
    new_id = branch_ids.bump(max_id(ws) + 1, "notification.xlsx", ws.title, 1, branch_ids.header_of(ws, 1),
                             what="server_notification ID")
    like = ws.cell(tpl, c["start"]).value
    vals = {
        c["id"]: same_type(ws.cell(tpl, c["id"]).value, new_id),
        c["alias"]: swap(ws.cell(tpl, c["alias"]).value, src, tgt) if from_src else f"{pascal}上线",
        c["on"]: same_type(ws.cell(tpl, c["on"]).value, True),
        c["start"]: fmt(start, like),
        c["end"]: fmt(start + dt.timedelta(days=NOTI_DAYS), like),
        c["title"]: f"PUSH_NEW_ACTIVITY_{up}_TITLE",
        c["body"]: f"PUSH_NEW_ACTIVITY_{up}",
    }
    row = last_row(ws) + 1
    write_row(ws, tpl, row, vals)
    wb.save(path)
    ep.log(f"server_notification: added {new_id} '{vals[c['alias']]}' {vals[c['start']]} .. {vals[c['end']]} "
           f"(copied from row {tpl}{'' if from_src else ', the latest launch push: no ' + src + ' row'}). "
           f"Keys {vals[c['title']]} / {vals[c['body']]} come from step 14 (localize_server): rewrite their text.")
    missing = missing_loc_keys(design_dir, [vals[c["title"]], vals[c["body"]]])
    if missing:   # 标题/内容 are not declared refs, so neither convert nor Lint would catch this
        ep.log(f"WARNING server_notification: {', '.join(missing)} not in localization.xlsx!localize_server yet - "
               f"run step 14 or add them, or the push shows the raw key.")
    return True


def missing_loc_keys(design_dir, keys):
    try:
        wb = openpyxl.load_workbook(os.path.join(design_dir, "localization.xlsx"), read_only=True)
        have = {str(r[0]).strip() for r in wb["localize_server"].iter_rows(min_col=1, max_col=1, values_only=True) if r[0]}
        wb.close()
    except Exception:
        return []
    return [k for k in keys if k not in have]


def add_research(design_dir, src, tgt, start, end, log_dir, step_index):
    path, wb, ws = open_sheet(design_dir, "social.xlsx", "research", log_dir, step_index)
    if not ws:
        return False
    if ep.check_and_handle_existing(ws, "research", tgt)[0]:
        wb.save(path)
        return True
    c = dict(zip(("id", "alias", "on", "start", "end", "tail", "formula"),
                 ep.header_cols(ws, "问卷ID", "Alias", "开启标志", "生效时间", "失效时间", "玩家ID尾号", "匹配公式").values()))
    latest = max(range(2, last_row(ws) + 1), key=lambda r: branch_ids.to_int(ws.cell(r, 1).value) or 0)
    tpl = find_alias_row(ws, c["alias"], src) or latest
    _, _, _, pascal = names(tgt)
    open_day = end - dt.timedelta(days=SURVEY_BEFORE_END)
    like = ws.cell(tpl, c["start"]).value
    tail = re.findall(r"\d", str(ws.cell(latest, c["tail"]).value or ""))
    cutoff = start - dt.timedelta(days=CUTOFF_DAYS)
    formula = re.sub(r"\d{4}-\d{2}-\d{2}", f"{cutoff:%Y-%m-%d}", str(ws.cell(tpl, c["formula"]).value or ""), count=1)
    new_id = branch_ids.bump(max_id(ws) + 1, "social.xlsx", ws.title, 1, branch_ids.header_of(ws, 1), what="research ID")
    vals = {
        c["id"]: same_type(ws.cell(tpl, c["id"]).value, new_id),
        c["alias"]: f"{pascal}问卷",
        c["on"]: same_type(ws.cell(tpl, c["on"]).value, True),
        c["start"]: fmt(open_day, like),
        c["end"]: fmt(open_day + dt.timedelta(days=SURVEY_DAYS), like),
        c["tail"]: str((int(tail[-1]) + 1) % 10) if tail else ws.cell(tpl, c["tail"]).value,
        c["formula"]: formula or None,
    }
    # earlier surveys left on but already over: the team switched those off by hand
    off = []
    for r in range(2, last_row(ws) + 1):
        flag = ws.cell(r, c["on"]).value
        if (flag is True or str(flag).strip().upper() == "TRUE") and (parse_day(ws.cell(r, c["end"]).value) or open_day) < open_day:
            ws.cell(r, c["on"]).value = same_type(flag, False)
            off.append(str(ws.cell(r, c["alias"]).value))
    row = last_row(ws) + 1
    write_row(ws, tpl, row, vals)
    wb.save(path)
    ep.log(f"research: added {new_id} '{vals[c['alias']]}' {vals[c['start']]} .. {vals[c['end']]}, ID tail {vals[c['tail']]}, "
           f"cutoff {cutoff:%Y-%m-%d} (copied from row {tpl}). Survey links/languages are copied: check them.")
    if off:
        ep.log(f"research: switched off finished surveys still on: {', '.join(off)}")
    return True


def run(proj_root, workspace, src, tgt, log_dir, step_index):
    extra = ep.load_extra_args(log_dir)
    start, end = parse_day(extra.get("start_time")), parse_day(extra.get("end_time"))
    if not start or not end:
        ep.log("Set the start date and duration first: these rows are dated from the event's start and end.")
        return False
    design_dir = os.path.join(proj_root, "design", "DesignData", workspace, "design")
    if step_index == 25:
        return add_server_notification(design_dir, src, tgt, start, log_dir, step_index)
    return add_research(design_dir, src, tgt, start, end, log_dir, step_index)
