"""Album card collection: dry run of copying the calculation workbook's output blocks.

The numbers workbook (common/designdoc/数值规划/…/Card collection system YYYYMM-N weeks-double field.xlsx)
ends in "configuration generation" blocks laid out exactly like the config sheets. After the
designer has tuned it and saved it in Excel, each block is copied 1:1 (cached values) into its sheet.
This compares block vs sheet and lists every cell that would change. It writes nothing.

Usage: card_collection_calc_copy.py <design_dir> <calc.xlsx>
Prints JSON: blocks[{target, calc_rows, sheet_rows, header_errors, diffs[], extra_rows}], diff_count.
"""
import json
import os
import sys

import openpyxl
from openpyxl.utils import column_index_from_string

# (calc sheet, header cell, target workbook, target sheet). Width = the target sheet's header width.
BLOCKS = [
    ("Collection card configuration g", "D3", "card_collection.xlsx", "抽卡_新旧"),
    ("Collection card configuration g", "AO3", "card_collection.xlsx", "抽卡_新旧_效率区间"),
    ("Collection card configuration g", "BL3", "difficulty_control.xlsx", "card_collection_active_level_v2"),
    ("Double field configuration gene", "A6", "card_collection.xlsx", "新卡卡包修正"),
    ("Double field configuration gene", "W6", "card_collection.xlsx", "卡包商店"),
]
# Sheet columns the calc must not overwrite: its product names are machine-translated
# ("2601Samsung new card holder"); the aliases come from card_collection_rename instead.
KEEP = {("card_collection.xlsx", "卡包商店"): {"商品列表"}}


def norm(v):
    """Compare as the convert sees it: 3.0 == '3', None == ''."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, float):
        return repr(round(v, 9))
    return str(v).strip()


def _suffix(h):
    h = str(h or "").split("\n")[0].strip()
    return h[h.index("$"):] if "$" in h else ""


def _cell(c):
    col = "".join(ch for ch in c if ch.isalpha())
    return int(c[len(col):]), column_index_from_string(col)


def read_block(ws, header_cell, width):
    r0, c0 = _cell(header_cell)
    header = [ws.cell(r0, c0 + i).value for i in range(width)]
    rows = []
    r = r0 + 1
    # Ends at a blank id, or at the shop's padding rows (id 0, open day -6) kept for longer cycles.
    while ws.cell(r, c0).value not in (None, "", 0):
        rows.append([ws.cell(r, c0 + i).value for i in range(width)])
        r += 1
    return header, rows


def read_sheet(path, sheet):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        it = wb[sheet].iter_rows(values_only=True)
        header = list(next(it))
        while header and header[-1] in (None, ""):
            header.pop()
        rows = [list(r[:len(header)]) for r in it if r and r[0] not in (None, "")]
        return header, rows
    finally:
        wb.close()


def owned_cols(xlsx, sheet, t_header, c_header):
    """0-based columns the calc owns: a blank calc header (抽卡_新旧 事件) or a KEEP column stays."""
    keep = KEEP.get((xlsx, sheet), set())
    return [j for j in range(len(t_header)) if c_header[j] not in (None, "")
            and str(t_header[j]).split("\n")[0].strip() not in keep]


def compare(design, calc_path):
    calc = openpyxl.load_workbook(calc_path, data_only=True)    # cached values, as saved by Excel
    out = []
    for calc_sheet, cell, xlsx, sheet in BLOCKS:
        t_header, t_rows = read_sheet(os.path.join(design, xlsx), sheet)
        width = len(t_header)
        c_header, c_rows = read_block(calc[calc_sheet], cell, width)
        # Columns are copied by position; the A/B variant suffixes ($CC302…) must line up.
        header_errors = [f"col {i + 1}: sheet '{_suffix(t)}' vs calc '{_suffix(c)}'"
                         for i, (t, c) in enumerate(zip(t_header, c_header)) if _suffix(t) != _suffix(c)]
        cols = owned_cols(xlsx, sheet, t_header, c_header)
        if c_rows and all(r[j] is None for r in c_rows for j in cols[1:]):
            raise ValueError(f"{calc_sheet}!{cell}: no cached values - open the calc workbook in Excel and save it")
        empty = sum(1 for r in c_rows for j in cols if r[j] is None)
        diffs = []
        for i, (t, c) in enumerate(zip(t_rows, c_rows)):
            for j in cols:
                if norm(t[j]) != norm(c[j]):
                    diffs.append({"row": i + 2, "id": norm(t[0]), "header": str(t_header[j]).split("\n")[0],
                                  "old": norm(t[j]), "new": norm(c[j])})
        out.append({"target": f"{xlsx}/{sheet}", "calc": f"{calc_sheet}!{cell}", "calc_rows": len(c_rows),
                    "sheet_rows": len(t_rows), "empty_calc_cells": empty, "header_errors": header_errors,
                    "kept_columns": [str(t_header[j]).split("\n")[0] for j in range(width) if j not in cols],
                    "extra_rows": len(c_rows) - len(t_rows), "diffs": diffs})
    return {"calc": calc_path, "diff_count": sum(len(b["diffs"]) for b in out), "blocks": out}


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 3:
        print("Error: usage card_collection_calc_copy.py <design_dir> <calc.xlsx>")
        sys.exit(1)
    try:
        print(json.dumps(compare(sys.argv[1], sys.argv[2]), ensure_ascii=False))
    except Exception as e:
        print(f"Python Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
