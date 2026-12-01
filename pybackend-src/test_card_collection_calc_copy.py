"""Self-check for card_collection_calc_copy on a tiny calc + design folder."""
import os
import shutil
import tempfile

import openpyxl

import card_collection_calc_copy as ccc

SHOP = ("Double field configuration gene", "W6", "card_collection.xlsx", "卡包商店")


def _design(d):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "卡包商店"
    ws.append(["ID", "开启天数", "商品列表", "价格列表", "限购数量列表", "备注"])
    ws.append(["1", "1", "2611三星新卡卡包", "30", "2", "note"])
    ws.append(["2", "8", "2611三星新卡卡包", "30", "2", "note"])
    wb.save(os.path.join(d, "card_collection.xlsx"))


def _calc(path, limits):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHOP[0]
    for i, h in enumerate(["ID", "Open days", "Product list", "Price list", "Purchase limit quantity list"]):
        ws.cell(6, 23 + i, h)                                   # W6.., no header over 备注
    for k, (day, lim) in enumerate([(1, limits[0]), (8, limits[1]), (-6, None)]):
        ws.cell(7 + k, 23, k + 1 if day > 0 else 0)             # padding row: id 0
        ws.cell(7 + k, 24, day)
        ws.cell(7 + k, 25, "2601Samsung new card holder")
        ws.cell(7 + k, 26, "30")
        ws.cell(7 + k, 27, lim)
    wb.save(path)


def test_copy():
    d = tempfile.mkdtemp()
    saved = ccc.BLOCKS
    ccc.BLOCKS = [SHOP]
    try:
        _design(d)
        calc = os.path.join(d, "calc.xlsx")
        _calc(calc, ["2", "5"])
        r = ccc.compare(d, calc)
        b = r["blocks"][0]
        assert b["calc_rows"] == 2 and b["extra_rows"] == 0, b          # padding row dropped
        assert set(b["kept_columns"]) == {"商品列表", "备注"}, b["kept_columns"]
        assert [(x["id"], x["header"], x["old"], x["new"]) for x in b["diffs"]] == [("2", "限购数量列表", "2", "5")], b
        _calc(calc, [None, None])                                       # formulas never cached
        wb = openpyxl.load_workbook(calc)
        for row in wb.active.iter_rows(min_row=7, max_row=9, min_col=24, max_col=27):
            for c in row:
                c.value = None
        wb.save(calc)
        try:
            ccc.compare(d, calc)
            raise AssertionError("expected the no-cache guard")
        except ValueError as e:
            assert "cached values" in str(e)
    finally:
        ccc.BLOCKS = saved
        shutil.rmtree(d)


if __name__ == "__main__":
    test_copy()
    print("ok")
