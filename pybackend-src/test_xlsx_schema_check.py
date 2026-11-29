import sys; sys.path.insert(0, r"C:\SkipBo\tools\EventAutomation\PythonBackend")
import xlsx_merge as xm, xlsx_schema_check as sc
def mk(headers, rows):
    rs, order = {}, []
    for r in rows:
        k=("K",str(r[0]),1); rs[k]={"row":0,"vals":dict(zip(headers,r))}; order.append(k)
    return xm.SheetData("s", headers, headers, 0, rs, order, 0)
base = mk(["Id","Old","Keep","Gone"], [(1,"a",5,9),(2,"b",6,9),(3,"c",7,9)])
src  = mk(["Id","New","Keep","Gift$LNFF2"], [(1,"a",5,111),(2,"b",6,None),(3,"c",7,None),(4,"d",8,None)])
tgt  = mk(["Id","Old","Keep","Gone","Extra"], [(1,"a",5,9,1),(2,"b",6,9,1),(3,"c",7,9,1)])
F = sc.check_sheet("x.xlsx","s",base,src,tgt,{}, {})
kinds = {f["kind"]:f for f in F}
for f in F: print(f["kind"], f["column"], "ASK" if f["ask"] else "", f["detail"])
assert "renamed-in-source" in kinds and kinds["renamed-in-source"]["ask"]
assert kinds["added-in-source"]["column"]=="Gift$LNFF2" and kinds["added-in-source"]["ask"]
assert kinds["removed-in-source"]["column"]=="Gone"
assert kinds["added-in-target"]["column"]=="Extra"
# target removed a column source changed
tgt2 = mk(["Id","Old","Keep"], [(1,"a",5),(2,"b",6),(3,"c",7)])
src2 = mk(["Id","Old","Keep","Gone"], [(1,"a",5,10),(2,"b",6,9),(3,"c",7,9)])
F2 = sc.check_sheet("x.xlsx","s",base,src2,tgt2,{}, {})
assert [f for f in F2 if f["kind"]=="removed-in-target" and f["ask"]], F2
print("OK")
# both sides added same column, different names
b3 = mk(["Id","A"], [(1,1),(2,2)])
s3 = mk(["Id","A","Drop EN"], [(1,1,500),(2,2,None),(3,3,7)])
t3 = mk(["Id","A","掉落CN"], [(1,1,500),(2,2,None)])
F3 = sc.check_sheet("x.xlsx","s",b3,s3,t3,{}, {})
assert [f["kind"] for f in F3]==["same-column-different-name"], F3
print("OK2")
