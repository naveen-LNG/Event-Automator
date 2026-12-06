"""Self-test for convert_runner's log parser and asset scan. Samples are real converter output (trunk WS3, 2026-12-06)."""
import json, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import convert_runner as c

DUP = "Excel:  drop_draw.xlsx Sheet:  奖池  line  3  key duplicate [ 1 ]! row data [1 500金币 102 100          ]"
REF = ("check ref error ->   Excel:  pop_ups.xlsx Sheet:  pop_ups_main column: 弹窗 value:999999  not exist in  "
       "pop_ups_panel.json map[1:true 10:true] map[ATT:4 Bingo:14]")
ASSET = (r"C:\x\WorkSpcae3\lua53.exe: PostConvert/Lua/post_check.lua:7: not found asset:descriptor/app_client_new/"
         "../../../../../develop/client/Skipbo/Assets/ResourcesAb/Events/Blocks2612/Icon/Building1 in json file:key_asset")
MODULE = (r"C:\x\WorkSpcae3\lua53.exe: PostConvert/Lua/lua_converter.lua:70: module 'convert/default_map' not found:")
RACE = "fatal error: concurrent map read and map write"
OTHER = "Excel:  item.xlsx Sheet:  道具  line  12  some new complaint"


def main():
    tmp = tempfile.mkdtemp()
    ws = os.path.join(tmp, "design", "DesignData", "WS")
    os.makedirs(os.path.join(ws, "convert", "RawJson"))
    log = "\n".join(["noise", DUP, "stack traceback:", REF, ASSET, MODULE, RACE, OTHER])
    got = {e["kind"]: e for e in c.parse_errors(log, ws)}
    assert got["dup-key"]["key"] == "1" and got["dup-key"]["where"] == "drop_draw.xlsx!奖池 row 3", got["dup-key"]
    r = got["bad-ref"]
    assert (r["value"], r["target"], r["where"]) == ("999999", "pop_ups_panel.json", "pop_ups.xlsx!pop_ups_main column 弹窗"), r
    assert got["missing-asset"]["value"] == "Assets/ResourcesAb/Events/Blocks2612/Icon/Building1", got["missing-asset"]
    assert "default_map" in got["lua"]["raw"]          # an unmatched lua error still shows
    assert "go-race" in got and got["data"]["where"] == "item.xlsx!道具 row 12", got
    assert sum(e["kind"] == "lua" for e in c.parse_errors(log, ws)) == 1   # the asset line is not repeated as `lua`

    # asset scan lists every missing path, not only post_check's first
    client = os.path.join(tmp, "develop", "client", "Skipbo", "Assets", "A")
    os.makedirs(client)
    open(os.path.join(client, "ok.png"), "w").close()
    raw = os.path.join(ws, "convert", "RawJson")
    json.dump([{"id": "EMPTY"}, {"id": "OK", "assetPath": "Assets/A/ok.png"}, {"id": "GONE", "assetPath": "Assets/A/gone.png"}],
              open(os.path.join(raw, "key_asset.json"), "w"))
    json.dump([{"id": 7, "resPath": "Assets/A/gone.mp3"}], open(os.path.join(raw, "audio.json"), "w"))
    miss = c.missing_assets(ws)
    assert [(m["key"], m["value"]) for m in miss] == [("GONE", "Assets/A/gone.png"), ("7", "Assets/A/gone.mp3")], miss
    print("test_convert_runner: OK")


if __name__ == "__main__":
    main()
