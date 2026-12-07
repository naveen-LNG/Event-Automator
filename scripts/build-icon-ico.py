"""Hand-placed 16/20/24/32 px frames for build/icon.ico; 48 px and up come from the 512 art."""
import os, sys
from PIL import Image
sys.stdout.reconfigure(encoding="utf-8")
B = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "build")

PAL = {".": (0, 0, 0, 0), "N": (14, 22, 56, 255), "G": (246, 196, 47, 255), "C": (251, 243, 223, 255)}

# Gears: C = card showing through, N = hole.
GEAR5 = ["CGCGC", "GGGGG", "GGNGG", "GGGGG", "CGCGC"]
GEAR7 = ["CGCGCGC", "GGGGGGG", "CGGGGGC", "GGGNGGG", "CGGGGGC", "GGGGGGG", "CGCGCGC"]
GEAR9 = ["CCCGGGCCC", "CGCGGGCGC", "CGGGGGGGC", "GGGGNGGGG", "GGGNNNGGG",
         "GGGGNGGGG", "CGGGGGGGC", "CGCGGGCGC", "CCCGGGCCC"]
GEAR11 = ["CCCCGGGCCCC", "CGGCGGGCGGC", "CGGGGGGGGGC", "CCGGGGGGGCC", "GGGGNNNGGGG", "GGGGNNNGGGG",
          "GGGGNNNGGGG", "CCGGGGGGGCC", "CGGGGGGGGGC", "CGGCGGGCGGC", "CCCCGGGCCCC"]
# Bolts: . = navy tile.
BOLT4 = ["...G", "..GG", ".GG.", "GGGG", ".GG.", "GG..", "G..."]
BOLT5 = ["...GG", "..GG.", ".GG..", "GGGGG", "..GG.", ".GG..", "GG...", "G...."]
BOLT6 = ["....GG", "...GG.", "..GG..", ".GGGGG", "GGGGG.", "..GG..", ".GG...", "GG....", "G....."]
BOLT7 = [".....GG", "....GG.", "...GG..", "..GG...", ".GGGGGG", "GGGGGG.", "...GG..",
         "..GG...", ".GG....", "GG.....", "G......"]

# size: (rim corner cut, card l,t,r,b inclusive, gear, gear x,y, bolt, bolt x,y)
SPEC = {
    16: (2, (2, 3, 8, 12), GEAR5, 3, 7, BOLT4, 10, 2),
    20: (2, (3, 4, 11, 16), GEAR7, 4, 9, BOLT4, 13, 3),
    24: (2, (3, 4, 13, 20), GEAR9, 4, 10, BOLT6, 15, 3),
    32: (3, (4, 5, 18, 27), GEAR11, 6, 14, BOLT7, 20, 4),
}


def grid(n):
    cut, (l, t, r, b), gear, gx, gy, bolt, bx, by = SPEC[n]
    g = [["N"] * n for _ in range(n)]
    for y in range(n):
        for x in range(n):
            d = min(x, n - 1 - x) + min(y, n - 1 - y)  # corner distance
            if d < cut:
                g[y][x] = "."
            elif d == cut or x in (0, n - 1) or y in (0, n - 1):
                g[y][x] = "G"
    for y in range(t, b + 1):
        for x in range(l, r + 1):
            if n >= 20 and (x, y) in ((l, t), (r, t), (l, b), (r, b)):
                continue  # rounded card corners
            g[y][x] = "C"
    for dy, row in enumerate(gear):
        for dx, c in enumerate(row):
            g[gy + dy][gx + dx] = c
    for dy, row in enumerate(bolt):
        for dx, c in enumerate(row):
            if c == "G":
                g[by + dy][bx + dx] = "G"
    rows = ["".join(r) for r in g]
    # Bolt must never touch the card, even diagonally.
    for y in range(n):
        for x in range(r + 1, n - 1):
            if rows[y][x] == "G" and x > 0 and y not in (0, n - 1):
                near = [rows[yy][xx] for yy in (y - 1, y, y + 1) for xx in (x - 1, x, x + 1)]
                assert "C" not in near, f"{n}px bolt touches card at {x},{y}"
    return rows


def frame(n):
    im = Image.new("RGBA", (n, n))
    im.putdata([PAL[c] for row in grid(n) for c in row])
    return im


if __name__ == "__main__":
    hand = {n: frame(n) for n in SPEC}
    big = Image.open(os.path.join(B, "icon@512.png")).convert("RGBA")
    sizes = [16, 20, 24, 32, 48, 64, 128, 256]
    frames = [hand[n] if n in hand else big.resize((n, n), Image.LANCZOS) for n in sizes]
    # Base must be the largest frame or Pillow drops every bigger size.
    frames[-1].save(os.path.join(B, "icon.ico"), sizes=[(n, n) for n in sizes], append_images=frames[:-1])

    # Read each hand frame back out of the .ico: it must be the grid, not a downscale.
    for n, f in hand.items():
        ico = Image.open(os.path.join(B, "icon.ico"))
        ico.size = (n, n)
        assert ico.convert("RGBA").tobytes() == f.tobytes(), f"{n} px frame in the .ico is not the hand-drawn one"
    print("ico sizes:", sorted(ico.info.get("sizes", [])), "| hand frames verified:", sorted(hand))
    if len(sys.argv) > 1:  # optional: write an 8x preview of the hand frames
        w = sum(n * 8 + 16 for n in hand) + 16
        sheet = Image.new("RGBA", (w, 32 * 8 + 32), (200, 200, 200, 255))
        x = 16
        for n, f in hand.items():
            sheet.alpha_composite(f.resize((n * 8, n * 8), Image.NEAREST), (x, 16))
            x += n * 8 + 16
        sheet.save(sys.argv[1])
