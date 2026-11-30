"""Genera app/icon.ico (un libro abierto sobre fondo azul). Solo stdlib."""
import os
import struct
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))


def png(size):
    S = size
    bg, page, line, spine = (42, 120, 214, 255), (252, 250, 244, 255), (150, 170, 200, 255), (20, 70, 140, 255)
    px = [[(0, 0, 0, 0)] * S for _ in range(S)]
    r = S * 0.2
    for y in range(S):
        for x in range(S):
            dx = max(r - x, x - (S - 1 - r), 0)
            dy = max(r - y, y - (S - 1 - r), 0)
            if dx * dx + dy * dy <= r * r:
                px[y][x] = bg
    top, bot = int(S * 0.26), int(S * 0.76)
    left, right, mid = int(S * 0.14), int(S * 0.86), S // 2
    for y in range(top, bot):
        sag = int(S * 0.05 * (1 - abs((y - top) / (bot - top) - 0.0)))  # pages a bit higher at the outside
        for x in range(left, right):
            d = abs(x - mid) / (mid - left)
            yy = y - int(S * 0.04 * d)
            if top - int(S * 0.04) <= yy < bot:
                px[y][x] = page
        for k in range(1, 4):
            ly = top + int((bot - top) * k / 4.5) + int(S * 0.03)
            if y == ly:
                for x in list(range(left + S // 14, mid - S // 14)) + list(range(mid + S // 14, right - S // 14)):
                    px[y][x] = line
    for y in range(top - int(S * 0.02), bot + int(S * 0.02)):
        for x in range(mid - max(1, S // 64), mid + max(1, S // 64) + 1):
            px[y][x] = spine
    raw = b"".join(b"\x00" + b"".join(bytes(p) for p in row) for row in px)

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", S, S, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


cache = {}


def img(s):
    if s not in cache:
        cache[s] = png(s)
    return cache[s]


# Windows: icon.ico
sizes = [16, 32, 48, 64, 256]
out = struct.pack("<HHH", 0, 1, len(sizes))
offset = 6 + 16 * len(sizes)
for s in sizes:
    out += struct.pack("<BBBBHHII", s % 256, s % 256, 0, 0, 1, 32, len(img(s)), offset)
    offset += len(img(s))
with open(os.path.join(HERE, "icon.ico"), "wb") as f:
    f.write(out + b"".join(img(s) for s in sizes))

# macOS: icon.icns (PNG entries)
entries = b"".join(t + struct.pack(">I", 8 + len(img(s))) + img(s)
                   for t, s in ((b"ic07", 128), (b"ic08", 256), (b"ic09", 512)))
with open(os.path.join(HERE, "icon.icns"), "wb") as f:
    f.write(b"icns" + struct.pack(">I", 8 + len(entries)) + entries)

# Linux: icon.png
with open(os.path.join(HERE, "icon.png"), "wb") as f:
    f.write(img(256))
print("icon.ico, icon.icns e icon.png creados")
