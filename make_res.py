#!/usr/bin/env python3
"""Write ccdesk32.res, which VB6 links into the EXE (ResFile32 in the .vbp):
  - RT_MANIFEST 1: ccdesk32.manifest (visual styles, DPI awareness, ...)
  - icon group "APPICON": ccdesk32.svg (the Linux ccdesk icon) as
      32-bit images with alpha (XP and later), 256-colour images (Windows 2000)
      and a 256x256 PNG (Vista and later).
    A named group sorts before VB6's own numbered icon, so Explorer shows ours.
Needs rsvg-convert and Pillow."""
import io, struct, subprocess
from pathlib import Path
from PIL import Image

HERE = Path(__file__).resolve().parent
RT_ICON, RT_GROUP_ICON, RT_MANIFEST = 3, 14, 24

def ident(v) -> bytes:
    if isinstance(v, int):
        return struct.pack('<HH', 0xFFFF, v)
    b = v.upper().encode('utf-16-le') + b'\0\0'
    return b + b'\0' * (-len(b) % 4)

def entry(rtype, name, data: bytes, lang=0x0409, flags=0x1030) -> bytes:
    header = ident(rtype) + ident(name)
    header += b'\0' * (-len(header) % 4)
    header += struct.pack('<IHHII', 0, flags, lang, 0, 0)
    out = struct.pack('<II', len(data), 8 + len(header)) + header + data
    return out + b'\0' * (-len(out) % 4)

def render(size: int) -> Image.Image:
    png = subprocess.run(['rsvg-convert', '-w', str(size), '-h', str(size), str(HERE / 'ccdesk32.svg')],
                         check=True, capture_output=True).stdout
    return Image.open(io.BytesIO(png)).convert('RGBA')

def and_mask(im: Image.Image) -> bytes:
    w, h = im.size
    stride = ((w + 31) // 32) * 4
    rows = []
    for y in range(h - 1, -1, -1):                      # bottom-up
        row = bytearray(stride)
        for x in range(w):
            if im.getpixel((x, y))[3] < 128:
                row[x // 8] |= 0x80 >> (x % 8)
        rows.append(bytes(row))
    return b''.join(rows)

def dib32(im: Image.Image) -> bytes:
    w, h = im.size
    hdr = struct.pack('<IiiHHIIiiII', 40, w, h * 2, 1, 32, 0, 0, 0, 0, 0, 0)
    px = b''.join(bytes((b, g, r, a)) for y in range(h - 1, -1, -1)
                  for (r, g, b, a) in (im.getpixel((x, y)) for x in range(w)))
    return hdr + px + and_mask(im)

def dib8(im: Image.Image) -> bytes:
    w, h = im.size
    q = im.convert('RGB').quantize(colors=256, method=Image.Quantize.MEDIANCUT)
    pal = (q.getpalette() or [])[:768]
    pal += [0] * (768 - len(pal))
    hdr = struct.pack('<IiiHHIIiiII', 40, w, h * 2, 1, 8, 0, 0, 0, 0, 256, 0)
    palette = b''.join(bytes((pal[i + 2], pal[i + 1], pal[i], 0)) for i in range(0, 768, 3))
    stride = (w + 3) & ~3
    rows = []
    for y in range(h - 1, -1, -1):
        row = bytes(q.getpixel((x, y)) for x in range(w))
        rows.append(row + b'\0' * (stride - w))
    return hdr + palette + b''.join(rows) + and_mask(im)

# (data, width, colours, bitcount)
images = []
for s in (16, 24, 32, 48):
    images.append((dib32(render(s)), s, 0, 32))
for s in (16, 32, 48):
    images.append((dib8(render(s)), s, 0, 8))
buf = io.BytesIO(); render(256).save(buf, 'PNG')
images.append((buf.getvalue(), 256, 0, 32))

res = struct.pack('<II', 0, 32) + struct.pack('<HHHH', 0xFFFF, 0, 0xFFFF, 0) + b'\0' * 16  # empty first entry
group = struct.pack('<HHH', 0, 1, len(images))
for i, (data, size, colours, bits) in enumerate(images):
    rid = 101 + i
    res += entry(RT_ICON, rid, data, flags=0x1010)
    dim = 0 if size >= 256 else size
    group += struct.pack('<BBBBHHIH', dim, dim, colours, 0, 1, bits, len(data), rid)
res += entry(RT_GROUP_ICON, 'APPICON', group)

manifest = (HERE / 'ccdesk32.manifest').read_bytes().rstrip() + b'\r\n'
# VB6 pads resources with NUL bytes when it links them, and Windows XP's manifest
# parser rejects NULs after </assembly> ("syntax error" on the line after the last).
# Pad with spaces ourselves (legal trailing whitespace) so there is nothing to add.
manifest += b' ' * (-len(manifest) % 16)
res += entry(RT_MANIFEST, 1, manifest)

(HERE / 'ccdesk32.res').write_bytes(res)
print(f'ccdesk32.res: {len(res)} bytes, {len(images)} icon images')
