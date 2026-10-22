"""既存リール(reel_15s_v2.mp4)右上のロゴを円形に切り抜いて透過PNGにする."""
import sys
from PIL import Image, ImageDraw

src, dst = sys.argv[1], sys.argv[2]
img = Image.open(src).convert("RGBA")
mask = Image.new("L", img.size, 0)
cx, cy, r = 140, 140, 124
ImageDraw.Draw(mask).ellipse((cx - r, cy - r, cx + r, cy + r), fill=255)
img.putalpha(mask)
img.crop((cx - r, cy - r, cx + r, cy + r)).save(dst)
