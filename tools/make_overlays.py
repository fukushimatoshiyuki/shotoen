"""Instagram紹介リール用のテロップPNG(1080x1920, 透過)を生成する."""
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont, ImageFilter

W, H = 1080, 1920
FONT = "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf"
PINK = (232, 72, 120)
NAVY = (30, 50, 90)
YELLOW = (255, 214, 0)
WHITE = (255, 255, 255)


def font(size):
    return ImageFont.truetype(FONT, size)


def text_w(d, s, f, stroke=0):
    l, t, r, b = d.textbbox((0, 0), s, font=f, stroke_width=stroke)
    return r - l, b - t


def centered(d, y, s, f, fill, stroke=0, stroke_fill=None):
    w, h = text_w(d, s, f, stroke)
    d.text(((W - w) / 2, y), s, font=f, fill=fill, stroke_width=stroke, stroke_fill=stroke_fill)
    return h


def label(img, y, s, size, fg, bg, pad=(36, 22), stroke=2):
    """角丸の帯つきテロップ."""
    d = ImageDraw.Draw(img)
    f = font(size)
    w, h = text_w(d, s, f, stroke)
    x0, y0 = (W - w) / 2 - pad[0], y - pad[1]
    x1, y1 = (W + w) / 2 + pad[0], y + h + pad[1] + 8
    shadow = Image.new("RGBA", img.size, (0, 0, 0, 0))
    ImageDraw.Draw(shadow).rounded_rectangle((x0 + 8, y0 + 10, x1 + 8, y1 + 10), 22, fill=(0, 0, 0, 110))
    img.alpha_composite(shadow.filter(ImageFilter.GaussianBlur(8)))
    d.rounded_rectangle((x0, y0, x1, y1), 22, fill=bg + (240,), outline=WHITE, width=5)
    centered(d, y, s, f, fg, stroke, fg)
    return y1


def sub(img, y, s, size=46, fill=WHITE):
    """白抜き(黒フチ)の小見出し."""
    d = ImageDraw.Draw(img)
    centered(d, y, s, font(size), fill, 6, (0, 0, 0))


def save(img, out, name):
    img.save(out / f"{name}.png")


def main(out):
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    new = lambda: Image.new("RGBA", (W, H), (0, 0, 0, 0))

    img = new()
    sub(img, 440, "＼ わんちゃんと泊まれる温泉宿 ／", 52, YELLOW)
    label(img, 550, "皆生温泉 松涛園", 104, WHITE, NAVY)
    save(img, out, "s1_open")

    img = new()
    sub(img, 440, "＼ わんちゃん専用 ／", 54, YELLOW)
    label(img, 540, "お風呂あります♪", 100, WHITE, PINK)
    save(img, out, "s2_bath")

    img = new()
    label(img, 480, "気持ちよすぎて…", 88, WHITE, PINK)
    sub(img, 650, "※もちろん温泉ではありません(笑)", 40)
    save(img, out, "s3_yawn")

    img = new()
    sub(img, 440, "そして ごはんは…", 60, YELLOW)
    label(img, 550, "バイキング!!", 120, WHITE, PINK)
    save(img, out, "s4_buffet")

    img = new()
    label(img, 440, "かに汁・唐揚げ・あさり酒蒸し", 62, NAVY, YELLOW)
    label(img, 600, "ぜんぶ食べ放題!?", 110, WHITE, PINK)
    save(img, out, "s5_menu")

    img = new()
    sub(img, 420, "わんちゃんと泊まれる温泉宿", 58, YELLOW)
    label(img, 530, "皆生温泉 松涛園", 112, WHITE, NAVY)
    sub(img, 730, "＼ ドッグラン・レストランも ／", 52)
    label(img, 1640, "ご予約・詳細はプロフィールから", 50, NAVY, WHITE, pad=(30, 18), stroke=1)
    save(img, out, "s6_end")


if __name__ == "__main__":
    main(sys.argv[1])
