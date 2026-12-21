"""Synthetic scanned PDF for the demo's OCR beta: 3 image-only A4 pages (200 dpi, JPEG), each with one
ruled table, slightly rotated, with salt noise and blur. Writes scanned-3p.pdf and scanned-3p.truth.json
next to this file. Needs Pillow and a Korean font (macOS: Apple SD Gothic Neo).

    python demo/examples/make_scanned.py
"""
import json
import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = Path(__file__).resolve().parent
FONT = ImageFont.truetype("/System/Library/Fonts/AppleSDGothicNeo.ttc", 30)
W, H = 1654, 2339

PAGES = [
    ("요약 손익계산서 (단위: 천원)", [150, 560, 880, 1200, 1500], 0.6, [
        ["계정과목", "2024년", "2025년", "증감"],
        ["매출액", "1,234,500", "1,456,200", "221,700"],
        ["매출원가", "845,300", "962,100", "116,800"],
        ["매출총이익", "389,200", "494,100", "104,900"],
        ["판매비와관리비", "210,400", "233,900", "23,500"],
        ["영업이익", "178,800", "260,200", "81,400"],
        ["법인세비용", "35,760", "52,040", "16,280"],
        ["당기순이익", "143,040", "208,160", "65,120"],
    ]),
    ("지점별 월 매출 (단위: 원)", [150, 470, 790, 1110, 1430], -0.8, [
        ["지점", "10월", "11월", "12월"],
        ["강남", "8,420,000", "9,105,000", "11,230,000"],
        ["홍대", "6,215,500", "6,480,000", "7,902,300"],
        ["판교", "4,980,000", "5,312,700", "6,045,000"],
        ["부산", "3,760,400", "3,915,000", "4,288,800"],
        ["대구", "2,904,000", "3,118,600", "3,377,000"],
        ["합계", "26,279,900", "27,931,300", "32,843,100"],
    ]),
    ("부서별 예산 집행 (단위: 천원)", [150, 520, 820, 1120, 1420], 1.1, [
        ["부서", "예산", "집행", "잔액"],
        ["영업부", "120,000", "98,450", "21,550"],
        ["개발부", "250,000", "263,800", "-13,800"],
        ["인사부", "45,000", "41,275", "3,725"],
        ["총무부", "60,000", "57,930", "2,070"],
        ["마케팅부", "90,000", "88,100", "1,900"],
    ]),
]


def page(title, xs, angle, rows, rnd):
    img = Image.new("L", (W, H), 255)
    d = ImageDraw.Draw(img)
    d.text((xs[0], 150), title, font=FONT, fill=0)
    y0, rh = 260, 70
    for i, row in enumerate(rows):
        for j, t in enumerate(row):
            tw = d.textlength(t, font=FONT)
            x = xs[j] + 15 if j == 0 else xs[j + 1] - 15 - tw
            d.text((x, y0 + i * rh + 18), t, font=FONT, fill=0)
    for i in range(len(rows) + 1):
        d.line([(xs[0], y0 + i * rh), (xs[-1], y0 + i * rh)], fill=0, width=3)
    for x in xs:
        d.line([(x, y0), (x, y0 + len(rows) * rh)], fill=0, width=3)
    img = img.rotate(angle, resample=Image.Resampling.BICUBIC, fillcolor=255)
    for _ in range(25000):
        img.putpixel((rnd.randrange(W), rnd.randrange(H)), rnd.choice([120, 180, 200]))
    return img.filter(ImageFilter.GaussianBlur(0.6))


if __name__ == "__main__":
    rnd = random.Random(7)
    imgs = [page(*p, rnd) for p in PAGES]
    imgs[0].save(HERE / "scanned-3p.pdf", save_all=True, append_images=imgs[1:], resolution=200, quality=85)
    json.dump([p[3] for p in PAGES], open(HERE / "scanned-3p.truth.json", "w"), ensure_ascii=False)
    print("wrote", HERE / "scanned-3p.pdf")
