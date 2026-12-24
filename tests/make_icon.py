# -*- coding: utf-8 -*-
"""앱 아이콘 생성: 파란 둥근 사각형 + '한' 글자 + 배치 화살표 느낌의 겹친 문서."""
import os

from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ICO = os.path.join(ROOT, "app.ico")

SIZE = 256
BLUE = (37, 99, 235, 255)
LIGHT = (219, 234, 254, 255)
WHITE = (255, 255, 255, 255)


def make_base():
    img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([8, 8, SIZE - 8, SIZE - 8], radius=48, fill=BLUE)
    # 겹친 문서 두 장 (배치 처리 상징)
    d.rounded_rectangle([64, 76, 158, 196], radius=10, fill=LIGHT)
    d.rounded_rectangle([84, 56, 178, 176], radius=10, fill=WHITE)
    # 문서 안 글줄
    for y in (84, 104, 124, 144):
        d.rounded_rectangle([98, y, 164, y + 8], radius=4, fill=(147, 197, 253, 255))
    # '한' 글자 배지
    d.ellipse([148, 140, 224, 216], fill=(30, 64, 175, 255))
    try:
        font = ImageFont.truetype(r"C:\Windows\Fonts\malgunbd.ttf", 44)
    except OSError:
        font = ImageFont.truetype(r"C:\Windows\Fonts\malgun.ttf", 44)
    d.text((186, 176), "한", font=font, fill=WHITE, anchor="mm")
    return img


def main():
    base = make_base()
    base.save(ICO, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print("icon:", ICO, os.path.getsize(ICO), "bytes")


if __name__ == "__main__":
    main()
