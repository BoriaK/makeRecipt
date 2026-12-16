"""Generate assets/app.ico (a simple receipt icon). Run: python make_icon.py"""

import os
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'assets', 'app.ico')
S = 1024  # draw large, then downscale for smooth edges


def build() -> Image.Image:
    img = Image.new('RGBA', (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    d.rounded_rectangle((0, 0, S - 1, S - 1), radius=S // 5, fill='#2e7d32')

    left, right, top, bottom = 250, 774, 150, 874
    tooth = 524 // 8
    points = [(left, top), (right, top), (right, bottom)]
    for i in range(8):
        x = right - i * tooth
        points += [(x - tooth // 2, bottom - 50), (x - tooth, bottom)]
    points.append((left, top))
    d.polygon(points, fill='#ffffff')

    d.rectangle((left, top, right, top + 120), fill='#1b5e20')
    for i, w in enumerate((380, 380, 380, 240)):
        y = top + 200 + i * 105
        d.rounded_rectangle((left + 70, y, left + 70 + w, y + 40), radius=20, fill='#9e9e9e')
    d.rounded_rectangle((left + 70, top + 640, right - 70, top + 680), radius=20, fill='#2e7d32')
    return img


if __name__ == '__main__':
    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    build().save(OUT, format='ICO', sizes=sizes)
    print('Saved', OUT)
