"""تولید آیکون اپلیکیشن (envelope) به فرم .ico در چند سایز، برای استفاده در پنجره برنامه و فایل exe."""

import os
from PIL import Image, ImageDraw

OUT_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "app_icon.ico")
SIZES = [16, 32, 48, 128, 256]


def draw_envelope(size: int) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    pad = size * 0.08
    corner = size * 0.22

    bg_box = [pad, pad, size - pad, size - pad]
    draw.rounded_rectangle(bg_box, radius=corner, fill=(0, 122, 255, 255))

    env_pad = size * 0.24
    env_box = [env_pad, size * 0.34, size - env_pad, size - env_pad]
    draw.rounded_rectangle(env_box, radius=size * 0.04, fill=(255, 255, 255, 255))

    left, top, right, bottom = env_box
    mid_x = (left + right) / 2
    mid_y = top + (bottom - top) * 0.55
    draw.line([(left, top), (mid_x, mid_y)], fill=(0, 122, 255, 255), width=max(1, int(size * 0.03)))
    draw.line([(right, top), (mid_x, mid_y)], fill=(0, 122, 255, 255), width=max(1, int(size * 0.03)))

    return img


def main():
    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    base = draw_envelope(256)
    base.save(OUT_PATH, format="ICO", sizes=[(s, s) for s in SIZES])
    print(f"Icon written to {OUT_PATH}")


if __name__ == "__main__":
    main()
