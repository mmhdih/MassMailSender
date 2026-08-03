"""تولید آیکون رنگی و مدرن اپلیکیشن (envelope با گرادیان آبی/بنفش) به فرم .ico در چند سایز."""

import os
from PIL import Image, ImageDraw, ImageFilter

OUT_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "app_icon.ico")
SIZES = [16, 32, 48, 128, 256]

GRAD_START = (10, 132, 255)    # #0A84FF - آبی اپل
GRAD_END = (94, 92, 230)       # #5E5CE6 - بنفش اپل
BADGE_COLOR = (52, 199, 89)    # #34C759 - سبز اپل (نشان ارسال)


def _lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def _rounded_mask(size, radius):
    mask = Image.new("L", (size, size), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=255)
    return mask


def draw_icon(size: int) -> Image.Image:
    scale = 4
    big = size * scale

    # پس‌زمینه گرادیان مورب
    bg = Image.new("RGB", (big, big), GRAD_START)
    px = bg.load()
    for y in range(big):
        for x in range(big):
            t = (x + y) / (2 * big)
            px[x, y] = _lerp(GRAD_START, GRAD_END, t)
    bg = bg.convert("RGBA")
    corner = big * 0.22
    mask = _rounded_mask(big, int(corner))
    canvas = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    canvas.paste(bg, (0, 0), mask)

    draw = ImageDraw.Draw(canvas)

    # سایه‌ی نرم زیر پاکت نامه
    shadow = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    shadow_draw = ImageDraw.Draw(shadow)
    env_pad = big * 0.20
    shadow_box = [env_pad, big * 0.32 + big * 0.03, big - env_pad, big - env_pad + big * 0.03]
    shadow_draw.rounded_rectangle(shadow_box, radius=big * 0.05, fill=(0, 0, 0, 90))
    shadow = shadow.filter(ImageFilter.GaussianBlur(big * 0.02))
    canvas = Image.alpha_composite(canvas, shadow)
    draw = ImageDraw.Draw(canvas)

    # بدنه‌ی پاکت نامه (سفید)
    env_box = [env_pad, big * 0.30, big - env_pad, big - env_pad]
    draw.rounded_rectangle(env_box, radius=big * 0.05, fill=(255, 255, 255, 255))

    left, top, right, bottom = env_box
    mid_x = (left + right) / 2
    mid_y = top + (bottom - top) * 0.42

    # لبه‌ی بالای پاکت (خط تا شده) با رنگ گرادیان
    draw.line([(left, top), (mid_x, mid_y)], fill=GRAD_START, width=max(2, int(big * 0.018)))
    draw.line([(right, top), (mid_x, mid_y)], fill=GRAD_END, width=max(2, int(big * 0.018)))

    # نشان کوچک «ارسال موفق» (تیک) گوشه‌ی پایین‌راست
    badge_r = big * 0.20
    badge_cx, badge_cy = right - badge_r * 0.35, bottom - badge_r * 0.35
    badge_box = [badge_cx - badge_r, badge_cy - badge_r, badge_cx + badge_r, badge_cy + badge_r]
    draw.ellipse(badge_box, fill=BADGE_COLOR, outline=(255, 255, 255, 255), width=max(2, int(big * 0.012)))

    check_w = max(3, int(big * 0.026))
    p1 = (badge_cx - badge_r * 0.42, badge_cy + badge_r * 0.02)
    p2 = (badge_cx - badge_r * 0.08, badge_cy + badge_r * 0.34)
    p3 = (badge_cx + badge_r * 0.46, badge_cy - badge_r * 0.32)
    draw.line([p1, p2, p3], fill=(255, 255, 255, 255), width=check_w, joint="curve")
    r = check_w / 2
    for cx, cy in (p1, p2, p3):
        draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(255, 255, 255, 255))

    return canvas.resize((size, size), Image.LANCZOS)


def main():
    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    base = draw_icon(256)
    base.save(OUT_PATH, format="ICO", sizes=[(s, s) for s in SIZES])
    print(f"Icon written to {OUT_PATH}")


if __name__ == "__main__":
    main()
