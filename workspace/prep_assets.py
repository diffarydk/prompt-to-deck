"""Prepare final presentation image assets from official Telkom University sources."""

from pathlib import Path

from PIL import Image, ImageEnhance

ASSETS = Path(__file__).resolve().parent / "assets"
OUT = Path(__file__).resolve().parent / "final_assets"
OUT.mkdir(parents=True, exist_ok=True)

INK = (10, 19, 34)


def tint(img, color=INK, strength=0.18):
    """Multiply the image toward a deep navy for tonal cohesion."""
    overlay = Image.new("RGB", img.size, color)
    return Image.blend(img, overlay, strength)


def vertical_gradient_alpha(size, stops):
    """stops = [(position 0..1, alpha 0..1), ...] -> L mode alpha mask."""
    w, h = size
    mask = Image.new("L", (1, h))
    for y in range(h):
        pos = y / max(h - 1, 1)
        alpha = stops[-1][1]
        for index in range(len(stops) - 1):
            p0, a0 = stops[index]
            p1, a1 = stops[index + 1]
            if p0 <= pos <= p1:
                ratio = (pos - p0) / (p1 - p0) if p1 > p0 else 0
                alpha = a0 + (a1 - a0) * ratio
                break
        mask.putpixel((0, y), int(max(0, min(1, alpha)) * 255))
    return mask.resize((w, h))


def cinematic(src, box, out_name, size=None, stops=None, contrast=1.06,
              saturation=0.88, tint_strength=0.16):
    img = Image.open(src).convert("RGB").crop(box)
    if size:
        img = img.resize(size, Image.LANCZOS)
    img = ImageEnhance.Contrast(img).enhance(contrast)
    img = ImageEnhance.Color(img).enhance(saturation)
    img = tint(img, INK, tint_strength)

    if stops:
        mask = vertical_gradient_alpha(img.size, stops)
        navy = Image.new("RGB", img.size, INK)
        img = Image.composite(navy, img, mask)

    img.save(OUT / out_name, quality=93)
    print(out_name, img.size)


# ---------------------------------------------------------------- slide 1 hero
cinematic(
    ASSETS / "campus_hero.jpg",
    (0, 60, 2048, 660),
    "s1_hero.jpg",
    stops=[(0.0, 0.42), (0.35, 0.10), (0.72, 0.20), (1.0, 0.92)],
    contrast=1.10,
    saturation=0.80,
    tint_strength=0.20,
)

# ------------------------------------------------------------- slide 2 campus
cinematic(
    ASSETS / "dorm.jpg",
    (120, 180, 1960, 1330),
    "s2_main.jpg",
    contrast=1.08,
    saturation=0.92,
    tint_strength=0.10,
)

cinematic(
    ASSETS / "social_room.png",
    (300, 40, 1750, 700),
    "s2_pendopo.jpg",
    contrast=1.06,
    saturation=0.95,
    tint_strength=0.08,
)

cinematic(
    ASSETS / "cafetaria.png",
    (0, 0, 2048, 1161),
    "s2_social.jpg",
    contrast=1.05,
    saturation=0.95,
    tint_strength=0.08,
)

# --------------------------------------------------------------- slide 3 FTE
cinematic(
    ASSETS / "fte_about.jpg",
    (88, 232, 452, 450),
    "s3_fte_building.jpg",
    size=(1092, 654),
    contrast=1.05,
    saturation=0.95,
    tint_strength=0.06,
)

# ------------------------------------------------------- slide 5 applications
cinematic(
    ASSETS / "app_iot.jpg",
    (200, 100, 1441, 1080),
    "s5_iot.jpg",
    contrast=1.08,
    saturation=0.95,
    tint_strength=0.10,
)

cinematic(
    ASSETS / "app_smartmosque2.jpg",
    (0, 300, 1920, 1740),
    "s5_cctv.jpg",
    contrast=1.08,
    saturation=0.95,
    tint_strength=0.10,
)

cinematic(
    ASSETS / "app_rfid.png",
    (0, 0, 1836, 1374),
    "s5_rfid.jpg",
    contrast=1.05,
    saturation=0.95,
    tint_strength=0.10,
)
