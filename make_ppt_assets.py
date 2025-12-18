"""Create original meme-style images for the PPT.

These are NOT copyrighted meme templates; they are simple original drawings
and text compositions inspired by common reaction meme 'energy'.

Run:
  python3 make_ppt_assets.py
"""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ASSETS_DIR = Path("/workspace/ppt_assets")
SIZE = (1600, 900)


def _font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    # Prefer DejaVu (usually available), fallback to default.
    for p in [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]:
        try:
            return ImageFont.truetype(p, size=size)
        except Exception:
            continue
    return ImageFont.load_default()


def _wrap(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> str:
    words = text.split()
    lines: list[str] = []
    cur: list[str] = []
    for w in words:
        test = (" ".join(cur + [w])).strip()
        if draw.textlength(test, font=font) <= max_width:
            cur.append(w)
        else:
            if cur:
                lines.append(" ".join(cur))
            cur = [w]
    if cur:
        lines.append(" ".join(cur))
    return "\n".join(lines)


def make_sparrow_ouch(path: Path) -> None:
    img = Image.new("RGB", SIZE, (10, 25, 47))  # dark slate
    d = ImageDraw.Draw(img)

    # Ground
    d.rectangle([0, 720, 1600, 900], fill=(2, 6, 23))

    # Simple sparrow silhouette (circle + triangle)
    d.ellipse([300, 420, 560, 620], fill=(241, 245, 249))
    d.ellipse([480, 380, 610, 510], fill=(241, 245, 249))
    d.polygon([(610, 450), (700, 485), (610, 520)], fill=(241, 245, 249))
    d.ellipse([555, 430, 575, 450], fill=(15, 23, 42))

    # "impact" lines
    for x in range(780, 1100, 30):
        d.line([(x, 600), (x + 20, 640)], fill=(56, 189, 248), width=6)

    title_font = _font(84)
    body_font = _font(48)

    d.text((780, 140), "OUCH OUCH", font=title_font, fill=(56, 189, 248))
    t = "When the joke lands… but not where you intended."
    wrapped = _wrap(d, t, body_font, 700)
    d.text((780, 260), wrapped, font=body_font, fill=(241, 245, 249))

    img.save(path)


def make_laughing_dog(path: Path) -> None:
    img = Image.new("RGB", SIZE, (248, 250, 252))
    d = ImageDraw.Draw(img)

    # Big soft panel
    d.rounded_rectangle([120, 120, 1480, 780], radius=50, fill=(226, 232, 240), outline=(148, 163, 184), width=6)

    # Cartoon dog head
    d.ellipse([520, 260, 1080, 760], fill=(245, 158, 11), outline=(124, 45, 18), width=8)
    d.ellipse([470, 300, 610, 520], fill=(217, 119, 6), outline=(124, 45, 18), width=8)
    d.ellipse([990, 300, 1130, 520], fill=(217, 119, 6), outline=(124, 45, 18), width=8)
    d.ellipse([680, 470, 920, 650], fill=(254, 243, 199), outline=(124, 45, 18), width=6)

    # Eyes (laugh squint)
    d.arc([650, 380, 760, 460], start=0, end=180, fill=(15, 23, 42), width=10)
    d.arc([840, 380, 950, 460], start=0, end=180, fill=(15, 23, 42), width=10)

    # Mouth (big laugh)
    d.arc([700, 520, 930, 720], start=0, end=180, fill=(15, 23, 42), width=14)

    title_font = _font(72)
    body_font = _font(40)

    d.text((170, 40), "DOG LAUGHING (ETHICALLY)", font=title_font, fill=(15, 23, 42))
    t = "If everyone laughs… except the one person who now avoids meetings."
    wrapped = _wrap(d, t, body_font, 1260)
    d.text((170, 800), wrapped, font=body_font, fill=(51, 65, 85))

    img.save(path)


def make_asalam_reaction(path: Path) -> None:
    img = Image.new("RGB", SIZE, (15, 23, 42))
    d = ImageDraw.Draw(img)

    # Speech bubble
    d.rounded_rectangle([140, 170, 1460, 650], radius=60, fill=(241, 245, 249))
    d.polygon([(430, 650), (520, 650), (460, 740)], fill=(241, 245, 249))

    title_font = _font(74)
    body_font = _font(44)

    d.text((180, 60), "AWKWARD MOMENT REACTION", font=title_font, fill=(56, 189, 248))

    main = "Asalam o Alaikum…"
    sub = "(When your joke enters the room and everyone suddenly becomes very professional.)"

    d.text((220, 250), main, font=_font(96), fill=(15, 23, 42))
    wrapped = _wrap(d, sub, body_font, 1120)
    d.text((220, 380), wrapped, font=body_font, fill=(51, 65, 85))

    img.save(path)


def make_dramatic_fire_censored(path: Path) -> None:
    img = Image.new("RGB", SIZE, (2, 6, 23))
    d = ImageDraw.Draw(img)

    # Flames (simple)
    for i, x in enumerate(range(200, 1400, 140)):
        color = (239, 68, 68) if i % 2 == 0 else (249, 115, 22)
        d.polygon([(x, 780), (x + 60, 560), (x + 120, 780)], fill=color)
        d.polygon([(x + 30, 780), (x + 60, 620), (x + 90, 780)], fill=(250, 204, 21))

    # Alarm banner
    d.rounded_rectangle([120, 120, 1480, 320], radius=50, fill=(15, 23, 42), outline=(56, 189, 248), width=6)

    title_font = _font(88)
    body_font = _font(40)

    d.text((170, 150), "THIS ESCALATED QUICKLY", font=title_font, fill=(56, 189, 248))
    caption = "Censored reaction meme energy (no obscene phrase)."
    d.text((170, 340), caption, font=body_font, fill=(148, 163, 184))

    # "censor" bar
    d.rectangle([170, 410, 1430, 520], fill=(0, 0, 0))
    d.text((220, 432), "[CENSORED]", font=_font(72), fill=(241, 245, 249))

    img.save(path)


def main() -> None:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    make_sparrow_ouch(ASSETS_DIR / "sparrow_ouch_ouch_original.png")
    make_laughing_dog(ASSETS_DIR / "laughing_dog_original.png")
    make_asalam_reaction(ASSETS_DIR / "asalam_o_alaikum_original.png")
    make_dramatic_fire_censored(ASSETS_DIR / "dramatic_fire_reaction_censored_original.png")

    print(f"Wrote assets into: {ASSETS_DIR}")


if __name__ == "__main__":
    main()
