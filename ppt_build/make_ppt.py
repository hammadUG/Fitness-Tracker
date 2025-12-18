from __future__ import annotations

import math
import os
from dataclasses import dataclass
from typing import Iterable, Sequence

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


ASSETS_DIR = "/workspace/ppt_build/assets"
OUT_PPTX = "/workspace/Misunderstanding_and_Misjudging_Jokes.pptx"


# -----------------------------
# Theme
# -----------------------------

@dataclass(frozen=True)
class Theme:
    bg: tuple[int, int, int] = (11, 16, 32)          # deep navy
    card: tuple[int, int, int] = (17, 26, 51)        # slightly lighter
    accent: tuple[int, int, int] = (0, 209, 178)     # teal
    accent2: tuple[int, int, int] = (255, 204, 0)    # yellow
    accent3: tuple[int, int, int] = (255, 92, 138)   # pink
    text: tuple[int, int, int] = (244, 247, 255)     # near-white
    muted: tuple[int, int, int] = (178, 189, 214)    # gray-blue


T = Theme()


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    # DejaVu is available on most Linux images.
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def _rounded_rect(draw: ImageDraw.ImageDraw, xy, radius: int, fill, outline=None, width: int = 1):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def _center_text(draw: ImageDraw.ImageDraw, xy, text: str, font, fill):
    x1, y1, x2, y2 = xy
    w = x2 - x1
    h = y2 - y1
    bbox = draw.multiline_textbbox((0, 0), text, font=font, align="center")
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.multiline_text((x1 + (w - tw) / 2, y1 + (h - th) / 2), text, font=font, fill=fill, align="center")


def _caption(draw: ImageDraw.ImageDraw, x: int, y: int, text: str, color=T.text, size: int = 42):
    draw.text((x, y), text, font=_font(size, bold=True), fill=color)


def _save(img: Image.Image, name: str) -> str:
    os.makedirs(ASSETS_DIR, exist_ok=True)
    path = os.path.join(ASSETS_DIR, name)
    img.save(path)
    return path


# -----------------------------
# Humorous pictures (locally generated)
# -----------------------------

def pic_joke_grenade() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)

    # card
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "JOKE DELIVERY DEVICE")
    d.text((120, 175), "(Handle with context)", font=_font(34), fill=T.muted)

    # grenade body
    gx, gy = 500, 240
    body = (gx, gy, gx + 620, gy + 520)
    _rounded_rect(d, body, radius=70, fill=(40, 54, 86), outline=(0, 0, 0), width=4)

    # lines
    for i in range(7):
        y = gy + 70 + i * 60
        d.line((gx + 40, y, gx + 580, y), fill=(25, 34, 55), width=8)

    # label
    _rounded_rect(d, (gx + 120, gy + 185, gx + 500, gy + 325), radius=30, fill=T.accent3)
    _center_text(d, (gx + 120, gy + 185, gx + 500, gy + 325), "JUST\nKIDDING!", font=_font(58, bold=True), fill=(10, 10, 20))

    # pin
    d.ellipse((gx + 540, gy - 20, gx + 660, gy + 100), outline=T.accent2, width=14)
    d.line((gx + 560, gy + 40, gx + 610, gy + 130), fill=T.accent2, width=14)
    d.text((gx + 50, gy + 560), "PIN: context", font=_font(34, bold=True), fill=T.accent2)

    # tiny warning
    d.text((120, h - 160), "Warning: may cause awkward silence, HR emails, and sudden career reflection.", font=_font(30), fill=T.muted)

    return _save(img, "joke_grenade.png")


def pic_kant_clipboard() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "DEONTOLOGY", color=T.accent2)
    d.text((120, 175), "Duty-first. Vibes later.", font=_font(34), fill=T.muted)

    # stick figure with wig
    cx, cy = 560, 270
    d.ellipse((cx, cy, cx + 210, cy + 210), fill=(245, 235, 220), outline=(0, 0, 0), width=4)
    # wig
    d.ellipse((cx - 40, cy - 60, cx + 250, cy + 120), fill=(220, 220, 230), outline=(80, 80, 90), width=4)
    for i in range(8):
        d.arc((cx - 30 + i * 30, cy - 40, cx + 80 + i * 30, cy + 120), start=180, end=360, fill=(180, 180, 195), width=6)

    # body
    d.line((cx + 105, cy + 210, cx + 105, cy + 490), fill=T.text, width=10)
    d.line((cx + 105, cy + 290, cx - 20, cy + 380), fill=T.text, width=10)
    d.line((cx + 105, cy + 290, cx + 250, cy + 360), fill=T.text, width=10)
    d.line((cx + 105, cy + 490, cx - 30, cy + 650), fill=T.text, width=10)
    d.line((cx + 105, cy + 490, cx + 240, cy + 650), fill=T.text, width=10)

    # clipboard
    bx, by = 900, 310
    _rounded_rect(d, (bx, by, bx + 420, by + 520), radius=26, fill=(235, 236, 240), outline=(40, 40, 50), width=4)
    _rounded_rect(d, (bx + 140, by - 40, bx + 280, by + 40), radius=18, fill=(170, 170, 185), outline=(40, 40, 50), width=4)
    d.text((bx + 35, by + 40), "DUTY CHECKLIST", font=_font(36, bold=True), fill=(20, 20, 30))
    checklist = [
        "☐ Respect",
        "☐ Fairness",
        "☐ Confidentiality",
        "☐ Non-harassment",
        "☐ Don’t weaponize ‘jokes’",
    ]
    y = by + 110
    for line in checklist:
        d.text((bx + 60, y), line, font=_font(34), fill=(25, 25, 35))
        y += 70

    d.text((120, h - 160), "Rule of thumb: if you need ‘it’s a joke’ as a shield, it’s not a joke—it’s a confession.", font=_font(30), fill=T.muted)

    return _save(img, "kant_clipboard.png")


def pic_boomerang() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "TELEOLOGY", color=T.accent)
    d.text((120, 175), "Consequences: the sequel nobody asked for.", font=_font(34), fill=T.muted)

    # boomerang arc
    cx, cy = 830, 520
    r = 270
    for wdt in (24, 18, 12):
        d.arc((cx - r, cy - r, cx + r, cy + r), start=210, end=20, fill=T.accent2, width=wdt)

    # arrow-ish tip
    d.polygon([(1060, 360), (1180, 400), (1090, 500)], fill=T.accent2)

    # labels
    d.text((650, 410), "IMPACT", font=_font(48, bold=True), fill=T.accent2)
    d.text((940, 560), "…returns", font=_font(40), fill=T.muted)

    # tiny stick person reacting
    px, py = 420, 420
    d.ellipse((px, py, px + 120, py + 120), outline=T.text, width=8)
    d.line((px + 60, py + 120, px + 60, py + 310), fill=T.text, width=10)
    d.line((px + 60, py + 170, px - 10, py + 230), fill=T.text, width=10)
    d.line((px + 60, py + 170, px + 150, py + 240), fill=T.text, width=10)
    d.text((px - 30, py + 330), "“Wait… no…”," , font=_font(32), fill=T.muted)

    return _save(img, "boomerang_impact.png")


def pic_util_pie() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent3, width=6)

    _caption(d, 120, 110, "UTILITARIANISM", color=T.accent3)
    d.text((120, 175), "Maximize laughs. Minimize harm.", font=_font(34), fill=T.muted)

    # pie
    cx, cy = 840, 520
    r = 260
    bbox = (cx - r, cy - r, cx + r, cy + r)
    d.pieslice(bbox, start=20, end=320, fill=T.accent, outline=T.bg, width=6)
    d.pieslice(bbox, start=320, end=20, fill=T.accent2, outline=T.bg, width=6)
    # tiny slice label
    d.text((980, 280), "‘one person’\ngets hurt", font=_font(30, bold=True), fill=T.accent2)
    d.line((980, 360, 1000, 430), fill=T.accent2, width=5)

    # legend
    _rounded_rect(d, (240, 330, 560, 550), radius=30, fill=(30, 42, 70))
    d.rectangle((270, 370, 310, 410), fill=T.accent)
    d.text((330, 368), "Most people laugh", font=_font(30), fill=T.text)
    d.rectangle((270, 440, 310, 480), fill=T.accent2)
    d.text((330, 438), "Someone quietly leaves", font=_font(30), fill=T.text)

    d.text((120, h - 160), "If the joke needs a volunteer victim, that’s not team bonding—that’s a plot twist.", font=_font(30), fill=T.muted)

    return _save(img, "util_pie.png")


def pic_read_room_radar() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "ETHICS OF CARE")
    d.text((120, 175), "Empathy: the original comedy timing.", font=_font(34), fill=T.muted)

    # radar circle
    cx, cy = 980, 520
    r = 290
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=T.accent, width=10)
    for rr in (80, 160, 240):
        d.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), outline=(0, 120, 105), width=4)
    d.line((cx, cy - r, cx, cy + r), fill=(0, 120, 105), width=4)
    d.line((cx - r, cy, cx + r, cy), fill=(0, 120, 105), width=4)

    # sweep
    d.pieslice((cx - r, cy - r, cx + r, cy + r), start=300, end=330, fill=(0, 209, 178, 80))

    # blip
    bx, by = cx - 120, cy - 80
    d.ellipse((bx - 14, by - 14, bx + 14, by + 14), fill=T.accent2)
    d.text((bx - 220, by - 55), "awkward\nsilence detected", font=_font(28, bold=True), fill=T.accent2)

    # left text box
    _rounded_rect(d, (200, 320, 650, 600), radius=30, fill=(30, 42, 70))
    d.text((230, 350), "Care-based questions:\n\n• Who has less power here?\n• Who might feel singled out?\n• What repair looks like?", font=_font(32), fill=T.text)

    return _save(img, "care_radar.png")


def pic_power_ladder() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent3, width=6)

    _caption(d, 120, 110, "POWER DYNAMICS", color=T.accent3)
    d.text((120, 175), "Same joke, different gravity.", font=_font(34), fill=T.muted)

    # ladder
    lx, ly = 950, 240
    lw, lh = 280, 540
    d.line((lx, ly, lx, ly + lh), fill=T.text, width=10)
    d.line((lx + lw, ly, lx + lw, ly + lh), fill=T.text, width=10)
    for i in range(8):
        y = ly + 40 + i * 65
        d.line((lx, y, lx + lw, y), fill=T.text, width=8)

    # boss (top)
    bx, by = lx + 40, ly + 10
    d.ellipse((bx, by, bx + 90, by + 90), outline=T.accent2, width=8)
    d.text((bx - 10, by - 50), "Boss", font=_font(28, bold=True), fill=T.accent2)
    # intern (bottom)
    ix, iy = lx + 160, ly + lh - 110
    d.ellipse((ix, iy, ix + 90, iy + 90), outline=T.accent, width=8)
    d.text((ix - 20, iy + 95), "Intern", font=_font(28, bold=True), fill=T.accent)

    # speech bubbles
    _rounded_rect(d, (260, 340, 760, 440), radius=26, fill=(30, 42, 70))
    d.text((285, 362), "“Relax, it’s just a joke.”", font=_font(36, bold=True), fill=T.text)
    _rounded_rect(d, (260, 470, 760, 610), radius=26, fill=(30, 42, 70))
    d.text((285, 492), "Intern’s brain:\n‘Cool cool… can I still pay rent?’", font=_font(32), fill=T.muted)

    return _save(img, "power_ladder.png")


def pic_email_tone() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "TEXT ≠ TONE", color=T.accent2)
    d.text((120, 175), "Sarcasm in writing is a choose-your-own-disaster.", font=_font(34), fill=T.muted)

    # envelope
    ex, ey = 840, 300
    ew, eh = 560, 360
    d.rectangle((ex, ey, ex + ew, ey + eh), fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    d.polygon([(ex, ey), (ex + ew / 2, ey + eh / 2), (ex + ew, ey)], outline=(80, 80, 90), width=5)
    d.polygon([(ex, ey + eh), (ex + ew / 2, ey + eh / 2), (ex + ew, ey + eh)], outline=(80, 80, 90), width=5)

    # missing tone icon
    _rounded_rect(d, (240, 360, 720, 540), radius=30, fill=(30, 42, 70))
    d.text((270, 382), "Tone indicator:\n[   ] installed", font=_font(38, bold=True), fill=T.text)
    d.text((270, 470), "(It is not installed.)", font=_font(30), fill=T.muted)

    # tiny emoji battery
    d.rectangle((ex + 60, ey + 70, ex + 260, ey + 130), outline=T.accent3, width=6)
    d.rectangle((ex + 262, ey + 85, ex + 280, ey + 115), fill=T.accent3)
    d.rectangle((ex + 65, ey + 75, ex + 90, ey + 125), fill=T.accent3)
    d.text((ex + 300, ey + 78), "emoji battery: 1%", font=_font(30, bold=True), fill=T.accent3)

    return _save(img, "email_tone.png")


def pic_confidentiality_cat() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "CONFIDENTIALITY", color=T.accent)
    d.text((120, 175), "If it’s private, it’s not ‘funny story’ material.", font=_font(34), fill=T.muted)

    # desk
    d.rectangle((240, 640, 1360, 720), fill=(70, 55, 45))

    # papers
    for i in range(3):
        px = 420 + i * 260
        py = 520 - i * 20
        d.rectangle((px, py, px + 220, py + 140), fill=(245, 246, 250), outline=(50, 50, 60), width=4)
        d.text((px + 20, py + 20), "Client Name", font=_font(28, bold=True), fill=(20, 20, 30))
        d.text((px + 20, py + 60), "(…nope)", font=_font(26), fill=(120, 120, 140))

    # cat
    cx, cy = 1040, 430
    d.ellipse((cx, cy, cx + 260, cy + 220), fill=(180, 140, 120), outline=(30, 30, 40), width=4)
    d.polygon([(cx + 40, cy + 30), (cx + 80, cy - 10), (cx + 120, cy + 40)], fill=(180, 140, 120), outline=(30, 30, 40))
    d.polygon([(cx + 160, cy + 40), (cx + 210, cy - 10), (cx + 240, cy + 60)], fill=(180, 140, 120), outline=(30, 30, 40))
    d.ellipse((cx + 70, cy + 80, cx + 100, cy + 110), fill=(20, 20, 25))
    d.ellipse((cx + 150, cy + 80, cx + 180, cy + 110), fill=(20, 20, 25))
    d.line((cx + 125, cy + 120, cx + 110, cy + 150), fill=(20, 20, 25), width=6)
    d.line((cx + 125, cy + 120, cx + 140, cy + 150), fill=(20, 20, 25), width=6)

    # paw pushing paper
    d.ellipse((cx - 60, cy + 160, cx + 40, cy + 240), fill=(180, 140, 120), outline=(30, 30, 40), width=4)
    d.text((260, 410), "“I will now delete your career.”", font=_font(40, bold=True), fill=T.accent2)

    return _save(img, "confidentiality_cat.png")


def pic_two_rooms() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "ETHICAL RELATIVISM", color=T.accent2)
    d.text((120, 175), "Different rooms, different norms.", font=_font(34), fill=T.muted)

    # room divider
    d.line((800, 220, 800, 760), fill=(60, 75, 110), width=6)

    # left crowd (laughing)
    d.text((300, 260), "Room A", font=_font(34, bold=True), fill=T.accent)
    for i in range(6):
        x = 250 + i * 80
        y = 360 + (i % 2) * 80
        d.ellipse((x, y, x + 60, y + 60), outline=T.accent, width=6)
        d.arc((x + 10, y + 25, x + 50, y + 55), start=0, end=180, fill=T.accent, width=5)

    # right crowd (confused)
    d.text((980, 260), "Room B", font=_font(34, bold=True), fill=T.accent3)
    for i in range(6):
        x = 930 + i * 80
        y = 360 + (i % 2) * 80
        d.ellipse((x, y, x + 60, y + 60), outline=T.accent3, width=6)
        d.line((x + 15, y + 40, x + 45, y + 40), fill=T.accent3, width=5)
        d.text((x + 22, y - 40), "?", font=_font(40, bold=True), fill=T.accent3)

    # stage bubble
    _rounded_rect(d, (420, 620, 1180, 740), radius=30, fill=(30, 42, 70))
    d.text((460, 650), "Same joke. Different meaning. Professional ethics = choose jokes with wide safety margins.", font=_font(30), fill=T.text)

    return _save(img, "two_rooms.png")


def pic_apology_toolkit() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "REPAIR KIT")
    d.text((120, 175), "When a joke lands badly: fix it fast.", font=_font(34), fill=T.muted)

    # toolbox
    tx, ty = 820, 360
    _rounded_rect(d, (tx, ty, tx + 640, ty + 360), radius=40, fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    _rounded_rect(d, (tx + 220, ty - 90, tx + 420, ty + 40), radius=30, fill=(220, 220, 230), outline=(40, 40, 50), width=5)

    items = [
        "1) Stop (no sequel)",
        "2) Own it (no ‘but’)",
        "3) Hear impact",
        "4) Don’t repeat",
    ]
    y = ty + 70
    for it in items:
        d.text((tx + 60, y), it, font=_font(40, bold=True), fill=(20, 20, 30))
        y += 75

    # left callout
    _rounded_rect(d, (200, 320, 720, 600), radius=30, fill=(30, 42, 70))
    d.text((230, 350), "Best apology template:\n\n“Sorry — that didn’t come out right.\nI understand why it landed badly.\nI won’t repeat it.”", font=_font(32), fill=T.text)

    return _save(img, "apology_toolkit.png")


def pic_moral_compass() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "MORALS", color=T.accent2)
    d.text((120, 175), "The kitchen test, but portable.", font=_font(34), fill=T.muted)

    # compass
    cx, cy = 980, 510
    r = 260
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(30, 42, 70), outline=T.text, width=8)
    for ang in (0, 45, 90, 135):
        a = math.radians(ang)
        x = cx + int(r * 0.92 * math.cos(a))
        y = cy + int(r * 0.92 * math.sin(a))
        d.line((cx, cy, x, y), fill=(60, 75, 110), width=4)
    d.text((cx - 18, cy - r + 18), "N", font=_font(34, bold=True), fill=T.text)
    d.text((cx - 18, cy + r - 60), "S", font=_font(34, bold=True), fill=T.text)
    d.text((cx - r + 20, cy - 20), "W", font=_font(34, bold=True), fill=T.text)
    d.text((cx + r - 55, cy - 20), "E", font=_font(34, bold=True), fill=T.text)

    # needle (dramatic)
    d.polygon([(cx, cy - 190), (cx - 30, cy + 40), (cx + 30, cy + 40)], fill=T.accent3)
    d.polygon([(cx, cy + 190), (cx - 20, cy + 40), (cx + 20, cy + 40)], fill=T.accent)
    d.ellipse((cx - 18, cy - 18, cx + 18, cy + 18), fill=T.accent2)

    # note
    _rounded_rect(d, (200, 340, 650, 600), radius=30, fill=(30, 42, 70))
    d.text(
        (230, 365),
        "Quick checks:\n\n• Would I repeat this\n  to someone I respect?\n• Would I print it\n  on a company mug?",
        font=_font(32),
        fill=T.text,
    )

    return _save(img, "moral_compass.png")


def pic_hr_stamp() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent3, width=6)

    _caption(d, 120, 110, "PROFESSIONAL ETHICS", color=T.accent3)
    d.text((120, 175), "Where jokes meet policy.", font=_font(34), fill=T.muted)

    # big stamp
    cx, cy = 1030, 520
    r = 260
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=T.accent3, width=14)
    d.ellipse((cx - r + 45, cy - r + 45, cx + r - 45, cy + r - 45), outline=(255, 170, 195), width=8)
    text = "HR • COMPLIANCE • RESPECT •"
    d.text((cx - 240, cy - 25), text, font=_font(34, bold=True), fill=T.accent3)
    _rounded_rect(d, (cx - 230, cy + 40, cx + 230, cy + 155), radius=28, fill=T.accent2)
    _center_text(d, (cx - 230, cy + 40, cx + 230, cy + 155), "APPROVED\n(ish)", font=_font(52, bold=True), fill=(10, 10, 20))

    # paper corner
    d.rectangle((260, 330, 660, 610), fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    d.text((290, 360), "Policy says:", font=_font(34, bold=True), fill=(20, 20, 30))
    d.text((290, 420), "• Respect\n• No harassment\n• Confidentiality\n• Don’t be a menace", font=_font(30), fill=(20, 20, 30))

    return _save(img, "hr_stamp.png")


def pic_printer_gremlin() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "SAFE TARGETS", color=T.accent)
    d.text((120, 175), "Bureaucracy. Printers. Meeting invites.", font=_font(34), fill=T.muted)

    # printer
    px, py = 900, 320
    d.rectangle((px, py, px + 520, py + 360), fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    d.rectangle((px + 70, py + 60, px + 450, py + 190), fill=(30, 42, 70), outline=(80, 80, 90), width=4)
    d.rectangle((px + 110, py - 110, px + 410, py + 10), fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    d.text((px + 130, py - 90), "PRINT", font=_font(40, bold=True), fill=(20, 20, 30))

    # gremlin face in printer window
    gx, gy = px + 230, py + 95
    d.ellipse((gx - 70, gy - 55, gx + 70, gy + 70), fill=T.accent3, outline=(10, 10, 20), width=4)
    d.ellipse((gx - 35, gy - 15, gx - 10, gy + 10), fill=(10, 10, 20))
    d.ellipse((gx + 10, gy - 15, gx + 35, gy + 10), fill=(10, 10, 20))
    d.arc((gx - 35, gy + 10, gx + 35, gy + 55), start=0, end=180, fill=(10, 10, 20), width=6)
    d.text((px + 85, py + 230), "error: vibes not found", font=_font(34, bold=True), fill=(20, 20, 30))

    # left callout
    _rounded_rect(d, (200, 340, 700, 600), radius=30, fill=(30, 42, 70))
    d.text(
        (230, 365),
        "Inclusive humor ideas:\n\n• The printer\n• The process\n• The meeting that\n  could’ve been an email",
        font=_font(32),
        fill=T.text,
    )

    return _save(img, "printer_gremlin.png")


def pic_red_flag() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent3, width=6)

    _caption(d, 120, 110, "RED FLAGS", color=T.accent3)
    d.text((120, 175), "If your joke needs a lawyer…", font=_font(34), fill=T.muted)

    # flag pole
    d.rectangle((980, 250, 1010, 720), fill=T.text)
    # flag
    d.polygon([(1010, 270), (1400, 330), (1010, 410)], fill=T.accent3, outline=(10, 10, 20))
    d.text((1070, 330), "“just kidding”\n(again)", font=_font(32, bold=True), fill=(10, 10, 20))

    # siren lights
    d.ellipse((1120, 510, 1180, 570), fill=T.accent2)
    d.ellipse((1210, 510, 1270, 570), fill=T.accent)
    d.text((1060, 590), "beep beep", font=_font(34, bold=True), fill=T.muted)

    return _save(img, "red_flag.png")


def pic_checklist() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "CHECKLIST", color=T.accent)
    d.text((120, 175), "Before you press send…", font=_font(34), fill=T.muted)

    # clipboard
    x, y = 920, 260
    _rounded_rect(d, (x, y, x + 520, y + 560), radius=30, fill=(245, 246, 250), outline=(40, 40, 50), width=5)
    _rounded_rect(d, (x + 170, y - 70, x + 350, y + 40), radius=24, fill=(220, 220, 230), outline=(40, 40, 50), width=5)
    lines = [
        "☑ Punch up",
        "☑ No secrets",
        "☑ No traps",
        "☑ Wide-audience safe",
        "☑ Ready to repair",
    ]
    yy = y + 80
    for ln in lines:
        d.text((x + 60, yy), ln, font=_font(40, bold=True), fill=(20, 20, 30))
        yy += 85

    return _save(img, "checklist.png")


def pic_question_mark() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "Q&A", color=T.accent2)
    d.text((120, 175), "Ask anything. Ethically.", font=_font(34), fill=T.muted)

    # big ? bubble
    _rounded_rect(d, (880, 260, 1460, 740), radius=60, fill=(30, 42, 70), outline=T.accent2, width=8)
    d.text((1085, 330), "?", font=_font(260, bold=True), fill=T.accent2)
    d.text((960, 650), "No wrong questions.\nOnly wrong group chats.", font=_font(32, bold=True), fill=T.text)

    return _save(img, "question_mark.png")


def pic_virtue_stats() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent, width=6)

    _caption(d, 120, 110, "VIRTUE ETHICS", color=T.accent)
    d.text((120, 175), "Character build > punchline count.", font=_font(34), fill=T.muted)

    # RPG card
    x, y = 880, 240
    _rounded_rect(d, (x, y, x + 580, y + 600), radius=40, fill=(30, 42, 70), outline=T.accent, width=6)
    d.text((x + 40, y + 40), "Comedian (Professional)", font=_font(38, bold=True), fill=T.text)

    stats = [
        ("Humility", 8, T.accent2),
        ("Kindness", 9, T.accent),
        ("Prudence", 7, T.accent2),
        ("Snark", 2, T.accent3),
    ]
    yy = y + 120
    for name, val, col in stats:
        d.text((x + 50, yy), f"{name}", font=_font(32, bold=True), fill=T.text)
        # bar
        d.rectangle((x + 220, yy + 10, x + 520, yy + 38), fill=(18, 25, 45))
        bar_w = int(300 * (val / 10))
        d.rectangle((x + 220, yy + 10, x + 220 + bar_w, yy + 38), fill=col)
        d.text((x + 530, yy), f"{val}/10", font=_font(28, bold=True), fill=T.muted)
        yy += 90

    d.text((220, 380), "Virtue question:\n\n“Does my humor\nmake people safer\nto be human?”", font=_font(36), fill=T.text)

    return _save(img, "virtue_stats.png")


def pic_case_folder() -> str:
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), T.bg)
    d = ImageDraw.Draw(img)
    _rounded_rect(d, (70, 70, w - 70, h - 70), radius=50, fill=T.card, outline=T.accent2, width=6)

    _caption(d, 120, 110, "CASE STUDY", color=T.accent2)
    d.text((120, 175), "Time to audit a joke (gently).", font=_font(34), fill=T.muted)

    # folder
    x, y = 900, 330
    d.rectangle((x, y, x + 560, y + 360), fill=T.accent2, outline=(10, 10, 20), width=5)
    d.rectangle((x + 40, y - 90, x + 260, y + 20), fill=T.accent2, outline=(10, 10, 20), width=5)
    d.text((x + 60, y + 120), "JOKE.EXE", font=_font(44, bold=True), fill=(10, 10, 20))
    d.text((x + 60, y + 190), "Status: risky", font=_font(34, bold=True), fill=(10, 10, 20))
    d.text((x + 60, y + 250), "Patch: rewrite", font=_font(34, bold=True), fill=(10, 10, 20))

    # warning triangle
    d.polygon([(350, 520), (450, 340), (550, 520)], fill=T.accent3, outline=(10, 10, 20))
    d.text((470, 430), "!", font=_font(60, bold=True), fill=(10, 10, 20))
    d.text((220, 560), "Open with care.", font=_font(34, bold=True), fill=T.muted)

    return _save(img, "case_folder.png")


# -----------------------------
# PPT helpers
# -----------------------------

def rgb(t: tuple[int, int, int]) -> RGBColor:
    return RGBColor(t[0], t[1], t[2])


def set_bg(slide, color: tuple[int, int, int] = T.bg):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def add_header(slide, title: str, subtitle: str | None = None):
    # top bar
    bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(T.card)
    bar.line.color.rgb = rgb(T.card)

    accent = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(1.02), Inches(13.333), Inches(0.06)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = rgb(T.accent)
    accent.line.color.rgb = rgb(T.accent)

    # title
    tx = slide.shapes.add_textbox(Inches(0.65), Inches(0.18), Inches(12.2), Inches(0.6))
    tf = tx.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title
    run.font.size = Pt(34)
    run.font.bold = True
    run.font.color.rgb = rgb(T.text)

    if subtitle:
        sx = slide.shapes.add_textbox(Inches(0.67), Inches(0.66), Inches(12.2), Inches(0.35))
        sf = sx.text_frame
        sf.clear()
        sp = sf.paragraphs[0]
        srun = sp.add_run()
        srun.text = subtitle
        srun.font.size = Pt(16)
        srun.font.color.rgb = rgb(T.muted)


def add_footer_tag(slide, text: str):
    tb = slide.shapes.add_textbox(Inches(0.65), Inches(7.12), Inches(12.0), Inches(0.3))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    r = p.add_run()
    r.text = text
    r.font.size = Pt(12)
    r.font.color.rgb = rgb(T.muted)


def add_card(slide, x, y, w, h, fill=T.card, outline=None):
    sh = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x, y, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.color.rgb = rgb(outline if outline else fill)
    sh.line.width = Pt(1.25)
    return sh


def add_bullets(slide, x, y, w, h, bullets: Sequence[str], font_size: int = 24, lead: str | None = None):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.clear()

    if lead:
        p0 = tf.paragraphs[0]
        r0 = p0.add_run()
        r0.text = lead
        r0.font.size = Pt(font_size)
        r0.font.bold = True
        r0.font.color.rgb = rgb(T.text)
        p0.space_after = Pt(10)

    first = tf.add_paragraph() if lead else tf.paragraphs[0]
    for idx, b in enumerate(bullets):
        p = first if idx == 0 else tf.add_paragraph()
        p.text = b
        p.level = 0
        p.font.size = Pt(font_size)
        p.font.color.rgb = rgb(T.text)
        p.space_after = Pt(6)
        p.line_spacing = 1.1


def add_quote(slide, quote: str, who: str | None = None):
    card = add_card(slide, Inches(0.8), Inches(5.55), Inches(11.75), Inches(1.35), fill=(30, 42, 70), outline=T.accent)
    tb = slide.shapes.add_textbox(Inches(1.1), Inches(5.7), Inches(11.15), Inches(1.1))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = f"“{quote}”"
    p.font.size = Pt(20)
    p.font.italic = True
    p.font.color.rgb = rgb(T.text)
    if who:
        p2 = tf.add_paragraph()
        p2.text = f"— {who}"
        p2.font.size = Pt(14)
        p2.font.color.rgb = rgb(T.muted)
        p2.alignment = PP_ALIGN.RIGHT


def add_picture(slide, img_path: str, x, y, w=None, h=None):
    if w is None and h is None:
        return slide.shapes.add_picture(img_path, x, y)
    if w is None:
        return slide.shapes.add_picture(img_path, x, y, height=h)
    if h is None:
        return slide.shapes.add_picture(img_path, x, y, width=w)
    return slide.shapes.add_picture(img_path, x, y, width=w, height=h)


# -----------------------------
# Deck content
# -----------------------------

def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # pre-generate images
    imgs = {
        "grenade": pic_joke_grenade(),
        "kant": pic_kant_clipboard(),
        "boom": pic_boomerang(),
        "util": pic_util_pie(),
        "care": pic_read_room_radar(),
        "power": pic_power_ladder(),
        "email": pic_email_tone(),
        "conf": pic_confidentiality_cat(),
        "rooms": pic_two_rooms(),
        "repair": pic_apology_toolkit(),
        "moral": pic_moral_compass(),
        "hr": pic_hr_stamp(),
        "printer": pic_printer_gremlin(),
        "red": pic_red_flag(),
        "check": pic_checklist(),
        "qa": pic_question_mark(),
        "virtue": pic_virtue_stats(),
        "case": pic_case_folder(),
    }

    blank = prs.slide_layouts[6]

    def new_slide(title: str, subtitle: str | None = None):
        s = prs.slides.add_slide(blank)
        set_bg(s)
        add_header(s, title, subtitle)
        return s

    # Slide 1: Title
    s = prs.slides.add_slide(blank)
    set_bg(s)
    # big title card
    add_card(s, Inches(0.7), Inches(1.4), Inches(12.0), Inches(5.4), fill=T.card, outline=T.accent)
    tb = s.shapes.add_textbox(Inches(1.25), Inches(1.85), Inches(11.0), Inches(1.5))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "Misunderstanding & Misjudging Jokes"
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = rgb(T.text)

    tb2 = s.shapes.add_textbox(Inches(1.25), Inches(3.05), Inches(11.0), Inches(1.2))
    tf2 = tb2.text_frame
    tf2.clear()
    p2 = tf2.paragraphs[0]
    p2.text = "Professional ethics edition: morals, duties, consequences, culture… and the legendary ‘just kidding’"
    p2.font.size = Pt(22)
    p2.font.color.rgb = rgb(T.muted)

    add_picture(s, imgs["grenade"], Inches(7.2), Inches(3.7), w=Inches(5.3))
    add_footer_tag(s, "(A humor talk about… humor going wrong)")

    # Slide 2: Agenda
    s = new_slide("What we’ll cover", "A guided tour through ethical frameworks (with fewer lawsuits)")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.45),
        Inches(6.6),
        Inches(5.4),
        [
            "Why jokes misfire in professional life",
            "Morals: the ‘kitchen test’",
            "Deontology: duties & rules",
            "Teleology: consequences & outcomes",
            "Virtue ethics & ethics of care",
            "Ethical relativism & culture",
            "Practical checklist + repair protocol",
        ],
        font_size=26,
    )
    add_quote(s, "If this presentation bombs, it becomes a live case study.")
    add_picture(s, imgs["printer"], Inches(8.0), Inches(2.15), w=Inches(5.0))

    # Slide 3: Why this matters
    s = new_slide("Why jokes go wrong (and go viral)")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.5),
        Inches(6.6),
        Inches(4.7),
        [
            "Jokes travel faster than context (especially in chat apps)",
            "Intent is private; impact is public",
            "Work adds power dynamics + policy + reputation",
            "Silence isn’t approval—sometimes it’s someone doing risk analysis",
        ],
        font_size=24,
        lead="The ‘Oops Economy’",
    )
    add_picture(s, imgs["boom"], Inches(7.65), Inches(1.55), w=Inches(5.1))
    add_footer_tag(s, "Pro tip: ‘just kidding’ is not a time machine")

    # Slide 4: Two kinds of failure
    s = new_slide("Two different problems")
    add_card(s, Inches(0.9), Inches(1.55), Inches(5.9), Inches(2.35), fill=(30, 42, 70), outline=T.accent2)
    add_card(s, Inches(0.9), Inches(4.1), Inches(5.9), Inches(2.35), fill=(30, 42, 70), outline=T.accent)

    add_bullets(
        s,
        Inches(1.2),
        Inches(1.75),
        Inches(5.3),
        Inches(2.0),
        [
            "Misunderstanding: they don’t get it",
            "Common causes: sarcasm, jargon, missing tone",
        ],
        font_size=22,
        lead="A) Misunderstanding",
    )
    add_bullets(
        s,
        Inches(1.2),
        Inches(4.3),
        Inches(5.3),
        Inches(2.0),
        [
            "Misjudging: they get it… and dislike what it implies",
            "Common causes: punching down, stereotypes, ‘joke-as-criticism’",
        ],
        font_size=22,
        lead="B) Misjudging",
    )
    add_picture(s, imgs["email"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 5: Joke anatomy
    s = new_slide("Joke anatomy", "Setup → punchline → target → context")
    # diagram with shapes
    x0, y0 = Inches(1.0), Inches(2.0)
    box_w, box_h = Inches(2.7), Inches(1.1)
    labels = [("Setup", T.accent), ("Punchline", T.accent2), ("Target", T.accent3), ("Context", T.accent)]
    for i, (lab, col) in enumerate(labels):
        b = s.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x0 + Inches(3.0) * i, y0, box_w, box_h)
        b.fill.solid()
        b.fill.fore_color.rgb = rgb((30, 42, 70))
        b.line.color.rgb = rgb(col)
        tb = s.shapes.add_textbox(x0 + Inches(3.0) * i, y0 + Inches(0.25), box_w, Inches(0.6))
        tf = tb.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = lab
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = rgb(T.text)
        if i < len(labels) - 1:
            s.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW, x0 + Inches(3.0) * i + Inches(2.55), y0 + Inches(0.25), Inches(0.55), Inches(0.6)).fill.solid()

    add_bullets(
        s,
        Inches(1.0),
        Inches(3.4),
        Inches(12.2),
        Inches(3.6),
        [
            "Ethical tension usually hides in the TARGET (who/what gets hit) and CONTEXT (where/when/by whom)",
            "A joke can be clever and still violate professional duties",
            "If you need a footnote, you’re writing a policy—not a punchline",
        ],
        font_size=24,
    )
    add_picture(s, imgs["grenade"], Inches(8.3), Inches(4.75), w=Inches(4.8))

    # Slide 6: Context changes everything
    s = new_slide("Four context switches that change the meaning")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.4),
        [
            "Culture: same words, different history",
            "Power: boss jokes have ‘gravity’",
            "Medium: text removes tone; recordings remove forgiveness",
            "Timing: stress + deadlines make humor… spicy",
        ],
        font_size=26,
    )
    add_picture(s, imgs["rooms"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 7: Morals
    s = new_slide("Morals (everyday ethics)", "The ‘kitchen test’ — would I say this to someone I respect?")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.7),
        Inches(5.2),
        [
            "Would I say it in front of people I admire?",
            "If it got replayed, would I stand by it?",
            "Is the joke about a behavior… or a person/group?",
            "Am I connecting—or trying to win?",
        ],
        font_size=26,
    )
    add_quote(s, "Morality whispers ‘maybe don’t.’ Professional ethics sends the follow-up email.")
    add_picture(s, imgs["moral"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 8: Deontology
    s = new_slide("Deontology (duty & rules)", "‘Even if it works… is it permissible?’")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.4),
        [
            "Focus: duties, rights, and respectful treatment",
            "A joke can be unethical even if nobody complains",
            "Kant-style filter: would it be OK if everyone did this here?",
            "In professions: respect, fairness, confidentiality, non-harassment",
        ],
        font_size=24,
    )
    add_picture(s, imgs["kant"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 9: Deontology examples
    s = new_slide("Deontology in practice", "‘Jokes’ that violate duties")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Confidentiality: ‘funny story about a client/patient/student’ (nope)",
            "Respect: teasing someone’s competence in front of others",
            "Integrity: ‘just kidding’ threats or fake promises",
            "Fairness: humor that excludes someone from belonging",
        ],
        font_size=24,
    )
    add_picture(s, imgs["conf"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 10: Teleology
    s = new_slide("Teleology / consequentialism", "‘What happens if I say this?’")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Focus: outcomes (harm/benefit)",
            "Look for: psychological safety, trust, collaboration, reputation",
            "A joke is ‘successful’ only if the room is safer afterward",
        ],
        font_size=26,
    )
    add_picture(s, imgs["boom"], Inches(7.65), Inches(1.55), w=Inches(5.1))

    # Slide 11: Utilitarianism
    s = new_slide("Utilitarian lens", "Maximize wellbeing: laughs are great; harm isn’t")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Red flag: ‘Most people laughed’ but one person pays the cost",
            "Repeated small stings can become a culture of silence",
            "If the joke needs a victim, your ‘team bonding’ has a villain arc",
        ],
        font_size=24,
    )
    add_picture(s, imgs["util"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 12: Virtue ethics
    s = new_slide("Virtue ethics", "What kind of professional does my humor create?")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(4.2),
        [
            "Good humor shows: humility, kindness, prudence, courage",
            "Bad humor often signals: insecurity, status games, contempt",
            "Virtue question: is this consistent with who I claim to be?",
        ],
        font_size=26,
    )
    add_quote(s, "Virtue ethics is less ‘Was it allowed?’ and more ‘Are you okay?’")
    add_picture(s, imgs["virtue"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 13: Ethics of care
    s = new_slide("Ethics of care", "Read the room like it’s your job (because it is)")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Prioritize belonging and psychological safety",
            "Ask: who has less power here?",
            "If it lands weird: repair quickly and move on",
        ],
        font_size=26,
    )
    add_picture(s, imgs["care"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 14: Relativism
    s = new_slide("Ethical relativism", "Different cultures = different joke rules")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Relativism explains differences; it doesn’t automatically justify harm",
            "In professional spaces, there’s usually a ‘minimum floor’: respect + inclusion",
            "Choose jokes that survive multiple rooms",
        ],
        font_size=24,
    )
    add_picture(s, imgs["rooms"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 15: Professional ethics
    s = new_slide("Professional ethics: common principles", "Across medicine, law, teaching, engineering, business…")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(5.0),
        [
            "Respect & non-harassment",
            "Integrity & honesty (no ‘joke threats’ / ‘joke promises’)",
            "Confidentiality",
            "Fairness & inclusion",
            "Public trust (your profession’s reputation rides along)",
        ],
        font_size=26,
    )
    add_quote(s, "The workplace is where comedy can turn into compliance in one sentence.")
    add_picture(s, imgs["hr"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 16: Power dynamics
    s = new_slide("Power dynamics", "When your joke has a job title")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "From a boss, ‘teasing’ can feel like evaluation",
            "From peers, it may feel like bonding",
            "From a group to one person, it can feel like isolation",
        ],
        font_size=26,
    )
    add_picture(s, imgs["power"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 17: Medium matters
    s = new_slide("Medium matters", "In writing, people hear the tone they fear")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Text removes facial cues and timing",
            "Screenshots remove forgiveness",
            "If you wouldn’t print it on a poster, don’t put it in a channel",
        ],
        font_size=26,
    )
    add_picture(s, imgs["email"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 18: Safe humor strategies
    s = new_slide("Ethical humor that still lands", "Funny AND professional — yes, both")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(5.2),
        [
            "Punch up: systems, bureaucracy, confusing printers",
            "Self-deprecate lightly (don’t destroy yourself—just wink)",
            "Use shared struggles: deadlines, meetings, tech gremlins",
            "Aim for ‘we laugh together,’ not ‘we laugh at someone’",
        ],
        font_size=26,
    )
    add_picture(s, imgs["printer"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 19: Red flags
    s = new_slide("Red flags (a.k.a. ‘this is not a joke’) ")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(5.2),
        [
            "It’s feedback disguised as comedy",
            "It targets someone’s identity or dignity",
            "It relies on stereotypes",
            "It’s ‘just kidding’ after a mean statement",
            "It uses confidential information",
        ],
        font_size=26,
    )
    add_quote(s, "If you need ‘it’s a joke’ to make it okay… it wasn’t okay.")
    add_picture(s, imgs["red"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 20: Repair protocol
    s = new_slide("Repair protocol", "How to recover without making it worse")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(6.6),
        Inches(5.2),
        [
            "Stop (no sequel jokes)",
            "Own it (no ‘but’)",
            "Acknowledge impact",
            "Commit: ‘I won’t repeat that’",
        ],
        font_size=28,
    )
    add_picture(s, imgs["repair"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 21: Case study
    s = new_slide("Case study", "Let’s test a joke under multiple ethical lenses")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(4.8),
        [
            "Scenario: In a meeting, someone says: “I’d explain it again, but I left my crayons at home—just kidding.”",
            "Question 1: What’s the target? (hint: someone’s competence)",
            "Question 2: Who has power here?",
            "Question 3: What happens next time someone is confused?",
        ],
        font_size=22,
    )
    add_quote(s, "Comedy should reduce fear, not create it.")
    add_picture(s, imgs["case"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 22: Case study analysis table-ish
    s = new_slide("Case study: ethical analysis", "Same sentence, different frameworks")
    # make 2x3 grid cards
    cards = [
        ("Morals", "Feels disrespectful? Would you say it to a mentor?"),
        ("Deontology", "Violates respect duty; ‘just kidding’ doesn’t undo it."),
        ("Teleology", "Outcome: fewer questions, less learning, more silence."),
        ("Virtue", "Builds a ‘mocking’ character, not a ‘helpful’ one."),
        ("Care", "Misses empathy; repair needed if someone shrinks."),
        ("Relativism", "Some groups tolerate it; professional norm should be safer."),
    ]
    start_x, start_y = Inches(0.9), Inches(1.55)
    cw, ch = Inches(6.1), Inches(1.65)
    for i, (h, body) in enumerate(cards):
        col = i % 2
        row = i // 2
        x = start_x + Inches(6.25) * col
        y = start_y + Inches(1.78) * row
        add_card(s, x, y, cw, ch, fill=(30, 42, 70), outline=T.accent)
        tb = s.shapes.add_textbox(x + Inches(0.25), y + Inches(0.15), cw - Inches(0.5), ch - Inches(0.3))
        tf = tb.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = h
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = rgb(T.accent2 if h in ("Deontology", "Relativism") else T.text)
        p2 = tf.add_paragraph()
        p2.text = body
        p2.font.size = Pt(16)
        p2.font.color.rgb = rgb(T.text)

    add_footer_tag(s, "Better rewrite: ‘Let me explain it a different way—this one’s on me.’")

    # Slide 23: Ethical joke checklist
    s = new_slide("The Ethical Joke Checklist", "Portable. Practical. Low-drama.")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(5.2),
        [
            "Punch up (systems, bureaucracy, ‘printer spirits’)",
            "No secrets (confidentiality stays confidential)",
            "No traps (don’t disguise criticism as humor)",
            "One-beat rule: if it lands weird, stop",
            "Repair fast: apologize, learn, move on",
        ],
        font_size=28,
    )
    add_picture(s, imgs["check"], Inches(7.35), Inches(1.55), w=Inches(5.4))

    # Slide 24: Takeaways
    s = new_slide("Takeaways", "Ethics doesn’t kill humor—it improves aim")
    add_bullets(
        s,
        Inches(0.9),
        Inches(1.55),
        Inches(12.2),
        Inches(4.8),
        [
            "Good professional humor builds connection",
            "Great humor survives context, culture, and screenshots",
            "Intent matters—but impact decides",
            "When in doubt: choose kindness and clarity",
        ],
        font_size=30,
    )
    add_quote(s, "May your punchlines be funny, your context be accurate, and your apologies be rare—but excellent.")
    add_picture(s, imgs["moral"], Inches(7.55), Inches(1.55), w=Inches(5.2))

    # Slide 25: Q&A
    s = new_slide("Q&A", "Ask anything (ethically, of course)")
    add_card(s, Inches(0.9), Inches(1.7), Inches(12.1), Inches(4.8), fill=(30, 42, 70), outline=T.accent)
    tb = s.shapes.add_textbox(Inches(1.3), Inches(2.2), Inches(11.3), Inches(4.0))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "Thank you!"
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = rgb(T.text)
    p2 = tf.add_paragraph()
    p2.text = "Bonus closing line: ‘If you didn’t laugh, please consider this… a silent ethics audit.’"
    p2.font.size = Pt(24)
    p2.font.color.rgb = rgb(T.muted)

    add_footer_tag(s, "Download-ready .pptx generated locally")
    add_picture(s, imgs["qa"], Inches(7.55), Inches(1.55), w=Inches(5.2))

    prs.save(OUT_PPTX)


if __name__ == "__main__":
    build_deck()
    print(f"Wrote: {OUT_PPTX}")
