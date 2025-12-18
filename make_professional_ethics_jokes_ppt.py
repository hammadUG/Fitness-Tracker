"""Generate a professional ethics PPTX on misunderstood jokes.

Notes:
- This deck intentionally avoids explicit sexual content / obscene slurs.
- Meme images are original, generated locally (no copyrighted templates).

Run:
  python3 make_professional_ethics_jokes_ppt.py
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


ASSETS_DIR = Path("/workspace/ppt_assets")
OUTPUT_PPTX = Path("/workspace/Misunderstanding_and_Misjudging_Jokes_Professional_Ethics.pptx")


# ---------- Simple theme ----------
BG_DARK = RGBColor(15, 23, 42)      # slate-900
BG_LIGHT = RGBColor(248, 250, 252)  # slate-50
ACCENT = RGBColor(56, 189, 248)     # sky-400
ACCENT_2 = RGBColor(167, 243, 208)  # emerald-200
TEXT_LIGHT = RGBColor(241, 245, 249)  # slate-100
TEXT_DARK = RGBColor(15, 23, 42)
MUTED = RGBColor(148, 163, 184)     # slate-400


@dataclass
class SlideSpec:
    title: str
    bullets: List[str]
    notes: str = ""
    kind: str = "content"  # title, section, content, quote, image
    subtitle: str = ""
    image_path: Optional[Path] = None
    image_caption: str = ""


def _set_slide_bg(slide, rgb: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def _add_header_bar(slide, *, text: str, dark: bool) -> None:
    left, top, width, height = Inches(0), Inches(0), Inches(13.33), Inches(0.45)
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(2, 6, 23) if dark else RGBColor(226, 232, 240)
    shape.line.fill.background()

    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.name = "Calibri"
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = ACCENT if dark else TEXT_DARK
    p.alignment = PP_ALIGN.LEFT
    tf.margin_left = Inches(0.35)


def _add_footer(slide, *, footer_text: str, dark: bool) -> None:
    left, top, width, height = Inches(0), Inches(7.15), Inches(13.33), Inches(0.35)
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(2, 6, 23) if dark else RGBColor(226, 232, 240)
    shape.line.fill.background()

    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = footer_text
    run.font.name = "Calibri"
    run.font.size = Pt(11)
    run.font.color.rgb = MUTED if dark else RGBColor(71, 85, 105)
    p.alignment = PP_ALIGN.RIGHT
    tf.margin_right = Inches(0.35)


def _add_title(slide, *, title: str, subtitle: str, dark: bool) -> None:
    # Title block
    left, top, width, height = Inches(0.7), Inches(1.6), Inches(11.9), Inches(2.0)
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()

    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = title
    r1.font.name = "Calibri"
    r1.font.size = Pt(44)
    r1.font.bold = True
    r1.font.color.rgb = TEXT_LIGHT if dark else TEXT_DARK
    p1.alignment = PP_ALIGN.LEFT

    if subtitle:
        p2 = tf.add_paragraph()
        p2.space_before = Pt(10)
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.name = "Calibri"
        r2.font.size = Pt(20)
        r2.font.color.rgb = ACCENT_2 if dark else RGBColor(51, 65, 85)
        p2.alignment = PP_ALIGN.LEFT


def _add_bullets(slide, *, title: str, bullets: Sequence[str], dark: bool) -> None:
    # Title
    left, top, width, height = Inches(0.7), Inches(0.8), Inches(12.0), Inches(0.8)
    tbox = slide.shapes.add_textbox(left, top, width, height)
    tf = tbox.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.name = "Calibri"
    r.font.size = Pt(34)
    r.font.bold = True
    r.font.color.rgb = TEXT_LIGHT if dark else TEXT_DARK

    # Bullet box
    left, top, width, height = Inches(0.95), Inches(1.7), Inches(12.0), Inches(5.2)
    bbox = slide.shapes.add_textbox(left, top, width, height)
    btf = bbox.text_frame
    btf.clear()
    btf.word_wrap = True

    for i, item in enumerate(bullets):
        para = btf.paragraphs[0] if i == 0 else btf.add_paragraph()
        para.text = item
        para.level = 0
        para.font.name = "Calibri"
        para.font.size = Pt(22)
        para.font.color.rgb = TEXT_LIGHT if dark else TEXT_DARK
        para.space_after = Pt(8)


def _add_quote(slide, *, title: str, quote: str, attribution: str, dark: bool) -> None:
    _add_bullets(slide, title=title, bullets=[f"“{quote}”", attribution], dark=dark)


def _add_image_slide(slide, *, title: str, image_path: Path, caption: str, dark: bool) -> None:
    # Title
    left, top, width, height = Inches(0.7), Inches(0.8), Inches(12.0), Inches(0.8)
    tbox = slide.shapes.add_textbox(left, top, width, height)
    tf = tbox.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.name = "Calibri"
    r.font.size = Pt(34)
    r.font.bold = True
    r.font.color.rgb = TEXT_LIGHT if dark else TEXT_DARK

    # Image
    pic_left, pic_top = Inches(1.2), Inches(1.7)
    pic_width = Inches(11.0)
    slide.shapes.add_picture(str(image_path), pic_left, pic_top, width=pic_width)

    # Caption
    c_left, c_top, c_width, c_height = Inches(1.2), Inches(6.85), Inches(11.0), Inches(0.35)
    cbox = slide.shapes.add_textbox(c_left, c_top, c_width, c_height)
    ctf = cbox.text_frame
    ctf.clear()
    cp = ctf.paragraphs[0]
    cr = cp.add_run()
    cr.text = caption
    cr.font.name = "Calibri"
    cr.font.size = Pt(14)
    cr.font.italic = True
    cr.font.color.rgb = MUTED if dark else RGBColor(71, 85, 105)
    cp.alignment = PP_ALIGN.CENTER


def _set_notes(slide, notes: str) -> None:
    if not notes.strip():
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.clear()
    tf.text = notes.strip()


def build_deck(slides: Sequence[SlideSpec]) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]

    for idx, spec in enumerate(slides, start=1):
        slide = prs.slides.add_slide(blank_layout)

        dark = True if spec.kind in {"title", "section", "image", "quote"} else False
        _set_slide_bg(slide, BG_DARK if dark else BG_LIGHT)

        # header/footer
        _add_header_bar(slide, text="Professional Ethics • Humor & Harm", dark=dark)
        _add_footer(slide, footer_text=f"Slide {idx}/{len(slides)}", dark=dark)

        if spec.kind == "title":
            _add_title(slide, title=spec.title, subtitle=spec.subtitle, dark=dark)
        elif spec.kind == "section":
            _add_title(slide, title=spec.title, subtitle=spec.subtitle, dark=dark)
        elif spec.kind == "quote":
            _add_quote(
                slide,
                title=spec.title,
                quote=(spec.bullets[0] if spec.bullets else ""),
                attribution=(spec.bullets[1] if len(spec.bullets) > 1 else ""),
                dark=dark,
            )
        elif spec.kind == "image":
            assert spec.image_path is not None
            _add_image_slide(slide, title=spec.title, image_path=spec.image_path, caption=spec.image_caption, dark=dark)
        else:
            _add_bullets(slide, title=spec.title, bullets=spec.bullets, dark=dark)

        # notes (citations + presenter prompts)
        _set_notes(slide, spec.notes)

    prs.save(str(OUTPUT_PPTX))


def main() -> None:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    # Images are created by a separate helper script to keep concerns clean.
    # We still reference them here.
    sparrow = ASSETS_DIR / "sparrow_ouch_ouch_original.png"
    dog = ASSETS_DIR / "laughing_dog_original.png"
    salam = ASSETS_DIR / "asalam_o_alaikum_original.png"
    fire = ASSETS_DIR / "dramatic_fire_reaction_censored_original.png"

    slides: List[SlideSpec] = [
        SlideSpec(
            kind="title",
            title="Misunderstanding & Misjudging Jokes",
            subtitle="An Ethical Comedy (with Serious Consequences)",
            bullets=[],
            notes=(
                "Presenter note: Open with a light, safe joke about 'microphones' / 'screenshots'—not about people.\n"
                "Theme: Impact > intent.\n"
            ),
        ),
        SlideSpec(
            title="Icebreaker (Quick Question)",
            bullets=[
                "Have you ever said: “It was just a joke”",
                "Or heard: “You took it too seriously”",
                "If yes… welcome to the dataset (and the group chat evidence folder).",
            ],
            notes="Ask for a show of hands. Keep it inclusive; no call-outs.",
        ),
        SlideSpec(
            title="Why jokes go wrong",
            bullets=[
                "Same joke → different reactions",
                "Culture & language: sarcasm doesn’t translate",
                "Relationship & trust: inside joke vs outsider harm",
                "Power: a manager’s joke lands differently",
            ],
            notes=(
                "Key idea: humor is a social signal, not just content.\n"
                "Cite: Romero & Cruthirds (2006); Cooper (2008)."
            ),
        ),
        SlideSpec(
            title="The 2×2 that explains 80% of disasters",
            bullets=[
                "Intent: playful vs pointed",
                "Impact: bonding vs bruising",
                "Ethical risk spikes when intent ≠ impact",
                "If you need a 5-minute explanation… it’s not a 5-second joke",
            ],
            notes="Use the line: 'If it needs a TED Talk, it wasn’t a TikTok.'",
        ),
        SlideSpec(
            title="The screenshot problem",
            bullets=[
                "Private humor becomes public evidence",
                "Tone is lost; context collapses",
                "Digital permanence raises the stakes",
            ],
            notes=(
                "Bring up: workplace investigations often rely on written records.\n"
                "Legal context: EEOC harassment guidance (U.S.) — adapt to local law."
            ),
        ),
        SlideSpec(
            kind="section",
            title="Ethical Lenses",
            subtitle="Same joke, different ethical verdict",
            bullets=[],
            notes="Transition: “Now let’s put the joke on trial—multiple courts.”",
        ),
        SlideSpec(
            title="Moral rule of thumb (human level)",
            bullets=[
                "If you must explain it afterward… pause",
                "Morality asks: did it hurt someone?",
                "Intent matters, but doesn’t erase impact",
            ],
            notes="Keep it empathetic. No preachy tone.",
        ),
        SlideSpec(
            title="Deontological ethics (rules don’t laugh)",
            bullets=[
                "Professional rules: respect, no humiliation, no personal attacks",
                "A 10/10 joke can still be unethical if it breaks duties",
                "When in doubt: choose dignity over delivery",
            ],
            notes="Cite: Kantian duty ethics (general). Tie to your university/workplace code.",
        ),
        SlideSpec(
            title="Utilitarian ethics (outcomes)",
            bullets=[
                "Did this create more well‑being… or more harm?",
                "9 laugh 😄 + 1 feels unsafe 😶 → still a problem",
                "Harm multiplies when the target has less power",
            ],
            notes="Cite: Mill/utilitarianism (general). Mention psychological safety concept.",
        ),
        SlideSpec(
            title="Virtue ethics (the ‘good person’ test)",
            bullets=[
                "Would a respectful professional say this?",
                "Choose kindness over cheap laughs",
                "Being funny is optional; being safe is not",
            ],
            notes="Cite: Aristotle/virtue ethics (general).",
        ),
        SlideSpec(
            title="Rights + fairness (respect isn’t optional)",
            bullets=[
                "People have rights to dignity & psychological safety",
                "Fairness test: would you accept the same joke about you?",
                "If it punches down or singles out identity → it’s not ‘just’ anything",
            ],
            notes="Tie to human rights / anti-harassment principles + interpersonal justice.",
        ),
        SlideSpec(
            title="Care ethics (feelings matter)",
            bullets=[
                "Care asks: how will this land emotionally?",
                "Good humor builds connection, not compliance",
                "Apology tip: ‘I’m sorry I hurt you’ > ‘I’m sorry you felt hurt’",
            ],
            notes="Connect to relational ethics and trust.",
        ),
        SlideSpec(
            kind="section",
            title="What research says",
            subtitle="Humor helps—until it harms",
            bullets=[],
            notes="Transition: “Let’s bring in the peer‑reviewed witnesses.”",
        ),
        SlideSpec(
            title="Workplace humor can be beneficial",
            bullets=[
                "Can reduce stress and increase cohesion",
                "Can improve communication when inclusive",
                "But benefits depend on style (affiliative vs aggressive)",
            ],
            notes=(
                "Cite: Romero & Cruthirds (2006) review; Cooper (2008) on humor as social lubricant; Martin (2007) humor styles."
            ),
        ),
        SlideSpec(
            title="Disparagement humor has real costs",
            bullets=[
                "‘Jokes’ that target groups can normalize bias",
                "Can increase tolerance for prejudice in some contexts",
                "Often harms belonging and psychological safety",
            ],
            notes=(
                "Cite: Ford & Ferguson (2004) disparagement humor; Hodson et al. (2010) prejudice norms; consider modern org psych safety literature (Edmondson)."
            ),
        ),
        SlideSpec(
            title="Power dynamics: the boss laugh isn’t optional",
            bullets=[
                "When leaders joke, employees may ‘perform laughter’",
                "Silence can be self‑protection, not ‘no humor’",
                "Professional ethics: avoid coercive ‘fun’",
            ],
            notes="Cite: organizational power + humor leadership research (e.g., Robert & Wilbanks, 2012).",
        ),
        SlideSpec(
            title="Mini-cases: where ‘just a joke’ becomes an incident",
            bullets=[
                "Group chat joke → screenshot → context collapses",
                "Classroom joke → mixed audience + power dynamics",
                "Office joke → HR calendar invite appears",
            ],
            notes="Prompt: Ask what changes: audience, medium, or content. Keep respectful; no identity jokes.",
        ),
        SlideSpec(
            kind="image",
            title="Meme break (original): ‘Ouch Ouch’ sparrow",
            bullets=[],
            image_path=sparrow,
            image_caption="Original, created for this presentation (inspired by the ‘sparrow ouch ouch’ vibe).",
            notes="Use as a palate cleanser. Line: “That’s the sound of a joke landing… on someone’s dignity.”",
        ),
        SlideSpec(
            kind="image",
            title="Meme break (original): laughing dog (but ethically)",
            bullets=[],
            image_path=dog,
            image_caption="Original, created for this presentation (generic ‘laughing dog’ reaction).",
            notes="Line: “If the joke requires HR subtitles, maybe skip.”",
        ),
        SlideSpec(
            kind="image",
            title="Meme break (original): ‘Asalam o Alaikum’ awkward greeting",
            bullets=[],
            image_path=salam,
            image_caption="Original, created for this presentation (safe parody of a trending greeting reaction).",
            notes="Line: “When your joke enters the room and everyone suddenly becomes polite.”",
        ),
        SlideSpec(
            kind="image",
            title="Meme break (original): dramatic ‘fire’ reaction (censored)",
            bullets=[],
            image_path=fire,
            image_caption="Original, created for this presentation (censored dramatic reaction energy; no obscene phrase).",
            notes="I can’t include the obscene phrase request. Use this as: ‘When a “small joke” becomes a big incident.’",
        ),
        SlideSpec(
            title="Ethical joke survival checklist",
            bullets=[
                "Is it respectful? (no identity targets, no humiliation)",
                "Is this the right place & audience?",
                "Would I say it with my name on a screenshot?",
                "If any answer is ‘no’… exit the joke immediately",
            ],
            notes="Add: “If you hesitate, that’s your ethics doing pushups.”",
        ),
        SlideSpec(
            title="Final takeaway",
            bullets=[
                "Humor is powerful",
                "Ethics are more powerful",
                "Smart people tell jokes; wise people know when to stop",
            ],
            notes="Close upbeat. Invite questions.",
        ),
        SlideSpec(
            title="References (selected)",
            bullets=[
                "Cooper, C. D. (2008). *Journal of Managerial Psychology* — workplace humor as social lubricant",
                "Edmondson, A. (1999). *Administrative Science Quarterly* — psychological safety",
                "Ford, T. E., & Ferguson, M. A. (2004). *Humor* — disparagement humor and prejudice",
                "Hodson, G., Rush, J., & MacInnis, C. C. (2010). *Group Processes & Intergroup Relations* — humor norms & prejudice",
                "Martin, R. A. (2007). *The Psychology of Humor* — humor styles",
                "Romero, E. J., & Cruthirds, K. W. (2006). *Academy of Management Perspectives* — humor at work review",
                "Robert, C., & Wilbanks, J. E. (2012). *Human Relations* — leader humor effects",
                "EEOC (U.S.). Harassment guidance (adapt to your local jurisdiction)",
            ],
            notes="If you need more references in your required format (APA/IEEE), tell me and I’ll output them.",
        ),
        SlideSpec(
            kind="quote",
            title="Thank you",
            bullets=[
                "Keep it funny. Keep it fair.",
                "Questions? (Ethically appropriate ones… please.)",
            ],
            notes="End on a smile; invite 1–2 questions.",
        ),
    ]

    # Validate asset existence early (fail with a helpful message)
    missing = [p for p in [sparrow, dog, salam, fire] if not p.exists()]
    if missing:
        raise SystemExit(
            "Missing generated image assets:\n" + "\n".join(f"- {p}" for p in missing) +
            "\n\nRun: python3 make_ppt_assets.py first."
        )

    build_deck(slides)
    print(f"Wrote: {OUTPUT_PPTX}")


if __name__ == "__main__":
    main()
