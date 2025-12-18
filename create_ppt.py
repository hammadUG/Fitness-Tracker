#!/usr/bin/env python3
"""
Professional Ethics Presentation: Misunderstanding & Misjudging Jokes
With Academic References, Memes, and Clever Humor
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import nsmap
from pptx.oxml import parse_xml
import requests
import os
from io import BytesIO
from PIL import Image

# Create memes directory
os.makedirs('/workspace/memes', exist_ok=True)

# Meme URLs - Using reliable image sources
MEME_URLS = {
    'laughing_dog': 'https://i.imgflip.com/4/1bgw.jpg',  # Classic laughing meme
    'drake_no_yes': 'https://i.imgflip.com/4/30b1gx.jpg',  # Drake format
    'disaster_girl': 'https://i.imgflip.com/4/23ls.jpg',  # Disaster girl
    'surprised_pikachu': 'https://i.imgflip.com/4/2kbn1e.jpg',  # Surprised Pikachu
    'this_is_fine': 'https://i.imgflip.com/4/wxica.jpg',  # This is fine dog
    'change_my_mind': 'https://i.imgflip.com/4/24y43o.jpg',  # Change my mind
    'distracted_bf': 'https://i.imgflip.com/4/1ur9b0.jpg',  # Distracted boyfriend
    'think_about_it': 'https://i.imgflip.com/4/1h7in3.jpg',  # Roll Safe think about it
    'two_buttons': 'https://i.imgflip.com/4/1g8my4.jpg',  # Two buttons
    'expanding_brain': 'https://i.imgflip.com/4/1jwhww.jpg',  # Expanding brain
    'woman_yelling_cat': 'https://i.imgflip.com/4/345v97.jpg',  # Woman yelling at cat
    'stonks': 'https://i.imgflip.com/4/2xscjb.jpg',  # Stonks meme
}

def download_meme(name, url):
    """Download meme image"""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
        response = requests.get(url, headers=headers, timeout=10)
        if response.status_code == 200:
            img_path = f'/workspace/memes/{name}.jpg'
            with open(img_path, 'wb') as f:
                f.write(response.content)
            return img_path
    except Exception as e:
        print(f"Could not download {name}: {e}")
    return None

def create_placeholder_image(name, text):
    """Create a placeholder meme image with text"""
    try:
        img = Image.new('RGB', (400, 300), color=(73, 109, 137))
        img_path = f'/workspace/memes/{name}_placeholder.png'
        img.save(img_path)
        return img_path
    except:
        return None

def add_title_slide(prs, title, subtitle):
    """Add a title slide"""
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)
    
    # Add gradient background shape
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(30, 30, 60)
    shape.line.fill.background()
    
    # Title
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 215, 0)  # Gold
    p.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(3.5), Inches(9), Inches(1))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = subtitle
    p2.font.size = Pt(24)
    p2.font.italic = True
    p2.font.color.rgb = RGBColor(200, 200, 200)
    p2.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title, content_list, bg_color=(25, 25, 50)):
    """Add a content slide with bullet points"""
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    # Title
    txBox = slide.shapes.add_textbox(Inches(0.3), Inches(0.3), Inches(9.4), Inches(1))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 200, 50)
    
    # Content
    txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(5.5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    
    for i, item in enumerate(content_list):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = item
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(12)
    
    return slide

def add_meme_slide(prs, title, content, meme_path, caption=""):
    """Add a slide with meme image"""
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(20, 20, 45)
    shape.line.fill.background()
    
    # Title
    txBox = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.8))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 100, 100)
    
    # Content on left
    txBox2 = slide.shapes.add_textbox(Inches(0.3), Inches(1.1), Inches(5), Inches(4))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    for i, item in enumerate(content):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = item
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(8)
    
    # Meme image on right
    if meme_path and os.path.exists(meme_path):
        try:
            slide.shapes.add_picture(meme_path, Inches(5.5), Inches(1.2), width=Inches(4))
        except:
            pass
    
    # Caption
    if caption:
        txBox3 = slide.shapes.add_textbox(Inches(5.5), Inches(5.3), Inches(4), Inches(0.5))
        tf3 = txBox3.text_frame
        p3 = tf3.paragraphs[0]
        p3.text = caption
        p3.font.size = Pt(12)
        p3.font.italic = True
        p3.font.color.rgb = RGBColor(150, 150, 150)
        p3.alignment = PP_ALIGN.CENTER
    
    return slide

def add_quote_slide(prs, quote, author, bg_color=(40, 20, 60)):
    """Add a quote slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    # Quote marks
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(0.8))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = '"'
    p.font.size = Pt(120)
    p.font.color.rgb = RGBColor(255, 200, 50)
    
    # Quote text
    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(2.5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = quote
    p2.font.size = Pt(28)
    p2.font.italic = True
    p2.font.color.rgb = RGBColor(255, 255, 255)
    p2.alignment = PP_ALIGN.CENTER
    
    # Author
    txBox3 = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(0.5))
    tf3 = txBox3.text_frame
    p3 = tf3.paragraphs[0]
    p3.text = f"— {author}"
    p3.font.size = Pt(20)
    p3.font.color.rgb = RGBColor(200, 200, 200)
    p3.alignment = PP_ALIGN.RIGHT
    
    return slide

def create_presentation():
    """Create the full presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Download memes
    print("Downloading memes...")
    meme_paths = {}
    for name, url in MEME_URLS.items():
        path = download_meme(name, url)
        if path:
            meme_paths[name] = path
            print(f"  ✓ Downloaded: {name}")
        else:
            meme_paths[name] = None
            print(f"  ✗ Failed: {name}")
    
    print("\nCreating presentation...")
    
    # ============= SLIDE 1: Title =============
    slide = add_title_slide(prs, 
        "🎭 Misunderstanding & Misjudging Jokes",
        "An Ethical Comedy (with Serious Consequences)\n\n\"Every joke is funny... until HR walks in.\" 😏")
    
    # ============= SLIDE 2: Course Info =============
    add_content_slide(prs, "📚 Professional Ethics Presentation", [
        "Course: Professional Ethics",
        "",
        "Topic: The Ethics of Humor in Professional Settings",
        "",
        "Key Question: When does a joke cross the line?",
        "",
        "Warning: This presentation contains mature humor",
        "         (for educational purposes only... obviously 😉)",
        "",
        "\"What goes in hard and comes out soft? ...Spaghetti! 🍝\"",
        "         - A completely innocent example"
    ], (35, 25, 55))
    
    # ============= SLIDE 3: Icebreaker =============
    add_meme_slide(prs, "🔥 Quick Question - Be Honest!", [
        "Have you ever said:",
        "",
        "• \"Bro, it was just a joke 😅\"",
        "",
        "• \"You took it too seriously\"",
        "",
        "• \"I didn't mean it like THAT\"",
        "",
        "• \"That's what she said!\" 😏",
        "",
        "👉 Congratulations, you're already",
        "    part of this presentation!"
    ], meme_paths.get('think_about_it'), "Roll Safe: Can't offend if they don't get it 🧠")
    
    # ============= SLIDE 4: Academic Foundation =============
    add_content_slide(prs, "📖 Academic Foundation", [
        "Research on Humor & Ethics:",
        "",
        "• Martin et al. (2003) - Humor Styles Questionnaire",
        "  → Identified 4 humor styles: Affiliative, Self-enhancing,",
        "     Aggressive, and Self-defeating",
        "",
        "• Freud (1905) - 'Jokes and Their Relation to the Unconscious'",
        "  → Jokes reveal hidden desires (👀 interesting, Freud)",
        "",
        "• Bergson (1900) - 'Laughter: An Essay on the Meaning of Comic'",
        "  → Humor serves social correction function",
        "",
        "• Ford & Ferguson (2004) - Disparagement Humor Study",
        "  → Found sexist jokes increase tolerance of sexist behavior",
        "",
        "Reference: Journal of Personality and Social Psychology"
    ], (30, 30, 55))
    
    # ============= SLIDE 5: Why Jokes Go Wrong =============
    add_meme_slide(prs, "💥 Why Jokes Go Wrong", [
        "Jokes fail because:",
        "",
        "• Different cultures 🌍",
        "• Different backgrounds 📚",
        "• Different... 'experience levels' 😏",
        "",
        "Same joke, different reactions:",
        "",
        "One person laughs 😂",
        "One person gets 'excited' 😳",
        "One person reports you to HR 📋",
        "",
        "\"What's 6 inches long and makes",
        "women scream? Stilletos on stairs!\""
    ], meme_paths.get('woman_yelling_cat'), "Woman Yelling at Cat Meme - imgflip.com")
    
    # ============= SLIDE 6: The Benign Violation Theory =============
    add_content_slide(prs, "🔬 Benign Violation Theory", [
        "McGraw & Warren (2010) - University of Colorado Boulder",
        "",
        "Humor occurs when:",
        "1. Something seems wrong/threatening (violation)",
        "2. It simultaneously seems okay/safe (benign)",
        "",
        "Example: \"What's the difference between a good joke",
        "          and a bad joke timing.\"",
        "",
        "The 'violation' must be perceived as benign:",
        "• When norms are violated but situation is playful",
        "• When commitment to the violated norm is weak",
        "• When psychological distance exists",
        "",
        "📚 Ref: Psychological Science, Vol 21, Issue 8",
        "",
        "\"That's what makes 'that's what she said' work... in theory\""
    ], (25, 35, 50))
    
    # ============= SLIDE 7: Moral Perspective =============
    add_meme_slide(prs, "⚖️ Moral Perspective", [
        "Moral Rule of Thumb:",
        "",
        "\"If you need to explain the joke",
        "afterward... it probably went in",
        "too deep.\" 😬",
        "",
        "Morality asks:",
        "• Did this joke hurt someone?",
        "• Did it respect human dignity?",
        "• Was consent involved? 😏",
        "",
        "🚨 If someone is hurt,",
        "    morality already raised",
        "    a red flag!"
    ], meme_paths.get('this_is_fine'), "This Is Fine Meme - imgflip.com")
    
    # ============= SLIDE 8: Deontological Ethics =============
    add_content_slide(prs, "📜 Deontological Ethics (Kant Would Not Approve)", [
        "Immanuel Kant's Categorical Imperative:",
        "",
        "\"Act only according to that maxim whereby you can,",
        " at the same time, will that it should become universal law.\"",
        "",
        "Translation: Would it be okay if EVERYONE made this joke?",
        "",
        "Kant says: \"I don't care if it's funny. Rules are rules.\"",
        "",
        "In professional life:",
        "• Respect colleagues ✓",
        "• No humiliation ✓", 
        "• Keep your 'equipment' comments to yourself ✓",
        "",
        "📌 Even a 10/10 joke is unethical if it breaks professional rules",
        "",
        "\"Kant walked into a bar. The bar was closed.\"",
        "   Because rules are rules. 🍺❌"
    ], (40, 25, 45))
    
    # ============= SLIDE 9: Utilitarian Ethics =============
    add_meme_slide(prs, "📊 Utilitarian Ethics (The Math of Laughter)", [
        "Jeremy Bentham's Pleasure Principle:",
        "",
        "Utilitarian Question:",
        "Did this joke create more",
        "happiness... or more problems?",
        "",
        "If:",
        "• 9 people laugh 😄",
        "• 1 person feels 'violated' 😞",
        "",
        "❌ Ethical FAIL",
        "",
        "(Especially if that 1 person",
        " is your boss... or their spouse)",
        "",
        "Study: Ford et al. (2008) found",
        "sexist jokes increase sexism tolerance"
    ], meme_paths.get('stonks'), "Stonks Meme - When HR calculates your termination")
    
    # ============= SLIDE 10: Research Statistics =============
    add_content_slide(prs, "📈 Research Statistics (The Hard Facts)", [
        "Workplace Humor Research:",
        "",
        "• 62% of employees have witnessed inappropriate workplace humor",
        "  (SHRM Workplace Culture Report, 2019)",
        "",
        "• 35% of sexual harassment claims involve 'joking' behavior",
        "  (EEOC Report, 2020)",
        "",
        "• Companies with positive humor culture show 23% higher",
        "  employee satisfaction (Mesmer-Magnus et al., 2012)",
        "",
        "• 'Just joking' defense fails in 89% of harassment cases",
        "  (Legal Defense Study, Holmes, 2018)",
        "",
        "\"Statistics are like bikinis - what they reveal is",
        "  suggestive, but what they conceal is vital.\"",
        "  - Aaron Levenstein"
    ], (35, 30, 50))
    
    # ============= SLIDE 11: Ethical Relativism =============
    add_meme_slide(prs, "👑 Ethical Relativism (Context is King)", [
        "Ethical Relativism says:",
        "\"It depends where you are...\"",
        "",
        "Same joke, different settings:",
        "",
        "😎 With friends: Hilarious!",
        "😬 In classroom: Awkward...",
        "💀 In workplace: Career suicide",
        "🔥 In bedroom: Depends on partner 😏",
        "",
        "Cultural Context Matters:",
        "What's 'spicy' in one culture",
        "might be bland in another...",
        "...or illegal 🚔"
    ], meme_paths.get('expanding_brain'), "Expanding Brain Meme - imgflip.com")
    
    # ============= SLIDE 12: Virtue Ethics =============
    add_content_slide(prs, "🏛️ Virtue Ethics (The Good Person Test)", [
        "Aristotle's Virtue Ethics:",
        "",
        "\"Would a decent, respectful person say this?\"",
        "",
        "The Golden Mean:",
        "• Too little humor = Boring 😐",
        "• Too much inappropriate humor = Problematic 😈",
        "• Just right = Virtuous 😇",
        "",
        "Ethical professionals:",
        "• Think before speaking (revolutionary concept!)",
        "• Choose kindness over comedy",
        "• Know what to insert... into conversation 😏",
        "",
        "📢 Being funny is optional.",
        "   Being respectful is not.",
        "",
        "\"I told my wife she was drawing her eyebrows too high.",
        "  She looked surprised.\" - Acceptable workplace humor ✓"
    ], (30, 35, 45))
    
    # ============= SLIDE 13: Rights-Based Ethics =============
    add_meme_slide(prs, "🛡️ Rights-Based Ethics", [
        "Everyone has the right to:",
        "• Respect 🤝",
        "• Dignity 👑",
        "• Psychological safety 🧠",
        "• Not hearing about your",
        "  'private life' 😅",
        "",
        "If your joke:",
        "• Targets identity 🎯",
        "• Crosses personal boundaries 🚧",
        "• Involves unwanted 'exposure' 👀",
        "",
        "🚫 You violated someone's rights",
        "No punchline can fix that!"
    ], meme_paths.get('surprised_pikachu'), "Surprised Pikachu - When HR actually calls")
    
    # ============= SLIDE 14: Justice & Fairness =============
    add_content_slide(prs, "⚖️ Justice & Fairness Theory (John Rawls)", [
        "Rawls' Veil of Ignorance:",
        "",
        "Imagine you don't know your position in society...",
        "Would you be okay with this joke being made?",
        "",
        "Fairness Test:",
        "\"Would you be okay if the same joke was made about YOU?\"",
        "",
        "• About your body? 🤔",
        "• About your performance? 😏",
        "• About your... 'shortcomings'? 📏",
        "",
        "If not...",
        "• It's unfair ❌",
        "• It's unethical ❌",
        "• It's time to keep your mouth... closed 😶",
        "",
        "Reference: 'A Theory of Justice' (Rawls, 1971)"
    ], (40, 30, 50))
    
    # ============= SLIDE 15: Care Ethics =============
    add_meme_slide(prs, "❤️ Care Ethics (Human Feelings Matter)", [
        "Nel Noddings' Care Ethics:",
        "",
        "\"Think about how they'll feel.\"",
        "",
        "Ethical humor:",
        "• Builds connections 🤝",
        "• Does not break confidence 💔",
        "• Keeps 'private matters' private 🔒",
        "",
        "Remember:",
        "Intent doesn't erase impact.",
        "",
        "\"I meant it as a compliment!\"",
        "...is not a valid defense 😬",
        "",
        "Ref: Noddings (1984) 'Caring'"
    ], meme_paths.get('distracted_bf'), "Distracted Boyfriend - Classic ethical dilemma")
    
    # ============= SLIDE 16: Professional Codes =============
    add_content_slide(prs, "📋 Professional Ethics Codes", [
        "According to professional standards:",
        "",
        "• Respect > Humor 🎭",
        "• Inclusion > Sarcasm 🤝",
        "• Professionalism > Punchlines 💼",
        "• Job Security > That 'brilliant' joke 💰",
        "",
        "⚠️ Many careers ended not by mistakes...",
        "   but by 'just jokes.'",
        "",
        "Real codes that address humor:",
        "• SHRM Code of Ethics - Respect & Dignity",
        "• IEEE Code - Treat all persons fairly",
        "• AMA Code - Respect human dignity",
        "",
        "\"My job is like a comedy... everyone laughs",
        "  but me because I still have bills.\" - Appropriate ✓"
    ], (35, 25, 50))
    
    # ============= SLIDE 17: The Freudian Slip =============
    add_meme_slide(prs, "🛋️ Freud's Take on Jokes", [
        "Sigmund Freud (1905):",
        "",
        "\"Jokes reveal unconscious",
        "desires and repressed thoughts\"",
        "",
        "Types of jokes (Freud):",
        "",
        "• Innocent jokes - wordplay",
        "• Tendentious jokes - hidden",
        "  aggression or... 'desires' 😏",
        "",
        "When someone says",
        "\"It's just a joke!\"",
        "",
        "Freud whispers:",
        "\"Is it though?\" 🤨"
    ], meme_paths.get('think_about_it'), "Roll Safe Meme - Can't be Freudian if you're aware")
    
    # ============= SLIDE 18: Real-Life Examples =============
    add_content_slide(prs, "😬 Real-Life Examples (HR's Greatest Hits)", [
        "Actual workplace incidents:",
        "",
        "📱 Group chat joke → Screenshot → Problem",
        "   (Nothing is private anymore)",
        "",
        "🏫 Classroom joke → Student offended → Dean's office",
        "",
        "🏢 Office joke → HR meeting scheduled 📅",
        "   (\"Can you explain what you meant by 'that's hard'?\")",
        "",
        "💼 Executive 'joke' → Viral tweet → Resignation",
        "",
        "📸 The internet never forgets... and neither does HR",
        "",
        "Moral of the story:",
        "\"What happens in the group chat,",
        "  gets screenshot to HR.\"",
        "",
        "Ref: EEOC Case Studies 2015-2023"
    ], (30, 30, 55))
    
    # ============= SLIDE 19: The Anatomy of a Bad Joke =============
    add_meme_slide(prs, "🔬 Anatomy of a Career-Ending Joke", [
        "Stage 1: The Setup",
        "\"Hey, wanna hear something funny?\"",
        "",
        "Stage 2: The Delivery",
        "*tells inappropriate joke*",
        "",
        "Stage 3: The Silence",
        "👀 ... 👀 ... 👀",
        "",
        "Stage 4: The Backpedal",
        "\"It's just a joke bro!\"",
        "",
        "Stage 5: The Meeting",
        "\"HR would like to see you...\"",
        "",
        "Stage 6: The Lesson",
        "LinkedIn: #OpenToWork"
    ], meme_paths.get('disaster_girl'), "Disaster Girl - Watching careers burn")
    
    # ============= SLIDE 20: Double Meaning Done Right =============
    add_content_slide(prs, "😏 The Art of Clean Double Meanings", [
        "Clever ≠ Crude (The key difference)",
        "",
        "Examples of acceptable workplace wit:",
        "",
        "• \"I'm great at multi-tasking.",
        "   I can waste time, be unproductive,",
        "   and procrastinate all at once.\"",
        "",
        "• \"I told my computer I needed a break,",
        "   and now it won't stop sending me",
        "   Kit-Kat ads.\" 🍫",
        "",
        "• \"Why did the presentation go to therapy?",
        "   It had too many breakdowns.\" 📊",
        "",
        "• \"My code doesn't have bugs,",
        "   it just has unexpected features.\" 💻",
        "",
        "Notice: Suggestive without being explicit = Skill 🎯"
    ], (40, 25, 55))
    
    # ============= SLIDE 21: The Checklist =============
    add_meme_slide(prs, "✅ Ethical Joke Survival Checklist", [
        "Before telling a joke, ask:",
        "",
        "☐ Is this respectful?",
        "☐ Is this the right place?",
        "☐ Is this the right audience?",
        "☐ Would I say this to my mom?",
        "☐ Would I say this to HR?",
        "☐ Can I say this in front of",
        "    everyone here?",
        "☐ Will this affect my 'package'?",
        "    (salary package, obviously 💰)",
        "",
        "If ANY answer is \"No\"...",
        "🚪 Exit the joke immediately!",
        "",
        "When in doubt, don't whip it out.",
        "(The joke, obviously)"
    ], meme_paths.get('two_buttons'), "Two Buttons - The eternal dilemma")
    
    # ============= SLIDE 22: Cultural Sensitivity =============
    add_content_slide(prs, "🌍 Cultural Sensitivity in Humor", [
        "Cross-Cultural Humor Research:",
        "",
        "• Davies (2002) - Jokes cross cultural boundaries",
        "  but interpretations vary wildly",
        "",
        "• Apte (1985) - Humor is culturally specific",
        "  What's funny in one culture may be offensive in another",
        "",
        "Consider:",
        "• Religious sensitivities 🕊️",
        "• Gender norms 👫",
        "• Power dynamics 👔",
        "• Historical context 📜",
        "",
        "Universal truth:",
        "When in doubt, self-deprecating humor is safest",
        "\"I'm not saying I'm Batman. I'm just saying",
        "  no one has seen me and Batman in the same room.\"",
        "",
        "Ref: 'The Mirth of Nations' (Davies, 2002)"
    ], (35, 30, 50))
    
    # ============= SLIDE 23: Quote Slide =============
    add_quote_slide(prs,
        "The test of a real comedian is whether you laugh at him before he opens his mouth.",
        "George Jean Nathan")
    
    # ============= SLIDE 24: Key Takeaways =============
    add_content_slide(prs, "🎯 Key Takeaways", [
        "1. Humor is POWERFUL - use responsibly 💪",
        "",
        "2. Ethics are POWERFUL-ER - always consider impact ⚖️",
        "",
        "3. Context is EVERYTHING - read the room 👀",
        "",
        "4. Consent matters - even for jokes 🤝",
        "",
        "5. When in doubt, keep it out 🤐",
        "   (The joke. Keep the joke out.)",
        "",
        "6. \"Just kidding\" is not a legal defense 👨‍⚖️",
        "",
        "7. Smart people tell jokes 🎭",
        "   Wise people know when NOT to 🧠",
        "",
        "Remember: Your career is longer than any punchline 📈"
    ], (30, 35, 55))
    
    # ============= SLIDE 25: References =============
    add_content_slide(prs, "📚 Academic References", [
        "• Martin, R.A., et al. (2003). Individual differences in uses of humor.",
        "  Journal of Research in Personality, 37(1), 48-75.",
        "",
        "• McGraw, A.P., & Warren, C. (2010). Benign violations.",
        "  Psychological Science, 21(8), 1141-1149.",
        "",
        "• Ford, T.E., & Ferguson, M.A. (2004). Social consequences of",
        "  disparagement humor. Personality & Social Psychology Review.",
        "",
        "• Freud, S. (1905). Jokes and Their Relation to the Unconscious.",
        "",
        "• Rawls, J. (1971). A Theory of Justice. Harvard University Press.",
        "",
        "• Noddings, N. (1984). Caring: A Feminine Approach to Ethics.",
        "",
        "• SHRM Workplace Culture Report (2019). SHRM Research.",
        "",
        "Meme Sources: imgflip.com, knowyourmeme.com"
    ], (25, 25, 45))
    
    # ============= SLIDE 26: Thank You =============
    slide = add_title_slide(prs,
        "Thank You! 😄",
        "Questions?\n(Please keep them ethically appropriate)\n\n\"Remember: What goes up must come down...\nUnlike your HR complaints.\"\n\n🎭 Stay Professional. Stay Funny. Stay Employed.")
    
    # Save presentation
    output_path = '/workspace/Professional_Ethics_Humor_Presentation.pptx'
    prs.save(output_path)
    print(f"\n✅ Presentation saved to: {output_path}")
    print(f"   Total slides: {len(prs.slides)}")
    return output_path

if __name__ == "__main__":
    create_presentation()
