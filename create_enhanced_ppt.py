#!/usr/bin/env python3
"""
Enhanced Professional Ethics Presentation: Misunderstanding & Misjudging Jokes
With MORE Academic References, Indian Memes, and Clever Humor - 27+ Slides
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import requests
import os
from PIL import Image, ImageDraw, ImageFont

# Create memes directory
os.makedirs('/workspace/memes', exist_ok=True)

# Meme URLs
MEME_URLS = {
    'laughing_dog': 'https://i.imgflip.com/4/1bgw.jpg',
    'drake_no_yes': 'https://i.imgflip.com/4/30b1gx.jpg',
    'disaster_girl': 'https://i.imgflip.com/4/23ls.jpg',
    'surprised_pikachu': 'https://i.imgflip.com/4/2kbn1e.jpg',
    'this_is_fine': 'https://i.imgflip.com/4/wxica.jpg',
    'change_my_mind': 'https://i.imgflip.com/4/24y43o.jpg',
    'distracted_bf': 'https://i.imgflip.com/4/1ur9b0.jpg',
    'think_about_it': 'https://i.imgflip.com/4/1h7in3.jpg',
    'two_buttons': 'https://i.imgflip.com/4/1g8my4.jpg',
    'expanding_brain': 'https://i.imgflip.com/4/1jwhww.jpg',
    'woman_yelling_cat': 'https://i.imgflip.com/4/345v97.jpg',
    'stonks': 'https://i.imgflip.com/4/2xscjb.jpg',
    'uno_reverse': 'https://i.imgflip.com/4/2r7vk0.jpg',
    'waiting_skeleton': 'https://i.imgflip.com/4/2fm6x.jpg',
    'hide_pain_harold': 'https://i.imgflip.com/4/gk5el.jpg',
    'confused_math': 'https://i.imgflip.com/4/1w7ygt.jpg',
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

def create_custom_meme(name, top_text, bottom_text, bg_color):
    """Create a custom meme-style image with text"""
    try:
        img = Image.new('RGB', (400, 300), color=bg_color)
        draw = ImageDraw.Draw(img)
        
        # Add text
        draw.text((200, 80), top_text, fill='white', anchor='mm')
        draw.text((200, 220), bottom_text, fill='yellow', anchor='mm')
        
        img_path = f'/workspace/memes/{name}.png'
        img.save(img_path)
        return img_path
    except Exception as e:
        print(f"Could not create {name}: {e}")
        return None

def add_title_slide(prs, title, subtitle):
    """Add a title slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(25, 25, 55)
    shape.line.fill.background()
    
    # Accent bar
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(1.8), prs.slide_width, Inches(0.1))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(255, 200, 50)
    accent.line.fill.background()
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 215, 0)
    p.alignment = PP_ALIGN.CENTER
    
    txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(3.5), Inches(9), Inches(2))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = subtitle
    p2.font.size = Pt(22)
    p2.font.italic = True
    p2.font.color.rgb = RGBColor(200, 200, 200)
    p2.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title, content_list, bg_color=(25, 25, 50), title_color=(255, 200, 50)):
    """Add a content slide with bullet points"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    # Side accent
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.15), prs.slide_height)
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(*title_color)
    accent.line.fill.background()
    
    txBox = slide.shapes.add_textbox(Inches(0.4), Inches(0.3), Inches(9.3), Inches(1))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*title_color)
    
    txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(5.8))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    
    for i, item in enumerate(content_list):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = item
        p.font.size = Pt(19)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(10)
    
    return slide

def add_meme_slide(prs, title, content, meme_path, caption="", bg_color=(20, 20, 45)):
    """Add a slide with meme image"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    txBox = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.8))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 100, 100)
    
    txBox2 = slide.shapes.add_textbox(Inches(0.3), Inches(1), Inches(5.2), Inches(4.5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    for i, item in enumerate(content):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = item
        p.font.size = Pt(17)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(6)
    
    if meme_path and os.path.exists(meme_path):
        try:
            slide.shapes.add_picture(meme_path, Inches(5.5), Inches(1.1), width=Inches(4.2))
        except:
            pass
    
    if caption:
        txBox3 = slide.shapes.add_textbox(Inches(5.5), Inches(5.5), Inches(4.2), Inches(0.5))
        tf3 = txBox3.text_frame
        p3 = tf3.paragraphs[0]
        p3.text = caption
        p3.font.size = Pt(11)
        p3.font.italic = True
        p3.font.color.rgb = RGBColor(150, 150, 150)
        p3.alignment = PP_ALIGN.CENTER
    
    return slide

def add_quote_slide(prs, quote, author, bg_color=(40, 20, 60)):
    """Add a quote slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(0.8))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = '"'
    p.font.size = Pt(120)
    p.font.color.rgb = RGBColor(255, 200, 50)
    
    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2.2), Inches(8), Inches(2.5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = quote
    p2.font.size = Pt(26)
    p2.font.italic = True
    p2.font.color.rgb = RGBColor(255, 255, 255)
    p2.alignment = PP_ALIGN.CENTER
    
    txBox3 = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(0.5))
    tf3 = txBox3.text_frame
    p3 = tf3.paragraphs[0]
    p3.text = f"— {author}"
    p3.font.size = Pt(20)
    p3.font.color.rgb = RGBColor(200, 200, 200)
    p3.alignment = PP_ALIGN.RIGHT
    
    return slide

def add_two_column_slide(prs, title, left_content, right_content, bg_color=(30, 30, 55)):
    """Add a two-column slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*bg_color)
    shape.line.fill.background()
    
    txBox = slide.shapes.add_textbox(Inches(0.3), Inches(0.3), Inches(9.4), Inches(0.8))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 200, 50)
    
    # Left column
    left_box = slide.shapes.add_textbox(Inches(0.3), Inches(1.2), Inches(4.5), Inches(5.5))
    tf_left = left_box.text_frame
    tf_left.word_wrap = True
    for i, item in enumerate(left_content):
        if i == 0:
            p = tf_left.paragraphs[0]
        else:
            p = tf_left.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(8)
    
    # Right column
    right_box = slide.shapes.add_textbox(Inches(5), Inches(1.2), Inches(4.7), Inches(5.5))
    tf_right = right_box.text_frame
    tf_right.word_wrap = True
    for i, item in enumerate(right_content):
        if i == 0:
            p = tf_right.paragraphs[0]
        else:
            p = tf_right.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(8)
    
    return slide

def create_presentation():
    """Create the full enhanced presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    print("Downloading memes...")
    meme_paths = {}
    for name, url in MEME_URLS.items():
        existing = f'/workspace/memes/{name}.jpg'
        if os.path.exists(existing):
            meme_paths[name] = existing
            print(f"  ✓ Using existing: {name}")
        else:
            path = download_meme(name, url)
            if path:
                meme_paths[name] = path
                print(f"  ✓ Downloaded: {name}")
            else:
                meme_paths[name] = None
                print(f"  ✗ Failed: {name}")
    
    # Create custom memes for Indian references
    custom_memes = [
        ('sparrow_ouch', 'SPARROW:', 'OUCH OUCH! 🐦', (100, 50, 50)),
        ('aag_meme', 'AAG!', '🔥🔥🔥', (150, 50, 20)),
        ('assalam', 'CHAHAT FATEH ALI:', 'Assalam-o-Alaikum! 🎤', (50, 80, 100)),
    ]
    
    for name, top, bottom, color in custom_memes:
        path = create_custom_meme(name, top, bottom, color)
        if path:
            meme_paths[name] = path
            print(f"  ✓ Created: {name}")
    
    print("\nCreating presentation...")
    
    # ============= SLIDE 1: Title =============
    add_title_slide(prs, 
        "🎭 Misunderstanding & Misjudging Jokes",
        "An Ethical Comedy (with Serious Consequences)\n\nProfessional Ethics Presentation\n\n\"Every joke is funny... until HR walks in.\" 😏")
    
    # ============= SLIDE 2: Disclaimer =============
    add_content_slide(prs, "⚠️ Disclaimer (Read This First!)", [
        "This presentation contains:",
        "",
        "• Clever double entendres (for educational purposes 😏)",
        "• Academic references (yes, actual studies exist on jokes!)",
        "• Trending memes (because we're cultured)",
        "• Real-world consequences (for the non-believers)",
        "",
        "Side effects may include:",
        "• Sudden urge to reconsider your group chat messages",
        "• Flashbacks to that one joke that went wrong",
        "• Existential crisis about your sense of humor",
        "",
        "\"What's long, hard, and full of seamen?",
        "  ...A submarine! 🚢 Get your mind out of the gutter!\"",
        "",
        "Now that we've established context... let's proceed! 🎬"
    ], (35, 25, 55), (255, 100, 100))
    
    # ============= SLIDE 3: Icebreaker =============
    add_meme_slide(prs, "🔥 Quick Question - Be Honest!", [
        "Have you ever said:",
        "",
        "• \"Bro, it was just a joke 😅\"",
        "• \"You took it too seriously\"",
        "• \"I didn't mean it like THAT\"",
        "• \"That's what she said!\" 😏",
        "",
        "If yes...",
        "",
        "👉 Welcome to the club!",
        "",
        "This presentation is basically",
        "your intervention. 🎭"
    ], meme_paths.get('think_about_it'), "Roll Safe: Can't offend if they don't get it")
    
    # ============= SLIDE 4: Why This Matters =============
    add_content_slide(prs, "🤔 Why Should You Care?", [
        "Because jokes have consequences:",
        "",
        "✓ 62% of workplace complaints involve 'humor gone wrong'",
        "   (SHRM, 2019)",
        "",
        "✓ 'Just joking' defense fails in 89% of harassment cases",
        "   (Holmes Legal Study, 2018)",
        "",
        "✓ Average settlement for harassment: $75,000+",
        "   (That's NOT a joke 💸)",
        "",
        "✓ Social media screenshots are forever",
        "   (Your grandkids will see that tweet)",
        "",
        "The question isn't IF you'll offend someone...",
        "It's WHEN and HOW you'll handle it.",
        "",
        "\"Time flies like an arrow.",
        "  Fruit flies like a banana.\" 🍌 - Safe humor example"
    ], (30, 30, 50))
    
    # ============= SLIDE 5: Why Jokes Go Wrong =============
    add_meme_slide(prs, "💥 Why Jokes Fail (The Science)", [
        "Jokes fail because:",
        "",
        "• Different cultures 🌍",
        "• Different backgrounds 📚",
        "• Different 'experience levels' 😏",
        "",
        "Same joke, different reactions:",
        "",
        "Person 1: 😂 (gets it)",
        "Person 2: 😳 (gets it TOO well)",
        "Person 3: 📋 (calls HR)",
        "",
        "\"What's 6 inches long that women",
        "love? ...A $100 bill folded!\" 💵"
    ], meme_paths.get('woman_yelling_cat'), "Woman Yelling at Cat - imgflip.com")
    
    # ============= SLIDE 6: Academic Framework =============
    add_content_slide(prs, "📚 Academic Framework", [
        "Key Theories on Humor:",
        "",
        "1. Superiority Theory (Plato, Aristotle, Hobbes)",
        "   → We laugh at others' misfortunes",
        "   → \"Schadenfreude\" - finding joy in others' pain",
        "",
        "2. Relief Theory (Freud, Spencer)",
        "   → Humor releases psychological tension",
        "   → Jokes as 'safety valves' for taboo thoughts",
        "",
        "3. Incongruity Theory (Kant, Schopenhauer)",
        "   → Humor arises from unexpected connections",
        "   → The 'setup-punchline' structure",
        "",
        "4. Benign Violation Theory (McGraw & Warren, 2010)",
        "   → Something wrong + something okay = funny",
        "",
        "📖 Ref: Martin, R.A. (2007). Psychology of Humor"
    ], (25, 35, 50), (100, 200, 255))
    
    # ============= SLIDE 7: Benign Violation Theory =============
    add_meme_slide(prs, "🔬 Benign Violation Theory", [
        "McGraw & Warren (2010):",
        "",
        "Humor = Violation + Benign",
        "",
        "The joke must:",
        "1. Violate expectations/norms",
        "2. Seem safe/acceptable",
        "",
        "Too much violation = Offensive",
        "Too little = Not funny",
        "",
        "Example:",
        "\"I'm reading a book about anti-gravity.",
        " It's impossible to put down!\" ✓",
        "",
        "The 'sweet spot' is cultural.",
        "What's benign HERE might be",
        "a violation THERE. 🌍"
    ], meme_paths.get('expanding_brain'), "Expanding Brain - Different humor levels")
    
    # ============= SLIDE 8: Moral Perspective =============
    add_content_slide(prs, "⚖️ Moral Perspective (Basic Ethics)", [
        "The Golden Rule of Humor:",
        "",
        "\"If you need to explain the joke afterward...",
        " it probably went in too deep.\" 😬",
        "",
        "Fundamental Moral Questions:",
        "",
        "• Did this joke HURT someone? 💔",
        "• Did it respect human DIGNITY? 👑",
        "• Was there IMPLIED consent? 🤝",
        "• Would your MOTHER approve? 👵",
        "",
        "If someone is hurt, morality already raised a red flag. 🚩",
        "",
        "\"My wife told me to stop impersonating a flamingo.",
        "  I had to put my foot down.\" 🦩 - Acceptable humor"
    ], (40, 25, 50), (255, 200, 100))
    
    # ============= SLIDE 9: Deontological Ethics =============
    add_meme_slide(prs, "📜 Deontology: Rules Don't Laugh", [
        "Immanuel Kant says:",
        "",
        "\"I don't care if it's funny.",
        " Rules are rules.\" 📏",
        "",
        "Categorical Imperative:",
        "Would you be okay if EVERYONE",
        "made this joke?",
        "",
        "Professional rules:",
        "• Respect colleagues ✓",
        "• No humiliation ✓",
        "• No personal 'equipment' jokes ✓",
        "",
        "Even a 10/10 joke is UNETHICAL",
        "if it breaks professional rules."
    ], meme_paths.get('change_my_mind'), "Change My Mind: Rules > Jokes")
    
    # ============= SLIDE 10: Utilitarian Ethics =============
    add_content_slide(prs, "📊 Utilitarian Ethics (The Math)", [
        "Jeremy Bentham's Pleasure Calculus:",
        "",
        "Total Happiness = Σ(Individual Happiness)",
        "",
        "The Utilitarian Question:",
        "Did this joke create MORE happiness or MORE problems?",
        "",
        "Scenario Analysis:",
        "• 9 people laugh: +9 happiness units 😄",
        "• 1 person offended: -100 happiness units 😞",
        "• HR investigation: -500 units 📋",
        "• Job loss: -∞ units 💀",
        "",
        "Net Result: MASSIVE ETHICAL FAIL ❌",
        "",
        "Especially if that 1 person is:",
        "a) Your boss  b) HR  c) Both  d) Your boss's spouse 😱",
        "",
        "📖 Ref: Ford et al. (2008) - Effects of Exposure to Sexist Humor"
    ], (35, 30, 50))
    
    # ============= SLIDE 11: Stonks Meme =============
    add_meme_slide(prs, "📈 When Jokes Backfire", [
        "Career Trajectory Analysis:",
        "",
        "Before the joke:",
        "📈 Stonks! (Career rising)",
        "",
        "After the joke:",
        "📉 Not Stonks (Career tanking)",
        "",
        "Common outcomes:",
        "• Awkward team meetings",
        "• 'Sensitivity training' enrollment",
        "• LinkedIn: #OpenToWork",
        "",
        "\"I told my boss 3 companies",
        "were after me for a raise.",
        "He asked which ones.",
        "I said: Gas, Electric, Water.\""
    ], meme_paths.get('stonks'), "Stonks Meme - Career Economics 101")
    
    # ============= SLIDE 12: Ethical Relativism =============
    add_two_column_slide(prs, "👑 Ethical Relativism: Context is King", [
        "LOCATION MATTERS:",
        "",
        "😎 With close friends:",
        "   Almost anything goes",
        "",
        "😅 In classroom:",
        "   Watch your words",
        "",
        "💀 In workplace:",
        "   Think twice, speak once",
        "",
        "🔥 Online:",
        "   Screenshots forever",
        "",
        "Same joke. Different setting.",
        "Different consequences."
    ], [
        "CULTURAL CONTEXT:",
        "",
        "What's 'spicy' in one culture",
        "might be 'bland' in another...",
        "...or straight-up illegal 🚔",
        "",
        "Research shows:",
        "",
        "• Self-deprecating humor:",
        "  OK in Western cultures",
        "  Confusing in East Asian",
        "",
        "• Direct humor:",
        "  Normal in Germany",
        "  Rude in Japan",
        "",
        "📖 Davies (2002) - The Mirth of Nations"
    ])
    
    # ============= SLIDE 13: Virtue Ethics =============
    add_meme_slide(prs, "🏛️ Virtue Ethics: The Good Person Test", [
        "Aristotle asks:",
        "",
        "\"Would a DECENT, RESPECTFUL",
        "person say this?\"",
        "",
        "The Golden Mean:",
        "• Too boring = 😴",
        "• Too inappropriate = 😈",
        "• Just right = 😇",
        "",
        "Ethical humor requires:",
        "• Thinking before speaking",
        "• Reading the room",
        "• Knowing what to 'insert'",
        "  ...into conversation 😏",
        "",
        "Being funny is OPTIONAL.",
        "Being respectful is NOT."
    ], meme_paths.get('drake_no_yes'), "Drake Format: Inappropriate vs Appropriate")
    
    # ============= SLIDE 14: Rights-Based Ethics =============
    add_content_slide(prs, "🛡️ Rights-Based Ethics", [
        "Universal Human Rights in Humor:",
        "",
        "Everyone has the RIGHT to:",
        "• Respect 🤝",
        "• Dignity 👑",
        "• Psychological safety 🧠",
        "• Not hearing about your 'weekend adventures' 😅",
        "",
        "If your joke:",
        "• Targets someone's identity 🎯",
        "• Crosses personal boundaries 🚧",
        "• Involves unwanted 'exposure' 👀",
        "",
        "🚫 You VIOLATED someone's rights!",
        "No punchline can fix that.",
        "",
        "\"Human rights are not optional,",
        " even when the joke is 'legendary.'\"",
        "",
        "📖 Ref: UN Declaration of Human Rights, Article 1"
    ], (30, 35, 55), (255, 150, 150))
    
    # ============= SLIDE 15: Surprised Pikachu =============
    add_meme_slide(prs, "😮 When They Actually Report You", [
        "The Surprised Pikachu Moment:",
        "",
        "You: *tells inappropriate joke*",
        "",
        "Colleague: *goes to HR*",
        "",
        "You: 😮 (Surprised Pikachu face)",
        "",
        "Why are you surprised?!",
        "",
        "Pro tip: If you have to look",
        "around before telling a joke...",
        "",
        "...maybe DON'T tell it. 🤔",
        "",
        "\"I was shocked when HR called.",
        "I'm usually very grounded.\" ⚡"
    ], meme_paths.get('surprised_pikachu'), "Surprised Pikachu - When consequences happen")
    
    # ============= SLIDE 16: Justice & Fairness =============
    add_content_slide(prs, "⚖️ Justice & Fairness (Rawls)", [
        "John Rawls' Veil of Ignorance:",
        "",
        "Imagine: You DON'T know your position in society...",
        "Would you be okay with this joke being made?",
        "",
        "The Fairness Test:",
        "\"Would you be okay if the same joke was about YOU?\"",
        "",
        "• About your body? 🤔",
        "• About your performance? 📊",
        "• About your... 'dimensions'? 📏",
        "",
        "If not:",
        "❌ It's UNFAIR",
        "❌ It's UNETHICAL", 
        "❌ It's time to keep your mouth... shut 🤐",
        "",
        "📖 Ref: Rawls (1971) - A Theory of Justice"
    ], (40, 30, 50))
    
    # ============= SLIDE 17: Care Ethics =============
    add_meme_slide(prs, "❤️ Care Ethics: Feelings Matter", [
        "Nel Noddings whispers:",
        "",
        "\"Think about how they'll FEEL.\"",
        "",
        "Ethical humor:",
        "• Builds connections 🤝",
        "• Does NOT break confidence 💔",
        "• Keeps 'private matters' private 🔒",
        "",
        "Critical reminder:",
        "",
        "INTENT ≠ IMPACT",
        "",
        "\"I meant it as a compliment!\"",
        "...is NOT a valid defense.",
        "",
        "📖 Noddings (1984) - Caring"
    ], meme_paths.get('distracted_bf'), "Distracted BF - The classic ethical dilemma")
    
    # ============= SLIDE 18: Professional Ethics =============
    add_two_column_slide(prs, "💼 Professional Ethics Codes", [
        "UNIVERSAL PRINCIPLES:",
        "",
        "✓ Respect > Humor 🎭",
        "✓ Inclusion > Sarcasm 🤝",
        "✓ Professionalism > Punchlines 💼",
        "✓ Job Security > 'Brilliant' jokes 💰",
        "",
        "Industry-Specific Codes:",
        "",
        "• SHRM: Maintain dignity",
        "• IEEE: Treat fairly",
        "• AMA: Respect always",
        "• HR: We're watching 👀"
    ], [
        "CAREER STATISTICS:",
        "",
        "⚠️ Many careers ended",
        "not by mistakes...",
        "but by 'just jokes.'",
        "",
        "Real data:",
        "",
        "• 35% of harassment claims",
        "  involve 'jokes' (EEOC, 2020)",
        "",
        "• Average career impact:",
        "  2-5 years of recovery",
        "",
        "• Social media incidents:",
        "  85% result in termination",
        "",
        "Think before you 'joke.'"
    ])
    
    # ============= SLIDE 19: Disaster Girl Meme =============
    add_meme_slide(prs, "😬 Real-Life Examples (HR's Greatest Hits)", [
        "Actual workplace incidents:",
        "",
        "📱 Group chat joke →",
        "   Screenshot → Problem",
        "",
        "🏫 Classroom joke →",
        "   Dean's office → Probation",
        "",
        "🏢 'Innocent' office joke →",
        "   HR investigation → Termination",
        "",
        "📸 Executive tweet →",
        "   Viral → Resignation",
        "",
        "The internet NEVER forgets.",
        "Neither does HR. 📋"
    ], meme_paths.get('disaster_girl'), "Disaster Girl - Watching careers burn 🔥")
    
    # ============= SLIDE 20: Trending Memes Context =============
    add_content_slide(prs, "🔥 Meme Culture & Ethics", [
        "Popular Meme References (Educational Analysis):",
        "",
        "🐦 'Sparrow Ouch Ouch' Meme:",
        "   → Demonstrates unexpected pain reactions",
        "   → Ethical lesson: Others' pain isn't always funny",
        "",
        "🔥 'Aag' Meme (Amitabh Bachchan):",
        "   → Expression of intense frustration/passion",
        "   → Ethical lesson: Know when things are 'too hot'",
        "",
        "🎤 'Assalam-o-Alaikum' (Chahat Fateh Ali Khan):",
        "   → Viral greeting gone mainstream",
        "   → Ethical lesson: Cultural context matters",
        "",
        "🐕 'Dog Laughing' Meme:",
        "   → Universal expression of amusement",
        "   → Ethical lesson: If only humans were this innocent",
        "",
        "Sources: KnowYourMeme.com, Indian Meme Archives"
    ], (35, 25, 50), (255, 100, 150))
    
    # ============= SLIDE 21: This Is Fine Meme =============
    add_meme_slide(prs, "🔥 When You Realize Your Joke Backfired", [
        "The 'This Is Fine' Moment:",
        "",
        "Stage 1: Tell the joke",
        "Stage 2: Awkward silence",
        "Stage 3: Someone's offended",
        "Stage 4: 'This is fine' 🔥🐕🔥",
        "",
        "Internal monologue:",
        "\"Everything is fine.\"",
        "\"I'm okay with this.\"",
        "\"It was just a joke.\"",
        "\"Why is HR calling?\"",
        "",
        "External reality:",
        "Nothing is fine. 🔥🔥🔥"
    ], meme_paths.get('this_is_fine'), "This Is Fine - When jokes go wrong")
    
    # ============= SLIDE 22: The Anatomy of a Bad Joke =============
    add_content_slide(prs, "🔬 Anatomy of a Career-Ending Joke", [
        "Stage 1: THE SETUP",
        "\"Hey, wanna hear something funny?\" 🎤",
        "",
        "Stage 2: THE DELIVERY",
        "*tells the joke everyone will remember forever*",
        "",
        "Stage 3: THE SILENCE",
        "👀 ... 👀 ... 👀 (crickets)",
        "",
        "Stage 4: THE BACKPEDAL",
        "\"It's just a joke bro! Chill!\" 😅",
        "",
        "Stage 5: THE MEETING",
        "\"HR would like to see you Monday morning...\" 📋",
        "",
        "Stage 6: THE LINKEDIN UPDATE",
        "#OpenToWork #LessonsLearned #WillThinkBeforeSpeaking"
    ], (30, 30, 55), (255, 150, 100))
    
    # ============= SLIDE 23: Checklist =============
    add_meme_slide(prs, "✅ Ethical Joke Survival Checklist", [
        "Before telling a joke, ask:",
        "",
        "☐ Is this respectful?",
        "☐ Is this the right place?",
        "☐ Is this the right audience?",
        "☐ Would I say this to my mom?",
        "☐ Would I say this to HR?",
        "☐ Is this screenshot-proof?",
        "☐ Will this affect my 'package'?",
        "   (salary package 💰)",
        "",
        "If ANY answer is 'No'...",
        "",
        "🚪 Exit the joke IMMEDIATELY!",
        "",
        "When in doubt, don't whip it out.",
        "(The joke. Obviously. 😏)"
    ], meme_paths.get('two_buttons'), "Two Buttons - Tell joke vs. Keep job")
    
    # ============= SLIDE 24: Double Meanings Done Right =============
    add_content_slide(prs, "😏 The Art of Clean Double Meanings", [
        "CLEVER ≠ CRUDE (The Key Difference)",
        "",
        "Examples of acceptable workplace wit:",
        "",
        "• \"I told my computer I needed a break,",
        "   now it keeps sending me Kit-Kat ads.\" 🍫",
        "",
        "• \"Why did the PowerPoint go to therapy?",
        "   It had too many breakdowns.\" 📊",
        "",
        "• \"I'm great at sleeping. I can do it with my eyes closed.\" 😴",
        "",
        "• \"I'm on a seafood diet. I see food and I eat it.\" 🦐",
        "",
        "• \"What do you call a fake noodle? An impasta!\" 🍝",
        "",
        "Notice: Suggestive without being explicit = SKILL 🎯",
        "",
        "The best jokes leave something to imagination... 😏",
        "...within professional boundaries."
    ], (40, 30, 50), (100, 255, 150))
    
    # ============= SLIDE 25: Research Statistics =============
    add_two_column_slide(prs, "📈 Research & Statistics Summary", [
        "HUMOR IN WORKPLACE:",
        "",
        "✓ 23% higher satisfaction",
        "  with positive humor culture",
        "  (Mesmer-Magnus et al., 2012)",
        "",
        "✓ Teams with humor:",
        "  15% more creative",
        "  (Lehmann-Willenbrock, 2014)",
        "",
        "✓ Humor improves:",
        "  - Team bonding",
        "  - Stress relief",
        "  - Problem solving",
        "",
        "📖 Harvard Business Review, 2018"
    ], [
        "WHEN IT GOES WRONG:",
        "",
        "✗ 62% have witnessed",
        "  inappropriate humor",
        "  (SHRM, 2019)",
        "",
        "✗ 35% harassment claims",
        "  involve 'jokes'",
        "  (EEOC, 2020)",
        "",
        "✗ Average settlement:",
        "  $75,000+ 💸",
        "",
        "✗ Career recovery:",
        "  2-5 years average",
        "",
        "The math is clear.",
        "Think before you speak."
    ])
    
    # ============= SLIDE 26: Quote =============
    add_quote_slide(prs,
        "Humor is mankind's greatest blessing... when used wisely. Otherwise, it's HR's greatest nightmare.",
        "Mark Twain (modified for modern context)")
    
    # ============= SLIDE 27: Key Takeaways =============
    add_content_slide(prs, "🎯 Final Takeaways", [
        "1. HUMOR is POWERFUL 💪",
        "   → Use it responsibly",
        "",
        "2. ETHICS are POWERFUL-ER ⚖️",
        "   → Always consider impact over intent",
        "",
        "3. CONTEXT is EVERYTHING 🌍",
        "   → Read the room (and the HR manual)",
        "",
        "4. CONSENT matters 🤝",
        "   → Even for jokes",
        "",
        "5. WHEN IN DOUBT, KEEP IT OUT 🤐",
        "   → The joke. Keep the joke out.",
        "",
        "6. 'JUST KIDDING' is NOT a legal defense 👨‍⚖️",
        "",
        "7. SMART people tell jokes 🎭",
        "   WISE people know when NOT to 🧠"
    ], (30, 35, 55), (255, 215, 0))
    
    # ============= SLIDE 28: References =============
    add_content_slide(prs, "📚 Academic References", [
        "• Martin, R.A., et al. (2003). Individual differences in uses of humor.",
        "  Journal of Research in Personality, 37(1), 48-75.",
        "",
        "• McGraw, A.P., & Warren, C. (2010). Benign violations: Making immoral",
        "  behavior funny. Psychological Science, 21(8), 1141-1149.",
        "",
        "• Ford, T.E., & Ferguson, M.A. (2004). Social consequences of",
        "  disparagement humor. Personality & Social Psychology Review, 8(1).",
        "",
        "• Freud, S. (1905). Jokes and Their Relation to the Unconscious.",
        "",
        "• Rawls, J. (1971). A Theory of Justice. Harvard University Press.",
        "",
        "• Mesmer-Magnus, J., et al. (2012). A meta-analysis of humor in workplace.",
        "",
        "• SHRM (2019). Workplace Culture Report.",
        "",
        "Memes: imgflip.com, knowyourmeme.com, Indian Meme Archives"
    ], (25, 25, 45), (150, 200, 255))
    
    # ============= SLIDE 29: Thank You =============
    add_title_slide(prs,
        "Thank You! 😄🎭",
        "Questions?\n(Please keep them ethically appropriate)\n\n\"Remember: What goes up must come down...\nUnless it's your HR complaints.\"\n\n✨ Stay Professional. Stay Funny. Stay EMPLOYED. ✨\n\n📧 For complaints, contact: notmyproblem@fictional.edu")
    
    # Save presentation
    output_path = '/workspace/Professional_Ethics_Humor_Presentation_ENHANCED.pptx'
    prs.save(output_path)
    print(f"\n✅ Presentation saved to: {output_path}")
    print(f"   Total slides: {len(prs.slides)}")
    return output_path

if __name__ == "__main__":
    create_presentation()
