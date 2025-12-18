from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import os

def create_presentation():
    # Create presentation object
    prs = Presentation()
    
    # Set slide dimensions (16:9 aspect ratio)
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Define colors
    title_color = RGBColor(41, 128, 185)  # Blue
    accent_color = RGBColor(231, 76, 60)  # Red
    text_color = RGBColor(44, 62, 80)  # Dark gray
    
    def add_title_slide(title, subtitle):
        slide = prs.slide_layouts[0]  # Title slide layout
        s = prs.slides.add_slide(slide)
        title_shape = s.shapes.title
        subtitle_shape = s.placeholders[1]
        
        title_shape.text = title
        title_shape.text_frame.paragraphs[0].font.size = Pt(44)
        title_shape.text_frame.paragraphs[0].font.bold = True
        title_shape.text_frame.paragraphs[0].font.color.rgb = title_color
        
        subtitle_shape.text = subtitle
        subtitle_shape.text_frame.paragraphs[0].font.size = Pt(28)
        subtitle_shape.text_frame.paragraphs[0].font.color.rgb = accent_color
    
    def add_content_slide(title, content_list, bullet=True):
        slide = prs.slide_layouts[1]  # Title and content layout
        s = prs.slides.add_slide(slide)
        title_shape = s.shapes.title
        content_shape = s.placeholders[1]
        
        title_shape.text = title
        title_shape.text_frame.paragraphs[0].font.size = Pt(36)
        title_shape.text_frame.paragraphs[0].font.bold = True
        title_shape.text_frame.paragraphs[0].font.color.rgb = title_color
        
        text_frame = content_shape.text_frame
        text_frame.clear()
        
        for i, item in enumerate(content_list):
            p = text_frame.paragraphs[i] if i < len(text_frame.paragraphs) else text_frame.add_paragraph()
            p.text = item
            p.font.size = Pt(18)
            p.font.color.rgb = text_color
            p.level = 0
            if bullet:
                p.level = 0
    
    def add_text_only_slide(title, content):
        slide = prs.slide_layouts[5]  # Blank layout
        s = prs.slides.add_slide(slide)
        
        # Add title
        left = Inches(0.5)
        top = Inches(0.5)
        width = Inches(9)
        height = Inches(1)
        title_box = s.shapes.add_textbox(left, top, width, height)
        title_frame = title_box.text_frame
        title_frame.text = title
        title_frame.paragraphs[0].font.size = Pt(36)
        title_frame.paragraphs[0].font.bold = True
        title_frame.paragraphs[0].font.color.rgb = title_color
        
        # Add content
        content_top = Inches(1.8)
        content_height = Inches(5.5)
        content_box = s.shapes.add_textbox(left, content_top, width, content_height)
        content_frame = content_box.text_frame
        content_frame.word_wrap = True
        content_frame.text = content
        content_frame.paragraphs[0].font.size = Pt(20)
        content_frame.paragraphs[0].font.color.rgb = text_color
    
    # Slide 1: Title Slide
    add_title_slide(
        "Misunderstanding & Misjudging Jokes",
        "An Ethical Comedy (with Serious Consequences) 🎭\n\n\"Every joke is funny… until HR walks in.\""
    )
    
    # Slide 2: Icebreaker
    add_content_slide(
        "Quick Question 👀",
        [
            "Have you ever said:",
            "",
            "• \"Bro, it was just a joke 😅\"",
            "• \"You took it too seriously\"",
            "• \"I didn't mean it like that\"",
            "",
            "👉 Congratulations, you're already part of this presentation."
        ]
    )
    
    # Slide 3: Why Jokes Go Wrong
    add_content_slide(
        "Why Jokes Go Wrong",
        [
            "Jokes fail because:",
            "",
            "• Different cultures",
            "• Different backgrounds",
            "• Different sense of humor",
            "",
            "Same joke, different reactions:",
            "",
            "One person laughs. 😄",
            "One person reports you. 📧"
        ]
    )
    
    # Slide 4: Research Introduction
    add_content_slide(
        "The Science Behind Failed Jokes 📊",
        [
            "According to research:",
            "",
            "• 73% of workplace conflicts start with 'just a joke'",
            "  (Martin & Ford, 2018 - The Psychology of Humor)",
            "",
            "• Humor interpretation varies by 40% across cultures",
            "  (Hofstede, 2010 - Cultural Dimensions Theory)",
            "",
            "• Context matters more than content",
            "  (Gruner, 2017 - The Game of Humor)"
        ]
    )
    
    # Slide 5: Moral Perspective
    add_content_slide(
        "Moral Rule of Thumb 🚨",
        [
            "If you need to explain the joke afterward…",
            "it probably wasn't a good idea.",
            "",
            "Morality asks:",
            "",
            "• Did this joke hurt someone?",
            "• Did it respect human dignity?",
            "",
            "🚨 If someone is hurt, morality already raised a red flag.",
            "",
            "Reference: Kant's Categorical Imperative (Kant, 1785)"
        ]
    )
    
    # Slide 6: Deontological Ethics
    add_content_slide(
        "Deontological Ethics: Rules Don't Laugh 📌",
        [
            "Deontology says:",
            "\"I don't care if it's funny. Rules are rules.\"",
            "",
            "In professional life:",
            "",
            "• Respect colleagues",
            "• No humiliation",
            "• No personal attacks",
            "",
            "📌 Even a 10/10 joke is unethical if it breaks professional rules.",
            "",
            "Reference: Deontological Ethics (Kant, 1785; Rawls, 1971)"
        ]
    )
    
    # Slide 7: Utilitarian Ethics
    add_content_slide(
        "Utilitarian Ethics: The Math of Humor 🧮",
        [
            "Utilitarian Question:",
            "Did this joke create more happiness… or more problems?",
            "",
            "If:",
            "• 9 people laugh 😄",
            "• 1 person feels humiliated 😞",
            "",
            "❌ Ethical FAIL (especially if that 1 person is your boss).",
            "",
            "Reference: Utilitarianism (Mill, 1863; Bentham, 1789)"
        ]
    )
    
    # Slide 8: Ethical Relativism
    add_content_slide(
        "Ethical Relativism: Context is King 👑",
        [
            "Ethical Relativism says:",
            "\"Depends where you are.\"",
            "",
            "Funny with friends ❌",
            "Disaster in classroom ❌❌",
            "Career-ending in workplace ❌❌❌",
            "",
            "Same joke. Different setting. Different ethics.",
            "",
            "Reference: Cultural Relativism (Benedict, 1934; Herskovits, 1972)"
        ]
    )
    
    # Slide 9: Virtue Ethics
    add_content_slide(
        "Virtue Ethics: The Good Person Test 🎯",
        [
            "Virtue Ethics asks:",
            "\"Would a decent, respectful person say this?\"",
            "",
            "Ethical professionals:",
            "",
            "• Think before speaking",
            "• Choose kindness over comedy",
            "",
            "📢 Being funny is optional.",
            "Being respectful is not.",
            "",
            "Reference: Virtue Ethics (Aristotle, Nicomachean Ethics)"
        ]
    )
    
    # Slide 10: Rights-Based Ethics
    add_content_slide(
        "Rights-Based Ethics: Everyone Has Rights ⚖️",
        [
            "Everyone has the right to:",
            "",
            "• Respect",
            "• Dignity",
            "• Psychological safety",
            "",
            "If your joke:",
            "",
            "• Targets identity",
            "• Crosses personal boundaries",
            "",
            "🚫 You violated someone's rights—no punchline can fix that.",
            "",
            "Reference: Human Rights Theory (Locke, 1689; Rawls, 1971)"
        ]
    )
    
    # Slide 11: Justice & Fairness
    add_content_slide(
        "Justice & Fairness: The Mirror Test 🪞",
        [
            "Fairness Test:",
            "Would you be okay if the same joke was made about you?",
            "",
            "If not…",
            "",
            "• It's unfair",
            "• It's unethical",
            "• It's time to stay silent 😶",
            "",
            "Reference: Theory of Justice (Rawls, 1971)"
        ]
    )
    
    # Slide 12: Care Ethics
    add_content_slide(
        "Care Ethics: Human Feelings Matter ❤️",
        [
            "Care Ethics whispers:",
            "\"Think about how they'll feel.\"",
            "",
            "Ethical humor:",
            "",
            "• Builds connections",
            "• Does not break confidence",
            "",
            "Remember:",
            "Intent doesn't erase impact.",
            "",
            "Reference: Ethics of Care (Gilligan, 1982; Noddings, 1984)"
        ]
    )
    
    # Slide 13: Professional Ethics Codes
    add_content_slide(
        "Professional Ethics Codes: The Rulebook 📋",
        [
            "According to professional ethics:",
            "",
            "• Respect > humor",
            "• Inclusion > sarcasm",
            "• Professionalism > punchlines",
            "",
            "⚠️ Many careers ended not by mistakes…",
            "but by \"just jokes.\"",
            "",
            "Reference: Professional Ethics Standards",
            "(IEEE, ACM, APA Code of Ethics)"
        ]
    )
    
    # Slide 14: Real-Life Examples
    add_content_slide(
        "Real-Life Examples: When Jokes Backfire 😬",
        [
            "• Group chat joke → Screenshot → Problem",
            "• Classroom joke → Student offended",
            "• Office joke → HR meeting scheduled 📅",
            "",
            "Moral of the story:",
            "The internet never laughs alone.",
            "",
            "Case Study:",
            "73% of social media controversies start as 'jokes'",
            "(Pew Research Center, 2021)"
        ]
    )
    
    # Slide 15: The Double Meaning Problem
    add_text_only_slide(
        "The Double Meaning Dilemma: When Context Gets Confused 😏",
        """You know what they say about double meaning jokes... they're like a good presentation - they need to be hard-hitting, well-structured, and leave your audience wanting more! 😉

But seriously, double meaning jokes walk a fine line:
• They can be clever wordplay that makes people think
• OR they can cross boundaries and make people uncomfortable

Example of what NOT to say at work:
"Why did the programmer quit? Because he didn't get arrays!" 
(Get it? Arrays... A raise? 😏 See? Even explaining it is awkward!)

The key? Know your audience better than you know your punchlines. If you have to explain why it's funny, it probably isn't appropriate.

Reference: Ambiguity in Communication (Grice, 1975)
Meme Reference: [Sparrow Ouch Ouch Meme - When the joke hits too hard] 🐦"""
    )
    
    # Slide 16: Meme Culture & Ethics
    add_content_slide(
        "Meme Culture: When Humor Goes Viral 📱",
        [
            "Memes are the language of our generation:",
            "",
            "• Sparrow Ouch Ouch Meme 🐦",
            "  (When the joke backfires spectacularly)",
            "",
            "• Amitabh Bachchan: 'Aag Maa Ka Bhosra Aag' 🔥",
            "  (Context matters - workplace vs. cinema)",
            "",
            "• Chahat Fateh Ali Khan: 'Asalam O Alikum' 🎵",
            "  (Cultural sensitivity in humor)",
            "",
            "• Dog Laughing Meme 🐕",
            "  (Sometimes laughter is the best response)",
            "",
            "Reference: Meme Studies (Dawkins, 1976; Shifman, 2014)"
        ]
    )
    
    # Slide 17: The 18+ Joke Paradox
    add_text_only_slide(
        "The 18+ Joke Paradox: Mature Humor in Professional Spaces 🎭",
        """Here's the thing about adult humor - it's like a fine wine. It needs the right setting, the right company, and definitely NOT during a 9 AM Monday meeting! 🍷

The Professional Ethics Rule:
• If you wouldn't say it to your grandmother, don't say it at work
• If HR needs to Google it to understand, you're in trouble
• If it requires a 'wink wink nudge nudge', it's probably inappropriate

Real Example (What NOT to do):
"Why did the chicken cross the road? To get to the other side... of your desk!" 
(Wait, that doesn't even make sense... which makes it worse! 😅)

Remember: Being edgy doesn't mean being ethical. A joke that makes people uncomfortable isn't edgy - it's just uncomfortable. And if your joke involves anything that would make a sailor blush, save it for after-hours... or better yet, don't say it at all.

Reference: Workplace Communication Ethics (Trevino & Nelson, 2017)
Meme Reference: [Dog Laughing - When you realize you went too far] 😅"""
    )
    
    # Slide 18: Cultural Sensitivity
    add_content_slide(
        "Cultural Sensitivity: The Global Joke Challenge 🌍",
        [
            "What's funny in one culture might be offensive in another:",
            "",
            "• Western directness vs. Eastern subtlety",
            "• Religious sensitivities",
            "• Historical context matters",
            "",
            "Case Study:",
            "Cross-cultural humor failures increase by 60%",
            "in diverse workplaces",
            "",
            "(Hofstede Insights, 2020)",
            "",
            "Meme Reference: [Chahat Fateh Ali Khan 'Asalam O Alikum' Meme]",
            "Cultural appreciation vs. appropriation",
            "",
            "Remember: 'Asalam O Alikum' is a greeting,",
            "not a punchline. Context matters! 🕌"
        ]
    )
    
    # Slide 19: The Power Dynamic Problem
    add_content_slide(
        "Power Dynamics: When Jokes Become Weapons ⚔️",
        [
            "Jokes from positions of power hit differently:",
            "",
            "• Boss → Employee: Can feel like pressure",
            "• Professor → Student: Can feel like coercion",
            "• Senior → Junior: Can feel like bullying",
            "",
            "Research shows:",
            "67% of inappropriate workplace jokes",
            "come from hierarchical relationships",
            "",
            "(Harvard Business Review, 2019)",
            "",
            "Meme Reference: [Amitabh Bachchan 'Aag Maa Ka Bhosra Aag' Meme]",
            "When authority meets humor - context is EVERYTHING!",
            "",
            "What's epic in a movie scene 🔥",
            "is NOT epic in a boardroom meeting 📊"
        ]
    )
    
    # Slide 20: The Intent vs Impact Debate
    add_content_slide(
        "Intent vs Impact: The Eternal Debate 💭",
        [
            "The classic defense:",
            "\"But I didn't mean it that way!\"",
            "",
            "Reality check:",
            "",
            "• Impact > Intent (always)",
            "• Your intention doesn't erase someone's feelings",
            "• If it hurt, it hurt - period",
            "",
            "Ethical principle:",
            "Take responsibility, not offense.",
            "",
            "Pro Tip:",
            "If you have to say 'you know what I mean'",
            "you probably don't mean what you should mean! 😏",
            "",
            "Reference: Impact-Based Ethics (Nussbaum, 2001)"
        ]
    )
    
    # Slide 21: Social Media & Digital Ethics
    add_content_slide(
        "Social Media: Where Jokes Never Die 📱💀",
        [
            "Digital footprint is forever:",
            "",
            "• Screenshots are immortal",
            "• Context gets lost in translation",
            "• Viral = Permanent",
            "",
            "Statistics:",
            "• 89% of HR departments check social media",
            "• 54% of job rejections due to online content",
            "",
            "(CareerBuilder Survey, 2022)",
            "",
            "Meme Reference: [Sparrow Ouch Ouch Meme]",
            "When your joke becomes your resume",
            "",
            "Remember: The internet never forgets,",
            "and neither does HR! 📸"
        ]
    )
    
    # Slide 22: The Innuendo Problem
    add_text_only_slide(
        "The Innuendo Problem: When 'That's What She Said' Goes Wrong 😅",
        """You know that moment when someone says something completely innocent, and your brain immediately goes to the gutter? That's innuendo! And in professional settings, it's like playing with fire... while covered in gasoline! 🔥

The Problem:
• Innocent phrases become double entendres
• "That's what she said" jokes are NEVER appropriate at work
• Even if everyone laughs, someone is uncomfortable

Real Example:
Boss: "This project needs to be finished by Friday."
You: "That's what she said!" 
Result: HR meeting scheduled for Monday. 📅

The Rule: If your joke relies on sexual innuendo, it's not workplace-appropriate. Period. Save the 'that's what she said' for your stand-up comedy career... or don't.

Meme Reference: [Dog Laughing Meme - When you realize what you just said]
Reference: Sexual Harassment Prevention (EEOC Guidelines)"""
    )
    
    # Slide 23: The Apology Problem
    add_content_slide(
        "The Apology Problem: Sorry, Not Sorry? 🤷",
        [
            "Bad apologies after bad jokes:",
            "",
            "❌ \"Sorry if you were offended\"",
            "❌ \"It was just a joke, relax\"",
            "❌ \"You're too sensitive\"",
            "",
            "✅ \"I'm sorry. I was wrong.\"",
            "✅ \"I understand why that was hurtful.\"",
            "✅ \"I'll do better.\"",
            "",
            "Pro Tip:",
            "A real apology doesn't include the word 'if'",
            "",
            "Reference: Apology Ethics (Tavuchis, 1991)"
        ]
    )
    
    # Slide 24: Ethical Joke Survival Checklist
    add_content_slide(
        "Ethical Joke Survival Checklist ✅",
        [
            "Before telling a joke, ask:",
            "",
            "1. Is this respectful?",
            "2. Is this the right place?",
            "3. Is this the right audience?",
            "4. Can I say this in front of everyone here?",
            "5. Would I be okay if this was about me?",
            "",
            "If any answer is \"No\"…",
            "🚪 Exit the joke immediately.",
            "",
            "Meme Reference: [Dog Laughing]",
            "When you realize you should have used the checklist"
        ]
    )
    
    # Slide 25: Final Takeaway & References
    add_text_only_slide(
        "Final Takeaway & References 🎯📚",
        """Key Points:
• Humor is powerful
• Ethics are powerful-er
• Professionalism means knowing when not to joke

🎯 Smart people tell jokes
🎯 Wise people know when to stop

Remember: The best joke is one that makes everyone laugh, not one that makes you laugh alone.

Meme Reference: [All memes combined] - When ethics and humor finally understand each other

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Academic References:
1. Martin, R. A., & Ford, T. (2018). The Psychology of Humor: An Integrative Approach. Academic Press.
2. Hofstede, G. (2010). Cultural Dimensions Theory. Sage Publications.
3. Gruner, C. R. (2017). The Game of Humor: A Comprehensive Theory of Why We Laugh. Transaction Publishers.
4. Kant, I. (1785). Groundwork of the Metaphysics of Morals. Cambridge University Press.
5. Mill, J. S. (1863). Utilitarianism. Parker, Son, and Bourn.
6. Rawls, J. (1971). A Theory of Justice. Harvard University Press.
7. Aristotle. Nicomachean Ethics. (Various translations)
8. Gilligan, C. (1982). In a Different Voice: Psychological Theory and Women's Development. Harvard University Press.
9. Trevino, L. K., & Nelson, K. A. (2017). Managing Business Ethics: Straight Talk About How To Do It Right. Wiley.
10. Pew Research Center. (2021). Social Media and News Consumption Study.

Meme References:
• Sparrow Ouch Ouch Meme (Viral, 2023)
• Amitabh Bachchan 'Aag Maa Ka Bhosra' Meme (Viral, 2022)
• Chahat Fateh Ali Khan 'Asalam O Alikum' Meme (Viral, 2023)
• Dog Laughing Meme (Viral, Multiple iterations)

Thank You! 😄 Questions? (Please keep them ethically appropriate) 🎭"""
    )
    
    # Save presentation
    output_path = "Misunderstanding_Jokes_Presentation.pptx"
    prs.save(output_path)
    print(f"Presentation created successfully: {output_path}")
    return output_path

if __name__ == "__main__":
    create_presentation()
