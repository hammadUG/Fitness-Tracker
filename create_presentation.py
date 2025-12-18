from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_slide(prs, title, content_text, bullet_points=None, disclaimer=None):
    slide_layout = prs.slide_layouts[1]  # Title and Content
    slide = prs.slides.add_slide(slide_layout)
    
    # Title
    title_shape = slide.shapes.title
    title_shape.text = title
    
    # Content
    body_shape = slide.placeholders[1]
    tf = body_shape.text_frame
    tf.text = content_text
    
    if bullet_points:
        for point in bullet_points:
            p = tf.add_paragraph()
            p.text = point
            p.level = 1
            
    if disclaimer:
        p = tf.add_paragraph()
        p.text = "\n" + disclaimer
        p.font.italic = True
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(255, 0, 0)

prs = Presentation()

# Slide 1: Title
title_slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Misunderstanding & Misjudging Jokes"
subtitle.text = "An Ethical Comedy (with Serious Consequences) 🎭\n\n'Every joke is funny… until HR walks in.'"

# Slide 2: Icebreaker
create_slide(prs, "Icebreaker (Hook the Audience)", 
             "Quick Question 👀\nHave you ever said:",
             ["'Bro, it was just a joke 😅'", 
              "'You took it too seriously'", 
              "'I didn’t mean it like that'", 
              "👉 Congratulations, you’re already part of this presentation."])

# Slide 3: Why Jokes Go Wrong
create_slide(prs, "Why Jokes Go Wrong", 
             "Jokes fail because of mismatch in:",
             ["Different cultures", 
              "Different backgrounds", 
              "Different sense of humor", 
              "Same joke, different reactions",
              "One person laughs. One person reports you."])

# Slide 4: Moral Perspective
create_slide(prs, "Moral Perspective (Basic Human Level)", 
             "Moral Rule of Thumb:\nIf you need to explain the joke afterward… it probably wasn’t a good idea.",
             ["Did this joke hurt someone?", 
              "Did it respect human dignity?", 
              "🚨 If someone is hurt, morality already raised a red flag."])

# Slide 5: Deontological Ethics
create_slide(prs, "Deontological Ethics (Rules Don’t Laugh)", 
             "Deontology says: 'I don’t care if it’s funny. Rules are rules.'",
             ["Respect colleagues", 
              "No humiliation", 
              "No personal attacks", 
              "📌 Even a 10/10 joke is unethical if it breaks professional rules."])

# Slide 6: Teleological / Utilitarian Ethics
create_slide(prs, "Teleological / Utilitarian Ethics", 
             "Utilitarian Question: Did this joke create more happiness… or more problems?",
             ["If 9 people laugh 😄", 
              "But 1 person feels humiliated 😞", 
              "❌ Ethical FAIL (especially if that 1 person is your boss)."])

# Slide 7: Ethical Relativism
create_slide(prs, "Ethical Relativism (Context is King 👑)", 
             "Ethical Relativism says: 'Depends where you are.'",
             ["Funny with friends ❌ (Private)", 
              "Disaster in classroom ❌❌ (Semi-Public)", 
              "Career-ending in workplace ❌❌❌ (Professional)", 
              "Same joke. Different setting. Different ethics."])

# Slide 8: Virtue Ethics
create_slide(prs, "Virtue Ethics (Good Person Test)", 
             "Virtue Ethics asks: 'Would a decent, respectful person say this?'",
             ["Ethical professionals think before speaking", 
              "Choose kindness over comedy", 
              "📢 Being funny is optional. Being respectful is not."])

# Slide 9: Rights-Based Ethics
create_slide(prs, "Rights-Based Ethics", 
             "Everyone has the right to: Respect, Dignity, Psychological safety",
             ["If your joke targets identity...", 
              "If it crosses personal boundaries...", 
              "🚫 You violated someone’s rights—no punchline can fix that."])

# Slide 10: Justice & Fairness Theory
create_slide(prs, "Justice & Fairness Theory", 
             "Fairness Test: Would you be okay if the same joke was made about you?",
             ["If not… It’s unfair", 
              "It’s unethical", 
              "It’s time to stay silent 😶", 
              "Rawls' Veil of Ignorance applies to comedy too!"])

# Slide 11: Care Ethics
create_slide(prs, "Care Ethics (Human Feelings Matter ❤️)", 
             "Care Ethics whispers: 'Think about how they’ll feel.'",
             ["Ethical humor builds connections", 
              "Does not break confidence", 
              "Intent doesn’t erase impact."])

# Slide 12: Psychological Theories of Humor (1/3)
create_slide(prs, "Relief Theory (Sigmund Freud)", 
             "Humor as a release of tension.",
             ["Why do we laugh at 'dirty' jokes? (Freud)", 
              "It releases suppressed thoughts or societal constraints.", 
              "The 'Double Meaning' is often a relief valve.", 
              "BUT in a professional setting, this 'relief' can look like harassment."])

# Slide 13: Psychological Theories of Humor (2/3)
create_slide(prs, "Superiority Theory", 
             "We laugh when we feel superior to others.",
             ["Mocking mistakes (Schadenfreude)", 
              "Making fun of someone's accent or background", 
              "⚠️ This is the most dangerous type of humor in the workplace.", 
              "It creates a hierarchy of 'us vs. them'."])

# Slide 14: Psychological Theories of Humor (3/3)
create_slide(prs, "Incongruity Theory", 
             "Humor comes from the unexpected.",
             ["The punchline surprises us.", 
              "Example: 'I haven't slept for ten days... because that would be too long.' (Mitch Hedberg)", 
              "Safe professional humor usually relies on Incongruity, not Superiority."])

# Slide 15: The 'Double Meaning' Trap (18+ Humor)
create_slide(prs, "The 'Double Meaning' Trap", 
             "Double Entendres: When one meaning is safe, and the other is... not.",
             ["Classic Example: 'That's what she said.'", 
              "Why is it funny? Because it turns a mundane sentence into an 18+ joke.", 
              "Why is it dangerous? Because in a meeting, it turns a professional discussion into a sexual harassment complaint.", 
              "👉 Rule: If you have to look over your shoulder before saying it, don't say it."])

# Slide 16: Risk vs. Reward
create_slide(prs, "Risk vs. Reward in Professional Humor", 
             "High Risk, Low Reward.",
             ["Best Case: You get a laugh. (Reward: +5 Cool Points)", 
              "Worst Case: You get fired. (Risk: -10000 Career Points)", 
              "The math doesn't work out.", 
              "Example: Making an 18+ joke to the boss.", 
              "Result: Awkward silence or a meeting with HR."])

# Slide 17: Meme Culture: 'Sparrow Ouch Ouch'",
create_slide(prs, "Meme Study: 'Sparrow Ouch Ouch'", 
             "[PLACEHOLDER IMAGE: Sparrow Ouch Ouch Meme]",
             ["The 'Ouch Ouch' reaction represents the sudden realization of a mistake.", 
              "When you send a risky joke to the wrong group chat...", 
              "And you realize you can't 'Delete for Everyone' fast enough.", 
              "That feeling? That's the sparrow."])

# Slide 18: When Anger Becomes a Meme
create_slide(prs, "Meme Study: Amitabh Bachchan's Fury", 
             "[PLACEHOLDER IMAGE: Amitabh Bachchan Angry/Fire Meme]",
             ["'Aag...' (Fire) - The burning rage of miscommunication.", 
              "When a joke lands so badly it feels like a Bollywood dramatic scene.", 
              "Sometimes, the reaction to a bad joke is more memorable than the joke itself.", 
              "Don't be the reason someone channels their inner angry Amitabh."])

# Slide 19: Unintended Viral Fame
create_slide(prs, "Meme Study: Chahat Fateh Ali Khan", 
             "[PLACEHOLDER IMAGE: Chahat Fateh Ali Khan 'Salam o Alikum']",
             ["Sometimes, you're funny not because of the joke, but because of the delivery.", 
              "Unintentional humor can be endearing, but also mocking.", 
              "Are we laughing with them, or at them? (See: Superiority Theory)", 
              "Asalam o Alikum... and goodbye to your credibility if you mock the wrong person."])

# Slide 20: The Bystander Effect
create_slide(prs, "Meme Study: The Laughing Dog", 
             "[PLACEHOLDER IMAGE: Dog Laughing Meme]",
             ["The bystander who laughs encourages the unethical joker.", 
              "If you laugh at an offensive joke, you validate it.", 
              "Don't be the laughing dog in the background of a harassment claim.", 
              "Silence is sometimes the loudest objection."])

# Slide 21: Professional Ethics Codes
create_slide(prs, "Professional Ethics Codes", 
             "According to professional ethics:",
             ["Respect > humor", 
              "Inclusion > sarcasm", 
              "Professionalism > punchlines", 
              "⚠️ Many careers ended not by mistakes… but by 'just jokes'."])

# Slide 22: Legal Implications
create_slide(prs, "Legal Implications", 
             "It's not just 'ethics', it's the law.",
             ["Hostile Work Environment (Title VII in US, various labor laws globally)", 
              "Sexual Harassment: Unwelcome conduct of a sexual nature.", 
              "Yes, '18+ jokes' sent via WhatsApp count as workplace conduct.", 
              "Screenshots are forever."])

# Slide 23: Real-Life Examples (Relatable 😬)
create_slide(prs, "Real-Life Examples", 
             "The internet never laughs alone.",
             ["Group chat joke → Screenshot → Problem", 
              "Classroom joke → Student offended", 
              "Office joke → HR meeting scheduled 📅", 
              "Case: Just Sacco's tweet (Career ruined in 1 tweet)."])

# Slide 24: Ethical Joke Survival Checklist
create_slide(prs, "Ethical Joke Survival Checklist", 
             "Before telling a joke, ask:",
             ["Is this respectful?", 
              "Is this the right place?", 
              "Is this the right audience?", 
              "Can I say this in front of everyone here?", 
              "If any answer is 'No'… 🚪 Exit the joke immediately."])

# Slide 25: Final Takeaway
create_slide(prs, "Final Takeaway", 
             "Humor is powerful. Ethics are powerful-er.",
             ["Professionalism means knowing when NOT to joke.", 
              "🎯 Smart people tell jokes.", 
              "🎯 Wise people know when to stop.", 
              "Thank You 😄 Questions?"])

# Save the presentation
output_path = "Professional_Ethics_Humor_Presentation.pptx"
prs.save(output_path)
print(f"Presentation saved to {output_path}")
