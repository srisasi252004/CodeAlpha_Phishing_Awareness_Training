#!/usr/bin/env python3
"""
Generate a professional Phishing Awareness Training PowerPoint presentation.
CodeAlpha Cybersecurity Internship - Task 2
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# ── Color Palette ──────────────────────────────────────────────────
BG_DARK      = RGBColor(0x0F, 0x17, 0x2A)
BG_CARD      = RGBColor(0x16, 0x20, 0x3A)
ACCENT_CYAN  = RGBColor(0x06, 0xD6, 0xA0)
ACCENT_TEAL  = RGBColor(0x08, 0x91, 0xB2)
ACCENT_BLUE  = RGBColor(0x3B, 0x82, 0xF6)
ACCENT_RED   = RGBColor(0xEF, 0x44, 0x44)
ACCENT_ORANGE= RGBColor(0xF5, 0x9E, 0x0B)
ACCENT_PURPLE= RGBColor(0x8B, 0x5C, 0xF6)
WHITE        = RGBColor(0xF1, 0xF5, 0xF9)
GRAY         = RGBColor(0x94, 0xA3, 0xB8)
MUTED        = RGBColor(0x64, 0x74, 0x8B)
GREEN        = RGBColor(0x22, 0xC5, 0x5E)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def set_slide_bg(slide, color):
    """Set the background color of a slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rounded_rect(slide, left, top, width, height, fill_color, border_color=None):
    """Add a rounded rectangle shape to the slide."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    # Reduce corner rounding
    shape.adjustments[0] = 0.05
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 color=WHITE, bold=False, alignment=PP_ALIGN.LEFT,
                 font_name='Calibri'):
    """Add a text box with formatted text."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_paragraph(text_frame, text, font_size=16, color=WHITE, bold=False,
                  space_before=Pt(6), alignment=PP_ALIGN.LEFT, font_name='Calibri'):
    """Add a paragraph to an existing text frame."""
    p = text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = space_before
    return p


def build_presentation():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank_layout = prs.slide_layouts[6]  # Blank layout

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 1: TITLE
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    # Decorative accent bar at top
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT_CYAN
    bar.line.fill.background()

    add_text_box(slide, Inches(1.5), Inches(1.2), Inches(10), Inches(1),
                 "🛡️", font_size=60, alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(1.5), Inches(2.3), Inches(10), Inches(1.2),
                 "Phishing Awareness Training", font_size=44, bold=True,
                 color=WHITE, alignment=PP_ALIGN.CENTER, font_name='Calibri')

    add_text_box(slide, Inches(2), Inches(3.5), Inches(9), Inches(1),
                 "Learn to identify, analyze, and defend against phishing attacks",
                 font_size=20, color=GRAY, alignment=PP_ALIGN.CENTER)

    # Decorative divider line
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                   Inches(5.5), Inches(4.6), Inches(2.3), Pt(3))
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_CYAN
    line.line.fill.background()

    add_text_box(slide, Inches(2), Inches(5.2), Inches(9), Inches(0.8),
                 "CodeAlpha Cybersecurity Internship — Task 2",
                 font_size=16, color=MUTED, alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(2), Inches(5.8), Inches(9), Inches(0.6),
                 "Prepared by: Cybersecurity Intern",
                 font_size=14, color=MUTED, alignment=PP_ALIGN.CENTER)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 2: WHY IT MATTERS (Stats)
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "Why Phishing Awareness Matters", font_size=36, bold=True,
                 color=WHITE, font_name='Calibri')

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(10), Inches(0.6),
                 "Phishing is the #1 attack vector used by cybercriminals worldwide.",
                 font_size=18, color=GRAY)

    stats = [
        ("3.4 Billion+", "phishing emails are sent\nevery single day", ACCENT_CYAN),
        ("91%", "of all cyberattacks begin\nwith a phishing email", ACCENT_BLUE),
        ("$4.9 Million", "is the average cost of a\ndata breach in 2023", ACCENT_RED),
    ]

    for i, (value, label, accent) in enumerate(stats):
        x = Inches(0.8 + i * 4.0)
        card = add_rounded_rect(slide, x, Inches(2.5), Inches(3.6), Inches(3.5),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

        add_text_box(slide, x + Inches(0.3), Inches(3.0), Inches(3.0), Inches(0.9),
                     value, font_size=36, bold=True, color=accent,
                     alignment=PP_ALIGN.CENTER)

        add_text_box(slide, x + Inches(0.3), Inches(4.1), Inches(3.0), Inches(1.2),
                     label, font_size=16, color=GRAY, alignment=PP_ALIGN.CENTER)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 3: WHAT IS PHISHING?
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "What Is Phishing?", font_size=36, bold=True, color=WHITE)

    desc = (
        "Phishing is a type of social engineering attack where cybercriminals "
        "impersonate trusted entities — such as banks, tech companies, or colleagues "
        "— to trick victims into revealing sensitive information like passwords, "
        "credit card numbers, or personal data."
    )
    add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11), Inches(1.2),
                 desc, font_size=17, color=GRAY)

    # Key points
    points = [
        "⚡  Exploits human psychology, not technical vulnerabilities",
        "📧  Delivered through email, SMS, phone calls, and social media",
        "🎯  Can target individuals (spear phishing) or broad audiences",
        "💰  Responsible for billions in financial losses globally each year",
    ]

    for i, pt in enumerate(points):
        y = Inches(3.2 + i * 0.85)
        card = add_rounded_rect(slide, Inches(0.8), y, Inches(11.5), Inches(0.7),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))
        add_text_box(slide, Inches(1.2), y + Inches(0.1), Inches(10.5), Inches(0.5),
                     pt, font_size=17, color=WHITE)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 4: TYPES OF PHISHING
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "Types of Phishing Attacks", font_size=36, bold=True, color=WHITE)

    types = [
        ("📨  Email Phishing", "Mass-sent fraudulent emails impersonating trusted brands. "
         "They contain malicious links or attachments to steal credentials.", ACCENT_BLUE),
        ("🎯  Spear Phishing", "Highly targeted attacks crafted for a specific individual "
         "using personal information gathered from social media or data breaches.", ACCENT_RED),
        ("📞  Vishing", "Voice phishing via phone calls. Scammers pose as tech support, "
         "banks, or government agencies to pressure victims into sharing sensitive data.", ACCENT_PURPLE),
        ("💬  Smishing", "SMS-based phishing using text messages with fake delivery alerts, "
         "bank warnings, or prize notifications containing malicious links.", ACCENT_ORANGE),
    ]

    for i, (title, desc, accent) in enumerate(types):
        col = i % 2
        row = i // 2
        x = Inches(0.8 + col * 6.2)
        y = Inches(1.8 + row * 2.7)

        card = add_rounded_rect(slide, x, y, Inches(5.8), Inches(2.3),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

        # Accent strip on left side
        strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                        x, y, Pt(5), Inches(2.3))
        strip.fill.solid()
        strip.fill.fore_color.rgb = accent
        strip.line.fill.background()

        add_text_box(slide, x + Inches(0.4), y + Inches(0.3), Inches(5.0), Inches(0.5),
                     title, font_size=20, bold=True, color=accent)

        add_text_box(slide, x + Inches(0.4), y + Inches(0.9), Inches(5.0), Inches(1.2),
                     desc, font_size=14, color=GRAY)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 5: THE SLAM METHOD
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "The SLAM Method", font_size=36, bold=True, color=WHITE)

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(10), Inches(0.6),
                 "A four-step framework to quickly evaluate any suspicious message.",
                 font_size=18, color=GRAY)

    slam = [
        ("S", "Sender", "Verify the sender's email address. Look for misspellings "
         "like support@micros0ft.com. Hover over display names to reveal actual addresses.",
         RGBColor(0xF4, 0x3F, 0x5E)),
        ("L", "Links", "Hover before clicking. Check if the URL matches the expected "
         "domain. Watch for lookalike domains (rn=m, 0=o). Avoid shortened URLs.",
         ACCENT_ORANGE),
        ("A", "Attachments", "Never open unexpected attachments, especially .exe, .zip, "
         ".docm, or .js files. Verify with the sender through a separate channel.",
         ACCENT_PURPLE),
        ("M", "Message", "Analyze the tone. Phishing creates urgency, threatens "
         "consequences, uses generic greetings, and contains grammar errors.",
         ACCENT_CYAN),
    ]

    for i, (letter, label, desc, color) in enumerate(slam):
        x = Inches(0.6 + i * 3.15)
        y = Inches(2.3)

        card = add_rounded_rect(slide, x, y, Inches(2.95), Inches(4.5),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

        # Big letter
        add_text_box(slide, x, y + Inches(0.3), Inches(2.95), Inches(1),
                     letter, font_size=52, bold=True, color=color,
                     alignment=PP_ALIGN.CENTER)

        add_text_box(slide, x, y + Inches(1.3), Inches(2.95), Inches(0.5),
                     label, font_size=20, bold=True, color=WHITE,
                     alignment=PP_ALIGN.CENTER)

        add_text_box(slide, x + Inches(0.2), y + Inches(2.0), Inches(2.55), Inches(2.2),
                     desc, font_size=13, color=GRAY, alignment=PP_ALIGN.CENTER)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 6: RED FLAGS
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "🚩 Red Flags to Watch For", font_size=36, bold=True, color=WHITE)

    flags = [
        ("⚡ Urgency & Threats",
         '"Your account will be suspended in 24 hours!" — Creates panic to bypass critical thinking.'),
        ("👤 Generic Greetings",
         '"Dear Valued Customer" instead of your real name. Legitimate services personalize.'),
        ("🔗 Suspicious URLs",
         'Links that don\'t match the sender\'s domain, use IP addresses, or have extra subdomains.'),
        ("✏️ Spelling & Grammar",
         'Multiple typos, awkward phrasing, or broken English. Professional companies proofread.'),
        ("📎 Unexpected Attachments",
         '.exe, .zip, or macro-enabled docs you didn\'t request — classic malware delivery.'),
        ("🎁 Too Good to Be True",
         '"You\'ve won a $1000 gift card!" — Unsolicited prizes are almost always scams.'),
    ]

    for i, (title, desc) in enumerate(flags):
        col = i % 2
        row = i // 2
        x = Inches(0.8 + col * 6.2)
        y = Inches(1.7 + row * 1.8)

        card = add_rounded_rect(slide, x, y, Inches(5.8), Inches(1.5),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

        add_text_box(slide, x + Inches(0.3), y + Inches(0.15), Inches(5.2), Inches(0.45),
                     title, font_size=17, bold=True, color=ACCENT_RED)

        add_text_box(slide, x + Inches(0.3), y + Inches(0.6), Inches(5.2), Inches(0.8),
                     desc, font_size=13, color=GRAY)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 7: PHISHING EMAIL EXAMPLE (FAKE)
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "Spot the Phishing Email", font_size=36, bold=True, color=WHITE)

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(10), Inches(0.5),
                 "Can you identify what makes this email suspicious?",
                 font_size=18, color=GRAY)

    # Fake email card
    email_card = add_rounded_rect(slide, Inches(1.2), Inches(2.1), Inches(6.5), Inches(4.8),
                                   BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

    add_text_box(slide, Inches(1.5), Inches(2.3), Inches(5.8), Inches(0.35),
                 "From: PayPal Security <security-alert@paypa1.com>",
                 font_size=13, color=ACCENT_ORANGE, font_name='Courier New')

    add_text_box(slide, Inches(1.5), Inches(2.65), Inches(5.8), Inches(0.35),
                 "Subject: Unusual Activity Detected on Your Account",
                 font_size=14, bold=True, color=WHITE)

    email_body = (
        "Dear Customer,\n\n"
        "We noticed unusual login activity on your PayPal account "
        "from an unrecognized device in Moscow, Russia.\n\n"
        "If this wasn't you, please secure your account immediately "
        "by confirming your identity:\n\n"
        "https://paypa1.com/secure/verify-identity\n\n"
        "You must verify within 12 hours or your account will be "
        "permanently limited.\n\n"
        "PayPal Security Team"
    )
    add_text_box(slide, Inches(1.5), Inches(3.1), Inches(5.8), Inches(3.5),
                 email_body, font_size=12, color=GRAY)

    # Red flag callouts on the right
    callouts = [
        ("❌ paypa1.com", "Uses '1' instead of 'l'", Inches(2.5)),
        ("❌ Dear Customer", "Generic greeting", Inches(3.5)),
        ("❌ 12 hours", "Creates urgency", Inches(4.5)),
        ("❌ Fake URL", "Leads to attacker's site", Inches(5.5)),
    ]

    for label, desc, y in callouts:
        card = add_rounded_rect(slide, Inches(8.5), y, Inches(4.0), Inches(0.75),
                                RGBColor(0x2D, 0x15, 0x15),
                                border_color=RGBColor(0x7F, 0x1D, 0x1D))

        add_text_box(slide, Inches(8.7), y + Inches(0.05), Inches(3.5), Inches(0.3),
                     label, font_size=14, bold=True, color=ACCENT_RED)

        add_text_box(slide, Inches(8.7), y + Inches(0.35), Inches(3.5), Inches(0.3),
                     desc, font_size=12, color=GRAY)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 8: LEGITIMATE EMAIL EXAMPLE
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "Legitimate Email Example", font_size=36, bold=True, color=WHITE)

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(10), Inches(0.5),
                 "Compare: what makes this email trustworthy?",
                 font_size=18, color=GRAY)

    email_card = add_rounded_rect(slide, Inches(1.2), Inches(2.1), Inches(6.5), Inches(4.5),
                                   BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

    add_text_box(slide, Inches(1.5), Inches(2.3), Inches(5.8), Inches(0.35),
                 "From: GitHub <noreply@github.com>",
                 font_size=13, color=GREEN, font_name='Courier New')

    add_text_box(slide, Inches(1.5), Inches(2.65), Inches(5.8), Inches(0.35),
                 "Subject: A new personal access token was created",
                 font_size=14, bold=True, color=WHITE)

    legit_body = (
        "Hey there,\n\n"
        "A fine-grained personal access token (\"CI Pipeline Token\") "
        "was recently added to your account.\n\n"
        "• Created: July 15, 2026 at 3:42 PM UTC\n"
        "• Expiration: July 15, 2027\n"
        "• Permissions: Contents (read), Metadata (read)\n\n"
        "If you did not create this token, please review your "
        "account security settings at github.com/settings/tokens.\n\n"
        "Thanks,\nThe GitHub Team"
    )
    add_text_box(slide, Inches(1.5), Inches(3.1), Inches(5.8), Inches(3.2),
                 legit_body, font_size=12, color=GRAY)

    # Green flag callouts
    callouts = [
        ("✅ github.com", "Official, verified domain", Inches(2.5)),
        ("✅ Specific details", "Token name, date, permissions", Inches(3.5)),
        ("✅ No credentials asked", "Directs to official settings", Inches(4.5)),
        ("✅ Calm tone", "No urgency or threats", Inches(5.5)),
    ]

    for label, desc, y in callouts:
        card = add_rounded_rect(slide, Inches(8.5), y, Inches(4.0), Inches(0.75),
                                RGBColor(0x0D, 0x25, 0x1A),
                                border_color=RGBColor(0x15, 0x5E, 0x3E))

        add_text_box(slide, Inches(8.7), y + Inches(0.05), Inches(3.5), Inches(0.3),
                     label, font_size=14, bold=True, color=GREEN)

        add_text_box(slide, Inches(8.7), y + Inches(0.35), Inches(3.5), Inches(0.3),
                     desc, font_size=12, color=GRAY)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 9: BEST PRACTICES
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.8),
                 "✅ Best Practices Checklist", font_size=36, bold=True, color=WHITE)

    practices = [
        "Always verify the sender's email address before clicking any links",
        "Enable Multi-Factor Authentication (MFA) on all important accounts",
        "Never share passwords or sensitive data via email or text message",
        "Hover over links to preview the destination URL before clicking",
        "Keep your OS, browser, and antivirus software up to date",
        "Report suspicious emails to your IT department or email provider",
        "Use a password manager to generate unique, strong passwords",
        "Be skeptical of unsolicited messages that create urgency or offer prizes",
    ]

    for i, practice in enumerate(practices):
        col = i % 2
        row = i // 2
        x = Inches(0.8 + col * 6.2)
        y = Inches(1.6 + row * 1.35)

        card = add_rounded_rect(slide, x, y, Inches(5.8), Inches(1.1),
                                BG_CARD, border_color=RGBColor(0x1E, 0x29, 0x45))

        # Checkbox
        add_text_box(slide, x + Inches(0.25), y + Inches(0.2), Inches(0.5), Inches(0.5),
                     "☐", font_size=22, color=ACCENT_CYAN)

        add_text_box(slide, x + Inches(0.7), y + Inches(0.25), Inches(4.8), Inches(0.7),
                     practice, font_size=14, color=GRAY)

    # ═══════════════════════════════════════════════════════════════
    # SLIDE 10: SUMMARY & THANK YOU
    # ═══════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, BG_DARK)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  0, Inches(7.42), SLIDE_W, Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT_CYAN
    bar.line.fill.background()

    add_text_box(slide, Inches(1.5), Inches(1.0), Inches(10), Inches(1),
                 "🛡️", font_size=60, alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(1.5), Inches(2.2), Inches(10), Inches(1),
                 "Stay Alert. Stay Safe.", font_size=40, bold=True,
                 color=WHITE, alignment=PP_ALIGN.CENTER)

    summary_points = [
        "✓  Phishing exploits human trust — always verify before acting",
        "✓  Use the SLAM method: Sender, Links, Attachments, Message",
        "✓  When in doubt, contact the organization directly",
        "✓  Enable MFA and use strong, unique passwords",
        "✓  Report suspicious emails — you could protect your entire organization",
    ]

    txBox = add_text_box(slide, Inches(2.5), Inches(3.5), Inches(8), Inches(2.5),
                          summary_points[0], font_size=17, color=GRAY,
                          alignment=PP_ALIGN.LEFT)

    for pt in summary_points[1:]:
        add_paragraph(txBox.text_frame, pt, font_size=17, color=GRAY,
                      space_before=Pt(10))

    add_text_box(slide, Inches(2), Inches(6.2), Inches(9), Inches(0.5),
                 "CodeAlpha Cybersecurity Internship — Task 2  |  Thank You!",
                 font_size=14, color=MUTED, alignment=PP_ALIGN.CENTER)

    # ── Save ───────────────────────────────────────────────────────
    output_path = os.path.join(os.path.dirname(__file__),
                                "Phishing_Awareness_Training.pptx")
    prs.save(output_path)
    print(f"[+] Presentation saved to: {output_path}")
    print(f"[+] Total slides: {len(prs.slides)}")
    return output_path


if __name__ == "__main__":
    build_presentation()
