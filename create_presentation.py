#!/usr/bin/env python3
"""
Cinema Arts Assignment – PowerPoint Presentation
Film: الزوجة الثانية (The Second Wife, 1967)
Student: Amira Emad Salah | ID: 249165
Supervisor: Dr. Inas Hosny
University: Egyptian Russian University – Faculty of Languages & Technical Languages
"""

import os
import math
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

# ─────────────────────────────────────────────
# COLORS
# ─────────────────────────────────────────────
WHITE      = RGBColor(255, 255, 255)
NEAR_BLACK = RGBColor(26,  26,  26)
ERU_RED    = RGBColor(139, 0,   14)
ERU_BLUE   = RGBColor(0,   45,  114)
LIGHT_GRAY = RGBColor(235, 235, 235)
MED_GRAY   = RGBColor(160, 160, 160)
DARK_GRAY  = RGBColor(90,  90,  90)

# ─────────────────────────────────────────────
# DIMENSIONS  (16:9 widescreen)
# ─────────────────────────────────────────────
W      = Inches(13.33)
H      = Inches(7.5)
MARGIN = Inches(0.75)
LOGO_S = Inches(1.05)


# ═══════════════════════════════════════════════
# LOW-LEVEL HELPERS
# ═══════════════════════════════════════════════

def _set_bg(slide):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = WHITE


def _rect(slide, l, t, w, h, fill=None, line=None, line_pt=0):
    """Add a rectangle shape."""
    shape = slide.shapes.add_shape(1, l, t, w, h)
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line and line_pt:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    return shape


def _txbox(slide, l, t, w, h, word_wrap=True):
    """Add an empty text-box."""
    tx = slide.shapes.add_textbox(l, t, w, h)
    tx.text_frame.word_wrap = word_wrap
    return tx


def _para(tf, clear=False):
    """Return next paragraph in text frame (optionally clear first)."""
    if clear:
        tf.clear()
    return tf.paragraphs[0] if clear else tf.add_paragraph()


def _rtl(para, align=PP_ALIGN.RIGHT):
    """Apply RTL + alignment to paragraph."""
    para.alignment = align
    pPr = para._p.get_or_add_pPr()
    pPr.set(qn('a:rtl'), '1')


def _run(para, text, size=14, bold=False, italic=False, color=None, rtl_lang=True):
    """Add a run to paragraph."""
    if color is None:
        color = NEAR_BLACK
    r = para.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    r.font.name = "Arial"
    if rtl_lang:
        rPr = r._r.get_or_add_rPr()
        rPr.set(qn('a:lang'), 'ar-EG')
    return r


# ═══════════════════════════════════════════════
# HIGHER-LEVEL SLIDE COMPONENTS
# ═══════════════════════════════════════════════

def add_logo(slide, logo_path):
    """Place ERU logo top-right on every slide."""
    left = W - LOGO_S - Inches(0.28)
    top  = Inches(0.2)
    if logo_path and os.path.exists(logo_path):
        slide.shapes.add_picture(logo_path, left, top, LOGO_S, LOGO_S)
    else:
        # Fallback text badge
        tx = _txbox(slide, left, top, LOGO_S, Inches(0.45))
        p  = _para(tx.text_frame, clear=True)
        p.alignment = PP_ALIGN.CENTER
        _run(p, "ERU", size=20, bold=True, color=ERU_RED, rtl_lang=False)


def add_header(slide, title, logo_path=None):
    """Title bar + red accent line + logo."""
    add_logo(slide, logo_path)

    # Title textbox
    tx = _txbox(slide, MARGIN, Inches(0.18),
                W - MARGIN - LOGO_S - Inches(0.55), Inches(1.0))
    tf = tx.text_frame
    p  = _para(tf, clear=True)
    _rtl(p)
    _run(p, title, size=27, bold=True, color=ERU_BLUE)

    # Thin red line
    _rect(slide, MARGIN, Inches(1.27), W - 2 * MARGIN, Pt(3), fill=ERU_RED)


def add_ar_textbox(slide, l, t, w, h, lines, size=14, bold=False,
                   color=None, align=PP_ALIGN.RIGHT, label_color=ERU_RED,
                   leading=None):
    """
    Add a multi-line Arabic textbox.
    `lines` is a list of:
      - str             → plain line
      - (label, value)  → label in ERU_RED + value in body color
      - ("bullet", txt) → bullet prefix + txt
      - ("heading", txt)→ larger sub-heading
    """
    if color is None:
        color = NEAR_BLACK
    tx = _txbox(slide, l, t, w, h)
    tf = tx.text_frame
    first = True

    for item in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        _rtl(p, align)
        if leading:
            p.space_before = Pt(leading)

        if isinstance(item, tuple):
            kind, *rest = item
            if kind == "bullet":
                _run(p, "◆ ", size=size, bold=False, color=ERU_RED)
                _run(p, rest[0], size=size, color=color)
            elif kind == "heading":
                _run(p, rest[0], size=size + 2, bold=True, color=ERU_BLUE)
            elif kind == "label":
                _run(p, rest[0] + ":  ", size=size, bold=True, color=label_color)
                _run(p, rest[1], size=size, color=color)
        else:
            _run(p, item, size=size, bold=bold, color=color)

    return tx


def add_img_placeholder(slide, l, t, w, h, caption=""):
    """Gray image placeholder with optional caption."""
    _rect(slide, l, t, w, h, fill=LIGHT_GRAY, line=MED_GRAY, line_pt=0.8)
    if caption:
        cap_h = Inches(0.4)
        _rect(slide, l, t + h - cap_h, w, cap_h, fill=ERU_BLUE)
        tx = _txbox(slide, l + Pt(4), t + h - cap_h, w - Pt(8), cap_h)
        p  = _para(tx.text_frame, clear=True)
        _rtl(p)
        _run(p, caption, size=11, color=WHITE)


def add_footer(slide, page_num, total):
    """Minimal footer with page number."""
    _rect(slide, 0, H - Inches(0.35), W, Inches(0.35), fill=ERU_BLUE)
    # page number
    tx = _txbox(slide, Inches(0.3), H - Inches(0.35), Inches(2), Inches(0.35))
    p  = _para(tx.text_frame, clear=True)
    p.alignment = PP_ALIGN.LEFT
    _run(p, f"{page_num} / {total}", size=10, color=WHITE, rtl_lang=False)
    # university name
    tx2 = _txbox(slide, Inches(3), H - Inches(0.35), W - Inches(6), Inches(0.35))
    p2  = _para(tx2.text_frame, clear=True)
    _rtl(p2, PP_ALIGN.CENTER)
    _run(p2, "الجامعة المصرية الروسية  –  كلية الألسن واللغات التقنية", size=9, color=WHITE)


# ═══════════════════════════════════════════════
# INDIVIDUAL SLIDE BUILDERS
# ═══════════════════════════════════════════════

def slide_cover(prs, logo_path):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)

    # Left accent bar
    _rect(sl, 0, 0, Inches(0.12), H, fill=ERU_RED)
    # Bottom accent bar
    _rect(sl, 0, H - Inches(0.12), W, Inches(0.12), fill=ERU_BLUE)

    # Logo – centred
    logo_size = Inches(2.0)
    if logo_path and os.path.exists(logo_path):
        sl.shapes.add_picture(logo_path,
                              (W - logo_size) / 2, Inches(0.3),
                              logo_size, logo_size)
    else:
        tx = _txbox(sl, W/2 - Inches(1.5), Inches(0.3), Inches(3), Inches(0.6))
        p = _para(tx.text_frame, clear=True)
        p.alignment = PP_ALIGN.CENTER
        _run(p, "Egyptian Russian University", size=14, bold=True,
             color=ERU_BLUE, rtl_lang=False)

    # University (AR)
    tx = _txbox(sl, Inches(2), Inches(2.5), Inches(9.3), Inches(0.65))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "الجامعة المصرية الروسية", size=18, bold=True, color=ERU_BLUE)

    # Faculty
    tx = _txbox(sl, Inches(2), Inches(3.12), Inches(9.3), Inches(0.55))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "كلية الألسن واللغات التقنية", size=15, color=DARK_GRAY)

    # Course
    tx = _txbox(sl, Inches(2), Inches(3.65), Inches(9.3), Inches(0.5))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "بحث في مادة: فن السينما", size=14, bold=True, color=ERU_RED)

    # Decorative line
    _rect(sl, Inches(3), Inches(4.2), Inches(7.3), Pt(2), fill=ERU_RED)

    # Film title
    tx = _txbox(sl, Inches(1.5), Inches(4.3), Inches(10.3), Inches(0.85))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "فيلم: الزوجة الثانية  (1967)", size=34, bold=True, color=NEAR_BLACK)

    # Thin line
    _rect(sl, Inches(3), Inches(5.2), Inches(7.3), Pt(1), fill=MED_GRAY)

    # Student info
    tx = _txbox(sl, Inches(1.5), Inches(5.28), Inches(10.3), Inches(0.5))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "إعداد:  أميرة عماد صلاح   |   ID: 249165", size=14, color=DARK_GRAY)

    # Supervisor
    tx = _txbox(sl, Inches(1.5), Inches(5.78), Inches(10.3), Inches(0.5))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "تحت إشراف: د. إيناس حسني", size=14, color=DARK_GRAY)

    # Year
    tx = _txbox(sl, Inches(1.5), Inches(6.28), Inches(10.3), Inches(0.45))
    p = _para(tx.text_frame, clear=True); p.alignment = PP_ALIGN.CENTER
    _run(p, "2025 – 2026", size=12, color=MED_GRAY, rtl_lang=False)

    return sl


def slide_film_data(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "بيانات الفيلم", logo_path)
    add_footer(sl, page_num, total)

    # Two-column grid
    col_gap   = Inches(0.6)
    col_w     = (W - 2 * MARGIN - col_gap) / 2
    top       = Inches(1.45)
    row_h     = Inches(0.52)

    right_data = [
        ("label", "اسم الفيلم",          "الزوجة الثانية"),
        ("label", "سنة الإصدار",          "14 أكتوبر 1967"),
        ("label", "مدة الفيلم",           "112 دقيقة"),
        ("label", "البلد",               "جمهورية مصر العربية"),
        ("label", "اللغة",               "العربية"),
        ("label", "النوع",               "دراما اجتماعية – أبيض وأسود"),
    ]

    left_data = [
        ("label", "المخرج",              "صلاح أبو سيف"),
        ("label", "السيناريو والحوار",    "محمد مصطفى سامي"),
        ("label", "المنتج",              "رمسيس نجيب"),
        ("label", "التصوير",             "عبد الحليم نصر"),
        ("label", "المونتاج",            "سعيد الشيخ"),
        ("label", "مهندس الصوت",         "حسن التوني"),
        ("label", "الموسيقى",            "فؤاد الظواهري"),
    ]

    # Right column (Arabic reading order – appears on the right)
    right_l = MARGIN + col_w + col_gap
    for i, (_, lbl, val) in enumerate(right_data):
        add_ar_textbox(sl, right_l, top + i * row_h, col_w, row_h,
                       [("label", lbl, val)], size=13)

    # Left column
    for i, (_, lbl, val) in enumerate(left_data):
        add_ar_textbox(sl, MARGIN, top + i * row_h, col_w, row_h,
                       [("label", lbl, val)], size=13)

    # Decorative side stripe
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)
    return sl


def slide_brief_overview(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "نبذة مختصرة عن الفيلم", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    lines = [
        "فيلم الزوجة الثانية (1967) واحد من أبرز روائع السينما المصرية الواقعية،",
        "أخرجه المخرج الكبير صلاح أبو سيف الملقّب بـ\"أبو السينما الواقعية المصرية\".",
        " ",
        "يرصد الفيلم بعين ناقدة جوهر العلاقات الاجتماعية في الريف المصري خلال ستينيات",
        "القرن الماضي، ويكشف عن الظلم الاجتماعي الواقع على المرأة الفلاحة،",
        "وتسلّط العُمَد وأصحاب النفوذ على الفقراء والمستضعفين.",
        " ",
        "يمزج الفيلم بين الواقعية الصارخة والإبداع الفني في الأداء والتصوير والإضاءة،",
        "مما أكسبه مكانة بارزة في تاريخ السينما العربية والعالمية.",
    ]
    add_ar_textbox(sl, MARGIN, Inches(1.45),
                   W - 2 * MARGIN, H - Inches(1.9),
                   lines, size=15, leading=3)
    return sl


def slide_film_summary(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "ملخص الفيلم", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    lines = [
        "تدور أحداث الفيلم في قرية بالريف المصري. العمدة عثمان (صلاح منصور)، رجلٌ مستبدٌ",
        "يحكم القرية بالظلم والقوة، ويعاني من عقم زوجته ولهفته على إنجاب وريث.",
        " ",
        "يقرر العمدة الزواج سرًّا من فاطمة (سعاد حسني)، خادمته الشابة الجميلة،",
        "رغم أنها متزوجة من أبو العلا (شكري سرحان). يُجبر العمدة أبا العلا على",
        "تطليق فاطمة بالتهديد والتلفيق الكاذب.",
        " ",
        "غير أن فاطمة الذكية تتحايل على العمدة وتمتنع عنه، بينما تلتقي سرًّا بزوجها",
        "الحقيقي. حين تُعلن حملها، يُصاب العمدة بجلطة دماغية من فرحته اعتقادًا",
        "بأن الولد منه، فيموت.",
        " ",
        "تنكشف الحقيقة بأن الطفل من أبو العلا، فتعود فاطمة لزوجها الحقيقي،",
        "وتُعاد الأراضي المسلوبة إلى أصحابها الشرعيين.",
    ]
    add_ar_textbox(sl, MARGIN, Inches(1.45),
                   W - 2 * MARGIN, H - Inches(1.9),
                   lines, size=14, leading=2)
    return sl


def slide_establishing_shot(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "اللقطة التأسيسية  –  أين يقع الفيلم؟", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    # Text column (right)
    content_w = W - 2 * MARGIN - Inches(4.2) - Inches(0.3)
    lines = [
        ("heading", "الموقع الجغرافي"),
        ("bullet", "تدور أحداث الفيلم في قرية ريفية بمنطقة الريف المصري."),
        ("bullet", "تمثّل القرية الريف المصري في عمومه وليس قرية بعينها."),
        " ",
        ("heading", "دلالة الإطار الجغرافي"),
        ("bullet", "تبدأ اللقطات التأسيسية بمشاهد عريضة (Wide Shot) للحقول الزراعية والنيل."),
        ("bullet", "تُعرّف المشاهد بالبيئة الاجتماعية: المساكن الطينية والفقر."),
        ("bullet", "يُرسخ الإطار الجغرافي الفجوة الطبقية: دار العمدة الفارهة في مقابل بيوت الفلاحين."),
        ("bullet", "البيئة الريفية الواقعية تمنح الفيلم طابعه الوثائقي الحي."),
    ]
    add_ar_textbox(sl, MARGIN, Inches(1.45), content_w, H - Inches(1.95),
                   lines, size=13, leading=1)

    # Image placeholder (left side)
    img_l = MARGIN + content_w + Inches(0.3)
    add_img_placeholder(sl, img_l, Inches(1.45), Inches(4.0), Inches(5.7),
                        "لقطة تأسيسية – الريف المصري")
    return sl


def slide_cast(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "الممثلون وأدوارهم", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    cast = [
        ("سعاد حسني",    "فاطمة",    "الزوجة الشابة الذكية، ضحية الظلم المزدوج."),
        ("شكري سرحان",   "أبو العلا", "زوج فاطمة الحقيقي، الفلاح الغلبان."),
        ("صلاح منصور",   "العمدة عثمان", "العمدة المستبد، الذي يرمز للسلطة الجائرة."),
        ("سناء جميل",    "حفيظة",    "زوجة العمدة الأولى العقيم."),
        ("حسن البارودي", "دور مساعد", "من أبرز وجوه التمثيل الواقعي."),
        ("محمد نوح",     "دور مساعد", ""),
    ]

    row_h   = Inches(0.85)
    top     = Inches(1.48)
    col1_w  = Inches(2.1)   # actor name
    col2_w  = Inches(2.2)   # role
    col3_w  = W - 2*MARGIN - col1_w - col2_w - Inches(0.3)

    # Header row
    for lbl, l in [("الممثل", W - MARGIN - col1_w),
                   ("الدور", W - MARGIN - col1_w - col2_w - Inches(0.1)),
                   ("الوصف", MARGIN)]:
        tx = _txbox(sl, l, top - Inches(0.35), col1_w if lbl != "الوصف" else col3_w, Inches(0.35))
        p = _para(tx.text_frame, clear=True); _rtl(p)
        _run(p, lbl, size=12, bold=True, color=WHITE)
    _rect(sl, MARGIN, top - Inches(0.35), W - 2*MARGIN, Inches(0.35), fill=ERU_BLUE)

    for i, (actor, role, desc) in enumerate(cast):
        y = top + i * row_h
        # alternating row shade
        if i % 2 == 0:
            _rect(sl, MARGIN, y, W - 2*MARGIN, row_h, fill=RGBColor(248, 248, 252))

        # Actor name
        tx = _txbox(sl, W - MARGIN - col1_w, y + Inches(0.06), col1_w, row_h - Inches(0.12))
        p = _para(tx.text_frame, clear=True); _rtl(p)
        _run(p, actor, size=13, bold=True, color=ERU_BLUE)

        # Role
        tx = _txbox(sl, W - MARGIN - col1_w - col2_w - Inches(0.1),
                    y + Inches(0.06), col2_w, row_h - Inches(0.12))
        p = _para(tx.text_frame, clear=True); _rtl(p)
        _run(p, role, size=13, color=ERU_RED)

        # Description
        tx = _txbox(sl, MARGIN, y + Inches(0.06), col3_w, row_h - Inches(0.12))
        p = _para(tx.text_frame, clear=True); _rtl(p)
        _run(p, desc, size=12, color=DARK_GRAY)

    return sl


def slide_production(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "الإنتاج والشركة المنتجة", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    # Left info box
    info_w = Inches(5.5)
    lines_prod = [
        ("heading", "بيانات الإنتاج"),
        ("label", "المنتج",           "رمسيس نجيب"),
        ("label", "الشركة المنتجة",   "أفلام رمسيس"),
        ("label", "استوديوهات التصوير", "استوديو نحاس – شركة القاهرة للإنتاج السينمائي"),
        ("label", "سنة الإنتاج",      "1967"),
        ("label", "دولة الإنتاج",     "جمهورية مصر العربية"),
        " ",
        ("heading", "أهمية شركة أفلام رمسيس"),
        ("bullet", "واحدة من أعرق شركات الإنتاج السينمائي المصري."),
        ("bullet", "أسهمت في إنتاج كثير من الأفلام الواقعية الكلاسيكية."),
        ("bullet", "دعمت المخرجين الراغبين في معالجة القضايا الاجتماعية."),
    ]
    add_ar_textbox(sl, W - MARGIN - info_w, Inches(1.45),
                   info_w, H - Inches(1.9), lines_prod, size=13, leading=2)

    # Right: context box
    ctx_l = MARGIN
    ctx_w = W - 2*MARGIN - info_w - Inches(0.4)
    lines_ctx = [
        ("heading", "السياق التاريخي للإنتاج"),
        ("bullet", "أُنتج الفيلم في حقبة ستينيات القرن الماضي، التي شهدت ذروة"),
        "         السينما المصرية الواقعية وزخمها الاجتماعي.",
        ("bullet", "جاء الإنتاج في إطار موجة من الأعمال الناقدة لواقع الريف المصري."),
        ("bullet", "استُعين بالتصوير في مواقع حقيقية بالقرى المصرية لإضفاء الأصالة."),
        ("bullet", "أسهم الفيلم في رسم ملامح \"المدرسة الواقعية\" في السينما العربية."),
        " ",
        ("heading", "عن المخرج صلاح أبو سيف"),
        ("bullet", "مخرج مصري عملاق، يُلقَّب بـ\"أبو السينما الواقعية المصرية\"."),
        ("bullet", "تأثّر بالمدرسة الإيطالية الواقعية الجديدة (Neorealism)."),
        ("bullet", "من أبرز أعماله: الفتوة، ريا وسكينة، بداية ونهاية."),
    ]
    add_ar_textbox(sl, ctx_l, Inches(1.45), ctx_w, H - Inches(1.9),
                   lines_ctx, size=13, leading=2)
    return sl


def slide_lighting(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "الإضاءة", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    content_w = W - 2 * MARGIN - Inches(4.0) - Inches(0.3)
    lines = [
        ("heading", "نوع الإضاءة المستخدمة"),
        ("bullet", "تعتمد الإضاءة الطبيعية بصورة رئيسية في مشاهد الخارج، مما يُضفي على الفيلم طابعًا وثائقيًا حيًّا."),
        ("bullet", "تُستخدم إضاءة اصطناعية محدودة في مشاهد الداخل، مع الحرص على محاكاة الضوء الطبيعي."),
        " ",
        ("heading", "التوظيف الدرامي للإضاءة"),
        ("bullet", "التباين الحاد (High Contrast) في مشاهد العمدة يُعمّق إحساسنا بشخصيته القاتمة ونفوذه الجائر."),
        ("bullet", "الإضاءة الناعمة المنبعثة من الضوء الطبيعي في مشاهد فاطمة وأبو العلا تُعبّر عن البراءة والمشاعر الإنسانية الصادقة."),
        ("bullet", "التصوير بالأبيض والأسود يجعل الإضاءة أداةً درامية أولى لا يمكن الاستغناء عنها."),
        " ",
        ("heading", "الأثر الفني"),
        ("bullet", "رسّخت الإضاءة التعبيرية الرؤية الأخلاقية للفيلم: النور رمزٌ للحق، والظلام رمزٌ للطغيان والجور."),
    ]
    add_ar_textbox(sl, MARGIN, Inches(1.45), content_w, H - Inches(1.95),
                   lines, size=13, leading=1)

    # Image placeholder
    img_l = MARGIN + content_w + Inches(0.3)
    add_img_placeholder(sl, img_l, Inches(1.45), Inches(3.8), Inches(3.7),
                        "مثال على توظيف الإضاءة في الفيلم")
    return sl


def slide_cinematography(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "التصوير وحركة الكاميرا", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    lines = [
        ("label", "مدير التصوير", "عبد الحليم نصر"),
        " ",
        ("heading", "أنواع اللقطات المستخدمة"),
        ("bullet", "اللقطة العريضة (Wide Shot / Establishing Shot): لإبراز الحجم الاجتماعي وسعة المكان."),
        ("bullet", "اللقطة المتوسطة (Medium Shot): الأساس في مشاهد الحوار."),
        ("bullet", "اللقطة القريبة (Close-Up): لرصد الانفعالات الدقيقة والصراعات الداخلية."),
        " ",
        ("heading", "حركة الكاميرا"),
        ("bullet", "الكاميرا الثابتة (Static): تُهيمن على المشاهد وتُكسبها طابعًا وثائقيًا."),
        ("bullet", "الحركة الأفقية (Pan): لمتابعة الشخصيات داخل الفضاء القروي."),
        ("bullet", "غياب الزوايا الدرامية المصطنعة: الواقعية تقتضي تصويرًا رصينًا وهادئًا."),
        " ",
        ("heading", "التأثير الفني للتصوير"),
        ("bullet", "الأبيض والأسود ليس مجرد قيد تقني، بل اختيار فني يُعمّق الواقعية."),
        ("bullet", "التصوير الميداني في القرى الحقيقية يمنح الصورة أصالتها."),
    ]
    add_ar_textbox(sl, MARGIN, Inches(1.45),
                   W - 2 * MARGIN, H - Inches(1.9),
                   lines, size=13, leading=1)
    return sl


def slide_sound(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "الصوتيات والموسيقى التصويرية", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    col_w = (W - 2 * MARGIN - Inches(0.5)) / 2

    lines_l = [
        ("heading", "الموسيقى التصويرية"),
        ("label", "الموسيقى",  "فؤاد الظواهري"),
        ("bullet", "وُظِّفت الموسيقى التصويرية بشكل انتقائي لتعزيز الذروات الدرامية."),
        ("bullet", "اعتمدت على عناصر من الموسيقى الشعبية الريفية المصرية."),
        ("bullet", "تتوارى الموسيقى في مشاهد الحوار لإبقاء الواقعية سيدةً للموقف."),
        ("bullet", "توظيف المقام النغمي الحزين في مشاهد الظلم الاجتماعي."),
    ]
    lines_r = [
        ("heading", "الأصوات البيئية"),
        ("label", "مهندس الصوت", "حسن التوني"),
        ("bullet", "الأصوات الطبيعية (أصوات الحيوانات، المياه، الريح) تُعزّز الواقعية."),
        ("bullet", "أصوات السوق والحياة الريفية تصنع عمقًا صوتيًا مقنعًا."),
        ("bullet", "الحوار هو العمود الفقري للمسار الصوتي في الفيلم."),
        ("bullet", "غياب الموسيقى في اللحظات الحاسمة يُضخّم ثقل الصمت."),
    ]
    add_ar_textbox(sl, W - MARGIN - col_w, Inches(1.45), col_w, H - Inches(1.9),
                   lines_l, size=13, leading=2)
    add_ar_textbox(sl, MARGIN, Inches(1.45), col_w, H - Inches(1.9),
                   lines_r, size=13, leading=2)
    return sl


def slide_decor(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "الديكور وأثره في القيمة الفنية", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    content_w = W - 2 * MARGIN - Inches(3.9) - Inches(0.3)
    lines = [
        ("heading", "عناصر الديكور"),
        ("bullet", "المساكن الطينية والأزقة الضيقة: تعكس الفقر وضيق الأفق الاجتماعي."),
        ("bullet", "دار العمدة الأكثر اتساعًا وأثاثًا: ترمز للسلطة والثروة."),
        ("bullet", "الأدوات الزراعية ومستلزمات الحياة اليومية: تُعمّق الواقعية."),
        ("bullet", "أواني الماء التي تحملها النساء على الرؤوس: صورة معبّرة عن المعاناة."),
        " ",
        ("heading", "الأزياء"),
        ("bullet", "ملابس تقليدية (جلابيب، طرح، عباءات) تُؤطّر الشخصيات في بيئتها."),
        ("bullet", "الفجوة الواضحة بين ملابس العمدة وملابس الفلاحين تُجسّد التفاوت الطبقي."),
        " ",
        ("heading", "أثر الديكور على القيمة الفنية"),
        ("bullet", "أسهم الديكور الأصيل في تحويل الفيلم إلى وثيقة بصرية عن الريف المصري."),
        ("bullet", "الواقعية الديكورية تُعزز مصداقية الأداء وتُغني تجربة المشاهد."),
        ("bullet", "ساعد في نقل الرسالة الاجتماعية دون خطاب مباشر أو مبالغة."),
    ]
    add_ar_textbox(sl, W - MARGIN - content_w, Inches(1.45),
                   content_w, H - Inches(1.9), lines, size=13, leading=1)

    # Image placeholder (left side)
    add_img_placeholder(sl, MARGIN, Inches(1.45), Inches(3.7), Inches(5.7),
                        "ديكور القرية – مشاهد حقيقية من الريف المصري")
    return sl


def slide_director_message(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "رسالة المخرج – ما أراد صلاح أبو سيف إيصاله", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    col_w = (W - 2 * MARGIN - Inches(0.5)) / 2

    lines_r = [
        ("heading", "القضايا الاجتماعية"),
        ("bullet", "فضح استغلال المرأة في الريف المصري وتحوّلها إلى أداة لخدمة النفوذ."),
        ("bullet", "إدانة سلطة العمدة الجائرة وانتهاكها للحق والكرامة الإنسانية."),
        ("bullet", "إبراز الفجوة الطبقية الحادة بين أصحاب النفوذ والفلاحين البسطاء."),
        ("bullet", "إعلاء قيمة الحب والوفاء الزوجي في مواجهة القهر والإكراه."),
    ]
    lines_l = [
        ("heading", "الرسائل الفنية والإنسانية"),
        ("bullet", "توظيف السينما الواقعية أداةً للنقد الاجتماعي والتوثيق الحضاري."),
        ("bullet", "إثبات أن المرأة الريفية ليست كائنًا سلبيًا بل امرأة ذكية مقاومة."),
        ("bullet", "الدعوة إلى الإصلاح الاجتماعي وانتزاع الحقوق المسلوبة."),
        ("bullet", "تصوير الشعب المصري في صورته الحقيقية بعيدًا عن التجميل الزائف."),
    ]
    add_ar_textbox(sl, W - MARGIN - col_w, Inches(1.45), col_w, H - Inches(1.9),
                   lines_r, size=13, leading=3)
    add_ar_textbox(sl, MARGIN, Inches(1.45), col_w, H - Inches(1.9),
                   lines_l, size=13, leading=3)

    # Quote box
    quote_top = H - Inches(2.2)
    _rect(sl, MARGIN, quote_top, W - 2*MARGIN, Inches(0.85),
          fill=RGBColor(245, 245, 248), line=ERU_BLUE, line_pt=0.5)
    tx = _txbox(sl, MARGIN + Inches(0.2), quote_top + Inches(0.06),
                W - 2*MARGIN - Inches(0.4), Inches(0.75))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "\"السينما الواقعية هي المرآة الصادقة التي يُرى فيها الوجه الحقيقي للمجتمع\"",
         size=13, italic=True, color=ERU_BLUE)
    p2 = tx.text_frame.add_paragraph(); _rtl(p2, PP_ALIGN.CENTER)
    _run(p2, "– صلاح أبو سيف", size=11, color=DARK_GRAY)
    return sl


def slide_learnings(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "استفادتنا من الفيلم  –  المغزى والرسالة", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_BLUE)

    col_w = (W - 2 * MARGIN - Inches(0.5)) / 2

    lines_r = [
        ("heading", "الاستفادة الفكرية والإنسانية"),
        ("bullet", "تعلّمنا أن الفن الحقيقي ينبثق من رحم المجتمع ويُعالج قضاياه الحقيقية."),
        ("bullet", "أدركنا خطورة السلطة حين تُفرّغ من الضمير والعدل."),
        ("bullet", "أكّد الفيلم أن المرأة قادرة على المقاومة والذكاء حتى في أقسى الظروف."),
        ("bullet", "استفدنا درسًا بليغًا: الظلم لا يدوم مهما اتكأ على النفوذ والثروة."),
    ]
    lines_l = [
        ("heading", "الاستفادة السينمائية والأكاديمية"),
        ("bullet", "فهم آليات السينما الواقعية وفلسفتها في مقاربة الواقع."),
        ("bullet", "دراسة توظيف الإضاءة والتصوير والصوت خدمةً للمحتوى لا للبهرجة."),
        ("bullet", "إدراك أن الفيلم وثيقة ثقافية تاريخية لا مجرد ترفيه."),
        ("bullet", "السينما أداةٌ للتغيير الاجتماعي حين تُمسك بها أيدٍ واعية وضمائر حرة."),
    ]
    add_ar_textbox(sl, W - MARGIN - col_w, Inches(1.45), col_w, H - Inches(1.95),
                   lines_r, size=13, leading=3)
    add_ar_textbox(sl, MARGIN, Inches(1.45), col_w, H - Inches(1.95),
                   lines_l, size=13, leading=3)

    # Message highlight bar
    _rect(sl, MARGIN, H - Inches(1.75), W - 2*MARGIN, Inches(1.38),
          fill=ERU_BLUE)
    tx = _txbox(sl, MARGIN + Inches(0.3), H - Inches(1.75) + Inches(0.12),
                W - 2*MARGIN - Inches(0.6), Inches(1.15))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "الرسالة الجوهرية:", size=14, bold=True, color=RGBColor(255, 220, 180))
    p2 = tx.text_frame.add_paragraph(); _rtl(p2, PP_ALIGN.CENTER)
    _run(p2, "الكرامة الإنسانية لا تُباع ولا تُسلب، وإن طالت ليلة الظالمين فإن الفجر آتٍ لا محالة.", size=13, color=WHITE)
    return sl


def slide_images_gallery(prs, logo_path, page_num, total):
    """Slide showing film image placeholders for user to fill in."""
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    add_header(sl, "مشاهد من الفيلم", logo_path)
    add_footer(sl, page_num, total)
    _rect(sl, 0, 0, Inches(0.08), H, fill=ERU_RED)

    captions = [
        "مشهد افتتاحي – الريف المصري",
        "مشهد العمدة وفاطمة",
        "مشهد أبو العلا في الحقل",
        "مشهد المواجهة",
    ]

    img_w = (W - 2 * MARGIN - Inches(0.3)) / 2
    img_h = (H - Inches(1.9) - Inches(0.3)) / 2

    positions = [
        (W - MARGIN - img_w, Inches(1.45)),
        (MARGIN, Inches(1.45)),
        (W - MARGIN - img_w, Inches(1.45) + img_h + Inches(0.15)),
        (MARGIN, Inches(1.45) + img_h + Inches(0.15)),
    ]

    for i, ((l, t), cap) in enumerate(zip(positions, captions)):
        add_img_placeholder(sl, l, t, img_w, img_h, cap)

    return sl


def slide_thank_you(prs, logo_path, page_num, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(sl)
    _rect(sl, 0, 0, Inches(0.12), H, fill=ERU_RED)
    _rect(sl, 0, H - Inches(0.12), W, Inches(0.12), fill=ERU_BLUE)

    add_logo(sl, logo_path)

    # Large thank-you
    tx = _txbox(sl, Inches(1.5), Inches(2.2), Inches(10.3), Inches(1.2))
    p = _para(tx.text_frame, clear=True); _rtl(p, PP_ALIGN.CENTER)
    _run(p, "شكرًا جزيلًا", size=44, bold=True, color=ERU_BLUE)

    _rect(sl, Inches(3.5), Inches(3.5), Inches(6.3), Pt(2), fill=ERU_RED)

    tx2 = _txbox(sl, Inches(1.5), Inches(3.65), Inches(10.3), Inches(0.65))
    p2 = _para(tx2.text_frame, clear=True); _rtl(p2, PP_ALIGN.CENTER)
    _run(p2, "أميرة عماد صلاح   |   ID: 249165", size=16, color=DARK_GRAY)

    tx3 = _txbox(sl, Inches(1.5), Inches(4.3), Inches(10.3), Inches(0.55))
    p3 = _para(tx3.text_frame, clear=True); _rtl(p3, PP_ALIGN.CENTER)
    _run(p3, "تحت إشراف: د. إيناس حسني", size=14, color=DARK_GRAY)

    tx4 = _txbox(sl, Inches(1.5), Inches(4.9), Inches(10.3), Inches(0.55))
    p4 = _para(tx4.text_frame, clear=True); _rtl(p4, PP_ALIGN.CENTER)
    _run(p4, "كلية الألسن واللغات التقنية  –  الجامعة المصرية الروسية", size=13, color=DARK_GRAY)

    # References
    tx5 = _txbox(sl, Inches(1.5), Inches(5.65), Inches(10.3), Inches(0.65))
    p5 = _para(tx5.text_frame, clear=True); _rtl(p5, PP_ALIGN.CENTER)
    _run(p5, "المصادر: ويكيبيديا العربية | elcinema.com | IMDb", size=11, color=MED_GRAY)

    return sl


# ═══════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════

def build_presentation(output_path="الزوجة_الثانية_بحث_فن_السينما.pptx"):
    logo_path = "eru_logo.png"

    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H

    # Count slides ahead of time
    TOTAL = 12

    # Build all slides
    slide_cover(prs, logo_path)
    slide_film_data(prs, logo_path, 2, TOTAL)
    slide_brief_overview(prs, logo_path, 3, TOTAL)
    slide_film_summary(prs, logo_path, 4, TOTAL)
    slide_establishing_shot(prs, logo_path, 5, TOTAL)
    slide_cast(prs, logo_path, 6, TOTAL)
    slide_production(prs, logo_path, 7, TOTAL)
    slide_lighting(prs, logo_path, 8, TOTAL)
    slide_cinematography(prs, logo_path, 9, TOTAL)
    slide_sound(prs, logo_path, 10, TOTAL)
    slide_decor(prs, logo_path, 11, TOTAL)
    slide_director_message(prs, logo_path, 12, TOTAL)
    slide_learnings(prs, logo_path, 13, TOTAL)
    slide_images_gallery(prs, logo_path, 14, TOTAL)
    slide_thank_you(prs, logo_path, 15, TOTAL)

    prs.save(output_path)
    print(f"\n✓ Presentation saved: {output_path}")
    print(f"  Slides: {len(prs.slides)}")
    return output_path


if __name__ == "__main__":
    build_presentation()
