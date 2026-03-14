"""
Cinema Arts Assignment - PowerPoint Presentation Generator
Film: الزوجة الثانية (The Second Wife, 1967)
Student: Amira Emad Salah | ID: 249165
Supervisor: Dr. Inas Hosny
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree
import copy

# ── Color Palette (Minimalist) ──────────────────────────────────────────────
DARK_NAVY   = RGBColor(0x1A, 0x27, 0x44)   # deep navy – headers / accents
GOLD        = RGBColor(0xC9, 0xA8, 0x4C)   # gold – decorative line / highlights
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY  = RGBColor(0xF5, 0xF5, 0xF5)   # slide backgrounds
MID_GRAY    = RGBColor(0x8A, 0x8A, 0x8A)   # secondary text
DARK_TEXT   = RGBColor(0x22, 0x22, 0x22)   # body text

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


# ── Helper – set RTL on every paragraph in a text frame ─────────────────────
def set_rtl(tf):
    for para in tf.paragraphs:
        pPr = para._p.get_or_add_pPr()
        pPr.set("rtl", "1")


# ── Helper – add a text box and return the text-frame ───────────────────────
def add_textbox(slide, text, left, top, width, height,
                font_name="Arial", font_size=18, bold=False, italic=False,
                color=DARK_TEXT, align=PP_ALIGN.RIGHT, rtl=True,
                bg_color=None, word_wrap=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap

    if bg_color:
        fill = txBox.fill
        fill.solid()
        fill.fore_color.rgb = bg_color

    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color

    if rtl:
        set_rtl(tf)
    return tf


# ── Helper – draw a thin horizontal rule (gold line) ────────────────────────
def add_gold_line(slide, top, left=Inches(0.5), width=Inches(12.33), thickness=Pt(2)):
    line = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, Inches(0.04)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = GOLD
    line.line.fill.background()


# ── Helper – draw the logo badge (top-right corner every slide) ─────────────
def add_logo_badge(slide):
    """University logo placeholder – top-right corner."""
    badge = slide.shapes.add_shape(
        1,
        Inches(11.8), Inches(0.12), Inches(1.35), Inches(0.7)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = DARK_NAVY
    badge.line.fill.background()

    tf = badge.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = "كلية الألسن"
    run.font.name = "Arial"
    run.font.size = Pt(8)
    run.font.bold = True
    run.font.color.rgb = GOLD
    set_rtl(tf)

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = "واللغات التقنية"
    r2.font.name = "Arial"
    r2.font.size = Pt(7)
    r2.font.color.rgb = WHITE
    set_rtl(tf)


# ── Helper – image placeholder box ──────────────────────────────────────────
def add_image_placeholder(slide, caption, left, top, width, height):
    box = slide.shapes.add_shape(1, left, top, width, height)
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xD8, 0xD8, 0xD8)
    box.line.color.rgb = GOLD
    box.line.width = Pt(1.5)

    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = f"📷\n{caption}"
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.color.rgb = MID_GRAY
    set_rtl(tf)


# ── Helper – set slide background color ─────────────────────────────────────
def set_slide_bg(slide, color=LIGHT_GRAY):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


# ══════════════════════════════════════════════════════════════════════════════
#  SLIDE BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def slide_01_title(prs):
    """Cover / Title slide."""
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, DARK_NAVY)

    # ── Left gold accent bar ─────────────────────────────────────────────────
    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.18), SLIDE_H)
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()

    # ── Logo badge ──────────────────────────────────────────────────────────
    add_logo_badge(slide)

    # ── Film title (Arabic) ──────────────────────────────────────────────────
    add_textbox(slide, "الزوجة الثانية",
                Inches(1), Inches(0.9), Inches(11), Inches(1.4),
                font_size=52, bold=True, color=GOLD,
                align=PP_ALIGN.CENTER)

    # ── Subtitle: subject ────────────────────────────────────────────────────
    add_textbox(slide, "بحث في مادة فن السينما",
                Inches(1), Inches(2.35), Inches(11), Inches(0.6),
                font_size=22, color=WHITE, align=PP_ALIGN.CENTER)

    # ── Gold separator ───────────────────────────────────────────────────────
    add_gold_line(slide, Inches(3.1))

    # ── Student info block ───────────────────────────────────────────────────
    info_lines = [
        ("إعداد الطالبة:", 16, MID_GRAY, False),
        ("أميرة عماد صلاح", 22, WHITE, True),
        ("الرقم الجامعي:  249165", 16, MID_GRAY, False),
    ]
    top = Inches(3.3)
    for text, size, clr, bld in info_lines:
        add_textbox(slide, text,
                    Inches(1), top, Inches(11), Inches(0.5),
                    font_size=size, color=clr, bold=bld,
                    align=PP_ALIGN.CENTER)
        top += Inches(0.48)

    add_gold_line(slide, Inches(4.82))

    add_textbox(slide, "تحت إشراف الدكتورة: إيناس حسني",
                Inches(1), Inches(4.95), Inches(11), Inches(0.55),
                font_size=17, color=WHITE, align=PP_ALIGN.CENTER)

    # ── Year / footer ────────────────────────────────────────────────────────
    add_textbox(slide, "العام الدراسي 2025 / 2026",
                Inches(1), Inches(6.7), Inches(11), Inches(0.45),
                font_size=13, color=MID_GRAY, align=PP_ALIGN.CENTER)

    return slide


def slide_02_film_data(prs):
    """Film data from Wikipedia."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    # ── Header bar ───────────────────────────────────────────────────────────
    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()

    add_textbox(slide, "بيانات الفيلم",
                Inches(0.3), Inches(0.15), Inches(11), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)

    add_gold_line(slide, Inches(1.12))

    # ── Two-column data layout ────────────────────────────────────────────────
    col1 = [
        ("اسم الفيلم",       "الزوجة الثانية"),
        ("العنوان بالإنجليزية", "The Second Wife"),
        ("سنة الإنتاج",      "1967"),
        ("تاريخ العرض",      "14 أكتوبر 1967"),
        ("المدة",            "112 دقيقة"),
        ("اللون",            "أبيض وأسود"),
    ]
    col2 = [
        ("البلد",            "مصر"),
        ("اللغة",            "العربية"),
        ("النوع",            "دراما اجتماعية"),
        ("المخرج",           "صلاح أبو سيف"),
        ("المنتج",           "رمسيس نجيب"),
        ("الشركة المنتجة",   "أفلام القاهرة / أفلام رمسيس نجيب"),
    ]

    def draw_col(items, left_lbl, left_val, top_start):
        top = top_start
        for label, value in items:
            # label pill
            lbl_box = slide.shapes.add_shape(1, left_lbl, top, Inches(2.2), Inches(0.42))
            lbl_box.fill.solid()
            lbl_box.fill.fore_color.rgb = DARK_NAVY
            lbl_box.line.fill.background()
            tf_l = lbl_box.text_frame
            p = tf_l.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = label
            r.font.name = "Arial"
            r.font.size = Pt(12)
            r.font.bold = True
            r.font.color.rgb = WHITE
            set_rtl(tf_l)

            # value
            add_textbox(slide, value, left_val, top, Inches(4.0), Inches(0.42),
                        font_size=13, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
            top += Inches(0.52)

    draw_col(col1, Inches(6.9), Inches(2.7), Inches(1.3))
    draw_col(col2, Inches(13.1 - 2.2), Inches(13.1 - 2.2 - 4.2), Inches(1.3))
    # shift second col to right side
    # Redo with correct positions
    # We'll draw both cols properly
    # Left column starts at right (RTL layout: right side = col1, left = col2)

    return slide


def slide_02_film_data_v2(prs):
    """Film data – clean version."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "بيانات الفيلم  —  (المصدر: ويكيبيديا)",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=28, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    rows = [
        ("اسم الفيلم",          "الزوجة الثانية  (The Second Wife)"),
        ("سنة الإنتاج",         "1967"),
        ("تاريخ العرض",         "14 أكتوبر 1967"),
        ("المدة",               "112 دقيقة"),
        ("اللون",               "أبيض وأسود"),
        ("البلد / اللغة",       "مصر  /  العربية"),
        ("النوع",               "دراما اجتماعية واقعية"),
        ("المخرج",              "صلاح أبو سيف"),
        ("قصة",                 "أحمد رشدي صالح"),
        ("سيناريو وحوار",       "محمد مصطفى سامي  &  سعد الدين وهبة"),
        ("المنتج",              "رمسيس نجيب"),
        ("الشركة المنتجة",      "شركة القاهرة للإنتاج السينمائي (أفلام رمسيس نجيب)"),
        ("مدير التصوير",        "عبد الحليم نصر"),
        ("مونتاج",              "سعيد الشيخ"),
        ("مهندس الصوت",         "حسن التوني"),
        ("الموسيقى",            "فؤاد الظاهري  /  صلاح جاهين  /  سيد مكاوي"),
    ]

    col_size = len(rows) // 2 + len(rows) % 2
    top_start = Inches(1.25)
    row_h = Inches(0.355)

    for i, (label, value) in enumerate(rows):
        col = i // col_size          # 0 = right col, 1 = left col
        row = i % col_size

        if col == 0:
            lbl_left = Inches(8.8)
            val_left = Inches(4.7)
        else:
            lbl_left = Inches(2.15)
            val_left = Inches(0.25)

        top = top_start + row * row_h

        # label pill
        pill = slide.shapes.add_shape(1, lbl_left, top, Inches(2.1), Inches(0.32))
        pill.fill.solid()
        pill.fill.fore_color.rgb = DARK_NAVY
        pill.line.fill.background()
        tf_p = pill.text_frame
        p = tf_p.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = label
        r.font.name = "Arial"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = GOLD
        set_rtl(tf_p)

        add_textbox(slide, value, val_left, top, Inches(4.2), Inches(0.32),
                    font_size=11.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    # Separator between columns
    sep = slide.shapes.add_shape(1, Inches(6.55), Inches(1.25), Inches(0.05), Inches(5.9))
    sep.fill.solid()
    sep.fill.fore_color.rgb = GOLD
    sep.line.fill.background()

    return slide


def slide_03_brief_overview(prs):
    """نبذة مختصرة عن المخرج."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "نبذة مختصرة عن المخرج",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)

    add_textbox(slide,
        "صلاح أبو سيف (1915 – 1996)",
        Inches(0.5), Inches(1.2), Inches(12.3), Inches(0.6),
        font_size=22, bold=True, color=DARK_NAVY, align=PP_ALIGN.RIGHT)

    add_gold_line(slide, Inches(1.85))

    body = (
        "يُعدّ صلاح أبو سيف رائد الواقعية السينمائية في مصر، ولُقِّب بـ«أبو الواقعية».\n\n"
        "وُلد عام 1915 وبدأ مسيرته الفنية مساعدًا للمخرج كمال سليم، ثم درس السينما في روما\n"
        "حيث تأثّر بالواقعية الإيطالية (Neorealism).\n\n"
        "أخرج أكثر من 40 فيلمًا، وحصدت 8 منها مكانةً ضمن قائمة مكتبة الإسكندرية لأعظم مئة\n"
        "فيلم مصري — وهو رقم لم يبلغه مخرج آخر.\n\n"
        "تميّز بالتصوير في المواقع الحقيقية، ومعالجة قضايا الطبقات الفقيرة والظلم الاجتماعي،\n"
        "مستلهمًا من أعمال نجيب محفوظ وغيره من كبار الأدباء."
    )
    add_textbox(slide, body,
                Inches(0.5), Inches(2.0), Inches(8.5), Inches(5.0),
                font_size=15, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    add_image_placeholder(slide, "صورة المخرج\nصلاح أبو سيف",
                          Inches(9.3), Inches(1.9), Inches(3.5), Inches(4.8))

    return slide


def slide_04_summary(prs):
    """ملخص الفيلم."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "ملخص الفيلم",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    summary = (
        "تدور أحداث الفيلم في إحدى قرى الريف المصري في منتصف القرن العشرين،\n"
        "حيث يسيطر العمدة «عثمان» (صلاح منصور) — رجل ثري مستبدّ — على كل\n"
        "شؤون القرية بالمال والنفوذ.\n\n"
        "يعاني العمدة من عدم الإنجاب مع زوجته «حفيظة» (سناء جميل)، فيقرر\n"
        "الزواج من فتاة فقيرة اسمها «فاطمة» (سعاد حسني)، المتزوجة من\n"
        "«أبو العلا» (شكري سرحان).\n\n"
        "يستغل العمدة سلطته ليُرغم أبا العلا على تطليق فاطمة، ثم يُجبرها على\n"
        "الزواج منه زواجًا قسريًا.\n\n"
        "تلجأ فاطمة إلى ذكائها وحيلها المقاومة لاسترداد حريتها، فيما تتصاعد\n"
        "الصراعات داخل القرية بين المقهورين والمتسلطين، ويكشف الفيلم كيف\n"
        "يُدمِّر الظلم والجشع المجتمعات البسيطة."
    )
    add_textbox(slide, summary,
                Inches(0.5), Inches(1.25), Inches(12.3), Inches(5.8),
                font_size=15.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    return slide


def slide_05_director_message(prs):
    """ما يريد المخرج إيصاله."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "ما يريد المخرج إيصاله",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    points = [
        ("فضح الاستبداد والطغيان",
         "يُصوِّر أبو سيف كيف يستخدم أصحاب السلطة والمال القانونَ والدين أدواتٍ لقهر الضعفاء."),
        ("الدفاع عن حقوق المرأة",
         "فاطمة نموذج للمرأة المُستهدَفة التي ترفض الاستسلام وتقاوم بالوعي والذكاء."),
        ("نقد التفاوت الطبقي",
         "يعكس الفيلم الهوّة الواسعة بين الأغنياء المتنفذين والفلاحين المحرومين في الريف."),
        ("الواقعية كرسالة فنية",
         "اختار أبو سيف التصوير بالأبيض والأسود في مواقع حقيقية لتعميق الإحساس بالواقع\n"
         "وإجبار المشاهد على مواجهة الحقيقة دون تجميل."),
    ]

    top = Inches(1.3)
    for i, (title, text) in enumerate(points):
        # Number badge
        num = slide.shapes.add_shape(1, Inches(12.3), top, Inches(0.5), Inches(0.5))
        num.fill.solid()
        num.fill.fore_color.rgb = GOLD
        num.line.fill.background()
        tf_n = num.text_frame
        p = tf_n.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(i + 1)
        r.font.name = "Arial"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = DARK_NAVY

        add_textbox(slide, title,
                    Inches(0.5), top, Inches(11.6), Inches(0.45),
                    font_size=16, bold=True, color=DARK_NAVY, align=PP_ALIGN.RIGHT)
        add_textbox(slide, text,
                    Inches(0.5), top + Inches(0.42), Inches(11.6), Inches(0.65),
                    font_size=13.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
        top += Inches(1.22)

    return slide


def slide_06_establishing_shot(prs):
    """اللقطة التأسيسية."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "اللقطة التأسيسية  (Establishing Shot)",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=28, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    add_image_placeholder(slide, "لقطة عامة تُظهر\nالقرية المصرية / الريف",
                          Inches(0.5), Inches(1.25), Inches(5.5), Inches(4.5))

    add_image_placeholder(slide, "لقطة أخرى تأسيسية\nللبيئة والمكان",
                          Inches(6.5), Inches(1.25), Inches(6.0), Inches(4.5))

    desc = (
        "تنطلق أحداث الفيلم في قرية ريفية مصرية نائية، تُجسِّد البيئة الفلاحية\n"
        "بكل تفاصيلها: البيوت الطينية والحقول والأزقة الضيقة.\n\n"
        "تمنح اللقطة التأسيسية المشاهدَ إحساسًا فوريًا بالمكان والزمان، وتُوحي\n"
        "بالانعزال والسيطرة التي يمارسها العمدة على هذا الفضاء المغلق."
    )
    add_textbox(slide, desc,
                Inches(0.5), Inches(5.9), Inches(12.3), Inches(1.4),
                font_size=13.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    return slide


def slide_07_cast(prs):
    """الممثلون."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "الممثلون",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    cast = [
        ("سعاد حسني", "فاطمة", "بطلة الفيلم، الزوجة المُكرَهة على الزواج\nرمز المرأة الواعية المقاومة"),
        ("شكري سرحان", "أبو العلا", "زوج فاطمة الأول، الرجل الضعيف المقهور\nمن قِبَل سلطة العمدة"),
        ("صلاح منصور", "العمدة عثمان", "الشرير الغني المستبد\nيُجسِّد السلطة الفاسدة"),
        ("سناء جميل", "حفيظة", "الزوجة الأولى للعمدة\nتعاني العقم وتتألم في صمت"),
    ]

    col_w = Inches(3.0)
    spacing = Inches(0.2)
    total = len(cast)
    start_x = SLIDE_W - Inches(0.5) - total * col_w - (total - 1) * spacing

    for i, (name, role, desc) in enumerate(cast):
        x = Inches(13.33 - 0.5) - (i + 1) * col_w - i * spacing

        add_image_placeholder(slide, f"صورة\n{name}",
                              x, Inches(1.25), col_w - Inches(0.1), Inches(3.0))

        add_textbox(slide, name, x, Inches(4.35), col_w - Inches(0.1), Inches(0.45),
                    font_size=14, bold=True, color=DARK_NAVY, align=PP_ALIGN.CENTER)
        add_textbox(slide, f"({role})", x, Inches(4.78), col_w - Inches(0.1), Inches(0.4),
                    font_size=12, color=GOLD, bold=True, align=PP_ALIGN.CENTER)
        add_textbox(slide, desc, x, Inches(5.2), col_w - Inches(0.1), Inches(1.0),
                    font_size=11, color=DARK_TEXT, align=PP_ALIGN.CENTER)

    return slide


def slide_08_supporting_cast(prs):
    """ممثلون مساندون."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "ممثلون مساندون",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    supporting = [
        ("عبد المنعم إبراهيم",  "حسن",            "شخصية داعمة"),
        ("سهير المرشدي",        "دور نسائي مساند", "من أبرز الممثلات المصريات الكلاسيكيات"),
        ("حسن البارودي",        "دور مساند",       "—"),
    ]

    top = Inches(1.35)
    for name, role, note in supporting:
        row = slide.shapes.add_shape(1, Inches(0.5), top, Inches(12.3), Inches(0.55))
        row.fill.solid()
        row.fill.fore_color.rgb = WHITE
        row.line.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
        row.line.width = Pt(1)

        add_textbox(slide, name, Inches(9.5), top + Inches(0.05), Inches(3.0), Inches(0.45),
                    font_size=14, bold=True, color=DARK_NAVY, align=PP_ALIGN.RIGHT)
        add_textbox(slide, role, Inches(5.8), top + Inches(0.05), Inches(3.5), Inches(0.45),
                    font_size=13, color=GOLD, align=PP_ALIGN.RIGHT)
        add_textbox(slide, note, Inches(0.6), top + Inches(0.05), Inches(5.0), Inches(0.45),
                    font_size=12, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
        top += Inches(0.65)

    add_textbox(slide,
        "الطاقم الفني الكامل:",
        Inches(0.5), Inches(3.3), Inches(12.3), Inches(0.45),
        font_size=16, bold=True, color=DARK_NAVY, align=PP_ALIGN.RIGHT)

    crew_text = (
        "المخرج: صلاح أبو سيف  |  مدير التصوير: عبد الحليم نصر  |  مساعد التصوير: محسن نصر\n"
        "مونتاج: سعيد الشيخ  |  مهندس الصوت: حسن التوني  |  المنتج التنفيذي: رمسيس نجيب\n"
        "موسيقى: فؤاد الظاهري  |  أغاني: صلاح جاهين  |  ألحان: سيد مكاوي"
    )
    add_textbox(slide, crew_text,
                Inches(0.5), Inches(3.85), Inches(12.3), Inches(1.3),
                font_size=13.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    return slide


def slide_09_production(prs):
    """الإنتاج والشركة المنتجة."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "الإنتاج والشركة المنتجة",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    sections = [
        ("الشركة المنتجة",
         "شركة القاهرة للإنتاج السينمائي\n(أفلام رمسيس نجيب)\n\n"
         "أُسِّست الشركة على يد المنتج رمسيس نجيب، وكانت من أبرز شركات الإنتاج المصرية\n"
         "في حقبة الستينيات. تبنّت إنتاج أفلام واقعية ذات قيمة فنية واجتماعية رفيعة."),
        ("التصوير والطبع",
         "أُنجِز التصوير والتحميض والطبع في استوديوهات شركة القاهرة للإنتاج السينمائي\n"
         "(استوديو نحاس).\n\n"
         "اختار صلاح أبو سيف التصوير جزئيًا في مواقع حقيقية بالريف المصري، وفق مبادئ\n"
         "الواقعية التي تشترط البيئة الطبيعية الأصيلة على الاستوديو المُصطنَع."),
    ]

    top = Inches(1.25)
    for title, body in sections:
        t_box = slide.shapes.add_shape(1, Inches(0.5), top, Inches(12.3), Inches(0.45))
        t_box.fill.solid()
        t_box.fill.fore_color.rgb = DARK_NAVY
        t_box.line.fill.background()
        tf_t = t_box.text_frame
        p = tf_t.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = f"  {title}  "
        r.font.name = "Arial"
        r.font.size = Pt(15)
        r.font.bold = True
        r.font.color.rgb = GOLD
        set_rtl(tf_t)

        add_textbox(slide, body,
                    Inches(0.5), top + Inches(0.5), Inches(12.3), Inches(1.7),
                    font_size=14, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
        top += Inches(2.5)

    return slide


def slide_10_cinematography(prs):
    """التصوير وحركة الكاميرا."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "التصوير وحركة الكاميرا",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    items = [
        ("مدير التصوير", "عبد الحليم نصر — من أبرز مديري التصوير في السينما المصرية الكلاسيكية."),
        ("اللون", "صُوِّر الفيلم بالأبيض والأسود، وهو اختيار فني مقصود لتعميق الإحساس بالقسوة\nوالواقع الخشن، والابتعاد عن أي بريق يُجمِّل البؤس الاجتماعي."),
        ("اللقطات الواسعة", "استُخدمت اللقطات العامة (Wide Shots) لإظهار ضآلة الفرد أمام\nسلطة البيئة والمجتمع والعمدة."),
        ("لقطات القرب", "اعتمدت لقطات القرب (Close-ups) لتصوير تعابير وجوه الممثلين ونقل\nالألم والخوف والتمرد بشكل مباشر."),
        ("الكاميرا الثابتة والمتحركة",
         "الكاميرا الثابتة في مشاهد الحوار تعكس الجمود الاجتماعي.\n"
         "الكاميرا المتحركة (Tracking Shot) ترافق الشخصيات في لحظات التوتر\nلمشاركة المشاهد الإحساس بالخطر."),
        ("زاوية المنظور", "Low Angle لتصوير العمدة يُوحي بقوته وسيطرته.\n"
                          "High Angle لتصوير الضحايا يُوحي بضعفهم وانكسارهم."),
    ]

    top = Inches(1.2)
    for label, body in items:
        pill = slide.shapes.add_shape(1, Inches(9.5), top, Inches(3.3), Inches(0.32))
        pill.fill.solid()
        pill.fill.fore_color.rgb = GOLD
        pill.line.fill.background()
        tf_p = pill.text_frame
        p = tf_p.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = label
        r.font.name = "Arial"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = DARK_NAVY
        set_rtl(tf_p)

        add_textbox(slide, body,
                    Inches(0.5), top, Inches(8.8), Inches(0.55),
                    font_size=12, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
        top += Inches(0.98)

    return slide


def slide_11_lighting(prs):
    """الإضاءة."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "الإضاءة",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    lighting_text = (
        "تتميّز إضاءة الفيلم بطابعها الواقعي المُستلهَم من الضوء الطبيعي للريف المصري، وتعكس\n"
        "الحالة الدرامية لكل مشهد:\n\n"
        "•  الإضاءة الداكنة (Low Key Lighting): تُستخدَم في مشاهد الصراع والقهر والخوف،\n"
        "   لتُوحي بالكبت والظلام الروحي الذي يعيشه الضعفاء.\n\n"
        "•  الإضاءة الطبيعية: تُصوِّر فضاء الحقول والأزقة بضوء الشمس الحقيقي،\n"
        "   مما يمنح المشاهد إحساسًا بالواقعية التامة.\n\n"
        "•  التباين بين الضوء والظل: يُعبِّر بصريًا عن الصراع بين القوة والضعف،\n"
        "   بين الحق والباطل، بين البراءة والفساد.\n\n"
        "•  الإضاءة في مشاهد العمدة: تميل إلى الحدة والقسوة، مما يُجسِّد طبيعته المتسلطة."
    )
    add_textbox(slide, lighting_text,
                Inches(0.5), Inches(1.25), Inches(8.5), Inches(5.8),
                font_size=14.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    add_image_placeholder(slide, "مشهد يوضح الإضاءة\nفي الفيلم",
                          Inches(9.3), Inches(1.25), Inches(3.5), Inches(5.8))

    return slide


def slide_12_sound(prs):
    """الصوتيات."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_GRAY)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "الصوتيات والموسيقى",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    sections = [
        ("مهندس الصوت",
         "حسن التوني — اعتمد الفريق تقنية الدبلجة (Dubbing) التي أشاعها صلاح أبو سيف\n"
         "في السينما المصرية لضمان وضوح الحوار وجودة الصوت."),
        ("الموسيقى التصويرية",
         "فؤاد الظاهري — موسيقى هادئة تعكس وطأة الريف وثقل المشاعر.\n"
         "تتراوح بين الحزن العميق في مشاهد القهر والتوتر في مشاهد الصراع."),
        ("الأغاني",
         "كلمات: صلاح جاهين  |  ألحان: سيد مكاوي\n"
         "استُخدِمت الأغاني الشعبية الريفية لترسيخ الهوية المكانية وتعميق الأثر العاطفي."),
        ("الأصوات الطبيعية",
         "وظّف أبو سيف أصوات البيئة الريفية (حيوانات، ريح، أصوات بشرية) دون مبالغة،\n"
         "مما منح الفيلم أصالة تجعل المشاهد ينسى أنه أمام عمل فني مُصطنَع."),
    ]

    top = Inches(1.25)
    for title, body in sections:
        add_textbox(slide, f"  {title}",
                    Inches(0.5), top, Inches(12.3), Inches(0.38),
                    font_size=15, bold=True, color=DARK_NAVY,
                    bg_color=RGBColor(0xE8, 0xEA, 0xF0), align=PP_ALIGN.RIGHT)
        add_textbox(slide, body,
                    Inches(0.5), top + Inches(0.4), Inches(12.3), Inches(0.85),
                    font_size=13, color=DARK_TEXT, align=PP_ALIGN.RIGHT)
        top += Inches(1.42)

    return slide


def slide_13_decor(prs):
    """الديكور وأثره على القيمة الفنية."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_logo_badge(slide)

    hdr = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_W, Inches(1.1))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = DARK_NAVY
    hdr.line.fill.background()
    add_textbox(slide, "الديكور وأثره على القيمة الفنية للفيلم",
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.8),
                font_size=26, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.12))

    body = (
        "اعتمد الفيلم على ديكور الريف المصري الأصيل بكل بساطته وخشونته:\n\n"
        "•  البيوت الطينية والأزقة الترابية: تُجسِّد واقع الفلاحين وتؤكد فقرهم\n"
        "   وهشاشة وضعهم أمام سلطة العمدة.\n\n"
        "•  بيت العمدة: أكثر اتساعًا وزخرفةً مقارنة ببيوت الأهالي، ويعكس الفارق\n"
        "   الطبقي الصارخ داخل المجتمع الريفي.\n\n"
        "•  أثر الديكور على القيمة الفنية:\n"
        "   — منح الفيلم مصداقية واقعية جعلت قضاياه الاجتماعية أشد إيلامًا وتأثيرًا.\n"
        "   — ساعد الديكور المتقشف على إبراز الممثلين وتعابيرهم دون انشغال بصري.\n"
        "   — الفضاء الريفي المغلق يُعمِّق شعور الاختناق والعجز لدى المشاهد.\n"
        "   — تصميم المكان كان شريكًا درامياً حقيقياً في نقل فكرة القهر والسجن الاجتماعي."
    )
    add_textbox(slide, body,
                Inches(0.5), Inches(1.25), Inches(8.4), Inches(5.8),
                font_size=14, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

    add_image_placeholder(slide, "مشهد يُظهر الديكور\nالريفي في الفيلم",
                          Inches(9.2), Inches(1.25), Inches(3.7), Inches(5.8))

    return slide


def slide_14_message(prs):
    """الاستفادة والرسالة."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, DARK_NAVY)
    add_logo_badge(slide)

    add_textbox(slide, "الاستفادة من الفيلم والرسالة",
                Inches(0.5), Inches(0.25), Inches(12.3), Inches(0.9),
                font_size=30, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    add_gold_line(slide, Inches(1.15))

    points = [
        ("الرسالة الإنسانية",
         "أن الظلم مهما طال لا يدوم، وأن الإنسان يملك من داخله قوة المقاومة\nوالبحث عن الحرية."),
        ("الوعي الاجتماعي",
         "يُنبِّهنا الفيلم إلى خطر استغلال السلطة والمال لإخضاع الضعفاء،\nوهي قضية لا تزال راهنة."),
        ("حقوق المرأة",
         "فاطمة تُعلِّمنا أن المرأة ليست سلعة، وأن كرامتها وحريتها حق لا تنازل عنه."),
        ("قيمة الفن الواقعي",
         "الفن الحقيقي يرصد الواقع ويُغيِّره. السينما الواقعية أداة وعي ونضال\nاجتماعي لا مجرد ترفيه."),
        ("المغزى",
         "«لا يُغيِّر الله ما بقوم حتى يُغيِّروا ما بأنفسهم»\nالمقاومة الداخلية هي بداية التحرر."),
    ]

    top = Inches(1.3)
    for i, (title, body) in enumerate(points):
        dot = slide.shapes.add_shape(1, Inches(12.55), top + Inches(0.1),
                                     Inches(0.32), Inches(0.32))
        dot.fill.solid()
        dot.fill.fore_color.rgb = GOLD
        dot.line.fill.background()
        tf_d = dot.text_frame
        p_d = tf_d.paragraphs[0]
        p_d.alignment = PP_ALIGN.CENTER
        r_d = p_d.add_run()
        r_d.text = str(i + 1)
        r_d.font.name = "Arial"
        r_d.font.size = Pt(10)
        r_d.font.bold = True
        r_d.font.color.rgb = DARK_NAVY

        add_textbox(slide, title,
                    Inches(0.5), top, Inches(11.8), Inches(0.38),
                    font_size=15, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
        add_textbox(slide, body,
                    Inches(0.5), top + Inches(0.38), Inches(11.8), Inches(0.65),
                    font_size=13, color=WHITE, align=PP_ALIGN.RIGHT)
        top += Inches(1.1)

    return slide


def slide_15_thank_you(prs):
    """Thank You / End slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, DARK_NAVY)
    add_logo_badge(slide)

    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.18), SLIDE_H)
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()

    add_textbox(slide, "شكرًا",
                Inches(1), Inches(1.8), Inches(11), Inches(1.5),
                font_size=64, bold=True, color=GOLD, align=PP_ALIGN.CENTER)

    add_gold_line(slide, Inches(3.5))

    add_textbox(slide,
        "بحث مادة فن السينما  —  فيلم «الزوجة الثانية»",
        Inches(1), Inches(3.65), Inches(11), Inches(0.6),
        font_size=18, color=WHITE, align=PP_ALIGN.CENTER)

    add_textbox(slide,
        "إعداد: أميرة عماد صلاح  |  ID: 249165\nإشراف: د. إيناس حسني",
        Inches(1), Inches(4.4), Inches(11), Inches(0.8),
        font_size=15, color=MID_GRAY, align=PP_ALIGN.CENTER)

    return slide


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def build_presentation():
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    print("Building slides...")
    slide_01_title(prs)
    print("  ✓ Slide 1: Title")

    slide_02_film_data_v2(prs)
    print("  ✓ Slide 2: Film Data")

    slide_03_brief_overview(prs)
    print("  ✓ Slide 3: Director Overview")

    slide_04_summary(prs)
    print("  ✓ Slide 4: Film Summary")

    slide_05_director_message(prs)
    print("  ✓ Slide 5: Director's Message")

    slide_06_establishing_shot(prs)
    print("  ✓ Slide 6: Establishing Shot")

    slide_07_cast(prs)
    print("  ✓ Slide 7: Main Cast")

    slide_08_supporting_cast(prs)
    print("  ✓ Slide 8: Supporting Cast & Crew")

    slide_09_production(prs)
    print("  ✓ Slide 9: Production")

    slide_10_cinematography(prs)
    print("  ✓ Slide 10: Cinematography")

    slide_11_lighting(prs)
    print("  ✓ Slide 11: Lighting")

    slide_12_sound(prs)
    print("  ✓ Slide 12: Sound")

    slide_13_decor(prs)
    print("  ✓ Slide 13: Decor & Artistic Value")

    slide_14_message(prs)
    print("  ✓ Slide 14: Message & Takeaway")

    slide_15_thank_you(prs)
    print("  ✓ Slide 15: Thank You")

    output_path = "/workspace/الزوجة_الثانية_بحث_فن_السينما.pptx"
    prs.save(output_path)
    print(f"\n✅ Presentation saved to: {output_path}")
    return output_path


if __name__ == "__main__":
    build_presentation()
