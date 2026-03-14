from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "presentations" / "the_second_wife_film_analysis.pptx"

LOGO = ASSETS / "eru_logo.png"
POSTER = ASSETS / "the_second_wife_poster_large.jpg"
DIRECTOR = ASSETS / "salah_abu_seif.jpg"
SOAD = ASSETS / "soad_hosny.jpg"
SHOUKRY = ASSETS / "shoukry_sarhan.jpg"
SALAH_MANSOUR = ASSETS / "salah_mansour.jpg"
SANAA = ASSETS / "sanaa_gamil.jpg"

BG = RGBColor(247, 245, 240)
PANEL = RGBColor(255, 255, 255)
TEXT = RGBColor(38, 38, 38)
SUBTEXT = RGBColor(92, 92, 92)
ACCENT = RGBColor(56, 88, 72)
ACCENT_SOFT = RGBColor(217, 197, 161)
ACCENT_WARM = RGBColor(142, 75, 60)
BORDER = RGBColor(220, 214, 204)

FONT = "Arial"


def rgba_fill(shape, color: RGBColor):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.color.rgb = color


def style_paragraph(paragraph, text, size, color=TEXT, bold=False, font_name=FONT, align=PP_ALIGN.RIGHT):
    paragraph.clear()
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_textbox(slide, left, top, width, height, lines, size=18, color=TEXT, bold_first=False, align=PP_ALIGN.RIGHT):
    textbox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    text_frame = textbox.text_frame
    text_frame.word_wrap = True
    text_frame.margin_left = Pt(4)
    text_frame.margin_right = Pt(4)
    text_frame.margin_top = Pt(2)
    text_frame.margin_bottom = Pt(2)
    text_frame.vertical_anchor = MSO_ANCHOR.TOP

    for index, line in enumerate(lines):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        style_paragraph(
            paragraph,
            line,
            size=size,
            color=color,
            bold=bold_first and index == 0,
            align=align,
        )
        paragraph.space_after = Pt(6)

    return textbox


def add_panel(slide, left, top, width, height, title, body_lines, title_size=18, body_size=15):
    panel = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    panel.fill.solid()
    panel.fill.fore_color.rgb = PANEL
    panel.line.color.rgb = BORDER
    panel.line.width = Pt(1)

    add_textbox(slide, left + 0.15, top + 0.12, width - 0.3, 0.34, [title], size=title_size, color=ACCENT, bold_first=True)
    add_textbox(slide, left + 0.18, top + 0.52, width - 0.36, height - 0.68, body_lines, size=body_size, color=TEXT)


def add_header_and_footer(slide, slide_no):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BG

    top_line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
    rgba_fill(top_line, ACCENT)
    top_line.line.fill.background()

    bottom_line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(7.36), Inches(13.333), Inches(0.14))
    rgba_fill(bottom_line, ACCENT_SOFT)
    bottom_line.line.fill.background()

    if LOGO.exists():
        slide.shapes.add_picture(str(LOGO), Inches(0.35), Inches(0.18), height=Inches(0.52))

    add_textbox(
        slide,
        1.05,
        0.24,
        4.5,
        0.35,
        ["كلية الألسن واللغات التقنية"],
        size=11,
        color=SUBTEXT,
        align=PP_ALIGN.LEFT,
    )
    add_textbox(
        slide,
        7.1,
        7.03,
        5.7,
        0.22,
        ["Amira Emad Salah | ID 249165 | تحت إشراف د. إيناس حسني"],
        size=9,
        color=SUBTEXT,
    )
    add_textbox(
        slide,
        0.35,
        7.03,
        0.5,
        0.22,
        [str(slide_no)],
        size=9,
        color=SUBTEXT,
        align=PP_ALIGN.LEFT,
    )


def add_title(slide, title, subtitle=None):
    add_textbox(slide, 6.4, 0.8, 6.4, 0.55, [title], size=25, color=TEXT, bold_first=True)
    if subtitle:
        add_textbox(slide, 5.8, 1.28, 7.0, 0.35, [subtitle], size=12, color=SUBTEXT)


def add_quote_bar(slide, text):
    bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(6.2), Inches(11.75), Inches(0.65))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.color.rgb = ACCENT
    add_textbox(slide, 0.98, 6.34, 11.4, 0.28, [text], size=14, color=RGBColor(255, 255, 255), bold_first=True)


def add_contain_picture(slide, path, left, top, width, height, caption=None):
    frame = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    frame.fill.solid()
    frame.fill.fore_color.rgb = PANEL
    frame.line.color.rgb = BORDER
    frame.line.width = Pt(1)

    if path.exists():
        with Image.open(path) as image:
            image_ratio = image.width / image.height

        box_ratio = width / height
        if image_ratio >= box_ratio:
            pic_w = width - 0.2
            pic_h = pic_w / image_ratio
        else:
            pic_h = height - 0.2
            pic_w = pic_h * image_ratio

        pic_left = left + (width - pic_w) / 2
        pic_top = top + (height - pic_h) / 2
        slide.shapes.add_picture(str(path), Inches(pic_left), Inches(pic_top), width=Inches(pic_w), height=Inches(pic_h))

    if caption:
        add_textbox(slide, left + 0.05, top + height - 0.3, width - 0.1, 0.22, [caption], size=9, color=SUBTEXT)


def add_actor_card(slide, left, top, width, height, image_path, actor_name, role_name):
    card = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    card.fill.solid()
    card.fill.fore_color.rgb = PANEL
    card.line.color.rgb = BORDER
    card.line.width = Pt(1)

    add_contain_picture(slide, image_path, left + 0.08, top + 0.08, width - 0.16, height - 0.88)
    add_textbox(slide, left + 0.08, top + height - 0.72, width - 0.16, 0.22, [actor_name], size=11, color=TEXT, bold_first=True)
    add_textbox(slide, left + 0.08, top + height - 0.45, width - 0.16, 0.2, [role_name], size=10, color=SUBTEXT)


def add_step_card(slide, left, top, width, height, number, title, body):
    panel = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    panel.fill.solid()
    panel.fill.fore_color.rgb = PANEL
    panel.line.color.rgb = BORDER
    panel.line.width = Pt(1)

    circle = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(left + 0.16),
        Inches(top + 0.16),
        Inches(0.44),
        Inches(0.44),
    )
    rgba_fill(circle, ACCENT_WARM if number % 2 else ACCENT)
    circle.line.fill.background()
    add_textbox(
        slide,
        left + 0.235,
        top + 0.21,
        0.3,
        0.2,
        [str(number)],
        size=10,
        color=RGBColor(255, 255, 255),
        bold_first=True,
        align=PP_ALIGN.CENTER,
    )
    add_textbox(slide, left + 0.7, top + 0.12, width - 0.82, 0.28, [title], size=14, color=ACCENT, bold_first=True)
    add_textbox(slide, left + 0.7, top + 0.45, width - 0.82, height - 0.55, [body], size=11, color=TEXT)


def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: Cover
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 1)
    poster_shadow = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.25), Inches(3.25), Inches(4.95))
    poster_shadow.fill.solid()
    poster_shadow.fill.fore_color.rgb = ACCENT_SOFT
    poster_shadow.line.fill.background()
    add_contain_picture(slide, POSTER, 0.65, 1.05, 3.25, 4.95)
    add_textbox(slide, 4.45, 1.25, 7.5, 0.7, ["الزوجة الثانية"], size=29, color=TEXT, bold_first=True)
    add_textbox(slide, 4.45, 1.95, 7.2, 0.45, ["تحليل فني لفيلم The Second Wife (1967)"], size=15, color=ACCENT_WARM)

    chip = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(9.4), Inches(2.65), Inches(2.0), Inches(0.42))
    chip.fill.solid()
    chip.fill.fore_color.rgb = ACCENT
    chip.line.color.rgb = ACCENT
    add_textbox(slide, 9.55, 2.77, 1.7, 0.18, ["Assignment | Film Art"], size=10, color=RGBColor(255, 255, 255), bold_first=True, align=PP_ALIGN.CENTER)

    add_textbox(
        slide,
        4.45,
        3.25,
        7.0,
        1.5,
        [
            "إعداد: Amira Emad Salah",
            "ID: 249165",
            "تحت إشراف: د. إيناس حسني",
            "الجامعة المصرية الروسية - كلية الألسن واللغات التقنية",
        ],
        size=19,
        color=TEXT,
    )
    add_quote_bar(slide, "عرض موجز وقابل للطباعة يجمع بيانات الفيلم وتحليله الفني والرسالة التي يقدمها.")

    # Slide 2: Film data
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 2)
    add_title(slide, "بيانات الفيلم", "البيانات الأساسية مأخوذة من ويكيبيديا العربية والإنجليزية كما طُلب في التكليف.")
    add_contain_picture(slide, POSTER, 0.8, 1.5, 2.6, 4.5, "ملصق الفيلم")
    add_panel(
        slide,
        3.7,
        1.55,
        4.25,
        2.35,
        "بيانات أساسية",
        [
            "• الاسم: الزوجة الثانية",
            "• سنة الإنتاج: 1967",
            "• تاريخ العرض: 14 أكتوبر 1967",
            "• النوع: دراما",
            "• البلد: مصر | اللغة: العربية",
            "• المدة: 110 دقيقة تقريبًا",
            "• الصيغة البصرية: أبيض وأسود",
        ],
    )
    add_panel(
        slide,
        8.15,
        1.55,
        4.35,
        4.45,
        "الطاقم الرئيسي",
        [
            "• المخرج: صلاح أبو سيف",
            "• القصة: أحمد رشدي صالح",
            "• السيناريو: سعد الدين وهبة، صلاح أبو سيف، محمد مصطفى سامي",
            "• الحوار: محمد مصطفى سامي",
            "• الموسيقى: فؤاد الظاهري",
            "• مدير التصوير: عبد الحليم نصر",
            "• المونتاج: سعيد الشيخ",
            "• المنتج: رمسيس نجيب",
            "• التوزيع: شركة القاهرة للتوزيع السينمائي",
        ],
    )
    add_panel(
        slide,
        3.7,
        4.15,
        4.25,
        1.85,
        "معلومة إنتاجية مهمة",
        [
            "• تم التصوير والتحميض والطبع في استوديوهات شركة القاهرة للإنتاج السينمائي (استوديو نحاس).",
            "• بعض المراجع الأجنبية تتداول اسم Ramses Naguib Films عند الحديث عن جهة الإنتاج.",
        ],
        body_size=14,
    )

    # Slide 3: Brief intro
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 3)
    add_title(slide, "نبذة مختصرة عن الفيلم", "فيلم يعد من أهم نماذج الواقعية في السينما المصرية.")
    add_contain_picture(slide, DIRECTOR, 0.9, 1.65, 2.5, 3.6, "المخرج صلاح أبو سيف")
    add_panel(
        slide,
        3.8,
        1.7,
        8.6,
        3.75,
        "لماذا يُعد الفيلم مهمًا؟",
        [
            "• لأنه يحوّل حكاية ريفية بسيطة إلى نقد اجتماعي واضح للاستبداد والإقطاع.",
            "• لأنه يعتمد على شخصيات قريبة من الواقع وليست شخصيات بطولية مثالية.",
            "• لأنه يربط بين الدراما الإنسانية والتحليل الطبقي والسلطة المحلية.",
            "• لأن صورة الريف فيه ليست ديكورًا، بل عنصرًا أساسيًا في المعنى والصراع.",
            "• ولأن أداء سعاد حسني وشكري سرحان وصلاح منصور منح الفيلم قوة عاطفية كبيرة.",
        ],
    )
    add_quote_bar(slide, "قيمة الفيلم أنه يقول الكثير عن السلطة والعدالة بوسائل بصرية هادئة وغير مباشرة.")

    # Slide 4: Cast
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 4)
    add_title(slide, "الممثلون والشخصيات", "أربع شخصيات رئيسية تحمل العبء الدرامي الأساسي للفيلم.")
    card_w = 2.65
    spacing = 0.24
    start = 0.8
    add_actor_card(slide, start, 1.55, card_w, 3.85, SOAD, "سعاد حسني", "فاطمة")
    add_actor_card(slide, start + (card_w + spacing), 1.55, card_w, 3.85, SHOUKRY, "شكري سرحان", "أبو العلا")
    add_actor_card(slide, start + 2 * (card_w + spacing), 1.55, card_w, 3.85, SALAH_MANSOUR, "صلاح منصور", "العمدة عتمان")
    add_actor_card(slide, start + 3 * (card_w + spacing), 1.55, card_w, 3.85, SANAA, "سناء جميل", "حفيظة")
    add_panel(
        slide,
        0.8,
        5.65,
        11.95,
        1.05,
        "ممثلون آخرون مؤثرون",
        [
            "• عبد المنعم إبراهيم (الغفير حسان) | حسن البارودي (العطار مبروك) | سهير المرشدي (فهيمة) | محمد نوح (علوان أخو العمدة).",
        ],
        body_size=13,
    )

    # Slide 5: Establishing shot and setting
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 5)
    add_title(slide, "اللقطة التأسيسية: الفيلم فين؟", "المكان هو قرية مصرية ريفية تتحول إلى صورة مصغرة لمجتمع كامل.")
    add_contain_picture(slide, POSTER, 0.85, 1.6, 3.0, 4.7, "القرية والسلطة هما قلب الحكاية")
    add_panel(
        slide,
        4.15,
        1.65,
        3.95,
        1.35,
        "المكان",
        [
            "• الأحداث تدور في الريف المصري داخل قرية غير مسماة؛ وهذا يجعلها رمزًا عامًا لا حالة فردية فقط.",
        ],
        body_size=13,
    )
    add_panel(
        slide,
        8.35,
        1.65,
        4.05,
        1.35,
        "ماذا تؤسس اللقطة الافتتاحية؟",
        [
            "• الحقول، البيوت الطينية، والطرقات الضيقة تضعنا من البداية داخل عالم واقعي تحكمه العادات والسلطة.",
        ],
        body_size=13,
    )
    add_panel(
        slide,
        4.15,
        3.25,
        8.25,
        2.05,
        "دلالة المكان على المستوى السينمائي",
        [
            "• المكان ليس خلفية محايدة؛ بل يكشف الفوارق الطبقية بين بيت الفلاح البسيط وبيت العمدة.",
            "• كما أن اتساع الحقول يقابله ضيق اجتماعي شديد: الجميع يعرف الجميع، والخوف ينتشر بسرعة.",
            "• لذلك يصبح الريف في الفيلم حاملًا للمعنى السياسي والإنساني في الوقت نفسه.",
        ],
        body_size=14,
    )
    add_quote_bar(slide, "اللقطة التأسيسية هنا لا تقول فقط أين نحن، بل تقول أيضًا من يملك السلطة داخل هذا العالم.")

    # Slide 6: Summary
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 6)
    add_title(slide, "ملخص الفيلم", "الحبكة بسيطة ظاهريًا، لكنها تحمل صراعًا حادًا بين السلطة والكرامة.")
    add_step_card(slide, 0.8, 1.7, 3.9, 1.25, 1, "الرغبة في الوريث", "العمدة عتمان يريد ابنًا يحمل اسمه لأن زوجته حفيظة لا تنجب.")
    add_step_card(slide, 4.72, 1.7, 3.9, 1.25, 2, "إساءة استخدام النفوذ", "يستخدم سلطته لإجبار أبو العلا على تطليق زوجته فاطمة تحت التهديد والتلفيق.")
    add_step_card(slide, 8.64, 1.7, 3.9, 1.25, 3, "الزواج القسري", "يتزوج العمدة فاطمة قسرًا، لكن الزواج قانونيًا لا يضمن امتلاكها إنسانيًا.")
    add_step_card(slide, 2.75, 3.4, 3.9, 1.25, 4, "المقاومة الذكية", "تحافظ فاطمة على كرامتها وتقاوم الاستسلام الكامل، وتبقى علاقتها الحقيقية بزوجها قائمة.")
    add_step_card(slide, 6.67, 3.4, 3.9, 1.25, 5, "نهاية السلطة", "ينهار العمدة نفسيًا وجسديًا، ويعود الحق لأصحابه في النهاية.")
    add_quote_bar(slide, "القصة تكشف أن الاستبداد قد يفرض الطاعة مؤقتًا، لكنه لا يخلق شرعية ولا حبًا ولا عدالة.")

    # Slide 7: Director's message
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 7)
    add_title(slide, "ما الذي أراد المخرج أن يوصله؟", "رؤية صلاح أبو سيف تنتمي إلى الواقعية النقدية لا إلى الوعظ المباشر.")
    add_contain_picture(slide, DIRECTOR, 0.9, 1.65, 2.4, 3.55, "صلاح أبو سيف")
    add_panel(
        slide,
        3.65,
        1.65,
        4.2,
        1.35,
        "1) نقد الإقطاع المحلي",
        [
            "• الفيلم يكشف كيف يمكن للسلطة المحلية أن تتحول إلى أداة قهر حين تغيب العدالة والمحاسبة.",
        ],
        body_size=13,
    )
    add_panel(
        slide,
        8.05,
        1.65,
        4.2,
        1.35,
        "2) الدفاع عن الإنسان البسيط",
        [
            "• أبو العلا وفاطمة ليسا أبطالًا خارقين، بل شخصان عاديان يواجهان نظامًا ظالمًا.",
        ],
        body_size=13,
    )
    add_panel(
        slide,
        3.65,
        3.25,
        4.2,
        1.35,
        "3) المرأة ليست موضوعًا سلبيًا",
        [
            "• فاطمة ليست مجرد ضحية؛ بل تمتلك وعيًا وحيلة وقدرة على تعطيل مشروع العمدة.",
        ],
        body_size=13,
    )
    add_panel(
        slide,
        8.05,
        3.25,
        4.2,
        1.35,
        "4) الواقعية وسيلة معنى",
        [
            "• كلما اقترب الشكل من الواقع، صار النقد الاجتماعي أعمق وأكثر إقناعًا للمشاهد.",
        ],
        body_size=13,
    )
    add_quote_bar(slide, "رسالة الفيلم الأساسية: السلطة التي تتجاوز حدود الأخلاق والقانون تحمل بذور سقوطها داخلها.")

    # Slide 8: Production
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 8)
    add_title(slide, "الإنتاج والشركة المنتجة والفريق الفني", "هذا الجانب مهم لأن القيمة الفنية لا تنفصل عن منظومة الصناعة نفسها.")
    add_panel(
        slide,
        0.85,
        1.65,
        4.35,
        4.15,
        "الإنتاج",
        [
            "• المنتج: رمسيس نجيب.",
            "• التوزيع: شركة القاهرة للتوزيع السينمائي.",
            "• أُنجز التصوير والتحميض والطبع في استوديوهات شركة القاهرة للإنتاج السينمائي (استوديو نحاس).",
            "• تُذكر في بعض المراجع الأجنبية عبارة Ramses Naguib Films عند الحديث عن جهة الإنتاج.",
        ],
    )
    add_panel(
        slide,
        5.45,
        1.65,
        4.2,
        4.15,
        "الفريق الفني",
        [
            "• القصة: أحمد رشدي صالح.",
            "• السيناريو: سعد الدين وهبة، صلاح أبو سيف، محمد مصطفى سامي.",
            "• الحوار: محمد مصطفى سامي.",
            "• الموسيقى التصويرية: فؤاد الظاهري.",
            "• مدير التصوير: عبد الحليم نصر.",
            "• مهندس الصوت: حسن التوني.",
            "• المونتاج: سعيد الشيخ.",
        ],
    )
    add_contain_picture(slide, POSTER, 10.0, 1.65, 2.35, 4.15, "ملصق بصري للفيلم")

    # Slide 9: Lighting
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 9)
    add_title(slide, "الإضاءة", "الأبيض والأسود لا يبدو هنا مجرد تقنية قديمة، بل أداة تعبيرية حقيقية.")
    add_panel(
        slide,
        0.9,
        1.7,
        3.9,
        3.95,
        "إضاءة خارجية طبيعية",
        [
            "• المشاهد الخارجية في الحقول والطرقات تعتمد على ضوء يبدو قريبًا من الطبيعة.",
            "• هذا يعزز إحساس المشاهد بأن ما يراه جزء من واقع يومي مألوف.",
        ],
    )
    add_panel(
        slide,
        4.95,
        1.7,
        3.9,
        3.95,
        "تباين داخلي أوضح",
        [
            "• داخل بيت العمدة يزداد حضور الظلال والتباين، فيرتبط المكان بالقوة والخوف والاحتجاز.",
            "• بذلك تساهم الإضاءة في رسم الفارق النفسي بين القهر والحرية.",
        ],
    )
    add_panel(
        slide,
        9.0,
        1.7,
        3.35,
        3.95,
        "وظيفتها الفنية",
        [
            "• الإضاءة لا تزيّن الصورة فقط، بل تشحنها أخلاقيًا.",
            "• الأبيض والأسود يبرز الصراع بين الطمع والبراءة، وبين النفوذ والحق.",
        ],
    )
    add_quote_bar(slide, "كلما اشتد التباين البصري، شعرنا أكثر بأن الصراع في الفيلم صراع قيم لا مجرد خلاف شخصي.")

    # Slide 10: Cinematography, camera, sound
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 10)
    add_title(slide, "التصوير وحركة الكاميرا والصوتيات", "اللغة البصرية في الفيلم تميل إلى الوضوح والاقتصاد أكثر من الاستعراض.")
    add_panel(
        slide,
        0.8,
        1.7,
        3.9,
        4.25,
        "التصوير",
        [
            "• يعتمد الفيلم على اللقطات العامة والمتوسطة لربط الشخصيات بالمكان الريفي.",
            "• وعند لحظات التوتر يستخدم لقطات أقرب للوجوه كي ينقل الخوف أو الرفض أو الإصرار.",
            "• مدير التصوير: عبد الحليم نصر.",
        ],
    )
    add_panel(
        slide,
        4.85,
        1.7,
        3.9,
        4.25,
        "حركة الكاميرا",
        [
            "• الحركة غالبًا محسوبة وهادئة، فلا تشتت النظر عن الموقف الدرامي.",
            "• هذا الاتزان يخدم الواقعية ويجعل المشاهد يركز على العلاقات والقوة داخل الكادر.",
            "• أي حركة تبدو مرتبطة بالفعل أو التتبع لا بالرغبة في الزخرفة الشكلية.",
        ],
    )
    add_panel(
        slide,
        8.9,
        1.7,
        3.45,
        4.25,
        "الصوتيات",
        [
            "• الحوار عنصر أساسي في كشف الهيمنة والتهديد والاحتجاج.",
            "• أصوات القرية والناس والحركة اليومية تضيف واقعية وبيئة سمعية واضحة.",
            "• الموسيقى التصويرية لفؤاد الظاهري تعمق التوتر دون مبالغة.",
        ],
    )

    # Slide 11: Decor and artistic value
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 11)
    add_title(slide, "الديكور وتأثيره على القيمة الفنية", "الديكور والملابس جزء من بناء الطبقة والسلطة، وليس مجرد شكل جمالي.")
    add_panel(
        slide,
        0.85,
        1.65,
        3.85,
        2.05,
        "بيت الفلاح",
        [
            "• بسيط، محدود الإمكانات، قريب من الأرض والعمل اليومي.",
            "• يعكس الهشاشة الاقتصادية لكنه أيضًا يعكس الصدق والحميمية.",
        ],
    )
    add_panel(
        slide,
        0.85,
        3.95,
        3.85,
        2.05,
        "بيت العمدة",
        [
            "• أوسع وأكثر سلطة وهيبة، لكنه يحمل أيضًا إحساسًا بالسيطرة والجمود.",
            "• بذلك يصبح المكان امتدادًا لشخصية العمدة وهيمنته.",
        ],
    )
    add_panel(
        slide,
        4.95,
        1.65,
        4.0,
        4.35,
        "كيف خدم الديكور القيمة الفنية؟",
        [
            "• أبرز الفروق الطبقية بشكل بصري سريع وواضح.",
            "• دعم واقعية الفيلم فلم نشعر أن الريف مصطنع أو مزخرف.",
            "• ساعد المشاهد على فهم موقع كل شخصية اجتماعيًا قبل أن تتكلم.",
            "• انسجمت الملابس مع هذا الاتجاه؛ فبدت الشخصيات ابنة بيئتها فعلًا.",
        ],
    )
    add_contain_picture(slide, POSTER, 9.25, 1.65, 3.0, 4.35, "الديكور يخدم المعنى لا الزينة")

    # Slide 12: Takeaways
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 12)
    add_title(slide, "ماذا استفدنا من الفيلم؟ وما المغزى منه؟", "هنا تظهر قيمة الفيلم كمادة لفن السينما، لا كقصة مؤثرة فقط.")
    add_panel(
        slide,
        0.9,
        1.8,
        3.8,
        3.6,
        "على مستوى الفكرة",
        [
            "• السلطة إذا انفصلت عن العدالة تتحول إلى قهر.",
            "• القانون الشكلي وحده لا يكفي إذا كان الأقوى قادرًا على توجيهه لمصلحته.",
        ],
    )
    add_panel(
        slide,
        4.8,
        1.8,
        3.8,
        3.6,
        "على مستوى فن السينما",
        [
            "• المكان، والإضاءة، واللقطة، والصوت يمكن أن تحمل المعنى مثل الحوار تمامًا.",
            "• البساطة البصرية قد تكون أكثر تأثيرًا من الاستعراض عندما تكون الرؤية واضحة.",
        ],
    )
    add_panel(
        slide,
        8.7,
        1.8,
        3.65,
        3.6,
        "على المستوى الإنساني",
        [
            "• الكرامة لا تُشترى بالقوة.",
            "• المقاومة قد تبدأ من الرفض الداخلي ثم تتحول إلى فعل ذكي يغيّر النهاية.",
        ],
    )
    add_quote_bar(slide, "المغزى الذي يصلنا: لا قيمة لسلطة تكسب الجسد وتخسر الإنسان، ولا قيمة لفن لا يكشف الحقيقة الاجتماعية.")

    # Slide 13: Sources
    slide = prs.slides.add_slide(blank)
    add_header_and_footer(slide, 13)
    add_title(slide, "المراجع", "تم الاعتماد على مصادر تعريفية وتحليلية حتى يجمع العرض بين البيانات والقراءة الفنية.")
    add_panel(
        slide,
        0.85,
        1.65,
        11.55,
        4.95,
        "أهم المصادر المستخدمة",
        [
            "• ويكيبيديا العربية: صفحة «الزوجة الثانية (فلم)» لبيانات الفيلم الأساسية وفريق العمل.",
            "• Wikipedia English: The Second Wife (1967 film) لمراجعة بعض الأسماء والتفاصيل المتداولة دوليًا.",
            "• Faculty of Al-Alsun - ERU للاسم الرسمي للكلية.",
            "• Al-Ahram Online: Remembering Salah Abu-Seif: Egypt’s greatest realist director.",
            "• دراسة تحليلية منشورة على بنك المعرفة المصري حول الرمز واللغة السينمائية في فيلم الزوجة الثانية.",
            "• الصور استُخدمت داخل العرض لأغراض تعليمية مرتبطة بالتكليف الدراسي.",
        ],
        body_size=15,
    )

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    path = build_presentation()
    print(f"Saved presentation to {path}")
