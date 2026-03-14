from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "output"

OUTPUT.mkdir(exist_ok=True)

PPTX_PATH = OUTPUT / "amira_emad_salah_second_wife_cinema_assignment.pptx"

WHITE = RGBColor(255, 255, 255)
BLACK = RGBColor(28, 28, 28)
GRAY = RGBColor(98, 98, 98)
LIGHT_GRAY = RGBColor(245, 245, 245)
MID_GRAY = RGBColor(220, 220, 220)
RED = RGBColor(176, 15, 23)
BLUE = RGBColor(23, 70, 160)


def set_rtl(paragraph):
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("rtl", "1")


def style_run(run, font_size, bold=False, color=BLACK, font_name="Arial"):
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name


def add_textbox(slide, x, y, w, h, lines, font_size=18, bold_first=False, color=BLACK):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.clear()

    for idx, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        paragraph.text = line
        paragraph.alignment = PP_ALIGN.RIGHT
        paragraph.space_after = Pt(7)
        paragraph.line_spacing = 1.18
        set_rtl(paragraph)
        run = paragraph.runs[0]
        style_run(run, font_size, bold=(bold_first and idx == 0), color=color)
    return box


def add_bullets(slide, x, y, w, h, items, font_size=18, color=BLACK):
    lines = [f"• {item}" for item in items]
    return add_textbox(slide, x, y, w, h, lines, font_size=font_size, color=color)


def add_card(slide, x, y, w, h, title, items, title_size=18, body_size=15):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT_GRAY
    shape.line.color.rgb = MID_GRAY
    tf = shape.text_frame
    tf.word_wrap = True
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.TOP

    header = tf.paragraphs[0]
    header.text = title
    header.alignment = PP_ALIGN.RIGHT
    header.space_after = Pt(6)
    set_rtl(header)
    style_run(header.runs[0], title_size, bold=True, color=RED)

    for item in items:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.alignment = PP_ALIGN.RIGHT
        p.space_after = Pt(4)
        p.line_spacing = 1.12
        set_rtl(p)
        style_run(p.runs[0], body_size, color=BLACK)
    return shape


def add_fit_image(slide, image_path, x, y, w, h):
    with Image.open(image_path) as img:
        img_w, img_h = img.size
    img_ratio = img_w / img_h
    box_ratio = w / h

    if img_ratio > box_ratio:
        width = w
        height = w / img_ratio
        top = y + (h - height) / 2
        left = x
    else:
        height = h
        width = h * img_ratio
        left = x + (w - width) / 2
        top = y

    pic = slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)
    border = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, x, y, w, h)
    border.fill.background()
    border.line.color.rgb = MID_GRAY
    border.line.width = Pt(1.1)
    return pic


def add_logo_and_header(slide, title, slide_number):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE

    top_bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0),
        Inches(0),
        Inches(13.333),
        Inches(0.10),
    )
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = RED
    top_bar.line.fill.background()

    bottom_bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0),
        Inches(7.39),
        Inches(13.333),
        Inches(0.11),
    )
    bottom_bar.fill.solid()
    bottom_bar.fill.fore_color.rgb = BLUE
    bottom_bar.line.fill.background()

    logo_path = ASSETS / "eru_logo.png"
    slide.shapes.add_picture(str(logo_path), Inches(0.35), Inches(0.23), height=Inches(0.62))
    add_textbox(
        slide,
        Inches(1.00),
        Inches(0.27),
        Inches(2.4),
        Inches(0.50),
        ["الجامعة المصرية الروسية", "كلية الألسن واللغات التقنية"],
        font_size=11,
        color=BLUE,
    )
    add_textbox(
        slide,
        Inches(6.2),
        Inches(0.28),
        Inches(6.5),
        Inches(0.44),
        [title],
        font_size=24,
        bold_first=True,
        color=BLACK,
    )
    add_textbox(
        slide,
        Inches(11.7),
        Inches(7.06),
        Inches(1.1),
        Inches(0.20),
        [str(slide_number)],
        font_size=10,
        color=GRAY,
    )


def add_cover(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE

    accent = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.15)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RED
    accent.line.fill.background()

    slide.shapes.add_picture(str(ASSETS / "eru_logo.png"), Inches(0.55), Inches(0.35), height=Inches(1.2))
    add_textbox(
        slide,
        Inches(1.75),
        Inches(0.55),
        Inches(3.1),
        Inches(0.7),
        ["الجامعة المصرية الروسية", "كلية الألسن واللغات التقنية"],
        font_size=15,
        color=BLUE,
    )

    add_fit_image(slide, ASSETS / "film_poster.jpg", Inches(0.75), Inches(1.55), Inches(2.95), Inches(4.95))

    quote_box = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(4.1),
        Inches(1.55),
        Inches(8.35),
        Inches(4.95),
    )
    quote_box.fill.solid()
    quote_box.fill.fore_color.rgb = LIGHT_GRAY
    quote_box.line.color.rgb = MID_GRAY

    add_textbox(
        slide,
        Inches(4.5),
        Inches(1.95),
        Inches(7.55),
        Inches(0.95),
        ["بحث مادة فن السينما", "فيلم الزوجة الثانية (1967)"],
        font_size=26,
        bold_first=False,
        color=BLACK,
    )
    add_textbox(
        slide,
        Inches(4.5),
        Inches(3.0),
        Inches(7.55),
        Inches(2.25),
        [
            "إعداد الطالبة: Amira Emad Salah",
            "ID: 249165",
            "تحت إشراف: د. إيناس حسني",
            "نسخة بطابع minimalist مناسبة للطباعة والعرض",
        ],
        font_size=19,
        color=GRAY,
    )
    add_textbox(
        slide,
        Inches(4.5),
        Inches(5.68),
        Inches(7.3),
        Inches(0.4),
        ["تحليل فني وموضوعي لعناصر الفيلم وأثرها على قيمته الفنية"],
        font_size=14,
        color=RED,
    )


def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    add_cover(prs)

    slides_data = [
        {
            "title": "نبذة مختصرة عن الفيلم",
            "image": ASSETS / "stills" / "still_08.jpg",
            "bullets": [
                "فيلم درامي واقعي من كلاسيكيات السينما المصرية، أخرجه صلاح أبو سيف وعُرض سنة 1967.",
                "تدور الأحداث في قرية مصرية، ومن خلالها يكشف الفيلم علاقة السلطة بالظلم والخوف والمصلحة.",
                "قوته لا تأتي من الحكاية فقط، بل من الصدق البصري، والأداء التمثيلي، وبناء الشخصيات والرموز.",
                "اختياره مناسب لمادة فن السينما لأنه يوضح كيف تخدم عناصر الشكل السينمائي الفكرة الأساسية.",
                "يحتل الفيلم مكانة مهمة في تاريخ السينما المصرية، ويُذكر كثيراً ضمن الأفلام الأكثر تأثيراً.",
            ],
        },
        {
            "title": "بيانات الفيلم الأساسية (وفقاً لويكيبيديا)",
            "cards": [
                (
                    Inches(0.65),
                    Inches(1.28),
                    Inches(5.95),
                    Inches(4.95),
                    "بطاقة الفيلم",
                    [
                        "الاسم: الزوجة الثانية",
                        "النوع: دراما اجتماعية",
                        "تاريخ الصدور: 14 أكتوبر 1967",
                        "مدة العرض: 110 دقيقة",
                        "البلد: مصر",
                        "اللغة الأصلية: العربية",
                    ],
                ),
                (
                    Inches(6.8),
                    Inches(1.28),
                    Inches(5.85),
                    Inches(4.95),
                    "أهمية الفيلم",
                    [
                        "يُعد من أبرز أفلام الواقعية في السينما المصرية.",
                        "يربط بين الدراما الإنسانية والنقد الاجتماعي والسياسي.",
                        "غالباً ما يُشار إليه ضمن قائمة أفضل 100 فيلم مصري.",
                        "ما زال قابلاً للمشاهدة والتحليل لأنه يعتمد على تفاصيل صادقة لا على مؤثرات عابرة.",
                    ],
                ),
            ],
            "footer_note": "تم تثبيت البيانات الأساسية هنا بصياغة مباشرة ومناسبة للطباعة كما طُلب في التكليف.",
        },
        {
            "title": "الإنتاج والطاقم الفني",
            "cards": [
                (
                    Inches(0.65),
                    Inches(1.28),
                    Inches(5.95),
                    Inches(4.95),
                    "الطاقم الأساسي",
                    [
                        "الإخراج: صلاح أبو سيف",
                        "الإنتاج: رمسيس نجيب",
                        "القصة: أحمد رشدي صالح",
                        "السيناريو: سعد الدين وهبة، صلاح أبو سيف، محمد مصطفى سامي",
                        "الحوار: محمد مصطفى سامي",
                    ],
                ),
                (
                    Inches(6.8),
                    Inches(1.28),
                    Inches(5.85),
                    Inches(4.95),
                    "التنفيذ الفني",
                    [
                        "التصوير السينمائي: عبد الحليم نصر",
                        "المونتاج: سعيد الشيخ",
                        "الموسيقى: فؤاد الظاهري",
                        "التوزيع: شركة القاهرة للتوزيع السينمائي",
                        "هذه العناصر تكشف أن الفيلم لم يعتمد على التمثيل فقط، بل على منظومة فنية متكاملة.",
                    ],
                ),
            ],
            "footer_note": "اعتمدت هذه الشريحة على بطاقة ويكيبيديا العربية مع مراجعة أسماء الطاقم على صفحة الفيلم في elCinema.",
        },
        {
            "title": "الممثلون والشخصيات",
            "image": ASSETS / "stills" / "still_07.jpg",
            "bullets": [
                "سعاد حسني: فاطمة — الشخصية المركزية التي تنتقل من موقع الضعف الظاهري إلى المقاومة الذكية.",
                "شكري سرحان: أبو العلا — الزوج البسيط الذي يمثل الإنسان المقهور أمام سلطة أقوى منه.",
                "صلاح منصور: عتمان العمدة — نموذج للاستبداد المحلي واستخدام النفوذ في خدمة الرغبة الشخصية.",
                "سناء جميل: حفيظة — زوجة العمدة الأولى، وحضورها يضيف بعداً نفسياً وإنسانياً للصراع.",
                "قيمة الأداء في الفيلم أنه طبيعي ومقنع، بعيد عن المبالغة، وهو ما يدعم الطابع الواقعي.",
            ],
        },
        {
            "title": "اللقطة التأسيسية: الفيلم فين؟",
            "image": ASSETS / "stills" / "still_02.jpg",
            "side_image": ASSETS / "stills" / "still_05.jpg",
            "bullets": [
                "اللـقطة التأسيسية لا تقدّم بطلاً واحداً فقط، بل تقدّم عالم الفيلم كله: القرية المصرية.",
                "الأزقة، الجدران الطينية، الحقول، والترعة ترسم فضاءً واقعياً يهيئنا لصراع بين السلطة والبسطاء.",
                "المكان هنا عنصر درامي حاسم؛ فكل شيء مكشوف أمام سلطة العمدة ونظرة المجتمع.",
                "من البداية نفهم أن القضية ليست مشكلة عائلية فقط، بل أزمة مجتمع كامل داخل نظام غير عادل.",
            ],
        },
        {
            "title": "ملخص الفيلم",
            "image": ASSETS / "stills" / "still_08.jpg",
            "bullets": [
                "يعيش أبو العلا مع زوجته فاطمة حياة بسيطة ومستقرة في القرية.",
                "يقرر العمدة عتمان أن يتزوج فاطمة لأنها شابة وقد تنجب له وريثاً بعد فشل زواجه الأول في الإنجاب.",
                "تُستغل السلطة المحلية والعرف الاجتماعي لفرض الطلاق بين الزوجين وإتمام الزواج القسري.",
                "تدخل فاطمة بيت العمدة زوجةً ثانية في الظاهر، لكنها لا تتخلى داخلياً عن حقها وكرامتها.",
                "يتصاعد الصراع حتى يتحول الفيلم إلى مواجهة بين القوة المفروضة والإرادة الإنسانية.",
            ],
        },
        {
            "title": "واللي المخرج عايز يوصله",
            "image": ASSETS / "stills" / "still_06.jpg",
            "bullets": [
                "الفيلم يدين استبداد السلطة حين تستخدم القانون والدين والعرف لخدمة الأقوى لا لخدمة العدل.",
                "صلاح أبو سيف لا يقدم المرأة هنا كضحية فقط؛ فاطمة تتحول إلى مركز مقاومة ووعي داخل الحكاية.",
                "القرية في الفيلم نموذج مصغر للمجتمع: خوف، مجاملة، مصالح، لكن أيضاً قدرة على كشف الظلم.",
                "الواقعية عند المخرج ليست مجرد تصوير مكان حقيقي، بل كشف البنية الاجتماعية التي تنتج القهر.",
                "الفكرة الأساسية: عندما تنفصل السلطة عن الأخلاق، تتحول إلى أداة انتهاك لا حماية.",
            ],
        },
        {
            "title": "الإضاءة والتصوير السينمائي",
            "image": ASSETS / "stills" / "still_04.jpg",
            "side_image": ASSETS / "stills" / "still_03.jpg",
            "bullets": [
                "الأبيض والأسود منح الصورة قوة تعبيرية واضحة، وجعل التباين بين النور والظل جزءاً من المعنى.",
                "المشاهد الخارجية تبدو أقرب إلى الضوء الطبيعي، وهذا يرفع الإحساس بالواقعية والصدق.",
                "في المشاهد الداخلية تصبح الظلال أثقل، خصوصاً داخل بيت العمدة، فتزداد مشاعر الحصار والقهر.",
                "مدير التصوير عبد الحليم نصر اعتمد كثيراً على اللقطات المتوسطة والعامة لإبراز علاقة الشخصيات بالمكان.",
                "عندما تظهر اللقطات القريبة في لحظات الضغط، يكون أثرها النفسي أقوى لأنها نادرة ومقصودة.",
            ],
        },
        {
            "title": "حركة الكاميرا والصوتيات",
            "image": ASSETS / "stills" / "still_07.jpg",
            "bullets": [
                "حركة الكاميرا في أغلب الفيلم هادئة ومحسوبة؛ لا تستعرض نفسها بل تخدم الموقف الدرامي.",
                "الانتقالات البسيطة والـ pan أو tracking القصير يساعدان على متابعة الشخصيات داخل المكان الريفي.",
                "صوت البيئة — الناس، الحقول، الحركة اليومية — يثبت إحساس الحياة الحقيقية داخل القرية.",
                "الحوار باللهجة الريفية يزيد المصداقية ويجعل الشخصيات أكثر قرباً من المتفرج.",
                "الموسيقى ليست صاخبة، لكنها تدخل في اللحظة المناسبة لتكثيف التوتر لا لتفسير الصورة.",
            ],
        },
        {
            "title": "الديكور والملابس وأثرهما على القيمة الفنية",
            "image": ASSETS / "stills" / "still_02.jpg",
            "side_image": ASSETS / "stills" / "still_08.jpg",
            "bullets": [
                "الديكور اعتمد على أماكن ريفية حقيقية أو شديدة القرب من الواقع، لذلك بدا العالم مقنعاً ومألوفاً.",
                "التباين بين بيت أبو العلا البسيط وبيت العمدة الأكبر حجماً يعكس الفارق الطبقي بصرياً من دون شرح مباشر.",
                "الملابس الشعبية والإكسسوارات لم تكن للزينة فقط، بل لتأكيد الانتماء الاجتماعي والزمني للشخصيات.",
                "هذه العناصر صنعت mise-en-scene متماسكة، فصارت الصورة تخدم الفكرة الاجتماعية في كل مشهد تقريباً.",
                "بفضل هذا الاتساق اكتسب الفيلم قيمة فنية عالية وبقي مؤثراً رغم مرور الزمن.",
            ],
        },
        {
            "title": "استفادتنا من الفيلم والرسالة التي وصلتنا",
            "image": ASSETS / "film_poster.jpg",
            "bullets": [
                "استفدنا أن الفيلم الجيد لا يكتفي بحكاية قوية، بل يوظف المكان والضوء والصوت والأداء لخدمة الفكرة.",
                "وصلتنا رسالة واضحة: الظلم قد يفرض نفسه بالقوة، لكنه لا يصنع شرعية حقيقية ولا احتراماً حقيقياً.",
                "أبرز الفيلم قيمة الكرامة الإنسانية وحق المرأة في الاختيار ورفض الاستغلال.",
                "كما تعلمنا من أسلوب صلاح أبو سيف أن الواقعية لا تعني الجفاف، بل تعني الصدق والعمق والاقتراب من الناس.",
                "باختصار: الزوجة الثانية فيلم إنساني وسياسي وفني في الوقت نفسه، ولذلك ما زال حياً حتى الآن.",
            ],
        },
        {
            "title": "المراجع",
            "bullets": [
                "ويكيبيديا العربية: صفحة «الزوجة الثانية (فيلم)» — للبيانات الأساسية كما طُلِب في التكليف.",
                "Wikipedia English: The Second Wife (1967 film) — للمراجعة المتقاطعة لبعض بيانات الإصدار والمدة.",
                "elCinema: صفحة الفيلم، المعرض، وبيانات الطاقم.",
                "Dhliz: صور من الفيلم استُخدمت في الشرائح التحليلية.",
                "الصور: بوستر الفيلم وشعار ERU من صفحات ويكيبيديا، مع استخدام تعليمي داخل العرض.",
            ],
            "footer_note": "يمكن طباعة هذا العرض مباشرة أو تعديل أي شريحة بسهولة من ملف PowerPoint الناتج.",
        },
    ]

    for index, data in enumerate(slides_data, start=2):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_logo_and_header(slide, data["title"], index)

        if "cards" in data:
            for x, y, w, h, title, items in data["cards"]:
                add_card(slide, x, y, w, h, title, items)
            if data.get("footer_note"):
                add_textbox(
                    slide,
                    Inches(0.9),
                    Inches(6.45),
                    Inches(11.55),
                    Inches(0.35),
                    [data["footer_note"]],
                    font_size=11,
                    color=GRAY,
                )
            continue

        image_path = data.get("image")
        side_image_path = data.get("side_image")

        if image_path and side_image_path:
            add_fit_image(slide, image_path, Inches(0.65), Inches(1.35), Inches(4.45), Inches(2.55))
            add_fit_image(slide, side_image_path, Inches(0.65), Inches(4.15), Inches(4.45), Inches(1.85))
            add_bullets(slide, Inches(5.45), Inches(1.42), Inches(6.85), Inches(4.95), data["bullets"], font_size=16)
        elif image_path:
            add_fit_image(slide, image_path, Inches(0.65), Inches(1.40), Inches(4.55), Inches(4.95))
            add_bullets(slide, Inches(5.55), Inches(1.45), Inches(6.65), Inches(4.95), data["bullets"], font_size=16)
        else:
            add_bullets(slide, Inches(0.95), Inches(1.45), Inches(11.15), Inches(4.95), data["bullets"], font_size=18)

        if data.get("footer_note"):
            add_textbox(
                slide,
                Inches(0.9),
                Inches(6.45),
                Inches(11.55),
                Inches(0.35),
                [data["footer_note"]],
                font_size=11,
                color=GRAY,
            )

    prs.save(PPTX_PATH)
    print(PPTX_PATH)


if __name__ == "__main__":
    build_presentation()
