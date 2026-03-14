from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "The_Second_Wife_Cinema_Art_Assignment_Amira_Emad_Salah.pptx"


COLORS = {
    "bg": RGBColor(255, 255, 255),
    "title": RGBColor(22, 46, 87),
    "accent": RGBColor(196, 36, 36),
    "text": RGBColor(40, 40, 40),
    "muted": RGBColor(110, 110, 110),
    "line": RGBColor(225, 225, 225),
}


def set_text_style(paragraph, size=24, bold=False, color="text", align=PP_ALIGN.RIGHT):
    paragraph.alignment = align
    paragraph.font.name = "Arial"
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = COLORS[color]


def add_branding(slide, prs):
    # Minimal top line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.0),
        Inches(0.36),
        prs.slide_width,
        Inches(0.02),
    )
    line.fill.solid()
    line.fill.fore_color.rgb = COLORS["line"]
    line.line.fill.background()

    logo_path = ASSETS / "eru_logo.png"
    if logo_path.exists():
        slide.shapes.add_picture(str(logo_path), Inches(11.7), Inches(0.02), height=Inches(0.55))

    # Faculty label required by assignment
    label = slide.shapes.add_textbox(Inches(8.2), Inches(0.05), Inches(3.2), Inches(0.25))
    p = label.text_frame.paragraphs[0]
    p.text = "كلية الألسن واللغات التقنية"
    set_text_style(p, size=11, color="muted")

    footer = slide.shapes.add_textbox(Inches(0.6), Inches(7.05), Inches(12.0), Inches(0.28))
    p2 = footer.text_frame.paragraphs[0]
    p2.text = "Amira Emad Salah | ID: 249165"
    set_text_style(p2, size=10, color="muted", align=PP_ALIGN.LEFT)


def add_title(slide, title, subtitle=None):
    box = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(10.7), Inches(0.8))
    p = box.text_frame.paragraphs[0]
    p.text = title
    set_text_style(p, size=36, bold=True, color="title")
    if subtitle:
        sub = slide.shapes.add_textbox(Inches(0.8), Inches(1.38), Inches(10.7), Inches(0.45))
        ps = sub.text_frame.paragraphs[0]
        ps.text = subtitle
        set_text_style(ps, size=18, color="muted")


def add_bullets(slide, items, left=0.8, top=1.9, width=6.5, height=4.8, size=22):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.clear()
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        p.text = text
        p.level = level
        set_text_style(p, size=size - (2 * level), align=PP_ALIGN.RIGHT)


def add_picture(slide, image_name, left, top, width=None, height=None):
    path = ASSETS / image_name
    if path.exists():
        return slide.shapes.add_picture(
            str(path), Inches(left), Inches(top), width=Inches(width) if width else None, height=Inches(height) if height else None
        )
    return None


def add_still(slide, number, left, top, width=None, height=None):
    path = ASSETS / "stills" / f"still_{number:02d}.jpg"
    if path.exists():
        return slide.shapes.add_picture(
            str(path), Inches(left), Inches(top), width=Inches(width) if width else None, height=Inches(height) if height else None
        )
    return None


def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank = prs.slide_layouts[6]

    # Slide 1: Cover
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "بحث فيلم: الزوجة الثانية (1967)", "مادة فن السينما")

    info = s.shapes.add_textbox(Inches(0.9), Inches(2.05), Inches(7.4), Inches(2.8))
    tf = info.text_frame
    lines = [
        "إعداد الطالبة: Amira Emad Salah",
        "ID: 249165",
        "الجامعة المصرية الروسية",
        "كلية الألسن واللغات التقنية",
        "تحت إشراف: د. إيناس حسني",
        "الأسبوع التاسع",
    ]
    for i, t in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = t
        set_text_style(p, size=22 if i == 0 else 20, bold=(i in [0, 4]), color="text")

    add_picture(s, "second_wife_poster.jpg", 9.1, 1.55, width=3.1)

    # Slide 2: Brief introduction (optional section requested)
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "نبذة مختصرة", "فيلم مصري كلاسيكي من أهم أفلام الواقعية الاجتماعية")
    add_bullets(
        s,
        [
            "الفيلم يناقش السلطة والظلم داخل قرية ريفية مصرية.",
            "يعرض صراع الإنسان البسيط ضد نفوذ العمدة والقوة القهرية.",
            "يمزج بين الدراما الاجتماعية والنقد السياسي غير المباشر.",
            "أخرجه صلاح أبو سيف، أحد رواد الواقعية في السينما المصرية.",
        ],
        width=8.0,
        size=23,
    )
    add_still(s, 23, 8.6, 1.95, width=4.35)

    # Slide 3: Film data from Wikipedia (explicitly requested)
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "بيانات الفيلم (من ويكيبيديا)")
    add_bullets(
        s,
        [
            "العنوان: الزوجة الثانية",
            "سنة الإنتاج/العرض: 1967 (14 أكتوبر 1967)",
            "النوع: دراما اجتماعية - أبيض وأسود",
            "المخرج: صلاح أبو سيف",
            "المنتج: رمسيس نجيب",
            "السيناريو: سعد الدين وهبة، صلاح أبو سيف، محمد مصطفى سامي",
            "الموسيقى: فؤاد الظاهري",
            "مدير التصوير: عبد الحليم نصر",
            "المونتاج: سعيد الشيخ",
            "المدة: 110 دقيقة (وورد 112 دقيقة في مصادر أخرى)",
            "اللغة: العربية | البلد: مصر",
            "التوزيع: شركة القاهرة للتوزيع السينمائي",
        ],
        width=8.1,
        size=18,
    )
    add_picture(s, "second_wife_poster.jpg", 9.15, 1.65, width=2.95)

    # Slide 4: Establishing shot and where the film takes place
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "اللقطة التأسيسية: الفيلم فين؟", "الريف المصري بوصفه بطلًا بصريًا داخل الحكاية")
    add_bullets(
        s,
        [
            "المكان الرئيسي: قرية ريفية مصرية.",
            "اللقطات الخارجية (الطرقات/البيوت/المجال الزراعي) تقدم البيئة الاجتماعية.",
            "المكان يكشف التفاوت بين السلطة (بيت العمدة) والبسطاء (بيوت الفلاحين).",
            "اختيار الريف ليس خلفية فقط، بل جزء من الصراع الدرامي.",
        ],
        width=6.6,
        size=21,
    )
    add_still(s, 23, 7.25, 1.85, width=2.8)
    add_still(s, 19, 10.15, 1.85, width=2.8)
    add_still(s, 7, 7.25, 4.25, width=2.8)
    add_still(s, 6, 10.15, 4.25, width=2.8)

    # Slide 5: Story summary
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "ملخص الفيلم")
    add_bullets(
        s,
        [
            "العمدة عتمان يريد وريثًا، فيقرر إجبار «أبو العلا» على تطليق زوجته «فاطمة».",
            "فاطمة تُجبر على الزواج من العمدة تحت ضغط السلطة والتهديد.",
            "رغم القهر، تستخدم فاطمة الذكاء والمقاومة للحفاظ على حقها وكرامتها.",
            "ينتهي الصراع بانهيار سلطة العمدة وانتصار إرادة المظلومين.",
        ],
        width=7.4,
        size=22,
    )
    add_still(s, 17, 8.5, 2.0, width=4.2)
    add_still(s, 18, 8.5, 4.45, width=4.2)

    # Slide 6: Cast and characters
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "الممثلون والشخصيات الأساسية")
    add_bullets(
        s,
        [
            "سعاد حسني: فاطمة",
            "شكري سرحان: أبو العلا",
            "صلاح منصور: العمدة عتمان",
            "سناء جميل: حفيظة",
            "ممثلون آخرون: عبد المنعم إبراهيم، حسن البارودي، محمد نوح، سهير المرشدي",
        ],
        width=6.5,
        size=20,
    )
    add_picture(s, "سعاد_حسني.jpg", 7.3, 1.85, width=1.35)
    add_picture(s, "شكري_سرحان.jpg", 8.9, 1.85, width=1.35)
    add_picture(s, "صلاح_منصور.jpg", 10.5, 1.85, width=1.35)
    add_picture(s, "سناء_جميل.jpg", 12.05, 1.85, width=1.2)
    add_still(s, 9, 7.2, 3.65, width=2.8)
    add_still(s, 15, 10.2, 3.65, width=2.8)

    # Slide 7: What the director wanted to say
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "واللي المخرج عايز يوصله")
    add_picture(s, "صلاح_أبو_سيف.jpg", 9.6, 1.6, width=3.0)
    add_bullets(
        s,
        [
            "صلاح أبو سيف يقدم نقدًا واضحًا لاستغلال السلطة في المجتمع الريفي.",
            "الفيلم يفضح كيف يُستعمل القانون والهيبة لقهر الضعفاء.",
            "الشخصية النسائية (فاطمة) ليست ضحية سلبية؛ بل رمز للمقاومة والوعي.",
            "الرسالة: العدالة الاجتماعية لا تأتي إلا بمواجهة الظلم وكشفه.",
        ],
        width=8.2,
        size=22,
    )

    # Slide 8: Production and company
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "الإنتاج والشركة المنتجة")
    add_bullets(
        s,
        [
            "إنتاج: رمسيس نجيب.",
            "التوزيع: شركة القاهرة للتوزيع السينمائي.",
            "التصوير والتحميض والطبع: أستوديوهات شركة القاهرة للإنتاج السينمائي (استوديو نحاس).",
            "الفيلم مثال على الإنتاج المنظم الذي يخدم مضمونًا فنيًا واضحًا.",
            "تم توظيف الموارد لخدمة الواقعية: ملابس، مواقع، أداء تمثيلي، وإيقاع سردي.",
        ],
        width=8.6,
        size=21,
    )
    add_still(s, 20, 9.2, 2.1, width=3.8)

    # Slide 9: Lighting
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "الإضاءة")
    add_bullets(
        s,
        [
            "الإضاءة بالأبيض والأسود عززت الحالة النفسية والتوتر الدرامي.",
            "تباين الظل والنور يرمز لصراع الحق/القوة.",
            "المشاهد الداخلية: إضاءة أكثر كثافة لإبراز الضيق والاختناق.",
            "المشاهد الخارجية: إضاءة طبيعية تعكس واقعية البيئة الريفية.",
        ],
        width=7.0,
        size=22,
    )
    add_still(s, 10, 8.0, 1.95, width=2.4)
    add_still(s, 14, 10.5, 1.95, width=2.4)
    add_still(s, 12, 8.0, 4.25, width=2.4)
    add_still(s, 5, 10.5, 4.25, width=2.4)

    # Slide 10: Cinematography, camera movement, and sound
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "التصوير وحركة الكاميرا والصوتيات")
    add_bullets(
        s,
        [
            "مدير التصوير: عبد الحليم نصر.",
            "الكاميرا غالبًا ثابتة أو بحركة محسوبة للحفاظ على واقعية المشهد.",
            "استخدام اللقطات المتوسطة والقريبة لالتقاط الانفعال الإنساني.",
            "الصوتيات (حسن التوني): حوارات واضحة + أجواء بيئية ريفية.",
            "الموسيقى التصويرية (فؤاد الظاهري) تدعم التوتر دون مبالغة.",
        ],
        width=7.5,
        size=20,
    )
    add_still(s, 6, 8.6, 2.0, width=3.95)
    add_still(s, 11, 8.6, 4.38, width=3.95)

    # Slide 11: Decor and artistic value
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "الديكور وتأثيره على القيمة الفنية")
    add_bullets(
        s,
        [
            "الديكور بسيط وواقعي: بيوت طينية، أثاث شعبي، وأزياء من البيئة الريفية.",
            "بيت العمدة يبدو أكثر اتساعًا وهيمنة، ما يدعم دلالة السلطة.",
            "المكان يعكس الفوارق الطبقية داخل القرية بشكل بصري مباشر.",
            "الديكور لم يكن تجميليًا؛ بل كان عنصرًا دراميًا أساسيًا.",
        ],
        width=7.2,
        size=21,
    )
    add_still(s, 19, 8.2, 1.95, width=4.45)
    add_still(s, 22, 8.2, 4.38, width=4.45)

    # Slide 12: Artistic/critical evaluation
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "القيمة الفنية للفيلم")
    add_bullets(
        s,
        [
            "يُعد من كلاسيكيات السينما المصرية الواقعية.",
            "يجمع بين البساطة الجمالية والعمق الاجتماعي.",
            "النص، التمثيل، والتصوير متكاملة في خدمة الفكرة.",
            "ما يزال صالحًا للقراءة النقدية المعاصرة: سلطة، عدالة، وكرامة إنسانية.",
        ],
        width=7.5,
        size=23,
    )
    add_still(s, 8, 8.6, 2.0, width=3.8)
    add_still(s, 21, 8.6, 4.3, width=3.8)

    # Slide 13: Key takeaways and message
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "استفادتنا إيه من الفيلم؟ (المغزى والرسالة)")
    add_bullets(
        s,
        [
            "الفن ممكن يكون أداة مقاومة اجتماعية، مش ترفيه فقط.",
            "حقوق الإنسان والمرأة لا يجب أن تخضع لنفوذ السلطة.",
            "الوعي والحيلة والصبر أدوات فعالة في مواجهة الظلم.",
            "السينما الجيدة تخلّي المشاهد يفكر في الواقع مش بس يتأثر بالمشهد.",
        ],
        width=8.1,
        size=22,
    )
    add_still(s, 17, 9.0, 2.2, width=3.9)

    # Slide 14: References
    s = prs.slides.add_slide(blank)
    add_branding(s, prs)
    add_title(s, "المراجع")
    add_bullets(
        s,
        [
            "Wikipedia (AR): الزوجة الثانية (فلم).",
            "Wikipedia (EN): The Second Wife (1967 film).",
            "elCinema: صفحة الفيلم ومعرض الصور.",
            "ملاحظة: بيانات الفيلم الأساسية تم أخذها من ويكيبيديا وفق تعليمات التكليف.",
        ],
        width=11.0,
        size=21,
    )
    src = s.shapes.add_textbox(Inches(0.9), Inches(4.5), Inches(11.8), Inches(1.8))
    p = src.text_frame.paragraphs[0]
    p.text = "روابط مفيدة:\nhttps://ar.wikipedia.org/wiki/الزوجة_الثانية_(فلم)\nhttps://en.wikipedia.org/wiki/The_Second_Wife_(1967_film)\nhttps://elcinema.com/work/1010245/gallery"
    set_text_style(p, size=15, color="muted")

    prs.save(str(OUTPUT))
    print(f"Saved: {OUTPUT}")


if __name__ == "__main__":
    create_presentation()
