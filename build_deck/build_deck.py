"""Builds the genetics resume presentation (4 slides, 16:9).

Usage: python build_deck/build_deck.py <output_dir>
Writes <output_dir>/genetics-resume.pptx. Background art is drawn with Pillow,
so the file stays small and needs no downloads.
"""
import math
import os
import sys
import tempfile

from lxml import etree
from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

FONT = "B Nazanin"
W, H = 1920, 1080

NAVY = (11, 16, 32)
CYAN = (34, 211, 238)
MAGENTA = (232, 121, 249)
GOLD = (251, 191, 36)

C_CARD = RGBColor(0x17, 0x1F, 0x38)
C_CYAN = RGBColor(0x22, 0xD3, 0xEE)
C_MAG = RGBColor(0xE8, 0x79, 0xF9)
C_GOLD = RGBColor(0xFB, 0xBF, 0x24)
C_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
C_MUTED = RGBColor(0xA5, 0xB4, 0xCF)

PERSIAN_DIGITS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")


def fa(n):
    return str(n).translate(PERSIAN_DIGITS)


# ---------- background art ----------

def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def base(glows):
    img = Image.new("RGB", (W, H), NAVY)
    draw = ImageDraw.Draw(img)
    for y in range(H):
        draw.line([(0, y), (W, y)], fill=lerp(NAVY, (20, 14, 48), y / H))
    img = img.convert("RGBA")
    for x, y, r, color, alpha in glows:
        layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(layer).ellipse(
            (x - r, y - r, x + r, y + r), fill=color + (alpha,)
        )
        layer = layer.filter(ImageFilter.GaussianBlur(r / 2))
        img = Image.alpha_composite(img, layer)
    return img


def helix(img, cx, amp, phase=0.0, turns=3.5):
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    n = 360
    top, bottom = 0.04, 0.96
    pts_a, pts_b = [], []
    for i in range(n + 1):
        t = i / n
        y = H * (top + (bottom - top) * t)
        ang = phase + t * turns * 2 * math.pi
        z = math.sin(ang)
        pts_a.append((cx + amp * math.cos(ang), y, z))
        pts_b.append((cx - amp * math.cos(ang), y, -z))

    # base-pair rungs first, so the strands sit in front of them
    for i in range(0, n + 1, 15):
        (xa, ya, _), (xb, yb, _) = pts_a[i], pts_b[i]
        d.line([(xa, ya), (xb, yb)], fill=(150, 230, 255, 70), width=3)

    # strand segments, drawn back to front by depth
    segs = []
    for pts, col in ((pts_a, CYAN), (pts_b, MAGENTA)):
        for i in range(n):
            (xa, ya, za), (xb, yb, zb) = pts[i], pts[i + 1]
            segs.append(((xa, ya), (xb, yb), (za + zb) / 2, col))
    segs.sort(key=lambda s: s[2])
    for a, b, depth, col in segs:
        k = (depth + 1) / 2
        d.line([a, b], fill=col + (int(90 + 165 * k),), width=int(5 + 7 * k))

    # nodes on the rungs
    for i in range(0, n + 1, 15):
        for x, y, z in (pts_a[i], pts_b[i]):
            k = (z + 1) / 2
            r = 5 + 4 * k
            d.ellipse((x - r, y - r, x + r, y + r), fill=GOLD + (int(120 + 135 * k),))

    soft = layer.filter(ImageFilter.GaussianBlur(10))
    img = Image.alpha_composite(img, soft)
    return Image.alpha_composite(img, layer)


def save_jpg(img, path):
    img.convert("RGB").save(path, "JPEG", quality=85, optimize=True)


def make_images(img_dir):
    save_jpg(
        helix(
            base([
                (1450, 300, 520, CYAN, 70),
                (1500, 900, 600, MAGENTA, 55),
                (300, 900, 500, (80, 60, 200), 60),
            ]),
            cx=1450, amp=230, phase=0.0, turns=3.5,
        ),
        os.path.join(img_dir, "s1.jpg"),
    )
    save_jpg(
        base([
            (300, 200, 450, CYAN, 60),
            (1700, 900, 500, MAGENTA, 50),
            (960, 540, 700, (60, 40, 160), 40),
        ]),
        os.path.join(img_dir, "s2.jpg"),
    )
    save_jpg(
        base([
            (1600, 150, 480, MAGENTA, 50),
            (400, 820, 520, CYAN, 55),
            (1000, 500, 800, (50, 30, 140), 45),
        ]),
        os.path.join(img_dir, "s3.jpg"),
    )
    save_jpg(
        helix(
            base([
                (400, 400, 420, MAGENTA, 55),
                (1600, 700, 520, CYAN, 45),
            ]),
            cx=330, amp=200, phase=1.0, turns=3.0,
        ),
        os.path.join(img_dir, "s4.jpg"),
    )


# ---------- slide helpers ----------

def set_alpha(shape, opacity):
    clr = shape._element.spPr.find(".//" + qn("a:srgbClr"))
    el = etree.SubElement(clr, qn("a:alpha"))
    el.set("val", str(int(opacity * 100000)))


def box(slide, x, y, w, h, color, opacity=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    s.shadow.inherit = False
    if radius is not None:
        s.adjustments[0] = radius
    if opacity is not None:
        set_alpha(s, opacity)
    return s


def style_run(run, size, color, bold=False):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    f.name = FONT
    rpr = run._r.get_or_add_rPr()
    rpr.set("lang", "fa-IR")
    cs = etree.SubElement(rpr, qn("a:cs"))
    cs.set("typeface", FONT)


def text(slide, x, y, w, h, lines, size=18, color=C_WHITE, bold=False,
         align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP, space=8):
    if isinstance(lines, str):
        lines = [lines]
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space)
        p._p.get_or_add_pPr().set("rtl", "1")
        r = p.add_run()
        r.text = line
        style_run(r, size, color, bold)
    return tb


def title(slide, t, n, x0=0.7, w=11.9):
    right = x0 + w
    text(slide, x0, 0.45, w, 0.9, t, size=34, bold=True)
    box(slide, right - 1.0, 1.32, 1.0, 0.06, C_CYAN)
    text(slide, 0.7, 6.98, 2.5, 0.35, f"{fa(n)} / ۴", size=12,
         color=C_MUTED, align=PP_ALIGN.LEFT)


# ---------- slides ----------

def build(out_path, img_dir):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "رمزگشایی کتاب زندگی"
    blank = prs.slide_layouts[6]

    def new_slide(img):
        s = prs.slides.add_slide(blank)
        s.shapes.add_picture(os.path.join(img_dir, img), 0, 0,
                             prs.slide_width, prs.slide_height)
        return s

    # 1. cover
    s = new_slide("s1.jpg")
    text(s, 0.8, 1.5, 6.8, 0.5, "تحلیل داده  |  ژنتیک", size=18,
         color=C_CYAN, bold=True)
    text(s, 0.8, 2.1, 7.0, 1.9, "رمزگشایی کتاب زندگی", size=50, bold=True)
    text(s, 0.8, 4.1, 6.8, 0.8, "از وراثت مندلی تا ویرایش ژن با CRISPR",
         size=24, color=C_MUTED)
    box(s, 6.5, 5.05, 1.3, 0.07, C_GOLD)
    text(s, 0.8, 5.3, 6.8, 0.9,
         ["گزارشی تصویری درباره ژنتیک و تحلیل داده",
          "برای معرفی توانایی‌ها در رزومه"],
         size=16, color=C_MUTED)

    # 2. DNA at a glance
    s = new_slide("s2.jpg")
    title(s, "DNA در یک نگاه", 2)
    text(s, 7.2, 1.95, 5.5, 4.6, [
        "DNA یک مارپیچ دوگانه است که از چهار باز نیتروژنی آدنین (A)، تیمین (T)، گوانین (G) و سیتوزین (C) ساخته شده است.",
        "بازها همیشه جفت می‌شوند: A با T و G با C. همین قاعده، پایه‌ی کپی‌برداری اطلاعات ژنتیکی است.",
        "ژنوم انسان در ۲۳ جفت کروموزوم سازمان یافته است و حدود دو متر DNA در هر سلول، در هسته‌ای بسیار کوچک فشرده شده است.",
        "تنها حدود ۱ تا ۲ درصد ژنوم کد پروتئین‌هاست؛ بقیه نقش تنظیمی و ساختاری دارد.",
    ], size=17, space=12)

    stats = [
        ("۳.۲ میلیارد", "جفت باز در ژنوم انسان", C_CYAN),
        ("۲۳ جفت", "کروموزوم در هر سلول انسانی", C_MAG),
        ("~۲۰٬۰۰۰", "ژن کدکننده پروتئین", C_GOLD),
        ("۹۹.۹٪", "شباهت DNA میان دو انسان", C_CYAN),
    ]
    for i, (num, label, color) in enumerate(stats):
        x = 0.7 + (i % 2) * 3.1
        y = 1.95 + (i // 2) * 2.5
        box(s, x, y, 2.9, 2.2, C_CARD, opacity=0.88,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
        text(s, x + 0.1, y + 0.35, 2.7, 0.8, num, size=28, color=color,
             bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.2, y + 1.2, 2.5, 0.8, label, size=15, color=C_MUTED,
             align=PP_ALIGN.CENTER)

    # 3. data analysis pipeline
    s = new_slide("s3.jpg")
    title(s, "تحلیل داده ژنومی: از نمونه تا بینش", 3)
    steps = ["نمونه‌گیری", "توالی‌یابی (NGS)", "هم‌ترازی با مرجع",
             "تماس واریانت", "تحلیل آماری"]
    card_w, step = 2.1, 2.45
    for i, label in enumerate(steps):
        x = 12.6 - card_w - i * step  # first step sits on the right (RTL)
        box(s, x, 1.9, card_w, 1.75, C_CARD, opacity=0.9,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1)
        text(s, x, 2.0, card_w, 0.6, fa(i + 1), size=26, color=C_GOLD,
             bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.1, 2.65, card_w - 0.2, 0.8, label, size=16,
             color=C_WHITE, align=PP_ALIGN.CENTER)
        if i < len(steps) - 1:
            text(s, x - 0.35, 2.3, 0.35, 0.6, "←", size=22, color=C_CYAN,
                 align=PP_ALIGN.CENTER)

    lower = [
        (0.7, "کاربردها", [
            "مطالعات GWAS برای یافتن ژن‌های مرتبط با بیماری‌های چندژنی",
            "تحلیل بیان ژن با داده‌های RNA-seq",
            "ژنتیک جمعیت و ردیابی تبار و مهاجرت",
            "داروشناسی ژنومی و درمان شخصی‌سازی‌شده",
        ]),
        (6.8, "ابزارهای تحلیل", [
            "Python با pandas و scikit-learn",
            "R و Bioconductor برای داده‌های زیستی",
            "SQL برای مدیریت و پرس‌وجوی داده",
            "Nextflow برای ساخت خط لوله‌های تکرارپذیر",
            "داشبورد و گزارش با Power BI",
        ]),
    ]
    for x, heading, items in lower:
        box(s, x, 3.95, 5.8, 2.2, C_CARD, opacity=0.9,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        text(s, x + 0.3, 4.08, 5.2, 0.5, heading, size=20, color=C_CYAN, bold=True)
        text(s, x + 0.3, 4.6, 5.2, 1.5, items, size=15, space=3)

    box(s, 0.7, 6.3, 11.9, 0.5, C_CARD, opacity=0.9,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
    text(s, 0.9, 6.35, 11.5, 0.4,
         "نکته کلیدی: کنترل کیفیت داده، پیش از هر مدلی، مهم‌ترین گام هر تحلیل ژنومی است.",
         size=16, color=C_GOLD, bold=True, align=PP_ALIGN.CENTER)

    # 4. CRISPR and summary
    s = new_slide("s4.jpg")
    title(s, "CRISPR: ویرایش دقیق ژن", 4, x0=5.2, w=7.6)
    box(s, 5.2, 1.9, 7.6, 2.55, C_CARD, opacity=0.9,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    text(s, 5.5, 2.05, 7.0, 0.5, "سامانه CRISPR-Cas9", size=22,
         color=C_GOLD, bold=True)
    text(s, 5.5, 2.6, 7.0, 1.8, [
        "الهام‌گرفته از سامانه دفاعی باکتری‌ها، امکان برش هدفمند DNA را فراهم می‌کند.",
        "جایزه نوبل شیمی ۲۰۲۰ به امانوئل شارپانتیه و جنیفر داودنا اهدا شد.",
    ], size=17, space=10)

    box(s, 5.2, 4.7, 7.6, 2.0, C_CARD, opacity=0.9,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    text(s, 5.5, 4.85, 7.0, 0.5, "کاربرد و چشم‌انداز", size=22,
         color=C_GOLD, bold=True)
    text(s, 5.5, 5.4, 7.0, 1.2, [
        "نخستین درمان مبتنی بر CRISPR برای بیماری داسی‌شکلی در ۲۰۲۳ تأیید شد.",
        "تحلیل داده، پل میان آزمایشگاه و تصمیم بالینی است.",
    ], size=17, space=8)

    text(s, 5.2, 6.8, 7.6, 0.5, "ممنون از توجه شما", size=20,
         color=C_CYAN, bold=True, align=PP_ALIGN.CENTER)

    prs.save(out_path)


if __name__ == "__main__":
    out_dir = sys.argv[1] if len(sys.argv) > 1 else "output"
    os.makedirs(out_dir, exist_ok=True)
    with tempfile.TemporaryDirectory() as img_dir:
        make_images(img_dir)
        target = os.path.join(out_dir, "genetics-resume.pptx")
        build(target, img_dir)
    print(f"Wrote {target} ({os.path.getsize(target) // 1024} KB)")
