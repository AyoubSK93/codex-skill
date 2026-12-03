# -*- coding: utf-8 -*-
"""Lesson 9 deck: the arbitration story (part 1) and the lesson, printed pages 2-10 (part 2). Morph transitions."""
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

BG = "101C2E"; GOLD = "D4A64A"; CREAM = "F3EBDD"; MUTED = "A6B3C5"
ALI = "2F8F6B"; MUAW = "B8643C"; MUH = "7A5BA6"; QAADA = "1F9AA5"; AZ = "9E2F3A"
FONT = "Arial"

prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

def rgb(h): return RGBColor.from_string(h)

def set_alpha(shape, alpha):  # alpha 0..100 (opacity)
    clr = shape.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    a = etree.SubElement(clr, qn("a:alpha")); a.set("val", str(int(alpha * 1000)))

def shape(sl, kind, name, x, y, w, h, color, alpha=None, line=None, rot=0):
    s = sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    s.name = name
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color)
    if alpha is not None: set_alpha(s, alpha)
    if line: s.line.color.rgb = rgb(line); s.line.width = Pt(2)
    else: s.line.fill.background()
    s.shadow.inherit = False
    s.rotation = rot
    if s.has_text_frame: s.text_frame.text = ""
    return s

def fill_tf(tf, runs, size=18, color=CREAM, bold=False, align=PP_ALIGN.CENTER, spacing=None):
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p._p.get_or_add_pPr().set("rtl", "1")
        if spacing: p.space_after = Pt(spacing)
        parts = para if isinstance(para, list) else [(para, {})]
        for txt, o in parts:
            r = p.add_run(); r.text = txt
            f = r.font; f.size = Pt(o.get("size", size)); f.bold = o.get("bold", bold)
            f.color.rgb = rgb(o.get("color", color)); f.name = FONT
            rPr = r._r.get_or_add_rPr(); rPr.set("lang", "ar-OM")
            cs = etree.SubElement(rPr, qn("a:cs")); cs.set("typeface", FONT)

def box(sl, name, x, y, w, h, fill, runs, alpha=None, ring=None, radius=0.1, size=18, color=CREAM,
        bold=False, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=None,
        kind=MSO_SHAPE.ROUNDED_RECTANGLE, margin=0.15):
    s = shape(sl, kind, name, x, y, w, h, fill, alpha, line=ring)
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE: s.adjustments[0] = radius
    tf = s.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin); tf.margin_top = tf.margin_bottom = Inches(margin * 0.6)
    tf.vertical_anchor = anchor
    fill_tf(tf, runs, size, color, bold, align, spacing)
    return s

def text(sl, name, x, y, w, h, runs, size=18, color=CREAM, bold=False,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=None):
    """runs: str, or list of paragraphs; each paragraph str or list of (txt, opts)."""
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p._p.get_or_add_pPr().set("rtl", "1")
        if spacing: p.space_after = Pt(spacing)
        parts = para if isinstance(para, list) else [(para, {})]
        for txt, o in parts:
            r = p.add_run(); r.text = txt
            f = r.font; f.size = Pt(o.get("size", size)); f.bold = o.get("bold", bold)
            f.color.rgb = rgb(o.get("color", color)); f.name = FONT
            rPr = r._r.get_or_add_rPr(); rPr.set("lang", "ar-OM")
            cs = etree.SubElement(rPr, qn("a:cs")); cs.set("typeface", FONT)
    return tb

def person(sl, key, cx, cy, s=1.0, color=CREAM, alpha=None):
    """Faceless figure (no facial features, out of respect). cx,cy = feet centre."""
    bw, bh, hd = 0.46 * s, 0.40 * s, 0.30 * s
    shape(sl, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, f"!!{key}b", cx - bw / 2, cy - bh, bw, bh, color, alpha)
    shape(sl, MSO_SHAPE.OVAL, f"!!{key}h", cx - hd / 2, cy - bh - hd - 0.03 * s, hd, hd, color, alpha)

def circle(sl, key, cx, cy, d, color, alpha=None, ring=None):
    return shape(sl, MSO_SHAPE.OVAL, f"!!{key}", cx - d / 2, cy - d / 2, d, d, color, alpha, line=ring)

def label(sl, key, cx, y, w, main, sub=None, color=CREAM, size=22):
    paras = [[(main, {"bold": True, "size": size, "color": color})]]
    if sub: paras.append([(sub, {"size": 17, "color": MUTED})])
    text(sl, f"!!{key}_t", cx - w / 2, y, w, 0.9 if sub else 0.5, paras, anchor=MSO_ANCHOR.TOP)

def caption(sl, title, sub):
    text(sl, "!!cap", 0.7, 0.45, 11.9, 0.7, title, size=34, bold=True, color=GOLD, align=PP_ALIGN.RIGHT)
    text(sl, "!!capsub", 0.7, 1.15, 11.9, 0.5, sub, size=20, color=CREAM, align=PP_ALIGN.RIGHT)

STEPS = ["البداية", "صفين ٣٧هـ", "التحكيم", "المحكِّمة", "مفترق الطريق", "الإباضية"]
def timeline(sl, active, steps=None):
    steps = steps or STEPS
    x0, x1, y = 1.2, 12.1, 6.85
    shape(sl, MSO_SHAPE.RECTANGLE, "!!tl_line", x0, y - 0.01, x1 - x0, 0.02, MUTED, alpha=60)
    n = len(steps)
    for i, s in enumerate(steps):
        cx = x1 - i * (x1 - x0) / (n - 1)          # right-to-left
        done = i <= active
        circle(sl, f"tl{i}", cx, y, 0.16, GOLD if done else MUTED)
        text(sl, f"!!tl{i}_t", cx - 1.0, y + 0.14, 2.0, 0.38, s, size=15,
             color=CREAM if i == active else MUTED, bold=(i == active))
    cx = x1 - active * (x1 - x0) / (n - 1)
    circle(sl, "now", cx, y, 0.36, GOLD, alpha=35)

def new_slide(notes):
    sl = prs.slides.add_slide(BLANK)
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = rgb(BG)
    # quiet decorative rings, identical on every slide
    circle(sl, "deco1", 12.6, 0.4, 3.4, BG, ring="18294A")
    circle(sl, "deco2", 0.5, 7.2, 2.6, BG, ring="18294A")
    sl.notes_slide.notes_text_frame.text = notes
    return sl

def figs_in(sl, keys, cx, cy, s=0.9, color=CREAM):
    gap = 0.62 * s
    start = cx + gap * (len(keys) - 1) / 2
    for i, k in enumerate(keys):
        person(sl, k, start - i * gap, cy, s, color)

def scale(sl, cx, cy, alpha=None):
    shape(sl, MSO_SHAPE.ISOSCELES_TRIANGLE, "!!sc_base", cx - 0.35, cy + 0.55, 0.7, 0.35, GOLD, alpha)
    shape(sl, MSO_SHAPE.RECTANGLE, "!!sc_post", cx - 0.04, cy - 0.45, 0.08, 1.05, GOLD, alpha)
    shape(sl, MSO_SHAPE.RECTANGLE, "!!sc_beam", cx - 0.95, cy - 0.5, 1.9, 0.08, GOLD, alpha)
    for side, dx in (("r", 0.8), ("l", -0.8)):
        shape(sl, MSO_SHAPE.RECTANGLE, f"!!sc_str{side}", cx + dx - 0.015, cy - 0.45, 0.03, 0.5, GOLD, alpha)
        shape(sl, MSO_SHAPE.CHORD, f"!!sc_pan{side}", cx + dx - 0.35, cy - 0.15, 0.7, 0.4, GOLD, alpha, rot=0)

def swords(sl, cx, cy):
    for i, r in enumerate((35, -35)):
        shape(sl, MSO_SHAPE.RECTANGLE, f"!!sw{i}", cx - 0.05, cy - 0.8, 0.1, 1.6, "C9CED6", rot=r)
        shape(sl, MSO_SHAPE.RECTANGLE, f"!!swg{i}", cx - 0.25, cy + 0.35, 0.5, 0.09, GOLD, rot=r)

def conn(sl, name, x1, y1, x2, y2, color=MUTED):
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.name = name; c.line.color.rgb = rgb(color); c.line.width = Pt(2.5)

# ---------------- Slide 1: title ----------------
sl = new_slide(
    "[٣٠ ثانية] السلام عليكم. درسنا اليوم عن المذهب الإباضي: نشأته، وسبب تسميته، وأئمته.\n"
    "قبل أن أبدأ بالتعريفات، أريد أن أحكي لكم قصة قصيرة... لأن المذهب الإباضي لا يُفهم إلا إذا عرفنا من أين بدأ.\n"
    "(اضغطي للانتقال، ستتحرك النقطة الذهبية وتصبح دائرة الأمة)")
text(sl, "!!kicker", 0.7, 1.7, 11.9, 0.5, "تاريخ التشريع · ظهور المذاهب الفقهية · الدرس (٩)", size=18, color=MUTED)
text(sl, "!!cap", 0.7, 2.3, 11.9, 1.3, "المذهب الإباضي", size=66, bold=True, color=GOLD)
text(sl, "!!capsub", 0.7, 3.65, 11.9, 0.6, "النشأة · سبب التسمية · أئمة المذهب", size=24, color=CREAM)
circle(sl, "c2", 6.667, 5.1, 0.28, GOLD)
circle(sl, "c1", 6.667, 5.1, 0.28, GOLD)
text(sl, "!!hint", 0.7, 5.55, 11.9, 0.5, "قصة تبدأ في صِفِّين...", size=20, color=MUTED)

# ---------------- Slide 2: one ummah ----------------
sl = new_slide(
    "[٢٠ ثانية] في البداية كان المسلمون أمة واحدة، جماعة واحدة، بعد وفاة النبي ﷺ وعهد الخلفاء الراشدين.\n"
    "لكن أحداث الفتنة في زمن الصحابة كانت حجر الأساس لافتراق الأمة إلى طوائف ومذاهب.\n"
    "والمهم: الخلاف في البداية كان سياسيًا بالدرجة الأولى: الخلاف على منصب الخلافة.")
caption(sl, "في البداية… أمة واحدة", "ثم جاءت أحداث الفتنة زمن الصحابة، وكانت حجر الأساس لافتراق الأمة")
circle(sl, "c2", 6.667, 3.9, 3.4, GOLD, alpha=30)
circle(sl, "c1", 6.667, 3.9, 3.4, GOLD, alpha=30, ring=GOLD)
text(sl, "!!c1_t", 5.17, 2.55, 3.0, 0.5, "المسلمون", size=24, bold=True)
figs_in(sl, ["f1", "f2", "f3", "f4"], 6.667, 3.95)
figs_in(sl, ["f5", "f6", "f7", "f8"], 6.667, 5.0)
timeline(sl, 0)

# ---------------- Slide 3: Siffin ----------------
sl = new_slide(
    "[٣٠ ثانية] انقسم المسلمون إلى فريقين: فريق أمير المؤمنين علي بن أبي طالب، وفريق معاوية بن أبي سفيان.\n"
    "والتقى الفريقان في موقعة صفين سنة ٣٧هـ.")
caption(sl, "الفتنة: فريقان", "التقى الفريقان في موقعة صفين")
circle(sl, "c2", 3.6, 3.95, 3.1, MUAW, alpha=35, ring=MUAW)
circle(sl, "c1", 9.73, 3.95, 3.1, ALI, alpha=35, ring=ALI)
label(sl, "c1", 9.73, 5.6, 5.0, "فريق علي بن أبي طالب", color=CREAM)
label(sl, "c2", 3.6, 5.6, 5.0, "فريق معاوية بن أبي سفيان", color=CREAM)
figs_in(sl, ["f1", "f2", "f3", "f4"], 9.73, 4.4)
figs_in(sl, ["f5", "f6", "f7", "f8"], 3.6, 4.4)
swords(sl, 6.667, 3.9)
timeline(sl, 1)

# ---------------- Slide 4: arbitration ----------------
sl = new_slide(
    "[٤٠ ثانية] في صفين رُفعت المصاحف، واتُّفق على التحكيم: أن يحكم بين الفريقين حَكَمان.\n"
    "حَكَم من جهة علي: أبو موسى الأشعري، وحَكَم من جهة معاوية: عمرو بن العاص.\n"
    "هنا السؤال المهم: هل كل جيش علي رضي بالتحكيم؟ لا!")
caption(sl, "التحكيم", "رُفعت المصاحف… واتُّفق أن يحكم بين الفريقين حَكَمان")
circle(sl, "c5", 10.33, 3.95, 2.6, ALI, alpha=35)
circle(sl, "c3", 10.33, 3.95, 2.6, ALI, alpha=35)
circle(sl, "c2", 3.0, 3.95, 2.6, MUAW, alpha=35, ring=MUAW)
circle(sl, "c1", 10.33, 3.95, 2.6, ALI, alpha=35, ring=ALI)
label(sl, "c1", 10.33, 5.35, 3.6, "فريق علي", color=CREAM)
label(sl, "c2", 3.0, 5.35, 3.6, "فريق معاوية", color=CREAM)
figs_in(sl, ["f1", "f2", "f3"], 10.33, 4.35, 0.85)
figs_in(sl, ["f5", "f6", "f7"], 3.0, 4.35, 0.85)
scale(sl, 6.667, 3.3)
person(sl, "f4", 7.75, 5.25, 0.9, ALI)
person(sl, "f8", 5.58, 5.25, 0.9, MUAW)
text(sl, "!!f4_t", 6.95, 5.35, 1.6, 0.7, ["أبو موسى", "الأشعري"], size=16, bold=True)
text(sl, "!!f8_t", 4.78, 5.35, 1.6, 0.7, ["عمرو", "بن العاص"], size=16, bold=True)
text(sl, "!!sc_t", 5.67, 2.25, 2.0, 0.4, "الحَكَمان", size=16, color=GOLD, bold=True)
timeline(sl, 2)

# ---------------- Slide 5: al-Muhakkima ----------------
sl = new_slide(
    "[٤٠ ثانية] طائفة من جيش علي رفضت التحكيم، وقالوا: «لا حكم إلا لله».\n"
    "هذه الطائفة عُرفت بـ «المحكِّمة»، ومن هنا ترجع جذور نشأة المذهب الإباضي.\n"
    "(يمكن الإشارة إلى أن أبا بلال مرداس بن حدير صار زعيم المحكمة بعد موقعة النهروان، وسيأتي ذكره مع الإمام جابر)")
caption(sl, "المحكِّمة", "طائفة رفضت التحكيم في صفين… ومن هنا ترجع جذور نشأة المذهب الإباضي")
circle(sl, "c2", 2.3, 2.95, 1.7, MUAW, alpha=20)
circle(sl, "c1", 11.03, 2.95, 1.7, ALI, alpha=20)
text(sl, "!!c1_t", 9.73, 3.9, 2.6, 0.45, "فريق علي", size=16, color=MUTED, bold=True)
text(sl, "!!c2_t", 1.0, 3.9, 2.6, 0.45, "فريق معاوية", size=16, color=MUTED, bold=True)
figs_in(sl, ["f3", "f4"], 11.03, 3.25, 0.6, color="B9C2CF")
figs_in(sl, ["f5", "f6", "f7", "f8"], 2.3, 3.25, 0.5, color="B9C2CF")
conn(sl, "!!ln_muh", 10.2, 3.6, 8.25, 4.25, MUH)
circle(sl, "c5", 6.667, 4.25, 3.0, MUH, alpha=40)
circle(sl, "c3", 6.667, 4.25, 3.0, MUH, alpha=40, ring=MUH)
figs_in(sl, ["f1", "f2"], 6.667, 4.25)
text(sl, "!!c3_t", 4.67, 2.95, 4.0, 0.5, "المحكِّمة", size=26, bold=True)
text(sl, "!!slogan", 4.67, 4.45, 4.0, 0.9, "«لا حُكم إلا لله»", size=24, bold=True, color=GOLD)
timeline(sl, 3)

# ---------------- Slide 6: the fork ----------------
sl = new_slide(
    "[٥٠ ثانية] بعد ذلك صار في المحكِّمة طريقان:\n"
    "١- نافع بن الأزرق ومن معه (الأزارقة): حكموا بشرك المخالفين، وقرروا المواجهة المسلحة. وهؤلاء هم الخوارج.\n"
    "٢- القَعَدة: قعدوا عن المواجهة المسلحة ضد الدولة الأموية، ولم يكفّروا المخالفين. ومن هؤلاء خرج المذهب الإباضي.\n"
    "تقول المذكرة: كانت هذه المسألة مرحلة فاصلة بين الخوارج وبين الإباضية.")
caption(sl, "مفترق الطريق", "المحكِّمة انقسمت إلى طريقين… وهذه مرحلة فاصلة")
circle(sl, "c3", 6.667, 2.55, 1.3, MUH, alpha=40, ring=MUH)
text(sl, "!!c3_t", 5.17, 2.3, 3.0, 0.5, "المحكِّمة", size=20, bold=True)
conn(sl, "!!ln_l", 6.2, 3.1, 3.9, 3.85, MUTED)
conn(sl, "!!ln_r", 7.13, 3.1, 9.43, 3.85, MUTED)
circle(sl, "c5", 3.4, 4.55, 1.6, AZ, alpha=40, ring=AZ)
circle(sl, "c4", 9.93, 4.55, 1.6, QAADA, alpha=40, ring=QAADA)
person(sl, "f2", 3.4, 4.95, 0.95)
person(sl, "f1", 9.93, 4.95, 0.95)
text(sl, "!!c5_t", 0.3, 5.5, 6.2, 1.1,
     [[("الأزارقة (الخوارج)", {"bold": True, "size": 22, "color": CREAM})],
      [("نافع بن الأزرق: حكم بشرك المخالفين ← مواجهة مسلحة", {"size": 17, "color": "E7B3B9"})]],
     anchor=MSO_ANCHOR.TOP)
text(sl, "!!c4_t", 7.13, 5.5, 5.6, 1.1,
     [[("القَعَدة", {"bold": True, "size": 22, "color": CREAM})],
      [("قعدوا عن المواجهة المسلحة ولم يكفّروا المخالفين", {"size": 17, "color": "A9E0E5"})]],
     anchor=MSO_ANCHOR.TOP)
timeline(sl, 4)

# ---------------- Slide 7: the Ibadis ----------------
sl = new_slide(
    "[٤٠ ثانية] ومن القَعَدة نشأ المذهب الإباضي، وعميده والمنظّر له هو الإمام جابر بن زيد،\n"
    "ونُسب الاسم إلى تلميذه عبد الله بن إباض التميمي.\n"
    "واسمعوا ماذا قال ابن إباض عن نافع بن الأزرق (اقرئي الاقتباس).\n"
    "تقول المذكرة: هذا نص مبكر في براءة الإباضية من الخوارج.")
caption(sl, "ومن القَعَدة… نشأ المذهب الإباضي", "عميده والمنظّر له: الإمام جابر بن زيد")
circle(sl, "c3", 12.0, 2.15, 0.7, MUH, alpha=25)
circle(sl, "c5", 1.3, 2.3, 0.9, AZ, alpha=25)
person(sl, "f2", 1.3, 2.5, 0.5, color="B9C2CF")
text(sl, "!!c5_t", 0.4, 2.85, 1.8, 0.4, "الأزارقة", size=16, color=MUTED, bold=True)
text(sl, "!!c3_t", 11.1, 2.55, 1.8, 0.4, "المحكِّمة", size=16, color=MUTED, bold=True)
circle(sl, "c4", 9.6, 4.25, 3.3, QAADA, alpha=35, ring=QAADA)
text(sl, "!!c4_t", 8.1, 2.85, 3.0, 0.5, "الإباضية", size=28, bold=True)
person(sl, "f1", 10.2, 4.75, 1.15, GOLD)
person(sl, "f9", 9.0, 4.75, 1.0, CREAM)
text(sl, "!!f1_t", 9.45, 4.85, 1.5, 0.7, ["جابر", "بن زيد"], size=17, bold=True, color=GOLD)
text(sl, "!!f9_t", 8.25, 4.85, 1.5, 0.7, ["عبد الله", "بن إباض"], size=17, bold=True)
q = shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, "!!quote", 1.0, 3.35, 6.1, 2.85, "18294A")
q.adjustments[0] = 0.08
text(sl, "!!quote_t", 1.3, 3.5, 5.5, 2.55,
     [[("قال ابن إباض عن نافع بن الأزرق:", {"size": 16, "color": GOLD, "bold": True})],
      [("«قاتله الله، أي رأي رأى؟ صدق نافع لو كان القوم مشركين كان أصوب الناس رأيًا، "
        "ولكنه قد كذب فيما يقول، إن القوم برآء من الشرك»", {"size": 18, "color": CREAM})],
      [("← نص مبكر في براءة الإباضية من الخوارج", {"size": 17, "color": "A9E0E5", "bold": True})]],
     align=PP_ALIGN.RIGHT, spacing=8)
timeline(sl, 5)

# ---------------- Slide 8: the takeaway (whole tree) ----------------
sl = new_slide(
    "[٣٠ ثانية] إذن الخلاصة: الإباضية والخوارج اتفقوا على رفض التحكيم، لكنهم افترقوا في التكفير والمواجهة المسلحة.\n"
    "ولذلك تقول المذكرة: من الخطأ العلمي البيّن والغلط المنهجي الفاحش إدراج الإباضية ضمن الخوارج.\n"
    "والآن بعد أن عرفنا القصة، ننتقل إلى الدرس: التعريف، النشأة، سبب التسمية، والأئمة.")
caption(sl, "الخلاصة", "اتفقوا على رفض التحكيم… وافترقوا في التكفير والمواجهة المسلحة")
# tree: Ali -> Muhakkima -> {Azariqa, Ibadiyya}
circle(sl, "c1", 6.667, 2.35, 0.75, ALI, alpha=40, ring=ALI)
text(sl, "!!c1_t", 7.2, 2.15, 2.6, 0.4, "فريق علي", size=16, bold=True, align=PP_ALIGN.LEFT)
conn(sl, "!!ln_muh", 6.667, 2.75, 6.667, 3.15, MUTED)
circle(sl, "c3", 6.667, 3.55, 0.75, MUH, alpha=40, ring=MUH)
text(sl, "!!c3_t", 7.2, 3.35, 2.6, 0.4, "المحكِّمة", size=16, bold=True, align=PP_ALIGN.LEFT)
conn(sl, "!!ln_l", 6.3, 3.85, 4.6, 4.45, MUTED)
conn(sl, "!!ln_r", 7.03, 3.85, 8.73, 4.45, MUTED)
circle(sl, "c5", 4.3, 4.75, 0.75, AZ, alpha=40, ring=AZ)
circle(sl, "c4", 9.03, 4.75, 0.75, QAADA, alpha=40, ring=QAADA)
text(sl, "!!c5_t", 2.8, 5.2, 3.0, 0.4, "الخوارج (الأزارقة)", size=16, bold=True)
text(sl, "!!c4_t", 7.53, 5.2, 3.0, 0.4, "الإباضية", size=16, bold=True)
b = shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, "!!quote", 1.2, 5.75, 10.93, 0.75, "18294A")
b.adjustments[0] = 0.3
text(sl, "!!quote_t", 1.4, 5.8, 10.53, 0.65,
     "من الخطأ العلمي البيّن والغلط المنهجي الفاحش إدراج الإباضية ضمن الخوارج",
     size=16, bold=True, color=GOLD)

exec(open(__file__.replace("build_deck.py", "part2.py"), encoding="utf-8").read())

# ---------------- transitions: Morph (fallback: fade) ----------------
MORPH = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
         'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
         '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" '
         'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p159">'
         '<p:transition spd="slow" p14:dur="1600"><p159:morph option="byObject"/></p:transition></mc:Choice>'
         '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>')
for i, s in enumerate(prs.slides):
    if i == 0: continue
    el = s._element
    anchor = el.find(qn("p:clrMapOvr"))
    if anchor is None: anchor = el.find(qn("p:cSld"))
    anchor.addnext(etree.fromstring(MORPH))

out = "/home/user/codex-skill/ibadi-presentation/عرض_المذهب_الإباضي.pptx"
prs.save(out); print(out)
