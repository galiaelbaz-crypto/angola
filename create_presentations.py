"""
4 מצגות PPTX מקצועיות - גרסה 2 עם עיצוב מלא
פונטים: Aharoni Bold / David Bold / Gisha / FrankRuehl
גרדיאנט רקע, הנפשות, מעברים, placeholder וידאו
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

# ── צבעים ──────────────────────────────────────────────────
BG1        = RGBColor(0x0D, 0x0D, 0x1A)  # כחול-שחור
BG2        = RGBColor(0x1A, 0x1A, 0x1A)  # אפור כהה
BG_HOOK1   = RGBColor(0x0D, 0x0D, 0x1A)
BG_HOOK2   = RGBColor(0x1A, 0x0D, 0x2E)  # סגול כהה
BG_PROOF1  = RGBColor(0x0A, 0x16, 0x28)  # כחול כהה
BG_CTA1    = RGBColor(0x10, 0x08, 0x1E)
CARD       = RGBColor(0x1E, 0x1E, 0x30)
CARD2      = RGBColor(0x16, 0x16, 0x26)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GRAY_L     = RGBColor(0xCC, 0xCC, 0xCC)
GRAY_M     = RGBColor(0x88, 0x88, 0x99)
ACCENT     = RGBColor(0x7B, 0x68, 0xEE)  # medium-slate-blue
ACCENT2    = RGBColor(0xB0, 0x9A, 0xFF)  # lavender
GOLD       = RGBColor(0xFF, 0xD7, 0x00)

# ── גופנים ─────────────────────────────────────────────────
F_TITLE    = 'Aharoni'          # כותרות ראשיות
F_SUB      = 'David'            # כותרות משניות
F_BODY     = 'Gisha'            # גוף
F_QUOTE    = 'FrankRuehl'       # ציטוטים
F_NUM      = 'Levenim MT'       # מספרים / labels

W = Inches(13.33)
H = Inches(7.5)

P_NS  = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS  = "http://schemas.openxmlformats.org/drawingml/2006/main"

# ══════════════════════════════════════════════════════════
#  UTILITIES
# ══════════════════════════════════════════════════════════

def hex2rgb(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

def set_grad_bg(slide, c1: RGBColor, c2: RGBColor, angle=16200000):
    fill = slide.background.fill
    fill.gradient()
    fill.gradient_angle = angle
    gs = fill.gradient_stops
    gs[0].position = 0.0
    gs[0].color.rgb = c1
    gs[1].position = 1.0
    gs[1].color.rgb = c2

def add_shadow(shape):
    spPr = shape._element.spPr
    eff = etree.SubElement(spPr, qn('a:effectLst'))
    shdw = etree.SubElement(eff, qn('a:outerShdw'))
    shdw.set('blurRad', '60000'); shdw.set('dist', '40000'); shdw.set('dir', '5400000')
    clr = etree.SubElement(shdw, qn('a:srgbClr')); clr.set('val', '000000')
    al  = etree.SubElement(clr,  qn('a:alpha'));   al.set('val', '70000')

def add_glow(shape, color_hex='7B68EE', rad=30000):
    spPr = shape._element.spPr
    eff = spPr.find(qn('a:effectLst'))
    if eff is None:
        eff = etree.SubElement(spPr, qn('a:effectLst'))
    glow = etree.SubElement(eff, qn('a:glow'))
    glow.set('rad', str(rad))
    clr = etree.SubElement(glow, qn('a:srgbClr')); clr.set('val', color_hex)
    al  = etree.SubElement(clr,  qn('a:alpha'));   al.set('val', '50000')

def add_transition(slide, t='fade', dur=500):
    xml = f'<p:transition xmlns:p="{P_NS}" spd="{"slow" if dur>600 else "med"}" advTm="0"><p:{t}/></p:transition>'
    slide._element.append(etree.fromstring(xml))

def rtl_para(p):
    pPr = p._p.get_or_add_pPr()
    pPr.set(qn('a:rtl'), '1')

def rtl_run(run, font, size, color, bold=False, italic=False):
    run.font.name  = font
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic= italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rPr.set(qn('a:lang'), 'he-IL')

def tb(slide, text, l, t, w, h,
       font=F_BODY, size=20, color=WHITE, bold=False,
       align=PP_ALIGN.RIGHT, italic=False, wrap=True):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf  = box.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    rtl_para(p)
    r   = p.add_run(); r.text = text
    rtl_run(r, font, size, color, bold, italic)
    return box

def rect(slide, l, t, w, h, fill_color, line_color=None, line_w=None):
    shp = slide.shapes.add_shape(1, l, t, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if line_color:
        shp.line.color.rgb = line_color
        if line_w: shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    return shp

def oval(slide, l, t, w, h, fill_color, alpha_pct=30):
    """מעגל / אליפסה — shape type 9"""
    shp = slide.shapes.add_shape(9, l, t, w, h)
    spPr = shp._element.spPr
    # gradient fill with transparency
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    shp.line.fill.background()
    # set alpha via XML on solid fill
    solidFill = spPr.find('.//' + qn('a:solidFill'))
    if solidFill is not None:
        srgb = solidFill.find(qn('a:srgbClr'))
        if srgb is None:
            srgb = solidFill.find(qn('a:sysClr'))
        if srgb is not None:
            al = etree.SubElement(srgb, qn('a:alpha'))
            al.set('val', str(alpha_pct * 1000))
    return shp

def grad_line(slide, l, t, w, h):
    """קו גרדיאנט"""
    shp = slide.shapes.add_shape(1, l, t, w, h)
    shp.fill.gradient()
    gs = shp.fill.gradient_stops
    gs[0].position = 0.0; gs[0].color.rgb = ACCENT
    gs[1].position = 1.0; gs[1].color.rgb = RGBColor(0x0D,0x0D,0x1A)
    shp.line.fill.background()
    return shp

# ── stage pill ─────────────────────────────────────────────
def stage_pill(slide, label):
    bg = rect(slide, Inches(0.5), Inches(0.25), Inches(2.0), Inches(0.38),
              RGBColor(0x2A,0x1A,0x4A), ACCENT, 0.8)
    tb(slide, label, Inches(0.55), Inches(0.28), Inches(1.9), Inches(0.32),
       font=F_NUM, size=11, color=ACCENT2, bold=True, align=PP_ALIGN.CENTER)

# ── deco circles ───────────────────────────────────────────
def deco_circles(slide):
    oval(slide, Inches(-1.0), Inches(-1.0), Inches(3.5), Inches(3.5), ACCENT, 12)
    oval(slide, Inches(11.0), Inches(5.5),  Inches(3.0), Inches(3.0), ACCENT, 8)

# ── accent bar (top) ───────────────────────────────────────
def top_bar(slide):
    grad_line(slide, 0, 0, W, Inches(0.07))

# ── side accent line ───────────────────────────────────────
def side_line(slide):
    shp = slide.shapes.add_shape(1, Inches(12.9), Inches(0.5), Inches(0.04), Inches(6.5))
    shp.fill.gradient()
    gs = shp.fill.gradient_stops
    gs[0].position = 0.0; gs[0].color.rgb = ACCENT
    gs[1].position = 1.0; gs[1].color.rgb = BG1
    shp.line.fill.background()

# ── progress dots ──────────────────────────────────────────
def progress_dots(slide, current, total):
    spacing = Inches(0.28)
    start = Inches(6.66) - (total * spacing) / 2
    for i in range(total):
        color = ACCENT if i == current else RGBColor(0x44,0x44,0x66)
        c = oval(slide, start + i*spacing, Inches(7.1), Inches(0.12), Inches(0.12), color, 100)

# ══════════════════════════════════════════════════════════
#  ANIMATION ENGINE
# ══════════════════════════════════════════════════════════

def build_timing_xml(entries):
    """
    entries = list of (shape_id, delay_ms, preset_id, auto)
      preset_id 10=fade, 2=fly-in-from-right, 1=appear
      auto=True → with prev / False → on click
    """
    anim_id = [10]
    def nid():
        anim_id[0] += 1
        return str(anim_id[0])

    child_pars = []
    for (sp_id, delay, preset, auto) in entries:
        ac = "withPrev" if auto else "clickEffect"
        d  = str(delay) if auto else "0"
        nc1, nc2, nc3, nc4 = nid(), nid(), nid(), nid()
        child_pars.append(f"""
        <p:par>
          <p:cTn id="{nc1}" fill="hold">
            <p:stCondLst><p:cond delay="{"indefinite" if not auto else d}"/></p:stCondLst>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{nc2}" presetID="{preset}" presetClass="entr"
                       presetSubtype="0" fill="hold" grpId="0"
                       nodeType="{ac}">
                  <p:stCondLst><p:cond delay="{d}"/></p:stCondLst>
                  <p:childTnLst>
                    <p:animEffect transition="in" filter="{"fade" if preset==10 else "wipe(right)"}">
                      <p:cBhvr>
                        <p:cTn id="{nc3}" dur="{300 if preset==10 else 400}"/>
                        <p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl>
                      </p:cBhvr>
                    </p:animEffect>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
        </p:par>""")

    inner = "\n".join(child_pars)
    xml = f"""<p:timing xmlns:p="{P_NS}" xmlns:a="{A_NS}">
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="whenNotActive" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>{inner}
              </p:childTnLst>
            </p:cTn>
            <p:prevCondLst><p:cond evt="onPrevClick" delay="0"><p:tn/></p:cond></p:prevCondLst>
            <p:nextCondLst><p:cond evt="onNextClick" delay="0"><p:tn/></p:cond></p:nextCondLst>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
</p:timing>"""
    return xml

def animate(slide, entries):
    try:
        timing_el = etree.fromstring(build_timing_xml(entries))
        slide._element.append(timing_el)
    except Exception as e:
        print(f"  [anim warn] {e}")

# ══════════════════════════════════════════════════════════
#  SLIDE BUILDERS
# ══════════════════════════════════════════════════════════

def slide_title(prs, layout, title, subtitle, note, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG_HOOK1, BG_HOOK2)
    top_bar(slide); deco_circles(slide)

    # large decorative text in background
    bg_t = tb(slide, "החלטה", Inches(-0.5), Inches(1.5), Inches(8), Inches(4),
              font=F_TITLE, size=160, color=RGBColor(0x22,0x18,0x44),
              bold=True, align=PP_ALIGN.RIGHT)

    t1 = tb(slide, title,    Inches(1), Inches(1.8), Inches(11.33), Inches(1.8),
            font=F_TITLE, size=54, bold=True, align=PP_ALIGN.RIGHT)
    t2 = tb(slide, subtitle, Inches(1), Inches(3.7), Inches(11.33), Inches(0.9),
            font=F_SUB, size=28, color=ACCENT2, align=PP_ALIGN.RIGHT)

    div = rect(slide, Inches(8), Inches(4.75), Inches(4.33), Inches(0.04), ACCENT)
    add_glow(div, '7B68EE', 20000)

    t3 = tb(slide, note, Inches(1), Inches(5.0), Inches(11.33), Inches(0.6),
            font=F_BODY, size=17, color=GRAY_M, align=PP_ALIGN.RIGHT)

    progress_dots(slide, idx, total)
    add_transition(slide, 'fade', 600)
    animate(slide, [
        (t1.shape_id, 0,   10, True),
        (t2.shape_id, 300, 10, True),
        (t3.shape_id, 500, 10, True),
    ])
    return slide


def slide_hook(prs, layout, title, content, idx, total, bg2=BG_HOOK2):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG_HOOK1, bg2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, "HOOK")

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.4),
            font=F_TITLE, size=38, bold=True, align=PP_ALIGN.RIGHT)

    box_bg = rect(slide, Inches(1), Inches(2.3), Inches(11.33), Inches(3.8),
                  CARD, ACCENT, 0.8)
    add_shadow(box_bg)

    # left accent stripe
    rect(slide, Inches(1), Inches(2.3), Inches(0.07), Inches(3.8), ACCENT)

    t2 = tb(slide, content, Inches(1.3), Inches(2.6), Inches(10.8), Inches(3.3),
            font=F_BODY, size=22, color=GRAY_L, align=PP_ALIGN.RIGHT)

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, [
        (t1.shape_id,    0,   10, True),
        (box_bg.shape_id,200, 10, True),
        (t2.shape_id,    400, 10, True),
    ])


def slide_story(prs, layout, title, story, lesson, stage_label, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG_HOOK1, BG_HOOK2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, stage_label)

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.1),
            font=F_TITLE, size=34, bold=True, align=PP_ALIGN.RIGHT)

    # quote box
    q_bg = rect(slide, Inches(1), Inches(2.0), Inches(11.33), Inches(3.2),
                RGBColor(0x18,0x14,0x30), ACCENT, 0.6)
    add_shadow(q_bg)
    tb(slide, '\u201C', Inches(11.8), Inches(2.0), Inches(0.8), Inches(1.0),
       font='Segoe UI', size=72, color=ACCENT, align=PP_ALIGN.LEFT)

    t2 = tb(slide, story, Inches(1.3), Inches(2.3), Inches(10.5), Inches(2.8),
            font=F_QUOTE, size=21, color=GRAY_L, italic=True, align=PP_ALIGN.RIGHT)

    # lesson bar
    l_bg = rect(slide, Inches(1), Inches(5.4), Inches(11.33), Inches(0.85),
                RGBColor(0x2A,0x1A,0x4A), ACCENT, 0.8)
    add_glow(l_bg, '7B68EE', 15000)
    tb(slide, lesson, Inches(1.3), Inches(5.5), Inches(10.8), Inches(0.65),
       font=F_SUB, size=22, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, [
        (t1.shape_id,  0,   10, True),
        (q_bg.shape_id,200, 10, True),
        (t2.shape_id,  350, 10, True),
        (l_bg.shape_id,500, 10, True),
    ])


def slide_bullets(prs, layout, title, items, stage_label, note, idx, total, bg2=BG2):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, bg2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, stage_label)

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.0),
            font=F_TITLE, size=34, bold=True, align=PP_ALIGN.RIGHT)

    grad_line(slide, Inches(1), Inches(1.85), Inches(11.33), Inches(0.04))

    anim_entries = [(t1.shape_id, 0, 10, True)]
    y = Inches(2.05)
    for i, (text, color) in enumerate(items):
        row_bg = rect(slide, Inches(1), y, Inches(11.33), Inches(0.72),
                      RGBColor(0x1A,0x1A,0x2E) if i%2==0 else CARD,
                      ACCENT if i==0 else None, 0.4 if i==0 else None)
        if i == 0: add_glow(row_bg, '7B68EE', 8000)

        # number badge
        badge = oval(slide, Inches(11.85), y + Inches(0.12), Inches(0.46), Inches(0.46),
                     ACCENT, 100)
        tb(slide, str(i+1), Inches(11.85), y + Inches(0.12), Inches(0.46), Inches(0.46),
           font=F_NUM, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        bx = tb(slide, text, Inches(1.2), y + Inches(0.1), Inches(10.5), Inches(0.6),
                font=F_BODY, size=20, color=color, align=PP_ALIGN.RIGHT)
        anim_entries.append((row_bg.shape_id, 0, 10, False))
        y += Inches(0.82)

    if note:
        nb = rect(slide, Inches(1), Inches(6.55), Inches(11.33), Inches(0.7),
                  RGBColor(0x14,0x0E,0x2A), ACCENT, 0.5)
        tb(slide, note, Inches(1.2), Inches(6.62), Inches(11.0), Inches(0.6),
           font=F_QUOTE, size=15, color=GRAY_L, italic=True, align=PP_ALIGN.RIGHT)

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, anim_entries)


def slide_three_cols(prs, layout, title, cols, stage_label, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, BG2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, stage_label)

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.0),
            font=F_TITLE, size=34, bold=True, align=PP_ALIGN.RIGHT)
    grad_line(slide, Inches(1), Inches(1.85), Inches(11.33), Inches(0.04))

    anim_entries = [(t1.shape_id, 0, 10, True)]
    cw = Inches(3.6); gap = Inches(0.27); sx = Inches(1.0)

    for i, (ctitle, cbody) in enumerate(cols):
        x = sx + i*(cw+gap)
        card = rect(slide, x, Inches(2.05), cw, Inches(4.6), CARD, ACCENT, 0.5)
        add_shadow(card)
        # top accent bar on card
        rect(slide, x, Inches(2.05), cw, Inches(0.06), ACCENT)
        # icon circle
        ic = oval(slide, x + Inches(1.45), Inches(2.15), Inches(0.7), Inches(0.7), ACCENT, 40)
        tb(slide, '✦', x + Inches(1.45), Inches(2.2), Inches(0.7), Inches(0.7),
           font='Segoe UI Symbol', size=18, color=ACCENT2, align=PP_ALIGN.CENTER)

        tb(slide, ctitle, x+Inches(0.15), Inches(3.0), cw-Inches(0.3), Inches(0.75),
           font=F_SUB, size=22, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
        tb(slide, cbody,  x+Inches(0.15), Inches(3.85), cw-Inches(0.3), Inches(2.7),
           font=F_BODY, size=18, color=GRAY_L, align=PP_ALIGN.RIGHT)
        anim_entries.append((card.shape_id, 0, 10, False))

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, anim_entries)


def slide_two_cols(prs, layout, title, lt, li, rt, ri, stage_label, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, BG2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, stage_label)

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.0),
            font=F_TITLE, size=34, bold=True, align=PP_ALIGN.RIGHT)
    grad_line(slide, Inches(1), Inches(1.85), Inches(11.33), Inches(0.04))

    anim_entries = [(t1.shape_id, 0, 10, True)]
    cw = Inches(5.4)

    # RIGHT col (positive)
    rc = rect(slide, Inches(7.0), Inches(2.0), cw, Inches(4.9), CARD, ACCENT, 0.7)
    add_shadow(rc); add_glow(rc, '7B68EE', 10000)
    rect(slide, Inches(7.0), Inches(2.0), cw, Inches(0.07), ACCENT)
    tb(slide, rt, Inches(7.2), Inches(2.15), Inches(5.0), Inches(0.7),
       font=F_SUB, size=24, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    ry = Inches(3.0)
    for itm in ri:
        tb(slide, '✓  ' + itm, Inches(7.2), ry, Inches(5.0), Inches(0.6),
           font=F_BODY, size=19, color=GRAY_L, align=PP_ALIGN.RIGHT)
        ry += Inches(0.72)

    # LEFT col (negative/neutral)
    lc = rect(slide, Inches(1.0), Inches(2.0), cw, Inches(4.9),
              RGBColor(0x18,0x18,0x28), GRAY_M, 0.4)
    add_shadow(lc)
    rect(slide, Inches(1.0), Inches(2.0), cw, Inches(0.07), GRAY_M)
    tb(slide, lt, Inches(1.2), Inches(2.15), Inches(5.0), Inches(0.7),
       font=F_SUB, size=24, bold=True, color=GRAY_M, align=PP_ALIGN.RIGHT)
    ly = Inches(3.0)
    for itm in li:
        tb(slide, '✗  ' + itm, Inches(1.2), ly, Inches(5.0), Inches(0.6),
           font=F_BODY, size=19, color=GRAY_M, align=PP_ALIGN.RIGHT)
        ly += Inches(0.72)

    anim_entries += [(lc.shape_id, 0, 10, False), (rc.shape_id, 200, 10, True)]
    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, anim_entries)


def slide_solution(prs, layout, title, subtitle, content, stage_label, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, RGBColor(0x15,0x0D,0x28))
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, stage_label)

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(1.3),
            font=F_TITLE, size=40, bold=True, align=PP_ALIGN.RIGHT)
    t2 = tb(slide, subtitle, Inches(1), Inches(2.15), Inches(11.33), Inches(0.7),
            font=F_SUB, size=26, color=ACCENT2, align=PP_ALIGN.RIGHT)
    grad_line(slide, Inches(1), Inches(2.95), Inches(11.33), Inches(0.04))

    box = rect(slide, Inches(1), Inches(3.1), Inches(11.33), Inches(2.9), CARD, ACCENT, 0.6)
    add_shadow(box)
    rect(slide, Inches(1), Inches(3.1), Inches(0.08), Inches(2.9), ACCENT)
    t3 = tb(slide, content, Inches(1.3), Inches(3.25), Inches(10.8), Inches(2.7),
            font=F_BODY, size=22, color=GRAY_L, align=PP_ALIGN.RIGHT)

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, [
        (t1.shape_id,  0,   10, True),
        (t2.shape_id,  300, 10, True),
        (box.shape_id, 500, 10, True),
        (t3.shape_id,  600, 10, True),
    ])


def slide_five_q(prs, layout, title, questions, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, BG2)
    top_bar(slide); side_line(slide); deco_circles(slide)
    stage_pill(slide, "APPLICATION")

    t1 = tb(slide, title, Inches(1), Inches(0.7), Inches(11.33), Inches(0.9),
            font=F_TITLE, size=30, bold=True, align=PP_ALIGN.RIGHT)

    anim_entries = [(t1.shape_id, 0, 10, True)]
    positions = [
        (Inches(9.55), Inches(1.75)),
        (Inches(5.5),  Inches(1.75)),
        (Inches(1.45), Inches(1.75)),
        (Inches(7.5),  Inches(4.3)),
        (Inches(3.2),  Inches(4.3)),
    ]
    qw = Inches(3.6); qh = Inches(2.3)

    for i, (num, qt, qb) in enumerate(questions[:5]):
        x, y = positions[i]
        card = rect(slide, x, y, qw, qh, CARD2, ACCENT, 0.5)
        add_shadow(card)
        # number badge
        nb = oval(slide, x+Inches(3.0), y+Inches(0.1), Inches(0.5), Inches(0.5), ACCENT, 100)
        tb(slide, num, x+Inches(3.0), y+Inches(0.1), Inches(0.5), Inches(0.5),
           font=F_NUM, size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        tb(slide, qt, x+Inches(0.12), y+Inches(0.12), qw-Inches(0.7), Inches(0.7),
           font=F_SUB, size=18, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
        tb(slide, qb, x+Inches(0.12), y+Inches(0.9), qw-Inches(0.25), Inches(1.3),
           font=F_BODY, size=15, color=GRAY_L, align=PP_ALIGN.RIGHT)
        anim_entries.append((card.shape_id, 0, 10, False))

    progress_dots(slide, idx, total)
    add_transition(slide, 'push', 400)
    animate(slide, anim_entries)


def slide_cta(prs, layout, title, cta_text, cta_main, bullets, idx, total):
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG_CTA1, RGBColor(0x18,0x0A,0x30))
    top_bar(slide); deco_circles(slide)
    stage_pill(slide, "NEXT STEP")

    t1 = tb(slide, title, Inches(1), Inches(0.75), Inches(11.33), Inches(0.9),
            font=F_TITLE, size=38, bold=True, align=PP_ALIGN.RIGHT)

    tb(slide, cta_text, Inches(1), Inches(1.8), Inches(11.33), Inches(0.6),
       font=F_SUB, size=22, color=ACCENT2, bold=True, align=PP_ALIGN.RIGHT)

    q_bg = rect(slide, Inches(1), Inches(2.55), Inches(11.33), Inches(1.3),
                RGBColor(0x22,0x14,0x44), ACCENT, 0.9)
    add_shadow(q_bg); add_glow(q_bg, '7B68EE', 20000)
    tb(slide, cta_main, Inches(1.2), Inches(2.7), Inches(11.0), Inches(1.1),
       font=F_QUOTE, size=22, color=WHITE, italic=True, align=PP_ALIGN.RIGHT)

    anim_entries = [(t1.shape_id,0,10,True),(q_bg.shape_id,300,10,True)]
    y = Inches(4.15)
    for b in bullets:
        dot = oval(slide, Inches(12.0), y+Inches(0.07), Inches(0.28), Inches(0.28), ACCENT, 100)
        bx = tb(slide, b, Inches(1.0), y, Inches(10.8), Inches(0.55),
                font=F_BODY, size=20, color=GRAY_L, align=PP_ALIGN.RIGHT)
        anim_entries.append((bx.shape_id, 0, 10, False))
        y += Inches(0.65)

    progress_dots(slide, idx, total)
    add_transition(slide, 'fade', 700)
    animate(slide, anim_entries)


def slide_video(prs, layout, topic, idx, total):
    """Placeholder שקף וידאו מקצועי"""
    slide = prs.slides.add_slide(layout)
    set_grad_bg(slide, BG1, RGBColor(0x10,0x10,0x22))
    top_bar(slide); deco_circles(slide)
    stage_pill(slide, "VIDEO")

    tb(slide, f'וידאו: {topic}', Inches(1), Inches(0.6), Inches(11.33), Inches(0.8),
       font=F_TITLE, size=32, bold=True, align=PP_ALIGN.RIGHT)

    # cinematic frame
    frame = rect(slide, Inches(1.8), Inches(1.65), Inches(9.73), Inches(4.55),
                 RGBColor(0x08,0x08,0x14), ACCENT, 1.2)
    add_shadow(frame); add_glow(frame, '7B68EE', 25000)

    # letterbox bars
    rect(slide, Inches(1.8), Inches(1.65), Inches(9.73), Inches(0.4), RGBColor(0,0,0))
    rect(slide, Inches(1.8), Inches(5.8),  Inches(9.73), Inches(0.4), RGBColor(0,0,0))

    # play button
    play = oval(slide, Inches(5.9), Inches(3.0), Inches(1.53), Inches(1.53), ACCENT, 90)
    add_glow(play, '7B68EE', 35000)
    tb(slide, '▶', Inches(5.9), Inches(3.05), Inches(1.53), Inches(1.4),
       font='Segoe UI Symbol', size=48, color=WHITE, align=PP_ALIGN.CENTER)

    tb(slide, 'הכנס כאן קטע וידאו', Inches(2), Inches(4.0), Inches(9.33), Inches(0.6),
       font=F_BODY, size=18, color=GRAY_M, align=PP_ALIGN.CENTER)

    # instructions
    inst = rect(slide, Inches(1), Inches(6.35), Inches(11.33), Inches(0.75),
                RGBColor(0x14,0x0E,0x24), ACCENT, 0.4)
    tb(slide, 'להוספת וידאו: Insert ← Video ← Video on My PC  |  או גרור קובץ וידאו לתוך המסגרת',
       Inches(1.2), Inches(6.45), Inches(11.0), Inches(0.6),
       font=F_BODY, size=13, color=GRAY_M, align=PP_ALIGN.CENTER)

    progress_dots(slide, idx, total)
    add_transition(slide, 'fade', 500)
    animate(slide, [(frame.shape_id, 0, 10, True), (play.shape_id, 300, 10, True)])

# ══════════════════════════════════════════════════════════
#  4 PRESENTATIONS
# ══════════════════════════════════════════════════════════

def make_prs():
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs, prs.slide_layouts[6]


def pres1():
    prs, L = make_prs()
    N = 12  # total slides
    slide_title(prs, L, "קבלת החלטות חכמה", "חוכמת היהדות כמדריך לחיים",
                "הרב משה זילברברג  |  מלגת נפש יהודי", 0, N)

    slide_hook(prs, L,
        "מתי לאחרונה קיבלת החלטה שהצטערת עליה?",
        "כולנו מקבלים עשרות החלטות ביום.\nרובן אוטומטיות. רובן מבוססות על משהו שלא בדקנו.\n\nמה אם הייתה שיטה — עתיקה, מוכחת — לקבל החלטות טובות יותר?",
        1, N)

    slide_bullets(prs, L, "הבעיה: 90% לא מה שחשבנו",
        [("90% מהחיים הם פרשנויות ומשמעויות — לא עובדות", WHITE),
         ("רק 10% מהחיים הם עובדות אמיתיות שאי אפשר לשנות", GRAY_L),
         ('הפרשנויות שלנו משנות את חיינו — לטוב ולרע', GRAY_L),
         ('בעל שם טוב: "הפרשנות שנותנים לאירוע — היא המציאות שלנו"', ACCENT2)],
        "PROBLEM",
        'בעל שם טוב על שאלת הצדיק: "שראה מציאות פעם כניהגינום ופעם כברכה"',
        2, N)

    slide_three_cols(prs, L, "הרגש שולט בהחלטות שלנו",
        [("המממד הרגשי", "החלטות מושפעות מאוד מהרגש. אדם במצב שלילי יקבל החלטה שתואמת את מצבו."),
         ("התניות ילדות", "חוויות הילדות משפיעות על התנהגותנו ועל קבלת ההחלטות לאורך כל חיינו."),
         ("חוויות עבר", "אנחנו תוצר של התניות שלנו: גנטיות, נפשיות וסביבתיות — כולן עיצבו אותנו.")],
        "PROBLEM", 3, N)

    slide_bullets(prs, L, "פסיכולוגיה של עבדים",
        [("פחד משינוי — חשש מהלא נודע מונע קבלת החלטות אמיצות", WHITE),
         ("אזור נוחות — העדפת המוכר והבטוח על פני צמיחה", GRAY_L),
         ('ראש קטן — הימנעות מאחריות ומדאגות, נוחות לשאת בעבד', GRAY_L),
         ('פרשת משפטים: "מי שבוחר להישאר עבד — זו בחירה אקטיבית"', ACCENT2)],
        "PROBLEM", None, 4, N)

    slide_video(prs, L, "פסיכולוגיה של קבלת החלטות — מחקר", 5, N)

    slide_solution(prs, L,
        "הפתרון מהיהדות: הבנת המשמעות",
        'כשאדם מבין "למה" — הכל משתנה',
        'כשאדם מבין את פעולותיו, היחס שלו אליהן משתנה לחלוטין.\nהבנת ה"למה" מאחורי כל פעולה — מספקת כוח, רצון והתמדה לתמיד.\n\nזהו אחד מסודות הקבלה: כל פעולה יש לה מטרה קוסמית.',
        "SOLUTION", 6, N)

    slide_three_cols(prs, L, "כלי 1: הבנת המשמעות",
        [("התמדה", "כשאדם מבין את הסיבה מאחורי הפעולה, הוא יתמיד בה לאורך זמן — גם כשקשה."),
         ("אנרגיה", "הבנת המשמעות מעניקה אנרגיה ועוצמה לביצוע. הגוף הולך אחרי המוח."),
         ("מיקוד", "כשיודעים למה, מבצעים את הפעולה בדיוק ובמיקוד רב יותר — ובתוצאות טובות יותר.")],
        "SOLUTION", 7, N)

    slide_two_cols(prs, L, "כלי 2: פרואקטיביות מול ריאקטיביות",
        "אנשים ריאקטיביים",
        ["מגיבים לאירועים במקום ליזום", "מחכים שדברים יקרו להם", 'נשארים ב"פסיכולוגיה של עבדים"'],
        "אנשים פרואקטיביים",
        ["יוזמים ויוצרים את מציאות חייהם", "מציבים מטרות ובוחנים התקדמות", "רוב המצליחים בעולם — פרואקטיביים"],
        "SOLUTION", 8, N)

    slide_bullets(prs, L, "כלי 3: מבחן המאמץ — לא התוצאה",
        [("בעולמות העליונים בוחנים את המאמץ — לא את התוצאה הסופית", WHITE),
         ("9.5 שניות — זמן הזוכה במדליית הזהב ב-100 מטר", GRAY_L),
         ("11.5 שניות — זמן המתחרה שהתגבר על מחלת הפוליו", GRAY_L),
         ("100% מאמץ — ההישג האמיתי נמדד בהתגברות על מכשולים", ACCENT2)],
        "SOLUTION",
        "כח המאמץ: אם אדם יתמיד כי הוא יודע שהמאמץ אינו לריק — הוא יראה תוצאות גם בעולמנו",
        9, N)

    slide_five_q(prs, L, "יישום: 5 שאלות מפתח לשאול את עצמך",
        [("1", "מהי מטרתי?",       "הבנת המשמעות העמוקה מאחורי הפעולה — מנביאה עוצמה והתמדה."),
         ("2", "מה הפרשנות שלי?",  "האם אני נותן פרשנות חיובית או שלילית לאירועים בחיי?"),
         ("3", "האם אני פרואקטיבי?","האם אני יוזם ויוצר את המציאות או רק מגיב לאירועים?"),
         ("4", "מה משפיע עליי?",   "האם רגשות, התניות או פחדים מכתיבים את בחירותיי?"),
         ("5", "איך אתמודד עם שינויים?", "האם יש לי אסטרטגיה להתמודד עם הדינמיות של החיים?")],
        10, N)

    slide_cta(prs, L, "קריאה לפעולה",
        "שאל שאלה אחת היום:",
        '"מה הפרשנות שאני נותן לאירוע הזה, ואיך אני יכול לבחור פרשנות טובה יותר?"',
        ["בחר אירוע אחד שקרה היום", "בדוק איזו פרשנות אתה נותן לו", "שאל: האם זו הפרשנות היחידה האפשרית?"],
        11, N)

    return prs


def pres2():
    prs, L = make_prs()
    N = 12
    slide_title(prs, L, "יעוד, בחירה וצדק", "עקרונות ההחלטה לפי היהדות",
                "הרב משה זילברברג  |  מלגת נפש יהודי", 0, N)

    slide_hook(prs, L,
        "9.5 שניות מול 11.5 שניות — מי הצליח יותר?",
        "במרוץ 100 מטר אולימפי:\nהזוכה במדליית הזהב — 9.5 שניות.\nהמתחרה שהתגבר על מחלת הפוליו — 11.5 שניות.\n\nלפי מה נמדדת הצלחה אמיתית?",
        1, N)

    slide_bullets(prs, L, "הבעיה: צדק שנסתר מעינינו",
        [("כולנו נולדנו לתוך נסיבות שאין לנו שליטה עליהן כלל", WHITE),
         ("יש אדם שנולד להורים הנכונים, באזור הנכון, עם הכישורים הנכונים", GRAY_L),
         ("ויש אדם שנולד בסביבה לא נכונה — איפה הצדק בזה?", GRAY_L),
         ("אם אין צדק — למה לנסות? למה לקבל החלטות בכלל?", ACCENT2)],
        "PROBLEM", None, 2, N)

    slide_solution(prs, L,
        "התשובה: יעוד האדם",
        "כל נשמה בחרה את סיבותיה לפני הירידה",
        "על פי הגאון מווילנה — הייעוד של האדם נמצא לפניו עוד מלפני לידתו.\nכל נשמה בוחרת את הנסיבות שלה לפני הירידה לעולם.\n\nאם נבין למה אנחנו במצב שבו אנחנו — נוכל להתמודד עם הכל.",
        "SOLUTION", 3, N)

    slide_three_cols(prs, L, "העולם הזה והעולמות העליונים",
        [("עולם העשייה", "העולם שלנו הוא הכי נמוך — עולם העשייה. מקום של מעשה ובחירה."),
         ("עולמות עליונים", "מעבר לעולמנו יש עולמות נוספים — יצירה, בריאה, אצילות — עולמות של אור."),
         ("אמצעי למטרה", "העולם שלנו אינו מטרה כשלעצמו — אלא אמצעי להגיע לעולמות העליונים.")],
        "SOLUTION", 4, N)

    slide_two_cols(prs, L, "מבחן המאמץ מול התוצאה",
        "בעולם שלנו",
        ["התוצאה קובעת — מי שלא עומד בקריטריונים נפסל", "אין ערך למאמץ ללא הצלחה", "מחפשים משהו אחר אם לא מצליחים"],
        "בעולמות העליונים",
        ["בוחנים את המאמץ — לא את התוצאה הסופית", "מעריכים את ההתגברות על מכשולים", "100% מאמץ = הצלחה מוחלטת"],
        "SOLUTION", 5, N)

    slide_video(prs, L, "סיפורי השראה — יעוד ואמונה", 6, N)

    slide_bullets(prs, L, "אמונה ביכולת להצליח",
        [("ספק עצמי — רבים רוצים להצליח אך לא מאמינים ביכולתם", WHITE),
         ("התמדה — המשך המאמץ למרות הקשיים מוביל להתקדמות", GRAY_L),
         ('אמונה — האמונה האמיתית ביכולת שלנו היא המפתח להצלחה', GRAY_L),
         ('"הבדל בין מי שרוצה להצליח ומצליח — רמת האמונה ביכולת"', ACCENT2)],
        "SOLUTION", None, 7, N)

    slide_bullets(prs, L, "דימוי עצמי והצלחה",
        [("אמונה ביכולת — ההבדל בין מי שמצליח למי שלא", WHITE),
         ("דימוי עצמי — לא מה שאני חושב שאני, אלא מה שאני חושב שאחרים חושבים שאני", GRAY_L),
         ("השפעת הסביבה — יש אנשים שבונים ערכם העצמי מאיך שהסביבה מסתכלת עליהם", GRAY_L),
         ("בחירת דרך — צריך לחיות מהאנרגיה של הסביבה, אך לא להפוך אותה לעיקר", ACCENT2)],
        "SOLUTION", None, 8, N)

    slide_bullets(prs, L, "הבנת הפנימיות של המצוות",
        [("לימוד תורה בעל פה — לימוד הקבלה מאפשר להבין את הפנימיות של המצוות", WHITE),
         ("עשיית מצוות ללא הבנה — יש אנשים שעושים מצוות אך אינם יודעים מה הן עושות", GRAY_L),
         ("הבנת הפנימיות — כשמבינים מה הפעולה עושה קוסמית — זה עולם אחר לגמרי", GRAY_L),
         ("אנרגיה וכוח — הבנת הפנימיות נותנת אנרגיה, כוח, רצון ואמביציה לפעול", ACCENT2)],
        "VALUE", None, 9, N)

    slide_bullets(prs, L, "לכבוש את הפסגה ולדעת לרדת ממנה",
        [("הצבת מטרה — בחירת הפסגה שאליה רוצים להגיע", WHITE),
         ("הטיפוס — המאמץ וההתמדה בדרך אל המטרה", GRAY_L),
         ("הפסגה — השגת המטרה וההצלחה", GRAY_L),
         ("הירידה — היכולת לנהל את ההצלחה ולהמשיך הלאה", ACCENT2)],
        "APPLICATION", None, 10, N)

    slide_cta(prs, L, "קריאה לפעולה",
        "בחר מצווה אחת השבוע:",
        "הבן את משמעותה הפנימית — מה היא עושה בעולמות העליונים ואיך היא מחברת אותך לייעודך.",
        ["בחר מצווה שאתה עושה באופן שגרתי", "למד על המשמעות הפנימית שלה", "שים לב לשינוי באנרגיה ובמוטיבציה"],
        11, N)

    return prs


def pres3():
    prs, L = make_prs()
    N = 11
    slide_title(prs, L, "החלטה אחת שתשנה הכל", "כשתבין למה — הכל ישתנה",
                "הרב משה זילברברג  |  מלגת נפש יהודי", 0, N)

    slide_story(prs, L,
        "הוא ביקש ממנו להוציא שולחן",
        'בעל החנות ביקש ממנהל שלו להוציא שולחן בוקר מהחנות.\nהמנהל עשה זאת — אבל בזמנים שונים, לפעמים שוכח לגמרי.\n\nבעל החנות שאל: "מה קרה?" — המנהל ענה: "לא הבנתי למה."',
        "כשאין משמעות — אין התמדה. זה החוק הבסיסי של ההתנהגות האנושית.",
        "HOOK", 1, N)

    slide_bullets(prs, L, "הבעיה: אנחנו עבדים לפרשנות שלנו",
        [("90% מהחלטותינו מבוססות על פרשנות — לא על עובדות", WHITE),
         ("אנחנו לא מגיבים למציאות — אנחנו מגיבים לפרשנות שלנו על המציאות", GRAY_L),
         ("רק 10% מהחיים הם עובדות אמיתיות שאי אפשר לשנות", GRAY_L),
         ("הפרשנות שלנו — יכולה לשנות הכל", ACCENT2)],
        "PROBLEM", None, 2, N)

    slide_three_cols(prs, L, "למה זה חשוב: פסיכולוגיה של עבדים",
        [("פחד משינוי", "חשש מהלא נודע מונע קבלת החלטות — נשארים בנוחות גם כשהיא מגבילה אותנו."),
         ("אזור נוחות", "העדפת המוכר והבטוח על פני צמיחה — בחירה בנוחות על פני פיתוח."),
         ("ראש קטן", "הימנעות מאחריות — נטייה להישאר ב'פסיכולוגיה של עבדים' ולא לצמוח.")],
        "WHY IT MATTERS", 3, N)

    slide_story(prs, L,
        "החיים דינמיים — מה שאנחנו היום לא בטוח שנהיה מחר",
        "גיל צעיר — רצון לכבוש את העולם, לחוות ולהכיר.\nגיל הביניים — שאיפה ליציבות, מעמד, משפחה ללא חובות.\nשינויים בדרך — לחצים, ילדים, התמודדויות חדשות וצרכים אחרים.",
        "מה שאנחנו היום — לא בטוח שנהיה מחר. יש זמנים אנרגטיים שונים, צרכים משתנים.",
        "WHY IT MATTERS", 4, N)

    slide_solution(prs, L,
        "הפתרון: כשמבינים את המשמעות — הכל משתנה",
        'הבנת "למה" → התמדה + מיקוד + אנרגיה',
        'כשאדם מבין את המשמעות של פעולותיו, הוא יתמיד בה לאורך זמן.\nהבנת ה"למה" מאחורי כל פעולה — מספקת כוח, רצון והתמדה לתמיד.\n\nזהו סוד ההצלחה האמיתית לפי חוכמת היהדות.',
        "SOLUTION", 5, N)

    slide_two_cols(prs, L, "בחר פרשנות חיובית — היה פרואקטיבי",
        "ריאקטיבי",
        ["מגיב לאירועים במקום ליזום", "מחכה שדברים יקרו לו", 'נשאר ב"פסיכולוגיה של עבדים"'],
        "פרואקטיבי",
        ["יוזם ויוצר מציאות חיים", "מציב מטרות ובוחן התקדמות", "רוב המצליחים בעולם — פרואקטיביים"],
        "SOLUTION", 6, N)

    slide_story(prs, L,
        "סוף הסיפור: המנהל הבין — והכל השתנה",
        'בעל החנות חזר ואמר למנהל: "אני מוציא את השולחן כי ההכנסות עלו ב-30% כשלקוחות נכנסים לחנות."\n\nמאותו יום ואילך — המנהל הוציא את השולחן מדי יום, בכל מזג אוויר, בכל מצב.',
        'כשהבין את המשמעות — הכל השתנה. הבנת ה"למה" שינתה את ההתנהגות לחלוטין.',
        "PROOF", 7, N)

    slide_bullets(prs, L, "הוכחה: דוגמת המירוץ האולימפי",
        [("9.5 שניות — זמן הזוכה במדליית הזהב ב-100 מטר", WHITE),
         ("11.5 שניות — זמן המתחרה שהתגבר על מחלת הפוליו", GRAY_L),
         ("100% מאמץ — ההישג האמיתי נמדד בהתגברות על מכשולים", GRAY_L),
         ("בעולמות העליונים: המאמץ הוא מה שנבחן — לא התוצאה", ACCENT2)],
        "PROOF",
        "אם אדם ימשיך להתאמץ כי יודע שהמאמץ אינו לריק — יראה תוצאות גם בעולמנו",
        8, N)

    slide_video(prs, L, "סיפורי השראה על קבלת החלטות", 9, N)

    slide_five_q(prs, L, "הצעד הבא: 5 שאלות לשאול את עצמך היום",
        [("1", "מהי המטרה?",         "הבנת המשמעות העמוקה מאחורי הפעולה — מנביאה עוצמה והתמדה."),
         ("2", "מה הפרשנות שלי?",    "האם אני נותן פרשנות חיובית או שלילית לאירועים בחיי?"),
         ("3", "האם אני פרואקטיבי?", "האם אני יוזם ויוצר את המציאות או רק מגיב לאירועים?"),
         ("4", "מה משפיע עליי?",     "האם רגשות, התניות או פחדים מכתיבים את בחירותיי?"),
         ("5", "איך מתמודד עם שינויים?", "האם יש לי אסטרטגיה להתמודד עם הדינמיות של החיים?")],
        10, N)

    return prs


def pres4():
    prs, L = make_prs()
    N = 11
    slide_title(prs, L, "הסוד שאף אחד לא מספר לך", "על קבלת החלטות לפי היהדות",
                "הרב משה זילברברג  |  מלגת נפש יהודי", 0, N)

    slide_story(prs, L,
        '"עד שהמוות יפריד בינינו" — באמת?',
        'בזוגיות אנו מתחייבים "עד שהמוות יפריד בינינו".\nמתחייבים לחיות עם אדם אחד לכל החיים — כשהחיים דינמיים לחלוטין.\nאנשים משתנים. צרכים משתנים. הנאות משתנות.\n\nכל שישי — יותר גירושים. הסיכוי להתגרש רק גדל.',
        "אז למה לקבל החלטה לכל החיים? ומה חוכמת היהדות אומרת על זה?",
        "HOOK", 1, N)

    slide_bullets(prs, L, "הבעיה: החיים דינמיים — ההחלטות נצחיות",
        [("אנשים משתנים, צרכים משתנים, הנאות משתנות — החיים לא עומדים", WHITE),
         ("החלטה שנראית נכונה היום — עשויה להיראות שונה לגמרי מחר", GRAY_L),
         ("אם אנחנו לא מבינים את עצמנו — איך נוכל לקבל החלטות נכונות?", GRAY_L),
         ("ואם החלטנו פעם — האם אנחנו כבולים לזה לנצח?", ACCENT2)],
        "PROBLEM", None, 2, N)

    slide_story(prs, L,
        "למה נולדנו לתוך נסיבות שלא בחרנו?",
        "יש אנשים שנולדים להורים הנכונים, באזור הנכון, עם הכישורים הנכונים.\nויש אנשים שנולדים בסביבה לא נכונה, עם נסיבות קשות.\n\nאיפה הצדק?",
        "אם אין צדק בעולם — למה לנסות? למה לקבל החלטות בכלל?",
        "WHY IT MATTERS", 3, N)

    slide_solution(prs, L,
        "יש תשובה — והיהדות מציעה אותה",
        "צדק בעולם וייעוד האדם",
        "על פי הגאון מווילנה: כל נשמה בוחרת את הנסיבות שלה לפני הירידה לעולם.\n\nאם נבין למה אנחנו חיים במצב שבו אנחנו נמצאים — נוכל להתמודד עם כל דבר.",
        "WHY IT MATTERS", 4, N)

    slide_three_cols(prs, L, "סוד הנישואין בקבלה",
        [("איחוד נשמות", "על פי הקבלה, סוד הנישואין הוא איחוד נשמות שהתפצלו בבריאת העולם."),
         ("תהליך מתמשך", "הזוגיות עוברת שלבים: מהתלהבות ראשונית לביטחון ולחיבור עמוק ואמיתי."),
         ("והיו לבשר אחד", "המטרה: לא רק הנאה משותפת, אלא חיבור עמוק — 'הרגל שבו כואבת כואבת'.")],
        "SOLUTION", 5, N)

    slide_two_cols(prs, L, "מבחן המאמץ: זה מה שנבחן",
        "בעולם שלנו",
        ["התוצאה קובעת הכל", "מאמץ ללא הצלחה לא נספר", "אם לא עומדים בקריטריונים — נפסלים"],
        "בעולמות העליונים",
        ["בוחנים את המאמץ — לא את התוצאה", "מתייחסים לאתגרים שעברת", "מעריכים את ההתגברות"],
        "SOLUTION", 6, N)

    slide_bullets(prs, L, "צדק בעולם — ייעוד האדם",
        [("לידה ללא שליטה — נולדנו לתוך נסיבות שאין לנו שליטה עליהן כלל", WHITE),
         ("שאלת הצדק — יש כאב לאנשים כי נראה שאין צדק בנסיבות הלידה", GRAY_L),
         ('הבנת ה"למה" — אם נבין למה אנחנו במצב הזה, נוכל להתמודד עם הכל', GRAY_L),
         ("ייעוד האדם — על פי הגאון מווילנה, כל נשמה בחרה את ייעודה מראש", ACCENT2)],
        "SOLUTION", None, 7, N)

    slide_video(prs, L, "זוגיות, יעוד ואמונה — סיפורי השראה", 8, N)

    slide_three_cols(prs, L, "הערכה עצמית אמיתית",
        [("ייחודיות", "אף אחד לא נולד עם אותן תכונות, חולשות, יצרים ומעלות כמוך — אתה ייחודי."),
         ("אי-השוואה", "אי אפשר לדעת אם אדם אחר היה מתמודד טוב יותר בנסיבות שלך."),
         ("חמלה", "במקום לשפוט אחרים, פתח חמלה והבנה לניסיונות שהם עוברים בחייהם.")],
        "PROOF", 9, N)

    slide_cta(prs, L, "הצעד הבא: שאל את עצמך כל בוקר",
        "שתי שאלות שישנו את יומך:",
        '"מה הייעוד שלי? ואיך ההחלטות שאני מקבל היום משרתות אותו?"',
        ["זהה את ייעודך האישי — מה הכישרון הייחודי שלך לעולם", "בחן כל החלטה בעיניים של הייעוד", "זכור: בעולמות העליונים, המאמץ הוא מה שנבחן"],
        10, N)

    return prs


# ══════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════

if __name__ == "__main__":
    OUT = r"c:\Users\ORLI\Desktop\הרצאות משה"
    files = [
        ("מצגת 1 - שלד מלא א v2.pptx", pres1),
        ("מצגת 2 - שלד מלא ב v2.pptx", pres2),
        ("מצגת 3 - סטוריטלינג א v2.pptx", pres3),
        ("מצגת 4 - סטוריטלינג ב v2.pptx", pres4),
    ]
    for fname, fn in files:
        print(f"בונה: {fname}")
        p = fn()
        p.save(f"{OUT}\\{fname}")
        print(f"  נשמר OK")
    print("\nהושלם! 4 מצגות מקצועיות נוצרו.")
