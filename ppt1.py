
"""
Travel Planning Research — Premium Presentation Generator
=========================================================
Run from anywhere (images are loaded from this script's folder):
    python ppt1.py

Output: travel_planning_research.pptx, saved next to this script
Requires: python-pptx  matplotlib  Pillow  numpy
    pip install python-pptx matplotlib Pillow numpy
"""

import os, io
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ═══════════════════════════════════════════════════════════════
#  DESIGN SYSTEM
# ═══════════════════════════════════════════════════════════════
W, H = 10.0, 5.625          # slide dims in inches

# Colour palette — RGB tuples
DNY = (13,  27,  42)         # dark navy   – hero bgs
MNY = (21,  52,  91)         # mid navy    – card/panel bgs
SKY = (14, 165, 233)         # sky blue    – accent
AMB = (245,158,  11)         # amber/gold  – highlights
TEA = ( 20,184, 166)         # teal        – supporting
COR = (239, 68,  68)         # coral       – pain points / warning
PUR = (139, 92, 246)         # purple      – discovery
GRN = ( 34,197,  94)         # green       – positive
LBG = (240,247, 255)         # light bg    – content slides
WHT = (255,255, 255)
TXT = ( 30, 41,  59)         # dark body text
SLT = (100,116, 139)         # slate muted
PSK = (224,242, 254)         # pale sky
PAM = (254,243, 199)         # pale amber

def rgb(t): return RGBColor(t[0], t[1], t[2])
def hx(t):  return '#{:02X}{:02X}{:02X}'.format(*t)

# ───────────────────────────────────────────────────
#  BACKGROUND HELPERS
# ───────────────────────────────────────────────────
def grad_buf(c1, c2, w=1600, h=900, mode='vertical'):
    """Pillow gradient → BytesIO PNG."""
    im  = Image.new('RGB', (w, h))
    dr  = ImageDraw.Draw(im)
    n   = h if mode == 'vertical' else w
    for i in range(n):
        t   = i / n
        col = tuple(int(c1[k] + (c2[k] - c1[k]) * t) for k in range(3))
        if mode == 'vertical':  dr.line([(0, i), (w, i)], fill=col)
        else:                    dr.line([(i, 0), (i, h)], fill=col)
    buf = io.BytesIO(); im.save(buf, 'PNG'); buf.seek(0)
    return buf

def bg_grad(slide, c1, c2=None, mode='vertical'):
    """Place gradient PNG as slide background (added first = bottom layer)."""
    c2  = c2 or tuple(min(255, x + 25) for x in c1)
    buf = grad_buf(c1, c2, mode=mode)
    slide.shapes.add_picture(buf, Inches(0), Inches(0),
                              width=Inches(W), height=Inches(H))

def bg_solid(slide, color):
    """Solid fill via slide.background."""
    bg = slide.background; bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color)

# ───────────────────────────────────────────────────
#  SHAPE HELPERS
# ───────────────────────────────────────────────────
def rect(slide, x, y, w, h, fill, line=None, radius=False):
    st = 5 if radius else 1
    s  = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    if line: s.line.color.rgb = rgb(line); s.line.width = Pt(1.5)
    else:    s.line.fill.background()
    return s

def oval_shape(slide, x, y, w, h, fill):
    s = slide.shapes.add_shape(9, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background(); return s

# ───────────────────────────────────────────────────
#  TEXT HELPERS
# ───────────────────────────────────────────────────
def tx(slide, text, x, y, w, h, sz=14, bold=False, italic=False,
        col=WHT, align='left', font='Calibri', wrap=True):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = (PP_ALIGN.CENTER if align in ('c','center') else
                   PP_ALIGN.RIGHT  if align in ('r','right')  else PP_ALIGN.LEFT)
    r = p.add_run(); r.text = text
    r.font.size = Pt(sz); r.font.bold = bold; r.font.italic = italic
    r.font.name = font;   r.font.color.rgb = rgb(col)
    return tb

def mtx(slide, items, x, y, w, h, wrap=True):
    """Multi-style text box. items = list of dicts with text/sz/bold/col/align/after."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    for i, d in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        al = d.get('align', 'left')
        p.alignment = (PP_ALIGN.CENTER if al in ('c','center') else
                       PP_ALIGN.RIGHT  if al in ('r','right')  else PP_ALIGN.LEFT)
        if d.get('after'):  p.space_after  = Pt(d['after'])
        if d.get('before'): p.space_before = Pt(d['before'])
        r = p.add_run(); r.text = d['text']
        r.font.size   = Pt(d.get('sz', 14))
        r.font.bold   = d.get('bold',   False)
        r.font.italic = d.get('italic', False)
        r.font.name   = d.get('font',   'Calibri')
        r.font.color.rgb = rgb(d.get('col', WHT))
    return tb

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def add_img(slide, path, x, y, w, h):
    """Add an image if it exists. Relative paths resolve from this script's folder."""
    if not path:
        return False
    full = path if os.path.isabs(str(path)) else os.path.join(BASE_DIR, str(path))
    if os.path.exists(full):
        slide.shapes.add_picture(full, Inches(x), Inches(y), Inches(w), Inches(h))
        return True
    print(f"  (image not found, using fallback: {path})")
    return False

# ───────────────────────────────────────────────────
#  CHART HELPERS
# ───────────────────────────────────────────────────
def cpng(fig, dpi=160):
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=dpi, bbox_inches='tight',
                facecolor='none', edgecolor='none', transparent=True)
    buf.seek(0); plt.close(fig); return buf

def apng(slide, buf, x, y, w, h):
    slide.shapes.add_picture(buf, Inches(x), Inches(y), Inches(w), Inches(h))

# ═══════════════════════════════════════════════════════════════
#  MATPLOTLIB CHARTS
# ═══════════════════════════════════════════════════════════════

def chart_effort_pie():
    """Where travellers spend their planning effort."""
    fig, ax = plt.subplots(figsize=(5.5, 4.5))
    labels = ['Destination\nResearch', 'Comparing\nOptions',
              'Itinerary\nPlanning', 'Agent\nComms', 'Booking']
    sizes  = [32, 24, 22, 14, 8]
    cols   = [hx(SKY), hx(AMB), hx(TEA), hx(PUR), hx(COR)]
    wedges, texts, atxts = ax.pie(
        sizes, labels=labels, colors=cols, autopct='%1.0f%%',
        startangle=140, pctdistance=0.77,
        wedgeprops={'linewidth': 3, 'edgecolor': 'white'},
        textprops={'fontsize': 10, 'color': 'white', 'fontweight': 'bold'}
    )
    for t in texts:   t.set_color('white');     t.set_fontsize(9)
    for a in atxts:   a.set_color('white');     a.set_fontweight('bold')
    ax.set_facecolor('none'); fig.patch.set_alpha(0)
    return cpng(fig)

def chart_frustration_bar():
    """Frustration levels across customer journey stages."""
    fig, ax = plt.subplots(figsize=(7.5, 4))
    stages = ['Inspiration', 'Research', 'Contact Agent',
              'Receive Itinerary', 'Verification', 'Revision Requests', 'Booking']
    scores = [3, 6, 5, 7, 9, 8, 7]
    cols   = [hx(GRN) if s < 4 else hx(AMB) if s < 7 else hx(COR) for s in scores]
    bars   = ax.barh(stages, scores, color=cols, edgecolor='none', height=0.55)
    ax.set_xlim(0, 11)
    for bar, sc in zip(bars, scores):
        ax.text(bar.get_width() + 0.2, bar.get_y() + bar.get_height() / 2,
                f'{sc}/10', va='center', ha='left',
                color='white', fontsize=10, fontweight='bold')
    ax.set_facecolor('none'); fig.patch.set_alpha(0)
    for sp in ['top','right']: ax.spines[sp].set_visible(False)
    for sp in ['bottom','left']: ax.spines[sp].set_color('#334155')
    ax.tick_params(axis='y', colors='white', labelsize=10)
    ax.tick_params(axis='x', colors='#64748B', labelsize=8)
    ax.set_xlabel('Frustration Level  (1 = low   10 = very high)',
                  color='#94A3B8', fontsize=9)
    ax.grid(axis='x', color='#334155', alpha=0.3, linestyle='--')
    legend_patches = [mpatches.Patch(color=hx(GRN), label='Low'),
                      mpatches.Patch(color=hx(AMB), label='Medium'),
                      mpatches.Patch(color=hx(COR), label='High')]
    lg = ax.legend(handles=legend_patches, loc='lower right',
                   framealpha=0, fontsize=9)
    plt.setp(lg.get_texts(), color='white')
    return cpng(fig)

def chart_emotion_journey():
    """Emotional arc across the customer journey."""
    stages   = ['Inspiration', 'Research', 'Contact\nAgent',
                'Receive\nItinerary', 'Verification', 'Revision\nRequests', 'Booking']
    emotions = [8.5, 6.0, 5.5, 4.5, 3.0, 2.5, 4.0]
    emo_lbl  = ['Excited', 'Curious', 'Hopeful',
                 'Uncertain', 'Frustrated', 'Uncomfortable', 'Anxious']
    fig, ax  = plt.subplots(figsize=(8.5, 3.8))
    xs = range(len(stages))

    # Shaded zones
    ax.axhspan(7, 10.5, alpha=0.08, color=hx(GRN))
    ax.axhspan(4.5, 7, alpha=0.07, color=hx(AMB))
    ax.axhspan(0, 4.5, alpha=0.08, color=hx(COR))

    ax.fill_between(xs, emotions, alpha=0.15, color=hx(SKY))
    ax.plot(xs, emotions, 'o-', color=hx(SKY), linewidth=3,
            markersize=11, markerfacecolor=hx(AMB),
            markeredgecolor='white', markeredgewidth=2, zorder=5)

    for i, (e, lbl) in enumerate(zip(emotions, emo_lbl)):
        yoff = 0.55 if i % 2 == 0 else -0.85
        ax.text(i, e + yoff, lbl, ha='center', fontsize=8.5,
                color='white', fontweight='bold')

    # Zone labels on right
    for y, lbl, col in [(8.75, 'Positive', hx(GRN)),
                         (5.75, 'Neutral',  hx(AMB)),
                         (2.25, 'Negative', hx(COR))]:
        ax.text(6.55, y, lbl, fontsize=8, color=col,
                fontweight='bold', ha='right', alpha=0.8)

    ax.set_xticks(xs); ax.set_xticklabels(stages, color='white', fontsize=9)
    ax.set_yticks([]); ax.set_ylim(0, 11)
    ax.set_facecolor('none'); fig.patch.set_alpha(0)
    for sp in ['top','right','left']: ax.spines[sp].set_visible(False)
    ax.spines['bottom'].set_color('#334155')
    ax.tick_params(axis='x', colors='white')
    return cpng(fig)

def chart_radar():
    """Competitive radar chart."""
    cats = ['Personali-\nzation', 'Trans-\nparency',
            'Flexibility', 'Trust', 'Discovery', 'Ease\nof Use']
    N    = len(cats)
    angs = [n / N * 2 * np.pi for n in range(N)] + [0]
    data = {'Travel Agents':    [4,3,2,5,2,4],
            'Online Platforms': [3,4,5,3,4,3],
            'Travel Blogs':     [5,3,4,3,5,3],
            'DIY Planning':     [5,5,5,4,5,2]}
    dcols= {k: v for k, v in zip(data, [hx(SKY),hx(AMB),hx(TEA),hx(PUR)])}

    fig, ax = plt.subplots(figsize=(5, 4.2),
                            subplot_kw=dict(projection='polar'))
    for name, vals in data.items():
        v = vals + vals[:1]
        ax.plot(angs, v, 'o-', lw=2.5, color=dcols[name],
                label=name, markersize=4)
        ax.fill(angs, v, alpha=0.09, color=dcols[name])

    ax.set_xticks(angs[:-1]); ax.set_xticklabels(cats, size=8, color='white')
    ax.set_yticklabels([]); ax.set_ylim(0, 5.5)
    ax.grid(color='#334155', alpha=0.5); ax.set_facecolor('none')
    ax.spines['polar'].set_color('#334155'); fig.patch.set_alpha(0)
    lg = ax.legend(loc='upper right', bbox_to_anchor=(1.55, 1.15),
                   fontsize=8, framealpha=0)
    plt.setp(lg.get_texts(), color='white')
    return cpng(fig)

def chart_segment_donut():
    """Customer segment doughnut."""
    fig, ax = plt.subplots(figsize=(4.5, 4))
    sizes  = [40, 35, 25]
    labels = ['Family\nTravelers 40%', 'Young\nTravelers 35%', 'Explorers 25%']
    cols   = [hx(SKY), hx(AMB), hx(TEA)]
    wedges, _, atxts = ax.pie(
        sizes, labels=labels, colors=cols, autopct='',
        startangle=90, pctdistance=0.0,
        wedgeprops=dict(width=0.55, edgecolor='white', linewidth=3),
        textprops={'color': 'white', 'fontsize': 9, 'fontweight': 'bold'}
    )
    ax.set_facecolor('none'); fig.patch.set_alpha(0)
    return cpng(fig)

def chart_gap_bars():
    """Severity vs. frequency of pain points."""
    fig, ax = plt.subplots(figsize=(7, 3.8))
    pain_pts = ['Limited Options', 'Comparison Difficulty',
                'Itinerary Revisions', 'Feeling Obligated', 'Price Transparency']
    severity  = [7, 8, 9, 7, 9]
    frequency = [9, 8, 7, 6, 8]
    x = np.arange(len(pain_pts))
    w = 0.38
    b1 = ax.bar(x - w/2, severity,  w, label='Severity',  color=hx(COR), edgecolor='none')
    b2 = ax.bar(x + w/2, frequency, w, label='Frequency', color=hx(PUR), edgecolor='none')
    ax.set_xticks(x); ax.set_xticklabels(pain_pts, color='white', fontsize=8.5,
                                           rotation=12, ha='right')
    ax.set_ylim(0, 11); ax.set_yticks([2,4,6,8,10])
    ax.tick_params(axis='y', colors='#94A3B8', labelsize=8)
    ax.set_facecolor('none'); fig.patch.set_alpha(0)
    for sp in ['top','right']: ax.spines[sp].set_visible(False)
    for sp in ['bottom','left']: ax.spines[sp].set_color('#334155')
    ax.grid(axis='y', color='#334155', alpha=0.3, linestyle='--')
    lg = ax.legend(framealpha=0, fontsize=9, loc='upper right')
    plt.setp(lg.get_texts(), color='white')
    ax.set_ylabel('Score (out of 10)', color='#94A3B8', fontsize=9)
    return cpng(fig)

# ═══════════════════════════════════════════════════════════════
#  SLIDE BUILDERS
# ═══════════════════════════════════════════════════════════════

# ── SLIDE 1  COVER ─────────────────────────────────────────────
def slide_cover(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])

    # --- gradient background ---
    bg_grad(sl, DNY, (25, 55, 100), mode='horizontal')

    # Right image panel overlay (dark rect so text is readable if image missing)
    rect(sl, 5.5, 0, 4.5, H, (10, 22, 38))
    add_img(sl, 'travel_hero.png', 5.55, 0.05, 4.35, 5.5)

    # Thin amber vertical divider
    rect(sl, 5.45, 0, 0.06, H, AMB)

    # Left content
    tx(sl, 'REIMAGINING THE', 0.4, 0.5, 5.0, 0.5,
        sz=13, bold=True, col=AMB, align='left')
    tx(sl, 'Travel Planning\nService', 0.4, 0.9, 5.0, 1.8,
        sz=38, bold=True, col=WHT, align='left', wrap=True)
    rect(sl, 0.4, 2.75, 2.5, 0.05, TEA)   # teal accent line
    tx(sl, 'Understanding Customer Experiences\nin Travel Planning',
        0.4, 2.9, 4.9, 1.0, sz=14, col=(186, 230, 253), italic=True)

    tx(sl, '▶  Research Milestone  |  UX Design Project',
        0.4, 4.05, 5.0, 0.4, sz=10, col=SLT)

    # Decorative amber circles bottom left
    for i, cx in enumerate([0.3, 0.65, 1.0]):
        oval_shape(sl, cx, 5.15, 0.2, 0.2, AMB if i == 1 else MNY)

    # Slide number label
    tx(sl, '01', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 2  PROBLEM STATEMENT ──────────────────────────────────
def slide_problem(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, DNY)

    # Header bar
    rect(sl, 0, 0, W, 1.0, MNY)
    tx(sl, 'THE PROBLEM', 0.4, 0.15, 5, 0.55, sz=28, bold=True, col=WHT)
    tx(sl, 'Why current solutions fall short', 5.5, 0.3, 4.0, 0.4,
        sz=12, col=SLT, align='r')

    # Left image
    rect(sl, 0.3, 1.15, 3.5, 3.5, MNY, radius=True)
    added = add_img(sl, 'travel_chaos.png', 0.32, 1.17, 3.46, 3.46)
    if not added:
        tx(sl, '😵\n\nOverwhelmed\nTraveler', 0.32, 1.5, 3.46, 2.8,
            sz=14, col=SLT, align='c')

    # Self Planning card
    rect(sl, 4.0, 1.15, 2.7, 3.5, MNY, radius=True)
    mtx(sl, [
        {'text': '⊙  Self Planning', 'sz': 14, 'bold': True, 'col': SKY,
         'after': 8},
        {'text': '× Time consuming',        'sz': 11, 'col': (186,230,253), 'after': 4},
        {'text': '× Information overload',  'sz': 11, 'col': (186,230,253), 'after': 4},
        {'text': '× Endless comparisons',   'sz': 11, 'col': (186,230,253), 'after': 4},
        {'text': '× No personal guidance',  'sz': 11, 'col': (186,230,253)},
    ], 4.15, 1.3, 2.4, 3.2)

    # Travel Agents card
    rect(sl, 6.9, 1.15, 2.8, 3.5, MNY, radius=True)
    mtx(sl, [
        {'text': '⊙  Travel Agents', 'sz': 14, 'bold': True, 'col': AMB,
         'after': 8},
        {'text': '× Limited recommendations',    'sz': 11, 'col': PAM, 'after': 4},
        {'text': '× Multiple comms rounds',      'sz': 11, 'col': PAM, 'after': 4},
        {'text': '× Lack of transparency',       'sz': 11, 'col': PAM, 'after': 4},
        {'text': '× Difficult to modify plans',  'sz': 11, 'col': PAM},
    ], 7.05, 1.3, 2.55, 3.2)

    # Core Problem callout
    rect(sl, 0.3, 4.82, 9.4, 0.72, (30, 90, 60), radius=True)
    tx(sl, '⚡  Core Problem:  Travel planning is fragmented, hard to personalise,\n'
           '       and leaves customers uncertain about making the best decisions.',
        0.45, 4.87, 9.0, 0.62, sz=11, col=WHT)
    tx(sl, '02', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 3  CUSTOMER SEGMENTS ──────────────────────────────────
def slide_segments(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    # Title bar
    rect(sl, 0, 0, W, 0.95, DNY)
    tx(sl, 'Primary Customer Segments', 0.4, 0.18, 7, 0.6,
        sz=26, bold=True, col=WHT)
    tx(sl, 'Three distinct traveller archetypes', 7.0, 0.25, 2.7, 0.45,
        sz=11, col=SLT, align='r')

    # Donut chart in header area
    donut = chart_segment_donut()

    seg_data = [
        {
            'icon': 'icon_family.png',
            'name': 'Family Travelers',
            'color': SKY,
            'char': ['Budget conscious', 'Multiple stakeholders',
                     'Need comfort & convenience'],
            'needs': ['Reliable recommendations', 'Efficient planning',
                      'Family-friendly options'],
        },
        {
            'icon': 'icon_youth.png',
            'name': 'Young Travelers',
            'color': AMB,
            'char': ['Flexible & adventurous', 'Experience driven',
                     'Research intensive'],
            'needs': ['Adventure & uniqueness', 'Greater customisation',
                      'Budget options'],
        },
        {
            'icon': 'icon_explorer.png',
            'name': 'Explorers',
            'color': TEA,
            'char': ['Seek authentic culture', 'Avoid tourist traps',
                     'Highly self-directed'],
            'needs': ['Hidden gems', 'Local experiences',
                      'Personalised routes'],
        },
    ]

    col_xs = [0.25, 3.55, 6.85]
    for i, (seg, cx) in enumerate(zip(seg_data, col_xs)):
        # Card background
        rect(sl, cx, 1.05, 3.1, 4.42, WHT, radius=True)
        # Coloured top band
        rect(sl, cx, 1.05, 3.1, 0.45, seg['color'], radius=True)

        # Icon
        icon_added = add_img(sl, seg['icon'], cx + 1.15, 1.15, 0.8, 0.8)
        if not icon_added:
            oval_shape(sl, cx + 1.2, 1.18, 0.7, 0.7, MNY)
            tx(sl, ['👨‍👩‍👧', '🎒', '🧭'][i], cx + 1.25, 1.22, 0.6, 0.55,
               sz=18, align='c', col=WHT)

        tx(sl, seg['name'], cx + 0.1, 2.05, 2.9, 0.45,
            sz=14, bold=True, col=TXT, align='c')

        # Characteristics
        tx(sl, 'CHARACTERISTICS', cx + 0.15, 2.58, 2.8, 0.28,
            sz=8, bold=True, col=seg['color'], align='c')
        for j, c_txt in enumerate(seg['char']):
            tx(sl, f'• {c_txt}', cx + 0.2, 2.88 + j * 0.32, 2.7, 0.28,
                sz=9.5, col=TXT)

        # Needs
        tx(sl, 'NEEDS', cx + 0.15, 3.85, 2.8, 0.28,
            sz=8, bold=True, col=seg['color'], align='c')
        for j, n_txt in enumerate(seg['needs']):
            tx(sl, f'✓ {n_txt}', cx + 0.2, 4.12 + j * 0.29, 2.7, 0.27,
                sz=9.5, col=TXT)

    tx(sl, '03', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 4  RESEARCH METHODOLOGY ───────────────────────────────
def slide_methodology(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    # Left dark panel
    rect(sl, 0, 0, 4.2, H, DNY)

    # Left content
    tx(sl, 'RESEARCH\nMETHODOLOGY', 0.3, 0.3, 3.5, 1.2,
        sz=22, bold=True, col=WHT)
    rect(sl, 0.3, 1.55, 1.8, 0.06, AMB)  # amber accent

    # Interview image
    rect(sl, 0.25, 1.75, 3.7, 2.4, MNY, radius=True)
    added = add_img(sl, 'research_interview.png', 0.27, 1.77, 3.66, 2.36)
    if not added:
        tx(sl, '🎙 User\nInterviews', 0.4, 2.3, 3.4, 1.4, sz=18,
            col=SLT, align='c')

    tx(sl, 'Interviews  ·  Forums  ·  Platforms  ·  Reviews',
        0.3, 4.25, 3.7, 0.4, sz=9.5, col=SLT, italic=True)

    # Right content — Primary Research
    rect(sl, 4.4, 0.2, 5.35, 1.55, WHT, radius=True)
    mtx(sl, [
        {'text': '🔍  Primary Research', 'sz': 13, 'bold': True, 'col': TXT,
         'after': 6},
        {'text': 'In-depth interviews with recent travellers', 'sz': 10,
         'col': SLT, 'after': 4},
        {'text': '• Planning process & decision making',  'sz': 10, 'col': TXT, 'after': 2},
        {'text': '• Use of travel agents & pricing concerns', 'sz': 10, 'col': TXT, 'after': 2},
        {'text': '• Trip customisation & personal preferences', 'sz': 10, 'col': TXT},
    ], 4.6, 0.3, 4.95, 1.4)

    # Secondary Research
    rect(sl, 4.4, 1.9, 5.35, 1.35, WHT, radius=True)
    mtx(sl, [
        {'text': '📚  Secondary Research', 'sz': 13, 'bold': True, 'col': TXT,
         'after': 6},
        {'text': '• Travel forums & online reviews', 'sz': 10, 'col': TXT, 'after': 2},
        {'text': '• Travel communities & Reddit threads', 'sz': 10, 'col': TXT, 'after': 2},
        {'text': '• Existing service platform analysis', 'sz': 10, 'col': TXT},
    ], 4.6, 2.0, 4.95, 1.2)

    # Assumptions
    rect(sl, 4.4, 3.4, 5.35, 2.05, (255,251,235), radius=True)
    mtx(sl, [
        {'text': '⚠  Assumptions Before Research', 'sz': 12, 'bold': True,
         'col': (146,100,6), 'after': 6},
        {'text': '• Customers mainly care about price', 'sz': 10,
         'col': (92,63,5), 'after': 2},
        {'text': '• Travel agents reduce planning stress', 'sz': 10,
         'col': (92,63,5), 'after': 2},
        {'text': '• More recommendations = more satisfaction', 'sz': 10,
         'col': (92,63,5), 'after': 2},
        {'text': '• Planning gets easier with an agent', 'sz': 10,
         'col': (92,63,5)},
    ], 4.6, 3.52, 5.0, 1.85)

    tx(sl, '04', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 5  PLANNING EFFORT CHART (EXTRA) ─────────────────────
def slide_effort_chart(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, MNY)

    tx(sl, 'Where Travellers Spend Their Planning Effort',
        0.4, 0.2, 9.2, 0.7, sz=26, bold=True, col=WHT, align='c')
    tx(sl, 'Planning is a 5× bigger burden than booking itself',
        0.4, 0.82, 9.2, 0.35, sz=13, col=(186,230,253), align='c', italic=True)

    # Big stat callout
    rect(sl, 0.3, 1.3, 2.8, 1.65, MNY, radius=True)
    tx(sl, '92%', 0.35, 1.38, 2.7, 0.9, sz=52, bold=True, col=AMB, align='c')
    tx(sl, 'effort before booking', 0.35, 2.15, 2.7, 0.4, sz=11,
        col=(186,230,253), align='c')

    rect(sl, 0.3, 3.1, 2.8, 1.4, MNY, radius=True)
    tx(sl, '67%', 0.35, 3.18, 2.7, 0.85, sz=52, bold=True, col=TEA, align='c')
    tx(sl, 'continue researching\nafter agent contact', 0.35, 3.9, 2.7, 0.55,
        sz=10, col=(186,230,253), align='c')

    # Pie chart
    pie = chart_effort_pie()
    apng(sl, pie, 3.3, 1.1, 6.3, 4.4)

    tx(sl, '05', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 6  KEY FINDINGS ───────────────────────────────────────
def slide_findings(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (15, 35, 65))

    # Header
    rect(sl, 0, 0, W, 1.0, MNY)
    tx(sl, '✦  KEY FINDINGS', 0.4, 0.22, 6, 0.6, sz=26, bold=True, col=WHT)
    tx(sl, '6 critical insights from traveller research', 6, 0.3, 3.6, 0.4,
        sz=11, col=SLT, align='r')

    findings = [
        ('01', 'Customers spend significantly\nmore effort planning than booking.',      SKY),
        ('02', 'Research continues even after\nreceiving agent recommendations.',        AMB),
        ('03', 'Travellers want personalisation,\nnot standardised packages.',           TEA),
        ('04', 'Customers value transparency\nas much as affordability.',                GRN),
        ('05', 'Attractions discovered via\nsocial media more than agencies.',           PUR),
        ('06', 'Customers lose control after\ninvolving a travel agent.',                COR),
    ]

    cols_x = [0.25, 3.42, 6.60]
    rows_y = [1.1, 3.1]

    for i, (num, text, col) in enumerate(findings):
        cx = cols_x[i % 3]
        cy = rows_y[i // 3]
        rect(sl, cx, cy, 3.0, 1.85, MNY, radius=True)
        # Coloured number badge
        oval_shape(sl, cx + 0.15, cy + 0.15, 0.55, 0.55, col)
        tx(sl, num, cx + 0.15, cy + 0.18, 0.55, 0.45,
            sz=13, bold=True, col=WHT, align='c')
        tx(sl, text, cx + 0.85, cy + 0.2, 2.05, 1.55,
            sz=11, col=(200,220,240), wrap=True)

    # social discovery image accent
    add_img(sl, 'social_discovery.png', 6.65, 3.12, 2.9, 1.82)

    tx(sl, '06', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 7  WHAT SURPRISED US ──────────────────────────────────
def slide_surprises(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    rect(sl, 0, 0, W, 0.95, DNY)
    tx(sl, '💡  What Surprised Us?', 0.4, 0.18, 9.2, 0.6,
        sz=26, bold=True, col=WHT, align='c')

    surprises = [
        ('Too Many  &  Too Few',
         'Customers frustrated by information overload online AND '
         'limited options from agents — both extremes fail them.',
         AMB),
        ('Emotional Pressure',
         'Travel planning creates obligation. Many feel trapped '
         'after investing time in agent conversations.',
         COR),
        ('Trust Erosion',
         'When customers discover significantly lower prices independently, '
         'trust in the agent collapses immediately.',
         SKY),
        ('Planning ≠ Booking',
         'The biggest frustration occurs during planning, '
         'not at the booking stage — a critical insight for design.',
         TEA),
    ]

    xs = [0.25, 5.15]
    ys = [1.1, 3.35]
    for i, (head, body, col) in enumerate(surprises):
        cx = xs[i % 2]; cy = ys[i // 2]
        rect(sl, cx, cy, 4.6, 2.0, WHT, radius=True)
        oval_shape(sl, cx + 0.18, cy + 0.18, 0.55, 0.55, col)
        tx(sl, '!', cx + 0.18, cy + 0.21, 0.55, 0.45,
            sz=18, bold=True, col=WHT, align='c')
        tx(sl, head, cx + 0.88, cy + 0.2, 3.55, 0.45,
            sz=13, bold=True, col=TXT)
        tx(sl, body, cx + 0.18, cy + 0.73, 4.25, 1.2,
            sz=10.5, col=SLT, wrap=True)

    tx(sl, '07', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 8  EMOTION JOURNEY CHART (EXTRA) ──────────────────────
def slide_emotion_chart(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (15, 35, 70))

    tx(sl, 'The Customer Emotional Journey', 0.4, 0.15, 9.2, 0.65,
        sz=28, bold=True, col=WHT, align='c')
    tx(sl, 'Emotion drops sharply at verification and revision — key intervention points',
        0.4, 0.75, 9.2, 0.38, sz=12, col=(186,230,253), align='c', italic=True)

    chart = chart_emotion_journey()
    apng(sl, chart, 0.25, 1.1, 9.5, 4.1)

    tx(sl, '08', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 9  CUSTOMER PERSONA ───────────────────────────────────
def slide_persona(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (20, 50, 90), mode='horizontal')

    # Right panel — light
    rect(sl, 4.3, 0, 5.7, H, (20, 42, 75))

    # Left: persona photo
    rect(sl, 0.25, 0.5, 3.7, 4.25, MNY, radius=True)
    added = add_img(sl, 'adit_persona.png', 0.28, 0.52, 3.64, 4.21)
    if not added:
        tx(sl, '👨‍🎓', 0.28, 1.4, 3.64, 2.5, sz=72, align='c', col=WHT)
        tx(sl, 'Adit, 21', 0.28, 3.7, 3.64, 0.6, sz=14, col=SLT,
            align='c', bold=True)

    # Name badge
    rect(sl, 0.25, 4.85, 3.7, 0.62, AMB, radius=True)
    tx(sl, 'Adit  •  21 yrs  •  Student  •  Plans with friends & family',
        0.35, 4.92, 3.6, 0.42, sz=11, bold=True, col=DNY, align='c')

    # Right: content
    tx(sl, 'PERSONA', 4.5, 0.18, 2, 0.38, sz=10, bold=True, col=AMB)
    tx(sl, 'Adit', 4.5, 0.45, 5.0, 0.7, sz=40, bold=True, col=WHT)
    rect(sl, 4.5, 1.2, 4.8, 0.04, TEA)

    # Goals
    rect(sl, 4.5, 1.35, 4.9, 1.45, (18, 45, 85), radius=True)
    mtx(sl, [
        {'text': '🎯  Goals', 'sz': 12, 'bold': True, 'col': TEA, 'after': 5},
        {'text': '✓  Best value for money', 'sz': 10, 'col': (186,230,253), 'after': 3},
        {'text': '✓  Unique, memorable experiences', 'sz': 10, 'col': (186,230,253), 'after': 3},
        {'text': '✓  Freedom to customise every detail', 'sz': 10, 'col': (186,230,253)},
    ], 4.65, 1.45, 4.6, 1.3)

    # Frustrations
    rect(sl, 4.5, 2.9, 4.9, 1.55, (50, 20, 25), radius=True)
    mtx(sl, [
        {'text': '⚡  Frustrations', 'sz': 12, 'bold': True, 'col': COR, 'after': 5},
        {'text': '✗  Limited options from agents', 'sz': 10, 'col': (253,186,186), 'after': 3},
        {'text': '✗  Hidden markups & price opacity', 'sz': 10, 'col': (253,186,186), 'after': 3},
        {'text': '✗  Constant itinerary revisions', 'sz': 10, 'col': (253,186,186), 'after': 3},
        {'text': '✗  Difficulty comparing alternatives', 'sz': 10, 'col': (253,186,186)},
    ], 4.65, 3.0, 4.6, 1.4)

    # Quote
    rect(sl, 4.5, 4.56, 4.9, 0.94, (12, 30, 58), radius=True)
    tx(sl, '"The more I researched, the more I felt the\nitinerary should change — but changing it\nrepeatedly became exhausting."',
        4.62, 4.63, 4.65, 0.83, sz=9.5, italic=True, col=PAM)

    tx(sl, '09', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 10  CUSTOMER JOURNEY MAP ──────────────────────────────
def slide_journey(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    rect(sl, 0, 0, W, 0.95, DNY)
    tx(sl, '🗺  Customer Journey Map', 0.4, 0.18, 9.2, 0.6,
        sz=24, bold=True, col=WHT)

    stages = [
        ('💫', 'Inspiration',   'Instagram\nYouTube',      'Too many\npossibilities',     GRN,  'Excited'),
        ('🔍', 'Research',      'Google\nBlogs',            'Information\noverload',        SKY,  'Curious'),
        ('📞', 'Contact Agent', 'Travel Agency',            'Repeated\nexplanations',       AMB,  'Hopeful'),
        ('📋', 'Itinerary',     'Agent Recs',               'Limited\noptions given',       PUR,  'Uncertain'),
        ('🔎', 'Verification',  'Booking Sites',            'Price\ndifferences found',     COR,  'Frustrated'),
        ('✏', 'Revisions',     'Agent Chat',               'Hard to change\nitinerary',    COR,  'Uncomfortable'),
        ('💳', 'Booking',       'Payment',                  'Doubts about\nfinal choice',   AMB,  'Anxious'),
    ]

    col_w = 9.55 / 7
    for i, (icon, stage, touch, pain, col, emo) in enumerate(stages):
        cx = 0.22 + i * col_w

        # Stage header
        oval_shape(sl, cx + 0.12, 1.05, 0.9, 0.9, col)
        tx(sl, icon, cx + 0.12, 1.1, 0.9, 0.75, sz=20, align='c', col=WHT)

        tx(sl, stage, cx + 0.0, 2.05, 1.1, 0.45, sz=9.5, bold=True,
            col=TXT, align='c')

        # Emotion pill
        rect(sl, cx + 0.05, 2.54, 1.0, 0.32, col, radius=True)
        tx(sl, emo, cx + 0.05, 2.57, 1.0, 0.26, sz=8, bold=True,
            col=WHT, align='c')

        # Touchpoint box
        rect(sl, cx + 0.02, 2.95, 1.1, 0.75, WHT, radius=True)
        tx(sl, touch, cx + 0.05, 2.98, 1.04, 0.69, sz=8,
            col=TXT, align='c')

        # Pain point box
        rect(sl, cx + 0.02, 3.82, 1.1, 0.82, (255,235,235), radius=True)
        tx(sl, pain, cx + 0.05, 3.87, 1.04, 0.72, sz=7.5,
            col=(120,20,20), align='c')

    # Column headers
    for lbl, y in [('STAGE', 2.05), ('EMOTION', 2.57),
                    ('TOUCHPOINT', 3.05), ('PAIN POINT', 3.9)]:
        tx(sl, lbl, 0.02, y + 0.03, 0.18, 0.28, sz=7, bold=True,
            col=SLT, align='c')

    # Journey arrow
    for i in range(6):
        cx = 0.22 + (i + 0.82) * col_w
        tx(sl, '›', cx + 0.35, 1.3, 0.3, 0.45, sz=22, col=SLT, align='c')

    tx(sl, '10', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 11  MOMENTS OF TRUTH ──────────────────────────────────
def slide_moments(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, MNY)

    rect(sl, 0, 0, W, 0.95, (10, 30, 60))
    tx(sl, '⭐  Moments of Truth', 0.4, 0.18, 9.2, 0.6,
        sz=26, bold=True, col=WHT)

    moments = [
        ('1', 'Receiving the itinerary',
         '"Are these really the best options available for me?"', AMB),
        ('2', 'Finding alternatives online',
         '"Why wasn\'t this option shown to me by the agent?"', SKY),
        ('3', 'Discovering price differences',
         '"Am I being charged fairly? Is there a hidden markup?"', COR),
        ('4', 'Making the final booking',
         '"Did I make the right choice? Could I have done better?"', TEA),
    ]

    xs = [0.25, 5.15]; ys = [1.1, 3.35]
    for i, (num, title, quote, col) in enumerate(moments):
        cx = xs[i % 2]; cy = ys[i // 2]
        rect(sl, cx, cy, 4.65, 2.05, MNY, radius=True)
        oval_shape(sl, cx + 0.18, cy + 0.18, 0.62, 0.62, col)
        tx(sl, num, cx + 0.18, cy + 0.22, 0.62, 0.48,
            sz=22, bold=True, col=WHT, align='c')
        tx(sl, title, cx + 0.95, cy + 0.2, 3.55, 0.45,
            sz=13, bold=True, col=WHT)
        rect(sl, cx + 0.18, cy + 0.77, 4.3, 0.04, col)
        tx(sl, quote, cx + 0.18, cy + 0.9, 4.3, 1.0,
            sz=10.5, col=PAM, italic=True, wrap=True)

    tx(sl, '11', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 12  PAIN POINTS & SERVICE GAPS ─────────────────────────
def slide_painpoints(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    rect(sl, 0, 0, W, 0.95, DNY)
    tx(sl, '⚡  Pain Points & Service Gaps', 0.4, 0.18, 9.2, 0.6,
        sz=24, bold=True, col=WHT)

    pairs = [
        ('Limited recommendations',        'Restricted discovery'),
        ('Difficulty comparing options',   'Lack of transparency'),
        ('Repeated itinerary revisions',   'High iteration friction'),
        ('Obligation to continue agent',   'Psychological switching cost'),
        ('Better options found elsewhere', 'Information asymmetry'),
    ]

    # Column headers
    rect(sl, 0.25, 1.05, 4.5, 0.4, (30, 50, 90), radius=True)
    tx(sl, '⚡  Pain Points', 0.35, 1.1, 4.3, 0.3, sz=12, bold=True, col=COR)
    rect(sl, 5.3, 1.05, 4.45, 0.4, (10, 60, 50), radius=True)
    tx(sl, '◎  Service Gaps', 5.4, 1.1, 4.25, 0.3, sz=12, bold=True, col=TEA)

    # Connector arrow
    tx(sl, '→', 4.78, 2.8, 0.4, 0.45, sz=22, col=AMB, align='c')

    for i, (pain, gap) in enumerate(pairs):
        y = 1.55 + i * 0.72
        # Pain point
        rect(sl, 0.25, y, 4.45, 0.62, WHT, radius=True)
        oval_shape(sl, 0.35, y + 0.09, 0.4, 0.4, (255, 220, 220))
        tx(sl, '✗', 0.35, y + 0.1, 0.4, 0.35, sz=13, col=COR, align='c', bold=True)
        tx(sl, pain, 0.85, y + 0.12, 3.75, 0.38, sz=10.5, col=TXT)
        # Gap
        rect(sl, 5.25, y, 4.45, 0.62, WHT, radius=True)
        oval_shape(sl, 5.35, y + 0.09, 0.4, 0.4, (200, 245, 240))
        tx(sl, '→', 5.35, y + 0.1, 0.4, 0.35, sz=13, col=TEA, align='c', bold=True)
        tx(sl, gap, 5.85, y + 0.12, 3.75, 0.38, sz=10.5, col=TXT)

    # Icons
    add_img(sl, 'icon_trust.png',   3.85, 2.25, 0.55, 0.55)
    add_img(sl, 'icon_search.png',  3.85, 3.0,  0.55, 0.55)
    add_img(sl, 'icon_compare.png', 3.85, 3.75, 0.55, 0.55)

    tx(sl, '12', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 13  FRUSTRATION CHART (EXTRA) ────────────────────────
def slide_frustration_chart(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, MNY)

    tx(sl, 'Frustration Across the Customer Journey',
        0.4, 0.15, 9.2, 0.65, sz=27, bold=True, col=WHT, align='c')
    tx(sl, 'Verification and Revision stages generate the highest friction',
        0.4, 0.75, 9.2, 0.38, sz=12, col=(186,230,253), align='c', italic=True)

    chart = chart_frustration_bar()
    apng(sl, chart, 0.2, 1.05, 9.6, 4.35)

    # Legend callout
    rect(sl, 7.3, 1.15, 2.35, 0.95, (10, 30, 60), radius=True)
    tx(sl, '🟢 Low  (1–4)\n🟡 Medium  (5–6)\n🔴 High  (7–10)',
        7.4, 1.22, 2.2, 0.82, sz=9.5, col=WHT)

    tx(sl, '13', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 14  COMPETITIVE ANALYSIS ──────────────────────────────
def slide_competitive(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (15, 35, 70))

    rect(sl, 0, 0, W, 0.95, (10, 30, 60))
    tx(sl, '📊  Competitive Analysis', 0.4, 0.18, 9.2, 0.6,
        sz=26, bold=True, col=WHT)

    # Table: left side
    headers   = ['Alternative', 'Strength', 'Limitation']
    rows_data = [
        ('Travel Agents',    'Human expertise\n& relationship',    'Limited transparency\n& options'),
        ('Online Platforms', 'Large inventory\n& price compare',   'Overwhelming choices\n& impersonal'),
        ('Travel Blogs',     'Real inspiration\n& storytelling',   'Not personalised\n& outdated info'),
        ('DIY Planning',     'Full control\n& flexibility',        'Very time intensive\n& stressful'),
    ]
    row_cols = [MNY, (18, 45, 90), MNY, (18, 45, 90)]
    hdr_cols = [SKY, TEA, COR]

    # Header
    for j, (hdr, hcol) in enumerate(zip(headers, hdr_cols)):
        col_x = [0.22, 2.2, 3.8]
        col_w = [1.9, 1.55, 1.8]
        rect(sl, col_x[j], 1.0, col_w[j], 0.4, hcol, radius=False)
        tx(sl, hdr, col_x[j] + 0.05, 1.05, col_w[j] - 0.1, 0.3,
            sz=10, bold=True, col=WHT, align='c')

    for i, (alt, strength, limit) in enumerate(rows_data):
        y = 1.45 + i * 0.95
        rect(sl, 0.22, y, 5.6, 0.88, row_cols[i])
        tx(sl, alt,      0.27, y + 0.08, 1.85, 0.72, sz=10, bold=True, col=WHT)
        tx(sl, strength, 2.25, y + 0.08, 1.5,  0.72, sz=9.5, col=(186,230,253))
        tx(sl, limit,    3.85, y + 0.08, 1.85, 0.72, sz=9.5, col=(253,186,186))

    # Radar chart on right
    radar = chart_radar()
    apng(sl, radar, 5.8, 0.9, 3.9, 4.0)

    # Key insight
    rect(sl, 0.22, 5.2, 5.55, 0.35, (25, 80, 60), radius=True)
    tx(sl, '💡  No current solution balances: Personalisation · Transparency · Flexibility · Trust · Discovery',
        0.32, 5.23, 5.3, 0.28, sz=9, col=WHT, bold=True)

    tx(sl, '14', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 15  PROPOSED SERVICE CONCEPT ──────────────────────────
def slide_concept(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (10, 25, 55))

    # Hero image on right half
    rect(sl, 5.0, 0, 5.0, H, (8, 20, 45))
    add_img(sl, 'future_platform.png', 5.05, 0.05, 4.9, 5.52)

    # Overlay gradient (left → transparent on right)
    left_overlay = grad_buf(DNY, (13, 27, 42, ), w=800, h=900, mode='horizontal')
    # (use left side solid to avoid overlap issue)
    rect(sl, 0, 0, 5.0, H, DNY)

    # Content left
    tx(sl, 'PROPOSED', 0.4, 0.25, 4.4, 0.38, sz=11, bold=True, col=AMB)
    tx(sl, 'Service Concept', 0.4, 0.55, 4.5, 0.9, sz=30, bold=True, col=WHT)
    rect(sl, 0.4, 1.5, 3.5, 0.05, TEA)

    tx(sl, 'A traveller-first planning platform that enables:',
        0.4, 1.65, 4.4, 0.4, sz=11, col=(186,230,253), italic=True)

    features = [
        (SKY, '🗂', 'Explore options independently'),
        (AMB, '⚖', 'Compare alternatives transparently'),
        (TEA, '✏', 'Continuously modify itineraries'),
        (PUR, '🌟', 'Discover based on personal preferences'),
        (GRN, '🤖', 'Receive intelligent planning assistance'),
    ]
    for i, (col, icon, text) in enumerate(features):
        y = 2.15 + i * 0.58
        oval_shape(sl, 0.4, y, 0.4, 0.4, col)
        tx(sl, icon, 0.4, y + 0.03, 0.4, 0.32, sz=14, align='c', col=WHT)
        tx(sl, text, 0.9, y + 0.06, 3.9, 0.36, sz=11.5, col=WHT)

    # Principle footer
    rect(sl, 0.4, 5.1, 4.35, 0.42, AMB, radius=True)
    tx(sl, 'Principle: The customer remains in control throughout the journey.',
        0.52, 5.15, 4.12, 0.32, sz=10, bold=True, col=DNY)

    tx(sl, '15', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 16  KEY LEARNINGS ─────────────────────────────────────
def slide_learnings(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_solid(sl, LBG)

    rect(sl, 0, 0, W, 0.95, DNY)
    tx(sl, '🧠  Key Learnings', 0.4, 0.18, 9.2, 0.6, sz=26, bold=True, col=WHT)

    learnings = [
        ('01', 'Decision-\nMaking\nProblem',
         'Travel planning is primarily a decision-making challenge,\nnot a booking problem.',
         SKY),
        ('02', 'Confidence\n& Clarity',
         'Customers seek confidence and transparency more\nthan additional options.',
         AMB),
        ('03', 'Pre-Trans-\naction Pain',
         'The biggest frustrations occur before any transaction,\nnot during the booking.',
         TEA),
    ]

    for i, (num, head, body, col) in enumerate(learnings):
        cx = 0.25 + i * 3.2
        rect(sl, cx, 1.1, 3.05, 4.35, WHT, radius=True)
        # Big number
        tx(sl, num, cx + 0.15, 1.25, 0.9, 0.9, sz=38, bold=True, col=col)
        rect(sl, cx + 0.15, 2.2, 2.7, 0.05, col)
        tx(sl, head, cx + 0.15, 2.35, 2.75, 0.9,
            sz=16, bold=True, col=TXT, wrap=True)
        tx(sl, body, cx + 0.15, 3.35, 2.75, 1.9,
            sz=11, col=SLT, wrap=True)

    tx(sl, '16', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=SLT, align='r')

# ── SLIDE 17  WHAT DID WE DISCOVER ──────────────────────────────
def slide_discoveries(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, MNY)

    rect(sl, 0, 0, W, 0.95, (10, 30, 60))
    tx(sl, '🔭  What Did We Discover That We Didn\'t Know Before?',
        0.4, 0.18, 9.2, 0.6, sz=21, bold=True, col=WHT)

    discoveries = [
        ('Paradox of Choice',
         'Customers feel trapped between too much information online '
         'and too few recommendations from agents.', PUR),
        ('Emotional Obligation',
         'The planning process creates psychological pressure and a '
         'sense of obligation toward the agent.', COR),
        ('Revision Fatigue',
         'Repeated itinerary changes are a major, underestimated '
         'source of frustration.', AMB),
        ('Trust Fragility',
         'Trust breaks quickly when customers independently discover '
         'significantly different pricing.', SKY),
        ('Control Paradox',
         'Customers want guidance yet fiercely want to retain '
         'control of every planning decision.', TEA),
    ]

    col_xs  = [0.25, 3.95, 7.65, 0.25, 3.95]
    row_ys  = [1.1, 1.1, 1.1, 3.4, 3.4]
    widths  = [3.5, 3.5, 2.1, 3.5, 3.5]

    for i, (title, body, col) in enumerate(discoveries):
        cx = col_xs[i]; cy = row_ys[i]; cw = widths[i]
        rect(sl, cx, cy, cw, 2.1, MNY, radius=True)
        oval_shape(sl, cx + 0.15, cy + 0.18, 0.5, 0.5, col)
        tx(sl, str(i + 1), cx + 0.15, cy + 0.21, 0.5, 0.4,
            sz=15, bold=True, col=WHT, align='c')
        tx(sl, title, cx + 0.78, cy + 0.18, cw - 0.9, 0.38,
            sz=12, bold=True, col=WHT)
        tx(sl, body, cx + 0.18, cy + 0.68, cw - 0.3, 1.3,
            sz=10, col=(186,220,253), wrap=True)

    tx(sl, '17', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 18  NEXT STEPS ────────────────────────────────────────
def slide_nextsteps(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, (20, 50, 95))

    rect(sl, 0, 0, W, 0.95, (10, 30, 65))
    tx(sl, '🚀  What Would We Investigate Next?',
        0.4, 0.18, 9.2, 0.6, sz=24, bold=True, col=WHT)

    next_steps = [
        (SKY, '1', 'Interview More Travellers',
         'Expand sample size and diversity across age groups, income brackets, '
         'and trip types to validate current findings.'),
        (AMB, '2', 'Study Agent Workflows',
         'Map the travel agent\'s internal process to identify friction points '
         'and understand how recommendations are generated.'),
        (TEA, '3', 'Understand Pricing & Commission',
         'Investigate pricing models, agent commissions, and how incentives '
         'might conflict with customer interests.'),
        (PUR, '4', 'Validate Transparency Concerns',
         'Conduct a larger quantitative study on pricing transparency and its '
         'impact on customer trust and satisfaction.'),
        (GRN, '5', 'Reduce Planning Friction',
         'Prototype low-fidelity solutions to test whether guided discovery '
         'can reduce frustration without eliminating customer control.'),
    ]

    for i, (col, num, title, body) in enumerate(next_steps):
        y = 1.1 + i * 0.88
        # Number circle
        oval_shape(sl, 0.25, y + 0.14, 0.55, 0.55, col)
        tx(sl, num, 0.25, y + 0.18, 0.55, 0.42,
            sz=17, bold=True, col=WHT, align='c')
        # Card
        rect(sl, 0.9, y, 8.85, 0.78, MNY, radius=True)
        tx(sl, title, 1.05, y + 0.06, 2.4, 0.35, sz=12, bold=True, col=WHT)
        tx(sl, body,  3.55, y + 0.08, 6.1, 0.6, sz=10, col=(186,220,253))

    tx(sl, '18', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ── SLIDE 19  PAIN POINTS SEVERITY CHART (EXTRA) ───────────────
def slide_gap_chart(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg_grad(sl, DNY, MNY)

    tx(sl, 'Pain Points: Severity vs. Frequency',
        0.4, 0.15, 9.2, 0.65, sz=27, bold=True, col=WHT, align='c')
    tx(sl, 'High severity + high frequency = highest design priority',
        0.4, 0.75, 9.2, 0.38, sz=12, col=(186,230,253), align='c', italic=True)

    chart = chart_gap_bars()
    apng(sl, chart, 0.2, 1.1, 9.6, 4.3)

    tx(sl, '★', 7.4, 1.15, 0.35, 0.35, sz=16, col=AMB, align='c')
    tx(sl, 'Priority Zone', 7.75, 1.2, 1.6, 0.3, sz=10, col=WHT)
    tx(sl, '19', 9.5, 5.2, 0.45, 0.35, sz=20, bold=True, col=(40,80,120), align='r')

# ═══════════════════════════════════════════════════════════════
#  MAIN — assemble presentation
# ═══════════════════════════════════════════════════════════════
def build():
    prs = Presentation()
    prs.slide_width  = Inches(W)
    prs.slide_height = Inches(H)

    print('Building slide 01 — Cover ...')
    slide_cover(prs)
    print('Building slide 02 — Problem Statement ...')
    slide_problem(prs)
    print('Building slide 03 — Customer Segments ...')
    slide_segments(prs)
    print('Building slide 04 — Research Methodology ...')
    slide_methodology(prs)
    print('Building slide 05 — Planning Effort Chart ...')
    slide_effort_chart(prs)
    print('Building slide 06 — Key Findings ...')
    slide_findings(prs)
    print('Building slide 07 — What Surprised Us ...')
    slide_surprises(prs)
    print('Building slide 08 — Emotion Journey Chart ...')
    slide_emotion_chart(prs)
    print('Building slide 09 — Customer Persona ...')
    slide_persona(prs)
    print('Building slide 10 — Journey Map ...')
    slide_journey(prs)
    print('Building slide 11 — Moments of Truth ...')
    slide_moments(prs)
    print('Building slide 12 — Pain Points & Service Gaps ...')
    slide_painpoints(prs)
    print('Building slide 13 — Frustration Chart ...')
    slide_frustration_chart(prs)
    print('Building slide 14 — Competitive Analysis ...')
    slide_competitive(prs)
    print('Building slide 15 — Proposed Service Concept ...')
    slide_concept(prs)
    print('Building slide 16 — Key Learnings ...')
    slide_learnings(prs)
    print('Building slide 17 — Discoveries ...')
    slide_discoveries(prs)
    print('Building slide 18 — Next Steps ...')
    slide_nextsteps(prs)
    print('Building slide 19 — Gap Analysis Chart ...')
    slide_gap_chart(prs)

    out = os.path.join(BASE_DIR, 'travel_planning_research.pptx')
    prs.save(out)
    print(f'\n✅  Saved → {out}  ({prs.slides.__len__()} slides)')
    return out

if __name__ == '__main__':
    build()