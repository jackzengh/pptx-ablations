# -*- coding: utf-8 -*-
"""Generate the BCG-style 'Economic Impact of Ford and the F-Series' deck
as HTML (1920x1080) and convert to editable PPTX via html-to-pptx."""
import asyncio
from html_to_pptx import convert

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------
GREEN      = "#2E9E7B"   # primary BCG-style teal-green
GREEN_DK   = "#1F7D60"
GREEN_DKR  = "#16513F"
GREEN_MID  = "#56B596"
GREEN_LT   = "#7FC8AE"
GREEN_TINT = "#E7F2EE"
INK        = "#1B2B30"   # dark slate ink
SLATE      = "#34474E"
GREY_TX    = "#5E7074"   # secondary text
LGREY      = "#EFF3F2"   # light content field
WHITE      = "#FFFFFF"
GBAR1      = "#AEBDBB"   # grey bars
GBAR2      = "#8A9C9A"
GBAR3      = "#677977"
LINE       = "#D5DEDC"

FONT = "Arial, 'Helvetica Neue', Helvetica, sans-serif"

# Image-panel gradient (evokes Ford brand; stands in for photography)
def img_grad(angle=135):
    return f"linear-gradient({angle}deg, #15303A 0%, #1F5A48 55%, #2E9E7B 100%)"

# ---------------------------------------------------------------------------
# HTML primitives
# ---------------------------------------------------------------------------
def D(x, y, w, h, style="", content=""):
    return (f'<div style="position:absolute;left:{x}px;top:{y}px;'
            f'width:{w}px;height:{h}px;{style}">{content}</div>')

def T(x, y, w, h, content, size=19, color=INK, weight="400", align="left",
      lh=1.35, ls="", style=""):
    return D(x, y, w, h,
             f"font-family:{FONT};font-size:{size}px;color:{color};"
             f"font-weight:{weight};text-align:{align};line-height:{lh};{ls}{style}",
             content)

def eyebrow(x, y, txt, color=GREEN, w=400):
    return T(x, y, w, 24, txt, size=15, color=color, weight="700",
             ls="letter-spacing:2.5px;", style="text-transform:uppercase;")

def title(x, y, w, txt, color=INK, size=37):
    return T(x, y, w, 110, txt, size=size, color=color, weight="700", lh=1.18)

def source(txt, x=90, y=1035, w=1740, color=GREY_TX):
    return T(x, y, w, 36, txt, size=12.5, color=color, weight="400",
             lh=1.3, style="font-style:italic;")

def rule_v(x, y, h, color=LINE, w=2):
    return D(x, y, w, h, f"background:{color};")

def rule_h(x, y, w, color=LINE, h=2):
    return D(x, y, w, h, f"background:{color};")

# ---------------------------------------------------------------------------
# Icons (inline SVG, rasterized to PNG). stroke-based line icons.
# ---------------------------------------------------------------------------
def _svg(inner, stroke=WHITE, vb=48, sw=3.0, fill="none"):
    return (f'<svg viewBox="0 0 {vb} {vb}" width="100%" height="100%" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}" '
            f'stroke-linecap="round" stroke-linejoin="round" '
            f'xmlns="http://www.w3.org/2000/svg">{inner}</svg>')

ICON_PATHS = {
    "dollar": '<circle cx="24" cy="24" r="17"/><path d="M29 18c-1.5-2-10-3-10 2.5s10 3 10 8-8.5 4-10 1.5"/><line x1="24" y1="12" x2="24" y2="36"/>',
    "factory": '<path d="M7 41V23l10 6V23l10 6V14h11v27z"/><line x1="4" y1="41" x2="44" y2="41"/><line x1="32" y1="22" x2="32" y2="29"/><line x1="38" y1="22" x2="38" y2="29"/>',
    "truck": '<rect x="5" y="16" width="21" height="17" rx="1.5"/><path d="M26 21h8l6 6v6H26z"/><circle cx="14" cy="36" r="3.6"/><circle cx="33" cy="36" r="3.6"/>',
    "people": '<circle cx="18" cy="16" r="5"/><circle cx="32" cy="18" r="4"/><path d="M8 39v-4a8 8 0 0 1 16 0"/><path d="M27 39v-3a6.5 6.5 0 0 1 13 0"/>',
    "plane": '<path d="M24 7c2 0 3 2.5 3 6v7l13 8v4l-13-4v7l4 3v3l-7-2-7 2v-3l4-3v-7l-13 4v-4l13-8v-7c0-3.5 1-6 3-6z"/>',
    "robot": '<rect x="13" y="17" width="22" height="16" rx="3"/><circle cx="20" cy="25" r="1.8"/><circle cx="28" cy="25" r="1.8"/><line x1="24" y1="11" x2="24" y2="17"/><circle cx="24" cy="9" r="2"/><line x1="9" y1="23" x2="13" y2="23"/><line x1="35" y1="23" x2="39" y2="23"/>',
    "dumbbell": '<line x1="11" y1="24" x2="37" y2="24"/><rect x="5" y="17" width="6" height="14" rx="2"/><rect x="37" y="17" width="6" height="14" rx="2"/>',
    "eye": '<path d="M6 24s7-11 18-11 18 11 18 11-7 11-18 11S6 24 6 24z"/><circle cx="24" cy="24" r="5"/>',
    "heart": '<path d="M24 38S8 28.5 8 18.5A7.5 7.5 0 0 1 24 15a7.5 7.5 0 0 1 16 3.5C40 28.5 24 38 24 38z"/>',
    "cross": '<path d="M20 8h8v12h12v8H28v12h-8V28H8v-8h12z"/>',
    "headphone": '<path d="M10 28v-4a14 14 0 0 1 28 0v4"/><rect x="7" y="27" width="8" height="13" rx="3"/><rect x="33" y="27" width="8" height="13" rx="3"/>',
    "house": '<path d="M8 24L24 10l16 14"/><path d="M12 22v16h24V22"/>',
    "gear": '<circle cx="24" cy="24" r="7"/><line x1="24" y1="6" x2="24" y2="12"/><line x1="24" y1="36" x2="24" y2="42"/><line x1="6" y1="24" x2="12" y2="24"/><line x1="36" y1="24" x2="42" y2="24"/><line x1="11" y1="11" x2="15" y2="15"/><line x1="33" y1="33" x2="37" y2="37"/><line x1="37" y1="11" x2="33" y2="15"/><line x1="15" y1="33" x2="11" y2="37"/>',
}

def icon_square(x, y, size, name, bg=GREEN, stroke=WHITE, radius=14, pad=None):
    pad = pad if pad is not None else int(size*0.24)
    inner = ICON_PATHS.get(name, ICON_PATHS["gear"])
    glyph = D(pad, pad, size-2*pad, size-2*pad, "", _svg(inner, stroke=stroke))
    return D(x, y, size, size,
             f"background:{bg};border-radius:{radius}px;", glyph)

# ---------------------------------------------------------------------------
# SVG chart helpers
# ---------------------------------------------------------------------------
def svg_open(w, h):
    return (f'<svg viewBox="0 0 {w} {h}" width="100%" height="100%" '
            f'xmlns="http://www.w3.org/2000/svg" '
            f'font-family="Arial, sans-serif">')

def stxt(x, y, s, size=16, color=INK, weight="400", anchor="start"):
    return (f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" '
            f'font-weight="{weight}" text-anchor="{anchor}">{s}</text>')

def srect(x, y, w, h, fill, rx=0):
    return f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{fill}" rx="{rx}"/>'

def sline(x1, y1, x2, y2, color=LINE, w=1.5, dash=""):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{w}"{d}/>'

# ---- Waterfall (additive bridge) ----
def waterfall_svg(W, H, segs, ymax, y_title, brackets, value_fmt="{:.0f}"):
    """segs: list of (label_lines, value, color). brackets: list of
    (start_idx, end_idx, text) drawn above. Plus a Total bar appended."""
    P = svg_open(W, H)
    left, right, top, bot = 70, 24, 96, H-150
    plot_w = W-left-right
    plot_h = bot-top
    n = len(segs)+1  # +total
    slot = plot_w/n
    bw = slot*0.56
    def yv(v):
        return bot - v/ymax*plot_h
    # axis title (rotated)
    P += f'<text x="16" y="{top+plot_h/2}" font-size="15" fill="{GREY_TX}" font-weight="700" text-anchor="middle" transform="rotate(-90 16 {top+plot_h/2})">{y_title}</text>'
    # baseline
    P += sline(left, bot, W-right, bot, color="#C9D3D1", w=2)
    cum = 0
    centers = []
    tops = []
    for i,(lbls,val,col) in enumerate(segs):
        cx = left + slot*i + slot/2
        centers.append(cx)
        x = cx-bw/2
        y0 = yv(cum); y1 = yv(cum+val)
        P += srect(x, y1, bw, y0-y1, col, rx=2)
        # value label above segment
        P += stxt(cx, y1-10, value_fmt.format(val), size=18, color=INK, weight="700", anchor="middle")
        tops.append(y1)
        cum += val
        # category labels (wrapped)
        ly = bot+26
        for ln in lbls:
            P += stxt(cx, ly, ln, size=13.5, color=GREY_TX, weight="600", anchor="middle")
            ly += 17
    # connectors
    for i in range(len(segs)-1):
        ya = tops[i+1] if False else yv(sum(s[1] for s in segs[:i+1]))
        P += sline(centers[i]+bw/2, ya, centers[i+1]-bw/2, ya, color="#B8C4C2", w=1.4, dash="4 4")
    # Total bar
    cxT = left+slot*len(segs)+slot/2
    centers.append(cxT)
    total = sum(s[1] for s in segs)
    yT = yv(total)
    P += srect(cxT-bw/2, yT, bw, bot-yT, GREEN_DKR, rx=2)
    P += stxt(cxT, yT-10, value_fmt.format(total), size=20, color=GREEN_DKR, weight="700", anchor="middle")
    P += stxt(cxT, bot+26, "Total", size=14, color=INK, weight="700", anchor="middle")
    # connector to total
    P += sline(centers[-2]+bw/2, yv(sum(s[1] for s in segs)), cxT-bw/2, yv(total), color="#B8C4C2", w=1.4, dash="4 4")
    # brackets above
    for (a,b,txt,col) in brackets:
        xa = centers[a]-bw/2-6
        xb = centers[b]+bw/2+6
        by = 60
        P += sline(xa, by, xb, by, color=col, w=2)
        P += sline(xa, by, xa, by+9, color=col, w=2)
        P += sline(xb, by, xb, by+9, color=col, w=2)
        P += stxt((xa+xb)/2, by-9, txt, size=14.5, color=col, weight="700", anchor="middle")
    P += '</svg>'
    return P

# ---- Vertical comparison bars ----
def vbars_svg(W, H, items, ymax, y_title, unit="", bracket=None):
    """items: list of dict(label_lines, value, mult, hero). bracket:(start,end,text)."""
    P = svg_open(W, H)
    left, right, top = 200, 20, 40
    label_h = 66
    mult_h = 40
    bot = H-label_h-mult_h
    plot_h = bot-top
    plot_w = W-left-right
    n = len(items)
    slot = plot_w/n
    bw = min(slot*0.6, 84)
    def yv(v): return bot - v/ymax*plot_h
    P += f'<text x="20" y="{top+plot_h/2}" font-size="14" fill="{GREY_TX}" font-weight="700" text-anchor="start" transform="rotate(-90 20 {top+plot_h/2})">{y_title}</text>'
    P += sline(left, bot, W-right, bot, color="#C9D3D1", w=2)
    centers=[]
    for i,it in enumerate(items):
        cx=left+slot*i+slot/2; centers.append(cx)
        col = GREEN if it["hero"] else GBAR1
        y1=yv(it["value"])
        P += srect(cx-bw/2, y1, bw, bot-y1, col, rx=2)
        P += stxt(cx, y1-9, f'{unit}{it["value"]:g}', size=17, color=(GREEN_DK if it["hero"] else INK), weight="700", anchor="middle")
        ly=bot+22
        for ln in it["label_lines"]:
            P += stxt(cx, ly, ln, size=13, color=(GREEN_DK if it["hero"] else SLATE), weight=("700" if it["hero"] else "600"), anchor="middle")
            ly+=16
    # multiplier strip
    sy = bot+label_h
    P += srect(left-14, sy, plot_w+28, mult_h-6, LGREY, rx=4)
    P += stxt(14, sy+23, "F-Series relative size", size=12.5, color=GREY_TX, weight="700", anchor="start")
    for i,it in enumerate(items):
        m = it.get("mult")
        if m:
            P += stxt(centers[i], sy+24, m, size=14, color=(GREEN_DK if i==0 else SLATE), weight="700", anchor="middle")
        else:
            P += stxt(centers[i], sy+24, "—", size=14, color=GREEN_DK, weight="700", anchor="middle")
    # bracket
    if bracket:
        a,b,txt = bracket
        xa=centers[a]-bw/2-4; xb=centers[b]+bw/2+4; by=top+6
        P += sline(xa,by,xb,by,color=SLATE,w=2)
        P += sline(xa,by,xa,by+9,color=SLATE,w=2)
        P += sline(xb,by,xb,by+9,color=SLATE,w=2)
        P += stxt((xa+xb)/2, by-8, txt, size=14, color=SLATE, weight="700", anchor="middle")
    P+='</svg>'
    return P

# ---- Line chart ----
def line_svg(W, H, series, years, ymax, y_title, mult_label=None):
    """series: list dict(name,color,vals,hero,label,ldy). mult_label draws a
    brace at the final year between the hero series and the next-highest."""
    P=svg_open(W,H)
    left,right,top,bot=70,225,40,H-56
    plot_w=W-left-right; plot_h=bot-top
    last=len(years)-1
    def xv(i): return left+ i/last*plot_w
    def yv(v): return bot - v/ymax*plot_h
    for g in range(0,int(ymax)+1,200):
        gy=yv(g)
        P+=sline(left,gy,W-right,gy,color="#E7ECEB",w=1)
        P+=stxt(left-10,gy+5,str(g),size=13,color=GREY_TX,anchor="end")
    P+=f'<text x="18" y="{top+plot_h/2}" font-size="14" fill="{GREY_TX}" font-weight="700" text-anchor="middle" transform="rotate(-90 18 {top+plot_h/2})">{y_title}</text>'
    for i,yr in enumerate(years):
        P+=stxt(xv(i),bot+28,str(yr),size=15,color=INK,weight="600",anchor="middle")
    P+=sline(left,bot,W-right,bot,color="#C9D3D1",w=2)
    for s in series:
        pts=" ".join(f"{xv(i)},{yv(v)}" for i,v in enumerate(s["vals"]))
        w=4 if s["hero"] else 2.4
        P+=f'<polyline points="{pts}" fill="none" stroke="{s["color"]}" stroke-width="{w}" stroke-linecap="round" stroke-linejoin="round"/>'
        for i,v in enumerate(s["vals"]):
            P+=f'<circle cx="{xv(i)}" cy="{yv(v)}" r="{5 if s["hero"] else 3.5}" fill="{s["color"]}"/>'
        lx=xv(last)+12; ly=yv(s["vals"][-1])+5+s.get("ldy",0)
        P+=stxt(lx,ly,f'{s["label"]} {s["vals"][-1]:g}',size=15,color=s["color"],weight=("700" if s["hero"] else "600"),anchor="start")
    if mult_label:
        hero=[s for s in series if s["hero"]][0]
        others=[s for s in series if not s["hero"]]
        topo=max(others,key=lambda s:s["vals"][-1])
        bx=xv(last)+155
        yhi=yv(hero["vals"][-1]); ylo=yv(topo["vals"][-1])
        P+=sline(bx,yhi,bx,ylo,color=GREEN_DK,w=2)
        P+=sline(bx-7,yhi,bx+7,yhi,color=GREEN_DK,w=2)
        P+=sline(bx-7,ylo,bx+7,ylo,color=GREEN_DK,w=2)
        P+=stxt(bx+13,(yhi+ylo)/2+7,mult_label,size=22,color=GREEN_DK,weight="700",anchor="start")
    P+='</svg>'
    return P

# ---- Stacked 100% bars ----
def stacked_svg(W,H,years,makers,data,y_title):
    """data: dict maker-> list of pct per year. makers ordered bottom->top."""
    P=svg_open(W,H)
    left,right,top,bot=58,150,30,H-46
    plot_w=W-left-right; plot_h=bot-top
    n=len(years); slot=plot_w/n; bw=min(slot*0.6,90)
    P+=sline(left,bot,W-right,bot,color="#C9D3D1",w=2)
    for i,yr in enumerate(years):
        cx=left+slot*i+slot/2
        cum=0
        for m in makers:
            pct=data[m][i]
            seg_h=pct/100*plot_h
            y=bot-cum-seg_h
            col=MAKER_COLOR[m]
            P+=srect(cx-bw/2,y,bw,seg_h-1.5,col,rx=0)
            if pct>=9:
                tc = WHITE
                P+=stxt(cx, y+seg_h/2+5, f'{pct}', size=14, color=tc, weight="700", anchor="middle")
            cum+=seg_h
        P+=stxt(cx,bot+26,str(yr),size=15,color=INK,weight="600",anchor="middle")
    # legend right
    lx=W-right+16; ly=top+14
    for m in reversed(makers):
        P+=srect(lx,ly-12,16,16,MAKER_COLOR[m],rx=2)
        P+=stxt(lx+24,ly+1,m,size=14,color=INK,weight=("700" if m=="Ford" else "400"),anchor="start")
        ly+=27
    P+='</svg>'
    return P

MAKER_COLOR={"Ford":GREEN,"GM":SLATE,"FCA":GBAR2,"Toyota":GREEN_LT,"Honda":GBAR1,"Others":INK}

# ---- Scatter ----
def scatter_svg(W,H,points,xmax,ymin,ymax,x_title,y_title,hero_note=None):
    P=svg_open(W,H)
    left,right,top,bot=70,30,30,H-64
    plot_w=W-left-right; plot_h=bot-top
    def xv(x): return left + x/xmax*plot_w
    def yv(y): return bot - (y-ymin)/(ymax-ymin)*plot_h
    # grid y
    step=int((ymax-ymin)/5) or 1
    g=ymin
    while g<=ymax+0.001:
        gy=yv(g); P+=sline(left,gy,W-right,gy,color="#EAEFEE",w=1)
        P+=stxt(left-10,gy+5,str(int(g)),size=12.5,color=GREY_TX,anchor="end"); g+=step
    P+=sline(left,bot,W-right,bot,color="#C9D3D1",w=2)
    P+=stxt((left+W-right)/2,H-12,x_title,size=14,color=GREY_TX,weight="700",anchor="middle")
    P+=f'<text x="16" y="{top+plot_h/2}" font-size="14" fill="{GREY_TX}" font-weight="700" text-anchor="middle" transform="rotate(-90 16 {top+plot_h/2})">{y_title}</text>'
    for pt in points:
        name,x,y,hero = pt[0],pt[1],pt[2],pt[3]
        pos = pt[4] if len(pt)>4 else 'r'
        cx,cy=xv(x),yv(y)
        r=10 if hero else 7
        col=GREEN if hero else GBAR2
        P+=f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{col}" {"stroke=\'%s\' stroke-width=\'2\'"%GREEN_DKR if hero else ""}/>'
        tc=GREEN_DK if hero else SLATE
        wt="700" if hero else "500"
        if pos=='l':   tx,ty,anchor=cx-r-6,cy+4,"end"
        elif pos=='t': tx,ty,anchor=cx,cy-r-7,"middle"
        elif pos=='b': tx,ty,anchor=cx,cy+r+15,"middle"
        else:          tx,ty,anchor=cx+r+6,cy+4,"start"
        P+=stxt(tx, ty, name, size=(15 if hero else 12.5), color=tc, weight=wt, anchor=anchor)
    if hero_note:
        P+=f'<text x="{xv(hero_note[1])}" y="{yv(hero_note[2])-26}" font-size="14.5" fill="{GREEN_DK}" font-weight="700" text-anchor="middle">{hero_note[0]}</text>'
    P+='</svg>'
    return P

# ---- Bubble ----
def bubble_svg(W,H,bubbles,xmax,ymax,x_title,y_title,note=None,legend=None):
    P=svg_open(W,H)
    left,right,top,bot=70,30,30,H-64
    plot_w=W-left-right; plot_h=bot-top
    def xv(x): return left+x/xmax*plot_w
    def yv(y): return bot-y/ymax*plot_h
    for g in range(0,int(ymax)+1):
        gy=yv(g); P+=sline(left,gy,W-right,gy,color="#EAEFEE",w=1)
        P+=stxt(left-10,gy+5,str(g),size=12.5,color=GREY_TX,anchor="end")
    P+=sline(left,bot,W-right,bot,color="#C9D3D1",w=2)
    P+=stxt((left+W-right)/2,H-12,x_title,size=14,color=GREY_TX,weight="700",anchor="middle")
    P+=f'<text x="16" y="{top+plot_h/2}" font-size="14" fill="{GREY_TX}" font-weight="700" text-anchor="middle" transform="rotate(-90 16 {top+plot_h/2})">{y_title}</text>'
    for (name,x,y,r,hero) in bubbles:
        cx,cy=xv(x),yv(y)
        col=GREEN if hero else GBAR2
        op=0.95 if hero else 0.55
        P+=f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{col}" fill-opacity="{op}" stroke="{GREEN_DKR if hero else GBAR3}" stroke-width="{2 if hero else 1}"/>'
        P+=stxt(cx,cy+4,name,size=(15 if hero else 12.5),color=(WHITE if hero else INK),weight=("700" if hero else "500"),anchor="middle")
    if note:
        P+=f'<text x="{xv(note[1])}" y="{yv(note[2])-r-40 if False else yv(note[2])}" font-size="0" fill="none"></text>'
    if legend:
        lx,ly,lr=legend
        P+=f'<circle cx="{lx}" cy="{ly}" r="{lr}" fill="none" stroke="{GBAR3}" stroke-width="1.5"/>'
        P+=stxt(lx,ly+lr+20,"10,000 patent families",size=12.5,color=GREY_TX,weight="600",anchor="middle")
    P+='</svg>'
    return P

# ---------------------------------------------------------------------------
# Image panel
# ---------------------------------------------------------------------------
TRUCK_BIG = ('<svg viewBox="0 0 240 120" width="100%" height="100%" fill="rgba(255,255,255,0.13)" '
             'xmlns="http://www.w3.org/2000/svg">'
             '<path d="M14 78 L14 50 L96 50 L120 26 L168 26 L182 50 L226 50 L226 78 Z"/>'
             '<rect x="10" y="76" width="220" height="9"/>'
             '<circle cx="70" cy="92" r="17" fill="rgba(255,255,255,0.18)"/>'
             '<circle cx="178" cy="92" r="17" fill="rgba(255,255,255,0.18)"/></svg>')

def image_panel(x, y, w, h, caption="Image: Ford.", motif=TRUCK_BIG, angle=135, radius=0):
    rad = f"border-radius:{radius}px;" if radius else ""
    motif_div = D(int(w*0.18), int(h*0.30), int(w*0.64), int(h*0.4), "", motif)
    cap = T(18, h-40, w-36, 26, caption, size=14, color="rgba(255,255,255,0.85)",
            weight="400", style="font-style:italic;")
    return D(x, y, w, h,
             f"background:{img_grad(angle)};overflow:hidden;{rad}",
             motif_div+cap)

# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------
SLIDES=[]
def slide(html, bg=WHITE):
    SLIDES.append(f'<section class="slide" style="background:{bg};">{html}</section>')

# ===== 1. COVER =====
def s_cover():
    sb_w=620
    h=""
    h+=D(0,0,sb_w,1080,f"background:{GREEN};")
    h+=T(64,150,sb_w-120,40,"THE BOSTON CONSULTING GROUP",16,"rgba(255,255,255,0.9)","700",ls="letter-spacing:2px;")
    h+=rule_h(64,210,90,"rgba(255,255,255,0.6)",3)
    h+=T(64,250,sb_w-110,300,"The Economic Impact of Ford and the F-Series",48,WHITE,"700",lh=1.12)
    h+=T(64,560,sb_w-120,40,"September 2020",24,"rgba(255,255,255,0.92)","400")
    h+=rule_h(64,940,sb_w-128,"rgba(255,255,255,0.4)",1)
    h+=T(64,958,sb_w-120,30,"Ford&nbsp;&nbsp;|&nbsp;&nbsp;BCG",16,"rgba(255,255,255,0.92)","700")
    # hero image right
    h+=image_panel(sb_w,0,1920-sb_w,1080,"Ford F-150 on a rocky overlook. Image: Ford.",angle=120)
    slide(h)

# ===== 2. CONTEXT =====
def s_context():
    sb=860
    h=""
    h+=D(0,0,sb,1080,f"background:{GREEN};overflow:hidden;")
    h+=eyebrow(80,90,"Context for this document","rgba(255,255,255,0.85)")
    h+=T(80,128,sb-160,90,"Context for this document",37,WHITE,"700",lh=1.12)
    h+=T(80,250,sb-160,30,"Summary of the study",20,WHITE,"700")
    h+=T(80,288,sb-150,150,"BCG evaluated the importance of the F-Series and Ford to the US economy through the lenses of employment, GDP, and manufacturing impact, as well as through comparisons to other US products and companies.",19,"rgba(255,255,255,0.94)","400",lh=1.5)
    h+=T(80,452,sb-160,30,"Approach",20,WHITE,"700")
    h+=T(80,490,sb-150,52,"BCG evaluated the impact of the F-Series and Ford across four dimensions:",19,"rgba(255,255,255,0.94)","400",lh=1.45)
    items=["Employment impact at a national and select regional levels",
           "Economic impact at a national and select regional levels",
           "Ford's current and historical US manufacturing presence",
           "Product usage illustrating how the F-Series and Ford support Americans"]
    yy=566
    for i,it in enumerate(items):
        h+=D(80,yy,38,38,f"background:rgba(255,255,255,0.18);border-radius:50%;",
             T(0,7,38,24,str(i+1),17,WHITE,"700","center"))
        h+=T(132,yy+3,sb-220,52,it,18,"rgba(255,255,255,0.96)","400",lh=1.4)
        yy+=72
    h+=image_panel(sb,0,1920-sb,1080,"Image: Ford.",angle=130)
    slide(h)

# ===== 3. KEY FINDINGS =====
def s_key_findings():
    sb=720
    h=""
    h+=D(0,0,sb,1080,f"background:{GREEN};overflow:hidden;")
    h+=eyebrow(80,120,"Key findings","rgba(255,255,255,0.85)")
    h+=T(80,160,sb-150,420,"Our study has uncovered several key economic and employment impacts of Ford and its F-Series production",36,WHITE,"700",lh=1.2)
    # right field
    rx=sb+70
    rw=1920-rx-80
    # row 1 active
    h+=icon_square(rx,150,84,"dollar",bg=GREEN)
    h+=T(rx+108,158,rw-110,30,"Economic and employment impact",21,INK,"700")
    facts=[("13 to 14","US jobs are supported for each direct Ford F-Series employee¹"),
           ("~500,000","total jobs attributable to the F-Series"),
           ("~$49 billion","contributed to US GDP, including multiplier effects²"),
           ("13 million","Americans supported by F-Series trucks in their daily work")]
    yy=216
    for num,desc in facts:
        h+=D(rx+110,yy+9,9,9,f"background:{GREEN};border-radius:50%;")
        h+=T(rx+134,yy,rw-144,30,f'<strong style="color:{GREEN_DK};font-weight:700">{num}</strong> &nbsp;<span style="color:{SLATE}">{desc}</span>',17,SLATE,"400")
        yy+=48
    h+=rule_h(rx,yy+18,rw,LINE,1)
    # row 2 greyed
    y2=560
    h+=icon_square(rx,y2,84,"factory",bg=GBAR1)
    h+=T(rx+108,y2+18,rw-110,30,"Manufacturing impact",21,GBAR2,"700")
    h+=T(rx+108,y2+54,rw-110,24,"2x competitor pickup output, one in five US vehicles, and patent leadership — detailed in the following sections",15,GREY_TX,"400",lh=1.35)
    h+=rule_h(rx,y2+118,rw,LINE,1)
    y3=778
    h+=icon_square(rx,y3,84,"truck",bg=GBAR1)
    h+=T(rx+108,y3+18,rw-110,30,"Usage impact",21,GBAR2,"700")
    h+=T(rx+108,y3+54,rw-110,24,"The most popular and highest-selling US vehicle, supporting millions of workers — detailed in the following sections",15,GREY_TX,"400",lh=1.35)
    h+=source("Source: BCG analysis. ¹Includes dealership employment and impact on local communities. ²Multiplier effects include after-sales services and community GDP impact driven by employee respending.",rx,1015,rw)
    slide(h)

# ===== 4. SUMMARY MFG + USAGE =====
def s_summary():
    h=""
    h+=eyebrow(90,72,"Summary")
    h+=title(90,104,1740,"Manufacturing leadership and unmatched usage reinforce the F-Series' impact")
    colw=820
    x1=90; x2=1010
    h+=rule_v(965,250,640,LINE,2)
    # col1
    h+=icon_square(x1,250,76,"factory",bg=GREEN)
    h+=T(x1+96,272,colw-96,30,"Manufacturing impact",22,INK,"700")
    c1=[('Ford assembled <strong>2x</strong> as many full-size pickups <strong>in the US</strong> as any competitor in 2019'),
        ('Ford is the leading US auto manufacturer — responsible for <strong>one in five</strong> vehicles assembled <strong>domestically</strong>'),
        ('Ford is a <strong>leader</strong> in automotive innovation in terms of <strong>patent quality</strong> and <strong>recency</strong>'),
        ('The F-150 is the <strong>most American-made</strong> full-size pickup truck (based on an external study)')]
    yy=372
    for it in c1:
        h+=D(x1+4,yy+9,12,12,f"background:{GREEN};border-radius:50%;")
        h+=T(x1+36,yy,colw-40,70,it,19,SLATE,"400",lh=1.4)
        yy+=92
    # col2
    h+=icon_square(x2,250,76,"truck",bg=GREEN)
    h+=T(x2+96,272,colw-96,30,"Usage impact",22,INK,"700")
    c2=['The F-Series is <strong>among the most valuable consumer products</strong> in the US',
        'The F-Series is the <strong>most popular vehicle</strong> on the road in the US today…',
        '…and the F-Series is the <strong>highest-selling</strong> vehicle in the US over the last <strong>ten years</strong>',
        'The F-Series is the <strong>best-selling pickup</strong> truck in the world over the last <strong>ten years</strong>',
        'The F-150 is the most popular vehicle on the road in <strong>39 of 50 US</strong> states',
        'Ford is the <strong>most popular</strong> pickup truck in <strong>75%</strong> of commercial vocations']
    yy=372
    for it in c2:
        h+=D(x2+4,yy+9,12,12,f"background:{GREEN};border-radius:50%;")
        h+=T(x2+36,yy,colw-40,60,it,18,SLATE,"400",lh=1.38)
        yy+=62
    h+=source("Source: BCG analysis.")
    slide(h)

# ===== 5. CONTENTS =====
def s_contents():
    h=""
    h+=eyebrow(90,90,"Contents of this report","rgba(255,255,255,0.85)")
    h+=T(90,128,1500,70,"Contents of this report",40,WHITE,"700")
    tiles=[("01","Employment impact","people"),("02","GDP impact","dollar"),
           ("03","Manufacturing impact","factory"),("04","Usage impact","truck")]
    tw=400; gap=46; x0=90; y0=300; th=520
    for i,(num,cap,ic) in enumerate(tiles):
        x=x0+i*(tw+gap)
        h+=D(x,y0,tw,th,f"background:{img_grad(120+i*8)};overflow:hidden;border-radius:6px;",
             D(int(tw*0.28),int(th*0.30),int(tw*0.44),int(th*0.34),"opacity:0.5;",ICON_SVG_WHITE(ic)))
        h+=D(x,y0,72,72,f"background:{WHITE};",
             T(0,18,72,40,num,26,GREEN,"700","center"))
        h+=T(x,y0+th+24,tw,40,cap,23,WHITE,"700","center")
    h+=T(90,y0+th+90,1500,30,"Images: Ford.",14,"rgba(255,255,255,0.7)","400",style="font-style:italic;")
    slide(h,bg=GREEN)

def ICON_SVG_WHITE(name):
    return _svg(ICON_PATHS.get(name,ICON_PATHS["gear"]),stroke="rgba(255,255,255,0.9)",sw=2.2)

# ===== Section dividers =====
def s_section(active_idx, image_caption="Image: Ford."):
    items=["Employment impact","GDP impact","Manufacturing impact","Usage impact"]
    sb=720
    h=""
    h+=D(0,0,sb,1080,f"background:{GREEN};overflow:hidden;")
    h+=eyebrow(80,150,"Section "+["one","two","three","four"][active_idx],"rgba(255,255,255,0.8)")
    yy=420
    for i,it in enumerate(items):
        active=(i==active_idx)
        if active:
            h+=rule_h(80,yy+6,8,WHITE,40)
        col=WHITE if active else "rgba(255,255,255,0.45)"
        wt="700" if active else "400"
        sz=34 if active else 24
        h+=T(108 if active else 80,yy,sb-160,60,it,sz,col,wt)
        yy+= 72 if active else 60
    h+=image_panel(sb,0,1920-sb,1080,image_caption,angle=125)
    slide(h)

# ===== 6. F-SERIES JOBS WATERFALL =====
def s_fseries_jobs():
    h=""
    h+=eyebrow(90,64,"F-Series")
    h+=title(90,94,1130,"The F-Series supports ~500,000 American jobs, representing ~13–14 jobs for every direct Ford employee",size=29)
    segs=[(["Direct"],37,GREEN_DKR),
          (["Suppliers"],177,GREEN),
          (["Community jobs","(suppliers)"],145,GREEN_LT),
          (["Dealers"],73,SLATE),
          (["Community jobs","(dealer suppliers)"],42,GBAR2),
          (["Dealers'","indirect"],16,GBAR1)]
    brackets=[(0,2,"Mfg & Corporate — 9–10x mfg. multiple",GREEN_DK),
              (3,5,"Dealers: job creation",SLATE)]
    sv=waterfall_svg(1130,640,segs,560,"US jobs attributable to the F-Series (thousands)",brackets)
    h+=D(70,224,1130,640,"",sv)
    # total multiple callout
    h+=D(70,196,1130,26,"",T(0,0,1130,26,"13–14x total employment multiple",16,GREEN_DK,"700","right"))
    h+=image_panel(1240,224,600,470,"Image: Ford.",angle=130,radius=6)
    # example jobs
    h+=D(1240,712,600,150,f"background:{LGREY};border-radius:6px;",
         T(20,16,560,24,"E.g., jobs supported across the chain",15,INK,"700")+
         T(20,48,560,90,"F-Series assembly staff & engineers → supplier machinists & community nurses → dealer sales staff & technicians → dealers' accountants & community teachers",15,SLATE,"400",lh=1.45))
    h+=source("Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford. Note: Dealers attributable to F-Series sales are based on state-level F-Series sales volume. Jobs supported exclude employment impact through truck usage or taxes paid.",90,1010,1740)
    slide(h)

# ===== 7. FORD JOBS WATERFALL =====
def s_ford_jobs():
    h=""
    h+=eyebrow(90,64,"Ford")
    h+=title(90,94,1130,"Ford USA supports ~1 million American jobs, representing ~11–12 jobs for every direct Ford employee",size=29)
    segs=[(["Direct"],87,GREEN_DKR),
          (["Suppliers"],338,GREEN),
          (["Community jobs","(suppliers)"],287,GREEN_LT),
          (["Dealers"],178,SLATE),
          (["Community jobs","(dealer suppliers)"],108,GBAR2),
          (["Dealers'","indirect"],40,GBAR1)]
    brackets=[(0,2,"Mfg & Corporate — 8–9x mfg. multiple",GREEN_DK),
              (3,5,"Dealers: job creation",SLATE)]
    sv=waterfall_svg(1130,640,segs,1100,"US jobs attributable to Ford USA (thousands)",brackets)
    h+=D(70,224,1130,640,"",sv)
    h+=D(70,196,1130,26,"",T(0,0,1130,26,"11–12x total employment multiple",16,GREEN_DK,"700","right"))
    h+=image_panel(1240,224,600,470,"Image: Ford.",angle=130,radius=6)
    h+=D(1240,712,600,150,f"background:{LGREY};border-radius:6px;",
         T(20,16,560,24,"E.g., jobs supported across the chain",15,INK,"700")+
         T(20,48,560,90,"Ford assembly staff & engineers → supplier machinists & community nurses → dealer sales staff & technicians → dealers' accountants & community teachers",15,SLATE,"400",lh=1.45))
    h+=source("Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford.",90,1018,1740)
    slide(h)

# ===== 9. F-SERIES GDP =====
def s_fseries_gdp():
    h=""
    sb=470
    h+=D(0,0,sb,1080,f"background:{GREEN};overflow:hidden;")
    h+=eyebrow(64,150,"F-Series","rgba(255,255,255,0.85)")
    h+=T(64,190,sb-120,420,"The F-Series contributes ~$49 billion to US GDP through production and multiplier effects",33,WHITE,"700",lh=1.22)
    h+=T(64,560,sb-120,200,"Product GDP contribution (manufacturing & sales): <strong>$31 billion</strong>",18,"rgba(255,255,255,0.95)","400",lh=1.4)
    h+=T(64,640,sb-120,200,"Multiplier effect (after-sales & employee respending): <strong>$18 billion</strong>",18,"rgba(255,255,255,0.95)","400",lh=1.4)
    segs=[(["Direct"],11,GREEN_DKR),
          (["Suppliers"],17,GREEN),
          (["Dealers","(Sales)¹"],3,SLATE),
          (["Dealers (After-","sales services)²"],5,GREEN_LT),
          (["Community","impact"],13,GBAR2)]
    brackets=[(0,2,"Product GDP ($31B)",GREEN_DK),(3,4,"Multiplier ($18B)",SLATE)]
    sv=waterfall_svg(1290,600,segs,55,"US GDP contribution of the F-Series ($billions)",brackets,value_fmt="${:.0f}")
    h+=D(sb+40,150,1290,600,"",sv)
    # category descriptions row
    descs=["Ford activities: R&D, vehicle assembly","Supplier activities: parts, professional services","Retail sale of F-Series trucks","Repairs, servicing, financing & insurance","Employee respending on community industries"]
    cw=242; x0=sb+90
    h+=rule_h(x0,778,1240,LINE,1)
    for i,d in enumerate(descs):
        h+=T(x0+i*cw,792,cw-16,80,d,13.5,GREY_TX,"400",lh=1.32)
    h+=source("Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis. ¹Based on vehicle sales accounting for ~35% of dealer gross profits. ²Does not include services and repairs by non-Ford dealers.",sb+40,1010,1330)
    slide(h)

# ===== 10. FORD GDP =====
def s_ford_gdp():
    h=""
    h+=eyebrow(90,64,"Ford")
    h+=title(90,94,1740,"Ford USA contributes ~$100 billion to US GDP through production and multiplier effects",size=32)
    segs=[(["Direct"],19,GREEN_DKR),
          (["Suppliers"],32,GREEN),
          (["Dealers (Sales)"],7,SLATE),
          (["Dealers (After-","sales services)"],13,GREEN_LT),
          (["Community impact"],29,GBAR2)]
    brackets=[(0,2,"Product GDP contribution: manufacturing & sales ($58 billion)",GREEN_DK),
              (3,4,"Multiplier effect: after-sales & respending ($42 billion)",SLATE)]
    sv=waterfall_svg(1740,620,segs,105,"US GDP contribution of Ford USA ($billions)",brackets,value_fmt="${:.0f}")
    h+=D(90,232,1740,620,"",sv)
    descs=["Ford activities such as R&D and vehicle assembly","Supplier activities such as part manufacturing and professional services","Retail sale of Ford vehicles","Repairs, servicing, financing, and insurance on Ford vehicles","Employee respending on community industries such as food, health care, etc."]
    cw=348; x0=160
    h+=rule_h(x0,872,1670,LINE,1)
    for i,d in enumerate(descs):
        h+=T(x0+i*cw,886,cw-18,80,d,13.5,GREY_TX,"400",lh=1.32)
    h+=source("Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis.")
    slide(h)

# ===== 12. MFG 2x line =====
def s_mfg_2x():
    h=""
    h+=eyebrow(90,64,"Manufacturing")
    h+=title(90,94,1130,"Ford assembled twice as many full-size pickups in the US as any competitor in 2019",size=31)
    h+=T(90,228,1100,28,"Full-size pickup trucks assembled in the US (thousands)",17,GREY_TX,"700")
    series=[{"name":"Ford","color":GREEN,"vals":[640,1060],"hero":True,"label":"Ford"},
            {"name":"FCA","color":SLATE,"vals":[430,490],"hero":False,"label":"FCA","ldy":-3},
            {"name":"GM","color":GBAR2,"vals":[420,480],"hero":False,"label":"GM","ldy":15},
            {"name":"Toyota","color":GREEN_LT,"vals":[175,130],"hero":False,"label":"Toyota"},
            {"name":"Nissan","color":GBAR1,"vals":[30,30],"hero":False,"label":"Nissan"}]
    sv=line_svg(1130,560,series,[2010,2019],1150,"Trucks assembled (thousands)",mult_label="2.1x")
    h+=D(70,266,1130,560,"",sv)
    h+=image_panel(1240,386,590,400,"Image: Ford.",angle=130,radius=6)
    h+=D(1240,266,590,96,f"background:{GREEN_TINT};border-radius:8px;",
         T(20,18,550,64,"Ford assembled 2.1x as many full-size pickups as its nearest competitor in 2019",16,GREEN_DK,"700",lh=1.3))
    h+=source("Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data (see IHS disclaimer); BCG analysis; image: Ford. Note: GM pickup truck brands include Sierra and Silverado.")
    slide(h)

# ===== 13. one in five =====
def s_one_in_five():
    h=""
    h+=eyebrow(660,64,"Manufacturing")
    h+=title(660,94,1170,"Ford is responsible for one in five vehicles assembled in the US",size=33)
    h+=image_panel(90,232,520,620,"Image: Ford.",angle=130,radius=6)
    h+=T(660,236,900,28,"% of US vehicle assembly",17,GREY_TX,"700")
    years=[2015,2016,2017,2018,2019]
    makers=["Others","Honda","Toyota","FCA","GM","Ford"]  # bottom->top
    data={"Ford":[21,20,22,21,20],"GM":[18,20,19,18,16],"FCA":[15,13,11,13,13],
          "Toyota":[11,11,12,11,11],"Honda":[11,11,11,11,11],"Others":[24,25,25,26,29]}
    sv=stacked_svg(900,560,years,makers,data,"% of US vehicle assembly")
    h+=D(640,272,900,560,"",sv)
    # side table
    tx=1560; tw=270
    h+=D(tx,272,tw,470,f"background:{LGREY};border-radius:8px;","")
    h+=T(tx+18,290,tw-36,24,"Vehicles assembled, 2019",14,INK,"700")
    h+=T(tx+18,316,tw-36,20,"(thousands)",12.5,GREY_TX,"400",style="font-style:italic;")
    rows=[("Ford","2,170",True),("GM","1,677",False),("FCA","1,420",False),
          ("Toyota","1,195",False),("Honda","1,205",False),("Others¹","2,926",False),
          ("Total","10,593",None)]
    yy=348
    for name,val,hero in rows:
        if name=="Total":
            h+=rule_h(tx+18,yy-2,tw-36,GREEN,1.5)
            yy+=8
        col=GREEN_DK if hero else INK
        wt="700" if (hero or name=="Total") else "400"
        h+=T(tx+18,yy,150,24,name,15,col,wt)
        h+=T(tx+18,yy,tw-36,24,val,15,col,wt,"right")
        yy+=40
    h+=source("Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data; BCG analysis; image: Ford. ¹Including BMW, Daimler, Geely, Hyundai, Karma, Mercedes-Benz, Navistar, Renault-Nissan-Mitsubishi, Kia, Tesla, Volkswagen.")
    slide(h)

# ===== 14. American made scatter =====
def s_american_made():
    h=""
    h+=eyebrow(90,64,"Manufacturing")
    h+=title(90,94,1130,"An external study confirms the F-150 is the most American-made full-size pickup",size=31)
    h+=T(90,230,1100,52,"American University's 2019 Made in America Auto Index found that the F-150 is the most American-made full-size pickup",16,GREY_TX,"600",lh=1.35)
    pts=[("F-150",560,78,True,'r'),("Canyon",110,78,False,'l'),("Colorado",120,78,False,'t'),
         ("Ridgeline",30,77,False,'l'),("Tacoma",250,71,False,'r'),("Tundra",110,70,False,'l'),
         ("Sierra 1500",180,68,False,'r'),("Silverado 1500",440,68,False,'r'),("Ram 1500",430,66,False,'l'),
         ("Ranger",75,61,False,'r'),("Titan",30,59,False,'l'),("Frontier",75,52,False,'r')]
    sv=scatter_svg(1130,560,pts,640,45,82,"Vehicles sold 2019 (thousands)","Kogod Made in America Index¹")
    h+=D(70,300,1130,560,"",sv)
    h+=D(1240,300,590,300,f"background:{GREEN_TINT};border-radius:8px;",
         T(24,24,540,180,"The F-150 leads the industry both in number of vehicles sold and as the most American-made truck²",22,GREEN_DK,"700",lh=1.3))
    h+=image_panel(1240,620,590,240,"Image: Ford.",angle=130,radius=6)
    h+=source("Sources: Made in America Auto Index (Kogod School of Business at American University); BCG analysis; image: Ford.")
    slide(h)

# ===== 15. patents bubble =====
def s_patents():
    h=""
    h+=eyebrow(640,64,"Manufacturing")
    h+=title(640,94,1190,"Ford is a leader in the automotive industry for combined quality and recency of patent filings",size=29)
    h+=image_panel(90,232,500,620,"Image: Ford.",angle=130,radius=6)
    h+=T(640,232,1190,28,"Average Competitive Impact™ (patent economic value) vs Freshness % (2017)",16,GREY_TX,"700")
    bubbles=[("Ford",37,1.85,34,True),("Tesla",39,2.7,15,False),("FCA",34.5,1.5,26,False),
             ("GM",35.5,1.15,40,False),("Honda",34,0.85,22,False),("VW",37,0.62,37,False),
             ("Toyota",32.5,0.7,41,False),("Nissan",8,0.7,22,False)]
    sv=bubble_svg(1190,560,bubbles,44,3.2,"Freshness % (2017)","Avg Competitive Impact™",
                  legend=(1110,95,26))
    h+=D(620,272,1190,560,"",sv)
    h+=D(700,300,300,90,f"background:{GREEN_TINT};border-radius:8px;",
         T(16,12,268,70,"Ford leads the auto industry in both patent Competitive Impact and Freshness",13.5,GREEN_DK,"700",lh=1.28))
    h+=source("Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics; image: Ford.")
    slide(h)

# ===== 16. patents industries grid =====
def s_patents_industries():
    sb=560
    h=""
    h+=D(0,0,sb,1080,f"background:{GREEN};overflow:hidden;")
    h+=eyebrow(64,120,"Illustrative examples","rgba(255,255,255,0.85)")
    h+=T(64,158,sb-120,150,"Ford's IP is supporting innovation across industries",34,WHITE,"700",lh=1.2)
    h+=T(64,360,sb-120,200,"Ford patents are cited in innovative new products across industries, from agriculture to biopharma.",18,"rgba(255,255,255,0.94)","400",lh=1.45)
    h+=T(64,500,sb-120,80,"~23,000",54,WHITE,"700")
    h+=T(64,572,sb-120,60,"times cited across different industries (2013–2017)",18,"rgba(255,255,255,0.92)","400",lh=1.35)
    # grid 2x4
    grid=[("Aircraft monitoring","Aircraft-operating-data monitor provides integrated view of asset health","plane"),
          ("Surgical robotics","Controls articulating arm in a confidence-based robot-assisted surgery system","robot"),
          ("Exercise machine","Exercise program based on real-world routes with video and topographical simulation","dumbbell"),
          ("Vision technology","Machine-learning program analyzes body language to improve human–robot interaction","eye"),
          ("Medtech devices","Medical treatment device and method for stimulating neurons of a patient","heart"),
          ("Health care / pharmacy","Controlled release of peptide formulations to deliver treatment solutions","cross"),
          ("Audio technology","Voice-activated virtual assistant retrieves and delivers info via a wireless earpiece","headphone"),
          ("Home automation","Detection and mitigation of harmful gases via home-automation integration","house")]
    gx=sb+60; gy=130
    cw=600; ch=200; gapx=40; gapy=24
    h+=T(gx,92,200,24,"Industry",14,GREY_TX,"700")
    h+=T(gx+cw+gapx,92,300,24,"→  Citing patent",14,GREY_TX,"700")
    for i,(ind,desc,ic) in enumerate(grid):
        r=i//2; c=i%2
        x=gx + c*(cw+gapx); y=gy+r*(ch+gapy)
        h+=D(x,y,cw,ch,f"background:{LGREY};border-radius:8px;",
             icon_square(20,20,64,ic,bg=GREEN,radius=12)+
             T(98,28,cw-118,28,ind,18,INK,"700")+
             T(98,64,cw-118,20,"Citing patent",12.5,GREEN_DK,"700",style="text-transform:uppercase;letter-spacing:1px;")+
             T(24,104,cw-48,90,desc,15,SLATE,"400",lh=1.4))
    h+=source("Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics.",sb+60,1028,1240)
    slide(h)

# ===== 18. usage equation =====
def s_usage_equation():
    h=""
    # faded landscape bg
    h+=D(0,0,1920,1080,f"background:{img_grad(120)};")
    h+=D(0,0,1920,1080,"background:rgba(20,40,46,0.55);")
    h+=eyebrow(90,80,"Usage","rgba(255,255,255,0.85)")
    h+=T(90,118,1300,120,"F-Series trucks are used by and support up to 13 million Americans in their daily work",36,WHITE,"700",lh=1.2)
    # equation row
    ex=90; ey=360
    def op_card(x,big,small,cap,w=300):
        return (D(x,ey,w,170,"background:rgba(255,255,255,0.10);border:1px solid rgba(255,255,255,0.25);border-radius:10px;",
                  T(14,22,w-28,60,big,34,WHITE,"700","center")+
                  T(14,92,w-28,60,small,16,"rgba(255,255,255,0.9)","400","center",lh=1.3))+
                T(x,ey+180,w,60,cap,13,"rgba(255,255,255,0.78)","400","center",lh=1.3))
    h+=op_card(ex,"~17M¹","F-Series on the road",
               "Based on vehicle in operation data",290)
    h+=T(ex+300,ey+50,60,60,"×",40,"rgba(255,255,255,0.8)","700","center")
    h+=op_card(ex+360,"26–35%","estimated in commercial use",
               "Based on registration information, quantitative analysis, and expert interviews",300)
    h+=T(ex+670,ey+50,60,60,"×",40,"rgba(255,255,255,0.8)","700","center")
    h+=op_card(ex+730,"2.1–2.4","average truck occupancy",
               "Based on usage intensity estimates obtained via expert interviews",300)
    h+=T(ex+1040,ey+50,70,60,"=",40,"rgba(255,255,255,0.8)","700","center")
    h+=D(ex+1110,ey-6,300,182,f"background:{GREEN};border-radius:10px;",
         T(14,30,272,70,"13M",58,WHITE,"700","center")+
         T(14,112,272,50,"Americans in their daily work",17,WHITE,"600","center",lh=1.2))
    h+=T(ex+1110,ey+186,300,40,"≈ 8% of the US labor force",16,GREEN_LT,"700","center")
    # sidebar
    sx=1530; sw=300
    h+=D(sx,ey-6,sw,420,"background:rgba(255,255,255,0.94);border-radius:10px;",
         T(24,22,sw-48,30,"Workers supported by the F-Series",18,INK,"700",lh=1.25)+
         T(24,84,sw-48,40,"Across all major industries, including:",15,GREY_TX,"400",lh=1.3))
    workers=["Construction workers","Farmers and ranchers","Independent contractors","Delivery service people","Emergency vehicle drivers"]
    yy=ey+130
    for w in workers:
        h+=D(sx+26,yy+7,10,10,f"background:{GREEN};border-radius:50%;")
        h+=T(sx+48,yy,sw-72,30,w,16,SLATE,"500")
        yy+=44
    h+=source("Sources: Expert interviews; BCG analysis. ¹16.6 million F-Series in operation based on IHS Markit Vehicles in Operation (VIO) in the US as of 4/1/20 (see IHS disclaimer).",90,1030,1700,color="rgba(255,255,255,0.8)")
    slide(h)

# ===== 19. consumer products comparison =====
def s_consumer_products():
    h=""
    h+=eyebrow(90,60,"Usage")
    h+=title(90,90,1740,"The F-Series is among the largest US consumer products — bigger than Android and combined major sports leagues",size=30)
    items=[{"label_lines":["iPhone","(US)¹"],"value":55,"mult":"0.8x","hero":False},
           {"label_lines":["Ford F-Series","(US)²"],"value":42,"mult":None,"hero":True},
           {"label_lines":["Android OS","(US)³"],"value":36,"mult":"1.2x","hero":False},
           {"label_lines":["Disney","experiences⁴"],"value":32,"mult":"1.3x","hero":False},
           {"label_lines":["US","refrigerators⁵"],"value":19,"mult":"2.2x","hero":False},
           {"label_lines":["Budweiser","(US)"],"value":15,"mult":"2.8x","hero":False},
           {"label_lines":["NFL"],"value":15,"mult":"2.8x","hero":False},
           {"label_lines":["MLB"],"value":11,"mult":"3.8x","hero":False},
           {"label_lines":["NBA"],"value":9,"mult":"4.7x","hero":False},
           {"label_lines":["NHL"],"value":5,"mult":"8.5x","hero":False}]
    h+=T(90,212,800,28,"Revenue ($billions)",16,GREY_TX,"700")
    sv=vbars_svg(1740,720,items,60,"Revenue ($billions)",unit="$",bracket=(6,9,"Major sports leagues' combined revenue ~$40 billion"))
    h+=D(90,250,1740,720,"",sv)
    h+=source("Sources: Company financial statements; Google legal disclosures; Forbes; IDC; Euromonitor; Chicago Tribune; BCG analysis.")
    slide(h)

# ===== 20. company comparison =====
def s_company_comparison():
    h=""
    h+=eyebrow(90,60,"Usage")
    h+=title(90,90,1740,"The F-Series alone generated more revenue than many recognizable companies in 2019",size=31)
    items=[{"label_lines":["Ford F-Series","(US)¹"],"value":42,"mult":None,"hero":True},
           {"label_lines":["McDonald's","(US)²"],"value":40,"mult":"1.0x","hero":False},
           {"label_lines":["Nike"],"value":39,"mult":"1.1x","hero":False},
           {"label_lines":["John Deere"],"value":39,"mult":"1.1x","hero":False},
           {"label_lines":["Coca-Cola"],"value":37,"mult":"1.1x","hero":False},
           {"label_lines":["Starbucks²"],"value":31,"mult":"1.4x","hero":False},
           {"label_lines":["Capital One"],"value":28,"mult":"1.5x","hero":False},
           {"label_lines":["Visa"],"value":23,"mult":"1.8x","hero":False},
           {"label_lines":["Tesla³"],"value":21,"mult":"2.0x","hero":False},
           {"label_lines":["Netflix"],"value":20,"mult":"2.1x","hero":False},
           {"label_lines":["Uber"],"value":14,"mult":"3.0x","hero":False},
           {"label_lines":["Twitter"],"value":3,"mult":"12.2x","hero":False}]
    h+=T(90,212,800,28,"2019 revenue ($billions)",16,GREY_TX,"700")
    sv=vbars_svg(1740,720,items,47,"2019 revenue ($billions)",unit="$")
    h+=D(90,250,1740,720,"",sv)
    h+=source("Sources: Company financial statements; BCG analysis. ¹F-Series North American total sales of ~$49 billion. ²Includes franchise revenues. ³Excludes energy generation and storage and services segments.")
    slide(h)

# ---------------------------------------------------------------------------
# Build order
# ---------------------------------------------------------------------------
s_cover()
s_context()
s_key_findings()
s_summary()
s_contents()
s_section(0,"Image: Ford.")
s_fseries_jobs()
s_ford_jobs()
s_section(1,"Image: Ford.")
s_fseries_gdp()
s_ford_gdp()
s_section(2,"Image: Ford.")
s_mfg_2x()
s_one_in_five()
s_american_made()
s_patents()
s_patents_industries()
s_section(3,"Image: Ford.")
s_usage_equation()
s_consumer_products()
s_company_comparison()

HTML = ("<!DOCTYPE html><html><head><meta charset='utf-8'>"
        "<style>*{margin:0;padding:0;box-sizing:border-box;}"
        "body{background:#fff;}"
        ".slide{width:1920px;height:1080px;position:relative;overflow:hidden;"
        f"font-family:{FONT};}}</style></head><body>"
        + "".join(SLIDES) + "</body></html>")

with open("/Users/jackzheng/pptx_ablations/outputs/ford_deck.html","w") as f:
    f.write(HTML)
print("slides:", len(SLIDES))

asyncio.run(convert("/Users/jackzheng/pptx_ablations/outputs/ford_deck.html",
                    "/Users/jackzheng/pptx_ablations/outputs/ford_agent-sdk_html-to-pptx-skill.pptx"))
print("done")
