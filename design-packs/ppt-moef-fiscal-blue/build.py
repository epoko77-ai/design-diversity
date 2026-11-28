# -*- coding: utf-8 -*-
"""ppt-moef-fiscal-blue — v5 네이티브 템플릿 (reference_mode: exact_document)
원본 문법: 재정·경제 부처 합동 업무보고(19p) — 다크 네이비 시네마틱 표지·간지 + 헤더바 본문 + 노란 키워드.
가상 기관: 재정미래부 · 세입관리청 · 공공조달청. 서체: Pretendard(원본 맑은 고딕 대체), 간지 로마숫자만 Noto Serif KR.
"""
import os, sys, math, copy, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _norm, wrap_lines, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.chart.data import CategoryChartData
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
# ── 팔레트(원본 tokens.json hex) ──
NAVY, INK, INK2 = "05091A", "0D1627", "1B394B"
SKY, TEAL, ROYAL, PURP, DEEP = "1F91DF", "20988F", "4472C4", "5464A6", "283473"
GREEN, GREEN2, AMBER, AMBER2, AMBER3 = "70AD47", "548235", "FFD966", "EDB200", "DC9F18"
YEL, CYAN, KW, KW2 = "FFFF00", "04AFE3", "2E75B6", "266FB5"
WHITE, PLATE, BOX2, BAND = "FFFFFF", "F2F3F4", "E6E8EB", "E5ECF2"
MUTE, GRAY, HAIR, DOT, MUTE2 = "6B7380", "A5A5A5", "D1D5DB", "B0B6BF", "9EA3B0"
ARC, GLOW, SPOT = "1E3A5C", "003F7B", "1A2540"
SKY_T, PURP_T, KW_T, KW_T2 = "D2E9F8", "E5E8F2", "C0D6E9", "84C3ED"   # 같은 계열 틴트
TAGTXT = "B9770E"                                                     # amber 셰이드(태그 글자)
W13 = 13.333

D = Deck({"name": "Fiscal Blue Briefing",
          "colors": {"dk1": INK, "lt1": WHITE, "dk2": NAVY, "lt2": PLATE, "accent1": SKY, "accent2": TEAL,
                     "accent3": ROYAL, "accent4": PURP, "accent5": GREEN, "accent6": AMBER,
                     "hlink": CYAN, "folHlink": PURP},
          "major": "Pretendard Bold", "minor": "Pretendard"})
L_COVER, L_BODY, L_DIV, L_DARK = "01 표지 · 다크 스포트라이트", "02 본문 · 헤더바", "03 간지 · 동심원", "04 목차·마무리 · 다크"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_DIV, 6: L_DARK})
bg(D.prs.slide_master, NAVY)


def ph_of(lo, t):
    return [p for p in lo.placeholders if p.placeholder_format.type == t]


for name in (L_BODY, L_DIV):
    for p in list(D.layouts[name].placeholders):
        if p.placeholder_format.type != PP_PLACEHOLDER.TITLE:
            p._element.getparent().remove(p._element)

# ── 공통 헬퍼 ──
def mk(src, base, kw):
    out, buf, on = [], "", False
    for ch in src:
        if ch in "[]":
            if buf:
                out.append((buf, kw if on else base))
            buf, on = "", ch == "["
        else:
            buf += ch
    if buf:
        out.append((buf, kw if on else base))
    return out


def meas(paras, w):
    tot = 0.0
    for p in _norm(paras):
        if not p["runs"]:
            continue
        txt = "".join(t for t, _ in p["runs"])
        st = max((s_ for _, s_ in p["runs"]), key=lambda z: z["s"])
        tot += wrap_lines(txt, st, w * 72) * st["s"] * 1.2 * p["ls"] + p["sb"] + p["sa"]
    return tot / 72


def T(s, x, y, w, h, src, size, col=INK, wt="med", kw=KW, kwt="bold", a="l", anchor="t", ls=1.2, check=True):
    paras = [P(mk(l, S(wt, size, col), S(kwt, size, kw)), a=a, ls=ls) for l in src.split("\n")]
    return text(s, x, y, w, h, paras, anchor=anchor, check=check)


def rr(s, x, y, w, h, r, fill=None, line=None, lw=0.75, dash=None, **kw):
    return box(s, x, y, w, h, fill=fill, line=line, lw=lw, dash=dash, shape="round", adj=[min(0.5, r / min(w, h))], **kw)


def card(s, x, y, w, h, r=0.12, top=WHITE, bot=PLATE):
    b = rr(s, x, y, w, h, r, fill=top)
    set_fill(b, grad=[(0, top), (1, bot)], angle=90)
    return b


def fade(s, x, y, w, h, c=MUTE2, a=0.32):
    """원본 사진 자리 → 사진 톤을 흉내 낸 그라디언트 슬롯(오른쪽으로 짙어짐)"""
    b = box(s, x, y, w, h, fill=c)
    set_fill(b, grad=[(0, WHITE, 0.0), (0.55, c, a * 0.45), (1, c, a)], angle=0)
    return b


def pill(s, cx, y, w, h, label, c, size=19, capsule=False, grad=None):
    b = box(s, cx - w / 2, y, w, h, fill=c, shape="round" if capsule else "rect", adj=[0.5] if capsule else None,
            paras=P(label, S("bold", size, WHITE, spc=-0.3), a="c", ls=1.0), anchor="m", inset=0.05)
    if grad:
        set_fill(b, grad=grad, angle=0)
    return b


def tag(s, x, y, label, w=1.32, h=0.32):
    return box(s, x, y, w, h, fill=BOX2, shape="pent", adj=[0.35],
               paras=P(label, S("med", 11, TAGTXT), a="l", ls=1.0), anchor="m", inset=0.1)


def chk(s, x, y, c, d=0.15):
    box(s, x, y, d, d, fill=WHITE, line=c, lw=1)
    poly(s, [(x + d * .2, y + d * .5), (x + d * .43, y + d * .76), (x + d * .86, y + d * .2)], line=c, lw=1.5, closed=False)


def item(s, x, y, w, src, c=ROYAL, size=14, subs=(), ssize=11, ls=1.2, kw=KW):
    paras = [P(mk(l, S("med", size, INK), S("bold", size, kw)), ls=ls) for l in src.split("\n")]
    paras += [P(mk(t, S("reg", ssize, INK2), S("bold", ssize, kw)), ls=ls) for t in subs]
    hh = meas(paras, w - 0.27) + 0.05
    chk(s, x, y + (size * 1.2 * ls / 72 - 0.15) / 2 + 0.01, c)
    text(s, x + 0.27, y, w - 0.27, hh, paras)
    return y + hh


def sq(s, x, y, w, head, subs, c=KW, size=14, ssize=10.5):
    box(s, x, y + (size * 1.2 / 72 - 0.11) / 2 + 0.01, 0.11, 0.11, fill=c)
    paras = [P(mk(head, S("bold", size, INK), S("bold", size, KW)), ls=1.2)]
    paras += [P(mk(t, S("reg", ssize, INK2), S("bold", ssize, KW)), ls=1.25, indent=0.12) for t in subs]
    hh = meas(paras, w - 0.4) + 0.06
    text(s, x + 0.22, y, w - 0.22, hh, paras)
    return y + hh


def head(s, main, sub=None):
    runs = [(main, S("bold", 28, WHITE, spc=-0.6))]
    if sub:
        runs.append(("  :  ", S("bold", 19, WHITE)))
        runs += mk(sub, S("bold", 20, WHITE, spc=-0.3), S("bold", 20, YEL, spc=-0.3))
    fill_tf(s.shapes.title.text_frame, P(runs, ls=1.0))
    w = sum(text_fit_w(P([r])) for r in runs)
    if w > 12.4:
        WARN.append(f"[s{len(D.prs.slides)-1:02d}] 헤더 넘침 {w:.2f}in «{main}»")


def rot_rect(cx0, cy0, x, y, w, h, deg):
    a = math.radians(deg)
    mx, my = x + w / 2 - cx0, y + h / 2 - cy0
    nx, ny = cx0 + mx * math.cos(a) - my * math.sin(a), cy0 + mx * math.sin(a) + my * math.cos(a)
    return nx - w / 2, ny - h / 2


def rot_pt(cx0, cy0, x, y, deg):
    a = math.radians(deg)
    mx, my = x - cx0, y - cy0
    return cx0 + mx * math.cos(a) - my * math.sin(a), cy0 + mx * math.sin(a) + my * math.cos(a)


def rings(s, cx, cy, r0, r1, n, light=CYAN, dark=NAVY, la=(0.30, 0.05), swirl=0.0, squash=1.0, dots=False):
    """원본의 동심원 리플(표지·간지·마무리 배경). 바깥으로 갈수록 옅어진다."""
    out = []
    for i in range(n):
        t = i / max(1, n - 1)
        r = r0 + (r1 - r0) * t
        ox, oy = -swirl * i, swirl * 0.5 * i
        rh = r * (squash + (1 - squash) * t)
        if i % 2 == 0:
            o = box(s, cx + ox - r, cy + oy - rh, 2 * r, 2 * rh, line=dark, lw=3.5, shape="oval")
            line_alpha(o, 0.55)
            out.append(o)
        o = box(s, cx + ox - r, cy + oy - rh, 2 * r, 2 * rh, line=light if i % 3 else SKY, lw=0.75 if i % 3 else 1.25,
                shape="oval", dash=("dot" if (dots and i % 2) else None))
        line_alpha(o, la[0] + (la[1] - la[0]) * t)
        out.append(o)
    return out


def glyph(s, kind, cx, cy, c=INK2, k=1.0):
    """드롭핀·헤더 안 선화 글리프(도형 조합, 스톡 아이콘 대신)"""
    u = 0.1 * k
    if kind == "bars":
        for i, hh in enumerate((1.2, 2.0, 2.8)):
            box(s, cx - 1.5 * u + i * 1.1 * u - 0.35 * u, cy + 1.4 * u - hh * u, 0.7 * u, hh * u, fill=c)
    elif kind == "trend":
        poly(s, [(cx - 1.5 * u, cy + 1.0 * u), (cx - 0.4 * u, cy - 0.1 * u), (cx + 0.3 * u, cy + 0.5 * u), (cx + 1.5 * u, cy - 1.1 * u)],
             line=c, lw=1.75 * k, closed=False)
        poly(s, [(cx + 0.8 * u, cy - 1.2 * u), (cx + 1.6 * u, cy - 1.2 * u), (cx + 1.6 * u, cy - 0.4 * u)], line=c, lw=1.75 * k, closed=False)
    elif kind == "doc":
        box(s, cx - 1.1 * u, cy - 1.4 * u, 2.2 * u, 2.8 * u, line=c, lw=1.25 * k)
        for i in range(3):
            line(s, cx - 0.6 * u, cy - 0.6 * u + i * 0.6 * u, cx + 0.6 * u, cy - 0.6 * u + i * 0.6 * u, c, w=1.0 * k)
    elif kind == "coin":
        box(s, cx - 1.3 * u, cy - 1.3 * u, 2.6 * u, 2.6 * u, line=c, lw=1.5 * k, shape="oval",
            paras=P("₩", S("bold", 11 * k, c), a="c", ls=1.0), anchor="m", inset=0, check=False)
    elif kind == "bldg":
        poly(s, [(cx - 1.5 * u, cy - 0.6 * u), (cx, cy - 1.5 * u), (cx + 1.5 * u, cy - 0.6 * u)], fill=c)
        for i in range(4):
            box(s, cx - 1.2 * u + i * 0.75 * u, cy - 0.4 * u, 0.3 * u, 1.5 * u, fill=c)
        box(s, cx - 1.5 * u, cy + 1.2 * u, 3.0 * u, 0.3 * u, fill=c)
    elif kind == "check":
        box(s, cx - 1.3 * u, cy - 1.3 * u, 2.6 * u, 2.6 * u, line=c, lw=1.25 * k, shape="round", adj=[0.2])
        poly(s, [(cx - 0.7 * u, cy), (cx - 0.15 * u, cy + 0.6 * u), (cx + 0.8 * u, cy - 0.6 * u)], line=c, lw=1.75 * k, closed=False)


def notes(layout, rule):
    return f"[{layout}] {rule}"


def line_chart(s, x, y, w, h, cats, vals, color, vmin, vmax, pl, emph=(), lw=2.0):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("지표", vals, number_format='0.0')
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 9, GRAY, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = vmin, vmax
    axis_style(ch.category_axis, GRAY, 9, line=HAIR)
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    sr = ch.plots[0].series[0]
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(color); sr.format.line.width = Pt(lw)
    for i in emph:
        mkp = sr.points[i].marker
        mkp.style = XL_MARKER_STYLE.CIRCLE; mkp.size = 9
        mkp.format.fill.solid(); mkp.format.fill.fore_color.rgb = rgb(WHITE)
        mkp.format.line.color.rgb = rgb(color); mkp.format.line.width = Pt(1.75)
    chart_fonts(ch)
    cx, _, v2y, _ = bar_geom(x, y, w, h, pl, len(cats), 0, vmax, vmin)
    return ch, cx, v2y


def bar_chart(s, x, y, w, h, cats, vals, colors, vmax, pl, gap=60, horizontal=False, lab=11, labc=INK,
              cat_size=9, cat_col=MUTE, labels=True, fmt='0.0'):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("값", vals, number_format=fmt)
    ct = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    ch = s.shapes.add_chart(ct, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, cat_size, cat_col, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, vmax
    axis_style(ch.category_axis, cat_col, cat_size, line=HAIR)
    if horizontal:
        ch.category_axis.reverse_order = True
    p = ch.plots[0]; p.gap_width = gap
    ser = p.series[0]
    fill_of(ser.format, colors[0])
    for i, c in enumerate(colors):
        fill_of(ser.points[i].format, c)
    if labels:
        dl = ser.data_labels
        dl.show_value = True; dl.number_format = fmt; dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size = Pt(lab); dl.font.bold = True; dl.font.color.rgb = rgb(labc)
    chart_fonts(ch)
    return ch


def foot(s, src, y=6.98, col=MUTE2):
    text(s, 0.45, y, 10.5, 0.2, P(src, S("reg", 8, col), ls=1.0))


# ═════════════ 레이아웃 ═════════════
sc = D.scratch()
# 01 표지
lo = D.layouts[L_COVER]
bg(lo, grad=[(0, SPOT), (1, NAVY)], kind="circle")
ph = ph_of(lo, PP_PLACEHOLDER.CENTER_TITLE) or ph_of(lo, PP_PLACEHOLDER.TITLE)
style_placeholder(ph[0], 2.0, 0.95, 10.6, 3.05, 54, "black", WHITE, spc=-1, ls=1.0, anchor="b", prompt="연도,\n슬로건")
sub = ph_of(lo, PP_PLACEHOLDER.SUBTITLE)
if sub:
    style_placeholder(sub[0], 1.2, 4.3, 10.9, 0.5, 18, "bold", WHITE, ls=1.0, anchor="m", align="c",
                      prompt="- 기관명 업무보고 -")
# 02 본문
lo = D.layouts[L_BODY]
bg(lo, grad=[(0, INK), (0.5, "10233F"), (1, "07111F")], angle=90)
for (x1, y1, x2, y2, c, a, w) in [(0, 7.2, 3.3, 4.2, SKY, 0.22, 0.75), (0, 6.3, 2.3, 4.5, CYAN, 0.12, 0.5),
                                   (0.9, 7.5, 4.6, 3.9, CYAN, 0.10, 0.5), (9.6, 7.5, 13.333, 4.4, SKY, 0.20, 0.75),
                                   (10.7, 7.5, 13.333, 5.4, CYAN, 0.14, 0.5), (11.6, 0.96, 13.333, 2.6, SKY, 0.10, 0.5)]:
    ln = line(sc, x1, y1, x2, y2, c, w=w); line_alpha(ln, a); D.move_to_layout(ln, L_BODY)
hb = box(sc, 0, 0, W13, 0.96, fill="000000")
set_fill(hb, grad=[(0, GLOW), (0.42, "000000"), (1, "000000")], angle=0)
D.move_to_layout(hb, L_BODY)
D.move_to_layout(line(sc, 0, 0.96, W13, 0.96, ARC, w=1.0), L_BODY)
tb = D.field_box(sc.shapes, 12.05, 7.16, 1.1, 0.26, S("reg", 10, GRAY), align="r")
p_ = tb.text_frame._txBody.find(qn("a:p")); fld = p_.find(qn("a:fld"))
for where in ("pre", "post"):
    r = etree.SubElement(p_, qn("a:r")); p_.remove(r)
    r.append(copy.deepcopy(fld.find(qn("a:rPr")))); t_ = etree.SubElement(r, qn("a:t")); t_.text = "-"
    (fld.addprevious if where == "pre" else fld.addnext)(r)
D.move_to_layout(tb, L_BODY)
style_placeholder(ph_of(lo, PP_PLACEHOLDER.TITLE)[0], 0.45, 0.1, 12.5, 0.78, 28, "bold", WHITE, spc=-0.6, ls=1.0,
                  anchor="m", prompt="N. 주제목  :  [핵심 키워드] 한 줄")
# 03 간지
lo = D.layouts[L_DIV]
bg(lo, grad=[(0, SPOT), (1, NAVY)], kind="circle")
for o in rings(sc, 4.5, 3.85, 0.55, 5.2, 13, la=(0.26, 0.05)):
    pass
for o in list(sc.shapes):
    D.move_to_layout(o, L_DIV)
style_placeholder(ph_of(lo, PP_PLACEHOLDER.TITLE)[0], 1.5, 2.2, 11.0, 3.1, 44, "bold", WHITE, spc=-0.6, ls=1.25,
                  anchor="m", align="c", prompt="Ⅰ. 섹션명")
# 04 다크
bg(D.layouts[L_DARK], grad=[(0, SPOT), (1, NAVY)], kind="circle")


def body(rule):
    s = D.slide(L_BODY, notes=notes(L_BODY, rule))
    return s


# ═════════════ 01 표지 ═════════════
s = D.slide(L_COVER, notes=notes(L_COVER, "원본 p-01 미러. 제목 2줄은 모두 Pretendard Black 54pt 흰색이며 특정 글자만 따로 강조하지 않는다. 부제는 '- 기관명 업무보고 -' 형식, 날짜는 'YYYY. MM. DD.' 형식을 유지한다."))
g = box(s, 7.0, -0.9, 7.6, 7.6, fill=SKY, shape="oval")
set_fill(g, grad=[(0, SKY, 0.30), (0.5, ARC, 0.14), (1, NAVY, 0.0)], kind="circle")
rg = rings(s, 11.0, 3.15, 0.35, 4.3, 22, la=(0.85, 0.10), swirl=0.045, squash=0.80, dots=True)
g2 = box(s, 9.9, 2.1, 2.2, 2.1, fill=CYAN, shape="oval")
set_fill(g2, grad=[(0, CYAN, 0.35), (1, SKY, 0.0)], kind="circle")
for o in reversed([g] + rg + [g2]):
    to_back(o)
fill_tf(s.shapes.title.text_frame, [P("2027년 예산안,", S("black", 54, WHITE, spc=-1), ls=1.0),
                                    P("미래에 대담하게", S("black", 54, WHITE, spc=-1), ls=1.0)])
sp = ph_of(s, PP_PLACEHOLDER.SUBTITLE)
if sp:
    fill_tf(sp[0].text_frame, P("- 재정미래부, 세입관리청, 공공조달청 업무보고 -", S("bold", 18, WHITE), a="c"))
text(s, 1.2, 5.9, 10.9, 0.4, P("2026. 12. 10.", S("reg", 15, WHITE), a="c"))

# ═════════════ 02 목차 ═════════════
s = D.slide(L_DARK, notes=notes(L_DARK, "원본 p-02 미러. 왼쪽 '목 차'(넓은 자간 40pt)와 오른쪽 기관 목록(회색 구슬 불릿 24pt, 하위 로마숫자 15pt)으로 나눈다. 기관을 늘리면 1.0in 간격을 유지하고 하위 항목은 본 기관 아래에만 둔다."))
beam = box(s, -0.6, 5.05, 14.6, 0.9, fill=SKY, rot=-9)
set_fill(beam, grad=[(0, CYAN, 0.0), (0.5, SKY, 0.20), (1, CYAN, 0.0)], angle=90)
ln = line(s, -0.3, 6.55, 13.6, 4.35, CYAN, w=0.75); line_alpha(ln, 0.35)
rings(s, 0.2, 7.3, 0.6, 3.2, 8, la=(0.22, 0.04))
text(s, 1.35, 2.95, 3.6, 0.8, P("목  차", S("bold", 40, WHITE, spc=14), ls=1.0), anchor="m")
items = [("재정미래부", ["Ⅰ. ’26년 성과 점검과 ’27년 재정운용 방향", "Ⅱ. 2027년 예산안", "Ⅲ. 핵심 실행과제"]),
         ("세입관리청", []), ("공공조달청", [])]
y = 0.95
for name, subs in items:
    d = box(s, 6.45, y + 0.1, 0.27, 0.27, fill=MUTE2, shape="oval")
    set_fill(d, grad=[(0, "E6E8EB"), (1, MUTE)], kind="circle")
    text(s, 6.95, y, 5.5, 0.5, P(name, S("bold", 24, WHITE, spc=-0.3), ls=1.0), anchor="m")
    y += 0.68
    for t in subs:
        text(s, 7.0, y, 5.8, 0.4, P(t, S("bold", 15, WHITE), ls=1.0), anchor="m")
        y += 0.5
    y += 0.55

# ═════════════ 03 간지 Ⅰ ═════════════
ROMAN = lambda r: (r + ". ", S("notoserifkr-400", 48, WHITE, ea="notoserifkr-400"))
s = D.slide(L_DIV, notes=notes(L_DIV, "원본 p-03 미러. 로마숫자(Noto Serif KR 48pt)와 섹션명(Pretendard Bold 44pt)을 화면 가운데 1~2줄로 둔다. 영문 'SECTION' 라벨·흰 배경·큰 가는 숫자는 쓰지 않는다."))
fill_tf(s.shapes.title.text_frame, [P([ROMAN("Ⅰ"), ("’26년 성과 점검과", S("bold", 44, WHITE, spc=-0.6))], a="c", ls=1.2),
                                    P("’27년 재정운용 방향", S("bold", 44, WHITE, spc=-0.6), a="c", ls=1.2)])

# ═════════════ 04 정책 마일스톤 리본 ═════════════
s = body("원본 p-04 미러. 상단 판단 문장 → 화살표 → 파란 결론, 하단에 navy→teal→cyan 그라디언트 화살표 리본과 드롭핀 6개. 노란 1줄 콜아웃은 6개 중 3개에만 단다(남발 금지). 핀을 줄이면 x 간격을 균등 재계산한다.")
head(s, "1. ’26년 재정 대응 경과")
pl_ = box(s, 0, 1.2, W13, 5.75, fill=WHITE)
set_fill(pl_, grad=[(0, WHITE), (1, BOX2)], angle=90)
T(s, 0.4, 1.62, 6.85, 0.95, "연초 신속집행부터 민생 추경·세법개정까지\n쉼 없는 [재정 대응]", 21, wt="bold", a="r", ls=1.15)
poly(s, [(7.5, 1.98), (7.86, 1.98), (7.86, 1.86), (8.12, 2.09), (7.86, 2.32), (7.86, 2.2), (7.5, 2.2)], fill=INK)
T(s, 8.35, 1.62, 4.7, 0.95, "[내수 회복] 발판 + [투자 심리] 개선", 25, wt="bold", anchor="m", ls=1.0)
rb = box(s, 0, 4.22, 13.2, 2.1, fill=SKY, shape="pent", adj=[0.42])
set_fill(rb, grad=[(0, "425C8C"), (0.5, TEAL), (1, CYAN)], angle=0)
MS = [("1월", "목표 초과", "신속집행 65%", "bars"), ("4월", "편성 3주", "민생 추경", "coin"),
      ("6월", None, "하반기\n경제정책방향", "trend"), ("8월", None, "세법\n개정안", "doc"),
      ("9월", None, "’27년\n예산안 제출", "bldg"), ("12월", "법정시한내", "’27년 예산", "check")]
for (mo, yl, main, gk), cx in zip(MS, [1.04, 3.01, 5.25, 7.52, 9.53, 11.55]):
    tri = box(s, cx - 0.17, 3.93, 0.34, 0.32, fill=DOT, shape="tri", rot=180)
    c1 = box(s, cx - 0.4, 3.18, 0.8, 0.8, fill=BOX2, shape="oval")
    set_fill(c1, grad=[(0, WHITE), (1, DOT)], kind="circle")
    box(s, cx - 0.29, 3.29, 0.58, 0.58, line=WHITE, lw=1.5, shape="oval")
    glyph(s, gk, cx, 3.58)
    text(s, cx - 1.0, 4.4, 2.0, 0.3, P(mo, S("med", 15, WHITE), a="c", ls=1.0), anchor="m")
    yy = 4.76
    if yl:
        text(s, cx - 1.0, yy, 2.0, 0.32, P(yl, S("bold", 15, YEL), a="c", ls=1.0), anchor="m")
        yy = 5.1
    text(s, cx - 1.05, yy, 2.1, 0.95, [P(l, S("bold", 20, WHITE, spc=-0.4), a="c", ls=1.05) for l in main.split("\n")])
foot(s, "주: 가상 시나리오. 신속집행률은 상반기 집행 목표 대비 실적. 출처: 재정미래부 재정동향(가상), 2026.11.", y=6.6, col=MUTE)

# ═════════════ 05 3패널 라인 차트 ═════════════
s = body("원본 p-05 미러(시그니처 차트). 3패널 = 사각 필 헤더 + [지표명] 브래킷 + 단색 라인 1개 + 강조점 1개(속 빈 원 + 22pt 굵은 값) + 2줄 결론. 데이터는 차트 우클릭 → 데이터 편집으로 바꾸고, 강조 값 라벨·콜아웃 위치를 강조점에 맞춰 옮긴다.")
head(s, "2. ’26년 경제 흐름", "성장·수출·심리 [동반 개선]")
Q = ["24.1Q", "", "3Q", "", "25.1Q", "", "3Q", "", "26.1Q", "", "3Q"]
M = ["25.11", "", "26.1", "", "3", "", "5", "", "7", "", "9", ""]
PAN = [
    dict(pill="성장 회복세", pc=SKY, topic="[경제성장률]", unit="(전기비, %)", cats=Q,
         vals=[0.9, 0.4, 0.6, 0.1, -0.2, 0.5, 0.8, 0.3, 0.6, 0.9, 1.2], lc=KW2, vc=KW2, vmin=-0.7, vmax=1.7,
         emph=10, ev="1.2", small={4: "-0.2", 9: "0.9"}, tk="3개 분기 연속 오름세\n[1.2%]까지 회복"),
    dict(pill="수출 신기록", pc=TEAL, topic="[월간 수출액]", unit="(억달러)", cats=M,
         vals=[552, 548, 560, 571, 566, 580, 589, 596, 603, 611, 622, 638], lc=GREEN, vc=GREEN2, vmin=500, vmax=660,
         emph=11, ev="638억달러", small={1: "548"}, tk="11개월 새 [15.6%] 증가\n월 638억달러 기록"),
    dict(pill="심리 개선", pc=PURP, topic="[소비자심리지수]", unit="(기준=100)", cats=M,
         vals=[92.1, 88.4, 90.2, 94.5, 97.8, 96.1, 99.4, 101.2, 103.6, 102.8, 105.9, 104.7], lc=PURP, vc="564C92",
         vmin=80, vmax=111, emph=10, ev="105.9", small={1: "88.4"}, tk="기준치 [100] 웃돌며\n5개월째 낙관 우위", call="’26년 최고치"),
]
for k, pn in enumerate(PAN):
    x0 = 0.38 + k * 4.3
    card(s, x0, 2.15, 3.93, 4.68, r=0.14, top=PLATE, bot=PLATE)
    pill(s, x0 + 1.965, 1.42, 2.3, 0.5, pn["pill"], pn["pc"], size=20)
    text(s, x0, 2.24, 3.93, 0.3, P(pn["topic"], S("reg", 12, MUTE), a="c", ls=1.0), anchor="m")
    box(s, x0 + 0.2, 2.6, 3.53, 3.18, fill=WHITE, line=HAIR, lw=0.75)
    text(s, x0 + 0.32, 2.68, 1.6, 0.25, P(pn["unit"], S("reg", 10, MUTE), ls=1.0))
    plc = (0.04, 0.12, 0.92, 0.74)
    cx_, cy_, cw_, chh = x0 + 0.26, 2.72, 3.41, 3.0
    ch, px, v2y = line_chart(s, cx_, cy_, cw_, chh, pn["cats"], pn["vals"], pn["lc"], pn["vmin"], pn["vmax"], plc,
                             emph=[pn["emph"]] + list(pn["small"].keys()))
    ex, ey = px(pn["emph"]), v2y(pn["vals"][pn["emph"]])
    bw = text_fit_w(P(pn["ev"], S("bold", 22, pn["vc"]))) + 0.05
    text(s, min(ex - 0.12, x0 + 3.62) - bw, ey - 0.47, bw, 0.4, P(pn["ev"], S("bold", 22, pn["vc"]), a="r", ls=1.0), anchor="m")
    if pn.get("call"):
        cw2 = text_fit_w(P(pn["call"], S("med", 11, pn["vc"]))) + 0.16
        box(s, ex - 0.12 - bw - 0.08 - cw2, ey - 0.4, cw2, 0.27, fill=PURP_T,
            paras=P(pn["call"], S("med", 11, pn["vc"]), a="c", ls=1.0), anchor="m", inset=0.04)
    for i, lab in pn["small"].items():
        vx, vy = px(i), v2y(pn["vals"][i])
        below = pn["vals"][i] <= min(pn["vals"][max(0, i - 1)], pn["vals"][min(len(pn["vals"]) - 1, i + 1)])
        text(s, vx - 0.1, vy + (0.06 if below else -0.32), 0.7, 0.26, P(lab, S("reg", 11, MUTE), ls=1.0), anchor="m")
    T(s, x0 + 0.1, 5.9, 3.73, 0.82, pn["tk"], 18, wt="bold", kw=pn["vc"], a="c", ls=1.12)
foot(s, "주: 가상 데이터(교체용). 출처: 재정미래부 경제동향(가상), 2026.11. 경제성장률은 실질 GDP 전기 대비.", y=6.92)

# ═════════════ 06 기회·도전 쌍원 ═════════════
s = body("원본 p-06 미러. 좌우 패널 가운데 큰 원(기회=하늘색 링, 위험=딥블루 링)과 십자 헤어라인 4분면. 각 분면은 '배경 + [파란 키워드] 전망' 2줄과 근거 한 줄. 미니 차트는 축 없는 막대 2~4개로만 쓴다.")
head(s, "3. ’27년 여건 점검", "[기회 요인]과 [하방 위험] 공존")
for x0, word, ring, wc in [(0.65, "기회", SKY, SKY), (6.9, "위험", DEEP, DEEP)]:
    card(s, x0, 1.45, 5.75, 5.4, r=0.16)
    cx0 = x0 + 2.875
    line(s, x0 + 0.25, 4.15, x0 + 5.5, 4.15, HAIR, w=0.75)
    line(s, cx0, 1.7, cx0, 6.6 if word == "기회" else 4.15, HAIR, w=0.75)
    box(s, cx0 - 0.95, 3.2, 1.9, 1.9, fill=WHITE, line=ring, lw=6, shape="oval",
        paras=P(word, S("black", 36, wc, spc=-1), a="c", ls=1.0), anchor="m", inset=0)
Lq = [(0.8, 1.85, "각국 [재정 확대]로\n대외 수요 개선", "주요 20개국 재정지출 증가율 ’27년 +4.1%"),
      (3.65, 1.85, "[설비투자] 붐 속\n[메모리 단가] 강세", "반도체 수출 ’26년 1,420 → ’27년 1,610억달러(+13.4%)"),
      (0.8, 5.3, "실질소득 회복에 힘입은\n[민간소비 반등]", "민간소비 증가율 ’26년 1.6% → ’27년 2.2%"),
      (3.65, 5.3, "국채시장 [지수 편입]으로\n[해외 자금] 유입 기대", "’27년 4월 편입 완료 예정")]
for x, y, h1, nt in Lq:
    T(s, x, y, 2.6, 0.75, h1, 15, wt="bold", a="c", ls=1.15)
    T(s, x, y + 0.82, 2.6, 0.5, nt, 10, col=MUTE, wt="reg", a="c", ls=1.15)
T(s, 7.05, 1.8, 2.6, 0.72, "보호무역 강화로\n[교역 증가세 약화]", 15, wt="bold", a="c", ls=1.15)
ch = bar_chart(s, 7.55, 2.5, 1.6, 0.7, ["’26", "’27"], [3.1, 2.4], [HAIR, SKY], 4.0, (0.1, 0.22, 0.8, 0.56), gap=80, lab=10, cat_size=8)
text(s, 9.1, 2.62, 0.5, 0.2, P("(%)", S("reg", 8, MUTE), ls=1.0))
T(s, 9.9, 1.8, 2.6, 0.72, "금리 경로 [불확실성]\n[환율 변동폭] 확대 우려", 15, wt="bold", a="c", ls=1.15)
T(s, 9.9, 2.62, 2.6, 0.5, "’26년 하반기 환율 변동성 상승", 10, col=MUTE, wt="reg", a="c")
T(s, 7.1, 5.22, 5.35, 0.72, "생산연령인구 감소로 [성장 잠재력 둔화]\n[가계부채]·[지역 격차] 부담 지속", 15, wt="bold", a="c", ls=1.15)
bar_chart(s, 8.5, 5.92, 2.6, 0.86, ["01~05", "11~15", "21~23", "26~30"], [4.8, 3.2, 2.2, 1.9],
          [GREEN, GREEN, GREEN, GREEN2], 5.8, (0.04, 0.18, 0.92, 0.6), gap=70, lab=9, cat_size=8)
text(s, 11.1, 6.05, 1.2, 0.2, P("[잠재성장률, %]", S("reg", 8, MUTE), ls=1.0))
foot(s, "주: 가상 전망치(교체용). 출처: 재정미래부 경제전망(가상), 2026.11.", y=6.92)

# ═════════════ 07 메모 오버레이 + 배지 6개 ═════════════
s = body("원본 p-07 미러(일회성 서사 장). 본문 상단 부제는 표지 슬로건을 노란 키워드로 반복하고, 가운데 기울어진 크림 메모지(7°)에 6대 방향을, 좌우 3개씩 원형 배지로 연결한다. 배지 색과 메모 행 색을 같게 맞춘다. 이 원형은 덱당 1회만 쓴다.")
head(s, "4. ’27년 재정운용 방향")
W30, Y30 = S("bold", 30, WHITE, spc=-0.5), S("bold", 30, YEL, spc=-0.5)
text(s, 1.0, 1.08, 11.3, 0.95, P([("’27년 재정, “", W30), ("미래에 대담하게, 민생에 두텁게", Y30), ("”", W30)], a="c", ls=1.0), anchor="m", check=False)
DIRS = [("01", "성장동력\n키우기", SKY, "전략산업 패키지 24.8조원 · 정책펀드 5.0조원"),
        ("02", "민생\n버팀목", PURP, "생계비 지원액 인상 · 골목 상권 자금 4.6조원"),
        ("03", "재정 운용\n혁신", TEAL, "저성과 사업 일몰제 · 감면 일몰 원칙 적용"),
        ("04", "지역균형\n발전", AMBER2, "지방교부세 확대 · 5극 성장거점 집중 지원"),
        ("05", "세입\n안정화", MUTE2, "세입 목표 401.6조원 · 미납 세금 데이터 매칭"),
        ("06", "재정\n지속가능성", ROYAL, "채무 상한선 입법 · 지출 구조조정")]
MC, MW, MH, MR = (6.75, 4.68), 3.9, 4.55, 7
mx0, my0 = MC[0] - MW / 2, MC[1] - MH / 2
BAD = [(1.45, 3.05), (2.75, 4.62), (1.6, 6.15), (11.55, 3.05), (10.3, 4.62), (11.6, 6.15)]
for k, ((no, lab, c, sub), (bx, by)) in enumerate(zip(DIRS, BAD)):
    ry = 0.62 + k * 0.64
    ex, ey = rot_pt(MC[0], MC[1], mx0 + (0.25 if k < 3 else 3.65), my0 + ry + 0.12, MR)
    sx = bx + (0.75 if k < 3 else -0.75)
    line(s, sx, by, ex, ey, c, w=1.5)
pp = box(s, mx0, my0, MW, MH, fill="FCFCF6", line=HAIR, lw=0.5, rot=MR)
X, Y = rot_rect(MC[0], MC[1], mx0 + 0.2, my0 + 0.16, 3.5, 0.32, MR)
text(s, X, Y, 3.5, 0.32, P("〈 2027년 재정운용 6대 방향 〉", S("bold", 12, INK), a="c", ls=1.0), anchor="m", rot=MR)
for k, (no, lab, c, sub) in enumerate(DIRS):
    ry = 0.62 + k * 0.64
    X, Y = rot_rect(MC[0], MC[1], mx0 + 0.25, my0 + ry, 3.4, 0.25, MR)
    box(s, X, Y, 3.4, 0.25, fill=c, rot=MR, paras=P(f"{no}  {lab.replace(chr(10), ' ')}", S("bold", 10.5, WHITE), ls=1.0),
        anchor="m", inset=0.08, inset_tb=0)
    X, Y = rot_rect(MC[0], MC[1], mx0 + 0.33, my0 + ry + 0.28, 3.3, 0.26, MR)
    text(s, X, Y, 3.3, 0.26, P("– " + sub, S("reg", 9, INK2), ls=1.0), anchor="m", rot=MR)
for (no, lab, c, sub), (bx, by) in zip(DIRS, BAD):
    box(s, bx - 0.75, by - 0.75, 1.5, 1.5, fill=WHITE, line=c, lw=5, shape="oval")
    text(s, bx - 0.7, by - 0.6, 1.4, 0.26, P(no, S("bold", 12, c if c != MUTE2 else MUTE), a="c", ls=1.0), anchor="m")
    text(s, bx - 0.7, by - 0.33, 1.4, 0.78, [P(l, S("bold", 15, INK, spc=-0.4), a="c", ls=1.05) for l in lab.split("\n")])

# ═════════════ 08 간지 Ⅱ ═════════════
s = D.slide(L_DIV, notes=notes(L_DIV, "원본 p-08 미러. 한 줄 섹션명은 가운데 1줄로 둔다. 동심원 배경은 레이아웃에 있으니 슬라이드에 다시 그리지 않는다."))
fill_tf(s.shapes.title.text_frame, P([ROMAN("Ⅱ"), ("2027년 예산안", S("bold", 44, WHITE, spc=-0.6))], a="c", ls=1.2))

# ═════════════ 09 총지출 임팩트 ═════════════
TOT = [("’23", 618.0), ("’24", 640.2), ("’25", 664.6), ("’26", 702.0), ("’27(안)", 742.0)]
REV26, REV27 = 670.5, 701.3
g27 = (TOT[4][1] / TOT[3][1] - 1) * 100
s = body("원본 p-05의 '패널 색 헤드라인 수치'를 키운 임팩트 장. 왼쪽 카드에 핵심 수치 1개(88pt, 단위는 30pt), 오른쪽에 추이 막대(강조 막대 1개만 하늘색). 수치를 바꾸면 증가율 줄과 오른쪽 콜아웃을 함께 고친다.")
head(s, "1. 총지출 규모", f"[{TOT[4][1]:.1f}조원], 전년 대비 [+{g27:.1f}%] 확장 편성")
card(s, 0.7, 1.55, 4.9, 5.3, r=0.14)
pill(s, 3.15, 1.3, 3.0, 0.5, "2027년 총지출(안)", SKY, size=19)
text(s, 0.95, 2.15, 4.4, 0.35, P("정부 총지출 · 본예산 기준", S("reg", 12, MUTE), a="c", ls=1.0), anchor="m")
text(s, 0.8, 2.45, 4.7, 1.5, P([(f"{TOT[4][1]:.1f}", S("bold", 88, SKY, spc=-3)), ("조원", S("bold", 30, INK, spc=-0.5))], a="c", ls=1.0),
     anchor="m", check=False)
KV = [("전년 대비", f"+{TOT[4][1]-TOT[3][1]:.1f}조원 · +{g27:.1f}%", SKY),
      ("총수입", f"{REV27:.1f}조원 (+{(REV27/REV26-1)*100:.1f}%)", INK),
      ("통합재정수지", f"{REV27-TOT[4][1]:.1f}조원", INK)]
for i, (k_, v_, c_) in enumerate(KV):
    yy = 4.2 + i * 0.68
    line(s, 1.0, yy, 5.3, yy, HAIR if i else INK, w=0.75 if i else 1.25)
    text(s, 1.05, yy + 0.08, 1.8, 0.5, P(k_, S("med", 14, MUTE), ls=1.0), anchor="m")
    text(s, 2.6, yy + 0.08, 2.7, 0.5, P(v_, S("bold", 18, c_, spc=-0.3), a="r", ls=1.0), anchor="m")
line(s, 1.0, 6.24, 5.3, 6.24, HAIR, w=0.75)
text(s, 1.0, 6.32, 4.3, 0.4, P("통합재정수지 = 총수입 − 총지출", S("reg", 10, MUTE), ls=1.0), anchor="m")
card(s, 5.95, 1.55, 6.68, 5.3, r=0.14)
pill(s, 9.29, 1.3, 2.4, 0.5, "총지출 추이", ROYAL, size=19)
text(s, 6.2, 1.98, 3, 0.3, P("[정부 총지출, 조원]", S("reg", 12, MUTE), ls=1.0), anchor="m")
plc = (0.04, 0.1, 0.92, 0.78)
cx_, cy_, cw_, chh = 6.25, 2.3, 6.1, 3.65
bar_chart(s, cx_, cy_, cw_, chh, [t for t, _ in TOT], [v for _, v in TOT], [HAIR, HAIR, HAIR, DOT, SKY], 840, plc,
          gap=70, lab=14, labc=INK, cat_size=12, cat_col=INK)
ccx, bwid, v2y, (PX, PY, PW, PH) = bar_geom(cx_, cy_, cw_, chh, plc, 5, 70, 840)
text(s, PX, 6.08, 1.0, 0.28, P("증가율", S("med", 10, MUTE), ls=1.0), anchor="m")
for i in range(1, 5):
    gr = (TOT[i][1] / TOT[i - 1][1] - 1) * 100
    text(s, ccx(i) - 0.6, 6.08, 1.2, 0.28, P(f"+{gr:.1f}%", S("bold" if i == 4 else "med", 12, SKY if i == 4 else MUTE), a="c", ls=1.0), anchor="m")
line(s, PX, 6.05, PX + PW, 6.05, HAIR, w=0.5)
cw2 = text_fit_w(P("최근 5년 최대 증가율", S("med", 11, KW2))) + 0.18
box(s, ccx(4) - bwid / 2 - 0.12 - cw2, v2y(742) - 0.45, cw2, 0.3, fill=SKY_T,
    paras=P("최근 5년 최대 증가율", S("med", 11, KW2), a="c", ls=1.0), anchor="m", inset=0.04)
text(s, 6.2, 6.45, 6.2, 0.3, P("주: 본예산 기준, ’27년은 정부안. 출처: 재정미래부 2027년 예산안(가상).", S("reg", 9, MUTE), ls=1.0), anchor="m")

# ═════════════ 10 분야별 배분 히어로 막대 ═════════════
F = [("보건·복지·고용", 253.0, 268.4), ("일반·지방행정", 112.5, 118.6), ("교육", 95.6, 98.2), ("국방", 63.5, 66.3),
     ("R&D", 31.6, 35.3), ("산업·중소기업·에너지", 30.2, 33.8), ("SOC", 27.0, 27.4), ("기타(농림·환경·문화 등)", 88.6, 94.0)]
assert abs(sum(f[2] for f in F) - TOT[4][1]) < 0.05 and abs(sum(f[1] for f in F) - TOT[3][1]) < 0.05
gr = [(b / a - 1) * 100 for _, a, b in F]
sh = [b / TOT[4][1] * 100 for _, _, b in F]
s = body("히어로 차트 장. 원본 막대 규칙(2D 막대, 강조 막대만 브랜드색, 축·격자 없음, 직접 라벨)을 슬라이드 전폭으로 키웠다. 오른쪽 '비중·증감률' 열은 막대 행에 맞춘 텍스트이므로 분야 수를 바꾸면 행 좌표를 다시 계산한다.")
head(s, "2. 분야별 재원배분", "[보건·복지·고용] 36.2%, [산업·R&D] 두 자릿수 증가")
card(s, 0.7, 1.55, 11.93, 5.3, r=0.14)
pill(s, 6.665, 1.3, 3.2, 0.5, "분야별 총지출(안)", SKY, size=19)
text(s, 0.95, 1.95, 4, 0.3, P("[2027년 예산안, 조원]", S("reg", 12, MUTE), ls=1.0), anchor="m")
text(s, 9.75, 1.95, 1.2, 0.3, P("비중", S("med", 11, MUTE), a="r", ls=1.0), anchor="m")
text(s, 11.0, 1.95, 1.4, 0.3, P("전년 대비", S("med", 11, MUTE), a="r", ls=1.0), anchor="m")
plc = (0.27, 0.02, 0.62, 0.96)
cx_, cy_, cw_, chh = 0.95, 2.3, 8.7, 4.3
ccy, bh, v2x, (PX, PY, PW, PH) = bar_geom(cx_, cy_, cw_, chh, plc, len(F), 55, 300, horizontal=True)
for i in range(len(F) + 1):
    yy = PY + PH / len(F) * i
    line(s, 0.95, yy, 12.4, yy, HAIR if 0 < i < len(F) else DOT, w=0.5 if 0 < i < len(F) else 0.75)
cols = [SKY if i == 0 else (TEAL if gr[i] >= 10 else DOT) for i in range(len(F))]
bar_chart(s, cx_, cy_, cw_, chh, [f[0] for f in F], [f[2] for f in F], cols, 300, plc, gap=55, horizontal=True,
          lab=13, labc=INK, cat_size=13, cat_col=INK)
for i in range(len(F)):
    yc = ccy(i)
    text(s, 9.75, yc - 0.17, 1.2, 0.34, P(f"{sh[i]:.1f}%", S("bold" if i == 0 else "med", 14, SKY if i == 0 else INK), a="r", ls=1.0), anchor="m")
    hi = gr[i] >= 10
    text(s, 11.0, yc - 0.17, 1.4, 0.34, P(f"+{gr[i]:.1f}%", S("bold" if hi else "med", 14, TEAL if hi else INK), a="r", ls=1.0), anchor="m")
text(s, 0.95, 6.5, 11.4, 0.28, P(f"주: 총지출 {TOT[4][1]:.1f}조원 기준, 비중은 반올림으로 합계가 100이 아닐 수 있음. 출처: 재정미래부 2027년 예산안(가상).",
                                S("reg", 9, MUTE), ls=1.0), anchor="m")

# ═════════════ 11 예산 총괄표 ═════════════
MEMO = ["생계급여 상향, 청년 일자리 패키지", "지방교부세 확대, 지역균형 재원", "늘봄학교 전면 확대, 대학 혁신지원", "첨단 전력 확충, 장병 처우 개선",
        "AI·반도체·바이오 원천기술", "전략산업 정책금융, 에너지 전환", "노후 인프라 안전 투자", "농림·환경·문화·외교·공공질서"]
s = body("원본에는 표가 없어 같은 문법(흰 패널 + 필 헤더 + 하늘색 머리행 + 헤어라인)으로 만든 확장 원형. 강조는 증감률 10% 이상 셀(teal 굵게)과 합계 행(연청 띠)만 쓴다. 행을 늘리면 행 높이 0.42in를 유지하고 패널을 키운다.")
head(s, "3. 분야별 예산 총괄", "8대 분야 모두 증액, [산업·R&D] 두 자릿수 증가")
card(s, 0.7, 1.55, 11.93, 5.3, r=0.14)
pill(s, 6.665, 1.3, 3.6, 0.5, "2027년 분야별 재원배분", ROYAL, size=19)
cw = [2.55, 1.25, 1.25, 1.15, 1.1, 1.0, 3.2]
rh = [0.42] + [0.42] * len(F) + [0.46]
tb = Table(s, 0.95, 1.98, cw, rh)
hd = ["분야", "’26 본예산", "’27 예산안", "증감액", "증감률", "비중", "주요 내용"]
for c, h in enumerate(hd):
    tb.cell(0, c, P(h, S("bold", 12, WHITE), a="l" if c in (0, 6) else "r", ls=1.0))
    tb.fill(0, c, SKY)
for r, ((nm, a, b), g_, s_, mm) in enumerate(zip(F, gr, sh, MEMO), start=1):
    hi = g_ >= 10
    vals = [nm, f"{a:.1f}", f"{b:.1f}", f"+{b-a:.1f}", f"+{g_:.1f}%", f"{s_:.1f}%", mm]
    for c, v in enumerate(vals):
        st = S("bold" if (c == 4 and hi) or c == 0 else "reg", 12 if c < 6 else 11, TEAL if (c == 4 and hi) else INK)
        tb.cell(r, c, P(v, st, a="l" if c in (0, 6) else "r", ls=1.0))
        tb.fill(r, c, WHITE)
    tb.hline(r, HAIR, 0.5)
tr = len(F) + 1
for c, v in enumerate(["합계", f"{TOT[3][1]:.1f}", f"{TOT[4][1]:.1f}", f"+{TOT[4][1]-TOT[3][1]:.1f}", f"+{g27:.1f}%", "100.0%", "총지출 기준"]):
    tb.cell(tr, c, P(v, S("bold", 12.5, INK if c != 4 else SKY), a="l" if c in (0, 6) else "r", ls=1.0))
    tb.fill(tr, c, BAND)
tb.hline(tr, INK, 1.0, side="T")
tb.finalize()
text(s, 0.95, 6.45, 11.4, 0.3, P("주: 단위 조원·%, 총지출 기준. 비중 합계는 반올림 차이로 100.0과 다를 수 있음. 출처: 재정미래부 2027년 예산안(가상).", S("reg", 9, MUTE), ls=1.0), anchor="m")

# ═════════════ 12 간지 Ⅲ ═════════════
s = D.slide(L_DIV, notes=notes(L_DIV, "원본 p-08 미러. 섹션 번호는 Ⅰ·Ⅱ·Ⅲ 로마숫자만 쓴다."))
fill_tf(s.shapes.title.text_frame, P([ROMAN("Ⅲ"), ("핵심 실행과제", S("bold", 44, WHITE, spc=-0.6))], a="c", ls=1.2))

# ═════════════ 13 필 헤더 패널 (p-09) ═════════════
s = body("원본 p-09 미러(본문 워크호스). 좌 큰 패널 + 우 상·하 패널, 각 패널 위에 캡슐 필(하늘·teal·로열). 헤더 콜론 뒤 노란 키워드는 1~2개. 칩 그리드는 흰 바탕 회색 테두리로만 쓴다.")
head(s, "1. 성장동력 키우기", "[미래전략산업] 집중 투자 + [민간투자] 마중물")
card(s, 0.45, 1.6, 6.0, 5.28, r=0.1)
pill(s, 3.45, 1.32, 4.3, 0.52, "’27년 전략산업 투자 패키지", SKY, size=19, capsule=True)
text(s, 3.4, 1.98, 2.85, 0.3, P("– 2027년 예산안 반영, 여러 부처 공동 편성", S("reg", 11, MUTE), a="r", ls=1.0), anchor="m")
PK = [("AI·반도체", 12.6), ("에너지 전환", 4.1), ("바이오·헬스", 3.4), ("미래차·이차전지", 2.8), ("첨단 인재", 1.9)]
for i, (nm, v) in enumerate(PK):
    yy = 2.48 + i * 0.6
    text(s, 0.75, yy, 1.95, 0.4, P(nm, S("bold", 15, INK, spc=-0.3), ls=1.0), anchor="m")
    bl = 2.45 * v / 12.6
    box(s, 2.75, yy + 0.08, bl, 0.24, fill=SKY if i == 0 else KW_T2)
    text(s, 2.75 + bl + 0.1, yy, 1.4, 0.4, P(f"{v:.1f}조원", S("bold", 14, KW2 if i == 0 else INK), ls=1.0), anchor="m")
line(s, 0.75, 5.55, 6.15, 5.55, INK, w=1.0)
text(s, 0.75, 5.62, 2, 0.5, P("합계", S("bold", 16, INK), ls=1.0), anchor="m")
text(s, 3.2, 5.6, 2.95, 0.55, P(f"{sum(v for _, v in PK):.1f}조원", S("bold", 26, SKY, spc=-0.6), a="r", ls=1.0), anchor="m")
T(s, 0.75, 6.25, 5.4, 0.5, "※ 패키지는 R&D·산업·교육 분야에 걸친 부처 합동 사업의 합계", 10.5, col=MUTE, wt="reg")
card(s, 6.8, 1.6, 6.1, 2.6, r=0.1)
pill(s, 9.85, 1.32, 3.3, 0.52, "민간투자 마중물", TEAL, size=19, capsule=True)
line(s, 9.85, 2.05, 9.85, 4.0, HAIR, w=0.75)
text(s, 7.0, 1.98, 2.7, 0.36, P("정책금융", S("bold", 16, INK), a="c", ls=1.0), anchor="m")
text(s, 7.0, 2.36, 2.7, 0.42, P("“50조원 + α 공급”", S("bold", 18, KW, spc=-0.3), a="c", ls=1.0), anchor="m")
T(s, 7.1, 2.88, 2.65, 1.2, "· 전략산업 정책펀드\n  (재정 5.0조원 + 민간 매칭)\n· 설비투자 세액공제 상향", 11.5, wt="reg", ls=1.25)
text(s, 10.0, 1.98, 2.75, 0.36, P("투자 위험 점검", S("bold", 16, INK), a="c", ls=1.0), anchor="m")
for i, (tg, tx) in enumerate([("금리", "금리 차액 보전\n2.1조원"), ("공급망", "핵심 소재 비축·대체선 확보"), ("점검", "월 1회 투자 점검회의")]):
    yy = 2.42 + i * 0.55
    rr(s, 10.05, yy, 0.72, 0.42, 0.08, fill=WHITE, line=KW, lw=1, paras=P(tg, S("bold", 11, KW), a="c", ls=1.0), anchor="m", inset=0.02)
    T(s, 10.85, yy - 0.02, 1.95, 0.46, tx, 10.5, wt="reg", anchor="m", ls=1.1)
card(s, 6.8, 4.62, 6.1, 2.26, r=0.1)
pill(s, 9.85, 4.36, 3.3, 0.52, "투자 기반 정비", ROYAL, size=19, capsule=True)
text(s, 7.0, 5.0, 2.5, 0.36, P("제도 기반", S("bold", 16, INK), a="c", ls=1.0), anchor="m")
T(s, 7.05, 5.42, 2.55, 1.3, "· 부처 합동 투자애로\n  해소반 상시 운영\n· 인허가 처리기한 단축\n  (평균 9 → 6개월)", 11.5, wt="reg", ls=1.2)
for i, cp in enumerate(["데이터", "입지", "인력", "세제", "금융", "실증특례"]):
    box(s, 9.75 + (i % 3) * 1.02, 5.0 + (i // 3) * 0.46, 0.96, 0.38, fill=WHITE, line=DOT, lw=0.75,
        paras=P(cp, S("med", 12, INK), a="c", ls=1.0), anchor="m", inset=0.02)
T(s, 9.7, 6.0, 3.1, 0.7, "→ 투자 프로젝트 [38건 · 21.5조원]\n    조기 착공 지원", 11.5, wt="med", ls=1.2)

# ═════════════ 14 4단 밴드 (p-12) ═════════════
s = body("원본 p-12 미러. 왼쪽 색 라벨 블록(퍼플→로열→teal→딥블루 순서 고정) + 오른쪽 흰 띠에 체크 불릿 2개씩. 띠 오른쪽 끝은 사진 자리 그라디언트. 띠 수를 5로 늘리면 높이를 1.25→1.0in로 줄인다.")
head(s, "2. 민생 버팀목", "[취약계층] 맞춤 지원 + [생계비] 덜어내기")
TIER = [("장바구니\n물가", PURP, ["[밥상 물가] 대응: 제철 농산물 할인 쿠폰 1.2조원, 수입선 다변화",
                                     "전기·가스 요금 [분할 인상] 원칙 + 대중교통 [정액 패스] 확대"]),
        ("첫 일자리", ROYAL, ["청년 [첫 직장] 12만 자리 + 구직 기간 [생활 수당] 지급",
                              "재교육 이용권 [1인 500만원] 지급, 디지털 실무 과정 신설"]),
        ("골목\n상권", TEAL, ["[운전자금 4.6조원] 공급, 고금리 대출 갈아타기 상시 운영",
                                     "가게 정리·재창업 단계 [빚 감면] 확대 + 지역 화폐 할인 지원"]),
        ("기초\n생활", DEEP, ["기준 소득선 [6.8% 상향] → 생계비 지원액 인상",
                                 "일하는 가구 장려금 [소득 요건 완화] + 방문 돌봄 [전 시군구 확대]"])]
for i, (lab, c, its) in enumerate(TIER):
    ty = 1.3 + i * 1.4
    lb = rr(s, 0.45, ty, 2.45, 1.25, 0.1, fill=c, paras=[P(l, S("bold", 21, WHITE, spc=-0.5), a="c", ls=1.1) for l in lab.split("\n")],
            anchor="m", inset=0.05)
    set_fill(lb, grad=[(0, c, 0.82), (1, c)], angle=90)
    pb = box(s, 3.0, ty, 9.9, 1.25, fill=WHITE)
    fade(s, 10.3, ty, 2.6, 1.25)
    item(s, 3.3, ty + 0.2, 7.6, its[0], c=KW)
    item(s, 3.3, ty + 0.68, 7.6, its[1], c=KW)

# ═════════════ 15 3열 개혁 (p-14) ═════════════
s = body("원본 p-14 미러. 3열 머리 블록(초록·앰버·하늘 세로 그라디언트) + 회색 과제 태그 + 점선 묶음 상자. 체크 색은 열 머리색을 따르고, 키워드는 모두 파랑으로 통일한다.")
head(s, "3. 재정 운용 혁신", "지출·세입·출자기관 [성과 중심] 재설계")
COLS = [("지출 관리", ["9BC67E", GREEN2], GREEN2, "coin"), ("세입 제도", [AMBER, AMBER3], AMBER2, "doc"), ("출연·출자기관", ["6D9ECC", KW], KW, "bldg")]
for k, (nm, gg, cc, gk) in enumerate(COLS):
    x0 = 0.42 + k * 4.265
    hb = box(s, x0, 1.5, 3.98, 0.72, fill=gg[1])
    set_fill(hb, grad=[(0, gg[0]), (1, gg[1])], angle=90)
    tw = text_fit_w(P(nm, S("bold", 24, WHITE)))
    text(s, x0 + 1.99 - tw / 2 - 0.25, 1.5, tw + 0.1, 0.72, P(nm, S("bold", 24, WHITE, spc=-0.5), ls=1.0), anchor="m")
    glyph(s, gk, x0 + 1.99 + tw / 2 + 0.25, 1.86, c=WHITE, k=1.1)
    box(s, x0, 2.22, 3.98, 4.72, fill=WHITE)
tag(s, 0.3, 1.2, "중점과제 07"); tag(s, 8.83, 1.2, "중점과제 09")
for gy, gh, lab, its in [(2.55, 1.95, "지출 효율화", ["저성과 사업 [일몰제] 도입", "겹치는 사업 [묶음 편성] 확대", "평가 지표: [결과 지표]로 일원화"]),
                         (4.78, 1.95, "열린 재정", ["주민 제안 사업 [배정 한도] 상향", "집행 실적 [월별 공시]", "[채무 상한선] 입법 마무리"])]:
    rr(s, 0.62, gy, 3.58, gh, 0.08, line=MUTE, lw=0.75, dash="dash")
    box(s, 1.36, gy - 0.17, 2.1, 0.34, fill=WHITE, line=GREEN2, lw=1, paras=P(lab, S("bold", 12, GREEN2), a="c", ls=1.0), anchor="m", inset=0.02)
    yy = gy + 0.32
    for t in its:
        yy = item(s, 0.82, yy, 3.3, t, c=GREEN2, size=13.5) + 0.12
yy = 2.5
for t, subs in [("[모험자본] 쪽으로 돈길 넓히기", ["- 5년 이상 보유 주식 배당 분리과세", "- 창업기업 투자액 소득공제 상향"]),
                ("첨단 [제조 거점] 국내 유치", ["- 반도체·배터리 신규 라인 공제율 가산", "- 지방 신설 공장 법인세 5년 감면"]),
                ("[감면 일몰] 원칙대로 적용", ["- 3년 넘게 연장된 감면 23건 종료", "- 해외 플랫폼 디지털 매출 과세 정비"])]:
    yy = item(s, 4.92, yy, 3.55, t, c=AMBER2, size=13.5, subs=subs, ssize=11.5) + 0.32
yy = 2.5
for t, subs in [("기관 평가를 [3개 등급]으로 단순화", ["- 경영평가 지표 48개 → 20개", "- 우수 기관 예산 재량 확대"]),
                ("[현장 사고] 기관장 연대 책임", []),
                ("[중첩 기능] 기관 간 이관", ["- 적자 3년 연속 기관 사업 재편"]),
                ("자회사 [신설 사전심사] 의무화", [])]:
    yy = item(s, 9.18, yy, 3.55, t, c=KW, size=13.5, subs=subs, ssize=11.5) + 0.3

# ═════════════ 16 소속청 간지 (p-15) ═════════════
s = D.slide(L_DIV, notes=notes(L_DIV, "원본 p-15 미러. 소속기관 묶음 간지는 로마숫자 없이 '기관 · 기관' + '업무보고' 2줄로 쓴다."))
fill_tf(s.shapes.title.text_frame, [P("세입관리청 · 공공조달청", S("bold", 46, WHITE, spc=-0.6), a="c", ls=1.2),
                                    P("업무보고", S("bold", 46, WHITE, spc=-0.6), a="c", ls=1.2)])

# ═════════════ 17 번호 막대 목록 (p-16) ═════════════
s = body("원본 p-16 미러(소속기관 1쪽 요약). 헤더는 기관명만, 상단에 '업무추진 방향' 박스 + 2줄 기조문(초록 키워드). 번호 막대 1은 연청, 2~4는 하늘 그라디언트, 5~7은 딥 네이비 그라디언트이며 막대 안 키워드는 노랑.")
head(s, "세입관리청 업무보고")
rr(s, 0.45, 1.18, 2.35, 0.82, 0.12, fill=INK2, line=WHITE, lw=1.5,
   paras=[P("’27년", S("bold", 16, WHITE), a="c", ls=1.05), P("운영 기조", S("bold", 16, WHITE), a="c", ls=1.05)], anchor="m")
G1 = S("bold", 15, GREEN)
text(s, 3.0, 1.15, 9.9, 0.9, [P(mk("[예측 가능한 세입]과 [납세자 편의]를 함께 높이는 한 해", S("bold", 15, WHITE), G1), a="c", ls=1.25),
                             P(mk("»  자동 신고 · 미납 회수 · 역외 추적의 [세 갈래 과제]에 집중", S("med", 15, WHITE), G1), a="c", ls=1.25)], anchor="m")
rr(s, 0.45, 2.17, 12.45, 4.82, 0.1, fill=WHITE)


def nbar(s, x, y, w, n, src, kind):
    gmap = {"light": [(0, KW_T), (1, "E8F0F8")], "sky": [(0, KW2), (1, SKY)], "deep": [(0, INK2), (1, KW)]}
    b = box(s, x, y, w, 0.4, fill=KW, shape="round", adj=[0.5])
    set_fill(b, grad=gmap[kind], angle=0)
    tc = INK if kind == "light" else WHITE
    text(s, x + 0.12, y, 0.32, 0.4, P(str(n), S("light", 18, KW if kind == "light" else WHITE), a="c", ls=1.0), anchor="m")
    line(s, x + 0.55, y + 0.06, x + 0.47, y + 0.34, tc, w=0.75)
    text(s, x + 0.66, y, w - 0.75, 0.4, P(mk(src, S("bold", 15, tc, spc=-0.3), S("bold", 15, KW if kind == "light" else YEL, spc=-0.3)), ls=1.0), anchor="m")


nbar(s, 0.65, 2.32, 5.85, 1, "[세입 전망] 오차 1% 이내 관리", "light")
T(s, 6.8, 2.24, 5.95, 0.6, "· ’27년 소관 세입 목표 [401.6조원](’26년 대비 +18.2조원)\n· 분기별 세수 점검회의로 전망 오차 조기 수정", 11.5, wt="reg", ls=1.2)
line(s, 0.65, 2.94, 12.7, 2.94, DOT, w=0.75, dash="dash")
NB = [(2, "[미납 세금] 회수에 [데이터 매칭] 도입", ["금융·부동산 거래 자료 자동 대조로 숨긴 재산 탐지", "일시적 자금난 납세자는 분납 기간 최대 24개월", "5억원 이상 장기 미납자는 출국 규제 강화"]),
      (3, "[자동 신고]로 납세자 [작성 시간] 단축", ["근로·사업소득을 미리 채운 신고서 전 국민 제공", "’27년 음성 상담 봇 개통, ’29년 신고 앱 통합", "신고 오류 실시간 안내 기능 추가"]),
      (4, "[영세 사업자]의 세무 [행정 부담] 경감", ["연 매출 8천만원 이하 사업자 장부 간소화", "납부기한 연장 신청 온라인 즉시 승인", "청년 창업자 첫 2년 세무 상담 무료"]),
      (5, "[고의적 세금 회피]에 무관용 원칙 적용", ["차명계좌·현금 매출 누락 집중 분석", "편법 증여 의심 고가 자산 취득 검증", "허위 세금계산서 발행 조직 합동 단속"]),
      (6, "[감면 남용]을 막는 사후 검증 강화", ["감면받은 기업의 사후 요건 3년간 추적", "디지털 자산 거래소 자료 분기별 수집", "대형 조세 불복 사건 전담 변호인단 운영"]),
      (7, "[해외 진출 기업]의 [세무 위험] 완화", ["국가 간 세무 분쟁 조정 기간 단축", "신흥 시장 세무 안내 창구 4곳 개설", "국외 소득 신고 서식을 하나로 통합"])]
for j, (n, src, subs) in enumerate(NB):
    x0 = 0.65 if j < 3 else 6.85
    y0 = 3.06 + (j % 3) * 1.27
    nbar(s, x0, y0, 5.85, n, src, "sky" if n <= 4 else "deep")
    text(s, x0 + 0.2, y0 + 0.46, 5.6, 0.76, [P("·  " + t, S("reg", 10.5, INK2), ls=1.2) for t in subs])

# ═════════════ 18 허브 4분면 (p-18) ═════════════
s = body("원본 p-18 미러. 4개 패널 모서리에 캡슐 필(좌상 하늘·우상 딥네이비·좌하 초록·우하 퍼플), 가운데 네이비 원에 기관 비전 3~4줄. 패널 텍스트는 원과 겹치지 않게 바깥쪽 4.2in 폭 안에 둔다.")
head(s, "공공조달청 업무보고")
QD = [(0.45, 1.38, "계약 제도 정비", SKY, "l", [("광역 지자체 [자체 계약] 권한 확대", ["’27년 4개 시도 우선 적용 → ’28년 모든 시도로"]),
                                              ("입찰 [담당자 재량] 축소", ["평가위원 무작위 배정·평가표 사후 열람", "금품 제공 업체 2년간 입찰 참가 제한"])]),
      (6.95, 1.38, "신기술 구매", INK2, "r", [("[첫 구매] 보증으로 신제품 판로", ["’30년 누적 4천 개 제품 · 2.5조원 구매", "기관 시험 사용 후 성능 확인서 발급"]),
                                          ("[성장 단계별] 납품 기회 확대", ["시제품 → 소량 → 다량 구매 3단계 연계"])]),
      (0.45, 4.2, "디지털 조달", GREEN2, "l", [("[소프트웨어 구매] 절차 간소화", ["클라우드 구독형 계약 표준안 마련", "기술 검증 기간 90일 → 45일"]),
                                          ("[전자계약 시스템] 전면 개편", ["가격 조사·서류 검토 자동화로 처리 기간 단축"])]),
      (6.95, 4.2, "시장 질서", PURP, "r", [("[담합 징후] 조기 경보 운영", ["낙찰률 이상 패턴 자동 탐지, 제재금 상향"]),
                                         ("[수주 쏠림] 완화", ["상위 10개사 점유율 연 단위 공표", "신규 참여 기업 가점 2점 부여"])])]
for x0, y0, lab, c, side, its in QD:
    rr(s, x0, y0, 5.93, 2.6, 0.14, fill=WHITE)
    top = y0 < 3
    px_ = x0 + 0.15 if side == "l" else x0 + 5.93 - 0.15 - 2.3
    pill(s, px_ + 1.15, y0 - 0.22 if top else y0 + 2.6 - 0.28, 2.3, 0.48, lab, c, size=18, capsule=True)
    tx = x0 + 0.3 if side == "l" else x0 + 1.45
    yy = y0 + (0.42 if top else 0.25)
    for h1, subs in its:
        yy = sq(s, tx, yy, 4.2, h1, subs) + 0.12
oc = box(s, 6.69 - 1.45, 4.04 - 1.45, 2.9, 2.9, fill=INK, line=KW, lw=2.5, shape="oval")
set_fill(oc, grad=[(0, INK2), (1, INK)], kind="circle")
o2 = box(s, 6.69 - 1.6, 4.04 - 1.6, 3.2, 3.2, line=KW_T2, lw=1, shape="oval"); line_alpha(o2, 0.6)
text(s, 5.39, 3.0, 2.6, 2.1, [P("구매력을 정책으로", S("med", 12, KW_T2), a="c", ls=1.3),
                              P("좋은 기술은 빠르게", S("bold", 18, WHITE, spc=-0.4), a="c", ls=1.2),
                              P("작은 기업엔 공평하게", S("bold", 18, WHITE, spc=-0.6), a="c", ls=1.2),
                              P("모든 계약은 투명하게", S("bold", 18, WHITE, spc=-0.6), a="c", ls=1.2)], anchor="m")

# ═════════════ 19 마무리 (p-19) ═════════════
s = D.slide(L_DARK, notes=notes(L_DARK, "원본 p-19 미러. 순검정 배경 + 표지 슬로건 반복(Bold 44pt 흰색). 다짐 2줄 → 기관 2줄 → '감사합니다' 순서를 지킨다. 다짐 문장의 술어만 연청으로 둔다."))
bg(s, "000000")
gl = box(s, 7.8, -1.6, 7.0, 3.6, fill=SKY, shape="oval")
set_fill(gl, grad=[(0, KW, 0.40), (0.6, GLOW, 0.15), (1, "000000", 0.0)], kind="circle")
ln = line(s, 9.4, 0.9, 13.333, 0.05, CYAN, w=0.75); line_alpha(ln, 0.35)
W44 = S("bold", 44, WHITE, spc=-0.8)
text(s, 1.0, 1.15, 11.33, 1.25, P("미래에 대담하게", W44, a="c", ls=1.0),
     anchor="b", check=False)
text(s, 1.0, 2.5, 11.33, 0.8, P([("집행 성과로 ", S("bold", 40, WHITE, spc=-0.8)), ("답하겠습니다", S("bold", 40, KW_T2, spc=-0.8))], a="c", ls=1.0), anchor="m")
text(s, 1.0, 3.95, 11.33, 0.45, P("함께 뛰는 세 기관", S("bold", 19, WHITE), a="c", ls=1.0), anchor="m")
text(s, 1.0, 4.45, 11.33, 0.6, P("재정미래부 · 세입관리청 · 공공조달청", S("bold", 27, WHITE, spc=-0.5), a="c", ls=1.0), anchor="m")
text(s, 1.0, 5.6, 11.33, 0.55, P("감사합니다", S("bold", 24, WHITE), a="c", ls=1.0), anchor="m")

# ═════════════ 저장 ═════════════
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "agenda", "section-divider", "milestone-ribbon", "three-panel-line-chart", "opportunity-challenge-circles",
         "policy-memo-badges", "section-divider-2", "total-spending-impact", "sector-allocation-hero-bar", "budget-summary-table",
         "section-divider-3", "pill-panel-workhorse", "four-tier-bands", "three-column-reform", "agency-divider",
         "agency-numbered-bars", "agency-hub-quadrants", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 5, 7, 10, 14], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print("slides", len(D.prs.slides), "warn", len(WARN))
