# -*- coding: utf-8 -*-
"""ppt-msit-ai-three-powers v5 — 정부 부처 업무계획 발표자료 미러 템플릿.
원본 문법(옅은 블루 배경 · 네이비 '상반기 핵심과제' 리본 · 'NN ─ 섹션' 인디케이터 · 로열 탭+브래킷 ·
블루→퍼플 연결 원 3대 전략 · 방사형 거버넌스)을 가상 기관 '디지털과학부'로 템플릿화."""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _strip_style, WARN
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.util import Pt

# ── 팔레트: 원본 tokens.json + 원본 PNG 실측 틴트(같은 계열) ─────────────────────
NAVY, IND, ROYAL, BAND, HL = "002060", "172A88", "0F41BD", "1A4BC6", "2277F2"
SKY = "4593F6"      # p-4 알약·p-8 헤더 실측(2277F2 계열 틴트)
LB = "4F99F1"       # 인디케이터 실측 4F99F6 ≈ tokens #4F99F1
P1, P2, P3 = "2366D9", "4369EE", "4857D6"   # 3대 전략 원
V1, V2 = "4F7BF1", "616EEA"                 # p-7 보라 띠 실측(P2·P3 계열 틴트)
BG, CARD, SOFT, WHITE = "E7F1FA", "E0EEF9", "F4F9FC", "FFFFFF"
TXT, MUT, MUT2, CAP = "1C2848", "3C4860", "485F8E", "6B7787"
CONN, BORDER, COVL, COVR, GLOW, AIB, OUTER = "C5D3E2", "D3DAE6", "D9EBF7", "36A3F5", "A8D2F2", "5398FF", "83B6E5"
ML, MR, SW, SH = 0.59, 12.74, 13.333, 7.5
BG_GRAD = [(0, SOFT), (0.5, BG), (1, COVL)]

D = Deck({"name": "Digital Science Ministry Briefing",
          "colors": {"dk1": TXT, "lt1": WHITE, "dk2": NAVY, "lt2": BG, "accent1": ROYAL, "accent2": HL,
                     "accent3": P1, "accent4": P2, "accent5": P3, "accent6": LB, "hlink": ROYAL, "folHlink": IND},
          "major": "Pretendard ExtraBold", "minor": "Pretendard"})
L_COV, L_BODY, L_BARE, L_HEAD, L_DIV = "01 표지", "02 본문 · 핵심과제 리본", "03 본문 · 리본 없음", "04 중앙 헤드라인", "05 전략 간지"
D.keep_layouts({0: L_COV, 1: L_BARE, 2: L_HEAD, 5: L_BODY, 6: L_DIV})
TT = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)


def phs(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def keep_only(lo, types):
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in types:
            ph._element.getparent().remove(ph._element)


keep_only(D.layouts[L_COV], TT + (PP_PLACEHOLDER.SUBTITLE,))
for _n in (L_BODY, L_BARE, L_HEAD):
    keep_only(D.layouts[_n], TT)
keep_only(D.layouts[L_DIV], ())

style_placeholder(phs(D.layouts[L_COV], *TT)[0], ML, 2.42, 9.2, 2.3, 60, "black", IND, spc=-1.5, ls=1.12,
                  prompt="표지 제목 — 2줄, 12자 안팎")
style_placeholder(phs(D.layouts[L_COV], PP_PLACEHOLDER.SUBTITLE)[0], ML, 1.80, 8.0, 0.45, 19, "med", TXT,
                  prompt="기관명 0000년도 업무계획")
for _n in (L_BODY, L_BARE):
    style_placeholder(phs(D.layouts[_n], *TT)[0], ML, 0.76, 11.2, 1.12, 30, "xbold", NAVY, spc=-0.8, ls=1.04,
                      prompt="결론형 제목 2줄 — ~하겠습니다.")
style_placeholder(phs(D.layouts[L_HEAD], *TT)[0], 0.6, 1.08, 12.13, 0.8, 36, "xbold", NAVY, spc=-1.0, ls=1.1,
                  align="c", prompt="중앙 헤드라인 — 핵심어만 블루")


# ── 공통 헬퍼 ─────────────────────────────────────────────────────────────
def ang(deg):
    return deg * 0.6       # DrawingML 각도(60000/deg) → python-pptx 정규값(/100000)


def shp(s, kind, x, y, w, h, fill=None, adj=None, rot=0):
    a = s.shapes.add_shape(kind, E(x), E(y), E(w), E(h))
    _strip_style(a)
    if fill:
        a.fill.solid(); a.fill.fore_color.rgb = rgb(fill)
    else:
        a.fill.background()
    a.line.fill.background()
    if adj:
        for i, v in enumerate(adj):
            a.adjustments[i] = v
    if rot:
        a.rotation = rot
    return a


def ring(s, cx, cy, d, a1, a2, th, stops, angle=45):
    """유리 리본 조각(원본 표지·코너의 반투명 3D 리본을 평면 그라디언트 호로 번역)."""
    r = box(s, cx - d / 2, cy - d / 2, d, d, fill=WHITE, shape="arc", adj=[ang(a1), ang(a2), th])
    set_fill(r, grad=stops, angle=angle)
    return r


GL_A = [(0, WHITE, 0.92), (0.55, GLOW, 0.7), (1, COVR, 0.5)]
GL_B = [(0, WHITE, 0.85), (1, LB, 0.55)]


def sphere(s, cx, cy, d):
    o = box(s, cx - d / 2, cy - d / 2, d, d, fill=WHITE, shape="oval")
    set_fill(o, grad=[(0, WHITE, 0.95), (0.6, GLOW, 0.8), (1, LB, 0.65)], kind="circle")
    h = box(s, cx - d * 0.30, cy - d * 0.34, d * 0.30, d * 0.2, fill=WHITE, shape="oval", rot=-30)
    set_fill(h, WHITE, alpha=0.75)


def tx(s, x, y, w, h, content, st, a="l", anchor="t", ls=1.15, check=True):
    return text(s, x, y, w, h, P(content, st, a=a, ls=ls), anchor=anchor, check=check)


def paras(lines, st, a="l", ls=1.15):
    return [P(t, st, a=a, ls=ls) for t in lines]


def set_title(s, lines, size=30, color=NAVY, a="l", w=11.2, h=1.12, runs=None, ls=1.04):
    st = S("xbold", size, color, spc=-0.8 if size < 34 else -1.0)
    ps = runs if runs else [P(t, st, a=a, ls=ls) for t in lines]
    fill_tf(s.shapes.title.text_frame, ps)
    _check_fit(ps, w, h, label="title")


def place_title(s, x, y, w, h):
    t = s.shapes.title
    t.left, t.top, t.width, t.height = E(x), E(y), E(w), E(h)


def indicator(s, num, label):
    st1 = S("xbold", 16, LB)
    w1 = text_fit_w(P(num, st1))
    text(s, ML, 0.40, w1 + 0.06, 0.3, P(num, st1), anchor="m")
    x = ML + w1 + 0.13
    line(s, x, 0.555, x + 0.3, 0.555, LB, 0.75)
    text(s, x + 0.4, 0.40, 9.0, 0.3, P(label, S("reg", 13.5, LB)), anchor="m")


RIB_X = [(2.62, 3.55), (6.36, 3.55), (10.1, 2.64)]


def ribbon(s, items):
    for (x, w), t in zip(RIB_X, items):
        box(s, x, 6.962, 0.075, 0.075, fill=WHITE)
        text(s, x + 0.17, 6.78, w - 0.17, 0.38, P(t, S("reg", 15, WHITE)), anchor="m")


def tab(s, x, y, w, label, h=0.38, size=18, to=None, drop=None, a="l", inset=0.45, fill=ROYAL):
    st = S("bold", size, WHITE)
    w = max(w, text_fit_w(P(label, st)) + 2 * inset + 0.12)
    box(s, x, y, w, h, fill=fill, paras=P(label, st, a=a), anchor="m", inset=inset, inset_tb=0)
    if to:
        line(s, x + w, y + h / 2, to, y + h / 2, ROYAL, 0.75)
        if drop:
            line(s, to, y + h / 2, to, y + h / 2 + drop, ROYAL, 0.75)


def band(s, x, y, w, label, h=0.34, size=16, fill=ROYAL, grad=None):
    b = box(s, x, y, w, h, fill=fill, paras=P(label, S("bold", size, WHITE), a="c"), anchor="m", inset=0.1, inset_tb=0)
    if grad:
        set_fill(b, grad=grad, angle=0)
    return b


def pill(s, x, y, w, label, h=0.36, size=16, fill=SKY, color=WHITE, face="bold"):
    return box(s, x, y, w, h, fill=fill, shape="round", adj=[0.5],
               paras=P(label, S(face, size, color), a="c"), anchor="m", inset=0.05, inset_tb=0)


def panel(s, x, y, w, h, fill=WHITE, r=0.08):
    return box(s, x, y, w, h, fill=fill, shape="round", adj=[min(0.5, r / min(w, h))])


def foot(s, t, y=6.18, x=ML, w=12.0):
    tx(s, x, y, w, 0.24, t, S("reg", 10, CAP))


def neck_pts(x1, x2, cy, R, hw, n=14):
    Dd = x2 - x1
    mx = (x1 + x2) / 2
    rn = ((Dd / 2) ** 2 + hw ** 2 - R ** 2) / (2 * (R - hw))
    yc = rn + hw
    k = R / (R + rn)
    qu, ql = (mx, cy - yc), (mx, cy + yc)

    def tg(cx_, q):
        return (cx_ + (q[0] - cx_) * k, cy + (q[1] - cy) * k)
    t1, t2, b1, b2 = tg(x1, qu), tg(x2, qu), tg(x1, ql), tg(x2, ql)
    a1, a2 = math.atan2(t1[1] - qu[1], t1[0] - qu[0]), math.atan2(t2[1] - qu[1], t2[0] - qu[0])
    c1, c2 = math.atan2(b2[1] - ql[1], b2[0] - ql[0]), math.atan2(b1[1] - ql[1], b1[0] - ql[0])
    up = [(qu[0] + rn * math.cos(a1 + (a2 - a1) * i / n), qu[1] + rn * math.sin(a1 + (a2 - a1) * i / n)) for i in range(n + 1)]
    lo = [(ql[0] + rn * math.cos(c1 + (c2 - c1) * i / n), ql[1] + rn * math.sin(c1 + (c2 - c1) * i / n)) for i in range(n + 1)]
    return up + lo


def linked(s, cxs, cy, d, cols, hw_ratio=0.113):
    """원본 p-3의 '목이 이어진 원 3개'(메타볼). 목 → 원 순서로 그린다."""
    R = d / 2
    for i in range(len(cxs) - 1):
        nk = poly(s, neck_pts(cxs[i], cxs[i + 1], cy, R, R * hw_ratio), fill=cols[i])
        if cols[i] != cols[i + 1]:
            set_fill(nk, grad=[(0, cols[i]), (1, cols[i + 1])], angle=0)
    return [box(s, cx - R, cy - R, d, d, fill=c, shape="oval") for cx, c in zip(cxs, cols)]


def glyph(s, k, cx, cy, u, c=HL):
    """평면 모노크롬 블루 픽토그램(원본 아이콘 문법). 외부 아이콘 미사용."""
    if k == "won":
        text(s, cx - u / 2, cy - u / 2, u, u, P("₩", S("xbold", round(u * 50), c), a="c"), anchor="m", check=False)
    elif k == "ai":
        text(s, cx - u / 2, cy - u / 2, u, u, P("AI", S("black", round(u * 36), c), a="c"), anchor="m", check=False)
    elif k == "person":
        box(s, cx - 0.17 * u, cy - 0.45 * u, 0.34 * u, 0.34 * u, fill=c, shape="oval")
        box(s, cx - 0.34 * u, cy - 0.06 * u, 0.68 * u, 0.5 * u, fill=c, shape="round", adj=[0.5])
    elif k == "people":
        for dx, cc in ((0.2, LB), (-0.18, c)):
            box(s, cx + dx * u - 0.13 * u, cy - 0.40 * u, 0.26 * u, 0.26 * u, fill=cc, shape="oval")
            box(s, cx + dx * u - 0.25 * u, cy - 0.08 * u, 0.5 * u, 0.46 * u, fill=cc, shape="round", adj=[0.5])
    elif k == "chip":
        box(s, cx - 0.26 * u, cy - 0.26 * u, 0.52 * u, 0.52 * u, fill=c)
        box(s, cx - 0.12 * u, cy - 0.12 * u, 0.24 * u, 0.24 * u, fill=WHITE)
        for t in (-0.14, 0, 0.14):
            line(s, cx + t * u, cy - 0.42 * u, cx + t * u, cy - 0.26 * u, c, 1.25)
            line(s, cx + t * u, cy + 0.26 * u, cx + t * u, cy + 0.42 * u, c, 1.25)
            line(s, cx - 0.42 * u, cy + t * u, cx - 0.26 * u, cy + t * u, c, 1.25)
            line(s, cx + 0.26 * u, cy + t * u, cx + 0.42 * u, cy + t * u, c, 1.25)
    elif k == "rocket":
        poly(s, [(cx, cy - 0.48 * u), (cx + 0.13 * u, cy - 0.22 * u), (cx + 0.13 * u, cy + 0.22 * u),
                 (cx - 0.13 * u, cy + 0.22 * u), (cx - 0.13 * u, cy - 0.22 * u)], fill=c)
        poly(s, [(cx - 0.13 * u, cy), (cx - 0.3 * u, cy + 0.3 * u), (cx - 0.13 * u, cy + 0.22 * u)], fill=c)
        poly(s, [(cx + 0.13 * u, cy), (cx + 0.3 * u, cy + 0.3 * u), (cx + 0.13 * u, cy + 0.22 * u)], fill=c)
        poly(s, [(cx - 0.08 * u, cy + 0.27 * u), (cx + 0.08 * u, cy + 0.27 * u), (cx, cy + 0.48 * u)], fill=LB)
        box(s, cx - 0.05 * u, cy - 0.14 * u, 0.1 * u, 0.1 * u, fill=WHITE, shape="oval")
    elif k == "globe":
        box(s, cx - 0.38 * u, cy - 0.38 * u, 0.76 * u, 0.76 * u, line=c, lw=1.5, shape="oval")
        box(s, cx - 0.17 * u, cy - 0.38 * u, 0.34 * u, 0.76 * u, line=c, lw=1.25, shape="oval")
        line(s, cx - 0.38 * u, cy, cx + 0.38 * u, cy, c, 1.25)
        line(s, cx - 0.33 * u, cy - 0.19 * u, cx + 0.33 * u, cy - 0.19 * u, c, 1.0)
        line(s, cx - 0.33 * u, cy + 0.19 * u, cx + 0.33 * u, cy + 0.19 * u, c, 1.0)
    elif k == "build":
        poly(s, [(cx - 0.42 * u, cy - 0.2 * u), (cx, cy - 0.46 * u), (cx + 0.42 * u, cy - 0.2 * u)], fill=c)
        for t in (-0.27, -0.09, 0.09, 0.27):
            box(s, cx + t * u - 0.05 * u, cy - 0.14 * u, 0.1 * u, 0.42 * u, fill=c)
        box(s, cx - 0.44 * u, cy + 0.32 * u, 0.88 * u, 0.1 * u, fill=c)
    elif k == "doc":
        box(s, cx - 0.27 * u, cy - 0.38 * u, 0.54 * u, 0.76 * u, line=c, lw=1.5)
        for i, t in enumerate((-0.2, -0.06, 0.08)):
            line(s, cx - 0.15 * u, cy + t * u, cx + (0.15 if i < 2 else 0.02) * u, cy + t * u, c, 1.25)
        poly(s, [(cx + 0.02 * u, cy + 0.22 * u), (cx + 0.1 * u, cy + 0.3 * u), (cx + 0.24 * u, cy + 0.12 * u)],
             line=c, lw=1.75, closed=False)
    elif k == "atom":
        for r in (0, 60, 120):
            box(s, cx - 0.42 * u, cy - 0.15 * u, 0.84 * u, 0.3 * u, line=c, lw=1.25, shape="oval", rot=r)
        box(s, cx - 0.08 * u, cy - 0.08 * u, 0.16 * u, 0.16 * u, fill=c, shape="oval")
    elif k == "dna":
        n = 16
        pa = [(cx + 0.18 * u * math.sin(i / n * 2 * math.pi), cy - 0.42 * u + 0.84 * u * i / n) for i in range(n + 1)]
        pb = [(2 * cx - x, y) for x, y in pa]
        poly(s, pa, line=c, lw=1.75, closed=False)
        poly(s, pb, line=LB, lw=1.75, closed=False)
        for i in (2, 6, 10, 14):
            x, y = pa[i]
            line(s, x, y, 2 * cx - x, y, c, 1.0)
    elif k == "bolt":
        poly(s, [(cx + 0.08 * u, cy - 0.46 * u), (cx - 0.24 * u, cy + 0.06 * u), (cx - 0.02 * u, cy + 0.06 * u),
                 (cx - 0.1 * u, cy + 0.46 * u), (cx + 0.24 * u, cy - 0.08 * u), (cx + 0.02 * u, cy - 0.08 * u)], fill=c)
    elif k == "gem":
        poly(s, [(cx - 0.38 * u, cy - 0.12 * u), (cx - 0.18 * u, cy - 0.34 * u), (cx + 0.18 * u, cy - 0.34 * u),
                 (cx + 0.38 * u, cy - 0.12 * u), (cx, cy + 0.4 * u)], line=c, lw=1.5)
        line(s, cx - 0.38 * u, cy - 0.12 * u, cx + 0.38 * u, cy - 0.12 * u, c, 1.0)
        line(s, cx - 0.12 * u, cy - 0.12 * u, cx, cy + 0.4 * u, c, 1.0)
        line(s, cx + 0.12 * u, cy - 0.12 * u, cx, cy + 0.4 * u, c, 1.0)
    elif k == "ring":
        box(s, cx - 0.44 * u, cy - 0.22 * u, 0.88 * u, 0.44 * u, line=c, lw=2.5, shape="oval")
        box(s, cx - 0.18 * u, cy - 0.07 * u, 0.36 * u, 0.14 * u, line=LB, lw=1.25, shape="oval")
        line(s, cx, cy - 0.42 * u, cx, cy - 0.26 * u, c, 1.25)
        line(s, cx, cy + 0.26 * u, cx, cy + 0.42 * u, c, 1.25)
    elif k == "lock":
        box(s, cx - 0.2 * u, cy - 0.46 * u, 0.4 * u, 0.56 * u, fill=c, shape="arc", adj=[ang(180), ang(0), 0.16])
        box(s, cx - 0.3 * u, cy - 0.16 * u, 0.6 * u, 0.56 * u, fill=c, shape="round", adj=[0.12])
        box(s, cx - 0.05 * u, cy + 0.02 * u, 0.1 * u, 0.2 * u, fill=WHITE, shape="round", adj=[0.5])
    elif k == "shield":
        poly(s, [(cx, cy - 0.44 * u), (cx + 0.36 * u, cy - 0.3 * u), (cx + 0.32 * u, cy + 0.12 * u), (cx, cy + 0.44 * u),
                 (cx - 0.32 * u, cy + 0.12 * u), (cx - 0.36 * u, cy - 0.3 * u)], fill=c)
        poly(s, [(cx - 0.15 * u, cy), (cx - 0.03 * u, cy + 0.12 * u), (cx + 0.17 * u, cy - 0.12 * u)],
             line=WHITE, lw=1.75, closed=False)
    elif k == "cap":
        poly(s, [(cx - 0.26 * u, cy - 0.02 * u), (cx - 0.26 * u, cy + 0.26 * u), (cx, cy + 0.36 * u),
                 (cx + 0.26 * u, cy + 0.26 * u), (cx + 0.26 * u, cy - 0.02 * u)], fill=LB)
        poly(s, [(cx - 0.46 * u, cy - 0.12 * u), (cx, cy - 0.34 * u), (cx + 0.46 * u, cy - 0.12 * u), (cx, cy + 0.1 * u)], fill=c)
        line(s, cx + 0.4 * u, cy - 0.1 * u, cx + 0.4 * u, cy + 0.24 * u, c, 1.25)
    elif k == "net":
        pts = [(cx + a * u, cy + b * u) for a, b in ((-0.3, -0.25), (0.3, -0.3), (0.0, 0.04), (-0.32, 0.3), (0.32, 0.28))]
        for i, j in ((0, 2), (1, 2), (2, 3), (2, 4), (0, 1), (3, 4)):
            line(s, *pts[i], *pts[j], c, 1.0)
        for x, y in pts:
            box(s, x - 0.08 * u, y - 0.08 * u, 0.16 * u, 0.16 * u, fill=c, shape="oval")
    elif k == "bars":
        for i, hh in enumerate((0.3, 0.52, 0.78)):
            box(s, cx - 0.36 * u + i * 0.27 * u, cy + 0.38 * u - hh * u, 0.18 * u, hh * u, fill=c if i == 2 else LB)


def holder(s, cx, cy, d, k, fill=CARD, gc=HL, ring_c=WHITE):
    box(s, cx - d / 2, cy - d / 2, d, d, fill=fill, line=ring_c, lw=1.5, shape="oval")
    glyph(s, k, cx, cy, d * 0.56, gc)


def centered_rule_line(s, y, runs, h=0.46, x0=1.25, x1=12.08, gap=0.22, color=NAVY):
    pp = P(runs, a="c")
    w = text_fit_w(pp)
    text(s, 0.6, y, 12.13, h, pp, anchor="m")
    line(s, x0, y + h / 2, 6.665 - w / 2 - gap, y + h / 2, color, 0.75)
    line(s, 6.665 + w / 2 + gap, y + h / 2, x1, y + h / 2, color, 0.75)


def mini_hbar(s, x, y, w, h, cats, vals, fmt):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("값", vals)
    ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 9, CAP, plot_layout=(0.2, 0.02, 0.47, 0.96))
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = max(vals); ch.value_axis.minimum_scale = 0
    axis_style(ch.category_axis, CAP, 9)
    ch.category_axis.reverse_order = True
    pl = ch.plots[0]; pl.gap_width = 35
    ser = pl.series[0]; fill_of(ser.format, GLOW); fill_of(ser.points[1].format, HL)
    chart_fonts(ch)
    PLh = (0.2, 0.02, 0.47, 0.96)
    cy_, bh_, vx_, _ = bar_geom(x, y, w, h, PLh, 2, 35, max(vals), horizontal=True)
    for i, v in enumerate(vals):     # 값 라벨은 오버레이(작은 차트에서 PowerPoint가 라벨을 말줄임 처리함)
        tx(s, vx_(v) + 0.05, cy_(i) - 0.13, 0.75, 0.26, fmt.format(v), S("bold", 9.5, NAVY), anchor="m")
    return ch


# ── 레이아웃 장식(스크래치 → 레이아웃) ─────────────────────────────────────────
for _t in [D.prs.slide_master] + [D.layouts[n] for n in (L_BODY, L_BARE, L_HEAD, L_DIV)]:
    bg(_t, grad=BG_GRAD, angle=25)
bg(D.layouts[L_COV], grad=[(0, COVL), (0.45, BG), (1, GLOW)], angle=0)
sc = D.scratch()


def to_layout(name, build):
    before = len(sc.shapes)
    build(sc)
    for shp_ in list(sc.shapes)[before:]:
        D.move_to_layout(shp_, name)


def deco_corner(t):          # 원본 p-4~p-9 좌상단 유리 리본 + 구슬
    ring(t, 0.02, -0.05, 1.6, 0, 100, 0.13, GL_B, 45)
    ring(t, -0.25, 0.42, 0.9, 280, 60, 0.12, GL_A, 120)
    sphere(t, 0.31, 0.86, 0.26)


def deco_head(t):            # 원본 p-2·p-3 모서리 리본·구슬
    ring(t, 0.15, 0.0, 2.3, 350, 115, 0.1, GL_B, 45)
    ring(t, -0.3, 1.1, 1.2, 270, 80, 0.12, GL_A, 120)
    sphere(t, 1.42, 1.02, 0.34)
    sphere(t, 0.42, 1.95, 0.18)
    ring(t, 13.35, 7.15, 2.8, 165, 290, 0.09, GL_A, 200)
    ring(t, 13.15, 0.35, 1.7, 60, 210, 0.11, GL_B, 30)
    sphere(t, 12.35, 6.15, 0.38)
    sphere(t, 12.55, 1.55, 0.2)


def deco_div(t):
    ring(t, 13.2, 0.3, 2.2, 70, 215, 0.1, GL_B, 30)
    ring(t, 13.5, 7.2, 2.6, 170, 280, 0.09, GL_A, 200)
    sphere(t, 12.1, 1.35, 0.3)


def deco_cover(t):           # 원본 p-1: 우측 유리 리본 군집 + 구슬
    ring(t, 11.4, 3.6, 6.4, 195, 75, 0.055, GL_A, 45)
    ring(t, 10.6, 4.3, 4.5, 110, 330, 0.085, [(0, WHITE, 0.9), (1, COVR, 0.55)], 135)
    ring(t, 12.9, 1.0, 3.2, 80, 300, 0.12, GL_B, 60)
    ring(t, 9.1, 7.9, 3.4, 190, 340, 0.1, GL_A, 0)
    ring(t, 6.4, -0.75, 2.4, 10, 170, 0.1, GL_B, 90)
    ring(t, 0.3, 7.6, 2.6, 200, 330, 0.11, GL_A, 0)
    for cx, cy, d in ((10.25, 3.3, 1.55), (8.0, 1.2, 0.62), (12.55, 5.6, 0.5), (5.55, 0.72, 0.34),
                      (8.85, 6.55, 0.42), (1.3, 6.25, 0.3), (6.25, 6.85, 0.22), (11.9, 0.55, 0.26)):
        sphere(t, cx, cy, d)
    box(t, ML, 0.42, 0.26, 0.26, fill=NAVY, shape="oval")
    box(t, ML + 0.07, 0.49, 0.12, 0.12, fill=WHITE, shape="oval")
    text(t, ML + 0.36, 0.40, 3.0, 0.3, P("디지털과학부", S("semi", 11.5, NAVY)), anchor="m")


def deco_ribbon(t):          # 원본 하단 11% 네이비 리본 + '상반기 핵심과제'
    box(t, 0, 6.5, SW, 1.0, fill=NAVY)
    text(t, ML, 6.75, 2.0, 0.44, P("상반기 핵심과제", S("bold", 17, WHITE)), anchor="m")


def deco_pageno(t):
    D.field_box(t.shapes, 12.14, 0.40, 0.6, 0.3, S("semi", 11, LB))


to_layout(L_COV, deco_cover)
to_layout(L_BODY, lambda t: (deco_corner(t), deco_ribbon(t), deco_pageno(t)))
to_layout(L_BARE, lambda t: (deco_corner(t), deco_pageno(t)))
to_layout(L_HEAD, deco_head)
to_layout(L_DIV, deco_div)

NOTE = {
    L_COV: "[01 표지] 부제(기관명·연도 업무계획) 1줄 + 제목 2줄. 우측 유리 리본·구슬 군집은 레이아웃에 고정돼 있으니 지우지 않는다.",
    L_BODY: "[02 본문 · 핵심과제 리본] 좌상단 'NN ─ 섹션명' 인디케이터, '~하겠습니다.'로 끝나는 2줄 결론 제목, 하단 네이비 리본에 상반기 핵심과제 3개(각 14자 이내)를 둔다.",
    L_BARE: "[03 본문 · 리본 없음] 인디케이터와 2줄 제목은 02와 같고 하단 리본이 없다. 화면 아래까지 쓰는 다이어그램(방사형 등)이나 목차에 쓴다.",
    L_HEAD: "[04 중앙 헤드라인] 위 캡션 1줄 + 중앙 제목. 제목은 네이비, 핵심어만 블루(1A4BC6·0F41BD)로 바꾼다.",
    L_DIV: "[05 전략 간지] 전략 원 1개가 화면 왼쪽을 채우고 오른쪽에 그 장의 목차를 둔다. 원 색은 전략 번호 순서(2366D9·4369EE·4857D6)를 지킨다.",
}

STRAT = [("01", "AI 경쟁력\n상위권 진입과\n생활 속 AI 정착", "AI 경쟁력 상위권 진입과 생활 속 AI 정착", P1),
         ("02", "원천기술 확보와\n미래산업 창출", "원천기술 확보와 미래산업 창출", P2),
         ("03", "부처 협업 체계\n재편과\n재원 효율화", "부처 협업 체계 재편과 재원 효율화", P3)]

names = []


def new(layout, name, note):
    names.append(name)
    return D.slide(layout, notes=NOTE[layout] + " " + note)


# ═════════════════════ 01 표지 (p-1) ═════════════════════
s = new(L_COV, "cover", "원본 p-1 미러. 제목은 Pretendard Black 60pt #172A88, 2줄을 넘기지 않는다.")
set_title(s, ["연구의 발견이", "매일의 기술이 되도록"], size=60, color=IND, w=9.2, h=2.3, ls=1.12,
          runs=paras(["연구의 발견이", "매일의 기술이 되도록"], S("black", 60, IND, spc=-1.5), ls=1.12))
fill_tf(phs(s, PP_PLACEHOLDER.SUBTITLE)[0].text_frame, P("디지털과학부 2027년도 업무계획", S("med", 19, TXT)))

# ═════════════════════ 02 순서 (확장) ═════════════════════
s = new(L_BARE, "contents", "원본 탭(로열 사각 탭 + 오른쪽으로 뻗는 0.75pt 브래킷 선) 문법으로 만든 목차. 행 수가 바뀌면 간격 0.7in를 유지한다.")
indicator(s, "순서", "디지털과학부 2027년도 업무계획")
set_title(s, ["지난해 놓은 토대 위에서", "올해 3대 전략과 재원·일정을 보고드립니다."])
toc = [("2026년 돌아보기", "연구 현장 · AI 인프라 · 협업 체계", "03"),
       ("2027년 3대 전략", "AI 경쟁력 · 원천기술 · 협업·재원", "05"),
       ("전략 1  AI 경쟁력과 생활 속 AI", "공공 AI 모델 · 권역 AI 거점 · AI 예산", "06"),
       ("전략 2  원천기술과 미래산업", "기술 난제 · 민간 발사 · 연구 제도", "10"),
       ("전략 3  협업 체계와 재원", "협업망 · 부처 과제 · 5년 재원", "14"),
       ("맺음말  2027 실행 일정", "분기별 점검 계획", "18")]
for i, (t, d, pg) in enumerate(toc):
    y = 2.24 + i * 0.7
    box(s, ML, y, 0.9, 0.4, fill=ROYAL if i not in (0, 5) else SKY,
        paras=P(f"0{i + 1}", S("xbold", 17, WHITE), a="c"), anchor="m", inset=0)
    pp = P([(t, S("xbold", 20, NAVY, spc=-0.4)), ("    " + d, S("reg", 13.5, MUT))])
    text(s, ML + 1.15, y - 0.03, 9.6, 0.46, pp, anchor="m")
    line(s, ML + 1.15 + text_fit_w(pp) + 0.25, y + 0.2, 11.95, y + 0.2, ROYAL, 0.75)
    tx(s, 12.0, y - 0.03, 0.74, 0.46, pg, S("semi", 18, LB), a="r", anchor="m")

# ═════════════════════ 03 2026 회고 (p-2) ═════════════════════
s = new(L_HEAD, "review-3col", "원본 p-2 미러. 띠 헤더 3칸 × 아이콘 행 3개. 첫 행 막대 2개는 네이티브 차트이므로 데이터 편집으로 값만 바꾼다.")
tx(s, 0.6, 0.66, 12.13, 0.36, "숫자로 돌아본 지난 한 해", S("med", 16, TXT), a="c", anchor="m")
st_n, st_b = S("xbold", 36, NAVY, spc=-1.0), S("xbold", 36, BAND, spc=-1.0)
set_title(s, None, size=36, w=12.13, h=0.8, runs=[P([("2026년, ", st_n), ("세 가지 토대", st_b), ("를 놓았습니다", st_n)], a="c", ls=1.1)])
CX0, CWD = 0.61, 12.11 / 3
box(s, CX0, 2.06, 12.11, 0.5, fill=HL)
heads = ["연구 현장 재정비", "AI 인프라·재원 확충", "협업 체계 정비"]
for i, hd in enumerate(heads):
    tx(s, CX0 + i * CWD, 2.06, CWD, 0.5, hd, S("bold", 17, WHITE), a="c", anchor="m")
    if i:
        line(s, CX0 + i * CWD, 2.15, CX0 + i * CWD, 2.47, WHITE, 1.0)
rows = [[("won", ["R&D 재정", "최고치 경신"], ("'25", "'27", 29.6, 36.2)),
         ("person", ["신진연구자 지원 개편안 수립,", "출연연 평가 연 1회로 단순화"], None),
         ("rocket", ["소형 관측위성 2기", "궤도 안착(10월·12월)"], None)],
        [("ai", ["AI 재원", "세 배로"], ("'26", "'27", 3.4, 10.2)),
         ("chip", ["공공 연산용 GPU 3만 장 도입,", "권역 연산센터 2곳 착공"], None),
         ("globe", ["해외 연구기관 40곳과", "공동연구 협약"], None)],
        [("build", ["부처 합동 기술조정회의 출범"], None),
         ("doc", ["연구개발 예산 사전 협의를", "분기 단위로 전환"], None),
         ("people", ["8개국과 공동연구 기금 조성,", "연구자 교류 2배 확대"], None)]]
for i, col in enumerate(rows):
    x0 = CX0 + i * CWD
    for j, (ic, lines_, chart) in enumerate(col):
        cy = 3.05 + j * 1.04
        holder(s, x0 + 0.52, cy, 0.66, ic)
        if chart:
            text(s, x0 + 0.98, cy - 0.34, 1.0, 0.68, paras(lines_, S("semi", 15, MUT), ls=1.1), anchor="m")
            a_, b_, va, vb = chart
            mini_hbar(s, x0 + 1.86, cy - 0.36, 2.14, 0.72, [a_, b_], [va, vb], '{:.1f}조원')
        else:
            text(s, x0 + 0.98, cy - 0.36, CWD - 1.1, 0.72, paras(lines_, S("med", 14.5, MUT), ls=1.12), anchor="m")
st_n, st_b = S("xbold", 22, NAVY, spc=-0.5), S("xbold", 22, BAND, spc=-0.5)
centered_rule_line(s, 6.1, [("이제 ", st_n), ("2027년", st_b), ("은 ", st_n), ("현장에서 쓰이는 성과", st_b), ("로 답할 차례", st_n)])
foot(s, "주: '25·'26은 확정 본예산, '27은 정부안 기준. 출처: 디지털과학부 재정집계(가상 데이터)", y=6.86, x=0.6, w=12.13)

# ═════════════════════ 04 약속 (임팩트, 확장) ═════════════════════
s = new(L_HEAD, "statement", "원본 p-2 제목·바닥 결론줄 문법을 화면 중앙으로 키운 한 문장 장. 문장은 2줄, 핵심어 2곳만 블루로 둔다.")
tx(s, 0.6, 2.0, 12.13, 0.38, "2027년, 디지털과학부가 만들 나라", S("med", 17, TXT), a="c", anchor="m")
place_title(s, 0.6, 2.5, 12.13, 1.95)
st_n, st_b = S("xbold", 46, NAVY, spc=-1.4), S("xbold", 46, BAND, spc=-1.4)
set_title(s, None, size=46, w=12.13, h=1.95, runs=[
    P([("연구자는 ", st_n), ("마음껏 도전", st_b), ("하고,", st_n)], a="c", ls=1.08),
    P([("국민은 ", st_n), ("AI를 매일 누리는", st_b), (" 나라", st_n)], a="c", ls=1.08)])
st_n, st_b = S("semi", 18, NAVY), S("xbold", 18, BAND)
centered_rule_line(s, 4.78, [("2027년 R&D·AI 재정 ", st_n), ("36.2조원", st_b), ("  ·  3대 전략  ·  부처 협업과제 ", st_n),
                             ("24개", st_b)], x0=1.9, x1=11.43)
for cx, cy, d in ((2.25, 5.95, 0.85), (10.9, 1.75, 0.62), (11.6, 5.6, 0.36), (3.3, 1.45, 0.24)):
    sphere(s, cx, cy, d)
ring(s, 2.25, 5.95, 1.55, 200, 60, 0.09, GL_A, 45)

# ═════════════════════ 05 3대 전략 (p-3) ═════════════════════
s = new(L_HEAD, "three-strategies", "원본 p-3 미러. 01·02·03은 병렬 번호이지 순위가 아니다. 원 3개와 목 2개는 도형이므로 색 순서(블루→퍼플)를 바꾸지 않는다.")
place_title(s, 0.6, 1.02, 12.13, 1.42)
set_title(s, None, size=40, w=12.13, h=1.42, runs=[
    P("발견이 일상이 되는 해", S("bold", 27, NAVY, spc=-0.6), a="c", ls=1.05),
    P([("2027년 3대 전략", S("xbold", 40, ROYAL, spc=-1.2)), ("을 이렇게 세웠습니다", S("bold", 40, ROYAL, spc=-1.2))], a="c", ls=1.05)])
CXS, CY, DD = [2.43, 6.66, 10.89], 4.69, 3.54
linked(s, CXS, CY, DD, [P1, P2, P3])
for (num, nm, _, c), cx in zip(STRAT, CXS):
    tx(s, cx - 1.4, CY - 1.24, 2.8, 0.54, num, S("xbold", 27, WHITE), a="c", anchor="m")
    text(s, cx - 1.5, CY - 0.62, 3.0, 1.3, paras(nm.split("\n"), S("bold", 19, WHITE, spc=-0.3), a="c", ls=1.08), anchor="m")
for cx, cy, d in ((0.8, 3.0, 0.42), (4.55, 6.75, 0.3), (12.55, 6.55, 0.46), (8.75, 2.8, 0.24)):
    sphere(s, cx, cy, d)


# ═════════════════════ 전략 간지 공통 ═════════════════════
def divider(k, items, name):
    num, nm, full, c = STRAT[k]
    s = new(L_DIV, name, f"전략 {num} 간지. 오른쪽 목차 쪽 번호는 슬라이드를 옮기면 함께 고친다. 아래 미니 원 줄은 현재 전략만 진하게 둔다.")
    box(s, 2.45 - 3.2, 3.75 - 3.2, 6.4, 6.4, fill=c, shape="oval")
    tx(s, 0.62, 1.72, 4.6, 0.36, "2027년 3대 전략", S("semi", 15, WHITE), anchor="m")
    tx(s, 0.62, 2.0, 4.6, 1.08, num, S("xbold", 54, WHITE, spc=-1.0), anchor="m")
    text(s, 0.62, 3.05, 4.7, 1.75, paras(nm.split("\n"), S("xbold", 29, WHITE, spc=-0.8), ls=1.1), anchor="t")
    sphere(s, 5.55, 1.15, 0.5)
    sphere(s, 4.95, 6.72, 0.3)
    tx(s, 6.45, 1.55, 6.0, 0.34, f"전략 {num}", S("semi", 15, LB), anchor="m")
    two = {0: ["AI 경쟁력 상위권 진입과", "생활 속 AI 정착"], 1: ["원천기술 확보와", "미래산업 창출"],
           2: ["부처 협업 체계 재편과", "재원 효율화"]}[k]
    text(s, 6.45, 1.95, 6.3, 1.2, paras(two, S("xbold", 30, NAVY, spc=-0.9), ls=1.12))
    for i, (sub, pg) in enumerate(items):
        y = 3.55 + i * 0.74
        line(s, 6.45, y, MR, y, BORDER, 0.75)
        tx(s, 6.45, y + 0.12, 0.85, 0.5, f"{num}-{i + 1}", S("bold", 14, LB), anchor="m")
        tx(s, 7.3, y + 0.12, 4.7, 0.5, sub, S("bold", 18, NAVY, spc=-0.3), anchor="m")
        tx(s, 12.0, y + 0.12, 0.74, 0.5, pg, S("semi", 16, LB), a="r", anchor="m")
    line(s, 6.45, 3.55 + len(items) * 0.74, MR, 3.55 + len(items) * 0.74, BORDER, 0.75)
    mx = [10.98, 11.86, 12.74 - 0.31]
    mx = [11.0, 11.74, 12.43]
    cols = [STRAT[i][3] if i == k else CARD for i in range(3)]
    linked(s, mx, 6.45, 0.62, cols)
    for i, cx in enumerate(mx):
        tx(s, cx - 0.31, 6.14, 0.62, 0.62, STRAT[i][0], S("xbold", 13, WHITE if i == k else LB), a="c", anchor="m")


divider(0, [("공공 AI 모델 3종 개발·공개", "07"), ("권역 AI 거점과 AI 서비스 수출", "08"),
            ("AI 예산 10.2조원 투입 계획", "09")], "divider-strategy-01")

# ═════════════════════ 07 독자 AI (p-4) ═════════════════════
s = new(L_BODY, "asym-ai-focus", "원본 p-4 미러. 위는 좌 'AI' 박스 + 우 항목 3줄, 아래는 탭 + 알약 3개 + 하위 항목. 'AI' 박스 그라디언트는 이 장에서만 쓴다.")
indicator(s, "01", STRAT[0][2])
set_title(s, ["공공 AI 모델 3종을 직접 만들고,", "누구나 무료로 쓰도록 공개하겠습니다."])
tab(s, 0.57, 1.89, 4.31, "생활 속에서 쓰는 공공 AI", to=12.73, drop=0.97)
panel(s, 1.35, 2.46, 6.25, 1.69, r=0.85)
ai = box(s, 1.05, 2.52, 1.62, 1.58, fill=HL, shape="round", adj=[0.16])
set_fill(ai, grad=[(0, AIB, 0.92), (0.5, LB, 0.95), (1, P1)], angle=60)
tx(s, 1.05, 2.52, 1.62, 1.58, "AI", S("black", 50, WHITE, spc=-1.0), a="c", anchor="m", check=False)
bub = box(s, 0.72, 2.66, 0.56, 0.36, fill=HL, shape="round", adj=[0.3])
for i in range(3):
    box(s, 0.86 + i * 0.12, 2.8, 0.07, 0.07, fill=WHITE, shape="oval")
pt = box(s, 0.62, 3.42, 0.52, 0.52, fill=HL, shape="round", adj=[0.22])
set_fill(pt, grad=[(0, LB), (1, P1)], angle=60)
glyph(s, "person", 0.88, 3.69, 0.34, WHITE)
sphere(s, 2.72, 4.0, 0.3)
text(s, 3.0, 2.56, 3.0, 0.92, paras(["공공 AI 모델", "“3종” 완성"], S("xbold", 24, NAVY, spc=-0.6), ls=1.08))
box(s, 3.22, 3.5, 0.22, 0.14, fill=NAVY, shape="tri", rot=180)
tx(s, 3.0, 3.66, 2.3, 0.44, "무료 공개", S("xbold", 24, HL, spc=-0.6), anchor="m")
glyph(s, "lock", 5.55, 3.86, 0.55, HL)
for i, al in enumerate((0.25, 0.45, 0.7)):
    ln_ = line(s, 6.3 + i * 0.12, 3.33, 7.25, 3.33, LB, 0.75)
line(s, 6.85, 2.98, 7.3, 3.33, LB, 1.5)
line(s, 7.3, 3.33, 6.85, 3.68, LB, 1.5)
tx(s, 7.75, 2.4, 4.9, 0.4, "행정·의료·교육 맞춤 AI 서비스 보급", S("xbold", 20, NAVY, spc=-0.5), anchor="m")
tx(s, 7.75, 2.8, 4.9, 0.24, "* 민원 응대, 진료 예약, 학습 코칭 등", S("reg", 11, CAP), anchor="m")
tx(s, 7.75, 3.1, 4.9, 0.4, "생활밀착형 AI 과제 12개 시범 운영", S("xbold", 20, NAVY, spc=-0.5), anchor="m")
tx(s, 7.75, 3.5, 4.9, 0.24, "* 전통시장 수요 예측, 홀몸 어르신 안부 확인 등", S("reg", 11, CAP), anchor="m")
p1 = P("AI 우수사례 공모", S("xbold", 20, NAVY, spc=-0.5))
w1 = text_fit_w(p1)
text(s, 7.75, 3.84, w1 + 0.1, 0.42, p1, anchor="m")
shp(s, MSO_SHAPE.RIGHT_ARROW, 7.75 + w1 + 0.12, 3.93, 0.34, 0.24, fill=ROYAL)
tx(s, 7.75 + w1 + 0.55, 3.84, 2.2, 0.42, "확산 예산 연계", S("xbold", 20, HL, spc=-0.5), anchor="m")
tab(s, 0.57, 4.53, 4.31, "AI를 키우는 바탕 다지기", to=12.73, drop=0.65)
eco = [("핵심 기술 연구", ["추론 효율화\n원천기술", "저전력\nAI 반도체", "한국어 특화\n언어모델"]),
       ("사람과 기업 키우기", ["AI 융합학과\n40곳 지정", "AI 기업\n해외 실증 지원"]),
       ("연산·데이터 기반", ["공공 GPU\n4.2만 장 운영\n(누적)", "공공데이터\n개방 확대", "권역 연산센터\n연결망"])]
for i, (hd, subs) in enumerate(eco):
    x = 0.62 + i * 4.05
    pill(s, x, 5.04, 3.8, hd, h=0.36, size=16.5)
    cw = 3.8 / len(subs)
    for j, sb in enumerate(subs):
        text(s, x + j * cw, 5.5, cw, 0.92, paras(sb.split("\n"), S("med", 14, MUT2), a="c", ls=1.05))
ribbon(s, ["공공 AI 모델 1차 공개", "생활밀착 AI 과제 착수", "AI 우수사례 공모 시작"])

# ═════════════════════ 08 국가 AI 대전환 (p-5) ═════════════════════
s = new(L_BODY, "stacked-boxes-flow", "원본 p-5 미러. 왼쪽 외곽선 상자 2개(탭 부착) → 굵은 블루 화살표 → 오른쪽 좁은 열. 원본처럼 이 장에는 차트를 넣지 않는다.")
indicator(s, "01", STRAT[0][2])
set_title(s, ["권역마다 AI 거점을 세우고,", "협력국에 우리 AI 서비스를 수출하겠습니다."])
box(s, 0.57, 2.07, 9.7, 2.6, fill=WHITE, line=HL, lw=1.0)
box(s, 0.57, 1.89, 2.6, 0.36, fill=ROYAL, paras=P("지역·산업 AI 전환", S("bold", 16, WHITE), a="c"), anchor="m", inset_tb=0)
for xv in (3.8, 7.05):
    line(s, xv, 2.45, xv, 4.5, BORDER, 0.75)
cols3 = [(0.6, "5년간 2.8조원 투입\n4개 권역 AI 거점 조성"), (3.83, "현장 로봇·설비의\nAI 전환"), (7.08, "연구실의\nAI 자동화")]
for x, hd in cols3:
    text(s, x, 2.32, 3.2, 0.6, paras(hd.split("\n"), S("bold", 14.5, NAVY, spc=-0.3), a="c", ls=1.05))
regions = [("bolt", "호남권", "에너지 AI"), ("dna", "대경권", "의료 로봇"), ("chip", "서남권", "농생명 AI"), ("net", "동남권", "항만 물류 AI")]
for i, (ic, r1, r2) in enumerate(regions):
    x, y = 0.78 + (i % 2) * 1.52, 3.18 + (i // 2) * 0.8
    holder(s, x + 0.24, y + 0.06, 0.5, ic)
    text(s, x + 0.55, y - 0.22, 1.0, 0.56, [P(r1, S("bold", 12, NAVY)), P(r2, S("reg", 9.5, MUT))], anchor="m")
ccx, ccy = 5.43, 3.82
box(s, ccx - 0.72, ccy - 0.72, 1.44, 1.44, fill=SOFT, line=LB, lw=1.0, dash="dot", shape="oval")
text(s, ccx - 0.62, ccy - 0.3, 1.24, 0.6, paras(["현장 AI", "공통 플랫폼"], S("bold", 12, NAVY), a="c", ls=1.05), anchor="m")
for lab, ax_ in (("철강", -90), ("물류", 150), ("건설", 30)):
    px, py = ccx + 0.72 * math.cos(math.radians(ax_)), ccy + 0.72 * math.sin(math.radians(ax_))
    box(s, px - 0.25, py - 0.25, 0.5, 0.5, fill=LB, shape="oval", paras=P(lab, S("bold", 11, WHITE), a="c"), anchor="m", inset=0)
for i, (ic, t_) in enumerate((("atom", "분야별 연구 보조 AI"), ("person", "실험 자동화 장비 보급"), ("net", "실험기록 표준화·공유"))):
    y = 3.18 + i * 0.5
    glyph(s, ic, 7.45, y, 0.34)
    tx(s, 7.75, y - 0.2, 2.45, 0.4, t_, S("semi", 12.5, NAVY), anchor="m")
box(s, 0.57, 5.04, 9.7, 1.26, fill=WHITE, line=HL, lw=1.0)
box(s, 0.57, 4.86, 2.5, 0.36, fill=ROYAL, paras=P("믿고 쓰는 AI 환경", S("bold", 16, WHITE), a="c"), anchor="m", inset_tb=0)
for i, (ic, t_) in enumerate((("build", "AI 사고 신고·보상\n기준 마련"), ("shield", "공공기관 보안 점검\n연 2회로 확대"), ("cap", "어르신 AI 활용 교육\n60만 명"))):
    x = 0.85 + i * 3.2
    glyph(s, ic, x + 0.28, 5.72, 0.5)
    text(s, x + 0.68, 5.38, 2.4, 0.68, paras(t_.split("\n"), S("bold", 13, NAVY), ls=1.08), anchor="m")
shp(s, MSO_SHAPE.RIGHT_ARROW, 10.36, 3.62, 0.52, 0.86, fill=ROYAL, adj=[0.5, 0.62])
text(s, 10.9, 1.98, 1.9, 0.86, paras(["AI 협력국", "넓히기"], S("xbold", 21, ROYAL, spc=-0.6), a="c", ls=1.05))
for i, (ic, t_) in enumerate((("ai", "중동·동남아\n공공 AI 수출"), ("globe", "역내 공동\n연구센터 설립"))):
    cy = 3.42 + i * 1.62
    o = box(s, 11.85 - 0.4, cy - 0.4, 0.8, 0.8, fill=HL, line=WHITE, lw=2.0, shape="oval")
    set_fill(o, grad=[(0, LB), (1, HL)], angle=90)
    glyph(s, ic, 11.85, cy, 0.46, WHITE)
    text(s, 10.9, cy + 0.46, 1.9, 0.62, paras(t_.split("\n"), S("bold", 13.5, NAVY), a="c", ls=1.05))
ribbon(s, ["4개 권역 AI 거점 착공", "AI 교육센터 40곳 개소", "AI 사고 보상 기준 고시"])

# ═════════════════════ 09 AI 예산 (히어로 차트, 확장) ═════════════════════
s = new(L_BODY, "hero-bar-chart", "원본 p-8 미니 막대 문법(축선·격자 없음, 옅은 블루 + 진한 강조 1개, 증가 화살표)을 화면 폭으로 키운 차트. 값은 차트 데이터 편집으로 바꾸고, 화살표·배수 칩은 함께 옮긴다.")
indicator(s, "01", STRAT[0][2])
set_title(s, ["AI 예산을 4년 만에 8.5배로 늘려", "2027년 10.2조원을 투입하겠습니다."])
tab(s, 0.57, 1.89, 2.6, "AI 예산 추이", to=8.45, drop=0.42)
tx(s, 5.2, 2.33, 3.15, 0.26, "단위: 조원, 본예산 기준", S("reg", 11, CAP), a="r", anchor="m")
X, Y, W, H, PL = 0.6, 2.55, 7.75, 3.55, (0.02, 0.12, 0.96, 0.76)
vals = [1.2, 1.6, 2.3, 3.4, 10.2]
cd = CategoryChartData(); cd.categories = ["2023", "2024", "2025", "2026", "2027"]
cd.add_series("AI 예산(조원)", vals, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(X), E(Y), E(W), E(H), cd).chart
chart_base(ch, 13, TXT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 11.5; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 13, line=NAVY, lw=1.0)
pl = ch.plots[0]; pl.gap_width = 75
ser = pl.series[0]; fill_of(ser.format, GLOW); fill_of(ser.points[4].format, ROYAL)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(16); dl.font.bold = True; dl.font.color.rgb = rgb(NAVY)
chart_fonts(ch)
cc, bw, vy, _ = bar_geom(X, Y, W, H, PL, 5, 75, 11.5)
line(s, cc(3) + bw * 0.15, vy(3.4) - 0.48, cc(4) - bw * 0.62, vy(10.2) + 0.55, HL, 1.75, tail="triangle")
pill(s, (cc(3) + cc(4)) / 2 - 0.55, (vy(3.4) + vy(10.2)) / 2 - 0.42, 1.1, "3.0배", h=0.36, size=15, fill=HL)
text(s, cc(0) - bw / 2, Y + 0.2, 3.4, 0.72, [P("'23→'27 연평균 증가율", S("semi", 12, CAP)),
                                             P([("+70.7", S("xbold", 22, ROYAL)), ("%", S("bold", 14, ROYAL))])])
pill(s, 9.0, 2.0, 3.74, "2027년 AI 예산 10.2조원 구성", h=0.38, size=14.5)
mix = [("인프라(GPU·컴퓨팅)", 4.6, 45), ("모델·기술개발", 2.9, 28), ("인재·스타트업", 1.5, 15), ("공공·산업 확산", 1.2, 12)]
for i, (lab, v, sh) in enumerate(mix):
    y = 2.62 + i * 0.86
    text(s, 9.0, y, 2.6, 0.44, P([(lab, S("bold", 15, NAVY)), (f"  {sh}%", S("med", 11.5, CAP))]), anchor="m")
    text(s, 11.2, y - 0.04, 1.54, 0.5, P([(f"{v:.1f}", S("xbold", 22, ROYAL)), ("조원", S("semi", 12, ROYAL))], a="r"), anchor="m")
    box(s, 9.0, y + 0.52, 3.74, 0.09, fill=CARD)
    box(s, 9.0, y + 0.52, 3.74 * v / 10.2, 0.09, fill=HL if i else ROYAL)
foot(s, "주: 정부 본예산 기준, 2027년은 정부안. 구성비는 반올림. 출처: 디지털과학부 재정집계(가상 데이터)")
ribbon(s, ["GPU 1.2만 장 추가 발주", "상반기 예산 60% 집행", "AI 예산 성과지표 공개"])

divider(1, [("기술 난제 10개와 3대 원천기술", "11"), ("민간 발사 서비스 시장 조성", "12"),
            ("실패를 인정하는 연구 제도", "13")], "divider-strategy-02")

# ═════════════════════ 11 국가 문샷 (p-6) ═════════════════════
s = new(L_BODY, "grid-2x2-3col", "원본 p-6 미러. 좌 띠 + 2×2 그리드, 우 띠 + 3열, 그 아래 띠 + 2항목. 칸을 늘려도 좌우 폭(약 50:50)과 헤어라인 구분은 유지한다.")
indicator(s, "02", STRAT[1][2])
set_title(s, ["기술 난제 10개를 골라 10년간 지원하고,", "생명·양자·전지 원천기술을 먼저 확보하겠습니다."])
band(s, 0.57, 1.95, 5.98, "10년간 끝까지 지원하는 '난제 도전 과제'")
band(s, 6.75, 1.95, 5.99, "생명·양자·전지 3대 분야 6.2조원('27~'31)")
box(s, 0.57, 2.29, 5.98, 3.66, fill=WHITE)
line(s, 3.56, 2.45, 3.56, 5.8, BORDER, 0.75)
line(s, 0.75, 4.12, 6.37, 4.12, BORDER, 0.75)
for i, (lab, ic) in enumerate((("보행 로봇", "person"), ("초저전력 칩", "chip"), ("핵심광물 재활용", "gem"), ("탄소 포집", "globe"))):
    x, y = 0.57 + (i % 2) * 2.99, 2.29 + (i // 2) * 1.83
    tx(s, x, y + 0.18, 2.99, 0.4, lab, S("xbold", 17, NAVY, spc=-0.4), a="c", anchor="m")
    glyph(s, ic, x + 1.495, y + 1.12, 0.8)
foot(s, "* 과제별 10년 목표와 3년 단위 중간 점검표를 함께 공개", y=6.02, w=6.0)
box(s, 6.75, 2.29, 5.99, 1.95, fill=WHITE)
for i, (lab, ic, t_) in enumerate((("합성생명", "dna", "세포 설계·신약 후보\n발굴 자동화"),
                                    ("양자", "atom", "50큐비트급 국산\n양자컴퓨터('30)"),
                                    ("차세대 전지", "bolt", "전고체 전지 소재\n양산 기술 확보"))):
    x = 6.75 + i * 1.997
    if i:
        line(s, x, 2.42, x, 4.1, BORDER, 0.75)
    tx(s, x, 2.36, 1.997, 0.36, lab, S("xbold", 16, NAVY), a="c", anchor="m")
    glyph(s, ic, x + 0.998, 3.0, 0.55)
    text(s, x + 0.05, 3.36, 1.9, 0.84, paras(t_.split("\n"), S("reg", 11.5, MUT), a="c", ls=1.05))
band(s, 6.75, 4.42, 5.99, "기관 칸막이 없는 공동 연구단 운영")
box(s, 6.75, 4.76, 5.99, 1.19, fill=WHITE)
line(s, 9.745, 4.92, 9.745, 5.8, BORDER, 0.75)
for i, t_ in enumerate(("기관 간 인력 교류\n연 300명 파견", "기업 공동과제 성과를\n기관 평가에 반영")):
    text(s, 6.85 + i * 2.995, 4.86, 2.8, 1.0, paras(t_.split("\n"), S("semi", 14, NAVY), a="c", ls=1.1), anchor="m")
ribbon(s, ["난제 도전 과제 10개 확정", "합성생명 연구단 출범", "공동 연구단 3곳 구성"])

# ═════════════════════ 12 한빛호 (p-7) ═════════════════════
s = new(L_BODY, "split-image-slot", "원본 p-7 미러. 원본 사진 자리는 하늘색 그라디언트 이미지 슬롯으로 두었다. 실제 사진은 슬롯을 우클릭 → 그림으로 채우기로 바꾸고 캡션 칩은 지운다.")
indicator(s, "02", STRAT[1][2])
set_title(s, ["소형 발사체 한빛호로 쌓은 발사 기술을", "민간 발사 서비스 시장으로 넓히겠습니다."])
band(s, 0.57, 1.95, 5.83, "발사 운영을 민간으로 단계 이전")
band(s, 6.55, 1.95, 6.19, "2030년 정지궤도 기상위성 자체 발사", grad=[(0, V1), (1, V2)])
slot = box(s, 5.08, 2.29, 1.94, 4.21, fill=GLOW)
set_fill(slot, grad=[(0, BG), (0.55, GLOW), (1, LB)], angle=90)
poly(s, [(6.05, 2.75), (6.25, 3.25), (6.25, 5.9), (5.85, 5.9), (5.85, 3.25)], fill=WHITE, alpha=0.85)
set_fill(box(s, 5.62, 5.9, 0.86, 0.6, fill=WHITE), WHITE, alpha=0.55)
box(s, 5.2, 6.2, 1.7, 0.24, fill=NAVY, paras=P("이미지 영역 · 발사체 사진", S("med", 8.5, WHITE), a="c"), anchor="m", inset=0.02)
sb = box(s, 0.57, 2.42, 2.05, 0.95, fill=CONN, shape="round", adj=[0.08])
text(s, 0.7, 2.47, 1.85, 0.86, [P("한빛호 운용 실적", S("bold", 12.5, NAVY), sa=2), P("· 누적 발사 6회", S("reg", 10.5, TXT)),
                               P("· 성공 5회(83%)", S("reg", 10.5, TXT))], anchor="m")
shp(s, MSO_SHAPE.RIGHT_ARROW, 2.7, 2.78, 0.3, 0.24, fill=HL)
text(s, 3.08, 2.48, 1.95, 0.84, [P("해외 발사를 수주하려면", S("reg", 11.5, TXT)),
                                P([("단가 절반", S("bold", 11.5, HL)), ("으로 낮춰야", S("reg", 11.5, TXT))])], anchor="m")
line(s, 0.66, 3.37, 0.66, 5.58, ROYAL, 1.0)
line(s, 2.98, 3.62, 2.98, 4.78, ROYAL, 1.0)
items = [(0.66, 3.82, "연 4회 정기 발사", "'30년부터\n분기마다 발사"), (2.98, 3.82, "부품 국산화율 95%", "'32년까지 핵심부품\n공급망 확보"),
         (0.66, 5.02, "민간 발사장 지정,\n인허가 간소화", None), (2.98, 4.78, "대학 큐브위성\n무상 탑재 지원", None)]
for x, y, hd, sub in items:
    line(s, x, y, x + 0.16, y, ROYAL, 1.0)
    hl_ = hd.split("\n")
    text(s, x + 0.22, y - 0.2, 2.0, 0.3 * len(hl_) + 0.12, paras(hl_, S("xbold", 14, ROYAL, spc=-0.3), ls=1.05))
    if sub:
        text(s, x + 0.22, y + 0.16, 2.0, 0.6, paras(sub.split("\n"), S("reg", 11, MUT), ls=1.08))
for i, (hd, yr, sub) in enumerate((("정지궤도 기상위성 : 한빛호-H", "'30", "대형 상단 개발 완료,\n'30년 발사 일정 확정"),
                                    ("우주 수송 서비스 : 민간 위탁", "'33", "발사 운영 민간 이전,\n해외 발사 수주 연 2건"))):
    y = 2.62 + i * 1.62
    tx(s, 7.35, y, 4.3, 0.42, hd, S("xbold", 18, HL, spc=-0.4), anchor="m")
    box(s, 11.75, y + 0.04, 0.72, 0.34, fill=V2, paras=P(yr, S("xbold", 15, WHITE), a="c"), anchor="m", inset=0, inset_tb=0)
    text(s, 7.35, y + 0.48, 4.6, 0.66, paras(sub.split("\n"), S("med", 13, TXT), ls=1.1))
    line(s, 7.35, y + 1.3, 12.47, y + 1.3, BORDER, 0.75) if i == 0 else None
foot(s, "주: 성공률은 누적 발사 기준(5/6회). 출처: 디지털과학부 우주정책과(가상 데이터)", y=6.2, x=7.35, w=5.3)
ribbon(s, ["한빛호 7호기 조립 완료", "부품 국산화 로드맵 고시", "민간 발사장 후보지 공모"])

# ═════════════════════ 13 R&D 생태계 (p-8) ═════════════════════
s = new(L_BODY, "row-header-matrix", "원본 p-8 미러. 왼쪽 행 머리(로열 큰 글씨) + 오른쪽 3열(하늘색 헤더 칩). 지역 R&D 칸의 2막대 차트는 네이티브 차트이고, 막대 위 값 라벨·화살표는 함께 옮긴다.")
indicator(s, "02", STRAT[1][2])
set_title(s, ["실패도 연구 기록으로 인정하고,", "긴 호흡의 연구가 이어지도록 제도를 바꾸겠습니다."])
rows2 = [("이공계 진로가\n끊기지 않게\n잇기", [("석학 연구자", [("person", "최고 연구자 지정\n('27년 200명)"), ("bars", "신진 연구자\n연중 공모 선발")]),
                                         ("대학원생", [("won", "연구 수당 하한\n월 110만 원 보장"), ("people", "박사후 과정\n해외 공동연구 지원")]),
                                         ("청소년 인재", [("cap", "권역 과학고에\nAI 전공 개설"), ("build", "폐교를 활용한\n과학 체험관 전환")])]),
         ("결과보다 과정을\n보는 평가로\n바꾸기", None)]
for r, (lead, colsx) in enumerate(rows2):
    y0 = 1.95 + r * 2.24
    box(s, 0.57, y0, 3.0, 2.12, fill=WHITE)
    text(s, 0.82, y0, 2.7, 2.12, paras(lead.split("\n"), S("xbold", 20, ROYAL, spc=-0.6), ls=1.1), anchor="m")
    heads2 = [c[0] for c in colsx] if colsx else ["장기 기초연구", "지역 주도 R&D", "실패 기록 제도"]
    for i, hd in enumerate(heads2):
        x0 = 3.72 + i * 3.015
        box(s, x0, y0, 2.94, 0.34, fill=SKY, paras=P(hd, S("bold", 14, WHITE), a="c"), anchor="m")
        box(s, x0, y0 + 0.34, 2.94, 1.78, fill=WHITE)
        if colsx:
            for j, (ic, t_) in enumerate(colsx[i][1]):
                cy = y0 + 0.78 + j * 0.78
                glyph(s, ic, x0 + 0.38, cy, 0.44)
                text(s, x0 + 0.72, cy - 0.32, 2.16, 0.64, paras(t_.split("\n"), S("med", 12.5, TXT), ls=1.05), anchor="m")
y0 = 1.95 + 2.24
x0 = 3.72
tx(s, x0 + 0.1, y0 + 0.44, 1.4, 0.3, "지원 기간 연장", S("bold", 12.5, NAVY), a="c", anchor="m")
box(s, x0 + 0.22, y0 + 1.22, 0.42, 0.42, fill=CARD, paras=P("1~3년", S("semi", 9, NAVY), a="c"), anchor="m", inset=0)
box(s, x0 + 0.86, y0 + 0.86, 0.56, 0.78, fill=ROYAL, paras=P("3~5년", S("bold", 10, WHITE), a="c"), anchor="m", inset=0)
line(s, x0 + 0.66, y0 + 1.1, x0 + 0.84, y0 + 0.98, HL, 1.25, tail="triangle")
text(s, x0 + 0.1, y0 + 1.66, 1.4, 0.4, paras(["최장 10년", "연속 지원"], S("reg", 10, CAP), a="c", ls=1.0))
line(s, x0 + 1.5, y0 + 0.5, x0 + 1.5, y0 + 2.0, BORDER, 0.75)
tx(s, x0 + 1.52, y0 + 0.44, 1.4, 0.3, "연구실 단위", S("bold", 12.5, NAVY), a="c", anchor="m")
tx(s, x0 + 1.52, y0 + 0.72, 1.4, 0.3, "묶음 예산 지원", S("bold", 12.5, NAVY), a="c", anchor="m")
holder(s, x0 + 2.22, y0 + 1.5, 0.66, "people")
x0 = 3.72 + 3.015
text(s, x0 + 0.1, y0 + 0.4, 2.74, 0.5, paras(["광역 지자체가 과제를 고르는", "지역 주도 R&D 확대"], S("med", 12, TXT), a="c", ls=1.05))
CXc, CYc, CWc, CHc, PLc = x0 + 0.35, y0 + 0.92, 2.25, 1.18, (0.06, 0.3, 0.88, 0.5)
cd = CategoryChartData(); cd.categories = ["2027", "2031"]; cd.add_series("지역 R&D(억원)", [1800, 12000], number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CXc), E(CYc), E(CWc), E(CHc), cd).chart
chart_base(ch, 10, TXT, plot_layout=PLc)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 12000; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 10)
pl = ch.plots[0]; pl.gap_width = 90
ser = pl.series[0]; fill_of(ser.format, GLOW); fill_of(ser.points[1].format, ROYAL)
chart_fonts(ch)
cc, bw, vy, _ = bar_geom(CXc, CYc, CWc, CHc, PLc, 2, 90, 12000)
tx(s, cc(0) - 0.5, vy(1800) - 0.3, 1.0, 0.28, "1,800억", S("bold", 12, NAVY), a="c", anchor="m")
box(s, cc(1) - 0.42, vy(12000) - 0.34, 0.84, 0.3, fill=ROYAL, paras=P("1.2조", S("xbold", 13, WHITE), a="c"), anchor="m", inset=0, inset_tb=0)
line(s, cc(0) + bw * 0.1, vy(1800) - 0.38, cc(1) - 0.46, vy(12000) - 0.2, HL, 1.25, tail="triangle")
x0 = 3.72 + 2 * 3.015
text(s, x0 + 0.1, y0 + 0.4, 2.74, 0.5, paras(["실패 보고서를 성과로 인정,", "재도전 과제 우선 선정"], S("med", 12, TXT), a="c", ls=1.05))
holder(s, x0 + 1.47, y0 + 1.5, 0.8, "doc")
ribbon(s, ["장기 기초연구 공모", "최고 연구자 200명 지정", "연구 수당 하한제 시행"])

divider(2, [("산업·대학·연구기관 협업망", "15"), ("8개 부처 24개 협업과제", "16"),
            ("5년간 197.7조원 재원 배분", "17")], "divider-strategy-03")

# ═════════════════════ 15 방사형 거버넌스 (p-9) ═════════════════════
s = new(L_BARE, "radial-governance", "원본 p-9 미러(시그니처). 중앙 하단 반원(기관) + 허브 원 2개 + 반원 호 위 위성 10개 + 협업 기관 8개. 연결선은 0.75pt #C5D3E2 직선만 쓴다. 기관 표식은 일반 원형 자리표시로 두고 실제 로고를 넣지 않는다.")
indicator(s, "03", STRAT[2][2])
set_title(s, ["산업·대학·연구기관의 역량을", "하나의 협업망으로 묶어 내겠습니다."])
glow = box(s, 6.66 - 4.2, 5.4 - 3.0, 8.4, 6.0, fill=WHITE, shape="oval")
set_fill(glow, grad=[(0, WHITE, 0.55), (1, WHITE, 0.0)], kind="circle")
CXr, CYr, RR = 6.662, 7.51, 5.0
poly(s, [(CXr + RR * math.sin(math.radians(a)), CYr - RR * math.cos(math.radians(a))) for a in range(-89, 90, 3)],
     line=GLOW, lw=1.5, closed=False)
for t_, x, y, w in (("산업계·\n창업기업", 0.59, 2.42, 2.7), ("대학", 10.75, 2.92, 1.6), ("연구기관", 11.1, 3.92, 2.1)):
    text(s, x, y, w, 1.3 if "\n" in t_ else 0.62, paras(t_.split("\n"), S("xbold", 32, OUTER, spc=-0.8), ls=1.05))
MIN = [("재정기획처", 5.50, 3.48), ("중소혁신처", 7.17, 3.80), ("국가안보처", 5.92, 4.41), ("기후에너지처", 5.90, 5.16),
       ("국토인프라처", 2.55, 6.12), ("산업통상처", 3.38, 6.77), ("우주항공원", 9.97, 6.03), ("교육인재처", 9.12, 6.91)]
HUB_L, HUB_R, CORE = (4.45, 5.03), (8.93, 5.03), (6.662, 6.3)
mp = {n: (x, y) for n, x, y in MIN}
links = [("재정기획처", "국가안보처"), ("국가안보처", "기후에너지처"), ("재정기획처", "중소혁신처"), ("중소혁신처", HUB_R),
         ("국가안보처", HUB_L), ("기후에너지처", CORE), ("국토인프라처", HUB_L), ("국토인프라처", "산업통상처"),
         ("산업통상처", CORE), ("우주항공원", HUB_R), ("우주항공원", "교육인재처"), ("교육인재처", "기후에너지처"), ("재정기획처", HUB_L)]
for a, b in links:
    pa_ = mp[a] if isinstance(a, str) else a
    pb_ = mp[b] if isinstance(b, str) else b
    line(s, *pa_, *pb_, CONN, 0.75)
for nm, x, y in MIN:
    box(s, x - 0.15, y - 0.15, 0.3, 0.3, fill=WHITE, line=NAVY, lw=2.25, shape="oval")
    box(s, x - 0.05, y - 0.05, 0.1, 0.1, fill=ROYAL, shape="oval")
    tx(s, x + 0.22, y - 0.17, 1.6, 0.34, nm, S("med", 13, TXT), anchor="m")
for (cx, cy), g, hd, sub, sub2 in ((HUB_L, [(0, BAND), (1, P2)], ["협업 사업", "공동 기획"], ["부처 공동 과제 발굴"], ["(연산자원·데이터", "공동 사용)"]),
                                   (HUB_R, [(0, P2), (1, V2)], ["재원 배분", "우선순위 조정"], ["성과 연동 예산 편성", "중복 과제 통합"], None)):
    o = box(s, cx - 1.09, cy - 1.09, 2.18, 2.18, fill=P2, shape="oval")
    set_fill(o, grad=g, angle=45)
    ps = paras(hd, S("xbold", 21, WHITE, spc=-0.6), a="c", ls=1.02) + paras(sub, S("reg", 13.5, WHITE), a="c", ls=1.05)
    if sub2:
        ps += paras(sub2, S("reg", 10.5, WHITE), a="c", ls=1.0)
    ps[2] = P(ps[2]["runs"], a="c", ls=1.05, sb=5)
    text(s, cx - 0.98, cy - 0.85, 1.96, 1.7, ps, anchor="m")
SAT = ["스마트\n공장", "해양", "생활\n안전", "안보", "행정", "전력망", "합성\n생명", "반도체", "우주", "교육"]
for a, lab in zip((-81, -63, -45, -27, -9, 9, 27, 45, 63, 81), SAT):
    x, y = CXr + RR * math.sin(math.radians(a)), CYr - RR * math.cos(math.radians(a))
    o = box(s, x - 0.39, y - 0.39, 0.78, 0.78, fill=HL, shape="oval")
    set_fill(o, grad=[(0, LB), (1, HL)], angle=90)
    text(s, x - 0.39, y - 0.39, 0.78, 0.78, paras(lab.split("\n"), S("med", 13, WHITE), a="c", ls=0.95), anchor="m")
box(s, CXr - 1.86, 5.69, 3.72, 3.72, fill=WHITE, shape="oval")
box(s, CXr - 0.31, 5.86, 0.62, 0.62, fill=NAVY, shape="oval")
box(s, CXr - 0.17, 6.0, 0.34, 0.34, fill=WHITE, shape="oval")
box(s, CXr - 0.08, 6.09, 0.16, 0.16, fill=ROYAL, shape="oval")
tx(s, CXr - 1.6, 6.52, 3.2, 0.42, "디지털과학부", S("bold", 20, TXT), a="c", anchor="m")
pill(s, CXr - 1.45, 7.0, 1.35, "예산 사전 협의", h=0.3, size=11.5, fill=CARD, color=BAND, face="med")
pill(s, CXr + 0.1, 7.0, 1.35, "분기 성과 공개", h=0.3, size=11.5, fill=CARD, color=BAND, face="med")

# ═════════════════════ 16 협업 과제표 (확장) ═════════════════════
s = new(L_BODY, "task-table", "원본 p-2 띠 헤더 색(#2277F2)과 탭·브래킷 문법으로 만든 네이티브 표. 행을 더하면 과제 수 합계 행을 다시 계산한다.")
indicator(s, "03", STRAT[2][2])
set_title(s, ["8개 부처와 24개 협업과제를", "분기마다 함께 점검하겠습니다."])
tab(s, 0.57, 1.89, 3.0, "부처 협업 과제표", to=12.73, drop=0.32)
data = [("행정", "재정기획처 · 국토인프라처", "민원 응대 AI 전면 도입, 행정문서 자동 요약", "5", "1Q · 3Q"),
        ("안보", "국가안보처", "경계 감시 영상 분석, 사이버 위협 조기 탐지", "3", "2Q · 4Q"),
        ("스마트 공장", "산업통상처 · 중소혁신처", "현장 AI 공통 플랫폼 실증, 중소 공장 설비 전환", "5", "1Q · 3Q"),
        ("전력망", "기후에너지처", "전력수요 예측망 구축, 차세대 전지 실증단지", "4", "2Q · 4Q"),
        ("우주", "우주항공원 · 국가안보처", "기상위성 자체 발사, 발사체 부품 국산화", "3", "2Q · 4Q"),
        ("교육", "교육인재처", "과학고 AI 전공 개설, 대학원생 연구 수당 하한", "4", "1Q · 3Q")]
assert sum(int(r[3]) for r in data) == 24
tb = Table(s, 0.57, 2.48, [1.6, 2.75, 5.3, 1.15, 1.35], [0.44] + [0.5] * 6 + [0.46])
for c, hd in enumerate(["협업 분야", "협업 부처", "2027 핵심 과제", "과제 수", "점검 시기"]):
    tb.cell(0, c, P(hd, S("bold", 14, WHITE), a="l" if c in (1, 2) else "c"), ml=0.14)
    tb.fill(0, c, HL)
for r, row in enumerate(data, start=1):
    for c, v in enumerate(row):
        st = [S("bold", 14, ROYAL), S("med", 13, TXT), S("reg", 13, TXT), S("xbold", 15, NAVY), S("med", 13, MUT)][c]
        tb.cell(r, c, P(v, st, a="l" if c in (1, 2) else "c"), ml=0.14)
        tb.fill(r, c, WHITE)
    tb.hline(r, BORDER, 0.75)
tot = ["합계", "8개 부처", "부처 합동 점검회의에서 분기별 이행 점검", "24", "분기 1회"]
for c, v in enumerate(tot):
    tb.cell(7, c, P(v, S("xbold" if c in (0, 3) else "semi", 14 if c != 3 else 15, NAVY), a="l" if c in (1, 2) else "c"), ml=0.14)
    tb.fill(7, c, CARD)
tb.hline(6, NAVY, 1.0)
tb.finalize()
ribbon(s, ["부처 합동 점검회의 출범", "협업과제 24개 확정", "분기별 점검 결과 공개"])

# ═════════════════════ 17 재원 투자 계획 (확장) ═════════════════════
s = new(L_BODY, "investment-bars", "원본 막대 문법(평면, 축·격자 없음, 옅은 블루 + 진한 강조)으로 만든 투자 계획. 왼쪽 연도별 세로 막대, 오른쪽 전략별 가로 막대 모두 네이티브 차트다. 원본에 없는 적층·도넛 차트는 쓰지 않는다.")
indicator(s, "03", STRAT[2][2])
set_title(s, ["5년간 197.7조원을 투입하고,", "원천기술 확보에 60%를 배분하겠습니다."])
YRS, TOT = ["2027", "2028", "2029", "2030", "2031"], [36.2, 37.8, 39.6, 41.2, 42.9]
S1, S2, S3 = [10.2, 11.0, 11.8, 12.6, 13.4], [22.4, 23.1, 23.9, 24.6, 25.3], [3.6, 3.7, 3.9, 4.0, 4.2]
assert all(abs(a + b + c - t) < 1e-6 for a, b, c, t in zip(S1, S2, S3, TOT)) and abs(sum(TOT) - 197.7) < 1e-6
tab(s, 0.57, 1.89, 3.6, "연도별 R&D·AI 재정투자", to=8.0, drop=0.42)
tx(s, 4.6, 2.33, 3.3, 0.26, "단위: 조원", S("reg", 11, CAP), a="r", anchor="m")
X, Y, W, H, PL = 0.6, 2.55, 7.35, 3.55, (0.03, 0.12, 0.94, 0.76)
cd = CategoryChartData(); cd.categories = YRS; cd.add_series("R&D·AI 재정투자(조원)", TOT, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(X), E(Y), E(W), E(H), cd).chart
chart_base(ch, 13, TXT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 48; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 13, line=NAVY, lw=1.0)
pl = ch.plots[0]; pl.gap_width = 80
ser = pl.series[0]; fill_of(ser.format, GLOW); fill_of(ser.points[0].format, ROYAL)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(16); dl.font.bold = True; dl.font.color.rgb = rgb(NAVY)
chart_fonts(ch)
cc, bw, vy, _ = bar_geom(X, Y, W, H, PL, 5, 80, 48)
line(s, cc(0), vy(36.2) - 0.62, cc(4), vy(42.9) - 0.5, HL, 1.5, tail="triangle")
pill(s, cc(2) - 0.85, (vy(36.2) + vy(42.9)) / 2 - 0.98, 1.7, "연평균 +4.3%", h=0.36, size=14, fill=HL)
pill(s, 8.6, 2.0, 4.14, "5년 누적 197.7조원 전략별 배분", h=0.38, size=14.5)
Xb, Yb, Wb, Hb, PLb = 8.55, 2.62, 4.2, 2.65, (0.30, 0.04, 0.5, 0.92)
cd = CategoryChartData(); cd.categories = ["전략1 AI 경쟁력", "전략2 원천기술", "전략3 협업·재원"]
cd.add_series("5년 누적(조원)", [sum(S1), sum(S2), sum(S3)], number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(Xb), E(Yb), E(Wb), E(Hb), cd).chart
chart_base(ch, 12, TXT, plot_layout=PLb)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 119.3; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 12, line=NAVY, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]; pl.gap_width = 70
ser = pl.series[0]; fill_of(ser.format, GLOW); fill_of(ser.points[1].format, NAVY)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(15); dl.font.bold = True; dl.font.color.rgb = rgb(NAVY)
chart_fonts(ch)
text(s, 8.6, 5.38, 4.14, 0.78, [P([("배분 비중  ", S("semi", 12, CAP)), ("30", S("xbold", 15, ROYAL)), ("%  ·  ", S("semi", 12, CAP)),
                                   ("60", S("xbold", 15, NAVY)), ("%  ·  ", S("semi", 12, CAP)), ("10", S("xbold", 15, ROYAL)), ("%", S("semi", 12, CAP))]),
                                P("전략2(원천기술·우주·기초연구)가 연 22~25조원으로 최대", S("reg", 11.5, MUT))], anchor="t")
foot(s, "주: 2027년 정부안, 2028년 이후 중기재정계획(가상). 연평균 증가율 '27→'31, 비중은 반올림. 출처: 디지털과학부 재정집계(가상 데이터)")
ribbon(s, ["중기 투자계획 확정", "전략기술 예산 우선 배분", "예산 집행률 분기 점검"])

# ═════════════════════ 18 맺음말 (v3 closing) ═════════════════════
s = new(L_BODY, "closing-roadmap", "v3 확장 미러. 중앙 결의 제목 + 좌 1Q→4Q 분기 타임라인 + 우 미니 3전략 원 줄. 분기 항목은 각 장 리본의 상반기 핵심과제와 값을 맞춘다.")
indicator(s, "맺음말", "2027 추진 로드맵")
place_title(s, 0.6, 0.76, 12.13, 1.12)
set_title(s, None, w=12.13, runs=paras(["2027년의 약속을", "분기마다 확인받으며 실행하겠습니다."], S("xbold", 30, NAVY, spc=-0.8), a="c", ls=1.04))
tab(s, 0.57, 2.2, 3.6, "2027 분기별 추진 일정", to=8.15, drop=0.36)
for lab, x1, x2 in (("상반기", 1.0, 4.15), ("하반기", 5.1, 8.25)):
    tx(s, x1, 2.9, x2 - x1, 0.28, lab, S("semi", 12.5, LB), a="c", anchor="m")
    line(s, x1, 3.2, x2, 3.2, LB, 0.75)
line(s, 0.75, 3.82, 8.35, 3.82, NAVY, 1.5, tail="triangle")
QS = [("1Q", "공공 AI 모델 공개", "GPU 1.2만 장 발주"), ("2Q", "4개 권역 거점 착공", "한빛호 7호기 조립"),
      ("3Q", "과학고 AI 전공 준비", "협업과제 중간 점검"), ("4Q", "기상위성 상단 시험", "연말 성과 보고회")]
for i, (q, a1, a2) in enumerate(QS):
    x = 1.58 + i * 2.05
    box(s, x - 0.36, 3.46, 0.72, 0.72, fill=ROYAL if i < 2 else WHITE, line=ROYAL, lw=1.5, shape="oval",
        paras=P(q, S("xbold", 16, WHITE if i < 2 else ROYAL), a="c"), anchor="m", inset=0)
    text(s, x - 1.0, 4.34, 2.0, 0.9, [P(a1, S("bold", 14, NAVY), a="c"), P(a2, S("reg", 12.5, MUT), a="c")])
pill(s, 8.85, 2.21, 3.89, "3대 전략 동시 추진", h=0.36, size=14.5)
MX = [9.55, 10.8, 12.05]
linked(s, MX, 3.95, 1.05, [P1, P2, P3])
for (num, _, _, _), cx, lab in zip(STRAT, MX, ["AI\n경쟁력", "원천기술\n확보", "협업·\n재원"]):
    tx(s, cx - 0.5, 3.7, 1.0, 0.5, num, S("xbold", 18, WHITE), a="c", anchor="m")
    text(s, cx - 0.62, 4.6, 1.24, 0.66, paras(lab.split("\n"), S("bold", 13, NAVY), a="c", ls=1.05))
foot(s, "주: 분기 일정은 예산 확정 시점에 따라 조정될 수 있음. 출처: 디지털과학부 기획조정실(가상)", y=5.62, w=7.6)
ribbon(s, ["3대 전략 동시 착수", "분기 성과 점검 공개", "연말 성과 보고회"])

# ═════════════════════ 19 뒤표지 (p-1 문법) ═════════════════════
s = new(L_COV, "back-cover", "표지 레이아웃을 그대로 쓰는 마무리 장. 결의 문장 2줄과 문의처 1줄만 둔다.")
set_title(s, None, w=9.2, h=2.3, runs=paras(["연말에는 숫자로", "보고드리겠습니다."], S("black", 60, IND, spc=-1.5), ls=1.12))
fill_tf(phs(s, PP_PLACEHOLDER.SUBTITLE)[0].text_frame,
        P("디지털과학부 2027년도 업무계획  ·  문의 기획조정실 044-000-0000", S("med", 17, TXT)))

out = os.path.join(HERE, "template.pptx")
D.save(out)
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 5, 7, 12, 15, 17], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(names)} warn={len(WARN)}")
