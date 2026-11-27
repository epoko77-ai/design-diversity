# -*- coding: utf-8 -*-
"""ppt-mcst-k-culture v5 — 문화 부처 K-컬처 업무보고 미러 템플릿 (reference_mode: exact_document).
원본 문법(라벤더 태그·네이비 바·탭 카드·라벤더 베일 간지·2x2 과제 매트릭스·산업 트리·라인차트+KPI)을
가상 기관 '문화창의부'와 가상 콘텐츠로 템플릿화한다. 실행: python3 build.py (WARN만 출력)"""
import os, sys, json, math
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                      # noqa
from kit import _check_fit, WARN, FACE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

W, H = 13.333, 7.5
# ── 팔레트 (원본 tokens.json 그대로) ──
NAVY, NAVY2, CNAVY = "32355D", "2A2D55", "022853"
MUTED, CAP, AXIS = "5C5C63", "8E93A7", "A5A5A5"
LAV, VEIL, PILL = "7285E4", "BCC4F2", "C2CAF6"
LAVD, VIOLET, SOFTL, PEARL = "444F85", "3D4EAA", "A0B2E3", "E2E5F9"
BROWN, BROWND, BEIGE = "8F6F56", "583022", "DDCCAB"
RED, YEL, TEAL = "E33D3C", "EAE7A0", "67A0A6"
WHITE, GREYIN, RULE, DASH1, DASH2, DOTL = "FFFFFF", "F1F4F9", "C8E1EE", "DDE2EE", "C5CBD9", "BAD7E7"
BODY_GRAD = [(0, "E5ECF4"), (0.5, "EEF2F7"), (1, "E2E5F9")]
COVER_GRAD = [(0, "EEF2F7"), (0.6, "EEF2F7"), (1, "E2E5F9")]
SEC_GRAD = [(0, "BDC5F3"), (0.5, "C2CAF6"), (1, "E2E5F9")]
ORG = "문화창의부"   # 가상 기관

D = Deck({"name": "K-Culture Lavender Briefing",
          "colors": {"dk1": NAVY, "lt1": WHITE, "dk2": CNAVY, "lt2": "EEF2F7",
                     "accent1": LAV, "accent2": BROWN, "accent3": VEIL, "accent4": NAVY,
                     "accent5": RED, "accent6": VIOLET, "hlink": VIOLET, "folHlink": CAP},
          "major": "Pretendard ExtraBold", "minor": "Pretendard"})
L_COV, L_A, L_SEC, L_B, L_FREE = "01 표지 · 스윕", "02 성과 · 이브라우", "04 간지 · 라벤더 베일", "03 과제 · 네이비 바", "05 배경 · 자유"
D.keep_layouts({0: L_COV, 1: L_A, 2: L_SEC, 3: L_B, 5: L_FREE})


# ───────────────────────── 로컬 헬퍼 ─────────────────────────
def hx(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def bg_at(stops, f):
    f = max(0.0, min(1.0, f))
    for (p0, c0), (p1, c1) in zip(stops, stops[1:]):
        if p0 <= f <= p1:
            t = 0 if p1 == p0 else (f - p0) / (p1 - p0)
            a, b = hx(c0), hx(c1)
            return "%02X%02X%02X" % tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))
    return stops[-1][1]


def lph(layout, idx):
    return [p for p in D.layouts[layout].placeholders if p.placeholder_format.idx == idx][0]


def front(s, *shapes):
    tree = s.shapes._spTree
    for sh in shapes:
        el = sh._element
        el.getparent().remove(el)
        tree.append(el)


def finish(s):
    """플레이스홀더를 맨 앞으로(사진 슬롯·베일 위에 오도록)."""
    for ph in list(s.placeholders):
        front(s, ph)


def bez(p0, p1, p2, p3, n=32):
    out = []
    for i in range(n + 1):
        t = i / n
        u = 1 - t
        out.append((u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
                    u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1]))
    return out


def sweep(s, pts, grad, angle=0):
    sh = poly(s, pts, fill=WHITE)
    set_fill(sh, grad=grad, angle=angle)
    sh.name = "스윕 곡면"
    return sh


def dots(s, x0, y0, cols, rows, step, d=0.032, color=DOTL, alpha=None):
    out = []
    for r in range(rows):
        for c in range(cols):
            o = box(s, x0 + c * step, y0 + r * step, d, d, fill=color, shape="oval")
            if alpha:
                set_fill(o, color, alpha=alpha)
            out.append(o)
    return out


def mark(s, x, y, d=0.2):
    """가상 기관 마크(정부 상징 대체): 네이비 원 + 라벤더 파스텔 점."""
    a = box(s, x, y, d, d, fill=NAVY, shape="oval", name="기관 마크")
    b = box(s, x + d * 0.47, y + d * 0.13, d * 0.4, d * 0.4, fill=VEIL, shape="oval", name="기관 마크")
    return [a, b]


def wordmark(s, x, y, size=11, col=NAVY):
    st = S("semi", size, col)
    tw = text_fit_w([P(ORG, st)]) + 0.08
    text(s, x, y - 0.06, tw, size / 72 * 2.0 + 0.12, [P(ORG, st)], anchor="m", wrap=False)


def round_top(shape, r=0.12):
    pg = shape._element.spPr.find(qn("a:prstGeom"))
    pg.set("prst", "round2SameRect")
    av = pg.find(qn("a:avLst"))
    if av is None:
        av = etree.SubElement(pg, qn("a:avLst"))
    for ch in list(av):
        av.remove(ch)
    for n, v in (("adj1", int(r * 100000)), ("adj2", 0)):
        g = etree.SubElement(av, qn("a:gd"))
        g.set("name", n)
        g.set("fmla", "val %d" % v)


def tab_card(s, x, y, w, h, tab, tcol=NAVY, tw=None, th=0.48, tsize=18):
    """원본 카드 anatomy: 상단 둥근 탭(네이비·브라운·그레이) + 흰 본문 카드 + 미세 그림자."""
    r = 0.06 / min(w, h)
    sh = box(s, x + 0.025, y + 0.045, w, h, fill=NAVY, shape="round", adj=[r], name="카드 그림자")
    set_fill(sh, NAVY, alpha=0.07)
    c = box(s, x, y, w, h, fill=WHITE, shape="round", adj=[r], name="카드")
    tw = tw or (w - 0.56)
    t = box(s, x + (w - tw) / 2, y - th + 0.01, tw, th, fill=tcol, name="카드 탭",
            paras=[P(tab, S("bold", tsize, WHITE, spc=-0.3), a="c")], anchor="m", inset=0.06, inset_tb=0.0)
    round_top(t, 0.12)
    return c


def dashed(s, x1, x2, y, color=DASH2, w=0.75):
    return line(s, x1, y, x2, y, color, w, dash="sysdash")


def chev(t, size=14, col=NAVY, face_="med", sa=0):
    return P([("» ", S("black", round(size * 1.15, 1), col)), (t, S(face_, size, col))], ls=1.15, sa=sa)


def foot(s, t, y=7.05, x=0.85, w=11.7):
    text(s, x, y, w, 0.26, [P(t, S("reg", 9, CAP))], anchor="t")


# ── 사진 슬롯(원본 실사 자리 → 사진 톤을 흉내 낸 그라디언트 + 장식). 교체: 그림 채우기 ──
def _glow(s, cx, cy, rx, ry, col=WHITE, a=0.45):
    g = box(s, cx - rx, cy - ry, 2 * rx, 2 * ry, fill=col, shape="oval", name="사진톤 장식")
    set_fill(g, grad=[(0, col, a), (1, col, 0.0)], kind="circle")
    return g


def fx_concert(s, x, y, w, h):
    _glow(s, x + w * 0.55, y + h * 0.26, w * 0.42, h * 0.2, WHITE, 0.32)
    ox = x + w * 0.55
    for a, b in ((0.04, 0.16), (0.28, 0.40), (0.64, 0.76), (0.86, 0.97)):
        t = poly(s, [(ox, y + 0.02), (x + w * a, y + h * 0.8), (x + w * b, y + h * 0.8)], fill=WHITE, alpha=0.08)
        t.name = "사진톤 장식"
    pts = [(x, y + h)]
    n = 56
    for i in range(n + 1):
        px = x + w * i / n
        py = y + h * 0.85 - h * 0.022 * (1.4 + math.sin(i * 0.55) + 0.45 * math.sin(i * 1.35 + 1))
        pts.append((px, py))
    pts.append((x + w, y + h))
    c = poly(s, pts, fill=NAVY2, alpha=0.88)
    c.name = "사진톤 장식"


def fx_bokeh(s, x, y, w, h, col=BEIGE):
    m = min(w, h)
    for cx, cy, r, a in ((0.2, 0.25, 0.2, 0.42), (0.66, 0.16, 0.13, 0.35), (0.82, 0.56, 0.24, 0.32),
                         (0.36, 0.7, 0.16, 0.38), (0.55, 0.42, 0.09, 0.5), (0.12, 0.86, 0.1, 0.35)):
        _glow(s, x + w * cx, y + h * cy, m * r, m * r, col, a)


def fx_gallery(s, x, y, w, h):
    sp = poly(s, [(x + w * 0.42, y + 0.01), (x + w * 0.58, y + 0.01), (x + w * 0.8, y + h * 0.8), (x + w * 0.2, y + h * 0.8)], fill=BEIGE)
    set_fill(sp, grad=[(0, BEIGE, 0.42), (1, BEIGE, 0.03)], angle=90)
    sp.name = "사진톤 장식"
    fl = box(s, x, y + h * 0.8, w, h * 0.2, fill=BROWND, name="사진톤 장식")
    set_fill(fl, BROWND, alpha=0.55)
    pd = box(s, x + w * 0.45, y + h * 0.56, w * 0.1, h * 0.24, fill=BEIGE, name="사진톤 장식")
    set_fill(pd, BEIGE, alpha=0.5)


def fx_screens(s, x, y, w, h):
    cols, rows = 6, 4
    gx, gy = x + w * 0.06, y + h * 0.1
    cw, chh = w * 0.88 / cols, h * 0.68 / rows
    for r in range(rows):
        for c in range(cols):
            a = 0.05 + 0.16 * (((r * 7 + c * 3) % 5) / 4.0)
            b = box(s, gx + c * cw + 0.03, gy + r * chh + 0.03, cw - 0.06, chh - 0.06,
                    fill=(PILL if (r + c) % 3 == 0 else WHITE), name="사진톤 장식")
            set_fill(b, (PILL if (r + c) % 3 == 0 else WHITE), alpha=a)
    _glow(s, x + w * 0.5, y + h * 0.45, w * 0.4, h * 0.35, WHITE, 0.25)


def fx_sky(s, x, y, w, h):
    _glow(s, x + w * 0.7, y + h * 0.3, w * 0.25, h * 0.22, WHITE, 0.7)
    for base, amp, col, a in ((0.64, 0.07, LAVD, 0.32), (0.76, 0.06, NAVY, 0.5)):
        pts = [(x, y + h)]
        n = 40
        for i in range(n + 1):
            pts.append((x + w * i / n, y + h * (base - amp * (math.sin(i * 0.33 + base * 9) * 0.6 + math.sin(i * 0.11) * 0.4))))
        pts.append((x + w, y + h))
        p = poly(s, pts, fill=col, alpha=a)
        p.name = "사진톤 장식"


def fx_people(s, x, y, w, h):
    _glow(s, x + w * 0.5, y + h * 0.35, w * 0.4, h * 0.3, WHITE, 0.5)
    for cx, hh in ((0.22, 0.62), (0.5, 0.72), (0.78, 0.58)):
        pw_ = w * 0.16
        b = box(s, x + w * cx - pw_ / 2, y + h * (1 - hh), pw_, h * hh, fill=LAVD, shape="round", adj=[0.5], name="사진톤 장식")
        set_fill(b, LAVD, alpha=0.32)


TONES = {
    "concert": ([(0, NAVY2), (0.45, VIOLET), (0.72, SOFTL), (1, LAVD)], 90, fx_concert),
    "warm": ([(0, BROWND), (0.5, BROWN), (1, BEIGE)], 45, lambda s, x, y, w, h: fx_bokeh(s, x, y, w, h, BEIGE)),
    "lantern": ([(0, NAVY), (0.55, BROWN), (1, BEIGE)], 135, lambda s, x, y, w, h: fx_bokeh(s, x, y, w, h, BEIGE)),
    "gallery": ([(0, NAVY2), (0.62, BROWND), (1, BROWN)], 90, fx_gallery),
    "screens": ([(0, NAVY2), (0.55, VIOLET), (1, LAVD)], 60, fx_screens),
    "sky": ([(0, SOFTL), (0.55, PILL), (1, PEARL)], 90, fx_sky),
    "people": ([(0, PEARL), (1, SOFTL)], 90, fx_people),
    "beauty": ([(0, PEARL), (0.6, BEIGE), (1, BROWN)], 70, lambda s, x, y, w, h: fx_bokeh(s, x, y, w, h, WHITE)),
}


def photo(s, x, y, w, h, tone, label=None, fade=(), fcol=None, detail=True, rr=None):
    g, ang, fx = TONES[tone]
    base = box(s, x, y, w, h, fill=NAVY, shape=("round" if rr else "rect"), adj=([rr / min(w, h)] if rr else None), name="사진 슬롯")
    set_fill(base, grad=g, angle=ang)
    if detail:
        _glow(s, x + w * 0.62, y + h * 0.34, w * 0.34, h * 0.3, WHITE, 0.28)
    for side, fw in fade:
        c = fcol or bg_at(BODY_GRAD, x / W)
        if side == "l":
            f = box(s, x - 0.01, y, fw, h, fill=c, name="사진 페이드"); set_fill(f, grad=[(0, c, 1.0), (0.3, c, 0.75), (0.65, c, 0.25), (1, c, 0.0)], angle=0)
        elif side == "t":
            f = box(s, x, y - 0.01, w, fw, fill=c, name="사진 페이드"); set_fill(f, grad=[(0, c, 1.0), (1, c, 0.0)], angle=90)
    if label:
        st = S("med", 8, MUTED)
        lw_ = text_fit_w([P("사진 영역 · " + label, st)]) + 0.26
        lb = box(s, x + w - lw_ - 0.18, y + h - 0.42, lw_, 0.24, fill=WHITE, shape="round", adj=[0.5], name="사진 캡션",
                 paras=[P("사진 영역 · " + label, st, a="c")], inset=0.04, inset_tb=0.0)
        set_fill(lb, WHITE, alpha=0.85)
    return base


def title(s, paras, x=None, y=None, w=None, h=None):
    t = s.shapes.title
    if x is not None:
        t.left, t.top, t.width, t.height = E(x), E(y), E(w), E(h)
    fill_tf(t.text_frame, paras)
    _check_fit(paras, t.width / 914400, t.height / 914400, label="title")


def h1(t, size=40, a="c", col=NAVY):
    return [P(t, S("xbold", size, col, spc=-1.0), a=a, ls=1.1)]


def head_b(s, num, label, msg):
    """03 레이아웃: 번호 원 + 네이비 바 라벨 + 중앙 결론 헤드라인."""
    n = s.placeholders[1]
    fill_tf(n.text_frame, [P([(num[0], S("bold", 19, PILL)), (num[1:], S("bold", 19, WHITE))], a="c")])
    fill_tf(s.placeholders[2].text_frame, [P(label, S("bold", 22, WHITE, spc=-0.3))])
    title(s, h1(msg, 36))


def head_a(s, eyebrow, msg, size=40):
    fill_tf(s.placeholders[1].text_frame, [P(eyebrow, S("med", 16, NAVY, spc=-0.3))])
    title(s, h1(msg, size))


# ───────────────────────── 레이아웃 ─────────────────────────
style_placeholder(lph(L_COV, 0), 1.0, 2.9, 11.333, 0.9, 40, "xbold", CNAVY, spc=-1.0, anchor="m", align="c", prompt="보고서 제목 (40pt)")
style_placeholder(lph(L_COV, 1), 4.0, 4.0, 5.333, 0.4, 13, "semi", NAVY, anchor="m", align="c", prompt="기관명")
style_placeholder(lph(L_A, 0), 0.6, 1.72, 12.133, 0.85, 40, "xbold", NAVY, spc=-1.0, anchor="m", align="c", prompt="결론형 헤드라인 (40pt, 한 줄)")
style_placeholder(lph(L_A, 1), 0.42, 0.28, 7.0, 0.45, 16, "med", NAVY, spc=-0.3, anchor="b", prompt="이브라우 (예: 지난 6개월간 성과)")
style_placeholder(lph(L_B, 0), 0.6, 1.76, 12.133, 0.8, 36, "xbold", NAVY, spc=-1.0, anchor="m", align="c", prompt="결론형 헤드라인 (36pt, 한 줄)")
style_placeholder(lph(L_B, 1), 0.5, 0.68, 0.64, 0.64, 19, "bold", WHITE, anchor="m", align="c", prompt="01")
style_placeholder(lph(L_B, 2), 1.55, 0.71, 11.2, 0.59, 22, "bold", WHITE, spc=-0.3, anchor="m", prompt="과제명 (22pt)")
style_placeholder(lph(L_SEC, 0), 1.12, 3.45, 11.7, 1.0, 40, "xbold", NAVY, spc=-1.0, anchor="m", prompt="간지 선언문 (40pt)")
style_placeholder(lph(L_SEC, 1), 0.74, 2.72, 0.5, 0.5, 18, "bold", WHITE, anchor="m", align="c", prompt="Ⅰ")
style_placeholder(lph(L_FREE, 0), 0.6, 1.1, 12.133, 0.85, 40, "xbold", NAVY, spc=-1.0, anchor="t", align="c", prompt="헤드라인")

bg(D.prs.slide_master, grad=BODY_GRAD, angle=0)
for lo in (L_A, L_B, L_FREE):
    bg(D.layouts[lo], grad=BODY_GRAD, angle=0)
bg(D.layouts[L_COV], grad=COVER_GRAD, angle=0)
bg(D.layouts[L_SEC], grad=SEC_GRAD, angle=0)

sc = D.scratch()


def to(lo, shapes):
    for sh in (shapes if isinstance(shapes, list) else [shapes]):
        D.move_to_layout(sh, lo)


def body_sweeps():
    a = sweep(sc, [(0, 4.5)] + bez((0, 4.5), (1.8, 5.7), (4.4, 6.9), (7.4, 7.5))[1:] + [(0, 7.5)],
              [(0, WHITE, 0.7), (1, WHITE, 0.12)], 0)
    b = sweep(sc, [(9.2, 0)] + bez((9.2, 0), (11.0, 1.3), (12.6, 2.9), (13.333, 5.0))[1:] + [(13.333, 0)],
              [(0, WHITE, 0.5), (1, WHITE, 0.05)], 90)
    return [a, b]


# 표지
c1 = bez((3.4, 0), (6.2, 2.2), (4.6, 6.0), (2.0, 7.5))
c2 = bez((4.6, 0), (7.5, 2.4), (5.9, 6.2), (3.5, 7.5))
to(L_COV, [sweep(sc, [(0, 0)] + c1 + [(0, 7.5)], [(0, WHITE, 0.78), (1, WHITE, 0.3)], 0),
           sweep(sc, c1 + list(reversed(c2)), [(0, VEIL, 0.32), (1, VEIL, 0.06)], 90),
           sweep(sc, [(7.6, 7.5)] + bez((7.6, 7.5), (8.2, 4.6), (10.6, 2.6), (13.333, 2.4))[1:] + [(13.333, 7.5)],
                 [(0, WHITE, 0.3), (1, WHITE, 0.85)], 90),
           sweep(sc, [(8.4, 0)] + bez((8.4, 0), (9.8, 1.2), (11.8, 1.7), (13.333, 1.6))[1:] + [(13.333, 0)],
                 [(0, WHITE, 0.55), (1, WHITE, 0.1)], 90)])
to(L_COV, dots(sc, 12.45, 0.12, 6, 5, 0.14) + dots(sc, 0.25, 5.75, 7, 8, 0.14, alpha=0.85))

# 02 성과 · 이브라우
to(L_A, body_sweeps() + dots(sc, 12.62, 0.1, 5, 4, 0.14) + dots(sc, 0.18, 6.25, 8, 7, 0.14, alpha=0.8))
to(L_A, [line(sc, 0.38, 0.86, 10.85, 0.86, DASH2, 1.0), line(sc, 0.38, 0.86, 0.84, 0.86, LAV, 2.5)])
to(L_A, text(sc, 11.05, 0.7, 1.85, 0.32, [P(ORG, S("semi", 10, NAVY))], anchor="m", wrap=False))

# 03 과제 · 네이비 바
to(L_B, body_sweeps() + dots(sc, 12.72, 0.08, 4, 4, 0.14) + dots(sc, 0.18, 6.25, 8, 7, 0.14, alpha=0.8))
to(L_B, [box(sc, -0.3, 0.36, 2.45, 0.19, fill=LAV, shape="round", adj=[0.5], name="라벤더 태그"),
         text(sc, 0.12, 0.36, 2.0, 0.19, [P(ORG + " 2027 중점 과제", S("med", 7, WHITE))], anchor="m", wrap=False),
         box(sc, 1.26, 0.71, 11.7, 0.59, fill=NAVY, shape="round", adj=[0.5], name="네이비 바"),
         box(sc, 0.5, 0.68, 0.64, 0.64, fill=CAP, line=WHITE, lw=2, shape="oval", name="번호 원")])

# 04 간지 · 라벤더 베일
pill = box(sc, 1.08, 2.78, 6.6, 0.38, fill=WHITE, shape="round", adj=[0.5], name="간지 필")
set_fill(pill, grad=[(0, WHITE, 0.92), (0.6, WHITE, 0.7), (1, WHITE, 0.0)], angle=0)
to(L_SEC, [sweep(sc, [(0, 5.0)] + bez((0, 5.0), (1.6, 6.0), (3.6, 7.0), (6.0, 7.5))[1:] + [(0, 7.5)],
                 [(0, WHITE, 0.55), (1, WHITE, 0.0)], 0), pill,
           text(sc, 1.42, 2.78, 3.0, 0.38, [P("중점 과제", S("med", 15, NAVY))], anchor="m", wrap=False),
           box(sc, 0.74, 2.72, 0.5, 0.5, fill=LAVD, line=WHITE, lw=1.5, shape="oval", name="로마숫자 원")])

# 05 배경 · 자유
to(L_FREE, body_sweeps() + dots(sc, 12.62, 0.1, 5, 4, 0.14) + dots(sc, 0.18, 6.25, 8, 7, 0.14, alpha=0.8))


# ───────────────────────── 슬라이드 ─────────────────────────
def N(lo, txt):
    return "[%s] %s" % (lo, txt)


# 1 표지 (p-01)
s = D.slide(L_COV, N(L_COV, "원본 p-01 미러. 제목 한 줄과 기관명(텍스트)만 중앙에 둔다 — 장식은 레이아웃의 스윕 곡면과 모서리 도트가 맡는다. 기관명은 부제 플레이스홀더다. 정부 상징 자리에 마크를 그리지 않는다."))
title(s, [P("2027년 %s 주요 업무 추진계획" % ORG, S("xbold", 40, CNAVY, spc=-1.0), a="c")])
stl = S("semi", 13, NAVY)
sub = s.placeholders[1]
sub.left, sub.top, sub.width, sub.height = E(4.0), E(4.0), E(5.333), E(0.4)
fill_tf(sub.text_frame, [P(ORG, stl)])
finish(s)

# 2 핵심 메시지 스플릿 (p-02)
s = D.slide(L_FREE, N(L_FREE, "원본 p-02 미러. 왼쪽 절반은 3줄 선언문(54pt Black), 오른쪽 절반은 실사 사진 자리다. 사진은 '사진 슬롯' 도형 → 도형 서식 → 그림 채우기로 넣고, '사진톤 장식' 도형과 캡션은 지운다."))
photo(s, 6.25, 0, W - 6.25, H, "concert", label="공연장 전경", fade=[("l", 2.2)])
text(s, 0.78, 0.62, 5.0, 0.36, [P("%s 2027년 업무계획" % ORG, S("med", 13, CAP))])
title(s, [P(t, S("black", 54, NAVY2, spc=-1.5), ls=1.12) for t in ("창작 현장에서", "관광 현장까지,", "예산이 닿습니다.")], 0.72, 1.0, 6.4, 3.15)
wordmark(s, 0.8, 6.74, 11)
finish(s)

# 3 성과 3-up (p-03)
s = D.slide(L_A, N(L_A, "원본 p-03 미러. 탭 카드 3개(탭 색: 네이비·브라운·그레이)에 성과 한 건씩. 카드 안은 가운데 정렬, 두 건이면 점선으로 나눈다. 본문은 16pt Medium 네이비."))
head_a(s, "지난 6개월간 성과", "공모 심사와 계약부터 공정하게 바꿨습니다")
xs, cw_, cy, chh = (0.55, 4.87, 9.19), 3.6, 4.0, 2.95
cards = [("심사 공정성 확보", NAVY, [["심사위원 명단 사후 공개와", "이해충돌 회피 규정을", "모든 공모 사업에 적용"]]),
         ("계약 분쟁 대응", BROWN, [["계약 분쟁 상담 창구", "한 곳으로 통합"], ["표준계약서 12종", "개정·보급"]]),
         ("현장 의견 수렴", MUTED, [["현장 창작자 패널", "64명 구성"], ["분기별 토론으로", "개선 과제 38건 발굴"]])]
st16 = S("med", 16, NAVY, spc=-0.3)
for x, (tab, col, groups) in zip(xs, cards):
    tab_card(s, x, cy, cw_, chh, tab, col, th=0.55, tsize=19)
    gh = chh / len(groups)
    for gi, g in enumerate(groups):
        text(s, x + 0.2, cy + gi * gh, cw_ - 0.4, gh, [P(t, st16, a="c", ls=1.3) for t in g], anchor="m")
        if gi:
            dashed(s, x + 0.3, x + cw_ - 0.3, cy + gi * gh)
foot(s, "기준: 2026년 7~12월 조치 실적(가상).", x=0.55)
finish(s)

# 4 성과 2-up 양쪽 헤드라인 (p-06)
s = D.slide(L_A, N(L_A, "원본 p-06 미러. 두 분야를 좌우로 맞세울 때 쓴다 — 양쪽 헤드라인(36pt) 아래 탭 카드 1장씩, 카드 안 3행은 점선으로 나눈다. 왼쪽 헤드라인은 제목 플레이스홀더, 오른쪽은 텍스트 상자다."))
fill_tf(s.placeholders[1].text_frame, [P("지난 6개월간 성과", S("med", 16, NAVY, spc=-0.3))])
title(s, h1("체육 행정 투명화", 36), 0.55, 1.72, 6.0, 0.85)
text(s, 6.78, 1.72, 6.0, 0.85, h1("방문객 맞이 정비", 36), anchor="m")
cols2 = [(0.75, "운영 공개", NAVY, [("종목 단체 회계 분기 공시", "공시 대상 42개 → 68개 단체"),
                              ("선수 고충 신고 창구 일원화", "신고 후 7일 이내 조사 착수"),
                              ("대표 선발 기준 사전 공개", "선발 3개월 전 기준 공개")]),
         (6.98, "수요 맞춤 대응", BROWN, [("개별 여행객 안내 체계 개편", "다국어 안내 6개 언어로 확대"),
                                   ("공항 입국 대기 시간 단축", "자동 심사대 40대 추가"),
                                   ("지역 숙박 품질 인증 도입", "인증 숙소 1,200곳")])]
for x, tab, col, rows in cols2:
    w2, y2, h2 = 5.6, 3.43, 3.52
    tab_card(s, x, y2, w2, h2, tab, col, tw=3.2, th=0.48, tsize=17)
    rh = h2 / 3
    for i, (a_, b_) in enumerate(rows):
        text(s, x + 0.25, y2 + i * rh, w2 - 0.5, rh, [P(a_, S("med", 15, NAVY, spc=-0.3), a="c", sa=3),
                                                     P(b_, S("reg", 12, MUTED), a="c")], anchor="m")
        if i:
            dashed(s, x + 0.35, x + w2 - 0.35, y2 + i * rh)
foot(s, "기준: 2026년 하반기 조치 실적(가상).", x=0.75)
finish(s)

# 5 목차 = 10대 과제 매트릭스 (p-07)
s = D.slide(L_FREE, N(L_FREE, "원본 p-07 미러(목차 겸 과제 체계도). 왼쪽 매트릭스는 지붕(글로벌 확산)·두 기둥(제작업·연계산업)·바닥(창작 기반) 구조, 오른쪽은 같은 색 블록으로 묶은 번호 목록이다. 과제명을 바꾸면 양쪽 색 묶음을 함께 맞춘다."))
text(s, 0, 0.5, W, 0.32, [P("%s 2027년 업무계획" % ORG, S("med", 12, CAP), a="c")])
line(s, 0.6, 0.98, 12.733, 0.98, DASH2, 0.75)
line(s, 6.42, 0.98, 6.92, 0.98, LAV, 2.5)
title(s, h1("열 가지 과제를 네 갈래로 묶었습니다"), 0.6, 1.1, 12.133, 0.85)
pn = box(s, 0.62, 2.62, 12.09, 5.25, fill=WHITE, line=WHITE, lw=1, shape="round", adj=[0.04], name="패널")
set_fill(pn, WHITE, alpha=0.55)
box(s, 3.1, 2.28, 7.13, 0.68, fill=NAVY, line=NAVY2, lw=2.5, shape="round", adj=[0.5],
    paras=[P("중점 과제 10", S("bold", 24, WHITE), a="c")])
mx, my = 1.9, 3.4
box(s, mx, my, 3.65, 0.72, fill=WHITE, line=NAVY, lw=1.0, paras=[P("글로벌 확산", S("bold", 17, NAVY), a="c")])
box(s, mx, my + 0.72, 1.42, 2.2, fill=VIOLET, paras=[P("콘텐츠", S("bold", 16, WHITE), a="c"), P("제작업", S("bold", 16, WHITE), a="c")])
box(s, mx + 1.42, my + 0.72, 0.81, 2.2, fill=WHITE)
box(s, mx + 2.23, my + 0.72, 1.42, 2.2, fill=SOFTL, paras=[P("문화", S("bold", 16, WHITE), a="c"), P("연계산업", S("bold", 16, WHITE), a="c")])
box(s, mx, my + 2.92, 3.65, 0.73, fill=LAVD, paras=[P("창작 기반", S("bold", 17, WHITE), a="c")])
box(s, mx, my, 3.65, 3.65, line=NAVY, lw=1.25, name="매트릭스 외곽")
TASKS = [(1, "창작자 계약·안전망 정비", 1100, 1240, "계약·안전망"),
         (2, "신작 제작 지원 확충", 2600, 2860, "신작 제작"),
         (3, "지원금 집행 절차 간소화", 400, 410, "집행 간소화"),
         (4, "생활권 문화 격차 축소", 2800, 3150, "생활권 격차"),
         (5, "문화유산 디지털 보존", 1650, 1980, "디지털 보존"),
         (6, "콘텐츠 제작사 성장 지원", 5600, 6720, "제작사 성장"),
         (7, "팬덤 소비재 수출 연계", 1200, 1350, "팬덤 소비재"),
         (8, "해외 문화거점 확충", 2100, 2410, "해외 거점"),
         (9, "외래 방문객 유치 확대", 2550, 2980, "방문객 유치"),
         (10, "근거리 국내여행 장려", 1750, 1900, "근거리 여행")]

def item(s, n, t, y, x=7.58):
    box(s, x, y + 0.03, 0.2, 0.2, fill=NAVY, shape="oval", paras=[P(str(n), S("bold", 8, WHITE), a="c")], inset=0, inset_tb=0)
    text(s, x + 0.3, y, 4.0, 0.26, [P(t, S("med", 10.5, NAVY))], anchor="m")


lx = 6.2
box(s, lx, 3.4, 1.2, 1.62, fill=LAVD, paras=[P("창작 기반", S("bold", 15, WHITE), a="c")])
b_ = box(s, 7.45, 3.4, 4.45, 1.62, fill=PEARL); set_fill(b_, PEARL, alpha=0.7)
for i in range(5):
    item(s, TASKS[i][0], TASKS[i][1], 3.51 + i * 0.28)
box(s, lx, 5.12, 0.42, 1.93, fill=WHITE, line=NAVY, lw=1.0, paras=[P(c, S("bold", 12, NAVY), a="c", ls=1.0) for c in ("글", "로", "벌", "확", "산")], inset=0)
box(s, 6.67, 5.12, 0.73, 0.62, fill=VIOLET, paras=[P("콘텐츠", S("bold", 9.5, WHITE), a="c", ls=1.05), P("제작업", S("bold", 9.5, WHITE), a="c", ls=1.05)], inset=0.02, inset_tb=0)
box(s, 6.67, 5.79, 0.73, 1.26, fill=SOFTL, paras=[P("문화", S("bold", 9.5, WHITE), a="c", ls=1.05), P("연계산업", S("bold", 9.5, WHITE), a="c", ls=1.05)], inset=0.02, inset_tb=0)
for yy, hh in ((5.12, 0.62), (5.79, 1.26)):
    b_ = box(s, 7.45, yy, 4.45, hh, fill=PEARL); set_fill(b_, PEARL, alpha=0.7)
item(s, 6, TASKS[5][1], 5.30)
for i in range(4):
    item(s, TASKS[6 + i][0], TASKS[6 + i][1], 5.86 + i * 0.29)
finish(s)

# 6 예산 탭 카드 3-up (원본 p-03·p-05 탭 카드 문법)
s = D.slide(L_A, N(L_A, "원본 p-03·p-05 탭 카드 문법의 예산 개요(원본에 표가 없어 표 대신 카드로 쓴다). 카드마다 묶음 합계와 전년 대비 증감, 점선 아래 과제별 금액. 금액을 바꾸면 묶음 합계·증감률·헤드라인 비율을 함께 다시 계산한다."))
tot26 = sum(t[2] for t in TASKS)
tot27 = sum(t[3] for t in TASKS)
inc6 = (TASKS[5][3] - TASKS[5][2]) / (tot27 - tot26)
head_a(s, "%s 2027년 업무계획" % ORG, "예산 2.5조 원, 증액분 %d%%를 콘텐츠 제작업에" % round(inc6 * 100))
BRK = [("제작 지원", 3200), ("완성보증 출자", 2000), ("해외 진출 패키지", 1520)]
assert sum(v for _, v in BRK) == TASKS[5][3]
for x, (tab, col, ts, br) in zip((0.55, 4.87, 9.19), (("창작 기반", NAVY, TASKS[0:5], None), ("콘텐츠 제작업", BROWN, TASKS[5:6], BRK), ("문화 연계산업", MUTED, TASKS[6:10], None))):
    a26, a27 = sum(t[2] for t in ts), sum(t[3] for t in ts)
    tab_card(s, x, 4.0, 3.6, 2.95, tab, col, th=0.55, tsize=19)
    text(s, x + 0.2, 4.08, 3.2, 0.95, [P("{:,}억 원".format(a27), S("semi", 20, NAVY, spc=-0.3), a="c", sa=2),
                                      P("2026년 {:,}억 원 대비 +{:.1f}%".format(a26, (a27 / a26 - 1) * 100), S("reg", 12, MUTED), a="c")], anchor="m")
    dashed(s, x + 0.3, x + 3.3, 5.1)
    rows = [(str(t[0]), t[4], t[3]) for t in ts] if br is None else [(None, nm, v) for nm, v in br]
    for j, (n, nm, v) in enumerate(rows):
        yy = 5.22 + j * 0.3
        if n:
            box(s, x + 0.32, yy + 0.04, 0.2, 0.2, fill=NAVY, shape="oval", paras=[P(n, S("bold", 8, WHITE), a="c")], inset=0, inset_tb=0)
        text(s, x + 0.6, yy, 1.8, 0.28, [P(nm, S("med", 12.5, NAVY))], anchor="m")
        text(s, x + 2.3, yy, 1.0, 0.28, [P("{:,}".format(v), S("semi", 12.5, NAVY), a="r")], anchor="m")
foot(s, "단위: 억 원. 주: 정부안 기준, 증감률은 2026년 본예산 대비. 합계 {:,}억 원(+{:.1f}%). 출처: {} 재정운용계획(가상).".format(tot27, (tot27 / tot26 - 1) * 100, ORG), x=0.55)
finish(s)


def section(num, msg, tone, label, notes):
    s = D.slide(L_SEC, N(L_SEC, notes))
    x = 5.3
    photo(s, x, 0, W - x, H, tone, label=label)
    v = box(s, x - 0.01, 0, W - x + 0.01, H, fill=VEIL, name="라벤더 베일")
    set_fill(v, grad=[(0, bg_at(SEC_GRAD, x / W), 1.0), (0.3, VEIL, 0.82), (0.62, VEIL, 0.3), (1, VEIL, 0.06)], angle=0)
    fill_tf(s.placeholders[1].text_frame, [P(num, S("bold", 18, WHITE), a="c")])
    title(s, h1(msg, 40, a="l"))
    finish(s)


# 7 간지 Ⅰ (p-08)
section("Ⅰ", "창작자가 버틸 수 있는 환경부터 만듭니다.", "warm", "전통시장 골목",
        "원본 p-08·p-12·p-14·p-18 미러. 오른쪽 사진 위로 라벤더 베일이 왼쪽으로 짙어지며 배경과 이어진다. 로마숫자는 번호 원 플레이스홀더, '중점 과제' 필은 레이아웃에 고정돼 있다. 사진은 '사진 슬롯'에 그림 채우기로 넣고 베일 도형은 그대로 둔다.")

# 8 번호 과제 3건 (p-09)
s = D.slide(L_B, N(L_B, "원본 p-09 미러. 한 장에 과제 3건을 번호 원 + 짧은 네이비 바 + » 갈매기 두 줄로 쌓는다. 오른쪽 사진은 왼쪽·위쪽으로 페이드된다. 과제가 2건이면 행 간격 1.42in를 유지하고 사진을 키운다."))
head_b(s, "01", "계약 · 신작 · 집행 절차", "창작자가 먼저 체감하도록 세 가지를 바꿉니다")
photo(s, 8.55, 2.7, W - 8.55, H - 2.7, "gallery", label="창작 공간", fade=[("l", 1.6), ("t", 0.7)])
items = [("창작자 계약·안전망 정비", ["프리랜서 예술인 4만 명까지 고용보험 가입 지원", "표준계약서 미사용 사업은 평가 감점, 적용률 80% 목표"]),
         ("신작 제작 지원 확충", ["문학·연극·무용 신작 1,200편 제작 지원", "청년 창작자 첫 발표 무대 연 400회 운영"]),
         ("지원금 집행 절차 간소화", ["공모·심사·정산 창구 통합, 지급 기간 45일→15일", "현장 창작자 참여 심사 비율 50% 이상"])]
for i, (t, ls_) in enumerate(items):
    y0 = 2.85 + i * 1.42
    box(s, 0.62, y0 - 0.02, 0.46, 0.46, fill=CAP, line=WHITE, lw=2, shape="oval", paras=[P(str(i + 1), S("bold", 16, WHITE), a="c")], inset=0, inset_tb=0)
    box(s, 1.2, y0, 6.9, 0.42, fill=NAVY, shape="round", adj=[0.5], paras=[P(t, S("bold", 16, WHITE, spc=-0.3))], inset=0.24, inset_tb=0)
    text(s, 1.42, y0 + 0.52, 6.8, 0.8, [chev(l, 13.5, sa=4) for l in ls_])
finish(s)

# 9 전환 헤드라인 + 3-up (p-10)
s = D.slide(L_B, N(L_B, "원본 p-10 미러. 넓은 카드 1장(사진 2장) + 좁은 카드 2장. 좁은 카드는 점선으로 위아래 두 사업을 나누고, 굵은 사업명 아래 회색 수치를 둔다. 헤드라인에 전환을 말할 때만 ‘→’를 쓴다."))
head_b(s, "04", "생활권 문화 격차 축소", "공연장을 짓기보다 공연을 동네로 보냅니다")
yc, hc = 3.44, 3.51
tab_card(s, 0.85, yc, 5.15, hc, "거점 순회 공연·전시", NAVY, tw=4.5, th=0.46, tsize=16)
text(s, 1.05, yc + 0.14, 4.75, 0.72, [P("대형 공연·전시를 지역 거점 40곳에 순회", S("semi", 16, NAVY, spc=-0.3), a="c", sa=2),
                                      P("연 160회, 비수도권 관람객 80만 명 목표", S("reg", 13, MUTED), a="c")])
photo(s, 1.05, yc + 0.98, 2.3, 2.35, "concert")
photo(s, 3.5, yc + 0.98, 2.3, 2.35, "gallery")
for x, tab, col, groups in ((6.4, "생활 문화비 지원", BROWN, [(["문화생활 포인트", "지원 확대"], ["13만 원 → 15만 원"]), (["청년 관람 크레딧"], ["연 18만 원", "비수도권 +5만 원"])]),
                            (9.65, "동네 서재", MUTED, [(["생활권 서재", "특화 프로그램"], ["지역서점 320곳 연계"]), (["세대별", "읽기 모임"], ["영유아·청소년·중장년"])])):
    tab_card(s, x, yc, 2.85, hc, tab, col, tw=2.45, th=0.46, tsize=16)
    gh = hc / 2
    for gi, (lead, sub_) in enumerate(groups):
        ps = [P(t, S("semi", 16, NAVY, spc=-0.3), a="c", ls=1.15) for t in lead]
        ps[-1]["sa"] = 3
        ps += [P(t, S("reg", 13, MUTED), a="c") for t in sub_]
        text(s, x + 0.12, yc + gi * gh, 2.61, gh, ps, anchor="m")
    dashed(s, x + 0.25, x + 2.6, yc + gh)
foot(s, "주: 2027년 목표치(가상). 문화생활 포인트는 1인당 연간 지원액.")
finish(s)

# 10 간지 Ⅱ
section("Ⅱ", "제작사가 다음 작품을 바로 시작하게 돕습니다.", "screens", "콘텐츠 제작 현장",
        "간지 원형 반복(원본은 4회). 사진 톤만 바꾸고 베일·필·로마숫자 위치는 고정한다. 선언문은 '~합니다.' 한 문장(원본 문장을 옮기지 않는다).")

# 11 산업 재정의 트리 (p-13)
s = D.slide(L_FREE, N(L_FREE, "원본 p-13 미러. 브라운 필(상위 산업) 아래 베이지 컨테이너, 안쪽 라벤더 박스에 네이비 필 + 흰 3열 분류, 오른쪽은 사진 타일 4개. 바깥 회색 필은 파급 효과 계단 카드 3장으로 이어진다."))
title(s, h1("문화산업의 범위를 넓혀 다시 묶습니다", 40, a="r"), 3.4, 0.6, 9.33, 0.9)
cn = box(s, 0.5, 2.55, 7.6, 3.95, fill=BEIGE, line=BROWN, lw=1.25, shape="round", adj=[0.05], name="확장 산업 컨테이너")
set_fill(cn, BEIGE, alpha=0.3); line_alpha(cn, 0.55)
line(s, 8.1, 3.13, W, 3.13, CAP, 1.0)
box(s, 4.0, 2.22, 3.7, 0.62, fill=BROWN, shape="round", adj=[0.5], paras=[P("확장 문화산업", S("bold", 22, WHITE), a="c")])
box(s, 0.72, 3.08, 4.9, 3.2, fill=PEARL, line=CAP, lw=1.0, shape="round", adj=[0.05])
box(s, 1.87, 2.86, 2.6, 0.42, fill=NAVY, shape="round", adj=[0.5], paras=[P("콘텐츠 제작업", S("bold", 15, WHITE), a="c")])
tree = [("미디어", ["영화·드라마", "게임", "애니메이션", "음원", "웹소설"]), ("생활문화", ["공예품", "전통주", "고택 숙박"]), ("공연·전시", ["연극", "무용", "시각예술", "문학 행사"])]
for i, (hd, its) in enumerate(tree):
    x = 0.9 + i * 1.55
    box(s, x, 3.42, 1.44, 2.68, fill=WHITE, shape="round", adj=[0.05])
    text(s, x, 3.5, 1.44, 0.32, [P(hd, S("bold", 14, NAVY), a="c")], anchor="m")
    dashed(s, x + 0.15, x + 1.29, 3.88)
    for j, it in enumerate(its):
        box(s, x + 0.17, 3.98 + j * 0.4, 1.1, 0.3, fill=GREYIN, line=DASH1, lw=0.75, shape="round", adj=[0.5],
            paras=[P(it, S("med", 10, MUTED), a="c")], inset=0.02, inset_tb=0)
for (x, y), lbl, tone in zip(((5.82, 3.08), (6.9, 3.08), (5.82, 4.72), (6.9, 4.72)), ("식문화", "패션", "뷰티", "관광"),
                             ("warm", "people", "beauty", "sky")):
    box(s, x, y, 0.98, 1.52, fill=WHITE, line=DASH1, lw=0.75, shape="round", adj=[0.08])
    photo(s, x + 0.07, y + 0.07, 0.84, 1.0, tone, detail=False, rr=0.06)
    text(s, x, y + 1.11, 0.98, 0.36, [P(lbl, S("semi", 11.5, NAVY), a="c")], anchor="m")
box(s, 8.75, 2.85, 3.75, 0.56, fill=MUTED, shape="round", adj=[0.5], paras=[P("산업 간 파급 효과", S("bold", 18, WHITE), a="c")])
for (x, y), lbl, tone in zip(((8.55, 3.65), (9.95, 4.35), (11.35, 5.05)),
                             (("해외 매장", "공동 입점"), ("재방문", "의향 상승"), ("지역 제조업", "주문 증가")),
                             ("people", "beauty", "warm")):
    box(s, x, y, 1.32, 1.95, fill=WHITE, line=DASH1, lw=0.75, shape="round", adj=[0.06])
    photo(s, x + 0.08, y + 0.08, 1.16, 1.12, tone, detail=False, rr=0.06)
    text(s, x, y + 1.24, 1.32, 0.62, [P(t, S("semi", 11.5, NAVY), a="c", ls=1.1) for t in lbl], anchor="m")
foot(s, "주: 산업 분류는 %s 2027년 업무계획(가상) 기준." % ORG, y=6.62, x=0.5, w=7.6)
finish(s)

# 12 2-up 카드 + 가운데 사진 (p-15·p-16)
s = D.slide(L_B, N(L_B, "원본 p-15·p-16 미러. » 리드 두 줄 아래 탭 카드 2장(각 3행, 점선 구분)과 가운데 사진. 원본에 없는 막대·도넛 차트는 넣지 않는다 — 수치는 행 문장과 각주로 쓴다."))
head_b(s, "06", "콘텐츠 제작사 성장 지원", "콘텐츠 수출을 2027년 210억 달러로 키웁니다")
text(s, 0.95, 2.6, 11.5, 0.7, [chev("음악·영상·게임 수출 지원을 하나의 해외 진출 패키지로 운영", 13.5, sa=3),
                               chev("완성보증 2,000억 원 출자로 중견 제작사의 차기작 자금 공백 해소", 13.5)])
yc, hc = 3.86, 3.09
photo(s, 4.98, yc - 0.44, 3.37, hc + 0.44, "concert", label="공연 현장", rr=0.06)
for x, tab, col, rows in ((0.85, "음악·공연", NAVY, [("공연 해외 투어 지원", "연 60개 팀, 항공·운송비 70%"), ("음원 해외 유통 수수료 지원", "중소 기획사 150곳"), ("공공 공연장 대관료 인하", "평일 대관 30% 할인")]),
                          (8.6, "영상·게임", BROWN, [("시리즈 기획 개발비 지원", "작품당 최대 3억 원, 40편"), ("인디 게임 해외 출시 지원", "현지화·심의 대응 120개 작품"), ("제작비 세액공제 상향", "중견 제작사 15% → 20%")])):
    tab_card(s, x, yc, 3.9, hc, tab, col, tw=2.4, th=0.44, tsize=16)
    rh = hc / 3
    for i, (a_, b_) in enumerate(rows):
        text(s, x + 0.2, yc + i * rh, 3.5, rh, [P(a_, S("semi", 15, NAVY, spc=-0.3), a="c", sa=3), P(b_, S("reg", 12.5, MUTED), a="c")], anchor="m")
        if i:
            dashed(s, x + 0.3, x + 3.6, yc + i * rh)
foot(s, "주: 콘텐츠 수출 2025년 165억 달러 → 2027년 목표 210억 달러, 완성보증 출자는 제작사 성장 지원 예산 6,720억 원에 포함(가상). 출처: %s 콘텐츠산업 통계(가상)." % ORG)
finish(s)

# 13 사진 클러스터 3-up (p-17)
s = D.slide(L_B, N(L_B, "원본 p-17 미러. 브라운 탭 3개 아래 사진이 카드 위쪽 절반을 채우고, 굵은 사업명 한 줄 + 점선 + 회색 두 줄이 따른다. 사진 교체는 '사진 슬롯'에 그림 채우기."))
head_b(s, "07", "팬덤 소비재 수출 연계", "팬덤이 찾는 소비재를 콘텐츠와 함께 수출합니다")
for x, tab, tone, lead, subs in ((0.85, "식품", "warm", "현지 한식당 120곳 공동 마케팅", ["드라마 속 메뉴 연계 판촉", "식품 수출 상담 600건"]),
                                 (4.9, "화장품", "beauty", "팬미팅 연계 체험관 18곳", ["중소 브랜드 340개 동반 입점", "현지 인증 컨설팅 지원"]),
                                 (8.95, "의류", "people", "공동 브랜드 쇼룸 6개 도시", ["디자이너 120팀 바이어 매칭", "온라인 기획전 연 4회"])):
    tab_card(s, x, 3.36, 3.55, 3.59, tab, BROWN, tw=1.7, th=0.44, tsize=16)
    photo(s, x + 0.14, 3.5, 3.27, 1.9, tone, rr=0.06)
    text(s, x + 0.15, 5.5, 3.25, 0.36, [P(lead, S("semi", 15, NAVY, spc=-0.3), a="c")], anchor="m")
    dashed(s, x + 0.3, x + 3.25, 5.94)
    text(s, x + 0.15, 6.02, 3.25, 0.82, [P(t, S("reg", 13, MUTED), a="c", ls=1.25) for t in subs], anchor="m")
foot(s, "2027년 목표: 소비재 동반수출 계약 3,000건(가상).")
finish(s)

# 14 간지 Ⅲ
section("Ⅲ", "해외 관객을 다시 오는 방문객으로 만듭니다.", "lantern", "야간 문화행사",
        "간지 원형 반복. 마지막 장(Ⅳ)이 필요하면 이 슬라이드를 복제해 로마숫자·선언문·사진만 바꾼다.")

# 15 » 내러티브 + 글로브 (p-19)
s = D.slide(L_B, N(L_B, "원본 p-19 미러. » 갈매기 + 흰 필 4줄(16pt)이 왼쪽, 오른쪽은 청록 연결망 글로브(도형). 줄 수는 3~5줄, 한 줄은 한 사업. 글로브 화살표는 자유형 선이라 끝점을 끌어 옮길 수 있다."))
head_b(s, "08", "해외 문화거점 확충", "해외 거점을 32곳에서 40곳으로 늘립니다")
gx, gy, gr = 10.45, 4.85, 2.05
sp = box(s, gx - gr, gy - gr, 2 * gr, 2 * gr, fill=WHITE, line=TEAL, lw=0.75, shape="oval", name="글로브")
set_fill(sp, grad=[(0, WHITE, 0.95), (1, RULE, 0.6)], kind="circle"); line_alpha(sp, 0.6)
for k in (0.3, 0.62, 0.88):
    m_ = box(s, gx - gr * k, gy - gr, 2 * gr * k, 2 * gr, line=TEAL, lw=0.6, shape="oval", name="글로브 경선")
    line_alpha(m_, 0.45)
for lat in (-0.62, -0.31, 0, 0.31, 0.62):
    half = gr * math.sqrt(1 - lat * lat)
    l_ = line(s, gx - half, gy + lat * gr, gx + half, gy + lat * gr, TEAL, 0.6)
    line_alpha(l_, 0.45)
hub = (gx - 0.45, gy - 0.3)
for dx_, dy_ in ((12.95, 2.75), (13.05, 4.95), (12.55, 6.95), (8.3, 6.7), (8.1, 3.25)):
    vx, vy_ = dx_ - hub[0], dy_ - hub[1]
    dist = math.hypot(vx, vy_)
    px_, py_ = vy_ / dist, -vx / dist
    lift = 0.28 * dist
    p1 = (hub[0] + vx * 0.3 + px_ * lift, hub[1] + vy_ * 0.3 + py_ * lift)
    p2 = (hub[0] + vx * 0.72 + px_ * lift * 0.8, hub[1] + vy_ * 0.72 + py_ * lift * 0.8)
    arc = poly(s, bez(hub, p1, p2, (dx_, dy_), 28), line=TEAL, lw=2.25, closed=False)
    arc.name = "연결 화살표"
    te = etree.SubElement(arc.line._get_or_add_ln(), qn("a:tailEnd"))
    te.set("type", "triangle"); te.set("w", "med"); te.set("len", "med")
    if dx_ < W - 0.1 and dy_ < H - 0.1:
        box(s, dx_ - 0.06, dy_ - 0.06, 0.12, 0.12, fill=TEAL, shape="oval")
box(s, hub[0] - 0.09, hub[1] - 0.09, 0.18, 0.18, fill=NAVY, line=WHITE, lw=1.5, shape="oval", name="허브")
for i, t in enumerate(["복합 문화거점 8곳 신설, 공연·전시·한식을 한 공간에", "현지 방송사와 공동 기획 시리즈 20편",
                       "현지 대학 한국학 강좌 260개 개설", "개발도상국 문화시설 협력 12개국"]):
    y = 2.95 + i * 0.92
    text(s, 0.6, y, 0.42, 0.56, [P("»", S("black", 20, NAVY), a="c")], anchor="m")
    pl_ = box(s, 0.98, y, 6.95, 0.56, fill=WHITE, shape="round", adj=[0.5], name="갈매기 필")
    set_fill(pl_, grad=[(0, WHITE, 0.96), (0.7, WHITE, 0.78), (1, WHITE, 0.0)], angle=0)
    text(s, 1.22, y, 6.6, 0.56, [P(t, S("med", 16, NAVY, spc=-0.3))], anchor="m")
foot(s, "주: 해외 거점 수는 문화원·복합거점 합계, 2027년 목표(가상).")
finish(s)

# 16 라인차트 + KPI + CTA (p-20)
s = D.slide(L_B, N(L_B, "원본 p-20 미러(시그니처). 왼쪽 탭 카드에 산점도-선 차트(실적 실선, 목표·전망 점선, 미래 구간 노란 음영), 오른쪽 브라운 탭 카드에 목표 2줄 + 위쪽 화살표 + 테두리 필 실행 과제. 값 라벨·배수 표지는 차트 위 도형이라 데이터를 바꾸면 함께 옮긴다."))
head_b(s, "09", "외래 방문객 유치 확대", "외래 방문객을 2030년 2,900만 명까지 늘립니다")
yc, hc = 3.42, 3.53
OURS = [(2000, 480), (2003, 470), (2006, 610), (2009, 760), (2012, 1110), (2015, 1290), (2017, 1330), (2019, 1750),
        (2020, 250), (2021, 100), (2022, 320), (2023, 1100), (2024, 1640), (2025, 1880)]
OURS_T = [(2025, 1880), (2027, 2200), (2029, 2700), (2030, 2900)]
COMP = [(2000, 450), (2003, 520), (2006, 730), (2009, 820), (2012, 840), (2015, 1860), (2017, 2640), (2019, 3190),
        (2020, 410), (2021, 30), (2022, 380), (2023, 2500), (2024, 3520), (2025, 3900)]
COMP_T = [(2025, 3900), (2027, 4300), (2030, 5200)]
r25 = 1880 / 3900 * 100
r30 = 2900 / 5200 * 100
tab_card(s, 0.85, yc, 6.4, hc, "방문객 추이 — 2025년 경쟁 목적지의 %d%% 수준" % round(r25), NAVY, tw=5.9, th=0.44, tsize=15)
fx_, fy_, fw_, fh_, PL = 1.0, 3.55, 6.1, 3.25, (0.06, 0.14, 0.86, 0.72)
X0, Y0, XW, YH = fx_ + PL[0] * fw_, fy_ + PL[1] * fh_, PL[2] * fw_, PL[3] * fh_
xm = lambda yr: X0 + (yr - 2000) / 30.0 * XW
ym = lambda v: Y0 + YH * (1 - v / 7000.0)
z = box(s, xm(2025), Y0, xm(2030) - xm(2025), YH, fill=YEL, name="미래 음영")
set_fill(z, YEL, alpha=0.55)
line(s, X0, Y0 + YH, X0 + XW, Y0 + YH, AXIS, 0.75)
line(s, X0, Y0 + YH, X0, Y0 - 0.12, AXIS, 0.75, tail="triangle")
cd = XyChartData()
for nm, pts in (("방한 외래관광객", OURS), ("방한 목표", OURS_T), ("경쟁 목적지 A", COMP), ("경쟁 목적지 A 전망", COMP_T)):
    se = cd.add_series(nm)
    for a_, b_ in pts:
        se.add_data_point(a_, b_)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, E(fx_), E(fy_), E(fw_), E(fh_), cd).chart
chart_base(ch, 9, MUTED, plot_layout=PL)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, visible=False); xa.minimum_scale = 2000; xa.maximum_scale = 2030
axis_style(ya, visible=False); ya.minimum_scale = 0; ya.maximum_scale = 7000
for se, col, dash in zip(ch.plots[0].series, (NAVY, NAVY, RED, RED), (None, True, None, True)):
    ln_ = se.format.line
    ln_.color.rgb = rgb(col); ln_.width = Pt(2.25)
    if dash:
        ln_.dash_style = MSO_LINE_DASH_STYLE.DASH
    try:
        se.smooth = False
    except Exception:
        pass
chart_fonts(ch)
for yr in (2000, 2005, 2010, 2015, 2020, 2025, 2030):
    text(s, xm(yr) - 0.3, Y0 + YH + 0.04, 0.6, 0.22, [P("’%02d" % (yr % 100), S("med", 9, CAP), a="c")], anchor="t")
lgx = X0 + 0.2
for i, (nm, col) in enumerate((("방한 외래관광객", NAVY), ("경쟁 목적지 A", RED))):
    xx = lgx + i * 1.75
    line(s, xx, Y0 - 0.2, xx + 0.26, Y0 - 0.2, col, 2.25)
    text(s, xx + 0.32, Y0 - 0.32, 1.4, 0.24, [P(nm, S("med", 9, MUTED))], anchor="m")
text(s, X0 + XW - 1.2, Y0 - 0.32, 1.2, 0.24, [P("(단위: 만 명)", S("reg", 8.5, CAP), a="r")], anchor="m")


def vlab(cx, y, txt, col):
    w_ = text_fit_w([P(txt, S("bold", 8, WHITE))]) + 0.14
    box(s, cx - w_ / 2, y, w_, 0.19, fill=col, shape="round", adj=[0.3], paras=[P(txt, S("bold", 8, WHITE), a="c")], inset=0.01, inset_tb=0)


vlab(xm(2000) + 0.32, ym(480) - 0.48, "480", NAVY); vlab(xm(2000) + 0.32, ym(450) - 0.26, "450", RED)
vlab(xm(2015), ym(1290) + 0.07, "1,290", NAVY); vlab(xm(2015), ym(1860) - 0.27, "1,860", RED)
vlab(xm(2024) - 0.2, ym(3520) - 0.27, "3,520", RED)
vlab(xm(2030) - 0.3, ym(2900) + 0.06, "2,900", NAVY); vlab(xm(2030) - 0.3, ym(5200) - 0.25, "5,200", RED)
mxx = xm(2024) + 0.07
line(s, mxx, ym(1640) - 0.04, mxx, ym(3520) + 0.05, RED, 1.25, head="triangle", tail="triangle")
vlab(xm(2024) + 0.3, (ym(1640) + ym(3520)) / 2 - 0.1, "×%.1f" % (3520 / 1640), RED)
tab_card(s, 7.7, yc, 4.8, hc, "2030년 목표 2,900만 명", BROWN, tw=3.9, th=0.44, tsize=15)
text(s, 7.9, yc + 0.18, 4.4, 0.42, [P("2029년 2,700만 명 달성", S("semi", 17, NAVY, spc=-0.3), a="c")], anchor="m")
dashed(s, 8.1, 12.1, yc + 0.73)
text(s, 7.9, yc + 0.84, 4.4, 0.42, [P("2030년 2,900만 명 목표", S("semi", 17, NAVY, spc=-0.3), a="c")], anchor="m")
text(s, 7.9, yc + 1.27, 4.4, 0.3, [P("경쟁 목적지 대비 %d%% → %d%%, 격차 축소" % (round(r25), round(r30)), S("reg", 12, MUTED), a="c")], anchor="m")
ax_, ay_ = 10.1, yc + 1.72
ar = poly(s, [(ax_, ay_), (ax_ + 0.36, ay_ + 0.32), (ax_ + 0.15, ay_ + 0.32), (ax_ + 0.15, ay_ + 0.68),
              (ax_ - 0.15, ay_ + 0.68), (ax_ - 0.15, ay_ + 0.32), (ax_ - 0.36, ay_ + 0.32)], fill=BEIGE)
set_fill(ar, grad=[(0, BEIGE, 0.95), (1, BEIGE, 0.25)], angle=90)
box(s, 8.25, yc + 2.6, 3.7, 0.5, fill=WHITE, line=BROWN, lw=1.25, shape="round", adj=[0.5],
    paras=[P("부처 합동 유치 협의체 운영", S("bold", 14, NAVY), a="c")])
foot(s, "주: 2026년 이후는 목표·전망치. ‘경쟁 목적지 A’는 비교용 가상 국가. 출처: %s 관광통계(가상)." % ORG)
finish(s)

# 17 » 다섯 줄 + 사진 (p-21)
s = D.slide(L_B, N(L_B, "원본 p-21 미러. 헤드라인 아래 » 갈매기 다섯 줄(연도별 목표를 한 줄씩), 오른쪽 사진은 왼쪽·위쪽으로 페이드. 원본에 없는 단계형 로드맵 도식 대신 이 문법으로 일정을 쓴다."))
head_b(s, "09", "외래 방문객 유치 확대", "지방에 머무는 일정을 해마다 늘립니다")
photo(s, 8.7, 2.7, W - 8.7, H - 2.7, "lantern", label="야시장 거리", fade=[("l", 1.8), ("t", 0.7)])
for i, t in enumerate(["2027년 2,200만 명 — 입국 절차 간소화 12개국, 지방 직항 8개 노선",
                       "2028년 2,450만 명 — 지역 거점 도시 5곳 지정, 체류형 상품 200종",
                       "2029년 2,700만 명 — 야간 문화행사 연중 운영, 크루즈 기항 30% 확대",
                       "2030년 2,900만 명 — 1인당 지출 1,600달러, 재방문율 40%",
                       "지방 방문 비중 2025년 34% → 2030년 45%"]):
    text(s, 0.75, 2.92 + i * 0.74, 7.9, 0.5, [chev(t, 15)], anchor="m")
foot(s, "주: 외래 방문객 기준 연도별 목표, 1인당 지출은 항공료 제외(가상).", x=0.75)
finish(s)

# 18 4-up 사업 카드 (p-23)
s = D.slide(L_B, N(L_B, "원본 p-23 미러. 탭 카드 4장 — 사진 + 굵은 사업명 + 점선 + 회색 두 줄. 탭 색은 네이비·브라운·그레이를 번갈아 쓰고, 4장을 넘기면 두 장으로 나눈다."))
head_b(s, "10", "근거리 국내여행 장려", "가까운 곳부터 자주 떠나도록 네 가지를 지원합니다")
for i, (tab, col, tone, lead, subs) in enumerate((("주말 근교 패스", NAVY, "sky", "철도·버스 30% 할인", ["연 4회, 1회 2인까지", "수도권 외 출발 우선"]),
                                                   ("지역 축제 달력", BROWN, "lantern", "축제 120개 일정 통합", ["날씨·교통 실시간 안내", "축제 요금 신고제 운영"]),
                                                   ("무장애 관광지", MUTED, "gallery", "60곳 이동 동선 정비", ["휠체어·유아차 이동 경로", "점자·음성 안내 설치"]),
                                                   ("근로자 휴가 지원", NAVY, "people", "여행비 10만 원 매칭", ["근로자 15만 명 대상", "중소기업 우선 선정"]))):
    x = 0.85 + i * 2.95
    tab_card(s, x, 3.36, 2.8, 3.59, tab, col, tw=2.3, th=0.44, tsize=15)
    photo(s, x + 0.12, 3.48, 2.56, 1.7, tone, rr=0.06)
    text(s, x + 0.1, 5.28, 2.6, 0.38, [P(lead, S("semi", 15, NAVY, spc=-0.3), a="c")], anchor="m")
    dashed(s, x + 0.25, x + 2.55, 5.74)
    text(s, x + 0.12, 5.82, 2.56, 1.0, [P(t, S("reg", 12.5, MUTED), a="c", ls=1.25) for t in subs], anchor="m")
foot(s, "2027년 목표: 국내여행 경험률 88%(가상).")
finish(s)

# 19 마무리 (p-25)
s = D.slide(L_FREE, N(L_FREE, "원본 p-25 미러. 왼쪽에 28pt 도입구 + 54pt 마감 선언 2줄, 왼쪽 아래 기관 마크, 오른쪽은 실사 사진 자리. 사진 교체 방법은 2번 슬라이드와 같다."))
photo(s, 7.0, 0, W - 7.0, H, "sky", label="도심 러닝 코스", fade=[("l", 2.2)])
text(s, 0.78, 2.3, 6.0, 0.55, [P("열 가지 과제의 성과는", S("med", 28, NAVY, spc=-0.5))], anchor="m")
title(s, [P(t, S("black", 54, NAVY2, spc=-1.5), ls=1.12) for t in ("다음 보고에서", "숫자로 확인합니다.")], 0.72, 2.95, 6.5, 2.0)
wordmark(s, 0.8, 6.74, 11)
finish(s)

# ───────────────────────── 저장 + 점검 ─────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
NAMES = ["cover", "key-message-split", "achievements-3up", "achievements-2up-dual-headline", "agenda-task-matrix",
         "budget-cards-3up", "section-divider-1", "numbered-tasks", "transition-3up", "section-divider-2", "industry-tree",
         "twin-cards-photo", "photo-cluster-3up", "section-divider-3", "narrative-globe", "tourism-line-kpi", "chevron-list-photo",
         "program-cards-4up", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 5, 7, 11, 16, 2], open(os.path.join(HERE, "_preview.json"), "w"))

from pptx import Presentation
from fontTools.ttLib import TTFont
cmap = TTFont(FACE["reg"][2]).getBestCmap()
prs = Presentation(out)
assert len(prs.slides) == len(NAMES), (len(prs.slides), len(NAMES))


def _texts(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from _texts(sh.shapes)
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            yield sh.text_frame.text
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for c in row.cells:
                    yield c.text


for i, sl in enumerate(prs.slides, 1):
    miss = {ch for t in _texts(sl.shapes) for ch in t if ord(ch) > 32 and ord(ch) not in cmap}
    if miss:
        print("WARN s%02d glyph missing: %s" % (i, "".join(sorted(miss))))
for w_ in WARN:
    print("WARN", w_)
