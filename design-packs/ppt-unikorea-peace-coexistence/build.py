# -*- coding: utf-8 -*-
"""ppt-unikorea-peace-coexistence — v5 네이티브 템플릿 (reference_mode: exact_document)
원본: 2026 업무계획 보고 13p 미러. 가상 기관 '평화교류부'로 치환. 실행: python3 build.py"""
import os, sys, json, math, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.util import Pt
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5

# ── 팔레트 (원본 tokens.json 그대로 + 원본 이미지 실측 3색) ──
BG, BG_TOP, BG_MID, BG_ACC = "050829", "02072B", "02153D", "001B4A"
WH, PALE, LBLUE, GRAY = "FFFFFF", "EDF4FD", "D7E6FB", "EAEDF2"
T2, TM, INK, INK2 = "C9D9E6", "9D9DAE", "050829", "1E213F"
NAVY, BLUE, BLUE2, OBLUE = "08306C", "105FD2", "266ED6", "3668A1"
OR, GOLD = "F59751", "FFFF66"
N1, N2, N3 = "A41729", "C91E28", "9D204B"
S1, S2, S3, S4 = "5794C3", "4AA2C1", "1566A5", "327CAA"
CREAM, CYAN, CYAN2, HAIR, GRID = "FFF0B9", "9EDBF4", "B9E5F7", "C5D2E3", "E3EAF3"
CAT = "5C6470"                       # 원본 tokens chart.category_label
CYAN_PEN = "66FFFF"                  # 실측: p01 표지 손글씨 '한반도'
NUM_BLUE = "4E95D9"                  # 실측: p06 01~04 번호
FOOT = "B4561F"                      # 흰 카드 위 각주(p10·p11 실측 적갈) = 오렌지 셰이드
PANEL = "111433"                     # 실측: p06 우측 인물 패널(네이비 틴트)
MAPF = "26365F"                      # 지도 육지(네이비 틴트)

PEN = face("nanumpen", 400, ea="nanumpen")

D = Deck({"name": "Peace Coexistence Briefing v5",
          "colors": {"dk1": BG, "lt1": WH, "dk2": NAVY, "lt2": PALE, "accent1": BLUE, "accent2": OR,
                     "accent3": N1, "accent4": S1, "accent5": GOLD, "accent6": CYAN,
                     "hlink": BLUE2, "folHlink": OBLUE},
          "major": "Pretendard ExtraBold", "minor": "Pretendard"})
L_COVER, L_BODY, L_SEC, L_BLANK = "01 표지·종결", "02 본문", "03 간지", "04 순서·빈 화면"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_SEC, 6: L_BLANK})
bg(D.prs.slide_master, BG)
for n in (L_COVER, L_BODY, L_SEC, L_BLANK):
    bg(D.layouts[n], BG)


def ph_of(lo, types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types][0]


TT = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
lo = D.layouts[L_COVER]
for p in list(lo.placeholders):
    if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
        p._element.getparent().remove(p._element)
style_placeholder(ph_of(lo, TT), 0.95, 0.95, 6.8, 3.3, 64, PEN, WH, ls=1.0, prompt="손글씨 슬로건 3줄")
style_placeholder(ph_of(D.layouts[L_BODY], TT), 0.6, 0.78, 10.8, 1.25, 30, "xbold", WH, spc=-0.6, ls=1.1,
                  prompt="결론형 제목 — 키워드만 주황")
lo = D.layouts[L_SEC]
style_placeholder(ph_of(lo, TT), 2.3, 1.98, 10.2, 0.95, 44, "xbold", WH, spc=-1.2, ls=1.0, anchor="m",
                  prompt="섹션명")
style_placeholder(ph_of(lo, (PP_PLACEHOLDER.BODY,)), 2.3, 3.0, 10.2, 0.8, 32, PEN, OR, ls=1.0,
                  prompt="손글씨 한 줄")


def bi(target, x, y, col=WH):
    """가상 기관 워드마크(글자만). 원본 BI 자리만 차용, 상징·락업 구조는 쓰지 않는다."""
    return [text(target, x, y, 1.3, 0.28, [P("평화교류부", S("semi", 11, col, spc=0.6))], anchor="m")]


sc = D.scratch()
for name in (L_BODY, L_SEC):
    for shp in bi(sc, 11.62, 0.42):
        D.move_to_layout(shp, name)
    D.move_to_layout(D.field_box(sc.shapes, 12.13, 7.1, 0.6, 0.2, S("med", 8, TM)), name)

# ── 공통 헬퍼 ──
TW = lambda c=WH, s=30: S("xbold", s, c, spc=-0.6)


def crumb(s, t):
    text(s, 0.6, 0.44, 7.5, 0.26, [P(t, S("med", 10, WH))])


def title(s, lines, w=10.8, h=1.25):
    paras = [P([(t, TW(c)) for t, c in ln], ls=1.1) for ln in lines]
    fill_tf(s.shapes.title.text_frame, paras)
    _check_fit(paras, w, h, label="title")


def glow(s, x, y, w, h, col, a=0.85, back=True):
    o = box(s, x, y, w, h, shape="oval")
    set_fill(o, grad=[(0, col, a), (1, BG, 0)], kind="circle")
    if back:
        to_back(o)
    return o


def slot(s, x, y, w, h, grad, label, lc=TM, angle=90):
    """사진 자리: 원본 사진 톤의 그라디언트 + 작은 캡션 라벨."""
    b = box(s, x, y, w, h)
    set_fill(b, grad=grad, angle=angle)
    text(s, x + 0.12, y + h - 0.3, w - 0.24, 0.22, [P(label, S("med", 8, lc, spc=0.4))])
    return b


def check(s, x, y, d=0.17, col=BLUE):
    box(s, x, y, d, d, line=col, lw=1, shape="oval")
    poly(s, [(x + d * .27, y + d * .52), (x + d * .45, y + d * .7), (x + d * .76, y + d * .32)],
         line=col, lw=1.25, closed=False)


def glyph(s, kind, cx, cy, col):
    if kind == "talk":
        box(s, cx - 0.15, cy - 0.12, 0.2, 0.14, line=col, lw=1, shape="round", adj=[0.3])
        box(s, cx - 0.04, cy - 0.01, 0.2, 0.14, line=col, lw=1, shape="round", adj=[0.3])
    elif kind == "link":
        box(s, cx - 0.16, cy - 0.08, 0.2, 0.16, line=col, lw=1.1, shape="oval")
        box(s, cx - 0.04, cy - 0.08, 0.2, 0.16, line=col, lw=1.1, shape="oval")
    elif kind == "doc":
        box(s, cx - 0.1, cy - 0.13, 0.2, 0.26, line=col, lw=1)
        for i in range(3):
            line(s, cx - 0.06, cy - 0.06 + i * 0.06, cx + 0.06, cy - 0.06 + i * 0.06, col, 0.75)
    elif kind == "target":
        box(s, cx - 0.14, cy - 0.14, 0.28, 0.28, line=col, lw=1.25, shape="oval")
        box(s, cx - 0.05, cy - 0.05, 0.1, 0.1, fill=col, shape="oval")


def tag(s, x, y, w, t, fill=OR, h=0.34, size=12, col=WH):
    return box(s, x, y, w, h, fill=fill, shape="round", adj=[0.22],
               paras=[P(t, S("semi", size, col), a="c")], anchor="m", inset=0.04, inset_tb=0)


def card_head(s, x, y, w, t, unit=None, h=0.42):
    box(s, x, y, w, h, fill=BLUE, paras=[P(t, S("bold", 13, WH))], anchor="m", inset=0.18)
    if unit:
        text(s, x + w - 2.2, y, 2.0, h, [P(unit, S("reg", 10, LBLUE), a="r")], anchor="m")


# ── 한반도 지도 (네이티브 자유형) ──
W_N = [(126.55, 37.75), (126.2, 37.76), (125.95, 37.9), (125.7, 37.95), (125.55, 37.75), (125.3, 37.68),
       (125.05, 37.82), (124.73, 38.12), (124.95, 38.4), (125.2, 38.6), (125.38, 38.75), (125.15, 38.95),
       (125.25, 39.25), (125.42, 39.5), (125.1, 39.56), (124.8, 39.55), (124.62, 39.7), (124.35, 39.95)]
BORDER = [(124.6, 40.2), (125.0, 40.45), (125.4, 40.62), (125.75, 40.85), (126.1, 41.05), (126.4, 41.4),
          (126.65, 41.65), (126.9, 41.78), (127.25, 41.55), (127.6, 41.45), (128.0, 41.45), (128.2, 41.6),
          (128.1, 42.0), (128.6, 42.05), (129.0, 42.15), (129.3, 42.4), (129.65, 42.45), (129.9, 42.95),
          (130.2, 42.85), (130.25, 42.6), (130.55, 42.45), (130.7, 42.3)]
E_N = [(130.35, 42.2), (130.05, 42.0), (129.8, 41.78), (129.75, 41.45), (129.7, 41.15), (129.45, 40.85),
       (129.15, 40.65), (128.8, 40.4), (128.55, 40.2), (128.25, 40.0), (127.95, 39.85), (127.6, 39.75),
       (127.45, 39.5), (127.4, 39.2), (127.6, 39.05), (127.9, 38.85), (128.15, 38.7), (128.35, 38.62)]
MDL = [(126.55, 37.75), (126.7, 37.95), (126.95, 38.05), (127.2, 38.22), (127.5, 38.3), (127.8, 38.32),
       (128.1, 38.32), (128.35, 38.62)]
NORTH = W_N + BORDER + E_N + MDL[::-1][1:-1]
SOUTH = MDL + [(128.6, 38.2), (128.9, 37.8), (129.1, 37.5), (129.35, 37.1), (129.45, 36.6), (129.4, 36.2),
               (129.57, 36.05), (129.45, 35.8), (129.4, 35.5), (129.2, 35.2), (129.0, 35.08), (128.75, 35.0),
               (128.45, 34.85), (128.1, 34.9), (127.8, 34.75), (127.55, 34.65), (127.35, 34.48), (127.0, 34.45),
               (126.7, 34.35), (126.5, 34.3), (126.3, 34.55), (126.4, 34.85), (126.3, 35.15), (126.45, 35.5),
               (126.7, 35.95), (126.55, 36.25), (126.45, 36.55), (126.15, 36.75), (126.35, 36.95), (126.75, 37.0),
               (126.65, 37.3), (126.6, 37.5)]
JEJU = [(126.16, 33.32), (126.3, 33.24), (126.55, 33.22), (126.8, 33.28), (126.95, 33.42), (126.85, 33.53),
        (126.6, 33.56), (126.35, 33.5), (126.2, 33.42)]
NL = [[(125.42, 39.5), (126.0, 39.75), (126.6, 40.0), (127.15, 40.4), (127.6, 40.3), (127.95, 39.85)],
      [(125.0, 40.45), (125.5, 40.1), (126.0, 39.75)], [(126.4, 41.4), (126.8, 40.9), (127.15, 40.4)],
      [(127.6, 41.45), (127.7, 40.9), (127.15, 40.4)], [(128.2, 41.6), (128.6, 41.1), (129.15, 40.65)],
      [(128.6, 42.05), (128.9, 41.6), (129.75, 41.45)],
      [(125.2, 38.6), (125.8, 38.75), (126.4, 38.95), (127.0, 39.15), (127.4, 39.2)],
      [(126.4, 38.95), (126.5, 38.5), (126.7, 37.95)], [(125.3, 38.3), (125.9, 38.35), (126.5, 38.5)]]
SL = [[(127.2, 38.22), (127.45, 37.75), (127.65, 37.25)],
      [(127.65, 37.25), (128.3, 37.2), (128.9, 37.15), (129.35, 37.1)],
      [(126.75, 37.0), (127.3, 36.95), (127.65, 37.25)], [(127.3, 36.95), (127.5, 36.5), (127.4, 36.1)],
      [(128.3, 37.2), (128.0, 36.6), (127.85, 36.1)], [(126.7, 36.0), (127.2, 36.1), (127.85, 36.1)],
      [(127.85, 36.1), (128.0, 35.6), (128.5, 35.55), (129.0, 35.65), (129.42, 35.6)],
      [(126.42, 35.45), (126.9, 35.35), (127.55, 35.3), (127.85, 35.55), (127.85, 36.1)],
      [(127.55, 35.3), (127.7, 34.98)]]


def proj(x0, y0, sc_):
    return lambda lon, lat: (x0 + (lon - 124.2) * 0.793 * sc_, y0 + (43.05 - lat) * sc_)


def _pip(pt, pts):
    x, y = pt
    inside = False
    j = len(pts) - 1
    for i in range(len(pts)):
        xi, yi = pts[i]
        xj, yj = pts[j]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi + 1e-12) + xi:
            inside = not inside
        j = i
    return inside


def _bbox(pts):
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)


def kmap(s, x0, y0, sc_, mode="glow"):
    f = proj(x0, y0, sc_)
    Np, Sp, Jp = [f(*p) for p in NORTH], [f(*p) for p in SOUTH], [f(*p) for p in JEJU]
    if mode == "glow":
        for pts, col, a in ((Np, N1, 0.42), (Sp, S3, 0.5)):
            bx, by, bw, bh = _bbox(pts)
            glow(s, bx - 0.7, by - 0.55, bw + 1.4, bh + 1.1, col, a, back=False)
        for pts, g in ((Np, [(0, N3, 0.55), (1, N1, 0.32)]), (Sp, [(0, S3, 0.42), (1, S4, 0.22)]),
                       (Jp, [(0, S3, 0.42), (1, S4, 0.3)])):
            set_fill(poly(s, pts), grad=g, angle=90)
        rnd = random.Random(11)
        g = 0.13 * sc_ / 0.6
        d = 0.026 * sc_ / 0.6
        bx, by, bw, bh = _bbox(Np + Sp)
        yy = by + g / 2
        while yy < by + bh:
            xx = bx + g / 2
            while xx < bx + bw:
                col = N2 if _pip((xx, yy), Np) else (S2 if _pip((xx, yy), Sp) else None)
                if col:
                    dd = box(s, xx - d / 2, yy - d / 2, d, d)
                    set_fill(dd, col, alpha=rnd.uniform(0.25, 0.8))
                xx += g
            yy += g
        for lns, col in ((NL, N2), (SL, S2)):
            for ln in lns:
                q = [f(*p) for p in ln]
                line_alpha(poly(s, q, line=col, lw=2.5, closed=False), 0.14)
                line_alpha(poly(s, q, line=col, lw=0.6, closed=False), 0.75)
        for pts, c1, c2 in ((Np, N2, "E8737B"), (Sp, S2, CYAN), (Jp, S2, CYAN)):
            for lw, a in ((8, 0.1), (4, 0.22)):
                line_alpha(poly(s, pts, line=c1, lw=lw), a)
            poly(s, pts, line=c1, lw=1.5)
            poly(s, pts, line=c2, lw=0.5)
    else:   # plain: 접경지역 지도
        for pts in (Np, Sp, Jp):
            poly(s, pts, fill=MAPF, line=OBLUE, lw=0.75, alpha=0.95)
        for ln in NL + SL:
            line_alpha(poly(s, [f(*p) for p in ln], line=OBLUE, lw=0.5, closed=False), 0.55)
    return f


def mini_agenda(s, cur):
    names = ["2026년 성과 및 평가", "상황 진단", "대응 전략", "중점 추진과제"]
    for i, nm in enumerate(names):
        x = 0.9 + i * 3.0
        on = i == cur
        c = box(s, x, 5.0, 2.8, 1.42, fill=WH, line=None if on else OBLUE, lw=0.75)
        if not on:
            set_fill(c, WH, alpha=0.05)
        box(s, x + 0.22, 5.22, 0.36, 0.36, fill=BLUE if on else NAVY, shape="oval",
            paras=[P(["I", "II", "III", "IV"][i], S("bold", 10, WH), a="c")], inset=0, inset_tb=0)
        text(s, x + 0.22, 5.74, 2.4, 0.4, [P(nm, S("semi", 15, INK if on else TM))], anchor="m")


def picto(s, i, cx, cy, col=BLUE):
    """순서 카드 사진 자리 위 단색 라인 픽토그램(v3 agenda 매핑: 성과·진단·전략·협력)."""
    if i == 0:
        pts = []
        for k in range(10):
            r = 0.5 if k % 2 == 0 else 0.21
            a = -math.pi / 2 + k * math.pi / 5
            pts.append((cx + r * math.cos(a), cy - 0.05 + r * math.sin(a)))
        poly(s, pts, line=col, lw=1.75)
        line(s, cx - 0.45, cy + 0.62, cx + 0.45, cy + 0.62, col, 1.75)
    elif i == 1:
        box(s, cx - 0.42, cy - 0.45, 0.66, 0.66, line=col, lw=1.75, shape="oval")
        line(s, cx + 0.15, cy + 0.14, cx + 0.48, cy + 0.5, col, 2.5)
        for k, hh in enumerate((0.16, 0.28, 0.22)):
            box(s, cx - 0.24 + k * 0.13, cy - 0.04 - hh + 0.12, 0.08, hh, fill=col)
    elif i == 2:
        q = [(cx - 0.55, cy + 0.42), (cx - 0.18, cy + 0.02), (cx + 0.08, cy + 0.2), (cx + 0.5, cy - 0.38)]
        for a, b in zip(q, q[1:]):
            line(s, a[0], a[1], b[0], b[1], col, 1.75, tail="triangle" if b == q[-1] else None)
        for a in q[:-1]:
            box(s, a[0] - 0.06, a[1] - 0.06, 0.12, 0.12, fill=WH, line=col, lw=1.5, shape="oval")
    else:
        box(s, cx - 0.52, cy - 0.3, 0.62, 0.62, line=col, lw=1.75, shape="oval")
        box(s, cx - 0.1, cy - 0.3, 0.62, 0.62, line=col, lw=1.75, shape="oval")


# ═════════ 01 표지 (p01) ═════════
s = D.slide(L_COVER, notes="[01 표지·종결] 원본 p01 미러. 왼쪽 손글씨 슬로건 3줄(제목 개체)은 키워드 1~2개만 시안·주황으로 바꾸고, "
            "오른쪽 한반도 발광 지도는 위치·크기를 그대로 둔다. 지도는 표지와 마무리에만 쓰는 북엔드 장치다.")
fill_tf(s.shapes.title.text_frame, [P("끊긴 길 위에", S(PEN, 64, WH)),
                                     P([("오가는 ", S(PEN, 64, CYAN_PEN)), ("발걸음", S(PEN, 64, OR)), ("을", S(PEN, 64, WH))]),
                                     P("다시 놓는다", S(PEN, 64, WH))])
kmap(s, 8.4, 0.8, 0.6, "glow")
bi(s, 0.95, 6.42)

# ═════════ 02 순서 (p02) ═════════
s = D.slide(L_BLANK, notes="[04 순서·빈 화면] 원본 p02 미러. 위 2.48in 다크 띠 + 흰 바탕 위 4개 카드. 카드명은 2줄까지, "
            "사진 자리는 그라디언트 도형이므로 우클릭 → 도형 채우기 → 그림으로 교체한다.")
bg(s, WH)
band = box(s, 0, 0, W, 2.48, fill=BG)
set_fill(band, grad=[(0, BG_TOP), (1, BG_ACC)], angle=90)
text(s, 0, 0.6, W, 0.6, [P("순 서", S("semi", 26, WH, spc=16), a="c")], anchor="m")
AG = [("I", ["2026년", "성과 및 평가"], [(0, LBLUE), (1, "F5F9FE")], "사진 · 성과 장면"),
      ("II", ["상황 진단"], [(0, "F5F9FE"), (1, CYAN2)], "사진 · 회의 장면"),
      ("III", ["대응 전략"], [(0, CYAN2), (1, PALE)], "사진 · 정책 자료"),
      ("IV", ["중점", "추진과제"], [(0, PALE), (1, LBLUE)], "사진 · 협력 장면")]
for i, (rn, nm, gr, cap) in enumerate(AG):
    x = 0.27 + i * 3.24
    box(s, x, 1.72, 3.07, 5.44, fill=WH, line=GRAY, lw=0.75)
    box(s, x + 1.315, 2.08, 0.44, 0.44, fill=BLUE, shape="oval",
        paras=[P(rn, S("bold", 12, WH), a="c")], inset=0, inset_tb=0)
    text(s, x, 2.66, 3.07, 0.9, [P(t, S("med", 18, INK), a="c", ls=1.05) for t in nm], anchor="m")
    sl = slot(s, x + 0.1, 3.68, 2.87, 3.38, gr, cap, lc=OBLUE, angle=60 + i * 30)
    ray = poly(s, [(x + 0.1, 3.68), (x + 1.4, 3.68), (x + 2.97, 5.6), (x + 2.97, 6.6)])
    set_fill(ray, WH, alpha=0.28)
    picto(s, i, x + 1.535, 5.25)

# ═════════ 섹션 간지 ═════════
SEC = [("I", "2026년 성과 및 평가", "다시 열린 대화, 그 한 해의 기록"),
       ("II", "상황 진단", "지금이 길을 정할 때다"),
       ("III", "대응 전략", "합의는 작게, 이행은 끝까지"),
       ("IV", "중점 추진과제", "말이 아니라 제도로 남긴다")]


def divider(i):
    rn, nm, pen = SEC[i]
    s = D.slide(L_SEC, notes=f"[03 간지] 원본 p02 순서 카드를 축소해 현재 섹션만 흰 카드로 밝힌 확장 원형. 섹션명(제목 개체)과 "
                f"손글씨 한 줄(본문 개체)만 바꾸고, 아래 4카드에서 흰 카드 위치를 해당 섹션으로 옮긴다.")
    box(s, 0.9, 2.0, 1.1, 1.1, fill=BLUE, shape="oval", paras=[P(rn, S("bold", 36, WH), a="c")],
        inset=0, inset_tb=0)
    fill_tf(s.shapes.title.text_frame, [P(nm, S("xbold", 44, WH, spc=-1.2))])
    body = ph_of(s, (PP_PLACEHOLDER.BODY,))
    fill_tf(body.text_frame, [P(pen, S(PEN, 32, OR))])
    mini_agenda(s, i)
    return s


divider(0)

# ═════════ 04 성과 스트립 (p03) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p03 미러 — 위 5칸 성과 카드 + 아래 '향후 보완사항' 2칸. 반투명 카드는 다크 위에 떠 있어야 하므로 "
            "흰색 7% 채움을 유지한다. 칩 안 글자는 2줄·4자 이내, 각주는 노랑 한 줄.")
band = box(s, 0, 3.92, W, 3.58, fill=BG_MID)
set_fill(band, BG_MID, alpha=0.55)
crumb(s, "I. 2026년 성과 및 평가")
title(s, [[("출범 1년, ", WH), ("대화 채널 5곳", OR), ("을 다시 열었다", WH)]])
H5 = [([("교류 기준 3가지", OR)], [("공개 문서로 확정", WH)]),
      ([("접경 긴장 지표", WH)], [("1년 새 ", WH), ("0으로", OR)]),
      ([("남북 연락채널", WH)], [("5곳 ", OR), ("재개통", WH)]),
      ([("접경 주민", WH)], [("안전 대책 ", WH), ("확정", OR)]),
      ([("분기 인식조사로", WH)], [("정책 지지 ", OR), ("확인", WH)])]
for i, (l1, l2) in enumerate(H5):
    x = 0.6 + i * 2.45
    c = box(s, x, 1.62, 2.33, 1.95, fill=WH, line=WH, lw=0.75)
    set_fill(c, WH, alpha=0.07)
    line_alpha(c, 0.28)
    text(s, x + 0.08, 1.76, 2.17, 0.74, [P([(t, S("semi", 13.5, col)) for t, col in l1], a="c", ls=1.05),
                                          P([(t, S("bold", 13.5, col)) for t, col in l2], a="c", ls=1.05)])
    cx = x + 2.33 / 2
    if i == 0:
        for j, t in enumerate(["생활\n우선", "문서\n기록", "공개\n점검"]):
            box(s, cx - 0.98 + j * 0.68, 2.72, 0.6, 0.6, fill=BLUE, line=NUM_BLUE, lw=0.75,
                paras=[P(t, S("semi", 9, WH), a="c", ls=1.0)], inset=0.02, inset_tb=0.02)
    elif i == 1:
        for j, (yr, t, fc) in enumerate([("'25년", "접경 경보\n47회", TM), ("'26년", "경보 발령\n0회", BLUE)]):
            bx = cx - 1.0 + j * 1.1
            tag(s, bx + 0.18, 2.6, 0.54, yr, fill=fc, h=0.2, size=8)
            box(s, bx, 2.86, 0.9, 0.54, fill=fc, paras=[P(t, S("semi", 9, WH), a="c", ls=1.0)],
                inset=0.02, inset_tb=0.02)
        box(s, cx - 0.06, 3.07, 0.1, 0.12, fill=WH, shape="tri", rot=90)
    else:
        sub = {2: [P("정부·군·해사·항공·경제", S("med", 10, T2), a="c")],
               3: [P("접경 4개 군", S("med", 10, T2), a="c"), P("주민 12만 명 대상", S("med", 10, T2), a="c")],
               4: [P("국민인식조사", S("med", 10, T2), a="c"),
                   P([("찬성 ", S("med", 10, T2)), ("64.2%", S("bold", 10, GOLD))], a="c")]}[i]
        text(s, x + 0.1, 2.72, 2.13, 0.6, sub, anchor="m")
text(s, 0.6, 4.1, 5, 0.42, [P("남은 과제", S("bold", 18, WH))], anchor="m")
WIDE = [("상대가 답하지 않을 때도", "이어 갈 조치 목록 확보", "target",
         ["• 무응답 기간별 대체 조치 3단계 준비", "• 국제기구 공동 사업으로 접촉면 유지"], None),
        ("정부가 바뀌어도", "이어지는 운영 체계", "link",
         ["• 교류 합의를 분기 이행 보고서로 공개", "• 10년 기본계획에 연차별 목표 명시"],
         "* 평화교류부 국민인식조사('26.11월): 찬성 64.2%")]
for i, (h1, h2, gk, bl, ft) in enumerate(WIDE):
    x = 0.6 + i * 6.12
    c = box(s, x, 4.62, 6.01, 2.4, fill=WH, line=WH, lw=0.75)
    set_fill(c, WH, alpha=0.07)
    line_alpha(c, 0.28)
    text(s, x + 0.28, 4.82, 4.6, 0.78, [P(h1, S("semi", 15, WH), ls=1.1), P(h2, S("bold", 15, OR), ls=1.1)])
    box(s, x + 5.13, 4.84, 0.6, 0.6, fill=WH, shape="oval")
    glyph(s, gk, x + 5.43, 5.14, BLUE)
    text(s, x + 0.28, 5.72, 5.5, 0.8, [P(t, S("reg", 12, T2), ls=1.35) for t in bl])
    if ft:
        text(s, x + 0.28, 6.58, 5.5, 0.26, [P(ft, S("med", 9.5, GOLD))])

# ═════════ 05 분야별 성과 2×2 (p12) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p12 미러 — 파랑 머리띠 카드 2×2. 머리띠에는 분야명·건수(노랑)·부제를 쓰고, 본문은 체크 항목 3줄 이내. "
            "윗줄 카드는 오른쪽 사진 자리, 아랫줄 카드는 왼쪽 원형 아이콘을 둔다. 건수를 바꾸면 합계(57건)와 제목을 함께 고친다.")
crumb(s, "I. 2026년 성과 및 평가")
title(s, [[("2026년 교류협력 승인 ", WH), ("57건", OR)], [("보건의료가 ", WH), ("21건", OR), ("으로 가장 많았다", WH)]])
Q4 = [("보건의료", "21건", "감염병 공동 대응", [("방역 물자 공동 비축 협의", "9건"), ("의료진 교류 연수", "7건"), ("백신 저온 유통 점검", "5건")], "사진 · 방역 물자 점검", "target"),
      ("기후환경", "14건", "산림·하천 공동 조사", [("산림 병해충 공동 조사", "6건"), ("하천 수질 측정 자료 공유", "5건"), ("황사 관측 자료 교환", "3건")], "사진 · 산림 조사 현장", "link"),
      ("사회문화", "12건", "학술·체육 교류", [("학술 교류 세미나", "5건"), ("청소년 체육 교류", "4건"), ("전통 공예 공동 전시", "3건")], "사진 · 교류 행사", "talk"),
      ("인도지원", "10건", "생활 물자 지원", [("영양 지원 물자 반출", "6건"), ("고령층 생활 물자 지원", "4건")], "사진 · 물자 반출", "doc")]
for k, (nm, cnt, sub, items, cap, gk) in enumerate(Q4):
    x = 0.6 + (k % 2) * 6.15
    y = 2.32 + (k // 2) * 2.28
    box(s, x, y, 5.98, 0.4, fill=BLUE, paras=[P([(nm + " ", S("bold", 13, WH)), (cnt, S("bold", 13, GOLD)),
                                                  ("  ·  " + sub, S("semi", 12, WH))])], anchor="m", inset=0.18)
    box(s, x, y + 0.4, 5.98, 1.72, fill=WH)
    top = k < 2
    tx = x + 0.25 if top else x + 1.05
    if top:
        slot(s, x + 4.08, y + 0.52, 1.78, 1.48, [(0, LBLUE), (1, PALE)], cap, lc=OBLUE, angle=60)
    else:
        box(s, x + 0.25, y + 0.62, 0.58, 0.58, line=BLUE, lw=1, shape="oval")
        glyph(s, gk, x + 0.54, y + 0.91, BLUE)
    for j, (t, n) in enumerate(items):
        yy = y + 0.6 + j * 0.44
        check(s, tx, yy + 0.07)
        text(s, tx + 0.26, yy, 2.75, 0.32, [P(t, S("semi", 12, INK))], anchor="m")
        text(s, tx + 3.0, yy, 0.75, 0.32, [P(n, S("bold", 12, BLUE), a="r")], anchor="m")
text(s, 0.6, 6.85, 12, 0.26, [P("* 평화교류부 교류협력 승인 현황(가상), 2026년 11월 말 기준. 네 분야 합계 57건", S("reg", 9, TM))],
     anchor="m")

divider(1)

# ═════════ 07 핵심 메시지 (p04) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p04 미러 — 좌우 주황 태그 + 발언 인용 + 가운데 V자로 갈라진 사진 띠 + 흰 알약 손글씨 질문. "
            "인용문은 가상 예시이므로 실제 발언·날짜로 교체하고, 손글씨는 이 알약 한 곳에만 둔다.")
crumb(s, "II. 상황 진단")
title(s, [[("상대의 계산이 바뀌는 지금,", WH)], [("먼저 제안할 ", WH), ("세 가지", GOLD), ("를 정해야 한다", WH)]])
tag(s, 0.6, 2.32, 1.45, "협력국 정상")
tag(s, 11.28, 2.32, 1.45, "상대측 대표")
text(s, 0.6, 2.78, 6.0, 0.8, [P("“협력 사업부터 함께 점검하자('26.10.12.)”,", S("med", 14, WH), ls=1.15),
                              P("“실무 접촉 장소는 상대가 정해도 좋다('26.11.3.)”", S("med", 14, WH), ls=1.15)])
text(s, 6.73, 2.78, 6.0, 0.8, [P("“지금 제안된 교류 사업은", S("med", 14, WH), a="r", ls=1.15),
                               P("검토 대상에 올라 있다('26.8.27.)”", S("med", 14, WH), a="r", ls=1.15)])
lp = poly(s, [(0, 3.75), (6.62, 4.32), (6.62, 6.02), (0, 6.02)])
set_fill(lp, grad=[(0, INK2, 0), (0.5, MAPF, 0.95), (1, OBLUE, 0.7)], angle=0)
rp = poly(s, [(6.72, 4.32), (W, 3.75), (W, 6.02), (6.72, 6.02)])
set_fill(rp, grad=[(0, OBLUE, 0.7), (0.5, MAPF, 0.95), (1, INK2, 0)], angle=0)
text(s, 3.2, 4.5, 3.2, 0.22, [P("이미지 ① 협력국 회담 장면", S("med", 8, T2, spc=0.4), a="r")])
text(s, 6.95, 4.5, 3.2, 0.22, [P("이미지 ② 상대측 공개 행사", S("med", 8, T2, spc=0.4))])
pill = box(s, 3.05, 5.7, 7.23, 1.14, fill=WH, shape="round", adj=[0.5])
text(s, 3.25, 5.72, 6.83, 1.1, [P([("먼저 내밀 손", S(PEN, 27, OR)), ("과 ", S(PEN, 27, INK2)), ("지켜야 할 선", S(PEN, 27, NAVY))], a="c", ls=0.95),
                                P("오늘 이 자리에서 함께 정합니다", S(PEN, 27, INK2), a="c", ls=0.95)],
     anchor="m")
text(s, 0, 6.95, W, 0.26, [P("(토의용 초안)", S("med", 10, T2), a="c")])

# ═════════ 08 상반기 일정 행 카드 (p11) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p11 미러 — 왼쪽 파랑 라벨 블록(흰 원 아이콘) + 체크 목록 흰 카드 3행, 오른쪽 사진 콜라주. "
            "행은 3개까지, 체크 항목은 행마다 2개, 각주는 적갈색 한 줄. 사진 자리는 그림으로 교체한다.")
crumb(s, "II. 상황 진단")
title(s, [[("먼저 제안할 시점", OR), ("은", WH)], [("2월과 4월, 두 번이다", WH)]])
ROWS3 = [(["1~2월", "제안 준비"], "talk", [("신년 정책 구상에 대화 제의 문안 포함", "'27.1월"),
                                         ("협력국 정상회담에서 공동 지지 메시지 확보", "'27.2월")],
          "* 정상회담 의제 사전 협의 2회('26.12월·'27.1월)"),
         (["3~4월", "제안 시점"], "target", [("연합훈련 조정과 긴장완화 조치 연계 여부 결정", "'27.3월"),
                                          ("국제 평화포럼에서 대화 제안 공식 발표", "'27.4월")], "* 포럼 참가 예정 18개국(가상)"),
         (["5~6월", "접촉 시도"], "link", [("연락선 기반 실무 접촉 제안", "'27.5월"), ("고위급 회담 개최 목표", "'27.6월")],
          "* 무응답 시 대체 조치 3종 병행")]
for r, (lab, gk, items, ft) in enumerate(ROWS3):
    y = 2.35 + r * 1.53
    lb = box(s, 0.6, y, 1.75, 1.4, fill=BLUE)
    set_fill(lb, grad=[(0, BLUE2), (1, BLUE)], angle=90)
    text(s, 0.76, y + 0.14, 1.5, 0.66, [P(t, S("bold", 15, WH), ls=1.05) for t in lab])
    box(s, 1.78, y + 0.86, 0.42, 0.42, fill=WH, shape="oval")
    glyph(s, gk, 1.99, y + 1.07, BLUE)
    box(s, 2.35, y, 6.6, 1.4, fill=WH)
    for j, (t, d) in enumerate(items):
        yy = y + 0.16 + j * 0.38
        check(s, 2.55, yy + 0.07)
        text(s, 2.82, yy, 4.9, 0.32, [P(t, S("semi", 12, INK))], anchor="m")
        text(s, 7.7, yy, 1.1, 0.32, [P(d, S("med", 10.5, CAT), a="r")], anchor="m")
    text(s, 2.82, y + 0.98, 5.9, 0.28, [P(ft, S("med", 9.5, FOOT))], anchor="m")
for (sx, sy, sw, sh, cap, ang) in ((9.15, 2.35, 3.58, 1.4, "사진 · 정상회담", 30), (9.15, 3.88, 1.73, 2.93, "사진 · 포럼 회의장", 90),
                                   (11.0, 3.88, 1.73, 1.4, "사진 · 실무 접촉", 60), (11.0, 5.41, 1.73, 1.4, "사진 · 접경 지역", 120)):
    slot(s, sx, sy, sw, sh, [(0, MAPF, 1), (1, INK2, 1)], cap, lc=T2, angle=ang)

divider(2)

# ═════════ 11 전략 + 블루 리본 (p05) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p05 미러 — 인용형 제목 + 가운데 주황 부제 + 세로 헤어라인으로 나눈 3칸 + 아래 파랑 리본. "
            "칸 글은 3줄·가운데 정렬, 셋째 줄 키워드만 노랑. 리본 안 손글씨 단어가 이 장의 유일한 손글씨다.")
gb = box(s, 0, 4.4, W, 3.1)
set_fill(gb, grad=[(0, BG, 0), (1, INK2, 0.95)], angle=90)
to_back(gb)
crumb(s, "III. 대응 전략")
title(s, [[("멈춰 선 연락선부터 되살린다", WH)], [("“합의는 작게, 이행은 확실하게”", GOLD), (" 원칙 적용", WH)]])
text(s, 0, 2.3, W, 0.4, [P([("신뢰 회복은 ", S("bold", 18, WH)), ("이행 실적", S("bold", 18, OR)), ("으로 증명한다", S("bold", 18, WH))],
                          a="c")], anchor="m")
COLS = [[[("연락선 정례 통화를", WH)], [("매일 두 차례", WH)], [("정시 운영", GOLD)]],
        [[("방역·산림 분야", WH)], [("공동 사업 3건을", WH)], [("시범 착수", GOLD)]],
        [[("접경 시·군과 함께", WH)], [("주민 설명회를", WH)], [("분기마다 개최", GOLD)]]]
for i, rows in enumerate(COLS):
    cx = 2.67 + i * 4.0
    box(s, cx - 0.11, 3.14, 0.22, 0.22, fill=WH, shape="oval", paras=[P(str(i + 1), S("bold", 9, INK), a="c")],
        inset=0, inset_tb=0)
    text(s, cx - 1.9, 3.58, 3.8, 1.5, [P([(t, S("semi", 17, c)) for t, c in r], a="c", ls=1.2) for r in rows])
    if i:
        ln = line(s, cx - 2.0, 3.05, cx - 2.0, 5.3, T2, 0.75)
        line_alpha(ln, 0.35)
rb = box(s, 0.75, 5.95, 11.83, 0.76, fill=BLUE, line=BLUE2, lw=1)
set_fill(rb, grad=[(0, NAVY), (0.5, BLUE), (1, NAVY)], angle=0)
text(s, 0.75, 5.95, 11.83, 0.76, [P([("“ ", S("bold", 20, WH)), ("작은 합의", S(PEN, 30, GOLD)), ("를 ", S("bold", 20, WH)), ("쌓아", S(PEN, 30, OR)),
                                     (" 신뢰의 ", S("bold", 20, WH)), ("다리", S(PEN, 30, GOLD)), ("를 놓는다 ”", S("bold", 20, WH))], a="c")],
     anchor="m")

# ═════════ 11 비교 라벨 블록 행 (p10·p11) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p10·p11 라벨 블록 행으로 쓴 비교 원형(v3 comparison 슬롯). 왼쪽 파랑 블록에 비교 축, 체크 줄에 올해 방식, "
            "• 줄에 지난 방식, 적갈 각주 한 줄. 행은 3개까지 두고 표로 바꾸지 않는다.")
crumb(s, "III. 대응 전략")
title(s, [[("지난 방식", WH), ("과 ", WH), ("올해 방식", OR), (", 무엇이 다른가", WH)]])
CR = [(["대화 채널"], "talk", "정부·군·해사·항공·경제 5개 채널 병행 운영", "지난 방식: 정상 라인 단일 채널에 의존",
       "* 5개 채널 = 정부·군·해사·항공·경제 연락선"),
      (["협력 분야"], "target", "방역·산림·재난 등 저비용 분야부터 시범 착수", "지난 방식: 대규모 경협 사업 우선",
       "* '27년 시범 사업 3건"),
      (["지속성"], "doc", "분기 이행 보고서와 10년 기본계획으로 연속성 확보", "지난 방식: 정치 일정에 따라 중단 반복",
       "* 국민인식조사·지역 설명회 분기 정례화")]
for r, (lab, gk, now, old, ft) in enumerate(CR):
    y = 1.78 + r * 1.54
    lb = box(s, 0.6, y, 1.95, 1.38, fill=BLUE)
    set_fill(lb, grad=[(0, BLUE2), (1, BLUE)], angle=90)
    text(s, 0.78, y + 0.16, 1.7, 0.4, [P(t, S("bold", 17, WH)) for t in lab])
    box(s, 1.98, y + 0.84, 0.42, 0.42, fill=WH, shape="oval")
    glyph(s, gk, 2.19, y + 1.05, BLUE)
    box(s, 2.55, y, 10.18, 1.38, fill=WH)
    check(s, 2.78, y + 0.25)
    text(s, 3.05, y + 0.18, 9.4, 0.32, [P(now, S("semi", 13, INK))], anchor="m")
    text(s, 3.2, y + 0.56, 9.2, 0.3, [P("• " + old, S("reg", 11.5, INK2))], anchor="m")
    text(s, 3.05, y + 0.94, 9.4, 0.28, [P(ft, S("med", 9.5, FOOT))], anchor="m")
text(s, 0.6, 6.45, 12, 0.26, [P("비교 기준: 평화교류부 정책평가 보고서(가상, 2026)", S("reg", 9, TM))])

divider(3)

# ═════════ 14 정책 철학 인덱스 (p06) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p06 미러 — 왼쪽 01~04 번호 목록(번호는 하늘색, 04만 파랑 상자) + 오른쪽 인물 패널(파랑 태그·인용). "
            "인물 사진 자리는 그라디언트 도형이니 그림으로 교체하고, 「」 안 손글씨 한 곳만 남긴다.")
crumb(s, "IV. 중점 추진과제")
title(s, [[("평화교류 정책", OR), ("은 네 가지 약속으로 움직인다", WH)]])
NUMS = [[("만남이 먼저다 — ", WH), ("「이웃 마을 잇기」", OR), ("로 생활 교류부터 시작한다", WH)],
        [("약속은 기록으로 남긴다 — 모든 합의를 분기 이행 보고서로 공개한다", WH)],
        [("국민이 함께 정한다 — 분기 인식조사와 지역 설명회를 정책에 반영한다", WH)]]
for i, runs in enumerate(NUMS):
    y = 1.6 + i * 0.9
    text(s, 0.6, y - 0.03, 1.0, 0.45, [P(f"0{i + 1}", S("bold", 22, NUM_BLUE))], anchor="m")
    text(s, 0.6, y + 0.38, 8.7, 0.46,
         [P([(t, S(PEN, 22, c) if "「" in t else S("med", 15, c)) for t, c in runs])], anchor="m")
text(s, 0.6, 4.27, 1.0, 0.45, [P("04", S("bold", 22, NUM_BLUE))], anchor="m")
b4 = box(s, 0.6, 4.74, 8.7, 1.92, fill=BLUE)
g4 = box(s, 5.9, 4.74, 3.4, 1.92, shape="rect")
set_fill(g4, grad=[(0, WH, 0), (1, WH, 0.16)], angle=0)
text(s, 0.9, 4.74, 8.2, 1.92, [P([("접경에서 시작한 협력", S("bold", 19, GOLD)), ("을", S("bold", 19, WH))], ls=1.2),
                               P([("생활권 공동체", S("bold", 19, GOLD)), ("로 넓혀 가는", S("bold", 19, WH))], ls=1.2),
                               P([("10년 기본계획", S("bold", 19, GOLD)), ("의 첫해", S("bold", 19, WH))], ls=1.2)], anchor="m")
box(s, 9.62, 0, W - 9.62, H, fill=PANEL)
slot(s, 9.62, 4.4, W - 9.62, 3.1, [(0, PANEL, 0), (1, MAPF, 1)], "인물 사진 영역", lc=T2)
bi(s, 11.62, 0.42)
tag(s, 9.88, 1.6, 3.2, "장관 신년 메시지 중에서", fill=BLUE, h=0.38, size=12, col=GOLD)
text(s, 11.6, 2.06, 1.5, 0.24, [P("'27.1.2.", S("reg", 9, T2), a="r")])
text(s, 9.88, 2.36, 3.25, 2.0, [P("“협력은 거창한 선언보다", S("med", 11.5, WH), ls=1.35),
                                P("지켜진 작은 약속에서 자랍니다.", S("med", 11.5, WH), ls=1.35),
                                P("올해는 지킨 약속의 수로", S("med", 11.5, WH), ls=1.35, sb=8),
                                P("성과를 보고하겠습니다.”", S("med", 11.5, WH), ls=1.35)])

# ═════════ 15 과제 카드 (p07) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p07 미러 — 3칸 머리글(셋째 줄 노랑) + 원형 아이콘 + 흰 목록 카드(네이비 점·분야 태그) + 아래 사진 띠. "
            "목록 카드는 칸당 4개까지, 태그는 2자. 사진 띠는 그라디언트 도형이므로 그림으로 교체한다.")
crumb(s, "IV. 중점 추진과제 ①")
title(s, [[("대화는 정례로", OR), (", ", WH), ("합의는 문서로", OR)]])
TK = [(["주변 4개국과", "분기마다 만나는"], "다자 협의 일정표", "talk",
       [("주변 4개국 분기 협의 일정 확정", "외교"), ("협력국 실무대표 상시 연락망 구축", "외교"),
        ("국제기구 공동 사업 2건 발굴", "국제"), ("지역 안보 대화 의제 사전 조율", "다자")], "사진 · 다자 협의"),
      (["연락선 정시 통화로", "쌓아 가는"], "남북 실무 접촉", "link",
       [("매일 2회 연락선 정시 통화 유지", "통신"), ("실무 접촉 장소·의제 사전 공개", "절차"),
        ("공동 방역 물자 비축 계획 수립", "보건"), ("접경 산림 병해충 공동 조사 제안", "환경")], "사진 · 연락사무 현장"),
      (["합의 이행을", "문서로 남기는"], "교류 기록 체계", "doc",
       [("합의 문서 통합 관리 시스템 구축", "기록"), ("분기 이행 보고서 국회 제출", "보고"),
        ("교류 사업 성과 지표 12종 확정", "평가"), ("민간 교류 신고 절차 간소화", "제도")], "사진 · 문서 서명")]
for i, (hd, hk, gk, items, cap) in enumerate(TK):
    x = 0.6 + i * 4.09
    text(s, x, 1.52, 3.3, 1.1, [P(t, S("semi", 14, WH), ls=1.12) for t in hd] +
         [P(hk, S("bold", 14, GOLD), ls=1.12)])
    box(s, x + 3.33, 1.62, 0.52, 0.52, line=WH, lw=1, shape="oval")
    glyph(s, gk, x + 3.59, 1.88, WH)
    for j, (t, tg) in enumerate(items):
        y = 2.82 + j * 0.7
        box(s, x, y, 3.95, 0.6, fill=WH, shape="round", adj=[0.08])
        box(s, x + 0.16, y + 0.26, 0.08, 0.08, fill=NAVY, shape="oval")
        text(s, x + 0.34, y, 3.0, 0.6, [P(t, S("med", 11, INK))], anchor="m")
        box(s, x + 3.43, y + 0.07, 0.42, 0.2, fill=NAVY, shape="round", adj=[0.3],
            paras=[P(tg, S("bold", 8, WH), a="c")], inset=0, inset_tb=0)
    slot(s, x, 5.82, 3.95, 1.68, [(0, BG, 0), (0.4, INK2, 0.85), (1, MAPF, 1)], cap, lc=T2)

# ═════════ 16 접경지역 지도 (p10) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p10 미러 — 왼쪽 파랑 라벨 블록 + 체크 목록 카드 2개, 오른쪽 접경지역 지도(네이티브 자유형). "
            "군사분계선은 주황 점선, 후보지는 크림 사각. 각주는 카드 안 적갈색 한 줄로 둔다.")
box(s, 9.15, 0, W - 9.15, H, fill=INK2)
crumb(s, "IV. 중점 추진과제 ②")
title(s, [[("접경 주민의 ", WH), ("생활", OR), ("이 먼저 달라지게 한다", WH)]], w=8.4)
text(s, 0.6, 1.5, 8.4, 0.95, [P([("녹색 회랑", S("semi", 15, GOLD)), ("과 ", S("semi", 15, WH)),
                                ("시범지구", S("semi", 15, GOLD)), (" 두 축으로", S("semi", 15, WH))], ls=1.1),
                              P("접경 4개 군 일자리 1,800개 창출", S("bold", 22, WH), ls=1.1)])
RC = [(2.72, 2.42, ["접경 녹색", "회랑 구상"],
       [("c", "생태 탐방 수요가 빠르게 늘고 있다"),
        ("s", "• 접경 방문객 '24년 182만 명 → '26년 241만 명(+32.4%)"),
        ("s", "→ 녹색 회랑 관리 지침(가상) 제정 추진"),
        ("c", "녹색 회랑 탐방로 3개 권역 순차 개방"),
        ("f", "* 서부 → 중부 → 동부 순, '27.5월부터")]),
      (5.3, 1.6, ["누리 협력", "시범지구"],
       [("c", "'27~'28년 누리 협력 시범지구 4곳 지정"), ("f", "* 접경 15개 시·군 대상 공모"),
        ("c", "도로·용수·환경 기반시설 국비 1,240억 원"), ("f", "* 「접경 상생 지원 조례(가상)」 정비")])]
for (y, h, lab, rows) in RC:
    lb = box(s, 0.6, y, 1.95, h, fill=BLUE)
    set_fill(lb, grad=[(0, BLUE2), (1, BLUE)], angle=90)
    text(s, 0.78, y + 0.18, 1.7, h - 0.3, [P(t, S("bold", 17, WH), ls=1.1) for t in lab])
    box(s, 2.55, y, 6.4, h, fill=WH)
    yy = y + 0.16
    for kind, t in rows:
        if kind == "c":
            check(s, 2.75, yy + 0.06)
            text(s, 3.0, yy, 5.8, 0.3, [P(t, S("semi", 12, INK))], anchor="m")
            yy += 0.34
        elif kind == "s":
            text(s, 3.15, yy - 0.02, 5.7, 0.28, [P(t, S("bold" if t[0] == "→" else "reg", 10.5, INK2))], anchor="m")
            yy += 0.3
        else:
            text(s, 3.0, yy - 0.04, 5.8, 0.26, [P(t, S("med", 9.5, FOOT))], anchor="m")
            yy += 0.34
f = kmap(s, 9.6, 0.95, 0.635, "plain")
mq = [f(*p) for p in MDL]
line_alpha(poly(s, mq, line=OR, lw=7, closed=False), 0.25)
mz = poly(s, mq, line=OR, lw=2.25, closed=False)
mz.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
for lon, lat, nm in ((126.62, 37.84, "서부"), (127.35, 38.27, "중부"), (128.2, 38.42, "동부")):
    x, y = f(lon, lat)
    box(s, x - 0.04, y - 0.04, 0.08, 0.08, fill=WH, shape="oval")
    text(s, x - 0.3, y - 0.27, 0.6, 0.2, [P(nm, S("med", 8, WH), a="c")])
for lon, lat in ((126.95, 37.55), (127.35, 37.8), (127.85, 37.95), (128.45, 37.95)):
    x, y = f(lon, lat)
    box(s, x - 0.06, y - 0.06, 0.12, 0.12, fill=CREAM, line=INK, lw=0.5)
x, y = f(128.35, 38.62)
text(s, x - 0.1, y - 0.62, 1.7, 0.28, [P("비무장지대(DMZ)", S("bold", 12, GOLD))], anchor="m")
x, y = f(126.62, 37.84)
line(s, x - 0.05, y + 0.04, x - 0.2, y + 0.3, OR, 0.75)
text(s, x - 1.55, y + 0.2, 1.33, 0.26, [P("녹색 회랑 탐방로", S("bold", 11, OR), a="r")], anchor="m")
box(s, 11.45, 6.68, 0.12, 0.12, fill=CREAM, line=INK, lw=0.5)
text(s, 11.62, 6.62, 1.6, 0.24, [P("시범지구 후보지(4)", S("med", 8.5, T2))], anchor="m")
lg = line(s, 11.36, 6.98, 11.66, 6.98, OR, 2)
lg.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
text(s, 11.72, 6.86, 1.4, 0.24, [P("군사분계선", S("med", 8.5, T2))], anchor="m")
bi(s, 11.62, 0.42)

# ═════════ 16 지도 인포그래픽 3카드 (p08) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p08 미러 — 파랑 머리띠 카드 3개, 옅은 회청 본문 안 지도·단계 원 인포그래픽(시안 원·크림 상자), "
            "아래 파랑 상자 키워드 인용 줄. 지도는 평면형만 쓰고 노드 설명은 크림 상자에 둔다.")
crumb(s, "IV. 중점 추진과제 ③")
title(s, [[("방역·산림·문화", OR), (", 세 분야에서 먼저 성과를 낸다", WH)]])
text(s, 0, 1.5, W, 0.36, [P([("분야별 거점", S("semi", 16, GOLD)), ("을 정하고 ", S("semi", 16, WH)),
                            ("단계별 확대", S("semi", 16, GOLD)), (" 순서를 공개", S("semi", 16, WH))], a="c")], anchor="m")


def mini_map(s, x0, y0, sc_):
    f = proj(x0, y0, sc_)
    for pts in (NORTH, SOUTH, JEJU):
        poly(s, [f(*p) for p in pts], fill=LBLUE, line=OBLUE, lw=0.75)
    m = poly(s, [f(*p) for p in MDL], line=OR, lw=1.5, closed=False)
    m.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
    return f


def cream(s, x, y, w, t):
    box(s, x, y, w, 0.36, fill=CREAM, line=HAIR, lw=0.5, paras=[P(t, S("semi", 9.5, INK))], anchor="m", inset=0.1)


HD3 = ["방역 · 공동 거점 3곳", "산림 · 복원 3단계", "문화 · 교류 허브 1곳"]
CAP3 = [["서부·중부·동부 거점에", "방역 물자를 공동 비축"], ["접경 산림 1,200ha를", "조사 → 시범 → 확대 순으로"],
        ["접경 중부 허브에서", "체육·학술·예술 교류 연 12회"]]
for i in range(3):
    x = 0.6 + i * 4.11
    box(s, x, 2.05, 3.91, 0.4, fill=BLUE, paras=[P(HD3[i], S("bold", 13, WH), a="c")], anchor="m")
    box(s, x, 2.45, 3.91, 3.75, fill=GRAY)
    text(s, x + 0.15, 5.42, 3.61, 0.66, [P(t, S("semi", 11, INK), a="c", ls=1.1) for t in CAP3[i]], anchor="m")
    if i == 1:
        cream(s, x + 0.2, 2.7, 1.95, "대상 · 접경 산림 1,200ha")
        C = [(x + 0.75, 4.75, "1단계", "공동 조사"), (x + 1.95, 4.05, "2단계", "시범 복원"), (x + 3.15, 3.35, "3단계", "확대")]
        for (cx, cy, a, b) in C:
            box(s, cx - 0.45, cy - 0.45, 0.9, 0.9, fill=CYAN, line=NAVY, lw=0.75, shape="oval",
                paras=[P(a, S("bold", 10, NAVY), a="c"), P(b, S("semi", 9.5, INK), a="c")], inset=0, inset_tb=0)
        for (ax, ay, _, _), (bx, by, _, _) in zip(C, C[1:]):
            line(s, ax + 0.36, ay - 0.28, bx - 0.4, by + 0.24, NAVY, 1.25, tail="triangle")
        continue
    f = mini_map(s, x + 0.25, 2.58, 0.28)
    if i == 0:
        nodes = [(126.8, 37.55), (127.45, 37.85), (128.45, 37.9)]
        q = [f(*n) for n in nodes]
        poly(s, q, line=OR, lw=1.5, closed=False)
        for k, (nx, ny) in enumerate(q):
            box(s, nx - 0.1, ny - 0.1, 0.2, 0.2, fill=CYAN, line=NAVY, lw=0.75, shape="oval",
                paras=[P(str(k + 1), S("bold", 8, NAVY), a="c")], inset=0, inset_tb=0)
        for k, t in enumerate(["1 서부 거점 · 방역 물자", "2 중부 거점 · 의료 연수", "3 동부 거점 · 저온 유통"]):
            cream(s, x + 1.85, 2.85 + k * 0.56, 1.88, t)
    else:
        hx, hy = f(127.3, 37.95)
        hb = box(s, hx - 0.26, hy - 0.26, 0.52, 0.52, fill=CREAM, line=NAVY, lw=0.75, dash="dash", shape="oval")
        set_fill(hb, CREAM, alpha=0.85)
        for k, t in enumerate(["중부 허브(가상)", "체육 · 학술 · 예술", "연 12회 교류 행사"]):
            cream(s, x + 1.85, 2.85 + k * 0.56, 1.88, t)
        line(s, hx + 0.26, hy, x + 1.85, 3.03, NAVY, 0.75)
segs = [("“", S("semi", 22, TM), False), ("세 분야", S("bold", 15, WH), True), (" 시범 사업을 ", S("semi", 15, WH), False),
        ("분기마다 점검", S("bold", 15, WH), True), ("하고 ", S("semi", 15, WH), False), ("결과를 공개", S("bold", 15, WH), True),
        ("한다 ", S("semi", 15, WH), False), ("”", S("semi", 22, TM), False)]
ws = [text_fit_w([P(t, st_)]) + (0.24 if bx_ else 0.04) for t, st_, bx_ in segs]
x = (W - sum(ws)) / 2
for (t, st_, bx_), wd in zip(segs, ws):
    if bx_:
        box(s, x, 6.43, wd, 0.38, fill=BLUE, paras=[P(t, st_, a="c")], anchor="m", inset=0, inset_tb=0)
    else:
        text(s, x, 6.43, wd + 0.05, 0.38, [P(t, st_)], anchor="m", check=False)
    x += wd + 0.04

# ═════════ 18 3단 프로세스 (p09) ═════════
s = D.slide(L_BODY, notes="[02 본문] 원본 p09 미러 — 파랑 머리 블록(번호 원) → 흰 본문 → 아래 화살표 → 흰 테두리 네이비 상자, 오른쪽 사례 패널. "
            "칸은 3개 고정, 각주는 적갈색. 패널 사진은 그라디언트 도형이므로 그림으로 교체한다.")
crumb(s, "IV. 중점 추진과제 ③")
title(s, [[("시범 사업", OR), ("은 세 단계로 넓힌다", WH)]])
text(s, 0.6, 1.5, 8.6, 0.32, [P([("방역·산림·재난", S("semi", 14, GOLD)), (" 세 분야", S("semi", 14, WH))])], anchor="m")
text(s, 0.6, 1.84, 8.6, 0.5, [P("준비한 만큼 약속하고, 약속한 만큼 이행", S("bold", 23, WH))], anchor="m")
PC = [("공동 방역", "물자·인력", ["공동 방역 거점 3곳 지정"], "* 서부·중부·동부 각 1곳",
       ["방역 물자 3개월분 비축", "거점별 합동 점검 반기 1회"]),
      ("산림 복원", "병해충 공동 조사", ["접경 산림 1,200ha 조사"], "* 3단계 중 1단계",
       ["조사 결과 공동 보고서 발간", "시범 복원지 2곳 선정"]),
      ("재난 정보", "조기경보 공유", ["홍수·산불 경보 공유 제안"], "* 접경 하천 2곳 우선",
       ["관측 자료 교환 주기 합의", "경보 전달 연락 절차 마련"])]
for i, (h1, h2, bd, ft, nv) in enumerate(PC):
    x = 0.6 + i * 2.88
    box(s, x, 2.62, 2.76, 0.84, fill=BLUE)
    text(s, x + 0.16, 2.62, 1.95, 0.84, [P(h1, S("bold", 14, WH), ls=1.05), P(h2, S("med", 10, LBLUE), ls=1.05)],
         anchor="m")
    box(s, x + 2.2, 2.83, 0.42, 0.42, line=WH, lw=1, shape="oval", paras=[P(f"0{i + 1}", S("semi", 11, WH), a="c")],
        inset=0, inset_tb=0)
    box(s, x, 3.46, 2.76, 1.2, fill=GRAY)
    text(s, x + 0.1, 3.46, 2.56, 1.2, [P(t, S("semi", 11.5, INK), a="c") for t in bd] +
         [P(ft, S("med", 9, FOOT), a="c", sb=4)], anchor="m")
    box(s, x + 1.27, 4.78, 0.22, 0.2, fill=WH, shape="tri", rot=180)
    box(s, x, 5.1, 2.76, 1.3, fill=BG, line=WH, lw=1)
    text(s, x + 0.1, 5.1, 2.56, 0.65, [P(nv[0], S("med", 11, WH), a="c")], anchor="m")
    line(s, x + 0.35, 5.75, x + 2.41, 5.75, TM, 0.5)
    text(s, x + 0.1, 5.75, 2.56, 0.65, [P(nv[1], S("med", 11, WH), a="c")], anchor="m")
pnl = box(s, 9.36, 2.62, 3.37, 3.78, fill=WH, line=WH, lw=0.75)
set_fill(pnl, WH, alpha=0.06)
line_alpha(pnl, 0.22)
text(s, 9.36, 2.74, 3.37, 0.4, [P("공동 사무소(가상)", S("bold", 17, GOLD), a="c")], anchor="m")
text(s, 9.36, 3.14, 3.37, 0.5, [P("실무 접촉이 정례화되면", S("med", 11, WH), a="c"),
                                P("개소 검토", S("bold", 11, GOLD), a="c")])
slot(s, 9.52, 3.74, 3.05, 1.72, [(0, MAPF, 1), (1, INK2, 1)], "사진 · 사무소 예정지", lc=T2, angle=45)
text(s, 9.5, 5.56, 3.1, 0.75, [P("'26.11월 접경 시·군 설명회", S("med", 9, T2), a="c"),
                               P("“연락이 끊기지 않는 창구가", S("med", 9, T2), a="c"),
                               P("생활 가까이 있었으면”", S("med", 9, T2), a="c")])

# ═════════ 19 마무리 (p13) ═════════
s = D.slide(L_COVER, notes="[01 표지·종결] 원본 p13 미러 — 가운데 손글씨 한 줄 + 흰 다짐 문장 + 원근 점선 바닥 + 가운데 한반도 발광 지도(표지와 같은 북엔드). "
            "문장 두 줄만 바꾸고 지도·점선은 그대로 둔다.")
VP = (6.67, 4.1)
for k in range(-9, 10):
    ln = line(s, VP[0], VP[1], VP[0] + k * 1.45, H + 0.02, BLUE, 0.75)
    ln.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
    line_alpha(ln, 0.3)
for yy in (5.0, 5.7, 6.6):
    hz = line(s, 0, yy, W, yy, BLUE, 0.5)
    hz.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
    line_alpha(hz, 0.18)
t = s.shapes.title
t.left, t.top, t.width, t.height = E(1.0), E(0.72), E(11.33), E(1.25)
fill_tf(t.text_frame, [P([("지킨 약속이 쌓여 ", S(PEN, 62, OR)), ("길", S(PEN, 62, CYAN_PEN)), ("이 됩니다", S(PEN, 62, OR))], a="c")])
text(s, 1.0, 2.02, 11.33, 0.55, [P([("2027년, ", S("semi", 24, WH)), ("이행 실적", S("semi", 24, OR)), ("으로 보고드리겠습니다", S("semi", 24, WH))], a="c")],
     anchor="m")
kmap(s, 5.59, 3.05, 0.43, "glow")
bi(s, 7.05, 7.02)

D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "agenda", "section-divider-1", "achievements-strip", "sector-cards-2x2", "section-divider-2",
         "key-message-dual", "schedule-rows", "section-divider-3", "strategy-ribbon", "comparison-rows",
         "section-divider-4", "pledge-index", "task-cards", "border-map", "map-infographic-cards", "process-columns",
         "closing"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 7, 10, 15, 16, 18], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print("slides", len(D.prs.slides), "warns", len(WARN))
