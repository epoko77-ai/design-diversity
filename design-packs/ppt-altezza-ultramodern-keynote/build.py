# -*- coding: utf-8 -*-
"""ppt-altezza-ultramodern-keynote — renewal v5 네이티브 템플릿 (19장).
장르: 울트라모던 제품·공간 런칭 키노트. 가상 브랜드 'OBLIQ(오블릭)'의 2027 컬렉션 「SLOPE」 —
공기정화 타워 · 빌트인 인덕션 · 냉장 칼럼 · 의류관리 캐비닛 · 벽면 모듈 시스템.
시그니처 모티프: '15° 슬로프' — 사선으로 잘린 톤 필드 + 1.5pt 민트 엣지 + 정밀 각도 표시(호·기준선·15° 라벨).
실행: python3 build.py → template.pptx
"""
import os, sys, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree
from pptx.enum.dml import MSO_LINE_DASH_STYLE

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
BG, SURF, TXT, MUT, MINT, DL = "13141A", "3A3C46", "F4F4F6", "9A9CA6", "2EE6A6", "5A5C66"
BG2, BG3, SURF2, SURF_L = "1B1C23", "23242C", "2C2E36", "4A4C56"        # near-black~panel 사이 단계
GRY_L, GRY_LL = "C8CAD2", "E2E3E8"                                        # 라이트 장 전용 회색 단계
MINT_DK, MINT_SH, MINT_T = "0E7F5C", "1A483D", "A6F5DA"                   # 민트 셰이드/틴트
INK2 = "3A3C46"

THEME = {
    "name": "Altezza Ultramodern",
    "colors": {"dk1": BG, "lt1": TXT, "dk2": SURF, "lt2": MUT, "accent1": MINT, "accent2": DL,
               "accent3": MUT, "accent4": MINT_DK, "accent5": MINT_T, "accent6": SURF_L,
               "hlink": MINT, "folHlink": MUT},
    "major": "Pretendard ExtraBold", "minor": "Pretendard",
}

# ── 캔버스 ────────────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, MR = 0.583, 12.75
CW = MR - ML
T15 = math.tan(math.radians(15))
T10 = math.tan(math.radians(10))

# ── 폰트 (Archivo 전 굵기 + 한글 Pretendard 짝) ──────────────────────
H8 = face("archivo", 800, ea="pretendard")
H7 = face("archivo", 700, ea="pretendard")
SB = face("archivo", 600, ea="pretendard")
MD = face("archivo", 500, ea="pretendard")
RG = face("archivo", 400, ea="pretendard")
LT = face("archivo", 300, ea="pretendard")

D = Deck(THEME)
D.prs.core_properties.title = "Altezza 울트라모던 키노트 — 제품·공간 런칭 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_LIGHT, L_DIV, L_BODY, L_POSTER = ("01 표지 · 15° 필드", "04 본문 · 라이트 갤러리", "03 간지 · 사선 필드",
                                              "02 본문 · 다크", "05 포스터 · 빈 화면")
D.keep_layouts({0: L_COVER, 1: L_LIGHT, 2: L_DIV, 5: L_BODY, 6: L_POSTER})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1800")

cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BG)
for n_, lo_ in D.layouts.items():
    bg(lo_, TXT if n_ == L_LIGHT else BG)

LIGHT_MAP = dict(bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2", accent1="accent1", accent2="accent2",
                 accent3="accent3", accent4="accent4", accent5="accent5", accent6="accent6",
                 hlink="hlink", folHlink="folHlink")


def light_map(el):
    cmo = el.find(qn("p:clrMapOvr"))
    if cmo is None:
        return
    for ch in list(cmo):
        cmo.remove(ch)
    o = etree.SubElement(cmo, qn("a:overrideClrMapping"))
    for k, v in LIGHT_MAP.items():
        o.set(k, v)


light_map(D.layouts[L_LIGHT]._element)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


for p in list(D.layouts[L_LIGHT].placeholders):
    if p.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        p._element.getparent().remove(p._element)

lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE)[0], ML, 2.35, 3.9, 1.95, 56, H8, TXT, spc=-1.5, ls=1.0,
                  prompt="두 줄 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE)[0], ML, 4.45, 3.3, 0.62, 14, RG, MUT, ls=1.3,
                  prompt="행사명 — 날짜")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.8, 8.8, 1.15, 32, H8, TXT, spc=-0.6, ls=1.04,
                  prompt="결론 한 문장 (최대 2줄)")
lo = D.layouts[L_LIGHT]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.8, 8.8, 1.15, 32, H8, BG, spc=-0.6, ls=1.04,
                  prompt="결론 한 문장 (최대 2줄)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 2.85, 5.6, 2.45, 72, H8, TXT, spc=-2.0, ls=1.0,
                  prompt="섹션 제목 두 줄")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 5.35, 4.9, 0.7, 14, RG, MUT, ls=1.35,
                  prompt="이 섹션이 다루는 것 1~2줄")

# 레이아웃 크롬: 브랜드 라벨 + 민트 15° 슬래시 + 쪽 번호
sc = D.scratch()
for lname, tc, lc in ((L_BODY, TXT, MUT), (L_LIGHT, BG, DL), (L_POSTER, TXT, MUT)):
    if lname != L_POSTER:
        D.move_to_layout(text(sc, 8.9, 6.85, 3.05, 0.2, P("OBLIQ — SLOPE COLLECTION 2027", S(LT, 9, lc, spc=1.3), a="r"),
                              wrap=False, check=False), lname)
    D.move_to_layout(line(sc, 12.07, 7.03, 12.07 + 0.19 * T15, 6.84, MINT, 1.25), lname)
    D.move_to_layout(D.field_box(sc.shapes, 12.2, 6.82, 0.55, 0.22, S(RG, 12, tc)), lname)


# ── 공용 헬퍼 ─────────────────────────────────────────────────────────
def lab(s, x, y, w, txt, size=12, c=MUT, a="l", f=None, h=None, spc=None):
    return text(s, x, y, w, h or size / 72 * 1.45, P(txt, S(f or LT, size, c, spc=size * 0.12 if spc is None else spc), a=a),
                wrap=False, check=False)


def kick(s, txt, c=MUT, y=0.5):
    return lab(s, ML, y, 8.6, txt, 12, c)


def title(s, txt, c=TXT, size=32, w=8.8, h=1.15):
    st = S(H8, size, c, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(txt, st, ls=1.04))
    _check_fit(P(txt, st, ls=1.04), w, h, label="title")


def foot(s, txt, c=MUT, w=8.1):
    return text(s, ML, 6.56, w, 0.46, P(txt, S(RG, 10, c), ls=1.15), anchor="b")


def num(s, x, y, w, h, n, unit, size, usize, c=TXT, uc=None, a="l", f=None, uf=None, spc=None, anchor="t"):
    runs = [(n, S(f or H8, size, c, spc=-size * 0.03 if spc is None else spc))]
    if unit:
        runs.append((unit, S(uf or MD, usize, uc or c)))
    return text(s, x, y, w, h, P(runs, a=a, ls=1.0), anchor=anchor, wrap=False, check=False)


def slant(s, x, y, w, h, fill=None, line=None, lw=0.75, alpha=None, lt=True, rt=True):
    o = h * T15
    pts = [(x, y + h), (x + o if lt else x, y), (x + w, y), (x + w - o if rt else x + w, y + h)]
    return poly(s, pts, fill=fill, line=line, lw=lw, alpha=alpha)


def gpoly(s, pts, grad, angle=90):
    sh = poly(s, pts, fill=BG)
    set_fill(sh, grad=grad, angle=angle)
    return sh


def slope_line(s, xb, yb, yt, c=MINT, w=1.5):
    return line(s, xb, yb, xb + (yb - yt) * T15, yt, c, w)


def field(s, x_top, side="r", y0=0.0, y1=H, grad=None, angle=135, sheen=True):
    """15° 사선으로 잘린 톤 필드. x_top = y0에서의 사선 x."""
    xb = x_top - (y1 - y0) * T15
    if side == "r":
        pts = [(x_top, y0), (W, y0), (W, y1), (xb, y1)]
    else:
        pts = [(0, y0), (x_top, y0), (xb, y1), (0, y1)]
    f = gpoly(s, pts, grad or [(0, SURF), (0.5, BG3), (1, BG)], angle)
    if sheen:
        sh = poly(s, pts, fill=MINT)
        set_fill(sh, grad=[(0, MINT, 0.09), (0.45, MINT, 0.0)] if side == "r" else [(0.55, MINT, 0.0), (1, MINT, 0.09)], angle=0)
    return xb


def angle_mark(s, cx, cy, r, ref=1.45, c_arc=MINT, c_ref=MUT, lab_c=MINT, horizontal=False, label=True, size=12):
    n = 14
    if not horizontal:
        line(s, cx, cy, cx, cy - r * ref, c_ref, 0.5, dash="sysdash")
        pts = [(cx + r * math.sin(math.radians(15 * i / n)), cy - r * math.cos(math.radians(15 * i / n))) for i in range(n + 1)]
        lx, ly = cx + r * math.sin(math.radians(15)) + 0.1, cy - r * math.cos(math.radians(15)) - 0.2
    else:
        line(s, cx, cy, cx + r * ref, cy, c_ref, 0.5, dash="sysdash")
        pts = [(cx + r * math.cos(math.radians(15 * i / n)), cy - r * math.sin(math.radians(15 * i / n))) for i in range(n + 1)]
        lx, ly = cx + r + 0.08, cy - 0.26
    poly(s, pts, line=c_arc, lw=0.75, closed=False)
    if label:
        lab(s, lx, ly, 0.6, "15°", size, lab_c, f=MD, spc=0.5)


def lfield(s, x0, x1, y0, y1, step, c=DL, w=0.4, alpha=None):
    """사각 영역 안에 클리핑된 15° 평행 헤어라인 필드."""
    xb = x0 - (y1 - y0) * T15
    while xb < x1:
        ya = max(y0, y1 - (x1 - xb) / T15)
        yb = min(y1, y1 - (x0 - xb) / T15)
        if ya < yb - 0.01:
            l_ = line(s, xb + (y1 - yb) * T15, yb, xb + (y1 - ya) * T15, ya, c, w)
            if alpha:
                line_alpha(l_, alpha)
        xb += step


def diamond(s, cx, cy, d, fill=None, line_=None, lw=0.75):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=fill, line=line_, lw=lw, shape="diamond")


def chev(s, cx, cy, c=DL, sz=0.13, w=1.5):
    poly(s, [(cx - sz * 0.55, cy - sz), (cx + sz * 0.55, cy), (cx - sz * 0.55, cy + sz)], line=c, lw=w, closed=False)


def to_front(sh):
    el = sh._element
    par = el.getparent()
    par.remove(el)
    par.append(el)


def light(s):
    light_map(s._element)


NOTES = {}

# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 15° 필드] 거대 '15°'와 민트 사선이 화면을 지배하는 포스터형 표지다. 제목 플레이스홀더에는 2줄 이내 한국어 제목, 부제에는 행사명·날짜만 넣는다. 거대 숫자는 브랜드의 핵심 수치(각도·연도·모델 번호)로 바꾸되 필드 안 오른쪽 정렬과 각도 표시는 유지한다.")
xb = field(s, 5.2, "r")
slope_line(s, xb - 0.3 * T15, H + 0.3, -0.3)
angle_mark(s, xb, H, 1.15)
st15 = S(H8, 290, TXT, spc=-9)
std = S(H8, 290, MINT, spc=0)
w15 = text_fit_w(P([("15", st15), ("°", std)]))
text(s, MR - w15 - 0.15, 0.35, w15 + 0.3, 4.9, P([("15", st15), ("°", std)], a="r", ls=1.0), wrap=False, check=False)
# 0–600mm 자 (정밀 헤어라인)
RX0 = 6.75
line(s, RX0, 7.22, RX0 + 6.0, 7.22, MUT, 0.5)
for i in range(61):
    x = RX0 + i * 0.1
    hh = 0.17 if i % 10 == 0 else (0.11 if i % 5 == 0 else 0.06)
    line(s, x, 7.22, x, 7.22 - hh, MUT if i % 10 else TXT, 0.5)
    if i % 10 == 0:
        lab(s, x - 0.3, 6.82, 0.6, str(i * 10) if i < 60 else "600 MM", 8, MUT, a="c", spc=0.6)
# 워드마크
line(s, ML + 0.02, 0.98, ML + 0.02 + 0.3 * T15, 0.68, MINT, 2.0)
text(s, ML + 0.2, 0.6, 2.5, 0.45, P("OBLIQ", S(H8, 20, TXT, spc=2.5)), wrap=False, check=False)
lab(s, ML, 1.62, 3.4, "COLLECTION 2027 — LAUNCH", 12, MUT)
fill_tf(s.shapes.title.text_frame, P("벽이 된\n가전", S(H8, 56, TXT, spc=-1.5), ls=1.0))
_check_fit(P("벽이 된\n가전", S(H8, 56, TXT), ls=1.0), 3.9, 1.95, label="cover title")
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE)[0]
fill_tf(sub.text_frame, P("SLOPE 컬렉션 런칭 — 2027.03.18\n다섯 오브제, 하나의 각도", S(RG, 14, MUT), ls=1.3))
for i, (k, v) in enumerate((("EVENT", "2027.03.18"), ("VENUE", "성수 하우스"), ("EDITION", "v1.0"))):
    x = ML + i * 1.08
    lab(s, x, 5.78, 1.0, k, 9, MUT)
    text(s, x, 5.98, 1.05, 0.26, P(v, S(SB, 11, TXT)), wrap=False, check=False)
    if i:
        slope_line(s, x - 0.14, 6.28, 5.78, DL, 0.5)

# ═════════════════════════ 02 목차 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 목차 원형. 행의 왼쪽 끝이 15° 민트 척추선을 따라 계단처럼 물러난다. 섹션이 늘면 행 높이 1.38in를 유지한 채 척추선 기울기로 x를 다시 계산하고, 오른쪽 열에는 쪽 범위와 발표 시간을 둔다.")
kick(s, "AGENDA — 32 MIN")
title(s, "세 개의 장, 하나의 각도")
XS, YS = 1.95, 2.3


def spine(y):
    return XS - (y - YS) * T15


line(s, spine(2.0), 2.0, spine(6.5), 6.5, MINT, 1.5)
rows = [("01", "COLLECTION", "다섯 개의 오브제", "Tower · Hob · Column · Care · Wall — 사양과 성능", "p.04—08", "8"),
        ("02", "SPACE", "벽이 된 주방", "벽면 모듈 4겹 구조 · 하루 시공 · 설치 공정", "p.10—13", "12"),
        ("03", "BUSINESS", "다섯 해, 5.8배", "매출 · 점유율 · 포지셔닝 · 2027 로드맵", "p.15—18", "12")]
for i, (no, en, ko, desc, pg, mins) in enumerate(rows):
    y = YS + i * 1.38
    rx = spine(y) + 0.22
    num(s, rx, y - 0.02, 1.6, 1.0, no, None, 60, 0, TXT)
    lab(s, rx + 1.75, y + 0.1, 3.0, en, 12, MUT)
    text(s, rx + 1.75, y + 0.36, 6.0, 0.52, P(ko, S(H8, 28, TXT, spc=-0.6)), wrap=False, check=False)
    text(s, rx + 1.75, y + 0.88, 6.2, 0.3, P(desc, S(RG, 14, MUT)), wrap=False, check=False)
    num(s, 10.4, y + 0.3, 2.35, 0.6, mins, " MIN", 28, 11, TXT, MUT, a="r", uf=LT)
    lab(s, 10.4, y + 0.88, 2.35, pg, 11, MUT, a="r")
    yl = y + 1.26
    line(s, spine(yl) + 0.08, yl, MR, yl, SURF, 0.5)

# ═════════════════════════ 간지 공통 ═════════════════════════
def div_texts(s, no, en, ttl, body, tx=ML, ty=2.85, tw=5.6, by=None, bw=4.9, sec_y=None, bc=MUT, size=72, sec=None):
    t = s.shapes.title
    t.left, t.top, t.width = E(tx), E(ty), E(tw)
    fill_tf(t.text_frame, P(ttl, S(H8, size, TXT, spc=-2.0), ls=1.0))
    _check_fit(P(ttl, S(H8, size, TXT), ls=1.0), tw, 2.45, label="div title")
    b = _ph(s, PP_PLACEHOLDER.BODY)[0]
    b.left, b.top, b.width = E(tx), E(by if by is not None else ty + 2.5), E(bw)
    fill_tf(b.text_frame, P(body, S(RG, 14, bc), ls=1.35))
    _check_fit(P(body, S(RG, 14, bc), ls=1.35), bw, 0.7, label="div body")
    to_front(t)
    to_front(b)
    sy = sec_y if sec_y is not None else ty - 0.42
    text(s, tx, sy, 5.0, 0.25, P(sec or [(f"SECTION {no}", S(MD, 12, MINT, spc=1.44)), (f"  —  {en}", S(LT, 12, MUT, spc=1.44))]),
         wrap=False, check=False)


# ═════════════════════════ 03 간지 01 ═════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 사선 필드] 섹션 시작 원형 A. 오른쪽 15° 톤 필드 안에 거대 섹션 번호를 민트 셰이드로 깔고, 화면 밖으로 잘라 낸다. 제목 2줄·본문 2줄을 넘기지 않으며, 번호만 바꿔 다른 섹션에도 쓴다.")
xb = field(s, 8.6, "r")
lfield(s, xb, W, 0, H, 0.16, DL, 0.4, 0.35)
num(s, 7.2, 1.75, 6.5, 6.7, "01", None, 400, 0, MINT_SH, spc=-14)
slope_line(s, xb - 0.3 * T15, H + 0.3, -0.3)
angle_mark(s, xb, H, 1.1)
div_texts(s, "01", "COLLECTION", "다섯 개의\n오브제", "Tower · Hob · Column · Care · Wall\n다섯 제품이 같은 15° 사선을 공유한다.")
lab(s, ML, 6.8, 2.0, "P.04 — 08", 11, MUT)

# ═════════════════════════ 04 라인업 (라이트) ═════════════════════════
s = D.slide(L_LIGHT, notes="[04 본문 · 라이트 갤러리] 제품 라인업 입면도. 실제 치수(1:600)로 오브제를 바닥선 위에 세우고 왼쪽에 높이 치수선을 단다. 제품을 바꾸면 폭·높이를 mm×1/600in로 다시 계산하고, 각 오브제의 민트 15° 슬릿은 하나만 둔다.")
light(s)
kick(s, "01 COLLECTION — LINEUP", DL)
title(s, "다섯 오브제는 같은 15° 사선 하나를 공유한다", BG)
FL, K = 6.0, 1 / 520
line(s, ML, FL, MR, FL, BG, 0.75)
for i in range(74):
    x = 0.9 + i * 100 * K
    if x > MR:
        break
    line(s, x, FL, x, FL + (0.12 if i % 6 == 0 else 0.05), DL if i % 6 else BG, 0.5)
OBJG = [(0, SURF_L), (0.38, SURF), (1, BG)]


def dim(s, x, top, label):
    line(s, x, FL, x, top, DL, 0.5)
    for yy in (FL, top):
        line(s, x - 0.05, yy, x + 0.05, yy, DL, 0.5)
    text(s, x - 0.55, (FL + top) / 2 - 0.11, 0.9, 0.22, P(label, S(LT, 9, DL, spc=0.6), a="c"), rot=270, wrap=False, check=False)


def tall(s, x, w, hmm, slope=True):
    h = hmm * K
    top = FL - h
    pts = [(x, FL), (x, top), (x + w, top + (w * T15 if slope else 0)), (x + w, FL)]
    gpoly(s, pts, OBJG, 0)
    return top


specs = []
# Tower
x = 0.98
top = tall(s, x, 300 * K, 1500)
lfield_y = None
for j in range(9):   # 흡입 그릴(정밀 수평 헤어라인)
    yy = FL - 0.35 - j * 0.09
    line(s, x + 0.08, yy, x + 300 * K - 0.08, yy, SURF_L, 0.5)
slope_line(s, x + 0.12, FL - 1.3, FL - 2.05)
dim(s, x - 0.16, top, "1,500")
specs.append((x, "SLOPE Tower", "공기정화 · 300×1,500×300"))
# Hob on base
x = 2.68
bh = 850 * K
HW = 900 * K
gpoly(s, [(x, FL), (x, FL - bh), (x + HW, FL - bh), (x + HW, FL)], OBJG, 0)
box(s, x - 0.02, FL - bh - 0.05, HW + 0.04, 0.05, fill=BG)
py = FL - bh - 1.0
slant(s, x, py, HW, 0.5, fill=GRY_LL, line=BG, lw=0.75)
for k_, (u, v) in enumerate(((0.45, 0.14), (1.1, 0.14), (0.4, 0.35), (1.05, 0.35))):
    diamond(s, x + u + (0.5 - v) * T15, py + v, 0.22, line_=MINT_DK if k_ == 1 else DL, lw=0.75 if k_ else 1.25)
line(s, x + HW / 2, py + 0.5, x + HW / 2, FL - bh - 0.06, DL, 0.5, dash="sysdash")
lab(s, x + HW + 0.05, py + 0.12, 1.0, "TOP VIEW", 8, DL)
specs.append((x, "SLOPE Hob", "인덕션 · 900×48×520"))
# Column
x = 5.45
CWW = 600 * K
top = tall(s, x, CWW, 2130)
line(s, x, FL - 1.65, x + CWW, FL - 1.65, BG, 0.75)
slope_line(s, x + 0.16, top + 1.45, top + 0.6)
dim(s, x - 0.16, top, "2,130")
specs.append((x, "SLOPE Column", "냉장 칼럼 · 600×2,130×600"))
# Care
x = 7.9
top = tall(s, x, CWW, 2130)
slope_line(s, x + 0.55, FL - 0.4, FL - 2.0)
dim(s, x - 0.16, top, "2,130")
specs.append((x, "SLOPE Care", "의류관리 · 600×2,130×600"))
# Wall
x = 10.3
MW = 600 * K
top = tall(s, x, 2 * MW, 2400, slope=False)
line(s, x + MW, FL, x + MW, top, SURF_L, 0.75)
for j in (1, 2, 3):
    line(s, x, FL - j * MW, x + 2 * MW, FL - j * MW, SURF_L, 0.5)
slope_line(s, x + 0.28, FL - 0.35, FL - 3.6)
dim(s, x - 0.16, top, "2,400")
specs.append((x, "SLOPE Wall", "벽면 모듈 · 600 그리드"))
for x, nm, sp in specs:
    text(s, x, 6.12, 2.3, 0.26, P(nm, S(SB, 14, BG)), wrap=False, check=False)
    text(s, x, 6.38, 2.3, 0.22, P(sp, S(RG, 10, DL)), wrap=False, check=False)

# ═════════════════════════ 05 큰 숫자 0mm ═════════════════════════
s = D.slide(L_POSTER, notes="[05 포스터 · 빈 화면] 쇼피스 큰 숫자 원형. 400pt 숫자 하나와 작은 단위·평면도로 주장 하나를 증명한다. 숫자는 한 자리~두 자리만 쓰고, 오른쪽 도면의 치수선은 실제 비례(0.004in/mm)를 지킨다.")
num(s, 0.25, 0.15, 5.6, 6.9, "0", "mm", 400, 60, TXT, MUT, uf=MD)
X5 = 5.9
lab(s, X5, 0.75, 6.0, "01 COLLECTION — FLUSH", 12, MUT)
text(s, X5, 1.08, 6.85, 1.15, P("벽에서 1mm도\n튀어나오지 않는다", S(H8, 32, TXT, spc=-0.6), ls=1.04))
text(s, X5, 2.32, 5.4, 0.62, P("빌트인 네 제품의 깊이를 600mm 하나로 맞췄다. 문을 닫으면 가전과 벽 사이의 단차가 사라진다.", S(RG, 14, MUT), ls=1.35))
# 평면도
PX0, PX1, BK, FC = 6.0, MR, 3.65, 6.05            # 구조벽 뒷면 y, 전면(face) y
CX0, CX1 = 8.45, 10.85                             # 600mm 캐비티
lab(s, PX0, 3.12, 4.0, "PLAN — UNIT MM", 9, MUT)
box(s, PX0, BK - 0.22, PX1 - PX0, 0.22, fill=SURF)
lfield(s, PX0, CX0, BK, FC, 0.12, DL, 0.5, 0.7)
lfield(s, CX1, PX1, BK, FC, 0.12, DL, 0.5, 0.7)
gpoly(s, [(CX0 + 0.02, BK + 0.02), (CX1 - 0.02, BK + 0.02), (CX1 - 0.02, FC), (CX0 + 0.02, FC)], [(0, SURF_L), (1, BG3)], 90)
line(s, PX0, FC, PX1, FC, TXT, 0.75)
box(s, CX0 + 0.12, BK + 0.06, CX1 - CX0 - 0.24, FC + 0.34 - BK - 0.06, line=MUT, lw=0.75, dash="dash")
line(s, CX0, FC, CX1, FC, MINT, 2.0)
text(s, CX0 + 0.12, FC + 0.4, 2.6, 0.22, P("기존 빌트인 — 85mm 돌출", S(RG, 10, MUT)), wrap=False, check=False)
# 600 치수
DX = 11.3
box(s, DX - 0.32, (BK + FC) / 2 - 0.13, 0.64, 0.26, fill=BG)
line(s, DX, BK, DX, (BK + FC) / 2 - 0.15, MUT, 0.5)
line(s, DX, (BK + FC) / 2 + 0.15, DX, FC, MUT, 0.5)
for yy in (BK, FC):
    line(s, DX - 0.06, yy, DX + 0.06, yy, MUT, 0.5)
text(s, DX - 0.32, (BK + FC) / 2 - 0.11, 0.64, 0.22, P("600", S(MD, 11, TXT), a="c"), wrap=False, check=False)
lab(s, CX1 + 0.12, FC + 0.08, 1.6, "FACE  0", 10, MINT, f=MD)
lab(s, 11.6, FC + 0.4, 1.15, "ROOM SIDE", 9, MUT, a="r")
text(s, CX0 + 0.25, BK + 0.9, 2.0, 0.5, P([("SLOPE Column", S(SB, 12, TXT))]), wrap=False, check=False)
text(s, CX0 + 0.25, BK + 1.15, 2.0, 0.3, P("600 × 600 · 상면도", S(RG, 10, MUT)), wrap=False, check=False)
foot(s, "주: SLOPE Hob·Column·Care·Wall 기준. 기존 빌트인은 국내 판매 상위 냉장고 평균 깊이 685mm(가상 조사). 출처: OBLIQ 상품기획팀(가상), 2027.02", w=12.0)

# ═════════════════════════ 06 라인 차트 + 모듈 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 차트 + 사선 모듈 원형(dense). 왼쪽 8열 네이티브 라인 차트, 오른쪽 4열에 사선 클립 패널 2개와 민트 엣지 콜아웃 1개를 맞물린다. 데이터는 chart.replace_data로 바꾸고, 기준선·마커·끝 라벨 도형은 bar_geom 좌표로 다시 옮긴다.")
kick(s, "01 COLLECTION — SLOPE TOWER")
title(s, "SLOPE Tower는 20분 안에 '좋음' 구간에 들어간다")
mins = ["0", "5", "10", "15", "20", "25", "30분"]
t2 = [150, 108, 76, 52, 35, 23, 15]
sl = [150, 82, 41, 19, 9, 5, 4]
CX, CY, CWd, CHt = ML, 2.05, 7.75, 4.4
PL = (0.075, 0.03, 0.78, 0.85)
cd = CategoryChartData(); cd.categories = mins
cd.add_series("이전 세대 T2", t2, number_format="0")
cd.add_series("SLOPE Tower", sl, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CHt), cd).chart
chart_base(ch, 11, MUT, face=RG, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 11, line=None, visible=True, face=RG)
va.maximum_scale, va.minimum_scale, va.major_unit = 160, 0, 50
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(SURF2)
va.major_gridlines.format.line.width = Pt(0.5)
va.tick_labels.number_format = "0"; va.tick_labels.number_format_is_linked = False
axis_style(ch.category_axis, MUT, 11, line=MUT, face=RG)
cb = ch._chartSpace.find(".//" + qn("c:valAx") + "/" + qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
for sr, col, wd in zip(ch.plots[0].series, (DL, MINT), (1.5, 2.25)):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wd)
pt = ch.plots[0].series[1].points[4]
pt.marker.style = XL_MARKER_STYLE.CIRCLE; pt.marker.size = 8
pt.marker.format.fill.solid(); pt.marker.format.fill.fore_color.rgb = rgb(MINT)
pt.marker.format.line.color.rgb = rgb(MINT)
chart_fonts(ch, ea="Pretendard", latin="Archivo")
cc, _, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CHt, PL, 7, 0, 160)
line(s, PX, vy(15), PX + PW, vy(15), MUT, 0.75, dash="dash")
lab(s, PX + 0.08, vy(15) - 0.24, 2.4, "'좋음' 기준 15µg/m³", 10, MUT, f=RG, spc=0.3)
line(s, cc(4), vy(9) - 0.1, cc(4), 3.05, MINT, 0.75, dash="sysdash")
text(s, cc(4) - 0.05, 2.45, 2.6, 0.3, P("20분 — 9µg/m³", S(SB, 14, MINT)), wrap=False, check=False)
text(s, cc(4) - 0.05, 2.74, 2.6, 0.26, P("이전 세대 T2는 30분 걸린다", S(RG, 11, MUT)), wrap=False, check=False)
text(s, cc(6) + 0.12, vy(15) - 0.34, 1.4, 0.22, P("T2  15", S(MD, 11, MUT)), wrap=False, check=False)
text(s, cc(6) + 0.12, vy(4) - 0.06, 1.4, 0.22, P("SLOPE  4", S(SB, 11, MINT)), wrap=False, check=False)
lab(s, CX, CY - 0.02, 3.0, "PM2.5 · µg/m³", 9, MUT)
# 오른쪽 사선 모듈
MX = 8.75
slant(s, MX, 2.05, MR - MX, 1.75, fill=SURF2, rt=False)
text(s, MX + 0.6, 2.2, 3.2, 0.25, P("'좋음' 진입 시간 · 33m² 챔버", S(RG, 12, MUT)), wrap=False, check=False)
num(s, MX + 0.45, 2.42, 3.2, 1.0, "20", "분", 60, 20, TXT)
text(s, MX + 0.3, 3.38, 3.4, 0.3, P("−10분  이전 세대 T2 대비", S(SB, 14, MINT)), wrap=False, check=False)
slant(s, MX, 3.98, MR - MX, 1.55, fill=SURF2, rt=False)
text(s, MX + 0.55, 4.12, 3.2, 0.25, P("청정 면적 · 터보 모드", S(RG, 12, MUT)), wrap=False, check=False)
num(s, MX + 0.4, 4.33, 3.2, 1.0, "99", "m²", 60, 20, TXT)
text(s, MX + 0.22, 5.12, 3.4, 0.3, P("+50%  T2 66m² 대비", S(SB, 14, TXT)), wrap=False, check=False)
slope_line(s, MX + 0.02, 6.5, 5.72)
text(s, MX + 0.42, 5.74, MR - MX - 0.45, 0.72, P("필터 면적을 1.8배로 넓히고 흡입구를 15° 사선 슬릿으로 바꿨다.", S(SB, 14, TXT), ls=1.3))
foot(s, "주: 33m² 시험 챔버, 초기 농도 150µg/m³, 터보 모드. 출처: OBLIQ 공기연구소 내부 시험(가상), 2027.01")

# ═════════════════════════ 07 큰 숫자 19dB (라이트) ═════════════════════════
s = D.slide(L_LIGHT, notes="[04 본문 · 라이트 갤러리] 쇼피스 '숫자 + 눈금자' 원형. 거대 숫자의 왼쪽 끝이 아래 눈금자의 해당 값 위치에 정확히 맞물린다. 값을 바꾸면 x = 0.583 + 값 × (12.167/60)으로 숫자와 민트 연결선을 함께 옮긴다.")
light(s)
kick(s, "01 COLLECTION — SLOPE TOWER", DL)
title(s, "잠든 방에서 가장 조용한 물건", BG)
RY, RK = 5.72, CW / 60
xr = lambda v: ML + v * RK
x19 = xr(19)
num(s, x19 - 0.102 * 400 / 72, 0.17, 8.2, 5.4, "19", "dB", 400, 60, BG, DL, spc=-14)
line(s, x19, 5.5, x19, RY, MINT, 1.5)
text(s, ML, 2.3, 3.5, 1.4, P("수면 모드 소음 19dB. 속삭임(30dB)보다 11dB 낮고, 이전 세대 T2(26dB)보다 7dB 낮다.", S(RG, 14, INK2), ls=1.4))
num(s, ML, 3.85, 3.3, 0.7, "−7", "dB", 32, 14, MINT_DK)
text(s, ML, 4.4, 3.3, 0.25, P("이전 세대 T2 대비 · 1m 거리", S(RG, 11, DL)), wrap=False, check=False)
line(s, ML, RY, MR, RY, BG, 0.75)
for v in range(61):
    hh = 0.2 if v % 10 == 0 else (0.11 if v % 5 == 0 else 0.055)
    line(s, xr(v), RY, xr(v), RY - hh, BG if v % 10 == 0 else DL, 0.5)
    if v % 10 == 0:
        lab(s, xr(v) - 0.3, RY + 0.05, 0.6, str(v), 9, DL, a="c", spc=0.5)
diamond(s, x19, RY, 0.16, fill=MINT)
marks = [(26, "이전 세대 T2", 1), (30, "속삭임", 0), (40, "도서관", 1), (50, "조용한 사무실", 0)]
for v, nm, row in marks:
    yy = RY + 0.3 + row * 0.25
    line(s, xr(v), RY - 0.28, xr(v), RY, BG, 1.0)
    text(s, xr(v) - 0.05, yy, 1.6, 0.22, P([(f"{v}  ", S(SB, 11, BG)), (nm, S(RG, 11, INK2))]), wrap=False, check=False)
text(s, x19 + 0.08, RY + 0.3, 2.0, 0.22, P("19  SLOPE Tower 수면", S(SB, 11, MINT_DK)), wrap=False, check=False)
foot(s, "주: dB(A), 1m 거리, 수면 모드. 비교값은 일반 생활 소음 참고치. 출처: OBLIQ 음향실(가상), 2027.01", DL)

# ═════════════════════════ 08 사양표 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 네이티브 사양표 원형. 첫 열에 제품 실루엣 글리프(도형)를 두고, 숫자 열은 20pt 800 우측 정렬, 강조 셀은 민트 하나만 쓴다. 행을 추가하면 행 높이 0.68in와 0.5pt 패널 헤어라인을 유지한다.")
kick(s, "01 COLLECTION — SPEC")
title(s, "빌트인 네 제품은 깊이 600mm 하나에 맞춰 설계했다")
cw_ = [2.45, 1.75, 2.15, 2.0, 1.2, 1.4, 1.217]
rh_ = [0.42] + [0.68] * 5
TY = 2.12
tb = Table(s, ML, TY, cw_, rh_)
hdr = ["PRODUCT", "유형", "치수 W×H×D · mm", "핵심 성능", "최저 소음 · dB", "출고가 · 만 원", "출고"]
for c, hname in enumerate(hdr):
    tb.cell(0, c, P(hname, S(LT, 10, MUT, spc=0.8), a="r" if c in (4, 5, 6) else "l"), anchor="b", mb=0.06)
rows = [("SLOPE Tower", "공기정화 타워", "300 × 1,500 × 300", "청정 면적 99m²", "19", "289", "2027.04"),
        ("SLOPE Hob", "빌트인 인덕션", "900 × 48 × 520", "4구 · 최대 7.4kW", "38", "412", "2027.04"),
        ("SLOPE Column", "빌트인 냉장 칼럼", "600 × 2,130 × 600", "용량 402L", "34", "1,180", "2027.05"),
        ("SLOPE Care", "의류관리 캐비닛", "600 × 2,130 × 600", "5벌 · 39분 코스", "36", "960", "2027.06"),
        ("SLOPE Wall", "벽면 모듈 시스템", "600 × 2,400 × 600", "모듈 12종", "—", "85", "2027.06")]
for r, row in enumerate(rows, start=1):
    tb.cell(r, 0, P(row[0], S(SB, 17, TXT)), ml=0.62)
    tb.cell(r, 1, P(row[1], S(RG, 14, MUT)))
    tb.cell(r, 2, P(row[2], S(RG, 14, TXT)))
    tb.cell(r, 3, P(row[3], S(RG, 14, TXT)))
    tb.cell(r, 4, P(row[4], S(H8, 20, MINT if r == 1 else TXT), a="r"))
    pr = [(row[5], S(H8, 20, TXT))] + ([(" /모듈", S(RG, 11, MUT))] if r == 5 else [])
    tb.cell(r, 5, P(pr, a="r"))
    tb.cell(r, 6, P(row[6], S(RG, 14, MUT), a="r"))
    tb.hline(r, SURF, 0.5)
tb.hline(0, TXT, 0.75)
tb.finalize()
for r in range(1, 6):
    x, y, w, h = tb.cell_xy(r, 0)
    gx, gb = x + 0.1, y + h / 2 + 0.22
    if r == 1:
        poly(s, [(gx + 0.12, gb), (gx + 0.12, gb - 0.44), (gx + 0.3, gb - 0.44 + 0.18 * T15), (gx + 0.3, gb)], fill=MUT)
    elif r == 2:
        box(s, gx, gb - 0.3, 0.42, 0.3, fill=DL)
        box(s, gx, gb - 0.34, 0.42, 0.04, fill=TXT)
    elif r in (3, 4):
        poly(s, [(gx + 0.06, gb), (gx + 0.06, gb - 0.44), (gx + 0.32, gb - 0.44 + 0.26 * T15), (gx + 0.32, gb)], fill=MUT)
        slope_line(s, gx + 0.13 if r == 3 else gx + 0.2, gb - 0.08, gb - 0.3, BG, 1.0)
    else:
        box(s, gx, gb - 0.44, 0.42, 0.44, line=MUT, lw=0.75)
        line(s, gx + 0.21, gb - 0.44, gx + 0.21, gb, MUT, 0.5)
        line(s, gx, gb - 0.22, gx + 0.42, gb - 0.22, MUT, 0.5)
text(s, ML, 6.1, 9.0, 0.3, P("빌트인 4종(Hob · Column · Care · Wall)은 깊이 600mm · 폭 600mm 모듈을 공유한다. Tower는 독립형이다.", S(RG, 12, MUT)), wrap=False, check=False)
foot(s, "주: 출고가는 부가세 포함 권장 소비자가, 설치비 별도. Wall은 모듈 1개 기준. 출처: OBLIQ 상품기획팀(가상), 2027.03")

# ═════════════════════════ 09 간지 02 (색면) ═════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 사선 필드] 섹션 시작 원형 B(색면). 패널색 바탕을 수평에서 15° 올라가는 사선이 가르고, 아래 다크 필드에 거대 번호를 잘라 넣는다. 색면 장은 덱에서 한 번만 써 리듬을 만든다.")
bg(s, SURF)
YL = 6.55
YR = YL - W * T15
gpoly(s, [(0, YL), (W, YR), (W, H), (0, H)], [(0, BG2), (1, BG)], 90)
y_ = YL + 0.17
while y_ < YL + 4.2:
    l_ = line(s, 0, y_, W, y_ - W * T15, DL, 0.4)
    line_alpha(l_, 0.4)
    y_ += 0.17
num(s, 8.0, 3.35, 6.0, 6.7, "02", None, 400, 0, TXT, spc=-14)
line(s, -0.3, YL + 0.3 * T15, W + 0.3, YR - 0.3 * T15, MINT, 1.5)
angle_mark(s, 1.0, YL - 1.0 * T15, 1.25, ref=1.5, horizontal=True)
div_texts(s, "02", "SPACE", "벽이 된\n주방", "SLOPE Wall — 공간을 600mm 모듈로 만든다.\n공장에서 4겹으로 짓고 현장에서 하루에 세운다.",
          ty=1.45, tw=7.5, by=3.95, bw=5.6, sec_y=1.0, bc=GRY_L)
lab(s, ML, 4.8, 2.0, "P.10 — 13", 11, GRY_L)

# ═════════════════════════ 10 분해도 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 분해 축측도 원형(계층 다이어그램). 15°로 물러나는 평면 4장을 좌→우로 세워 층 구조를 보여 준다. 층 내용은 평면 좌표 pm(u,v)로 그리며, 층 수를 바꾸면 간격 2.05in를 유지하고 오른쪽 범례 행을 함께 늘린다.")
kick(s, "02 SPACE — STRUCTURE")
title(s, "벽 한 면을 네 겹으로 나눠 공장에서 짓는다")
PW_, PH_ = 1.75, 3.5
Y0 = 3.0


def pm(x0, u, v):
    return (x0 + u, Y0 + v - u * T15)


def ppoly(x0, u0, v0, u1, v1, **kw):
    return [pm(x0, u0, v0), pm(x0, u1, v0), pm(x0, u1, v1), pm(x0, u0, v1)]


X0s = [0.9 + i * 2.05 for i in range(4)]
for i in range(3):
    for v in (0, PH_):
        line(s, X0s[i], Y0 + v, X0s[i + 1], Y0 + v, DL, 0.5, dash="dash")
# 01 FRAME
x0 = X0s[0]
poly(s, ppoly(x0, 0, 0, PW_, PH_), fill=BG3, line=MUT, lw=0.75, alpha=0.6)
poly(s, [pm(x0, PW_ / 2, 0), pm(x0, PW_ / 2, PH_)], line=DL, lw=0.75, closed=False)
for j in (1, 2, 3):
    poly(s, [pm(x0, 0, PH_ * j / 4), pm(x0, PW_, PH_ * j / 4)], line=DL, lw=0.5, closed=False)
for u, v in ((0.12, 0.12), (PW_ - 0.12, 0.12), (0.12, PH_ - 0.12), (PW_ - 0.12, PH_ - 0.12)):
    cxy = pm(x0, u, v)
    diamond(s, cxy[0], cxy[1], 0.08, fill=MUT)
# 02 SERVICES
x0 = X0s[1]
poly(s, ppoly(x0, 0, 0, PW_, PH_), fill=BG3, line=MUT, lw=0.75, alpha=0.8)
poly(s, [pm(x0, 0.25, 0.15), pm(x0, 0.25, PH_ - 0.15)], line=MUT, lw=1.0, closed=False)
for v in (PH_ * 0.62, PH_ * 0.86):
    poly(s, [pm(x0, 0.25, v), pm(x0, PW_ - 0.15, v)], line=MUT, lw=1.0, closed=False)
for u, v in ((0.25, PH_ * 0.62), (0.25, PH_ * 0.86), (PW_ - 0.35, PH_ * 0.62), (1.0, PH_ * 0.86)):
    poly(s, ppoly(x0, u - 0.06, v - 0.06, u + 0.06, v + 0.06), fill=TXT)
# 03 MODULES
x0 = X0s[2]
poly(s, ppoly(x0, 0, 0, PW_, PH_), fill=BG2, line=MUT, lw=0.75)
mg = [(0, SURF_L), (1, SURF2)]
gpoly(s, ppoly(x0, 0.06, 0.06, PW_ / 2 - 0.03, PH_ - 0.06), mg, 90)
gpoly(s, ppoly(x0, PW_ / 2 + 0.03, 0.06, PW_ - 0.06, PH_ * 0.52), mg, 90)
gpoly(s, ppoly(x0, PW_ / 2 + 0.03, PH_ * 0.52 + 0.06, PW_ - 0.06, PH_ - 0.06), mg, 90)
poly(s, ppoly(x0, PW_ / 2 + 0.03, PH_ * 0.52 + 0.06, PW_ - 0.06, PH_ * 0.52 + 0.1), fill=TXT)
# 04 PANEL
x0 = X0s[3]
gpoly(s, ppoly(x0, 0, 0, PW_, PH_), [(0, SURF_L), (1, BG3)], 0)
poly(s, ppoly(x0, 0, 0, PW_, PH_), line=MUT, lw=0.75)
poly(s, [pm(x0, PW_ / 2, 0), pm(x0, PW_ / 2, PH_)], line=BG, lw=0.75, closed=False)
sx, sy = pm(x0, 0.32, PH_ * 0.86)
line(s, sx, sy, sx + 2.0 * T15, sy - 2.0, MINT, 1.5)
for i, (no, en) in enumerate((("01", "FRAME"), ("02", "SERVICES"), ("03", "MODULES"), ("04", "PANEL"))):
    num(s, X0s[i], 2.1, 0.8, 0.45, no, None, 20, 0, MINT if i == 3 else TXT)
    lab(s, X0s[i] + 0.48, 2.2, 1.3, en, 10, MUT)
LX = 9.55
legend = [("01", "구조 프레임", "알루미늄 600mm 그리드, 앵커 8점"),
          ("02", "설비 레이어", "전기 · 급배수 프리배관, 커넥터 결합"),
          ("03", "가전 모듈", "Column · Care · Hob을 끼워 넣는다"),
          ("04", "전면 패널", "무광 세라믹, 15° 슬릿 하나")]
for i, (no, nm, ds) in enumerate(legend):
    y = 2.12 + i * 0.8
    lab(s, LX, y + 0.03, 0.4, no, 11, MINT if i == 3 else MUT, f=MD)
    text(s, LX + 0.42, y, 2.8, 0.28, P(nm, S(SB, 14, TXT)), wrap=False, check=False)
    text(s, LX + 0.42, y + 0.3, 2.8, 0.24, P(ds, S(RG, 11, MUT)), wrap=False, check=False)
    line(s, LX, y + 0.68, MR, y + 0.68, SURF, 0.5)
num(s, LX, 5.4, 3.2, 1.0, "92", "%", 60, 20, TXT)
text(s, LX, 6.28, 3.2, 0.25, P("공장 사전 조립률 · 현장 작업 8시간", S(RG, 12, MUT)), wrap=False, check=False)
foot(s, "주: 폭 1,200mm(2모듈) × 높이 2,400mm 벽면 기준 분해도. 출처: OBLIQ 공간설계팀(가상)", w=8.2)

# ═════════════════════════ 11 사선 분할 비교 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 사선 분할 비교 원형. 15° 민트 분할선의 x를 행마다 계산해 좌측 값은 선 왼쪽에 우측 정렬, 우측 값은 선 오른쪽에 좌측 정렬로 맞물린다. 행을 바꾸면 sx(y) = 7.45 − (y − 2.05) × tan15°를 다시 적용한다.")
kick(s, "02 SPACE — BEFORE / AFTER")
title(s, "같은 주방이 현장 14일 공정에서 하루 시공으로 바뀐다")
sxy = lambda y: 7.45 - (y - 2.05) * T15
gpoly(s, [(sxy(2.05), 2.05), (MR, 2.05), (MR, 6.45), (sxy(6.45), 6.45)], [(0, SURF), (0.7, BG3), (1, BG3)], 90)
line(s, sxy(1.95), 1.95, sxy(6.55), 6.55, MINT, 1.5)
lab(s, ML, 2.25, 3.0, "BEFORE", 10, MUT)
text(s, ML, 2.45, 5.0, 0.35, P("단품 가전 + 현장 목공", S(SB, 17, MUT)), wrap=False, check=False)
lab(s, sxy(2.3) + 0.45, 2.25, 3.0, "AFTER — SLOPE WALL", 10, MINT)
text(s, sxy(2.45) + 0.45, 2.45, 4.0, 0.35, P("공장 프리컷 모듈", S(SB, 17, TXT)), wrap=False, check=False)
cmp_rows = [("현장 공정 기간", "14일", "1일", "−13일"), ("벽면 돌출", "85mm", "0mm", "−85mm"),
            ("현장 타공", "23곳", "4곳", "−83%"), ("시공 폐기물", "1.2t", "0.3t", "−75%")]
for i, (nm, a_, b_, d_) in enumerate(cmp_rows):
    yc = 3.35 + i * 0.75
    text(s, ML, yc - 0.14, 2.6, 0.3, P(nm, S(RG, 14, MUT)), wrap=False, check=False)
    text(s, 3.0, yc - 0.3, sxy(yc) - 0.35 - 3.0, 0.6, P(a_, S(H8, 28, MUT, spc=-0.6), a="r"), wrap=False, check=False)
    text(s, sxy(yc) + 0.4, yc - 0.3, 2.0, 0.6, P(b_, S(H8, 28, MINT if i == 0 else TXT, spc=-0.6)), wrap=False, check=False)
    text(s, sxy(yc) + 2.35, yc - 0.1, 1.6, 0.26, P(d_, S(MD, 12, MUT)), wrap=False, check=False)
    yl = yc + 0.37
    line(s, ML, yl, sxy(yl) - 0.12, yl, SURF, 0.5)
    line(s, sxy(yl) + 0.12, yl, MR - 0.2, yl, SURF_L, 0.5)
text(s, sxy(6.1) + 0.45, 6.0, 5.4, 0.3, P("현장에서 소음과 분진이 생기는 날은 하루다.", S(SB, 14, TXT)), wrap=False, check=False)
foot(s, "주: 84m² 아파트 주방 벽면 1면(폭 3,600mm) 기준. 출처: OBLIQ 시공팀 2026 시범 시공 12건 평균(가상)", w=5.2)

# ═════════════════════════ 12 프로세스 (라이트) ═════════════════════════
s = D.slide(L_LIGHT, notes="[04 본문 · 라이트 갤러리] 프로세스 + 일정 눈금자 원형. 위는 15° 평행사변형 노드 4개와 각진 셰브론, 아래는 하루 단위 눈금자다. 현재·핵심 단계 하나만 다크 채움 + 민트 엣지로 두고, 일수를 바꾸면 눈금자 막대 x를 D값으로 다시 계산한다.")
light(s)
kick(s, "02 SPACE — INSTALL", DL)
title(s, "주문에서 입주까지 21일, 현장에 머무는 시간은 8시간", BG)
NW, NG, NY, NH = 2.72, 0.43, 2.3, 0.95
steps = [("STEP 01 — D−21", "3D 실측", "현장을 3D 스캔해 벽면 오차를 ±2mm로 기록한다.", "스캔 2시간"),
         ("STEP 02 — D−14", "모듈 설계", "600mm 모듈 배치와 설비 위치를 고객이 승인한다.", "도면 승인 1회"),
         ("STEP 03 — D−7", "공장 프리컷", "패널 재단, 설비 프리배관, 가전 결합까지 공장에서 끝낸다.", "사전 조립률 92%"),
         ("STEP 04 — D-DAY", "하루 시공", "2인 1조가 프레임, 모듈, 패널 순서로 조립한다.", "현장 8시간")]
for i, (code, nm, ds, mt) in enumerate(steps):
    x = ML + i * (NW + NG)
    last = i == 3
    slant(s, x, NY, NW, NH, fill=BG if last else GRY_LL)
    if last:
        slope_line(s, x - 0.02, NY + NH + 0.12, NY - 0.12)
    lab(s, x + 0.36, NY + 0.14, NW - 0.6, code, 10, MINT if last else DL)
    text(s, x + 0.3, NY + 0.42, NW - 0.6, 0.36, P(nm, S(SB, 17, TXT if last else BG)), wrap=False, check=False)
    text(s, x, NY + 1.15, NW - 0.15, 0.62, P(ds, S(RG, 12, INK2), ls=1.3))
    text(s, x, NY + 1.85, NW, 0.28, P(mt, S(SB, 14, MINT_DK if last else BG)), wrap=False, check=False)
    if i < 3:
        chev(s, x + NW - NH * T15 / 2 + NG / 2, NY + NH / 2, DL)
RY2 = 5.85
DX0, DX1 = 0.75, 12.3
dx = lambda d: DX0 + (d + 21) / 21 * (DX1 - DX0)
lab(s, ML, 4.72, 3.0, "DAY SCALE — D−21 TO D-DAY", 9, DL)
line(s, ML, RY2, MR, RY2, BG, 0.75)
for d in range(-21, 1):
    big = d in (-21, -14, -7, 0)
    line(s, dx(d), RY2, dx(d), RY2 + (0.16 if big else 0.07), BG if big else DL, 0.5)
    if big:
        lab(s, dx(d) - 0.4, RY2 + 0.2, 0.8, "D-DAY" if d == 0 else f"D−{-d}", 9, BG, a="c", spc=0.6)
segs = [(-21, -14, GRY_L, None, "설계 · 승인 7일"), (-14, -7, MUT, None, "공장 프리컷 7일"), (-7, 0, None, DL, "배송 · 대기 7일")]
for a_, b_, fc, lc, nm in segs:
    box(s, dx(a_) + 0.03, RY2 - 0.3, dx(b_) - dx(a_) - 0.06, 0.16, fill=fc, line=lc, lw=0.75, dash="dash" if lc else None)
    text(s, dx(a_) + 0.03, RY2 - 0.62, 2.5, 0.24, P(nm, S(RG, 10, INK2)), wrap=False, check=False)
box(s, dx(0), RY2 - 0.46, 0.19, 0.46, fill=MINT)
text(s, dx(0) - 2.6, RY2 - 0.86, 2.75, 0.3, P([("현장 ", S(RG, 11, INK2)), ("8시간", S(SB, 14, MINT_DK))], a="r"), wrap=False, check=False)
diamond(s, dx(-21), RY2 - 0.22, 0.14, fill=BG)
foot(s, "주: 84m² 아파트 주방 벽면 1면(폭 3,600mm) 기준 표준 일정. 출처: OBLIQ 시공팀(가상)", DL)

# ═════════════════════════ 13 인용 한 문장 ═════════════════════════
s = D.slide(L_POSTER, notes="[05 포스터 · 빈 화면] 한 문장 원형. 96pt 문장 두 줄과 화면을 가로지르는 민트 15° 선 하나만 둔다. 오른쪽 여백을 채우지 않는 것이 이 장의 규칙이며, 문장은 14자 이내 두 줄로 줄인다.")
lab(s, ML, 1.55, 4.0, "DESIGN NOTE", 12, MUT)
text(s, ML, 2.05, 11.0, 3.3, P("가전은 사라지고,\n벽이 남는다.", S(H8, 96, TXT, spc=-3.0), ls=0.98))
text(s, ML, 5.55, 6.0, 0.3, P([("한도윤", S(SB, 14, TXT)), ("  OBLIQ 디자인 디렉터", S(RG, 14, MUT))]), wrap=False, check=False)
slope_line(s, 10.9, H + 0.3, -0.3)
angle_mark(s, 10.9 + 0.3 * T15, H, 1.3, ref=1.4)

# ═════════════════════════ 14 간지 03 ═════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 사선 필드] 섹션 시작 원형 C(데이터). 필드 안에 매출 7개 값을 15° 평행사변형 막대로 추상화해 다음 장의 히어로 차트를 예고한다. 값이 바뀌면 막대 높이 = 값/최댓값 × 3.8in로 다시 계산한다.")
xb = field(s, 3.6, "r", angle=120)
slope_line(s, xb - 0.3 * T15, H + 0.3, -0.3)
angle_mark(s, xb, H, 1.0)
rev = [180, 260, 410, 560, 780, 1040, 1400]
yrs = ["2021", "2022", "2023", "2024", "2025", "2026", "2027 목표"]
BW_, BGAP, BASE = 0.62, 0.32, 6.85
bx0 = 12.95 - 3.8 * T15 - BW_ - 6 * (BW_ + BGAP)
for i, v in enumerate(rev):
    hh = v / 1400 * 3.8
    x = bx0 + i * (BW_ + BGAP)
    o = hh * T15
    pts = [(x, BASE), (x + o, BASE - hh), (x + o + BW_, BASE - hh), (x + BW_, BASE)]
    if i == 6:
        sh = poly(s, pts, line=MUT, lw=0.75)
        sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        sh = poly(s, pts, fill=SURF_L)
        set_fill(sh, grad=[(0, SURF_L if i < 5 else SURF_L, 0.95), (1, SURF2, 0.95)], angle=90)
        if i == 5:
            line(s, x, BASE, x + o, BASE - hh, MINT, 1.5)
    lab(s, x + o - 0.2, BASE - hh - 0.26, BW_ + 0.4, f"{v:,}", 9, MINT if i == 5 else MUT, a="c", f=MD, spc=0.3)
    lab(s, x - 0.15, BASE + 0.08, BW_ + 0.3, yrs[i][:4], 8, MUT, a="c", spc=0.5)
num(s, ML, 0.45, 3.0, 1.9, "03", None, 120, 0, TXT, spc=-4)
t = s.shapes.title
div_texts(s, "03", "BUSINESS", "다섯 해,\n5.8배", "매출 · 점유율 · 포지셔닝 · 2027 로드맵", tx=2.95, ty=3.35, tw=4.6, by=5.6, bw=3.6, sec_y=2.35,
          sec=[("SECTION 03", S(MD, 12, MINT, spc=1.44))])
s.shapes[-1].left = E(ML)   # 섹션 라벨은 좌측 존
lab(s, ML, 2.65, 2.0, "BUSINESS · P.15 — 18", 11, MUT)

# ═════════════════════════ 15 히어로 막대 차트 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 히어로 차트 원형. 슬라이드 전폭 네이티브 막대에 최근 실적 1개만 민트, 목표는 점선 외곽선이다. 민트 막대 상단의 15° 클립·CAGR 점선·거대 배수 숫자는 오버레이 도형이므로 값이 바뀌면 bar_geom으로 다시 계산한다.")
kick(s, "03 BUSINESS — REVENUE")
title(s, "OBLIQ 매출은 5년 만에 5.8배가 됐다")
CX, CY, CWd, CHt = ML, 1.95, CW, 4.6
PL = (0.0, 0.08, 1.0, 0.84)
VMAX = 1600
cd = CategoryChartData(); cd.categories = yrs
cd.add_series("매출(억 원)", rev, number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CHt), cd)
ch = gf.chart
chart_base(ch, 12, MUT, face=RG, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 12, line=MUT, face=RG)
pl_ = ch.plots[0]; pl_.gap_width = 67
ser = pl_.series[0]
fill_of(ser.format, DL)
fill_of(ser.points[5].format, MINT)
fill_of(ser.points[6].format, None, line=MUT, lw=1.0, dash="dash")
dl = ser.data_labels
dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = "#,##0"; dl.number_format_is_linked = False
dl.font.size = Pt(14); dl.font.name = "Archivo SemiBold"; dl.font.color.rgb = rgb(TXT)
chart_fonts(ch, ea="Pretendard", latin="Archivo")
cc, bw, vy, _ = bar_geom(CX, CY, CWd, CHt, PL, 7, 67, VMAX)
L_, R_, T_ = cc(5) - bw / 2, cc(5) + bw / 2, vy(1040)
poly(s, [(L_ - 0.02, T_ - 0.02), (R_ + 0.02, T_ - 0.02), (L_ - 0.02, T_ + bw * T15)], fill=BG)
line(s, L_, T_ + bw * T15, R_, T_, MINT, 1.5)
x1, y1, x2, y2 = cc(0), vy(180) - 0.55, cc(5), vy(1040) - 0.62
line(s, x1, y1, x2, y2, MUT, 0.75, dash="dash")
for xx, yy in ((x1, y1), (x2, y2)):
    diamond(s, xx, yy, 0.09, fill=MUT)
mx, my = (x1 + x2) / 2, (y1 + y2) / 2
text(s, mx - 0.2, my - 0.62, 3.2, 0.3, P([("CAGR 42.0%", S(SB, 14, TXT)), ("  2021–2026", S(RG, 11, MUT))]), wrap=False, check=False)
num(s, ML - 0.05, 1.98, 5.0, 2.0, "5.8", "×", 120, 60, TXT, MUT, uf=LT, spc=-4)
text(s, ML, 3.95, 4.2, 0.26, P("2021년 180억 원 · 2026년 1,040억 원", S(RG, 12, MUT)), wrap=False, check=False)
text(s, cc(6) - 1.0, vy(1400) - 0.66, 2.0, 0.24, P("+34.6% 목표", S(MD, 11, MUT), a="c"), wrap=False, check=False)
foot(s, "주: 단위 억 원, 부가세 제외. 2027은 목표치. CAGR = (1,040/180)^(1/5) − 1. 출처: OBLIQ 재무실(가상), 2027.02")

# ═════════════════════════ 16 도넛 + 모듈 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 도넛 + 지표 모듈 원형(dense). 도넛은 3조각 이하, 핵심 조각 하나만 민트이고 라벨은 지시선으로 직접 단다. 오른쪽은 큰 숫자 모듈과 네이티브 가로 막대를 헤어라인으로 나눈다.")
kick(s, "03 BUSINESS — MIX")
title(s, "2026년 매출 1,040억 원 중 40%는 벽과 구독에서 나왔다")
DCX, DCY, DR = 3.6, 4.25, 1.75
cd = CategoryChartData(); cd.categories = ["벽면 시스템", "서비스 · 구독", "빌트인 가전"]
cd.add_series("2026 매출 구성(%)", [26, 14, 60], number_format="0")
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX - DR), E(DCY - DR), E(2 * DR), E(2 * DR), cd)
ch = gf.chart
chart_base(ch, 11, MUT, face=RG, plot_layout=(0, 0, 1, 1))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "18"), ("c:holeSize", "64")):
    e_ = dn.find(qn(tag))
    if e_ is not None:
        e_.set("val", val)
ser = ch.plots[0].series[0]
for i, col in enumerate((MINT, MUT, DL)):
    fill_of(ser.points[i].format, col, line=BG, lw=1.5)
chart_fonts(ch, ea="Pretendard", latin="Archivo")
num(s, DCX - 1.1, DCY - 0.38, 2.2, 0.6, "1,040", "억", 32, 14, TXT, MUT, a="c")
lab(s, DCX - 1.0, DCY + 0.2, 2.0, "2026 매출", 10, MUT, a="c", f=RG, spc=0.5)


def dlabel(ang, nm, val, col, side="r"):
    a = math.radians(ang)
    px_, py_ = DCX + DR * math.sin(a), DCY - DR * math.cos(a)
    qx = px_ + (0.28 if side == "r" else -0.28)
    line(s, px_, py_, qx, py_, MUT, 0.5)
    if side == "r":
        text(s, qx + 0.06, py_ - 0.24, 1.6, 0.25, P(nm, S(SB, 12, col)), wrap=False, check=False)
        text(s, qx + 0.06, py_ + 0.0, 1.6, 0.25, P(val, S(RG, 11, MUT)), wrap=False, check=False)
    else:
        text(s, qx - 1.66, py_ - 0.24, 1.6, 0.25, P(nm, S(SB, 12, col), a="r"), wrap=False, check=False)
        text(s, qx - 1.66, py_ + 0.0, 1.6, 0.25, P(val, S(RG, 11, MUT), a="r"), wrap=False, check=False)


dlabel(64.8, "벽면 시스템", "270억 · 26%", MINT)
dlabel(136.8, "서비스 · 구독", "146억 · 14%", TXT)
dlabel(270, "빌트인 가전", "624억 · 60%", TXT, side="l")
MX = 7.15
slope_line(s, MX - 0.35, 6.45, 2.05, SURF, 0.75)
text(s, MX, 2.1, 5.5, 0.25, P("프리미엄 빌트인 시장 점유율, 2026", S(RG, 12, MUT)), wrap=False, check=False)
num(s, MX - 0.04, 2.3, 4.0, 1.25, "2.8", "%", 72, 28, TXT)
text(s, MX, 3.5, 5.6, 0.5, P("2021년 0.9%. 시장 규모는 같은 기간 1.9조 원에서 3.7조 원으로 커졌다.", S(RG, 12, MUT), ls=1.3))
line(s, MX, 4.22, MR, 4.22, SURF, 0.5)
text(s, MX, 4.36, 5.5, 0.25, P("연평균 성장률, 2021–2026", S(RG, 12, MUT)), wrap=False, check=False)
cd = CategoryChartData(); cd.categories = ["시장 전체", "OBLIQ"]
cd.add_series("CAGR(%)", [14.3, 42.0], number_format="0.0")
BPL = (0.2, 0.04, 0.62, 0.92)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(MX - 0.05), E(4.62), E(5.65), E(1.55), cd).chart
chart_base(ch, 12, MUT, face=RG, plot_layout=BPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 50, 0
axis_style(ch.category_axis, MUT, 12, line=MUT, face=RG)
ch.category_axis.reverse_order = True
pl_ = ch.plots[0]; pl_.gap_width = 60
ser = pl_.series[0]
fill_of(ser.format, DL); fill_of(ser.points[1].format, MINT)
dl = ser.data_labels
dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.0"%"'; dl.number_format_is_linked = False
dl.font.size = Pt(14); dl.font.name = "Archivo SemiBold"; dl.font.color.rgb = rgb(TXT)
chart_fonts(ch, ea="Pretendard", latin="Archivo")
foot(s, "주: 매출 단위 억 원, 부가세 제외. 점유율 = OBLIQ 매출 ÷ 국내 프리미엄 빌트인 가전 시장. 출처: OBLIQ 재무실, 시장 추정은 OBLIQ 브랜드전략실(가상)", w=12.0)

# ═════════════════════════ 17 기울인 2×2 (라이트) ═════════════════════════
s = D.slide(L_LIGHT, notes="[04 본문 · 라이트 갤러리] 기울인 2×2 매트릭스 원형. 세로축을 10° 기울인 평행사변형 좌표 mp(u,v)에 마름모 점을 찍고, 핵심 1개만 민트다. 경쟁사를 바꾸면 u·v(0~1)만 수정하고 오른쪽 해설과 '1 / N' 수치를 함께 고친다.")
light(s)
kick(s, "03 BUSINESS — POSITIONING", DL)
title(s, "통합 프리미엄 칸에는 OBLIQ 하나뿐이다", BG)
X0m, Y0m, Wm, Hm = 1.15, 6.12, 6.55, 3.5
mp = lambda u, v: (X0m + u * Wm + v * Hm * T10, Y0m - v * Hm)
poly(s, [mp(0.5, 0.5), mp(1, 0.5), mp(1, 1), mp(0.5, 1)], fill=GRY_LL)
poly(s, [mp(0, 1), mp(1, 1), mp(1, 0)], line=GRY_L, lw=0.5, closed=False)
for a_, b_ in ((mp(0.5, 0), mp(0.5, 1)), (mp(0, 0.5), mp(1, 0.5))):
    line(s, a_[0], a_[1], b_[0], b_[1], GRY_L, 0.75)
o_ = mp(0, 0)
xe, ye = mp(1.05, 0), mp(0, 1.06)
line(s, o_[0], o_[1], xe[0], xe[1], BG, 0.75, tail="triangle")
line(s, o_[0], o_[1], ye[0], ye[1], BG, 0.75, tail="triangle")
for (u, v, nm, a) in ((0.97, 0.95, "통합 프리미엄", "r"), (0.03, 0.95, "디자인 단품", "l"), (0.03, 0.09, "보급 단품", "l"), (0.97, 0.09, "통합 보급", "r")):
    px_, py_ = mp(u, v)
    lab(s, px_ - (2.0 if a == "r" else 0), py_ - 0.02, 2.0, nm, 10, DL, a=a, f=RG, spc=0.5)
pts_ = [(0.30, 0.48, "대형 가전 A"), (0.40, 0.60, "대형 가전 B"), (0.44, 0.84, "유럽 빌트인 C"), (0.74, 0.30, "가구 브랜드 D"), (0.18, 0.24, "스타트업 E")]
for u, v, nm in pts_:
    px_, py_ = mp(u, v)
    diamond(s, px_, py_, 0.17, fill=BG)
    text(s, px_ + 0.15, py_ - 0.12, 1.6, 0.24, P(nm, S(RG, 11, INK2)), wrap=False, check=False)
px_, py_ = mp(0.86, 0.80)
diamond(s, px_, py_, 0.26, fill=MINT)
text(s, px_ - 1.75, py_ - 0.13, 1.55, 0.26, P("OBLIQ SLOPE", S(SB, 12, MINT_DK), a="r"), wrap=False, check=False)
lab(s, o_[0], Y0m + 0.12, 5.5, "공간 통합도 — 단품 · 빌트인 · 벽 일체", 10, DL, f=RG, spc=0.5)
lab(s, ye[0] - 0.05, ye[1] - 0.3, 2.5, "가격대 — 동급 대비 지수", 10, DL, f=RG, spc=0.5)
RX = 8.9
lab(s, RX, 2.15, 3.5, "READING", 10, DL)
num(s, RX - 0.03, 2.38, 3.8, 1.0, "1", " / 6", 60, 28, BG, DL)
text(s, RX, 3.4, 3.85, 0.25, P("통합 프리미엄 칸에 있는 브랜드 수", S(RG, 12, DL)), wrap=False, check=False)
line(s, RX, 3.82, MR, 3.82, GRY_L, 0.5)
text(s, RX, 3.98, 3.85, 1.4, P("유럽 빌트인 C는 가격대가 가장 높지만 벽 시스템이 없다. 가구 브랜드 D는 벽을 다루지만 가전이 없다. 두 축을 동시에 채운 것은 SLOPE Wall이다.", S(RG, 14, INK2), ls=1.4))
foot(s, "주: 국내 판매 6개 브랜드, 2026년 출고가 기준 지수화. x는 제품군 중 빌트인·벽 일체 비중. 출처: OBLIQ 브랜드전략실(가상)", DL, w=8.0)

# ═════════════════════════ 18 상승 타임라인 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 다크] 15° 상승 타임라인 원형. 축이 수평에서 15° 올라가고 월 눈금이 축 위에 찍힌다. 왼쪽 마일스톤은 축 위, 오른쪽은 축 아래에 라벨을 두며 현재 시점 하나만 민트 마름모다. 위 왼쪽 빈 삼각형에는 연간 목표 숫자를 둔다.")
kick(s, "03 BUSINESS — ROADMAP 2027")
title(s, "3월 런칭 후 석 달 안에 다섯 제품을 모두 출고한다")
P0, P1 = (0.9, 6.05), (12.4, 6.05 - 11.5 * T15)
tp = lambda m: (P0[0] + (m - 3) / 9 * (P1[0] - P0[0]), P0[1] + (m - 3) / 9 * (P1[1] - P0[1]))
line(s, P0[0] - 0.25, P0[1] + 0.25 * T15, P1[0] + 0.25, P1[1] - 0.25 * T15, MUT, 1.5)
for m in range(3, 13):
    x, y = tp(m)
    line(s, x, y - 0.07, x, y + 0.07, MUT, 0.75)
ms = [(3, "2027.03", "런칭", "성수 하우스 공개", "a"),
      (4, "2027.04", "Tower · Hob", "첫 출고", "a"),
      (5, "2027.05", "Column", "냉장 칼럼 출고", "a"),
      (6, "2027.06", "Care · Wall", "전 제품 출고 완료", "a"),
      (9, "2027.09", "부산 하우스 개관", "두 번째 쇼룸", "b"),
      (12, "2027.12", "Wall 1,200세대", "연간 설치 목표", "b")]
for i, (m, dt, nm, ds, pos) in enumerate(ms):
    x, y = tp(m)
    cur = i == 0
    diamond(s, x, y, 0.17 if cur else 0.14, fill=MINT if cur else TXT)
    if pos == "a":
        ly = y - 1.18
        line(s, x, y - 0.12, x, ly + 0.76, DL, 0.5)
        lab(s, x - 0.02, ly, 1.15, dt, 11, MINT if cur else MUT)
        text(s, x - 0.02, ly + 0.22, 1.15, 0.28, P(nm, S(SB, 14, TXT)), wrap=False, check=False)
        text(s, x - 0.02, ly + 0.5, 1.15, 0.24, P(ds, S(RG, 10, MUT)), wrap=False, check=False)
    else:
        ly = y + 0.32 if m == 9 else y + 0.62
        line(s, x, y + 0.12, x, ly, DL, 0.5)
        aa = "l" if m == 9 else "r"
        bx = x + 0.08 if m == 9 else x - 1.58
        lab(s, bx, ly + 0.02, 1.5, dt, 11, MUT, a=aa)
        text(s, bx, ly + 0.24, 1.5, 0.28, P(nm, S(SB, 14, TXT), a=aa), wrap=False, check=False)
        text(s, bx, ly + 0.52, 1.5, 0.24, P(ds, S(RG, 11, MUT), a=aa), wrap=False, check=False)
lab(s, ML, 2.12, 4.0, "2027 매출 목표", 12, MUT, f=RG, spc=0.5)
num(s, ML - 0.04, 2.3, 6.0, 1.5, "1,400", "억 원", 96, 28, TXT, MUT, spc=-3)
text(s, ML, 3.72, 5.6, 0.28, P("Wall 1,200세대 · 하우스 2곳", S(RG, 14, MUT)), wrap=False, check=False)
foot(s, "주: 2027년 3월 기준 계획. 매출 목표는 부가세 제외(2026년 1,040억 원 대비 +34.6%). 출처: OBLIQ 경영기획실(가상)", w=8.2)

# ═════════════════════════ 19 클로징 ═════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 사선 필드] 클로징 원형. 왼쪽 톤 필드에 0~60° 각도기를 크게 그리고 15° 눈금과 사선만 민트로 칠한다. 오른쪽에 감사 문장과 쇼룸·출고·문의 3행을 둔다. 각도기 눈금은 1°마다 하나이며 수정하지 않는다.")
field(s, 7.3, "l", angle=45)
slope_line(s, 7.3 - (H + 0.3) * T15, H + 0.3, -0.3)
PCX, PCY, PR = 0.95, 7.15, 5.2
line(s, PCX, PCY, PCX, PCY - PR - 0.6, MUT, 0.5, dash="sysdash")
for rr_, lw_ in ((PR, 0.75), (PR - 0.55, 0.5), (PR - 0.62, 0.5)):
    arcp = [(PCX + rr_ * math.sin(math.radians(a)), PCY - rr_ * math.cos(math.radians(a))) for a in range(0, 61)]
    poly(s, arcp, line=MUT, lw=lw_, closed=False)
for a in range(0, 61, 5):
    sa, ca = math.sin(math.radians(a)), math.cos(math.radians(a))
    line(s, PCX + (PR - 0.62) * sa, PCY - (PR - 0.62) * ca, PCX + (PR - 0.55) * sa, PCY - (PR - 0.55) * ca, MUT, 0.5)
for a in range(0, 61):
    r_in = PR - (0.32 if a % 15 == 0 else (0.17 if a % 5 == 0 else 0.08))
    sa, ca = math.sin(math.radians(a)), math.cos(math.radians(a))
    tk = line(s, PCX + r_in * sa, PCY - r_in * ca, PCX + PR * sa, PCY - PR * ca, MINT if a == 15 else TXT, 1.25 if a == 15 else 0.5)
    if a != 15:
        line_alpha(tk, 0.7)
    if a % 15 == 0:
        rr = PR + 0.32
        lab(s, PCX + rr * sa - 0.35, PCY - rr * ca - 0.14, 0.7, f"{a}°", 12, MINT if a == 15 else MUT, a="c", f=MD, spc=0.5)
line(s, PCX, PCY, PCX + (PR + 0.8) * math.sin(math.radians(15)), PCY - (PR + 0.8) * math.cos(math.radians(15)), MINT, 1.5)
angle_mark(s, PCX, PCY, 1.1, ref=0.01, label=False)
diamond(s, PCX, PCY, 0.12, fill=TXT)
div_texts(s, "—", "THANK YOU", "다음 벽에서\n만납니다", "OBLIQ 하우스 성수에서 2027.03.19부터 SLOPE 컬렉션 다섯 제품을 실물로 공개한다.",
          tx=7.35, ty=1.75, tw=5.4, by=4.3, bw=5.2, sec_y=1.3, size=64,
          sec=[("THANK YOU", S(MD, 12, MINT, spc=1.44)), ("  —  OBLIQ SLOPE 2027", S(LT, 12, MUT, spc=1.44))])
for i, (k, v) in enumerate((("SHOWROOM", "OBLIQ 하우스 성수 · 예약제"), ("FIRST DELIVERY", "2027.04 — Tower · Hob"), ("CONTACT", "hello@obliq.example"))):
    y = 5.2 + i * 0.5
    lab(s, 7.35, y + 0.07, 1.9, k, 9, MUT)
    text(s, 9.3, y, 3.45, 0.3, P(v, S(SB, 14, TXT)), wrap=False, check=False)
    line(s, 7.35, y + 0.42, MR, y + 0.42, SURF, 0.5)

# ── 저장 ─────────────────────────────────────────────────────────────
NAMES = ["cover", "agenda-diagonal-spine", "section-collection", "lineup-elevation", "big-number-flush-0mm",
         "line-chart-modules", "big-number-19db-ruler", "spec-table", "section-space-colorfield", "exploded-layers",
         "diagonal-split-compare", "process-day-ruler", "quote-one-line", "section-business-bars", "hero-column-chart",
         "donut-share-modules", "skewed-matrix", "rising-timeline", "closing-protractor"]
out = os.path.join(HERE, "template.pptx")
D.save(out)
assert len(D.prs.slides) == len(NAMES), len(D.prs.slides)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 7, 10, 15, 19], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join(WARN) if WARN else "no overflow warnings")
