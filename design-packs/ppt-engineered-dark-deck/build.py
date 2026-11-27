#!/usr/bin/env python3
"""ppt-engineered-dark-deck v5 — 가상 '로켄 다이내믹스' RJ-7 관절 제어 SoC 양산 전환 리뷰(PRR) 템플릿.

문법: 다크 차콜 + 헤어라인 + 코너 글로우 1점(원본) 위에 '도면·계측' 장치를 얹는다.
시그니처 모티프 = 치수선(dimension line). 표지·간지·차트·도식·마무리에 변주해 반복한다.
"""
import os, sys, math, random, json, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _strip_style, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.util import Pt
from pptx.oxml.ns import qn

# ── 팔레트(원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────────────
BG, SUR, BAR, TXT, WHT, MUT = "0E0E11", "16161A", "2E2E36", "9CA3AF", "F4F4F5", "6B7280"
VIO, TEAL, BRD = "8B7BF0", "3FB8C4", "26262C"
G3, G4 = "3F3F48", "4A4A55"                       # 회색 단계(눈금·합계 막대)
VIO_L, VIO_D, VIO_DD = "B9AFF6", "3B3566", "1E1B30"  # 바이올렛 틴트/셰이드

GM3, GM4, GM5 = face("geistmono", 300), face("geistmono", 400), face("geistmono", 500)


def T(sz, c=TXT, f="reg", **kw):
    return S(f, sz, c, **kw)


def M(sz, c=TXT, w=None, **kw):
    return S(w or GM4, sz, c, **kw)


TITLE_ST = T(24, WHT, "semi", spc=-0.5)

# ── 덱·테마 ───────────────────────────────────────────────────────────────
D = Deck({"name": "Engineered Dark v5",
          "colors": {"dk1": BG, "lt1": WHT, "dk2": SUR, "lt2": TXT, "accent1": VIO, "accent2": TEAL,
                     "accent3": MUT, "accent4": BAR, "accent5": VIO_L, "accent6": VIO_D,
                     "hlink": VIO, "folHlink": MUT},
          "major": "Pretendard SemiBold", "minor": "Pretendard"})
L1, L2, L3, L4 = "01 표지 · 웨이퍼", "02 본문 · 도면 시트", "03 간지 · 치수선", "04 포스터 · 무크롬"
D.keep_layouts({0: L1, 5: L2, 2: L3, 6: L4})
_cm = D.prs.slide_master._element.find(qn("p:clrMap"))
for _k, _v in (("bg1", "dk1"), ("tx1", "lt1"), ("bg2", "dk2"), ("tx2", "lt2")):
    _cm.set(_k, _v)
bg(D.prs.slide_master, color=BG)
for _lo in D.layouts.values():
    bg(_lo, color=BG)


# ── 로컬 헬퍼 ─────────────────────────────────────────────────────────────
def phs(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def ln_(s, x1, y1, x2, y2, c, w=0.75, dash=None, head=None, tail=None, alpha=None, cdash=None):
    cn = line(s, x1, y1, x2, y2, c, w=w, dash=dash, head=head, tail=tail)
    if head or tail:
        lnx = cn.line._get_or_add_ln()
        for tag in ("a:headEnd", "a:tailEnd"):
            el = lnx.find(qn(tag))
            if el is not None:
                el.set("w", "med")
                el.set("len", "med")
    if cdash is not None:
        cn.line.dash_style = cdash
    if alpha is not None:
        line_alpha(cn, alpha)
    return cn


def paths(s, segs, color=None, lw=0.5, fill=None, alpha=None, closed=False, lalpha=None, dash=None):
    """여러 하위 경로를 한 자유형 도형으로(FreeformBuilder.move_to). 눈금·격자·해치·불량 다이용."""
    segs = [sg for sg in segs if len(sg) >= 2]
    fb = s.shapes.build_freeform(E(segs[0][0][0]), E(segs[0][0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in segs[0][1:]], close=closed)
    for sg in segs[1:]:
        fb.move_to(E(sg[0][0]), E(sg[0][1]))
        fb.add_line_segments([(E(x), E(y)) for x, y in sg[1:]], close=closed)
    shp = fb.convert_to_shape()
    _strip_style(shp)
    if fill:
        set_fill(shp, fill, alpha=alpha)
    else:
        shp.fill.background()
    if color:
        shp.line.color.rgb = rgb(color)
        shp.line.width = Pt(lw)
        if dash is not None:
            shp.line.dash_style = dash
        if lalpha is not None:
            line_alpha(shp, lalpha)
    else:
        shp.line.fill.background()
    return shp


def _lab_w(label, st):
    return max(text_fit_w([P(t, st)]) for t in label.split("\n"))


def dim_h(s, x1, x2, y, label, c=TXT, lc=None, ext=None, st=None, above=False, lw=0.6, ov=0.07):
    """가로 치수선: 보조선(ext=물체 끝 y) + 양 끝 화살표 + 가운데 끊김 라벨."""
    lc = lc or c
    st = st or M(8, c, spc=0.3)
    if ext is not None:
        e1, e2 = ext if isinstance(ext, (tuple, list)) else (ext, ext)
        for xx, ye in ((x1, e1), (x2, e2)):
            if ye is not None:
                ln_(s, xx, ye, xx, (y - ov) if ye > y else (y + ov), lc, w=0.5)
    wl = _lab_w(label, st) + 0.16
    xm = (x1 + x2) / 2
    if above or wl > (x2 - x1) - 0.25:
        ln_(s, x1, y, x2, y, lc, w=lw, head="triangle", tail="triangle")
        text(s, xm - wl / 2 - 0.3, y - 0.26, wl + 0.6, 0.22, [P(label, st, a="c")], anchor="b")
    else:
        ln_(s, xm - wl / 2, y, x1, y, lc, w=lw, tail="triangle")
        ln_(s, xm + wl / 2, y, x2, y, lc, w=lw, tail="triangle")
        text(s, xm - wl / 2, y - 0.11, wl, 0.22, [P(label, st, a="c")], anchor="m")


def dim_v(s, x, y1, y2, label, c=TXT, lc=None, ext=None, st=None, side="r", lw=0.6, ov=0.07, gap=False):
    lc = lc or c
    st = st or M(8, c, spc=0.3)
    if ext is not None:
        e1, e2 = ext if isinstance(ext, (tuple, list)) else (ext, ext)
        for yy, xe in ((y1, e1), (y2, e2)):
            if xe is not None:
                ln_(s, xe, yy, (x - ov) if xe > x else (x + ov), yy, lc, w=0.5)
    n = label.count("\n") + 1
    wl = _lab_w(label, st) + 0.12
    hl = n * st["s"] * 1.45 / 72 + 0.02
    ym = (y1 + y2) / 2
    if gap and (y2 - y1) > hl + 0.3:
        ln_(s, x, ym - hl / 2 - 0.02, x, y1, lc, w=lw, tail="triangle")
        ln_(s, x, ym + hl / 2 + 0.02, x, y2, lc, w=lw, tail="triangle")
        text(s, x - wl / 2, ym - hl / 2, wl, hl, [P(label, st, a="c")], anchor="m")
    else:
        ln_(s, x, y1, x, y2, lc, w=lw, head="triangle", tail="triangle")
        if side == "r":
            text(s, x + 0.07, ym - hl / 2, wl + 0.1, hl, [P(label, st)], anchor="m")
        else:
            text(s, x - 0.17 - wl, ym - hl / 2, wl + 0.1, hl, [P(label, st, a="r")], anchor="m")


def ticks(s, x1, x2, y, step=0.25, major=1.0, c=G3, lmin=0.04, lmaj=0.09, down=True, base=True, lw=0.5):
    segs = [[(x1, y), (x2, y)]] if base else []
    n = int(round((x2 - x1) / step))
    for i in range(n + 1):
        x = x1 + i * step
        q = i * step / major
        L = lmaj if abs(q - round(q)) < 1e-6 else lmin
        segs.append([(x, y), (x, y + L if down else y - L)])
    return paths(s, segs, c, lw)


def cline(s, x1, y1, x2, y2, c=VIO, w=0.5, alpha=0.45):
    """중심선(일점쇄선) — 도면의 대칭축."""
    return ln_(s, x1, y1, x2, y2, c, w=w, cdash=MSO_LINE_DASH_STYLE.LONG_DASH_DOT, alpha=alpha)


def glow(s, cx, cy, r, a=0.16, ry=None, back=True):
    """원본 시그니처: 바이올렛→청록 라디얼 글로우 1점."""
    ry = ry or r
    g = box(s, cx - r, cy - ry, 2 * r, 2 * ry, shape="oval")
    set_fill(g, grad=[(0, VIO, a), (0.34, TEAL, a * 0.32), (0.68, TEAL, 0.0), (1, TEAL, 0.0)], kind="circle")
    if back:
        to_back(g)
    return g


def reg_marks(sh, c=G3):
    segs = []
    for x, y in ((0.42, 0.42), (12.913, 0.42), (0.42, 7.08), (12.913, 7.08)):
        segs += [[(x - 0.08, y), (x + 0.08, y)], [(x, y - 0.08), (x, y + 0.08)]]
    return paths(sh, segs, c, 0.5)


def hatch(x, y, w, h, sp, slash=True):
    """사각형 안 45° 해치 선분 목록(단면도 재질 표시)."""
    segs, d = [], sp * math.sqrt(2)
    if slash:   # X + Y = c
        c = x + y + d / 2
        while c < x + w + y + h:
            X1, X2 = max(x, c - (y + h)), min(x + w, c - y)
            if X2 > X1:
                segs.append([(X1, c - X1), (X2, c - X2)])
            c += d
    else:       # X - Y = c
        c = x - (y + h) + d / 2
        while c < x + w - y:
            X1, X2 = max(x, c + y), min(x + w, c + y + h)
            if X2 > X1:
                segs.append([(X1, X1 - c), (X2, X2 - c)])
            c += d
    return segs


def footnote(s, note, src):
    paras = []
    if note:
        paras.append(P([("주: ", T(7.5, TXT, "med")), (note, T(7.5, MUT))], ls=1.15))
    if src:
        paras.append(P([("출처: ", T(7.5, TXT, "med")), (src, T(7.5, MUT))], ls=1.15))
    text(s, 0.8, 6.98, 8.45, 0.4, paras)


GLOW_AT = {"tr": (13.1, 0.1), "tl": (0.2, 0.1), "br": (13.1, 7.4), "bl": (0.2, 7.4)}


def body(title_txt, kicker, foot, notes, glow_at="tr"):
    s = D.slide(L2, notes=f"[{L2}] {notes}")
    fill_tf(s.shapes.title.text_frame, P(title_txt, TITLE_ST, ls=1.12))
    _check_fit([P(title_txt, TITLE_ST, ls=1.12)], 11.733, 0.95, label="title")
    text(s, 0.8, 0.33, 7.0, 0.2, [P(kicker, M(7.5, VIO, spc=1.5))])
    if foot:
        footnote(s, *foot)
    if glow_at:
        gx, gy = GLOW_AT[glow_at]
        glow(s, gx, gy, 3.1, a=0.13)
    return s


# ── 레이아웃 ──────────────────────────────────────────────────────────────
sc = D.scratch()
lo = D.layouts[L1]
style_placeholder(phs(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], 0.8, 3.62, 4.7, 1.2, 32, "semi", WHT,
                  spc=-1.0, ls=1.06, prompt="덱 제목 2줄")
style_placeholder(phs(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], 0.8, 4.92, 4.6, 0.8, 12.5, "reg", TXT,
                  ls=1.4, prompt="부제 — 판정 대상과 핵심 수치 3개")
D.move_to_layout(reg_marks(sc), L1)

lo = D.layouts[L2]
style_placeholder(phs(lo, PP_PLACEHOLDER.TITLE)[0], 0.8, 0.62, 11.733, 0.95, 24, "semi", WHT, spc=-0.5, ls=1.12,
                  prompt="결론 문장 제목 — 주어 + 수치 + 판단, 2줄 이내")
D.move_to_layout(reg_marks(sc), L2)
D.move_to_layout(ln_(sc, 0.8, 6.9, 12.533, 6.9, BRD, 0.75), L2)
D.move_to_layout(ticks(sc, 0.8, 12.533, 6.9, step=0.25, major=1.0, c=G3, lmin=0.035, lmaj=0.08, base=False), L2)
D.move_to_layout(text(sc, 7.533, 0.33, 5.0, 0.2, [P("RJ-7 PRR  ·  REV C  ·  2026.12.11", M(7.5, MUT, spc=1), a="r")]), L2)
for _x, _w, _runs in ((9.3, 1.62, [("DWG  ", M(7, MUT, spc=0.5)), ("RJ7-PRR-2612", M(7.5, TXT))]),
                      (11.0, 0.6, [("REV  ", M(7, MUT, spc=0.5)), ("C", M(7.5, TXT))])):
    D.move_to_layout(text(sc, _x, 7.02, _w, 0.2, [P(_runs)]), L2)
D.move_to_layout(text(sc, 11.68, 7.02, 0.5, 0.2, [P("SHEET", M(7, MUT, spc=0.5))]), L2)
D.move_to_layout(D.field_box(sc.shapes, 12.13, 7.02, 0.4, 0.2, M(7.5, WHT)), L2)
for _x in (10.93, 11.61):
    D.move_to_layout(ln_(sc, _x, 6.99, _x, 7.25, G3, 0.5), L2)

lo = D.layouts[L3]
style_placeholder(phs(lo, PP_PLACEHOLDER.TITLE)[0], 0.8, 1.95, 3.9, 1.75, 40, "semi", WHT, spc=-1.2, ls=1.08,
                  prompt="섹션 질문 2줄")
style_placeholder(phs(lo, PP_PLACEHOLDER.BODY)[0], 0.8, 3.85, 3.6, 0.9, 12, "reg", TXT, ls=1.45,
                  prompt="이 섹션이 무엇을 측정해 무엇을 판정하는지 한 문장")
D.move_to_layout(reg_marks(sc), L3)
D.move_to_layout(text(sc, 0.8, 7.0, 4.0, 0.2, [P("RJ-7 PRR  ·  REV C", M(7.5, MUT, spc=1))]), L3)
D.move_to_layout(D.field_box(sc.shapes, 12.13, 7.0, 0.4, 0.2, M(7.5, TXT)), L3)

D.move_to_layout(reg_marks(sc), L4)

# ── 데이터(모든 수치의 단일 출처) ──────────────────────────────────────────
WD, HD, RU = 6.8, 5.2, 147.0          # 다이 mm, 가장자리 제외 3 mm
CELLS = []
for _i in range(-30, 30):
    for _j in range(-35, 35):
        _x0, _y0 = _i * WD, (_j + 0.5) * HD
        if all(math.hypot(a, b) <= RU for a, b in ((_x0, _y0), (_x0 + WD, _y0), (_x0, _y0 + HD), (_x0 + WD, _y0 + HD))):
            _r = math.hypot(_x0 + WD / 2, _y0 + HD / 2)
            CELLS.append((_x0, _y0, "A" if _r < 50 else "B" if _r < 100 else "C" if _r < 135 else "D"))
GDPW = len(CELLS)                                            # 1,826
ZONE_N = {z: sum(1 for c in CELLS if c[2] == z) for z in "ABCD"}   # 222 / 668 / 734 / 202
FAIL_N = {"A": 3, "B": 24, "C": 52, "D": 56}                 # 135
GOOD = GDPW - sum(FAIL_N.values())                           # 1,691 → 92.6%
assert (GDPW, GOOD) == (1826, 1691), (GDPW, GOOD)
_rng = random.Random(14)
FAILS = []
for _z in "ABCD":
    _pool = [c for c in CELLS if c[2] == _z]

    def _w(c, z=_z):
        if z != "D":
            return 1.0
        ang = math.degrees(math.atan2(-(c[1] + HD / 2), c[0] + WD / 2)) % 360
        d = min(abs(ang - 210), 360 - abs(ang - 210))       # 8시 방향 집중
        return 0.3 + 6 * math.exp(-(d / 30) ** 2)
    FAILS += sorted(_pool, key=lambda c: _rng.random() ** (1.0 / _w(c)), reverse=True)[:FAIL_N[_z]]

LOTS = [68.9, 72.3, 78.5, 81.0, 84.2, 88.7, 91.4, 92.6]
RJ7 = [84.6, 90.8, 93.4, 94.7, 95.3, 95.6, 95.5, 95.1, 94.6, 93.9]
RJ5 = [78.0, 85.1, 88.4, 90.2, 91.0, 91.3, 91.1, 90.6, 89.8, 88.7]
PARETO = [("파티클", 49), ("메탈 브리지", 36), ("비아 오픈", 24), ("누설 전류", 16), ("기타", 10)]
assert sum(v for _, v in PARETO) == 135


def wafer(s, cx, cy, R, cover=False, grid_c=BAR, grid_lw=0.4):
    k = R / 150.0
    disk = box(s, cx - R, cy - R, 2 * R, 2 * R, line=G3, lw=0.75, shape="oval")
    set_fill(disk, grad=[(0, "211E33"), (0.72, "16151C"), (1, SUR)], kind="circle")
    rm = (135 + 147) / 2 * k
    ring = box(s, cx - rm, cy - rm, 2 * rm, 2 * rm, line=VIO, lw=12 * k * 72, shape="oval")
    line_alpha(ring, 0.07 if cover else 0.12)
    Ru, segs = RU * k, []
    for i in range(-23, 24):
        x = i * WD * k
        if abs(x) < Ru:
            h = math.sqrt(Ru * Ru - x * x)
            segs.append([(cx + x, cy - h), (cx + x, cy + h)])
    for j in range(-30, 30):
        y = (j + 0.5) * HD * k
        if abs(y) < Ru:
            w = math.sqrt(Ru * Ru - y * y)
            segs.append([(cx - w, cy + y), (cx + w, cy + y)])
    paths(s, segs, grid_c, grid_lw)
    for r in (50, 100, 135):
        o = box(s, cx - r * k, cy - r * k, 2 * r * k, 2 * r * k, line=MUT, lw=0.5, dash="dash", shape="oval")
        line_alpha(o, 0.55 if cover else 0.8)
    f, fs = 0.14, []
    for x0, y0, _ in FAILS:
        X0, Y0 = cx + (x0 + WD * f) * k, cy + (y0 + HD * f) * k
        w, h = WD * (1 - 2 * f) * k, HD * (1 - 2 * f) * k
        fs.append([(X0, Y0), (X0 + w, Y0), (X0 + w, Y0 + h), (X0, Y0 + h)])
    paths(s, fs, None, fill=VIO, alpha=0.92, closed=True)
    if cover:
        sh = box(s, cx - R, cy - R, 2 * R, 2 * R, shape="oval")
        set_fill(sh, grad=[(0, WHT, 0.07), (0.45, WHT, 0.0), (1, WHT, 0.025)], angle=35)
    cline(s, cx - R - 0.3, cy, cx + R + 0.3, cy)
    cline(s, cx, cy - R - 0.3, cx, cy + R + 0.3)
    poly(s, [(cx - 0.07, cy + R + 0.012), (cx + 0.07, cy + R + 0.012), (cx, cy + R - 0.075)], fill=BG, line=G3, lw=0.5)
    return k


NAMES = []

# ══ 01 표지 ══════════════════════════════════════════════════════════════
s = D.slide(L1, notes=f"[{L1}] 웨이퍼 도면이 화면 오른쪽 60%를 지배하는 표지다. 제품명은 거대 모노 숫자로 쓰고, 그 아래 치수선 라벨에 다이 크기·공정을 적는다. "
                     "불량 다이 위치(보라 사각형)는 build.py의 FAILS 목록에서 다시 그리며, 제목·부제는 플레이스홀더라 텍스트만 바꾸면 된다.")
NAMES.append("cover")
WCX, WCY, WR = 10.05, 3.75, 4.3
glow(s, WCX, WCY, WR * 1.55, a=0.30)
wafer(s, WCX, WCY, WR, cover=True)
dim_h(s, WCX - WR, WCX, 0.5, "R 150.00", c=TXT, ext=(WCY - 0.1, None), st=M(8.5, TXT, spc=0.5))
box(s, 11.05, 0.66, 1.62, 0.5, fill=BG, line=G3, lw=0.5, inset=0.08,
    paras=[P([("W14 · L08 · PVT", M(7.5, MUT, spc=0.5))]), P([("수율 ", T(9, TXT)), ("92.6%", M(9, WHT, GM5))])])
text(s, 0.8, 0.62, 4.7, 0.2, [P("ROKEN DYNAMICS  ·  SEMICONDUCTOR DIV.", M(8, TXT, spc=2))])
RJST = M(150, WHT, GM3, spc=-8)
text(s, 0.62, 0.95, 5.6, 2.2, [P("RJ-7", RJST)], wrap=False)
gw = text_fit_w([P("RJ-7", RJST)])
dim_h(s, 0.78, 0.62 + gw - 0.12, 3.3, "6.80 × 5.20 mm  ·  N12 FinFET", ext=3.12, st=M(8.5, TXT, spc=0.5))
fill_tf(s.shapes.title.text_frame, [P("관절 제어 SoC", T(32, WHT, "semi", spc=-1.0), ls=1.06),
                                    P("양산 전환 리뷰", T(32, WHT, "semi", spc=-1.0), ls=1.06)])
sub = phs(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
fill_tf(sub.text_frame, [P("PVT 3개 로트 결과와 Gate 3 판정 요청", T(12.5, TXT), ls=1.4),
                         P("수율 92.6% · 개당 원가 $6.52 · 양산 2027.01.18", T(12.5, TXT), ls=1.4)])
ln_(s, 0.8, 6.35, 5.45, 6.35, G3, 0.5)
for _x, _w, _l, _v in ((0.8, 1.1, "DATE", "2026.12.11"), (1.98, 1.35, "DOC", "RJ7-PRR-2612"),
                       (3.4, 0.95, "REV", "C · PVT"), (4.42, 1.05, "CLASS", "사내 한정")):
    text(s, _x, 6.48, _w, 0.18, [P(_l, M(7, MUT, spc=1))])
    text(s, _x, 6.68, _w, 0.24, [P(_v, M(9, WHT))])

# ══ 02 시트 인덱스 ═══════════════════════════════════════════════════════
s = body("이번 리뷰는 세 가지를 판정한다 — 설계가 사양을 내는가, 공정이 수율을 내는가, 원가가 목표에 드는가",
         "SHEET INDEX", None,
         "목차 원형. 섹션 행마다 모노 번호·판정 질문·포함 시트·결과 수치를 둔다. 하단 시트 스트립의 치수선은 섹션별 시트 범위다 — 장 수가 바뀌면 범위만 고친다.",
         glow_at="bl")
NAMES.append("sheet-index")
ROWS2 = [("01", "시스템", "설계가 사양을 내는가", "다이 플로어플랜 · 전류 루프 시간 예산 · 패키지 단면 · 구동 효율 · 전기 사양 8항목", "7 / 8", "전기 사양 충족", "05–10"),
         ("02", "수율 · 신뢰성", "공정이 수율을 내는가", "웨이퍼 수율 맵 · 로트 8개 수율 추이 · 불량 파레토 · 신뢰성 시험 6종", "92.6%", "L08 수율", "12–15"),
         ("03", "원가 · 양산", "원가가 목표에 드는가", "개당 원가 워터폴 · 양산 일정과 1분기 램프", "$6.52", "PVT 개당 원가", "17–18")]
for i, r in enumerate(ROWS2):
    y = 1.95 + i * 1.08
    ln_(s, 0.8, y, 12.533, y, BRD, 0.75)
    text(s, 0.76, y + 0.14, 1.4, 0.8, [P(r[0], T(46, WHT, "thin", spc=-1), ls=0.95)])
    text(s, 2.3, y + 0.2, 3.5, 0.36, [P(r[1], T(19, WHT, "semi", spc=-0.4))])
    text(s, 2.3, y + 0.6, 3.5, 0.26, [P(r[2], T(11, TXT))])
    text(s, 6.0, y + 0.22, 3.4, 0.62, [P(r[3], T(10, TXT), ls=1.4)])
    text(s, 9.75, y + 0.16, 1.75, 0.42, [P(r[4], M(20, WHT, spc=-0.5))])
    text(s, 9.75, y + 0.6, 1.75, 0.2, [P(r[5], T(8.5, MUT))])
    text(s, 11.5, y + 0.22, 1.033, 0.18, [P("SHEET", M(7, MUT, spc=1), a="r")])
    text(s, 11.5, y + 0.4, 1.033, 0.28, [P(r[6], M(12, TXT), a="r")])
y = 1.95 + 3 * 1.08
ln_(s, 0.8, y, 12.533, y, BRD, 0.75)
text(s, 0.8, y + 0.16, 1.2, 0.36, [P("G3", M(18, VIO))])
text(s, 2.3, y + 0.2, 7.0, 0.3, [P([("판정  ", T(11, MUT)), ("조건부 양산 승인 요청 — 조건 2건, 모두 12월 28일까지 닫힘", T(12.5, WHT, "med"))])])
text(s, 11.5, y + 0.22, 1.033, 0.28, [P("19", M(12, TXT), a="r")])
CWS = 11.733 / 20
segs = [[(0.8, 6.62), (12.533, 6.62)]] + [[(0.8 + n * CWS, 6.62), (0.8 + n * CWS, 6.54)] for n in range(21)]
paths(s, segs, G3, 0.5)
for n in range(20):
    text(s, 0.8 + n * CWS, 6.36, CWS, 0.16, [P(f"{n + 1:02d}", M(7, VIO if n == 1 else MUT), a="c")])
for a_, b_, lab in ((4, 10, "01 시스템"), (11, 15, "02 수율 · 신뢰성"), (16, 18, "03 원가 · 양산")):
    dim_h(s, 0.8 + (a_ - 1) * CWS + 0.03, 0.8 + b_ * CWS - 0.03, 6.17, lab, st=M(7.5, TXT, spc=0.5))

# ══ 03 게이트 판정 요약(계측 게이지) ═══════════════════════════════════
s = body("Gate 3 기준 5개 중 3개를 충족했고 나머지 2개는 12월 안에 닫힌다 — 조건부 양산 승인을 요청한다",
         "EXECUTIVE SUMMARY  ·  GATE 3 READOUT",
         ("게이지 눈금은 각 기준의 측정 범위. 청록 선 = 사양 한계, 청록 띠 = 합격 구간, ▼ = PVT 측정값, △ = EVT 출발점.",
          "로켄 다이내믹스 반도체개발실 PRR 판정표(2026.12.11), 각 시트 원자료"),
         "요약 원형. 왼쪽은 큰 숫자 1개(충족 기준 수)와 요청 문장, 오른쪽은 기준별 계측 게이지다. 게이지는 gauge() 인자(범위·사양·측정값)만 바꾸면 눈금과 마커가 다시 그려진다. 조건부 항목만 바이올렛.",
         glow_at="tl")
NAMES.append("gate-verdict")
text(s, 0.8, 1.95, 4.2, 0.2, [P("VERDICT", M(8, VIO, spc=2))])
text(s, 0.7, 2.08, 4.4, 2.3, [P([("3", M(150, WHT, GM3, spc=-4)), ("/5", M(54, MUT, GM3))], ls=0.9)])
text(s, 0.8, 4.42, 4.0, 0.34, [P("기준 충족", T(16, WHT, "semi"))])
text(s, 0.8, 4.8, 3.9, 0.62, [P("나머지 2건은 조건을 붙여 승인하고, 양산 개시 전인 12월 28일까지 닫는다.", T(11, TXT), ls=1.45)])
ln_(s, 0.8, 5.62, 4.75, 5.62, G3, 0.5)
text(s, 0.8, 5.74, 3.9, 0.18, [P("REQUEST", M(7.5, MUT, spc=1.5))])
text(s, 0.8, 5.95, 3.95, 0.3, [P("조건부 양산 승인 — C1 대기 전력 · C2 HTSL", T(11.5, WHT, "med"))])
text(s, 0.8, 6.28, 3.9, 0.18, [P("→ SHEET 19", M(7.5, MUT, spc=1))])


def gauge(s, x, y, w, vmin, vmax, major, minor, spec, sdir, val, ghost, fmt, key, lab):
    sc_ = lambda v: x + w * (v - vmin) / (vmax - vmin)
    a0, a1 = (sc_(spec), x + w) if sdir == ">=" else (x, sc_(spec))
    if a1 - a0 > 0.02:
        b = box(s, a0, y - 0.04, a1 - a0, 0.04)
        set_fill(b, TEAL, alpha=0.3)
    segs, n = [[(x, y), (x + w, y)]], int(round((vmax - vmin) / minor))
    for i in range(n + 1):
        v = vmin + i * minor
        q = (v - vmin) / major
        segs.append([(sc_(v), y), (sc_(v), y + (0.085 if abs(q - round(q)) < 1e-6 else 0.04))])
    paths(s, segs, G3, 0.5)
    m = int(round((vmax - vmin) / major))
    for i in range(m + 1):
        v = vmin + i * major
        text(s, sc_(v) - 0.3, y + 0.11, 0.6, 0.16, [P(lab(v), M(7, MUT), a="c")])
    ln_(s, sc_(spec), y - 0.22, sc_(spec), y + 0.085, TEAL, 1.0)
    if ghost is not None:
        ln_(s, sc_(ghost), y - 0.1, sc_(val), y - 0.1, MUT, 0.5, dash="dot")
        box(s, sc_(ghost) - 0.055, y - 0.19, 0.11, 0.09, line=MUT, lw=0.75, shape="tri")
        text(s, sc_(ghost) - 0.45, y - 0.42, 0.9, 0.2, [P("EVT " + fmt(ghost), M(7.5, MUT), a="c")])
    box(s, sc_(val) - 0.065, y - 0.19, 0.13, 0.1, fill=VIO if key else WHT, shape="tri", rot=180)
    text(s, sc_(val) - 0.45, y - 0.44, 0.9, 0.22, [P(fmt(val), M(11, VIO if key else WHT, GM5), a="c")])


G3ROWS = [("수율 (L08)", "기준 ≥ 92.0 %", 65, 100, 5, 1, 92.0, ">=", 92.6, 68.9, lambda v: f"{v:.1f}", False, "PASS", lambda v: f"{v:g}"),
          ("전기 사양", "기준 8 / 8 항목", 0, 8, 1, 1, 8, ">=", 7, None, lambda v: f"{v:.0f} / 8", True, "COND.", lambda v: f"{v:g}"),
          ("신뢰성 시험", "기준 6 / 6 합격", 0, 6, 1, 1, 6, ">=", 5, None, lambda v: f"{v:.0f} / 6", True, "COND.", lambda v: f"{v:g}"),
          ("개당 원가", "기준 ≤ $6.80", 6, 10, 1, 0.25, 6.80, "<=", 6.52, 9.47, lambda v: f"${v:.2f}", False, "PASS", lambda v: f"{v:g}"),
          ("테스트 시간", "기준 ≤ 2.0 s", 1, 3.5, 0.5, 0.1, 2.0, "<=", 1.9, 3.2, lambda v: f"{v:.1f} s", False, "PASS", lambda v: f"{v:g}")]
for i, r in enumerate(G3ROWS):
    y = 1.95 + i * 0.9
    ln_(s, 5.45, y, 12.533, y, BRD, 0.75)
    text(s, 5.45, y + 0.2, 2.4, 0.3, [P(r[0], T(13, WHT, "med"))])
    text(s, 5.45, y + 0.52, 2.4, 0.2, [P(r[1], M(8.5, TXT))])
    gauge(s, 8.05, y + 0.6, 3.3, *r[2:12], r[13])
    key = r[11]
    box(s, 11.78, y + 0.34, 0.753, 0.26, line=VIO if key else G3, lw=0.75,
        paras=[P(r[12], M(8, VIO if key else TXT, spc=1.5), a="c")], inset=0.02)
ln_(s, 5.45, 1.95 + 5 * 0.9, 12.533, 1.95 + 5 * 0.9, BRD, 0.75)

# ══ 간지 공통 ═══════════════════════════════════════════════════════════
NUM_ST = T(440, WHT, "thin", spc=-12)
ASC_P, CAP_P = 1.023, 0.707      # Pretendard: PowerPoint 첫 기준선 오프셋·숫자 높이(em, 렌더 실측)
BASE_G = 1.04                     # Geist Mono 기준선 오프셋(em, 렌더 실측)


def section(num, title_lines, body_txt, sheets, rng_lab, gcorner, notes, name):
    s = D.slide(L3, notes=f"[{L3}] {notes}")
    NAMES.append(name)
    fill_tf(s.shapes.title.text_frame, [P(t, T(40, WHT, "semi", spc=-1.2), ls=1.08) for t in title_lines])
    bph = phs(s, PP_PLACEHOLDER.BODY)[0]
    fill_tf(bph.text_frame, P(body_txt, T(12, TXT), ls=1.45))
    text(s, 0.8, 1.55, 3.9, 0.2, [P(f"SECTION {num} / 03", M(8.5, VIO, spc=2))])
    for j, (n, t) in enumerate(sheets):
        yy = 5.0 + j * 0.3
        text(s, 0.8, yy, 0.45, 0.22, [P(n, M(8.5, MUT))])
        text(s, 1.25, yy - 0.01, 3.2, 0.24, [P(t, T(10.5, TXT))])
    gw_ = text_fit_w([P(num, NUM_ST)])
    nx = 12.6 - gw_
    ncx, top = nx + gw_ / 2, 6.70 - ASC_P * 440 / 72
    gcy = top + (ASC_P - CAP_P / 2) * 440 / 72     # 숫자 높이 중앙
    glow(s, ncx + gcorner[0], gcy + gcorner[1], 4.6, a=0.24)
    for rr in (2.55, 3.25):
        o = box(s, ncx - rr, gcy - rr, 2 * rr, 2 * rr, line=G3, lw=0.5, dash="dash", shape="oval")
    text(s, nx, top, gw_ + 0.6, 440 * 1.3 / 72, [P(num, NUM_ST)], wrap=False)
    cline(s, 4.75, gcy, 13.1, gcy, alpha=0.4)
    cline(s, ncx, 0.55, ncx, 7.2, alpha=0.4)
    gtop = top + (ASC_P - CAP_P) * 440 / 72
    dim_h(s, nx + 0.25, nx + gw_ - 0.25, gtop - 0.38, rng_lab, ext=gtop - 0.08, st=M(8.5, TXT, spc=1))
    ticks(s, 4.75, 12.533, 6.82, step=0.25, major=1.0, c=G3, down=False)
    return s


section("01", ["설계가 사양을", "내는가"], "시스템 — 다이 면적 배분부터 전기 사양까지, 설계 목표를 측정값과 대조한다.",
        [("05", "다이 플로어플랜"), ("06", "전류 루프 시간 예산"), ("07", "패키지 단면 A–A′"), ("08", "구동 효율 곡선"),
         ("09", "전기 사양 8항목"), ("10", "루프 주기 31.25 μs")], "SHEET 05 — 10", (-1.2, 1.4),
        "간지 원형. 오른쪽 거대 모노 번호(440pt Light)에 중심선·레티클 원·치수선이 붙는다. 번호·제목·시트 목록·치수선 라벨만 바꾼다. 글로우 위치는 섹션마다 옮겨 리듬을 만든다.",
        "section-01")

# ══ 05 다이 플로어플랜 ══════════════════════════════════════════════════
s = body("35.4 mm² 다이의 13.6%를 모터 제어 DSP 두 개에 배정해, 전류 루프를 CPU에서 떼어 냈다", "§01 / DIE FLOORPLAN",
         ("면적은 블록 경계 기준(스크라이브 레인 제외). 비중은 반올림으로 합계가 100.0과 다를 수 있다. CPU 부하는 32 kHz 전류 루프 동작 시 평균.",
          "RJ-7 탑레벨 플로어플랜 rev 7(2026.09), 성능분석팀 부하 측정(2026.11)"),
         "플로어플랜 원형. 왼쪽 도면은 mm 좌표 표(FP)로 그리며 축척 0.72 in/mm다. 강조 블록 1개만 바이올렛 채움·테두리. 오른쪽 표 면적·비중은 도면과 같은 값을 쓴다.",
         glow_at="br")
NAMES.append("die-floorplan")
k, X0, Y0 = 0.72, 1.5, 2.42
FP = [("CPU 클러스터", "4코어 RISC · 1.2 GHz", 0, 0, 2.6, 1.6), ("NPU", "INT8 4 TOPS · 이상 감지", 2.6, 0, 2.2, 1.6),
      ("SRAM 4 MB", "ECC · 0.9 V", 4.8, 0, 2.0, 1.6), ("모터 제어 DSP ×2", "400 MHz · 전류 루프 32 kHz", 0, 1.6, 2.4, 2.0),
      ("NoC · PMU", "256-bit · 전원 도메인 7", 2.4, 1.6, 2.0, 2.0), ("기능안전 아일랜드", "락스텝 코어 · SIL 3 목표", 4.4, 1.6, 2.4, 2.0),
      ("ADC ×8", "16-bit · 2 MSPS", 0, 3.6, 1.8, 1.6), ("PWM · 인코더 IF", "150 ps · 12채널 / 인코더 4", 1.8, 3.6, 1.6, 1.6),
      ("TSN MAC ×2", "1 Gbps · 시각 동기", 3.4, 3.6, 1.4, 1.6), ("LPDDR4X PHY", "32-bit · 4,266 MT/s", 4.8, 3.6, 2.0, 1.6)]
DW, DH = 6.8 * k, 5.2 * k
box(s, X0 - 0.05, Y0 - 0.05, DW + 0.1, DH + 0.1, line=TXT, lw=1.0)
segs = []
for i in range(1, 34):
    xx = X0 + i * 0.2 * k
    segs += [[(xx, Y0 - 0.05), (xx, Y0 - 0.1)], [(xx, Y0 + DH + 0.05), (xx, Y0 + DH + 0.1)]]
for i in range(1, 26):
    yy = Y0 + i * 0.2 * k
    segs += [[(X0 - 0.05, yy), (X0 - 0.1, yy)], [(X0 + DW + 0.05, yy), (X0 + DW + 0.1, yy)]]
paths(s, segs, G3, 0.5)
for nm, _, x, y, w, h in FP:
    hl = nm.startswith("모터")
    bx, by, bw, bh = X0 + x * k + 0.035, Y0 + y * k + 0.035, w * k - 0.07, h * k - 0.07
    r_ = box(s, bx, by, bw, bh, fill=SUR, line=VIO if hl else G3, lw=1.25 if hl else 0.5)
    if hl:
        set_fill(r_, VIO, alpha=0.16)
    text(s, bx + 0.09, by + 0.09, bw - 0.18, 0.4, [P(nm, T(9.5, WHT, "semi" if hl else "med"), ls=1.1)])
    text(s, bx + 0.09, by + bh - 0.27, bw - 0.18, 0.18, [P(f"{w * h:.2f} mm²", M(7.5, VIO if hl else TXT))])
cline(s, X0 - 0.25, Y0 + DH / 2, X0 + DW + 0.25, Y0 + DH / 2, alpha=0.35)
cline(s, X0 + DW / 2, Y0 - 0.25, X0 + DW / 2, Y0 + DH + 0.25, alpha=0.35)
dim_h(s, X0, X0 + DW, Y0 - 0.34, "6.80", ext=Y0 - 0.12)
dim_v(s, X0 - 0.4, Y0, Y0 + DH, "5.20", ext=X0 - 0.12, gap=True)
text(s, X0, Y0 + DH + 0.2, 4.0, 0.18, [P("TOP VIEW  ·  축척 18 : 1  ·  단위 mm", M(7.5, MUT, spc=1))])
tb = Table(s, 7.15, 2.0, [1.75, 0.85, 0.75, 2.033], [0.32] + [0.31] * 10 + [0.34])
for c_, h_ in enumerate(("블록", "면적 mm²", "비중", "주요 사양")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="r" if c_ in (1, 2) else "l"))
tb.hline(0, G3, 0.75)
for i, (nm, spec, x, y, w, h) in enumerate(FP, start=1):
    hl = nm.startswith("모터")
    a_ = w * h
    tb.cell(i, 0, P(nm, T(9.5, WHT, "semi" if hl else "reg")))
    tb.cell(i, 1, P(f"{a_:.2f}", M(9.5, VIO if hl else TXT), a="r"))
    tb.cell(i, 2, P(f"{a_ / 35.36 * 100:.1f}%", M(9.5, VIO if hl else TXT), a="r"))
    tb.cell(i, 3, P(spec, T(9, TXT)))
    tb.hline(i, BRD, 0.5)
    if hl:
        for c_ in range(4):
            tb.fill(i, c_, VIO_DD)
tb.cell(11, 0, P("합계", T(9.5, WHT, "semi")))
tb.cell(11, 1, P("35.36", M(9.5, WHT), a="r"))
tb.cell(11, 2, P("100.0%", M(9.5, WHT), a="r"))
tb.cell(11, 3, P("6.80 × 5.20 mm · N12", T(9, TXT)))
tb.hline(11, G3, 0.75, side="T")
tb.finalize()
text(s, 7.15, 5.98, 5.383, 0.5, [P([("CPU 부하  ", T(10, MUT)), ("62% → 24%", M(13, WHT, GM5)),
                                    ("   전류 루프를 DSP로 옮긴 뒤", T(10, TXT))])])

# ══ 06 전류 루프 신호 체인 + 시간 예산 ═════════════════════════════════
s = body("전류 루프 한 주기 31.25 μs 가운데 21.75 μs를 쓰고, 9.50 μs(30.4%)를 여유로 남긴다", "§01 / CONTROL LOOP TIMING",
         ("시간 예산은 PVT 시료 36개, 정격 부하 10분 연속 동작 중 구간별 최댓값. 여유 = 주기 − 사용 시간.",
          "로켄 다이내믹스 펌웨어팀 트레이스 분석(2026.11), RJ-7 제어 루프 명세 rev 4"),
         "신호 체인 + 시간 예산 원형. 위는 블록 6개(SoC 내부만 점선 경계), 아래는 1주기를 실측 구간으로 자른 계측 막대다. SEG 표의 값만 바꾸면 막대·치수선·눈금이 함께 움직인다.",
         glow_at="tr")
NAMES.append("loop-timing-budget")
NODES = [("인코더", "21-bit 절대값", False, False), ("ADC ×8", "16-bit · 2 MSPS", True, False),
         ("모터 제어 DSP", "400 MHz ×2", True, True), ("PWM", "150 ps · 12 ch", True, False),
         ("게이트 드라이버", "48 V · 3상", False, False), ("모터", "BLDC 400 W", False, False)]
NW, NH, NY = 1.5, 0.82, 2.5
NG = (11.733 - 6 * NW) / 5
nxs = [0.8 + i * (NW + NG) for i in range(6)]
box(s, nxs[1] - 0.2, 2.12, nxs[3] + NW + 0.2 - (nxs[1] - 0.2), 1.48, line=G3, lw=0.75, dash="dash")
text(s, nxs[1] - 0.08, 2.18, 2.0, 0.18, [P("RJ-7 SoC", M(7.5, MUT, spc=1))])
for i, (nm, sub_, soc, key) in enumerate(NODES):
    box(s, nxs[i], NY, NW, NH, fill=SUR if soc else None, line=VIO if key else G3, lw=1.5 if key else 0.75,
        shape="round", adj=[0.07])
    text(s, nxs[i] + 0.13, NY + 0.1, 0.6, 0.16, [P(f"{i + 1:02d}", M(7.5, VIO))])
    text(s, nxs[i] + 0.13, NY + 0.27, NW - 0.2, 0.27, [P(nm, T(11, WHT, "med"))])
    text(s, nxs[i] + 0.13, NY + 0.56, NW - 0.2, 0.18, [P(sub_, M(7.5, TXT))])
for i, lab in enumerate(("위치", "샘플", "듀티", "게이트", "3상")):
    ln_(s, nxs[i] + NW, NY + NH / 2, nxs[i + 1], NY + NH / 2, VIO, 1.25, tail="triangle")
    text(s, nxs[i] + NW, NY + NH / 2 - 0.24, NG, 0.18, [P(lab, M(7, MUT), a="c")])
fy, c0, c5 = 3.88, nxs[0] + NW / 2, nxs[5] + NW / 2
ln_(s, c5, NY + NH, c5, fy, VIO, 1.0)
ln_(s, c5, fy, c0, fy, VIO, 1.0)
ln_(s, c0, fy, c0, NY + NH, VIO, 1.0, tail="triangle")
box(s, 5.3, fy - 0.11, 2.75, 0.22, fill=BG, inset_tb=0.0, paras=[P("기계 축 회전 → 인코더 위치 피드백", M(7.5, MUT), a="c")], inset=0.02)
text(s, 0.8, 4.2, 9.0, 0.3, [P([("전류 루프 1주기 시간 예산", T(12, WHT, "semi")), ("    단위 μs · PVT 실측 최댓값", T(9.5, MUT))])])
SEG = [("ADC 변환", 2.10, BAR), ("전류 제어 연산", 9.40, VIO), ("위치·속도 제어", 6.25, G4),
       ("PWM 갱신", 0.85, BAR), ("통신 동기", 3.15, G3), ("여유", 9.50, None)]
assert abs(sum(v for _, v, _ in SEG) - 31.25) < 1e-9
KU, BX, BY, BH = 11.0 / 31.25, 0.8, 5.4, 0.38
dim_h(s, BX, BX + 31.25 * KU, 4.8, "31.25 μs  =  1 / 32 kHz", ext=BY - 0.02, st=M(8.5, WHT, spc=0.5))
acc = 0.0
for nm, v, col in SEG:
    xa, xb = BX + acc * KU, BX + (acc + v) * KU
    if col:
        box(s, xa, BY, xb - xa - 0.02, BH, fill=col)
    else:
        box(s, xa, BY, xb - xa, BH, line=TEAL, lw=0.75, dash="dash")
        text(s, xa, BY + 0.06, xb - xa, 0.26, [P([("9.50 μs", M(10, WHT, GM5)), ("   여유 30.4%", T(9, TXT))], a="c")])
    dim_h(s, xa, xb - (0.02 if col else 0), 5.17, f"{v:.2f}", ext=BY - 0.02, st=M(7.5, TXT))
    text(s, (xa + xb) / 2 - 0.6, 6.26, 1.2, 0.2, [P(nm, T(9, WHT if col == VIO else TXT, "med" if col == VIO else "reg"), a="c")])
    acc += v
segs = [[(BX + t * KU, BY + BH + 0.03), (BX + t * KU, BY + BH + (0.11 if t % 5 == 0 else 0.07))] for t in range(32)]
segs.append([(BX + 31.25 * KU, BY + BH + 0.03), (BX + 31.25 * KU, BY + BH + 0.11)])
paths(s, segs, G3, 0.5)
for t in (0, 5, 10, 15, 20, 25):
    text(s, BX + t * KU - 0.25, BY + BH + 0.14, 0.5, 0.15, [P(str(t), M(7, MUT), a="c")])
text(s, BX + 31.25 * KU - 0.3, BY + BH + 0.14, 0.6, 0.15, [P("31.25", M(7, MUT), a="c")])

# ══ 07 패키지 단면 A–A′ ════════════════════════════════════════════════
s = body("FCCSP로 바꿔 패키지 높이를 0.85 mm로 낮추고, 개당 패키지 비용을 $1.25 줄였다", "§01 / PACKAGE SECTION A–A′",
         ("단면은 패키지 중심선(CL)부터 오른쪽 끝까지 절반. 수직·수평 동일 축척. FCCSP 단가 $1.99는 전환 효과 −$1.25와 기판 단가 인상 +$0.14를 합친 값.",
          "로켄 다이내믹스 패키지개발팀 단면 SEM 측정(2026.10), 외주 OSAT 견적 v3"),
         "단면도 원형. 재질마다 해치(몰드 /, 기판 \\)를 다르게 주고, 치수선은 오른쪽(두께)과 위(폭)에 모은다. 층 두께는 build.py의 mm 값으로 계산되므로 값을 바꾸면 도면이 다시 그려진다.",
         glow_at="bl")
NAMES.append("package-cross-section")
XC, KK = 1.8, 2.1
XE = XC + 4.5 * KK
Y_MT = 3.05
Y_DT = Y_MT + 0.15 * KK
Y_DB = Y_DT + 0.25 * KK
Y_ST = Y_DB + 0.06 * KK
Y_SB = Y_ST + 0.21 * KK
Y_BB = Y_SB + 0.18 * KK
DR = XC + 3.4 * KK
text(s, 0.8, 1.85, 7.0, 0.2, [P("SECTION A–A′  ·  축척 53 : 1  ·  단위 mm", M(7.5, MUT, spc=1))])
box(s, XC, Y_MT, XE - XC, Y_ST - Y_MT, fill=SUR, line=G3, lw=0.75)
paths(s, hatch(XC, Y_MT, XE - XC, Y_ST - Y_MT, 0.15, True), BAR, 0.5)
box(s, XC, Y_ST, XE - XC, Y_SB - Y_ST, fill=SUR, line=G3, lw=0.75)
paths(s, hatch(XC, Y_ST, XE - XC, Y_SB - Y_ST, 0.085, False), G3, 0.5)
segs = []
for yy in (Y_ST + 0.07, Y_SB - 0.07):
    xa = XC
    while xa < XE - 0.2:
        segs.append([(xa, yy), (min(xa + 0.78, XE - 0.1), yy)])
        xa += 1.05
paths(s, segs, MUT, 1.25)
BALLS = [XC + d * 0.5 * KK for d in range(1, 9)]
paths(s, [[(bx, Y_ST + 0.07), (bx, Y_SB - 0.07)] for bx in BALLS], MUT, 1.25)
box(s, XC, Y_DB, DR - XC, Y_ST - Y_DB, fill=VIO_DD)
bumps = []
m = 0
while (0.15 * m + 0.075) < 3.3:
    bxc = XC + (0.15 * m + 0.075) * KK
    bumps.append([(bxc - 0.0735, Y_DB), (bxc + 0.0735, Y_DB), (bxc + 0.0735, Y_ST), (bxc - 0.0735, Y_ST)])
    m += 1
paths(s, bumps, None, fill=TXT, closed=True)
poly(s, [(DR, Y_DB - 0.16), (DR, Y_ST), (DR + 0.34, Y_ST)], fill=VIO_D, alpha=0.8)
box(s, XC, Y_DT, DR - XC, Y_DB - Y_DT, fill="24213A", line=VIO, lw=1.0)
text(s, XC + 0.25, Y_DT + 0.13, DR - XC - 0.5, 0.26,
     [P([("B  ", M(9, VIO, GM5)), ("다이 · N12 FinFET · 두께 0.25 mm · 6.80 × 5.20 mm", T(10, WHT, "med"))], a="c")])
for bx in BALLS:
    box(s, bx - 0.315, Y_SB, 0.63, Y_BB - Y_SB, fill=MUT, shape="oval")
    box(s, bx - 0.27, Y_SB - 0.012, 0.54, 0.024, fill=TXT)
box(s, XC + 0.2, Y_MT + 0.05, 4.1, 0.22, fill=SUR, inset=0.04, inset_tb=0.01,
    paras=[P([("A  ", M(8.5, VIO, GM5)), ("몰드 컴파운드(EMC) · 다이 위 덮개 0.15 mm", T(9, TXT))])])
box(s, XC + 0.2, Y_ST + 0.11, 3.6, 0.22, fill=SUR, inset=0.04, inset_tb=0.01,
    paras=[P([("D  ", M(8.5, VIO, GM5)), ("코어리스 기판 2층 · Cu 배선 · 0.21 mm", T(9, TXT))])])
box(s, 9.32, Y_DT - 0.02, 1.78, 0.44, fill=SUR, inset=0.05,
    paras=[P([("C  ", M(8.5, VIO, GM5)), ("Cu 필러 범프", T(9, WHT, "med"))]), P("피치 150 μm · 높이 60 μm", T(8.5, TXT))])
ln_(s, 9.32, Y_DT + 0.2, DR - 0.08, Y_DB + 0.06, TXT, 0.5)
box(s, DR - 0.11, Y_DB + 0.03, 0.06, 0.06, fill=TXT, shape="oval")
cline(s, XC, 2.15, XC, 5.6, alpha=0.7)
text(s, XC - 0.4, 1.98, 0.8, 0.17, [P("CL", M(8, VIO, GM5), a="c")])
dim_h(s, XC, XE, 2.42, "4.50  (바디 9.00의 ½)", ext=(None, Y_MT - 0.04))
dim_h(s, DR, XE, 2.78, "1.10", ext=(Y_DT - 0.04, Y_MT - 0.04))
for yy in (Y_MT, Y_ST, Y_SB, Y_BB):
    ln_(s, XE + 0.05, yy, 12.38, yy, TXT, 0.5)
dim_v(s, 11.6, Y_MT, Y_ST, "0.46")
dim_v(s, 11.6, Y_ST, Y_SB, "0.21")
dim_v(s, 11.6, Y_SB, Y_BB, "0.18")
dim_v(s, 12.3, Y_MT, Y_BB, "0.85", st=M(10, WHT, GM5))
dim_h(s, BALLS[6], BALLS[7], Y_BB + 0.3, "0.50", ext=Y_BB + 0.02)
ln_(s, BALLS[0], Y_BB + 0.02, BALLS[0], Y_BB + 0.3, TXT, 0.5)
text(s, BALLS[0] + 0.08, Y_BB + 0.2, 4.8, 0.2, [P([("E  ", M(8.5, VIO, GM5)), ("솔더 볼 Ø0.30 · 17 × 17 = 289볼 · 피치 0.50", T(9, TXT))])])
tb = Table(s, 0.8, 5.72, [1.45, 1.05, 1.45, 2.0, 2.55], [0.3, 0.33, 0.33])
for c_, h_ in enumerate(("패키지", "높이", "바디", "볼 배열", "개당 패키지 단가")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5)))
tb.hline(0, G3, 0.75)
for r_, row in enumerate((("FCBGA · EVT", "1.32 mm", "12.0 × 12.0", "18 × 18 · 피치 0.65", "$3.10"),
                          ("FCCSP · PVT", "0.85 mm", "9.0 × 9.0", "17 × 17 · 피치 0.50", "$1.99  (−1.25 · +0.14)")), start=1):
    for c_, v in enumerate(row):
        st_ = T(9.5, WHT if r_ == 2 else TXT, "semi" if (r_ == 2 and c_ == 0) else "reg") if c_ in (0, 3) else M(9.5, WHT if r_ == 2 else TXT)
        tb.cell(r_, c_, P(v, st_))
    tb.hline(r_, BRD, 0.5)
tb.finalize()
text(s, 9.75, 5.66, 2.8, 0.2, [P("PACKAGE HEIGHT", M(7.5, MUT, spc=1.5))])
text(s, 9.7, 5.8, 2.85, 0.68, [P([("−35.6", M(38, WHT, GM3, spc=-1)), ("%", T(16, MUT, "light"))], ls=1.0)])
text(s, 9.75, 6.5, 2.8, 0.2, [P("1.32 → 0.85 mm · 관절 모듈 두께 기준", T(8.5, TXT))])

# ══ 08 히어로 차트 — 구동 효율 곡선 ═══════════════════════════════════
s = body("RJ-7 구동 효율은 정격 부하 60%에서 95.6%로, RJ-5보다 4.3%p 높다", "§01 / DRIVE EFFICIENCY",
         ("정격 48 V · 400 W BLDC, 주위 25 °C, 부하점마다 10초 유지 후 측정. 효율축 70% 미만은 생략(≈ 표시).",
          "로켄 다이내믹스 구동시험실, PVT 3개 로트 n=36 평균(2026.11)"),
         "히어로 차트 원형. 네이티브 꺾은선(데이터 편집 가능)이며 플롯 영역을 수동 고정해 오버레이(정격 구간·사양선·치수선·끝 라벨·발광 면)를 좌표로 맞췄다. 데이터를 바꾸면 RJ7/RJ5 배열로 오버레이도 다시 계산한다.",
         glow_at="tl")
NAMES.append("hero-efficiency-curve")
CX0, CY0, CWD, CHT = 0.8, 1.8, 11.733, 4.85
PL = (0.075, 0.07, 0.785, 0.8)
PX, PY, PW, PH = CX0 + PL[0] * CWD, CY0 + PL[1] * CHT, PL[2] * CWD, PL[3] * CHT
xi = lambda i: PX + (i + 0.5) * PW / 10      # 범주 중앙(between) 배치
yv = lambda v: PY + PH * (1 - (v - 70) / 30)
band = box(s, xi(3), PY, xi(7) - xi(3), PH)
set_fill(band, VIO, alpha=0.05)
for xx in (xi(3), xi(7)):
    ln_(s, xx, PY, xx, PY + PH, G3, 0.5, dash="dot")
text(s, xi(3), PY - 0.27, xi(7) - xi(3), 0.2, [P("정격 운전 구간 40–80%  ·  사양 ≥ 94.0%", M(7.5, TXT, spc=0.5), a="c")])
for v in (80, 90, 100):
    ln_(s, PX, yv(v), PX + PW, yv(v), G3, 0.5, dash="dot")
for v in (70, 80, 90, 100):
    text(s, PX - 0.6, yv(v) - 0.09, 0.48, 0.18, [P(str(v), M(8, MUT), a="r")])
text(s, PX - 0.6, PY - 0.3, 1.2, 0.18, [P("효율 %", T(8, MUT))])
area = poly(s, [(xi(i), yv(v)) for i, v in enumerate(RJ7)] + [(xi(9), yv(70)), (xi(0), yv(70))], fill=VIO)
set_fill(area, grad=[(0, VIO, 0.24), (1, VIO, 0.0)], angle=90)
cd = CategoryChartData()
cd.categories = [str(v) for v in range(10, 101, 10)]
cd.add_series("RJ-5", RJ5, number_format="0.0")
cd.add_series("RJ-7", RJ7, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX0), E(CY0), E(CWD), E(CHT), cd).chart
chart_base(ch, 8, MUT, face=GM4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 70, 100
axis_style(ch.category_axis, MUT, 8, line=G3, face=GM4)
_cb = ch._chartSpace.find(".//" + qn("c:valAx")).find(qn("c:crossBetween"))
if _cb is not None:
    _cb.set("val", "midCat")
for ser, col, w in zip(ch.plots[0].series, (MUT, VIO), (1.5, 2.25)):
    ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
    ser.format.line.color.rgb = rgb(col)
    ser.format.line.width = Pt(w)
pk = ch.plots[0].series[1].points[5]
pk.marker.style = XL_MARKER_STYLE.CIRCLE
pk.marker.size = 8
pk.marker.format.fill.solid()
pk.marker.format.fill.fore_color.rgb = rgb(BG)
pk.marker.format.line.color.rgb = rgb(VIO)
pk.marker.format.line.width = Pt(1.75)
chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
ln_(s, xi(3), yv(94.0), xi(7), yv(94.0), TEAL, 1.0, dash="dash")
ln_(s, PX - 0.07, yv(70) + 0.06, PX - 0.01, yv(70) - 0.06, MUT, 0.75)
ln_(s, PX - 0.02, yv(70) + 0.06, PX + 0.04, yv(70) - 0.06, MUT, 0.75)
dim_v(s, xi(5) + 0.24, yv(95.6), yv(91.3), "+4.3%p", ext=(xi(5) + 0.07, xi(5) + 0.07), st=M(12, WHT, GM5))
text(s, xi(5) - 0.8, yv(95.6) - 0.36, 1.6, 0.22, [P([("95.6", M(10, WHT, GM5)), ("  @ 60%", M(8, TXT))], a="c")])
text(s, xi(9) + 0.14, yv(93.9) - 0.12, 1.4, 0.24, [P([("RJ-7  ", T(10.5, VIO, "semi")), ("93.9", M(10.5, WHT))])])
text(s, xi(9) + 0.14, yv(88.7) - 0.12, 1.4, 0.24, [P([("RJ-5  ", T(10.5, MUT, "med")), ("88.7", M(10.5, TXT))])])
text(s, PX + PW - 1.6, PY + PH + 0.28, 1.6, 0.18, [P("부하 · 정격 토크 대비 %", T(8, MUT), a="r")])
rx, ry = xi(5.7), yv(85.2)
text(s, rx, ry, 3.0, 0.18, [P("PEAK EFFICIENCY  ·  RJ-7", M(7.5, MUT, spc=1.5))])
text(s, rx - 0.04, ry + 0.18, 3.0, 0.7, [P([("95.6", M(40, WHT, GM3, spc=-1)), ("%", T(16, MUT, "light"))], ls=1.0)])
text(s, rx, ry + 0.86, 3.0, 0.42, [P("구동 손실 8.7% → 4.4% — 정격 부하에서 손실이 절반으로 줄었다.", T(9, TXT), ls=1.35)])

# ══ 09 전기 사양 대조표 ════════════════════════════════════════════════
s = body("전기 사양 8개 중 7개가 목표 안에 들었고, 대기 전력만 기준보다 0.4 mW 높다", "§01 / ELECTRICAL COMPLIANCE",
         ("사용률 = 측정/한계(≤ 항목) 또는 한계/측정(≥ 항목). 1.0을 넘으면 미충족. 접합 온도는 열저항 실측 기반 환산.",
          "로켄 다이내믹스 특성평가팀, PVT 3개 로트 n=231(2026.11), 대기 전력 n=30"),
         "사양 대조 원형. 네이티브 표에 '사용률 게이지' 열을 도형으로 얹는다(cell_xy로 좌표 계산). 미충족 1행만 바이올렛. 행을 늘리면 행 높이 0.47in을 유지하고 아래 조치 문장을 옮긴다.",
         glow_at="br")
NAMES.append("spec-compliance-table")
SPEC = [("전류 루프 주기", "32 kHz 동작", "μs", "≤ 50.0", "31.25", "37.5%", 31.25 / 50),
        ("전류 루프 대역폭", "−3 dB 기준", "kHz", "≥ 3.5", "4.2", "20.0%", 3.5 / 4.2),
        ("위치 분해능", "절대 인코더", "bit", "≥ 20", "21", "+1 bit", 20 / 21),
        ("구동 효율", "정격 60% 부하", "%", "≥ 94.0", "95.6", "+1.6%p", 94.0 / 95.6),
        ("소비 전력", "정격 · Ta 25 °C", "W", "≤ 2.0", "1.8", "10.0%", 1.8 / 2.0),
        ("접합 온도", "정격 · Ta 55 °C", "°C", "≤ 105.0", "97.4", "7.6 °C", 97.4 / 105),
        ("필드버스 동기 지터", "TSN 1 Gbps", "ns", "≤ 100", "38", "62.0%", 38 / 100),
        ("대기 전력", "RTC 도메인만 동작", "mW", "≤ 12.0", "12.4", "−0.4 mW", 12.4 / 12.0)]
CWS9 = [0.45, 1.85, 1.95, 0.6, 1.0, 1.1, 1.05, 2.35, 1.383]
tb = Table(s, 0.8, 1.95, CWS9, [0.36] + [0.47] * 8)
for c_, h_ in enumerate(("#", "항목", "조건", "단위", "목표", "측정 PVT", "마진", "사용률  0 ─── 1.0 한계", "판정")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="r" if c_ in (4, 5, 6) else "l"))
tb.hline(0, G3, 0.75)
for i, (nm, cond, unit, tgt, meas, mg, u) in enumerate(SPEC, start=1):
    bad = u > 1
    tb.cell(i, 0, P(f"{i:02d}", M(8, VIO if bad else MUT)))
    tb.cell(i, 1, P(nm, T(10, WHT, "semi" if bad else "med")))
    tb.cell(i, 2, P(cond, T(9, TXT)))
    tb.cell(i, 3, P(unit, T(9, MUT)))
    tb.cell(i, 4, P(tgt, M(9.5, TXT), a="r"))
    tb.cell(i, 5, P(meas, M(11, VIO if bad else WHT, GM5), a="r"))
    tb.cell(i, 6, P(mg, M(9.5, VIO if bad else TXT), a="r"))
    tb.cell(i, 8, P("미충족" if bad else "충족", T(9.5, VIO if bad else TXT, "semi" if bad else "reg")))
    tb.hline(i, BRD, 0.5)
    gx, gy, gw9, gh = tb.cell_xy(i, 7)
    g0, g1 = gx + 0.15, gx + gw9 - 0.25
    sc9 = lambda v: g0 + (g1 - g0) * v / 1.25
    segs = [[(g0, gy + gh / 2 + 0.06), (g1, gy + gh / 2 + 0.06)]]
    segs += [[(sc9(t / 10), gy + gh / 2 + 0.06), (sc9(t / 10), gy + gh / 2 + (0.11 if t % 5 == 0 else 0.085))] for t in range(13)]
    paths(s, segs, G3, 0.5)
    ln_(s, sc9(1.0), gy + gh / 2 - 0.1, sc9(1.0), gy + gh / 2 + 0.12, TEAL, 1.0)
    box(s, sc9(min(u, 1.25)) - 0.025, gy + gh / 2 - 0.08, 0.05, 0.14, fill=VIO if bad else WHT)
tb.finalize()
box(s, 0.8, 6.3, 0.42, 0.24, line=VIO, lw=0.75, paras=[P("C1", M(8, VIO, GM5), a="c")], inset=0.02)
text(s, 1.32, 6.3, 10.0, 0.26, [P([("08 조치  ", T(10, WHT, "semi")),
                                   ("FW 1.4.2 — RTC 도메인 클럭 게이팅. 시뮬레이션 11.6 mW, 실측 검증 12.23 마감(판정 조건 C1)", T(10, TXT))])])

# ══ 10 임팩트 — 31.25 μs (바이올렛 색면) ═════════════════════════════
s = D.slide(L4, notes=f"[{L4}] 임팩트 원형. 바이올렛 색면 위 240pt 모노 숫자 하나와 9~20pt 캡션만 둔다. 덱에서 이 색면은 1장만 쓴다. "
                     "숫자·단위·치수선 라벨을 함께 바꾸고, 숫자 폭이 바뀌면 치수선 끝점(gw)을 다시 계산한다.")
NAMES.append("impact-loop-period")
bg(s, color=VIO)
text(s, 0.8, 0.72, 6.0, 0.2, [P("CURRENT LOOP PERIOD  ·  RJ-7", M(9, BG, GM5, spc=3))])
BIG = M(240, BG, GM3, spc=-12)
text(s, 0.6, 1.25, 10.6, 4.4, [P("31.25", BIG)], wrap=False)
gwb = text_fit_w([P("31.25", BIG)])
gtop10 = 1.25 + (BASE_G - 0.71) * 240 / 72
dim_h(s, 0.78, 0.6 + gwb - 0.2, gtop10 - 0.3, "1 / 32 kHz", c=BG, ext=gtop10 - 0.05, st=M(10, BG, GM5, spc=1))
text(s, 0.6 + gwb + 0.05, 1.25 + BASE_G * 240 / 72 - ASC_P * 72 / 72, 2.0, 1.25, [P("μs", T(72, BG, "light"), ls=1.0)])
text(s, 0.8, 5.55, 9.0, 0.4, [P("전류 루프 한 주기. RJ-7은 1초에 32,000번 모터 전류를 다시 계산한다.", T(20, BG, "med", spc=-0.4))])
text(s, 0.8, 6.0, 9.0, 0.3, [P("RJ-5(8 kHz · 125 μs)보다 4배 빠르고, 그중 30.4%는 여유로 남긴다.", T(12.5, VIO_DD))])
p_ = ticks(s, 0.8, 12.533, 6.85, step=0.25, major=1.0, c=BG, down=False)
line_alpha(p_, 0.5)
text(s, 10.5, 6.98, 2.033, 0.2, [P("SHEET 10  ·  §01", M(7.5, VIO_DD, spc=1), a="r")])

# ══ 11 간지 02 ═════════════════════════════════════════════════════════
section("02", ["공정이 수율을", "내는가"], "수율 · 신뢰성 — 로트 8개의 수율, 불량 다이 135개의 위치와 유형, 신뢰성 시험 6종을 본다.",
        [("12", "웨이퍼 수율 맵"), ("13", "로트별 수율 추이"), ("14", "불량 파레토와 대책"), ("15", "신뢰성 시험 6종")],
        "SHEET 12 — 15", (1.5, -1.6),
        "간지 원형(02). 01과 같은 문법에 글로우만 오른쪽 위로 옮겼다. 번호·제목·시트 목록·치수선 라벨을 교체한다.", "section-02")

# ══ 12 웨이퍼 수율 맵 ═════════════════════════════════════════════════
s = body("불량 다이 135개 중 56개(41.5%)가 가장자리 12 mm 링에 있다 — 전체 다이의 11.1%만 놓인 구역이다",
         "§02 / WAFER YIELD MAP",
         ("가장자리 3 mm 제외 후 완전 다이만 집계(GDPW 1,826). 구역 경계 r = 50 · 100 · 135 · 147 mm. 대표 웨이퍼 W14 수율 = 로트 L08 평균.",
          "로켄 다이내믹스 수율공학팀 웨이퍼 소트 데이터, L08 · W14(2026.11)"),
         "웨이퍼 맵 쇼피스. 다이 격자·불량 다이·구역 링이 모두 네이티브 도형이며 build.py의 CELLS·FAILS로 생성한다. 오른쪽 큰 숫자와 구역 표는 같은 데이터에서 계산한 값이다.",
         glow_at=None)
NAMES.append("wafer-yield-map")
WX, WY, WRR = 3.35, 4.22, 2.2
glow(s, WX, WY, 3.4, a=0.2)
kw = wafer(s, WX, WY, WRR)
dim_h(s, WX - WRR, WX + WRR, 1.85, "Ø 300.00", ext=WY - 0.06, st=M(8.5, TXT, spc=0.5))
for z, rmm in (("A", 25), ("B", 75), ("C", 117.5), ("D", 141)):
    px_, py_ = WX + rmm * kw * math.cos(math.radians(40)), WY - rmm * kw * math.sin(math.radians(40))
    box(s, px_ - 0.09, py_ - 0.09, 0.18, 0.18, fill=BG, line=G3, lw=0.5, paras=[P(z, M(7.5, WHT), a="c")], inset=0, inset_tb=0)
box(s, 0.8, 6.58, 0.1, 0.075, fill=VIO)
text(s, 0.97, 6.52, 5.3, 0.2, [P("불량 다이 135  ·  D 구역 7–9시 방향 집중 — 베벨 식각 불균일 의심", T(8.5, TXT))])
text(s, 6.45, 1.98, 6.0, 0.2, [P("W14  ·  LOT L08  ·  PVT", M(8, VIO, spc=2))])
text(s, 6.38, 2.1, 6.0, 1.6, [P([("92.6", M(104, WHT, GM3, spc=-4)), ("%", T(34, MUT, "light"))], ls=0.92)])
text(s, 6.45, 3.62, 6.0, 0.26, [P([("양호 다이 ", T(11, TXT)), ("1,691", M(11, WHT, GM5)), (" / 총 ", T(11, TXT)),
                                   ("1,826", M(11, WHT, GM5)), ("  ·  불량 ", T(11, TXT)), ("135", M(11, VIO, GM5))])])
tb = Table(s, 6.45, 4.25, [0.75, 1.3, 0.95, 0.95, 1.05, 1.083], [0.34, 0.36, 0.36, 0.36, 0.36, 0.38])
for c_, h_ in enumerate(("구역", "반경 mm", "다이", "불량", "불량 비중", "수율")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="l" if c_ < 2 else "r"))
tb.hline(0, G3, 0.75)
for i, (z, rr) in enumerate((("A", "0–50"), ("B", "50–100"), ("C", "100–135"), ("D", "135–147")), start=1):
    n, f_ = ZONE_N[z], FAIL_N[z]
    hl = z == "D"
    vals = (z, rr, f"{n:,}", f"{f_}", f"{f_ / 135 * 100:.1f}%", f"{(n - f_) / n * 100:.1f}%")
    for c_, v in enumerate(vals):
        st_ = M(9.5, VIO if (hl and c_ >= 3) else (WHT if c_ == 0 else TXT), GM5 if (hl and c_ >= 3) else None)
        tb.cell(i, c_, P(v, st_, a="l" if c_ < 2 else "r"))
        if hl:
            tb.fill(i, c_, VIO_DD)
    tb.hline(i, BRD, 0.5)
for c_, v in enumerate(("합계", "", f"{GDPW:,}", "135", "100.0%", f"{GOOD / GDPW * 100:.1f}%")):
    tb.cell(5, c_, P(v, M(9.5, WHT, GM5) if c_ else T(9.5, WHT, "semi"), a="l" if c_ < 2 else "r"))
tb.hline(5, G3, 0.75, side="T")
tb.finalize()

# ══ 13 로트별 수율 추이 ═══════════════════════════════════════════════
s = body("수율은 로트 8개를 거치며 68.9%에서 92.6%로 23.7%p 올라, 양산 기준 92.0%를 넘었다", "§02 / LOT YIELD TREND",
         ("로트당 웨이퍼 25장 평균 소트 수율. 단계 구간은 EVT 13주 · DVT 17주 · PVT 11주. 개선 기여는 직전 로트 대비 차이.",
          "로켄 다이내믹스 수율공학팀 로트 추적 DB(2026.03–2026.12)"),
         "로트 추이 원형. 네이티브 세로 막대(값 라벨은 계열 수준)에 기준선·증가 치수선·단계 구간선을 bar_geom 좌표로 얹었다. 마지막 로트만 바이올렛. 로트가 늘면 GAP·VMAX를 유지하고 단계 구간 인덱스만 고친다.",
         glow_at="tr")
NAMES.append("lot-yield-trend")
CX0, CY0, CWD, CHT = 0.8, 1.95, 8.1, 4.2
PL = (0.02, 0.1, 0.88, 0.74)
GAP = 60
cd = CategoryChartData()
cd.categories = [f"L{i:02d}" for i in range(1, 9)]
cd.add_series("수율", LOTS, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX0), E(CY0), E(CWD), E(CHT), cd).chart
chart_base(ch, 9, MUT, face=GM4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
axis_style(ch.category_axis, TXT, 9, line=G3, face=GM4)
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, BAR)
for i, col in enumerate([BAR, BAR, G3, G3, G3, MUT, MUT, VIO]):
    fill_of(ser.points[i].format, col)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(9)
dl.font.color.rgb = rgb(TXT)
dl.font.name = "Geist Mono"
chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
cc, bw, vy, (BXp, BYp, BWp, BHp) = bar_geom(CX0, CY0, CWD, CHT, PL, 8, GAP, 100)
ln_(s, BXp, vy(92.0), BXp + BWp + 0.1, vy(92.0), TEAL, 1.0, dash="dash")
text(s, BXp, vy(92.0) - 0.24, 2.0, 0.18, [P("양산 기준 92.0%", M(7.5, TXT, spc=0.5))])
ln_(s, cc(0) + bw / 2, vy(68.9), cc(7) + bw / 2 + 0.36, vy(68.9), G3, 0.5, dash="dot")
dim_v(s, cc(7) + bw / 2 + 0.3, vy(92.6), vy(68.9), "+23.7%p", ext=(cc(7) + bw / 2 + 0.02, None), st=M(12, WHT, GM5))
for a_, b_, lab in ((0, 1, "EVT · 13주"), (2, 4, "DVT · 17주"), (5, 7, "PVT · 11주")):
    dim_h(s, cc(a_) - bw / 2, cc(b_) + bw / 2, 6.42, lab, ext=6.24, st=M(8, TXT, spc=0.5))
text(s, 9.45, 1.98, 3.0, 0.2, [P("YIELD STEPS", M(8, VIO, spc=2))])
for j, (d_, lots, why) in enumerate((("+6.2", "L02 → L03", "노광 초점 보정 — 비아 오픈 불량 절반으로"),
                                      ("+4.5", "L05 → L06", "CMP 레시피 변경 — 메탈 브리지 41% 감소"),
                                      ("+2.7", "L06 → L07", "엣지 비드 제거 폭 2.0 → 1.5 mm"))):
    yy = 2.32 + j * 1.18
    ln_(s, 9.45, yy, 12.533, yy, BRD, 0.75)
    text(s, 9.42, yy + 0.1, 2.0, 0.55, [P([(d_, M(28, WHT, GM3, spc=-1)), ("%p", T(11, MUT))])])
    text(s, 11.3, yy + 0.2, 1.233, 0.18, [P(lots, M(7.5, MUT), a="r")])
    text(s, 9.45, yy + 0.72, 3.08, 0.36, [P(why, T(9.5, TXT), ls=1.3)])
ln_(s, 9.45, 2.32 + 3 * 1.18, 12.533, 2.32 + 3 * 1.18, BRD, 0.75)
text(s, 9.45, 2.32 + 3 * 1.18 + 0.1, 3.08, 0.4, [P("나머지 +10.3%p는 로트마다 쌓인 소폭 개선의 합이다.", T(9, MUT), ls=1.3)])

# ══ 14 불량 파레토 + 대책 ═════════════════════════════════════════════
s = body("불량 135개 중 파티클과 메탈 브리지가 85개(63.0%)이고, 두 대책을 끝내면 수율은 94.1%까지 오른다",
         "§02 / DEFECT PARETO",
         ("W14 불량 다이 135개 전수 분류(광학 검사 + 전기 시험 교차). 회수 다이는 대책 적용 시뮬레이션 기준 웨이퍼당 값.",
          "로켄 다이내믹스 수율공학팀 결함 분석 보고 YE-2611(2026.12)"),
         "파레토 원형. 네이티브 가로 막대(위가 1위)와 누적 % 열, 상위 그룹 치수선을 둔다. 오른쪽은 대책 표와 '큰 숫자 + 근거'. 유형이 바뀌면 PARETO 배열을 고치고 누적 %는 자동 계산된다.",
         glow_at="bl")
NAMES.append("defect-pareto")
CX0, CY0, CWD, CHT = 0.8, 2.15, 5.3, 3.4
PL = (0.3, 0.02, 0.6, 0.96)
GAP = 45
cd = CategoryChartData()
cd.categories = [n for n, _ in PARETO]
cd.add_series("불량 다이", [v for _, v in PARETO], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX0), E(CY0), E(CWD), E(CHT), cd).chart
chart_base(ch, 9, TXT, face="reg", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 55
axis_style(ch.category_axis, TXT, 10, line=G3, face="reg")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, G3)
for i in range(5):
    fill_of(ser.points[i].format, VIO if i < 2 else G3)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(9.5)
dl.font.color.rgb = rgb(WHT)
dl.font.name = "Geist Mono"
chart_fonts(ch, ea="Pretendard", latin="Pretendard")
rc, bh_, vx, (BXp, BYp, BWp, BHp) = bar_geom(CX0, CY0, CWD, CHT, PL, 5, GAP, 55, horizontal=True)
text(s, 6.15, 1.92, 0.8, 0.18, [P("누적 %", M(7.5, MUT), a="r")])
cum = 0
for i, (_, v) in enumerate(PARETO):
    cum += v
    text(s, 6.15, rc(i) - 0.1, 0.8, 0.2, [P(f"{cum / 135 * 100:.1f}", M(9, WHT if i < 2 else TXT), a="r")])
dim_v(s, 7.15, rc(0) - bh_ / 2, rc(1) + bh_ / 2, "85개\n63.0%", st=M(10, WHT, GM5))
text(s, 0.8, 1.92, 3.0, 0.18, [P("불량 유형  ·  다이 수", M(7.5, MUT, spc=0.5))])
tb = Table(s, 7.95, 1.95, [1.05, 2.05, 0.85, 0.633], [0.34, 0.62, 0.62, 0.62])
for c_, h_ in enumerate(("유형", "대책", "완료", "회수")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="r" if c_ == 3 else "l"))
tb.hline(0, G3, 0.75)
for r_, row in enumerate((("파티클", "엣지 세정 노즐 교체, FOUP 질소 퍼지", "01.08", "−20"),
                          ("메탈 브리지", "CMP 패드 교체 주기 1,200 → 900매", "01.15", "−8"),
                          ("비아 오픈", "식각 종료점 재설정 검토", "02월", "미정")), start=1):
    tb.cell(r_, 0, P(row[0], T(10, WHT, "med")))
    tb.cell(r_, 1, P(row[1], T(9, TXT), ls=1.25))
    tb.cell(r_, 2, P(row[2], M(9, TXT)))
    tb.cell(r_, 3, P(row[3], M(10, VIO if r_ < 3 else MUT, GM5), a="r"))
    tb.hline(r_, BRD, 0.5)
tb.finalize()
text(s, 7.95, 4.55, 4.5, 0.2, [P("EXPECTED YIELD  ·  W14 기준", M(7.5, MUT, spc=1.5))])
_a = M(34, TXT, GM3, spc=-1)
_wa = text_fit_w([P("92.6", _a)])
text(s, 7.9, 4.86, _wa + 0.2, 0.62, [P("92.6", _a, ls=1.0)])
text(s, 7.9 + _wa + 0.12, 4.98, 0.5, 0.42, [P("→", T(20, MUT, "light"), ls=1.0)])
text(s, 7.9 + _wa + 0.6, 4.72, 3.2, 0.78, [P([("94.1", M(44, WHT, GM3, spc=-1)), ("%", T(18, MUT, "light"))], ls=1.0)])
text(s, 7.95, 5.62, 4.58, 0.5, [P([("웨이퍼당 양호 다이 ", T(10, TXT)), ("1,691 → 1,719", M(10, WHT)), ("(+28). 두 대책 모두 G4 이후 첫 양산 로트에 적용한다.", T(10, TXT))], ls=1.4)])

# ══ 15 신뢰성 시험 ═══════════════════════════════════════════════════
s = body("신뢰성 시험 6종 중 5종을 불량 0으로 마쳤고, HTSL은 672시간째 불량 0이다", "§02 / RELIABILITY QUALIFICATION",
         ("시험 조건은 JEDEC 표준 절차 준용. 표본은 PVT 3개 로트에서 균등 추출. HTSL 1,000 h 도달 예정 2026.12.25.",
          "로켄 다이내믹스 신뢰성팀 시험 대장 RQ-26-07(2026.12.11 기준)"),
         "신뢰성 원형. 네이티브 표의 '진행' 열에 계측 눈금 막대를 얹어 시간·사이클 진척을 보인다. 진행 중 항목만 바이올렛. 표 아래는 큰 숫자(불량 0) + 근거 한 줄이다.",
         glow_at="tr")
NAMES.append("reliability-matrix")
REL = [("HTOL", "125 °C · 1.32 V 동적 구동", "1,000 h", "3 × 77", 1.0, "1,000 / 1,000 h"),
       ("TC", "−55 ↔ 125 °C", "1,000 cyc", "3 × 77", 1.0, "1,000 / 1,000 cyc"),
       ("uHAST", "130 °C · 85 %RH · 무바이어스", "96 h", "3 × 77", 1.0, "96 / 96 h"),
       ("HTSL", "150 °C 고온 보관", "1,000 h", "3 × 45", 0.672, "672 / 1,000 h"),
       ("ESD", "HBM ±2 kV · CDM ±500 V", "무손상", "3 × 10", 1.0, "완료"),
       ("래치업", "±100 mA · 125 °C", "무발생", "3 × 6", 1.0, "완료")]
tb = Table(s, 0.8, 1.95, [1.1, 2.55, 1.05, 1.0, 0.7, 3.6, 1.733], [0.36] + [0.55] * 6)
for c_, h_ in enumerate(("시험", "조건", "기준", "표본", "불량", "진행", "판정")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="r" if c_ in (3, 4) else "l"))
tb.hline(0, G3, 0.75)
for i, (nm, cond, crit, n_, prog, plab) in enumerate(REL, start=1):
    run = prog < 1
    tb.cell(i, 0, P(nm, M(10.5, VIO if run else WHT, GM5)))
    tb.cell(i, 1, P(cond, T(9.5, TXT)))
    tb.cell(i, 2, P(crit, M(9, TXT)))
    tb.cell(i, 3, P(n_, M(9, TXT), a="r"))
    tb.cell(i, 4, P("0", M(10.5, WHT, GM5), a="r"))
    tb.cell(i, 6, P("진행 중 · 12.25" if run else "합격", T(9.5, VIO if run else TXT, "semi" if run else "reg")))
    tb.hline(i, BRD, 0.5)
    gx, gy, gw15, gh = tb.cell_xy(i, 5)
    g0, g1, ym = gx + 0.12, gx + 2.3, gy + gh / 2
    segs = [[(g0, ym + 0.07), (g1, ym + 0.07)]] + [[(g0 + (g1 - g0) * t / 10, ym + 0.07), (g0 + (g1 - g0) * t / 10, ym + (0.13 if t % 5 == 0 else 0.1))] for t in range(11)]
    paths(s, segs, G3, 0.5)
    box(s, g0, ym - 0.03, (g1 - g0) * prog, 0.07, fill=VIO if run else G4)
    if run:
        box(s, g0 + (g1 - g0) * prog, ym - 0.03, (g1 - g0) * (1 - prog), 0.07, line=VIO, lw=0.5, dash="dot")
    text(s, g1 + 0.1, ym - 0.1, 1.15, 0.2, [P(plab, M(8, VIO if run else TXT))])
tb.finalize()
text(s, 0.75, 5.55, 1.5, 1.25, [P("0", T(76, WHT, "thin"), ls=0.95)])
text(s, 2.05, 5.86, 4.5, 0.3, [P("불량 / 시험 876개", T(14, WHT, "semi"))])
text(s, 2.05, 6.2, 5.0, 0.26, [P("HTOL·TC·uHAST 693개 + HTSL 135개 + ESD 30개 + 래치업 18개", M(8.5, TXT))])
box(s, 7.75, 5.98, 0.42, 0.24, line=VIO, lw=0.75, paras=[P("C2", M(8, VIO, GM5), a="c")], inset=0.02)
text(s, 8.27, 5.95, 4.3, 0.55, [P("HTSL 1,000 h 도달 12.25 → 판정 보고 12.28. 불량 1개라도 나오면 G4를 연기하고 고장 분석 후 재판정한다.", T(9.5, TXT), ls=1.4)])

# ══ 16 간지 03 ═════════════════════════════════════════════════════════
section("03", ["원가가 목표에", "드는가"], "원가 · 양산 — 개당 원가 $9.47 → $6.52의 구성과 2027년 1분기 양산 램프를 확인한다.",
        [("17", "개당 원가 워터폴"), ("18", "양산 일정과 램프"), ("19", "판정 요청과 결재")],
        "SHEET 17 — 19", (-1.8, -1.2),
        "간지 원형(03). 글로우를 왼쪽 위로 옮겨 세 간지가 서로 다른 빛을 갖게 했다. 번호·제목·시트 목록·치수선 라벨을 교체한다.", "section-03")

# ══ 17 원가 워터폴 ═══════════════════════════════════════════════════
s = body("개당 원가는 $9.47에서 $6.52로 31.2% 내려갔고, 가장 큰 몫은 수율 개선(−$1.26)이다", "§03 / UNIT COST BRIDGE",
         ("다이 원가 = 웨이퍼 $6,200 ÷ 양호 다이(1,826 × 68.9% = 1,258 → 1,691). 테스트 = $0.45/s × 3.2 s → 1.9 s. 연 120만 개 기준.",
          "로켄 다이내믹스 원가기획팀 BOM 모델 v9, 파운드리·OSAT 견적(2026.11)"),
         "워터폴 원형. 네이티브 누적 막대(투명 기준 계열 + 값 계열). 값 라벨·점선 커넥터·목표선·총 절감 치수선은 bar_geom 좌표의 오버레이라 값이 바뀌면 함께 옮긴다. 최대 요인 1개만 바이올렛.",
         glow_at="tl")
NAMES.append("cost-waterfall")
WF = [("EVT 원가", 0, 9.47, "9.47"), ("수율 개선", 8.21, 1.26, "−1.26"), ("패키지 전환", 6.96, 1.25, "−1.25"),
      ("기판 단가", 6.96, 0.14, "+0.14"), ("테스트 단축", 6.52, 0.58, "−0.58"), ("PVT 원가", 0, 6.52, "6.52")]
CX0, CY0, CWD, CHT = 0.8, 1.95, 7.9, 4.35
PL = (0.02, 0.1, 0.9, 0.76)
GAP, VMAX = 55, 10.5
cd = CategoryChartData()
cd.categories = [w[0] for w in WF]
cd.add_series("기준", [w[1] for w in WF], number_format="0.00")
cd.add_series("값", [w[2] for w in WF], number_format="0.00")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX0), E(CY0), E(CWD), E(CHT), cd).chart
chart_base(ch, 9, TXT, face="reg", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, VMAX
axis_style(ch.category_axis, TXT, 9.5, line=G3, face="reg")
pl = ch.plots[0]
pl.gap_width, pl.overlap = GAP, 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
for i, (col, lc) in enumerate(((G4, None), (VIO, None), (None, MUT), (BAR, G3), (None, MUT), (G4, None))):
    fill_of(sv.points[i].format, col, line=lc, lw=0.75)
chart_fonts(ch, ea="Pretendard", latin="Pretendard")
cc, bw, vy, (BXp, BYp, BWp, BHp) = bar_geom(CX0, CY0, CWD, CHT, PL, 6, GAP, VMAX)
for i, (nm, b_, v, lab) in enumerate(WF):
    top = vy(b_ + v)
    colr = VIO if i == 1 else (WHT if i in (0, 5) else TXT)
    text(s, cc(i) - 0.5, top - 0.26, 1.0, 0.2, [P(lab, M(10, colr, GM5 if i in (0, 1, 5) else None), a="c")])
lv = [9.47, 8.21, 6.96, 7.10, 6.52]
for i in range(5):
    ln_(s, cc(i) + bw / 2, vy(lv[i]), cc(i + 1) - bw / 2, vy(lv[i]), MUT, 0.5, dash="dot")
ln_(s, BXp, vy(6.80), BXp + BWp, vy(6.80), TEAL, 1.0, dash="dash")
text(s, cc(1) - bw / 2, vy(6.80) + 0.04, 1.6, 0.18, [P("목표 ≤ $6.80", M(7.5, TXT, spc=0.5))])
dim_v(s, cc(5) + bw / 2 + 0.22, vy(9.47), vy(6.52), "−2.95\n−31.2%", ext=(cc(0) + bw / 2 + 0.05, cc(5) + bw / 2 + 0.02), st=M(10.5, WHT, GM5))
text(s, 9.55, 1.98, 3.0, 0.2, [P("UNIT COST REDUCTION", M(7.5, MUT, spc=1.5))])
text(s, 9.5, 2.12, 3.1, 0.95, [P([("31.2", M(56, WHT, GM3, spc=-2)), ("%", T(22, MUT, "light"))], ls=0.95)])
text(s, 9.55, 3.08, 3.0, 0.22, [P("EVT → PVT · 개당 USD", T(9.5, TXT))])
tb = Table(s, 9.55, 3.5, [1.05, 0.95, 0.983], [0.3, 0.32, 0.32, 0.32, 0.34])
for c_, h_ in enumerate(("항목", "EVT", "PVT")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5), a="l" if c_ == 0 else "r"))
tb.hline(0, G3, 0.75)
for r_, (a_, e_, p_) in enumerate((("다이", "4.93", "3.67"), ("패키지", "3.10", "1.99"), ("테스트", "1.44", "0.86")), start=1):
    tb.cell(r_, 0, P(a_, T(9.5, TXT)))
    tb.cell(r_, 1, P(e_, M(9.5, TXT), a="r"))
    tb.cell(r_, 2, P(p_, M(9.5, VIO if r_ == 1 else WHT), a="r"))
    tb.hline(r_, BRD, 0.5)
for c_, v in enumerate(("합계", "9.47", "6.52")):
    tb.cell(4, c_, P(v, T(9.5, WHT, "semi") if c_ == 0 else M(9.5, WHT, GM5), a="l" if c_ == 0 else "r"))
tb.hline(4, G3, 0.75, side="T")
tb.finalize()
text(s, 9.55, 5.25, 2.98, 0.9, [P("목표 $6.80 대비 $0.28 여유. 수율이 92.0%로 내려가도 다이 원가는 $3.69로, 목표 안에 머문다.", T(9, TXT), ls=1.4)])

# ══ 18 양산 일정 ═════════════════════════════════════════════════════
s = body("PVT를 12월 11일에 닫고 2027년 1월 18일 양산을 시작해, 1분기에 웨이퍼 720장을 투입한다", "§03 / MP SCHEDULE",
         ("주 단위 눈금은 월요일. 램프 블록 높이 = 월 투입 웨이퍼 수. 양호 다이 수는 L08 수율 92.6% 적용.",
          "로켄 다이내믹스 생산관리팀 양산 계획 MP-27Q1 rev 2, 파운드리 웨이퍼 할당 확약(2026.12)"),
         "일정 원형. 월·주 눈금자 위에 단계 막대와 기간 치수선, 게이트 마름모, '오늘' 바이올렛 선을 둔다. 날짜는 DAY() 좌표 함수로 계산하므로 날짜만 바꾸면 막대·치수선이 따라간다.",
         glow_at="br")
NAMES.append("mp-schedule")
T0, T1 = dt.date(2026, 3, 1), dt.date(2027, 4, 1)
TX0, TX1 = 2.75, 12.533
DAY = lambda d: TX0 + (d - T0).days * (TX1 - TX0) / (T1 - T0).days
mstarts = [dt.date(2026 + (m - 1) // 12, (m - 1) % 12 + 1, 1) for m in range(3, 17)]
segs = [[(TX0, 2.22), (TX1, 2.22)]] + [[(DAY(d), 2.22), (DAY(d), 2.32)] for d in mstarts]
d = dt.date(2026, 3, 2)
while d < T1:
    segs.append([(DAY(d), 2.22), (DAY(d), 2.26)])
    d += dt.timedelta(days=7)
paths(s, segs, G3, 0.5)
for a_, b_ in zip(mstarts[:-1], mstarts[1:]):
    text(s, DAY(a_), 1.98, DAY(b_) - DAY(a_), 0.18, [P(str(a_.month), M(8, TXT), a="c")])
text(s, DAY(mstarts[0]) + 0.02, 1.8, 0.6, 0.16, [P("2026", M(7, MUT))])
text(s, DAY(dt.date(2027, 1, 1)) + 0.02, 1.8, 0.6, 0.16, [P("2027", M(7, MUT))])
GATES = [("G1", dt.date(2026, 5, 29)), ("G2", dt.date(2026, 9, 25)), ("G3", dt.date(2026, 12, 11)), ("G4", dt.date(2027, 1, 18))]
for g, d in GATES:
    now = g == "G3"
    xg = DAY(d)
    ln_(s, xg, 2.6, xg, 6.25, VIO if now else G3, 1.0 if now else 0.5, dash=None if now else "dot")
    box(s, xg - 0.065, 2.44, 0.13, 0.13, fill=VIO if now else BG, line=VIO if now else TXT, lw=0.75, shape="diamond")
    text(s, xg + 0.1, 2.41, 0.9, 0.18, [P(f"{g} {d:%m.%d}", M(7.5, VIO if now else TXT))])
text(s, DAY(GATES[2][1]) - 1.6, 6.27, 1.55, 0.18, [P("오늘 · PRR", M(7.5, VIO), a="r")])
PH_ = [("EVT", "03.02 – 05.29", dt.date(2026, 3, 2), dt.date(2026, 5, 29), BAR, "13주"),
       ("DVT", "06.01 – 09.25", dt.date(2026, 6, 1), dt.date(2026, 9, 25), G3, "17주"),
       ("PVT", "09.28 – 12.11", dt.date(2026, 9, 28), dt.date(2026, 12, 11), G4, "11주")]
for j, (nm, rng_, a_, b_, col, wk) in enumerate(PH_):
    yr = 2.85 + j * 0.68
    text(s, 0.8, yr + 0.14, 1.8, 0.26, [P(nm, T(11, WHT, "med"))])
    text(s, 0.8, yr + 0.4, 1.8, 0.18, [P(rng_, M(7.5, MUT))])
    box(s, DAY(a_), yr + 0.32, DAY(b_) - DAY(a_), 0.2, fill=col, line=G3, lw=0.5)
    dim_h(s, DAY(a_), DAY(b_), yr + 0.16, wk, ext=yr + 0.3, st=M(7.5, TXT))
yr = 2.85 + 3 * 0.68
text(s, 0.8, yr + 0.14, 1.8, 0.26, [P("조건 해소", T(11, WHT, "med"))])
text(s, 0.8, yr + 0.4, 1.8, 0.18, [P("C1 · C2", M(7.5, MUT))])
for jj, (lab, d_end) in enumerate((("C1 대기 전력 FW 패치 · 12.23", dt.date(2026, 12, 23)),
                                   ("C2 HTSL 1,000 h 보고 · 12.28", dt.date(2026, 12, 28)))):
    yy = yr + 0.18 + jj * 0.24
    box(s, DAY(GATES[2][1]), yy, DAY(d_end) - DAY(GATES[2][1]), 0.12, line=VIO, lw=0.75)
    text(s, DAY(d_end) + 0.08, yy - 0.04, 2.6, 0.2, [P(lab, T(8.5, TXT))])
yr = 2.85 + 4 * 0.68
text(s, 0.8, yr + 0.14, 1.8, 0.26, [P("양산 램프", T(11, WHT, "med"))])
text(s, 0.8, yr + 0.4, 1.8, 0.18, [P("01.18 – 03.31", M(7.5, MUT))])
for a_, b_, n_ in ((dt.date(2027, 1, 18), dt.date(2027, 2, 1), 120), (dt.date(2027, 2, 1), dt.date(2027, 3, 1), 240),
                   (dt.date(2027, 3, 1), dt.date(2027, 4, 1), 360)):
    hh = n_ / 360 * 0.42
    bb = box(s, DAY(a_) + 0.01, yr + 0.62 - hh, DAY(b_) - DAY(a_) - 0.02, hh, fill=VIO)
    set_fill(bb, VIO, alpha=0.6)
    text(s, DAY(a_), yr + 0.62 - hh - 0.2, DAY(b_) - DAY(a_), 0.18, [P(str(n_), M(8, WHT), a="c")])
text(s, 0.8, 6.45, 11.0, 0.3, [P([("1분기 투입 ", T(10.5, TXT)), ("720", M(12, WHT, GM5)), ("장 × 웨이퍼당 양호 다이 ", T(10.5, TXT)),
                                  ("1,691", M(12, WHT, GM5)), (" = ", T(10.5, TXT)), ("121.8만 개", M(12, WHT, GM5)),
                                  ("   ·   G4 양산 개시 2027.01.18", T(10.5, MUT))])])

# ══ 19 판정 요청 + 결재 ══════════════════════════════════════════════
s = body("조건 2건을 붙인 양산 전환 승인을 요청한다 — 두 조건은 모두 양산 개시 전인 12월 28일까지 닫힌다",
         "§03 / G3 DECISION REQUEST",
         ("조건 미이행 시 C1은 양산 펌웨어 출하 보류, C2는 G4 연기 후 고장 분석·재판정.",
          "로켄 다이내믹스 제품개발 게이트 규정 PG-04 §6(조건부 승인)"),
         "판정·결재 원형. 왼쪽은 판정안(대형 문장)·핵심 수치 한 줄·조건 표, 오른쪽은 도면 표제란식 결재란이다. 이름·일자만 바꾸고 서명 칸은 비워 둔다.",
         glow_at="tl")
NAMES.append("decision-signoff")
text(s, 0.8, 1.95, 6.0, 0.2, [P("PROPOSED DECISION  ·  GATE 3", M(8, VIO, spc=2))])
text(s, 0.76, 2.15, 8.0, 0.85, [P("조건부 양산 승인", T(46, WHT, "semi", spc=-1.6), ls=1.0)])
text(s, 0.8, 3.05, 8.0, 0.2, [P("CONDITIONAL MASS-PRODUCTION RELEASE", M(8.5, MUT, spc=3))])
text(s, 0.8, 3.45, 8.0, 0.26, [P([("수율 ", T(10, MUT)), ("92.6%", M(10.5, WHT)), ("   ·   사양 ", T(10, MUT)), ("7/8", M(10.5, WHT)),
                                   ("   ·   신뢰성 ", T(10, MUT)), ("5/6", M(10.5, WHT)), ("   ·   원가 ", T(10, MUT)), ("$6.52", M(10.5, WHT)),
                                   ("   ·   양산 ", T(10, MUT)), ("2027.01.18", M(10.5, WHT))])])
tb = Table(s, 0.8, 3.95, [0.5, 3.05, 1.65, 1.45, 1.05], [0.34, 0.66, 0.66])
for c_, h_ in enumerate(("#", "조건", "검증 기준", "담당", "마감")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5)))
tb.hline(0, G3, 0.75)
for r_, row in enumerate((("C1", "대기 전력 12.0 mW 이하\nFW 1.4.2 RTC 클럭 게이팅", "실측 n=30 · Ta 25 °C", "펌웨어팀\n한서진", "12.23"),
                          ("C2", "HTSL 1,000 h 불량 0\n3개 로트 전 시료", "3 × 45개 · 150 °C", "신뢰성팀\n오태민", "12.28")), start=1):
    tb.cell(r_, 0, P(row[0], M(10, VIO, GM5)))
    tb.cell(r_, 1, P(row[1], T(9.5, WHT), ls=1.3))
    tb.cell(r_, 2, P(row[2], M(8.5, TXT)))
    tb.cell(r_, 3, P(row[3], T(9.5, TXT), ls=1.3))
    tb.cell(r_, 4, P(row[4], M(11, WHT, GM5)))
    tb.hline(r_, BRD, 0.5)
tb.finalize()
dim_h(s, 0.8, 8.5, 5.95, "2026.12.11  →  12.28  ·  17일", ext=5.68, st=M(8, TXT, spc=0.5))
text(s, 9.15, 1.95, 3.4, 0.2, [P("APPROVAL  ·  결재", M(8, MUT, spc=2))])
tb = Table(s, 9.15, 2.2, [0.75, 1.3, 1.333], [0.3] + [1.02] * 4)
for c_, h_ in enumerate(("구분", "성명 · 소속", "서명 · 일자")):
    tb.cell(0, c_, P(h_, M(7.5, MUT, spc=0.5)))
tb.hline(0, G3, 0.75)
for r_, (role, nm, org, dte) in enumerate((("작성", "윤가은", "반도체개발실 PM", "2026.12.11"), ("검토", "강도현", "수율공학팀장", ""),
                                           ("검토", "문세라", "품질보증팀장", ""), ("승인", "백준혁", "CTO", "")), start=1):
    tb.cell(r_, 0, P(role, T(10.5, VIO if role == "승인" else WHT, "semi")), anchor="t", mt=0.12)
    tb.cell(r_, 1, [P(nm, T(11, WHT, "med")), P(org, T(8.5, TXT))], anchor="t", mt=0.12)
    tb.cell(r_, 2, P(dte, M(7.5, MUT)), anchor="b", mb=0.08)
    for c_ in range(3):
        tb.border(r_, c_, "B", G3, 0.5)
    tb.border(r_, 1, "L", BRD, 0.5)
    tb.border(r_, 2, "L", BRD, 0.5)
tb.finalize()
for r_ in range(1, 5):
    x_, y_, w_, h_ = tb.cell_xy(r_, 2)
    box(s, x_ + 0.12, y_ + 0.12, w_ - 0.24, h_ - 0.42, line=G3, lw=0.5, dash="dot")

# ══ 20 마무리 ════════════════════════════════════════════════════════
s = D.slide(L4, notes=f"[{L4}] 마무리 포스터. 다음 게이트 날짜를 230pt 모노 숫자로, 그 위 치수선에 남은 일수를 적는다. "
                     "오른쪽 아래 웨이퍼 테두리 호와 글로우는 표지 모티프의 변주다. 날짜·D-일수·문의처만 바꾼다.")
NAMES.append("closing")
glow(s, 12.2, 6.8, 5.2, a=0.26)
for rr, al in ((3.2, 0.9), (4.0, 1.0), (4.6, 0.6)):
    o = box(s, 13.9 - rr, 8.3 - rr, 2 * rr, 2 * rr, line=G3 if rr != 4.0 else MUT, lw=0.5 if rr != 4.0 else 0.75,
            dash="dash" if rr != 4.0 else None, shape="oval")
    line_alpha(o, al)
cline(s, 8.9, 8.3 - 4.0, 13.4, 8.3 - 4.0, alpha=0.35)
text(s, 0.8, 0.8, 6.0, 0.2, [P("NEXT GATE  ·  G4  ·  MASS PRODUCTION", M(9, VIO, GM5, spc=3))])
BIG = T(230, WHT, "thin", spc=-6)
text(s, 0.6, 1.55, 10.4, 4.2, [P("01.18", BIG)], wrap=False)
gwc = text_fit_w([P("01.18", BIG)])
gtop20 = 1.55 + (ASC_P - CAP_P) * 230 / 72
dim_h(s, 0.78, 0.6 + gwc - 0.2, gtop20 - 0.32, "D−38  ·  2026.12.11 → 2027.01.18", ext=gtop20 - 0.06, st=M(9, TXT, spc=1))
text(s, 0.6 + gwc + 0.05, gtop20 + 0.05, 1.2, 0.3, [P("2027", M(16, MUT))])
text(s, 0.8, 5.3, 10.0, 0.5, [P("RJ-7 양산 개시. 다음 측정은 양산 라인에서 한다.", T(26, WHT, "semi", spc=-0.6))])
ln_(s, 0.8, 6.3, 9.6, 6.3, G3, 0.5)
for _x, _w, _l, _v in ((0.8, 3.0, "CONTACT", "반도체개발실 PRR 사무국"), (3.9, 2.9, "MAIL · TEL", "prr@roken.example · 4120"),
                       (6.9, 2.7, "DOCUMENT", "RJ7-PRR-2612 · REV C")):
    text(s, _x, 6.42, _w, 0.18, [P(_l, M(7, MUT, spc=1))])
    text(s, _x, 6.62, _w, 0.26, [P(_v, T(10, TXT) if "@" not in _v and "RJ7" not in _v else M(9.5, TXT))])

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 12, 8, 7, 10, 5], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(NAMES)} warn={len(WARN)}")
