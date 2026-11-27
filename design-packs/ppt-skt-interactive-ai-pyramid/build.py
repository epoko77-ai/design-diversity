# -*- coding: utf-8 -*-
"""ppt-skt-interactive-ai-pyramid — v5 네이티브 템플릿 (reference_mode: exact_document).
원본 문법: 통신사 AI 연차보고서(인터랙티브 PDF) — 상단 4탭 네비, 인디고 단색, 래디얼 버스트 엠블럼,
3D 3단 피라미드, 6자본 미러 표, 3트랙 깔때기 비전. 회사·인물·수치는 전부 가상(온결텔레콤)."""
import os, sys, math, json, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *                      # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트(원본 tokens.json 그대로 + 84959E 틴트 1개) ──
B, DB, MB, PB = "0023C3", "0010A7", "4B8CE6", "2B65D8"
LB, HB, FB = "DBE8FA", "C9DDF8", "E4EEFB"
K, G, CG, HL, TL, RED, W = "000000", "595757", "84959E", "D7D7D7", "EAEAEA", "EA002C", "FFFFFF"
CGT = "C2CACF"   # chart cool gray 50% 틴트(차트 1계열)

MS4, MS5, MS6, MS7, MS8 = (face("montserrat", w) for w in (400, 500, 600, 700, 800))

H1 = S("bold", 26, B, spc=-0.6)
H2B = S("med", 17, B, spc=-0.4)
H2K = S("bold", 13, K, spc=-0.3)
SUB = S("bold", 10.5, K, spc=-0.2)
SUBB = S("bold", 9.5, B, spc=-0.2)
BODY = S("reg", 8.5, K)
SM = S("reg", 7.5, K)
SMB = S("bold", 7.5, K)
META = S("reg", 7, G)
LBL = S("med", 7.5, MB)


def bp(t, st=BODY, sa=5, a="l"):
    return P(t, st, ls=1.6, sa=sa, a=a)


def bul(t, st=SM, ls=1.35, sa=1):
    return P(t, st, ls=ls, sa=sa, bullet="·", lvl_indent=0.1)


D = Deck({"name": "SKT Interactive AI Pyramid v5",
          "colors": {"dk1": K, "lt1": W, "dk2": DB, "lt2": FB, "accent1": B, "accent2": MB,
                     "accent3": PB, "accent4": CG, "accent5": HB, "accent6": G, "hlink": B, "folHlink": MB},
          "major": "Pretendard", "minor": "Pretendard"})
LO_C, LO_M, LO_S, LO_K, LO_A = "01 표지 · 백지", "02 본문 · GROWTH", "03 본문 · TRUST", "04 본문 · IMPACT", "05 본문 · APPENDIX"
D.keep_layouts({6: LO_C, 5: LO_M, 1: LO_S, 3: LO_K, 4: LO_A})
bg(D.prs.slide_master, "FFFFFF")
# 레이아웃 순서를 이름순으로
_lst = D.prs.slide_master._element.find(qn("p:sldLayoutIdLst"))
_items = list(_lst)
_items.sort(key=lambda e: D.prs.slide_master.part.related_part(e.get(qn("r:id"))).slide_layout.name)
for e in _items:
    _lst.remove(e)
    _lst.append(e)


# ───────────────────────── 로컬 헬퍼 (kit 제안 후보) ─────────────────────────
def segs(s, sg, color, lw):
    """여러 개의 끊긴 선분을 자유형 1개로(move_to). 버스트 스포크용 — 도형 수 절감."""
    fb = s.shapes.build_freeform(E(sg[0][0]), E(sg[0][1]), scale=1.0)
    for k, (x0, y0, x1, y1) in enumerate(sg):
        if k:
            fb.move_to(E(x0), E(y0))
        fb.add_line_segments([(E(x1), E(y1))], close=False)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = Pt(lw)
    return sh


def sparkle(s, cx, cy, r, color=B, k=0.2):
    pts = []
    for i in range(8):
        rr = r if i % 2 == 0 else r * k
        a = math.radians(i * 45)
        pts.append((cx + rr * math.cos(a), cy - rr * math.sin(a)))
    return poly(s, pts, fill=color)


def burst(s, cx, cy, R, rings, seed=7, star=0.085, star_c=HB):
    """M3 래디얼 버스트: rings = [(n, r0, r1, var, lw, colfn, phase)]"""
    rnd = random.Random(seed)
    for (n, r0, r1, var, lw, colfn, ph) in rings:
        groups = {}
        for i in range(n):
            a = 2 * math.pi * i / n + ph
            f = 0.55 + 0.3 * math.sin(3 * a + 1.1) + rnd.uniform(-0.3, 0.3)
            f = min(1.0, max(0.1, f))
            ra = r0 * R
            rb = (r0 + (r1 - r0) * ((1 - var) + var * f)) * R
            col = colfn(math.degrees(a) % 360)
            if col is None:
                continue
            groups.setdefault(col, []).append((cx + ra * math.cos(a), cy - ra * math.sin(a),
                                               cx + rb * math.cos(a), cy - rb * math.sin(a)))
        for col, sg in groups.items():
            segs(s, sg, col, lw)
    if star:
        sparkle(s, cx, cy, star * R, star_c)


COVER_RINGS = [
    (100, 0.80, 1.00, 0.40, 2.6, lambda d: LB, 0.0),
    (120, 0.50, 0.79, 0.45, 1.5, lambda d: HB if 95 < d < 215 else MB, 0.013),
    (110, 0.11, 0.46, 0.55, 0.6, lambda d: MB if 100 < d < 200 else B, 0.02),
]
WIDE_RINGS = [
    (150, 0.86, 1.00, 0.45, 1.0, lambda d: HB, 0.0),
    (150, 0.66, 0.84, 0.45, 1.7, lambda d: HB if 70 < d < 160 else MB, 0.01),
    (130, 0.45, 0.63, 0.50, 0.9, lambda d: MB if 80 < d < 170 else B, 0.02),
    (100, 0.20, 0.42, 0.45, 2.2, lambda d: LB, 0.0),
]


def tri_r(s, x, y, a, color):
    return poly(s, [(x, y - a), (x + a * 1.15, y), (x, y + a)], fill=color)


def chip(s, x, y, label, h=0.24, fill=B):
    """M8 ▶︎ 칩: 인디고 캡슐 + 흰 한글 + 우측 흰 삼각형."""
    st = S("med", 8, W)
    tw = text_fit_w(P(label, st))
    w = tw + 0.46
    box(s, x, y, w, h, fill=fill, shape="round", adj=[0.5], paras=P(label, st), anchor="m", inset=0.13, inset_tb=0)
    tri_r(s, x + w - 0.2, y + h / 2, 0.045, W)
    return w


def arrow_head(sh, kind="triangle"):
    ln = sh.line._get_or_add_ln()
    el = etree.SubElement(ln, qn("a:tailEnd"))
    el.set("type", kind)
    el.set("w", "med")
    el.set("len", "med")


def arcpoly(s, cx, cy, r, a0, a1, color, lw=1.0, n=28, head=True):
    pts = [(cx + r * math.cos(math.radians(a0 + (a1 - a0) * i / n)),
            cy - r * math.sin(math.radians(a0 + (a1 - a0) * i / n))) for i in range(n + 1)]
    sh = poly(s, pts, line=color, lw=lw, closed=False)
    if head:
        arrow_head(sh)
    return sh


def oval(s, x, y, d, fill=None, line_c=None, lw=0.75, paras=None):
    return box(s, x, y, d, d, fill=fill, line=line_c, lw=lw, shape="oval", paras=paras, inset=0.02, inset_tb=0)


def icon(s, kind, cx, cy, z=0.13, c=MB, lw=0.75):
    """원본의 1.5pt 가는 라인 아이콘을 네이티브 도형으로(채움·다색 없음)."""
    if kind == "coin":
        oval(s, cx - z, cy - 0.62 * z, 1.25 * z, line_c=c, lw=lw)
        oval(s, cx - 0.25 * z, cy - 0.62 * z, 1.25 * z, line_c=c, lw=lw)
    elif kind in ("person", "people"):
        offs = [0] if kind == "person" else [-0.55 * z, 0.55 * z]
        sc = 1.0 if kind == "person" else 0.72
        for o in offs:
            oval(s, cx + o - 0.33 * z * sc, cy - z * sc, 0.66 * z * sc, line_c=c, lw=lw)
            pts = [(cx + o + 0.8 * z * sc * math.cos(math.radians(t)), cy + z * sc - 1.05 * z * sc * math.sin(math.radians(t)))
                   for t in range(180, -1, -15)]
            poly(s, pts, line=c, lw=lw, closed=False)
    elif kind == "bulb":
        oval(s, cx - 0.6 * z, cy - z, 1.2 * z, line_c=c, lw=lw)
        line(s, cx - 0.3 * z, cy + 0.45 * z, cx + 0.3 * z, cy + 0.45 * z, c, lw)
        line(s, cx - 0.22 * z, cy + 0.72 * z, cx + 0.22 * z, cy + 0.72 * z, c, lw)
    elif kind == "network":
        pts = [(cx, cy - 0.75 * z), (cx - 0.8 * z, cy + 0.6 * z), (cx + 0.8 * z, cy + 0.6 * z)]
        for i in range(3):
            a, b2 = pts[i], pts[(i + 1) % 3]
            line(s, a[0], a[1], b2[0], b2[1], c, lw)
        for (px, py) in pts:
            oval(s, px - 0.25 * z, py - 0.25 * z, 0.5 * z, fill=W, line_c=c, lw=lw)
    elif kind == "globe":
        oval(s, cx - z, cy - z, 2 * z, line_c=c, lw=lw)
        box(s, cx - 0.45 * z, cy - z, 0.9 * z, 2 * z, line=c, lw=lw, shape="oval")
        line(s, cx - z, cy, cx + z, cy, c, lw)
    elif kind == "leaf":
        p0, p1 = (cx - z, cy + z), (cx + z, cy - z)
        dx, dy = p1[0] - p0[0], p1[1] - p0[1]
        L = math.hypot(dx, dy)
        nx, ny = -dy / L, dx / L
        up = [(p0[0] + dx * t / 12 + nx * 0.42 * z * math.sin(math.pi * t / 12), p0[1] + dy * t / 12 + ny * 0.42 * z * math.sin(math.pi * t / 12)) for t in range(13)]
        dn = [(p0[0] + dx * t / 12 - nx * 0.42 * z * math.sin(math.pi * t / 12), p0[1] + dy * t / 12 - ny * 0.42 * z * math.sin(math.pi * t / 12)) for t in range(12, -1, -1)]
        poly(s, up + dn[1:], line=c, lw=lw)
        line(s, p0[0], p0[1], p1[0] - 0.2 * z, p1[1] + 0.2 * z, c, lw)
    elif kind == "server":
        for i in range(3):
            yy = cy - z + i * 0.72 * z
            box(s, cx - 0.9 * z, yy, 1.8 * z, 0.52 * z, line=c, lw=lw)
            line(s, cx + 0.35 * z, yy + 0.26 * z, cx + 0.62 * z, yy + 0.26 * z, c, lw)
    elif kind == "chip":
        box(s, cx - 0.62 * z, cy - 0.62 * z, 1.24 * z, 1.24 * z, line=c, lw=lw)
        for t in (-0.32, 0, 0.32):
            line(s, cx + t * z, cy - 0.62 * z, cx + t * z, cy - z, c, lw)
            line(s, cx + t * z, cy + 0.62 * z, cx + t * z, cy + z, c, lw)
            line(s, cx - 0.62 * z, cy + t * z, cx - z, cy + t * z, c, lw)
            line(s, cx + 0.62 * z, cy + t * z, cx + z, cy + t * z, c, lw)
    elif kind == "shield":
        poly(s, [(cx, cy - z), (cx + 0.85 * z, cy - 0.62 * z), (cx + 0.78 * z, cy + 0.2 * z), (cx, cy + z),
                 (cx - 0.78 * z, cy + 0.2 * z), (cx - 0.85 * z, cy - 0.62 * z)], line=c, lw=lw)
        poly(s, [(cx - 0.35 * z, cy), (cx - 0.08 * z, cy + 0.3 * z), (cx + 0.4 * z, cy - 0.3 * z)], line=c, lw=lw, closed=False)
    elif kind == "target":
        for d in (2.0, 1.25, 0.45):
            oval(s, cx - d * z / 2, cy - d * z / 2, d * z, line_c=c, lw=lw)
    elif kind == "gear":
        oval(s, cx - 0.55 * z, cy - 0.55 * z, 1.1 * z, line_c=c, lw=lw)
        sg = [(cx + 0.55 * z * math.cos(math.radians(a)), cy - 0.55 * z * math.sin(math.radians(a)),
               cx + 0.95 * z * math.cos(math.radians(a)), cy - 0.95 * z * math.sin(math.radians(a))) for a in range(0, 360, 45)]
        segs(s, sg, c, lw * 1.6)
    elif kind == "cycle":
        arcpoly(s, cx, cy, 0.85 * z, 120, -200, c, lw, n=20, head=True)
    elif kind == "scale":
        line(s, cx, cy - z, cx, cy + 0.85 * z, c, lw)
        line(s, cx - 0.5 * z, cy + 0.85 * z, cx + 0.5 * z, cy + 0.85 * z, c, lw)
        line(s, cx - z, cy - 0.6 * z, cx + z, cy - 0.6 * z, c, lw)
        for o in (-0.75, 0.75):
            poly(s, [(cx + (o - 0.3) * z, cy + 0.1 * z), (cx + o * z, cy - 0.6 * z), (cx + (o + 0.3) * z, cy + 0.1 * z)], line=c, lw=lw, closed=False)
            line(s, cx + (o - 0.32) * z, cy + 0.1 * z, cx + (o + 0.32) * z, cy + 0.1 * z, c, lw)
    elif kind == "building":
        box(s, cx - 0.62 * z, cy - z, 1.24 * z, 2 * z, line=c, lw=lw)
        for yy in (-0.5, 0, 0.5):
            line(s, cx - 0.3 * z, cy + yy * z, cx + 0.3 * z, cy + yy * z, c, lw)
    elif kind == "chart":
        for i, hh in enumerate((0.8, 1.3, 1.9)):
            box(s, cx - 0.9 * z + i * 0.66 * z, cy + z - hh * z, 0.46 * z, hh * z, line=c, lw=lw)
    elif kind == "chat":
        box(s, cx - z, cy - 0.75 * z, 2 * z, 1.3 * z, line=c, lw=lw, shape="round", adj=[0.3])
        poly(s, [(cx - 0.45 * z, cy + 0.55 * z), (cx - 0.55 * z, cy + z), (cx - 0.05 * z, cy + 0.55 * z)], line=c, lw=lw, closed=False)
    elif kind == "home":
        poly(s, [(cx - 0.85 * z, cy - 0.05 * z), (cx, cy - 0.9 * z), (cx + 0.85 * z, cy - 0.05 * z),
                 (cx + 0.85 * z, cy + 0.85 * z), (cx - 0.85 * z, cy + 0.85 * z)], line=c, lw=lw)
    elif kind == "menu":
        for t in (-0.6, 0, 0.6):
            line(s, cx - 0.45 * z, cy + t * z, cx + z, cy + t * z, c, lw)
            line(s, cx - z, cy + t * z, cx - 0.75 * z, cy + t * z, c, lw)
    elif kind in ("left", "right"):
        a, b2 = (cx + z, cx - z) if kind == "left" else (cx - z, cx + z)
        line(s, a, cy, b2, cy, c, lw, tail="triangle")


def photo(s, x, y, w, h, caption, dark=False):
    """원본 사진 자리 → 사진 톤을 흉내 낸 그라디언트 슬롯 + 캡션 라벨(사진 교체용)."""
    r = box(s, x, y, w, h, fill=LB)
    if dark:
        set_fill(r, grad=[(0, DB), (0.55, B), (1, MB)], angle=60)
        lc = MB
    else:
        set_fill(r, grad=[(0, HB), (0.5, "FFFFFF"), (1, LB)], angle=90)
        lc = HB
    # 서버 랙 원근선(사진 톤 암시) — 소실점 중앙
    vx, vy = x + w * 0.5, y + h * 0.46
    sg = []
    for t in (0.04, 0.14, 0.26, 0.74, 0.86, 0.96):
        xx = x + w * t
        sg.append((xx, y + h * 0.06, vx + (xx - vx) * 0.28, vy - h * 0.1))
        sg.append((xx, y + h * 0.94, vx + (xx - vx) * 0.28, vy + h * 0.1))
    segs(s, sg, lc, 0.5)
    st = S("med", 6.5, G if not dark else W, spc=0.3)
    tw = text_fit_w(P(caption, st))
    box(s, x + 0.1, y + h - 0.3, tw + 0.2, 0.2, fill=W if not dark else DB, paras=P(caption, st, a="c"), inset=0.04, inset_tb=0)
    return r


def drop_title(s):
    t = s.shapes.title
    if t is not None:
        t._element.getparent().remove(t._element)


def title(s, t):
    fill_tf(s.shapes.title.text_frame, P(t, H1, ls=1.05))
    _check_fit(P(t, H1, ls=1.05), 9.5, 0.55, label="title")


def legend(s, x, y, items, gap=0.18, size=7):
    """원본 차트 범례: 박스 없는 작은 컬러 마커 + 라벨(가로)."""
    st = S("reg", size, K)
    for (lab, col) in items:
        box(s, x, y + 0.045, 0.08, 0.08, fill=col)
        tw = text_fit_w(P(lab, st))
        text(s, x + 0.12, y, tw + 0.05, 0.17, P(lab, st), anchor="m")
        x += 0.12 + tw + gap
    return x


def hdr(s, x, y, w, t, unit=None):
    """본문 모듈 머리: 굵은 라벨 + (우측 단위) + 0.75pt 검정 룰."""
    text(s, x, y, w * 0.68, 0.22, P(t, S("bold", 8.5, K)), anchor="m")
    if unit:
        text(s, x + w * 0.4, y, w * 0.6, 0.22, P(unit, META, a="r"), anchor="m")
    line(s, x, y + 0.26, x + w, y + 0.26, K, 0.75)


# ───────────────────────── 레이아웃: 상단 4탭 네비(M1) ─────────────────────────
TABS = ["GROWTH", "TRUST", "IMPACT", "APPENDIX"]


def build_nav(lo, active):
    sc = D.scratch()
    made = []
    made.append(poly(sc, [(0.27, 0.19), (0.35, 0.115), (0.43, 0.19), (0.43, 0.27), (0.27, 0.27)], line=G, lw=0.75))
    for i in range(3):
        yy = 0.135 + i * 0.065
        made.append(line(sc, 0.6, yy, 0.74, yy, G, 0.75))
        made.append(line(sc, 0.555, yy, 0.575, yy, G, 0.75))
    x0, tw = 1.0, 1.35
    for i, t in enumerate(TABS):
        st = S("bold", 7.5, B, spc=0.5) if i == active else S("med", 7.5, G, spc=0.5)
        made.append(text(sc, x0 + i * tw, 0.08, tw, 0.22, P(t, st, a="c"), anchor="m"))
    for i in range(5):
        made.append(line(sc, x0 + i * tw, 0.06, x0 + i * tw, 0.36, TL, 0.75))
    made.append(line(sc, 0, 0.36, 13.333, 0.36, HL, 0.5))
    made.append(text(sc, 8.4, 0.09, 4.2, 0.2, P("온결텔레콤 Annual Report 2026", META, a="r"), anchor="m"))
    made.append(D.field_box(sc.shapes, 12.72, 0.09, 0.36, 0.2, S("reg", 7, G), align="r"))
    for m in made:
        D.move_to_layout(m, lo)


for i, lo in enumerate((LO_M, LO_S, LO_K, LO_A)):
    L = D.layouts[lo]
    for ph in list(L.placeholders):
        if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
            ph._element.getparent().remove(ph._element)
    tph = [p for p in L.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.TITLE][0]
    style_placeholder(tph, 0.62, 0.6, 9.5, 0.55, 26, "bold", B, spc=-0.6, ls=1.05, anchor="t", prompt="섹션 제목")
    build_nav(lo, i)

NAMES = []


def new(lo, name, notes):
    NAMES.append(name)
    return D.slide(lo, notes=notes)


LETTER = "BEYOND SIGNAL"

# ═════════════════ 01 표지 (p001) ═════════════════
s = new(LO_C, "cover", "[01 표지 · 백지] 원본 p001 미러. 좌측 슬로건 레터마크(Montserrat ExtraBold, 인디고 단색)와 우측 래디얼 버스트 엠블럼이 표지의 전부다. "
        "레터마크 문구만 바꾸고, 엠블럼은 가로로 늘리지 않는다. 우상단 한글 사명(검정 Bold)은 로고 교체 자리이며, 빨강은 쓰지 않는다.")
text(s, 0.55, 0.48, 4.0, 0.32, P("Annual Report 2026", S(MS5, 13, B, spc=-0.2)), anchor="m")
text(s, 10.2, 0.46, 2.55, 0.36, P("온결텔레콤", S("bold", 12, K, spc=-0.3), a="r"), anchor="m")
lst = S(MS8, 46, B, spc=-1.6)
lw_ = text_fit_w(P(LETTER, lst))
sz = round(46 * 6.0 / lw_, 1)
lst = S(MS8, sz, B, spc=-1.6)
lw_ = text_fit_w(P(LETTER, lst))
text(s, 0.55, 3.3, lw_ + 0.3, 0.9, P(LETTER, lst), anchor="m", wrap=False)
CX, CY, R = 10.08, 3.75, 2.62
line(s, 0.55 + lw_ + 0.22, 3.75, CX - R - 0.08, 3.75, HL, 0.75)
burst(s, CX, CY, R, COVER_RINGS)

# ═════════════════ 02 목차 (p002) ═════════════════
s = new(LO_C, "contents", "[01 표지 · 백지] 원본 p002 미러. 좌상단 CONTENTS, 우상단 인터랙티브 PDF 가이드 상자, 화면 중간의 전폭 헤어라인과 ✦ 마커, "
        "그 아래 4트랙(장 이름 + 쪽 번호 목록)이다. 쪽 번호는 실제 슬라이드 번호와 맞춘다. 인쇄용이면 가이드 상자는 지워도 된다.")
text(s, 0.55, 0.5, 5.0, 0.6, P("CONTENTS", S(MS4, 30, K, spc=-0.4)), anchor="m")
gx, gy, gw, gh = 8.15, 0.5, 4.6, 0.78
box(s, gx, gy, gw, gh, line=HL, lw=0.75, shape="round", adj=[0.14])
text(s, gx + 0.2, gy + 0.12, 2.1, 0.2, P("Interactive PDF 사용자 가이드", S("bold", 7.5, K)), anchor="m")
text(s, gx + 0.2, gy + 0.34, 2.15, 0.36, P("상단 탭과 아이콘을 누르면 해당 장과\n페이지로 바로 이동합니다.", S("reg", 6.5, G), ls=1.3))
for i, (ic, lab) in enumerate((("home", "표지로 이동"), ("menu", "목차로 이동"), ("left", "이전 페이지"), ("right", "다음 페이지"))):
    xx = gx + 2.55 + (i // 2) * 1.0
    yy = gy + 0.25 + (i % 2) * 0.28
    icon(s, ic, xx, yy, z=0.055, c=G, lw=0.6)
    text(s, xx + 0.1, yy - 0.09, 0.85, 0.18, P(lab, S("reg", 6.5, G)), anchor="m")
line(s, 0, 3.55, 13.333, 3.55, HL, 0.75)
TOC = [("GROWTH", [("04", "CEO 메시지"), ("05", "경제가치 창출"), ("06", "사업 소개"), ("07", "비즈니스 모델"), ("08", "Special Report")]),
       ("TRUST", [("10", "이사회 구성"), ("11", "이사회 운영"), ("12", "리스크 관리"), ("13", "AI 거버넌스"), ("14", "윤리경영"), ("15", "AI 기본 원칙")]),
       ("IMPACT", [("17", "환경경영 성과"), ("18", "환경경영 체계"), ("19", "AI Vision 체계")]),
       ("APPENDIX", [("20", "About This Report")])]
for i, (nm, items) in enumerate(TOC):
    tx = 0.55 + i * 3.2
    hst = S(MS5, 24, B, spc=-0.3)
    hw = text_fit_w(P(nm, hst))
    if i < 3:
        sparkle(s, tx + hw / 2, 3.55, 0.085)
    text(s, tx, 3.72, hw + 0.3, 0.5, P(nm, hst), anchor="m", wrap=False)
    for j, (no, it) in enumerate(items):
        yy = 4.4 + j * 0.25
        text(s, tx, yy, 0.35, 0.2, P(no, S("med", 8.5, B)), anchor="m")
        text(s, tx + 0.42, yy, 2.4, 0.2, P(it, S("reg", 8.5, K)), anchor="m")


# ═════════════════ 슬레이트 (p003 / p020) ═════════════════
def slate(lo, word, idx, notes, name):
    s = new(lo, name, notes)
    drop_title(s)
    st = S(MS4, 132, B, spc=-3)
    w = text_fit_w(P(word, st))
    text(s, 0.42, 2.55, w + 0.5, 2.4, P(word, st), anchor="m", wrap=False)
    yl = 3.84
    sx = 0.42 + w + 0.38
    sparkle(s, sx, yl, 0.13)
    line(s, sx + 0.24, yl, 13.333, yl, HL, 0.75)
    for j, (no, it) in enumerate(idx):
        yy = 4.08 + j * 0.25
        text(s, 10.45, yy, 0.35, 0.2, P(no, S("reg", 8.5, B)), anchor="m")
        text(s, 10.85, yy, 1.9, 0.2, P(it, S("med", 8.5, B)), anchor="m")
    return s


slate(LO_M, "GROWTH", TOC[0][1], "[02 본문 · GROWTH] 원본 p003 미러 챕터 슬레이트. 상단 탭이 해당 장으로 활성화되고, 거대 장 이름(Montserrat Regular 132pt, Bold 금지)"
      " → ✦ → 오른쪽 끝까지 가는 헤어라인 → 우측 장 목차 순서다. 장마다 색을 바꾸지 않는다(전부 #0023C3).", "chapter-slate")

# ═════════════════ 04 CEO 메시지 (p004) ═════════════════
s = new(LO_M, "ceo-message", "[02 본문 · GROWTH] 원본 p004 미러 서술면. H1(영문 가능) 아래 좌측 좁은 칼럼에 파란 H2만 두고, 나머지 3칼럼은 신문식 본문이다. "
        "칼럼 머리마다 파란 굵은 소제목 한 줄로 단락을 연다. 서명은 마지막 칼럼 하단. 본문 수치는 재무 장(05)과 같은 값이어야 한다.")
title(s, "Business Overview")
text(s, 0.62, 1.48, 2.1, 0.4, P("CEO 메시지", H2B), anchor="m")
cx_ = [2.95, 6.25, 9.55]
cw_ = 3.0
text(s, cx_[0], 1.55, cw_, 5.3, [
    P("존경하는 주주 여러분, 안녕하십니까.\n온결텔레콤 대표이사 문태호입니다.", SUBB, ls=1.45, sa=8),
    bp("온결텔레콤은 2023년 ‘AI 인프라 기업’으로의 전환을 선언한 뒤, 통신망 위에 AI 데이터센터와 기업용 AI, 개인 AI 서비스를 차례로 쌓아 왔습니다. 2025년은 그 구조가 숫자로 확인된 첫해였습니다."),
    bp("연결 매출은 17조 9,850억 원으로 전년보다 3.3% 늘었고, 영업이익은 1조 8,260억 원으로 7.9% 증가했습니다. AI 사업 매출은 1조 1,480억 원으로 37.6% 성장해 전체 매출의 6.4%를 차지했습니다."),
    bp("통신 사업은 요금제 구조를 단순하게 바꾸고 유통 비용을 줄여, 매출 성장보다 빠르게 이익을 늘렸습니다. 이렇게 확보한 현금이 AI 투자의 재원이 됩니다."),
])
text(s, cx_[1], 1.55, cw_, 5.3, [
    P("통신에서 번 현금을 AI 인프라에 다시 투자합니다", SUBB, ls=1.4, sa=6),
    bp("유휴 통신 국사 12곳을 AI 데이터센터로 바꾸는 작업은 계획보다 한 분기 앞서 진행되고 있습니다. 2025년 말 기준 수전 용량은 96MW이며, 기지국과 국사의 전력을 AI로 제어해 한 해 120.0GWh를 아꼈습니다."),
    bp("기업 고객에게는 상담·마케팅·제조 현장에 맞춘 AI 에이전트를 공급하고, 개인 고객에게는 AI 비서 ‘Noa’로 일상의 통신 경험을 바꾸고 있습니다. Noa의 월간 이용자는 820만 명입니다."),
])
text(s, cx_[2], 1.55, cw_, 3.6, [
    P("신뢰할 수 있는 AI가 가장 오래 가는 경쟁력입니다", SUBB, ls=1.4, sa=6),
    bp("올해 이사회 산하에 AI 윤리 검증팀을 두고, 모든 AI 서비스가 출시 전에 위험 평가를 거치도록 절차를 바꿨습니다. 2026년에는 AI 매출 1조 5,000억 원을 목표로, 성장의 속도만큼 안전과 책임의 기준을 높이겠습니다."),
    bp("주주 여러분의 변함없는 관심에 감사드립니다."),
])
text(s, cx_[2], 5.75, cw_, 0.62, [P("2026년 6월", S("reg", 8, G), ls=1.4), P([("온결텔레콤 대표이사 사장  ", S("reg", 8.5, K)), ("문태호", S("bold", 10, K))], ls=1.4)])
text(s, 0.62, 6.78, 8.0, 0.2, P("* 2025년 연결 기준(K-IFRS). 증감률은 십억 원 단위 값으로 계산", META))

# ═════════════════ 05 경제가치 창출 — 히어로 차트 (p010) ═════════════════
s = new(LO_M, "financial-small-multiples", "[02 본문 · GROWTH] 원본 p010 미러. 그룹 막대 4개를 한 줄에 놓는 스몰 멀티플: 회색 틴트 → 미디엄 블루 → 인디고 3톤만 쓰고, "
        "값은 막대 끝 위에 세로로 직접 쓴다(y축·격자·범례 상자 없음). 데이터는 차트 우클릭 → 데이터 편집으로 바꾸고, 사업별 합계가 연결 값과 맞는지 확인한다.")
title(s, "경제가치 창출")
text(s, 0.62, 1.32, 6, 0.3, P("Financial Highlights & Outlook", H2K), anchor="m")
text(s, 0.62, 1.78, 5.85, 1.3, [P("2025 Financial Highlights", S("bold", 8.5, K), sa=4),
                                bp("온결텔레콤은 2025년 연결 기준 매출 17조 9,850억 원, 영업이익 1조 8,260억 원, 당기순이익 1조 2,140억 원을 기록했습니다. 매출은 전년보다 3.3%, 영업이익은 7.9% 늘었습니다. AI 사업 매출은 1조 1,480억 원(+37.6%)으로 처음 1조 원을 넘었고, AI 사업 영업이익은 410억 원으로 흑자 전환했습니다.")])
text(s, 6.87, 1.78, 5.85, 1.3, [P("2026 Outlook", S("bold", 8.5, K), sa=4),
                                bp("2026년에는 AI 데이터센터 가동률을 높이고 기업용 AI 에이전트 공급을 늘려 AI 매출 1조 5,000억 원(+30.7%)을 목표로 합니다. 통신 사업은 요금제 구조 개선과 비용 효율화로 영업이익률 10% 이상을 유지할 계획입니다.")])
CH = [("연결기준 실적", ["당기순이익", "영업이익", "매출액"], [[902, 1108, 1214], [1544, 1692, 1826], [16820, 17410, 17985]], 0, 22500),
      ("별도기준 실적", ["당기순이익", "영업이익", "매출액"], [[845, 1016, 1090], [1268, 1350, 1402], [12180, 12420, 12705]], 0, 16000),
      ("사업별 매출", ["AI 사업", "유선·미디어", "이동통신"], [[612, 834, 1148], [3968, 4036, 4102], [12240, 12540, 12735]], 0, 16000),
      ("사업별 영업이익", ["AI 사업", "유선·미디어", "이동통신"], [[-86, -24, 41], [312, 338, 352], [1318, 1378, 1433]], -450, 1800)]
SC = [(CGT, CG), (MB, None), (B, None)]
cw, cg = 2.85, 0.23
legend(s, 0.62 + cw + cg + cw - 2.15, 3.12, [("당기순이익", CGT), ("영업이익", MB), ("매출액", B)])
legend(s, 0.62 + 3 * (cw + cg) + cw - 2.32, 3.12, [("AI 사업", CGT), ("유선·미디어", MB), ("이동통신", B)])
FMT = '#,##0;(#,##0)'
for i, (ttl, sn, vals, vmin, vmax) in enumerate(CH):
    x = 0.62 + i * (cw + cg)
    hdr(s, x, 3.34, cw, ttl, "(단위: 십억 원)")
    cd = CategoryChartData()
    cd.categories = ["2023", "2024", "2025"]
    for nm_, v in zip(sn, vals):
        cd.add_series(nm_, v, number_format=FMT)
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(x), E(3.66), E(cw), E(3.08), cd).chart
    chart_base(ch, 8, K, plot_layout=(0.03, 0.03, 0.94, 0.87))
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = vmax
    ch.value_axis.minimum_scale = vmin
    axis_style(ch.category_axis, K, 8, line=K, lw=0.75)
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    pl = ch.plots[0]
    pl.gap_width = 70
    pl.overlap = -12
    for k, ser in enumerate(pl.series):
        fill_of(ser.format, SC[k][0], line=SC[k][1], lw=0.5)
        ser.invert_if_negative = False
        dl = ser.data_labels
        dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.number_format = FMT
        dl.number_format_is_linked = False
        dl.font.size = Pt(7)
        dl.font.color.rgb = rgb(K)
        bpr = dl._element.find(qn("c:txPr")).find(qn("a:bodyPr"))
        bpr.set("rot", "-5400000")
        bpr.set("vert", "horz")
    chart_fonts(ch)
text(s, 0.62, 6.8, 11, 0.2, P("* 사업별 매출·영업이익의 합은 연결 값과 같다. 사업별 영업이익은 내부 관리 기준이며, 괄호는 영업손실", META))

# ═════════════════ 06 사업 소개 — AI 스택 피라미드 (p007) ═════════════════
s = new(LO_M, "ai-stack-pyramid", "[02 본문 · GROWTH] 원본 p007 미러 시그니처 다이어그램. 3D 3단 피라미드(단마다 좌·우면 평면 단색 짝, 그라디언트 금지), "
        "우측 정원 배지 3개(위→아래 흰·미디엄·인디고)와 가로 연결선, 하단 지지 캡슐과 ⌃⌃ 두 쌍이 한 세트다. 단 이름은 바꿔도 단 개수(3)와 색 순서는 유지한다. 우하단 사진 슬롯은 실제 사진으로 교체한다.")
title(s, "사업 소개")
text(s, 0.62, 1.4, 2.85, 2.2, [bp("온결텔레콤은 통신망과 데이터센터, AI 모델과 서비스를 하나의 계층으로 묶은 ‘AI 스택 2.0’ 전략을 추진합니다. 맨 아래 AI 인프라가 연산 자원을 공급하고, 가운데 AIX가 기업의 업무를 바꾸며, 맨 위 에이전트 AI가 고객과 직접 만납니다.")])
text(s, 3.77, 1.4, 2.85, 2.2, [bp("세 계층은 각각 AI DC, AI B2B, AI B2C 사업으로 이어집니다. 2025년 AI 사업 매출 1조 1,480억 원 가운데 AI DC가 4,120억 원, AI B2B가 4,980억 원, AI B2C가 2,380억 원을 차지했습니다.")])
# 컨테이너
fx, fy, fw, fh = 0.62, 3.72, 6.0, 3.3
box(s, fx, fy, fw, fh, fill=FB, line=HB, lw=0.75, shape="round", adj=[0.05])
text(s, fx + 0.22, fy + 0.16, 2.5, 0.3, P("AI 스택 2.0", S("bold", 12, B, spc=-0.2)), anchor="m")
A_, L_, F_, R_ = (2.95, 3.98), (1.2, 5.58), (2.95, 6.28), (4.7, 5.58)


def pt_on(p, q, t):
    return (p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t)


TIERS = [(0.0, 0.34, W, LB), (0.34, 0.63, MB, PB), (0.63, 1.0, B, DB)]
for (t0, t1, cl, cr) in TIERS:
    poly(s, [pt_on(A_, L_, t0), pt_on(A_, L_, t1), pt_on(A_, F_, t1), pt_on(A_, F_, t0)], fill=cl, line=W, lw=1.0)
    poly(s, [pt_on(A_, F_, t0), pt_on(A_, F_, t1), pt_on(A_, R_, t1), pt_on(A_, R_, t0)], fill=cr, line=W, lw=1.0)
ANG = math.degrees(math.atan2(0.7, 1.75))


def face_label(side, t0, t1, paras, w=1.4, h=0.42, u=0.5):
    tm = t0 + (t1 - t0) * u
    if side == "L":
        p1, p2 = pt_on(A_, L_, tm), pt_on(A_, F_, tm)
        rot = ANG
    else:
        p1, p2 = pt_on(A_, F_, tm), pt_on(A_, R_, tm)
        rot = 360 - ANG
    mx, my = (p1[0] + p2[0]) / 2, (p1[1] + p2[1]) / 2
    text(s, mx - w / 2, my - h / 2, w, h, paras, anchor="m", rot=rot)


text(s, A_[0] - 0.4, A_[1] + 0.2, 0.8, 0.17, P("Agentic AI", S("bold", 6.5, B), a="c"), anchor="m")
face_label("L", 0.0, 0.34, P("온결 에이전트", S("bold", 7, B), a="c"), w=0.9, h=0.2, u=0.72)
face_label("R", 0.0, 0.34, P("Noa", S("bold", 7.5, B), a="c"), w=0.6, h=0.2, u=0.72)
face_label("L", 0.34, 0.63, P("AIX", S("bold", 10, W), a="c"), w=0.8, h=0.26)
face_label("R", 0.34, 0.63, P("업무 · 마케팅 · 제조", S("med", 7, W), a="c"), w=1.3, h=0.2)
face_label("L", 0.63, 1.0, P("AI Infra\nBackbone", S("bold", 9.5, W), a="c", ls=1.0), w=1.2, h=0.42)
face_label("R", 0.63, 1.0, P("Hyperscale · Modular\nEdge · GPUaaS", S("med", 7, W), a="c", ls=1.15), w=1.4, h=0.34)
# 우측 배지 3개 + 연결선
BAD = [("AI B2C", 4.35, 4.3, W, B), ("AI B2B", 5.02, 4.8, MB, W), ("AI DC", 5.69, 5.32, B, W)]
for (lab, bx, by, fc, tc) in BAD:
    yy = by
    tt = (yy - A_[1]) / (R_[1] - A_[1])
    ex = A_[0] + (R_[0] - A_[0]) * tt
    line(s, ex + 0.04, yy, bx - 0.31, yy, B, 0.75)
    oval(s, ex - 0.025, yy - 0.025, 0.05, fill=B)
    oval(s, bx - 0.31, by - 0.31, 0.62, fill=fc, paras=P(lab, S("bold", 8.5, tc), a="c"))
for cxx in (1.65, 4.25):
    for o in (0, 0.09):
        poly(s, [(cxx - 0.2, 6.33 - o), (cxx, 6.15 - o), (cxx + 0.2, 6.33 - o)], line=B, lw=0.75, closed=False)
box(s, fx + 0.25, 6.5, fw - 0.5, 0.32, fill=W, line=B, lw=0.75, shape="round", adj=[0.5],
    paras=P("자체 역량과 파트너십", S("bold", 9, B), a="c"))
# 우측 텍스트 + 사진 슬롯
text(s, 6.98, 1.4, 2.7, 0.26, P("AI DC", S("bold", 11, K)), anchor="m")
text(s, 6.98, 1.75, 2.72, 5.3, [
    bp("AI DC는 대규모 연산이 필요한 고객에게 GPU 서버와 전력, 냉각, 네트워크를 함께 제공하는 사업입니다. 온결텔레콤은 전국 통신 국사를 활용해 도심 가까이에 데이터센터를 빠르게 확보합니다."),
    bp("구독형 GPU 서비스(GPUaaS)는 GPU를 직접 사지 않고 필요한 만큼 빌려 쓰는 상품입니다. 2025년 말 기준 GPU 4,096장을 운영하며, 연구기관과 AI 스타트업 210곳이 이용하고 있습니다."),
    bp("모듈형 AI DC는 컨테이너 단위로 증설하는 구조여서, 착공부터 가동까지 걸리는 기간을 24개월에서 9개월로 줄였습니다."),
])
text(s, 9.99, 1.75, 2.72, 2.8, [
    bp("Edge AI DC는 기지국 인근에 작은 연산 거점을 두어, 공장과 병원처럼 지연 시간에 민감한 고객의 요구에 대응합니다."),
    bp("Hyperscale AI DC는 수도권 2곳에 총 60MW 규모로 짓고 있으며, 2027년부터 단계적으로 가동합니다."),
])
photo(s, 9.99, 4.72, 2.72, 2.3, "IMAGE · AI 데이터센터 전경")

# ═════════════════ 07 비즈니스 모델 — 6자본 미러 표 (p009) ═════════════════
s = new(LO_M, "six-capital-mirror", "[02 본문 · GROWTH] 원본 p009 미러 비교면. 좌 Capital Input ↔ 가운데 가치창출 활동 ↔ 우 Capital Output이 같은 6행(재무·인적·지식·인프라·사회·환경)으로 맞물린다. "
        "머리는 화살표형 띠, 행 라벨 칸은 #E4EEFB, 행 구분은 1px 헤어라인. Before↔After, Risk↔Mitigation 비교에도 그대로 쓴다. 원형 카드 그리드로 바꾸지 않는다.")
title(s, "비즈니스 모델")
text(s, 0.62, 1.32, 12.09, 0.5, bp("온결텔레콤은 통신망에서 쌓은 재무·인적·지식·인프라·사회·환경 자본을 AI DC, AI B2B, AI B2C 세 사업에 투입하고, 그 결과를 다시 여섯 가지 자본의 성과로 돌려받는 순환 구조로 가치를 만듭니다. "
                                    "가운데 열의 세 사업은 각각 왼쪽·오른쪽 두 행씩을 맡습니다."))
COLS = [(0.62, 3.1, "Capital Input", MB), (3.85, 5.6, "Value Creation Activities & Mid to Long-term Strategy", B), (9.6, 3.11, "Capital Output", MB)]
for (x, w, lab, col) in COLS:
    box(s, x, 2.0, w, 0.26, fill=col, shape="pent", adj=[0.45], paras=P(lab, S("med", 7.5, W), a="c"), inset=0.1, inset_tb=0)
    box(s, x, 2.36, w, 4.64, line=HL, lw=0.75, shape="round", adj=[0.025])
CAPS = [("Financial", "coin"), ("Human", "person"), ("Intellectual", "bulb"), ("Infrastructure", "network"), ("Social", "globe"), ("Environment", "leaf")]
IN_ = [["AI 부문 설비투자 1조 2,400억 원", "통신 사업 영업현금흐름 재투자"],
       ["임직원 5,870명, AI 전문 인력 1,240명", "사내 AI 아카데미 연 2만 시간"],
       ["자체 언어모델 Gyeol-LM 3세대", "AI·네트워크 특허 누적 2,310건"],
       ["통신 국사 380곳, 전국 5G 기지국", "GPU 4,096장, AI DC 수전 96MW"],
       ["이동통신 가입자 2,450만 명", "협력사 1,180곳의 공급망"],
       ["재생에너지 전력 구매 410GWh", "국사·기지국 전력 사용 데이터"]]
OUT_ = [["연결 매출 17조 9,850억 원", "AI 사업 매출 1조 1,480억 원"],
        ["AI 전문 인력 전년 대비 310명 증가", "직무 전환 교육 수료 2,140명"],
        ["AI 특허 출원 186건(2025)", "오픈소스 모델 3종 공개"],
        ["AI DC 수전 용량 96MW 확보", "기업 고객 GPU 평균 가동률 78%"],
        ["AI 돌봄 서비스 이용자 8.2만 명", "디지털 취약계층 교육 3.6만 명"],
        ["AI 에너지 절감 120.0GWh", "온실가스 54,804tCO2eq 감축"]]
rh = 4.64 / 6
for (x, w, data) in ((0.62, 3.1, IN_), (9.6, 3.11, OUT_)):
    for r in range(6):
        y = 2.36 + r * rh
        box(s, x + 0.05, y + 0.05, 0.74, rh - 0.1, fill=FB)
        text(s, x + 0.05, y + 0.08, 0.74, 0.17, P(CAPS[r][0], S("med", 6.5, MB), a="c"), anchor="m")
        icon(s, CAPS[r][1], x + 0.42, y + 0.5, z=0.11)
        text(s, x + 0.9, y + 0.06, w - 1.0, rh - 0.12, [bul(t) for t in data[r]], anchor="m")
        if r:
            line(s, x + 0.86, y, x + w - 0.08, y, HL, 0.5)
VAL = [("AI DC", "server", [("구독형 GPU(GPUaaS)", "GPU 4,096장 운영, 이용 기관 210곳"), ("모듈형 AI DC", "유휴 국사 12곳 전환, 구축 기간 24개월 → 9개월")]),
       ("AI B2B", "building", [("기업용 AI 에이전트", "상담·마케팅·제조 등 6개 업무 영역에 공급"), ("AI 클라우드 전환", "공공·금융 고객 340곳의 시스템 이전 완료")]),
       ("AI B2C", "chat", [("개인 AI 비서 Noa", "월간 이용자 820만 명, 통화 요약·일정 관리"), ("AI 돌봄 서비스", "홀로 사는 어르신 8.2만 명 안부 확인")])]
gh_ = 4.64 / 3
for r, (lab, ic, items) in enumerate(VAL):
    y = 2.36 + r * gh_
    box(s, 3.9, y + 0.05, 0.8, gh_ - 0.1, fill=FB)
    text(s, 3.9, y + 0.42, 0.8, 0.2, P(lab, S("bold", 8.5, B), a="c"), anchor="m")
    icon(s, ic, 4.3, y + 0.86, z=0.14)
    paras = []
    for (t, d) in items:
        paras.append(P(t, S("bold", 8, K), ls=1.3, sb=2))
        paras.append(bul(d, sa=5))
    text(s, 4.85, y + 0.1, 4.45, gh_ - 0.2, paras, anchor="m")
    if r:
        line(s, 4.78, y, 9.38, y, HL, 0.5)

# ═════════════════ 08 Special Report — 버스트 변주 (p014) ═════════════════
s = new(LO_M, "special-report", "[02 본문 · GROWTH] 원본 p014 미러 핵심 메시지면(Variant A). 좌측 좁은 칼럼에 H2(파랑)·굵은 리드 문장·짧은 단락을 두고, 우측은 동심 버스트 엠블럼을 크게 놓아 오른쪽·아래로 잘라낸다. "
        "엠블럼은 표지와 같은 장치이므로 색을 더하지 않는다. 장의 핵심 주제 1개에만 쓴다.")
title(s, "Special Report")
CX, CY, R = 10.75, 4.35, 3.6
box(s, CX - R * 1.22, CY - R * 1.22, R * 2.44, R * 2.44, line=HB, lw=0.6, shape="oval")
burst(s, CX, CY, R, WIDE_RINGS, seed=11, star=0.06)
sparkle(s, 7.0, 5.62, 0.12)
text(s, 0.62, 1.42, 4.6, 0.4, P("AI 데이터센터 전환", H2B), anchor="m")
text(s, 0.62, 2.0, 4.7, 0.62, P("유휴 통신 국사를 AI 데이터센터로 바꿔 전력과 부지를 다시 씁니다", SUB, ls=1.35))
text(s, 0.62, 2.78, 4.7, 3.9, [
    bp("통신 장비가 작아지면서 전국 국사 380곳 가운데 상당수에 빈 공간과 여유 전력이 생겼습니다. 온결텔레콤은 이 중 전력·냉각 조건이 맞는 12곳을 골라 AI 데이터센터로 바꾸고 있습니다.", sa=8),
    bp("새 부지를 사지 않고 기존 전력 인입 설비를 쓰기 때문에 구축 기간은 24개월에서 9개월로 줄고, MW당 투자비는 31% 낮아졌습니다.", sa=8),
    bp("2025년 말까지 전환을 마친 국사의 수전 용량은 96MW이며, 여기서 나온 AI DC 매출은 4,120억 원입니다. 전력 사용 효율(PUE)은 1.32에서 2027년 1.18까지 낮추는 것이 목표입니다.", sa=8),
])

slate(LO_S, "TRUST", TOC[1][1], "[03 본문 · TRUST] 원본 p020 미러 챕터 슬레이트(두 번째 장). 레이아웃만 바꾸면 상단 활성 탭이 TRUST로 바뀐다. "
      "거대 장 이름·✦·헤어라인·우측 목차 구성은 첫 슬레이트와 같다.", "chapter-slate-2")

# ═════════════════ 10 이사회 구성 — 프로필 2×4 (p026) ═════════════════
s = new(LO_S, "director-profiles", "[03 본문 · TRUST] 원본 p026 미러 카드면. 2행×4열 8명: 이름(굵게)·직책(미디엄 블루) 아래 작은 네이티브 표(임기·약력·전문성·위원회 활동, 라벨 칸 #E4EEFB, 행 사이 헤어라인). "
        "그림자·두꺼운 테두리·사진 없이 표 구조로만 카드를 만든다. 인원·성별·재임 정보는 11번 장의 파이와 같아야 한다.")
title(s, "이사회 구성")
DIR = [("한서윤", "사외이사, 이사회 의장", "2024.03–2027.03 (최초 선임 2021.03)", ["가람대학교 경영대학 교수", "前 금융정책 자문위원회 위원", "前 상장사 감사위원장"], "경영 전략, 지배구조", "사외이사후보추천위원회(위원장), 보상위원회"),
       ("문태호", "사내이사, 대표이사 사장", "2025.03–2028.03", ["온결텔레콤 AI사업부문장", "온결텔레콤 전략기획실장", "새솔대학교 전자공학 학사"], "AI 사업, 통신 전략", "미래전략위원회"),
       ("강도윤", "사내이사, 최고재무책임자", "2023.03–2026.03", ["온결텔레콤 재무관리실장", "前 회계법인 파트너", "공인회계사"], "재무, 투자 관리", "미래전략위원회"),
       ("오민재", "기타비상무이사", "2025.03–2028.03", ["온결홀딩스 경영지원부문장", "前 온결네트웍스 대표이사", "가람대학교 경영학 석사"], "경영 관리, 재무", "미래전략위원회, 보상위원회"),
       ("윤채원", "사외이사", "2023.03–2026.03", ["누리과학기술원 AI대학원 교수", "AI 윤리 표준 포럼 위원장", "前 해외 연구소 선임연구원"], "AI 윤리, 머신러닝", "ESG위원회(위원장), 감사위원회"),
       ("백승민", "사외이사", "2024.03–2027.03", ["前 반도체 설계 기업 최고기술책임자", "前 정보통신 진흥 기관 자문위원", "새솔대학교 전기공학 박사"], "반도체, AI 인프라", "미래전략위원회, 감사위원회"),
       ("남궁현", "사외이사", "2025.03–2028.03 (최초 선임 2022.03)", ["법무법인 새솔 대표변호사", "前 지방법원 부장판사", "개인정보 분쟁조정위원"], "법률, 개인정보 보호", "감사위원회(위원장), ESG위원회"),
       ("표지환", "사외이사", "2025.03–2028.03 (최초 선임 2022.03)", ["가람대학교 컴퓨터공학과 교수", "네트워크 보안 연구센터장", "前 국가 AI 표준 전문위원"], "네트워크, 정보보안", "ESG위원회, 사외이사후보추천위원회")]
cw, cg = 2.82, 0.27
for i, (nm_, role, term, car, exp, com) in enumerate(DIR):
    x = 0.62 + (i % 4) * (cw + cg)
    y = 1.42 + (i // 4) * 2.82
    text(s, x, y, cw, 0.28, P(nm_, S("bold", 12, K, spc=-0.2)), anchor="m")
    text(s, x, y + 0.29, cw, 0.22, P(role, S("reg", 8.5, MB)), anchor="m")
    tb = Table(s, x, y + 0.64, [0.6, cw - 0.6], [0.26, 0.56, 0.26, 0.42])
    for r, (lab, val) in enumerate((("임기", P(term, SM)), ("약력", [bul(c, ls=1.25, sa=0) for c in car]), ("전문성", P(exp, SM)), ("위원회\n활동", P(com, SM, ls=1.25)))):
        tb.cell(r, 0, P(lab, SMB, ls=1.15), anchor="m")
        tb.cell(r, 1, val, anchor="m")
        tb.fill(r, 0, FB)
        if r < 3:
            tb.hline(r, HL, 0.5)
    tb.hline(0, K, 0.75, side="T")
    tb.hline(3, HL, 0.5)
    tb.finalize()

# ═════════════════ 11 이사회 운영 — 선출 프로세스 + 파이 4종 (p024) ═════════════════
s = new(LO_S, "board-pies-process", "[03 본문 · TRUST] 원본 p024 미러. 좌상 순환형 4단 프로세스(마지막 노드만 인디고 솔리드), 우상 파이 4종(3톤, 세그먼트 안 흰 % 라벨, 재임기간만 도넛), "
        "하단 네이티브 표 2개. 파이 값은 10번 장 8명의 구성과 맞춘다(사외 5·사내 2·기타비상무 1).")
title(s, "이사회 운영")
hdr(s, 0.62, 1.4, 5.68, "이사 선출 프로세스")
FLOW = [(0.62, 1.95, "후보군 발굴", "산업·기술·법률 전문가 풀을 상시 관리합니다(2025년 말 64명).", W, K, "people"),
        (3.9, 1.95, "자격 검증", "독립성 기준 5개 항목과 이해관계 상충 여부를 확인합니다.", W, K, "shield"),
        (3.9, 3.4, "사외이사후보추천위원회", "사외이사 3인으로 구성되며, 후보를 2배수로 추천합니다.", FB, K, "building"),
        (0.62, 3.4, "주주총회 선임", "보통결의로 선임하며, 임기는 3년입니다.", B, W, "person")]
for (x, y, t, d, fc, tc, ic) in FLOW:
    box(s, x, y, 2.4, 0.95, fill=fc, line=None if fc != W else HL, lw=0.75, shape="round", adj=[0.08])
    icon(s, ic, x + 0.3, y + 0.32, z=0.12, c=MB if fc != B else W)
    text(s, x + 0.58, y + 0.14, 1.72, 0.24, P(t, S("bold", 8.5, B if fc != B else W)), anchor="m")
    text(s, x + 0.2, y + 0.46, 2.08, 0.42, P(d, S("reg", 7.5, tc), ls=1.3))
line(s, 3.06, 2.425, 3.86, 2.425, G, 1.0, tail="triangle")
line(s, 5.1, 2.94, 5.1, 3.36, G, 1.0, tail="triangle")
line(s, 3.86, 3.875, 3.06, 3.875, G, 1.0, tail="triangle")
hdr(s, 0.62, 4.62, 5.68, "2025년 이사회 활동")
tb = Table(s, 0.62, 5.0, [1.7, 1.2, 2.78], [0.36] * 4)
ACT = [("개최 횟수", "11회", "정기 4회, 임시 7회"), ("상정 안건", "42건", "의결 31건, 보고 11건"),
       ("평균 출석률", "97.7%", "연인원 88명 중 86명 출석"), ("사외이사 비율", "62.5%", "전체 8인 중 5인")]
for r, (a, b2, c2) in enumerate(ACT):
    tb.cell(r, 0, P(a, SMB))
    tb.cell(r, 1, P(b2, S("bold", 10, B), a="r"), mr=0.15)
    tb.cell(r, 2, P(c2, SM), ml=0.15)
    tb.fill(r, 0, FB)
    tb.hline(r, HL, 0.5)
tb.hline(0, K, 0.75, side="T")
tb.finalize()
hdr(s, 6.75, 1.4, 5.96, "이사회 구성", "2025.12.31 기준, 총 8인")
PIES = [("독립성", ["사외이사", "사내이사", "기타비상무"], [62.5, 25.0, 12.5], None),
        ("성별", ["남성", "여성"], [75.0, 25.0], None),
        ("재임기간", ["2년 미만", "2~4년", "4년 이상"], [37.5, 50.0, 12.5], "평균\n2.7년"),
        ("전문 분야", ["경영·재무", "기술·AI", "법률·ESG"], [50.0, 37.5, 12.5], None)]
PC = [B, MB, CG]
for i, (nm_, cats, vals, hole) in enumerate(PIES):
    cxp = 6.75 + 0.745 + i * 1.49
    d = 1.2
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series(nm_, vals, number_format="0.0")
    ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT if hole else XL_CHART_TYPE.PIE, E(cxp - d / 2), E(1.92), E(d), E(d), cd).chart
    chart_base(ch, 7, W, plot_layout=(0.02, 0.02, 0.96, 0.96))
    pl = ch.plots[0]
    pl.vary_by_categories = True
    ser = pl.series[0]
    for k in range(len(vals)):
        fill_of(ser.points[k].format, PC[k], line=W, lw=1.0)
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format = "0.0"
    dl.number_format_is_linked = False
    dl.font.size = Pt(7)
    dl.font.color.rgb = rgb(W)
    if hole:
        hs = ch._chartSpace.find(".//" + qn("c:holeSize"))
        if hs is not None:
            hs.set("val", "52")
        text(s, cxp - 0.3, 1.92 + d / 2 - 0.17, 0.6, 0.34, P(hole, S("bold", 7, B), a="c", ls=1.1), anchor="m")
    else:
        dl.position = XL_LABEL_POSITION.INSIDE_END
    chart_fonts(ch)
    text(s, cxp - 0.6, 3.2, 1.2, 0.22, P(nm_, S("bold", 8.5, K), a="c"), anchor="m")
    cnt = [round(v * 8 / 100) for v in vals]
    for k, c_ in enumerate(cats):
        yy = 3.48 + k * 0.18
        box(s, cxp - 0.5, yy + 0.05, 0.08, 0.08, fill=PC[k])
        text(s, cxp - 0.38, yy, 1.0, 0.18, P(f"{c_} {cnt[k]}인", S("reg", 7, K)), anchor="m")
hdr(s, 6.75, 4.62, 5.96, "사외이사 독립성 기준")
IND = ["최근 2년 내 회사·계열회사 임직원 근무 이력 없음", "최대주주 및 그 특수관계인에 해당하지 않음",
       "회사와 연 1억 원 이상 거래 관계 없음", "최근 3년 내 외부감사인 소속 이력 없음", "회사 6년, 계열사 포함 9년 초과 재직 없음"]
tb = Table(s, 6.75, 5.0, [4.86, 1.1], [0.28] + [0.27] * 5)
tb.cell(0, 0, P("기준", S("bold", 7.5, B)))
tb.cell(0, 1, P("5인 충족", S("bold", 7.5, B), a="c"))
tb.fill(0, 0, FB)
tb.fill(0, 1, FB)
for r, t in enumerate(IND, start=1):
    tb.cell(r, 0, P(t, SM))
    tb.cell(r, 1, P("", SM))
    tb.hline(r, HL, 0.5)
tb.hline(0, K, 0.75, side="T")
tb.finalize()
for r in range(1, 6):
    x, y, w, h = tb.cell_xy(r, 1)
    oval(s, x + w / 2 - 0.05, y + h / 2 - 0.05, 0.1, fill=B)
text(s, 0.62, 6.8, 11.5, 0.2, P("* 재임기간은 최초 선임일부터 2025년 12월 31일까지. 비율은 8인 기준이며 소수점 둘째 자리에서 반올림", META))

# ═════════════════ 12 리스크 관리 — 세로 프로세스 (p018) ═════════════════
s = new(LO_S, "risk-process", "[03 본문 · TRUST] 원본 p018 미러. ▶︎ 칩 + 검정 H2 아래 좌측 2칼럼 본문, 우측은 Process 열(둥근 #E4EEFB 상자 + 라인 아이콘, 마지막 단계만 인디고 솔리드)과 "
        "Action Plan 열(헤어라인 상자 + 불릿)이 행으로 맞물린다. 단계 수는 3~5개까지 같은 간격으로 늘리거나 줄인다.")
title(s, "리스크 관리")
chip(s, 0.62, 1.3, "위험 관리")
text(s, 0.62, 1.62, 6, 0.3, P("리스크 관리 체계", H2K), anchor="m")
text(s, 0.62, 2.1, 2.8, 4.7, [
    bp("온결텔레콤은 사업 운영 중 생기는 재무·운영·AI·기후 리스크를 하나의 체계로 관리합니다. 리스크관리위원회가 분기마다 전사 리스크 목록을 갱신하고, 영향도와 발생 가능성을 5점 척도로 평가해 우선순위를 정합니다."),
    bp("2025년에는 생성형 AI의 오답과 편향, 학습 데이터의 개인정보 노출, 데이터센터 전력 수급을 새 핵심 리스크로 추가했습니다."),
])
text(s, 3.72, 2.1, 2.8, 4.7, [
    bp("식별한 리스크마다 담당 임원과 관리 지표를 정하고, 개선 계획의 이행 결과를 이사회 산하 ESG위원회에 반기마다 보고합니다."),
    bp("보고 결과는 다음 해 사업 계획과 투자 우선순위에 반영됩니다. 리스크 관리가 한 번의 점검으로 끝나지 않고 경영 계획 안에서 순환하도록 하기 위해서입니다."),
])
box(s, 6.85, 1.62, 1.95, 0.27, fill=FB, shape="round", adj=[0.5], paras=P("Process", S("bold", 8, B), a="c"), inset_tb=0)
box(s, 8.95, 1.62, 3.76, 0.27, fill=FB, shape="round", adj=[0.5], paras=P("주요 Action Plan", S("bold", 8, B), a="c"), inset_tb=0)
RP = [("리스크 식별 및\n중요도 평가", "target", ["전사 리스크 목록 48개 항목을 분기마다 갱신", "영향도 × 발생 가능성 5점 척도로 평가", "상위 12개를 핵심 리스크로 선정"]),
      ("지표 및\n목표 설정", "chart", ["핵심 리스크별 관리 지표(KRI) 지정", "허용 한도를 넘으면 경보가 울리도록 기준 설정", "리스크마다 담당 임원을 명시"]),
      ("개선 계획\n수립 및 실행", "gear", ["AI 서비스 출시 전 위험 평가 의무화", "데이터센터 전력 인입을 이중화", "개인정보 비식별 처리 자동화"]),
      ("이행 결과 보고 및\n경영 계획 반영", "cycle", ["ESG위원회 반기 보고(2025년 2회)", "이사회 연 1회 리스크 심의", "다음 해 사업 계획·투자 우선순위에 반영"])]
for r, (lab, ic, acts) in enumerate(RP):
    y = 2.05 + r * 1.22
    last = r == len(RP) - 1
    box(s, 6.85, y, 1.95, 1.0, fill=B if last else FB, shape="round", adj=[0.1])
    text(s, 6.98, y + 0.1, 1.25, 0.8, P(lab, S("bold", 8.5, W if last else B), ls=1.3), anchor="m")
    icon(s, ic, 8.45, y + 0.5, z=0.15, c=W if last else MB)
    box(s, 8.95, y, 3.76, 1.0, line=HL, lw=0.75, shape="round", adj=[0.1])
    text(s, 9.12, y + 0.08, 3.45, 0.84, [bul(a_, S("reg", 8, K), ls=1.4) for a_ in acts], anchor="m")
    if not last:
        line(s, 7.825, y + 1.02, 7.825, y + 1.2, G, 1.0, tail="triangle")

# ═════════════════ 13 AI 거버넌스 — 세로 조직 스택 (p046) ═════════════════
s = new(LO_S, "governance-stack", "[03 본문 · TRUST] 원본 p046 미러 계층도. 좌측 2칼럼 본문, 우측은 위에서 아래로 내려가는 조직 노드(상위 기구 미디엄 블루, 핵심 책임자 1개만 인디고, 실무 조직 #E4EEFB)와 "
        "노드별 역할 불릿이 점선으로 연결된다. 노드를 추가하면 0.68in 간격을 유지한다.")
title(s, "AI 거버넌스")
chip(s, 0.62, 1.3, "거버넌스")
text(s, 0.62, 1.62, 6, 0.3, P("책임과 역할", H2K), anchor="m")
text(s, 0.62, 2.1, 2.8, 4.6, [
    bp("AI가 사업 전반에 쓰이는 만큼, 온결텔레콤은 AI에 관한 의사결정이 이사회에서 현장까지 한 줄로 이어지도록 거버넌스를 설계했습니다."),
    bp("이사회는 AI 중장기 전략과 위험 관리 방향을 승인하고, ESG위원회는 AI 윤리 원칙의 이행 상황을 반기마다 점검합니다."),
])
text(s, 3.72, 2.1, 2.8, 4.6, [
    bp("최고AI책임자(CAIO)는 전사 AI 정책을 총괄하고, AI 거버넌스 협의체를 통해 사업부별 AI 활용 계획을 조정합니다."),
    bp("2025년 새로 만든 AI 윤리 검증팀은 출시 전 모든 AI 서비스의 편향·오답·개인정보 위험을 시험합니다. 한 해 동안 서비스 37건을 검증해 9건의 출시 조건을 고쳤습니다."),
])
hdr(s, 6.85, 1.6, 5.86, "AI 거버넌스 체계")
GOV = [("이사회", MB, W, ["AI 중장기 전략과 위험 관리 방향 승인", "AI 관련 주요 투자 의결"]),
       ("ESG위원회", MB, W, ["AI 윤리 원칙 이행 상황 반기 점검", "주요 AI 리스크 사안 심의"]),
       ("CEO", W, K, ["전사 AI 전략 실행 총괄", "AI 관련 중대 사고 대응의 최종 책임"]),
       ("CAIO*", B, W, ["전사 AI 정책과 표준 수립", "AI 거버넌스 협의체 주관"]),
       ("AI 거버넌스 협의체", FB, B, ["사업부별 AI 활용 계획 조정", "분기 1회 정례 회의"]),
       ("AI 윤리 검증팀", FB, B, ["출시 전 편향·오답·개인정보 위험 시험", "2025년 37건 검증, 9건 조건 수정"]),
       ("AI 실무 그룹", FB, B, ["부서별 AI 담당자 86명 지정", "AI 사용 지침 교육과 현장 점검"])]
for r, (lab, fc, tc, ds) in enumerate(GOV):
    y = 2.05 + r * 0.66
    box(s, 6.95, y, 1.75, 0.36, fill=fc, line=HL if fc == W else None, lw=0.75, shape="round", adj=[0.3],
        paras=P(lab, S("bold", 8, tc), a="c"), inset_tb=0)
    if r < len(GOV) - 1:
        line(s, 7.825, y + 0.37, 7.825, y + 0.645, G, 0.75, tail="triangle")
    line(s, 8.75, y + 0.18, 9.0, y + 0.18, CG, 0.75, dash="dot")
    text(s, 9.08, y - 0.07, 3.63, 0.5, [bul(d_, S("reg", 7.5, K), ls=1.3, sa=0) for d_ in ds], anchor="m")
    if r:
        line(s, 9.08, y - 0.15, 12.71, y - 0.15, TL, 0.5)
text(s, 0.62, 6.8, 11, 0.2, P("* CAIO: Chief AI Officer(최고AI책임자). AI 윤리 검증팀은 2025년 3월 신설", META))

# ═════════════════ 14 윤리경영 — 표 + 연도 정원 (p037) ═════════════════
s = new(LO_S, "ethics-table-years", "[03 본문 · TRUST] 원본 p037 미러. 좌측 2칼럼 본문, 우측 상단 네이티브 표(머리 #E4EEFB·가로 헤어라인만·합계 행 검정 룰), 우측 하단 연도 정원 3개"
        "(지난 해는 흰 바탕 헤어라인, 올해만 인디고 솔리드). 표의 합계와 본문 수치가 같아야 한다.")
title(s, "윤리경영")
chip(s, 0.62, 1.3, "대응")
text(s, 0.62, 1.62, 6, 0.3, P("위반 사안의 조사와 조치", H2K), anchor="m")
text(s, 0.62, 2.1, 2.8, 4.6, [
    bp("윤리 규정 위반이 제보되면 윤리경영실이 7일 안에 조사에 착수하고, 결과는 징계위원회 심의를 거쳐 조치합니다."),
    bp("제보자의 신원은 익명 제보 시스템으로 보호하며, 제보를 이유로 한 불이익은 별도의 징계 사유로 다룹니다."),
])
text(s, 3.72, 2.1, 2.8, 4.6, [
    bp("2025년에는 윤리 규정 위반 8건을 확인해 정직 1건, 감봉 2건, 견책 2건, 경고 3건으로 조치했습니다. 위반 유형별 재발 방지 교육은 해당 부서 임직원 1,420명이 이수했습니다."),
    bp("직장 내 차별·괴롭힘으로 인한 징계는 최근 3년간 한 건도 없었습니다."),
])
hdr(s, 6.85, 1.6, 5.86, "2025년 윤리 규정 위반에 따른 조치", "(단위: 건)")
ETH = [("금품·향응 수수", "2", "정직 1, 감봉 1"), ("정보보호 규정 위반", "3", "견책 2, 경고 1"),
       ("회계 처리 부적정", "1", "감봉 1"), ("이해충돌 미신고", "2", "경고 2")]
tb = Table(s, 6.85, 2.0, [2.55, 1.0, 2.31], [0.3] + [0.3] * 4 + [0.32])
for c, h in enumerate(("구분", "건수", "조치 사항")):
    tb.cell(0, c, P(h, S("bold", 7.5, B), a="r" if c == 1 else "l"), mr=0.15 if c == 1 else 0.06, ml=0.15 if c == 2 else 0.06)
    tb.fill(0, c, FB)
for r, (a, b2, c2) in enumerate(ETH, start=1):
    tb.cell(r, 0, P(a, SM))
    tb.cell(r, 1, P(b2, SM, a="r"), mr=0.15)
    tb.cell(r, 2, P(c2, SM), ml=0.15)
    tb.hline(r, HL, 0.5)
tb.cell(5, 0, P("합계", SMB))
tb.cell(5, 1, P("8", S("bold", 8, B), a="r"), mr=0.15)
tb.cell(5, 2, P("정직 1, 감봉 2, 견책 2, 경고 3", SMB), ml=0.15)
tb.hline(4, K, 0.75)
tb.hline(5, HL, 0.5)
tb.finalize()
text(s, 6.85, 3.9, 5.86, 0.2, P("* 사안 1건당 조치 1건 기준", META))
box(s, 6.85, 4.35, 5.86, 2.4, line=HL, lw=0.75, shape="round", adj=[0.06])
text(s, 7.05, 4.5, 4.5, 0.24, P("직장 내 차별·괴롭힘에 따른 징계 건수", S("bold", 8.5, K)), anchor="m")
text(s, 10.2, 4.5, 2.35, 0.24, P("(단위: 건)", META, a="r"), anchor="m")
for i, yr in enumerate(("2023년", "2024년", "2025년")):
    cxo = 8.3 + i * 1.5
    cur = i == 2
    oval(s, cxo - 0.55, 4.95, 1.1, fill=B if cur else W, line_c=None if cur else HL, lw=0.75)
    text(s, cxo - 0.5, 5.1, 1.0, 0.2, P(yr, S("med", 7.5, W if cur else K), a="c"), anchor="m")
    text(s, cxo - 0.5, 5.3, 1.0, 0.6, P("0", S(MS5, 28, W if cur else K, spc=-0.5), a="c"), anchor="m")

# ═════════════════ 15 AI 기본 원칙 — N·E·T·AI 배지 (p048) ═════════════════
s = new(LO_S, "principle-badges", "[03 본문 · TRUST] 원본 p048 미러 핵심 메시지면(Variant B). 이니셜 정원 배지 4개(앞 3개 미디엄 블루, 종합 'AI'만 인디고) → 그 아래 카드 3개, 우측은 이니셜 캡슐 머리의 3행 표다. "
        "이니셜 원칙 이름을 바꿀 때 배지·카드·표 세 곳을 함께 바꾼다. 우상단은 사진 슬롯.")
title(s, "AI 기본 원칙")
chip(s, 0.62, 1.3, "전략")
text(s, 0.62, 1.62, 7, 0.3, P("신뢰받는 AI를 위한 세 가지 약속", H2K), anchor="m")
text(s, 0.62, 2.05, 8.9, 0.9, bp("온결텔레콤은 2024년 1월 AI 기본 원칙 ‘N·E·T·AI’를 발표했습니다. 통신 기술을 기반으로(by Network), 모두를 위해(for Everyone), 신뢰를 지키며(with Trust) AI를 만든다는 약속입니다. "
                                  "모든 AI 서비스는 기획 단계부터 이 원칙에 따라 점검합니다."))
photo(s, 9.9, 1.3, 2.81, 1.7, "IMAGE · AI 칩 클로즈업", dark=True)
box(s, 0.62, 3.2, 6.35, 3.8, line=HL, lw=0.75, shape="round", adj=[0.04])
NET = [("by ", "N", "etwork", "통신 기술 기반의", "network", ("Connectivity", "연결"), ("Reliability", "신뢰성")),
       ("for ", "E", "veryone", "모두를 향한, 모두를 위한", "people", ("Inclusion", "포용"), ("Well-being", "삶의 질")),
       ("with ", "T", "rust", "신뢰 가치 중심의", "scale", ("Transparency", "투명성"), ("Accountability", "책임성"))]
for i in range(4):
    cxo = 0.62 + 0.85 + i * 1.55
    if i < 3:
        pre, big, rest, cap = NET[i][:4]
        oval(s, cxo - 0.6, 3.38, 1.2, fill=MB, paras=P([(pre, S("med", 7, W)), (big, S(MS6, 20, W)), (rest, S("med", 9, W))], a="c"))
        text(s, cxo - 0.75, 4.64, 1.5, 0.22, P(cap, S("bold", 7.5, K), a="c"), anchor="m")
    else:
        oval(s, cxo - 0.6, 3.38, 1.2, fill=B, paras=P("AI", S(MS6, 22, W), a="c"))
for i, (pre, big, rest, cap, ic, k1, k2) in enumerate(NET):
    x = 0.82 + i * 2.02
    y = 4.98
    box(s, x, y, 1.9, 1.86, line=HL, lw=0.75, shape="round", adj=[0.06])
    box(s, x + 0.04, y + 0.04, 1.82, 0.72, fill=FB)
    text(s, x, y + 0.08, 1.9, 0.2, P((pre + big + rest).strip(), S("med", 8, MB), a="c"), anchor="m")
    icon(s, ic, x + 0.95, y + 0.5, z=0.12)
    oval(s, x + 0.84, y + 0.65, 0.22, fill=MB, paras=P(big, S("bold", 7, W), a="c"))
    for j, (en, ko) in enumerate((k1, k2)):
        yy = y + 0.92 + j * 0.46
        text(s, x, yy, 1.9, 0.4, [P(en, S("med", 7.5, K), a="c", ls=1.2), P(ko, S("reg", 7, G), a="c", ls=1.2)], anchor="m")
    line(s, x + 0.12, y + 1.36, x + 1.78, y + 1.36, HL, 0.5)
box(s, 7.25, 3.2, 5.46, 0.5, fill=MB, shape="round", adj=[0.2], paras=P("N · E · T · AI", S(MS7, 20, W, spc=1), a="c"), inset_tb=0)
DESC = ["통신망 운영에서 얻은 품질·보안 기준을 AI 서비스에 그대로 적용합니다.",
        "고령층과 장애인 등 디지털 취약계층이 쉽게 쓰는 AI를 먼저 만듭니다.",
        "AI 판단의 근거를 설명하고, 결과에 대한 책임 주체를 밝힙니다."]
for r, (pre, big, rest, cap, ic, k1, k2) in enumerate(NET):
    y = 3.86 + r * 1.06
    box(s, 7.25, y, 1.75, 0.98, fill=FB, shape="round", adj=[0.08])
    oval(s, 7.13, y + 0.37, 0.24, fill=MB, paras=P(big, S("bold", 7, W), a="c"))
    text(s, 7.38, y + 0.08, 1.55, 0.82, [P(pre.strip(), S("med", 7, MB), a="c", ls=1.1),
                                         P([(big, S(MS6, 14, MB)), (rest, S("med", 10, MB))], a="c", ls=1.0),
                                         P(cap, S("med", 7, MB), a="c", ls=1.2)], anchor="m")
    for j, (en, ko) in enumerate((k1, k2)):
        yy = y + 0.04 + j * 0.47
        text(s, 9.1, yy, 1.55, 0.44, [P(en, S("med", 7.5, K), a="c", ls=1.2), P(ko, S("reg", 7, G), a="c", ls=1.2)], anchor="m")
    line(s, 9.15, y + 0.49, 10.6, y + 0.49, HL, 0.5)
    box(s, 9.05, y, 1.65, 0.98, line=HL, lw=0.75, shape="round", adj=[0.08])
    text(s, 10.85, y + 0.06, 1.86, 0.86, P(DESC[r], S("reg", 7.5, K), ls=1.4), anchor="m")

slate(LO_K, "IMPACT", TOC[2][1], "[04 본문 · IMPACT] 세 번째 챕터 슬레이트. 원본 p003·p020과 같은 문법이며 상단 활성 탭만 IMPACT로 바뀐다. 장 이름이 길어도 크기를 줄이지 말고 오른쪽 헤어라인 길이로 흡수한다.", "chapter-slate-3")

# ═════════════════ 17 환경경영 — 가로 막대 (p025형) ═════════════════
s = new(LO_K, "energy-hbar", "[04 본문 · IMPACT] 가로 막대 원형(원본 horizontal bar 관찰). 왼쪽 한글 라벨 + 미디엄 블루 단색 막대 + 막대 끝 숫자. 좌측 본문 아래 #E4EEFB 진술 띠에서 핵심 키워드만 인디고 굵게 칠한다. "
        "막대 합계와 진술 띠 숫자가 같아야 한다.")
title(s, "환경경영")
chip(s, 0.62, 1.3, "기후변화 대응")
text(s, 0.62, 1.62, 9, 0.3, P("AI 운영 최적화로 연간 120.0GWh를 절감했습니다", H2K), anchor="m")
text(s, 0.62, 2.1, 4.6, 3.3, [
    bp("온결텔레콤이 쓰는 전력의 71%는 기지국과 국사, 데이터센터에서 나옵니다. 2023년부터 이 설비에 AI 전력 제어를 단계적으로 적용해, 트래픽이 적은 시간에는 기지국 장비를 절전 상태로 바꾸고 데이터센터 냉각 설비의 가동을 실시간으로 조정합니다."),
    bp("2025년 절감량 120.0GWh는 전년 84.6GWh보다 41.8% 늘어난 값입니다. 절감 효과가 가장 큰 곳은 데이터센터 냉각으로, 전체 절감량의 38.5%를 차지했습니다."),
])
box(s, 0.62, 5.5, 4.6, 1.05, fill=FB, shape="round", adj=[0.08])
text(s, 0.8, 5.6, 4.25, 0.85, [P([("120.0GWh", S("bold", 11, B)), (" 절감  =  온실가스 ", S("med", 9.5, K)), ("54,804tCO2eq", S("bold", 11, B)), (" 감축", S("med", 9.5, K))], ls=1.3, sa=3),
                               P("전력 배출계수 0.4567tCO2eq/MWh 적용, 2025년 기준", META, ls=1.3)], anchor="m")
hdr(s, 5.65, 2.1, 7.06, "AI 기반 에너지 절감량", "(2025년, 단위: GWh)")
cd = CategoryChartData()
cd.categories = ["데이터센터 냉각 최적화", "기지국 장비 절전 제어", "국사 공조 자동화", "사옥 빌딩 에너지 관리", "업무 차량 운행 최적화"]
cd.add_series("절감량", [46.2, 38.5, 21.4, 9.7, 4.2], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(5.65), E(2.5), E(7.06), E(4.05), cd).chart
chart_base(ch, 8.5, K, plot_layout=(0.27, 0.03, 0.64, 0.94))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale = 52
ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, K, 8.5, line=K, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 95
ser = pl.series[0]
fill_of(ser.format, MB)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = "0.0"
dl.number_format_is_linked = False
dl.font.size = Pt(8.5)
dl.font.color.rgb = rgb(K)
chart_fonts(ch)
text(s, 5.65, 6.68, 7.06, 0.2, P("* AI 제어를 적용하기 전인 2022년 같은 설비의 전력 사용량 대비 산출. 다섯 항목 합계 120.0GWh", META))

# ═════════════════ 18 환경경영 체계 — PDCA 순환 (M13) ═════════════════
s = new(LO_K, "pdca-cycle", "[04 본문 · IMPACT] 원본 M13 순환 다이어그램(p050 계열). 중앙 인디고 정원 노드 + 사방 4단계 둥근 상자(#E4EEFB) + 미디엄 블루 곡선 화살표가 시계 방향으로 돈다. "
        "우측 4행 설명과 단계 순서를 맞춘다. 단계가 3개면 120° 간격으로 다시 배치한다.")
title(s, "환경경영 체계")
chip(s, 0.62, 1.3, "운영 체계")
text(s, 0.62, 1.62, 9, 0.3, P("환경경영위원회를 중심으로 계획–실행–점검–개선을 해마다 순환합니다", H2K), anchor="m")
CCX, CCY, RR = 3.6, 4.55, 1.85
oval(s, CCX - 0.75, CCY - 0.75, 1.5, fill=B, paras=P("환경경영\n위원회", S("bold", 11, W), a="c", ls=1.2))
for (a0, a1) in ((64, 14), (-14, -64), (-116, -166), (166, 116)):
    arcpoly(s, CCX, CCY, RR, a0, a1, MB, 1.25)
STG = [("Plan", "목표 수립", 90), ("Do", "실행", 0), ("Check", "점검", -90), ("Act", "개선", 180)]
for (en, ko, a) in STG:
    sx = CCX + RR * math.cos(math.radians(a))
    sy = CCY - RR * math.sin(math.radians(a))
    box(s, sx - 0.75, sy - 0.31, 1.5, 0.62, fill=FB, shape="round", adj=[0.2],
        paras=[P(en, S("med", 7.5, MB), a="c", ls=1.1), P(ko, S("bold", 10, K), a="c", ls=1.1)], inset_tb=0)
DESC = [("Plan", "목표 수립", "2030년 온실가스 배출량을 2020년 대비 42% 줄이는 목표를 사업부별 연간 목표로 나눕니다."),
        ("Do", "실행", "AI 전력 제어, 재생에너지 구매(2025년 410GWh), 노후 장비 교체를 실행합니다."),
        ("Check", "점검", "환경경영위원회가 분기마다 목표 대비 실적을 점검하고, 외부 기관의 제3자 검증을 받습니다."),
        ("Act", "개선", "미달 항목은 원인을 분석해 다음 해 투자 계획에 반영합니다. 2025년에는 냉각 설비 교체 예산을 18% 늘렸습니다.")]
for r, (en, ko, d_) in enumerate(DESC):
    y = 2.2 + r * 1.12
    if r:
        line(s, 6.85, y - 0.06, 12.71, y - 0.06, HL, 0.5)
    else:
        line(s, 6.85, y - 0.06, 12.71, y - 0.06, K, 0.75)
    text(s, 6.85, y + 0.08, 1.5, 0.6, [P(en, S("med", 7.5, MB), ls=1.2), P(ko, S("bold", 10.5, K), ls=1.2)], anchor="t")
    text(s, 8.45, y + 0.08, 4.26, 0.9, bp(d_), anchor="t")

# ═════════════════ 19 AI Vision — 3트랙 깔때기 (p011) closing ═════════════════
s = new(LO_K, "vision-funnel", "[04 본문 · IMPACT] 원본 p011 미러 마무리면. 둥근 외곽 프레임 위에 머리 캡슐, 좌측 3단 라벨(Mission·구성요소·Vision), 진술 띠, 3트랙(아이콘 정원 → #E4EEFB 라벨 → ⇣ → 인디고 블록) → V자 깔때기 → "
        "표지와 같은 레터마크가 든 인디고 대형 캡슐. 세 장 이름은 이 다이어그램 안에서만 3축으로 나란히 둔다.")
title(s, "AI Vision")
text(s, 0.62, 1.3, 9, 0.3, P(f"AI Vision 체계({LETTER})", H2K), anchor="m")
text(s, 0.62, 1.68, 12.09, 0.5, bp("온결텔레콤의 AI Vision은 성장(GROWTH), 신뢰(TRUST), 임팩트(IMPACT) 세 축으로 이뤄집니다. "
                                  f"세 축이 모여 통신 신호를 넘어 일상을 바꾸는 회사, ‘{LETTER}’를 만듭니다."))
box(s, 0.62, 2.55, 12.09, 4.4, line=HL, lw=0.75, shape="round", adj=[0.03])
box(s, 5.37, 2.42, 2.6, 0.27, fill=MB, shape="round", adj=[0.5], paras=P("온결텔레콤의 AI Vision 체계", S("bold", 8, W), a="c"), inset_tb=0)
line(s, 1.47, 3.22, 1.47, 6.1, CG, 0.75, tail="triangle")
for (lab, y) in (("AI Mission", 2.95), ("AI 구성요소", 4.6), ("AI Vision", 6.12)):
    box(s, 0.85, y, 1.25, 0.26, fill=W, line=HL, lw=0.75, shape="round", adj=[0.5], paras=P(lab, S("med", 7.5, K), a="c"), inset_tb=0)
box(s, 2.45, 2.88, 10.05, 0.42, fill=W, line=HB, lw=1.0, shape="round", adj=[0.2], inset_tb=0,
    paras=P([("온결텔레콤은 ", S("reg", 8.5, B)), ("‘AI 스택 2.0’", S("bold", 8.5, B)), ("과 ", S("reg", 8.5, B)), ("‘자체 역량과 파트너십’", S("bold", 8.5, B)),
             ("을 바탕으로 ", S("reg", 8.5, B)), ("‘모두가 믿고 쓰는 AI’", S("bold", 8.5, B)), ("를 만듭니다", S("reg", 8.5, B))], a="c"))
TRK = [("AI Business", "온결텔레콤의 AI 사업 활동", "GROWTH", "AI 기술과 서비스", "chip"),
       ("AI Governance", "온결텔레콤이 AI를 다루는 태도", "TRUST", "AI 거버넌스와 윤리", "shield"),
       ("AI ESG", "온결텔레콤 AI 활용의 지향점", "IMPACT", "AI로 만드는 사회·환경 가치", "leaf")]
for i, (en, ko, blk, cap, ic) in enumerate(TRK):
    x = 2.45 + i * 3.4
    cxx = x + 1.625
    oval(s, cxx - 0.2, 3.42, 0.4, fill=W, line_c=MB, lw=0.75)
    icon(s, ic, cxx, 3.62, z=0.09)
    box(s, x, 3.95, 3.25, 0.62, fill=W, line=HL, lw=0.75)
    box(s, x, 3.95, 3.25, 0.31, fill=FB, paras=P(en, S("med", 8.5, MB), a="c"), inset_tb=0)
    text(s, x, 4.26, 3.25, 0.31, P(ko, S("reg", 7.5, K), a="c"), anchor="m")
    line(s, cxx, 4.6, cxx, 4.85, CG, 0.75, tail="triangle")
    box(s, x, 4.88, 3.25, 0.3, fill=B, paras=P(blk, S(MS7, 9, W, spc=0.5), a="c"), inset_tb=0)
    text(s, x, 5.2, 3.25, 0.22, P(cap, S("reg", 7.5, K), a="c"), anchor="m")
for o in (0, 0.1):
    poly(s, [(7.2, 5.47 + o), (7.475, 5.66 + o), (7.75, 5.47 + o)], line=MB, lw=1.0, closed=False)
cst = S(MS8, 30, W, spc=-1.0)
box(s, 2.45, 5.88, 10.05, 0.78, fill=B, shape="round", adj=[0.08], paras=P(LETTER, cst, a="c"), inset_tb=0)

# ═════════════════ 20 About This Report (APPENDIX) ═════════════════
s = new(LO_A, "about-report-table", "[05 본문 · APPENDIX] 부록 원형. 검정 H2 + 좌측 본문, 우측 2열 네이티브 표(라벨 칸 #E4EEFB, 위 검정 룰, 가로 헤어라인). "
        "보고 기준·검증·문의처 같은 사실 정보만 표로 넣는다. 행을 늘리면 행 높이 0.48in를 유지한다.")
title(s, "About This Report")
text(s, 0.62, 1.3, 6, 0.3, P("보고서 개요", H2K), anchor="m")
text(s, 0.62, 1.78, 4.9, 4.8, [
    bp("온결텔레콤 Annual Report 2026은 회사의 재무 성과와 AI 사업, 거버넌스, 환경·사회 활동을 하나로 엮은 통합보고서입니다. 인터랙티브 PDF로 만들어, 상단 탭으로 원하는 장에 바로 이동할 수 있습니다."),
    bp("재무 정보는 한국채택국제회계기준(K-IFRS) 연결 기준이며, 비재무 정보는 2025년 1월 1일부터 12월 31일까지의 활동을 담았습니다. 추이를 비교할 수 있도록 일부 정량 정보는 2023년부터 3개년 값을 함께 싣습니다."),
])
ABT = [("보고 기간", "2025.01.01 – 2025.12.31 (일부 2026년 상반기 포함)"), ("보고 범위", "온결텔레콤 본사 및 연결 대상 종속회사 14곳"),
       ("작성 기준", "GRI Standards 2021, IFRS S1·S2"), ("재무 기준", "한국채택국제회계기준(K-IFRS) 연결 기준"),
       ("제3자 검증", "독립 검증기관의 제한적 보증(ISAE 3000)"), ("발간", "2026년 6월, 매년 발간 (직전 보고서 2025년 6월)"),
       ("문의", "온결텔레콤 ESG전략팀 · esg@ongyeol.example")]
tb = Table(s, 6.0, 1.78, [1.45, 5.26], [0.48] * len(ABT))
for r, (a, b2) in enumerate(ABT):
    tb.cell(r, 0, P(a, S("bold", 8, K)), ml=0.12)
    tb.cell(r, 1, P(b2, S("reg", 8.5, K)), ml=0.15)
    tb.fill(r, 0, FB)
    tb.hline(r, HL, 0.5)
tb.hline(0, K, 0.75, side="T")
tb.finalize()

# ═════════════════ 21 뒤표지 (표지 호응) ═════════════════
s = new(LO_C, "back-cover", "[01 표지 · 백지] 표지 호응 뒤표지. 버스트 엠블럼을 좌하단으로 옮겨 화면 밖으로 잘라 내고, 우측에 레터마크와 발행 정보를 둔다. "
        "엠블럼 색·두께는 표지와 같게 두고 발행 정보만 바꾼다.")
burst(s, 2.25, 5.75, 3.25, COVER_RINGS, seed=5)
text(s, 10.2, 0.46, 2.55, 0.36, P("온결텔레콤", S("bold", 12, K, spc=-0.3), a="r"), anchor="m")
lst2 = S(MS8, 30, B, spc=-1.0)
lw2 = text_fit_w(P(LETTER, lst2))
text(s, 12.75 - lw2 - 0.1, 2.9, lw2 + 0.1, 0.6, P(LETTER, lst2, a="r"), anchor="m", wrap=False)
line(s, 5.75, 3.2, 12.75 - lw2 - 0.3, 3.2, HL, 0.75)
text(s, 8.2, 5.75, 4.55, 0.95, [P("온결텔레콤 Annual Report 2026", S("bold", 8.5, B), a="r", ls=1.5),
                                P("발행 2026년 6월 · 발행처 온결텔레콤 ESG전략팀", S("reg", 7.5, G), a="r", ls=1.5),
                                P("서울특별시 중구 온결로 100 · esg@ongyeol.example", S("reg", 7.5, G), a="r", ls=1.5)], anchor="b")

D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 6, 5, 8, 7, 19], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(NAMES)} warns={len(WARN)}")
