# -*- coding: utf-8 -*-
"""Blueprint Schematic Deck — v5 네이티브 템플릿 (도시·건축 설계 제안서).
가상 시나리오: 솔마루 어반엔지니어링 컨소시엄 → 새솔시 도시개발공사, 「새솔 수변 스마트지구 1단계 기본설계 제안서」.
시그니처 모티프: 구조 그리드 축선(일점쇄선) + 원형 축 버블.
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *                                   # noqa
from kit import _check_fit, _strip_style, FACE, WARN  # noqa
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 숫자 SSOT (모든 슬라이드가 여기서 읽는다) ──────────────────────────────
SITE_W, SITE_D, AREA = 1240, 1000, 124.0            # m, m, ha
LANDUSE = [("주거", 37.2), ("업무·상업", 22.3), ("공원·녹지", 31.0), ("도로·교통", 21.1), ("공공·기반", 12.4)]
HH, POP = 9800, 23520                                # 세대, 인구(세대당 2.4인)
YEARS = [str(y) for y in range(2027, 2036)]
SPEND = [1280, 2240, 2960, 3420, 3360, 2940, 2600, 1800, 1000]   # 억 원
TOTAL = 21600
CUM = [round(sum(SPEND[:i + 1]) / TOTAL * 100, 1) for i in range(9)]
PHASES = [(1, "2027–2029", 6480, 1400, "수변공원·제방·공동구"),
          (2, "2030–2032", 9720, 5600, "업무지구·중앙공원·주거 2차"),
          (3, "2033–2035", 5400, 2800, "북측 주거·구릉공원")]
COST = [("토지·보상", 3890), ("부지조성", 2810), ("기반시설", 4320), ("스마트 인프라", 2160),
        ("공공건축", 6050), ("설계·감리", 1290), ("예비비", 1080)]
EN_YRS = [str(y) for y in range(2029, 2036)]
DEMAND = [40, 85, 140, 190, 240, 280, 310]           # GWh/년
GEN = [6, 18, 38, 62, 88, 112, 130]
assert abs(sum(v for _, v in LANDUSE) - AREA) < 1e-6
assert sum(SPEND) == TOTAL == sum(p[2] for p in PHASES) == sum(v for _, v in COST)
assert [sum(SPEND[0:3]), sum(SPEND[3:6]), sum(SPEND[6:9])] == [6480, 9720, 5400]
assert sum(p[3] for p in PHASES) == HH and round(HH * 2.4) == POP
assert CUM[2] == 30.0 and CUM[5] == 75.0 and CUM[8] == 100.0

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────────
BG, GRID, HAT, CY, TXT, MUT = "0E1B3D", "2A4A8C", "3A5DA0", "4FC8E8", "E8EEF7", "8FA3C8"
CYT, CYS = "A7E3F3", "2C8DAD"       # 시안 틴트·셰이드(테마 슬롯용)
THEME = {"name": "Blueprint Schematic",
         "colors": {"dk1": BG, "lt1": TXT, "dk2": GRID, "lt2": MUT, "accent1": CY, "accent2": HAT,
                    "accent3": CYT, "accent4": MUT, "accent5": CYS, "accent6": GRID,
                    "hlink": CY, "folHlink": MUT},
         "major": "Pretendard Light", "minor": "Pretendard"}

MONOL, MONO, MONOM = face("geistmono", 300), face("geistmono", 400), face("geistmono", 500)


def M(sz, c=TXT, spc=0.0, w=400):
    return S({300: MONOL, 400: MONO, 500: MONOM}[w], sz, c, spc=spc)


T_TITLE = S("reg", 22, TXT, spc=-0.4)
T_TBL = M(6.5, MUT, 0.8)
T_TBV = S("reg", 8.5, TXT)
T_LBL = M(7, MUT, 1.0)
T_H = S("med", 12, TXT)
T_B = S("reg", 10.5, TXT)
T_BM = S("reg", 9.5, MUT)
T_SRC, T_SRCB = S("reg", 7.5, MUT), S("semi", 7.5, MUT)


def GX(i):
    return 0.2667 + 0.4 * i


def GY(j):
    return 0.35 + 0.4 * j


FX0, FX1, FY0, FY1 = GX(0), GX(32), GY(0), GY(17)     # 도면 내곽 프레임
ML, MR = GX(1), GX(31)
FRAME = (FX0 + 0.01, FY0 + 0.01, FX1 - 0.01, FY1 - 0.01)

# ── 기하 헬퍼 (kit 제안 후보: paths·hatch·dim·bubble) ──────────────────────
def set_dash(sh, val):
    ln = sh.line._get_or_add_ln()
    for t in ("a:prstDash", "a:custDash"):
        for e in ln.findall(qn(t)):
            ln.remove(e)
    pd = etree.Element(qn("a:prstDash"))
    pd.set("val", val)
    f = None
    for t in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        if ln.find(qn(t)) is not None:
            f = ln.find(qn(t))
    if f is not None:
        f.addnext(pd)
    else:
        ln.insert(0, pd)


def paths(s, contours, color=CY, lw=0.75, closed=False, fill=None, alpha=None, dashv=None, la=None, cap=None):
    """여러 윤곽을 자유형 도형 1개로(move_to). 해치·도트 그리드·나무 등 반복 선을 도형 1개로 묶는다."""
    cs = [c for c in contours if c and len(c) >= 2]
    if not cs:
        return None
    xs = [p[0] for c in cs for p in c]
    ys = [p[1] for c in cs for p in c]
    if max(xs) - min(xs) < 0.002 or max(ys) - min(ys) < 0.002:   # 퇴화 경계(폭·높이 0) 방지
        cs.append([(min(xs) - 0.002, min(ys) - 0.002), (min(xs) - 0.0015, min(ys) - 0.0015)])
    c0 = cs[0]
    fb = s.shapes.build_freeform(E(c0[0][0]), E(c0[0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in c0[1:]], close=closed)
    for c in cs[1:]:
        fb.move_to(E(c[0][0]), E(c[0][1]))
        fb.add_line_segments([(E(x), E(y)) for x, y in c[1:]], close=closed)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    if fill:
        set_fill(sh, fill, alpha=alpha)
    else:
        sh.fill.background()
    if color:
        sh.line.color.rgb = rgb(color)
        sh.line.width = Pt(lw)
        if dashv:
            set_dash(sh, dashv)
        if la is not None:
            line_alpha(sh, la)
        if cap:
            sh.line._get_or_add_ln().set("cap", cap)
    else:
        sh.line.fill.background()
    return sh


def circ(cx, cy, r, n=36, ry=None):
    ry = r if ry is None else ry
    return [(cx + r * math.cos(2 * math.pi * k / n), cy + ry * math.sin(2 * math.pi * k / n)) for k in range(n)]


def clip_seg(p, q, r):
    x0, y0, x1, y1 = r
    t0, t1 = 0.0, 1.0
    dx, dy = q[0] - p[0], q[1] - p[1]
    for pp, qq in ((-dx, p[0] - x0), (dx, x1 - p[0]), (-dy, p[1] - y0), (dy, y1 - p[1])):
        if abs(pp) < 1e-12:
            if qq < 0:
                return None
        else:
            t = qq / pp
            if pp < 0:
                t0 = max(t0, t)
            else:
                t1 = min(t1, t)
    if t0 >= t1:
        return None
    return [(p[0] + t0 * dx, p[1] + t0 * dy), (p[0] + t1 * dx, p[1] + t1 * dy)]


def clip_line(pts, r):
    out, cur = [], []
    for a, b in zip(pts[:-1], pts[1:]):
        sg = clip_seg(a, b, r)
        if sg is None:
            if cur:
                out.append(cur)
                cur = []
            continue
        if cur and abs(cur[-1][0] - sg[0][0]) < 1e-9 and abs(cur[-1][1] - sg[0][1]) < 1e-9:
            cur.append(sg[1])
        else:
            if cur:
                out.append(cur)
            cur = [sg[0], sg[1]]
    if cur:
        out.append(cur)
    return out


def hatch_segs(poly, ang=45, pitch=0.06):
    """임의 다각형(짝수-홀수 규칙) 안쪽 해치 선분. 전역 위상 정렬 → 인접 도형 해치가 이어진다."""
    a = math.radians(ang)
    dx, dy = math.cos(a), math.sin(a)
    nx, ny = -dy, dx
    ps = [p[0] * nx + p[1] * ny for p in poly]
    k = math.floor(min(ps) / pitch) + 1
    segs = []
    while k * pitch < max(ps):
        c = k * pitch
        ts = []
        for i in range(len(poly)):
            p, q = poly[i], poly[(i + 1) % len(poly)]
            sp, sq = p[0] * nx + p[1] * ny - c, q[0] * nx + q[1] * ny - c
            if (sp > 0) != (sq > 0):
                t = sp / (sp - sq)
                x, y = p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])
                ts.append((x * dx + y * dy, x, y))
        ts.sort()
        for j in range(0, len(ts) - 1, 2):
            segs.append([(ts[j][1], ts[j][2]), (ts[j + 1][1], ts[j + 1][2])])
        k += 1
    return segs


def bubble(s, cx, cy, d, label, st, lw=0.75, color=CY):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=BG, line=color, lw=lw, shape="oval",
               paras=P(label, st, a="c"), inset=0, inset_tb=0, anchor="m", check=False)


def wipe(s, x, y, w, h, paras, anchor="m", inset=0.03):
    """CAD 와이프아웃: 배경색 채움 텍스트(해치·선 위 라벨 가독성)."""
    return box(s, x, y, w, h, fill=BG, paras=paras, anchor=anchor, inset=inset, inset_tb=0.01, check=False)


def lbl(s, x, y, w, h, paras, anchor="t", a=None):
    return text(s, x, y, w, h, paras, anchor=anchor, wrap=False, check=False)


def dim(s, p1, p2, off, label=None, st=None, color=CY, lw=0.5, lbl_off=0.11, wbox=1.6, lpos=0.5):
    """건축 치수선: 보조선 + 치수선 + 45° 사선 틱(건축식) + 치수 문자."""
    (x1, y1), (x2, y2) = p1, p2
    L = math.hypot(x2 - x1, y2 - y1)
    ux, uy = (x2 - x1) / L, (y2 - y1) / L
    nx, ny = uy, -ux
    sg = 1 if off >= 0 else -1
    a1 = (x1 + nx * off, y1 + ny * off)
    a2 = (x2 + nx * off, y2 + ny * off)
    g, e = 0.04 * sg, off + 0.06 * sg
    cs = [[(x1 + nx * g, y1 + ny * g), (x1 + nx * e, y1 + ny * e)],
          [(x2 + nx * g, y2 + ny * g), (x2 + nx * e, y2 + ny * e)],
          [(a1[0] - ux * 0.05, a1[1] - uy * 0.05), (a2[0] + ux * 0.05, a2[1] + uy * 0.05)]]
    paths(s, cs, color, lw)
    tx, ty = (ux + nx) * 0.7071 * 0.055, (uy + ny) * 0.7071 * 0.055
    paths(s, [[(a[0] - tx, a[1] - ty), (a[0] + tx, a[1] + ty)] for a in (a1, a2)], color, 1.25)
    if label:
        mx = a1[0] + (a2[0] - a1[0]) * lpos + nx * lbl_off * sg
        my = a1[1] + (a2[1] - a1[1]) * lpos + ny * lbl_off * sg
        rot = math.degrees(math.atan2(uy, ux)) % 360
        if 60 <= rot <= 120 or 240 <= rot <= 300:
            rot = rot + 180 if rot < 180 else rot
        elif 120 < rot < 240:
            rot = (rot + 180) % 360
        text(s, mx - wbox / 2, my - 0.09, wbox, 0.18, P(label, st or M(7.5, TXT), a="c"),
             anchor="m", wrap=False, check=False, rot=round(rot, 2) % 360)


def level(s, x, y, label, st, color=CY, lx=None, tw=1.9):
    """레벨 기호 ▽ + 기준선 + 표고 라벨."""
    paths(s, [[(x - 0.055, y - 0.095), (x + 0.055, y - 0.095), (x, y)]], color, 0.6, closed=True)
    line(s, x - 0.13, y, x + 0.22, y, color, 0.6)
    lbl(s, x + 0.1 if lx is None else lx, y - 0.25, tw, 0.16, P(label, st))


def north(s, cx, cy, r, ang=0):
    a = math.radians(ang)

    def rt(x, y):
        return (cx + x * math.cos(a) - y * math.sin(a), cy + x * math.sin(a) + y * math.cos(a))
    paths(s, [circ(cx, cy, r, 48)], CY, 0.5, closed=True)
    tip, L, C, R = rt(0, -r * 1.4), rt(-r * 0.36, r * 0.62), rt(0, r * 0.25), rt(r * 0.36, r * 0.62)
    paths(s, [[tip, L, C]], CY, 0.5, closed=True, fill=CY)
    paths(s, [[tip, C, R]], CY, 0.5, closed=True)
    nx, ny = rt(0, -r * 1.4 - 0.12)
    lbl(s, nx - 0.15, ny - 0.09, 0.3, 0.18, P("N", M(8, CY), a="c"), anchor="m")


def scale_bar(s, x, y, sc, marks=(0, 50, 100, 200), unit="m"):
    for i in range(len(marks) - 1):
        x0, x1 = x + marks[i] * sc, x + marks[i + 1] * sc
        box(s, x0, y, x1 - x0, 0.05, fill=CY if i % 2 == 0 else None, line=CY, lw=0.5)
    for m_ in marks:
        lbl(s, x + m_ * sc - 0.2, y + 0.07, 0.4, 0.14, P(str(m_), M(6.5, MUT), a="c"))
    lbl(s, x + marks[-1] * sc + 0.08, y - 0.04, 0.4, 0.14, P(unit, M(6.5, MUT)))


def sec_mark(s, cx, cy, d, label, dvec, sheet=None):
    r = d / 2
    ux, uy = dvec
    px, py = -uy, ux
    tip = (cx + ux * (r + 0.11), cy + uy * (r + 0.11))
    paths(s, [[(cx + px * r * 0.8, cy + py * r * 0.8), tip, (cx - px * r * 0.8, cy - py * r * 0.8)]],
          CY, 0.5, closed=True, fill=CY)
    bubble(s, cx, cy, d, label, M(7.5, TXT, w=500), lw=0.75)
    if sheet:
        lbl(s, cx - 0.35, cy + r + 0.02, 0.7, 0.14, P(sheet, M(6.5, MUT), a="c"))


def keytag(s, x, y, code, target=None, emph=False):
    if target:
        line(s, x + 0.17, y + 0.1, target[0], target[1], CY, 0.5)
        box(s, target[0] - 0.03, target[1] - 0.03, 0.06, 0.06, fill=CY, shape="oval")
    box(s, x, y, 0.34, 0.2, fill=CY if emph else BG, line=CY, lw=0.6,
        paras=P(code, M(7, BG if emph else CY, w=500), a="c"), inset=0, inset_tb=0, check=False)


def rev_cloud(s, x, y, w, h, r=0.055, lw=0.75):
    pts = []
    corners = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    for i in range(4):
        p, q = corners[i], corners[(i + 1) % 4]
        L = math.hypot(q[0] - p[0], q[1] - p[1])
        ux, uy = (q[0] - p[0]) / L, (q[1] - p[1]) / L
        ox, oy = uy, -ux                         # 시계방향 외곽 → 바깥 법선
        n = max(1, round(L / (2 * r)))
        rr = L / n / 2
        for k in range(n):
            cxk = p[0] + ux * rr * (2 * k + 1)
            cyk = p[1] + uy * rr * (2 * k + 1)
            for t in range(0, 8):
                th = math.pi * t / 8
                pts.append((cxk - ux * rr * math.cos(th) + ox * rr * math.sin(th),
                            cyk - uy * rr * math.cos(th) + oy * rr * math.sin(th)))
    return paths(s, [pts], CY, lw, closed=True)


def delta(s, cx, cy, size, letter):
    h = size * 0.866
    paths(s, [[(cx, cy - h * 0.62), (cx + size / 2, cy + h * 0.38), (cx - size / 2, cy + h * 0.38)]],
          CY, 0.75, closed=True)
    lbl(s, cx - 0.15, cy - 0.06, 0.3, 0.16, P(letter, M(6.5, CY, w=500), a="c"), anchor="m")


def source(s, src, w=8.6):
    paras = []
    for ln_ in src.split("\n"):
        if ":" in ln_[:4]:
            k, v = ln_.split(":", 1)
            paras.append(P([(k + ":", T_SRCB), (v, T_SRC)], ls=1.2))
        else:
            paras.append(P(ln_, T_SRC, ls=1.2))
    text(s, ML, 6.40, w, 0.32, paras)


# ── 부지 평면 (평면 좌표 m: u=동, v=남, 부지 중심 원점) ──────────────────
COLS = [(-600, -430), (-400, -230), (-200, -30), (30, 200), (230, 400), (430, 600)]
ROWS = [(-480, -330), (-300, -150), (-120, 30), (60, 210), (240, 310)]
PARKV = (-600, 340, 600, 480)
OFFICE = {(2, 0), (3, 0), (2, 1), (3, 1), (4, 0)}
PARKB = {(2, 2), (3, 2), (0, 0)}
PUBLIC = {(5, 0), (1, 2), (4, 4)}
PHASE = {}
for _k in [(0, 4), (1, 4), (2, 4), (5, 0), (4, 4)]:
    PHASE[_k] = 1
for _k in [(0, 3), (1, 3), (2, 3), (3, 3), (4, 3), (5, 3), (3, 4), (5, 4), (4, 2), (5, 2), (0, 2),
           (2, 1), (3, 1), (2, 0), (3, 0), (2, 2), (3, 2), (1, 2)]:
    PHASE[_k] = 2
for _k in [(1, 0), (0, 1), (1, 1), (4, 1), (5, 1), (4, 0), (0, 0)]:
    PHASE[_k] = 3
assert len(PHASE) == 30
PAVIL = [(40, 380, 100, 440), (-380, 380, -320, 440), (360, 385, 410, 435)]
AX_U = [(-415, "A"), (-215, "B"), (0, "C"), (215, "D"), (415, "E")]
AX_V = [(-315, "1"), (-135, "2"), (45, "3"), (225, "4"), (325, "5")]
SEC_U = 72                       # 단면 A–A′ 절단 위치(업무 타워 관통)


def brect(k):
    (u0, u1), (v0, v1) = COLS[k[0]], ROWS[k[1]]
    return u0, v0, u1, v1


def footprints(k):
    u0, v0, u1, v1 = brect(k)
    out = []
    if k in OFFICE:
        out += [(u0 + 10, v0 + 10, u1 - 10, v1 - 10), (u0 + 20, v0 + 20, u0 + 64, v0 + 64),
                (u1 - 64, v1 - 64, u1 - 20, v1 - 20)]
    elif k in PUBLIC:
        out.append((u0 + 22, v0 + 22, u1 - 22, v1 - 22))
        if v1 - v0 > 120:
            out.append((u0 + 52, v0 + 52, u1 - 52, v1 - 52))
    elif k not in PARKB:
        n = int((v1 - v0 - 38) / 45) + 1
        mid = (u0 + u1) / 2
        for j in range(n):
            vv = v0 + 12 + j * 45
            out += [(u0 + 12, vv, mid - 8, vv + 14), (mid + 8, vv, u1 - 12, vv + 14)]
    return out


def tree_pts(u0, v0, u1, v1, step=26):
    out, j, v = [], 0, v0 + 14
    while v <= v1 - 14:
        u = u0 + 14 + (j % 2) * step / 2
        while u <= u1 - 14:
            pu, pv = u + 4 * math.sin(u * 0.37 + v * 0.11), v + 3 * math.cos(u * 0.21)
            if not any(a - 12 <= pu <= c + 12 and b - 12 <= pv <= d + 12 for a, b, c, d in PAVIL):
                out.append((pu, pv))
            u += step
        v += step
        j += 1
    return out


class Plan:
    def __init__(self, cx, cy, sc, ang):
        self.cx, self.cy, self.sc, self.deg = cx, cy, sc, ang
        a = math.radians(ang)
        self.c, self.sn = math.cos(a), math.sin(a)

    def T(self, u, v):
        return (self.cx + self.sc * (u * self.c - v * self.sn), self.cy + self.sc * (u * self.sn + v * self.c))

    def R(self, u0, v0, u1, v1):
        return [self.T(u0, v0), self.T(u1, v0), self.T(u1, v1), self.T(u0, v1)]

    @property
    def dn(self):      # 북쪽 단위벡터(시트)
        return (self.sn, -self.c)

    @property
    def dw(self):
        return (-self.c, -self.sn)


def site_plan(s, pl, clip, full=True, phase_view=None, bubbles=True, bub_d=0.24, dims=False,
              landmark=False, section=False, river_label=False):
    T = pl.T
    if full:
        water = [clip_seg(T(-5000, vv), T(5000, vv), clip) for vv in range(546, 716, 13)]
        paths(s, [w for w in water if w], HAT, 0.5)
        lv = clip_seg(T(-5000, 514), T(5000, 514), clip)
        if lv:
            paths(s, [lv], CY, 0.5, dashv="sysDash", la=0.7)
    banks = [clip_seg(T(-5000, vv), T(5000, vv), clip) for vv in (530, 720)]
    paths(s, [b for b in banks if b], CY, 0.75 if full else 0.5)
    keys = [(ci, ri) for ci in range(6) for ri in range(5)]
    if phase_view is None:
        paths(s, [pl.R(*brect(k)) for k in keys] + [pl.R(*PARKV)], CY, 0.75 if full else 0.5, closed=True)
    else:
        ph = dict(PHASE)
        past = [pl.R(*brect(k)) for k in keys if ph[k] < phase_view]
        cur = [pl.R(*brect(k)) for k in keys if ph[k] == phase_view]
        fut = [pl.R(*brect(k)) for k in keys if ph[k] > phase_view]
        park = pl.R(*PARKV)
        (past if phase_view > 1 else cur).append(park)
        if past:
            segs = []
            for pg in past:
                segs += hatch_segs(pg, 45, 0.05)
            paths(s, segs, HAT, 0.6)
            paths(s, past, CY, 0.5, closed=True)
        if cur:
            paths(s, cur, CY, 1.0, closed=True, fill=CY, alpha=0.22)
        if fut:
            paths(s, fut, MUT, 0.5, closed=True, dashv="sysDash", la=0.8)
    if full:
        fp = [pl.R(*r) for k in keys for r in footprints(k)] + [pl.R(*r) for r in PAVIL]
        paths(s, fp, CY, 0.5, closed=True, la=0.75)
        tp = []
        for k in [(2, 2), (3, 2)]:
            tp += tree_pts(*brect(k))
        tp += tree_pts(*PARKV, step=30)
        rr = 7 * pl.sc
        paths(s, [circ(*T(u, v), rr, 10) for u, v in tp], CY, 0.4, closed=True, la=0.55)
        loops = []
        for kk, r0 in enumerate((72, 54, 37, 20)):
            pts = []
            for t in range(41):
                th = 2 * math.pi * t / 40
                rr_ = r0 * (1 + 0.08 * math.sin(3 * th + kk) + 0.05 * math.sin(5 * th + 2))
                pts.append(T(-515 + rr_ * math.cos(th), -405 + rr_ * 0.82 * math.sin(th)))
            loops.append(pts)
        paths(s, loops, CY, 0.4, la=0.6)
    paths(s, [pl.R(-620, -500, 620, 500)], CY, 1.25 if full else 0.75, closed=True, dashv="lgDashDotDot")
    if bubbles:
        r = bub_d / 2
        st = M(7 if bub_d < 0.22 else 7.5, CY, w=500)
        axl = []
        for u, lb in AX_U:
            bx, by = T(u, -500)
            c_ = (bx + pl.dn[0] * (0.12 + r), by + pl.dn[1] * (0.12 + r))
            e_ = T(u, 500)
            axl.append([(c_[0] - pl.dn[0] * r, c_[1] - pl.dn[1] * r), e_])
            bubble(s, c_[0], c_[1], bub_d, lb, st, lw=0.6)
        for v, lb in AX_V:
            bx, by = T(-620, v)
            c_ = (bx + pl.dw[0] * (0.12 + r), by + pl.dw[1] * (0.12 + r))
            e_ = T(620, v)
            axl.append([(c_[0] - pl.dw[0] * r, c_[1] - pl.dw[1] * r), e_])
            bubble(s, c_[0], c_[1], bub_d, lb, st, lw=0.6)
        sh = paths(s, axl, CY, 0.5, dashv="lgDashDot", la=0.75)
        to_back(sh)
    if landmark:
        u0, v0, _, _ = brect((3, 0))
        paths(s, [pl.R(u0 + 20, v0 + 20, u0 + 64, v0 + 64)], CY, 0.75, closed=True, fill=CY)
    if dims:
        off = 0.12 + bub_d + 0.2
        dim(s, T(-620, -500), T(620, -500), off, "1,240 m", M(7.5, TXT), lbl_off=0.1, lpos=0.3)
        dim(s, T(620, -500), T(620, 500), 0.32, "1,000 m", M(7.5, TXT), lbl_off=0.1)
    if section:
        a, b = T(SEC_U, -510), T(SEC_U, 735)
        paths(s, [[a, b]], CY, 0.5, dashv="lgDashDot")
        paths(s, [[T(SEC_U, -510), T(SEC_U, -470)], [T(SEC_U, 695), T(SEC_U, 735)]], CY, 1.75)
        east = (pl.c, pl.sn)
        no = (0.12 + bub_d + 0.2 + 0.36) if dims else 0.16
        n1 = (a[0] + pl.dn[0] * no, a[1] + pl.dn[1] * no)
        paths(s, [[a, (n1[0] - pl.dn[0] * 0.1, n1[1] - pl.dn[1] * 0.1)]], CY, 0.5, dashv="lgDashDot")
        n2 = (b[0] - pl.dn[0] * 0.16, b[1] - pl.dn[1] * 0.16)
        sec_mark(s, n1[0], n1[1], 0.2, "A", east)
        sec_mark(s, n2[0], n2[1], 0.2, "A", east, "SP-201")
    if river_label:
        x, y = T(-260, 625)
        lbl(s, x - 1.6, y - 0.08, 3.2, 0.16, P("S A E S O L   R I V E R   ·   새솔강", M(6.5, MUT, 1.0), a="c"),
            anchor="m")
        s.shapes[-1].rotation = pl.deg % 360


# ── 덱·레이아웃 ──────────────────────────────────────────────────────────
D = Deck(THEME)
D.prs.core_properties.title = "블루프린트 스키매틱 — 도시·건축 설계 제안서 템플릿"
D.prs.core_properties.author = "design-diversity"
LN = {"cover": "BP 01 표지 · 도면 시트", "body": "BP 02 본문 · 표제란",
      "div": "BP 03 간지 · 축 버블", "full": "BP 04 전면 도면"}
D.keep_layouts({0: LN["cover"], 5: LN["body"], 2: LN["div"], 6: LN["full"]})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, color=BG)
for lo in D.layouts.values():
    bg(lo, color=BG)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


style_placeholder(_ph(D.layouts[LN["cover"]], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 2.15, 5.3, 2.2, 40, "light", TXT, spc=-1.4, ls=1.04, prompt="프로젝트 이름 (3줄 이내)")
style_placeholder(_ph(D.layouts[LN["cover"]], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.5, 5.0, 0.66, 11, "reg", MUT, ls=1.45, prompt="부지 규모 · 발주처 · 제출 시점")
style_placeholder(_ph(D.layouts[LN["body"]], PP_PLACEHOLDER.TITLE)[0],
                  ML, 0.74, 11.2, 0.84, 22, "reg", TXT, spc=-0.4, ls=1.12, prompt="결론을 한 문장으로 (최대 2줄)")
style_placeholder(_ph(D.layouts[LN["div"]], PP_PLACEHOLDER.TITLE)[0],
                  GX(17), 2.0, 5.6, 0.85, 40, "light", TXT, spc=-1.2, ls=1.0, prompt="섹션 이름")
style_placeholder(_ph(D.layouts[LN["div"]], PP_PLACEHOLDER.BODY)[0],
                  GX(17), 2.95, 5.4, 0.66, 11, "reg", MUT, ls=1.45, prompt="이 섹션이 정하는 것 1~2문장")

sc = D.scratch()


def sheet_chrome(lname):
    dots = [[(GX(i) - 0.006, GY(j)), (GX(i) + 0.006, GY(j))] for i in range(33) for j in range(18)]
    D.move_to_layout(paths(sc, dots, GRID, 1.2, cap="rnd"), lname)
    cr = []
    for i in range(4, 32, 4):
        for j in (1, 5, 9, 13):
            x, y = GX(i), GY(j)
            cr += [[(x - 0.05, y), (x + 0.05, y)], [(x, y - 0.05), (x, y + 0.05)]]
    D.move_to_layout(paths(sc, cr, HAT, 0.6), lname)
    ob = box(sc, 0.12, 0.14, 13.093, 7.22, line=CY, lw=0.5)
    line_alpha(ob, 0.5)
    D.move_to_layout(ob, lname)
    D.move_to_layout(box(sc, FX0, FY0, FX1 - FX0, FY1 - FY0, line=CY, lw=0.75), lname)
    tk = []
    for k in range(1, 8):
        x = FX0 + k * (FX1 - FX0) / 8
        tk += [[(x, 0.14), (x, FY0)], [(x, FY1), (x, 7.36)]]
    for k in range(1, 4):
        y = FY0 + k * (FY1 - FY0) / 4
        tk += [[(0.12, y), (FX0, y)], [(FX1, y), (13.213, y)]]
    D.move_to_layout(paths(sc, tk, CY, 0.5, la=0.6), lname)
    for k in range(8):
        x = FX0 + (k + 0.5) * (FX1 - FX0) / 8
        for y in (0.245, 7.255):
            D.move_to_layout(lbl(sc, x - 0.2, y - 0.07, 0.4, 0.14, P(str(k + 1), M(6.5, MUT), a="c"),
                                 anchor="m"), lname)
    for k in range(4):
        y = FY0 + (k + 0.5) * (FY1 - FY0) / 4
        for x in (0.193, 13.14):
            D.move_to_layout(lbl(sc, x - 0.1, y - 0.07, 0.2, 0.14, P("ABCD"[k], M(6.5, MUT), a="c"),
                                 anchor="m"), lname)


def strip_full(lname):
    y0, y1 = GY(16), FY1
    D.move_to_layout(box(sc, FX0, y0, FX1 - FX0, y1 - y0, fill=BG, line=CY, lw=0.75), lname)
    xs = [FX0, 3.0667, 6.6667, 10.2667, 11.0667, 11.8667, FX1]
    for x in xs[1:-1]:
        D.move_to_layout(line(sc, x, y0, x, y1, CY, 0.5), lname)
    for x, lb in zip(xs, ["CONSULTANT", "PROJECT", "SHEET TITLE", "SCALE", "REV", "SHEET"]):
        D.move_to_layout(lbl(sc, x + 0.08, y0 + 0.035, 1.5, 0.13, P(lb, T_TBL)), lname)
    D.move_to_layout(lbl(sc, xs[0] + 0.08, 6.925, 2.7, 0.2,
                         P([("솔마루 어반엔지니어링", T_TBV), ("   SOLMARU A+E", M(7, MUT, 0.6))])), lname)
    D.move_to_layout(lbl(sc, xs[1] + 0.08, 6.925, 3.5, 0.2, P("새솔 수변 스마트지구 1단계 기본설계", T_TBV)), lname)
    D.move_to_layout(lbl(sc, xs[4] + 0.08, 6.92, 0.6, 0.2, P("C", M(9, CY, w=500))), lname)
    D.move_to_layout(D.field_box(sc.shapes, xs[5] + 0.08, 6.915, 1.0, 0.2, M(9.5, TXT, w=500), align="l"), lname)


def strip_compact(lname):
    y0, y1 = GY(16), FY1
    xs = [8.6667, 10.2667, 12.0667, FX1]
    D.move_to_layout(box(sc, xs[0], y0, FX1 - xs[0], y1 - y0, fill=BG, line=CY, lw=0.75), lname)
    for x in xs[1:-1]:
        D.move_to_layout(line(sc, x, y0, x, y1, CY, 0.5), lname)
    for x, lb in zip(xs, ["PROJECT", "SHEET TITLE", "SHEET"]):
        D.move_to_layout(lbl(sc, x + 0.08, y0 + 0.035, 1.4, 0.13, P(lb, T_TBL)), lname)
    D.move_to_layout(lbl(sc, xs[0] + 0.08, 6.925, 1.5, 0.2, P("새솔 수변 스마트지구", T_TBV)), lname)
    D.move_to_layout(D.field_box(sc.shapes, xs[2] + 0.08, 6.915, 0.9, 0.2, M(9.5, TXT, w=500), align="l"), lname)


for n in LN.values():
    sheet_chrome(n)
strip_full(LN["body"])
strip_compact(LN["div"])
strip_compact(LN["full"])


# ── 슬라이드 공용 크롬 ─────────────────────────────────────────────────────
def kicker(s, code, en):
    lbl(s, ML, 0.44, 9, 0.2, P([(code, M(7.5, CY, 1.4, 500)), ("   ·   " + en, M(7.5, MUT, 1.4))]))


def body(code, en, title, sheet_title, scale, grp, notes, src=None):
    s = D.slide(LN["body"], notes=notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.12))
    _check_fit(P(title, T_TITLE, ls=1.12), 11.2, 0.84, label="title")
    kicker(s, code, en)
    bubble(s, 12.4667, 0.98, 0.40, grp, M(8, CY, 0.4, 500))
    lbl(s, 6.7467, 6.925, 3.45, 0.2, P([(code + "  ", M(8, CY, w=500)), (sheet_title, T_TBV)]))
    lbl(s, 10.3467, 6.925, 0.7, 0.2, P(scale, M(8, TXT)))
    if src:
        source(s, src)
    return s


def fullsheet(code, en, sheet_title, notes, title=None, tw=8.0, th=0.84, grp=None):
    s = D.slide(LN["full"], notes=notes)
    kicker(s, code, en)
    if title:
        text(s, ML, 0.74, tw, th, P(title, T_TITLE, ls=1.12))
    if grp:
        bubble(s, 12.4667, 0.98, 0.40, grp, M(8, CY, 0.4, 500))
    lbl(s, 10.3467, 6.925, 1.7, 0.2, P([(code + "  ", M(8, CY, w=500)), (sheet_title, S("reg", 8, TXT))]))
    return s


# ════════ 01 표지 ════════════════════════════════════════════════════════
s = D.slide(LN["cover"], notes="[BP 01 표지 · 도면 시트] 제목·부제는 플레이스홀더입니다. 오른쪽 부지 평면은 도형(자유형) 묶음이므로 "
            "통째로 지우고 실제 배치도 선화로 바꾸거나, 블록 좌표(COLS·ROWS)를 바꿔 다시 빌드하세요. 왼쪽 아래 표제란 칸은 "
            "발주처·프로젝트 번호·일자·축척·리비전·시트 번호만 고쳐 씁니다.")
loops = []
for k in range(8):
    r0 = 0.35 + 0.18 * k
    pts = []
    for t in range(97):
        th = 2 * math.pi * t / 96
        rr = r0 * (1 + 0.07 * math.sin(3 * th + 0.6 + k * 0.35) + 0.045 * math.sin(5 * th + 1.7) + 0.03 * math.sin(2 * th + k))
        pts.append((5.55 + rr * math.cos(th), 0.95 + rr * 0.8 * math.sin(th)))
    loops += clip_line(pts, FRAME)
paths(s, loops, GRID, 0.6)
lbl(s, 6.2, 1.86, 0.6, 0.14, P("EL 24", M(6.5, HAT)))
pl = Plan(9.45, 3.78, 0.0038, -11)
site_plan(s, pl, FRAME, full=True, bubbles=True, bub_d=0.24, dims=True, landmark=True, section=True, river_label=True)
north(s, 12.45, 6.42, 0.16, -11)
scale_bar(s, 10.75, 6.56, pl.sc, (0, 100, 200, 400))
lbl(s, ML, 1.82, 5.2, 0.2, P("PROPOSAL SET   ·   SSW-PH1   ·   REV C", M(8, CY, 1.6, 500)))
fill_tf(s.shapes.title.text_frame, P("새솔 수변\n스마트지구\n기본설계 제안서", S("light", 40, TXT, spc=-1.4), ls=1.04))
_check_fit(P("새솔 수변\n스마트지구\n기본설계 제안서", S("light", 40, TXT, spc=-1.4), ls=1.04), 5.3, 2.2, label="cover")
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
fill_tf(sub.text_frame, [P("1,240 m × 1,000 m 수변 부지의 도시·건축·스마트 인프라 통합 기본설계", S("reg", 11, MUT), ls=1.45),
                         P("새솔시 도시개발공사 제출 · 2026년 11월", S("reg", 11, MUT), ls=1.45)])
# 표제란 (와이프아웃)
tbx, tby, tbw = ML, 5.35, 5.2
box(s, tbx, tby, tbw, 1.2, fill=BG, line=CY, lw=0.75)
cells = [(0, 0, 2.8, "CLIENT", "새솔시 도시개발공사"), (2.8, 0, 2.4, "PROJECT NO.", "SSW-PH1-26"),
         (0, 1, 5.2, "PREPARED BY", "솔마루 어반엔지니어링 컨소시엄 (도시·건축·토목·스마트 인프라·조경)"),
         (0, 2, 1.6, "DATE", "2026.11.28"), (1.6, 2, 1.2, "SCALE", "1:5000"), (2.8, 2, 0.8, "REV", "C"),
         (3.6, 2, 1.6, "SHEET", "G-000")]
segs = [[(tbx, tby + 0.4), (tbx + tbw, tby + 0.4)], [(tbx, tby + 0.8), (tbx + tbw, tby + 0.8)]]
for cx_, row, w_, lb_, val in cells:
    x_, y_ = tbx + cx_, tby + row * 0.4
    if cx_ > 0:
        segs.append([(x_, y_), (x_, y_ + 0.4)])
    lbl(s, x_ + 0.08, y_ + 0.035, w_ - 0.1, 0.13, P(lb_, T_TBL))
    st = M(9, CY, w=500) if lb_ in ("REV", "SHEET") else (M(8.5, TXT) if lb_ in ("DATE", "SCALE", "PROJECT NO.") else T_TBV)
    lbl(s, x_ + 0.08, y_ + 0.175, w_ - 0.1, 0.2, P(val, st))
paths(s, segs, CY, 0.5)

# ════════ 02 도면 목록 ════════════════════════════════════════════════════
s = body("G-001", "SHEET INDEX", "제안서는 5개 분야 14매 도면으로 읽는다 — REV C에서 고친 시트는 4매다",
         "도면 목록", "—", "G",
         "[BP 02 본문 · 표제란 — 도면 목록] 왼쪽은 네이티브 표(도면 목록표)입니다. 행을 추가·삭제하고 쪽 번호를 실제 덱에 맞추세요. "
         "리비전이 바뀐 시트는 REV 열을 시안으로, 오른쪽 키 플랜은 부지에서 단계 구역이 어디인지 보여 주는 축소 평면입니다.",
         src="주: 축척은 A1 출력 기준. NTS = 축척 없음. REV C = 2026.11.28 제안서 제출본\n출처: 솔마루 어반엔지니어링 도면 관리 대장")
IDX = [("G", "G-001", "도면 목록", "—", "B", "02"), ("", "G-002", "제안 요지", "—", "C", "03"),
       ("SP", "SP-101", "부지 현황 분석", "1:5000", "B", "05"), ("", "SP-102", "토지이용계획", "—", "B", "06"),
       ("", "SP-201", "단면 A–A′", "1:2500", "C", "07"),
       ("SY", "SY-101", "스마트 인프라 단면", "NTS", "B", "09"), ("", "SY-201", "자원순환 계통도", "NTS", "B", "10"),
       ("", "SY-301", "에너지 수지", "—", "C", "11"),
       ("CN", "CN-101", "단계별 개발 계획", "1:10000", "B", "13"), ("", "CN-201", "사업비 투입 곡선", "—", "B", "14"),
       ("", "CN-202", "사업비 구성", "—", "B", "15"), ("", "CN-301", "마스터 공정표", "—", "B", "16"),
       ("SC", "SC-101", "주요 설계 기준", "—", "C", "17"), ("", "SC-201", "수행 조직", "—", "A", "18")]
GRPN = {"G": "일반", "SP": "부지", "SY": "시스템", "CN": "시공", "SC": "사양"}
cw = [1.2, 1.0, 3.0, 1.0, 0.6, 0.6]
tb = Table(s, ML, 1.95, cw, [0.3] + [0.27] * len(IDX))
for c, h in enumerate(["분야", "SHEET", "도면명", "축척", "REV", "쪽"]):
    tb.cell(0, c, P(h, T_LBL, a="r" if c >= 4 else "l"), anchor="b")
tb.hline(0, CY, 0.75)
for r, (g, code, name, scl, rev, pg) in enumerate(IDX, start=1):
    if g:
        tb.cell(r, 0, P([(g + "  ", M(8, CY, w=500)), (GRPN[g], S("reg", 9, MUT))]))
        if r > 1:
            tb.hline(r, CY, 0.5, side="T")
    hot = rev == "C"
    tb.cell(r, 1, P(code, M(8.5, CY if hot else TXT, w=500 if hot else 400)))
    tb.cell(r, 2, P(name, S("reg", 10, TXT)))
    tb.cell(r, 3, P(scl, M(8, MUT)))
    tb.cell(r, 4, P(rev, M(8.5, CY if hot else MUT, w=500), a="r"))
    tb.cell(r, 5, P(pg, M(8.5, TXT), a="r"))
    if r < len(IDX) and not IDX[r][0]:
        tb.hline(r, GRID, 0.5)
tb.hline(len(IDX), CY, 0.75)
tb.finalize()
for r, row in enumerate(IDX, start=1):
    if row[4] == "C":
        x_, y_, w_, h_ = tb.cell_xy(r, 4)
        delta(s, x_ + 0.17, y_ + h_ / 2, 0.17, "")
lbl(s, 8.67, 1.95, 4.0, 0.16, P("KEY PLAN   ·   1:20000", T_LBL))
kp = Plan(10.6, 3.85, 0.0024, -11)
site_plan(s, kp, (8.67, 2.2, 12.67, 5.6), full=False, phase_view=2, bubbles=False)
north(s, 12.35, 2.55, 0.12, -11)
ly = 5.75
for i, (lab, kind) in enumerate([("1단계 완료 구역", "h"), ("2단계 시공 구역", "c"), ("3단계 예정 구역", "d")]):
    x_ = 8.67 + i * 1.35
    pg = [(x_, ly), (x_ + 0.26, ly), (x_ + 0.26, ly + 0.16), (x_, ly + 0.16)]
    if kind == "h":
        paths(s, hatch_segs(pg, 45, 0.05), HAT, 0.6)
        paths(s, [pg], CY, 0.5, closed=True)
    elif kind == "c":
        paths(s, [pg], CY, 1.0, closed=True, fill=CY, alpha=0.22)
    else:
        paths(s, [pg], MUT, 0.5, closed=True, dashv="sysDash")
    lbl(s, x_ + 0.32, ly - 0.01, 1.0, 0.18, P(lab, S("reg", 8, MUT)))

# ════════ 03 제안 요지 — 124 ha ═══════════════════════════════════════════
s = fullsheet("G-002", "PROPOSAL SUMMARY", "제안 요지",
              "[BP 04 전면 도면 — 큰 숫자] 덱의 핵심 수치 하나를 250pt 모노 라이트로 크게 두고, 숫자 자체에 치수선을 걸어 "
              "‘숫자가 곧 도면’이 되게 합니다. 숫자를 바꾸면 치수선 길이(도형)를 숫자 폭에 맞춰 옮기고, 오른쪽 일반 사항(GENERAL NOTES)은 "
              "번호 목록으로 4개 이하만 씁니다.",
              title="1,240 m × 1,000 m 수변 부지를, 9년 동안 세 단계로 짓는다", tw=8.4, grp="G")
big = S(MONOL, 250, CY, spc=-8)
text(s, ML + 0.05, 1.55, 7.6, 3.75, P([("124", big), ("ha", S("light", 40, TXT, spc=-0.5))], ls=0.86), check=False)
w124 = text_fit_w([P("124", big)])
x0n = ML + 0.05 + 0.16
x1n = ML + 0.05 + w124 - 0.12
dim(s, (x0n, 4.3), (x1n, 4.3), -0.3, "W  1,240 m", M(8, TXT), lbl_off=0.12)
dim(s, (x1n + 0.95, 4.25), (x1n + 0.95, 1.72), -0.1, "D  1,000 m", M(8, TXT), lbl_off=0.14)
lbl(s, ML + 0.05, 5.2, 7.0, 0.2, P("TOTAL SITE AREA   ·   계획 면적 124.0 ha = 1,240,000 m²", M(7.5, MUT, 1.2)))
gx = 8.67
lbl(s, gx, 2.05, 4.0, 0.16, P("GENERAL NOTES", M(7.5, CY, 1.6, 500)))
line(s, gx, 2.3, 12.67, 2.3, CY, 0.75)
NOTES3 = [("세대·인구", "9,800세대 · 23,520명", "세대당 2.4인, 1단계 1,400 · 2단계 5,600 · 3단계 2,800세대"),
          ("사업비", "2조 1,600억 원", "1단계 6,480 · 2단계 9,720 · 3단계 5,400억 원"),
          ("공정", "2027.01 → 2035.12", "착수부터 최종 준공까지 108개월, 3단계"),
          ("성능", "녹지 25.0% · 자립률 41.9%", "공원·녹지 31.0 ha, 2035년 에너지 생산 130 ÷ 수요 310 GWh")]
y = 2.45
for i, (k, v, d) in enumerate(NOTES3):
    lbl(s, gx, y + 0.02, 0.4, 0.2, P(f"{i + 1:02d}", M(8, CY, w=500)))
    lbl(s, gx + 0.45, y, 3.5, 0.2, P(k, M(7, MUT, 1.0)))
    lbl(s, gx + 0.45, y + 0.2, 3.6, 0.28, P(v, S("med", 14, TXT, spc=-0.2)))
    text(s, gx + 0.45, y + 0.52, 3.55, 0.36, P(d, S("reg", 8.5, MUT), ls=1.25))
    if i < 3:
        line(s, gx, y + 0.92, 12.67, y + 0.92, GRID, 0.5)
    y += 1.0
lbl(s, ML, 6.42, 7.8, 0.16, P([("주:", T_SRCB), (" 면적은 부지 경계 측량(2026.09) 기준. 사업비는 2026년 불변가격, 부가세 별도", T_SRC)]))

# ════════ 간지 공용 ═══════════════════════════════════════════════════════
def divider(num, title, en, summary, sheets, notes):
    s = D.slide(LN["div"], notes=notes)
    cx, cy, d = 3.67, 3.75, 5.6
    tk = []
    for k in range(72):
        th = 2 * math.pi * k / 72
        ln_ = 0.16 if k % 18 == 0 else (0.09 if k % 6 == 0 else 0.045)
        r0 = d / 2 + 0.06
        tk.append([(cx + r0 * math.cos(th), cy + r0 * math.sin(th)),
                   (cx + (r0 + ln_) * math.cos(th), cy + (r0 + ln_) * math.sin(th))])
    paths(s, tk, CY, 0.5, la=0.8)
    paths(s, [circ(cx, cy, d / 2 - 0.12, 120)], GRID, 0.5, closed=True)
    paths(s, [[(cx + d / 2, cy), (FX1, cy)], [(cx, cy - d / 2 - 0.25), (cx, FY0)], [(cx, cy + d / 2 + 0.25), (cx, FY1)]],
          CY, 0.75, dashv="lgDashDot", la=0.85)
    box(s, cx - d / 2, cy - d / 2, d, d, line=CY, lw=1.25, shape="oval")
    text(s, cx - 2.4, cy - 1.62, 4.8, 3.0, P(num, S(MONOL, 210, CY, spc=-10), a="c", ls=0.9), anchor="m", check=False)
    lbl(s, GX(17), 1.68, 5.6, 0.2, P(f"SECTION {num}   ·   {en}", M(8, CY, 1.6, 500)))
    fill_tf(s.shapes.title.text_frame, P(title, S("light", 40, TXT, spc=-1.2), ls=1.0))
    _check_fit(P(title, S("light", 40, TXT, spc=-1.2), ls=1.0), 5.6, 0.85, label="div title")
    bp = _ph(s, PP_PLACEHOLDER.BODY)[0]
    fill_tf(bp.text_frame, P(summary, S("reg", 11, MUT), ls=1.45))
    _check_fit(P(summary, S("reg", 11, MUT), ls=1.45), 5.4, 0.66, label="div body")
    y = 4.02
    for code, name, pg in sheets:
        lbl(s, GX(17), y + 0.08, 1.0, 0.2, P(code, M(8.5, CY, w=500)))
        lbl(s, GX(17) + 1.0, y + 0.06, 3.6, 0.22, P(name, S("reg", 11.5, TXT)))
        lbl(s, MR - 0.6, y + 0.08, 0.6, 0.2, P(pg, M(8.5, MUT), a="r"))
        line(s, GX(17), y + 0.4, MR, y + 0.4, GRID, 0.5)
        y += 0.4
    scale_bar(s, GX(17), 6.3, 0.0038, (0, 100, 200, 400))
    lbl(s, 10.3467, 6.925, 1.7, 0.2, P([(f"S-{num}  ", M(8, CY, w=500)), (title, S("reg", 8, TXT))]))
    return s


divider("01", "부지 분석", "SITE ANALYSIS",
        "1,240 m × 1,000 m 부지의 범람원·철도·구릉 제약을 읽고, 토지이용과 높이 체계를 정한다.",
        [("SP-101", "부지 현황 분석", "05"), ("SP-102", "토지이용계획", "06"), ("SP-201", "단면 A–A′", "07")],
        "[BP 03 간지 · 축 버블] 큰 원은 구조 그리드의 축 버블(시그니처 모티프)입니다. 원 안 번호(모노 라이트 210pt)와 "
        "오른쪽 섹션 이름·요약은 플레이스홀더, 아래 목록은 이 섹션에 든 시트 번호·도면명·쪽입니다. 축선(일점쇄선)은 지우지 마세요.")

# ════════ 05 부지 현황 분석 ═══════════════════════════════════════════════
s = body("SP-101", "SITE ANALYSIS", "남측 170 m 범람원은 지반을 3.3 m 높여 수변공원으로 쓰고,\n북측 철도변은 업무·공공 시설로 막는다",
         "부지 현황 분석", "1:5000", "SP",
         "[BP 02 본문 — 주석 평면도] 왼쪽은 부지 평면 위에 제약 구역을 해치·시안 면으로 겹치고, 키노트 태그(K1~K5)를 "
         "인출선으로 단 도면입니다. 오른쪽 키노트 표의 번호와 평면의 태그 번호가 같아야 합니다. 가장 큰 제약 하나만 시안으로 강조합니다.",
         src="주: 계획홍수위는 200년 빈도. 풍향·풍속은 2016–2025 연평균. 소음은 철도 경계 10 m 지점 주간 Leq\n"
             "출처: 새솔시 하천기본계획(가상), 솔마루 현장조사 2026.09")
pa = Plan(3.72, 4.02, 0.0034, 0)
clipA = (ML, 1.72, 6.47, 6.02)
fz = pa.R(-620, 330, 620, 514)
paths(s, hatch_segs(fz, 45, 0.06), HAT, 0.6)
paths(s, [fz], CY, 0.75, closed=True, fill=CY, alpha=0.12)
site_plan(s, pa, clipA, full=True, bubbles=True, bub_d=0.18)
rl = [pa.T(-700, -585), pa.T(700, -585)]
line(s, rl[0][0], rl[0][1], rl[1][0], rl[1][1], MUT, 1.0)
paths(s, [[pa.T(u, -595), pa.T(u, -575)] for u in range(-680, 700, 40)], MUT, 0.6)
lbl(s, pa.T(380, -585)[0], pa.T(0, -585)[1] - 0.2, 1.2, 0.15, P("새솔선 철도", S("reg", 7.5, MUT)))
rx = [pa.T(660, -560), pa.T(660, 560)]
for du in (0, 36):
    a, b = pa.T(650 + du, -560), pa.T(650 + du, 520)
    line(s, a[0], a[1], b[0], b[1], MUT, 0.75)
for v in (-135, 225):
    a, b = pa.T(740, v), pa.T(630, v)
    line(s, a[0], a[1], b[0], b[1], CY, 0.75, tail="triangle")
for (x1_, y1_, x2_, y2_, lb_) in [(0.85, 1.95, 1.35, 2.35, "NW 겨울"), (6.25, 5.55, 5.75, 5.15, "SE 여름")]:
    line(s, x1_, y1_, x2_, y2_, MUT, 0.75, tail="triangle")
lbl(s, 0.72, 1.76, 1.0, 0.16, P("NW 겨울 3.4 m/s", M(6.5, MUT)))
lbl(s, 6.0, 5.58, 0.6, 0.16, P("SE 여름", M(6.5, MUT)))
keytag(s, 1.0, 5.28, "K1", pa.T(-380, 470), emph=True)
keytag(s, 4.0, 1.72, "K2", pa.T(250, -585))
keytag(s, 0.72, 2.62, "K3", pa.T(-560, -405))
keytag(s, 3.95, 2.62, "K4", pa.T(0, -230))
keytag(s, 6.05, 3.05, "K5", pa.T(668, -135))
north(s, 6.27, 2.64, 0.12, 0)
scale_bar(s, 4.3, 6.14, pa.sc, (0, 100, 200, 400))
KN = [("K1", "남측 범람원 170 m", "계획홍수위 EL +7.2 m, 현 지반 EL +6.0 m", "성토로 지반고 EL +10.5 m 확보, 제방 위 수변공원 16.8 ha"),
      ("K2", "북측 새솔선 철도", "경계 소음 68 dB(A), 열차 주간 142회", "20 m 완충녹지 + 업무·공공 동을 철도변에 두어 주거를 가린다"),
      ("K3", "서북측 구릉 2.6 ha", "경사 15% 이상, 표고 EL 24 m", "절토하지 않고 구릉공원으로 보전"),
      ("K4", "계절풍 축", "겨울 북서풍 · 여름 남동풍, 평균 3.4 m/s", "60 m 중앙대로를 남북 바람길로 열고 수변 높이를 12 m로 낮춘다"),
      ("K5", "동측 간선도로 6차로", "부지 접면 1,000 m, 기존 교차로 없음", "축 2·축 4에 진입 교차로 2곳, 모빌리티 허브와 연결")]
kx = GX(17.5)
lbl(s, kx, 1.82, 0.6, 0.15, P("KEY", T_LBL))
lbl(s, kx + 0.55, 1.82, 2.4, 0.15, P("현황 · 제약", T_LBL))
lbl(s, kx + 3.15, 1.82, 2.4, 0.15, P("설계 대응", T_LBL))
line(s, kx, 2.03, MR, 2.03, CY, 0.75)
y = 2.12
for i, (k, t1, t2, t3) in enumerate(KN):
    hot = i == 0
    box(s, kx, y + 0.04, 0.34, 0.2, fill=CY if hot else BG, line=CY, lw=0.6,
        paras=P(k, M(7, BG if hot else CY, w=500), a="c"), inset=0, inset_tb=0, check=False)
    text(s, kx + 0.55, y, 2.5, 0.82, [P(t1, S("med", 10.5, CY if hot else TXT), sa=2), P(t2, S("reg", 8.5, MUT), ls=1.25)])
    text(s, kx + 3.15, y, 2.45, 0.82, P(t3, S("reg", 9.5, TXT), ls=1.3))
    if i < 4:
        line(s, kx, y + 0.8, MR, y + 0.8, GRID, 0.5)
    y += 0.84

# ════════ 06 토지이용계획 ═════════════════════════════════════════════════
s = body("SP-102", "LAND USE", "124 ha 중 공원·녹지 31.0 ha(25.0%)를 수변과 중앙축에 모아,\n세대당 녹지 31.6 m²를 확보한다",
         "토지이용계획", "—", "SP",
         "[BP 02 본문 — 도넛 + 표] 도넛은 네이티브 차트(우클릭 > 데이터 편집)이고, 강조 용도 한 조각만 시안 채움, 나머지는 윤곽선입니다. "
         "인출선과 라벨은 도형이라 값을 바꾸면 각도에 맞춰 옮기세요. 오른쪽 표의 면적 합계 = 도넛 중앙 값이어야 합니다.",
         src="주: 비율은 계획 면적 124.0 ha 대비. 세대당 녹지 = 310,000 m² ÷ 9,800세대\n출처: 솔마루 토지이용계획안 REV B (2026.10)")
dcx, dcy, dsz = 3.45, 4.12, 3.5
cd = CategoryChartData()
cd.categories = [n for n, _ in LANDUSE]
cd.add_series("면적(ha)", [v for _, v in LANDUSE], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dcx - dsz / 2), E(dcy - dsz / 2), E(dsz), E(dsz), cd).chart
chart_base(ch, 8, MUT, MONO, plot_layout=(0.1, 0.1, 0.8, 0.8))
pl_ = ch.plots[0]
pl_.vary_by_categories = False
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "74")):
    e = dn.find(qn(tag))
    if e is not None:
        e.set("val", val)
ser = pl_.series[0]
for i in range(5):
    fill_of(ser.points[i].format, CY if i == 2 else None, line=CY, lw=0.75)
chart_fonts(ch, "Pretendard", "Geist Mono")
ro = dsz * 0.4
acc = 0
for i, (n, v) in enumerate(LANDUSE):
    mid = (acc + v / 2) / AREA * 2 * math.pi
    acc += v
    sx, sy = math.sin(mid), -math.cos(mid)
    p0 = (dcx + ro * sx, dcy + ro * sy)
    p1 = (dcx + (ro + 0.22) * sx, dcy + (ro + 0.22) * sy)
    right = sx >= 0
    p2 = (dcx + (ro + 0.42) * (1 if right else -1), p1[1])
    paths(s, [[p0, p1, p2]], MUT, 0.5)
    box(s, p0[0] - 0.03, p0[1] - 0.03, 0.06, 0.06, fill=CY, shape="oval")
    hot = i == 2
    tx = p2[0] + 0.06 if right else p2[0] - 1.06
    text(s, tx, p2[1] - 0.21, 1.0, 0.56,
         [P(n, S("med" if hot else "reg", 9, CY if hot else TXT), a="l" if right else "r"),
          P(f"{v:.1f} ha", M(8, TXT), a="l" if right else "r"),
          P(f"{v / AREA * 100:.1f}%", M(8, CY if hot else MUT), a="l" if right else "r")], check=False)
lbl(s, dcx - 1.0, dcy - 0.32, 2.0, 0.42, P([("124.0", S(MONOL, 26, TXT, spc=-1)), (" ha", S("light", 11, MUT))], a="c"),
    anchor="m")
lbl(s, dcx - 1.0, dcy + 0.12, 2.0, 0.16, P("TOTAL SITE AREA", M(6.5, MUT, 1.2), a="c"))
FAC = ["공동주택 9,800세대 · 초등학교 2곳", "업무 타워 2동 · 상업 가로 1.1 km", "수변 16.8 · 중앙 5.1 · 구릉 2.6 ha 외",
       "60 m 중앙대로 · 모빌리티 허브", "에너지센터 · 통합관제 · 학교 부지"]
STG = ["1–3", "2–3", "1–3", "1", "1–2"]
tx0 = GX(17.5)
cw = [1.35, 0.95, 0.85, 2.35, 0.5]
tb = Table(s, tx0, 2.15, cw, [0.4] + [0.52] * 5 + [0.48])
for c, h in enumerate(["용도", "면적 (ha)", "비율", "주요 시설", "단계"]):
    tb.cell(0, c, P(h, T_LBL, a="r" if c in (1, 2, 4) else "l"), anchor="b")
tb.hline(0, CY, 0.75)
for r, (n, v) in enumerate(LANDUSE, start=1):
    hot = r == 3
    col = CY if hot else TXT
    tb.cell(r, 0, P(n, S("med" if hot else "reg", 10.5, col)))
    tb.cell(r, 1, P(f"{v:.1f}", M(10, col, w=500 if hot else 400), a="r"))
    tb.cell(r, 2, P(f"{v / AREA * 100:.1f}%", M(10, col), a="r"))
    tb.cell(r, 3, P(FAC[r - 1], S("reg", 8.5, MUT), ls=1.2))
    tb.cell(r, 4, P(STG[r - 1], M(8.5, MUT), a="r"))
    if r < 5:
        tb.hline(r, GRID, 0.5)
tb.hline(2, CY, 1.0)
tb.hline(3, CY, 1.0)
tb.hline(5, CY, 0.75)
tb.cell(6, 0, P("합계", S("med", 10.5, TXT)))
tb.cell(6, 1, P("124.0", M(10, TXT, w=500), a="r"))
tb.cell(6, 2, P("100.0%", M(10, TXT), a="r"))
tb.cell(6, 3, P("1,240 × 1,000 m", M(8.5, MUT)))
tb.finalize()

# ════════ 07 단면 A–A′ (쇼피스) ═══════════════════════════════════════════
s = fullsheet("SP-201", "SECTION A–A′", "단면 A–A′",
              "[BP 04 전면 도면 — 단면도] 수평 축척 1:2500, 수직은 3배 과장입니다. 건물은 높이(m)×층수를 치수선으로 달고, "
              "레벨 기호(▽)는 계획지반고·계획홍수위·평수위를 표시합니다. 높이를 바꾸면 수변 높이 관리선(점선) 아래에 드는지 확인하세요.",
              title="수변 12 m에서 업무지구 150 m까지 높이를 계단식으로 올려, 강 조망과 바람길을 연다", tw=7.4, grp="SP")
KH, KV, XR, YG = 0.0086667, 0.026, 12.47, 5.55


def sx_(v):
    return XR - (v + 560) * KH


def sy_(el):
    return YG - (el - 10.5) * KV


grd = [(sx_(-560), sy_(10.5)), (sx_(500), sy_(10.5)), (sx_(540), sy_(-1.5)), (sx_(700), sy_(-1.5)),
       (sx_(730), sy_(8.0)), (sx_(760), sy_(8.0))]
base = 6.12
gpoly = grd + [(sx_(760), base), (sx_(-560), base)]
paths(s, hatch_segs(gpoly, 45, 0.055), HAT, 0.5)
paths(s, [grd], CY, 1.25)
wl = sy_(3.0)
xw0 = sx_(500) + (sy_(3.0) - sy_(10.5)) / (sy_(-1.5) - sy_(10.5)) * (sx_(540) - sx_(500))
xw1 = sx_(700) + (sy_(3.0) - sy_(-1.5)) / (sy_(8.0) - sy_(-1.5)) * (sx_(730) - sx_(700))
wpoly = [(xw0, wl), (xw1, wl), (sx_(700), sy_(-1.5)), (sx_(540), sy_(-1.5))]
wls = []
for k in range(1, 4):
    yy = wl + k * (sy_(-1.5) - wl) / 4
    fx0 = xw0 + (yy - wl) / (sy_(-1.5) - wl) * (sx_(540) - xw0)
    fx1 = xw1 + (yy - wl) / (sy_(-1.5) - wl) * (sx_(700) - xw1)
    wls.append([(fx0 + 0.06, yy), (fx1 - 0.06, yy)])
paths(s, wls, HAT, 0.6)
line(s, xw0, wl, xw1, wl, CY, 0.75)
fl = sy_(7.2)
line(s, sx_(760) + 0.05, fl, sx_(505) - 0.05, fl, CY, 0.75, dash="dash")
BLD = [(-460, -416, 150, "150 m · 36F", True, False), (-394, -350, 120, None, False, True),
       (-470, -340, 18, None, False, False), (-280, -236, 96, "96 m · 24F", False, False),
       (-290, -160, 18, None, False, False), (72, 86, 50, None, False, False), (117, 131, 50, None, False, False),
       (162, 176, 50, "50 m · 16F", False, False), (252, 266, 30, "30 m · 10F", False, False), (380, 440, 12, "12 m · 2F", False, False)]
cut, beyond = [], []
for v0, v1, h, lab, emph, far in BLD:
    pg = [(sx_(v0), sy_(10.5)), (sx_(v0), sy_(10.5 + h)), (sx_(v1), sy_(10.5 + h)), (sx_(v1), sy_(10.5))]
    if emph:
        paths(s, [pg], CY, 1.0, closed=True, fill=CY, alpha=0.18)
    else:
        (beyond if far else cut).append(pg)
paths(s, cut, CY, 1.0, closed=True)
paths(s, beyond, MUT, 0.5, closed=True, dashv="sysDash")
for v0, v1, h, lab, emph, far in BLD:
    if lab:
        xd = min(sx_(v0), sx_(v1))
        dim(s, (xd, sy_(10.5)), (xd, sy_(10.5 + h)), 0.16 if h > 40 else 0.14, None)
        lbl(s, xd - 1.05, sy_(10.5 + h) - 0.03, 0.85, 0.16, P(lab, M(7.5, CY if emph else TXT, w=500 if emph else 400), a="r"))
tp = [(sx_(v), sy_(10.5)) for v in (-100, -60, -20, 20)] + [(sx_(v), sy_(10.5)) for v in (350, 470)]
paths(s, [circ(x, y - 0.17, 0.12, 20, 0.11) for x, y in tp], CY, 0.5, closed=True, la=0.6)
paths(s, [[(x, y), (x, y - 0.06)] for x, y in tp], CY, 0.5, la=0.6)
ex0 = (sx_(520), sy_(10.5))
ex1 = (sx_(-416), sy_(160.5))
line(s, ex0[0], ex0[1], ex1[0], ex1[1], MUT, 0.75, dash="lgdash")
angd = math.degrees(math.atan2(ex1[1] - ex0[1], ex1[0] - ex0[0]))
mxp, myp = (ex0[0] + ex1[0]) / 2 - 0.9, (ex0[1] + ex1[1]) / 2 + 0.25
lbl(s, mxp - 1.4, myp - 0.24, 2.8, 0.16, P("수변 높이 관리선  1 : 6.24", M(7, MUT, 0.6), a="c"), anchor="m")
s.shapes[-1].rotation = angd % 360
ut = (sx_(-142), sy_(10.5) + 0.06)
box(s, ut[0] - 0.035, ut[1], 0.07, 0.12, line=CY, lw=0.75)
line(s, ut[0], ut[1], 8.05, 4.98, CY, 0.5)
text(s, 7.15, 4.56, 1.8, 0.4, [P("공동구  W 6.0 × H 4.5 m", S("reg", 7.5, TXT), a="c"),
                               P("4실 · 전력·통신·상수·지역난방", S("reg", 7, MUT), a="c")], check=False)
LV = [(10.5, "계획지반고  EL +10.5", M(7, TXT), sx_(503)), (7.2, "계획홍수위  EL +7.2 · 여유고 3.3 m", M(7, CY, w=500), sx_(560)),
      (3.0, "평수위  EL +3.0", M(7, TXT), sx_(610)), (-1.5, "하상  EL −1.5", M(7, MUT), sx_(660))]
lvl = []
for k, (el_, lb_, st_, xp) in enumerate(LV):
    yr = 4.28 + k * 0.26
    paths(s, [[(0.72, yr - 0.085), (0.83, yr - 0.085), (0.775, yr)]], CY, 0.6, closed=True)
    lbl(s, 0.9, yr - 0.15, 2.4, 0.16, P(lb_, st_))
    x_end = 0.9 + text_fit_w([P(lb_, st_)]) + 0.06
    lvl.append([(x_end, yr - 0.07), (xp, yr - 0.07), (xp, sy_(el_))])
    box(s, xp - 0.025, sy_(el_) - 0.025, 0.05, 0.05, fill=CY, shape="oval")
paths(s, lvl, CY, 0.5, la=0.8)
sec_mark(s, sx_(760) - 0.02, 2.35, 0.26, "A", (1, 0), "SP-101")
sec_mark(s, sx_(-560) + 0.02, 2.35, 0.26, "A", (-1, 0), "SP-101")
for v, lb in [(-405, "R1 업무"), (-225, "R2 업무"), (-45, "R3 중앙공원"), (135, "R4 주거"), (275, "R5 주거"), (410, "수변공원"), (620, "새솔강")]:
    lbl(s, sx_(v) - 0.6, 6.17, 1.2, 0.15, P(lb, S("reg", 7.5, MUT), a="c"))
axis_l = []
for v, lb in [(-315, "1"), (-135, "2"), (45, "3"), (225, "4"), (325, "5")]:
    x = sx_(v)
    bubble(s, x, 1.95, 0.22, lb, M(7, CY, w=500), lw=0.6)
    axis_l.append([(x, 2.06), (x, sy_(10.5))])
sh = paths(s, axis_l, CY, 0.5, dashv="lgDashDot", la=0.5)
to_back(sh)
lbl(s, ML, 6.42, 8.0, 0.16, P([("주:", T_SRCB), (" 수평 1:2500, 수직 3배 과장. 점선 건물은 절단면 뒤 입면. 높이는 계획지반고 기준", T_SRC)]))

# ════════ 08 간지 02 ═════════════════════════════════════════════════════
divider("02", "시스템 설계", "SYSTEMS",
        "센서에서 서비스까지 4개 층과 물·에너지 순환 계통을 한 장의 단면처럼 설계한다.",
        [("SY-101", "스마트 인프라 단면", "09"), ("SY-201", "자원순환 계통도", "10"), ("SY-301", "에너지 수지", "11")],
        "[BP 03 간지 · 축 버블] 섹션 번호·이름·요약만 바꿔 씁니다. 원 바깥 눈금(5° 간격, 30°마다 길게)은 장식이 아니라 "
        "축 버블을 정밀 기구처럼 보이게 하는 장치이니 함께 둡니다. 시트 목록은 3~5행.")

# ════════ 09 스마트 인프라 단면 ═══════════════════════════════════════════
s = body("SY-101", "SYSTEM SECTION", "센서 4,800개와 공동구 7.4 km를 디지털 트윈 하나로 묶는 4개 층 구조로 설계했다",
         "스마트 인프라 단면", "NTS", "SY",
         "[BP 02 본문 — 시스템 단면] 계층을 건물 단면처럼 층(슬래브)으로 쌓고, 아래로 갈수록 해치 밀도를 높여 ‘기반’을 표현합니다. "
         "왼쪽 레벨 기호는 층 번호, 오른쪽 인출선 값은 층별 설계 기준입니다. 강조 층은 하나만(시안 윤곽 1.5pt + 옅은 면).",
         src="주: 센서 밀도 = 4,800개 ÷ 124 ha. 가용성은 연간 계획 정지 제외\n출처: 솔마루 스마트 인프라 기본계획 REV B")
LAY = [("L4", "서비스", "SERVICES", "자율주행 셔틀 · 통합 주차 · 에너지 거래 · 침수 경보 · 민원", None),
       ("L3", "도시 데이터 플랫폼", "PLATFORM", "디지털 트윈 · 도시 데이터 허브 · 통합관제센터", 0.22),
       ("L2", "네트워크", "NETWORK", "자가망 광통신 이중 링 · 5G 특화망 · 저전력 광역망", 0.13),
       ("L1", "기반 시설", "INFRASTRUCTURE", "IoT 센서 4,800개 · 스마트 폴 620개 · 공동구 7.4 km", 0.075)]
VAL = [("5", "분", "주민 서비스 응답 목표 · 침수 경보는 1분"), ("1", "초", "디지털 트윈 갱신 주기 · 데이터 보존 10년"),
       ("99.99", "%", "이중 링 가용성 · 한 구간이 끊겨도 무중단"), ("38.7", "개/ha", "센서 밀도 · 4,800개 ÷ 124 ha")]
x0s, x1s = 2.47, 8.87
for i, (code, nm, en, comp, pitch) in enumerate(LAY):
    y0 = 1.98 + i * 1.08
    y1 = y0 + 0.82
    pg = [(x0s, y0), (x1s, y0), (x1s, y1), (x0s, y1)]
    if pitch:
        paths(s, hatch_segs(pg, 45, pitch), HAT, 0.6)
    if i == 1:
        paths(s, [pg], CY, 1.5, closed=True, fill=CY, alpha=0.1)
    else:
        paths(s, [pg], CY, 0.75, closed=True)
    wipe(s, x0s + 0.14, y0 + 0.12, 2.15, 0.56, [P(nm, S("med", 12, CY if i == 1 else TXT)), P(en, M(6.5, MUT, 1.2))],
         anchor="m", inset=0.06)
    wipe(s, x0s + 2.45, y0 + 0.22, 3.75, 0.36, P(comp, S("reg", 8.5, TXT)), inset=0.06)
    level(s, 2.12, y0, "", M(7, CY))
    lbl(s, ML, y0 - 0.02, 1.2, 0.36, P(code, S(MONOL, 20, CY if i == 1 else TXT, spc=-0.5)))
    lbl(s, ML, y0 + 0.36, 1.3, 0.15, P(f"EL +{(3 - i) * 1.0:.1f}", M(6.5, MUT)))
    ly_ = y0 + 0.41
    paths(s, [[(x1s, ly_), (x1s + 0.35, ly_)]], CY, 0.5)
    big_, unit_, cap_ = VAL[i]
    lbl(s, x1s + 0.45, ly_ - 0.3, 3.3, 0.44, P([(big_, S(MONOL, 24, CY if i == 1 else TXT, spc=-0.8)),
                                                  ("  " + unit_, S("reg", 9, MUT))]))
    lbl(s, x1s + 0.45, ly_ + 0.15, 3.4, 0.16, P(cap_, S("reg", 8, MUT)))
rx0 = 7.95
paths(s, [[(rx0, 1.98), (rx0, 6.12)], [(rx0 + 0.4, 1.98), (rx0 + 0.4, 6.12)]], CY, 0.5, dashv="dash")
line(s, rx0 + 0.13, 5.95, rx0 + 0.13, 2.15, CY, 0.75, tail="triangle")
line(s, rx0 + 0.27, 2.15, rx0 + 0.27, 5.95, MUT, 0.75, tail="triangle")
wipe(s, rx0 - 0.02, 6.16, 1.0, 0.16, P("RISER · DATA ↑ CTRL ↓", M(6.5, MUT, 0.4)), inset=0.0)

# ════════ 10 자원순환 계통도 ══════════════════════════════════════════════
s = body("SY-201", "WATER CYCLE SCHEMATIC", "빗물 연 112만 m³의 75%를 저류하고, 그중 59.5%를 조경·냉각 용수로 다시 쓴다",
         "자원순환 계통도", "NTS", "SY",
         "[BP 02 본문 — 계통도] 노드는 윤곽선 상자(코드 + 이름 + 유량), 배관은 직각 배선이며 선 굵기가 유량에 비례합니다. "
         "유량을 바꾸면 선 굵기(0.6 + 2.4 × 유량/최대)와 라벨, 하단 수지 검증식을 함께 고치세요. 재이용 묶음 하나만 시안 면입니다.",
         src="주: 단위 천 m³/년. 연평균 강수 1,310 mm × 124 ha, 유출계수 0.69\n출처: 솔마루 물순환 기본계획 REV B")
Q = {"run": 1120, "inf": 280, "sto": 840, "land": 300, "cool": 200, "dis": 340}
assert Q["inf"] + Q["sto"] == Q["run"] and Q["land"] + Q["cool"] + Q["dis"] == Q["sto"]


def qw(q):
    return 0.6 + 2.4 * q / 1120


def node(s, x, y, w, h, code, name, q, hot=False):
    if hot:
        b = box(s, x, y, w, h, line=CY, lw=1.0)
        set_fill(b, CY, alpha=0.14)
    else:
        box(s, x, y, w, h, fill=BG, line=CY, lw=0.75)
    lbl(s, x + 0.1, y + 0.08, w - 0.2, 0.15, P(code, M(6.5, CY if hot else MUT, 1.0)))
    lbl(s, x + 0.1, y + 0.25, w - 0.2, 0.22, P(name, S("med", 11, TXT)))
    lbl(s, x + 0.1, y + h - 0.36, w - 0.2, 0.3, P([(f"{q:,}", S(MONOL, 16, CY if hot else TXT, spc=-0.4)),
                                                    ("  천 m³/년", S("reg", 7.5, MUT))]))


yc = 3.62
node(s, 0.87, yc - 0.5, 2.0, 1.0, "RUNOFF · R-00", "강우 유출", Q["run"])
node(s, 3.87, yc - 0.5, 2.0, 1.0, "STORAGE · T-01", "저류조 42,000 m³", Q["sto"])
node(s, 6.87, yc - 0.5, 2.0, 1.0, "TREATMENT · W-01", "정화 시설", Q["sto"])
node(s, 10.27, 1.98, 2.2, 0.95, "REUSE · U-01", "조경 용수", Q["land"], hot=True)
node(s, 10.27, yc - 0.475, 2.2, 0.95, "REUSE · U-02", "냉각 용수", Q["cool"], hot=True)
node(s, 10.27, 4.68, 2.2, 0.95, "DISCHARGE · D-01", "하천 방류", Q["dis"])
node(s, 0.87, 5.05, 2.0, 0.9, "INFILTRATION · G-01", "투수 포장 침투", Q["inf"])
line(s, 2.87, yc, 3.87, yc, CY, qw(840), tail="triangle")
line(s, 5.87, yc, 6.87, yc, CY, qw(840), tail="triangle")
line(s, 1.87, yc + 0.5, 1.87, 5.05, CY, qw(280), tail="triangle")
paths(s, [[(8.87, yc - 0.2), (9.55, yc - 0.2), (9.55, 2.455), (10.27, 2.455)]], CY, qw(300))
line(s, 9.95, 2.455, 10.27, 2.455, CY, qw(300), tail="triangle")
line(s, 8.87, yc, 10.27, yc, CY, qw(200), tail="triangle")
paths(s, [[(8.87, yc + 0.2), (9.55, yc + 0.2), (9.55, 5.155), (10.27, 5.155)]], CY, qw(340))
line(s, 9.95, 5.155, 10.27, 5.155, CY, qw(340), tail="triangle")
for x, y_, t in [(3.0, yc - 0.32, "840"), (6.0, yc - 0.32, "840"), (1.95, 4.45, "280"), (9.6, 2.9, "300"),
                 (9.6, yc - 0.32 + 0.02, "200"), (9.6, 4.45, "340")]:
    lbl(s, x, y_, 0.6, 0.18, P(t, M(8, TXT, w=500)))
paths(s, [[(12.47, 5.155), (12.6, 5.155), (12.6, 6.12), (0.72, 6.12), (0.72, yc), (0.87, yc)]], MUT, 0.75, dashv="dash")
wipe(s, 4.6, 6.04, 3.6, 0.16, P("증발 · 강우 — 자연 순환 (계통 밖)", M(6.5, MUT, 0.6), a="c"), inset=0.02)
dim(s, (12.47, 1.98), (12.47, yc + 0.475), -0.12, "REUSE 500 · 59.5%", M(7, CY, w=500), lbl_off=0.13, wbox=1.8)
text(s, 3.87, 4.55, 5.0, 1.15,
     [P("NOTES", M(7, CY, 1.4, 500), sa=3),
      P("1.  수지: 침투 280 + 조경 300 + 냉각 200 + 방류 340 = 유출 1,120", S("reg", 8.5, TXT), ls=1.3),
      P("2.  저류율 840 ÷ 1,120 = 75.0% · 재이용률 500 ÷ 840 = 59.5%", S("reg", 8.5, TXT), ls=1.3),
      P("3.  저류조 42,000 m³ = 설계 강우 80 mm/일 대응", S("reg", 8.5, TXT), ls=1.3)])

# ════════ 11 에너지 수지 ═════════════════════════════════════════════════
s = body("SY-301", "ENERGY BALANCE", "입주 단계에 맞춰 수열·태양광을 늘려, 2035년 에너지 자립률 41.9%에 닿는다",
         "에너지 수지", "—", "SY",
         "[BP 02 본문 — 라인 차트 + 구성] 라인은 네이티브 차트입니다. 생산 계열만 시안 1.75pt + 속 빈 원 마커, 수요는 회청색. "
         "선 끝 직접 라벨과 아래 자립률 행, 목표 연도 띠는 도형이라 값을 바꾸면 함께 고치세요. 자립률 = 생산 ÷ 수요.",
         src="주: GWh/년, 전력+열 환산 합계. 자립률 = 단지 내 생산 ÷ 수요. 2029년은 1단계 1,400세대 입주분\n"
             "출처: 솔마루 에너지 기본계획 REV C (2026.11)")
CX, CY0, CW_, CH_ = ML, 1.95, 7.8, 3.75
PL = (0.075, 0.07, 0.83, 0.8)
cd = CategoryChartData()
cd.categories = EN_YRS
cd.add_series("수요", DEMAND, number_format="0")
cd.add_series("생산", GEN, number_format="0")
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY0), E(CW_), E(CH_), cd)
ch = gf.chart
chart_base(ch, 8, MUT, MONO, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 350, 0
axis_style(ch.category_axis, MUT, 8, line=CY, face=MONO)
for i, (col, w_) in enumerate([(MUT, 1.0), (CY, 1.75)]):
    sr = ch.plots[0].series[i]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w_)
    sr.marker.style = XL_MARKER_STYLE.CIRCLE
    sr.marker.size = 6 if i else 4
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.rgb = rgb(BG)
    sr.marker.format.line.color.rgb = rgb(col)
for va in ch._chartSpace.iter(qn("c:valAx")):
    cb = va.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, "Pretendard", "Geist Mono")
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY0, CW_, CH_, PL, 7, 0, 350)
band = box(s, PX + PW * 6 / 7, PY, PW / 7, PH, line=None)
set_fill(band, CY, alpha=0.08)
lbl(s, PX + PW * 6 / 7, PY - 0.2, PW / 7, 0.15, P("TARGET", M(6.5, CY, 1.0, 500), a="c"))
tk = []
for v in (0, 100, 200, 300):
    tk.append([(PX - 0.12, vy(v)), (PX - 0.04, vy(v))])
    lbl(s, PX - 0.55, vy(v) - 0.08, 0.4, 0.16, P(str(v), M(7, MUT), a="r"))
tk.append([(PX - 0.08, vy(0)), (PX - 0.08, vy(300))])
paths(s, tk, CY, 0.5)
lbl(s, PX - 0.55, vy(300) - 0.32, 1.0, 0.15, P("GWh/년", M(6.5, MUT)))
lbl(s, cc(6) + 0.12, vy(310) - 0.18, 1.0, 0.36, [P("수요", S("reg", 8.5, MUT)), P("310", M(9, TXT, w=500))])
lbl(s, cc(6) + 0.12, vy(130) - 0.18, 1.0, 0.36, [P("생산", S("med", 8.5, CY)), P("130", M(9, CY, w=500))])
yr_ = CY0 + CH_ + 0.02
lbl(s, CX, yr_, 0.9, 0.16, P("자립률", S("reg", 8, MUT)))
line(s, PX, yr_ - 0.04, PX + PW, yr_ - 0.04, GRID, 0.5)
for i, (d_, g_) in enumerate(zip(DEMAND, GEN)):
    lbl(s, cc(i) - 0.4, yr_, 0.8, 0.16, P(f"{g_ / d_ * 100:.1f}%", M(8, CY if i == 6 else TXT, w=500 if i == 6 else 400), a="c"))
rx = GX(22.5)
lbl(s, rx, 2.0, 3.6, 0.16, P("2035 GENERATION MIX", M(7.5, CY, 1.4, 500)))
line(s, rx, 2.25, MR, 2.25, CY, 0.75)
lbl(s, rx, 2.38, 3.6, 0.5, P([("130", S(MONOL, 30, TXT, spc=-1)), ("  GWh/년 = 수요 310의 41.9%", S("reg", 9, MUT))]))
MIX = [("수열 히트펌프", 52), ("태양광", 39), ("연료전지", 39)]
assert sum(v for _, v in MIX) == 130
y = 3.18
for nm, v in MIX:
    lbl(s, rx, y, 2.0, 0.2, P(nm, S("reg", 9.5, TXT)))
    lbl(s, MR - 1.2, y, 1.2, 0.2, P([(f"{v}", M(9.5, TXT, w=500)), (f"  {v / 130 * 100:.0f}%", M(8, MUT))], a="r"))
    box(s, rx, y + 0.27, 3.6 * v / 52, 0.09, line=CY, lw=0.6, fill=CY if nm == "수열 히트펌프" else None)
    y += 0.62
line(s, rx, 5.08, MR, 5.08, GRID, 0.5)
text(s, rx, 5.18, 3.6, 0.95,
     [P("2035 DEMAND 310 GWh", M(7, MUT, 1.2), sa=3),
      P("주거 124 · 업무·상업 143 · 공공 43 GWh. 업무지구 냉방 부하가 수요의 46%를 차지해, 수열을 1순위 열원으로 둔다.",
        S("reg", 8.5, TXT), ls=1.35)])
assert 124 + 143 + 43 == 310

# ════════ 12 간지 03 ═════════════════════════════════════════════════════
divider("03", "시공 계획", "CONSTRUCTION",
        "3단계 108개월 동안 2조 1,600억 원을 어떻게 나눠 넣고, 무엇이 임계 경로인지 정한다.",
        [("CN-101", "단계별 개발 계획", "13"), ("CN-201", "사업비 투입 곡선", "14"), ("CN-202", "사업비 구성", "15"),
         ("CN-301", "마스터 공정표", "16"), ("SC-101", "주요 설계 기준", "17")],
        "[BP 03 간지 · 축 버블] 섹션 번호·이름·요약만 바꿔 씁니다. 시트가 5행을 넘으면 행 간격 0.4in를 0.34in로 줄이세요. "
        "원 안 번호는 두 자리 모노 숫자가 가장 안정적입니다.")

# ════════ 13 단계별 개발 계획 ═════════════════════════════════════════════
s = body("CN-101", "PHASING PLAN", "3단계로 나눠 짓되, 2단계(2030–2032)에 사업비 45%와 세대 57%를 몰아 정점을 만든다",
         "단계별 개발 계획", "1:10000", "CN",
         "[BP 02 본문 — 단계 스몰 멀티플] 같은 평면을 3번 반복하고, 이전 단계 = 해치, 해당 단계 = 시안 면, 이후 단계 = 점선으로 칠합니다. "
         "블록별 단계 배정은 build.py의 PHASE 표 하나만 바꾸면 세 평면이 함께 바뀝니다. 아래 수치 합계는 CN-201·CN-202와 같아야 합니다.",
         src="주: 사업비는 억 원(2026년 불변). 세대는 단계 준공 기준. 누적 공정률 = 누적 사업비 ÷ 21,600억 원\n출처: 솔마루 단계 개발 계획 REV B")
pw = 3.73
for i, (p, yrs, cost, hh, scope) in enumerate(PHASES):
    x0 = ML + i * (pw + 0.4)
    pp = Plan(x0 + pw / 2, 3.42, 0.00272, 0)
    site_plan(s, pp, (x0, 1.9, x0 + pw, 4.98), full=False, phase_view=p, bubbles=False)
    bubble(s, x0 + 0.18, 5.32, 0.34, str(p), M(10, CY if p == 2 else TXT, w=500), lw=1.0 if p == 2 else 0.75)
    lbl(s, x0 + 0.45, 5.17, 3.2, 0.18, P(f"PHASE {p}   ·   {yrs}", M(7.5, CY if p == 2 else MUT, 1.2, 500)))
    lbl(s, x0 + 0.45, 5.35, 3.3, 0.2, P(scope, S("med", 10, TXT)))
    cum = sum(q[2] for q in PHASES[:i + 1])
    line(s, x0, 5.66, x0 + pw, 5.66, GRID, 0.5)
    for j, (k, v, u) in enumerate([("사업비", f"{cost:,}", f"억 원 · {cost / TOTAL * 100:.0f}%"),
                                   ("세대", f"{hh:,}", f"세대 · 누적 {sum(q[3] for q in PHASES[:i + 1]):,}"),
                                   ("공정", f"{cum / TOTAL * 100:.1f}", "% 누적")]):
        xx = x0 + j * 1.27
        lbl(s, xx, 5.72, 1.2, 0.14, P(k, M(6.5, MUT, 1.0)))
        lbl(s, xx, 5.86, 1.25, 0.28, P(v, S(MONOL, 15, CY if (p == 2 and j < 2) else TXT, spc=-0.4)))
        lbl(s, xx, 6.13, 1.25, 0.14, P(u, S("reg", 6.5, MUT)))
for i, (lab, kind) in enumerate([("이전 단계 완료", "h"), ("해당 단계 시공", "c"), ("이후 단계", "d")]):
    x_ = 8.3 + i * 1.47
    pg = [(x_, 1.72), (x_ + 0.24, 1.72), (x_ + 0.24, 1.86), (x_, 1.86)]
    if kind == "h":
        paths(s, hatch_segs(pg, 45, 0.05), HAT, 0.6)
        paths(s, [pg], CY, 0.5, closed=True)
    elif kind == "c":
        paths(s, [pg], CY, 1.0, closed=True, fill=CY, alpha=0.22)
    else:
        paths(s, [pg], MUT, 0.5, closed=True, dashv="sysDash")
    lbl(s, x_ + 0.3, 1.70, 1.15, 0.18, P(lab, S("reg", 8, MUT)))

# ════════ 14 사업비 투입 곡선 (히어로 차트) ══════════════════════════════
s = fullsheet("CN-201", "CASH FLOW · S-CURVE", "사업비 투입 곡선",
              "[BP 04 전면 도면 — 히어로 차트] 막대(연간 투입)와 라인(누적 공정률)은 같은 위치·같은 플롯 영역의 네이티브 차트 2개입니다. "
              "데이터를 바꾸면 두 차트를 함께 고치고, 단계 경계 축선·버블, 좌우 눈금자, 30/75/100% 라벨, 정점 주석(도형)을 옮기세요.",
              title="사업비 2조 1,600억 원의 75%가 2032년까지 들어가고, 투입 정점은 2030년 3,420억 원이다", tw=8.6, grp="CN")
HX, HY, HW, HH_ = ML, 1.62, 12.0, 4.72
HPL = (0.075, 0.16, 0.85, 0.74)
VMAX = 5000
cd = CategoryChartData()
cd.categories = YEARS
cd.add_series("연간 투입(억 원)", SPEND, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(HX), E(HY), E(HW), E(HH_), cd).chart
chart_base(ch, 8.5, MUT, MONO, plot_layout=HPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 8.5, line=CY, face=MONO)
pl_ = ch.plots[0]
pl_.gap_width = 67
ser = pl_.series[0]
fill_of(ser.format, None, line=CY, lw=0.75)
fill_of(ser.points[3].format, CY, line=CY, lw=0.75)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "#,##0", False
dl.font.size = Pt(8.5)
dl.font.color.rgb = rgb(TXT)
chart_fonts(ch, "Pretendard", "Geist Mono")
cd2 = CategoryChartData()
cd2.categories = YEARS
cd2.add_series("누적 공정률(%)", CUM, number_format="0.0")
ch2 = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(HX), E(HY), E(HW), E(HH_), cd2).chart
chart_base(ch2, 8.5, MUT, MONO, plot_layout=HPL)
axis_style(ch2.value_axis, visible=False)
ch2.value_axis.maximum_scale, ch2.value_axis.minimum_scale = 100, 0
axis_style(ch2.category_axis, visible=False)
sr = ch2.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb = rgb(CY)
sr.format.line.width = Pt(1.5)
sr.marker.style = XL_MARKER_STYLE.CIRCLE
sr.marker.size = 6
sr.marker.format.fill.solid()
sr.marker.format.fill.fore_color.rgb = rgb(BG)
sr.marker.format.line.color.rgb = rgb(CY)
for va in ch2._chartSpace.iter(qn("c:valAx")):
    cb = va.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch2, "Pretendard", "Geist Mono")

_lf = [sh for sh in s.shapes if sh.has_chart][-1]._element
_bf = [sh for sh in s.shapes if sh.has_chart][0]._element
_bf.addprevious(_lf)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(HX, HY, HW, HH_, HPL, 9, 67, VMAX)


def vp(p):
    return PY + PH * (1 - p / 100)


tk = []
for v in range(0, 5001, 1000):
    tk.append([(PX - 0.16, vy(v)), (PX - 0.06, vy(v))])
    lbl(s, PX - 0.75, vy(v) - 0.08, 0.55, 0.16, P(f"{v:,}", M(7, MUT), a="r"))
tk.append([(PX - 0.11, vy(0)), (PX - 0.11, vy(5000))])
for p in range(0, 101, 25):
    tk.append([(PX + PW + 0.06, vp(p)), (PX + PW + 0.16, vp(p))])
    lbl(s, PX + PW + 0.2, vp(p) - 0.08, 0.5, 0.16, P(f"{p}%", M(7, CY if p in (0, 100) else MUT)))
tk.append([(PX + PW + 0.11, vp(0)), (PX + PW + 0.11, vp(100))])
paths(s, tk, CY, 0.5)
lbl(s, PX - 0.75, PY - 0.3, 1.2, 0.15, P("억 원 / 년", M(6.5, MUT)))
lbl(s, PX + PW - 0.4, PY - 0.3, 1.2, 0.15, P("누적 공정률", M(6.5, CY), a="r"))
bxs = [PX + PW * 3 / 9, PX + PW * 6 / 9]
axl = [[(x, PY - 0.12), (x, PY + PH)] for x in bxs]
sh = paths(s, axl, CY, 0.6, dashv="lgDashDot", la=0.7)
to_back(sh)
for i, (p, yrs, cost, hh, scope) in enumerate(PHASES):
    xm = PX + PW * (3 * i + 1.5) / 9
    bubble(s, xm - 0.62, PY - 0.08, 0.26, str(p), M(8, CY, w=500), lw=0.75)
    lbl(s, xm - 0.44, PY - 0.17, 1.6, 0.18, P([(f"{cost:,}억", M(8, TXT, w=500)), (f"  {cost / TOTAL * 100:.0f}%", M(7, MUT))]))
for i in (2, 5, 8):
    x, y = cc(i), vp(CUM[i])
    if i == 2:
        lbl(s, x - bw / 2 - 0.76, y - 0.2, 0.7, 0.18, P(f"{CUM[i]:.1f}%", M(9, CY, w=500), a="r"))
    else:
        lbl(s, x - 0.45, y - 0.34, 0.9, 0.18, P(f"{CUM[i]:.1f}%", M(9, CY, w=500), a="c"))
pk = (cc(3), vy(3420))
xl_ = pk[0] - bw / 2 - 0.3
paths(s, [[(pk[0] - bw / 2 - 0.02, pk[1] + 0.2), (xl_, pk[1] - 0.45), (xl_ - 1.75, pk[1] - 0.45)]], TXT, 0.5)
lbl(s, xl_ - 2.4, pk[1] - 0.84, 2.4, 0.36,
    [P("PEAK  2030", M(7, CY, 1.2, 500), a="r"), P("연간 3,420억 원 = 총사업비의 15.8%", S("reg", 8, TXT), a="r")])
lbl(s, ML, 6.42, 8.0, 0.16, P([("주:", T_SRCB), (" 억 원, 2026년 불변가격. 누적 공정률 = 누적 투입 ÷ 21,600억 원. 단계 합계 6,480 · 9,720 · 5,400", T_SRC)]))

# ════════ 15 사업비 구성 (워터폴) ═════════════════════════════════════════
s = body("CN-202", "COST BUILD-UP", "총사업비 2조 1,600억 원 중 51.0%가 땅과 기반시설이고,\n스마트 인프라는 2,160억 원(10.0%)이다",
         "사업비 구성", "—", "CN",
         "[BP 02 본문 — 워터폴] 네이티브 누적 막대(투명 ‘기준’ 계열 + ‘금액’ 계열)입니다. 데이터 편집에서 기준 열이 누적값입니다. "
         "값 라벨·점선 연결선·상단 치수 브래킷·오른쪽 총액 치수선은 도형이라 값을 바꾸면 함께 옮기세요. 시안 채움은 한 항목만.",
         src="주: 억 원, 2026년 불변가격, 부가세 별도. 예비비 = 공사비의 5%\n출처: 솔마루 개략 사업비 산정서 REV C")
cats = [n for n, _ in COST] + ["총사업비"]
vals = [v for _, v in COST] + [TOTAL]
basev = [sum(v for _, v in COST[:i]) for i in range(len(COST))] + [0]
WX, WY, WW, WH = ML, 1.95, 8.3, 4.35
WPL = (0.03, 0.12, 0.86, 0.72)
WMAX = 24000
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준", basev, number_format="#,##0")
cd.add_series("금액", vals, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(WX), E(WY), E(WW), E(WH), cd).chart
chart_base(ch, 8, MUT, "reg", plot_layout=WPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 8, line=CY)
pl_ = ch.plots[0]
pl_.gap_width, pl_.overlap = 55, 100
fill_of(pl_.series[0].format, None)
s1 = pl_.series[1]
fill_of(s1.format, None, line=CY, lw=0.75)
fill_of(s1.points[3].format, CY, line=CY, lw=0.75)
fill_of(s1.points[7].format, None, line=CY, lw=1.5)
chart_fonts(ch, "Pretendard", "Pretendard")
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(WX, WY, WW, WH, WPL, 8, 55, WMAX)
con = []
for i in range(8):
    top = basev[i] + vals[i]
    hot = i == 3
    lbl(s, cc(i) - 0.5, vy(top) - 0.22, 1.0, 0.18, P(f"{vals[i]:,}", M(8.5, CY if hot else TXT, w=500 if hot or i == 7 else 400), a="c"))
    if i < 6:
        con.append([(cc(i) + bw / 2, vy(top)), (cc(i + 1) - bw / 2, vy(top))])
con.append([(cc(6) + bw / 2, vy(TOTAL)), (cc(7) - bw / 2, vy(TOTAL))])
paths(s, con, MUT, 0.5, dashv="dash")
b11 = sum(v for _, v in COST[:3])
dim(s, (cc(0) - bw / 2, vy(b11) - 0.3), (cc(2) + bw / 2, vy(b11) - 0.3), 0.0, None)
lbl(s, cc(1) - 1.0, vy(b11) - 0.55, 2.0, 0.18, P([("땅 + 기반시설  ", S("reg", 8, MUT)), (f"{b11:,} · {b11 / TOTAL * 100:.1f}%", M(8, TXT, w=500))], a="c"))
xd = cc(7) + bw / 2 + 0.28
dim(s, (xd, vy(0)), (xd, vy(TOTAL)), 0.0, "21,600", M(8, CY, w=500), lbl_off=0.14, wbox=0.9)
rx = GX(23)
lbl(s, rx, 2.0, 3.4, 0.16, P("PHASE ALLOCATION", M(7.5, CY, 1.4, 500)))
line(s, rx, 2.25, MR, 2.25, CY, 0.75)
y = 2.42
for p, yrs, cost, hh, scope in PHASES:
    bubble(s, rx + 0.15, y + 0.17, 0.3, str(p), M(8.5, CY if p == 2 else TXT, w=500))
    lbl(s, rx + 0.42, y + 0.0, 1.5, 0.16, P(yrs, M(7, MUT, 0.6)))
    lbl(s, rx + 0.42, y + 0.15, 2.6, 0.34, P([(f"{cost:,}", S(MONOL, 20, CY if p == 2 else TXT, spc=-0.6)),
                                              ("  억 원", S("reg", 8.5, MUT))]))
    lbl(s, MR - 0.6, y + 0.2, 0.6, 0.2, P(f"{cost / TOTAL * 100:.0f}%", M(9, TXT), a="r"))
    box(s, rx + 0.42, y + 0.58, 2.7 * cost / 9720, 0.07, line=CY, lw=0.6, fill=CY if p == 2 else None)
    y += 0.9
line(s, rx, 5.2, MR, 5.2, GRID, 0.5)
text(s, rx, 5.28, 3.4, 0.9, P("스마트 인프라 2,160억 원 = 센서·스마트 폴, 공동구 계측, 디지털 트윈, 통합관제센터. 단계 배분은 CN-201 투입 곡선과 같은 값이다.",
                             S("reg", 8.5, TXT), ls=1.35))

# ════════ 16 마스터 공정표 ════════════════════════════════════════════════
s = body("CN-301", "MASTER SCHEDULE", "2027년 1월 착수, 2035년 12월 준공 — 제방·공동구·업무지구·북측 주거가 임계 경로다",
         "마스터 공정표", "—", "CN",
         "[BP 02 본문 — 간트] 연도 격자 도형 위에 막대를 놓습니다. 막대 x = 시작 연도, 너비 = 기간 × 연 폭(0.956in). "
         "임계 경로만 시안 채움, 나머지는 윤곽선. 마일스톤은 마름모, 단계 경계는 일점쇄선 축선 + 상단 치수선으로 표기합니다.",
         src="주: 막대는 연 단위 위치(분기 해상도). 임계 경로 = 여유 0개월 작업\n출처: 솔마루 마스터 공정 계획 REV B")
G0, GWY = 4.07, 8.6 / 9


def gx(t):
    return G0 + (t - 2027) * GWY


WP = [("WP-01", "기본·실시설계", 2027.0, 2028.0, False), ("WP-02", "인허가·보상", 2027.0, 2028.5, False),
      ("WP-03", "부지조성·제방", 2027.5, 2029.75, True), ("WP-04", "공동구·상하수도", 2028.25, 2030.5, True),
      ("WP-05", "수변공원", 2028.75, 2029.95, False), ("WP-06", "주거 1차 1,400세대", 2028.0, 2029.95, False),
      ("WP-07", "업무지구·중앙공원", 2030.0, 2032.95, True), ("WP-08", "주거 2차 5,600세대", 2030.0, 2032.95, False),
      ("WP-09", "스마트 인프라·디지털 트윈", 2029.0, 2034.5, False), ("WP-10", "북측 주거 2,800세대·구릉공원", 2033.0, 2035.95, True)]
for i, (p, yrs, cost, hh, scope) in enumerate(PHASES):
    a, b = gx(2027 + 3 * i), gx(2030 + 3 * i)
    dim(s, (a, 2.28), (b, 2.28), 0.0, None)
    bubble(s, a + 0.22, 2.06, 0.22, str(p), M(7, CY, w=500), lw=0.6)
    lbl(s, a + 0.4, 1.98, 2.4, 0.16, P([(f"PH{p}  {yrs}", M(7, TXT, 0.4)), (f"   {cost:,}억", M(7, MUT))]))
for k in range(9):
    lbl(s, gx(2027 + k), 2.36, GWY, 0.16, P(str(2027 + k), M(7.5, MUT), a="c"))
RY0, RH = 2.62, 0.31
nrows = len(WP) + 1
grid_l = [[(gx(2027 + k), RY0), (gx(2027 + k), RY0 + nrows * RH)] for k in range(10)]
paths(s, grid_l, GRID, 0.5)
rows_l = [[(ML, RY0 + r * RH), (MR, RY0 + r * RH)] for r in range(1, nrows + 1)]
paths(s, rows_l, GRID, 0.5, la=0.8)
line(s, ML, RY0, MR, RY0, CY, 0.75)
sh = paths(s, [[(gx(2030), 2.3), (gx(2030), RY0 + nrows * RH)], [(gx(2033), 2.3), (gx(2033), RY0 + nrows * RH)]],
           CY, 0.6, dashv="lgDashDot", la=0.8)
lbl(s, ML, RY0 + 0.09, 1.0, 0.16, P("MS", M(7.5, CY, w=500)))
lbl(s, ML + 0.62, RY0 + 0.08, 2.5, 0.18, P("마일스톤", S("med", 9.5, TXT)))
MS = [(2027.02, "2027.01 착수", False, "r"), (2029.95, "2029.12 1단계 준공", False, "l"),
      (2032.95, "2032.12 2단계 준공", False, "l"), (2035.95, "2035.12 최종 준공", True, "l")]
for t, lb, fin, side in MS:
    xx, yy = gx(t), RY0 + RH / 2
    box(s, xx - 0.07, yy - 0.07, 0.14, 0.14, fill=CY if fin else BG, line=CY, lw=0.75, shape="diamond")
    if side == "r":
        lbl(s, xx + 0.1, yy - 0.08, 1.4, 0.16, P(lb, M(7, TXT)))
    else:
        lbl(s, xx - 1.6, yy - 0.08, 1.5, 0.16, P(lb, M(7, CY if fin else TXT, w=500 if fin else 400), a="r"))
for r, (code, nm, t0, t1, crit) in enumerate(WP, start=1):
    yy = RY0 + r * RH + RH / 2
    lbl(s, ML, yy - 0.08, 0.6, 0.16, P(code, M(7, CY if crit else MUT, w=500 if crit else 400)))
    lbl(s, ML + 0.62, yy - 0.1, 2.75, 0.2, P(nm, S("reg", 9.5, TXT)))
    lbl(s, 3.35, yy - 0.08, 0.6, 0.16, P(f"{round((t1 - t0) * 12)}M", M(7, MUT), a="r"))
    box(s, gx(t0), yy - 0.065, gx(t1) - gx(t0), 0.13, fill=CY if crit else None, line=CY, lw=0.75)
lbl(s, ML, RY0 + nrows * RH + 0.06, 6.0, 0.16, P([("■ ", M(7, CY)), ("임계 경로   ", S("reg", 8, MUT)), ("□ ", M(7, CY)),
                                                ("일반 작업   ", S("reg", 8, MUT)), ("◇ ", M(7, CY)), ("마일스톤", S("reg", 8, MUT))]))

# ════════ 17 주요 설계 기준 (표 + 리비전) ═════════════════════════════════
s = body("SC-101", "DESIGN CRITERIA", "설계 기준 10개 중 2개를 REV C에서 올렸다 —\n홍수 방어는 200년 빈도, 에너지 자립률은 41.9%다",
         "주요 설계 기준", "—", "SC",
         "[BP 02 본문 — 사양표 + 리비전] 네이티브 표입니다. 바뀐 행은 리비전 구름(도형)으로 감싸고 REV 열에 델타(△) 기호와 "
         "리비전 문자를 둡니다. 오른쪽 리비전 이력표(네이티브 표)의 마지막 행이 현재 리비전과 같아야 합니다.",
         src="주: 내진 등급은 가상 기준. 세대당 녹지 = 310,000 m² ÷ 9,800세대 = 31.6 m²\n출처: 솔마루 설계 기준서 REV C (2026.11.28)")
SPEC = [("계획 면적", "124.0 ha (1,240 × 1,000 m)", "부지 경계 측량 2026.09", ""),
        ("계획 세대 · 인구", "9,800세대 · 23,520명", "세대당 2.4인", ""),
        ("홍수 방어", "200년 빈도 · 계획홍수위 EL +7.2 m", "지반고 EL +10.5 m, 여유고 3.3 m", "C"),
        ("최고 높이", "150 m (업무 36층)", "수변 높이 관리선 1 : 6.24 이하", ""),
        ("에너지 자립률", "41.9% (2035)", "생산 130 ÷ 수요 310 GWh", "C"),
        ("공원 · 녹지", "31.0 ha (25.0%)", "세대당 31.6 m²", ""),
        ("공동구", "7.4 km · 4실", "전력 · 통신 · 상수 · 지역난방", ""),
        ("스마트 기반", "센서 4,800개 · 스마트 폴 620개", "센서 밀도 38.7개/ha", ""),
        ("빗물 재이용", "연 50만 m³ (저류량의 59.5%)", "저류 84만 ÷ 유출 112만 m³ = 75.0%", ""),
        ("내진 설계", "공공 특등급 · 일반 1등급", "설계 지진 재현주기 2,400년", "")]
cw = [0.5, 1.7, 3.05, 2.95, 0.6]
rh = [0.34] + [0.37] * len(SPEC)
tb = Table(s, ML, 1.95, cw, rh)
for c, h in enumerate(["NO.", "항목", "설계 기준", "근거 · 산식", "REV"]):
    tb.cell(0, c, P(h, T_LBL, a="r" if c == 4 else "l"), anchor="b")
tb.hline(0, CY, 0.75)
for r, (k, v, n, rev) in enumerate(SPEC, start=1):
    hot = rev == "C"
    tb.cell(r, 0, P(f"{r:02d}", M(8, CY if hot else MUT, w=500 if hot else 400)))
    tb.cell(r, 1, P(k, S("med" if hot else "reg", 10, TXT)))
    tb.cell(r, 2, P(v, S("med" if hot else "reg", 10, CY if hot else TXT)))
    tb.cell(r, 3, P(n, S("reg", 8.5, MUT)))
    if r < len(SPEC):
        tb.hline(r, GRID, 0.5)
tb.hline(len(SPEC), CY, 0.75)
tb.finalize()
for r, row in enumerate(SPEC, start=1):
    if row[3] == "C":
        x_, y_, w_, h_ = tb.cell_xy(r, 0)
        rev_cloud(s, ML - 0.04, y_ + 0.03, sum(cw) + 0.08, h_ - 0.06)
        xr, yr, wr, hr = tb.cell_xy(r, 4)
        delta(s, xr + wr - 0.2, yr + hr / 2, 0.22, "C")
rx = GX(24.5)
lbl(s, rx, 1.95, 2.7, 0.16, P("REVISIONS", M(7.5, CY, 1.4, 500)))
tb2 = Table(s, rx, 2.2, [0.42, 0.85, 1.43], [0.3, 0.72, 0.72, 0.94])
for c, h in enumerate(["REV", "DATE", "DESCRIPTION"]):
    tb2.cell(0, c, P(h, T_LBL), anchor="b")
tb2.hline(0, CY, 0.75)
REVS = [("A", "2026.08.14", "기본구상 초안"), ("B", "2026.10.02", "발주처 1차 협의 반영 · 3단계 구분 확정"),
        ("C", "2026.11.28", "홍수 방어 100→200년 빈도, 자립률 38.0→41.9%. 제안서 제출본")]
for r, (rv, dt, ds) in enumerate(REVS, start=1):
    hot = rv == "C"
    tb2.cell(r, 0, P(rv, M(9, CY if hot else MUT, w=500)), anchor="t", mt=0.06)
    tb2.cell(r, 1, P(dt, M(7.5, TXT)), anchor="t", mt=0.07)
    tb2.cell(r, 2, P(ds, S("reg", 8.5, TXT if hot else MUT), ls=1.25), anchor="t", mt=0.05)
    if r < 3:
        tb2.hline(r, GRID, 0.5)
tb2.hline(3, CY, 0.75)
tb2.finalize()
lbl(s, rx, 5.08, 2.7, 0.16, P("LEGEND", M(7, MUT, 1.2)))
rev_cloud(s, rx + 0.05, 5.33, 0.42, 0.18, r=0.045)
lbl(s, rx + 0.62, 5.31, 2.1, 0.2, P("리비전 구름 = 이번 회차 변경 행", S("reg", 8, MUT)))
delta(s, rx + 0.26, 5.75, 0.22, "C")
lbl(s, rx + 0.62, 5.66, 2.1, 0.2, P("델타 = 변경된 리비전 문자", S("reg", 8, MUT)))

# ════════ 18 수행 조직 ════════════════════════════════════════════════════
s = body("SC-201", "PROJECT TEAM", "책임기술자 1인 아래 5개 분야 48명이 시트 단위로 책임을 나눈다",
         "수행 조직", "—", "SC",
         "[BP 02 본문 — 조직도] 노드는 윤곽선 상자(모노 코드 · 분야 · 수행사 · 인원), 연결은 직교 배선입니다. 각 분야 아래에 "
         "담당 시트 번호를 적어 ‘누가 어느 도면을 책임지는지’를 보이게 합니다. 외부 자문은 점선 노드로 인원 합계에서 뺍니다.",
         src="주: 인원은 상주 기준, 외부 자문단 3인 제외. 4 + 9 + 12 + 10 + 8 + 5 = 48명\n출처: 솔마루 컨소시엄 수행 계획서")
TEAM = [("D-01", "도시계획", "솔마루 어반엔지니어링", 9, ["G-002", "SP-101", "SP-102", "CN-101"]),
        ("D-02", "건축", "아틀리에 결", 12, ["SP-201", "SC-101"]),
        ("D-03", "토목 · 수자원", "물길엔지니어링", 10, ["SY-201", "CN-301"]),
        ("D-04", "스마트 인프라", "노드웍스", 8, ["SY-101", "SY-301"]),
        ("D-05", "조경 · 환경", "그린결 조경", 5, ["SP-102 녹지", "SY-201 빗물"])]
assert 4 + sum(t[3] for t in TEAM) == 48
pmx, pmy, pmw, pmh = 4.87, 1.98, 3.6, 0.95
b = box(s, pmx, pmy, pmw, pmh, line=CY, lw=1.25)
set_fill(b, CY, alpha=0.12)
lbl(s, pmx + 0.12, pmy + 0.1, 2.0, 0.15, P("D-00  ·  PROJECT MANAGER", M(6.5, CY, 1.0, 500)))
lbl(s, pmx + 0.12, pmy + 0.3, 2.6, 0.24, P("총괄 PM · 책임기술자", S("med", 12.5, TXT)))
lbl(s, pmx + 0.12, pmy + 0.6, 2.6, 0.18, P("솔마루 어반엔지니어링 · 사업비·공정 총괄", S("reg", 8.5, MUT)))
lbl(s, pmx + pmw - 1.0, pmy + 0.28, 0.9, 0.5, P([("4", S(MONOL, 26, CY, spc=-1)), (" 명", S("reg", 9, MUT))], a="r"))
ax_, ay_ = 9.27, 1.98
box(s, ax_, ay_, 3.4, 0.95, fill=BG, line=MUT, lw=0.75, dash="dash")
lbl(s, ax_ + 0.12, ay_ + 0.1, 2.5, 0.15, P("ADVISORY · 외부", M(6.5, MUT, 1.0)))
lbl(s, ax_ + 0.12, ay_ + 0.3, 3.1, 0.24, P("수자원·방재 자문단", S("med", 11.5, TXT)))
lbl(s, ax_ + 0.12, ay_ + 0.6, 3.1, 0.18, P("교수 2 · 전 하천관리청 1 — 분기별 검토", S("reg", 8.5, MUT)))
line(s, pmx + pmw, pmy + pmh / 2, ax_, ay_ + pmh / 2, MUT, 0.75, dash="dash")
nw, gap = 2.16, 0.3
busy = 3.3
segs = [[(pmx + pmw / 2, pmy + pmh), (pmx + pmw / 2, busy)],
        [(ML + nw / 2, busy), (ML + 4 * (nw + gap) + nw / 2, busy)]]
for i in range(5):
    xc = ML + i * (nw + gap) + nw / 2
    segs.append([(xc, busy), (xc, 3.55)])
paths(s, segs, CY, 0.75)
for i, (code, nm, firm, n, sh_) in enumerate(TEAM):
    x0 = ML + i * (nw + gap)
    box(s, x0, 3.55, nw, 1.2, fill=BG, line=CY, lw=0.75)
    lbl(s, x0 + 0.1, 3.64, 1.2, 0.15, P(code, M(6.5, CY, 1.0, 500)))
    lbl(s, x0 + 0.1, 3.84, 1.5, 0.24, P(nm, S("med", 12, TXT)))
    lbl(s, x0 + 0.1, 4.12, 1.6, 0.18, P(firm, S("reg", 8.5, MUT)))
    lbl(s, x0 + nw - 0.95, 4.3, 0.85, 0.4, P([(str(n), S(MONOL, 22, TXT, spc=-0.8)), (" 명", S("reg", 8.5, MUT))], a="r"))
    paths(s, [[(x0 + 0.25, 4.75), (x0 + 0.25, 4.95)]], CY, 0.5, dashv="sysDash")
    lbl(s, x0, 4.97, nw, 0.15, P("RESPONSIBLE SHEETS", M(6.5, MUT, 0.8)))
    yy = 5.18
    for c in sh_:
        lbl(s, x0, yy, nw, 0.18, P(c, M(8, TXT)))
        yy += 0.22
line(s, ML, 6.18, MR, 6.18, GRID, 0.5)
acc = ML
tot = 48
for n_, lab in [(4, "PM"), (9, "D-01"), (12, "D-02"), (10, "D-03"), (8, "D-04"), (5, "D-05")]:
    w_ = 12.0 * n_ / tot
    box(s, acc, 6.06, w_, 0.07, line=CY, lw=0.5, fill=CY if lab == "PM" else None)
    acc += w_

# ════════ 19 마무리 — END OF SET ══════════════════════════════════════════
s = fullsheet("G-999", "END OF SET", "도면 끝",
              "[BP 04 전면 도면 — 마무리] 표지(G-000)와 짝을 이루는 뒷장입니다. 거대 모노 문구 양끝에 축선·버블을 세우고 "
              "문구 폭을 치수선으로 잽니다. 아래 승인란은 네이티브 표이므로 설계·검토·승인자 이름과 날짜만 바꿔 쓰세요.")
endst = S(MONOL, 120, TXT, spc=-4)
text(s, ML + 0.1, 1.55, 12.0, 2.3, P("END OF SET", endst, ls=0.9), check=False)
wend = text_fit_w([P("END OF SET", endst)])
xa, xb = ML + 0.1 + 0.07, ML + 0.1 + wend - 0.1
for x, lb in ((xa, "A"), (xb, "B")):
    bubble(s, x, 1.18, 0.34, lb, M(9, CY, w=500), lw=0.75)
    paths(s, [[(x, 1.35), (x, 4.35)]], CY, 0.75, dashv="lgDashDot", la=0.85)
dim(s, (xa, 4.05), (xb, 4.05), 0.0, "14 SHEETS  ·  REV C  ·  2026.11.28", M(8, CY, 0.8, 500), lbl_off=-0.16, wbox=4.0)
text(s, ML, 4.72, 6.9, 0.95, [P("검토 의견은 도면 번호로 회신해 주십시오.", S("light", 20, TXT, spc=-0.5), ls=1.2),
                              P("예: SP-201 계획홍수위 EL +7.2 m 재검토 요청", S("reg", 10.5, MUT), ls=1.4)])
lbl(s, ML, 5.82, 6.0, 0.18, P("NEXT REVIEW   2026.12.15   새솔시 도시개발공사 3층 회의실", M(7.5, CY, 1.0, 500)))
lbl(s, ML, 6.06, 6.8, 0.18, P("pm@solmaru-ae.example   ·   02-0000-0000   ·   담당 한서진 건축사", M(7.5, MUT, 0.6)))
lbl(s, 8.67, 4.62, 4.0, 0.16, P("APPROVAL", M(7.5, CY, 1.4, 500)))
tb = Table(s, 8.67, 4.85, [1.33, 1.33, 1.34], [0.28, 0.42, 0.52, 0.28])
for c, (h, nm, dt) in enumerate([("DESIGNED · 설계", "한서진", "2026.11.26"), ("CHECKED · 검토", "오지후", "2026.11.27"),
                                 ("APPROVED · 승인", "새솔시 도시개발공사", "")]):
    tb.cell(0, c, P(h, M(6.5, MUT, 0.6)), anchor="m")
    tb.cell(1, c, P(nm, S("reg", 9.5 if c < 2 else 8.5, TXT)), anchor="m")
    tb.cell(2, c, P("SIGN", M(6.5, GRID, 1.0)), anchor="b", mb=0.05)
    tb.cell(3, c, P(dt or "—", M(7, MUT)), anchor="m")
    for r in range(4):
        tb.border(r, c, "L", CY, 0.5)
        tb.border(r, c, "R", CY, 0.5)
tb.hline(0, CY, 0.75, side="T")
tb.hline(0, CY, 0.5)
tb.hline(1, GRID, 0.5)
tb.hline(2, GRID, 0.5)
tb.hline(3, CY, 0.75)
tb.finalize()

# ── 저장 ──────────────────────────────────────────────────────────────────
NAMES = ["cover", "sheet-index", "big-number-dimensioned", "divider-site", "annotated-site-plan", "land-use-donut-table",
         "building-section", "divider-systems", "system-layer-section", "resource-cycle-schematic", "energy-line-chart",
         "divider-construction", "phasing-small-multiples", "hero-s-curve-chart", "cost-waterfall",
         "master-schedule-gantt", "spec-table-revisions", "project-org-chart", "closing-end-of-set"]
D.save(os.path.join(HERE, "template.pptx"))
assert len(D.prs.slides) == len(NAMES), len(D.prs.slides)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 3, 5, 7, 14, 16], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(NAMES)} warns={len(WARN)}")
