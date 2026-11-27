# -*- coding: utf-8 -*-
"""ppt-hand-drawn-sketch — renewal v5 네이티브 템플릿 (21장).
가상 워크숍 기획사 '밑그림랩(MITGRIM LAB)'이 가상 생활가전 기업 '하루온'과 진행한
'첫 90일 온보딩' 공동설계 워크숍 플레이북 — 리서치 공유 · 2일 워크숍 · 파일럿 결과 · 2027 로드맵.
실행: python3 build.py → template.pptx (넘침 경고만 출력)

로컬 헬퍼(kit 제안 후보)
  seg_pts()  흔들리는 직선 경로(저주파 사인 잡음 + 활 모양 휨 + 끝 오버슈트)
  pen()      둥근 끝 펜 획(poly 열린 경로)          multipath()  한 도형 안 여러 획(FreeformBuilder.move_to)
  brush()    끝으로 갈수록 가늘어지는 마커 획(채움 다각형) loop()  시그니처 '한 번 더 감은 동그라미'
  hl()       형광펜 띠(투명 채움, 맨 뒤로)            hatch()      다각형 사선 해칭(스캔라인, 한 도형)
  sk_outline()/sbox()  손그림 상자(모서리 겹침)       arrow()/carrow()  펜 화살표
  bubble()   말풍선                                    dot_grid()   점 격자 종이(한 도형)
  patt()     차트 계열·점 패턴 채움(사선 해칭)         pen_labels() 차트 값 라벨을 나눔펜으로
"""
import os, sys, math, random, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style, _DASH
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_PATTERN_TYPE as PAT
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
PAPER, INK, MUT = "F4ECDC", "2B2724", "7A7268"          # 종이 / 펜 잉크 / 보조 (원본)
CORAL, MUST, LINE = "E8654A", "E0A92E", "CFC4AC"        # 마커 2색 / 헤어라인 (원본)
PAPER_L, PAPER_D = "FAF6EC", "EAE0CB"                   # 종이 틴트·셰이드
CORAL_L, CORAL_LL, CORAL_D = "F2A491", "F7D6CB", "C24A31"
MUST_L, MUST_LL, MUST_D = "EDC976", "F4E3B4", "A87A14"
INK_L, INK_LL = "3B3632", "57504A"                      # 칠판 장의 선 단계
MUT_L = "A69D90"                                        # 칠판 장의 보조 글자

THEME = {
    "name": "Hand-drawn Sketch",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": MUT, "lt2": LINE, "accent1": CORAL, "accent2": MUST,
               "accent3": MUT, "accent4": LINE, "accent5": CORAL_L, "accent6": MUST_D,
               "hlink": CORAL_D, "folHlink": MUT},
    "major": "Pretendard ExtraBold", "minor": "Pretendard",
}

PEN = face("nanumpen", 400, ea="nanumpen")          # 손글씨 주석 전용
ML = 0.6
CR = 12.733
CW = CR - ML

T_TITLE = S("xbold", 24, INK, spc=-0.6)
T_TITLE_D = S("xbold", 24, PAPER, spc=-0.6)
T_COVER = S("black", 52, INK, spc=-1.6)
T_SRC, T_SRCB = S("reg", 7.5, MUT), S("semi", 7.5, MUT)

L_COVER, L_BODY, L_DIV, L_BLANK, L_DARK = "01 표지 · 스케치", "02 본문 · 노트", "03 간지 · 색면", "04 빈 종이", "05 칠판 · 본문"
TAU = 2 * math.pi

# ════════════════════════════════════════════════════════════════════
# 손그림 헬퍼
# ════════════════════════════════════════════════════════════════════


def _rot(px, py, cx_, cy_, deg):
    a = math.radians(deg)
    c, s_ = math.cos(a), math.sin(a)
    dx, dy = px - cx_, py - cy_
    return (cx_ + dx * c - dy * s_, cy_ + dx * s_ + dy * c)


class Noise:
    def __init__(self, seed, n=2):
        r = random.Random(seed)
        self.t = [(r.uniform(0.6, 1.0) / (k + 1) ** 0.7, r.uniform(0.7, 1.3) * (k + 1), r.uniform(0, TAU)) for k in range(n)]
        self.norm = sum(a for a, _, _ in self.t)

    def __call__(self, u):
        return sum(a * math.sin(TAU * f * u + p) for a, f, p in self.t) / self.norm


def seg_pts(x1, y1, x2, y2, seed=0, amp=0.01, over0=0.0, over1=0.0, step=0.06, period=1.1, bow=None):
    L = math.hypot(x2 - x1, y2 - y1) or 1e-6
    ux, uy = (x2 - x1) / L, (y2 - y1) / L
    nx, ny = -uy, ux
    x1, y1 = x1 - ux * over0, y1 - uy * over0
    L2 = L + over0 + over1
    n = max(3, int(L2 / step) + 1)
    nz = Noise(seed)
    r = random.Random(seed * 7 + 3)
    b = (r.uniform(-1, 1) * amp * 1.3) if bow is None else bow
    out = []
    for i in range(n):
        t = i / (n - 1)
        d = amp * nz(t * L2 / period) + b * math.sin(math.pi * t)
        out.append((x1 + ux * L2 * t + nx * d, y1 + uy * L2 * t + ny * d))
    return out


def _cap(shp, color, lw, alpha=None, dash=None):
    shp.line.color.rgb = rgb(color)
    shp.line.width = Pt(lw)
    if dash:
        shp.line.dash_style = _DASH[dash]
    shp.line._get_or_add_ln().set("cap", "rnd")
    if alpha is not None:
        line_alpha(shp, alpha)


def pen(s, pts, color=INK, lw=1.25, alpha=None, dash=None):
    shp = poly(s, pts, line=color, lw=lw, closed=False)
    _cap(shp, color, lw, alpha, dash)
    return shp


def multipath(s, paths, color=INK, lw=1.0, alpha=None, dash=None):
    p0 = paths[0]
    fb = s.shapes.build_freeform(E(p0[0][0]), E(p0[0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in p0[1:]], close=False)
    for p in paths[1:]:
        fb.move_to(E(p[0][0]), E(p[0][1]))
        fb.add_line_segments([(E(x), E(y)) for x, y in p[1:]], close=False)
    shp = fb.convert_to_shape()
    _strip_style(shp)
    shp.fill.background()
    _cap(shp, color, lw, alpha, dash)
    return shp


def brush(s, pts, w0=0.04, w1=0.016, color=CORAL, alpha=None, tin=0.05, tout=0.08):
    n = len(pts)
    cum = [0.0]
    for i in range(1, n):
        cum.append(cum[-1] + math.dist(pts[i - 1], pts[i]))
    L = cum[-1] or 1e-6
    left, right = [], []
    for i, (x, y) in enumerate(pts):
        a, b = pts[max(0, i - 1)], pts[min(n - 1, i + 1)]
        dx, dy = b[0] - a[0], b[1] - a[1]
        d = math.hypot(dx, dy) or 1e-6
        nx, ny = -dy / d, dx / d
        t = cum[i] / L
        w = (w0 + (w1 - w0) * t) * (0.3 + 0.7 * min(1, t / tin)) * (0.25 + 0.75 * min(1, (1 - t) / tout))
        left.append((x + nx * w / 2, y + ny * w / 2))
        right.append((x - nx * w / 2, y - ny * w / 2))
    return poly(s, left + right[::-1], fill=color, alpha=alpha)


def _se(th, p):
    c, s_ = math.cos(th), math.sin(th)
    e = 2.0 / p
    return math.copysign(abs(c) ** e, c), math.copysign(abs(s_) ** e, s_)


def _nseg(rx, ry, turns=1.0, step=0.045):
    return max(48, int(TAU * math.sqrt((rx * rx + ry * ry) / 2) * turns / step))


def loop(s, cx_, cy_, rx, ry, seed=1, color=CORAL, w=0.05, turns=1.13, tilt=-5, alpha=None, start=None, p=2):
    """시그니처 — 마커로 한 번 더 감아 그린 동그라미(시작은 굵고 끝은 가늘다). p>2 = 둥근 사각."""
    r = random.Random(seed)
    th0 = math.radians(start if start is not None else r.uniform(160, 215))
    p1, p2 = r.uniform(0, TAU), r.uniform(0, TAU)
    n = _nseg(rx, ry, turns)
    pts = []
    for i in range(n + 1):
        u = i / n
        th = th0 + TAU * turns * u
        k = 1 + 0.03 * math.sin(2 * th + p1) + 0.018 * math.sin(3 * th + p2) + 0.06 * (u - 0.5)
        ex, ey = _se(th, p)
        pts.append(_rot(cx_ + rx * k * ex, cy_ + ry * k * ey, cx_, cy_, tilt))
    return brush(s, pts, w, w * 0.42, color, alpha)


def ring(s, cx_, cy_, r, seed=1, color=INK, lw=1.25, fill=None, falpha=None, ry=None, p=2):
    ry = ry or r
    rr = random.Random(seed)
    if fill:
        poly(s, [(cx_ + r * 0.97 * math.cos(TAU * k / 28), cy_ + ry * 0.97 * math.sin(TAU * k / 28)) for k in range(28)],
             fill=fill, alpha=falpha)
    th0 = rr.uniform(0, TAU)
    n = max(34, _nseg(r, ry, 1.08))
    amp = 0.05 if r < 0.5 else 0.02
    pts = []
    for i in range(n + 1):
        u = i / n
        th = th0 + TAU * 1.08 * u
        k = 1 + amp * math.sin(2 * th + th0) + amp * (u - 0.5)
        ex, ey = _se(th, p)
        pts.append((cx_ + r * k * ex, cy_ + ry * k * ey))
    return pen(s, pts, color, lw)


def hl(s, x, y, w, h, color=MUST, alpha=0.5, seed=1, back=True):
    """형광펜 띠 — 위아래 가장자리가 살짝 흔들리고 끝이 비스듬하다."""
    r = random.Random(seed)
    n = max(4, int(w / 0.3))
    a = h * 0.07
    top = [(x + w * i / n, y + r.uniform(-a, a)) for i in range(n + 1)]
    bot = [(x + w * i / n, y + h + r.uniform(-a, a)) for i in range(n + 1)][::-1]
    top[0] = (x + r.uniform(0.01, 0.04), top[0][1])
    bot[-1] = (x - r.uniform(0.0, 0.02), bot[-1][1])
    top[-1] = (x + w + r.uniform(0.0, 0.03), top[-1][1])
    bot[0] = (x + w - r.uniform(0.01, 0.04), bot[0][1])
    tilt = r.uniform(-0.6, 0.6)
    pts = [_rot(px, py, x + w / 2, y + h / 2, tilt) for px, py in top + bot]
    shp = poly(s, pts, fill=color, alpha=alpha)
    if back:
        to_back(shp)
    return shp


def hatch(s, pts, gap=0.07, ang=58, color=INK, lw=0.75, seed=1, alpha=None, inset=0.025):
    """다각형 안 사선 해칭. 모든 획이 한 도형(편집 시 한 번에 색 변경)."""
    if len(pts) < 3:
        return
    cx_ = sum(p[0] for p in pts) / len(pts)
    cy_ = sum(p[1] for p in pts) / len(pts)
    rp = [_rot(x, y, cx_, cy_, ang) for x, y in pts]
    ys = [p[1] for p in rp]
    y0, y1 = min(ys), max(ys)
    r = random.Random(seed)
    m = len(rp)
    paths = []
    yy = y0 + gap * 0.5
    while yy < y1:
        xs = []
        for i in range(m):
            (ax, ay), (bx, by) = rp[i], rp[(i + 1) % m]
            if (ay <= yy < by) or (by <= yy < ay):
                xs.append(ax + (yy - ay) * (bx - ax) / (by - ay))
        xs.sort()
        for k in range(0, len(xs) - 1, 2):
            xa = xs[k] + inset * r.uniform(0.3, 1.3)
            xb = xs[k + 1] - inset * r.uniform(0.3, 1.3)
            if xb - xa > 0.03:
                ja, jb = r.uniform(-0.006, 0.006), r.uniform(-0.006, 0.006)
                paths.append([_rot(xa, yy + ja, cx_, cy_, -ang), _rot(xb, yy + jb, cx_, cy_, -ang)])
        yy += gap * r.uniform(0.9, 1.1)
    if paths:
        return multipath(s, paths, color, lw, alpha)


def sk_outline(s, corners, seed=1, color=INK, lw=1.25, amp=0.008, over=0.06, alpha=None, closed=True, dash=None):
    r = random.Random(seed)
    cs = [(x + r.uniform(-0.008, 0.008), y + r.uniform(-0.008, 0.008)) for x, y in corners]
    pts = []
    m = len(cs)
    edges = m if closed else m - 1
    for i in range(edges):
        a, b = cs[i], cs[(i + 1) % m]
        sp = seg_pts(a[0], a[1], b[0], b[1], seed=seed * 13 + i, amp=amp)
        pts += sp if i == 0 else sp[1:]
    if closed and over > 0:
        a, b = cs[0], cs[1]
        L = math.dist(a, b) or 1
        t = min(over / L, 0.4)
        pts.append((a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t - 0.014))
    return pen(s, pts, color, lw, alpha, dash)


def sbox(s, x, y, w, h, seed=1, rot=0.0, fill=None, falpha=None, line=INK, lw=1.25, double=False,
         hc=None, hgap=0.07, hang=58, halpha=None, dash=None, hlw=0.75):
    cx_, cy_ = x + w / 2, y + h / 2
    cs = [_rot(px, py, cx_, cy_, rot) for px, py in ((x, y), (x + w, y), (x + w, y + h), (x, y + h))]
    if fill:
        poly(s, cs, fill=fill, alpha=falpha)
    if hc:
        hatch(s, cs, hgap, hang, hc, hlw, seed, halpha)
    if line:
        sk_outline(s, cs, seed, line, lw, dash=dash)
        if double:
            sk_outline(s, [(px + 0.03, py + 0.026) for px, py in cs], seed + 50, line, lw * 0.55, alpha=0.6, over=0.0)
    return cs


def qcurve(p0, p1, p2, n=28):
    out = []
    for i in range(n + 1):
        t = i / n
        u = 1 - t
        out.append((u * u * p0[0] + 2 * u * t * p1[0] + t * t * p2[0], u * u * p0[1] + 2 * u * t * p1[1] + t * t * p2[1]))
    return out


def bend(p0, p2, k):
    mx, my = (p0[0] + p2[0]) / 2, (p0[1] + p2[1]) / 2
    L = math.dist(p0, p2)
    ux, uy = (p2[0] - p0[0]) / (L or 1), (p2[1] - p0[1]) / (L or 1)
    return (mx - uy * k * L, my + ux * k * L)


def arrow(s, pts, color=INK, lw=1.25, head=0.12, spread=27, alpha=None):
    pen(s, pts, color, lw, alpha)
    tip = pts[-1]
    base = pts[max(0, len(pts) - 4)]
    a = math.atan2(tip[1] - base[1], tip[0] - base[0])
    a1, a2 = a + math.pi - math.radians(spread), a + math.pi + math.radians(spread + 5)
    pen(s, [(tip[0] + head * math.cos(a1), tip[1] + head * math.sin(a1)), tip,
            (tip[0] + head * 0.9 * math.cos(a2), tip[1] + head * 0.9 * math.sin(a2))], color, lw, alpha)


def carrow(s, p0, p2, k=0.2, color=INK, lw=1.25, head=0.12, alpha=None):
    arrow(s, qcurve(p0, bend(p0, p2, k), p2), color, lw, head, alpha=alpha)


def uline(s, x1, x2, y, seed=1, color=CORAL, w=0.035, rise=-0.025):
    return brush(s, seg_pts(x1, y, x2, y + rise, seed=seed, amp=0.006, over1=0.04), w, w * 0.4, color)


def check(s, cx_, cy_, sz=0.17, color=CORAL, lw=1.75):
    pen(s, [(cx_ - sz * 0.5, cy_ - sz * 0.02), (cx_ - sz * 0.12, cy_ + sz * 0.38), (cx_ + sz * 0.6, cy_ - sz * 0.52)], color, lw)


def cross(s, cx_, cy_, sz=0.15, color=MUT, lw=1.5):
    multipath(s, [[(cx_ - sz / 2, cy_ - sz / 2), (cx_ + sz / 2, cy_ + sz / 2)],
                  [(cx_ + sz / 2 + 0.01, cy_ - sz / 2), (cx_ - sz / 2, cy_ + sz / 2 + 0.01)]], color, lw)


def bubble(s, x, y, w, h, tip, seed=1, fill=PAPER_L, line=INK, lw=1.0, side="b", at=0.25):
    tw = min(0.26, w * 0.22)
    if side == "b":
        pts = [(x, y), (x + w, y), (x + w, y + h), (x + w * at + tw, y + h), tip, (x + w * at, y + h), (x, y + h)]
    elif side == "t":
        pts = [(x, y), (x + w * at, y), tip, (x + w * at + tw, y), (x + w, y), (x + w, y + h), (x, y + h)]
    elif side == "l":
        th = min(0.2, h * 0.35)
        pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y + h * at + th), tip, (x, y + h * at)]
    else:
        th = min(0.2, h * 0.35)
        pts = [(x, y), (x + w, y), (x + w, y + h * at), tip, (x + w, y + h * at + th), (x + w, y + h), (x, y + h)]
    if fill:
        poly(s, pts, fill=fill)
    sk_outline(s, pts, seed, line, lw, over=0.0)


def dot_grid(s, x0, y0, x1, y1, step=0.25, color=LINE, lw=1.2, alpha=0.85):
    paths = []
    y = y0
    while y <= y1 + 1e-6:
        x = x0
        while x <= x1 + 1e-6:
            paths.append([(x, y), (x + 0.008, y)])
            x += step
        y += step
    return multipath(s, paths, color, lw, alpha)


def crspline(pts, per=14):
    out = []
    n = len(pts)
    for i in range(n - 1):
        p0 = pts[i - 1] if i > 0 else pts[i]
        p1, p2 = pts[i], pts[i + 1]
        p3 = pts[i + 2] if i + 2 < n else pts[i + 1]
        for k in range(per):
            t = k / per
            t2, t3 = t * t, t * t * t
            out.append(tuple(0.5 * ((2 * p1[j]) + (-p0[j] + p2[j]) * t + (2 * p0[j] - 5 * p1[j] + 4 * p2[j] - p3[j]) * t2
                                    + (-p0[j] + 3 * p1[j] - 3 * p2[j] + p3[j]) * t3) for j in (0, 1)))
    out.append(pts[-1])
    return out


# ── 텍스트 헬퍼 ─────────────────────────────────────────────────────
def tw(txt, st):
    return text_w(txt, st) / 72


def note(s, x, y, txt, size=20, color=CORAL, rot=0, a="l", w=None):
    """나눔펜 손글씨 주석."""
    st = S(PEN, size, color)
    lines = txt.split("\n")
    w = w or max(tw(l, st) for l in lines) + 0.15
    h = len(lines) * size * 1.22 / 72 + 0.06
    text(s, x, y, w, h, P(txt, st, a=a, ls=0.95), wrap=False, check=False, rot=rot)
    return x, y, w, h


def big(s, x, glyph_top, runs, size, a="l", w=None):
    """큰 숫자 — 글자 윗선(digit top) 기준 배치. Pretendard: 기준선 = 상자 위 + 0.955em, 숫자 높이 0.717em."""
    y = glyph_top - 0.238 * size / 72
    hh = 1.25 * size / 72
    w = w or (sum(text_w(t, st) for t, st in runs) / 72 + 0.4)
    return text(s, x, y, w, hh, P(runs, a=a, ls=1.0), wrap=False, check=False)


def lab(s, x, y, w, txt, st, a="l", h=None):
    return text(s, x, y, w, h or st["s"] / 72 * 1.5, P(txt, st, a=a), wrap=False, check=False)


def hl_line(s, x, top, before, phrase, st, ls=1.0, line_no=0, color=MUST, alpha=0.5, seed=3, pad=0.05):
    """한 줄 텍스트의 특정 구절 뒤에 형광펜. top = 텍스트 상자 위, line_no = 0부터."""
    size = st["s"]
    base = top + (0.955 * ls * size + line_no * 1.193 * ls * size) / 72
    x0 = x + tw(before, st)
    hl(s, x0 - pad, base - 0.36 * size / 72, tw(phrase, st) + 2 * pad, 0.5 * size / 72, color, alpha, seed)


def title_hl(s, title, phrase, st, top=0.66, ls=1.12):
    i = title.find(phrase)
    if i < 0 or wrap_lines(title[:i] + phrase, st, 11.0 * 72) > 1:
        WARN.append(f"[hl] '{phrase}' 첫 줄 아님")
        return
    hl_line(s, ML, top, title[:i], phrase, st, ls=ls, seed=len(title))


# ── 차트 헬퍼 ───────────────────────────────────────────────────────
def patt(fmt, fg, bg_=PAPER, kind=PAT.WIDE_UPWARD_DIAGONAL, line=INK, lw=1.0):
    fmt.fill.patterned()
    fmt.fill.pattern = kind
    fmt.fill.fore_color.rgb = rgb(fg)
    fmt.fill.back_color.rgb = rgb(bg_)
    if line:
        fmt.line.color.rgb = rgb(line)
        fmt.line.width = Pt(lw)
    else:
        fmt.line.fill.background()


def pen_labels(ch):
    for dl in ch._chartSpace.iter(qn("c:dLbls")):
        for d in dl.iter(qn("a:defRPr")):
            for tag in ("a:latin", "a:ea", "a:cs"):
                e = d.find(qn(tag))
                if e is None:
                    e = etree.SubElement(d, qn(tag))
                e.set("typeface", "Nanum Pen")


def series_labels(ser, size, color, fmt, pos):
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = fmt, False
    dl.position = pos
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)


# ════════════════════════════════════════════════════════════════════
# 덱 · 레이아웃
# ════════════════════════════════════════════════════════════════════
D = Deck(THEME)
D.prs.core_properties.title = "핸드드로운 스케치 — 워크숍 플레이북 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_BLANK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, PAPER)
for nm in (L_COVER, L_BODY, L_BLANK):
    bg(D.layouts[nm], PAPER)
bg(D.layouts[L_DARK], INK)
bg(D.layouts[L_DIV], INK)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 2.0, 5.6, 1.95, 52, "black", INK,
                  spc=-1.6, ls=1.05, prompt="덱 제목 (2줄)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.2, 4.9, 0.8, 13, "reg", MUT,
                  ls=1.4, prompt="부제 — 무엇을, 누구와, 어디까지")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.66, 11.0, 0.98, 24, "xbold", INK,
                  spc=-0.6, ls=1.12, prompt="결론을 한 문장으로 쓴 제목 (최대 2줄)")
lo = D.layouts[L_DARK]
for ph in _ph(lo, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY):
    ph._element.getparent().remove(ph._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.66, 11.0, 0.98, 24, "xbold", PAPER,
                  spc=-0.6, ls=1.12, prompt="결론을 한 문장으로 쓴 제목 (최대 2줄)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 7.35, 2.9, 5.38, 0.95, 54, "black", PAPER,
                  spc=-2.0, ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 7.35, 3.98, 5.1, 1.0, 14, "reg", PAPER,
                  ls=1.45, prompt="이 섹션이 말하는 것 1~2문장")

sc = D.scratch()
FOOT = [("MITGRIM LAB", S("monob", 7, MUT, spc=1.4)), ("    하루온 첫 90일 온보딩 플레이북", S("mono", 7, MUT, spc=0.4))]
FOOT_D = [("MITGRIM LAB", S("monob", 7, MUT_L, spc=1.4)), ("    하루온 첫 90일 온보딩 플레이북", S("mono", 7, MUT_L, spc=0.4))]
for nm in (L_COVER, L_BODY, L_BLANK):
    D.move_to_layout(dot_grid(sc, 0.3, 0.3, 13.05, 7.3), nm)
D.move_to_layout(dot_grid(sc, 0.3, 0.3, 13.05, 7.3, color=PAPER, alpha=0.13), L_DARK)
D.move_to_layout(dot_grid(sc, 0.3, 0.3, 13.05, 7.3, color=PAPER, alpha=0.16), L_DIV)
D.move_to_layout(pen(sc, seg_pts(ML, 1.78, CR, 1.78, seed=5, amp=0.006), LINE, 1.1), L_BODY)
D.move_to_layout(pen(sc, seg_pts(ML, 1.78, CR, 1.78, seed=5, amp=0.006), INK_LL, 1.1), L_DARK)
for nm, ft, c in ((L_BODY, FOOT, MUT), (L_BLANK, FOOT, MUT), (L_DARK, FOOT_D, MUT_L)):
    D.move_to_layout(text(sc, ML, 7.04, 6, 0.2, P(ft), wrap=False, check=False), nm)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, 6.95, 0.6, 0.32, S(PEN, 17, c)), nm)
D.move_to_layout(text(sc, ML, 0.5, 6, 0.22, P([("MITGRIM LAB", S("monob", 8.5, INK, spc=1.6)),
                                                ("    밑그림랩 · WORKSHOP PLAYBOOK", S("mono", 8.5, MUT, spc=1.0))]),
                      wrap=False, check=False), L_COVER)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def kicker(s, num, ko, en, dark=False, x=ML, y=0.38):
    runs = [(num, S("monob", 8, CORAL, spc=1.0)), ("   " + ko, S("semi", 8.5, PAPER if dark else INK)),
            ("   " + en, S("mono", 7.5, MUT_L if dark else MUT, spc=1.8))]
    text(s, x, y, 8, 0.22, P(runs), wrap=False, check=False)


def source(s, src, dark=False, w=9.4):
    c = MUT_L if dark else MUT
    paras = []
    for ln in src.split("\n"):
        if ":" in ln[:4]:
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", S("semi", 7.5, c)), (v, S("reg", 7.5, c))], ls=1.2))
        else:
            paras.append(P(ln, S("reg", 7.5, c), ls=1.2))
    text(s, ML, 6.6, w, 0.36, paras)


def body(title, kick, notes, src=None, dark=False, hlp=None):
    s = D.slide(L_DARK if dark else L_BODY, notes)
    st = T_TITLE_D if dark else T_TITLE
    fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.12))
    _check_fit(P(title, st, ls=1.12), 11.0, 0.98, label="title")
    kicker(s, *kick, dark=dark)
    if src:
        source(s, src, dark)
    if hlp:
        title_hl(s, title, hlp, st)
    return s


def kill_ph(s):
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)


def place(ph, x, y, w, h):
    ph.left, ph.top, ph.width, ph.height = E(x), E(y), E(w), E(h)


K1 = ("01", "들여다보기", "RESEARCH")
K2 = ("02", "같이 그리기", "WORKSHOP")
K3 = ("03", "만들어 보기", "PILOT")
K4 = ("04", "다음 걸음", "NEXT")

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[레이아웃 01 표지 · 스케치] 제목·부제는 플레이스홀더입니다. 오른쪽 거대 숫자 '90'은 텍스트 상자이고, 코랄 동그라미(시그니처)와 머스터드 형광펜 띠는 자유형 도형입니다. 숫자를 바꾸면 동그라미를 숫자 둘레로 다시 맞추고, 손글씨 주석과 화살표도 함께 옮기세요.")
fill_tf(s.shapes.title.text_frame, P("첫 90일을\n다시 그리다", T_COVER, ls=1.05))
fill_tf(s.placeholders[1].text_frame, P("하루온 온보딩 공동설계 워크숍 플레이북\n리서치 공유 · 2일 워크숍 · 파일럿 결과", S("reg", 13, MUT), ls=1.4))
hl_line(s, ML, 2.0, "", "다시 그리다", T_COVER, ls=1.05, line_no=1, alpha=0.6, seed=11, pad=0.06)
lab(s, ML, 1.62, 5, "WORKSHOP PLAYBOOK  ·  2027.01", S("mono", 8.5, CORAL, spc=1.8))
G90 = S("black", 430, INK, spc=-12)
gx, gt = 5.5, 2.5
hl(s, 5.15, 5.3, 8.3, 0.95, MUST, 0.55, seed=4)
big(s, gx, gt, [("90", G90)], 430)
g90w = tw("90", G90)
loop(s, gx + g90w / 2 + 0.05, gt + 2.15, g90w / 2 + 0.42, 2.62, seed=7, w=0.085, tilt=-6, turns=1.12)
note(s, 6.35, 1.0, "입사 2주 전부터 아흔 번째 날까지", 24, CORAL, rot=-2)
carrow(s, (9.75, 1.55), (10.3, 2.0), k=-0.25, color=CORAL, lw=1.5)
for i, (k, v) in enumerate([("PREPARED BY", "밑그림랩 퍼실리테이션팀"), ("FOR", "하루온 피플팀"),
                            ("SHARED", "2027.01.15 (금) 공유회"), ("DOC", "MG-HR-2701 · v1.2")]):
    x, y = ML + (i % 2) * 2.45, 5.55 + (i // 2) * 0.55
    lab(s, x, y, 2.3, k, S("mono", 7, MUT, spc=1.4))
    lab(s, x, y + 0.18, 2.35, v, S("reg", 10, INK))
pen(s, seg_pts(ML, 5.4, 5.1, 5.4, seed=21, amp=0.006), INK, 1.0)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 정거장 지도
# ════════════════════════════════════════════════════════════════════
s = body("이 플레이북은 네 정거장을 지나며 읽는다", ("00", "목차", "CONTENTS"),
         notes="[레이아웃 02 본문 · 노트 — 정거장 목차] 점선 경로는 자유형 도형 하나, 정거장 표시는 손그림 원입니다. 정거장 위아래 텍스트(번호·섹션명·설명·쪽)를 실제 덱에 맞게 고치고, 섹션 수가 바뀌면 경로 점(STOPS)을 다시 잡으세요. 오른쪽 아래 손글씨 메모는 바쁜 독자를 위한 지름길입니다.")
STOPS = [(1.9, 4.55), (4.9, 3.95), (8.0, 4.55), (11.1, 3.95)]
route = crspline([(0.55, 4.0)] + STOPS + [(12.45, 4.35)], per=18)
pen(s, route[:-3], INK, 1.6, dash="dash")
arrow(s, route[-6:], INK, 1.6, head=0.14)
secs = [("01", "들여다보기", "인터뷰 24명·설문 312명으로 본\n입사 첫 90일의 감정 곡선", "p.4–9"),
        ("02", "같이 그리기", "36명이 이틀 동안 그린 아이디어 146개와\n살아남은 세 가지", "p.10–15"),
        ("03", "만들어 보기", "세 가지 실험을 붙인 2분기 입사자 42명,\n90일 퇴사율의 변화", "p.16–19"),
        ("04", "다음 걸음", "2027년 전사 확대 로드맵과\n함께할 사람들", "p.20–21")]
for i, ((sx, sy), (n, t, d, p)) in enumerate(zip(STOPS, secs)):
    ring(s, sx, sy, 0.13, seed=30 + i, color=INK, lw=1.75, fill=CORAL if i == 0 else PAPER_L)
    up = i % 2 == 1
    bx = sx - 0.35
    by = 1.98 if up else 4.88
    lab(s, bx, by, 2.0, n, S("light", 36, CORAL if i == 0 else INK, spc=-1))
    lab(s, bx, by + 0.6, 3.0, t, S("xbold", 19, INK, spc=-0.4))
    text(s, bx, by + 0.98, min(3.0, CR - bx), 0.42, P(d, S("reg", 10, MUT), ls=1.3))
    note(s, bx, by + 1.42, p, 18, CORAL)
nx_, ny_, nw_, nh_ = note(s, 10.45, 5.05, "시간이 없다면\n5쪽과 18쪽만", 22, INK, rot=-3)
hl(s, 10.45, 5.05 + 0.42, tw("5쪽과 18쪽만", S(PEN, 22, INK)) + 0.1, 0.2, MUST, 0.55, seed=8)

# ════════════════════════════════════════════════════════════════════
# 03 한 줄 요약 (칠판)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[레이아웃 05 칠판 · 본문 — 한 줄 요약] 제목 플레이스홀더를 키워 결론 한 문장(60pt, 2줄)으로 씁니다. 점선 상자는 '빈칸'이라는 단어를 감싸는 자유형 도형이라 문장을 바꾸면 위치를 다시 맞추세요. 아래 근거 한 줄과 출처는 반드시 남깁니다.")
kicker(s, "00", "한 줄 요약", "TL;DR", dark=True)
ST3 = S("bold", 60, PAPER, spc=-2.0)
place(s.shapes.title, 0.9, 2.05, 11.2, 2.45)
fill_tf(s.shapes.title.text_frame, P("문제는 사람이 아니라\n첫 주의 빈칸이었다.", ST3, ls=1.18))
_check_fit(P("문제는 사람이 아니라\n첫 주의 빈칸이었다.", ST3, ls=1.18), 11.2, 2.45, label="statement")
b2 = 2.05 + (0.955 * 1.18 * 60 + 1.193 * 1.18 * 60) / 72
bx0 = 0.9 + tw("첫 주의 ", ST3)
sbox(s, bx0 - 0.13, b2 - 0.84, tw("빈칸", ST3) + 0.26, 1.05, seed=12, rot=-1.2, line=MUST, lw=2.25, dash="dash")
note(s, 0.9 + tw("문제는 사람이 아니라", ST3) + 0.35, 2.45, "← 이 덱의 결론은\n    이 한 줄", 24, MUST, rot=-3)
text(s, 0.9, 4.85, 7.6, 0.75, P("90일 안에 떠난 40명 중 31명(78%)이 퇴사 면담에서 ‘첫 주에 맡은 일이 없었다’고 말했다. 사람을 더 뽑는 문제가 아니라, 첫 주를 설계하는 문제다.",
                                S("reg", 13, MUT_L), ls=1.5))
source(s, "출처: 하루온 퇴사자 면담 기록(2025년 90일 내 퇴사자 40명), 밑그림랩 분석", dark=True)

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════


def divider(num, en, title, statement, pages, bgc, numc, txtc, subc, loopc, side, notes, seed):
    s = D.slide(L_DIV, notes)
    if bgc != INK:
        bg(s, bgc)
    size = 420
    gst = S("black", size, numc, spc=-10)
    nw = tw(num, gst)
    gt = 2.55
    if side == "l":
        nx, tx, tw_ = 7.0 - nw, 7.55, 5.1        # 넓은 번호는 왼쪽 화면 밖으로 잘려 나간다
    else:
        nx, tx, tw_ = W - nw + 0.45, ML, 4.6      # 오른쪽으로 잘려 나간다
    big(s, nx, gt, [(num, gst)], size)
    loop(s, nx + nw / 2, gt + 2.1, nw / 2 + 0.38, 2.55, seed=seed, color=loopc, w=0.08, tilt=-7 if side == "l" else 6)
    lab(s, tx, 2.5, 5, f"SECTION {num}  ·  {en}", S("mono", 8.5, subc, spc=2.0))
    t, b = s.shapes.title, s.placeholders[1]
    place(t, tx, 2.85, tw_, 0.95)
    place(b, tx, 3.95, tw_, 1.12)
    fill_tf(t.text_frame, P(title, S("black", 54, txtc, spc=-2.0), ls=1.0))
    fill_tf(b.text_frame, P(statement, S("reg", 14, txtc), ls=1.45))
    _check_fit(P(statement, S("reg", 14, txtc), ls=1.45), tw_, 1.12, label="div-statement")
    y = 5.25
    pen(s, seg_pts(tx, y, tx + tw_, y, seed=seed + 2, amp=0.005), txtc, 1.0, alpha=0.6)
    for k, (pg, pt) in enumerate(pages):
        yy = y + 0.07 + k * 0.29
        lab(s, tx, yy, 0.5, pg, S("monob", 8.5, txtc))
        lab(s, tx + 0.55, yy - 0.02, 4.5, pt, S("med", 10.5, txtc))
    return s


divider("01", "RESEARCH", "들여다보기", "인터뷰 24명, 설문 312명, 퇴사자 면담 40건으로 입사 첫 90일의 감정 곡선을 그렸다.",
        [("05", "다섯 명 중 한 명"), ("06", "가장 막막했던 순간"), ("07", "입사자의 목소리"), ("08", "첫 90일 감정 곡선"), ("09", "세 개의 빈칸")],
        CORAL, INK, INK, INK, PAPER, "l", seed=41,
        notes="[레이아웃 03 간지 · 색면 — 코랄] 배경은 슬라이드 단위 코랄 단색, 거대 번호(420pt)는 텍스트 상자, 크림색 동그라미는 시그니처 자유형입니다. 섹션 제목·설명은 플레이스홀더, 아래 목록은 이 섹션의 쪽 번호와 제목이니 실제 덱에 맞게 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 + 탤리
# ════════════════════════════════════════════════════════════════════
s = body("입사자 다섯 명 중 한 명이 아흔 번째 날을 보지 못하고 떠났다", K1,
         notes="[레이아웃 02 본문 · 노트 — 큰 숫자 + 탤리] 왼쪽 300pt 숫자는 핵심 비율 하나, 오른쪽 탤리는 한 획 = 한 사람입니다. 잉크 획과 코랄 획은 각각 자유형 도형 하나로 묶여 있어 색을 한 번에 바꿀 수 있습니다. 인원이 바뀌면 build.py의 탤리 수(220·40)를 고쳐 다시 생성하세요.",
         src="주: 90일 내 퇴사율 = 입사 후 90일 안에 퇴사한 인원 ÷ 입사 인원. 2025년 1~12월 입사자 220명 기준\n출처: 하루온 피플팀 인사 DB(2026.01 추출), 밑그림랩 분석",
         hlp="다섯 명 중 한 명")
BIG = S("black", 280, INK, spc=-8)
big(s, 0.45, 2.4, [("18", BIG), ("%", S("black", 100, INK, spc=-2))], 280)
lab(s, ML, 5.45, 5.4, "2025년 입사자 220명 중 40명 · 18.2%", S("semi", 12, INK))
text(s, ML, 5.78, 5.2, 0.5, P("같은 해 분기별로는 16.0% → 18.0% → 19.6% → 18.9%. 한 번도 15% 아래로 내려오지 않았다.", S("reg", 9.5, MUT), ls=1.35))
# 탤리 44묶음 = 220획, 코랄 40획
ink_p, cor_p = [], []
rr = random.Random(5)
inkslash = {7, 19, 30, 42}
TX0, TY0, GW, GH = 6.55, 2.3, 0.56, 0.86
for g in range(44):
    col, row = g % 11, g // 11
    x0, y0 = TX0 + col * GW, TY0 + row * GH
    for k in range(4):
        xx = x0 + 0.04 + k * 0.085 + rr.uniform(-0.012, 0.012)
        ink_p.append(seg_pts(xx, y0 + rr.uniform(0, 0.03), xx + rr.uniform(-0.02, 0.02), y0 + 0.52 + rr.uniform(-0.03, 0.02),
                             seed=g * 10 + k, amp=0.006, step=0.08))
    sl = seg_pts(x0 - 0.02, y0 + 0.42 + rr.uniform(-0.03, 0.03), x0 + 0.38, y0 + 0.08 + rr.uniform(-0.03, 0.03),
                 seed=g * 10 + 9, amp=0.006, step=0.08)
    (ink_p if g in inkslash else cor_p).append(sl)
multipath(s, ink_p, INK, 1.5)
multipath(s, cor_p, CORAL, 2.0)
note(s, 6.5, 5.78, "한 획 = 입사자 1명.  빨간 획 = 90일 안에 떠난 사람 (220획 중 40획)", 18, MUT)
carrow(s, (11.75, 2.05), (12.36, 2.34), k=-0.3, color=CORAL, lw=1.25, head=0.09)
note(s, 9.4, 1.88, "이 사선 하나가 한 사람", 17, CORAL)

# ════════════════════════════════════════════════════════════════════
# 06 히어로 막대 차트
# ════════════════════════════════════════════════════════════════════
s = body("가장 막막한 순간은 ‘내 일이 뭔지 모를 때’였다 — 입사자 61%가 꼽았다", K1,
         notes="[레이아웃 02 본문 · 노트 — 히어로 막대 차트] 네이티브 막대 차트(우클릭 > 데이터 편집)이고 막대는 사선 패턴 채움입니다. 강조 막대 1개만 코랄, 나머지는 잉크 해칭. 흔들리는 기준선·중괄호·손글씨 주석은 도형이라 값을 바꾸면 위치를 함께 옮기세요.",
         src="주: 복수 응답, 상위 6개 항목. 2024~2026년 입사자 대상 ‘입사 첫 90일 중 가장 막막했던 순간’\n출처: 하루온 입사 경험 설문(2026.01.12–01.23, n=312), 밑그림랩")
cats = ["내 일이 뭔지\n모를 때", "물어볼 사람이\n없을 때", "도구·계정\n세팅이 늦을 때", "회의 용어를\n못 알아들을 때", "첫 피드백이\n늦을 때", "점심·관계가\n어색할 때"]
vals = [61, 54, 38, 33, 29, 22]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("응답 비율", vals, number_format='0"%"')
CX, CY, CWd, CH = ML, 1.98, CW, 4.5
PL = (0.0, 0.17, 1.0, 0.63)
VMAX = 72
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 10.5, INK, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 10.5)
pl = ch.plots[0]
pl.gap_width = 70
ser = pl.series[0]
patt(ser.format, INK, line=INK, lw=1.25)
patt(ser.points[0].format, CORAL, line=INK, lw=1.25)
series_labels(ser, 26, INK, '0"%"', XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
pen_labels(ch)
cc, bw_, vy, (PX, PY, PW, PHh) = bar_geom(CX, CY, CWd, CH, PL, 6, 70, VMAX)
pen(s, seg_pts(PX - 0.1, vy(0), PX + PW + 0.1, vy(0), seed=61, amp=0.012, over1=0.05), INK, 2.0)
yb = vy(61) - 0.78
brace = seg_pts(cc(0) - bw_ / 2, yb, cc(1) + bw_ / 2, yb, seed=62, amp=0.006)
pen(s, [(cc(0) - bw_ / 2, yb + 0.12)] + brace + [(cc(1) + bw_ / 2, yb + 0.12)], INK, 1.25)
note(s, cc(0) - 0.2, yb - 0.45, "1·2위를 합치면 → 첫 주의 빈칸", 21, CORAL)
loop(s, cc(0), vy(61) - 0.22, 0.62, 0.34, seed=63, w=0.045, tilt=-4)
note(s, cc(3) - 0.35, vy(54) - 0.25, "도구 문제는 IT팀이\n그 주에 바로 고쳤다", 18, MUT, rot=-2)
carrow(s, (cc(3) - 0.42, vy(54) + 0.1), (cc(2) + 0.25, vy(38) - 0.42), k=0.25, color=MUT, lw=1.25, head=0.09)
lab(s, CR - 3.0, CY + 0.02, 3.0, "복수 응답 · n=312", S("mono", 8, MUT, spc=1.2), a="r")

# ════════════════════════════════════════════════════════════════════
# 07 인용 (칠판)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[레이아웃 05 칠판 · 본문 — 인터뷰 인용] 제목 플레이스홀더를 인용문(40pt, 2줄)으로 씁니다. 거대 따옴표는 텍스트, 머스터드 밑줄은 마커 획 도형입니다. 아래 보조 인용 2개는 발언자 이력(입사 형태·근속·부서)을 꼭 붙이고, 오른쪽 메모지는 퍼실리테이터의 한 줄 관찰입니다.")
kicker(s, "01", "들여다보기", "RESEARCH · VOICES", dark=True)
big(s, 0.72, 2.3, [("“", S("black", 160, CORAL))], 160)
QS = S("semi", 40, PAPER, spc=-1.2)
place(s.shapes.title, 1.95, 2.25, 9.6, 2.0)
fill_tf(s.shapes.title.text_frame, P("첫 주에 노트북은 받았는데,\n할 일은 못 받았어요.", QS, ls=1.3))
_check_fit(P("첫 주에 노트북은 받았는데,\n할 일은 못 받았어요.", QS, ls=1.3), 9.6, 2.0, label="quote")
qb2 = 2.25 + (0.955 * 1.3 * 40 + 1.193 * 1.3 * 40) / 72
uline(s, 1.95, 1.95 + tw("할 일은 못 받았어요.", QS), qb2 + 0.13, seed=71, color=MUST, w=0.05)
lab(s, 1.95, 4.32, 8, "— 경력 입사 2개월 차  ·  영업기획팀  ·  인터뷰 #17", S("mono", 9, MUT_L, spc=0.6))
pen(s, seg_pts(1.95, 5.0, 11.6, 5.0, seed=72, amp=0.005), INK_LL, 1.0)
for i, (q, who) in enumerate([("“물어보면 민폐일 것 같아서, 그냥 혼자 검색했어요.”", "신입 3주 차  ·  제품개발팀  ·  #04"),
                              ("“3주 차가 돼서야 제 KPI가 뭔지 알았어요.”", "신입 2개월 차  ·  마케팅팀  ·  #11")]):
    x = 1.95 + i * 4.95
    text(s, x, 5.2, 4.6, 0.62, P(q, S("med", 13, PAPER), ls=1.35))
    lab(s, x, 5.88, 4.6, who, S("mono", 8, MUT_L, spc=0.6))
sbox(s, 10.35, 1.0, 2.15, 1.18, seed=73, rot=4, fill=MUST_LL, line=None)
text(s, 10.45, 1.12, 1.95, 0.95, P("24명 중 15명이\n같은 이야기를 했다", S(PEN, 21, INK), ls=0.95, a="c"), anchor="m", check=False, rot=4)
source(s, "출처: 밑그림랩 입사자 인터뷰(2026.01–02, n=24). 발언은 참가자 동의를 받아 익명으로 싣는다", dark=True)

# ════════════════════════════════════════════════════════════════════
# 08 여정 지도 (감정 곡선)
# ════════════════════════════════════════════════════════════════════
s = body("감정 곡선은 둘째 주에 바닥을 친다 — 할 일도, 물어볼 사람도 없는 구간", K1,
         notes="[레이아웃 02 본문 · 노트 — 감정 곡선 여정 지도] 단계 8칸 × 행 4개(감정·한 일·막힌 지점·기회). 곡선은 단계별 점수를 잇는 자유형이고, 0 아래 구간은 코랄 해칭입니다. 점수를 바꾸면 build.py의 SCORE를 고쳐 다시 생성하거나 점과 곡선을 손으로 옮기세요. 기회 행의 형광펜은 파일럿으로 이어진 아이디어 3개입니다.",
         src="주: 감정 점수는 인터뷰 참가자가 단계마다 매긴 −3~+3 점수의 평균\n출처: 밑그림랩 입사자 인터뷰(2026.01–02, n=24)", hlp="둘째 주에 바닥")
STG = [("D−14", "합격 통보"), ("D−7", "입사 안내"), ("D-DAY", "첫날"), ("W1", "첫 주"), ("W2–4", "2~4주 차"),
       ("D+30", "한 달"), ("D+60", "두 달"), ("D+90", "석 달")]
SCORE = [2.4, 0.6, 1.2, -1.8, -2.3, -0.4, 0.8, 1.5]
DOING = ["계약서 서명, 축하 전화", "안내 메일 1통이 전부", "노트북 수령, 회사 소개", "계정 신청 대기, 위키 읽기",
         "혼자 문서 읽기, 회의 참관", "첫 1:1 면담", "첫 프로젝트 투입", "수습 평가 면담"]
PAIN = ["연락이 끊긴다", "무엇을 준비할지 모른다", "—", "맡은 일이 없다", "물어볼 사람이 없다", "피드백이 늦다", "팀 용어가 장벽", "평가 기준이 흐릿"]
OPP = [("팀 소개 편지", False), ("첫 주 일정 미리 공유", False), ("버디와 첫 점심", False), ("첫 주 작업 하나", True),
       ("버디 매일 10분", True), ("30일 체크인", True), ("팀 용어 사전", False), ("90일 회고", False)]
JX0, JX1 = 1.9, CR
JCW = (JX1 - JX0) / 8
jx = lambda i: JX0 + JCW * (i + 0.5)
Z0, UNIT = 3.42, 0.25
jy = lambda v: Z0 - v * UNIT
for i, (t, nm) in enumerate(STG):
    lab(s, JX0 + JCW * i + 0.06, 1.95, JCW, t, S("monob", 8, CORAL if i in (3, 4) else MUT, spc=1.0))
    lab(s, JX0 + JCW * i + 0.06, 2.13, JCW, nm, S("semi", 11, INK))
for k, (en, ko, y) in enumerate([("FEELING", "감정", 2.62), ("DOING", "한 일", 4.62), ("PAIN", "막힌 지점", 5.18), ("CHANCE", "기회", 5.82)]):
    lab(s, ML, y, 1.3, en, S("mono", 7, MUT, spc=1.4))
    lab(s, ML, y + 0.16, 1.3, ko, S("semi", 10.5, INK))
    if k:
        pen(s, seg_pts(ML, y - 0.08, CR, y - 0.08, seed=80 + k, amp=0.004), LINE, 0.9)
for v, lb in ((3, "+3"), (0, "0"), (-3, "−3")):
    lab(s, 1.45, jy(v) - 0.1, 0.4, lb, S("mono", 7, MUT), a="r")
pen(s, seg_pts(JX0, Z0, JX1, Z0, seed=84, amp=0.003), MUT, 0.9, dash="dash")
pts = [(jx(i), jy(v)) for i, v in enumerate(SCORE)]
curve = crspline(pts, per=16)
# 0 아래 구간 해칭
neg, inside = [], False
for k in range(len(curve) - 1):
    (ax, ay), (bx, by) = curve[k], curve[k + 1]
    if (ay - Z0) * (by - Z0) < 0:
        xc = ax + (Z0 - ay) * (bx - ax) / (by - ay)
        neg.append((xc, Z0))
        inside = not inside
        if not inside:
            break
    if inside:
        neg.append((bx, by))
hatch(s, neg, gap=0.06, ang=58, color=CORAL, lw=0.9, seed=85)
pen(s, curve, INK, 2.5)
for i, (x, y) in enumerate(pts):
    ring(s, x, y, 0.065, seed=90 + i, color=INK, lw=1.25, fill=PAPER_L)
    sv = f"{SCORE[i]:+.1f}".replace("-", "−")
    lab(s, x - 0.5, y - (0.36 if SCORE[i] >= 0 else -0.08), 1.0, sv, S(PEN, 17, CORAL if SCORE[i] < 0 else INK), a="c")
loop(s, jx(4), jy(-2.3) + 0.18, 0.55, 0.35, seed=93, w=0.045, tilt=-6)
bubble(s, jx(5) + 0.3, 3.86, 3.0, 0.48, (jx(4) + 0.52, jy(-2.3) + 0.12), seed=94, side="l", at=0.35)
lab(s, jx(5) + 0.43, 3.92, 2.85, "바닥: 할 일도, 물어볼 사람도 없다", S(PEN, 17, INK))
for i in range(8):
    x = JX0 + JCW * i + 0.06
    text(s, x, 4.6, JCW - 0.12, 0.5, P(DOING[i], S("reg", 9, INK), ls=1.25))
    text(s, x, 5.16, JCW - 0.12, 0.5, P(PAIN[i], S("semi" if i in (3, 4) else "reg", 9, CORAL_D if i in (3, 4, 5) else INK), ls=1.25))
    o, on = OPP[i]
    ost = S("semi" if on else "reg", 9.5, INK)
    if on:
        hl(s, x - 0.03, 5.84 + 0.06, tw(o, ost) + 0.06, 0.15, MUST, 0.6, seed=95 + i)
    text(s, x, 5.8, JCW - 0.12, 0.5, P(o, ost, ls=1.25))
note(s, jx(3) - 0.62, 6.17, "↑ 워크숍 이후 파일럿이 된 세 가지", 15, MUST_D)

# ════════════════════════════════════════════════════════════════════
# 09 친화도 — 세 개의 빈칸
# ════════════════════════════════════════════════════════════════════
s = body("포스트잇 412장을 묶자 세 개의 빈칸이 남았다 — 할 일, 사람, 피드백", K1,
         notes="[레이아웃 02 본문 · 노트 — 친화도 군집] 메모지는 채움 도형 + 회전 텍스트 상자입니다. 군집마다 메모지 3~5장, 가장 큰 군집만 코랄 시그니처 동그라미로 감싸고 나머지는 잉크 펜 원으로 감쌉니다. 메모지 문장은 실제 발언을 20자 안쪽으로 줄여 쓰세요.",
         src="주: 포스트잇 412장 = 할 일 168 + 사람 139 + 피드백 105. 인터뷰 24명·퇴사자 면담 40건의 발언 단위\n출처: 밑그림랩 친화도 분석 세션(2026.02.10)", hlp="세 개의 빈칸")
CL = [
    ("할 일의 빈칸", "168", MUST_LL, (3.07, 3.63, 2.35, 1.5), CORAL, True,
     [(0.95, 2.55, -3, "첫 주 내내 위키만 읽었다"), (2.45, 2.42, 2, "내 KPI를 3주 차에 알았다"), (3.85, 2.6, -2, "무슨 회의에 들어가야 할지 몰랐다"),
      (1.6, 3.78, 3, "작은 일이라도 맡고 싶었다"), (3.1, 3.84, -1.5, "기대치를 아무도 말해 주지 않았다")],
     "무엇을 해야 하는지 아무도 말해 주지 않는다"),
    ("사람의 빈칸", "139", CORAL_LL, (7.4, 3.65, 1.86, 1.5), INK, False,
     [(5.75, 2.5, 2.5, "팀장님이 첫 주에 출장 중이었다"), (7.25, 2.62, -2, "물어보면 민폐 같았다"),
      (6.2, 3.8, -3, "점심을 혼자 먹었다"), (7.7, 3.74, 2, "누가 무슨 일을 하는지 몰랐다")],
     "질문할 사람이 있어도 물어보지 못한다"),
    ("피드백의 빈칸", "105", PAPER_L, (11.03, 3.63, 1.62, 1.5), INK, False,
     [(9.6, 2.58, -2, "첫 피드백이 5주 차였다"), (11.1, 2.45, 3, "잘하고 있는지 모르겠다"), (10.3, 3.8, -1, "수습 평가 기준을 몰랐다")],
     "잘하고 있는지 90일 동안 모른다"),
]
for ci, (name, cnt, colr, (lx, ly, lrx, lry), lc, sig, notes_, insight) in enumerate(CL):
    for k, (x, y, rot, t) in enumerate(notes_):
        sbox(s, x, y, 1.35, 1.0, seed=100 + ci * 10 + k, rot=rot, fill=colr, line=LINE if colr == PAPER_L else None, lw=0.75)
        text(s, x + 0.1, y + 0.12, 1.15, 0.76, P(t, S("med", 9.5, INK), ls=1.28), rot=rot)
    if sig:
        loop(s, lx, ly, lrx, lry, seed=120 + ci, w=0.06, tilt=-2, p=4)
    else:
        ring(s, lx, ly, lrx, seed=120 + ci, color=INK, lw=1.25, ry=lry, p=4)
    x0 = lx - lrx + 0.15
    note(s, x0, 5.18, name, 26, CORAL if sig else INK)
    nmw = tw(name, S(PEN, 26, INK))
    big(s, x0 + nmw + 0.22, 5.22, [(cnt, S("black", 24, INK, spc=-0.5)), (" 장", S("med", 10, MUT))], 24)
    text(s, x0, 5.82, min(3.7, CR - x0), 0.4, P(insight, S("reg", 10.5, INK), ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 10 간지 02 (머스터드)
# ════════════════════════════════════════════════════════════════════
divider("02", "WORKSHOP", "같이 그리기", "입사자·팀장·인사·IT 36명이 이틀 동안 같은 벽 앞에 섰다. 아이디어 146개 중 세 개가 남았다.",
        [("11", "두 번 넓히고 두 번 좁히기"), ("12", "이틀 12시간 시간표"), ("13", "시간을 쓴 곳"), ("14", "146개에서 3개로"), ("15", "먼저 할 세 가지")],
        MUST, INK, INK, INK, INK, "r", seed=43,
        notes="[레이아웃 03 간지 · 색면 — 머스터드] 번호를 오른쪽에 두고 텍스트를 왼쪽으로 옮긴 변주입니다(플레이스홀더 위치만 바꿈). 머스터드 바탕에서는 글자와 동그라미를 잉크로 씁니다. 섹션 번호·제목·설명·쪽 목록을 바꾸세요.")

# ════════════════════════════════════════════════════════════════════
# 11 더블 다이아몬드
# ════════════════════════════════════════════════════════════════════
s = body("두 번 넓히고 두 번 좁혔다 — 24명의 이야기가 세 개의 실험이 되기까지", K2,
         notes="[레이아웃 02 본문 · 노트 — 더블 다이아몬드 프로세스] 다이아몬드 두 개는 손그림 외곽선, 현재 섹션 단계(전개)만 코랄 해칭입니다. 각 절반의 큰 숫자는 그 단계의 산출물 수, 아래 설명은 한 일과 기간. 다른 단계를 강조하려면 해칭 도형을 그 절반 삼각형으로 옮기세요.",
         src="출처: 밑그림랩 프로젝트 기록(2026.01–12)")
DY, DH = 4.0, 1.3
L0, M0, R0 = 0.9, 6.65, 12.4
d1 = [(L0, DY), ((L0 + M0) / 2, DY - DH), (M0, DY), ((L0 + M0) / 2, DY + DH)]
d2 = [(M0, DY), ((M0 + R0) / 2, DY - DH), (R0, DY), ((M0 + R0) / 2, DY + DH)]
hatch(s, [(M0, DY), d2[1], d2[3]], gap=0.075, ang=58, color=CORAL, lw=0.9, seed=111, alpha=0.75)
sk_outline(s, d1, seed=112, color=INK, lw=1.75)
sk_outline(s, d2, seed=113, color=INK, lw=1.75)
pen(s, seg_pts(d1[1][0], d1[1][1] + 0.1, d1[3][0], d1[3][1] - 0.1, seed=114, amp=0.004), MUT, 0.9, dash="dash")
pen(s, seg_pts(d2[1][0], d2[1][1] + 0.1, d2[3][0], d2[3][1] - 0.1, seed=115, amp=0.004), MUT, 0.9, dash="dash")
PH = [("발견", "DISCOVER", "24", "명", "입사자 인터뷰 24명, 설문 312명, 퇴사자 면담 40건. 2026년 1~2월"),
      ("정의", "DEFINE", "412", "장", "포스트잇 412장을 묶어 ‘첫 주의 빈칸’ 셋(할 일·사람·피드백)으로 정의"),
      ("전개", "DEVELOP", "146", "개", "2일 워크숍, 36명이 아이디어 146개를 냈다. 2026년 3월 12~13일"),
      ("전달", "DELIVER", "3", "개", "파일럿 3개를 2분기 입사자 42명 전원에게 붙이고 90일을 추적")]
for i, (ko, en, n, u, d) in enumerate(PH):
    qx = L0 + (R0 - L0) * (2 * i + 1) / 8
    big(s, qx - 1.0, DY - 0.62, [(n, S("black", 34, INK, spc=-1)), (" " + u, S("med", 12, INK))], 34, a="c", w=2.0)
    lab(s, qx - 1.0, DY + 0.06, 2.0, ko, S("bold", 13, INK), a="c")
    lab(s, qx - 1.0, DY + 0.33, 2.0, en, S("mono", 7, MUT, spc=1.8), a="c")
    text(s, qx - 1.3, 5.55, 2.6, 0.75, P(d, S("reg", 9.5, MUT), a="c", ls=1.35))
for (vx, vy_), lb, dx, dy in (((L0, DY), "질문 하나", -0.3, 0.2), ((M0, DY), "빈칸 셋", -0.4, -0.7), ((R0, DY), "실험 셋", -0.35, 0.2)):
    ring(s, vx, vy_, 0.07, seed=int(vx * 10), color=INK, lw=1.5, fill=CORAL)
    note(s, vx + dx, vy_ + dy, lb, 19, CORAL)
note(s, 8.75, 1.95, "이 섹션은 여기", 20, CORAL, rot=-2)
carrow(s, (8.7, 2.3), (8.2, 3.05), k=0.25, color=CORAL, lw=1.4)

# ════════════════════════════════════════════════════════════════════
# 12 운영 시간표 (네이티브 표)
# ════════════════════════════════════════════════════════════════════
s = body("이틀 12시간을 ‘듣기 → 그리기 → 만들기’ 순서로 짰다", K2,
         notes="[레이아웃 02 본문 · 노트 — 운영 시간표] 네이티브 표입니다. 모드 열의 색 밑줄(듣기 잉크·그리기 머스터드·만들기 코랄)은 도형이라 행을 옮기면 함께 옮기세요. 행 높이 0.47in, 하는 일은 한 줄 안쪽으로 씁니다. 코랄 동그라미는 덱 전체에서 다시 인용되는 수치 한 곳에만 둡니다.",
         src="주: 점심 12:30–13:30 제외, 하루 6시간 × 2일 = 12시간. 참가 36명 = 입사 1년 이내 14 · 팀장 10 · 인사 6 · IT·총무 6\n출처: 밑그림랩 워크숍 운영안 v3")
ROWS = [("DAY 1", "3.12 목", "09:30–10:30", "체크인 · 리서치 공유", "감정 곡선을 같이 읽고, 가장 아팠던 구간에 스티커를 붙인다", "공감 지도 1장", "듣기"),
        ("", "", "10:30–12:30", "입사자 이야기 듣기", "입사 1년 이내 14명이 테이블마다 자기 첫 90일을 들려준다", "인용 카드 96장", "듣기"),
        ("", "", "13:30–15:30", "아이디어 발산", "판단 금지, 1인 4장 이상. 감정 곡선의 바닥 구간부터 채운다", "아이디어 146개", "그리기"),
        ("", "", "15:30–16:30", "군집과 이름 붙이기", "비슷한 아이디어끼리 묶고 군집마다 한 줄 이름을 붙인다", "군집 12개", "그리기"),
        ("DAY 2", "3.13 금", "09:30–11:30", "매트릭스로 좁히기", "효과 × 드는 품 위에 놓고 1인 스티커 3개로 투표한다", "후보 9개 · 108표", "그리기"),
        ("", "", "11:30–12:30", "스토리보드", "후보마다 입사자의 첫 주를 여섯 칸 만화로 그린다", "스토리보드 9장", "그리기"),
        ("", "", "13:30–15:30", "종이 시제품", "테이블마다 시제품을 만들고 입사자 역할로 직접 써 본다", "종이 시제품 9개", "만들기"),
        ("", "", "15:30–16:30", "시연 · 파일럿 결정", "‘다음 주 월요일에 시작할 수 있는가’로 마지막 세 개를 고른다", "파일럿 3개", "만들기")]
MODEC = {"듣기": (INK, INK), "그리기": (MUST_D, MUST), "만들기": (CORAL_D, CORAL)}
colw = [1.0, 1.25, 2.1, 4.48, 2.05, 1.25]
tb = Table(s, ML, 2.25, colw, [0.34] + [0.47] * 8)
for c, hd in enumerate(["일차", "시간", "활동", "하는 일", "산출물", "모드"]):
    tb.cell(0, c, P(hd, S("semi", 9, MUT)), anchor="b", mb=0.05)
for r, (dy, dt, tm, act, do, out, mode) in enumerate(ROWS, 1):
    if dy:
        tb.cell(r, 0, [P(dy, S("monob", 8.5, INK, spc=1.0)), P(dt, S("reg", 8.5, MUT))])
    else:
        tb.cell(r, 0, P("", S("reg", 9, INK)))
    tb.cell(r, 1, P(tm, S("mono", 9, INK)))
    tb.cell(r, 2, P(act, S("semi", 10.5, INK)))
    tb.cell(r, 3, P(do, S("reg", 9.5, INK), ls=1.2))
    tb.cell(r, 4, P(out, S("med", 10, INK)))
    tb.cell(r, 5, P(mode, S("semi", 10.5, MODEC[mode][0])))
    tb.hline(r, LINE, 0.5)
tb.hline(0, INK, 1.0)
tb.hline(4, INK, 1.0)
tb.finalize()
for r, row in enumerate(ROWS, 1):
    x, y, w_, h_ = tb.cell_xy(r, 5)
    uline(s, x + 0.06, x + 0.06 + tw(row[6], S("semi", 10.5, INK)), y + h_ * 0.74, seed=130 + r, color=MODEC[row[6]][1], w=0.03, rise=-0.01)
x, y, w_, h_ = tb.cell_xy(3, 4)
loop(s, x + 0.68, y + h_ / 2, 0.82, 0.26, seed=139, w=0.04, tilt=-3)
note(s, 8.95, 1.86, "점심 직후 두 시간이 제일 시끄러웠다", 18, CORAL, rot=-1)
carrow(s, (10.6, 2.18), (10.25, 3.38), k=-0.18, color=CORAL, lw=1.25, head=0.09)

# ════════════════════════════════════════════════════════════════════
# 13 도넛 (칠판)
# ════════════════════════════════════════════════════════════════════
s = body("12시간 중 절반을 그리는 데 썼다 — 판단은 마지막 세 시간에만 했다", K2, dark=True,
         notes="[레이아웃 05 칠판 · 본문 — 도넛 + 3행 해설] 네이티브 도넛 차트(조각 3개 이하, 사선 패턴 채움, 구멍 56%). 가운데 숫자와 바깥 비율은 텍스트 상자라 데이터를 바꾸면 함께 고치세요. 오른쪽 세 행의 견본 색은 도넛 조각 색과 같아야 합니다.",
         src="주: 시간 비중은 워크숍 운영 시간 12시간(점심 제외) 기준\n출처: 밑그림랩 워크숍 운영안 v3")
cd = CategoryChartData()
cd.categories = ["듣기", "그리기", "만들기"]
cd.add_series("시간", (3, 6, 3), number_format='0"h"')
DXc, DYc, DW, DHt = 0.75, 1.98, 5.2, 4.5
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DXc), E(DYc), E(DW), E(DHt), cd).chart
pd = 4.25
chart_base(ch, 10, PAPER, plot_layout=((DW - pd) / 2 / DW, (DHt - pd) / 2 / DHt, pd / DW, pd / DHt))
ser = ch.plots[0].series[0]
DCOL = [MUT_L, MUST, CORAL]
for i, c in enumerate(DCOL):
    patt(ser.points[i].format, c, bg_=INK, line=INK, lw=3)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
dn.find(qn("c:holeSize")).set("val", "56")
dn.find(qn("c:firstSliceAng")).set("val", "270")
chart_fonts(ch)
ccx, ccy, rr_ = DXc + DW / 2, DYc + DHt / 2, pd / 2
big(s, ccx - 1.2, ccy - 0.55, [("12", S("black", 64, PAPER, spc=-2)), ("시간", S("semi", 16, PAPER))], 64, a="c", w=2.4)
lab(s, ccx - 1.2, ccy + 0.38, 2.4, "워크숍 이틀", S("mono", 8, MUT_L, spc=1.6), a="c")
for ang, txt, c in ((315, "25%", MUT_L), (90, "50%", MUST), (225, "25%", CORAL)):
    a = math.radians(ang - 90)
    px_, py_ = ccx + (rr_ + 0.32) * math.cos(a), ccy + (rr_ + 0.32) * math.sin(a)
    note(s, px_ - 0.4, py_ - 0.25, txt, 26, c, a="c", w=0.8)
RX = 6.85
MODES = [("그리기", "6", MUST, "아이디어 발산 → 군집 → 매트릭스 → 스토리보드. 손이 먼저, 판단은 나중. 1인 4장 이상이 규칙이다."),
         ("듣기", "3", MUT_L, "입사 1년 이내 14명이 먼저 말하고 팀장은 마지막에 말한다. 받아 적기만 하고 반박하지 않는다."),
         ("만들기", "3", CORAL, "종이 시제품 9개를 입사자 역할로 써 보고, ‘다음 주 월요일’ 기준으로 세 개만 남긴다.")]
for k, (nm, hrs, c, desc) in enumerate(MODES):
    y = 2.1 + k * 1.45
    sq = sbox(s, RX, y + 0.12, 0.42, 0.42, seed=140 + k, rot=-3, line=c, lw=1.25, hc=c, hgap=0.06)
    lab(s, RX + 0.65, y + 0.02, 2, nm, S("bold", 18, PAPER, spc=-0.4))
    big(s, RX + 0.65, y + 0.5, [(hrs, S("black", 30, c, spc=-1)), (" 시간", S("med", 11, MUT_L))], 30)
    text(s, RX + 2.35, y + 0.08, 3.5, 1.0, P(desc, S("reg", 10.5, MUT_L), ls=1.45))
    if k < 2:
        pen(s, seg_pts(RX, y + 1.28, CR, y + 1.28, seed=145 + k, amp=0.004), INK_LL, 1.0)

# ════════════════════════════════════════════════════════════════════
# 14 퍼널
# ════════════════════════════════════════════════════════════════════
s = body("아이디어 146개를 이틀 만에 세 개로 좁혔다 — 기준은 ‘다음 주 월요일’", K2,
         notes="[레이아웃 02 본문 · 노트 — 손그림 퍼널] 사다리꼴 4단(흔들리는 외곽선 + 사선 해칭, 잉크 → 머스터드 → 코랄로 진행). 단 너비는 수량 비례가 아니라 단계 표시용입니다. 오른쪽 숫자·단계명·규칙을 바꾸고, 단을 늘리면 TB(경계 y)와 TWd(경계 너비) 목록에 한 칸씩 추가하세요.",
         src="출처: 워크숍 산출물 집계(2026.03.12–13, 참가 36명)")
TB = [2.15, 3.15, 4.15, 5.15, 6.15]
TWd = [6.0, 4.75, 3.55, 2.4, 1.35]
FX = 3.65
TIER = [("146", "개", "아이디어", "판단 금지, 1인 4장 이상. 감정 곡선의 바닥 구간(첫 주~4주 차)부터 채웠다", INK, 0.35, 0.09),
        ("12", "개", "군집", "비슷한 것끼리 묶어 이름을 붙였다. 가장 큰 군집은 ‘첫 주에 맡길 일’(31개)", INK, 0.6, 0.075),
        ("9", "개", "후보", "효과 × 드는 품 매트릭스에 놓고 스티커 108표로 투표했다", MUST, 0.9, 0.065),
        ("3", "개", "파일럿", "‘다음 주 월요일에 시작할 수 있는가’를 통과한 것만 남겼다", CORAL, 1.0, 0.05)]
for i, (n, u, nm, rule, c, al, gp) in enumerate(TIER):
    yt, yb_ = TB[i] + 0.05, TB[i + 1] - 0.05
    pts_ = [(FX - TWd[i] / 2, yt), (FX + TWd[i] / 2, yt), (FX + TWd[i + 1] / 2, yb_), (FX - TWd[i + 1] / 2, yb_)]
    hatch(s, pts_, gap=gp, ang=58, color=c, lw=1.0 if i == 3 else 0.85, seed=150 + i, alpha=al)
    sk_outline(s, pts_, seed=155 + i, color=INK, lw=1.5)
    yc = (yt + yb_) / 2
    xr = FX + (TWd[i] + TWd[i + 1]) / 4 + 0.15
    pen(s, seg_pts(xr, yc, 7.05, yc, seed=160 + i, amp=0.004), MUT, 0.9, dash="dash")
    big(s, 7.2, yc - 0.25, [(n, S("black", 36, CORAL if i == 3 else INK, spc=-1)), (" " + u, S("med", 12, MUT))], 36)
    lab(s, 8.75, yc - 0.33, 3.9, nm, S("bold", 13, INK))
    text(s, 8.75, yc - 0.06, 3.95, 0.48, P(rule, S("reg", 9.5, MUT), ls=1.3))
loop(s, 7.47, TB[3] + 0.47, 0.45, 0.4, seed=165, w=0.05, tilt=-8)
note(s, 0.75, 5.45, "살아남은 셋 →", 21, CORAL, rot=-3)

# ════════════════════════════════════════════════════════════════════
# 15 2×2 매트릭스
# ════════════════════════════════════════════════════════════════════
s = body("효과는 크고 품이 덜 드는 세 가지를 먼저 실험하기로 했다", K2,
         notes="[레이아웃 02 본문 · 노트 — 손그림 2×2 매트릭스] 십자 축은 흔들리는 펜 경로 + 화살촉, 사분면 채움 없음. 점 크기는 표 수에 비례(√), 먼저 할 사분면의 점만 코랄입니다. 오른쪽 표 수 목록은 PTS 데이터와 같아야 하고, 합계(108표)와 상위 3개 비율을 함께 고치세요.",
         src="주: 효과·품 위치는 참가자 합의 배치, 표 수는 1인 스티커 3개 × 36명 = 108표\n출처: 워크숍 산출물 집계(2026.03.13)", hlp="먼저 실험")
MX0, MX1, MY0, MY1 = 1.2, 8.2, 2.15, 6.25
mx = lambda e: MX0 + (MX1 - MX0) * e / 10
my = lambda i: MY1 - (MY1 - MY0) * i / 10
cxm, cym = (MX0 + MX1) / 2, (MY0 + MY1) / 2
arrow(s, seg_pts(MX0 - 0.1, cym, MX1 + 0.1, cym, seed=170, amp=0.008, over1=0.0), INK, 1.75, head=0.13)
arrow(s, seg_pts(cxm, MY1 + 0.08, cxm, MY0 - 0.12, seed=171, amp=0.008), INK, 1.75, head=0.13)
lab(s, MX1 - 1.6, cym + 0.08, 1.7, "품이 많이 든다", S(PEN, 16, MUT), a="r")
lab(s, MX0 - 0.05, cym + 0.08, 1.7, "품이 적게 든다", S(PEN, 16, MUT))
lab(s, cxm + 0.12, MY0 - 0.12, 1.6, "효과가 크다", S(PEN, 16, MUT))
lab(s, cxm + 0.12, MY1 - 0.3, 1.6, "효과가 작다", S(PEN, 16, MUT))
for t_, x, y, c in (("먼저 하기", MX0 + 0.05, MY0 - 0.05, CORAL), ("계획 세워 하기", MX1 - 1.75, MY0 - 0.05, INK),
                    ("틈날 때", MX0 + 0.05, MY1 - 0.62, INK), ("보류", MX1 - 0.75, MY1 - 0.62, INK)):
    note(s, x, y, t_, 22, c)
PTS = [("버디 매칭", 2.6, 8.7, 24, "r"), ("첫 주 작업 하나", 1.6, 7.4, 21, "l"), ("30일 체크인", 3.2, 6.6, 17, "b"),
       ("온보딩 포털", 8.1, 7.6, 13, "l"), ("90일 회고", 6.2, 5.9, 6, "r"), ("입사 전 웰컴 편지", 2.4, 4.1, 10, "r"),
       ("팀 용어 사전", 4.0, 3.2, 9, "l"), ("점심 룰렛", 1.4, 2.2, 5, "r"), ("임원 환영 영상", 7.4, 1.8, 3, "l")]
for k, (nm, e, im, v, side) in enumerate(PTS):
    x, y = mx(e), my(im)
    rad = 0.05 + 0.028 * math.sqrt(v)
    top3 = k < 3
    ring(s, x, y, rad, seed=175 + k, color=INK, lw=1.25, fill=CORAL if top3 else PAPER_L, falpha=0.85 if top3 else None)
    st = S("semi" if top3 else "reg", 10.5, INK)
    vt = S("mono", 8.5, CORAL_D if top3 else MUT)
    runs = [(nm, st), (f"  {v}표", vt)]
    wl = text_fit_w([P(runs)]) + 0.1
    if side == "r":
        text(s, x + rad + 0.08, y - 0.12, wl, 0.25, P(runs), wrap=False, check=False)
    elif side == "l":
        text(s, x - rad - 0.08 - wl, y - 0.12, wl, 0.25, P(runs, a="r"), wrap=False, check=False)
    else:
        text(s, x - wl / 2, y + rad + 0.04, wl, 0.25, P(runs, a="c"), wrap=False, check=False)
loop(s, 2.9, 3.12, 1.05, 0.78, seed=185, w=0.055, tilt=-10)
RXm = 9.0
lab(s, RXm, 1.98, 3.7, "VOTES  ·  스티커 108표", S("mono", 7.5, MUT, spc=1.6))
pen(s, seg_pts(RXm, 2.27, CR, 2.27, seed=186, amp=0.004), INK, 1.0)
order = sorted(PTS, key=lambda p: -p[3])
for k, (nm, e, im, v, side) in enumerate(order):
    y = 2.4 + k * 0.4
    top3 = k < 3
    lab(s, RXm, y, 0.35, f"{k + 1:02d}", S("mono", 8.5, CORAL if top3 else MUT))
    lab(s, RXm + 0.4, y - 0.02, 2.0, nm, S("semi" if top3 else "reg", 10.5, INK))
    bl = 1.05 * v / 24
    brush(s, seg_pts(RXm + 2.15, y + 0.12, RXm + 2.15 + bl, y + 0.12, seed=190 + k, amp=0.004), 0.07, 0.05,
          CORAL if top3 else LINE)
    lab(s, CR - 0.45, y, 0.45, f"{v}", S("mono", 9, INK), a="r")
yy = 2.4 + 9 * 0.4 + 0.02
pen(s, seg_pts(RXm, yy, CR, yy, seed=199, amp=0.004), LINE, 0.9)
tot = S("semi", 10.5, INK)
lab(s, RXm, yy + 0.08, 3.8, "상위 3개 = 62표 (57%)", tot)
hl(s, RXm - 0.03, yy + 0.08 + 0.06, tw("상위 3개 = 62표 (57%)", tot) + 0.06, 0.16, MUST, 0.55, seed=198)

# ════════════════════════════════════════════════════════════════════
# 16 간지 03 (칠판)
# ════════════════════════════════════════════════════════════════════
divider("03", "PILOT", "만들어 보기", "2026년 2분기 입사자 42명 전원에게 세 가지 실험을 붙였다. 90일 퇴사율은 18.8%에서 7.1%로 내려갔다.",
        [("17", "달라진 첫 주"), ("18", "90일 퇴사율의 변화"), ("19", "역할이 분명해졌다"), ("20", "2027년 전사 확대"), ("21", "같이 그릴 사람들")],
        INK, PAPER, PAPER, MUT_L, CORAL, "l", seed=47,
        notes="[레이아웃 03 간지 · 색면 — 칠판] 레이아웃 기본 배경(잉크)을 그대로 쓴 변주입니다. 거대 번호는 크림, 시그니처 동그라미는 코랄. 섹션 설명에는 그 섹션의 결론 수치를 한 개 넣어 독자가 미리 답을 알게 합니다.")

# ════════════════════════════════════════════════════════════════════
# 17 전후 비교
# ════════════════════════════════════════════════════════════════════
s = body("첫 주가 달라졌다 — 빈칸 세 개를 장치 하나씩으로 메웠다", K3,
         notes="[레이아웃 02 본문 · 노트 — 전후 비교] 왼쪽 '이전'은 흐린 펜 상자 + 엑스, 오른쪽 '파일럿'은 겹선 상자 + 코랄 체크 + 형광펜 장치명. 행은 할 일·사람·피드백 3개로 고정하고, 행마다 화살표가 하나씩 있습니다. 장치명은 짧은 명사구, 설명은 숫자 하나를 포함한 두 줄 이내로 씁니다.",
         src="주: 첫 과제 수령일은 입사일 기준 영업일. 이전 = 2025년 입사자 220명, 파일럿 = 2026년 2분기 입사자 42명\n출처: 하루온 피플팀 온보딩 기록, 밑그림랩")
note(s, 1.8, 1.92, "이전의 첫 주", 26, MUT)
lab(s, 1.8 + tw("이전의 첫 주", S(PEN, 26, MUT)) + 0.15, 2.07, 1.5, "2025", S("mono", 8, MUT, spc=1.2))
note(s, 7.1, 1.92, "파일럿의 첫 주", 26, CORAL)
lab(s, 7.1 + tw("파일럿의 첫 주", S(PEN, 26, CORAL)) + 0.15, 2.07, 2.0, "2026 Q2 —", S("mono", 8, CORAL_D, spc=1.2))
sbox(s, 1.75, 2.48, 4.35, 3.9, seed=201, rot=-0.6, line=MUT, lw=1.0)
sbox(s, 7.05, 2.48, 5.6, 3.9, seed=202, rot=0.5, fill=PAPER_L, line=INK, lw=1.5, double=True)
CMP = [("TASK", "할 일", "위키 읽기로 보내는 첫 주", "첫 실제 과제는 평균 11일 차에 받았다",
        "첫 주 작업 하나", "5일 안에 끝낼 실제 작업을 입사 전에 정해 둔다. 첫 과제 평균 3일 차"),
       ("PEOPLE", "사람", "질문은 전부 팀장 한 명에게", "팀장의 출장·회의가 겹치면 하루 종일 혼자다",
        "버디 매칭", "옆 팀 2년 차 동료와 매일 10분. 첫 점심은 버디와 먹는다"),
       ("FEEDBACK", "피드백", "첫 공식 피드백은 90일 수습 평가", "그 전까지 잘하고 있는지 알 길이 없다",
        "30일 체크인", "팀장·버디·인사 3자 면담. 90일까지의 기대치를 글로 남긴다")]
for k, (en, ko, lt, ld, rt, rd) in enumerate(CMP):
    y = 2.62 + k * 1.25
    lab(s, ML, y + 0.05, 1.1, en, S("mono", 7, MUT, spc=1.4))
    lab(s, ML, y + 0.22, 1.1, ko, S("bold", 13, INK))
    cross(s, 2.05, y + 0.2, 0.15, MUT, 1.5)
    lab(s, 2.3, y + 0.06, 3.7, lt, S("semi", 12, MUT))
    text(s, 2.3, y + 0.4, 3.65, 0.5, P(ld, S("reg", 10, MUT), ls=1.35))
    check(s, 7.38, y + 0.2, 0.2, CORAL, 2.0)
    rst = S("xbold", 14, INK, spc=-0.3)
    hl(s, 7.62, y + 0.14, tw(rt, rst) + 0.1, 0.17, MUST, 0.6, seed=205 + k)
    lab(s, 7.67, y + 0.02, 4.5, rt, rst)
    text(s, 7.67, y + 0.42, 4.75, 0.5, P(rd, S("reg", 10.5, INK), ls=1.35))
    carrow(s, (6.2, y + 0.42), (6.92, y + 0.36), k=-0.18, color=INK, lw=1.4, head=0.1)
    if k < 2:
        pen(s, seg_pts(1.95, y + 1.1, 5.95, y + 1.1, seed=210 + k, amp=0.004), LINE, 0.9)
        pen(s, seg_pts(7.3, y + 1.1, 12.45, y + 1.1, seed=213 + k, amp=0.004), LINE, 0.9)

# ════════════════════════════════════════════════════════════════════
# 18 히어로 라인 차트
# ════════════════════════════════════════════════════════════════════
s = body("파일럿 코호트의 90일 퇴사율은 7.1% — 직전 분기 18.8%의 절반 아래다", K3,
         notes="[레이아웃 02 본문 · 노트 — 히어로 라인 차트] 네이티브 꺾은선(부드러운 선, 끝 마커). 파일럿 구간 해칭·시작 점선·코랄 동그라미·2025 평균선은 도형이라 분기가 늘면 함께 옮기세요. 아래 입사·퇴사 인원 행은 차트 값의 분모·분자이므로 값과 반드시 맞춥니다(퇴사 ÷ 입사 = 퇴사율).",
         src="주: 분기별 입사 코호트의 90일 내 퇴사율(퇴사 ÷ 입사). 26 Q3부터 버디 운영을 현업 팀이 맡았다\n출처: 하루온 피플팀 인사 DB(2027.01 추출)", hlp="7.1%")
COH = ["25 Q1", "25 Q2", "25 Q3", "25 Q4", "26 Q1", "26 Q2", "26 Q3"]
HIRE = [50, 61, 56, 53, 48, 42, 47]
QUIT = [8, 11, 11, 10, 9, 3, 4]
RATE = [round(q / h * 100, 1) for q, h in zip(QUIT, HIRE)]
CX, CY, CWd, CH = ML, 1.98, CW, 3.75
PL = (0.08, 0.16, 0.90, 0.68)
LMAX = 24
X0 = CX + PL[0] * CWd
W0 = PL[2] * CWd
Y0 = CY + PL[1] * CH
H0 = PL[3] * CH
lpx = lambda i: X0 + W0 / 7 * (i + 0.5)
lpy = lambda v: Y0 + H0 * (1 - v / LMAX)
xs = (lpx(4) + lpx(5)) / 2
band = [(xs, Y0 - 0.1), (X0 + W0, Y0 - 0.1), (X0 + W0, Y0 + H0), (xs, Y0 + H0)]
hatch(s, band, gap=0.09, ang=58, color=MUST, lw=0.8, seed=220, alpha=0.5)
cd = CategoryChartData()
cd.categories = COH
cd.add_series("90일 내 퇴사율", RATE, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 10.5, INK, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = LMAX, 0
axis_style(ch.category_axis, INK, 10.5)
ser = ch.plots[0].series[0]
ser.smooth = True
ser.format.line.color.rgb = rgb(INK)
ser.format.line.width = Pt(2.75)
ser.marker.style = XL_MARKER_STYLE.CIRCLE
ser.marker.size = 9
ser.marker.format.fill.solid()
ser.marker.format.fill.fore_color.rgb = rgb(PAPER_L)
ser.marker.format.line.color.rgb = rgb(INK)
ser.marker.format.line.width = Pt(1.5)
for i in (5, 6):
    pt = ser.points[i]
    pt.marker.style = XL_MARKER_STYLE.CIRCLE
    pt.marker.size = 11
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(CORAL)
    pt.marker.format.line.color.rgb = rgb(INK)
    pt.marker.format.line.width = Pt(1.5)
series_labels(ser, 22, INK, '0.0"%"', XL_LABEL_POSITION.ABOVE)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch)
pen_labels(ch)
pen(s, seg_pts(X0 - 0.15, Y0 + H0, X0 + W0 + 0.1, Y0 + H0, seed=221, amp=0.01), INK, 1.75)
pen(s, seg_pts(xs, Y0 - 0.12, xs, Y0 + H0, seed=222, amp=0.006), CORAL, 1.4, dash="dash")
note(s, xs + 0.1, Y0 - 0.42, "파일럿 시작 · 2026년 4월", 19, CORAL)
loop(s, lpx(5), lpy(RATE[5]) - 0.2, 0.5, 0.48, seed=224, w=0.05, tilt=-8)
note(s, lpx(5) - 2.75, lpy(RATE[5]) + 0.12, "직전 분기 18.8% → 7.1%", 20, CORAL, rot=-2)
for r, (lb, arr) in enumerate((("입사", HIRE), ("퇴사", QUIT))):
    y = 5.92 + r * 0.3
    lab(s, ML, y, 1.0, lb, S("semi", 9.5, MUT))
    for i, v in enumerate(arr):
        lab(s, lpx(i) - 0.4, y, 0.8, f"{v}명", S("mono", 9.5, CORAL_D if (r == 1 and i >= 5) else INK), a="c")
pen(s, seg_pts(ML, 5.86, CR, 5.86, seed=225, amp=0.004), LINE, 0.9)

# ════════════════════════════════════════════════════════════════════
# 19 결과 — 38 → 76 + 100% 누적 막대 (칠판)
# ════════════════════════════════════════════════════════════════════
s = body("‘내 역할이 분명하다’는 답이 38%에서 76%로 두 배가 됐다", K3, dark=True,
         notes="[레이아웃 05 칠판 · 본문 — 전후 큰 숫자 + 100% 누적 막대] 위는 이전(가는 회색 숫자)과 이후(코랄 굵은 숫자)를 손그림 화살표로 잇는 쇼피스, 아래는 네이티브 100% 누적 가로 막대입니다. 막대 값을 바꾸면 위 두 숫자도 같은 값으로 고치세요(그렇다 비율).",
         src="주: ‘입사 90일 시점, 내 역할과 기대치가 분명하다’ 5점 척도 — 4·5점 그렇다, 3점 보통, 1·2점 아니다\n출처: 하루온 90일 설문(기존 2026 Q1 입사자 n=48, 파일럿 2026 Q2 입사자 n=42)")
base_y = 4.3
big(s, 0.62, base_y - 0.717 * 150 / 72, [("38", S("light", 150, MUT_L, spc=-4)), ("%", S("light", 56, MUT_L))], 150)
lab(s, ML, base_y + 0.12, 3.2, "기존 · 2026 Q1 입사자 (n=48)", S("mono", 8, MUT_L, spc=0.6))
w38 = tw("38", S("light", 150, MUT_L, spc=-4)) + tw("%", S("light", 56, MUT_L))
a0 = 0.62 + w38 + 0.35
arrow(s, qcurve((a0, base_y - 0.95), (a0 + 0.75, base_y - 1.75), (a0 + 1.55, base_y - 1.05)), PAPER, 2.0, head=0.17)
x76 = a0 + 1.85
big(s, x76, base_y - 0.717 * 230 / 72, [("76", S("black", 230, CORAL, spc=-8)), ("%", S("black", 88, CORAL, spc=-2))], 230)
lab(s, x76 + 0.05, base_y + 0.12, 4, "파일럿 · 2026 Q2 입사자 (n=42)", S("mono", 8, CORAL, spc=0.6))
note(s, 10.6, 2.35, "두 배", 34, MUST, rot=-6)
uline(s, 10.6, 11.55, 2.95, seed=231, color=MUST, w=0.04)
cd = CategoryChartData()
cd.categories = ["파일럿 · 26 Q2", "기존 · 26 Q1"]
for nm, v in (("그렇다", (76, 38)), ("보통", (17, 33)), ("아니다", (7, 29))):
    cd.add_series(nm, v, number_format='0')
SCX, SCY, SCW, SCH = ML, 4.72, CW, 1.75
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(SCX), E(SCY), E(SCW), E(SCH), cd).chart
chart_base(ch, 10, PAPER, plot_layout=(0.14, 0.04, 0.86, 0.92))
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, PAPER, 10.5)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 38, 100
s0, s1, s2 = pl.series
patt(s0.format, CORAL, bg_=INK, kind=PAT.LIGHT_UPWARD_DIAGONAL, line=CORAL, lw=1.5)
patt(s0.points[1].format, MUT_L, bg_=INK, kind=PAT.LIGHT_UPWARD_DIAGONAL, line=MUT_L, lw=1.5)
patt(s1.format, INK_LL, bg_=INK, kind=PAT.LIGHT_UPWARD_DIAGONAL, line=MUT_L, lw=0.75)
fill_of(s2.format, None, line=MUT_L, lw=0.75, dash="dash")
for sr in (s0, s1, s2):
    series_labels(sr, 20, PAPER, '0"%"', XL_LABEL_POSITION.CENTER)
chart_fonts(ch)
pen_labels(ch)
lg = [("그렇다", CORAL), ("보통", MUT_L), ("아니다", MUT_L)]
lx_ = CR - 3.2
for nm, c in lg:
    sbox(s, lx_, 4.5, 0.18, 0.14, seed=int(lx_ * 7), line=c, lw=1.0, hc=c if nm != "아니다" else None, hgap=0.045)
    lab(s, lx_ + 0.26, 4.44, 0.8, nm, S("reg", 9, MUT_L))
    lx_ += 1.05

# ════════════════════════════════════════════════════════════════════
# 20 로드맵 (스윔레인)
# ════════════════════════════════════════════════════════════════════
s = body("2027년에는 세 실험을 전사 표준으로 만든다 — 목표는 90일 퇴사율 10% 아래", K4,
         notes="[레이아웃 02 본문 · 노트 — 손그림 로드맵] 월 12칸 × 레인 4개. 준비 구간은 해칭 상자, 운영 구간은 외곽선 상자, 측정은 마름모입니다. '지금 여기' 점선은 공유회 날짜(1월 15일) 위치이니 발표일에 맞춰 옮기세요. 막대 안 이름표는 크림색 띠 위에 둡니다.",
         src="주: 목표는 2027년 연간 입사자 기준 90일 내 퇴사율. 2025년 18.2%, 파일럿(2026 Q2) 7.1%\n출처: 하루온 피플팀 2027 온보딩 계획(안)")
RX0, RX1 = 2.75, CR - 0.1
MW = (RX1 - RX0) / 12
mxr = lambda m: RX0 + MW * (m - 1)
for m in range(1, 13):
    lab(s, mxr(m), 2.05, MW, f"{m}월", S("med", 9, INK if m == 1 else MUT), a="c")
for q in range(4):
    lab(s, mxr(q * 3 + 1) + 0.04, 1.88, 1.5, f"Q{q + 1}", S("mono", 7, MUT, spc=1.2))
pen(s, seg_pts(RX0 - 0.05, 2.4, RX1 + 0.05, 2.4, seed=240, amp=0.006), INK, 1.75)
multipath(s, [[(mxr(m), 2.33), (mxr(m) + 0.005, 2.47)] for m in range(1, 14)], INK, 1.25)
LANES = [("버디 매칭", "PEOPLE", 3.02, [(1, 3, "버디 120명 모집 · 교육", INK, True), (4, 12, "전사 운영 — 입사자 전원", INK, False)]),
         ("첫 주 작업 하나", "TASK", 3.85, [(2, 5, "팀별 작업 템플릿 40개", MUST, True), (6, 12, "운영 · 분기마다 템플릿 갱신", INK, False)]),
         ("30일 체크인", "FEEDBACK", 4.68, [(1, 6, "인사팀 진행", CORAL, True), (7, 12, "팀장 주도로 전환", INK, False)])]
for k, (nm, en, yc, bars) in enumerate(LANES):
    lab(s, ML, yc - 0.27, 2.0, en, S("mono", 7, MUT, spc=1.4))
    lab(s, ML, yc - 0.1, 2.1, nm, S("bold", 12, INK))
    for b, (m0, m1, t, c, prep) in enumerate(bars):
        x0, x1 = mxr(m0) + 0.04, mxr(m1 + 1) - 0.04
        if prep:
            sbox(s, x0, yc - 0.2, x1 - x0, 0.4, seed=245 + k * 3 + b, rot=0, line=INK, lw=1.25, hc=c, hgap=0.065,
                 halpha=0.55 if c == INK else 0.9)
            tst = S("semi", 9, INK)
            tl = tw(t, tst) + 0.16
            box(s, x0 + 0.12, yc - 0.11, tl, 0.22, fill=PAPER_L, paras=P(t, tst, a="c"), inset=0.02, inset_tb=0, check=False)
        else:
            sbox(s, x0, yc - 0.2, x1 - x0, 0.4, seed=245 + k * 3 + b, rot=0, line=INK, lw=1.0)
            lab(s, x0 + 0.14, yc - 0.12, x1 - x0, t, S("reg", 9.5, INK))
yc = 5.5
lab(s, ML, yc - 0.27, 2.0, "MEASURE", S("mono", 7, MUT, spc=1.4))
lab(s, ML, yc - 0.1, 2.1, "코호트 측정", S("bold", 12, INK))
pen(s, seg_pts(RX0, yc, RX1, yc, seed=250, amp=0.004), LINE, 1.0, dash="dash")
for q, m in enumerate((3, 6, 9, 12)):
    x = mxr(m + 1) - 0.06
    last = m == 12
    dm = [(x, yc - 0.13), (x + 0.13, yc), (x, yc + 0.13), (x - 0.13, yc)]
    poly(s, dm, fill=CORAL if last else PAPER_L)
    sk_outline(s, dm, seed=251 + q, color=INK, lw=1.25, over=0.03)
    lab(s, x - 1.0, yc + 0.18, 1.0, f"Q{q + 1} 리포트", S("reg", 8.5, MUT), a="r")
xnow = mxr(1) + MW * 14 / 31
pen(s, seg_pts(xnow, 2.28, xnow, 6.2, seed=255, amp=0.004), CORAL, 1.4, dash="dash")
note(s, xnow + 0.08, 5.98, "← 지금 여기 · 1월 15일 공유회", 17, CORAL)
gst = S(PEN, 22, CORAL)
note(s, 9.15, 5.98, "목표: 90일 퇴사율 10% 아래", 22, CORAL, rot=-2)
uline(s, 9.2, 9.2 + tw("목표: 90일 퇴사율 10% 아래", gst), 6.42, seed=256, color=CORAL, w=0.035)

# ════════════════════════════════════════════════════════════════════
# 21 마무리 (코랄 포스터)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DIV, notes="[레이아웃 03 간지 · 색면 — 마무리 포스터] 제목 플레이스홀더를 120pt 두 줄 포스터 문장으로 키웠습니다. 크림색 시그니처 동그라미는 핵심 단어('같이') 둘레에 맞춰 두었으니 문장을 바꾸면 위치를 다시 맞추세요. 아래 세 칸은 연락처·문서 정보, 오른쪽 메모지는 질문 받는 방법입니다.")
bg(s, CORAL)
CL1 = S("black", 120, INK, spc=-5)
t, b = s.shapes.title, s.placeholders[1]
place(t, ML, 1.0, 11.6, 3.95)
fill_tf(t.text_frame, P("다음 밑그림은\n같이 그립시다", CL1, ls=0.98))
_check_fit(P("다음 밑그림은\n같이 그립시다", CL1, ls=0.98), 11.6, 3.95, label="closing")
cb2 = 1.0 + (0.955 * 0.98 * 120 + 1.193 * 0.98 * 120) / 72
gw = tw("같이", CL1)
loop(s, ML + gw / 2, cb2 - 0.62, gw / 2 + 0.3, 0.98, seed=261, color=PAPER, w=0.075, tilt=-5)
place(b, ML, 5.05, 6.6, 0.75)
fill_tf(b.text_frame, P("2027년 1분기 버디 120명 모집이 첫 번째 정거장이다. 팀마다 한 명씩, 같이 그릴 사람을 보내 주세요.", S("reg", 13, INK), ls=1.45))
_check_fit(P("2027년 1분기 버디 120명 모집이 첫 번째 정거장이다. 팀마다 한 명씩, 같이 그릴 사람을 보내 주세요.", S("reg", 13, INK), ls=1.45), 6.6, 0.75, label="closing-sub")
lab(s, ML, 0.5, 6, "MITGRIM LAB  ·  THANK YOU", S("mono", 8.5, INK, spc=2.0))
pen(s, seg_pts(ML, 6.0, CR, 6.0, seed=262, amp=0.005), INK, 1.0)
for i, (k, v) in enumerate([("CONTACT", "밑그림랩 퍼실리테이션팀\nhello@mitgrim.example"), ("CLIENT", "하루온 피플팀\npeople@haruon.example"),
                            ("DOCUMENT", "MG-HR-2701 · v1.2\n2027.01.15 공유회")]):
    x = ML + i * 3.2
    lab(s, x, 6.12, 3, k, S("mono", 7, INK, spc=1.4))
    text(s, x, 6.32, 3.1, 0.5, P(v, S("reg", 10, INK), ls=1.3), check=False)
sbox(s, 10.15, 4.55, 2.45, 1.25, seed=263, rot=-3, fill=PAPER_L, line=None)
text(s, 10.25, 4.65, 2.25, 1.05, P("질문은 포스트잇에 적어\n출구 쪽 벽에 붙여 주세요", S(PEN, 19, INK), ls=0.95, a="c"), anchor="m", check=False, rot=-3)

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "contents-route-map", "one-line-statement", "section-01", "big-number-tally", "hero-column-chart",
         "interview-quote", "journey-map", "affinity-clusters", "section-02", "double-diamond", "run-sheet-table",
         "donut-time-split", "idea-funnel", "matrix-2x2", "section-03", "before-after", "hero-line-chart",
         "result-stacked-bar", "roadmap-lanes", "closing-poster"]
assert len(NAMES) == len(D.prs.slides), (len(NAMES), len(D.prs.slides))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 8, 6, 10, 19], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join(WARN) if WARN else "no overflow warnings")
