# -*- coding: utf-8 -*-
"""ppt-isometric-platform-deck — renewal v5 네이티브 템플릿 (20장).
가상 B2B 물류 클라우드 '스택포트'가 가상 유통사 '온새유통'에 내는 풀필먼트 통합 제안서.
실행: python3 build.py  → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _el
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────
BG, SUR, SUR2 = "EEF1F5", "FFFFFF", "E3E8EF"
INK, MUT, HAIR = "1B2330", "5C6679", "A9B4C4"
CT, CL, CRR = "3B6FE0", "2C53AC", "1E3A7E"          # 코발트 윗면·좌면·우면
NT, NL, NR = "C6CDD8", "AEB7C5", "97A1B2"           # 무채 윗면·좌면·우면
WIRE = "8C97A8"                                      # 와이어프레임(슬레이트 명도 단계)
LEAD = NR                                            # 리더선
COB = (CT, CL, CRR)
NEU = (NT, NL, NR)
PALE = ("DDE2E9", "CCD3DC", "B9C1CD")
WHITE = (SUR, SUR2, "CED5DF")
EDGE = {COB: CT}

THEME = {
    "name": "Isometric Platform",
    "colors": {"dk1": INK, "lt1": SUR, "dk2": MUT, "lt2": BG, "accent1": CT, "accent2": CL,
               "accent3": CRR, "accent4": NL, "accent5": NT, "accent6": NR,
               "hlink": CL, "folHlink": MUT},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}
MONO = face("geistmono", 500)
MONOB = face("geistmono", 600)

# ── 그리드 ────────────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12
RECT = (-0.02, -0.02, W + 0.02, H + 0.02)


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 ──────────────────────────────────────────────────────────────
T_TITLE = S("semi", 26, INK, spc=-0.6)
T_SRC = S("reg", 7.5, MUT)
T_SRCB = S("semi", 7.5, MUT)
T_CODE = S(MONO, 7.5, MUT, spc=0.6)
T_ENG = S("semi", 7.5, MUT, spc=1.6)
N = lambda v: f"{v:,}"

SECTIONS = ["진단", "플랫폼", "효과·도입"]
DOC = "STACKPORT × 온새유통  ·  풀필먼트 통합 제안  ·  2026.12"

D = Deck(THEME)
D.prs.core_properties.title = "아이소메트릭 플랫폼 — 제품 아키텍처·고객 제안서 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COV, L_BODY, L_DIV, L_STAGE = "ISO 01 표지", "ISO 02 본문 · 평면 텍스트 존", "ISO 03 간지", "ISO 04 무대 · 풀블리드"
D.keep_layouts({0: L_COV, 5: L_BODY, 2: L_DIV, 6: L_STAGE})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, BG)
for lo in D.layouts.values():
    bg(lo, BG)


# ════════════════════════════════════════════════════════════════════
# 아이소메트릭 엔진 (로컬 헬퍼 — kit 제안 대상)
# ════════════════════════════════════════════════════════════════════
C30, S30 = math.cos(math.radians(30)), 0.5


class Iso:
    """정사 아이소메트릭 투영. x축=오른쪽 아래 30°, y축=왼쪽 아래 30°, z=위. u=1단위의 인치."""
    def __init__(self, ox, oy, u):
        self.ox, self.oy, self.u = ox, oy, u

    def p(self, x, y, z=0.0):
        return (self.ox + (x - y) * C30 * self.u, self.oy + (x + y) * S30 * self.u - z * self.u)

    def inv(self, X, Y):
        a = (X - self.ox) / (C30 * self.u)
        b = (Y - self.oy) / (S30 * self.u)
        return ((a + b) / 2, (b - a) / 2)


def clip(x1, y1, x2, y2, r):
    xmin, ymin, xmax, ymax = r
    dx, dy = x2 - x1, y2 - y1
    u1, u2 = 0.0, 1.0
    for p_, q_ in ((-dx, x1 - xmin), (dx, xmax - x1), (-dy, y1 - ymin), (dy, ymax - y1)):
        if abs(p_) < 1e-12:
            if q_ < 0:
                return None
        else:
            t = q_ / p_
            if p_ < 0:
                u1 = max(u1, t)
            else:
                u2 = min(u2, t)
    if u1 > u2:
        return None
    return (x1 + u1 * dx, y1 + u1 * dy, x1 + u2 * dx, y1 + u2 * dy)


def seg(s, a, b, color, lw=0.5, alpha=None, dash=None, r=RECT):
    c = clip(a[0], a[1], b[0], b[1], r)
    if c is None or math.hypot(c[2] - c[0], c[3] - c[1]) < 0.02:
        return None
    ln = line(s, c[0], c[1], c[2], c[3], color, lw, dash=dash)
    if alpha is not None:
        line_alpha(ln, alpha)
    return ln


def lattice(s, iso, xs, ys, xr, yr, color=HAIR, lw=0.5, alpha=0.7, r=RECT, z=0.0):
    """바닥 격자: x=const 선과 y=const 선."""
    for x in xs:
        seg(s, iso.p(x, yr[0], z), iso.p(x, yr[1], z), color, lw, alpha, r=r)
    for y in ys:
        seg(s, iso.p(xr[0], y, z), iso.p(xr[1], y, z), color, lw, alpha, r=r)


def frange(a, b, st):
    out, v = [], a
    while v <= b + 1e-9:
        out.append(round(v, 4))
        v += st
    return out


def cube(s, iso, x, y, z, a, b, h, tone=NEU, mode="solid", lw=0.5, alpha=None, hidden=False, wire=WIRE, ghost=None):
    P_ = iso.p
    top = [P_(x, y, z + h), P_(x + a, y, z + h), P_(x + a, y + b, z + h), P_(x, y + b, z + h)]
    lf = [P_(x, y + b, z), P_(x + a, y + b, z), P_(x + a, y + b, z + h), P_(x, y + b, z + h)]
    rf = [P_(x + a, y, z), P_(x + a, y + b, z), P_(x + a, y + b, z + h), P_(x + a, y, z + h)]
    if mode == "solid":
        ec = EDGE.get(tone, HAIR)
        if h > 0:
            poly(s, lf, fill=tone[1], line=ec, lw=lw, alpha=alpha)
            poly(s, rf, fill=tone[2], line=ec, lw=lw, alpha=alpha)
        poly(s, top, fill=tone[0], line=ec, lw=lw, alpha=alpha)
    else:
        if ghost:
            for f in ((lf, rf) if h > 0 else ()) + (top,):
                poly(s, f, fill=SUR, alpha=ghost)
        if hidden:
            o = P_(x, y, z)
            for q in (P_(x + a, y, z), P_(x, y + b, z), P_(x, y, z + h)):
                line(s, o[0], o[1], q[0], q[1], HAIR, 0.5, dash="dash")
        if h > 0:
            poly(s, lf, line=wire, lw=lw)
            poly(s, rf, line=wire, lw=lw)
        poly(s, top, line=wire, lw=lw)


class Bx:
    def __init__(self, x, y, z, a, b, h, tone=NEU, mode="solid", **kw):
        self.x, self.y, self.z, self.a, self.b, self.h = x, y, z, a, b, h
        self.tone, self.mode, self.kw = tone, mode, kw

    def key(self):
        return self.x + self.a / 2 + self.y + self.b / 2 + self.z * 0.01


def _behind(A, B):
    return (A.x + A.a <= B.x + 1e-6) or (A.y + A.b <= B.y + 1e-6) or (A.z + A.h <= B.z + 1e-6)


def draw(s, iso, boxes):
    """화가 알고리즘: 앞뒤 관계 위상 정렬(분리축) + 깊이 키 폴백."""
    rem = list(boxes)
    while rem:
        cands = [A for A in rem if not any((_behind(B, A) and not _behind(A, B)) for B in rem if B is not A)]
        A = min(cands or rem, key=lambda b: b.key())
        rem.remove(A)
        cube(s, iso, A.x, A.y, A.z, A.a, A.b, A.h, A.tone, A.mode, **A.kw)


def glyph(s, x, y, e, tone=NEU, mode="solid", lw=0.5):
    """작은 큐브 아이콘. (x,y)=외접 상자 좌상단, e=높이."""
    u = e / 2
    iso = Iso(x + C30 * u, y, u)
    cube(s, iso, 0, 0, 0, 1, 1, 1, tone, mode, lw=lw)
    return C30 * e


def dot(s, x, y, d=0.06, color=LEAD):
    box(s, x - d / 2, y - d / 2, d, d, fill=color, shape="oval")


def leader(s, pts, color=LEAD, lw=0.6, end_dot=True):
    if end_dot:
        dot(s, pts[0][0], pts[0][1], color=color)
    for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
        line(s, x1, y1, x2, y2, color, lw)


def lab(s, x, y, w, head, sub=None, code=None, a="l", hs=10.5, ss=8.5, anchor="t"):
    paras = []
    if code:
        paras.append(P(code, T_CODE, a=a, sa=2))
    paras.append(P(head, S("semi", hs, INK), a=a, ls=1.15))
    if sub:
        paras.append(P(sub, S("reg", ss, MUT), a=a, ls=1.3, sb=1.5))
    h = _check_fit(paras, w, 10) / 72 + 0.06
    yy = y if anchor == "t" else y - h
    text(s, x, yy, w, h, paras, check=False)
    return h


def floor_arrow(s, iso, tail, head, width=0.5, shaft=0.2, hl=0.42, fill=CL):
    """바닥 평면에 누운 화살표(iso 좌표)."""
    (x1, y1), (x2, y2) = tail, head
    L = math.hypot(x2 - x1, y2 - y1)
    ux, uy = (x2 - x1) / L, (y2 - y1) / L
    nx, ny = -uy, ux
    bx_, by_ = x2 - ux * hl, y2 - uy * hl
    pts = [(x1 + nx * shaft / 2, y1 + ny * shaft / 2), (bx_ + nx * shaft / 2, by_ + ny * shaft / 2),
           (bx_ + nx * width / 2, by_ + ny * width / 2), (x2, y2),
           (bx_ - nx * width / 2, by_ - ny * width / 2), (bx_ - nx * shaft / 2, by_ - ny * shaft / 2),
           (x1 - nx * shaft / 2, y1 - ny * shaft / 2)]
    poly(s, [iso.p(a, b) for a, b in pts], fill=fill)


def col_caps(s, cc, bw, vy, i, top, bot, d, tone, mode="solid"):
    """네이티브 막대 위에 30° 윗면·우측면 캡을 얹어 직육면체로 보이게 한다."""
    dx, dy = d * C30, d * S30
    x0, x1 = cc(i) - bw / 2, cc(i) + bw / 2
    yt, yb = vy(top), vy(bot)
    tp = [(x0, yt), (x0 + dx, yt - dy), (x1 + dx, yt - dy), (x1, yt)]
    rf = [(x1, yt), (x1 + dx, yt - dy), (x1 + dx, yb - dy), (x1, yb)]
    if mode == "solid":
        ec = EDGE.get(tone, HAIR)
        poly(s, rf, fill=tone[2], line=ec, lw=0.5)
        poly(s, tp, fill=tone[0], line=ec, lw=0.5)
    else:
        poly(s, rf, line=WIRE, lw=0.75)
        poly(s, tp, line=WIRE, lw=0.75)


def lift_labels(ser, n, cw_, ch_, dx, dy, styles):
    """점 수준 dLbl에 수동 오프셋(c:layout) — 캡 위로 값 라벨을 올린다."""
    for i in range(n):
        size, color, bold = styles[i]
        dl = ser.points[i].data_label
        dl.font.size = Pt(size)
        dl.font.bold = bold
        dl.font.color.rgb = rgb(color)
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dLbl = dl._get_or_add_dLbl()
        lay = _el("c:layout")
        ml = etree.SubElement(lay, qn("c:manualLayout"))
        etree.SubElement(ml, qn("c:x")).set("val", f"{dx / 2 / cw_:.4f}")
        etree.SubElement(ml, qn("c:y")).set("val", f"{-(dy + 0.03) / ch_:.4f}")
        dLbl.find(qn("c:idx")).addnext(lay)


# ════════════════════════════════════════════════════════════════════
# 레이아웃
# ════════════════════════════════════════════════════════════════════
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_COV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 1.55, 5.5, 2.75, 50, "bold", INK,
                  spc=-2.0, ls=1.0, prompt="표지 제목 — 3줄 이내")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.45, 4.9, 0.95, 13, "reg", MUT,
                  ls=1.45, prompt="부제 — 고객·범위·제안 요지")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.92, span(10), 1.0, 26, "semi", INK, spc=-0.6, ls=1.12,
                  prompt="결론을 한 문장으로 — 주어 + 수치 + 결론 (2줄 이내)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], cx(7), 3.82, span(5), 0.72, 36, "semi", INK, spc=-1.2,
                  ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], cx(7), 4.62, span(5) - 0.2, 0.95, 12.5, "reg", MUT, ls=1.45,
                  prompt="섹션의 핵심 결론 1~2문장")

sc = D.scratch()
for lname in (L_BODY, L_DIV, L_STAGE):
    if lname == L_BODY:
        D.move_to_layout(line(sc, ML, 6.84, CR, 6.84, HAIR, 0.5), lname)
    D.move_to_layout(text(sc, CR - 5.6, 6.95, 5.0, 0.2, P(DOC, S(MONO, 7, MUT, spc=0.3), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.45, 6.93, 0.45, 0.22, S(MONOB, 9, INK)), lname)
# 표지 브랜드 락업
_n0 = len(sc.shapes)
glyph(sc, ML, 0.5, 0.2, COB)
for shp in list(sc.shapes)[_n0:]:
    D.move_to_layout(shp, L_COV)
D.move_to_layout(text(sc, ML + 0.27, 0.5, 3, 0.22, P([("STACKPORT", S("bold", 10, INK, spc=2.4))]),
                      wrap=False, check=False), L_COV)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def kicker(s, sec, eng, y=0.5):
    runs = []
    if sec is not None:
        runs += [(f"0{sec + 1}", S(MONOB, 8, INK, spc=0.4)), ("   " + SECTIONS[sec], S("semi", 8.5, INK)),
                 ("    /    ", S("reg", 7.5, HAIR))]
    runs += [(eng, T_ENG)]
    text(s, ML, y, 8, 0.22, P(runs), wrap=False, check=False)


def tracker(s, active):
    items = []
    for k, nm in enumerate(SECTIONS):
        st = S("semi", 8, INK) if k == active else S("med", 8, MUT)
        items.append((nm, st, text_fit_w([P(nm, st)])))
    total = sum(0.16 + 0.07 + w for _, _, w in items) + 0.26 * (len(items) - 1)
    x = CR - total
    for k, (nm, st, w) in enumerate(items):
        if active is None or k > active:
            glyph(s, x, 0.52, 0.16, mode="wire", lw=0.5)
        elif k == active:
            glyph(s, x, 0.52, 0.16, COB)
        else:
            glyph(s, x, 0.52, 0.16, NEU)
        text(s, x + 0.2, 0.505, w + 0.1, 0.2, P(nm, st), wrap=False, check=False)
        x += 0.16 + 0.07 + w + 0.26


def source(s, src, w=None):
    paras = []
    for ln in src.split("\n"):
        if ln.startswith("주:") or ln.startswith("출처:"):
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", T_SRCB), (v, T_SRC)], ls=1.2))
        else:
            paras.append(P(ln, T_SRC, ls=1.2))
    text(s, ML, 6.95, w or span(7) + 0.3, 0.42, paras)


def body(title, sec=None, eng="", src=None, notes=None, tw=None, src_w=None):
    s = D.slide(L_BODY, notes)
    tt = s.shapes.title
    if tw:
        tt.left, tt.top, tt.width, tt.height = E(ML), E(0.92), E(tw), E(1.0)
    fill_tf(tt.text_frame, P(title, T_TITLE, ls=1.12))
    _check_fit(P(title, T_TITLE, ls=1.12), tw or span(10), 1.0, label="title")
    kicker(s, sec, eng)
    tracker(s, sec)
    if src:
        source(s, src, src_w)
    return s


# ════════════════════════════════════════════════════════════════════
# 공용 장면: 아이소 도시
# ════════════════════════════════════════════════════════════════════
HTAB = [0.55, 0.9, 1.25, 1.7, 0.75, 2.2, 1.05, 2.7, 0.85, 1.5, 3.1]


def city(s, iso, n, keep, frontier, tower, tower_h, complete=False, routes=(), lat_r=RECT):
    ti, tj = tower
    # 도로 중심선 격자
    xs = [2 * k - 0.3 for k in range(n + 1)]
    lattice(s, iso, xs, xs, (-0.3, 2 * n - 0.3), (-0.3, 2 * n - 0.3), HAIR, 0.5, 0.85, r=lat_r)
    for rt in routes:
        pts = [iso.p(a, b) for a, b in rt]
        for p1, p2 in zip(pts, pts[1:]):
            seg(s, p1, p2, CL, 1.5)
        dot(s, pts[-1][0], pts[-1][1], 0.09, CL)
    boxes = []
    for i in range(n):
        for j in range(n):
            X, Y = iso.p(2 * i + 0.7, 2 * j + 0.7)
            if not keep(X, Y) or X > W + 0.9 or Y > H + 0.6:
                continue
            if (i, j) == (ti, tj):
                boxes.append(Bx(2 * i, 2 * j, 0, 1.4, 1.4, tower_h, COB))
                continue
            hv = (i * 7 + j * 13 + i * j * 3) % 11
            if (i * 5 + j * 3) % 7 == 0:
                boxes.append(Bx(2 * i, 2 * j, 0, 1.4, 1.4, 0.0, PALE))
                continue
            h = HTAB[hv]
            tone = NEU if hv % 4 == 1 else (PALE if hv % 5 == 2 else WHITE)
            if frontier(X, Y) and not complete:
                boxes.append(Bx(2 * i, 2 * j, 0, 1.4, 1.4, h, mode="wire", lw=0.6))
            else:
                boxes.append(Bx(2 * i, 2 * j, 0, 1.4, 1.4, h, tone))
    draw(s, iso, boxes)


# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes="[ISO 01 표지] 제목·부제는 플레이스홀더. 오른쪽 아이소 도시는 '구축된 블록(솔리드)·계획 블록(와이어프레임)·핵심 한 점(코발트 타워)' 시그니처 모티프입니다. 고객·주제가 바뀌어도 도시는 그대로 두고, 리더선 라벨 문구와 하단 메타 3칸만 고치세요.")
fill_tf(s.shapes.title.text_frame, P("7개 시스템을\n하나의 운영\n플랫폼으로", S("bold", 50, INK, spc=-2.0), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("온새유통 풀필먼트 통합 제안 — 3개 센터·7개 판매 채널의 주문·재고·출고를 스택포트 한 곳에서 운영하는 방안",
                                        S("reg", 13, MUT), ls=1.45))
text(s, ML, 1.1, 5, 0.2, P("PROPOSAL  ·  SP-2026-118", S(MONO, 8, MUT, spc=0.8)), wrap=False, check=False)
iso = Iso(9.85, 0.15, 0.36)
city(s, iso, 10, keep=lambda X, Y: X > 6.55 - (Y - 4.0) * 0.12 and not (X < 7.2 and Y > 5.4),
     frontier=lambda X, Y: X < 7.75, tower=(4, 3), tower_h=9.5,
     routes=[[(9.7, 7.7), (17.7, 7.7)], [(9.7, 7.7), (9.7, 15.7)], [(9.7, 7.7), (9.7, 1.7)], [(7.7, 7.7), (7.7, 13.7)]],
     lat_r=(5.4, -0.02, W + 0.02, H + 0.02))
text(s, ML, 5.5, 5.2, 0.2, P([("FIG. 01   ", T_CODE), ("운영 플랫폼 개념도 — 코발트 타워 = 통합 재고 풀, 와이어 = 이관 예정", S("reg", 8, MUT))]),
     wrap=False, check=False)
meta = [("PREPARED FOR", "온새유통 물류혁신실"), ("DATE", "2026. 12. 04"), ("VERSION", "v1.2 — 기술 실사용")]
for i, (k, v) in enumerate(meta):
    x = ML + i * 1.78
    text(s, x, 6.05, 1.7, 0.18, P(k, T_CODE), wrap=False, check=False)
    text(s, x, 6.28, 1.7, 0.4, P(v, S("med", 10, INK), ls=1.3), check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = body("이 제안서는 세 개의 층으로 쌓았다", None, "CONTENTS",
         notes="[ISO 02 본문 · 목차 스택] 왼쪽 목록의 행과 오른쪽 슬래브가 수평 리더선으로 이어집니다. 섹션이 늘면 슬래브를 한 장 복제해 1.3in 아래에 두고 행을 추가하세요. 맨 아래 슬래브의 코발트 블록은 '결론이 있는 층' 표시입니다.")
secs = [("01", "진단", "7개 시스템·19개 연동·31.5시간 — 지금 출고가 느린 이유", "04–06"),
        ("02", "플랫폼", "네 개의 층, 다섯 단계의 흐름, 세 센터를 묶는 재고 풀", "07–10"),
        ("03", "효과·도입", "리드타임 −43%, 건당 원가 −270원, 세 단계 이관과 계약 조건", "11–19")]
RY = [2.35, 3.65, 4.95]
for i, (n_, t_, d_, p_) in enumerate(secs):
    y = RY[i]
    line(s, ML, y, 7.55, y, HAIR, 0.5)
    text(s, ML - 0.04, y + 0.12, 1.3, 0.9, P(n_, S("light", 46, INK, spc=-1.5)), wrap=False, check=False)
    text(s, ML + 1.35, y + 0.2, 3.6, 0.42, P(t_, S("semi", 20, INK, spc=-0.4)), check=False)
    text(s, ML + 1.35, y + 0.62, 4.2, 0.5, P(d_, S("reg", 10.5, MUT), ls=1.35))
    text(s, 6.4, y + 0.28, 1.15, 0.2, P(p_, S(MONO, 9, INK), a="r"), wrap=False, check=False)
line(s, ML, 6.25, 7.55, 6.25, HAIR, 0.5)
text(s, ML + 1.35, 6.35, 4, 0.2, P("부록 없음 · 수치 기준일 2026. 11. 28", S("reg", 8.5, MUT)), wrap=False, check=False)
iso = Iso(0, 0, 0.36)
A_, B_ = 6.0, 4.4
for k in (2, 1, 0):
    # 슬래브 k(0=맨 위) 윗면 중심을 행 중심 y에 맞춘다
    yc = RY[k] + 0.65
    ox = 10.35 - (A_ / 2 - B_ / 2) * C30 * 0.36
    oy = yc - (A_ / 2 + B_ / 2) * S30 * 0.36 + 0.5 * 0.36
    iso = Iso(ox, oy, 0.36)
    tone = [WHITE, WHITE, WHITE][k]
    cube(s, iso, 0, 0, 0, A_, B_, 0.5, tone)
    mods = {0: [(0.6, 0.7, 1.2, 1.2, 0.9, "wire"), (2.4, 0.7, 1.2, 1.2, 1.3, "wire"), (4.2, 1.6, 1.2, 1.2, 0.7, "wire")],
            1: [(0.6, 0.8, 1.6, 1.4, 1.0, NEU), (2.7, 0.8, 1.4, 1.4, 1.4, NEU), (4.4, 0.8, 1.0, 2.6, 0.6, PALE)],
            2: [(0.8, 1.0, 1.6, 1.6, 0.8, PALE), (2.8, 0.9, 1.8, 1.8, 1.5, COB), (4.9, 1.4, 0.8, 0.8, 0.6, PALE)]}[k]
    bx = [Bx(x, y, 0.5, a, b, h, mode="wire", lw=0.6) if t == "wire" else Bx(x, y, 0.5, a, b, h, t) for x, y, a, b, h, t in mods]
    draw(s, iso, bx)
    lx, ly = iso.p(0, B_, 0.25)
    leader(s, [(lx, ly), (7.7, ly)], end_dot=True)

# ════════════════════════════════════════════════════════════════════
# 03 큰 숫자 — 리드타임 31.5시간
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[ISO 04 무대 · 큰 숫자 + 적층 타워] 260pt 숫자는 덱의 문제 수치 하나만. 오른쪽 타워 슬래브 두께 = 단계별 시간(1시간 = 0.13in)이고 가장 큰 단계 하나만 코발트입니다. 숫자를 바꾸면 슬래브 두께와 '목표' 와이어 링 높이를 같은 비율로 고치세요.")
kicker(s, None, "AS-IS  ·  ORDER-TO-SHIP LEAD TIME")
text(s, 0.42, 0.9, 8.3, 3.7, P([("31.5", S("light", 240, INK, spc=-10)), (" 시간", S("semi", 34, INK, spc=-0.5))], ls=0.86),
     wrap=False, check=False)
text(s, ML, 4.72, 7.2, 0.95, P("주문 한 건이 접수돼 출고 스캔까지 걸리는 평균 시간. 업계 상위 25% 센터는 19.0시간이다.",
                               S("semi", 19, INK, spc=-0.4), ls=1.3))
text(s, ML, 5.78, 6.2, 0.5, P("지연의 29%는 주문을 30분마다 모으는 첫 단계에서 생긴다. 사람이 느린 것이 아니라, 시스템 사이의 연결이 느리다.",
                              S("reg", 10.5, MUT), ls=1.45))
source(s, "주: 2026년 7–9월 3개 센터 출고 382만 건 평균. 주문 접수 시각~출고 스캔 시각 기준\n출처: 온새유통 OMS·WMS 로그, 스택포트 운영 진단(2026.10), 스택포트 고객 41개 센터 벤치마크", span(8))
stages = [("S1", "주문 수집 대기", 9.0), ("S2", "재고 할당", 6.5), ("S3", "피킹", 7.0), ("S4", "검수·포장", 5.0), ("S5", "출고 대기", 4.0)]
iso = Iso(10.0, 5.27, 0.5)
K = 0.26
z = 0.0
for k, (code, nm, hrs) in enumerate(stages):
    h = hrs * K
    cube(s, iso, 0, 0, z, 2.6, 2.6, h, COB if k == 0 else WHITE)
    mx, my = iso.p(2.6, 1.3, z + h / 2)
    leader(s, [(mx, my), (11.42, my)], end_dot=True)
    text(s, 11.5, my - 0.2, 1.2, 0.2, P([(code + "  ", T_CODE), (nm, S("semi", 9, INK))]), wrap=False, check=False)
    text(s, 11.5, my + 0.01, 1.2, 0.2, P(f"{hrs:.1f}시간", S("reg", 9, MUT)), wrap=False, check=False)
    z += h + 0.12
# 목표 18.0시간 와이어 링
zt = 18.0 * K + 2 * 0.12
ring = [iso.p(-0.25, -0.25, zt), iso.p(2.85, -0.25, zt), iso.p(2.85, 2.85, zt), iso.p(-0.25, 2.85, zt)]
poly(s, ring, line=INK, lw=0.75)
rx_, ry_ = iso.p(-0.25, 2.85, zt)
line(s, rx_, ry_, rx_ - 0.45, ry_, INK, 0.75)
text(s, rx_ - 1.85, ry_ - 0.21, 1.35, 0.2, P("목표 18.0시간", S("semi", 9, INK), a="r"), wrap=False, check=False)
text(s, rx_ - 1.85, ry_ + 0.0, 1.35, 0.2, P("→ p.12", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 간지 (3장) — 계단이 단계별로 채워진다
# ════════════════════════════════════════════════════════════════════
def divider(k, title, desc, pages, notes):
    s = D.slide(L_DIV, notes)
    iso = Iso(1.2, 6.55, 0.72)
    lattice(s, iso, frange(-4, 16, 1.5), frange(-24, 4, 1.5), (-4, 16), (-24, 4), HAIR, 0.5, 0.55)
    bx = []
    for j in range(3):
        if j < k:
            bx.append(Bx(0, -3.0 * j, 0, 4.2, 3.0, 2.4 * (j + 1), NEU))
        elif j == k:
            bx.append(Bx(0, -3.0 * j, 0, 4.2, 3.0, 2.4 * (j + 1), COB))
        else:
            bx.append(Bx(0, -3.0 * j, 0, 4.2, 3.0, 2.4 * (j + 1), mode="wire", lw=0.9, hidden=True, ghost=0.5))
    draw(s, iso, bx)
    text(s, cx(7), 0.42, 3, 0.2, P(f"SECTION 0{k + 1} / 03", T_CODE), wrap=False, check=False)
    text(s, 7.2, 0.38, CR - 7.2, 3.3, P(f"0{k + 1}", S("light", 232, INK, spc=-10), a="r", ls=0.9), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S("semi", 36, INK, spc=-1.2)))
    fill_tf(s.placeholders[1].text_frame, P(desc, S("reg", 12.5, MUT), ls=1.45))
    _check_fit(P(desc, S("reg", 12.5, MUT), ls=1.45), span(5) - 0.2, 0.95, label="div body")
    y0 = 5.72
    cols = 1 if len(pages) <= 3 else 2
    cw_ = span(5) / cols
    rows = (len(pages) + cols - 1) // cols
    line(s, cx(7), y0, CR, y0, INK, 0.75)
    for i, (pg, nm) in enumerate(pages):
        c, r = i // rows, i % rows
        x, y = cx(7) + c * cw_, y0 + r * 0.27
        text(s, x, y + 0.06, 0.4, 0.2, P(pg, S(MONO, 8, INK)), wrap=False, check=False)
        text(s, x + 0.38, y + 0.045, cw_ - 0.45, 0.2, P(nm, S("reg", 9.5, INK)), wrap=False, check=False)
    return s


divider(0, "진단", "출고량은 해마다 13.7%씩 늘어나는데, 주문은 일곱 개 시스템을 배치로 건너다닌다. 느린 것은 사람이 아니라 연결이다.",
        [("05", "7개 시스템, 19개 연동"), ("06", "출고량과 처리 한계")],
        "[ISO 03 간지 · 계단 1단] 계단 3단 = 섹션 3개. 지난 섹션은 무채 솔리드, 현재 섹션은 코발트, 남은 섹션은 와이어프레임(숨은 모서리 점선)입니다. 섹션 번호·제목·결론·포함 쪽 목록만 고치고 계단은 순서에 맞게 채움만 바꾸세요.")

# ════════════════════════════════════════════════════════════════════
# 05 현재 시스템 지도 — 7개 시스템, 19개 연동
# ════════════════════════════════════════════════════════════════════
s = body("주문 한 건이 7개 시스템을 지나고, 시스템 사이 19개 연동 중 15개가 배치로 돈다", 0, "AS-IS SYSTEM MAP",
         src="주: 연동 = 시스템 간 데이터 인터페이스. 2026년 10월 운영 기준, 수작업 엑셀 전달 포함\n출처: 온새유통 IT 자산 목록, 스택포트 운영 진단 인터뷰 18건(2026.09–10)",
         notes="[ISO 02 본문 · 시스템 지도] 바닥 격자 위 원형 배치로 시스템을 놓고, 연동선을 유형별(실선=실시간, 파선=15–30분 배치, 점선=일 배치)로 그립니다. 문제의 진원 한 곳만 코발트 블록. 노드를 옮기면 연동선 끝점도 함께 옮기세요.")
iso = Iso(4.85, 2.08, 0.42)
lattice(s, iso, frange(1, 11, 1), frange(1, 11, 1), (1, 11), (1, 11), HAIR, 0.5, 0.6)
CXs, CYs, RX, RY_ = 4.85, 4.6, 1.7, 1.0
nodes = {  # key: (t deg, name, code, size(a,b,h), tone)
    "O": (180, "OMS", "주문관리 · 자체 개발 2014", (2.0, 2.0, 1.6), WHITE),
    "R": (128, "반품 관리", "자체 개발", (1.4, 1.4, 0.8), PALE),
    "T": (77, "TMS", "택배 4사 연동", (1.6, 1.6, 1.0), PALE),
    "B": (26, "WMS-B", "평택·칠곡 센터", (2.0, 1.6, 1.2), NEU),
    "A": (-26, "WMS-A", "이천 센터", (2.0, 1.6, 1.2), NEU),
    "J": (-77, "정산", "ERP 모듈", (1.6, 1.4, 1.4), PALE),
    "S": (-128, "재고 통합 시트", "엑셀 + 15분 매크로", (1.4, 1.4, 0.9), COB),
}
ctr = {}
for kk, (t, *_r) in nodes.items():
    X = CXs + RX * math.cos(math.radians(t))
    Y = CYs + RY_ * math.sin(math.radians(t))
    ctr[kk] = iso.inv(X, Y)
links = {"rt": ["OT", "AT", "BT", "OR"], "b30": ["OA", "OB", "OS", "AS", "BS", "AB", "RA", "RB", "AJ", "BJ", "RS"],
         "day": ["OJ", "TJ", "RJ", "SJ"]}
LSTY = {"rt": (INK, 0.9, None), "b30": (MUT, 0.75, "dash"), "day": (NR, 1.0, "dot")}
for kind, prs_ in links.items():
    col, lw_, ds = LSTY[kind]
    for pr in prs_:
        a, b = ctr[pr[0]], ctr[pr[1]]
        p1, p2 = iso.p(*a), iso.p(*b)
        line(s, p1[0], p1[1], p2[0], p2[1], col, lw_, dash=ds)
bx = []
for kk, (t, nm, sub, (a, b, h), tone) in nodes.items():
    cxi, cyi = ctr[kk]
    bx.append(Bx(cxi - a / 2, cyi - b / 2, 0, a, b, h, tone))
draw(s, iso, bx)
# 라벨
LBL = {"O": ("L", ML, 0.0), "R": ("L", ML, 0.55), "T": ("B", None, 0.0), "B": ("R", 7.15, 0.15),
       "A": ("R", 7.15, -0.25), "J": ("U", None, 0.0), "S": ("L", ML, -0.55)}
for kk, (t, nm, sub, (a, b, h), tone) in nodes.items():
    cxi, cyi = ctr[kk]
    side, lxx, dyy = LBL[kk]
    if side == "L":
        ax, ay = iso.p(cxi - a / 2, cyi + b / 2, h * 0.5)
        ly = ay + dyy
        le = min(ax - 0.4, 2.3)
        leader(s, [(ax, ay), (ax - 0.15, ly), (le + 0.06, ly)])
        lab(s, ML, ly - 0.17, le - ML, nm, sub, a="r", hs=10, ss=8)
    elif side == "R":
        ax, ay = iso.p(cxi + a / 2, cyi - b / 2, h * 0.5)
        ly = ay + dyy
        ls_ = max(ax + 0.4, 7.25)
        leader(s, [(ax, ay), (ax + 0.15, ly), (ls_ - 0.06, ly)])
        lab(s, ls_, ly - 0.17, 8.85 - ls_, nm, sub, hs=10, ss=8)
    elif side == "B":
        ax, ay = iso.p(cxi + a / 2, cyi + b / 2, 0)
        leader(s, [(ax, ay), (ax, 6.3), (ax + 0.2, 6.3)])
        lab(s, ax + 0.28, 6.18, 1.6, nm, sub, hs=10, ss=8)
    else:
        ax, ay = iso.p(cxi, cyi, h)
        leader(s, [(ax, ay), (ax, 2.62), (ax + 0.2, 2.62)])
        lab(s, ax + 0.28, 2.48, 1.6, nm, sub, hs=10, ss=8)
# 우측 패널
RXp, RW = 9.0, CR - 9.0
text(s, RXp, 2.3, RW, 0.25, P("재고가 OMS에 반영되기까지, 최대", S("semi", 10.5, INK)), check=False)
text(s, RXp - 0.08, 2.42, RW + 0.1, 1.7, P([("45", S("light", 118, INK, spc=-5)), (" 분", S("semi", 26, INK))], ls=0.9),
     wrap=False, check=False)
text(s, RXp, 4.2, RW, 0.62, P("WMS 재고가 30분 배치로 시트에 모이고, 15분 매크로로 OMS에 다시 올라가기까지. 그 사이 접수된 주문의 0.8%가 결품으로 취소된다.",
                             S("reg", 9, MUT), ls=1.4))
tb = Table(s, RXp, 5.0, [0.45, 1.3, 0.5, RW - 2.25], [0.28, 0.3, 0.3, 0.3, 0.3])
for c, (hd, al) in enumerate([("", "l"), ("연동 유형", "l"), ("개수", "r"), ("주로 쓰는 곳", "l")]):
    tb.cell(0, c, P(hd, S("semi", 8, MUT), a=al), anchor="b")
rows_ = [("실시간 API", "4", "TMS 송장 발행"), ("15–30분 배치", "11", "재고·주문 동기화"), ("일 배치", "4", "정산 마감"), ("합계", "19", "")]
for r, (nm, ct, use) in enumerate(rows_, 1):
    last = r == 4
    tb.cell(r, 0, P("", S("reg", 8, INK)))
    tb.cell(r, 1, P(nm, S("semi" if last else "reg", 9, INK)))
    tb.cell(r, 2, P(ct, S(MONOB if last else MONO, 9, INK), a="r"))
    tb.cell(r, 3, P(use, S("reg", 8.5, MUT)))
tb.hline(0, INK, 0.75)
for r in (1, 2):
    tb.hline(r, HAIR, 0.5)
tb.hline(3, INK, 0.5)
tb.finalize()
for r, kind in ((1, "rt"), (2, "b30"), (3, "day")):
    col, lw_, ds = LSTY[kind]
    yy = 5.0 + 0.28 + (r - 1) * 0.3 + 0.15
    line(s, RXp + 0.06, yy, RXp + 0.4, yy, col, lw_ + 0.25, dash=ds)

# ════════════════════════════════════════════════════════════════════
# 06 히어로 차트 — 출고량 vs 처리 한계
# ════════════════════════════════════════════════════════════════════
s = body("출고량은 연 13.7%씩 늘어 2027년 1,740만 건에 이르고, 현 시스템의 처리 한계 1,600만 건을 넘는다", 0, "VOLUME vs CAPACITY",
         src="주: 2022–2025 실적, 2026E는 1–10월 실적과 11–12월 계획의 합. 2027E 이후 연 13.7% 성장(온새유통 중기 계획). 처리 한계 = 현 WMS 2종의 동시 처리 설계치 환산\n출처: 온새유통 물류혁신실, 스택포트 용량 진단(2026.10)",
         src_w=span(9),
         notes="[ISO 02 본문 · 히어로 아이소 막대] 네이티브 묶은 막대(우클릭 > 데이터 편집) 위에 30° 윗면·측면 캡 도형을 얹어 직육면체로 보이게 했습니다. 값을 바꾸면 캡·한계 평면·주석 리더선을 같은 비율로 옮기세요(플롯 영역은 수동 레이아웃 고정). 실적=무채 솔리드, 한계 초과 첫해=코발트, 전망=와이어프레임.")
cats = ["2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E"]
vals = [980, 1120, 1260, 1390, 1530, 1740, 1980, 2250]
CAP = 1600
CX, CY, CWd, CH = 0.75, 2.02, 9.9, 4.55
PL = (0.02, 0.1, 0.96, 0.78)
VMAX = 2600
GAP = 70
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 8, GAP, VMAX)
dC = 0.32
dx_, dy_ = dC * C30, dC * S30
base = vy(0)
# 바닥 평면 + 격자
dF = 0.62
poly(s, [(PX - 0.15, base), (PX + PW + 0.1, base), (PX + PW + 0.1 + dF * C30, base - dF * S30), (PX - 0.15 + dF * C30, base - dF * S30)],
     fill=SUR2, line=HAIR, lw=0.5)
for i in range(9):
    xb = PX + PW * i / 8
    line(s, xb, base, xb + dF * C30, base - dF * S30, HAIR, 0.5)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("출고량(만 건)", vals, number_format='#,##0')
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 10, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 10)
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, NL)
for i in range(8):
    if i == 5:
        fill_of(ser.points[i].format, CL)
    elif i >= 6:
        fill_of(ser.points[i].format, None, line=WIRE, lw=0.75)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(11), rgb(INK)
lift_labels(ser, 8, CWd, CH, dx_, dy_, [(11, INK, False)] * 5 + [(12.5, INK, True)] + [(11, MUT, False)] * 2)
chart_fonts(ch)
for i, v in enumerate(vals):
    col_caps(s, cc, bw_, vy, i, v, 0, dC, COB if i == 5 else NEU, "wire" if i >= 6 else "solid")
# 처리 한계 평면
yc = vy(CAP)
pp = [(PX - 0.15, yc), (PX + PW + 0.1, yc), (PX + PW + 0.1 + dF * C30, yc - dF * S30), (PX - 0.15 + dF * C30, yc - dF * S30)]
poly(s, pp, fill=CT, alpha=0.1)
line(s, pp[0][0], yc, pp[1][0], yc, CL, 1.0, dash="dash")
line(s, pp[3][0], pp[3][1], pp[2][0], pp[2][1], CT, 0.5, dash="dash")
text(s, PX + 0.05, yc - dF * S30 - 0.55, 3.6, 0.2, P("CAPACITY CEILING", T_CODE), wrap=False, check=False)
text(s, PX + 0.05, yc - dF * S30 - 0.36, 3.6, 0.24, P([("현 시스템 처리 한계  ", S("semi", 10, INK)), ("1,600만 건", S("semi", 10, INK))]),
     wrap=False, check=False)
# 2027E 주석 리더선
lx0 = cc(5) + dx_ / 2
ly0 = vy(1740) - dy_ - 0.34
leader(s, [(lx0, ly0), (lx0, 2.38), (10.9, 2.38)], end_dot=True)
AX = 10.98
text(s, AX, 2.2, 1.7, 0.2, P("2027E", T_CODE), wrap=False, check=False)
text(s, AX, 2.42, 1.7, 0.55, P([("+140", S("semi", 30, INK, spc=-1)), ("만 건", S("semi", 12, INK))]), wrap=False, check=False)
text(s, AX, 3.0, 1.65, 0.5, [P("처리 한계를 넘는 첫해", S("reg", 8.5, MUT), ls=1.35), P("1,740만 − 1,600만 건", S(MONO, 7.5, MUT), ls=1.35)])
line(s, AX, 3.62, CR, 3.62, HAIR, 0.5)
text(s, AX, 3.72, 1.7, 0.2, P("2029E", T_CODE), wrap=False, check=False)
text(s, AX, 3.94, 1.7, 0.55, P([("1.4", S("semi", 30, INK, spc=-1)), ("배", S("semi", 12, INK))]), wrap=False, check=False)
text(s, AX, 4.52, 1.65, 0.5, [P("2029E 출고량 ÷ 처리 한계", S("reg", 8.5, MUT), ls=1.35), P("2,250만 ÷ 1,600만 건", S(MONO, 7.5, MUT), ls=1.35)])
for k, (lbl, tone, md) in enumerate([("실적", NEU, "solid"), ("한계 초과 첫해", COB, "solid"), ("전망", NEU, "wire")]):
    yy = 5.35 + k * 0.27
    glyph(s, AX, yy, 0.16, tone, md)
    text(s, AX + 0.24, yy - 0.02, 1.4, 0.2, P(lbl, S("reg", 8.5, INK)), wrap=False, check=False)
# CAGR 브래킷(축 아래)
for (i0, i1, lbl_) in ((0, 4, "2022–2026E  연 +11.8%"), (4, 7, "2026E–2029E  연 +13.7%")):
    yb = base + 0.42
    x0, x1 = cc(i0) + (0.0 if i0 else -bw_ / 2), cc(i1) + (bw_ / 2 if i1 == 7 else 0.0)
    line(s, x0, yb, x1, yb, MUT, 0.6)
    line(s, x0, yb - 0.06, x0, yb, MUT, 0.6)
    line(s, x1, yb - 0.06, x1, yb, MUT, 0.6)
    w_ = text_fit_w([P(lbl_, S("semi", 8.5, INK))]) + 0.16
    box(s, (x0 + x1) / 2 - w_ / 2, yb - 0.1, w_, 0.2, fill=BG, paras=P(lbl_, S("semi", 8.5, INK), a="c"), inset=0.02, inset_tb=0, check=False)
text(s, PX, CY - 0.02, 3, 0.2, P("온새유통 연간 출고량  (만 건)", S("reg", 8.5, MUT)), wrap=False, check=False)

divider(1, "플랫폼", "채널·코어·실행·데이터 네 층을 하나의 이벤트 흐름으로 잇는다. 세 센터의 재고는 처음부터 하나의 풀로 본다.",
        [("08", "플랫폼의 네 층"), ("09", "주문이 출고되기까지 다섯 단계"), ("10", "세 센터, 하나의 재고 풀")],
        "[ISO 03 간지 · 계단 2단] 1단은 무채 솔리드(지난 섹션), 2단은 코발트(현재), 3단은 와이어프레임(남은 섹션). 문구만 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 08 플랫폼 4층 스택 (쇼피스)
# ════════════════════════════════════════════════════════════════════
s = body("스택포트는 네 개의 층으로 쌓인다 — 채널은 위에서 꽂고, 데이터는 아래에서 받친다", 1, "ARCHITECTURE  —  4 LAYERS",
         src="주: 설계 처리량 시간당 2.4만 주문(온새유통 현재 피크의 3배). 모듈 블록 크기는 상대 규모를 뜻하지 않는다\n출처: 스택포트 플랫폼 아키텍처 문서 v4.2",
         notes="[ISO 02 본문 · 분해 적층도] 슬래브 4장(8×4.6단위, 두께 0.3, 간격 1.75)에 모듈 블록을 얹은 분해 아이소 도면. 왼쪽 리더선=층 이름, 오른쪽=핵심 모듈. 층을 추가하려면 맨 위 슬래브와 모듈을 복제해 1.75단위(0.67in) 위로 올리세요. 코발트는 제안의 핵심 모듈 하나.")
u = 0.38
iso = Iso(6.19, 4.206, u)
A_, B_, TH, GAPZ = 8.0, 4.6, 0.3, 1.75
layers = [
    ("L1", "데이터 허브", "상태 변화 이벤트 저장 · 정산·리포팅 API",
     [(0.5, 3.6, 7.0, 0.55, 0.3, PALE), (0.9, 0.8, 2.6, 2.0, 0.9, PALE), (4.6, 1.0, 1.6, 1.4, 0.7, PALE)]),
    ("L2", "실행 — WMS · TMS", "WMS 3개 센터 · 택배 4사 배차 · 반품",
     [(0.5, 1.2, 1.3, 1.3, 1.0, NEU), (2.0, 1.2, 1.3, 1.3, 1.0, NEU), (3.5, 1.2, 1.3, 1.3, 1.0, NEU),
      (5.3, 0.9, 1.6, 1.4, 0.8, NEU), (5.5, 2.9, 1.2, 1.2, 0.6, PALE)]),
    ("L3", "주문·재고 코어", "OMS · 통합 재고 풀 · 할당 엔진",
     [(0.6, 0.9, 2.2, 1.6, 0.9, WHITE), (3.3, 1.3, 2.4, 2.0, 1.15, COB), (6.1, 0.9, 1.5, 1.6, 0.8, WHITE)]),
    ("L4", "채널 커넥터", "7개 판매 채널 → 표준 주문 이벤트",
     [(0.35 + k * 1.05, 1.9, 0.8, 0.8, [0.55, 0.8, 0.6, 0.7, 0.5, 0.75, 0.6][k], WHITE) for k in range(7)]),
]
for k, (code, nm, sub, mods) in enumerate(layers):
    z0 = k * GAPZ
    cube(s, iso, 0, 0, z0, A_, B_, TH, WHITE)
    draw(s, iso, [Bx(x, y, z0 + TH, a, b, h, t) for x, y, a, b, h, t in mods])
    if k < 3:  # 층 사이 이벤트 버스(점선 수직선)
        for (px, py) in ((7.7, 4.3), (0.3, 4.3)):
            a = iso.p(px, py, z0 + TH)
            b = iso.p(px, py, z0 + GAPZ)
            line(s, a[0], a[1], b[0], b[1], WIRE, 0.6, dash="dash")
    lx, ly = iso.p(0, B_, z0 + TH / 2)
    leader(s, [(lx, ly), (4.05, ly)])
    lab(s, 0.7, ly - 0.36, 3.25, nm, sub, code=code, a="r", hs=11.5, ss=8.5)
mods_r = [  # (layer, iso x,y,z rel, head, sub)
    (2, (5.7, 2.3, 0.6), "통합 재고 풀", "3개 센터 SKU 5.24만 개를 한 풀로 · 1초 단위 동기화"),
    (1, (6.9, 1.6, 0.4), "운송 오케스트레이션", "택배 4사·자차 배차 · 송장 실시간 발행"),
    (0, (7.5, 3.9, 0.15), "이벤트 스트림", "주문 1건당 상태 변화 평균 14건을 순서대로 기록"),
]
for (k, (px, py, pz), hd, sb) in mods_r:
    ax, ay = iso.p(px, py, k * GAPZ + TH + pz)
    leader(s, [(ax, ay), (9.32, ay)])
    lab(s, 9.42, ay - 0.2, CR - 9.42, hd, sb, hs=10.5, ss=8.5)

# ════════════════════════════════════════════════════════════════════
# 09 다섯 단계 계단 (프로세스)
# ════════════════════════════════════════════════════════════════════
s = body("주문은 다섯 단계를 지나 출고되고, 가장 큰 단축은 첫 단계 — 주문을 모으는 방식에서 나온다", 1, "ORDER FLOW  —  5 STAGES",
         src="주: 와이어프레임 높이 = 현재 단계별 평균 시간, 솔리드 높이 = PoC로 검증한 도입 후 시간(1시간 = 0.3단위). S5는 택배사 집하 시각에 묶여 변하지 않는다\n출처: 스택포트 운영 진단(2026.10), 이천 센터 PoC(2026.08–09)",
         src_w=span(9),
         notes="[ISO 02 본문 · 아이소 계단 프로세스] 큐브 5개를 좌하→우상 계단으로 두고(각 iso +1.0, −3.4단위), 바닥에 누운 코발트 화살표로 잇습니다. 와이어=지금, 솔리드=도입 후 — 높이 차가 단축분입니다. 번호 원 배지는 쓰지 않고 S1~S5 코드를 리더선 라벨에 둡니다.")
u = 0.42
iso = Iso(1.9, 4.58, u)
proc = [("S1", "주문 수집", 9.0, 4.0, "30분 배치 → 접수 즉시 이벤트 수신"),
        ("S2", "재고 할당", 6.5, 2.0, "센터 고정 할당 → 통합 재고 풀에서 즉시"),
        ("S3", "피킹", 7.0, 4.5, "고정 웨이브 → 유입량 기반 동적 웨이브"),
        ("S4", "검수·포장", 5.0, 3.5, "수기 검수 → 중량·이미지 자동 검수"),
        ("S5", "출고 대기", 4.0, 4.0, "택배사 집하 시각 고정 — 변화 없음")]
KH = 0.3
lattice(s, iso, frange(-1, 7, 1.0), frange(-15, 3, 1.0), (-1, 7), (-15, 3), HAIR, 0.5, 0.45,
        r=(ML, 2.1, 8.9, 5.55))
for k in range(4):
    floor_arrow(s, iso, (k + 1.5, -3.4 * k - 0.15), (k + 1.5, -3.4 * k - 1.3), width=0.62, shaft=0.24, hl=0.42)
bx = []
for k, (code, nm, a_, b_, desc) in enumerate(proc):
    x, y = 1.0 * k, -3.4 * k
    ht, ha = b_ * KH, a_ * KH
    bx.append(Bx(x, y, 0, 2.0, 2.0, ht, COB if k == 0 else WHITE))
    if ha > ht + 1e-6:
        bx.append(Bx(x, y, ht, 2.0, 2.0, ha - ht, mode="wire", lw=0.75))
draw(s, iso, bx)
LX = [ML + k * 1.62 for k in range(5)]
for k, (code, nm, a_, b_, desc) in enumerate(proc):
    x, y = 1.0 * k, -3.4 * k
    ax, ay = iso.p(x + 2.0, y + 2.0, 0)
    leader(s, [(ax, ay), (ax, 5.78)], end_dot=True)
    lx = ax
    text(s, lx + 0.08, 5.72, 1.55, 0.22, P([(code + "  ", S(MONOB, 8, INK)), (nm, S("semi", 11, INK))]), wrap=False, check=False)
    runs = [(f"{a_:.1f}", S("reg", 10, MUT)), (" → ", S("reg", 10, MUT)), (f"{b_:.1f}시간", S("semi", 10, INK))]
    text(s, lx + 0.08, 5.98, 1.55, 0.22, P(runs), wrap=False, check=False)
    text(s, lx + 0.08, 6.22, 1.5, 0.5, P(desc, S("reg", 8.5, MUT), ls=1.3))
RXp = 9.45
text(s, RXp, 2.35, CR - RXp, 0.2, P("S1 주문 수집", S("semi", 10.5, INK)), check=False)
text(s, RXp - 0.06, 2.5, CR - RXp, 1.3, P([("−5.0", S("light", 80, INK, spc=-3)), (" 시간", S("semi", 20, INK))], ls=0.9),
     wrap=False, check=False)
text(s, RXp, 3.78, CR - RXp, 0.85, P("30분마다 모아 내려보내던 주문을 접수 즉시 받는다. 다섯 단계 단축분 13.5시간의 37%가 여기서 나온다.",
                                    S("reg", 10, MUT), ls=1.45))
line(s, RXp, 4.78, CR, 4.78, HAIR, 0.5)
for k, (lbl, tone, md) in enumerate([("도입 후 시간 (솔리드)", WHITE, "solid"), ("지금 시간 (와이어프레임)", NEU, "wire"),
                                     ("가장 큰 단축 단계", COB, "solid")]):
    yy = 4.95 + k * 0.29
    glyph(s, RXp, yy, 0.17, tone, md)
    text(s, RXp + 0.26, yy - 0.01, 2.8, 0.2, P(lbl, S("reg", 9, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 10 세 센터, 하나의 재고 풀 (쇼피스)
# ════════════════════════════════════════════════════════════════════
s = body("세 센터를 하나의 재고 풀로 묶으면 결품 취소율이 0.8%에서 0.2%로 내려간다", 1, "NETWORK  —  ONE INVENTORY POOL",
         tw=span(7),
         src="주: 결품 취소율 = 재고 불일치로 취소된 주문 ÷ 전체 주문. 회복 매출은 평균 주문 금액 4.8만 원 적용. 지도는 개념도이며 실제 위치·거리와 다르다\n출처: 온새유통 주문 데이터(2026.01–10), 스택포트 시뮬레이션",
         notes="[ISO 02 본문 · 네트워크 개념 지도] 바닥 격자 위에 센터(낮고 넓은 직육면체)와 주변 블록을 두고, 반투명 코발트 플랫폼 평면을 띄워 코발트 '재고 풀' 큐브에서 각 센터로 빔(점선)을 내립니다. 센터 수가 다르면 블록과 빔을 복제하세요. 평면 투명도 10%는 고정.")
u = 0.33
iso = Iso(9.4, 2.2, u)
lat_r = (5.05, 2.05, W + 0.02, H + 0.02)
lattice(s, iso, frange(-2, 30, 2), frange(-2, 30, 2), (-2, 30), (-2, 30), HAIR, 0.5, 0.7, r=lat_r)
centers = [("이천 센터", "출고 46% · SKU 3.8만", (4.0, 5.5, 5.0, 3.2, 1.4)),
           ("평택 센터", "출고 25% · SKU 2.1만", (2.2, 12.8, 3.6, 2.4, 1.1)),
           ("칠곡 센터", "출고 29% · SKU 2.4만", (11.0, 9.8, 4.0, 2.6, 1.2))]
# 센터 간 재배치 경로(바닥)
cpts = [(x + a / 2, y + b / 2) for _, _, (x, y, a, b, h) in centers]
for i, j in ((0, 1), (0, 2), (1, 2)):
    p1, p2 = iso.p(*cpts[i]), iso.p(*cpts[j])
    line(s, p1[0], p1[1], p2[0], p2[1], MUT, 0.75, dash="dash")
bx = []
for _, _, (x, y, a, b, h) in centers:
    bx.append(Bx(x, y, 0, a, b, h, NEU))
# 주변 도시 블록
nb = [(1.0, 4.0, 1.0, 1.0, 0.6), (1.2, 6.0, 1.2, 0.9, 0.9), (9.6, 4.6, 1.0, 1.0, 0.5), (10.0, 6.4, 0.9, 0.9, 0.8),
      (5.0, 10.0, 1.1, 1.1, 0.7), (0.0, 16.4, 1.0, 1.0, 0.5), (6.6, 14.8, 1.0, 1.2, 0.9), (16.0, 9.0, 1.0, 1.0, 0.6),
      (14.0, 14.0, 1.2, 1.0, 0.8), (9.6, 13.6, 1.0, 1.0, 0.5), (17.0, 12.6, 1.0, 1.1, 0.7), (3.6, 1.6, 1.0, 1.0, 0.7)]
for x, y, a, b, h in nb:
    bx.append(Bx(x, y, 0, a, b, h, WHITE))
draw(s, iso, bx)
# 플랫폼 평면
ZP = 4.6
pl_ = [iso.p(1.0, 4.0, ZP), iso.p(16.0, 4.0, ZP), iso.p(16.0, 16.5, ZP), iso.p(1.0, 16.5, ZP)]
poly(s, pl_, fill=CT, alpha=0.09)
poly(s, pl_, line=CT, lw=0.75)
pool = (7.6, 9.0, 2.2, 2.2, 1.6)
pcx, pcy = pool[0] + pool[2] / 2, pool[1] + pool[3] / 2
for _, _, (x, y, a, b, h) in centers:
    p1 = iso.p(pcx, pcy, ZP)
    p2 = iso.p(x + a / 2, y + b / 2, h)
    line(s, p1[0], p1[1], p2[0], p2[1], CL, 1.0, dash="dash")
    dot(s, p2[0], p2[1], 0.08, CL)
cube(s, iso, pool[0], pool[1], ZP, pool[2], pool[3], pool[4], COB)
# 라벨
for (nm, sub, (x, y, a, b, h)), side in zip(centers, ("R", "B", "R")):
    if side == "R":
        ax, ay = iso.p(x + a, y + b / 2, h / 2)
        leader(s, [(ax, ay), (ax + 0.45, ay)])
        lab(s, ax + 0.52, ay - 0.2, 1.7, nm, sub, hs=10, ss=8.5)
    else:
        ax, ay = iso.p(x + a, y + b, 0)
        leader(s, [(ax, ay), (ax, 6.28), (ax + 0.15, 6.28)])
        lab(s, ax + 0.22, 6.08, 1.7, nm, sub, hs=10, ss=8.5)
ax, ay = iso.p(pool[0] + pool[2], pool[1], ZP + pool[4] * 0.6)
leader(s, [(ax, ay), (11.35, 2.55), (11.5, 2.55)])
lab(s, 11.55, 2.35, CR - 11.55, "통합 재고 풀", "SKU 5.24만 개 · 1초 단위", hs=10, ss=8.5)
# 좌측 수치 패널
text(s, ML, 2.45, 4.0, 0.22, P("재고 불일치로 취소되는 주문", S("semi", 10.5, INK)), check=False)
text(s, ML - 0.06, 2.6, 4.3, 1.5, P([("0.2", S("light", 104, INK, spc=-4)), ("%", S("semi", 28, INK))], ls=0.9), wrap=False, check=False)
text(s, ML, 4.15, 3.9, 0.22, P("지금 0.8% — 0.6%p 낮춘다", S("reg", 10, MUT)), check=False)
line(s, ML, 4.6, ML + 3.9, 4.6, HAIR, 0.5)
pan = [("9.2만 건", "연간 살리는 주문 — 1,530만 건 × 0.6%p"), ("44.1억 원", "회복 매출 — 평균 주문 금액 4.8만 원")]
for i, (big, cap) in enumerate(pan):
    y = 4.72 + i * 0.86
    text(s, ML, y, 3.9, 0.42, P(big, S("semi", 22, INK, spc=-0.6)), check=False)
    text(s, ML, y + 0.42, 3.9, 0.25, P(cap, S("reg", 9, MUT)), check=False)
    if i == 0:
        line(s, ML, y + 0.78, ML + 3.9, y + 0.78, HAIR, 0.5)

divider(2, "효과·도입", "PoC에서 확인한 수치로 효과를 계산했다. 2027년 1월 착수, 세 단계 이관, 11개월 안에 구축비를 회수한다.",
        [("12", "리드타임 브리지"), ("13", "이천 센터 PoC"), ("15", "출고 1건당 원가"), ("16", "이관 순서"),
         ("17", "도입 로드맵"), ("18", "지원 체계·SLA"), ("19", "구독료와 순효과")],
        "[ISO 03 간지 · 계단 3단] 계단이 모두 채워진 마지막 간지 — 1·2단 무채 솔리드, 3단 코발트. 포함 쪽이 4개를 넘으면 목록이 2단으로 나뉩니다.")

# ════════════════════════════════════════════════════════════════════
# 12 워터폴 계단 — 31.5 → 18.0시간
# ════════════════════════════════════════════════════════════════════
s = body("네 단계를 자동화해 주문-출고 리드타임을 31.5시간에서 18.0시간으로 43% 줄인다", 2, "LEAD-TIME BRIDGE",
         src="주: 단계별 단축 시간은 이천 센터 PoC(8주) 실측을 3개 센터 물량 가중으로 환산. S5 출고 대기 4.0시간은 변화 없음\n출처: 스택포트 PoC 결과 보고서(2026.10), 온새유통 OMS·WMS 로그",
         notes="[ISO 02 본문 · 워터폴 계단] 네이티브 누적 막대(투명 기준 계열 + 합계 + 단축). 단축분은 와이어프레임 캡으로 '사라지는 시간'을 보여 주고, 결과 막대만 코발트입니다. 값 라벨·점선 커넥터·캡은 도형이므로 값을 바꾸면 bar_geom 좌표대로 옮기세요.")
wc = ["현재", "S1\n주문 수집", "S2\n재고 할당", "S3\n피킹", "S4\n검수·포장", "목표"]
base_ = [0, 26.5, 22.0, 19.5, 18.0, 0]
tot_ = [31.5, 0, 0, 0, 0, 18.0]
cut_ = [0, 5.0, 4.5, 2.5, 1.5, 0]
CX, CY, CWd, CH = 0.75, 2.1, 8.1, 4.5
PL = (0.02, 0.12, 0.96, 0.74)
WMAX, GAP = 36, 55
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 6, GAP, WMAX)
base = vy(0)
dF = 0.6
poly(s, [(PX - 0.12, base), (PX + PW + 0.08, base), (PX + PW + 0.08 + dF * C30, base - dF * S30), (PX - 0.12 + dF * C30, base - dF * S30)],
     fill=SUR2, line=HAIR, lw=0.5)
cd = CategoryChartData()
cd.categories = wc
for nm, v in (("기준", base_), ("합계", tot_), ("단축", cut_)):
    cd.add_series(nm, v, number_format='0.0')
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 9)
pl = ch.plots[0]
pl.gap_width, pl.overlap = GAP, 100
sb_, st_, su_ = pl.series
fill_of(sb_.format, None)
fill_of(st_.format, NL)
fill_of(st_.points[5].format, CL)
fill_of(su_.format, None, line=WIRE, lw=0.75)
chart_fonts(ch)
dC = 0.34
dx_, dy_ = dC * C30, dC * S30
col_caps(s, cc, bw_, vy, 0, 31.5, 0, dC, NEU)
for i in range(1, 5):
    col_caps(s, cc, bw_, vy, i, base_[i] + cut_[i], base_[i], dC, NEU, "wire")
col_caps(s, cc, bw_, vy, 5, 18.0, 0, dC, COB)
lv = [31.5, 26.5, 22.0, 19.5, 18.0]
for i in range(5):
    line(s, cc(i) + bw_ / 2 + 0.02, vy(lv[i]), cc(i + 1) - bw_ / 2 - 0.02, vy(lv[i]), MUT, 0.5, dash="dash")
labs = [("31.5", 31.5, True), ("−5.0", 31.5, False), ("−4.5", 26.5, False), ("−2.5", 22.0, False), ("−1.5", 19.5, False), ("18.0", 18.0, True)]
for i, (lb, top, strong) in enumerate(labs):
    st = S("semi", 13 if strong else 11, INK if strong else MUT)
    text(s, cc(i) - 0.5 + dx_ / 2, vy(top) - dy_ - 0.3, 1.0, 0.24, P(lb, st, a="c"), wrap=False, check=False)
text(s, PX, CY - 0.02, 4, 0.2, P("주문 접수~출고 스캔 평균 시간  (시간)", S("reg", 8.5, MUT)), wrap=False, check=False)
RXp = cx(8) + 0.35
RW = CR - RXp
text(s, RXp - 0.05, 1.98, RW + 0.1, 1.25, P([("43", S("light", 92, INK, spc=-4)), ("%", S("semi", 26, INK))], ls=0.9), wrap=False, check=False)
text(s, RXp, 3.22, RW, 0.25, P("리드타임 단축 — 13.5시간 ÷ 31.5시간", S("reg", 9, MUT)), check=False)
line(s, RXp, 3.6, CR, 3.6, INK, 0.75)
lev = [("S1", "−5.0", "접수 즉시 이벤트 수신 — 30분 배치 대기 제거"),
       ("S2", "−4.5", "3개 센터 통합 재고 풀에서 즉시 할당"),
       ("S3", "−2.5", "주문 유입량에 맞춘 동적 웨이브 피킹"),
       ("S4", "−1.5", "중량·이미지 자동 검수로 수기 재확인 제거")]
for i, (cd_, hv, ds) in enumerate(lev):
    y = 3.72 + i * 0.66
    text(s, RXp, y, 0.4, 0.2, P(cd_, S(MONOB, 8, INK)), wrap=False, check=False)
    text(s, RXp + 0.42, y - 0.04, 0.8, 0.28, P(hv, S("semi", 13, INK)), wrap=False, check=False)
    text(s, RXp + 1.2, y - 0.02, RW - 1.2, 0.5, P(ds, S("reg", 9, MUT), ls=1.35))
    if i < 3:
        line(s, RXp, y + 0.56, CR, y + 0.56, HAIR, 0.5)

# ════════════════════════════════════════════════════════════════════
# 13 PoC 라인 차트
# ════════════════════════════════════════════════════════════════════
s = body("이천 센터 8주 PoC에서 정시 출고율은 91.2%에서 99.0%로 올라 SLA 98%를 넘었다", 2, "PROOF OF CONCEPT  —  8 WEEKS",
         src="주: 정시 출고 = 약속한 출고 마감 시각 안에 출고 스캔. 91.2%는 PoC 전 8주 평균, 99.0%는 PoC 안정화 후 마지막 4주 평균\n출처: 이천 센터 WMS 로그, 스택포트 PoC 결과 보고서(2026.10)",
         notes="[ISO 02 본문 · 주석 라인 + 비교표] 네이티브 꺾은선 3계열(PoC 전·PoC·SLA 기준선). PoC 구간 음영과 끝점 코발트 큐브는 도형입니다. 주차 수가 바뀌면 음영 폭과 큐브 위치를 플롯 좌표(수동 레이아웃)대로 옮기세요. 오른쪽 표는 네이티브 표.")
before = [90.8, 91.5, 89.9, 92.1, 91.0, 90.4, 92.6, 91.3]
after = [95.4, 97.1, 98.0, 98.3, 98.9, 99.0, 98.7, 99.2]
cats = [f"−{8 - i}" for i in range(8)] + [f"+{i + 1}" for i in range(8)]
CX, CY, CWd, CH = 0.75, 2.2, 7.95, 4.1
PL = (0.07, 0.06, 0.9, 0.8)
VMIN, VMAX = 86, 100
PX, PY, PW, PH = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
vyl = lambda v: PY + PH * (1 - (v - VMIN) / (VMAX - VMIN))
xc = lambda i: PX + PW * (i + 0.5) / 16
box(s, PX + PW * 8 / 16, PY, PW * 8 / 16, PH, fill=SUR2)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("PoC 전", before + [None] * 8, number_format='0.0')
cd.add_series("PoC", [None] * 7 + [before[-1]] + after, number_format='0.0')
cd.add_series("SLA 98%", [98.0] * 16, number_format='0.0')
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8.5, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 8.5, visible=True, face=MONO)
va.maximum_scale, va.minimum_scale, va.major_unit = VMAX, VMIN, 2
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb("D3D9E1")
va.major_gridlines.format.line.width = Pt(0.5)
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '0"%"', False
axis_style(ch.category_axis, MUT, 8.5, line=HAIR, face=MONO)
for sr, col, wd, ds in zip(ch.plots[0].series, (NR, CL, MUT), (2.0, 2.75, 1.0), (None, None, "dash")):
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wd)
    if ds:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    sr.marker.style = XL_MARKER_STYLE.NONE
chart_fonts(ch)
text(s, PX + PW * 8 / 16 + 0.08, PY + 0.06, 2, 0.2, P("PoC  2026.08.03–09.27", T_CODE), wrap=False, check=False)
text(s, PX + 0.08, PY + 0.06, 2.4, 0.2, P("PoC 전  06.08–08.02", T_CODE), wrap=False, check=False)
# 끝점 코발트 큐브
ex, ey = xc(15), vyl(99.2)
glyph(s, ex - 0.11, ey - 0.13, 0.22, COB)
# 주석
y91 = vyl(91.2)
line(s, xc(0), y91, xc(7), y91, NR, 0.75, dash="dot")
text(s, xc(1), y91 + 0.32, 3.2, 0.22, P([("91.2%", S("semi", 12, INK)), ("  PoC 전 8주 평균", S("reg", 8.5, MUT))]), wrap=False, check=False)
leader(s, [(xc(13), vyl(98.95) - 0.05), (xc(13), vyl(98.95) - 0.6), (xc(10.6), vyl(98.95) - 0.6)], end_dot=True)
text(s, xc(8.3), vyl(98.95) - 0.92, 1.95, 0.24, P([("99.0%", S("semi", 12, INK))]), wrap=False, check=False)
text(s, xc(8.3), vyl(98.95) - 0.7, 1.95, 0.2, P("마지막 4주 평균", S("reg", 8.5, MUT)), wrap=False, check=False)
text(s, xc(0), vyl(98.0) - 0.24, 2.5, 0.2, P("SLA 기준 98.0%", S("semi", 8.5, MUT)), wrap=False, check=False)
text(s, PX, CY - 0.18, 4, 0.2, P("주간 정시 출고율  (%)  ·  가로축: PoC 기준 주차", S("reg", 8.5, MUT)), wrap=False, check=False)
RXp = cx(8) + 0.35
RW = CR - RXp
text(s, RXp, 2.2, RW, 0.25, P("PoC 전후 8주 평균 비교", S("semi", 10.5, INK)), check=False)
tb = Table(s, RXp, 2.6, [1.25, 0.72, 0.72, RW - 2.69], [0.36] + [0.52] * 4)
for c, (hd, al) in enumerate([("지표", "l"), ("PoC 전", "r"), ("PoC", "r"), ("변화", "r")]):
    tb.cell(0, c, P(hd, S("semi", 8.5, MUT), a=al), anchor="b", mb=0.05)
rws = [("정시 출고율", "91.2%", "98.1%", "+6.9%p"), ("시간당 피킹 라인", "112", "138", "+23%"),
       ("오출고율", "0.31%", "0.07%", "−0.24%p"), ("재고 정확도", "97.4%", "99.6%", "+2.2%p")]
for r, row in enumerate(rws, 1):
    tb.cell(r, 0, P(row[0], S("reg", 9.5, INK)))
    tb.cell(r, 1, P(row[1], S(MONO, 9.5, MUT), a="r"))
    tb.cell(r, 2, P(row[2], S(MONOB, 9.5, INK), a="r"))
    tb.cell(r, 3, P(row[3], S("semi", 10, INK), a="r"))
    tb.hline(r, HAIR, 0.5)
tb.hline(0, INK, 0.75)
tb.hline(4, INK, 0.75)
tb.finalize()
text(s, RXp, 5.0, RW, 1.4, [P("피킹 생산성 +23%는 출고 1건당 인건비 −110원으로, 오출고율 −0.24%p는 오류·재작업비 −150원으로 이어진다(p.15).",
                               S("reg", 9.5, MUT), ls=1.5)])

# ════════════════════════════════════════════════════════════════════
# 14 인용 — 현장의 목소리 (빈 장)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[ISO 04 무대 · 한 문장 인용] 덱의 숨 고르는 장. 인용은 2줄 이내, 출처는 실명·직함·날짜. 오른쪽 바닥 격자의 와이어 큐브 3개(이전)와 코발트 큐브 1개(이후)는 인용 내용의 숫자를 그대로 형상화한 것이니, 인용을 바꾸면 큐브 수도 맞추세요.")
kicker(s, None, "VOICE FROM THE FLOOR  ·  PoC 이천 센터")
text(s, ML - 0.04, 1.25, 10.5, 1.5, P("“하루 세 번 재고를 맞추던 사람이,\n이제는 예외 주문 열두 건만 봅니다.”", S("semi", 40, INK, spc=-1.4), ls=1.18),
     check=False)
text(s, ML, 2.95, 7, 0.25, P([("정민서", S("semi", 11, INK)), ("   온새유통 이천 센터 출고운영팀장 · PoC 8주차 회고, 2026. 09. 25", S("reg", 10, MUT))]),
     wrap=False, check=False)
iso = Iso(9.3, 3.55, 0.45)
lattice(s, iso, frange(-6, 16, 1.4), frange(-6, 16, 1.4), (-6, 16), (-6, 16), HAIR, 0.5, 0.55, r=(4.6, 3.55, W + 0.02, H + 0.02))
draw(s, iso, [Bx(-1.8 + 1.9 * k, 7.6 - 0.5 * k, 0, 1.2, 1.2, 1.2, mode="wire", lw=0.75, hidden=True) for k in range(3)]
     + [Bx(6.2, 4.6, 0, 1.4, 1.4, 1.4, COB)])
ax, ay = iso.p(6.2 + 1.4, 4.6, 1.0)
leader(s, [(ax, ay), (ax + 0.35, ay)])
lab(s, ax + 0.42, ay - 0.22, CR - ax - 0.42, "예외 주문 하루 12건", "이천 센터 일 출고 1.93만 건의 0.06%", hs=10, ss=8.5)
ax, ay = iso.p(-1.8, 8.8, 0.6)
leader(s, [(ax, ay), (ax - 0.5, ay)])
lab(s, ax - 0.58 - 2.0, ay - 0.22, 2.0, "재고 대사 하루 3회", "PoC 전 — 엑셀 시트로 수기 대조", a="r", hs=10, ss=8.5)

# ════════════════════════════════════════════════════════════════════
# 15 건당 원가 — 누적 가로 막대
# ════════════════════════════════════════════════════════════════════
s = body("출고 1건당 원가는 2,480원에서 2,210원으로 270원 내려가고, 절감액의 56%는 오류·재작업에서 나온다", 2, "UNIT COST PER SHIPMENT",
         src="주: 2026년 1–10월 3개 센터 평균. 도입 후 시스템 비용에는 스택포트 구독료가 포함돼 있다(순절감). 연간 절감액 = 2026년 출고량 1,530만 건 × 270원\n출처: 온새유통 물류 원가 자료, 스택포트 PoC 결과 보고서(2026.10)",
         notes="[ISO 02 본문 · 아이소 누적 막대] 네이티브 누적 가로 막대 2개(위=현재, 아래=도입 후). 계열 순서는 인건비→시스템→오류·재작업→포장재→기타이며, 가장 크게 줄어드는 계열 하나만 코발트. 윗면 캡·값 라벨은 도형이므로 값이 바뀌면 bar_geom(horizontal) 좌표로 옮기세요.")
segs = [("인건비", [1390, 1280], (NR, NL, "828DA0")), ("시스템", [310, 300], (NL, NT, NR)),
        ("오류·재작업", [290, 140], (CL, CT, CRR)), ("포장재", [260, 260], (NT, "DDE2E9", NL)),
        ("기타", [230, 230], ("DDE2E9", "EBEEF2", NT))]
CX, CY, CWd, CH = 0.75, 2.75, 7.2, 2.9
PL = (0.17, 0.1, 0.78, 0.8)
VMAX, GAP = 2600, 95
cc, bh_, vx, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 2, GAP, VMAX, horizontal=True)
cyb = lambda i: PY + PH - (PH / 2) * (i + 0.5)     # 가로 막대: 첫 범주가 아래
cd = CategoryChartData()
cd.categories = ["스택포트 도입 후", "현재"]
for nm, v, _t in segs:
    cd.add_series(nm, [v[1], v[0]], number_format='#,##0')
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 10, INK, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 10.5)
pl = ch.plots[0]
pl.gap_width, pl.overlap = GAP, 100
for sr, (nm, v, t) in zip(pl.series, segs):
    fill_of(sr.format, t[0], line=BG, lw=0.75)
chart_fonts(ch)
dC = 0.36
dx_, dy_ = dC * C30, dC * S30
for ci, vi in ((1, 0), (0, 1)):   # ci=범주 인덱스, vi=값 인덱스(0 현재 1 도입 후)
    yc = cyb(ci)
    yt, yb = yc - bh_ / 2, yc + bh_ / 2
    acc = 0
    for k, (nm, v, t) in enumerate(segs):
        x0, x1 = vx(acc), vx(acc + v[vi])
        poly(s, [(x0, yt), (x0 + dx_, yt - dy_), (x1 + dx_, yt - dy_), (x1, yt)], fill=t[1], line=BG, lw=0.75)
        lbl_y = yt - dy_ - 0.24 if vi == 0 else yb + 0.05
        lx = (x0 + x1) / 2 + (dx_ / 2 if vi == 0 else 0)
        st = S("semi", 9.5, INK) if k == 2 else S("reg", 9, MUT)
        text(s, lx - 0.4, lbl_y, 0.8, 0.2, P(N(v[vi]), st, a="c"), wrap=False, check=False)
        acc += v[vi]
    xe = vx(acc)
    poly(s, [(xe, yt), (xe + dx_, yt - dy_), (xe + dx_, yb - dy_), (xe, yb)], fill=segs[-1][2][2], line=BG, lw=0.75)
    text(s, xe + dx_ + 0.12, yc - 0.17, 1.2, 0.32, P([(N(acc), S("semi", 15, INK, spc=-0.3)), ("원", S("semi", 9, INK))]),
         wrap=False, check=False)
# 델타 주석
x24, x22 = vx(2480) + dx_, vx(2210) + dx_
ym = (cyb(1) + cyb(0)) / 2
line(s, x24 + 1.05, cyb(1), x24 + 1.05, cyb(0), MUT, 0.6)
text(s, x24 + 1.12, ym - 0.18, 1.0, 0.36, [P("−270원", S("semi", 10, INK)), P("−10.9%", S("reg", 8.5, MUT))], wrap=False, check=False)
# 범례 (작은 큐브)
lx = PX
for nm, v, t in segs:
    glyph(s, lx, 2.28, 0.15, (t[1], t[0], t[2]))
    w_ = text_fit_w([P(nm, S("reg", 8.5, INK))])
    text(s, lx + 0.22, 2.255, w_ + 0.1, 0.2, P(nm, S("reg", 8.5, INK)), wrap=False, check=False)
    lx += 0.22 + w_ + 0.3
text(s, ML, 2.0, 4, 0.2, P("출고 1건당 물류 원가  (원)", S("reg", 8.5, MUT)), wrap=False, check=False)
RXp = cx(9) + 0.1
RW = CR - RXp
text(s, RXp, 2.2, RW, 0.25, P("연간 절감액", S("semi", 10.5, INK)), check=False)
text(s, RXp - 0.05, 2.32, RW + 0.1, 1.2, P([("41.3", S("light", 80, INK, spc=-3)), ("억 원", S("semi", 18, INK))], ls=0.9), wrap=False, check=False)
text(s, RXp, 3.45, RW, 0.25, P("2026년 출고량 1,530만 건 × 270원", S("reg", 9, MUT)), check=False)
line(s, RXp, 3.85, CR, 3.85, INK, 0.75)
dr = [("오류·재작업", "−150원", "오출고율 0.31% → 0.07%"), ("인건비", "−110원", "시간당 피킹 112 → 138라인"),
      ("시스템", "−10원", "레거시 라이선스 3종 해지, 구독료 포함")]
for i, (nm, v, ds) in enumerate(dr):
    y = 3.97 + i * 0.62
    text(s, RXp, y, 1.6, 0.24, P(nm, S("semi", 10, INK)), check=False)
    text(s, CR - 1.2, y - 0.02, 1.2, 0.26, P(v, S("semi", 12, INK), a="r"), wrap=False, check=False)
    text(s, RXp, y + 0.25, RW, 0.22, P(ds, S("reg", 8.5, MUT)), check=False)
    line(s, RXp, y + 0.54, CR, y + 0.54, HAIR, 0.5)
text(s, RXp, 5.88, RW, 0.24, P("합계 −270원 = 150 + 110 + 10", S(MONO, 8, MUT)), check=False)

# ════════════════════════════════════════════════════════════════════
# 16 이관 우선순위 — 아이소 바닥 매트릭스
# ════════════════════════════════════════════════════════════════════
s = body("이관은 효과가 크고 옮기기 쉬운 이천 센터와 자사몰·앱 주문부터 시작한다", 2, "MIGRATION PRIORITY MATRIX",
         src="주: 기대 효과 = 연간 절감액 기여(PoC 단위 효과 × 처리 건수), 이관 용이성 = 연동 수·데이터 정합도·현장 교육 인원의 역순 점수. 구체 크기 = 연간 처리 건수\n출처: 스택포트 이관 사전 평가(2026.11)",
         notes="[ISO 02 본문 · 아이소 바닥 2×2] 바닥 마름모를 4존으로 나누고, 데이터 점은 바닥 위에 떠 있는 구체(지름 ∝ √처리 건수)와 점선 수직선·바닥 타원으로 표시합니다. 오른쪽 존(효과 큼·쉬움)만 코발트 12% 틴트. 항목을 옮기려면 구체·수직선·바닥 타원 세 도형을 함께 옮기세요.")
Lm = 8.0
iso = Iso(4.45, 2.35, 0.5)
mp = lambda q, p_, z=0: iso.p(q * Lm, (1 - p_) * Lm, z)
quad_r = [mp(0.5, 0.5), mp(1, 0.5), mp(1, 1), mp(0.5, 1)]
poly(s, quad_r, fill=CT, alpha=0.12)
lattice(s, iso, frange(0, 8, 1), frange(0, 8, 1), (0, 8), (0, 8), HAIR, 0.5, 0.55)
dia = [mp(0, 0), mp(1, 0), mp(1, 1), mp(0, 1)]
poly(s, dia, line=WIRE, lw=0.75)
for a, b in ((mp(0.5, 0), mp(0.5, 1)), (mp(0, 0.5), mp(1, 0.5))):
    line(s, a[0], a[1], b[0], b[1], MUT, 0.75, dash="dash")
# 축 라벨 (변에 평행, ±30° 회전)
el = mp(0, 0)       # 왼쪽 아래 변: 효과 축 (q)
eb = mp(1, 0)
mx_, my_ = (el[0] + eb[0]) / 2, (el[1] + eb[1]) / 2
text(s, mx_ - 1.5 - 0.2, my_ + 0.24 - 0.11, 3.0, 0.22, P("기대 효과  →", S("semi", 9, INK), a="c"), wrap=False, check=False, rot=30)
et = mp(0, 1)       # 왼쪽 위 변: 용이성 축 (p)
mx_, my_ = (el[0] + et[0]) / 2, (el[1] + et[1]) / 2
text(s, mx_ - 1.5 - 0.2, my_ - 0.24 - 0.11, 3.0, 0.22, P("이관 용이성  →", S("semi", 9, INK), a="c"), wrap=False, check=False, rot=330)
Xr, Yr = mp(1, 1)
text(s, Xr + 0.1, Yr - 0.1, 1.3, 0.2, P("먼저 옮긴다", S("semi", 8, INK)), wrap=False, check=False)
Xt, Yt = mp(0, 1)
text(s, Xt - 0.8, Yt - 0.3, 1.6, 0.2, P("빠르게 붙인다", S("semi", 8, MUT), a="c"), wrap=False, check=False)
Xb, Yb = mp(1, 0)
text(s, Xb - 0.8, Yb + 0.08, 1.6, 0.2, P("준비 후 옮긴다", S("semi", 8, MUT), a="c"), wrap=False, check=False)
Xl, Yl = mp(0, 0)
text(s, Xl + 0.02, Yl + 0.1, 0.9, 0.2, P("마지막", S("semi", 8, MUT)), wrap=False, check=False)
items = [("이천 센터", "1단계", 0.84, 0.78, 704, True, "R"), ("자사몰·앱 주문", "1단계", 0.54, 0.92, 520, False, "R"),
         ("평택 센터", "2단계", 0.30, 0.68, 383, False, "L"), ("오픈마켓 3사 주문", "2단계", 0.72, 0.36, 627, False, "R"),
         ("칠곡 센터", "3단계", 0.56, 0.14, 444, False, "L"), ("반품 처리", "3단계", 0.26, 0.32, 61, False, "R")]
ZS = 1.3
for nm, ph, q, p_, vol, hot, sd in sorted(items, key=lambda t: mp(t[2], t[3])[1]):
    fx, fy = mp(q, p_)
    sx_, sy_ = mp(q, p_, ZS)
    r = 0.1 + 0.19 * math.sqrt(vol / 704)
    box(s, fx - r * 0.7, fy - r * 0.7 * 0.577, r * 1.4, r * 1.4 * 0.577, line=WIRE, lw=0.6, shape="oval")
    line(s, fx, fy, sx_, sy_ + r, WIRE, 0.6, dash="dash")
    t = COB if hot else NEU
    box(s, sx_ - r, sy_ - r, 2 * r, 2 * r, fill=t[1], line=t[0], lw=0.5, shape="oval")
    box(s, sx_ - r * 0.62, sy_ - r * 0.78, r * 0.95, r * 0.95, fill=t[0], shape="oval")
    al = "l" if sd == "R" else "r"
    lx = sx_ + r + 0.08 if sd == "R" else sx_ - r - 0.08 - 1.7
    text(s, lx, sy_ - 0.2, 1.7, 0.2, P(nm, S("semi", 9, INK), a=al), wrap=False, check=False)
    text(s, lx, sy_ - 0.01, 1.7, 0.2, P(f"{ph} · {vol}만 건", S("reg", 8, MUT), a=al), wrap=False, check=False)
RXp = 8.95
RW = CR - RXp
text(s, RXp, 2.3, RW, 0.25, P("세 단계 이관 — 누적 출고 비중", S("semi", 10.5, INK)), check=False)
line(s, RXp, 2.68, CR, 2.68, INK, 0.75)
ph_ = [("1단계", "2027.03", "46%", "이천 센터 + 자사몰·앱 주문", "OMS·WMS 코어 가동"),
       ("2단계", "2027.06", "71%", "평택 센터 + 오픈마켓 3사 주문", "운송 오케스트레이션·데이터 허브"),
       ("3단계", "2027.09", "100%", "칠곡 센터 + 반품 처리", "반품·역물류, 레거시 종료 준비")]
for i, (p1, dt, sh, a1, a2) in enumerate(ph_):
    y = 2.82 + i * 1.05
    text(s, RXp, y, 1.0, 0.2, P([(p1, S("semi", 9.5, INK)), ("  " + dt, S(MONO, 8, MUT))]), wrap=False, check=False)
    text(s, CR - 1.5, y - 0.08, 1.5, 0.5, P(sh, S("light", 30, INK, spc=-1), a="r"), wrap=False, check=False)
    text(s, RXp, y + 0.28, RW - 1.3, 0.24, P(a1, S("reg", 9.5, INK)), check=False)
    text(s, RXp, y + 0.52, RW - 1.0, 0.22, P(a2, S("reg", 8.5, MUT)), check=False)
    line(s, RXp, y + 0.92, CR, y + 0.92, HAIR, 0.5)

# ════════════════════════════════════════════════════════════════════
# 17 로드맵 — 아이소 레일 + 핀 타워
# ════════════════════════════════════════════════════════════════════
s = body("2027년 1월 착수해 세 번에 나눠 옮기고, 12월에 기존 시스템 7개를 모두 끈다", 2, "ROADMAP 2027",
         src="주: 타워 와이어프레임 = 출고 비중 100%, 솔리드 = 해당 시점 스택포트에서 처리하는 누적 출고 비중(센터 기준)\n출처: 스택포트 도입 계획서 v1.2, 온새유통 물류혁신실 협의(2026.11)",
         notes="[ISO 02 본문 · 아이소 레일 타임라인] 레일은 iso 대각선(1,−1) 방향이라 화면에서 수평으로 보입니다. 타워 x 위치 = 날짜(1년 = 레일 전체), 솔리드 높이 = 누적 출고 비중. 첫 가동 마일스톤 하나만 코발트. 날짜가 바뀌면 타워와 리더선을 같은 x로 옮기세요.")
u = 0.4
iso = Iso(0, 0, u)
X0, X1, YR = 1.0, 12.3, 4.95       # 레일 화면 x 범위, 레일 앞면 윗선 y
ux = 2 * C30 * u                    # iso 대각선 1단위 → 화면 수평 이동
T = (X1 - X0) / ux
# iso 원점 맞추기: 레일 시작점 S=(s, -s) 근처, 폭 방향 (1,1)
w_r, th = 0.7, 0.35
def rp(t, wv, z):   # 레일 좌표 → 화면 (t: 길이, wv: 폭 오프셋, z)
    x, y = t + wv, -t + wv
    return iso.p(x, y, z)
iso.ox = X0
iso.oy = YR - (2 * w_r) * S30 * u + th * u
top_ = [rp(0, -w_r, th), rp(T, -w_r, th), rp(T, w_r, th), rp(0, w_r, th)]
front = [rp(0, w_r, th), rp(T, w_r, th), rp(T, w_r, 0), rp(0, w_r, 0)]
endf = [rp(T, -w_r, th), rp(T, w_r, th), rp(T, w_r, 0), rp(T, -w_r, 0)]
poly(s, front, fill=WHITE[1], line=HAIR, lw=0.5)
poly(s, endf, fill=WHITE[2], line=HAIR, lw=0.5)
poly(s, top_, fill=SUR, line=HAIR, lw=0.5)
ry_top = rp(0, w_r, th)[1]
for m in range(13):
    t = T * m / 12
    a, b = rp(t, -w_r, th), rp(t, w_r, th)
    line(s, a[0], a[1], b[0], b[1], HAIR, 0.5)
    if m < 12:
        xm = rp(T * (m + 0.5) / 12, w_r, 0)[0]
        text(s, xm - 0.3, rp(0, w_r, 0)[1] + 0.04, 0.6, 0.18, P(f"{m + 1}월", S(MONO, 7, MUT), a="c"), wrap=False, check=False)
ms = [("2027.01.04", "착수", "설계·데이터 정합 점검", 3, 0.0), ("03.29", "1단계 가동", "이천 센터 + 자사몰·앱", 87, 0.46),
      ("06.28", "2단계 가동", "평택 센터 + 오픈마켓 3사 · 운송 통합", 178, 0.71), ("09.27", "3단계 가동", "칠곡 센터 + 반품", 269, 1.0),
      ("12.13", "레거시 7개 종료", "안정화 완료 · 데이터 허브 전면 전환", 346, 1.0)]
HM = 5.6
# 타워: 솔리드 먼저, 와이어는 위쪽만
for k, (dt, nm, ds, day, share) in enumerate(ms):
    t = T * day / 365
    x, y = t - 0.55, -t - 0.55
    if share > 0:
        cube(s, iso, x, y, th, 1.1, 1.1, HM * share, COB if k == 1 else NEU)
    if share < 1:
        cube(s, iso, x, y, th + HM * share, 1.1, 1.1, HM * (1 - share), mode="wire", lw=0.6)
    tx_, ty_ = iso.p(x + 1.1, y, th + HM * max(share, 0.02))
    if share > 0:
        text(s, tx_ + 0.06, ty_ - 0.12, 0.8, 0.24, P(f"{int(share * 100)}%", S("semi", 11, INK)), wrap=False, check=False)
    fx, fy = iso.p(x + 1.1, y + 1.1, th)
    leader(s, [(fx, rp(0, w_r, 0)[1] + 0.3), (fx, 5.85)], end_dot=False)
    dot(s, fx, rp(0, w_r, 0)[1] + 0.3)
    lx = min(fx + 0.08, CR - 2.0)
    text(s, lx, 5.8, 2.1, 0.2, P(dt, S(MONOB, 8, INK)), wrap=False, check=False)
    text(s, lx, 6.02, 2.1, 0.24, P(nm, S("semi", 11, INK)), wrap=False, check=False)
    text(s, lx, 6.28, 1.95, 0.45, P(ds, S("reg", 8.5, MUT), ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 18 지원 체계 피라미드 + SLA 표
# ════════════════════════════════════════════════════════════════════
s = body("장애는 세 단계로 받는다 — 현장 15분, 솔루션 1시간, 엔지니어링 4시간 안에 응답한다", 2, "SUPPORT TIERS  ·  SLA",
         src="주: 응답 시간은 P1(출고 중단) 장애 기준. 가용성 99.95%는 월 허용 중단 21.9분에 해당. 크레딧은 해당 월 구독료 기준\n출처: 스택포트 서비스 수준 계약서(안) v3.1",
         notes="[ISO 02 본문 · 적층 피라미드 + 표] 위로 갈수록 좁아지는 슬래브 3장(L1 넓음 → L3 좁음), 최상위 하나만 코발트. 오른쪽 리더선에 팀·인원·응답 시간을 적습니다. 표는 네이티브 — 약속 수치를 바꾸면 제목의 수치도 함께 고치세요.")
iso = Iso(3.15, 3.6, 0.42)
tiers = [("L1", "현장 운영 지원", "센터 상주 2명 · 24시간 콘솔 · 응답 15분", 5.2, WHITE),
         ("L2", "솔루션 엔지니어", "전담 SE 3명 · 설정·연동 문제 · 응답 1시간", 3.7, NEU),
         ("L3", "플랫폼 엔지니어링", "본사 SRE 12명 · 코드 수정·근본 원인 보고 · 응답 4시간", 2.2, COB)]
TH, GZ = 0.75, 1.55
cxy = 2.6
for k, (code, nm, sub, sz, tone) in enumerate(tiers):
    z0 = k * GZ
    x0 = cxy - sz / 2
    cube(s, iso, x0, x0, z0, sz, sz, TH, tone)
    ax, ay = iso.p(x0 + sz, x0 + sz / 2, z0 + TH / 2)
    leader(s, [(ax, ay), (5.75, ay)])
    text(s, 5.85, ay - 0.36, 0.5, 0.2, P(code, S(MONOB, 8, INK)), wrap=False, check=False)
    lab(s, 5.85, ay - 0.18, 2.3, nm, sub, hs=11, ss=8.5)
RXp = cx(8) + 0.3
RW = CR - RXp
text(s, RXp, 2.3, RW, 0.25, P("서비스 수준 약속", S("semi", 10.5, INK)), check=False)
tb = Table(s, RXp, 2.68, [1.35, 0.95, RW - 2.3], [0.34] + [0.56] * 5)
for c, hd in enumerate(["항목", "약속", "미달 시"]):
    tb.cell(0, c, P(hd, S("semi", 8.5, MUT)), anchor="b", mb=0.05)
sla = [("플랫폼 가용성", "월 99.95%", "월 구독료 10% 크레딧"), ("데이터 복구 시점", "5분", "RPO — 최대 유실 구간"),
       ("복구 목표 시간", "30분", "RTO 초과 시 5% 크레딧"), ("P1 최초 응답", "15분", "건당 1% 크레딧"),
       ("정기 점검", "월 1회", "02–04시, 7일 전 공지")]
for r, (a, b, c) in enumerate(sla, 1):
    tb.cell(r, 0, P(a, S("reg", 9.5, INK)))
    tb.cell(r, 1, P(b, S("semi", 11, INK)))
    tb.cell(r, 2, P(c, S("reg", 8.5, MUT), ls=1.25))
    tb.hline(r, HAIR, 0.5)
tb.hline(0, INK, 0.75)
tb.hline(5, INK, 0.75)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 19 구독료 표 + 3년 순효과
# ════════════════════════════════════════════════════════════════════
s = body("연 구독료 16.0억 원과 구축비 18.0억 원으로 3년간 121.8억 원의 순효과를 낸다", 2, "PRICING  ·  3-YEAR NET VALUE",
         src="주: 부가세 별도. 구독료는 이관된 출고 비중만큼 단계 부과(2027년 54%). 절감액은 구독료 차감 후 순절감 — 2027 25.5억(단계 적용), 2028 53.5억, 2029 60.8억\n출처: 스택포트 견적서 SP-2026-118, 출고량 전망은 p.06",
         src_w=span(9),
         notes="[ISO 02 본문 · 견적표 + 아이소 등식] 네이티브 표의 첫 열 미니 큐브 높이 = 연 구독료(5.4억 = 0.34in). 오른쪽 아이소 등식은 '절감(솔리드) − 구축비(와이어) = 순효과(코발트)'. 금액을 바꾸면 큐브 높이를 같은 비율로 조정하세요.")
cols = [0.5, 2.05, 3.25, 0.85, 1.25]
rh = [0.4] + [0.52] * 5 + [0.46, 0.62]
TX, TY = ML, 2.2
tb = Table(s, TX, TY, cols, rh)
for c, (hd, al) in enumerate([("", "l"), ("모듈", "l"), ("포함 범위", "l"), ("적용", "l"), ("연 구독료", "r")]):
    tb.cell(0, c, P(hd, S("semi", 8.5, MUT), a=al), anchor="b", mb=0.06)
modl = [("코어 OMS", "7개 채널 주문 통합 · 통합 재고 풀 · 할당 엔진", "1단계", 4.2),
        ("코어 WMS", "3개 센터 입출고 · 동적 웨이브 · 자동 검수", "1단계", 5.4),
        ("운송 오케스트레이션", "택배 4사·자차 배차 · 송장 · 배송 추적", "2단계", 3.2),
        ("데이터 허브", "이벤트 스트림 · 리포팅 · 정산 API", "2단계", 1.8),
        ("반품·역물류", "회수 접수 · 검품 · 재입고", "3단계", 1.4)]
for r, (m, sc_, ph, fee) in enumerate(modl, 1):
    tb.cell(r, 0, P("", S("reg", 8, INK)))
    tb.cell(r, 1, P(m, S("semi", 10.5, INK)))
    tb.cell(r, 2, P(sc_, S("reg", 9, MUT), ls=1.25))
    tb.cell(r, 3, P(ph, S("reg", 9, INK)))
    tb.cell(r, 4, P([(f"{fee:.1f}", S(MONOB, 11, INK)), ("억 원", S("reg", 8.5, MUT))], a="r"))
    tb.hline(r, HAIR, 0.5)
tb.cell(6, 1, P("연 구독료 합계", S("semi", 10.5, INK)))
tb.cell(6, 4, P([("16.0", S(MONOB, 12, INK)), ("억 원", S("reg", 8.5, MUT))], a="r"))
tb.cell(7, 1, P("일회성 구축비", S("semi", 10.5, INK)))
tb.cell(7, 2, P("데이터 이관 9.0 · 연동 개발 6.5 · 교육·안정화 2.5", S("reg", 9, MUT), ls=1.25))
tb.cell(7, 3, P("2027", S("reg", 9, INK)))
tb.cell(7, 4, P([("18.0", S(MONOB, 12, INK)), ("억 원", S("reg", 8.5, MUT))], a="r"))
for c in range(5):
    tb.fill(6, c, SUR)
tb.hline(0, INK, 0.75)
tb.hline(5, INK, 0.75)
tb.hline(6, HAIR, 0.5)
tb.hline(7, INK, 0.75)
tb.finalize()
for r, (m, sc_, ph, fee) in enumerate(modl, 1):
    hh = 0.34 * fee / 5.4
    u_ = 0.085
    yc_ = TY + sum(rh[:r]) + rh[r] / 2
    iso_ = Iso(TX + 0.22, yc_ - (u_ - hh) / 2, u_)
    cube(s, iso_, 0, 0, 0, 1.0, 1.0, hh / u_, NEU)
RXp = cx(8) + 0.6
RW = CR - RXp
text(s, RXp, 2.2, RW, 0.25, P("2027–2029 3년 순효과", S("semi", 10.5, INK)), check=False)
text(s, RXp - 0.05, 2.32, RW + 0.1, 1.2, P([("121.8", S("light", 76, INK, spc=-3)), ("억 원", S("semi", 18, INK))], ls=0.9),
     wrap=False, check=False)
text(s, RXp, 3.45, RW, 0.25, P("순절감 139.8억 − 구축비 18.0억 · 회수 11개월", S("reg", 9, MUT)), check=False)
eq = [("139.8", "3년 순절감", 139.8, NEU, "solid"), ("−18.0", "구축비", 18.0, NEU, "wire"), ("121.8", "순효과", 121.8, COB, "solid")]
KQ = 4.6 / 139.8
xs_ = [0.0, 2.2, 4.4]
iso2 = Iso(RXp + 0.45, 5.75, 0.3)
for k, (v, nm, val, tone, md) in enumerate(eq):
    hh = val * KQ
    x, y = xs_[k], -xs_[k]
    z0 = (139.8 - 18.0) * KQ if k == 1 else 0.0
    if md == "wire":
        cube(s, iso2, x, y, z0, 1.5, 1.5, hh, mode="wire", lw=0.75, hidden=True)
    else:
        cube(s, iso2, x, y, z0, 1.5, 1.5, hh, tone)
    if k < 2:
        za = 4.6 if k == 0 else (139.8 - 18.0) * KQ
        a_ = iso2.p(x + 1.5, y, za)
        b_ = iso2.p(xs_[k + 1], -xs_[k + 1] + 1.5, za)
        line(s, a_[0] + 0.03, a_[1], b_[0] - 0.03, b_[1], MUT, 0.6, dash="dash")
    cx_ = iso2.p(x + 0.75, y + 0.75, 0)[0]
    text(s, cx_ - 0.6, 6.27, 1.2, 0.2, P(v, S(MONOB, 9, INK), a="c"), wrap=False, check=False)
    text(s, cx_ - 0.6, 6.47, 1.2, 0.2, P(nm, S("reg", 8, MUT), a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 완성된 도시
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes="[ISO 01 표지 재사용 · 마무리] 표지와 짝을 이루는 장. 도시의 와이어프레임 블록이 모두 솔리드로 바뀌고 코발트 경로가 늘어난 '완성' 상태입니다. 제목 플레이스홀더에 결론 문장, 아래에 다음 단계 3개와 연락처를 둡니다.")
fill_tf(s.shapes.title.text_frame, P("하나의 플랫폼에서\n1,980만 건을\n출고한다", S("bold", 46, INK, spc=-1.8), ls=1.02))
fill_tf(s.placeholders[1].text_frame, P("2028년 출고량 전망 1,980만 건. 다음 단계는 기술 실사에서 이천 센터 데이터로 이관 계획을 확정하고, 12월 안에 계약하는 것이다.", S("reg", 13, MUT), ls=1.45))
text(s, ML, 1.1, 5, 0.2, P("NEXT STEPS", S(MONO, 8, MUT, spc=0.8)), wrap=False, check=False)
iso = Iso(10.6, -0.35, 0.36)
city(s, iso, 10, keep=lambda X, Y: X > 6.6 - (Y - 4.0) * 0.12 and not (X < 7.2 and Y > 5.4),
     frontier=lambda X, Y: False, tower=(5, 4), tower_h=11.0, complete=True,
     routes=[[(11.7, 9.7), (19.7, 9.7)], [(11.7, 9.7), (11.7, 17.7)], [(11.7, 9.7), (11.7, 1.7)], [(9.7, 9.7), (9.7, 17.7)],
             [(11.7, 5.7), (3.7, 5.7)], [(13.7, 9.7), (13.7, 15.7)], [(11.7, 13.7), (5.7, 13.7)]],
     lat_r=(5.4, -0.02, W + 0.02, H + 0.02))
nx = [("12.11", "기술 실사", "이천 센터 데이터"), ("12.23", "계약", "견적 유효 2027.02.28"), ("2027.01.04", "착수", "PMO 출범")]
for i, (d_, t_, s_) in enumerate(nx):
    x = ML + i * 1.78
    line(s, x, 5.62, x + 1.6, 5.62, INK, 0.75)
    text(s, x, 5.7, 1.7, 0.2, P(d_, S(MONOB, 8, INK)), wrap=False, check=False)
    text(s, x, 5.92, 1.7, 0.25, P(t_, S("semi", 11, INK)), wrap=False, check=False)
    text(s, x, 6.17, 1.7, 0.22, P(s_, S("reg", 8.5, MUT)), wrap=False, check=False)
text(s, ML, 6.62, 5.4, 0.22, P([("문의  ", T_CODE), ("한도윤 이사 · 스택포트 엔터프라이즈 영업  ·  enterprise@stackport.example", S("reg", 8.5, INK))]),
     wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
