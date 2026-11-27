# -*- coding: utf-8 -*-
"""ppt-vivid-gradient-future v5 — 가상 AI 신약 스타트업 '헬리오라' FRONTIER DAY 2027 비전·로드맵 템플릿.
시그니처: 스펙트럼 궤적(Spectrum Trajectory) — 지수 성장 곡선을 따라 굵어지는 그라디언트 리본.
"""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                                   # noqa
from kit import _check_fit, _gradfill, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE

W, H = 13.333, 7.5
MX, CW = 0.9, 11.533
R = MX + CW

# ── 팔레트(원본 hex 고정) + 같은 계열 틴트/셰이드 ──────────────────────────
VIO, MAG, BLU, CYA, GLO, WHITE, BLACK = "3A1C71", "D11D8E", "2563EB", "06B6D4", "7DF9FF", "FFFFFF", "000000"


def hx(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def mix(a, b, t):
    A, B = hx(a), hx(b)
    return "%02X%02X%02X" % tuple(round(A[i] + (B[i] - A[i]) * t) for i in range(3))


LAV, LAV2, HAIR = mix(VIO, WHITE, .72), mix(VIO, WHITE, .5), mix(VIO, WHITE, .16)
D0, D1, D2 = mix(VIO, BLACK, .45), mix(VIO, BLACK, .68), mix(BLU, BLACK, .74)
VT = mix(VIO, WHITE, .3)            # 저강도 마크(바이올렛 틴트)
BLT = mix(BLU, WHITE, .3)           # 블루 텍스트 틴트
MGT = mix(MAG, WHITE, .15)
ROW = mix(VIO, BLACK, .2)           # 표 강조 행
DEEP = [(0, D0), (0.55, D1), (1, D2)]
SPEC = [(0, VIO), (0.36, MAG), (0.7, BLU), (1, CYA)]
MARK = [(0, VT), (0.36, MAG), (0.7, BLU), (1, CYA)]


def ramp(t, stops=MARK):
    t = max(0.0, min(1.0, t))
    for (p0, c0), (p1, c1) in zip(stops, stops[1:]):
        if t <= p1:
            return mix(c0, c1, (t - p0) / (p1 - p0))
    return stops[-1][1]


# ── 폰트 ────────────────────────────────────────────────────────────────
DISP9 = face("archivo", 900)        # Archivo Black + Pretendard Black
DISP8 = face("archivo", 800)        # Archivo ExtraBold + Pretendard ExtraBold
ARB7 = face("archivo", 700)
LBL = face("archivo", 600)

D = Deck({"name": "Vivid Gradient Future",
          "colors": {"dk1": D1, "lt1": WHITE, "dk2": VIO, "lt2": mix(GLO, WHITE, .8),
                     "accent1": MAG, "accent2": BLU, "accent3": CYA, "accent4": GLO,
                     "accent5": VT, "accent6": mix(MAG, WHITE, .35), "hlink": GLO, "folHlink": LAV2},
          "major": "Pretendard ExtraBold", "minor": "Pretendard"})

L_COV, L_SPLIT, L_SEC = "VG 01 표지 · 스펙트럼 궤적", "VG 04 분할 · 그라디언트 색면", "VG 03 간지 · 비비드 색면"
L_BODY, L_FULL = "VG 02 본문 · 딥 메시", "VG 05 풀블리드 · 빈 화면"
D.keep_layouts({0: L_COV, 1: L_SPLIT, 2: L_SEC, 5: L_BODY, 6: L_FULL})

T_TITLE = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)


def ph_of(name, types):
    return [p for p in D.layouts[name].placeholders if p.placeholder_format.type in types][0]


for p in list(D.layouts[L_SPLIT].placeholders):          # 분할 레이아웃: 본문 자리 제거
    if p.placeholder_format.type not in T_TITLE:
        p._element.getparent().remove(p._element)

bg(D.prs.slide_master, grad=DEEP, angle=120)
for L in (L_COV, L_BODY, L_SPLIT, L_FULL):
    bg(D.layouts[L], grad=DEEP, angle=120)
bg(D.layouts[L_SEC], grad=[(0, VIO), (1, MAG)], angle=125)

style_placeholder(ph_of(L_COV, T_TITLE), 0.9, 1.3, 7.6, 2.1, 60, DISP9, WHITE, spc=-2.5, ls=1.0, prompt="표지 제목 두 줄")
style_placeholder(ph_of(L_COV, (PP_PLACEHOLDER.SUBTITLE,)), 0.9, 3.55, 6.6, 0.8, 15, "reg", LAV, ls=1.4, prompt="부제 한 문장")
style_placeholder(ph_of(L_BODY, T_TITLE), MX, 0.95, CW, 1.1, 30, DISP8, WHITE, spc=-1, ls=1.05, prompt="결론 문장 제목(최대 2줄)")
style_placeholder(ph_of(L_SPLIT, T_TITLE), 5.55, 0.95, 6.883, 1.15, 26, DISP8, WHITE, spc=-0.8, ls=1.08, prompt="결론 문장 제목")
style_placeholder(ph_of(L_SEC, T_TITLE), 0.9, 2.45, 5.8, 1.0, 54, DISP9, WHITE, spc=-2.5, ls=1.0, prompt="섹션 제목")
style_placeholder(ph_of(L_SEC, (PP_PLACEHOLDER.BODY,)), 0.9, 3.6, 4.9, 1.1, 15, "reg", WHITE, ls=1.45, prompt="섹션 결론 한두 문장")

# ── 레이아웃 정적 장식 ──────────────────────────────────────────────────
sc = D.scratch()
for L in (L_BODY, L_SPLIT):
    if L == L_BODY:
        o1 = box(sc, 8.4, -3.4, 8.0, 6.2, fill=MAG, shape="oval")
        set_fill(o1, grad=[(0, MAG, .26), (0.7, MAG, 0)], kind="circle")
        D.move_to_layout(o1, L)
    o2 = box(sc, -3.2 if L == L_BODY else 7.6, 3.4, 8.6, 6.8, fill=BLU, shape="oval")
    set_fill(o2, grad=[(0, BLU, .30), (0.7, BLU, 0)], kind="circle")
    D.move_to_layout(o2, L)
    if L == L_SPLIT:
        fld = box(sc, 0, 0, 4.95, H, fill=MAG)
        set_fill(fld, grad=[(0, MAG), (1, VIO)], angle=100)
        D.move_to_layout(fld, L)
    st = box(sc, 0, 7.44, W, 0.06, fill=MAG)
    set_fill(st, grad=SPEC, angle=0)
    D.move_to_layout(st, L)
    D.move_to_layout(text(sc, 9.2, 7.02, 2.75, 0.22, P("HELIORA  ·  FRONTIER DAY 2027", S(LBL, 7.5, LAV2, spc=1.6), a="r")), L)
    D.move_to_layout(D.field_box(sc.shapes, 12.03, 6.99, 0.4, 0.25, S(ARB7, 9, WHITE)), L)
D.move_to_layout(text(sc, 9.2, 7.02, 2.75, 0.22, P("HELIORA  ·  FRONTIER DAY 2027", S(LBL, 7.5, WHITE, spc=1.6), a="r")), L_SEC)
D.move_to_layout(D.field_box(sc.shapes, 12.03, 6.99, 0.4, 0.25, S(ARB7, 9, WHITE)), L_SEC)


# ── 헬퍼 ────────────────────────────────────────────────────────────────
def N(layout, rule):
    return f"[{layout}] {rule}"


def set_title(s, txt, size=30, face_=DISP8, w=CW, h=1.1, spc=-1, ls=1.05):
    p = P(txt, S(face_, size, WHITE, spc=spc), ls=ls)
    fill_tf(s.shapes.title.text_frame, p)
    _check_fit(p, w, h, label="title")


def grad_text(tb, stops, angle=90):
    """텍스트 런 채움을 그라디언트로(rPr의 solidFill 자리 교체)."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        sf = rPr.find(qn("a:solidFill")) if rPr is not None else None
        if sf is not None:
            sf.addprevious(_gradfill(stops, angle))
            rPr.remove(sf)


def chart_grad(fmt, stops, angle=90):
    fmt.fill.gradient()
    spPr = fmt._element.get_or_add_spPr()
    g = spPr.find(qn("a:gradFill"))
    g.addprevious(_gradfill(stops, angle))
    spPr.remove(g)
    fmt.line.fill.background()


def line_grad(lf, stops, angle=0):
    lf.fill.gradient()
    ln = lf._get_or_add_ln()
    g = ln.find(qn("a:gradFill"))
    g.addprevious(_gradfill(stops, angle))
    ln.remove(g)


SECN = ["WHY NOW", "HX-3 · CLOSED LOOP", "ROADMAP 2030", "BUSINESS"]
SECC = [MGT, BLT, CYA, GLO]


def chrome(s, sec, x0=MX):
    text(s, x0, 0.5, 5.5, 0.25, P([(f"0{sec + 1}", S(ARB7, 9, SECC[sec], spc=1.5)),
                                   (f"    {SECN[sec]}", S(LBL, 9, LAV, spc=2.4))]))
    for i in range(4):
        b = box(s, R - 1.86 + i * 0.48, 0.6, 0.42, 0.045, fill=WHITE)
        if i == sec:
            set_fill(b, grad=[(0, ramp(i / 4)), (1, ramp((i + 1) / 4))], angle=0)
        else:
            set_fill(b, WHITE, alpha=0.16)


def foot(s, note, src, x=MX, w=8.2, y=6.88, c1=LAV, c2=LAV2):
    text(s, x, y, w, 0.5, [P([("주: ", S("semi", 7.5, c1)), (note, S("reg", 7.5, c2))], ls=1.2),
                           P([("출처: ", S("semi", 7.5, c1)), (src, S("reg", 7.5, c2))], ls=1.2)])


def pageno(s, color=WHITE):
    D.field_box(s.shapes, 12.03, 6.99, 0.4, 0.25, S(ARB7, 9, color))


# 스펙트럼 궤적: 지수 곡선 중심선 + 법선 방향 두께
G = dict(x0=-0.5, y0=7.2, x1=13.9, y1=-0.8, k=3.0)


def TH(t):
    return 0.04 + 2.36 * t ** 1.15


def traj(t, g=G):
    e = math.exp(g["k"]) - 1
    x = g["x0"] + (g["x1"] - g["x0"]) * t
    y = g["y0"] + (g["y1"] - g["y0"]) * (math.exp(g["k"] * t) - 1) / e
    dx, dy = g["x1"] - g["x0"], (g["y1"] - g["y0"]) * g["k"] * math.exp(g["k"] * t) / e
    L = math.hypot(dx, dy)
    return x, y, -dy / L, dx / L


def band(s, cl, ths, grad, angle=0):
    """중심선 cl=[(x,y)]·두께 ths로 리본 다각형."""
    top, bot = [], []
    n = len(cl)
    for j in range(n):
        a, b = cl[max(0, j - 1)], cl[min(n - 1, j + 1)]
        dx, dy = b[0] - a[0], b[1] - a[1]
        L = math.hypot(dx, dy) or 1
        nx, ny = -dy / L, dx / L
        h = ths[j] / 2
        top.append((cl[j][0] - nx * h, cl[j][1] - ny * h))
        bot.append((cl[j][0] + nx * h, cl[j][1] + ny * h))
    sh = poly(s, top + bot[::-1], fill=WHITE)
    set_fill(sh, grad=grad, angle=angle)
    return sh


def ribbon(s, t0, t1, grad, th=TH, n=60, angle=0):
    ts = [t0 + (t1 - t0) * j / n for j in range(n + 1)]
    return band(s, [traj(t)[:2] for t in ts], [th(t) for t in ts], grad, angle)


def echo(s, t0, t1, offs, color, alphas, lw=0.6, th=TH, n=60):
    for off, a in zip(offs, alphas):
        pts = []
        for j in range(n + 1):
            t = t0 + (t1 - t0) * j / n
            x, y, nx, ny = traj(t)
            h = th(t) / 2 + off
            pts.append((x + nx * h, y + ny * h))
        sh = poly(s, pts, line=color, lw=lw, closed=False)
        line_alpha(sh, a)


def glow_dot(s, x, y, d=0.2, ring=0.54, c=GLO, ra=0.7):
    rg = box(s, x - ring / 2, y - ring / 2, ring, ring, line=c, lw=1, shape="oval")
    line_alpha(rg, ra)
    box(s, x - d / 2, y - d / 2, d, d, fill=c, shape="oval")


# ════════════════════════════════════════════════════════════════════
# 01 표지
s = D.slide(L_COV, notes=N(L_COV, "포스터형 표지. 스펙트럼 궤적 리본이 화면의 대각선을 지배하고, 제목은 좌상단 빈 공간에만 둔다. "
                                   "제목·부제는 플레이스홀더라 글만 바꾸면 되고, NOW 점과 라벨은 덱의 핵심 수치로 교체한다(점 위치는 리본 위 t=0.62)."))
bg(s, grad=[(0, mix(VIO, BLACK, .3)), (0.55, D1), (1, D2)], angle=135)
cl = [traj(j / 60)[:2] for j in range(61)]
area = poly(s, cl + [(13.9, 8.2), (-0.5, 8.2)], fill=BLU)
set_fill(area, grad=[(0, CYA, 0.34), (0.45, BLU, 0.16), (1, VIO, 0.0)], angle=90)
echo(s, 0, 1, [0.17 * j for j in range(1, 8)], WHITE, [0.32 - 0.04 * j for j in range(7)])
ribbon(s, 0, 1, SPEC)
nx_, ny_, _, _ = traj(0.62)
glow_dot(s, nx_, ny_)
line(s, nx_, ny_ - 0.32, nx_, 2.78, GLO, 0.75)
text(s, nx_ + 0.12, 2.2, 2.6, 0.55, [P("NOW  ·  2027", S(ARB7, 9, GLO, spc=2.2)), P("후보 1개, 9개월", S("semi", 11, WHITE))])
text(s, 0.9, 0.85, 7.0, 0.3, P([("HELIORA", S(DISP8, 10, WHITE, spc=3)), ("     FRONTIER DAY 2027  ·  VISION & ROADMAP", S(LBL, 10, GLO, spc=2.6))]))
fill_tf(s.shapes.title.text_frame, P("신약의 시간을\n다시 쓴다", S(DISP9, 60, WHITE, spc=-2.5), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("AI 설계와 자동화 실험을 하나의 루프로 묶는다 — 헬리오라 2027–2030 기술 로드맵", S("reg", 15, LAV), ls=1.4))
text(s, 0.9, 6.22, 7.5, 0.3, P([("2027. 04. 15", S(LBL, 10, WHITE, spc=1.2)), ("     헬리오라 캠퍼스, 서울 마곡     기술 비전·로드맵 발표", S("reg", 10, LAV))]))

# 02 목차 — 스펙트럼 램프
s = D.slide(L_BODY, notes=N(L_BODY, "목차는 덱 전체를 하나의 스펙트럼으로 보여 준다. 구간 색은 왼쪽 바이올렛에서 오른쪽 시안으로 흐르며 섹션 순서를 뜻한다. "
                                     "섹션 수가 바뀌면 램프 구간 폭(=콘텐츠 폭/섹션 수)과 번호·설명 열을 함께 다시 나눈다."))
set_title(s, "54개월의 문제에서 2030년 매출 4,800억 원까지,\n곡선 하나를 따라간다")
AG = [("01", "왜 지금인가", "신약 하나에 13.3년과 3.9조 원. 비용 곡선은 25년째 위로만 휘었다.", [("05", "R&D 비용 3.5배"), ("06", "1만 분의 1")]),
      ("02", "HX-3와 폐루프", "모델이 설계하고 로봇이 72시간 안에 검증한다. 9개월은 90번의 루프다.",
       [("08", "54개월 → 9개월"), ("09", "운영 원칙"), ("10", "72시간 루프"), ("11", "적중률 23.6%"), ("12", "처리량 80배")]),
      ("03", "2030 로드맵", "모델·웻랩·파이프라인 세 트랙. 2027년 첫 임상, 2030년 임상 10개.", [("14", "3트랙 로드맵"), ("15", "프로그램 6개")]),
      ("04", "비즈니스", "2030년 매출 4,800억 원. 62%를 자체 파이프라인이 만든다.", [("17", "매출 구성"), ("18", "파트너십")])]
sw = (CW - 3 * 0.06) / 4
for i, (no, nm, ds, pg) in enumerate(AG):
    x = MX + i * (sw + 0.06)
    text(s, x - 0.04, 2.3, sw, 1.2, P(no, S(DISP9, 72, WHITE, spc=-3), ls=0.9), check=False, wrap=False)
    b = box(s, x, 3.62, sw, 0.36, fill=WHITE)
    set_fill(b, grad=[(0, ramp(i / 4, SPEC)), (1, ramp((i + 1) / 4, SPEC))], angle=0)
    text(s, x + 0.12, 3.62, 2.0, 0.36, P(f"P.{pg[0][0]}—{pg[-1][0]}", S(LBL, 8, WHITE, spc=1.8)), anchor="m")
    text(s, x, 4.18, sw - 0.15, 0.4, P(nm, S("xbold", 18, WHITE, spc=-0.4)))
    text(s, x, 4.62, sw - 0.25, 0.62, P(ds, S("reg", 10.5, LAV), ls=1.35))
    text(s, x, 5.42, sw - 0.15, 1.3, [P([(a, S(LBL, 8.5, LAV2, spc=1)), ("   " + b_, S("reg", 10, LAV))], ls=1.2) for a, b_ in pg])
text(s, MX, 0.5, 3, 0.25, P("CONTENTS", S(LBL, 9, LAV, spc=2.4)))

# 03 큰 숫자 — 9개월
s = D.slide(L_FULL, notes=N(L_FULL, "임팩트 숫자 장. 거대한 숫자 하나가 화면 높이의 대부분을 쓰고, 오른쪽에 그 숫자의 근거 한 문장과 비교 막대 2개만 둔다. "
                                     "숫자는 그라디언트 텍스트(위 시안 → 아래 마젠타)라 한 글자만 바꾸면 되고, 비교 막대 길이는 '값/최댓값 × 5.8in'로 다시 계산한다."))
nb = text(s, 0.35, 1.43, 5.4, 7.6, P("9", S(DISP9, 540, WHITE, spc=-8), ls=0.82), wrap=False, check=False)
grad_text(nb, [(0, GLO), (0.5, BLU), (1, MAG)], angle=90)
text(s, 5.05, 6.47, 1.3, 0.75, P("개월", S("xbold", 40, WHITE, spc=-1)))
text(s, 6.4, 1.15, 6.0, 0.3, P("TARGET  →  PRECLINICAL CANDIDATE", S(LBL, 9, GLO, spc=2.6)))
text(s, 6.4, 1.55, 6.0, 1.3, P("업계 평균 54개월.\n헬리오라 파운드리는 9개월.", S(DISP8, 30, WHITE, spc=-1), ls=1.12))
text(s, 6.4, 3.05, 5.6, 0.9, P("타깃 검증부터 전임상 후보(PCC) 도출까지 걸리는 시간이다. 같은 세 단계를 HX-3 모델과 자동화 웻랩이 72시간 단위 루프로 돈다.", S("reg", 13, LAV), ls=1.45))
for j, (lab, v, col) in enumerate([("업계 평균", 54, None), ("헬리오라 파운드리", 9, GLO)]):
    y = 4.45 + j * 0.78
    text(s, 6.4, y, 3.5, 0.28, P(lab, S("semi", 11, WHITE if col else LAV)))
    text(s, 10.2, y - 0.04, 2.2, 0.32, P([(str(v), S(DISP8, 16, col or WHITE)), ("개월", S("semi", 10, col or LAV))], a="r"))
    bw = 5.8 * v / 54 + 0.2
    b = box(s, 6.4, y + 0.36, 0.2 + 5.8 * v / 54 if col else 6.0, 0.13, fill=WHITE)
    if col:
        set_fill(b, grad=[(0, MAG), (1, GLO)], angle=0)
    else:
        set_fill(b, WHITE, alpha=0.2)
for m in (0, 12, 24, 36, 48, 54):
    x = 6.4 + 6.0 * m / 54
    line(s, x, 5.95, x, 6.02, LAV2, 0.75)
    text(s, x - 0.3, 6.05, 0.6, 0.2, P(str(m), S(LBL, 7.5, LAV2), a="c"))
foot(s, "타깃 확정부터 전임상 후보(PCC) 도출까지 기간의 중앙값. 헬리오라는 2025–26년 PCC 도출 3건 평균(HLR-101·118·204).",
     "헬리오라 리서치, 2019–2026 공개 파이프라인 312건 분석(가상)", x=6.4, w=5.6)
pageno(s)


# 간지
def divider(sec, title, body, pages, grad, angle, num_x, num_y, top_crop, t1, notes, th_=1.0, py=4.95):
    s = D.slide(L_SEC, notes=N(L_SEC, notes))
    bg(s, grad=grad, angle=angle)
    nb = text(s, num_x, num_y, 9.5, 7.8, P(f"0{sec + 1}", S(DISP9, 430, WHITE, spc=-14), ls=0.8), wrap=False, check=False)
    grad_text(nb, [(0, WHITE, 0.25), (1, WHITE)] if top_crop else [(0, WHITE), (1, WHITE, 0.2)], angle=90)
    echo(s, 0, t1, [0.15 * j for j in range(1, 5)], WHITE, [0.28, 0.2, 0.14, 0.08])
    ribbon(s, 0, t1, [(0, WHITE, 0.0), (0.6, WHITE, 0.45), (1, WHITE, 0.95)])
    ex, ey, _, _ = traj(min(t1, 0.9))
    glow_dot(s, ex, ey, c=WHITE, ra=0.6)
    text(s, 0.9, 0.85, 4, 0.3, P([(f"SECTION 0{sec + 1}", S(ARB7, 9.5, WHITE, spc=3)), ("  /  04", S(LBL, 9.5, WHITE, spc=3))]))
    fill_tf(s.shapes.title.text_frame, P(title, S(DISP9, 54, WHITE, spc=-2.5), ls=1.0))
    _check_fit(P(title, S(DISP9, 54, WHITE, spc=-2.5), ls=1.0), 5.8, th_, label="title")
    fill_tf(s.placeholders[1].text_frame, P(body, S("reg", 15, WHITE), ls=1.45))
    _check_fit(P(body, S("reg", 15, WHITE), ls=1.45), 4.9, 1.1, label="body")
    line(s, 0.9, py, 2.1, py, WHITE, 1.25)
    text(s, 0.9, py + 0.13, 4.6, 1.45, [P([(a, S(ARB7, 9, WHITE, spc=1.2)), ("   " + b_, S("semi", 11, WHITE))], ls=1.25) for a, b_ in pages])
    return s


divider(0, "왜 지금인가", "신약 하나에 13.3년과 3.9조 원. 비용 곡선은 25년째 위로만 휘었다.",
        [("05", "R&D 비용 곡선 3.5배"), ("06", "1만 분의 1의 깔때기")], [(0, VIO), (1, MAG)], 125, 6.4, 0.9, False, 0.42,
        "섹션 간지. 섹션 번호가 화면 아래로 잘려 나가고, 스펙트럼 궤적이 섹션 순서만큼 자라 있다(01=0.42 → 04=1.0). "
        "배경 그라디언트는 섹션마다 램프의 다음 구간으로 옮겨 간다. 제목·결론은 플레이스홀더, 포함 쪽 목록은 텍스트만 교체한다.")

# 05 라인 차트 — R&D 비용
s = D.slide(L_BODY, notes=N(L_BODY, "주석 달린 라인 차트. 선은 왼쪽 바이올렛에서 오른쪽 시안으로 강해지는 그라디언트이고, 마지막 점만 글로우 시안이다. "
                                     "차트 아래 면(마젠타 페이드)은 별도 도형이라 데이터를 바꾸면 꼭짓점을 다시 계산한다. 오른쪽 패널의 수치는 차트 값과 맞춘다."))
chrome(s, 0)
set_title(s, "신약 하나의 R&D 비용은 25년 동안 3.5배로 불었다")
text(s, MX, 1.68, 8.0, 0.35, P("승인 신약 1개당 평균 R&D 비용, 실패 프로젝트 비용 포함 (조 원, 2025년 불변가격)", S("reg", 12, LAV)))
YRS = ["2000", "2005", "2010", "2015", "2020", "2025"]
COST = [1.1, 1.5, 2.0, 2.6, 3.2, 3.9]
cx, cy, cw_, chh = 0.9, 2.45, 7.9, 4.2
pl = (0.03, 0.14, 0.94, 0.74)
cc, _bw, vy, (PX, PY, PW, PH) = bar_geom(cx, cy, cw_, chh, pl, 6, 0, 4.5)
ar = poly(s, [(cc(i), vy(v)) for i, v in enumerate(COST)] + [(cc(5), vy(0)), (cc(0), vy(0))], fill=MAG)
set_fill(ar, grad=[(0, MAG, 0.42), (1, MAG, 0.0)], angle=90)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("R&D 비용", COST, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx), E(cy), E(cw_), E(chh), cd).chart
chart_base(ch, 10, LAV, plot_layout=pl)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 4.5, 0
axis_style(ch.category_axis, LAV, 10, line=HAIR, face=LBL)
cb = ch._chartSpace.find(".//" + qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
sr = ch.plots[0].series[0]
sr.smooth = False
sr.marker.style = XL_MARKER_STYLE.NONE
sr.format.line.width = Pt(3.5)
line_grad(sr.format.line, [(0, VT), (0.45, MAG), (1, GLO)], angle=0)
pt = sr.points[5]
pt.marker.style = XL_MARKER_STYLE.CIRCLE
pt.marker.size = 11
pt.marker.format.fill.solid()
pt.marker.format.fill.fore_color.rgb = rgb(GLO)
pt.marker.format.line.fill.background()
dl = sr.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.ABOVE
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(11), rgb(WHITE), FACE[ARB7][0]
pdl = pt.data_label
pdl.position = XL_LABEL_POSITION.ABOVE
pdl.font.size, pdl.font.bold, pdl.font.color.rgb, pdl.font.name = Pt(15), True, rgb(GLO), FACE[ARB7][0]
chart_fonts(ch)
# 오른쪽 해석 패널
text(s, 9.3, 2.45, 3.13, 1.25, P([("3.5", S(DISP9, 84, WHITE, spc=-3)), ("배", S("xbold", 30, WHITE))], ls=0.9), check=False)
text(s, 9.3, 3.72, 3.13, 0.6, [P("2000년 1.1조 원 → 2025년 3.9조 원", S("semi", 11, WHITE)), P("연평균 5.2%씩 올랐다", S("reg", 10.5, LAV))])
for j, (big, unit, ds) in enumerate([("54", "개월", "탐색·후보 도출에 드는 시간. 전체 개발 기간 159개월의 34%다."),
                                     ("1/10,000", "", "탐색한 화합물 1만 개 중 승인까지 가는 수. 다음 장에서 본다.")]):
    y = 4.62 + j * 1.0
    line(s, 9.3, y, R, y, HAIR, 0.75)
    text(s, 9.3, y + 0.1, 3.13, 0.4, P([(big, S(DISP8, 20, GLO if j == 0 else WHITE)), (unit, S("semi", 11, GLO))]))
    text(s, 9.3, y + 0.5, 3.13, 0.45, P(ds, S("reg", 10, LAV), ls=1.3))
foot(s, "승인 신약 1개당 R&D 비용, 실패 프로젝트 비용 포함, 2025년 불변가격 환산. 연평균 = (3.9/1.1)^(1/25) − 1.",
     "헬리오라 리서치, 신약 개발 비용 데이터베이스 2026(가상)")

# 06 깔때기 — 시간 비례
s = D.slide(L_BODY, notes=N(L_BODY, "시간 비례 깔때기. 가로 길이는 단계별 기간(개월), 높이는 남는 후보 수(로그)다. 깔때기가 좁아질수록 색이 시안으로 강해진다. "
                                     "단계 기간을 바꾸면 x 좌표를 '콘텐츠 폭 × 누적 개월/총 개월'로 다시 계산하고, 왼쪽 시안 조각은 헬리오라 구간(9개월) 폭으로 맞춘다."))
chrome(s, 0)
set_title(s, "탐색한 화합물 1만 개 중 환자에게 닿는 약은 1개,\n그 길에 13.3년이 걸린다")
ST = [("탐색·후보 도출", "10,000", 54, 3.0), ("전임상", "250", 18, 1.9), ("임상 1–3상", "5", 72, 0.9), ("허가 심사", "1", 15, 0.45)]
u = CW / 159
xs = [MX]
for _, _, d, _ in ST:
    xs.append(xs[-1] + d * u)
fcy, sl = 4.72, 0.16
top, bot = [], []
for i, (_, _, _, h) in enumerate(ST):
    a, b_ = xs[i], xs[i + 1]
    top += [(a + (sl if i else 0), fcy - h / 2), (b_ - (sl if i < 3 else 0), fcy - h / 2)]
    bot += [(a + (sl if i else 0), fcy + h / 2), (b_ - (sl if i < 3 else 0), fcy + h / 2)]
fn = poly(s, top + bot[::-1], fill=MAG)
set_fill(fn, grad=[(0, mix(VIO, WHITE, .12)), (0.34, MAG), (0.6, BLU), (0.9, CYA), (1, GLO)], angle=0)
hz = box(s, MX, fcy - 1.5, 9 * u, 3.0, fill=GLO)
set_fill(hz, GLO, alpha=0.92)
text(s, MX + 9 * u + 0.15, fcy - 0.45, 3.2, 0.6, [P("← 헬리오라 파운드리", S("semi", 11, GLO)), P([("9", S(DISP8, 16, GLO)), ("개월", S("semi", 11, GLO))])])
for i, (nm, cnt, d, h) in enumerate(ST):
    a = xs[i] + (sl if i else 0)
    text(s, a + 0.02, fcy - h / 2 - 0.86, xs[i + 1] - a + 0.2, 0.8,
         [P(nm, S("bold", 11, WHITE)), P([(cnt, S(DISP8, 26, WHITE, spc=-0.5)), ("개", S("semi", 12, LAV))], ls=1.0)])
    if i:
        line(s, xs[i], fcy - h / 2 - 0.02, xs[i], 6.3, WHITE, 0.5, dash="dash")
        line_alpha(s.shapes[-1], 0.35)
        text(s, a + 0.08, fcy - 0.15, xs[i + 1] - a - 0.1, 0.3, P(f"{d}개월", S(LBL, 10, WHITE)), anchor="m")
text(s, MX + 9 * u + 0.15, fcy + 0.95, 2.8, 0.3, P([("54개월", S(LBL, 10, WHITE)), ("  업계 평균", S("reg", 10, WHITE))]))
line(s, MX, 6.3, R, 6.3, HAIR, 0.75)
for i, m in enumerate([0, 54, 72, 144, 159]):
    lab = "159개월 = 13.3년" if m == 159 else str(m)
    a = "l" if i == 0 else ("r" if i == 4 else "c")
    x = xs[i] - (0 if i == 0 else (1.6 if i == 4 else 0.3))
    text(s, x, 6.36, 1.6 if i == 4 else 0.6, 0.22, P(lab, S(LBL, 8.5, LAV2), a=a))
foot(s, "단계별 기간 중앙값과 단계 진입 후보 수. 높이는 후보 수의 로그 척도. 합계 54+18+72+15 = 159개월.",
     "헬리오라 리서치, 2019–2026 공개 파이프라인 312건 분석(가상)")

divider(1, "HX-3와 폐루프", "모델이 설계하고 로봇이 72시간 안에 검증한다. 9개월은 90번의 루프다.",
        [("08", "54개월 → 9개월"), ("09", "운영 원칙"), ("10", "72시간 루프"), ("11", "적중률 23.6%"), ("12", "처리량 80배")],
        [(0, MAG), (1, BLU)], 140, 6.2, -1.5, True, 0.62,
        "섹션 간지(번호 위쪽 크롭 변주). 궤적은 0.62까지 자랐다. 배경은 마젠타→블루 구간. 제목·결론은 플레이스홀더, 쪽 목록은 텍스트만 교체한다.")

# 08 간트 비교 — 54 vs 9
s = D.slide(L_BODY, notes=N(L_BODY, "두 줄 간트 비교. 같은 축척(1개월 = 0.1747in)이라 짧은 줄의 길이 자체가 메시지다. 단계 색(마젠타·블루·시안)은 위 줄의 상단 룰과 아래 줄 막대에서 같다. "
                                     "기간을 바꾸면 막대 폭과 9개월 점선 위치를 축척으로 다시 계산하고, 아래 표 행의 배수(×)도 다시 나눈다."))
chrome(s, 1)
set_title(s, "같은 세 단계를 54개월 대신 9개월에 끝낸다.\n9개월 시점에 업계 평균은 아직 타깃 검증 중이다")
X0, US = 3.0, (R - 3.0) / 54
SG = [("타깃 검증", "TARGET VALIDATION", 12, 1.5, MAG, "HX-3가 오믹스·문헌 데이터 4.2억 측정점에서 타깃 후보를 순위화하고, 상위 3개만 웻랩에서 검증한다."),
      ("히트 발굴", "HIT DISCOVERY", 18, 2.5, BLU, "1만 개 라이브러리를 사서 거르는 대신 96개씩 설계해 72시간마다 합성·측정한다."),
      ("리드 최적화", "LEAD OPTIMIZATION", 24, 5.0, CYA, "결합력·독성·용해도를 한 루프에서 함께 재고, 다음 96개 설계에 바로 반영한다.")]
for m in (0, 12, 30, 54):
    text(s, X0 + m * US - (0.9 if m == 54 else 0), 2.33, 0.9, 0.22, P(f"{m}개월" if m == 54 else str(m), S(LBL, 8.5, LAV2), a="r" if m == 54 else "l"))
text(s, MX, 2.68, 2.0, 0.62, [P("업계 평균", S("bold", 12, WHITE)), P("중앙값 · 2019–26 · 312건", S("reg", 8.5, LAV2))], anchor="m")
text(s, MX, 3.53, 2.0, 0.62, [P("헬리오라 파운드리", S("bold", 12, WHITE)), P("PCC 도출 3건 평균", S("reg", 8.5, LAV2))], anchor="m")
xa = xb = X0
for nm, en, a, b_, col, _ in SG:
    wa, wb = a * US, b_ * US
    sa = box(s, xa, 2.7, wa - 0.04, 0.6, fill=WHITE, line=WHITE, lw=0.75,
             paras=P([(nm + "  ", S("bold", 11, WHITE)), (f"{a}개월", S(LBL, 10, LAV))]), anchor="m", inset=0.14)
    set_fill(sa, WHITE, alpha=0.08)
    line_alpha(sa, 0.3)
    box(s, xa, 2.7, wa - 0.04, 0.05, fill=col)
    box(s, xb, 3.55, wb - 0.03, 0.6, fill=col)
    xa += wa
    xb += wb
text(s, xb + 0.18, 3.42, 1.5, 0.8, P([("9", S(DISP9, 34, GLO)), ("개월", S("xbold", 14, GLO))]), anchor="m")
text(s, xb + 1.45, 3.62, 2.4, 0.45, P("업계 평균의 1/6", S("semi", 11, LAV)), anchor="m")
line(s, X0 + 9 * US, 2.58, X0 + 9 * US, 4.3, GLO, 1, dash="dash")
text(s, X0 + 9 * US + 0.1, 4.22, 6.0, 0.3, P("9개월 시점 — 업계 평균은 아직 타깃 검증 12개월의 75% 지점", S("reg", 9.5, LAV)))
for j, (nm, en, a, b_, col, ds) in enumerate(SG):
    y = 4.75 + j * 0.62
    line(s, MX, y, R, y, HAIR, 0.75)
    text(s, MX, y + 0.1, 2.0, 0.45, [P(nm, S("bold", 12, WHITE)), P(en, S(LBL, 7.5, LAV2, spc=1.2))])
    text(s, X0, y + 0.1, 2.6, 0.42, P([(str(a), S(DISP8, 20, LAV2)), ("  →  ", S(ARB7, 13, LAV2)), (f"{b_:.1f}", S(DISP8, 20, WHITE)), (" 개월", S("semi", 10, LAV))]))
    text(s, 5.65, y + 0.13, 1.1, 0.4, P(f"{a / b_:.1f}×", S(DISP8, 16, col if col != BLU else BLT)))
    text(s, 6.9, y + 0.1, 5.53, 0.48, P(ds, S("reg", 10.5, LAV), ls=1.3))
line(s, MX, 4.75 + 3 * 0.62, R, 4.75 + 3 * 0.62, HAIR, 0.75)
foot(s, "업계 평균은 단계별 기간 중앙값(합 54개월). 헬리오라는 HLR-101·118·204의 단계별 평균(합 9.0개월).", "헬리오라 리서치(가상), 헬리오라 프로그램 기록")

# 09 한 문장
s = D.slide(L_FULL, notes=N(L_FULL, "한 문장 임팩트 장. 비비드 4정점 그라디언트 위에 64pt 문장 세 줄만 둔다. 오른쪽 동심원은 '루프'를 뜻하는 배경 기하이고 글로우 점은 위치만 바꿔 쓴다. "
                                     "문장은 줄당 13자 안팎으로 끊고, 인용이면 아래 출처 줄을 남긴다."))
bg(s, grad=[(0, VIO), (0.4, MAG), (0.75, BLU), (1, CYA)], angle=35)
ccx, ccy = 11.9, 3.9
for d_, lw_, a_ in [(10.8, 0.75, 0.14), (9.0, 0.75, 0.22), (7.2, 26, 0.13), (5.4, 0.75, 0.3), (3.6, 0.75, 0.2)]:
    rg = box(s, ccx - d_ / 2, ccy - d_ / 2, d_, d_, line=WHITE, lw=lw_, shape="oval")
    line_alpha(rg, a_)
gx, gy = ccx + 3.6 * math.cos(math.radians(125)), ccy + 3.6 * math.sin(math.radians(125))
glow_dot(s, gx, gy, d=0.22, ring=0.6)
text(s, 0.9, 1.15, 8, 0.3, P("HELIORA FOUNDRY  —  OPERATING PRINCIPLE", S(LBL, 10, WHITE, spc=3)))
text(s, 0.9, 1.6, 11.2, 3.6, P("모델이 설계하고,\n로봇이 검증하고,\n데이터가 모델을 가르친다.", S(DISP9, 64, WHITE, spc=-2.5), ls=1.05))
line(s, 0.9, 5.45, 1.9, 5.45, WHITE, 1.25)
text(s, 0.9, 5.6, 6, 0.6, [P("한도윤  ·  헬리오라 공동창업자 겸 CTO", S("semi", 12, WHITE)), P("FRONTIER DAY 2027 기조연설에서", S("reg", 10, mix(MAG, WHITE, .8)))])
pageno(s)

# 10 사이클 링 — 72시간
s = D.slide(L_BODY, notes=N(L_BODY, "시간 비례 사이클. 링의 호 길이가 단계별 시간(6·30·24·12시간 = 72시간)에 비례하고, 바깥 눈금 72개가 1시간씩이다. "
                                     "시간을 바꾸면 블록 호의 시작·끝 각도(12시 = 270°, 시계 방향, 값 = 각도 × 0.6)를 다시 계산하고, 오른쪽 행 숫자와 아래 등식을 맞춘다."))
chrome(s, 1)
set_title(s, "72시간 루프 하나가 96개 분자를 설계하고, 만들고, 재고,\n다시 배운다")
rcx, rcy, RO, RT = 3.35, 4.5, 1.8, 0.42
CYC = [("DESIGN", "설계", 6, MAG, "HX-3가 타깃 구조와 이전 루프 데이터를 읽고 후보 96개를 설계한다."),
       ("MAKE", "합성", 30, BLU, "로봇 합성 셀 24기가 96개를 병렬로 합성·정제한다."),
       ("TEST", "측정", 24, CYA, "결합력·독성·용해도 3종 분석을 한 플레이트에서 끝낸다."),
       ("LEARN", "학습", 12, GLO, "측정값 288개를 HX-3에 재학습시켜 다음 설계를 바꾼다.")]
for k in range(72):
    ang = math.radians(270 + k * 5)
    r2 = RO + (0.3 if k % 6 == 0 else 0.2)
    ln_ = line(s, rcx + (RO + 0.09) * math.cos(ang), rcy + (RO + 0.09) * math.sin(ang), rcx + r2 * math.cos(ang), rcy + r2 * math.sin(ang), WHITE, 0.75)
    line_alpha(ln_, 0.6 if k % 6 == 0 else 0.28)
a0 = 270.0
for en, ko, hrs, col, _ in CYC:
    a1 = a0 + hrs * 5
    box(s, rcx - RO, rcy - RO, 2 * RO, 2 * RO, fill=col, shape="arc", adj=[((a0 + 1.2) % 360) * 0.6, ((a1 - 1.2) % 360) * 0.6, RT / (2 * RO)])
    mid = math.radians((a0 + a1) / 2)
    lx, ly = rcx + 2.38 * math.cos(mid), rcy + 2.38 * math.sin(mid)
    lx = max(lx, MX + 0.65)
    text(s, lx - 0.65, ly - 0.15, 1.3, 0.3, P([(en + " ", S(LBL, 8.5, col if col != BLU else BLT, spc=1.2)), (f"{hrs}h", S(ARB7, 10, WHITE))], a="c"), anchor="m")
    a0 = a1
text(s, rcx - 1.0, rcy - 0.72, 2.0, 1.0, P("72", S(DISP9, 66, WHITE, spc=-2), a="c"), anchor="m", check=False)
text(s, rcx - 1.0, rcy + 0.22, 2.0, 0.25, P("HOURS / LOOP", S(LBL, 8.5, LAV, spc=2.5), a="c"))
for j, (en, ko, hrs, col, ds) in enumerate(CYC):
    y = 2.45 + j * 0.82
    line(s, 6.4, y, R, y, HAIR, 0.75)
    c2 = col if col != BLU else BLT
    text(s, 6.4, y + 0.14, 1.15, 0.55, P([(f"{hrs:02d}", S(DISP8, 26, c2, spc=-0.5)), ("h", S(ARB7, 12, c2))]))
    text(s, 7.65, y + 0.12, 4.78, 0.28, P([(en, S(LBL, 8.5, c2, spc=2)), ("   " + ko, S("bold", 12, WHITE))]))
    text(s, 7.65, y + 0.43, 4.78, 0.36, P(ds, S("reg", 10.5, LAV)))
line(s, 6.4, 5.83, R, 5.83, WHITE, 0.75)
text(s, 6.4, 5.93, 6.03, 0.42, P([("9개월", S(DISP8, 18, GLO)), ("  =  ", S(ARB7, 13, LAV)), ("90", S(DISP8, 18, WHITE)), (" 루프  ×  ", S("semi", 11, LAV)),
                                 ("96", S(DISP8, 18, WHITE)), (" 분자  =  ", S("semi", 11, LAV)), ("8,640", S(DISP8, 18, WHITE)), (" 분자", S("semi", 11, LAV))]))
text(s, 6.4, 6.36, 6.03, 0.25, P("프로그램 하나가 전임상 후보에 닿기까지 실제로 합성하고 측정하는 분자 수 (270일 ÷ 72시간 = 90루프)", S("reg", 9, LAV2)))
foot(s, "단계별 시간은 2026년 하반기 루프 1,140회 평균. 측정값 288개 = 분자 96개 × 분석 3종.", "헬리오라 파운드리 운영 로그(가상)")

# 11 분할 — 벤치마크 막대
s = D.slide(L_SPLIT, notes=N(L_SPLIT, "분할 색면 장. 왼쪽 그라디언트 색면은 레이아웃에 고정돼 있고, 거기에 핵심 숫자 하나를 크게 둔다. 오른쪽은 네이티브 가로 막대이며 막대 끝 색이 값의 강도를 뜻한다(낮음 바이올렛 → 높음 시안). "
                                       "데이터를 바꾸면 각 점의 그라디언트 끝색을 ramp(값/최댓값)으로 다시 지정한다."))
chrome(s, 1, x0=5.55)
set_title(s, "HX-3가 설계한 분자는 4개 중 1개 가까이가\n실제로 표적에 붙는다", size=26, w=6.883, h=1.15, spc=-0.8, ls=1.08)
text(s, 0.6, 0.85, 4, 0.3, P("BENCHMARK  ·  HIT RATE", S(LBL, 9, WHITE, spc=2.6)))
text(s, 0.42, 2.0, 4.5, 2.1, P([("23.6", S(DISP9, 128, WHITE, spc=-5)), ("%", S(DISP8, 50, WHITE))], ls=0.9), check=False, wrap=False)
text(s, 0.6, 4.2, 3.9, 0.35, P("HX-3 실험 검증 적중률", S("bold", 15, WHITE)))
text(s, 0.6, 4.62, 3.85, 0.9, P("공개 최고 모델(9.4%)의 2.5배. 설계한 분자 1,920개 중 453개가 1μM 이하에서 결합했다.", S("reg", 11.5, mix(MAG, WHITE, .85)), ls=1.4))
line(s, 0.6, 6.42, 1.6, 6.42, WHITE, 1)
text(s, 0.6, 6.52, 4.1, 0.25, P("n = 1,920 분자  ·  12 타깃  ·  블라인드", S(LBL, 8.5, WHITE, spc=1.4)))
BM = [("HX-3 · 헬리오라", 23.6), ("HX-2 · 헬리오라(2025)", 14.5), ("공개 모델 B", 9.4), ("공개 모델 A", 6.8), ("물리 기반 가상 스크리닝", 2.1)]
text(s, 5.55, 2.28, 6.88, 0.3, P([("실험 검증 적중률, 모델별", S("semi", 11, WHITE)), ("  (%, 설계 분자 중 IC50 ≤ 1μM 비율)", S("reg", 9.5, LAV))]))
cd = CategoryChartData()
cd.categories = [b_[0] for b_ in BM]
cd.add_series("적중률", [b_[1] for b_ in BM], number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(5.55), E(2.65), E(6.88), E(3.95), cd).chart
chart_base(ch, 10, LAV, plot_layout=(0.31, 0.03, 0.6, 0.94))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 28, 0
axis_style(ch.category_axis, LAV, 10.5, line=HAIR)
ch.category_axis.reverse_order = True
pl_ = ch.plots[0]
pl_.gap_width = 48
ser = pl_.series[0]
for i, (_, v) in enumerate(BM):
    end = GLO if i == 0 else ramp(v / 23.6)
    chart_grad(ser.points[i].format, [(0, mix(VIO, WHITE, .1)), (1, end)], angle=0)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(12), rgb(WHITE), FACE[ARB7][0]
pdl = ser.points[0].data_label
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
pdl.font.size, pdl.font.bold, pdl.font.color.rgb, pdl.font.name = Pt(16), True, rgb(GLO), FACE[ARB7][0]
chart_fonts(ch)
foot(s, "적중률 = 설계 분자 중 IC50 1μM 이하 결합 확인 비율. 12개 타깃 × 160개 = 1,920개, 외부 CRO 블라인드 측정(2026.11). 453/1,920 = 23.6%.",
     "헬리오라 벤치마크 리포트 v3(가상)", x=5.55, w=6.4)

# 12 히어로 차트 — 처리량 80배
s = D.slide(L_FULL, notes=N(L_FULL, "히어로 차트. 슬라이드 전체가 네이티브 세로 막대 차트이고, 막대 위를 지나는 스펙트럼 궤적 리본이 성장 곡선을 그린다. 지수 성장이라 비어 있는 좌상단에 제목을 둔다. "
                                     "데이터를 바꾸면 리본 꼭짓점(막대 꼭대기 − 0.62in)과 실적/전망 점선, ×80 주석을 bar_geom 좌표로 다시 계산한다."))
HY = ["2024", "2025", "2026", "2027E", "2028E", "2029E", "2030E"]
HV = [150, 400, 1000, 2100, 4000, 7200, 12000]
hx_, hy_, hw_, hh_ = 0.6, 0.55, 12.13, 6.2
hpl = (0.02, 0.06, 0.96, 0.84)
hc, hbw, hvy, (HX0, HY0, HW0, HH0) = bar_geom(hx_, hy_, hw_, hh_, hpl, 7, 38, 13500)
cd = CategoryChartData()
cd.categories = HY
cd.add_series("주간 폐루프 실험", HV, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(hx_), E(hy_), E(hw_), E(hh_), cd).chart
chart_base(ch, 11, LAV, plot_layout=hpl)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 13500, 0
axis_style(ch.category_axis, LAV, 11, line=HAIR, face=LBL)
pl_ = ch.plots[0]
pl_.gap_width = 38
ser = pl_.series[0]
for i in range(7):
    c = ramp(i / 6) if i < 6 else GLO
    if i < 3:
        chart_grad(ser.points[i].format, [(0, c), (1, VIO)], angle=90)
    else:
        chart_grad(ser.points[i].format, [(0, c, 0.9), (1, VIO, 0.35)], angle=90)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(12), rgb(WHITE), FACE[ARB7][0]
pdl = ser.points[6].data_label
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
pdl.font.size, pdl.font.bold, pdl.font.color.rgb, pdl.font.name = Pt(18), True, rgb(GLO), FACE[ARB7][0]
chart_fonts(ch)
lv = [math.log(v) for v in HV]
cl, ths = [], []
for j in range(0, 151):
    uu = -0.6 + 7.5 * j / 150
    k = min(max(int(math.floor(uu)), 0), 5)
    lvv = lv[k] + (lv[k + 1] - lv[k]) * (uu - k)
    yy = hvy(math.exp(lvv)) - 0.74
    cl.append((hc(uu), yy))
    ths.append(0.05 + 0.3 * (j / 150))
band(s, cl, ths, [(0, VT), (0.4, MAG), (0.75, BLU), (1, GLO)], angle=0)
glow_dot(s, hc(6), hvy(12000) - 0.74, d=0.18, ring=0.42)
xd = HX0 + 3 * HW0 / 7
dln = line(s, xd, 3.9, xd, HY0 + HH0, WHITE, 0.75, dash="dash")
line_alpha(dln, 0.45)
text(s, xd - 0.9, 3.92, 0.82, 0.2, P("실적", S(LBL, 8, LAV, spc=1.5), a="r"))
text(s, xd + 0.08, 3.92, 0.82, 0.2, P("전망", S(LBL, 8, LAV, spc=1.5)))
text(s, 0.9, 0.75, 6.5, 0.28, P("HERO EXHIBIT  ·  CLOSED-LOOP THROUGHPUT", S(LBL, 9, GLO, spc=2.6)))
text(s, 0.9, 1.08, 6.6, 1.65, P("주간 폐루프 실험,\n6년 만에 80배", S(DISP8, 48, WHITE, spc=-2), ls=1.0))
text(s, 0.9, 2.82, 5.4, 0.7, P("2024년 주 150건에서 2030년 주 12,000건으로. 웻랩 2호(2028)와 3호(2029)가 곡선을 받친다.", S("reg", 13, LAV), ls=1.4))
text(s, 8.55, 0.62, 2.4, 1.0, [P([("×", S(DISP8, 30, GLO)), ("80", S(DISP9, 54, GLO, spc=-2))], ls=0.9), P("연평균 +108%  ·  2024 → 2030E", S(LBL, 8, LAV, spc=1))], check=False)
foot(s, "폐루프 실험 = 설계·합성·측정을 한 번 마친 분자 수, 주간 평균. 2027E 이후는 웻랩 증설 계획 기준. 연평균 = (12,000/150)^(1/6) − 1 = 107.6%.",
     "헬리오라 파운드리 운영 데이터·사업계획(가상)", y=6.92, w=9.5)
pageno(s)

divider(2, "2030년까지의 길", "HX-3에서 HX-5로, 웻랩 1곳에서 3곳으로, 임상 후보 1개에서 10개로.",
        [("14", "모델·플랫폼·파이프라인 로드맵"), ("15", "프로그램 6개 현황")], [(0, VIO), (0.5, BLU), (1, CYA)], 130, 6.5, 0.9, False, 0.82,
        "섹션 간지. 궤적이 0.82까지 자라 화면 오른쪽을 가로지른다. 배경은 바이올렛→블루→시안. 제목·결론은 플레이스홀더, 쪽 목록은 텍스트만 교체한다.")

# 14 로드맵 — 3트랙
s = D.slide(L_BODY, notes=N(L_BODY, "3트랙 로드맵. 연도 축(1년 = 1.614in) 위에 모델(간트 막대)·플랫폼(마일스톤)·파이프라인(계단 막대) 세 문법을 쌓는다. 막대 색은 시간 위치의 스펙트럼 색이라 트랙 전체가 하나의 램프로 읽힌다. "
                                     "일정을 바꾸면 x = 2.75 + (연도 − 2025) × 1.614로 다시 계산하고 NOW 선을 발표일로 옮긴다."))
chrome(s, 2)
set_title(s, "2027년 9월 첫 후보가 임상에 들어가고,\n2030년 임상 프로그램은 10개가 된다")
RX0, RY = 2.75, (R - 2.75) / 6


def xr(yv):
    return RX0 + (yv - 2025) * RY


for i in range(7):
    x = xr(2025 + i)
    ln_ = line(s, x, 2.62, x, 6.5, WHITE, 0.5)
    line_alpha(ln_, 0.14)
    if i < 6:
        text(s, x + 0.08, 2.3, 1.2, 0.28, P(str(2025 + i), S(ARB7, 12, WHITE)))
for j, (en, ko) in enumerate([("MODEL", "파운데이션 모델"), ("PLATFORM", "자동화 웻랩"), ("PIPELINE", "임상 프로그램")]):
    y = [2.98, 4.05, 5.15][j]
    text(s, MX, y, 1.8, 0.55, [P(en, S(LBL, 8.5, LAV, spc=2.2)), P(ko, S("bold", 12, WHITE))])
    if j:
        ln_ = line(s, MX, y - 0.14, R, y - 0.14, WHITE, 0.5)
        line_alpha(ln_, 0.14)
TS = lambda yv: (yv - 2025) / 6
for nm, a, b_, sub in [("HX-2", 2025.0, 2026.42, "38억 파라미터"), ("HX-3", 2026.42, 2028.17, "120억 · 단백질-분자 공동 임베딩"),
                       ("HX-4", 2028.17, 2029.67, "멀티모달 · 세포 이미지"), ("HX-5", 2029.67, 2031.0, "자율 설계 에이전트")]:
    b = box(s, xr(a), 3.02, xr(b_) - xr(a) - 0.04, 0.36, fill=WHITE, paras=P(nm, S(DISP8, 11, WHITE)), anchor="m", inset=0.1)
    set_fill(b, grad=[(0, ramp(TS(a))), (1, ramp(TS(b_)))], angle=0)
    text(s, xr(a) + 0.02, 3.45, xr(b_) - xr(a) - 0.06, 0.25, P(sub, S("reg", 9, LAV)))
ln_ = line(s, xr(2025), 4.3, R, 4.3, WHITE, 1)
line_alpha(ln_, 0.3)
for yv, nm, sub in [(2026.17, "웻랩 1호 · 마곡", "로봇 합성 셀 24기"), (2028.0, "웻랩 2호 · 송도", "누적 64기"), (2029.5, "웻랩 3호 · 오송", "누적 120기")]:
    box(s, xr(yv) - 0.1, 4.2, 0.2, 0.2, fill=ramp(TS(yv)), shape="diamond")
    text(s, xr(yv) - 0.1, 4.48, 1.9, 0.48, [P(nm, S("bold", 10.5, WHITE)), P(sub, S("reg", 9, LAV))])
base = 6.45
for yv, n in [(2027.75, 1), (2028, 3), (2029, 6), (2030, 10)]:
    x1 = xr(2028 if yv == 2027.75 else yv + 1)
    hgt = 0.105 * n
    b = box(s, xr(yv) + 0.02, base - hgt, x1 - xr(yv) - 0.04, hgt, fill=WHITE)
    c = ramp(TS(yv + 0.5)) if n < 10 else GLO
    set_fill(b, grad=[(0, c, 0.95), (1, c, 0.2)], angle=90)
    text(s, xr(yv) + 0.02, base - hgt - 0.42, 1.0, 0.4, P(str(n), S(DISP8, 16 if n < 10 else 20, WHITE if n < 10 else GLO)), anchor="b")
text(s, xr(2025), 5.98, xr(2027.29) - xr(2025) - 0.14, 0.45, [P("HLR-101 첫 임상 1상 진입 2027.09", S("semi", 10.5, WHITE), a="r"), P("막대 = 연말 기준 임상 프로그램 수", S("reg", 9, LAV), a="r")])
xn = xr(2027.29)
line(s, xn, 2.62, xn, 6.5, GLO, 1.25)
text(s, xn + 0.07, 2.64, 1.3, 0.22, P("NOW  2027.04", S(ARB7, 8, GLO, spc=1.4)))
foot(s, "2027.04 기준 계획. 임상 프로그램 수는 각 연말 기준, 자체와 파트너 합산(2030년 자체 4 · 파트너 6).", "헬리오라 사업계획 2027–2030(가상)")

# 15 표 — 파이프라인
s = D.slide(L_BODY, notes=N(L_BODY, "네이티브 표 + 진행 막대 오버레이. 단계 4칸(히트·리드·전임상·1상)은 비워 두고, 그 위에 진행 막대(끝색 = 진행 정도의 스펙트럼 색)와 현재 위치 점을 얹는다. "
                                     "행을 바꾸면 막대 길이 = 단계 수 × 0.9in로 다시 계산하고, 강조 행(맨 먼저 임상에 들어가는 프로그램)만 음영과 글로우 시안 ID를 쓴다."))
chrome(s, 2)
set_title(s, "6개 프로그램 중 3개가 평균 9.0개월 만에 전임상 후보에 닿았다")
COLW = [1.25, 1.75, 1.05, 1.05, 0.9, 0.9, 0.9, 0.9, 1.75, 1.083]
TY = 1.9
tb = Table(s, MX, TY, COLW, [0.5] + [0.56] * 6)
HD = ["프로그램", "적응증", "모달리티", "설계 기간", "히트 발굴", "리드 최적화", "전임상", "임상 1상", "다음 마일스톤", "권리"]
for c, h in enumerate(HD):
    tb.cell(0, c, P(h, S("semi", 9, LAV)), anchor="b", mb=0.08)
PIPE = [("HLR-101", "특발성 폐섬유증", "저분자", "8.5", True, 3.0, "2027.09", "임상 1상 진입", "자체"),
        ("HLR-118", "고형암 (KRAS G12D)", "저분자", "9.0", True, 2.6, "2028.03", "임상 1상 진입", "자체"),
        ("HLR-204", "알츠하이머 (타우)", "펩타이드", "9.5", True, 2.3, "2028.06", "임상 1상 진입", "공동(A)"),
        ("HLR-231", "대사이상 지방간염", "저분자", "6.0", False, 1.7, "2027.10", "후보(PCC) 확정", "공동(B)"),
        ("HLR-305", "자가면역 (IL-23R)", "마크로사이클", "4.5", False, 1.35, "2028.01", "후보(PCC) 확정", "자체"),
        ("HLR-342", "희귀 근육병", "저분자", "2.0", False, 0.6, "2027.08", "리드 확정", "공동(C)")]
for r, (pid, ind, mod, dur, done, prog, md, mt, rt) in enumerate(PIPE, start=1):
    hi = r == 1
    tb.cell(r, 0, P(pid, S(DISP8, 12, GLO if hi else WHITE)))
    tb.cell(r, 1, P(ind, S("med", 11, WHITE)))
    tb.cell(r, 2, P(mod, S("reg", 10.5, LAV)))
    tb.cell(r, 3, P([(dur, S(ARB7, 12, WHITE if done else LAV2)), ("개월" if done else "개월 경과", S("reg", 9, LAV if done else LAV2))]))
    tb.cell(r, 8, P([(md + "  ", S(LBL, 9.5, GLO if hi else LAV)), (mt, S("reg", 10.5, WHITE))]))
    tb.cell(r, 9, P(rt, S("reg", 10.5, LAV)))
    if hi:
        for c in range(10):
            tb.fill(r, c, ROW)
for r in range(0, 7):
    tb.hline(r, LAV2 if r == 0 else HAIR, 0.75 if r == 0 else 0.5)
tb.finalize()
sx = MX + sum(COLW[:4])
for r, row in enumerate(PIPE, start=1):
    x, y, w, h = tb.cell_xy(r, 4)
    yc = y + h / 2
    trk = box(s, sx + 0.06, yc - 0.035, 3.6 - 0.12, 0.07, fill=WHITE)
    set_fill(trk, WHITE, alpha=0.1)
    pw = row[5] * 0.9 - 0.06
    b = box(s, sx + 0.06, yc - 0.05, pw, 0.1, fill=WHITE)
    set_fill(b, grad=[(0, VT), (1, ramp(row[5] / 3.0) if r > 1 else GLO)], angle=0)
    box(s, sx + 0.06 + pw - 0.08, yc - 0.08, 0.16, 0.16, fill=GLO if r == 1 else WHITE, shape="oval")
for k in range(1, 4):
    xx = sx + k * 0.9
    ln_ = line(s, xx, TY + 0.55, xx, TY + 0.5 + 0.56 * 6, WHITE, 0.5, dash="dash")
    line_alpha(ln_, 0.18)
text(s, MX, TY + 3.98, 11.5, 0.3, P("설계 기간 = 타깃 확정부터 전임상 후보(PCC) 도출까지. 진행 중인 프로그램은 경과 기간(회색). 완료 3건 평균 (8.5 + 9.0 + 9.5) / 3 = 9.0개월.", S("reg", 9, LAV2)))
foot(s, "2027.04 기준. 공동(A·B·C)은 가상 파트너사와의 공동개발 계약, 권리 표기는 한국·미국 기준.", "헬리오라 파이프라인 현황(가상)")

divider(3, "파이프라인이\n매출이 된다", "2030년 매출 4,800억 원. 그중 62%를 자체 파이프라인의 라이선스와 로열티가 만든다.",
        [("17", "매출 구성 2026–2030E"), ("18", "파트너십")], [(0, mix(BLU, BLACK, .35)), (0.55, BLU), (1, CYA)], 120, 6.3, -1.5, True, 1.0,
        "섹션 간지(마지막 섹션). 궤적이 끝까지 자라 오른쪽 위로 빠져나간다. 배경은 램프의 마지막 구간(블루→시안). 제목이 두 줄이면 결론 플레이스홀더를 아래로 0.8in 내린다.", th_=1.9, py=5.75)
s_last = D.prs.slides[-1]
for ph in s_last.placeholders:
    if ph.placeholder_format.idx == 1:
        ph.left, ph.top, ph.width, ph.height = E(0.9), E(4.4), E(4.9), E(1.1)
    elif ph.placeholder_format.type in T_TITLE:
        ph.left, ph.top, ph.width, ph.height = E(0.9), E(2.2), E(5.8), E(1.9)

# 17 누적 막대 + 도넛 — 매출
s = D.slide(L_BODY, notes=N(L_BODY, "매출 구성 장. 왼쪽은 네이티브 누적 세로 막대(아래부터 플랫폼·파트너·자체 = 바이올렛·마젠타·시안, 강도가 위로 갈수록 세진다), 오른쪽은 2030E 구성 도넛이다. "
                                     "합계 라벨과 CAGR 주석은 도형이라 데이터를 바꾸면 bar_geom 좌표로 다시 놓는다. 도넛 비율과 아래 목록 숫자는 막대의 2030E 값과 같아야 한다."))
chrome(s, 3)
set_title(s, "2030년 매출 4,800억 원, 그중 62%를 자체 파이프라인이 만든다")
RY_ = ["2026", "2027E", "2028E", "2029E", "2030E"]
PLAT, PART, OWN = [120, 180, 260, 360, 480], [60, 200, 540, 940, 1344], [0, 40, 300, 1300, 2976]
TOT = [a + b_ + c for a, b_, c in zip(PLAT, PART, OWN)]
SCOL = [VT, MAG, CYA]
text(s, MX, 1.72, 4.0, 0.3, P([("매출 구성, 2026–2030E", S("semi", 11, WHITE)), ("  (억 원)", S("reg", 9.5, LAV))]))
lx = 4.6
for nm, c in zip(["플랫폼 구독", "파트너 공동개발", "자체 파이프라인"], SCOL):
    box(s, lx, 1.81, 0.11, 0.11, fill=c)
    text(s, lx + 0.17, 1.74, 1.4, 0.25, P(nm, S("reg", 9.5, LAV)))
    lx += 1.32
cd = CategoryChartData()
cd.categories = RY_
for nm, vals in [("플랫폼 구독", PLAT), ("파트너 공동개발", PART), ("자체 파이프라인", OWN)]:
    cd.add_series(nm, vals, number_format='#,##0')
rx, ry, rw, rh = 0.9, 2.15, 7.7, 4.55
rpl = (0.02, 0.1, 0.96, 0.8)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(rx), E(ry), E(rw), E(rh), cd).chart
chart_base(ch, 10, LAV, plot_layout=rpl)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 5400, 0
axis_style(ch.category_axis, LAV, 11, line=HAIR, face=LBL)
pl_ = ch.plots[0]
pl_.gap_width, pl_.overlap = 55, 100
for sr_, c in zip(pl_.series, SCOL):
    fill_of(sr_.format, c, line=D1, lw=1)
chart_fonts(ch)
rc, rbw, rvy, _ = bar_geom(rx, ry, rw, rh, rpl, 5, 55, 5400)
for i, t in enumerate(TOT):
    last = i == 4
    text(s, rc(i) - 0.8, rvy(t) - (0.42 if last else 0.32), 1.6, 0.4 if last else 0.3,
         P(f"{t:,}", S(DISP8 if last else ARB7, 18 if last else 12, GLO if last else WHITE), a="c"), anchor="b")
text(s, 1.15, 2.55, 3.4, 1.2, [P("+127%", S(DISP9, 30, GLO, spc=-1)), P("연평균, 2026 → 2030E (180억 → 4,800억 원)", S("reg", 9.5, LAV))])
text(s, 9.15, 1.72, 3.28, 0.3, P("2030E 매출 구성", S("semi", 11, WHITE)))
cd = CategoryChartData()
cd.categories = ["자체 파이프라인", "파트너 공동개발", "플랫폼 구독"]
cd.add_series("2030E", [2976, 1344, 480], number_format='#,##0')
dx_, dy_, dd = 9.35, 2.2, 2.9
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dx_), E(dy_), E(dd), E(dd), cd).chart
chart_base(ch, 9, LAV, plot_layout=(0.03, 0.03, 0.94, 0.94))
hs = ch._chartSpace.find(".//" + qn("c:holeSize"))
if hs is not None:
    hs.set("val", "66")
for i, c in enumerate([CYA, MAG, VT]):
    fill_of(ch.plots[0].series[0].points[i].format, c, line=D1, lw=2)
chart_fonts(ch)
text(s, dx_, dy_ + dd / 2 - 0.5, dd, 0.62, P("62%", S(DISP9, 36, WHITE, spc=-1), a="c"), anchor="m", check=False)
text(s, dx_, dy_ + dd / 2 + 0.1, dd, 0.3, P("자체 파이프라인", S("reg", 9.5, LAV), a="c"))
for j, (nm, v, pct, c) in enumerate([("자체 파이프라인", "2,976", "62%", CYA), ("파트너 공동개발", "1,344", "28%", MAG), ("플랫폼 구독", "480", "10%", VT)]):
    y = 5.35 + j * 0.42
    line(s, 9.15, y, R, y, HAIR, 0.5)
    box(s, 9.15, y + 0.15, 0.11, 0.11, fill=c)
    text(s, 9.34, y + 0.07, 1.7, 0.28, P(nm, S("reg", 10, WHITE)))
    text(s, 10.9, y + 0.06, 1.53, 0.3, P([(v + "억  ", S(ARB7, 11, WHITE)), (pct, S(LBL, 9.5, LAV))], a="r"))
foot(s, "2026은 실적, 이후는 계획. 자체 파이프라인 = 기술이전 선급·마일스톤·로열티. 연평균 = (4,800/180)^(1/4) − 1 = 127%.", "헬리오라 사업계획 2027–2030(가상)")

# 18 마무리
s = D.slide(L_FULL, notes=N(L_FULL, "마무리. 표지와 같은 궤적을 뒤집어 쓴다 — 비비드 4정점 배경 위에 딥 바이올렛 리본. 제목과 연락처만 바꾼다. "
                                     "끝점의 글로우 점과 라벨은 '다음 행동'을 가리키는 자리다."))
bg(s, grad=[(0, VIO), (0.38, MAG), (0.72, BLU), (1, CYA)], angle=135)
echo(s, 0, 1, [0.17 * j for j in range(1, 8)], D1, [0.4 - 0.05 * j for j in range(7)])
ribbon(s, 0, 1, [(0, D1, 0.35), (0.5, D1, 0.85), (1, D1)])
ex, ey, _, _ = traj(0.86)
glow_dot(s, ex, ey, d=0.24, ring=0.62)
line(s, ex, ey - 0.34, ex, 1.0, GLO, 0.75)
text(s, ex - 2.72, 0.72, 2.6, 0.55, [P("NEXT", S(ARB7, 9, GLO, spc=2.2), a="r"), P("다음 90번의 루프", S("semi", 11, WHITE), a="r")])
text(s, 0.9, 0.85, 7, 0.3, P([("THANK YOU", S(DISP8, 10, WHITE, spc=3)), ("     Q&A", S(LBL, 10, WHITE, spc=3))]))
text(s, 0.9, 1.3, 7.6, 2.1, P("다음 9개월을\n함께 설계합니다", S(DISP9, 60, WHITE, spc=-2.5), ls=1.0))
text(s, 0.9, 3.55, 5.9, 0.9, P("후보 물질 공동 설계, HX-3 플랫폼 접근, 웻랩 공동 운영 — 세 가지 방식으로 파트너를 찾는다.", S("reg", 15, WHITE), ls=1.4))
line(s, 0.9, 5.75, 1.9, 5.75, WHITE, 1.25)
text(s, 0.9, 5.88, 6.5, 0.6, [P("partnering@heliora.example", S(LBL, 13, WHITE, spc=0.5)), P("헬리오라 사업개발팀  ·  서울 마곡  ·  FRONTIER DAY 2027.04.15", S("reg", 10, WHITE))])

D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "agenda-spectrum", "big-number", "section-divider-01", "annotated-line", "time-funnel", "section-divider-02",
         "gantt-compare", "statement", "cycle-ring", "split-benchmark", "hero-column-trajectory", "section-divider-03",
         "roadmap-3track", "pipeline-table", "section-divider-04", "stacked-revenue-doughnut", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 12, 3, 10, 11, 4], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warn={len(WARN)}")
