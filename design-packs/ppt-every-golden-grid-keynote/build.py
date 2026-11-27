# -*- coding: utf-8 -*-
"""Every 골든 그리드 키노트 — v5 네이티브 템플릿 빌드.
장르: 가상 디자인 스튜디오 '섹티오'가 가상 서점 체인 '서가온'에 내는 브랜드 리뉴얼 제안(크리에이티브 철학 + 진단 + 시스템 + 실행).
시그니처: 황금 사각형 분할 + 사분원 나선 작도선(작도 = 배치 규칙). 모든 좌표는 φ 분할점에서 나온다."""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from lxml import etree

# ── 비율 · 캔버스 ──────────────────────────────────────────────────────
PHI = (1 + 5 ** 0.5) / 2
W, H = 13.333, 7.5
ML, MR = 0.625, 12.708            # 60px 외곽 여백
CW = MR - ML                      # 12.083
MT, MB = 0.625, 6.417             # 안전 영역 상·하
GX = ML + CW / PHI                # 8.093  큰 블록 | 작은 블록
GX2 = ML + CW / PHI ** 2          # 5.240  38.2 | 61.8
GY = MB - (MB - MT) / PHI         # 2.838  머리 38.2 | 본문 61.8
HB = CW / PHI ** 2                # 4.615  히어로 차트 블록 높이(φ² 직사각형)
HY = MB - HB                      # 1.802
FY = 6.62                         # 바닥 룰
PADX = GX + 0.29                  # 작은 블록 텍스트 시작(21px 패딩)
RX0 = W - H * PHI                 # 1.198  표지·간지 황금 사각형 시작 x(왼쪽 띠 = 여백 칼럼)
CX = RX0 + H / PHI ** 3           # 2.968  S1 안 텍스트 기준선(0.236 분할)

# ── 색 (원본 팩 hex + 같은 계열 명도 단계만) ──────────────────────────────
BG, INK, MUT, GOLD, RULE, DL = "FAFAF8", "161616", "6E6E68", "B5A642", "D8D8D2", "C4C4BE"
G0 = "EDEDE8"   # BG–RULE 사이 톤
G2 = "9A9A94"   # DL–MUT 사이 단계
K1 = "262624"   # 잉크 틴트(다크 장 격자)
K2 = "3A3A36"   # 잉크 틴트(다크 장 보조선)
GOLD_D = "8F8434"

THEME = {"name": "Every Golden Grid", "colors": {
    "dk1": INK, "lt1": BG, "dk2": MUT, "lt2": RULE, "accent1": GOLD, "accent2": MUT,
    "accent3": DL, "accent4": G2, "accent5": RULE, "accent6": GOLD_D, "hlink": GOLD, "folHlink": MUT},
    "major": "Pretendard SemiBold", "minor": "Pretendard"}

# ── 타입: 피보나치 스케일 8·13·21·34·55·89·144·233 (굵기 400/500/600만) ─────
T_KICK = S("med", 8, GOLD, spc=1.6)
T_LBL = S("med", 8, MUT, spc=1.4)
T_LBL_D = S("med", 8, G2, spc=1.4)
T_H = S("semi", 34, INK, spc=-1.2)
T_H_D = S("semi", 34, BG, spc=-1.2)
T_B = S("reg", 13, INK)
T_BM = S("reg", 13, MUT)
T_BD = S("reg", 13, DL)
T_CAP = S("reg", 8, MUT)
T_CAP_D = S("reg", 8, G2)
DECK = "서가온 브랜드 리뉴얼 제안 · SECTIO"

D = Deck(THEME)
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1300")

L_COVER, L_BODY, L_DARK, L_DIV, L_SHOW = "φ1 표지 · 작도", "φ2 본문 · 황금 분할", "φ3 본문 · 다크", "φ4 간지 · 나선", "φ5 쇼피스 · 여백"
D.keep_layouts({0: L_COVER, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_SHOW})
bg(D.prs.slide_master, BG)
for nm in (L_COVER, L_BODY, L_DIV, L_SHOW):
    bg(D.layouts[nm], BG)
bg(D.layouts[L_DARK], INK)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


# ── 기하 헬퍼 ───────────────────────────────────────────────────────────
def golden_squares(x, y, h, n):
    """가로 황금 사각형(h×hφ)을 L→T→R→B 순으로 정사각형 n개로 분할."""
    rx, ry, rw, rh = x, y, h * PHI, h
    out = []
    for i in range(n):
        k = "LTRB"[i % 4]
        if k == "L":
            a = rh; out.append((rx, ry, a, k)); rx += a; rw -= a
        elif k == "T":
            a = rw; out.append((rx, ry, a, k)); ry += a; rh -= a
        elif k == "R":
            a = rh; out.append((rx + rw - a, ry, a, k)); rw -= a
        else:
            a = rw; out.append((rx, ry + rh - a, a, k)); rh -= a
    return out, (rx, ry, rw, rh)


def arc_pts(sq, k=24, t_from=0.0, t_to=1.0):
    sx, sy, a, kind = sq
    cx, cy, t0 = {"L": (sx + a, sy + a, 180), "T": (sx, sy + a, 270), "R": (sx, sy, 0), "B": (sx + a, sy, 90)}[kind]
    pts = []
    for i in range(k + 1):
        t = math.radians(t0 + 90 * (t_from + (t_to - t_from) * i / k))
        pts.append((cx + a * math.cos(t), cy + a * math.sin(t)))
    return pts


def construction(s, x, y, h, n=10, grid=RULE, glw=0.5, arc=GOLD, alw=1.0, mirror=False, eye=GOLD):
    """황금 사각형 작도: 정사각형 분할선 + 연속 사분원 나선 + 눈(eye). 반환 (도형들, 정사각형들, 눈 좌표)."""
    w = h * PHI
    f = (lambda X: 2 * x + w - X) if mirror else (lambda X: X)
    sqs, _ = golden_squares(x, y, h, n)
    shapes, msq = [], []
    for (sx, sy, a, kd) in sqs:
        X = min(f(sx), f(sx + a))
        msq.append((X, sy, a, kd))
        shapes.append(box(s, X, sy, a, a, line=grid, lw=glw))
    pts = []
    for sq in sqs:
        p = arc_pts(sq, 28 if sq[2] > 1.2 else 10)
        pts += [(f(px), py) for px, py in (p if not pts else p[1:])]
    shapes.append(poly(s, pts, line=arc, lw=alw, closed=False))
    _, rem = golden_squares(x, y, h, 40)
    ex, ey = f(rem[0]), rem[1]
    if eye:
        shapes.append(box(s, ex - 0.04, ey - 0.04, 0.08, 0.08, fill=eye, shape="oval"))
    return shapes, msq, (ex, ey)


def chrome_mark(s, x, y, w=0.405, color=GOLD, lw=0.75):
    """크롬 마크: 작은 황금 사각형 + 정사각형 분할 + 사분원."""
    h = w / PHI
    out = [box(s, x, y, w, h, line=color, lw=lw), line(s, x + h, y, x + h, y + h, color, lw)]
    out.append(poly(s, arc_pts((x, y, h, "L"), 16), line=color, lw=lw, closed=False))
    return out


def shelf_mark(s, x, y, R, bar=INK, arc=GOLD, alw=1.0, band="auto"):
    """서가온 책등 마크: 폭 φ⁻³:φ⁻²:φ⁻¹:1 책등 4권, 간격 φ⁻⁴, 높이 = 사분원과 만나는 점."""
    ws = [PHI ** -3, PHI ** -2, PHI ** -1, 1.0]
    gp = PHI ** -4
    u = R / (sum(ws) + 3 * gp)
    cx, cy = x + R, y + R
    xl, bars = x, []
    for wi in ws:
        xr = xl + wi * u
        hh = math.sqrt(max(R * R - (cx - xr) ** 2, 0))
        bars.append((xl, cy - hh, wi * u, hh))
        box(s, xl, cy - hh, wi * u, hh, fill=bar)
        bc = (BG if bar == INK else INK) if band == "auto" else band
        if bc:
            for off in (0.06, 0.10):
                line(s, xl, cy - hh + off * R, xr, cy - hh + off * R, bc, max(0.4, min(1.25, R * 0.32)))
        xl = xr + gp * u
    poly(s, arc_pts((x, y, R, "L"), 32), line=arc, lw=alw, closed=False)
    return {"bars": bars, "u": u, "c": (cx, cy)}


def cross(s, cx, cy, r=0.08, color=MUT, lw=0.5):
    line(s, cx - r, cy, cx + r, cy, color, lw)
    line(s, cx, cy - r, cx, cy + r, color, lw)


def dim_h(s, x1, x2, y, label=None, color=MUT, st=None, above=True, t=0.05, lw=0.5):
    line(s, x1, y, x2, y, color, lw)
    line(s, x1, y - t, x1, y + t, color, lw)
    line(s, x2, y - t, x2, y + t, color, lw)
    if label:
        text(s, (x1 + x2) / 2 - 0.7, y - 0.21 if above else y + 0.05, 1.4, 0.17,
             P(label, st or S("reg", 8, color), a="c"), check=False)


def dot(s, cx, cy, d, fill, line_c=None, lw=0.75):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=fill, line=line_c, lw=lw, shape="oval")


def kick(s, num, en, ko=None, dark=False, x=ML, y=MT, w=8.0):
    runs = [(num, T_KICK), ("   " + en, T_LBL_D if dark else T_LBL)]
    if ko:
        runs.append(("   " + ko, S("med", 8, G2 if dark else MUT)))
    text(s, x, y, w, 0.2, P(runs), check=False)


def title(s, txt, dark=False, w=CW - 0.6, h=1.25):
    para = P(txt, T_H_D if dark else T_H, ls=1.1)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, w, h, label="title")


def src(s, txt, dark=False, w=7.2):
    text(s, ML, 6.70, w, 0.34, P(txt, T_CAP_D if dark else T_CAP, lsp=10.5))


def guides(s, v=GX, dark=False):
    c = K1 if dark else RULE
    line(s, ML, GY, MR, GY, c, 0.5)
    if v:
        line(s, v, GY, v, MB, c, 0.5)


def ph_text(s, idx_types, paras):
    ph = [p for p in s.placeholders if p.placeholder_format.type in idx_types][0]
    fill_tf(ph.text_frame, paras)
    return ph


def mark(s):
    return len(s.shapes._spTree)


def send_back(s, start):
    tree = s.shapes._spTree
    els = list(tree)[start:]
    for i, el in enumerate(els):
        tree.remove(el)
        tree.insert(2 + i, el)


def strip_label(s, txt, x0, x1, color=MUT):
    cxs = (x0 + x1) / 2
    return text(s, cxs - 3.3, 3.6, 6.6, 0.3, P(txt, S("med", 8, color, spc=2.2), a="c"), anchor="m", rot=270, check=False)


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], CX, 3.2, 5.6, 2.75, 89, "semi", INK,
                  spc=-3.5, ls=0.9, anchor="b", prompt="표지 제목\n2줄 · 89pt")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], CX, 6.08, 5.3, 0.6, 13, "reg", MUT,
                  ls=1.4, prompt="한 줄 부제 — 무엇을, 얼마 동안")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.92, CW - 0.6, 1.25, 34, "semi", INK, spc=-1.2, ls=1.1,
                  prompt="결론 한 문장 헤드라인 (34pt · 최대 2줄)")
lo = D.layouts[L_DARK]
for p in _ph(lo, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY):
    p._element.getparent().remove(p._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.92, CW - 0.6, 1.25, 34, "semi", BG, spc=-1.2, ls=1.1,
                  prompt="결론 한 문장 헤드라인 (34pt · 최대 2줄)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], CX, 4.55, 5.4, 0.95, 55, "semi", INK, spc=-2.0, ls=1.0,
                  prompt="장 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], CX, 5.6, 5.0, 0.9, 13, "reg", MUT, ls=1.4,
                  prompt="이 장의 결론 1~2문장")

sc = D.scratch()
# 표지 레이아웃: S2 톤 필드 + 작도 + 비율 라벨 + 왼쪽 띠
COV_SQ, _ = golden_squares(RX0, 0, H, 10)
tf_ = box(sc, COV_SQ[1][0], COV_SQ[1][1], COV_SQ[1][2], COV_SQ[1][2])
set_fill(tf_, grad=[(0, DL), (1, BG)], angle=135)
D.move_to_layout(tf_, L_COVER)
shp, _, COV_EYE = construction(sc, RX0, 0, H, n=10, grid=RULE, glw=0.5, arc=GOLD, alw=1.25)
for sh in shp:
    D.move_to_layout(sh, L_COVER)
r = COV_SQ[0][2]
for (sx, sy, a, kd), lab, dx in zip(COV_SQ[:5], ["1 : 1.618", "0.618", "0.382", "0.236", "0.146"], [0, 0, 0, 1, 0]):
    xx = sx + a - 0.62 if dx else sx + 0.1
    D.move_to_layout(text(sc, xx, sy + 0.1, 0.52 if dx else 0.9, 0.17, P(lab, S("reg", 8, MUT), a="r" if dx else "l"), check=False), L_COVER)
D.move_to_layout(line(sc, COV_SQ[1][0], H / PHI, W, H, G2, 0.5, dash="dash"), L_COVER)
D.move_to_layout(line(sc, COV_SQ[1][0], H, W, 0, G2, 0.5, dash="dash"), L_COVER)
D.move_to_layout(text(sc, COV_SQ[1][0] + 0.29, 3.55, 3.0, 0.2, P("SECTIO AUREA", T_LBL), check=False), L_COVER)
D.move_to_layout(text(sc, COV_SQ[1][0] + 0.29, 3.78, 3.0, 0.42, P("φ = 1.618", S("med", 21, INK, spc=-0.3)), check=False), L_COVER)
D.move_to_layout(strip_label(sc, "SECTIO DESIGN STUDIO   —   PROPOSAL No. SEC-2026-118", 0, RX0), L_COVER)
for sh in chrome_mark(sc, RX0 / 2 - 0.2025, 6.9):
    D.move_to_layout(sh, L_COVER)

# 간지 레이아웃: 같은 작도(톤 필드 없음) + 왼쪽 띠
DIV_SQ = COV_SQ
shp, _, DIV_EYE = construction(sc, RX0, 0, H, n=10, grid=RULE, glw=0.5, arc=GOLD, alw=1.0)
for sh in shp:
    D.move_to_layout(sh, L_DIV)
D.move_to_layout(strip_label(sc, "SEOGAON × SECTIO   —   BRAND RENEWAL PROPOSAL 2027", 0, RX0), L_DIV)

# 본문 레이아웃(라이트·다크): 크롬 마크 + 바닥 룰 + 덱 라벨 + 쪽 번호
for lname, rc, lc, nc in ((L_BODY, RULE, MUT, INK), (L_DARK, K2, MUT, DL)):
    for sh in chrome_mark(sc, MR - 0.405, MT):
        D.move_to_layout(sh, lname)
    D.move_to_layout(line(sc, ML, FY, MR, FY, rc, 0.5), lname)
    D.move_to_layout(text(sc, GX, 6.70, 3.6, 0.2, P(DECK, S("reg", 8, lc)), check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.70, 0.6, 0.2, S("med", 8, nc)), lname)
D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.95, 0.6, 0.2, S("med", 8, MUT)), L_SHOW)

# ── 공통 데이터 (모든 장에서 같은 값) ─────────────────────────────────────
REV_Y = ["2023", "2024", "2025", "2026", "2027E", "2028E", "2029E", "2030E"]
REV = [547, 566, 589, 612, 655, 714, 783, 860]          # 억 원
CAGR_A = (612 / 547) ** (1 / 3) - 1                     # 3.8%
CAGR_B = (860 / 612) ** (1 / 4) - 1                     # 8.9%
AGE_Y = ["2021", "2022", "2023", "2024", "2025", "2026"]
A20 = [33, 30, 27, 24, 21, 19]
A30 = [29, 30, 31, 31, 32, 32]
A40 = [38, 40, 42, 45, 47, 49]
assert all(a + b + c == 100 for a, b, c in zip(A20, A30, A40))
AUD = [("매장 사인·파사드", 42, 31), ("인쇄물 (책갈피·영수증·POP)", 54, 29), ("패키지·쇼핑백", 30, 14),
       ("디지털 (앱·웹·SNS)", 38, 17), ("굿즈", 22, 6)]
assert sum(a[1] for a in AUD) == 186 and sum(a[2] for a in AUD) == 97
BUD = [("매장 사인·인테리어", 23.5), ("디지털·앱", 9.0), ("브랜드 시스템·제작", 5.5)]
assert abs(sum(b[1] for b in BUD) - 38.0) < 1e-9


# ════════════════════════════════════════════════════════════════════
# 01 표지
s = D.slide(L_COVER, notes="[φ1 표지 · 작도] 황금 사각형 작도(정사각형 분할선·나선·눈)와 S2 톤 필드는 레이아웃에 고정돼 있습니다. "
            "제목(89pt 2줄)과 부제만 플레이스홀더로 바꾸고, 키커·메타 줄은 S1 큰 사분원 안쪽(x 2.97in 기준선)에 둡니다. 제목이 6자를 넘으면 55pt로 낮추세요.")
fill_tf(s.shapes.title.text_frame, P("비례로\n다시 짓다", S("semi", 89, INK, spc=-3.5), ls=0.9))
_check_fit(P("비례로\n다시 짓다", S("semi", 89, INK, spc=-3.5), ls=0.9), 5.6, 2.75, label="cover")
ph_text(s, (PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY),
        P("34개 매장의 간판·서가·앱을 한 비율로 다시 짓는 22개월 계획", T_BM, ls=1.4))
text(s, CX, 2.92, 5.4, 0.2, P("SEOGAON × SECTIO   —   BRAND RENEWAL PROPOSAL 2027", T_KICK), check=False)
text(s, CX, 6.92, 5.6, 0.2, P([("제안  ", T_LBL), ("섹티오 디자인 스튜디오", S("med", 8, INK)), ("     수신  ", T_LBL),
                               ("서가온 브랜드전략실", S("med", 8, INK)), ("     2026.12.08", S("med", 8, INK))]), check=False)

# 02 목차 — 황금 분할 지도
s = D.slide(L_SHOW, notes="[φ5 쇼피스 · 목차] 장마다 정사각형 하나를 배정한 '황금 분할 지도'입니다. 정사각형 한 변이 앞 정사각형의 0.618배이므로 "
            "번호 크기도 89→55→34→21pt로 같은 비율로 줄입니다. 장이 3개면 S4를 비우고, 5개면 S5(0.84in)에 13pt 번호만 넣습니다.")
AX0, AH = MR - (MB - MT) * PHI, MB - MT
shp, AG_SQ, _ = construction(s, AX0, MT, AH, n=9, grid=RULE, glw=0.5, arc=GOLD, alw=1.0)
kick(s, "00", "CONTENTS", w=2.6)
text(s, ML, 0.95, 2.6, 1.35, P("네 장,\n한 비율", T_H, ls=1.1))
text(s, ML, 2.65, 2.45, 1.75, P("장마다 정사각형 하나를 배정했다. 각 정사각형의 변은 앞 정사각형의 0.618배이고, 장 번호의 크기도 같은 비율로 줄어든다.", T_BM, lsp=21))
text(s, ML, 5.78, 2.6, 0.4, P([("aₙ₊₁ = aₙ × 0.618", S("med", 13, INK))], lsp=16), check=False)
text(s, ML, 6.0, 2.6, 0.2, P("20 PAGES  ·  4 CHAPTERS", T_LBL), check=False)
CH = [("01", "비례의 철학", "좋은 비율은 감각이 아니라 작도에서 나온다. 섹티오의 방법과 공정.", "p.03 — 05"),
      ("02", "진단", "로고 14종, 불일치 52%, 인지도 3위.", "p.06 — 11"),
      ("03", "새 시스템", None, "p.12 — 15"),
      ("04", "실행", None, "p.16 — 19")]
sx, sy, a, _k = AG_SQ[0]
x0, yb = sx + 0.38 * a, sy + a - 0.2
text(s, x0, yb - 3.07, 3.4, 1.5, P(CH[0][0], S("reg", 89, GOLD, spc=-3), ls=1.0))
text(s, x0, yb - 1.62, 3.4, 0.62, P(CH[0][1], S("semi", 34, INK, spc=-1.2), ls=1.0))
text(s, x0, yb - 0.92, 3.3, 0.66, P(CH[0][2], T_BM, lsp=19))
text(s, x0, yb - 0.2, 3.3, 0.2, P(CH[0][3], T_LBL), check=False)
sx, sy, a, _k = AG_SQ[1]
x0, yb = sx + 0.12, sy + a - 0.12
text(s, x0, yb - 1.86, 2.2, 0.95, P(CH[1][0], S("reg", 55, GOLD, spc=-2), ls=1.0))
text(s, x0, yb - 0.94, 2.2, 0.42, P(CH[1][1], S("semi", 21, INK, spc=-0.5), ls=1.0))
text(s, x0, yb - 0.5, 2.15, 0.3, P(CH[1][2], S("reg", 8, MUT), lsp=11))
text(s, x0, yb - 0.17, 2.0, 0.17, P(CH[1][3], T_LBL), check=False)
sx, sy, a, _k = AG_SQ[2]
x0, yt = sx + 0.12, sy + 0.1
text(s, x0, yt, 1.3, 0.6, P(CH[2][0], S("reg", 34, GOLD, spc=-1), ls=1.0))
text(s, x0, yt + 0.6, 1.3, 0.25, P(CH[2][1], S("semi", 13, INK)), check=False)
text(s, x0, yt + 0.86, 1.3, 0.17, P(CH[2][3], S("med", 8, MUT, spc=1.0)), check=False)
sx, sy, a, _k = AG_SQ[3]
xr, yt = sx + a - 0.1, sy + 0.08
text(s, xr - 0.8, yt, 0.8, 0.36, P(CH[3][0], S("reg", 21, GOLD), a="r", ls=1.0), check=False)
text(s, xr - 0.8, yt + 0.36, 0.8, 0.24, P(CH[3][1], S("semi", 13, INK), a="r"), check=False)
text(s, xr - 0.8, yt + 0.6, 0.8, 0.17, P(CH[3][3], S("med", 8, MUT), a="r"), check=False)


# 간지 공통
def divider(num, ttl, body, k, notes):
    s = D.slide(L_DIV, notes=notes)
    sx, sy, a, kd = DIV_SQ[k]
    dark1 = (k == 0)
    m0 = mark(s)
    box(s, sx, sy, a, a, fill=INK)
    poly(s, arc_pts(DIV_SQ[k], 28), line=GOLD, lw=1.0, closed=False)
    send_back(s, m0)
    size = [233, 144, 89, 55][k]
    em = size / 72
    if k == 0:
        text(s, sx + a - 0.3 - 4.6, 0.96, 4.6, em * 1.2 + 0.05, P(num, S("reg", size, GOLD, spc=-6), a="r", ls=1.0))
    elif k == 1:
        text(s, sx + 0.15, sy + a - 0.15 - em * 1.2, 3.2, em * 1.2 + 0.02, P(num, S("reg", size, GOLD, spc=-4), ls=1.0))
    elif k == 2:
        text(s, sx + 0.12, sy + 0.05, 2.0, em * 1.2 + 0.02, P(num, S("reg", size, GOLD, spc=-2.5), ls=1.0))
    else:
        text(s, sx + a - 0.1 - 1.2, sy, 1.2, em * 1.2 + 0.02, P(num, S("reg", size, GOLD, spc=-1.5), a="r", ls=1.0))
    fill_tf(s.shapes.title.text_frame, P(ttl, S("semi", 55, BG if dark1 else INK, spc=-2.0), ls=1.0))
    _check_fit(P(ttl, S("semi", 55, INK, spc=-2.0), ls=1.0), 5.4, 0.95, label="div")
    ph_text(s, (PP_PLACEHOLDER.BODY,), P(body, S("reg", 13, DL if dark1 else MUT), ls=1.4))
    _check_fit(P(body, T_BM, ls=1.4), 5.0, 0.9, label="divbody")
    text(s, RX0 / 2 - 0.4, 6.95, 0.8, 0.2, P(f"{num} / 04", S("med", 8, GOLD, spc=1.0), a="c"), check=False)
    return s


# 03 간지 01
divider("01", "비례의 철학", "좋은 비율은 감각이 아니라 작도에서 나온다. 세 장에 걸쳐 섹티오가 일하는 방법을 보여 준다.", 0,
        "[φ4 간지 · 나선] 작도선은 레이아웃에 고정돼 있고, 장 번호에 해당하는 정사각형(01=S1, 02=S2, 03=S3, 04=S4)만 잉크로 채웁니다. "
        "번호 크기는 정사각형에 맞춰 233/144/89/55pt. 채운 정사각형 위에 그 칸의 금색 사분원을 다시 그려야 나선이 끊기지 않습니다.")

# 04 φ = 1.618 쇼피스
s = D.slide(L_SHOW, notes="[φ5 쇼피스 · 큰 숫자] 233pt 숫자 하나와 8pt 각주의 극단 대비로 덱의 철학을 선언하는 장입니다. "
            "숫자만 바꿔 쓰되(소수점만 금색), 아래 선분 도식은 큰 블록:작은 블록 = 7.468:4.615in 분할점(x 8.093)을 그대로 둡니다.")
kick(s, "01", "PHILOSOPHY", "섹티오가 쓰는 수는 하나다")
text(s, 0.45, 0.95, 9.0, 3.95, P([("1", S("reg", 233, INK, spc=-7)), (".", S("reg", 233, GOLD, spc=-7)),
                                  ("618", S("reg", 233, INK, spc=-7))], ls=1.0))
text(s, PADX, 1.62, MR - PADX, 1.35, P("긴 변과 짧은 변의 비가, 두 변의 합과 긴 변의 비와 같아지는 유일한 수.", S("reg", 21, INK, spc=-0.4), ls=1.3))
text(s, PADX, 3.1, MR - PADX, 1.3, P("섹티오는 2011년부터 412개 브랜드의 판형·그리드·글자 크기를 이 수 하나로 정해 왔다. 서가온의 새 얼굴도 여기서 시작한다.", T_BM, lsp=21))
YL = 5.62
line(s, ML, YL, GX, YL, INK, 1.0)
line(s, GX, YL, MR, YL, GOLD, 2.0)
for xx in (ML, GX, MR):
    line(s, xx, YL - 0.12, xx, YL + 0.12, INK, 0.75)
text(s, ML, YL - 0.48, 3.0, 0.34, P([("a", S("semi", 21, INK)), ("   = 1.618", S("reg", 13, MUT))]), check=False)
text(s, GX + 0.12, YL - 0.48, 3.0, 0.34, P([("b", S("semi", 21, INK)), ("   = 1", S("reg", 13, MUT))]), check=False)
text(s, ML, YL + 0.18, 3.0, 0.17, P("7.468 in  ·  61.8%", S("reg", 8, MUT)), check=False)
text(s, GX + 0.12, YL + 0.18, 3.0, 0.17, P("4.615 in  ·  38.2%", S("reg", 8, MUT)), check=False)
text(s, PADX + 1.4, YL + 0.18, MR - PADX - 1.4, 0.3, P("(a + b) : a  =  a : b", S("med", 13, INK), a="r"), check=False)
src(s, "주: φ = (1 + √5) ÷ 2 = 1.6180339…  412개 = 섹티오 누적 브랜드 프로젝트(2011–2026). 출처: 섹티오 프로젝트 아카이브(가상)", w=9.0)

# 05 작도 공정 — 피보나치 기간 간트
s = D.slide(L_BODY, notes="[φ2 본문 · 공정] 왼쪽 38.2% 열은 단계 이름, 오른쪽 61.8%는 주 단위 축입니다. 막대 길이가 기간(2·3·5·8주)에 정비례하므로 "
            "기간을 바꾸면 막대 x·폭과 점선 연결선, 비율 주석(×1.50 등)을 함께 다시 계산하세요. 마지막 핵심 단계만 잉크로 채웁니다.")
kick(s, "01", "METHOD", "작도 공정")
title(s, "작도 공정 18주, 단계마다 기간이 φ배씩 늘어난다")
text(s, ML, 2.2, GX - ML, 0.5, P("이웃한 두 단계의 기간 비 1.50 · 1.67 · 1.60은 φ = 1.618로 수렴한다. 공정의 리듬도 비율로 짠다.", T_BM, lsp=19))
guides(s, v=GX2)
BX0 = GX2 + 0.3
kw = (MR - BX0) / 18
for wk in (0, 2, 5, 10, 18):
    xx = BX0 + wk * kw
    tx_, al_ = (xx, "l") if wk == 0 else ((xx - 0.8, "r") if wk == 18 else (xx - 0.4, "c"))
    text(s, tx_, 2.93, 0.8, 0.17, P(f"{wk}주" if wk in (0, 18) else str(wk), S("med", 8, MUT), a=al_), check=False)
    line(s, xx, 3.12, xx, 6.3, RULE, 0.5, dash="sysdash")
STEPS = [("01", "관찰", "OBSERVE", "매장·손님·경쟁 서점을 현장에서 기록", 0, 2, DL, INK),
         ("02", "측정", "MEASURE", "로고·간판·서가의 비율을 실측해 표로", 2, 5, G2, INK),
         ("03", "분할", "DIVIDE", "판형·그리드·글자 크기를 φ로 분할", 5, 10, MUT, BG),
         ("04", "작도", "CONSTRUCT", "마크와 사인 체계를 작도하고 검증", 10, 18, INK, BG)]
prev_end = None
for i, (no, nm, en, ds, a0, a1, fc, tc) in enumerate(STEPS):
    yi = 3.25 + i * 0.78
    text(s, ML, yi + 0.06, 0.4, 0.22, P(no, S("med", 13, GOLD)), check=False)
    text(s, ML + 0.45, yi, 3.9, 0.42, P([(nm, S("semi", 21, INK, spc=-0.4)), ("   " + en, T_LBL)]), check=False)
    text(s, ML + 0.45, yi + 0.42, 4.0, 0.26, P(ds, T_BM))
    bx, bw = BX0 + a0 * kw, (a1 - a0) * kw
    box(s, bx, yi + 0.2, bw, 0.27, fill=fc, paras=P([(f"{a1 - a0}주", S("semi", 13, tc))] +
        ([("   × 1.60", S("med", 8, GOLD))] if i == 3 else [])), anchor="m", inset=0.08, inset_tb=0)
    if i == 3:
        line(s, bx, yi + 0.2, bx, yi + 0.47, GOLD, 3.0)
    if 0 < i < 3:
        text(s, bx + bw + 0.08, yi + 0.26, 0.8, 0.17, P(["× 1.50", "× 1.67"][i - 1], S("med", 8, GOLD)), check=False)
    if i < 3:
        line(s, bx + bw, yi + 0.47, bx + bw, yi + 0.78 + 0.2, G2, 0.5, dash="dash")
src(s, "주: 1주 = 영업일 5일. 2027년 1월 4일 착수 시 작도 완료는 5월 7일. 출처: 섹티오 표준 작도 공정(가상)")

# 06 간지 02
divider("02", "진단", "로고 14종, 접점 불일치 52%, 인지도 4곳 중 3위. 숫자로 본 서가온의 지금.", 1,
        "[φ4 간지 · 나선] 2장 간지 — S2(우상단 4.635in 정사각형)를 잉크로 채우고 144pt 번호를 그 안 사분원 안쪽(왼쪽 아래)에 둡니다. "
        "제목·결론은 S1 안쪽 같은 자리(x 2.97in)라 장이 바뀌어도 시선 위치가 고정됩니다.")

# 07 로고 14종 — 비율 부채
s = D.slide(L_SHOW, notes="[φ5 쇼피스 · 비율 부채(다크)] 같은 높이의 사각형 14개를 왼쪽 아래 꼭짓점에 겹쳐 대각선이 부채처럼 퍼지게 한 진단 도식입니다. "
            "RATIOS 값을 바꾸면 사각형과 대각선이 다시 그려집니다. 기준 비율(φ)만 금색 점선으로 두고, 라벨은 최소·√2·근접값·최대에만 답니다.")
bg(s, INK)
kick(s, "02", "DIAGNOSIS", "로고 비율 실측", dark=True)
text(s, 0.45, 0.95, 4.9, 3.9, P([("14", S("reg", 233, BG, spc=-8)), ("개", S("semi", 34, DL, spc=-1))], ls=1.0), check=False)
text(s, ML, 4.55, 4.5, 1.25, P("34개 매장에 걸린 서가온 로고는 열네 가지 비율로 그려져 있다.", S("reg", 21, BG, spc=-0.4), ls=1.25))
text(s, ML, 5.85, 4.5, 0.3, P([("φ(1 : 1.618)", S("med", 13, GOLD)), ("에 맞는 것은 하나도 없다.", T_BD)]))
RATIOS = [1.00, 1.12, 1.25, 1.33, 1.41, 1.46, 1.50, 1.55, 1.70, 1.78, 1.85, 2.00, 2.20, 2.40]
OX, OY, FH = 5.75, 5.95, 2.85
for rr in RATIOS:
    box(s, OX, OY - FH, FH * rr, FH, line=MUT, lw=0.5)
    line(s, OX, OY, OX + FH * rr, OY - FH, K2 if rr not in (1.0, 2.4) else MUT, 0.5)
    dot(s, OX + FH * rr, OY, 0.06, DL)
fr = box(s, OX, OY - FH, FH * PHI, FH, line=GOLD, lw=1.0, dash="dash")
line(s, OX, OY, OX + FH * PHI, OY - FH, GOLD, 0.75)
text(s, OX + FH * PHI - 1.2, OY - FH - 0.3, 2.4, 0.17, P("φ  1 : 1.618 — 리뉴얼 기준", S("med", 8, GOLD), a="c"), check=False)
for rr, lab in ((1.00, "1.00"), (1.41, "1.41 · √2"), (1.55, "1.55"), (1.70, "1.70"), (2.00, "2.00"), (2.40, "2.40")):
    xx = OX + FH * rr
    if rr == 2.40:
        text(s, xx - 0.9, OY + 0.1, 0.9, 0.17, P(lab, S("reg", 8, DL), a="r"), check=False)
    else:
        text(s, xx - 0.45, OY + 0.1, 0.9, 0.17, P(lab, S("reg", 8, DL), a="c"), check=False)
line(s, OX - 0.2, OY - FH, OX - 0.2, OY, G2, 0.5)
line(s, OX - 0.25, OY - FH, OX - 0.15, OY - FH, G2, 0.5)
line(s, OX - 0.25, OY, OX - 0.15, OY, G2, 0.5)
text(s, OX - 0.55, OY - FH / 2 - 0.09, 0.3, 0.17, P("1", S("reg", 8, G2), a="r"), check=False)
text(s, OX, OY + 0.36, 3.0, 0.17, P("가로세로비 = 폭 ÷ 높이  ·  높이를 1로 맞춰 겹침", S("reg", 8, G2)), check=False)
src(s, "주: 34개 매장 간판·POP·쇼핑백 로고 외곽 사각형 실측(2026.10). 출처: 섹티오 브랜드 사전 감사(가상)", dark=True, w=5.0)

# 08 접점 감사 표
s = D.slide(L_BODY, notes="[φ2 본문 · 표] 네이티브 표는 큰 블록(61.8%)에, 결론 숫자 하나는 작은 블록(38.2%)에 둡니다. "
            "불일치율 막대(셀 위 도형)는 값에 비례해 길이를 다시 맞추고, 1순위 행만 금색 막대·순위로 표시합니다. 합계 행은 위쪽 잉크 룰로 구분합니다.")
kick(s, "02", "DIAGNOSIS", "접점 감사")
title(s, "접점 186곳 중 97곳이\n서로 다른 얼굴을 하고 있다")
guides(s)
rows = sorted(AUD, key=lambda r_: -r_[2] / r_[1])
cw_ = [2.55, 0.8, 0.85, 0.95, 1.4, 0.62]
rh_ = [0.36] + [0.44] * 5 + [0.46]
tb = Table(s, ML, 3.0, cw_, rh_)
hdr = ["접점 유형", "감사", "불일치", "불일치율", "", "순위"]
for c, h_ in enumerate(hdr):
    tb.cell(0, c, P(h_, S("med", 8, MUT, spc=0.6), a="l" if c in (0, 4) else "r"), anchor="b", ml=0.02, mr=0.06)
tb.hline(0, INK, 0.75)
for i, (nm, n_, bad) in enumerate(rows, start=1):
    rate = bad / n_ * 100
    vals = [nm, f"{n_}", f"{bad}", f"{rate:.1f}%", "", f"{i}"]
    for c, v in enumerate(vals):
        st_ = S("semi" if (c == 5 and i == 1) else "reg", 13, GOLD if (c == 5 and i == 1) else INK)
        tb.cell(i, c, P(v, st_, a="l" if c in (0, 4) else "r"), ml=0.02, mr=0.06)
    tb.hline(i, RULE, 0.5)
tot = ["합계", "186", "97", f"{97 / 186 * 100:.1f}%", "", ""]
for c, v in enumerate(tot):
    tb.cell(6, c, P(v, S("semi", 13, INK), a="l" if c in (0, 4) else "r"), ml=0.02, mr=0.06)
tb.hline(5, INK, 0.75)
tb.finalize()
bx0 = ML + sum(cw_[:4]) + 0.1
for i, (nm, n_, bad) in enumerate(rows, start=1):
    _x, _y, _w, _h = tb.cell_xy(i, 4)
    box(s, bx0, _y + _h / 2 - 0.04, 1.2 * bad / n_, 0.08, fill=GOLD if i == 1 else DL)
    line(s, bx0, _y + _h / 2 - 0.1, bx0, _y + _h / 2 + 0.1, MUT, 0.5)
text(s, PADX, 3.0, 4.0, 0.2, P("전체 불일치율", T_LBL), check=False)
text(s, PADX, 3.18, 4.2, 0.95, P([("52.2", S("semi", 55, INK, spc=-2)), ("%", S("semi", 21, INK))], ls=1.0))
text(s, PADX, 4.25, MR - PADX, 1.1, P("매장 사인은 42곳 중 31곳(73.8%)이 기준과 다르다. 리뉴얼 예산의 61.8%를 매장에 배정한 근거다(p.18).", T_B, lsp=21))
line(s, PADX, 5.55, MR, 5.55, RULE, 0.5)
text(s, PADX, 5.65, MR - PADX, 0.5, P("불일치 = 로고 비율·색·서체 중 하나 이상이 2019년 가이드와 다른 경우", T_CAP, lsp=11))
src(s, "출처: 섹티오 브랜드 사전 감사 — 34개 매장 전수 및 온라인 접점(2026.09–10, 가상)")

# 09 히어로 라인 (다크)
s = D.slide(L_DARK, notes="[φ3 본문 · 다크 히어로 라인] 차트 블록은 전폭 × 4.615in(φ² 직사각형)이고 플롯 영역을 수동 레이아웃으로 고정했습니다. "
            "데이터는 chart.replace_data로 바꾸고, 값이 바뀌면 시작·끝 라벨, 교차 주석, 금색 −14%p 수치를 함께 옮기세요. 핵심 계열 하나만 금색.")
kick(s, "02", "DIAGNOSIS", "방문 연령 비중", dark=True)
title(s, "20대 손님이 5년 사이 33%에서 19%로 줄었다", dark=True, h=0.7)
cd = CategoryChartData(); cd.categories = AGE_Y
cd.add_series("40대 이상", A40); cd.add_series("30대", A30); cd.add_series("20대", A20)
PL = (0.02, 0.05, 0.76, 0.85)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(ML), E(HY), E(CW), E(HB), cd).chart
chart_base(ch, 13, DL, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 60
axis_style(ch.category_axis, DL, 13, line=MUT)
for ser, col, lw in zip(ch.plots[0].series, (DL, MUT, GOLD), (1.25, 1.0, 2.25)):
    ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
    ser.format.line.color.rgb = rgb(col)
    ser.format.line.width = Pt(lw)
chart_fonts(ch)
cc, _bw, vy, (PX_, PY_, PW_, PH_) = bar_geom(ML, HY, CW, HB, PL, 6, 0, 60)
for vals, col in ((A40, DL), (A30, MUT), (A20, GOLD)):
    dot(s, cc(0), vy(vals[0]), 0.09, col)
    dot(s, cc(5), vy(vals[5]), 0.11 if col == GOLD else 0.09, col)
for v, col in ((38, DL), (33, GOLD), (29, MUT)):
    text(s, cc(0) - 0.95, vy(v) - 0.12, 0.8, 0.24, P(f"{v}%", S("med", 13, col), a="r"), check=False)
EX = cc(5) + 0.2
text(s, EX, vy(49) - 0.13, 3.0, 0.26, P([("40대 이상   ", S("reg", 13, DL)), ("49%", S("semi", 13, BG))]), check=False)
text(s, EX, vy(32) - 0.13, 3.0, 0.26, P([("30대   ", S("reg", 13, G2)), ("32%", S("semi", 13, BG))]), check=False)
text(s, EX, vy(19) - 0.36, 3.0, 0.62, P([("19%", S("semi", 34, GOLD, spc=-1)), ("   20대", S("reg", 13, GOLD))], ls=1.0), check=False)
text(s, 1.05, 2.02, 3.6, 0.95, P("−14%p", S("semi", 55, GOLD, spc=-2), ls=1.0), check=False)
text(s, 1.1, 2.92, 3.6, 0.17, P("20대 방문 비중 변화, 2021 → 2026", S("reg", 8, DL)), check=False)
line(s, cc(1), vy(30) + 0.1, cc(1), 5.55, G2, 0.5, dash="dash")
text(s, cc(1) + 0.1, 5.3, 3.2, 0.36, P("2022  20대와 30대가 30%로 같아진 해", S("reg", 8, DL), lsp=11), check=False)
src(s, "주: 회원 결제 건수 기준 연령 비중(%), 연간. 출처: 서가온 멤버십 데이터 2021–2026(가상)", dark=True)

# 10 인지도 막대 + 퍼널
s = D.slide(L_BODY, notes="[φ2 본문 · 막대 + 퍼널] 왼쪽 61.8%는 네이티브 가로 막대(막대:간격 = 1.618:1, gap 62), 오른쪽 38.2%는 도형 퍼널입니다. "
            "자사 막대 하나만 금색 point 색으로 칠하고, 퍼널 폭은 값에 비례(최대 3.5in)하게 다시 계산하세요. 단계 비율 주석은 금색 8pt.")
kick(s, "02", "DIAGNOSIS", "인지도와 퍼널")
title(s, "먼저 떠올리는 서점으로 서가온을 꼽은 사람은\n23%, 네 곳 중 3위다")
guides(s)
text(s, ML, 2.92, 5.0, 0.17, P("비보조 인지도 — 가장 먼저 떠오르는 서점, 복수 응답 (%)", S("med", 8, MUT)), check=False)
cd = CategoryChartData(); cd.categories = ["책마루", "온서재", "서가온", "페이지원"]
cd.add_series("비보조 인지도", [41, 36, 23, 18], number_format='0"%"')
PLB = (0.17, 0.03, 0.72, 0.95)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(ML), E(3.12), E(7.1), E(3.2), cd).chart
chart_base(ch, 13, INK, plot_layout=PLB)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 50
axis_style(ch.category_axis, INK, 13, line=MUT)
ch.category_axis.reverse_order = True
pl = ch.plots[0]; pl.gap_width = 62
ser = pl.series[0]; fill_of(ser.format, DL); fill_of(ser.points[2].format, GOLD)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0"%"'; dl.number_format_is_linked = False
dl.font.size = Pt(13); dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
text(s, PADX, 2.92, 4.0, 0.17, P("서가온 브랜드 퍼널 (%)", S("med", 8, MUT)), check=False)
FUN = [("보조 인지", 78), ("방문 경험", 48), ("최근 3개월 재방문", 30), ("추천 의향", 18)]
for i, (nm, v) in enumerate(FUN):
    yy = 3.25 + i * 0.75
    text(s, PADX, yy, 2.6, 0.26, P(nm, T_B), check=False)
    text(s, MR - 1.2, yy - 0.08, 1.2, 0.4, P(f"{v}%", S("semi", 21, INK, spc=-0.4), a="r"), check=False)
    bw_ = 3.5 * v / 78
    box(s, PADX, yy + 0.34, bw_, 0.17, fill=[DL, G2, MUT, INK][i])
    if i:
        text(s, PADX + bw_ + 0.08, yy + 0.33, 1.0, 0.17, P(f"× {v / FUN[i - 1][1]:.2f}", S("med", 8, GOLD)), check=False)
text(s, PADX, 6.22, MR - PADX, 0.17, P("단계마다 약 0.618배씩 줄어든다", S("med", 8, MUT)), check=False)
src(s, "주: n = 1,618, 전국 20–59세 최근 1년 서점 이용자, 온라인 조사(2026.10). 출처: 섹티오·리서치온 공동 조사(가상)")

# 11 포지셔닝 매트릭스 (십자축 61.8%)
s = D.slide(L_BODY, notes="[φ2 본문 · 61.8% 매트릭스] 십자축을 각 축의 61.8% 지점에 둔 비대칭 2×2입니다. 점 좌표는 0–1 지수로 넣으면 "
            "(x0 + x·폭, y1 − y·높이)로 배치됩니다. 목표 위치만 금색 점과 금색 점선 화살표로 표시하고, 비어 있는 사분면만 옅은 톤으로 채웁니다.")
kick(s, "02", "DIAGNOSIS", "포지셔닝")
title(s, "‘머무는 전문 서점’ 자리는 아직 비어 있다")
guides(s)
MX0, MX1, MY0, MY1 = 1.15, 7.75, 3.02, 6.2
XC, YC = MX0 + (MX1 - MX0) * 0.618, MY1 - (MY1 - MY0) * 0.618
q = box(s, XC, MY0, MX1 - XC, YC - MY0, fill=G0)
line(s, MX0, MY1, MX1, MY1, MUT, 0.75); line(s, MX0, MY0, MX0, MY1, MUT, 0.75)
line(s, XC, MY0, XC, MY1, RULE, 0.75); line(s, MX0, YC, MX1, YC, RULE, 0.75)
text(s, MX1 - 3.0, MY1 + 0.05, 3.0, 0.17, P("큐레이션 전문성  →", S("med", 8, MUT), a="r"), check=False)
text(s, MX0 - 1.68, MY0 + 1.42, 3.0, 0.2, P("머물고 싶은 공간  →", S("med", 8, MUT), a="c"), rot=270, check=False)
for (lx, ly, lab, al) in ((XC + 0.1, MY0 + 0.08, "머무는 전문 서점 — 비어 있음", "l"), (MX0 + 0.1, MY0 + 0.08, "머무는 동네 서점", "l"),
                          (XC + 0.1, MY1 - 0.26, "빠른 전문 서점", "l"), (MX0 + 0.1, MY1 - 0.26, "목적 구매형", "l")):
    text(s, lx, ly, 2.5, 0.17, P(lab, S("med", 8, GOLD_D if "비어" in lab else MUT, spc=0.4), a=al), check=False)
def mp(xv, yv):
    return MX0 + xv * (MX1 - MX0), MY1 - yv * (MY1 - MY0)
PTS = [("책마루", 0.74, 0.34, MUT), ("온서재", 0.40, 0.72, MUT), ("페이지원", 0.24, 0.26, MUT), ("서가온 2026", 0.52, 0.48, INK)]
for nm, xv, yv, col in PTS:
    px, py = mp(xv, yv)
    dot(s, px, py, 0.12, col)
    text(s, px + 0.12, py - 0.13, 1.6, 0.26, P(nm, S("semi" if col == INK else "reg", 13, col)), check=False)
p0, p1 = mp(0.52, 0.48), mp(0.82, 0.82)
line(s, p0[0] + 0.06, p0[1] - 0.06, p1[0] - 0.09, p1[1] + 0.09, GOLD, 1.0, dash="dash", tail="triangle")
dot(s, p1[0], p1[1], 0.16, GOLD)
text(s, p1[0] + 0.15, p1[1] - 0.14, 1.5, 0.28, P("서가온 2028", S("semi", 13, GOLD)), check=False)
text(s, PADX, 2.95, MR - PADX, 0.42, P("목표 자리까지 세 걸음", S("semi", 21, INK, spc=-0.4)), check=False)
MOV = [("01", "서가를 주제 큐레이션으로 재편 — 전문성 0.52 → 0.82"),
       ("02", "체류 공간을 매장 면적의 12%에서 20%로 — 머묾 0.48 → 0.82"),
       ("03", "34개 매장을 한 비율 체계로 — 비보조 인지도 23% → 35%(2028 목표)")]
for i, (no, tx) in enumerate(MOV):
    yy = 3.6 + i * 0.9
    line(s, PADX, yy, MR, yy, RULE, 0.5)
    text(s, PADX, yy + 0.1, 0.4, 0.22, P(no, S("med", 13, GOLD)), check=False)
    text(s, PADX + 0.47, yy + 0.1, MR - PADX - 0.47, 0.7, P(tx, T_B, lsp=19))
src(s, "주: 축 = 응답자 평가 지수(0–1), n = 1,618. 십자축은 각 축의 61.8% 지점. 출처: 섹티오·리서치온 공동 조사(2026.10, 가상)")

# 12 간지 03
divider("03", "새 시스템", "책장의 실루엣에서 마크를, φ의 거듭제곱에서 글자 크기와 판형을 꺼냈다.", 2,
        "[φ4 간지 · 나선] 3장 간지 — S3(우하단 2.865in)를 채우고 89pt 번호를 사분원 안쪽(왼쪽 위)에 둡니다. "
        "간지 4장은 같은 작도 위에서 채워지는 정사각형만 나선을 따라 이동합니다.")

# 13 마크 작도 (다크 쇼피스)
s = D.slide(L_DARK, notes="[φ3 본문 · 마크 작도(다크)] 새 마크의 작도도를 보여 주는 쇼피스입니다. 책등 4권의 폭은 1 : 0.618 : 0.382 : 0.236, 간격 0.146이고 "
            "높이는 사분원과 만나는 점에서 결정됩니다(shelf_mark 함수). 다른 브랜드에 쓸 때는 치수 라벨과 오른쪽 사양 4행만 교체하세요.")
kick(s, "03", "IDENTITY", "마크 작도", dark=True)
title(s, "책장의 윤곽이 나선의 첫 호를 그린다", dark=True, h=0.7)
MXs, MYs, R = 1.35, 2.25, 3.95
box(s, MXs, MYs, R, R, line=K2, lw=0.5, dash="dash")
poly(s, arc_pts((MXs + R, MYs, R, "T"), 20, 0.0, 0.5), line=K2, lw=0.5, closed=False)
geo = shelf_mark(s, MXs, MYs, R, bar=BG, arc=GOLD, alw=1.25)
cxm, cym = geo["c"]
for (bx_, by_, bw_, bh_) in geo["bars"]:
    line(s, cxm, cym, bx_ + bw_, by_, K2, 0.5, dash="dash")
    dot(s, bx_ + bw_, by_, 0.07, GOLD)
cross(s, cxm, cym, 0.12, DL, 0.75)
text(s, cxm + 0.1, cym + 0.05, 0.4, 0.17, P("c", S("reg", 8, DL)), check=False)
line(s, MXs - 0.3, cym, cxm + 0.5, cym, MUT, 0.75)
yd = MYs - 0.22
for (bx_, by_, bw_, bh_), lab in zip(geo["bars"], ["0.236", "0.382", "0.618", "1"]):
    dim_h(s, bx_, bx_ + bw_, yd, lab, color=G2, st=S("reg", 8, DL))
gx0 = geo["bars"][0][0] + geo["bars"][0][2]
dim_h(s, gx0, geo["bars"][1][0], cym + 0.22, None, color=G2)
text(s, gx0 - 0.3, cym + 0.3, 1.6, 0.17, P("간격 0.146", S("reg", 8, DL)), check=False)
text(s, MXs + R + 0.25, cym - 0.55, 2.4, 0.36, P("r = 외곽 정사각형의 한 변\nc = 호의 중심", S("reg", 8, G2), lsp=11), check=False)
shelf_mark(s, PADX, 2.3, 0.9, bar=BG, arc=GOLD, alw=1.0)
text(s, PADX + 1.1, 2.45, 3.0, 0.62, P("서가온", S("semi", 34, BG, spc=-1.0), ls=1.0), check=False)
text(s, PADX + 1.13, 3.04, 3.0, 0.17, P("SEOGAON BOOKS", T_LBL_D), check=False)
SPEC = [("책등 폭", "1 : 0.618 : 0.382 : 0.236"), ("책등 간격", "0.146 = 0.382²"),
        ("책등 높이", "사분원과 만나는 점에서 결정"), ("최소 크기", "인쇄 8mm · 화면 24px")]
for i, (k_, v_) in enumerate(SPEC):
    yy = 3.6 + i * 0.66
    line(s, PADX, yy, MR, yy, K2, 0.5)
    text(s, PADX, yy + 0.2, 1.2, 0.2, P(k_, S("med", 8, G2, spc=0.6)), check=False)
    text(s, PADX + 1.25, yy + 0.14, MR - PADX - 1.25, 0.3, P(v_, S("reg", 13, BG)), check=False)
src(s, "주: 비율은 가장 넓은 책등의 폭 = 1 기준. 호의 중심 c = 외곽 정사각형의 오른쪽 아래 꼭짓점", dark=True)

# 14 타입 스케일
s = D.slide(L_BODY, notes="[φ2 본문 · 타입 스케일] 8·13·21·34·55·89·144·233pt 여덟 단을 같은 기준선(y 5.75in)에 세운 쇼피스입니다. "
            "글자 바닥 맞춤은 Pretendard 어센트+한글 하단 1.037em으로 계산했으니 글꼴을 바꾸면 SIZES 상자의 y를 다시 계산하세요. 금색 선은 글자 머리를 잇는 성장 곡선입니다.")
kick(s, "03", "IDENTITY", "타입 스케일")
title(s, "글자 크기도 φ배씩, 8에서 233까지 여덟 단")
SIZES = [(8, "각주·라벨"), (13, "본문"), (21, "부제"), (34, "헤딩"), (55, "간지"), (89, "표지"), (144, "쇼피스"), (233, "디스플레이")]
BLY = 5.75
advs = [0.864 * z / 72 for z, _ in SIZES]
gap_ = (CW - sum(advs)) / (len(SIZES) - 1)
xx, tops = ML, []
line(s, ML, BLY, MR, BLY, RULE, 0.5)
for (z, role), ad in zip(SIZES, advs):
    em = z / 72
    text(s, xx - 0.02, BLY - 1.037 * em, ad + 0.3, 1.2 * em + 0.03, P("가", S("semi", z, INK), ls=1.0), check=False)
    cxg = xx + ad / 2
    text(s, cxg - 0.45, BLY + 0.12, 0.9, 0.26, P(str(z), S("semi", 13, INK), a="c"), check=False)
    text(s, cxg - 0.45, BLY + 0.4, 0.9, 0.17, P(role, S("reg", 8, MUT), a="c"), check=False)
    tops.append((xx + ad * 0.985, BLY - 0.881 * em - 0.09))
    xx += ad + gap_
poly(s, tops, line=GOLD, lw=0.75, closed=False)
for (tx_, ty_) in tops:
    dot(s, tx_, ty_, 0.05, GOLD)
text(s, ML, 2.95, 4.2, 0.9, P("인접한 두 크기의 비는 1.618이다. 본문 13pt에 행간 21pt를 주는 것도 같은 비다.", T_B, lsp=21))
text(s, ML, 3.9, 4.2, 0.2, P("PRETENDARD  400 · 500 · 600", T_LBL), check=False)
src(s, "주: 크기는 pt. 한 슬라이드에 쓰는 크기는 인접한 4단 이내. 굵기는 400·500·600 세 단만 쓴다.")

# 15 판형 체계 — 적용
s = D.slide(L_BODY, notes="[φ2 본문 · 판형 컬렉션] 접점 목업을 네이티브 도형으로 그린 컬렉션 그리드입니다. 모든 판형이 φ의 거듭제곱(φ⁰·φ·φ²·φ³)이고, "
            "각 목업 안의 점선이 그 분할을 보여 줍니다. 목업을 바꿀 때는 비율을 유지한 채 크기만 조정하고 아래 라벨 2줄을 교체하세요.")
bg(s, grad=[(0, BG), (0.62, BG), (1, RULE)], angle=90)
kick(s, "03", "IDENTITY", "판형 체계")
title(s, "간판부터 책갈피까지, 판형은 φ의 거듭제곱 네 가지뿐이다")
BLY = 5.75
# 책갈피 1:φ²
bw1 = 2.75 / PHI ** 2
x1 = ML
box(s, x1, BLY - 2.75, bw1, 2.75, fill=INK)
for k_ in (1, 2):
    line(s, x1, BLY - bw1 * k_, x1 + bw1, BLY - bw1 * k_, K2, 0.5, dash="dash")
dot(s, x1 + bw1 / 2, BLY - 2.75 + 0.22, 0.12, None, BG, 0.75)
shelf_mark(s, x1 + (bw1 - 0.56) / 2, BLY - bw1 + (bw1 - 0.56) / 2, 0.56, bar=BG, arc=GOLD, alw=0.75)
# 쇼핑백 1:φ
bw2, bh2 = 2.9 / PHI, 2.9
x2 = x1 + bw1 + 1.34
bag = box(s, x2, BLY - bh2, bw2, bh2, line=DL, lw=0.5)
set_fill(bag, grad=[(0, BG), (1, DL)], angle=90)
pts_ = [(x2 + 0.5 + (bw2 - 1.0) * (0.5 - 0.5 * math.cos(math.pi * i / 20)), BLY - bh2 - 0.42 * math.sin(math.pi * i / 20)) for i in range(21)]
poly(s, pts_, line=MUT, lw=1.0, closed=False)
line(s, x2, BLY - bw2, x2 + bw2, BLY - bw2, G2, 0.5, dash="dash")
shelf_mark(s, x2 + (bw2 - 0.75) / 2, BLY - bw2 + 0.32, 0.75, bar=INK, arc=GOLD, alw=1.0)
text(s, x2, BLY - 0.5, bw2, 0.26, P("서가온", S("semi", 13, INK), a="c"), check=False)
# 매장 파사드 + 간판 φ³:1
x3 = x2 + bw2 + 1.34
sw3, sh3 = 4.024, 4.024 / PHI ** 3
fy0 = BLY - 1.8
ww3 = sw3 / PHI
win = box(s, x3, fy0, ww3, 1.8)
set_fill(win, grad=[(0, G0), (1, BG)], angle=90)
SPW = [0.09, 0.056, 0.146, 0.056, 0.09, 0.034, 0.146, 0.056]
SPH = [0.42, 0.34, 0.5, 0.38, 0.46, 0.3, 0.44, 0.36]
SPC = [DL, G2, MUT, DL, INK, G2, DL, MUT]
for shy in (fy0 + 0.72, fy0 + 1.36):
    xs_, j = x3 + 0.16, 0
    while xs_ + SPW[j % 8] < x3 + ww3 - 0.16:
        box(s, xs_, shy - SPH[j % 8], SPW[j % 8], SPH[j % 8], fill=SPC[(j + int(shy * 10)) % 8])
        xs_ += SPW[j % 8] + 0.02
        j += 1
    line(s, x3 + 0.1, shy, x3 + ww3 - 0.1, shy, MUT, 0.75)
line(s, x3 + ww3 + 0.14, fy0 + 1.0, x3 + ww3 + 0.14, fy0 + 1.3, MUT, 1.25)
box(s, x3, fy0, sw3, 1.8, line=MUT, lw=0.5)
line(s, x3 + sw3 / PHI, fy0, x3 + sw3 / PHI, BLY, MUT, 0.5)
line(s, x3 + sw3 / PHI, fy0 + 1.8 / PHI ** 2, x3 + sw3, fy0 + 1.8 / PHI ** 2, RULE, 0.5)
box(s, x3, fy0 - sh3, sw3, sh3, fill=INK)
for k_ in range(1, 5):
    line(s, x3 + sh3 * k_, fy0 - sh3, x3 + sh3 * k_, fy0, K2, 0.5, dash="dash")
shelf_mark(s, x3 + 0.2, fy0 - sh3 + 0.2, sh3 - 0.4, bar=BG, arc=GOLD, alw=0.75)
text(s, x3 + sh3 + 0.12, fy0 - sh3 + 0.17, 2.5, 0.62, P("서가온", S("semi", 34, BG, spc=-1.0), ls=1.0), check=False)
text(s, x3 + sw3 - 1.45, fy0 - sh3 + 0.4, 1.35, 0.17, P("SEOGAON BOOKS", T_LBL_D, a="r"), check=False)
# 앱 아이콘 1:1
a4 = 1.2
x4 = MR - a4
box(s, x4, BLY - a4, a4, a4, fill=BG, line=RULE, lw=0.75)
shelf_mark(s, x4 + 0.29, BLY - a4 + 0.29, 0.62, bar=INK, arc=GOLD, alw=1.0)
for xm, wm, nm, rt in ((x1, bw1, "책갈피", "1 : φ²  (2.618)"), (x2, bw2, "쇼핑백", "1 : φ  (1.618)"),
                       (x3, sw3, "매장 간판·파사드", "φ³ : 1  (4.236)  ·  파사드 √5 : 1"), (x4, a4, "앱 아이콘", "1 : 1  (φ⁰)")):
    al = "r" if xm == x4 else "l"
    text(s, xm if al == "l" else xm + wm - 3.0, BLY + 0.12, 3.0, 0.26, P(nm, S("semi", 13, INK), a=al), check=False)
    text(s, xm if al == "l" else xm + wm - 3.0, BLY + 0.4, 3.0, 0.17, P(rt, S("reg", 8, MUT), a=al), check=False)
src(s, "주: 실물 — 책갈피 50 × 131mm, 쇼핑백 300 × 485mm, 간판 1,200 × 5,083mm, 앱 아이콘 1,024px. 모서리 반경 0(앱 마스크는 OS가 적용)", w=7.3)

# 16 간지 04
divider("04", "실행", "작도 18주, 전환 18개월. 투자 38억 원으로 2030년 매출 860억 원을 만든다.", 3,
        "[φ4 간지 · 나선] 4장 간지 — 가장 작은 S4(1.770in)를 채우고 55pt 번호를 오른쪽 위에 둡니다. "
        "장이 다섯 개를 넘으면 S5부터는 번호를 13pt로 낮추거나 간지를 생략하세요.")

# 17 전환 타임라인 — 2·3·5·8개월
s = D.slide(L_BODY, notes="[φ2 본문 · 피보나치 타임라인] 축 1개월 = 0.549in로 고정해 구간 폭이 기간에 정비례합니다(2·3·5·8개월 → φ로 커지는 간격). "
            "날짜를 바꾸면 마일스톤 x = 0.625 + 개월 × 0.549를 다시 계산하고, 라벨 폭은 다음 마일스톤 직전까지로 제한합니다. 핵심 마일스톤 하나만 금색.")
kick(s, "04", "ROLLOUT", "전환 일정")
title(s, "작도 18주 뒤, 2·3·5·8개월 간격으로\n34개 매장을 바꾼다")
guides(s, v=None)
km = CW / 22
def mx(m):
    return ML + m * km
AY = 4.3
line(s, ML, AY, MR, AY, MUT, 0.75)
for m in range(23):
    line(s, mx(m), AY - 0.04, mx(m), AY + 0.04, G2, 0.5)
SEG = [(0, 4, MUT), (4, 6, DL), (6, 9, G2), (9, 14, MUT), (14, 22, INK)]
for a0, a1, col in SEG:
    box(s, mx(a0), AY - 0.04, (a1 - a0) * km, 0.08, fill=col)
MS = [(0, "2027.01", "디자인 착수", "관찰·측정·분할·작도", 2.1, "l"),
      (4, "2027.05", "전환 착수", "작도 완료", 1.0, "l"),
      (6, "2027.07", "플래그십 1곳", "을지로점 전면 교체", 1.55, "l"),
      (9, "2027.10", "수도권 11곳 추가", "누적 12곳", 2.6, "l"),
      (14, "2028.03", "비수도권 22곳 추가", "누적 34곳 · 전 매장 전환", 2.1, "l"),
      (22, "2028.11", "디지털·굿즈 완결", "브랜드 재감사", 2.2, "r")]
for m, dt, ev, sub, wl, al in MS:
    x_ = mx(m)
    key = (m == 14)
    line(s, x_, 3.02, x_, AY, GOLD if key else RULE, 0.75 if key else 0.5)
    tx = x_ + 0.08 if al == "l" else x_ - wl - 0.08
    text(s, tx, 3.0, wl, 0.26, P(dt, S("semi", 13, GOLD if key else INK), a=al), check=False)
    text(s, tx, 3.27, wl, 0.26, P(ev, T_B, a=al), check=False)
    text(s, tx, 3.55, wl, 0.17, P(sub, S("reg", 8, GOLD_D if key else MUT), a=al), check=False)
    dot(s, x_, AY, 0.12 if not key else 0.14, GOLD if key else BG, None if key else MUT, 0.75)
yb_ = AY + 0.35
dim_h(s, mx(0), mx(4), yb_, None, color=G2)
text(s, mx(0), yb_ + 0.07, mx(4) - mx(0), 0.26, P("작도 18주 (p.05)", S("reg", 8, MUT), a="c"), check=False)
for (a0, a1), rt in zip(((4, 6), (6, 9), (9, 14), (14, 22)), (None, "× 1.50", "× 1.67", "× 1.60")):
    dim_h(s, mx(a0), mx(a1), yb_, None, color=MUT)
    text(s, mx(a0), yb_ + 0.07, mx(a1) - mx(a0), 0.26, P(f"{a1 - a0}개월", S("semi", 13, INK), a="c"), check=False)
    if rt:
        text(s, mx(a0), yb_ + 0.33, mx(a1) - mx(a0), 0.17, P(rt, S("med", 8, GOLD), a="c"), check=False)
LANES = [("매장 사인·인테리어", 4, 14, MUT, [(6, "1곳"), (9, "12곳"), (14, "34곳")]),
         ("디지털 — 앱·웹", 6, 22, G2, []), ("굿즈·패키지", 9, 22, DL, [])]
for i, (nm, a0, a1, col, marks) in enumerate(LANES):
    yy = 5.32 + i * 0.36
    if a0 > 4:
        text(s, ML, yy - 0.09, mx(a0) - ML - 0.1, 0.17, P(nm, S("reg", 8, INK), a="r"), check=False)
    else:
        text(s, ML, yy - 0.09, 2.1, 0.17, P(nm, S("reg", 8, INK)), check=False)
    box(s, mx(a0), yy - 0.04, (a1 - a0) * km, 0.08, fill=col)
    for m, lab in marks:
        line(s, mx(m), yy - 0.1, mx(m), yy + 0.1, INK, 0.75)
        text(s, mx(m) - 0.5, yy + 0.08, 0.46, 0.17, P(lab, S("med", 8, INK), a="r"), check=False)
src(s, "주: 매장 수는 누적. 비수도권 22곳 = 부산·대구·광주·대전 등 9개 도시. 출처: 서가온 브랜드전략실·섹티오 전환 계획(가상)")

# 18 투자 도넛 (다크)
s = D.slide(L_DARK, notes="[φ3 본문 · 도넛(다크)] 네이티브 도넛 1개, 조각 3개 이하, 고리 두께 = 반지름의 38.2%(holeSize 62)입니다. "
            "replace_data 뒤 조각 안 % 라벨(텍스트 상자)을 각 조각 중앙 각도로 옮기세요. 금색 조각은 하나만, 면적은 캔버스의 4% 이내.")
kick(s, "04", "ROLLOUT", "투자 배분", dark=True)
title(s, "투자 38억 원 중 61.8%를 간판과 서가에 쓴다", dark=True, h=0.7)
cd = CategoryChartData(); cd.categories = [b[0] for b in BUD]
cd.add_series("투자", [b[1] for b in BUD], number_format='0.0')
DXX, DYY, DD = 1.25, 2.35, 3.6
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DXX), E(DYY), E(DD), E(DD), cd).chart
chart_base(ch, 13, DL, plot_layout=(0, 0, 1, 1))
hs = ch._chartSpace.find(".//" + qn("c:holeSize"))
if hs is not None:
    hs.set("val", "62")
ser = ch.plots[0].series[0]
for i, col in enumerate((GOLD, DL, MUT)):
    fill_of(ser.points[i].format, col, line=INK, lw=1.5)
chart_fonts(ch)
dcx, dcy, rmid = DXX + DD / 2, DYY + DD / 2, (DD / 2) * (1 + 0.62) / 2
acc = 0
for (nm, v), col in zip(BUD, (INK, INK, BG)):
    mid = (acc + v / 2) / 38.0 * 2 * math.pi
    acc += v
    lx, ly = dcx + rmid * math.sin(mid), dcy - rmid * math.cos(mid)
    text(s, lx - 0.4, ly - 0.13, 0.8, 0.26, P(f"{v / 38.0 * 100:.1f}%", S("semi", 13, col), a="c"), check=False)
text(s, dcx - 1.0, dcy - 0.42, 2.0, 0.62, P("38.0", S("semi", 34, BG, spc=-1), a="c", ls=1.0), check=False)
text(s, dcx - 1.0, dcy + 0.2, 2.0, 0.22, P("억 원 · 2027–2028", S("reg", 8, DL), a="c"), check=False)
TX0 = GX2 + 0.9
NOTE = ["불일치율 73.8% 접점 (p.08)", "앱·웹·SNS 38개 접점", "마크·서체·판형 가이드 (p.13–15)"]
for i, ((nm, v), col, nt) in enumerate(zip(BUD, (GOLD, DL, MUT), NOTE)):
    yy = 2.75 + i * 0.86
    line(s, TX0, yy, MR, yy, K2, 0.5)
    box(s, TX0, yy + 0.2, 0.12, 0.12, fill=col)
    text(s, TX0 + 0.25, yy + 0.12, 3.2, 0.26, P(nm, S("reg", 13, BG)), check=False)
    text(s, TX0 + 0.25, yy + 0.42, 3.2, 0.17, P(nt, S("reg", 8, G2)), check=False)
    text(s, MR - 3.0, yy + 0.06, 1.9, 0.42, P([(f"{v:.1f}", S("semi", 21, BG, spc=-0.4)), ("억", S("reg", 13, DL))], a="r"), check=False)
    text(s, MR - 1.0, yy + 0.12, 1.0, 0.26, P(f"{v / 38.0 * 100:.1f}%", S("reg", 13, GOLD if i == 0 else DL), a="r"), check=False)
yy = 2.75 + 3 * 0.86
line(s, TX0, yy, MR, yy, BG, 0.75)
text(s, TX0 + 0.25, yy + 0.12, 3.0, 0.26, P("합계", S("semi", 13, BG)), check=False)
text(s, MR - 3.0, yy + 0.06, 1.9, 0.42, P([("38.0", S("semi", 21, BG, spc=-0.4)), ("억", S("reg", 13, DL))], a="r"), check=False)
text(s, MR - 1.0, yy + 0.12, 1.0, 0.26, P("100%", S("reg", 13, DL), a="r"), check=False)
text(s, TX0, yy + 0.72, MR - TX0, 0.5, P([("2030E 매출 증가분 248억 원(p.19)은 투자의 ", T_BD), ("6.5배", S("semi", 13, GOLD)), ("다.", T_BD)], lsp=19))
src(s, "주: 2027–2028 집행 기준, 부가세 별도. 출처: 서가온 브랜드전략실·섹티오 예산안(가상)", dark=True)

# 19 히어로 막대
s = D.slide(L_BODY, notes="[φ2 본문 · 히어로 막대] 전폭 × 4.615in(φ² 직사각형) 블록, 막대:간격 = 1.618:1(gap 62). 실적 회색, 기준연도 진회색, "
            "전망은 옅은 톤 + 외곽선, 목표 연도 하나만 금색. 값이 바뀌면 CAGR 브래킷 높이와 +248억 수치를 bar_geom으로 다시 계산하세요.")
kick(s, "04", "ROLLOUT", "매출 전망")
title(s, "2030년 매출 860억 원, 성장률은 두 배를 넘는다", h=0.7)
cd = CategoryChartData(); cd.categories = REV_Y
cd.add_series("매출", REV, number_format='#,##0')
PLR = (0.0, 0.12, 1.0, 0.8)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(ML), E(HY), E(CW), E(HB), cd).chart
chart_base(ch, 13, MUT, plot_layout=PLR)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 1000
axis_style(ch.category_axis, MUT, 13, line=MUT)
pl = ch.plots[0]; pl.gap_width = 62
ser = pl.series[0]; fill_of(ser.format, DL)
fill_of(ser.points[3].format, MUT)
for i in (4, 5, 6):
    fill_of(ser.points[i].format, G0, line=G2, lw=0.75)
fill_of(ser.points[7].format, GOLD)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '#,##0'; dl.number_format_is_linked = False
dl.font.size = Pt(13); dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
cc, bw, vy, (PX_, PY_, PW_, PH_) = bar_geom(ML, HY, CW, HB, PLR, 8, 62, 1000)
def bracket(i0, i1, yb, lab):
    line(s, cc(i0), yb, cc(i1), yb, INK, 0.75)
    line(s, cc(i0), yb, cc(i0), yb + 0.1, INK, 0.75)
    line(s, cc(i1), yb, cc(i1), yb + 0.1, INK, 0.75)
    text(s, (cc(i0) + cc(i1)) / 2 - 1.0, yb - 0.3, 2.0, 0.26, P(lab, S("semi", 13, INK), a="c"), check=False)
bracket(0, 3, vy(612) - 0.42, f"연 {CAGR_A * 100:.1f}%")
bracket(3, 7, vy(860) - 0.42, f"연 {CAGR_B * 100:.1f}%")
xm_ = (cc(3) + cc(4)) / 2
line(s, xm_, PY_ + 0.6, xm_, PY_ + PH_, G2, 0.5, dash="dash")
text(s, xm_ - 1.05, PY_ + 0.6, 1.0, 0.17, P("실적", S("med", 8, MUT), a="r"), check=False)
text(s, xm_ + 0.07, PY_ + 0.6, 1.0, 0.17, P("전망", S("med", 8, MUT)), check=False)
text(s, ML + 0.1, HY + 0.12, 3.4, 0.95, P([("+248", S("semi", 55, INK, spc=-2)), ("억 원", S("semi", 21, INK))], ls=1.0), check=False)
text(s, ML + 0.12, HY + 1.02, 3.4, 0.17, P("2026 → 2030E 매출 증가분", S("reg", 8, MUT)), check=False)
src(s, f"주: 억 원, 연결 기준. 2027E–2030E는 리뉴얼 시나리오 추정. CAGR 2023–2026 {CAGR_A * 100:.1f}%, 2026–2030E {CAGR_B * 100:.1f}%. 출처: 서가온 재무팀·섹티오 추정(가상)", w=7.3)

# 20 마무리 (다크, 거울 작도)
s = D.slide(L_SHOW, notes="[φ5 쇼피스 · 마무리(다크)] 표지 작도를 좌우로 뒤집어 잉크 바탕에 다시 놓은 수미상관 장입니다. "
            "S1 사분원 안쪽에 마무리 문장(55pt 2줄), S2에 새 마크 잠금형을 둡니다. 연락처 줄은 실제 담당자로 교체하세요.")
bg(s, INK)
shp, CL_SQ, CL_EYE = construction(s, 0, 0, H, n=10, grid=K2, glw=0.5, arc=GOLD, alw=1.25, mirror=True)
strip_label(s, "SECTIO DESIGN STUDIO   —   THANK YOU", H * PHI, W, color=G2)
s1x = CL_SQ[0][0]
text(s, s1x + 0.5, 3.85, 6.2, 1.95, P("비율이 맞으면,\n오래 간다.", S("semi", 55, BG, spc=-2.0), ls=1.05))
text(s, s1x + 0.5, 5.9, 6.0, 0.3, P("서가온의 다음 15년을 1 : 1.618 위에 짓습니다.", T_BD))
text(s, s1x + 0.5, 6.92, 6.6, 0.2, P([("섹티오 디자인 스튜디오", S("med", 8, BG)), ("     제안 책임 한도윤 수석     제안번호 SEC-2026-118     2026.12.08", S("reg", 8, G2))]), check=False)
s2x, s2y, s2a, _k = CL_SQ[1]
shelf_mark(s, s2x + 1.95, s2y + 1.75, 1.15, bar=BG, arc=GOLD, alw=1.0)
text(s, s2x + 1.95, s2y + 3.05, 2.5, 0.62, P("서가온", S("semi", 34, BG, spc=-1.0), ls=1.0), check=False)
text(s, s2x + 1.98, s2y + 3.65, 2.5, 0.17, P("SEOGAON BOOKS", T_LBL_D), check=False)

# ── 전환: 200ms 수준 페이드 하나로 통일 ─────────────────────────────────
for sl in D.prs.slides:
    el = sl._element
    if el.find(qn("p:transition")) is None:
        tr = etree.Element(qn("p:transition"))
        tr.set("spd", "fast")
        etree.SubElement(tr, qn("p:fade"))
        el.find(qn("p:clrMapOvr")).addnext(tr)

_mst = D.prs.slide_master
_lst = _mst._element.find(qn("p:sldLayoutIdLst"))
_items = sorted(list(_lst), key=lambda el: _mst.part.related_part(el.get(qn("r:id"))).slide_layout.name)
for el in _items:
    _lst.remove(el)
    _lst.append(el)

NAMES = ["cover", "agenda-golden-map", "divider-spiral-01", "phi-big-number", "fibonacci-process", "divider-spiral-02",
         "ratio-fan-dark", "audit-table", "hero-line-dark", "bar-and-funnel", "golden-matrix", "divider-spiral-03",
         "mark-construction-dark", "type-scale", "format-collection", "divider-spiral-04", "fibonacci-timeline",
         "donut-dark", "hero-bar", "closing-mirror-spiral"]
D.save(os.path.join(HERE, "template.pptx"))
n_sl = len(D.prs.slides)
assert n_sl == len(NAMES), (n_sl, len(NAMES))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 2, 7, 9, 13, 14], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join("WARN " + w for w in WARN) if WARN else f"OK slides={n_sl} warn=0")
