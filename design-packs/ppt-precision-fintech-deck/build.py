# -*- coding: utf-8 -*-
"""ppt-precision-fintech-deck — renewal v5 네이티브 템플릿 (20장).
장르: 가상 결제·송금 인프라 기업 '결 페이먼츠'의 분기 실적 + 제품 업데이트(주주 서한형 덱).
시그니처 모티프: 트레이스 라인(1.75pt 인디고 + 14%→0% 면적) + 끝점 링(흰 채움·인디고 2pt).
실행: python3 build.py → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _gradfill
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────────
NAVY, MUT, IND, INDL = "0A2540", "5C6B7E", "5A55E0", "7C78F0"
LAV, NEU, SUR, SUR2, BOR, WHT = "A9A6F2", "C2CBD6", "F6F9FC", "EBF0F6", "E3E8EE", "FFFFFF"
IND_T1, IND_T2, IND_T3 = "EEEDFC", "DCDAFA", "C9C7F7"          # 인디고 틴트
NAVY_T1, NAVY_T2 = "102E50", "27476E"                            # 네이비 틴트(배경 그라디언트·네이비 위 룰)
ON_MUT = "9AACBF"                                                # 네이비 위 보조 텍스트(MUT 틴트)
IND_ON_NAVY = "2E3B88"                                           # 인디고 45% over 네이비

THEME = {
    "name": "Precision Fintech",
    "colors": {"dk1": NAVY, "lt1": WHT, "dk2": MUT, "lt2": SUR, "accent1": IND, "accent2": INDL,
               "accent3": LAV, "accent4": NEU, "accent5": IND_T3, "accent6": SUR2,
               "hlink": IND, "folHlink": INDL},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 그리드: 12열, 좌우 0.75in, 거터 0.18in ─────────────────────────────
ML, CW = 0.75, 11.833
CR = ML + CW
GUT = 0.18
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


PANEL_X = cx(7) - 0.09

MONO = face("geistmono", 400)
MONOM = face("geistmono", 500)

T_TITLE = S("semi", 28, NAVY, spc=-0.7)
T_BODY = S("reg", 12, NAVY)
T_SMALL = S("reg", 9.5, MUT)
T_SRC = S("reg", 8, MUT)
T_SRCB = S("semi", 8, MUT)
T_LBL = S(MONO, 8, MUT, spc=0.6)

L_COVER, L_PANEL, L_DIV, L_BODY, L_BLANK = "01 표지 · 네이비", "02 본문 · 7:5 패널", "03 간지", "04 본문", "05 빈 화면"

D = Deck(THEME)
D.prs.core_properties.title = "Precision Fintech — 분기 실적·제품 업데이트 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 1: L_PANEL, 2: L_DIV, 5: L_BODY, 6: L_BLANK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


# 패널 레이아웃: 제목 외 플레이스홀더 제거
for p in list(D.layouts[L_PANEL].placeholders):
    if p.placeholder_format.type not in (PP_PLACEHOLDER.TITLE,):
        p._element.getparent().remove(p._element)

bg(D.layouts[L_COVER], color=NAVY)
bg(D.layouts[L_DIV], color=NAVY)

style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.32, span(8), 1.92, 54, "semi", WHT, spc=-1.8, ls=1.04, prompt="분기·주제 (2줄 이내)")
style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 3.3, span(6), 0.7, 15, "reg", ON_MUT, ls=1.4, prompt="핵심 수치 한 줄")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.84, span(9), 1.04, 28, "semi", NAVY,
                  spc=-0.7, ls=1.08, prompt="결론 한 문장 — 주어 + 수치 + 결론 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_PANEL], PP_PLACEHOLDER.TITLE)[0], ML, 0.84, span(7), 1.04, 28, "semi", NAVY,
                  spc=-0.7, ls=1.08, prompt="결론 한 문장 (좌측 7열, 최대 2줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], cx(6), 1.15, span(6), 0.85, 44, "semi", WHT,
                  spc=-1.3, ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], cx(6), 2.1, span(5), 0.95, 14, "reg", ON_MUT,
                  ls=1.45, prompt="섹션 요약 1~2문장")

# ── 레이아웃 정적 장식 ───────────────────────────────────────────────
sc = D.scratch()


def wordmark(target, x, y, dark=True, small=False):
    c1 = WHT if dark else NAVY
    c2 = ON_MUT if dark else MUT
    d = 0.13 if small else 0.16
    shapes = [box(target, x, y + 0.045, d, d, line=INDL if dark else IND, lw=1.75, shape="oval")]
    runs = [("GYEOL", S("bold", 9 if small else 12, c1, spc=2.2)),
            ("   PAYMENTS" if not small else "   Q3 2026", S(MONO, 7.5, c2, spc=1.2))]
    shapes.append(text(target, x + d + 0.12, y, 3.4, 0.26, P(runs), wrap=False, check=False))
    return shapes


for shp in wordmark(sc, ML, 0.5):
    D.move_to_layout(shp, L_COVER)
for shp in wordmark(sc, ML, 0.5, small=True):
    D.move_to_layout(shp, L_DIV)
D.move_to_layout(D.field_box(sc.shapes, CR - 0.45, 6.98, 0.45, 0.2, S(MONO, 8, ON_MUT)), L_DIV)
D.move_to_layout(box(sc, PANEL_X, 0, W - PANEL_X, H, fill=SUR), L_PANEL)
for lname in (L_PANEL, L_BODY, L_BLANK):
    D.move_to_layout(text(sc, CR - 4.95, 6.99, 4.4, 0.2,
                          P("GYEOL PAYMENTS  ·  Q3 2026 SHAREHOLDER UPDATE", S(MONO, 7.5, MUT, spc=0.6), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.45, 6.98, 0.45, 0.2, S(MONOM, 8, NAVY)), lname)
for lname in (L_PANEL, L_BODY):
    D.move_to_layout(box(sc, CR - 0.13, 0.625, 0.11, 0.11, line=IND, lw=1.5, shape="oval"), lname)


# ── 공용 헬퍼 ────────────────────────────────────────────────────────
def kicker(s, t, c=IND, y=0.58, x=ML):
    text(s, x, y, 9, 0.22, P(t, S(MONOM, 9.5, c, spc=1.4)), wrap=False, check=False)


def title(s, t, w=None):
    w = w or span(9)
    fill_tf(s.shapes.title.text_frame, P(t, T_TITLE, ls=1.08))
    _check_fit(P(t, T_TITLE, ls=1.08), w, 1.04, label="title")


def src(s, note, source, w=None):
    runs = [("주: ", T_SRCB), (note, T_SRC), ("   출처: ", T_SRCB), (source, T_SRC)]
    text(s, ML, 6.86, w or span(9), 0.42, P(runs, ls=1.3))


def hair(s, x1, y1, x2, y2, c=BOR, w=0.75, dash=None):
    return line(s, x1, y1, x2, y2, c, w, dash=dash)


def fitw(paras, limit, label):
    w = text_fit_w(paras)
    if w > limit:
        WARN.append(f"[wide] {label}: {w:.2f}in > {limit:.2f}in")


def catmull(pts, n=12):
    ext = [pts[0]] + list(pts) + [pts[-1]]
    out = []
    for i in range(1, len(ext) - 2):
        p0, p1, p2, p3 = ext[i - 1], ext[i], ext[i + 1], ext[i + 2]
        for k in range(n):
            t = k / n
            t2, t3 = t * t, t * t * t
            out.append(tuple(0.5 * (2 * p1[j] + (-p0[j] + p2[j]) * t + (2 * p0[j] - 5 * p1[j] + 4 * p2[j] - p3[j]) * t2
                                    + (-p0[j] + 3 * p1[j] - 3 * p2[j] + p3[j]) * t3) for j in (0, 1)))
    out.append(tuple(pts[-1]))
    return out


def pline(s, pts, color, lw=1.75, alpha=None, dash=False):
    ln = poly(s, pts, line=color, lw=lw, closed=False)
    if dash:
        ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if alpha is not None:
        line_alpha(ln, alpha)
    return ln


def area(s, pts, base, stops, angle=90):
    a = poly(s, list(pts) + [(pts[-1][0], base), (pts[0][0], base)], fill=stops[0][1])
    set_fill(a, grad=stops, angle=angle)
    return a


def ring(s, x, y, d=0.16, fill=WHT, color=IND, lw=2.0, halos=(), halo_c=None, halo_a=(0.45, 0.22)):
    for k, hd in enumerate(halos):
        hh = box(s, x - hd / 2, y - hd / 2, hd, hd, line=halo_c or color, lw=0.75, shape="oval")
        line_alpha(hh, halo_a[min(k, len(halo_a) - 1)])
    return box(s, x - d / 2, y - d / 2, d, d, fill=fill, line=color, lw=lw, shape="oval")


def ser_grad(ser, stops, angle=90):
    spPr = ser._element.get_or_add_spPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    spPr.insert(0, _gradfill(stops, angle))


def cross_between(ch, val="between"):
    for el in ch._chartSpace.iter(qn("c:crossBetween")):
        el.set("val", val)


def strip_ph(s):
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)


def ph_type(s, *types):
    return [p for p in s.placeholders if p.placeholder_format.type in types][0]


# ── 데이터 (모든 장이 이 표를 공유) ──────────────────────────────────────
Q9 = ["Q3·24", "Q4·24", "Q1·25", "Q2·25", "Q3·25", "Q4·25", "Q1·26", "Q2·26", "Q3·26"]
TPV9 = [9.8, 10.9, 11.6, 12.8, 14.2, 15.6, 16.1, 17.9, 19.8]          # 조 원, 분기
# 순매출(억 원) = TPV × 테이크레이트: Q3·25 14.2×38bp=539.6 / Q2·26 17.9×40=716.0 / Q3·26 19.8×41=811.8

# ════════════════════════════════════════════════════════════════════
# 01 표지 — 수렴하는 트레이스 다발
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 네이비] 덱의 핵심 지표 하나(TPV 9개 분기)를 트레이스 다발로 추상화한 표지입니다. "
                           "수치가 바뀌면 build.py의 TPV9 배열만 고쳐 다시 빌드하고, 끝점 라벨(19.8조 원)과 하단 분기 눈금을 함께 바꿉니다. "
                           "제목은 2줄, 부제는 핵심 수치 3개를 한 줄로 씁니다.")
glow = box(s, 11.9 - 3.8, 2.7 - 3.8, 7.6, 7.6, shape="oval")
set_fill(glow, grad=[(0, INDL, 0.42), (0.7, INDL, 0.0), (1, INDL, 0.0)], kind="circle")
glow2 = box(s, -3.0, 4.2, 7.0, 7.0, shape="oval")
set_fill(glow2, grad=[(0, IND, 0.22), (0.7, IND, 0.0), (1, IND, 0.0)], kind="circle")

xs = [-0.3 + 1.525 * i for i in range(9)]
main = [(xs[i], 6.3 - (TPV9[i] - 9.8) / 10 * 3.6) for i in range(9)]
sm = catmull(main, 14)
x0, x1 = sm[0][0], sm[-1][0]


def strand(off, p=1.3):
    return [(x, y + off * (1 - (x - x0) / (x1 - x0)) ** p) for x, y in sm]


area(s, strand(0.75), 7.5, [(0, INDL, 0.16), (1, INDL, 0.0)])
area(s, sm, 7.5, [(0, IND, 0.55), (1, IND, 0.0)])
for off, a in ((1.7, 0.12), (1.2, 0.18), (0.75, 0.28), (0.38, 0.42), (-0.32, 0.4), (-0.68, 0.24), (-1.1, 0.13)):
    pline(s, strand(off), INDL, 0.75, alpha=a)
pline(s, sm, INDL, 7, alpha=0.16)
pline(s, sm, INDL, 2.5)
ex, ey = main[-1]
hair(s, ex, ey + 0.12, ex, 6.92, INDL, 0.75, dash="sysdash")
ring(s, ex, ey, 0.24, fill=NAVY, color=WHT, lw=2, halos=(0.62, 1.15, 1.8), halo_c=INDL, halo_a=(0.55, 0.3, 0.14))
text(s, 8.6, 1.38, 3.05, 1.0, [P([("19.8", S("light", 44, WHT, spc=-1.5)), (" 조 원", S("med", 13, ON_MUT))], a="r"),
                               P("TPV · Q3 2026 · 전년 대비 +39.4%", S(MONO, 8, LAV, spc=0.5), a="r")], wrap=False, check=False)
# 정밀 눈금자
hair(s, 0, 6.92, W, 6.92, NAVY_T2, 0.75)
for i in range(1, 9):
    hair(s, xs[i], 6.78, xs[i], 6.92, ON_MUT if i < 8 else WHT, 0.75)
    for k in (1, 2):
        mx = xs[i] - 1.525 * k / 3
        if mx > 0:
            hair(s, mx, 6.87, mx, 6.92, NAVY_T2, 0.75)
    text(s, xs[i] - 0.4, 6.98, 0.8, 0.2, P(Q9[i], S(MONO, 7.5, WHT if i == 8 else ON_MUT, spc=0.4), a="c"),
         wrap=False, check=False)
text(s, ML, 0.98, 6, 0.22, P("Q3 2026  ·  SHAREHOLDER UPDATE", S(MONOM, 9.5, LAV, spc=1.6)), wrap=False, check=False)
text(s, CR - 4.5, 0.53, 4.5, 0.22, P("2026.11.12  ·  주주·투자자 배포용", S(MONO, 8, ON_MUT, spc=0.6), a="r"),
     wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("2026년 3분기\n실적과 제품 업데이트", S("semi", 54, WHT, spc=-1.8), ls=1.04))
_check_fit(P("2026년 3분기\n실적과 제품 업데이트", S("semi", 54, WHT, spc=-1.8), ls=1.04), span(8), 1.92, label="cover title")
sub = ph_type(s, PP_PLACEHOLDER.SUBTITLE)
fill_tf(sub.text_frame, P("결제액 19.8조 원 · 순매출 811.8억 원 · 첫 영업흑자 분기", S("reg", 15, ON_MUT), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 덱 지도 막대
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 목차. 행마다 섹션 번호·제목·포함 장·덱 지도(20칸 막대에서 해당 쪽만 인디고)를 둡니다. "
                          "장 수가 바뀌면 덱 지도의 칸 수와 쪽 범위를 함께 고칩니다. 섹션은 3~5개를 권장합니다.")
kicker(s, "CONTENTS")
title(s, "세 갈래로 읽는 3분기 — 실적, 제품, 지역")
rows = [("01", "재무 실적", "TPV 추이 · 순매출 브리지 · 매출 구성 · 핵심 지표 8개 · 수익성", (4, 9)),
        ("02", "제품 업데이트", "스마트 라우팅 · 결제 실패율 · 셀프 온보딩 · 가맹점 코호트 · 즉시 정산", (10, 15)),
        ("03", "지역 확장", "해외 코리도 · 2027 시장 로드맵 · 2027 가이던스", (16, 19)),
        ("—", "마무리", "4분기 실적 발표 일정과 IR 연락처", (20, 20))]
y0, rh = 2.12, 1.08
mx0, mx1 = cx(7) + 0.1, CR - 1.05
cw20 = (mx1 - mx0 - 19 * 0.035) / 20
text(s, mx0, y0 - 0.26, 1, 0.18, P("p.01", S(MONO, 7.5, MUT)), wrap=False, check=False)
text(s, mx1 - 1, y0 - 0.26, 1, 0.18, P("p.20", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)
for i, (num, name, desc, (pa, pb)) in enumerate(rows):
    y = y0 + i * rh
    hair(s, ML, y, CR, y, BOR if i else NAVY, 0.75)
    text(s, ML, y + 0.14, 1.3, 0.8, P(num, S("light", 40, IND if i < 3 else NEU, spc=-1.2)), wrap=False, check=False)
    text(s, cx(2), y + 0.2, span(5), 0.42, P(name, S("semi", 20, NAVY, spc=-0.4)))
    text(s, cx(2), y + 0.64, span(5), 0.28, P(desc, T_SMALL))
    for k in range(20):
        on = pa <= k + 1 <= pb
        box(s, mx0 + k * (cw20 + 0.035), y + 0.46, cw20, 0.12, fill=IND if on else SUR2)
    pg = f"p.{pa:02d}" if pa == pb else f"p.{pa:02d}–{pb:02d}"
    text(s, CR - 0.95, y + 0.42, 0.95, 0.22, P(pg, S(MONOM, 9, NAVY), a="r"), wrap=False, check=False)
hair(s, ML, y0 + 4 * rh, CR, y0 + 4 * rh, BOR, 0.75)

# ════════════════════════════════════════════════════════════════════
# 03 한눈에 — 240pt 숫자 + 원장
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[05 빈 화면] 쇼피스 큰 숫자 장. 덱에서 가장 중요한 숫자 하나를 240pt Light로 두고, 9pt 캡션과 트레이스 스파크라인으로 근거를 붙입니다. "
                           "오른쪽 원장은 카드가 아니라 헤어라인으로 구분한 5행 목록입니다 — 행을 늘리지 말고 3~5행을 유지합니다.")
kicker(s, "Q3 2026  ·  AT A GLANCE")
text(s, ML, 0.92, span(8), 0.42, P("결제액이 2년 만에 두 배가 됐다", S("semi", 20, NAVY, spc=-0.4)))
big = P([("19.8", S("light", 240, NAVY, spc=-9)), ("조 원", S("semi", 30, NAVY, spc=-0.5))], ls=1.0)
fitw([big], span(8) + 0.3, "glance big")
text(s, ML - 0.12, 1.25, span(8) + 0.4, 3.5, big, wrap=False, check=False)
text(s, ML, 4.72, span(8), 0.22, P("분기 총결제액(TPV), 2026년 3분기  ·  전년 동기 14.2조 원 대비 +39.4%  ·  2년 전 9.8조 원의 2.02배",
                                    S("reg", 9, MUT)))
spx = [ML + i * span(8) / 8 for i in range(9)]
spt = [(spx[i], 6.42 - (TPV9[i] - 9.8) / 10 * 1.05) for i in range(9)]
spl = catmull(spt, 10)
area(s, spl, 6.5, [(0, IND, 0.16), (1, IND, 0.0)])
hair(s, ML, 6.5, spx[-1], 6.5, BOR, 0.75)
for xq in spx:
    hair(s, xq, 6.5, xq, 6.56, NEU, 0.75)
pline(s, spl, IND, 1.75)
ring(s, spt[-1][0], spt[-1][1], 0.15)
text(s, ML, 6.1, 0.6, 0.2, P("9.8", S(MONO, 8, MUT)), wrap=False, check=False)
text(s, spx[-1] + 0.14, spt[-1][1] - 0.12, 0.7, 0.24, P("19.8", S("semi", 10, IND)), wrap=False, check=False)
text(s, ML, 6.6, 1, 0.18, P("Q3·24", S(MONO, 7.5, MUT)), wrap=False, check=False)
text(s, spx[-1] - 1, 6.6, 1, 0.18, P("Q3·26", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)
lx, lw_ = cx(9), CR - cx(9)
ledger = [("순매출", "811.8", "억 원", "+50.4% YoY"), ("테이크레이트", "41", "bp", "+3bp YoY"),
          ("승인 성공률", "98.7", "%", "+0.8%p YoY"), ("조정 EBITDA 마진", "18.0", "%", "+7.0%p YoY"),
          ("활성 가맹점", "48,200", "곳", "+32.1% YoY")]
for k, (lab, val, unit, dlt) in enumerate(ledger):
    y = 1.0 + k * 1.0
    hair(s, lx, y, CR, y, NAVY if k == 0 else BOR, 0.75)
    text(s, lx, y + 0.13, lw_ * 0.6, 0.22, P(lab, S("med", 9.5, MUT)), wrap=False, check=False)
    text(s, lx, y + 0.13, lw_, 0.22, P(dlt, S(MONOM, 8.5, IND), a="r"), wrap=False, check=False)
    text(s, lx, y + 0.38, lw_, 0.52, P([(val, S("semi", 26, NAVY, spc=-0.8)), (" " + unit, S("med", 11, MUT))]),
         wrap=False, check=False)
hair(s, lx, 6.0, CR, 6.0, BOR, 0.75)
src(s, "TPV는 환불 차감 전 총결제액, 분기 합계.", "결 페이먼츠 분기 집계(가상), 2026.10", w=span(8))

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════


def dy(x):
    return 6.75 - 2.35 * (max(x + 0.2, 0) / 13.7) ** 1.5


def divider(num, ttl, lead, pages, ring_x, total="03"):
    s = D.slide(L_DIV, notes=f"[03 간지] 섹션 {num}. 거대한 Thin 번호가 화면 아래로 잘려 나가고, 트레이스 위 끝점 링이 덱 진행 위치(1/3·2/3·끝)를 표시합니다. "
                             "제목·요약은 플레이스홀더, 포함 장 목록은 텍스트 상자입니다. 섹션을 늘리면 링 x 위치를 진행률에 맞춰 옮깁니다.")
    text(s, 0.05, 2.25, 8.5, 6.0, P(num, S("thin", 420, IND_ON_NAVY, spc=-18), ls=1.0), wrap=False, check=False)
    allp = [(x / 10.0, dy(x / 10.0)) for x in range(-2, 136)]
    solid = [p for p in allp if p[0] <= ring_x] + [(ring_x, dy(ring_x))]
    rest = [(ring_x, dy(ring_x))] + [p for p in allp if p[0] > ring_x]
    area(s, solid, 7.5, [(0, INDL, 0.4), (1, INDL, 0.0)])
    pline(s, solid, INDL, 6, alpha=0.15)
    pline(s, solid, INDL, 2.0)
    if len(rest) > 1:
        pline(s, rest, INDL, 1.0, alpha=0.5, dash=True)
    ry = dy(ring_x)
    ring(s, ring_x, ry, 0.22, fill=NAVY, color=WHT, lw=2, halos=(0.58, 1.05), halo_c=INDL)
    lab = P(f"SECTION {num} / {total}", S(MONO, 8, LAV, spc=0.8), a="r" if ring_x > 11 else "l")
    if ring_x > 11:
        text(s, ring_x - 2.45, ry - 0.62, 2.1, 0.2, lab, wrap=False, check=False)
    else:
        text(s, ring_x + 0.32, ry - 0.5, 2.2, 0.2, lab, wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(ttl, S("semi", 44, WHT, spc=-1.3), ls=1.0))
    _check_fit(P(ttl, S("semi", 44, WHT, spc=-1.3), ls=1.0), span(6), 0.85, label="div title")
    body = ph_type(s, PP_PLACEHOLDER.BODY)
    fill_tf(body.text_frame, P(lead, S("reg", 14, ON_MUT), ls=1.45))
    _check_fit(P(lead, S("reg", 14, ON_MUT), ls=1.45), span(5), 0.95, label="div lead")
    for j, (pg, t) in enumerate(pages):
        y = 3.3 + j * 0.38
        text(s, cx(6), y, 0.5, 0.25, P(pg, S(MONO, 9, LAV)), wrap=False, check=False)
        text(s, cx(6) + 0.5, y - 0.02, span(5), 0.28, P(t, S("reg", 12, WHT)))
    return s


divider("01", "재무 실적", "TPV 19.8조 원, 순매출 811.8억 원, 조정 EBITDA 마진 18.0%. 첫 영업흑자 분기의 숫자를 차례로 본다.",
        [("05", "TPV는 8분기 연속 늘었다"), ("06", "순매출 증가분의 78%는 결제량에서"), ("07", "해외 송금 비중 25.0%"),
         ("08", "핵심 지표 8개"), ("09", "조정 EBITDA 마진 18.0%")], 4.6)

# ════════════════════════════════════════════════════════════════════
# 05 히어로 라인 차트 — TPV 9개 분기
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 히어로 라인 차트. 면적 차트(뒤)와 라인 차트(앞) 두 개가 같은 플롯 영역에 정확히 겹쳐 있습니다 — 데이터를 바꿀 때 두 차트 모두 replace_data 합니다. "
                          "끝점 링·이벤트 점선·우측 콜아웃은 오버레이 도형이므로 마지막 점 좌표에 맞춰 함께 옮깁니다. 이벤트 주석은 3개 이하로 둡니다.")
kicker(s, "01 재무 실적  —  TPV")
title(s, "TPV는 8분기 연속 늘어 2년 만에 두 배가 됐다")
chx, chy, chw, chh = ML, 1.35, CW, 5.2
PL = (0.035, 0.08, 0.80, 0.85)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(chx, chy, chw, chh, PL, 9, 100, 22)
for gv in (10, 20):
    hair(s, PX, vy(gv), PX + PW, vy(gv), BOR, 0.5)
    text(s, ML - 0.02, vy(gv) - 0.1, 0.5, 0.2, P(f"{gv}조", S(MONO, 7.5, MUT)), wrap=False, check=False)
cd = CategoryChartData(); cd.categories = Q9; cd.add_series("TPV(조 원)", TPV9, number_format='0.0')
cha = s.shapes.add_chart(XL_CHART_TYPE.AREA, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(cha, 9, MUT, plot_layout=PL)
axis_style(cha.value_axis, visible=False); cha.value_axis.minimum_scale = 0; cha.value_axis.maximum_scale = 22
axis_style(cha.category_axis, visible=False)
sa = cha.plots[0].series[0]
ser_grad(sa, [(0, IND, 0.24), (1, IND, 0.0)])
sa.format.line.fill.background()
cross_between(cha)
chart_fonts(cha)
cd = CategoryChartData(); cd.categories = Q9; cd.add_series("TPV(조 원)", TPV9, number_format='0.0')
chl = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(chl, 9, MUT, plot_layout=PL)
axis_style(chl.value_axis, visible=False); chl.value_axis.minimum_scale = 0; chl.value_axis.maximum_scale = 22
axis_style(chl.category_axis, MUT, 9, line=BOR)
sl = chl.plots[0].series[0]
sl.smooth = False
sl.marker.style = XL_MARKER_STYLE.NONE
sl.format.line.color.rgb = rgb(IND); sl.format.line.width = Pt(2.5)
dl = sl.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.ABOVE
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(9); dl.font.color.rgb = rgb(NAVY)
cross_between(chl)
chart_fonts(chl)
for i, yy in ((2, "2025.01\n베트남 송금 코리도 개통"), (4, "2025.09\n태국 현지 매입 개시"), (7, "2026.05\n스마트 라우팅 출시")):
    hair(s, cc(i), vy(TPV9[i]) + 0.1, cc(i), PY + PH, IND, 0.75, dash="sysdash")
    text(s, cc(i) + 0.07, PY + PH - 0.46, 1.7, 0.4, P(yy, S("reg", 8.5, NAVY), ls=1.2))
ring(s, cc(8), vy(19.8), 0.16, halos=(0.44,), halo_a=(0.35,))
rx = PX + PW + 0.35
cy0 = vy(19.8) - 0.12
text(s, rx, cy0, CR - rx, 0.62, P("+39.4%", S("light", 40, IND, spc=-1.2)), wrap=False, check=False)
text(s, rx, cy0 + 0.67, CR - rx, 0.45, P("전년 동기 대비\nQ3·25 14.2조 → 19.8조 원", S("reg", 9, MUT), ls=1.3))
hair(s, rx, cy0 + 1.33, CR, cy0 + 1.33)
text(s, rx, cy0 + 1.47, CR - rx, 0.5, P("42.1%", S("light", 28, NAVY, spc=-0.8)), wrap=False, check=False)
text(s, rx, cy0 + 1.97, CR - rx, 0.45, P("2년 연평균 성장률(CAGR)\nQ3·24 9.8조 → 19.8조 원", S("reg", 9, MUT), ls=1.3))
src(s, "TPV는 환불 차감 전 총결제액, 분기 합계. CAGR = (19.8 ÷ 9.8)^(1/2) − 1.", "결 페이먼츠 분기 집계(가상), 2026.10")

# ════════════════════════════════════════════════════════════════════
# 06 워터폴 — 순매출 브리지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 워터폴(네이티브 누적 막대 + 투명 기준 계열). 합계는 회색·인디고, 증가는 라벤더, 감소는 흰 채움 + 회색 외곽선입니다. "
                          "값을 바꾸면 기준 계열(누적 시작점)을 다시 계산하고, 값 라벨·점선 커넥터·그룹 브래킷을 막대 위치에 맞춰 옮깁니다. 증분 합계 = 기말 − 기초를 반드시 맞춥니다.")
kicker(s, "01 재무 실적  —  순매출 브리지")
title(s, "순매출 증가분 272.2억 원의 78%는 결제량 증가에서 나왔다")
cats = ["Q3·25", "국내 볼륨", "일본", "동남아", "기타 지역", "SaaS 믹스", "수수료 인하", "Q3·26"]
vals = [539.6, 117.8, 34.2, 41.8, 19.0, 79.2, 19.8, 811.8]
base = [0, 539.6, 657.4, 691.6, 733.4, 752.4, 811.8, 0]
lab = ["539.6", "+117.8", "+34.2", "+41.8", "+19.0", "+79.2", "−19.8", "811.8"]
chx, chy, chw, chh = ML, 2.05, span(8), 4.45
PL = (0.0, 0.14, 1.0, 0.72)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(chx, chy, chw, chh, PL, 8, 55, 900)
cd = CategoryChartData(); cd.categories = cats
cd.add_series("기준", base, number_format='0.0'); cd.add_series("값", vals, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 900
axis_style(ch.category_axis, MUT, 9, line=BOR)
pl = ch.plots[0]; pl.gap_width = 55; pl.overlap = 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
for i in range(8):
    if i == 0:
        fill_of(sv.points[i].format, NEU)
    elif i == 7:
        fill_of(sv.points[i].format, IND)
    elif i == 6:
        fill_of(sv.points[i].format, WHT, line=MUT, lw=0.75)
    else:
        fill_of(sv.points[i].format, LAV)
chart_fonts(ch)
for i in range(8):
    top = base[i] + vals[i] if i != 6 else 831.6
    st = S("semi", 10, IND) if i == 7 else (S("semi", 10, NAVY) if i == 0 else S("reg", 9, NAVY))
    text(s, cc(i) - 0.5, vy(top) - 0.25, 1.0, 0.22, P(lab[i], st, a="c"), wrap=False, check=False)
lv = [539.6, 657.4, 691.6, 733.4, 752.4, 831.6, 811.8]
for i in range(7):
    hair(s, cc(i) + bw / 2, vy(lv[i]), cc(i + 1) - bw / 2, vy(lv[i]), MUT, 0.5, dash="sysdash")
for (a_, b_, t_) in ((1, 4, "볼륨 효과 +212.8"), (5, 6, "단가 효과 +59.4")):
    xl, xr, yb = cc(a_) - bw / 2, cc(b_) + bw / 2, 2.3
    hair(s, xl, yb, xr, yb, MUT, 0.75); hair(s, xl, yb, xl, yb + 0.07, MUT, 0.75); hair(s, xr, yb, xr, yb + 0.07, MUT, 0.75)
    text(s, (xl + xr) / 2 - 1.1, yb - 0.24, 2.2, 0.2, P(t_, S(MONOM, 8, MUT, spc=0.3), a="c"), wrap=False, check=False)
rx = cx(8) + 0.1
rw = CR - rx
text(s, rx, 2.1, rw, 0.85, P([("+272.2", S("light", 48, IND, spc=-1.5)), (" 억 원", S("semi", 14, IND))]), wrap=False, check=False)
text(s, rx, 2.95, rw, 0.45, P("순매출 증가, 전년 동기 대비 +50.4%\n539.6억 → 811.8억 원", S("reg", 9.5, MUT), ls=1.3))
hair(s, rx, 3.6, CR, 3.6)
text(s, rx, 3.74, rw, 0.28, P("볼륨 효과  +212.8억 원", S("semi", 13, NAVY)))
text(s, rx, 4.06, rw, 0.68, P("TPV 5.6조 원 증가 × 전년 테이크레이트 38bp. 국내 117.8 · 일본 34.2 · 동남아 41.8 · 기타 19.0", S("reg", 10, MUT), ls=1.38))
hair(s, rx, 4.86, CR, 4.86)
text(s, rx, 5.0, rw, 0.28, P("단가 효과  +59.4억 원", S("semi", 13, NAVY)))
text(s, rx, 5.32, rw, 0.68, P("SaaS·즉시 정산 비중 확대 +4bp(+79.2), 영세 가맹점 수수료 인하 −1bp(−19.8). TPV 19.8조 원 기준", S("reg", 10, MUT), ls=1.38))
src(s, "볼륨 효과 = TPV 증가분 × Q3·25 테이크레이트, 단가 효과 = Q3·26 TPV × 테이크레이트 변화. 단위 억 원.", "결 페이먼츠 관리회계(가상)")

# ════════════════════════════════════════════════════════════════════
# 07 도넛 + 7:5 패널 — 매출 구성
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_PANEL, notes="[02 본문 · 7:5 패널] 좌측 7열은 표와 해석, 우측 5열 #F6F9FC 패널은 차트입니다. 도넛은 3조각 이하만 씁니다. "
                           "데이터를 바꾸면 도넛 바깥 직접 라벨(각 조각 중심각 방향)과 가운데 합계를 함께 고칩니다. 강조 조각은 하나만 인디고입니다.")
kicker(s, "01 재무 실적  —  매출 구성")
title(s, "해외 송금 비중이 1년 새 19.0%에서 25.0%로 올랐다", w=span(7))
segs = [("국내 결제 처리", 360.2, 486.9, "60.0%", "+35.2%", NEU), ("해외 송금", 102.4, 203.0, "25.0%", "+98.2%", IND),
        ("소프트웨어·부가서비스", 77.0, 121.9, "15.0%", "+58.3%", LAV)]
tb = Table(s, ML, 2.25, [2.55, 1.05, 1.05, 0.95, 1.228], [0.42, 0.62, 0.62, 0.62, 0.56])
for c, h_ in enumerate(["사업", "Q3·25", "Q3·26", "비중", "전년 대비"]):
    tb.cell(0, c, P(h_, S(MONO, 8, IND if c == 2 else MUT, spc=0.4), a="l" if c == 0 else "r"), anchor="b", mb=0.06)
tb.hline(0, NAVY, 0.75)
for r, (nm, a_, b_, sh, yo, col) in enumerate(segs, start=1):
    hl = col == IND
    tb.cell(r, 0, P(nm, S("semi" if hl else "med", 11.5, NAVY)), ml=0.3)
    tb.cell(r, 1, P(f"{a_:,.1f}", S("reg", 11.5, MUT), a="r"))
    tb.cell(r, 2, P(f"{b_:,.1f}", S("semi", 11.5, NAVY), a="r"))
    tb.cell(r, 3, P(sh, S("semi" if hl else "reg", 11.5, IND if hl else NAVY), a="r"))
    tb.cell(r, 4, P(yo, S("med", 11.5, NAVY), a="r"))
    tb.hline(r, BOR, 0.75)
tb.cell(4, 0, P("합계", S("semi", 11.5, NAVY)), ml=0.3)
for c, v in ((1, "539.6"), (2, "811.8"), (3, "100%"), (4, "+50.4%")):
    tb.cell(4, c, P(v, S("semi", 11.5, NAVY), a="r"))
tb.finalize()
for r, seg in enumerate(segs, start=1):
    x_, y_, w_, h_ = tb.cell_xy(r, 0)
    box(s, x_ + 0.08, y_ + h_ / 2 - 0.06, 0.12, 0.12, fill=seg[5])
text(s, ML, 5.42, 1.6, 0.75, P("37%", S("light", 44, IND, spc=-1.2)), wrap=False, check=False)
text(s, ML + 1.55, 5.52, span(7) - 1.55, 0.6, P("전체 증가분 272.2억 원 가운데 해외 송금 몫(100.6억 원). 국내 126.7억 원, SaaS 44.9억 원.",
                                                S("reg", 10, MUT), ls=1.4))
dcx, dcy, dd = (PANEL_X + W) / 2, 4.3, 3.3
cd = CategoryChartData(); cd.categories = [x[0] for x in segs]
cd.add_series("Q3·26 순매출(억 원)", [x[2] for x in segs], number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dcx - dd / 2), E(dcy - dd / 2), E(dd), E(dd), cd).chart
chart_base(ch, 9, MUT, plot_layout=(0, 0, 1, 1))
dn = ch.plots[0]._element
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "70")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
ser = ch.plots[0].series[0]
for i, seg in enumerate(segs):
    fill_of(ser.points[i].format, seg[5], line=SUR, lw=2.0)
chart_fonts(ch)
text(s, dcx - 1.2, dcy - 0.42, 2.4, 0.55, P("811.8", S("semi", 30, NAVY, spc=-0.8), a="c"), wrap=False, check=False)
text(s, dcx - 1.2, dcy + 0.14, 2.4, 0.2, P("억 원  ·  Q3·26 순매출", S(MONO, 8, MUT), a="c"), wrap=False, check=False)
ang = [108, 261, 333]
for (nm, a_, b_, sh, yo, col), aa in zip(segs, ang):
    r_ = dd / 2 + 0.42
    lx_ = dcx + r_ * math.sin(math.radians(aa)); ly_ = dcy - r_ * math.cos(math.radians(aa))
    short = {"국내 결제 처리": "국내 결제", "해외 송금": "해외 송금", "소프트웨어·부가서비스": "SaaS"}[nm]
    text(s, lx_ - 0.55, ly_ - 0.25, 1.1, 0.5, [P(sh, S("semi", 13, IND if col == IND else NAVY), a="c"),
                                               P(short, S("reg", 8.5, MUT), a="c")], wrap=False, check=False)
src(s, "순매출 = 결제 수수료 − 카드사·매입사 원가 + SaaS 구독료. 단위 억 원.", "결 페이먼츠 관리회계(가상)", w=span(7))

# ════════════════════════════════════════════════════════════════════
# 08 핵심 지표 표 — 스파크라인 열
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 스코어카드 표(네이티브 표). 이번 분기 열만 #F6F9FC 면 단차로 구분하고, 마지막 열은 5분기 트레이스 스파크라인(오버레이 자유형)입니다. "
                          "행 값을 바꾸면 build.py의 KPI 배열로 다시 빌드해 스파크라인을 갱신합니다. 지표는 6~9행을 권장합니다.")
kicker(s, "01 재무 실적  —  핵심 지표")
title(s, "핵심 지표 8개가 모두 전년 동기보다 나아졌다")
KPI = [("TPV", "조 원", [14.2, 15.6, 16.1, 17.9, 19.8], "14.2", "17.9", "19.8", "+39.4%", "+10.6%"),
       ("순매출", "억 원", [539.6, 608.4, 627.9, 716.0, 811.8], "539.6", "716.0", "811.8", "+50.4%", "+13.4%"),
       ("테이크레이트", "bp", [38, 39, 39, 40, 41], "38", "40", "41", "+3bp", "+1bp"),
       ("승인 성공률", "%", [97.9, 98.0, 98.2, 98.4, 98.7], "97.9", "98.4", "98.7", "+0.8%p", "+0.3%p"),
       ("활성 가맹점", "곳", [36500, 39800, 42300, 45100, 48200], "36,500", "45,100", "48,200", "+32.1%", "+6.9%"),
       ("해외 TPV 비중", "%", [13.4, 15.8, 18.0, 20.7, 22.2], "13.4", "20.7", "22.2", "+8.8%p", "+1.5%p"),
       ("조정 EBITDA", "억 원", [59.4, 74.0, 85.2, 112.4, 146.1], "59.4", "112.4", "146.1", "+146.0%", "+30.0%"),
       ("조정 EBITDA 마진", "%", [11.0, 12.2, 13.6, 15.7, 18.0], "11.0", "15.7", "18.0", "+7.0%p", "+2.3%p")]
colw = [2.6, 0.95, 1.2, 1.2, 1.45, 1.3, 1.3, 1.833]
tb = Table(s, ML, 2.05, colw, [0.45] + [0.5] * 8)
hdr = ["지표", "단위", "Q3·25", "Q2·26", "Q3·26", "전년 대비", "전분기 대비", "5분기 추세"]
for c, h_ in enumerate(hdr):
    tb.cell(0, c, P(h_, S(MONOM if c == 4 else MONO, 8, IND if c == 4 else MUT, spc=0.4),
                    a="l" if c in (0, 1) else ("c" if c == 7 else "r")), anchor="b", mb=0.07, mr=0.12)
    tb.fill(0, 4, SUR)
tb.hline(0, NAVY, 0.75)
for r, (nm, un, ser5, a_, b_, c_, yo, qo) in enumerate(KPI, start=1):
    tb.cell(r, 0, P(nm, S("semi", 11.5, NAVY)))
    tb.cell(r, 1, P(un, S("reg", 9, MUT)))
    tb.cell(r, 2, P(a_, S("reg", 11.5, MUT), a="r"), mr=0.12)
    tb.cell(r, 3, P(b_, S("reg", 11.5, MUT), a="r"), mr=0.12)
    tb.cell(r, 4, P(c_, S("semi", 12.5, NAVY), a="r"), mr=0.12)
    tb.cell(r, 5, P(yo, S("med", 11.5, NAVY), a="r"), mr=0.12)
    tb.cell(r, 6, P(qo, S("reg", 11.5, MUT), a="r"), mr=0.12)
    tb.fill(r, 4, SUR)
    tb.hline(r, BOR, 0.75)
tb.finalize()
for r, k in enumerate(KPI, start=1):
    x_, y_, w_, h_ = tb.cell_xy(r, 7)
    v = k[2]; lo, hi = min(v), max(v)
    pts = [(x_ + 0.35 + i * (w_ - 0.7) / 4, y_ + h_ - 0.13 - (v[i] - lo) / (hi - lo) * (h_ - 0.26)) for i in range(5)]
    area(s, pts, y_ + h_ - 0.09, [(0, IND, 0.16), (1, IND, 0.0)])
    pline(s, pts, IND, 1.25)
    ring(s, pts[-1][0], pts[-1][1], 0.075, lw=1.25)
src(s, "승인 성공률·마진은 분기 평균. 해외 TPV 비중 = 국외 가맹점·송금 TPV ÷ 전체 TPV. 조정 EBITDA = 영업이익 + 감가상각비 + 주식보상비용.",
    "결 페이먼츠 분기 집계(가상)")

# ════════════════════════════════════════════════════════════════════
# 09 색면 선언 — EBITDA 마진 18.0%
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 네이비 → 인디고 색면] 표지 레이아웃을 재사용하고 플레이스홀더를 지운 뒤 슬라이드 배경을 #5A55E0→#7C78F0 동일 색상 2스톱으로 덮었습니다. "
                           "250pt 숫자 하나와 결론 2줄만 둡니다. 덱 전체에서 색면 장은 1~2장으로 제한합니다.")
strip_ph(s)
bg(s, grad=[(0, IND), (1, INDL)], angle=30)
for k, dd_ in enumerate((2.2, 3.4, 4.6)):
    hh = box(s, 12.0 - dd_ / 2, 5.05 - dd_ / 2, dd_, dd_, line=WHT, lw=0.75, shape="oval")
    line_alpha(hh, (0.3, 0.18, 0.1)[k])
mpts = [(-0.2, 6.82), (0.9, 6.75), (3.675, 6.46), (6.45, 6.12), (9.225, 5.61), (12.0, 5.05)]
mv = [None, 11.0, 12.2, 13.6, 15.7, 18.0]
mq = [None, "Q3·25", "Q4·25", "Q1·26", "Q2·26", "Q3·26"]
msm = catmull(mpts, 12)
area(s, msm, 7.5, [(0, WHT, 0.28), (1, WHT, 0.0)])
pline(s, msm, WHT, 2.0)
for i in range(1, 6):
    px_, py_ = mpts[i]
    if i < 5:
        box(s, px_ - 0.04, py_ - 0.04, 0.08, 0.08, fill=WHT, shape="oval")
    text(s, px_ - 0.5, py_ - 0.36, 1.0, 0.2, P(f"{mv[i]:.1f}%", S(MONOM, 8.5, WHT), a="c"), wrap=False, check=False)
    text(s, px_ - 0.5, 7.08, 1.0, 0.2, P(mq[i], S(MONO, 7.5, IND_T2), a="c"), wrap=False, check=False)
ring(s, 12.0, 5.05, 0.22, fill=IND, color=WHT, lw=2)
kicker(s, "ADJ. EBITDA MARGIN  ·  Q3 2026", c=IND_T2, y=1.0)
bigm = P([("18.0", S("light", 250, WHT, spc=-10)), ("%", S("light", 80, WHT, spc=-1))], ls=1.0)
fitw([bigm], 8.8, "margin big")
text(s, 0.45, 1.2, 9.0, 3.9, bigm, wrap=False, check=False)
text(s, 9.3, 1.45, CR - 9.3, 1.7, P("1년 만에 7.0%p 올랐다.\n처음으로 영업이익 52.0억 원을 냈다.", S("semi", 20, WHT, spc=-0.4), ls=1.3))
text(s, 9.3, 3.3, CR - 9.3, 0.95, P("조정 EBITDA 146.1억 원 ÷ 순매출 811.8억 원. 전년 동기 11.0%(59.4억 ÷ 539.6억 원). 출처: 결 페이먼츠 분기 집계(가상)",
                                     S("reg", 9, IND_T2), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 10 간지 02
# ════════════════════════════════════════════════════════════════════
divider("02", "제품 업데이트", "스마트 라우팅으로 결제 실패율을 1.3%까지 낮췄고, 셀프 온보딩 v2와 즉시 정산을 출시했다.",
        [("11", "실패율 개선 0.8%p의 출처"), ("12", "결제 실패율 2.1% → 1.3%"), ("13", "셀프 온보딩 v2 퍼널"),
         ("14", "가맹점 코호트 매출 유지율"), ("15", "즉시 정산 — 30초")], 8.3)

# ════════════════════════════════════════════════════════════════════
# 11 결제 흐름도 — 스마트 라우팅
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 프로세스 다이어그램. 노드는 #F6F9FC 알약(보더 없음), 커넥터는 1.5pt 인디고, 강조 노드 1개만 인디고 채움입니다. 번호 원 배지는 쓰지 않고 모노 STEP 라벨을 씁니다. "
                          "하단 분해 막대는 폭이 기여도(%p)에 비례하므로 값을 바꾸면 세그먼트 폭을 다시 계산합니다.")
kicker(s, "02 제품 업데이트  —  스마트 라우팅")
title(s, "결제 실패율 개선 0.8%p 가운데 0.5%p는 스마트 라우팅에서 나왔다")
cyM, nh = 3.875, 0.85


def node(x, y, w, h, t1, t2, active=False, size=12):
    box(s, x, y, w, h, fill=IND if active else SUR, shape="round", adj=[0.1], anchor="m", inset=0.16,
        paras=[P(t1, S("semi", size, WHT if active else NAVY)), P(t2, S("reg", 8.5, IND_T2 if active else MUT), sb=2)])


node(0.75, cyM - nh / 2, 1.95, nh, "가맹점 결제 요청", "카드 · 간편결제 · 계좌")
node(3.15, cyM - nh / 2, 1.95, nh, "리스크 스코어링", "3DS 간소화 · 40ms")
node(5.55, cyM - nh / 2, 2.05, nh, "스마트 라우터", "매입사별 승인 확률 예측", active=True)
acq = [("매입사 A", "라우팅 비중 52%", 2.95), ("매입사 B", "라우팅 비중 31%", 3.875), ("매입사 C", "라우팅 비중 17%", 4.8)]
for t1, t2, c_ in acq:
    node(8.1, c_ - 0.31, 1.85, 0.62, t1, t2, size=11)
node(10.55, cyM - nh / 2, CR - 10.55, nh, "승인 98.7%", "Q3·26 분기 평균")
for x_, lab_ in ((0.75, "STEP 01"), (3.15, "STEP 02"), (5.55, "STEP 03"), (10.55, "STEP 05")):
    text(s, x_, cyM - nh / 2 - 0.24, 1.0, 0.18, P(lab_, S(MONO, 7.5, MUT, spc=0.6)), wrap=False, check=False)
text(s, 8.1, 5.17, 1.85, 0.18, P("STEP 04  ·  매입사 3곳", S(MONO, 7.5, MUT, spc=0.6)), wrap=False, check=False)
line(s, 2.70, cyM, 3.15, cyM, IND, 1.5, tail="triangle")
line(s, 5.10, cyM, 5.55, cyM, IND, 1.5, tail="triangle")
line(s, 7.60, cyM, 7.85, cyM, IND, 1.5)
line(s, 7.85, 2.95, 7.85, 4.8, IND, 1.5)
for _, _, c_ in acq:
    line(s, 7.85, c_, 8.1, c_, IND, 1.5, tail="triangle")
    line(s, 9.95, c_, 10.25, c_, IND, 1.5)
line(s, 10.25, 2.95, 10.25, 4.8, IND, 1.5)
line(s, 10.25, cyM, 10.55, cyM, IND, 1.5, tail="triangle")
line(s, 9.025, 2.64, 9.025, 2.36, IND, 1.25, dash="dash")
line(s, 9.025, 2.36, 6.575, 2.36, IND, 1.25, dash="dash")
line(s, 6.575, 2.36, 6.575, 3.45, IND, 1.25, dash="dash", tail="triangle")
text(s, 6.7, 2.1, 2.3, 0.22, P("소프트 거절 → 0.3초 안에 재라우팅", S("med", 8.5, IND)), wrap=False, check=False)
text(s, ML, 5.45, span(12), 0.24, P([("실패율 개선 0.8%p의 분해", S("semi", 10, NAVY)),
                                     ("   Q3·25 2.1% → Q3·26 1.3%, 막대 폭 = 기여도", S("reg", 9, MUT))]))
lev = [(0.1, NEU, "3DS 간소화 −0.1%p", "인증 단계 이탈 감소", NAVY), (0.2, LAV, "재시도 로직 −0.2%p", "소프트 거절 자동 재시도", NAVY),
       (0.5, IND, "스마트 라우팅 −0.5%p", "승인 확률 기반 매입사 선택", IND)]
xx = ML
for v, col, t1, t2, tc in lev:
    w_ = CW * v / 0.8
    box(s, xx, 5.8, w_ - 0.03, 0.26, fill=col)
    text(s, xx, 6.14, w_ - 0.05, 0.22, P(t1, S("semi", 9.5, tc)), wrap=False, check=False)
    fitw([P(t1, S("semi", 9.5, tc))], w_ - 0.05, "lever label")
    text(s, xx, 6.38, w_ - 0.05, 0.2, P(t2, S("reg", 8.5, MUT)), wrap=False, check=False)
    xx += w_
src(s, "실패율 = 1 − 승인 성공률, 분기 평균. 라우팅 비중은 Q3·26 승인 건수 기준.", "결 페이먼츠 결제 로그(가상)")

# ════════════════════════════════════════════════════════════════════
# 12 월별 막대 — 결제 실패율
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 세로 막대(네이티브) + 우측 큰 숫자 해석. 출시 이전은 회색, 이후는 라벤더, 최신 1개만 인디고입니다. 0에서 시작합니다(잘린 축 금지). "
                          "출시 시점 점선과 연도 라벨은 오버레이이므로 막대 개수가 바뀌면 x 위치를 다시 계산합니다.")
kicker(s, "02 제품 업데이트  —  결제 실패율")
title(s, "결제 실패율은 15개월 만에 2.1%에서 1.3%로 내려왔다")
FR = [2.1, 2.1, 2.1, 2.0, 2.0, 1.9, 1.9, 1.8, 1.8, 1.7, 1.6, 1.4, 1.3, 1.3, 1.3]
MO = ["7월", "8월", "9월", "10월", "11월", "12월", "1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월"]
chx, chy, chw, chh = ML, 2.05, span(8), 4.4
PL = (0.0, 0.14, 1.0, 0.74)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(chx, chy, chw, chh, PL, 15, 60, 2.5)
cd = CategoryChartData(); cd.categories = MO; cd.add_series("월별 실패율(%)", FR, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 2.5
axis_style(ch.category_axis, MUT, 8.5, line=BOR)
pl = ch.plots[0]; pl.gap_width = 60
ser = pl.series[0]
fill_of(ser.format, NEU)
for i in range(15):
    fill_of(ser.points[i].format, IND if i == 14 else (LAV if i >= 10 else NEU))
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.0'; dl.number_format_is_linked = False; dl.font.size = Pt(8.5); dl.font.color.rgb = rgb(NAVY)
chart_fonts(ch)
xl_ = PX + 10 * PW / 15
hair(s, xl_, 2.3, xl_, PY + PH, IND, 0.75, dash="sysdash")
text(s, xl_ + 0.07, 2.18, 2.4, 0.2, P("2026.05  스마트 라우팅 출시", S("semi", 8.5, IND)), wrap=False, check=False)
for i, yr in ((0, "2025"), (6, "2026")):
    hair(s, PX + i * PW / 15, PY + PH, PX + i * PW / 15, PY + PH + 0.42, BOR, 0.75)
    text(s, PX + i * PW / 15 + 0.05, PY + PH + 0.27, 0.6, 0.18, P(yr, S(MONO, 7.5, MUT)), wrap=False, check=False)
rx = cx(8) + 0.1; rw = CR - rx
text(s, rx, 2.15, rw, 0.2, P("1,000건당 실패 건수, 2026.09", S(MONO, 8, MUT, spc=0.4)), wrap=False, check=False)
text(s, rx - 0.05, 2.32, rw, 1.6, P([("13", S("light", 110, IND, spc=-4)), (" 건", S("semi", 18, IND))], ls=1.0), wrap=False, check=False)
text(s, rx, 3.95, rw, 0.42, P("2025년 7월 21건에서 8건 줄었다.\n실패 거래 −38%", S("reg", 9.5, MUT), ls=1.35))
hair(s, rx, 4.6, CR, 4.6)
text(s, rx, 4.75, rw, 0.5, P([("1,584", S("semi", 24, NAVY, spc=-0.6)), (" 억 원", S("med", 11, MUT))]), wrap=False, check=False)
text(s, rx, 5.28, rw, 0.62, P("분기 TPV 19.8조 원에서 실패율 0.8%p가 줄어 되살아난 결제액(19.8조 × 0.8%).", S("reg", 9.5, MUT), ls=1.38))
src(s, "월별 실패율 = 승인 실패 건수 ÷ 승인 요청 건수, 사용자 취소 제외.", "결 페이먼츠 결제 로그(가상)")

# ════════════════════════════════════════════════════════════════════
# 13 퍼널 — 셀프 온보딩 v2 (전년 고스트 막대)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 퍼널. 가운데 정렬 깔때기가 아니라 좌측 정렬 막대이고 폭은 건수에 비례합니다. 각 단계 아래 얇은 회색 막대가 전년 동기(고스트)입니다. "
                          "핵심 단계 1개만 인디고입니다. 건수를 바꾸면 폭 = 최대폭 × 건수 ÷ 첫 단계 건수로 다시 계산합니다.")
kicker(s, "02 제품 업데이트  —  셀프 온보딩 v2")
title(s, "셀프 온보딩 v2 이후 신청 가맹점의 54.4%가 90일 안에 활성화된다")
FUN = [("신청", 9600, None, 8100, None), ("서류 심사 통과", 7680, "80.0%", 5670, "70.0%"),
       ("첫 결제", 6144, "80.0%", 4253, "75.0%"), ("90일 활성", 5222, "85.0%", 3317, "78.0%")]
Wm = span(7)
for k, (nm, n_, cv, g_, gcv) in enumerate(FUN):
    y = 2.2 + k * 1.05
    wb = Wm * n_ / 9600
    key = k == 3
    box(s, ML, y, wb, 0.56, fill=IND if key else SUR2, shape="round", adj=[0.14], anchor="m", inset=0.18,
        paras=P([(nm, S("semi", 11.5, WHT if key else NAVY)), (f"   {n_:,}", S("reg", 11.5, WHT if key else NAVY))]))
    if cv:
        text(s, ML + wb + 0.14, y + 0.17, 1.2, 0.22, P(f"→ {cv}", S(MONOM, 9, IND)), wrap=False, check=False)
    wg = Wm * g_ / 9600
    box(s, ML, y + 0.64, wg, 0.07, fill=NEU)
    gl = f"Q3·25  {g_:,}" + (f"  ·  {gcv}" if gcv else "")
    text(s, ML + wg + 0.1, y + 0.585, 2.2, 0.18, P(gl, S(MONO, 7.5, MUT)), wrap=False, check=False)
box(s, ML, 6.42, 0.22, 0.1, fill=SUR2)
text(s, ML + 0.3, 6.38, 2.6, 0.18, P("2026.04–06 신청 코호트", S(MONO, 7.5, MUT)), wrap=False, check=False)
box(s, ML + 2.6, 6.44, 0.22, 0.06, fill=NEU)
text(s, ML + 2.9, 6.38, 2.6, 0.18, P("2025.04–06 (전년 동기)", S(MONO, 7.5, MUT)), wrap=False, check=False)
rx = cx(9); rw = CR - rx
text(s, rx, 2.2, rw, 0.2, P("가입 심사 소요 시간", S(MONO, 8, MUT, spc=0.4)), wrap=False, check=False)
text(s, rx - 0.04, 2.36, rw, 1.3, P([("0.9", S("light", 80, IND, spc=-3)), (" 일", S("semi", 18, IND))], ls=1.0), wrap=False, check=False)
text(s, rx, 3.72, rw, 0.66, P("셀프 온보딩 v1 3.2일에서 72% 줄었다. 사업자 진위·서류 OCR을 자동 조회한다.", S("reg", 9.5, MUT), ls=1.38))
hair(s, rx, 4.55, CR, 4.55)
text(s, rx, 4.68, rw, 0.55, P("54.4%", S("semi", 28, NAVY, spc=-0.8)), wrap=False, check=False)
text(s, rx, 5.24, rw, 0.66, P("신청 → 90일 활성 전환율. 전년 동기 41.0%에서 13.4%p 올랐다.", S("reg", 9.5, MUT), ls=1.38))
src(s, "90일 활성 = 가입 후 90일 안에 월 결제 10건 이상. 전환율은 직전 단계 대비.", "결 페이먼츠 온보딩 로그(가상), 2026.09 마감")

# ════════════════════════════════════════════════════════════════════
# 14 코호트 히트맵 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 코호트 히트맵(네이티브 표). 셀 채움은 인디고 명도 6단계뿐이며 범례를 반드시 붙입니다. 강조 열(+12M)은 인디고 1.5pt 외곽선 오버레이입니다. "
                          "새 반기가 마감되면 대각선 한 칸씩 채우고 맨 아래 코호트 행을 추가합니다.")
kicker(s, "02 제품 업데이트  —  가맹점 코호트")
title(s, "2025년 상반기 코호트의 12개월 매출 유지율은 134%로, 2년 전보다 13%p 높다")
COH = [("2023 상반기", "3,800", [100, 112, 121, 129, 136, 142, 147]), ("2023 하반기", "4,600", [100, 114, 124, 133, 140, 146]),
       ("2024 상반기", "5,900", [100, 116, 127, 137, 145]), ("2024 하반기", "7,400", [100, 118, 131, 141]),
       ("2025 상반기", "9,200", [100, 121, 134]), ("2025 하반기", "10,800", [100, 123]), ("2026 상반기", "12,100", [100])]
BINS = [(100, SUR, NAVY, "100"), (110, IND_T1, NAVY, "110–119"), (120, IND_T2, NAVY, "120–129"),
        (130, IND_T3, NAVY, "130–139"), (140, LAV, NAVY, "140–144"), (145, IND, WHT, "145+")]


def binof(v):
    out = BINS[0]
    for b in BINS:
        if v >= b[0]:
            out = b
    return out


tb = Table(s, ML, 2.1, [1.45, 1.05] + [0.9] * 7, [0.52] + [0.5] * 7)
tb.cell(0, 0, P("가입 코호트", S(MONO, 8, MUT, spc=0.4)), anchor="b", mb=0.07)
tb.cell(0, 1, P("신규 가맹점", S(MONO, 8, MUT, spc=0.4), a="r"), anchor="b", mb=0.07, mr=0.12)
for j, (a_, b_) in enumerate([("가입", "0"), ("+6M", "6개월"), ("+12M", "12개월"), ("+18M", "18개월"), ("+24M", "24개월"),
                               ("+30M", "30개월"), ("+36M", "36개월")]):
    tb.cell(0, 2 + j, [P(a_, S(MONOM, 8.5, IND if j == 2 else NAVY), a="c"), P(b_, S("reg", 7.5, MUT), a="c")], anchor="b", mb=0.05)
tb.hline(0, NAVY, 0.75)
for r, (nm, n_, vs) in enumerate(COH, start=1):
    tb.cell(r, 0, P(nm, S("med", 10.5, NAVY)))
    tb.cell(r, 1, P(n_, S("reg", 10.5, MUT), a="r"), mr=0.12)
    for j in range(7):
        if j < len(vs):
            b = binof(vs[j])
            tb.cell(r, 2 + j, P(str(vs[j]), S("semi" if b[2] == WHT else "med", 10.5, b[2]), a="c"))
            tb.fill(r, 2 + j, b[1])
            for side in ("L", "R", "T", "B"):
                tb.border(r, 2 + j, side, WHT, 1.5)
    tb.hline(r, BOR, 0.75, cols=[0, 1])
tb.finalize()
x_, y_, w_, h_ = tb.cell_xy(1, 4)
box(s, x_, y_, w_, 5 * 0.5, line=IND, lw=1.5)
lgx = ML
text(s, lgx, 6.32, 1.4, 0.18, P("매출 유지율(가입=100)", S(MONO, 7.5, MUT)), wrap=False, check=False)
lgx += 1.55
for b in BINS:
    box(s, lgx, 6.34, 0.3, 0.14, fill=b[1], line=BOR if b[1] == SUR else None, lw=0.5)
    text(s, lgx + 0.36, 6.32, 0.75, 0.18, P(b[3], S(MONO, 7.5, MUT)), wrap=False, check=False)
    lgx += 1.12
rx = 10.0; rw = CR - rx
text(s, rx, 2.15, rw, 0.2, P("+12M 매출 유지율", S(MONO, 8, MUT, spc=0.4)), wrap=False, check=False)
text(s, rx - 0.04, 2.32, rw, 1.2, P([("134", S("light", 72, IND, spc=-2.5)), (" %", S("semi", 18, IND))], ls=1.0), wrap=False, check=False)
text(s, rx, 3.55, rw, 0.62, P("2025년 상반기 가입 코호트. 2023년 상반기 121%보다 13%p 높다.", S("reg", 9.5, MUT), ls=1.38))
hair(s, rx, 4.35, CR, 4.35)
text(s, rx, 4.5, rw, 1.0, P("해외 결제와 SaaS 부가서비스를 함께 쓰는 가맹점이 늘면서 가입 첫해의 매출 확장이 빨라졌다.", S("reg", 10.5, NAVY), ls=1.42))
text(s, rx, 5.65, rw, 0.2, P("최장 코호트 +36M  147", S(MONOM, 8, IND)), wrap=False, check=False)
src(s, "매출 유지율 = 코호트의 반기 순매출 ÷ 가입 반기 순매출 × 100, 이탈 가맹점 포함. +6M = 가입 후 6개월.", "결 페이먼츠 가맹점 원장(가상), 2026.06 마감")

# ════════════════════════════════════════════════════════════════════
# 15 인용 + 시간 축척 — 즉시 정산
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[05 빈 화면 · #F6F9FC 배경] 인용 + 축척 대비 쇼피스. 같은 축 위에서 24시간(전폭 막대)과 30초(점 하나)를 나란히 놓아 차이를 크기로 보여 줍니다. "
                           "인용은 가상 인물만 쓰고 이름·직함·이용 시점을 밝힙니다. 비율(1/2,880)은 실제로 계산해 적습니다.")
bg(s, color=SUR)
kicker(s, "02 제품 업데이트  —  즉시 정산")
hair(s, ML, 1.22, ML + 0.6, 1.22, IND, 2.0)
text(s, ML, 1.42, span(9), 2.1, P("“매출이 다음 날 아침이 아니라 결제 30초 뒤에 통장에 찍힌다. 그 돈으로 그날 재고를 다시 채운다.”",
                                  S("semi", 32, NAVY, spc=-0.9), ls=1.22))
text(s, ML, 3.62, span(9), 0.25, P([("정하린", S("semi", 10, NAVY)), ("  —  꽃 배송 가맹점 ‘오후의 정원’ 대표 · 2026년 7월부터 즉시 정산 이용 (가상 인물)", S("reg", 10, MUT))]))
rx = 10.0; rw = CR - rx
text(s, rx, 1.42, rw, 0.55, P([("6,300", S("semi", 30, NAVY, spc=-0.8)), (" 곳", S("med", 12, MUT))]), wrap=False, check=False)
text(s, rx, 2.0, rw, 0.62, P("즉시 정산 이용 가맹점. 활성 가맹점의 13.1%, 2026년 7월 출시.", S("reg", 9.5, MUT), ls=1.38))
text(s, ML, 4.5, 4, 0.24, P("기존 D+1 정산", S("semi", 10.5, NAVY)), wrap=False, check=False)
text(s, CR - 2, 4.5, 2, 0.24, P("24시간", S(MONOM, 9, NAVY), a="r"), wrap=False, check=False)
box(s, ML, 4.86, CW, 0.1, fill=NEU)
for hr in range(25):
    xh = ML + CW * hr / 24
    major = hr % 6 == 0
    hair(s, xh, 5.02, xh, 5.02 + (0.12 if major else 0.05), MUT if major else NEU, 0.75)
    if major and 0 < hr < 24:
        text(s, xh - 0.4, 5.18, 0.8, 0.18, P(f"{hr}h", S(MONO, 7.5, MUT), a="c"), wrap=False, check=False)
text(s, ML, 5.18, 0.6, 0.18, P("0h", S(MONO, 7.5, MUT)), wrap=False, check=False)
text(s, CR - 0.6, 5.18, 0.6, 0.18, P("24h", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)
text(s, ML, 5.62, 4, 0.24, P("즉시 정산", S("semi", 10.5, IND)), wrap=False, check=False)
ring(s, ML + 0.08, 6.08, 0.16, fill=IND, color=IND, lw=1, halos=(0.44, 0.8), halo_a=(0.4, 0.18))
text(s, ML + 0.55, 5.95, 8, 0.28, P([("30초", S("semi", 14, IND)), ("   같은 축 위에서 기존 대기 시간의 1/2,880", S("reg", 9.5, MUT))]),
     wrap=False, check=False)
src(s, "즉시 정산 = 승인 후 정산 지급까지 중앙값 30초(2026.09). 기존 D+1은 영업일 익일 09시 지급. 86,400초 ÷ 30초 = 2,880.", "결 페이먼츠 정산 로그(가상)")

# ════════════════════════════════════════════════════════════════════
# 16 간지 03
# ════════════════════════════════════════════════════════════════════
divider("03", "지역 확장", "해외 TPV가 4.4조 원으로 전체의 22.2%가 됐다. 2027년 말까지 운영 시장을 8개로 늘린다.",
        [("17", "해외 코리도 지도"), ("18", "2027 시장 로드맵"), ("19", "2027 가이던스")], 12.0)

# ════════════════════════════════════════════════════════════════════
# 17 코리도 지도 — 경위선 위 허브·스포크
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 개념 지도. 경위선(0.5pt 헤어라인) 위에 허브(인디고 채움 + 동심원)와 코리도 곡선(1.5pt 인디고), 예정 시장은 회색 점선입니다. "
                          "노드 지름은 TPV의 제곱근에 비례합니다. 좌측 표 값을 바꾸면 노드 라벨과 지름을 함께 고칩니다.")
kicker(s, "03 지역 확장  —  해외 코리도")
title(s, "해외 TPV가 1년 새 2.3배로 늘어 전체의 22.2%가 됐다")
tb = Table(s, ML, 2.15, [1.15, 0.85, 0.85, 0.974], [0.4] + [0.46] * 5)
for c, h_ in enumerate(["지역", "Q3·25", "Q3·26", "전년 대비"]):
    tb.cell(0, c, P(h_, S(MONO, 8, IND if c == 2 else MUT, spc=0.4), a="l" if c == 0 else "r"), anchor="b", mb=0.06)
tb.hline(0, NAVY, 0.75)
REG = [("국내", "12.3", "15.4", "+25.2%"), ("일본", "1.2", "2.1", "+75.0%"), ("동남아", "0.5", "1.6", "+220.0%"),
       ("기타", "0.2", "0.7", "+250.0%")]
for r, (a_, b_, c_, d_) in enumerate(REG, start=1):
    tb.cell(r, 0, P(a_, S("med", 11, NAVY)))
    tb.cell(r, 1, P(b_, S("reg", 11, MUT), a="r"))
    tb.cell(r, 2, P(c_, S("semi", 11, NAVY), a="r"))
    tb.cell(r, 3, P(d_, S("reg", 11, NAVY), a="r"))
    tb.hline(r, BOR, 0.75)
for c, v in enumerate(["합계", "14.2", "19.8", "+39.4%"]):
    tb.cell(5, c, P(v, S("semi", 11, NAVY), a="l" if c == 0 else "r"))
tb.finalize()
text(s, ML, 2.0 - 0.02, span(4), 0.16, P("TPV, 조 원", S(MONO, 7, MUT)), wrap=False, check=False)
text(s, ML, 5.05, span(4), 0.85, P("22.2%", S("light", 54, IND, spc=-1.6)), wrap=False, check=False)
text(s, ML, 5.92, span(4), 0.45, P("해외 TPV 비중, Q3·26\n전년 동기 13.4% → 22.2%", S("reg", 9, MUT), ls=1.3))
mx_, my_, mw_, mh_ = 4.85, 2.05, CR - 4.85, 4.55
box(s, mx_, my_, mw_, mh_, fill=SUR, shape="round", adj=[0.025])
for k in range(15):
    xg = 5.1 + k * 0.5
    hair(s, xg, my_ + 0.12, xg, my_ + mh_ - 0.12, BOR, 0.5)
for k in range(10):
    yg = 2.3 + k * 0.45
    hair(s, mx_ + 0.12, yg, mx_ + mw_ - 0.12, yg, BOR, 0.5)


def geo(lon, lat):
    return 5.5 + (lon - 96) * 0.14, 2.55 + (40 - lat) * 0.083


SEOUL = geo(127.0, 37.5)
CITIES = [("도쿄", geo(139.7, 35.7), 2.1, "도쿄 · 일본", "2.1조 · +75.0%", "r", True),
          ("호찌민", geo(106.7, 10.8), 0.9, "호찌민 · 베트남", "0.9조 · +125.0%", "r", True),
          ("방콕", geo(100.5, 13.8), 0.7, "방콕 · 태국", "0.7조 · +600.0%", "l", True),
          ("싱가포르", geo(103.8, 1.35), 0.5, "싱가포르 · 정산 허브", "0.5조 · 2026.04 가동", "l", True),
          ("자카르타", geo(106.8, -6.2), 0, "자카르타", "2026.12 예정", "r", False),
          ("마닐라", geo(121.0, 14.6), 0, "마닐라", "2027.06 예정", "r", False),
          ("타이베이", geo(121.5, 25.0), 0, "타이베이", "2027.10 예정", "r", False)]


def arc(p0, p2, bulge):
    mx2, my2 = (p0[0] + p2[0]) / 2, (p0[1] + p2[1]) / 2
    dx, dy_ = p2[0] - p0[0], p2[1] - p0[1]
    L = math.hypot(dx, dy_)
    c = (mx2 - dy_ / L * bulge * L, my2 + dx / L * bulge * L)
    return [((1 - t) ** 2 * p0[0] + 2 * (1 - t) * t * c[0] + t * t * p2[0],
             (1 - t) ** 2 * p0[1] + 2 * (1 - t) * t * c[1] + t * t * p2[1]) for t in [i / 30 for i in range(31)]]


for nm, p, tpv, l1, l2, side, live in CITIES:
    if not live:
        continue                      # 예정 시장은 코리도 없이 점선 노드만
    b_ = {"도쿄": -0.18, "싱가포르": 0.35}.get(nm, 0.16)
    pline(s, arc(SEOUL, p, b_), IND, 1.5, alpha=0.85)
ring(s, SEOUL[0], SEOUL[1], 0.62 * 0.62, fill=IND, color=IND, lw=1, halos=(0.75, 1.15), halo_a=(0.45, 0.22))
text(s, SEOUL[0] - 2.25, SEOUL[1] - 0.25, 1.75, 0.5, [P("서울 · 국내", S("semi", 10, NAVY), a="r"),
                                                       P("15.4조 · +25.2%", S(MONO, 8, MUT), a="r")], wrap=False, check=False)
for nm, (px_, py_), tpv, l1, l2, side, live in CITIES:
    d_ = 0.62 * math.sqrt(tpv / 15.4) if live else 0.13
    if live:
        ring(s, px_, py_, max(d_, 0.12), fill=WHT, color=IND, lw=2)
    else:
        box(s, px_ - d_ / 2, py_ - d_ / 2, d_, d_, fill=SUR, line=MUT, lw=1, dash="sysdash", shape="oval")
    if live:
        paras = [P(l1, S("semi", 9.5, NAVY), a="l" if side == "r" else "r"), P(l2, S(MONO, 7.5, MUT), a="l" if side == "r" else "r")]
        hh = 0.42
    else:
        paras = [P([(l1 + "  ", S("med", 9, MUT)), (l2, S(MONO, 7.5, MUT))], a="l")]
        hh = 0.22
    if side == "r":
        text(s, px_ + 0.18, py_ - (0.2 if live else 0.11), 2.0, hh, paras, wrap=False, check=False)
    else:
        text(s, px_ - 2.18, py_ - 0.2, 2.0, hh, paras, wrap=False, check=False)  # 좌측 라벨
ring(s, 10.75, 6.33, 0.12, lw=1.75)
text(s, 10.9, 6.25, 0.8, 0.18, P("운영 중", S(MONO, 7.5, MUT)), wrap=False, check=False)
box(s, 11.65, 6.27, 0.12, 0.12, fill=SUR, line=MUT, lw=1, dash="sysdash", shape="oval")
text(s, 11.82, 6.25, 0.7, 0.18, P("예정", S(MONO, 7.5, MUT)), wrap=False, check=False)
src(s, "지역은 가맹점 소재지·송금 도착국 기준. 기타 0.7조 원 = 싱가포르 0.5 + 기타 0.2. 지도는 개념도이며 실제 축척과 다르다.", "결 페이먼츠 분기 집계(가상)")

# ════════════════════════════════════════════════════════════════════
# 18 로드맵 — 월 눈금 타임라인 + 진입 단계 간트
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문] 타임라인 + 간트. 48개월 눈금자 위에 지난 마일스톤은 흰 링, 다음 마일스톤은 인디고 채움, 예정은 회색 점선 링입니다. 현재 시점은 인디고 세로 점선. "
                          "월 폭(mw)이 고정이므로 날짜만 바꾸면 위치가 자동 계산됩니다 — build.py의 MS·GANTT 배열을 고칩니다.")
kicker(s, "03 지역 확장  —  2027 로드맵")
title(s, "2027년 말까지 운영 시장을 5개에서 8개로 늘린다")
mw = CW / 48


def mxm(y, m):
    return ML + ((y - 2024) * 12 + (m - 1) + 0.5) * mw


def msx(y, m):
    return ML + ((y - 2024) * 12 + (m - 1)) * mw


TY = 3.35
now = msx(2026, 12)
hair(s, ML, TY, now, TY, NAVY, 1.25)
hair(s, now, TY, CR, TY, NEU, 1.25, dash="dash")
for k in range(49):
    xk = ML + k * mw
    yr = k % 12 == 0
    hair(s, xk, TY + 0.03, xk, TY + (0.14 if yr else 0.07), MUT if yr else NEU, 0.75)
    if yr and k < 48:
        text(s, xk + 0.04, TY + 0.1, 0.6, 0.18, P(str(2024 + k // 12), S(MONO, 7.5, MUT)), wrap=False, check=False)
MS = [(2024, 3, "일본 매입 라이선스", "past"), (2025, 1, "베트남 송금 코리도", "past"), (2025, 9, "태국 현지 매입", "past"),
      (2026, 4, "싱가포르 정산 허브", "past"), (2026, 12, "인도네시아 현지 매입", "next"), (2027, 6, "필리핀 송금 코리도", "future"),
      (2027, 10, "대만 현지 매입", "future")]
for i, (y, m, nm, st) in enumerate(MS):
    xm = mxm(y, m)
    if i <= 4:
        ly, align, bx = 2.1, "l", xm
        hair(s, xm, ly + 0.5, xm, TY - 0.1, NEU, 0.75)
    else:
        ly = 3.78
        bx = (xm - 1.4) if i == 5 else 11.18
        align = "r"
        hair(s, xm, TY + 0.1, xm, ly - 0.02, NEU, 0.75)
    paras = [P(f"{y}.{m:02d}" + ("  NEXT" if st == "next" else ""), S(MONOM if st == "next" else MONO, 8, IND if st == "next" else MUT), a=align),
             P(nm, S("semi", 10, NAVY if st != "future" else MUT), a=align)]
    if align == "l":
        text(s, bx, ly, 1.65, 0.46, paras, wrap=False, check=False)
    else:
        text(s, bx, ly, 1.4, 0.46, paras, wrap=False, check=False)
    if st == "past":
        ring(s, xm, TY, 0.13, lw=2)
    elif st == "next":
        ring(s, xm, TY, 0.19, fill=IND, color=IND, lw=1, halos=(0.46,), halo_a=(0.4,))
    else:
        box(s, xm - 0.065, TY - 0.065, 0.13, 0.13, fill=WHT, line=MUT, lw=1, dash="sysdash", shape="oval")
hair(s, now, 2.0, now, 6.15, IND, 0.75, dash="sysdash")
text(s, now + 0.06, 4.33, 1.3, 0.18, P("2026.11 현재", S(MONOM, 7.5, IND)), wrap=False, check=False)
text(s, ML, 4.3, 4, 0.22, P("신규 3개 시장 진입 단계", S("semi", 9.5, MUT)), wrap=False, check=False)
GANTT = [("인도네시아", "현지 매입", [((2026, 2), (2026, 10), NEU), ((2026, 10), (2026, 12), LAV), ((2026, 12), (2028, 1), IND)]),
         ("필리핀", "송금 코리도", [((2026, 9), (2027, 4), NEU), ((2027, 4), (2027, 6), LAV), ((2027, 6), (2028, 1), IND)]),
         ("대만", "현지 매입", [((2027, 1), (2027, 8), NEU), ((2027, 8), (2027, 10), LAV), ((2027, 10), (2028, 1), IND)])]
for r, (nm, sub_, segs_) in enumerate(GANTT):
    y = 4.62 + r * 0.55
    hair(s, ML, y + 0.42, CR, y + 0.42, BOR, 0.5)
    text(s, ML, y + 0.02, 2.5, 0.36, P([(nm, S("semi", 11, NAVY)), ("  " + sub_, S(MONO, 7.5, MUT))]), wrap=False, check=False)
    for k, ((ya, ma), (yb, mb), col) in enumerate(segs_):
        xa, xb = msx(ya, ma), msx(yb, mb)
        bb = box(s, xa, y + 0.08, xb - xa - 0.02, 0.24, fill=col)
        if k == 0:
            text(s, xa + 0.08, y + 0.1, xb - xa - 0.1, 0.2, P("라이선스 심사", S("reg", 8, NAVY)), wrap=False, check=False)
        if k == 2:
            text(s, xa + 0.08, y + 0.1, max(xb - xa - 0.1, 0.5), 0.2, P("상용 운영", S("semi", 8, WHT)), wrap=False, check=False)
lgx = ML
for col, t_ in ((NEU, "라이선스 심사"), (LAV, "파일럿"), (IND, "상용 운영")):
    box(s, lgx, 6.38, 0.26, 0.12, fill=col)
    text(s, lgx + 0.33, 6.35, 1.2, 0.18, P(t_, S(MONO, 7.5, MUT)), wrap=False, check=False)
    lgx += 1.45
src(s, "운영 시장 = 현지 매입 또는 송금 코리도를 상용 운영하는 국가(한국·일본·베트남·태국·싱가포르). 일정은 2026.11 기준 계획.", "결 페이먼츠 사업개발실(가상)")

# ════════════════════════════════════════════════════════════════════
# 19 가이던스 — 범위 막대 + 패널 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_PANEL, notes="[02 본문 · 7:5 패널] 가이던스. 좌측은 네이티브 누적 막대(기준 + 범위 계열), 우측 패널은 가이던스 표와 전제입니다. 범위는 하단·상단을 모두 적고 그 근거 곱셈을 각주에 둡니다. "
                           "가이던스 열만 흰 면으로 띄워(면 단차) 강조합니다.")
kicker(s, "03 지역 확장  —  2027 가이던스")
title(s, "2027년 TPV 가이던스는 98~104조 원, 성장률 30~38%", w=span(7))
chx, chy, chw, chh = ML, 2.1, span(7), 4.4
PL = (0.0, 0.16, 1.0, 0.72)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(chx, chy, chw, chh, PL, 3, 80, 115)
cd = CategoryChartData(); cd.categories = ["2025", "2026E", "2027 가이던스"]
cd.add_series("기준", [54.2, 75.4, 98.0], number_format='0.0'); cd.add_series("범위", [0, 0, 6.0], number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 115
axis_style(ch.category_axis, NAVY, 10, line=BOR)
pl = ch.plots[0]; pl.gap_width = 80; pl.overlap = 100
s0, s1 = pl.series
for i, col in enumerate((NEU, NEU, IND)):
    fill_of(s0.points[i].format, col)
fill_of(s1.format, LAV)
chart_fonts(ch)
text(s, ML, 2.08, 3, 0.18, P("연간 TPV, 조 원", S(MONO, 7.5, MUT)), wrap=False, check=False)
for i, (v, t_) in enumerate(((54.2, "54.2"), (75.4, "75.4"), (104.0, "98~104"))):
    text(s, cc(i) - 0.9, vy(v) - 0.42, 1.8, 0.36, P(t_, S("semi", 16 if i == 2 else 14, IND if i == 2 else NAVY, spc=-0.3), a="c"),
         wrap=False, check=False)
for i, (va, vb, t_) in enumerate(((54.2, 75.4, "+39.1%"), (75.4, 98.0, "+30.0~37.9%"))):
    xa_, xb_ = cc(i) + bw / 2 + 0.06, cc(i + 1) - bw / 2 - 0.06
    hair(s, xa_, vy(va), xb_, vy(vb), MUT, 0.75, dash="sysdash")
    text(s, (xa_ + xb_) / 2 - 0.9, (vy(va) + vy(vb)) / 2 - 0.36, 1.8, 0.2, P(t_, S(MONOM, 8.5, NAVY), a="c"), wrap=False, check=False)
text(s, cc(2) + bw / 2 + 0.08, vy(101) - 0.1, 1.0, 0.2, P("범위 6.0", S(MONO, 7.5, MUT)), wrap=False, check=False)
px0 = PANEL_X + 0.32; pw0 = CR - px0
text(s, px0, 2.1, pw0, 0.2, P("GUIDANCE  ·  2026.11 발표", S(MONOM, 8, IND, spc=0.8)), wrap=False, check=False)
tb = Table(s, px0, 2.4, [1.75, 1.3, pw0 - 3.05], [0.42] + [0.6] * 4)
for c, h_ in enumerate(["지표", "2026E", "2027 가이던스"]):
    tb.cell(0, c, P(h_, S(MONOM if c == 2 else MONO, 8, IND if c == 2 else MUT, spc=0.4), a="l" if c == 0 else "r"), anchor="b", mb=0.06, mr=0.1)
tb.fill(0, 2, WHT)
tb.hline(0, NAVY, 0.75)
GUI = [("TPV", "75.4조", "98~104조"), ("순매출", "3,041.3억", "4,018~4,472억"), ("테이크레이트", "40.3bp", "41~43bp"),
       ("조정 EBITDA 마진", "16.8%", "20~23%")]
for r, (a_, b_, c_) in enumerate(GUI, start=1):
    tb.cell(r, 0, P(a_, S("med", 11, NAVY)))
    tb.cell(r, 1, P(b_, S("reg", 11, MUT), a="r"), mr=0.1)
    tb.cell(r, 2, P(c_, S("semi", 12, NAVY), a="r"), mr=0.1)
    tb.fill(r, 2, WHT)
    tb.hline(r, BOR, 0.75)
tb.finalize()
text(s, px0, 5.3, pw0, 0.22, P("전제", S("semi", 9.5, NAVY)), wrap=False, check=False)
text(s, px0, 5.55, pw0, 1.0, [P("4분기 TPV 21.6조 원(+38.5% YoY), 조정 EBITDA 168.3억 원", S("reg", 9, MUT), bullet="–", ls=1.3),
                              P("인도네시아 2026.12 · 필리핀 2027.06 · 대만 2027.10 상용화", S("reg", 9, MUT), bullet="–", ls=1.3),
                              P("국내 카드 수수료율 동결, 1달러 = 1,380원", S("reg", 9, MUT), bullet="–", ls=1.3)])
src(s, "2026E = 1~3분기 실적 + 4분기 가이던스. 순매출 범위 = 98조 × 41bp ~ 104조 × 43bp.", "결 페이먼츠 경영계획(가상), 2026.11", w=span(7))

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 트레이스가 가이던스 원뿔로 열린다
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 네이비] 마무리. 표지의 트레이스가 Q3·26 끝점 링에 닿은 뒤 가이던스 범위 원뿔로 열립니다. 원뿔은 개념도이며 수치는 우측 라벨(연간 98~104조 원)로만 말합니다. "
                           "다음 발표일·IR 연락처·문서 번호를 바꿔 씁니다. 연락처는 예시 도메인(.example)을 실제 주소로 교체합니다.")
cxs = [-0.2 + 0.95 * i for i in range(9)]
cpts = [(cxs[i], 6.6 - (TPV9[i] - 9.8) * 0.2) for i in range(9)]
csm = catmull(cpts, 12)
ex, ey = cpts[-1]
glow = box(s, ex - 3.4, ey - 3.4, 6.8, 6.8, shape="oval")
set_fill(glow, grad=[(0, INDL, 0.35), (0.7, INDL, 0.0), (1, INDL, 0.0)], kind="circle")
cone = poly(s, [(ex, ey), (12.15, 2.56), (12.15, 3.16)], fill=INDL)
set_fill(cone, grad=[(0, INDL, 0.45), (1, INDL, 0.12)], angle=0)
pline(s, [(ex, ey), (12.15, 2.56)], INDL, 1.0, alpha=0.8, dash=True)
pline(s, [(ex, ey), (12.15, 3.16)], INDL, 1.0, alpha=0.8, dash=True)
area(s, csm, 7.5, [(0, IND, 0.5), (1, IND, 0.0)])
for off, a in ((0.6, 0.25), (0.3, 0.4), (-0.3, 0.3)):
    pline(s, [(x, y + off * (1 - (x - csm[0][0]) / (ex - csm[0][0])) ** 1.3) for x, y in csm], INDL, 0.75, alpha=a)
pline(s, csm, INDL, 6, alpha=0.15)
pline(s, csm, INDL, 2.5)
ring(s, ex, ey, 0.24, fill=NAVY, color=WHT, lw=2, halos=(0.62, 1.15), halo_c=INDL, halo_a=(0.5, 0.25))
text(s, ex - 1.6, ey + 0.25, 1.45, 0.42, [P("Q3·26", S(MONO, 7.5, ON_MUT), a="r"), P("19.8조 원", S("semi", 11, WHT), a="r")],
     wrap=False, check=False)
text(s, 10.0, 1.78, CR - 10.0, 0.62, [P("2027 연간 TPV 가이던스", S(MONO, 7.5, LAV, spc=0.6), a="r"),
                                       P("98~104조 원", S("semi", 18, WHT, spc=-0.4), a="r")], wrap=False, check=False)
hair(s, 0, 6.92, W, 6.92, NAVY_T2, 0.75)
QL = Q9 + ["Q4·26", "Q1·27", "Q2·27", "Q3·27", "Q4·27"]
for i in range(1, 14):
    xq = -0.2 + 0.95 * i
    if xq > 12.4:
        break
    hair(s, xq, 6.8, xq, 6.92, WHT if i == 8 else (ON_MUT if i < 8 else NAVY_T2), 0.75)
    text(s, xq - 0.4, 6.98, 0.8, 0.2, P(QL[i], S(MONO, 7, WHT if i == 8 else (ON_MUT if i < 8 else "5E7896")), a="c"),
         wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("4분기 실적은\n2027년 2월 25일에 발표합니다", S("semi", 46, WHT, spc=-1.5), ls=1.06))
_check_fit(P("4분기 실적은\n2027년 2월 25일에 발표합니다", S("semi", 46, WHT, spc=-1.5), ls=1.06), span(8), 1.8, label="closing title")
sub = ph_type(s, PP_PLACEHOLDER.SUBTITLE)
fill_tf(sub.text_frame, P("IR 문의  ir@gyeol.example  ·  자료실  gyeol.example/ir", S("reg", 14, ON_MUT), ls=1.4))
text(s, ML, 3.95, span(7), 0.4, P("문서번호 GY-IR-2026-Q3  ·  2026.11.12  ·  4분기 이후 수치는 전망치이며 실제와 다를 수 있다.",
                                  S(MONO, 8, ON_MUT, spc=0.3), ls=1.3))

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
NAMES = ["cover", "agenda-deck-map", "at-a-glance-big-number", "section-divider", "hero-area-line-chart", "waterfall-bridge",
         "donut-mix-panel", "kpi-scorecard-sparklines", "color-field-statement", "section-divider-2", "payment-flow-diagram",
         "monthly-column-annotated", "funnel-ghost-bars", "cohort-heatmap-table", "quote-time-scale", "section-divider-3",
         "corridor-map", "roadmap-timeline-gantt", "guidance-range-panel", "closing-guidance-cone"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 3, 5, 9, 11, 17], open(os.path.join(HERE, "_preview.json"), "w"))
assert len(NAMES) == len(D.prs.slides), (len(NAMES), len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
