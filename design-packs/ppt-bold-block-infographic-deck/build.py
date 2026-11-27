# -*- coding: utf-8 -*-
"""ppt-bold-block-infographic-deck — renewal v5 네이티브 템플릿 (20장).
장르: 가상 공익재단 연차 임팩트 리포트. 실행: python3 build.py → template.pptx
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _CUR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ───────────────
CH, AM, TE = "2A2D34", "E8A317", "1F8A82"          # 3색 블록
MU, WH, DN = "6B6F76", "FFFFFF", "C0392B"          # 보조 텍스트 · 반전 · 감소
TCH, TAM, TTE = "EEEEEF", "FBEFD3", "DDEEED"       # 옅은 면
CH2, CH3, CH4, CH5 = "3E4148", "55585F", "B9BBBF", "D5D6D8"   # 차콜 명도 단계
TE2, TE3 = "62ADA6", "A5D0CC"                      # 틸 명도 단계
AMD, AML = "C58B14", "F3C96B"                      # 앰버 셰이드·틴트
RULE = "E2E2E3"
SECC = [CH, AM, TE]

THEME = {
    "name": "Bold Block Infographic",
    "colors": {"dk1": CH, "lt1": WH, "dk2": MU, "lt2": TCH, "accent1": CH, "accent2": AM,
               "accent3": TE, "accent4": MU, "accent5": AML, "accent6": TE2,
               "hlink": TE, "folHlink": MU},
    "major": "Pretendard ExtraBold", "minor": "Pretendard",
}

# ── 그리드: 여백 0.55 · 12열 · 거터 0.1 (블록끼리 거의 맞붙는 밀도) ─────────
ML, CR = 0.55, 12.783
CW = CR - ML
GUT = 0.1
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


A8, A7, A6 = face("archivo", 800), face("archivo", 700), face("archivo", 600)
A8N = FACE[A8][0]


def N(size, c=CH, spc=None):
    """Archivo 800 디스플레이 숫자."""
    return S(A8, size, c, spc=(-size * 0.025 if spc is None else spc))


def LB(size=8, c=MU, spc=1.8):
    """넓게 띄운 영문 대문자 라벨."""
    return S(A7, size, c, spc=spc)


T_TITLE = S("xbold", 26, CH, spc=-0.6)


def num(s, x, y, w, h, runs, ls=1.0, anchor="t", a="l"):
    """숫자 + 단위 혼합 런: 실제 혼합 폭으로 넘침 검사 후 배치."""
    p = P(runs, ls=ls, a=a)
    tw = text_fit_w([p])
    lh = max(st["s"] for _, st in runs) * 1.2 * ls / 72
    if tw > w + 0.01 or lh > h + 0.02:
        WARN.append(f"[s{_CUR['slide']:02d}] num overflow w {tw:.2f}/{w:.2f} h {lh:.2f}/{h:.2f} «{runs[0][0]}»")
    return text(s, x, y, w, h, p, anchor=anchor, check=False)

L_COV = "BB-01 표지 · 노치 밴드"
L_BODY = "BB-02 본문 · 블록 타이틀"
L_DARK = "BB-03 다크 · 차콜 풀블리드"
L_DIV = "BB-04 간지 · 섹션 블록"
L_FULL = "BB-05 쇼피스 · 풀블리드"

D = Deck(THEME)
D.prs.core_properties.title = "볼드 블록 인포그래픽 — 연차 임팩트 리포트 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COV, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


# 다크 레이아웃: 본문 개체 틀 제거 → 제목만
for ph in list(D.layouts[L_DARK].placeholders):
    if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        ph._element.getparent().remove(ph._element)
bg(D.layouts[L_DARK], color=CH)

style_placeholder(_ph(D.layouts[L_COV], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 4.92, 8.0, 0.86, 44, "black", CH, spc=-1.5, ls=1.0, prompt="보고서 제목 (1줄)")
style_placeholder(_ph(D.layouts[L_COV], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 5.86, 7.8, 0.72, 13, "reg", MU, ls=1.4, prompt="부제 — 발행 주체 · 핵심 수치 2~3개")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], 0.85, 0.6, 11.93, 0.95, 26, "xbold", CH,
                  spc=-0.6, ls=1.08, prompt="결론 문장 헤드라인 — 주어 + 수치 + 결론 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DARK], PP_PLACEHOLDER.TITLE)[0], 0.85, 0.6, 11.93, 0.95, 26, "xbold", WH,
                  spc=-0.6, ls=1.08, prompt="결론 문장 헤드라인 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], 8.75, 2.0, 4.0, 0.7, 36, "black", CH,
                  spc=-1.2, ls=1.0, prompt="섹션 질문 (1줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], 8.75, 2.85, 3.95, 0.95, 11.5, "reg", MU,
                  ls=1.45, prompt="이 섹션이 답하는 내용 1~2문장")


def notch(s, X, y, h, colors, d, last="point"):
    """시그니처 모티프 — 셰브론 노치로 맞물린 색블록 띠.
    X = 경계 [x0..xn]. 블록 i의 몸통은 x_i+d..x_{i+1}. 첫 블록은 평평한 왼쪽(오각형)."""
    out = []
    n = len(colors)
    for i in range(n):
        x0, x1 = X[i], X[i + 1]
        if i == n - 1 and last == "flat":
            if i == 0:
                shp = box(s, x0, y, x1 - x0, h, fill=colors[i])
            else:
                shp = poly(s, [(x0, y), (x1, y), (x1, y + h), (x0, y + h), (x0 + d, y + h / 2)], fill=colors[i])
        else:
            w = x1 + d - x0
            shp = box(s, x0, y, w, h, fill=colors[i], shape="pent" if i == 0 else "chevron", adj=[d / min(w, h)])
        out.append(shp)
    return out


# ── 레이아웃 정적 장식 ────────────────────────────────────────────────
sc = D.scratch()


def _mark(target_layout, y, dark=False):
    for shp in notch(sc, [ML, ML + 0.16, ML + 0.32, ML + 0.48], y, 0.13, [WH if dark else CH, AM, TE], 0.05):
        D.move_to_layout(shp, target_layout)


for lname, dark in ((L_BODY, False), (L_DARK, True)):
    D.move_to_layout(box(sc, ML, 0.68, 0.15, 0.36, fill=WH if dark else CH), lname)
    _mark(lname, 7.06, dark)
    D.move_to_layout(text(sc, 1.2, 7.0, 7.0, 0.24,
                          P([("가온길재단", S("bold", 8, WH if dark else CH)),
                             ("    GAON-GIL FOUNDATION · ANNUAL IMPACT REPORT 2025", LB(7, CH4 if dark else MU, 1.4))]),
                          anchor="m", wrap=False, check=False), lname)
for lname, col in ((L_BODY, CH), (L_DARK, TE), (L_DIV, CH), (L_FULL, CH)):
    D.move_to_layout(box(sc, 12.45, 6.98, 0.333, 0.27, fill=col), lname)
    D.move_to_layout(D.field_box(sc.shapes, 12.45, 7.035, 0.333, 0.18, S(A7, 9, WH), align="c"), lname)
_mark(L_COV, 7.06)
D.move_to_layout(text(sc, 1.2, 7.0, 7.0, 0.24,
                      P([("가온길재단", S("bold", 8, CH)), ("    GAON-GIL FOUNDATION", LB(7, MU, 1.4))]),
                      anchor="m", wrap=False, check=False), L_COV)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def title(s, t, dark=False):
    paras = [P(t, S("xbold", 26, WH if dark else CH, spc=-0.6), ls=1.08)]
    fill_tf(s.shapes.title.text_frame, paras)
    _check_fit(paras, 11.93, 0.95, label="title")


def kicker(s, sec, label, dark=False, amber=False, y=0.33):
    for i in range(3):
        if sec == 0 or i == sec - 1:
            c = SECC[i]
            if dark and c == CH:
                c = WH
            if amber and c == AM:
                c = CH
        else:
            c = CH3 if dark else (AML if amber else TCH)
        box(s, ML + i * 0.16, y + 0.05, 0.12, 0.12, fill=c)
    text(s, ML + 0.56, y, 10, 0.22, P(label, LB(8, CH4 if dark else (CH if amber else MU))),
         anchor="m", wrap=False, check=False)


def src(s, txt, dark=False, x=ML, y=6.6, w=11.6):
    c = CH4 if dark else MU
    paras = []
    for ln in txt.split("\n"):
        k, v = ln.split(":", 1) if ":" in ln[:4] else ("", ln)
        runs = ([(k + ":", S("bold", 7.5, c))] if k else []) + [(v, S("reg", 7.5, c))]
        paras.append(P(runs, ls=1.25))
    text(s, x, y, w, 0.34, paras)


def dtag(s, x, y, txt, up=True, good=None, h=0.26, size=9.5):
    """각진 델타 태그 — 색 = 바람직한 방향(틸)/아닌 방향(레드), 삼각형 = 증감 방향."""
    col = TE if (up if good is None else good) else DN
    st = S(A7, size, WH, spc=0.3)
    tw = text_fit_w([P(txt, st)])
    w = tw + 0.38
    box(s, x, y, w, h, fill=col)
    box(s, x + 0.09, y + h / 2 - 0.045, 0.11, 0.09, fill=WH, shape="tri", rot=0 if up else 180)
    text(s, x + 0.27, y, tw + 0.1, h, P(txt, st), anchor="m", wrap=False, check=False)
    return w


def lab_font(dl, size, color, fname=A8N, fmt=None):
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)
    dl.font.name = fname
    if fmt:
        dl.number_format = fmt
        dl.number_format_is_linked = False


# ══════════════════════════════════════════════════════════════════════
# 01 표지 — 거대 연도 숫자가 노치 블록 4개에 한 자씩
s = D.slide(L_COV, notes="[BB-01 표지 · 노치 밴드] 상단 61%를 노치로 맞물린 색블록 4개가 차지하고, 각 블록에 연도 숫자 한 자(300pt)를 넣는다. "
            "연도를 바꿀 때는 숫자 텍스트만 교체하고 블록 색 순서(차콜·틸·차콜·앰버)는 유지한다. 블록 상단 라벨 4개는 이어 읽으면 한 문장이 되게 쓴다.")
X = [0, 3.333, 6.667, 10.0, 13.333]
d = 0.55
notch(s, X, 0, 4.55, [CH, TE, CH, AM], d)
for i, (dg, lb) in enumerate(zip("2025", ["GAON-GIL FOUNDATION", "ANNUAL IMPACT REPORT", "FISCAL YEAR", "JANUARY — DECEMBER"])):
    body_l = X[i] + (d if i else 0)
    ccx = (X[i] + X[i + 1]) / 2 + (d / 2 if i else d / 4)
    text(s, ccx - 1.6, 1.12, 3.2, 3.92, P(dg, N(300, WH, spc=-8), a="c", ls=0.78), anchor="t")
    text(s, body_l + (0.55 if i == 0 else 0.22), 0.36, 2.7, 0.22, P(lb, LB(8, WH, 2.2)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, [P("2025 임팩트 리포트", S("black", 44, CH, spc=-1.5), ls=1.0)])
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
fill_tf(sub.text_frame, [P("가온길재단 연차 사업 성과 보고서", S("semi", 13, CH), ls=1.4),
                         P("수혜자 38,200명 · 사업비 152.0억 원 · 17개 시·도 312개 협력기관", S("reg", 13, MU), ls=1.4)])
for k, (lb, val) in enumerate([("PUBLISHED", "2026년 3월 · 이사회 승인본"), ("COVERAGE", "2025.01.01 – 12.31 · 17개 시·도"),
                               ("DOCUMENT", "GG-IR-2025 · 후원자·협력기관 공개용")]):
    yy = 4.92 + k * 0.5
    text(s, 8.95, yy, 3.83, 0.18, P(lb, LB(7.5, MU, 1.6)), wrap=False, check=False)
    text(s, 8.95, yy + 0.18, 3.83, 0.24, P(val, S("semi", 10.5, CH)))
    line(s, 8.95, yy + 0.47, CR, yy + 0.47, RULE, 0.75)

# ══════════════════════════════════════════════════════════════════════
# 02 목차
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 목차 원형. 섹션마다 섹션 색 번호 블록 + 질문형 섹션명 + 쪽 범위 + 그 섹션의 대표 수치 1개를 한 행으로 둔다. "
            "섹션 수가 바뀌면 행 높이 1.3in를 유지한 채 행을 복제·삭제하고, 대표 수치는 본문 슬라이드의 값과 똑같이 맞춘다.")
kicker(s, 0, "CONTENTS")
title(s, "누구에게, 얼마를, 어디에 — 세 개의 장으로 읽는 가온길재단의 2025년")
rows = [("01", "IMPACT", "성과 — 누구에게 닿았나", "수혜자 구성과 5년 추이, 세 사업의 참여 전후 변화, 청년 일경험 퍼널, 현장 사례", "p.04–10",
         "38,200", "명", "2025년 수혜자 · 전년 대비 +21.3%"),
        ("02", "FINANCE", "재정 — 얼마를 어떻게 썼나", "수입 200.0억 원의 흐름, 수입 구성과 1인당 사업비, 사회적 투자수익률", "p.11–14",
         "81.7", "%", "집행액 중 사업비 비율"),
        ("03", "REGIONS & NEXT", "지역 — 어디에서 일했고 어디로 가나", "17개 시·도 분포, 권역별 목표 대비 실적, 2025 마일스톤, 2026 약속", "p.15–19",
         "312", "곳", "협력기관 · 거점 26곳")]
for i, (no, eng, nm, desc, pg, big, unit, cap) in enumerate(rows):
    y = 1.85 + i * 1.45
    col = SECC[i]
    box(s, ML, y, 1.3, 1.3, fill=col)
    text(s, ML + 0.14, y + 0.12, 1.1, 0.18, P("SECTION", LB(7, CH if col == AM else WH, 1.6)), wrap=False, check=False)
    text(s, ML + 0.08, y + 0.5, 1.2, 0.75, P(no, N(48, WH, spc=-1.5), ls=0.9))
    text(s, 2.05, y + 0.1, 5.6, 0.2, P(eng, LB(8, MU)), wrap=False, check=False)
    text(s, 2.05, y + 0.3, 5.7, 0.45, P(nm, S("xbold", 21, CH, spc=-0.6)))
    text(s, 2.05, y + 0.82, 5.5, 0.45, P(desc, S("reg", 10.5, MU), ls=1.3))
    text(s, 7.85, y + 0.14, 1.1, 0.24, P(pg, S(A7, 10.5, CH)), wrap=False, check=False)
    box(s, 9.1, y, CR - 9.1, 1.3, fill=[TCH, TAM, TTE][i])
    text(s, 9.3, y + 0.12, 3.3, 0.18, P("KEY NUMBER", LB(7, MU, 1.6)), wrap=False, check=False)
    num(s, 9.26, y + 0.32, 3.4, 0.62, [(big, N(36, CH)), (unit, S("xbold", 15, CH))])
    text(s, 9.3, y + 0.95, 3.3, 0.22, P(cap, S("semi", 9, MU)))
text(s, ML, 6.28, 6.5, 0.24, P([("00", S(A7, 10, CH)), ("   한눈에 보는 2025", S("semi", 10, CH)), ("   p.03", S(A7, 9, MU))]), wrap=False, check=False)
text(s, 6.5, 6.28, CR - 6.5, 0.24, P("금액 단위 억 원 · 기준일 2025.12.31 · 모든 기관·인물은 가상", S("reg", 9, MU), a="r"), wrap=False, check=False)

# ══════════════════════════════════════════════════════════════════════
# 03 한눈에 보는 2025 — 비대칭 블록 그리드
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 앳어글랜스 원형. 크기가 서로 다른 색블록 6개가 12열 그리드에 스냅되고, 블록마다 다른 시각 형식(큰 숫자·미니 막대·100% 띠·비교 막대)을 쓴다. "
            "같은 크기 타일로 바꾸지 말 것. 숫자를 바꾸면 본문의 같은 수치(수혜자·사업비 비율·SROI)도 함께 고친다.")
kicker(s, 0, "00  AT A GLANCE")
title(s, "38,200명에게 닿았고, 집행액의 81.7%가 현장 사업에 쓰였다")
# A — 수혜자 (차콜, 5열 × 전체 높이)
box(s, ML, 1.8, span(5), 4.7, fill=CH)
text(s, 0.8, 2.0, 4.5, 0.2, P("BENEFICIARIES  ·  수혜자", LB(8, CH4)), wrap=False, check=False)
num(s, 0.72, 2.28, 4.75, 1.3, [("38,200", N(88, WH, spc=-2.5)), ("명", S("xbold", 26, WH))], ls=0.88)
w_ = dtag(s, 0.82, 3.72, "21.3%")
text(s, 0.82 + w_ + 0.12, 3.72, 3.0, 0.26, P("전년 31,500명 대비", S("med", 9.5, CH4)), anchor="m")
text(s, 0.82, 4.28, 3, 0.2, P("5-YEAR TREND", LB(7.5, CH4, 1.6)), wrap=False, check=False)
yrs = [("2021", 14800), ("2022", 19600), ("2023", 24900), ("2024", 31500), ("2025", 38200)]
for k, (yy_, v) in enumerate(yrs):
    bh = 1.45 * v / 38200
    bx = 0.82 + k * 0.9
    box(s, bx, 6.12 - bh, 0.7, bh, fill=AM if k == 4 else CH3)
    text(s, bx - 0.1, 6.12 - bh - 0.22, 0.9, 0.2, P(f"{v:,}", S(A7, 8, WH, spc=0), a="c"), wrap=False, check=False)
    text(s, bx - 0.1, 6.17, 0.9, 0.2, P(yy_, S(A7, 8, CH4), a="c"), wrap=False, check=False)
line(s, 0.82, 6.12, 5.3, 6.12, CH4, 0.75)
# B — 사업비 비율 (차콜 틴트, 4열)
bx0 = cx(5)
box(s, bx0, 1.8, span(4), 2.15, fill=TCH)
text(s, bx0 + 0.2, 2.0, 3.6, 0.2, P("PROGRAM RATIO  ·  집행액 중 사업비", LB(8, MU)), wrap=False, check=False)
num(s, bx0 + 0.15, 2.22, 3.7, 1.0, [("81.7", N(60, CH, spc=-1.5)), ("%", S(A8, 28, CH))])
segx = bx0 + 0.2
for frac, col in ((0.817, TE), (0.118, CH4), (0.065, CH)):
    ww = 3.61 * frac
    box(s, segx, 3.3, ww, 0.3, fill=col)
    segx += ww
text(s, bx0 + 0.2, 3.66, 3.7, 0.2, P("사업비 152.0 · 운영·관리 22.0 · 모금 12.0 (억 원)", S("semi", 8.5, MU)), wrap=False, check=False)
# C — 협력기관 (틸, 3열)
bx0 = cx(9)
box(s, bx0, 1.8, span(3), 2.15, fill=TE)
text(s, bx0 + 0.2, 2.0, 2.7, 0.2, P("PARTNERS  ·  협력기관", LB(8, WH)), wrap=False, check=False)
num(s, bx0 + 0.15, 2.25, 2.75, 0.95, [("312", N(56, WH, spc=-1.5)), ("곳", S("xbold", 20, WH))])
text(s, bx0 + 0.2, 3.3, 2.6, 0.5, P("17개 시·도 · 거점 26곳\n기업 실습 파트너 120곳", S("med", 9.5, WH), ls=1.3))
# D — 사업별 수혜자 100% 띠 (7열)
bx0 = cx(5)
text(s, bx0, 4.06, 6, 0.2, P("PROGRAM MIX  ·  사업별 수혜자", LB(8, MU)), wrap=False, check=False)
segx = bx0
for nm, v, sh, col in (("배움다리", 18400, "48.2%", CH), ("디지털 첫걸음", 12600, "33.0%", AM), ("청년 일경험", 7200, "18.8%", TE)):
    ww = span(7) * v / 38200
    box(s, segx, 4.3, ww, 0.5, fill=col, paras=P(f"{v:,}", S(A8, 13, WH, spc=-0.2)), anchor="m", inset=0.12)
    text(s, segx, 4.86, ww, 0.2, P([(nm + "  ", S("bold", 9, CH)), (sh, S(A7, 9, MU))]), wrap=False, check=False)
    segx += ww
# E — 자원봉사 (틸 틴트, 3열)
bx0 = cx(5)
box(s, bx0, 5.25, span(3), 1.25, fill=TTE)
text(s, bx0 + 0.2, 5.38, 2.7, 0.2, P("VOLUNTEERS  ·  자원봉사", LB(8, MU)), wrap=False, check=False)
num(s, bx0 + 0.16, 5.55, 2.7, 0.55, [("4,260", N(30, CH, spc=-0.8)), ("명", S("xbold", 13, CH))])
text(s, bx0 + 0.2, 6.1, 2.7, 0.22, P("128,400시간 · 1인 평균 30.1시간", S("semi", 9, CH)), wrap=False, check=False)
# F — SROI (앰버 틴트, 4열)
bx0 = cx(8)
box(s, bx0, 5.25, span(4), 1.25, fill=TAM)
text(s, bx0 + 0.2, 5.38, 3.7, 0.2, P("SROI  ·  사회적 투자수익률", LB(8, MU)), wrap=False, check=False)
num(s, bx0 + 0.16, 5.55, 2.0, 0.55, [("1 : 3.4", N(30, CH, spc=-0.8))])
for k, (lbt, v, col) in enumerate((("투입 186.0", 186.0, CH), ("가치 632.4", 632.4, TE))):
    ww = 1.25 * v / 632.4
    box(s, bx0 + 2.05, 5.6 + k * 0.28, ww, 0.18, fill=col)
    text(s, bx0 + 2.05 + ww + 0.06, 5.58 + k * 0.28, 1.0, 0.22, P(lbt, S(A7, 8, CH)), wrap=False, check=False)
text(s, bx0 + 0.2, 6.1, 3.7, 0.22, P("집행 186.0억 원 → 화폐 환산 사회적 가치 632.4억 원", S("semi", 9, CH)), wrap=False, check=False)
src(s, "주: 수혜자 = 사업별 실참여자 합(중복 참여 제외). SROI는 외부 검증치(p.14).  출처: 가온길재단 사업관리시스템·재무팀(가상), 2025.12.31 기준")


# ══════════════════════════════════════════════════════════════════════
def divider(no, idx, color, eng, ttl, body, pages, notes):
    s = D.slide(L_DIV, notes=notes)
    box(s, 0, 0, 8.3, 7.5, fill=color, shape="pent", adj=[0.9 / 7.5])
    sm = CH if color == AM else WH
    text(s, 0.6, 0.5, 4, 0.22, P(f"SECTION {no} / 03", LB(9, sm, 2.2)), wrap=False, check=False)
    off = {CH: CH3, AM: AML, TE: TE2}[color]
    for i in range(3):
        box(s, 0.6 + i * 0.26, 0.85, 0.2, 0.2, fill=(sm if i == idx else off))
    text(s, 0.6, 1.25, 6.5, 0.4, P(eng, S(A8, 20, sm, spc=5)), wrap=False, check=False)
    text(s, 0.3, 1.9, 7.2, 5.1, P(no, N(330, WH, spc=-14), ls=0.82), anchor="b")
    fill_tf(s.shapes.title.text_frame, [P(ttl, S("black", 36, CH, spc=-1.2), ls=1.0)])
    _check_fit([P(ttl, S("black", 36, CH, spc=-1.2), ls=1.0)], 4.0, 0.72, label="div title")
    fill_tf(_ph(s, PP_PLACEHOLDER.BODY)[0].text_frame, [P(body, S("reg", 11.5, MU), ls=1.45)])
    text(s, 8.75, 4.0, 4.0, 0.2, P("IN THIS SECTION", LB(7.5, MU)), wrap=False, check=False)
    for k, (pg, nm) in enumerate(pages):
        y = 4.25 + k * 0.36
        text(s, 8.75, y, 0.5, 0.3, P(pg, S(A7, 10, MU)), anchor="m", wrap=False, check=False)
        text(s, 9.25, y, 3.5, 0.3, P(nm, S("semi", 11, CH)), anchor="m")
        line(s, 8.75, y + 0.33, CR, y + 0.33, RULE, 0.75)
    return s


divider("01", 0, CH, "IMPACT", "누구에게 닿았나",
        "수혜자 38,200명의 구성과 5년 추이, 세 사업의 참여 전후 변화, 청년 일경험 퍼널과 현장 사례를 담았다.",
        [("05", "한 칸 = 200명, 수혜자 그리드"), ("06", "5년 수혜자 추이"), ("07", "변화 이론 — 투입에서 임팩트까지"),
         ("08", "참여 전후 성과"), ("09", "청년 일경험 퍼널"), ("10", "현장 사례")],
        "[BB-04 간지 · 섹션 블록] 왼쪽 62%를 섹션 색 오각 블록이 덮고 330pt 섹션 번호를 넣는다. 섹션 색은 01 차콜 · 02 앰버 · 03 틸로 고정한다. "
        "오른쪽 제목·설명은 개체 틀이니 텍스트만 바꾸고, 쪽 목록 행(0.36in)은 섹션 구성에 맞춰 복제·삭제한다.")

# ══════════════════════════════════════════════════════════════════════
# 05 단위 그리드 — 한 칸 = 200명
s = D.slide(L_FULL, notes="[BB-05 쇼피스 · 풀블리드] 단위 그리드(아이소타입) 원형. 15×15 = 225칸, 한 칸 = 200명이다. 색 영역은 계단형 자유형 도형이고 흰 격자선 32개가 칸을 나눈다. "
            "값이 바뀌면 칸 수(값 ÷ 단위)를 다시 계산해 자유형 꼭짓점을 편집하거나 build.py의 RANGES만 고쳐 재생성한다. 오른쪽 범례의 칸 수·명·비율도 함께 맞춘다.")
kicker(s, 1, "01  IMPACT  ·  ONE SQUARE = 200 PEOPLE")
GX, GY, CELL, NC = ML, 0.78, 0.39, 15


def stair(a, b, cols):
    ra, ca = divmod(a, cols)
    rb, cb = divmod(b - 1, cols)
    if ra == rb:
        pts = [(ca, ra), (cb + 1, ra), (cb + 1, ra + 1), (ca, ra + 1)]
    else:
        pts = [(ca, ra), (cols, ra), (cols, rb), (cb + 1, rb), (cb + 1, rb + 1), (0, rb + 1), (0, ra + 1), (ca, ra + 1)]
    out = []
    for p in pts:
        if not out or out[-1] != p:
            out.append(p)
    if out[0] == out[-1]:
        out.pop()
    changed = True
    while changed and len(out) > 3:
        changed = False
        for i in range(len(out)):
            p0, p1, p2 = out[i - 1], out[i], out[(i + 1) % len(out)]
            if (p1[0] - p0[0]) * (p2[1] - p0[1]) - (p1[1] - p0[1]) * (p2[0] - p0[0]) == 0:
                out.pop(i)
                changed = True
                break
    return out


RANGES = [(0, 92, CH), (92, 155, AM), (155, 191, TE), (191, 225, TCH)]
for a, b, col in RANGES:
    poly(s, [(GX + c * CELL, GY + r * CELL) for c, r in stair(a, b, NC)], fill=col)
for k in range(NC + 1):
    line(s, GX + k * CELL, GY, GX + k * CELL, GY + NC * CELL, WH, 3.6)
    line(s, GX, GY + k * CELL, GX + NC * CELL, GY + k * CELL, WH, 3.6)
RX = 7.1
text(s, RX, 0.72, CR - RX, 1.1, P("한 칸이 200명이다. 191칸이 채워졌고,\n2026년 목표까지 34칸이 남았다.", S("xbold", 21, CH, spc=-0.6), ls=1.18))
num(s, RX - 0.04, 1.95, CR - RX + 0.1, 1.6, [("38,200", N(108, CH, spc=-3)), ("명", S("black", 30, CH))], ls=0.88)
text(s, RX, 3.55, CR - RX, 0.22, P("2025년 실참여자 · 중복 참여 제외 · 전년 31,500명 대비 +21.3%", S("semi", 9, MU)), wrap=False, check=False)
legend = [(CH, "배움다리", "아동·청소년 학습 지원", "18,400", "48.2%", "92칸"),
          (AM, "디지털 첫걸음", "고령층 디지털 자립", "12,600", "33.0%", "63칸"),
          (TE, "청년 일경험", "청년 실습·취업 연계", "7,200", "18.8%", "36칸"),
          (TCH, "2026 목표까지", "목표 45,000명 − 38,200명", "6,800", "—", "34칸")]
line(s, RX, 4.08, CR, 4.08, CH, 1.5)
for k, (col, nm, sub_, v, sh, cells) in enumerate(legend):
    y = 4.16 + k * 0.56
    box(s, RX, y + 0.1, 0.3, 0.3, fill=col)
    text(s, RX + 0.45, y + 0.04, 2.3, 0.26, P(nm, S("bold", 12, CH)))
    text(s, RX + 0.45, y + 0.28, 2.3, 0.2, P(sub_, S("reg", 8.5, MU)), wrap=False, check=False)
    text(s, 9.75, y + 0.06, 1.3, 0.36, P([(v, S(A8, 17, CH, spc=-0.3)), ("명", S("bold", 9, CH))], a="r"), anchor="m", wrap=False, check=False)
    text(s, 11.1, y + 0.06, 0.8, 0.36, P(sh, S(A7, 11, MU), a="r"), anchor="m", wrap=False, check=False)
    text(s, 11.95, y + 0.06, 0.83, 0.36, P(cells, S("semi", 10, CH), a="r"), anchor="m", wrap=False, check=False)
    line(s, RX, y + 0.52, CR, y + 0.52, RULE, 0.75)
src(s, "주: 칸 수 = 사업별 실참여자 ÷ 200(반올림 없음).\n출처: 가온길재단 사업관리시스템(가상), 2025.12.31 집계", x=RX, y=6.5, w=CR - RX - 0.5)

# ══════════════════════════════════════════════════════════════════════
# 06 히어로 차트 — 5년 추이 (다크)
s = D.slide(L_DARK, notes="[BB-03 다크 · 차콜 풀블리드] 히어로 차트 원형. 네이티브 누적 세로 막대를 실적·당해·목표 3계열로 나눠 계열마다 색과 값 라벨 색을 따로 둔다(빈 값은 막대가 생기지 않는다). "
            "값을 바꾸면 차트 데이터만 편집하고, CAGR 브래킷·YoY 태그·좌상단 배수 주석은 새 막대 높이에 맞춰 옮긴다. 강조 막대는 앰버 1개뿐이다.")
kicker(s, 1, "01  IMPACT  ·  5-YEAR TREND", dark=True)
title(s, "수혜자는 5년 만에 2.6배가 됐고, 연평균 26.8%씩 늘었다", dark=True)
cats = ["2021", "2022", "2023", "2024", "2025", "2026 목표"]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("실적", [14800, 19600, 24900, 31500, None, None])
cd.add_series("2025", [None, None, None, None, 38200, None])
cd.add_series("2026 목표", [None, None, None, None, None, 45000])
fx, fy, fw, fh = ML, 1.75, CW, 4.75
PL = (0.0, 0.1, 1.0, 0.8)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 11, CH4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 50000, 0
axis_style(ch.category_axis, CH4, 12, line=CH4, lw=1.5, face=A7)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 40, 100
for ser, col, lc in zip(pl.series, (CH5, AM, CH2), (CH, WH, CH4)):
    fill_of(ser.format, col)
    dl = ser.data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.INSIDE_END
    lab_font(dl, 20, lc, fmt="#,##0")
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 6, 40, 50000)
yb = vy(45000) - 0.28
line(s, cc(0), yb, cc(4), yb, WH, 1.25)
line(s, cc(0), yb, cc(0), yb + 0.16, WH, 1.25)
line(s, cc(4), yb, cc(4), yb + 0.16, WH, 1.25)
lbt = "CAGR +26.8%  ·  2021 → 2025"
lw_ = text_fit_w([P(lbt, S(A7, 11, WH, spc=0.6))]) + 0.3
box(s, (cc(0) + cc(4)) / 2 - lw_ / 2, yb - 0.15, lw_, 0.3, fill=CH, paras=P(lbt, S(A7, 11, WH, spc=0.6), a="c"), inset=0.05, inset_tb=0)
w_ = text_fit_w([P("+21.3% YoY", S(A7, 9.5, WH, spc=0.3))]) + 0.38
dtag(s, cc(4) - w_ / 2, vy(38200) - 0.4, "+21.3% YoY")
text(s, cc(5) - 1.0, vy(45000) - 0.36, 2.0, 0.24, P("+17.8% 목표", S(A7, 10, CH4), a="c"), wrap=False, check=False)
num(s, 0.75, 2.6, 4.0, 1.3, [("2.6", N(96, WH, spc=-3)), ("배", S("black", 30, WH))], ls=0.8)
text(s, 0.8, 3.86, 3.6, 0.24, P("2021년 14,800명 → 2025년 38,200명", S("semi", 11, CH4)), wrap=False, check=False)
src(s, "주: 수혜자 = 사업별 실참여자 합(중복 참여 제외), 2026은 이사회 의결 목표.  출처: 가온길재단 사업관리시스템(가상), 각 연도 12.31 기준", dark=True)

# ══════════════════════════════════════════════════════════════════════
# 07 변화 이론 — 노치 프로세스
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 노치 프로세스(변화 이론) 원형. 풀하이트 색블록 5개가 0.32in 셰브론 노치로 맞물리고, 마지막(임팩트) 블록만 앰버다. "
            "단계 수가 바뀌면 build.py의 notch() 경계 X를 다시 나눈다. 블록 아래 설명은 블록 몸통 폭에 맞춰 정렬돼 있으니 같은 x에서 텍스트만 바꾼다.")
kicker(s, 1, "01  IMPACT  ·  THEORY OF CHANGE")
title(s, "186.0억 원과 봉사자 4,260명이 38,200명의 변화로 바뀌는 다섯 단계")
d = 0.32
vis = (CR - d - ML) / 5
X = [ML + i * vis for i in range(6)]
by, bh_ = 1.85, 1.95
notch(s, X, by, bh_, [CH, TE, CH, TE, AM], d)
steps = [("01  INPUT", "186.0", "억 원", "투입", "집행 예산 · 봉사자 4,260명",
          "사업비 152.0억\n운영 22.0억 · 모금 12.0억\n자원봉사 128,400시간"),
         ("02  ACTIVITY", "3", "개 사업", "활동", "학습 · 디지털 · 일경험",
          "26개 거점\n312개 협력기관\n17개 시·도에서 연중 운영"),
         ("03  OUTPUT", "38,200", "명", "산출", "실참여 수혜자",
          "배움다리 18,400\n디지털 첫걸음 12,600\n청년 일경험 7,200"),
         ("04  OUTCOME", "+18.6", "%p", "성과", "기초학력 도달률",
          "디지털 독립 사용률 +49.0%p\n청년 취업률 60.0%\n(비교집단 38.0%)"),
         ("05  IMPACT", "3.4", "배", "임팩트", "사회적 투자수익률",
          "사회적 가치 632.4억 원\n÷ 집행 186.0억 원")]
for i, (lb, nv, unit, nm, sub_, det) in enumerate(steps):
    bl = X[i] + (d + 0.16 if i else 0.2)
    bwid = X[i + 1] - bl - 0.05
    text(s, bl, by + 0.2, bwid, 0.2, P(lb, LB(8, WH, 2.0)), wrap=False, check=False)
    num(s, bl - 0.03, by + 0.48, bwid + 0.1, 0.62, [(nv, N(32, WH, spc=-1)), (unit, S("xbold", 13, WH))])
    text(s, bl, by + 1.2, bwid, 0.28, P(nm, S("bold", 13, WH)))
    text(s, bl, by + 1.5, bwid, 0.24, P(sub_, S("med", 9.5, WH)), wrap=False, check=False)
    col_l = X[i] + (d if i else 0)
    line(s, col_l, 4.05, X[i + 1] - 0.08, 4.05, SECC[0] if i < 4 else AM, 2.0)
    text(s, col_l, 4.16, X[i + 1] - col_l - 0.1, 0.74, P(det, S("reg", 10, CH), ls=1.3))
box(s, ML, 5.25, CW, 1.15, fill=TCH)
text(s, ML + 0.25, 5.42, 2.2, 0.2, P("HOW WE MEASURE", LB(8, MU)), wrap=False, check=False)
text(s, ML + 0.25, 5.66, 2.2, 0.5, P("측정 원칙", S("xbold", 15, CH)))
for k, (hh, tt) in enumerate([("산출", "실참여자 기준, 한 사람이 두 사업에 참여해도 1명으로 센다"),
                              ("성과", "사전·사후 진단 또는 동일 지역 비교집단과의 차이로 잰다"),
                              ("임팩트", "외부 기관이 검증한 SROI, 할인율 4.5% · 효과 지속 3년 가정")]):
    x0 = 3.0 + k * 3.27
    text(s, x0, 5.45, 3.1, 0.26, P(hh, S("bold", 11, CH)))
    text(s, x0, 5.73, 3.1, 0.55, P(tt, S("reg", 9.5, MU), ls=1.35))
src(s, "주: 금액 단위 억 원, 2025 결산 기준. 성과 지표 정의는 p.08.  출처: 가온길재단 성과평가팀(가상), 외부 검증 한누리사회가치연구소(가상)")

# ══════════════════════════════════════════════════════════════════════
# 08 참여 전후 — 가로 묶음 막대 + 델타 패널
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 전후 비교 원형. 왼쪽은 네이티브 가로 묶음 막대(기준값 옅은 차콜 / 참여 후 차콜, 증가 폭 최대 1개만 앰버), 오른쪽은 막대 행에 맞춘 %p 델타 패널이다. "
            "지표가 바뀌면 차트 데이터와 왼쪽 라벨·오른쪽 델타를 같은 행 순서로 고친다. 강조 행(앰버 띠)은 증가 폭이 가장 큰 행으로 옮긴다.")
kicker(s, 1, "01  IMPACT  ·  BEFORE / AFTER")
title(s, "세 사업 모두 기준값을 넘었고, 디지털 첫걸음의 독립 사용률이 49.0%p로 가장 크게 올랐다")
cd = CategoryChartData()
cd.categories = ["배움다리", "디지털 첫걸음", "청년 일경험"]
cd.add_series("기준값(참여 전·비교집단)", [68.6, 22.0, 38.0])
cd.add_series("참여 후", [87.2, 71.0, 60.0])
fx, fy, fw, fh = ML, 2.05, 8.1, 4.3
PL = (0.3, 0.0, 0.6, 1.0)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 10, MU, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 100, 0
axis_style(ch.category_axis, visible=False)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width, pl.overlap = 45, 0
for ser, col, lc in zip(pl.series, (CH5, CH), (MU, CH)):
    fill_of(ser.format, col)
    dl = ser.data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    lab_font(dl, 13, lc, fmt='0.0"%"')
fill_of(pl.series[1].points[1].format, AM)
chart_fonts(ch)
cc, bh2, vx, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 3, 45, 100, horizontal=True)
line(s, PX, PY, PX, PY + PH, CH, 2.0)
for i, (nm, metric) in enumerate([("배움다리", "기초학력 도달률"), ("디지털 첫걸음", "키오스크·모바일뱅킹\n독립 사용률"), ("청년 일경험", "6개월 내 취업률")]):
    text(s, ML, cc(i) - 0.42, PX - ML - 0.15, 0.84, [P(nm, S("bold", 12.5, CH), a="r"), P(metric, S("reg", 9.5, MU), a="r", ls=1.25)], anchor="m")
lx = PX
for col, lbt in ((CH5, "기준값(참여 전 · 비교집단)"), (CH, "참여 후")):
    box(s, lx, 1.78, 0.13, 0.13, fill=col)
    text(s, lx + 0.2, 1.73, 2.6, 0.22, P(lbt, S("semi", 9, CH)), anchor="m", wrap=False, check=False)
    lx += text_fit_w([P(lbt, S("semi", 9, CH))]) + 0.55
PXR = 8.95
box(s, PXR, 2.05, CR - PXR, 4.3, fill=TCH)
text(s, PXR + 0.25, 2.15, 3.3, 0.2, P("CHANGE  ·  %p", LB(8, MU)), wrap=False, check=False)
deltas = [("+18.6", "68.6% → 87.2% · 사전·사후 n=18,400"), ("+49.0", "22.0% → 71.0% · 관찰 평가 n=12,600"),
          ("+22.0", "비교집단 38.0% → 수료자 60.0%")]
for i, (dv, cap) in enumerate(deltas):
    hot = i == 1
    yy = cc(i)
    if hot:
        box(s, PXR, yy - 0.62, CR - PXR, 1.24, fill=AM)
    fc = WH if hot else CH
    num(s, PXR + 0.25, yy - 0.45, 3.4, 0.7, [(dv, N(40, fc, spc=-1.2)), ("%p", S("xbold", 16, fc))])
    text(s, PXR + 0.27, yy + 0.26, 3.5, 0.22, P(cap, S("semi", 9, CH if hot else MU)), wrap=False, check=False)
src(s, "주: 배움다리 = 학년 초·말 기초학력 진단, 디지털 첫걸음 = 8개 생활 과업 독립 수행 관찰, 청년 일경험 = 수료자 6,480명 vs 동일 지역 비교집단 1,200명.\n출처: 가온길재단 성과평가팀(가상), 2025.12")

# ══════════════════════════════════════════════════════════════════════
# 09 퍼널 — 청년 일경험
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 폭 비례 퍼널 원형. 단계 블록 폭 = 값 ÷ 최댓값 × 7.6in이고 왼쪽 정렬한다. 마지막 결과 단계만 앰버다. "
            "값을 바꾸면 블록 폭과 오른쪽 전환율(다음 단계 ÷ 이전 단계)을 다시 계산한다. 오른쪽 아래 화살 블록은 셰브론 노치를 90° 돌린 시그니처 변주다.")
kicker(s, 1, "01  IMPACT  ·  YOUTH WORK FUNNEL")
title(s, "청년 일경험 지원자 11,300명 중 3,110명이 석 달 넘게 일하고 있다")
tiers = [("지원", 11300, CH), ("선발", 7200, CH), ("수료", 6480, TE), ("취업", 3888, TE), ("3개월 이상 재직", 3110, AM)]
rates = [("선발률", "63.7%"), ("수료율", "90.0%"), ("취업률", "60.0%"), ("재직 유지율", "80.0%")]
ty, th, tg = 1.95, 0.74, 0.1
for k, (nm, v, col) in enumerate(tiers):
    y = ty + k * (th + tg)
    ww = 7.6 * v / 11300
    box(s, ML, y, ww, th, fill=col, paras=P(nm, S("bold", 13, WH)), anchor="m", inset=0.2)
    text(s, ML + ww + 0.18, y, 2.6, th, P([(f"{v:,}", N(32, CH, spc=-1)), ("명", S("bold", 13, CH))]), anchor="m", wrap=False, check=False)
RX = 9.3
text(s, RX, 1.75, 3.4, 0.2, P("CONVERSION", LB(8, MU)), wrap=False, check=False)
for k, (nm, rv) in enumerate(rates):
    yc = ty + (k + 1) * (th + tg) - tg / 2
    box(s, RX, yc - 0.13, 0.36, 0.26, fill=CH4, shape="chevron", adj=[0.45], rot=90)
    text(s, RX + 0.55, yc - 0.27, 1.6, 0.54, P(rv, N(24, CH, spc=-0.6)), anchor="m", wrap=False, check=False)
    text(s, RX + 1.95, yc - 0.27, 1.5, 0.54, P(nm, S("semi", 10, MU)), anchor="m", wrap=False, check=False)
line(s, RX, 5.82, CR, 5.82, CH, 1.5)
text(s, RX, 5.9, CR - RX, 0.5, [P([("27.5%", N(20, AMD, spc=-0.4)), ("  지원 → 재직 전환", S("semi", 10, CH))])], anchor="m")
src(s, "주: 취업 = 수료 후 6개월 내 고용보험 가입. 재직 = 취업자 중 2025.12.31 기준 3개월 이상 근속. 하반기 수료자는 2026.06 최종 집계.\n출처: 가온길재단 청년사업팀(가상)")

# ══════════════════════════════════════════════════════════════════════
# 10 현장 사례 (다크)
s = D.slide(L_DARK, notes="[BB-03 다크 · 차콜 풀블리드] 사례 원형. 왼쪽은 앰버 세로 바 + 23pt 인용, 오른쪽은 8칸 과업 타일 2줄(참여 전·후)로 변화를 센다. "
            "인용은 3~4줄을 넘기지 않는다. 인물은 반드시 가명과 동의 여부를 각주에 적는다. 과업 수가 바뀌면 타일 수와 아래 과업 목록을 같이 바꾼다.")
kicker(s, 1, "01  IMPACT  ·  FIELD STORY", dark=True)
title(s, "디지털 첫걸음 12회 수업 뒤, 혼자 할 수 있는 생활 과업이 8개 중 1개에서 7개로 늘었다", dark=True)
text(s, 0.42, 1.55, 2.0, 1.4, P("“", S(A8, 140, CH3, spc=0)), check=False)
box(s, ML, 2.62, 0.14, 1.9, fill=AM)
text(s, 0.95, 2.55, 6.6, 2.05, P("처음엔 키오스크 앞에서 뒷사람 눈치만 봤어요. 지금은 손주에게 영상통화 거는 법을 제가 가르칩니다.",
                                S("semi", 23, WH, spc=-0.4), ls=1.32))
text(s, 0.95, 4.75, 6.6, 0.5, [P("박정순(가명, 74세)", S("bold", 11, WH)), P("디지털 첫걸음 2025년 2기 수료 · 전남 순천 거점", S("reg", 10, CH4))])
line(s, 0.95, 5.5, 7.4, 5.5, CH3, 0.75)
text(s, 0.95, 5.62, 2, 0.2, P("COURSE", LB(7.5, CH4)), wrap=False, check=False)
text(s, 0.95, 5.84, 6.5, 0.3, P([("12", S(A8, 15, WH)), ("회 수업   ·   총 ", S("semi", 11, WH)), ("24", S(A8, 15, WH)),
                                 ("시간   ·   강사 1명당 수강생 ", S("semi", 11, WH)), ("4", S(A8, 15, WH)), ("명", S("semi", 11, WH))]), anchor="m")
tasks = ["키오스크 주문", "모바일뱅킹 이체", "영상통화 걸기", "버스 도착 조회", "병원 앱 예약", "민원 서류 발급", "사진 보내기", "온라인 장보기"]
RX, TS, TGp = 8.15, 0.5, 0.06
for row, (lb, on, cap) in enumerate([("BEFORE", {6}, "참여 전  1 / 8"), ("AFTER", set(range(7)), "참여 후  7 / 8")]):
    y0 = 1.9 + row * 1.05
    text(s, RX, y0, 4.6, 0.22, P([(lb, LB(8, CH4)), ("    " + cap, S("semi", 10, WH))]), anchor="m", wrap=False, check=False)
    for k in range(8):
        f = TE if k in on else CH3
        box(s, RX + k * (TS + TGp), y0 + 0.3, TS, TS, fill=f)
        text(s, RX + k * (TS + TGp) + 0.05, y0 + 0.33, 0.4, 0.16, P(f"{k+1:02d}", S(A7, 7.5, WH if k in on else CH4)), wrap=False, check=False)
num(s, RX, 3.95, 4.6, 0.95, [("1", N(54, CH4, spc=-1.5)), ("  →  ", S("bold", 26, CH4)), ("7", N(54, WH, spc=-1.5)), ("개 과업", S("bold", 16, WH))], anchor="m")
for k, tk in enumerate(tasks):
    col_, row_ = divmod(k, 4)
    text(s, RX + col_ * 2.32, 4.95 + row_ * 0.3, 2.3, 0.26, P([(f"{k+1:02d}  ", S(A7, 9, WH)), (tk, S("reg", 9.5, CH4))]), anchor="m", wrap=False, check=False)
src(s, "주: 사례 인물은 가명이며 본인 동의를 받아 재구성. 과업 수행 = 강사 도움 없이 완료했는지 관찰.  출처: 디지털 첫걸음 수업 일지(가상), 2025.10", dark=True)

# ══════════════════════════════════════════════════════════════════════
divider("02", 1, AM, "FINANCE", "얼마를 어떻게 썼나",
        "수입 200.0억 원이 어디로 갔는지, 수입 구성과 1인당 사업비, 1원이 만든 사회적 가치를 담았다.",
        [("12", "예산 흐름 — 수입에서 이월까지"), ("13", "수입 구성과 1인당 사업비"), ("14", "사회적 투자수익률 3.4배")],
        "[BB-04 간지 · 섹션 블록] 02 섹션은 앰버 블록이다. 앰버 위 작은 글자(9pt 라벨·진행 칸)는 차콜, 330pt 번호만 화이트로 둔다. "
        "제목·설명 개체 틀은 텍스트만 바꾸고, 쪽 목록은 섹션 구성에 맞춰 행을 줄이거나 늘린다.")

# ══════════════════════════════════════════════════════════════════════
# 12 워터폴 — 예산 흐름
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 워터폴 원형. 네이티브 누적 막대에 투명 기준 계열을 깔고 수입·사업비·운영모금·이월을 계열로 나눠 색을 고정한다(사업비 틸, 운영·모금 옅은 차콜). "
            "값을 바꾸면 기준 계열(남은 잔액)을 다시 계산하고, 점선 연결선·브래킷·작은 막대 위 값 라벨을 옮긴다. 오른쪽 81.7%는 사업비 ÷ 집행액이다.")
kicker(s, 2, "02  FINANCE  ·  WHERE THE MONEY WENT")
title(s, "수입 200.0억 원 중 152.0억 원이 세 사업에 쓰였고, 14.0억 원은 2026년으로 넘어갔다")
cats = ["수입", "배움다리", "디지털 첫걸음", "청년 일경험", "운영·관리", "모금", "이월"]
base = [0, 128.0, 86.4, 48.0, 26.0, 14.0, 0]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준(투명)", base)
cd.add_series("수입", [200.0, None, None, None, None, None, None])
cd.add_series("사업비", [None, 72.0, 41.6, 38.4, None, None, None])
cd.add_series("운영·모금", [None, None, None, None, 22.0, 12.0, None])
cd.add_series("이월", [None, None, None, None, None, None, 14.0])
fx, fy, fw, fh = ML, 2.0, 8.5, 4.4
PL = (0.0, 0.1, 1.0, 0.8)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 9.5, CH, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 220, 0
axis_style(ch.category_axis, CH, 9.5, line=CH, lw=1.5, face="semi")
pl = ch.plots[0]
pl.gap_width, pl.overlap = 40, 100
for ser, col in zip(pl.series, (None, CH, TE, CH4, CH)):
    fill_of(ser.format, col)
for si, fmt in ((1, "0.0"), (2, '"−"0.0')):
    dl = pl.series[si].data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.INSIDE_END
    lab_font(dl, 14, WH, fmt=fmt)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 7, 40, 220)
lv = [200.0, 128.0, 86.4, 48.0, 26.0, 14.0]
for i in range(6):
    line(s, cc(i) + bw / 2, vy(lv[i]), cc(i + 1) - bw / 2, vy(lv[i]), MU, 0.75, dash="dash")
for i, lbt in ((4, "−22.0"), (5, "−12.0"), (6, "14.0")):
    top = vy(lv[i - 1]) if i < 6 else vy(14.0)
    text(s, cc(i) - 0.6, top - 0.32, 1.2, 0.26, P(lbt, S(A8, 14, CH, spc=-0.2), a="c"), wrap=False, check=False)
yb = vy(200) - 0.2
line(s, cc(1) - bw / 2, yb, cc(3) + bw / 2, yb, TE, 1.25)
for xx in (cc(1) - bw / 2, cc(3) + bw / 2):
    line(s, xx, yb, xx, yb + 0.12, TE, 1.25)
text(s, cc(1) - bw / 2, yb - 0.32, cc(3) - cc(1) + bw, 0.26, P([("사업비 152.0억", S(A7, 10.5, TE)), ("  ·  수입의 76.0%", S("semi", 10, TE))], a="c"), wrap=False, check=False)
yb2 = vy(48.0) - 0.5
line(s, cc(4) - bw / 2, yb2, cc(5) + bw / 2, yb2, MU, 1.25)
for xx in (cc(4) - bw / 2, cc(5) + bw / 2):
    line(s, xx, yb2, xx, yb2 + 0.12, MU, 1.25)
text(s, cc(4) - bw / 2 - 0.3, yb2 - 0.3, cc(5) - cc(4) + bw + 0.6, 0.26, P("운영·모금 34.0억", S(A7, 10, MU), a="c"), wrap=False, check=False)
RX = 9.4
text(s, RX, 2.0, 3.3, 0.2, P("PROGRAM RATIO", LB(8, MU)), wrap=False, check=False)
text(s, RX, 2.22, 3.3, 0.26, P("집행액 중 사업비 비율", S("bold", 12, CH)))
num(s, RX - 0.05, 2.5, 3.4, 1.15, [("81.7", N(66, AMD, spc=-2)), ("%", S(A8, 28, AMD))])
segx = RX
for frac, col in ((0.817, TE), (0.118, CH4), (0.065, MU)):
    box(s, segx, 3.72, 3.38 * frac, 0.34, fill=col)
    segx += 3.38 * frac
for k, (nm, v, sh, col) in enumerate((("사업비", "152.0", "81.7%", TE), ("운영·관리", "22.0", "11.8%", CH4), ("모금", "12.0", "6.5%", MU))):
    y = 4.22 + k * 0.36
    box(s, RX, y + 0.08, 0.14, 0.14, fill=col)
    text(s, RX + 0.25, y, 1.4, 0.3, P(nm, S("semi", 10, CH)), anchor="m", wrap=False, check=False)
    text(s, RX + 1.5, y, 1.0, 0.3, P(v, S(A7, 11, CH), a="r"), anchor="m", wrap=False, check=False)
    text(s, RX + 2.5, y, 0.88, 0.3, P(sh, S(A7, 10, MU), a="r"), anchor="m", wrap=False, check=False)
line(s, RX, 5.36, CR, 5.36, CH, 1.5)
text(s, RX, 5.45, 3.38, 0.3, P([("186.0", S(A8, 15, CH)), ("  억 원 집행", S("semi", 10, CH))]), anchor="m", wrap=False, check=False)
text(s, RX, 5.78, 3.38, 0.5, P("수입 200.0억 원 대비 집행률 93.0%.\n이월 14.0억 원은 2026년 거점 4곳 신설에 배정.", S("reg", 9.5, MU), ls=1.3))
src(s, "주: 단위 억 원, 2025.01–12 결산(외부 감사 전 가결산). 운영·관리 = 인건비 중 관리 인력·임차·시스템, 모금 = 후원자 모집·관리.\n출처: 가온길재단 재무팀(가상)")

# ══════════════════════════════════════════════════════════════════════
# 13 수입 구성 + 1인당 사업비
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 구성비 띠 + 비교 막대 원형. 위는 네이티브 100% 누적 가로 막대 하나(구성비, 흰 값 라벨), 아래는 네이티브 가로 막대(단일 계열 차콜 + 최댓값 앰버 1개)와 평균 기준선이다. "
            "구성 항목은 4개 이하로 유지한다. 값이 바뀌면 띠 위 항목명 위치(누적 비율)와 평균선 x를 다시 계산한다.")
kicker(s, 2, "02  FINANCE  ·  REVENUE & COST PER PERSON")
title(s, "수입의 49.0%가 개인 정기후원이고, 1인당 사업비는 청년 일경험이 53.3만 원으로 가장 높다")
text(s, ML, 1.78, 6, 0.26, P([("수입 구성", S("bold", 12, CH)), ("   2025 · 합계 200.0억 원", S("semi", 9.5, MU))]), anchor="m", wrap=False, check=False)
rev = [("개인 정기후원", 98.0, 49.0, CH), ("기업 후원", 54.0, 27.0, TE), ("정부·지자체 보조", 36.0, 18.0, TE2), ("기타", 12.0, 6.0, CH4)]
cd = CategoryChartData()
cd.categories = ["수입"]
for nm, v, p_, col in rev:
    cd.add_series(nm, [p_])
fx, fy, fw, fh = ML, 2.42, CW, 0.95
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 10, MU, plot_layout=(0, 0, 1, 1))
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 0, 100
for ser, (nm, v, p_, col) in zip(pl.series, rev):
    fill_of(ser.format, col)
    dl = ser.data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.CENTER
    lab_font(dl, 16, CH if col == CH4 else WH, fmt='0.0"%"')
chart_fonts(ch)
cum = 0
for nm, v, p_, col in rev:
    x0 = fx + fw * cum / 100
    text(s, x0, 2.14, fw * p_ / 100, 0.24, P([(nm + " ", S("semi", 9.5, CH)), (f"{v:.1f}", S(A7, 9.5, MU))]), anchor="m", wrap=False, check=False)
    cum += p_
line(s, ML, 3.72, CR, 3.72, RULE, 0.75)
text(s, ML, 3.88, 6, 0.26, P([("1인당 사업비", S("bold", 12, CH)), ("   만 원 · 사업비 ÷ 실참여자", S("semi", 9.5, MU))]), anchor="m", wrap=False, check=False)
cd = CategoryChartData()
cd.categories = ["배움다리", "디지털 첫걸음", "청년 일경험"]
cd.add_series("1인당 사업비", [39.1, 33.0, 53.3])
fx, fy, fw, fh = ML, 4.25, 7.7, 2.15
PL = (0.2, 0.04, 0.7, 0.92)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 11, CH, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 60, 0
axis_style(ch.category_axis, CH, 11, line=CH, lw=1.5, face="bold")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 40
ser = pl.series[0]
fill_of(ser.format, CH)
fill_of(ser.points[2].format, AM)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
lab_font(dl, 15, CH, fmt="0.0")
chart_fonts(ch)
cc, bh2, vx, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 3, 40, 60, horizontal=True)
line(s, vx(39.8), PY - 0.12, vx(39.8), PY + PH, MU, 1.0, dash="dash")
text(s, vx(39.8) + 0.06, PY - 0.2, 2.2, 0.2, P("전체 평균 39.8", S(A7, 9, MU)), wrap=False, check=False)
RX = 8.75
text(s, RX, 4.25, CR - RX, 0.28, P("청년 일경험이 가장 비싼 이유", S("bold", 12.5, CH)))
for k, (no, hh, tt) in enumerate([("01", "소그룹 멘토링", "멘토 1명이 청년 6명을 맡는다"),
                                  ("02", "실습 교통·식비", "1인 평균 12.0만 원 지원"),
                                  ("03", "취업 후 사후 관리", "3개월 근속 상담까지 사업비에 포함")]):
    y = 4.62 + k * 0.58
    line(s, RX, y, CR, y, RULE if k else CH, 0.75 if k else 1.5)
    text(s, RX, y + 0.08, 0.5, 0.4, P(no, S(A8, 15, AMD if k == 0 else CH)), wrap=False, check=False)
    text(s, RX + 0.55, y + 0.07, CR - RX - 0.55, 0.24, P(hh, S("bold", 10.5, CH)))
    text(s, RX + 0.55, y + 0.3, CR - RX - 0.55, 0.22, P(tt, S("reg", 9.5, MU)), wrap=False, check=False)
src(s, "주: 1인당 사업비 = 배움다리 72.0억/18,400명, 디지털 첫걸음 41.6억/12,600명, 청년 일경험 38.4억/7,200명. 전체 평균 = 152.0억/38,200명.\n출처: 가온길재단 재무팀(가상), 2025 결산")

# ══════════════════════════════════════════════════════════════════════
# 14 SROI 3.4배 — 앰버 풀블리드
s = D.slide(L_FULL, notes="[BB-05 쇼피스 · 풀블리드] 큰 숫자 원형. 앰버 풀블리드 위에 400pt 화이트 숫자 하나, 오른쪽 차콜 블록에 그 숫자의 분해(분자·분모)를 둔다. "
            "앰버 위 작은 글자는 차콜로 쓴다(화이트는 큰 숫자 전용). 숫자를 바꾸면 차콜 블록의 분해 합계와 각주의 산식도 함께 고친다.")
bg(s, color=AM)
kicker(s, 2, "02  FINANCE  ·  SOCIAL RETURN ON INVESTMENT", amber=True)
num(s, 0.25, 0.75, 9.4, 5.2, [("3.4", N(400, WH, spc=-16)), ("배", S("black", 72, WH))], ls=0.75, anchor="m")
text(s, ML, 5.95, 8.6, 0.32, P("사회적 투자수익률(SROI) — 1원을 쓸 때마다 3.4원의 사회적 가치가 생겼다", S("bold", 14, CH)))
src(s, "주: SROI = 화폐 환산 사회적 가치 ÷ 총 집행액. 프록시 — 학습 성취 향상에 따른 생애소득 증가, 디지털 자립에 따른 돌봄·이동 비용 절감, 청년 취업에 따른 소득 증가.\n할인율 4.5%, 효과 지속 3년 가정. 검증: 한누리사회가치연구소(가상), 2026.02", y=6.42, w=9.0)
PXR, PW_ = 9.75, CR - 9.75
box(s, PXR, 0.75, PW_, 5.6, fill=CH)
ix = PXR + 0.28
iw = PW_ - 0.56
text(s, ix, 0.98, iw, 0.2, P("VALUE CREATED", LB(8, CH4)), wrap=False, check=False)
num(s, ix - 0.03, 1.22, iw + 0.1, 0.75, [("632.4", N(44, WH, spc=-1.3)), ("억 원", S("bold", 13, WH))])
text(s, ix, 1.98, iw, 0.22, P("화폐 환산 사회적 가치", S("med", 9.5, CH4)), wrap=False, check=False)
for k, (nm, v, sh) in enumerate((("배움다리", 268.0, "42.4%"), ("디지털 첫걸음", 191.2, "30.2%"), ("청년 일경험", 173.2, "27.4%"))):
    y = 2.45 + k * 0.62
    text(s, ix, y, 1.5, 0.22, P(nm, S("semi", 9.5, WH)), wrap=False, check=False)
    text(s, ix + 1.2, y, iw - 1.2, 0.22, P([(f"{v:.1f}", S(A7, 10, WH)), (f"  {sh}", S(A7, 9, CH4))], a="r"), wrap=False, check=False)
    box(s, ix, y + 0.27, iw * v / 268.0, 0.16, fill=[WH, AM, TE][k])
line(s, ix, 4.4, ix + iw, 4.4, CH3, 0.75)
text(s, ix, 4.52, iw, 0.32, P([("÷ 186.0", S(A8, 18, WH)), ("  억 원 집행", S("semi", 10, CH4))]), anchor="m", wrap=False, check=False)
text(s, ix, 4.95, iw, 0.45, P([("= 3.4", S(A8, 24, AM)), ("  배", S("bold", 12, AM))]), anchor="m", wrap=False, check=False)
text(s, ix, 5.5, iw, 0.6, P("사업별 가치는 각 사업의 프록시 합. 합계 268.0 + 191.2 + 173.2 = 632.4", S("reg", 8.5, CH4), ls=1.3))

# ══════════════════════════════════════════════════════════════════════
divider("03", 2, TE, "REGIONS & NEXT", "어디에서, 그다음은",
        "17개 시·도 수혜자 분포, 권역별 목표 대비 실적, 2025년 마일스톤, 2026년 약속을 담았다.",
        [("16", "17개 시·도 타일 지도"), ("17", "권역별 목표 대비 실적"), ("18", "2025 마일스톤"), ("19", "2026 목표와 약속")],
        "[BB-04 간지 · 섹션 블록] 03 섹션은 틸 블록이다. 진행 칸 3개 중 현재 섹션 칸만 화이트로 둔다. "
        "섹션이 4개 이상이면 진행 칸과 'SECTION 0n / 0N' 표기를 함께 늘리고, 네 번째 섹션 색은 차콜로 되돌린다(새 색 금지).")

# ══════════════════════════════════════════════════════════════════════
# 16 타일 지도
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 타일 지도(카토그램) 원형. 시·도 1개 = 0.86in 정사각 1칸, 색은 틸 4단계(값 구간)다. 오른쪽은 권역 합계 네이티브 가로 막대. "
            "값을 바꾸면 칸 색 구간을 다시 정하고(범례 기준 그대로), 권역 합계가 시·도 합과 같은지 확인한다. 수도권 브래킷 라벨의 명·비율도 함께 바꾼다.")
kicker(s, 3, "03  REGIONS  ·  TILE MAP")
title(s, "수혜자 38,200명은 17개 시·도 전역에 있고, 수도권 비중은 30.9%다")
TILES = [("인천", 0, 0, 1700), ("서울", 1, 0, 5200), ("경기", 2, 0, 4900), ("강원", 3, 0, 2700),
         ("충남", 0, 1, 2100), ("세종", 1, 1, 400), ("충북", 2, 1, 1600), ("경북", 3, 1, 2000),
         ("전북", 0, 2, 2300), ("대전", 1, 2, 1500), ("대구", 2, 2, 1800), ("울산", 3, 2, 700),
         ("광주", 0, 3, 1900), ("전남", 1, 3, 2900), ("경남", 2, 3, 2300), ("부산", 3, 3, 2600),
         ("제주", 0, 4, 1600)]
assert sum(t[3] for t in TILES) == 38200
TSZ, TST, MX, MY = 0.86, 0.94, ML, 1.95


def tcol(v):
    return (TE, WH) if v >= 3000 else (TE2, CH) if v >= 2000 else (TE3, CH) if v >= 1000 else (TTE, CH)


for nm, c, r, v in TILES:
    f, tc = tcol(v)
    x0, y0 = MX + c * TST, MY + r * TST
    box(s, x0, y0, TSZ, TSZ, fill=f)
    text(s, x0 + 0.08, y0 + 0.07, 0.7, 0.24, P(nm, S("bold", 11, tc)), wrap=False, check=False)
    text(s, x0 + 0.08, y0 + TSZ - 0.32, 0.75, 0.26, P(f"{v:,}", S(A7, 12, tc)), wrap=False, check=False)
yb = MY - 0.1
line(s, MX, yb, MX + 2 * TST + TSZ, yb, CH, 1.25)
for xx in (MX, MX + 2 * TST + TSZ):
    line(s, xx, yb, xx, yb + 0.08, CH, 1.25)
text(s, MX, yb - 0.27, 3.2, 0.24, P([("수도권 11,800명", S(A7, 9.5, CH)), ("  ·  30.9%", S(A7, 9.5, MU))]), anchor="m", wrap=False, check=False)
lx, ly = MX + TST + 0.08, MY + 4 * TST + 0.02
text(s, lx, ly, 2.6, 0.2, P("수혜자 수 (명)", S("semi", 8.5, MU)), wrap=False, check=False)
for k, (col, lbt) in enumerate(((TE, "3,000 이상"), (TE2, "2,000–2,999"), (TE3, "1,000–1,999"), (TTE, "1,000 미만"))):
    xx, yy = lx + (k % 2) * 1.35, ly + 0.28 + (k // 2) * 0.27
    box(s, xx, yy + 0.03, 0.16, 0.16, fill=col)
    text(s, xx + 0.24, yy, 1.1, 0.22, P(lbt, S(A6, 8.5, CH)), anchor="m", wrap=False, check=False)
text(s, 5.1, 1.75, 6, 0.26, P([("권역별 수혜자", S("bold", 12, CH)), ("   명 · 시·도 합계", S("semi", 9.5, MU))]), anchor="m", wrap=False, check=False)
regs = [("수도권", 11800), ("영남권", 9400), ("호남권", 7100), ("충청권", 5600), ("강원권", 2700), ("제주권", 1600)]
cd = CategoryChartData()
cd.categories = [r[0] for r in regs]
cd.add_series("수혜자", [r[1] for r in regs])
fx, fy, fw, fh = 5.1, 2.1, CR - 5.1, 4.35
PL = (0.13, 0.0, 0.75, 1.0)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 11, CH, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 13000, 0
axis_style(ch.category_axis, CH, 11, line=CH, lw=1.5, face="bold")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 40
ser = pl.series[0]
fill_of(ser.format, TE)
fill_of(ser.points[0].format, AM)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
lab_font(dl, 14, CH, fmt="#,##0")
chart_fonts(ch)
src(s, "주: 수혜자 주소지 기준. 수도권 = 서울·인천·경기, 충청권 = 대전·세종·충북·충남, 호남권 = 광주·전북·전남, 영남권 = 부산·대구·울산·경북·경남.\n출처: 가온길재단 사업관리시스템(가상), 2025.12.31 집계")

# ══════════════════════════════════════════════════════════════════════
# 17 권역 표 — 목표 대비 실적
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 성과 표 원형. 네이티브 표(헤더 흰 바탕 + 2pt 차콜 하단선, 행 구분 0.75pt 헤어라인, 합계 행 차콜 틴트)에 달성률 블록 미터를 얹는다. "
            "미터 길이 = 달성률 ÷ 130% × 1.75in, 100% 위치에 차콜 눈금. 색은 100% 이상 틸, 미만 레드, 최고 1곳 앰버. 행을 바꾸면 합계 행과 미터를 함께 다시 계산한다.")
kicker(s, 3, "03  REGIONS  ·  TARGET VS ACTUAL")
title(s, "6개 권역 중 4곳이 목표를 넘겼고, 80.0%에 그친 제주는 2026년 거점을 2곳 늘린다")
TR = [("수도권", 5600, 3700, 2500, 11800, 11500, 102.6, 96), ("영남권", 4500, 3200, 1700, 9400, 8500, 110.6, 78),
      ("호남권", 3500, 2500, 1100, 7100, 6000, 118.3, 58), ("충청권", 2700, 1900, 1000, 5600, 5800, 96.6, 44),
      ("강원권", 1300, 900, 500, 2700, 2200, 122.7, 22), ("제주권", 800, 400, 400, 1600, 2000, 80.0, 14)]
for r in TR:
    assert r[1] + r[2] + r[3] == r[4]
tot = ("합계", 18400, 12600, 7200, 38200, 36000, 106.1, 312)
assert tuple(sum(r[k] for r in TR) for k in (1, 2, 3, 4, 5, 7)) == (18400, 12600, 7200, 38200, 36000, 312)
colw = [1.5, 1.33, 1.33, 1.33, 1.33, 1.25, 0, 1.18]
colw[6] = CW - sum(colw)
rowh = [0.55] + [0.53] * 6 + [0.6]
tb = Table(s, ML, 1.85, colw, rowh)
hdr = ["권역", "배움다리", "디지털 첫걸음", "청년 일경험", "합계", "목표", "달성률", "협력기관"]
for c, hh in enumerate(hdr):
    al = "l" if c in (0, 6) else "r"
    tb.cell(0, c, P(hh, S("bold", 10, CH), a=al), anchor="b", mb=0.08, ml=0.1 if c == 0 else 0.06,
            mr=0.1 if c < 6 or c == 7 else 0.06)
    tb.border(0, c, "B", CH, 2.0)
for r, row in enumerate(TR + [tot], start=1):
    last = r == len(TR) + 1
    for c, v in enumerate(row):
        if c == 0:
            p = P(v, S("xbold" if last else "bold", 11, CH))
        elif c == 6:
            p = P(f"{v:.1f}%", S(A8 if last else A7, 11, CH))
        elif c == 7:
            p = P(f"{v:,}곳", S(A8 if last else A6, 11, CH), a="r")
        else:
            p = P(f"{v:,}", S(A8 if (last or c == 4) else A6, 11, MU if c == 5 else CH), a="r")
        tb.cell(r, c, p, ml=0.1 if c in (0, 6) else 0.06, mr=0.1 if c not in (6,) else 0.06)
        if last:
            tb.fill(r, c, TCH)
        elif r < len(TR):
            tb.border(r, c, "B", RULE, 0.75)
tb.finalize()
for c, col in ((1, CH), (2, AM), (3, TE)):
    x0, y0, w0, h0 = tb.cell_xy(0, c)
    box(s, x0 + w0 - 0.1 - text_fit_w([P(hdr[c], S("bold", 10, CH))]) - 0.2, y0 + h0 - 0.27, 0.12, 0.12, fill=col)
for r, row in enumerate(TR + [tot], start=1):
    x0, y0, w0, h0 = tb.cell_xy(r, 6)
    rate = row[6]
    mx, mw = x0 + 0.95, 1.75
    box(s, mx, y0 + h0 / 2 - 0.08, mw, 0.16, fill=WH if r == len(TR) + 1 else TCH)
    col = AM if rate == 122.7 else (TE if rate >= 100 else DN)
    box(s, mx, y0 + h0 / 2 - 0.08, mw * min(rate, 130) / 130, 0.16, fill=col)
    tx = mx + mw * 100 / 130
    line(s, tx, y0 + h0 / 2 - 0.15, tx, y0 + h0 / 2 + 0.15, CH, 1.25)
x0, y0, w0, h0 = tb.cell_xy(0, 6)
text(s, x0 + 0.95 + 1.75 * 100 / 130 - 0.3, y0 + 0.04, 0.6, 0.18, P("100%", S(A7, 7.5, MU), a="c"), wrap=False, check=False)
src(s, "주: 단위 명. 달성률 = 실적 ÷ 연초 목표. 협력기관 = 2025.12.31 협약 유지 기관. 제주 미달 사유: 서귀포 거점 3월 개소로 운영 기간 10개월.\n출처: 가온길재단 사업관리시스템(가상)")

# ══════════════════════════════════════════════════════════════════════
# 18 타임라인 — 색블록 띠 + 누적 라인 (다크)
s = D.slide(L_DARK, notes="[BB-03 다크 · 차콜 풀블리드] 타임라인 원형. 월 12칸 눈금 위에 분기 색블록 4개가 노치로 맞물리고(마지막 분기만 앰버), 화이트 정사각 핀이 날짜 위치를 찍는다. 아래 네이티브 라인 차트는 같은 월 칸에 맞춰 놓았다. "
            "핀 x = 0.55 + (월−1 + (일−1)/월일수) × 1.019in. 라인 값을 바꾸면 분기 말 라벨(3·6·9·12월)도 같이 바꾼다.")
kicker(s, 3, "03  REGIONS  ·  2025 MILESTONES", dark=True)
title(s, "2025년은 강원·제주 거점 개소로 시작해 수혜자 38,200명으로 마감했다", dark=True)
SL = CW / 12
months = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
for k, m in enumerate(months):
    text(s, ML + k * SL, 1.74, SL, 0.2, P(m, S(A7, 8, CH4, spc=1.2), a="c"), wrap=False, check=False)
by, bh_ = 2.0, 0.62
X = [ML, ML + 3 * SL, ML + 6 * SL, ML + 9 * SL, CR]
d = 0.2
notch(s, X, by, bh_, [CH3, TE, CH3, AM], d, last="flat")
for i, (q, nm) in enumerate((("Q1", "모집·선발"), ("Q2", "집중 운영"), ("Q3", "확장"), ("Q4", "성과 측정"))):
    bl = X[i] + (d + 0.15 if i else 0.18)
    tc = CH if i == 3 else WH
    text(s, bl, by, 2.6, bh_, P([(q + "  ", S(A8, 12, tc)), (nm, S("bold", 11, tc))]), anchor="m", wrap=False, check=False)
ry = by + bh_ + 0.22
line(s, ML, ry, CR, ry, CH3, 0.75)
MS = [(1, 15, 31, "01.15", "협력기관 공모 개시"), (3, 4, 31, "03.04", "강원 평창·제주 서귀포\n거점 개소 → 26곳"),
      (5, 8, 31, "05.08", "디지털 첫걸음\n이동교실 100회 돌파"), (7, 1, 31, "07.01", "청년 일경험 2기\n3,600명 선발"),
      (9, 10, 30, "09.10", "기업 실습 파트너\n120곳 협약"), (12, 31, 31, "12.31", "수혜자 38,200명\n목표 대비 106.1%")]
for k, (mo, dd, nd, dt, desc) in enumerate(MS):
    px = ML + (mo - 1 + (dd - 1) / nd) * SL
    box(s, px - 0.08, ry - 0.08, 0.16, 0.16, fill=AM if k == 5 else WH)
    right = k == 5
    tx = px - 1.9 if right else px - 0.08
    text(s, tx, ry + 0.16, 1.98, 0.24, P(dt, S(A7, 11, WH), a="r" if right else "l"), wrap=False, check=False)
    text(s, tx, ry + 0.42, 1.98, 0.48, P(desc, S("reg", 9.5, CH4), a="r" if right else "l", ls=1.25))
for q in (1, 2, 3):
    xq = ML + 3 * q * SL
    line(s, xq, ry + 1.0, xq, 6.4, CH3, 0.75, dash="dash")
text(s, ML, 4.0, 4, 0.22, P([("누적 수혜자", S("bold", 10, WH)), ("   명 · 월말 기준", S("semi", 9, CH4))]), anchor="m", wrap=False, check=False)
cumv = [1900, 4600, 8100, 11900, 15800, 19400, 22300, 25600, 28900, 32100, 35300, 38200]
cd = CategoryChartData()
cd.categories = months
cd.add_series("누적 수혜자", cumv)
fx, fy, fw, fh = ML, 4.3, CW, 2.15
PL = (0.0, 0.08, 1.0, 0.84)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 9, CH4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 40000, 0
axis_style(ch.category_axis, visible=False)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.marker.style = XL_MARKER_STYLE.NONE
sr.format.line.color.rgb = rgb(TE)
sr.format.line.width = Pt(3)
chart_fonts(ch)
PX, PY, PW, PH = fx + PL[0] * fw, fy + PL[1] * fh, PL[2] * fw, PL[3] * fh
line(s, PX, PY + PH, PX + PW, PY + PH, CH3, 0.75)
for k in (2, 5, 8, 11):
    xx = PX + (k + 0.5) * PW / 12
    yy = PY + PH * (1 - cumv[k] / 40000)
    hot = k == 11
    box(s, xx - 0.06, yy - 0.06, 0.12, 0.12, fill=AM if hot else WH)
    text(s, xx - 1.2 if hot else xx - 0.6, yy - 0.42, 1.2, 0.3,
         P(f"{cumv[k]:,}", S(A8, 16 if hot else 11, AM if hot else WH), a="r" if hot else "c"), wrap=False, check=False)
src(s, "주: 누적 수혜자 = 월말 기준 실참여자 누계(중복 제외). 핀 위치는 실제 날짜 비례.  출처: 가온길재단 사업관리시스템(가상)", dark=True)

# ══════════════════════════════════════════════════════════════════════
# 19 2026 약속 — 비교 블록 칼럼
s = D.slide(L_BODY, notes="[BB-02 본문 · 블록 타이틀] 비교 블록 칼럼 원형. 2025 실적(차콜 틴트 칼럼) vs 2026 목표(앰버 칼럼)를 풀하이트 색블록으로 세우고 흰 헤어라인으로 행을 나눈다. 델타 태그 색은 '바람직한 방향=틸'이다. "
            "지표 행은 3~5개로 유지한다. 목표 수치는 예산(오른쪽 아래 차콜 블록)과 맞물려야 한다: 사업비 = 목표 인원 × 1인당 사업비.")
kicker(s, 3, "03  NEXT  ·  2026 COMMITMENTS")
title(s, "2026년에는 45,000명을 만나고, 사업비 비율을 83.0%로 올리며, 거점을 30곳으로 늘린다")
LX, C1, C2, DX = ML, 3.2, 5.4, 7.62
CWd = 2.1
hy, hh_ = 1.85, 0.6
box(s, C1, hy, CWd, hh_, fill=CH, paras=P([("2025 ACTUAL", LB(9, WH, 1.6)), ("  실적", S("bold", 10, WH))]), anchor="m", inset=0.18)
box(s, C2, hy, CWd, hh_, fill=AMD, paras=P([("2026 TARGET", LB(9, WH, 1.6)), ("  목표", S("bold", 10, WH))]), anchor="m", inset=0.18)
text(s, DX, hy, 1.3, hh_, P("CHANGE", LB(8, MU)), anchor="m", wrap=False, check=False)
ry0, rh = hy + hh_, 0.95
box(s, C1, ry0, CWd, 4 * rh, fill=TCH)
box(s, C2, ry0, CWd, 4 * rh, fill=AM)
CMP = [("수혜자", "실참여자, 중복 제외", "38,200", "명", "45,000", "명", "+17.8%", True, True),
       ("사업비 비율", "집행액 중 사업비", "81.7", "%", "83.0", "%", "+1.3%p", True, True),
       ("거점", "제주·충청 각 2곳 신설", "26", "곳", "30", "곳", "+4곳", True, True),
       ("1인당 사업비", "사업비 ÷ 실참여자", "39.8", "만 원", "38.0", "만 원", "−4.5%", False, True)]
for k, (nm, sub_, a, au, b, bu, dv, up, good) in enumerate(CMP):
    y = ry0 + k * rh
    text(s, LX, y + 0.2, 2.5, 0.3, P(nm, S("bold", 13, CH)))
    text(s, LX, y + 0.52, 2.5, 0.24, P(sub_, S("reg", 9, MU)), wrap=False, check=False)
    text(s, C1 + 0.18, y, CWd - 0.25, rh, P([(a, N(30, CH, spc=-0.8)), (au, S("bold", 11, CH))]), anchor="m", wrap=False, check=False)
    text(s, C2 + 0.18, y, CWd - 0.25, rh, P([(b, N(30, WH, spc=-0.8)), (bu, S("bold", 11, WH))]), anchor="m", wrap=False, check=False)
    dtag(s, DX, y + rh / 2 - 0.13, dv, up=up, good=good)
    if k:
        line(s, C1, y, C2 + CWd, y, WH, 1.5)
        line(s, LX, y, C1 - 0.12, y, RULE, 0.75)
        line(s, DX, y, 8.85, y, RULE, 0.75)
RX = 9.3
text(s, RX, 1.85, 3.4, 0.2, P("2026 PRIORITIES", LB(8, MU)), wrap=False, check=False)
text(s, RX, 2.07, 3.4, 0.3, P("세 가지 우선과제", S("bold", 13, CH)))
for k, (no, hh, tt) in enumerate([("01", "거점 4곳 신설", "제주 2곳 · 충청 2곳. 2025 이월 14.0억 원을 배정한다"),
                                  ("02", "재직 추적 12개월", "청년 일경험 재직 추적을 3개월에서 12개월로 늘려 1년 유지율을 공개한다"),
                                  ("03", "이동교실 240회", "디지털 첫걸음 이동교실을 2025년 160회에서 240회로 늘린다")]):
    y = 2.5 + k * 0.92
    line(s, RX, y, CR, y, CH if k == 0 else RULE, 1.5 if k == 0 else 0.75)
    text(s, RX, y + 0.1, 0.6, 0.45, P(no, N(22, TE, spc=-0.5)), wrap=False, check=False)
    text(s, RX + 0.62, y + 0.1, CR - RX - 0.62, 0.26, P(hh, S("bold", 11, CH)))
    text(s, RX + 0.62, y + 0.37, CR - RX - 0.62, 0.48, P(tt, S("reg", 9, MU), ls=1.3))
box(s, RX, 5.36, CR - RX, 0.9, fill=CH)
text(s, RX + 0.2, 5.46, 3, 0.2, P("2026 BUDGET PLAN", LB(7.5, CH4)), wrap=False, check=False)
text(s, RX + 0.17, 5.66, 1.9, 0.5, P([("206.0", N(24, WH, spc=-0.6)), ("억 원", S("bold", 10, WH))]), anchor="m", wrap=False, check=False)
text(s, RX + 1.95, 5.66, CR - RX - 2.1, 0.5, P("사업비 171.0\n+ 운영·모금 35.0", S("semi", 9, CH4), ls=1.25), anchor="m")
src(s, "주: 2026 목표는 2026.02 이사회 의결안 기준. 사업비 171.0억 = 45,000명 × 38.0만 원. 사업비 비율 = 171.0 ÷ 206.0.\n출처: 가온길재단 2026 사업계획(가상)")

# ══════════════════════════════════════════════════════════════════════
# 20 뒤표지 — 다음 목표 숫자 + 노치 밴드
s = D.slide(L_FULL, notes="[BB-05 쇼피스 · 풀블리드] 뒤표지 원형. 차콜 풀블리드 위에 다음 해 목표 숫자(200pt)를 놓고, 하단 37%를 노치 밴드 3블록(틸·진회색·앰버)으로 채워 문의·전문·문서 정보를 담는다. "
            "표지와 같은 노치 모티프로 덱을 닫는다. 연락처는 실제 정보로만 교체하고, 앰버 블록 안 글자는 차콜로 둔다.")
bg(s, color=CH)
text(s, ML, 0.55, 8, 0.22, P("NEXT STEP  ·  2026", LB(9, CH4, 2.4)), wrap=False, check=False)
num(s, 0.35, 0.8, 11.5, 3.0, [("45,000", N(200, WH, spc=-6)), ("명", S("black", 56, AM))], ls=0.88)
text(s, ML, 3.82, 10, 0.4, P("2026년에 가온길재단이 만날 사람의 수 — 2025년보다 6,800명 많다", S("semi", 16, WH)))
X = [0, 4.45, 8.9, 13.333]
d = 0.5
notch(s, X, 4.75, 2.75, [TE, CH2, AM], d)
for i, (lb, main, sub_) in enumerate((("CONTACT", "후원 문의 02-0000-0000", "give@gaongil.example"),
                                       ("FULL REPORT", "보고서 전문·재무제표", "gaongil.example/report2025"),
                                       ("DOCUMENT", "GG-IR-2025", "2026.03 발행 · 이사회 승인본"))):
    bl = X[i] + (d + 0.3 if i else ML)
    tc = CH if i == 2 else WH
    text(s, bl, 5.2, 3.3, 0.22, P(lb, LB(8, tc, 2.0)), wrap=False, check=False)
    text(s, bl, 5.5, 3.4, 0.36, P(main, S("bold", 15, tc)))
    text(s, bl, 5.9, 3.4, 0.28, P(sub_, S("reg", 11, tc)))
text(s, 0.55, 6.9, 6, 0.24, P([("가온길재단", S("bold", 8, WH)), ("    GAON-GIL FOUNDATION", LB(7, WH, 1.4))]), anchor="m", wrap=False, check=False)

out = os.path.join(HERE, "template.pptx")
D.save(out)
print("\n".join(WARN) if WARN else "no overflow warnings")
