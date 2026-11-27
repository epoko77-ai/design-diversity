# -*- coding: utf-8 -*-
"""Vivid Gradient Infographic — 크리에이터 경제 연간 트렌드 리포트 템플릿 (v5 네이티브)."""
import os, sys, json, math
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _gradfill, _strip_style, FACE, WARN
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from lxml import etree
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData, BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────────
BG, SURF, INK, MUT = "FBFAFE", "FFFFFF", "211B33", "7C7591"
VIO, COR = "7C3AED", "FB6F5C"
TV, TC, BRD = "E9E0FB", "FDE5E1", "ECE8F4"
V50, V200, C200, FNT, WHT = "F4EFFD", "C9B3F5", "FCC3BA", "B3AEC2", "FFFFFF"
GRAD = [(0, VIO), (1, COR)]


def lerp(t):
    a = [int(VIO[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(COR[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(a[k] + (b[k] - a[k]) * t):02X}" for k in range(3))


# ── 캔버스·그리드 ────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, CR = 0.7, 12.633
CW = CR - ML
GUT = 0.2
COL = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COL + GUT)


def span(n):
    return n * COL + (n - 1) * GUT


# ── 폰트 ────────────────────────────────────────────────────────────
PX8, PB, PS, PM = face("poppins", 800), face("poppins", 700), face("poppins", 600), face("poppins", 500)
# Poppins Bold의 한글 짝을 Pretendard SemiBold(이름 있는 굵기)로 — "Pretendard"+bold 플래그는 런 굵기와 어긋난다
FACE[PB + "+semi"] = FACE[PB][:3] + ("semi",)
PB = PB + "+semi"
T_TITLE = S(PS, 25, INK, spc=-0.5)
T_LAB = S(PS, 7.5, MUT, spc=1.4)
T_DESC = S("reg", 9.5, MUT)


def KS(c=VIO, s=8):
    return S(PB, s, c, spc=1.8)


THEME = {"name": "Vivid Gradient Infographic",
         "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": BG, "accent1": VIO, "accent2": COR,
                    "accent3": V200, "accent4": C200, "accent5": TV, "accent6": TC, "hlink": VIO, "folHlink": MUT},
         "major": FACE["semi"][0], "minor": FACE["reg"][0]}

L_COVER, L_DIVA, L_DIVB, L_BODY, L_FULL = ("VG 01 표지", "VG 02 챕터 간지 A", "VG 03 챕터 간지 B",
                                           "VG 04 리포트 본문", "VG 05 풀 캔버스")
D = Deck(THEME)
D.prs.core_properties.title = "Vivid Gradient Infographic — 크리에이터 경제 트렌드 리포트 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 1: L_DIVA, 2: L_DIVB, 5: L_BODY, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, BG)


# ── 로컬 헬퍼 (kit 제안 후보) ─────────────────────────────────────────
def grad_text(tb, runs=None, stops=GRAD, angle=0):
    """텍스트 런 채움을 그라디언트로(슬라이드당 1곳 원칙)."""
    k = 0
    for p in tb.text_frame.paragraphs:
        for r in p.runs:
            if runs is None or k in runs:
                rPr = r._r.get_or_add_rPr()
                sf = rPr.find(qn("a:solidFill"))
                g = _gradfill(stops, angle)
                if sf is not None:
                    sf.addprevious(g)
                    rPr.remove(sf)
                else:
                    rPr.insert(0, g)
            k += 1
    return tb


def chart_grad(fmt, stops=GRAD, angle=90):
    """차트 계열·점 채움을 그라디언트로."""
    fmt.fill.solid()
    spPr = fmt._element.get_or_add_spPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    spPr.insert(0, _gradfill(stops, angle))


def chart_ln_grad(fmt, w, stops=GRAD, angle=0):
    """차트 라인 계열 선을 그라디언트 + 라운드 캡으로."""
    fmt.line.width = Pt(w)
    fmt.line.color.rgb = rgb(VIO)
    ln = fmt._element.get_or_add_spPr().find(qn("a:ln"))
    sf = ln.find(qn("a:solidFill"))
    sf.addprevious(_gradfill(stops, angle))
    ln.remove(sf)
    ln.set("cap", "rnd")


def cap(s, x, y, w, h, fill=None, line=None, lw=0.75, grad=None, angle=0, paras=None, anchor="m",
        inset=0.04, check=True, alpha=None):
    """시그니처 캡슐(반경 = 높이/2)."""
    sh = box(s, x, y, w, h, fill=fill, line=line, lw=lw, shape="round", adj=[0.5], paras=paras,
             anchor=anchor, inset=inset, inset_tb=0.0, check=check)
    if grad:
        set_fill(sh, grad=grad, angle=angle)
    elif fill and alpha is not None:
        set_fill(sh, fill, alpha=alpha)
    return sh


def ripple(s, x, y, w, h, n=3, step=0.2, color=VIO, a0=0.5, lw=0.75):
    """캡슐 리플 — 같은 중심의 외곽선 캡슐."""
    out = []
    for k in range(1, n + 1):
        d = k * step
        sh = box(s, x - d, y - d, w + 2 * d, h + 2 * d, line=color, lw=lw, shape="round", adj=[0.5])
        line_alpha(sh, a0 * (1 - (k - 1) / n))
        out.append(sh)
    return out


def glow(s, x, y, w, h, a=0.22):
    sh = box(s, x, y, w, h, shape="oval")
    set_fill(sh, grad=[(0, WHT, a), (1, WHT, 0)], kind="circle")
    return sh


def footnote(s, note, src, w=None, y=6.58):
    text(s, ML, y, w or span(9), 0.36,
         [P([("주: ", S("semi", 7.5, MUT)), (note, S("reg", 7.5, MUT))], ls=1.12),
          P([("출처: ", S("semi", 7.5, MUT)), (src, S("reg", 7.5, MUT))], ls=1.12)])


CHAP = ["MARKET SIZE", "PLATFORM & FORMAT", "AD EFFICIENCY", "OUTLOOK 2027"]


def kick(s, ch=None, label=None):
    if ch:
        runs = [(f"CH.0{ch}", KS()), ("   " + CHAP[ch - 1], S(PS, 8, MUT, spc=1.8))]
    else:
        runs = [(label, KS())]
    text(s, ML, 0.34, 6.5, 0.2, P(runs), wrap=False, check=False)
    for i in range(4):
        x = CR - 1.62 + i * 0.42
        if ch and i == ch - 1:
            cap(s, x, 0.41, 0.34, 0.06, grad=GRAD)
        else:
            cap(s, x, 0.41, 0.34, 0.06, fill=BRD)


def N(lay, t):
    return f"[{lay}] {t}"


def body(title, ch=None, label=None, notes=""):
    s = D.slide(L_BODY, notes=N(L_BODY, notes))
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.02))
    _check_fit(P(title, T_TITLE, ls=1.02), CW, 0.9, label="title")
    kick(s, ch, label)
    return s


def ph(s, *types):
    return [p for p in s.placeholders if p.placeholder_format.type in types][0]


def lph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types][0]


TT = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
BB = (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE)

# ── 레이아웃 ─────────────────────────────────────────────────────────
style_placeholder(lph(D.layouts[L_COVER], *TT), ML, 1.3, 8.8, 1.45, 40, PX8, WHT, spc=-1.2, ls=1.04,
                  prompt="리포트 제목 (2줄, 흰 글씨)")
style_placeholder(lph(D.layouts[L_COVER], *BB), ML, 6.42, 7.6, 0.58, 11.5, "med", INK, ls=1.3,
                  prompt="부제 — 리포트 범위 한 줄")
style_placeholder(lph(D.layouts[L_DIVA], *TT), ML, 1.45, 3.3, 1.35, 36, PX8, INK, spc=-1.2, ls=1.0,
                  anchor="b", prompt="챕터 제목")
style_placeholder(lph(D.layouts[L_DIVA], *BB), ML, 3.0, 3.25, 1.3, 11.5, "reg", MUT, ls=1.45,
                  prompt="챕터 결론 1~2문장")
style_placeholder(lph(D.layouts[L_DIVB], *TT), 9.38, 1.45, 3.25, 1.35, 36, PX8, INK, spc=-1.2, ls=1.0,
                  anchor="b", prompt="챕터 제목")
style_placeholder(lph(D.layouts[L_DIVB], *BB), 9.38, 3.0, 3.25, 1.3, 11.5, "reg", MUT, ls=1.45,
                  prompt="챕터 결론 1~2문장")
style_placeholder(lph(D.layouts[L_BODY], *TT), ML, 0.58, CW, 0.9, 25, PS, INK, spc=-0.5, ls=1.02,
                  anchor="b", prompt="결론을 한 문장으로 (최대 2줄)")

sc = D.scratch()


def to_layout(shapes, lname, back=True):
    for sh in shapes:
        D.move_to_layout(sh, lname)
    if back:
        for sh in reversed(shapes):
            to_back(sh)


# 표지: 왼쪽으로 잘려 나가는 거대 캡슐 + 리플
cv = ripple(sc, -2.2, 0.55, 14.0, 5.1, n=3, step=0.2, a0=0.5)
cv += [cap(sc, -2.2, 0.55, 14.0, 5.1, grad=GRAD, angle=0), glow(sc, -0.8, -0.2, 8.0, 4.8, 0.24)]
inner = box(sc, -2.2 + 0.22, 0.77, 14.0 - 0.44, 5.1 - 0.44, line=WHT, lw=0.75, shape="round", adj=[0.5])
line_alpha(inner, 0.28)
cv.append(inner)
to_layout(cv, L_COVER)


def divider_art(xc, lname):
    arr = ripple(sc, xc, 0.45, 10.75, 6.6, n=3, step=0.18, a0=0.5)
    arr += [cap(sc, xc, 0.45, 10.75, 6.6, grad=GRAD, angle=0),
            glow(sc, xc + (0.6 if xc > 0 else 3.6), 0.1, 6.4, 4.8, 0.2)]
    ib = box(sc, xc + 0.25, 0.7, 10.25, 6.1, line=WHT, lw=0.75, shape="round", adj=[0.5])
    line_alpha(ib, 0.25)
    arr.append(ib)
    to_layout(arr, lname)


divider_art(4.7, L_DIVA)
divider_art(-2.117, L_DIVB)

# 본문: 제목 아래 그라디언트 캡슐 언더라인 + 바닥글
for lname in (L_BODY, L_FULL):
    if lname == L_BODY:
        to_layout([cap(sc, ML, 1.58, 1.0, 0.055, grad=GRAD)], lname, back=False)
    to_layout([text(sc, ML, 7.02, 6, 0.18, P("TINOVA INSIGHT LAB   ·   CREATOR ECONOMY OUTLOOK 2027",
                                             S(PM, 7, MUT, spc=1.2)), wrap=False, check=False),
               cap(sc, CR - 0.43, 7.075, 0.075, 0.075, grad=GRAD),
               D.field_box(sc.shapes, CR - 0.33, 7.0, 0.33, 0.2, S(PS, 9, INK))], lname, back=False)

# ── 공통 데이터 (모든 장이 이 값을 공유) ─────────────────────────────
YRS = ["2021", "2022", "2023", "2024", "2025", "2026", "2027E", "2028E", "2029E", "2030E"]
SIZE = [3.2, 4.1, 5.3, 6.6, 8.1, 9.8, 11.6, 13.5, 15.4, 17.3]   # 조 원
NOTE_MKT = "크리에이터 경제 = 브랜드 협업 + 커머스(판매·제휴 수수료) + 팬 결제(구독·후원). 2026년은 1~10월 집계 + 11~12월 추정(잠정)."
SRC = "티노바 인사이트랩 크리에이터 경제 패널(가상), 2026.11"

# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(L_COVER, notes=N(L_COVER, "거대 캡슐과 리플은 레이아웃에 고정돼 있어 지우지 않아도 된다. 제목은 흰색 2줄, '2027'은 발행 연도나 핵심 숫자 하나로만 바꾼다. 캡슐 안 막대 10개는 덱 핵심 시계열을 추상화한 것이니 값이 바뀌면 높이를 비례로 다시 맞춘다."))
text(s, ML, 0.98, 8.5, 0.22, P([("TINOVA INSIGHT LAB", S(PB, 9, WHT, spc=2.4)),
                                ("   ·   ANNUAL TREND REPORT  VOL.06", S(PS, 9, WHT, spc=2.4))]), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("크리에이터 경제,\n10조 원 시대의 문법", S(PX8, 40, WHT, spc=-1.2), ls=1.04))
text(s, 0.45, 2.7, 7.3, 2.85, P("2027", S(PX8, 180, WHT, spc=-7), ls=0.86), anchor="b", check=False)
for i, v in enumerate(SIZE):
    hh = 2.0 * v / 17.3
    x = 7.55 + i * 0.27
    if i < 5:
        cap(s, x, 4.95 - hh, 0.15, hh, fill=WHT, alpha=0.38)
    elif i == 5:
        cap(s, x, 4.95 - hh, 0.15, hh, fill=WHT)
    else:
        b = cap(s, x, 4.95 - hh, 0.15, hh, line=WHT, lw=1.0)
        line_alpha(b, 0.85)
text(s, 7.55, 5.04, 3.0, 0.2, P([("9.8", S(PB, 9, WHT)), ("조 원  →  ", S("med", 8.5, WHT)), ("17.3", S(PB, 9, WHT)),
                                 ("조 원   2026 → 2030E", S("med", 8.5, WHT))]), wrap=False, check=False)
fill_tf(ph(s, *BB).text_frame, P("국내 크리에이터 경제 연간 트렌드 리포트 — 시장 규모 · 플랫폼과 포맷 · 광고 효율 · 2027 전망",
                                 S("med", 11.5, INK), ls=1.3))
text(s, 8.6, 6.45, CR - 8.6, 0.5, [P("PUBLISHED 2026.12   ·   SEOUL", S(PS, 8, INK, spc=1.4), a="r"),
                                   P("표본 크리에이터 12,400명 · 광고 캠페인 3,860건", S("reg", 8.5, MUT), a="r", sb=3)])

# ═════════════════════════ 02 목차 ═════════════════════════
s = D.slide(L_FULL, notes=N(L_FULL, "목차 원형. 오른쪽 행은 질문형 장 제목 + 범위 + 쪽 번호로 구성하고, 장이 늘면 행 높이 1.3in를 유지한 채 5행까지 쓴다. 왼쪽 아래 캡슐 막대는 표지와 같은 시계열이며 2026 막대만 그라디언트다."))
text(s, ML, 0.62, 4, 0.2, P("CONTENTS", KS()), wrap=False, check=False)
text(s, ML, 0.95, 5.0, 1.3, P("네 개의 질문,\n스무 장의 답", S(PX8, 34, INK, spc=-1.0), ls=1.05))
text(s, ML, 2.45, 4.6, 0.9, P("2026년 1~10월 집계에 11~12월 추정을 더한 국내 크리에이터 경제 연간 리포트다. "
                              "표본은 크리에이터 12,400명, 광고 캠페인 3,860건이다.", S("reg", 10.5, MUT), ls=1.5))
text(s, ML, 3.62, 4.4, 0.2, P("국내 크리에이터 경제 규모 · 조 원", T_LAB), wrap=False, check=False)
for i, v in enumerate(SIZE):
    hh = 2.35 * v / 17.3
    x = ML + i * 0.44
    if i < 5:
        cap(s, x, 6.3 - hh, 0.26, hh, fill=TV)
    elif i == 5:
        cap(s, x, 6.3 - hh, 0.26, hh, grad=GRAD, angle=90)
    else:
        cap(s, x, 6.3 - hh, 0.26, hh, fill=TC)
    text(s, x - 0.1, 6.38, 0.46, 0.18, P("'" + YRS[i][2:], S(PM, 7, MUT), a="c"), wrap=False, check=False)
    if i in (0, 5, 9):
        text(s, x - 0.2, 6.3 - hh - 0.24, 0.66, 0.2, P(f"{v}", S(PB, 9, VIO if i == 5 else INK), a="c"),
             wrap=False, check=False)
TOC = [("시장은 얼마나 커졌나", "10년 성장 곡선과 돈이 들어오는 세 갈래", "04–06"),
       ("어디서, 어떤 포맷이 크나", "플랫폼별 성장률, 포맷 점유율, 2027 트렌드 레이더", "07–11"),
       ("광고비는 어디서 가장 효율적인가", "티어별 단가·참여율, 벤치마크 표, 구매 전환 퍼널", "12–15"),
       ("2027년에는 무엇이 달라지나", "2030 성장 브리지, 캠페인 운영 사이클, 연간 캘린더", "16–19")]
line(s, 6.0, 1.05, CR, 1.05, INK, 0.75)
for i, (q, d, pg) in enumerate(TOC):
    y = 1.05 + i * 1.3
    cap(s, 6.0, y + 0.22, 0.62, 0.32, grad=GRAD, paras=P(f"0{i+1}", S(PB, 11, WHT), a="c"), check=False)
    text(s, 6.9, y + 0.14, 4.6, 0.45, P(q, S(PB, 19, INK, spc=-0.4)))
    text(s, 6.9, y + 0.64, 4.6, 0.5, P(d, S("reg", 10, MUT), ls=1.4))
    text(s, 11.5, y + 0.22, CR - 11.5, 0.3, P(pg, S(PS, 11, INK), a="r"), wrap=False, check=False)
    line(s, 6.0, y + 1.3, CR, y + 1.3, BRD, 0.75)

# ═════════════════════════ 03 핵심 요약 ═════════════════════════
s = body("2026년 국내 크리에이터 경제는 9.8조 원, 5년 새 3.1배가 됐다", label="KEY FINDINGS",
         notes="왼쪽 큰 숫자 1개 + 근거, 오른쪽 발견 4행. 큰 숫자 런만 그라디언트(슬라이드당 1곳)이고 단위는 30pt로 대비시킨다. 행 수는 3~4개, 오른쪽 숫자는 각 행 제목에 나온 값과 같아야 한다.")
text(s, ML, 1.9, 4, 0.2, P("MARKET SIZE · 2026", KS()), wrap=False, check=False)
tb = text(s, 0.55, 1.95, 5.0, 2.35, P([("9.8", S(PX8, 150, INK, spc=-5)), ("조 원", S(PB, 30, INK, spc=-0.5))], ls=0.85),
          anchor="b", check=False)
grad_text(tb, [0])
text(s, ML, 4.4, 4.5, 0.65, P("2026년 국내 크리에이터 경제 규모(잠정). 2021년 3.2조 원의 3.1배, 연평균 25.1% 성장.",
                             S("reg", 10.5, MUT), ls=1.45))
text(s, ML, 5.25, 4.4, 0.2, P([("2030E 경로", S(PB, 8.5, INK)), ("    9.8 / 17.3조 원 · 57% 지점", S(PM, 8.5, MUT))]),
     wrap=False, check=False)
cap(s, ML, 5.55, 4.4, 0.16, fill=TV)
fw = 4.4 * 9.8 / 17.3
cap(s, ML, 5.55, fw, 0.16, grad=GRAD)
text(s, ML + fw - 0.6, 5.8, 1.2, 0.2, P("2026  9.8", S(PS, 8, INK), a="c"), wrap=False, check=False)
text(s, ML + 4.4 - 1.2, 5.8, 1.2, 0.2, P("2030E  17.3", S(PS, 8, MUT), a="r"), wrap=False, check=False)
line(s, 5.62, 1.95, 5.62, 6.35, BRD, 0.75)
text(s, 5.95, 1.9, 4, 0.2, P("KEY FINDINGS", KS()), wrap=False, check=False)
FIND = [("숏폼이 광고비의 절반 가까이를 가져갔다", "60초 미만 영상 비중이 2021년 12%에서 2026년 47%로. 2024년에 롱폼을 넘어섰다.", "47", "%"),
        ("커머스가 가장 빠르게 큰다", "커머스 매출이 3년 새 1.4조 원에서 3.0조 원으로. 2030년까지 늘어날 7.5조 원 중 3.2조 원을 만든다.", "2.1", "배"),
        ("작은 크리에이터일수록 싸게 닿는다", "참여 1건당 비용은 나노 62원, 메가 1,775원. 예산은 미드 티어(31%)에 가장 많이 몰린다.", "28.7", "배"),
        ("2030년 17.3조 원, 성장률은 15.3%로", "2021–2026년 연평균 25.1%에서 둔화하지만, 규모는 4년 새 1.8배가 된다.", "17.3", "조 원")]
line(s, 5.95, 2.2, CR, 2.2, INK, 0.75)
for i, (hd, ds, num, unit) in enumerate(FIND):
    y = 2.2 + i * 1.04
    text(s, 5.95, y + 0.17, 0.4, 0.2, P(f"0{i+1}", S(PB, 9, VIO)), wrap=False, check=False)
    text(s, 6.45, y + 0.12, 4.4, 0.32, P(hd, S(PB, 13.5, INK, spc=-0.3)))
    text(s, 6.45, y + 0.46, 4.3, 0.5, P(ds, S("reg", 9.5, MUT), ls=1.35))
    text(s, 10.85, y + 0.1, CR - 10.85, 0.6, P([(num, S(PX8, 30, INK, spc=-1)), (unit, S(PB, 12, INK))], a="r"),
         check=False)
    line(s, 5.95, y + 1.04, CR, y + 1.04, BRD, 0.75)
footnote(s, NOTE_MKT + " 연평균 = (9.8 ÷ 3.2)^(1/5) − 1.", SRC, w=CW)


# ═════════════════════════ 간지 ═════════════════════════
def divider(n, title, concl, pages, left_capsule=False):
    lname = L_DIVB if left_capsule else L_DIVA
    s = D.slide(lname, notes=N(lname, "챕터 간지. 캡슐·리플은 레이아웃에 고정, 캡슐 안 거대 번호(300pt, 흰색)와 왼쪽(또는 오른쪽) 제목·결론·포함 페이지만 바꾼다. A(캡슐 오른쪽)와 B(캡슐 왼쪽)를 번갈아 써서 리듬을 만든다."))
    tx = 9.38 if left_capsule else ML
    nx = 0.55 if left_capsule else 5.75
    text(s, nx, 0.95, 7.0, 5.6, P(f"0{n}", S(PX8, 300, WHT, spc=-10), ls=0.82), anchor="m", check=False)
    text(s, nx + 0.2, 6.25, 5.5, 0.2, P(f"CHAPTER 0{n} / 04   ·   PAGES {pages[0][0]}–{pages[-1][0]}",
                                       S(PS, 8.5, WHT, spc=2)), wrap=False, check=False)
    text(s, tx, 1.0, 3.25, 0.2, P(f"CHAPTER 0{n}", KS()), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S(PX8, 36, INK, spc=-1.2), ls=1.0))
    _check_fit(P(title, S(PX8, 36, INK, spc=-1.2), ls=1.0), 3.3, 1.35, label="div title")
    fill_tf(ph(s, *BB).text_frame, P(concl, S("reg", 11.5, MUT), ls=1.45))
    _check_fit(P(concl, S("reg", 11.5, MUT), ls=1.45), 3.25, 1.3, label="div body")
    line(s, tx, 4.62, tx + 3.25, 4.62, INK, 0.75)
    for i, (pg, nm) in enumerate(pages):
        y = 4.66 + i * 0.4
        text(s, tx, y + 0.11, 0.45, 0.2, P(pg, S(PB, 9, VIO)), wrap=False, check=False)
        text(s, tx + 0.45, y + 0.09, 2.8, 0.22, P(nm, S("med", 10.5, INK)), wrap=False, check=False)
        line(s, tx, y + 0.4, tx + 3.25, y + 0.4, BRD, 0.5)
    return s


divider(1, "시장 규모", "5년 만에 3배가 된 시장. 성장률은 내려가도 2030년 17.3조 원까지 간다.",
        [("05", "10년 성장 곡선"), ("06", "돈이 들어오는 세 갈래")])

# ═════════════════════════ 05 히어로 막대 ═════════════════════════
s = body("시장은 5년 새 3.1배 커졌고, 성장률이 15%대로 내려가도 2030년 17.3조 원에 이른다", ch=1,
         notes="히어로 차트 원형(슬라이드 전폭). 실적은 바이올렛 틴트, 기준연도 1개만 그라디언트, 전망은 코랄 틴트로 칠한다. 값을 바꾸면 CAGR 캡슐 브래킷과 실적/전망 점선의 위치를 bar_geom 좌표로 다시 맞춘다.")
X0, Y0, W0, H0 = ML, 1.85, CW, 4.62
PLY = (0.0, 0.14, 1.0, 0.76)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("크리에이터 경제 규모(조 원)", SIZE, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(X0), E(Y0), E(W0), E(H0), cd).chart
chart_base(ch, 10, MUT, face=PM, plot_layout=PLY)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 21, 0
axis_style(ch.category_axis, MUT, 10, line=BRD, face=PM)
pl = ch.plots[0]
pl.gap_width = 67
ser = pl.series[0]
for i in range(10):
    if i == 5:
        chart_grad(ser.points[i].format, GRAD, 90)
    else:
        fill_of(ser.points[i].format, TV if i < 5 else TC)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "0.0", False
dl.font.size, dl.font.name = Pt(12), FACE[PS][0]
dl.font.color.rgb = rgb(INK)
chart_fonts(ch, ea=FACE["med"][0], latin=FACE[PM][0])
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(X0, Y0, W0, H0, PLY, 10, 67, 21)


def bracket(s, x1, x2, y, label, filled):
    line(s, x1, y, x2, y, MUT, 0.75)
    line(s, x1, y, x1, y + 0.1, MUT, 0.75)
    line(s, x2, y, x2, y + 0.1, MUT, 0.75)
    wv = 1.45
    if filled:
        cap(s, (x1 + x2) / 2 - wv / 2, y - 0.15, wv, 0.3, grad=GRAD, paras=P(label, S(PB, 10, WHT), a="c"), check=False)
    else:
        cap(s, (x1 + x2) / 2 - wv / 2, y - 0.15, wv, 0.3, fill=WHT, line=VIO, lw=1.0,
            paras=P(label, S(PB, 10, VIO), a="c"), check=False)


bracket(s, cc(0), cc(5), vy(9.8) - 0.55, "CAGR 25.1%", True)
bracket(s, cc(5), cc(9), vy(17.3) - 0.55, "CAGR 15.3%", False)
xd = (cc(5) + cc(6)) / 2
line(s, xd, 2.75, xd, PY + PH, FNT, 0.75, dash="dash")
text(s, xd - 1.0, 2.78, 0.92, 0.18, P("ACTUAL", S(PS, 7.5, MUT, spc=1.4), a="r"), wrap=False, check=False)
text(s, xd + 0.08, 2.78, 1.0, 0.18, P("FORECAST", S(PS, 7.5, MUT, spc=1.4)), wrap=False, check=False)
tb = text(s, 0.85, 1.95, 1.4, 0.85, P([("3.1", S(PX8, 46, INK, spc=-1.5)), ("×", S(PB, 24, INK))]), check=False)
grad_text(tb, [0])
text(s, 2.15, 2.15, 2.0, 0.45, [P("5년 새 규모", S(PB, 9.5, INK)), P("2021 → 2026", S(PM, 8.5, MUT))])
text(s, 0.85, 2.8, 1.4, 0.85, P([("1.8", S(PX8, 46, INK, spc=-1.5)), ("×", S(PB, 24, INK))]), check=False)
text(s, 2.15, 3.0, 2.0, 0.45, [P("4년 새 규모", S(PB, 9.5, INK)), P("2026 → 2030E", S(PM, 8.5, MUT))])
text(s, 7.6, 1.88, CR - 7.6, 0.2, P("국내 크리에이터 경제 규모 · 단위 조 원", S(PS, 8.5, INK), a="r"), wrap=False, check=False)
for (lx, lab, f) in ((8.3, "실적 2021–2025", TV), (9.92, "2026 잠정", None), (11.02, "전망 2027E–2030E", TC)):
    if f:
        cap(s, lx, 2.17, 0.26, 0.12, fill=f)
    else:
        cap(s, lx, 2.17, 0.26, 0.12, grad=GRAD)
    text(s, lx + 0.32, 2.12, 1.4, 0.2, P(lab, S("reg", 8, MUT)), wrap=False, check=False)
footnote(s, NOTE_MKT + " CAGR 2021–2026 = (9.8 ÷ 3.2)^(1/5) − 1 = 25.1%, 2026–2030E = (17.3 ÷ 9.8)^(1/4) − 1 = 15.3%.", SRC, w=CW)

# ═════════════════════════ 06 도넛 ═════════════════════════
s = body("브랜드 협업이 절반을 넘고, 가장 빨리 크는 갈래는 3년 새 2.1배가 된 커머스다", ch=1,
         notes="구성비 원형. 도넛은 3조각 이하, 이야기의 주인공 조각 1개만 그라디언트, 나머지는 같은 계열 틴트. 오른쪽 행은 도넛과 같은 순서로 두고, 합계(9.8조 원)와 각 행 값의 합이 맞는지 확인한다.")
DX, DY, DS = 0.9, 1.95, 4.5
cd = CategoryChartData()
cd.categories = ["브랜드 협업", "커머스", "팬 결제"]
cd.add_series("2026 구성비(%)", [52, 31, 17])
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 9, MUT, plot_layout=(0.03, 0.03, 0.94, 0.94))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "64")):
    el = dn.find(qn(tag))
    if el is None:
        el = etree.SubElement(dn, qn(tag))
    el.set("val", val)
ser = ch.plots[0].series[0]
fill_of(ser.points[0].format, V200, line=WHT, lw=2.5)
ser.points[1].format.line.color.rgb = rgb(WHT)
ser.points[1].format.line.width = Pt(2.5)
chart_grad(ser.points[1].format, GRAD, 45)
fill_of(ser.points[2].format, C200, line=WHT, lw=2.5)
chart_fonts(ch, ea=FACE["med"][0])
dcx, dcy = DX + DS / 2, DY + DS / 2
rmid = (DS * 0.94 / 2) * (1 + 0.64) / 2
for frac0, frac1, lab, col in ((0, .52, "52%", INK), (.52, .83, "31%", WHT), (.83, 1.0, "17%", INK)):
    th = math.radians(360 * (frac0 + frac1) / 2)
    px, py = dcx + rmid * math.sin(th), dcy - rmid * math.cos(th)
    text(s, px - 0.4, py - 0.13, 0.8, 0.26, P(lab, S(PB, 12, col), a="c"), wrap=False, check=False)
tb = text(s, dcx - 1.2, dcy - 0.62, 2.4, 0.8, P([("9.8", S(PX8, 46, INK, spc=-1.5)), ("조 원", S(PB, 15, INK))], a="c"),
          check=False)
grad_text(tb, [0])
text(s, dcx - 1.2, dcy + 0.2, 2.4, 0.2, P("2026 · 잠정", S(PM, 8.5, MUT, spc=1), a="c"), wrap=False, check=False)
RX = 6.55
for lx, lab in ((RX, "구분"), (9.35, "2026 규모"), (10.75, "비중"), (11.45, "3년 증감")):
    text(s, lx, 1.98, 1.4, 0.2, P(lab, T_LAB, a="r" if lab == "3년 증감" else "l"), wrap=False, check=False) \
        if lab != "3년 증감" else text(s, lx, 1.98, CR - lx, 0.2, P(lab, T_LAB, a="r"), wrap=False, check=False)
line(s, RX, 2.25, CR, 2.25, INK, 0.75)
MIX = [("브랜드 협업", "PPL · 브랜디드 영상 · 숏폼 광고", "5.1", "52%", "+2.1조", "3.0 → 5.1", V200),
       ("커머스", "라이브 판매 · 제휴 링크 수수료 · 자체 상품", "3.0", "31%", "+1.6조", "1.4 → 3.0", None),
       ("팬 결제", "구독 멤버십 · 후원 · 유료 콘텐츠", "1.7", "17%", "+0.8조", "0.9 → 1.7", C200)]
for i, (nm, ds, v, sh, dlt, rng, col) in enumerate(MIX):
    y = 2.35 + i * 1.15
    if col:
        cap(s, RX, y + 0.2, 0.3, 0.13, fill=col)
    else:
        cap(s, RX, y + 0.2, 0.3, 0.13, grad=GRAD)
    text(s, RX + 0.43, y + 0.1, 2.3, 0.35, P(nm, S(PB, 15, INK)))
    text(s, RX + 0.43, y + 0.5, 2.3, 0.55, P(ds, S("reg", 9, MUT), ls=1.35))
    text(s, 9.35, y + 0.04, 1.4, 0.6, P([(v, S(PX8, 26, INK, spc=-0.8)), ("조 원", S(PB, 11, INK))]), check=False)
    text(s, 10.75, y + 0.13, 0.7, 0.4, P(sh, S(PB, 15, INK)), wrap=False, check=False)
    text(s, 11.45, y + 0.12, CR - 11.45, 0.3, P(dlt, S(PB, 13, VIO if i == 1 else INK), a="r"), wrap=False, check=False)
    text(s, 11.45, y + 0.46, CR - 11.45, 0.25, P(rng, S(PM, 8.5, MUT), a="r"), wrap=False, check=False)
    line(s, RX, y + 1.15, CR, y + 1.15, BRD, 0.75)
text(s, RX, 5.95, CR - RX, 0.5, P([("WATCH   ", KS()), ("커머스는 3년 새 1.4조 원에서 3.0조 원으로 2.1배. 세 갈래 중 가장 빠르다.",
                                                         S("med", 10.5, INK))], ls=1.3))
footnote(s, "구성비는 2026년 잠정치 9.8조 원 기준. 3년 증감은 2023년(5.3조 원) 대비, 단위 조 원. 반올림으로 합계가 다를 수 있다.", SRC, w=5.6)

divider(2, "플랫폼과\n포맷", "1분이 안 되는 영상이 광고비의 47%를 가져간다. 숏폼과 라이브가 성장을 끌고, 롱폼은 단가로 버틴다.",
        [("08", "플랫폼별 수익 증가율"), ("09", "포맷별 광고비 점유율"), ("10", "숏폼 47%"), ("11", "2027 트렌드 레이더")],
        left_capsule=True)

# ═════════════════════════ 08 가로 막대 ═════════════════════════
s = body("숏폼 크리에이터 수익이 41% 늘어 1위, 블로그·커뮤니티는 4%에 그쳤다", ch=2,
         notes="순위 가로 막대 원형. 1위(또는 주인공) 막대 1개만 그라디언트, 나머지는 바이올렛 틴트. 주석 캡슐은 막대 끝 값 라벨 오른쪽에 두고, 오른쪽 읽기 패널 3행은 차트 속 숫자만 인용한다.")
BX, BY, BW_, BH_ = ML, 1.9, 7.7, 4.5
BPL = (0.25, 0.02, 0.62, 0.96)
PLAT = ["숏폼 영상", "라이브 커머스", "뉴스레터·구독", "오디오·팟캐스트", "롱폼 영상", "블로그·커뮤니티"]
GROW = [41, 33, 24, 18, 9, 4]
cd = CategoryChartData()
cd.categories = PLAT
cd.add_series("2026 크리에이터 수익 증가율(%)", GROW)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(BX), E(BY), E(BW_), E(BH_), cd).chart
chart_base(ch, 10.5, INK, face="med", plot_layout=BPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 50, 0
axis_style(ch.category_axis, INK, 10.5, line=BRD, face="med")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 45
ser = pl.series[0]
for i in range(6):
    if i == 0:
        chart_grad(ser.points[i].format, GRAD, 0)
    else:
        fill_of(ser.points[i].format, TV)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = '0"%"', False
dl.font.size, dl.font.name = Pt(12), FACE[PS][0]
dl.font.color.rgb = rgb(INK)
chart_fonts(ch, ea=FACE["med"][0], latin=FACE["med"][0])
bc, bh, vx, _ = bar_geom(BX, BY, BW_, BH_, BPL, 6, 45, 50, horizontal=True)
cap(s, vx(41) + 0.62, bc(0) - 0.14, 1.35, 0.28, fill=WHT, line=VIO, lw=1.0,
    paras=P("+12%p vs 2025", S(PB, 9, VIO), a="c"), check=False)
RX = 8.95
text(s, RX, 1.95, 3.6, 0.2, P("READING THE CHART", KS()), wrap=False, check=False)
line(s, RX, 2.25, CR, 2.25, INK, 0.75)
READ = [("숏폼 41% — 1년 새 12%p 가속", "2025년 증가율 29%에서 올해 41%로. 시리즈형 숏드라마와 쇼핑 태그가 끌었다."),
        ("롱폼 9% — 단가로 버틴다", "협업 1건당 단가는 숏폼의 2.6배. 편수는 줄었지만 매출은 지켰다."),
        ("블로그·커뮤니티 4%", "검색 유입 감소가 그대로 반영됐다. 뉴스레터·구독(24%)으로 옮겨 가는 흐름이 뚜렷하다.")]
for i, (hd, ds) in enumerate(READ):
    y = 2.25 + i * 1.33
    text(s, RX, y + 0.18, 0.4, 0.2, P(f"0{i+1}", S(PB, 9, VIO)), wrap=False, check=False)
    text(s, RX + 0.4, y + 0.14, CR - RX - 0.4, 0.3, P(hd, S(PB, 12.5, INK, spc=-0.2)))
    text(s, RX + 0.4, y + 0.5, CR - RX - 0.4, 0.75, P(ds, T_DESC, ls=1.4))
    line(s, RX, y + 1.33, CR, y + 1.33, BRD, 0.75)
footnote(s, "플랫폼 유형별 크리에이터 수익의 전년 대비 증가율, 2026년 잠정. 수익 = 브랜드 협업 + 커머스 + 팬 결제.", SRC, w=7.7)

# ═════════════════════════ 09 라인 크로스오버 ═════════════════════════
s = body("숏폼은 2024년 롱폼을 따라잡았고, 2026년 크리에이터 광고비의 47%를 차지한다", ch=2,
         notes="추이 라인 원형. 주인공 계열 1개만 3.5pt 그라디언트 선, 나머지는 1.75pt 틴트. 범례 대신 선 끝 직접 라벨, 교차점에는 그라디언트 점 + 주석 캡슐. 값이 바뀌면 끝 라벨 y와 교차점 좌표를 다시 계산한다.")
LX, LY, LW, LH = ML, 1.85, 8.4, 4.6
LPL = (0.03, 0.06, 0.80, 0.84)
FMT = {"숏폼": [12, 19, 27, 35, 41, 47], "롱폼": [46, 43, 39, 35, 31, 28],
       "라이브": [8, 9, 11, 12, 14, 15], "이미지·텍스트": [34, 29, 23, 18, 14, 10]}
cd = CategoryChartData()
cd.categories = YRS[:6]
for k, v in FMT.items():
    cd.add_series(k, v)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(LX), E(LY), E(LW), E(LH), cd).chart
chart_base(ch, 9.5, MUT, face=PM, plot_layout=LPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 50, 0
axis_style(ch.category_axis, MUT, 9.5, line=BRD, face=PM)
LCOL = {"숏폼": None, "롱폼": MUT, "라이브": V200, "이미지·텍스트": C200}
for sr, k in zip(ch.plots[0].series, FMT):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    if LCOL[k] is None:
        chart_ln_grad(sr.format, 3.5)
    else:
        sr.format.line.width = Pt(1.75)
        sr.format.line.color.rgb = rgb(LCOL[k])
chart_fonts(ch, ea=FACE["med"][0], latin=FACE[PM][0])
PX, PY, PW, PH = LX + LPL[0] * LW, LY + LPL[1] * LH, LPL[2] * LW, LPL[3] * LH


def lx(i):
    return PX + PW * (i + 0.5) / 6


def ly(v):
    return PY + PH * (1 - v / 50)


for v in (0, 25, 50):
    if v:
        line(s, PX, ly(v), PX + PW, ly(v), BRD, 0.5)
    text(s, PX - 0.42, ly(v) - 0.09, 0.36, 0.18, P(f"{v}%" if v else "0", S(PM, 7.5, FNT), a="r"),
         wrap=False, check=False)
ENDL = [("숏폼", 47, VIO, PB), ("롱폼", 28, INK, PS), ("라이브", 15, MUT, PS), ("이미지·텍스트", 10, MUT, PS)]
for nm, v, col, f in ENDL:
    text(s, lx(5) + 0.14, ly(v) - 0.11, 1.4, 0.22, P([(nm + "  ", S("semi", 10, col)), (f"{v}%", S(f, 11, col))]),
         wrap=False, check=False)
    dot = box(s, lx(5) - 0.05, ly(v) - 0.05, 0.1, 0.1, fill=LCOL[nm] or COR, shape="oval")
x3, y3 = lx(3), ly(35)
line(s, x3, y3 - 0.12, x3, 2.26, MUT, 0.75, dash="dash")
d = box(s, x3 - 0.09, y3 - 0.09, 0.18, 0.18, shape="oval", line=WHT, lw=1.5)
set_fill(d, grad=GRAD, angle=45)
cap(s, x3 - 1.05, 1.96, 2.1, 0.3, fill=WHT, line=VIO, lw=1.0, paras=P("2024 · 숏폼 = 롱폼 35%", S(PB, 9, VIO), a="c"),
    check=False)
RX = 9.55
text(s, RX, 1.95, 3.1, 0.2, P("SHARE SHIFT 2021 → 2026", KS()), wrap=False, check=False)
line(s, RX, 2.25, CR, 2.25, INK, 0.75)
SH = [("숏폼", "12% → 47%", "+35%p", VIO), ("롱폼", "46% → 28%", "−18%p", INK),
      ("라이브", "8% → 15%", "+7%p", INK), ("이미지·텍스트", "34% → 10%", "−24%p", INK)]
for i, (nm, rg, dl_, col) in enumerate(SH):
    y = 2.25 + i * 0.78
    text(s, RX, y + 0.12, 1.7, 0.25, P(nm, S(PB, 11, INK)), wrap=False, check=False)
    text(s, RX, y + 0.42, 1.7, 0.22, P(rg, S(PM, 9, MUT)), wrap=False, check=False)
    text(s, 11.2, y + 0.14, CR - 11.2, 0.45, P(dl_, S(PX8, 18, col, spc=-0.5), a="r"), wrap=False, check=False)
    line(s, RX, y + 0.78, CR, y + 0.78, BRD, 0.75)
text(s, RX, 5.5, CR - RX, 0.9, P("숏폼(+35%p)과 라이브(+7%p)가 늘린 42%p는 이미지·텍스트(−24%p)와 롱폼(−18%p)에서 왔다.",
                                S("reg", 9.5, MUT), ls=1.45))
footnote(s, "크리에이터 광고 집행액의 포맷별 비중, 각 연도 합계 100%. 숏폼 = 60초 미만 영상. 2026년은 잠정.", SRC, w=8.4)

# ═════════════════════════ 10 임팩트 47% ═════════════════════════
s = D.slide(L_FULL, notes=N(L_FULL, "임팩트 원형 — 거대 숫자 1개(340pt, 그라디언트 텍스트)와 9pt 캡션의 극단적 대비. 숫자는 덱의 다른 장에 이미 나온 값만 쓴다. 아래 캡슐 띠는 100% 구성비이며 조각 폭을 비율대로 다시 맞춘다."))
for k, r in enumerate((2.35, 2.75, 3.15, 3.55)):
    rg = box(s, 3.55 - r, 3.25 - r, 2 * r, 2 * r, line=VIO, lw=0.6, shape="oval")
    line_alpha(rg, 0.22 - k * 0.045)
text(s, 7.6, 1.5, 5, 0.2, P("SHORT-FORM SHARE · 2026", KS()), wrap=False, check=False)
tb = text(s, 0.3, 0.55, 6.9, 5.0, P("47", S(PX8, 340, INK, spc=-14), ls=0.8), anchor="b", check=False)
grad_text(tb, angle=45)
text(s, 5.8, 3.35, 1.4, 1.2, P("%", S(PB, 80, INK)), anchor="b", check=False)
text(s, 7.6, 1.85, CR - 7.6, 1.7, P("광고주가 크리에이터에게 쓴 돈의 절반 가까이가 1분이 안 되는 영상으로 갔다",
                                   S(PB, 28, INK, spc=-0.8), ls=1.1))
text(s, 7.6, 3.75, 4.3, 0.6, P("크리에이터 광고 집행액 중 60초 미만 영상 비중, 2026년 잠정. 2021년 12%에서 5년 새 35%p 올랐다.",
                              S("reg", 9, MUT), ls=1.45))
segs = [("숏폼", 47, None), ("롱폼", 28, FNT), ("라이브", 15, V200), ("이미지·텍스트", 10, C200)]
SX, SY, SW, SH_ = ML, 5.95, CW, 0.3
xs = [SX]
for _, v, _ in segs:
    xs.append(xs[-1] + SW * v / 100)
order = [0, 3, 1, 2]
for i in order:
    nm, v, col = segs[i]
    x1, x2 = xs[i], xs[i + 1]
    if i == 0:
        cap(s, x1, SY, x2 - x1 + SH_, SH_, grad=GRAD)
    elif i == 3:
        cap(s, x1 - SH_, SY, x2 - x1 + SH_, SH_, fill=col)
    else:
        box(s, x1, SY, x2 - x1, SH_, fill=col)
for i in (1, 2, 3):
    line(s, xs[i], SY, xs[i], SY + SH_, WHT, 2.0)
for i, (nm, v, col) in enumerate(segs):
    text(s, xs[i] + 0.02, SY - 0.3, 2.4, 0.22, P([(nm + "  ", S("semi", 9, INK)), (f"{v}%", S(PB, 9.5, VIO if i == 0 else INK))]),
         wrap=False, check=False)
footnote(s, "60초 미만 영상 = 숏폼. 비중은 크리에이터 광고 집행액 기준, 2026년 1~10월 집계 + 11~12월 추정.", SRC, w=CW)

# ═════════════════════════ 11 트렌드 레이더 ═════════════════════════
s = body("2027 트렌드 12개 중 숏폼 쇼핑·AI 자동 더빙·숏폼 시리즈물은 이미 주류 궤도에 올랐다", ch=2,
         notes="트렌드 레이더(동심원) 원형. 그라디언트 중심 = 주류(도입 20% 이상), 틴트 링 = 부상(5~20%), 옅은 링 = 태동(5% 미만). 4사분면은 영역, 점 위치는 영역 안 각도로만 의미가 있다. 항목은 12개 이하로 유지한다.")
cxr, cyr = 3.75, 4.17
R1, R2, R3 = 1.08, 1.72, 2.28
box(s, cxr - R3, cyr - R3, 2 * R3, 2 * R3, fill=V50, shape="oval")
box(s, cxr - R2, cyr - R2, 2 * R2, 2 * R2, fill=TV, shape="oval")
o1 = box(s, cxr - R1, cyr - R1, 2 * R1, 2 * R1, shape="oval")
set_fill(o1, grad=GRAD, angle=45)
glow(s, cxr - R1, cyr - R1 - 0.2, 1.5, 1.5, 0.25)
line(s, cxr - R3, cyr, cxr + R3, cyr, WHT, 1.5)
line(s, cxr, cyr - R3, cxr, cyr + R3, WHT, 1.5)
SEC = [("FORMAT", "포맷", cxr + 1.75, 1.9, "l"), ("COMMERCE", "커머스", cxr + 1.75, 6.05, "l"),
       ("TECH", "기술", cxr - 1.75 - 1.6, 6.05, "r"), ("MONETIZE", "수익화", cxr - 1.75 - 1.6, 1.9, "r")]
for en, ko, x, y, a in SEC:
    text(s, x, y, 1.6, 0.36, [P(en, S(PB, 7.5, VIO, spc=1.6), a=a), P(ko, S(PB, 10.5, INK), a=a)], check=False)
RAD = {"M": 0.55, "R": (R1 + R2) / 2, "E": (R2 + R3) / 2}
ITEMS = [(270, 45, "M", "숏폼 시리즈물"), (270, 28, "R", "세로형 숏드라마"), (270, 64, "E", "팟캐스트 클립"),
         (0, 45, "M", "숏폼 쇼핑"), (0, 20, "R", "라이브 공동구매"), (0, 66, "R", "크리에이터 PB"),
         (90, 45, "M", "AI 자동 더빙"), (90, 26, "E", "가상 크리에이터"), (90, 66, "E", "성과 정산 API"),
         (180, 26, "R", "팬 멤버십 등급제"), (180, 72, "R", "유료 커뮤니티"), (180, 47, "E", "저작권 수익 분배")]
for a0, off, ring, nm in ITEMS:
    ang = math.radians(a0 + off)
    r = RAD[ring]
    px, py = cxr + r * math.cos(ang), cyr + r * math.sin(ang)
    if ring == "M":
        box(s, px - 0.07, py - 0.07, 0.14, 0.14, fill=WHT, shape="oval")
        right = math.cos(ang) > 0
        ly_ = py + 0.1 if math.sin(ang) < 0 else py - 0.29
        if right:
            text(s, cxr + 0.06, ly_, 0.9, 0.19, P(nm, S("semi", 8, WHT)), wrap=False, check=False)
        else:
            text(s, cxr - 0.96, ly_, 0.9, 0.19, P(nm, S("semi", 8, WHT), a="r"), wrap=False, check=False)
    else:
        dd = 0.16 if ring == "R" else 0.12
        dt = box(s, px - dd / 2, py - dd / 2, dd, dd, shape="oval", line=WHT, lw=1.0)
        set_fill(dt, grad=GRAD, angle=45)
        if math.cos(ang) >= 0:
            text(s, px + 0.12, py - 0.1, 1.5, 0.2, P(nm, S("med", 8.5, INK)), wrap=False, check=False)
        else:
            text(s, px - 1.62, py - 0.1, 1.5, 0.2, P(nm, S("med", 8.5, INK), a="r"), wrap=False, check=False)
RX = 7.75
text(s, RX, 1.95, 4.8, 0.2, P("MAINSTREAM ORBIT", KS()), wrap=False, check=False)
text(s, RX, 2.2, 4.8, 0.25, P("광고 캠페인 도입률 20%를 넘긴 세 가지", S("reg", 10, MUT)), wrap=False, check=False)
line(s, RX, 2.55, CR, 2.55, INK, 0.75)
MAIN = [("38", "숏폼 쇼핑", "영상 안에서 바로 결제한다. 라이브가 없어도 커머스 전환이 일어난다."),
        ("24", "AI 자동 더빙", "한 편을 5개 언어로 낸다. 제작비는 그대로, 해외 조회가 붙는다."),
        ("21", "숏폼 시리즈물", "3~5편 연작 구조. 단편보다 완주율이 높아 광고 슬롯이 늘어난다.")]
for i, (pct, nm, ds) in enumerate(MAIN):
    y = 2.55 + i * 0.95
    text(s, RX, y + 0.1, 1.5, 0.6, P([(pct, S(PX8, 30, INK, spc=-1)), ("%", S(PB, 13, INK))]), check=False)
    text(s, 9.45, y + 0.12, CR - 9.45, 0.3, P(nm, S(PB, 13, INK)))
    text(s, 9.45, y + 0.44, CR - 9.45, 0.48, P(ds, S("reg", 9, MUT), ls=1.35))
    line(s, RX, y + 0.95, CR, y + 0.95, BRD, 0.75)
for i, (lab, kind) in enumerate((("주류 · 광고 캠페인 도입률 20% 이상", "g"), ("부상 · 5~20%", TV), ("태동 · 5% 미만", V50))):
    y = 5.6 + i * 0.25
    if kind == "g":
        cap(s, RX, y + 0.04, 0.3, 0.13, grad=GRAD)
    else:
        cap(s, RX, y + 0.04, 0.3, 0.13, fill=kind, line=V200 if kind == V50 else None, lw=0.5)
    text(s, RX + 0.42, y, 4.0, 0.2, P(lab, S("reg", 8.5, INK)), wrap=False, check=False)
footnote(s, "도입률 = 2026년 광고 캠페인 3,860건 중 해당 방식을 쓴 비율. 사분면 안 위치는 영역 구분만 뜻한다.", SRC, w=6.5)

divider(3, "광고 효율", "참여 1건당 비용은 나노 크리에이터가 메가의 1/29. 예산은 미드 티어에 가장 많이 몰린다.",
        [("13", "티어별 단가와 참여율"), ("14", "티어 벤치마크 표"), ("15", "구매 전환 퍼널")])

# ═════════════════════════ 13 버블 ═════════════════════════
TIER = [("나노", "1만 미만", 4200, 6.8, 9, 62, "+38%"), ("마이크로", "1만–10만", 6500, 4.9, 27, 133, "+29%"),
        ("미드", "10만–50만", 9800, 3.1, 31, 316, "+17%"), ("매크로", "50만–100만", 14600, 2.0, 18, 730, "+6%"),
        ("메가", "100만 이상", 21300, 1.2, 15, 1775, "−4%")]
s = body("팔로워가 많을수록 단가는 오르고 참여율은 떨어진다 — 참여 1건당 비용 차이는 28.7배", ch=3,
         notes="버블 산점도 원형(네이티브 버블 차트). x = CPM, y = 참여율, 크기 = 집행 비중. 효율 구역은 차트 뒤 틴트 도형이며 축 범위(0~24, 0~8)를 바꾸면 함께 옮긴다. 오른쪽 수식은 표(14쪽)와 같은 값을 써야 한다.")
QX, QY, QW, QH = ML, 1.85, 8.3, 4.65
QPL = (0.08, 0.04, 0.88, 0.84)
PX, PY, PW, PH = QX + QPL[0] * QW, QY + QPL[1] * QH, QPL[2] * QW, QPL[3] * QH


def bx(v):
    return PX + PW * v / 24


def by(v):
    return PY + PH * (1 - v / 8)


zone = box(s, bx(0), by(8), bx(8) - bx(0), by(4) - by(8), shape="round", adj=[0.06])
set_fill(zone, V50)
text(s, bx(0) + 0.12, by(8) + 0.1, 2.3, 0.18, P("EFFICIENT ZONE · CPM 8천 원 미만, 참여율 4% 이상", S(PB, 6.5, VIO, spc=0.8)),
     wrap=False, check=False)
pts = [(bx(t[2] / 1000), by(t[3])) for t in TIER]
poly(s, pts, line=V200, lw=1.25, closed=False)
cd = BubbleChartData()
bs = cd.add_series("티어")
for t in TIER:
    bs.add_data_point(t[2] / 1000, t[3], t[4])
ch = s.shapes.add_chart(XL_CHART_TYPE.BUBBLE, E(QX), E(QY), E(QW), E(QH), cd).chart
chart_base(ch, 9, MUT, face=PM, plot_layout=QPL)
xa, ya = ch.category_axis, ch.value_axis
for ax, mx, mu, nf in ((xa, 24, 4, "0"), (ya, 8, 2, '0"%"')):
    axis_style(ax, MUT, 9, line=BRD, face=PM)
    ax.minimum_scale, ax.maximum_scale, ax.major_unit = 0, mx, mu
    ax.tick_labels.number_format, ax.tick_labels.number_format_is_linked = nf, False
bpl = ch.plots[0]
bpl.bubble_scale = 70
bser = bpl.series[0]
for i in range(5):
    if i == 0:
        chart_grad(bser.points[i].format, GRAD, 45)
    else:
        fill_of(bser.points[i].format, V200, line=WHT, lw=1.0)
chart_fonts(ch, ea=FACE["med"][0], latin=FACE[PM][0])
rmax = 0.25 * min(PW, PH) * 0.70 / 2 * 1.13
for i, t in enumerate(TIER):
    r = rmax * math.sqrt(t[4] / 31)
    px, py = pts[i]
    if i == 3:
        text(s, px - 0.5, py + r + 0.04, 1.6, 0.42, [P(t[0], S(PB, 10, INK)),
                                                    P(f"CPE {t[5]:,}원", S(PS, 8.5, MUT))], check=False)
    elif i == 4:
        text(s, px - 1.4, py - r - 0.5, 1.4 + r, 0.42, [P(t[0], S(PB, 10, INK), a="r"),
                                                       P(f"CPE {t[5]:,}원", S(PS, 8.5, MUT), a="r")], check=False)
    else:
        text(s, px + r + 0.1, py - 0.2, 1.3, 0.42, [P(t[0], S(PB, 10, VIO if i == 0 else INK)),
                                                     P(f"CPE {t[5]:,}원", S(PS, 8.5, MUT))], check=False)
text(s, PX + PW - 1.6, PY + PH + 0.3, 1.6, 0.18, P("CPM, 천 원 →", S(PS, 8, MUT), a="r"), wrap=False, check=False)
text(s, PX - 0.55, PY - 0.24, 1.6, 0.18, P("↑ 참여율", S(PS, 8, MUT)), wrap=False, check=False)
RX = 9.4
text(s, RX, 1.95, 3.2, 0.2, P("NANO vs MEGA", KS()), wrap=False, check=False)
tb = text(s, RX - 0.05, 2.15, CR - RX, 1.0, P([("28.7", S(PX8, 60, INK, spc=-2)), ("×", S(PB, 28, INK))]), check=False)
grad_text(tb, [0])
text(s, RX, 3.15, CR - RX, 0.45, P("메가 대비 나노 크리에이터의 참여 1건당 비용 효율", S("semi", 10.5, INK), ls=1.3))
line(s, RX, 3.72, CR, 3.72, INK, 0.75)
text(s, RX, 3.84, CR - RX, 0.2, P("CPE = CPM ÷ (1,000 × 참여율)", S(PB, 9, VIO)), wrap=False, check=False)
for i, (a, b) in enumerate((("나노", "4,200 ÷ 68 = 62원"), ("메가", "21,300 ÷ 12 = 1,775원"))):
    y = 4.18 + i * 0.36
    text(s, RX, y, 0.8, 0.22, P(a, S(PB, 10, INK)), wrap=False, check=False)
    text(s, RX + 0.8, y, CR - RX - 0.8, 0.22, P(b, S(PM, 10, INK), a="r"), wrap=False, check=False)
    line(s, RX, y + 0.3, CR, y + 0.3, BRD, 0.5)
text(s, RX, 5.0, CR - RX, 0.9, P("CPM은 5.1배 비싸고 참여율은 1/5.7. 두 효과가 곱해져 28.7배가 된다.",
                                S("reg", 9.5, MUT), ls=1.45))
footnote(s, "CPM = 노출 1,000회당 비용(원). 참여 = 좋아요·댓글·공유·저장. 버블 크기 = 2026년 브랜드 협업 집행액 비중.",
         "티노바 캠페인 벤치마크 3,860건(가상), 2026.1~10", w=8.3)

# ═════════════════════════ 14 벤치마크 표 ═════════════════════════
s = body("예산은 미드 티어에 31%로 가장 많이 몰리고, 효율은 나노·마이크로가 앞선다", ch=3,
         notes="네이티브 표 원형. 강조 행 1개는 옅은 바이올렛 음영, 집행 비중 열은 셀 위 캡슐 막대(최댓값 = 트랙 전체 길이)이며 값이 바뀌면 막대 길이를 비례로 다시 맞춘다. 합계 행은 잉크 룰 아래에 둔다.")
CWS = [1.3, 1.5, 1.3, 1.15, 1.6, 3.6, 1.483]
RHS = [0.44] + [0.56] * 5 + [0.5]
tb = Table(s, ML, 1.95, CWS, RHS)
HD = ["티어", "팔로워", "CPM (원)", "참여율", "참여 1건당 비용", "집행 비중", "전년 대비 집행액"]
for c, h in enumerate(HD):
    tb.cell(0, c, P(h, T_LAB, a="l" if c < 2 or c == 5 else "r"), anchor="b", mb=0.06)
    tb.border(0, c, "B", INK, 1.0)
for r, t in enumerate(TIER, start=1):
    nano = r == 1
    vals = [t[0], t[1], f"{t[2]:,}", f"{t[3]}%", f"{t[5]:,}원", f"{t[4]}%", t[6]]
    for c, v in enumerate(vals):
        if c == 0:
            st = S(PB, 12, VIO if nano else INK)
        elif c == 4:
            st = S(PB, 12, VIO if nano else INK)
        elif c == 1:
            st = S("reg", 10, MUT)
        else:
            st = S(PS if c != 5 else PB, 11, INK)
        tb.cell(r, c, P(v, st, a="l" if c < 2 else "r"))
        tb.border(r, c, "B", BRD, 0.75)
        if nano:
            tb.fill(r, c, V50)
TOT = ["전체", "12,400명", "10,994", "3.4%", "320원", "100%", "+15.5%"]
for c, v in enumerate(TOT):
    tb.cell(6, c, P(v, S(PB if c in (0, 4) else PS, 11, INK), a="l" if c < 2 else "r"))
    tb.border(6, c, "T", INK, 1.0)
tb.finalize()
for r, t in enumerate(TIER, start=1):
    x, y, w, h = tb.cell_xy(r, 5)
    cap(s, x + 0.1, y + h / 2 - 0.06, 2.6, 0.12, fill=V50 if r == 1 else WHT, line=BRD, lw=0.5)
    if t[4] == 31:
        cap(s, x + 0.1, y + h / 2 - 0.06, 2.6, 0.12, grad=GRAD)
    else:
        cap(s, x + 0.1, y + h / 2 - 0.06, 2.6 * t[4] / 31, 0.12, fill=V200)
x, y, w, h = tb.cell_xy(1, 4)
cap(s, x + 0.12, y + h / 2 - 0.12, 0.62, 0.24, grad=GRAD, paras=P("최저", S(PB, 8, WHT), a="c"), check=False)
FX = ML
text(s, FX, 5.98, 1.6, 0.25, P("나노 → 메가", S(PB, 10, INK)), wrap=False, check=False)
for i, (lab, val) in enumerate((("CPM", "×5.1"), ("참여율", "÷5.7"), ("참여 1건당 비용", "×28.7"))):
    x0 = 2.1 + i * 2.55
    w0 = 2.25
    if i == 2:
        cap(s, x0, 5.94, w0, 0.34, grad=GRAD, paras=P([(lab + "  ", S("semi", 9, WHT)), (val, S(PB, 11, WHT))], a="c"),
            check=False)
    else:
        cap(s, x0, 5.94, w0, 0.34, fill=WHT, line=V200, lw=1.0,
            paras=P([(lab + "  ", S("semi", 9, INK)), (val, S(PB, 11, INK))], a="c"), check=False)
    if i < 2:
        text(s, x0 + w0 + 0.05, 5.98, 0.2, 0.25, P("·", S(PB, 12, FNT), a="c"), wrap=False, check=False)
footnote(s, "CPM·참여율·CPE 합계 행은 집행액 가중 평균(CPE = 10,994 ÷ 34.4). 전년 대비는 브랜드 협업 집행액 기준, 2026년 잠정.",
         "티노바 캠페인 벤치마크 3,860건(가상), 2026.1~10", w=CW)

# ═════════════════════════ 15 퍼널 ═════════════════════════
s = body("1,000만 노출이 7,680건 구매로 끝난다 — 가장 큰 이탈은 첫 단계, 노출에서 참여로 넘어갈 때다", ch=3,
         notes="퍼널 원형(색면 장). 단계는 4~5개, 사다리꼴 전체가 위 바이올렛 → 아래 코랄로 이어지는 하나의 그라디언트다. 오른쪽 전환율 행은 단계 경계 높이에 맞추고, 가장 큰 이탈 1곳만 그라디언트 캡슐로 칠한다.")
panel = box(s, 0.45, 1.8, 7.3, 4.72, shape="round", adj=[0.05])
set_fill(panel, V50)
FUN = [("노출", "1,000만"), ("참여", "42만"), ("클릭", "9.6만"), ("장바구니", "1.92만"), ("구매", "7,680")]
fcx, fy0, th_, gp = 4.1, 2.02, 0.78, 0.07
total_h = 5 * th_ + 4 * gp
wtop, wbot = 6.4, 1.7


def fw_(y):
    return wtop - (wtop - wbot) * (y - fy0) / total_h


bounds = []
for i, (nm, v) in enumerate(FUN):
    yt = fy0 + i * (th_ + gp)
    yb = yt + th_
    wt, wb = fw_(yt), fw_(yb)
    tr = poly(s, [(fcx - wt / 2, yt), (fcx + wt / 2, yt), (fcx + wb / 2, yb), (fcx - wb / 2, yb)])
    set_fill(tr, grad=[(0, lerp((yt - fy0) / total_h)), (1, lerp((yb - fy0) / total_h))], angle=90)
    text(s, fcx - 1.4, yt + th_ / 2 - 0.16, 2.8, 0.32, P([(nm + "   ", S("semi", 11, WHT)), (v, S(PB, 16, WHT))], a="c"),
         wrap=False, check=False)
    bounds.append((yb + gp / 2, fcx + (wb + fw_(yb + gp)) / 4))
CONV = [("4.2%", "노출 → 참여", "95.8%가 스크롤로 지나간다. 첫 1.5초 훅이 승부를 가른다."),
        ("22.9%", "참여 → 클릭", "참여한 사람의 22.9%가 상품 링크를 누른다."),
        ("20.0%", "클릭 → 장바구니", "상세 페이지에 온 5명 중 1명이 담는다."),
        ("40.0%", "장바구니 → 구매", "담은 사람의 40%가 결제한다. 쿠폰 만료 알림이 가장 잘 먹혔다.")]
for i, (pct, hd, ds) in enumerate(CONV):
    yb, xe = bounds[i]
    line(s, xe + 0.08, yb, 8.0, yb, V200 if i else VIO, 0.75, dash="dash")
    if i == 0:
        cap(s, 8.05, yb - 0.16, 0.9, 0.32, grad=GRAD, paras=P(pct, S(PB, 11, WHT), a="c"), check=False)
    else:
        cap(s, 8.05, yb - 0.16, 0.9, 0.32, fill=WHT, line=VIO, lw=1.0, paras=P(pct, S(PB, 11, VIO), a="c"), check=False)
    text(s, 9.1, yb - 0.24, CR - 9.1, 0.26, P(hd, S(PB, 11.5, INK)), wrap=False, check=False)
    text(s, 9.1, yb + 0.03, CR - 9.1, 0.25, P(ds, S("reg", 9, MUT)), wrap=False, check=False)
line(s, 8.05, 5.82, CR, 5.82, INK, 0.75)
text(s, 8.05, 5.9, CR - 8.05, 0.5, P([("전체 전환율  ", S("semi", 10, INK)), ("0.077%", S(PX8, 20, VIO, spc=-0.5)),
                                     ("   = 7,680 ÷ 10,000,000", S(PM, 9, MUT))]), wrap=False, check=False)
footnote(s, "2026년 커머스 연동 캠페인 412건의 노출 1,000만 회 기준 환산. 단계별 비율은 바로 앞 단계 대비.",
         "티노바 커머스 트래킹(가상), 2026.1~10", w=7.0)

divider(4, "2027 전망", "2030년 17.3조 원. 늘어날 7.5조 원 중 43%를 커머스가 만든다.",
        [("17", "2030 성장 브리지"), ("18", "캠페인 운영 사이클"), ("19", "2027 캘린더")], left_capsule=True)

# ═════════════════════════ 17 워터폴 ═════════════════════════
s = body("2030년까지 늘어날 7.5조 원 중 3.2조 원(43%)을 커머스가 만든다", ch=4,
         notes="브리지(워터폴) 원형 — 투명 기준 계열 + 합계 계열 + 증감 계열의 누적 막대. 값 라벨과 점선 커넥터는 bar_geom 좌표로 얹은 도형이므로 값이 바뀌면 함께 옮긴다. 시작 합계 + 증감 합 = 끝 합계를 반드시 맞춘다.")
WX, WY, WW, WH = ML, 1.85, 7.9, 4.6
WPL = (0.0, 0.12, 1.0, 0.76)
WCAT = ["2026", "브랜드 협업", "커머스", "팬 결제", "2030E"]
BASE = [0, 9.8, 12.7, 15.9, 0]
TOTV = [9.8, None, None, None, 17.3]
INCV = [None, 2.9, 3.2, 1.4, None]
cd = CategoryChartData()
cd.categories = WCAT
cd.add_series("기준(투명)", BASE)
cd.add_series("합계", TOTV)
cd.add_series("증감", INCV)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(WX), E(WY), E(WW), E(WH), cd).chart
chart_base(ch, 10, INK, face="med", plot_layout=WPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 20, 0
axis_style(ch.category_axis, INK, 10, line=BRD, face="med")
pl = ch.plots[0]
pl.gap_width, pl.overlap = 55, 100
s0, s1, s2 = pl.series
fill_of(s0.format, None)
fill_of(s1.points[0].format, TV)
fill_of(s1.points[4].format, TC)
fill_of(s2.points[1].format, V200)
chart_grad(s2.points[2].format, GRAD, 90)
fill_of(s2.points[3].format, V200)
chart_fonts(ch, ea=FACE["med"][0], latin=FACE["med"][0])
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(WX, WY, WW, WH, WPL, 5, 55, 20)
tops = [9.8, 12.7, 15.9, 17.3, 17.3]
labs = ["9.8", "+2.9", "+3.2", "+1.4", "17.3"]
for i in range(5):
    text(s, cc(i) - 0.6, vy(tops[i]) - 0.32, 1.2, 0.26, P(labs[i], S(PB if i in (0, 4) else PS, 13 if i in (0, 4) else 12,
                                                                    VIO if i == 2 else INK), a="c"), wrap=False, check=False)
for i, lv in enumerate((9.8, 12.7, 15.9, 17.3)):
    line(s, cc(i) + bw / 2, vy(lv), cc(i + 1) - bw / 2, vy(lv), FNT, 0.75, dash="dash")
by_ = vy(17.3) - 0.55
bracket(s, cc(1), cc(3), by_, "+7.5조 · 4년", True)
RX = 9.1
text(s, RX, 1.95, CR - RX, 0.2, P("COMMERCE SHARE OF GROWTH", KS()), wrap=False, check=False)
tb = text(s, RX - 0.05, 2.12, CR - RX, 1.0, P([("43", S(PX8, 60, INK, spc=-2)), ("%", S(PB, 26, INK))]), check=False)
grad_text(tb, [0])
text(s, RX, 3.1, CR - RX, 0.25, P("늘어날 7.5조 원 중 커머스 몫 (3.2 ÷ 7.5)", S("semi", 10, INK)), wrap=False, check=False)
tw = [1.05, 1.2, 0.7, 0.583]
t2 = Table(s, RX, 3.6, tw, [0.34, 0.42, 0.42, 0.42, 0.42])
for c, h in enumerate(["구분", "2026 → 2030E", "CAGR", "2030 비중"]):
    t2.cell(0, c, P(h, S(PS, 7, MUT, spc=0.6), a="l" if c == 0 else "r"), anchor="b", mb=0.05, ml=0.02, mr=0.02)
    t2.border(0, c, "B", INK, 1.0)
ROWS = [("브랜드 협업", "5.1 → 8.0", "11.9%", "46%"), ("커머스", "3.0 → 6.2", "19.9%", "36%"),
        ("팬 결제", "1.7 → 3.1", "16.2%", "18%"), ("전체", "9.8 → 17.3", "15.3%", "100%")]
for r, row in enumerate(ROWS, start=1):
    for c, v in enumerate(row):
        com = r == 2
        st = S(PB if (c == 0 or (com and c == 2) or r == 4) else PM, 10 if c else 10.5,
               VIO if com and c == 2 else INK)
        t2.cell(r, c, P(v, st, a="l" if c == 0 else "r"), ml=0.02, mr=0.02)
        t2.border(r, c, "B", BRD, 0.75)
        if r == 4:
            t2.border(r, c, "T", INK, 1.0)
t2.finalize()
footnote(s, "단위 조 원. 9.8 + 2.9 + 3.2 + 1.4 = 17.3. CAGR = (2030E ÷ 2026)^(1/4) − 1. 2030E는 티어·포맷별 회귀 전망의 합.", SRC, w=8.0)

# ═════════════════════════ 18 사이클 ═════════════════════════
s = body("크리에이터 캠페인은 발굴부터 재투자까지 6주 한 바퀴로 돈다", ch=4,
         notes="사이클 원형(색면 장). 링 조각의 각도는 단계 기간에 비례(합계 360° = 6주)하고, 색은 그라디언트를 시계 방향으로 이어 칠한다. 오른쪽 행의 주차 막대는 같은 기간을 6주 눈금 위에 다시 보여 준다. 단계는 4~6개.")
panel = box(s, 0.45, 1.8, 5.95, 4.72, shape="round", adj=[0.05])
set_fill(panel, V50)
STG = [("발굴", 1.0, "티어·카테고리별 후보 60명을 CPE 기준으로 12명까지 추린다."),
       ("브리프·계약", 0.5, "목표 지표와 성과 연동 정산(30%)을 계약서에 넣는다."),
       ("제작", 2.0, "숏폼 3편 + 라이브 1회 묶음. 첫 1.5초 훅은 2안으로 테스트한다."),
       ("집행", 1.5, "노출 1,000만 회를 10일에 나눠 쓰고, 매일 CPE를 본다."),
       ("측정·재투자", 1.0, "참여율 3.4%·CPE 320원을 넘긴 크리에이터에게 다음 예산의 60%를 몰아준다.")]
ccx, ccy, RR, TH = 3.42, 4.16, 2.0, 0.38
acc = 0.0
for i, (nm, wk, ds) in enumerate(STG):
    a0 = 270 + acc / 6 * 360
    a1 = 270 + (acc + wk) / 6 * 360
    sh = s.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, E(ccx - RR), E(ccy - RR), E(2 * RR), E(2 * RR))
    _strip_style(sh)
    sh.line.fill.background()
    sh.adjustments[0] = ((a0 + 1.6) % 360) * 0.6
    sh.adjustments[1] = ((a1 - 1.6) % 360) * 0.6
    sh.adjustments[2] = TH / (2 * RR)
    set_fill(sh, grad=[(0, lerp(acc / 6)), (1, lerp((acc + wk) / 6))], angle=((a0 + a1) / 2 + 90) % 360)
    am = math.radians((a0 + a1) / 2)
    rm = RR - TH / 2
    text(s, ccx + rm * math.cos(am) - 0.25, ccy + rm * math.sin(am) - 0.1, 0.5, 0.2, P(f"0{i+1}", S(PB, 8.5, WHT), a="c"),
         wrap=False, check=False)
    ro = RR + 0.24
    text(s, ccx + ro * math.cos(am) - 0.35, ccy + ro * math.sin(am) - 0.1, 0.7, 0.2,
         P(f"{wk:g}주", S(PS, 8.5, MUT), a="c"), wrap=False, check=False)
    acc += wk
tb = text(s, ccx - 1.2, ccy - 0.75, 2.4, 1.1, P([("6", S(PX8, 80, INK, spc=-2)), ("주", S(PB, 22, INK))], a="c"),
          anchor="b", check=False)
grad_text(tb, [0])
text(s, ccx - 1.2, ccy + 0.38, 2.4, 0.2, P("ONE CYCLE", S(PB, 7.5, MUT, spc=2), a="c"), wrap=False, check=False)
text(s, ccx - 1.2, ccy + 0.58, 2.4, 0.2, P("캠페인 1회전", S("reg", 8.5, MUT), a="c"), wrap=False, check=False)
RX, TX0, TW = 6.75, 10.35, CR - 10.35
for k in range(7):
    xk = TX0 + TW * k / 6
    if k < 6:
        text(s, xk, 1.92, TW / 6, 0.18, P(f"W{k+1}", S(PS, 7.5, FNT, spc=0.6), a="c"), wrap=False, check=False)
line(s, RX, 2.18, CR, 2.18, INK, 0.75)
acc = 0.0
for i, (nm, wk, ds) in enumerate(STG):
    y = 2.18 + i * 0.84
    text(s, RX, y + 0.16, 0.4, 0.2, P(f"0{i+1}", S(PB, 9, VIO)), wrap=False, check=False)
    text(s, RX + 0.42, y + 0.11, 3.1, 0.28, P(nm, S(PB, 13, INK)), wrap=False, check=False)
    text(s, RX + 0.42, y + 0.4, 3.1, 0.44, P(ds, S("reg", 8.5, MUT), ls=1.3))
    cap(s, TX0, y + 0.22, TW, 0.12, fill=WHT, line=BRD, lw=0.5)
    cap(s, TX0 + TW * acc / 6, y + 0.22, TW * wk / 6, 0.12,
        grad=[(0, lerp(acc / 6)), (1, lerp((acc + wk) / 6))])
    acc += wk
    line(s, RX, y + 0.84, CR, y + 0.84, BRD, 0.75)
footnote(s, "기준 지표 참여율 3.4%·CPE 320원은 14쪽 전체 평균값. 사이클 기간은 2026년 반복 집행 캠페인 중앙값.",
         "티노바 캠페인 운영 데이터(가상), 2026", w=5.9)

# ═════════════════════════ 19 타임라인 ═════════════════════════
s = body("2027년 승부처는 두 곳 — 상반기 숏폼 광고 규칙 변화와 연말 커머스 성수기다", ch=4,
         notes="연간 캘린더 원형. 그라디언트 캡슐 트랙 = 12개월, 위는 이벤트(높낮이 교차로 겹침 방지), 아래는 분기 비중과 트렌드 기간 캡슐. 월 위치 x = 트랙 시작 + (월 − 0.5) × 월 폭.")
T0, T1 = 1.95, CR
MW = (T1 - T0) / 12


def mx_(m):
    return T0 + (m - 0.5) * MW


TY = 3.55
EV = [(2, "FEB", "숏폼 광고 표기 가이드라인 시행", 1.98), (4, "APR", "라이브 커머스 정산 D+7로 단축", 2.68),
      (6, "JUN", "상반기 브랜드 예산 재배분", 1.98), (8, "AUG", "하반기 캠페인 입찰", 2.68),
      (10, "OCT", "연말 예산 조기 집행 시작", 1.98), (11, "NOV", "연말 쇼핑 시즌 (11~12월)", 2.68)]
for m, en, ko, y in EV:
    x = mx_(m)
    line(s, x, y + 0.02, x, TY, V200, 0.75)
    w_ = min(1.72, CR - x - 0.06)
    text(s, x + 0.08, y, w_, 0.5, [P(en, S(PB, 8.5, VIO, spc=1.4)), P(ko, S("semi", 9.5, INK), ls=1.15)], check=False)
cap(s, T0, TY, T1 - T0, 0.36, grad=GRAD)
for q in range(1, 4):
    line(s, T0 + q * 3 * MW, TY, T0 + q * 3 * MW, TY + 0.36, WHT, 2.0)
for q in range(4):
    text(s, T0 + q * 3 * MW, TY + 0.08, 3 * MW, 0.2, P(f"Q{q+1}", S(PB, 9, WHT, spc=1.2), a="c"), wrap=False, check=False)
for m, en, ko, y in EV:
    d = box(s, mx_(m) - 0.07, TY + 0.11, 0.14, 0.14, fill=WHT, shape="oval")
for m in range(1, 13):
    text(s, mx_(m) - 0.2, TY + 0.42, 0.4, 0.18, P(str(m), S(PM, 7.5, MUT), a="c"), wrap=False, check=False)
for lab, y in (("EVENTS", 2.0), ("2027", TY + 0.09), ("SPEND", 4.3), ("TRENDS", 4.84)):
    text(s, ML, y, 1.2, 0.2, P(lab, S(PB, 7.5, MUT, spc=1.6)), wrap=False, check=False)
QS = [21, 24, 23, 32]
for q, v in enumerate(QS):
    text(s, T0 + q * 3 * MW, 4.22, 3 * MW, 0.34, P([(f"{v}", S(PX8, 16, VIO if q == 3 else INK)), ("%", S(PB, 9, VIO if q == 3 else INK))],
                                                   a="c"), wrap=False, check=False)
text(s, ML, 4.48, 1.2, 0.2, P("분기별 집행 비중", S("reg", 7.5, MUT)), wrap=False, check=False)
line(s, ML, 4.72, CR, 4.72, BRD, 0.75)
TR = [("숏폼 쇼핑", 1, 12, None, "연중 확산 · 도입률 38%에서 출발"), ("AI 자동 더빙", 3, 8, TV, "해외 조회용 다국어 버전"),
      ("팬 멤버십 개편", 5, 10, TV, "등급제 · 유료 커뮤니티"), ("연말 커머스 집중", 10, 12, TC, "Q4 집행 32%")]
for i, (nm, m0, m1, col, lab) in enumerate(TR):
    y = 4.84 + i * 0.42
    text(s, ML, y + 0.06, 1.25, 0.2, P(nm, S("semi", 9, INK)), wrap=False, check=False)
    x0, x1 = T0 + (m0 - 1) * MW, T0 + m1 * MW
    if col is None:
        cap(s, x0, y, x1 - x0, 0.32, grad=GRAD, paras=P(lab, S("semi", 8.5, WHT)), inset=0.18, check=False)
    else:
        cap(s, x0, y, x1 - x0, 0.32, fill=col, paras=P(lab, S("semi", 8.5, INK)), inset=0.18, check=False)
footnote(s, "분기별 집행 비중은 2026년 브랜드 협업 집행액 실적(Q1 21 + Q2 24 + Q3 23 + Q4 32 = 100%). 이벤트는 가상 일정.", SRC, w=CW)

# ═════════════════════════ 20 마무리 ═════════════════════════
s = D.slide(L_FULL, notes=N(L_FULL, "마무리 원형 — 덱의 핵심 시계열을 캡슐 3개(길이 ∝ 값)로 오른쪽 끝 너머까지 잘라 쌓는다. 가장 큰 캡슐만 그라디언트. 값이 바뀌면 길이 = 값 × (12.5 ÷ 최댓값)으로 다시 맞추고, 왼쪽 문장은 마지막 결론 한 줄로 쓴다."))
XR = 14.1
k_ = 12.5 / 17.3
cap(s, XR - 3.2 * k_, 1.2, 3.2 * k_, 0.8, fill=TC)
text(s, XR - 3.2 * k_ - 2.4, 1.42, 2.25, 0.36, P([("2021  ", S(PB, 9, MUT, spc=1)), ("3.2", S(PX8, 16, INK)),
                                                 ("조 원", S(PB, 9, INK))], a="r"), wrap=False, check=False)
cap(s, XR - 9.8 * k_, 2.15, 9.8 * k_, 1.15, fill=TV)
text(s, XR - 9.8 * k_ + 0.5, 2.37, 4.0, 0.7, P([("2026  ", S(PB, 10, VIO, spc=1)), ("9.8", S(PX8, 34, INK, spc=-1)),
                                                ("조 원", S(PB, 13, INK))]), wrap=False, check=False)
ripple(s, XR - 17.3 * k_, 3.55, 17.3 * k_, 3.0, n=2, step=0.12, a0=0.45)
cap(s, XR - 17.3 * k_, 3.55, 17.3 * k_, 3.0, grad=GRAD, angle=0)
glow(s, 1.8, 3.3, 6.5, 3.0, 0.22)
text(s, 2.55, 3.95, 3, 0.22, P("2030E", S(PB, 11, WHT, spc=2.4)), wrap=False, check=False)
text(s, 2.4, 4.05, 8.0, 2.3, P([("17.3", S(PX8, 128, WHT, spc=-5)), ("조 원", S(PB, 30, WHT))], ls=0.9), anchor="b",
     check=False)
text(s, 8.9, 5.72, 4.0, 0.3, P("+7.5조 원  ·  4년  ·  CAGR 15.3%", S(PS, 10, WHT, spc=0.6)), wrap=False, check=False)
text(s, ML, 0.62, 5, 0.2, P("CLOSING", KS()), wrap=False, check=False)
text(s, ML, 0.9, 6.2, 1.15, P("다음 4년,\n시장은 7.5조 원 더 커진다", S(PX8, 30, INK, spc=-1.0), ls=1.05))
text(s, ML, 2.2, 5.9, 0.95, P("늘어날 몫의 43%는 커머스가 만든다. 1분 안에 보고, 담고, 결제하는 흐름을 설계한 크리에이터와 브랜드가 그 몫을 가져간다.",
                              S("reg", 10.5, MUT), ls=1.5))
text(s, ML, 2.92, 6.1, 0.2, P("insight@tinova.example   ·   데이터 요청 data@tinova.example   ·   REPORT ID TNV-CEO-2027",
                              S(PM, 8, MUT, spc=0.4)), wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────
NAMES = ["cover", "contents", "key-findings", "chapter-01", "hero-column-chart", "donut-breakdown", "chapter-02",
         "ranked-bar", "line-crossover", "big-number", "trend-radar", "chapter-03", "bubble-chart", "benchmark-table",
         "funnel", "chapter-04", "waterfall-bridge", "cycle-gantt", "year-timeline", "closing"]
D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 7, 10, 11, 20], open(os.path.join(HERE, "_preview.json"), "w"))
n = len(D.prs.slides)
if n != len(NAMES):
    print(f"WARN slides {n} != names {len(NAMES)}")
for w in WARN:
    print("WARN", w)
