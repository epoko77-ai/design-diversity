# -*- coding: utf-8 -*-
"""Epoch 프리미엄 키노트 — v5 네이티브 템플릿 빌드.
시나리오: 가상 미디어·출판 그룹 '청람미디어그룹' 창립 30주년 비전 발표(2026.12.04).
시그니처 모티프: 에포크 룰러(시대 눈금자) — 1pt 기준선 + 연 단위 0.5pt 눈금 + 시대 경계 장눈금 + steel 하이라이트 구간.
"""
import os, sys, json, math
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                                   # noqa
from kit import _check_fit, WARN, FACE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION, XL_MARKER_STYLE
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

# ── 팔레트 (원본 tokens.json + 같은 계열 명도 단계) ───────────────────────
BG, PANEL, TXT, MUT, STEEL, DL = "1A1E26", "2C313B", "E6E8EC", "9298A4", "7FA9C9", "4A5160"
S1, S2 = "353B47", "3E4553"            # 슬레이트 명도 단계(원본 퍼널 3단)
FIELD = "313642"                        # 룰드 필드(슬레이트 사이 단계)
STEEL_D, STEEL_L = "5C7F9C", "A9C6DC"   # steel 셰이드/틴트

ND = face("newsreader", 300, ea="notoserifkr")   # 디스플레이 Light
NR = face("newsreader", 400, ea="notoserifkr")
NH = face("newsreader", 500, ea="notoserifkr")   # 헤드라인

W, H = 13.333, 7.5
ML, MR = 0.667, 12.667
CW = MR - ML
CX = W / 2
BASE_K = 0.757       # 정확 행간 박스 top → baseline 비율(Newsreader, 렌더 실측 보정)

D = Deck({"name": "Epoch Premium Keynote",
          "colors": {"dk1": BG, "lt1": TXT, "dk2": PANEL, "lt2": MUT, "accent1": STEEL, "accent2": MUT,
                     "accent3": DL, "accent4": S2, "accent5": STEEL_L, "accent6": STEEL_D,
                     "hlink": STEEL, "folHlink": MUT},
          "major": FACE[NH][0], "minor": "Pretendard"})
L1, L2, L3, L4, L5 = ("E1 표지 · 에포크 룰러", "E2 본문 · 세리프 헤드라인", "E3 간지 · 룰드 패널",
                      "E4 빈 화면 · 딥 슬레이트", "E5 페이퍼 · 반전")
D.keep_layouts({0: L1, 1: L5, 2: L3, 5: L2, 6: L4})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1400")
bg(D.prs.slide_master, BG)
bg(D.layouts[L3], PANEL)
bg(D.layouts[L5], TXT)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


for p in list(D.layouts[L5].placeholders):
    if p.placeholder_format.type not in (PP_PLACEHOLDER.TITLE,):
        p._element.getparent().remove(p._element)

style_placeholder(_ph(D.layouts[L1], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML + 1.5, 5.44, CW - 3, 0.72, 40, NH, TXT, spc=-0.5, ls=1.0, prompt="표지 제목", align="c")
style_placeholder(_ph(D.layouts[L1], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML + 1.5, 6.2, CW - 3, 0.32, 14, "reg", MUT, ls=1.2, prompt="부제 — 행사명과 범위", align="c")
style_placeholder(_ph(D.layouts[L2], PP_PLACEHOLDER.TITLE)[0], ML, 0.84, 11.4, 1.08, 28, NH, TXT,
                  spc=-0.4, ls=1.12, prompt="결론을 한 문장으로 쓴 세리프 헤드라인 (최대 2줄)")
style_placeholder(_ph(D.layouts[L3], PP_PLACEHOLDER.TITLE)[0], ML + 1, 4.52, CW - 2, 0.74, 40, NH, TXT,
                  spc=-0.5, ls=1.0, prompt="섹션 제목", align="c")
style_placeholder(_ph(D.layouts[L3], PP_PLACEHOLDER.BODY)[0], ML + 2, 5.32, CW - 4, 0.62, 14, "reg", MUT,
                  ls=1.35, prompt="섹션의 핵심 결론 1문장", align="c")
style_placeholder(_ph(D.layouts[L5], PP_PLACEHOLDER.TITLE)[0], ML + 0.5, 2.3, CW - 1, 2.6, 40, NR, BG,
                  ls=1.25, anchor="m", prompt="인용문 — 2~3줄", align="c")

sc = D.scratch()
D.move_to_layout(line(sc, ML, 2.0, MR, 2.0, PANEL, 1.0), L2)
D.move_to_layout(text(sc, MR - 4.2, 6.93, 3.7, 0.2, P("CHEONGRAM  ·  THIRTIETH ANNIVERSARY", S("med", 9, MUT, spc=1.4), a="r"),
                      wrap=False, check=False), L2)
for y in [0.375 + 0.25 * k for k in range(28)]:
    D.move_to_layout(line(sc, 0, y, W, y, FIELD, 0.5), L3)
for lname, col in ((L2, TXT), (L3, TXT), (L4, TXT), (L5, BG)):
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.4, 6.91, 0.4, 0.22, S(NR, 12, col)), lname)


# ── 로컬 헬퍼 ─────────────────────────────────────────────────────────
def outline_text(tb, color, w=1.0):
    """로컬 헬퍼(kit 제안): 텍스트 윤곽선만(채움 없음)."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        for sf in rPr.findall(qn("a:solidFill")):
            rPr.remove(sf)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(w * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        rPr.insert(0, ln)
        rPr.insert(1, etree.Element(qn("a:noFill")))


def big(s, x, baseline, w, runs, size, a="c", outline=None, lw=1.0):
    em = size / 72.0
    tb = text(s, x, baseline - BASE_K * em, w, em * 1.02, P(runs, a=a, lsp=size), wrap=False, check=False)
    if outline:
        outline_text(tb, outline, lw)
    return tb


def lab(s, x, y, w, t, c=STEEL, a="l", size=11, spc=1.6):
    return text(s, x, y, w, 0.24, P(t, S("med", size, c, spc=spc), a=a), wrap=False, check=False)


def hdr(s, left, right=None, title=None):
    lab(s, ML, 0.56, 7.5, left)
    if right:
        lab(s, MR - 5.0, 0.56, 5.0, right, MUT, "r", spc=1.2)
    if title:
        st = S(NH, 28, TXT, spc=-0.4)
        fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.12))
        _check_fit(P(title, st, ls=1.12), 11.4, 1.08, label="title")


def src(s, t, c=MUT, w=8.2):
    text(s, ML, 6.84, w, 0.42, P(t, S("reg", 9, c), ls=1.2))


def dot(s, cx, cy, d, fill=None, ln=STEEL, lw=1.0):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=fill or BG, line=ln, lw=lw, shape="oval")


def ruler(s, x0, x1, y, a, b, step=1, majors=(), minor_h=0.07, major_h=0.16, color=MUT, lw=0.75,
          hi=None, future=None, dots=(), now=None, dot_bg=BG, tick_c=None):
    """시그니처 모티프 — 에포크 룰러. 반환: 연도→x 함수."""
    px = (x1 - x0) / float(b - a)
    X = lambda yr: x0 + (yr - a) * px
    if future is not None and a < future < b:
        line(s, x0, y, X(future), y, color, lw)
        line(s, X(future), y, x1, y, color, lw, dash="dash")
    else:
        line(s, x0, y, x1, y, color, lw)
    if hi:
        line(s, X(hi[0]), y, X(hi[1]), y, STEEL, 1.5, dash="dash" if (future is not None and hi[0] >= future) else None)
    for yr in range(a, b + 1, step):
        mj = yr in majors
        c = STEEL if (hi and hi[0] <= yr <= hi[1]) else (tick_c or color)
        line(s, X(yr), y - (major_h if mj else minor_h), X(yr), y, c, 0.75 if mj else 0.5)
    for yr in dots:
        dot(s, X(yr), y, 0.1, fill=dot_bg)
    if now is not None:
        dot(s, X(now), y, 0.13, fill=STEEL)
    return X


def mod_rule_v(s, x, y0, y1, c=PANEL):
    line(s, x, y0, x, y1, c, 1.0)


def fmt(v):
    return f"{v:,}"


# ── 숫자표 (정합성 SSOT) ───────────────────────────────────────────────
YEARS = list(range(1996, 2026))
REV = [12, 21, 44, 52, 48, 63, 81, 112, 148, 186,
       228, 276, 341, 362, 430, 548, 640, 762, 905, 1140,
       1262, 1388, 1502, 1684, 1980, 2214, 2436, 2640, 2872, 3120]
R = dict(zip(YEARS, REV))
assert R[2005] == 186 and R[2015] == 1140 and R[2025] == 3120
INC = [R[2005] - R[1996], R[2015] - R[2005], R[2025] - R[2015]]          # 174, 954, 1980
CAGR = lambda a, b, n: (b / a) ** (1.0 / n) - 1
EP_CAGR = [CAGR(R[1996], R[2005], 9), CAGR(R[2005], R[2015], 10), CAGR(R[2015], R[2025], 10)]
assert INC[1] / INC[0] > 2 and INC[2] / INC[1] > 2
COPIES = [609, 1483, 2108]                 # 만 부, 시대별 판매
assert sum(COPIES) == 4200
DAYS = sum(366 if (y % 4 == 0) else 365 for y in YEARS)
PER_DAY = round(42_000_000 / DAYS)
MIX = {  # 억 원: 종이책, 정기물, 디지털, IP
    "2005": [172, 0, 0, 14], "2015": [720, 240, 120, 60], "2025": [1090, 410, 1180, 440], "2030E": [1150, 450, 2300, 1700]}
assert sum(MIX["2005"]) == 186 and sum(MIX["2015"]) == 1140 and sum(MIX["2025"]) == 3120 and sum(MIX["2030E"]) == 5600
GROW = [b - a for a, b in zip(MIX["2025"], MIX["2030E"])]           # 60, 40, 1120, 1260
GT = sum(GROW)                                                       # 2480
WORKS = [  # 시대, 연도, 제목, 저자, 형식, 누적 만 부, 번역 언어, 2차 매체, IP 매출 2025(억)
    ("I", 1998, "겨울 항구", "서윤재", "장편소설", 312, 14, ["영화", "오디오"], 38),
    ("I", 2003, "작은 별의 지도", "한도이", "그림책", 268, 22, ["애니메이션", "뮤지컬", "오디오", "굿즈"], 72),
    ("II", 2011, "느린 물리학", "강민서", "논픽션", 184, 9, ["강연"], 12),
    ("II", 2014, "백야의 서고", "이온", "장편소설", 226, 17, ["드라마", "웹툰", "오디오"], 64),
    ("III", 2017, "소금의 노래", "차서경", "장편소설", 132, 8, ["오디오"], 8),
    ("III", 2019, "달의 뒤편 편의점", "모래", "웹소설", 410, 11, ["종이책", "웹툰", "드라마", "오디오", "굿즈"], 118),
    ("III", 2021, "숲의 문법", "윤하람", "에세이", 152, 6, ["오디오", "강연"], 21),
]
W_COPIES = sum(w[5] for w in WORKS)          # 1,684
W_SHARE = W_COPIES / 4200 * 100              # 40.1
MAU = [38, 61, 84, 102, 121, 139, 162]       # 만 명 2019–2025
PAPER = [96, 92, 90, 89, 88, 88, 87]
DONUT = [("디지털만", 162 - 31), ("종이·디지털 함께", 31), ("종이만", 87 - 31)]   # 131, 31, 56
ACTIVE = sum(v for _, v in DONUT)            # 218
assert ACTIVE == 218
FUNNEL = [("연간 도달", 1240), ("가입 회원", 412), ("활성 독자", ACTIVE), ("정기구독", 64)]
CHAIN = [("2019", "웹소설 연재", 46, "레이블 '새벽'\n주 3회 · 412화"), ("2020", "종이·전자책", 88, "6권 완간\n누적 410만 부"),
         ("2021", "오디오북", 31, "성우 12인\n드라마 오디오"), ("2022—24", "웹툰·드라마 판권", 126, "웹툰 2022 · 드라마 2024\n공동제작 지분 30%"),
         ("2024", "해외 번역", 29, "11개 언어\n동시 계약")]
CH_T = sum(c[2] for c in CHAIN)              # 320
CH_2ND = sum(c[2] for c in CHAIN[2:])        # 186
assert CH_T == 320
HOURS = [1.6, 0.8, 0.4, 0.2, 0.2, 0.4, 1.4, 3.6, 5.2, 2.6, 2.2, 2.4, 4.6, 3.4, 2.4, 2.4, 2.8, 4.2, 7.6, 18.0, 9.8, 9.4, 8.6, 5.8]
assert abs(sum(HOURS) - 100) < 1e-6
KPI = [("매출 (억 원)", 3120, 5600, 10000), ("활성 독자 (만 명)", 218, 340, 500)]
C35 = CAGR(3120, 10000, 10)
C35R = CAGR(218, 500, 10)

NOTE = {
    L1: "[E1 표지 · 에포크 룰러] 거대 윤곽 숫자(창립 연차)가 시대 눈금자 위에 선다. 눈금 하나가 1년이고 시대 경계 세로선이 숫자를 가른다. 숫자·연도 범위·시대 이름을 바꾸면 눈금 수도 맞춰 다시 그린다.",
}

# ═════════════════════════════ 01 표지 ═════════════════════════════
s = D.slide(L1, notes=NOTE[L1])
lab(s, ML, 0.56, 6, "CHEONGRAM MEDIA GROUP", spc=2.4)
lab(s, MR - 6, 0.56, 6, "THIRTIETH ANNIVERSARY  ·  1996—2026", MUT, "r", spc=1.8)
RY = 5.0
X = ruler(s, ML, MR, RY, 1996, 2026, majors=(1996, 2006, 2016, 2026), minor_h=0.09, major_h=0.2, color=MUT)
for yr in (1996, 2006, 2016, 2026):
    line(s, X(yr), 1.0, X(yr), RY - 0.2, S2, 0.5)
line(s, MR, RY, W, RY, STEEL, 1.0, dash="dash")
big(s, ML, RY, CW, [("30", S(ND, 420, STEEL, spc=-10))], 420, outline=STEEL, lw=1.0)
dot(s, MR, RY, 0.13, fill=STEEL)
for yr, al, dx in ((1996, "l", 0), (2006, "c", -0.5), (2016, "c", -0.5), (2026, "r", -1.0)):
    text(s, X(yr) + dx, RY + 0.08, 1.0, 0.24, P(str(yr), S(NR, 12, MUT), a=al), wrap=False, check=False)
for i, nm in enumerate(("종이의 시대", "확장의 시대", "플랫폼의 시대")):
    xc = X(2001 + 10 * i)
    text(s, xc - 1.4, RY + 0.08, 2.8, 0.24, P([("I" * (i + 1), S(NR, 12, STEEL)), ("   " + nm, S("reg", 11, MUT))], a="c"),
         wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("다음 시대의 책", S(NH, 40, TXT, spc=-0.5), a="c", ls=1.0))
fill_tf(_ph(s, PP_PLACEHOLDER.SUBTITLE)[0].text_frame,
        P("청람미디어그룹 창립 30주년 비전 발표  —  지나온 세 시대와 다음 10년", S("reg", 14, MUT), a="c"))
text(s, ML, 6.88, 5, 0.26, P([("PREPARED BY   ", S("med", 9, STEEL, spc=1.4)), ("전략기획실", S("reg", 11, TXT))]), check=False)
text(s, MR - 6, 6.88, 6, 0.26, P([("DATE   ", S("med", 9, STEEL, spc=1.4)), ("2026. 12. 04", S(NR, 12, TXT)),
                                 ("        VENUE   ", S("med", 9, STEEL, spc=1.4)), ("파주 청람홀", S("reg", 11, TXT))], a="r"), check=False)

# ═════════════════════════════ 02 차례 ═════════════════════════════
s = D.slide(L4, notes="[E4 빈 화면 · 딥 슬레이트 — 차례] 왼쪽은 'Contents' 블록, 오른쪽은 장마다 1.3in 행이다. 행 오른쪽 미니 룰러가 그 장이 다루는 시기를 steel 구간으로 표시한다. 장을 늘리면 행 높이를 1.04in까지 줄이고, 룰러 구간을 장의 기간에 맞춰 다시 지정한다.")
lab(s, ML, 0.56, 6, "CONTENTS")
lab(s, MR - 5, 0.56, 5, "4 CHAPTERS  ·  20 PAGES", MUT, "r", spc=1.2)
text(s, ML, 1.22, 3.7, 1.3, P("차례", S(ND, 80, TXT, spc=-2), lsp=90), check=False)
text(s, ML, 2.62, 3.3, 1.2, P("청람의 서른 해를 세 개의 시대로 나누어 돌아보고, 네 번째 시대의 전략을 제안한다.", S("reg", 14, MUT), ls=1.45))
text(s, ML, 5.78, 3.3, 0.5, P("각 장 오른쪽의 눈금자는 그 장이 다루는 시기다. 눈금 하나가 2년, 긴 눈금이 시대 경계다.", S("reg", 9, MUT), ls=1.3))
Xs = ruler(s, ML, ML + 2.6, 6.55, 1996, 2036, step=2, majors=(1996, 2006, 2016, 2026, 2036), minor_h=0.05, major_h=0.12, color=DL)
mod_rule_v(s, 4.5, 1.3, 6.5)
TOC = [("01", "지나온 서른 해", "세 번의 시대 전환과 30년 매출 곡선", (1996, 2025), (), None, "1996—2025", "03"),
       ("02", "대표 작품", f"누적 4,200만 부 가운데 {fmt(W_COPIES)}만 부를 만든 일곱 편", None, tuple(w[1] for w in WORKS), None, "1998—2021", "08"),
       ("03", "독자", f"활성 독자 {ACTIVE}만 명이 읽는 방식과 시간", (2019, 2025), (), None, "2019—2025", "12"),
       ("04", "다음 시대", "2035년 매출 1조 원으로 가는 세 개의 축", (2026, 2035), (), 2026, "2026—2035", "16")]
for k, (num, tt, ds, hi, dts, fut, rl, pg) in enumerate(TOC):
    y0 = 1.3 + k * 1.3
    line(s, 4.8, y0, MR, y0, PANEL, 1.0)
    text(s, 4.8, y0 + 0.16, 0.95, 0.75, P(num, S(ND, 40, STEEL)), wrap=False, check=False)
    text(s, 5.85, y0 + 0.24, 3.5, 0.5, P(tt, S(NH, 24, TXT, spc=-0.3)))
    text(s, 5.85, y0 + 0.74, 3.5, 0.45, P(ds, S("reg", 12, MUT), ls=1.25))
    ruler(s, 9.55, 11.85, y0 + 0.7, 1996, 2036, step=2, majors=(1996, 2006, 2016, 2026, 2036),
          minor_h=0.05, major_h=0.13, color=DL, hi=hi, future=fut, dots=dts)
    text(s, 9.55, y0 + 0.78, 2.3, 0.22, P(rl, S(NR, 11, MUT), a="c"), wrap=False, check=False)
    text(s, MR - 0.6, y0 + 0.3, 0.6, 0.4, P(pg, S(NR, 17, MUT), a="r"), wrap=False, check=False)
line(s, 4.8, 6.5, MR, 6.5, PANEL, 1.0)


# ═════════════════════════════ 간지 헬퍼 ═════════════════════════════
EPN = ("종이의 시대", "확장의 시대", "플랫폼의 시대", "다음 시대")


def divider_a(num, title, lead, right, hi, dots=(), notes=""):
    s = D.slide(L3, notes=notes)
    lab(s, ML, 0.56, 5, f"CHAPTER {num}")
    lab(s, MR - 6, 0.56, 6, right, MUT, "r", spc=1.2)
    big(s, ML, 4.3, CW, [(num, S(ND, 360, STEEL, spc=-6))], 360, outline=STEEL, lw=1.0)
    fill_tf(s.shapes.title.text_frame, P(title, S(NH, 40, TXT, spc=-0.5), a="c", ls=1.0))
    fill_tf(_ph(s, PP_PLACEHOLDER.BODY)[0].text_frame, P(lead, S("reg", 14, MUT), a="c", ls=1.35))
    X = ruler(s, ML, MR, 6.35, 1996, 2036, majors=(1996, 2006, 2016, 2026, 2036), minor_h=0.07, major_h=0.18,
              color=MUT, hi=hi, future=2026, dots=dots, dot_bg=PANEL)
    for i, nm in enumerate(EPN):
        on = hi and (hi[0] < 2006 + 10 * i and hi[1] >= 1996 + 10 * i)
        text(s, X(2001 + 10 * i) - 1.3, 6.43, 2.6, 0.24,
             P([("I" * (i + 1) if i < 3 else "IV", S(NR, 12, STEEL if on else MUT)), ("   " + nm, S("reg", 11, TXT if on else MUT))], a="c"),
             wrap=False, check=False)
    return s


def divider_b(num, title, lead, right, hi, dots=(), notes=""):
    s = D.slide(L3, notes=notes)
    bg(s, BG)
    lab(s, ML, 0.56, 5, f"CHAPTER {num}")
    lab(s, MR - 6, 0.56, 6, right, MUT, "r", spc=1.2)
    t = s.shapes.title
    t.left, t.top, t.width, t.height = E(ML + 1), E(1.08), E(CW - 2), E(0.74)
    b = _ph(s, PP_PLACEHOLDER.BODY)[0]
    b.left, b.top, b.width, b.height = E(ML + 2), E(1.86), E(CW - 4), E(0.62)
    fill_tf(t.text_frame, P(title, S(NH, 40, TXT, spc=-0.5), a="c", ls=1.0))
    fill_tf(b.text_frame, P(lead, S("reg", 14, MUT), a="c", ls=1.35))
    X = ruler(s, ML, MR, 2.95, 1996, 2036, majors=(1996, 2006, 2016, 2026, 2036), minor_h=0.07, major_h=0.18,
              color=MUT, hi=hi, future=2026, dots=dots)
    for yr, al, dx in ((1996, "l", 0), (2006, "c", -0.5), (2016, "c", -0.5), (2026, "c", -0.5), (2036, "r", -1.0)):
        text(s, X(yr) + dx, 3.02, 1.0, 0.22, P(str(yr), S(NR, 11, MUT), a=al), wrap=False, check=False)
    big(s, ML, 8.65, CW, [(num, S(ND, 560, STEEL, spc=-10))], 560, outline=STEEL, lw=1.0)
    return s


DIV_A_NOTE = "[E3 간지 · 룰드 패널 — 변형 A] 슬레이트 패널 위 룰드 필드(0.25in 괘선)는 레이아웃에 고정돼 있다. 360pt 윤곽 장 번호, 40pt 장 제목, 14pt 결론 1문장, 하단 에포크 룰러 순서다. 룰러 steel 구간을 그 장이 다루는 기간으로 바꾼다."
DIV_B_NOTE = "[E3 간지 · 룰드 패널 — 변형 B] 같은 레이아웃에 슬라이드 배경만 딥 슬레이트로 바꾼 변형이다. 제목이 위로 오고, 560pt 윤곽 장 번호가 아래 가장자리에서 잘린다. 변형 A와 번갈아 써서 간지가 같은 모양으로 반복되지 않게 한다."

# ═════════════════════════════ 03 간지 01 ═════════════════════════════
divider_a("01", "지나온 서른 해", f"세 번의 시대 전환으로 매출은 {R[1996]}억에서 {fmt(R[2025])}억 원이 됐다.",
          "EPOCH I—III  ·  1996—2025", (1996, 2025), notes=DIV_A_NOTE)

# ═════════════════════════════ 04 연대기 타임라인 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 연대기] 시대 폭은 기간에 비례한다(10년 = 4in). 사건은 룰러 위아래로 번갈아 놓고 0.5pt 지시선으로 연도 눈금에 붙인다. 하단 지표 띠의 숫자는 매출 차트·큰 숫자 장과 같은 값이어야 한다.")
hdr(s, "01 — THE THREE EPOCHS", "1996—2025",
    "청람은 서른 해 동안 세 번 업(業)의 정의를 바꿨다 — 종이에서 확장으로, 확장에서 플랫폼으로")
RY = 4.25
X = ruler(s, ML, MR, RY, 1996, 2026, majors=(1996, 2006, 2016, 2026), minor_h=0.07, major_h=0.18, color=MUT)
EPD = [("종이의 시대", "문학 단행본 출판사"), ("확장의 시대", "아동·논픽션·정기물로 확장"), ("플랫폼의 시대", "앱·웹소설·판권 비즈니스")]
for i, (nm, ds) in enumerate(EPD):
    x0 = ML + 4.0 * i
    text(s, x0 + 0.02, 2.16, 0.9, 0.7, P("I" * (i + 1), S(ND, 40, STEEL)), wrap=False, check=False)
    text(s, x0 + 0.95, 2.22, 2.9, 0.34, P(nm, S(NH, 17, TXT)), check=False)
    text(s, x0 + 0.95, 2.54, 2.95, 0.26, P(f"{1996 + 10 * i}—{2005 + 10 * i}  ·  {ds}", S("reg", 11, MUT)))
    if i:
        mod_rule_v(s, x0, 2.2, 2.9)
        mod_rule_v(s, x0, 5.6, 6.6)
EV = [(1996, "u", "파주 지하 작업실,\n직원 4명으로 창업"), (1998, "d", "«겨울 항구»\n첫 100만 부"),
      (2003, "u", "«작은 별의 지도»\n첫 해외 판권 계약"), (2008, "d", "월간 «계절» 창간"),
      (2011, "u", "논픽션 임프린트\n'느린숲' 출범"), (2014, "d", "«백야의 서고» 출간"),
      (2017, "u", "독서 앱 «청람서재» 출시"), (2019, "d", "웹소설 레이블\n'새벽' 출범"),
      (2022, "u", "«백야의 서고»\n드라마 방영"), (2025, "d", "디지털 매출이\n종이책을 처음 앞섬")]
for yr, ud, t in EV:
    x = X(yr)
    cur = yr == 2025
    if ud == "u":
        line(s, x, 3.2, x, RY - 0.08, DL, 0.5)
        text(s, x + 0.08, 3.1, 1.85, 0.95, [P(str(yr), S(NR, 14, STEEL)), P(t, S("reg", 12, TXT), ls=1.2)], anchor="t")
    else:
        line(s, x, RY + 0.08, x, 5.25, DL, 0.5)
        if cur:
            text(s, x - 1.95, 4.42, 1.87, 0.85, [P(str(yr), S(NR, 14, STEEL), a="r"), P(t, S("reg", 12, TXT), a="r", ls=1.2)])
        else:
            text(s, x + 0.08, 4.42, 1.85, 0.85, [P(str(yr), S(NR, 14, STEEL)), P(t, S("reg", 12, TXT), ls=1.2)])
    dot(s, x, RY, 0.12 if cur else 0.1, fill=STEEL if cur else BG)
line(s, ML, 5.5, MR, 5.5, PANEL, 1.0)
STAFF = [62, 310, 740]
for i in range(3):
    x0 = ML + 4.0 * i + (0.2 if i else 0)
    vals = [(fmt(R[2005 + 10 * i]), "억 원 · 기말 매출"), (fmt(COPIES[i]), "만 부 · 판매"), (fmt(STAFF[i]), "명 · 임직원")]
    for j, (v, l) in enumerate(vals):
        xx = x0 + j * 1.27
        text(s, xx, 5.62, 1.25, 0.5, P(v, S(ND, 28, STEEL if (i == 2 and j == 0) else TXT, spc=-0.5)), wrap=False, check=False)
        text(s, xx, 6.12, 1.25, 0.24, P(l, S("reg", 11, MUT)), wrap=False, check=False)
src(s, "주: 매출은 연결 기준 기말 연도 값, 판매 부수는 시대별 합계(종이·전자 합산), 임직원은 기말 정규직. 출처: 청람미디어그룹 연차보고서 1996–2025(가상)")

# ═════════════════════════════ 05 히어로 차트 — 30년 매출 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 히어로 차트] 30개 막대 네이티브 차트(데이터 편집 가능)이고, 시대별로 막대 명도가 한 단계씩 밝아지며 최신 연도 1개만 steel이다. 축 눈금·시대 경계선·값 라벨·주석은 플롯 영역을 고정한 뒤 계산한 오버레이 도형이므로, 데이터를 바꾸면 bar_geom 좌표로 함께 옮긴다.")
hdr(s, "01 — THIRTY YEARS OF REVENUE", "단위: 억 원",
    f"매출은 서른 해 동안 {R[1996]}억에서 {fmt(R[2025])}억 원으로 늘었고, 시대마다 증분은 직전 시대의 두 배를 넘었다")
cx_, cy_, cw_, chh = ML, 2.25, CW, 4.05
PL = (0.0, 0.0, 1.0, 1.0)
VMAX = 3900
cd = CategoryChartData()
cd.categories = [str(y) for y in YEARS]
cd.add_series("매출(억 원)", REV, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 11, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 11, line=MUT, lw=0.75)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
pl = ch.plots[0]
pl.gap_width = 45
pl.vary_by_categories = False
ser = pl.series[0]
fill_of(ser.format, DL)
for i, y in enumerate(YEARS):
    fill_of(ser.points[i].format, STEEL if y == 2025 else (S2 if y < 2006 else (DL if y < 2016 else MUT)))
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(cx_, cy_, cw_, chh, PL, 30, 45, VMAX)
base = PY + PH
for i, y in enumerate(YEARS):
    mj = y in (1996, 2006, 2016)
    line(s, cc(i), base, cc(i), base + (0.12 if mj else 0.06), MUT, 0.75 if mj else 0.5)
    if y in (1996, 2000, 2005, 2010, 2015, 2020, 2025):
        text(s, cc(i) - 0.4, base + 0.12, 0.8, 0.22, P(str(y), S(NR, 12, MUT), a="c"), wrap=False, check=False)
for i in (9, 19):
    xb = (cc(i) + cc(i + 1)) / 2
    line(s, xb, PY, xb, base + 0.2, S2, 0.75)
for k, i0 in enumerate((0, 10, 20)):
    x0 = (cc(i0) - 0.2) + 0.1
    text(s, x0, PY + 0.02, 1.6, 0.5, P([("I" * (k + 1) + "  ", S(ND, 28, STEEL)), (EPN[k], S(NH, 14, TXT))]), wrap=False, check=False)
    text(s, x0, PY + 0.52, 1.55, 0.42, P([("+" + fmt(INC[k]), S(ND, 24, TXT, spc=-0.3)), ("억", S("reg", 11, MUT))]), wrap=False, check=False)
    text(s, x0, PY + 0.94, 1.55, 0.24, P(f"연평균 {EP_CAGR[k] * 100:.1f}%", S("reg", 11, MUT)), wrap=False, check=False)
for i, v in ((0, R[1996]), (9, R[2005]), (19, R[2015])):
    text(s, cc(i) - 0.5, vy(v) - 0.3, 1.0, 0.26, P(fmt(v), S(NR, 14, TXT), a="c"), wrap=False, check=False)
text(s, MR - 2.6, vy(R[2025]) - 0.66, 2.6, 0.62, P([(fmt(R[2025]), S(ND, 40, STEEL, spc=-0.5)), (" 억 원", S("reg", 12, MUT))], a="r"),
     wrap=False, check=False)
for i, yt, t in ((2, 4.5, "«겨울 항구»"), (7, 4.5, "«작은 별의 지도»"), (12, 4.5, "월간 «계절» 창간"), (18, 4.05, "«백야의 서고»"), (21, 3.62, "«청람서재» 출시")):
    top = vy(REV[i]) - 0.06
    line(s, cc(i), yt + 0.46, cc(i), top, DL, 0.5)
    text(s, cc(i) + 0.05, yt, 1.0 if i == 21 else 1.25, 0.46, [P(str(YEARS[i]), S(NR, 11, MUT)), P(t, S("reg", 11, TXT))], check=False)
src(s, f"주: 연결 매출. 시대 증분 = 기말 매출 − 직전 시대 기말(I은 창업 연도 {R[1996]}억 원 기준). 연평균은 기간 복리. 1996–2025 연평균 {CAGR(R[1996], R[2025], 29) * 100:.1f}%. 출처: 청람미디어그룹 연차보고서(가상)")

# ═════════════════════════════ 06 큰 숫자 ═════════════════════════════
s = D.slide(L4, notes="[E4 빈 화면 · 딥 슬레이트 — 큰 숫자] 260pt Newsreader Light 숫자와 40pt 단위를 한 문단에 두어 기준선을 맞춘다. 숫자 옆 9pt 캡션이 기준과 범위를 밝힌다. 하단 시대 띠의 폭은 값에 비례하고 합계가 큰 숫자와 같아야 한다.")
lab(s, ML, 0.56, 6, "01 — BY THE NUMBERS")
lab(s, MR - 5, 0.56, 5, "1996—2025", MUT, "r", spc=1.2)
big(s, ML, 4.12, CW, [("4,200", S(ND, 260, TXT, spc=-6)), (" 만 부", S(NR, 40, MUT))], 260)
text(s, ML, 1.3, CW, 0.24, P("CUMULATIVE COPIES  ·  종이·전자 합산  ·  1996—2025", S("med", 9, STEEL, spc=1.6), a="c"), wrap=False, check=False)
text(s, ML, 4.95, CW, 0.5, P([("서른 해 동안 하루 평균 ", S(NR, 24, TXT)), (fmt(PER_DAY), S(NR, 24, STEEL)), ("부가 독자에게 갔다", S(NR, 24, TXT))], a="c"), check=False)
SX0, SY, gap = ML, 5.78, 0.05
tw = CW - 2 * gap
xx = SX0
for i, v in enumerate(COPIES):
    wv = tw * v / 4200
    box(s, xx, SY, wv, 0.12, fill=(S2, DL, STEEL)[i])
    line(s, xx, SY - 0.1, xx, SY + 0.12, MUT, 0.5)
    text(s, xx, SY + 0.24, max(wv, 1.6), 0.46, P([("I" * (i + 1) + "  ", S(NR, 14, STEEL)), (fmt(v), S(ND, 28, TXT, spc=-0.4)), ("만 부", S("reg", 11, MUT))]),
         wrap=False, check=False)
    text(s, xx, SY + 0.68, max(wv, 1.6), 0.24, P(f"{v / 42:.1f}%  ·  {1996 + 10 * i}—{2005 + 10 * i}", S("reg", 11, MUT)), wrap=False, check=False)
    xx += wv + gap
src(s, f"주: 판매 부수는 반품 차감 후 순판매, 전자책은 1다운로드 = 1부. 일평균 = 4,200만 부 ÷ {fmt(DAYS)}일(1996–2025). 출처: 청람미디어그룹 영업관리 DB(가상)")

# ═════════════════════════════ 07 누적 막대 + 읽기 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 누적 막대 + 판독 패널] 네이티브 누적 막대 4개, 계열 4개. 새 시대의 성장 엔진(IP) 한 계열만 steel이다. 범례 대신 마지막 막대 오른쪽에 계열 이름을 직접 단다. 오른쪽 패널은 박스 없이 1pt 룰로만 나눈다.")
hdr(s, "01 — REVENUE MIX", "단위: 억 원",
    f"2025년 디지털 매출이 처음으로 종이책을 앞섰고, 2030년까지 늘어날 매출의 절반은 IP에서 나온다")
cats = list(MIX.keys())
SER = ["종이책", "정기물", "디지털", "IP·라이선스"]
SCOL = [DL, S1, MUT, STEEL]
cx_, cy_, cw_, chh = ML, 2.25, 7.4, 4.35
PL = (0.02, 0.1, 0.74, 0.8)
VMAX = 6000
cd = CategoryChartData()
cd.categories = cats
for j, nm in enumerate(SER):
    cd.add_series(nm, [MIX[c][j] for c in cats], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 11, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 12, line=MUT, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 100
for j, sr in enumerate(pl.series):
    fill_of(sr.format, SCOL[j], line=BG, lw=1.0)
chart_fonts(ch, latin=FACE[NR][0])
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(cx_, cy_, cw_, chh, PL, 4, 70, VMAX)
for i, c in enumerate(cats):
    tot = sum(MIX[c])
    text(s, cc(i) - 0.7, vy(tot) - 0.38, 1.4, 0.34, P(fmt(tot) + ("E" if c.endswith("E") else ""), S(NR, 17, STEEL if c == "2030E" else TXT), a="c"),
         wrap=False, check=False)
    acc = 0
    for j, v in enumerate(MIX[c]):
        y0, y1 = vy(acc + v), vy(acc)
        if c in ("2025", "2030E") and (y1 - y0) >= 0.22:
            text(s, cc(i) - bw / 2, y0, bw, y1 - y0, P(fmt(v), S("reg", 11, BG if j in (2, 3) else TXT), a="c"), anchor="m", wrap=False, check=False)
        if c == "2030E":
            text(s, cc(i) + bw / 2 + 0.12, (y0 + y1) / 2 - 0.12, 1.5, 0.24, P(SER[j], S("med", 11, STEEL if j == 3 else MUT)), wrap=False, check=False)
        acc += v
xm = (cc(2) + cc(3)) / 2
line(s, xm, PY + 0.1, xm, PY + PH, S2, 0.5, dash="dash")
text(s, xm + 0.06, PY + 0.06, 0.8, 0.2, P("전망", S("reg", 9, MUT)), wrap=False, check=False)
mod_rule_v(s, 8.35, 2.25, 6.6)
RX = 8.65
lab(s, RX, 2.22, 4, "DIGITAL OVERTAKES PRINT")
for k, (nm, v, c) in enumerate((("디지털", MIX["2025"][2], TXT), ("종이책", MIX["2025"][0], MUT))):
    text(s, RX + k * 2.0, 2.55, 1.9, 0.24, P(nm + " · 2025", S("reg", 11, MUT)), wrap=False, check=False)
    text(s, RX + k * 2.0, 2.78, 1.9, 0.66, P([(fmt(v), S(ND, 42, c, spc=-0.6)), ("억", S("reg", 12, MUT))]), wrap=False, check=False)
text(s, RX, 3.48, 4.0, 0.5, P(f"디지털이 종이책을 {MIX['2025'][2] - MIX['2025'][0]}억 원 앞섰다. 2015년에는 종이책이 디지털의 {MIX['2015'][0] // MIX['2015'][2]}배였다.", S("reg", 12, MUT), ls=1.3))
line(s, RX, 4.1, MR, 4.1, PANEL, 1.0)
lab(s, RX, 4.22, 4, "GROWTH 2025 → 2030E")
text(s, RX, 4.5, 4.0, 0.5, P([("+" + fmt(GT), S(ND, 28, TXT, spc=-0.4)), ("억 원 증분의 구성", S("reg", 11, MUT))]), wrap=False, check=False)
order = [3, 2, 0, 1]
for k, j in enumerate(order):
    y = 5.08 + k * 0.36
    line(s, RX, y + 0.32, MR, y + 0.32, PANEL, 0.5)
    text(s, RX, y + 0.04, 1.2, 0.26, P(SER[j], S("reg", 12, TXT)), wrap=False, check=False)
    box(s, RX + 1.25, y + 0.13, 1.6 * GROW[j] / GROW[3], 0.07, fill=STEEL if j == 3 else MUT)
    text(s, RX + 2.85, y + 0.02, 0.62, 0.28, P("+" + fmt(GROW[j]), S(NR, 14, TXT), a="r"), wrap=False, check=False)
    text(s, RX + 3.45, y + 0.02, 0.57, 0.28, P(f"{GROW[j] / GT * 100:.1f}%", S(NR, 14, STEEL if j == 3 else MUT), a="r"), wrap=False, check=False)
src(s, "주: 2030E는 비전 2035 기본 시나리오. 디지털 = 전자책·오디오북·웹소설, IP = 영상·웹툰·번역 판권과 라이선스. 출처: 청람미디어그룹 재무실(가상)", w=7.6)

# ═════════════════════════════ 08 간지 02 ═════════════════════════════
divider_b("02", "대표 작품", f"누적 4,200만 부 가운데 {fmt(W_COPIES)}만 부, {W_SHARE:.0f}%를 일곱 편이 만들었다.",
          "SIGNATURE WORKS  ·  1998—2021", None, dots=tuple(w[1] for w in WORKS), notes=DIV_B_NOTE)

# ═════════════════════════════ 09 대표작 표 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 작품 카탈로그 표] 네이티브 표. 헤더 아래 1pt steel 룰, 행 사이 0.5pt 헤어라인, 합계행 위 1pt 룰이다. 강조 행은 1개만(패널 채움 + steel 제목). 숫자 열은 오른쪽 정렬하고 단위는 헤더에만 쓴다.")
hdr(s, "02 — THE CATALOGUE", "누적 기준 2025.12",
    f"대표작 일곱 편이 누적 판매의 {W_SHARE:.0f}%를 만들었고, 가장 멀리 확장된 작품은 웹소설에서 출발했다")
cols = [0.65, 0.8, 2.45, 1.1, 1.15, 1.35, 1.0, 0.45, 3.05]
rows = [0.52] + [0.47] * 7 + [0.5]
tb = Table(s, ML, 2.18, cols, rows)
HD = ["시대", "출간", "작품", "저자", "형식", "누적 부수\n(만 부)", "번역\n(언어)", "", "2차 확장 매체"]
for c, h in enumerate(HD):
    tb.cell(0, c, P(h or " ", S("med", 11, MUT), a="r" if c in (5, 6) else "l", ls=1.1), anchor="b", ml=0.14 if c == 8 else 0.06)
    tb.border(0, c, "B", STEEL, 1.0)
for r, w in enumerate(WORKS, start=1):
    key = w[2] == "달의 뒤편 편의점"
    tb.cell(r, 0, P(w[0], S(NR, 14, STEEL if key else MUT)))
    tb.cell(r, 1, P(str(w[1]), S(NR, 14, TXT)))
    tb.cell(r, 2, P("«" + w[2] + "»", S(NH, 16, STEEL if key else TXT)))
    tb.cell(r, 3, P(w[3], S("reg", 12, MUT)))
    tb.cell(r, 4, P(w[4], S("reg", 12, MUT)))
    tb.cell(r, 5, P(fmt(w[5]), S(NR, 16, TXT), a="r"))
    tb.cell(r, 6, P(str(w[6]), S(NR, 16, TXT), a="r"))
    tb.cell(r, 7, P(str(len(w[7])), S(NR, 16, STEEL if key else TXT), a="r"))
    tb.cell(r, 8, P(" · ".join(w[7]), S("reg", 11, MUT)), ml=0.14)
    for c in range(9):
        tb.border(r, c, "B", PANEL, 0.5)
        if key:
            tb.fill(r, c, PANEL)
tb.cell(8, 2, P("일곱 편 합계", S("med", 12, TXT)))
tb.cell(8, 5, P(fmt(W_COPIES), S(NH, 16, TXT), a="r"))
tb.cell(8, 8, P(f"전체 누적 4,200만 부의 {W_SHARE:.1f}%", S("reg", 11, MUT)), ml=0.14)
for c in range(9):
    tb.border(8, c, "T", MUT, 1.0)
tb.finalize()
src(s, "주: 누적 부수는 종이·전자 합산 순판매. 2차 확장 매체는 계약 완료 기준이며 숫자는 매체 수. 시대는 출간 연도 기준. 출처: 청람미디어그룹 판권관리팀(가상)")

# ═════════════════════════════ 10 페이퍼 인용 ═════════════════════════════
s = D.slide(L5, notes="[E5 페이퍼 · 반전] 덱에서 한두 번만 쓰는 밝은 장이다. 배경은 원본 텍스트색 #E6E8EC, 글자는 딥 슬레이트. 거대 따옴표는 steel, 인용문은 제목 플레이스홀더(40pt 세리프)에 넣고 3줄을 넘기지 않는다.")
lab(s, ML, 0.56, 6, "02 — FROM THE FIRST PREFACE", STEEL_D)
lab(s, MR - 5, 0.56, 5, "1996  ·  «첫 문장들» 서문", DL, "r", spc=1.2)
big(s, ML, 4.35, CW, [("“", S(ND, 300, STEEL))], 300)
fill_tf(s.shapes.title.text_frame, P("좋은 책은 출간일에 완성되지 않는다.\n독자가 마지막 장을 덮을 때마다\n다시 쓰인다.", S(NR, 40, BG, spc=-0.6), a="c", ls=1.25))
_check_fit(P("좋은 책은 출간일에 완성되지 않는다.\n독자가 마지막 장을 덮을 때마다\n다시 쓰인다.", S(NR, 40, BG, spc=-0.6), ls=1.25), CW - 1, 2.6, label="quote")
line(s, CX - 1.0, 5.15, CX + 1.0, 5.15, STEEL, 1.0)
text(s, ML, 5.3, CW, 0.36, P("서정원", S(NH, 17, BG), a="c"), check=False)
text(s, ML, 5.66, CW, 0.26, P("청람 창업자  ·  1996년 첫 책 «첫 문장들» 서문에서", S("reg", 12, DL), a="c"), check=False)
Xq = ruler(s, CX - 3.0, CX + 3.0, 6.5, 1996, 2026, majors=(1996, 2006, 2016, 2026), minor_h=0.05, major_h=0.12, color=MUT, now=1996)
text(s, CX - 3.6, 6.58, 1.2, 0.2, P("1996", S(NR, 11, DL), a="c"), wrap=False, check=False)
text(s, CX + 2.4, 6.58, 1.2, 0.2, P("2026", S(NR, 11, DL), a="c"), wrap=False, check=False)
text(s, CX - 1.5, 6.58, 3.0, 0.2, P("서른 해 전에 쓴 문장", S("reg", 9, DL), a="c"), wrap=False, check=False)

# ═════════════════════════════ 11 2×2 매트릭스 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 2×2 매트릭스] 1pt 룰 십자축, 사분면 이름은 세리프 14pt, 점 지름은 √값에 비례한다. 핵심 1개만 steel 채움이고 나머지는 윤곽이다. 축 범위를 바꾸면 MX/MY 변환식의 최댓값도 바꾼다.")
hdr(s, "02 — IP PORTFOLIO", "점 크기 = 2025 IP 매출",
    "확장 매체가 셋 이상인 작품만 연 IP 매출 50억 원을 넘었다 — 다음 시대의 기준은 '출간 3년 안에 매체 셋'이다")
mx0, mx1, my0, my1 = 1.35, 8.0, 2.35, 6.2
MX = lambda v: mx0 + (mx1 - mx0) * v / 450.0
MY = lambda v: my1 - (my1 - my0) * v / 7.0
box(s, MX(200), my0, mx1 - MX(200), MY(2.5) - my0, fill=PANEL)
line(s, mx0, my1, mx1, my1, MUT, 0.75)
line(s, mx0, my0, mx0, my1, MUT, 0.75)
line(s, MX(200), my0, MX(200), my1, S2, 1.0)
line(s, mx0, MY(2.5), mx1, MY(2.5), S2, 1.0)
for v in (0, 150, 300, 450):
    text(s, MX(v) - 0.4, my1 + 0.06, 0.8, 0.22, P(str(v), S(NR, 11, MUT), a="c"), wrap=False, check=False)
for v in (0, 2, 4, 6):
    text(s, mx0 - 0.42, MY(v) - 0.12, 0.34, 0.24, P(str(v), S(NR, 11, MUT), a="r"), wrap=False, check=False)
text(s, mx0, my1 + 0.3, mx1 - mx0, 0.22, P("누적 부수 (만 부) →  기준선 200만 부 · 매체 3개", S("reg", 11, MUT), a="r"), wrap=False, check=False)
text(s, -0.45, (my0 + my1) / 2 - 0.12, 2.4, 0.24, P("확장 매체 수 →", S("reg", 11, MUT), a="c"), wrap=False, check=False, rot=270)
for (qx, qy, al, t) in ((mx0 + 0.12, my0 + 0.08, "l", "확장 실험"), (mx1 - 2.4, my0 + 0.08, "r", "확장된 고전"),
                        (mx0 + 0.12, my1 - 0.42, "l", "보존 목록"), (mx1 - 2.4, my1 - 0.42, "r", "판권 대기")):
    text(s, qx, qy, 2.28, 0.32, P(t, S(NH, 14, STEEL if t == "확장된 고전" else MUT), a=al), wrap=False, check=False)
LBL = {"겨울 항구": (0.12, -0.05), "작은 별의 지도": (-1.7, -0.62), "느린 물리학": (0.12, -0.05), "백야의 서고": (-1.55, 0.0),
       "소금의 노래": (-1.5, -0.05), "달의 뒤편 편의점": (-2.0, 0.0), "숲의 문법": (0.12, -0.05)}
for w in WORKS:
    x, y = MX(w[5]), MY(len(w[7]))
    d = 0.16 + 0.055 * math.sqrt(w[8])
    key = w[2] == "달의 뒤편 편의점"
    dot(s, x, y, d, fill=STEEL if key else BG, ln=STEEL if key else MUT, lw=1.0)
    dx, dy = LBL[w[2]]
    tx = x + d / 2 + dx if dx > 0 else x - d / 2 + dx
    text(s, tx, y - 0.2 + dy, 1.7 if dx > 0 else abs(dx) - 0.06, 0.42,
         [P("«" + w[2] + "»", S(NH, 12, STEEL if key else TXT), a="l" if dx > 0 else "r"),
          P(f"IP {w[8]}억", S("reg", 11, MUT), a="l" if dx > 0 else "r")], wrap=False, check=False)
mod_rule_v(s, 8.6, 2.25, 6.6)
RX = 8.9
lab(s, RX, 2.22, 3.7, "AVERAGE IP REVENUE BY REACH")
grp = [("매체 1개", [w for w in WORKS if len(w[7]) == 1]), ("매체 2개", [w for w in WORKS if len(w[7]) == 2]),
       ("매체 3개 이상", [w for w in WORKS if len(w[7]) >= 3])]
avgs = [sum(w[8] for w in g) / len(g) for _, g in grp]
for k, ((nm, g), a) in enumerate(zip(grp, avgs)):
    y = 2.62 + k * 0.78
    text(s, RX, y, 2.4, 0.26, P(f"{nm}  ·  {len(g)}편", S("reg", 12, TXT)), wrap=False, check=False)
    box(s, RX, y + 0.36, 2.6 * a / max(avgs), 0.08, fill=STEEL if k == 2 else MUT)
    text(s, MR - 1.2, y + 0.18, 1.2, 0.44, P([(f"{a:.1f}", S(ND, 24, STEEL if k == 2 else TXT, spc=-0.3)), ("억", S("reg", 11, MUT))], a="r"), wrap=False, check=False)
line(s, RX, 5.0, MR, 5.0, PANEL, 1.0)
lab(s, RX, 5.12, 3.7, "NEXT-EPOCH RULE")
text(s, RX, 5.42, 3.77, 1.1, P("모든 신규 원고는 출간 3년 안에 확장 매체 셋 이상(오디오·웹툰·영상·번역)의 판권 계약을 목표로 기획한다.", S(NR, 14, TXT), ls=1.4))
src(s, "주: 확장 매체는 종이책 외 계약 매체 수(웹소설 원작은 종이책을 포함). IP 매출은 2025년 판권·라이선스 수입. 출처: 청람미디어그룹 판권관리팀(가상)", w=7.6)

# ═════════════════════════════ 12 간지 03 ═════════════════════════════
divider_a("03", "독자", f"활성 독자 {ACTIVE}만 명, 그중 {DONUT[0][1] / ACTIVE * 100:.0f}%는 화면으로만 읽는다.",
          "READERS  ·  2019—2025", (2019, 2025), notes=DIV_A_NOTE)

# ═════════════════════════════ 13 라인 차트 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 추세 라인] 네이티브 라인 차트, 핵심 계열 steel 1.75pt·비교 계열 1pt. 범례 대신 선 끝에 값과 이름을 직접 단다. 격자는 0.5pt 패널색 3~4줄만 허용한다. 사건 주석은 점선 지시선으로 해당 연도 점에 붙인다.")
hdr(s, "03 — DIGITAL READERS", "단위: 만 명",
    f"디지털 독자는 6년 만에 {MAU[-1] / MAU[0]:.1f}배로 늘어 {MAU[-1]}만 명이 됐고, 종이책 독자는 {PAPER[-1]}만 명 선을 지켰다")
cx_, cy_, cw_, chh = ML, 2.25, 8.1, 4.3
PL = (0.07, 0.05, 0.72, 0.83)
cd = CategoryChartData()
cd.categories = [str(y) for y in range(2019, 2026)]
cd.add_series("디지털 MAU", MAU, number_format="0")
cd.add_series("종이책 구매 독자", PAPER, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 11, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 11)
va.maximum_scale, va.minimum_scale, va.major_unit = 200, 0, 50
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(PANEL)
va.major_gridlines.format.line.width = Pt(0.5)
axis_style(ch.category_axis, MUT, 12, line=MUT, lw=0.75)
for sr, c, w_ in zip(ch.plots[0].series, (STEEL, MUT), (1.75, 1.0)):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(c)
    sr.format.line.width = Pt(w_)
cb = ch._chartSpace.find(".//" + qn("c:valAx")).find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
chart_fonts(ch, latin=FACE[NR][0])
PX, PY, PW, PH = cx_ + PL[0] * cw_, cy_ + PL[1] * chh, PL[2] * cw_, PL[3] * chh
LX = lambda i: PX + (i + 0.5) * PW / 7
LY = lambda v: PY + PH * (1 - v / 200.0)
dot(s, LX(6), LY(MAU[-1]), 0.12, fill=STEEL)
dot(s, LX(6), LY(PAPER[-1]), 0.1, fill=MUT, ln=MUT)
dot(s, LX(0), LY(MAU[0]), 0.1, fill=BG)
text(s, LX(0) - 0.6, LY(MAU[0]) + 0.08, 1.2, 0.26, P(f"{MAU[0]}", S(NR, 14, STEEL), a="c"), wrap=False, check=False)
text(s, PX + PW + 0.12, LY(MAU[-1]) - 0.36, 1.7, 0.72, [P([(str(MAU[-1]), S(ND, 28, STEEL, spc=-0.4)), ("만", S("reg", 11, MUT))]), P("디지털 MAU", S("reg", 11, MUT))], wrap=False, check=False)
text(s, PX + PW + 0.12, LY(PAPER[-1]) - 0.36, 1.7, 0.72, [P([(str(PAPER[-1]), S(ND, 28, TXT, spc=-0.4)), ("만", S("reg", 11, MUT))]), P("종이책 구매 독자", S("reg", 11, MUT))], wrap=False, check=False)
for i, t in ((1, "2020  오디오\n오리지널 출시"), (4, "2023  웹소설 '새벽'\n앱 통합")):
    line(s, LX(i), PY + 0.55, LX(i), LY(MAU[i]) - 0.08, DL, 0.5, dash="dash")
    dot(s, LX(i), LY(MAU[i]), 0.09, fill=BG)
    text(s, LX(i) + 0.06, PY + 0.02, 1.7, 0.5, P(t, S("reg", 11, TXT), ls=1.2), check=False)
mod_rule_v(s, 9.05, 2.25, 6.6)
RX = 9.35
lab(s, RX, 2.22, 3.3, "GROWTH 2019 → 2025")
text(s, RX, 2.55, 3.3, 0.7, P([(f"{MAU[-1] / MAU[0]:.1f}", S(ND, 42, TXT, spc=-0.6)), (" 배", S(NR, 17, MUT))]), wrap=False, check=False)
text(s, RX, 3.3, 3.3, 0.7, P(f"디지털 MAU {MAU[0]}만 → {MAU[-1]}만 명. 연평균 {CAGR(MAU[0], MAU[-1], 6) * 100:.1f}%. 매년 18만~23만 명씩 늘었다.", S("reg", 12, MUT), ls=1.3))
line(s, RX, 4.2, MR, 4.2, PANEL, 1.0)
lab(s, RX, 4.32, 3.3, "PRINT HOLDS")
text(s, RX, 4.65, 3.3, 0.7, P([(f"−{(1 - PAPER[-1] / PAPER[0]) * 100:.1f}", S(ND, 42, TXT, spc=-0.6)), (" %", S(NR, 17, MUT))]), wrap=False, check=False)
text(s, RX, 5.4, 3.3, 0.9, P(f"종이책 구매 독자는 6년간 {PAPER[0]}만 → {PAPER[-1]}만 명. 같은 기간 국내 종이책 구매자 감소폭(−21%, 업계 추정)의 절반 아래다.", S("reg", 12, MUT), ls=1.3))
src(s, "주: MAU = 청람서재 앱 월간 활성 이용자 연평균. 종이책 구매 독자 = 연 1회 이상 직판·제휴 서점 구매 회원. 출처: 청람서재 데이터팀, 업계 추정은 가상 출판산업 조사", w=8.0)

# ═════════════════════════════ 14 도넛 + 퍼널 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 도넛 + 퍼널] 도넛은 3조각까지만, 핵심 조각 1개 steel. 중앙 수치는 오버레이 텍스트다. 퍼널 폭은 √값에 비례(문서에 명시)하고 단계 사이 전환율을 왼쪽에 단다. 핵심 단계 1개만 1pt steel 윤곽이다.")
hdr(s, "03 — WHO READS, HOW DEEP", "2025  ·  단위: 만 명",
    f"활성 독자 {ACTIVE}만 명 중 {DONUT[0][1] / ACTIVE * 100:.0f}%는 화면으로만 읽고, 정기구독까지 이어지는 독자는 {FUNNEL[3][1]}만 명이다")
dsz, dcx, dcy = 2.8, ML + 1.4, 3.95
cd = CategoryChartData()
cd.categories = [n for n, _ in DONUT]
cd.add_series("독자", [v for _, v in DONUT], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dcx - dsz / 2), E(dcy - dsz / 2), E(dsz), E(dsz), cd).chart
chart_base(ch, 11, MUT, plot_layout=(0.04, 0.04, 0.92, 0.92))
pl = ch.plots[0]
pl.vary_by_categories = True
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "72")):
    e = dn.find(qn(tag))
    if e is not None:
        e.set("val", val)
for i, c in enumerate((STEEL, MUT, DL)):
    fill_of(pl.series[0].points[i].format, c, line=BG, lw=1.5)
chart_fonts(ch)
text(s, dcx - 1.0, dcy - 0.42, 2.0, 0.6, P([(str(ACTIVE), S(ND, 40, TXT, spc=-0.6)), ("만", S("reg", 12, MUT))], a="c"), wrap=False, check=False)
text(s, dcx - 1.0, dcy + 0.16, 2.0, 0.24, P("활성 독자", S("reg", 11, MUT), a="c"), wrap=False, check=False)
for k, ((nm, v), c) in enumerate(zip(DONUT, (STEEL, MUT, DL))):
    y = 2.55 + k * 0.92
    box(s, 3.78, y + 0.14, 0.1, 0.1, fill=c)
    text(s, 3.98, y, 1.5, 0.46, P([(f"{v / ACTIVE * 100:.1f}", S(ND, 24, STEEL if k == 0 else TXT, spc=-0.3)), ("%", S("reg", 11, MUT))]), wrap=False, check=False)
    text(s, 3.98, y + 0.44, 1.55, 0.24, P(f"{nm} · {v}만", S("reg", 11, MUT)), wrap=False, check=False)
text(s, ML, 5.75, 4.7, 0.75, P("종이와 화면을 함께 쓰는 독자 31만 명은 1인당 연 구매액이 디지털 단독 독자의 2.6배다.", S("reg", 12, MUT), ls=1.35))
mod_rule_v(s, 5.6, 2.25, 6.6)
lab(s, 5.9, 2.22, 4, "READER DEPTH FUNNEL")
fcx, fmax, fy, fh, fg = 8.25, 4.2, 2.62, 0.74, 0.16
vmax = math.sqrt(FUNNEL[0][1])
for k, (nm, v) in enumerate(FUNNEL):
    wv = fmax * math.sqrt(v) / vmax
    y = fy + k * (fh + fg)
    key = k == 3
    box(s, fcx - wv / 2, y, wv, fh, fill=(PANEL, S1, S2, DL)[k], line=STEEL if key else None, lw=1.0)
    line(s, fcx + wv / 2 + 0.06, y + fh / 2, 10.42, y + fh / 2, S2, 0.5, dash="dot")
    text(s, 10.5, y + 0.02, 2.17, 0.3, P(nm, S(NH, 14, STEEL if key else TXT)), wrap=False, check=False)
    text(s, 10.5, y + 0.3, 2.17, 0.44, P([(fmt(v), S(ND, 24, TXT, spc=-0.3)), ("만 명", S("reg", 11, MUT))]), wrap=False, check=False)
    if k:
        text(s, 5.9, y + 0.22, fcx - wv / 2 - 6.0, 0.3, P(f"{v / FUNNEL[k - 1][1] * 100:.1f}%", S(NR, 14, STEEL), a="r"), wrap=False, check=False)
text(s, 5.9, 6.22, 4.2, 0.3, P("폭은 √값에 비례. 왼쪽 수치는 직전 단계 대비 전환율.", S("reg", 9, MUT)), check=False)
src(s, "주: 활성 독자 = 연 1회 이상 구매 또는 월 1회 이상 앱 이용(중복 제거). 도달 = 매체·서점·앱 노출 순 도달 추정. 출처: 청람서재 데이터팀, 회원 DB(가상)")

# ═════════════════════════════ 15 한 문장 ═════════════════════════════
s = D.slide(L4, notes="[E4 빈 화면 · 딥 슬레이트 — 한 문장] 슬라이드 배경만 패널색으로 바꾼 장이다. 48pt 세리프 문장 3줄 이하, 아래에 근거 하나를 룰러 변주(24시간 눈금 + 시간대 막대)로 붙인다. 문장을 바꾸면 근거 그래픽도 그 문장의 수치로 바꾼다.")
bg(s, PANEL)
lab(s, ML, 0.56, 6, "03 — THE EVENING HOUR")
lab(s, MR - 5, 0.56, 5, "2025  ·  청람서재 앱 로그", MUT, "r", spc=1.2)
ONE = "다음 30년의 경쟁자는\n다른 출판사가 아니라\n독자의 저녁 한 시간이다."
text(s, ML + 0.5, 1.2, CW - 1, 2.95, P(ONE, S(NR, 48, TXT, spc=-1.0), a="c", ls=1.18), anchor="m")
hx0, hx1, hy = 1.667, 11.667, 5.75
pxh = (hx1 - hx0) / 24.0
for h_, v in enumerate(HOURS):
    bh = 1.15 * v / max(HOURS)
    box(s, hx0 + (h_ + 0.5) * pxh - 0.05, hy - 0.06 - bh, 0.1, bh, fill=STEEL if h_ == 19 else DL)
Xh = ruler(s, hx0, hx1, hy, 0, 24, majors=(0, 6, 12, 18, 24), minor_h=0.0, major_h=0.0, color=MUT)
for h_ in range(25):
    line(s, Xh(h_), hy, Xh(h_), hy + (0.12 if h_ % 6 == 0 else 0.06), MUT, 0.75 if h_ % 6 == 0 else 0.5)
    if h_ % 6 == 0:
        text(s, Xh(h_) - 0.4, hy + 0.14, 0.8, 0.22, P(f"{h_:02d}:00", S(NR, 11, MUT), a="c"), wrap=False, check=False)
line(s, Xh(19), hy, Xh(20), hy, STEEL, 1.5)
xs = Xh(19.5)
text(s, xs + 0.12, hy - 1.42, 3.2, 0.5, P([("19:00—20:00  ", S(NR, 17, STEEL)), (f"{HOURS[19]:.0f}%", S(ND, 24, STEEL))]), wrap=False, check=False)
text(s, xs + 0.12, hy - 1.0, 3.2, 0.26, P("하루 이용의 18%가 이 한 시간에 몰린다", S("reg", 11, TXT)), wrap=False, check=False)
text(s, ML, 6.3, CW, 0.26, P(f"활성 독자 {ACTIVE}만 명  ·  1인당 하루 평균 47분  ·  시간대별 이용 비중(%)", S("reg", 11, MUT), a="c"), check=False)

# ═════════════════════════════ 16 간지 04 ═════════════════════════════
divider_b("04", "다음 시대", "2035년 매출 1조 원, 해외 매출 비중 30%, 활성 독자 500만 명.",
          "THE NEXT EPOCH  ·  2026—2035", (2026, 2035), notes=DIV_B_NOTE)

# ═════════════════════════════ 17 전략 체계도 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 전략 체계도] 왼쪽 비전 열 → 0.75pt 척추선 → 오른쪽 세 개의 축 행. 축 행 안 과제는 박스 없이 0.5pt 세로 룰로만 나눈다. 과제마다 숫자 하나를 반드시 넣고, 축 목표는 매출 구성(차트·로드맵 표)과 같은 값을 쓴다.")
hdr(s, "04 — VISION 2035", "3 AXES  ·  9 INITIATIVES",
    "2035년 매출 1조 원은 원고·형식·독자 세 축에서 나온다 — 축마다 과제 셋, 과제마다 숫자 하나")
lab(s, ML, 2.22, 3, "VISION 2035")
text(s, ML, 2.52, 3.0, 0.95, P("이야기가 시대를\n건너가게 한다", S(NH, 24, TXT, spc=-0.4), ls=1.15), check=False)
TG = [("1조", "원", f"2035년 매출 · 2025년 {fmt(3120)}억, 연 {C35 * 100:.1f}%"), ("30", "%", "해외 매출 비중 · 2025년 6.0%"),
      ("500", "만", f"활성 독자 · 2025년 {ACTIVE}만 명")]
for k, (v, u, c) in enumerate(TG):
    y = 3.72 + k * 0.96
    line(s, ML, y, 3.75, y, PANEL, 0.5)
    text(s, ML, y + 0.06, 3.0, 0.6, P([(v, S(ND, 32, STEEL if k == 0 else TXT, spc=-0.5)), (" " + u, S(NR, 14, MUT))]), wrap=False, check=False)
    text(s, ML, y + 0.6, 3.1, 0.26, P(c, S("reg", 11, MUT)), wrap=False, check=False)
SPX = 4.05
AX = [("A", "원고", "IP 원천을 늘린다", "IP 매출 3,800억",
       [("A1", "작가 펀드 300억 원", "2026–2030년\n신인 120명 선급 계약"), ("A2", "오리지널 연 120종", "기획 단계부터 오디오·웹툰\n판권을 함께 설계"),
        ("A3", "작가 몫 50%", "2차 판권 수익 배분을\n30%에서 50%로")]),
      ("B", "형식", "한 원고를 다섯 형식으로", "디지털 매출 4,400억",
       [("B1", "오디오 스튜디오 연 400편", "출간과 같은 날 공개"), ("B2", "웹툰·영상 공동제작 연 6편", "판권 지분 30% 이상 보유"),
        ("B3", "번역 시차 18 → 3개월", "AI 보조 번역, 감수는\n번역가가 맡는다")]),
      ("C", "독자", "국경 밖의 독자에게", "해외 매출 3,000억",
       [("C1", "청람서재 글로벌", "2028년 영어·일본어판 출시"), ("C2", "해외 정기구독 40만 명", "2035년 해외 매출의 25%"),
        ("C3", "북클럽 1,200개", "작가와 독자의 월간 모임,\n국내외 합산")])]
line(s, 3.75, 3.0, SPX, 3.0, DL, 0.75)
rows_y = [2.2, 3.67, 5.14]
line(s, SPX, rows_y[0] + 0.7, SPX, rows_y[2] + 0.7, DL, 0.75)
for k, (L_, nm, sub, tgt, items) in enumerate(AX):
    y0 = rows_y[k]
    line(s, SPX, y0 + 0.7, 4.35, y0 + 0.7, DL, 0.75)
    line(s, 4.35, y0, MR, y0, PANEL, 1.0)
    text(s, 4.4, y0 + 0.1, 0.6, 0.75, P(L_, S(ND, 40, STEEL)), wrap=False, check=False)
    text(s, 5.0, y0 + 0.16, 1.85, 0.36, P(nm, S(NH, 17, TXT)), check=False)
    text(s, 5.0, y0 + 0.5, 1.85, 0.26, P(sub, S("reg", 11, MUT)), wrap=False, check=False)
    text(s, 5.0, y0 + 0.86, 1.85, 0.3, P(tgt, S(NR, 14, STEEL)), wrap=False, check=False)
    for j, (cd_, tt, ds) in enumerate(items):
        x = 7.0 + j * 1.9
        if j:
            line(s, x - 0.1, y0 + 0.16, x - 0.1, y0 + 1.3, PANEL, 0.5)
        text(s, x, y0 + 0.14, 1.75, 0.22, P(cd_, S("med", 9, STEEL, spc=1.2)), wrap=False, check=False)
        text(s, x, y0 + 0.38, 1.78, 0.5, P(tt, S("med", 12, TXT), ls=1.15))
        text(s, x, y0 + 0.86, 1.78, 0.5, P(ds, S("reg", 11, MUT), ls=1.2))
line(s, 4.35, 6.61, MR, 6.61, PANEL, 1.0)
src(s, "주: 2035년 매출 구성 목표 — 종이책 1,300억 · 정기물 500억 · 디지털 4,400억 · IP 3,800억 = 1조 원. 해외 매출은 형식별 매출에 포함되므로 축 목표의 합은 전체 매출과 다르다.")

# ═════════════════════════════ 18 가치사슬 프로세스 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 형식 확장 가치사슬] 단계 폭이 누적 매출에 비례하는 띠 프로세스다(같은 크기 카드 금지). 위 브래킷 두 개가 묶음 합계와 비중을 보여 준다. 단계 값을 바꾸면 폭·브래킷 비중을 함께 다시 계산한다.")
hdr(s, "04 — ONE STORY, FIVE LIVES", "«달의 뒤편 편의점»  ·  누적 2019—2025",
    f"원고 하나가 다섯 번 팔렸다 — 누적 매출 {CH_T}억 원 가운데 {CH_2ND / CH_T * 100:.0f}%가 2차 판권에서 나왔다")
gx, gy, gh, gg = ML, 3.55, 0.5, 0.06
tw = CW - gg * (len(CHAIN) - 1)
xs_ = []
xx = gx
for k, (yr, nm, v, ds) in enumerate(CHAIN):
    wv = tw * v / CH_T
    xs_.append((xx, wv))
    box(s, xx, gy, wv, gh, fill=STEEL if k == 3 else (S2 if k < 2 else DL))
    text(s, xx, gy - 0.3, wv, 0.24, P(yr, S(NR, 12, MUT)), wrap=False, check=False)
    text(s, xx, gy + gh + 0.16, wv - 0.05, 0.34, P(nm, S(NH, 16, STEEL if k == 3 else TXT)), wrap=False, check=False)
    text(s, xx, gy + gh + 0.52, wv, 0.56, P([(str(v), S(ND, 32, TXT, spc=-0.5)), ("억", S("reg", 11, MUT))]), wrap=False, check=False)
    text(s, xx, gy + gh + 1.12, wv - 0.04, 0.5, P(ds, S("reg", 11, MUT), ls=1.2), check=False)
    xx += wv + gg


def bracket(s, x0, x1, y, c, t, tc):
    line(s, x0, y, x1, y, c, 0.75)
    line(s, x0, y, x0, y + 0.12, c, 0.75)
    line(s, x1, y, x1, y + 0.12, c, 0.75)
    text(s, x0, y - 0.36, x1 - x0, 0.3, t, wrap=False, check=False)


bracket(s, xs_[0][0], xs_[1][0] + xs_[1][1], 2.85, MUT,
        P([(f"출판 {CH_T - CH_2ND}억", S(NR, 14, TXT)), (f"  ·  {(CH_T - CH_2ND) / CH_T * 100:.1f}%", S("reg", 11, MUT))], a="c"), TXT)
bracket(s, xs_[2][0], xs_[4][0] + xs_[4][1], 2.85, STEEL,
        P([(f"2차 판권 {CH_2ND}억", S(NR, 14, STEEL)), (f"  ·  {CH_2ND / CH_T * 100:.1f}%", S("reg", 11, MUT))], a="c"), STEEL)
line(s, ML, 5.95, MR, 5.95, PANEL, 1.0)
lab(s, ML, 6.1, 3, "NEXT-EPOCH STANDARD")
text(s, ML + 3.0, 6.06, 9.0, 0.32, P("모든 신규 원고는 기획 단계에서 다섯 형식의 판권 계획을 함께 쓴다 (전략 A2).", S(NR, 16, TXT)), check=False)
src(s, "주: 누적 매출은 청람 귀속분(판권료·분배 수입). 웹툰·드라마는 판권료와 공동제작 지분 수익 합산. 출처: 청람미디어그룹 판권관리팀(가상)")

# ═════════════════════════════ 19 로드맵 + KPI 표 ═════════════════════════════
s = D.slide(L2, notes="[E2 본문 · 세리프 헤드라인 — 로드맵 + 목표 표] 위는 2026–2035 에포크 룰러 위 단계 브래킷과 과제 막대(0.08in), 핵심 마일스톤 1개만 steel 채움 원이다. 아래는 네이티브 목표 표로 2035 열 헤더만 steel. 연도 칸 폭을 바꾸면 YX 함수의 기준값을 바꾼다.")
hdr(s, "04 — ROADMAP 2026—2035", "3 PHASES",
    "다음 시대는 세 단계로 간다 — 2027년까지 기반을 놓고, 2031년까지 넓히고, 2035년 매출 1조 원에 닿는다")
tx0, tx1 = 3.05, MR
YX = lambda y: tx0 + (y - 2026) * (tx1 - tx0) / 10.0
for (a, b, nm, c) in ((2026, 2028, "기반", MUT), (2028, 2032, "확장", MUT), (2032, 2036, "도약", STEEL)):
    x0_, x1_ = YX(a) + 0.04, YX(b) - 0.04
    line(s, x0_, 2.5, x1_, 2.5, c, 0.75)
    line(s, x0_, 2.5, x0_, 2.58, c, 0.75)
    line(s, x1_, 2.5, x1_, 2.58, c, 0.75)
    text(s, x0_, 2.17, x1_ - x0_, 0.3, P([(nm, S(NH, 14, STEEL if c == STEEL else TXT)), (f"   {a}—{b - 1}", S("reg", 11, MUT))], a="c"), wrap=False, check=False)
for y in range(2026, 2036):
    text(s, YX(y), 2.66, YX(y + 1) - YX(y), 0.22, P(str(y), S(NR, 11, MUT), a="c"), wrap=False, check=False)
ruler(s, tx0, tx1, 2.98, 2026, 2036, majors=(2026, 2028, 2032, 2036), minor_h=0.06, major_h=0.12, color=MUT, future=2026, now=2026)
GT_ = [("A1", "작가 펀드", 2026, 2031, [(2026.5, False)]), ("A2", "오리지널 기획", 2027, 2036, [(2027.2, False)]),
       ("B1", "오디오 스튜디오", 2027, 2036, [(2027.5, False)]), ("B3", "AI 보조 번역", 2026, 2030, [(2029.0, False)]),
       ("C1", "청람서재 글로벌", 2027, 2036, [(2028.0, True)]), ("C2", "해외 정기구독", 2029, 2036, [(2031.0, False), (2035.5, False)])]
for k, (cd_, nm, a, b, ms) in enumerate(GT_):
    y = 3.18 + k * 0.27
    text(s, ML, y - 0.02, 2.3, 0.26, P([(cd_ + "  ", S("med", 9, STEEL, spc=1.0)), (nm, S("reg", 11, TXT))]), wrap=False, check=False)
    line(s, ML, y + 0.25, MR, y + 0.25, PANEL, 0.5)
    box(s, YX(a), y + 0.08, YX(b) - YX(a), 0.08, fill=STEEL if cd_ == "C1" else DL)
    for (m, key) in ms:
        dot(s, YX(m), y + 0.12, 0.13 if key else 0.11, fill=STEEL if key else BG)
text(s, YX(2028.0) + 0.1, 3.18 + 4 * 0.27 - 0.03, 2.6, 0.26, P("2028.01 영어·일본어판 출시", S("reg", 9, STEEL)), wrap=False, check=False)
cols = [3.4, 1.9, 1.9, 1.9, 2.9]
tb = Table(s, ML, 4.95, cols, [0.38, 0.33, 0.33, 0.33, 0.33])
for c, h in enumerate(["지표", "2025 실적", "2030 목표", "2035 목표", "2025 → 2035"]):
    tb.cell(0, c, P(h, S("med", 11, STEEL if c == 3 else MUT), a="l" if c == 0 else "r"), anchor="b")
    tb.border(0, c, "B", STEEL, 1.0)
TROWS = [("매출 (억 원)", fmt(3120), fmt(5600), fmt(10000), f"연 {C35 * 100:.1f}%"),
         ("IP 매출 비중", f"{440 / 3120 * 100:.1f}%", f"{1700 / 5600 * 100:.1f}%", "38.0%", f"+{38.0 - 440 / 3120 * 100:.1f}%p"),
         ("해외 매출 비중", "6.0%", "15.0%", "30.0%", "+24.0%p"),
         ("활성 독자 (만 명)", str(ACTIVE), "340", "500", f"연 {C35R * 100:.1f}%")]
for r, row in enumerate(TROWS, start=1):
    for c, v in enumerate(row):
        tb.cell(r, c, P(v, S("reg", 12, TXT) if c == 0 else S(NR, 14, STEEL if c == 3 else TXT), a="l" if c == 0 else "r"))
        tb.border(r, c, "B", PANEL, 0.5)
tb.finalize()
src(s, "주: 2030·2035 목표는 비전 2035 기본 시나리오(2030년 매출 5,600억 = 종이책 1,150 · 정기물 450 · 디지털 2,300 · IP 1,700). 비중 변화는 %p. 출처: 청람미디어그룹 전략기획실(가상)")

# ═════════════════════════════ 20 클로징 ═════════════════════════════
s = D.slide(L4, notes="[E4 빈 화면 · 딥 슬레이트 — 클로징] 다음 시대 룰러(2026–2035, 미래는 점선) 위에 마일스톤 넷을 올리고, 아래에 목표 연도를 400pt 윤곽 숫자로 잘라 놓는다. 마일스톤을 바꾸면 룰러 x 좌표(YX)로 다시 배치한다. 문의처는 상단 오른쪽 라벨에 둔다.")
lab(s, ML, 0.56, 5, "THE NEXT EPOCH")
lab(s, MR - 7, 0.56, 7, "전략기획실  ·  vision@cheongram.example", MUT, "r", spc=1.0)
text(s, ML, 1.08, CW, 0.72, P("다음 시대의 첫 장은 2027년 3월에 열린다", S(NH, 40, TXT, spc=-0.6), a="c"), check=False)
text(s, ML, 1.86, CW, 0.32, P("IP 스튜디오 출범을 시작으로, 네 개의 이정표가 2035년까지 이어진다.", S("reg", 14, MUT), a="c"), check=False)
YX = lambda y: ML + (y - 2026) * CW / 10.0
RY = 3.95
ruler(s, ML, MR, RY, 2026, 2036, majors=(2026, 2036), minor_h=0.08, major_h=0.18, color=MUT, hi=(2026, 2035), future=2026, now=2026)
MS = [(2027.17, "2027. 03", "IP 스튜디오 출범", "원고·오디오·영상 판권을\n한 조직에서"), (2029.0, "2029", "해외 정기구독 시작", "청람서재 글로벌\n유료 구독 전환"),
      (2031.0, "2031", "해외 매출 15%", f"매출 {fmt(5600)}억(2030) 위에서"), (2035.0, "2035", "매출 1조 원", f"활성 독자 500만 명")]
for k, (m, d_, t, ds) in enumerate(MS):
    x = YX(m)
    last = k == 3
    line(s, x, 2.62, x, RY - 0.08, DL, 0.5)
    dot(s, x, RY, 0.16 if last else 0.11, fill=BG)
    al = "r" if last else "l"
    bx = x - 2.08 if last else x + 0.08
    text(s, bx, 2.5, 2.0, 1.35, [P(d_, S(NR, 17, STEEL), a=al), P(t, S(NH, 16, TXT), a=al, sb=2), P(ds, S("reg", 11, MUT), a=al, ls=1.2, sb=2)], check=False)
big(s, ML, 8.15, CW, [("2035", S(ND, 400, STEEL, spc=-8))], 400, outline=STEEL, lw=1.0)

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "contents", "divider-ruled-panel", "epoch-timeline", "hero-revenue-chart", "big-number",
         "stacked-mix-readout", "divider-cropped-numeral", "catalogue-table", "paper-quote", "matrix-2x2",
         "divider-ruled-panel-2", "trend-line-readout", "donut-funnel", "one-sentence-hour-ruler",
         "divider-cropped-numeral-2", "strategy-tree", "proportional-value-chain", "roadmap-target-table", "closing-milestones"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 5, 6, 10, 15], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(D.prs.slides)} warn={len(WARN)}")
