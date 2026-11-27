# -*- coding: utf-8 -*-
"""ppt-bcg-exhibit-deck v5 — 익스히빗 중심 증거 제시 덱(가람중공업 DX 2030). python3 build.py"""
import os, sys, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
INK, SL, DL, BD, SF, G, W = "1A1A1A", "5B636E", "9CA3AC", "D6DAD8", "F2F4F3", "177B57", "FFFFFF"
G2, G6 = "0F5A3F", "8CC0AB"
L, R = 0.667, 12.667


def col(i): return L + i * 1.0167
def span(n): return n * 0.8167 + (n - 1) * 0.2


FH = face("ibmplexsans", 600, ea="pretendard")
FB = face("ibmplexsans", 400, ea="pretendard")
FM = face("ibmplexsans", 500, ea="pretendard")
FL = face("ibmplexsans", 300, ea="pretendard")
FX = face("ibmplexsans", 700, ea="pretendard")   # 숫자 전용
MO, MB = "mono", "monob"
MINUS = "−"

# 오프셋 보정(렌더 실측 후 조정): 정확 행간에서 baseline = top + BASE_K * lsp
BASE_K = 0.747   # 실측: PowerPoint 정확 행간에서 IBM Plex Sans baseline = top + 0.747·lsp

D = Deck({"name": "Exhibit Green", "colors": {
    "dk1": INK, "lt1": W, "dk2": SL, "lt2": SF, "accent1": G, "accent2": DL, "accent3": SL,
    "accent4": BD, "accent5": G2, "accent6": G6, "hlink": G, "folHlink": SL},
    "major": "Pretendard SemiBold", "minor": "Pretendard"})
LO_COVER, LO_EX, LO_DIV, LO_SHOW = "01 표지 · 앤서 퍼스트", "02 익스히빗 · 결론 헤더", "03 간지 · 섹션 색면", "04 쇼피스 · 빈 화면"
D.keep_layouts({0: LO_COVER, 5: LO_EX, 2: LO_DIV, 6: LO_SHOW})


def ph_of(lo, *types):
    return [p for p in D.layouts[lo].placeholders if p.placeholder_format.type in types][0]


style_placeholder(ph_of(LO_EX, PP_PLACEHOLDER.TITLE), L, 0.60, 12.0, 1.02, 28, FH, INK, spc=-0.6, ls=1.05,
                  prompt="결론 한 문장 — 주어 + 수치 + 결론, 2줄 이내")
style_placeholder(ph_of(LO_COVER, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE), L, 1.32, 3.80, 1.70, 28, FH, INK,
                  spc=-0.8, ls=1.1, prompt="덱의 답을 한 문장으로")
style_placeholder(ph_of(LO_COVER, PP_PLACEHOLDER.SUBTITLE), L, 3.12, 3.80, 0.80, 12, FB, SL, ls=1.35, prompt="부제")
style_placeholder(ph_of(LO_DIV, PP_PLACEHOLDER.TITLE), col(8), 1.28, span(4), 0.78, 40, FH, INK, spc=-1.2, ls=1.0,
                  prompt="섹션명")
style_placeholder(ph_of(LO_DIV, PP_PLACEHOLDER.BODY), col(8), 2.22, span(4), 1.60, 19, FH, INK, spc=-0.3, ls=1.3,
                  prompt="이 섹션이 답하는 질문")
bg(D.layouts[LO_DIV], SF)

sc = D.scratch()


def to(lo, shp):
    D.move_to_layout(shp, lo)


for lo in (LO_COVER, LO_EX, LO_DIV, LO_SHOW):
    if lo == LO_DIV:
        for i in range(12):
            to(lo, line(sc, col(i), 0, col(i), 7.5, W, 0.75))
        to(lo, line(sc, R, 0, R, 7.5, W, 0.75))
    to(lo, line(sc, L, 6.83, R, 6.83, BD, 0.75))
    to(lo, D.field_box(sc.shapes, R - 0.5, 6.905, 0.5, 0.2, S(MO, 9, INK)))
    if lo != LO_COVER:
        to(lo, text(sc, 8.55, 6.925, 3.45, 0.18, P("KARAM HEAVY INDUSTRIES · DX 2030 · CONFIDENTIAL",
                                                  S(MO, 7, DL, spc=0.6), a="r"), wrap=False))
to(LO_COVER, line(sc, L, 0.72, R, 0.72, BD, 0.75))
to(LO_COVER, text(sc, 7.6, 0.42, 5.067, 0.2, P("STRATEGY EXHIBIT DECK  ·  CONFIDENTIAL", S(MO, 8, SL, spc=1.4), a="r"),
                  wrap=False))


# ───────────────────────── 공통 부품 ─────────────────────────
def T(s, x, y, w, h, txt, st, a="l", anchor="t", ls=1.15, lsp=None, wrap=True, check=True, sa=0):
    return text(s, x, y, w, h, P(txt, st, a=a, ls=ls, lsp=lsp, sa=sa), anchor=anchor, wrap=wrap, check=check)


def title(s, txt):
    st = S(FH, 28, INK, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(txt, st, ls=1.05))
    _check_fit(P(txt, st, ls=1.05), 12.0, 1.02, label="title")


def foot(s, src, note=None):
    ps = [P([("Source  ", S(MB, 7.5, SL)), (src, S(FB, 8, SL))], ls=1.0)]
    if note:
        ps.append(P([("Note    ", S(MB, 7.5, SL)), (note, S(FB, 8, SL))], ls=1.0))
    text(s, L, 6.90, 7.85, 0.42, ps)


SECS = [("1", "진단", 4), ("2", "기회", 4), ("3", "실행", 5)]


def chrome(s, ex, src, note=None):
    """좌상단 EXHIBIT 번호 + 우상단 섹션·익스히빗 트래커 + 출처 각주."""
    sec, idx = ex.split(".")
    text(s, L, 0.265, 2.6, 0.22, P([("EXHIBIT  ", S(MO, 9, G, spc=1.8)), (ex, S(MB, 9, G, spc=1.0))]), wrap=False)
    segw, gp = 1.40, 0.10
    x0 = R - 3 * segw - 2 * gp
    for k, (n, nm, cnt) in enumerate(SECS):
        sx = x0 + k * (segw + gp)
        cur = n == sec
        line(s, sx, 0.25, sx + segw, 0.25, G if cur else BD, 2.0 if cur else 0.75)
        text(s, sx, 0.31, 0.95, 0.2, P([(n + "  ", S(MO, 8, G if cur else DL)), (nm, S(FH, 8.5, INK if cur else DL))]),
             wrap=False)
        tw, tg = 0.065, 0.05
        tx0 = sx + segw - cnt * tw - (cnt - 1) * tg
        for j in range(cnt):
            tx = tx0 + j * (tw + tg)
            if cur and j + 1 == int(idx):
                box(s, tx, 0.36, tw, tw, fill=G)
            elif cur and j + 1 < int(idx):
                box(s, tx, 0.36, tw, tw, fill=SL)
            elif cur:
                box(s, tx, 0.36, tw, tw, fill=W, line=DL, lw=0.5)
            else:
                box(s, tx, 0.36, tw, tw, fill=BD)
    foot(s, src, note)


def phead(s, x, y, w, tag, ttl, unit=None):
    """익스히빗 패널 머리: 잉크 헤어라인 + 하위 번호(1.2a) + 차트 제목 + 단위."""
    line(s, x, y, x + w, y, INK, 0.75)
    runs = [(tag + "   ", S(MB, 8, G, spc=0.6)), (ttl, S(FH, 10.5, INK))]
    if unit:
        runs.append(("   " + unit, S(FB, 9, SL)))
    text(s, x, y + 0.07, w, 0.24, P(runs))


def implication(s, x, y, w, h, body, head="IMPLICATION"):
    line(s, x, y, x + 0.45, y, G, 2.0)
    T(s, x, y + 0.09, w, 0.18, head, S(MO, 7.5, G, spc=1.6))
    T(s, x, y + 0.32, w, h - 0.32, body, S(FH, 11, INK), ls=1.3)


def crop(s, x, y, w, h, arm=0.17, c=G, lw=1.25):
    """시그니처 모티프 — 익스히빗 크롭 마크(주 증거 1개만 감싼다)."""
    for cx, cy, dx, dy in ((x, y, 1, 1), (x + w, y, -1, 1), (x, y + h, 1, -1), (x + w, y + h, -1, -1)):
        line(s, cx, cy, cx + dx * arm, cy, c, lw)
        line(s, cx, cy, cx, cy + dy * arm, c, lw)


def outline_text(tb, color, w):
    """로컬 헬퍼(kit 제안): 텍스트 윤곽선만(채움 없음)."""
    for rPr in tb._element.iter(qn("a:rPr")):
        for sf in rPr.findall(qn("a:solidFill")):
            rPr.remove(sf)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(w * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        rPr.insert(0, ln)
        rPr.insert(1, etree.Element(qn("a:noFill")))


def big(s, x_ink, baseline, txt, size, st_face, color, ink_l=0.07, spc=0):
    """거대 숫자: 잉크 좌단 x와 baseline y로 배치(정확 행간)."""
    em = size / 72.0
    return text(s, x_ink - ink_l * em, baseline - BASE_K * em, 9.0, em,
                P(txt, S(st_face, size, color, spc=spc), lsp=size), wrap=False, check=False)


def bracket_v(s, x, y1, y2, c, lw=1.0, tick=0.06, side=-1):
    line(s, x, y1, x, y2, c, lw)
    line(s, x, y1, x + side * tick, y1, c, lw)
    line(s, x, y2, x + side * tick, y2, c, lw)


def bracket_h(s, x1, x2, y, c, lw=1.0, tick=0.07, down=True):
    line(s, x1, y, x2, y, c, lw)
    d = tick if down else -tick
    line(s, x1, y, x1, y + d, c, lw)
    line(s, x2, y, x2, y + d, c, lw)


def chart_finish(ch):
    chart_fonts(ch, ea="Pretendard", latin="IBM Plex Sans")


NOTES = {}
EXH = [  # (번호, 답, 형식, 핵심 수치, 쪽)
    ("1.1", "가람 공장의 OEE는 선도 3사보다 14%p 낮다", "BIG NUMBER", "14%p", "05"),
    ("1.2", "OEE 격차는 6년 새 9%p에서 14%p로 벌어졌다", "LINE", "9→14%p", "06"),
    ("1.3", "산업기계 라인의 55%가 수작업·단절 단계다", "MEKKO", "55%", "07"),
    ("1.4", "격차가 가장 큰 역량은 데이터 플랫폼이다", "BAR TABLE", MINUS + "2.1점", "08"),
    ("2.1", "다섯 개 레버가 영업이익을 두 배로 키운다", "WATERFALL", "15,680억", "10"),
    ("2.2", "디지털 매출은 2030년 2조 4,000억이 된다", "COLUMN", "CAGR 37%", "11"),
    ("2.3", "쉽고 큰 세 건이 레버 효과의 46%를 만든다", "2×2 MATRIX", "2,880억", "12"),
    ("2.4", "생산 단계가 레버 효과의 36%를 만든다", "VALUE CHAIN", "2,240억", "13"),
    ("3.1", "투자의 40%는 스마트팩토리에 먼저 건다", "BAR", "4,800억", "15"),
    ("3.2", "2027년 6월까지 12개 공장을 연결한다", "ROADMAP", "2027.06", "16"),
    ("3.3", "CEO 직속 위원회가 분기마다 점검한다", "ORG CHART", "42명", "17"),
    ("3.4", "여덟 개 지표마다 책임 임원을 둔다", "SCORECARD", "8 KPI", "18"),
    ("3.5", "이사회가 오늘 결정할 일은 세 가지다", "DECISION", "3건", "19"),
]

# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(LO_COVER, notes="[01 표지 · 앤서 퍼스트] 표지에 덱의 답(목표 수치)을 거대 숫자로 놓고, 오른쪽 눈금자로 그 숫자를 "
                            "'플롯된 데이터'처럼 읽히게 한다. 교체할 때는 숫자·눈금(0~10%)·기준선(6.2%) 위치를 함께 바꾸고, "
                            "크롭 마크는 숫자 프레임에만 둔다.")
T(s, L, 0.42, 6.0, 0.2, "KARAM HEAVY INDUSTRIES  ·  DX 2030", S(MO, 8.5, G, spc=1.8), wrap=False)
T(s, L, 1.05, 3.7, 0.2, "ANSWER FIRST", S(MO, 8, G, spc=2.0), wrap=False)
fill_tf(s.shapes.title.text_frame, P("디지털 전환이\n2030년 영업이익률을\n9.8%까지 올린다", S(FH, 28, INK, spc=-0.8), ls=1.1))
sub = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE][0]
fill_tf(sub.text_frame, [P("가람중공업 DX 2030 전략 보고서", S(FH, 12, INK), ls=1.35),
                         P("1조 2,000억 투자 · 다섯 개 디지털 레버 · 세 개의 물결", S(FB, 11, SL), ls=1.35)])
meta = [("PREPARED FOR", "가람중공업 이사회"), ("PREPARED BY", "DX 전략 TF"), ("DATE", "2026.11.28"),
        ("DOCUMENT", "KR-DX-2026-11 · v1.0")]
for k, (a_, b_) in enumerate(meta):
    yy = 4.62 + k * 0.46
    line(s, L, yy, L + 3.80, yy, INK if k == 0 else BD, 0.75)
    T(s, L, yy + 0.16, 1.3, 0.18, a_, S(MO, 7, SL, spc=1.0), wrap=False)
    T(s, L + 1.35, yy + 0.11, 2.45, 0.26, b_, S(FB, 10.5, INK))
line(s, L, 4.62 + 4 * 0.46, L + 3.80, 4.62 + 4 * 0.46, BD, 0.75)
T(s, L, 6.92, 6.0, 0.18, "가람중공업 · 2026.11.28 · Confidential — 이사회 보고용", S(MO, 7.5, SL), wrap=False)
# 익스히빗 프레임 + 거대 숫자(눈금자에 플롯)
FX0, FY0, FX1, FY1 = col(4), 0.98, R, 6.55
crop(s, FX0, FY0, FX1 - FX0, FY1 - FY0, arm=0.24, lw=1.5)
SZ = 310
EM = SZ / 72.0
Y0 = 5.55
U = 0.71 * EM / 9.8
AX = 5.40
T(s, AX, 1.22, 4.0, 0.2, "EXHIBIT 0.0", S(MO, 8, G, spc=1.8), wrap=False)
T(s, AX, 1.45, 5.0, 0.3, "영업이익률 목표, FY2030E", S(FH, 12, INK))
T(s, AX, 1.75, 5.0, 0.24, "연결 기준 · FY2025 실적 6.2% → FY2030E 9.8%", S(FB, 9.5, SL))
line(s, AX, Y0, AX, Y0 - 10 * U, SL, 0.75)
for k in range(11):
    tl = 0.10 if k % 5 == 0 else 0.05
    line(s, AX - tl, Y0 - k * U, AX, Y0 - k * U, SL, 0.75)
for k, lab in ((0, "0"), (5, "5"), (10, "10%")):
    T(s, AX - 0.62, Y0 - k * U - 0.08, 0.48, 0.16, lab, S(MO, 7, SL), a="r", wrap=False)
y62, y98 = Y0 - 6.2 * U, Y0 - 9.8 * U
line(s, AX, y62, AX, y98, G, 3.0)
T(s, AX - 0.70, (y62 + y98) / 2 - 0.11, 0.62, 0.22, "+3.6%p", S(FH, 10.5, G), a="r", wrap=False)
big(s, AX + 0.35, Y0, "9.8", SZ, FL, G, ink_l=0.077)
T(s, 11.52, y98 - 0.16, 1.1, 1.0, "%", S(FL, 64, SL), wrap=False, check=False)
line(s, AX, y62, 12.45, y62, SL, 0.75, dash="dash")
T(s, 11.55, y62 - 0.24, 0.9, 0.18, "FY2025  6.2%", S(MO, 7.5, SL), a="r", wrap=False)
T(s, AX, Y0 + 0.16, 6.9, 0.2, "영업이익률(연결)  ·  점선 = FY2025 실적 6.2%  ·  눈금 1%p", S(MO, 7.5, SL), wrap=False)
T(s, AX, Y0 + 0.40, 6.9, 0.4, "다섯 개 디지털 레버와 매출 성장이 3.6%p를 만든다 — 근거는 EXHIBIT 2.1", S(FB, 9.5, INK))

# ═════════════════════════ 02 요약 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 요약 원형. 왼쪽 세 행은 '섹션 — 답 — 근거 익스히빗' 순서이며, 근거 열의 EX 번호와 "
                         "쪽은 실제 익스히빗과 일치해야 한다. 오른쪽 색면 패널에는 지배 메시지 한 문장과 이사회 요청만 둔다.")
title(s, "디지털 전환은 1조 2,000억 투자로 2030년 영업이익률을 6.2%에서 9.8%로 끌어올린다")
chrome(s, "0.1", "가람중공업 DX 2030 재무 모델(2026.11), DX 전략 TF 분석", "근거 열의 EX 번호·쪽은 이 덱의 익스히빗을 가리킨다")
LW8 = span(8)
line(s, L, 1.85, L + LW8, 1.85, INK, 0.75)
for xx, lab in ((L, "SECTION"), (L + 1.25, "ANSWER"), (L + 6.30, "EVIDENCE")):
    T(s, xx, 1.92, 1.5, 0.16, lab, S(MO, 7, SL, spc=1.4), wrap=False)
rows = [("1", "진단", "공장은 선도 기업보다 14%p 덜 돌고, 매출 가중 라인의 46.5%가 아직 수작업 단계다",
         "OEE 71% vs 선도 3사 85% · 격차 6년 새 9%p → 14%p · 데이터 플랫폼 역량 격차 2.1점", "EX 1.1 · 1.3", "p.05 · p.07", "14%p"),
        ("2", "기회", "디지털 레버 다섯 개가 2030년 영업이익에 5,760억을 더한다",
         "영업이익 7,750억 → 1조 5,680억 · 디지털 매출 비중 4.0% → 15.0% · 1차 착수 3건이 레버 효과의 46%",
         "EX 2.1 · 2.2", "p.10 · p.11", "+5,760억"),
        ("3", "실행", "5년간 1조 2,000억을 세 물결로 나눠 투자하고, 공장 데이터부터 연결한다",
         "스마트팩토리 40% 우선 · 2027.06까지 12개 공장 연결 · CEO 직속 DX 위원회가 분기 점검", "EX 3.1 · 3.2", "p.15 · p.16", "1.2조")]
for k, (n, nm, msg, sup, ev, pg, kv) in enumerate(rows):
    yy = 2.20 + k * 1.42
    T(s, L, yy + 0.06, 0.6, 0.62, n, S(FL, 40, G), wrap=False, check=False)
    T(s, L + 0.55, yy + 0.30, 0.65, 0.24, nm, S(FH, 11, INK), wrap=False)
    T(s, L + 1.25, yy + 0.14, 4.85, 0.75, msg, S(FH, 15, INK, spc=-0.2), ls=1.2)
    T(s, L + 1.25, yy + 0.90, 4.85, 0.46, sup, S(FB, 9, SL), ls=1.3)
    T(s, L + 6.30, yy + 0.16, 1.63, 0.2, "→ " + ev, S(MB, 9, G), wrap=False)
    T(s, L + 6.30, yy + 0.40, 1.63, 0.18, pg, S(MO, 8, SL), wrap=False)
    T(s, L + 6.30, yy + 0.72, 1.63, 0.45, kv, S(FL, 22, INK, spc=-0.5), a="r", wrap=False)
    line(s, L, yy + 1.42, L + LW8, yy + 1.42, INK if k == 2 else BD, 0.75)
PX0 = col(8)
box(s, PX0, 1.85, span(4), 4.61, fill=SF)
T(s, PX0 + 0.24, 2.07, 3.4, 0.18, "GOVERNING THOUGHT", S(MO, 7.5, G, spc=1.6))
T(s, PX0 + 0.24, 2.35, 3.40, 1.30, "공장 데이터를 먼저 연결하면, 영업이익은 5년 안에 두 배가 된다.", S(FH, 18, INK, spc=-0.4), ls=1.22)
T(s, PX0 + 0.24, 3.80, 3.0, 0.16, "영업이익률 (%)", S(MO, 7, SL, spc=0.8))
by0, bsc = 5.42, 0.125
for xx, v, c, lab in ((PX0 + 0.40, 6.2, SL, "FY2025"), (PX0 + 1.55, 9.8, G, "FY2030E")):
    box(s, xx, by0 - v * bsc, 0.62, v * bsc, fill=c)
    T(s, xx - 0.2, by0 - v * bsc - 0.30, 1.02, 0.26, f"{v}%", S(FH, 12, INK), a="c", wrap=False)
    T(s, xx - 0.2, by0 + 0.06, 1.02, 0.16, lab, S(MO, 7, SL), a="c", wrap=False)
line(s, PX0 + 0.24, by0, PX0 + 2.55, by0, SL, 0.75)
line(s, PX0 + 1.02, by0 - 6.2 * bsc, PX0 + 1.55, by0 - 6.2 * bsc, SL, 0.75, dash="sysdash")
bracket_v(s, PX0 + 2.32, by0 - 9.8 * bsc, by0 - 6.2 * bsc, G, 1.0, side=-1)
T(s, PX0 + 2.42, by0 - 8.0 * bsc - 0.13, 1.2, 0.26, "+3.6%p", S(FH, 12, G), wrap=False)
line(s, PX0 + 0.24, 5.78, PX0 + span(4) - 0.24, 5.78, BD, 0.75)
T(s, PX0 + 0.24, 5.88, 3.4, 0.16, "DECISION REQUESTED", S(MO, 7.5, G, spc=1.6))
T(s, PX0 + 0.24, 6.08, 3.4, 0.26, "투자 한도 1조 2,000억 승인  → EX 3.5", S(FH, 10.5, INK))

# ═════════════════════════ 03 익스히빗 색인 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 목차 대신 익스히빗 색인을 쓴다. 섹션 행(색면)마다 그 섹션의 질문을, 익스히빗 행마다 "
                         "결론·형식·핵심 수치·쪽을 적는다. 슬라이드를 빼거나 더하면 번호와 쪽을 함께 고친다.")
title(s, "이 보고서는 세 개의 질문에 열세 개의 익스히빗으로 답한다")
chrome(s, "0.2", "DX 전략 TF 작성(2026.11)", "형식 열은 익스히빗의 차트·다이어그램 종류")
cw = [0.95, 6.35, 1.75, 2.15, 0.80]
secrows = {0: ("1", "진단 — 가람의 공장은 왜 선도 기업보다 덜 도는가", "04"),
           5: ("2", "기회 — 디지털 레버 다섯 개로 영업이익을 얼마나 늘리는가", "09"),
           10: ("3", "실행 — 1조 2,000억을 어디에, 어떤 순서로 투자하는가", "14")}
order = []
ei = 0
for r in range(16):
    if r in secrows:
        order.append(("S", secrows[r]))
    else:
        order.append(("E", EXH[ei]))
        ei += 1
rh = [0.34] + [0.34 if t == "S" else 0.255 for t, _ in order]
tb = Table(s, L, 1.80, cw, rh)
for c, lab in enumerate(["EXHIBIT", "답 — 각 익스히빗이 보여 주는 결론", "형식", "핵심 수치", "쪽"]):
    tb.cell(0, c, P(lab, S(MO, 7, SL, spc=1.0), a="r" if c >= 3 else "l"))
    tb.border(0, c, "B", INK, 0.75)
for r, (t, d) in enumerate(order, start=1):
    if t == "S":
        n, q, pg = d
        for c in range(5):
            tb.fill(r, c, SF)
        tb.cell(r, 0, P(n, S(MB, 9.5, G)))
        tb.cell(r, 1, P(q, S(FH, 10.5, INK)))
        tb.cell(r, 4, P(pg, S(MO, 8.5, INK), a="r"))
    else:
        ex, hd, ty, kv, pg = d
        tb.cell(r, 0, P(ex, S(MO, 9.5, G)))
        tb.cell(r, 1, P(hd, S(FB, 10, INK)))
        tb.cell(r, 2, P(ty, S(MO, 7, SL, spc=0.8)))
        tb.cell(r, 3, P(kv, S(FH, 10, G if ex == "2.1" else INK), a="r"))
        tb.cell(r, 4, P(pg, S(MO, 8.5, SL), a="r"))
        tb.hline(r, BD, 0.5)
tb.finalize()


# ═════════════════════════ 간지 ═════════════════════════
def divider(n, name, q, exs, note):
    s = D.slide(LO_DIV, notes=note)
    fill_tf(s.shapes.title.text_frame, P(name, S(FH, 40, INK, spc=-1.2), ls=1.0))
    body = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    fill_tf(body.text_frame, P(q, S(FH, 19, INK, spc=-0.3), ls=1.3))
    _check_fit(P(q, S(FH, 19, INK), ls=1.3), span(4), 1.60, label="div-q")
    T(s, col(8), 0.98, 3.8, 0.2, f"SECTION {n} / 3", S(MO, 8.5, G, spc=2.0), wrap=False)
    SZn = 760
    tb_ = big(s, 1.15, 8.40, str(n), SZn, FH, G, ink_l=0.07)
    outline_text(tb_, G, 1.5)
    crop(s, L, 0.80, col(7) - 0.25 - L, 5.75, arm=0.26, lw=1.5)
    yy = 4.05
    line(s, col(8), yy, R, yy, INK, 0.75)
    T(s, col(8), yy + 0.09, 3.8, 0.16, "EXHIBITS IN THIS SECTION", S(MO, 7, SL, spc=1.4))
    for k, (ex, t, pg) in enumerate(exs):
        ry = yy + 0.36 + k * 0.42
        T(s, col(8), ry + 0.11, 0.5, 0.2, ex, S(MB, 8.5, G), wrap=False)
        T(s, col(8) + 0.55, ry + 0.08, 2.75, 0.26, t, S(FB, 10, INK))
        T(s, R - 0.45, ry + 0.11, 0.45, 0.2, pg, S(MO, 8, SL), a="r", wrap=False)
        line(s, col(8), ry + 0.42, R, ry + 0.42, BD, 0.5)
    return s


divider(1, "진단", "가람의 공장은 왜 선도 기업보다 14%p 덜 도는가",
        [("1.1", "OEE 격차 14%p", "05"), ("1.2", "격차 확대 9%p → 14%p", "06"), ("1.3", "라인 성숙도 메코", "07"),
         ("1.4", "역량 격차 표", "08")],
        "[03 간지 · 섹션 색면] 색면 위에 12열 흰 헤어라인이 깔린 간지. 거대 윤곽 숫자는 크롭 프레임을 뚫고 아래로 잘려 나가게 둔다. "
        "제목·질문은 플레이스홀더, 오른쪽 목록은 이 섹션의 익스히빗 번호·제목·쪽이다.")

# ═════════════════════════ 05 1.1 거대 숫자 ═════════════════════════
s = D.slide(LO_SHOW, notes="[04 쇼피스 · 빈 화면] 임팩트 원형 — 결론 수치 하나를 340pt로 크롭 프레임 안에 두고, 오른쪽에 답 문장과 "
                           "근거 행 3개를 둔다. 숫자를 바꾸면 하단 격차 막대(0~100% 축)의 길이와 녹색 브래킷 위치도 같이 바꾼다.")
chrome(s, "1.1", "가람중공업 설비 데이터(2025, 12개 공장), 선도 3사는 공개 지속가능경영보고서 기반 추정(가상)",
       "OEE = 가동률 × 성능 × 품질. 공장별 생산량 가중평균")
crop(s, L, 1.30, 8.45 - L, 3.95, arm=0.22, lw=1.5)
T(s, L + 0.25, 1.36, 4.0, 0.18, "FIG 1.1 — OEE GAP, 2025", S(MO, 7.5, SL, spc=1.4), wrap=False)
NB = 4.95
big(s, 0.95, NB, "14", 340, FL, INK, ink_l=0.062, spc=-6)
big(s, 6.12, NB, "%p", 92, FH, G, ink_l=0.05)
T(s, L, 5.33, 7.8, 0.22, "설비종합효율(OEE) 격차, 2025년 — 가람중공업 12개 공장 가중평균 71% vs 선도 3사 평균 85%", S(FB, 9, SL))
gx0, gsc = L + 1.45, (8.35 - L - 1.45)
for k, (lab, v, c) in enumerate((("선도 3사 평균", 85, INK), ("가람중공업", 71, SL))):
    yy = 5.78 + k * 0.30
    T(s, L, yy - 0.04, 1.4, 0.22, lab, S(FH if k else FB, 9, INK), wrap=False)
    box(s, gx0, yy, gsc * v / 100, 0.15, fill=c)
    T(s, gx0 + gsc * v / 100 + 0.06, yy - 0.03, 0.6, 0.2, f"{v}%", S(FH, 9, INK), wrap=False)
line(s, gx0, 5.70, gx0, 6.30, SL, 0.75)
bracket_h(s, gx0 + gsc * 0.71, gx0 + gsc * 0.85, 6.36, G, 1.25, tick=0.07, down=False)
T(s, gx0 + gsc * 0.71, 6.40, gsc * 0.14, 0.2, "14%p", S(FH, 9, G), a="c", wrap=False)
RX, RW = col(8), span(4)
T(s, RX, 1.30, 3.0, 0.18, "ANSWER", S(MO, 8, G, spc=2.0))
T(s, RX, 1.58, RW, 1.0, "가람의 공장은 선도 기업보다 14%p 덜 돌아간다", S(FH, 22, INK, spc=-0.5), ls=1.18)
T(s, RX, 2.72, RW, 1.40, "설비종합효율(OEE)은 가동률·성능·품질을 곱한 값이다. 가람 12개 공장의 가중평균은 71%, 선도 3사 평균은 85%다. "
                         "OEE 1%p는 연간 영업이익 160억에 해당한다.", S(FB, 10.5, SL), ls=1.45)
facts = [("격차를 메우면 2030E 영업이익", "+2,240억", G, "→ EX 2.1 · p.10"),
         ("격차 중 비계획 정지 몫", "6%p", INK, "→ EX 1.2 · p.06"),
         ("선도 수준 도달 목표", "2030E", INK, "→ EX 3.4 · p.18")]
for k, (lab, v, c, ref) in enumerate(facts):
    yy = 4.30 + k * 0.78
    line(s, RX, yy, R, yy, INK if k == 0 else BD, 0.75)
    T(s, RX, yy + 0.12, 2.1, 0.22, lab, S(FB, 9.5, INK))
    T(s, RX, yy + 0.42, 2.1, 0.18, ref, S(MO, 7.5, SL), wrap=False)
    T(s, RX + 2.0, yy + 0.08, RW - 2.0, 0.5, v, S(FL, 26, c, spc=-0.6), a="r", wrap=False)

# ═════════════════════════ 06 1.2 라인 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 추세 원형 — 네이티브 꺾은선(데이터 편집 가능) + 끝점 직접 라벨 + 격차 브래킷, 오른쪽은 "
                         "격차 분해 막대와 시사점. 데이터를 바꾸면 끝 라벨과 브래킷 y좌표를 차트 값에 맞춰 옮긴다.")
title(s, "선도 기업과의 OEE 격차는 6년 새 9%p에서 14%p로 벌어졌다")
chrome(s, "1.2", "가람중공업 설비 데이터(2019–2025), 선도 3사 공개자료 기반 추정(가상), 국내 동종 6개사 평균",
       "세로축은 50%부터 표시. 12개 공장 생산량 가중평균")
phead(s, L, 1.85, span(8), "1.2a", "설비종합효율(OEE) 추이, 2019–2025", "(%)")
yrs = ["2019", "2020", "2021", "2022", "2023", "2024", "2025"]
karam = [68, 66, 69, 70, 70, 71, 71]
lead = [77, 77, 79, 81, 82, 84, 85]
peer = [70, 68, 70, 71, 72, 72, 73]
cd = CategoryChartData()
cd.categories = yrs
cd.add_series("선도 3사 평균", lead)
cd.add_series("국내 동종 평균", peer)
cd.add_series("가람중공업", karam)
cx, cy, cwd, chh = L, 2.20, span(8), 4.38
plot = (0.06, 0.04, 0.80, 0.86)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx), E(cy), E(cwd), E(chh), cd).chart
chart_base(ch, 9, SL, face=FB, plot_layout=plot)
axis_style(ch.value_axis, SL, 8, face="mono")
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale, ch.value_axis.major_unit = 50, 90, 10
ch.value_axis.tick_labels.number_format = '0'
ch.value_axis.tick_labels.number_format_is_linked = False
axis_style(ch.category_axis, SL, 9, line=SL, face=FB)
for cb in ch._chartSpace.iter(qn("c:crossBetween")):
    cb.set("val", "between")
for sr, (c, wdt, dash) in zip(ch.plots[0].series, [(INK, 1.5, False), (DL, 1.25, True), (G, 2.5, False)]):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(c)
    sr.format.line.width = Pt(wdt)
    if dash:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    pt = sr.points[6]
    pt.marker.style = XL_MARKER_STYLE.CIRCLE
    pt.marker.size = 6
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(c)
    pt.marker.format.line.color.rgb = rgb(c)
chart_finish(ch)
cc, _, vy, (PXa, PYa, PWa, PHa) = bar_geom(cx, cy, cwd, chh, plot, 7, 0, 90, vmin=50)
ex_ = cc(6) + 0.16
T(s, ex_, vy(85) - 0.11, 1.4, 0.2, "선도 3사 평균 85%", S(FH, 9, INK), wrap=False)
T(s, ex_, vy(73) - 0.21, 1.4, 0.2, "국내 동종 평균 73%", S(FB, 9, SL), wrap=False)
T(s, ex_, vy(71) - 0.01, 1.4, 0.2, "가람중공업 71%", S(FH, 9, G), wrap=False)
bracket_v(s, cc(0) + 0.12, vy(77), vy(68), SL, 0.75, side=-1)
T(s, cc(0) + 0.18, (vy(77) + vy(68)) / 2 - 0.11, 0.6, 0.22, "9%p", S(FH, 10, SL), wrap=False)
bracket_v(s, cc(6) - 0.14, vy(85), vy(71), G, 1.25, side=1)
T(s, cc(6) - 0.92, (vy(85) + vy(71)) / 2 - 0.15, 0.72, 0.3, "14%p", S(FH, 14, G), a="r", wrap=False)
T(s, cc(1) - 0.35, vy(66) + 0.08, 0.9, 0.16, "2020 감산", S(MO, 7, DL), wrap=False)
RX, RW = col(8), span(4)
phead(s, RX, 1.85, RW, "1.2b", "격차 14%p의 분해", "(%p, 2025)")
T(s, RX + 0.05, 2.24, 2.0, 0.16, "합계 14%p", S(MO, 7.5, SL), wrap=False)
bu, by_ = 0.19, 2.48
segs = [("비계획 정지", 6, SL, W, "설비 고장·자재 대기 — 예지정비로 대응"),
        ("속도 손실", 5, DL, INK, "설계 속도 대비 저속 운전 — 공정 데이터 연결"),
        ("품질 손실", 3, BD, INK, "재작업·불량 — AI 품질검사")]
for nm, v, c, tc, desc in segs:
    box(s, RX + 0.05, by_, 0.62, v * bu, fill=c, line=W, lw=1.0,
        paras=P(str(v), S(FH, 11, tc), a="c"), anchor="m", inset=0)
    text(s, RX + 0.85, by_ + 0.02, RW - 0.85, 0.5,
         [P([(nm + "  ", S(FH, 10.5, INK)), (f"{v}%p", S(FH, 10.5, INK))], ls=1.1),
          P(desc, S(FB, 8.5, SL), ls=1.2)])
    by_ += v * bu
implication(s, RX, 5.42, RW, 1.20, "격차의 43%가 비계획 정지에서 나온다. 예지정비가 첫 번째 레버다.")

# ═════════════════════════ 07 1.3 메코 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 마리메코 원형 — 막대 폭 = 사업부 매출 비중, 높이 = 성숙도 단계 비중, 결론 세그먼트 1개만 "
                         "녹색. 도형으로 그렸으므로 값을 바꿀 때 폭(x)·높이(y)·라벨을 같이 계산해 옮긴다. 오른쪽은 전사 가중평균 막대.")
title(s, "매출의 40%를 내는 산업기계 라인의 55%가 아직 수작업·단절 단계에 머문다")
chrome(s, "1.3", "가람중공업 라인 디지털 성숙도 진단(2026.09, 214개 라인 전수)",
       "폭 = 사업부 매출 비중(2025, 합계 12.5조 원), 높이 = 라인 수 기준 단계 비중, 1.3b = 매출 가중평균")
phead(s, L, 1.85, span(9), "1.3a", "사업부별 매출 × 라인 디지털 성숙도", "(%, 2025)")
MX, MW, MY, MH = 1.20, 7.30, 2.66, 3.26
BU = [("산업기계", "5.0조 · 40%", 40, [55, 35, 10]), ("소재", "3.75조 · 30%", 30, [40, 40, 20]),
      ("부품", "2.5조 · 20%", 20, [30, 45, 25]), ("에너지설비", "1.25조 · 10%", 10, [65, 30, 5])]
LVC = [SL, DL, BD]
xx = MX
cum = 0
for bi, (nm, rv, wpct, lv) in enumerate(BU):
    bw_ = MW * wpct / 100
    T(s, xx + 0.03, 2.22, bw_, 0.2, nm, S(FH, 9.5, INK), wrap=False)
    T(s, xx + 0.03, 2.42, bw_, 0.18, rv, S(MO, 7, SL), wrap=False)
    yb = MY + MH
    for li, v in enumerate(lv):
        hh = MH * v / 100
        c = G if (bi == 0 and li == 0) else LVC[li]
        tc = W if c in (G, SL) else INK
        box(s, xx, yb - hh, bw_, hh, fill=c, line=W, lw=1.0)
        T(s, xx, yb - hh / 2 - 0.1, bw_, 0.2, f"{v}%", S(FH, 10 if hh > 0.3 else 7.5, tc), a="c", anchor="m", check=False)
        yb -= hh
    T(s, xx - 0.3, MY + MH + 0.16, 0.6, 0.16, str(cum), S(MO, 7, SL), a="c", wrap=False)
    cum += wpct
    xx += bw_
T(s, xx - 0.3, MY + MH + 0.16, 0.6, 0.16, "100%", S(MO, 7, SL), a="c", wrap=False)
for v, lab in ((0, "0"), (50, "50"), (100, "100%")):
    T(s, 0.54, MY + MH * (1 - v / 100) - 0.08, 0.46, 0.16, lab, S(MO, 7, SL), a="r", wrap=False)
T(s, MX, MY + MH + 0.40, 6.0, 0.18, "가로 = 사업부 매출 비중(누적 %) · 세로 = 성숙도 단계별 라인 비중", S(FB, 8, SL), wrap=False)
lastx = MX + MW + 0.22
ly = MY + MH
for li, (code, nm) in enumerate((("L1–2", "수작업·단절"), ("L3", "부분 연결"), ("L4–5", "데이터 기반"))):
    hh = MH * BU[3][3][li] / 100
    cyy = ly - hh / 2
    text(s, lastx, cyy - 0.16, 1.0, 0.32, [P(code, S(MB, 7.5, INK), ls=1.0), P(nm, S(FB, 8, SL), ls=1.0)])
    ly -= hh
crop(s, MX - 0.12, MY - 0.12, MW + 0.24, MH + 0.24, arm=0.16)
RX, RW = col(9), span(3)
phead(s, RX, 1.85, RW, "1.3b", "전사 가중평균", "(%, 매출 가중)")
tot = [46.5, 38.0, 15.5]
yb = MY + MH
for li, (v, code, nm) in enumerate(zip(tot, ("L1–2", "L3", "L4–5"), ("수작업·단절", "부분 연결", "데이터 기반"))):
    hh = MH * v / 100
    box(s, RX + 0.05, yb - hh, 0.55, hh, fill=LVC[li], line=W, lw=1.0)
    text(s, RX + 0.75, yb - hh / 2 - 0.25, RW - 0.75, 0.5,
         [P(f"{v}%", S(FL, 18, INK, spc=-0.4), ls=1.0), P(f"{code} {nm}", S(FB, 8.5, SL), ls=1.1)])
    yb -= hh
T(s, RX, MY + MH + 0.10, RW, 0.4, "L4–5 비중 15.5% → 2030E 60%  (EX 3.4)", S(MB, 7.5, G), ls=1.2)

# ═════════════════════════ 08 1.4 역량 표 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 막대 내장 표 원형 — 네이티브 표의 셀 값 위에 0~5점 막대를 겹친다. 값을 바꾸면 막대 폭"
                         "(점수/5 × 1.95in)도 바꾼다. 결론 행 1개만 색면 + 녹색 격차 값으로 강조한다.")
title(s, "여섯 개 디지털 역량 모두 선도 기업에 뒤지며, 격차가 가장 큰 곳은 데이터 플랫폼(2.1점)이다")
chrome(s, "1.4", "DX 성숙도 진단 인터뷰(임원 24명·현장 리더 61명), 선도 3사 벤치마크(가상)",
       "5점 척도(1.0 기초 – 5.0 선도). 평균은 6개 역량 단순평균")
caps = [("설비 데이터 수집", 2.8, 4.3, "12개 공장 중 5곳만 PLC 데이터를 실시간 수집"),
        ("데이터 플랫폼·통합", 1.9, 4.0, "MES 4종·ERP 2종이 분리돼 공장 간 비교 불가"),
        ("예측 분석·AI", 1.6, 3.6, "운영 중인 AI 모델 3건, 모두 파일럿 단계"),
        ("공급망 가시성", 2.4, 3.9, "2차 협력사 재고 가시성 0%, 조달 리드타임 46일"),
        ("디지털 서비스 상품화", 1.5, 3.4, "원격관제 계약 설비 8%, 과금 모델 부재"),
        ("디지털 인재·조직", 2.4, 3.6, "데이터·AI 인력 180명, 매출 1조 원당 14명")]
cw = [2.45, 2.75, 2.75, 1.05, 3.00]
rh = [0.42] + [0.56] * 6 + [0.46]
tb = Table(s, L, 1.85, cw, rh)
for c, lab in enumerate(["역량", "가람중공업", "선도 3사 평균", "격차", "핵심 증상"]):
    tb.fill(0, c, SF)
    tb.cell(0, c, P(lab, S(FH, 9.5, SL), a="r" if c == 3 else "l"))
    tb.border(0, c, "B", INK, 0.75)
allrows = caps + [("평균 (6개 역량)", 2.1, 3.8, "선도 3사 대비 55% 수준")]
for r, (nm, a_, b_, sym) in enumerate(allrows, start=1):
    gap = round(b_ - a_, 1)
    hi = nm.startswith("데이터 플랫폼")
    last = r == len(allrows)
    tb.cell(r, 0, P(nm, S(FH, 10.5, INK)))
    tb.cell(r, 1, P(f"{a_:.1f}", S(FH, 10.5, INK), a="r"), mr=0.12)
    tb.cell(r, 2, P(f"{b_:.1f}", S(FH if last else FB, 10.5, INK), a="r"), mr=0.12)
    tb.cell(r, 3, P(f"{MINUS}{gap:.1f}", S(FH, 11, G if hi else INK), a="r"), mr=0.10)
    tb.cell(r, 4, P(sym, S(FB, 9, SL), ls=1.15))
    if hi:
        for c in range(5):
            tb.fill(r, c, SF)
    if last:
        tb.hline(r, INK, 0.75, side="T")
    else:
        tb.hline(r, BD, 0.75)
    for c, v, colr in ((1, a_, SL), (2, b_, DL)):
        x_, y_, w_, h_ = tb.cell_xy(r, c)
        box(s, x_ + 0.10, y_ + h_ / 2 - 0.065, 1.95 * v / 5, 0.13, fill=colr)
        line(s, x_ + 0.10 + 1.95, y_ + h_ / 2 - 0.10, x_ + 0.10 + 1.95, y_ + h_ / 2 + 0.10, BD, 0.5)
tb.finalize()
ly = 1.85 + sum(rh) + 0.14
box(s, L, ly + 0.03, 0.22, 0.09, fill=SL)
T(s, L + 0.28, ly - 0.02, 1.2, 0.18, "가람중공업", S(FB, 8, SL), wrap=False)
box(s, L + 1.25, ly + 0.03, 0.22, 0.09, fill=DL)
T(s, L + 1.53, ly - 0.02, 1.3, 0.18, "선도 3사 평균", S(FB, 8, SL), wrap=False)
T(s, L + 2.75, ly - 0.01, 4.5, 0.18, "막대 끝 세로선 = 5.0점(최고)", S(MO, 7, SL), wrap=False)

# ═════════════════════════ 09 간지 2 ═════════════════════════
divider(2, "기회", "디지털 레버 다섯 개로 영업이익을 얼마나 늘릴 수 있는가",
        [("2.1", "영업이익 브리지 7,750 → 15,680억", "10"), ("2.2", "디지털 매출 2조 4,000억", "11"),
         ("2.3", "이니셔티브 우선순위 2×2", "12"), ("2.4", "가치사슬별 효과", "13")],
        "[03 간지 · 섹션 색면] 두 번째 섹션 간지. 숫자 크기·위치는 고정하고 숫자만 바꾼다. 오른쪽 목록의 쪽 번호는 실제 슬라이드 순서와 맞춘다.")

# ═════════════════════════ 10 2.1 히어로 워터폴 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 히어로 워터폴 — 네이티브 누적 막대(투명 기준 계열) 전폭. 합계는 잉크, 비디지털 증가는 "
                         "연회색, 디지털 레버는 회색, 최대 레버 1개만 녹색, 감소는 흰 채움 + 윤곽. 값을 바꾸면 기준 계열·값 라벨·점선 "
                         "커넥터·브래킷을 bar_geom으로 다시 계산한다.")
title(s, "다섯 개 디지털 레버가 2030년 영업이익을 7,750억에서 1조 5,680억으로 두 배 넘게 키운다")
chrome(s, "2.1", "DX 2030 재무 모델(2026.11). 레버별 효과는 파일럿 2개 공장 실측치를 12개 공장으로 확장 추정",
       "단위 억 원. 매출 성장 효과 = 매출 증가분 3조 5,000억 × 2025년 이익률 6.2%. %p는 2030E 매출 16.0조 원 대비")
wcat = ["2025 영업이익", "매출 성장 효과", "스마트팩토리", "예지정비", "공급망 디지털화", "디지털 서비스", "디지털 운영비", "2030E 영업이익"]
base = [0, 7750, 9920, 12160, 13120, 14400, 15680, 0]
vis = [7750, 2170, 2240, 960, 1280, 1760, 480, 15680]
cd = CategoryChartData()
cd.categories = wcat
cd.add_series("기준", base)
cd.add_series("값", vis)
cx, cy, cwd, chh = L, 1.85, 12.0, 4.10
plot = (0.02, 0.12, 0.96, 0.88)
VMAX = 18500
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(cx), E(cy), E(cwd), E(chh), cd).chart
chart_base(ch, 9, SL, face=FB, plot_layout=plot)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, VMAX
axis_style(ch.category_axis, SL, 9, line=SL, face=FB)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
pl = ch.plots[0]
pl.gap_width, pl.overlap = 50, 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
wcol = [INK, BD, G, DL, DL, DL, None, INK]
for i, c in enumerate(wcol):
    if c is None:
        fill_of(sv.points[i].format, W, line=SL, lw=0.75)
    else:
        fill_of(sv.points[i].format, c)
chart_finish(ch)
cc, bw, vy, (PXw, PYw, PWw, PHw) = bar_geom(cx, cy, cwd, chh, plot, 8, 50, VMAX)
lvl = [7750, 9920, 12160, 13120, 14400, 16160, 15680]
for i in range(7):
    line(s, cc(i) + bw / 2, vy(lvl[i]), cc(i + 1) - bw / 2, vy(lvl[i]), SL, 0.75, dash="sysdash")
vlab = ["7,750", "+2,170", "+2,240", "+960", "+1,280", "+1,760", MINUS + "480", "15,680"]
for i, lab in enumerate(vlab):
    top = base[i] + vis[i]
    c = G if i == 2 else INK
    T(s, cc(i) - 0.7, vy(top) - 0.30, 1.4, 0.26, lab, S(FH, 12 if i in (0, 7) else 11, c), a="c", wrap=False)
sub2 = ["영업이익률 6.2%", "규모 효과", "+1.4%p", "+0.6%p", "+0.8%p", "+1.1%p", MINUS + "0.3%p", "영업이익률 9.8%"]
for i in range(8):
    text(s, cc(i) - 0.72, PYw + PHw + 0.07, 1.44, 0.46,
         [P(wcat[i], S(FH, 9.5, G if i == 2 else INK), a="c", ls=1.0),
          P(sub2[i], S(MO, 7.5, G if i in (0, 7) else SL), a="c", ls=1.0)])
by = vy(16160) - 0.40
bracket_h(s, cc(2) - bw / 2, cc(6) + bw / 2, by, G, 1.0, tick=0.08, down=True)
T(s, cc(2) - bw / 2, by - 0.30, cc(6) - cc(2) + bw, 0.24,
  "디지털 레버 순효과 +5,760억  ·  증가분 7,930억의 73%", S(FH, 10.5, G), a="c", wrap=False)
T(s, cc(2) + bw / 2 + 0.06, vy(12160) + 0.06, 1.15, 0.36, "OEE 71→85%\n1%p = 160억", S(MO, 7, SL), ls=1.1,
  check=False)
crop(s, L - 0.10, by - 0.42, 12.2, PYw + PHw + 0.62 - (by - 0.42), arm=0.20)

# ═════════════════════════ 11 2.2 디지털 매출 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 성장 막대 원형 — 실적 회색, 기준연도 진회색, 전망 연회색, 목표연도 녹색. CAGR 브래킷과 "
                         "비중 행은 도형이므로 값이 바뀌면 bar_geom으로 위치를 다시 잡는다. 오른쪽 분해 막대는 녹색 막대와 같은 높이다.")
title(s, "디지털 서비스 매출은 연 37%씩 늘어 2030년 2조 4,000억, 전사 매출의 15%가 된다")
chrome(s, "2.2", "가람중공업 사업보고서(2021–2025), DX 2030 재무 모델(2026–2030E)",
       "디지털 매출 = 원격관제·예지정비·성능보증·데이터 라이선스. 비중은 연결 매출 대비")
phead(s, L, 1.85, span(8), "2.2a", "디지털 서비스 매출, 2021–2030E", "(억 원)")
yr = ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E"]
dv = [1270, 2020, 3090, 4030, 5000, 7340, 10490, 14360, 18850, 24000]
shr = ["1.2", "1.8", "2.6", "3.3", "4.0", "5.6", "7.6", "9.9", "12.4", "15.0"]
cd = CategoryChartData()
cd.categories = yr
cd.add_series("디지털 매출", dv, number_format='#,##0')
cx, cy, cwd, chh = L, 2.15, span(8), 3.85
plot = (0.10, 0.17, 0.90, 0.72)
VM = 27000
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(cx), E(cy), E(cwd), E(chh), cd).chart
chart_base(ch, 9, SL, face=FB, plot_layout=plot)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, VM
axis_style(ch.category_axis, SL, 8.5, line=SL, face="mono")
pl = ch.plots[0]
pl.gap_width = 55
ser = pl.series[0]
for i in range(10):
    fill_of(ser.points[i].format, DL if i < 4 else (SL if i == 4 else (G if i == 9 else BD)))
dl = ser.data_labels
dl.show_value = True
dl.number_format = '#,##0'
dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(8.5)
dl.font.color.rgb = rgb(INK)
chart_finish(ch)
cc, bw, vy, (PXc, PYc, PWc, PHc) = bar_geom(cx, cy, cwd, chh, plot, 10, 55, VM)
xd = (cc(4) + cc(5)) / 2
line(s, xd, PYc + 0.55, xd, PYc + PHc, SL, 0.75, dash="sysdash")
T(s, xd - 0.75, PYc + 0.55, 0.7, 0.16, "실적", S(MO, 7, SL), a="r", wrap=False)
T(s, xd + 0.06, PYc + 0.55, 0.7, 0.16, "전망", S(MO, 7, SL), wrap=False)
b1 = vy(5000) - 0.42
bracket_h(s, cc(0), cc(4), b1, SL, 0.75, tick=0.07)
T(s, cc(0), b1 - 0.26, cc(4) - cc(0), 0.22, "CAGR 41%", S(FH, 10, SL), a="c", wrap=False)
b2 = vy(24000) - 0.36
bracket_h(s, cc(4), cc(9), b2, G, 1.0, tick=0.07)
T(s, cc(4), b2 - 0.27, cc(9) - cc(4), 0.24, "CAGR 37%", S(FH, 11, G), a="c", wrap=False)
sy = PYc + PHc + 0.30
T(s, L, sy, 0.75, 0.18, "매출 비중", S(FB, 8, SL), wrap=False)
for i in range(10):
    T(s, cc(i) - 0.35, sy, 0.7, 0.18, shr[i] + "%", S(MB if i == 9 else MO, 7.5, G if i == 9 else SL), a="c", wrap=False)
line(s, L, sy - 0.05, L + span(8), sy - 0.05, BD, 0.5)
RX, RW = col(8), span(4)
phead(s, RX, 1.85, RW, "2.2b", "2030E 디지털 매출 구성", "(억 원)")
T(s, RX, 2.24, RW, 0.5, "24,000억", S(FL, 26, INK, spc=-0.6), wrap=False)
T(s, RX, 2.70, RW, 0.2, "전사 매출 16.0조 원의 15.0%", S(FB, 9, SL))
top_, bot_ = vy(24000), PYc + PHc
mix = [("원격관제 구독", 9600, 40, "설비당 월 과금"), ("예지정비 서비스", 7200, 30, "가동시간 연동 과금"),
       ("성능보증 계약", 4800, 20, "OEE 보증 · 성과 공유"), ("데이터·SW 라이선스", 2400, 10, "연간 라이선스")]
mc = [G, SL, DL, BD]
line(s, cc(9) + bw / 2, top_, RX + 0.10, top_, G, 0.5, dash="sysdash")
line(s, cc(9) + bw / 2, bot_, RX + 0.10, bot_, G, 0.5, dash="sysdash")
yy = top_
lab_y = [top_ + 0.02, top_ + 0.66, top_ + 1.30, top_ + 1.94]
for k, (nm, v, p_, how) in enumerate(mix):
    hh = (bot_ - top_) * p_ / 100
    box(s, RX + 0.10, yy, 0.42, hh, fill=mc[k], line=W, lw=1.0)
    ly_ = lab_y[k]
    line(s, RX + 0.52, yy + hh / 2, RX + 0.66, yy + hh / 2, SL, 0.5)
    line(s, RX + 0.66, yy + hh / 2, RX + 0.66, ly_ + 0.12, SL, 0.5)
    line(s, RX + 0.66, ly_ + 0.12, RX + 0.74, ly_ + 0.12, SL, 0.5)
    text(s, RX + 0.80, ly_, RW - 0.80, 0.50,
         [P([(nm + "  ", S(FH, 10, INK)), (f"{v:,}", S(FH, 10, G if k == 0 else INK)),
             (f"  {p_}%", S(MO, 8, SL))], ls=1.05), P(how, S(FB, 8.5, SL), ls=1.1)])
    yy += hh
implication(s, RX, 5.82, RW, 0.80, "구독·라이선스형 매출이 50%다 — 경기와 덜 연동되는 반복 매출이다.")

# ═════════════════════════ 12 2.3 2×2 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 우선순위 2×2 원형 — 가로 실행 용이성, 세로 영업이익 기여, 원 크기 = 투자액(지름 ∝ √투자). "
                         "권고 사분면만 색면, 그 안의 원만 녹색. 오른쪽 표의 합계(기여 6,240억·투자 9,960억)가 버블 값과 맞아야 한다.")
title(s, "여덟 개 이니셔티브 중 쉽고 큰 세 건이 디지털 레버 효과 6,240억의 46%를 만든다")
chrome(s, "2.3", "DX 이니셔티브 평가 워크숍(2026.10, 임원 18명), DX 2030 재무 모델",
       "기여 = 2030E 연간 영업이익 기여. 실행 용이성 = 기술 성숙도·조직 준비도·투자 규모 평균(1–5점)")
phead(s, L, 1.85, span(8), "2.3a", "이니셔티브 우선순위", "(원 크기 = 투자액)")
X0, Y0m, WM, HM = 1.55, 2.32, 6.25, 3.80


def px_(e): return X0 + (e - 1) / 4 * WM
def py_(v): return Y0m + HM * (1 - v / 1400)


box(s, px_(3.0), Y0m, X0 + WM - px_(3.0), py_(700) - Y0m, fill=SF)
line(s, px_(3.0), Y0m, px_(3.0), Y0m + HM, DL, 0.75, dash="dash")
line(s, X0, py_(700), X0 + WM, py_(700), DL, 0.75, dash="dash")
line(s, X0, Y0m, X0, Y0m + HM, INK, 0.75)
line(s, X0, Y0m + HM, X0 + WM, Y0m + HM, INK, 0.75)
for v in (0, 700, 1400):
    T(s, X0 - 0.66, py_(v) - 0.08, 0.55, 0.16, f"{v:,}", S(MO, 7, SL), a="r", wrap=False)
for e in (1, 3, 5):
    T(s, px_(e) - 0.3, Y0m + HM + 0.05, 0.6, 0.16, str(e), S(MO, 7, SL), a="c", wrap=False)
T(s, X0, Y0m + HM + 0.24, 4.5, 0.18, "실행 용이성 (1 어려움 → 5 쉬움)", S(FB, 8, SL), wrap=False)
text(s, 0.86 - 1.0, Y0m + HM / 2 - 0.11, 2.0, 0.22, P("2030E 영업이익 기여 (억 원)", S(FB, 8, SL), a="c"), rot=270, wrap=False)
for (qx, qy, lab, c) in ((px_(3.0) + 0.10, Y0m + 0.08, "1차 착수 — 쉽고 큼", G), (X0 + 0.10, Y0m + 0.08, "전략 과제 — 크지만 어려움", SL),
                         (px_(3.0) + 0.10, Y0m + HM - 0.24, "빠른 개선 — 쉽고 작음", SL),
                         (X0 + 0.10, Y0m + HM - 0.24, "보류 — 어렵고 작음", SL)):
    T(s, qx, qy, 3.0, 0.16, lab, S(MB if c == G else MO, 7.5, c, spc=0.4), wrap=False)
INI = [("A", "MES 고도화", 4.2, 1120, 2400, True), ("H", "원격관제 구독", 2.6, 1120, 1260, False),
       ("D", "예지정비 플랫폼", 3.3, 960, 1200, True), ("F", "수요예측·S&OP", 3.7, 800, 900, True),
       ("B", "AI 품질검사", 4.0, 640, 1200, False), ("I", "성능보증 계약", 2.0, 640, 900, False),
       ("C", "디지털 트윈", 1.6, 480, 1200, False), ("G", "조달 컨트롤타워", 4.4, 480, 900, False)]
for (iid, nm, e, v, inv, rec) in INI:
    d = 0.85 * (inv / 2400) ** 0.5
    x_, y_ = px_(e), py_(v)
    box(s, x_ - d / 2, y_ - d / 2, d, d, fill=G if rec else W, line=W if rec else SL, lw=0.75, shape="oval",
        paras=P(iid, S(FH, 9, W if rec else INK), a="c"), anchor="m", inset=0)
    text(s, x_ + d / 2 + 0.05, y_ - 0.17, 1.4, 0.34,
         [P(nm, S(FH, 8.5, INK), ls=1.0), P(f"{v:,}억", S(MO, 7, G if rec else SL), ls=1.0)], wrap=False)
crop(s, L, Y0m - 0.14, X0 + WM + 0.12 - L, HM + 0.62, arm=0.16)
RX, RW = col(8), span(4)
phead(s, RX, 1.85, RW, "2.3b", "기여·투자 목록", "(억 원)")
tb = Table(s, RX, 2.22, [0.42, 1.75, 0.85, 0.847], [0.34] + [0.33] * 8 + [0.38])
for c, lab in enumerate(["ID", "이니셔티브", "기여", "투자"]):
    tb.cell(0, c, P(lab, S(MO, 7, SL, spc=0.8), a="r" if c >= 2 else "l"))
    tb.border(0, c, "B", INK, 0.75)
for r, (iid, nm, e, v, inv, rec) in enumerate(INI, start=1):
    tb.cell(r, 0, P(iid, S(MB, 8.5, G if rec else SL)))
    tb.cell(r, 1, P(nm, S(FH if rec else FB, 9.5, INK)))
    tb.cell(r, 2, P(f"{v:,}", S(FH if rec else FB, 9.5, INK), a="r"))
    tb.cell(r, 3, P(f"{inv:,}", S(FB, 9.5, SL), a="r"))
    if rec:
        for c in range(4):
            tb.fill(r, c, SF)
    tb.hline(r, BD, 0.5)
tb.cell(9, 1, P("합계", S(FH, 9.5, INK)))
tb.cell(9, 2, P("6,240", S(FH, 9.5, INK), a="r"))
tb.cell(9, 3, P("9,960", S(FH, 9.5, INK), a="r"))
tb.hline(9, INK, 0.75, side="T")
tb.finalize()
T(s, RX, 5.82, RW, 0.75, "1차 착수 3건(A·D·F) 기여 2,880억 = 6,240억의 46%. 기반 투자 2,040억(데이터 레이크 1,200억·인재·조직 840억)은 "
                         "기여도 미산정 — 합계 투자 1조 2,000억.", S(FB, 8.5, SL), ls=1.35)

# ═════════════════════════ 13 2.4 가치사슬 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 가치사슬 원형 — 셰브론 머리 + 행 라벨(유스케이스·KPI·기여) + 기여 막대. 결론 단계 1개만 "
                         "녹색 윤곽·녹색 막대. 하단 등식(총효과 − 운영비 = 순효과)은 EX 2.1 워터폴과 같은 숫자여야 한다.")
title(s, "가치사슬 다섯 단계 중 생산 한 곳이 디지털 레버 효과 6,240억의 36%를 만든다")
chrome(s, "2.4", "DX 2030 재무 모델. KPI는 2025 실적과 2030E 목표", "기여는 2030E 연간 영업이익 기준. 디지털 운영비 480억은 단계 배분 전 전사 차감")
VC = [("조달", "조달 컨트롤타워", "1·2차 협력사 재고·납기를 한 화면에서 추적", ("46 → 31", "일"), "조달 리드타임", 480),
      ("생산", "공장 데이터 연결 · AI 품질검사", "12개 공장 MES 통합, 비전 검사 자동화, 라인 디지털 트윈", ("71 → 85", "%"), "OEE", 2240),
      ("물류", "수요예측 · S&OP", "판매·생산·재고 계획을 주 단위로 통합", ("72 → 54", "일"), "재고일수", 800),
      ("설비 정비", "예지정비 플랫폼", "진동·전류 데이터로 고장 7일 전 경보", ("410 → 160", "시간"), "라인당 연간 비계획 정지", 960),
      ("애프터서비스", "원격관제 구독 · 성능보증", "판매한 설비의 가동 데이터로 반복 매출", ("4.0 → 15.0", "%"), "디지털 서비스 매출 비중", 1760)]
VX0, VCW, VG = L + 1.45, 2.03, 0.10
rows_y = [(2.62, "디지털\n유스케이스"), (3.92, "핵심 KPI\n2025 → 2030E"), (4.98, "2030E\n영업이익 기여")]
for (yy, lab) in rows_y:
    line(s, L, yy, R, yy, BD if yy > 2.7 else INK, 0.75)
    T(s, L, yy + 0.12, 1.35, 0.42, lab, S(FH, 9, SL), ls=1.15)
line(s, L, 6.22, R, 6.22, INK, 0.75)
for k, (stg, uc, desc, (kv, ku), kl, v) in enumerate(VC):
    x_ = VX0 + k * (VCW + VG)
    key = k == 1
    box(s, x_, 1.92, VCW + (0.10 if k < 4 else 0.0), 0.50, fill=W if key else SF, line=G if key else None, lw=1.5,
        shape="pent" if k == 0 else "chevron", adj=[0.32],
        paras=P([(f"0{k + 1}  ", S(MO, 8, G if key else SL)), (stg, S(FH, 11, G if key else INK))], a="c"),
        anchor="m", inset=0.05)
    T(s, x_ + 0.04, 2.74, VCW - 0.08, 0.50, uc, S(FH, 11, INK), ls=1.15)
    T(s, x_ + 0.04, 3.26, VCW - 0.08, 0.56, desc, S(FB, 8.5, SL), ls=1.3)
    text(s, x_ + 0.04, 4.02, VCW - 0.04, 0.42, P([(kv, S(FL, 19, INK, spc=-0.4)), (" " + ku, S(FB, 10, SL))]),
         wrap=False)
    T(s, x_ + 0.04, 4.48, VCW - 0.08, 0.38, kl, S(FB, 8.5, SL), ls=1.15)
    T(s, x_ + 0.04, 5.08, VCW - 0.08, 0.42, f"+{v:,}억", S(FL, 22, G if key else INK, spc=-0.5), wrap=False)
    box(s, x_ + 0.04, 5.62, 1.90 * v / 2240, 0.15, fill=G if key else DL)
    T(s, x_ + 0.04, 5.85, VCW - 0.08, 0.18, f"{v / 6240 * 100:.1f}% of 6,240억", S(MO, 7, SL), wrap=False)
crop(s, VX0 + (VCW + VG) - 0.06, 1.84, VCW + 0.12, 4.32, arm=0.16)
text(s, L, 6.32, 12.0, 0.30, P([("디지털 레버 총효과  ", S(FB, 10, SL)), ("6,240억", S(FH, 11, INK)),
                                (f"   {MINUS}  디지털 운영비  ", S(FB, 10, SL)), ("480억", S(FH, 11, INK)),
                                ("   =   순효과  ", S(FB, 10, SL)), ("5,760억", S(FH, 11, G)),
                                ("     → EXHIBIT 2.1 워터폴과 동일", S(MO, 8, SL))]), wrap=False)

# ═════════════════════════ 14 간지 3 ═════════════════════════
divider(3, "실행", "1조 2,000억을 어디에, 어떤 순서로 투자하는가",
        [("3.1", "투자 배분과 회수 기간", "15"), ("3.2", "세 개의 물결 로드맵", "16"), ("3.3", "DX 거버넌스", "17"),
         ("3.4", "KPI 스코어카드", "18"), ("3.5", "이사회 결정 사항", "19")],
        "[03 간지 · 섹션 색면] 세 번째 섹션 간지. 익스히빗이 5개면 목록 5행까지 들어간다(6행 이상이면 행 높이를 0.36in로 줄인다).")

# ═════════════════════════ 15 3.1 투자 막대 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 순위 가로 막대 + 회수 표 원형 — 네이티브 가로 막대(내림차순, 최대 1개 녹색)와 네이티브 표. "
                         "표의 투자 합계는 막대 합계와, 기여 합계는 EX 2.3과 같아야 한다. 비중(%) 열은 막대 중심에 맞춘 도형 텍스트다.")
title(s, "5년간 1조 2,000억을 투자하고, 그 40%를 공장 데이터 기반인 스마트팩토리에 먼저 건다")
chrome(s, "3.1", "DX 2030 투자 계획(2026–2030 누적)", "회수 기간 = 누적 투자 ÷ 2030E 연간 영업이익 기여(단순 회수, 할인 미적용)")
phead(s, L, 1.85, span(7), "3.1a", "투자 영역별 배분, 2026–2030 누적", "(억 원)")
inv = [("스마트팩토리", 4800, 40), ("데이터 플랫폼", 2400, 20), ("디지털 서비스", 2160, 18), ("공급망", 1800, 15),
       ("인재·조직", 840, 7)]
cd = CategoryChartData()
cd.categories = [a for a, _, _ in inv]
cd.add_series("투자", [b for _, b, _ in inv], number_format='#,##0')
cx, cy, cwd, chh = L, 2.25, span(7) - 0.65, 3.70
plot = (0.24, 0.02, 0.66, 0.96)
VMb = 5600
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(cx), E(cy), E(cwd), E(chh), cd).chart
chart_base(ch, 10, INK, face=FB, plot_layout=plot)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, VMb
axis_style(ch.category_axis, INK, 10, line=SL, face=FH)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 70
ser = pl.series[0]
for i in range(5):
    fill_of(ser.points[i].format, G if i == 0 else DL)
dl = ser.data_labels
dl.show_value = True
dl.number_format = '#,##0'
dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(10)
dl.font.color.rgb = rgb(INK)
chart_finish(ch)
cy_, bh_, vx_, (PXb, PYb, PWb, PHb) = bar_geom(cx, cy, cwd, chh, plot, 5, 70, VMb, horizontal=True)
SX = L + span(7) - 0.55
T(s, SX, 2.08, 0.55, 0.16, "비중", S(MO, 7, SL), a="r", wrap=False)
for i, (_, _, p_) in enumerate(inv):
    T(s, SX, cy_(i) - 0.11, 0.55, 0.22, f"{p_}%", S(FH, 10, G if i == 0 else SL), a="r", wrap=False)
line(s, L, 6.05, L + span(7), 6.05, INK, 0.75)
text(s, L, 6.12, span(7), 0.24, P([("합계  ", S(FB, 9.5, SL)), ("12,000억", S(FH, 10.5, INK)),
                                   ("  =  1조 2,000억 · 연평균 2,400억", S(FB, 9.5, SL))]), wrap=False)
RX, RW = col(7), span(5)
phead(s, RX, 1.85, RW, "3.1b", "투자 대비 2030E 연간 기여", "(억 원, 년)")
tb = Table(s, RX, 2.25, [1.63, 1.05, 1.20, 1.003], [0.48] + [0.50] * 5 + [0.48])
for c, lab in enumerate(["투자 영역", "투자", "2030E 기여", "회수 기간"]):
    tb.cell(0, c, P(lab, S(FH, 9, SL), a="r" if c else "l"))
    tb.fill(0, c, SF)
    tb.border(0, c, "B", INK, 0.75)
pay = [("스마트팩토리", "4,800", "2,240", "2.1"), ("데이터 플랫폼", "2,400", "960", "2.5"), ("디지털 서비스", "2,160", "1,760", "1.2"),
       ("공급망", "1,800", "1,280", "1.4"), ("인재·조직", "840", "—", "—")]
for r, (a_, b_, c_, d_) in enumerate(pay, start=1):
    hi = r == 3
    tb.cell(r, 0, P(a_, S(FH, 10, INK)))
    tb.cell(r, 1, P(b_, S(FB, 10, INK), a="r"))
    tb.cell(r, 2, P(c_, S(FB, 10, INK), a="r"))
    tb.cell(r, 3, P(d_, S(FH, 11, G if hi else INK), a="r"), mr=0.10)
    tb.hline(r, BD, 0.5)
tb.cell(6, 0, P("합계", S(FH, 10, INK)))
tb.cell(6, 1, P("12,000", S(FH, 10, INK), a="r"))
tb.cell(6, 2, P("6,240", S(FH, 10, INK), a="r"))
tb.cell(6, 3, P("1.9", S(FH, 11, INK), a="r"), mr=0.10)
tb.hline(6, INK, 0.75, side="T")
tb.finalize()
implication(s, RX, 5.84, RW, 0.80, "회수가 가장 빠른 곳은 디지털 서비스(1.2년)다. 스마트팩토리는 2.1년이지만 모든 레버의 데이터 기반이다.")

# ═════════════════════════ 16 3.2 로드맵 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 물결 로드맵 원형 — 반기 10칸 간트. 임계 경로 활동만 녹색, 마일스톤은 마름모, 게이트는 세로 "
                         "점선 + G 태그. 하단 투자·OEE 행의 합계와 목표는 EX 3.1·3.4와 같아야 한다.")
title(s, "세 개의 물결로 나눠 투자하고, 2027년 6월까지 12개 공장의 데이터를 먼저 연결한다")
chrome(s, "3.2", "DX 2030 실행 계획, DX 전략 TF", "G1·G2 = 이사회 단계 점검. 투자는 연도별 집행 계획(합계 1조 2,000억)")
T0, HW = 3.05, (R - 3.05) / 10
waves = [(0, 3, "WAVE 1 · 기반 구축", "2026.01–2027.06", G), (3, 6, "WAVE 2 · 확산", "2027.07–2028.12", INK),
         (6, 10, "WAVE 3 · 수익화", "2029.01–2030.12", INK)]
for a_, b_, nm, per, c in waves:
    x1, x2 = T0 + a_ * HW + 0.03, T0 + b_ * HW - 0.03
    line(s, x1, 1.85, x2, 1.85, c, 2.0 if c == G else 0.75)
    text(s, x1, 1.91, x2 - x1, 0.36, [P(nm, S(MB if c == G else MO, 8, c, spc=0.6), ls=1.0),
                                       P(per, S(MO, 7, SL), ls=1.0)])
for k in range(5):
    T(s, T0 + 2 * k * HW, 2.36, 2 * HW, 0.2, str(2026 + k), S(MO, 9, INK), a="c", wrap=False)
    for h in range(2):
        T(s, T0 + (2 * k + h) * HW, 2.56, HW, 0.16, f"H{h + 1}", S(MO, 6.5, DL), a="c", wrap=False)
line(s, L, 2.76, R, 2.76, INK, 0.75)
for k in range(1, 10):
    line(s, T0 + k * HW, 2.76, T0 + k * HW, 6.0, BD if k % 2 else DL, 0.5)
WS = [("스마트팩토리", "COO", [("MES 고도화 · 12개 공장", 0, 2, True), ("AI 품질검사 확산", 3, 5, False), ("디지털 트윈", 6, 9, False)],
       [(2, "12개 공장 연결 2027.06")]),
      ("데이터 플랫폼", "CDO", [("데이터 레이크", 0, 1, True), ("예지정비 플랫폼", 2, 4, False), ("전사 AI 운영", 5, 9, False)],
       [(1, "가동 2026.12")]),
      ("공급망", "SCM실장", [("조달 컨트롤타워", 1, 2, False), ("수요예측 · S&OP", 3, 6, False)], [(5, "재고일수 60일")]),
      ("디지털 서비스", "서비스사업부장", [("원격관제 구독 출시", 2, 4, False), ("성능보증 계약", 5, 9, False)], [(3, "구독 1,000대")]),
      ("인재·조직", "CHRO", [("추진실 42명", 0, 0, False), ("디지털 인재 420명", 1, 3, False), ("800명", 4, 9, False)],
       [(3, "420명 2027.12")])]
RH = 0.64
for r, (nm, own, acts, ms) in enumerate(WS):
    ry = 2.80 + r * RH
    text(s, L, ry + 0.12, 2.25, 0.42, [P(nm, S(FH, 10.5, INK), ls=1.0), P(own, S(FB, 8.5, SL), ls=1.1)])
    for lab, a_, b_, crit in acts:
        x1, x2 = T0 + a_ * HW + 0.03, T0 + (b_ + 1) * HW - 0.03
        T(s, x1, ry + 0.08, x2 - x1, 0.2, lab, S(FH if crit else FB, 8.5, G if crit else INK), wrap=False)
        box(s, x1, ry + 0.31, x2 - x1, 0.13, fill=G if crit else DL)
    for k, lab in ms:
        mx = T0 + (k + 1) * HW
        box(s, mx - 0.07, ry + 0.305, 0.14, 0.14, fill=INK, line=W, lw=0.75, shape="diamond")
        T(s, mx + 0.06, ry + 0.45, 1.6, 0.16, lab, S(MO, 6.5, SL), wrap=False)
    line(s, L, ry + RH, R, ry + RH, BD, 0.5)
for k, g in ((3, "G1"), (6, "G2")):
    gx = T0 + k * HW
    line(s, gx, 1.80, gx, 2.30, INK, 0.75, dash="sysdash")
    line(s, gx, 2.76, gx, 6.0, INK, 0.75, dash="sysdash")
    box(s, gx - 0.15, 5.92, 0.30, 0.15, fill=INK)
    T(s, gx - 0.15, 5.915, 0.30, 0.16, g, S(MB, 7, W), a="c", anchor="m", check=False)
line(s, L, 6.12, R, 6.12, INK, 0.75)
for r, (lab, vals, c) in enumerate((("투자 (억 원)", ["1,800", "2,800", "3,000", "2,600", "1,800"], INK),
                                     ("OEE (%)", ["73", "77", "80", "83", "85"], INK))):
    yy = 6.17 + r * 0.24
    T(s, L, yy, 2.2, 0.2, lab, S(FB, 8.5, SL), wrap=False)
    for k, v in enumerate(vals):
        last = k == 4 and r == 1
        T(s, T0 + 2 * k * HW, yy, 2 * HW, 0.2, v, S(MB if last else MO, 8.5, G if last else c), a="c", wrap=False)

# ═════════════════════════ 17 3.3 거버넌스 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 조직도 원형 — 직교 연결선, 의사결정 노드는 잉크 채움, 책임 노드 1개만 녹색 윤곽, 협의 관계는 "
                         "점선. 워크스트림 카드의 가치 목표 합계(6,240억)가 EX 2.1·2.4와 같아야 한다. 오른쪽은 점검 주기 레일.")
title(s, "CEO가 주재하는 DX 위원회가 분기마다 다섯 레버의 가치 실현을 점검한다")
chrome(s, "3.3", "DX 2030 거버넌스 설계안", "VMO = Value Management Office. 인원은 2027년 1월 출범 기준")
OW = span(9)
CXo = L + OW / 2
phead(s, L, 1.85, OW, "3.3a", "DX 추진 체계")
box(s, CXo - 1.1, 2.25, 2.2, 0.40, fill=W, line=INK, lw=0.75,
    paras=P([("이사회", S(FH, 10.5, INK)), ("   반기 보고", S(MO, 7.5, SL))], a="c"), anchor="m")
line(s, CXo, 2.65, CXo, 2.90, SL, 0.75)
box(s, CXo - 1.5, 2.90, 3.0, 0.56, fill=INK,
    paras=[P("DX 위원회", S(FH, 11.5, W), a="c", ls=1.0), P("의장 CEO · 분기 가치 점검", S(FB, 8.5, BD), a="c", ls=1.1)],
    anchor="m")
line(s, CXo, 3.46, CXo, 3.72, SL, 0.75)
box(s, CXo - 1.5, 3.72, 3.0, 0.58, fill=W, line=G, lw=1.5,
    paras=[P("CDO · DX 추진실 42명", S(FH, 11.5, INK), a="c", ls=1.0), P("ACCOUNTABLE — 레버 가치 실현", S(MO, 7, G), a="c", ls=1.2)],
    anchor="m")
for sx, nm, d_ in ((L, "가치관리실(VMO)", "CFO 산하 · 효과 검증"), (L + OW - 2.25, "데이터 거버넌스 위원회", "표준 · 보안 · 품질")):
    box(s, sx, 3.76, 2.25, 0.50, fill=W, line=SL, lw=0.75, dash="dash",
        paras=[P(nm, S(FH, 9.5, INK), a="c", ls=1.0), P(d_, S(FB, 8, SL), a="c", ls=1.1)], anchor="m")
line(s, L + 2.25, 4.01, CXo - 1.5, 4.01, SL, 0.75, dash="sysdash")
line(s, CXo + 1.5, 4.01, L + OW - 2.25, 4.01, SL, 0.75, dash="sysdash")
T(s, CXo + 0.08, 4.33, 3.5, 0.16, "데이터·AI 18 · 플랫폼 14 · PMO·변화관리 10", S(MO, 7, SL), wrap=False)
line(s, CXo, 4.30, CXo, 4.56, SL, 0.75)
WSB = [("스마트팩토리", "COO", "+2,240억"), ("데이터 플랫폼", "CDO", "+960억"), ("공급망", "SCM실장", "+1,280억"),
       ("디지털 서비스", "서비스사업부장", "+1,760억"), ("인재·조직", "CHRO", "800명")]
bw5 = (OW - 4 * 0.15) / 5
cxs = [L + k * (bw5 + 0.15) + bw5 / 2 for k in range(5)]
line(s, cxs[0], 4.56, cxs[-1], 4.56, SL, 0.75)
for k, (nm, own, val) in enumerate(WSB):
    x_ = L + k * (bw5 + 0.15)
    line(s, cxs[k], 4.56, cxs[k], 4.78, SL, 0.75)
    box(s, x_, 4.78, bw5, 1.62, fill=W, line=INK, lw=0.75)
    T(s, x_ + 0.10, 4.88, bw5 - 0.2, 0.24, nm, S(FH, 10, INK))
    T(s, x_ + 0.10, 5.12, bw5 - 0.2, 0.2, "리드 " + own, S(FB, 8.5, SL))
    line(s, x_ + 0.10, 5.42, x_ + bw5 - 0.10, 5.42, BD, 0.5)
    T(s, x_ + 0.10, 5.50, bw5 - 0.2, 0.16, "2030E 목표" if k < 4 else "2030E 인재", S(MO, 6.5, SL), wrap=False)
    T(s, x_ + 0.10, 5.70, bw5 - 0.2, 0.42, val, S(FL, 18, G if k == 0 else INK, spc=-0.4), wrap=False)
T(s, L, 6.46, OW, 0.18, "가치 목표 합계 6,240억 = EX 2.4 가치사슬 총효과", S(MO, 7, SL), wrap=False)
RX, RW = col(9), span(3)
phead(s, RX, 1.85, RW, "3.3b", "점검 주기")
cad = [("주간", "워크스트림 스탠드업", "리드 5명 · 진척·이슈"), ("월간", "DX 추진실 가치 리뷰", "VMO가 효과 수치 검증"),
       ("분기", "DX 위원회", "레버별 가치 실현 점검 · 예산 재배분"), ("반기", "이사회 보고", "KPI 8개 → EX 3.4")]
line(s, RX + 0.10, 2.40, RX + 0.10, 2.40 + 3 * 1.0, BD, 0.75)
for k, (p_, nm, d_) in enumerate(cad):
    yy = 2.40 + k * 1.0
    hi = k == 2
    box(s, RX + 0.05, yy - 0.05, 0.10, 0.10, fill=G if hi else SL)
    T(s, RX + 0.30, yy - 0.11, RW - 0.3, 0.22, p_, S(MB if hi else MO, 8.5, G if hi else SL, spc=1.0), wrap=False)
    T(s, RX + 0.30, yy + 0.13, RW - 0.3, 0.26, nm, S(FH, 11, INK))
    T(s, RX + 0.30, yy + 0.40, RW - 0.3, 0.42, d_, S(FB, 8.5, SL), ls=1.25)

# ═════════════════════════ 18 3.4 KPI 스코어카드 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 스코어카드 원형 — 네이티브 표 + 진척 경로 미니 차트(행마다 0 기준 축, 2025 회색 점 → 2030 "
                         "녹색 점, 2027 눈금). 값을 바꾸면 점 위치를 같은 축 공식으로 다시 계산한다. 지배 지표 1행만 색면.")
title(s, "여덟 개 지표로 가치 실현을 추적하고, 지표마다 책임 임원 한 명을 둔다")
chrome(s, "3.4", "DX 2030 재무 모델, KPI 정의서 v1.0", "2027은 중간 점검 목표. 진척 경로는 지표별 0 기준 축(최댓값 × 1.08)")
KP = [("영업이익률 (연결)", 6.2, 7.6, 9.8, "{:.1f}%", "전사", "CFO"),
      ("디지털 서비스 매출 비중", 4.0, 7.6, 15.0, "{:.1f}%", "디지털 서비스", "서비스사업부장"),
      ("OEE (12개 공장 가중평균)", 71, 77, 85, "{:.0f}%", "스마트팩토리", "COO"),
      ("비계획 정지 (시간/라인·년)", 410, 280, 160, "{:.0f}", "예지정비", "설비기술센터장"),
      ("재고일수 (일)", 72, 63, 54, "{:.0f}", "공급망", "SCM실장"),
      ("조달 리드타임 (일)", 46, 38, 31, "{:.0f}", "공급망", "구매실장"),
      ("L4–5 라인 비중", 15.5, 35.0, 60.0, "{:.1f}%", "데이터 플랫폼", "CDO"),
      ("디지털 인재 (명)", 180, 420, 800, "{:,.0f}", "인재·조직", "CHRO")]
cw = [2.75, 1.15, 1.15, 1.15, 2.60, 1.60, 1.60]
rh = [0.44] + [0.49] * 8
tb = Table(s, L, 1.85, cw, rh)
for c, lab in enumerate(["지표", "2025 기준", "2027 중간", "2030 목표", "진척 경로", "연결 레버", "책임"]):
    tb.fill(0, c, SF)
    tb.cell(0, c, P(lab, S(FH, 9, SL), a="r" if c in (1, 2, 3) else "l"))
    tb.border(0, c, "B", INK, 0.75)
for r, (nm, a_, b_, c_, fmt, lev, own) in enumerate(KP, start=1):
    hi = r == 1
    tb.cell(r, 0, P(nm, S(FH, 10, INK)))
    tb.cell(r, 1, P(fmt.format(a_), S(FB, 10, SL), a="r"))
    tb.cell(r, 2, P(fmt.format(b_), S(FB, 10, INK), a="r"))
    tb.cell(r, 3, P(fmt.format(c_), S(FH, 10.5, G if hi else INK), a="r"), mr=0.10)
    tb.cell(r, 5, P(lev, S(FB, 9, SL)))
    tb.cell(r, 6, P(own, S(FH, 9, INK)))
    if hi:
        for c in range(7):
            tb.fill(r, c, SF)
    tb.hline(r, BD, 0.5)
    x_, y_, w_, h_ = tb.cell_xy(r, 4)
    vmx = max(a_, c_) * 1.08
    ax0, aw = x_ + 0.15, w_ - 0.30
    pos = lambda v: ax0 + aw * v / vmx
    my = y_ + h_ / 2
    line(s, ax0, my, ax0 + aw, my, BD, 0.75)
    line(s, pos(a_), my, pos(c_), my, SL, 1.25)
    line(s, pos(b_), my - 0.06, pos(b_), my + 0.06, INK, 0.75)
    box(s, pos(a_) - 0.05, my - 0.05, 0.10, 0.10, fill=SL, shape="oval")
    box(s, pos(c_) - 0.06, my - 0.06, 0.12, 0.12, fill=G, shape="oval")
tb.finalize()
ly = 1.85 + sum(rh) + 0.14
box(s, L, ly + 0.03, 0.10, 0.10, fill=SL, shape="oval")
T(s, L + 0.16, ly - 0.01, 0.9, 0.18, "2025 기준", S(FB, 8, SL), wrap=False)
line(s, L + 1.05, ly + 0.02, L + 1.05, ly + 0.14, INK, 0.75)
T(s, L + 1.13, ly - 0.01, 0.9, 0.18, "2027 중간", S(FB, 8, SL), wrap=False)
box(s, L + 2.05, ly + 0.02, 0.12, 0.12, fill=G, shape="oval")
T(s, L + 2.23, ly - 0.01, 0.9, 0.18, "2030 목표", S(FB, 8, SL), wrap=False)
T(s, L + 3.2, ly, 6.0, 0.18, "왼쪽으로 가는 경로 = 낮을수록 좋은 지표(정지·재고·리드타임)", S(MO, 7, SL), wrap=False)

# ═════════════════════════ 19 3.5 결정 사항 ═════════════════════════
s = D.slide(LO_EX, notes="[02 익스히빗 · 결론 헤더] 결정 요청 원형 — 결정 표(번호·결정·규모·시점·근거 익스히빗) + 승인 후 90일 타임라인. "
                         "근거 열은 실제 EX 번호와 쪽을 가리켜야 하고, 날짜는 D+0 기준으로 다시 계산한다.")
title(s, "이사회가 오늘 결정할 일은 세 가지이며, 90일 뒤 첫 가치 점검 결과를 받는다")
chrome(s, "3.5", "DX 전략 TF", "D+0 = 이사회 승인일(2026.12.15 예정)")
phead(s, L, 1.85, 12.0, "3.5a", "이사회 결정 요청")
tb = Table(s, L, 2.20, [0.60, 5.10, 2.40, 1.90, 2.00], [0.36, 0.64, 0.64, 0.64])
for c, lab in enumerate(["#", "결정 사항", "규모", "시점", "근거"]):
    tb.cell(0, c, P(lab, S(MO, 7, SL, spc=0.8)))
    tb.border(0, c, "B", INK, 0.75)
DEC = [("01", "DX 2030 투자 한도 승인", "2026–2030 다섯 개 영역, 연평균 2,400억", "1조 2,000억", "2026.12 이사회", "EX 3.1 · p.15"),
       ("02", "CDO 선임과 DX 추진실 신설", "CEO 직속, 데이터·AI·플랫폼·PMO", "42명", "2027.01", "EX 3.3 · p.17"),
       ("03", "1차 착수 3건 집행 승인", "MES 고도화 · 예지정비 · 수요예측", "4,500억", "2027.01", "EX 2.3 · p.12")]
for r, (n, d1, d2, sz, when, ref) in enumerate(DEC, start=1):
    tb.cell(r, 0, P(n, S(MB, 10, G)))
    tb.cell(r, 1, [P(d1, S(FH, 12, INK), ls=1.05), P(d2, S(FB, 9, SL), ls=1.15)])
    tb.cell(r, 2, P(sz, S(FL, 18, INK, spc=-0.4)))
    tb.cell(r, 3, P(when, S(MO, 9, INK)))
    tb.cell(r, 4, P("→ " + ref, S(MO, 8.5, G)))
    tb.hline(r, BD if r < 3 else INK, 0.75)
tb.finalize()
T(s, L + 0.66, 4.33, 7.0, 0.18, "03의 2030E 연간 기여 2,880억(EX 2.3) · 01 승인 범위 안에서 집행", S(MO, 7, SL), wrap=False)
phead(s, L, 4.68, 12.0, "3.5b", "승인 후 90일")
ax_y = 5.80
tx = lambda d: 1.20 + d / 90 * 10.6
line(s, tx(0), ax_y, tx(90) + 0.4, ax_y, SL, 0.75)
TL = [(0, "D+0 · 2026.12.15", "이사회 승인", "투자 한도 · 조직 · 1차 착수"),
      (30, "D+30 · 2027.01.14", "CDO 선임 · 추진실 구성", "42명 중 1차 24명 배치"),
      (60, "D+60 · 2027.02.13", "파일럿 공장 2곳 확정", "데이터 레이크 설계 확정"),
      (90, "D+90 · 2027.03.15", "1차 착수 3건 킥오프", "DX 위원회 첫 분기 가치 점검")]
for k, (d, dt, ev, sub_) in enumerate(TL):
    x_ = tx(d)
    box(s, x_ - 0.07, ax_y - 0.07, 0.14, 0.14, fill=G if k == 0 else W, line=G if k == 0 else SL, lw=1.0, shape="oval")
    line(s, x_, ax_y - 0.62, x_, ax_y - 0.12, BD, 0.5)
    text(s, x_ + 0.08, ax_y - 0.80, 2.6, 0.62, [P(ev, S(FH, 11, G if k == 0 else INK), ls=1.05),
                                               P(sub_, S(FB, 8.5, SL), ls=1.2)])
    T(s, x_ - 0.07, ax_y + 0.16, 2.4, 0.18, dt, S(MO, 8, SL), wrap=False)
for k in range(3):
    T(s, (tx(k * 30) + tx(k * 30 + 30)) / 2 - 0.3, ax_y + 0.42, 0.6, 0.16, "30일", S(MO, 6.5, DL), a="c", wrap=False)

# ═════════════════════════ 20 마무리 — 익스히빗 월 ═════════════════════════
s = D.slide(LO_SHOW, notes="[04 쇼피스 · 빈 화면] 마무리 원형 — 덱의 익스히빗 15장을 썸네일 월로 다시 보여 주고, 왼쪽에 답 한 문장과 문의처를 둔다. "
                           "핵심 익스히빗(2.1) 타일 하나에만 녹색 크롭 마크를 단다. 익스히빗을 빼면 타일과 캡션도 함께 뺀다.")
bg(s, SF)


def mini(s, kind, x, y, w, h):
    if kind == "summary":
        for k in range(3):
            yy = y + 0.08 + k * h / 3
            box(s, x, yy, 0.10, 0.10, fill=G if k == 0 else SL)
            box(s, x + 0.18, yy + 0.01, w * 0.62, 0.05, fill=DL)
            box(s, x + 0.18, yy + 0.12, w * 0.42, 0.035, fill=BD)
    elif kind == "index":
        for k in range(5):
            yy = y + 0.06 + k * h / 5
            line(s, x, yy + 0.12, x + w, yy + 0.12, BD, 0.5)
            box(s, x, yy + 0.02, 0.10 if k % 2 == 0 else 0.06, 0.05, fill=G if k == 2 else DL)
            box(s, x + 0.18, yy + 0.03, w * (0.55 - 0.05 * (k % 3)), 0.035, fill=DL)
    elif kind == "bignum":
        T(s, x - 0.04, y - 0.12, w, 0.9, "14", S(FL, 54, INK, spc=-1.5), wrap=False, check=False)
        T(s, x + 0.86, y + 0.36, 0.5, 0.3, "%p", S(FH, 13, G), wrap=False, check=False)
        box(s, x, y + h - 0.16, w * 0.85, 0.05, fill=INK)
        box(s, x, y + h - 0.07, w * 0.71, 0.05, fill=SL)
    elif kind == "line":
        for vals, c, lw in (([77, 77, 79, 81, 82, 84, 85], INK, 1.0), ([68, 66, 69, 70, 70, 71, 71], G, 1.75)):
            pts = [(x + i * w / 6, y + h * (1 - (v - 60) / 30)) for i, v in enumerate(vals)]
            poly(s, pts, line=c, lw=lw, closed=False)
        line(s, x, y + h, x + w, y + h, SL, 0.5)
    elif kind == "mekko":
        xx = x
        for bi, (wp, lv) in enumerate(((40, [55, 35, 10]), (30, [40, 40, 20]), (20, [30, 45, 25]), (10, [65, 30, 5]))):
            bw_ = w * wp / 100
            yb = y + h
            for li, v in enumerate(lv):
                hh = h * v / 100
                box(s, xx, yb - hh, bw_, hh, fill=G if (bi == 0 and li == 0) else [SL, DL, BD][li], line=W, lw=0.5)
                yb -= hh
            xx += bw_
    elif kind == "table":
        for k, (a_, b_) in enumerate(((2.8, 4.3), (1.9, 4.0), (1.6, 3.6), (2.4, 3.9))):
            yy = y + 0.05 + k * h / 4
            box(s, x, yy, w * 0.5 * a_ / 5, 0.05, fill=SL)
            box(s, x + w * 0.52, yy, w * 0.48 * b_ / 5, 0.05, fill=DL)
            line(s, x, yy + 0.12, x + w, yy + 0.12, BD, 0.5)
        box(s, x - 0.02, y + 0.05 + h / 4 - 0.04, w + 0.04, 0.17, fill=None, line=G, lw=0.75)
    elif kind == "waterfall":
        bw_ = w / 8 * 0.66
        for i, (b_, v_) in enumerate(zip(base, vis)):
            cx_ = x + (i + 0.5) * w / 8
            yt = y + h * (1 - (b_ + v_) / 18500)
            box(s, cx_ - bw_ / 2, yt, bw_, h * v_ / 18500, fill=wcol[i] if wcol[i] else W,
                line=SL if wcol[i] is None else None, lw=0.5)
    elif kind == "column":
        bw_ = w / 10 * 0.64
        for i, v in enumerate(dv):
            cx_ = x + (i + 0.5) * w / 10
            box(s, cx_ - bw_ / 2, y + h * (1 - v / 25000), bw_, h * v / 25000,
                fill=DL if i < 4 else (SL if i == 4 else (G if i == 9 else BD)))
    elif kind == "matrix":
        box(s, x + w / 2, y, w / 2, h / 2, fill=SF)
        line(s, x + w / 2, y, x + w / 2, y + h, DL, 0.5, dash="dash")
        line(s, x, y + h / 2, x + w, y + h / 2, DL, 0.5, dash="dash")
        for (ex_, ey_, d, rec) in ((0.80, 0.22, 0.20, True), (0.62, 0.32, 0.15, True), (0.70, 0.42, 0.13, True),
                                   (0.38, 0.22, 0.16, False), (0.25, 0.65, 0.13, False), (0.85, 0.70, 0.13, False)):
            box(s, x + ex_ * w - d / 2, y + ey_ * h - d / 2, d, d, fill=G if rec else W, line=None if rec else SL,
                lw=0.5, shape="oval")
    elif kind == "chain":
        cw_ = w / 5
        for k in range(5):
            box(s, x + k * cw_, y + h * 0.3, cw_ + 0.04, h * 0.32, fill=W if k == 1 else BD, line=G if k == 1 else None,
                lw=0.75, shape="pent" if k == 0 else "chevron", adj=[0.35])
            box(s, x + k * cw_ + 0.03, y + h * 0.80, (cw_ - 0.06) * [480, 2240, 800, 960, 1760][k] / 2240, 0.06,
                fill=G if k == 1 else DL)
    elif kind == "hbar":
        for k, v in enumerate((4800, 2400, 2160, 1800, 840)):
            box(s, x, y + 0.05 + k * h / 5, w * v / 5200, 0.09, fill=G if k == 0 else DL)
    elif kind == "gantt":
        for k, segs_ in enumerate(([(0, 3, True), (3, 6, False), (6, 10, False)], [(0, 2, True), (2, 5, False), (5, 10, False)],
                                   [(1, 3, False), (3, 7, False)], [(2, 5, False), (5, 10, False)],
                                   [(0, 1, False), (1, 4, False), (4, 10, False)])):
            for a_, b_, cr in segs_:
                box(s, x + a_ * w / 10 + 0.01, y + 0.06 + k * h / 5, (b_ - a_) * w / 10 - 0.02, 0.06, fill=G if cr else DL)
        line(s, x + 0.3 * w, y, x + 0.3 * w, y + h, INK, 0.5, dash="sysdash")
    elif kind == "org":
        cxm = x + w / 2
        box(s, cxm - 0.25, y, 0.5, 0.14, fill=INK)
        box(s, cxm - 0.25, y + 0.30, 0.5, 0.14, fill=W, line=G, lw=0.75)
        line(s, cxm, y + 0.14, cxm, y + 0.30, SL, 0.5)
        line(s, cxm, y + 0.44, cxm, y + 0.58, SL, 0.5)
        line(s, x + w / 10, y + 0.58, x + 9 * w / 10, y + 0.58, SL, 0.5)
        for k in range(5):
            xk = x + (2 * k + 1) * w / 10
            line(s, xk, y + 0.58, xk, y + 0.66, SL, 0.5)
            box(s, xk - w / 12, y + 0.66, w / 6, h - 0.70, fill=W, line=INK, lw=0.5)
    elif kind == "score":
        for k, (a_, c_) in enumerate(((0.55, 0.88), (0.25, 0.90), (0.77, 0.92), (0.90, 0.35), (0.90, 0.68))):
            yy = y + 0.08 + k * h / 5
            line(s, x, yy, x + w, yy, BD, 0.5)
            line(s, x + a_ * w, yy, x + c_ * w, yy, SL, 0.75)
            box(s, x + a_ * w - 0.035, yy - 0.035, 0.07, 0.07, fill=SL, shape="oval")
            box(s, x + c_ * w - 0.04, yy - 0.04, 0.08, 0.08, fill=G, shape="oval")
    elif kind == "timeline":
        my = y + h * 0.55
        line(s, x, my, x + w, my, SL, 0.75)
        for k in range(4):
            xk = x + 0.06 + k * (w - 0.12) / 3
            box(s, xk - 0.05, my - 0.05, 0.10, 0.10, fill=G if k == 0 else W, line=G if k == 0 else SL, lw=0.75, shape="oval")
            box(s, xk - w * 0.09, my - 0.32, w * 0.18, 0.04, fill=DL)


TILES = [("0.1", "summary", "답 하나, 근거 셋"), ("0.2", "index", "익스히빗 색인"), ("1.1", "bignum", "OEE 격차 14%p"),
         ("1.2", "line", "격차 9 → 14%p"), ("1.3", "mekko", "수작업 라인 46.5%"), ("1.4", "table", "데이터 플랫폼 " + MINUS + "2.1점"),
         ("2.1", "waterfall", "영업이익 두 배"), ("2.2", "column", "디지털 매출 2.4조"), ("2.3", "matrix", "1차 착수 3건"),
         ("2.4", "chain", "생산이 36%"), ("3.1", "hbar", "투자 1조 2,000억"), ("3.2", "gantt", "세 개의 물결"),
         ("3.3", "org", "CEO 직속 DX 위원회"), ("3.4", "score", "KPI 8개"), ("3.5", "timeline", "결정 3건 · 90일")]
WX0, WY0 = col(4), 0.95
TWd, THt = (R - WX0 - 4 * 0.10) / 5, (6.62 - WY0 - 2 * 0.10) / 3
for k, (ex, kind, cap) in enumerate(TILES):
    x_ = WX0 + (k % 5) * (TWd + 0.10)
    y_ = WY0 + (k // 5) * (THt + 0.10)
    box(s, x_, y_, TWd, THt, fill=W)
    T(s, x_ + 0.12, y_ + 0.10, 1.0, 0.16, ex, S(MB, 8, G if ex == "2.1" else SL), wrap=False)
    mini(s, kind, x_ + 0.14, y_ + 0.40, TWd - 0.28, THt - 0.92)
    T(s, x_ + 0.12, y_ + THt - 0.38, TWd - 0.2, 0.26, cap, S(FH, 8.5, INK))
    if ex == "2.1":
        crop(s, x_ - 0.05, y_ - 0.05, TWd + 0.10, THt + 0.10, arm=0.16, lw=1.5)
T(s, L, 0.95, 3.6, 0.2, "END OF EXHIBITS", S(MO, 8.5, G, spc=2.0), wrap=False)
T(s, L, 1.24, 3.80, 2.0, "공장 데이터를 먼저 연결하면, 영업이익은 5년 안에 두 배가 된다.", S(FH, 25, INK, spc=-0.7), ls=1.15)
text(s, L, 3.45, 3.80, 1.2, [P([("1  ", S(MB, 9, G)), ("진단 — 선도 대비 OEE 격차 14%p", S(FB, 10, INK))], sa=5),
                             P([("2  ", S(MB, 9, G)), ("기회 — 영업이익 7,750억 → 1조 5,680억", S(FB, 10, INK))], sa=5),
                             P([("3  ", S(MB, 9, G)), ("실행 — 1조 2,000억, 세 개의 물결", S(FB, 10, INK))], sa=5)])
line(s, L, 5.05, L + 3.80, 5.05, INK, 0.75)
T(s, L, 5.15, 3.0, 0.16, "CONTACT", S(MO, 7, SL, spc=1.4))
T(s, L, 5.38, 3.8, 0.26, "가람중공업 DX 전략 TF", S(FH, 11, INK))
T(s, L, 5.66, 3.8, 0.2, "dx-tf@karam.example · 내선 4120", S(MO, 8.5, SL), wrap=False)
T(s, L, 6.30, 3.8, 0.18, "KR-DX-2026-11 · v1.0 · Confidential", S(MO, 7.5, DL), wrap=False)

# ─────────────────────────── 저장 ───────────────────────────
NAMES = ["cover", "executive-summary", "exhibit-index", "section-divider-01", "hero-gap-number", "trend-line-oee",
         "marimekko-maturity", "capability-bar-table", "section-divider-02", "hero-waterfall-bridge", "growth-column-cagr",
         "priority-matrix-2x2", "value-chain-impact", "section-divider-03", "investment-bar-payback", "wave-roadmap",
         "governance-hierarchy", "kpi-scorecard", "board-decisions", "closing-exhibit-wall"]
D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 7, 10, 12, 20], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warns={len(WARN)}")
