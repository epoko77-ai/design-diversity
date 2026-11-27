# -*- coding: utf-8 -*-
"""Editorial Infographic Deck — v5 네이티브 템플릿 빌드.
가상 시사주간지 「주간 지평」 그래픽 리포트: 축소 도시 가람(가상)의 30년.
시그니처 모티프 = 단위 점(isotype dot). 1점 = N명/N호, 장마다 단위를 적는다."""
import os, sys, json, math, random
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, wrap_lines, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn
from pptx.util import Pt
from lxml import etree

# ── 팔레트 (원본 tokens.json + 같은 계열 명도 단계) ──
BG, INK, MU, DI, RED, RU = "F6F3EC", "1C1A17", "6B655B", "33302A", "B22B1F", "C8C2B4"
T3, T4, PZ, KR = "9A9488", "DFDAD0", "EEEAE0", "43413D"   # muted~rule 중간, rule~bg 중간, 종이 음영, 잉크 위 룰

SER6 = face("sourceserif4", 600, ea="notoserifkr")
SER5 = face("sourceserif4", 500, ea="notoserifkr")
SER4 = face("sourceserif4", 400, ea="notoserifkr")
M = "−"   # 수학 마이너스

L, R, CW = 0.65, 12.683, 12.033
def cx(i): return L + i * 1.0194
def sp(n): return n * 0.8194 + (n - 1) * 0.2

D = Deck({"name": "Editorial Infographic",
          "colors": {"dk1": INK, "lt1": BG, "dk2": DI, "lt2": PZ, "accent1": RED, "accent2": DI,
                     "accent3": MU, "accent4": T3, "accent5": RU, "accent6": T4, "hlink": RED, "folHlink": MU},
          "major": "Source Serif 4 SemiBold", "minor": "Pretendard"})
C, A, V, F, K = "EI 01 표지", "EI 02 기사 · 헤드라인", "EI 03 간지 · 잉크", "EI 04 전면 그래픽", "EI 05 잉크 데이터"
D.keep_layouts({0: C, 1: K, 2: V, 5: A, 6: F})
bg(D.prs.slide_master, BG)
for lo in (V, K):
    bg(D.layouts[lo], INK)
TT = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
def ph(lo, *types):
    return [p for p in D.layouts[lo].placeholders if p.placeholder_format.type in types][0]
for p in list(D.layouts[K].placeholders):
    if p.placeholder_format.type not in TT:
        p._element.getparent().remove(p._element)
style_placeholder(ph(A, *TT), L, 1.12, CW, 0.68, 28, SER6, INK, spc=-0.4, ls=1.0, anchor="b",
                  prompt="결론을 한 줄 헤드라인으로 (28pt 세리프, 1줄)")
style_placeholder(ph(K, *TT), L, 1.12, CW, 0.68, 28, SER6, BG, spc=-0.4, ls=1.0, anchor="b",
                  prompt="결론을 한 줄 헤드라인으로 (28pt 세리프, 1줄)")
style_placeholder(ph(C, *TT), L, 1.55, 4.1, 2.5, 50, SER6, INK, spc=-1.5, ls=1.0, prompt="표지 헤드라인 3줄")
style_placeholder(ph(C, PP_PLACEHOLDER.SUBTITLE), L, 4.42, 3.9, 1.3, 12.5, "reg", MU, ls=1.4, prompt="부제 2~3줄")
style_placeholder(ph(V, *TT), L, 3.0, 4.6, 1.7, 44, SER6, BG, spc=-1.0, ls=1.0, prompt="장 제목 2줄")
style_placeholder(ph(V, PP_PLACEHOLDER.BODY), L, 4.85, 4.0, 1.1, 11, "reg", RU, ls=1.4, prompt="장 소개 2~3줄")


# ── 공통 헬퍼 ──
class Grp:
    """그룹 도형 프록시 — kit 함수(box/poly)에 slide 대신 넘긴다."""
    def __init__(self, s, name):
        self.g = s.shapes.add_group_shape()
        self.g.name = name
        self.shapes = self.g.shapes

def T(s, x, y, w, h, txt, st, a="l", ls=1.15, lsp=None, anchor="t", check=True):
    return text(s, x, y, w, h, P(txt, st, a=a, ls=ls, lsp=lsp), anchor=anchor, check=check)

def TR(s, x, y, w, h, runs, a="l", ls=1.15, lsp=None, anchor="t", check=True):
    return text(s, x, y, w, h, P(runs, None, a=a, ls=ls, lsp=lsp), anchor=anchor, check=check)

def dot(t, x, y, d, fill=None, line=None, lw=0.75, alpha=None):
    sh = box(t, x - d / 2, y - d / 2, d, d, fill=fill, line=line, lw=lw, shape="oval")
    if alpha is not None and fill:
        set_fill(sh, fill, alpha=alpha)
    return sh

def kick(s, txt, dark=False, y=0.84, x=L, w=8.0):
    return T(s, x, y, w, 0.22, txt, S("med", 8.5, T3 if dark else MU, spc=1.4), check=False)

def src(s, txt, dark=False, w=8.6):
    return T(s, L, 6.93, w, 0.44, txt, S(SER4, 8, T3 if dark else MU), ls=1.15)

def title(s, txt, dark=False):
    st = S(SER6, 28, BG if dark else INK, spc=-0.4)
    fill_tf(s.shapes.title.text_frame, P(txt, st, ls=1.0))
    _check_fit(P(txt, st, ls=1.0), CW, 0.68, label="title")

def body_ph(s):
    return [p for p in s.placeholders if p.placeholder_format.idx == 1][0]

def dropcap(s, x, y, w, txt, st, cap_color, lsp, lines=3, h2=3.0):
    """3줄 드롭캡: 머리글자 + 좁은 3줄 + 전폭 나머지(줄 경계를 실측으로 분할)."""
    cap, rest = txt[0], txt[1:]
    cap_pt = round((lsp * (lines - 1) + st["s"] * 0.82) / 0.86)
    cst = S(SER6, cap_pt, cap_color)
    capw = text_fit_w(P(cap, cst)) + 0.08
    words = rest.split(" ")
    narrow = (w - capw - 0.1) * 72
    k = 0
    for i in range(1, len(words) + 1):
        if wrap_lines(" ".join(words[:i]), st, narrow) <= lines:
            k = i
        else:
            break
    p1, p2 = " ".join(words[:k]), " ".join(words[k:])
    text(s, x - 0.02, y - 0.05, capw + 0.1, cap_pt / 72 * 1.05, P(cap, cst, lsp=cap_pt), check=False)
    text(s, x + capw, y, w - capw, lines * lsp / 72 + 0.06, P(p1, st, lsp=lsp))
    y2 = y + lines * lsp / 72
    n2 = wrap_lines(p2, st, w * 72) if p2 else 0
    if p2:
        text(s, x, y2, w, max(h2, n2 * lsp / 72 + 0.06), P(p2, st, lsp=lsp))
    return y2 + n2 * lsp / 72

def repel(ys, gap, lo, hi):
    idx = sorted(range(len(ys)), key=lambda i: ys[i])
    y = [ys[i] for i in idx]
    for _ in range(400):
        moved = False
        for j in range(1, len(y)):
            d = y[j] - y[j - 1]
            if d < gap - 1e-4:
                m = (gap - d) / 2
                y[j - 1] -= m; y[j] += m; moved = True
        if y[0] < lo:
            y = [v + (lo - y[0]) for v in y]
        if y[-1] > hi:
            y = [v - (y[-1] - hi) for v in y]
        if not moved:
            break
    out = [0] * len(ys)
    for k, i in enumerate(idx):
        out[i] = y[k]
    return out

def band(s, x0, x1, yl0, yl1, yr0, yr1, fill, n=40):
    top, bot = [], []
    for i in range(n + 1):
        t = i / n; e = 3 * t * t - 2 * t ** 3; x = x0 + (x1 - x0) * t
        top.append((x, yl0 + (yr0 - yl0) * e)); bot.append((x, yl1 + (yr1 - yl1) * e))
    return poly(s, top + bot[::-1], fill=fill)

def sline(sr, color, w, dash=False, marker=False, msize=5):
    sr.smooth = False
    sr.format.line.color.rgb = rgb(color)
    sr.format.line.width = Pt(w)
    if dash:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if marker:
        sr.marker.style = XL_MARKER_STYLE.CIRCLE
        sr.marker.size = msize
        sr.marker.format.fill.solid(); sr.marker.format.fill.fore_color.rgb = rgb(color)
        sr.marker.format.line.color.rgb = rgb(color)
    else:
        sr.marker.style = XL_MARKER_STYLE.NONE

def midcat(ch):
    for va in ch._chartSpace.iter(qn("c:valAx")):
        cb = va.find(qn("c:crossBetween"))
        if cb is None:
            anc = va.find(qn("c:crosses"))
            if anc is None:
                anc = va.find(qn("c:crossesAt"))
            if anc is None:
                anc = va.find(qn("c:crossAx"))
            cb = etree.SubElement(va, qn("c:crossBetween"))
            anc.addnext(cb)
        cb.set("val", "midCat")

def fmt(v):
    return f"{M}{abs(v):.1f}%" if v < 0 else f"+{v:.1f}%"


# ── 레이아웃 크롬 (스크래치 → 레이아웃) ──
sc = D.scratch()
mv = D.move_to_layout
for lo, dark in ((A, False), (K, True)):
    c1, rtop, rl, fol = (T3, MU, KR, BG) if dark else (MU, INK, RU, INK)
    mv(T(sc, L, 0.30, 6, 0.2, "주간 지평  ·  그래픽 리포트 제48호", S("med", 7.5, c1, spc=1.0), check=False), lo)
    mv(T(sc, R - 6, 0.30, 6, 0.2, "축소 도시, 가람  ·  2026. 12. 7", S("med", 7.5, c1, spc=1.0), a="r", check=False), lo)
    mv(line(sc, L, 0.56, R, 0.56, rtop, 0.75), lo)
    mv(line(sc, L, 1.92, R, 1.92, rl, 0.75), lo)
    mv(line(sc, L, 6.84, R, 6.84, rl, 0.5), lo)
    mv(T(sc, 9.3, 6.97, 2.6, 0.2, "주간 지평 · 제48호", S("med", 7, c1, spc=0.8), a="r", check=False), lo)
    mv(D.field_box(sc.shapes, 12.0, 6.92, 0.683, 0.26, S(SER6, 10, fol), align="r"), lo)
for lo, dark in ((F, False), (V, True)):
    c1, fol = (T3, BG) if dark else (MU, INK)
    mv(T(sc, 9.3, 6.97, 2.6, 0.2, "주간 지평 · 제48호", S("med", 7, c1, spc=0.8), a="r", check=False), lo)
    mv(D.field_box(sc.shapes, 12.0, 6.92, 0.683, 0.26, S(SER6, 10, fol), align="r"), lo)
mv(T(sc, L, 0.29, 2.0, 0.42, "주간 지평", S(SER6, 21, INK, spc=-0.3), check=False), C)
mv(T(sc, 2.02, 0.45, 3.0, 0.2, "WEEKLY JIPYEONG", S("med", 7.5, MU, spc=2.2), check=False), C)
mv(line(sc, L, 0.86, R, 0.86, INK, 2.25), C)
mv(line(sc, L, 0.925, R, 0.925, INK, 0.5), C)

# ── 데이터 (모든 장이 이 표를 공유) ──
YRS = list(range(1990, 2051, 5))
POP = [842, 921, 986, 1034, 1062, 1041, 998, 941, 878, 812, 746, 683, 624]       # 천 명
DIST = ["중앙동", "북항동", "서천동", "남산동", "동림동", "신하동", "새빛지구", "온누리지구"]
KIND = ["구도심", "항만 배후 주거지", "산업단지 배후", "구도심 외곽", "1990년대 택지", "2000년대 택지", "2010년대 신도시", "2010년대 신도시"]
P25 = [68, 92, 109, 121, 143, 156, 134, 118]          # 합 941
P50 = [31, 48, 63, 76, 99, 112, 103, 92]              # 합 624
OLD = [36.8, 31.5, 27.2, 24.9, 23.0, 20.2, 16.2, 17.1]  # 65세 이상 %, 가중평균 23.4
VAC = [14.8, 12.6, 10.9, 9.4, 7.1, 5.3, 3.2, 2.4]       # 빈집률 %
VACN = [5620, 5170, 5010, 4890, 4120, 3230, 1730, 1200]  # 합 30,970호
HOUSE = [38.0, 41.0, 46.0, 52.0, 58.0, 61.0, 54.0, 50.0]  # 천 호, 합 400
CHG = [round((b / a - 1) * 100, 1) for a, b in zip(P25, P50)]
assert sum(P25) == 941 and sum(P50) == 624 and sum(VACN) == 30970 and sum(HOUSE) == 400

NOTES = {}

# ════════════════════ 01 표지 ════════════════════
s = D.slide(C, notes="[EI 01 표지] 마스트헤드(주간 지평 + 이중 룰)는 레이아웃에 고정돼 있다. 헤드라인은 3줄 이하 세리프 50pt, "
                     "그 아래 잉크 레드 짧은 룰 1개. 오른쪽 단위 점 그리드는 '1점 = 1만 명' 아이소타입이며 그룹을 풀어 채움/속빈 점 개수를 데이터에 맞게 바꾼다.")
T(s, R - 6.5, 0.47, 6.5, 0.2, "제48호  ·  2026년 12월 7일  ·  그래픽 리포트", S("med", 7.5, MU, spc=1.2), a="r", check=False)
kick(s, "그래픽 리포트 — 가람 특집", y=1.22)
ttl = P("세 명 중\n한 명이\n사라진다", S(SER6, 50, INK, spc=-1.5), lsp=56)
fill_tf(s.shapes.title.text_frame, ttl); _check_fit(ttl, 4.1, 2.5, label="cover")
line(s, L, 4.2, L + 1.45, 4.2, RED, 2.25)
fill_tf(body_ph(s).text_frame, P("가람시 인구는 2050년까지 31만 7천 명 줄어든다. 출생·고령·빈집·청년 유출, 네 개의 숫자로 따라간 축소 도시의 30년.",
                                 S("reg", 12.5, MU), ls=1.4))
T(s, L, 6.42, 4.0, 0.2, "글 한서윤  ·  그래픽 오도현  ·  데이터 지평데이터랩", S("reg", 8, MU), check=False)
g = Grp(s, "아이소타입 · 1점=1만 명 (94점)")
X0, Y0, PT, DD = 4.92, 1.18, 0.66, 0.5
for k in range(94):
    r_, c_ = divmod(k, 12)
    x, y = X0 + c_ * PT + DD / 2, Y0 + r_ * PT + DD / 2
    if k < 62:
        dot(g, x, y, DD, fill=DI)
    else:
        dot(g, x, y, DD, line=DI, lw=1.0)
dot(s, X0 + 0.06, 6.52, 0.12, fill=DI)
T(s, X0 + 0.2, 6.42, 3.0, 0.2, "2050년에도 남을 62만 4천 명", S("reg", 8.5, INK), check=False)
dot(s, X0 + 3.06, 6.52, 0.12, line=DI)
T(s, X0 + 3.2, 6.42, 3.0, 0.2, "2050년까지 줄어들 31만 7천 명", S("reg", 8.5, INK), check=False)
T(s, R - 2.4, 6.42, 2.4, 0.2, "1점 = 1만 명 · 2025년 94만 1천 명", S("reg", 8.5, MU), a="r", check=False)

# ════════════════════ 02 차례 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 잡지 차례면 원형. 왼쪽은 편집자의 말(잉크 레드 3줄 드롭캡), 오른쪽은 장 번호·제목·점선 리더·쪽 번호. "
                     "장을 늘리면 행 높이 1.08in를 유지하고 부록 행은 회색으로 낮춘다.")
kick(s, "차례"); title(s, "숫자 네 개로 읽는 축소 도시, 가람")
T(s, L, 2.2, 3.9, 0.22, "편집자의 말", S("med", 8.5, MU, spc=1.4), check=False)
yy = dropcap(s, L, 2.55, 3.85, "인구가 줄어드는 도시는 어느 날 갑자기 텅 비지 않는다. 학교 한 곳, 버스 노선 하나, 가게 몇 곳이 조용히 사라진다. "
             "이번 호는 가람시의 30년을 출생아·연령·빈집·이동, 네 갈래 숫자로 따라갔다. 모든 그래픽에서 점 하나는 실제 사람과 집의 묶음이다. "
             "장마다 그 단위를 적어 두었다.", S("reg", 10.5, INK), RED, lsp=16.5)
T(s, L, yy + 0.12, 3.85, 0.22, "— 그래픽데스크 오도현", S(SER4, 9.5, MU), check=False)
line(s, L, 4.55, L + 3.85, 4.55, INK, 0.75)
T(s, L, 4.66, 3.85, 0.22, "이 호의 단위 점", S("med", 8.5, MU, spc=1.4), check=False)
for i, (u, where) in enumerate((("1점 = 1만 명", "표지 · 들어가며 · 뒤표지"), ("1점 = 2만 명", "제1장 간지 스카이라인"),
                                ("1점 = 출생아 100명", "그래픽 02"), ("1점 = 주택 1천 호", "제2장 간지"), ("1점 = 100명", "제3장 간지"))):
    y = 5.0 + i * 0.32
    g = Grp(s, f"범례 · {u}")
    for k in range(4):
        dot(g, L + 0.06 + k * 0.15, y + 0.11, 0.1, fill=DI) if k < 3 else dot(g, L + 0.06 + k * 0.15, y + 0.11, 0.1, line=DI, lw=0.75)
    TR(s, L + 0.72, y, 3.15, 0.24, [(u + "   ", S("semi", 9, INK)), (where, S("reg", 8.5, MU))], check=False)
line(s, 4.78, 2.2, 4.78, 6.62, RU, 0.5)
rows = [("01", "사람이 줄어든다", "인구 곡선 · 출생아 · 연령 구조 · 주민의 목소리", "04"),
        ("02", "동네가 비어간다", "빈집 지도 · 동네별 빈집률 · 동별 인구 하강 · 동별 지표", "09"),
        ("03", "떠나는 사람, 남는 선택", "청년 순유출 · 하루 23명 · 가람 50년 · 2050년의 두 갈래", "14"),
        ("부록", "데이터 노트", "자료 · 추계 방법 · 용어 · 만든 사람들", "19")]
for i, (n, t_, sub, pg) in enumerate(rows):
    y = 2.22 + i * 1.08
    last = i == 3
    col = MU if last else INK
    T(s, 5.08, y - 0.04 if not last else y + 0.08, 0.95, 0.62, n, S(SER6, 34 if not last else 15, col, spc=-1), check=False)
    tst = S(SER6, 20, col, spc=-0.3)
    T(s, 6.05, y + 0.06, 5.6, 0.4, t_, tst, check=False)
    tw = text_fit_w(P(t_, tst))
    line(s, 6.05 + tw + 0.15, y + 0.36, R - 0.55, y + 0.36, RU, 1.0, dash="dot")
    T(s, R - 0.5, y + 0.06, 0.5, 0.4, pg, S(SER6, 20, col), a="r", check=False)
    T(s, 6.05, y + 0.52, 6.2, 0.24, sub, S("reg", 9.5, MU), check=False)
    if not last:
        line(s, 5.08, y + 0.96, R, y + 0.96, RU, 0.5)
src(s, "주: 쪽 번호는 이 템플릿의 슬라이드 번호다. 이 리포트의 도시·기관·인물·수치는 모두 가상이다.")

# ════════════════════ 03 숫자 하나 (쇼피스) ════════════════════
s = D.slide(F, notes="[EI 04 전면 그래픽] 리드 숫자 쇼피스. 250pt 세리프 숫자와 9.5pt 캡션의 스케일 대비가 핵심이다. 숫자를 바꾸면 아래 단위 점 줄(1점 = 1만 명)의 개수도 맞춘다. "
                     "오른쪽 단은 리드 문단과 잉크 레드 드롭캡.")
kick(s, "들어가며 — 숫자 하나", y=0.55)
big = P([("31.7", S(SER6, 250, INK, spc=-9)), ("만 명", S(SER6, 54, INK, spc=-1))], None, lsp=232)
if text_fit_w(big) > 8.7:
    WARN.append(f"[s03] big number {text_fit_w(big):.2f}in")
text(s, 0.42, 0.78, 8.8, 3.9, big, check=False)
line(s, L, 4.78, 8.95, 4.78, INK, 0.75)
T(s, L, 4.9, 6.2, 0.5, "2025년 94만 1천 명에서 2050년 62만 4천 명(추계)으로. 줄어드는 31만 7천 명은 지금 인구의 33.7%, 세 명 중 한 명꼴이다.",
  S("reg", 9.5, MU), ls=1.35)
T(s, L, 5.56, 6.0, 0.2, "1점 = 1만 명 · 2050년까지 줄어드는 32점", S("med", 8, MU, spc=0.6), check=False)
g = Grp(s, "아이소타입 · 줄어드는 32만 명")
for i in range(32):
    dot(g, L + 0.08 + i * 0.25, 5.98, 0.16, line=DI, lw=0.75)
line(s, 9.35, 0.9, 9.35, 6.62, RU, 0.5)
T(s, 9.6, 0.9, 3.08, 0.8, "꺾인 곡선은\n다시 오르지 않는다", S(SER6, 18, INK, spc=-0.3), lsp=23)
dropcap(s, 9.6, 1.92, 3.08, "가람시의 인구 곡선은 2010년 106만 2천 명에서 꺾였다. 이후 15년 동안 12만 1천 명이 줄었고, 앞으로 25년 동안은 그 2.6배인 "
        "31만 7천 명이 더 줄어든다. 감소가 빨라지는 이유는 세 갈래다. 아이가 덜 태어나고, 주민이 늙고, 젊은 사람이 떠난다. "
        "이 리포트는 그 세 갈래를 숫자와 그래픽으로 따라간다.", S("reg", 10.5, INK), RED, lsp=16.5)
T(s, L, 6.93, 8.0, 0.22, "출처: 가람시 주민등록 인구(2025), 지평데이터랩 인구추계 2026 중위 가정(가상).", S(SER4, 8, MU), check=False)

# ════════════════════ 04 간지 1 ════════════════════
def divider(num, ttl_, dek, nt):
    s = D.slide(V, notes=nt)
    kick(s, f"제{int(num)}장", dark=True, y=0.62)
    T(s, 0.48, 0.82, 3.6, 1.9, num, S(SER6, 130, BG, spc=-4), lsp=124, check=False)
    st = P(ttl_, S(SER6, 44, BG, spc=-1.0), lsp=50)
    fill_tf(s.shapes.title.text_frame, st); _check_fit(st, 4.6, 1.7, label="divider")
    fill_tf(body_ph(s).text_frame, P(dek, S("reg", 11, RU), ls=1.4))
    return s

s = divider("01", "사람이\n줄어든다", "인구 곡선 · 출생아 · 연령 구조. 가람의 인구는 2010년 정점 뒤 15년 동안 12만 1천 명이 줄었다.",
            "[EI 03 간지 · 잉크] 장 간지. 잉크 바탕에 130pt 장 번호와 44pt 제목. 오른쪽 점 스카이라인은 '1점 = 2만 명' 인구 아이소타입(속빈 점 = 추계)이며 "
            "그해 막대의 맨 위 점 하나만 잉크 레드로 '지금'을 표시한다.")
AX, AW, BASE, PP_, SD = 5.75, 6.933, 6.3, 0.19, 0.13
cp = AW / 13
for j, (yr, pop) in enumerate(zip(YRS, POP)):
    n = round(pop / 20)
    g = Grp(s, f"{yr} · {n}점")
    x0 = AX + j * cp + (cp - (PP_ + SD)) / 2 + SD / 2
    for k in range(n):
        x, y = x0 + (k % 2) * PP_, BASE - SD / 2 - (k // 2) * PP_
        if j == 7 and k == n - 1:
            dot(g, x, y, SD, fill=RED)
        elif j <= 7:
            dot(g, x, y, SD, fill=BG)
        else:
            dot(g, x, y, SD, line=T3, lw=0.75)
    lab = str(yr) if j <= 7 else f"{yr}E"
    T(s, AX + j * cp - 0.05, 6.4, cp + 0.1, 0.2, lab, S("med", 7.5, BG if j == 7 else T3), a="c", check=False)
def colc(j): return AX + j * cp + cp / 2
def coltop(n): return BASE - ((n - 1) // 2) * PP_ - SD
T(s, colc(4) - 0.8, coltop(53) - 0.3, 1.6, 0.2, "정점 106만 2천", S("med", 8, BG), a="c", check=False)
T(s, colc(7) - 0.8, coltop(47) - 0.3, 1.6, 0.2, "2025 · 94만 1천", S("semi", 8, BG), a="c", check=False)
T(s, R - 1.9, coltop(31) - 0.3, 1.9, 0.2, "2050 · 62만 4천(추계)", S("med", 8, T3), a="r", check=False)
T(s, L, 6.36, 4.6, 0.2, "1점 = 2만 명  ·  속빈 점은 추계", S("med", 8, T3, spc=0.6), check=False)

# ════════════════════ 05 히어로 라인 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 히어로 차트. 네이티브 꺾은선(실적 실선 + 추계 점선, 두 계열)이며 플롯 영역을 수동 레이아웃으로 고정했다. "
                     "데이터를 바꾸면 주석 핀(점 + 리더선 + 설명)과 추계 음영, 1990년 수준 기준선을 새 좌표로 옮긴다.")
kick(s, "제1장 사람 — 그래픽 01"); title(s, "가람시 인구는 2010년에 꺾였고, 2050년까지 41% 줄어든다")
fx_, fy_, fw_, fh_ = L, 2.1, CW, 4.55
pl = (0.07, 0.06, 0.80, 0.84)
X, W, Y, H = fx_ + pl[0] * fw_, pl[2] * fw_, fy_ + pl[1] * fh_, pl[3] * fh_
def hx(yr): return X + (yr - 1990) / 60 * W
def hy(v): return Y + H * (1 - v / 1200)
box(s, hx(2025), Y - 0.22, X + W - hx(2025), H + 0.22, fill=PZ)
T(s, hx(2025) + 0.1, Y - 0.19, 2.5, 0.2, "추계 구간 →", S("med", 8, MU, spc=0.6), check=False)
ar = poly(s, [(hx(y_), hy(v_)) for y_, v_ in zip(YRS[:8], POP[:8])] + [(hx(2025), Y + H), (hx(1990), Y + H)], fill=DI, alpha=0.07)
ar.name = "면적 · 실적"
ar2 = poly(s, [(hx(y_), hy(v_)) for y_, v_ in zip(YRS[7:], POP[7:])] + [(hx(2050), Y + H), (hx(2025), Y + H)], fill=DI, alpha=0.035)
ar2.name = "면적 · 추계"
for v, lab in ((500, "50만"), (1000, "100만 명")):
    line(s, X, hy(v), X + W, hy(v), RU, 0.5)
    T(s, L, hy(v) - 0.1, X - L - 0.08, 0.2, lab, S("reg", 8, MU), a="r", check=False)
cd = CategoryChartData()
cd.categories = [str(y) if y <= 2025 else f"{y}E" for y in YRS]
cd.add_series("실적", POP[:8] + [None] * 5, number_format="#,##0")
cd.add_series("추계", [None] * 7 + POP[7:], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(fx_), E(fy_), E(fw_), E(fh_), cd).chart
chart_base(ch, 9, MU, plot_layout=pl)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 1200; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MU, 9, line=RU)
midcat(ch)
sline(ch.plots[0].series[0], DI, 2.5); sline(ch.plots[0].series[1], DI, 2.5, dash=True)
chart_fonts(ch)
line(s, X, hy(842), X + W, hy(842), MU, 0.75, dash="dash")
T(s, hx(2033), hy(842) - 0.27, X + W - hx(2033), 0.2, "1990년 수준 84만 2천 명 — 2033년경 이 선 아래로", S("reg", 8, MU), a="r", check=False)
# 주석 핀
dot(s, hx(2010), hy(1062), 0.12, fill=DI)
line(s, hx(2010), hy(1062) - 0.08, hx(2010), 2.2, DI, 0.5)
TR(s, hx(2010) - 2.1, 2.08, 2.0, 0.5, [("2010년 정점\n", S("med", 8.5, MU)), ("106만 2천 명", S(SER6, 15, INK))], a="r", lsp=17, check=False)
line(s, hx(2025), hy(941) + 0.1, hx(2025), 4.02, RED, 0.75)
dot(s, hx(2025), hy(941), 0.18, fill=RED, line=BG, lw=1.5)
TR(s, hx(2025) + 0.1, 3.92, 2.6, 0.62, [("2025년 94만 1천 명\n", S("semi", 10, INK)), ("정점보다 12만 1천 명 적다", S("reg", 9, MU))], lsp=15, check=False)
dot(s, X + W, hy(624), 0.13, fill=BG, line=DI, lw=1.25)
TR(s, X + W + 0.14, hy(624) - 0.2, R - X - W - 0.14, 0.9,
   [("2050년 추계\n", S("med", 8.5, MU)), ("62만 4천 명\n", S(SER6, 15, INK)), (f"2025년 대비 {M}33.7%", S("reg", 8.5, MU))], lsp=17, check=False)
for yr, ytop, a_, b_ in ((2016, 5.42, "2016", "조선 협력사 구조조정"), (2022, 4.72, "2022", "65세 이상 20% 돌파")):
    line(s, hx(yr), Y + H, hx(yr), ytop, MU, 0.5)
    TR(s, hx(yr) + 0.06, ytop - 0.04, 1.9, 0.4, [(a_ + "  ", S("semi", 8, INK)), (b_, S("reg", 8, MU))], check=False)
src(s, "주: 각 연도 12월 31일 주민등록 인구(천 명). 2030년 이후는 중위 추계.\n출처: 가람시 주민등록 통계, 지평데이터랩 인구추계 2026(가상).")

# ════════════════════ 06 출생아 아이소타입 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 단위 점 아이소타입(1점 = 출생아 100명, 3단 세로 채움). 연도 띠마다 점 그룹이 따로 있다. "
                     "강조 연도 1개만 잉크 레드로 칠하고, 기준 연도와의 차이는 속빈 유령 점과 브래킷으로 보여 준다.")
kick(s, "제1장 사람 — 그래픽 02"); title(s, "30년 사이, 태어나는 아이는 열 명 중 셋으로 줄었다")
_lw = text_fit_w(P("1점 = 출생아 100명", S("med", 8.5, MU)))
dot(s, R - _lw - 0.12, 2.2, 0.11, fill=DI)
T(s, R - 1.8, 2.1, 1.8, 0.2, "1점 = 출생아 100명", S("med", 8.5, MU), a="r", check=False)
BX, BP, BD = 2.6, 0.165, 0.12
births = [(1995, 13800), (2005, 10900), (2015, 7600), (2025, 4100)]
for i, (yr, b) in enumerate(births):
    yt = 2.5 + i * 0.95
    n = b // 100
    T(s, L, yt - 0.1, 1.7, 0.45, str(yr), S(SER6, 26, RED if yr == 2025 else INK, spc=-0.5), check=False)
    g = Grp(s, f"출생아 {yr} · {n}점")
    tot = 138 if yr == 2025 else n
    for k in range(tot):
        c_, r_ = divmod(k, 3)
        x, y = BX + c_ * BP + BD / 2, yt + r_ * BP + BD / 2
        if k < n:
            dot(g, x, y, BD, fill=RED if yr == 2025 else DI)
        else:
            dot(g, x, y, BD, line=RU, lw=0.5)
    endx = BX + math.ceil(tot / 3) * BP + 0.1
    T(s, endx, yt + 0.02, 2.0, 0.42, f"{b:,}명", S(SER6, 20, RED if yr == 2025 else INK), check=False)
    if yr == 2025:
        gx0 = BX + math.ceil(n / 3) * BP + 0.02
        gx1 = BX + 46 * BP - 0.04
        yb = yt - 0.14
        line(s, gx0, yb, gx1, yb, MU, 0.5)
        line(s, gx0, yb, gx0, yb + 0.07, MU, 0.5); line(s, gx1, yb, gx1, yb + 0.07, MU, 0.5)
        T(s, gx0, yb - 0.24, gx1 - gx0, 0.2, f"1995년보다 9,700명 적다 ({M}70.3%)", S("med", 8.5, MU), a="c", check=False)
line(s, L, 6.12, R, 6.12, RU, 0.5)
TR(s, L, 6.2, 5.6, 0.45, [("2021  ", S("semi", 9, INK)), ("출생아가 처음으로 5천 명 아래(4,870명)로 내려갔다.", S("reg", 9, MU))], check=False)
TR(s, cx(6), 6.2, 6.0, 0.45, [("2025  ", S("semi", 9, INK)), ("같은 해 사망자는 9,300명. 사망이 출생보다 5,200명 많았다.", S("reg", 9, MU))], check=False)
src(s, "주: 각 연도 출생 신고 기준. 점은 100명 단위로 내림.\n출처: 가람시 인구동향 연보(가상).")

# ════════════════════ 07 연령 구조 누적 막대 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 네이티브 누적 세로 막대. 강조 대상(65세 이상)을 맨 아래 계열로 두어 기준선에서 비교되게 했고, 막대 사이 점선이 그 높이를 잇는다. "
                     "합계 라벨·직접 라벨·점선 커넥터는 오버레이 도형이므로 데이터가 바뀌면 함께 옮긴다.")
kick(s, "제1장 사람 — 그래픽 03"); title(s, "2050년, 가람 주민 열 명 중 네 명은 65세 이상이다")
T(s, L, 2.12, 5.0, 0.2, "연령별 인구, 2000–2050E (천 명)", S("semi", 9.5, INK), check=False)
cats = ["2000", "2010", "2025", "2040E", "2050E"]
v65 = [74, 102, 220, 257, 258]; v15 = [715, 790, 618, 427, 315]; v0 = [197, 170, 103, 62, 51]
tot = [a + b + c for a, b, c in zip(v65, v15, v0)]
assert tot == [986, 1062, 941, 746, 624]
cd = CategoryChartData(); cd.categories = cats
cd.add_series("65세 이상", v65, number_format="0"); cd.add_series("15~64세", v15, number_format="0"); cd.add_series("0~14세", v0, number_format="0")
fx_, fy_, fw_, fh_ = L, 2.3, 7.0, 4.35
pl = (0.02, 0.09, 0.96, 0.82); GAP = 85
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(fx_), E(fy_), E(fw_), E(fh_), cd).chart
chart_base(ch, 9, MU, plot_layout=pl)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 1100; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, INK, 10, line=RU)
plo = ch.plots[0]; plo.gap_width = GAP; plo.overlap = 100
for i, (c_, lc) in enumerate(((DI, BG), (RU, INK), (T3, INK))):
    sr = plo.series[i]; fill_of(sr.format, c_, line=BG, lw=0.75)
    dl = sr.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.CENTER
    dl.font.size = Pt(8.5); dl.font.color.rgb = rgb(lc)
fill_of(plo.series[0].points[4].format, RED, line=BG, lw=0.75)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(fx_, fy_, fw_, fh_, pl, 5, GAP, 1100)
for i in range(5):
    T(s, cc(i) - 0.6, vy(tot[i]) - 0.27, 1.2, 0.22, f"{tot[i]:,}", S("semi", 9.5, INK), a="c", check=False)
    if i < 4:
        line(s, cc(i) + bw / 2, vy(v65[i]), cc(i + 1) - bw / 2, vy(v65[i + 1]), MU, 0.75, dash="dash")
lx = cc(4) + bw / 2 + 0.1
for yv, lab, st in ((v65[4] / 2, "65세 이상", S("semi", 9, RED)), (v65[4] + v15[4] / 2, "15~64세", S("med", 9, INK)),
                    (v65[4] + v15[4] + v0[4] / 2 + 12, "0~14세", S("med", 9, MU))):
    T(s, lx, vy(yv) - 0.1, 1.0, 0.2, lab, st, check=False)
line(s, 8.62, 2.2, 8.62, 6.62, RU, 0.5)
kick(s, "65세 이상 비중 · 2050년 추계", y=2.18, x=8.9, w=3.8)
TR(s, 8.84, 2.42, 3.85, 1.0, [("41.3", S(SER6, 64, INK, spc=-1.5)), ("%", S(SER6, 30, INK))], lsp=66, check=False)
T(s, 8.9, 3.44, 3.8, 0.22, "2000년 7.5% → 2025년 23.4% → 2050년 41.3%", S("reg", 9, MU), check=False)
T(s, 8.9, 3.8, 3.78, 1.0, "65세 이상은 2000년 7만 4천 명에서 2050년 25만 8천 명으로 3.5배가 된다. 같은 기간 15~64세는 71만 5천 명에서 31만 5천 명으로 56% 줄어든다.",
  S("reg", 10, INK), lsp=15)
kick(s, "65세 이상 1명을 받치는 15~64세", y=4.98, x=8.9, w=3.8)
for i, (yr, v) in enumerate((("2000", 9.7), ("2025", 2.8), ("2050E", 1.2))):
    y = 5.26 + i * 0.36
    T(s, 8.9, y + 0.06, 0.8, 0.22, yr, S("reg", 9.5, MU), check=False)
    bwid = v / 9.7 * 2.05
    box(s, 9.75, y + 0.13, bwid, 0.1, fill=DI)
    T(s, 9.75 + bwid + 0.08, y + 0.05, 0.9, 0.24, f"{v}명", S("semi", 10, INK), check=False)
    line(s, 8.9, y + 0.36, R, y + 0.36, RU, 0.5)
src(s, "주: 2040·2050년은 중위 추계. 부양 인구 = 15~64세 ÷ 65세 이상.\n출처: 가람시 주민등록 통계, 지평데이터랩 인구추계 2026(가상).")

# ════════════════════ 08 풀쿼트 ════════════════════
s = D.slide(F, notes="[EI 04 전면 그래픽] 풀쿼트(임팩트) 원형. 잉크 레드는 여는 따옴표 하나에만 쓴다. 인용은 32pt 세리프 4줄 이하, 출처는 이름(나이)·관계·인터뷰 시점. "
                     "오른쪽 단은 인용을 받치는 숫자 1개를 단위 점으로 보여 준다.")
kick(s, "제1장 사람 — 목소리", y=0.55)
T(s, 0.52, 0.98, 2.0, 2.2, "“", S(SER6, 200, RED), lsp=200, check=False)
T(s, cx(1), 2.0, sp(8), 2.7, "학교가 문을 닫기 전에 골목에서 아이들 목소리가 먼저 사라졌어요. 요즘은 공책보다 돋보기가 더 많이 팔립니다.",
  S(SER5, 32, INK, spc=-0.5), lsp=46)
line(s, cx(1), 4.92, cx(1) + 0.6, 4.92, INK, 0.75)
TR(s, cx(1), 5.04, sp(8), 0.5, [("윤정자(71)  ", S("semi", 11, INK)), ("중앙동에서 38년째 문구점을 하는 주민 · 2026년 10월 인터뷰", S("reg", 10, MU))], check=False)
line(s, 10.15, 0.9, 10.15, 6.62, RU, 0.5)
kick(s, "중앙동 초등학교", y=2.0, x=10.4, w=2.3)
g = Grp(s, "아이소타입 · 학교 6곳")
for k in range(6):
    r_, c_ = divmod(k, 3)
    x, y = 10.4 + 0.22 + c_ * 0.5, 2.55 + r_ * 0.5
    dot(g, x, y, 0.36, fill=DI) if k < 2 else dot(g, x, y, 0.36, line=DI, lw=1.0)
T(s, 10.4, 3.35, 2.3, 0.4, "6곳 → 2곳", S(SER6, 20, INK, spc=-0.3), check=False)
T(s, 10.4, 3.8, 2.28, 0.7, "2005년과 2025년. 문을 닫은 4곳 중 3곳은 지금 빈 건물이다.", S("reg", 9, MU), lsp=13.5)
line(s, 10.4, 4.72, R, 4.72, RU, 0.5)
kick(s, "중앙동 인구", y=4.86, x=10.4, w=2.3)
T(s, 10.4, 5.1, 2.3, 0.4, "6만 8천 → 3만 1천", S(SER6, 15, INK), check=False)
T(s, 10.4, 5.48, 2.28, 0.5, "2025년 → 2050년 추계, 감소율 54.4%로 8개 동 중 1위", S("reg", 9, MU), lsp=13.5)
T(s, L, 6.93, 8.0, 0.22, "인터뷰 정리 한서윤. 학교 수: 가람시 교육지원청 학교 현황(가상), 2025.", S(SER4, 8, MU), check=False)

# ════════════════════ 09 간지 2 ════════════════════
s = divider("02", "동네가\n비어간다", "빈집 지도 · 동네별 빈집률 · 동별 인구 하강 · 동별 지표. 가람시 주택 40만 호 가운데 3만 1천 호가 비어 있다.",
            "[EI 03 간지 · 잉크] 장 간지. 점 행렬 400개는 '1점 = 주택 1천 호'이고 속빈 점 31개가 빈집이다. 속빈 점은 구도심 쪽(왼쪽 위)에 몰리게 배치했다. "
            "다른 주제로 바꿀 때도 단위와 총점을 오른쪽 아래 범례에 적는다.")
GX, GY, GPT, GD = 5.75, 1.25, 0.2818, 0.17
random.seed(48)
cells = [(r_, c_) for r_ in range(16) for c_ in range(25)]
score = {rc: math.exp(-((rc[1] - 6) ** 2 + (rc[0] - 5) ** 2) / (2 * 4.2 ** 2)) * random.random() for rc in cells}
hollow = set(sorted(cells, key=lambda rc: -score[rc])[:31])
g = Grp(s, "아이소타입 · 주택 400점 (빈집 31)")
for (r_, c_) in cells:
    x, y = GX + c_ * GPT + GD / 2, GY + r_ * GPT + GD / 2
    dot(g, x, y, GD, line=BG, lw=0.75) if (r_, c_) in hollow else dot(g, x, y, GD, fill=BG, alpha=0.82)
T(s, GX, 5.92, 6.9, 0.2, "● 사람이 사는 집   ○ 1년 이상 빈집   ·   1점 = 1천 호, 400점 중 빈집 31점", S("med", 8, T3, spc=0.4), check=False)

# ════════════════════ 10 빈집 타일 지도 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 타일 지도(카토그램) 원형. 행정구역을 같은 크기 정사각형으로 단순화하고 값 구간을 잉크 명도 4단계로 칠한다. "
                     "잉크 레드는 면이 아니라 강조 구역의 외곽선 1개에만 쓴다. 바다는 헤어라인 필드로 표시한다.")
kick(s, "제2장 동네 — 그래픽 04"); title(s, "빈집은 구도심에 몰렸다 — 중앙동은 일곱 집 중 한 집이 비었다")
TS, TP, TX, TY = 1.3, 1.37, 0.95, 2.3
pos = {"북항동": (1, 0), "동림동": (2, 0), "서천동": (0, 1), "중앙동": (1, 1), "신하동": (2, 1), "새빛지구": (3, 1), "남산동": (1, 2), "온누리지구": (2, 2)}
def cls(v): return (DI, BG) if v >= 12 else (MU, BG) if v >= 9 else (T3, INK) if v >= 5 else (T4, INK)
for yy_ in [TY + i * 0.1 for i in range(int(1.3 / 0.1) + 1)] + [TY + 2 * TP + i * 0.1 for i in range(int(1.3 / 0.1) + 1)]:
    line(s, L, yy_, TX + TS, yy_, RU, 0.5)
box(s, 0.78, TY + 0.5, 0.9, 0.26, fill=BG, paras=P("가람만", S(SER4, 9, MU), a="c"), inset=0.02, anchor="m")
for i, nm in enumerate(DIST):
    c_, r_ = pos[nm]
    x, y = TX + c_ * TP, TY + r_ * TP
    fc, tc = cls(VAC[i])
    box(s, x, y, TS, TS, fill=fc)
    T(s, x + 0.1, y + 0.09, TS - 0.15, 0.22, nm, S("semi", 9.5, tc), check=False)
    T(s, x + 0.1, y + 0.62, TS - 0.15, 0.42, f"{VAC[i]}%", S(SER6, 22, tc, spc=-0.5), check=False)
    T(s, x + 0.1, y + 1.02, TS - 0.15, 0.2, f"빈집 {VACN[i]:,}호", S("reg", 7.5, tc), check=False)
    if nm == "중앙동":
        box(s, x - 0.045, y - 0.045, TS + 0.09, TS + 0.09, line=RED, lw=2.0)
line(s, 7.4, 2.2, 7.4, 6.62, RU, 0.5)
RX = 7.7; RW = R - RX
kick(s, "빈집률 · 2025", y=2.18, x=RX, w=RW)
for i, (c_, lab) in enumerate(((DI, "12% 이상"), (MU, "9~12%"), (T3, "5~9%"), (T4, "5% 미만"))):
    box(s, RX + i * 1.22, 2.5, 0.36, 0.16, fill=c_)
    T(s, RX + i * 1.22 + 0.42, 2.46, 0.8, 0.22, lab, S("reg", 8.5, INK), check=False)
TR(s, RX - 0.04, 2.9, RW, 0.9, [("35", S(SER6, 54, INK, spc=-1)), ("%", S(SER6, 26, INK))], lsp=58, check=False)
T(s, RX, 3.74, RW, 0.22, "중앙·북항 두 동에 몰린 빈집 비중 (1만 790호 ÷ 3만 970호)", S("reg", 9, MU), check=False)
dropcap(s, RX, 4.18, RW, "가람시 주택 40만 호 가운데 3만 970호(7.7%)가 1년 넘게 비어 있다. 중앙동과 북항동 두 곳에 1만 790호가 몰렸다. "
        "두 동은 1970~80년대 산업단지 배후 주거지로 지어졌고, 주민 셋 중 한 명이 65세 이상이다.", S("reg", 10.5, INK), INK, lsp=16)
src(s, "주: 빈집 = 1년 이상 주민등록 세대가 없고 전기·수도 사용량이 기준 이하인 주택. 타일 위치는 실제 경계를 단순화했다.\n출처: 가람시 빈집 실태조사 2025(가상).", w=9.0)

# ════════════════════ 11 빈집률 가로 막대 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 네이티브 가로 막대(내림차순, 범례 없음, 직접 라벨). 강조 막대 1개만 잉크 레드. 시 평균 점선은 오버레이이므로 값이 바뀌면 x 좌표를 다시 계산한다. "
                     "오른쪽 10×10 점 행렬은 강조 막대의 값을 '100채 중 몇 채'로 다시 읽어 준다.")
kick(s, "제2장 동네 — 그래픽 05"); title(s, "동네별 빈집률은 2.4%에서 14.8%까지, 여섯 배 벌어진다")
T(s, L, 2.12, 5.0, 0.2, "동·지구별 빈집률, 2025 (%)", S("semi", 9.5, INK), check=False)
cd = CategoryChartData(); cd.categories = DIST; cd.add_series("빈집률", VAC, number_format='0.0"%"')
fx_, fy_, fw_, fh_ = L, 2.4, 7.9, 4.25
pl = (0.14, 0.04, 0.76, 0.93); GAP = 60
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(fx_), E(fy_), E(fw_), E(fh_), cd).chart
chart_base(ch, 10, INK, plot_layout=pl)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 16; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, INK, 10, line=RU)
ch.category_axis.reverse_order = True
plo = ch.plots[0]; plo.gap_width = GAP
sr = plo.series[0]; fill_of(sr.format, DI); fill_of(sr.points[0].format, RED)
dl = sr.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(10); dl.font.bold = True; dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
cc, bh, vx, (PX, PY, PW, PH) = bar_geom(fx_, fy_, fw_, fh_, pl, 8, GAP, 16, horizontal=True)
line(s, vx(7.7), PY - 0.12, vx(7.7), PY + PH, MU, 0.75, dash="dash")
T(s, vx(7.7) + 0.06, PY - 0.2, 1.6, 0.2, "시 평균 7.7%", S("semi", 8.5, MU), check=False)
line(s, 8.75, 2.2, 8.75, 6.62, RU, 0.5)
T(s, 9.0, 2.2, 3.68, 0.7, "중앙동, 집 100채 중\n15채가 비었다", S(SER6, 16, INK, spc=-0.3), lsp=21)
g = Grp(s, "아이소타입 · 100채 중 15채")
for k in range(100):
    r_, c_ = divmod(k, 10)
    x, y = 9.0 + c_ * 0.3 + 0.105, 3.08 + r_ * 0.3 + 0.105
    dot(g, x, y, 0.21, line=RED, lw=1.0) if k >= 85 else dot(g, x, y, 0.21, fill=DI)
T(s, 9.0, 6.1, 3.68, 0.4, "● 사람이 사는 집  ○ 1년 이상 빈집\n빈집률 14.8%를 100채 단위로 반올림", S("reg", 8, MU), lsp=11.5, check=False)
src(s, "주: 빈집률 = 빈집 ÷ 전체 주택. 시 평균은 주택 수 가중 평균(3만 970호 ÷ 40만 호).\n출처: 가람시 빈집 실태조사 2025(가상).")

# ════════════════════ 12 슬로프 (잉크) ════════════════════
s = D.slide(K, notes="[EI 05 잉크 데이터] 잉크 바탕 데이터 장(리듬용). 네이티브 꺾은선 2점 슬로프 차트로, 계열 하나가 동 하나다. 강조 계열 1개만 잉크 레드 3pt, 나머지는 룰 색 1.25pt. "
                     "양 끝 라벨은 겹치지 않게 밀어낸 오버레이 텍스트이므로 값이 바뀌면 build.py의 repel 계산을 다시 돌리거나 손으로 0.2in 간격을 유지한다.")
kick(s, "제2장 동네 — 그래픽 06", dark=True); title(s, "25년 뒤 중앙동 인구는 지금의 절반 아래로 줄어든다", dark=True)
fx_, fy_, fw_, fh_ = 3.3, 2.35, 4.6, 4.2
pl = (0.04, 0.06, 0.92, 0.86)
X, W, Y, H = fx_ + pl[0] * fw_, pl[2] * fw_, fy_ + pl[1] * fh_, pl[3] * fh_
def sy(v): return Y + H * (1 - v / 170)
cd = CategoryChartData(); cd.categories = ["2025", "2050E"]
order = list(range(1, 8)) + [0]
for i in order:
    cd.add_series(DIST[i], (P25[i], P50[i]), number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(fx_), E(fy_), E(fw_), E(fh_), cd).chart
chart_base(ch, 9, RU, plot_layout=pl)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 170; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, visible=False)
midcat(ch)
for k, i in enumerate(order):
    sline(ch.plots[0].series[k], RED if i == 0 else RU, 3.0 if i == 0 else 1.25, marker=True, msize=6 if i == 0 else 4)
chart_fonts(ch)
T(s, X - 0.6, 2.06, 1.2, 0.3, "2025", S(SER6, 14, BG), a="c", check=False)
T(s, X + W - 0.6, 2.06, 1.2, 0.3, "2050E", S(SER6, 14, BG), a="c", check=False)
line(s, X, Y + H + 0.06, X + W, Y + H + 0.06, KR, 0.75)
T(s, X, Y + H + 0.1, W, 0.2, "8개 동·지구 인구 (천 명) · 세로축 0에서 시작", S("reg", 8, T3), a="c", check=False)
ly = repel([sy(v) for v in P25], 0.21, Y - 0.1, Y + H)
ry = repel([sy(v) for v in P50], 0.21, Y - 0.1, Y + H)
for i in range(8):
    hi = i == 0
    TR(s, X - 2.85, ly[i] - 0.11, 2.7, 0.22, [(DIST[i] + "   ", S("semi" if hi else "reg", 9.5, BG if hi else RU)),
                                               (str(P25[i]), S("semi", 10, RED if hi else BG))], a="r", check=False)
    TR(s, X + W + 0.15, ry[i] - 0.11, 2.6, 0.22, [(str(P50[i]) + "   ", S("semi", 10, RED if hi else BG)),
                                                  (DIST[i] + "  ", S("semi" if hi else "reg", 9.5, BG if hi else RU)),
                                                  (fmt(CHG[i]), S("reg", 9, RED if hi else T3))], check=False)
    if abs(ly[i] - sy(P25[i])) > 0.03:
        line(s, X - 0.05, sy(P25[i]), X - 0.13, ly[i], MU, 0.5)
    if abs(ry[i] - sy(P50[i])) > 0.03:
        line(s, X + W + 0.05, sy(P50[i]), X + W + 0.13, ry[i], MU, 0.5)
line(s, 10.5, 2.2, 10.5, 6.62, KR, 0.5)
kick(s, "가람시 전체", dark=True, y=2.2, x=10.75, w=1.9)
T(s, 10.72, 2.45, 2.0, 0.65, f"{M}33.7%", S(SER6, 32, BG, spc=-0.8), check=False)
T(s, 10.75, 3.08, 1.95, 0.22, "94만 1천 → 62만 4천 명", S("reg", 9, RU), check=False)
line(s, 10.75, 3.55, R, 3.55, KR, 0.5)
kick(s, "감소율 1위", dark=True, y=3.7, x=10.75, w=1.9)
TR(s, 10.75, 3.95, 1.95, 0.4, [("중앙동 ", S(SER6, 15, BG)), (f"{M}54.4%", S(SER6, 15, RED))], check=False)
T(s, 10.75, 4.33, 1.95, 0.42, "6만 8천 → 3만 1천 명.\n2050년에 절반 아래로.", S("reg", 9, RU), lsp=13, check=False)
line(s, 10.75, 4.95, R, 4.95, KR, 0.5)
kick(s, "감소율 최저", dark=True, y=5.1, x=10.75, w=1.9)
T(s, 10.75, 5.35, 1.95, 0.4, f"온누리지구 {M}22.0%", S(SER6, 15, BG), check=False)
T(s, 10.75, 5.73, 1.95, 0.42, "2010년대 신도시.\n11만 8천 → 9만 2천 명.", S("reg", 9, RU), lsp=13, check=False)
src(s, "주: 2050년은 동별 코호트 추계의 합을 시 전체 추계(62만 4천 명)에 맞춰 조정.\n출처: 지평데이터랩 인구추계 2026(가상).", dark=True)

# ════════════════════ 13 동별 지표 표 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 네이티브 표 원형. 헤더 아래 잉크 룰, 행 사이 0.5pt 룰, 합계 위 잉크 룰. 셀 채움은 쓰지 않는다. "
                     "'감소 폭' 열의 미니 막대는 표 위에 얹은 도형이며 |증감률| ÷ 60% × 열 폭으로 그린다. 강조 행 1개만 잉크 레드.")
kick(s, "제2장 동네 — 표 01"); title(s, "가장 빨리 줄어드는 동이 가장 늙었고, 빈집도 가장 많다")
colw = [1.45, 1.9, 1.25, 1.25, 1.05, 1.95, 1.2, 1.0, 0.983]
rowh = [0.55] + [0.43] * 8 + [0.48]
tb = Table(s, L, 2.18, colw, rowh, name="동별 지표 표")
hdr = ["구역", "성격", "인구 2025\n천 명", "인구 2050E\n천 명", "증감률", "감소 폭", "65세 이상\n2025", "빈집률\n2025", "주택\n천 호"]
HS = S("med", 8, MU, spc=0.4)
for c_, h_ in enumerate(hdr):
    tb.cell(0, c_, P(h_, HS, a="l" if c_ in (0, 1, 5) else "r", ls=1.1), anchor="b", mb=0.06)
tb.hline(0, INK, 0.75)
for i in range(8):
    r_ = i + 1; hi = i == 0
    vals = [DIST[i], KIND[i], f"{P25[i]}", f"{P50[i]}", fmt(CHG[i]), "", f"{OLD[i]}%", f"{VAC[i]}%", f"{HOUSE[i]:.1f}"]
    for c_, v in enumerate(vals):
        if c_ == 0:
            st = S("semi", 10.5, INK)
        elif c_ == 1:
            st = S("reg", 9.5, MU)
        elif c_ == 4:
            st = S("semi", 10.5, RED if hi else INK)
        else:
            st = S("reg", 10.5, INK)
        tb.cell(r_, c_, P(v, st, a="l" if c_ in (0, 1, 5) else "r"))
    tb.hline(r_, RU, 0.5)
tv = ["가람시 전체", "", "941", "624", f"{M}33.7%", "", "23.4%", "7.7%", "400.0"]
for c_, v in enumerate(tv):
    tb.cell(9, c_, P(v, S("semi", 10.5, INK), a="l" if c_ in (0, 1, 5) else "r"))
tb.hline(9, INK, 0.75, side="T"); tb.hline(8, INK, 0.75)
tb.finalize()
for i in range(9):
    x, y, w, h = tb.cell_xy(i + 1, 5)
    v = abs(CHG[i]) if i < 8 else 33.7
    bwid = v / 60 * (w - 0.25)
    if i < 8:
        box(s, x + 0.08, y + h / 2 - 0.06, bwid, 0.12, fill=RED if i == 0 else DI)
    else:
        box(s, x + 0.08, y + h / 2 - 0.06, bwid, 0.12, line=DI, lw=0.75)
src(s, "주: 증감률은 2025→2050E. 65세 이상은 동별 주민 중 비중, 시 전체는 인구 가중 평균.\n출처: 가람시 주민등록 통계, 빈집 실태조사 2025, 지평데이터랩 인구추계 2026(가상).", w=9.0)

# ════════════════════ 14 간지 3 ════════════════════
s = divider("03", "떠나는 사람,\n남는 선택", "청년 순유출 · 하루 23명 · 가람 50년 · 2050년의 두 갈래. 해마다 20~34세 8,400명이 가람을 떠난다.",
            "[EI 03 간지 · 잉크] 장 간지. 점 흐름 84개는 '1점 = 100명'(연 8,400명)이고 세 갈래 길이가 목적지별 인원에 비례한다. "
            "가장 큰 갈래의 맨 앞 점 하나만 잉크 레드다.")
SX, SY = 5.95, 4.0
streams = [("수도권 5,100명", 51, -22), ("인근 광역시 1,900명", 19, 0), ("기타 1,400명", 14, 22)]
for nm, n, ang in streams:
    g = Grp(s, f"흐름 · {nm}")
    ux, uy = math.cos(math.radians(ang)), math.sin(math.radians(ang))
    nx, ny = -uy, ux
    rows_ = math.ceil(n / 3)
    k = 0
    for r_ in range(rows_):
        dd = 0.5 + r_ * 0.42
        for lane in (0, -1, 1):
            if k >= n:
                break
            x, y = SX + ux * dd + nx * lane * 0.16, SY + uy * dd + ny * lane * 0.16
            lead = nm.startswith("수도권") and r_ == rows_ - 1 and lane == 0
            dot(g, x, y, 0.12, fill=RED if lead else BG, alpha=None if lead else max(0.3, 1 - dd / 9.5))
            k += 1
    ex, ey = SX + ux * (dd + 0.3), SY + uy * (dd + 0.3)
    if ang < 0:
        T(s, ex - 2.4, ey - 0.42, 2.4, 0.22, nm, S("semi", 9, BG), a="r", check=False)
    else:
        T(s, ex + 0.05, ey - 0.11, 2.4, 0.22, nm, S("semi", 9, BG if ang == 0 else RU), check=False)
dot(s, SX, SY, 0.2, fill=BG)
T(s, SX - 1.25, SY - 0.11, 1.1, 0.22, "가람시", S(SER6, 11, BG), a="r", check=False)
T(s, L, 6.36, 4.6, 0.2, "1점 = 100명  ·  20~34세 순유출, 2025년", S("med", 8, T3, spc=0.6), check=False)

# ════════════════════ 15 이동 흐름 (생키) ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 흐름(생키) 다이어그램. 띠 두께 = 인원(3.4in = 8,400명)이며 자유형 도형(poly)으로 그렸다. 핵심 수치 1개만 잉크 레드. "
                     "목적지를 바꾸면 build.py의 band() 좌표를 다시 계산하고, 오른쪽 '떠나는 이유'는 합이 100%인지 확인한다.")
kick(s, "제3장 이동 — 그래픽 07"); title(s, "청년 8,400명이 해마다 떠나고, 열에 여섯은 수도권으로 간다")
TR(s, L, 3.35, 1.62, 1.6, [("가람시\n", S(SER6, 16, INK)), ("20~34세 순유출\n", S("reg", 9, MU)), ("연 8,400명", S(SER6, 19, INK))], lsp=24, check=False)
NX0, NX1, FX = 2.3, 2.42, 7.0
HT = 3.4; sc_ = HT / 8400
flows = [("수도권", 5100, "60.7%", DI), ("인근 광역시", 1900, "22.6%", MU), ("기타 지역", 1400, "16.7%", T3)]
yl, yr_ = 2.6, 2.3
box(s, NX0, 2.6, NX1 - NX0, HT, fill=INK)
for nm, v, pct, c_ in flows:
    h = v * sc_
    band(s, NX1, FX, yl, yl + h, yr_, yr_ + h, c_)
    box(s, FX, yr_, 0.12, h, fill=INK)
    mid = yr_ + h / 2
    if nm == "수도권":
        T(s, FX + 0.3, mid - 0.68, 2.6, 0.24, nm, S("semi", 11, INK), check=False)
        T(s, FX + 0.26, mid - 0.44, 2.6, 0.72, pct, S(SER6, 44, RED, spc=-1), lsp=48, check=False)
        T(s, FX + 0.3, mid + 0.3, 2.6, 0.22, "5,100명", S("reg", 10, MU), check=False)
    else:
        TR(s, FX + 0.3, mid - 0.2, 2.65, 0.4, [(nm + "  ", S("semi", 11, INK)), (pct, S(SER6, 18, INK))], check=False)
        T(s, FX + 0.3, mid + 0.14, 2.6, 0.22, f"{v:,}명", S("reg", 9, MU), check=False)
    yl += h; yr_ += h + 0.3
line(s, 10.0, 2.2, 10.0, 6.62, RU, 0.5)
kick(s, "떠나는 이유 (n=1,200)", y=2.2, x=10.25, w=2.43)
for i, (nm, v) in enumerate((("일자리", 52), ("교육·진학", 21), ("주거", 12), ("기타", 15))):
    y = 2.55 + i * 0.62
    T(s, 10.25, y, 1.6, 0.24, nm, S("reg", 10, INK), check=False)
    T(s, R - 0.8, y, 0.8, 0.24, f"{v}%", S("semi", 10, INK), a="r", check=False)
    box(s, 10.25, y + 0.3, v / 52 * 2.43, 0.09, fill=DI)
    line(s, 10.25, y + 0.52, R, y + 0.52, RU, 0.5)
T(s, 10.25, 5.08, 2.43, 1.2, "떠난 사람 둘 중 한 명은 일자리를 이유로 꼽았다. 2016년 조선 협력사 구조조정 뒤 20대 일자리는 아직 회복되지 않았다.",
  S("reg", 9, MU), lsp=13.5)
src(s, "주: 순유출 = 전출 − 전입, 2025년. 이유는 복수 응답이 아닌 주된 이유 1개.\n출처: 가람시 인구이동 통계, 지평데이터랩 전출자 조사 2026(가상).", w=9.0)

# ════════════════════ 16 하루 23명 (쇼피스) ════════════════════
s = D.slide(F, notes="[EI 04 전면 그래픽] 숫자 쇼피스 2. 300pt 잉크 레드 숫자(핵심 수치 1개)와 '명' 64pt의 대비, 화면 밖으로 잘려 나가는 23개 점 줄(1점 = 1명)이 장치다. "
                     "점 줄은 오른쪽으로 갈수록 간격이 벌어지고 흐려진다. 숫자를 바꾸면 점 개수를 맞춘다.")
kick(s, "제3장 이동 — 하루의 숫자", y=0.55)
big = P([("23", S(SER6, 300, RED, spc=-12)), ("명", S(SER6, 64, INK))], None, lsp=280)
text(s, 0.38, 0.62, 6.4, 4.3, big, check=False)
T(s, L, 4.86, 5.6, 0.5, "매일 가람을 떠나는 20~34세 순유출 인구. 연 8,400명 ÷ 365일 = 23.0명(2025년).", S("reg", 9.5, MU), ls=1.35)
line(s, 7.05, 0.9, 7.05, 5.35, RU, 0.5)
T(s, 7.3, 0.95, 5.38, 0.9, "줄어드는 속도의\n절반 이상은 이동이다", S(SER6, 22, INK, spc=-0.4), lsp=28)
T(s, 7.3, 1.95, 5.38, 0.5, "2025년 가람 인구는 1만 3,100명 줄었다. 사망이 출생보다 5,200명 많았고, 전출이 전입보다 7,900명 많았다.",
  S("reg", 10.5, INK), lsp=16)
kick(s, "2025년 인구 감소 1만 3,100명의 구성", y=2.85, x=7.3, w=5.3)
wm = 7900 / 13100 * 5.38
box(s, 7.3, 3.15, wm, 0.42, fill=DI, paras=P("이동 7,900명 · 60%", S("semi", 9.5, BG)), anchor="m", inset=0.1)
box(s, 7.3 + wm, 3.15, 5.38 - wm, 0.42, fill=RU, paras=P("자연 감소 5,200명 · 40%", S("semi", 9.5, INK)), anchor="m", inset=0.1)
T(s, 7.3, 3.7, 5.38, 0.9, "20~34세만 보면 해마다 8,400명이 빠져나가고, 다른 연령대에서 500명이 순유입돼 전체 이동 감소는 7,900명이 된다.",
  S("reg", 9.5, MU), lsp=14)
T(s, L, 5.62, 4.0, 0.2, "1점 = 1명 · 하루치 23점", S("med", 8, MU, spc=0.6), check=False)
g = Grp(s, "아이소타입 · 하루 23명")
for i in range(23):
    x = L + 0.14 + i * 0.40 + 0.0079 * i * i
    dot(g, x, 6.12, 0.28, fill=DI, alpha=max(0.22, 1 - i * 0.034))
T(s, L, 6.93, 8.0, 0.22, "출처: 가람시 인구동향·인구이동 통계 2025(가상).", S(SER4, 8, MU), check=False)

# ════════════════════ 17 연표 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 연표 원형. 실제 시간 비례 축(1975–2050), 사건은 위아래로 번갈아 놓아 겹침을 피한다. 지금(2025)만 잉크 레드. "
                     "추계 구간은 점선 축. 아래 띠 3개는 시대 구분이며 길이도 시간 비례다.")
kick(s, "제3장 — 연표"); title(s, "산업단지로 커진 도시는 2010년을 정점으로 줄기 시작했다")
AY = 4.32
def tx_(yr): return L + (yr - 1975) / 75 * CW
line(s, tx_(1975), AY, tx_(2025), AY, INK, 1.25)
line(s, tx_(2025), AY, tx_(2050), AY, MU, 1.0, dash="dash")
for d_ in range(1980, 2050, 10):
    line(s, tx_(d_), AY, tx_(d_), AY + 0.06, MU, 0.5)
    T(s, tx_(d_) - 0.3, AY + 0.08, 0.6, 0.18, str(d_), S("reg", 7.5, MU), a="c", check=False)
ev = [(1978, 1, "1978", "가람 국가산업단지 착공", "조선·기계 협력사 400곳이 들어선다"),
      (1995, 0, "1995", "인구 92만 1천 명", "출생아 1만 3,800명, 이 리포트의 기준 해"),
      (2010, 1, "2010", "인구 정점 106만 2천 명", "이후 15년 연속 감소"),
      (2016, 0, "2016", "조선 협력사 구조조정", "일자리 1만 2천 개가 사라진다"),
      (2022, 1, "2022", "65세 이상 20% 돌파", "초고령 도시에 들어선다"),
      (2025, 0, "2025", "출생아 4,100명", "인구 94만 1천 명, 빈집 3만 970호"),
      (2032, 1, "2032E", "인구 85만 명 아래로", "중위 추계 기준"),
      (2050, 0, "2050E", "인구 62만 4천 명", "65세 이상 41.3%(추계)")]
for yr, up, ylab, t1, t2 in ev:
    x = tx_(yr); now = yr == 2025
    col = RED if now else INK
    right = yr == 2050
    bx = x - 1.5 if right else x + 0.06
    al = "r" if right else "l"
    if up:
        line(s, x, 3.42, x, AY, MU, 0.5)
        T(s, bx, 2.32, 1.45, 0.42, ylab, S(SER6, 22, col, spc=-0.5), a=al, check=False)
        T(s, bx, 2.76, 1.45, 0.22, t1, S("semi", 9.5, INK), a=al, check=False)
        T(s, bx, 2.98, 1.45, 0.42, t2, S("reg", 8.5, MU), a=al, lsp=12)
    else:
        line(s, x, AY, x, 4.86, RED if now else MU, 0.75 if now else 0.5)
        T(s, bx, 4.88, 1.45, 0.42, ylab, S(SER6, 22, col, spc=-0.5), a=al, check=False)
        T(s, bx, 5.32, 1.45, 0.22, t1, S("semi", 9.5, RED if now else INK), a=al, check=False)
        T(s, bx, 5.54, 1.45, 0.42, t2, S("reg", 8.5, MU), a=al, lsp=12)
    dot(s, x, AY, 0.17 if now else 0.1, fill=RED if now else (BG if yr > 2025 else INK), line=None if yr <= 2025 else MU, lw=0.75)
for (a_, b_, c_, lab) in ((1975, 2010, DI, "성장 · 1975–2010"), (2010, 2025, T3, "정체와 감소 · 2010–2025"), (2025, 2050, RU, "축소(추계) · 2025–2050")):
    box(s, tx_(a_) + 0.02, 6.4, tx_(b_) - tx_(a_) - 0.04, 0.07, fill=c_)
    T(s, tx_(a_) + 0.02, 6.16, tx_(b_) - tx_(a_), 0.2, lab, S("med", 8, MU, spc=0.4), check=False)
src(s, "주: E는 지평데이터랩 중위 추계. 축은 실제 연도 비례.\n출처: 가람시사(市史) 편찬위원회, 가람시 통계연보(가상).")

# ════════════════════ 18 시나리오 비교 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 비교(2열) 원형. 열 사이 0.75pt 헤어라인, 행 사이 0.5pt 룰, 이기는 쪽 머리글만 잉크 레드. "
                     "행마다 두 값의 막대는 그 행의 최댓값 기준이다. 차이 값은 실제 뺄셈으로 계산해 넣는다.")
kick(s, "제3장 선택 — 그래픽 08"); title(s, "청년 유출을 절반으로 줄이면 2050년에 8만 8천 명이 더 남는다")
CA, CB = 4.6, 8.8
line(s, 4.38, 2.2, 4.38, 6.62, RU, 0.75); line(s, 8.58, 2.2, 8.58, 6.62, RU, 0.75)
kick(s, "2050년 추계 지표", y=2.22, x=L, w=3.5)
kick(s, "시나리오 A", y=2.2, x=CA, w=3.6)
T(s, CA, 2.42, 3.8, 0.36, "추세 그대로", S(SER6, 17, INK), check=False)
kick(s, "시나리오 B", y=2.2, x=CB, w=3.6)
T(s, CB, 2.42, 3.8, 0.36, "청년 순유출 절반", S(SER6, 17, RED), check=False)
line(s, L, 2.88, R, 2.88, INK, 0.75)
rows = [("2050년 인구", "2025년 94만 1천 명", ("62만 4천", " 명"), 624, ("71만 2천", " 명"), 712, "+8만 8천 명"),
        ("65세 이상 비중", "2025년 23.4%", ("41.3", "%"), 41.3, ("36.2", "%"), 36.2, f"{M}5.1%p"),
        ("15~64세 인구", "2025년 61만 8천 명", ("31만 5천", " 명"), 315, ("39만", " 명"), 390, "+7만 5천 명"),
        ("빈집", "2025년 3만 970호", ("6만 8천", " 호"), 68, ("4만 9천", " 호"), 49, f"{M}1만 9천 호"),
        ("초등학교", "2025년 72곳 · 적정 규모 환산", ("38", "곳"), 38, ("49", "곳"), 49, "+11곳")]
for i, (lab, note, av, a, bv, b, diff) in enumerate(rows):
    y = 2.96 + i * 0.74
    T(s, L, y + 0.12, 3.6, 0.26, lab, S("semi", 11.5, INK), check=False)
    T(s, L, y + 0.4, 3.6, 0.22, note, S("reg", 8.5, MU), check=False)
    mx = max(a, b)
    for xx, (vt, ut), v, c_ in ((CA, av, a, RU), (CB, bv, b, DI)):
        TR(s, xx, y + 0.04, 3.0, 0.44, [(vt, S(SER6, 22, INK, spc=-0.4)), (ut, S("reg", 11, MU))], check=False)
        box(s, xx, y + 0.52, v / mx * 3.2, 0.08, fill=c_)
    T(s, R - 1.6, y + 0.12, 1.6, 0.24, diff, S("semi", 9.5, MU), a="r", check=False)
    if i < 4:
        line(s, L, y + 0.74, R, y + 0.74, RU, 0.5)
src(s, "주: 시나리오 B는 2027년부터 20~34세 순유출을 연 8,400명에서 4,200명으로 줄인다고 가정. 출생·사망 가정은 A와 같다.\n출처: 지평데이터랩 인구추계 2026(가상).", w=9.0)

# ════════════════════ 19 데이터 노트 ════════════════════
s = D.slide(A, notes="[EI 02 기사 · 헤드라인] 부록·콜로폰 원형. 3열 그리드 4단, 단 사이 0.5pt 헤어라인, 세리프 단 제목 + 9.5pt 본문. 덱에서 가장 빽빽한 장이므로 앞뒤에 여백 많은 장을 둔다.")
kick(s, "부록 — 데이터 노트"); title(s, "이 리포트의 숫자는 이렇게 만들었다")
cols_ = [("A1", "자료", ["인구: 가람시 주민등록 인구 통계, 1990–2025년 각 연도 12월 31일.", "출생·사망: 가람시 인구동향 연보.",
                        "빈집: 가람시 빈집 실태조사 2025, 주택 40만 호 전수.", "이동: 가람시 인구이동 통계, 지평데이터랩 전출자 조사 2026(n=1,200).",
                        "이 리포트의 도시·기관·인물·수치는 템플릿 예시용 가상 자료다."]),
         ("A2", "추계 방법", ["코호트 요인법. 2025년 연령별 인구에 출생률·생존율·순이동률을 적용해 5년 단위로 2050년까지 이었다.",
                          "중위 가정: 출생아 연 3%씩 감소, 20~34세 순유출 연 8,400명 유지.", "시나리오 B: 2027년부터 순유출을 연 4,200명으로 낮춘다.",
                          "동별 추계의 합은 시 전체 추계에 맞춰 조정했다."]),
         ("A3", "용어", ["빈집: 1년 이상 주민등록 세대가 없고 전기·수도 사용량이 기준 이하인 주택.", "순유출: 전출 − 전입.",
                       "초고령 도시: 65세 이상 비중 20% 이상.", "E: 추계값. 단위 점 1개의 크기는 장마다 범례에 적었다."]),
         ("A4", "만든 사람들", ["글 한서윤", "그래픽 오도현", "데이터 정민재 · 지평데이터랩", "교열 문가은",
                            "주간 지평 제48호, 2026년 12월 7일 발행. 데이터 내려받기 jipyeong.example/garam"])]
for i, (n, h_, items) in enumerate(cols_):
    x = cx(i * 3); w = sp(3)
    if i:
        line(s, x - 0.1, 2.2, x - 0.1, 6.62, RU, 0.5)
    TR(s, x, 2.18, w, 0.4, [(n + "  ", S(SER6, 14, RED if i == 0 else MU)), (h_, S(SER6, 14, INK))], check=False)
    line(s, x, 2.62, x + w - 0.05, 2.62, INK, 0.75)
    paras = [P(t_, S("reg", 9.5, INK), lsp=14.5, sa=5, bullet="–" if i < 3 else None, indent=0.0) for t_ in items]
    text(s, x, 2.75, w - 0.05, 3.8, paras)
src(s, "주: 이 장의 텍스트는 실제 리포트에서 자료 출처·방법을 밝히는 자리다. 항목 수는 단마다 4~6개로 맞춘다.")

# ════════════════════ 20 뒤표지 ════════════════════
s = D.slide(V, notes="[EI 03 간지 · 잉크] 뒤표지(마무리). 표지의 94점 그리드를 잉크 바탕에 다시 놓아 북엔드를 만든다. 남는 62점은 종이색, 사라지는 32점은 작은 점으로 줄고, "
                     "마지막 한 점만 잉크 레드다. 제목·소개 플레이스홀더 위치는 이 슬라이드에서만 위로 옮겼다.")
kick(s, "맺으며", dark=True, y=0.62)
tp = s.shapes.title
tp.left, tp.top, tp.width, tp.height = E(L), E(1.3), E(4.15), E(2.5)
st = P("남을 62만 명의\n도시를 지금\n설계한다", S(SER6, 40, BG, spc=-1.0), lsp=47)
fill_tf(tp.text_frame, st); _check_fit(st, 4.15, 2.5, label="back")
line(s, L, 3.85, L + 1.45, 3.85, RED, 2.25)
bp = body_ph(s)
bp.left, bp.top, bp.width, bp.height = E(L), E(4.1), E(3.9), E(1.4)
fill_tf(bp.text_frame, P("2050년의 가람은 지금보다 작다. 작아진 도시에 맞는 학교와 버스 노선, 집의 크기를 정하는 일은 2020년대 안에 끝내야 한다.",
                         S("reg", 11, RU), ls=1.4))
g = Grp(s, "아이소타입 · 남을 62점")
for k in range(94):
    r_, c_ = divmod(k, 12)
    x, y = X0 + c_ * PT + DD / 2, Y0 + r_ * PT + DD / 2
    if k == 61:
        dot(g, x, y, DD, fill=RED)
    elif k < 62:
        dot(g, x, y, DD, fill=BG)
    else:
        dot(g, x, y, 0.07, fill=MU)
T(s, X0, 6.42, 6.0, 0.2, "1점 = 1만 명 · 2050년 추계 62만 4천 명", S("med", 8, T3, spc=0.6), check=False)
T(s, L, 6.42, 4.1, 0.2, "다음 호  「바다가 올라오는 해안선」  12월 14일", S("med", 8, T3, spc=0.4), check=False)

# ── 저장 ──
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "contents", "numeral-lede", "divider-people", "hero-line", "isotype-births", "age-stack", "pull-quote",
         "divider-neighborhoods", "tile-map", "vacancy-bars", "slope-ink", "district-table", "divider-migration", "flow-sankey",
         "numeral-daily", "chronology", "scenario-compare", "data-notes", "back-cover"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 6, 12, 15, 16], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
