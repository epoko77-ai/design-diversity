# -*- coding: utf-8 -*-
"""Expressive Soundwave Deck — v5 네이티브 템플릿 (20장).
가상 음악 스트리밍·오디오 테크 기업 '오실라(OSCILLA)'의 아티스트·파트너 연간 리포트.
시그니처: 데이터로 그린 파형(미러 막대 필드) — 표지·간지·히어로 차트·라디얼 시계·타임라인·마무리에 변주."""
import os, sys, math, json, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _gradfill, FACE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn
from pptx.util import Pt
from lxml import etree

# ── 팔레트(원본 tokens 그대로) ─────────────────────────────────────────
BG, SUR, BAR, BOR = "121212", "1E1E1E", "2E2E2E", "3A3A3A"
TX, WH, MU = "E8E8E8", "FFFFFF", "8A8A8A"
CO, VI, TE, BL = "FF6B4A", "7B3FF2", "1FB6C9", "3A6BF0"
GA, GAR = [(0, CO), (1, VI)], [(0, VI), (1, CO)]
GB = [(0, TE), (1, BL)]
INK = BG                       # 컬러 블록 위 글자

W, H = 13.333, 7.5
ML, CR = 0.6, 12.733
CW = CR - ML

# ── 폰트 ─────────────────────────────────────────────────────────────
FACE["anton-black"] = FACE["anton-400"][:3] + ("black",)      # Anton 라틴 + Pretendard Black 한글
AN = "anton-black"
AR = {w: face("archivo", w) for w in (400, 500, 600, 700, 800, 900)}


def SA(size, c, **kw):
    return S(AN, size, c, **kw)


T_FOOT, T_FOOTB = S("reg", 8, MU), S("semi", 8, TX)

THEME = {"name": "Expressive Soundwave",
         "colors": {"dk1": BG, "lt1": WH, "dk2": SUR, "lt2": TX, "accent1": CO, "accent2": VI,
                    "accent3": TE, "accent4": BL, "accent5": BAR, "accent6": MU, "hlink": TE, "folHlink": VI},
         "major": "Pretendard Black", "minor": "Pretendard"}

# ── 데이터(모든 수치의 단일 출처) ─────────────────────────────────────
START = dt.date(2025, 11, 3)
WEEKS = [START + dt.timedelta(days=7 * i) for i in range(52)]
_raw = [742, 751, 760, 771, 788, 806, 1012, 884, 902, 861, 812, 790, 776, 769, 801, 735, 782, 795, 842, 1086,
        931, 858, 821, 808, 799, 812, 826, 818, 809, 834, 846, 829, 817, 838, 853, 871, 902, 948, 917, 884,
        861, 842, 820, 796, 781, 770, 612, 744, 768, 779, 786, 801]
EVENTS = {6: "연말 시상식 주간", 19: "노바나인 「AFTERGLOW」 발매", 46: "추석 연휴 · 연중 최저"}
TOTAL_M = 41200                                    # 52주 재생 합계(백만 회) = 412억 회
_fix = set(EVENTS)
_rest = sum(v for i, v in enumerate(_raw) if i not in _fix)
_tgt = TOTAL_M - sum(_raw[i] for i in _fix)
WEEKLY = [v if i in _fix else round(v * _tgt / _rest) for i, v in enumerate(_raw)]
WEEKLY[51] += TOTAL_M - sum(WEEKLY)
assert sum(WEEKLY) == TOTAL_M
AVG = TOTAL_M / 52
PEAK_I = max(range(52), key=lambda i: WEEKLY[i])
ORD = {1: "첫째", 2: "둘째", 3: "셋째", 4: "넷째", 5: "다섯째"}


def wk(i, ordinal=False):
    d = WEEKS[i]
    n = (d.day - 1) // 7 + 1
    return f"{d.month}월 {ORD[n]} 주" if ordinal else f"{d.month}월 {n}주"


def eok(m):                     # 백만 회 → '10.9억'
    return f"{m / 100:.1f}억"


TOP10 = [("AFTERGLOW", "노바나인", 4.82), ("새벽 세 시의 바다", "서지온", 3.96), ("Slow Orbit", "MOTH & MILO", 3.71),
         ("여름의 끝에서", "윤하람", 3.40), ("RUNWAY", "블루세컨드", 3.12), ("Static Love", "KAIROS", 2.87),
         ("유리온실", "오월의정원", 2.65), ("Night Drive 04", "LUMEN.K", 2.48), ("Half Moon Club", "제이 마르", 2.31),
         ("안녕, 겨울", "새벽정류장", 2.19)]
TOP10_SUM = round(sum(t[2] for t in TOP10), 2)
TOP10_PCT = TOP10_SUM / 412 * 100

LOFI_H = [8.6, 9.8, 7.9, 5.4, 2.8, 1.6, 1.4, 1.9, 2.6, 3.4, 3.6, 3.3, 2.9, 3.2, 3.6, 3.7, 3.4, 3.0, 2.8, 3.1,
          3.8, 5.0, 6.2, 7.0]
assert abs(sum(LOFI_H) - 100) < 1e-6
NIGHT = [23, 0, 1, 2]
NIGHT_PCT = sum(LOFI_H[h] for h in NIGHT)

YEARS = ["2022", "2023", "2024", "2025", "2026"]
GENRE = [("K-팝", [34, 33, 32, 31, 30]), ("힙합·R&B", [22, 23, 23, 22, 21]), ("발라드", [18, 16, 14, 13, 12]),
         ("인디·록", [12, 12, 13, 13, 14]), ("로파이·앰비언트", [6, 9, 11, 14, 17])]
OTHER = [8, 7, 7, 7, 6]
for k in range(5):
    assert sum(g[1][k] for g in GENRE) + OTHER[k] == 100
LOFI_X = GENRE[4][1][4] / GENRE[4][1][0]
LOFI_STREAMS = 412 * GENRE[4][1][4] / 100

LAT26 = [("요청 라우팅", 24), ("권리 확인", 18), ("엣지 캐시 조회", 31), ("디코딩·공간음향 렌더", 64), ("버퍼 채움", 45)]
LAT25 = [26, 18, 52, 96, 55]
L26, L25 = sum(v for _, v in LAT26), sum(LAT25)
assert (L26, L25) == (182, 247)

SPATIAL = [2.1, 4.8, 9.6, 15.2, 23.4]
SPATIAL_STREAMS = 412 * SPATIAL[-1] / 100

REV = 4120
SPLIT = [("아티스트·권리자 정산", 2184, "음원 정산 1,742억 + 저작권 442억"),
         ("플랫폼 운영·기술", 1194, "서버·CDN 512억 + 연구개발 682억"),
         ("마케팅·파트너", 742, "아티스트 프로모션 318억 + 파트너 수수료 424억")]
assert sum(v for _, v, _ in SPLIT) == REV
PAYOUT = SPLIT[0][1]
PER_STREAM = PAYOUT / 412

TIERS = [("1억 원 이상", 312, 612, 18), ("1,000만 – 1억 원", 3808, 798, 24),
         ("100만 – 1,000만 원", 21480, 504, 31), ("100만 원 미만", 120400, 270, 12)]
ARTISTS = sum(t[1] for t in TIERS)
assert ARTISTS == 146000 and sum(t[2] for t in TIERS) == PAYOUT
TOP_ART = TIERS[0][1] + TIERS[1][1]
TOP_PAY = TIERS[0][2] + TIERS[1][2]
PREV = sum(round(t[1] / (1 + t[3] / 100)) for t in TIERS)
YOY_ALL = (ARTISTS / PREV - 1) * 100

FUNNEL = [("발견", "추천으로 처음 들음", 100), ("완주", "한 곡을 끝까지 재생", 62), ("저장", "라이브러리에 저장", 28),
          ("팔로우", "아티스트 팔로우", 11), ("예매", "공연 티켓 예매", 2.4)]

PARTNERS = [("라이브 티켓 연동", 460, 4.1), ("차량 공간음향", 610, 1.2), ("브랜드 사운드 캠페인", 880, 0.6),
            ("피트니스 BPM 연동", 240, 2.8), ("굿즈·바이닐 커머스", 150, 5.6), ("팟캐스트·오디오북 번들", 410, 2.2)]
LIVE_CONV = PARTNERS[0][1] * PARTNERS[0][2] / 100     # 만 명


def won(v):
    return f"{v:,}"


# ── 덱·레이아웃 ───────────────────────────────────────────────────────
D = Deck(THEME)
D.prs.core_properties.title = "Expressive Soundwave — 아티스트·파트너 연간 리포트 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COV, L_SPL, L_DIV, L_BODY, L_FULL = "SW 01 커버", "SW 02 분할 · 컬러 블록", "SW 03 간지", "SW 04 본문 · 헤드라인", "SW 05 풀블리드"
D.keep_layouts({0: L_COV, 1: L_SPL, 2: L_DIV, 5: L_BODY, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
# 다크 우선: 기본 글자색 = lt1(흰색), 기본 배경 = dk1
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BG)
for n in (L_COV, L_SPL, L_BODY, L_FULL):
    bg(D.layouts[n], BG)
bg(D.layouts[L_DIV], grad=GA, angle=50)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def dbox(size, base):               # Anton 디스플레이: 기준선 → 하단 고정 상자(y, h)
    bottom = base + 0.26 * size / 72      # PowerPoint 실측 보정(Anton 하단 정렬 기준선)
    h = 1.62 * size / 72
    return bottom - h, h


lo = D.layouts[L_COV]
cy, ch_ = dbox(128, 6.2)
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, cy, 10.4, ch_, 128, AN, WH,
                  spc=-1.0, ls=1.0, anchor="b", prompt="SOUND OF 2026")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], 10.95, 5.24, 1.78, 1.0, 12, "bold", TX,
                  ls=1.25, anchor="b", prompt="리포트 부제 3줄")
lo = D.layouts[L_SPL]
for p in _ph(lo, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY):
    p._element.getparent().remove(p._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.95, 3.6, 1.15, 28, "black", INK, spc=-0.9, ls=1.05,
                  prompt="컬러 블록 안 헤드라인")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 7.25, 2.5, 5.48, 1.45, 40, "black", INK, spc=-1.4, ls=1.05,
                  prompt="섹션 헤드라인 2줄")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 7.25, 4.1, 5.3, 0.9, 13, "med", INK, ls=1.4,
                  prompt="섹션이 답하는 질문과 쪽 범위")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.98, 10.9, 1.02, 28, "black", WH, spc=-0.8, ls=1.05,
                  prompt="결론을 담은 헤드라인 (최대 2줄)")

sc = D.scratch()
GLYPH = [0.30, 0.55, 0.80, 0.45, 1.0, 0.65, 0.40, 0.75, 0.50, 0.30, 0.60]


def glyph(target, x1, yc, hmax=0.34, pitch=0.058, bw=0.034, grad=GA, color=None):
    out = []
    for i, v in enumerate(GLYPH):
        x = x1 - pitch * (len(GLYPH) - i)
        b = box(target, x, yc - hmax * v / 2, bw, hmax * v, fill=color or CO)
        if grad:
            set_fill(b, grad=grad, angle=90)
        out.append(b)
    return out


for b in glyph(sc, CR + 0.02, 0.72):
    D.move_to_layout(b, L_BODY)
FOOT_LBL = "OSCILLA  ·  ARTIST & PARTNER REPORT 2026"
for n in (L_BODY, L_SPL):
    D.move_to_layout(text(sc, CR - 5.0, 7.06, 4.45, 0.18, P(FOOT_LBL, S(AR[700], 7.5, MU, spc=1.2), a="r"),
                          wrap=False, check=False), n)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.4, 7.02, 0.4, 0.22, S(AR[800], 10, WH)), n)
for n in (L_FULL, L_DIV):
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.4, 7.02, 0.4, 0.22, S(AR[800], 10, WH)), n)
blk = box(sc, 0, 0, 4.6, H, fill=CO)
set_fill(blk, grad=GA, angle=60)
D.move_to_layout(blk, L_SPL)
to_back(blk)
D.move_to_layout(text(sc, ML, 0.55, 6, 0.24, P([("OSCILLA", S(AR[900], 13, WH, spc=2.6)),
                                                 ("    ARTIST & PARTNER REPORT", S(AR[600], 9, MU, spc=2.0))]),
                      wrap=False, check=False), L_COV)
D.move_to_layout(text(sc, CR - 3, 0.6, 3, 0.2, P("VOL. 06  —  2026", S(AR[700], 9, MU, spc=2.0), a="r"),
                      wrap=False, check=False), L_COV)


# ── 헬퍼 ─────────────────────────────────────────────────────────────
def grad_runs(shape, stops, angle=90, only=None):
    """런 글자 채움을 듀오톤 그라디언트로(로컬 헬퍼 — kit 제안)."""
    for r in shape._element.iter(qn("a:r")):
        t = r.find(qn("a:t"))
        if only is not None and (t is None or t.text not in only):
            continue
        rPr = r.find(qn("a:rPr"))
        sf = rPr.find(qn("a:solidFill")) if rPr is not None else None
        if sf is not None:
            sf.addprevious(_gradfill(stops, angle))
            rPr.remove(sf)


def grad_fmt(fmt, stops, angle=90, line=None, lw=0.75):
    """차트 계열·점 채움을 그라디언트로(로컬 헬퍼 — kit 제안)."""
    fill_of(fmt, CO, line=line, lw=lw)
    spPr = fmt._element.find(qn("c:spPr"))
    sf = spPr.find(qn("a:solidFill"))
    sf.addprevious(_gradfill(stops, angle))
    spPr.remove(sf)


def grad_line(fmt, stops, w, angle=0):
    fmt.line.color.rgb = rgb(CO)
    fmt.line.width = Pt(w)
    ln = fmt._element.find(qn("c:spPr")).find(qn("a:ln"))
    sf = ln.find(qn("a:solidFill"))
    sf.addprevious(_gradfill(stops, angle))
    ln.remove(sf)


def no_invert(chart):
    """막대 계열에 invertIfNegative=0 명시 — 없으면 음수 막대가 흰색으로 반전된다(kit 제안)."""
    for ser in chart._chartSpace.iter(qn("c:ser")):
        if ser.getparent().tag != qn("c:barChart") or ser.find(qn("c:invertIfNegative")) is not None:
            continue
        el = etree.Element(qn("c:invertIfNegative"))
        el.set("val", "0")
        anchor = ser.find(qn("c:spPr"))
        if anchor is None:
            anchor = ser.find(qn("c:tx"))
        anchor.addnext(el)


def disp(s, x, base, runs, size, w, align="l", grad=None, gangle=90, only=None):
    """Anton 디스플레이 한 줄 — 기준선(base) 고정, 하단 정렬."""
    y, h = dbox(size, base)
    if isinstance(runs, str):
        runs = [(runs, SA(size, WH))]
    tb = text(s, x, y, w, h, P(runs, a=align, ls=1.0), anchor="b", wrap=False, check=False)
    if grad:
        grad_runs(tb, grad, gangle, only)
    return tb


def title(s, txt, color=WH, w=10.9, h=1.02, size=28, spc=-0.8):
    st = S("black", size, color, spc=spc)
    fill_tf(s.shapes.title.text_frame, P(txt, st, ls=1.05))
    _check_fit(P(txt, st, ls=1.05), w, h, label="title")


def kicker(s, txt, color=CO, x=ML, y=0.6, w=9.5):
    text(s, x, y, w, 0.22, P(txt, S(AR[700], 9.5, color, spc=1.8)), wrap=False, check=False)


def foot(s, note, src, x=ML, w=8.6, y=6.78, h=0.42):
    text(s, x, y, w, h, [P([("주: ", T_FOOTB), (note, T_FOOT)], lsp=10.5),
                         P([("출처: ", T_FOOTB), (src, T_FOOT)], lsp=10.5)])


def rnd(i, seed):
    return (math.sin(i * 12.9898 + seed * 78.233) * 43758.5453) % 1


def env(n, seed=1, lo=0.08):
    out = []
    for i in range(n):
        t = i / max(1, n - 1)
        a = 0.5 + 0.5 * math.sin(2 * math.pi * t * 2.3 + seed)
        b = 0.5 + 0.5 * math.sin(2 * math.pi * t * 7.1 + seed * 2.1)
        out.append(lo + (1 - lo) * (0.45 * a + 0.25 * b + 0.30 * rnd(i, seed)))
    return out


def bars(s, x0, x1, yc, vals, hmax, bw_ratio=0.6, mode="mirror", grad=GA, color=BAR, vmax=None,
         hi=None, minh=0.012, gangle=90):
    """시그니처 파형: 값 → 막대 높이. mode=mirror(중심 대칭)|up(바닥 정렬)."""
    n = len(vals)
    pitch = (x1 - x0) / n
    bw = pitch * bw_ratio
    vmax = vmax or max(vals)
    out = []
    for i, v in enumerate(vals):
        hh = max(minh, hmax * v / vmax)
        cx = x0 + pitch * (i + 0.5)
        y, h = (yc - hh, 2 * hh) if mode == "mirror" else (yc - hh, hh)
        b = box(s, cx - bw / 2, y, bw, h, fill=color)
        g = grad if hi is None else (grad if i in hi else None)
        if g:
            set_fill(b, grad=g, angle=gangle)
        out.append(b)
    return out


def rm_empty_ph(s):
    for ph in list(s.placeholders):
        if not ph.has_text_frame or not ph.text_frame.text.strip():
            ph._element.getparent().remove(ph._element)


def hline(s, x1, x2, y, color=BOR, w=0.75):
    return line(s, x1, y, x2, y, color, w)


# ═════════════════════════════════ 슬라이드 ═════════════════════════════════
# 01 표지 ─────────────────────────────────────────────────────────────
s = D.slide(L_COV, notes="[SW 01 커버] 파형은 52주 주간 재생량 그대로다(막대 1개 = 1주). 데이터를 바꾸면 build의 WEEKLY만 교체해 다시 그리거나, "
                         "막대 높이를 비율대로 조정한다. 제목은 Anton 대문자 한 줄, 연도 런만 듀오톤 A 그라디언트로 둔다.")
bars(s, -0.15, W + 0.15, 2.62, WEEKLY, 1.85, bw_ratio=0.62)
fill_tf(s.shapes.title.text_frame, P([("SOUND OF ", SA(128, WH, spc=-1.0)), ("2026", SA(128, WH, spc=-1.0))], ls=1.0))
grad_runs(s.shapes.title, GA, 90, only={"2026"})
sub = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE][0]
fill_tf(sub.text_frame, P("오실라\n아티스트·파트너\n연간 리포트", S("bold", 12, TX), ls=1.25))
hline(s, ML, CR, 6.62)
meta = [("PERIOD", "2025.11.03 – 2026.11.01 · 52주"), ("PUBLISHED", "2026.11.28"),
        ("FOR", "아티스트 · 권리자 · 파트너사"), ("WAVEFORM", "막대 1개 = 주간 재생량 1주")]
for i, (k, v) in enumerate(meta):
    x = ML + i * 3.08
    text(s, x, 6.74, 3.0, 0.16, P(k, S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
    text(s, x, 6.92, 3.0, 0.22, P(v, S("med", 9.5, TX)), wrap=False, check=False)

# 02 트랙리스트(목차) ───────────────────────────────────────────────────
s = D.slide(L_SPL, notes="[SW 02 분할 · 컬러 블록] 앨범 뒷면 트랙리스트 문법의 목차다. 트랙(섹션)은 SIDE A·B로 2개씩 묶고, 행마다 Anton 번호·영문 섹션명·한글 결론·쪽 번호를 둔다. "
                         "섹션 수가 바뀌면 행 높이 1.2in를 유지한 채 행을 복제·삭제한다.")
kicker(s, "CONTENTS", INK)
title(s, "네 트랙으로\n듣는 2026년", INK, w=3.6, h=1.15)
disp(s, 0.42, 6.15, [("04", SA(250, INK, spc=-4))], 250, 4.0)
text(s, ML, 6.32, 3.8, 0.2, P("TRACKS  ·  20 PAGES  ·  52 WEEKS", S(AR[700], 8.5, INK, spc=1.6)), wrap=False, check=False)
TRK = [("A", "01", "LISTENING", "412억 번의 재생이 그린 파형", "주간 재생량 · TOP 10 · 시간대 · 장르", 4),
       ("A", "02", "AUDIO TECH", "첫 소리까지 182ms", "지연 예산 · 공간음향", 9),
       ("B", "03", "ARTISTS", "재생 1회당 5.3원", "매출 배분 · 정산 구간 · 팬 전환", 12),
       ("B", "04", "PARTNERS", "다음 트랙은 함께 만든다", "파트너 매트릭스 · 2027 로드맵", 17)]
RX = 5.25
ry = {0: 1.25, 1: 2.45, 2: 4.15, 3: 5.35}
for side, yy in (("SIDE A", 0.95), ("SIDE B", 3.85)):
    text(s, RX, yy, 3, 0.2, P(side, S(AR[700], 9, MU, spc=2.4)), wrap=False, check=False)
for i, (sd, num, en, ko, desc, pg) in enumerate(TRK):
    y0 = ry[i]
    disp(s, RX, y0 + 0.78, [(num, SA(54, TX, spc=-1))], 54, 1.1)
    disp(s, 6.5, y0 + 0.5, [(en, SA(24, WH, spc=0.6))], 24, 4)
    text(s, 6.5, y0 + 0.58, 4.6, 0.26, P(ko, S("bold", 14, TX, spc=-0.3)), wrap=False, check=False)
    text(s, 6.5, y0 + 0.88, 4.6, 0.2, P(desc, S("reg", 9.5, MU)), wrap=False, check=False)
    bars(s, 11.25, 11.8, y0 + 0.78, env(7, seed=i + 2, lo=0.25), 0.42, bw_ratio=0.55, mode="up")
    text(s, 11.95, y0 + 0.6, CR - 11.95, 0.22, P(f"P.{pg:02d}", S(AR[800], 11, WH, spc=1.0), a="r"), wrap=False, check=False)
    hline(s, RX, CR, y0 + 1.2)

# 03 큰 숫자 ──────────────────────────────────────────────────────────
s = D.slide(L_FULL, notes="[SW 05 풀블리드] 덱 전체를 대표하는 숫자 하나를 330pt로 둔다. 숫자는 Anton + 듀오톤 A 그라디언트, 단위는 Pretendard Black으로 작게. "
                          "오른쪽 라이너 노트 4행은 같은 기준선에 맞춘 근거 수치이며, 값을 바꿀 때 행 사이 헤어라인 간격(0.975in)을 유지한다.")
kicker(s, "2026 IN ONE NUMBER")
text(s, ML, 0.86, 7.5, 0.4, P("올해 오실라에서 음악이 재생된 횟수", S("bold", 16, TX, spc=-0.3)), wrap=False, check=False)
BASE3 = 5.55
disp(s, 0.48, BASE3, [("412", SA(330, WH, spc=-8)), ("억 회", S(AN, 72, WH, spc=-1))], 330, 8.6, grad=GA, only={"412"})
text(s, ML, 5.82, 8.2, 0.4, [P("집계 52주(2025.11.03–2026.11.01) · 30초 이상 재생만 집계 · 주간 평균 " + eok(AVG) + " 회", S("reg", 9, MU)),
                            P("출처: 오실라 재생 로그(가상)", S("reg", 9, MU))], check=False)
NOTES = [("MONTHLY LISTENERS", "1,840", "만 명", "월간 활성 청취자, 2026.10"),
         ("LISTENING TIME", "21.3", "억 시간", "평균 재생 3.1분 × 412억 회"),
         ("PAID ARTISTS", "14.6", "만 명", "정산받은 아티스트"),
         ("ARTIST PAYOUT", won(PAYOUT), "억 원", "아티스트·권리자 정산금")]
top3 = BASE3 - 0.859 * 330 / 72
pitch = (BASE3 - top3) / 4
for i, (k, v, u, d) in enumerate(NOTES):
    y0 = top3 + i * pitch
    hline(s, 9.25, CR, y0, BOR)
    text(s, 9.25, y0 + 0.1, 3.5, 0.16, P(k, S(AR[700], 7.5, MU, spc=1.6)), wrap=False, check=False)
    disp(s, 9.25, y0 + 0.66, [(v, SA(36, WH, spc=-0.5)), (" " + u, S("bold", 13, TX))], 36, 3.5)
    text(s, 9.25, y0 + 0.72, 3.5, 0.18, P(d, S("reg", 8.5, MU)), wrap=False, check=False)
hline(s, 9.25, CR, BASE3, BOR)


# 간지 공통 ───────────────────────────────────────────────────────────
def divider(num, en, ttl, body, mode, pages, seed, note):
    s = D.slide(L_DIV, notes=note)
    dark = mode in ("darkA", "darkB")
    if dark:
        bg(s, BG)
    elif mode == "B":
        bg(s, grad=GB, angle=50)
    tc = WH if dark else INK
    sec_grad = GB if mode in ("B", "darkB") else GA
    kicker(s, f"TRACK {num}  ·  SIDE {'A' if int(num) <= 2 else 'B'}", tc if not dark else (CO if mode == "darkA" else TE))
    disp(s, 0.15, 8.1, [(num, SA(480, INK if not dark else WH, spc=-12))], 480, 6.6,
         grad=sec_grad if dark else None)
    disp(s, 7.25, 2.2, [(en, SA(60, tc, spc=0.5))], 60, 5.48)
    fill_tf(s.shapes.title.text_frame, P(ttl, S("black", 40, tc, spc=-1.4), ls=1.05))
    _check_fit(P(ttl, S("black", 40, tc, spc=-1.4), ls=1.05), 5.48, 1.45, label="div title")
    bp = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    fill_tf(bp.text_frame, P(body, S("med", 13, tc if not dark else TX), ls=1.4))
    _check_fit(P(body, S("med", 13, tc), ls=1.4), 5.3, 0.9, label="div body")
    text(s, 7.25, 5.08, 4, 0.2, P(pages, S(AR[700], 9, tc if not dark else MU, spc=2.0)), wrap=False, check=False)
    bars(s, 7.25, W + 0.3, 6.12, env(44, seed=seed), 0.58, bw_ratio=0.5,
         grad=sec_grad if dark else None, color=INK if not dark else BAR)
    return s


divider("01", "LISTENING", "412억 번의 재생이\n그린 파형", "주간 재생량·차트·시간대·장르 — 청취 데이터를 파형으로 읽는다.", "A",
        "PAGES 05 — 08", 3,
        "[SW 03 간지] 듀오톤 A 풀블리드 + 화면 밖으로 잘리는 520pt 섹션 번호가 간지의 문법이다. 번호·영문 섹션명·헤드라인·쪽 범위만 바꾸고, "
        "하단 파형 띠는 섹션마다 seed만 바꿔 모양을 달리한다.")

# 05 히어로 파형 차트 ───────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 히어로 차트 — 네이티브 묶은 세로 막대 2계열(상단 = 주간 재생, 하단 = 같은 값의 음수)을 겹침 100으로 겹쳐 파형을 만든다. "
                          "데이터 교체는 차트 데이터 편집에서 두 열을 함께 바꾸고(하단 = −상단), 평균 이상 주의 점 채움만 그라디언트로 다시 칠한다. 주석 3개는 막대 위치에 맞춰 옮긴다.")
kicker(s, "01  LISTENING  —  WEEKLY STREAMS")
title(s, f"올해 파형의 정점은 {wk(PEAK_I, True)}, 주간 {eok(WEEKLY[PEAK_I])} 회였다")
CX, CY, CWD, CHT = ML, 2.35, CW, 3.95
PL5 = (0.0, 0.03, 1.0, 0.94)
VMAX = 1150
cd = CategoryChartData()
cd.categories = [f"{d.month}/{d.day}" for d in WEEKS]
cd.add_series("주간 재생(백만 회)", WEEKLY, number_format="#,##0")
cd.add_series("거울상(=−주간 재생)", [-v for v in WEEKLY], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 8, MU, plot_layout=PL5)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, -VMAX
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 100
for si, ser in enumerate(pl.series):
    fill_of(ser.format, BAR)
    for i, v in enumerate(WEEKLY):
        if v >= AVG:
            grad_fmt(ser.points[i].format, GA if si == 0 else GAR, 90)
no_invert(ch)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWD, CHT, PL5, 52, 70, VMAX, vmin=-VMAX)
yc = vy(0)
hline(s, PX, PX + PW, yc, BOR, 0.75)
for sgn in (1, -1):
    line(s, PX, vy(sgn * AVG), PX + PW, vy(sgn * AVG), MU, 0.75, dash="dash")
text(s, cc(9) - bw / 2, vy(AVG) - 0.22, 2.2, 0.18, P(f"주간 평균 {eok(AVG)} 회 · 이상인 주만 컬러", S(AR[600], 8, MU)), wrap=False, check=False)
for i, lab in EVENTS.items():
    x = cc(i)
    top = vy(WEEKLY[i])
    line(s, x, 2.25, x, top - 0.05, WH, 0.75)
    right = i < 40
    tx = x + 0.08 if right else x - 2.68
    text(s, tx, 1.6, 2.6, 0.64, [P(f"{eok(WEEKLY[i])} 회", SA(20, WH), a="l" if right else "r", lsp=24),
                                 P(f"{wk(i)} · {lab}", S("med", 8.5, MU), a="l" if right else "r")], check=False)
prev_m = None
for i, d in enumerate(WEEKS):
    if d.month != prev_m:
        prev_m = d.month
        lab = d.strftime("%b").upper() + (f" '{d.strftime('%y')}" if d.month in (1, 11) else "")
        line(s, cc(i) - bw / 2, 6.13, cc(i) - bw / 2, 6.21, BOR, 0.75)
        text(s, cc(i) - bw / 2 + 0.04, 6.17, 0.9, 0.16, P(lab, S(AR[700], 7.5, MU, spc=1.0)), wrap=False, check=False)
foot(s, f"주간 = 월–일, 30초 이상 재생, 단위 억 회. 52주 합계 412억 회. 하단은 상단의 거울상(음수 계열)이다.",
     "오실라 재생 로그(가상), 2025.11.03–2026.11.01")

# 06 TOP 10 ──────────────────────────────────────────────────────────
s = D.slide(L_SPL, notes="[SW 02 분할 · 컬러 블록] 연간 차트 원형. 컬러 블록에는 1위 한 곡만 크게, 오른쪽에는 네이티브 가로 막대 차트로 10곡 전체를 둔다. "
                         "곡을 바꿀 때는 차트 데이터와 왼쪽 순위·곡명 텍스트를 같은 순서로 교체하고, 1위 막대만 듀오톤 A, 강조 1곡만 듀오톤 B로 칠한다.")
kicker(s, "01  LISTENING  —  TOP 10", INK)
title(s, "올해 가장 많이\n재생된 열 곡", INK, w=3.6, h=1.15)
disp(s, 0.4, 5.15, [("01", SA(250, INK, spc=-4))], 250, 4.0)
disp(s, ML, 5.85, [(TOP10[0][0], SA(34, INK, spc=0.3))], 34, 3.9)
text(s, ML, 5.98, 3.9, 0.28, P(f"{TOP10[0][1]}  ·  {TOP10[0][2]:.2f}억 회", S("bold", 13, INK)), wrap=False, check=False)
LX, TY, RH = 5.2, 1.0, 0.56
text(s, LX, 0.62, 0.5, 0.18, P("RANK", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
text(s, 5.75, 0.62, 2, 0.18, P("TRACK  /  ARTIST", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
text(s, 8.1, 0.62, 4.63, 0.18, P("STREAMS · 억 회", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = [t[0] for t in TOP10]
cd.add_series("재생(억 회)", [t[2] for t in TOP10], number_format="0.00")
PL6 = (0.0, 0.0, 0.84, 1.0)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(8.1), E(TY), E(CR - 8.1), E(RH * 10), cd).chart
chart_base(ch, 10, TX, plot_layout=PL6)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 5.0, 0
axis_style(ch.category_axis, visible=False)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 90
ser = pl.series[0]
fill_of(ser.format, BAR)
grad_fmt(ser.points[0].format, GA, 0)
grad_fmt(ser.points[1].format, GB, 0)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "0.00", False
dl.font.size, dl.font.name = Pt(11), FACE[AR[700]][0]
dl.font.color.rgb = rgb(TX)
no_invert(ch)
chart_fonts(ch)
for i, (trk, art, v) in enumerate(TOP10):
    y0 = TY + RH * i
    disp(s, LX, y0 + 0.4, [(f"{i + 1:02d}", SA(18, WH if i < 2 else MU))], 18, 0.5)
    text(s, 5.75, y0 + 0.08, 2.3, 0.42, [P(f"「{trk}」", S("bold", 11, WH), lsp=14), P(art, S("reg", 9, MU), lsp=12)], check=False)
    if i:
        hline(s, LX, CR, y0, SUR, 0.75)
foot(s, f"단위 억 회, 52주 집계. 상위 10곡 합계 {TOP10_SUM:.1f}억 회(전체의 {TOP10_PCT:.1f}%). 아티스트·곡은 가상.",
     "오실라 차트팀(가상)", x=LX, w=6.0, y=6.66, h=0.42)

# 07 라디얼 시계 ────────────────────────────────────────────────────────
s = D.slide(L_FULL, notes="[SW 05 풀블리드] 쇼피스 — 24시간 라디얼 파형. 막대 1개 = 1시간, 길이 ∝ 재생 비중, 0시가 12시 방향이다. "
                          "값을 바꾸면 build의 LOFI_H를 교체해 다시 그린다(도형 회전 = 시간 × 15°). 강조 시간대만 듀오톤 A, 나머지는 #3A3A3A.")
RCX, RCY, R0, LMAX = 4.25, 3.75, 0.92, 2.58
vmax = max(LOFI_H)
for hh, v in enumerate(LOFI_H):
    L = LMAX * v / vmax
    th = math.radians(hh * 15)
    rc = R0 + L / 2
    bx, by = RCX + rc * math.sin(th), RCY - rc * math.cos(th)
    b = box(s, bx - 0.085, by - L / 2, 0.17, L, fill=BOR, rot=hh * 15)
    if hh in NIGHT:
        set_fill(b, grad=GA, angle=90)
box(s, RCX - R0 + 0.1, RCY - R0 + 0.1, 2 * R0 - 0.2, 2 * R0 - 0.2, line=BOR, lw=0.75, shape="oval")
for hh, lab in ((0, "00"), (6, "06"), (12, "12"), (18, "18")):
    th = math.radians(hh * 15)
    r = R0 - 0.36
    text(s, RCX + r * math.sin(th) - 0.2, RCY - r * math.cos(th) - 0.09, 0.4, 0.18, P(lab, S(AR[700], 8, MU, spc=1.0), a="c"),
         wrap=False, check=False)
disp(s, RCX - 0.5, RCY + 0.16, [("24H", SA(20, TX, spc=0.5))], 20, 1.0, align="c")
tip = R0 + LMAX
text(s, RCX + tip * math.sin(math.radians(15)) + 0.12, RCY - tip * math.cos(math.radians(15)) - 0.06, 2.2, 0.36,
     [P("01:00", S(AR[800], 10, WH, spc=1.0)), P(f"피크 {LOFI_H[1]:.1f}%", S("reg", 8.5, MU))], check=False)
RX7 = 8.3
kicker(s, "01  LISTENING  —  LO-FI · AMBIENT BY HOUR", x=RX7, w=4.43)
disp(s, RX7 - 0.05, 3.2, [(f"{NIGHT_PCT:.0f}", SA(170, WH, spc=-4)), ("%", SA(80, WH))], 170, 4.6, grad=GA)
text(s, RX7, 3.4, 4.43, 1.4, P("로파이·앰비언트 재생의 3분의 1이 밤 11시부터 새벽 3시 사이에 몰린다",
                               S("black", 24, WH, spc=-0.8), ls=1.08))
text(s, RX7, 4.95, 4.3, 0.75, P("수면·집중용 재생이 장르 성장을 이끈다. 같은 네 시간의 전체 장르 평균 비중은 18.2%다.",
                                S("reg", 11, TX), ls=1.4))
text(s, RX7, 6.3, 4.43, 0.42, [P(f"시간대별 재생 비중(%), 24시간 합계 100 · 23–03시 {NIGHT_PCT:.1f}% · 집계 52주", T_FOOT, lsp=10.5),
                               P("출처: 오실라 재생 로그(가상)", T_FOOT, lsp=10.5)])

# 08 장르 라인 ─────────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 추세 원형 — 네이티브 꺾은선. 주인공 계열 1개만 5pt 듀오톤 A 선, 보조 1개는 청록, 나머지는 회색 단계. "
                          "범례 대신 선 끝 직접 라벨을 쓰며, 값이 바뀌면 라벨 y를 선 끝에 맞춰 옮긴다. 오른쪽 패널의 배수는 첫 해 대비 마지막 해 값으로 다시 계산한다.")
kicker(s, "01  LISTENING  —  GENRE SHARE")
g0, g1 = GENRE[4][1][0], GENRE[4][1][4]
title(s, f"로파이·앰비언트 점유율이 4년 새 {g0}%에서 {g1}%로, {LOFI_X:.1f}배가 됐다")
CX, CY, CWD, CHT = ML, 2.15, 8.7, 4.3
PL8 = (0.03, 0.06, 0.78, 0.84)
cd = CategoryChartData()
cd.categories = YEARS
for nm, vals in GENRE:
    cd.add_series(nm, vals, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 9, MU, plot_layout=PL8)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 40, 0
axis_style(ch.category_axis, MU, 10, line=BOR, lw=1, face=AR[700])
va = ch._chartSpace.find(".//" + qn("c:valAx"))
cb = va.find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
STY = {"K-팝": (MU, 2.25), "힙합·R&B": ("5E5E5E", 2.0), "발라드": (BOR, 2.0), "인디·록": (TE, 2.5), "로파이·앰비언트": (None, 5.0)}
for ser, (nm, vals) in zip(ch.plots[0].series, GENRE):
    ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
    col, w_ = STY[nm]
    pts = [ser.points[4]]
    if col:
        ser.format.line.color.rgb = rgb(col)
        ser.format.line.width = Pt(w_)
    else:
        grad_line(ser.format, GA, w_, 0)
    pt = ser.points[4]
    pt.marker.style = XL_MARKER_STYLE.SQUARE
    pt.marker.size = 9 if col else 11
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(col or VI)
    pt.marker.format.line.fill.background()
    if col:
        pt.format.line.color.rgb = rgb(col)
        pt.format.line.width = Pt(w_)
chart_fonts(ch)
cc, _, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWD, CHT, PL8, 5, 0, 40)
labs = sorted([(vy(v[4]), nm, v[4]) for nm, v in GENRE])
placed = []
for y_, nm, v in labs:
    y_ = max(y_, placed[-1] + 0.27) if placed else y_
    placed.append(y_)
    col = STY[nm][0]
    hi = col is None
    text(s, cc(4) + 0.22, y_ - 0.13, 1.9, 0.26,
         P([(f"{v}%  ", SA(15, CO if hi else (col if col != BOR else MU))), (nm, S("black" if hi else "semi", 10.5, WH if hi else TX))]),
         wrap=False, check=False)
text(s, cc(0) - 0.2, vy(g0) - 0.42, 1.2, 0.3, P(f"{g0}%", SA(15, CO)), wrap=False, check=False)
RX8 = 9.75
hline(s, RX8, CR, 2.15, WH, 1.0)
text(s, RX8, 2.27, 3, 0.16, P("LO-FI · AMBIENT  2022 → 2026", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
disp(s, RX8 - 0.04, 3.85, [(f"{LOFI_X:.1f}", SA(110, WH, spc=-3)), ("×", SA(60, WH))], 110, 3.1, grad=GA)
kv8 = [("2026 재생", f"{LOFI_STREAMS:.1f}억 회"), ("대표 곡", "「새벽 세 시의 바다」 TOP 10 2위"), ("피크 시간", "새벽 1시 · 비중 9.8%")]
for i, (k, v) in enumerate(kv8):
    y0 = 4.25 + i * 0.66
    hline(s, RX8, CR, y0, BOR)
    text(s, RX8, y0 + 0.09, 3, 0.16, P(k, S("semi", 8.5, MU)), wrap=False, check=False)
    text(s, RX8, y0 + 0.29, 3.0, 0.28, P(v, S("bold", 12.5, WH, spc=-0.2)), wrap=False, check=False)
foot(s, f"장르별 재생 점유율(%), 연간 52주 기준. 기타 장르(2026년 {OTHER[4]}%)는 표시하지 않음.", "오실라 장르 분류 모델 v4(가상)")

divider("02", "AUDIO TECH", "182ms,\n첫 소리까지의 거리", "지연 예산과 공간음향 — 소리가 청취자에게 닿는 과정을 수치로 본다.", "B",
        "PAGES 10 — 11", 7,
        "[SW 03 간지] 두 번째 섹션은 듀오톤 B(청록→블루)로 배경을 바꿔 리듬을 만든다. 슬라이드 배경만 B로 덮고 구성은 01 간지와 같다. "
        "섹션 번호는 화면 아래로 잘려야 하므로 위치를 옮기지 않는다.")

# 10 지연 예산(시그널 체인) ──────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 프로세스 원형 — 단계 블록의 폭이 소요 시간(ms)에 비례한다(1ms = 0.0491in, 기준 2025년 247ms = 전폭). "
                          "단계 값을 바꾸면 블록 폭을 같은 비율로 다시 계산하고, 가장 큰 단계 1개만 듀오톤 A로 칠한다. 오른쪽 점선 상자는 줄인 시간이다.")
kicker(s, "02  AUDIO TECH  —  LATENCY BUDGET")
title(s, f"재생 요청부터 첫 소리까지 {L26}ms, 1년 새 {L25 - L26}ms를 줄였다")
disp(s, 0.5, 4.3, [(str(L26), SA(170, WH, spc=-4)), ("ms", SA(60, MU, spc=0))], 170, 5.0)
RX10 = 5.6
text(s, RX10, 2.2, 6, 0.18, P("WHAT CHANGED  ·  2025 → 2026", S(AR[700], 8, MU, spc=1.6)), wrap=False, check=False)
chg = [(-32, "디코딩·공간음향 렌더를 단말로 이전", "96ms → 64ms"), (-21, "엣지 캐시 리전 4곳 → 9곳", "52ms → 31ms"),
       (-10, "버퍼 선행 채움", "55ms → 45ms")]
for i, (d_, a, b_) in enumerate(chg):
    y0 = 2.45 + i * 0.62
    hline(s, RX10, CR, y0, BOR)
    disp(s, RX10, y0 + 0.47, [(f"−{abs(d_)}ms", SA(24, TE))], 24, 1.6)
    text(s, 7.35, y0 + 0.17, 3.6, 0.26, P(a, S("semi", 12, WH, spc=-0.2)), wrap=False, check=False)
    text(s, 10.9, y0 + 0.19, CR - 10.9, 0.24, P(b_, S(AR[600], 10.5, MU), a="r"), wrap=False, check=False)
hline(s, RX10, CR, 2.45 + 3 * 0.62, BOR)
SC = CW / L25
text(s, ML, 4.5, 4, 0.16, P(f"2025  ·  {L25}ms", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
x = ML
for v in LAT25:
    box(s, x, 4.7, v * SC - 0.03, 0.12, fill=BAR)
    x += v * SC
text(s, ML, 4.88, 4, 0.16, P(f"2026  ·  {L26}ms", S(AR[700], 7.5, WH, spc=1.4)), wrap=False, check=False)
x = ML
big = max(range(5), key=lambda i: LAT26[i][1])
for i, (nm, v) in enumerate(LAT26):
    wv = v * SC - 0.04
    b = box(s, x, 5.08, wv, 0.95, fill=SUR)
    if i == big:
        set_fill(b, grad=GA, angle=0)
    disp(s, x + 0.08, 5.48, [(str(v), SA(24, WH)), ("ms", SA(11, WH if i == big else MU))], 24, wv - 0.1)
    text(s, x + 0.08, 5.72, wv - 0.12, 0.22, P(nm, S("semi", 9, WH if i == big else TX, spc=-0.2)), wrap=False, check=False)
    x += v * SC
sx = ML + L26 * SC
box(s, sx, 5.08, CR - sx, 0.95, line=MU, lw=0.75, dash="dash")
disp(s, sx + 0.14, 5.55, [(f"−{L25 - L26}ms", SA(30, TE))], 30, 2.0)
text(s, sx + 0.14, 5.72, CR - sx - 0.2, 0.22, P(f"−{(1 - L26 / L25) * 100:.0f}% · 2025년 대비", S("semi", 9, MU)), wrap=False, check=False)
for ms in range(0, L25 + 1, 20):
    xx = ML + ms * SC
    line(s, xx, 6.1, xx, 6.17, BOR, 0.75)
    if ms % 40 == 0:
        text(s, xx - 0.3, 6.2, 0.6, 0.15, P(str(ms), S(AR[600], 7.5, MU), a="c"), wrap=False, check=False)
foot(s, "단말에서 재생 요청 후 첫 오디오 프레임 출력까지 중앙값(p50), ms. 요청 라우팅 26→24ms, 권리 확인 18ms 유지.",
     "오실라 오디오 엔지니어링 성능 대시보드(가상), 2025.10·2026.10 비교")

# 11 공간음향 막대 ──────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 비교 원형 — 굵은 네이티브 세로 막대(막대:간격 = 5:2), 강조 막대 1개만 듀오톤 A, 나머지 #2E2E2E. "
                          "오른쪽 듀오톤 B 컬러 블록은 핵심 수치 1개와 근거 3행이다. 데이터는 차트 데이터 편집으로 바꾸고 강조 점 채움을 다시 지정한다.")
kicker(s, "02  AUDIO TECH  —  SPATIAL AUDIO")
title(s, f"공간음향 재생 비중이 4년 새 {SPATIAL[0]}%에서 {SPATIAL[-1]}%로, {SPATIAL[-1] / SPATIAL[0]:.0f}배 늘었다", w=8.0, h=1.02)
_t = s.shapes.title
_l, _tp, _h = _t.left, _t.top, _t.height
_t.left, _t.top, _t.width, _t.height = _l, _tp, E(8.0), _h
blk = box(s, 9.0, 0, W - 9.0, 6.62, fill=TE)
set_fill(blk, grad=GB, angle=60)
PL11 = (0.0, 0.12, 1.0, 0.76)
CX, CY, CWD, CHT = ML, 2.15, 7.9, 4.3
cd = CategoryChartData()
cd.categories = YEARS
cd.add_series("공간음향 재생 비중(%)", SPATIAL, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 12, TX, plot_layout=PL11)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 25, 0
axis_style(ch.category_axis, TX, 13, line=BOR, lw=1, face=AR[700])
pl = ch.plots[0]
pl.gap_width = 40
ser = pl.series[0]
fill_of(ser.format, BAR)
grad_fmt(ser.points[4].format, GA, 90)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = '0.0"%"', False
dl.font.size, dl.font.name = Pt(20), FACE[AR[800]][0]
dl.font.color.rgb = rgb(MU)
no_invert(ch)
chart_fonts(ch)
BX = 9.45
text(s, BX, 1.0, 3.3, 0.2, P("SPATIAL AUDIO  ·  2026", S(AR[700], 9, INK, spc=1.8)), wrap=False, check=False)
disp(s, BX - 0.04, 2.75, [(f"{SPATIAL[-1]}", SA(100, INK, spc=-2)), ("%", SA(50, INK))], 100, 3.6)
text(s, BX, 2.9, 3.3, 0.45, P("전체 재생 중 공간음향 재생 비중", S("bold", 11, INK)), wrap=False, check=False)
kv11 = [(f"{SPATIAL_STREAMS:.1f}", "억 회", "공간음향 재생 = 412억 × 23.4%"), ("128", "만 곡", "공간음향 지원 트랙"),
        ("3", "사", "차량 OEM 기본 탑재")]
for i, (v, u, d_) in enumerate(kv11):
    y0 = 3.6 + i * 0.95
    hline(s, BX, 12.85, y0, INK, 0.75)
    disp(s, BX, y0 + 0.62, [(v, SA(34, INK)), (" " + u, S("black", 12, INK))], 34, 3.4)
    text(s, BX, y0 + 0.68, 3.4, 0.2, P(d_, S("semi", 9.5, INK)), wrap=False, check=False)
foot(s, "전체 재생 중 공간음향(바이노럴·멀티채널) 재생 비중, %. 2026 = 집계 52주.", "오실라 오디오 엔지니어링(가상)", w=8.2)

divider("03", "ARTISTS", f"재생 1회당\n{PER_STREAM:.1f}원", "매출 배분·정산 구간·팬 전환 — 아티스트에게 돌아간 몫을 본다.", "darkA",
        "PAGES 13 — 16", 11,
        "[SW 03 간지] 다크 변주 — 배경을 #121212로 덮고 섹션 번호를 듀오톤 A 그라디언트 글자로 바꾼다. 컬러 간지와 다크 간지를 번갈아 써서 "
        "덱의 명암 리듬을 만든다. 헤드라인의 수치는 본문 슬라이드와 같은 값이어야 한다.")

# 13 도넛 ─────────────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 구성비 원형 — 네이티브 도넛(3조각 이하), 강조 조각만 듀오톤 A, 나머지는 #2E2E2E·#3A3A3A. "
                          "가운데 숫자는 강조 조각 비율과 같아야 한다. 오른쪽 내역 표의 금액 합계는 매출 합계와 일치하게 고친다.")
kicker(s, "03  ARTISTS  —  WHERE EACH WON GOES")
title(s, f"매출 1원 중 {SPLIT[0][1] * 100 // REV}전이 아티스트와 권리자에게 돌아간다")
DX, DY, DS = 0.75, 2.05, 4.5
cd = CategoryChartData()
cd.categories = [n for n, _, _ in SPLIT]
cd.add_series("매출 배분(억 원)", [v for _, v, _ in SPLIT], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 9, MU, plot_layout=(0.02, 0.02, 0.96, 0.96))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "60")):
    el = dn.find(qn(tag))
    if el is not None:
        el.set("val", val)
ser = ch.plots[0].series[0]
grad_fmt(ser.points[0].format, GA, 45, line=BG, lw=2.5)
fill_of(ser.points[1].format, BAR, line=BG, lw=2.5)
fill_of(ser.points[2].format, BOR, line=BG, lw=2.5)
chart_fonts(ch)
dcx, dcy = DX + DS / 2, DY + DS / 2
pct0 = round(SPLIT[0][1] / REV * 100)
disp(s, dcx - 1.4, dcy + 0.5, [(str(pct0), SA(104, WH, spc=-3)), ("%", SA(40, WH))], 104, 2.8, align="c", grad=GA)
text(s, dcx - 1.2, dcy + 0.6, 2.4, 0.22, P("아티스트·권리자 몫", S("semi", 10, TX), a="c"), wrap=False, check=False)
RX13 = 6.2
for k, xx, al, ww in (("항목", RX13, "l", 3), ("금액", 9.4, "r", 2.2), ("비중", 11.7, "r", CR - 11.7)):
    text(s, xx, 2.12, ww, 0.16, P(k, S("semi", 8.5, MU), a=al), wrap=False, check=False)
SWC = [None, BAR, BOR]
for i, (nm, v, d_) in enumerate(SPLIT):
    y0 = 2.38 + i * 1.0
    hline(s, RX13, CR, y0, BOR)
    sw = box(s, RX13, y0 + 0.22, 0.16, 0.16, fill=SWC[i] or CO)
    if i == 0:
        set_fill(sw, grad=GA, angle=45)
    text(s, RX13 + 0.3, y0 + 0.14, 3.3, 0.3, P(nm, S("bold", 15, WH, spc=-0.3)), wrap=False, check=False)
    text(s, RX13 + 0.3, y0 + 0.5, 3.6, 0.2, P(d_, S("reg", 9, MU)), wrap=False, check=False)
    disp(s, 8.2, y0 + 0.66, [(won(v), SA(38, WH if i == 0 else TX)), (" 억 원", S("bold", 12, MU))], 38, 3.4, align="r")
    disp(s, 11.7, y0 + 0.66, [(f"{v / REV * 100:.0f}%", SA(24, CO if i == 0 else MU))], 24, CR - 11.7, align="r")
yT = 2.38 + 3.0
hline(s, RX13, CR, yT, TX, 1.0)
text(s, RX13, yT + 0.16, 3, 0.3, P("매출 합계", S("black", 13, WH)), wrap=False, check=False)
disp(s, 8.2, yT + 0.52, [(won(REV), SA(28, WH)), (" 억 원", S("bold", 12, MU))], 28, 3.4, align="r")
disp(s, 11.7, yT + 0.52, [("100%", SA(18, MU))], 18, CR - 11.7, align="r")
text(s, RX13, yT + 0.78, 6.5, 0.28, P([("재생 1회당 ", S("semi", 11, TX)), (f"{PER_STREAM:.2f}원", SA(15, CO)),
                                       (f"  =  정산금 {won(PAYOUT)}억 원 ÷ 재생 412억 회", S("reg", 10.5, MU))]), wrap=False, check=False)
foot(s, f"단위 억 원, 집계 52주. 비율은 매출 {won(REV)}억 원 대비. 감사 전 수치.", "오실라 재무팀(가상)")

# 14 정산 구간 표 ──────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 네이티브 표 원형 — 행 구분은 0.75pt #3A3A3A, 합계 위 1pt 밝은 룰, 강조 구간 행만 #1E1E1E 면. "
                          "정산금 비중 열의 막대는 표 위 도형이며 길이 = 비중 ÷ 최대 비중 × 1.55in. 수치를 바꾸면 인원·금액 합계와 비중 합 100%를 다시 맞춘다.")
kicker(s, "03  ARTISTS  —  PAYOUT TIERS")
title(s, f"1,000만 원 넘게 정산받은 아티스트 {won(TOP_ART)}명이 정산금의 {TOP_PAY / PAYOUT * 100:.0f}%를 받았다")
cols = [2.55, 1.55, 1.3, 1.6, 2.75, 1.33, 1.05]
assert abs(sum(cols) - CW) < 0.01
rows = [0.45, 0.74, 0.74, 0.74, 0.74, 0.62]
TY14 = 2.35
tb = Table(s, ML, TY14, cols, rows)
hdr = ["정산 구간 (연간)", "아티스트", "인원 비중", "정산금", "정산금 비중", "1인 평균", "인원 YoY"]
for c, h_ in enumerate(hdr):
    tb.cell(0, c, P(h_, S("semi", 9, MU), a="l" if c in (0, 4) else "r"), anchor="b", mb=0.08)
tb.hline(0, BOR, 0.75)
maxp = max(t[2] for t in TIERS)


def avg_str(pay_eok, n):
    v = pay_eok * 1e8 / n
    return f"{v / 1e8:.2f}억 원" if v >= 1e8 else (f"{v / 1e4:,.0f}만 원" if v >= 1e6 else f"{v / 1e4:.1f}만 원")


N_ = S(AR[600], 15, WH)
for r, (nm, n, pay, yoy) in enumerate(TIERS, start=1):
    hi = r <= 2
    tb.cell(r, 0, P(nm, S("bold", 14, WH, spc=-0.3)))
    tb.cell(r, 1, P(f"{n:,}", N_, a="r"))
    tb.cell(r, 2, P(f"{n / ARTISTS * 100:.1f}%", S(AR[500], 13, TX), a="r"))
    tb.cell(r, 3, P([(f"{pay:,}", N_), ("억", S("semi", 10, MU))], a="r"))
    tb.cell(r, 4, P(f"{pay / PAYOUT * 100:.1f}%", S(AR[700], 13, WH if hi else TX), a="r"), mr=0.12)
    tb.cell(r, 5, P(avg_str(pay, n), S(AR[500], 12.5, TX), a="r"))
    tb.cell(r, 6, P(f"+{yoy}%", S(AR[700], 13, TE if hi else TX), a="r"))
    tb.hline(r, BOR, 0.75)
    if hi:
        for c in range(7):
            tb.fill(r, c, SUR)
tb.cell(5, 0, P("합계", S("black", 14, WH)))
tb.cell(5, 1, P(f"{ARTISTS:,}", S(AR[800], 15, WH), a="r"))
tb.cell(5, 2, P("100%", S(AR[500], 13, TX), a="r"))
tb.cell(5, 3, P([(f"{PAYOUT:,}", S(AR[800], 15, WH)), ("억", S("semi", 10, MU))], a="r"))
tb.cell(5, 4, P("100%", S(AR[700], 13, TX), a="r"), mr=0.12)
tb.cell(5, 5, P(avg_str(PAYOUT, ARTISTS), S(AR[500], 12.5, TX), a="r"))
tb.cell(5, 6, P(f"+{YOY_ALL:.0f}%", S(AR[700], 13, TX), a="r"))
tb.hline(5, TX, 1.0, side="T")
tb.finalize()
for r, (nm, n, pay, yoy) in enumerate(TIERS, start=1):
    x0, y0, w0, h0 = tb.cell_xy(r, 4)
    b = box(s, x0 + 0.06, y0 + h0 / 2 - 0.08, 1.55 * pay / maxp, 0.16, fill=BOR)
    if r <= 2:
        set_fill(b, grad=GA, angle=0)
text(s, 6.2, 2.0, CR - 6.2, 0.22, P([("■ ", S("bold", 10, CO)),
                                     (f"1,000만 원 이상 {won(TOP_ART)}명 · 정산금 {won(TOP_PAY)}억 원({TOP_PAY / PAYOUT * 100:.1f}%)", S("semi", 10, TX))], a="r"),
     wrap=False, check=False)
foot(s, "정산 구간 = 52주 정산금 합계 기준. 1인 평균 = 정산금 ÷ 인원. YoY = 전년 같은 구간 인원 대비.", "오실라 정산팀(가상)")

# 15 퍼널 ─────────────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 퍼널 원형 — 띠 폭은 값에 정비례(100명 = 6.4in), 왼쪽 정렬. 핵심 단계 띠 1개와 그 단계의 전환율만 듀오톤 A. "
                          "오른쪽 전환율 = 다음 단계 ÷ 이번 단계이며, 값을 바꾸면 띠 폭과 전환율을 함께 다시 계산한다.")
kicker(s, "03  ARTISTS  —  DISCOVERY TO FAN")
c3 = FUNNEL[3][2] / FUNNEL[2][2]
title(s, f"저장이 팬을 만든다 — 저장한 청취자 열 명 중 {round(c3 * 10)}명이 팔로우한다")
FX, FW, FY0, FH, FP = 2.75, 6.4, 2.35, 0.64, 0.84
text(s, 10.25, 2.12, CR - 10.25, 0.16, P("단계 전환율", S("semi", 8.5, MU), a="r"), wrap=False, check=False)
text(s, ML, 2.12, 2, 0.16, P("100명 코호트", S("semi", 8.5, MU)), wrap=False, check=False)
for i, (nm, d_, v) in enumerate(FUNNEL):
    y0 = FY0 + i * FP
    hi = i == 2
    text(s, ML, y0 + 0.1, 2.0, 0.28, P(nm, S("black", 15, WH if hi else TX, spc=-0.3)), wrap=False, check=False)
    text(s, ML, y0 + 0.4, 2.1, 0.2, P(d_, S("reg", 9, MU)), wrap=False, check=False)
    bw_ = max(0.05, FW * v / 100)
    b = box(s, FX, y0, bw_, FH, fill=BOR if i == 0 else BAR)
    if hi:
        set_fill(b, grad=GA, angle=0)
    vv = f"{v:g}"
    disp(s, FX + bw_ + 0.14, y0 + 0.5, [(vv, SA(28, WH if hi else TX)), (" 명", S("bold", 11, MU))], 28, 1.6)
    if i:
        cv = v / FUNNEL[i - 1][2] * 100
        yb = y0 - (FP - FH) / 2
        line(s, 10.1, yb, CR, yb, BOR, 0.75, dash="dash")
        t_ = disp(s, 10.25, yb + 0.15, [(f"{cv:.0f}%", SA(26, WH if i == 3 else MU))], 26, CR - 10.25, align="r",
                  grad=GA if i == 3 else None)
        text(s, 10.25, yb + 0.18, CR - 10.25, 0.18, P(f"{FUNNEL[i - 1][0]} → {nm}", S("semi", 8.5, WH if i == 3 else MU), a="r"),
             wrap=False, check=False)
foot(s, "2026년 신규 발매곡을 추천으로 처음 들은 청취자 100명 기준 코호트, 발견 후 90일 추적.", "오실라 아티스트 인사이트(가상)")

# 16 인용 ─────────────────────────────────────────────────────────────
s = D.slide(L_FULL, notes="[SW 05 풀블리드] 인용 쇼피스 — 듀오톤 A 풀블리드, 잘려 들어오는 Anton 따옴표, Pretendard Black 40pt 인용 최대 3줄. "
                          "오른쪽 가로 막대 24개는 07 슬라이드와 같은 시간대 데이터이며 강조 시간대만 흰색이다. 인물은 가상이어야 한다.")
bg(s, grad=GA, angle=45)
disp(s, 0.3, 3.62, [("“", SA(360, INK))], 360, 2.5)
text(s, ML, 2.35, 9.8, 2.4, P("새벽에 듣는 사람들을 위해 만든 음악이,\n정말로 새벽에 가장 많이 재생됐다.", S("black", 44, INK, spc=-1.6), ls=1.12))
text(s, ML, 5.2, 6, 0.32, P("서지온", S("black", 16, INK)), wrap=False, check=False)
text(s, ML, 5.55, 9, 0.24, P(f"앰비언트 프로듀서 · 「{TOP10[1][0]}」 {TOP10[1][2]:.2f}억 회 · 2026 TOP 10 2위 · 가상 인물", S("semi", 10.5, INK)),
     wrap=False, check=False)
QX, QY0, QY1 = 10.95, 1.0, 6.4
qp = (QY1 - QY0) / 24
for hh, v in enumerate(LOFI_H):
    box(s, QX, QY0 + qp * hh + qp * 0.2, 1.75 * v / max(LOFI_H), qp * 0.6, fill=WH if hh in NIGHT else INK)
for hh in (0, 6, 12, 18):
    text(s, QX - 0.36, QY0 + qp * hh + qp * 0.5 - 0.08, 0.3, 0.16, P(f"{hh:02d}", S(AR[700], 8, INK), a="r"), wrap=False, check=False)
text(s, QX, 6.5, 1.8, 0.4, [P("시간대별 재생 비중", S("semi", 8, INK)), P(f"흰색 = 23–03시 {NIGHT_PCT:.1f}%", S("semi", 8, INK))],
     check=False)

divider("04", "PARTNERS", "다음 트랙은\n함께 만든다", "파트너 프로그램 6종의 도달과 전환, 그리고 2027년 로드맵.", "darkB",
        "PAGES 18 — 19", 17,
        "[SW 03 간지] 다크 변주 B — 섹션 번호와 파형 띠를 듀오톤 B로 칠한다. 앞 장이 컬러 풀블리드(인용)일 때 다크 간지를 써서 연속 컬러 장을 피한다. "
        "구성 요소의 위치는 다른 간지와 동일하다.")

# 18 파트너 매트릭스 ─────────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 2×2 매트릭스 원형 — 축 1pt #3A3A3A L자, 사분면 경계는 점선, 사분면 채움 없음. 점은 0.36in 직각 사각형, "
                          "강조 1개 듀오톤 A + 보조 1개 듀오톤 B. 좌표 = 경계 상자 안에서 값 비례(가로 0–1,000만 명, 세로 0–6%)로 다시 계산한다.")
kicker(s, "04  PARTNERS  —  REACH × CONVERSION")
title(s, "도달과 전환을 함께 잡은 파트너 경로는 라이브 티켓 연동 하나다")
MX0, MX1, MY0, MY1 = 1.15, 8.45, 2.5, 6.15


def mx(r):
    return MX0 + (MX1 - MX0) * r / 1000


def my(c):
    return MY1 - (MY1 - MY0) * c / 6


line(s, MX0, MY0 - 0.1, MX0, MY1, BOR, 1.0)
line(s, MX0, MY1, MX1, MY1, BOR, 1.0)
line(s, mx(400), MY0 - 0.1, mx(400), MY1, BOR, 0.75, dash="dash")
line(s, MX0, my(3), MX1, my(3), BOR, 0.75, dash="dash")
for r in range(0, 1001, 200):
    text(s, mx(r) - 0.4, MY1 + 0.08, 0.8, 0.16, P(f"{r:,}", S(AR[600], 8, MU), a="c"), wrap=False, check=False)
for c in range(0, 7):
    text(s, MX0 - 0.5, my(c) - 0.08, 0.38, 0.16, P(f"{c}%", S(AR[600], 8, MU), a="r"), wrap=False, check=False)
text(s, MX1 - 3, MY1 + 0.3, 3, 0.16, P("도달 · 만 명 →", S("semi", 8.5, MU), a="r"), wrap=False, check=False)
text(s, ML, MY0 - 0.5, 2, 0.16, P("↑ 전환율 (%)", S("semi", 8.5, MU)), wrap=False, check=False)
QL = S(AR[700], 7.5, MU, spc=1.4)
text(s, MX1 - 3.2, MY0 - 0.27, 3.2, 0.16, P("HIGH REACH · HIGH CONVERSION", S(AR[700], 7.5, CO, spc=1.4), a="r"), wrap=False, check=False)
text(s, MX0 + 0.12, MY0 - 0.27, 3, 0.16, P("NICHE · HIGH CONVERSION", QL), wrap=False, check=False)
text(s, MX1 - 3.2, my(3) + 0.08, 3.2, 0.16, P("BROAD · LOW CONVERSION", QL, a="r"), wrap=False, check=False)
text(s, MX0 + 0.12, MY1 - 0.24, 3, 0.16, P("SMALL · LOW CONVERSION", QL), wrap=False, check=False)
for i, (nm, r, c) in enumerate(PARTNERS):
    x_, y_ = mx(r), my(c)
    sz = 0.36
    b = box(s, x_ - sz / 2, y_ - sz / 2, sz, sz, fill=BAR)
    if i == 0:
        set_fill(b, grad=GA, angle=45)
    elif i == 1:
        set_fill(b, grad=GB, angle=45)
    left = i in (1, 2)
    tx = x_ - sz / 2 - 2.38 if left else x_ + sz / 2 + 0.1
    text(s, tx, y_ - 0.21, 2.28, 0.42, [P(nm, S("bold", 10.5, WH if i < 2 else TX, spc=-0.2), a="r" if left else "l", lsp=13),
                                        P(f"{r}만 · {c}%", S(AR[600], 9, MU), a="r" if left else "l", lsp=12)], check=False)
RX18 = 9.25
hline(s, RX18, CR, 2.15, WH, 1.0)
text(s, RX18, 2.27, 3.4, 0.16, P("LIVE TICKET LINK  ·  52 WEEKS", S(AR[700], 7.5, MU, spc=1.4)), wrap=False, check=False)
disp(s, RX18 - 0.03, 3.55, [(f"{LIVE_CONV:.1f}", SA(84, WH, spc=-2)), ("만 명", S("black", 22, WH))], 84, 3.5, grad=GA, only={f"{LIVE_CONV:.1f}"})
text(s, RX18, 3.68, 3.4, 0.5, P(f"라이브 티켓 연동으로 공연을 예매한 청취자 = 도달 {PARTNERS[0][1]}만 명 × 전환 {PARTNERS[0][2]}%",
                                S("reg", 10, TX), ls=1.35))
kv18 = [("연동 기획사", "12곳 → 30곳", "2027.06"), ("차량 공간음향 OEM", "3사 → 5사", "2027.09")]
for i, (k, v, d_) in enumerate(kv18):
    y0 = 4.5 + i * 0.78
    hline(s, RX18, CR, y0, BOR)
    text(s, RX18, y0 + 0.1, 2.5, 0.16, P(k, S("semi", 8.5, MU)), wrap=False, check=False)
    text(s, RX18, y0 + 0.32, 2.5, 0.3, P(v, S("black", 15, WH, spc=-0.3)), wrap=False, check=False)
    text(s, CR - 1.2, y0 + 0.36, 1.2, 0.22, P(d_, S(AR[700], 10, TE), a="r"), wrap=False, check=False)
foot(s, "도달 = 프로그램 노출 청취자 수(만 명), 전환 = 예매·구매·구독 완료율(%). 집계 52주.", "오실라 파트너십팀(가상)")

# 19 로드맵 파형 타임라인 ────────────────────────────────────────────────
s = D.slide(L_BODY, notes="[SW 04 본문 · 헤드라인] 타임라인 원형 — 기준선은 낮은 파형 띠, 마일스톤은 띠를 뚫고 솟는 듀오톤 A 막대다. x = 2026.11.01부터의 개월 수 × 0.8667in. "
                          "라벨은 위·아래로 번갈아 둬 겹침을 피하고, 현재 시점만 듀오톤 B 막대로 표시한다.")
kicker(s, "04  PARTNERS  —  ROADMAP 2027")
title(s, "2027년에는 다섯 번의 릴리스로 정산 주기와 파트너 연결을 바꾼다")
T0, TM = ML, 14
YB = 4.35


def tx_(y, m, d=15):
    return T0 + CW * (((y - 2026) * 12 + (m - 11)) + (d - 1) / 30) / TM


bars(s, ML, CR, YB, env(84, seed=23, lo=0.25), 0.2, bw_ratio=0.45, grad=None, color=BAR)
for k in range(TM):
    yy, mm = 2026 + (10 + k) // 12, (10 + k) % 12 + 1
    xk = T0 + CW * k / TM
    lab = dt.date(yy, mm, 1).strftime("%b").upper() + (f" {yy}" if mm in (1,) or k == 0 else "")
    text(s, xk + 0.04, YB + 0.3, 0.86, 0.16, P(lab, S(AR[700], 7, WH if mm == 1 else MU, spc=0.8)), wrap=False, check=False)
    line(s, xk, YB + 0.28, xk, YB + 0.42, BOR if mm != 1 else TX, 0.75)
MS = [(2027, 1, "일 단위 정산 리포트", "정산 확인 주기 월 1회 → 매일", "up"),
      (2027, 3, "공간음향 마스터링 툴 무료화", "지원 트랙 128만 곡 → 300만 곡", "dn"),
      (2027, 6, "라이브 티켓 연동 확대", "연동 기획사 12곳 → 30곳", "up"),
      (2027, 9, "차량 공간음향 OEM 확대", "기본 탑재 3사 → 5사", "dn"),
      (2027, 12, "인디 아티스트 펀드 집행", "300억 원 · 1,000팀", "up")]
for y_, m_, t_, d_, pos in MS:
    xm = tx_(y_, m_)
    up = pos == "up"
    b = box(s, xm - 0.04, 3.05 if up else YB, 0.08, (YB - 3.05) if up else (5.7 - YB), fill=CO)
    set_fill(b, grad=GA if up else GAR, angle=90)
    right = xm < 11.5
    lx = xm + 0.14 if right else xm - 2.64
    ly = 2.15 if up else 5.0
    al = "l" if right else "r"
    disp(s, lx, ly + 0.36, [(f"{y_}.{m_:02d}", SA(22, WH))], 22, 2.5, align=al)
    text(s, lx, ly + 0.42, 2.5, 0.26, P(t_, S("bold", 12, WH, spc=-0.2), a=al), wrap=False, check=False)
    text(s, lx, ly + 0.68, 2.5, 0.2, P(d_, S("reg", 9.5, MU), a=al), wrap=False, check=False)
xn = tx_(2026, 11, 28)
b = box(s, xn - 0.04, 3.7, 0.08, 1.3, fill=TE)
set_fill(b, grad=GB, angle=90)
text(s, xn - 0.6, 3.45, 1.2, 0.18, P("NOW · 2026.11", S(AR[700], 8, TE, spc=1.0), a="c"), wrap=False, check=False)
foot(s, "일정은 2026.11 기준 계획이며 변경될 수 있다. 수치 목표는 해당 시점 누적 기준.", "오실라 전략실(가상)")

# 20 마무리 ───────────────────────────────────────────────────────────
s = D.slide(L_FULL, notes="[SW 05 풀블리드] 마무리 포스터 — 듀오톤 A 풀블리드 위 Anton 150pt 두 줄, 하단 파형은 왼쪽에서 오른쪽으로 감쇠해 무음(평선)으로 끝난다. "
                          "연락처 3칸만 바꾸고, 파형 감쇠는 표지 파형과 짝을 이루므로 지우지 않는다.")
bg(s, grad=GA, angle=45)
disp(s, 0.45, 2.85, [("SEE YOU", SA(150, INK, spc=-1))], 150, 7.5)
disp(s, 0.45, 4.85, [("IN 2027", SA(150, INK, spc=-1))], 150, 7.5)
ct = [("PARTNERSHIPS", "partners@oscilla.example"), ("ARTIST SUPPORT", "artists@oscilla.example"),
      ("REPORT", "오실라 아티스트·파트너 연간 리포트 2026\nVOL. 06 · 2026.11.28 발행")]
for i, (k, v) in enumerate(ct):
    y0 = 1.25 + i * 0.95
    hline(s, 8.75, CR, y0, INK, 0.75)
    text(s, 8.75, y0 + 0.1, 4, 0.16, P(k, S(AR[700], 8, INK, spc=1.6)), wrap=False, check=False)
    text(s, 8.75, y0 + 0.32, 4, 0.5, P(v, S("bold", 11.5, INK), ls=1.3), check=False)
n20 = 110
dec = [max(0.0, math.exp(-3.4 * i / n20) * (0.55 + 0.45 * rnd(i, 5))) for i in range(n20)]
dec = [v if i < n20 * 0.8 else 0.0 for i, v in enumerate(dec)]
bars(s, -0.1, W + 0.1, 6.1, dec, 0.9, bw_ratio=0.55, grad=None, color=INK, vmax=1.0, minh=0.008)
text(s, CR - 6, 6.45, 6, 0.2, P("파형 = 감쇠 · 무음으로 끝나는 마지막 트랙", S("semi", 8, INK), a="r"), wrap=False, check=False)

# ── 저장 ─────────────────────────────────────────────────────────────
for sl in D.prs.slides:
    rm_empty_ph(sl)
out = os.path.join(HERE, "template.pptx")
D.save(out)
NAMES = ["cover", "tracklist", "big-number", "divider-listening", "hero-waveform-chart", "top10-ranking", "radial-clock",
         "genre-line-chart", "divider-audio-tech", "latency-signal-chain", "spatial-column-chart", "divider-artists",
         "revenue-donut", "payout-table", "fan-funnel", "artist-quote", "divider-partners", "partner-matrix",
         "roadmap-wave-timeline", "closing"]
assert len(NAMES) == len(D.prs.slides), (len(NAMES), len(D.prs.slides))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 3, 5, 7, 10, 16], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join(WARN) if WARN else "no overflow warnings")
