# -*- coding: utf-8 -*-
"""ppt-motie-slogan-infographic v5 — 정부 부처 슬로건형 정책 인포그래픽(레퍼런스 미러) 네이티브 템플릿 20장.
원본: 부처 업무보고 22p(premium10v3/pages_src/motie). 가상 기관 '산업미래부'·가상 슬로건으로 대체.
"""
import os, sys, math, json, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *                      # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.enum.dml import MSO_LINE_DASH_STYLE

# ── 팔레트(원본 tokens.json + 원본 페이지 실측 보정) ──
NAVY9, NAVY8, NAVY7, NAVY6, NAVY5 = "001838", "002048", "002858", "003070", "004890"
HDR = "143454"                       # 실측: 카드 헤더 네이비(p-14·15·16), 키워드(p-09)
INK, CRUMB, MUTED, BORDER = "1C2848", "303040", "5C6470", "E0E0E0"
BLUE, B2, B3, B4, B5 = "0066CC", "0080D0", "0099DC", "00ACC1", "00BCD4"
LINK, B300 = "0060C0", "1050B0"
CYAN, CYAN2, YG = "48F8F8", "20D0F8", "C8F018"
GOLD, GOLD2, ORANGE = "F2C45C", "F8B858", "FF9800"
PALE, PALECY, GRAY, WHITE = "E8F0F8", "E8F8F8", "F0F0F0", "FFFFFF"
RED = "EC3C4C"                       # 실측: p-04 하단 경고문 단발
MBLUE, MGREEN, MORANGE = "125AA2", "068A4E", "F6A206"   # 실측: p-18 세계지도 라벨 3색
SKY, STEEL, STEEL2, PILL, PANEL = "9CC8EA", "B8C6D6", "D5DEE8", "D9E6F3", "DCE5F0"
CHAR, CHAR2, NIGHT, DUSK = "303040", "0E0E16", "061226", "3A4A63"

D = Deck({"name": "Industry Slogan Navy",
          "colors": {"dk1": INK, "lt1": WHITE, "dk2": NAVY7, "lt2": PALE,
                     "accent1": BLUE, "accent2": B2, "accent3": B3, "accent4": B5,
                     "accent5": GOLD, "accent6": NAVY5, "hlink": LINK, "folHlink": MUTED},
          "major": "Pretendard Black", "minor": "Pretendard"})
L1, L2, L3, L4, L5 = "01 표지 · 슬로건 풀스크린", "02 정책 인트로 · 인용 슬로건", "03 본문 · 라이트", "04 본문 · 다크", "05 빈 화면"
D.keep_layouts({0: L1, 2: L2, 1: L3, 3: L4, 6: L5})
bg(D.prs.slide_master, color=WHITE)


def ph_of(lo, kind):
    for p in lo.placeholders:
        t = p.placeholder_format.type
        if kind == "title" and t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return p
        if kind == "body" and p.placeholder_format.idx == 1:
            return p
    return None


# 4번 레이아웃(Two Content) 두 번째 본문 제거
for p in list(D.layouts[L4].placeholders):
    if p.placeholder_format.idx == 2:
        p._element.getparent().remove(p._element)

bg(D.layouts[L1], grad=[(0, NAVY9), (0.55, NAVY6), (1, NAVY9)], angle=90)
style_placeholder(ph_of(D.layouts[L1], "title"), 0.8, 2.25, 11.73, 1.5, 54, "black", GOLD, spc=-1.5, anchor="m", align="c", prompt="가상 슬로건을 한 줄로")
style_placeholder(ph_of(D.layouts[L1], "body"), 0.45, 0.34, 6.0, 0.3, 9.5, "reg", WHITE, prompt="기관명 업무보고")
bg(D.layouts[L2], grad=[(0, NAVY9), (1, NAVY7)], angle=90)
style_placeholder(ph_of(D.layouts[L2], "title"), 1.0, 2.2, 11.33, 1.3, 46, "black", WHITE, spc=-1.2, anchor="m", align="c", prompt="“ 실행과제 슬로건 ”")
style_placeholder(ph_of(D.layouts[L2], "body"), 0.45, 0.34, 7.5, 0.28, 9.5, "reg", WHITE, prompt="실행과제 N. 과제명")
bg(D.layouts[L3], grad=[(0, WHITE), (1, PALE)], angle=90)
style_placeholder(ph_of(D.layouts[L3], "title"), 0.8, 0.7, 11.73, 0.9, 32, "black", INK, spc=-1.0, anchor="m", align="c", prompt="결론형 헤드라인(강조어는 블루)")
style_placeholder(ph_of(D.layouts[L3], "body"), 0.45, 0.34, 7.5, 0.28, 9.5, "reg", CRUMB, prompt="실행과제 N. 과제명")
bg(D.layouts[L4], grad=[(0, NAVY7), (1, NAVY6)], angle=90)
style_placeholder(ph_of(D.layouts[L4], "title"), 0.8, 0.7, 11.73, 0.9, 32, "black", WHITE, spc=-1.0, anchor="m", align="c", prompt="결론형 헤드라인")
style_placeholder(ph_of(D.layouts[L4], "body"), 0.45, 0.34, 7.5, 0.28, 9.5, "reg", WHITE, prompt="실행과제 N. 과제명")
bg(D.layouts[L5], color=WHITE)

# 워드마크(가상 기관 · 표지/종결 레이아웃 전용)
sc = D.scratch()
D.move_to_layout(box(sc, 11.02, 6.9, 0.28, 0.28, line=WHITE, lw=1.5, shape="oval"), L1)
D.move_to_layout(box(sc, 11.1, 6.98, 0.12, 0.12, fill=WHITE, shape="oval"), L1)
D.move_to_layout(text(sc, 11.4, 6.86, 1.5, 0.36, P("산업미래부", S("bold", 12.5, WHITE, spc=-0.3)), anchor="m"), L1)


# ── 헬퍼 ──
def rm_ph(s, idx):
    for p in list(s.placeholders):
        if p.placeholder_format.idx == idx:
            p._element.getparent().remove(p._element)


def title(s, paras, x, y, w, h):
    t = s.shapes.title
    t.left, t.top, t.width, t.height = E(x), E(y), E(w), E(h)
    fill_tf(t.text_frame, paras)
    _check_fit(paras, w, h, label="title")


def crumb(s, n, label, dark=False):
    c = WHITE if dark else CRUMB
    ph = [p for p in s.placeholders if p.placeholder_format.idx == 1][0]
    runs = [(f"실행과제 {n}. ", S("reg", 9.5, c))]
    for ch in label:
        hj = 0x4E00 <= ord(ch) <= 0x9FFF
        st = S("notoserifkr-900", 9.5, c, ea="notoserifkr-900") if hj else S("bold", 9.5, c)
        if runs[-1][1] is st or (len(runs) > 1 and runs[-1][1]["f"] == st["f"]):
            runs[-1] = (runs[-1][0] + ch, runs[-1][1])
        else:
            runs.append((ch, st))
    fill_tf(ph.text_frame, P(runs))


def R(t, f, sz, c, spc=-1.0):
    return (t, S(f, sz, c, spc=spc))


def P1(run, **kw):
    return P([run], **kw)


def fit(runs, maxw):
    w = text_fit_w([P(runs)])
    k = min(1.0, maxw / w)
    return [(t, dict(st, s=round(st["s"] * k, 1))) for t, st in runs]


def slot(s, x, y, w, h, grad, cap=None, angle=90, capc="D5DEE8", shape="rect", adj=None, capy=None):
    r = box(s, x, y, w, h, shape=shape, adj=adj)
    set_fill(r, grad=grad, angle=angle)
    if cap:
        text(s, x + 0.1, (capy if capy is not None else y + h - 0.27), w - 0.2, 0.2, P(cap, S("med", 7, capc)), check=False)
    return r


def glow(s, cx, cy, rx, ry, color, a):
    o = box(s, cx - rx, cy - ry, 2 * rx, 2 * ry, shape="oval")
    set_fill(o, grad=[(0, color, a), (1, color, 0)], kind="circle")
    return o


def foot(s, x, y, w, t, c=MUTED, a="l"):
    text(s, x, y, w, 0.22, P(t, S("reg", 7.5, c), a=a), check=False)


def quote_runs(body, size, color=WHITE):
    q = S("black", size * 1.15, color, sup=True)
    return [("“  ", q)] + body + [("  ”", q)]


# 한반도(남한) 윤곽 — 경위도 근사
KOR = [(126.15, 37.72), (126.55, 37.78), (126.68, 37.95), (127.05, 38.25), (127.55, 38.32), (128.05, 38.30), (128.36, 38.62),
       (128.55, 38.35), (128.88, 37.90), (129.10, 37.60), (129.35, 37.25), (129.45, 36.85), (129.42, 36.40), (129.58, 36.05),
       (129.45, 35.90), (129.38, 35.55), (129.28, 35.32), (129.05, 35.10), (128.75, 35.02), (128.55, 34.85), (128.30, 34.88),
       (128.05, 34.95), (127.75, 34.75), (127.55, 34.62), (127.35, 34.50), (127.05, 34.55), (126.75, 34.32), (126.48, 34.35),
       (126.30, 34.62), (126.40, 34.95), (126.30, 35.15), (126.45, 35.55), (126.70, 35.95), (126.55, 36.15), (126.48, 36.50),
       (126.15, 36.68), (126.30, 36.95), (126.72, 37.00), (126.85, 37.20), (126.62, 37.38), (126.70, 37.55), (126.50, 37.65)]
JEJU = [(126.55 + 0.38 * math.cos(a / 12 * 2 * math.pi), 33.38 + 0.17 * math.sin(a / 12 * 2 * math.pi)) for a in range(12)]


def kproj(x0, y0, H, wide=1.12):
    ky = H / 5.65
    kx = ky / wide
    return lambda lon, lat: (x0 + (lon - 125.9) * kx, y0 + (38.75 - lat) * ky)


def korea(s, pr, grad, angle=90, line_c=None, lw=0.75, la=None):
    out = []
    for pts in (KOR, JEJU):
        sh = poly(s, [pr(*p) for p in pts], fill=WHITE, line=line_c, lw=lw)
        set_fill(sh, grad=grad, angle=angle)
        if line_c and la:
            line_alpha(sh, la)
        out.append(sh)
    return out


def notes(name, rule):
    return f"[{name}] {rule}"


random.seed(7)

# ══════════════ 01 표지 ══════════════
s = D.slide(L1, notes(L1, "원본 p-01 미러. 행성 지평선의 시안 림과 위로 곧게 선 빛기둥이 시그니처이며, 슬로건은 한 줄·골드, 강조 음절만 크게(웜 골드) 둔다. 슬로건 플레이스홀더의 텍스트만 교체하고 강조 런의 크기·색은 유지한다."))
planet = box(s, -4.4, 4.7, 22.13, 12.0, shape="oval")
set_fill(planet, grad=[(0, NAVY5), (0.16, NAVY7), (0.5, NAVY9)], angle=90)
for lw_, c_, a_ in ((40, B3, 0.06), (18, B3, 0.12), (7, CYAN, 0.3), (2, CYAN, 0.95)):
    rim = box(s, -4.4, 4.7, 22.13, 12.0, line=c_, lw=lw_, shape="oval")
    line_alpha(rim, a_)
glow(s, 6.67, 5.5, 2.4, 1.0, B3, 0.6)
beam = poly(s, [(6.64, 0.6), (6.70, 0.6), (6.97, 5.3), (6.37, 5.3)], fill=CYAN)
set_fill(beam, grad=[(0, CYAN, 0), (0.7, CYAN, 0.16), (1, CYAN, 0.42)], angle=90)
korea(s, kproj(6.08, 4.78, 1.45), [(0, CYAN, 0.95), (1, B2, 0.75)], line_c=CYAN, lw=0.75, la=0.9)
title(s, [P(fit([R("내일", "black", 64, GOLD2, -1.5), R("의 공장을 ", "black", 54, GOLD, -1.5),
                 R("오늘", "black", 64, GOLD2, -1.5), R(" 짓는다", "black", 54, GOLD, -1.5)], 11.4), a="c", ls=1.0)],
      0.8, 1.95, 11.73, 1.5)
fill_tf([p for p in s.placeholders if p.placeholder_format.idx == 1][0].text_frame,
        P([("2027 ", S("bold", 9.5, WHITE)), ("산업미래부 업무계획", S("reg", 9.5, WHITE))]))

# ══════════════ 02 5대 성과 ══════════════
s = D.slide(L3, notes(L3, "원본 p-02 미러. 결론형 슬로건 제목 → 세로 헤어라인으로 나눈 5열 성과 표(네이티브 표) → 곡선 경계 아래 5분할 사진 띠 순서다. 열 수는 5로 고정하고, 사진 띠는 이미지 슬롯을 실제 사진으로 교체한다(캡션 오버레이 유지)."))
rm_ph(s, 1)
cols5 = [("스마트공장", "2,400곳 고도화"), ("수출 시장", "48개국 신규 개척"), ("핵심소재", "자립률 62%"), ("제조 데이터", "공유 플랫폼 개통"), ("산단 전력망", "직결선 착공")]
grads5 = [[(0, B300), (1, NAVY8)], [(0, SKY), (0.45, B2), (1, NAVY6)], [(0, NAVY6), (1, NAVY9)], [(0, NAVY5), (1, NAVY8)], [(0, STEEL), (0.5, DUSK), (1, NAVY7)]]
caps5 = ["공장 현장 점검", "수출 선적 부두", "기술 전시장", "생산라인 관제실", "산업단지 야경"]
for i in range(5):
    slot(s, i * 2.6667, 3.2, 2.6667, 4.3, grads5[i], "이미지 교체 · " + caps5[i])
for i in range(1, 5):
    l_ = line(s, i * 2.6667, 3.2, i * 2.6667, 7.5, WHITE, 0.75)
    line_alpha(l_, 0.6)
wave = [(x / 40 * 13.333, 3.85 - 0.55 * (x / 40) - 0.14 * math.sin(math.pi * x / 40)) for x in range(41)]
cover = poly(s, [(0, 0), (13.333, 0)] + wave[::-1], fill=WHITE)
set_fill(cover, grad=[(0, WHITE), (1, PALE)], angle=90)
l1 = poly(s, [(x, y + 0.05) for x, y in wave], line=B2, lw=3.5, closed=False)
line_alpha(l1, 0.85)
l2 = poly(s, [(x, y + 0.13) for x, y in wave], line=B5, lw=1.25, closed=False)
line_alpha(l2, 0.7)
title(s, [P([R("지난 1년, 숫자로 남긴 ", "black", 34, INK), R("다섯 장면", "black", 38, INK)], a="c", ls=1.0)], 0.8, 0.95, 11.73, 0.9)
tb = Table(s, 0.92, 2.2, [2.3] * 5, [0.82])
for c, (a_, b_) in enumerate(cols5):
    tb.cell(0, c, [P(a_, S("bold", 13.5, INK, spc=-0.3), a="c", ls=1.05), P(b_, S("bold", 14.5, INK, spc=-0.3), a="c", ls=1.05)])
    if c < 4:
        tb.border(0, c, "R", "A9B4C4", 0.75)
tb.finalize()
text(s, 0.25, 4.05, 2.4, 0.4, P("공장 현장 점검", S("black", 17, WHITE, spc=-0.5)))
text(s, 0.25, 4.43, 2.4, 0.25, P("2026. 9.  창원", S("semi", 8, WHITE)))
text(s, 8.15, 4.0, 2.4, 0.8, P("데이터가 돌리는\n생산라인", S("black", 15, GOLD, spc=-0.4), ls=1.05))
foot(s, 7.9, 7.2, 5.2, "주: 2026년 12월 집계(가상) · 자료: 산업미래부", c=WHITE, a="r")

# ══════════════ 03 인용 · 다크 사진 ══════════════
s = D.slide(L2, notes(L2, "원본 p-03 미러. 왼쪽에 큰 인용부호로 감싼 2행 인용, 오른쪽 45%는 역광 인물·상징물 사진 슬롯이다. 인용의 핵심어(대구 쌍)만 크게 키우고, 출처는 인용 끝선에 맞춘 11pt 한 줄로 둔다."))
rm_ph(s, 1)
bg(s, grad=[(0, NAVY9), (1, NAVY5)], angle=0)
slot(s, 7.0, 0, 6.333, 7.5, [(0, NAVY7, 0), (0.45, B300, 0.4), (1, NAVY9, 0.75)], "이미지 교체 · 상징 동상(야간 역광)", angle=0)
glow(s, 10.6, 2.4, 2.6, 2.6, B2, 0.35)
title(s, [P([("“  ", S("black", 42, WHITE, sup=True)), R("쇠", "black", 46, WHITE), R("는 두드릴수록", "black", 37, WHITE)], a="l", ls=1.1),
          P([R("단단한 ", "black", 37, WHITE), R("연장", "black", 46, WHITE), R("이 된다.", "black", 37, WHITE), ("  ”", S("black", 42, WHITE, sup=True))], a="l", ls=1.1, indent=0.6)],
      0.7, 1.95, 7.0, 2.3)
text(s, 2.9, 4.35, 4.6, 0.3, P([("주물 장인 오세윤", S("bold", 11, WHITE)), (",  『작업 노트』", S("reg", 11, WHITE))], a="r"))

# ══════════════ 04 위기 진단 2-패널 ══════════════
s = D.slide(L5, notes(L5, "원본 p-04 미러. 왼쪽 밝은 패널(외부 요인)과 찢긴 종이 경계의 차콜 패널(내부 요인)을 대비하고, 차콜 패널 하단 검은 띠에 적색 경고문 한 줄로 결론을 낸다. 행은 3개 고정, 썸네일은 이미지 슬롯을 교체한다."))
bg(s, color=PALE)
pts = []
for k in range(76):
    yy = k * 0.1
    pts.append((6.45 - 0.45 * yy / 7.5 + random.uniform(-0.05, 0.05), yy))
fiber = poly(s, [(x - 0.07 + random.uniform(-0.03, 0.03), y) for x, y in pts] + [(13.4, 7.5), (13.4, 0)], fill=WHITE)
poly(s, pts + [(13.4, 7.5), (13.4, 0)], fill=CHAR)
text(s, 0.3, 0.85, 5.6, 0.75, P("바깥의 파고", S("black", 31, INK, spc=-1.2), a="c"), anchor="m")
text(s, 6.6, 0.85, 6.3, 0.75, P("안쪽의 균열", S("black", 31, WHITE, spc=-1.2), a="c"), anchor="m")
L_rows = [("보조금 경쟁", "주요국 생산시설 유치\n보조금 잇단 확대"), ("기술 봉쇄", "첨단 장비·소재 반출 심사 강화"), ("탄소 비용", "수입품 탄소 배출량 신고 의무화")]
R_rows = [("인력 공백", "숙련 기능인력 평균 연령 54세"), ("투자 정체", "제조업 설비투자 3년째 제자리"), ("에너지 부담", "산업용 전기요금 5년간 41% 상승")]
lg = [[(0, B300), (1, NAVY8)], [(0, STEEL), (1, DUSK)], [(0, NAVY6), (1, INK)]]
for i, (h_, d_) in enumerate(L_rows):
    y = 2.05 + i * 1.18
    slot(s, 0.32, y, 2.15, 1.0, lg[i], "이미지 교체")
    text(s, 2.67, y + 0.06, 3.2, 0.36, P(h_, S("bold", 15.5, INK, spc=-0.4)))
    text(s, 2.67, y + 0.44, 3.2, 0.5, P(d_, S("reg", 10.5, MUTED), ls=1.1))
    if i < 2:
        line(s, 2.67, y + 1.09, 5.75, y + 1.09, "C3CCD8", 0.75)
for i, (h_, d_) in enumerate(R_rows):
    y = 2.05 + i * 1.18
    slot(s, 6.85, y, 2.0, 1.0, [(0, NAVY6), (1, CHAR2)], "이미지 교체", capc="9AA4B2")
    text(s, 9.05, y + 0.12, 3.8, 0.36, P(h_, S("bold", 15.5, WHITE, spc=-0.4)))
    text(s, 9.05, y + 0.5, 3.8, 0.3, P(d_, S("reg", 10.5, "C8CDD6")))
    if i < 2:
        line(s, 9.05, y + 1.09, 12.85, y + 1.09, MUTED, 0.75)
chev = poly(s, [(8.85, 5.72), (11.05, 5.72), (9.95, 6.12)], fill=GRAY)
set_fill(chev, grad=[(0, GRAY, 0.15), (1, GRAY, 0.9)], angle=90)
bar = box(s, 6.9, 6.3, 6.1, 0.66)
set_fill(bar, grad=[(0, CHAR2, 0.2), (0.5, CHAR2, 1), (1, CHAR2, 0.2)], angle=0)
text(s, 6.9, 6.3, 6.1, 0.66, P("버티는 힘이 바닥나고 있다", S("bold", 19, RED, spc=-0.5), a="c"), anchor="m")

# ══════════════ 05 슬로건 풀스크린 · 라이트 ══════════════
s = D.slide(L3, notes(L3, "원본 p-05 미러. 연한 시안 바탕에 2행 슬로건만 두는 임팩트 장이다. 2행은 1행보다 오른쪽으로 들여 쓰고(의도된 어긋남), 각 행 첫 음절만 키운다. 다른 요소를 더하지 않는다."))
rm_ph(s, 1)
bg(s, grad=[(0, PALECY), (0.6, WHITE), (1, PALE)], angle=45)
for (x, y, d_, f_, a_) in ((-1.9, -2.5, 6.4, WHITE, 0.5), (9.4, 4.1, 5.8, B5, 0.07), (10.9, 0.55, 1.5, WHITE, 0.45), (0.9, 5.6, 1.1, B5, 0.06)):
    o = box(s, x, y, d_, d_, shape="oval", line=WHITE, lw=1.25)
    set_fill(o, f_, alpha=a_)
title(s, [P([R("주", "black", 60, INK, -1.5), R("저하는 사이,", "black", 50, INK, -1.5)], a="l", ls=1.15),
          P([R("경", "black", 60, INK, -1.5), R("쟁은 끝난다", "black", 50, INK, -1.5)], a="l", ls=1.15, indent=0.85)],
      3.55, 2.3, 7.0, 2.5)

# ══════════════ 06 3대 정책방향(목차) ══════════════
s = D.slide(L5, notes(L5, "원본 p-06 미러이자 덱의 목차 역할이다. 중앙 흰 원에 '3대 + 과제 묶음명'을 두고, 세 방향 슬로건(골드+흰색 2단)과 흰 글머리 상자를 원 주위 비대칭 3지점에 배치한다. 방향명은 이후 정책 인트로·브레드크럼과 글자 그대로 일치시킨다."))
bg(s, grad=[(0, B2), (0.55, B300), (1, NAVY7)], kind="circle")
for (cx, cy, rx, ry, cap, cxp, cyp) in ((2.3, 1.0, 2.6, 1.5, "이미지 교체 · 도시 조감", 0.4, 0.3), (1.9, 6.3, 3.2, 1.9, "이미지 교체 · 생산공장", 0.4, 7.15), (11.6, 6.4, 2.6, 1.8, "이미지 교체 · 연설 현장", 11.0, 7.15)):
    glow(s, cx, cy, rx, ry, WHITE, 0.16)
    text(s, cxp, cyp, 2.2, 0.2, P(cap, S("med", 7, "C9D6E4")), check=False)
o = box(s, 4.77, 1.62, 3.8, 3.8, shape="oval"); set_fill(o, WHITE, alpha=0.12)
o = box(s, 5.02, 1.87, 3.3, 3.3, shape="oval", line=WHITE, lw=2); line_alpha(o, 0.55)
box(s, 5.27, 2.12, 2.8, 2.8, fill=WHITE, shape="oval")
text(s, 5.27, 2.55, 2.8, 0.32, P([("다음 10년", S("bold", 12.5, INK)), ("을 여는", S("reg", 12.5, INK))], a="c"))
text(s, 5.27, 2.85, 2.8, 1.0, P("3대", S("black", 60, GOLD2, spc=-2), a="c", ls=1.0), anchor="m")
text(s, 5.27, 3.85, 2.8, 0.55, P("실행 과제", S("black", 27, INK, spc=-1), a="c"))
text(s, 5.75, 0.72, 4.5, 0.75, P([R("생산도시 ", "black", 33, GOLD, -1), R("‘분산’", "black", 37, GOLD, -1)], a="c"), anchor="m")
text(s, 0.75, 2.75, 4.2, 1.75, [P1(R("데이터로 도는", "black", 29, GOLD, -1), a="c", ls=1.05), P1(R("공장 2.0", "black", 40, WHITE, -1.5), a="c", ls=1.05)], anchor="m")
text(s, 8.4, 2.75, 4.3, 1.75, [P1(R("수출 판로 다변화", "black", 29, GOLD, -1), a="c", ls=1.05),
                               P([("連", S("notoserifkr-900", 46, WHITE, ea="notoserifkr-900")), R(" 무역회랑", "black", 40, WHITE, -1.5)], a="c", ls=1.05)], anchor="m")
B6 = [((10.35, 0.5), ["광역 생산도시 6곳 지정", "권역별 주력 공정 재배치", "무탄소 산단 첫 삽"]),
      ((2.0, 5.8), ["측정·예측·제어 공정 통합", "공정 데이터 공동창고", "주력·신산업 공정 고도화"]),
      ((8.05, 5.8), ["회랑별 신규 시장 개척", "투자는 두 방향으로", "멈추지 않는 공급망"])]
for (bx, by), items in B6:
    box(s, bx, by, 2.95, 1.08, fill=WHITE, shape="round", adj=[0.1])
    for j, it in enumerate(items):
        yy = by + 0.14 + j * 0.27
        box(s, bx + 0.17, yy + 0.07, 0.11, 0.11, line=BLUE, lw=1.5, shape="oval")
        text(s, bx + 0.38, yy, 2.5, 0.25, P(it, S("med", 10.5, INK, spc=-0.2)), anchor="m")

# ══════════════ 07 정책방향 1 인트로 ══════════════
def intro_streaks(s, n, ox, oy):
    for k in range(n):
        ex = random.uniform(1.0, 10.5)
        ey = random.uniform(-0.3, 3.2)
        l_ = line(s, ox, oy, ex, ey, WHITE, random.choice([0.5, 0.75, 1.0, 1.5]))
        line_alpha(l_, random.uniform(0.08, 0.3))


s = D.slide(L2, notes(L2, "원본 p-07 미러. 실행과제 인트로는 반드시 인용부호 “ ”로 감싼 슬로건 한 줄 + 반투명 띠 위 부제 한 줄이다. 한반도 실루엣과 빛줄기는 위성사진 슬롯의 톤을 대신하므로 실제 사진으로 교체할 때 함께 지운다. 강조어(따옴표 안 단어)만 골드."))
bg(s, grad=[(0, NAVY8), (0.5, "004A6A"), (1, NAVY9)], angle=120)
korea(s, kproj(2.6, 0.45, 7.4), [(0, B4, 0.5), (0.7, B2, 0.3), (1, NAVY5, 0.3)], line_c=B5, lw=1.25, la=0.6)
intro_streaks(s, 18, 13.8, 7.9)
crumb(s, 1, "생산도시 ‘분산’", dark=True)
title(s, [P(quote_runs([R("생산도시 ", "black", 46, WHITE, -1.2), R("‘분산’", "black", 52, GOLD, -1.2)], 46), a="c", ls=1.0)], 1.0, 2.05, 11.33, 1.3)
band = box(s, 3.4, 3.62, 6.53, 0.62)
set_fill(band, grad=[(0, NAVY9, 0), (0.5, NAVY9, 0.7), (1, NAVY9, 0)], angle=0)
text(s, 3.4, 3.62, 6.53, 0.62, P([("한곳에 몰린 공장을 ", S("med", 20, WHITE)), ("여섯 권역", S("black", 24, GOLD2, spc=-0.5)), ("으로", S("med", 20, WHITE))], a="c"), anchor="m")
text(s, 0.45, 7.12, 4, 0.2, P("이미지 교체 · 한반도 위성 야경", S("med", 7, "9AB2C8")), check=False)

# ══════════════ 08 5행 라벨 리스트 ══════════════
s = D.slide(L3, notes(L3, "원본 p-09 미러. 왼쪽 계단식 2행 슬로건(강조 음절 블루·대형) + 부제, 오른쪽 오른끝으로 사라지는 연청 알약 5행(키워드 굵게 + 설명)이다. 행 수는 5로 고정하고 키워드는 2음절로 맞춘다."))
crumb(s, 1, "생산도시 ‘분산’")
slot(s, 0, 4.7, 6.3, 2.8, [(0, PALE, 0), (0.55, B2, 0.16), (1, NAVY5, 0.42)], "이미지 교체 · 도시 전경")
title(s, [P([R("공장", "black", 52, BLUE, -1.5), R("이", "black", 38, INK, -1)], a="l", ls=1.05),
          P([R("도시", "black", 52, BLUE, -1.5), R("를 키운다", "black", 38, INK, -1)], a="l", ls=1.05, indent=0.5)],
      0.55, 1.2, 5.4, 2.1)
text(s, 0.3, 3.55, 5.5, 0.42, P([("생산도시 지정 시 ", S("med", 17, INK)), ("‘다섯 가지 우대’", S("xbold", 19, INK, spc=-0.4))], a="c"))
text(s, 0.3, 4.0, 5.5, 0.38, P("입지부터 판로까지", S("bold", 16, BLUE), a="c"))
items8 = [("입지", "산단 용지 30년 장기 임대"), ("용수", "공업용수 전용 관로 우선 공급"), ("인력", "지역 기술대학 맞춤 학과 신설"),
          ("자금", "생산도시 전용 펀드 2조 원"), ("판로", "공공구매 우선 심사 대상 지정")]
for i, (k_, d_) in enumerate(items8):
    y = 1.5 + i * 0.86
    pl = box(s, 6.1, y, 7.4, 0.64, shape="round", adj=[0.5])
    set_fill(pl, grad=[(0, PILL), (0.65, PALE, 0.7), (1, PALE, 0)], angle=0)
    box(s, 6.3, y + 0.24, 0.16, 0.16, fill=WHITE, line=STEEL, lw=1, shape="oval")
    text(s, 6.62, y, 1.0, 0.64, P(k_, S("black", 21, HDR, spc=-0.5)), anchor="m")
    text(s, 7.75, y, 5.5, 0.64, P(d_, S("reg", 16, INK, spc=-0.3)), anchor="m")
foot(s, 6.1, 5.95, 7, "주: 펀드 규모는 2027년 계획(가상) · 자료: 산업미래부")

# ══════════════ 09 한반도 지도 6핀 ══════════════
s = D.slide(L3, notes(L3, "원본 p-10 미러. 중앙 한반도 일러스트 지도 + 권역을 가로지르는 호 형태 벨트 + 좌우 흰 콜아웃 6개(썸네일 원 + 연결 노드 + 가는 선)다. 콜아웃 문구만 교체하고, 선의 끝점은 지도 위 권역 핀 좌표에 맞춘다."))
crumb(s, 1, "생산도시 ‘분산’")
title(s, [P([R("한반도에 펼치는 ", "black", 27, INK), R("여섯 생산도시", "black", 37, BLUE, -1.2)], a="c", ls=1.0)], 0.8, 0.72, 11.73, 0.9)
band = box(s, 0, 2.0, 13.333, 5.2); set_fill(band, STEEL2, alpha=0.45)
kp = kproj(5.15, 1.85, 5.45, wide=1.12)
korea(s, kp, [(0, "4EA2EA"), (0.45, BLUE), (1, NAVY8)], line_c=WHITE, lw=1.25, la=0.9)
cx_, cy_ = kp(127.8, 35.35)
outer = [(cx_ + 1.72 * math.cos(math.radians(a)), cy_ - 1.5 * math.sin(math.radians(a))) for a in range(180, -1, -10)]
inner = [(cx_ + 1.4 * math.cos(math.radians(a)), cy_ - 1.18 * math.sin(math.radians(a))) for a in range(0, 181, 10)]
belt = poly(s, outer + inner, fill=MGREEN)
set_fill(belt, grad=[(0, MGREEN, 0.85), (1, B5, 0.85)], angle=0)
text(s, kp(127.75, 34.95)[0] - 1.2, kp(127.75, 34.95)[1] - 0.21, 2.4, 0.42, P("생산 연결축", S("black", 16, WHITE, spc=-0.5), a="c"), anchor="m", rot=-14)
regions = [("수도권", 127.0, 37.45), ("충청", 127.35, 36.55), ("호남", 126.9, 35.15), ("강원", 128.25, 37.65), ("대경", 128.6, 36.05), ("동남", 129.0, 35.35)]
pinc = [MORANGE, MGREEN, MORANGE, MGREEN, MORANGE, MGREEN]
RP = {}
for (nm, lo, la), pc in zip(regions, pinc):
    px, py = kp(lo, la)
    RP[nm] = (px, py)
    box(s, px - 0.09, py - 0.09, 0.18, 0.18, fill=pc, line=WHITE, lw=1.25, shape="oval")
    text(s, px - 0.6, py + 0.1, 1.2, 0.26, P(nm, S("bold", 9.5, WHITE), a="c"))
calls = [("수도권", "수도권", "정밀장비 시험·인증 단지"), ("충청", "충청", "그린수소 소재 생산도시"), ("호남", "호남", "해상풍력 부품 클러스터"),
         ("강원", "강원", "의료기기 생산 회랑"), ("대경", "대경", "경량소재 모빌리티 부품"), ("동남", "동남", "선박 엔진 친환경 전환")]
cg = [[(0, B300), (1, NAVY8)], [(0, B3), (1, NAVY6)], [(0, ORANGE), (1, NAVY6)], [(0, B4), (1, NAVY7)], [(0, STEEL), (1, NAVY5)], [(0, B2), (1, NAVY8)]]
for i, (key, a_, b_) in enumerate(calls):
    left = i < 3
    y = 2.45 + (i % 3) * 1.38
    x = 0.55 if left else 9.6
    box(s, x, y, 3.2, 0.78, fill=WHITE, line=STEEL2, lw=0.75, shape="round", adj=[0.14])
    th = box(s, x + 0.13, y + 0.12, 0.54, 0.54, shape="oval"); set_fill(th, grad=cg[i], angle=90)
    text(s, x + 0.82, y + 0.1, 2.3, 0.6, [P(a_, S("bold", 11, BLUE), ls=1.05), P(b_, S("bold", 11, INK, spc=-0.3), ls=1.05)], anchor="m")
    nx = x + 3.2 if left else x
    box(s, nx - 0.1, y + 0.29, 0.2, 0.2, fill=WHITE, line=BLUE, lw=1.25, shape="oval")
    box(s, nx - 0.04, y + 0.35, 0.08, 0.08, fill=BLUE, shape="oval")
    px, py = RP[key]
    ex = nx + (0.1 if left else -0.1)
    l_ = poly(s, [(ex, y + 0.39), (ex + (0.35 if left else -0.35), y + 0.39), (px, py)], line=MUTED, lw=0.75, closed=False)
    l_.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
foot(s, 0.55, 7.25, 8, "주: 생산도시는 2027~2030년 지정 계획(가상) · 자료: 산업미래부")

# ══════════════ 10 RE100 산단 아이소메트릭 ══════════════
s = D.slide(L3, notes(L3, "원본 p-11 미러. 왼쪽 2단 제목 + 마름모 아이콘 체크리스트 3행, 오른쪽 30도 부감 아이소메트릭 산단(4개 지구 플랫폼 + 흰 라벨)이다. 아이소메트릭은 네이티브 도형이므로 라벨 문구만 바꾸고 블록은 지구 성격에 맞게 복제·삭제한다."))
crumb(s, 1, "생산도시 ‘분산’")
bg(s, grad=[(0, WHITE), (0.5, PALECY), (1, PALE)], angle=0)
title(s, [P1(R("전력부터 설계한", "black", 27, INK), a="l", ls=1.05),
          P([R("무탄소 산단", "black", 42, BLUE, -1.5), R(" 첫 삽", "black", 31, INK)], a="l", ls=1.05)], 0.6, 1.0, 5.6, 1.55)
for i, t_ in enumerate(["전력 직거래 허용", "착공 인허가 일괄 처리", "입주 기업 전기료 단계 할인"]):
    y = 3.05 + i * 0.8
    pl = box(s, 0.6, y, 4.7, 0.6, shape="round", adj=[0.5]); set_fill(pl, grad=[(0, PILL), (1, PALE, 0)], angle=0)
    box(s, 0.76, y + 0.17, 0.26, 0.26, fill=WHITE, line=BLUE, lw=1.25, shape="oval")
    box(s, 0.83, y + 0.24, 0.12, 0.12, fill=BLUE, shape="diamond")
    text(s, 1.17, y, 4.0, 0.6, P(t_, S("bold", 15.5, INK, spc=-0.4)), anchor="m")
OX, OY, SC = 9.35, 2.55, 0.6


def iso(u, v, z):
    return (OX + (u - v) * 0.866 * SC, OY + (u + v) * 0.5 * SC - z * SC)


def prism(u, v, w, d, h, z0=0, top=WHITE, lf=STEEL2, rf=STEEL, ln="FFFFFF"):
    z1 = z0 + h
    poly(s, [iso(u, v + d, z0), iso(u + w, v + d, z0), iso(u + w, v + d, z1), iso(u, v + d, z1)], fill=lf, line=ln, lw=0.25)
    poly(s, [iso(u + w, v, z0), iso(u + w, v + d, z0), iso(u + w, v + d, z1), iso(u + w, v, z1)], fill=rf, line=ln, lw=0.25)
    poly(s, [iso(u, v, z1), iso(u + w, v, z1), iso(u + w, v + d, z1), iso(u, v + d, z1)], fill=top, line=ln, lw=0.25)


PL = {"태양광 발전부지": (0, 0), "생산 공장동": (3.55, 0), "근로자 주거단지": (0, 3.55), "에너지 저장센터": (3.55, 3.55)}
for nm, (u, v) in sorted(PL.items(), key=lambda kv: kv[1][0] + kv[1][1]):
    prism(u, v, 3.2, 3.2, 0.3, top="F4FAFB", lf=STEEL2, rf=STEEL, ln=WHITE)
objs = []
for a in range(4):
    for b in range(3):
        objs.append(("panel", 0.3 + a * 0.7, 0.35 + b * 0.95))
for a in range(3):
    for b in range(3):
        objs.append(("tower", 0.35 + a * 0.95, 3.85 + b * 0.95, 0.9 + ((a * 3 + b) % 4) * 0.45))
objs += [("fact", 3.85, 0.35, 2.5, 0.9, 0.7), ("fact", 3.85, 1.55, 1.2, 1.2, 0.95), ("fact", 5.3, 1.55, 1.1, 1.3, 0.6), ("chim", 6.15, 0.45, 1.7), ("chim", 6.15, 0.85, 1.35)]
objs += [("sub", 3.95 + a * 1.25, 3.95 + b * 1.25) for a in range(2) for b in range(2)]
objs.sort(key=lambda o: o[1] + o[2])
for o in objs:
    if o[0] == "panel":
        u, v = o[1], o[2]
        poly(s, [iso(u, v, 0.32), iso(u + 0.55, v, 0.32), iso(u + 0.55, v + 0.7, 0.55), iso(u, v + 0.7, 0.55)], fill=B2, line=WHITE, lw=0.5)
    elif o[0] == "tower":
        prism(o[1], o[2], 0.55, 0.55, o[3], z0=0.3, top=WHITE, lf="E3EAF2", rf=STEEL2, ln="C9D4E0")
    elif o[0] == "fact":
        prism(o[1], o[2], o[3], o[4], o[5], z0=0.3, top=WHITE, lf="E3EAF2", rf=STEEL, ln="C9D4E0")
    elif o[0] == "chim":
        prism(o[1], o[2], 0.2, 0.2, o[3], z0=0.3, top=WHITE, lf="E3EAF2", rf=STEEL, ln="C9D4E0")
    elif o[0] == "sub":
        prism(o[1], o[2], 0.55, 0.55, 0.35, z0=0.3, top=PALECY, lf=STEEL2, rf=STEEL, ln=WHITE)
grid = [[iso(4.22, 4.22, 0.66), iso(5.47, 4.22, 0.66), iso(5.47, 5.47, 0.66), iso(4.22, 5.47, 0.66), iso(4.22, 4.22, 0.66)],
        [iso(4.22, 4.22, 0.31), iso(4.22, 2.0, 0.31), iso(1.6, 2.0, 0.31)], [iso(4.22, 4.22, 0.31), iso(2.0, 4.22, 0.31), iso(2.0, 5.2, 0.31)],
        [iso(5.47, 4.22, 0.31), iso(5.47, 2.6, 0.31)]]
for g in grid:
    gl = poly(s, g, line=B5, lw=4.5, closed=False); line_alpha(gl, 0.3)
    poly(s, g, line=CYAN2, lw=1.5, closed=False)
for nm, (u, v) in PL.items():
    lx, ly = iso(u + 1.6, v + 1.6, 0.3)
    dy = {"태양광 발전부지": -0.95, "생산 공장동": -1.05, "근로자 주거단지": -1.35, "에너지 저장센터": 0.45}[nm]
    w_ = text_fit_w([P(nm, S("bold", 11.5, INK))]) + 0.3
    box(s, lx - w_ / 2, ly + dy, w_, 0.34, fill=WHITE, line=STEEL2, lw=0.75, shape="round", adj=[0.3], paras=P(nm, S("bold", 11.5, INK, spc=-0.3), a="c"), inset=0.05, inset_tb=0)

# ══════════════ 11 정책방향 2 인트로 ══════════════
s = D.slide(L2, notes(L2, "원본 p-12 미러. 어두운 공장 내부 사진 슬롯(원근 격자 + 중앙 역광)을 깔고 인용부호 슬로건 한 줄, 숫자·영문 토큰(2.0) 하나만 골드로 둔다. 실제 사진으로 교체하면 격자·광원 도형은 삭제한다."))
VPX, VPY = 6.67, 3.95
for k in range(-12, 13):
    l_ = line(s, VPX, VPY, VPX + k * 1.25, 7.6, B3, 0.75); line_alpha(l_, 0.3)
    l_ = line(s, VPX, VPY, VPX + k * 1.25, -0.1, B3, 0.5); line_alpha(l_, 0.08)
for k in range(1, 8):
    yy = VPY + (7.5 - VPY) * (k / 7) ** 1.6
    l_ = line(s, 0, yy, 13.333, yy, B3, 0.5); line_alpha(l_, 0.22)
glow(s, VPX, VPY, 3.8, 2.6, B3, 0.5)
glow(s, VPX, VPY, 1.2, 1.6, CYAN, 0.25)
crumb(s, 2, "데이터로 도는 공장 2.0", dark=True)
title(s, [P(quote_runs([R("데이터로 도는 공장 ", "black", 46, WHITE, -1.2), R("2.0", "black", 52, GOLD, -1)], 46), a="c", ls=1.0)], 1.0, 1.95, 11.33, 1.3)
text(s, 0.45, 7.12, 4, 0.2, P("이미지 교체 · 스마트공장 내부(역광 인물)", S("med", 7, "9AB2C8")), check=False)

# ══════════════ 12 호 다이어그램 · 글로우 ══════════════
s = D.slide(L4, notes(L4, "원본 p-13 미러(시그니처). 밝아지는 블루 바탕 위 반원 호 + 시안 노드 3개(좌·정상·우), 호 안쪽 중앙에 옐로그린 글로우 핵심어를 둔다. 노드는 3개 고정, 핵심어는 6자 이내로 쓴다."))
crumb(s, 2, "데이터로 도는 공장 2.0", dark=True)
bg(s, grad=[(0, NAVY6), (0.55, B300), (1, B2)], angle=90)
for rx, ry, a_ in ((7.6, 6.2, 0.035), (5.8, 4.9, 0.045), (4.2, 3.7, 0.06)):
    dome = poly(s, [(6.67 + rx * math.cos(math.radians(t)), 7.7 - ry * math.sin(math.radians(t))) for t in range(0, 181, 6)], fill=WHITE)
    set_fill(dome, WHITE, alpha=a_)
glow(s, 6.67, 7.4, 4.5, 2.4, B3, 0.55)
title(s, [P([R("기계와 데이터가 함께 짓는 공정", "black", 34, WHITE)], a="c", ls=1.0)], 0.8, 0.72, 11.73, 0.8)
text(s, 0.8, 1.52, 11.73, 0.4, P([("생산라인의 ", S("reg", 15, WHITE)), ("측정·예측·제어", S("bold", 15, WHITE)), ("를 ", S("reg", 15, WHITE)), ("하나의 흐름", S("bold", 15, WHITE)), ("으로 묶는다", S("reg", 15, WHITE))], a="c"))
CX, CY, RX, RY = 6.67, 5.95, 3.15, 2.2
arc = [(CX + RX * math.cos(math.radians(t)), CY - RY * math.sin(math.radians(t))) for t in range(180, -1, -3)]
g_ = poly(s, arc, line=CYAN, lw=6, closed=False); line_alpha(g_, 0.18)
a_ = poly(s, arc, line=CYAN, lw=1.25, closed=False); a_.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
glow(s, CX, 5.15, 2.6, 0.95, YG, 0.3)
glow(s, CX, 5.15, 3.4, 1.4, CYAN, 0.12)
text(s, 3.6, 4.6, 6.13, 1.0, P("공장 2.0", S("black", 56, YG, spc=-2), a="c", ls=1.0), anchor="m")
text(s, 3.6, 5.55, 6.13, 0.36, P("(공정 데이터 표준)", S("semi", 14, WHITE), a="c"))
for t, lab, dx, dy, al in ((165, "측정", -1.25, -0.62, "r"), (90, "예측", -0.6, -0.72, "c"), (15, "제어", 0.05, -0.62, "l")):
    nx, ny = CX + RX * math.cos(math.radians(t)), CY - RY * math.sin(math.radians(t))
    glow(s, nx, ny, 0.32, 0.32, CYAN, 0.55)
    o = box(s, nx - 0.16, ny - 0.16, 0.32, 0.32, line=WHITE, lw=1, shape="oval"); line_alpha(o, 0.5)
    box(s, nx - 0.07, ny - 0.07, 0.14, 0.14, fill=CYAN, shape="oval")
    text(s, nx + dx, ny + dy, 1.2, 0.42, P(lab, S("bold", 16, WHITE), a=al), anchor="m")

# ══════════════ 13 3-카드 + 하단 요약 ══════════════
s = D.slide(L3, notes(L3, "원본 p-14 미러. 네이비 헤더 카드 3열(흰 문장 상자 2개 + 하단 사진 슬롯) → 위로 향한 연청 셰브론 → 굵은 요약 문장 한 줄이다. 요약 문장의 핵심 명사구만 블루로 칠하고, 숫자는 카드와 요약 사이에서 같은 값을 쓴다."))
crumb(s, 2, "데이터로 도는 공장 2.0")
title(s, [P([R("공정 데이터가 ", "black", 30, INK), R("생산성을 끌어올린다", "black", 37, BLUE, -1.2)], a="c", ls=1.0)], 0.8, 0.72, 11.73, 0.85)
cards = [("측정 장비 보급", [[("중소 공장 센서·계측기 ", 0), ("3,000곳", 1), (" 보급", 0)], [("설비 가동 데이터를 ", 0), ("실시간 수집", 1), ("하는 체계 마련", 0)]]),
         ("자율 생산라인", [[("자율 생산라인 ", 0), ("시범 공장 40곳", 1)], [("용접·도장·검사 공정부터 ", 0), ("단계 적용", 1)]]),
         ("공유 플랫폼 운영", [[("업종별 공정 데이터 ", 0), ("표준 12종", 1), (" 제정", 0)], [("기업 간 데이터 거래 ", 0), ("수수료 3년 면제", 1)]])]
cgr = [[(0, B3), (0.5, NAVY5), (1, NAVY8)], [(0, STEEL), (0.5, B300), (1, NAVY8)], [(0, B4), (0.5, NAVY6), (1, NAVY9)]]
for i, (hd, bxs) in enumerate(cards):
    x = 0.52 + i * 4.2
    box(s, x, 2.0, 3.89, 4.0, fill=HDR, shape="round", adj=[0.04])
    text(s, x, 2.02, 3.89, 0.58, P(hd, S("bold", 15, WHITE, spc=-0.4), a="c"), anchor="m")
    for j, (yy, hh) in enumerate(((2.66, 0.58), (3.32, 0.8))):
        box(s, x + 0.13, yy, 3.63, hh, fill=WHITE, line=BORDER, lw=0.5, shape="round", adj=[0.08])
        text(s, x + 0.2, yy, 3.49, hh, P([(t_, S("bold" if b else "reg", 10.5, INK, spc=-0.2)) for t_, b in bxs[j]], a="c", ls=1.1), anchor="m")
    slot(s, x + 0.13, 4.24, 3.63, 1.63, cgr[i], "이미지 교체")
chev = poly(s, [(5.47, 6.42), (6.67, 6.1), (7.87, 6.42)], fill=B3)
set_fill(chev, grad=[(0, B3, 0.5), (1, B3, 0.08)], angle=90)
text(s, 0.5, 6.45, 12.33, 0.45, P([("부품사·완성품사 860곳", S("bold", 15, INK, spc=-0.3)), ("이 함께 쓰는 ", S("reg", 15, INK)), ("「공정데이터 공동창고」", S("black", 15.5, BLUE)),
                                   ("로 2030년 ", S("reg", 15, INK)), ("생산성 25% 향상", S("bold", 15, BLUE, spc=-0.3))], a="c"), anchor="m")
foot(s, 0.52, 7.08, 9, "주: 목표는 2027년 업무계획(가상), 참여 기업 수는 2026년 12월 기준 · 자료: 산업미래부")

# ══════════════ 14 첨단산업 7카드 ══════════════
s = D.slide(L3, notes(L3, "원본 p-15 미러. 산업 카드 7장을 4+3 엇갈림으로 두고(2행은 반 칸 오른쪽), 각 카드는 네이비 헤더 칩 + 오른쪽 위로 걸친 작은 사진 슬롯 + 글머리 2~3줄이다. 하단은 아래 셰브론 + 굵은 요약 한 줄."))
crumb(s, 2, "데이터로 도는 공장 2.0")
title(s, [P([R("주력산업은 ", "black", 29, INK), R("더 깊게", "black", 34, BLUE, -1.2), R(", ", "black", 34, INK), R("신산업은 ", "black", 29, INK), R("더 빠르게", "black", 34, BLUE, -1.2)], a="c", ls=1.0)], 0.6, 0.72, 12.13, 0.85)
ind = [("정밀화학", ["고순도 공정가스 국내 생산", "폐촉매 재활용 실증 3곳", "화학 안전 인력 900명 양성"]), ("디스플레이", ["마이크로 LED 양산 공정 개발", "장비 부품 공동구매 지원"]),
       ("항공부품", ["엔진 정비부품 인증 획득 지원", "복합소재 가공 라인 구축"]), ("의료기기", ["영상진단 장비 핵심부품 개발", "병원 연계 실사용 평가"]),
       ("수소", ["수전해 스택 대량생산 기술", "충전소 부품 표준화"]), ("기능성 섬유", ["방호복·산업용 원단 고도화", "재생섬유 원료 확보"]), ("산업기계", ["자율 공작기계 시범 보급", "중고 설비 데이터 이력제"])]
for i, (nm, bl) in enumerate(ind):
    r_ = 0 if i < 4 else 1
    x = 0.42 + (i if r_ == 0 else i - 4) * 3.17 + (1.585 if r_ else 0)
    y = 1.95 + r_ * 1.98
    box(s, x, y + 0.36, 3.0, 1.42, fill=WHITE, line=STEEL2, lw=0.75)
    box(s, x, y, 3.0, 0.38, fill=HDR)
    text(s, x + 0.14, y, 1.7, 0.38, P(nm, S("bold", 13.5, WHITE)), anchor="m")
    th = slot(s, x + 2.0, y - 0.22, 0.9, 0.55, [(0, B2), (1, NAVY8)])
    text(s, x + 2.0, y - 0.22, 0.9, 0.55, P("이미지", S("med", 7, "D5DEE8"), a="c"), anchor="m", check=False)
    text(s, x + 0.14, y + 0.48, 2.78, 1.25, [P("· " + b, S("reg", 10, INK, spc=-0.2), ls=1.1, sa=2) for b in bl])
chev = poly(s, [(5.67, 5.95), (7.67, 5.95), (6.67, 6.25)], fill=B3)
set_fill(chev, grad=[(0, B3, 0.08), (1, B3, 0.5)], angle=90)
text(s, 0.5, 6.32, 12.33, 0.52, P([("일곱 업종", S("black", 20, BLUE)), (" 모두 2027년 ", S("med", 20, INK)), ("상반기", S("black", 20, BLUE)), ("에 ", S("med", 20, INK)), ("착공", S("black", 20, BLUE))], a="c"), anchor="m")
foot(s, 0.42, 7.08, 9, "주: 인력·사업 규모는 2027~2030년 계획(가상) · 자료: 산업미래부")

# ══════════════ 15 정책방향 3 인트로 ══════════════
s = D.slide(L2, notes(L2, "원본 p-17 미러. 바다 사진 슬롯(반투명 대형 화살표 3개 + V자 항적) 위 3행 슬로건, 가운데 행만 인용부호·골드·한자 강조다. 인용부호는 가운데 행 양 끝에서 멀리 떨어뜨린다."))
bg(s, grad=[(0, NAVY7), (0.45, LINK), (1, B2)], angle=90)
up = poly(s, [(6.67, 0.75), (8.55, 2.55), (7.6, 2.55), (7.6, 7.6), (5.74, 7.6), (5.74, 2.55), (4.79, 2.55)], fill=WHITE)
set_fill(up, grad=[(0, WHITE, 0.2), (1, WHITE, 0.02)], angle=90)
for sgn in (1, -1):
    tip = 6.67 + sgn * 5.9
    pts_ = [(6.67 + sgn * 1.2, 3.15), (tip - sgn * 1.3, 3.15), (tip - sgn * 1.3, 2.55), (tip, 3.55), (tip - sgn * 1.3, 4.55), (tip - sgn * 1.3, 3.95), (6.67 + sgn * 1.2, 3.95)]
    ar = poly(s, pts_, fill=WHITE)
    set_fill(ar, grad=[(0, WHITE, 0.03), (1, WHITE, 0.16)], angle=0 if sgn > 0 else 180)
wk = poly(s, [(6.67, 4.75), (8.3, 7.6), (5.04, 7.6)], fill=WHITE); set_fill(wk, grad=[(0, WHITE, 0.3), (1, WHITE, 0.06)], angle=90)
for sgn in (1, -1):
    l_ = line(s, 6.67, 4.75, 6.67 + sgn * 1.63, 7.6, WHITE, 1.5); line_alpha(l_, 0.5)
crumb(s, 3, "수출 판로 다변화 連무역회랑", dark=True)
text(s, 3.0, 2.4, 1.2, 1.35, P("“", S("black", 66, WHITE)), anchor="m")
text(s, 9.13, 2.4, 1.2, 1.35, P("”", S("black", 66, WHITE), a="r"), anchor="m")
title(s, [P1(R("대륙을 잇는", "black", 36, WHITE), a="c", ls=1.05),
          P([("連", S("notoserifkr-900", 54, GOLD, ea="notoserifkr-900")), R(" 무역회랑", "black", 46, GOLD, -1.2)], a="c", ls=1.05),
          P1(R("수출 판로 다변화", "black", 36, WHITE, -1), a="c", ls=1.05)], 2.5, 1.45, 8.33, 3.05)
text(s, 0.45, 7.12, 4, 0.2, P("이미지 교체 · 컨테이너선 부감(V자 항적)", S("med", 7, "C9D6E4")), check=False)

# ══════════════ 16 세계지도 6핀 ══════════════
s = D.slide(L3, notes(L3, "원본 p-18 미러. 연청 세계지도 일러스트 + 컬러 핀 + 컬러 헤더 칩 콜아웃(블루·그린·오렌지 3색, 권역 성격별) + 같은 색 연결선이다. 핀은 6개 기준이며 콜아웃은 바다 쪽에 둔다. 제목의 개척국 수는 2장 성과 표와 같은 값을 쓴다."))
crumb(s, 3, "수출 판로 다변화 連무역회랑")
bg(s, grad=[(0, WHITE), (1, GRAY)], angle=90)
title(s, [P([R("여섯 갈래 회랑으로 ", "black", 28, INK), R("48개국 판로 개척", "black", 34, BLUE, -1.2)], a="c", ls=1.0)], 0.8, 0.72, 11.73, 0.85)
K_ = 0.03457
mp = lambda lon, lat: (0.6 + (lon + 170) * K_, 2.15 + (80 - lat) * K_)
WORLD = [
    [(-166, 66), (-160, 71), (-140, 70), (-125, 71), (-100, 73), (-85, 70), (-80, 64), (-70, 60), (-62, 55), (-56, 51), (-64, 46), (-70, 42), (-75, 38), (-81, 31), (-80, 26),
     (-82, 29), (-89, 30), (-97, 27), (-97, 21), (-92, 18), (-88, 21), (-87, 16), (-83, 11), (-78, 8), (-81, 7), (-86, 11), (-92, 14), (-105, 20), (-110, 23), (-112, 30),
     (-117, 33), (-124, 40), (-124, 48), (-132, 55), (-140, 60), (-152, 59), (-160, 56), (-158, 60), (-166, 62)],
    [(-55, 60), (-45, 60), (-20, 70), (-18, 77), (-30, 83), (-60, 82), (-72, 78), (-58, 70)],
    [(-78, 8), (-72, 12), (-62, 11), (-52, 5), (-44, -2), (-35, -6), (-38, -13), (-41, -22), (-48, -26), (-53, -34), (-58, -38), (-65, -41), (-66, -48), (-69, -52), (-74, -52),
     (-73, -42), (-71, -30), (-70, -18), (-76, -14), (-81, -6), (-80, 0), (-77, 4)],
    [(-9, 37), (-9, 43), (-1, 46), (-4, 48), (2, 51), (8, 54), (10, 58), (5, 62), (14, 67), (25, 71), (40, 68), (55, 70), (70, 73), (90, 76), (110, 77), (140, 72), (160, 70),
     (180, 66), (178, 62), (163, 60), (160, 54), (156, 51), (141, 53), (140, 48), (132, 43), (129, 40), (129, 35.5), (126.5, 34.5), (125, 39), (121, 40), (122, 37), (119, 35),
     (121, 31), (118, 24), (110, 21), (108, 16), (109, 12), (105, 9), (103, 10), (100, 13), (99, 8), (103, 1.5), (100, 3), (98, 8), (97, 17), (94, 16), (92, 22), (88, 22),
     (86, 20), (80, 15), (78, 8), (76, 10), (73, 18), (72, 22), (67, 25), (61, 25), (57, 26), (56, 24), (59, 22), (55, 17), (44, 12), (43, 15), (39, 22), (35, 28),
     (34, 31), (36, 36), (28, 37), (27, 40), (23, 38), (18, 40), (12, 44), (3, 43), (0, 39), (-2, 37)],
    [(-17, 21), (-16, 12), (-12, 8), (-8, 4), (0, 5), (8, 4), (9, 1), (13, -6), (12, -17), (15, -27), (18, -34), (26, -34), (32, -29), (35, -24), (40, -16), (40, -10), (39, -5),
     (43, 0), (51, 11), (43, 12), (38, 18), (33, 28), (32, 31), (20, 32), (11, 33), (10, 37), (0, 36), (-6, 36), (-10, 30), (-16, 24)],
    [(-5, 50), (1, 51), (0, 54), (-2, 57), (-5, 58), (-6, 56), (-3, 54), (-4, 52)],
    [(130, 31), (132, 34), (136, 34), (140, 35), (141, 38), (142, 41), (140, 40), (139, 38), (137, 37), (133, 35), (130, 34)], [(140, 42), (145, 43), (144, 45), (141, 45)],
    [(114, -22), (122, -18), (130, -12), (137, -12), (142, -11), (146, -19), (153, -26), (151, -34), (146, -39), (138, -35), (131, -31), (115, -34), (114, -28)],
    [(95, 5), (106, -6), (104, -6), (98, 0)], [(109, 1), (117, 7), (119, 1), (116, -4), (110, -3)], [(131, -1), (141, -3), (150, -10), (141, -9), (134, -4)],
    [(44, -25), (47, -25), (50, -15), (49, -12), (44, -17)], [(120, 18), (122, 18), (126, 7), (122, 7)]]
for pg in WORLD:
    poly(s, [mp(*p) for p in pg], fill=PILL, line=WHITE, lw=0.75)


def wpin(x, y, col):
    poly(s, [(x - 0.075, y - 0.2), (x + 0.075, y - 0.2), (x, y)], fill=col)
    box(s, x - 0.11, y - 0.4, 0.22, 0.22, fill=col, shape="oval")
    box(s, x - 0.04, y - 0.33, 0.08, 0.08, fill=WHITE, shape="oval")


def wcall(x, y, w, head, lines, col):
    box(s, x, y, w, 0.27, fill=col, paras=P(head, S("bold", 10, WHITE), a="c"), inset=0.04, inset_tb=0)
    box(s, x, y + 0.27, w, 0.21 * len(lines) + 0.06, fill=WHITE, line=STEEL2, lw=0.5)
    for i, l in enumerate(lines):
        text(s, x + 0.05, y + 0.3 + i * 0.21, w - 0.1, 0.21, P(l, S("reg", 8.5, INK, spc=-0.2), a="c"), anchor="m")
        if i < len(lines) - 1:
            line(s, x + 0.15, y + 0.3 + (i + 1) * 0.21, x + w - 0.15, y + 0.3 + (i + 1) * 0.21, BORDER, 0.5)


W6 = [("미국", -98, 39, MBLUE, (2.1, 1.95), ["정밀장비 공동 인증", "현지 정비 거점 3곳"]),
      ("EU", 10, 50, MGREEN, (5.85, 1.95), ["탄소 신고 대행 창구", "재생섬유 공동 조달"]),
      ("중국", 112, 33, MBLUE, (9.35, 1.95), ["소재 장기 구매 계약", "전자상거래 수출 지원"]),
      ("아세안", 104, 14, MGREEN, (11.2, 4.04), ["산업기계 할부 수출", "현지 기술학교 연계"]),
      ("중동", 47, 25, MORANGE, (7.35, 5.6), ["수전해 설비 수출", "담수 플랜트 부품 공급"]),
      ("중남미", -58, -12, MORANGE, (1.55, 5.75), ["리튬 장기 도입 계약", "농기계 현지 조립"])]
for nm, lo, la, col, (bx, by), lines in W6:
    px, py = mp(lo, la)
    if nm in ("미국", "EU", "중국"):
        path = [(px, by + 0.75), (px, py - 0.4)]
    elif nm == "아세안":
        path = [(px + 0.11, py - 0.29), (bx, py - 0.29)]
    elif nm == "중동":
        path = [(px, py), (px, by)]
    else:
        path = [(px, py), (px, by + 0.37), (bx + 2.0, by + 0.37)]
    poly(s, path, line=col, lw=1.25, closed=False)
for nm, lo, la, col, (bx, by), lines in W6:
    px, py = mp(lo, la)
    wpin(px, py, col)
    wcall(bx, by, 2.0 if nm != "아세안" else 1.85, nm, lines, col)
foot(s, 0.6, 7.12, 9, "주: 신규 개척국 수는 2026년 첫 수출 신고 기준(가상) · 자료: 산업미래부")

# ══════════════ 17 전략적 양방향 투자(네이티브 표) ══════════════
s = D.slide(L3, notes(L3, "원본 p-19 미러. 왼쪽 연청 패널 안 네이티브 표(굵은 라벨 + 블루 세로 바 / 흰 셀 2행씩 2그룹), 오른쪽 블루톤 사진 슬롯이다. 표 셀 텍스트만 교체하고, 그룹을 늘릴 때는 행 2개 단위로 복제한다."))
crumb(s, 3, "수출 판로 다변화 連무역회랑")
slot(s, 6.0, 1.0, 7.333, 6.5, [(0, PALE, 0), (0.35, B2, 0.25), (1, NAVY5, 0.65)], "이미지 교체 · 체스 말 클로즈업(블루 톤)", angle=0)
glow(s, 10.4, 4.6, 2.6, 2.2, WHITE, 0.35)
title(s, [P1(R("투자는 두 방향으로", "black", 42, BLUE, -1.5), a="l", ls=1.0)], 0.5, 1.25, 6.0, 1.0)
box(s, 0.45, 2.7, 6.0, 3.3, fill=PANEL, shape="round", adj=[0.04])
tb = Table(s, 0.65, 2.92, [2.3, 3.35], [0.62, 0.62, 0.24, 0.62, 0.62])
tb.tbl.cell(0, 0).merge(tb.tbl.cell(1, 0))
tb.tbl.cell(3, 0).merge(tb.tbl.cell(4, 0))
lab = [P("해외 생산기지", S("bold", 16, INK, spc=-0.4), ls=1.05), P("국내 재투자", S("bold", 16, INK, spc=-0.4), ls=1.05)]
tb.cell(0, 0, lab, ml=0.28, check=False); _check_fit(lab, 2.3, 1.24, 0.17, 0, "lab1")
tb.cell(3, 0, [P("해외 자본 유치", S("bold", 16, INK, spc=-0.4))], ml=0.28, check=False)
for r_, t_ in ((0, "해외 이익 국내 송금 세액 공제"), (1, "핵심 공정 국내 복귀 보조금"), (3, "외국 기업 연구소 입지 우대"), (4, "외국인 투자 62억 달러 유치")):
    tb.cell(r_, 1, P(t_, S("med", 13, INK, spc=-0.3), a="c"))
    tb.fill(r_, 1, WHITE)
tb.border(0, 1, "B", PANEL, 4); tb.border(1, 1, "T", PANEL, 4)
tb.border(3, 1, "B", PANEL, 4); tb.border(4, 1, "T", PANEL, 4)
tb.finalize()
for yy in (2.92, 4.4):
    box(s, 0.65, yy + 0.12, 0.07, 1.0, fill=BLUE)
foot(s, 0.45, 6.15, 6, "주: 유치 목표는 2027년 신고 기준(가상) · 자료: 산업미래부")

# ══════════════ 18 공급망 방파제 3열 ══════════════
s = D.slide(L4, notes(L4, "원본 p-20 미러(시그니처). 상단 파도 사진 슬롯의 흰 포말 띠 위에 대형 네이비 제목, 아래 블루 헤더 칩 3개 + 검은 반투명 카드 3열(시안 소제목 + 흰 본문, 3항목씩)이다. 열·항목 수는 3×3을 유지한다."))
crumb(s, 3, "수출 판로 다변화 連무역회랑", dark=True)
bg(s, grad=[(0, LINK), (0.2, SKY), (0.33, "F4F8FC"), (0.45, STEEL), (0.62, DUSK), (1, NAVY9)], angle=90)
for k, (base, amp, a_, ph) in enumerate(((1.05, 0.28, 0.35, 0.0), (1.55, 0.22, 0.5, 1.3), (2.05, 0.18, 0.6, 2.4))):
    top = [(x / 60 * 13.333, base + amp * math.sin(x / 60 * 13.333 * 1.1 + ph) - (0.5 * math.exp(-((x / 60 * 13.333 - 1.2) ** 2) / 2) + 0.45 * math.exp(-((x / 60 * 13.333 - 12.2) ** 2) / 2)) * (1 - k * 0.3)) for x in range(61)]
    wv = poly(s, top + [(13.333, 3.0), (0, 3.0)], fill=WHITE)
    set_fill(wv, grad=[(0, WHITE, a_), (1, WHITE, 0)], angle=90)
text(s, 0.45, 7.12, 4, 0.2, P("이미지 교체 · 파도와 해안 구조물", S("med", 7, "9AB2C8")), check=False)
title(s, [P1(R("멈추지 않는 공급망", "black", 50, INK, -2), a="c", ls=1.0)], 0.8, 1.55, 11.73, 0.95)
BW = [("비축과 대체", [("희소금속 6개월분 비축", "국가 비축창고 2곳 증설,\n위기 때 기업에 우선 대여"), ("대체 소재 개발", "의존도 높은 소재 20종\n대체 공정 연구"), ("수입처 분산 보험", "새 수입처 전환 비용의\n절반 보전")]),
      ("기술 지킴", [("핵심 인력 이직 관리", "퇴직 기술자 자문 계약\n지원 프로그램"), ("설계도면 보안 점검", "중소 협력사 무료 보안 진단\n연 500곳"), ("해외 인수 사전 심사", "핵심기술 보유 기업 지분\n매각 신고 대상 확대")]),
      ("공정 경쟁", [("저가 수입 감시반", "품목별 수입 가격 이상\n신호 주간 점검"), ("원산지 세탁 단속", "제3국 경유 위장 수입\n세관 공동 조사"), ("피해 기업 신속 상담", "접수 후 30일 안에\n구제 절차 안내")])]
for i, (hd, its) in enumerate(BW):
    x = 0.56 + i * 4.18
    cd_ = box(s, x, 3.18, 3.84, 3.7, shape="round", adj=[0.03]); set_fill(cd_, NIGHT, alpha=0.9)
    box(s, x + 0.37, 2.84, 3.1, 0.42, fill=NAVY5, paras=P(hd, S("bold", 17, WHITE, spc=-0.4), a="c"), inset=0.05, inset_tb=0)
    for j, (h_, b_) in enumerate(its):
        y = 3.42 + j * 1.13
        if j:
            line(s, x + 0.3, y - 0.1, x + 3.54, y - 0.1, DUSK, 0.75)
        text(s, x + 0.15, y, 3.54, 0.32, P(h_, S("bold", 13.5, CYAN2, spc=-0.3), a="c"))
        text(s, x + 0.15, y + 0.33, 3.54, 0.58, P(b_, S("reg", 10.5, WHITE, spc=-0.2), a="c", ls=1.1))

# ══════════════ 19 종결 · 조직문화 ══════════════
s = D.slide(L4, notes(L4, "원본 p-21 미러. 강당 단체사진 슬롯 위 네이비 오버레이, 중앙 3행 약속문(2·3행이 더 큼, 기관명 없이 행동·기한으로 말한다), 좌우에 골드 라벨 + 가는 룰 + 흰 글머리 2줄씩이다. 좌우 라벨은 2~5자 명사구로 대구를 맞춘다."))
rm_ph(s, 1)
bg(s, grad=[(0, NAVY8), (1, NAVY9)], angle=90)
slot(s, 0, 3.75, 13.333, 3.75, [(0, NAVY9, 0), (0.4, NAVY5, 0.5), (1, INK, 0.95)], "이미지 교체 · 행사장 단체 사진")
title(s, [P1(R("일주일에 하루는", "black", 30, WHITE, -1), a="c", ls=1.15),
          P1(R("공장 바닥에서 일하고,", "black", 40, WHITE, -1.5), a="c", ls=1.1),
          P1(R("답은 사흘 안에 드린다", "black", 40, WHITE, -1.5), a="c", ls=1.1)], 3.4, 0.6, 6.53, 2.75)
for left, lab, its in ((True, "일하는 방식", ["결재 단계 절반으로 축소", "주 1회 공장 현장 근무"]), (False, "현장 지원", ["기업 민원 72시간 안에 회신", "산하기관 성과 분기별 공개"])):
    x = 0.6 if left else 9.73
    text(s, x, 2.0, 3.0, 0.48, P(lab, S("black", 22, GOLD2, spc=-0.6), a="l" if left else "r"), anchor="b")
    l_ = line(s, 0.6 if left else 9.43, 2.58, 3.9 if left else 12.73, 2.58, WHITE, 0.75); line_alpha(l_, 0.5)
    text(s, 0.6 if left else 9.43, 2.72, 3.3, 0.7, [P("• " + t_, S("med", 12, WHITE, spc=-0.2), ls=1.15, a="l" if left else "r") for t_ in its])

# ══════════════ 20 종결 · 명언 ══════════════
s = D.slide(L1, notes(L1, "원본 p-22 미러. 새벽 하늘·수평선·섬 실루엣 사진 슬롯 위 2행 명언(2행 들여쓰기, 핵심 명사만 웜 골드), 우하단 워드마크로 끝낸다. 워드마크는 표지와 이 장에만 나온다."))
rm_ph(s, 1)
bg(s, grad=[(0, LINK), (0.32, "3C8CD8"), (0.6, PALE), (0.655, SKY), (0.75, B2), (1, NAVY7)], angle=90)
glow(s, 8.8, 4.75, 2.4, 0.7, WHITE, 0.7)
for (x0, x1, h, a_) in ((7.4, 9.2, 0.22, 0.4), (9.6, 11.8, 0.42, 0.7), (11.3, 13.4, 0.62, 0.85), (5.9, 6.8, 0.12, 0.3)):
    pts_ = [(x0, 4.9)] + [(x0 + (x1 - x0) * t / 10, 4.9 - h * math.sin(math.pi * t / 10) ** 0.8 * (1 + 0.15 * math.sin(t * 2.1))) for t in range(1, 10)] + [(x1, 4.9)]
    isl = poly(s, pts_, fill=NAVY9); set_fill(isl, NAVY9, alpha=a_)
rock = poly(s, [(0, 2.6), (0.55, 2.7), (1.1, 3.25), (1.75, 3.6), (2.5, 4.3), (3.15, 4.75), (3.7, 5.5), (4.1, 6.4), (4.35, 7.5), (0, 7.5)], fill=NAVY9)
set_fill(rock, grad=[(0, NAVY9, 0.85), (1, NAVY9, 1)], angle=90)
text(s, 0.35, 7.12, 3.6, 0.2, P("이미지 교체 · 상징 동상 실루엣 + 새벽 바다", S("med", 7, "9AB2C8")), check=False)
title(s, [P([R("오늘 조인 ", "black", 40, WHITE, -1.2), R("볼트 하나", "black", 46, GOLD2, -1.2), R("가", "black", 40, WHITE, -1.2)], a="l", ls=1.15),
          P([R("내일의 ", "black", 40, WHITE, -1.2), R("공장", "black", 46, GOLD2, -1.2), R("을 받친다", "black", 40, WHITE, -1.2)], a="l", ls=1.15, indent=0.7)],
      4.55, 1.85, 8.3, 2.1)

for sl in D.prs.slides:                 # 플레이스홀더(제목·브레드크럼)를 맨 앞으로 — 배경 도형에 가리지 않게
    for ph in list(sl.placeholders):
        el = ph._element; tr = el.getparent(); tr.remove(el); tr.append(el)
D.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.pptx"))
names = ["cover", "achievements-row", "quote-photo", "diagnosis-split", "slogan-light", "policy-directions", "direction-intro-1", "label-list",
         "korea-map-pins", "isometric-zones", "direction-intro-2", "arc-diagram-glow", "three-card-strip", "industry-grid", "direction-intro-3",
         "world-map-pins", "investment-table", "breakwater-3col", "closing-assembly", "closing-quote"]
here = os.path.dirname(os.path.abspath(__file__))
json.dump(names, open(os.path.join(here, "_names.json"), "w"))
json.dump([1, 6, 9, 12, 16, 18], open(os.path.join(here, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(D.prs.slides)} warn={len(WARN)}")
