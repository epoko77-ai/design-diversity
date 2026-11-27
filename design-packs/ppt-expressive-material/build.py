# -*- coding: utf-8 -*-
"""ppt-expressive-material — renewal v5 네이티브 템플릿 (20장).
장르: 가상 모바일 플랫폼 회사(하늬소프트)의 디자인 시스템 '몽글 2.0' 런칭 발표.
시그니처 모티프: 몽글 쿠키(꼭짓점 n개 스캘럽 원) — 장이 넘어갈 때마다 4→6→9→12 꼭짓점으로 모핑.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 유지 + 같은 계열 톤 단계) ─────────────────────
BG, SUR, INK, BOR = "FEF7FF", "F3EDF7", "1D1B20", "CAC4D0"       # 원본 bg·surface·text·border
PR, T, G, R = "6750A4", "7D5260", "386A20", "B3261E"              # 원본 accent 4색
WHT = "FFFFFF"
STEPS = [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 95, 99, 100]
TONES = {
    "p": ["000000", "21005D", "381E72", "4F378B", "6750A4", "7F67BE", "9A82DB", "B69DF8", "D0BCFF", "EADDFF", "F6EDFF", "FFFBFE", "FFFFFF"],
    "t": ["000000", "31111D", "492532", "633B48", "7D5260", "986977", "B58392", "D29DAC", "EFB8C8", "FFD8E4", "FFECF1", "FFFBFA", "FFFFFF"],
    "g": ["000000", "042100", "0C3900", "205107", "386A20", "518535", "6A9F4C", "83BB63", "9CD67D", "B7F397", "DDFBC5", "F7FFEE", "FFFFFF"],
    "r": ["000000", "410E0B", "601410", "8C1D18", "B3261E", "DC362E", "E46962", "EC928E", "F2B8B5", "F9DEDC", "FCEEEE", "FFFBF9", "FFFFFF"],
    "n": ["000000", "1D1A22", "322F37", "49454F", "605D66", "79747E", "938F99", "AEA9B4", "CAC4D0", "E7E0EC", "F5EEFA", "FFFBFE", "FFFFFF"],
}


def tone(f, t):
    return TONES[f][STEPS.index(t)]


PC, PD, P80, P30, P60, P95 = tone("p", 90), tone("p", 10), tone("p", 80), tone("p", 30), tone("p", 60), tone("p", 95)
TC, TD, T80, T30, T60 = tone("t", 90), tone("t", 10), tone("t", 80), tone("t", 30), tone("t", 60)
GC, GD, G80, G30, G60 = tone("g", 90), tone("g", 10), tone("g", 80), tone("g", 30), tone("g", 60)
EC, E80, E30, E95 = tone("r", 90), tone("r", 80), tone("r", 30), tone("r", 95)
NV, OUT, N70, N60, N20 = tone("n", 30), tone("n", 50), tone("n", 70), tone("n", 60), tone("n", 20)
SUR2 = "ECE6F0"

THEME = {
    "name": "Expressive Material",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": NV, "lt2": SUR, "accent1": PR, "accent2": T,
               "accent3": G, "accent4": R, "accent5": PC, "accent6": BOR, "hlink": PR, "folHlink": T},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 그리드: 12열, 좌우 0.8in, 거터 0.2in ─────────────────────────────
ML, CW = 0.8, 11.733
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12

# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("bold", 28, INK, spc=-0.8)
T_SRC = S("reg", 7.5, OUT)
T_SRCB = S("semi", 7.5, OUT)

D = Deck(THEME)
D.prs.core_properties.title = "익스프레시브 머티리얼 — 디자인 시스템 런칭 템플릿"
D.prs.core_properties.author = "design-diversity"
LN = {"cover": "M1 표지 · 셰이프", "dark": "M5 다크 · 서피스", "div": "M3 간지 · 컬러 필드",
      "body": "M2 본문 · 헤드라인", "canvas": "M4 캔버스"}
D.keep_layouts({0: LN["cover"], 1: LN["dark"], 2: LN["div"], 5: LN["body"], 6: LN["canvas"]})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, BG)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


L_COV, L_DARK, L_DIV, L_BODY, L_CAN = (D.layouts[LN[k]] for k in ("cover", "dark", "div", "body", "canvas"))
for ph in list(L_DARK.placeholders):
    if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        ph._element.getparent().remove(ph._element)
bg(L_DARK, INK)
bg(L_DIV, PR)
style_placeholder(_ph(L_COV, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 1.85, 5.4, 2.8, 50, "xbold", INK,
                  spc=-1.5, ls=1.04, anchor="b", prompt="표지 제목 — 3줄 이내")
style_placeholder(_ph(L_COV, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.85, 4.9, 0.8, 14, "reg", NV,
                  ls=1.4, prompt="부제 — 발표 목적 한 문장")
style_placeholder(_ph(L_BODY, PP_PLACEHOLDER.TITLE)[0], ML, 0.86, 10.9, 1.05, 28, "bold", INK, spc=-0.8, ls=1.1,
                  prompt="결론 문장 헤드라인 — 2줄 이내")
style_placeholder(_ph(L_DARK, PP_PLACEHOLDER.TITLE)[0], ML, 0.86, 10.9, 1.05, 28, "bold", WHT, spc=-0.8, ls=1.1,
                  prompt="결론 문장 헤드라인 — 2줄 이내")
style_placeholder(_ph(L_DIV, PP_PLACEHOLDER.TITLE)[0], ML, 2.3, 5.4, 1.0, 60, "xbold", WHT, spc=-2, ls=1.0,
                  prompt="장 제목")
style_placeholder(_ph(L_DIV, PP_PLACEHOLDER.BODY)[0], ML, 3.5, 4.7, 1.0, 15, "med", WHT, ls=1.45,
                  prompt="이 장의 결론 한 문장")

sc = D.scratch()
for lname, pillc, txtc, lblc in ((LN["body"], SUR2, INK, OUT), (LN["dark"], N20, BOR, N60)):
    D.move_to_layout(text(sc, ML, 7.0, 6.5, 0.2, P([("MONGLE 2.0", S("semi", 8, lblc, spc=1.6)),
                                                    ("   ·   하늬소프트 디자인 데이 2026", S("reg", 8, lblc))]),
                          wrap=False, check=False), lname)
    D.move_to_layout(box(sc, 12.03, 6.96, 0.5, 0.26, fill=pillc, shape="round", adj=[0.5]), lname)
    D.move_to_layout(D.field_box(sc.shapes, 12.03, 6.99, 0.5, 0.22, S("semi", 8.5, txtc), align="ctr"), lname)
D.move_to_layout(D.field_box(sc.shapes, 12.03, 6.99, 0.5, 0.22, S("semi", 8.5, OUT), align="ctr"), LN["canvas"])


# ── 셰이프 엔진: 몽글 쿠키·클로버 (python-pptx 자유형) ──────────────
SHP = {  # kind: (mode, 꼭짓점 n, 진폭 a, 지수 p)
    "cookie3": ("c", 3, .30, 1), "cookie4": ("c", 4, .16, 1), "cookie5": ("c", 5, .16, 1),
    "cookie6": ("c", 6, .12, 1), "cookie7": ("c", 7, .11, 1), "cookie9": ("c", 9, .09, 1),
    "cookie12": ("c", 12, .075, 1), "clover4": ("a", 4, .42, .55), "clover8": ("a", 8, .24, .6),
}


def blob_pts(kind, cx, cy, R, rot=0.0):
    mode, n, a, p = SHP[kind]
    npts = int(max(96, min(280, R * 80)))
    pts = []
    for k in range(npts):
        t = 2 * math.pi * k / npts
        f = (1 + math.cos(n * (t - rot))) / 2 if mode == "c" else abs(math.cos(n * (t - rot) / 2)) ** p
        r = R * (1 - a * (1 - f))
        pts.append((cx + r * math.cos(t - math.pi / 2), cy + r * math.sin(t - math.pi / 2)))
    return pts


def roundcap(sh):
    sh.line._get_or_add_ln().set("cap", "rnd")
    return sh


def blob(s, kind, cx, cy, R, fill=None, line=None, lw=1.0, rot=0.0, alpha=None):
    if kind == "circle":
        return box(s, cx - R, cy - R, 2 * R, 2 * R, fill=fill, line=line, lw=lw, shape="oval")
    return poly(s, blob_pts(kind, cx, cy, R, rot), fill=fill, line=line, lw=lw, closed=True, alpha=alpha)


def arch(s, cx, cy, R, fill):
    hw = 0.78 * R
    pts = [(cx - hw, cy + R)]
    for k in range(41):
        a = math.pi + math.pi * k / 40
        pts.append((cx + hw * math.cos(a), cy - R + hw + hw * math.sin(a)))
    pts.append((cx + hw, cy + R))
    return poly(s, pts, fill=fill)


def wave(s, x0, x1, y, amp, lam, color, lw):
    n = int((x1 - x0) / lam * 20) + 2
    pts = [(x0 + (x1 - x0) * k / (n - 1), y + amp * math.sin(2 * math.pi * ((x1 - x0) * k / (n - 1)) / lam)) for k in range(n)]
    return roundcap(poly(s, pts, line=color, lw=lw, closed=False))


def arcseg(s, cx, cy, R, a0, a1, color, lw):
    n = max(12, int(abs(a1 - a0) / 2))
    pts = []
    for k in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * k / n)
        pts.append((cx + R * math.sin(a), cy - R * math.cos(a)))
    return roundcap(poly(s, pts, line=color, lw=lw, closed=False))


def rr(s, x, y, w, h, r, fill=None, line=None, lw=0.75, dash=None, paras=None, anchor="m", inset=0.12):
    return box(s, x, y, w, h, fill=fill, line=line, lw=lw, dash=dash, shape="round", adj=[min(0.5, r / min(w, h))],
               paras=paras, anchor=anchor, inset=inset, inset_tb=0.0)


def pill(s, x, y, w, h, fill, label=None, st=None, line=None, lw=1.0, a="c", inset=0.1, dash=None):
    return box(s, x, y, w, h, fill=fill, line=line, lw=lw, dash=dash, shape="round", adj=[0.5],
               paras=P(label, st, a=a) if label else None, inset=inset, inset_tb=0.0)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
CH = {1: ("원칙", PR, "cookie4", P80), 2: ("형태와 색", G, "cookie6", G80),
      3: ("컴포넌트", T, "cookie9", T80), 4: ("채택·로드맵", R, "cookie12", E80)}


def kicker(s, ch=None, label=None, dark=False):
    if ch:
        nm, col, kind, lt = CH[ch]
        c2 = lt if dark else col
        blob(s, kind, ML + 0.1, 0.61, 0.1, fill=c2)
        text(s, ML + 0.3, 0.5, 6, 0.22, P([(f"0{ch}", S("bold", 9, c2, spc=1.6)),
                                           ("   " + nm, S("semi", 9, WHT if dark else INK, spc=1.2))]), wrap=False, check=False)
    else:
        text(s, ML, 0.5, 6, 0.22, P(label, S("semi", 9, PR, spc=2.0)), wrap=False, check=False)


def source(s, txt, y=6.6, w=9.8, color=OUT):
    paras = []
    for ln in txt.split("\n"):
        if ln[:3] in ("주:", "출처:") or ln[:2] == "주:":
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", S("semi", 7.5, color)), (v, S("reg", 7.5, color))], ls=1.2))
        else:
            paras.append(P(ln, S("reg", 7.5, color), ls=1.2))
    text(s, ML, y, w, 0.34, paras)


def body(title, ch=None, label=None, notes="", dark=False):
    s = D.slide(LN["dark"] if dark else LN["body"], notes)
    st = S("bold", 28, WHT if dark else INK, spc=-0.8)
    fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.1))
    _check_fit(P(title, st, ls=1.1), 10.9, 1.05, label="title")
    kicker(s, ch, label, dark)
    return s


def num_in(s, cx, cy, w, h, paras):
    return text(s, cx - w / 2, cy - h / 2, w, h, paras, anchor="m", wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 거대 쿠키-12 + 숫자 '2'
# ════════════════════════════════════════════════════════════════════
s = D.slide(LN["cover"], notes="[M1 표지 · 셰이프] 제목·부제는 플레이스홀더입니다. 오른쪽 거대 쿠키-12(시그니처 셰이프)와 흰 숫자는 "
            "버전 번호를 그래픽으로 쓴 것이므로 버전만 바꾸고 크기·위치는 유지하세요. 초록 클로버·빨강 쿠키·분홍 필은 각 1개만 둡니다.")
CX0, CY0 = 9.55, 3.75
blob(s, "cookie12", CX0, CY0, 5.1, line=BOR, lw=0.75)
blob(s, "cookie12", CX0, CY0, 4.7, line=P80, lw=1.0)
blob(s, "cookie12", CX0, CY0, 4.3, fill=PR)
num_in(s, CX0, CY0 + 0.1, 5.4, 6.2, P("2", S("black", 430, WHT, spc=-10), a="c", ls=0.9))
text(s, CX0 - 2.2, 0.95, 4.4, 0.25, P("MONGLE DESIGN SYSTEM", S("semi", 10, P80, spc=3.2), a="c"), wrap=False, check=False)
text(s, CX0 - 2.2, 6.35, 4.4, 0.25, P("VERSION 2.0  ·  2026.12", S("semi", 10, P80, spc=3.2), a="c"), wrap=False, check=False)
blob(s, "clover4", 6.05, 6.95, 0.95, fill=G, rot=0.3)
blob(s, "cookie7", 12.55, 1.2, 0.42, fill=R)
box(s, 11.35, 6.2, 1.45, 0.56, fill=TC, shape="round", adj=[0.5], rot=-28)
text(s, ML, 0.8, 5.5, 0.25, P([("HANUI SOFT", S("bold", 10, PR, spc=2.4)), ("   ·   DESIGN DAY 2026", S("semi", 10, PR, spc=2.4))]),
     wrap=False, check=False)
st = S("xbold", 50, INK, spc=-1.5)
tparas = [P([("몽글 ", st), ("2.0", S("xbold", 50, PR, spc=-1.5)), (",", st)], ls=1.04), P("형태로 말하는", st, ls=1.04),
          P("디자인 시스템", st, ls=1.04)]
fill_tf(s.shapes.title.text_frame, tparas)
_check_fit(tparas, 5.4, 2.8, label="cover title")
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
sp = P("하늬소프트 4개 앱과 38개 제품팀이 함께 쓰는 공통 디자인 시스템의 두 번째 버전을 공개합니다.", S("reg", 14, NV), ls=1.4)
fill_tf(sub.text_frame, sp)
_check_fit(sp, 4.9, 0.8, label="cover sub")
for i, (k, v) in enumerate((("DATE · VENUE", "2026.12.03 · 판교 하늬홀"), ("SPEAKER", "정하린 · 디자인시스템 리드"))):
    text(s, ML + i * 2.3, 6.2, 2.2, 0.2, P(k, S("semi", 8, OUT, spc=1.4)), wrap=False, check=False)
    text(s, ML + i * 2.3, 6.43, 2.2, 0.28, P(v, S("med", 11, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 장마다 꼭짓점이 늘어나는 셰이프
# ════════════════════════════════════════════════════════════════════
s = body("원칙에서 시작해 로드맵으로 끝나는 네 개의 장", label="CONTENTS",
         notes="[M2 본문 · 헤드라인] 목차. 장 번호를 품은 셰이프는 장 간지의 셰이프와 같은 꼭짓점 수(4·6·9·12)를 씁니다. "
               "장을 늘리면 cookie5·cookie7처럼 꼭짓점 수를 사이값으로 넣고, 쪽 범위는 실제 덱에 맞게 고치세요.")
AG = [(1, "형태·색·움직임에 대한 세 가지 약속과 그 근거", "p.04–06"),
      (2, "반경 7단계, 셰이프 12종, 톤 13단계, 토큰 412개", "p.07–10"),
      (3, "버튼 117종을 6종으로 줄인 방법과 컴포넌트 72개 현황", "p.11–13"),
      (4, "채택률 81%까지 온 길과 2027년 95% 계획", "p.14–19")]
y0, rh = 2.2, 1.03
for i, (ch, desc, pages) in enumerate(AG):
    nm, col, kind, _ = CH[ch]
    y = y0 + i * rh
    ym = y + rh / 2
    blob(s, kind, ML + 0.45, ym, 0.43, fill=col, rot=0.2 * i)
    num_in(s, ML + 0.45, ym, 0.8, 0.34, P(f"0{ch}", S("bold", 13, WHT), a="c"))
    text(s, 2.05, ym - 0.32, 4.2, 0.64, P(nm, S("bold", 30, INK, spc=-1.0)), anchor="m", wrap=False, check=False)
    text(s, 6.45, ym - 0.3, 4.4, 0.6, P(desc, S("reg", 12, NV), ls=1.35), anchor="m")
    text(s, 11.2, ym - 0.12, 1.333, 0.24, P(pages, S("mono", 9, OUT), a="r"), wrap=False, check=False)
    if i < 3:
        line(s, 2.05, y + rh, CR, y + rh, BOR, 0.75)
text(s, 2.05, 6.42, 8, 0.22, P("장 표지의 셰이프는 꼭짓점이 4 → 6 → 9 → 12개로 늘어난다. 이 덱 전체를 묶는 모핑 모티프다.", S("reg", 9, OUT)),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 03 큰 숫자 — 117
# ════════════════════════════════════════════════════════════════════
s = D.slide(LN["canvas"], notes="[M4 캔버스] 문제 제기용 큰 숫자 장. 숫자 하나(330pt Black)와 9pt 캡션의 크기 대비가 핵심입니다. "
            "숫자를 바꾸면 빨강 쿠키 배지(개선 후 값)를 숫자 오른쪽 위 끝에 다시 맞추고, 오른쪽 앱별 막대 길이도 값에 비례해 고치세요.")
text(s, ML, 0.75, 6, 0.22, P("BEFORE  ·  2024년 1월 UI 감사", S("semi", 9, OUT, spc=2)), wrap=False, check=False)
big = P("117", S("black", 330, PR, spc=-14), ls=0.85)
w117 = text_fit_w([big])
text(s, 0.35, 0.85, 8.9, 5.4, big, anchor="m", check=False)
bx = min(0.35 + w117 + 0.05, 8.55)
blob(s, "cookie12", bx, 1.75, 0.8, fill=R, rot=0.1)
num_in(s, bx, 1.75, 1.4, 0.8, P([("6", S("black", 40, WHT, spc=-1)), ("종", S("bold", 16, WHT))], a="c"))
text(s, 9.4, 2.15, 3.13, 0.22, P("서로 다른 버튼 스타일 수", S("semi", 9, OUT, spc=0.6)), wrap=False, check=False)
text(s, 9.4, 2.45, 3.13, 1.6, P("네 앱 화면 2,000개에 버튼이 117종 있었다. 같은 '확인'도 앱마다 모양이 달랐다.",
                                S("bold", 17, INK, spc=-0.4), ls=1.3))
text(s, 9.4, 4.0, 3.13, 0.25, P("2.0에서는 6종으로 줄였다 — p.12", S("semi", 10, R)), wrap=False, check=False)
APPS117 = [("하늬 페이", 21), ("하늬 메신저", 34), ("하늬 지도", 26), ("하늬 장보기", 36)]
for i, (nm, v) in enumerate(APPS117):
    y = 4.55 + i * 0.33
    text(s, 9.4, y, 1.05, 0.22, P(nm, S("reg", 9.5, NV)), wrap=False, check=False)
    bw = v / 36 * 1.5
    pill(s, 10.5, y + 0.05, bw, 0.13, PR if v == 36 else P80)
    text(s, 10.5 + bw + 0.08, y, 0.5, 0.22, P(str(v), S("mono", 9, INK)), wrap=False, check=False)
line(s, 9.4, 5.92, CR, 5.92, BOR, 0.75)
text(s, 9.4, 5.98, 3.13, 0.2, P("합계 117 = 21 + 34 + 26 + 36", S("mono", 8.5, NV)), wrap=False, check=False)
source(s, "주: 형태·상태 표현 기준 고유 스타일 수(크기·색 변형 제외), 앱 간 중복 없음. 화면 수는 4개 앱 운영 화면 합계.\n"
          "출처: 하늬소프트 디자인시스템팀 UI 감사(2024.01, 화면 2,000개 전수)")


# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════
DIV = {1: (PR, P30, PC, PC, P60), 2: (G, G30, GC, GC, G60), 3: (T, T30, TC, TC, T60), 4: (INK, R, EC, BOR, E30)}


def divider(ch, desc, pages, rot, notes):
    s = D.slide(LN["div"], notes)
    nm, col, kind, _ = CH[ch]
    bgc, ck, numc, lt, rip = DIV[ch]
    if ch != 1:
        bg(s, bgc)
    cx_, cy_ = 9.75, 3.75
    blob(s, kind, cx_, cy_, 4.4, line=rip, lw=0.75, rot=rot)
    blob(s, kind, cx_, cy_, 3.92, line=rip, lw=1.25, rot=rot)
    blob(s, kind, cx_, cy_, 3.45, fill=ck, rot=rot)
    num_in(s, cx_, cy_ + 0.05, 6.0, 4.0, P(f"0{ch}", S("black", 210, numc, spc=-8), a="c", ls=0.9))
    text(s, ML, 1.75, 5, 0.25, P(f"CHAPTER 0{ch}", S("semi", 10, lt, spc=3)), wrap=False, check=False)
    tp = P(nm, S("xbold", 60, WHT, spc=-2), ls=1.0)
    fill_tf(s.shapes.title.text_frame, tp)
    _check_fit(tp, 5.4, 1.0, label="div title")
    ph = _ph(s, PP_PLACEHOLDER.BODY)[0]
    bp = P(desc, S("med", 15, lt), ls=1.45)
    fill_tf(ph.text_frame, bp)
    _check_fit(bp, 4.7, 1.0, label="div body")
    line(s, ML, 5.0, ML + 4.7, 5.0, lt, 0.75)
    for j, (pg, t) in enumerate(pages):
        text(s, ML, 5.13 + j * 0.33, 5.0, 0.26, P([(pg, S("mono", 9, lt, spc=0.6)), ("    " + t, S("med", 11, WHT))]),
             wrap=False, check=False)
    return s


DIVNOTE = ("[M3 간지 · 컬러 필드] 장 제목·결론은 플레이스홀더입니다. 거대 셰이프의 꼭짓점 수는 장 번호에 따라 4·6·9·12로 늘어나며, "
           "배경색은 장 색(보라·초록·분홍·잉크)을 따릅니다. 하단 목록은 이 장에 포함된 쪽 — 번호와 제목을 실제 덱에 맞게 고치세요.")

# 04 간지 01
divider(1, "형태가 먼저 말하고, 색은 역할로만 쓰고, 움직임은 스프링 하나로 통일한다.",
        [("05", "세 가지 원칙"), ("06", "반경은 위계다")], 0.0, DIVNOTE)

# ════════════════════════════════════════════════════════════════════
# 05 원칙 — 큰 셰이프 1 + 작은 셰이프 2 (비대칭)
# ════════════════════════════════════════════════════════════════════
s = body("세 원칙은 모두 '형태가 먼저 말한다'는 한 문장에서 출발한다", ch=1,
         notes="[M2 본문 · 헤드라인] 비대칭 원칙 장. 가장 중요한 원칙 1개를 큰 쿠키에, 나머지 2개를 작은 셰이프(필·클로버)에 담습니다. "
               "같은 크기 카드 3개로 바꾸지 마세요. 원칙이 4개면 오른쪽 열에 행을 하나 더 넣습니다.")
blob(s, "cookie9", 2.55, 4.3, 1.75, fill=PC, rot=0.15)
num_in(s, 2.55, 4.38, 2.4, 2.6, P("1", S("black", 160, PR, spc=-4), a="c", ls=0.9))
text(s, 4.6, 2.75, 2.5, 3.4, [P("PRINCIPLE 1", S("semi", 8.5, PR, spc=2)),
                              P("형태가 상태를 말한다", S("bold", 22, INK, spc=-0.6), ls=1.15, sb=6),
                              P("선택·눌림·오류를 색보다 모양으로 먼저 구분한다. 눌린 버튼은 반경이 28에서 12로 줄고, 선택된 칩은 쿠키 셰이프로 바뀐다.",
                                S("reg", 11.5, NV), ls=1.45, sb=10)])
line(s, 7.45, 2.45, 7.45, 6.3, BOR, 0.75)
pill(s, 7.85, 2.75, 1.5, 0.8, GC, "2", S("black", 34, GD))
text(s, 9.7, 2.55, 2.83, 1.7, [P("PRINCIPLE 2", S("semi", 8.5, G, spc=2)),
                               P("색은 역할로만 쓴다", S("bold", 18, INK, spc=-0.4), sb=4),
                               P("hex를 화면에 직접 쓰지 않는다. 모든 색은 시스템 토큰 204개 중 하나를 거친다. 빨강은 오류와 '지금'에만 쓴다.",
                                 S("reg", 10.5, NV), ls=1.4, sb=6)])
line(s, 7.85, 4.37, CR, 4.37, BOR, 0.75)
blob(s, "clover4", 8.6, 5.3, 0.62, fill=TC, rot=0.4)
num_in(s, 8.6, 5.32, 1.0, 0.8, P("3", S("black", 34, TD), a="c"))
text(s, 9.7, 4.6, 2.83, 1.7, [P("PRINCIPLE 3", S("semi", 8.5, T, spc=2)),
                              P("움직임은 스프링 하나로", S("bold", 18, INK, spc=-0.4), sb=4),
                              P("모든 전환은 감쇠비 0.8 스프링 하나를 쓴다. 화면 전환 350ms, 컴포넌트 상태 변화 200ms.",
                                S("reg", 10.5, NV), ls=1.4, sb=6)])

# ════════════════════════════════════════════════════════════════════
# 06 한 문장 — 반경은 위계다 (중첩 반경 도해)
# ════════════════════════════════════════════════════════════════════
s = D.slide(LN["canvas"], notes="[M4 캔버스] 한 문장 장. 문장은 3줄 이내, 핵심 단어 하나만 보라로 칠합니다. 오른쪽 중첩 도형은 "
            "'안쪽 반경 = 바깥 반경 − 여백' 규칙을 실제 비율(1dp = 0.03in)로 그린 것이니, 반경 값을 바꾸면 도형 반경도 같이 바꾸세요.")
bg(s, SUR)
text(s, ML, 0.75, 6, 0.22, P("01   원칙", S("semi", 9, PR, spc=2)), wrap=False, check=False)
st = S("xbold", 60, INK, spc=-2.2)
text(s, ML, 1.55, 6.7, 3.6, [P("모서리 반경은", st, ls=1.08), P("장식이 아니라", st, ls=1.08),
                             P([("위계", S("xbold", 60, PR, spc=-2.2)), ("다.", st)], ls=1.08)])
text(s, ML, 5.35, 6, 0.5, [P("정하린", S("semi", 12, INK)), P("하늬소프트 디자인시스템 리드 · 2026 디자인 데이 기조 발표", S("reg", 10, NV), sb=2)])
K = 0.03
ox, oy, ow, oh = 7.75, 1.25, 4.78, 4.75
rr(s, ox, oy, ow, oh, 28 * K, fill=PC)
mx, my, mw, mh = ox + 12 * K, oy + 12 * K, ow - 24 * K, oh - 24 * K
rr(s, mx, my, mw, mh, 16 * K, fill=P80)
blob(s, "cookie12", mx + 0.95, my + 0.95, 0.55, fill=PR)
pill(s, mx + 1.75, my + 0.7, 1.9, 0.16, P60)
pill(s, mx + 1.75, my + 1.0, 1.3, 0.16, P60)
for k in range(3):
    pill(s, mx + 0.4, my + 1.85 + k * 0.32, mw - 0.8 - k * 0.5, 0.12, "B69DF8")
ix, iw, ih = mx + 8 * K, mw - 16 * K, 0.85
iy = my + mh - 8 * K - ih
rr(s, ix, iy, iw, ih, 8 * K, fill=PR, paras=P("버튼 영역", S("semi", 12, WHT), a="c"))
for (xx, yy, lab) in ((ox + 0.06, oy - 0.27, "28  시트"), (mx + 0.06, my + 0.08, "16  카드"), (ix + 0.06, iy - 0.25, "8  버튼")):
    text(s, xx, yy, 1.4, 0.2, P(lab, S("mono", 8.5, PD)), wrap=False, check=False)
text(s, ox, oy + oh + 0.15, ow, 0.42, [P("안쪽 반경 = 바깥 반경 − 여백", S("semi", 10, INK)),
                                       P("28 = 16 + 12   ·   16 = 8 + 8", S("mono", 9, NV), sb=2)])

# 07 간지 02
divider(2, "반경 7단계와 셰이프 12종, 톤 13단계를 412개 토큰으로 묶었다.",
        [("08", "형태 토큰"), ("09", "톤 팔레트"), ("10", "토큰 구조")], 0.2, DIVNOTE)

# ════════════════════════════════════════════════════════════════════
# 08 형태 토큰 — 반경 스케일 + 셰이프 라이브러리 + 시그니처
# ════════════════════════════════════════════════════════════════════
s = body("반경 7단계와 셰이프 12종이 모든 컴포넌트의 윤곽을 정한다", ch=2,
         notes="[M2 본문 · 헤드라인] 형태 토큰 명세 장. 위 줄은 모서리 반경 스케일(왼쪽 직각 → 오른쪽 완전 원), 아래는 표현 셰이프 라이브러리, "
               "오른쪽 거대 쿠키는 시그니처입니다. 셰이프는 자유형이라 꼭짓점 수·진폭을 build.py의 SHP 표에서 바꿔 다시 생성합니다.")
text(s, ML, 2.12, 6, 0.2, P("CORNER RADIUS  ·  7단계", S("semi", 8.5, G, spc=1.8)), wrap=False, check=False)
RAD = [("none", 0), ("xs", 4), ("sm", 8), ("md", 12), ("lg", 16), ("xl", 28), ("full", None)]
RF = ["EADDFF", "D0BCFF", "B69DF8", "9A82DB", "7F67BE", "6750A4", "4F378B"]
for i, (nm, dp) in enumerate(RAD):
    x = ML + i * 1.13
    if dp == 0:
        box(s, x, 2.45, 0.82, 0.82, fill=RF[i])
    elif dp is None:
        box(s, x, 2.45, 0.82, 0.82, fill=RF[i], shape="oval")
    else:
        box(s, x, 2.45, 0.82, 0.82, fill=RF[i], shape="round", adj=[dp * 0.0093 / 0.82 * (1.0 if dp < 28 else 1.1)])
    text(s, x, 3.36, 1.0, 0.2, P(nm, S("semi", 9.5, INK)), wrap=False, check=False)
    text(s, x, 3.56, 1.0, 0.2, P("50%" if dp is None else f"{dp}dp", S("mono", 8, OUT)), wrap=False, check=False)
text(s, ML, 4.0, 6, 0.2, P("EXPRESSIVE SHAPES  ·  12종", S("semi", 8.5, G, spc=1.8)), wrap=False, check=False)
LIB = [("circle", PC), ("square", TC), ("pill", GC), ("arch", P80), ("cookie3", T80), ("cookie5", G80),
       ("cookie4", PR), ("cookie6", T), ("cookie9", G), ("clover4", P60), ("clover8", T60), ("cookie12", R)]
for k, (kind, col) in enumerate(LIB):
    r_, c_ = divmod(k, 6)
    cx_, cy_ = ML + 0.42 + c_ * 1.33, 4.7 + r_ * 1.13
    if kind == "square":
        box(s, cx_ - 0.4, cy_ - 0.4, 0.8, 0.8, fill=col, shape="round", adj=[0.22])
    elif kind == "pill":
        pill(s, cx_ - 0.42, cy_ - 0.24, 0.84, 0.48, col)
    elif kind == "arch":
        arch(s, cx_, cy_, 0.4, col)
    else:
        blob(s, kind, cx_, cy_, 0.41, fill=col)
    lab = {"cookie3": "triangle-soft", "cookie5": "pentagon-soft"}.get(kind, kind.replace("cookie", "cookie-").replace("clover", "clover-"))
    text(s, cx_ - 0.62, cy_ + 0.46, 1.24, 0.18, P(lab, S("mono", 7.5, OUT), a="c"), wrap=False, check=False)
GX, GY, GR = 11.35, 4.42, 2.22
blob(s, "cookie12", GX, GY, GR, fill=PR)
box(s, GX - GR * 0.925, GY - GR * 0.925, GR * 1.85, GR * 1.85, line=P80, lw=0.75, dash="dash", shape="oval")
text(s, GX - 1.5, GY - 0.68, 3.0, 1.3, [P("SIGNATURE", S("semi", 8.5, P80, spc=2.6), a="c"),
                                        P("cookie-12", S("bold", 26, WHT, spc=-0.6), a="c", sb=2),
                                        P("꼭짓점 12 · 진폭 7.5%", S("reg", 10.5, PC), a="c", sb=2)], anchor="m")
source(s, "주: dp = 밀도 독립 픽셀. 셰이프는 꼭짓점 수와 진폭(외접원 반경 대비 오목한 깊이)으로 정의하며, 점선 원은 진폭의 안쪽 한계다.", w=8.2)

# ════════════════════════════════════════════════════════════════════
# 09 톤 팔레트 — 도트 매트릭스 (다크)
# ════════════════════════════════════════════════════════════════════
s = body("키 컬러 넷과 뉴트럴 하나를 13단계 톤으로 펼쳐 참조 색 65개를 만든다", ch=2, dark=True,
         notes="[M5 다크 · 서피스] 톤 팔레트 장. 행 = 색 계열, 열 = 톤(0 검정 → 100 흰색). 키 톤(40)은 시그니처 쿠키로 표시합니다. "
               "팔레트를 바꿀 때는 build.py의 TONES 표만 고치면 점 65개가 다시 칠해집니다.")
ROWS = [("p", "Primary", "6750A4 · 브랜드·주요 행동"), ("t", "Pink", "7D5260 · 보조 강조"),
        ("g", "Green", "386A20 · 완료·증가"), ("r", "Red", "B3261E · 오류와 '지금'"), ("n", "Neutral", "49454F · 텍스트·윤곽")]
X0, DX = 3.3, 0.74
for j, t_ in enumerate(STEPS):
    text(s, X0 + j * DX - 0.3, 2.0, 0.6, 0.2, P(str(t_), S("monob" if t_ == 40 else "mono", 8, WHT if t_ == 40 else N60), a="c"),
         wrap=False, check=False)
for i, (f, nm, role) in enumerate(ROWS):
    y = 2.6 + i * 0.78
    text(s, ML, y - 0.27, 2.4, 0.54, [P(nm, S("semi", 12, WHT)), P(role, S("reg", 8.5, N70), sb=2)], anchor="m")
    for j, t_ in enumerate(STEPS):
        x = X0 + j * DX
        c = TONES[f][j]
        if t_ == 40:
            blob(s, "cookie12", x, y, 0.45, line=WHT, lw=1.0)
            blob(s, "cookie12", x, y, 0.34, fill=c)
        else:
            box(s, x - 0.27, y - 0.27, 0.54, 0.54, fill=c, line=N20 if t_ <= 10 else None, lw=0.75, shape="oval")
text(s, ML, 6.28, CW, 0.22, P([("역할 매핑   ", S("semi", 8.5, WHT)),
                               ("primary = 40   on-primary = 100   primary-container = 90   on-primary-container = 10", S("mono", 8.5, N70))]),
     wrap=False, check=False)
source(s, "주: 톤 번호는 명도(0 = 검정, 100 = 흰색). 5개 계열 × 13단계 = 참조 색 65개. 같은 계열 안에서만 명도를 바꾸고 새 색상은 넣지 않는다.",
       color=N60)

# ════════════════════════════════════════════════════════════════════
# 10 토큰 구조 — 3단 기둥 + 도넛
# ════════════════════════════════════════════════════════════════════
s = body("토큰 412개는 참조 → 시스템 → 컴포넌트 3단으로 흐르고, 그중 45%가 색이다", ch=2,
         notes="[M2 본문 · 헤드라인] 토큰 구조 장. 왼쪽 기둥 높이는 토큰 수에 비례(가장 큰 값 = 3.55in)하니 수치를 바꾸면 높이도 같은 비율로 고치세요. "
               "오른쪽 도넛은 네이티브 차트로, 데이터 편집에서 값만 바꾸면 됩니다.")
TIERS = [("REFERENCE", "참조 토큰", 96, PC, PD, ["ref.palette.primary40", "ref.typeface.brand"]),
         ("SYSTEM", "시스템 토큰", 204, PR, WHT, ["sys.color.primary", "sys.shape.corner.xl", "sys.motion.spring"]),
         ("COMPONENT", "컴포넌트 토큰", 112, TC, TD, ["button.container.shape", "chip.selected.shape"])]
base, scl, pw = 6.2, 3.5 / 204, 1.9
for i, (en, ko, n, fc, tc_, exs) in enumerate(TIERS):
    x = ML + i * 2.35
    h = n * scl
    top = base - h
    rr(s, x, top, pw, h, 0.39, fill=fc)
    text(s, x, top - 0.52, pw + 0.3, 0.2, P(en, S("semi", 8.5, OUT, spc=1.8)), wrap=False, check=False)
    text(s, x, top - 0.32, pw + 0.3, 0.26, P(ko, S("semi", 12, INK)), wrap=False, check=False)
    text(s, x + 0.18, top + 0.1, pw - 0.2, 0.62, P(str(n), S("black", 36, tc_, spc=-1)), wrap=False, check=False)
    for k, ex in enumerate(reversed(exs)):
        text(s, x + 0.18, base - 0.32 - k * 0.21, pw - 0.25, 0.2, P(ex, S("mono", 7.5, tc_)), wrap=False, check=False)
    if i < 2:
        roundcap(line(s, x + pw + 0.08, 5.05, x + 2.35 - 0.08, 5.05, OUT, 2.0, tail="triangle"))
text(s, ML, 6.3, 6.6, 0.2, P("96 + 204 + 112 = 412", S("mono", 8.5, NV)), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = ["색", "형태·모션", "타입·간격", "상태"]
cd.add_series("토큰 수", (186, 88, 86, 52), number_format="0")
DXC, DYC, DS = 8.15, 2.3, 2.75
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DXC), E(DYC), E(DS), E(DS), cd).chart
chart_base(ch, 9, OUT, plot_layout=(0.02, 0.02, 0.96, 0.96))
ser = ch.plots[0].series[0]
for i, c in enumerate((PR, T, G, BOR)):
    fill_of(ser.points[i].format, c, line=BG, lw=2.5)
dn = ch.plots[0]._element
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "62")
chart_fonts(ch)
num_in(s, DXC + DS / 2, DYC + DS / 2, 2.0, 0.8, [P("412", S("black", 34, INK, spc=-1), a="c"), P("TOKENS", S("semi", 8, OUT, spc=1.8), a="c")])
for i, (nm, v, c) in enumerate((("색", 186, PR), ("형태·모션", 88, T), ("타입·간격", 86, G), ("상태", 52, BOR))):
    y = 2.55 + i * 0.6
    blob(s, "circle", 11.2, y + 0.11, 0.07, fill=c)
    text(s, 11.35, y, 1.2, 0.22, P(nm, S("semi", 10.5, INK)), wrap=False, check=False)
    text(s, 11.35, y + 0.23, 1.2, 0.2, P(f"{v} · {v / 412 * 100:.1f}%", S("mono", 8.5, NV)), wrap=False, check=False)
text(s, DXC, 5.3, 4.38, 0.8, P("색 토큰 186개 중 65개는 참조 톤이고, 121개는 시스템·컴포넌트 역할에 묶인다.", S("med", 12, INK), ls=1.4))
source(s, "주: 2026년 11월 몽글 2.0 RC 기준. 비율은 반올림.\n출처: 하늬소프트 몽글 토큰 저장소(mongle-tokens v2.0.0-rc.3)")

# 11 간지 03
divider(3, "버튼 117종이 6종이 됐다. 줄인 만큼 컴포넌트는 46개에서 72개로 늘었다.",
        [("12", "버튼 117종 → 6종"), ("13", "컴포넌트 72개 현황")], 0.1, DIVNOTE)

# ════════════════════════════════════════════════════════════════════
# 12 비교 — 117개 혼돈 필드 → 6종 명세
# ════════════════════════════════════════════════════════════════════
s = body("버튼 117종을 6종으로 줄이고, 차이는 형태와 톤으로만 남겼다", ch=3,
         notes="[M2 본문 · 헤드라인] 전후 비교 장. 왼쪽 필드는 실제 감사 개수(13 × 9 = 117)만큼의 도형으로 '혼돈'을 보여 줍니다. "
               "개수가 바뀌면 build.py의 격자 크기를 바꾸고, 오른쪽 명세 행은 실제 컴포넌트 이름·토큰으로 교체하세요.")
text(s, ML, 2.15, 4.8, 0.2, P("BEFORE  ·  2024.01  ·  117종", S("semi", 8.5, OUT, spc=1.6)), wrap=False, check=False)
rnd = random.Random(7)
FLD = ["CAC4D0", "AEA9B4", "938F99", "E7E0EC", "79747E", "D0BCFF", "EFB8C8", "9CD67D", "605D66"]
WTS = [5, 5, 4, 4, 3, 2, 2, 1, 2]
for idx in range(117):
    r_, c_ = divmod(idx, 13)
    cxx, cyy = ML + c_ * 0.37 + 0.185, 2.5 + r_ * 0.37 + 0.185
    w_, h_ = rnd.uniform(0.2, 0.32), rnd.uniform(0.1, 0.2)
    kind = rnd.choice(["rect", "round", "round", "pill", "oval"])
    col = rnd.choices(FLD, WTS)[0]
    outline = rnd.random() < 0.18
    if kind == "pill":
        pill(s, cxx - w_ / 2, cyy - h_ / 2, w_, h_, None if outline else col, line=col if outline else None, lw=0.75)
    else:
        box(s, cxx - w_ / 2, cyy - h_ / 2, w_, h_, fill=None if outline else col, line=col if outline else None, lw=0.75,
            shape=kind, adj=[rnd.uniform(0.1, 0.4)] if kind == "round" else None)
text(s, ML, 5.95, 4.8, 0.22, P("페이 21  ·  메신저 34  ·  지도 26  ·  장보기 36", S("reg", 9, NV)), wrap=False, check=False)
text(s, 5.85, 3.55, 1.5, 0.4, P("117 → 6", S("black", 18, PR, spc=-0.4)), wrap=False, check=False)
roundcap(line(s, 5.85, 4.1, 7.2, 4.1, PR, 3.0, tail="triangle"))
text(s, 5.85, 4.3, 1.55, 1.4, [P("통합 규칙", S("semi", 8.5, PR, spc=1.4)),
                               P("형태는 채움·톤·윤곽", S("reg", 9.5, NV), ls=1.35, sb=3), P("반경은 full 하나", S("reg", 9.5, NV), ls=1.35),
                               P("크기는 S·M·L", S("reg", 9.5, NV), ls=1.35), P("아이콘 위치 1곳", S("reg", 9.5, NV), ls=1.35)])
for x_, lab in ((7.6, "2.0 버튼 6종"), (9.6, "토큰"), (11.0, "쓰는 곳")):
    text(s, x_, 2.15, 1.6, 0.2, P(lab, S("semi", 8.5, OUT, spc=1.2)), wrap=False, check=False)
SPEC = [("button.filled", "화면당 1개 · 주요 행동"), ("button.tonal", "보조 행동"), ("button.outlined", "취소·되돌리기"),
        ("button.text", "인라인 · 더 보기"), ("fab", "생성 행동 · 모바일"), ("fab.extended", "생성 행동 · 태블릿")]
for i, (tok, use) in enumerate(SPEC):
    y = 2.45 + i * 0.63
    ym = y + 0.315
    if i == 0:
        pill(s, 7.6, ym - 0.21, 1.35, 0.42, PR, "결제하기", S("semi", 11, WHT))
    elif i == 1:
        pill(s, 7.6, ym - 0.21, 1.35, 0.42, PC, "장바구니", S("semi", 11, PD))
    elif i == 2:
        pill(s, 7.6, ym - 0.21, 1.35, 0.42, None, "취소", S("semi", 11, PR), line=OUT, lw=1.0)
    elif i == 3:
        text(s, 7.6, ym - 0.15, 1.35, 0.3, P("더 보기", S("semi", 11, PR), a="c"), anchor="m", wrap=False, check=False)
    elif i == 4:
        rr(s, 7.6, ym - 0.27, 0.54, 0.54, 0.16, fill=PC, paras=P("+", S("semi", 20, PD), a="c"), inset=0.0)
    else:
        rr(s, 7.6, ym - 0.27, 1.55, 0.54, 0.16, fill=GC, paras=P("+   새 글", S("semi", 11, GD), a="c"), inset=0.05)
    text(s, 9.6, ym - 0.11, 1.4, 0.22, P(tok, S("mono", 8.5, NV)), wrap=False, check=False)
    text(s, 11.0, ym - 0.22, 1.53, 0.44, P(use, S("reg", 9.5, NV), ls=1.25), anchor="m")
    if i < 5:
        line(s, 7.6, y + 0.63, CR, y + 0.63, BOR, 0.5)
source(s, "주: 117종은 형태·상태 표현 기준 고유 스타일(크기·색 변형 제외).\n출처: 하늬소프트 UI 감사(2024.01), 몽글 2.0 컴포넌트 명세")

# ════════════════════════════════════════════════════════════════════
# 13 표 — 컴포넌트 인벤토리 (라운드 컨테이너 안의 네이티브 표)
# ════════════════════════════════════════════════════════════════════
s = body("컴포넌트는 46개에서 72개로 늘었고, 진행 표시는 2개에서 5개로 가장 빠르게 늘었다", ch=3,
         notes="[M2 본문 · 헤드라인] 네이티브 표 장. 28pt 반경 서피스 컨테이너 안에 표를 둡니다. 강조 행은 1개만 보라 컨테이너로 칠하고, "
               "상태 칩(안정·베타·신규)은 표 위에 얹은 필 도형이라 행을 추가하면 칩도 복사해 옮기세요. 합계 행은 각 열의 합과 일치해야 합니다.")
rr(s, ML, 2.05, CW, 4.37, 0.39, fill=SUR)
COLS = [1.4, 2.75, 0.75, 0.75, 0.95, 1.9, 1.05, 1.683]
INV = [("액션", "버튼·FAB·칩·세그먼트", 9, 14, "corner.full", "3/3", "안정"),
       ("입력", "텍스트 필드·검색·날짜 피커", 8, 11, "corner.xs", "3/3", "안정"),
       ("선택", "체크박스·라디오·스위치·슬라이더", 6, 8, "corner.full", "3/3", "안정"),
       ("내비게이션", "탭·내비 바·레일·드로어", 7, 10, "corner.lg", "3/3", "안정"),
       ("컨테이너", "카드·리스트·바텀 시트", 7, 12, "corner.xl", "3/3", "베타"),
       ("피드백", "스낵바·다이얼로그·툴팁", 5, 8, "corner.xl", "3/3", "베타"),
       ("진행·로딩", "웨이브 진행 표시·스켈레톤", 2, 5, "shape.cookie-12", "3/3", "신규"),
       ("미디어·데이터", "캐러셀·차트 셀", 2, 4, "corner.lg", "2/3", "신규")]
assert sum(r[2] for r in INV) == 46 and sum(r[3] for r in INV) == 72
tb = Table(s, 1.05, 2.2, COLS, [0.38] + [0.4] * 8 + [0.44])
HD = ["컴포넌트군", "대표 구성", "1.0", "2.0", "증감", "셰이프 토큰", "플랫폼", "상태"]
for c, h in enumerate(HD):
    tb.cell(0, c, P(h, S("semi", 8.5, OUT, spc=0.6), a="r" if c in (2, 3, 4) else ("c" if c == 6 else "l")))
tb.hline(0, INK, 1.0)
HL = 7
for r, (g_, rep, a1, a2, shp, plat, stt) in enumerate(INV, start=1):
    hot = r == HL
    tb.cell(r, 0, P(g_, S("semi", 11, INK)))
    tb.cell(r, 1, P(rep, S("reg", 9.5, NV)))
    tb.cell(r, 2, P(str(a1), S("mono", 10, OUT), a="r"))
    tb.cell(r, 3, P(str(a2), S("bold", 12, INK), a="r"))
    tb.cell(r, 4, P(f"+{a2 - a1}" + ("  ×2.5" if hot else ""), S("bold" if hot else "semi", 10.5, R if hot else G), a="r"))
    tb.cell(r, 5, P(shp, S("mono", 8.5, PD if hot else NV)))
    tb.cell(r, 6, P(plat, S("reg", 10, NV), a="c"))
    tb.cell(r, 7, P("", S("reg", 9, NV)))
    if hot:
        for c in range(8):
            tb.fill(r, c, PC)
    if r < 8:
        tb.hline(r, BOR, 0.5)
tb.hline(8, INK, 1.0)
tot = [("합계", S("bold", 11, INK), "l"), ("8개 군", S("reg", 9.5, NV), "l"), ("46", S("mono", 10, OUT), "r"),
       ("72", S("black", 13, INK), "r"), ("+26", S("bold", 10.5, G), "r"), ("", S("reg", 9, NV), "l"),
       ("", S("reg", 9, NV), "c"), ("", S("reg", 9, NV), "l")]
for c, (t_, st_, a_) in enumerate(tot):
    tb.cell(9, c, P(t_, st_, a=a_))
STAT = {"안정": (GC, GD), "베타": (PC, PD), "신규": (TC, TD)}
for r, row in enumerate(INV, start=1):
    x_, y_, w_, h_ = tb.cell_xy(r, 7)
    fc, tc_ = STAT[row[6]]
    pill(s, x_ + 0.08, y_ + (h_ - 0.24) / 2, 0.66, 0.24, WHT if r == HL and row[6] == "베타" else fc, row[6], S("semi", 8.5, tc_))
tb.finalize()
source(s, "주: 플랫폼 = iOS·Android·Web 중 지원 수. 미디어·데이터의 Web은 2027년 2분기 출시 예정.\n출처: 몽글 2.0 컴포넌트 명세(2026.11), 1.0 명세(2024.03)")

# 14 간지 04
divider(4, "채택률은 81%까지 왔다. 2027년 말 95%와 외부 공개가 다음 목표다.",
        [("15", "채택률 81%"), ("16", "앱별 채택률"), ("17", "출시 시간 26시간"), ("18", "2027 로드맵"), ("19", "기여 사이클")],
        0.0, DIVNOTE)

# ════════════════════════════════════════════════════════════════════
# 15 히어로 차트 — 채택률 라인 + 베타 구간 + 쿠키 배지
# ════════════════════════════════════════════════════════════════════
s = body("2.0 베타 이후 채택률 상승 속도가 분기 4.2%p에서 8.4%p로 두 배가 됐다", ch=4,
         notes="[M2 본문 · 헤드라인] 히어로 차트 장. 네이티브 라인 차트(실적 + 목표 점선)이며 플롯 영역이 수동 레이아웃으로 고정돼 있습니다. "
               "값을 바꾸면 베타 구간 띠, 빨강 쿠키 배지(현재값), 목표 라벨을 bar_geom 좌표로 다시 맞추세요.")
QS = ["24 Q1", "Q2", "Q3", "Q4", "25 Q1", "Q2", "Q3", "Q4", "26 Q1", "Q2", "Q3", "Q4", "27 Q1", "Q2", "Q3", "Q4"]
ACT = [18, 22, 26, 31, 35, 39, 48, 56, 64, 73, 81] + [None] * 5
TGT = [None] * 10 + [81, 85, 88, 90, 93, 95]
assert abs((39 - 18) / 5 - 4.2) < 1e-9 and abs((81 - 39) / 5 - 8.4) < 1e-9
HX, HY, HW, HH = 0.6, 2.0, 12.13, 4.45
PL = (0.02, 0.12, 0.88, 0.78)
cc, cwid, vy, (PXX, PYY, PWW, PHH) = bar_geom(HX, HY, HW, HH, PL, 16, 0, 100)
cw16 = PWW / 16
band = rr(s, PXX + 5 * cw16, 2.15, 6 * cw16, PYY + PHH - 2.15, 0.39, fill=PC)
set_fill(band, PC, alpha=0.55)
cd = CategoryChartData()
cd.categories = QS
cd.add_series("채택률", ACT, number_format="0")
cd.add_series("목표", TGT, number_format="0")
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(HX), E(HY), E(HW), E(HH), cd)
ch = gf.chart
chart_base(ch, 9, OUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
axis_style(ch.category_axis, OUT, 8.5, line=BOR, lw=1.0)
cb = ch._chartSpace.find(".//" + qn("c:valAx")).find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
for k, (col, w_, dash) in enumerate(((PR, 4.5, None), (P60, 2.25, MSO_LINE_DASH_STYLE.SQUARE_DOT))):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w_)
    if dash:
        sr.format.line.dash_style = dash
    sr.format.line._get_or_add_ln().set("cap", "rnd")
dl = ch.plots[0].series[0].data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.ABOVE
dl.number_format, dl.number_format_is_linked = "0", False
dl.font.size = Pt(9)
dl.font.color.rgb = rgb(NV)
cnode = ch._chartSpace.find(qn("c:chart"))
dba = cnode.find(qn("c:dispBlanksAs"))
if dba is not None:
    dba.set("val", "gap")
chart_fonts(ch)
text(s, PXX + 0.05, 2.25, 3.2, 0.6, [P("1.x  ·  24 Q1 – 25 Q2", S("semi", 8.5, OUT, spc=1.0)),
                                     P("분기 +4.2%p", S("bold", 18, NV, spc=-0.4))])
text(s, PXX + 5 * cw16 + 0.2, 2.25, 3.0, 0.6, [P("2.0 베타  ·  25 Q2 – 26 Q3", S("semi", 8.5, PR, spc=1.0)),
                                               P("분기 +8.4%p", S("bold", 18, PR, spc=-0.4))])
bxx, byy = cc(10), vy(81)
blob(s, "cookie12", bxx, byy, 0.5, fill=R, rot=0.13)
num_in(s, bxx, byy, 1.0, 0.5, P([("81", S("black", 21, WHT, spc=-0.5)), ("%", S("bold", 11, WHT))], a="c"))
text(s, bxx + 0.6, byy + 0.22, 2.4, 0.45, [P("26 Q3  ·  NOW", S("semi", 8, R, spc=1.2)), P("화면 2,000개 중 1,620개", S("med", 10, INK))])
tx, ty = cc(15), vy(95)
box(s, tx - 0.09, ty - 0.09, 0.18, 0.18, fill=BG, line=PR, lw=1.75, shape="oval")
text(s, tx - 1.6, ty - 0.62, 1.5, 0.5, [P("27 Q4 목표", S("semi", 8, PR, spc=1.0), a="r"), P("95%", S("black", 18, PR), a="r")])
source(s, "주: 채택률 = 몽글 컴포넌트로 구성된 화면 수 ÷ 전체 화면 수(4개 앱, 분기 말). 2026 Q4 이후는 계획치.\n"
          "출처: 하늬소프트 디자인시스템팀 화면 인벤토리(2024 Q1–2026 Q3)")

# ════════════════════════════════════════════════════════════════════
# 16 막대 + 표 — 앱별 채택률
# ════════════════════════════════════════════════════════════════════
s = body("하늬 페이는 93.1%로 앞서고, 화면이 590개인 장보기는 69.2%로 가장 늦다", ch=4,
         notes="[M2 본문 · 헤드라인] 막대 + 표 장. 막대는 네이티브 세로 막대이며 결론이 걸린 막대 1개만 빨강입니다. 목표선(점선)은 "
               "bar_geom으로 계산한 오버레이이니 축 최댓값이나 목표가 바뀌면 함께 옮기세요. 표의 합계 = 각 행의 합입니다.")
APPS = [("하늬 페이", 420, 391), ("하늬 메신저", 610, 518), ("하늬 지도", 380, 303), ("하늬 장보기", 590, 408)]
assert sum(a[1] for a in APPS) == 2000 and sum(a[2] for a in APPS) == 1620
rates = [round(a[2] / a[1] * 100, 1) for a in APPS]
BX, BY, BW, BH = 0.8, 2.15, 6.6, 4.25
BPL = (0.03, 0.06, 0.94, 0.8)
cd = CategoryChartData()
cd.categories = [a[0] for a in APPS]
cd.add_series("채택률", rates, number_format='0.0"%"')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(BX), E(BY), E(BW), E(BH), cd).chart
chart_base(ch, 10, INK, plot_layout=BPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
axis_style(ch.category_axis, INK, 11, line=BOR, lw=1.0, face="semi")
pl = ch.plots[0]
pl.gap_width = 70
ser = pl.series[0]
fill_of(ser.format, PR)
fill_of(ser.points[3].format, R)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.INSIDE_END
dl.number_format, dl.number_format_is_linked = '0.0"%"', False
dl.font.size = Pt(13)
dl.font.bold = True
dl.font.color.rgb = rgb(WHT)
chart_fonts(ch)
cc, bw_, vy, (X_, Y_, W_, H_) = bar_geom(BX, BY, BW, BH, BPL, 4, 70, 100)
line(s, X_, vy(95), X_ + W_, vy(95), INK, 1.0, dash="dash")
text(s, X_ + W_ - 1.3, vy(95) - 0.25, 1.3, 0.2, P("목표 95%", S("semi", 9, INK), a="r"), wrap=False, check=False)
tb = Table(s, 7.95, 2.3, [1.2, 0.78, 0.85, 0.9, 0.85], [0.38, 0.44, 0.44, 0.44, 0.44, 0.46])
for c, h in enumerate(["앱", "화면", "몽글 화면", "채택률", "남은 화면"]):
    tb.cell(0, c, P(h, S("semi", 8.5, OUT, spc=0.4), a="l" if c == 0 else "r"))
tb.hline(0, INK, 1.0)
for r, ((nm, n, m), rt) in enumerate(zip(APPS, rates), start=1):
    hot = r == 4
    tb.cell(r, 0, P(nm, S("semi", 10.5, INK)))
    tb.cell(r, 1, P(f"{n:,}", S("mono", 9.5, NV), a="r"))
    tb.cell(r, 2, P(f"{m:,}", S("mono", 9.5, NV), a="r"))
    tb.cell(r, 3, P(f"{rt:.1f}%", S("bold", 11, R if hot else INK), a="r"))
    tb.cell(r, 4, P(f"{n - m}", S("bold" if hot else "mono", 10 if hot else 9.5, R if hot else NV), a="r"))
    if r < 4:
        tb.hline(r, BOR, 0.5)
tb.hline(4, INK, 1.0)
for c, (t_, st_) in enumerate((("합계", S("bold", 10.5, INK)), ("2,000", S("monob", 9.5, INK)), ("1,620", S("monob", 9.5, INK)),
                               ("81.0%", S("black", 11.5, PR)), ("380", S("monob", 9.5, INK)))):
    tb.cell(5, c, P(t_, st_, a="l" if c == 0 else "r"))
tb.finalize()
assert 2000 - 1620 == 380 and round(182 / 380 * 100) == 48
text(s, 7.95, 5.15, 1.75, 0.8, P("48%", S("black", 44, R, spc=-1.5)), wrap=False, check=False)
text(s, 9.75, 5.22, 2.78, 0.95, P("남은 380개 화면 중 182개가 장보기에 있다. 2027년 하반기 전환 스프린트에서 160개를 옮긴다.",
                                  S("reg", 11, INK), ls=1.35))
source(s, "주: 2026 Q3 말 기준. 채택률 = 몽글 화면 ÷ 전체 화면, 소수 첫째 자리 반올림.\n출처: 하늬소프트 디자인시스템팀 화면 인벤토리")

# ════════════════════════════════════════════════════════════════════
# 17 큰 숫자 — 26시간 (컬러 필드)
# ════════════════════════════════════════════════════════════════════
s = D.slide(LN["canvas"], notes="[M4 캔버스] 큰 숫자 + 누적 막대 장. 배경은 보라 컨테이너(EADDFF)입니다. 숫자는 300pt, 단위는 44pt로 "
            "크기를 대비시키고, 빨강 쿠키 배지에는 변화율 하나만 넣습니다. 아래 누적 가로 막대는 네이티브 차트라 데이터 편집으로 값을 바꿉니다.")
bg(s, PC)
text(s, ML, 0.7, 8, 0.22, P("TIME TO SHIP  ·  화면 1개를 출시하는 데 드는 시간", S("semi", 9, PD, spc=2)), wrap=False, check=False)
big = P([("26", S("black", 300, PD, spc=-12)), ("시간", S("bold", 44, PD, spc=-1))], ls=0.85)
w26 = text_fit_w([P("26", S("black", 300, PD, spc=-12))])
text(s, 0.45, 0.7, 7.3, 4.2, big, anchor="m", check=False)
bx = 0.45 + w26 + 0.15
blob(s, "cookie12", bx, 1.45, 0.72, fill=R, rot=0.2)
num_in(s, bx, 1.45, 1.3, 0.5, P("−48%", S("bold", 17, WHT, spc=-0.3), a="c"))
text(s, 7.75, 1.45, 4.78, 3.1, [P("50시간 걸리던 화면 하나가 이제 26시간이면 나온다.", S("bold", 24, PD, spc=-0.6), ls=1.22),
                               P("디자인 14→8, 핸드오프 6→1, 개발 22→13, QA 8→4시간. 가장 크게 준 단계는 핸드오프(−83%)다. "
                                 "디자인 파일과 코드가 같은 토큰 이름을 쓰게 됐기 때문이다.", S("reg", 12, P30), ls=1.45, sb=12)])
STG = [("디자인", (14, 8), PR), ("핸드오프", (6, 1), R), ("개발", (22, 13), T), ("QA", (8, 4), G)]
assert sum(v[1][0] for v in STG) == 50 and sum(v[1][1] for v in STG) == 26
SX, SY, SW, SH = 0.6, 4.95, 12.13, 1.55
SPL = (0.12, 0.04, 0.86, 0.92)
cd = CategoryChartData()
cd.categories = ["1.x · 2024 상반기", "2.0 · 2026 3분기"]
for nm, (a_, b_), _ in STG:
    cd.add_series(nm, (a_, b_), number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, E(SX), E(SY), E(SW), E(SH), cd).chart
chart_base(ch, 10, PD, plot_layout=SPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 50
axis_style(ch.category_axis, PD, 10, line=None, face="semi")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width, pl.overlap = 45, 100
for k, (nm, _, col) in enumerate(STG):
    sr = pl.series[k]
    fill_of(sr.format, col, line=PC, lw=1.5)
    d_ = sr.data_labels
    d_.show_value = True
    d_.position = XL_LABEL_POSITION.CENTER
    d_.number_format, d_.number_format_is_linked = "0", False
    d_.font.size = Pt(10)
    d_.font.bold = True
    d_.font.color.rgb = rgb(WHT)
chart_fonts(ch)
lx = SX + SPL[0] * SW
for nm, _, col in STG:
    blob(s, "circle", lx + 0.07, 4.81, 0.07, fill=col)
    wl = text_fit_w([P(nm, S("semi", 9, PD))])
    text(s, lx + 0.2, 4.7, wl + 0.1, 0.22, P(nm, S("semi", 9, PD)), wrap=False, check=False)
    lx += wl + 0.55
source(s, "주: 신규 화면 1개 기준 중앙값(시간). 1.x 표본 64건(2024 상반기), 2.0 표본 58건(2026 3분기).\n출처: 하늬소프트 제품 개발 리드타임 로그",
       y=6.62, color=P30)

# ════════════════════════════════════════════════════════════════════
# 18 로드맵 — 웨이브 진행 표시 타임라인 + 레인
# ════════════════════════════════════════════════════════════════════
s = body("2027년 말까지 화면 280개를 더 옮겨 채택률 95%에 닿고, 몽글을 외부에 공개한다", ch=4,
         notes="[M2 본문 · 헤드라인] 로드맵 장. 축은 머티리얼 웨이브 진행 표시 — 지난 구간은 진한 보라 물결, 남은 구간은 연보라 물결입니다. "
               "현재 분기 열만 연한 빨강 띠와 빨강 쿠키로 표시합니다. 레인의 필은 분기 열 폭(1.655in) 단위로 늘리거나 줄이세요.")
Q6 = ["2026 Q3", "2026 Q4", "2027 Q1", "2027 Q2", "2027 Q3", "2027 Q4"]
QX0, QW = 2.6, (CR - 2.6) / 6


def qx(i):
    return QX0 + (i + 0.5) * QW


rr(s, QX0 + QW + 0.04, 2.1, QW - 0.08, 4.35, 0.3, fill=E95)
for i, q in enumerate(Q6):
    text(s, qx(i) - 0.8, 2.18, 1.6, 0.22, P(q, S("semi", 10, INK), a="c"), wrap=False, check=False)
text(s, qx(1) - 0.8, 2.42, 1.6, 0.18, P("NOW", S("bold", 8, R, spc=2.4), a="c"), wrap=False, check=False)
AXY = 3.05
wave(s, qx(0), qx(1), AXY, 0.06, 0.3, PR, 3.5)
wave(s, qx(1), qx(5), AXY, 0.06, 0.3, P80, 3.5)
blob(s, "circle", qx(0), AXY, 0.11, fill=PR)
blob(s, "cookie12", qx(1), AXY, 0.3, fill=EC)
blob(s, "cookie12", qx(1), AXY, 0.19, fill=R)
for i in (2, 3, 4):
    box(s, qx(i) - 0.1, AXY - 0.1, 0.2, 0.2, fill=BG, line=PR, lw=1.5, shape="oval")
blob(s, "cookie12", qx(5), AXY, 0.21, fill=PR)
MS = [("채택률 81%", "화면 1,620개"), ("2.0 정식 출시", "컴포넌트 72 · 토큰 412"), ("토큰 파이프라인 v2", "피그마↔코드 자동 동기화"),
      ("웹 플랫폼 완성", "미디어·데이터 2종 · 3/3"), ("장보기 전환", "화면 160개"), ("채택률 95%", "화면 1,900개 · 외부 공개")]
for i, (t_, m_) in enumerate(MS):
    text(s, qx(i) - 0.78, 3.42, 1.56, 0.95, [P(t_, S("semi", 11, R if i == 1 else INK), a="c", ls=1.15),
                                             P(m_, S("reg", 9, NV), a="c", ls=1.25, sb=2)])
line(s, ML, 4.52, CR, 4.52, BOR, 0.75)
LANES = [("컴포넌트", [(1, 1, "2.0 정식 · 72개", PR, WHT, None), (2, 3, "웹 미디어·데이터 2종", PC, PD, None),
                       (4, 5, "3.0 셰이프 모핑 API 탐색", None, PR, PR)]),
         ("화면 전환", [(1, 3, "메신저·지도 화면 120개", TC, TD, None), (4, 5, "장보기 화면 160개", T, WHT, None)]),
         ("거버넌스", [(2, 4, "기여 모델 정착 · 월 1회 리뷰", GC, GD, None), (5, 5, "외부 공개", G, WHT, None)])]
assert 1620 + 120 + 160 == 1900
for k, (lname, bars) in enumerate(LANES):
    y = 4.68 + k * 0.6
    text(s, ML, y, 1.7, 0.42, P(lname, S("semi", 11, INK)), anchor="m", wrap=False, check=False)
    for (i0, i1, lab, fc, tcol, ln_) in bars:
        x = QX0 + i0 * QW + 0.05
        pill(s, x, y + 0.02, (i1 - i0 + 1) * QW - 0.1, 0.38, fc, lab, S("semi", 9.5, tcol), line=ln_, lw=1.0,
             a="l", inset=0.16, dash="dash" if ln_ else None)
source(s, "주: 화면 수는 2026 Q3 인벤토리 2,000개 기준. 1,620 + 120 + 160 = 1,900(95%), 나머지 100개는 2027년 중 종료 예정.\n"
          "출처: 하늬소프트 디자인시스템팀 2027 운영 계획(안)")

# ════════════════════════════════════════════════════════════════════
# 19 사이클 — 기여 5단계 (라운드캡 호)
# ════════════════════════════════════════════════════════════════════
s = body("기여는 다섯 단계를 돌아 배포되고, 제안부터 측정까지 중앙값 19일이 걸린다", ch=4,
         notes="[M2 본문 · 헤드라인] 사이클 다이어그램 장. 고리의 각 호 길이는 단계별 소요일에 비례합니다(빈틈 16° 제외 280°를 일수로 배분). "
               "가장 긴 단계(병목) 하나만 빨강으로 칠합니다. 일수를 바꾸면 build.py의 CYC 표만 고치면 호가 다시 계산됩니다.")
CYC = [("제안", 3, PR, "이슈 템플릿으로 문제·근거 제출"), ("검토", 4, T, "디자인·엔지니어 리뷰어 2인 승인"),
       ("빌드", 7, R, "피그마 + 3개 플랫폼 코드"), ("배포", 2, G, "릴리스 노트 · 마이그레이션 가이드"),
       ("측정", 3, P60, "채택 화면 수·버그 추적")]
assert sum(c[1] for c in CYC) == 19
CCX, CCY, CRR, GAP = 4.15, 4.08, 1.38, 16
a = GAP / 2
for nm, d_, col, desc in CYC:
    span_ = (360 - GAP * len(CYC)) * d_ / 19
    arcseg(s, CCX, CCY, CRR, a, a + span_, col, 16)
    m = math.radians(a + span_ / 2)
    sx_, cy_ = math.sin(m), math.cos(m)
    lx, ly = CCX + 1.95 * sx_, CCY - 1.95 * cy_
    lw_ = 1.5
    if sx_ > 0.35:
        bx_, al = lx - 0.05, "l"
    elif sx_ < -0.35:
        bx_, al = lx - lw_ + 0.05, "r"
    else:
        bx_, al = lx - lw_ / 2, "c"
    text(s, bx_, ly - 0.32, lw_, 0.64, [P([(nm, S("bold", 13, R if col == R else INK)), (f"  {d_}일", S("semi", 10, col if col != P60 else PR))], a=al),
                                        P(desc, S("reg", 9, NV), a=al, ls=1.25, sb=2)], anchor="m")
    a += span_ + GAP
num_in(s, CCX, CCY - 0.12, 2.0, 0.9, P([("19", S("black", 66, INK, spc=-2)), ("일", S("bold", 20, INK))], a="c"))
text(s, CCX - 1.0, CCY + 0.42, 2.0, 0.4, [P("제안 → 측정", S("semi", 8.5, OUT, spc=0.6), a="c"), P("중앙값", S("semi", 8.5, OUT, spc=0.6), a="c")])
RX = 8.35
text(s, RX, 2.15, 4.0, 0.2, P("2026 Q3  ·  기여 41건", S("semi", 8.5, PR, spc=1.6)), wrap=False, check=False)
seg = [("승인", 29, G, WHT), ("보류", 8, N70, INK), ("반려", 4, T, WHT)]
assert sum(x[1] for x in seg) == 41 and round(18 / 29 * 100) == 62 and round(7 / 19 * 100) == 37
tw, xx = CR - RX - 0.12, RX
for nm, v, col, tcol in seg:
    w_ = tw * v / 41
    pill(s, xx, 2.48, w_, 0.4, col)
    text(s, xx, 2.95, max(w_, 0.6), 0.2, P(f"{nm} {v}", S("semi", 9, INK)), wrap=False, check=False)
    xx += w_ + 0.06
text(s, RX, 3.4, 2.1, 0.95, P("37%", S("black", 54, R, spc=-2)), wrap=False, check=False)
text(s, 10.45, 3.62, 2.08, 0.6, [P("빌드 7일 ÷ 전체 19일", S("semi", 10, INK)), P("가장 긴 단계", S("reg", 9, NV), sb=2)])
line(s, RX, 4.55, CR, 4.55, BOR, 0.75)
text(s, RX, 4.65, CR - RX, 0.75, [P("검토자 2명 → 4명", S("semi", 12, INK)),
                                  P("2027 Q1부터 검토 4일을 2일로 줄여 전체 19일을 17일로 당긴다.", S("reg", 10, NV), ls=1.35, sb=3)])
line(s, RX, 5.5, CR, 5.5, BOR, 0.75)
text(s, RX, 5.6, CR - RX, 0.75, [P("승인 29건 중 18건이 제품팀에서 왔다", S("semi", 12, INK)),
                                 P("디자인시스템팀 밖에서 온 기여가 62%다.", S("reg", 10, NV), ls=1.35, sb=3)])
source(s, "주: 소요일은 영업일 중앙값, 2026 Q3 승인 기여 29건 기준.\n출처: 몽글 기여 트래커(2026.07–09)", w=7.2)

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 쿠키 리플
# ════════════════════════════════════════════════════════════════════
s = D.slide(LN["canvas"], notes="[M4 캔버스 · 마무리] 시그니처 쿠키를 동심원 리플로 변주한 포스터 장. 바깥에서 안쪽으로 보라 톤이 50→90으로 밝아지고 "
            "중심에 빨강 쿠키 하나를 둡니다. 왼쪽 문장과 연락처만 바꾸고 리플은 그대로 둡니다.")
bg(s, PR)
RCX, RCY = 10.1, 4.55
for k, (rad, col) in enumerate(((5.6, "7F67BE"), (4.65, "9A82DB"), (3.7, "B69DF8"), (2.75, "D0BCFF"), (1.8, "EADDFF"))):
    blob(s, "cookie12", RCX, RCY, rad, fill=col, rot=k * 0.13)
blob(s, "cookie12", RCX, RCY, 0.85, fill=R, rot=0.65)
text(s, ML, 0.8, 6, 0.25, P("MONGLE 2.0  ·  2026.12.03", S("semi", 10, PC, spc=2.4)), wrap=False, check=False)
st = S("xbold", 64, WHT, spc=-2.4)
text(s, ML, 1.9, 5.6, 2.6, [P("형태가 먼저", st, ls=1.06), P("말하게 하자.", st, ls=1.06)], check=False)
for i, (k, v) in enumerate((("문서", "mongle.hanui.example"), ("채널", "#mongle-help"), ("문의", "디자인시스템팀 · 정하린"))):
    y = 5.15 + i * 0.4
    text(s, ML, y, 0.7, 0.26, P(k, S("semi", 9, PC, spc=1.4)), wrap=False, check=False)
    text(s, ML + 0.75, y - 0.02, 3.6, 0.3, P(v, S("med", 13, WHT)), wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved slides:", len(D.prs.slides))
for w in WARN:
    print("WARN", w)
