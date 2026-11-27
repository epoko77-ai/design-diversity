# -*- coding: utf-8 -*-
"""ppt-kula-minimalist-keynote — renewal v5 네이티브 템플릿 (20장).
장르: 가상 수면 웰니스 브랜드 '온숨(ONSUM)'의 브랜드 소개 + 시리즈 A 투자 유치 키노트.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ─────────────────
SAND, WHITE, INK, MUTE, CLAY, DL = "EDE8E0", "FFFFFF", "4A4540", "8C857C", "B79B86", "D3CABF"
SAND_LT, SAND_DK = "F5F1EB", "E2DBD0"          # 샌드 틴트/셰이드
TONE1, TONE2 = "E4D9CD", "DCCFC2"               # 샌드↔clay 듀오톤 중간 단계
CLAY_LT, CLAY_DK = "CDB8A8", "9C806C"           # clay 틴트/셰이드
INK_LT, INK_DK, INK_WM = "5E5852", "3E3A36", "56504A"   # 잉크 틴트/셰이드/톤온톤 워드마크
MUTE_LT = "ADA59B"                               # 다크 배경용 캡션

THEME = {
    "name": "Kula Minimalist Keynote",
    "colors": {"dk1": INK, "lt1": WHITE, "dk2": MUTE, "lt2": SAND, "accent1": CLAY, "accent2": MUTE,
               "accent3": DL, "accent4": CLAY_DK, "accent5": TONE2, "accent6": INK_LT,
               "hlink": CLAY_DK, "folHlink": MUTE},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 폰트 ───────────────────────────────────────────────────────────────
F_DISP = face("plusjakartasans", 600)   # 제목·강조 (한글 = Pretendard SemiBold)
F_LIGHT = face("plusjakartasans", 300)  # 거대 숫자·워드마크·인용 (한글 = Pretendard Light)
F_REG = face("plusjakartasans", 400)
F_MED = face("plusjakartasans", 500)
F_LBL = face("hankengrotesk", 600)      # 넓게 띄운 대문자 라벨
F_CAP = face("hankengrotesk", 500)      # 도록 캡션
F_CAPR = face("hankengrotesk", 400)     # 각주

# ── 그리드: 여백 0.75in(72px@1280), 12열, 거터 0.3in ─────────────────────
ML, MR, CW, GUT = 0.75, 12.583, 11.833, 0.3
COLW = (CW - 11 * GUT) / 12
SW, SH = 13.333, 7.5


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ─────────────────────────────────────────────────────────
T_TITLE = S(F_DISP, 34, INK, spc=-1.0)
T_LBL = S(F_LBL, 11, CLAY, spc=1.8)
T_LBLI = S(F_LBL, 11, INK, spc=1.8)
T_CAP = S(F_CAP, 12, MUTE, spc=0.2)
T_CAPB = S(F_DISP, 12, INK)
T_BODY = S(F_REG, 16, INK)
T_B14 = S(F_REG, 14, INK)
T_SM = S(F_REG, 12, MUTE)
T_H3 = S(F_DISP, 18, INK, spc=-0.3)
T_FN = S(F_CAPR, 9, MUTE)
T_FOOT = S(F_CAP, 10, MUTE, spc=1.0)

D = Deck(THEME)
D.prs.core_properties.title = "Kula 미니멀리스트 키노트 — 브랜드·투자 키노트 템플릿"
D.prs.core_properties.author = "design-diversity"

# 테마 폰트: 라틴 = Plus Jakarta Sans, 한글(ea·Hang) = Pretendard  (kit 제안: Deck에 latin/ea 분리 옵션)
_tp = D.prs.slide_master.part.part_related_by(RT.THEME)
_root = etree.fromstring(_tp.blob)
_ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
for _kind, _lat in (("majorFont", "Plus Jakarta Sans SemiBold"), ("minorFont", "Plus Jakarta Sans")):
    _root.find(".//a:fontScheme/a:" + _kind + "/a:latin", _ns).set("typeface", _lat)
_tp._blob = etree.tostring(_root, xml_declaration=True, encoding="UTF-8", standalone=True)

L_COVER, L_DARK, L_DIV, L_BODY, L_SHOW = "Kula 01 표지", "Kula 02 다크 스테이트먼트", "Kula 03 간지", "Kula 04 본문", "Kula 05 쇼피스"
D.keep_layouts({0: L_COVER, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_SHOW})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1400")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


bg(D.prs.slide_master, SAND)
# 01 표지
lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 5.96, 7.6, 0.62, 34, F_DISP, INK,
                  spc=-1.0, ls=1.05, prompt="한 문장 브랜드 선언 (1줄)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 6.6, 7.6, 0.3, 12, F_REG, MUTE,
                  ls=1.2, prompt="무엇을 하는 회사인지 · 이 문서의 목적")
# 02 다크 스테이트먼트 — 제목 외 플레이스홀더 제거
lo = D.layouts[L_DARK]
for p in list(lo.placeholders):
    if p.placeholder_format.type not in (PP_PLACEHOLDER.TITLE,):
        p._element.getparent().remove(p._element)
bg(lo, INK)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 2.05, 8.6, 1.85, 40, F_LIGHT, SAND, spc=-1.0, ls=1.3,
                  prompt="인용 또는 한 문장 (2줄 이내)")
# 03 간지
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 1.25, 1.5, 6.4, 0.85, 44, F_DISP, INK, spc=-1.5, ls=1.05,
                  prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 1.25, 2.5, 4.9, 0.85, 15, F_REG, INK_LT, ls=1.45,
                  prompt="섹션의 결론 한 문장")
# 04 본문
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.92, CW, 0.66, 34, F_DISP, INK, spc=-1.0, ls=1.08,
                  prompt="결론을 한 문장으로 (1줄)")

# 레이아웃 크롬 (스크래치에서 만들어 이동)
sc = D.scratch()
FOOT = "ONSUM — BRAND BOOK & SERIES A · 2026"
for lname, col, pcol in ((L_BODY, MUTE, INK), (L_SHOW, MUTE, INK), (L_DIV, MUTE, INK), (L_DARK, MUTE_LT, SAND)):
    D.move_to_layout(text(sc, ML, 6.82, 6, 0.2, P(FOOT, S(F_CAP, 10, col, spc=1.0)), wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.82, 0.6, 0.2, S(F_CAP, 10, pcol, spc=0.4)), lname)


# ── 공용 헬퍼 ───────────────────────────────────────────────────────────
def frame(s, x, y, w, h, stops, angle=90, r=0.25):
    """둥근 이미지 프레임(반경 20~24px) + 듀오톤 톤 필드."""
    b = box(s, x, y, w, h, fill=SAND, shape="round", adj=[min(0.5, r / min(w, h))])
    set_fill(b, grad=stops, angle=angle)
    return b


def card(s, x, y, w, h, fill=WHITE, r=0.167):
    return box(s, x, y, w, h, fill=fill, shape="round", adj=[min(0.5, r / min(w, h))])


def oval(s, cx_, cy_, r, fill=None, line=None, lw=0.75):
    return box(s, cx_ - r, cy_ - r, 2 * r, 2 * r, fill=fill, line=line, lw=lw, shape="oval")


def rings(s, x0, y0, r, n=6, line_c=WHITE, la=(0.8, 0.15), glow=WHITE, glow_a=0.5, core=None, core_r=0.0,
          lw=0.75, core_grad=None):
    """시그니처 모티프 '숨결 링' — 방사형 글로 + 바깥으로 갈수록 옅어지는 동심원 + 코어."""
    if glow:
        g = oval(s, x0, y0, r, fill=SAND)
        set_fill(g, grad=[(0, glow, glow_a), (0.55, glow, glow_a * 0.35), (1, glow, 0.0)], kind="circle")
    for k in range(1, n + 1):
        rk = r * (k / n) ** 0.85
        o = oval(s, x0, y0, rk, line=line_c, lw=lw)
        a = la[0] + (la[1] - la[0]) * (k - 1) / max(1, n - 1)
        line_alpha(o, a)
    if core:
        c = oval(s, x0, y0, core_r, fill=core)
        if core_grad:
            set_fill(c, grad=core_grad, kind="circle")
    return


def label(s, x, y, t, st=T_LBL, w=6.0, a="l"):
    text(s, x, y, w, 0.22, P(t, st, a=a), wrap=False, check=False)


def foot(s, t, y=6.4, w=None, h=0.36):
    text(s, ML, y, w or CW, h, P(t, T_FN, ls=1.3))


def body(title, lbl, notes, bgc=None, title_w=None):
    s = D.slide(L_BODY, notes)
    if bgc:
        bg(s, bgc)
    tw = title_w or CW
    if title_w:
        t_ = s.shapes.title
        t_.left, t_.top, t_.width, t_.height = E(ML), E(0.92), E(tw), E(0.66)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.08))
    _check_fit(P(title, T_TITLE, ls=1.08), tw, 0.66, label="title")
    label(s, ML, 0.62, lbl)
    return s


def num(big, unit, size, usize, color=INK, ucolor=MUTE, spc=-2.0, a="l", ls=0.9, uface=F_REG):
    return P([(big, S(F_LIGHT, size, color, spc=spc)), (unit, S(uface, usize, ucolor))], a=a, ls=ls)


def style_chart_text(ch):
    chart_fonts(ch, ea="Pretendard", latin="Plus Jakarta Sans")


# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(L_COVER, notes="[Kula 01 표지] 화면의 60%를 차지하는 둥근 이미지 프레임이 표지의 주인공입니다. 프레임 안 워드마크(onsum)와 숨결 링은 도형이므로 브랜드명만 바꾸고 링 위치는 그대로 두세요. 제목·부제는 플레이스홀더, 우하단 메타 3칸은 회사·일자·라운드.")
frame(s, ML, 0.75, CW, 4.95, [(0, SAND_LT), (0.42, TONE1), (1, CLAY)], angle=12)
rings(s, 9.95, 3.2, 2.05, n=6, glow=WHITE, glow_a=0.6, la=(0.9, 0.2), core=WHITE, core_r=0.42,
      core_grad=[(0, WHITE, 0.95), (1, WHITE, 0.55)])
label(s, 1.15, 1.12, "ONSUM  ·  SLEEP RITUAL COMPANY", T_LBLI)
text(s, 0.98, 2.55, 8.2, 3.0, P("onsum", S(F_LIGHT, 170, INK, spc=-7), ls=0.9), check=False)
text(s, 9.9, 5.08, 2.35, 0.46, [P("NIGHT RITUAL KIT", S(F_LBL, 9, WHITE, spc=1.6), a="r"),
                                 P("노을 디퓨저 · 밤결 블렌드", S(F_MED, 11, WHITE), a="r")], check=False)
fill_tf(s.shapes.title.text_frame, P("숨을 고르면, 잠이 온다", S(F_DISP, 34, INK, spc=-1.0), ls=1.05))
fill_tf(s.placeholders[1].text_frame, P("잠들기 20분 전을 디자인하는 수면 리추얼 브랜드 — 브랜드 소개와 시리즈 A 투자 제안", S(F_REG, 12, MUTE)))
for i, (k, v, x, w) in enumerate((("COMPANY", "온숨 주식회사", 8.62, 1.5), ("DATE", "2026.09", 10.32, 1.0),
                                   ("ROUND", "Series A", 11.52, 1.06))):
    if i:
        line(s, x - 0.16, 6.02, x - 0.16, 6.6, DL, 0.75)
    text(s, x, 6.02, w, 0.2, P(k, S(F_LBL, 9, MUTE, spc=1.4)), wrap=False, check=False)
    text(s, x, 6.27, w, 0.3, P(v, S(F_MED, 13, INK)), wrap=False)

# ═════════════════════════ 02 목차 ═════════════════════════
s = body("세 장으로 읽는 온숨", "CONTENTS",
         "[Kula 04 본문 · 목차] 장 번호(Light 40pt clay) + 장 제목 22pt + 포함 내용 + 쪽 범위. 행은 헤어라인으로만 나누고 카드로 감싸지 않습니다. 오른쪽 세로 프레임은 덱의 무드 컷 — 숨결 링 위치만 조정해 재사용하세요.",
         title_w=span(7))
rows = (("01", "왜 지금, 잠인가", "잠들지 못하는 38%, 3.56조 원으로 커진 시장, 아직 비어 있는 자리", "p.03–06"),
        ("02", "온숨이 만드는 밤", "네 가지 물건과 20분 리추얼, 8주 만에 11분 줄어든 입면 시간", "p.07–12"),
        ("03", "성장의 근거와 다음 단계", "매출·잔존·단위 경제, 2028 로드맵, 시리즈 A 120억 원", "p.13–20"))
y0, rh = 2.15, 1.38
for i, (n_, t, d, pg) in enumerate(rows):
    y = y0 + i * rh
    line(s, ML, y, ML + span(7), y, DL, 0.75)
    text(s, ML, y + 0.2, 1.0, 0.72, P(n_, S(F_LIGHT, 40, CLAY, spc=-1.5), ls=0.95), check=False)
    text(s, 1.95, y + 0.24, 4.4, 0.42, P(t, S(F_DISP, 22, INK, spc=-0.5)))
    text(s, 1.95, y + 0.72, 4.3, 0.64, P(d, S(F_REG, 13, MUTE), ls=1.35))
    text(s, ML + span(7) - 1.2, y + 0.3, 1.2, 0.25, P(pg, S(F_CAP, 12, MUTE), a="r"), wrap=False)
line(s, ML, y0 + 3 * rh, ML + span(7), y0 + 3 * rh, DL, 0.75)
fx = cx(8)
frame(s, fx, 0.75, span(4), 5.85, [(0, SAND_LT), (0.5, TONE1), (1, CLAY)], angle=90)
rings(s, fx + span(4) / 2, 4.75, 1.55, n=5, glow=WHITE, glow_a=0.55, la=(0.9, 0.2), core=WHITE, core_r=0.3,
      core_grad=[(0, WHITE, 0.95), (1, WHITE, 0.6)])
label(s, fx + 0.3, 1.05, "20 PAGES  ·  3 CHAPTERS", S(F_LBL, 9, INK, spc=1.6), w=3.0)
label(s, fx + 0.3, 6.18, "2026 BRAND BOOK", S(F_LBL, 9, WHITE, spc=1.6), w=2.0)

# ═════════════════════════ 03 큰 숫자 — 문제 ═════════════════════════
s = D.slide(L_SHOW, notes="[Kula 05 쇼피스 · 큰 숫자] 300pt Light 숫자 하나가 슬라이드를 지배하고, 오른쪽에 그 숫자의 의미를 28pt 세 줄로 씁니다. 하단 분포 막대는 숫자의 근거(합계 100%)이므로 구간 폭을 비율대로 다시 계산하세요. 숫자 옆 캡션은 9~12pt로 작게 — 크기 대비가 이 원형의 핵심입니다.")
bg(s, WHITE)
label(s, ML, 0.62, "THE PROBLEM")
text(s, 0.52, 0.95, 7.3, 4.1, num("38", "%", 300, 110, INK, CLAY, spc=-14, ls=0.82, uface=F_LIGHT), check=False)
text(s, cx(7), 1.6, span(5), 1.78, P("성인 열 명 중 네 명은\n잠들기까지 30분 넘게\n뒤척인다.", S(F_DISP, 28, INK, spc=-0.8), ls=1.22))
text(s, cx(7), 3.45, span(5), 0.85, P("수면 문제는 잠든 뒤가 아니라 잠들기 전 30분에서 시작된다. 온숨이 이 구간만 다루는 이유다.", S(F_REG, 14, MUTE), ls=1.45))
dist = ((21, "10분 이내", SAND_DK), (41, "10–30분", DL), (27, "30–60분", CLAY), (11, "60분 이상", CLAY_DK))
gap = 0.06
Wd = CW - gap * 3
x = ML
xs = []
for p_, nm, col in dist:
    w = Wd * p_ / 100
    box(s, x, 5.42, w, 0.3, fill=col, shape="round", adj=[0.5])
    text(s, x, 5.04, max(w, 1.3), 0.3, P([(f"{p_}%  ", S(F_DISP, 14, INK)), (nm, S(F_CAP, 11, MUTE))]), wrap=False)
    xs.append((x, w))
    x += w + gap
bx0, bx1 = xs[2][0], xs[3][0] + xs[3][1]
line(s, bx0, 5.86, bx1, 5.86, CLAY, 0.75)
line(s, bx0, 5.78, bx0, 5.86, CLAY, 0.75)
line(s, bx1, 5.78, bx1, 5.86, CLAY, 0.75)
text(s, bx0, 5.92, bx1 - bx0, 0.24, P("30분 이상 = 38%", S(F_DISP, 11, CLAY), a="c"), wrap=False)
foot(s, "출처: 온숨 수면 실태 조사 2026(가상), 전국 성인 2,000명 온라인 설문, 2026.03. 입면 시간 = 잠자리에 누운 뒤 잠들기까지 걸린 시간(자기 응답). 구간 합계 100%.", y=6.36)

# ═════════════════════════ 04 간지 01 ═════════════════════════
def divider(no, title, sub, chap, dark=False, variant=0, notes=""):
    s = D.slide(L_DIV, notes)
    if dark:
        frame(s, ML, 0.75, CW, 5.85, [(0, INK_DK), (1, INK_LT)], angle=135)
    elif variant == 2:
        frame(s, ML, 0.75, CW, 5.85, [(0, SAND_LT), (0.55, TONE1), (1, CLAY_LT)], angle=90)
    else:
        frame(s, ML, 0.75, CW, 5.85, [(0, SAND_LT), (0.5, TONE2), (1, CLAY)], angle=0)
    if dark:
        rings(s, 9.45, 3.675, 2.45, n=7, line_c=SAND, la=(0.55, 0.08), glow=CLAY, glow_a=0.55, core=CLAY, core_r=0.5,
              core_grad=[(0, SAND, 0.9), (1, CLAY, 0.9)])
    elif variant == 2:
        for (gx, gr) in ((7.25, 0.72), (8.95, 1.08), (10.85, 1.52)):
            rings(s, gx, 6.2 - gr, gr, n=5, glow=WHITE, glow_a=0.55, la=(0.95, 0.25), core=WHITE, core_r=gr * 0.2,
                  core_grad=[(0, WHITE, 0.95), (1, WHITE, 0.6)])
    else:
        rings(s, 9.55, 3.675, 2.45, n=7, glow=WHITE, glow_a=0.6, la=(0.9, 0.18), core=WHITE, core_r=0.5,
              core_grad=[(0, WHITE, 0.95), (1, WHITE, 0.55)])
    tc = SAND if dark else INK
    label(s, 1.25, 1.12, chap, S(F_LBL, 11, CLAY if dark else INK, spc=1.8))
    text(s, 0.98, 3.05, 5.6, 3.55, P(no, S(F_LIGHT, 230, CLAY, spc=-10), ls=0.82), check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S(F_DISP, 44, tc, spc=-1.5), ls=1.05))
    _check_fit(P(title, S(F_DISP, 44, tc, spc=-1.5), ls=1.05), 6.4, 0.85, label="div title")
    fill_tf(s.placeholders[1].text_frame, P(sub, S(F_REG, 15, DL if dark else INK_LT), ls=1.45))
    _check_fit(P(sub, S(F_REG, 15, INK), ls=1.45), 4.9, 0.85, label="div sub")
    return s


divider("01", "왜 지금, 잠인가", "잠들지 못하는 사람은 늘었고, 그들이 돈을 쓰는 방식이 바뀌었다.", "CHAPTER 01  ·  p.03–06",
        notes="[Kula 03 간지 · 라이트] 여백 안쪽을 거의 다 채우는 듀오톤 프레임 + 숨결 링 + 230pt 장 번호. 제목·결론은 플레이스홀더. 장마다 프레임 변주(라이트/다크/성장 링)를 바꿔 리듬을 만드세요.")

# ═════════════════════════ 05 히어로 막대 차트 ═════════════════════════
s = body("수면 웰니스 시장은 5년간 매년 14.6%씩 자랐다", "MARKET",
         "[Kula 04 본문 · 히어로 차트] 전폭 네이티브 막대. 기본 막대 #D3CABF, 결론 막대 1개만 clay. CAGR 점선·알약 라벨·숨결 링은 bar_geom 좌표로 얹은 도형이니 값이 바뀌면 함께 옮기세요. 콜아웃 카드는 1개만.")
cats = ["2021", "2022", "2023", "2024", "2025", "2026E"]
vals = [1.80, 2.08, 2.37, 2.71, 3.10, 3.56]
CX, CY, CWd, CH = ML, 1.9, CW, 4.4
PL = (0.0, 0.17, 1.0, 0.72)
VMAX, GAPW = 4.4, 67
cd = CategoryChartData(); cd.categories = cats; cd.add_series("시장 규모(조 원)", vals, number_format='0.00')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 12, MUTE, face=F_REG, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMAX; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MUTE, 12, line=MUTE, face=F_REG)
pl = ch.plots[0]; pl.gap_width = GAPW; ser = pl.series[0]; fill_of(ser.format, DL)
fill_of(ser.points[5].format, CLAY)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '0.00'; dl.number_format_is_linked = False
dl.font.size = Pt(14); dl.font.color.rgb = rgb(INK); dl.font.name = "Plus Jakarta Sans SemiBold"
style_chart_text(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 6, GAPW, VMAX)
rings(s, cc(5), vy(3.56) - 0.19, 0.62, n=4, line_c=CLAY, la=(0.55, 0.15), glow=CLAY, glow_a=0.22)
x0, y0_, x1, y1_ = cc(0), vy(1.80) - 0.58, cc(5), vy(3.56) - 0.9
line(s, x0, y0_, x1, y1_, CLAY, 1.0, dash="dash")
oval(s, x0, y0_, 0.05, fill=CLAY)
mx, my = (x0 + x1) / 2, (y0_ + y1_) / 2
box(s, mx - 0.8, my - 0.17, 1.6, 0.34, fill=WHITE, shape="round", adj=[0.5],
    paras=P([("CAGR ", S(F_LBL, 10, CLAY, spc=1.2)), ("14.6%", S(F_DISP, 13, INK))], a="c"), inset=0.04, inset_tb=0.0)
card(s, ML, 1.95, 3.9, 1.35)
label(s, ML + 0.25, 2.15, "WHY NOW", S(F_LBL, 10, CLAY, spc=1.6))
text(s, ML + 0.25, 2.45, 3.45, 0.7, P("성장분의 52%는 30대가 ‘잠드는 경험’에 쓴 돈에서 나왔다.", S(F_MED, 15, INK), ls=1.3))
foot(s, "단위: 조 원, 2026E는 추정. CAGR 2021–2026E = (3.56 ÷ 1.80)^(1/5) − 1 = 14.6%. 출처: 온숨 리서치팀 추정(가상) — 수면 보조 기기·침구·향·디지털 수면 서비스 합산.")

# ═════════════════════════ 06 포지셔닝 매트릭스 ═════════════════════════
s = body("효과와 습관, 둘 다 잡은 선택지는 아직 없다", "LANDSCAPE",
         "[Kula 04 본문 · 2×2 매트릭스] 0.75pt 더스티 십자축, 우상단 사분면만 옅은 샌드. 점은 0.16in 더스티 원, 자사 1개만 clay + 숨결 링. 점 좌표는 x(v)·y(p) 식으로 계산했으니 값이 바뀌면 같은 식으로 옮기고, 라벨은 축선과 겹치지 않는 쪽에 둡니다.", bgc=WHITE)
PX0, PX1, PY0, PY1 = 1.35, 8.3, 2.0, 6.0
X_ = lambda v: PX0 + (v - 1) / 4 * (PX1 - PX0)
Y_ = lambda p_: PY1 - p_ / 100 * (PY1 - PY0)
box(s, X_(3), PY0, PX1 - X_(3), Y_(50) - PY0, fill=SAND_LT)
line(s, X_(3), PY0, X_(3), PY1, MUTE, 0.75)
line(s, PX0, Y_(50), PX1, Y_(50), MUTE, 0.75)
line(s, PX0, PY1, PX1, PY1, DL, 0.75)
line(s, PX0, PY0, PX0, PY1, DL, 0.75)
QS = S(F_CAP, 11, MUTE)
text(s, PX0 + 0.12, PY0 + 0.1, 3.2, 0.22, P("습관은 남지만 체감이 약하다", QS), wrap=False)
text(s, PX1 - 3.3, PY0 + 0.1, 3.18, 0.22, P("효과와 습관이 함께 간다", S(F_CAP, 11, CLAY), a="r"), wrap=False)
text(s, PX0 + 0.12, PY1 - 0.32, 3.0, 0.22, P("둘 다 약하다", QS), wrap=False)
text(s, PX1 - 3.3, PY1 - 0.32, 3.18, 0.22, P("효과는 크지만 오래 못 간다", QS, a="r"), wrap=False)
text(s, PX0, PY1 + 0.08, 0.6, 0.2, P("1점", S(F_CAP, 10, MUTE)), wrap=False)
text(s, PX1 - 2.6, PY1 + 0.08, 2.6, 0.2, P("효과 체감 (5점 척도)  5점", S(F_CAP, 10, MUTE), a="r"), wrap=False)
text(s, ML - 1.25, (PY0 + PY1) / 2 - 0.12, 3.0, 0.24, P("3개월 지속 사용률 (0–100%)", S(F_CAP, 10, MUTE), a="c"), rot=270, wrap=False)
pts = (("수면 보조제", 4.2, 22, "r"), ("명상 앱", 2.9, 18, "l"), ("수면 추적 앱", 2.2, 33, "l"),
       ("아로마 단품", 2.5, 42, "l"), ("숙면 가전", 3.5, 45, "r"), ("프리미엄 침구", 2.7, 61, "l"))
for nm, v, p_, side in pts:
    x, y = X_(v), Y_(p_)
    oval(s, x, y, 0.08, fill=MUTE)
    st_ = P([(nm, S(F_MED, 12, INK)), (f"  {v:.1f} · {p_}%", S(F_CAP, 10, MUTE))], a="r" if side == "l" else "l")
    if side == "r":
        text(s, x + 0.14, y - 0.12, 2.0, 0.24, st_, wrap=False)
    else:
        text(s, x - 2.14, y - 0.12, 2.0, 0.24, st_, wrap=False)
ox, oy = X_(4.0), Y_(77)
rings(s, ox, oy, 0.5, n=4, line_c=CLAY, la=(0.7, 0.18), glow=CLAY, glow_a=0.25)
oval(s, ox, oy, 0.09, fill=CLAY)
text(s, ox - 2.25, oy - 0.27, 1.65, 0.56, [P("온숨 리추얼", S(F_DISP, 14, INK), a="r"),
                                          P("4.0점 · 77%", S(F_DISP, 11, CLAY), a="r")])
rx = cx(9)
label(s, rx, 2.0, "READING")
text(s, rx, 2.35, span(3), 3.5, [
    P("수면 보조제는 체감 4.2점으로 가장 강하지만, 3개월 뒤에는 22%만 계속 쓴다.", T_B14, ls=1.45, sa=10),
    P("침구와 가전은 오래 남지만 매일 밤 잠들 준비를 돕지는 않는다.", T_B14, ls=1.45, sa=10),
    P([("온숨은 체감 4.0점, 3개월 지속률 77%로 ", T_B14), ("오른쪽 위에 홀로 있다.", S(F_DISP, 14, CLAY))], ls=1.45)])
foot(s, "주: 카테고리별 이용 경험자 n=2,000. 효과 체감 = 5점 척도 평균, 지속률 = 첫 구매 후 3개월 시점 계속 사용 비율. 온숨은 2025 상반기 가입 코호트(n=6,240) 결제 유지 기준(p.11). 출처: 온숨 수면 실태 조사 2026(가상).")

# ═════════════════════════ 07 간지 02 (다크) ═════════════════════════
divider("02", "온숨이 만드는 밤", "네 가지 물건과 20분의 리추얼이 하루의 끝을 바꾼다.", "CHAPTER 02  ·  p.07–12", dark=True,
        notes="[Kula 03 간지 · 다크 프레임] 잉크 톤 프레임 + clay 글로 숨결 링. 제목은 샌드, 결론은 연한 더스티로 바꿔 씁니다(플레이스홀더 기본색은 잉크). 다크 간지는 덱에 1장만 — 리듬용입니다.")

# ═════════════════════════ 08 제품 룩북 갤러리 ═════════════════════════
s = body("네 가지 물건이 하나의 밤을 만든다", "THE RITUAL KIT",
         "[Kula 04 본문 · 룩북 갤러리] 6:6 모듈 위에 둥근 프레임 4개(큰 1 + 가로 1 + 작은 2), 캡션은 프레임 아래 +0.07in에 12pt 도록체. 프레임 안 제품 실루엣은 네이티브 도형(그라디언트·투명도)이라 색·크기를 바로 바꿀 수 있습니다. 실제 사진이 있으면 프레임을 사진으로 교체하세요.")
# A 디퓨저
ax, ay, aw, ah = ML, 1.95, span(6), 4.15
frame(s, ax, ay, aw, ah, [(0, SAND_LT), (0.6, TONE1), (1, CLAY_LT)], angle=90)
dcx = ax + aw / 2
rings(s, dcx, 3.3, 1.25, n=5, glow=WHITE, glow_a=0.75, la=(0.95, 0.25))
g = box(s, dcx - 1.1, 5.48, 2.2, 0.2, fill=CLAY, shape="oval"); set_fill(g, CLAY, alpha=0.28)
bd = box(s, dcx - 0.6, 3.3, 1.2, 2.28, fill=WHITE, shape="round", adj=[0.5])
set_fill(bd, grad=[(0, WHITE), (0.45, SAND_LT), (1, TONE1)], angle=90)
wnd = box(s, dcx - 0.32, 3.55, 0.64, 0.64, fill=WHITE, shape="oval")
set_fill(wnd, grad=[(0, WHITE, 1.0), (1, "F3E6D8", 0.9)], kind="circle")
label(s, ax + 0.3, ay + ah - 0.42, "NO. 01 — DIFFUSER", S(F_LBL, 9, INK, spc=1.6), w=3)
label(s, ax + aw - 2.3, ay + ah - 0.42, "2700K → 1800K", S(F_LBL, 9, INK, spc=1.2), w=2.0, a="r")
text(s, ax, ay + ah + 0.07, aw, 0.24, P([("노을 디퓨저  ", T_CAPB), ("20분간 어두워지는 조명형 디퓨저 · 189,000원", T_CAP)]), wrap=False)
# B 필로우 미스트
bx, by, bw_, bh = cx(6), 1.95, span(6), 1.85
frame(s, bx, by, bw_, bh, [(0, TONE1), (1, SAND_LT)], angle=0)
for j in range(14):
    m = min(4, int(round(j * 0.42)))
    off = 0.08 if j % 2 else 0.0
    for k in range(-m, m + 1):
        dy = 2.7 + k * 0.16 + off
        if dy < 2.08 or dy > 3.36:
            continue
        dx = bx + bw_ - 1.62 - j * 0.24
        o = oval(s, dx, dy, 0.018 + 0.0028 * j, fill=CLAY)
        set_fill(o, CLAY, alpha=max(0.1, 0.8 - j * 0.052))
bb = box(s, bx + bw_ - 1.45, 2.78, 0.7, 0.86, fill=WHITE, shape="round", adj=[0.2])
set_fill(bb, grad=[(0, WHITE), (1, TONE1)], angle=90)
box(s, bx + bw_ - 1.32, 2.57, 0.44, 0.23, fill=CLAY_DK, shape="round", adj=[0.3])
label(s, bx + 0.3, by + bh - 0.38, "NO. 02 — PILLOW MIST", S(F_LBL, 9, INK, spc=1.6), w=3)
text(s, bx, by + bh + 0.07, bw_, 0.24, P([("고요 필로우 미스트  ", T_CAPB), ("베개에 두 번, 라벤더·편백 · 32,000원", T_CAP)]), wrap=False)
# C 앱
c_x, c_y, c_w, c_h = cx(6), 4.25, span(3), 1.85
frame(s, c_x, c_y, c_w, c_h, [(0, TONE2), (1, CLAY)], angle=45)
pcx = c_x + c_w - 0.85
ph_ = box(s, pcx - 0.42, c_y + 0.2, 0.84, 1.45, fill=WHITE, shape="round", adj=[0.17])
rings(s, pcx, c_y + 0.82, 0.3, n=3, line_c=CLAY, la=(0.9, 0.35), glow=CLAY, glow_a=0.25, core=CLAY, core_r=0.06)
text(s, pcx - 0.35, c_y + 1.25, 0.7, 0.2, P("4 · 7 · 8", S(F_CAP, 8, MUTE, spc=0.6), a="c"), wrap=False)
label(s, c_x + 0.25, c_y + c_h - 0.38, "NO. 03 — APP", S(F_LBL, 9, WHITE, spc=1.6), w=1.6)
text(s, c_x, c_y + c_h + 0.07, c_w, 0.24, P([("온숨 호흡 앱  ", T_CAPB), ("키트 포함", T_CAP)]), wrap=False)
# D 리필
d_x = cx(9)
frame(s, d_x, c_y, c_w, c_h, [(0, SAND_LT), (1, TONE2)], angle=135)
for (px_, rot_, col, al) in ((d_x + 1.2, -14, SAND_DK, 1.0), (d_x + 1.68, 6, CLAY_LT, 0.92), (d_x + 2.15, 20, CLAY, 0.9)):
    pb = box(s, px_ - 0.3, c_y + 0.32, 0.6, 0.86, fill=col, shape="oval", rot=rot_)
    set_fill(pb, grad=[(0, WHITE, al * 0.9), (1, col, al)], angle=60)
label(s, d_x + 0.25, c_y + c_h - 0.38, "NO. 04 — REFILL", S(F_LBL, 9, INK, spc=1.6), w=1.8)
text(s, d_x, c_y + c_h + 0.07, c_w, 0.24, P([("밤결 리필  ", T_CAPB), ("월 24,000원", T_CAP)]), wrap=False)

# ═════════════════════════ 09 리추얼 웨이브 타임라인 ═════════════════════════
s = body("잠들기 20분 전, 네 단계로 몸을 내려놓는다", "THE 20-MINUTE RITUAL",
         "[Kula 04 본문 · 웨이브 타임라인] 위 띠는 조도가 내려가는 저녁(샌드→잉크 듀오톤), 아래 곡선은 점점 느려지는 호흡. 노드는 시간 비례 위치 x(t)이며 핵심 단계 1개만 clay 숨결 링. 단계 수를 바꾸면 x(t) 식으로 다시 배치하세요.", bgc=WHITE)
band = box(s, ML, 2.15, CW, 0.42, fill=SAND, shape="round", adj=[0.5])
set_fill(band, grad=[(0, SAND_LT), (0.35, TONE2), (0.72, CLAY), (1, INK)], angle=0)
text(s, ML + 0.25, 2.25, 2.0, 0.22, P("2700K  ·  조명 100%", S(F_LBL, 9, INK, spc=1.2)), wrap=False)
text(s, MR - 2.25, 2.25, 2.0, 0.22, P("소등  ·  0%", S(F_LBL, 9, SAND, spc=1.2), a="r"), wrap=False)
XT = lambda t: 0.95 + (t + 20) / 20 * (12.33 - 0.95)
WY = 3.4
pts_w, ph_acc, xx = [], 0.0, ML
while xx <= MR + 1e-6:
    f = (xx - ML) / CW
    A = 0.42 - 0.3 * f
    lam = 1.15 + 1.5 * f
    pts_w.append((xx, WY - A * math.sin(ph_acc)))
    xx += 0.05
    ph_acc += 2 * math.pi * 0.05 / lam


def wave_y(x):
    best = min(pts_w, key=lambda p_: abs(p_[0] - x))
    return best[1]


poly(s, pts_w, line=DL, lw=1.75, closed=False)
steps = ((-20, "조도를 낮춘다", "조명이 2700K에서 1800K로 천천히 내려간다. 청색광부터 줄인다.", "노을 디퓨저"),
         (-15, "향을 켠다", "라벤더·편백 블렌드가 15분간 퍼진다. 향이 잘 시간이라는 신호가 된다.", "밤결 블렌드"),
         (-10, "숨을 고른다", "4초 들숨, 7초 멈춤, 8초 날숨을 6회. 디퓨저 빛이 호흡 속도를 안내한다.", "온숨 호흡 앱"),
         (-5, "기록하고 끈다", "누운 시각을 한 번 탭해 기록한다. 5분 뒤 빛과 향이 함께 꺼진다.", "자동 소등"))
for t, ttl, desc, tag in steps:
    x = XT(t)
    y = wave_y(x)
    key = t == -10
    if key:
        rings(s, x, y, 0.36, n=4, line_c=CLAY, la=(0.8, 0.2), glow=CLAY, glow_a=0.3)
        oval(s, x, y, 0.08, fill=CLAY)
    else:
        oval(s, x, y, 0.16, line=MUTE, lw=0.75)
        oval(s, x, y, 0.06, fill=MUTE)
    line(s, x, y + 0.24, x, 4.02, DL, 0.75, dash="dot")
    label(s, x, 4.08, tag, S(F_LBL, 10, CLAY if key else MUTE, spc=0.2), w=2.5)
    text(s, x - 0.04, 4.32, 2.6, 0.72, num(f"−{abs(t)}", " 분", 44, 16, INK, MUTE, spc=-1.5, ls=1.0), check=False)
    text(s, x, 5.04, 2.6, 0.34, P(ttl, T_H3))
    text(s, x, 5.42, 2.55, 0.8, P(desc, T_SM, ls=1.4))
foot(s, "주: 리추얼 길이는 권장값이며 앱에서 10–30분으로 조정한다. 4-7-8 호흡 6회 = 약 2분. 입면 시간 단축 효과는 p.12.", y=6.42)

# ═════════════════════════ 10 다크 인용 ═════════════════════════
s = D.slide(L_DARK, notes="[Kula 02 다크 스테이트먼트] 잉크 배경 + 오른쪽 가장자리 밖으로 잘려 나가는 clay 숨결 링. 인용은 제목 플레이스홀더(40pt Light, 2줄 이내)에 넣고, 출처는 직업·이용 기간까지 구체적으로. 덱 중반에 1장 — 밝은 장 사이의 쉼표입니다.")
rings(s, 11.35, 3.75, 3.4, n=8, line_c=SAND, la=(0.4, 0.06), glow=CLAY, glow_a=0.42, core=CLAY, core_r=0.55,
      core_grad=[(0, SAND, 0.85), (1, CLAY, 0.8)])
text(s, ML - 0.05, 0.55, 1.6, 1.5, P("“", S(F_LIGHT, 120, CLAY), ls=0.9), check=False)
fill_tf(s.shapes.title.text_frame, P("불을 끄는 게 아니라,\n하루를 끄는 느낌이에요.", S(F_LIGHT, 40, SAND, spc=-1.0), ls=1.3))
_check_fit(P("불을 끄는 게 아니라,\n하루를 끄는 느낌이에요.", S(F_LIGHT, 40, SAND, spc=-1.0), ls=1.3), 8.6, 1.85, label="quote")
label(s, ML, 4.2, "CUSTOMER VOICE")
text(s, ML, 4.5, 7.0, 0.3, P("구독 14개월 차 · 34세 간호사 · 3교대 근무", S(F_MED, 14, DL)), wrap=False)
text(s, ML, 4.85, 7.0, 0.26, P("앱 리뷰 3,180건 평균 4.8 / 5.0 — 2026.08 기준", S(F_CAP, 11, MUTE_LT)), wrap=False)

# ═════════════════════════ 11 잔존 라인 차트 ═════════════════════════
s = body("구독 12개월 차에도 64%가 남는다", "RETENTION",
         "[Kula 04 본문 · 라인 차트 + 비교 카드] 자사 선 clay 2.5pt, 비교선 더스티 1.75pt, 범례 대신 선 끝 직접 라벨. 끝점 숨결 링·라벨은 bar_geom 좌표로 얹었으니 데이터가 바뀌면 함께 옮기세요. 오른쪽 카드의 미니 표는 네이티브 표입니다.")
mos = [str(i) for i in range(13)]
on = [100, 86, 80, 77, 74, 72, 70, 69, 68, 67, 66, 65, 64]
avg = [100, 70, 58, 50, 45, 41, 38, 36, 34, 33, 32, 31, 30]
CX, CY, CWd, CH = ML, 1.95, span(8), 4.3
PL = (0.075, 0.05, 0.84, 0.8)
cd = CategoryChartData(); cd.categories = mos
cd.add_series("온숨", on, number_format='0'); cd.add_series("구독 커머스 평균", avg, number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 11, MUTE, face=F_REG, plot_layout=PL)
axis_style(ch.category_axis, MUTE, 11, line=MUTE, face=F_REG)
axis_style(ch.value_axis, MUTE, 11, visible=True, face=F_REG)
va = ch.value_axis; va.maximum_scale = 100; va.minimum_scale = 0; va.major_unit = 50
va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = rgb(DL); va.major_gridlines.format.line.width = Pt(0.5)
va.tick_labels.number_format = '0"%"'; va.tick_labels.number_format_is_linked = False
for sr, col, w in ((ch.plots[0].series[0], CLAY, 2.5), (ch.plots[0].series[1], DL, 1.75)):
    sr.smooth = False; sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col); sr.format.line.width = Pt(w)
style_chart_text(ch)
cc, _, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 13, 0, 100)
rings(s, cc(12), vy(64), 0.26, n=3, line_c=CLAY, la=(0.8, 0.25), glow=CLAY, glow_a=0.3)
oval(s, cc(12), vy(64), 0.06, fill=CLAY)
text(s, cc(12) + 0.18, vy(64) - 0.16, 1.0, 0.3, P([("64%", S(F_DISP, 14, CLAY)), ("  온숨", S(F_CAP, 10, MUTE))]), wrap=False)
oval(s, cc(12), vy(30), 0.05, fill=MUTE)
text(s, cc(12) + 0.18, vy(30) - 0.16, 1.0, 0.3, P([("30%", S(F_DISP, 14, MUTE)), ("  평균", S(F_CAP, 10, MUTE))]), wrap=False)
oval(s, cc(3), vy(77), 0.05, fill=CLAY)
text(s, cc(3) - 0.5, vy(77) - 0.38, 1.0, 0.24, P("3개월 77%", S(F_CAP, 10, CLAY), a="c"), wrap=False)
text(s, PX + PW - 2.0, CY + CH - 0.05, 2.0, 0.22, P("구독 개월 수", S(F_CAP, 10, MUTE), a="r"), wrap=False)
kx, kw = cx(8), span(4)
card(s, kx, 1.95, kw, 4.3)
label(s, kx + 0.3, 2.22, "VS. 구독 커머스 평균", S(F_LBL, 10, CLAY, spc=1.4))
text(s, kx + 0.26, 2.48, kw - 0.5, 1.15, num("2.1", "배", 80, 24, INK, MUTE, spc=-3, ls=0.95), check=False)
text(s, kx + 0.3, 3.62, kw - 0.6, 0.26, P("12개월 잔존율 64% ÷ 30% = 2.13", T_SM), wrap=False)
tb = Table(s, kx + 0.3, 4.12, [1.34, 1.0, 1.0], [0.36, 0.48, 0.48, 0.48])
for c_, h_ in enumerate(("개월", "온숨", "평균")):
    tb.cell(0, c_, P(h_, S(F_LBL, 10, MUTE, spc=0.8), a="l" if c_ == 0 else "r"), ml=0, mr=0)
    tb.border(0, c_, "B", INK, 0.75)
for r_, (m_, a_, b_) in enumerate((("3개월", "77%", "50%"), ("6개월", "72%", "41%"), ("12개월", "64%", "30%")), 1):
    last = r_ == 3
    tb.cell(r_, 0, P(m_, S(F_REG, 13, INK)), ml=0, mr=0)
    tb.cell(r_, 1, P(a_, S(F_DISP if last else F_REG, 16, CLAY if last else INK), a="r"), ml=0, mr=0)
    tb.cell(r_, 2, P(b_, S(F_REG, 16, MUTE), a="r"), ml=0, mr=0)
    if not last:
        for c_ in range(3):
            tb.border(r_, c_, "B", DL, 0.75)
tb.finalize()
foot(s, "주: 2025.01–06 가입 코호트(n=6,240)의 월별 결제 유지 비율. 구독 커머스 평균 = 국내 생활용품 정기배송 6개 서비스 공개 지표 단순 평균(가상). 출처: 온숨 결제 데이터.")

# ═════════════════════════ 12 비포·애프터 링 ═════════════════════════
s = D.slide(L_SHOW, notes="[Kula 05 쇼피스 · 비포·애프터] 왼쪽 280pt 숫자 + 결론 두 줄, 오른쪽 프레임 안 두 원의 면적이 수치에 비례합니다(r = 2.0 × √(후/전)). 수치를 바꾸면 안쪽 원 반지름을 이 식으로 다시 계산하세요.")
bg(s, WHITE)
label(s, ML, 0.62, "OUTCOME")
text(s, 0.52, 0.95, 7.0, 3.75, num("12", "분", 280, 48, INK, MUTE, spc=-12, ls=0.82), check=False)
text(s, ML, 4.68, span(7), 1.08, P("잠드는 데 걸리는 시간이\n8주 만에 23분에서 12분으로.", S(F_DISP, 24, INK, spc=-0.6), ls=1.3))
text(s, ML, 5.8, span(7), 0.28, P("평균 11분, 48% 줄었다 — 사용 첫 주 평균 대비 8주 차 평균.", S(F_REG, 13, MUTE)), wrap=False)
fx, fw = cx(7), span(5)
frame(s, fx, 0.75, fw, 5.85, [(0, SAND_LT), (1, TONE1)], angle=90)
ccx, ccy, R0 = fx + fw / 2, 3.78, 2.0
R1 = R0 * math.sqrt(12 / 23)
o = oval(s, ccx, ccy, R0, fill=WHITE, line=MUTE, lw=1.0)
set_fill(o, WHITE, alpha=0.55)
o.line.dash_style = MSO_LINE_DASH_STYLE.SQUARE_DOT
di = oval(s, ccx, ccy + (R0 - R1), R1, fill=CLAY)
set_fill(di, grad=[(0, CLAY_LT), (1, CLAY)], kind="circle")
rings(s, ccx, ccy + (R0 - R1), R1 * 0.92, n=4, line_c=WHITE, la=(0.6, 0.15), glow=None)
text(s, ccx - 1.2, ccy - R0 + 0.16, 2.4, 0.26, P([("사용 전  ", S(F_CAP, 11, MUTE)), ("23분", S(F_DISP, 14, INK))], a="c"), wrap=False)
text(s, ccx - 1.0, ccy + (R0 - R1) - 0.4, 2.0, 0.8, [P("8주 후", S(F_LBL, 10, WHITE, spc=1.2), a="c"),
                                                    P("12분", S(F_DISP, 28, WHITE, spc=-0.5), a="c", ls=1.0)])
text(s, fx + 0.3, 6.22, fw - 0.6, 0.22, P("원의 면적 = 평균 입면 시간", S(F_CAP, 10, MUTE)), wrap=False)
foot(s, "출처: 온숨 구독자 앱 기록(가상). 2026.01–03 신규 구독자 중 8주 연속 기록한 412명.\n입면 시간 = 누운 시각 탭부터 앱이 추정한 수면 시작까지.", y=6.3, w=span(7), h=0.44)

# ═════════════════════════ 13 간지 03 ═════════════════════════
divider("03", "성장의 근거", "18개월의 매출·잔존·단위 경제, 그리고 흑자 전환까지 24개월의 계획.", "CHAPTER 03  ·  p.13–20", variant=2,
        notes="[Kula 03 간지 · 성장 링] 크기가 커지는 숨결 링 3개가 바닥선에 맞춰 놓입니다(성장의 은유). 링 반지름은 0.72 → 1.08 → 1.52in. 제목·결론 플레이스홀더만 교체하세요.")

# ═════════════════════════ 14 누적 막대 — 매출 ═════════════════════════
s = body("1년 새 분기 매출 2.1배, 그중 58%가 구독", "REVENUE",
         "[Kula 04 본문 · 누적 막대] 강조 계열(구독) clay를 맨 아래에, 나머지는 더스티·흰색. 합계 라벨과 계열 끝 라벨은 bar_geom 좌표로 얹은 텍스트이니 값이 바뀌면 함께 고치세요. 오른쪽은 큰 숫자 2개와 계산 근거.")
qs = ["25Q1", "25Q2", "25Q3", "25Q4", "26Q1", "26Q2"]
sub = [3.2, 4.6, 6.1, 8.0, 9.8, 12.1]
one = [4.1, 4.4, 5.0, 7.2, 5.6, 6.0]
b2b = [0.5, 0.8, 1.2, 1.6, 2.2, 2.9]
tot = [round(a + b + c, 1) for a, b, c in zip(sub, one, b2b)]
CX, CY, CWd, CH = ML, 1.95, span(8), 4.3
PL = (0.0, 0.1, 0.84, 0.78)
VMAX, GAPW = 24, 67
cd = CategoryChartData(); cd.categories = qs
cd.add_series("구독", sub, number_format='0.0'); cd.add_series("단품", one, number_format='0.0'); cd.add_series("B2B", b2b, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 12, MUTE, face=F_REG, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMAX; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MUTE, 12, line=MUTE, face=F_REG)
pl = ch.plots[0]; pl.gap_width = GAPW; pl.overlap = 100
fill_of(pl.series[0].format, CLAY, line=SAND, lw=1.0)
fill_of(pl.series[1].format, DL, line=SAND, lw=1.0)
fill_of(pl.series[2].format, WHITE, line=SAND, lw=1.0)
dl = pl.series[0].data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.CENTER
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(11); dl.font.color.rgb = rgb(WHITE); dl.font.name = "Plus Jakarta Sans SemiBold"
style_chart_text(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 6, GAPW, VMAX)
for i, t in enumerate(tot):
    text(s, cc(i) - 0.5, vy(t) - 0.34, 1.0, 0.28, P(f"{t:.1f}", S(F_DISP, 14, INK), a="c"), wrap=False)
for nm, lo_, hi_, col in (("구독 12.1", 0, 12.1, CLAY), ("단품 6.0", 12.1, 18.1, MUTE), ("B2B 2.9", 18.1, 21.0, MUTE)):
    text(s, cc(5) + bw / 2 + 0.12, vy((lo_ + hi_) / 2) - 0.12, 1.1, 0.24, P(nm, S(F_CAP, 11, col)), wrap=False)
yb = vy(21.0) - 0.62
line(s, cc(1), yb, cc(5), yb, CLAY, 0.75)
line(s, cc(1), yb, cc(1), yb + 0.1, CLAY, 0.75)
line(s, cc(5), yb, cc(5), yb + 0.1, CLAY, 0.75)
text(s, (cc(1) + cc(5)) / 2 - 1.2, yb - 0.27, 2.4, 0.24, P("25Q2 → 26Q2  ×2.1", S(F_DISP, 11, CLAY), a="c"), wrap=False)
rx, rw = cx(8), span(4)
label(s, rx, 2.0, "SUBSCRIPTION ARR")
text(s, rx - 0.03, 2.25, rw, 1.15, num("48.4", "억 원", 80, 20, INK, MUTE, spc=-3, ls=0.95), check=False)
text(s, rx, 3.42, rw, 0.6, [P("26Q2 구독 매출 12.1억 원 × 4", T_SM, ls=1.35), P("활성 구독자 17,400명 (2026.06 말)", T_SM, ls=1.35)])
line(s, rx, 4.22, MR, 4.22, DL, 0.75)
label(s, rx, 4.4, "LAST 4 QUARTERS")
text(s, rx - 0.02, 4.64, rw, 0.78, num("67.7", "억 원", 44, 16, INK, MUTE, spc=-1.5, ls=1.0), check=False)
text(s, rx, 5.45, rw, 0.6, P("25Q3–26Q2 매출 합계. 구독 비중은 25Q1 41%에서 26Q2 58%로.", T_SM, ls=1.35))
foot(s, "단위: 억 원, 부가세 제외. 구독 = 밤결 리필 정기결제, 단품 = 디퓨저·미스트 일시 구매, B2B = 호텔·스파 객실 어메니티 계약. 25Q4 단품은 연말 선물 시즌 효과. 출처: 온숨 관리회계(가상).")

# ═════════════════════════ 15 단위 경제 표 ═════════════════════════
s = body("구독 고객은 2.8개월이면 획득 비용을 회수한다", "UNIT ECONOMICS",
         "[Kula 04 본문 · 네이티브 표] 머리글 아래 잉크 0.75pt, 행 사이 더스티 헤어라인. 강조 행 1개만 샌드 음영 + clay 수치. 셀 텍스트는 런 서식을 유지한 채 글자만 바꾸고, 계산식 줄은 표 아래에 남겨 두세요.", bgc=WHITE)
cols = [3.033, 1.45, 1.45, 1.4, 1.5, 1.45, 1.55]
tb = Table(s, ML, 2.0, cols, [0.56, 1.0, 1.0, 1.0])
hdr = ("채널", "고객 획득 비용", "객단가", "매출총이익률", "12개월 LTV", "LTV / CAC", "회수 기간")
for c_, h_ in enumerate(hdr):
    tb.cell(0, c_, P(h_, S(F_LBL, 11, MUTE, spc=0.6), a="l" if c_ == 0 else "r"), anchor="b", ml=0.12, mr=0.12, mb=0.08)
    tb.border(0, c_, "B", INK, 0.75)
data = (("자사몰 구독", "밤결 리필 정기결제 · 월", ("4.1만 원", "2.4만 원", "68%", "14.6만 원", "3.6x", "2.8개월")),
        ("마켓플레이스 단품", "디퓨저·미스트 · 주문당", ("2.9만 원", "8.6만 원", "52%", "5.8만 원", "2.0x", "첫 주문")),
        ("B2B 호텔·스파", "객실 어메니티 계약 · 월", ("240만 원", "120만 원", "61%", "842만 원", "3.5x", "3.3개월")))
for r_, (nm, sub_, vals_) in enumerate(data, 1):
    hi = r_ == 1
    tb.cell(r_, 0, [P(nm, S(F_DISP, 17, INK, spc=-0.3)), P(sub_, S(F_REG, 11, MUTE), sb=2)], ml=0.12)
    for c_, v in enumerate(vals_, 1):
        emph = hi and c_ >= 5
        tb.cell(r_, c_, P(v, S(F_DISP if emph else F_REG, 20, CLAY if emph else INK, spc=-0.3), a="r"), mr=0.12)
    for c_ in range(7):
        if hi:
            tb.fill(r_, c_, SAND)
        if r_ < 3:
            tb.border(r_, c_, "B", DL, 0.75)
        else:
            tb.border(r_, c_, "B", MUTE, 0.75)
tb.finalize()
for i, (k, v) in enumerate((("LTV", "객단가 × 매출총이익률 × 12개월 누적 잔존"),
                            ("누적 잔존", "구독 8.94개월 = p.11 코호트 M0–M11 합"),
                            ("회수 기간", "누적 매출총이익이 CAC와 같아지는 시점"))):
    text(s, cx(4 * i), 5.78, span(4), 0.46, [P(k.upper() if k.isascii() else k, S(F_LBL, 10, CLAY, spc=1.0)),
                                             P(v, S(F_REG, 12, INK), sb=3)])
foot(s, "주: 2026 상반기 기준, 부가세 제외. 구독 LTV = 2.4만 × 68% × 8.94 = 14.6만 원. 단품 LTV는 12개월 평균 1.3회 주문 가정. B2B는 계약 1건 기준. 출처: 온숨 관리회계(가상).", y=6.42)

# ═════════════════════════ 16 플라이휠 사이클 ═════════════════════════
s = body("디퓨저가 문을 열고, 구독이 관계를 잇는다", "BUSINESS MODEL",
         "[Kula 04 본문 · 사이클] 큰 원 위 4노드(흰 둥근 카드, 반경 12px)와 시계 방향 삼각 표지. 중앙은 숨결 링 + 핵심 수치 1개. 노드를 늘리면 각도 360/n으로 재배치하고 삼각 표지는 노드 사이 중간 각도에 둡니다.")
text(s, ML, 2.05, span(4), 1.3, P("진입은 18.9만 원짜리 디퓨저 한 대다. 매출의 중심은 그 뒤에 이어지는 월 2.4만 원 리필 구독이다.", T_BODY, ls=1.5))
for i, (n_, unit, cap, col) in enumerate((("46", "%", "구매자의 90일 내 구독 전환", CLAY), ("31", "%", "신규 구매 중 기존 고객 추천 비중", INK))):
    y = 3.7 + i * 1.25
    line(s, ML, y, ML + span(4), y, DL, 0.75)
    text(s, ML - 0.03, y + 0.12, 2.0, 0.75, num(n_, unit, 44, 20, col, col, spc=-1.5, ls=1.0, uface=F_LIGHT), check=False)
    text(s, ML + 1.55, y + 0.33, span(4) - 1.55, 0.58, P(cap, T_SM, ls=1.35))
ccx, ccy, RR = (cx(5) + MR) / 2, 4.05, 1.75
rings(s, ccx, ccy, 1.3, n=4, line_c=CLAY, la=(0.45, 0.12), glow=CLAY, glow_a=0.2)
oval(s, ccx, ccy, RR, line=DL, lw=1.5)
for th in (45, 135, 225, 315):
    rad = math.radians(th)
    tx, ty = ccx + RR * math.sin(rad), ccy - RR * math.cos(rad)
    box(s, tx - 0.08, ty - 0.07, 0.16, 0.14, fill=MUTE, shape="tri", rot=th + 90)
text(s, ccx - 1.0, ccy - 0.42, 2.0, 0.84, [P("17,400", S(F_LIGHT, 30, INK, spc=-1.0), a="c", ls=1.0),
                                          P("활성 구독자 · 2026.06", S(F_CAP, 10, MUTE), a="c")])
nodes = ((0, "디퓨저 구매", "18.9만 원으로 진입", MUTE), (90, "리필 구독 전환", "90일 내 46%", CLAY),
         (180, "수면 기록", "월 평균 22회", MUTE), (270, "블렌드 개선", "분기마다 1종 출시", MUTE))
for th, t1, t2, col in nodes:
    rad = math.radians(th)
    nx, ny = ccx + RR * math.sin(rad), ccy - RR * math.cos(rad)
    card(s, nx - 1.05, ny - 0.4, 2.1, 0.8, r=0.125)
    text(s, nx - 0.95, ny - 0.3, 1.9, 0.62, [P(t1, S(F_DISP, 13, INK), a="c"), P(t2, S(F_MED, 11, col), a="c", sb=2)])
foot(s, "주: 전환율 = 2025 하반기 디퓨저 구매자 코호트(n=3,820) 중 90일 내 구독 가입 비율. 추천 비중 = 2026 상반기 신규 구매 중 추천 코드 사용 비율. 출처: 온숨 CRM(가상).")

# ═════════════════════════ 17 로드맵 — 성장 원 ═════════════════════════
s = body("2028년 말 구독자 6만 명, 그리고 흑자 전환", "ROADMAP",
         "[Kula 04 본문 · 로드맵] 반기 간격 6점, 원의 면적 = 구독자 수(r = 0.62 × √(n/60,000)). 현재 시점만 clay 숨결 링, 계획은 샌드 원, 목표는 clay 외곽선. 시점을 바꾸면 원 반지름을 같은 식으로 다시 계산하세요.", bgc=WHITE)
ms = (("2026.06 · 지금", "17,400", 17400, "구독자 1.7만 명", "호텔·스파 81곳 계약"),
      ("2026.12", "26,000", 26000, "시리즈 A 클로징", "B2B 120곳, 블렌드 6종"),
      ("2027.06", "31,500", 31500, "쇼룸 2곳 개점", "성수·한남 체험형 수면 라운지"),
      ("2027.12", "38,000", 38000, "일본 진출", "파트너 유통 300개 매장"),
      ("2028.06", "47,000", 47000, "디퓨저 2세대", "수면 단계 감지 센서 탑재"),
      ("2028.12", "60,000", 60000, "흑자 전환", "연간 EBITDA 흑자"))
AY = 3.95
step = (CW + 0.25) / 6
line(s, ML, AY, MR, AY, MUTE, 0.75)
for i, (dt, ntxt, n_, t1, t2) in enumerate(ms):
    lx = ML + i * step
    ccx_ = lx + 0.62
    r = 0.62 * math.sqrt(n_ / 60000)
    if i == 0:
        rings(s, ccx_, AY, r + 0.28, n=3, line_c=CLAY, la=(0.6, 0.15), glow=CLAY, glow_a=0.25)
        oval(s, ccx_, AY, r, fill=CLAY)
    elif i == 5:
        oval(s, ccx_, AY, r, fill=SAND, line=CLAY, lw=1.25)
    else:
        oval(s, ccx_, AY, r, fill=SAND, line=DL, lw=0.75)
    text(s, ccx_ - 0.9, 2.38, 1.8, 0.4, P([(ntxt, S(F_REG, 20, CLAY if i == 0 else INK, spc=-0.4)), ("명", S(F_REG, 11, MUTE))], a="c"), wrap=False)
    label(s, lx, 4.78, dt, S(F_LBL, 10, CLAY if i == 0 else MUTE, spc=0.8), w=step - 0.25)
    text(s, lx, 5.04, step - 0.25, 0.32, P(t1, S(F_DISP, 14, INK)))
    text(s, lx, 5.38, step - 0.3, 0.6, P(t2, S(F_REG, 11, MUTE), ls=1.35))
text(s, ML, 2.0, 4.0, 0.22, P("활성 구독자 (명, 각 시점 말)", S(F_CAP, 10, MUTE)), wrap=False)
foot(s, "주: 2026.12 이후는 계획. 원의 면적 = 구독자 수. 흑자 전환까지 24개월(2026.12–2028.12). 출처: 온숨 사업계획(가상).", y=6.42)

# ═════════════════════════ 18 팀 ═════════════════════════
s = body("수면 연구, 조향, 하드웨어가 한 팀에 있다", "TEAM",
         "[Kula 04 본문 · 팀 룩북] 왼쪽 큰 숫자 + 구성 막대(합계 = 인원), 오른쪽 세로 프레임 4개 + 도록 캡션. 인물 사진이 있으면 프레임을 사진으로 바꾸고 모노그램은 지웁니다. 약력은 숫자가 들어간 한 문장 두 개로.")
text(s, ML - 0.03, 1.95, span(4), 1.3, num("21", "명", 96, 24, INK, MUTE, spc=-4, ls=0.95), check=False)
text(s, ML, 3.28, span(4), 0.26, P("정규직 · 2026.09 기준", T_SM), wrap=False)
comp = ((4, "수면·연구", CLAY), (3, "조향·소재", CLAY_LT), (8, "하드웨어·앱", DL), (6, "브랜드·영업", WHITE))
Wc = span(4) - 0.04 * 3
x = ML
for n_, nm, col in comp:
    w = Wc * n_ / 21
    box(s, x, 3.85, w, 0.22, fill=col, shape="round", adj=[0.5])
    x += w + 0.04
for i, (n_, nm, col) in enumerate(comp):
    y = 4.35 + i * 0.36
    oval(s, ML + 0.07, y + 0.13, 0.07, fill=col, line=DL if col == WHITE else None, lw=0.5)
    text(s, ML + 0.3, y, 2.4, 0.26, P(nm, S(F_REG, 13, INK)), wrap=False)
    text(s, ML + span(4) - 0.8, y, 0.8, 0.26, P(f"{n_}명", S(F_DISP, 13, INK), a="r"), wrap=False)
    line(s, ML, y + 0.33, ML + span(4), y + 0.33, DL, 0.5)
ppl = (("한서윤", "CEO · 공동창업", "수면클리닉 연구원 8년. 입면 장애 임상 논문 12편.", "SY", [(0, SAND_LT), (1, CLAY_LT)], 135),
       ("류지안", "CPO · 공동창업", "가전 산업디자이너 출신. 노을 디퓨저 설계.", "JA", [(0, TONE1), (1, CLAY)], 90),
       ("백도현", "CTO", "헬스케어 앱 두 곳 개발 리드. 호흡 가이드 알고리즘.", "DH", [(0, TONE2), (1, CLAY_DK)], 60),
       ("마하린", "조향 디렉터", "니치 향수 조향 11년. 밤결 블렌드 4종 개발.", "HR", [(0, SAND_LT), (1, DL)], 120))
pw = (span(8) - 3 * GUT) / 4
for i, (nm, role, bio, ini, stops, ang) in enumerate(ppl):
    px_ = cx(4) + i * (pw + GUT)
    frame(s, px_, 1.95, pw, 2.45, stops, angle=ang, r=0.21)
    rings(s, px_ + pw - 0.62, 2.55 + (i % 2) * 0.35, 0.48, n=4, glow=WHITE, glow_a=0.5, la=(0.85, 0.2))
    text(s, px_ + 0.18, 3.72, 1.2, 0.5, P(ini, S(F_LIGHT, 28, INK if i != 2 else WHITE, spc=-0.5), ls=1.0), check=False)
    text(s, px_, 4.52, pw, 0.3, P(nm, S(F_DISP, 15, INK)), wrap=False)
    label(s, px_, 4.85, role, S(F_LBL, 9, CLAY, spc=1.0), w=pw)
    text(s, px_, 5.12, pw, 0.85, P(bio, S(F_REG, 11, MUTE), ls=1.4))

# ═════════════════════════ 19 투자 제안 — 도넛 ═════════════════════════
s = body("120억 원으로 2028년 흑자 전환까지 간다", "SERIES A",
         "[Kula 04 본문 · 투자 제안] 왼쪽 큰 숫자 + 조건 키–값 표(네이티브), 오른쪽 도넛(조각 3개 이하, 강조 1조각만 clay). 도넛 라벨은 조각 중간 각도에 둔 직접 라벨이므로 비율이 바뀌면 각도(누적 비율 × 360°)로 다시 옮기세요.", bgc=WHITE)
text(s, ML - 0.06, 1.85, 7.0, 2.1, num("120", "억 원", 150, 30, INK, MUTE, spc=-6, ls=0.9), check=False)
tb = Table(s, ML, 4.12, [2.0, 3.6], [0.38] * 5)
terms = (("라운드", "시리즈 A · 상환전환우선주"), ("투자 전 기업가치", "480억 원"), ("투자 후 지분", "20.0%"),
         ("클로징 목표", "2026년 12월"), ("런웨이", "30개월 · 월 소진 4억 원 기준"))
for r_, (k, v) in enumerate(terms):
    tb.cell(r_, 0, P(k, S(F_REG, 12, MUTE)), ml=0, mr=0)
    tb.cell(r_, 1, P(v, S(F_MED, 14, INK)), ml=0, mr=0)
    for c_ in range(2):
        tb.border(r_, c_, "B", DL, 0.75)
        if r_ == 0:
            tb.border(r_, c_, "T", INK, 0.75)
tb.finalize()
DCX, DCY, DR = 9.75, 4.05, 1.8
cd = CategoryChartData(); cd.categories = ["제품·R&D", "리테일·B2B 확장", "운영·인재"]
cd.add_series("사용 계획(억 원)", [48, 42, 30], number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX - DR), E(DCY - DR), E(2 * DR), E(2 * DR), cd).chart
chart_base(ch, 12, INK, face=F_REG, plot_layout=(0.028, 0.028, 0.944, 0.944))
pl = ch.plots[0]
hs = pl._element.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(pl._element, qn("c:holeSize"))
hs.set("val", "64")
ser = pl.series[0]
for i, col in enumerate((CLAY, DL, SAND_DK)):
    fill_of(ser.points[i].format, col, line=WHITE, lw=2.0)
dl = ser.data_labels; dl.show_value = False; dl.show_percentage = True; dl.show_category_name = False
dl.number_format = '0%'; dl.number_format_is_linked = False
dl.font.size = Pt(13); dl.font.color.rgb = rgb(INK); dl.font.name = "Plus Jakarta Sans SemiBold"
style_chart_text(ch)
rings(s, DCX, DCY, 1.0, n=3, line_c=CLAY, la=(0.35, 0.12), glow=CLAY, glow_a=0.12)
text(s, DCX - 0.9, DCY - 0.36, 1.8, 0.72, [P("USE OF FUNDS", S(F_LBL, 9, CLAY, spc=1.4), a="c"),
                                          P("120억 원", S(F_DISP, 18, INK), a="c", sb=2)])
cum = 0
for v, nm, amt, col in ((48, "제품·R&D", "48억 · 디퓨저 2세대·블렌드", CLAY), (42, "리테일·B2B 확장", "42억 · 쇼룸 2곳·일본", MUTE),
                        (30, "운영·인재", "30억 · 채용 14명", MUTE)):
    mid = (cum + v / 2) / 120 * 360
    cum += v
    rad = math.radians(mid)
    lx, ly = DCX + (DR + 0.08) * math.sin(rad), DCY - (DR + 0.08) * math.cos(rad)
    right = math.sin(rad) > 0
    tx = lx + 0.08 if right else lx - 2.28
    text(s, tx, ly - 0.25, 2.2, 0.52, [P(nm, S(F_DISP, 13, INK), a="l" if right else "r"),
                                       P(amt, S(F_CAP, 10, col), a="l" if right else "r")], wrap=False)
foot(s, "주: 투자 조건은 협의안. 지분 20.0% = 120 ÷ (480 + 120). 런웨이 = 120억 ÷ 월 순현금 소진 4억 원. 출처: 온숨 사업계획(가상).", y=6.42)

# ═════════════════════════ 20 클로징 ═════════════════════════
s = D.slide(L_DARK, notes="[Kula 02 다크 스테이트먼트 · 클로징] 표지의 워드마크를 285pt 톤온톤으로 키워 바닥글 바로 위에 깝니다(북엔드). 바닥글과 겹치게 내리지 마세요 — 레이아웃 바닥글이 가려집니다. 마지막 문장은 제목 플레이스홀더, 연락처는 실제 담당자·메일로 교체. 숨결 링은 표지와 같은 모티프를 반대편(다크)으로 뒤집은 것입니다.")
text(s, 0.45, 3.12, 12.9, 3.9, P("onsum", S(F_LIGHT, 285, INK_WM, spc=-12), ls=0.9), check=False)
rings(s, 10.35, 2.45, 2.45, n=7, line_c=SAND, la=(0.45, 0.07), glow=CLAY, glow_a=0.45, core=CLAY, core_r=0.42,
      core_grad=[(0, SAND, 0.9), (1, CLAY, 0.85)])
t_ = s.shapes.title
t_.left, t_.top, t_.width, t_.height = E(ML), E(1.0), E(8.6), E(1.95)
fill_tf(t_.text_frame, P("오늘 밤,\n숨부터 고르세요.", S(F_DISP, 48, SAND, spc=-1.8), ls=1.15))
_check_fit(P("오늘 밤,\n숨부터 고르세요.", S(F_DISP, 48, SAND, spc=-1.8), ls=1.15), 8.6, 1.95, label="closing")
label(s, ML, 0.62, "THANK YOU")
label(s, ML, 3.12, "CONTACT")
text(s, ML, 3.4, 6.0, 0.3, P("한서윤 대표  ·  ir@onsum.example", S(F_MED, 14, SAND)), wrap=False)
text(s, ML, 3.74, 6.0, 0.26, P("온숨 주식회사  ·  시리즈 A 투자 제안  ·  2026.09", S(F_CAP, 11, MUTE_LT)), wrap=False)

D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "contents", "big-number-problem", "section-divider-light", "hero-column-chart", "positioning-matrix",
         "section-divider-dark", "product-lookbook", "ritual-wave-timeline", "dark-quote", "retention-line-chart",
         "before-after-rings", "section-divider-growth", "stacked-revenue-chart", "unit-economics-table", "flywheel-cycle",
         "roadmap-growth-circles", "team-lookbook", "ask-donut", "closing-wordmark"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 3, 5, 8, 10, 12], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(D.prs.slides)} warns={len(WARN)}")
