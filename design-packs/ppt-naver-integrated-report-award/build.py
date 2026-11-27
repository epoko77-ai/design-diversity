# -*- coding: utf-8 -*-
"""ppt-naver-integrated-report-award — v5 네이티브 템플릿 (reference_mode: exact_document)
원본 문법: IT 플랫폼 기업 통합보고서(어워드 수상작) — 상단 네비 크롬, 거대 영문 디스플레이,
그린 메쉬 페이드 패널, 부문 컬러 2x2 데이터 카드, Mixed-size 한국식 단위 숫자.
가상 회사: 누리웨이(NURIWAY). 실존 명칭·로고·사진 없음."""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _gradfill, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5

# ── 팔레트 (원본 tokens.json + 원본 페이지 실측) ──────────────────────────
INK, MUT, DIS, RULE, SURF, SLATE = "0A0A0A", "7B7B7B", "B4B4B4", "E8E8E8", "F5F5F5", "FAFAFA"
CARD_BG = "F1F4F7"      # p24·p27 데이터 카드 페이지 배경 실측
PHOTO_BG = "EFEFEF"     # p46~p50 사진 페이지 여백 실측
GRAYBAR, SPOKE = "999999", "D9D9D9"   # p21·p24 비교 막대·도넛 스포크 실측
WHITE = "FFFFFF"
G, G_D, G_M, G_L, G_LL, G_X = "03C75A", "03A047", "5BDF92", "A8F0C4", "C8F2D6", "E6FAEE"
PU, PU_M, PU_L = "7C5BFF", "A99BFF", "C8C0FF"
MINT, CORAL, SKY, PLACE, DEEP, YEL = "1ED2C0", "FF6A4A", "4FB8FF", "3D8BFF", "5B3FE0", "FFD24A"
PU_MID = "6B4BF0"       # 7C5BFF↔5B3FE0 사이 명도 단계 (p19 중간톤)
TEAL_SH = "0C544D"      # 1ED2C0 셰이드 (p11 하단 진한 톤)
SKY_T = "E4F3FF"        # 4FB8FF 틴트 (p10 보조 노드)

D = Deck({"name": "NURIWAY Integrated Report",
          "colors": {"dk1": INK, "lt1": WHITE, "dk2": MUT, "lt2": SURF,
                     "accent1": G, "accent2": PU, "accent3": MINT, "accent4": CORAL,
                     "accent5": SKY, "accent6": PLACE, "hlink": G_D, "folHlink": MUT},
          "major": "Pretendard SemiBold", "minor": "Pretendard"})

L_COVER, L_CARD, L_SLATE, L_PAGE, L_FULL = ("NW-1 표지 · 메쉬 페이드", "NW-2 데이터 카드 · 슬레이트 배경",
                                            "NW-3 섹션 슬레이트", "NW-4 리포트 본문", "NW-5 풀블리드 인트로")
D.keep_layouts({0: L_COVER, 1: L_CARD, 2: L_SLATE, 5: L_PAGE, 6: L_FULL})


def ph_by(lo, kind):
    for p in lo.placeholders:
        t = p.placeholder_format.type
        if kind == "title" and t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return p
        if kind == "body" and p.placeholder_format.idx == 1:
            return p
    return None


# 텍스트 스타일 ------------------------------------------------------------
def T(k, s, c=INK, **kw):
    return S(k, s, c, **kw)

COVER_PT = round(100 * 12.48 / text_fit_w(P("INTEGRATED REPORT", T("bold", 100, spc=-2.5))), 1)
TITLE_ST = T("bold", 20, spc=-0.2)
CARD_H1 = T("bold", 24, spc=-0.3)
BODY = T("reg", 8.5)
SMALL = T("reg", 7, MUT)

# ── 메쉬 페이드 (M2) — 패널 3장 + 모서리 광원, 원본 p1·p20·p23 실측 비율 ─────
GL_BL = [(0, G_M), (0.06, G_L), (0.17, G_LL), (0.30, G_X), (0.50, WHITE), (1, WHITE)]


def _gbox(sl, x, y, w, h, stops, ang, kind="lin"):
    b = box(sl, x, y, w, h, fill=WHITE)
    set_fill(b, grad=stops, angle=ang, kind=kind)
    return b


def mesh(sl, variant):
    out = []
    if variant in ("cover", "back"):
        m = variant == "back"
        fx = (lambda x, w: W - x - w) if m else (lambda x, w: x)
        a315, a135 = (225, 45) if m else (315, 135)
        out.append(_gbox(sl, fx(0, 2.93), 0, 2.93, H, GL_BL, a315))
        out.append(_gbox(sl, fx(2.93, 7.6), 0, 7.6, H,
                         [(0, G_M), (0.035, G_L), (0.12, G_LL), (0.2, G_X), (0.32, WHITE), (1, WHITE)], a315))
        out.append(_gbox(sl, fx(8.75, 3.56), -1.9, 3.56, 3.8,
                         [(0, G_L, 0.85), (0.3, G_X, 0.45), (0.62, WHITE, 0.0), (1, WHITE, 0.0)], 0, "circle"))
        out.append(_gbox(sl, fx(10.53, 2.803), 0, 2.803, H,
                         [(0, G_M), (0.07, G_L), (0.19, G_LL), (0.31, G_X), (0.55, WHITE), (1, WHITE)], a135))
    elif variant == "panel":           # p20: 좌 밴드 + 중앙 패널 + 우 밴드
        out.append(_gbox(sl, 0, 0, 1.94, H, [(0, G_M), (0.08, G_L), (0.22, G_LL), (0.36, G_X), (0.55, WHITE), (1, WHITE)], 315))
        out.append(_gbox(sl, 1.94, 0, 8.5, H, [(0, G_M), (0.04, G_L), (0.12, G_LL), (0.22, G_X), (0.34, WHITE), (1, WHITE)], 315))
        out.append(_gbox(sl, 1.94, 0.98, 7.51, 5.99, [(0, G_LL), (0.28, WHITE), (0.66, WHITE), (1, G_LL)], 315))
        out.append(_gbox(sl, 10.44, 0, 2.893, H, [(0, G_M), (0.07, G_L), (0.2, G_LL), (0.34, G_X), (0.58, WHITE), (1, WHITE)], 135))
    elif variant == "edge":            # p23: 좌우 가장자리 가로 페이드
        st = [(0, G_M), (0.06, G_L), (0.22, G_LL), (0.45, G_X), (1, WHITE)]
        out.append(_gbox(sl, 0, 0, 2.6, H, st, 0))
        out.append(_gbox(sl, W - 2.6, 0, 2.6, H, st, 180))
    return out


# ── 크롬: 워드마크·아이콘·바닥글·쪽번호(레이아웃) / 네비(슬라이드별 활성 상태) ──
def chrome_on(sl, dark=False):
    c = WHITE if dark else INK
    sh = [text(sl, 0.33, 0.13, 1.4, 0.24, P("NURIWAY", T("black", 11, c, spc=0.2)), check=False)]
    sh.append(box(sl, 12.77, 0.183, 0.12, 0.12, c, None, shape="arc", adj=[320 * 0.6, 270 * 0.6, 0.12]))
    sh.append(box(sl, 12.83, 0.158, 0.05, 0.05, c, None, shape="tri", rot=90))
    for yy in (0.195, 0.24, 0.285):
        sh.append(line(sl, 12.96, yy, 13.09, yy, c, 1.0))
    sh.append(text(sl, 0.33, 7.12, 3.2, 0.17, P("2025 NURIWAY INTEGRATED REPORT", T("med", 7, c, spc=0.1)), check=False))
    return sh


def layout_chrome(name, dark=False):
    sc = D.scratch()
    for shp in chrome_on(sc, dark):
        D.move_to_layout(shp, name)
    D.move_to_layout(D.field_box(sc.shapes, 12.3, 7.12, 0.79, 0.17, T("med", 7, WHITE if dark else INK)), name)


NAV_MAIN = [("INTRODUCTION", 2.0), ("BUSINESS REPORT", 3.43), ("ESG REPORT", 4.95), ("APPENDIX", 6.45)]
NAV_BIZ = [("INTRODUCTION", 2.0), ("BUSINESS REPORT", 3.43), ("Approach to Business", 4.34),
           ("Business Portfolio", 5.29), ("Sustainable Business Practices", 6.08),
           ("ESG REPORT", 7.93), ("APPENDIX", 9.41)]


def _nav_w(lab):
    return text_fit_w(P(lab, T("semi", 7, INK, spc=0.25 if lab.isupper() else 0)))


def nav(s, active, sub=None, dark=False):
    items = NAV_MAIN
    if active == "BUSINESS REPORT":
        items, x = [("INTRODUCTION", 2.0), ("BUSINESS REPORT", 3.43)], 3.43 + _nav_w("BUSINESS REPORT") + 0.24
        for lab in ("Approach to Business", "Business Portfolio", "Sustainable Business Practices"):
            items.append((lab, x)); x += _nav_w(lab) + 0.2
        items += [("ESG REPORT", x + 0.45), ("APPENDIX", x + 1.95)]
    for lab, x in items:
        on = lab in (active, sub)
        caps = lab.isupper()
        if dark:
            st = T("semi" if on else "reg", 7, WHITE, spc=0.25 if caps else 0)
        else:
            st = T("semi" if on else "reg", 7, INK if on else MUT, spc=0.25 if caps else 0)
        p = P(lab, st)
        text(s, x, 0.17, text_fit_w(p) + 0.1, 0.17, p, check=False)
        if lab == active:
            line(s, x, 0.385, x + text_fit_w(p), 0.385, WHITE if dark else G_M, 1.5)


# ── 레이아웃 구성 ────────────────────────────────────────────────────────
lo = D.layouts[L_COVER]
for shp in mesh(D.scratch(), "cover"):
    D.move_to_layout(shp, L_COVER)
style_placeholder(ph_by(lo, "title"), 0.34, 0.02, 12.8, 1.6, COVER_PT, "bold", INK, spc=-2.5, ls=0.9,
                  prompt="INTEGRATED REPORT")
style_placeholder(ph_by(lo, "body"), 0.34, 5.85, 5.0, 1.6, COVER_PT, "bold", INK, spc=-2.0, ls=0.9, anchor="b",
                  prompt="2025")
sc = D.scratch()
D.move_to_layout(text(sc, 10.4, 6.86, 2.52, 0.36, P("NURIWAY", T("black", 19, INK, spc=0.3), a="r"), check=False), L_COVER)

lo = D.layouts[L_PAGE]
style_placeholder(ph_by(lo, "title"), 0.55, 0.88, 9.0, 0.42, 20, "bold", INK, spc=-0.2, prompt="SECTION TITLE")
layout_chrome(L_PAGE)

lo = D.layouts[L_CARD]
bg(lo, CARD_BG)
style_placeholder(ph_by(lo, "title"), 0.55, 1.2, 8.0, 0.44, 24, "bold", INK, spc=-0.3, prompt="SEGMENT NAME")
style_placeholder(ph_by(lo, "body"), 0.55, 0.93, 6.0, 0.24, 10, "semi", INK, prompt="Value Creation in Business")
layout_chrome(L_CARD)

lo = D.layouts[L_SLATE]
for shp in mesh(D.scratch(), "panel"):
    D.move_to_layout(shp, L_SLATE)
style_placeholder(ph_by(lo, "title"), 1.0, 2.95, 11.333, 1.05, 50, "bold", INK, spc=-1.0, anchor="m", align="c",
                  prompt="Business Report")
style_placeholder(ph_by(lo, "body"), 3.5, 4.3, 6.333, 0.5, 9, "semi", INK, ls=1.6, align="c", prompt="Subtitle")
layout_chrome(L_SLATE)

lo = D.layouts[L_FULL]
bg(lo, grad=[(0, G_M), (0.45, G_D), (1, TEAL_SH)], angle=110)
layout_chrome(L_FULL, dark=True)


def title(s, txt, st=TITLE_ST, w=9.0, h=0.42):
    fill_tf(s.shapes.title.text_frame, P(txt, st, ls=1.0))
    _check_fit(P(txt, st, ls=1.0), w, h, label="title")


def body_ph(s, txt, st):
    fill_tf(s.placeholders[1].text_frame, P(txt, st))


def note(layout, rule):
    return f"[{layout}] {rule}"


def grad_text(shape, stops, ang=0):
    for r in shape._element.iter(qn("a:rPr")):
        sf = r.find(qn("a:solidFill"))
        if sf is not None:
            sf.addprevious(_gradfill(stops, ang))
            r.remove(sf)


def foot(s, txt, y=6.62, x=0.55, c=MUT):
    text(s, x, y, min(9.0, 12.78 - x), 0.18, P(txt, T("reg", 7, c)), check=False)


def hide_layout_shapes(s):
    s._element.set("showMasterSp", "0")


def slide_chrome(s, dark=False):
    chrome_on(s, dark)
    D.field_box(s.shapes, 12.3, 7.12, 0.79, 0.17, T("med", 7, WHITE if dark else INK))


def mixed(parts, c, big=20, small=8, a="c"):
    """한국식 Mixed-size 숫자: parts = [("4","b"),("천 ","s"),...]"""
    return P([(t, T("bold", big, c, spc=-0.3) if k == "b" else T("semi", small, c)) for t, k in parts], a=a, ls=1.0)


# ── 차트 헬퍼 ────────────────────────────────────────────────────────────
def col_chart(s, x, y, w, h, cats, vals, hi, chi, vmax, fmt="#,##0", gap=480, pl=(0.0, 0.1, 1.0, 0.78)):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("값", vals, number_format=fmt)
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 7, MUT, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = vmax; ch.value_axis.minimum_scale = 0
    ch.value_axis.has_major_gridlines = False
    axis_style(ch.category_axis, MUT, 7)
    p_ = ch.plots[0]; p_.gap_width = gap; ser = p_.series[0]
    fill_of(ser.format, GRAYBAR); fill_of(ser.points[hi].format, chi)
    dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format = fmt; dl.number_format_is_linked = False
    dl.font.size = Pt(7); dl.font.color.rgb = rgb(INK)
    chart_fonts(ch)
    return ch


def hbar_chart(s, x, y, w, h, cats, vals, hi, chi, vmax, fmt="#,##0", gap=260, pl=(0.1, 0.0, 0.78, 1.0), lab=7):
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("값", vals, number_format=fmt)
    ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, lab, MUT, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = vmax; ch.value_axis.minimum_scale = 0
    ch.value_axis.has_major_gridlines = False
    axis_style(ch.category_axis, MUT, lab)
    ch.category_axis.reverse_order = True
    p_ = ch.plots[0]; p_.gap_width = gap; ser = p_.series[0]
    fill_of(ser.format, GRAYBAR); fill_of(ser.points[hi].format, chi)
    dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format = fmt; dl.number_format_is_linked = False
    dl.font.size = Pt(lab); dl.font.color.rgb = rgb(INK)
    chart_fonts(ch)
    return ch


def pie_chart(s, cx, cy, d, pct, col, name):
    cd = CategoryChartData(); cd.categories = [name, "기타"]; cd.add_series("비중", (pct, round(100 - pct, 1)), number_format="0.0")
    ch = s.shapes.add_chart(XL_CHART_TYPE.PIE, E(cx - d / 2), E(cy - d / 2), E(d), E(d), cd).chart
    chart_base(ch, 8, INK, plot_layout=(0.02, 0.02, 0.96, 0.96))
    ser = ch.plots[0].series[0]
    fill_of(ser.points[0].format, col); fill_of(ser.points[1].format, RULE)
    chart_fonts(ch)
    a = math.radians(pct * 3.6 / 2)
    text(s, cx + 0.5 * d / 2 * math.sin(a) - 0.4, cy - 0.5 * d / 2 * math.cos(a) - 0.12, 0.8, 0.24,
         P(f"{pct:.1f}%", T("bold", 11, INK), a="c"), anchor="m", check=False)


def pol(cx, cy, r, a_deg):
    a = math.radians(a_deg - 90)
    return cx + r * math.cos(a), cy + r * math.sin(a)


# ══════════════════════════ 슬라이드 ══════════════════════════════════════
REV = (72400, 81250, 90630)                      # 영업수익(억 원) 2022~2024
SEG = [("서치플랫폼", 34560, G, 1.10, 0.13), ("커머스", 24480, PU, 0.98, 0.12), ("핀테크", 13050, MINT, 0.88, 0.11),
       ("콘텐츠", 13920, CORAL, 0.88, 0.11), ("엔터프라이즈", 4620, SKY, 0.78, 0.10)]
SHARES = [round(v / 90630 * 100, 1) for _, v, *_ in SEG]
assert abs(sum(SHARES) - 100.0) < 1e-9, SHARES
assert sum(v for _, v, *_ in SEG) == REV[2]

# 01 표지 -----------------------------------------------------------------
s = D.slide(L_COVER, note(L_COVER, "표지 원형. 거대 영문 제목은 슬라이드 폭의 94%를 한 줄로 채우고, 연도는 같은 크기로 좌하단에 둔다. "
                                   "메쉬 페이드 패널 3장은 레이아웃에 고정돼 있으니 제목·연도·우하단 워드마크만 교체한다."))
fill_tf(s.shapes.title.text_frame, P("INTEGRATED REPORT", T("bold", COVER_PT, INK, spc=-2.5), ls=0.9))
_check_fit(P("INTEGRATED REPORT", T("bold", COVER_PT, INK, spc=-2.5), ls=0.9), 12.8, 1.6, label="cover")
fill_tf(s.placeholders[1].text_frame, P("2025", T("bold", COVER_PT, INK, spc=-2.0), ls=0.9))

# 02 CONTENTS -------------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "목차 원형. 5열 그리드(열 간격 2.55in)에 챕터명을 그린 8.5pt로 올리고, 그 아래 쪽번호(회색)+항목명 목록을 둔다. "
                                 "챕터가 4개면 마지막 열을 비우지 말고 열 폭을 3.18in로 다시 나눈다."))
nav(s, "INTRODUCTION")
title(s, "CONTENTS")
COLS = [("INTRODUCTION", [("i", "05", "CEO Letter"), ("i", "06", "Overview"), ("i", "07", "Leadership"), ("i", "08", "Key Milestones")]),
        ("다음 길을 여는 누리웨이 'Next Way'", [("i", "10", "개인화의 전환 'Ambient AI'"), ("i", "11", "탐색으로 진화한 검색"),
                                         ("i", "13", "AI 입찰 광고"), ("i", "15", "장소를 잇는 지도"), ("i", "17", "대화형 쇼핑"),
                                         ("i", "19", "'Next Way' 생태계")]),
        ("Business Report", [("h", "Approach to Business"), ("i", "21", "Business Highlights"), ("i", "22", "Business Model"), ("g",),
                             ("h", "Business Portfolio"), ("i", "24", "Value Creation in Business"), ("i", "41", "Building Our Tomorrow"), ("g",),
                             ("h", "Sustainable Business Practices"), ("i", "46", "서치플랫폼"), ("i", "47", "커머스"), ("i", "48", "핀테크"),
                             ("i", "49", "콘텐츠"), ("i", "50", "엔터프라이즈")]),
        ("ESG Report", [("h", "Approach to ESG"), ("i", "52", "ESG Highlights"), ("i", "55", "ESG Strategies"), ("i", "56", "Goal & Progress"), ("g",),
                        ("h", "ESG Management"), ("i", "58", "ESG 추진체계"), ("i", "59", "이해관계자 소통"), ("i", "60", "이중 중대성 평가"), ("g",),
                        ("h", "ESG Priorities"), ("i", "63", "Topic 1. 개인정보보호"), ("i", "73", "Topic 2. 인적 자본 관리"),
                        ("i", "84", "Topic 3. 정보보안"), ("i", "97", "Topic 4. 온실가스·에너지"), ("g",),
                        ("h", "ESG Fundamentals"), ("i", "107", "Technology"), ("i", "135", "People"), ("i", "166", "Planet"), ("i", "175", "Principle")]),
        ("APPENDIX", [("h", "Data Book"), ("i", "195", "재무"), ("i", "200", "환경"), ("i", "203", "인적 자본"), ("g",),
                      ("h", "Index"), ("i", "205", "GRI"), ("i", "207", "SASB"), ("i", "208", "UN SDGs"), ("g",),
                      ("i", "209", "온실가스 검증의견서"), ("i", "215", "제3자 검증의견서"), ("i", "217", "수상 및 가입 협회")])]
for i, (head, rows) in enumerate(COLS):
    x0 = 0.55 + i * 2.55
    text(s, x0, 1.55, 2.4, 0.2, P(head, T("semi", 8.5, G)), check=False)
    y = 1.95
    for r in rows:
        if r[0] == "g":
            y += 0.1; continue
        if r[0] == "h":
            text(s, x0, y, 2.4, 0.2, P(r[1], T("semi", 8, INK)), check=False)
        else:
            text(s, x0, y, 0.34, 0.2, P(r[1], T("reg", 8, DIS)), check=False)
            text(s, x0 + 0.36, y, 2.05, 0.2, P(r[2], T("reg", 8, INK)), check=False)
        y += 0.215

# 03 CEO LETTER -----------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "CEO 레터 원형(p5 문법). 좌상단 굵은 리드 문장 3줄, 좌하단 인물 사진 슬롯, 우측 2단 본문. "
                                 "사진 슬롯은 톤 그라디언트 도형이니 그림으로 바꿀 때 같은 좌표(0.55, 3.25, 4.15×2.75in)에 넣는다."))
nav(s, "INTRODUCTION")
title(s, "CEO LETTER")
text(s, 0.55, 1.55, 5.6, 0.95, P("'Ambient AI'로 모든 서비스에 사용자의 맥락을 읽는\n경험을 더하고, 판매자·창작자와 함께 자라는\n생태계를 만들겠습니다.",
                                  T("bold", 12.5, INK, spc=-0.2), ls=1.32))
ph = box(s, 0.55, 3.25, 4.15, 2.75, fill=SURF)
set_fill(ph, grad=[(0, "FAFAFA"), (0.55, SURF), (1, "C8C8C8")], angle=60)
p2 = box(s, 0.55, 3.25, 4.15, 2.75, fill=WHITE)
set_fill(p2, grad=[(0, WHITE, 0.75), (0.5, WHITE, 0.15), (1, WHITE, 0.0)], kind="circle")
text(s, 0.68, 5.72, 3.0, 0.18, P("PHOTO  ·  대표이사 인물 사진으로 교체", T("med", 7, MUT, spc=0.2)), check=False)
ceo_a = [P("주주와 이해관계자 여러분, 안녕하십니까. 누리웨이 대표이사 한도윤입니다.", BODY, lsp=14, sa=7),
         P("2024년 누리웨이는 영업수익 9조 630억 원, 영업이익 1조 6,020억 원을 기록했습니다. 전년보다 각각 11.5%, 17.4% 늘어난 수치입니다. "
           "검색과 커머스가 성장을 이끌었고 핀테크·콘텐츠·엔터프라이즈 부문도 모두 매출이 늘었습니다.", BODY, lsp=14, sa=7),
         P("올해 저희는 'Ambient AI' 전략을 발표했습니다. 사용자가 검색창에 질문을 입력하기 전에 맥락을 먼저 읽고, 필요한 정보와 상품, "
           "장소를 제안하는 방식입니다. 검색에서 시작한 이 변화는 쇼핑과 지도, 광고로 이어지고 있습니다.", BODY, lsp=14)]
text(s, 6.83, 1.62, 2.95, 4.5, ceo_a)
ceo_b = [P("성장만큼 책임도 커졌습니다. 2024년 정보보호에 1,460억 원을 투자했고, Scope 1+2 온실가스 배출량을 전년보다 12.4% 줄였습니다. "
           "재생에너지 전환율은 34.8%까지 높였습니다.", BODY, lsp=14, sa=7),
         P("판매자와 창작자가 누리웨이 위에서 더 많은 수익을 내는 것이 저희 성장의 전제입니다. 창업 첫해 판매자의 결제 수수료를 면제하고, "
           "창작자 수익 배분 기준을 매년 공개하겠습니다.", BODY, lsp=14, sa=7),
         P("기술과 책임을 함께 키우는 회사가 되겠습니다. 감사합니다.", BODY, lsp=14)]
text(s, 10.05, 1.62, 2.72, 4.0, ceo_b)
text(s, 10.05, 5.55, 2.72, 0.42, [P("대표이사", T("reg", 7.5, MUT)), P("한도윤", T("semi", 11, INK, spc=1.0))], check=False)
line(s, 11.0, 5.93, 12.2, 5.78, MUT, 0.75)

# 04 OVERVIEW -------------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "개요 원형(p6 미러). 좌: 기업 소개 단락 + 반구 2개 세계지도 + Mixed-size 진출국 수. 우: 대외 ESG 평가 표(최신 연도만 그린 등급) + 기업 정보 표. "
                                 "등급 글자는 표 셀 안 텍스트이므로 셀 텍스트만 바꾼다."))
nav(s, "INTRODUCTION")
title(s, "OVERVIEW")
text(s, 0.55, 1.5, 5.3, 1.25, P("누리웨이는 국내 최대 검색 포털을 중심으로 광고, 커머스, 핀테크, 콘텐츠, 클라우드로 사업 영역을 넓혀 온 인터넷 플랫폼 기업입니다. "
                                "2024년에는 'Ambient AI' 전략을 발표하고 검색과 쇼핑, 지도, 광고 전반에 사용자의 맥락을 읽는 AI를 적용하기 시작했습니다. "
                                "웹툰과 클라우드 사업으로 17개국에 진출했으며, 각국 이용자와 창작자, 판매자가 함께 성장하는 플랫폼을 만들고 있습니다.", BODY, lsp=14))
text(s, 0.55, 2.98, 3.0, 0.2, P("글로벌 네트워크", T("semi", 9, INK)), check=False)
R = 1.38
CL, CR = (2.3, 4.6), (4.45, 4.6)
for c in (CL, CR):
    box(s, c[0] - R, c[1] - R, 2 * R, 2 * R, fill=SURF, shape="oval")
LAND_L = [[(-0.75, -0.5), (-0.45, -0.78), (0.0, -0.84), (0.32, -0.7), (0.28, -0.45), (0.1, -0.33), (0.04, -0.1), (-0.16, 0.04),
           (-0.32, -0.06), (-0.52, -0.24), (-0.72, -0.33)],
          [(0.33, -0.86), (0.58, -0.8), (0.52, -0.62), (0.38, -0.63)],
          [(0.0, 0.12), (0.3, 0.18), (0.5, 0.35), (0.4, 0.55), (0.2, 0.74), (0.08, 0.88), (0.02, 0.6), (-0.08, 0.35)]]
LAND_R = [[(-0.7, -0.5), (-0.45, -0.68), (-0.1, -0.8), (0.4, -0.78), (0.72, -0.56), (0.84, -0.3), (0.65, -0.1), (0.5, 0.05),
           (0.35, -0.04), (0.2, 0.1), (0.05, 0.0), (-0.15, -0.15), (-0.35, -0.2), (-0.55, -0.24), (-0.72, -0.35)],
          [(-0.55, -0.12), (-0.2, -0.13), (-0.05, 0.05), (-0.1, 0.35), (-0.25, 0.65), (-0.38, 0.6), (-0.45, 0.3), (-0.65, 0.05)],
          [(0.45, 0.4), (0.75, 0.38), (0.8, 0.6), (0.6, 0.7), (0.42, 0.58)],
          [(0.7, -0.38), (0.76, -0.33), (0.72, -0.2), (0.67, -0.25)]]
for c, lands in ((CL, LAND_L), (CR, LAND_R)):
    for pts in lands:
        poly(s, [(c[0] + u * R, c[1] + v * R) for u, v in pts], fill=RULE)
SITES = [(CL, -0.42, -0.42, "미국"), (CL, -0.3, -0.62, "캐나다"), (CL, -0.38, -0.12, None), (CL, 0.28, 0.42, "브라질"),
         (CR, -0.48, -0.58, "영국"), (CR, -0.44, -0.45, "프랑스"), (CR, -0.32, -0.5, None), (CR, -0.5, -0.38, None),
         (CR, -0.1, -0.16, "<사우디아라비아"), (CR, 0.18, -0.12, None), (CR, 0.6, -0.36, "한국"), (CR, 0.74, -0.3, None),
         (CR, 0.58, -0.2, None), (CR, 0.48, -0.06, None), (CR, 0.4, -0.12, None), (CR, 0.46, 0.04, "싱가포르"), (CR, 0.6, 0.1, None)]
assert len(SITES) == 17
for c, u, v, lab in SITES:
    x, y = c[0] + u * R, c[1] + v * R
    box(s, x - 0.035, y - 0.035, 0.07, 0.07, fill=G, shape="oval")
    if lab and lab.startswith("<"):
        line(s, x - 0.035, y, x - 0.16, y, INK, 0.5)
        text(s, x - 1.18, y - 0.08, 1.0, 0.16, P(lab[1:], T("reg", 7, INK), a="r"), check=False)
    elif lab:
        line(s, x + 0.035, y, x + 0.16, y, INK, 0.5)
        text(s, x + 0.18, y - 0.08, 1.0, 0.16, P(lab, T("reg", 7, INK)), check=False)
text(s, 2.0, 5.5, 2.75, 0.5, P([("전 세계 ", T("semi", 8, G)), ("17", T("bold", 30, G, spc=-0.5)), ("개국 진출", T("semi", 8, G))], a="c", ls=1.0),
     anchor="b", check=False)
text(s, 2.0, 6.02, 2.75, 0.16, P("(현지 법인·지사 소재 국가 기준)", T("reg", 7, G), a="c"), check=False)
# 대외 ESG 평가 표
text(s, 6.74, 1.5, 3.0, 0.2, P("대외 ESG 평가", T("semi", 9, INK)), check=False)
tb = Table(s, 6.74, 1.82, [2.35, 1.22, 1.22, 1.22], [0.28, 0.82, 0.82, 0.82])
for j, yv in enumerate(("2022", "2023", "2024")):
    tb.cell(0, j + 1, P(yv, T("semi" if j == 2 else "reg", 7.5, G if j == 2 else MUT), a="c"))
tb.cell(0, 0, P("", T("reg", 7.5, MUT)))
ESG_R = [("한국지속경영평가원", "", ("A", "A", "A+")), ("Global ESG Index", "", ("AA", "AA", "AAA")),
         ("Sustain Rating", "소속 산업 내 상위 비율", ("14", "12", "9"))]
for i, (org, sub, gr) in enumerate(ESG_R):
    paras = [P(org, T("semi", 8, INK))] + ([P(sub, T("reg", 7, MUT))] if sub else [])
    tb.cell(i + 1, 0, paras, anchor="t", mt=0.12)
    for j, g_ in enumerate(gr):
        cc = G if j == 2 else "C8C8C8"
        if i == 2:
            tb.cell(i + 1, j + 1, P([("TOP ", T("semi", 7, cc)), (g_, T("bold", 28, cc, spc=-0.5)), ("%", T("bold", 12, cc))], a="c", ls=1.0), ml=0.0, mr=0.0, check=False)
        else:
            tb.cell(i + 1, j + 1, P(g_, T("bold", 28, cc, spc=-0.5), a="c", ls=1.0))
        if j == 2:
            tb.fill(i + 1, j + 1, SURF)
    tb.hline(i + 1, RULE, 0.75, side="T")
tb.hline(0, INK, 0.75, side="B")
tb.hline(3, RULE, 0.75, side="B")
tb.finalize()
text(s, 6.74, 4.95, 3.0, 0.2, P("기업 정보", T("semi", 9, INK)), check=False)
text(s, 10.0, 4.97, 2.75, 0.18, P("2024년 12월 기준", T("reg", 7, MUT), a="r"), check=False)
tb = Table(s, 6.74, 5.25, [1.5, 1.5, 1.5, 1.51], [0.26, 0.32])
for j, (k, v) in enumerate((("사명", "주식회사 누리웨이"), ("설립연도", "2001년 3월"), ("대표이사", "한도윤"), ("임직원 수", "4,280명"))):
    tb.cell(0, j, P(k, T("semi", 7.5, INK)), ml=0)
    tb.cell(1, j, P(v, T("reg", 8, INK)), ml=0)
tb.hline(0, INK, 0.75, side="T"); tb.hline(0, RULE, 0.5, side="B"); tb.hline(1, RULE, 0.5, side="B")
tb.finalize()
text(s, 6.74, 5.95, 6.0, 0.4, [P("본사 위치", T("semi", 7.5, INK)), P("경기도 성남시 분당구 판교누리로 120", T("reg", 8, INK))], check=False)
foot(s, "* 평가기관명과 수치는 템플릿 예시입니다. 임직원 수는 본사 정규직 기준.", y=6.62, x=6.74)

# 05 KEY MILESTONES -------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "연혁 원형(p8 미러). 4구간 시기 라벨(16pt) 아래 짧은 수직선이 전폭 그린 수평선의 도트에 떨어진다. "
                                 "연도는 그린 Bold, 항목은 'MM. 내용' 형식. 배경은 원본 실측 #F5F5F5 회색 면이다."))
bg(s, SURF)
nav(s, "INTRODUCTION")
title(s, "KEY MILESTONES")
ERAS = [("2001-2008", [("2001", ["03. 누리웨이 설립, 검색 서비스 '누리검색' 출시"]), ("2003", ["07. 지식 문답 서비스 오픈"]),
                       ("2005", ["11. 유가증권시장 상장"]), ("2008", ["04. 블로그·카페 통합 플랫폼 개편"])]),
        ("2009-2015", [("2009", ["06. 모바일 검색 앱 출시"]), ("2011", ["09. 오픈마켓 '누리 스토어' 오픈"]),
                       ("2013", ["02. 웹툰 플랫폼 글로벌 서비스 시작"]), ("2015", ["10. 간편결제 '누리페이' 출시"])]),
        ("2016-2020", [("2016", ["05. 클라우드 사업 법인 설립"]), ("2017", ["08. AI 연구소 설립"]),
                       ("2019", ["11. 핀테크 법인 '누리파이낸셜' 출범"]), ("2020", ["12. 제2 데이터센터 착공"])]),
        ("2021-2024", [("2021", ["06. 자체 언어모델 'NURI-LM' 공개"]), ("2022", ["09. 제2 데이터센터 가동"]),
                       ("2023", ["08. 'NURI-LM 2'·생성형 검색 출시"]), ("2024", ["03. 'Ambient AI' 전략 발표", "11. 글로벌 진출 17개국 달성"])])]
line(s, 0.55, 2.5, 12.78, 2.5, G, 0.75)
for i, (era, blocks) in enumerate(ERAS):
    x0 = 0.55 + i * 3.17
    tx = x0 + 1.2
    text(s, tx - 1.3, 1.62, 2.6, 0.34, P(era, T("bold", 16, INK, spc=-0.3), a="c"), check=False)
    line(s, tx, 2.02, tx, 2.5, MUT, 0.5)
    box(s, tx - 0.04, 2.46, 0.08, 0.08, fill=G, shape="oval")
    y = 2.9
    for yr, items in blocks:
        text(s, x0, y, 1.0, 0.18, P(yr, T("bold", 8, G)), check=False); y += 0.24
        for it in items:
            mm, rest = it.split(". ", 1)
            text(s, x0, y, 2.95, 0.2, P([(mm + ". ", T("bold", 8.5, INK)), (rest, T("reg", 8.5, INK))]), check=False); y += 0.24
        y += 0.17

# 06 Ambient AI 노드 네트워크 ----------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "전략 다이어그램 원형(p10 미러). 4부문 컬러 노드가 1pt 검은 직선으로 사각형을 이루고, 그라디언트 텍스트 허브로 수렴한 뒤 옅은 보조 노드 2개로 이어진다. "
                                 "커넥터는 직선만 쓰고 화살표·곡선은 쓰지 않는다."))
bg(s, SLATE)
nav(s, "INTRODUCTION")
title(s, "개인화의 전환 'Ambient AI'", T("semi", 20, INK, spc=-0.3))
text(s, 8.04, 1.03, 4.5, 2.6, [
    P("누리웨이는 2021년 자체 언어모델 'NURI-LM'을 공개한 뒤 검색, 쇼핑, 지도, 광고에 AI 기능을 차례로 붙여 왔습니다. 2024년에는 이 흐름을 하나의 전략으로 묶은 'Ambient AI'를 발표했습니다.", T("reg", 8, INK), lsp=13, sa=6),
    P("'Ambient AI'는 사용자가 묻기 전에 맥락을 읽는 것을 목표로 합니다. 검색은 질문 의도를 파악해 요약과 출처를 함께 보여 주고, 쇼핑은 구매 이력과 계절을 반영해 상품을 제안합니다. 지도는 이동 패턴에 맞춰 장소를 추천하고, 광고는 AI 입찰로 집행 효율을 높입니다.", T("reg", 8, INK), lsp=13, sa=6),
    P("네 서비스가 같은 사용자 이해 모델을 공유하기 때문에 한 곳에서 쌓인 맥락이 다른 서비스의 추천 품질로 이어집니다.", T("reg", 8, INK), lsp=13)])
NODES = [("SEARCH", 1.36, 4.04, G_M), ("COMMERCE", 4.01, 4.04, PU), ("ADVERTISING", 1.36, 5.44, SKY), ("PLACE", 4.01, 5.44, PLACE)]
for a_, b_ in ((0, 1), (0, 2), (2, 3), (1, 3)):
    line(s, NODES[a_][1], NODES[a_][2], NODES[b_][1], NODES[b_][2], INK, 1.0)
line(s, 4.01, 4.74, 5.45, 4.74, INK, 1.0)
line(s, 8.5, 4.74, 9.46, 4.74, INK, 1.0)
line(s, 10.46, 4.74, 11.15, 4.74, INK, 1.0)
line(s, 6.95, 5.02, 6.95, 5.62, INK, 1.0)
for lab, x, y, c in NODES:
    box(s, x - 0.53, y - 0.53, 1.06, 1.06, fill=c, shape="oval", paras=P(lab, T("semi", 7.5, WHITE if c != G_M else INK, spc=0.2), a="c"), inset=0.02)
text(s, 1.9, 4.64, 1.6, 0.2, P("AI 원천 기술", T("semi", 8, INK), a="c"), check=False)
for k, (dx, dy, c) in enumerate(((0, 0, G_M), (0.13, 0, PU), (0, 0.13, SKY), (0.13, 0.13, PLACE))):
    b = box(s, 5.5 + dx, 4.55 + dy, 0.2, 0.2, fill=c, shape="oval"); set_fill(b, c, alpha=0.85)
hub = text(s, 5.9, 4.47, 2.6, 0.52, P("Ambient AI", T("bold", 22, PU, spc=-0.5)), anchor="m", check=False)
grad_text(hub, [(0, G), (0.55, PU), (1, SKY)], 0)
for cx, lab in ((9.96, "초개인화\n탐색 서비스"), (11.65, "파트너 비즈니스\n성과 극대화")):
    box(s, cx - 0.5, 4.24, 1.0, 1.0, fill=SKY_T, shape="oval", paras=P(lab, T("semi", 7.5, INK), a="c", ls=1.2), inset=0.02)
text(s, 5.95, 5.72, 2.0, 0.2, P("사용자 의도·맥락 이해", T("semi", 8, INK), a="c"), check=False)

# 07 부문 AI 인트로 풀블리드 ------------------------------------------------
s = D.slide(L_FULL, note(L_FULL, "부문 AI 인트로 원형(p11 미러). 부문 컬러 풀블리드 그라디언트 + 떠 있는 둥근 슈퍼타원 + 중앙 흰 검색바 UI 미니어처 + 하단 ∧와 부문 AI 이름. "
                                 "다른 부문은 배경 그라디언트만 그 부문 색 단계로 바꾼다(광고=스카이, 지도=플레이스 블루)."))
nav(s, "INTRODUCTION", dark=True)
pill = box(s, 2.18, 1.18, 12.4, 5.26, fill=G_D, shape="round", adj=[0.5])
set_fill(pill, grad=[(0, TEAL_SH, 0.55), (0.45, G_D, 0.55), (1, G_M, 0.35)], angle=0)
sb = box(s, 4.62, 3.45, 4.06, 0.58, fill=WHITE, shape="round", adj=[0.5])
box(s, 4.82, 3.6, 0.28, 0.28, fill=G, shape="oval")
box(s, 8.17, 3.57, 0.34, 0.34, fill=G, shape="oval")
box(s, 8.25, 3.65, 0.18, 0.18, fill=WHITE, shape="oval")
line(s, 6.56, 6.5, 6.665, 6.4, WHITE, 1.0); line(s, 6.665, 6.4, 6.77, 6.5, WHITE, 1.0)
text(s, 4.0, 6.56, 5.333, 0.45, P("Ambient Search", T("semi", 22, WHITE, spc=-0.3), a="c"), check=False)

# 08 Next Way 생태계 -------------------------------------------------------
s = D.slide(L_FULL, note(L_FULL, "생태계 원형(p19 미러). 딥 퍼플 풀블리드 그라디언트 위에 흰 헤어라인 무한 루프 2겹, 중앙 허브 원, 네 주체 라벨. "
                                 "루프는 자유형 도형이므로 크기를 바꿀 땐 그룹째 비율을 유지해 늘린다."))
bg(s, grad=[(0, PU), (0.55, PU_MID), (1, DEEP)], angle=90)
nav(s, "INTRODUCTION", dark=True)
text(s, 0.55, 0.98, 6.5, 0.3, P("끝없는 연결로 넓어지는 누리웨이의 다음 길 'Next Way'", T("semi", 15, WHITE, spc=-0.3)), check=False)
text(s, 7.48, 0.95, 5.3, 1.2, P("누리웨이는 검색에서 출발해 쇼핑, 결제, 콘텐츠, 클라우드로 서비스를 넓혀 왔습니다. 각 서비스에서 쌓인 사용자 이해는 'NURI-LM'을 거쳐 다시 모든 서비스로 돌아갑니다. "
                                "판매자는 AI 도구로 상품 등록과 마케팅을 직접 운영하고, 창작자는 콘텐츠로 수익을 얻으며, 광고주는 더 정확한 지면을 찾습니다. 기업 고객은 누리 클라우드 위에서 자사 AI 서비스를 만듭니다.",
                                T("reg", 7.5, WHITE), lsp=12))
HX, HY = 6.66, 4.87
for A_, B_ in ((5.8, 1.9), (4.35, 1.32)):
    pts = [(HX + A_ * math.cos(t), HY + B_ * math.sin(2 * t)) for t in [2 * math.pi * i / 160 for i in range(160)]]
    lp = poly(s, pts, fill=None, line=WHITE, lw=0.75, closed=True)
    line_alpha(lp, 0.75)
hb = box(s, HX - 0.82, HY - 0.82, 1.64, 1.64, fill=PU_MID, line=WHITE, lw=1.25, shape="oval",
         paras=[P("NURIWAY", T("semi", 9, WHITE), a="c"), P("AI Ecosystem", T("semi", 9, WHITE), a="c")], inset=0.02)
text(s, HX - 1.2, 2.42, 2.4, 1.25, [P(t, T("reg", 7, WHITE), a="c", ls=1.25) for t in
                                    ("NURI-LM 2", "NURI Vision", "NURI for Search", "NURI for Commerce", "NURI Studio", "NURI Cloud Box")])
for x, nm, ds in ((1.75, "판매자", "AI 도구로 상품 등록부터\n마케팅까지 직접 운영"), (3.93, "사용자·창작자", "맥락에 맞는 탐색과\n창작 수익 기회"),
                  (9.25, "광고주", "AI 입찰로\n광고 집행 효율 개선"), (11.7, "기업", "누리 클라우드로\n자사 AI 서비스 구축")):
    text(s, x - 0.95, 4.28, 1.9, 0.75, [P(nm, T("semi", 9, WHITE), a="c", sa=3), P(ds, T("reg", 7, WHITE), a="c", ls=1.25)], check=False)

# 09 섹션 슬레이트 — 중앙 패널 ---------------------------------------------
s = D.slide(L_SLATE, note(L_SLATE, "섹션 간지 원형(p20 미러). 좌 밴드·중앙 패널·우 밴드 3장의 그린 메쉬 페이드가 접힌 종이처럼 이어지고, 정중앙에 50pt 영문 챕터명. "
                                   "페이드 패널은 슬라이드에 있으니 다른 챕터에서도 복제해 제목만 바꾼다."))
nav(s, "BUSINESS REPORT")
fill_tf(s.shapes.title.text_frame, P("Business Report", T("bold", 50, INK, spc=-1.0), a="c", ls=1.0))
s.placeholders[1]._element.getparent().remove(s.placeholders[1]._element)

# 10 BUSINESS HIGHLIGHTS --------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "실적 하이라이트 원형(p21 미러). 좌: 단락 + 3개년 재무표(최신 연도 그린), 중: 거대 증감률 + 얇은 세로 막대, 우: 부문별 비중 방사형 아크 + 주식 정보 표. "
                                 "6색 동시 사용은 이 장의 아크 차트에서만 허용된다. 아크는 BLOCK_ARC 도형이라 비중이 바뀌면 각도를 다시 계산한다."))
nav(s, "BUSINESS REPORT", "Approach to Business")
title(s, "BUSINESS HIGHLIGHTS")
text(s, 0.55, 1.5, 5.2, 1.72, P("누리웨이는 2024년 검색과 커머스를 중심으로 모든 사업 부문이 성장해 영업수익 9조 630억 원을 기록했습니다. 전년 대비 11.5% 늘어난 수치이며, "
                                "영업이익은 1조 6,020억 원으로 17.4% 증가했습니다. 서치플랫폼은 생성형 검색 도입 이후 체류 시간이 늘며 광고 효율이 개선됐고, "
                                "커머스는 익일 배송과 브랜드 직영몰 확대로 거래 규모를 키웠습니다. 핀테크는 오프라인 결제처를 넓혔고, 콘텐츠는 웹툰 IP의 영상화로 해외 매출이 늘었습니다. "
                                "2025년에는 'Ambient AI'를 전 서비스로 확장합니다.", BODY, lsp=14))
text(s, 0.55, 2.95, 2.5, 0.2, P("주요 재무 성과", T("semi", 9, INK)), check=False)
text(s, 3.2, 2.97, 2.55, 0.18, P("* 연결재무제표 기준", T("reg", 7, MUT), a="r"), check=False)
OP, COST, NI = (11980, 13640, 16020), tuple(r - o for r, o in zip(REV, (11980, 13640, 16020))), (7860, 9920, 12410)
AS, LI = (334500, 358200, 382700), (101300, 112900, 119500)
EQ = tuple(a - l for a, l in zip(AS, LI))
FIN = [("요약 포괄손익계산서", "(단위: 억 원)", [("영업수익", REV), ("영업비용", COST), ("영업이익", OP), ("당기순이익", NI)]),
       ("요약 재무상태표", "(단위: 억 원)", [("자산총계", AS), ("부채총계", LI), ("자본총계", EQ)]),
       ("수익성 지표", "(단위: %)", [("영업이익률", tuple(round(o / r * 100, 1) for o, r in zip(OP, REV))),
                                    ("당기순이익률", tuple(round(n / r * 100, 1) for n, r in zip(NI, REV)))])]
rows_h, spec = [], []
for g_, u_, rows in FIN:
    rows_h.append(0.27); spec.append(("h", g_, u_))
    for r in rows:
        rows_h.append(0.225); spec.append(("r",) + r)
tb = Table(s, 0.55, 3.2, [2.3, 0.97, 0.97, 0.96], rows_h)
for i, sp in enumerate(spec):
    if sp[0] == "h":
        tb.cell(i, 0, P([(sp[1], T("semi", 7.5, INK)), ("  " + sp[2], T("reg", 6.5, MUT))]), ml=0, anchor="b")
        for j, yv in enumerate(("2022", "2023", "2024")):
            tb.cell(i, j + 1, P(yv, T("semi" if j == 2 else "reg", 7, G if j == 2 else MUT), a="r"), anchor="b")
        tb.hline(i, INK, 0.75, side="B")
    else:
        tb.cell(i, 0, P(sp[1], T("reg", 7.5, INK)), ml=0.1)
        for j, v in enumerate(sp[2]):
            tb.cell(i, j + 1, P(f"{v:,.1f}" if isinstance(v, float) else f"{v:,}", T("semi" if j == 2 else "reg", 7.5, G if j == 2 else INK), a="r"))
tb.finalize()
# 중: 영업수익
text(s, 6.45, 1.5, 2.2, 0.2, P("영업수익", T("semi", 9, INK)), check=False)
text(s, 6.45, 1.7, 2.2, 0.16, P("(단위: 억 원)", T("reg", 7, MUT)), check=False)
gr = round((REV[2] / REV[1] - 1) * 100, 1)
text(s, 6.45, 1.95, 2.2, 0.5, P(f"{gr}%↑", T("bold", 28, G, spc=-0.5)), check=False)
text(s, 6.45, 2.45, 2.2, 0.16, P("전년 대비", T("reg", 7, G)), check=False)
col_chart(s, 6.3, 2.75, 2.25, 3.55, ["2022", "2023", "2024"], REV, 2, G_M, 100000)
# 우: 부문 비중 방사형 아크
text(s, 9.2, 1.5, 2.6, 0.2, P("사업부문별 영업수익 비중", T("semi", 9, INK)), check=False)
text(s, 11.3, 1.52, 1.48, 0.16, P("* 2024년 기준", T("reg", 7, MUT), a="r"), check=False)
CX, CY, RG = 10.98, 3.3, 1.05
box(s, CX - RG, CY - RG, 2 * RG, 2 * RG, None, RULE, 0.5, shape="oval")
a0 = 0.0
for nm, v, c, r, t in SEG:
    pct = round(v / REV[2] * 100, 1)
    a1 = a0 + v / REV[2] * 360
    x1, y1 = pol(CX, CY, RG, a0)
    line(s, CX, CY, x1, y1, SPOKE, 0.5)
    r = r * RG / 1.1
    b = box(s, CX - r, CY - r, 2 * r, 2 * r, fill=c, shape="arc",
            adj=[((270 + a0) % 360) * 0.6, ((270 + a1) % 360) * 0.6, t / (2 * r)])
    if nm != "기타":
        lx, ly = pol(CX, CY, RG + 0.34, (a0 + a1) / 2)
        text(s, lx - 0.55, ly - 0.17, 1.1, 0.34, [P(nm, T("reg", 7, INK), a="c"), P(f"{pct:.1f}%", T("reg", 7, MUT), a="c")], check=False)
    a0 = a1
text(s, 9.2, 5.0, 2.0, 0.2, P("주식 정보", T("semi", 9, INK)), check=False)
tb = Table(s, 9.2, 5.28, [1.39, 0.73, 0.73, 0.73], [0.25, 0.21, 0.21, 0.21])
tb.cell(0, 0, P([("주식 동향", T("semi", 7.5, INK)), ("  (단위: 원)", T("reg", 6.5, MUT))]), ml=0, anchor="b")
for j, yv in enumerate(("2022", "2023", "2024")):
    tb.cell(0, j + 1, P(yv, T("semi" if j == 2 else "reg", 7, G if j == 2 else MUT), a="r"), anchor="b")
for i, (k, vs) in enumerate((("최고가", (312000, 248500, 226000)), ("최저가", (158000, 171500, 152000)), ("연말 종가", (179500, 231000, 198500)))):
    tb.cell(i + 1, 0, P(k, T("reg", 7.5, INK)), ml=0.1)
    for j, v in enumerate(vs):
        tb.cell(i + 1, j + 1, P(f"{v:,}", T("semi" if j == 2 else "reg", 7.5, G if j == 2 else INK), a="r"))
tb.hline(0, INK, 0.75, side="B")
tb.finalize()

# 11 BUSINESS MODEL -------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "비즈니스 모델 원형(p22 미러). 좌: 12분할 휠(외곽 그린 틴트 링, 회색 스포크, 중앙 회사명), 우: 3단 서비스 목록(그린 헤드 + 설명 2줄). "
                                 "휠 칸의 점 색은 부문 컬러이며, 칸 수를 바꾸면 스포크 각도(360/n)를 다시 계산한다."))
nav(s, "BUSINESS REPORT", "Approach to Business")
title(s, "BUSINESS MODEL")
WX, WY, RO, RI = 2.95, 4.2, 2.05, 0.82
box(s, WX - RO - 0.07, WY - RO - 0.07, 2 * RO + 0.14, 2 * RO + 0.14, None, G_LL, 3.0, shape="oval")
box(s, WX - RO, WY - RO, 2 * RO, 2 * RO, WHITE, RULE, 0.75, shape="oval")
WHEEL = [("검색", G), ("피드", G), ("광고", G), ("지도", PLACE), ("스토어", PU), ("직영몰", PU), ("익일 배송", PU),
         ("누리페이", MINT), ("웹툰", CORAL), ("라이브", CORAL), ("클라우드", SKY), ("협업툴", SKY)]
n = len(WHEEL)
for i, (lab, c) in enumerate(WHEEL):
    a = 360 / n * i
    x1, y1 = pol(WX, WY, RI, a); x2, y2 = pol(WX, WY, RO, a)
    line(s, x1, y1, x2, y2, SPOKE, 0.5)
    mx, my = pol(WX, WY, (RI + RO) / 2 + 0.05, a + 180 / n)
    box(s, mx - 0.09, my - 0.2, 0.18, 0.18, fill=c, shape="oval")
    text(s, mx - 0.5, my + 0.02, 1.0, 0.17, P(lab, T("med", 7, INK), a="c"), check=False)
box(s, WX - RI, WY - RI, 2 * RI, 2 * RI, WHITE, RULE, 0.75, shape="oval", paras=P("NURIWAY", T("black", 12, DIS, spc=0.3), a="c"), inset=0.02)
SERV = [[("검색", "생성형 요약과 출처 링크를 함께 보여 주는 통합 검색"), ("피드", "관심사 기반 숏폼·블로그 추천 피드"),
         ("광고", "검색·피드 지면의 성과형 광고와 AI 입찰"), ("지도", "장소 리뷰, 예약, 길찾기를 한 화면에서")],
        [("누리 스토어", "62만 판매자가 입점한 오픈마켓"), ("브랜드 직영몰", "제조사·브랜드가 직접 운영하는 공식몰"),
         ("익일 배송", "물류 파트너와 연계해 다음 날 도착을 약속하는 배송"), ("누리페이", "온·오프라인 간편결제와 포인트 적립")],
        [("웹툰", "17개국에서 서비스하는 웹툰·웹소설 플랫폼"), ("라이브", "창작자와 브랜드의 실시간 방송 커머스"),
         ("누리 클라우드", "AI 학습·추론 인프라와 공공 클라우드"), ("협업툴", "메신저·메일·드라이브를 묶은 업무 도구")]]
for ci, col in enumerate(SERV):
    x0 = 5.85 + ci * 2.33
    for ri, (hd, ds) in enumerate(col):
        y0 = 1.62 + ri * 1.18
        text(s, x0, y0, 2.15, 0.2, P(hd, T("semi", 8.5, G)), check=False)
        text(s, x0, y0 + 0.25, 2.1, 0.5, P(ds, T("reg", 8, INK), lsp=12.5))
    if ci:
        line(s, x0 - 0.17, 1.62, x0 - 0.17, 6.0, RULE, 0.5)

# 12 섹션 슬레이트 — 가장자리 페이드 ---------------------------------------
s = D.slide(L_SLATE, note(L_SLATE, "섹션 간지 변형(p23 미러). 좌우 가장자리에서만 그린이 번지고 화면 95%는 흰 캔버스. 정중앙 50pt 제목 아래 하위 장 이름 2줄. "
                                   "레이아웃의 중앙 패널 페이드를 '배경 그래픽 숨기기'로 끄고 가장자리 페이드와 크롬을 슬라이드에 직접 둔 장이다."))
hide_layout_shapes(s)
for shp in mesh(s, "edge"):
    to_back(shp)
slide_chrome(s)
nav(s, "BUSINESS REPORT", "Business Portfolio")
fill_tf(s.shapes.title.text_frame, P("Business Portfolio", T("bold", 50, INK, spc=-1.0), a="c", ls=1.0))
fill_tf(s.placeholders[1].text_frame, [P("Value Creation in Business", T("semi", 9, INK), a="c", ls=1.6),
                                       P("Building Our Tomorrow", T("semi", 9, INK), a="c", ls=1.6)])


# 13·14 데이터 카드 2x2 ----------------------------------------------------
def data_card(seg, kick, c_txt, c_fill, share, tl, tr1, tr2, vals23_24, quarters, icon):
    s = D.slide(L_CARD, note(L_CARD, "부문 데이터 카드 원형(p24·p27 미러). 2x2 카드 = 좌상 파이+Mixed-size 지표 / 우상 거대 솔리드 원 KPI + 픽토그램 KPI / "
                                     "좌하 2개년 가로 막대 + 증감률 / 우하 분기 막대 + 합계. 부문을 바꿀 땐 부문 컬러 한 색만 교체하고, 한 장에 두 부문 색을 섞지 않는다."))
    nav(s, "BUSINESS REPORT", "Business Portfolio")
    body_ph(s, kick, T("semi", 10, INK))
    title(s, seg, CARD_H1, w=8.0, h=0.44)
    chip = box(s, 10.83, 0.98, 1.95, 0.25, WHITE, SPOKE, 0.5, shape="round", adj=[0.3])
    box(s, 10.95, 1.06, 0.09, 0.09, None, INK, 0.75)
    text(s, 11.1, 1.02, 1.65, 0.17, P("Sustainable Business Practice", T("med", 7, INK)), check=False)
    box(s, 0.55, 1.83, 5.45, 4.61, fill=WHITE)
    box(s, 6.08, 1.83, 6.7, 4.61, fill=WHITE)
    line(s, 0.75, 4.13, 5.8, 4.13, RULE, 0.75); line(s, 6.28, 4.13, 12.58, 4.13, RULE, 0.75)
    line(s, 9.43, 2.0, 9.43, 3.95, RULE, 0.75)

    def ptitle(xc, y, t1, t2=None):
        text(s, xc - 1.6, y, 3.2, 0.2, P(t1, T("semi", 8.5, INK), a="c"), check=False)
        if t2:
            text(s, xc - 1.6, y + 0.2, 3.2, 0.16, P(t2, T("reg", 6.5, INK), a="c"), check=False)
    # 좌상
    ptitle(3.27, 2.0, tl[0])
    pie_chart(s, 1.78, 3.2, 1.45, share, c_fill, seg)
    line(s, 2.62, 3.2, 3.95, 3.2, SPOKE, 0.75)
    text(s, 3.95, 2.82, 1.95, 0.16, P(tl[1], T("reg", 6.5, MUT), a="c"), check=False)
    text(s, 3.95, 3.0, 1.95, 0.42, mixed(tl[2], c_txt, 18, 7.5), anchor="t", check=False)
    # 우상 1: 솔리드 원
    ptitle(7.755, 2.0, tr1[0], tr1[1])
    box(s, 7.755 - 0.78, 2.5, 1.56, 1.56, fill=c_fill, shape="oval")
    text(s, 7.755 - 0.78, 2.5, 1.56, 1.56, P(tr1[2], a="c", ls=1.0), anchor="m", check=False)
    # 우상 2: 픽토그램
    ptitle(11.105, 2.0, tr2[0], tr2[1])
    icon(s, 11.105, 2.98)
    text(s, 10.0, 3.35, 2.2, 0.45, mixed(tr2[2], INK, 22, 7.5), check=False)
    # 좌하: 2개년
    ptitle(3.27, 4.27, tl[3], "(단위: 억 원)")
    g23, g24 = vals23_24
    rate = round((g24 / g23 - 1) * 100, 1)
    vmax = g24 * 1.16
    hx, hy, hw, hh, hpl = 0.75, 5.1, 5.05, 1.05, (0.1, 0.0, 0.78, 1.0)
    hbar_chart(s, hx, hy, hw, hh, ["2023", "2024"], (g23, g24), 1, c_fill, vmax, gap=500, pl=hpl)
    cy_, bh_, vx_, _ = bar_geom(hx, hy, hw, hh, hpl, 2, 500, vmax, horizontal=True)
    ex = vx_(g24) + 0.42
    text(s, 4.5, 4.62, 1.3, 0.36, P(f"{rate}%", T("bold", 18, c_txt, spc=-0.3), a="r"), check=False)
    text(s, 4.5, 4.95, 1.3, 0.15, P("전년 대비", T("reg", 6.5, c_txt), a="r"), check=False)
    line(s, min(ex, 5.72), 5.12, min(ex, 5.72), cy_(1) - bh_ / 2 - 0.02, c_txt, 0.75)
    box(s, min(ex, 5.72) - 0.035, 5.08, 0.07, 0.07, WHITE, c_txt, 0.75, shape="oval")
    # 우하: 분기
    ptitle(9.43, 4.27, "분기별 매출", "(단위: 억 원)")
    qmax = max(quarters) * 1.18
    hbar_chart(s, 6.35, 4.85, 4.3, 1.35, ["Q1", "Q2", "Q3", "Q4"], quarters, 3, c_fill, qmax, gap=500, pl=(0.08, 0.0, 0.8, 1.0))
    text(s, 10.6, 5.08, 2.0, 0.6, P(f"{sum(quarters):,}", T("bold", 30, INK, spc=-0.6), a="r"), anchor="m", check=False)
    foot(s, "* 2024년 기준. 매출 비중은 연결 영업수익 9조 630억 원 대비.", y=6.53)
    return s


def icon_play(s, cx, cy):
    box(s, cx - 0.24, cy - 0.24, 0.48, 0.42, fill=G_M, shape="round", adj=[0.18])
    box(s, cx - 0.12, cy - 0.13, 0.24, 0.2, fill=WHITE, line=None, shape="oval")
    box(s, cx - 0.04, cy - 0.08, 0.1, 0.1, fill=G_M, shape="tri", rot=90)


def icon_bag(s, cx, cy):
    poly(s, [(cx - 0.26, cy - 0.12), (cx + 0.26, cy - 0.12), (cx + 0.2, cy + 0.2), (cx - 0.2, cy + 0.2)], fill=PU_M)
    box(s, cx - 0.16, cy - 0.34, 0.32, 0.44, fill=PU, shape="arc", adj=[108.0, 0.0, 0.12])
    box(s, cx + 0.1, cy + 0.04, 0.2, 0.2, fill=PU, line=WHITE, lw=1.0, shape="oval")


SEARCH_SHARE = round(SEG[0][1] / REV[2] * 100, 1)
COM_SHARE = round(SEG[1][1] / REV[2] * 100, 1)
QS, QC = (8210, 8470, 8690, 9190), (5820, 6010, 6150, 6500)
assert sum(QS) == SEG[0][1] and sum(QC) == SEG[1][1]
data_card("SEARCH PLATFORM", "Value Creation in Business", G, G_M, SEARCH_SHARE,
          ("서치플랫폼 매출 비중", "누리웨이 일평균 방문자", [("3", "b"), ("천 ", "s"), ("9", "b"), ("백만 명", "s")], "서치플랫폼 부문 매출액 및 연 성장률"),
          ("숏폼 크리에이터 콘텐츠 생산량", "(2024년 기준, 누적)",
           [("320", T("bold", 30, INK, spc=-0.6)), (" 만 개 ", T("semi", 9, INK)), ("+", T("bold", 22, INK))]),
          ("월평균 일간 숏폼 재생 수", "(2024년 12월 기준)", [("1", "b"), ("억 ", "s"), ("4", "b"), ("천만 회", "s")]),
          (31450, SEG[0][1]), QS, icon_play)
data_card("COMMERCE", "Value Creation in Business", PU, PU_M, COM_SHARE,
          ("커머스 매출 비중", "누리 스토어 월간 방문자 (2024년 10월 기준)", [("1", "b"), ("천 ", "s"), ("8", "b"), ("백만 명", "s")], "커머스 부문 매출액 및 연 성장률"),
          ("커머스 거래액", "(2024년 기준)", [("41.6", T("bold", 30, INK, spc=-0.6)), (" 조 원", T("semi", 9, INK))]),
          ("입점 스토어 수", "(2024년 12월 기준)", [("62", "b"), ("만 개 ", "s"), ("+", "b")]),
          (21900, SEG[1][1]), QC, icon_bag)

# 15 부문 지속가능 실천 — 사진 + 인용 --------------------------------------
s = D.slide(L_CARD, note(L_CARD, "부문 지속가능 실천 원형(p47 미러). 상단 사진 슬롯(톤 그라디언트) 위 흰 부문명·해시태그, 하단 부문 컬러 면 위 굵은 인용 헤드라인 2개와 2단 본문. "
                                 "사진은 같은 좌표(0.93, 1.05, 11.47×3.03in)에 넣고, 하단 면 색은 부문 틴트(커머스 #A99BFF)로 바꾼다."))
bg(s, PHOTO_BG)
nav(s, "BUSINESS REPORT", "Sustainable Business Practices")
s.shapes.title._element.getparent().remove(s.shapes.title._element)
s.placeholders[1]._element.getparent().remove(s.placeholders[1]._element)
ph = box(s, 0.93, 1.05, 11.47, 3.03, fill=INK)
set_fill(ph, grad=[(0, INK), (0.5, MUT), (1, "C8C8C8")], angle=20)
sh = box(s, 0.93, 1.05, 11.47, 3.03, fill=INK); set_fill(sh, grad=[(0, INK, 0.55), (0.6, INK, 0.0), (1, INK, 0.0)], angle=0)
text(s, 1.15, 3.78, 4.0, 0.18, P("PHOTO  ·  부문 사업 현장 사진으로 교체", T("med", 7, WHITE, spc=0.2)), check=False)
text(s, 2.58, 2.2, 3.5, 0.5, P("Commerce", T("semi", 22, WHITE, spc=-0.3)), check=False)
text(s, 10.1, 1.72, 2.2, 1.2, [P(h, T("semi", 10, WHITE), ls=1.25) for h in ("#소상공인성장", "#안심결제", "#위조상품차단", "#지역판로연결")], check=False)
box(s, 0.93, 4.08, 11.47, 2.92, fill=PU_M)
QSTYLE = T("bold", 12.5, INK, spc=-0.3)
text(s, 1.96, 4.3, 5.9, 0.62, P("“소상공인과 함께 자라는\n거래 생태계를 만듭니다.”", QSTYLE, ls=1.2), check=False)
B7 = T("reg", 7.5, INK)
B7b = T("semi", 7.5, INK)
text(s, 1.96, 5.02, 3.0, 2.0, [P("누리웨이는 판매자가 데이터와 도구를 직접 다루며 성장하도록 창업 첫해부터 단계별 지원을 이어 가고 있습니다. 입점 스토어는 2024년 말 62만 개를 넘었습니다.", B7, lsp=11.5, sa=5),
                               P("• 창업 첫해 수수료 면제", B7b, lsp=11.5),
                               P("첫해 매출 1억 원 이하 판매자의 결제 수수료를 면제했습니다.", B7, lsp=11.5, indent=0.1, sa=4),
                               P("• 판매자 데이터 리포트", B7b, lsp=11.5),
                               P("유입 경로와 재구매율을 주간 단위로 제공합니다.", B7, lsp=11.5, indent=0.1)])
text(s, 5.2, 5.02, 2.7, 2.0, [P("• 소상공인 AI 도구 무상 제공", B7b, lsp=11.5),
                              P("상품 설명 작성과 이미지 보정에 쓰는 AI 도구를 무상으로 열었습니다.", B7, lsp=11.5, indent=0.1, sa=4),
                              P("• 지역 판매자 판로 연결", B7b, lsp=11.5),
                              P("지역 특산물 기획전을 연 4회 운영해 판로를 넓혔습니다.", B7, lsp=11.5, indent=0.1)])
text(s, 8.35, 4.3, 3.9, 0.62, P("“안심하고 쇼핑할 수 있는\n건강한 거래 환경을 만듭니다.”", QSTYLE, ls=1.2), check=False)
text(s, 8.35, 5.02, 3.6, 2.0, [P("구매자가 믿고 결제하도록 판매자 검증과 분쟁 조정 절차를 강화했습니다.", B7, lsp=11.5, sa=5),
                               P("• 위조 상품 사전 차단", B7b, lsp=11.5),
                               P("AI 이미지 대조로 위조 의심 상품을 등록 단계에서 걸러 냅니다.", B7, lsp=11.5, indent=0.1, sa=4),
                               P("• 분쟁 조정 전담 조직 운영", B7b, lsp=11.5),
                               P("구매자와 판매자의 분쟁을 영업일 3일 안에 1차 조정합니다.", B7, lsp=11.5, indent=0.1, sa=4),
                               P("• 안심결제 보호 범위 확대", B7b, lsp=11.5),
                               P("배송 사고와 판매자 연락 두절 시 결제 금액을 보상합니다.", B7, lsp=11.5, indent=0.1)])

# 16 섹션 슬레이트 — ESG ----------------------------------------------------
s = D.slide(L_SLATE, note(L_SLATE, "섹션 간지(p20 문법) — ESG Report 챕터. 중앙 패널 메쉬 페이드를 그대로 쓰고 제목과 하위 장 목록만 바꾼다."))
nav(s, "ESG REPORT")
fill_tf(s.shapes.title.text_frame, P("ESG Report", T("bold", 50, INK, spc=-1.0), a="c", ls=1.0))
fill_tf(s.placeholders[1].text_frame, [P("Approach to ESG  ·  ESG Management", T("semi", 9, INK), a="c", ls=1.6),
                                       P("ESG Priorities  ·  ESG Fundamentals", T("semi", 9, INK), a="c", ls=1.6)])

# 17 ESG HIGHLIGHTS -------------------------------------------------------
s = D.slide(L_PAGE, note(L_PAGE, "ESG 하이라이트 원형(p21 표 문법 + p24 2개년 막대 문법). 좌: 단락 + E·S·G 3개년 지표표, 중: 거대 감축률 + 얇은 세로 막대, 우: 2개년 가로 막대 2세트. "
                                 "최신 연도 값만 그린으로 칠하고 나머지는 무채색으로 둔다."))
nav(s, "ESG REPORT")
title(s, "ESG HIGHLIGHTS")
GHG = (152400, 141800, 124200); REN = (18.2, 26.5, 34.8); SEC = (1180, 1290, 1460)
ghg_r = round((1 - GHG[2] / GHG[1]) * 100, 1); sec_r = round((SEC[2] / SEC[1] - 1) * 100, 1); ren_d = round(REN[2] - REN[1], 1)
text(s, 0.55, 1.5, 5.2, 1.5, P(f"누리웨이는 2024년 개인정보보호, 인적 자본, 정보보안, 기후 대응을 4대 중점 주제로 정하고 연간 목표를 공개했습니다. "
                               f"Scope 1+2 온실가스 배출량은 12만 4,200톤으로 전년보다 {ghg_r}% 줄었고, 재생에너지 전환율은 {REN[2]}%로 높아졌습니다. "
                               f"정보보호 투자는 1,460억 원으로 전년 대비 {sec_r}% 늘렸습니다. 이사회는 사외이사 비율 62.5%를 유지하며 ESG위원회에서 분기마다 목표 이행을 점검합니다.",
                               BODY, lsp=14))
text(s, 0.55, 3.12, 2.5, 0.2, P("ESG 핵심 지표", T("semi", 9, INK)), check=False)
ESGT = [("환경", [("온실가스 배출량 (Scope 1+2)", "tCO2eq", GHG), ("재생에너지 전환율", "%", REN)]),
        ("사회", [("임직원 수", "명", (3960, 4120, 4280)), ("여성 관리자 비율", "%", (24.1, 25.6, 27.3)), ("정보보호 투자액", "억 원", SEC)]),
        ("지배구조", [("사외이사 비율", "%", (57.1, 62.5, 62.5)), ("이사회 출석률", "%", (96.4, 97.8, 98.6))])]
rows_h, spec = [0.25], [("top",)]
for g_, rows in ESGT:
    rows_h.append(0.24); spec.append(("h", g_))
    for r in rows:
        rows_h.append(0.215); spec.append(("r",) + r)
tb = Table(s, 0.55, 3.38, [2.2, 0.85, 0.72, 0.72, 0.71], rows_h)
for i, sp in enumerate(spec):
    if sp[0] == "top":
        tb.cell(i, 0, P("구분", T("reg", 7, MUT)), ml=0, anchor="b"); tb.cell(i, 1, P("단위", T("reg", 7, MUT)), anchor="b")
        for j, yv in enumerate(("2022", "2023", "2024")):
            tb.cell(i, j + 2, P(yv, T("semi" if j == 2 else "reg", 7, G if j == 2 else MUT), a="r"), anchor="b")
        tb.hline(i, INK, 0.75, side="B")
    elif sp[0] == "h":
        tb.cell(i, 0, P(sp[1], T("semi", 7.5, INK)), ml=0, anchor="b")
        tb.hline(i, RULE, 0.5, side="B")
    else:
        tb.cell(i, 0, P(sp[1], T("reg", 7.5, INK)), ml=0.1)
        tb.cell(i, 1, P(sp[2], T("reg", 7, MUT)))
        for j, v in enumerate(sp[3]):
            tb.cell(i, j + 2, P(f"{v:,.1f}" if isinstance(v, float) else f"{v:,}", T("semi" if j == 2 else "reg", 7.5, G if j == 2 else INK), a="r"))
tb.finalize()
text(s, 6.45, 1.5, 2.4, 0.2, P("온실가스 배출량", T("semi", 9, INK)), check=False)
text(s, 6.45, 1.7, 2.4, 0.16, P("(Scope 1+2, 단위: 천 tCO2eq)", T("reg", 7, MUT)), check=False)
text(s, 6.45, 1.95, 2.2, 0.5, P(f"{ghg_r}%↓", T("bold", 28, G, spc=-0.5)), check=False)
text(s, 6.45, 2.45, 2.2, 0.16, P("전년 대비", T("reg", 7, G)), check=False)
col_chart(s, 6.3, 2.75, 2.25, 3.55, ["2022", "2023", "2024"], tuple(v / 1000 for v in GHG), 2, G_M, 175, fmt="0.0")


def two_year(s, x, y, ttl, unit, v23, v24, big, fmt):
    text(s, x, y, 2.4, 0.2, P(ttl, T("semi", 9, INK)), check=False)
    text(s, x, y + 0.2, 2.4, 0.16, P(unit, T("reg", 7, MUT)), check=False)
    text(s, x + 1.9, y - 0.02, 1.68, 0.4, P(big, T("bold", 18, G, spc=-0.3), a="r"), check=False)
    text(s, x + 1.9, y + 0.36, 1.68, 0.15, P("전년 대비", T("reg", 6.5, G), a="r"), check=False)
    hbar_chart(s, x - 0.05, y + 0.55, 3.65, 0.95, ["2023", "2024"], (v23, v24), 1, G_M, v24 * 1.2, fmt=fmt, gap=500, pl=(0.13, 0.0, 0.75, 1.0))
    line(s, x, y + 1.62, x + 3.58, y + 1.62, RULE, 0.5)


two_year(s, 9.2, 1.5, "재생에너지 전환율", "(단위: %)", REN[1], REN[2], f"+{ren_d}%p", "0.0")
two_year(s, 9.2, 3.45, "정보보호 투자액", "(단위: 억 원)", SEC[1], SEC[2], f"{sec_r}%", "#,##0")
foot(s, "* 2024년 기준. 온실가스 배출량은 제3자 검증 완료 수치(템플릿 예시).", y=6.62)

# 18 뒤표지 -----------------------------------------------------------------
s = D.slide(L_COVER, note(L_COVER, "뒤표지 원형(표지 문법 반전). 메쉬 페이드 패널을 좌우 반전해 깔고, 좌상단 보고서명·좌하단 발행 정보·우하단 워드마크만 둔다. "
                                 "발행 정보 문구만 바꾸고 패널 비율은 건드리지 않는다."))
hide_layout_shapes(s)
for ph_ in list(s.placeholders):
    ph_._element.getparent().remove(ph_._element)
mesh(s, "back")
text(s, 0.55, 0.55, 6.0, 1.2, [P("INTEGRATED", T("bold", 40, INK, spc=-1.0), ls=0.95), P("REPORT 2025", T("bold", 40, INK, spc=-1.0), ls=0.95)], check=False)
text(s, 0.55, 5.6, 5.5, 1.3, [P("발행처  주식회사 누리웨이 ESG전략실", T("reg", 8, INK), lsp=13),
                              P("주소  경기도 성남시 분당구 판교누리로 120", T("reg", 8, INK), lsp=13),
                              P("문의  esg@nuriway.example", T("reg", 8, INK), lsp=13),
                              P("발행  2025년 6월", T("reg", 8, INK), lsp=13)])
text(s, 9.9, 6.86, 3.0, 0.4, P("NURIWAY", T("black", 19, INK, spc=0.3), a="r"), check=False)

D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "contents", "ceo-letter", "overview", "key-milestones", "ai-node-network", "segment-ai-intro",
         "ecosystem-infinity-loop", "section-slate-panel", "business-highlights", "business-model-wheel", "section-slate-edge",
         "data-card-2x2-search", "data-card-2x2-commerce", "segment-practice-photo-quotes", "section-slate-esg",
         "esg-highlights", "back-cover"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 13, 10, 7, 6, 15], open(os.path.join(HERE, "_preview.json"), "w"))
for w in WARN:
    print("WARN", w)
print("cover_pt", COVER_PT, "slides", len(NAMES))
