# -*- coding: utf-8 -*-
"""컨피던트 컬러블록 v5 — 가상 패션 브랜드 '모드폼(MODEFORM)' 2027 브랜드 전략·캠페인 플랜 템플릿."""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit
from lxml import etree
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 평면 틴트) ──
OR, CO, GR = "F0531C", "1D4ED8", "1B6E4A"
INK, MU, BD, NB, W = "141414", "6E6E6E", "E0E0E0", "C9C9C9", "FFFFFF"
OR35, CO35, CO65 = "F58F6B", "6C8CE6", "B0C1F1"   # 원본 data_on_block '흰 35%'를 평면 hex로 환산
OR15, CO_SH = "FDE5DD", "1942B8"                  # 오렌지 15% 틴트(정보 구역), 코발트 85% 셰이드(블록 위 구역)

D9 = face("archivo", 900)   # Archivo Black + Pretendard Black
D8 = face("archivo", 800)   # Archivo ExtraBold + Pretendard ExtraBold
A7, A6, A5, A4 = "archivo-700", "archivo-600", "archivo-500", "archivo-400"   # A7은 라틴 전용

D = Deck({"name": "Confident Color Block",
          "colors": {"dk1": INK, "lt1": W, "dk2": MU, "lt2": BD, "accent1": OR, "accent2": CO,
                     "accent3": GR, "accent4": NB, "accent5": OR35, "accent6": CO35,
                     "hlink": CO, "folHlink": GR},
          "major": "Archivo ExtraBold", "minor": "Archivo"})


def patch_theme_fonts(prs, major=("Archivo ExtraBold", "Pretendard ExtraBold"), minor=("Archivo", "Pretendard")):
    """테마 폰트의 latin/ea 분리(kit은 같은 서체를 둘 다에 넣음)."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for kind, (lat, ea) in (("majorFont", major), ("minorFont", minor)):
        f = root.find(".//a:fontScheme/a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        cs = f.find("a:cs", ns)
        if cs is not None:
            cs.set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


patch_theme_fonts(D.prs)
L1, L2, L3, L4, L5 = "CB 01 표지", "CB 02 헤드라인 · 흰 면", "CB 03 컬러 컬럼", "CB 04 간지 · 컬러 필드", "CB 05 풀블리드 · 자유"
D.keep_layouts({0: L1, 5: L2, 3: L3, 2: L4, 6: L5})
bg(D.prs.slide_master, color=W)
TT = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)


def strip_ph(lo, keep):
    for p in list(lo.placeholders):
        if p.placeholder_format.type not in keep:
            p._element.getparent().remove(p._element)


def ph(lo, types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types][0]


strip_ph(D.layouts[L1], TT + (PP_PLACEHOLDER.SUBTITLE,))
strip_ph(D.layouts[L2], TT)
strip_ph(D.layouts[L3], TT)
strip_ph(D.layouts[L4], TT + (PP_PLACEHOLDER.BODY,))
strip_ph(D.layouts[L5], ())

GEOM = {  # 플레이스홀더 좌표(인치)
    L1: (0.7, 1.15, 6.7, 2.1), "L1sub": (9.75, 2.45, 2.88, 1.0),
    L2: (0.7, 0.85, 11.93, 1.05), L3: (0.7, 1.15, 4.45, 2.3),
    L4: (0.7, 1.35, 8.0, 1.25), "L4body": (0.7, 2.75, 6.8, 0.9),
}
style_placeholder(ph(D.layouts[L1], TT), *GEOM[L1], 56, D9, W, spc=-1.5, ls=1.02, prompt="표지 제목 두 줄")
style_placeholder(ph(D.layouts[L1], (PP_PLACEHOLDER.SUBTITLE,)), *GEOM["L1sub"], 20, D8, INK, ls=1.15, prompt="문서 이름")
style_placeholder(ph(D.layouts[L2], TT), *GEOM[L2], 30, D8, INK, spc=-0.6, ls=1.05, prompt="결론 문장 헤드라인(최대 2줄)")
style_placeholder(ph(D.layouts[L3], TT), *GEOM[L3], 32, D8, W, spc=-0.6, ls=1.08, prompt="컬러 컬럼 헤드라인")
style_placeholder(ph(D.layouts[L4], TT), *GEOM[L4], 64, D9, W, spc=-1.5, ls=1.0, prompt="섹션 이름")
style_placeholder(ph(D.layouts[L4], (PP_PLACEHOLDER.BODY,)), *GEOM["L4body"], 18, A6, W, ls=1.3, prompt="섹션이 답할 질문 한 줄")


# ── 시그니처 모티프: 픽셀 엣지 — 블록의 한 변이 줄어드는 정사각형 열로 풀린다 ──
def pixel_edge(target, x0, y0, length, color, direction="right", cell=0.375, sizes=(0.30, 0.22, 0.14, 0.07)):
    n = int(math.ceil(length / cell - 1e-6))
    out = []
    for k, sz in enumerate(sizes):
        for r in range(n):
            if direction == "right":
                cx, cy = x0 + cell * (k + 0.5), y0 + cell * (r + 0.5)
            elif direction == "left":
                cx, cy = x0 - cell * (k + 0.5), y0 + cell * (r + 0.5)
            else:  # down
                cx, cy = x0 + cell * (r + 0.5), y0 + cell * (k + 0.5)
            out.append(box(target, cx - sz / 2, cy - sz / 2, sz, sz, fill=color))
    return out


# ── 레이아웃 정적 장식 ──
sc = D.scratch()
for shp in [box(sc, 0, 0, 7.9, 7.5, fill=OR)] + pixel_edge(sc, 7.9, 0, 7.5, OR, "right"):
    D.move_to_layout(shp, L1)
for lo, num_c, lab_c in ((L2, INK, MU), (L3, W, W), (L4, INK, MU)):
    D.move_to_layout(D.field_box(sc.shapes, 0.7, 6.98, 0.4, 0.25, S(D8, 10, num_c), align="l"), lo)
    D.move_to_layout(text(sc, 1.12, 7.0, 2.0, 0.22, P("MODEFORM · FY2027 PLAN", S(A6, 8, lab_c, spc=1))), lo)


# ── 공통 헬퍼 ──
def T(s, x, y, w, h, paras, anchor="t", check=True, rot=0):
    return text(s, x, y, w, h, paras, anchor=anchor, check=check, rot=rot)


def kick(s, txt, c=INK, x=0.7, y=0.52, w=8.0):
    T(s, x, y, w, 0.24, P(txt, S(A7, 10, c, spc=2)))


def src(s, txt, x=3.25, w=5.6, c=MU, y=6.9):
    T(s, x, y, w, 0.42, P(txt, S(A4, 8.5, c), ls=1.2))


def title(s, txt, size=30, color=INK, font=None, geom=None, lo=L2):
    p_ = s.shapes.title
    x, y, w, h = geom or GEOM[lo]
    p_.left, p_.top, p_.width, p_.height = E(x), E(y), E(w), E(h)
    para = P(txt, S(font or D8, size, color, spc=-0.02 * size), ls=1.05 if size < 40 else 1.0)
    fill_tf(p_.text_frame, para)
    _check_fit(para, w, h, label=f"title «{txt[:12]}»")


def body_ph(s, txt):
    p_ = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    x, y, w, h = GEOM["L4body"]
    p_.left, p_.top, p_.width, p_.height = E(x), E(y), E(w), E(h)
    para = P(txt, S(A6, 18, W), ls=1.3)
    fill_tf(p_.text_frame, para)
    _check_fit(para, w, h, label="body")


def blk(s, x, y, w, h, c):
    return to_back(box(s, x, y, w, h, fill=c))


def num_unit(n, unit, sn, su, c, spc=-2.0, a="l", f=D9):
    return P([(n, S(f, sn, c, spc=spc)), (unit, S(D8, su, c))], a=a, ls=0.95)


def set_xml(ch, tag, val):
    for el in ch._chartSpace.iter(qn(tag)):
        el.set("val", str(val))


def dlabels(ser, size, color, fmt="#,##0", pos=XL_LABEL_POSITION.OUTSIDE_END, f=D8):
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format = fmt
    dl.number_format_is_linked = False
    dl.position = pos
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)
    dl.font.name = FACE[f][0]


NAMES, NOTES_ = [], []


def new(lo, name, notes):
    NAMES.append(name)
    return D.slide(lo, notes=f"[{lo}] {notes}")


# ════════════════════════ 01 표지 ════════════════════════
s = new(L1, "cover", "표지. 왼쪽 오렌지 블록과 픽셀 엣지는 레이아웃에 고정돼 있다. 거대 숫자 '27'은 회계연도 두 자리로 바꾸고, 제목은 두 줄 이내 선언형으로 쓴다. 오른쪽 흰 면에는 문서 이름·설명·메타 4칸만 둔다.")
kick(s, "BRAND STRATEGY & CAMPAIGN PLAN", W, y=0.62, w=6.5)
fill_tf(s.shapes.title.text_frame, P("더 크게\n말하는 해", S(D9, 56, W, spc=-1.5), ls=1.02))
_check_fit(P("더 크게\n말하는 해", S(D9, 56, W, spc=-1.5), ls=1.02), 6.7, 2.1, label="cover title")
T(s, 0.42, 2.75, 7.4, 5.4, P("27", S(D9, 380, W, spc=-14), ls=0.8), check=False)
sub = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE][0]
fill_tf(sub.text_frame, P("2027 브랜드 전략\n& 캠페인 플랜", S(D8, 20, INK, spc=-0.3), ls=1.15))
box(s, 9.75, 0.66, 0.16, 0.16, fill=CO)
T(s, 10.0, 0.6, 2.6, 0.3, P("MODEFORM", S(D9, 14, INK, spc=1.5)))
T(s, 9.75, 3.55, 2.88, 1.2, P("2026 리뷰, 타깃과 포지셔닝, 캠페인 캘린더와 예산, 2027 성과 목표", S(A4, 11, MU), ls=1.4))
line(s, 9.75, 5.25, 12.63, 5.25, INK, 1.5)
for i, (k, v) in enumerate([("PREPARED BY", "브랜드전략실"), ("DATE", "2026. 12. 08"), ("VERSION", "v1.0 경영회의 상정본"), ("CLASS", "대외비")]):
    yy = 5.42 + i * 0.4
    T(s, 9.75, yy + 0.03, 1.1, 0.22, P(k, S(A7, 7.5, MU, spc=1)))
    T(s, 10.85, yy, 1.8, 0.26, P(v, S(A6, 10, INK)))

# ════════════════════════ 02 목차 ════════════════════════
s = new(L3, "agenda", "목차. 왼쪽 5열 컬러 컬럼은 슬라이드에서 그린 도형이라 색을 오렌지·코발트·그린 중 하나로 바꿀 수 있다. 행은 4~5개까지, 각 행은 번호·섹션 이름·한 줄 설명·쪽 범위로 구성한다.")
blk(s, 0, 0, 5.656, 7.5, CO)
kick(s, "CONTENTS", W, y=0.62, w=4.4)
title(s, "네 개의 질문으로\n2027년을 설계한다", 32, W, lo=L3)
T(s, 0.7, 5.55, 4.4, 0.6, [P("4 SECTIONS · 21 PAGES", S(A7, 10, W, spc=2)),
                           P("2026년 12월 경영회의 상정본", S(A4, 11, W), sb=4)])
rows = [("01", "2026 리뷰", "매출·검색량·브랜드 퍼널로 본 성장의 원천과 누수", "p.04–08"),
        ("02", "타깃과 포지셔닝", "누구에게, 어떤 자리에서 기억될 것인가", "p.09–12"),
        ("03", "캠페인 플랜", "채널 믹스, 연간 캘린더, 텐트폴 운영, 예산 배분", "p.13–17"),
        ("04", "성과 목표", "매출 1,500억 원의 구성과 여덟 개 성과 지표", "p.18–20")]
line(s, 6.25, 1.25, 12.63, 1.25, INK, 2)
for i, (n, t_, d, pg) in enumerate(rows):
    y = 1.25 + i * 1.2
    T(s, 6.25, y + 0.16, 1.1, 0.7, P(n, S(D9, 38, INK, spc=-1.5), ls=0.9))
    T(s, 7.5, y + 0.2, 3.9, 0.4, P(t_, S(D8, 19, INK, spc=-0.3)))
    T(s, 7.5, y + 0.62, 4.1, 0.45, P(d, S(A4, 11, MU), ls=1.3))
    T(s, 11.5, y + 0.25, 1.13, 0.3, P(pg, S(A6, 11, INK), a="r"))
    line(s, 6.25, y + 1.2, 12.63, y + 1.2, BD, 1)

# ════════════════════════ 03 요약 ════════════════════════
s = new(L2, "executive-summary", "요약. 왼쪽은 번호·메시지·근거 3행, 오른쪽 코너 블록은 목표 숫자와 결정 요청이다. 메시지는 수치를 포함한 결론 문장으로, 근거는 한 줄로 쓴다. 블록 색은 덱의 주 색(오렌지)을 쓴다.")
kick(s, "EXECUTIVE SUMMARY")
title(s, "인지는 충분하다. 2027년의 과제는 아는 사람을 사는 사람으로 바꾸는 것이다")
blk(s, 8.25, 2.2, 5.083, 5.3, OR)
summ = [("01", "보조 인지는 46%까지 올랐지만 구매 경험은 11%에 머문다",
         "인지한 사람 4명 중 1명만 산다. 가장 큰 누수는 고려 → 구매 단계(전환 35%)다."),
        ("02", "주말 크리에이터를 두 번째 핵심 타깃으로 올리고 '합리적·표현형' 자리를 선점한다",
         "20대 세그먼트가 매출의 31%, 신규 고객의 52%를 만든다. 경쟁 5개 브랜드 중 이 자리에 있는 곳은 없다."),
        ("03", "브랜드 캠페인 예산을 34억에서 54억 원으로 늘리고 텐트폴 두 번에 집중한다",
         "총 마케팅비는 매출의 10.0%인 150억 원을 유지한다. 3·9월 텐트폴에 93억 원(62%)을 싣는다.")]
for i, (n, m, e) in enumerate(summ):
    y = 2.3 + i * 1.45
    line(s, 0.7, y - 0.08, 7.6, y - 0.08, INK if i == 0 else BD, 1.5 if i == 0 else 1)
    T(s, 0.7, y + 0.06, 0.7, 0.4, P(n, S(D9, 18, INK)))
    T(s, 1.45, y + 0.04, 6.15, 0.72, P(m, S(D8, 15.5, INK, spc=-0.2), ls=1.18))
    T(s, 1.45, y + 0.8, 6.15, 0.52, P(e, S(A4, 10.5, MU), ls=1.3))
T(s, 8.85, 2.72, 4.0, 0.24, P("FY2027 TARGET", S(A7, 10, W, spc=2)))
T(s, 8.85, 3.0, 4.3, 1.25, num_unit("1,500", "억 원", 72, 26, W, spc=-2.5))
T(s, 8.85, 4.3, 3.9, 0.3, P("2026E 1,240억 원 대비 +21.0%", S(A6, 13, W)))
line(s, 8.85, 4.95, 12.73, 4.95, W, 1)
T(s, 8.85, 5.15, 3.9, 0.24, P("DECISION REQUESTED", S(A7, 9, W, spc=2)))
T(s, 8.85, 5.45, 3.9, 0.9, P("2027 마케팅 예산 150억 원과 브랜드 캠페인 비중 36% 승인", S(A6, 14, W), ls=1.3))
src(s, "출처: 모드폼 재무팀, 브랜드 헬스 조사(2026.10, 20~39세 n=2,400). 2026E = 1~10월 실적 + 11~12월 전망.", w=4.9)


# ════════════════════════ 간지 헬퍼 ════════════════════════
def divider(num, color, ttl, subt, pages, name):
    s = new(L4, name, "섹션 간지. 상단 컬러 필드와 아래로 풀리는 픽셀 엣지가 시그니처다. 섹션마다 색을 바꾸고(01 코발트·02 오렌지·03 그린), 거대 번호는 오른쪽 가장자리에서 잘리게 둔다. 하단 흰 띠에는 이 섹션의 쪽 목록만 쓴다.")
    blk(s, 0, 0, 13.333, 4.9, color)
    pixel_edge(s, 0, 4.9, 13.333, color, "down")
    kick(s, f"SECTION {num}", W, y=0.62)
    title(s, ttl, 64, W, font=D9, lo=L4)
    body_ph(s, subt)
    T(s, 6.6, 0.23, 7.25, 5.9, P(num, S(D9, 360, W, spc=-16), a="r", ls=0.8), check=False)
    x = 5.4
    for pg, lab in pages:
        T(s, x, 6.62, 0.4, 0.26, P(pg, S(D8, 10, INK)))
        T(s, x + 0.38, 6.61, 1.45, 0.28, P(lab, S(A6, 10.5, INK)))
        x += 1.82
    return s


# ════════════════════════ 04 간지 01 ════════════════════════
divider("01", CO, "2026 리뷰", "무엇이 성장을 만들었고, 어디서 새고 있나",
        [("05", "매출 추이"), ("06", "검색 지수"), ("07", "브랜드 퍼널"), ("08", "전환 격차")], "section-divider-review")

# ════════════════════════ 05 매출 막대 ════════════════════════
s = new(L2, "revenue-trend-column", "세로 막대 + 코너 블록. 실적 막대는 회색, 강조 막대 1개만 블록 색이다. CAGR 브래킷은 막대 중심에 맞춰 둔 도형이라 데이터가 바뀌면 함께 옮긴다. 오른쪽 블록에는 거대 수치 1개와 근거 2줄만 둔다.")
kick(s, "01 — REVENUE, 2022–2027T")
title(s, "매출은 4년간 연평균 18.0% 늘어 2026년 1,240억 원에 닿았고, 2027년 목표는 1,500억 원이다")
cats = ["2022", "2023", "2024", "2025", "2026E", "2027T"]
vals = [640, 780, 920, 1060, 1240, 1500]
cx_, cy_, cw_, chh = 0.7, 2.2, 7.9, 4.45
PL, GAP, VMAX = (0.02, 0.17, 0.96, 0.71), 50, 1650
cd = CategoryChartData(); cd.categories = cats; cd.add_series("매출", vals)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 11, INK, face=A6, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMAX; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, INK, 12, line=BD, lw=1, face=A7)
pl = ch.plots[0]; pl.gap_width = GAP; ser = pl.series[0]; fill_of(ser.format, NB)
fill_of(ser.points[5].format, OR)
dlabels(ser, 16, INK)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
cc, bw, vy, _ = bar_geom(cx_, cy_, cw_, chh, PL, 6, GAP, VMAX)
yb = vy(1240) - 0.62
line(s, cc(0), yb, cc(4), yb, INK, 1.25)
line(s, cc(0), yb, cc(0), yb + 0.14, INK, 1.25); line(s, cc(4), yb, cc(4), yb + 0.14, INK, 1.25)
box(s, (cc(0) + cc(4)) / 2 - 0.75, yb - 0.15, 1.5, 0.3, fill=W, paras=P("CAGR +18.0%", S(A7, 10.5, INK, spc=0.5), a="c"), inset=0)
T(s, cc(5) - 0.7, vy(1500) - 0.62, 1.4, 0.24, P("+21.0%", S(A7, 10.5, INK, spc=0.5), a="c"))
blk(s, 9.0, 2.2, 4.333, 5.3, OR)
T(s, 9.5, 2.62, 3.5, 0.24, P("CAGR 2022–2026E", S(A7, 10, W, spc=2)))
T(s, 9.5, 2.9, 3.6, 1.25, P("18.0%", S(D9, 76, W, spc=-3), ls=0.95))
T(s, 9.5, 4.2, 3.4, 1.1, P("같은 기간 국내 캐주얼 의류 시장은 연 4.1% 자랐다. 모드폼은 시장보다 4배 넘게 빨랐다.", S(A4, 12, W), ls=1.4))
line(s, 9.5, 5.55, 12.83, 5.55, W, 1)
T(s, 9.5, 5.7, 3.4, 0.3, P("2027T 1,500억 원 · +21.0%", S(A6, 13, W)))
src(s, "단위: 억 원. 2026E = 1~10월 실적 + 11~12월 전망, 2027T = 목표. 출처: 모드폼 재무팀, 업계 시장 추정(가상).", w=5.6)

# ════════════════════════ 06 히어로 라인 ════════════════════════
s = new(L5, "hero-search-index-line", "히어로 차트(풀블리드). 블록 위 차트는 흰 선(올해)과 코발트 35% 틴트(작년) 두 계열만 쓴다. 텐트폴 구간은 진한 코발트 색면으로 칠해 정보 구역을 만든다. 데이터를 바꾸면 끝 라벨·피크 라벨·구간 색면 위치를 함께 옮긴다.")
bg(s, CO)
kick(s, "01 — BRAND SEARCH INDEX, JAN–OCT", W, y=0.55)
T(s, 0.7, 0.85, 7.6, 1.1, P("검색량은 1년 새 42.5% 늘었고, 증가분의 55%가 텐트폴 4개월에서 나왔다", S(D8, 26, W, spc=-0.5), ls=1.08))
T(s, 8.4, 0.4, 4.23, 1.15, P("+42.5%", S(D9, 72, W, spc=-2.5), a="r", ls=0.95))
T(s, 8.6, 1.5, 4.03, 0.5, P("1~10월 평균 지수 107.5 → 153.2. 증가분 457 중 250(55%)이 3·4·9·10월", S(A4, 9, W), a="r", ls=1.3))
m26 = [128, 124, 186, 162, 150, 141, 133, 139, 198, 171]
m25 = [100, 96, 118, 112, 108, 104, 98, 102, 121, 116]
cx_, cy_, cw_, chh = 0.7, 2.25, 11.93, 4.45
PL, VMAX, N = (0.0, 0.14, 0.9, 0.74), 215, 10
X0, Y0, WW, HH = cx_ + PL[0] * cw_, cy_ + PL[1] * chh, PL[2] * cw_, PL[3] * chh
cwd = WW / N
px = lambda i: X0 + cwd * (i + 0.5)
py = lambda v: Y0 + HH * (1 - v / VMAX)
for a, lab in ((2, "SS TENTPOLE"), (8, "FW TENTPOLE")):
    blk(s, X0 + a * cwd, Y0 - 0.2, 2 * cwd, HH + 0.2, CO_SH)
    T(s, X0 + a * cwd + 0.1, Y0 + HH - 0.34, 2 * cwd - 0.2, 0.22, P(lab, S(A7, 8.5, W, spc=1.5)))
cd = CategoryChartData(); cd.categories = [f"{i}월" for i in range(1, 11)]
cd.add_series("2026", m26); cd.add_series("2025", m25)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 11, W, face=A6, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMAX; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, W, 11, line=CO35, lw=1, face=A6)
set_xml(ch, "c:crossBetween", "between")
for sr, col, wd in ((ch.plots[0].series[0], W, 3.5), (ch.plots[0].series[1], CO35, 2.0)):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col); sr.format.line.width = Pt(wd)
for i in (2, 8, 9):
    mk = ch.plots[0].series[0].points[i].marker
    mk.style = XL_MARKER_STYLE.SQUARE; mk.size = 10
    mk.format.fill.solid(); mk.format.fill.fore_color.rgb = rgb(W); mk.format.line.color.rgb = rgb(W)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
T(s, px(2) - 0.6, py(186) - 0.5, 1.2, 0.36, P("186", S(D8, 18, W), a="c"))
T(s, px(8) - 0.6, py(198) - 0.5, 1.2, 0.36, P("198", S(D8, 18, W), a="c"))
T(s, px(9) + 0.2, py(171) - 0.2, 1.5, 0.6, [P("2026  171", S(D8, 14, W)), P("올해 · 1~10월", S(A4, 9, W))])
T(s, px(9) + 0.2, py(116) - 0.2, 1.5, 0.6, [P("2025  116", S(D8, 14, CO65)), P("작년 같은 달", S(A4, 9, CO65))])
src(s, "주: 브랜드 키워드 검색량 지수(2025년 1월 = 100). 텐트폴 = 캠페인 런칭 달과 다음 달. 출처: 검색 트렌드 패널(가상).", x=0.7, w=9.0, c=W, y=6.95)

# ════════════════════════ 07 브랜드 퍼널 ════════════════════════
s = new(L2, "brand-health-funnel", "퍼널 다이어그램 + 코너 블록. 막대 길이는 비율에 비례(1% = 0.085in)하고, 가장 큰 누수 구간 하나만 블록 색으로 칠한다. 오른쪽 블록은 그 누수의 이유를 흰 미니 막대로 보여 준다.")
kick(s, "01 — BRAND HEALTH FUNNEL")
title(s, "보조 인지 46% 중 구매 경험은 11%뿐이고, 가장 큰 누수는 고려 → 구매 단계다")
fun = [("46%", "보조 인지", 46, 58, "다음 단계로 67%"), ("31%", "구매 고려", 31, 38, "구매로 넘어가는 비율 35%"),
       ("11%", "구매 경험", 11, 15, "다시 사는 비율 55%"), ("6%", "재구매 · 충성", 6, 8, None)]
SC = 0.085
for k, (v, nm, val, tgt, ret) in enumerate(fun):
    y = 2.3 + k * 1.08
    T(s, 0.7, y - 0.02, 1.5, 0.5, P(v, S(D9, 26, INK, spc=-1)))
    T(s, 0.7, y + 0.46, 1.55, 0.26, P(nm, S(A6, 11, INK)))
    box(s, 2.3, y + 0.06, val * SC, 0.62, fill=NB)
    end = 2.3 + val * SC
    if k == 2:
        box(s, end, y + 0.06, (31 - 11) * SC, 0.62, fill=OR,
            paras=P("−20%p", S(D8, 13, W), a="l"), inset=0.12)
        end = 2.3 + 31 * SC
    T(s, end + 0.15, y + 0.24, 1.6, 0.26, P(f"2027T {tgt}%", S(A6, 10, MU)))
    if ret:
        if k == 1:
            box(s, 2.3, y + 0.8, 0.13, 0.13, fill=OR)
            T(s, 2.5, y + 0.74, 4.6, 0.26, P(ret, S(D8, 10, INK)))
        else:
            T(s, 2.3, y + 0.74, 4.6, 0.26, P(ret, S(A5, 9.5, MU)))
blk(s, 8.45, 2.2, 4.883, 5.3, OR)
T(s, 9.0, 2.6, 3.8, 0.24, P("WHY THEY DON'T BUY", S(A7, 10, W, spc=2)))
T(s, 9.0, 2.85, 3.8, 1.05, num_unit("480", "명", 64, 22, W, spc=-2))
T(s, 9.0, 3.9, 3.75, 0.62, P("고려했지만 사지 않은 응답자가 꼽은 1순위 이유", S(A6, 11.5, W), ls=1.3))
for j, (nm, pc) in enumerate([("입어 볼 곳이 없다", 38), ("가격만큼 확신이 없다", 24), ("사이즈가 맞을지 불안하다", 19), ("기타", 19)]):
    y = 4.62 + j * 0.52
    T(s, 9.0, y, 2.9, 0.26, P(nm, S(A6, 11, W)))
    T(s, 11.9, y, 0.85, 0.26, P(f"{pc}%", S(D8, 13, W), a="r"))
    box(s, 9.0, y + 0.31, pc * 0.098, 0.1, fill=W if j == 0 else OR35)
src(s, "주: 2026.10 브랜드 헬스 조사, 20~39세 도시 거주자 n=2,400. 고려 후 미구매 480명 = 744명(31%) − 264명(11%). 출처: 모드폼 브랜드전략실(가상).", w=5.0)

# ════════════════════════ 08 임팩트 숫자 ════════════════════════
s = new(L5, "impact-conversion-number", "임팩트 숫자. 흰 바탕에 거대 숫자 하나와 결론 한 문장, 9pt 근거를 둔다. 오른쪽 좁은 컬러 컬럼의 정사각형 4개는 '4명 중 1명'을 픽셀 모티프로 보여 준다. 숫자와 분수를 함께 바꾼다.")
T(s, 0.45, 0.2, 9.8, 5.3, P([("24", S(D9, 360, INK, spc=-14)), ("%", S(D9, 150, INK, spc=-4))], ls=0.82), check=False)
T(s, 0.7, 5.5, 9.4, 0.62, P("인지한 사람 4명 중 1명만 산다", S(D8, 34, INK, spc=-0.8)))
T(s, 0.7, 6.3, 6.5, 0.5, P("보조 인지 46% 중 구매 경험 11%(11 ÷ 46 = 23.9%). 2026.10 브랜드 헬스 조사, 20~39세 n=2,400.", S(A4, 9, MU), ls=1.3))
blk(s, 10.4, 0, 2.933, 7.5, OR)
for j in range(4):
    y = 0.95 + j * 1.02
    if j == 0:
        box(s, 11.05, y, 0.9, 0.9, fill=W)
    else:
        box(s, 11.05, y, 0.9, 0.9, line=W, lw=2)
T(s, 11.05, 5.15, 2.0, 0.7, P("1 / 4", S(D9, 36, W, spc=-1)))
T(s, 11.05, 5.85, 2.0, 0.6, P("인지 → 구매 전환\n2027T 15 ÷ 58 = 26%", S(A6, 10, W), ls=1.35))

# ════════════════════════ 09 간지 02 ════════════════════════
divider("02", OR, "타깃과 포지셔닝", "누구에게, 어떤 자리에서 기억될 것인가",
        [("10", "포지셔닝"), ("11", "브랜드 하우스"), ("12", "타깃 세그먼트")], "section-divider-target")

# ════════════════════════ 10 포지셔닝 매트릭스 ════════════════════════
s = new(L2, "positioning-matrix", "2×2 매트릭스. 사분면 4개를 솔리드 블록으로 채우고, 노릴 사분면 하나만 블록 색이다. 점은 정사각형이며 위치는 5점 척도 좌표로 계산한다(x = 가격, y = 스타일). 경쟁사는 익명으로 쓴다.")
kick(s, "02 — POSITIONING MAP")
title(s, "'합리적·표현형' 자리는 비어 있다 — 모드폼은 베이직 칸에서 이 칸으로 옮긴다")
mx, my, mw, mh, g = 1.05, 2.25, 7.05, 4.2, 0.04
qw, qh = (mw - g) / 2, (mh - g) / 2
quads = [(0, 0, OR, W, "REASONABLE × EXPRESSIVE", "합리적 · 표현형", "비어 있는 자리"),
         (1, 0, NB, INK, "PREMIUM × EXPRESSIVE", "프리미엄 · 표현형", None),
         (0, 1, NB, INK, "REASONABLE × BASIC", "합리적 · 베이직", None),
         (1, 1, NB, INK, "PREMIUM × BASIC", "프리미엄 · 베이직", None)]
for cxi, cyi, fc, tc, en, ko, note in quads:
    qx, qy = mx + cxi * (qw + g), my + cyi * (qh + g)
    box(s, qx, qy, qw, qh, fill=fc)
    paras = [P(en, S(A7, 8, tc, spc=1)), P(ko, S(D8, 14, tc), sb=2)]
    if note:
        paras.append(P(note, S(A4, 10, tc), sb=1))
    T(s, qx + 0.18, qy + 0.16, 2.6, 0.9, paras)
MP = lambda p, st: (mx + (p - 1) / 4 * mw, my + (1 - (st - 1) / 4) * mh)
comp = [("A사 · SPA", 1.6, 1.8, "r"), ("B사 · SPA", 2.1, 2.3, "r"), ("C사 · 프리미엄 베이직", 4.1, 1.9, "l"),
        ("D사 · 컨템포러리", 4.3, 4.0, "l"), ("E사 · 디자이너 캡슐", 3.6, 3.6, "r")]
for nm, p_, st_, side in comp:
    x, y = MP(p_, st_)
    box(s, x - 0.09, y - 0.09, 0.18, 0.18, fill=INK)
    if side == "r":
        T(s, x + 0.16, y - 0.13, 1.7, 0.26, P(nm, S(A6, 10, INK)))
    else:
        T(s, x - 1.86, y - 0.13, 1.7, 0.26, P(nm, S(A6, 10, INK), a="r"))
x0, y0 = MP(2.5, 2.6); x1, y1 = MP(2.6, 4.0)
line(s, x0, y0 - 0.16, x1, y1 + 0.22, INK, 3, tail="triangle")
box(s, x0 - 0.1, y0 - 0.1, 0.2, 0.2, fill=INK)
T(s, x0 - 1.8, y0 - 0.13, 1.6, 0.26, P("모드폼 2026", S(D8, 10.5, INK), a="r"))
box(s, x1 - 0.14, y1 - 0.14, 0.28, 0.28, fill=W)
T(s, x1 - 1.78, y1 - 0.14, 1.5, 0.28, P("모드폼 2027T", S(D8, 11, W), a="r"))
T(s, mx, my + mh + 0.08, 1.5, 0.24, P("합리적", S(A6, 10, INK)))
T(s, mx + mw - 1.5, my + mh + 0.08, 1.5, 0.24, P("가격 인식  프리미엄", S(A6, 10, INK), a="r"))
T(s, mx - 0.36 - mh / 2 + 0.12, my + mh / 2 - 0.12, mh, 0.24, P("베이직      스타일 표현      표현형", S(A6, 10, INK)), rot=270)
why = [("01", "경쟁 5개 브랜드 중 이 사분면에 있는 곳은 없다", "SPA 두 곳은 베이직, D·E사는 15만 원 이상 가격대다."),
       ("02", "주말 크리에이터의 구매 이유 1위는 '남과 다른 색'(34%)이다", "가격에 민감하지만 표현 욕구가 가장 강한 세그먼트다."),
       ("03", "스타일 인식 2.6 → 4.0, 가격 인식은 2.5 → 2.6으로 묶는다", "시즌 컬러 12색과 5만~15만 원 가격대를 함께 지킨다.")]
T(s, 8.75, 2.25, 3.9, 0.24, P("WHY HERE", S(A7, 10, INK, spc=2)))
line(s, 8.75, 2.55, 12.63, 2.55, INK, 1.5)
for i, (n, m, d) in enumerate(why):
    y = 2.7 + i * 1.28
    T(s, 8.75, y, 0.5, 0.3, P(n, S(D9, 13, INK)))
    T(s, 9.25, y, 3.38, 0.62, P(m, S(A6, 12.5, INK), ls=1.22))
    T(s, 9.25, y + 0.66, 3.38, 0.5, P(d, S(A4, 10, MU), ls=1.3))
    if i < 2:
        line(s, 8.75, y + 1.18, 12.63, y + 1.18, BD, 1)
src(s, "주: 가격·스타일 인식 5점 척도 평균, 브랜드 헬스 조사(2026.10, n=2,400). 경쟁사는 익명 처리. 출처: 모드폼 브랜드전략실(가상).", w=5.2)

# ════════════════════════ 11 브랜드 하우스 ════════════════════════
s = new(L2, "brand-house-hierarchy", "계층 다이어그램(계단식 스택). 위로 갈수록 좁아지고 왼쪽 정렬로 쌓는다. 강조 층 하나(캠페인 플랫폼)만 블록 색, 나머지는 #C9C9C9. 층 사이는 0.06in 흰 틈이다. 기둥 아래 증거 문장은 3개씩 유지한다.")
kick(s, "02 — BRAND HOUSE")
title(s, "목적 하나, 캠페인 플랫폼 하나, 기둥 셋으로 1년 내내 같은 말을 한다")
box(s, 0.7, 2.2, 4.3, 0.86, fill=NB)
T(s, 0.92, 2.32, 4.0, 0.7, [P("PURPOSE", S(A7, 8, INK, spc=1.5)), P("누구나 자기 색으로 입는다", S(D8, 17, INK), sb=2)])
T(s, 5.3, 2.36, 7.3, 0.6, P("목적은 5년 단위로 고정하고, 캠페인 플랫폼은 매년 바꾼다. 모든 콘텐츠·매장 VMD·CRM 메시지가 아래 한 문장을 변주한다.", S(A4, 11, MU), ls=1.35))
box(s, 0.7, 3.12, 8.1, 1.2, fill=GR)
T(s, 0.92, 3.25, 7.8, 1.0, [P("CAMPAIGN PLATFORM · FY2027", S(A7, 8, W, spc=1.5)),
                            P([("WEAR IT LOUD", S(D9, 36, W, spc=-1)), ("   더 크게 입어라", S(A6, 15, W))], sb=2, ls=1.0)])
T(s, 9.1, 3.3, 3.53, 0.9, [P("SS  'WEAR IT LOUD'  3.02 런칭", S(A6, 11, INK)), P("FW  'LOUDER'  9.07 런칭", S(A6, 11, INK), sb=4)])
pillars = [("01", "COLOR", "시즌 컬러 12색", ["시즌마다 6색을 새로 내고 6색은 유지한다", "컬러 이름을 캠페인 카피로 쓴다", "매장 VMD를 컬러 블록으로 진열한다"]),
           ("02", "FIT", "체형별 3핏", ["슬림·레귤러·릴랙스 3핏을 전 품목에 적용한다", "온라인 '핏 비교' 도구를 3월에 연다", "무료 교환 30일로 사이즈 불안을 줄인다"]),
           ("03", "PRICE", "5만~15만 원", ["핵심 품목의 70%를 이 가격대에 둔다", "할인 행사를 연 4회에서 3회로 줄인다", "멤버십 적립 5%로 정가 구매를 돕는다"])]
xs = [(0.7, 3.9), (4.66, 3.9), (8.62, 4.01)]
for (x, w), (n, en, ko, proofs) in zip(xs, pillars):
    box(s, x, 4.38, w, 0.95, fill=NB)
    T(s, x + 0.22, 4.5, w - 0.4, 0.75, [P(f"{n}  {en}", S(A7, 8, INK, spc=1.5)), P(ko, S(D8, 17, INK), sb=2)])
    for j, pr in enumerate(proofs):
        y = 5.48 + j * 0.4
        T(s, x, y, w - 0.15, 0.3, P(pr, S(A4, 10.5, INK)))
        line(s, x, y + 0.36, x + w, y + 0.36, BD, 1)
src(s, "주: 가격대는 정가 기준, 2027 상품 계획(SS·FW). 출처: 모드폼 브랜드전략실·상품기획팀(가상).", w=5.6)

# ════════════════════════ 12 타깃 세그먼트 ════════════════════════
s = new(L2, "target-segment-waffle-table", "와플 + 네이티브 표. 와플 1칸 = 매출 1%이며 칸 색은 표의 세그먼트 표식과 같다. 표의 핵심 셀 두 개만 블록 색으로 채운다. 세그먼트를 바꾸면 와플 칸 수(합 100)와 표의 합계 행을 함께 맞춘다.")
kick(s, "02 — TARGET SEGMENTS")
title(s, "시티 커뮤터는 매출의 42%를, 주말 크리에이터는 신규 고객의 52%를 만든다")
segs = [("시티 커뮤터", "지킨다 · 재구매 강화", "25–34", "42%", "28%", "128,000", "3.1회", "자사몰 앱", OR, 42),
        ("주말 크리에이터", "키운다 · 신규 유입", "20–29", "31%", "52%", "86,000", "2.4회", "소셜 커머스", OR35, 31),
        ("실용 패밀리", "유지 · 객단가 방어", "35–44", "19%", "14%", "154,000", "1.8회", "오프라인 매장", NB, 19),
        ("기타", "—", "—", "8%", "6%", "97,000", "1.4회", "—", BD, 8)]
cells = []
for sg in segs:
    cells += [sg[8]] * sg[9]
for i, c in enumerate(cells):
    r_, c_ = divmod(i, 10)
    box(s, 0.7 + c_ * 0.37, 2.3 + r_ * 0.37, 0.32, 0.32, fill=c)
T(s, 0.7, 6.06, 3.7, 0.24, P("1칸 = 2026E 매출의 1%(12.4억 원)", S(A5, 9, MU)))
for i, sg in enumerate(segs):
    x, y = 0.7 + (i % 2) * 1.85, 6.36 + (i // 2) * 0.26
    box(s, x, y + 0.05, 0.13, 0.13, fill=sg[8])
    T(s, x + 0.2, y, 1.6, 0.24, P(f"{sg[0]} {sg[3]}", S(A6, 9, INK)))
cw = [2.05, 0.8, 0.95, 0.95, 1.05, 0.85, 1.13]
rh = [0.55, 0.78, 0.78, 0.78, 0.78, 0.45]
tb = Table(s, 4.85, 2.3, cw, rh)
hdr = ["세그먼트 · 2027 역할", "연령", "매출 비중", "신규 비중", "객단가(원)", "연 구매", "주 채널"]
for c, h in enumerate(hdr):
    tb.cell(0, c, P(h, S(A6, 9.5, MU), a="l" if c in (0, 6) else "r"), anchor="b", mb=0.08, ml=0.3 if c == 6 else 0.06)
tb.hline(0, INK, 1.5)
for r, sg in enumerate(segs, start=1):
    tb.cell(r, 0, [P(sg[0], S(D8, 13, INK)), P(sg[1], S(A4, 9.5, MU), sb=2)], ml=0.34)
    for c, v in enumerate([sg[2], sg[3], sg[4], sg[5], sg[6]], start=1):
        hl = (r == 1 and c == 2) or (r == 2 and c == 3)
        tb.cell(r, c, P(v, S(D8 if hl else A6, 15 if hl else 12, W if hl else INK), a="r"), mr=0.1)
        if hl:
            tb.fill(r, c, OR)
    tb.cell(r, 6, P(sg[7], S(A4, 10.5, INK)), ml=0.3)
    tb.hline(r, BD, 0.75)
tb.cell(5, 0, P("합계", S(D8, 12, INK)), ml=0.34)
for c, v in ((2, "100%"), (3, "100%"), (4, "—"), (5, "—")):
    tb.cell(5, c, P(v, S(A6, 12, INK), a="r"), mr=0.1)
tb.hline(4, INK, 1)
tb.finalize()
for r, sg in enumerate(segs, start=1):
    x, y, w, h = tb.cell_xy(r, 0)
    box(s, x + 0.1, y + 0.2, 0.14, 0.14, fill=sg[8])
src(s, "주: 매출 비중은 2026E 매출 1,240억 원, 신규 비중은 2026E 신규 고객 21만 명 기준. 객단가 = 1회 주문 평균. 출처: 모드폼 CRM(가상).", x=4.85, w=7.78)

# ════════════════════════ 13 간지 03 ════════════════════════
divider("03", GR, "캠페인 플랜", "어디서, 언제, 얼마나 쓸 것인가",
        [("14", "채널 믹스"), ("15", "캘린더"), ("16", "텐트폴 12주"), ("17", "예산")], "section-divider-campaign")

# ════════════════════════ 14 채널 도넛 ════════════════════════
s = new(L2, "channel-mix-donut", "도넛(3조각 이하) + 표. 오른쪽 절반 코발트 블록 위 도넛은 흰색·코발트 65%·35% 틴트만 쓴다. 중앙의 거대 퍼센트는 가장 큰 조각 값이다. 제목 플레이스홀더는 흰 면 폭(5.7in)으로 줄여 두었다.")
blk(s, 6.9, 0, 6.433, 7.5, CO)
kick(s, "03 — CHANNEL MIX", w=5.8)
title(s, "2027년 매출의 46%를 자사몰에서 만든다", geom=(0.7, 0.85, 5.8, 1.05))
cd = CategoryChartData(); cd.categories = ["자사몰", "오프라인 매장", "외부 플랫폼"]; cd.add_series("2027T", [690, 450, 360])
DX, DY, DS = 7.75, 0.85, 4.5
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 10, W, face=A6, plot_layout=(0.0, 0.0, 1.0, 1.0))
set_xml(ch, "c:holeSize", 68); set_xml(ch, "c:firstSliceAng", 0)
sr = ch.plots[0].series[0]
for i, c in enumerate([W, CO65, CO35]):
    fill_of(sr.points[i].format, c, line=CO, lw=2.5)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
T(s, DX + 0.5, DY + DS / 2 - 0.62, DS - 1.0, 0.95, P("46%", S(D9, 60, W, spc=-2), a="c", ls=0.95))
T(s, DX + 0.5, DY + DS / 2 + 0.35, DS - 1.0, 0.3, P("자사몰 비중 · 2027T", S(A6, 11, W), a="c"))
for i, (nm, pc, amt, c) in enumerate([("자사몰", "46%", "690억 원", W), ("오프라인 매장", "30%", "450억 원", CO65), ("외부 플랫폼", "24%", "360억 원", CO35)]):
    x = 7.5 + i * 1.85
    box(s, x, 5.78, 0.16, 0.16, fill=c)
    T(s, x + 0.26, 5.72, 1.55, 0.26, P(nm, S(A6, 10.5, W)))
    T(s, x + 0.26, 6.0, 1.55, 0.5, P(pc, S(D9, 24, W, spc=-0.5)))
    T(s, x + 0.26, 6.48, 1.55, 0.24, P(amt, S(A4, 9.5, W)))
cw = [1.42, 0.78, 0.76, 0.78, 0.76, 0.75]
tb = Table(s, 0.7, 2.4, cw, [0.42, 0.5, 0.5, 0.5, 0.5])
for c, h in enumerate(["채널", "2026E", "비중", "2027T", "비중", "증감"]):
    tb.cell(0, c, P(h, S(A6, 9.5, MU), a="l" if c == 0 else "r"), anchor="b", mb=0.06)
tb.hline(0, INK, 1.5)
data = [("자사몰", "520", "41.9%", "690", "46.0%", "+170"), ("오프라인 매장", "410", "33.1%", "450", "30.0%", "+40"),
        ("외부 플랫폼", "310", "25.0%", "360", "24.0%", "+50"), ("합계", "1,240", "100%", "1,500", "100%", "+260")]
for r, row in enumerate(data, start=1):
    for c, v in enumerate(row):
        strong = (r == 1 and c in (3, 4)) or r == 4 or c == 0
        f = D8 if strong else A5
        tb.cell(r, c, P(v, S(f, 11.5 if c else 11, INK), a="l" if c == 0 else "r"))
    tb.hline(r, INK if r == 3 else BD, 1 if r == 3 else 0.75)
tb.finalize()
T(s, 0.7, 5.15, 5.7, 0.35, P("자사몰 증분 170억 원은 전체 증분 260억 원의 65%다.", S(A6, 13, INK)))
T(s, 0.7, 5.6, 5.7, 0.8, P("오프라인은 매장 수를 늘리지 않고 팝업 2회로 체험 접점을 만든다. '입어 볼 곳이 없다'(38%)에 대한 답이다.", S(A4, 11, MU), ls=1.4))
src(s, "단위: 억 원. 2026E = 1~10월 실적 + 11~12월 전망. 출처: 모드폼 재무팀(가상).", w=3.5)

# ════════════════════════ 15 캠페인 캘린더 ════════════════════════
s = new(L2, "campaign-calendar-gantt", "연간 캠페인 캘린더(간트 + 월별 예산 막대). 텐트폴 막대와 텐트폴 달의 예산 막대만 블록 색, 나머지는 회색이다. 텐트폴 기간은 15% 틴트 색면으로 세로 구역을 만든다. 막대 위치는 월 소수(1월 1일 = 0)로 계산한다.")
kick(s, "03 — CAMPAIGN CALENDAR 2027")
title(s, "3월과 9월 두 번의 텐트폴에 연간 마케팅비 150억 원 중 93억 원(62%)을 싣는다")
MX0, MCW = 3.2, (12.63 - 3.2) / 12
mxp = lambda m: MX0 + m * MCW
for a in (2, 8):
    blk(s, mxp(a), 2.78, 2 * MCW, 3.94, OR15)
for q in range(4):
    T(s, mxp(q * 3) + 0.06, 2.2, 1.0, 0.22, P(f"Q{q+1}", S(A7, 9, MU, spc=1)))
for m in range(12):
    T(s, mxp(m) + 0.06, 2.44, MCW - 0.06, 0.26, P(f"{m+1}월", S(A6, 10, INK)))
line(s, 0.7, 2.78, 12.63, 2.78, INK, 1.5)
rowsC = [("텐트폴 캠페인", [(2.03, 4.0, OR, "SS · WEAR IT LOUD", W), (8.2, 10.0, OR, "FW · LOUDER", W)]),
         ("크리에이터 시딩", [(1.0, 2.03, NB, "시딩 4주", INK), (7.3, 8.2, NB, "시딩", INK)]),
         ("오프라인 팝업", [(3.1, 4.0, NB, "성수", INK), (9.1, 9.8, NB, "부산", INK)]),
         ("컬래버 캡슐", [(5.0, 6.0, NB, "아티스트", INK), (10.0, 11.0, NB, "홀리데이", INK)]),
         ("시즌 세일 · 연 3회", [(0.0, 0.5, NB, "", INK), (6.0, 6.5, NB, "", INK), (11.6, 12.0, NB, "", INK)]),
         ("CRM · 멤버십", [])]
for r, (nm, bars) in enumerate(rowsC):
    y = 2.86 + r * 0.43
    T(s, 0.7, y + 0.09, 2.4, 0.26, P(nm, S(A6, 10.5, INK)))
    for a, b, fc, lab, tc in bars:
        box(s, mxp(a), y + 0.095, (b - a) * MCW, 0.24, fill=fc,
            paras=P(lab, S(A6, 8.5, tc)) if lab else None, anchor="m", inset=0.06)
    if nm.startswith("CRM"):
        box(s, mxp(0), y + 0.175, 12 * MCW, 0.08, fill=NB)
        box(s, mxp(4.3) - 0.09, y + 0.125, 0.18, 0.18, fill=INK)
        box(s, mxp(4.3) + 0.12, y + 0.09, 1.3, 0.26, fill=W, paras=P("멤버십 개편 5.10", S(A6, 9, INK)), inset=0.06)
    line(s, 0.7, y + 0.43, 12.63, y + 0.43, BD, 0.75)
budget = [6, 9, 24, 22, 8, 10, 7, 9, 25, 22, 5, 3]
PLc = (0.0, 0.3, 1.0, 0.7)
cd = CategoryChartData(); cd.categories = [f"{m}월" for m in range(1, 13)]; cd.add_series("월별 마케팅비", budget)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(MX0), E(5.5), E(12 * MCW), E(1.2), cd).chart
chart_base(ch, 9, INK, face=A7, plot_layout=PLc)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 25; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]; pl.gap_width = 45; ser = pl.series[0]; fill_of(ser.format, NB)
for i in (2, 3, 8, 9):
    fill_of(ser.points[i].format, OR)
dlabels(ser, 9, INK, f=A7)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
T(s, 0.7, 5.88, 2.4, 0.5, [P("월별 마케팅비", S(A6, 10.5, INK)), P("억 원 · 합계 150", S(A4, 9, MU), sb=1)])
src(s, "주: 2027년 계획 기준. 텐트폴 4개월(3·4·9·10월) 93억 원 = 24 + 22 + 25 + 22. 출처: 모드폼 브랜드전략실(가상).", w=6.0)

# ════════════════════════ 16 텐트폴 12주 ════════════════════════
s = new(L2, "tentpole-12-week-flow", "프로세스(비례 블록). 단계 폭이 주 수에 비례하며, 지금 강조할 단계 하나만 블록 색이다. 아래 오렌지 띠는 단계별 목표 지표를 같은 x 위치에 흰 글자로 둔다. 단계를 바꾸면 폭(1주 = 0.994in)과 지표 열을 함께 옮긴다.")
kick(s, "03 — TENTPOLE PLAYBOOK")
title(s, "텐트폴 한 번은 12주로 운영한다 — 티저 2주, 런칭 2주, 확산 4주, 전환 4주")
WK = (12.63 - 0.7) / 12
line(s, 0.7, 2.62, 12.63, 2.62, INK, 3)
for i in range(12):
    x = 0.7 + i * WK
    T(s, x + 0.04, 2.3, 0.6, 0.22, P(f"W{i+1}", S(A7, 9, INK, spc=0.5)))
    line(s, x, 2.48, x, 2.62, INK, 1)
phases = [(0, 2, "TEASE", "티저", NB, INK, "컬러 12색 티저 영상, 사전 알림 신청 오픈", ("8", "만 명"), "사전 알림 신청"),
          (2, 4, "LAUNCH", "런칭", OR, W, "캠페인 필름 공개, 성수 팝업, 런칭 한정 컬러", ("62", "억 원"), "런칭 2주 매출"),
          (4, 8, "AMPLIFY", "확산", NB, INK, "크리에이터 120명 착용 콘텐츠와 UGC 챌린지로 검색량을 끌어올린다", ("1.2", "만 건"), "UGC 게시물 · 검색 지수 200 이상"),
          (8, 12, "CONVERT", "전환", NB, INK, "리타기팅과 멤버십 적립 5%, 재구매 쿠폰으로 고려층을 구매로 넘긴다", ("4.5", "배"), "리타기팅 ROAS · 재구매율 18%")]
blk(s, 0, 4.98, 13.333, 1.78, OR)
for a, b, en, ko, fc, tc, act, (bn, bu), cap in phases:
    x = 0.7 + a * WK + (0.03 if a else 0)
    w = (b - a) * WK - (0.03 if a else 0) - (0.03 if b < 12 else 0)
    box(s, x, 2.75, w, 1.3, fill=fc)
    T(s, x + 0.16, 2.86, w - 0.25, 1.1, [P(en, S(A7, 8.5, tc, spc=1.5)), P(ko, S(D8, 22, tc), sb=2),
                                         P(f"W{a+1}–{b}", S(A6, 10, tc), sb=2)])
    T(s, x, 4.18, w - 0.12, 0.66, P(act, S(A4, 10.5, INK), ls=1.3))
    T(s, x + 0.16 if a == 0 else x, 5.22, w - 0.2, 0.75, num_unit(bn, bu, 34, 14, W, spc=-1))
    T(s, x + 0.16 if a == 0 else x, 5.98, w - 0.2, 0.5, P(cap, S(A4, 10, W), ls=1.3))
T(s, 9.9, 4.98 + 0.15, 3.0, 0.22, P("PHASE KPI · SS TENTPOLE", S(A7, 8, W, spc=1.5), a="r"))
src(s, "주: SS 텐트폴 기준(티저 2.16 ~ 전환 종료 5.09). ROAS = 광고 기여 매출 ÷ 광고비. 출처: 모드폼 브랜드전략실(가상).", w=6.5, y=6.92)

# ════════════════════════ 17 예산 이동 ════════════════════════
s = new(L3, "budget-shift-bar", "컬러 컬럼 + 가로 막대 비교. 작년 회색, 올해 블록 색 두 계열만 쓴다. 증감 열은 막대 중심에 맞춘 도형이라 항목 수가 바뀌면 함께 옮긴다. 왼쪽 컬럼에는 총액 하나와 구조 변화 한 줄만 둔다.")
blk(s, 0, 0, 5.656, 7.5, GR)
kick(s, "03 — MARKETING BUDGET", W, y=0.62, w=4.6)
title(s, "퍼포먼스에서 브랜드로 무게를 옮긴다", 32, W, lo=L3)
T(s, 0.7, 3.85, 4.7, 1.3, num_unit("150", "억 원", 96, 28, W, spc=-3))
T(s, 0.7, 5.12, 4.5, 0.3, P("2027 마케팅비 · 매출 1,500억 원의 10.0%", S(A6, 12, W)))
line(s, 0.7, 5.6, 4.96, 5.6, W, 1)
T(s, 0.7, 5.75, 4.5, 0.32, P("브랜드 캠페인 비중 27% → 36%", S(D8, 15, W)))
T(s, 0.7, 6.1, 4.5, 0.3, P("2026 124억 원(매출 1,240억 원의 10.0%)", S(A4, 10.5, W)))
box(s, 6.2, 0.98, 0.14, 0.14, fill=NB); T(s, 6.42, 0.92, 1.6, 0.26, P("2026 · 124억 원", S(A6, 10.5, INK)))
box(s, 8.1, 0.98, 0.14, 0.14, fill=GR); T(s, 8.32, 0.92, 1.6, 0.26, P("2027 · 150억 원", S(A6, 10.5, INK)))
T(s, 11.9, 0.92, 0.73, 0.26, P("증감", S(A6, 10, MU), a="r"))
line(s, 6.2, 1.3, 12.63, 1.3, INK, 1.5)
bc = ["브랜드 캠페인", "퍼포먼스 광고", "크리에이터 · 소셜", "오프라인 팝업 · VMD", "CRM · 멤버십"]
b26, b27 = [34, 46, 20, 14, 10], [54, 36, 30, 18, 12]
bx, by, bw_, bh = 6.2, 1.4, 6.43, 5.25
PLb, GAPb = (0.3, 0.02, 0.56, 0.96), 70
cd = CategoryChartData(); cd.categories = bc; cd.add_series("2026", b26); cd.add_series("2027", b27)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(bx), E(by), E(bw_), E(bh), cd).chart
chart_base(ch, 11, INK, face=A6, plot_layout=PLb)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 60; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, INK, 11, line=BD, lw=1, face=A6)
ch.category_axis.reverse_order = True
pl = ch.plots[0]; pl.gap_width = GAPb; pl.overlap = -8
fill_of(pl.series[0].format, NB); fill_of(pl.series[1].format, GR)
dlabels(pl.series[0], 11, MU, f=A6); dlabels(pl.series[1], 13, INK, f=D8)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
ccb, _, _, _ = bar_geom(bx, by, bw_, bh, PLb, 5, GAPb, 60, horizontal=True)
for i, d in enumerate(["+20", "−10", "+10", "+4", "+2"]):
    T(s, 11.85, ccb(i) - 0.17, 0.78, 0.34, P(d, S(D8, 15, INK), a="r"))
    if i < 4:
        line(s, 6.2, ccb(i) + 0.525, 12.63, ccb(i) + 0.525, BD, 0.75)
src(s, "단위: 억 원. 2026 = 집행 전망, 2027 = 계획. 증감 합계 +26 = 150 − 124. 출처: 모드폼 브랜드전략실(가상).", x=6.2, w=6.43)

# ════════════════════════ 18 1,500억 쇼피스 ════════════════════════
s = new(L5, "target-revenue-showpiece", "목표 숫자 쇼피스(섹션 04 오프너 겸용). 풀블리드 블록 위에 거대 숫자 하나, 9~12pt 근거, 픽셀 바(■ 1칸 = 20억 원)를 둔다. 픽셀 바의 채운 칸 = 작년, 외곽선 칸 = 증분이며 칸 수는 금액 ÷ 20으로 맞춘다.")
bg(s, OR)
kick(s, "SECTION 04 — FY2027 REVENUE TARGET", W, y=0.62)
T(s, 0.7, 0.92, 7.0, 0.5, P("2027년 매출 목표", S(D8, 24, W, spc=-0.5)))
T(s, 0.42, 1.25, 12.8, 4.0, P([("1,500", S(D9, 250, W, spc=-12)), ("억", S(D9, 96, W, spc=-2))], ls=0.82), check=False)
T(s, 0.7, 5.0, 10.0, 0.32, P("2026E 1,240억 원 대비 +21.0% · 2022–2026E 연평균 18.0%보다 3.0%p 높은 성장", S(A6, 13, W)))
for i in range(75):
    c_, r_ = divmod(i, 3)
    x, y = 0.7 + c_ * 0.4, 5.7 + r_ * 0.4
    if i < 62:
        box(s, x, y, 0.32, 0.32, fill=W)
    else:
        box(s, x, y, 0.32, 0.32, line=W, lw=1.25)
box(s, 10.85, 5.72, 0.14, 0.14, fill=W)
T(s, 11.07, 5.66, 1.6, 0.24, P("1칸 = 20억 원", S(A6, 9, W)))
T(s, 10.85, 5.98, 1.8, 0.8, [P("채움 62칸 = 2026E 1,240억", S(A4, 9, W)), P("외곽선 13칸 = 증분 260억", S(A4, 9, W), sb=3)])

# ════════════════════════ 19 워터폴 ════════════════════════
s = new(L2, "growth-bridge-waterfall", "워터폴(네이티브 누적 막대 + 투명 기준 계열). 합계 막대는 잉크, 핵심 요인 하나만 블록 색, 감소는 흰 채움 + 잉크 외곽선이다. 값 라벨과 점선 커넥터는 bar_geom으로 계산한 도형이라 데이터를 바꾸면 다시 계산한다.")
kick(s, "04 — GROWTH BRIDGE, 2026E → 2027T")
title(s, "늘어날 260억 원의 58%는 신규 고객에게서 나온다 — 할인 축소로는 40억 원을 내준다")
wc = ["2026E", "신규 고객", "재구매", "객단가", "할인 축소", "2027T"]
base = [0, 1240, 1390, 1500, 1500, 0]
vis = [1240, 150, 110, 40, 40, 1500]
wx, wy, ww, wh = 0.7, 2.2, 8.3, 4.5
PLw, GAPw, VMw = (0.02, 0.1, 0.96, 0.78), 45, 1650
cd = CategoryChartData(); cd.categories = wc; cd.add_series("기준", base); cd.add_series("값", vis)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(wx), E(wy), E(ww), E(wh), cd).chart
chart_base(ch, 11, INK, face=A6, plot_layout=PLw)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMw; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, INK, 11, line=BD, lw=1, face=A6)
pl = ch.plots[0]; pl.gap_width = GAPw; pl.overlap = 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]; fill_of(sv.format, NB)
fill_of(sv.points[0].format, INK); fill_of(sv.points[5].format, INK); fill_of(sv.points[1].format, OR)
fill_of(sv.points[4].format, W, line=INK, lw=1)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Archivo")
cc, bw, vy, _ = bar_geom(wx, wy, ww, wh, PLw, 6, GAPw, VMw)
tops = [1240, 1390, 1500, 1540, 1540, 1500]
labs = ["1,240", "+150", "+110", "+40", "−40", "1,500"]
for i in range(6):
    T(s, cc(i) - 0.6, vy(tops[i]) - 0.38, 1.2, 0.32, P(labs[i], S(D8, 15, INK), a="c"))
levels = [1240, 1390, 1500, 1540, 1500]
for i, lv in enumerate(levels):
    line(s, cc(i) + bw / 2, vy(lv), cc(i + 1) - bw / 2, vy(lv), INK, 0.75, dash="dash")
blk(s, 9.4, 2.2, 3.933, 5.3, OR)
T(s, 9.9, 2.62, 3.2, 0.24, P("NEW CUSTOMERS", S(A7, 10, W, spc=2)))
T(s, 9.9, 2.9, 3.3, 1.25, P("58%", S(D9, 80, W, spc=-3), ls=0.95))
T(s, 9.9, 4.2, 3.0, 0.3, P("증분 260억 원 중 150억 원", S(A6, 12.5, W)))
line(s, 9.9, 4.75, 12.83, 4.75, W, 1)
T(s, 9.9, 4.92, 3.0, 0.35, P("신규 고객 21만 → 30만 명", S(D8, 15, W)))
T(s, 9.9, 5.32, 2.95, 0.8, P("+9만 명 × 1인당 연 16.7만 원 ≈ 150억 원", S(A4, 11, W), ls=1.35))
src(s, "단위: 억 원. 요인별 기여는 2027 계획 기준 추정. 할인 축소 = 시즌 세일 연 4회 → 3회. 출처: 모드폼 재무팀(가상).", w=5.9)

# ════════════════════════ 20 KPI 성과판 ════════════════════════
s = new(L2, "kpi-scorecard-table", "성과판(네이티브 표). 구분 열의 '전환' 묶음만 블록 색 셀로 칠해 이 해의 평가 축을 보여 준다(셀 위에 얹은 도형). 2027T 열은 ExtraBold. 지표를 바꾸면 다른 장(요약·퍼널·워터폴)의 같은 수치도 함께 바꾼다.")
kick(s, "04 — KPI SCORECARD")
title(s, "여덟 개 지표 중 셋이 전환을 잰다 — 2027년은 인지보다 구매로 평가한다")
cw = [1.3, 2.9, 1.5, 1.7, 1.35, 1.1, 2.08]
tb = Table(s, 0.7, 2.2, cw, [0.48] + [0.5] * 8)
for c, h in enumerate(["구분", "지표", "2026E", "2027T", "변화", "측정 주기", "담당"]):
    tb.cell(0, c, P(h, S(A6, 9.5, MU), a="r" if c in (2, 3, 4) else "l"), anchor="b", mb=0.08, ml=0.12 if c == 0 else 0.06)
tb.hline(0, INK, 1.5)
kp = [("성장", "매출", "1,240억 원", "1,500억 원", "+21.0%", "월", "영업기획팀"),
      ("성장", "자사몰 매출 비중", "41.9%", "46.0%", "+4.1%p", "월", "디지털커머스팀"),
      ("인지", "보조 인지도", "46%", "58%", "+12%p", "반기", "브랜드전략실"),
      ("전환", "고려 → 구매 전환율", "35%", "39%", "+4%p", "반기", "브랜드전략실"),
      ("전환", "신규 고객 수", "21만 명", "30만 명", "+42.9%", "월", "CRM팀"),
      ("전환", "12개월 재구매율", "34%", "40%", "+6%p", "분기", "CRM팀"),
      ("효율", "퍼포먼스 ROAS", "3.8배", "4.5배", "+0.7배", "주", "퍼포먼스팀"),
      ("효율", "마케팅비 ÷ 매출", "10.0%", "10.0%", "유지", "분기", "재무팀")]
for r, row in enumerate(kp, start=1):
    for c, v in enumerate(row):
        if c == 0:
            continue
        st = S(D8, 13.5, INK) if c == 3 else S(A6, 12, INK) if c == 1 else S(A5, 11.5, INK) if c in (2, 4) else S(A4, 10.5, INK)
        tb.cell(r, c, P(v, st, a="r" if c in (2, 3, 4) else "l"), mr=0.12 if c in (2, 3, 4) else 0.06, ml=0.2 if c == 5 else 0.06)
    grp_end = r == len(kp) or kp[r][0] != row[0]
    tb.hline(r, INK if grp_end else BD, 0.75)
tb.finalize()
for g, (r0, r1) in (("성장", (1, 2)), ("인지", (3, 3)), ("전환", (4, 6)), ("효율", (7, 8))):
    x, y, w, h = tb.cell_xy(r0, 0)
    hh = sum(tb.row_h[r0:r1 + 1])
    if g == "전환":
        box(s, x, y + 0.03, w - 0.1, hh - 0.06, fill=CO)
        T(s, x + 0.12, y + 0.14, w - 0.3, 0.6, [P("CONVERT", S(A7, 8, W, spc=1.5)), P("전환", S(D8, 14, W), sb=2)])
    else:
        T(s, x + 0.12, y + 0.14, w - 0.3, 0.3, P(g, S(D8, 12, INK)))
src(s, "주: 전환율 = 구매 경험 ÷ 구매 고려(2026 11 ÷ 31, 2027T 15 ÷ 38). ROAS = 광고 기여 매출 ÷ 퍼포먼스 광고비. 출처: 모드폼 경영기획팀(가상).", w=7.0)

# ════════════════════════ 21 마무리 ════════════════════════
s = new(L5, "closing-next-steps", "마무리. 표지를 좌우 반전한 구성으로, 오른쪽 블록과 왼쪽으로 풀리는 픽셀 엣지가 북엔드를 만든다. 블록 안 거대 문장은 캠페인 플랫폼으로 바꾼다. 왼쪽 세로 타임라인은 4단계까지, 마지막 단계 표식만 블록 색이다.")
blk(s, 5.43, 0, 7.903, 7.5, GR)
pixel_edge(s, 5.43, 0, 7.5, GR, "left")
T(s, 6.15, 0.62, 6.5, 0.24, P("FY2027 CAMPAIGN PLATFORM", S(A7, 10, W, spc=2)))
T(s, 6.05, 0.95, 7.2, 5.6, P("WEAR\nIT\nLOUD.", S(D9, 132, W, spc=-4), ls=0.84), check=False)
T(s, 6.15, 6.62, 6.4, 0.26, P("모드폼 브랜드전략실", S(A6, 11, W)))
T(s, 6.15, 6.92, 6.4, 0.24, P("brand-strategy@modeform.example · 2026. 12", S(A4, 9.5, W)))
kick(s, "NEXT STEPS", y=0.62, w=3.5)
T(s, 0.7, 0.95, 3.6, 0.6, P("승인 후 첫 90일", S(D8, 30, INK, spc=-0.8)))
T(s, 0.7, 1.68, 3.1, 0.7, P("예산이 확정되면 SS 텐트폴 런칭까지 네 번의 관문을 지난다.", S(A4, 11, MU), ls=1.4))
line(s, 0.79, 2.85, 0.79, 6.15, INK, 3)
steps = [("12.15", "경영회의에서 2027 마케팅 예산 150억 원 승인"), ("01.10", "SS 캠페인 대행사와 크리에이터 120명 확정"),
         ("02.16", "SS 티저 착수, 사전 알림 신청 오픈"), ("03.02", "텐트폴 'WEAR IT LOUD' 런칭")]
for j, (d, t_) in enumerate(steps):
    y = 2.75 + j * 1.05
    box(s, 0.7, y + 0.06, 0.18, 0.18, fill=GR if j == 3 else INK)
    T(s, 1.1, y, 1.4, 0.32, P(d, S(D8, 15, INK)))
    T(s, 1.1, y + 0.34, 2.75, 0.58, P(t_, S(A4, 11, INK), ls=1.3))

# ── 저장 ──
D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False, indent=0)
json.dump([1, 6, 8, 10, 14, 18], open(os.path.join(HERE, "_preview.json"), "w"))
