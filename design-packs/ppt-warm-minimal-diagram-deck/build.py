# -*- coding: utf-8 -*-
"""ppt-warm-minimal-diagram-deck — renewal v5 네이티브 템플릿 (20장).
가상 HR·조직문화 컨설팅 '결 피플랩'이 가상 고객 '윤슬로지스'에 내는 조직 진단·변화 관리 제안서.
시그니처 모티프: 궤도 노드(Orbit Node) — 동심 헤어라인 궤도 + 속 빈 원 노드 + 테라코타 솔리드 한 점.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
BG, SUR, INK, MUT, ACC, RUL = "F2EBDF", "FBF7EF", "3D3528", "8A8170", "C2693F", "D6CCB8"
ACC_T, ACC_S = "DEB097", "8C4C2D"          # 테라코타 틴트 / 셰이드 (테마 슬롯용)

THEME = {
    "name": "Warm Minimal Diagram",
    "colors": {"dk1": INK, "lt1": SUR, "dk2": MUT, "lt2": BG, "accent1": ACC, "accent2": INK,
               "accent3": MUT, "accent4": RUL, "accent5": ACC_T, "accent6": ACC_S,
               "hlink": ACC, "folHlink": MUT},
    "major": "Work Sans Medium", "minor": "Work Sans",
}

WS3, WS4, WS5, WS6 = face("worksans", 300), face("worksans", 400), face("worksans", 500), face("worksans", 600)

# ── 그리드: 좌우 0.9in, 12열, 거터 0.2in ─────────────────────────────────
ML, CR = 0.9, 12.433
CW = CR - ML
GUT = 0.2
COL = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COL + GUT)


def span(n):
    return n * COL + (n - 1) * GUT


T_TITLE = S(WS5, 26, INK, spc=-0.6)
T_LBL = S(WS6, 7.5, MUT, spc=1.4)
T_SRC, T_SRCB = S(WS4, 8, MUT), S(WS6, 8, MUT)


def theme_ea(prs, major_ea="Pretendard Medium", minor_ea="Pretendard"):
    """테마 글꼴: 라틴 Work Sans + 동아시아 Pretendard (kit은 latin=ea 동일 지정)."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for kind, ea in (("majorFont", major_ea), ("minorFont", minor_ea)):
        f = root.find(".//a:fontScheme/a:" + kind, ns)
        f.find("a:ea", ns).set("typeface", ea)
        for fnt in f.findall("a:font", ns):
            if fnt.get("script") == "Hang":
                fnt.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


D = Deck(THEME)
theme_ea(D.prs)
D.prs.core_properties.title = "웜 미니멀 다이어그램 — 조직 진단·변화 관리 제안서 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_DARK, L_DIV, L_BODY, L_FULL = ("01 표지 · 궤도", "05 본문 · 다크", "03 간지 · 다크 궤도",
                                          "02 본문 · 결론 제목", "04 풀블리드 · 여백")
D.keep_layouts({0: L_COVER, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, BG)
bg(D.layouts[L_DIV], INK)
bg(D.layouts[L_DARK], INK)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


for ph in list(D.layouts[L_DARK].placeholders):
    if ph.placeholder_format.type not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
        ph._element.getparent().remove(ph._element)

lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 1.95, 6.3, 2.8, 84, WS5, INK,
                  spc=-3, ls=0.98, prompt="두 줄 이내의 짧은 헤드라인")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.85, 6.0, 0.95, 15, WS5, INK,
                  ls=1.35, prompt="고객사 · 문서 성격 · 기간")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.86, CW - 0.6, 0.98, 26, WS5, INK,
                  spc=-0.6, ls=1.1, prompt="결론을 한 문장으로 쓴 제목 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DARK], PP_PLACEHOLDER.TITLE)[0], ML, 0.86, CW - 0.6, 0.98, 26, WS5, BG,
                  spc=-0.6, ls=1.1, prompt="결론을 한 문장으로 쓴 제목 (최대 2줄)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 7.55, 2.45, 4.88, 0.95, 40, WS5, BG, spc=-1.2, ls=1.0,
                  prompt="섹션 이름")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 7.55, 3.55, 4.6, 1.1, 13, WS4, RUL, ls=1.5,
                  prompt="이 섹션이 답하는 질문 1~2문장")


# ── 기하 헬퍼 ─────────────────────────────────────────────────────────
def pol(ox, oy, r, deg):
    a = math.radians(deg)
    return (ox + r * math.cos(a), oy + r * math.sin(a))


def ring(s, ox, oy, r, color=INK, lw=0.75, alpha=None, dash=None):
    o = box(s, ox - r, oy - r, 2 * r, 2 * r, line=color, lw=lw, dash=dash, shape="oval")
    if alpha is not None:
        line_alpha(o, alpha)
    return o


def disc(s, ox, oy, r, fill, alpha=None):
    o = box(s, ox - r, oy - r, 2 * r, 2 * r, fill=fill, shape="oval")
    if alpha is not None:
        set_fill(o, fill, alpha=alpha)
    return o


def node(s, x, y, d, fill=BG, color=INK, lw=1.0, alpha=None):
    o = box(s, x - d / 2, y - d / 2, d, d, fill=fill, line=color, lw=lw, shape="oval")
    if alpha is not None:
        line_alpha(o, alpha)
    return o


def dot(s, x, y, d, color=ACC):
    return box(s, x - d / 2, y - d / 2, d, d, fill=color, shape="oval")


def seg(s, p, q, color=INK, w=0.75, alpha=None, dash=None, tail=None):
    c = line(s, p[0], p[1], q[0], q[1], color, w, dash=dash, tail=tail)
    if alpha is not None:
        line_alpha(c, alpha)
    return c


def arc(s, ox, oy, r, a0, a1, color=ACC, lw=2.0, alpha=None):
    n = max(8, int(abs(a1 - a0) / 3))
    o = poly(s, [pol(ox, oy, r, a0 + (a1 - a0) * i / n) for i in range(n + 1)], line=color, lw=lw, closed=False)
    if alpha is not None:
        line_alpha(o, alpha)
    return o


def sector(s, ox, oy, r, a0, a1, fill=ACC, alpha=0.08):
    n = max(8, int(abs(a1 - a0) / 3))
    return poly(s, [(ox, oy)] + [pol(ox, oy, r, a0 + (a1 - a0) * i / n) for i in range(n + 1)], fill=fill, alpha=alpha)


def arrowhead(s, x, y, dx, dy, color=INK, size=0.1):
    L = math.hypot(dx, dy)
    ux, uy = dx / L, dy / L
    rot = math.degrees(math.atan2(ux, -uy))
    w, h = size, size * 0.9
    return box(s, x - ux * h / 2 - w / 2, y - uy * h / 2 - h / 2, w, h, fill=color, shape="tri", rot=rot)


def curve(s, p0, p1, bend=0.25, color=INK, lw=1.0, arrow=True, alpha=None, dash=False):
    """1pt 곡선 커넥터(2차 베지어 샘플링) + 얇은 삼각 화살촉."""
    (x0, y0), (x1, y1) = p0, p1
    dx, dy = x1 - x0, y1 - y0
    L = math.hypot(dx, dy)
    qx, qy = (x0 + x1) / 2 - dy / L * bend * L, (y0 + y1) / 2 + dx / L * bend * L
    pts = [((1 - t) ** 2 * x0 + 2 * (1 - t) * t * qx + t * t * x1, (1 - t) ** 2 * y0 + 2 * (1 - t) * t * qy + t * t * y1)
           for t in [i / 28 for i in range(29)]]
    o = poly(s, pts, line=color, lw=lw, closed=False)
    if dash:
        o.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if alpha is not None:
        line_alpha(o, alpha)
    if arrow:
        arrowhead(s, x1, y1, x1 - qx, y1 - qy, color, 0.09)
    return o


def check_icon(s, x, y, color=INK):
    return poly(s, [(x, y + 0.07), (x + 0.05, y + 0.12), (x + 0.15, y + 0.01)], line=color, lw=1.25, closed=False)


def orbit_mark(s, x, y, dark=False):
    c = BG if dark else INK
    return [ring(s, x, y, 0.14, c, 0.5, alpha=0.55), ring(s, x, y, 0.085, c, 0.5, alpha=0.55), dot(s, x, y, 0.055)]


def numu(num, unit, size, usize, color=INK, a="l", ucolor=None):
    return P([(num, S(WS3, size, color, spc=-size * 0.03)), (unit, S(WS4, usize, ucolor or color))], a=a, ls=1.0)


# ── 레이아웃 정적 장식 (룰·바닥글·쪽 번호·궤도 마크) ───────────────────────
sc = D.scratch()
DOC = "GYEOL PEOPLE LAB  ·  윤슬로지스 조직 진단 2026"
for lname, dark in ((L_BODY, False), (L_DARK, True)):
    ln_ = line(sc, ML, 6.86, CR, 6.86, MUT if dark else RUL, 0.75 if dark else 1.0)
    if dark:
        line_alpha(ln_, 0.6)
    D.move_to_layout(ln_, lname)
    D.move_to_layout(text(sc, CR - 4.6, 6.97, 4.1, 0.2, P(DOC, S(WS5, 7.5, MUT, spc=0.8), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.4, 6.955, 0.4, 0.22, S(WS5, 9, BG if dark else INK)), lname)
    for sh in orbit_mark(sc, CR - 0.14, 0.66, dark):
        D.move_to_layout(sh, lname)
D.move_to_layout(text(sc, CR - 4.6, 6.97, 4.1, 0.2, P(DOC, S(WS5, 7.5, MUT, spc=0.8), a="r"),
                      wrap=False, check=False), L_DIV)
D.move_to_layout(D.field_box(sc.shapes, CR - 0.4, 6.955, 0.4, 0.22, S(WS5, 9, BG)), L_DIV)


def source(s, src, dark=False):
    paras = []
    for l_ in src.split("\n"):
        k = l_.find(":")
        if 0 < k <= 3:
            paras.append(P([(l_[:k + 1], T_SRCB), (l_[k + 1:], T_SRC)], ls=1.25))
        else:
            paras.append(P(l_, T_SRC, ls=1.25))
    text(s, ML, 6.95, 7.6, 0.42, paras)


def body(title, kicker, notes, src=None, dark=False, bgc=None):
    s = D.slide(L_DARK if dark else L_BODY, notes)
    st = S(WS5, 26, BG if dark else INK, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.1))
    _check_fit(P(title, st, ls=1.1), CW - 0.6, 0.98, label="title")
    text(s, ML, 0.56, 9, 0.2, P(kicker, S(WS6, 8.5, ACC, spc=1.8)), wrap=False, check=False)
    if src:
        source(s, src, dark)
    if bgc:
        bg(s, bgc)
    return s


def legend_line(s, x, y, label, color, dash=None, lw=1.0, st=None):
    seg(s, (x, y + 0.09), (x + 0.3, y + 0.09), color, lw, dash=dash)
    text(s, x + 0.4, y, 3.0, 0.2, P(label, st or S(WS5, 9, MUT)), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 궤도 시스템이 화면의 60% 이상
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 궤도] 제목·부제는 플레이스홀더입니다. 오른쪽 궤도는 시그니처 모티프로, 중심의 테라코타 점이 '연결이 몰린 한 곳'을 뜻합니다. 주제에 맞게 노드 위치만 옮기고, 테라코타 점은 반드시 하나만 둡니다.")
fill_tf(s.shapes.title.text_frame, P("다시 잇는\n조직", S(WS5, 84, INK, spc=-3), ls=0.98))
_check_fit(P("다시 잇는\n조직", S(WS5, 84, INK, spc=-3), ls=0.98), 6.3, 2.8, label="cover title")
fill_tf(_ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0].text_frame,
        [P("윤슬로지스 조직 진단 및 변화 관리 제안, 2027–2028", S(WS5, 15, INK), ls=1.35),
         P("몰입도 서베이 1,036명 · 협업 네트워크 2,380건 · 심층 인터뷰 48명", S(WS4, 11, MUT), ls=1.5, sb=4)])
OX, OY = 9.75, 3.7
R = [0.62, 1.15, 1.75, 2.4, 3.1, 3.85, 4.65, 5.5, 6.4]
bgs = [disc(s, OX, OY, 1.15, ACC, 0.05), disc(s, OX, OY, 0.62, ACC, 0.10)]
for r in R:
    if r <= 2.4:
        bgs.append(ring(s, OX, OY, r, INK, 0.75, alpha=0.55))
    elif r <= 3.85:
        bgs.append(ring(s, OX, OY, r, INK, 0.75, alpha=0.3))
    else:
        bgs.append(ring(s, OX, OY, r, RUL, 0.75))
NODES = [(1, -35, .16), (1, 140, .13), (2, 20, .2), (2, 205, .15), (2, 295, .12), (3, -70, .22), (3, 110, .17),
         (3, 165, .13), (4, -15, .16), (4, 62, .24), (4, 232, .19), (5, 200, .17), (5, -112, .15), (5, 28, .14),
         (6, 150, .18), (6, 212, .13), (7, 172, .15), (4, 108, .13)]
pts = [(pol(OX, OY, R[k], a), d, k) for k, a, d in NODES]
for p, d, k in pts:
    if k <= 4:
        bgs.append(seg(s, (OX, OY), p, INK, 0.5, alpha=0.45))
for i, j in [(12, 5), (9, 13), (10, 11), (14, 16), (6, 17)]:
    bgs.append(seg(s, pts[i][0], pts[j][0], MUT, 0.5, alpha=0.6, dash="dash"))
for p, d, k in pts:
    bgs.append(node(s, p[0], p[1], d))
bgs.append(dot(s, OX, OY, 0.3))
for sh in reversed(bgs):
    to_back(sh)
text(s, ML, 1.6, 6.5, 0.22, P("ORGANIZATION DIAGNOSIS & CHANGE PROPOSAL", S(WS6, 9, ACC, spc=2.2)), wrap=False)
line(s, ML, 6.3, ML + 5.2, 6.3, INK, 0.75)
text(s, ML, 6.45, 7.0, 0.25, P([("GYEOL PEOPLE LAB", S(WS6, 8.5, INK, spc=2)),
                               ("      2026.11.28  ·  제안서 v1.2  ·  대외비", S(WS4, 8.5, MUT, spc=0.4))]), wrap=False)
box(s, 9.55, 6.44, 2.9, 0.28, fill=BG)
dot(s, 9.68, 6.58, 0.1)
text(s, 9.82, 6.48, 2.6, 0.2, P("본부 간 연결의 61%가 거치는 통합관제팀", S(WS5, 8, MUT)), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = body("세 개의 질문으로 진단하고, 하나의 사이클로 바꾼다", "CONTENTS", bgc=SUR,
         notes="[02 본문 · 결론 제목] 목차 원형입니다. 행마다 번호·섹션명·핵심 질문·포함 내용·쪽 범위를 둡니다. 오른쪽 작은 궤도 다이얼의 테라코타 호는 섹션 진척(1/3, 2/3, 3/3)이므로 섹션 수가 바뀌면 각도(120°×n)를 함께 바꿉니다.")
text(s, ML, 2.2, span(3), 0.2, P("이 제안서의 근거", T_LBL), wrap=False)
EV = [("1,036", "명", "몰입도 서베이 응답 · 응답률 83.5%\n2026년 9월, 전 직원 1,240명 대상"),
      ("2,380", "건", "본부 간 협업 연결 · 조직 네트워크 분석\n월 4회 이상 업무 교류를 서로 응답한 쌍"),
      ("48", "명", "심층 인터뷰 · 2026년 10월\n4개 본부, 근속 8개월~19년")]
yy = 2.55
for n_, u_, d_ in EV:
    text(s, ML, yy, span(3), 0.5, numu(n_, u_, 28, 11))
    text(s, ML, yy + 0.52, span(3), 0.42, P(d_, S(WS4, 9, MUT), ls=1.3))
    yy += 1.3
AG = [("몰입 진단", "몰입도는 왜 5년 사이 9점 내려앉았나", "몰입도 추이 · 몰입 동인 8개 · 이직 구조", "pp. 05–07"),
      ("협업 연결망", "협업은 어디로 흐르고, 어디서 막히나", "네트워크 지도 · 연결자 부하 · 팀 포지션 · 현장의 목소리", "pp. 09–12"),
      ("변화 설계와 실행", "무엇을, 어떤 순서로, 누가 바꾸나", "계층 압축 · 운영 방식 · 변화 사이클 · 로드맵 · 실행 체계 · 과제표", "pp. 14–19")]
Y0, RH = 2.2, 1.45
for i, (t_, q_, c_, p_) in enumerate(AG):
    y = Y0 + i * RH
    line(s, cx(3), y, CR, y, RUL if i else INK, 1.0)
    text(s, cx(3), y + 0.16, 1.2, 0.85, P(f"{i + 1:02d}", S(WS3, 48, INK, spc=-1.5)), check=False)
    text(s, cx(3) + 1.45, y + 0.2, 5.0, 0.42, P(t_, S(WS5, 22, INK, spc=-0.4)))
    text(s, cx(3) + 1.45, y + 0.66, 5.4, 0.28, P(q_, S(WS4, 12, INK)))
    text(s, cx(3) + 1.45, y + 0.98, 6.2, 0.26, P(c_, S(WS4, 9.5, MUT)))
    text(s, CR - 1.2, y + 0.24, 1.2, 0.22, P(p_, S(WS5, 10, MUT), a="r"), wrap=False)
    dx_, dy_ = CR - 1.62, y + 0.62
    ring(s, dx_, dy_, 0.27, INK, 0.5, alpha=0.4)
    ring(s, dx_, dy_, 0.16, INK, 0.5, alpha=0.4)
    a1 = -90 + 120 * (i + 1)
    arc(s, dx_, dy_, 0.27, -90, a1, ACC, 1.25)
    pp_ = pol(dx_, dy_, 0.27, a1)
    dot(s, pp_[0], pp_[1], 0.09)
line(s, cx(3), Y0 + 3 * RH, CR, Y0 + 3 * RH, RUL, 1.0)

# ════════════════════════════════════════════════════════════════════
# 03 요약 — 원인→비용 연쇄 (원 지름이 커지는 캐스케이드)
# ════════════════════════════════════════════════════════════════════
s = body("연결이 한 팀에 몰리면서 몰입이 무너졌고, 그 비용은 연 54.6억 원에 이른다", "EXECUTIVE SUMMARY",
         src="주: 이직 비용 = 1인 대체 비용 3,100만 원(채용·교육·생산성 손실) × 자발적 퇴사 176명\n출처: 결 피플랩 몰입도 서베이(2026.09, n=1,036)·조직 네트워크 분석, 윤슬로지스 인사 데이터",
         notes="[02 본문 · 결론 제목] 요약 원형 — 원인에서 비용까지 4단 연쇄입니다. 원 지름은 뒤로 갈수록 커지고, 마지막 결론 노드 하나만 테라코타 윤곽입니다. 수치를 바꿀 때 원 안 숫자와 아래 설명, 하단 제안 띠의 수치가 서로 맞는지 확인합니다.")
CY = 3.75
CH = [(2.05, 0.65, "46", "%", 28, 12, "원인", "연결자 149명의 과부하", "상위 12%가 본부 간\n협업 연결의 46%를 처리"),
      (4.85, 0.80, "39", "점", 36, 13, "증상", "통합관제팀 몰입도 39점", "연결이 몰린 팀이\n전사 평균보다 19점 낮다"),
      (7.95, 0.95, "14.2", "%", 38, 14, "결과", "자발적 이직률 14.2%", "12개월간 176명 퇴사,\n35%가 입사 1년 미만"),
      (11.28, 1.15, "54.6", "억", 44, 15, "비용", "연간 이직 비용 54.6억 원", "1인 대체 비용 3,100만 원\n× 퇴사 176명")]
LINKS = ["연결자 소진", "몰입 하락 → 이탈", "대체 채용 · 교육"]
for i, (x, r, n_, u_, ns, us, k_, h_, d_) in enumerate(CH):
    last = i == 3
    if last:
        disc(s, x, CY, r, ACC, 0.08)
        ring(s, x, CY, r, ACC, 1.0)
        ring(s, x, CY, r + 0.16, ACC, 0.5, alpha=0.35)
    else:
        node(s, x, CY, 2 * r, None, INK, 1.0)
    text(s, x - r, CY - 0.4, 2 * r, 0.8, numu(n_, u_, ns, us, a="c"), anchor="m", check=False)
    text(s, x - 1.15, 5.08, 2.3, 0.2, P(k_, S(WS6, 8, ACC if last else MUT, spc=1.4), a="c"), wrap=False)
    text(s, x - 1.15, 5.3, 2.3, 0.28, P(h_, S(WS5, 12, INK), a="c"))
    text(s, x - 1.15, 5.62, 2.3, 0.45, P(d_, S(WS4, 9.5, MUT), a="c", ls=1.3))
    if i < 3:
        x2, r2 = CH[i + 1][0], CH[i + 1][1]
        curve(s, (x + r + 0.06, CY - 0.12), (x2 - r2 - 0.08, CY - 0.12), bend=-0.28, color=INK, lw=1.0)
        mx_ = (x + r + x2 - r2) / 2
        text(s, mx_ - 0.9, CY - 0.86, 1.8, 0.2, P(LINKS[i], S(WS5, 9, MUT), a="c"), wrap=False)
box(s, ML, 6.22, CW, 0.42, line=INK, lw=0.75, shape="round", adj=[0.5], anchor="m", inset=0.2,
    paras=P([("제안   ", S(WS6, 8.5, ACC, spc=1.6)),
             ("18개월 변화 사이클에 6.4억 원을 투자해 자발적 이직률을 9.0%로 낮추면, 연 19.8억 원(투자액의 3.1배)을 아낀다.", S(WS5, 11, INK))]))


# ════════════════════════════════════════════════════════════════════
# 간지 — 190pt 번호를 감싸는 궤도 + 섹션 진척 호
# ════════════════════════════════════════════════════════════════════
def divider(num, title, en, desc, pages):
    s = D.slide(L_DIV, notes=f"[03 간지 · 다크 궤도] 섹션 {num:02d} 간지입니다. 제목·설명은 플레이스홀더이고, 190pt 번호와 궤도는 도형입니다. 테라코타 호는 섹션 진척(섹션 n/전체 N × 360°)이므로 섹션 수에 맞게 끝 각도와 점 위치를 함께 옮깁니다.")
    fill_tf(s.shapes.title.text_frame, P(title, S(WS5, 40, BG, spc=-1.2), ls=1.0))
    _check_fit(P(title, S(WS5, 40, BG, spc=-1.2), ls=1.0), 4.88, 0.95, label="div title")
    fill_tf(_ph(s, PP_PLACEHOLDER.BODY)[0].text_frame, P(desc, S(WS4, 13, RUL), ls=1.5))
    _check_fit(P(desc, S(WS4, 13, RUL), ls=1.5), 4.6, 1.1, label="div body")
    ox, oy = 3.15, 3.85
    RR = [1.75, 2.2, 2.65, 3.1, 3.55, 4.0]
    disc(s, ox, oy, 1.75, BG, 0.04)
    for r, a in zip(RR, [0.5, 0.42, 0.34, 0.26, 0.18, 0.12]):
        ring(s, ox, oy, r, BG, 0.75, alpha=a)
    for k, ang, d in [(1, 200, .14), (3, -50, .16), (4, 160, .12), (5, 40, .14), (0, 120, .1), (3, 115, .12), (5, -100, .12)]:
        p = pol(ox, oy, RR[k], ang + num * 17)
        node(s, p[0], p[1], d, INK, BG, 0.75, alpha=0.7)
    a1 = -90 + 120 * num
    arc(s, ox, oy, RR[2], -90, a1, ACC, 1.75)
    p = pol(ox, oy, RR[2], a1)
    dot(s, p[0], p[1], 0.26)
    text(s, ox - 2.3, oy - 1.45, 4.6, 2.9, P(f"{num:02d}", S(WS3, 190, BG, spc=-8), a="c"), anchor="m", check=False)
    text(s, 7.55, 2.12, 4.8, 0.22, P(f"SECTION {num:02d}  —  {en}", S(WS6, 9, ACC, spc=2.2)), wrap=False)
    yy = 4.85
    for pg, nm in pages:
        text(s, 7.55, yy, 4.8, 0.26, P([(pg, S(WS5, 9.5, MUT)), ("     " + nm, S(WS4, 10.5, RUL))]), wrap=False)
        yy += 0.3
    return s


divider(1, "몰입 진단", "ENGAGEMENT", "몰입도는 왜 5년 사이 9점 내려앉았나. 추이와 동인, 이직 구조로 답한다.",
        [("05", "몰입도 5년 추이"), ("06", "몰입 동인 8개와 벤치마크"), ("07", "이직이 일어나는 곳")])

# ════════════════════════════════════════════════════════════════════
# 05 히어로 라인 차트
# ════════════════════════════════════════════════════════════════════
s = body("몰입도는 5년 사이 67점에서 58점으로 내려앉았고, 업계 평균과의 격차는 1점에서 8점으로 벌어졌다",
         "01  ·  ENGAGEMENT TREND",
         src="주: 몰입도 지수 = 12문항 5점 척도의 100점 환산, 값축 50점부터 · 업계 평균 = 동종 물류 12개사\n출처: 결 피플랩 몰입도 서베이(매년 9월, 2026년 n=1,036), 결 피플랩 벤치마크 DB",
         notes="[02 본문 · 결론 제목] 히어로 라인 차트 원형입니다. 네이티브 차트이므로 데이터 편집에서 값만 바꾸면 선과 값 라벨이 따라갑니다. 50·60·70 헤어라인, 2023 점선 주석, 오른쪽 격차 브래킷과 끝점 궤도 링은 도형이라 값이 바뀌면 위치를 옮깁니다(값축 50–72 고정, 50점부터 시작함을 축 라벨로 밝힘).")
YRS = ["2021", "2022", "2023", "2024", "2025", "2026"]
CO = (67, 65, 63, 61, 60, 58)
IN = (68, 67, 66, 66, 66, 66)
CXY = (ML, 2.0, CW, 4.6)
PL = (0.035, 0.12, 0.76, 0.76)
cc, _bw, vy, (PX, PY, PW, PH) = bar_geom(*CXY, PL, 6, 0, 72, vmin=50)
for v in (50, 60, 70):
    if v > 50:
        seg(s, (PX, vy(v)), (PX + PW, vy(v)), RUL, 0.5)
    text(s, PX - 0.45, vy(v) - 0.1, 0.36, 0.2, P(str(v), S(WS4, 8.5, MUT), a="r"), wrap=False)
seg(s, (cc(2), PY - 0.2), (cc(2), PY + PH), MUT, 0.75, dash="dash")
text(s, cc(2) + 0.1, PY - 0.3, 3.8, 0.2, P([("2023.03  ", S(WS6, 8.5, INK)), ("물류센터 2곳 통합 · 관제 일원화", S(WS4, 9, MUT))]), wrap=False)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("윤슬로지스", CO, number_format="0")
cd.add_series("업계 평균", IN, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(CXY[0]), E(CXY[1]), E(CXY[2]), E(CXY[3]), cd).chart
chart_base(ch, 10, MUT, face=WS4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 50, 72
axis_style(ch.category_axis, MUT, 10.5, line=INK, face=WS5)
for sr, col, lw, pos, fs, fc in ((ch.plots[0].series[0], ACC, 2.0, XL_LABEL_POSITION.BELOW, 13, ACC),
                                 (ch.plots[0].series[1], INK, 1.0, XL_LABEL_POSITION.ABOVE, 10, MUT)):
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(lw)
    sr.marker.style = XL_MARKER_STYLE.CIRCLE
    sr.marker.size = 7
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.rgb = rgb(BG)
    sr.marker.format.line.color.rgb = rgb(col)
    sr.marker.format.line.width = Pt(1.0)
    dl = sr.data_labels
    dl.show_value = True
    dl.position = pos
    dl.number_format, dl.number_format_is_linked = "0", False
    dl.font.size = Pt(fs)
    dl.font.color.rgb = rgb(fc)
    dl.font.name = FACE[WS5][0]
chart_fonts(ch, ea="Pretendard", latin="Work Sans")
ex, ey = cc(5), vy(58)
ring(s, ex, ey, 0.2, ACC, 0.75, alpha=0.55)
ring(s, ex, ey, 0.34, ACC, 0.5, alpha=0.28)
legend_line(s, PX, 2.12, "윤슬로지스", ACC, lw=2.0)
legend_line(s, PX + 1.55, 2.12, "업계 평균 (동종 물류 12개사)", INK)
bx = cc(5) + 0.5
seg(s, (bx, vy(66)), (bx, vy(58)), INK, 0.75)
seg(s, (bx - 0.06, vy(66)), (bx + 0.06, vy(66)), INK, 0.75)
seg(s, (bx - 0.06, vy(58)), (bx + 0.06, vy(58)), INK, 0.75)
text(s, bx + 0.18, (vy(66) + vy(58)) / 2 - 0.42, 2.4, 0.84, numu("−8", "점", 60, 16), anchor="m", check=False)
text(s, bx + 0.2, vy(58) + 0.12, 2.2, 0.5, P("업계 평균과의 격차\n2021년 1점 → 2026년 8점", S(WS4, 9.5, MUT), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 06 몰입 동인 가로 막대 + 벤치마크 핀
# ════════════════════════════════════════════════════════════════════
s = body("8개 몰입 동인 중 부서 간 협업이 41점으로 가장 낮고, 업계와의 격차도 21점으로 가장 크다",
         "01  ·  ENGAGEMENT DRIVERS", bgc=SUR,
         src="주: 동인 점수 = 동인별 3문항 5점 척도의 100점 환산 · 핀(▼) = 동종 물류 12개사 중앙값\n출처: 결 피플랩 몰입도 서베이(2026.09, n=1,036), 결 피플랩 벤치마크 DB(2026)",
         notes="[02 본문 · 결론 제목] 가로 막대 + 벤치마크 원형입니다. 막대는 속 빈 1pt 윤곽, 결론이 걸린 막대 1개만 테라코타 채움입니다. 값을 바꾸면 막대 위 삼각 핀(벤치마크)과 오른쪽 '업계 대비' 열 숫자를 함께 고칩니다.")
DRV = ["업무 의미", "동료 관계", "직무 자율성", "보상 공정성", "성장 기회", "리더 피드백", "변화 소통", "부서 간 협업"]
DV = [71, 68, 63, 55, 52, 47, 44, 41]
DB = [70, 69, 64, 60, 61, 63, 58, 62]
CXY = (ML, 2.3, 7.2, 4.3)
PL = (0.25, 0.02, 0.68, 0.96)
cc, bh, vx, (PX, PY, PW, PH) = bar_geom(*CXY, PL, 8, 150, 100, horizontal=True)
cd = CategoryChartData()
cd.categories = DRV
cd.add_series("2026 점수", DV, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CXY[0]), E(CXY[1]), E(CXY[2]), E(CXY[3]), cd).chart
chart_base(ch, 10, MUT, face=WS4, plot_layout=PL)
ch.category_axis.reverse_order = True
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
axis_style(ch.category_axis, INK, 10.5, line=INK, face=WS5)
pl = ch.plots[0]
pl.gap_width = 150
ser = pl.series[0]
fill_of(ser.format, None, line=INK, lw=1.0)
fill_of(ser.points[7].format, ACC, line=ACC, lw=1.0)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "0", False
dl.font.size = Pt(11)
dl.font.color.rgb = rgb(INK)
dl.font.name = FACE[WS5][0]
chart_fonts(ch, ea="Pretendard", latin="Work Sans")
for i, b_ in enumerate(DB):
    arrowhead(s, vx(b_), cc(i) - bh / 2 - 0.015, 0, 1, MUT if i != 7 else INK, 0.1)
text(s, PX, 2.05, 3.0, 0.2, P([("▼ ", S(WS5, 8, MUT)), ("업계 벤치마크", S(WS5, 9, MUT))]), wrap=False)
text(s, 8.25, 2.05, 0.8, 0.2, P("업계 대비", T_LBL, a="r"), wrap=False)
for i, (v, b_) in enumerate(zip(DV, DB)):
    g = v - b_
    t_ = f"+{g}" if g > 0 else (f"−{-g}" if g < 0 else "0")
    text(s, 8.25, cc(i) - 0.12, 0.8, 0.24, P(t_, S(WS5, 11, ACC if i == 7 else INK), a="r"), wrap=False)
seg(s, (9.45, 2.3), (9.45, 6.55), RUL, 0.75)
text(s, 9.75, 2.2, 2.7, 1.2, numu("−21", "점", 80, 18), check=False)
text(s, 9.75, 3.55, 2.68, 0.62, P("하위 3개 동인은 모두\n사람 사이의 연결이다", S(WS5, 14, INK, spc=-0.2), ls=1.3))
text(s, 9.75, 4.3, 2.68, 1.3, P("리더 피드백 −16, 변화 소통 −14, 부서 간 협업 −21. 보상(−5)이나 성장(−9)보다 연결의 결손이 몰입을 더 끌어내린다.", S(WS4, 10.5, MUT), ls=1.45))
text(s, 9.75, 5.75, 2.68, 0.5, P("부서 간 협업 ↔ 몰입도 상관 r = 0.71\n팀 단위 14개", S(WS5, 9, INK), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 07 이직 — 세로 막대 + 도넛
# ════════════════════════════════════════════════════════════════════
s = body("자발적 퇴사 176명 중 35%가 입사 1년 안에 떠났고, 떠난 이유의 45%는 리더·협업 갈등이었다",
         "01  ·  VOLUNTARY TURNOVER",
         src="주: 이직률 = 자발적 퇴사 ÷ 구간 인원. 전사 14.2% = 176 ÷ 1,240명 · 기간 2025.10–2026.09\n출처: 윤슬로지스 인사 데이터, 퇴사 면담 기록(n=176)",
         notes="[02 본문 · 결론 제목] 막대 + 도넛 2패널 원형입니다. 두 차트 모두 네이티브라 데이터 편집으로 값을 바꿉니다. 강조 막대(테라코타)는 결론이 걸린 1개만, 도넛은 3조각 이하로 둡니다. 막대 아래 인원 줄과 전사 평균 점선, 도넛 가운데 숫자·범례는 도형이므로 함께 고칩니다.")
text(s, ML, 2.05, 6.4, 0.25, P([("근속 구간별 자발적 이직률", S(WS5, 12, INK)), ("   %", S(WS4, 9.5, MUT))]), wrap=False)
TEN = ["1년 미만", "1–3년", "3–5년", "5–10년", "10년 이상"]
TV = [31.0, 18.3, 11.5, 7.1, 4.5]
THC = [200, 300, 260, 280, 200]
CXY = (ML, 2.35, 6.4, 3.85)
PL = (0.02, 0.13, 0.96, 0.72)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(*CXY, PL, 5, 150, 35)
seg(s, (PX, vy(14.2)), (PX + PW, vy(14.2)), MUT, 0.75, dash="dash")
text(s, PX + PW - 1.6, vy(14.2) - 0.24, 1.6, 0.2, P("전사 14.2%", S(WS5, 9, MUT), a="r"), wrap=False)
cd = CategoryChartData()
cd.categories = TEN
cd.add_series("자발적 이직률", TV, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CXY[0]), E(CXY[1]), E(CXY[2]), E(CXY[3]), cd).chart
chart_base(ch, 10, MUT, face=WS4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 35
axis_style(ch.category_axis, INK, 10.5, line=INK, face=WS5)
pl = ch.plots[0]
pl.gap_width = 150
ser = pl.series[0]
fill_of(ser.format, None, line=INK, lw=1.0)
fill_of(ser.points[0].format, ACC, line=ACC, lw=1.0)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "0.0", False
dl.font.size = Pt(13)
dl.font.color.rgb = rgb(INK)
dl.font.name = FACE[WS5][0]
chart_fonts(ch, ea="Pretendard", latin="Work Sans")
for i, h_ in enumerate(THC):
    text(s, cc(i) - 0.5, PY + PH + 0.34, 1.0, 0.2, P(f"{h_}명", S(WS4, 8.5, MUT), a="c"), wrap=False)
seg(s, (7.75, 2.1), (7.75, 6.55), RUL, 0.75)
text(s, 8.1, 2.05, 4.3, 0.25, P([("퇴사 사유", S(WS5, 12, INK)), ("   퇴사 면담, n=176", S(WS4, 9.5, MUT))]), wrap=False)
cd = CategoryChartData()
cd.categories = ["리더·협업 갈등", "보상·처우", "기타"]
cd.add_series("퇴사자", (79, 57, 40), number_format="0")
DX, DYY, DS = 8.1, 2.5, 2.75
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DYY), E(DS), E(DS), cd).chart
chart_base(ch, 10, MUT, face=WS4, plot_layout=(0.02, 0.02, 0.96, 0.96))
ser = ch.plots[0].series[0]
for i, c_ in enumerate((ACC, INK, RUL)):
    fill_of(ser.points[i].format, c_, line=BG, lw=1.5)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is not None:
    hs.set("val", "78")
chart_fonts(ch, ea="Pretendard", latin="Work Sans")
dcx, dcy = DX + DS / 2, DYY + DS / 2
text(s, dcx - 0.9, dcy - 0.42, 1.8, 0.6, numu("176", "명", 36, 12, a="c"), anchor="m", check=False)
text(s, dcx - 0.9, dcy + 0.2, 1.8, 0.2, P("자발적 퇴사", S(WS5, 9, MUT), a="c"), wrap=False)
LG = [("리더·협업 갈등", "44.9%", "79명", ACC), ("보상·처우", "32.4%", "57명", INK), ("기타 (이사·학업 등)", "22.7%", "40명", RUL)]
for i, (l_, p_, n_, c_) in enumerate(LG):
    y = 2.75 + i * 0.8
    seg(s, (11.1, y + 0.1), (11.38, y + 0.1), c_, 2.0)
    text(s, 11.1, y + 0.2, 1.4, 0.2, P(l_, S(WS5, 9, INK)), wrap=False)
    text(s, 11.1, y + 0.4, 1.4, 0.34, P([(p_, S(WS3, 15, INK)), ("  " + n_, S(WS4, 8.5, MUT))]), wrap=False)
text(s, 8.1, 5.45, 4.3, 0.3, P("리더·협업 갈등 79명 중 52명이 입사 3년 미만", S(WS5, 12, INK)))
text(s, 8.1, 5.8, 4.3, 0.6, P("관계가 자리 잡기 전에 떠난다. 온보딩과 리더 1:1이 첫 번째 레버다.", S(WS4, 10.5, MUT), ls=1.4))

divider(2, "협업 연결망", "COLLABORATION NETWORK", "협업은 어디로 흐르고 어디서 막히나. 본부 간 연결 2,380건을 지도로 그렸다.",
        [("09", "협업 네트워크 지도"), ("10", "연결자 149명의 부하"), ("11", "팀별 몰입도 × 연결도"), ("12", "현장의 목소리")])

# ════════════════════════════════════════════════════════════════════
# 09 협업 네트워크 지도 (쇼피스 다이어그램)
# ════════════════════════════════════════════════════════════════════
s = body("본부 사이의 협업은 통합관제팀 한 곳으로 몰린다 — 본부 간 연결 2,380건 중 61%가 이곳을 거친다",
         "02  ·  COLLABORATION NETWORK",
         src="주: 노드 = 팀(원 크기 ∝ √인원), 선 = 월 4회 이상 업무 교류를 서로 응답한 팀 쌍 · 위치는 연결 구조를 보이기 위한 배치\n출처: 결 피플랩 조직 네트워크 분석(ONA, 2026.09, n=1,036)",
         notes="[02 본문 · 결론 제목] 네트워크 지도 원형입니다. 팀은 속 빈 원(지름 ∝ √인원), 본부 안 연결은 잉크 헤어라인, 허브를 거치는 연결만 테라코타입니다. 노드를 옮길 때는 연결선 끝점도 함께 옮기고, 허브(테라코타 솔리드)는 하나만 둡니다.")
HUB = (5.0, 4.25)
TEAMS = {  # name: (x, y, headcount, division)
    "수도권센터": (1.75, 5.3, 248, "운영"), "영남센터": (3.0, 5.95, 196, "운영"), "배송운영": (3.3, 4.7, 92, "운영"),
    "품질안전": (1.95, 4.2, 36, "운영"), "기업영업": (6.3, 2.85, 96, "영업"), "이커머스영업": (7.45, 3.1, 84, "영업"),
    "고객성공": (6.55, 3.8, 64, "영업"), "영업기획": (7.6, 2.45, 36, "영업"), "플랫폼개발": (6.6, 5.6, 92, "플랫폼"),
    "데이터": (7.7, 5.2, 54, "플랫폼"), "인프라": (7.55, 6.15, 44, "플랫폼"), "인사": (2.0, 2.75, 62, "경영지원"),
    "재무·총무": (3.15, 2.5, 88, "경영지원"),
}


def dia(hc):
    return 0.04 * math.sqrt(hc) + 0.14


names = list(TEAMS)
for i, a in enumerate(names):
    for b in names[i + 1:]:
        if TEAMS[a][3] == TEAMS[b][3]:
            seg(s, TEAMS[a][:2], TEAMS[b][:2], INK, 0.75, alpha=0.5)
for a in ("수도권센터", "영남센터", "배송운영", "품질안전"):
    seg(s, HUB, TEAMS[a][:2], INK, 0.75, alpha=0.5)
for a, b in (("기업영업", "재무·총무"), ("데이터", "고객성공"), ("인사", "수도권센터")):
    seg(s, TEAMS[a][:2], TEAMS[b][:2], MUT, 0.75, dash="dash")
for a in ("기업영업", "이커머스영업", "고객성공", "플랫폼개발", "데이터", "인사", "재무·총무"):
    seg(s, HUB, TEAMS[a][:2], ACC, 1.0)
for a, (x, y, hc, dv) in TEAMS.items():
    node(s, x, y, dia(hc))
ring(s, HUB[0], HUB[1], 0.4, ACC, 0.75, alpha=0.5)
ring(s, HUB[0], HUB[1], 0.62, ACC, 0.5, alpha=0.25)
dot(s, HUB[0], HUB[1], dia(48))
LBL = {"수도권센터": ("b", 0), "영남센터": ("r", 0), "배송운영": ("r", -0.05), "품질안전": ("r", 0), "기업영업": ("l", 0),
       "이커머스영업": ("r", 0), "고객성공": ("l", 0), "영업기획": ("r", 0), "플랫폼개발": ("l", 0), "데이터": ("r", 0),
       "인프라": ("r", 0), "인사": ("l", 0), "재무·총무": ("r", 0)}
for a, (x, y, hc, dv) in TEAMS.items():
    side, dyo = LBL[a]
    r = dia(hc) / 2
    runs = [(a, S(WS5, 9, INK)), (f" {hc}", S(WS4, 8, MUT))]
    w = text_fit_w([P(runs)]) + 0.1
    if side == "r":
        bx_, by_, al = x + r + 0.06, y - 0.1 + dyo, "l"
    elif side == "l":
        bx_, by_, al = x - r - 0.06 - w, y - 0.1 + dyo, "r"
    else:
        bx_, by_, al = x - w / 2, y + r + 0.04, "c"
    box(s, bx_, by_, w, 0.2, fill=BG, paras=P(runs, a=al), inset=0.03, inset_tb=0, check=False)
box(s, HUB[0] - 0.62, HUB[1] + 0.66, 1.24, 0.22, fill=BG,
    paras=P([("통합관제팀", S(WS6, 9.5, ACC)), (" 48", S(WS4, 8, ACC))], a="c"), inset=0.02, inset_tb=0, check=False)
for t_, x, y in (("경영지원본부 · 150명", 1.2, 2.08), ("영업본부 · 280명", 5.95, 2.08), ("운영본부 · 620명", 1.2, 6.42),
                 ("플랫폼본부 · 190명", 5.6, 6.42)):
    text(s, x, y, 2.2, 0.2, P(t_, S(WS6, 8, MUT, spc=0.6)), wrap=False)
seg(s, (9.0, 2.3), (9.0, 6.55), RUL, 0.75)
text(s, 9.3, 2.2, 2.5, 0.2, P("BROKERAGE", T_LBL), wrap=False)
text(s, 9.3, 2.42, 3.1, 1.1, numu("61", "%", 76, 24), check=False)
text(s, 9.3, 3.62, 3.13, 0.62, P("통합관제팀 48명이 본부 간\n연결 1,452건에 관여한다", S(WS5, 13, INK, spc=-0.2), ls=1.3))
text(s, 9.3, 4.32, 3.13, 0.9, P("전체 인원의 3.9%가 본부 간 협업의 61%를 중개한다. 관제팀이 멈추면 본부 사이의 일도 멈춘다.", S(WS4, 10.5, MUT), ls=1.45))
legend_line(s, 9.3, 5.4, "통합관제팀 경유 연결", ACC)
legend_line(s, 9.3, 5.66, "본부 안 연결", INK, lw=0.75)
legend_line(s, 9.3, 5.92, "본부 간 직접 연결", MUT, dash="dash", lw=0.75)
node(s, 9.45, 6.27, 0.16)
text(s, 9.7, 6.18, 2.6, 0.2, P("원 크기 = 팀 인원", S(WS5, 9, MUT)), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 10 큰 숫자 — 테라코타 풀블리드 + 슬로프
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[04 풀블리드 · 여백] 큰 숫자 원형입니다. 300pt 숫자 하나와 9pt 각주로 스케일 대비를 극단까지 밉니다. 오른쪽 슬로프는 '인원 비중 → 연결 비중'의 두 100% 막대로, 비율이 바뀌면 상단 솔리드 구간 높이(전체 4.85in × 비율)와 띠 꼭짓점을 함께 옮깁니다. 이 장의 배경 테라코타가 덱 전체에서 유일한 색면입니다.")
bg(s, ACC)
text(s, ML, 0.75, 6, 0.22, P("02  ·  CONNECTOR LOAD", S(WS6, 9, SUR, spc=2.2)), wrap=False)
text(s, 0.62, 0.95, 7.4, 4.2, P([("46", S(WS3, 300, SUR, spc=-10)), ("%", S(WS3, 110, SUR))], ls=0.9), check=False)
text(s, ML, 5.0, 6.9, 0.95, P("상위 12% 연결자 149명이\n본부 간 협업 연결의 46%를 떠맡는다.", S(WS4, 22, SUR, spc=-0.4), ls=1.3))
text(s, ML, 6.62, 7.0, 0.42, P("출처: 결 피플랩 조직 네트워크 분석(ONA, 2026.09) · 협업 연결 = 월 4회 이상 업무 교류를 서로 응답한 쌍 · 연결자 = 본부 간 연결 수 상위 12%", S(WS4, 9, SUR), ls=1.3))
LB, RB, BW_, Y0_, H_ = 8.55, 11.45, 0.32, 1.15, 4.85
hp, ht = H_ * 0.12, H_ * 0.46
poly(s, [(LB + BW_, Y0_), (RB, Y0_), (RB, Y0_ + ht), (LB + BW_, Y0_ + hp)], fill=SUR, alpha=0.3)
poly(s, [(LB + BW_, Y0_ + hp), (RB, Y0_ + ht), (RB, Y0_ + H_), (LB + BW_, Y0_ + H_)], fill=SUR, alpha=0.1)
for x, h_ in ((LB, hp), (RB, ht)):
    box(s, x, Y0_, BW_, h_, fill=SUR)
    box(s, x, Y0_ + h_, BW_, H_ - h_, line=SUR, lw=0.75)
text(s, 6.9, Y0_ - 0.05, 1.55, 0.6, [P("149명", S(WS5, 16, SUR), a="r"), P("12%", S(WS4, 10, SUR), a="r")])
text(s, 6.9, Y0_ + hp + 1.9, 1.55, 0.6, [P("1,091명", S(WS5, 13, SUR), a="r"), P("88%", S(WS4, 10, SUR), a="r")])
text(s, RB + BW_ + 0.12, Y0_ - 0.05, 1.3, 0.6, [P("1,095건", S(WS5, 16, SUR)), P("46%", S(WS4, 10, SUR))])
text(s, RB + BW_ + 0.12, Y0_ + ht + 0.9, 1.3, 0.6, [P("1,285건", S(WS5, 13, SUR)), P("54%", S(WS4, 10, SUR))])
text(s, LB - 0.6, Y0_ + H_ + 0.12, 1.5, 0.22, P("인원 1,240명", S(WS5, 9.5, SUR), a="c"), wrap=False)
text(s, RB - 0.85, Y0_ + H_ + 0.12, 2.0, 0.22, P("본부 간 연결 2,380건", S(WS5, 9.5, SUR), a="c"), wrap=False)
text(s, 9.05, 1.72, 2.2, 0.42, P("1인당 연결 부하\n평균의 3.8배", S(WS5, 9.5, SUR), a="c", ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 11 팀 매트릭스 — 몰입도 × 연결도 버블
# ════════════════════════════════════════════════════════════════════
s = body("연결도 1위 통합관제팀의 몰입도는 39점으로 가장 낮다 — 연결이 몰린 곳에서 소진이 시작된다",
         "02  ·  TEAM POSITION",
         src="주: 연결도 = 본부 간 연결 중심성 0–100 환산, 원 크기 ∝ √팀 인원 · 축 교차 = 전사 평균(연결도 50, 몰입도 58)\n출처: 결 피플랩 몰입도 서베이·조직 네트워크 분석(2026.09)",
         notes="[02 본문 · 결론 제목] 2×2 버블 매트릭스 원형입니다. 사분면은 채우지 않고 1pt 십자 축만 둡니다. 버블은 속 빈 원, 결론이 걸린 팀 1개만 테라코타 솔리드입니다. 좌표 변환: x = 1.4 + 7.0×(연결도−10)/90, y = 6.35 − 4.15×(몰입도−35)/40 (in).")


def mpx(v):
    return 1.4 + 7.0 * (v - 10) / 90


def mpy(v):
    return 6.35 - 4.15 * (v - 35) / 40


MX = {"통합관제": (92, 39, 48), "수도권센터": (44, 55, 248), "영남센터": (28, 52, 196), "배송운영": (60, 57, 92),
      "품질안전": (48, 62, 36), "기업영업": (62, 65, 96), "이커머스영업": (54, 62, 84), "고객성공": (72, 51, 64),
      "영업기획": (46, 67, 36), "플랫폼개발": (30, 68, 92), "데이터": (76, 65, 54), "인프라": (24, 63, 44),
      "인사": (38, 61, 62), "재무·총무": (14, 60, 88)}
ax_, ay_ = mpx(50), mpy(58)
seg(s, (ax_, 2.2), (ax_, 6.35), INK, 1.0)
seg(s, (1.4, ay_), (8.4, ay_), INK, 1.0)
for t_, x, y, al in (("몰입도 높음", ax_ + 0.1, 2.12, "l"), ("몰입도 낮음", ax_ + 0.1, 6.2, "l"),
                     ("연결 적음", 1.4, ay_ + 0.06, "l"), ("연결 많음", 7.2, ay_ + 0.06, "r")):
    text(s, x if al == "l" else x, y, 1.2, 0.2, P(t_, S(WS5, 9, INK), a=al), wrap=False)
for t_, x, y, al in (("자족형", 1.45, 2.2, "l"), ("연결 허브", 7.2, 2.2, "r"), ("고립", 1.45, 6.3, "l"),
                     ("소진 위험", 7.2, 6.3, "r")):
    text(s, x, y, 1.2, 0.2, P(t_, S(WS6, 8, MUT, spc=1.2), a=al), wrap=False)
for a, (cxv, cyv, hc) in MX.items():
    x, y, d = mpx(cxv), mpy(cyv), 0.05 * math.sqrt(hc)
    if a == "통합관제":
        ring(s, x, y, d / 2 + 0.14, ACC, 0.75, alpha=0.5)
        dot(s, x, y, d)
    else:
        node(s, x, y, d, None, INK, 1.0)
MLB = {"수도권센터": "b", "영남센터": "l", "배송운영": "r", "품질안전": "t", "기업영업": "t", "이커머스영업": "r",
       "고객성공": "r", "영업기획": "t", "플랫폼개발": "l", "데이터": "r", "인프라": "l", "인사": "l", "재무·총무": "r"}
for a, side in MLB.items():
    cxv, cyv, hc = MX[a]
    x, y, r = mpx(cxv), mpy(cyv), 0.025 * math.sqrt(hc)
    st = S(WS5, 8.5, INK)
    w = text_fit_w([P(a, st)]) + 0.08
    if side == "r":
        bx_, by_, al = x + r + 0.05, y - 0.1, "l"
    elif side == "l":
        bx_, by_, al = x - r - 0.05 - w, y - 0.1, "r"
    elif side == "t":
        bx_, by_, al = x - w / 2, y - r - 0.22, "c"
    else:
        bx_, by_, al = x - w / 2, y + r + 0.02, "c"
    text(s, bx_, by_, w, 0.2, P(a, st, a=al), wrap=False)
tx, ty = mpx(92), mpy(39)
text(s, tx - 2.45, ty - 0.12, 2.15, 0.24, P([("통합관제팀", S(WS6, 9.5, ACC)), ("  연결도 92 · 몰입도 39", S(WS4, 8.5, ACC))], a="r"), wrap=False)
seg(s, (9.0, 2.3), (9.0, 6.55), RUL, 0.75)
text(s, 9.3, 2.2, 2.5, 0.2, P("BURNOUT SIGNAL", T_LBL), wrap=False)
text(s, 9.3, 2.42, 3.1, 1.1, numu("39", "점", 76, 20), check=False)
text(s, 9.3, 3.62, 3.13, 0.62, P("본부 간 연결의 61%를 맡은 팀이\n전사에서 가장 지쳐 있다", S(WS5, 13, INK, spc=-0.2), ls=1.3))
text(s, 9.3, 4.32, 3.13, 1.15, P("통합관제팀 48명의 몰입도는 전사 평균 58점보다 19점 낮다. 연결을 나누지 않으면 가장 중요한 노드부터 끊어진다.", S(WS4, 10.5, MUT), ls=1.45))
text(s, 9.3, 5.7, 3.13, 0.5, P("소진 위험 사분면 3개 팀 = 204명\n통합관제 48 · 고객성공 64 · 배송운영 92", S(WS5, 9, INK), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 12 인용 — 아이보리, 거대 테라코타 따옴표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[04 풀블리드 · 여백] 인용 원형입니다. 거대 테라코타 따옴표 하나와 40pt 라이트 인용문, 넓은 여백이 전부입니다. 인용은 실제 인터뷰 문장을 그대로 쓰되 2줄을 넘기지 않고, 출처에는 소속·연차와 '몇 명 중 몇 명'이 같은 말을 했는지 적습니다.")
bg(s, SUR)
text(s, 0.75, 0.3, 2.4, 3.0, P("“", S("georgia", 260, ACC, ea="georgia")), check=False)
text(s, 2.55, 1.45, 6, 0.22, P("02  ·  VOICES FROM THE FLOOR", S(WS6, 9, ACC, spc=2.2)), wrap=False)
text(s, 2.55, 1.9, 9.8, 2.1, P("회의는 많은데, 결정은 늘\n관제팀 단톡방에서 납니다.", S(WS3, 44, INK, spc=-1.6), ls=1.2))
line(s, 2.55, 4.3, 3.35, 4.3, INK, 1.0)
text(s, 2.55, 4.45, 8, 0.3, P("운영본부 수도권센터 · 7년 차 파트장", S(WS5, 12, INK)))
text(s, 2.55, 4.78, 8, 0.26, P("심층 인터뷰 48명 중 17명이 같은 장면을 말했다 · 2026.10", S(WS4, 10, MUT)))
line(s, 2.55, 5.55, CR, 5.55, RUL, 1.0)
for x, q_, a_ in ((2.55, "“관제팀에 물어보라”가 제일 자주 듣는 답이에요.", "영업본부 고객성공팀 · 3년 차"),
                  (7.55, "새로 온 사람은 누구에게 물어야 할지부터 몰라요.", "플랫폼본부 데이터팀 · 입사 8개월")):
    text(s, x, 5.75, 4.7, 0.34, P(q_, S(WS4, 13, INK, spc=-0.2)))
    text(s, x, 6.12, 4.7, 0.22, P(a_, S(WS5, 9, MUT)), wrap=False)

divider(3, "변화 설계와 실행", "CHANGE DESIGN", "무엇을, 어떤 순서로, 누가 바꾸나. 18개월 한 사이클로 설계했다.",
        [("14", "보고 계층 6단계 → 4단계"), ("15", "일하는 방식의 변화"), ("16", "18개월 변화 사이클"), ("17", "실행 로드맵"),
         ("18", "실행 체계"), ("19", "과제와 목표 지표")])

# ════════════════════════════════════════════════════════════════════
# 14 계층 압축 사다리
# ════════════════════════════════════════════════════════════════════
s = body("보고 단계를 6단계에서 4단계로 줄이면 관리자는 198명에서 138명으로, 통제 범위는 8.0명으로 넓어진다",
         "03  ·  LAYER COMPRESSION",
         src="주: 통제 범위 = 비관리자 ÷ 관리자(CEO 제외). 현재 1,041 ÷ 198 = 5.3, 18개월 후 1,101 ÷ 138 = 8.0\n출처: 윤슬로지스 인사 데이터(2026.09), 결 피플랩 조직 설계안 v1.2",
         notes="[02 본문 · 결론 제목] 계층 사다리(조직 구조) 원형입니다. 층마다 라운드 윤곽 막대(폭은 층 위계를 보이는 피라미드), 없어지는 층은 점선 유령 막대로 자리를 남깁니다. 강조는 결론이 걸린 층 하나(테라코타 윤곽 + 8% 채움)입니다. 인원을 바꾸면 층 합계가 전체 인원과 같은지 확인합니다.")
LXc, RXc = 3.05, 10.28
WID = [1.1, 1.7, 2.3, 2.9, 3.5, 4.1]
RY = [2.45 + 0.66 * i for i in range(6)]
RHh = 0.46
text(s, ML, 2.04, 6.0, 0.22, P([("AS-IS", S(WS6, 8, MUT, spc=1.5)), ("    현재 6단계 · 관리자 198명 · 통제 범위 5.3명", S(WS5, 10, INK))]), wrap=False)
text(s, 8.0, 2.04, 4.43, 0.22, P([("TO-BE", S(WS6, 8, ACC, spc=1.5)), ("    18개월 후 4단계 · 관리자 138명 · 통제 범위 8.0명", S(WS5, 10, INK))]), wrap=False)
ASIS = [("CEO", "1"), ("본부장", "4"), ("실장", "10"), ("팀장", "14"), ("파트장", "170"), ("구성원", "1,041")]
TOBE = {0: ("CEO", "1"), 1: ("본부장", "4"), 3: ("팀장", "14"), 5: ("구성원", "1,221")}
for i, (n_, c_) in enumerate(ASIS):
    w = WID[i]
    box(s, LXc - w / 2, RY[i], w, RHh, line=INK, lw=1.0, shape="round", adj=[0.3],
        paras=P([(n_, S(WS5, 11, INK)), ("  " + c_, S(WS4, 10.5, MUT))], a="c"), inset=0.04)
for i in range(6):
    w = WID[i]
    if i in TOBE:
        n_, c_ = TOBE[i]
        emph = i == 5
        b_ = box(s, RXc - w / 2, RY[i], w, RHh, fill=ACC if emph else None, line=ACC if emph else INK, lw=1.0,
                 shape="round", adj=[0.3], inset=0.04,
                 paras=P([(n_, S(WS5, 11, INK)), ("  " + c_, S(WS4, 10.5, MUT)),
                          (("   셀 리더 120 포함") if emph else "", S(WS5, 9, ACC))], a="c"))
        if emph:
            set_fill(b_, ACC, alpha=0.08)
        seg(s, (LXc + WID[i] / 2 + 0.08, RY[i] + RHh / 2), (RXc - w / 2 - 0.1, RY[i] + RHh / 2), RUL, 0.75, tail="triangle")
    else:
        box(s, RXc - w / 2, RY[i], w, RHh, line=MUT, lw=0.75, dash="dash", shape="round", adj=[0.3], inset=0.04,
            paras=P([(ASIS[i][0], S(WS4, 10, MUT, strike=True)), ("   폐지", S(WS5, 9, MUT))], a="c"))
curve(s, (LXc + WID[2] / 2 + 0.08, RY[2] + 0.3), (RXc - WID[5] / 2 - 0.1, RY[5] + 0.07), bend=-0.18, color=MUT, lw=0.75)
curve(s, (LXc + WID[4] / 2 + 0.08, RY[4] + 0.3), (RXc - WID[5] / 2 - 0.1, RY[5] + 0.32), bend=0.1, color=MUT, lw=0.75)
box(s, 4.75, 3.86, 2.25, 0.22, fill=BG, paras=P("실장 10명 → 전문위원 트랙", S(WS5, 9, INK)), inset=0.02, inset_tb=0)
box(s, 4.95, 5.12, 2.05, 0.22, fill=BG, paras=P("파트장 170 → 셀 리더 120 + 실무 50", S(WS5, 9, INK)), inset=0.02, inset_tb=0)

# ════════════════════════════════════════════════════════════════════
# 15 운영 방식 비교 (현재 → 18개월 후)
# ════════════════════════════════════════════════════════════════════
s = body("18개월 뒤 바뀌는 것은 조직도보다 일하는 방식이다 — 결정·협업·피드백의 경로를 다시 깐다",
         "03  ·  OPERATING MODEL", bgc=SUR,
         src="주: 목표치는 2028.06 전사 재진단 기준 · 본부 간 안건 처리 기간은 2026년 상반기 안건 212건의 중앙값\n출처: 결 피플랩 조직 설계안 v1.2, 윤슬로지스 결재 시스템 기록",
         notes="[02 본문 · 결론 제목] 비교(현재 → 목표) 원형입니다. 카드가 아니라 헤어라인 행으로 비교하고, 목표 열 머리만 테라코타입니다. 결론이 걸린 행 하나의 목표 문장만 테라코타로 칠합니다. 행은 6개 이하로 유지합니다.")
CXL, CXN, CXT = ML, 3.05, 7.95
text(s, CXN, 2.08, 4.0, 0.22, P([("NOW", S(WS6, 8, MUT, spc=1.6)), ("    현재", S(WS5, 10, MUT))]), wrap=False)
text(s, CXT, 2.08, 4.4, 0.22, P([("IN 18 MONTHS", S(WS6, 8, ACC, spc=1.6)), ("    18개월 후", S(WS5, 10, INK))]), wrap=False)
line(s, ML, 2.42, CR, 2.42, INK, 1.0)
CMP = [("의사결정", "6단계 보고 · 본부 간 안건 처리 평균 19일", "4단계 보고 · 셀 안에서 결정, 본부 간 안건 7일 이내"),
       ("협업 경로", "본부 간 연결의 61%가 통합관제팀 경유", "3개 고객 여정 셀이 직접 연결 · 관제팀 경유 35% 이하"),
       ("리더 피드백", "연 1회 평가 면담 · 피드백 점수 47점", "격주 15분 1:1 · 피드백 점수 62점"),
       ("온보딩", "배치 후 자율 적응 · 1년 미만 이직률 31.0%", "90일 버디 · 셀 온보딩 · 1년 미만 이직률 18.0%"),
       ("변화 소통", "공지 메일 중심 · 변화 소통 점수 44점", "월 1회 타운홀 + 체인지 에이전트 62명 · 60점"),
       ("성과 지표", "팀별 처리량", "셀별 고객 여정 KPI + 분기 펄스 서베이")]
for i, (k_, n_, t_) in enumerate(CMP):
    y = 2.55 + i * 0.68
    text(s, CXL, y + 0.2, 2.0, 0.28, P(k_, S(WS5, 13, INK)))
    text(s, CXN, y + 0.21, 4.3, 0.26, P(n_, S(WS4, 11, MUT)))
    seg(s, (7.45, y + 0.34), (7.72, y + 0.34), MUT, 0.75, tail="triangle")
    check_icon(s, CXT, y + 0.24, INK)
    text(s, CXT + 0.28, y + 0.21, 4.2, 0.26, P(t_, S(WS5 if i == 1 else WS4, 11, ACC if i == 1 else INK)))
    if i < 5:
        line(s, ML, y + 0.68, CR, y + 0.68, RUL, 0.75)

# ════════════════════════════════════════════════════════════════════
# 16 변화 사이클 — 궤도 위 18개월 (쇼피스)
# ════════════════════════════════════════════════════════════════════
s = body("변화는 18개월 한 사이클로 돈다 — 가장 긴 6개월은 3개 셀의 시범 운영에 쓴다", "03  ·  CHANGE CYCLE",
         src="주: 호의 길이는 단계 기간에 비례(1개월 = 20°) · 각 단계 시작점에 노드\n출처: 결 피플랩 변화 관리 계획 v1.2",
         notes="[02 본문 · 결론 제목] 사이클 원형 — 시그니처 궤도 위에 단계를 놓습니다. 노드 각도 = −90° + 360° × 누적 개월/전체 개월이므로 기간이 바뀌면 노드·라벨·테라코타 호를 함께 옮깁니다. 강조(테라코타 호 + 솔리드 노드)는 한 단계만 둡니다.")
OX, OY, RC = 6.67, 4.45, 1.9
sector(s, OX, OY, RC, 50, 170, ACC, 0.08)
ring(s, OX, OY, RC - 0.42, RUL, 0.75)
ring(s, OX, OY, RC, INK, 1.0)
for m in range(18):
    a = -90 + 20 * m
    major = m in (0, 2, 4, 7, 13)
    seg(s, pol(OX, OY, RC - (0.1 if major else 0.06), a), pol(OX, OY, RC + (0.1 if major else 0.06), a), INK, 0.75)
arc(s, OX, OY, RC, 50, 170, ACC, 2.5)
for a, c_ in ((-70, INK), (-30, INK), (20, INK), (110, ACC), (215, INK)):
    p = pol(OX, OY, RC, a)
    arrowhead(s, p[0], p[1], -math.sin(math.radians(a)), math.cos(math.radians(a)), c_, 0.11)
STG = [("01", "진단", "2개월 · 2027.01–02", "서베이 · ONA · 인터뷰 48명", -90),
       ("02", "공감대", "2개월 · 2027.03–04", "리더 198명 워크숍 · 결과 공유", -50),
       ("03", "공동 설계", "3개월 · 2027.05–07", "셀 구성 · 계층 압축 · 직무 재정의", -10),
       ("04", "시범 운영", "6개월 · 2027.08–2028.01", "3개 셀 · 6개 팀 · 펄스 서베이 2회", 50),
       ("05", "정착", "5개월 · 2028.02–06", "전사 확산 · 평가 연동 · 재진단", 170)]
for k_, n_, m_, d_, a in STG:
    p = pol(OX, OY, RC, a)
    emph = k_ == "04"
    if emph:
        dot(s, p[0], p[1], 0.3)
    else:
        node(s, p[0], p[1], 0.24)
    if a == -90:
        lx, ly, al = p[0] - 1.37 - 2.6, p[1] - 0.14, "r"
        seg(s, (p[0] - 1.29, p[1]), (p[0] - 0.14, p[1]), MUT, 0.5)
    else:
        q = pol(OX, OY, RC + 0.42, a)
        al = "l" if math.cos(math.radians(a)) > 0.2 else "r"
        lx, ly = (q[0], q[1] - 0.25) if al == "l" else (q[0] - 2.6, q[1] - 0.25)
    text(s, lx, ly, 2.6, 0.78, [P([(k_ + "  ", S(WS6, 9, MUT)), (n_, S(WS5, 16, ACC if emph else INK, spc=-0.3))], a=al),
                                P(m_, S(WS5, 9, MUT), a=al, sb=2), P(d_, S(WS4, 9.5, INK), a=al, sb=1)])
text(s, OX - 1.2, OY - 0.82, 2.4, 1.2, P("18", S(WS3, 96, INK, spc=-3), a="c"), anchor="m", check=False)
text(s, OX - 1.2, OY + 0.38, 2.4, 0.26, P("개월 · 한 사이클", S(WS5, 12, INK), a="c"), wrap=False)
text(s, ML, 5.75, 3.0, 0.2, P("LOOP", T_LBL), wrap=False)
text(s, ML, 6.0, 3.0, 0.75, P("정착 단계의 전사 재진단(2028.06)이 다음 사이클의 01 진단이 된다. 몰입도 목표 58 → 66점.", S(WS4, 10.5, MUT), ls=1.45))

# ════════════════════════════════════════════════════════════════════
# 17 로드맵 — 다크 타임라인
# ════════════════════════════════════════════════════════════════════
s = body("킥오프에서 전사 재진단까지 18개월, 마일스톤 6개로 진척을 끊어 본다", "03  ·  ROADMAP", dark=True,
         src="주: 몰입도 목표는 분기 펄스 서베이(12문항 축약판) 기준 · 업계 평균 = 동종 물류 12개사\n출처: 결 피플랩 변화 관리 계획 v1.2",
         notes="[05 본문 · 다크] 다크 타임라인 원형입니다. 1개월 = 0.6in(x = 1.3 + 0.6×개월). 단계 막대는 알약형 헤어라인, 강조 단계 하나만 테라코타입니다. 마일스톤 라벨은 축 아래 두 단으로 엇갈려 놓고, 하단 목표 꺾은선은 도형이므로 값이 바뀌면 점 높이를 옮깁니다.")


def mx(m):
    return 1.3 + 0.6 * m


text(s, mx(0), 2.08, 1.0, 0.2, P("2027", S(WS6, 8, MUT, spc=1.6)), wrap=False)
text(s, mx(12), 2.08, 1.0, 0.2, P("2028", S(WS6, 8, MUT, spc=1.6)), wrap=False)
seg(s, (mx(12), 2.08), (mx(12), 3.55), MUT, 0.5, alpha=0.6)
PH_ = [("진단", 0, 2), ("공감대", 2, 4), ("공동 설계", 4, 7), ("시범 운영", 7, 13), ("정착", 13, 18)]
for n_, a_, b_ in PH_:
    emph = n_ == "시범 운영"
    bb = box(s, mx(a_) + 0.03, 2.4, mx(b_) - mx(a_) - 0.06, 0.44, line=ACC if emph else BG, lw=1.0 if emph else 0.75,
             shape="round", adj=[0.5], paras=P([(n_, S(WS5, 10, BG)), (f"  {b_ - a_}개월", S(WS4, 8.5, RUL))], a="c"), inset=0.04)
    if emph:
        set_fill(bb, ACC, alpha=0.22)
    else:
        line_alpha(bb, 0.55)
for m in (2, 4, 7, 13):
    seg(s, (mx(m), 2.9), (mx(m), 3.5), MUT, 0.5, dash="dash", alpha=0.7)
seg(s, (mx(0), 3.55), (mx(18), 3.55), BG, 1.0, alpha=0.85)
for m in range(18):
    seg(s, (mx(m), 3.5), (mx(m), 3.6), BG, 0.5, alpha=0.5)
    text(s, mx(m + 0.5) - 0.2, 3.63, 0.4, 0.16, P(str(m % 12 + 1), S(WS4, 7.5, MUT), a="c"), wrap=False)
MS = [(0, "2027.01", "킥오프 · 운영위원회 구성", 0), (2, "2027.02", "진단 보고", 1), (4, "2027.04", "리더 198명 워크숍 완료", 0),
      (7, "2027.07", "새 조직 설계 승인", 1), (10, "2027.10", "중간 펄스 서베이", 0), (13, "2028.01", "시범 평가 · 확산 결정", 1),
      (18, "2028.06", "전사 재진단", 0)]
for m, d_, t_, tier in MS:
    x = mx(m)
    ty = 4.0 if tier == 0 else 4.7
    seg(s, (x, 3.67), (x, ty - 0.04), BG, 0.5, alpha=0.4)
    if m == 0:
        dot(s, x, 3.55, 0.2, BG)
    else:
        node(s, x, 3.55, 0.2, INK, BG, 1.0)
    al = "r" if m == 18 else "l"
    lx = x - 1.9 + 0.05 if al == "r" else x - 0.05
    text(s, lx, ty, 1.9, 0.44, [P(d_, S(WS6, 8.5, MUT, spc=0.6), a=al), P(t_, S(WS4, 10.5, BG), a=al, sb=2)])


def vy2(v):
    return 6.5 - (v - 55) * 1.0 / 13


text(s, mx(0), 5.2, 3.0, 0.2, P("몰입도 목표 (점)", S(WS6, 8, MUT, spc=1.2)), wrap=False)
seg(s, (mx(0), vy2(66)), (mx(18), vy2(66)), MUT, 0.75, dash="dash")
text(s, mx(4), vy2(66) - 0.24, 2.6, 0.2, P("업계 평균 66", S(WS5, 8.5, MUT)), wrap=False)
TP = [(0, 58), (10, 61), (13, 63), (18, 66)]
poly(s, [(mx(m), vy2(v)) for m, v in TP], line=BG, lw=1.0, closed=False)
for m, v in TP:
    node(s, mx(m), vy2(v), 0.14, INK, BG, 1.0)
    text(s, mx(m) - 0.4 + (0.32 if m == 0 else (-0.3 if m == 18 else 0)), vy2(v) - 0.34, 0.8, 0.24,
         P(str(v), S(WS5, 12, BG), a="c"), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 18 실행 체계 — 궤도형 거버넌스
# ════════════════════════════════════════════════════════════════════
s = body("실행은 세 겹으로 돌린다 — 운영위원회가 결정하고, PMO가 조율하고, 에이전트 62명이 현장을 잇는다",
         "03  ·  GOVERNANCE",
         src="주: 체인지 에이전트 = 팀당 4~5명(6개 팀 5명, 8개 팀 4명), 전체 인원의 5.0%\n출처: 결 피플랩 변화 관리 계획 v1.2",
         notes="[02 본문 · 결론 제목] 추진 체계(궤도형) 원형입니다. 중심 PMO(테라코타 윤곽 + 8% 채움)를 안쪽 궤도의 셀 3개와 바깥 궤도의 팀 점 14개가 둘러쌉니다. 팀 점은 본부별로 묶고 묶음 사이를 비워 둡니다. 오른쪽 행은 기구·구성·주기·결정 권한 순서로 씁니다.")
GX, GY, RI, RO = 4.45, 4.3, 1.2, 1.95
ring(s, GX, GY, RO, INK, 0.75, alpha=0.5)
ring(s, GX, GY, RI, INK, 0.75, alpha=0.7)
GROUPS = [("운영 5팀", [255, 273, 291, 309, 327]), ("영업 4팀", [357, 15, 33, 51]), ("플랫폼 3팀", [81, 99, 117]),
          ("경영지원 2팀", [147, 165])]
for g_, angs in GROUPS:
    for a in angs:
        p = pol(GX, GY, RO, a)
        node(s, p[0], p[1], 0.15)
    am = sum(((a + 180) % 360 - 180) for a in angs) / len(angs) if g_.startswith("영업") else sum(angs) / len(angs)
    q = pol(GX, GY, RO + 0.3, am)
    al = "l" if math.cos(math.radians(am)) > 0.3 else ("r" if math.cos(math.radians(am)) < -0.3 else "c")
    w = 1.3
    lx = q[0] if al == "l" else (q[0] - w if al == "r" else q[0] - w / 2)
    text(s, lx, q[1] - 0.1, w, 0.2, P(g_, S(WS6, 8, MUT, spc=0.6), a=al), wrap=False)
curve(s, (2.98, 2.36), pol(GX, GY, 0.67, 250), bend=-0.22, color=INK, lw=1.0)
pm = disc(s, GX, GY, 0.65, ACC, 0.08)
ring(s, GX, GY, 0.65, ACC, 1.0)
text(s, GX - 0.65, GY - 0.3, 1.3, 0.6, [P("변화관리 PMO", S(WS5, 11, INK), a="c"), P("10명 · 주 1회", S(WS4, 8.5, MUT), a="c", sb=2)], anchor="m")
for a, t_ in ((-30, "셀 A  주문 → 출고"), (210, "셀 B  출고 → 배송"), (90, "셀 C  배송 → 정산")):
    p = pol(GX, GY, RI, a)
    box(s, p[0] - 0.66, p[1] - 0.15, 1.32, 0.3, fill=BG, line=INK, lw=1.0, shape="round", adj=[0.5],
        paras=P(t_, S(WS5, 8.5, INK), a="c"), inset=0.03, inset_tb=0)
box(s, ML, 2.05, 2.08, 0.62, line=INK, lw=1.0, shape="round", adj=[0.25], inset=0.06,
    paras=[P("운영위원회", S(WS5, 11, INK), a="c"), P("CEO · 본부장 4 · 월 1회", S(WS4, 8.5, MUT), a="c", sb=1)])
node(s, ML + 0.08, 6.48, 0.15)
text(s, ML + 0.25, 6.38, 3.5, 0.2, P("팀 1개 = 체인지 에이전트 4~5명", S(WS5, 8.5, MUT)), wrap=False)
seg(s, (7.05, 2.15), (7.05, 6.5), RUL, 0.75)
GOV = [("운영위원회", "CEO · 본부장 4명 · 월 1회", "조직 개편·예산·인사 원칙을 결정한다. 시범 평가(2028.01) 뒤 전사 확산을 승인한다."),
       ("변화관리 PMO", "결 피플랩 4명 · 인사팀 6명 · 주 1회", "과제 우선순위와 일정을 조율하고 분기 펄스 서베이를 운영한다. 셀 리더 120명의 코칭을 맡는다."),
       ("체인지 에이전트", "팀당 4~5명 · 총 62명 · 격주", "현장의 질문과 저항을 PMO로 올리고, 결정 사항을 팀의 언어로 옮긴다.")]
for i, (n_, m_, d_) in enumerate(GOV):
    y = 2.15 + i * 1.45
    if i:
        line(s, 7.35, y - 0.12, CR, y - 0.12, RUL, 0.75)
    text(s, 7.35, y, 5.0, 0.32, P(n_, S(WS5, 15, INK, spc=-0.2)))
    text(s, 7.35, y + 0.36, 5.0, 0.22, P(m_, S(WS5, 9, MUT)), wrap=False)
    text(s, 7.35, y + 0.62, 5.05, 0.65, P(d_, S(WS4, 10.5, INK), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 19 과제·KPI 표
# ════════════════════════════════════════════════════════════════════
s = body("6개 과제가 모두 2028년 6월 목표 지표에 묶여 있다 — 몰입도 66점, 자발적 이직률 9.0%", "03  ·  INITIATIVES & KPI",
         bgc=SUR,
         src="주: 절감액 = (퇴사 176명 − 목표 112명) × 1인 대체 비용 3,100만 원 = 연 19.8억 원, 투자 6.4억 원(18개월)\n출처: 결 피플랩 변화 관리 계획 v1.2, 윤슬로지스 인사 데이터",
         notes="[02 본문 · 결론 제목] 과제·지표 표 원형입니다. 네이티브 표이므로 셀 텍스트만 교체합니다. 기준·목표 열은 라이트 숫자 우측 정렬, 마지막 합계 행 위에 1pt 잉크 룰을 둡니다. 테라코타는 덱의 최종 목표 셀 하나에만 씁니다.")
COLW = [0.55, 2.6, 2.45, 1.35, 1.45, 1.7, 1.433]
ROWH = [0.4] + [0.52] * 6 + [0.62]
tb = Table(s, ML, 2.1, COLW, ROWH)
HDR = ["#", "과제", "목표 지표", "2026 기준", "2028.06 목표", "책임", "시작"]
for c, h_ in enumerate(HDR):
    tb.cell(0, c, P(h_, S(WS6, 8.5, MUT), a="r" if c in (3, 4) else "l"), anchor="b", mb=0.06, ml=0.4 if c == 5 else 0.06)
ROWS = [("T1", "고객 여정 셀 3개 신설", "부서 간 협업 점수", "41", "58", "운영위원회", "2027.05"),
        ("T2", "연결자 부하 분산", "상위 12% 연결 집중도", "46%", "30%", "PMO", "2027.05"),
        ("T3", "리더 1:1 루틴", "리더 피드백 점수", "47", "62", "인사팀", "2027.03"),
        ("T4", "90일 온보딩", "1년 미만 이직률", "31.0%", "18.0%", "인사팀", "2027.08"),
        ("T5", "변화 소통 채널", "변화 소통 점수", "44", "60", "PMO", "2027.03"),
        ("T6", "보고 계층 6 → 4단계", "관리자 수", "198명", "138명", "운영위원회", "2027.07")]
for r, row in enumerate(ROWS, start=1):
    sts = [S(WS5, 9.5, MUT), S(WS5, 12, INK), S(WS4, 10.5, INK), S(WS3, 16, MUT), S(WS3, 16, INK), S(WS4, 10.5, INK), S(WS5, 10, MUT)]
    for c, v in enumerate(row):
        tb.cell(r, c, P(v, sts[c], a="r" if c in (3, 4) else "l"), ml=0.4 if c == 5 else 0.06)
TOT = ["", "전사 목표", "몰입도 · 자발적 이직률", "58 · 14.2%", "66 · 9.0%", "운영위원회", "2028.06 재진단"]
tst = [S(WS5, 9.5, MUT), S(WS6, 12, INK), S(WS4, 10.5, INK), S(WS3, 15, MUT), S(WS4, 15, ACC), S(WS4, 10.5, INK), S(WS5, 10, MUT)]
for c, v in enumerate(TOT):
    tb.cell(7, c, P(v, tst[c], a="r" if c in (3, 4) else "l"), ml=0.4 if c == 5 else 0.06)
tb.hline(0, INK, 1.0, side="B")
for r in range(1, 6):
    tb.hline(r, RUL, 0.75, side="B")
tb.hline(6, INK, 1.0, side="B")
tb.finalize()
text(s, ML, 6.32, CW, 0.26, P([("투자 6.4억 원 → 연 19.8억 원 절감", S(WS5, 11, INK)), ("   이직률 9.0% 달성 시 퇴사자 연 112명, 지금보다 64명 적다 · 투자액의 3.1배", S(WS4, 10, MUT))]))

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 분산된 궤도 메시
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 다크 궤도] 마무리 원형 — 간지 레이아웃의 플레이스홀더를 지우고 씁니다. 표지의 '한 점으로 몰린 연결'과 대비해, 여기서는 노드끼리 직접 이어진 분산 메시로 결론을 보여 줍니다. 문의처와 제안 유효기간만 바꿉니다.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
OX, OY = 6.67, 8.3
RRc = [1.4, 2.2, 3.0, 3.8, 4.6, 5.4, 6.2, 7.0]
for i, r in enumerate(RRc):
    ring(s, OX, OY, r, BG, 0.75, alpha=0.42 - i * 0.04)
NP = []
ANG = {0: [250, 300], 1: [205, 245, 290, 330], 2: [195, 228, 262, 300, 340], 3: [190, 215, 245, 280, 315, 345],
       4: [188, 210, 238, 268, 300, 326, 350], 5: [186, 206, 232, 260, 292, 322, 348], 6: [186, 204, 226, 316, 336, 352],
       7: [190, 210, 228, 312, 330, 348]}
for k, angs in ANG.items():
    for a in angs:
        p = pol(OX, OY, RRc[k], a)
        if -0.1 < p[0] < 13.4 and p[1] < 7.4:
            NP.append(p)
for i, p in enumerate(NP):
    for q in NP[i + 1:]:
        if math.hypot(p[0] - q[0], p[1] - q[1]) < 1.15:
            seg(s, p, q, BG, 0.5, alpha=0.3)
for p in NP:
    node(s, p[0], p[1], 0.13, INK, BG, 0.75, alpha=0.8)
pt = pol(OX, OY, RRc[3], 270)
dot(s, pt[0], pt[1], 0.24)
text(s, ML, 0.95, 8.6, 1.7, P("연결을 한 곳에\n묻어 두지 않는 조직으로.", S(WS5, 46, BG, spc=-1.6), ls=1.08))
text(s, 9.4, 1.02, 3.03, 0.22, P("GYEOL PEOPLE LAB", S(WS6, 8.5, ACC, spc=2.2)), wrap=False)
text(s, 9.4, 1.32, 3.03, 0.85, [P("조직진단팀  ·  people@gyeol.example", S(WS4, 10, RUL), ls=1.4),
                                P("제안 유효기간  2027.01.31", S(WS4, 10, RUL), ls=1.4),
                                P("문서 번호  GPL-2026-118 · v1.2", S(WS4, 10, RUL), ls=1.4)])
text(s, ML, 6.55, 7.5, 0.26, P("같은 2,380건의 연결이 여러 갈래로 흐를 때, 한 팀이 멈춰도 조직은 멈추지 않는다.", S(WS4, 11, RUL)))

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "agenda", "causal-chain-summary", "section-divider-1", "hero-line-chart", "driver-bars-benchmark",
         "turnover-column-donut", "section-divider-2", "network-map", "big-number-slope", "bubble-matrix", "pull-quote",
         "section-divider-3", "layer-ladder", "as-is-to-be", "change-cycle", "roadmap-timeline-dark", "governance-orbit",
         "task-kpi-table", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 9, 10, 16, 17], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides), "| names:", len(NAMES))
print("\n".join(WARN) if WARN else "no overflow warnings")
