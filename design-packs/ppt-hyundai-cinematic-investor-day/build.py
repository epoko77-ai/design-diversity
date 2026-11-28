# -*- coding: utf-8 -*-
"""ppt-hyundai-cinematic-investor-day — v5 네이티브 템플릿 (reference_mode: exact_document)
원본: 자동차 그룹 2024 CEO Investor Day 71쪽 IR 덱(1170x827 페이지 이미지) 관찰값을 16:9로 미러링.
실명·로고·차량 사진·전용 서체는 넣지 않는다 → 가상 '다온모터(Daon Motor Company)', 톤 그라디언트 슬롯, Pretendard."""
import os, sys, json, math
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _norm
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE
from pptx.util import Pt

W, H = 13.333, 7.5
# ── 팔레트 (원본 tokens.json + 원본 픽셀 실측 틴트) ─────────────────────
BG, BG_DEEP, SURF = "101838", "0E1329", "14274A"
WHITE, SUBT, MUT, DIM = "FFFFFF", "D3D8E2", "A8B4C8", "6B7896"
CY, CY2, CY3 = "66FFFF", "00D3FD", "00B0F0"
BLU, BLU2, BLU3, BLU_D = "0060A8", "04599D", "0464AB", "0A3F7E"
TEAL, TEAL_L, TEAL_D = "189078", "2BC4A4", "0E5645"
GLOW, BRD, BRD2, CMP = "F5FBFF", "1E2A52", "2E3F6A", "3A4A6E"
PILL, PILL2, CELL, HDRP, CARD = "273877", "1D2C5F", "27467D", "282E46", "142243"   # p-18 / p-48 / p-52 / p-52 / p-64 실측
BAND1, BAND2, BAND3, AREA, GREYA = "0076B0", "0E8896", "12A38D", "008AE8", "7F8798"  # p-48·p-52 실측

THEME = {"name": "Daon Cinematic Investor Day",
         "colors": {"dk1": BG, "lt1": WHITE, "dk2": SURF, "lt2": MUT, "accent1": CY, "accent2": CY2,
                    "accent3": CY3, "accent4": BLU, "accent5": BLU2, "accent6": TEAL,
                    "hlink": CY3, "folHlink": MUT},
         "major": "Pretendard", "minor": "Pretendard"}

T_TITLE = S("bold", 30, WHITE, spc=-0.4)
T_SUB = S("bold", 13, SUBT)
T_SRC = S("reg", 7.5, MUT)

D = Deck(THEME)
D.prs.core_properties.title = "시네마틱 인베스터 데이 — 자동차 그룹 CEO Investor Day 미러 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_CHAP, L_BODY, L_SPLIT = ("01 표지 · 클로징 (Mode A)", "02 챕터 슬레이트 (Mode A)",
                                    "03 본문 · 헤더 마크 (Mode B)", "04 서브챕터 분할 패널 (Mode C)")
D.keep_layouts({0: L_COVER, 2: L_CHAP, 7: L_BODY, 8: L_SPLIT})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1800")
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BG)
for lo in D.layouts.values():
    bg(lo, BG)


def phs(o, *types):
    return [p for p in o.placeholders if p.placeholder_format.type in types]


def drop(shape):
    el = shape._element
    el.getparent().remove(el)


def put(ph, paras, w, h, label):
    paras = _norm(paras)
    fill_tf(ph.text_frame, paras)
    _check_fit(paras, w, h, label=label)


def place(ph, x, y, w, h):
    ph.left, ph.top, ph.width, ph.height = E(x), E(y), E(w), E(h)


# ── 시그니처 그래픽 ────────────────────────────────────────────────────
def grect(s, x, y, w, h, stops, angle=90, shape="rect", adj=None, kind="lin"):
    r = box(s, x, y, w, h, shape=shape, adj=adj)
    set_fill(r, grad=stops, angle=angle, kind=kind)
    return r


def pool(s, cx, cy, w, h, stops):
    """방사형 빛 웅덩이. path 그라디언트는 bbox 모서리에서 끝나므로 위치를 0.68배로 눌러 타원 경계 안에서 투명이 되게 한다."""
    o = box(s, cx - w / 2, cy - h / 2, w, h, shape="oval")
    st = [(p_ * 0.68,) + tuple(r[1:]) for r in stops for p_ in [r[0]]] + [(1, stops[-1][1], 0)]
    set_fill(o, grad=st, kind="circle")
    return o


def chev(s, ax, ay, t, stops, d=-1, k=1.45, glow=False, top=-0.02, bot=7.52):
    """셰브런 띠. d=-1 '<'(꼭짓점 왼쪽), d=+1 '>'(꼭짓점 오른쪽). glow=꼭짓점 초점 방사 그라디언트."""
    hu, hd = ay - top, bot - ay
    xu, xd = hu / k, hd / k
    if d < 0:
        pts = [(ax, ay), (ax + xu, top), (ax + xu + t, top), (ax + t, ay), (ax + xd + t, bot), (ax + xd, bot)]
    else:
        pts = [(ax, ay), (ax - xu, top), (ax - xu - t, top), (ax - t, ay), (ax - xd - t, bot), (ax - xd, bot)]
    sh = poly(s, pts, fill=BLU)
    if glow:
        set_fill(sh, grad=stops, kind="circle")
        f = hu / (hu + hd)
        ftr = sh._element.find(".//" + qn("a:fillToRect"))
        l, r = (0, 100000) if d < 0 else (100000, 0)
        ftr.set("l", str(l)); ftr.set("r", str(r))
        ftr.set("t", str(int(f * 100000))); ftr.set("b", str(int((1 - f) * 100000)))
    else:
        set_fill(sh, grad=stops, angle=0 if d < 0 else 180)
    return sh


GLOW_STOPS = [(0, GLOW, 1.0), (0.05, CY, 0.9), (0.28, CY3, 0.5), (0.65, BLU, 0.14), (1, BLU, 0.0)]


def chev_stack(s, ay, d, apexes):
    """apexes: [(ax, t, kind, peak)] 뒤→앞 순서. kind: dim | body | edge"""
    out = []
    for ax, t, kind, peak in apexes:
        if kind == "edge":
            out.append(chev(s, ax, ay, t, GLOW_STOPS, d=d, glow=True))
        elif kind == "body":
            out.append(chev(s, ax, ay, t, [(0, BLU, peak), (0.5, BLU2, peak * 0.35), (1, BG, 0)], d=d))
        else:
            out.append(chev(s, ax, ay, t, [(0, CY3, peak), (0.45, BLU, peak * 0.4), (1, BG, 0)], d=d))
    return out


def streak(s, cx, cy, w=1.0, peak=1.0):
    """원본 표지·챕터의 수평 렌즈 광선(흰 심지 + 사이안 번짐)."""
    out = [grect(s, cx - w, cy - 0.007, 2 * w, 0.014, [(0, CY3, 0), (0.5, CY, 0.6 * peak), (1, CY3, 0)], angle=0),
           pool(s, cx, cy, 0.9, 0.2, [(0, CY, 0.55 * peak), (1, CY3, 0)]),
           grect(s, cx - w * 0.38, cy - 0.011, w * 0.76, 0.022, [(0, GLOW, 0), (0.5, GLOW, peak), (1, GLOW, 0)], angle=0)]
    return out


def cap(s, x, y, w, txt, a="l"):
    """이미지 슬롯 캡션 라벨."""
    return text(s, x, y, w, 0.2, P([("IMAGE", S("semi", 7.5, MUT, spc=1.5)), ("   " + txt, S("reg", 7.5, MUT))], a=a),
                wrap=False, check=False)


def foot(s, txt, x=0.9, y=6.9, w=5.3, a="l"):
    return text(s, x, y, w, 0.24, P(txt, T_SRC, a=a), check=True)


# ── 레이아웃 ───────────────────────────────────────────────────────────
lo = D.layouts[L_COVER]
style_placeholder(phs(lo, PP_PLACEHOLDER.CENTER_TITLE)[0], 3.3, 1.3, 9.0, 3.05, 60, "bold", WHITE, spc=-1.2, ls=1.0,
                  anchor="b", prompt="연도\n행사명", align="r")
style_placeholder(phs(lo, PP_PLACEHOLDER.SUBTITLE)[0], 6.3, 6.12, 6.0, 0.34, 13, "semi", WHITE, ls=1.1,
                  prompt="회사 영문 정식 명칭", align="r")
lo = D.layouts[L_CHAP]
style_placeholder(phs(lo, PP_PLACEHOLDER.TITLE)[0], 1.15, 2.0, 9.2, 1.95, 54, "bold", CY, spc=-1.0, ls=1.04,
                  anchor="b", prompt="챕터 영문 제목 (단어 1개=흰색 대문자 / 여러 단어=사이안 2행)")
style_placeholder(phs(lo, PP_PLACEHOLDER.BODY)[0], 1.15, 4.1, 9.2, 0.45, 20, "bold", WHITE, ls=1.1,
                  prompt="한글 부제 (여러 단어 챕터에만)")
lo = D.layouts[L_BODY]
for p in phs(lo, PP_PLACEHOLDER.OBJECT):
    drop(p)
style_placeholder(phs(lo, PP_PLACEHOLDER.TITLE)[0], 0.9, 0.6, 10.5, 0.6, 30, "bold", WHITE, spc=-0.4, ls=1.0,
                  anchor="t", prompt="짧은 헤드라인 (예: 수소 수요 2050)")
style_placeholder(phs(lo, PP_PLACEHOLDER.BODY)[0], 0.9, 1.22, 11.5, 0.32, 13, "bold", SUBT, ls=1.1,
                  prompt="결론 한 문장 (수치 포함)")
lo = D.layouts[L_SPLIT]
style_placeholder(phs(lo, PP_PLACEHOLDER.TITLE)[0], 6.6, 3.82, 6.05, 0.85, 40, "bold", WHITE, spc=-0.8, ls=1.0,
                  anchor="t", prompt="서브챕터 한글 제목", align="r")
style_placeholder(phs(lo, PP_PLACEHOLDER.BODY)[0], 6.6, 3.4, 6.05, 0.34, 14, "semi", WHITE, ls=1.1,
                  prompt="상위 챕터 영문명", align="r")
place(phs(lo, PP_PLACEHOLDER.PICTURE)[0], 0, 0, 7.75, 7.5)

sc = D.scratch()
# 01 표지·클로징: 좌측 5단 '<' 셰브런 (p-01/p-71)
COVER_AY = 3.25
for sh in chev_stack(sc, COVER_AY, -1, [(3.55, 0.24, "dim", 0.26), (2.0, 1.0, "dim", 0.2), (-0.65, 0.75, "dim", 0.42),
                                        (0.56, 0.55, "body", 0.55), (0.47, 0.09, "edge", 1)]):
    D.move_to_layout(sh, L_COVER)
D.move_to_layout(pool(sc, 0.52, COVER_AY, 1.3, 0.9, [(0, CY, 0.4), (1, CY3, 0)]), L_COVER)
# 02 챕터: 우측 4단 '>' 셰브런 (p-02/p-58)
CHAP_AY = 3.85
for sh in chev_stack(sc, CHAP_AY, 1, [(11.55, 1.0, "dim", 0.22), (14.25, 0.9, "dim", 0.36),
                                       (12.95, 0.55, "body", 0.55), (13.04, 0.09, "edge", 1)]):
    D.move_to_layout(sh, L_CHAP)
D.move_to_layout(pool(sc, 13.0, CHAP_AY, 1.2, 0.9, [(0, CY, 0.4), (1, CY3, 0)]), L_CHAP)
# 03 본문: 좌상단 셰브런 팔 조각 + 헤더 라벨 + 하단 가운데 쪽 번호
D.move_to_layout(poly(sc, [(0, 0.95), (0.95, 0), (1.3, 0), (0, 1.3)], fill=BLU, alpha=0.3), L_BODY)
_c = poly(sc, [(0, 0.88), (0.88, 0), (0.95, 0), (0, 0.95)], fill=CY3)
set_fill(_c, grad=[(0, CY, 0.85), (1, BLU, 0.0)], kind="circle")
D.move_to_layout(_c, L_BODY)
D.move_to_layout(text(sc, 0.92, 0.27, 3.2, 0.22, P("2026 CEO Investor Day", S("reg", 9, CY3, spc=0.2)),
                      wrap=False, check=False), L_BODY)
D.move_to_layout(D.field_box(sc.shapes, 6.417, 7.1, 0.5, 0.2, S("reg", 8, DIM), align="c"), L_BODY)


# 04 서브챕터: 좌측 사진 톤 슬롯 + 사선 쐐기 + 반투명 띠 (p-17)
def split_wedge(s):
    band = poly(s, [(7.05, 0), (7.75, 0), (3.95, 7.5), (3.25, 7.5)], fill=BLU, alpha=0.3)
    wedge = poly(s, [(7.75, 0), (W + 0.01, 0), (W + 0.01, 7.5), (3.95, 7.5)], fill=BG)
    return [band, wedge]


for sh in [grect(sc, 0, 0, 7.75, 7.5, [(0, DIM, 1), (0.45, BRD2, 1), (1, SURF, 1)], angle=60),
           pool(sc, 2.4, 2.2, 5.5, 3.6, [(0, MUT, 0.35), (1, MUT, 0)])] + split_wedge(sc):
    D.move_to_layout(sh, L_SPLIT)
D.move_to_layout(cap(sc, 0.5, 6.95, 4.0, "공장 항공뷰 — 좌측 분할 패널"), L_SPLIT)
for sh in [chev(sc, 12.98, 6.72, 0.05, GLOW_STOPS, d=1, k=1.0, glow=True, top=6.22, bot=7.22),
           chev(sc, 12.75, 6.72, 0.16, [(0, BLU, 0.5), (1, BG, 0)], d=1, k=1.0, top=6.22, bot=7.22)] + \
        streak(sc, 12.05, 6.95, 0.7, 0.9):
    D.move_to_layout(sh, L_SPLIT)

NAMES = []


def mode_b(title, sub, notes, name, tw=10.5):
    s = D.slide(L_BODY, notes=f"[{L_BODY}] {notes}")
    put(phs(s, PP_PLACEHOLDER.TITLE)[0], P(title, T_TITLE, ls=1.0), tw, 0.6, f"title {name}")
    b = phs(s, PP_PLACEHOLDER.BODY)[0]
    if sub:
        put(b, P(sub, T_SUB, ls=1.1), 11.5, 0.32, f"sub {name}")
    else:
        drop(b)
    NAMES.append(name)
    return s


def pill(s, x, y, w, h, paras, fill0=PILL2, fill1=PILL2, a0=1.0, a1=0.85, inset=0.25, line=None):
    r = box(s, x, y, w, h, shape="round", adj=[0.5], line=line, lw=0.75, paras=paras, anchor="m", inset=inset)
    set_fill(r, grad=[(0, fill0, a0), (1, fill1, a1)], angle=0)
    return r


# ═══ 01 표지 (p-01) ═════════════════════════════════════════════════════
s = D.slide(L_COVER, notes=f"[{L_COVER}] 원본 p-01 미러. 좌측 5단 셰브런과 꼭짓점 발광은 레이아웃에 고정돼 있다. "
                          "제목은 연도(92pt)·행사명(60pt) 두 줄, 우하단 부제는 회사 영문 정식 명칭만 바꾼다. 헤더 마크·쪽 번호를 넣지 않는다.")
put(phs(s, PP_PLACEHOLDER.CENTER_TITLE)[0],
    [P("2026", S("bold", 92, WHITE, spc=-2.0), a="r", ls=1.0),
     P("CEO Investor Day", S("bold", 60, WHITE, spc=-1.2), a="r", ls=1.0, sb=16)], 9.0, 3.05, "cover title")
put(phs(s, PP_PLACEHOLDER.SUBTITLE)[0], P("Daon Motor Company", S("semi", 13, WHITE), a="r"), 6.0, 0.34, "cover sub")
streak(s, 10.75, 3.27, 1.15)
NAMES.append("cover-chevron-5stack")

# ═══ 02 아젠다 (p-03 문법: 필 스택 + 반투명 화살표 + 우측 사이안 메시지) ═══════
s = mode_b("2026 Agenda", None,
           "원본 p-03 미러(좌측 필 스택이 반투명 화살표를 타고 우측 사이안 메시지로 모인다). 필은 4개까지, 각 필은 번호(사이안)+장 이름. "
           "우측 이미지 슬롯 2개는 사진을 넣고 톤 도형을 지운다. 상단 무대 언더레이는 불투명도 30% 이하로 유지한다.", "agenda-pill-arrow")
pool(s, 10.1, 1.5, 6.6, 2.9, [(0, BRD2, 0.75), (0.6, BRD2, 0.3), (1, BRD2, 0)])          # 무대 LED 스크린 톤
pool(s, 10.1, 1.45, 4.2, 1.9, [(0, CY3, 0.18), (1, CY3, 0)])
grect(s, 4.6, 2.55, 8.733, 1.8, [(0, SURF, 0), (0.35, SURF, 0.5), (1, BG, 0)], angle=90)  # 무대 바닥
grect(s, 4.6, 0, 3.4, 4.35, [(0, BG, 1), (1, BG, 0)], angle=0)                         # 좌측 페이드
cap(s, 8.4, 2.48, 4.0, "행사 무대 언더레이 — 불투명도 30% 이하", a="r")
arr = box(s, 0.6, 2.95, 6.8, 3.55, shape="pent", adj=[0.42])
set_fill(arr, grad=[(0, BLU, 0.0), (0.72, BLU, 0.32), (1, CY3, 0.55)], angle=0)
for i, (n, t) in enumerate([("01", "2030 로드맵"), ("02", "커넥티드 차량"), ("03", "수소 사업"), ("04", "자본 배분")]):
    pill(s, 0.9, 3.15 + i * 0.76, 3.7, 0.6,
         P([(n, S("bold", 11, CY)), ("    " + t, S("bold", 15, WHITE))]), fill0=PILL, fill1=PILL2, a1=0.9)
text(s, 4.75, 3.95, 1.95, 1.0, P("4개 장 · 19쪽\n발표 50분 · 질의응답 30분\n2026년 11월 26일, 서울", S("bold", 9.5, WHITE),
                                  a="r", ls=1.35))
text(s, 7.6, 3.1, 4.83, 0.5, P("2030 판매 520만 대, 이익률 10% 이상", S("bold", 22, CY, spc=-0.4), a="r"))
for j, (lab, x) in enumerate([("전기차 신공장\n가동", 7.95), ("차량 OS\n전 차종 적용", 10.28)]):
    text(s, x, 3.68, 2.15, 0.5, P(lab, S("bold", 10.5, WHITE), a="c", ls=1.15))
    grect(s, x, 4.3, 2.15, 2.15, [(0, BRD2, 0.95), (1, SURF, 0.95)], angle=60, shape="round", adj=[0.06])
    pool(s, x + 1.075, 5.3, 1.8, 1.5, [(0, CY3, 0.22), (1, CY3, 0)])
    cap(s, x + 0.12, 6.18, 1.9, "")

# ═══ 03 챕터 · 단어 1개 (p-02) ═════════════════════════════════════════
s = D.slide(L_CHAP, notes=f"[{L_CHAP}] 원본 p-02 미러. 단어 1개 챕터는 흰색 대문자 60pt 한 줄이고 한글 부제를 쓰지 않는다. "
                         "우측 4단 셰브런은 레이아웃에 고정돼 있다. 제목 아래 렌즈 광선은 제목 첫 글자 쪽에 둔다.")
put(phs(s, PP_PLACEHOLDER.TITLE)[0], P("ROADMAP", S("bold", 60, WHITE, spc=-1.0), ls=1.0), 9.2, 1.95, "chap1")
drop(phs(s, PP_PLACEHOLDER.BODY)[0])
streak(s, 1.95, 4.32, 1.0)
NAMES.append("chapter-single-word")

# ═══ 04 실적 밴드 (p-04) ═══════════════════════════════════════════════
s = mode_b("2025 실적 리뷰", "2025년 매출 168.4조 원, 영업이익 14.2조 원 — 두 지표 모두 2년째 최고치를 다시 썼다",
           "원본 p-04 미러. 1행(흰색)=직전 연도 실적, 2행(사이안)=최근 분기 실적. 숫자 52pt + 단위 26pt를 한 런 묶음으로 바꾸고, "
           "라벨은 숫자 바로 아래. 우하단 차량 언더레이는 사진으로 교체해도 불투명도 30% 이하.", "kpi-band-2row")
grect(s, 6.2, 4.15, 7.133, 3.35, [(0, SURF, 0), (1, BRD2, 0.4)], angle=90)
pool(s, 10.4, 6.3, 5.6, 1.6, [(0, BLU, 0.3), (1, BLU, 0)])
grect(s, 6.2, 4.15, 2.6, 3.35, [(0, BG, 1), (1, BG, 0)], angle=0)
cap(s, 8.4, 6.92, 4.03, "차량 라인업 언더레이", a="r")
ROWS = [("'25년 연간 실적 — 매출·이익 모두 최고치", WHITE, [("168.4", "조"), ("14.2", "조"), ("8.4", "%")], 2.0),
        ("'26년 상반기 실적 — 반기 기준 최고 기록", CY, [("87.5", "조"), ("7.6", "조"), ("8.7", "%")], 4.05)]
for lab, col, vals, y in ROWS:
    text(s, 1.6, y, 9.0, 0.38, P(lab, S("bold", 16, col)))
    for i, (v, u) in enumerate(vals):
        x = 1.6 + i * 3.45
        text(s, x, y + 0.4, 3.3, 0.95, P([(v, S("bold", 52, col, spc=-1.0)), (u, S("bold", 26, col))], ls=1.0))
        text(s, x + 0.04, y + 1.36, 2.0, 0.28, P(["매출액", "영업이익", "영업이익률"][i], S("semi", 11, WHITE)))
foot(s, "주: 연결 기준(K-IFRS), 영업이익률 = 영업이익 ÷ 매출액. 출처: 다온모터 IR 자료(가상)", w=5.4)

# ═══ 05 KPI 히어로 (p-18) ══════════════════════════════════════════════
s = D.slide(L_BODY, notes=f"[{L_BODY}] 원본 p-18 미러. 제목 자리에는 지표 이름만(16pt), 그 아래 사이안 거대 숫자 88pt + 단위 34pt. "
                         "얇은 룰 아래 필 3개는 이 숫자를 만드는 동력이다. 하단 파노라마 슬롯은 차량·도로 사진으로 바꾸고 위쪽을 배경색으로 블렌드한다.")
tph = phs(s, PP_PLACEHOLDER.TITLE)[0]
place(tph, 1.25, 1.5, 6.5, 0.4)
put(tph, P("다온모터 2030년 판매 목표 (전 세계)", S("bold", 16, WHITE)), 6.5, 0.4, "kpi hero label")
drop(phs(s, PP_PLACEHOLDER.BODY)[0])
grect(s, 0, 4.3, W, 3.2, [(0, BG, 0), (0.4, SURF, 0.8), (1, BG_DEEP, 1)], angle=90)       # 파노라마 톤 슬롯
pool(s, 6.667, 5.55, 11.0, 1.5, [(0, BLU3, 0.42), (1, BLU3, 0)])
grect(s, 0.4, 5.53, 12.533, 0.012, [(0, CY3, 0), (0.5, CY3, 0.45), (1, CY3, 0)], angle=0)
cap(s, 7.4, 6.9, 5.03, "차량 파노라마 — 하단 45%, 상단 배경색 블렌드", a="r")
text(s, 1.18, 1.82, 6.4, 1.4, P([("520", S("bold", 88, CY, spc=-2.0)), (" 만 대", S("bold", 34, CY))], ls=1.0))
text(s, 7.4, 2.62, 4.5, 0.4, P([("DAON MOTOR", S("bold", 15, WHITE, spc=3)), ("        ARVEN", S("semi", 15, WHITE, spc=6))],
                                a="r"), wrap=False, check=False)
line(s, 1.25, 3.3, 11.9, 3.3, DIM, 0.75)
for i, t in enumerate(["완성차\n판매 확대", "구독·공유\n서비스 수익화", "에너지 사업\n상용화"]):
    x = 2.82 + i * 2.75
    o = box(s, x - 0.08, 3.67, 2.36, 1.56, shape="round", adj=[0.16]); set_fill(o, PILL, alpha=0.4)
    r = box(s, x, 3.75, 2.2, 1.4, shape="round", adj=[0.13], line=BLU3, lw=1.0,
            paras=P(t, S("bold", 15, WHITE), a="c", ls=1.2), anchor="m")
    set_fill(r, grad=[(0, PILL, 1), (1, PILL2, 1)], angle=90)
foot(s, "주: 도매 판매 기준, 2030년 목표(가상)", y=6.9, w=4.0)
NAMES.append("kpi-hero-pill-panorama")

# ═══ 06 컨셉 ∞ (p-07) ═════════════════════════════════════════════════
s = D.slide(L_BODY, notes=f"[{L_BODY}] 원본 p-07 미러 — 덱 전체에서 한 번만 쓰는 컨셉 아키텍처. 좌 lobe(블루)=첫째 축, 우 lobe(틸)=둘째 축, "
                         "교차점 발광=통합 역량. 틸 #189078은 이 장과 에너지 계열 표기에만 쓴다. lobe 라벨은 대문자 2줄 이내.")
tph = phs(s, PP_PLACEHOLDER.TITLE)[0]
place(tph, 0.9, 0.92, 11.533, 0.85)
put(tph, P("다온 2030 플랜", S("bold", 44, WHITE, spc=-1.0), a="c", ls=1.0), 11.533, 0.85, "inf title")
drop(phs(s, PP_PLACEHOLDER.BODY)[0])
ICX, ICY = 6.667, 4.6
for i in range(13):
    r = 1.6 + i * 0.5
    c = box(s, ICX - r, ICY - r, 2 * r, 2 * r, line=BRD2, lw=0.75, shape="oval")
    line_alpha(c, 0.55 - i * 0.03)
text(s, 4.67, 1.82, 4.0, 0.5, P("TWO ENGINES\nONE OPERATING MODEL", S("bold", 11, WHITE, spc=0.5), a="c", ls=1.15))


def lobe(s, side, a=4.3, sy=0.86, w0=0.42, eps=0.13, n=90, stops=None):
    if side > 0:
        ts = [-math.pi / 2 + eps + (math.pi - 2 * eps) * i / (n - 1) for i in range(n)]
    else:
        ts = [math.pi / 2 + eps + (math.pi - 2 * eps) * i / (n - 1) for i in range(n)]

    def pt(t):
        d = 1 + math.sin(t) ** 2
        return a * math.cos(t) / d, sy * a * math.sin(t) * math.cos(t) / d
    A_, B_ = [], []
    for t in ts:
        x, y = pt(t)
        x1, y1 = pt(t + 1e-4); x0, y0 = pt(t - 1e-4)
        dx, dy = x1 - x0, y1 - y0
        nn = math.hypot(dx, dy)
        nx, ny = -dy / nn, dx / nn
        w = w0 * (0.42 + 0.58 * abs(math.cos(t)))
        A_.append((x + w * nx, y + w * ny)); B_.append((x - w * nx, y - w * ny))
    mid = n // 2
    cxl = side * a * 0.6
    outer, inner = (A_, B_) if math.hypot(A_[mid][0] - cxl, A_[mid][1]) > math.hypot(B_[mid][0] - cxl, B_[mid][1]) else (B_, A_)
    pts = [(ICX + x, ICY + y) for x, y in outer + inner[::-1]]
    sh = poly(s, pts, fill=BLU)
    set_fill(sh, grad=stops, angle=0)
    return sh


lobe(s, -1, stops=[(0, BLU_D, 1), (0.55, BLU, 1), (1, CY3, 1)])
lobe(s, 1, stops=[(0, TEAL_L, 1), (0.5, TEAL, 1), (1, TEAL_D, 1)])
pool(s, ICX, ICY, 1.0, 1.0, [(0, GLOW, 1), (0.22, CY, 0.85), (1, CY3, 0)])
text(s, ICX - 2.67 - 1.25, ICY - 0.27, 2.5, 0.55, P("CONNECTED\nVEHICLES", S("bold", 13, WHITE, spc=0.5), a="c", ls=1.1))
text(s, ICX + 2.67 - 1.25, ICY - 0.27, 2.5, 0.55, P("HYDROGEN\n& GRID", S("bold", 13, WHITE, spc=0.5), a="c", ls=1.1))
NAMES.append("concept-infinity")

# ═══ 07 챕터 · 여러 단어 (p-08) ════════════════════════════════════════
s = D.slide(L_CHAP, notes=f"[{L_CHAP}] 원본 p-08 미러. 여러 단어 챕터는 사이안 Title Case 54pt 2행 + 흰색 한글 부제 20pt. "
                         "렌즈 광선은 부제 아래 왼쪽. 본문 텍스트·차트·쪽 번호를 넣지 않는다.")
put(phs(s, PP_PLACEHOLDER.TITLE)[0], P("Connected\nVehicle Platform", S("bold", 54, CY, spc=-1.0), ls=1.04), 9.2, 1.95, "chap2")
put(phs(s, PP_PLACEHOLDER.BODY)[0], P("차량 소프트웨어를 수익원으로 바꾸는 3단계", S("bold", 20, WHITE)), 9.2, 0.45, "chap2 sub")
streak(s, 1.95, 4.88, 1.0)
NAMES.append("chapter-multi-word")

# ═══ 08 내러티브 4단 계단 (p-09) ═══════════════════════════════════════
s = mode_b("하이브리드 라인업 전략", "하이브리드를 전동화 전환기의 이익 버팀목으로 삼아 차종과 시장을 넓힌다",
           "원본 p-09 미러. 왼쪽 산업 클로즈업 컷아웃 + 오른쪽 필 정확히 4개를 왼쪽으로 0.75in씩 물리며 내려 쌓는다. "
           "필 제목은 핵심 명사만 사이안, 서술어는 흰색. 아이콘은 1.5pt 선 아이콘만 쓴다.", "narrative-4-stagger")
pool(s, 2.9, 4.5, 5.6, 4.8, [(0, BLU3, 0.45), (0.55, SURF, 0.3), (1, BG, 0)])
grect(s, 1.15, 2.55, 3.55, 3.6, [(0, BRD2, 0.8), (0.55, SURF, 0.45), (1, SURF, 0.05)], angle=45, shape="round", adj=[0.08])
pool(s, 2.55, 3.7, 2.6, 2.0, [(0, CY3, 0.2), (1, CY3, 0)])
cap(s, 1.35, 5.85, 3.2, "산업 클로즈업 컷아웃 (투명도 50~70%)")


def icon(s, kind, cx, cy):
    if kind == 0:
        box(s, cx - 0.16, cy - 0.16, 0.32, 0.32, line=CY, lw=1.5, shape="oval")
        box(s, cx - 0.05, cy - 0.05, 0.1, 0.1, fill=CY, shape="oval")
    elif kind == 1:
        for i, h in enumerate([0.12, 0.2, 0.28]):
            box(s, cx - 0.16 + i * 0.12, cy + 0.13 - h, 0.08, h, line=CY, lw=1.25)
        line(s, cx - 0.21, cy + 0.15, cx + 0.21, cy + 0.15, CY, 1.25)
    elif kind == 2:
        box(s, cx - 0.21, cy - 0.12, 0.25, 0.25, line=CY, lw=1.5, shape="oval")
        box(s, cx - 0.04, cy - 0.12, 0.25, 0.25, line=CY, lw=1.5, shape="oval")
    else:
        box(s, cx - 0.17, cy - 0.17, 0.34, 0.34, line=CY, lw=1.5, shape="diamond")
        box(s, cx - 0.06, cy - 0.06, 0.12, 0.12, fill=CY, shape="diamond")


NAR = [("2.5T 시스템", " 2027년 투입", "직병렬 구조로 현행 대비 연비 18% 향상"),
       ("시스템 원가", " 14% 절감", "모터·배터리를 직접 만들어 대당 원가를 낮춘다"),
       ("적용 차종", " 16종으로", "현행 9종에서 대형 SUV·픽업까지 넓힌다"),
       ("주행 감성", " 업그레이드", "전용 주행 모드와 상위 트림 사양을 기본으로")]
for i, (k, v, d) in enumerate(NAR):
    x, yc = 6.35 - i * 0.75, 2.5 + i * 1.1
    r = box(s, x, yc - 0.43, 12.55 - x, 0.86, shape="round", adj=[0.5], line=BRD2, lw=0.75)
    set_fill(r, grad=[(0, SURF, 1), (0.6, SURF, 0.85), (1, SURF, 0.3)], angle=0)
    box(s, x + 0.12, yc - 0.31, 0.62, 0.62, fill=BG, line=CY3, lw=1.25, shape="oval")
    icon(s, i, x + 0.43, yc)
    text(s, x + 0.95, yc - 0.36, 5.0, 0.4, P([(k, S("bold", 17, CY, spc=-0.3)), (v, S("bold", 17, WHITE, spc=-0.3))]))
    text(s, x + 0.97, yc + 0.06, 5.2, 0.28, P(d, S("semi", 10, SUBT)))
foot(s, "주: 연비 개선율은 현행 1.6T HEV 대비, 사내 시험 기준. 출처: 다온모터 파워트레인 계획(가상)", w=5.8)

# ═══ 09 도넛 3단 계단 (p-16) ═══════════════════════════════════════════
s = mode_b("전기차 판매 로드맵", "2030년 EV 182만 대, 판매 비중 35%로 글로벌 전동화 3위권에 든다",
           "원본 p-16 미러. 세 시점 도넛을 등각 계단 위에 오름차순으로 올린다. 도넛은 네이티브 차트 — 데이터 편집 후 가운데 합계 텍스트도 함께 고친다. "
           "세그먼트는 사이안 단색 계열 명도 단계만 쓴다(무지개 금지).", "donut-trio-stairs")
REG = ["한국", "북미", "유럽", "기타"]
REGC = [CY, CY2, CY3, MUT]
DON = [("2026", [12, 15, 10, 6], "10%", 1.65, 5.85), ("2028", [22, 34, 27, 15], "21%", 2.0, 5.25),
       ("2030", [34, 66, 51, 31], "35%", 2.4, 4.65)]
for i, (yr, vals, sh_, d, yt) in enumerate(DON):
    x0, x1 = 1.0 + i * 3.6, 4.6 + i * 3.6
    poly(s, [(x0, yt), (x1, yt), (x1 + 0.35, yt - 0.22), (x0 + 0.35, yt - 0.22)], fill=BRD2, alpha=0.85)
    grect(s, x0, yt, x1 - x0, 6.55 - yt, [(0, SURF, 1), (1, BG, 0.2)], angle=90)
    ln_ = line(s, x0, yt, x1, yt, CY, 1.25); line_alpha(ln_, 0.8)
    cx, cy = (x0 + x1) / 2 + 0.17, yt - 0.11 - d / 2
    cd = CategoryChartData(); cd.categories = REG; cd.add_series("EV 판매(만 대)", vals, number_format="0")
    ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(cx - d / 2), E(cy - d / 2), E(d), E(d), cd).chart
    chart_base(ch, 9, WHITE, plot_layout=(0.0, 0.0, 1.0, 1.0))
    ser = ch.plots[0].series[0]
    for j, c in enumerate(REGC):
        fill_of(ser.points[j].format, c, line=BG, lw=1.5)
    dl = ser.data_labels
    dl.show_value = True; dl.number_format = "0"; dl.number_format_is_linked = False
    dl.font.size = Pt(10); dl.font.bold = True; dl.font.color.rgb = rgb(BG)
    hs = ch._chartSpace.find(".//" + qn("c:holeSize"))
    if hs is not None:
        hs.set("val", "52")
    chart_fonts(ch)
    tot = sum(vals)
    text(s, cx - 0.8, cy - 0.3, 1.6, 0.6,
         P([(str(tot), S("bold", 20 + 4 * i, WHITE, spc=-0.5)), (" 만 대", S("bold", 10, WHITE))], a="c", ls=1.0), anchor="m")
    text(s, cx - d / 2 - 0.1, cy - d / 2 - 0.52, 3.0, 0.45,
         P([(yr, S("bold", 22, WHITE, spc=-0.5)), ("   EV 비중 " + sh_, S("bold", 11, CY))]), wrap=False, check=False)
for j, (r, c) in enumerate(zip(REG, REGC)):
    box(s, 9.55 + j * 0.72, 6.73, 0.11, 0.11, fill=c)
    text(s, 9.71 + j * 0.72, 6.67, 0.55, 0.22, P(r, S("semi", 8.5, WHITE)), wrap=False, check=False)
foot(s, "주: 소매 판매 기준, 단위 만 대. EV 비중 = EV ÷ 전체 판매(430·470·520만 대). 출처: 다온모터 중장기 계획(가상)",
     y=6.68, w=8.3)

# ═══ 10 SDV 허브 (p-35) ════════════════════════════════════════════════
s = mode_b("SDV 전환 구조", "주행 데이터가 차량 업데이트와 서비스 매출로 돌아오는 고리를 2028년까지 닫는다",
           "원본 p-35 미러. 가운데 사이안 외곽선 프레임 안에 OTA → 앱·서비스 → 차량 OS → 차량 → 전자 아키텍처 층을 세로로 쌓고, "
           "좌우 이중 셰브런 화살표 아래에 바깥 사업 2개를 둔다. 차량 슬롯은 정면 컷아웃 사진으로 바꾼다.", "sdv-hub-spoke")
fr = box(s, 3.75, 2.3, 5.85, 3.95, line=CY, lw=1.25, shape="round", adj=[0.07]); set_fill(fr, SURF, alpha=0.3)
o = box(s, 6.0, 1.98, 1.35, 0.6, shape="round", adj=[0.5], paras=P("OTA", S("bold", 15, WHITE), a="c"), anchor="m")
set_fill(o, grad=[(0, CY3, 1), (1, BLU, 1)], angle=90)
text(s, 3.95, 2.02, 1.9, 0.24, P("업데이트  «", S("bold", 9, WHITE), a="r"), wrap=False, check=False)
text(s, 7.5, 2.02, 1.9, 0.24, P("»  데이터 학습", S("bold", 9, WHITE)), wrap=False, check=False)
text(s, 3.95, 2.72, 5.45, 0.4, P("주행 데이터 → 학습 → 업데이트 순환", S("bold", 15, CY), a="c"))
for j, (t, c) in enumerate([("앱 · 서비스", BLU), ("차량 OS", BLU2)]):
    box(s, 4.95, 3.24 + j * 0.46, 3.45, 0.36, fill=c, shape="round", adj=[0.5], paras=P(t, S("bold", 11, WHITE), a="c"))
v = grect(s, 5.35, 4.22, 2.65, 1.3, [(0, BRD2, 0.95), (1, SURF, 0.2)], kind="circle", shape="round", adj=[0.2])
cap(s, 5.35, 5.28, 2.65, "차량 정면 컷아웃", a="c")
hw = box(s, 4.95, 5.6, 3.45, 0.42, paras=P("전자 아키텍처", S("bold", 11, WHITE), a="c"), anchor="m")
set_fill(hw, grad=[(0, BLU, 1), (1, SURF, 1)], angle=90)
line(s, 4.95, 5.6, 8.4, 5.6, CY, 1.0)
text(s, 8.35, 5.12, 1.15, 0.22, P("수집  »", S("bold", 9, WHITE), a="r"), wrap=False, check=False)
for side, xs, lab, sub in [(-1, (1.55, 1.95), "구독형\n차량 서비스", "(기능 구독 · 원격 진단)"),
                           (1, (10.85, 11.25), "자율주행\n운송 사업", "(로보택시 · 무인 물류)")]:
    for k, x in enumerate(xs):
        c = box(s, x, 3.15, 0.55, 0.85, shape="chevron", adj=[0.55], rot=180 if side < 0 else 0)
        set_fill(c, grad=[(0, BLU, 0.6 + 0.35 * k), (1, CY3, 0.6 + 0.35 * k)], angle=0)
    cx = 2.05 if side < 0 else 11.35
    text(s, cx - 1.25, 4.18, 2.5, 0.75, P(lab, S("bold", 16, CY), a="c", ls=1.15))
    text(s, cx - 1.25, 4.95, 2.5, 0.3, P(sub, S("semi", 9.5, WHITE), a="c"))
foot(s, "주: OTA = 무선 소프트웨어 업데이트. 2028년 신차 전 차종 SDV 플랫폼 적용 목표(가상)", w=6.0)

# ═══ 11 카드 3+4 (p-64) ════════════════════════════════════════════════
s = D.slide(L_BODY, notes=f"[{L_BODY}] 원본 p-64 미러. 사이안 영문 제목 2행 가운데 정렬, 카드는 위 3장·아래 4장 비대칭. "
                         "번호 01~07은 #00B0F0 SOLID(외곽선 금지), 카드마다 다른 색 금지. 본문은 2줄 이내로 쓴다.")
tph = phs(s, PP_PLACEHOLDER.TITLE)[0]
place(tph, 1.5, 0.92, 10.333, 1.05)
put(tph, P("SEVEN EDGES\nIN THE INDIAN MARKET", S("bold", 28, CY, spc=-0.3), a="c", ls=1.02), 10.333, 1.05, "cards title")
drop(phs(s, PP_PLACEHOLDER.BODY)[0])
CARDS = ["현지 3개 공장\n연 110만 대 생산 체제", "소형 SUV 판매 1위\n4년 연속 유지", "판매·정비 거점\n1,580곳 전국망",
         "부품 현지 조달률\n92%로 원가 방어", "EV 전용 플랫폼\n2027년 현지 투입", "현지 R&D 인력\n2,400명 확보",
         "금융·구독을 결합한\n판매 모델 운영"]
for i, t in enumerate(CARDS):
    if i < 3:
        x, y = 2.94 + i * 2.58, 2.2
    else:
        x, y = 1.65 + (i - 3) * 2.58, 4.5
    c = box(s, x, y, 2.3, 2.05, shape="round", adj=[0.09], line=BRD2, lw=0.75)
    set_fill(c, grad=[(0, SURF, 0.95), (1, CARD, 0.55)], angle=90)
    text(s, x, y + 0.2, 2.3, 0.65, P(f"{i + 1:02d}", S("med", 38, CY3, spc=-0.5), a="c", ls=1.0))
    text(s, x + 0.12, y + 1.0, 2.06, 0.8, P(t, S("bold", 11, WHITE), a="c", ls=1.3))
foot(s, "주: 2025년 말 기준, 다온모터 인도 법인(가상)", y=6.88, w=4.0)
NAMES.append("cards-3plus4-enumerator")

# ═══ 12 서브챕터 분할 (p-17) ═══════════════════════════════════════════
s = D.slide(L_SPLIT, notes=f"[{L_SPLIT}] 원본 p-17 미러(Mode C). 왼쪽 그림 개체 틀에 공장·설비 항공 사진을 넣으면 사선 쐐기가 사진을 자른다 — "
                          "쐐기·띠 도형을 맨 앞(제목 바로 뒤)에 유지한다. 오른쪽은 상위 챕터 영문명 14pt + 한글 제목 40pt, 오른쪽 정렬.")
put(phs(s, PP_PLACEHOLDER.BODY)[0], P("Hydrogen Business", S("semi", 14, WHITE), a="r"), 6.05, 0.34, "split sub")
put(phs(s, PP_PLACEHOLDER.TITLE)[0], P("수소 사업 2030", S("bold", 40, WHITE, spc=-0.8), a="r", ls=1.0), 6.05, 0.85, "split title")
pic = phs(s, PP_PLACEHOLDER.PICTURE)[0]._element
_tree = pic.getparent(); _tree.remove(pic); _tree.insert(2, pic)
for sh in reversed(split_wedge(s)):
    el = sh._element; el.getparent().remove(el); pic.addnext(el)
NAMES.append("subchapter-split-panel")

# ═══ 13 라인+면적 + 단계 셰브런 탭 (p-48) ══════════════════════════════
s = mode_b("수소 수요 2050", "규제와 탈탄소 투자가 맞물려 수소 수요는 2050년 405백만 톤까지 커진다",
           "원본 p-48 미러. 위쪽 셰브런 탭(도입기→확산기→대중화, 블루→틸 그라디언트)이 x축 구간과 정확히 맞는다. 면적(공급)·라인(수요)은 같은 플롯 영역의 "
           "네이티브 차트 2개를 겹친 것 — 값축 최대 450을 두 차트에 같게 둔다. 값 라벨은 텍스트 상자이므로 데이터 변경 시 함께 옮긴다.", "line-area-stage-band")
grect(s, 0, 5.2, 6.4, 2.3, [(0, SURF, 0), (1, BRD2, 0.45)], angle=90)
grect(s, 3.6, 5.2, 2.8, 2.3, [(0, BG, 0), (1, BG, 1)], angle=0)
cap(s, 0.9, 6.95, 3.5, "수소 저장 설비 언더레이")
arr = box(s, 0.65, 2.75, 3.95, 2.6, shape="pent", adj=[0.4])
set_fill(arr, grad=[(0, BLU, 0.0), (0.7, BLU, 0.3), (1, CY3, 0.5)], angle=0)
for i, t in enumerate(["탈탄소 규제", "전력망 전환", "산업 수요"]):
    pill(s, 0.9, 3.05 + i * 0.7, 2.45, 0.55, P(t, S("bold", 14, WHITE)))
text(s, 3.45, 3.72, 0.95, 0.7, P("수요\n확대", S("bold", 15, WHITE), a="c", ls=1.1))
CX0, CY0, CW, CH = 4.75, 2.55, 7.65, 3.75
PL = (0.04, 0.14, 0.92, 0.74)
X, Y, PW, PH = CX0 + PL[0] * CW, CY0 + PL[1] * CH, PL[2] * CW, PL[3] * CH
VMAX = 450.0
vy = lambda v: Y + PH * (1 - v / VMAX)
xi = lambda i: X + i * PW / 3


def midcat(ch):
    for va in ch._chartSpace.iter(qn("c:valAx")):
        cb = va.find(qn("c:crossBetween"))
        if cb is None:
            cb = etree.Element(qn("c:crossBetween"))
            anchor = va.find(qn("c:crosses"))
            if anchor is None:
                anchor = va.find(qn("c:crossesAt"))
            if anchor is not None:
                anchor.addnext(cb)
            else:
                va.find(qn("c:crossAx")).addnext(cb)
        cb.set("val", "midCat")


TAB = [("도입기", BLU, BAND1, "pent"), ("확산기", BAND1, BAND2, "chevron"), ("대중화", BAND2, BAND3, "chevron")]
tip = 0.4 * 0.46
for i, (t, c0, c1, shp) in enumerate(TAB):
    r = box(s, X + i * PW / 3, 1.95, PW / 3 + tip - 0.03, 0.46, shape=shp, adj=[0.4],
            paras=P(t, S("bold", 13, WHITE), a="c"), anchor="m")
    set_fill(r, grad=[(0, c0, 1), (1, c1, 1)], angle=0)
for i in (1, 2):
    line(s, xi(i), 2.45, xi(i), Y + PH, CMP, 0.75, dash="dash")
cd = CategoryChartData(); cd.categories = ["2026", "2030", "2040", "2050"]
cd.add_series("기타 수소 공급", [76, 80, 45, 14]); cd.add_series("청정 수소 공급", [12, 30, 170, 352])
ch = s.shapes.add_chart(XL_CHART_TYPE.AREA_STACKED, E(CX0), E(CY0), E(CW), E(CH), cd).chart
chart_base(ch, 10, WHITE, face="bold", plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VMAX; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, WHITE, 10, line=BRD2, face="bold"); ch.category_axis.tick_labels.font.bold = True
fill_of(ch.plots[0].series[0].format, GREYA)
sp = ch.plots[0].series[1]._element.get_or_add_spPr()
for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
    for el in sp.findall(qn(tag)):
        sp.remove(el)
from kit import _gradfill  # noqa
sp.insert(0, _gradfill([(0, BLU, 1), (0.6, AREA, 1), (1, CY3, 1)], angle=0))
midcat(ch); chart_fonts(ch)
cd2 = CategoryChartData(); cd2.categories = ["2026", "2030", "2040", "2050"]
cd2.add_series("수소 수요", [100, 125, 240, 405])
ch2 = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX0), E(CY0), E(CW), E(CH), cd2).chart
chart_base(ch2, 10, WHITE, plot_layout=PL)
axis_style(ch2.value_axis, visible=False); ch2.value_axis.maximum_scale = VMAX; ch2.value_axis.minimum_scale = 0
axis_style(ch2.category_axis, visible=False)
sr = ch2.plots[0].series[0]
sr.smooth = True
sr.format.line.color.rgb = rgb(CY3); sr.format.line.width = Pt(2.5)
etree.SubElement(sr.format.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")
sr.marker.style = XL_MARKER_STYLE.NONE
pm = sr.points[0].marker
pm.style = XL_MARKER_STYLE.CIRCLE; pm.size = 8
pm.format.fill.solid(); pm.format.fill.fore_color.rgb = rgb(CY3); pm.format.line.fill.background()
midcat(ch2); chart_fonts(ch2)
text(s, X, 2.55, 2.4, 0.22, P("수요 · 공급 (백만 톤)", S("bold", 8.5, WHITE)), wrap=False, check=False)
for j, (t, c) in enumerate([("청정 수소 공급", AREA), ("기타 수소 공급", GREYA)]):
    box(s, X, 2.86 + j * 0.2, 0.11, 0.11, fill=c)
    text(s, X + 0.16, 2.8 + j * 0.2, 1.4, 0.22, P(t, S("semi", 8.5, WHITE)), wrap=False, check=False)
LB = S("bold", 10, CY)
text(s, xi(0) - 0.05, vy(100) + 0.12, 1.2, 0.24, P("100백만 톤", S("bold", 10, WHITE)), wrap=False, check=False)
text(s, xi(1) - 0.6, vy(125) - 0.36, 1.2, 0.24, P("125백만 톤", LB, a="c"), wrap=False, check=False)
text(s, xi(2) - 0.6, vy(240) - 0.36, 1.2, 0.24, P("240백만 톤", LB, a="c"), wrap=False, check=False)
text(s, xi(3) - 1.3, vy(405) - 0.42, 1.2, 0.24, P("405백만 톤", LB, a="r"), wrap=False, check=False)
text(s, (xi(1) + xi(2)) / 2 - 0.9, vy(205) - 0.55, 1.8, 0.24, P("수요 곡선", LB, a="c"), wrap=False, check=False)
LW = S("bold", 9, WHITE)
text(s, xi(1) - 0.68, vy(80) + 0.04, 1.36, 0.42, P("청정 수소\n30백만 톤 (27%)", LW, a="c", ls=1.1))
text(s, xi(2) - 0.75, (vy(45) + vy(215)) / 2 - 0.21, 1.5, 0.42, P("청정 수소\n170백만 톤 (79%)", LW, a="c", ls=1.1))
text(s, xi(3) - 1.6, (vy(14) + vy(366)) / 2 - 0.21, 1.5, 0.42, P("청정 수소\n352백만 톤 (96%)", LW, a="c", ls=1.1))
text(s, X, 6.45, PW + 0.1, 0.22, P("Source: 다온 에너지연구소, 수소 수요·공급 전망 2026 (가상)", T_SRC, a="r"), wrap=False, check=False)

# ═══ 14 밸류체인 표 (p-52) ═════════════════════════════════════════════
s = mode_b("수소 사업 포트폴리오", "계열사 6곳이 수소의 생산·운송·공급·수요처 네 단계를 나눠 맡는다",
           "원본 p-52 미러. 네이티브 표 — 머리 띠(단계 4개)는 블루→틸 그라디언트, 본문 칸은 #27467D 채움 + 배경색 3pt 간격. "
           "세로 괘선을 긋지 않는다. ⋮ 칸은 확장 예정 영역, 빈 칸은 채우지 않는다.", "value-chain-table")
CW5 = [2.25, 2.25, 2.25, 2.39, 2.39]
X0 = 0.9
GRP = [("Upstream", 0, 1, "DAON MOTOR  ·  DAON CHEM"), ("Midstream", 1, 3, "DAON LOGIS  ·  DAON RAIL"),
       ("Downstream", 3, 5, "DAON MOTOR  ·  DAON STEEL")]
for g, a_, b_, aff in GRP:
    gx, gw = X0 + sum(CW5[:a_]) + 0.04, sum(CW5[a_:b_]) - 0.08
    box(s, gx, 1.95, gw, 0.27, fill=HDRP, shape="round", adj=[0.5], paras=P(g, S("bold", 9, WHITE), a="c"), anchor="m")
    text(s, gx, 2.33, gw, 0.26, P(aff, S("bold", 8.5, SUBT, spc=1.0), a="c"), wrap=False, check=False)
COLS = [[("수전해 그린수소", "PEM · AEM"), ("부생수소 정제", None), ("바이오가스 개질", None), ("암모니아 분해", None), "⋮"],
        [("튜브 트레일러", "기체 · 200bar"), ("액화수소 탱크로리", None), ("암모니아 운반선", None), "⋮", None],
        [("고정식 스테이션", "승용 · 상용"), ("이동식 충전 트럭", None), ("액화수소 스테이션", "대형 트럭"), "⋮", None],
        [("연료전지 모듈", "발전 · 선박"), ("수소 발전기", None), ("중장비", "굴착기 · 지게차"), ("그린 스틸", None), ("수소 버너", None)],
        [("수소 상용차", "트럭 · 버스"), ("수소 승용차", None), ("트램 · 철도", None), ("선박 · 항만", None), "⋮"]]
tb = Table(s, X0, 2.75, CW5, [0.38] + [0.6] * 5)
HDR = [("생산", BLU, BAND1), ("운송", BAND1, "0A82A4"), ("공급", "0A82A4", BAND2), ("수요처", BAND2, BAND3)]
tb.tbl.cell(0, 3).merge(tb.tbl.cell(0, 4))
for c, (t, _, _) in enumerate(HDR):
    tb.cell(0, c, P(t, S("bold", 12, WHITE), a="c"))
    tb.fill(0, c, BLU)
tb.fill(0, 4, BLU)
for c, col in enumerate(COLS):
    for r, v in enumerate(col):
        rr = r + 1
        if v is None:
            continue
        if v == "⋮":
            tb.cell(rr, c, P("⋮", S("bold", 14, WHITE), a="c"))
            continue
        k, sub = v
        paras = [P(k, S("bold", 11, WHITE), a="c", ls=1.05)]
        if sub:
            paras.append(P(sub, S("semi", 8, MUT), a="c", ls=1.05))
        tb.cell(rr, c, paras)
        tb.fill(rr, c, CELL)
for r in range(6):
    for c in range(5):
        for sd in "LRTB":
            tb.border(r, c, sd, BG, 3.0)
tb.finalize()
for c, (t, c0, c1) in enumerate(HDR):
    tcPr = tb.tbl.cell(0, c)._tc.get_or_add_tcPr()
    sf = tcPr.find(qn("a:solidFill"))
    sf.addprevious(_gradfill([(0, c0, 1), (1, c1, 1)], angle=0)); tcPr.remove(sf)
foot(s, "주: 계열사명·사업 범위는 예시(가상). ⋮ = 확장 예정 영역. 출처: 다온그룹 수소 사업 로드맵(가상)", y=6.55, w=7.0)

# ═══ 15 챕터 · FINANCIAL (p-58) ════════════════════════════════════════
s = D.slide(L_CHAP, notes=f"[{L_CHAP}] 원본 p-58 미러 — 단어 1개 챕터 변주. 흰색 대문자 60pt 한 줄, 한글 부제 없음, 렌즈 광선은 제목 아래 왼쪽.")
put(phs(s, PP_PLACEHOLDER.TITLE)[0], P("CAPITAL", S("bold", 60, WHITE, spc=-1.0), ls=1.0), 9.2, 1.95, "chap3")
drop(phs(s, PP_PLACEHOLDER.BODY)[0])
streak(s, 1.95, 4.32, 1.0)
NAMES.append("chapter-financial")

# ═══ 16 투자 계획 누적 막대 (p-60) ═════════════════════════════════════
s = mode_b("10년 투자 프레임", "2030 로드맵에 10년간 116.8조 원을 배정한다 — 직전 계획보다 10% 많다",
           "원본 p-60 미러. 위 KPI 상자 3개(항목·사이안 금액·증감), 아래 왼쪽은 직전/신규 계획 비교 누적 막대(직전=회색 단계, 신규=사이안 3톤), "
           "오른쪽은 연도별 실적 누적 막대. 합계·증감 텍스트는 차트 데이터와 함께 고친다.", "stacked-bar-invest")
KP = [("R&D", "52.0조", "(+6.5조)", "SDV·배터리·수소 핵심 기술 확보"),
      ("CAPEX", "50.2조", "(+4.1조)", "전기차 신공장·기존 라인 개조"),
      ("지분 투자", "14.6조", "(+0.2조)", "서비스·에너지 기업 지분 확보")]
for i, (k, v, dlt, dsc) in enumerate(KP):
    x = 0.9 + i * 3.89
    b = box(s, x, 1.9, 3.75, 0.88, line=BRD2, lw=0.75, shape="round", adj=[0.08]); set_fill(b, SURF, alpha=0.55)
    text(s, x + 0.18, 1.98, 1.3, 0.32, P(k, S("bold", 13, WHITE)))
    text(s, x + 1.3, 1.95, 2.27, 0.38, P([(v, S("bold", 18, CY)), ("  " + dlt, S("semi", 9, WHITE))], a="r"))
    text(s, x + 0.18, 2.42, 3.4, 0.26, P(dsc, S("semi", 9, SUBT)))
SER = [("지분 투자", BLU, WHITE), ("CAPEX", CY2, BG), ("R&D", CY, BG)]
for (px_, pw_, head) in [(0.9, 5.6, "직전 vs 신규 10년 계획"), (6.64, 5.79, "연도별 집행액 '20–'25")]:
    pnl = box(s, px_, 2.95, pw_, 3.85, shape="round", adj=[0.04]); set_fill(pnl, SURF, alpha=0.45)
    text(s, px_ + 0.2, 3.05, 3.6, 0.3, P(head, S("bold", 11, WHITE)))
    text(s, px_ + pw_ - 1.6, 3.08, 1.4, 0.25, P("단위: 조 원", S("reg", 8, MUT), a="r"))
    for j, (t, c, _) in enumerate(SER[::-1]):
        box(s, px_ + 0.2 + j * 0.95, 3.46, 0.11, 0.11, fill=c)
        text(s, px_ + 0.36 + j * 0.95, 3.4, 0.8, 0.22, P(t, S("semi", 8.5, WHITE)), wrap=False, check=False)
# 왼쪽: 직전 vs 신규
L_PL = (0.1, 0.12, 0.8, 0.76)
lx, ly, lw_, lh = 1.0, 3.62, 5.4, 3.1
cd = CategoryChartData(); cd.categories = ["'25 계획", "'26 계획"]
PRIOR = {"지분 투자": 14.4, "CAPEX": 46.1, "R&D": 45.5}; NEW = {"지분 투자": 14.6, "CAPEX": 50.2, "R&D": 52.0}
for t, _, _ in SER:
    cd.add_series(t, [PRIOR[t], NEW[t]], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(lx), E(ly), E(lw_), E(lh), cd).chart
chart_base(ch, 9, WHITE, plot_layout=L_PL)
VM1 = 135.0
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VM1; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, WHITE, 9.5, line=BRD2); ch.category_axis.tick_labels.font.bold = True
pl = ch.plots[0]; pl.gap_width = 110; pl.overlap = 100
GREYS = {"지분 투자": "4F5E80", "CAPEX": "8792AA", "R&D": MUT}
for k, (t, c, lc) in enumerate(SER):
    ser = pl.series[k]
    fill_of(ser.format, c, line=BG, lw=0.75)
    fill_of(ser.points[0].format, GREYS[t], line=BG, lw=0.75)
    dl = ser.data_labels; dl.show_value = True; dl.number_format = "0.0"; dl.number_format_is_linked = False
    dl.font.size = Pt(9); dl.font.bold = True; dl.font.color.rgb = rgb(WHITE if t == "지분 투자" else BG)
chart_fonts(ch)
cc, bw, vyl, _ = bar_geom(lx, ly, lw_, lh, L_PL, 2, 110, VM1)
T0, T1 = sum(PRIOR.values()), sum(NEW.values())
text(s, cc(0) - 0.6, vyl(T0) - 0.34, 1.2, 0.28, P(f"{T0:.1f}", S("bold", 13, WHITE), a="c"))
text(s, cc(1) - 0.6, vyl(T1) - 0.34, 1.2, 0.28, P(f"{T1:.1f}", S("bold", 13, CY), a="c"))
mx = (cc(0) + cc(1)) / 2
box(s, mx - 0.38, vyl(124) - 0.38, 0.76, 0.76, fill=CY, shape="oval", paras=P("+10%", S("bold", 11, BG), a="c"), inset=0.0, inset_tb=0.0)
text(s, mx - 0.55, vyl(124) + 0.46, 1.1, 0.95, P("+10.8\nR&D +6.5\nCAPEX +4.1\n지분 +0.2", S("semi", 8.5, WHITE), a="c", ls=1.2))
# 오른쪽: 연도별 실적
R_PL = (0.05, 0.12, 0.9, 0.76)
rx, ry, rw, rh = 6.74, 3.62, 5.59, 3.1
YRS = ["'20", "'21", "'22", "'23", "'24", "'25"]
ACT = {"지분 투자": [0.6, 1.2, 1.5, 2.1, 1.9, 1.6], "CAPEX": [2.6, 3.0, 3.6, 4.2, 4.8, 5.6], "R&D": [3.1, 3.4, 3.7, 3.9, 4.3, 4.8]}
cd = CategoryChartData(); cd.categories = YRS
for t, _, _ in SER:
    cd.add_series(t, ACT[t], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(rx), E(ry), E(rw), E(rh), cd).chart
chart_base(ch, 9, WHITE, plot_layout=R_PL)
VM2 = 14.5
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = VM2; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, WHITE, 9.5, line=BRD2)
pl = ch.plots[0]; pl.gap_width = 70; pl.overlap = 100
for k, (t, c, lc) in enumerate(SER):
    ser = pl.series[k]
    fill_of(ser.format, c, line=BG, lw=0.75)
    if t != "지분 투자":
        dl = ser.data_labels; dl.show_value = True; dl.number_format = "0.0"; dl.number_format_is_linked = False
        dl.font.size = Pt(8.5); dl.font.bold = True; dl.font.color.rgb = rgb(BG)
chart_fonts(ch)
cc, bw, vyr, _ = bar_geom(rx, ry, rw, rh, R_PL, 6, 70, VM2)
for i in range(6):
    tot = round(sum(ACT[t][i] for t in ACT), 1)
    text(s, cc(i) - 0.4, vyr(tot) - 0.3, 0.8, 0.26, P(f"{tot:.1f}", S("bold", 10, WHITE), a="c"))
foot(s, "주: 지분 투자는 M&A 포함. 출처: 다온모터 이사회 승인 투자계획(가상)", y=6.9, w=5.3)

# ═══ 17 재무 목표 3열 시계열 (p-65) ════════════════════════════════════
s = mode_b("수익성 경로 2026–2030", "전동화 전환기에도 영업이익률을 2030년 10% 이상으로 끌어올린다",
           "원본 p-65 미러. 연도 3열, 열마다 영업이익률(사이안) → 파워트레인 배지 → 직선 화살표(시계열은 직선, 곡선 금지) → 근거 불릿 2개. "
           "EV·FCEV 배지만 틸, 나머지는 블루 계열.", "period-3col-badges")
BADGE = {"ICE": CMP, "HEV": BLU, "EREV": BLU2, "EV": TEAL, "FCEV": TEAL_D}
PER = [("2026", "8~9", [("ICE", 0.1), ("HEV", 0.32), ("EV", 0.82)],
        ["하이브리드 비중 25%로 제품 구성 개선", "원가 혁신으로 대당 수익 방어"]),
       ("2028", "9~10", [("HEV", 0.14), ("EREV", 0.45), ("EV", 0.8)],
        ["EREV 신규 투입으로 북미 수익성 개선", "SW·서비스 매출 연 2.4조 원"]),
       ("2030", "10", [("EREV", 0.2), ("EV", 0.6), ("FCEV", 0.86)],
        ["EV 182만 대, 플랫폼 공용화로 EV 수익성을 ICE 수준으로", "수소 부문 첫 흑자"])]
for i, (yr, opm, bds, bl) in enumerate(PER):
    x, w = 0.9 + i * 3.92, 3.69
    pn = box(s, x, 1.95, w, 4.8, shape="round", adj=[0.03]); set_fill(pn, grad=[(0, SURF, 0.6), (1, SURF, 0.15)], angle=90)
    text(s, x + 0.25, 2.08, 2.0, 0.5, P(yr, S("med", 24, CY3, spc=-0.3)))
    text(s, x + 0.25, 2.88, 1.1, 0.26, P("영업이익률", S("semi", 9, WHITE)), wrap=False, check=False)
    text(s, x + 1.15, 2.66, 2.3, 0.55, P([(opm, S("bold", 26, CY, spc=-0.5)), ("%" + ("+" if yr == "2030" else ""), S("bold", 15, CY))]))
    x1, y1, x2, y2 = x + 0.3, 4.55, x + w - 0.3, 4.05
    line(s, x1, y1, x2, y2, WHITE, 1.25, tail="triangle")
    for nm, t in bds:
        bx, byy = x1 + (x2 - x1) * t, y1 + (y2 - y1) * t
        box(s, bx - 0.23, byy - 0.68, 0.46, 0.46, fill=BADGE[nm], shape="oval", paras=P(nm, S("bold", 7.5 if len(nm) > 3 else 8.5, WHITE), a="c"),
            inset=0.0, anchor="m")
    if i == 0:
        text(s, x1, 4.62, 1.2, 0.24, P("수익성 추세", S("bold", 9, WHITE)), wrap=False, check=False)
    text(s, x + 0.25, 5.05, w - 0.5, 1.4, [P(b, S("semi", 9.5, SUBT), bullet="•", indent=0.14, ls=1.35, sa=3) for b in bl])
foot(s, "영업이익률: 연결 기준. 출처: 다온모터 중장기 재무 계획(가상)", x=6.73, y=6.9, w=5.7, a="r")

# ═══ 18 3원형 배지 (p-59) ═════════════════════════════════════════════
s = mode_b("Capital Allocation", "벌어들인 현금을 투자·이익·환원 세 갈래로 나누는 원칙을 2030년까지 지킨다",
           "원본 p-59 미러. 겹친 원 3개(같은 색 — 원마다 다른 색 금지), 사이안 영문 키워드 + 흰색 한글 2줄. "
           "아래 원근 그리드 바닥은 원본의 무대 바닥 장치 — 그대로 두고 원 안 글자만 바꾼다.", "three-circle-badge")
pool(s, 6.667, 6.45, 10.0, 1.8, [(0, BLU, 0.5), (1, BLU, 0)])
VPX, VPY, HZ = 6.667, 5.0, 5.75
for k in range(-9, 10):
    bx = VPX + k * 1.35
    t0 = (HZ - VPY) / (7.5 - VPY)
    l_ = line(s, VPX + (bx - VPX) * t0, HZ, bx, 7.5, CY3, 0.5); line_alpha(l_, 0.3)
for yy in [5.82, 5.93, 6.08, 6.3, 6.6, 7.0]:
    l_ = line(s, 0.4, yy, W - 0.4, yy, CY3, 0.5); line_alpha(l_, 0.28)
CIR = [("Build", "10년 116.8조\n투자 집행", 4.07), ("Earn", "영업이익률\n10% 이상", 6.667), ("Reward", "배당·자사주\n환원 확대", 9.26)]
for en, ko, cx in CIR:
    d, cy = 2.75, 3.95
    o = box(s, cx - d / 2 - 0.09, cy - d / 2 - 0.09, d + 0.18, d + 0.18, line=CY, lw=1.0, shape="oval"); line_alpha(o, 0.35)
    c = box(s, cx - d / 2, cy - d / 2, d, d, line=CY, lw=2.0, shape="oval")
    set_fill(c, grad=[(0, BLU3, 1), (1, BLU2, 1)], kind="circle")
    text(s, cx - 1.2, cy - 0.72, 2.4, 0.55, P(en, S("bold", 26, CY, spc=-0.4), a="c", ls=1.0))
    text(s, cx - 1.2, cy - 0.06, 2.4, 0.72, P(ko, S("bold", 14, WHITE), a="c", ls=1.2))

# ═══ 19 클로징 (p-71) ══════════════════════════════════════════════════
s = D.slide(L_COVER, notes=f"[{L_COVER}] 원본 p-71 미러 — 표지와 같은 좌측 5단 셰브런으로 북엔드를 만든다. "
                          "작은 행사명 18pt 위, THANK YOU 64pt 아래, 둘 다 흰색 오른쪽 정렬. 헤더 마크·쪽 번호 없음.")
tph = phs(s, PP_PLACEHOLDER.CENTER_TITLE)[0]
place(tph, 3.3, 3.55, 9.0, 1.05)
put(tph, P("THANK YOU", S("bold", 64, WHITE, spc=-1.0), a="r", ls=1.0), 9.0, 1.05, "closing")
sph = phs(s, PP_PLACEHOLDER.SUBTITLE)[0]
place(sph, 6.3, 3.05, 6.0, 0.42)
put(sph, P("2026 CEO Investor Day", S("semi", 18, WHITE), a="r"), 6.0, 0.42, "closing sub")
NAMES.append("closing-thank-you")

out = os.path.join(HERE, "template.pptx")
D.save(out)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 5, 6, 9, 13, 14], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides", len(NAMES))
