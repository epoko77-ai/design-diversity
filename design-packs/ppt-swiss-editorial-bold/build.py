# -*- coding: utf-8 -*-
"""ppt-swiss-editorial-bold — renewal v5 네이티브 템플릿 (21장).
장르: 디자인 컨퍼런스 기조 발표 / 디자인 리서치 발표 (국제주의 타이포그래피).
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import XyChartData
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 잉크 계열 명도 단계) ─────────────────────
PAPER, INK = "F2F0EB", "111111"
VER, BLU = "FF4A1C", "0047FF"          # 스팟 2색 — 슬라이드당 1색만
G1, G2, G3, G4, G5 = "494947", "767573", "A3A29F", "C5C3BF", "DCDAD5"   # 잉크→페이퍼 혼합 단계
BLU_L = "5582F8"   # 블루 명도 단계 — 잉크 배경 위 작은 글자용(대비 확보)

THEME = {
    "name": "Swiss Editorial Bold",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": G1, "lt2": G5, "accent1": VER, "accent2": BLU,
               "accent3": INK, "accent4": G2, "accent5": G3, "accent6": G4,
               "hlink": BLU, "folHlink": G2},
    "major": "Pretendard Black", "minor": "Pretendard",
}

# ── 폰트 키 ──────────────────────────────────────────────────────────
# Archivo Black(라틴·숫자) + Pretendard(한글). 원본 Inter → Pretendard 대체.
DISP = "archivo-900"                                   # Archivo Black + Pretendard Black
FACE["head"] = (FACE[DISP][0], False, FACE[DISP][2], "xbold")   # Archivo Black + Pretendard ExtraBold
HEAD = "head"
CAPS = "archivo-600"                                   # 대문자 캡션 (+Pretendard SemiBold)
CAPM = "archivo-500"
NUM = "archivo-500"

# ── 그리드: 12열, 좌우 0.7in, 거터 0.2in ──────────────────────────────
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S(HEAD, 30, INK, spc=-0.6)
T_BODY = S("reg", 12, INK)
T_BODYM = S("reg", 10.5, G1)
T_SRC = S("reg", 7.5, G2)
T_SRCB = S("semi", 7.5, G1)


def cap(size=8, c=G2, f=CAPS, spc=1.0):
    return S(f, size, c, spc=spc)


SECTIONS = ["진단", "체계", "검증·확산"]

D = Deck(THEME)
D.prs.core_properties.title = "스위스 에디토리얼 볼드 — 디자인 컨퍼런스 기조 발표 템플릿"
D.prs.core_properties.author = "design-diversity"


def theme_fonts(prs, major, minor):
    """테마 폰트의 latin·ea를 따로 지정 (kit은 같은 서체로만 지정)."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, (lat, ea) in (("majorFont", major), ("minorFont", minor)):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") == "Hang":
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


theme_fonts(D.prs, ("Archivo Black", "Pretendard Black"), ("Pretendard", "Pretendard"))

D.keep_layouts({0: "01 표지 · 페이퍼", 1: "02 본문 · 그리드", 2: "03 간지 · 잉크",
                5: "04 빈 화면 · 페이퍼", 6: "05 임팩트 · 잉크"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def strip_ph(lo, keep=()):
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in keep:
            ph._element.getparent().remove(ph._element)


def invert_clrmap(lo):
    """잉크 레이아웃: 기본 텍스트 색이 페이퍼가 되도록 색 매핑을 반전."""
    sl = lo._element
    old = sl.find(qn("p:clrMapOvr"))
    if old is not None:
        sl.remove(old)
    ov = etree.SubElement(sl, qn("p:clrMapOvr"))
    m = etree.SubElement(ov, qn("a:overrideClrMapping"))
    for k, v in (("bg1", "dk1"), ("tx1", "lt1"), ("bg2", "dk2"), ("tx2", "lt2"), ("accent1", "accent1"),
                 ("accent2", "accent2"), ("accent3", "accent3"), ("accent4", "accent4"), ("accent5", "accent5"),
                 ("accent6", "accent6"), ("hlink", "hlink"), ("folHlink", "folHlink")):
        m.set(k, v)


bg(D.prs.slide_master, PAPER)

lo_cover = D.layouts["01 표지 · 페이퍼"]
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.0, span(7), 4.35, 92, DISP, INK, spc=-2.5, ls=0.92, prompt="표지 제목\n3줄 이내")
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 5.45, span(6), 0.66, 14, "med", G1, ls=1.32, prompt="부제 — 주제·발표자·기간")

lo_body = D.layouts["02 본문 · 그리드"]
strip_ph(lo_body, keep=(PP_PLACEHOLDER.TITLE,))
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.TITLE)[0], ML, 1.1, span(9), 1.1, 30, HEAD, INK,
                  spc=-0.6, ls=1.02, prompt="결론 문장 또는 짧은 헤드라인 (최대 2줄)")

lo_div = D.layouts["03 간지 · 잉크"]
bg(lo_div, INK)
invert_clrmap(lo_div)
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.TITLE)[0], cx(8), 2.05, span(4), 1.2, 64, DISP, PAPER,
                  spc=-1.5, ls=1.0, prompt="장 제목")
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.BODY)[0], cx(8), 3.4, span(4), 1.15, 13, "reg", G4,
                  ls=1.45, prompt="이 장의 결론 1~2문장")

lo_blank = D.layouts["04 빈 화면 · 페이퍼"]
strip_ph(lo_blank)
lo_ink = D.layouts["05 임팩트 · 잉크"]
strip_ph(lo_ink)
bg(lo_ink, INK)
invert_clrmap(lo_ink)

# ── 레이아웃 크롬 (스크래치 슬라이드에서 만들어 이동) ─────────────────────
sc = D.scratch()
EVENT = "TYPE/GRID SEOUL 2027"
RUN = "읽히는 도시 — 가람 도시철도 사인 시스템 리디자인"


def running_head(lname, dark=False, x0=ML, show_title=True):
    c_main, c_sub, c_rule = (PAPER, G3, G1) if dark else (INK, G1, INK)
    D.move_to_layout(text(sc, x0, 0.41, 3.0, 0.2, P([(EVENT, cap(8, c_main, "archivo-700", 1.2))]),
                          wrap=False, check=False), lname)
    if show_title:
        D.move_to_layout(text(sc, cx(3), 0.41, 4.0, 0.2, P(RUN, S("med", 8, c_sub)), wrap=False, check=False), lname)
    D.move_to_layout(line(sc, x0, 0.66, CR, 0.66, c_rule, 1.0), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, 0.4, 0.6, 0.2, S(DISP, 9, c_main)), lname)


running_head("02 본문 · 그리드")
running_head("04 빈 화면 · 페이퍼")
running_head("05 임팩트 · 잉크", dark=True)
running_head("03 간지 · 잉크", dark=True, x0=cx(8), show_title=False)
for lname in ("02 본문 · 그리드", "04 빈 화면 · 페이퍼"):
    D.move_to_layout(text(sc, CR - 3.0, 6.95, 3.0, 0.18, P("ATELIER JIKGAK", cap(7, G3, CAPS, 1.2), a="r"),
                          wrap=False, check=False), lname)
# 표지 크롬
D.move_to_layout(text(sc, ML, 0.41, 3.0, 0.2, P(EVENT, cap(8, INK, "archivo-700", 1.2)), wrap=False, check=False), "01 표지 · 페이퍼")
D.move_to_layout(text(sc, cx(3), 0.41, 4.5, 0.2, P("제9회 서울 타이포그래피·그리드 컨퍼런스", S("med", 8, G1)),
                      wrap=False, check=False), "01 표지 · 페이퍼")
D.move_to_layout(text(sc, CR - 2.0, 0.41, 2.0, 0.2, P("KEYNOTE 01", cap(8, INK, "archivo-700", 1.2), a="r"),
                      wrap=False, check=False), "01 표지 · 페이퍼")
D.move_to_layout(line(sc, ML, 0.66, CR, 0.66, INK, 1.0), "01 표지 · 페이퍼")


# ── 공용 요소 ─────────────────────────────────────────────────────────
def tracker(s, active, sp, dim=G3, on_c=INK):
    x = cx(7)
    for i, name in enumerate(SECTIONS):
        on = i == active
        runs = [(f"0{i+1}  ", S(DISP, 8, sp if on else dim)),
                (name, S("semi", 8, on_c) if on else S("med", 8, dim))]
        w = text_fit_w([P(runs)])
        text(s, x, 0.41, w + 0.1, 0.2, P(runs), wrap=False, check=False)
        x += w + 0.32


def kicker(s, num, label, sp, x=ML, y=0.88, dark=False, lab_c=None):
    lab_c = lab_c or (G3 if dark else G2)
    text(s, x, y, 6.5, 0.2, P([(num, S(DISP, 9, sp)), ("   " + label, cap(8, lab_c))]),
         wrap=False, check=False)


def foot(s, src, x=ML, w=None, y=6.86, h=0.42, dark=False):
    w = w or span(9)
    c1, c2 = (G3, G4) if dark else (G1, G2)
    paras = []
    for ln in src.split("\n"):
        if ln.startswith("주:") or ln.startswith("출처:"):
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", S("semi", 7.5, c1)), (v, S("reg", 7.5, c2))], ls=1.2))
        else:
            paras.append(P(ln, S("reg", 7.5, c2), ls=1.2))
    text(s, x, y, w, h, paras)


def body(title, num, label, sec, sp, src=None, notes=None):
    s = D.slide("02 본문 · 그리드", notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.02))
    _check_fit(P(title, T_TITLE, ls=1.02), span(9), 1.1, label="title")
    tracker(s, sec, sp)
    kicker(s, num, label, sp)
    if src:
        foot(s, src)
    return s


def sign_arrow(slide, x, y, size, color, rot=0, t=0.2):
    """사인 화살표(직각 촉, 정사각 상자 안). 네이티브 자유형 도형 — 크기·색 편집 가능."""
    d = t * 2 ** 0.5
    pts = [(0, .5 - t / 2), (1 - d - t / 2, .5 - t / 2), (.5 - d, 0), (.5, 0), (1, .5), (.5, 1),
           (.5 - d, 1), (1 - d - t / 2, .5 + t / 2), (0, .5 + t / 2)]
    k = 914400
    v = [(int((x + px * size) * k), int((y + py * size) * k)) for px, py in pts]
    ff = slide.shapes.build_freeform(v[0][0], v[0][1], scale=1.0)
    ff.add_line_segments(v[1:], close=True)
    shp = ff.convert_to_shape()
    _strip_style(shp)
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    shp.line.fill.background()
    if rot:
        shp.rotation = rot
    shp.name = "sign-arrow"
    return shp


def rule_rows(s, x, y, w, rows, gap=0.16, rule=INK, first_w=1.0):
    """룰 리스트: [(head_paras, body_paras_or_None)] — 위 1pt 룰, 아래 내용."""
    yy = y
    for i, (hp, bp, hh, bh) in enumerate(rows):
        line(s, x, yy, x + w, yy, rule, first_w if i == 0 else 0.75)
        text(s, x, yy + 0.1, w, hh, hp, check=False)
        if bp is not None:
            text(s, x, yy + 0.1 + hh, w, bh, bp)
        yy += 0.1 + hh + (bh if bp is not None else 0) + gap
    return yy


def to_back(slide, *shapes):
    """도형을 맨 뒤로(플레이스홀더 아래) — 순서 유지."""
    tree = slide.shapes._spTree
    for shp in reversed(shapes):
        el = shp._element
        tree.remove(el)
        tree.insert(2, el)


def grid_field(slide, x0, y0, x1, y1, step, color, alpha, w=0.25, ox=None, oy=None, back=True):
    """시그니처 모티프의 바탕 — 모듈 격자 헤어라인 필드(투명도). ox, oy를 지나는 격자선을 만든다."""
    ox = x0 if ox is None else ox
    oy = y0 if oy is None else oy
    out = []
    k = math.ceil((x0 - ox) / step - 1e-9)
    while ox + k * step <= x1 + 1e-9:
        xx = ox + k * step
        out.append(line(slide, xx, y0, xx, y1, color, w, name="module-grid"))
        k += 1
    k = math.ceil((y0 - oy) / step - 1e-9)
    while oy + k * step <= y1 + 1e-9:
        yy_ = oy + k * step
        out.append(line(slide, x0, yy_, x1, yy_, color, w, name="module-grid"))
        k += 1
    for l_ in out:
        line_alpha(l_, alpha)
    if back:
        to_back(slide, *out)
    return out


def arrow_tip(cxp, cyp, size, rot):
    """회전된 사인 화살표의 촉 좌표."""
    a = math.radians(rot)
    return cxp + size / 2 * math.cos(a), cyp + size / 2 * math.sin(a)


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지 · 페이퍼", notes="[레이아웃 01 표지 · 페이퍼] 시그니처 모티프(모듈 격자 위 사인 화살표)의 가장 큰 변주입니다. 화살표(자유형, 9.6in, 45°)는 촉의 가로·세로 변이 0.4in 격자선에 정확히 맞물리도록 격자 원점을 촉 좌표에 맞췄습니다. 화살표를 옮기면 build.py의 grid_field 원점도 함께 옮기세요. 제목은 3줄 92pt, 메타 2칸은 화살표 몸통에 닿지 않게 4열 안에 둡니다.")
AS, ACX, ACY, AROT = 9.6, 9.9, 4.7, 315
tipx, tipy = arrow_tip(ACX, ACY, AS, AROT)
grid_field(s, 0, 0.66, D.W, D.H, 0.4, INK, 0.14, ox=tipx, oy=tipy)
fill_tf(s.shapes.title.text_frame, P("길은\n글자로\n만든다", S(DISP, 92, INK, spc=-2.5), ls=0.92))
fill_tf(s.placeholders[1].text_frame, P("가람 도시철도 사인 시스템 리디자인, 3년의 기록\n아틀리에 직각 리서치 · 2024–2027", S("med", 14, G1), ls=1.32))
sign_arrow(s, ACX - AS / 2, ACY - AS / 2, AS, VER, rot=AROT)
text(s, tipx - 3.2, tipy + 0.12, 3.05, 0.2, P("SIGN ARROW · 90° · STROKE 0.2 · GRID 0.4 IN", cap(7, INK, CAPS, 1.2), a="r"), wrap=False, check=False)
meta = [(cx(0), span(2), "SPEAKER", "한서윤\n아틀리에 직각 대표"), (cx(2), span(2) + 0.2, "DATE · VENUE", "2027. 04. 16  10:00\n가람 아트센터 대극장")]
line(s, ML, 6.3, cx(4) + 0.04, 6.3, INK, 1.0)
for x_, w_, k, v in meta:
    text(s, x_, 6.4, w_, 0.18, P(k, cap(7.5, G2)), wrap=False, check=False)
    text(s, x_, 6.6, w_, 0.4, P(v, S("semi", 10, INK), ls=1.25), check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = body("40분, 세 개의 장", "00", "CONTENTS", None, VER,
         notes="[레이아웃 02 본문 · 그리드 — 목차] 장 번호는 Archivo Black 66pt, 장 제목 30pt, 한 줄 주장 12.5pt, 내용 11pt. 행 높이 1.3in, 첫 행 위만 3pt 룰. 쪽 번호와 시간(분)은 실제 덱에 맞게 고치고, 시간 합계가 제목의 총 시간과 같은지 확인하세요.")
rows = [("01", "진단", "표지판이 많을수록 더 헤맨다", "24개 역 관찰 조사, 1,240명의 동선, 27년 동안 41종으로 늘어난 사인", "P.04", "12분"),
        ("02", "체계", "12종, 하나의 모듈", "모듈 M = 40mm 그리드, 정보 위계 4단계, 전용 서체, 교체 우선순위", "P.08", "15분"),
        ("03", "검증·확산", "−45%, 그리고 68개 역", "시범 6개 역 9개월 측정, 2028년까지의 확산 로드맵과 184억 원 예산", "P.14", "13분")]
y0, rh = 2.62, 1.28
for k, lab in ((0, "PART"), (2, "CHAPTER"), (6, "CONTENT"), (10, "PAGE")):
    text(s, cx(k), y0 - 0.26, 2, 0.18, P(lab, cap(7.5, G2)), wrap=False, check=False)
text(s, cx(11), y0 - 0.26, span(1), 0.18, P("TIME", cap(7.5, G2), a="r"), wrap=False, check=False)
line(s, ML, y0, CR, y0, INK, 3.0)
for i, (n, t, claim, d, p, tm) in enumerate(rows):
    y = y0 + i * rh
    text(s, cx(0) - 0.04, y + 0.06, span(2), 1.05, P(n, S(DISP, 66, INK, spc=-2), ls=0.9), wrap=False, check=False)
    text(s, cx(2), y + 0.2, span(4), 0.55, P(t, S(HEAD, 28, INK, spc=-0.5)), check=False)
    text(s, cx(2), y + 0.78, span(4), 0.3, P(claim, S("semi", 12.5, INK)))
    text(s, cx(6), y + 0.24, span(4), 0.8, P(d, S("reg", 11, G1), ls=1.4))
    text(s, cx(10), y + 0.26, span(1), 0.22, P(p, cap(9, INK, CAPS, 0.6)), wrap=False, check=False)
    text(s, cx(11), y + 0.24, span(1), 0.26, P(tm, S("semi", 11, INK), a="r"), check=False)
    line(s, ML, y + rh, CR, y + rh, INK, 1.0)

# ════════════════════════════════════════════════════════════════════
# 03 전제 — 한 문장 (잉크)
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[레이아웃 05 임팩트 · 잉크 — 한 문장] 발표 전체의 전제를 한 문장(3줄, 80pt, 자간 −3pt)으로 씁니다. 스팟 컬러는 문장 끝의 결론 어구 하나에만. 하단 3칸은 이 문장의 근거(조사 규모·기간·참조 쪽)이며, 문장보다 크게 쓰지 않습니다.")
kicker(s, "00", "PREMISE", VER, dark=True)
text(s, ML - 0.04, 1.3, span(10), 4.4, P([("표지판이 많은\n역일수록 승객은\n", S(DISP, 80, PAPER, spc=-3)),
                                          ("더 오래 헤맸다.", S(DISP, 80, VER, spc=-3))], ls=1.04))
line(s, ML, 5.85, CR, 5.85, G1, 1.0)
for c, k, v in ((0, "OBSERVED", "관찰 조사 — 24개 역 · 1,240명"), (4, "PERIOD", "2024. 03 – 2025. 02"),
                (8, "EVIDENCE", "1.2 사인 수와 탐색 시간 — P.06")):
    text(s, cx(c), 6.0, span(4), 0.18, P(k, cap(7.5, G3)), wrap=False, check=False)
    text(s, cx(c), 6.22, span(4), 0.26, P(v, S("med", 11, PAPER)), check=False)


# ════════════════════════════════════════════════════════════════════
# 간지 (공용)
# ════════════════════════════════════════════════════════════════════
def divider(num, total, title, lead, items, sp, notes):
    s = D.slide("03 간지 · 잉크", notes)
    BW = cx(8) - 0.5
    blk = box(s, 0, 0, BW, 7.5, fill=sp, name="spot-block")
    gnum = text(s, 0.2, 0.55, 9.5, 7.6, P(num, S(DISP, 560, INK, spc=-30), ls=0.82), wrap=False, check=False,
                name="giant-number")
    to_back(s, blk, gnum)
    grid_field(s, 0, 0, BW, 7.5, 0.4, INK, 0.22, ox=BW, oy=7.5, back=False)
    sp_t = BLU_L if sp == BLU else sp
    sign_arrow(s, cx(8), 1.62, 0.2, sp_t)
    text(s, cx(8) + 0.3, 1.62, span(4), 0.2, P(f"PART {num} / {total}", cap(8.5, sp_t, CAPS, 1.4)), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S(DISP, 64, PAPER, spc=-1.5)))
    fill_tf(s.placeholders[1].text_frame, P(lead, S("reg", 13, G4), ls=1.45))
    _check_fit(P(lead, S("reg", 13, G4), ls=1.45), span(4), 1.15, label="divider lead")
    yy = 4.78
    line(s, cx(8), yy, CR, yy, PAPER, 1.0)
    for n, t, p in items:
        text(s, cx(8), yy + 0.1, 0.5, 0.2, P(n, S(DISP, 9, sp_t)), wrap=False, check=False)
        text(s, cx(8) + 0.52, yy + 0.08, span(4) - 1.0, 0.24, P(t, S("reg", 11, PAPER)), check=False)
        text(s, CR - 0.5, yy + 0.1, 0.5, 0.2, P(p, cap(8.5, G3, CAPM, 0.4), a="r"), wrap=False, check=False)
        yy += 0.38
        line(s, cx(8), yy, CR, yy, G1, 0.75)
    return s


divider("01", "03", "진단", "표지판이 많을수록 승객은 더 헤맨다. 24개 역 1,240명의 동선이 그것을 보여 줬다.",
        [("1.1", "27년 동안 41종이 된 사인", "05"), ("1.2", "사인 수와 탐색 시간", "06"), ("1.3", "현장 기록 0117", "07")], VER,
        "[레이아웃 03 간지 · 잉크] 왼쪽 스팟 블록(화면 폭 62%)과 0.4in 모듈 격자(잉크 22% 투명), 그 위 거대 번호(Archivo Black 560pt)는 블록 밖으로 나가면 잉크 배경에 묻혀 자연스럽게 잘립니다. PART 앞 작은 화살표는 시그니처 모티프의 축소형입니다. 장 제목·결론은 플레이스홀더, 아래 목록은 이 장에 든 쪽(번호·제목·쪽). 장마다 스팟 색을 정해 덱 전체에서 지킵니다(01 버밀리언, 02 블루, 03 버밀리언).")

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 — 41 (크롭)
# ════════════════════════════════════════════════════════════════════
s = D.slide("04 빈 화면 · 페이퍼", notes="[레이아웃 04 빈 화면 · 페이퍼 — 크롭 숫자] 핵심 숫자 하나를 400pt 이상 스팟 색으로 놓고 화면 왼쪽·아래로 잘리게 둡니다. 오른쪽 4열에 헤드라인과 근거 3행(숫자 + 단위 + 설명)을 룰로 나눠 쌓습니다. 숫자를 바꾸면 자릿수에 맞춰 글자 크기를 조정해 오른쪽 열을 침범하지 않게 하세요.")
kicker(s, "1.1", "INVENTORY", VER)
tracker(s, 0, VER)
text(s, ML, 1.18, 5, 0.2, P("1998 → 2025   ·   68개 역 전수 조사", cap(8, INK, CAPS, 0.8)), wrap=False, check=False)
text(s, -0.62, 2.8, 9.6, 6.0, P("41", S(DISP, 480, VER, spc=-24), ls=0.82), wrap=False, check=False, name="giant-number")
rx, rw = cx(8), span(4)
text(s, rx, 1.12, rw, 1.6, P("27년 동안 덧붙인 사인이 41종이 됐다", S(HEAD, 28, INK, spc=-0.6), ls=1.05))
facts = [("7", "종", "서체 — 한 역 안에서 많게는 5종이 섞여 있었다"),
         ("19", "색", "사인에 쓰인 색 — 노선색 4색 포함"),
         ("146", "개", "역당 평균 사인 — 68개 역 합계 9,928개")]
yy = 3.05
for i, (n, u, d) in enumerate(facts):
    line(s, rx, yy, CR, yy, INK, 3.0 if i == 0 else 1.0)
    text(s, rx, yy + 0.1, rw, 0.62, P([(n, S(DISP, 34, INK, spc=-0.8)), (" " + u, S("bold", 14, INK))]), check=False)
    text(s, rx, yy + 0.74, rw, 0.26, P(d, S("reg", 10.5, G1)))
    yy += 1.1
foot(s, "주: 2025년 6월 기준, 역사 내부 고정 사인만 집계(임시 안내문·광고 제외)\n출처: 가람교통공사 사인 전수 조사(2024–2025)", x=rx, w=rw, y=6.6, h=0.5)

# ════════════════════════════════════════════════════════════════════
# 06 산점도 — 사인 수 × 탐색 시간 (네이티브 XY 차트 + 추세선)
# ════════════════════════════════════════════════════════════════════
s = body("사인이 10개 늘 때마다 출구를 찾는 시간이 1.6초씩 길어졌다", "1.2", "SIGNS × TIME", 0, VER,
         src="주: 탐색 시간 = 개찰구 통과부터 목적 출구 계단 첫 단까지 걸린 시간의 역별 평균. 점선 = 선형 회귀(기울기 0.155초/개)\n출처: 아틀리에 직각 관찰 조사(2024.03–2025.02, 24개 역, n=1,240), 가람교통공사 사인 전수 조사",
         notes="[레이아웃 02 본문 · 그리드 — 산점도 + 사이드바] 네이티브 XY 산점도 — 우클릭 > 데이터 편집. 점은 무채색 정사각형, 강조 점 1개만 스팟. 회귀선·회귀식·강조 점 라벨은 도형이라 데이터를 바꾸면 다시 계산해 옮기고, 사이드바 수치(r, 기울기)도 함께 고치세요.")
pilot = [("중앙", 248, 52.6), ("가람시청", 214, 46.0), ("남부터미널", 196, 44.1), ("서하", 118, 31.2), ("북문", 104, 28.5), ("은행나무공원", 96, 28.0)]
others = [(72, 26.8), (81, 21.4), (88, 30.9), (92, 23.6), (110, 35.8), (124, 27.9), (131, 38.2), (139, 30.4), (145, 41.3),
          (152, 31.8), (158, 43.5), (163, 33.9), (171, 44.6), (177, 36.1), (185, 48.2), (203, 40.3), (226, 53.7), (232, 44.2)]
cd = XyChartData()
s1 = cd.add_series("조사 역")
for xv, yv in others:
    s1.add_data_point(xv, yv)
s2 = cd.add_series("이후 시범 역")
for _, xv, yv in pilot:
    s2.add_data_point(xv, yv)
CX, CY, CWd, CH = ML, 2.5, span(8), 4.1
PL = (0.08, 0.05, 0.89, 0.8)
XMIN, XMAX, YMAX = 50, 260, 60
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8.5, G2, plot_layout=PL)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, G2, 8.5, line=INK, lw=1.5, face=NUM)
axis_style(ya, G2, 8.5, face=NUM)
xa.minimum_scale, xa.maximum_scale, xa.major_unit = XMIN, XMAX, 50
ya.minimum_scale, ya.maximum_scale, ya.major_unit = 0, YMAX, 20
for k, sr in enumerate(ch.plots[0].series):
    sr.format.line.fill.background()
    sr.marker.style = XL_MARKER_STYLE.SQUARE
    sr.marker.size = 8
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.rgb = rgb(INK if k == 0 else PAPER)
    sr.marker.format.line.color.rgb = rgb(INK)
    sr.marker.format.line.width = Pt(1.25)
    sr.smooth = False
hp = ch.plots[0].series[1].points[0]
hp.marker.style = XL_MARKER_STYLE.SQUARE
hp.marker.size = 12
hp.marker.format.fill.solid()
hp.marker.format.fill.fore_color.rgb = rgb(VER)
hp.marker.format.line.color.rgb = rgb(VER)
chart_fonts(ch, latin="Archivo")
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda v: X0 + W0 * (v - XMIN) / (XMAX - XMIN)
py_ = lambda v: Y0 + H0 * (1 - v / YMAX)
# 회귀선(24개 역 전체) — 차트 추세선은 계열별이라 전체 회귀는 도형으로 그린다
b_, a_ = 0.1551, 13.37
line(s, px_(65), py_(a_ + b_ * 65), px_(255), py_(a_ + b_ * 255), G2, 1.0, dash="dash", name="regression")
text(s, px_(248) + 0.1 - 2.1, py_(52.6) - 0.4, 2.1, 0.22, P([("중앙  ", S("bold", 9.5, VER)), ("248개 · 52.6초", S(NUM, 9, VER))], a="r"),
     wrap=False, check=False)
text(s, px_(236), py_(a_ + b_ * 236) + 0.14, 1.6, 0.2, P("y = 13.4 + 0.155x", S(NUM, 8, G2)), wrap=False, check=False)
text(s, X0, CY - 0.02, 3, 0.18, P("평균 출구 탐색 시간 (초)", S("med", 8, G2)), wrap=False, check=False)
text(s, X0 + W0 - 3, CY + CH - 0.2, 3, 0.18, P("역당 사인 수 (개)", S("med", 8, G2), a="r"), wrap=False, check=False)
# 범례(직접): 채움/외곽선 사각형
lx = X0 + 0.25
for fillc, lab in ((INK, "조사 역 18곳"), (PAPER, "이후 시범 역 6곳")):
    box(s, lx, CY + 0.28, 0.1, 0.1, fill=fillc, line=INK, lw=1.0)
    w_ = text_fit_w([P(lab, S("med", 8.5, G1))])
    text(s, lx + 0.16, CY + 0.23, w_ + 0.1, 0.2, P(lab, S("med", 8.5, G1)), wrap=False, check=False)
    lx += 0.16 + w_ + 0.3
# 사이드바
rx, rw = cx(9), span(3)
text(s, rx, 2.5, rw, 0.18, P("24개 역 · 1,240명", cap(8, G2)), wrap=False, check=False)
line(s, rx, 2.78, CR, 2.78, INK, 3.0)
text(s, rx, 2.9, rw, 0.75, P([("r = ", S(DISP, 36, INK, spc=-1)), ("0.88", S(DISP, 36, VER, spc=-1))]), check=False)
text(s, rx, 3.68, rw, 0.6, P("사인 수와 탐색 시간의 상관계수. 결정계수 0.78 — 탐색 시간 차이의 78%가 사인 수로 설명된다.", S("reg", 10, G1), ls=1.4))
line(s, rx, 4.52, CR, 4.52, INK, 1.0)
text(s, rx, 4.64, rw, 1.6, [P("사인을 더 달수록 승객은 더 오래 찾았다.", S("bold", 12, INK), ls=1.35, sa=6),
                           P("사인이 가장 많은 중앙역(248개)은 52.6초. 사인이 100개 미만인 5개 역 중 4곳은 30초 안에 출구를 찾았다.", S("reg", 10, G1), ls=1.45)])

# ════════════════════════════════════════════════════════════════════
# 07 풀쿼트 + 관찰 타임라인
# ════════════════════════════════════════════════════════════════════
s = D.slide("04 빈 화면 · 페이퍼", notes="[레이아웃 04 빈 화면 · 페이퍼 — 풀쿼트] 인용은 실제 인터뷰 원문을 3줄 이내(36pt Bold)로. 거대 따옴표만 스팟 색. 아래 관찰 기록 띠는 초 단위 비례 배치이므로 시각을 바꾸면 눈금 위치도 같은 비율로 옮기세요(전체 폭 = 총 소요 시간).")
kicker(s, "1.3", "FIELD NOTE 0117", VER)
tracker(s, 0, VER)
text(s, ML - 0.08, 1.45, 2.0, 2.6, P("“", S(DISP, 250, VER), ls=0.8), wrap=False, check=False, name="giant-quote")
text(s, cx(2), 1.4, span(10), 2.6, P("출구 번호는 크게 보이는데,\n내가 가야 할 곳이 몇 번 출구인지는\n어디에도 없었어요.",
                                       S("bold", 40, INK, spc=-1.0), ls=1.2))
line(s, cx(2), 4.2, cx(2) + span(3), 4.2, INK, 3.0)
text(s, cx(2), 4.32, span(6), 0.26, P([("P-117", S(DISP, 11, INK)), ("   72세 · 가람시청역 이용 41년", S("semi", 11, INK))]), check=False)
text(s, cx(2), 4.6, span(6), 0.24, P("동행 관찰 인터뷰 · 2024. 06. 12 · 목적지: 시청 민원실(4번 출구)", S("reg", 10, G2)), check=False)
# 관찰 타임라인 (초 비례)
events = [(0, "00:00", "개찰구 통과"), (38, "00:38", "3번 출구 앞\n지도에서 멈춤"), (72, "01:12", "반대 방향\n으로 이동"),
          (115, "01:55", "역무원에게\n질문"), (161, "02:41", "4번 출구\n계단 도착")]
tx0, tx1, ty = cx(2), CR - 0.6, 5.85
text(s, ML, ty - 0.1, span(2) - 0.1, 0.2, P("TRACE", cap(8, INK)), wrap=False, check=False)
text(s, ML, ty + 0.12, span(2) - 0.1, 0.4, P("2분 41초,\n되돌아감 1회", S("reg", 9, G2), ls=1.3), check=False)
line(s, tx0, ty, tx1, ty, INK, 1.5)
for sec, tlab, desc in events:
    xx = tx0 + (tx1 - tx0) * sec / 161
    last = sec == 161
    box(s, xx - 0.07, ty - 0.07, 0.14, 0.14, fill=VER if last else INK)
    al = "r" if last else "l"
    bx = xx - 1.4 if last else xx - 0.07
    text(s, bx, ty - 0.36, 1.47, 0.2, P(tlab, S(NUM, 9, VER if last else INK), a=al), wrap=False, check=False)
    text(s, bx, ty + 0.16, 1.47, 0.44, P(desc, S("reg", 9.5, INK), a=al, ls=1.25), check=False)
foot(s, "출처: 아틀리에 직각 동행 관찰 기록 0117(참가자 동의, 익명 처리). 시각은 개찰구 통과 기준 경과 시간", y=6.86, h=0.24)

# ════════════════════════════════════════════════════════════════════
# 08 간지 02
# ════════════════════════════════════════════════════════════════════
divider("02", "03", "체계", "41종을 12종으로. 모든 사인은 하나의 모듈 M = 40mm에서 시작한다.",
        [("2.1", "사인 해부도", "09"), ("2.2", "정보 위계 4단계", "10"), ("2.3", "전용 서체 가람 산스", "11"),
         ("2.4", "41종에서 12종으로", "12"), ("2.5", "교체 우선순위", "13")], BLU,
        "[레이아웃 03 간지 · 잉크] 02장은 블루. 거대 번호와 스팟 블록은 같은 슬라이드에서 한 색만 씁니다. 목록이 6행을 넘으면 결론 문장을 1줄로 줄여 공간을 확보하세요.")

# ════════════════════════════════════════════════════════════════════
# 09 사인 해부도 — 모듈 그리드 도면
# ════════════════════════════════════════════════════════════════════
s = body("모든 사인은 M = 40mm 한 모듈의 배수로 짠다", "2.1", "SIGN ANATOMY", 1, BLU,
         src="주: 승강장 방향 사인(S01) 45M 형. 패널 폭은 30M·45M·60M 세 가지, 높이는 12M 고정\n출처: 아틀리에 직각 가람 도시철도 사인 설계 매뉴얼 v1.2(2025.01)",
         notes="[레이아웃 02 본문 · 그리드 — 도면 + 사양 열] 사인 패널을 모듈 격자(1M 간격 헤어라인)와 치수선으로 그린 도면입니다. 모든 좌표가 M의 배수이므로 M 값(build.py의 MOD)만 바꾸면 비율이 유지됩니다. 스팟은 노선 배지 하나, 치수선·라벨은 잉크.")
MOD = 0.18
px0, py0 = ML + 0.5, 3.12
PWm, PHm = 45, 12
pw, ph_ = PWm * MOD, PHm * MOD
box(s, px0, py0, pw, ph_, fill=INK, name="panel")
for i in range(1, PWm):
    line(s, px0 + i * MOD, py0, px0 + i * MOD, py0 + ph_, G1, 0.25)
for j in range(1, PHm):
    line(s, px0, py0 + j * MOD, px0 + pw, py0 + j * MOD, G1, 0.25)
M = lambda m: m * MOD
box(s, px0 + M(2), py0 + M(2), M(8), M(8), fill=BLU, anchor="m", inset=0, inset_tb=0,
    paras=P("2", S(DISP, 96, PAPER), a="c", ls=0.9), check=False, name="line-badge")
text(s, px0 + M(11), py0 + M(2) - 0.17, M(22), M(4), P("중앙 방면", S("bold", 46, PAPER, spc=-1.0)), wrap=False, check=False)
text(s, px0 + M(11), py0 + M(6.5) - 0.1, M(22), M(2.5), P("for Jungang", S("archivo-600", 27, PAPER, spc=-0.3)), wrap=False, check=False)
box(s, px0 + M(35), py0 + M(2), M(8), M(8), fill=INK, line=PAPER, lw=0.75)
sign_arrow(s, px0 + M(36), py0 + M(3), M(6), PAPER)


def dim_h(s, x1, x2, y, label, up=True):
    line(s, x1, y, x2, y, INK, 0.75)
    for xx in (x1, x2):
        line(s, xx, y - 0.06, xx, y + 0.06, INK, 0.75)
    st = S(CAPM, 7.5, INK, spc=0.6)
    w = text_fit_w([P(label, st)]) + 0.12
    box(s, (x1 + x2) / 2 - w / 2, y - 0.1, w, 0.2, fill=PAPER, paras=P(label, st, a="c"), inset=0.02, inset_tb=0, check=False)


def dim_v(s, x, y1, y2, label):
    line(s, x, y1, x, y2, INK, 0.75)
    for yy_ in (y1, y2):
        line(s, x - 0.06, yy_, x + 0.06, yy_, INK, 0.75)
    st = S(CAPM, 7.5, INK, spc=0.6)
    w = text_fit_w([P(label, st)]) + 0.12
    box(s, x - w / 2, (y1 + y2) / 2 - 0.1, w, 0.2, fill=PAPER, paras=P(label, st, a="c"), inset=0.02, inset_tb=0,
        rot=270, check=False)


dim_h(s, px0, px0 + pw, py0 - 0.32, "1,800 MM  ·  45M")
dim_v(s, px0 - 0.3, py0, py0 + ph_, "480 MM · 12M")
# 하단 콜아웃 (피처 위치 → 라벨)
calls = [(px0 + M(1), "2M", "사방 여백"), (px0 + M(6), "8M", "노선 배지"), (px0 + M(11), "3M / 1.5M", "한글 / 영문 글자 높이"),
         (px0 + M(39), "8M", "방향 화살표")]
cy_ = py0 + ph_
for xx, a_lab, b_lab in calls:
    line(s, xx, cy_, xx, cy_ + 0.32, INK, 0.75)
    box(s, xx - 0.03, cy_ + 0.32, 0.06, 0.06, fill=INK)
    al = "r" if xx > px0 + pw * 0.8 else "l"
    bx = xx - 2.0 if al == "r" else xx
    text(s, bx, cy_ + 0.44, 2.0, 0.22, P(a_lab, S(DISP, 11, INK), a=al), wrap=False, check=False)
    text(s, bx, cy_ + 0.68, 2.0, 0.2, P(b_lab, S("reg", 9, G1), a=al), wrap=False, check=False)
# 축척 막대
sb_y = 6.42
text(s, px0, sb_y - 0.24, 1.2, 0.18, P("SCALE", cap(7, G2)), wrap=False, check=False)
for k in range(3):
    box(s, px0 + k * M(5), sb_y, M(5), 0.06, fill=INK if k % 2 == 0 else PAPER, line=INK, lw=0.5)
    text(s, px0 + k * M(5) - 0.2, sb_y + 0.08, 0.4, 0.16, P(f"{k*200}", S(NUM, 7, G2), a="c"), wrap=False, check=False)
text(s, px0 + 3 * M(5) - 0.2, sb_y + 0.08, 0.6, 0.16, P("600 MM", S(NUM, 7, G2), a="c"), wrap=False, check=False)
# 사양 열
rx, rw = cx(9) + 0.25, CR - cx(9) - 0.25
specs = [("M = 40", "MM", "모든 치수의 기준. L1 글자 높이 120mm의 1/3"),
         ("12M", "", "패널 높이 480mm 고정. 폭은 30·45·60M"),
         ("2M", "", "사방 여백. 배지와 화살표는 8M 정사각형"),
         ("1M", "", "요소 사이 최소 간격. 이보다 좁히지 않는다")]
yy = 2.55
for i, (a_, u, d) in enumerate(specs):
    line(s, rx, yy, CR, yy, INK, 3.0 if i == 0 else 1.0)
    text(s, rx, yy + 0.08, rw, 0.4, P([(a_, S(DISP, 20, BLU if i == 0 else INK, spc=-0.4)), (" " + u, S(CAPS, 9, INK))]), check=False)
    text(s, rx, yy + 0.5, rw, 0.42, P(d, S("reg", 9.5, G1), ls=1.35))
    yy += 1.02

# ════════════════════════════════════════════════════════════════════
# 10 정보 위계 — 계층 단(段)
# ════════════════════════════════════════════════════════════════════
s = body("승객이 묻는 순서대로 네 단계: 노선, 출구, 목적지, 시설", "2.2", "HIERARCHY", 1, BLU,
         src="주: 판독 거리 = 글자 높이 × 300. 정상 시력(교정 포함) 성인이 95% 이상 바르게 읽은 최대 거리. 단 폭은 글자 높이에 비례\n출처: 아틀리에 직각 시선 추적·판독 실험(2024.10, n=96)",
         notes="[레이아웃 02 본문 · 그리드 — 계층 단] 단 폭 = 글자 높이에 비례(3 : 2 : 1.5 : 1). 각 단 안의 예시 글자 크기도 같은 비율(30·20·15·10pt)입니다. 강조 단 1개만 스팟 채움. 오른쪽 세 열은 단과 같은 높이로 정렬된 사양값이며 합계는 12종이어야 합니다.")
tiers = [("1", "노선·방향", "LINE · DIRECTION", "2호선 중앙 방면", 30, "120", "36", "3"),
         ("2", "출구", "EXIT", "4번 출구", 20, "80", "24", "3"),
         ("3", "목적지", "DESTINATION", "은행나무공원", 15, "60", "18", "4"),
         ("4", "시설", "FACILITY", "화장실", 10, "40", "12", "2")]
ty0, th, tg = 2.82, 0.82, 0.12
wmax = 7.6
colA, colB, colC = cx(8) + 0.35, cx(9) + 0.7, cx(11) - 0.05
cw_ = 1.1
for xx, lab in ((colA, "글자 높이 MM"), (colB, "판독 거리 M"), (colC, "사인 종류")):
    text(s, xx + cw_ - 1.6, 2.5, 1.6, 0.18, P(lab, cap(7.5, G2), a="r"), wrap=False, check=False)
line(s, cx(8) + 0.1, 2.74, CR, 2.74, INK, 1.0)
for i, (n, nm, en, smp, ssz, chh, dist, cnt) in enumerate(tiers):
    y = ty0 + i * (th + tg)
    w = wmax * int(chh) / 120
    key = i == 1
    fillc = BLU if key else INK
    box(s, ML, y, w, th, fill=fillc, name=f"tier-L{n}")
    box(s, ML + 0.14, y + 0.14, 0.36, 0.36, fill=PAPER, anchor="m", inset=0, inset_tb=0,
        paras=P(n, S(DISP, 14, fillc), a="c"), check=False)
    text(s, ML + 0.64, y + 0.12, 2.0, 0.3, P(nm, S("bold", 14, PAPER)), wrap=False, check=False)
    text(s, ML + 0.64, y + 0.46, 2.0, 0.2, P(en, cap(7, PAPER if key else G4)), wrap=False, check=False)
    sw = text_fit_w([P(smp, S("bold", ssz, PAPER))])
    text(s, ML + w - 0.18 - sw - 0.05, y, sw + 0.1, th, P(smp, S("bold", ssz, PAPER), a="r"), anchor="m", wrap=False, check=False)
    vy = y + th / 2 - 0.2
    for xx, v in ((colA, chh), (colB, dist), (colC, cnt)):
        text(s, xx, vy, cw_, 0.4, P(v, S(DISP, 20, BLU if (key and xx == colA) else INK, spc=-0.4), a="r"), check=False)
    line(s, cx(8) + 0.1, y + th + tg / 2, CR, y + th + tg / 2, G4, 0.5)
text(s, colC - 0.6, ty0 + 4 * (th + tg) - 0.04, cw_ + 0.6, 0.22, P([("합계  ", cap(7.5, G2)), ("12", S(DISP, 11, INK))], a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 11 서체 견본
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[레이아웃 05 임팩트 · 잉크 — 서체 견본] 덱 중반의 어두운 쇼피스. 340pt 거대 글자와 글자 높이·0.50·기준선 안내선(블루 명도 단계 헤어라인)은 함께 움직이는 묶음입니다(글자 크기를 바꾸면 안내선 y를 다시 맞추세요). 제목은 텍스트 상자, 오른쪽 4행은 굵기별 용도·견본·숫자·글자 모음입니다.")
kicker(s, "2.3", "TYPEFACE", BLU_L, dark=True)
tracker(s, 1, BLU_L, dim=G2, on_c=PAPER)
text(s, ML, 1.1, span(9), 1.1, P("서체는 하나, 굵기는 둘: 가람 산스 Bold와 Regular", S(HEAD, 30, PAPER, spc=-0.6), ls=1.02), name="title")
GS = 340
gx, gy = ML - 0.1, 1.62
text(s, gx, gy, span(6) + 0.5, 5.2, P("가", S("bold", GS, PAPER, spc=-6), ls=1.0), wrap=False, check=False, name="glyph")
# 안내선: Pretendard 기준선 = 상자 위 + 0.952em(ascent), 글자 윗선 = 기준선 − 0.799em
base_y = gy + 0.952 * GS / 72
top_y = base_y - 0.799 * GS / 72
for yv, lab in ((top_y, "글자 높이 H = 1.00"), (base_y, "기준선 0")):
    line(s, 0, yv, cx(5) + span(1), yv, BLU_L, 0.75)
    text(s, cx(4) + 0.1, yv - 0.22, span(2), 0.18, P(lab, S(CAPM, 7.5, BLU_L, spc=0.8), a="r"), wrap=False, check=False)
line(s, 0, (top_y + base_y) / 2, cx(5) + span(1), (top_y + base_y) / 2, BLU_L, 0.5, dash="dash")
text(s, cx(4) + 0.1, (top_y + base_y) / 2 - 0.22, span(2), 0.18, P("0.50", S(CAPM, 7.5, BLU_L, spc=0.8), a="r"), wrap=False, check=False)
text(s, ML, base_y + 0.12, 3.0, 0.2, P("GARAM SANS BOLD · 340 PT", cap(7.5, G3, CAPS, 1.4)), wrap=False, check=False)
rx, rw = cx(6) + 0.2, CR - cx(6) - 0.2
rows11 = [("BOLD — 노선 · 출구 · 역명", P("중앙 방면 4번 출구", S("bold", 32, PAPER, spc=-0.6))),
          ("REGULAR — 목적지 · 시설", P("은행나무공원 · 화장실", S("reg", 32, PAPER, spc=-0.6))),
          ("숫자 — 고정폭, 출구 번호 1~12", P("0123456789", S("bold", 32, PAPER, spc=0.5))),
          ("글자 모음", P("가나다라마바사 ABCDEFG abcdefg → ← ↑ ↓", S("reg", 15, G4)))]
yy = 2.5
for i, (lab, smp) in enumerate(rows11):
    line(s, rx, yy, CR, yy, PAPER, 3.0 if i == 0 else 0.75)
    text(s, rx, yy + 0.1, rw, 0.18, P(lab, cap(7.5, G3)), wrap=False, check=False)
    hh = 0.56 if i < 3 else 0.3
    text(s, rx, yy + 0.3, rw, hh, smp, check=False)
    yy += 0.3 + hh + 0.16
spec11 = [("자간", "Bold −1% · Regular 0%"), ("한글 : 영문", "대문자 높이 1 : 0.72"), ("최소 크기", "글자 높이 40mm(1M)")]
yy = 6.26
line(s, rx, yy - 0.06, CR, yy - 0.06, G1, 0.5)
for k, (a_, b_) in enumerate(spec11):
    xk = rx + k * rw / 3
    text(s, xk, yy, rw / 3 - 0.1, 0.18, P(a_, cap(7.5, G3)), wrap=False, check=False)
    text(s, xk, yy + 0.2, rw / 3 - 0.1, 0.24, P(b_, S("semi", 10, PAPER)), check=False)
foot(s, "주: 가람 산스는 Pretendard(SIL OFL 1.1)를 바탕으로 숫자 폭과 자간을 조정한 전용 서체. 이 템플릿은 Pretendard로 표시한다\n출처: 아틀리에 직각 가람 산스 사양서 v1.2(2025.01)", x=rx, w=rw, dark=True)

# ════════════════════════════════════════════════════════════════════
# 12 전후 비교 — 41 → 12
# ════════════════════════════════════════════════════════════════════
s = body("종류를 41종에서 12종으로 줄이면 역당 사인은 146개에서 88개로 준다", "2.4", "BEFORE / AFTER", 1, BLU,
         src="주: 역당 사인 88개는 2028년 68개 역 확산 완료 기준 계획값. 시범 6개 역 실측은 976개 → 580개(−41%, P.17). 신규 6색 = 노선색 4 + 잉크 + 경고색\n출처: 가람교통공사 사인 전수 조사(2024–2025), 아틀리에 직각 사인 체계 설계서",
         notes="[레이아웃 02 본문 · 그리드 — 전후 비교] 행마다 항목·이전 값(회색)·이후 값(잉크)·변화율. 가장 중요한 이후 값 하나만 스팟. 변화율은 (이후 ÷ 이전 − 1)로 계산해 반올림하고, 행을 늘리면 행 높이를 0.8in까지 줄일 수 있습니다.")
cmp = [("사인 종류", "SIGN TYPES", "41", "종", "12", "종", "−71%"), ("서체", "TYPEFACES", "7", "종", "1", "종", "−86%"),
       ("사인 색", "COLOURS", "19", "색", "6", "색", "−68%"), ("역당 사인", "SIGNS PER STATION", "146", "개", "88", "개", "−40%")]
hy, ry0, rh = 2.5, 2.82, 0.92
for xx, lab, al in ((cx(0), "항목", "l"), (cx(3), "BEFORE   1998–2024", "l"), (cx(8), "AFTER   2025–", "l")):
    text(s, xx, hy, 3.5, 0.2, P(lab, cap(8, INK if "AFTER" in lab else G2, CAPS, 1.0), a=al), wrap=False, check=False)
text(s, cx(11), hy, span(1), 0.2, P("변화", cap(8, G2), a="r"), wrap=False, check=False)
line(s, ML, ry0, CR, ry0, INK, 3.0)
for i, (lab, en, b, bu, a, au, chg) in enumerate(cmp):
    y = ry0 + i * rh
    text(s, cx(0), y + 0.22, span(3), 0.3, P(lab, S("bold", 15, INK)), check=False)
    text(s, cx(0), y + 0.54, span(3), 0.2, P(en, cap(7, G2)), wrap=False, check=False)
    text(s, cx(3), y + 0.04, span(4), 0.85, P([(b, S(DISP, 50, G3, spc=-1.5)), (" " + bu, S("bold", 16, G3))], ls=0.95), check=False)
    text(s, cx(7) - 0.1, y + 0.22, span(1), 0.45, P("→", S(DISP, 24, G3), a="c"), wrap=False, check=False)
    key = i == 0
    text(s, cx(8), y + 0.04, span(3), 0.85, P([(a, S(DISP, 50, BLU if key else INK, spc=-1.5)), (" " + au, S("bold", 16, BLU if key else INK))], ls=0.95), check=False)
    text(s, cx(11) - 0.3, y + 0.3, span(1) + 0.3, 0.3, P(chg, S("archivo-700", 15, INK), a="r"), check=False)
    line(s, ML, y + rh, CR, y + rh, INK, 1.0)

# ════════════════════════════════════════════════════════════════════
# 13 매트릭스 2×2 — 교체 우선순위
# ════════════════════════════════════════════════════════════════════
s = body("자주 보이고, 자주 길을 잘못 들게 하는 4종부터 바꾼다", "2.5", "PRIORITY", 1, BLU,
         src="주: 노출 빈도 = 승객 1인이 한 번 이동할 때 마주친 횟수의 지수, 오탐색 기여 = 잘못 든 방향 직전에 본 사인 비중의 지수(각 0–100)\n출처: 아틀리에 직각 관찰 조사(n=1,240)·시선 추적 실험(n=96)",
         notes="[레이아웃 02 본문 · 그리드 — 2×2 매트릭스] 정사각 4.0in, 3pt 십자 룰로만 나눕니다(셀 채움·외곽 박스 없음). 점은 0.3in 정사각형에 코드 번호, 핵심 1개만 스팟. 좌표를 바꾸면 오른쪽 목록의 지수와 사분면 소속도 함께 고치세요.")
SQ = 4.0
mx0, my0 = ML + 0.42, 2.5
line(s, mx0 + SQ / 2, my0, mx0 + SQ / 2, my0 + SQ, INK, 3.0)
line(s, mx0, my0 + SQ / 2, mx0 + SQ, my0 + SQ / 2, INK, 3.0)
qlab = [(mx0 + SQ / 2 + 0.1, my0 + 0.02, "1차 교체", "l"), (mx0 + SQ / 2 - 2.1, my0 + 0.02, "2차 집중 개선", "r"),
        (mx0 + SQ / 2 + 0.1, my0 + SQ - 0.22, "표준화 교체", "l"), (mx0 + SQ / 2 - 2.1, my0 + SQ - 0.22, "점진 교체", "r")]
for qx, qy, lab, al in qlab:
    text(s, qx, qy, 2.0, 0.2, P(lab, S("semi", 8.5, BLU if lab == "1차 교체" else G2), a=al), wrap=False, check=False)
text(s, mx0, my0 + SQ + 0.08, SQ, 0.2, P("노출 빈도  →", cap(7.5, INK), a="r"), wrap=False, check=False)
text(s, mx0, my0 + SQ + 0.08, 1.0, 0.2, P("0", S(NUM, 7.5, G2)), wrap=False, check=False)
text(s, mx0 - 0.3 - SQ / 2 + 0.1, my0 + SQ / 2 - 0.1, SQ, 0.2, P("오탐색 기여  →", cap(7.5, INK), a="r"), wrap=False, check=False, rot=270)
SIGNS = {"01": ("승강장 방향", 90, 64), "02": ("노선 식별 기둥", 40, 34), "03": ("환승 통로", 58, 79), "04": ("출구 번호 큐브", 70, 57),
         "05": ("출구 방향", 82, 88), "06": ("출구 앞 지역 지도", 34, 61), "07": ("역명", 66, 12), "08": ("개찰구 상부", 76, 30),
         "09": ("계단·에스컬레이터", 62, 24), "10": ("역 주변 목적지", 28, 42), "11": ("화장실·편의 시설", 45, 18), "12": ("엘리베이터·교통약자", 22, 70)}
for code, (nm, vx, vy) in SIGNS.items():
    key = code == "05"
    px, py = mx0 + vx / 100 * SQ, my0 + (1 - vy / 100) * SQ
    box(s, px - 0.15, py - 0.15, 0.3, 0.3, fill=BLU if key else INK, anchor="m", inset=0, inset_tb=0,
        paras=P(code, S(DISP, 8, PAPER), a="c"), check=False)
groups = [(cx(6), [("1차 교체 — 2026.10–2027.12", ["01", "03", "04", "05"]), ("2차 집중 개선", ["06", "12"])]),
          (cx(9) + 0.1, [("표준화 교체", ["07", "08", "09"]), ("점진 교체", ["02", "10", "11"])])]
for gx_, glist in groups:
    gw = span(3) - 0.1
    yy = 2.5
    for gi, (gname, codes) in enumerate(glist):
        first = gi == 0 and gx_ == cx(6)
        line(s, gx_, yy, gx_ + gw, yy, INK, 3.0 if gi == 0 else 1.0)
        text(s, gx_, yy + 0.1, gw, 0.22, P(gname, S("bold", 11, BLU if first else INK)), check=False)
        yy += 0.44
        for code in codes:
            nm, vx, vy = SIGNS[code]
            text(s, gx_, yy, 0.42, 0.22, P("S" + code, S(DISP, 9, BLU if code == "05" else INK)), wrap=False, check=False)
            text(s, gx_ + 0.48, yy - 0.01, gw - 1.2, 0.24, P(nm, S("reg", 10.5, INK)), check=False)
            text(s, gx_ + gw - 0.7, yy, 0.7, 0.22, P(f"{vx} · {vy}", S(NUM, 8.5, G2), a="r"), wrap=False, check=False)
            yy += 0.32
            line(s, gx_ + 0.48, yy - 0.05, gx_ + gw, yy - 0.05, G4, 0.5)
        yy += 0.22
text(s, cx(6), 6.3, span(6), 0.2, P("지수 표기 = 노출 빈도 · 오탐색 기여", S("reg", 8, G2)), check=False)

# ════════════════════════════════════════════════════════════════════
# 14 간지 03
# ════════════════════════════════════════════════════════════════════
divider("03", "03", "검증·확산", "시범 6개 역에서 9개월. 탐색 시간은 45% 줄었고, 2028년까지 68개 역으로 넓힌다.",
        [("3.1", "안내 문의 추이", "15"), ("3.2", "승객 집단별 탐색 시간", "16"), ("3.3", "시범 6개 역 결과", "17"),
         ("3.4", "−45%", "18"), ("3.5", "확산 로드맵", "19"), ("3.6", "184억 원의 쓰임", "20")], VER,
        "[레이아웃 03 간지 · 잉크] 03장은 다시 버밀리언. 목록 6행이 한계이며, 그 이상이면 장을 나누세요.")

# ════════════════════════════════════════════════════════════════════
# 15 라인 차트 — 월별 안내 문의
# ════════════════════════════════════════════════════════════════════
s = body("설치 후 안내 문의는 월평균 4,870건에서 2,828건으로 42% 줄었다", "3.1", "INQUIRIES", 2, VER,
         src="주: 시범 6개 역 고객안내센터·인터폰 문의 합계(건/월). 설치 공사 2025.07–09, 임시 안내문 병행. 점선 = 구간 월평균(설치 전 2025.01–06, 설치 후 2026.01–06)\n출처: 가람교통공사 고객안내 일지(2025.01–2026.06)",
         notes="[레이아웃 02 본문 · 그리드 — 히어로 꺾은선] 12열 전폭 네이티브 꺾은선(2pt 직선, 설치 이후 구간만 스팟 3pt). 주석이 디자인입니다: 96pt 변화율, 공사 기간 띠, 구간 평균 점선, 낙폭을 따라 놓인 사인 화살표(시그니처 모티프), 정점·끝 라벨. 모두 도형이라 데이터를 바꾸면 위치를 맞추세요(가로 = 플롯 왼쪽 + 칸 폭 × (i + 0.5)).")
mo = [4820, 4610, 4950, 4880, 5020, 4940, 5180, 5310, 4460, 3520, 3080, 2940, 2860, 2790, 2910, 2850, 2800, 2760]
cats = [str(m) for m in range(1, 13)] + [str(m) for m in range(1, 7)]
CX, CY, CWd, CH = ML - 0.1, 2.3, CW + 0.1, 4.3
PL = (0.05, 0.05, 0.945, 0.82)
LMAX = 7000
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
cwm = W0 / len(mo)
pxm = lambda i: X0 + cwm * (i + 0.5)
pym = lambda v: Y0 + H0 * (1 - v / LMAX)
box(s, pxm(6) - cwm / 2, Y0, cwm * 3, H0, fill=G5, name="construction-band")
text(s, pxm(6) - cwm / 2 + 0.08, Y0 + H0 - 0.44, cwm * 3, 0.38, [P("설치 공사", S("semi", 8.5, INK)), P("2025.07–09", S(NUM, 7.5, G2))], check=False)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("안내 문의(건)", mo)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8.5, G2, plot_layout=PL)
va = ch.value_axis
axis_style(va, G2, 8, face=NUM)
va.maximum_scale, va.minimum_scale, va.major_unit = LMAX, 0, 2000
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '#,##0', False
axis_style(ch.category_axis, G2, 8.5, line=INK, lw=1.5, face=NUM)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb = rgb(INK)
sr.format.line.width = Pt(2)
sr.marker.style = XL_MARKER_STYLE.NONE
for i in range(9, len(mo)):
    pt = sr.points[i]
    pt.format.line.color.rgb = rgb(VER)
    pt.format.line.width = Pt(3)
for i, col in ((7, INK), (len(mo) - 1, VER)):
    lp = sr.points[i]
    lp.marker.style = XL_MARKER_STYLE.SQUARE
    lp.marker.size = 8
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(col)
    lp.marker.format.line.color.rgb = rgb(col)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, latin="Archivo")
line(s, pxm(0), pym(4870), pxm(5), pym(4870), INK, 1.0, dash="dash")
text(s, pxm(0), pym(4870) - 0.5, 2.6, 0.22, P([("4,870", S(DISP, 11, INK)), ("  설치 전 월평균", S("med", 8.5, INK))]), wrap=False, check=False)
line(s, pxm(12), pym(2828), pxm(17), pym(2828), VER, 1.0, dash="dash")
text(s, pxm(12), pym(2828) + 0.2, 2.6, 0.22, P([("2,828", S(DISP, 11, VER)), ("  설치 후 월평균", S("med", 8.5, VER))]), wrap=False, check=False)
text(s, pxm(7) - 0.14 - 2.4, pym(5310) - 0.5, 2.4, 0.4, [P([("8월 정점  ", S("semi", 8.5, INK)), ("5,310", S(DISP, 10, INK))], a="r"),
                                                       P("임시 안내문이 겹친 공사 석 달", S("reg", 8, G2), a="r")], check=False)
text(s, pxm(17) - 1.0, pym(2760) - 0.32, 1.12, 0.2, P("2,760", S(DISP, 10, VER), a="r"), wrap=False, check=False)
# 시그니처: 낙폭에 수직으로 띄운 사인 화살표(↘)
mx_, my_ = (pxm(8) + pxm(10)) / 2, (pym(mo[8]) + pym(mo[10])) / 2
AWS = 0.95
acx_, acy_ = mx_ + 0.62, my_ - 0.62
sign_arrow(s, acx_ - AWS / 2, acy_ - AWS / 2, AWS, VER, rot=45)
# 히어로 수치 — 오른쪽 위 빈 면
text(s, CR - 4.6, Y0 - 0.16, 4.6, 1.4, P("−42%", S(DISP, 96, VER, spc=-4), a="r", ls=0.9), wrap=False, check=False, name="giant-number")
text(s, CR - 4.6, Y0 + 1.1, 4.6, 0.2, P("MONTHLY INQUIRIES  ·  6 PILOT STATIONS", cap(7.5, INK, CAPS, 1.6), a="r"), wrap=False, check=False)
text(s, CR - 4.6, Y0 + 1.32, 4.6, 0.2, P("설치 전후 6개월 월평균 비교", S("reg", 9, G1), a="r"), wrap=False, check=False)
for i, yr in ((0, "2025"), (12, "2026")):
    text(s, pxm(i) - cwm / 2 + 0.05, Y0 + H0 + 0.24, 1.0, 0.18, P(yr, S(CAPS, 8, INK, spc=0.8)), wrap=False, check=False)
    line(s, pxm(i) - cwm / 2, Y0 + H0, pxm(i) - cwm / 2, Y0 + H0 + 0.42, INK, 0.75)

# ════════════════════════════════════════════════════════════════════
# 16 묶은 세로 막대 — 승객 집단별
# ════════════════════════════════════════════════════════════════════
s = body("고령층의 탐색 시간이 가장 많이 줄었다: 61.5초에서 28.9초로, −53%", "3.2", "BY GROUP", 2, VER,
         src="주: 시범 6개 역 평균. 초행 = 해당 역 이용 경험 없음, 교통약자 = 휠체어·유모차 동반. 변화율 = 후 ÷ 전 − 1\n출처: 아틀리에 직각 관찰 조사 — 설치 전 2025.03–04(n=612), 설치 후 2026.03–04(n=634)",
         notes="[레이아웃 02 본문 · 그리드 — 묶은 막대 + 읽는 법] 네이티브 묶은 세로 막대 — 설치 전은 연회색, 설치 후는 잉크, 가장 크게 바뀐 집단의 '후' 막대 1개만 스팟. 막대 위 변화율은 도형이라 값을 바꾸면 다시 계산해 고치세요.")
grp = ["전체", "초행 승객", "고령층(65+)", "외국인", "교통약자"]
bef = [38.4, 49.2, 61.5, 57.3, 72.4]
aft = [21.1, 24.6, 28.9, 27.9, 38.6]
cd = CategoryChartData()
cd.categories = grp
cd.add_series("설치 전", bef, number_format='0.0')
cd.add_series("설치 후", aft, number_format='0.0')
CX, CY, CWd, CH = ML, 2.55, span(8), 3.95
PL = (0.0, 0.16, 1.0, 0.72)
CMAX = 80
gap = 70
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, G2, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = CMAX, 0
axis_style(ch.category_axis, INK, 10, line=INK, lw=3.0)
pl = ch.plots[0]
pl.gap_width, pl.overlap = gap, 0
sb_, sa_ = pl.series
fill_of(sb_.format, G4)
fill_of(sa_.format, INK)
fill_of(sa_.points[2].format, VER)
for sr_, col in ((sb_, G2), (sa_, INK)):
    dl = sr_.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = '0.0', False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.color.rgb = Pt(9), rgb(col)
    dl.font.name = "Archivo"
chart_fonts(ch, latin="Archivo")
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 5, gap, CMAX)
for i in range(5):
    chg = aft[i] / bef[i] - 1
    key = i == 2
    lab = f"−{abs(chg)*100:.0f}%"
    text(s, cc(i) - 0.6, vy(bef[i]) - 0.55, 1.2, 0.24, P(lab, S(DISP if key else "archivo-700", 12 if key else 11, VER if key else INK), a="c"),
         wrap=False, check=False)
lx = PX
for fillc, lab in ((G4, "설치 전  2025.03–04"), (INK, "설치 후  2026.03–04")):
    box(s, lx, CY + 0.02, 0.12, 0.12, fill=fillc)
    w_ = text_fit_w([P(lab, S("med", 8.5, G1))])
    text(s, lx + 0.18, CY - 0.03, w_ + 0.1, 0.2, P(lab, S("med", 8.5, G1)), wrap=False, check=False)
    lx += 0.18 + w_ + 0.35
text(s, PX + PW - 2.5, CY - 0.03, 2.5, 0.2, P("출구 탐색 시간, 초", S("med", 8.5, G2), a="r"), wrap=False, check=False)
rx, rw = cx(8) + 0.2, CR - cx(8) - 0.2
text(s, rx, 2.5, rw, 0.18, P("읽는 법", cap(8, G2)), wrap=False, check=False)
line(s, rx, 2.78, CR, 2.78, INK, 3.0)
text(s, rx, 2.92, rw, 1.6, [P("가장 느렸던 집단이 가장 많이 빨라졌다.", S("bold", 13, INK), ls=1.35, sa=6),
                           P("고령층 −53%, 외국인 −51%, 초행 승객 −50%. 큰 글자 높이와 한 가지 서체가 익숙함의 차이를 줄였다.", S("reg", 10.5, G1), ls=1.45)])
line(s, rx, 4.62, CR, 4.62, INK, 1.0)
text(s, rx, 4.76, rw, 1.5, [P("교통약자는 여전히 38.6초.", S("bold", 13, INK), ls=1.35, sa=6),
                           P("엘리베이터·교통약자 사인(S12)을 2차 집중 개선 대상으로 둔 이유다(P.13).", S("reg", 10.5, G1), ls=1.45)])

# ════════════════════════════════════════════════════════════════════
# 17 결과 표 — 시범 6개 역
# ════════════════════════════════════════════════════════════════════
s = body("시범 6개 역 모두에서 탐색 시간과 오탐색률이 함께 줄었다", "3.3", "PILOT RESULTS", 2, VER,
         notes="[레이아웃 02 본문 · 그리드 — 결과 표] 네이티브 표 — 묶음 머리(표 위 텍스트 + 1pt 룰 도형) + 열 머리 + 역 6행 + 평균 행. 숫자는 Archivo 우측 정렬, 평균 행 위 3pt 룰. 스팟은 평균 행의 핵심 변화율 하나. 역을 늘리면 행 높이 0.46in를 유지하고 각주를 한 줄로 줄이세요.")
foot(s, "주: 탐색 시간·오탐색률은 역별 평균, 평균 행은 6개 역 단순 평균. 오탐색률 = 개찰구 통과 후 첫 이동 방향이 목적 출구와 반대였던 비율\n출처: 아틀리에 직각 관찰 조사 — 설치 전 2025.03–04(n=612), 설치 후 2026.03–04(n=634) · 가람교통공사 승차 통계(2025)", w=span(11))
cols = [1.75, 1.55, 1.05, 0.95, 0.95, 1.0, 1.0, 1.0, 0.85, 0.85, 0.983]
rows_h = [0.5] + [0.46] * 6 + [0.56]
TBY = 2.86
tb = Table(s, ML, TBY, cols, rows_h)
data = [("중앙", "1·3호선 환승", 98, 248, 142, 52.6, 27.4, 31, 12), ("가람시청", "2·3호선 환승", 86, 214, 126, 46.0, 24.9, 28, 10),
        ("남부터미널", "1·4호선 환승", 74, 196, 118, 44.1, 24.0, 27, 11), ("서하", "2호선", 41, 118, 72, 31.2, 18.3, 19, 8),
        ("북문", "4호선", 36, 104, 64, 28.5, 16.8, 17, 7), ("은행나무공원", "3호선", 29, 96, 58, 28.0, 15.2, 16, 6)]
for c0, c1, lab in ((3, 4, "사인 수 (개)"), (5, 7, "출구 탐색 시간 (초)"), (8, 10, "오탐색률 (%)")):
    gx0 = ML + sum(cols[:c0]) + 0.1
    gx1 = ML + sum(cols[:c1 + 1]) - 0.06
    text(s, gx0, TBY - 0.34, gx1 - gx0, 0.22, P(lab, S("semi", 9, INK), a="r"), check=False)
    line(s, gx0, TBY - 0.08, gx1, TBY - 0.08, INK, 1.0)
heads = [("역", "l"), ("노선", "l"), ("일 이용객\n천 명", "r"), ("전", "r"), ("후", "r"), ("전", "r"), ("후", "r"), ("변화", "r"),
         ("전", "r"), ("후", "r"), ("변화 %p", "r")]
for c, (h, al) in enumerate(heads):
    tb.cell(0, c, P(h, S("med", 8.5, G2), a=al, ls=1.1), anchor="b", mb=0.05)
tb.hline(0, INK, 3.0)
F = lambda v: f"{v:.1f}"
for r, (nm, ln, rid, s0, s1_, t0, t1, e0, e1) in enumerate(data, 1):
    tb.cell(r, 0, P(nm, S("semi", 11.5, INK)))
    tb.cell(r, 1, P(ln, S("reg", 10, G1)))
    vals = [N(rid), N(s0), N(s1_), F(t0), F(t1), f"−{(1 - t1 / t0) * 100:.0f}%", N(e0), N(e1), f"−{e0 - e1}"]
    for k, v in enumerate(vals):
        c = k + 2
        bold = c in (7, 10)
        tb.cell(r, c, P(v, S("archivo-700" if bold else NUM, 11, INK if bold or c in (4, 6, 9) else G1), a="r"))
    tb.hline(r, G4, 0.5)
avg = ["", "", "364", "976", "580", "38.4", "21.1", "−45%", "23", "9", "−14"]
tb.cell(7, 0, P("6개 역", S("bold", 12, INK)))
tb.cell(7, 1, P("합계 · 평균", S("reg", 10, G1)))
for c in range(2, 11):
    key = c == 7
    tb.cell(7, c, P(avg[c], S(DISP, 15 if key else 12, VER if key else INK), a="r"))
tb.hline(6, INK, 3.0)
tb.hline(7, INK, 1.0)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 18 컬러 필드 — −45%
# ════════════════════════════════════════════════════════════════════
s = D.slide("04 빈 화면 · 페이퍼", notes="[레이아웃 04 빈 화면 · 페이퍼 — 컬러 필드] 배경 전체를 스팟 색 단색으로 바꾼 임팩트 장(슬라이드 배경 서식). 거대 숫자 250pt 잉크, 하단 3pt 룰 아래 무엇을·전후·측정 3칸. 덱에서 한두 번만 쓰고, 다음 장은 반드시 페이퍼로 돌아갑니다.")
bg(s, VER)
kicker(s, "3.4", "RESULT", INK, lab_c=INK)
tracker(s, 2, INK, dim=G1)
text(s, ML - 0.14, 0.8, 12.6, 4.4, P("−45%", S(DISP, 282, INK, spc=-12), ls=0.9), wrap=False, check=False, name="giant-number")
line(s, ML, 5.12, CR, 5.12, INK, 3.0)
cols18 = [(0, 4, "WHAT", [P("출구를 찾는 데 걸린 시간", S("bold", 16, INK), ls=1.25), P("시범 6개 역 평균", S("reg", 11, INK), ls=1.4)]),
          (4, 4, "BEFORE → AFTER", [P("38.4초 → 21.1초", S(DISP, 26, INK, spc=-0.5))]),
          (8, 4, "MEASURED", [P("설치 전  2025.03–04 · n=612", S("reg", 11, INK), ls=1.45), P("설치 후  2026.03–04 · n=634", S("reg", 11, INK), ls=1.45)])]
for c, n, k, paras in cols18:
    text(s, cx(c), 5.26, span(n), 0.18, P(k, cap(8, INK, CAPS, 1.2)), wrap=False, check=False)
    text(s, cx(c), 5.52, span(n), 0.8, paras)

# ════════════════════════════════════════════════════════════════════
# 19 타임라인 로드맵 (날짜 비례)
# ════════════════════════════════════════════════════════════════════
s = body("2028년 말까지 68개 역 전체를 12종 체계로 바꾼다", "3.5", "ROADMAP", 2, VER,
         src="주: 축은 실제 날짜 비례(2024.01–2028.12). 1단계 = 우선 4종(S01·S03·S04·S05) 68개 역, 2단계 = 나머지 8종\n출처: 가람교통공사 사인 개선 사업계획(2026.11 개정)",
         notes="[레이아웃 02 본문 · 그리드 — 날짜 비례 타임라인] 3pt 축, 0.2in 정사각 마일스톤, 라벨은 위·아래 번갈아 배치. 현재 시점 하나만 스팟 정사각형 + 아래를 가리키는 사인 화살표(시그니처) + 거대 NOW. 가로 위치 = 축 시작 + (경과 개월 ÷ 60) × 축 길이로 계산해 옮기세요. 아래 막대는 단계 기간(완료 회색·진행 잉크·예정 외곽선).")
AX0, AX1, AY = ML, CR, 4.62
mx = lambda m: AX0 + (AX1 - AX0) * m / 60
line(s, AX0, AY, AX1, AY, INK, 3.0)
py_ph = 6.22
for yr in range(6):
    xx = mx(yr * 12)
    line(s, xx, AY - 0.06, xx, AY + 0.06, INK, 1.0)
    line(s, xx, py_ph - 0.3, xx, py_ph + 0.16, G3, 0.5)
    if yr < 5:
        text(s, xx + 0.05, py_ph - 0.3, 0.8, 0.18, P(str(2024 + yr), S(CAPS, 8, G2, spc=0.6)), wrap=False, check=False)
ms = [(2, "2024.03", "현장 조사 착수\n24개 역 · 1,240명", "up"), (13, "2025.02", "12종 체계 확정", "dn"),
      (20, "2025.09", "시범 6개 역\n설치 완료", "up"), (27, "2026.04", "효과 측정\n탐색 시간 −45%", "dn"),
      (47, "2027.12", "1단계 완료\n우선 4종 · 68개 역", "dn"), (59, "2028.12", "2단계 완료\n12종 · 68개 역", "up")]
for m, dt, lab, pos in ms:
    xx = mx(m)
    box(s, xx - 0.1, AY - 0.1, 0.2, 0.2, fill=INK)
    right = m > 55
    al = "r" if right else "l"
    bx = xx - 1.75 if right else xx - 0.1
    if pos == "up":
        line(s, xx, AY - 0.1, xx, AY - 0.5, INK, 0.75)
        text(s, bx, AY - 1.34, 1.85, 0.2, P(dt, S(DISP, 9, INK), a=al), wrap=False, check=False)
        text(s, bx, AY - 1.1, 1.85, 0.56, P(lab, S("semi", 10.5, INK), a=al, ls=1.25), check=False, anchor="b")
    else:
        line(s, xx, AY + 0.1, xx, AY + 0.42, INK, 0.75)
        text(s, bx, AY + 0.46, 1.85, 0.2, P(dt, S(DISP, 9, INK), a=al), wrap=False, check=False)
        text(s, bx, AY + 0.7, 1.85, 0.56, P(lab, S("semi", 10.5, INK), a=al, ls=1.25), check=False)
mnow = 39
xn = mx(mnow)
box(s, xn - 0.14, AY - 0.14, 0.28, 0.28, fill=VER, name="now-marker")
sign_arrow(s, xn - 0.15, AY - 0.52, 0.3, VER, rot=90)
text(s, xn - 0.1, 2.38, 3.5, 1.3, P("NOW", S(DISP, 80, VER, spc=-2), ls=0.9), wrap=False, check=False)
text(s, xn - 0.1 + 0.02, 3.6, 2.6, 0.42, [P("2027.04 — 1단계 진행 중", S("semi", 10.5, INK), ls=1.25),
                                          P("우선 4종, 68개 역 중 31곳 설치", S("reg", 9.5, G1), ls=1.3)], check=False)
phases = [(2, 14, "리서치", "done"), (14, 28, "설계 · 시범", "done"), (33, 48, "1단계 확산", "now"), (48, 60, "2단계 확산", "next")]
for a_, b_, lab, st in phases:
    x1, x2 = mx(a_), mx(b_) - 0.04
    if st == "done":
        box(s, x1, py_ph, x2 - x1, 0.16, fill=G3)
    elif st == "now":
        box(s, x1, py_ph, x2 - x1, 0.16, fill=INK)
    else:
        box(s, x1, py_ph, x2 - x1, 0.16, fill=PAPER, line=INK, lw=0.75)
    text(s, x1, py_ph + 0.22, x2 - x1, 0.2, P(lab, S("semi" if st == "now" else "reg", 9, INK if st != "done" else G2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 도넛 — 예산
# ════════════════════════════════════════════════════════════════════
s = body("총사업비 184억 원 중 디자인·연구는 15%, 그 15%가 사인 3,944개를 덜어냈다", "3.6", "BUDGET", 2, VER,
         src="주: 2024–2028 총사업비(부가세 별도), 비율은 반올림. 개당 평균 제작비 = 제작비 107억 원 ÷ 신규 사인 5,984개 = 178.8만 원\n출처: 가람교통공사 사인 개선 사업계획(2026.11 개정), 아틀리에 직각 추정",
         notes="[레이아웃 02 본문 · 그리드 — 도넛 + 계산 행] 네이티브 도넛(조각 3개 이하), 스팟은 메시지가 걸린 조각 하나. 조각 라벨과 가운데 합계는 도형이므로 값을 바꾸면 각도(시작 12시, 시계 방향)에 맞춰 옮기세요. 오른쪽 계산 행은 위→아래로 실제 계산이 이어져야 합니다.")
bud = [("디자인·연구", 27, VER), ("설치", 50, G3), ("제작", 107, INK)]
tot = sum(b[1] for b in bud)
DX, DY, DS = ML + 1.25, 2.5, 4.0
cd = CategoryChartData()
cd.categories = [b[0] for b in bud]
cd.add_series("예산(억 원)", [b[1] for b in bud])
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd)
ch = gf.chart
DPL = (0.06, 0.06, 0.88, 0.88)
chart_base(ch, 9, G2, plot_layout=DPL)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "62")
fa = dn.find(qn("c:firstSliceAng"))
if fa is None:
    fa = etree.Element(qn("c:firstSliceAng"))
    hs.addprevious(fa)
fa.set("val", "0")
sr = ch.plots[0].series[0]
for i, (_, _, col) in enumerate(bud):
    pt = sr.points[i]
    fill_of(pt.format, col, line=PAPER, lw=2.0)
chart_fonts(ch)
ccx, ccy = DX + DS / 2, DY + DS / 2
R = DS * DPL[2] / 2
text(s, ccx - 1.2, ccy - 0.42, 2.4, 0.6, P("184억", S(DISP, 34, INK, spc=-1), a="c"), check=False)
text(s, ccx - 1.2, ccy + 0.2, 2.4, 0.2, P("원 · 2024–2028", S("med", 8.5, G2), a="c"), wrap=False, check=False)
acc = 0
for nm, v, col in bud:
    mid = (acc + v / 2) / tot * 2 * math.pi
    acc += v
    lx_, ly_ = ccx + (R + 0.18) * math.sin(mid), ccy - (R + 0.18) * math.cos(mid)
    right = math.sin(mid) >= 0
    bx = lx_ if right else lx_ - 1.6
    al = "l" if right else "r"
    text(s, bx, ly_ - 0.24, 1.6, 0.48, [P(nm, S("semi", 10, VER if col == VER else INK), a=al, ls=1.2),
                                       P(f"{v}억 · {v / tot * 100:.0f}%", S(NUM, 9, VER if col == VER else G1), a=al, ls=1.2)], check=False)
rx, rw = cx(7), CR - cx(7)
text(s, rx, 2.5, rw, 0.18, P("덜어낸 사인 계산", cap(8, G2)), wrap=False, check=False)
calc = [("기존 방식으로 교체", "역당 146개 × 68개 역", "9,928", "개", INK, 1.0),
        ("12종 체계", "역당 88개 × 68개 역", "5,984", "개", INK, 1.0),
        ("덜어낸 사인", "9,928 − 5,984", "3,944", "개", VER, 3.0),
        ("제작비로 환산", "개당 178.8만 원 기준 — 27억 원의 2.6배", "70.5", "억 원", INK, 1.0)]
yy = 2.78
for i, (a_, b_, v, u, col, lw_) in enumerate(calc):
    line(s, rx, yy, CR, yy, INK, 3.0 if i == 0 else lw_)
    text(s, rx, yy + 0.16, rw - 2.3, 0.26, P(a_, S("bold", 12.5, INK)), check=False)
    text(s, rx, yy + 0.46, rw - 2.3, 0.24, P(b_, S("reg", 9.5, G1)), check=False)
    text(s, CR - 2.3, yy + 0.06, 2.3, 0.62, P([(v, S(DISP, 30, col, spc=-0.8)), (" " + u, S("bold", 11, col))], a="r"), check=False)
    yy += 0.86

# ════════════════════════════════════════════════════════════════════
# 21 마무리 · 콜로폰
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[레이아웃 05 임팩트 · 잉크 — 마무리 포스터] 슬라이드 배경을 블루 단색으로 바꾼 마무리. 시그니처 모티프의 마지막 변주로, 표지(버밀리언 ↗)와 짝을 이루는 페이퍼색 ↑ 화살표와 0.4in 모듈 격자(페이퍼 18% 투명, 원점 = 화살표 촉)를 깝니다. 제목·부제·콜로폰은 텍스트 상자이며 결론 문장과 연락처만 바꿔 쓰세요.")
bg(s, BLU)
CAS, CCX, CCY, CROT = 8.4, 10.15, 5.25, 270
ctx, cty = arrow_tip(CCX, CCY, CAS, CROT)
grid_field(s, 0, 0.66, D.W, D.H, 0.4, PAPER, 0.18, ox=ctx, oy=cty)
sign_arrow(s, CCX - CAS / 2, CCY - CAS / 2, CAS, PAPER, rot=CROT)
text(s, ML, 1.0, span(6), 4.4, P("그리드는\n승객과의\n약속이다", S(DISP, 92, PAPER, spc=-2.5), ls=0.92), name="title")
text(s, ML, 5.45, span(5), 0.66, P("질문을 받겠습니다.\n한서윤 — hello@jikgak.example", S("med", 14, PAPER), ls=1.32))
BLU_T = "B6C6F0"
line(s, ML, 6.3, 5.6, 6.3, PAPER, 1.0)
colo = [(ML, 1.8, "TYPE", "Archivo Black\nPretendard"), (2.62, 1.15, "GRID", "12열\n거터 0.2in"),
        (3.85, 1.75, "COLOUR", "F2F0EB · 111111\nFF4A1C · 0047FF")]
for x_, w_, k, v in colo:
    text(s, x_, 6.4, w_, 0.18, P(k, cap(7.5, BLU_T, CAPS, 1.4)), wrap=False, check=False)
    text(s, x_, 6.6, w_, 0.42, P(v, S("semi", 10, PAPER), ls=1.25), check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
NAMES = ["cover", "contents", "statement", "section-divider", "big-number-crop", "scatter-annotated", "pull-quote-trace",
         "section-divider-02", "sign-anatomy", "hierarchy-tiers", "type-specimen-ink", "before-after", "matrix-2x2",
         "section-divider-03", "hero-line-chart", "column-chart", "results-table", "colour-field-number", "timeline-roadmap",
         "donut-budget", "closing-poster"]
out = os.path.join(HERE, "template.pptx")
D.save(out)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
print("saved", out, "slides:", len(D.prs.slides), "names:", len(NAMES))
print("\n".join(WARN) if WARN else "no overflow warnings")
