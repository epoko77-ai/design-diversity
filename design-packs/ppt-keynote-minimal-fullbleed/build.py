# -*- coding: utf-8 -*-
"""ppt-keynote-minimal-fullbleed — renewal v5 네이티브 템플릿 (20장).
장르: 제품 런칭 키노트. 가상 회사 '솔렌(Solen)'의 S3 칩 · 솔렌 북 · 온디바이스 AI '필드' 발표.
실행: python3 build.py  → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.chart.data import XyChartData
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────
BLK, INK, WHT, MUT, ACC = "000000", "1D1D1F", "FFFFFF", "86868B", "0071E3"
# 회색 계열 단계
SURF, LINE_W, RULE_W = "F5F5F7", "D2D2D7", "E8E8ED"      # 흰 무대: 면 · 헤어라인/중립 막대 · 표 행 구분
DIM, HAIR, PLATE, PLATE2, DEEP = "6E6E73", "424245", "2C2C2E", "3A3A3C", "161617"  # 검정 무대
# 블루 계열 단계 (0071E3의 틴트/셰이드)
ACC_LT, ACC_DP, ACC_DD = "2997FF", "0058B0", "00284F"

THEME = {
    "name": "Keynote Minimal Fullbleed",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": BLK, "lt2": SURF, "accent1": ACC, "accent2": MUT,
               "accent3": LINE_W, "accent4": ACC_LT, "accent5": HAIR, "accent6": ACC_DP,
               "hlink": ACC, "folHlink": MUT},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 캔버스 · 안전 영역 ───────────────────────────────────────────────
W, H = 13.333, 7.5
ML = 1.0                 # 좌우 안전 여백
CR = W - ML              # 12.333
CW = CR - ML             # 11.333
FOOT_Y = 6.74            # 법적 고지·각주
EVENT = "솔렌 이벤트 2027"

# ── 타입 스케일 (Helvetica Neue / SF Pro → Pretendard) ────────────────
T_HEAD = S("semi", 40, INK, spc=-0.8)
T_HEAD_D = S("semi", 40, WHT, spc=-0.8)
T_SUB = S("reg", 20, MUT)
T_FOOT = S("reg", 9, MUT)
T_FOOT_D = S("reg", 9, DIM)

D = Deck(THEME)
D.prs.core_properties.title = "Keynote 미니멀 풀블리드 — 제품 런칭 키노트 템플릿"
D.prs.core_properties.author = "design-diversity"
L_STAGE, L_HEAD_D, L_SECTION, L_HEAD_W, L_BLANK = (
    "01 무대 · 표지", "02 헤드라인 · 블랙", "03 섹션 · 풀블리드", "04 헤드라인 · 화이트", "05 빈 무대 · 블랙")
D.keep_layouts({0: L_STAGE, 1: L_HEAD_D, 8: L_SECTION, 5: L_HEAD_W, 6: L_BLANK})

for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1800")


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def _center(ph):
    lvl = ph._element.find(".//" + qn("a:lvl1pPr"))
    if lvl is not None:
        lvl.set("algn", "ctr")


bg(D.prs.slide_master, WHT)
for nm in (L_STAGE, L_HEAD_D, L_SECTION, L_BLANK):
    bg(D.layouts[nm], BLK)
bg(D.layouts[L_HEAD_W], WHT)

lo = D.layouts[L_STAGE]
t = _ph(lo, PP_PLACEHOLDER.CENTER_TITLE)[0]
style_placeholder(t, ML, 1.4, CW, 1.8, 96, "semi", WHT, spc=-2.6, ls=1.0, anchor="b", prompt="이벤트 제목 한 줄")
_center(t)
t = _ph(lo, PP_PLACEHOLDER.SUBTITLE)[0]
style_placeholder(t, ML, 3.3, CW, 0.5, 22, "reg", MUT, ls=1.2, prompt="발표 제품 · 날짜")
_center(t)

lo = D.layouts[L_HEAD_D]
for p in _ph(lo, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY):
    p._element.getparent().remove(p._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.8, CW, 1.35, 40, "semi", WHT, spc=-0.8, ls=1.08,
                  prompt="한 문장 헤드라인 (최대 2줄)")
lo = D.layouts[L_HEAD_W]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.8, CW, 1.35, 40, "semi", INK, spc=-0.8, ls=1.08,
                  prompt="한 문장 헤드라인 (최대 2줄)")

lo = D.layouts[L_SECTION]
pic = _ph(lo, PP_PLACEHOLDER.PICTURE)[0]
style_placeholder(pic, 0, 0, W, H, 14, "reg", DIM, anchor="m", prompt="풀블리드 사진 — 아이콘을 눌러 삽입 (선택)")
_center(pic)
spTree = lo.shapes._spTree
spTree.remove(pic._element)
spTree.insert(2, pic._element)           # 맨 뒤로
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 4.7, 7.2, 1.9, 120, "semi", WHT, spc=-3.5, ls=1.0,
                  anchor="b", prompt="한 단어")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 4.3, 6.5, 0.36, 16, "med", MUT, ls=1.1,
                  prompt="01  —  섹션 한 줄 설명")

sc = D.scratch()
for lname, col in ((L_HEAD_D, DIM), (L_HEAD_W, MUT)):
    D.move_to_layout(text(sc, CR - 3.6, 6.97, 3.0, 0.2, P(EVENT, S("reg", 9, col), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.45, 6.97, 0.45, 0.2, S("reg", 9, col)), lname)


# ── 공용 헬퍼 ─────────────────────────────────────────────────────────
def head(s, paras, dark=False, w=CW, h=1.35):
    para = paras if isinstance(paras, dict) else P(paras, T_HEAD_D if dark else T_HEAD, ls=1.08)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, w, h, label="title")


def foot(s, txt, dark=False, w=8.4):
    text(s, ML, FOOT_Y, w, 0.42, P(txt, T_FOOT_D if dark else T_FOOT, ls=1.25))


def dot(s, cx, cy, d, color):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=color, shape="oval")


def shp(s, kind, x, y, w, h, fill=None, line=None, lw=0.75, adj=None, rot=0):
    sh = s.shapes.add_shape(kind, E(x), E(y), E(w), E(h))
    _strip_style(sh)
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(lw)
    else:
        sh.line.fill.background()
    if adj:
        for i, v in enumerate(adj):
            sh.adjustments[i] = v
    if rot:
        sh.rotation = rot
    return sh


def poly(s, pts, fill=None, grad=None, angle=90, line=None, lw=0.75, alpha=None, line_a=None):
    """임의 다각형(네이티브 자유형). pts = [(x, y), ...] in."""
    fb = s.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in pts[1:]], close=True)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    if grad:
        set_fill(sh, grad=grad, angle=angle)
    elif fill:
        set_fill(sh, color=fill, alpha=alpha)
    else:
        set_fill(sh)
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(lw)
        if line_a is not None:
            line_alpha(sh, line_a)
    else:
        sh.line.fill.background()
    return sh


def glow(s, cx, cy, w, h, color, a0=0.6, amid=None, edge=0.7, path="circle"):
    """원형 그라디언트 빛(가장자리 투명). 사진 대신 쓰는 추상 광원.
    path='circle'은 정원(외접원 기준)이라 정사각 상자에 쓰고, 납작한 타원 빛은 path='shape'(외곽선 기준)로."""
    sh = box(s, cx - w / 2, cy - h / 2, w, h, shape="oval")
    stops = [(0, color, a0)]
    if amid is not None:
        stops.append((edge * 0.45, color, amid))
    stops.append((edge, color, 0.0))
    stops.append((1, color, 0.0))
    set_fill(sh, grad=stops, kind="circle")
    if path != "circle":
        sh._element.spPr.find(qn("a:gradFill")).find(qn("a:path")).set("path", path)
    return sh


def bignum(s, x, y, w, h, num, unit, color, nsz=220, usz=72, ufont="semi", ls=0.92):
    text(s, x, y, w, h, P([(num, S("bold", nsz, color, spc=-nsz * 0.035)), (unit, S(ufont, usz, color, spc=-1))], ls=ls),
         check=False, wrap=False)


def mark(s):
    return len(s.shapes._spTree)


def send_back(s, start):
    """start 이후에 그린 도형들을 플레이스홀더 뒤(맨 뒤)로 보낸다 — 비주얼이 제목을 덮지 않게."""
    tree = s.shapes._spTree
    els = list(tree)[start:]
    for i, el in enumerate(els):
        tree.remove(el)
        tree.insert(2 + i, el)


def pt_numfmt(dlab, fmt):
    """점 수준 데이터 라벨에 서식 코드를 명시(점 라벨은 계열 서식을 상속하지 않음)."""
    dLbl = dlab._get_or_add_dLbl()
    nf = dLbl.find(qn("c:numFmt"))
    if nf is None:
        nf = etree.Element(qn("c:numFmt"))
        anchor = None
        for tg in ("c:idx", "c:layout", "c:tx"):
            e = dLbl.find(qn(tg))
            if e is not None:
                anchor = e
        anchor.addnext(nf)
    nf.set("formatCode", fmt)
    nf.set("sourceLinked", "0")


def no_pic(s):
    for ph in list(s.placeholders):
        if ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
            ph._element.getparent().remove(ph._element)


def _path(sh, path="shape"):
    sh._element.spPr.find(qn("a:gradFill")).find(qn("a:path")).set("path", path)


# ── 시그니처 모티프: '빛의 고리(Light Ring)' ─────────────────────────────
# 검은 원판 + 1.25pt 블루 테두리 + 안쪽 0.34in 림 그라디언트 + 바깥 대기광 + 헤어라인 동심원.
# 표지(지평선으로 떠오름) · 간지 3장(칩을 감싸는 고리 / 기기가 가로지르는 고리 / 퍼지는 파문)
# · 성능 곡선 끝점의 섬광 · 가격(은빛 지평선) · 뒤표지(완성된 고리)에 변주해 반복한다.
TONES = {"blue": dict(atm=ACC, hi=ACC_LT, rim=ACC_LT, band=("000F1F", ACC_DD, ACC_DP), halo=ACC_LT),
         "silver": dict(atm=WHT, hi=WHT, rim=SURF, band=(DEEP, HAIR, MUT), halo=WHT)}
HALO_A = (0.34, 0.22, 0.14, 0.09, 0.06, 0.04)


def ring(s, cx, cy, r, st=1.0, atm=2.4, halos=(0.32, 0.8, 1.5), tone="blue", band=0.34, rim_w=1.25):
    T = TONES[tone]
    R = r + atm
    a = box(s, cx - R, cy - R, 2 * R, 2 * R, shape="oval")
    k = r / R
    set_fill(a, grad=[(0, T["atm"], 0), (k * 0.985, T["atm"], 0), (k, T["hi"], 0.52 * st),
                      (k + (1 - k) * 0.12, T["atm"], 0.26 * st), (k + (1 - k) * 0.42, T["atm"], 0.08 * st),
                      (1, T["atm"], 0)], kind="circle")
    _path(a)
    for i, dr in enumerate(halos):
        c = box(s, cx - r - dr, cy - r - dr, 2 * (r + dr), 2 * (r + dr), shape="oval", line=T["halo"], lw=0.75)
        line_alpha(c, HALO_A[min(i, len(HALO_A) - 1)] * st)
    d = box(s, cx - r, cy - r, 2 * r, 2 * r, shape="oval", line=T["rim"], lw=rim_w)
    b = min(band / r, 0.4)
    c1, c2, c3 = T["band"]
    set_fill(d, grad=[(0, BLK), (1 - b, BLK), (1 - b * 0.45, c1), (1 - b * 0.12, c2), (1, c3)], kind="circle")
    _path(d)
    line_alpha(d, 0.9 * st)
    return d


def flare(s, x, y, rot=0, st=1.0, tone="blue", scale=1.0):
    """고리 테두리 위의 섬광 — 접선 방향으로 납작한 빛 3겹."""
    hi = ACC_LT if tone == "blue" else WHT
    for (w_, h_, col, a0) in ((7.5, 1.2, hi, 0.42), (3.4, 0.3, WHT, 0.8), (1.3, 0.07, WHT, 1.0)):
        g = glow(s, x, y, w_ * scale, h_ * scale, col, a0=a0 * st, amid=a0 * st * 0.3, edge=0.98, path="shape")
        if rot:
            g.rotation = rot


def section(nm_kicker, word, notes):
    s = D.slide(L_SECTION, notes)
    no_pic(s)
    fill_tf(s.shapes.title.text_frame, P(word, S("semi", 120, WHT, spc=-3.5), ls=1.0))
    fill_tf(s.placeholders[[p.placeholder_format.idx for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]].text_frame,
            P(nm_kicker, S("med", 16, MUT)))
    return s


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 검정 무대 + 지평선 원호
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[01 무대 · 표지] 시그니처 '빛의 고리'가 지평선으로 떠오르는 장면입니다. 반지름 9in 원판(검정 + 블루 림) · 바깥 대기광 · 헤어라인 동심원 5개 · 꼭대기 섬광(납작한 빛 3겹)과 하늘빛 타원으로 화면 아래 3/4을 채웁니다. 제목(96pt)·부제는 레이아웃 플레이스홀더라 글만 바꾸면 됩니다. 제목은 한 줄, 10자 안팎. 비주얼 도형은 모두 플레이스홀더 뒤에 있습니다.")
m0 = mark(s)
APX = 4.5                                   # 지평선 꼭대기 y
glow(s, W / 2, APX, 15.5, 6.6, ACC, a0=0.36, amid=0.12, edge=0.98, path="shape")
ring(s, W / 2, APX + 9.0, 9.0, atm=3.0, halos=(0.32, 0.8, 1.5, 2.5, 3.8))
flare(s, W / 2, APX)
send_back(s, m0)
fill_tf(s.shapes.title.text_frame, P("새로운 솔렌 북.", S("semi", 96, WHT, spc=-2.6), a="c", ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("S3  ·  솔렌OS 5  ·  필드", S("reg", 22, MUT), a="c"))
text(s, ML, 0.95, CW, 0.3, P("SOLEN EVENT  ·  2027.03.17  ·  SEOUL", S("semi", 12, MUT, spc=3.2), a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 오프닝 빅 넘버
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[05 빈 무대 · 빅 넘버] 숫자 하나로 시작하는 오프닝 쇼피스. 숫자는 Pretendard Bold 360pt로 화면 폭의 3/4을 채우고, 단위는 110pt, 맥락 한 줄 30pt, 위 영문 라벨 11pt(자간 넓은 대문자), 각주 9pt — 크기 대비가 이 장의 전부입니다. 숫자를 바꾸면 각주(기준 시점·집계 방식)와 다음 장 차트의 끝값도 같은 값으로 고칩니다. 세 자리를 넘으면 숫자를 300pt로 줄입니다.")
text(s, ML, 0.85, 8.0, 0.3, P("MONTHLY ACTIVE USERS  ·  2027.02", S("semi", 11, DIM, spc=3.2)), wrap=False, check=False)
bignum(s, ML - 0.2, 0.95, 11.9, 4.9, "480", "만", WHT, nsz=360, usz=110)
text(s, ML, 5.55, 9.5, 0.6, P("명이 매달 솔렌 북을 연다.", S("reg", 30, WHT, spc=-0.4)))
foot(s, "월간 활성 사용자(MAU), 2027년 2월 기준. 출처: 솔렌 내부 집계.", dark=True)

# ════════════════════════════════════════════════════════════════════
# 03 단일 라인 차트 — 사용자 추이
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 단일 라인] 선은 하나만, 2.5pt 잉크. 마지막 점만 블루 마커와 블루 라벨로 강조합니다. 네이티브 차트이므로 우클릭 > 데이터 편집으로 값을 바꾸고, 헤드라인의 배수(480÷40=12)도 함께 고칩니다.")
head(s, "4년 만에 12배.")
text(s, ML, 1.62, 8, 0.4, P("2023년 2월 40만 명에서 2027년 2월 480만 명으로.", T_SUB))
cd = CategoryChartData()
cd.categories = ["2023.2", "2024.2", "2025.2", "2026.2", "2027.2"]
users = [40, 110, 210, 330, 480]
cd.add_series("월간 활성 사용자(만 명)", users)
CX, CY, CWd, CHh = ML, 2.45, CW, 4.05
PL = (0.04, 0.12, 0.92, 0.74)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 14, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 520, 0
axis_style(ch.category_axis, MUT, 14, line=LINE_W, lw=0.75)
ser = ch.plots[0].series[0]
ser.smooth = False
ser.format.line.color.rgb = rgb(INK)
ser.format.line.width = Pt(2.5)
ser.marker.style = XL_MARKER_STYLE.CIRCLE
ser.marker.size = 7
ser.marker.format.fill.solid()
ser.marker.format.fill.fore_color.rgb = rgb(INK)
ser.marker.format.line.color.rgb = rgb(WHT)
lp = ser.points[4]
lp.marker.style = XL_MARKER_STYLE.CIRCLE
lp.marker.size = 13
lp.marker.format.fill.solid()
lp.marker.format.fill.fore_color.rgb = rgb(ACC)
lp.marker.format.line.color.rgb = rgb(WHT)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0"만"', False
dl.position = XL_LABEL_POSITION.ABOVE
dl.font.size, dl.font.color.rgb = Pt(18), rgb(INK)
pdl = ser.points[4].data_label
pdl.font.size, pdl.font.bold, pdl.font.color.rgb = Pt(26), True, rgb(ACC)
pdl.position = XL_LABEL_POSITION.ABOVE
pt_numfmt(pdl, '0"만"')
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch)
foot(s, "매년 2월 월간 활성 사용자(MAU), 단위 만 명. 출처: 솔렌 내부 집계.")

# ════════════════════════════════════════════════════════════════════
# 04 아젠다
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 아젠다] 왼쪽 헤드라인, 오른쪽에 큰 단어 3개. 항목은 3개가 상한이며 넘치면 두 장으로 나눕니다. 단어는 54pt SemiBold, 설명은 18pt 회색 한 줄, 번호는 오른쪽 끝 회색.")
tt = s.shapes.title
tt.left, tt.top, tt.width, tt.height = E(ML), E(0.8), E(4.6), E(1.55)
head(s, "오늘 이야기할\n세 가지.", w=4.6, h=1.55)
items = [("01", "S3", "3나노 2세대 공정의 새 칩"), ("02", "솔렌 북", "11.3mm, 동영상 재생 24시간"), ("03", "필드", "기기 안에서 끝나는 AI")]
RX, RH, RY = 6.2, 1.72, 0.95
for i, (n, w_, d_) in enumerate(items):
    y = RY + i * RH
    line(s, RX, y, CR, y, LINE_W, 0.75)
    text(s, RX, y + 0.28, 5.0, 1.0, P(w_, S("semi", 54, INK, spc=-1.2), ls=1.0), check=False)
    text(s, RX, y + 1.18, 5.0, 0.36, P(d_, S("reg", 18, MUT)))
    text(s, CR - 1.0, y + 0.34, 1.0, 0.3, P(n, S("reg", 16, MUT), a="r"), wrap=False, check=False)
line(s, RX, RY + 3 * RH, CR, RY + 3 * RH, LINE_W, 0.75)

# ════════════════════════════════════════════════════════════════════
# 05 섹션 01 — 칩 히어로
# ════════════════════════════════════════════════════════════════════
s = section("01  —  새 칩", "S3", "[03 섹션 · 풀블리드] 검정 무대 왼쪽 아래에 한 단어(120pt), 위에 회색 키커. 오른쪽은 시그니처 '빛의 고리'(반지름 3.05in)가 칩을 감싸는 장면입니다: 고리 · 대기광 · 동심원 5개 · 왼쪽 위 테두리의 섬광(접선 방향 315° 회전) · 고리 안 블루 광원 위 칩 패키지. 모두 네이티브 도형입니다. 사진을 쓰려면 슬라이드 레이아웃을 '다시 설정'해 풀블리드 그림 개체 틀을 되살린 뒤 비주얼 도형을 지웁니다.")
m0 = mark(s)
cx_, cy_ = 9.15, 3.75
RR = 3.05
ring(s, cx_, cy_, RR, atm=2.4, halos=(0.3, 0.75, 1.4, 2.3, 3.5))
flare(s, cx_ - RR * 0.7071, cy_ - RR * 0.7071, rot=315, scale=0.8)
glow(s, cx_, cy_, 5.6, 5.6, ACC, a0=0.46, amid=0.16, edge=0.7)
PK = 3.1
# 핀(패키지 가장자리 접점)
for k in range(16):
    off = -PK / 2 + 0.2 + k * (PK - 0.4) / 15
    for (x0, y0, w0, h0) in ((cx_ + off - 0.025, cy_ - PK / 2 - 0.13, 0.05, 0.11), (cx_ + off - 0.025, cy_ + PK / 2 + 0.02, 0.05, 0.11),
                             (cx_ - PK / 2 - 0.13, cy_ + off - 0.025, 0.11, 0.05), (cx_ + PK / 2 + 0.02, cy_ + off - 0.025, 0.11, 0.05)):
        box(s, x0, y0, w0, h0, fill=DIM)
pk = box(s, cx_ - PK / 2, cy_ - PK / 2, PK, PK, line=HAIR, lw=1.0)
set_fill(pk, grad=[(0, PLATE2), (0.5, PLATE), (1, DEEP)], angle=45)
DIE = 2.15
die = box(s, cx_ - DIE / 2, cy_ - DIE / 2, DIE, DIE, line="48484A", lw=0.75)
set_fill(die, grad=[(0, "202022"), (1, BLK)], angle=45)
hl = line(s, cx_ - PK / 2 + 0.02, cy_ - PK / 2 + 0.02, cx_ + PK / 2 - 0.02, cy_ - PK / 2 + 0.02, WHT, 0.75)
line_alpha(hl, 0.35)
text(s, cx_ - 1.0, cy_ - 0.14, 2.0, 0.3, P("SOLEN", S("semi", 13, DIM, spc=5), a="c"), wrap=False, check=False)
send_back(s, m0)

# ════════════════════════════════════════════════════════════════════
# 06 칩 구성도 — 다이 + 지시선
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_D, notes="[02 헤드라인 · 블랙 — 구성도] 가운데 다이(개념도)와 좌우 지시선 라벨. 지시선은 1pt 헤어라인 + 끝점 작은 원(화살촉 없음). 블루는 강조할 블록 하나(여기서는 뉴럴 엔진)에만 씁니다. 블록 수를 바꾸면 라벨 숫자도 함께 고칩니다.")
head(s, "280억 개의 트랜지스터를 한 장에.", dark=True)
DX, DY, DS = 4.72, 2.3, 3.9
die = box(s, DX, DY, DS, DS, line=HAIR, lw=1.0)
set_fill(die, grad=[(0, PLATE), (1, DEEP)], angle=45)
pad, g = 0.16, 0.1
x0, y0, inner = DX + pad, DY + pad, DS - 2 * pad
LWc, RWc = 1.6, inner - 1.6 - g
TH, MH, BH = 1.85, 0.38, inner - 1.85 - 0.38 - 2 * g


def cells(x, y, w, h, cols, rows, fill, ln="48484A", ip=0.08, cg=0.06, alpha=None):
    box(s, x, y, w, h, fill=DEEP, line=ln, lw=0.5)
    cw_ = (w - 2 * ip - (cols - 1) * cg) / cols
    chh = (h - 2 * ip - (rows - 1) * cg) / rows
    for r in range(rows):
        for c in range(cols):
            b = box(s, x + ip + c * (cw_ + cg), y + ip + r * (chh + cg), cw_, chh, fill=fill)
            if alpha:
                set_fill(b, color=fill, alpha=alpha)


cells(x0, y0, LWc, TH, 2, 3, PLATE2)                         # 성능 코어 6
cells(x0 + LWc + g, y0, RWc, TH, 4, 3, PLATE)                 # GPU 12
my = y0 + TH + g
mem = box(s, x0, my, inner, MH, fill=DEEP, line="48484A", lw=0.5)  # 통합 메모리 인터페이스
for k in range(30):
    xx = x0 + 0.1 + k * (inner - 0.2) / 29
    ln_ = line(s, xx, my + 0.08, xx, my + MH - 0.08, DIM, 0.75)
by = my + MH + g
cells(x0, by, 0.95, BH, 2, 2, PLATE2)                         # 효율 코어 4
box(s, x0 + 1.05, by, LWc - 1.05, BH * 0.48, fill=PLATE, line="48484A", lw=0.5)
box(s, x0 + 1.05, by + BH * 0.52, LWc - 1.05, BH * 0.48, fill=PLATE, line="48484A", lw=0.5)
cells(x0 + LWc + g, by, RWc, BH, 5, 4, ACC, ln=ACC_DP)       # 뉴럴 엔진 20
LX2, RX1 = 4.4, 8.95


def lead_label(side, y, title, sub, tcol=WHT, ax=None, dcol=None):
    dcol = dcol or MUT
    if side == "L":
        line(s, LX2, y, ax, y, DIM, 1.0)
        dot(s, ax, y, 0.08, dcol)
        text(s, ML, y - 0.43, LX2 - ML - 0.15, 0.48, P(title, S("semi", 24, tcol, spc=-0.4), a="r"), check=False)
        text(s, ML, y + 0.06, LX2 - ML - 0.15, 0.32, P(sub, S("reg", 14, MUT), a="r"))
    else:
        line(s, ax, y, RX1, y, DIM, 1.0)
        dot(s, ax, y, 0.08, dcol)
        text(s, RX1 + 0.15, y - 0.43, CR - RX1 - 0.15, 0.48, P(title, S("semi", 24, tcol, spc=-0.4)), check=False)
        text(s, RX1 + 0.15, y + 0.06, CR - RX1 - 0.15, 0.32, P(sub, S("reg", 14, MUT)))


lead_label("L", y0 + TH / 2, "10코어 CPU", "성능 코어 6 · 효율 코어 4", ax=x0)
lead_label("L", my + MH / 2, "통합 메모리", "최대 32GB · 대역폭 136GB/s", ax=x0)
lead_label("R", y0 + TH / 2, "12코어 GPU", "하드웨어 레이 트레이싱", ax=x0 + inner)
lead_label("R", by + BH / 2, "20코어 뉴럴 엔진", "초당 45조 회 연산 · 45 TOPS", tcol=ACC_LT, ax=x0 + inner, dcol=ACC_LT)
text(s, DX, DY + DS + 0.12, DS, 0.25, P("S3 다이 구성 개념도 · 3나노 2세대 공정", S("reg", 11, DIM), a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 07 세대 비교 막대 — CPU
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 세대 막대(히어로)] 막대가 왼쪽 여백(x 1.0)부터 화면 4/5를 채우는 히어로 차트. 신제품 막대 하나만 블루, 나머지는 옅은 회색, 간격 150%. 오른쪽 '배수 사다리'는 도형입니다: 이전 세대 막대 꼭대기에서 뻗은 점선(차트 뒤에 있어 막대 사이로만 보임)이 세로 헤어라인에 닿고, 눈금 옆에 배수(30pt)와 기준(13pt)을 적습니다. 데이터를 바꾸면 VMAX 기준으로 점선·눈금 높이와 배수를 다시 계산합니다.")
head(s, "S2보다 1.5배 빠른 CPU.")
text(s, ML, 1.62, 8, 0.4, P("멀티코어 성능 지수, S1 = 100.", T_SUB))
cd = CategoryChartData()
cd.categories = ["S1\n2023", "S2\n2025", "S3\n2027"]
cpu = [100, 148, 226]
cd.add_series("멀티코어 성능 지수", cpu)
CX, CY, CWd, CHh = ML, 2.15, 9.3, 4.45
PL = (0.0, 0.12, 1.0, 0.72)
VMAX = 255
ccx, bw_, vy, _pl = bar_geom(CX, CY, CWd, CHh, PL, 3, 150, VMAX)
BX = ccx(2) + bw_ / 2 + 0.35                       # 배수 사다리 x
for i_, v_ in ((0, 100), (1, 148)):              # 기준 점선 — 차트보다 먼저 그려 막대 뒤에 깔림
    line(s, ccx(i_) - bw_ / 2, vy(v_), BX, vy(v_), MUT, 0.75, dash="dash")
line(s, ccx(2) + bw_ / 2, vy(226), BX, vy(226), INK, 0.75)
line(s, BX, vy(226), BX, vy(100), INK, 1.0)
for v_, num_, base_ in ((148, "1.5배", "S2 대비"), (100, "2.3배", "S1 대비")):
    line(s, BX - 0.07, vy(v_), BX + 0.07, vy(v_), INK, 1.0)
    text(s, BX + 0.2, vy(v_) - 0.3, CR - BX - 0.2, 0.6,
         P([(num_, S("semi", 30, INK, spc=-0.8)), ("   " + base_, S("reg", 13, MUT))]), anchor="m", wrap=False, check=False)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 16, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 16, line=LINE_W, lw=0.75)
pl = ch.plots[0]
pl.gap_width = 150
ser = pl.series[0]
fill_of(ser.format, LINE_W)
fill_of(ser.points[2].format, ACC)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(24), rgb(INK)
pdl = ser.points[2].data_label
pdl.font.size, pdl.font.bold, pdl.font.color.rgb = Pt(30), True, rgb(ACC)
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
pt_numfmt(pdl, '0')
chart_fonts(ch)
foot(s, "멀티코어 성능 지수(S1 = 100). 솔렌 북 13 기준, 2027년 2월 솔렌 내부 벤치마크. 실제 성능은 작업에 따라 다르다.")

# ════════════════════════════════════════════════════════════════════
# 08 성능-전력 곡선 (XY 산점도)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_D, notes="[02 헤드라인 · 블랙 — 성능·전력 곡선(히어로)] 화면 폭 전체를 쓰는 네이티브 XY 분산형(곡선). 자사 곡선 블루, 비교 곡선 회색 두 개까지. 축 눈금 대신 결론 지점(같은 성능의 전력값)만 점선과 라벨로 표시하고, 자사 곡선 끝점에는 시그니처 섬광(원형 광원 + 납작한 흰 빛)을 둡니다. 보조 결론은 비교 곡선 아래 빈 플롯 영역에 씁니다. 데이터를 바꾸면 점선·점·섬광·라벨 도형의 위치를 함께 옮깁니다.")
head(s, "같은 성능, 전력은 59% 적게.", dark=True)
s3 = [(1.5, 30), (3, 62), (5, 96), (7, 124), (10, 152), (13, 175), (16, 195), (19, 212), (22, 226)]
rv = [(5, 30), (10, 70), (15, 104), (20, 132), (25, 152), (30, 170), (35, 186), (40, 200), (45, 211), (50, 220), (54, 226), (60, 233)]
cd = XyChartData()
a = cd.add_series("경쟁 노트북 칩")
for x_, y_ in rv:
    a.add_data_point(x_, y_)
b = cd.add_series("S3")
for x_, y_ in s3:
    b.add_data_point(x_, y_)
CX, CY, CWd, CHh = ML, 2.15, CW, 4.4
PL = (0.02, 0.05, 0.95, 0.86)
XMAX, YMAX = 60, 250
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_SMOOTH_NO_MARKERS, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 12, DIM, plot_layout=PL)
xa, ya = ch.category_axis, ch.value_axis
for ax_, mx_ in ((xa, XMAX), (ya, YMAX)):
    axis_style(ax_, DIM, 12, line=HAIR, lw=1.0)
    ax_.maximum_scale, ax_.minimum_scale = mx_, 0
    ax_.tick_label_position = XL_TICK_LABEL_POSITION.NONE
for k, (col, wpt) in enumerate(((MUT, 2.0), (ACC_LT, 3.0))):
    sr = ch.plots[0].series[k]
    sr.smooth = True
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wpt)
    sr.marker.style = XL_MARKER_STYLE.NONE
chart_fonts(ch)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CHh, PL[2] * CWd, PL[3] * CHh
gx = lambda v: X0 + W0 * v / XMAX
gy = lambda v: Y0 + H0 * (1 - v / YMAX)
line(s, gx(22), gy(226), gx(54), gy(226), DIM, 0.75, dash="dash")
line(s, gx(22), gy(226), gx(22), gy(0), ACC_LT, 0.75, dash="dash")
line(s, gx(54), gy(226), gx(54), gy(0), DIM, 0.75, dash="dash")
glow(s, gx(22), gy(226), 1.9, 1.9, ACC_LT, a0=0.6, amid=0.2, edge=0.7)
glow(s, gx(22), gy(226), 1.8, 0.12, WHT, a0=0.85, amid=0.3, edge=0.98, path="shape")
dot(s, gx(22), gy(226), 0.13, ACC_LT)
dot(s, gx(54), gy(226), 0.11, MUT)
text(s, gx(22) - 0.6, gy(0) + 0.08, 1.2, 0.34, P("22W", S("semi", 18, ACC_LT), a="c"), wrap=False, check=False)
text(s, gx(54) - 0.6, gy(0) + 0.08, 1.2, 0.34, P("54W", S("semi", 18, MUT), a="c"), wrap=False, check=False)
text(s, gx(0) - 0.05, gy(0) + 0.1, 0.5, 0.3, P("0", S("reg", 14, DIM)), wrap=False, check=False)
text(s, gx(22) - 1.25, gy(226) - 0.42, 1.2, 0.34, P("S3", S("semi", 20, ACC_LT), a="r"), wrap=False, check=False)
text(s, gx(60) - 2.6, gy(233) - 0.48, 2.6, 0.32, P("경쟁 노트북 칩", S("reg", 16, MUT), a="r"), wrap=False, check=False)
text(s, gx(0) + 0.12, gy(YMAX) - 0.06, 2.0, 0.28, P("성능", S("reg", 13, DIM)), wrap=False, check=False)
text(s, gx(XMAX) - 2.0, gy(0) - 0.34, 2.0, 0.28, P("전력 소비", S("reg", 13, DIM), a="r"), wrap=False, check=False)
RXc = gx(31)
text(s, RXc, gy(122), gx(53) - RXc, 0.5, P("10W에서는 2.2배.", S("semi", 28, WHT, spc=-0.6)), check=False)
text(s, RXc, gy(122) + 0.55, gx(53) - RXc, 0.36, P("같은 10W에서 S3 성능 152, 경쟁 칩 70.", S("reg", 14, MUT)))
foot(s, "성능은 멀티코어 성능 지수(S1 = 100), 전력은 칩 패키지 소비 전력. 경쟁 칩은 2026년 출시 10코어 노트북용 칩. 2027년 2월 솔렌 내부 측정.", dark=True)

# ════════════════════════════════════════════════════════════════════
# 09 섹션 02 — 금속 슬랩 히어로
# ════════════════════════════════════════════════════════════════════
s = section("02  —  새 기기", "솔렌 북", "[03 섹션 · 풀블리드] 기기 옆면(금속 띠)이 시그니처 '빛의 고리'(반지름 4.0in, 오른쪽이 화면 밖으로 잘림)를 가로지르는 장면입니다. 고리 왼쪽 테두리에 세로 섬광을 두어 띠 위아래로 빛이 새게 합니다. 금속 띠는 왼쪽 끝만 둥근 알약형, 위→아래 4단 회색 그라디언트 + 상단 흰 하이라이트 선. 띠 색은 바꾸지 말고 회색 단계만 씁니다.")
m0 = mark(s)
ring(s, 10.6, 3.58, 4.0, atm=2.2, halos=(0.3, 0.75, 1.4, 2.3))
flare(s, 10.6 - 4.0, 3.58, rot=90, scale=0.75)
glow(s, 9.4, 3.6, 10.0, 2.6, WHT, a0=0.16, amid=0.05, edge=0.98, path="shape")
sx, sy, sw, sh_ = 4.5, 3.32, W - 4.5 + 1.0, 0.52
slab = shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, sx, sy, sw, sh_, adj=[0.5])
set_fill(slab, grad=[(0, SURF), (0.42, LINE_W), (0.58, MUT), (1, HAIR)], angle=90)
hl = line(s, sx + 0.26, sy + 0.03, W, sy + 0.03, WHT, 0.75)
line_alpha(hl, 0.8)
refl = shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, sx, sy + sh_ + 0.06, sw, sh_ * 0.9, adj=[0.5])
set_fill(refl, grad=[(0, MUT, 0.22), (0.6, MUT, 0.0), (1, MUT, 0.0)], angle=90)
send_back(s, m0)

# ════════════════════════════════════════════════════════════════════
# 10 두께 비교 — 측면 프로파일
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 프로파일 비교] 이전 세대(회색 외곽선)와 신제품(금속 그라디언트)의 옆면을 같은 배율(1mm = 0.1in)로 겹쳐 보여 줍니다. 치수선과 숫자는 도형·텍스트라 값을 바꾸면 띠 높이도 같은 배율로 조정합니다. 블루는 신제품 치수 하나에만.")
head(s, "20% 더 얇게.")
SC = 0.1                                   # 1mm = 0.1in
rows = [("이전 세대 · S2", 14.1, False, 2.35), ("솔렌 북 13 · S3", 11.3, True, 4.35)]
SX = 4.6
for lab, mm, new, y in rows:
    hh = mm * SC
    if new:
        sl = shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, SX, y, W - SX + 1.0, hh, adj=[0.32])
        set_fill(sl, grad=[(0, SURF), (0.38, LINE_W), (0.62, MUT), (1, HAIR)], angle=90)
        h2 = line(s, SX + 0.3, y + 0.035, W, y + 0.035, WHT, 1.0)
        line_alpha(h2, 0.9)
    else:
        shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, SX, y, W - SX + 1.0, hh, line=LINE_W, lw=1.25, adj=[0.32])
    col = ACC if new else MUT
    dx = SX - 0.32
    line(s, dx, y, dx, y + hh, col, 1.0)
    line(s, dx - 0.08, y, dx + 0.08, y, col, 1.0)
    line(s, dx - 0.08, y + hh, dx + 0.08, y + hh, col, 1.0)
    text(s, ML, y + hh / 2 - 0.62, dx - ML - 0.25, 0.3, P(lab, S("med", 15, INK if new else MUT), a="r"), wrap=False, check=False)
    text(s, ML, y + hh / 2 - 0.3, dx - ML - 0.22, 0.75,
         P([(f"{mm}", S("semi", 44, col, spc=-1.2)), ("mm", S("semi", 22, col))], a="r", ls=1.0), wrap=False, check=False)
text(s, ML, 1.62, 8, 0.4, P("무게는 1.09kg. 이전 세대보다 150g 가볍다.", T_SUB))
foot(s, "13형 모델 기준, 가장 두꺼운 지점. 이전 세대 = 솔렌 북 13(S2, 2025년), 14.1mm · 1.24kg. 그림 배율 1mm = 0.1in.")

# ════════════════════════════════════════════════════════════════════
# 11 분해도 — 아이소메트릭 레이어
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_D, notes="[02 헤드라인 · 블랙 — 분해도] 아이소메트릭 판 5장(자유형 도형)을 위에서 아래로 쌓고, 각 판의 오른쪽 꼭짓점에서 헤어라인 지시선을 뺍니다. 판을 줄이면 지시선 간격 0.56in를 유지한 채 위쪽부터 지웁니다. 블루는 핵심 부품 하나(S3 칩)에만.")
head(s, "안쪽을 처음부터 다시 그렸다.", dark=True)
ANG = math.radians(20)
cu, su = math.cos(ANG), math.sin(ANG)
LWd, LDp = 3.0, 2.0
OX, OY0, DYs = 1.25, 2.98, 0.56


def iso_pt(ox, oy, pu, pv):
    return (ox + pu * cu + pv * cu, oy + pu * su - pv * su)


def iso_quad(ox, oy, pu, pv, w, d):
    return [iso_pt(ox, oy, pu, pv), iso_pt(ox, oy, pu + w, pv), iso_pt(ox, oy, pu + w, pv + d), iso_pt(ox, oy, pu, pv + d)]


def slab_iso(ox, oy, pu, pv, w, d, t, top, side1, side2, line_c=None, grad_top=None):
    q = iso_quad(ox, oy, pu, pv, w, d)
    O_, A_, B_, C_ = q
    poly(s, [O_, A_, (A_[0], A_[1] + t), (O_[0], O_[1] + t)], fill=side1)
    poly(s, [A_, B_, (B_[0], B_[1] + t), (A_[0], A_[1] + t)], fill=side2)
    if grad_top:
        poly(s, q, grad=grad_top, angle=0, line=line_c, lw=0.75)
    else:
        poly(s, q, fill=top, line=line_c, lw=0.75)
    return q


anchors = []
# 5 유니바디 (맨 아래)
oy = OY0 + 4 * DYs
q = slab_iso(OX, oy, 0, 0, LWd, LDp, 0.12, None, DIM, HAIR, line_c=SURF, grad_top=[(0, SURF), (0.5, LINE_W), (1, MUT)])
poly(s, iso_quad(OX, oy, 0.18, 0.16, LWd - 0.36, LDp - 0.32), grad=[(0, MUT), (1, DIM)], angle=0)
anchors.append((q[2], "재활용 알루미늄 유니바디", "알루미늄 100% 재활용 소재", None))
# 4 배터리
oy = OY0 + 3 * DYs
bw_, bd_ = 2.5, 1.45
pu0, pv0 = (LWd - bw_) / 2, (LDp - bd_) / 2
q = slab_iso(OX, oy, pu0, pv0, bw_, bd_, 0.06, PLATE2, PLATE, DEEP, line_c=DIM)
for k in range(1, 4):
    p1 = iso_pt(OX, oy, pu0 + k * bw_ / 4, pv0)
    p2 = iso_pt(OX, oy, pu0 + k * bw_ / 4, pv0 + bd_)
    line(s, p1[0], p1[1], p2[0], p2[1], HAIR, 1.0)
anchors.append((q[2], "4셀 배터리 66.5Wh", "동영상 재생 최대 24시간", None))
# 3 로직 보드
oy = OY0 + 2 * DYs
gw_, gd_ = 1.45, 1.0
pu0, pv0 = 1.35, 0.85
q = slab_iso(OX, oy, pu0, pv0, gw_, gd_, 0.04, PLATE, DEEP, DEEP, line_c=DIM)
poly(s, iso_quad(OX, oy, pu0 + 0.5, pv0 + 0.3, 0.42, 0.42), fill=ACC, line=ACC_LT, lw=0.75)
for (a_, b_, c_, d_) in ((0.12, 0.15, 0.28, 0.22), (0.12, 0.55, 0.28, 0.3), (1.05, 0.2, 0.28, 0.6)):
    poly(s, iso_quad(OX, oy, pu0 + a_, pv0 + b_, c_, d_), fill=PLATE2)
anchors.append((q[2], "S3 로직 보드", "이전 세대보다 38% 작게", ACC_LT))
# 2 키보드 덱
oy = OY0 + 1 * DYs
q = slab_iso(OX, oy, 0, 0, LWd, LDp, 0.07, None, MUT, DIM, line_c=SURF, grad_top=[(0, SURF), (0.55, LINE_W), (1, MUT)])
poly(s, iso_quad(OX, oy, 0.22, 0.75, LWd - 0.44, 1.05), fill=PLATE)          # 키 영역
poly(s, iso_quad(OX, oy, 0.95, 0.12, 1.1, 0.52), fill=SURF, line=MUT, lw=0.5)  # 트랙패드
for r in range(1, 5):
    p1 = iso_pt(OX, oy, 0.22, 0.75 + r * 1.05 / 5)
    p2 = iso_pt(OX, oy, LWd - 0.22, 0.75 + r * 1.05 / 5)
    line(s, p1[0], p1[1], p2[0], p2[1], HAIR, 0.5)
anchors.append((q[2], "일체형 키보드 덱", "고정 나사 14개에서 4개로", None))
# 1 디스플레이 (맨 위)
oy = OY0
q = slab_iso(OX, oy, 0, 0, LWd, LDp, 0.05, DEEP, HAIR, PLATE, line_c=MUT)
poly(s, iso_quad(OX, oy, 0.1, 0.1, LWd - 0.2, LDp - 0.2), grad=[(0, PLATE), (0.6, DEEP), (1, BLK)], angle=0)
anchors.append((q[2], "13.6형 디스플레이", "2560 × 1664 · 최대 600니트", None))
LBX = 7.55
for (ax_, ay_), nm, sub, col in reversed(anchors):
    line(s, ax_ + 0.06, ay_, LBX - 0.15, ay_, DIM, 1.0)
    dot(s, ax_, ay_, 0.08, col or MUT)
    text(s, LBX, ay_ - 0.27, CR - LBX, 0.3, P(nm, S("semi", 17, col or WHT, spc=-0.2)), wrap=False, check=False)
    text(s, LBX, ay_ + 0.02, CR - LBX, 0.26, P(sub, S("reg", 12.5, MUT)), wrap=False, check=False)
foot(s, "구조 개념도이며 실제 부품 비율과 다를 수 있다. 크기 비교는 로직 보드 면적 기준(솔렌 북 13, S2 대비).", dark=True)

# ════════════════════════════════════════════════════════════════════
# 12 빅 넘버 + 가로 막대 — 배터리
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 빅 넘버 + 근거 막대] 왼쪽 거대한 숫자 하나가 주인공이고, 오른쪽 가로 막대 3개가 근거입니다. 숫자는 잉크, 신제품 막대만 블루. 막대는 네이티브 차트이므로 데이터 편집으로 값을 바꾸고 숫자와 각주 조건을 함께 맞춥니다.")
head(s, "충전 없이, 하루를 넘긴다.")
bignum(s, ML - 0.12, 1.85, 6.0, 3.3, "24", "시간", INK, nsz=230, usz=56)
text(s, ML, 5.25, 5.2, 0.4, P("동영상 재생 · 솔렌 북 13", S("reg", 18, MUT)))
cd = CategoryChartData()
cd.categories = ["S1 · 2023", "S2 · 2025", "S3 · 2027"]
batt = [15, 18, 24]
cd.add_series("동영상 재생 시간", batt)
CX, CY, CWd, CHh = 6.9, 2.75, CR - 6.9, 2.75
PL = (0.24, 0.02, 0.6, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 16, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 28, 0
axis_style(ch.category_axis, MUT, 16, line=LINE_W, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 120
ser = pl.series[0]
fill_of(ser.format, LINE_W)
fill_of(ser.points[2].format, ACC)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0"시간"', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(20), rgb(INK)
pdl = ser.points[2].data_label
pdl.font.size, pdl.font.bold, pdl.font.color.rgb = Pt(22), True, rgb(ACC)
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
pt_numfmt(pdl, '0"시간"')
chart_fonts(ch)
foot(s, "2027년 2월 솔렌 내부 테스트: 1080p 동영상 로컬 재생, 화면 밝기 8단계, 무선 연결 끔. 배터리 사용 시간은 사용 환경과 설정에 따라 다르다.")

# ════════════════════════════════════════════════════════════════════
# 13 섹션 03 — 동심원 히어로
# ════════════════════════════════════════════════════════════════════
s = section("03  —  기기 안의 AI", "필드", "[03 섹션 · 풀블리드] 시그니처 '빛의 고리'가 파문으로 퍼지는 장면 — '듣는 기기'의 추상화입니다. 반지름 1.5in 블루 고리 하나에만 대기광을 걸고, 흰 헤어라인 원 7개(반지름 0.85→7.2in)는 바깥으로 갈수록 투명도를 낮춰 화면 밖으로 잘려 나가게 합니다. 가운데는 블루 원형 그라디언트 코어. 원 개수는 5~8개 사이로 유지합니다.")
m0 = mark(s)
rcx, rcy = 9.3, 3.75
ring(s, rcx, rcy, 1.5, atm=1.9, halos=())
glow(s, rcx, rcy, 4.0, 4.0, ACC, a0=0.42, amid=0.14, edge=0.7)
for k, (r, a_) in enumerate(zip([0.85, 2.15, 2.9, 3.75, 4.75, 5.9, 7.2], [0.5, 0.36, 0.26, 0.18, 0.12, 0.08, 0.05])):
    c = box(s, rcx - r, rcy - r, 2 * r, 2 * r, shape="oval", line=WHT, lw=0.75)
    line_alpha(c, a_)
core = box(s, rcx - 0.4, rcy - 0.4, 0.8, 0.8, shape="oval")
set_fill(core, grad=[(0, ACC_LT), (0.45, ACC), (0.72, ACC_DD), (1, ACC_DD)], kind="circle")
send_back(s, m0)

# ════════════════════════════════════════════════════════════════════
# 14 한 문장 슬라이드
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 한 문장] 제목 개체 틀을 화면 가운데 높이로 내리고 60pt로 키운 원형입니다. 문장은 2줄, 25자 안팎. 핵심 어절 하나만 블루로 칠하고, 아래 보조 문장은 20pt 회색 한 줄로 끝냅니다.")
tt = s.shapes.title
tt.left, tt.top, tt.width, tt.height = E(ML), E(2.0), E(10.8), E(2.5)
sp = P([("회의록은 이제\n이 기기를 ", S("semi", 60, INK, spc=-1.6)), ("떠나지 않는다.", S("semi", 60, ACC, spc=-1.6))], ls=1.12)
fill_tf(tt.text_frame, sp)
_check_fit(sp, 10.8, 2.5, label="statement")
text(s, ML, 4.75, 10.0, 0.4, P("받아쓰기부터 요약까지, 필드는 모든 처리를 S3의 뉴럴 엔진 안에서 끝낸다.", T_SUB))

# ════════════════════════════════════════════════════════════════════
# 15 프로세스 — 헤어라인 + 점
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_D, notes="[02 헤드라인 · 블랙 — 프로세스] 박스 없는 4단계: 번호(회색) · 점 · 단어(36pt) · 설명(14pt). 단계 사이는 1pt 헤어라인, 끝점은 작은 원. 핵심 단계 하나만 블루 단어와 큰 점으로 강조합니다. 5단계 이상이면 두 장으로 나눕니다.")
head(s, "1시간 회의를 40초 만에 요약한다.", dark=True)
steps = [("01", "듣기", "마이크 3개로\n말하는 사람을 나눈다"), ("02", "받아쓰기", "한국어와 영어를\n오프라인으로 받아쓴다"),
         ("03", "요약", "1시간 회의를\n다섯 줄로 줄인다"), ("04", "기억", "기기 안에\n암호화해 보관한다")]
LY, STEP = 3.95, 3.0
xs = [ML + i * STEP for i in range(4)]
line(s, xs[0], LY, xs[-1], LY, MUT, 1.0)
for i, (n, wd, ds) in enumerate(steps):
    hot = i == 2
    x = xs[i]
    dot(s, x, LY, 0.16 if hot else 0.085, ACC_LT if hot else WHT)
    text(s, x - 0.02, LY - 0.62, 1.0, 0.3, P(n, S("reg", 18, DIM)), wrap=False, check=False)
    text(s, x - 0.04, LY + 0.3, 2.8, 0.66, P(wd, S("reg", 36, ACC_LT if hot else WHT, spc=-0.6)), check=False)
    text(s, x, LY + 1.06, 2.55, 0.62, P(ds, S("reg", 14, MUT), ls=1.35))
foot(s, "60분 분량 2인 회의 녹음 기준, 솔렌 북 13. 2027년 2월 솔렌 내부 테스트. 지원 언어는 출시 시점 한국어·영어.", dark=True)

# ════════════════════════════════════════════════════════════════════
# 16 좌우 비교 — 큰 숫자 두 개
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 좌우 비교] 세로 헤어라인 하나로 화면을 둘로 나눕니다(3열 금지). 각 쪽에 큰 숫자 하나와 회색 설명 두 줄. 이기는 쪽 숫자만 블루, 지는 쪽은 회색입니다. 두 숫자의 비율(1.8÷0.2=9)이 헤드라인과 맞는지 확인합니다.")
head(s, "묻고 답하는 데, 9배 빠르게.")
VX = W / 2
line(s, VX, 2.3, VX, 6.35, LINE_W, 1.0)
sides = [(ML, "클라우드 AI", "1.8", MUT, ["평균 응답 시간 · 서버 왕복 포함", "회의 1시간당 전송 데이터 4.2MB"], False),
         (VX + 0.55, "필드", "0.2", ACC, ["평균 응답 시간 · 기기 안에서 처리", "회의 1시간당 전송 데이터 0바이트"], True)]
for x, lab, num, col, lines_, me in sides:
    text(s, x, 2.55, 5.0, 0.4, P(lab, S("semi" if me else "reg", 20, INK if me else MUT)), wrap=False, check=False)
    text(s, x - 0.08, 2.95, 5.4, 2.0, P([(num, S("bold", 132, col, spc=-4.5)), ("초", S("semi", 44, col))], ls=0.95), wrap=False, check=False)
    for k, t_ in enumerate(lines_):
        yy = 5.15 + k * 0.5
        line(s, x, yy, x + 4.6, yy, RULE_W, 0.75)
        text(s, x, yy + 0.1, 4.8, 0.34, P(t_, S("reg", 16, INK if (me and k == 1) else MUT)), check=False)
foot(s, "질문 200개 평균. 클라우드 AI는 국내 상용 LTE 환경에서 측정. 2027년 2월 솔렌 내부 테스트, 솔렌 북 13.")

# ════════════════════════════════════════════════════════════════════
# 17 가격 공개 — 빅 넘버
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[05 빈 무대 · 가격 공개] 키노트의 클라이맥스 쇼피스. 숫자 300pt Bold, 단위 56pt. 아래에 시그니처 고리의 '은빛 지평선'(반지름 24in로 납작하게 — 각주는 원판 안 검정 위에 놓임, 블루 대신 흰빛 — 블루는 행동 한 곳에만 남기기 위해)과 꼭대기 섬광이 숫자를 받칩니다. 아래 한 줄에서 행동(사전 주문)만 블루. 가격을 바꾸면 다음 장 모델 비교 표의 가격도 같은 값으로 고칩니다.")
m0 = mark(s)
ring(s, W / 2, 5.9 + 24.0, 24.0, atm=2.6, halos=(0.3, 0.6), tone="silver", st=0.9)
flare(s, W / 2, 5.9, st=0.8, tone="silver")
send_back(s, m0)
bignum(s, ML - 0.18, 0.8, 11.8, 4.2, "159", "만 원부터", WHT, nsz=300, usz=56)
text(s, ML, 4.85, 10.0, 0.5, P([("솔렌 북 13   ·   ", S("reg", 26, MUT)), ("오늘부터 사전 주문", S("semi", 26, ACC_LT))]), check=False)
foot(s, "부가가치세 포함 국내 권장 소비자 가격. 16GB 통합 메모리 · 512GB SSD 구성 기준.", dark=True)

# ════════════════════════════════════════════════════════════════════
# 18 모델 비교 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 모델 비교 표] 네이티브 표. 가로 헤어라인만 쓰고 세로선·채움은 없습니다. 첫 열은 회색 항목명, 모델 열은 잉크. 모델을 2개로 줄이면 열 너비를 4.49in로 늘리고, 수치는 앞 장들(가격·배터리·두께)과 같은지 확인합니다.")
head(s, "세 가지 모델, 모두 20시간 이상.")
colw = [2.35, 3.0, 3.0, CW - 2.35 - 6.0]
rowh = [0.98] + [0.385] * 9
tb = Table(s, ML, 1.98, colw, rowh)
models = [("솔렌 북 13", "159만 원부터"), ("솔렌 북 15", "189만 원부터"), ("솔렌 북 15 Pro", "269만 원부터")]
tb.cell(0, 0, P("", S("reg", 14, MUT)))
for c, (nm, pr) in enumerate(models, 1):
    tb.cell(0, c, [P(nm, S("semi", 24, INK, spc=-0.5), ls=1.05), P(pr, S("reg", 15, MUT), sb=3)], anchor="b", mb=0.12, ml=0.0)
spec = [("칩", "S3", "S3", "S3 Pro"),
        ("CPU", "10코어 (성능 6 · 효율 4)", "10코어 (성능 6 · 효율 4)", "14코어 (성능 10 · 효율 4)"),
        ("GPU", "12코어", "12코어", "20코어"),
        ("뉴럴 엔진", "20코어 · 45 TOPS", "20코어 · 45 TOPS", "20코어 · 45 TOPS"),
        ("통합 메모리", "16GB, 최대 32GB", "16GB, 최대 32GB", "24GB, 최대 48GB"),
        ("디스플레이", "13.6형 · 600니트", "15.3형 · 600니트", "15.3형 · 1,000니트"),
        ("동영상 재생", "최대 24시간", "최대 26시간", "최대 22시간"),
        ("무게", "1.09kg", "1.42kg", "1.61kg"),
        ("두께", "11.3mm", "11.6mm", "15.2mm")]
for r, row in enumerate(spec, 1):
    tb.cell(r, 0, P(row[0], S("reg", 14, MUT)), ml=0.0)
    for c in range(1, 4):
        tb.cell(r, c, P(row[c], S("reg", 15, INK)), ml=0.0)
    tb.hline(r, RULE_W, 0.75)
tb.hline(0, INK, 1.0)
tb.finalize()
foot(s, "가격은 부가가치세 포함 국내 권장 소비자 가격, 기본 구성 기준. 배터리는 2027년 2월 솔렌 내부 테스트(동영상 로컬 재생).")

# ════════════════════════════════════════════════════════════════════
# 19 출시 타임라인
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HEAD_W, notes="[04 헤드라인 · 화이트 — 타임라인] 헤어라인 한 줄 위에 점 3~5개. 점 위는 날짜(18pt 회색), 아래는 단어(26pt)와 설명(14pt). '오늘' 점만 블루로 키웁니다. 날짜를 바꾸면 헤드라인과 가격 장의 출시일도 함께 고칩니다.")
head(s, "3월 26일, 매장에서.")
TLY = 3.75
tl = [("3.17  오늘", "사전 주문", "solen.example · 솔렌 앱"), ("3.26", "1차 출시", "한국 · 미국 · 일본"),
      ("4.23", "18개국 추가", "유럽 · 동남아시아"), ("6월", "솔렌OS 5", "S2 기기 무료 업데이트")]
TS = 3.1
line(s, ML, TLY, CR, TLY, MUT, 1.0)
for i, (dt, wd, ds) in enumerate(tl):
    x = ML + 0.07 + i * TS
    now = i == 0
    dot(s, x, TLY, 0.17 if now else 0.09, ACC if now else INK)
    text(s, x - 0.07, TLY - 0.68, 2.8, 0.38, P(dt, S("semi" if now else "reg", 20, ACC if now else MUT)), wrap=False, check=False)
    text(s, x - 0.07, TLY + 0.32, 2.95, 0.62, P(wd, S("semi", 34, INK, spc=-0.8)), check=False)
    text(s, x - 0.07, TLY + 1.02, 2.8, 0.36, P(ds, S("reg", 16, MUT)))
foot(s, "2027년 기준 일정. 2차 출시국과 솔렌OS 5 업데이트 일정은 국가별 인증 절차에 따라 바뀔 수 있다.")

# ════════════════════════════════════════════════════════════════════
# 20 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[01 무대 · 뒤표지] 표지 레이아웃을 재사용합니다. 표지에서 떠오르던 '빛의 고리'가 화면 가운데서 완성된 고리(반지름 2.7in, 동심원 6개, 꼭대기 섬광)로 닫히는 수미상관입니다. 제목 자리를 고리 안으로 내려 회사 워드마크(자간을 넓힌 대문자), 부제 자리에 주소와 날짜를 둡니다. 부제는 고리 안 폭(약 5in)을 넘지 않게 씁니다.")
m0 = mark(s)
ring(s, W / 2, 3.75, 2.7, atm=2.6, halos=(0.32, 0.8, 1.5, 2.5, 3.8, 5.4))
flare(s, W / 2, 3.75 - 2.7, st=0.85)
send_back(s, m0)
tt = s.shapes.title
tt.left, tt.top, tt.width, tt.height = E(ML), E(2.75), E(CW), E(1.1)
fill_tf(tt.text_frame, P("SOLEN", S("semi", 54, WHT, spc=12), a="c", ls=1.0))
st_ = s.placeholders[1]
st_.left, st_.top, st_.width, st_.height = E(ML), E(4.0), E(CW), E(0.45)
fill_tf(st_.text_frame, P("solen.example   ·   2027년 3월 17일, 서울", S("reg", 15, MUT), a="c"))

# ── 전환: 전 슬라이드 페이드(크로스디졸브) 0.5s 하나로 통일 ─────────────
for sl in D.prs.slides:
    el = sl._element
    if el.find(qn("p:transition")) is None:
        tr = etree.Element(qn("p:transition"))
        tr.set("spd", "fast")
        etree.SubElement(tr, qn("p:fade"))
        el.find(qn("p:clrMapOvr")).addnext(tr)

# ── 레이아웃 목록을 이름순(01~05)으로 정렬 ─────────────────────────────
_mst = D.prs.slide_master
_lst = _mst._element.find(qn("p:sldLayoutIdLst"))
_items = sorted(list(_lst), key=lambda el: _mst.part.related_part(el.get(qn("r:id"))).slide_layout.name)
for el in _items:
    _lst.remove(el)
    _lst.append(el)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
