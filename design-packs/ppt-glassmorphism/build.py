# -*- coding: utf-8 -*-
"""ppt-glassmorphism — renewal v5 네이티브 템플릿 (20장).
장르: 가상 소비자 디바이스 브랜드 '엘리라(ELYRA)'의 제품 비전 발표.
실행: python3 build.py  → template.pptx
"""
import os, sys, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _gradfill, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
VIO, SKY, PNK, MNT = "7B5BFF", "3FA9FF", "FF6FB5", "48E1C8"     # 메시 4정점
NIGHT, INK, INK2, MID, WHT = "10122B", "1A1A2E", "3A3A52", "6E7090", "FFFFFF"
NIGHT_D = "0A0B1D"            # NIGHT 셰이드(다크 배경 바닥)
MID_T = "B6B7C7"              # MID 틴트(전망·중립 데이터)
DIM_D = "B4B6D3"              # MID 틴트(다크 위 캡션 — 알파 대신 솔리드)
GRID_D = "34375A"             # MID 셰이드(다크 패널 격자선)
PEARL, PEARL2 = "F5F3FF", "EAF4FF"     # VIO·SKY 틴트(라이트 배경)
VIO_T, SKY_T, PNK_T, MNT_T = "E3DCFF", "D6ECFF", "FFE0EF", "D3F7F0"
HUE = {1: VIO, 2: SKY, 3: PNK, 4: MNT}

THEME = {
    "name": "Glassmorphism",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": NIGHT, "lt2": PEARL, "accent1": VIO, "accent2": SKY,
               "accent3": PNK, "accent4": MNT, "accent5": MID, "accent6": INK2,
               "hlink": SKY, "folHlink": MID},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 캔버스·그리드 ───────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, CW = 0.6, 12.133
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12
CT, CB = 2.05, 6.62           # 본문 영역
OFF = 0.28                    # 겹침 패널 오프셋(질서 있는 겹침)


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ─────────────────────────────────────────────────────────
T_TITLE = S("semi", 30, INK, spc=-0.8)
T_TITLE_D = S("semi", 30, WHT, spc=-0.8)


def ink(d):
    return WHT if d else INK


def ink2(d):
    return DIM_D if d else INK2


def lbl(size=8, c=INK2, spc=1.8, f="semi"):
    return S(f, size, c, spc=spc)


L_STAGE, L_DARK, L_MESH, L_LIGHT, L_BLANK = ("01 스테이지 · 다크", "02 본문 · 다크 글래스", "03 간지 · 메시 렌즈",
                                             "04 본문 · 라이트 글래스", "05 쇼피스 · 라이트")
D = Deck(THEME)
D.prs.core_properties.title = "글래스모피즘 — 제품 비전 발표 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_STAGE, 1: L_DARK, 2: L_MESH, 5: L_LIGHT, 6: L_BLANK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ════════════════════════════════════════════════════════════════════
# 로컬 헬퍼 (kit 제안 후보: grad_line · glass · orb · lens · arc)
# ════════════════════════════════════════════════════════════════════
def grad_line(shape, stops, angle=45, w=1.0):
    """선(테두리)을 그라디언트로 — 유리 가장자리 하이라이트. spPr 순서: geom → fill → ln."""
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:ln")):
        spPr.remove(old)
    ln = etree.Element(qn("a:ln"))
    ln.set("w", str(int(Pt(w))))
    ln.append(_gradfill(stops, angle))
    anchor = None
    for tag in ("a:prstGeom", "a:custGeom", "a:noFill", "a:solidFill", "a:gradFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            anchor = el
    anchor.addnext(ln)
    return shape


RIM = [(0, WHT, 1.0), (0.5, WHT, 0.28), (1, WHT, 0.7)]


def glass(t, x, y, w, h, tone="light", r=0.25, rim=1.0, name="glass-panel"):
    """유리 패널: 둥근 사각형 + 투명도 그라디언트 채움 + 그라디언트 하이라이트 테두리."""
    s = box(t, x, y, w, h, shape="round", adj=[min(0.5, r / min(w, h))], name=name)
    if tone == "light":
        set_fill(s, grad=[(0, WHT, 0.82), (1, WHT, 0.6)], angle=60)
    elif tone == "dark":
        set_fill(s, grad=[(0, NIGHT, 0.58), (1, NIGHT, 0.76)], angle=60)
    elif tone == "clear":
        set_fill(s, grad=[(0, WHT, 0.32), (1, WHT, 0.06)], angle=60)
    elif tone == "veil":
        set_fill(s, grad=[(0, WHT, 0.16), (1, WHT, 0.03)], angle=60)
    grad_line(s, RIM, angle=60, w=rim)
    return s


def orb(t, x0, y0, r, color, a=0.8, name="bg-orb"):
    """배경 오브: 원형 방사 그라디언트(중심 색 → 투명)."""
    o = box(t, x0 - r, y0 - r, 2 * r, 2 * r, shape="oval", name=name)
    set_fill(o, grad=[(0, color, a), (0.3, color, a * 0.62), (0.68, color, 0.0), (1, color, 0.0)], kind="circle")
    return o


def arc(t, x0, y0, r, a1, a2, color=WHT, w=1.5, alpha=None, tail=None, name="arc"):
    """원호(0°=3시, 시계 방향). 렌즈 하이라이트·순환 화살표."""
    s = t.shapes.add_shape(MSO_SHAPE.ARC, E(x0 - r), E(y0 - r), E(2 * r), E(2 * r))
    _strip_style(s)
    s.fill.background()
    s.line.color.rgb = rgb(color)
    s.line.width = Pt(w)
    s.adjustments[0] = a1 * 0.6
    s.adjustments[1] = a2 * 0.6
    ln = s.line._get_or_add_ln()
    ln.set("cap", "rnd")
    if alpha is not None:
        line_alpha(s, alpha)
    if tail:
        el = etree.SubElement(ln, qn("a:tailEnd"))
        el.set("type", tail)
        el.set("w", "med")
        el.set("len", "med")
    s.name = name
    return s


def ring(t, x0, y0, r, color=WHT, w=0.75, alpha=0.3, name="lens-ring"):
    o = box(t, x0 - r, y0 - r, 2 * r, 2 * r, line=color, lw=w, shape="oval", name=name)
    line_alpha(o, alpha)
    return o


def lens(t, x0, y0, r, tone="clear", rim=1.25, sheen=True, rings=0, name="lens"):
    """시그니처 모티프 '렌즈': 유리 원판 + 그라디언트 테두리 + 좌상단 하이라이트 호 (+ 동심 링)."""
    d = box(t, x0 - r, y0 - r, 2 * r, 2 * r, shape="oval", name=name)
    if tone == "clear":
        set_fill(d, grad=[(0, WHT, 0.34), (0.55, WHT, 0.1), (1, WHT, 0.05)], angle=45)
    elif tone == "dark":
        set_fill(d, grad=[(0, NIGHT, 0.6), (1, NIGHT, 0.8)], angle=45)
    elif tone == "light":
        set_fill(d, grad=[(0, WHT, 0.84), (1, WHT, 0.62)], angle=45)
    elif tone == "veil":
        set_fill(d, grad=[(0, WHT, 0.18), (1, WHT, 0.02)], angle=45)
    grad_line(d, [(0, WHT, 1.0), (0.45, WHT, 0.16), (1, WHT, 0.6)], angle=45, w=rim)
    for k in range(rings):
        ring(t, x0, y0, r * (0.8 - 0.2 * k), alpha=0.32 - 0.07 * k, w=0.75)
    if sheen:
        arc(t, x0, y0, r * 0.9, 196, 252, WHT, w=max(1.25, rim * 1.6), alpha=0.9, name="lens-sheen")
    return d


def dot(t, x0, y0, d, fill, line_c=None, lw=0.75):
    return box(t, x0 - d / 2, y0 - d / 2, d, d, fill=fill, line=line_c, lw=lw, shape="oval")


def num_unit(n, u, size, usize, color, f="thin", uf="light", spc=None, uspc=0):
    spc = -size * 0.035 if spc is None else spc
    return [(n, S(f, size, color, spc=spc)), (u, S(uf, usize, color, spc=uspc))]


# ════════════════════════════════════════════════════════════════════
# 마스터·레이아웃
# ════════════════════════════════════════════════════════════════════
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


BG_LIGHT = [(0, PEARL), (0.55, "F1F0FF"), (1, PEARL2)]
BG_DARK = [(0, NIGHT), (1, NIGHT_D)]
BG_MESH = [(0, VIO), (0.36, SKY), (0.7, PNK), (1, MNT)]

bg(D.prs.slide_master, grad=BG_LIGHT, angle=35)
bg(D.layouts[L_STAGE], grad=BG_DARK, angle=60)
bg(D.layouts[L_DARK], grad=BG_DARK, angle=60)
bg(D.layouts[L_MESH], grad=BG_MESH, angle=35)
bg(D.layouts[L_LIGHT], grad=BG_LIGHT, angle=35)
bg(D.layouts[L_BLANK], grad=BG_LIGHT, angle=35)


def invert_clrmap(lo):
    """다크 레이아웃: 새로 넣는 글자가 흰색이 되도록 색 매핑 반전."""
    sl = lo._element
    old = sl.find(qn("p:clrMapOvr"))
    if old is not None:
        sl.remove(old)
    ov = etree.Element(qn("p:clrMapOvr"))
    m = etree.SubElement(ov, qn("a:overrideClrMapping"))
    for k, v in (("bg1", "dk1"), ("tx1", "lt1"), ("bg2", "dk2"), ("tx2", "lt2"), ("accent1", "accent1"),
                 ("accent2", "accent2"), ("accent3", "accent3"), ("accent4", "accent4"), ("accent5", "accent5"),
                 ("accent6", "accent6"), ("hlink", "hlink"), ("folHlink", "folHlink")):
        m.set(k, v)
    sl.find(qn("p:cSld")).addnext(ov)


for nm in (L_STAGE, L_DARK, L_MESH):
    invert_clrmap(D.layouts[nm])

# 다크 본문 레이아웃의 본문 개체 틀 제거(제목만 사용)
for ph in _ph(D.layouts[L_DARK], PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY):
    ph._element.getparent().remove(ph._element)

TITLE_Y, TITLE_H, TITLE_W = 0.66, 0.62, span(10)
lo = D.layouts[L_STAGE]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE)[0], ML, 1.3, 6.6, 1.5, 40, "semi", WHT, spc=-1.2, ls=1.06,
                  prompt="발표 제목 (2줄 이내)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE)[0], ML, 2.95, 6.0, 0.62, 14, "reg", DIM_D, ls=1.4,
                  prompt="부제 — 무엇을·누구에게")
style_placeholder(_ph(D.layouts[L_DARK], PP_PLACEHOLDER.TITLE)[0], ML, TITLE_Y, TITLE_W, TITLE_H, 30, "semi", WHT,
                  spc=-0.8, ls=1.06, prompt="결론을 한 문장으로 (한 줄)")
style_placeholder(_ph(D.layouts[L_LIGHT], PP_PLACEHOLDER.TITLE)[0], ML, TITLE_Y, TITLE_W, TITLE_H, 30, "semi", INK,
                  spc=-0.8, ls=1.06, prompt="결론을 한 문장으로 (한 줄)")
lo = D.layouts[L_MESH]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 0.95, 3.98, 6.1, 0.8, 46, "semi", WHT, spc=-1.6, ls=1.04,
                  prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 0.95, 4.98, 5.7, 0.95, 13, "reg", WHT, ls=1.5,
                  prompt="섹션의 결론 1~2문장")

sc = D.scratch()
# 라이트 본문 — 가장자리 오브 4색
for args in ((12.9, -0.5, 3.4, VIO, 0.5), (13.7, 5.6, 2.9, SKY, 0.46), (-0.6, 7.9, 2.9, PNK, 0.36),
             (6.6, 8.7, 2.3, MNT, 0.34)):
    D.move_to_layout(orb(sc, *args), L_LIGHT)
# 라이트 쇼피스 — 다른 배치
for args in ((-0.4, -0.7, 3.2, SKY, 0.44), (13.8, 1.2, 3.0, PNK, 0.4), (12.4, 8.6, 3.2, MNT, 0.42),
             (2.4, 8.9, 2.6, VIO, 0.34)):
    D.move_to_layout(orb(sc, *args), L_BLANK)
# 다크 본문 — 어둠 속에서 번지는 4색
for args in ((12.2, -0.6, 3.8, VIO, 0.56), (-0.8, 7.6, 3.4, SKY, 0.42), (13.9, 7.9, 3.0, PNK, 0.42),
             (5.2, 8.9, 2.4, MNT, 0.3)):
    D.move_to_layout(orb(sc, *args), L_DARK)
# 메시 간지 — 오브로 메시 질감 + 큰 다크 렌즈
for args in ((1.0, 0.4, 4.2, VIO, 0.7), (12.8, 0.2, 3.6, SKY, 0.6), (10.6, 7.6, 3.8, PNK, 0.6), (3.0, 8.0, 3.2, MNT, 0.55)):
    D.move_to_layout(orb(sc, *args), L_MESH)
D.move_to_layout(lens(sc, 3.4, 3.75, 4.3, "dark", rim=1.5, sheen=False, name="divider-lens"), L_MESH)
D.move_to_layout(arc(sc, 3.4, 3.75, 4.3 * 0.94, 198, 250, WHT, w=2.0, alpha=0.85, name="divider-lens-sheen"), L_MESH)
# 크롬: 브랜드 + 쪽 번호
for lname, c in ((L_LIGHT, INK2), (L_BLANK, INK2), (L_DARK, DIM_D), (L_MESH, WHT)):
    D.move_to_layout(text(sc, CR - 3.6, 7.02, 3.0, 0.2, P("ELYRA VISION 2027", lbl(7, c, 1.6, "med"), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.45, 7.0, 0.45, 0.22, S("semi", 8.5, c)), lname)


# ── 공용 크롬 ───────────────────────────────────────────────────────────
def kicker(s, label, sec=None, dark=False, x=ML, y=0.4):
    xx = x
    if sec:
        dot(s, x + 0.05, y + 0.1, 0.1, HUE[sec])
        xx = x + 0.2
        runs = [(f"{sec:02d}", lbl(8, ink(dark), 1.6)), ("   " + label, lbl(8, ink2(dark), 1.6, "med"))]
    else:
        runs = [(label, lbl(8, ink2(dark), 1.6, "med"))]
    text(s, xx, y, 7, 0.22, P(runs), wrap=False, check=False)


def source(s, txt, dark=False, x=ML, y=6.78, w=None):
    c = ink2(dark)
    paras = []
    for ln in txt.split("\n"):
        if ln.startswith(("주:", "출처:")):
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", S("semi", 7.5, c)), (v, S("reg", 7.5, c))], ls=1.2))
        else:
            paras.append(P(ln, S("reg", 7.5, c), ls=1.2))
    text(s, x, y, w or span(9), 0.36, paras)


def body(layout, title, label, notes, sec=None, dek=None, src=None, dark=False):
    s = D.slide(layout, notes)
    tst = T_TITLE_D if dark else T_TITLE
    fill_tf(s.shapes.title.text_frame, P(title, tst, ls=1.06))
    _check_fit(P(title, tst, ls=1.06), TITLE_W, TITLE_H, label="title")
    kicker(s, label, sec, dark)
    if dek:
        text(s, ML, 1.32, span(9), 0.62, P(dek, S("reg", 12.5, ink2(dark)), ls=1.4))
    if src:
        source(s, src, dark)
    return s


def light(*a, **k):
    return body(L_LIGHT, *a, **k)


def dark(*a, **k):
    k["dark"] = True
    return body(L_DARK, *a, **k)


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 숫자표 (정합성 — 여러 장에 나오는 값은 여기서만 정의)
# ════════════════════════════════════════════════════════════════════
PICKUP, SHORT_PCT, SHORT_SEC = 96, 71, 23
SHORT_N = round(PICKUP * SHORT_PCT / 100)                       # 68회
MKT_Y = ["2023", "2024", "2025", "2026", "2027E", "2028E", "2029E", "2030E"]
MKT_V = [210, 380, 640, 1020, 1520, 2150, 2980, 4100]          # 만 대
CAGR_F = (MKT_V[7] / MKT_V[3]) ** (1 / 4) - 1                    # 2026→2030
CAGR_A = (MKT_V[3] / MKT_V[0]) ** (1 / 3) - 1                    # 2023→2026
MULT = MKT_V[7] / MKT_V[3]
WEAR_E = [2.1, 2.6, 3.0, 3.5, 3.9, 4.4, 4.8, 5.2, 5.6, 5.9, 6.2, 6.4]
WEAR_C = [1.9, 1.8, 1.6, 1.5, 1.5, 1.4, 1.3, 1.3, 1.2, 1.2, 1.1, 1.1]
WEAR = WEAR_E[-1]
LAYERS = [("프레임·힌지", "티타늄 프레임, 무나사 힌지", 9.8, "clear"),
          ("렌즈 모듈", "도파관 렌즈 2장, 반사 방지 코팅", 9.2, SKY),
          ("디스플레이 엔진", "마이크로 LED 2기, 1,500니트", 5.1, VIO),
          ("센서 링", "카메라 2 · 마이크 4 · 근접 센서", 3.6, MNT),
          ("E1 칩·배터리", "온디바이스 AI 칩, 배터리 2셀", 10.3, PNK)]
WEIGHT = round(sum(l[2] for l in LAYERS), 1)                     # 38.0g
W_GLASS, W_GEN1, W_VR = 31, 72, 515
PIPE = [("감지", "카메라 2·마이크 4가 장면과 말을 받는다", 40, VIO),
        ("인식", "E1 비전 모델이 사물과 글자를 읽는다", 120, SKY),
        ("판단", "온디바이스 언어 모델이 답을 만든다", 110, PNK),
        ("표시", "마이크로 LED가 렌즈에 띄운다", 30, MNT)]
PIPE_T = sum(p[2] for p in PIPE)                                  # 300ms
CLOUD = 1100
USE = [("길 찾기·번역", 48, "낯선 동네의 도보 안내, 메뉴판과 간판 번역"),
       ("알림·메시지", 31, "휴대폰을 꺼내지 않고 확인하고 답장"),
       ("촬영·기록", 21, "손을 쓰지 않는 사진·영상, 회의 메모")]
USE_H = [round(WEAR * p / 100, 1) for _, p, _ in USE]             # 3.1 / 2.0 / 1.3
APPS = [("생산성", 72), ("길 찾기·이동", 64), ("커뮤니케이션", 58), ("촬영·기록", 47), ("번역·언어", 41), ("건강·운동", 38)]
APPS_T = sum(v for _, v in APPS)                                  # 320
DEVS, DEV_SHARE = 1240, 85
PRICE = {"렌즈": 599000, "렌즈 Rx": 749000, "렌즈 프로": 899000}
RX_ADD = 150000
assert SHORT_N == 68 and WEIGHT == 38.0 and PIPE_T == 300 and APPS_T == 320
assert sum(p for _, p, _ in USE) == 100 and round(sum(USE_H), 1) == WEAR
assert PRICE["렌즈 Rx"] == PRICE["렌즈"] + RX_ADD
assert round(CAGR_F * 100, 1) == 41.6 and round(MULT, 1) == 4.0

# ════════════════════════════════════════════════════════════════════
# 01 표지 — 렌즈 스택 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[레이아웃 01 스테이지 · 다크] 제목·부제는 플레이스홀더입니다. 오른쪽 렌즈 스택(유리 원판 3장)과 배경 오브는 덱의 시그니처 모티프이니 지우지 말고 위치만 옮기세요. 거대 단어 'Clear.'(이름 giant-word)는 제품 콘셉트 한 단어로 바꾸고, 글자 수에 맞춰 크기를 160~200pt에서 고릅니다.")
orb(s, 10.3, 0.9, 5.4, VIO, 0.92)
orb(s, 13.3, 4.9, 3.9, SKY, 0.82)
orb(s, 7.6, 7.7, 3.7, PNK, 0.78)
orb(s, 12.0, 8.3, 2.6, MNT, 0.72)
orb(s, 0.8, -1.2, 2.8, VIO, 0.32)
text(s, 0.36, 3.86, 9.2, 2.9, P("Clear.", S("light", 196, WHT, spc=-8), lsp=210), wrap=False, check=False,
     name="giant-word")
for k, (lx, ly) in enumerate(((8.2, 2.75), (9.95, 3.7), (11.7, 4.65))):
    lens(s, lx, ly, 2.32, "clear", rim=1.25, rings=3 if k == 2 else 0, name=f"lens-stack-{k+1}")
text(s, ML, 0.55, 6, 0.24, P([("ELYRA", S("semi", 10, WHT, spc=5)), ("     VISION 2027", lbl(8.5, DIM_D, 2.2, "med"))]),
     wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("화면 너머를\n보는 컴퓨터", S("semi", 40, WHT, spc=-1.2), ls=1.06))
fill_tf(s.placeholders[1].text_frame, P("엘리라 렌즈와 엘리라 OS — 2027 제품 비전", S("reg", 14, DIM_D), ls=1.4))
line(s, ML, 6.86, ML + 0.5, 6.86, WHT, 1.0)
text(s, ML, 6.98, 8, 0.22, P("2027. 03. 18   ·   서울 성수 엘리라 하우스   ·   제품 비전 발표", S("med", 9, DIM_D, spc=0.4)),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = light("오늘은 네 장면을 보여 드린다.", "CONTENTS",
          notes="[레이아웃 04 본문 · 라이트 글래스] 목차는 겹친 유리 패널 2장(뒤 clear, 앞 light, 오프셋 0.28in) 안에 행으로 둡니다. 행 앞 점 색은 장의 색(01 보라·02 스카이·03 핑크·04 민트)이며 간지·키커와 같습니다. 왼쪽 렌즈 안 숫자는 장 수입니다.")
orb(s, 2.6, 4.5, 3.0, PNK, 0.66)
orb(s, 0.9, 2.9, 2.3, SKY, 0.55)
orb(s, 4.4, 6.2, 1.8, MNT, 0.4)
lens(s, 2.6, 4.12, 2.05, "clear", rings=2)
text(s, 1.1, 2.55, 3.0, 3.0, P("4", S("thin", 210, INK, spc=-4), a="c", lsp=220), wrap=False, check=False)
text(s, ML, 6.28, 4.2, 0.22, P([("장면", S("semi", 9, INK)), ("   ·   40분   ·   질의응답 15분", S("reg", 9, INK2))]),
     wrap=False, check=False)
PX, PY, PW_, PH_ = cx(5) - 0.1, CT - 0.15, CR - cx(5) + 0.1, 4.75
glass(s, PX - OFF, PY - OFF, PW_, PH_, "clear")
glass(s, PX, PY, PW_, PH_, "light")
toc = [(1, "왜 안경인가", "하루 96번 고개를 숙이는 이유와 커지는 시장", "04"),
       (2, "엘리라 렌즈", "다섯 겹의 유리를 38g에 담은 방법", "07"),
       (3, "엘리라 OS", "0.3초 온디바이스 AI와 앱 320개", "12"),
       (4, "출시와 가격", "세 모델, 4월 22일 국내 출시", "16")]
rx0, rw0 = PX + 0.45, PW_ - 0.9
for i, (n, t, d, p) in enumerate(toc):
    y = PY + 0.32 + i * 1.04
    text(s, rx0, y + 0.02, 1.2, 0.7, P(f"0{n}", S("thin", 40, INK, spc=-1)), wrap=False, check=False)
    dot(s, rx0 + 1.28, y + 0.3, 0.12, HUE[n])
    text(s, rx0 + 1.5, y + 0.08, 4.4, 0.4, P(t, S("semi", 20, INK, spc=-0.4)), check=False)
    text(s, rx0 + 1.5, y + 0.52, 4.6, 0.28, P(d, S("reg", 10.5, INK2)), check=False)
    text(s, rx0 + rw0 - 0.9, y + 0.14, 0.9, 0.22, P(f"P.{p}", lbl(8.5, INK, 1.2), a="r"), wrap=False, check=False)
    if i < 3:
        line(s, rx0, y + 0.98, rx0 + rw0, y + 0.98, MID_T, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 큰 숫자 — 96회 (다크 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[레이아웃 02 본문 · 다크 글래스 — 큰 숫자] 거대 숫자(이름 giant-number, Pretendard Thin 380pt)와 단위(60pt)의 크기 대비가 핵심입니다. 숫자 위 렌즈는 확대경처럼 일부만 덮게 두세요. 오른쪽 근거 2행은 큰 숫자를 쪼갠 값이어야 합니다(96회 × 71% = 68회).")
orb(s, 3.0, 3.8, 4.1, PNK, 0.62)
orb(s, 6.4, 1.6, 2.2, VIO, 0.4)
kicker(s, "PROLOGUE", dark=True)
text(s, 0.18, 0.95, 8.4, 5.6, P(num_unit(str(PICKUP), "회", 380, 60, WHT, spc=-16), lsp=400), wrap=False, check=False,
     name="giant-number")
lens(s, 5.95, 4.95, 1.5, "clear", rings=2)
tt = s.shapes.title
tt.left, tt.top, tt.width, tt.height = E(8.25), E(1.45), E(4.5), E(1.35)
fill_tf(tt.text_frame, P("하루 96번,\n우리는 고개를 숙인다.", S("semi", 30, WHT, spc=-0.8), ls=1.12))
_check_fit(P("하루 96번,\n우리는 고개를 숙인다.", S("semi", 30, WHT, spc=-0.8), ls=1.12), 4.5, 1.35, label="title")
for k, (n, u, d) in enumerate(((str(SHORT_N), "회", f"1분 안에 다시 내려놓은 짧은 확인. 전체의 {SHORT_PCT}%다."),
                               (str(SHORT_SEC), "초", "짧은 확인 한 번의 평균 길이. 알림을 보고, 닫는다."))):
    y = 3.2 + k * 1.42
    line(s, 8.25, y, CR, y, WHT, 0.5)
    text(s, 8.25, y + 0.12, 2.2, 0.85, P(num_unit(n, u, 52, 16, WHT), lsp=56), wrap=False, check=False)
    text(s, 10.25, y + 0.22, 2.48, 0.8, P(d, S("reg", 10.5, DIM_D), ls=1.45))
source(s, "출처: 엘리라 생활 리서치 2026 — 국내 성인 1,200명, 스마트폰 사용 로그 14일(2026.09)", dark=True)

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════
def divider(sec, title, dek, items, notes):
    s = D.slide(L_MESH, notes)
    orb(s, 10.9, 3.2, 3.9, HUE[sec], 0.95, name="section-orb")
    lens(s, 11.55, 1.35, 0.62, "clear", rim=1.0)
    lens(s, 10.55, 2.25, 0.32, "clear", rim=0.75, sheen=False)
    text(s, 0.85, 0.55, 5.0, 3.2, P(f"0{sec}", S("thin", 230, WHT, spc=-10), lsp=240), wrap=False, check=False,
         name="giant-number")
    fill_tf(s.shapes.title.text_frame, P(title, S("semi", 46, WHT, spc=-1.6), ls=1.04))
    fill_tf(s.placeholders[1].text_frame, P(dek, S("reg", 13, WHT), ls=1.5))
    _check_fit(P(dek, S("reg", 13, WHT), ls=1.5), 5.7, 0.95, label="divider dek")
    gx, gy, gw = 7.3, 4.15, 5.05
    gh = 0.62 + 0.46 * len(items)
    glass(s, gx, gy, gw, gh, "light")
    text(s, gx + 0.38, gy + 0.26, 3.5, 0.2, P(f"SECTION 0{sec} / 04", lbl(7.5, INK2, 1.8)), wrap=False, check=False)
    for i, (p, t) in enumerate(items):
        y = gy + 0.56 + i * 0.46
        line(s, gx + 0.38, y, gx + gw - 0.38, y, MID_T, 0.5)
        text(s, gx + 0.38, y + 0.12, 0.5, 0.22, P(p, S("semi", 9, INK, spc=0.6)), wrap=False, check=False)
        text(s, gx + 0.9, y + 0.1, gw - 1.3, 0.26, P(t, S("reg", 11, INK)), check=False)
    return s


# ════════════════════════════════════════════════════════════════════
# 04 간지 01
# ════════════════════════════════════════════════════════════════════
divider(1, "왜 안경인가", "휴대폰은 하루 96번 우리를 화면 속으로 끌어당긴다. 화면을 눈앞의 세상 위에 올리면 고개를 숙일 이유가 사라진다.",
        [("05", "스마트 안경 시장, 2030년 4,100만 대"), ("06", "12주 만에 하루 착용 6.4시간")],
        "[레이아웃 03 간지 · 메시 렌즈] 메시 배경과 큰 다크 렌즈는 레이아웃에 있습니다. 슬라이드에는 장 색 오브(이름 section-orb — 01 보라·02 스카이·03 핑크·04 민트), 장 번호(Pretendard Thin 230pt), 오른쪽 목록 패널만 둡니다. 목록 행은 쪽 번호와 그 장의 결론 제목입니다.")

# ════════════════════════════════════════════════════════════════════
# 05 히어로 막대 — 시장
# ════════════════════════════════════════════════════════════════════
s = light("2030년 4,100만 대, 4년 만에 네 배가 된다.", "왜 안경인가", sec=1,
          dek=f"전 세계 스마트 안경 출하량은 2026년 1,020만 대에서 연평균 {CAGR_F*100:.1f}% 늘어난다. 엘리라 렌즈는 곡선이 가팔라지는 2027년에 들어간다.",
          src="주: 출하량 기준, 화면을 갖춘 안경형 기기(오디오 전용 제외). 2027E 이후는 기본 시나리오\n출처: 엘리라 시장 모델(2027.02), 루멘 인사이트 웨어러블 트래커",
          notes="[레이아웃 04 본문 · 라이트 글래스 — 히어로 차트] 패널 전폭을 쓰는 네이티브 막대 차트입니다(우클릭 > 데이터 편집). 실적은 MID, 출시 연도 1개만 INK, 전망은 MID 틴트. 왼쪽 위 '4.0배'와 출시 콜아웃·실적/전망 구분선은 도형이므로 값을 바꾸면 함께 옮기세요.")
orb(s, 10.2, 3.0, 3.3, VIO, 0.5)
orb(s, 1.6, 6.2, 2.7, SKY, 0.46)
orb(s, 6.2, 7.0, 2.0, PNK, 0.34)
glass(s, ML, CT, CW, CB - CT, "light")
CX, CY, CWd, CH = ML + 0.4, CT + 0.25, CW - 0.8, CB - CT - 0.4
PL = (0.0, 0.08, 1.0, 0.8)
VMAX = 4500
cd = CategoryChartData()
cd.categories = MKT_Y
cd.add_series("출하량(만 대)", MKT_V, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 10, INK2, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK2, 10, line=INK, lw=0.75)
pl = ch.plots[0]
pl.gap_width = 67
ser = pl.series[0]
fill_of(ser.format, MID)
for i in range(8):
    if i == 4:
        fill_of(ser.points[i].format, INK)
    elif i > 4:
        fill_of(ser.points[i].format, MID_T)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '#,##0', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(11), rgb(INK)
pdl = ser.points[4].data_label
pdl.font.size, pdl.font.bold, pdl.font.color.rgb = Pt(12), True, rgb(INK)
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
cc, bw_, vy, (PX0, PY0, PW0, PH0) = bar_geom(CX, CY, CWd, CH, PL, 8, 67, VMAX)
xdiv = (cc(3) + cc(4)) / 2
line(s, xdiv, vy(2500), xdiv, PY0 + PH0, MID, 0.5, dash="dash")
text(s, xdiv - 0.75, vy(2500), 0.68, 0.2, P("실적", lbl(7.5, INK2, 1.2, "med"), a="r"), wrap=False, check=False)
text(s, xdiv + 0.08, vy(2500), 0.68, 0.2, P("전망", lbl(7.5, INK2, 1.2, "med")), wrap=False, check=False)
# 출시 콜아웃
ytop = vy(MKT_V[4]) - 0.34
line(s, cc(4), ytop, cc(4), ytop - 0.55, INK, 0.75)
dot(s, cc(4), ytop - 0.55, 0.1, INK)
text(s, cc(4) + 0.12, ytop - 0.68, 2.4, 0.42, [P("엘리라 렌즈 출시", S("semi", 10, INK)), P("2027. 04. 22", S("reg", 9, INK2))],
     check=False)
# 큰 수치
bx = CX + 0.15
text(s, bx, CT + 0.32, 3.6, 1.1, P(num_unit(f"{MULT:.1f}", "배", 76, 24, INK, f="light"), lsp=80), wrap=False, check=False)
text(s, bx + 0.04, CT + 1.42, 3.4, 0.22, P("2026 → 2030E 출하량", S("med", 9.5, INK)), wrap=False, check=False)
text(s, bx + 0.04, CT + 1.68, 3.4, 0.22, P(f"연평균 +{CAGR_F*100:.1f}%   ·   2023–26 실적 +{CAGR_A*100:.1f}%",
                                          S("reg", 9, INK2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 06 꺾은선 — 착용 시간 (다크 글래스)
# ════════════════════════════════════════════════════════════════════
s = dark("12주 만에 하루 6.4시간을 쓴다.", "왜 안경인가", sec=1,
         dek="베타 테스터 480명의 하루 평균 착용 시간. 1세대 스마트 안경 비교군은 같은 기간 1.9시간에서 1.1시간으로 줄었다.",
         src="주: 착용 시간 = 착용 감지 센서 기준 주간 평균. 베타 n=480, 비교군 n=160(1세대 스마트 안경 보유자)\n출처: 엘리라 베타 프로그램 로그(2026.10–2027.01)",
         notes="[레이아웃 02 본문 · 다크 글래스 — 꺾은선] 다크 유리 패널 안 네이티브 꺾은선. 자사 계열만 흰색 2.5pt, 비교 계열은 MID 틴트 1.5pt. 선 아래 스카이 빛(area-glow)은 자유형 도형이라 값을 바꾸면 다시 그려야 합니다 — 지워도 차트는 성립합니다.")
PXL, PWL = ML, span(8) + 0.25
glass(s, PXL, CT, PWL, CB - CT, "dark")
CX, CY, CWd, CH = PXL + 0.35, CT + 0.3, PWL - 0.7, CB - CT - 0.5
PL = (0.06, 0.06, 0.8, 0.82)
LMAX = 8
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
lx = lambda i: X0 + W0 * i / 11
ly = lambda v: Y0 + H0 * (1 - v / LMAX)
pts = [(lx(i), ly(v)) for i, v in enumerate(WEAR_E)]
glow = poly(s, pts + [(lx(11), ly(0)), (lx(0), ly(0))], fill=SKY, name="area-glow")
set_fill(glow, grad=[(0, SKY, 0.42), (1, SKY, 0.0)], angle=90)
cd = CategoryChartData()
cd.categories = [f"{i}주" for i in range(1, 13)]
cd.add_series("엘리라 렌즈", WEAR_E, number_format='0.0')
cd.add_series("1세대 스마트 안경", WEAR_C, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 9, DIM_D, plot_layout=PL)
va = ch.value_axis
axis_style(va, DIM_D, 8.5)
va.maximum_scale, va.minimum_scale, va.major_unit = LMAX, 0, 2
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(GRID_D)
va.major_gridlines.format.line.width = Pt(0.5)
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '0"h"', False
axis_style(ch.category_axis, DIM_D, 9, line=DIM_D, lw=0.75)
for k, (col, w) in enumerate(((WHT, 2.5), (MID_T, 1.5))):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w)
    sr.marker.style = XL_MARKER_STYLE.NONE
    lp = sr.points[11]
    lp.marker.style = XL_MARKER_STYLE.CIRCLE
    lp.marker.size = 8 if k == 0 else 6
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(col)
    lp.marker.format.line.color.rgb = rgb(NIGHT)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "midCat")
chart_fonts(ch)
text(s, lx(11) + 0.16, ly(WEAR_E[11]) - 0.2, 1.4, 0.4, [P("엘리라 렌즈", S("semi", 9, WHT)), P("6.4시간", S("reg", 9, WHT))],
     check=False)
text(s, lx(11) + 0.16, ly(WEAR_C[11]) - 0.2, 1.4, 0.4, [P("1세대 안경", S("semi", 9, DIM_D)), P("1.1시간", S("reg", 9, DIM_D))],
     check=False)
text(s, lx(0) + 0.08, ly(WEAR_E[0]) - 0.36, 1.2, 0.2, P("2.1시간", S("semi", 9, WHT)), wrap=False, check=False)
rx = PXL + PWL + 0.45
rw = CR - rx
text(s, rx, CT - 0.05, rw, 1.75, P(num_unit("6.4", "시간", 112, 24, WHT), lsp=118), wrap=False, check=False)
text(s, rx + 0.04, CT + 1.72, rw, 0.22, P("12주 차 하루 평균 착용 시간", S("med", 10, WHT)), wrap=False, check=False)
for k, (n, d) in enumerate(((f"{WEAR/WEAR_C[-1]:.1f}배", "같은 주 1세대 안경 비교군(1.1시간)보다 길다."),
                            (f"+{WEAR-WEAR_E[0]:.1f}시간", "1주 차(2.1시간)보다 늘었다. 매주 0.4시간꼴이다."))):
    y = CT + 2.25 + k * 1.15
    line(s, rx, y, CR, y, WHT, 0.5)
    text(s, rx, y + 0.12, rw, 0.45, P(n, S("light", 26, WHT, spc=-0.6)), wrap=False, check=False)
    text(s, rx, y + 0.6, rw, 0.45, P(d, S("reg", 10, DIM_D), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 07 간지 02
# ════════════════════════════════════════════════════════════════════
divider(2, "엘리라 렌즈", "다섯 겹의 유리와 회로를 38g에 담았다. 보통 안경보다 7g 무겁고, 하루 종일 쓸 수 있다.",
        [("08", "다섯 겹을 38g에"), ("09", "보통 안경보다 7g 무겁다"), ("10", "보고 답하기까지 0.3초"), ("11", "비어 있던 오른쪽 위 칸")],
        "[레이아웃 03 간지 · 메시 렌즈] 장 색 오브만 스카이로 바꾼 간지입니다. 목록 행이 4개를 넘으면 패널 높이가 자동으로 늘어나니 5개 이하로 유지하세요.")

# ════════════════════════════════════════════════════════════════════
# 08 분해도 — 다섯 겹 (다크 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = dark("다섯 겹을 38g에 담았다.", "엘리라 렌즈", sec=2,
         dek="위에서부터 프레임·렌즈·디스플레이·센서·칩. 모든 층이 한 장의 유리판처럼 포개진다.",
         notes="[레이아웃 02 본문 · 다크 글래스 — 분해도] 등각 유리판 5장(자유형 도형)으로 만든 계층 다이어그램입니다. 판 색은 메시 4색과 clear, 오른쪽 행은 판 중심 높이에 맞춰 둡니다. 무게 열의 합계는 반드시 표지·쇼피스의 38g과 같아야 합니다.")
orb(s, 3.9, 4.4, 3.4, VIO, 0.45)
A_, B_, T_ = 2.75, 0.68, 0.07
PCX = 3.85
cys = [2.72 + i * 0.84 for i in range(5)]


def plate(cx_, cy_, color, k):
    tone = WHT if color == "clear" else color
    side = poly(s, [(cx_ - A_, cy_), (cx_, cy_ + B_), (cx_ + A_, cy_), (cx_ + A_, cy_ + T_), (cx_, cy_ + B_ + T_),
                    (cx_ - A_, cy_ + T_)], fill=tone, alpha=0.55, name=f"plate-{k}-edge")
    top = poly(s, [(cx_ - A_, cy_), (cx_, cy_ - B_), (cx_ + A_, cy_), (cx_, cy_ + B_)], fill=tone, name=f"plate-{k}")
    a0, a1 = (0.26, 0.05) if color == "clear" else (0.62, 0.16)
    set_fill(top, grad=[(0, tone, a0), (1, tone, a1)], angle=35)
    grad_line(top, [(0, WHT, 0.95), (0.5, WHT, 0.22), (1, WHT, 0.55)], angle=35, w=0.9)


def iso_ellipse(cx_, cy_, w, fill=None, fa=0.4, line_c=WHT, la=0.8, lw=0.75):
    h = w * B_ / A_
    o = box(s, cx_ - w / 2, cy_ - h / 2, w, h, shape="oval", fill=fill or WHT, line=line_c, lw=lw)
    set_fill(o, fill or WHT, alpha=fa if fill else 0.0)
    line_alpha(o, la)
    return o


def iso_rhomb(cx_, cy_, a, fill=WHT, alpha=0.9):
    b = a * B_ / A_
    return poly(s, [(cx_ - a, cy_), (cx_, cy_ - b), (cx_ + a, cy_), (cx_, cy_ + b)], fill=fill, alpha=alpha)


for k in range(4, -1, -1):        # 아래 판부터 그려 위 판이 앞에 오게
    cy_ = cys[k]
    plate(PCX, cy_, LAYERS[k][3], k + 1)
    if k == 0:
        for sx in (-1, 1):
            iso_ellipse(PCX + sx * 1.18, cy_, 1.55, None, la=0.85, lw=1.0)
    elif k == 1:
        for sx in (-1, 1):
            iso_ellipse(PCX + sx * 1.18, cy_, 1.45, WHT, fa=0.32, la=0.9)
    elif k == 2:
        for sx in (-1, 1):
            iso_rhomb(PCX + sx * 2.05, cy_, 0.32, WHT, 0.85)
    elif k == 3:
        for j in range(6):
            t_ = -0.82 + j * 0.33
            dot(s, PCX + t_ * A_ * 0.55, cy_ + abs(t_) * 0.0 + 0.18 - abs(t_) * 0.05, 0.07, WHT)
    else:
        iso_rhomb(PCX, cy_, 0.42, WHT, 0.95)
        for sx in (-1, 1):
            iso_rhomb(PCX + sx * 1.5, cy_, 0.55, WHT, 0.35)
rx = 7.55
for k, (nm, spec, g, col) in enumerate(LAYERS):
    cy_ = cys[k]
    line(s, PCX + A_ + 0.06, cy_, rx - 0.12, cy_, WHT, 0.5)
    line_alpha(s.shapes[-1], 0.55)
    dot(s, PCX + A_, cy_, 0.07, WHT)
    text(s, rx, cy_ - 0.31, 0.4, 0.2, P(f"0{k+1}", lbl(8, WHT if col == "clear" else WHT, 1.2)), wrap=False, check=False)
    dot(s, rx + 0.36, cy_ - 0.2, 0.09, WHT if col == "clear" else col)
    text(s, rx + 0.55, cy_ - 0.36, 3.2, 0.3, P(nm, S("semi", 14, WHT, spc=-0.2)), check=False)
    text(s, rx + 0.55, cy_ - 0.02, 3.4, 0.24, P(spec, S("reg", 9.5, DIM_D)), check=False)
    text(s, CR - 1.3, cy_ - 0.32, 1.3, 0.4, P(num_unit(f"{g:.1f}", "g", 20, 11, WHT, f="light", spc=-0.4), a="r"),
         wrap=False, check=False)
    if k < 4:
        line(s, rx, cy_ + 0.42, CR, cy_ + 0.42, GRID_D, 0.5)
ty = cys[4] + 0.44
line(s, rx, ty, CR, ty, WHT, 0.75)
text(s, rx, ty + 0.1, 3, 0.26, P("합계 — 렌즈 기본형 실측", S("med", 10, WHT)), wrap=False, check=False)
text(s, CR - 1.6, ty + 0.04, 1.6, 0.4, P(num_unit(f"{WEIGHT:.1f}", "g", 22, 11, WHT, f="semi", spc=-0.4), a="r"),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 09 38g — 무게 스케일, 화면 밖으로 잘리는 막대 (라이트 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[레이아웃 05 쇼피스 · 라이트 — 크롭 막대] 거대 숫자(Pretendard Thin 300pt)와 실제 비례 무게 막대(1g = 0.065in). 마지막 막대(헤드셋 515g)는 일부러 화면 밖으로 잘립니다. 값을 바꾸면 막대 길이를 같은 축척으로 다시 계산하세요.")
kicker(s, "엘리라 렌즈", 2)
orb(s, 2.9, 2.7, 3.1, SKY, 0.62)
orb(s, 5.0, 1.6, 1.8, VIO, 0.4)
lens(s, 4.2, 2.65, 1.45, "clear", rings=2)
text(s, 0.25, 0.55, 7.4, 4.0, P(num_unit("38", "g", 300, 64, INK, spc=-12), lsp=310), wrap=False, check=False,
     name="giant-number")
text(s, 7.35, 0.95, 5.4, 1.3, P("보통 안경보다 7g 무겁고,\n1세대 스마트 안경보다 34g 가볍다.", S("semi", 24, INK, spc=-0.6), ls=1.2))
text(s, 7.35, 2.35, 5.0, 0.7, P("코받침 하중을 좌우 4:6으로 나눠 귀 뒤로 보냈다. 체감 무게는 숫자보다 가볍다.", S("reg", 11.5, INK2), ls=1.45))
K = 0.065
BX = 2.95
rows = [("일반 안경테", W_GLASS, MID), ("엘리라 렌즈", 38, INK), ("1세대 스마트 안경 평균", W_GEN1, MID),
        ("VR·MR 헤드셋 평균", W_VR, MID)]
for i, (nm, g, col) in enumerate(rows):
    y = 4.42 + i * 0.52
    on = col == INK
    text(s, ML, y - 0.13, BX - ML - 0.2, 0.26, P(nm, S("semi" if on else "reg", 10.5, INK), a="r"), check=False)
    bwid = g * K
    box(s, BX, y - 0.07, min(bwid, W - BX + 0.5), 0.14, fill=col, shape="round", adj=[0.5])
    if bwid < W - BX:
        text(s, BX + bwid + 0.12, y - 0.15, 1.2, 0.3, P(num_unit(str(g), "g", 14 if on else 12, 9, INK, f="semi" if on else "reg",
                                                                 uf="reg", spc=0), ), wrap=False, check=False)
    else:
        text(s, 9.6, y - 0.42, 3.1, 0.24, P([(f"{g}g", S("semi", 12, INK)), ("  →  화면 밖으로 이어진다", S("reg", 9, INK2))], a="r"),
             wrap=False, check=False)
for g in (0, 50, 100, 150):
    xg = BX + g * K
    line(s, xg, 4.15, xg, 6.25, MID_T, 0.5, dash="sysdash")
    text(s, xg - 0.3, 6.3, 0.6, 0.18, P(f"{g}g", S("reg", 7.5, INK2), a="c"), wrap=False, check=False)
source(s, "주: 평균은 2026년 국내 판매 상위 10개 모델 공시 무게. 일반 안경테 = 아세테이트 뿔테 + 기본 렌즈. 축척 1g = 0.065in\n출처: 엘리라 하드웨어팀 실측(2027.02)")

# ════════════════════════════════════════════════════════════════════
# 10 비례 파이프라인 — 300ms
# ════════════════════════════════════════════════════════════════════
s = light("보고 답하기까지 0.3초, 모두 기기 안에서.", "엘리라 렌즈", sec=2,
          dek="카메라가 본 장면을 E1 칩이 인식하고 판단해 렌즈에 띄우기까지 300ms. 데이터는 기기를 떠나지 않는다.",
          src="주: 2027년 2월 사내 측정, 길 안내 질의 1,000회 중앙값. 클라우드 처리는 같은 질의를 LTE로 보냈을 때\n출처: 엘리라 플랫폼팀 지연 시간 벤치마크",
          notes="[레이아웃 04 본문 · 라이트 글래스 — 비례 프로세스] 단계 폭이 소요 시간(ms)에 비례하는 유리 트랙입니다. 번호 원 배지 대신 단계 색 칩과 숫자 라벨을 씁니다. 시간을 바꾸면 폭 = 전체 폭 × ms / 합계로 다시 계산하세요. 아래 점선은 클라우드 처리 시간으로 같은 축척이라 화면 밖으로 나갑니다.")
orb(s, 3.0, 2.6, 2.8, VIO, 0.42)
orb(s, 9.6, 6.4, 3.0, PNK, 0.4)
glass(s, ML, CT, CW, CB - CT, "light")
TX0, TX1 = ML + 0.5, CR - 0.5
TW_ = TX1 - TX0
ty0, th_ = 3.72, 0.66
xx = TX0
for i, (nm, d, ms, col) in enumerate(PIPE):
    w_ = TW_ * ms / PIPE_T
    seg = box(s, xx + 0.03, ty0, w_ - 0.06, th_, shape="round", adj=[0.5], name=f"stage-{i+1}")
    set_fill(seg, grad=[(0, col, 0.82), (1, col, 0.55)], angle=0)
    grad_line(seg, RIM, angle=60, w=1.0)
    text(s, xx + 0.2, ty0 + 0.17, w_ - 0.3, 0.32, P([(str(ms), S("semi", 15, INK, spc=-0.3)), ("ms", S("reg", 10, INK))]),
         wrap=False, check=False)
    text(s, xx + 0.05, CT + 0.42, 0.5, 0.2, P(f"0{i+1}", lbl(8, INK2, 1.2)), wrap=False, check=False)
    text(s, xx + 0.05, CT + 0.66, w_ - 0.15, 0.36, P(nm, S("semi", 18, INK, spc=-0.4)), check=False)
    text(s, xx + 0.05, CT + 1.08, w_ - 0.2, 0.52, P(d, S("reg", 9.5, INK2), ls=1.35))
    xx += w_
for ms in range(0, 301, 50):
    xg = TX0 + TW_ * ms / PIPE_T
    line(s, xg, ty0 + th_ + 0.08, xg, ty0 + th_ + 0.16, INK2, 0.5)
    text(s, xg - 0.4, ty0 + th_ + 0.2, 0.8, 0.18, P(f"{ms}ms", S("reg", 7.5, INK2), a="c"), wrap=False, check=False)
cy_ = 5.68
line(s, TX0, cy_, W + 0.2, cy_, INK, 1.0, dash="dash")
dot(s, TX0, cy_, 0.1, INK)
dot(s, TX1, cy_, 0.14, WHT, line_c=INK, lw=1.25)
line(s, TX1, ty0 + th_ + 0.5, TX1, cy_ - 0.1, INK, 0.5, dash="sysdash")
text(s, TX1 - 3.2, cy_ + 0.12, 3.2, 0.2, P("300ms — 기기 안 처리는 여기서 끝난다", S("med", 8.5, INK), a="r"), wrap=False, check=False)
text(s, TX0, cy_ - 0.42, 6, 0.26, P([("클라우드로 보내면 평균 1,100ms", S("semi", 11, INK)),
                                     (f"   ·   {CLOUD/PIPE_T:.1f}배 느리다. 같은 축척으로는 이 화면에 다 담기지 않는다.", S("reg", 9.5, INK2))]),
     wrap=False, check=False)
text(s, TX0, cy_ + 0.1, 3, 0.2, P("0ms", S("reg", 7.5, INK2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 11 2×2 매트릭스 — 포지셔닝 (다크)
# ════════════════════════════════════════════════════════════════════
s = dark("오른쪽 위 칸은 비어 있었다.", "엘리라 렌즈", sec=2,
         dek="하루 착용 시간과 할 수 있는 일로 본 웨어러블 지형. 둘 다 높은 기기는 아직 없었다.",
         src="주: 버블 면적은 기기 무게에 비례. 위치는 응답자 평가 평균(가로 = 하루 착용 시간, 세로 = 화면·AI·촬영 기능 수)\n출처: 엘리라 생활 리서치 2026(n=1,200)",
         notes="[레이아웃 02 본문 · 다크 글래스 — 2×2 매트릭스] 십자 축은 1.25pt 흰색, 사분면 채움은 오른쪽 위 한 칸만 옅은 유리 칩. 버블 지름 = 0.06 × √무게(g). 강조 1개만 흰색 솔리드 + 렌즈 링이며 나머지는 MID 틴트입니다.")
MPX, MPW = ML, 7.55
BUB = 0.06
glass(s, MPX, CT, MPW, CB - CT, "dark")
ox0, ox1, oy0, oy1 = MPX + 0.75, MPX + MPW - 0.45, CT + 0.4, CB - 0.65
mx_, my_ = (ox0 + ox1) / 2, (oy0 + oy1) / 2
q = box(s, mx_ + 0.06, oy0, ox1 - mx_ - 0.06, my_ - oy0 - 0.06, shape="round", adj=[0.08], name="hot-quadrant")
set_fill(q, grad=[(0, WHT, 0.12), (1, WHT, 0.03)], angle=45)
grad_line(q, [(0, WHT, 0.5), (1, WHT, 0.1)], angle=45, w=0.75)
line(s, ox0, my_, ox1, my_, WHT, 1.25, tail="triangle")
line(s, mx_, oy1, mx_, oy0, WHT, 1.25, tail="triangle")
text(s, ox1 - 2.4, my_ + 0.1, 2.4, 0.2, P("하루 착용 시간  →", lbl(7.5, WHT, 1.2), a="r"), wrap=False, check=False)
text(s, mx_ - 2.52, oy0 - 0.02, 2.4, 0.2, P("할 수 있는 일  ↑", lbl(7.5, WHT, 1.2), a="r"), wrap=False, check=False)
text(s, ox0, my_ + 0.1, 1.6, 0.2, P("1시간 미만", S("reg", 8, DIM_D)), wrap=False, check=False)
text(s, mx_ + 0.12, oy1 - 0.2, 1.6, 0.2, P("알림만", S("reg", 8, DIM_D)), wrap=False, check=False)
pos = [("VR·MR 헤드셋", 0.1, 0.86, W_VR, "r"), ("1세대 스마트 안경", 0.3, 0.58, W_GEN1, "l"), ("오디오 안경", 0.7, 0.16, 45, "r"),
       ("스마트워치", 0.86, 0.36, 35, "r"), ("엘리라 렌즈", 0.8, 0.82, 38, "l")]
for nm, fx, fy, g, side_ in pos:
    px_, py_ = ox0 + (ox1 - ox0) * fx, oy1 - (oy1 - oy0) * fy
    d = BUB * math.sqrt(g)
    on = nm == "엘리라 렌즈"
    if on:
        lens(s, px_, py_, 0.5, "clear", rim=1.0, sheen=True)
        dot(s, px_, py_, d, WHT)
        text(s, px_ - 2.2, py_ - 0.14, 1.6, 0.4, [P(nm, S("semi", 11, WHT), a="r"), P("38g · 6.4시간", S("reg", 8.5, DIM_D), a="r")],
             check=False)
    else:
        b_ = dot(s, px_, py_, d, MID_T)
        set_fill(b_, MID_T, alpha=0.85)
        al = "r" if side_ == "l" else "l"
        lxx = px_ + d / 2 + 0.1 if side_ == "r" else px_ - d / 2 - 2.1
        text(s, lxx, py_ - 0.17, 2.0, 0.36, [P(nm, S("med", 10, WHT), a=al), P(f"{g}g", S("reg", 8.5, DIM_D), a=al)], check=False)
rx = MPX + MPW + 0.45
rw = CR - rx
text(s, rx, CT + 0.05, rw, 0.2, P("버블 크기 = 무게", lbl(7.5, DIM_D, 1.4)), wrap=False, check=False)
bx_ = rx + 0.1
for g, lab in ((38, "38g"), (72, "72g"), (515, "515g")):
    d = BUB * math.sqrt(g)
    o = dot(s, bx_ + d / 2, CT + 0.95, d, None, line_c=WHT, lw=0.75)
    text(s, bx_, CT + 0.95 + 0.9, max(d, 0.6), 0.18, P(lab, S("reg", 8, DIM_D)), wrap=False, check=False)
    bx_ += d + 0.35
finds = [("무거우면 오래 못 쓴다", "헤드셋은 할 일이 가장 많지만 하루 1시간을 넘기기 어렵다."),
         ("가벼우면 할 일이 적다", "오디오 안경과 시계는 화면이 없거나 손목만 한 화면이다."),
         ("엘리라 렌즈는 둘 다를 노린다", "38g으로 하루 6.4시간 머물며 화면·AI·촬영을 모두 한다.")]
yy = CT + 2.1
for k, (h_, d_) in enumerate(finds):
    line(s, rx, yy, CR, yy, WHT if k == 2 else GRID_D, 0.75 if k == 2 else 0.5)
    text(s, rx, yy + 0.1, rw, 0.28, P(h_, S("semi", 12, WHT)), check=False)
    text(s, rx, yy + 0.42, rw, 0.5, P(d_, S("reg", 10, DIM_D), ls=1.4))
    yy += 1.08

# ════════════════════════════════════════════════════════════════════
# 12 간지 03
# ════════════════════════════════════════════════════════════════════
divider(3, "엘리라 OS", "앱은 화면을 차지하지 않는다. 필요할 때 시야 가장자리에 떠올랐다가, 일이 끝나면 사라진다.",
        [("13", "착용 시간의 절반은 길 찾기와 번역"), ("14", "출시일에 앱 320개"), ("15", "디자인 원칙 한 문장")],
        "[레이아웃 03 간지 · 메시 렌즈] 장 색 오브를 핑크로 바꾼 간지입니다. 본문 결론은 2줄을 넘기지 마세요.")

# ════════════════════════════════════════════════════════════════════
# 13 도넛 — 렌즈 안의 도넛
# ════════════════════════════════════════════════════════════════════
s = light("착용 시간의 절반은 길 찾기와 번역에 쓰였다.", "엘리라 OS", sec=3,
          dek="12주 차 베타 테스터의 하루 6.4시간을 쓰임별로 나눴다. 가장 많이 쓴 기능은 고개를 들고 걸을 때 필요한 것들이다.",
          src="주: 12주 차 하루 평균 착용 시간(6.4시간)을 앱 실행 시간 비중으로 배분. 반올림 합계 기준\n출처: 엘리라 베타 프로그램 로그(2027.01)",
          notes="[레이아웃 04 본문 · 라이트 글래스 — 도넛] 원형 유리 패널(렌즈) 안의 네이티브 도넛(조각 3개 이하, 구멍 68%). 강조 조각 1개만 INK, 나머지는 MID와 MID 틴트. 가운데 합계와 오른쪽 행의 시간은 6.4시간 × 비중으로 계산해 합이 맞게 하세요.")
LCX, LCY, LR = 3.45, 4.3, 2.22
orb(s, LCX - 1.2, LCY - 1.0, 2.6, PNK, 0.62)
orb(s, LCX + 1.5, LCY + 1.2, 2.2, VIO, 0.5)
orb(s, LCX - 1.6, LCY + 1.6, 1.8, MNT, 0.45)
lens(s, LCX, LCY, LR, "light", rim=1.25, name="lens-panel")
DS = 3.5
cd = CategoryChartData()
cd.categories = [u[0] for u in USE]
cd.add_series("비중(%)", [u[1] for u in USE], number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(LCX - DS / 2), E(LCY - DS / 2), E(DS), E(DS), cd).chart
chart_base(ch, 9, INK2, plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "68")
ser = ch.plots[0].series[0]
for i, col in enumerate((INK, MID, MID_T)):
    fill_of(ser.points[i].format, col, line=WHT, lw=1.5)
chart_fonts(ch)
text(s, LCX - 1.1, LCY - 0.5, 2.2, 0.7, P(num_unit("6.4", "시간", 40, 14, INK, f="semi", spc=-1), a="c", lsp=44),
     wrap=False, check=False)
text(s, LCX - 1.1, LCY + 0.2, 2.2, 0.22, P("하루 평균 · 12주 차", S("reg", 9, INK2), a="c"), wrap=False, check=False)
rx = cx(6) + 0.2
rw = CR - rx
text(s, rx, CT + 0.05, 2, 0.2, P("쓰임", lbl(7.5, INK2, 1.4)), wrap=False, check=False)
text(s, CR - 2.4, CT + 0.05, 2.4, 0.2, P("하루 시간", lbl(7.5, INK2, 1.4), a="r"), wrap=False, check=False)
for i, ((nm, p, d), hrs, col) in enumerate(zip(USE, USE_H, (INK, MID, MID_T))):
    y = CT + 0.35 + i * 1.42
    line(s, rx, y, CR, y, INK if i == 0 else MID_T, 0.75 if i == 0 else 0.5)
    text(s, rx, y + 0.1, 2.3, 1.0, P(num_unit(str(p), "%", 54, 18, INK, f="thin" if i else "light", spc=-1.5), lsp=58),
         wrap=False, check=False)
    dot(s, rx + 2.35, y + 0.42, 0.13, col)
    text(s, rx + 2.55, y + 0.25, 2.6, 0.32, P(nm, S("semi", 15, INK, spc=-0.3)), check=False)
    text(s, rx + 2.55, y + 0.64, 2.85, 0.5, P(d, S("reg", 10, INK2), ls=1.4))
    text(s, CR - 1.2, y + 0.22, 1.2, 0.4, P(num_unit(f"{hrs:.1f}", "시간", 18, 10, INK, f="reg", uf="reg", spc=-0.3), a="r"),
         wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 14 순환 — 앱 생태계 (다크)
# ════════════════════════════════════════════════════════════════════
s = dark("앱이 늘수록 렌즈는 더 오래 머문다.", "엘리라 OS", sec=3,
         dek="개발사가 앱을 만들고, 앱이 착용 시간을 늘리고, 매출이 다시 개발사로 돌아간다. 출시일에 앱 320개가 함께 열린다.",
         src="주: 개발사 수는 2027년 2월 개발자 프리뷰 등록 기준. 개발사 몫 85%는 첫해 연 매출 10억 원까지 적용\n출처: 엘리라 개발자 플랫폼",
         notes="[레이아웃 02 본문 · 다크 글래스 — 순환 + 막대 목록] 원 궤도 위 노드 4개와 원호 화살표(도형)로 만든 순환도입니다. 노드는 숫자가 주인공인 작은 유리 칩. 오른쪽 범주 막대는 도형이며 합계가 320이 되게 유지하세요.")
OCX, OCY, ORR = 4.0, 4.38, 1.92
orb(s, OCX, OCY, 2.9, VIO, 0.42)
ring(s, OCX, OCY, ORR, WHT, 0.75, 0.22)
for a1, a2 in ((290, 340), (20, 70), (110, 160), (200, 250)):
    arc(s, OCX, OCY, ORR, a1, a2, WHT, w=1.5, alpha=0.9, tail="triangle", name="cycle-arrow")
lens(s, OCX, OCY, 0.95, "clear", rim=1.0, rings=1)
text(s, OCX - 0.9, OCY - 0.26, 1.8, 0.52, [P("엘리라 OS", S("semi", 12, WHT), a="c"), P("Clear", S("light", 10, DIM_D, spc=1.5), a="c")],
     check=False)
nodes = [(270, f"{DEVS:,}", "곳", "개발사"), (0, str(APPS_T), "개", "출시일 앱"), (90, f"{WEAR}", "시간", "하루 착용"),
         (180, f"{DEV_SHARE}", "%", "개발사 몫")]
for ang, n, u, lab in nodes:
    nx = OCX + ORR * math.cos(math.radians(ang))
    ny = OCY + ORR * math.sin(math.radians(ang))
    nw, nh = 1.62, 0.84
    glass(s, nx - nw / 2, ny - nh / 2, nw, nh, "dark", r=0.16, rim=1.0)
    text(s, nx - nw / 2, ny - 0.34, nw, 0.44, P(num_unit(n, u, 22, 10, WHT, f="light", uf="reg", spc=-0.5), a="c", lsp=26),
         wrap=False, check=False)
    text(s, nx - nw / 2, ny + 0.1, nw, 0.2, P(lab, S("reg", 9, DIM_D), a="c"), wrap=False, check=False)
rx = cx(8) - 0.1
rw = CR - rx
glass(s, rx, CT, rw, CB - CT, "dark")
ix, iw = rx + 0.38, rw - 0.76
text(s, ix, CT + 0.32, iw, 0.2, P("출시일 앱 구성", lbl(7.5, DIM_D, 1.4)), wrap=False, check=False)
text(s, ix, CT + 0.32, iw, 0.2, P("개", lbl(7.5, DIM_D, 1.4), a="r"), wrap=False, check=False)
bmax = max(v for _, v in APPS)
for i, (nm, v) in enumerate(APPS):
    y = CT + 0.78 + i * 0.56
    on = i == 0
    text(s, ix, y, iw - 0.6, 0.24, P(nm, S("semi" if on else "reg", 10.5, WHT)), check=False)
    text(s, ix + iw - 0.6, y, 0.6, 0.24, P(str(v), S("semi" if on else "reg", 10.5, WHT), a="r"), check=False)
    box(s, ix, y + 0.3, (iw - 0.7) * v / bmax, 0.07, fill=WHT if on else MID, shape="round", adj=[0.5])
yt = CT + 0.78 + 6 * 0.56 + 0.05
line(s, ix, yt, ix + iw, yt, WHT, 0.75)
text(s, ix, yt + 0.1, iw, 0.24, P([("합계", S("med", 10.5, WHT))]), check=False)
text(s, ix, yt + 0.04, iw, 0.36, P(num_unit(str(APPS_T), "개", 18, 10, WHT, f="semi", uf="reg", spc=-0.3), a="r"),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 15 인용 — 유리 슬래브
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[레이아웃 05 쇼피스 · 라이트 — 인용] 큰 유리 슬래브 한 장 위에 인용 2줄(38pt). 뒤의 오브 3색이 유리 너머로 비치는 것이 이 장의 비주얼이니 오브를 지우지 마세요. 인용은 실제 발언자 이름·직함과 함께, 40자 안팎으로 줄입니다.")
kicker(s, "엘리라 OS", 3)
orb(s, 3.4, 2.2, 3.9, PNK, 0.85)
orb(s, 9.8, 5.6, 4.0, VIO, 0.8)
orb(s, 12.0, 1.4, 2.8, SKY, 0.7)
orb(s, 1.4, 6.8, 2.4, MNT, 0.6)
glass(s, 1.35 - OFF, 1.25 - OFF, 10.6, 4.95, "veil", r=0.35)
glass(s, 1.35, 1.25, 10.6, 4.95, "light", r=0.35, rim=1.25)
lens(s, 11.6, 5.9, 0.85, "clear", rings=1)
text(s, 2.0, 1.55, 1.6, 1.4, P("“", S("thin", 150, VIO), lsp=150), wrap=False, check=False)
text(s, 2.05, 2.75, 9.4, 1.6, P("보고 있다는 사실조차 잊게 하는 화면.\n우리가 만들고 싶은 컴퓨터는 그것뿐이다.", S("semi", 38, INK, spc=-1.3), ls=1.22))
line(s, 2.05, 4.72, 2.55, 4.72, INK, 1.0)
text(s, 2.05, 4.88, 6, 0.3, P([("한서윤", S("semi", 13, INK)), ("   엘리라 공동창업자 · CEO", S("reg", 12, INK2))]), wrap=False, check=False)
text(s, 2.05, 5.24, 6, 0.2, P("ELYRA VISION 2027 기조연설에서", S("reg", 9, INK2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 간지 04
# ════════════════════════════════════════════════════════════════════
divider(4, "출시와 가격", "세 가지 모델을 4월 22일 국내에 먼저 내놓는다. 사전 주문은 오늘 오후 2시에 연다.",
        [("17", "세 모델, 차이는 시야각과 밝기"), ("18", "연말까지 7개국"), ("19", "599,000원부터")],
        "[레이아웃 03 간지 · 메시 렌즈] 장 색 오브를 민트로 바꾼 마지막 간지입니다. 장이 늘면 'SECTION 0N / 0M' 표기를 함께 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 17 표 — 모델 비교
# ════════════════════════════════════════════════════════════════════
s = light("세 모델, 차이는 시야각과 밝기에 있다.", "출시와 가격", sec=4,
          dek="기본형 렌즈에 도수 렌즈를 맞춘 Rx, 더 넓고 밝게 보는 프로. 칩과 운영체제는 같다.",
          src="주: 배터리는 화면 표시 30%·촬영 5% 조건의 일반 사용 기준. Rx 가격 = 렌즈 + 도수 렌즈 150,000원\n출처: 엘리라 제품 사양서 v1.0(2027.03)",
          notes="[레이아웃 04 본문 · 라이트 글래스 — 비교 표] 네이티브 표(스타일 없음) + 기본 모델 열 뒤의 유리 칩 강조. 행 구분은 MID 틴트 0.5pt, 머리 행 아래는 INK 0.75pt. 강조 열을 바꾸면 유리 칩(highlight-column)을 그 열 위치로 옮기세요.")
orb(s, 11.4, 2.4, 3.0, MNT, 0.5)
orb(s, 1.4, 6.6, 2.6, SKY, 0.42)
glass(s, ML, CT, CW, CB - CT, "light")
cols = [2.55, 2.96, 2.96, 2.96]
tx0 = ML + 0.35
hl = box(s, tx0 + cols[0] + 0.04, CT + 0.14, cols[1] - 0.08, CB - CT - 0.28, shape="round", adj=[0.06], name="highlight-column")
set_fill(hl, grad=[(0, VIO_T, 0.9), (1, SKY_T, 0.7)], angle=60)
grad_line(hl, RIM, angle=60, w=1.0)
specs = [("무게", "38g", "39g", "44g"), ("시야각(대각)", "30°", "30°", "42°"), ("최대 밝기", "1,500니트", "1,500니트", "3,000니트"),
         ("배터리(일반 사용)", "8시간", "8시간", "10시간"), ("카메라", "12MP", "12MP", "48MP"), ("칩", "E1", "E1", "E1 Pro"),
         ("저장 공간", "64GB", "64GB", "128GB"), ("도수 렌즈", "별도 구매", "맞춤 포함 −8.0~+4.0D", "별도 구매"),
         ("색상", "3가지", "3가지", "2가지")]
rows_h = [0.78] + [0.355] * len(specs)
tb = Table(s, tx0, CT + 0.2, cols, rows_h, name="spec-table")
tb.cell(0, 0, P("사양", lbl(7.5, INK2, 1.4)), anchor="b", mb=0.1)
for c, (nm, pr) in enumerate((("렌즈", PRICE["렌즈"]), ("렌즈 Rx", PRICE["렌즈 Rx"]), ("렌즈 프로", PRICE["렌즈 프로"])), 1):
    tb.cell(0, c, [P(nm, S("semi", 17, INK, spc=-0.4)), P(f"{N(pr)}원", S("reg", 10.5, INK2), sb=2)], anchor="b", mb=0.1, ml=0.2)
tb.hline(0, INK, 0.75)
for r, row in enumerate(specs, 1):
    tb.cell(r, 0, P(row[0], S("reg", 10.5, INK2)))
    for c in (1, 2, 3):
        v = row[c]
        diff = c == 3 and v != row[1]
        tb.cell(r, c, P(v, S("semi" if diff else "reg", 11, INK)), ml=0.2)
    if r < len(specs):
        tb.hline(r, MID_T, 0.5)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 18 타임라인 — 출시 일정 (다크)
# ════════════════════════════════════════════════════════════════════
s = dark("4월 22일 국내 출시, 연말까지 7개국.", "출시와 가격", sec=4,
         dek="오늘 사전 주문을 열고, 9월 엘리라 OS 1.1에서 오프라인 번역 언어를 24개로 늘린다.",
         src="주: 날짜는 2027년 기준이며 국가별 인증 일정에 따라 바뀔 수 있다. 막대 위치는 날짜에 비례\n출처: 엘리라 사업개발실 출시 계획(2027.03)",
         notes="[레이아웃 02 본문 · 다크 글래스 — 날짜 비례 타임라인] 마일스톤 x = 시작 + (날짜 − 3월 1일)/305일 × 축 길이. '오늘'만 렌즈 마커(시그니처), 나머지는 흰 점. 아래 단계 막대는 장 색 유리 칩이며 끝 날짜를 마일스톤과 맞춥니다.")
AX0, AX1, AY = ML + 0.3, CR - 0.3, 4.12
ALEN = AX1 - AX0
rail = box(s, AX0, AY - 0.05, ALEN, 0.1, shape="round", adj=[0.5], name="timeline-rail")
set_fill(rail, grad=[(0, WHT, 0.5), (1, WHT, 0.15)], angle=0)
doy = lambda m, d: [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334][m - 1] + d
xd = lambda m, d: AX0 + (doy(m, d) - doy(3, 1)) / (doy(12, 31) - doy(3, 1)) * ALEN
for m in range(3, 13):
    xm = xd(m, 1)
    line(s, xm, AY + 0.12, xm, AY + 0.2, DIM_D, 0.5)
    text(s, xm + 0.04, AY + 0.22, 0.6, 0.18, P(f"{m}월", S("reg", 8, DIM_D)), wrap=False, check=False)
ms_ = [((3, 18), "03.18 · 오늘", "공개·사전 주문", "엘리라 하우스와 온라인 동시", True, "up"),
       ((4, 22), "04.22", "국내 출시", "1개국 · 직영점 6곳·온라인", False, "dn"),
       ((6, 10), "06.10", "일본·싱가포르", "누적 3개국", False, "up"),
       ((9, 15), "09.15", "엘리라 OS 1.1", "오프라인 번역 24개 언어", False, "dn"),
       ((10, 20), "10.20", "미국·영국·독일·프랑스", "누적 7개국", False, "up")]
for (m, d), dt, ev, sub, today, side_ in ms_:
    x_ = xd(m, d)
    if today:
        lens(s, x_, AY, 0.3, "clear", rim=1.0, sheen=False)
        dot(s, x_, AY, 0.16, WHT)
    else:
        dot(s, x_, AY, 0.13, WHT, line_c=NIGHT, lw=1.5)
    if side_ == "up":
        line(s, x_, AY - 0.36, x_, AY - 1.0, WHT, 0.5)
        y0 = AY - 1.95
    else:
        line(s, x_, AY + 0.45, x_, AY + 0.95, WHT, 0.5)
        y0 = AY + 1.0
    text(s, x_ - 0.02, y0, 2.6, 0.22, P(dt, S("semi", 10, WHT if not today else WHT, spc=0.4)), wrap=False, check=False)
    text(s, x_ - 0.02, y0 + 0.27, 3.0, 0.34, P(ev, S("semi", 15, WHT, spc=-0.3)), wrap=False, check=False)
    text(s, x_ - 0.02, y0 + 0.62, 2.6, 0.22, P(sub, S("reg", 9.5, DIM_D)), wrap=False, check=False)
phases = [((3, 18), (4, 22), "사전 주문", VIO), ((4, 22), (6, 10), "국내 판매", SKY), ((6, 10), (10, 20), "해외 1차", PNK),
          ((10, 20), (12, 31), "해외 2차", MNT)]
py_ = 6.08
for (m1, d1), (m2, d2), lab, col in phases:
    x1, x2 = xd(m1, d1), xd(m2, d2)
    b_ = box(s, x1 + 0.02, py_, x2 - x1 - 0.04, 0.3, shape="round", adj=[0.5])
    set_fill(b_, grad=[(0, col, 0.78), (1, col, 0.45)], angle=0)
    grad_line(b_, RIM, angle=60, w=0.75)
    text(s, x1 + 0.14, py_ + 0.05, x2 - x1 - 0.2, 0.2, P(lab, S("semi", 8.5, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 19 가격 — 거대 숫자
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[레이아웃 05 쇼피스 · 라이트 — 가격 공개] 거대 숫자(Pretendard Thin 170pt)와 '원부터'(40pt)의 대비. 아래 한 줄은 다른 모델 가격으로, 표(17장)와 같은 값이어야 합니다. 렌즈 스택 2장은 표지 모티프의 축소 변주입니다.")
kicker(s, "출시와 가격", 4)
orb(s, 10.6, 2.6, 3.6, MNT, 0.62)
orb(s, 12.6, 5.6, 2.8, SKY, 0.5)
orb(s, 8.4, 0.6, 2.2, VIO, 0.36)
lens(s, 10.2, 2.75, 1.75, "clear")
lens(s, 11.55, 3.55, 1.75, "clear", rings=2)
text(s, ML, 1.3, 6, 0.3, P("엘리라 렌즈", S("semi", 16, INK, spc=-0.2)), wrap=False, check=False)
text(s, 0.42, 1.65, 12.0, 2.6, P(num_unit(N(PRICE["렌즈"]), "원부터", 170, 40, INK, spc=-7), lsp=180), wrap=False, check=False,
     name="giant-number")
text(s, ML, 4.45, 9, 0.4, P([("4월 22일 출시", S("semi", 18, INK, spc=-0.3)), ("   ·   오늘 오후 2시부터 사전 주문", S("reg", 16, INK2))]),
     wrap=False, check=False)
line(s, ML, 5.35, ML + 7.4, 5.35, INK, 0.75)
for k, (nm, sub) in enumerate((("렌즈 Rx", "도수 렌즈 맞춤 포함"), ("렌즈 프로", "시야각 42° · 3,000니트"))):
    x_ = ML + k * 3.7
    text(s, x_, 5.5, 3.4, 0.26, P(nm, S("semi", 12, INK)), wrap=False, check=False)
    text(s, x_, 5.8, 3.4, 0.4, P(num_unit(N(PRICE[nm]), "원", 24, 11, INK, f="light", uf="reg", spc=-0.5)), wrap=False, check=False)
    text(s, x_, 6.25, 3.4, 0.2, P(sub, S("reg", 9, INK2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 렌즈가 하나로 겹친다
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_STAGE, notes="[레이아웃 01 스테이지 · 다크 — 마무리] 표지의 렌즈 스택 3장이 한 점으로 모인 동심 렌즈입니다(초점). 제목 플레이스홀더는 결론 한 문장, 거대 단어는 표지와 같은 단어로 맞춥니다. 연락처·질의응답 안내만 남기고 다른 정보는 넣지 않습니다.")
orb(s, 9.5, 3.4, 4.6, VIO, 0.85)
orb(s, 12.6, 0.4, 2.8, SKY, 0.7)
orb(s, 7.2, 7.4, 3.0, PNK, 0.7)
orb(s, 12.4, 7.2, 2.6, MNT, 0.66)
for k, rr in enumerate((2.75, 2.75, 2.75)):
    lens(s, 9.55 + (k - 1) * 0.12, 3.45 + (k - 1) * 0.06, rr, "clear" if k < 2 else "veil", rim=1.25, rings=4 if k == 2 else 0,
         sheen=k == 2, name=f"lens-focus-{k+1}")
dot(s, 9.55, 3.45, 0.12, WHT)
text(s, 0.36, 3.86, 9.2, 2.9, P("Clear.", S("light", 196, WHT, spc=-8), lsp=210), wrap=False, check=False, name="giant-word")
text(s, ML, 0.55, 6, 0.24, P([("ELYRA", S("semi", 10, WHT, spc=5)), ("     VISION 2027", lbl(8.5, DIM_D, 2.2, "med"))]),
     wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("보는 것이\n곧 컴퓨터가 된다.", S("semi", 40, WHT, spc=-1.2), ls=1.06))
fill_tf(s.placeholders[1].text_frame, P("이제 질문을 받겠습니다.", S("reg", 14, DIM_D), ls=1.4))
line(s, ML, 6.86, ML + 0.5, 6.86, WHT, 1.0)
text(s, ML, 6.98, 9, 0.22, P("press@elyra.example   ·   elyra.example/vision   ·   사전 주문 오늘 14:00", S("med", 9, DIM_D, spc=0.4)),
     wrap=False, check=False)

# ── 저장 ────────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
names = ["cover", "agenda", "big-number-open", "section-divider-01", "hero-column-chart", "line-chart-dark",
         "section-divider-02", "exploded-layers", "weight-scale-crop", "latency-pipeline", "positioning-matrix",
         "section-divider-03", "donut-lens", "ecosystem-cycle", "quote-glass", "section-divider-04",
         "model-compare-table", "launch-timeline", "price-reveal", "closing"]
assert len(names) == len(D.prs.slides), (len(names), len(D.prs.slides))
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 4, 3, 5, 8, 9], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
