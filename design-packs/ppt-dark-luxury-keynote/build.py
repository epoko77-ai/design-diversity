# -*- coding: utf-8 -*-
"""ppt-dark-luxury-keynote — renewal v5 네이티브 템플릿 (20장).
장르: 하이엔드 하우스의 VIP 프라이빗 언베일링 키노트.
가상 하우스 '메종 오르벨(MAISON ORVEL)'이 컬렉션 「녹턴(NOCTURNE)」 — GT(자동차)·28(요트)·30(싱글 캐스크) — 을
배정이 끝난 오너와 초대 손님에게 처음 공개하는 밤.
시그니처 모티프: '골드 스티치 심(GOLD STITCH SEAM)' — 0.5pt 골드 헤어라인 + 0.065in 옆 롱대시 스티치.
재질 필드(카본·티타늄·나파·티크·래커·오크)를 네이티브 패턴 채움 + 방사형 조명 + 비네트로 만든다.
실행: python3 build.py → template.pptx
"""
import os, sys, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_PATTERN, MSO_LINE_DASH_STYLE
from pptx.util import Pt
from lxml import etree
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json hex 그대로 + 같은 계열 명도 단계) ─────────────
BG, SURF, TXT, MUT, GOLD, DL, DD, MONO = "0B0B0C", "1A1A1C", "EDEAE3", "8E8A82", "C9A36A", "3A3A3C", "8E8A82", "232326"


def shade(f):          # 골드의 셰이드(검정 혼합) — 따뜻한 조명톤 필드용
    return "%02X%02X%02X" % tuple(int(c * f) for c in (0xC9, 0xA3, 0x6A))


def tint(f):           # 골드의 틴트(흰색 혼합)
    return "%02X%02X%02X" % tuple(int(c + (255 - c) * f) for c in (0xC9, 0xA3, 0x6A))


G_DK, G_LT = shade(0.70), tint(0.40)                 # 8C724A / DFC8A6
WOOD1, WOOD2, WOOD3 = shade(0.11), shade(0.19), shade(0.30)
OAK1, OAK3 = shade(0.09), shade(0.24)
KEYW = shade(0.30)                                    # 따뜻한 키 라이트
N2, N3 = "151517", "2A2A2D"

THEME = {
    "name": "Dark Luxury Keynote",
    "colors": {"dk1": BG, "lt1": TXT, "dk2": SURF, "lt2": MUT, "accent1": GOLD, "accent2": DD,
               "accent3": DL, "accent4": G_LT, "accent5": G_DK, "accent6": MONO,
               "hlink": GOLD, "folHlink": MUT},
    "major": "Cormorant Garamond Light", "minor": "Pretendard Light",
}

W, H = 13.333, 7.5
ML, MR = 0.75, 12.583
CW = MR - ML

# ── 폰트: Cormorant Garamond(라틴) + Noto Serif KR(한글 헤딩) / Pretendard(Inter 대체, 캡션·본문·데이터) ─
D3 = face("cormorantgaramond", 300, ea="notoserifkr")
D4 = face("cormorantgaramond", 400, ea="notoserifkr")
D5 = face("cormorantgaramond", 500, ea="notoserifkr")


def CAP(c=MUT, s=10):
    return S("reg", s, c, spc=2.2)


SRC = S("light", 10, MUT)
B11 = S("light", 11, MUT)
B13 = S("light", 13, MUT)
B13T = S("light", 13, TXT)
SER14 = S(D4, 14, TXT)
SER20 = S(D4, 20, TXT)

D = Deck(THEME)
D.prs.core_properties.title = "다크 럭셔리 키노트 — VIP 언베일링 템플릿"
D.prs.core_properties.author = "design-diversity"
L1, L2, L3, L4 = "01 표지 · 녹턴", "02 본문 · 골드 헤어라인", "03 간지 · 재질 패널", "04 무대 · 풀블리드"
D.keep_layouts({0: L1, 5: L2, 2: L3, 6: L4})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1800")
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BG)
for lo in D.layouts.values():
    bg(lo, BG)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L1]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE)[0], 0.84, 1.30, 11.9, 2.95, 132, D3, TXT, spc=12, ls=1.0,
                  anchor="b", prompt="NOCTURNE")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE)[0], 0.9, 4.62, 8.6, 0.55, 28, D3, TXT, ls=1.1,
                  prompt="컬렉션 이름 — 한 줄 로그라인")
lo = D.layouts[L2]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.56, 10.6, 1.08, 28, D3, TXT, ls=1.12, anchor="b",
                  prompt="결론을 한 문장으로 (최대 2줄)")
lo = D.layouts[L3]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 8.85, 2.42, 3.85, 1.45, 48, D3, TXT, ls=1.08, anchor="b",
                  prompt="장 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 8.85, 4.02, 3.85, 0.45, 20, D4, MUT, ls=1.15,
                  prompt="English chapter line")

sc = D.scratch()
D.move_to_layout(text(sc, 8.08, 0.40, 4.5, 0.2, P("NOCTURNE  ·  COLLECTION MMXXVII", CAP(), a="r"), wrap=False, check=False), L2)
D.move_to_layout(text(sc, 8.9, 6.80, 3.05, 0.2, P("MAISON ORVEL", CAP(), a="r"), wrap=False, check=False), L2)
for ln_ in (L2, L3, L4):
    D.move_to_layout(D.field_box(sc.shapes, 12.03, 6.76, 0.55, 0.24, S(D4, 11, TXT if ln_ == L2 else MUT)), ln_)


# ── 로컬 헬퍼 (kit 제안 후보: patt · radial · outline_runs · front · seam) ──────────
def layer(s, x, y, w, h):
    return box(s, x, y, w, h)


def patt(shape, prst, fg, fa=1.0):
    """네이티브 패턴 채움(재질 텍스처). 배경색은 투명."""
    f = shape.fill
    f.patterned()
    f.pattern = prst
    f.fore_color.rgb = rgb(fg)
    f.back_color.rgb = rgb("000000")
    pf = shape._element.spPr.find(qn("a:pattFill"))
    for tag, a in (("a:fgClr", fa), ("a:bgClr", 0.0)):
        clr = pf.find(qn(tag)).find(qn("a:srgbClr"))
        if a < 1:
            etree.SubElement(clr, qn("a:alpha")).set("val", str(int(a * 100000)))


def radial(shape, stops, fx=0.5, fy=0.5):
    """초점이 이동된 방사형 그라디언트(조명 웅덩이·비네트)."""
    set_fill(shape, grad=stops, kind="circle")
    ftr = shape._element.spPr.find(qn("a:gradFill")).find(qn("a:path")).find(qn("a:fillToRect"))
    ftr.set("l", str(int(fx * 100000))); ftr.set("t", str(int(fy * 100000)))
    ftr.set("r", str(int((1 - fx) * 100000))); ftr.set("b", str(int((1 - fy) * 100000)))


def outline_runs(shape, color, w=0.75):
    """글자를 헤어라인 윤곽(각인)으로: rPr = ln → noFill → … 순서."""
    for r in shape._element.iter(qn("a:rPr")):
        for f in r.findall(qn("a:solidFill")):
            r.remove(f)
        ln = etree.Element(qn("a:ln")); ln.set("w", str(int(w * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        r.insert(0, ln)
        ln.addnext(etree.Element(qn("a:noFill")))
    return shape


def front(shape):
    el = shape._element
    tree = el.getparent()
    tree.remove(el)
    tree.append(el)


def seam(s, x1, y1, x2, y2, off=0.065, c1=GOLD, c2=G_DK):
    """시그니처: 골드 스티치 심 = 0.5pt 실선 + 옆 0.75pt 롱대시 스티치."""
    line(s, x1, y1, x2, y2, c1, w=0.5)
    if abs(y1 - y2) < 1e-6:
        line(s, x1, y1 + off, x2, y2 + off, c2, w=0.75, dash="lgdash")
    else:
        line(s, x1 + off, y1, x2 + off, y2, c2, w=0.75, dash="lgdash")


def corners(s, x, y, w, h, L=0.22, c=G_DK, lw=0.5):
    for cx, cy, dx, dy in ((x, y, 1, 1), (x + w, y, -1, 1), (x, y + h, 1, -1), (x + w, y + h, -1, -1)):
        line(s, cx, cy, cx + dx * L, cy, c, w=lw)
        line(s, cx, cy, cx, cy + dy * L, c, w=lw)


def planks(s, x, y, w, h, pitch=0.21):
    i = 1
    while y + i * pitch < y + h - 0.02:
        yy = y + i * pitch
        l_ = line(s, x, yy, x + w, yy, "050505", w=1.0); line_alpha(l_, 0.75)
        jx = x + (i * 0.83) % 1.6 + 0.2
        while jx < x + w - 0.08:
            l2 = line(s, jx, yy - pitch, jx, yy, "050505", w=0.75); line_alpha(l2, 0.6)
            jx += 1.55 + (i % 3) * 0.4
        i += 1


TI_BANDS = ["1D1D20", "27272B", "1A1A1D", "2F2F33", "202024", "2A2A2E", "18181B", "2C2C30", "1E1E21",
            "333337", "1B1B1E", "28282C", "1F1F22", "2D2D31", "1C1C1F"]


def tonal(s, x, y, w, h, base, stops, angle=90):
    """불투명 그라디언트 금지(PowerPoint PDF가 선형 8비트로 양자화해 어두운 톤이 남색 띠로 깨짐).
    → 단색 바탕 + 투명도 그라디언트 레이어로 톤을 만든다."""
    b = box(s, x, y, w, h, fill=base)
    set_fill(layer(s, x, y, w, h), grad=stops, angle=angle)
    return b


TI_ALPHA = [0.15, 0.35, 0.05, 0.45, 0.2, 0.4, 0.0, 0.42, 0.12, 0.55, 0.05, 0.38, 0.18, 0.48, 0.1]


def material(s, x, y, w, h, kind, fx=0.5, fy=0.3, key=0.55, vig=0.9, warm=False):
    if kind == "carbon":
        b = tonal(s, x, y, w, h, "0D0D0F", [(0, "1E1E21", 0.7), (0.5, "1E1E21", 0.0), (1, "1E1E21", 0.45)], 35)
        patt(layer(s, x, y, w, h), MSO_PATTERN.WEAVE, "3A3A40", 0.9)
    elif kind == "titanium":
        n = len(TI_ALPHA)
        b = tonal(s, x, y, w, h, "18181B", [(i / (n - 1), "3E3E42", a) for i, a in enumerate(TI_ALPHA)], 90)
        patt(layer(s, x, y, w, h), MSO_PATTERN.NARROW_HORIZONTAL, "4A4A4E", 0.25)
    elif kind == "leather":
        b = tonal(s, x, y, w, h, "0F0F11", [(0, "1F1F22", 0.65), (1, "1F1F22", 0.0)], 60)
        patt(layer(s, x, y, w, h), MSO_PATTERN.SMALL_CONFETTI, "2E2E33", 0.9)
    elif kind == "teak":
        b = tonal(s, x, y, w, h, WOOD1, [(0, WOOD2, 0.0), (0.5, WOOD2, 0.9), (1, WOOD2, 0.0)], 0)
        patt(layer(s, x, y, w, h), MSO_PATTERN.LIGHT_HORIZONTAL, WOOD3, 0.45)
        planks(s, x, y, w, h)
    elif kind == "lacquer":
        b = tonal(s, x, y, w, h, BG, [(0, "19191B", 0.85), (1, "19191B", 0.0)], 90)
        set_fill(layer(s, x, y, w, h), grad=[(0, TXT, 0), (0.42, TXT, 0), (0.5, TXT, 0.055), (0.58, TXT, 0), (1, TXT, 0)], angle=28)
    elif kind == "oak":
        b = tonal(s, x, y, w, h, BG, [(0, OAK1, 1.0), (1, OAK1, 0.0)], 90)
        patt(layer(s, x, y, w, h), MSO_PATTERN.DIVOT, OAK3, 0.85)
    kc = KEYW if (warm or kind in ("teak", "oak")) else "4A4A4E"
    radial(layer(s, x, y, w, h), [(0, kc, key), (0.55, kc, key * 0.22), (1, kc, 0)], fx, fy)
    radial(layer(s, x, y, w, h), [(0, BG, 0), (0.5, BG, 0.3), (1, BG, vig)], fx, fy)
    return b


def kicker(s, txt, x=ML, y=0.40, w=6.5, c=GOLD):
    text(s, x, y, w, 0.2, P(txt, CAP(c)), wrap=False, check=False)


def source(s, txt, w=8.0):
    text(s, ML, 6.52, w, 0.42, P(txt, SRC, ls=1.15), anchor="b")


def head(s, title, x=ML, w=10.6, y=0.56, h=1.08):
    t = s.shapes.title
    t.left, t.top, t.width, t.height = E(x), E(y), E(w), E(h)
    para = P(title, S(D3, 28, TXT), ls=1.12)
    fill_tf(t.text_frame, para)
    _check_fit(para, w, h, label="title")


def body_ph(s):
    return [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]


def axis_seam(s, x1, x2, y):
    seam(s, x1, y, x2, y)


NAMES = []


def new(layout, name, notes):
    NAMES.append(name)
    return D.slide(layout, notes)


# ═════════════ 01 표지 ═════════════
s = new(L1, "cover",
        "[01 표지 · 녹턴] 거대 컬렉션명은 제목 플레이스홀더다 — 영문 대문자 8자 안팎으로 교체한다. "
        "카본 재질 필드와 화면을 가로지르는 골드 스티치 심은 덱의 시그니처이니 지우지 말고, 메타 3칸(HOUSE·VENUE·DATE)과 게스트 번호만 바꾼다.")
material(s, 0, 0, W, H, "carbon", fx=0.80, fy=0.24, key=0.6)
sh = layer(s, 0, 0, W, H)
set_fill(sh, grad=[(0, BG, 0.92), (0.40, BG, 0.70), (0.78, BG, 0.0), (1, BG, 0.0)], angle=0)
box(s, 0.35, 0.35, W - 0.7, H - 0.7, line=GOLD, lw=0.5)
corners(s, 0.55, 0.55, W - 1.1, H - 1.1, L=0.3)
kicker(s, "MAISON ORVEL   ·   PRIVATE UNVEILING   ·   04 . XII . MMXXVI", x=0.9, y=1.05, w=8)
seam(s, 0.35, 4.36, W - 0.35, 4.36)
fill_tf(s.shapes.title.text_frame, P("NOCTURNE", S(D3, 132, TXT, spc=12), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("녹턴 — 어둠을 위해 만든 세 개의 사물", S(D3, 28, TXT), ls=1.1))
_check_fit(P("NOCTURNE", S(D3, 132, TXT, spc=12)), 11.9, 2.95, label="cover title")
line(s, 0.9, 5.55, 8.9, 5.55, GOLD, w=0.5)
line(s, 0.9, 6.35, 8.9, 6.35, GOLD, w=0.5)
for xx in (3.4, 6.35):
    line(s, xx, 5.55, xx, 6.35, GOLD, w=0.5)
for xx, cap_, val in ((0.9, "HOUSE", "메종 오르벨"), (3.6, "VENUE", "서울 한남 · 프라이빗 살롱"), (6.55, "DATE", "2026. 12. 04  19:30")):
    text(s, xx, 5.68, 2.6, 0.2, P(cap_, CAP()), wrap=False, check=False)
    text(s, xx, 5.92, 2.75, 0.32, P(val, SER14))
text(s, 9.3, 6.08, 3.18, 0.2, P("GUEST  N° 047  OF  120", CAP(G_DK), a="r"), wrap=False, check=False)
text(s, 9.3, 5.78, 3.18, 0.25, P("By invitation only", S(D4, 14, MUT), a="r"))
text(s, 11.25, 3.62, 3.0, 0.25, P("CARBON TWILL 2×2  ·  0.2 MM  ·  24 PLIES", CAP(G_DK), a="c"), rot=270, check=False)
front(s.shapes.title); front(s.placeholders[1])

# ═════════════ 02 프로그램(목차) ═════════════
s = new(L2, "programme-agenda",
        "[02 본문 · 골드 헤어라인] 목차를 그날 밤의 프로그램 카드로 쓴다. 행은 로마 숫자 · 장 제목 · 한 줄 요약 · 시각 순서이고, "
        "시각과 분량(MIN)의 합이 전체 러닝타임과 맞아야 한다. 왼쪽 나파 가죽 패널은 장정(裝幀) 역할이므로 문구만 바꾼다.")
material(s, 0, 0, 4.65, H, "leather", fx=0.35, fy=0.25, key=0.5)
box(s, 0.3, 0.3, 4.05, H - 0.6, line=G_DK, lw=0.75, dash="lgdash")
seam(s, 4.65, 0, 4.65, H)
kicker(s, "PROGRAMME   ·   19:30 — 20:44", x=0.75, y=0.85, w=3.6)
text(s, 0.72, 3.2, 3.7, 1.7, P("The\nEvening", S(D3, 54, TXT, spc=1), ls=0.95), anchor="b", check=False)
line(s, 0.75, 5.0, 1.75, 5.0, GOLD, w=0.5)
text(s, 0.75, 5.2, 3.4, 0.9, P("74분, 네 개의 장.\n이어서 캐스크 라운지에서 녹턴 30을 처음 엽니다.", B13, ls=1.4))
head(s, "오늘 밤의 순서 — 네 개의 장, 74분", x=5.35, w=7.2)
ROWS = [("I", "어둠의 언어", "THE HOUSE", "37년, 86척 — 하우스가 걸어온 길", "19:30", "18 MIN"),
        ("II", "세 개의 녹턴", "THE COLLECTION", "GT · 28 · 30, 처음 공개하는 세 사물", "19:48", "22 MIN"),
        ("III", "장인의 시간", "THE CRAFT", "여섯 가지 재질, 한 대에 1,800시간", "20:10", "18 MIN"),
        ("IV", "소유의 의식", "THE RITUAL", "초대에서 인도까지 26주와 배정 조건", "20:28", "16 MIN")]
line(s, 5.35, 2.0, MR, 2.0, GOLD, w=0.5)
for r, (rn, t_, en, d_, tm, du) in enumerate(ROWS):
    y = 2.0 + r * 1.02
    text(s, 5.35, y + 0.14, 0.85, 0.7, P(rn, S(D3, 34, GOLD)))
    text(s, 6.25, y + 0.2, 2.75, 0.4, P(t_, SER20))
    text(s, 6.25, y + 0.64, 2.75, 0.2, P(en, CAP()), wrap=False, check=False)
    text(s, 9.1, y + 0.24, 2.3, 0.6, P(d_, B11, ls=1.3))
    text(s, 11.45, y + 0.2, 1.13, 0.4, P(tm, SER20, a="r"))
    text(s, 11.45, y + 0.64, 1.13, 0.2, P(du, CAP(), a="r"), wrap=False, check=False)
    line(s, 5.35, y + 1.02, MR, y + 1.02, DL, w=0.5)
text(s, 5.35, 6.28, 6.0, 0.26, P([("20:44   ", S(D4, 14, GOLD)), ("캐스크 라운지 · 녹턴 30 첫 시음 · 오너 동반 1인", B11)]))


# ═════════════ 간지 공통 ═════════════
def divider(roman, mats, title, en, pages, label, name, notes, panel_w=8.25):
    s = new(L3, name, notes)
    n = len(mats)
    sw = panel_w / n
    for i, (kind, fx, fy) in enumerate(mats):
        material(s, i * sw, 0, sw, H, kind, fx=fx, fy=fy, key=0.6)
    for i in range(1, n):
        line(s, i * sw, 0, i * sw, H, GOLD, w=0.5)
    set_fill(layer(s, panel_w, 0, W - panel_w, H), grad=[(0, "161618", 0.8), (1, "161618", 0.0)], angle=90)
    seam(s, panel_w, 0, panel_w, H)
    num = text(s, 0, -0.5, panel_w, 8.4, P(roman, S(D3, 470, TXT), a="c", ls=1.0), anchor="m", wrap=False, check=False)
    outline_runs(num, GOLD, 0.75)
    if n == 1:
        corners(s, 0.4, 0.4, panel_w - 0.8, H - 0.8, L=0.3)
        text(s, 0.75, 6.82, 6.5, 0.2, P(label, CAP(G_LT)), wrap=False, check=False)
    else:
        for i, lb in enumerate(label):
            text(s, i * sw + 0.35, 6.82, sw - 0.5, 0.2, P(lb, CAP(G_LT)), wrap=False, check=False)
    kicker(s, f"CHAPTER {roman}", x=8.85, y=2.12, w=3.5)
    fill_tf(s.shapes.title.text_frame, P(title, S(D3, 48, TXT), ls=1.08))
    _check_fit(P(title, S(D3, 48, TXT), ls=1.08), 3.85, 1.45, label="divider title")
    fill_tf(body_ph(s).text_frame, P(en, S(D4, 20, MUT)))
    line(s, 8.85, 4.78, MR, 4.78, DL, w=0.5)
    for j, (pg, tx) in enumerate(pages):
        y = 4.92 + j * 0.36
        text(s, 8.85, y, 0.5, 0.3, P(pg, S(D4, 14, GOLD)), check=False)
        text(s, 9.35, y + 0.03, 3.2, 0.28, P(tx, B11))
    front(s.shapes.title); front(body_ph(s))
    return s


divider("I", [("lacquer", 0.32, 0.18)], "어둠의 언어", "The Language of Dark",
        [("04", "37년 동안 86척"), ("05", "하우스 매출 곡선"), ("06", "한정판의 재거래 가치")],
        "OBSIDIAN LACQUER   ·   12 COATS   ·   HAND-POLISHED", "chapter-divider-lacquer",
        "[03 간지 · 재질 패널] 장마다 다른 재질 패널(래커·트립틱·나파·티타늄)과 각인 윤곽의 로마 숫자를 쓴다. "
        "제목·영문 줄은 플레이스홀더, 포함 쪽 목록은 실제 쪽 번호와 맞춘다. 경계의 세로 스티치 심은 유지한다.")

# ═════════════ 04 큰 숫자 86 ═════════════
s = new(L4, "big-number-ticks",
        "[04 무대 · 풀블리드] 쇼피스 숫자 장. 380pt 숫자 하나와 10~13pt 근거만 둔다. 숫자를 바꾸면 오른쪽 연도별 틱(한 칸 = 1척)의 개수 합도 같이 바꾼다. "
        "오른쪽 티크 띠는 요트 갑판 재질이며 장의 소재에 맞게 다른 재질로 바꿀 수 있다.")
kicker(s, "I  ·  THE HOUSE")
material(s, 10.4, 0, W - 10.4, H, "teak", fx=0.3, fy=0.28, key=0.6)
seam(s, 10.4, 0, 10.4, H)
text(s, 0.4, 0.75, 6.4, 6.55, P("86", S(D3, 380, TXT, spc=-6), ls=1.0), anchor="b", wrap=False, check=False)
text(s, 5.75, 5.05, 0.9, 0.6, P("척", S(D3, 34, TXT)), check=False)
kicker(s, "YACHTS LAUNCHED SINCE 1989", x=6.95, y=2.05, w=3.3)
text(s, 6.95, 2.38, 3.15, 1.35, P("37년 동안 오르벨 조선소가 바다에 내보낸 배는 86척이다.", SER20, ls=1.3))
text(s, 6.95, 3.62, 3.15, 0.8, P("한 해 평균 2.3척, 한 척에 평균 14개월. 네 척을 넘긴 해는 한 번도 없다.", B13, ls=1.4))
COUNTS = [1] * 10 + [2] * 10 + [3] * 10 + [3, 2, 3, 4, 3, 4, 3, 4]
assert sum(COUNTS) == 86 and len(COUNTS) == 38
text(s, 6.95, 5.02, 3.2, 0.2, P("LAUNCHES PER YEAR  ·  1 MARK = 1 YACHT", CAP()), wrap=False, check=False)
x0, step, sq = 6.95, 3.15 / 38, 0.056
for i, c in enumerate(COUNTS):
    for k in range(c):
        box(s, x0 + i * step + (step - sq) / 2, 5.95 - (k + 1) * 0.078, sq, sq, fill=GOLD if i == 37 else DD)
line(s, 6.95, 5.99, 10.1, 5.99, DL, w=0.5)
text(s, 6.95, 6.06, 0.6, 0.2, P("1989", SRC), wrap=False, check=False)
text(s, 9.5, 6.06, 0.6, 0.2, P("2026", S("light", 10, GOLD), a="r"), wrap=False, check=False)
source(s, "주: 진수일 기준, 2026년은 11월 말까지. 출처: 메종 오르벨 조선 아카이브(가상), 2026. 11.", w=6.0)

# ═════════════ 05 히어로 라인 차트 ═════════════
s = new(L2, "hero-line-chart",
        "[02 본문 · 골드 헤어라인] 히어로 차트. 슬라이드 폭 전체를 쓰는 네이티브 라인 차트이고 골드 헤어라인 1계열만 쓴다. "
        "데이터는 차트 우클릭 → 데이터 편집으로 바꾸고, 값이 바뀌면 CAGR 수치·주석 위치·마지막 점선 구간(전망)을 함께 고친다.")
kicker(s, "I  ·  THE HOUSE")
head(s, "하우스 매출은 7년 동안 2.3배가 됐다 — 2026년 4,980억 원(전망)")
YRS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026E"]
REV = [2140, 1860, 2520, 3110, 3480, 3950, 4420, 4980]
cagr = (REV[-1] / REV[0]) ** (1 / 7) - 1
assert abs(cagr - 0.128) < 0.0005
CX, CY, CWD, CHT = ML, 1.85, CW, 4.55
PL = (0.0, 0.10, 1.0, 0.78)
cd = CategoryChartData(); cd.categories = YRS; cd.add_series("하우스 매출(억 원)", REV, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 10, MUT, face="light", plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 5500; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MUT, 10, line=None, face="light")
cb = ch.value_axis._element.find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
ser = ch.plots[0].series[0]; ser.smooth = False
ser.format.line.color.rgb = rgb(GOLD); ser.format.line.width = Pt(1.0)
ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = 8
ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(BG)
ser.marker.format.line.color.rgb = rgb(GOLD); ser.marker.format.line.width = Pt(0.75)
pt = ser.points[7]
pt.marker.format.fill.solid(); pt.marker.format.fill.fore_color.rgb = rgb(GOLD)
pt.marker.format.line.color.rgb = rgb(GOLD)
pt.format.line.color.rgb = rgb(GOLD); pt.format.line.width = Pt(1.0); pt.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.ABOVE
dl.font.size = Pt(11); dl.font.color.rgb = rgb(TXT); dl.number_format = "#,##0"; dl.number_format_is_linked = False
chart_fonts(ch, ea=FACE["light"][0], latin=FACE["light"][0])
cc, _bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWD, CHT, PL, 8, 100, 5500)
axis_seam(s, PX, PX + PW, PY + PH + 0.02)
text(s, 1.0, 2.0, 3.0, 0.9, P([("12.8", S(D3, 54, TXT, spc=-1)), ("%", S(D3, 28, TXT))]), check=False)
text(s, 1.02, 2.95, 3.0, 0.2, P("CAGR  2019 — 2026E", CAP(GOLD)), wrap=False, check=False)
text(s, 1.02, 3.22, 3.3, 0.5, P("2020년 한 해를 빼면 매년 두 자릿수로 늘었다.", B11, ls=1.3))
x1, y1 = cc(1), vy(1860)
line(s, x1, y1 + 0.12, x1, 5.3, GOLD, w=0.5)
text(s, x1 + 0.1, 5.08, 2.6, 0.45, P([("2020   ", S("light", 10, GOLD)), ("인도 지연, 전년 대비 −13.1%", B11)]), check=False)
x7, y7 = cc(7), vy(4980)
line(s, x7 - 1.15, 2.12, x7 - 0.1, 2.12, DL, w=0.5)
text(s, x7 - 4.55, 1.98, 3.3, 0.3, P("녹턴 2,000억 원은 2027–2028년 매출로 별도 인식", B11, a="r"))
source(s, "주: 연결 기준, 단위 억 원. 2026E는 11월까지 실적과 12월 전망의 합. 출처: 메종 오르벨 재무실(가상), 2026. 11.")

# ═════════════ 06 재거래 막대 ═════════════
s = new(L2, "resale-bar-chart",
        "[02 본문 · 골드 헤어라인] 넓은 간격(막대:간격 = 1:1) 막대 차트. 무채 #3A3A3C 막대에 결론이 걸린 1개만 골드로 칠한다. "
        "평균선·연도 라벨은 bar_geom 좌표의 오버레이이므로 막대 수가 바뀌면 함께 옮기고, 오른쪽 VERDICT 문장도 새 결론으로 바꾼다.")
kicker(s, "I  ·  THE HOUSE")
head(s, "지난 다섯 번의 한정판은 출시가보다 평균 44.8% 높은 값에 다시 거래됐다")
ED = [("옹브르 GT", "2014", "60대", 38), ("브뤼므 21", "2017", "5척", 21), ("미뉘 GT", "2019", "80대", 52),
      ("캐스크 25", "2021", "300병", 64), ("옹브르 II", "2023", "90대", 49)]
avg = sum(e[3] for e in ED) / len(ED)
assert abs(avg - 44.8) < 1e-9
CX, CY, CWD, CHT = ML, 1.95, 7.8, 4.2
PL = (0.0, 0.12, 1.0, 0.74)
cd = CategoryChartData(); cd.categories = [e[0] for e in ED]; cd.add_series("재거래 프리미엄(%)", [e[3] for e in ED], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 10, MUT, face="light", plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 80; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 11, line=None, face="light")
pl = ch.plots[0]; pl.gap_width = 100; ser = pl.series[0]
fill_of(ser.format, DL)
fill_of(ser.points[3].format, GOLD)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(13); dl.font.color.rgb = rgb(TXT); dl.number_format = '+0"%"'; dl.number_format_is_linked = False
chart_fonts(ch, ea=FACE["light"][0], latin=FACE["light"][0])
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWD, CHT, PL, 5, 100, 80)
axis_seam(s, PX, PX + PW, PY + PH)
ya = vy(avg)
line(s, PX, ya, PX + PW, ya, GOLD, w=0.5, dash="dash")
text(s, PX + PW - 2.0, ya - 0.27, 2.0, 0.22, P("평균 +44.8%", S("light", 10, GOLD), a="r"), check=False)
for i, e in enumerate(ED):
    text(s, cc(i) - 0.7, 6.13, 1.4, 0.2, P(f"{e[1]}  ·  {e[2]}", S("light", 10, MUT), a="c"), check=False)
box(s, 8.85, 1.95, 3.73, 2.3, line=GOLD, lw=0.5)
text(s, 9.1, 2.13, 3.0, 0.2, P("VERDICT", CAP(GOLD)), wrap=False, check=False)
text(s, 9.1, 2.42, 3.28, 0.8, P("주류 한정판이 가장 크게 올랐다.", SER20))
text(s, 9.1, 3.25, 3.28, 0.85, P("캐스크 25는 4년 만에 출시가 1,200만 원에서 1,968만 원으로 다시 거래됐다.", B13, ls=1.35))
text(s, 8.85, 4.45, 3.73, 0.2, P("EDITION   ·   UNITS   ·   PREMIUM", CAP()), wrap=False, check=False)
line(s, 8.85, 4.72, MR, 4.72, GOLD, w=0.5)
for i, e in enumerate(ED):
    y = 4.72 + i * 0.32
    hi = (i == 3)
    text(s, 8.85, y + 0.05, 1.8, 0.24, P(f"{e[0]}  {e[1]}", S("light", 11, TXT)))
    text(s, 10.65, y + 0.05, 0.9, 0.24, P(e[2], B11))
    text(s, 11.6, y + 0.02, 0.98, 0.28, P(f"+{e[3]}%", S(D4, 14, GOLD if hi else TXT), a="r"))
    line(s, 8.85, y + 0.32, MR, y + 0.32, DL, w=0.5)
source(s, "주: 재거래 프리미엄 = 2026년 10월 경매·딜러 평균 거래가 ÷ 출시가 − 1. 출처: 메종 오르벨 컬렉터 레지스트리(가상).")

# ═════════════ 07 간지 II (트립틱) ═════════════
divider("II", [("carbon", 0.5, 0.2), ("teak", 0.5, 0.2), ("oak", 0.5, 0.2)], "세 개의 녹턴", "Three Nocturnes",
        [("08", "하나의 이름, 세 개의 사물"), ("09", "컬렉션 2,000억 원의 구성"), ("10", "한 장의 사양서")],
        ["GT  ·  CARBON", "28  ·  TEAK", "30  ·  OAK"], "chapter-divider-triptych",
        "[03 간지 · 재질 패널] 트립틱 변주 — 세 제품의 재질을 나란히 세우고 골드 헤어라인으로 나눈다. "
        "재질 띠의 수는 2~4개까지 바꿀 수 있고, 하단 라벨은 제품·재질 쌍으로 쓴다. 로마 숫자는 각인 윤곽(채움 없음)을 유지한다.")


# ═════════════ 08 룩북 ═════════════
def poly_n(s, pts, x0, y0, L, **kw):
    return poly(s, [(x0 + px * L, y0 + py * L) for px, py in pts], **kw)


s = new(L2, "collection-lookbook",
        "[02 본문 · 골드 헤어라인] 룩북 원형. 큰 패널 1 + 작은 패널 2의 비대칭 그리드에 제품 실루엣을 골드 헤어라인으로 그린다. "
        "실제 제품 사진이 있으면 패널을 그림 채우기로 바꾸고 실루엣 선을 지운다. 패널 안 라벨(N°·이름·가격)은 텍스트만 교체한다.")
kicker(s, "II  ·  THE COLLECTION")
head(s, "하나의 이름, 세 개의 사물 — 녹턴 컬렉션")
# 큰 패널: 녹턴 28
material(s, ML, 1.95, 7.05, 4.5, "lacquer", fx=0.72, fy=0.15, key=0.45)
box(s, ML, 1.95, 7.05, 4.5, line=GOLD, lw=0.5)
line(s, ML, 5.48, ML + 7.05, 5.48, DL, w=0.5)
oy = 0.35
HULL = [(1.55, 4.45), (4.5, 4.42), (6.4, 4.36), (7.15, 4.28), (6.92, 4.55), (6.5, 4.9), (5.9, 5.18), (5.4, 5.24),
        (2.1, 5.24), (1.62, 5.08)]
poly(s, [(x, y + oy) for x, y in HULL], fill=BG, line=GOLD, lw=0.75)
poly(s, [(x, y + oy) for x, y in [(2.3, 4.42), (2.48, 3.95), (5.3, 3.95), (5.85, 4.38)]], fill=BG, line=GOLD, lw=0.5, closed=False)
poly(s, [(x, y + oy) for x, y in [(2.95, 3.95), (3.1, 3.58), (4.55, 3.58), (4.95, 3.95)]], fill=BG, line=GOLD, lw=0.5, closed=False)
poly(s, [(x, y + oy) for x, y in [(3.62, 3.58), (3.8, 3.28), (4.1, 3.28), (4.18, 3.58)]], line=G_DK, lw=0.5, closed=False)
line(s, 2.65, 4.17 + oy, 5.35, 4.17 + oy, G_DK, w=0.5)
line(s, 3.25, 3.78 + oy, 4.6, 3.78 + oy, G_DK, w=0.5)
for k, (a_, b_, al) in enumerate(((2.3, 5.9, 0.7), (2.8, 5.3, 0.45), (3.4, 4.7, 0.25))):
    l_ = line(s, a_, 5.68 + oy - 0.35 + k * 0.09 + 0.05, b_, 5.68 + oy - 0.35 + k * 0.09 + 0.05, G_DK, w=0.5); line_alpha(l_, al)
text(s, 1.0, 2.15, 1.0, 0.3, P("N° 01", S(D4, 14, GOLD)), check=False)
text(s, 1.0, 2.42, 5.0, 0.8, P("Nocturne 28", S(D3, 48, TXT, spc=1)), check=False)
text(s, 1.0, 3.2, 4.0, 0.3, P("28m 모터 요트 · 7척 한정", B13))
text(s, 1.0, 6.05, 3.5, 0.2, P("MOTOR YACHT  ·  7 HULLS", CAP(G_LT)), wrap=False, check=False)
text(s, 5.2, 5.98, 2.38, 0.42, P("150억 원", SER20, a="r"))
# GT 패널
material(s, 8.05, 1.95, 4.53, 2.13, "carbon", fx=0.75, fy=0.3, key=0.55)
box(s, 8.05, 1.95, 4.53, 2.13, line=GOLD, lw=0.5)
CAR = [(0.0, -0.08), (0.006, -0.161), (0.073, -0.199), (0.205, -0.246), (0.336, -0.292), (0.482, -0.298),
       (0.614, -0.228), (0.702, -0.187), (0.877, -0.164), (0.98, -0.140), (1.0, -0.082)]
cx0, gy, L_ = 9.72, 3.86, 2.62
poly_n(s, CAR, cx0, gy, L_, line=GOLD, lw=0.75, closed=False)
poly_n(s, [(0.278, -0.216), (0.365, -0.251), (0.482, -0.254), (0.59, -0.196)], cx0, gy, L_, line=G_DK, lw=0.5)
for a_, b_ in ((0.0, 0.07), (0.25, 0.71), (0.885, 1.0)):
    line(s, cx0 + a_ * L_, gy - 0.082 * L_, cx0 + b_ * L_, gy - 0.082 * L_, GOLD, w=0.5)
line(s, cx0 + 0.09 * L_, gy - 0.18 * L_, cx0 + 0.9 * L_, gy - 0.152 * L_, G_DK, w=0.5)
for wx in (0.16, 0.80):
    d_ = 0.152 * L_
    box(s, cx0 + wx * L_ - d_ / 2, gy - 0.082 * L_ - d_ / 2, d_, d_, fill=BG, line=GOLD, lw=0.75, shape="oval")
    d2 = 0.085 * L_
    box(s, cx0 + wx * L_ - d2 / 2, gy - 0.082 * L_ - d2 / 2, d2, d2, line=G_DK, lw=0.5, shape="oval")
l_ = line(s, cx0 - 0.25, gy + 0.03, cx0 + L_ + 0.15, gy + 0.03, G_DK, w=0.5); line_alpha(l_, 0.6)
text(s, 8.3, 2.1, 1.0, 0.3, P("N° 02", S(D4, 14, GOLD)), check=False)
text(s, 8.3, 2.34, 2.6, 0.6, P("Nocturne GT", S(D3, 34, TXT, spc=0.5)), check=False)
text(s, 8.3, 2.92, 1.6, 0.5, P("V12 그랜드 투어러\n100대 한정", B11, ls=1.3))
text(s, 8.3, 3.62, 1.4, 0.42, P("7억 원", SER20))
# 캐스크 패널
material(s, 8.05, 4.32, 4.53, 2.13, "oak", fx=0.72, fy=0.6, key=0.6)
box(s, 8.05, 4.32, 4.53, 2.13, line=GOLD, lw=0.5)
bx = 11.55
BOT = [(-0.3, 6.18), (0.3, 6.18), (0.3, 5.15), (0.26, 5.0), (0.13, 4.9), (0.09, 4.78), (0.09, 4.62),
       (0.11, 4.62), (0.11, 4.48), (-0.11, 4.48), (-0.11, 4.62), (-0.09, 4.62), (-0.09, 4.78), (-0.13, 4.9),
       (-0.26, 5.0), (-0.3, 5.15)]
liq = box(s, bx - 0.28, 5.3, 0.56, 0.86)
set_fill(liq, grad=[(0, shade(0.45), 0.55), (1, shade(0.2), 0.35)], angle=90)
poly(s, [(bx + px, py) for px, py in BOT], line=GOLD, lw=0.75)
box(s, bx - 0.21, 5.5, 0.42, 0.42, line=GOLD, lw=0.5)
text(s, bx - 0.21, 5.6, 0.42, 0.22, P("30", S(D4, 14, GOLD), a="c"), check=False)
line(s, bx - 0.29, 5.3, bx + 0.29, 5.3, G_DK, w=0.5)
text(s, 8.3, 4.47, 1.0, 0.3, P("N° 03", S(D4, 14, GOLD)), check=False)
text(s, 8.3, 4.71, 2.7, 0.6, P("Nocturne 30", S(D3, 34, TXT, spc=0.5)), check=False)
text(s, 8.3, 5.29, 2.4, 0.5, P("30년 싱글 캐스크\n1,250병 한정", B11, ls=1.3))
text(s, 8.3, 5.99, 1.9, 0.42, P("2,000만 원", SER20))
source(s, "주: 가격은 부가세 제외 기본 사양. 패널의 실루엣은 선화(線畫)이며 실제 사진으로 교체한다. 출처: 메종 오르벨(가상).")

# ═════════════ 09 도넛 ═════════════
s = new(L2, "donut-collection-mix",
        "[02 본문 · 골드 헤어라인] 도넛은 3조각 이하, 링을 가늘게(구멍 82%) 쓴다. 가장 큰 결론 조각만 골드, 나머지는 #8E8A82 · #3A3A3C. "
        "오른쪽 행은 '수량 × 단가 = 금액'을 그대로 보여 주는 범례이므로 데이터를 바꾸면 세 값과 비중을 함께 다시 계산한다.")
kicker(s, "II  ·  THE COLLECTION")
head(s, "녹턴 컬렉션 2,000억 원의 절반 이상이 요트 일곱 척에서 나온다")
MIX = [("녹턴 28", "NOCTURNE 28  ·  MOTOR YACHT", 7, "척", 150, "억 원", 1050, GOLD),
       ("녹턴 GT", "NOCTURNE GT  ·  GRAND TOURER", 100, "대", 7, "억 원", 700, DD),
       ("녹턴 30", "NOCTURNE 30  ·  SINGLE CASK", 1250, "병", 2000, "만 원", 250, DL)]
assert sum(m[6] for m in MIX) == 2000
cd = CategoryChartData(); cd.categories = [m[0] for m in MIX]; cd.add_series("매출(억 원)", [m[6] for m in MIX], number_format="#,##0")
DX, DY, DS = 1.05, 1.95, 4.45
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 10, MUT, face="light", plot_layout=(0.03, 0.03, 0.94, 0.94))
dc = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dc.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dc, qn("c:holeSize"))
hs.set("val", "82")
fa = dc.find(qn("c:firstSliceAng"))
if fa is not None:
    fa.set("val", "0")
ser = ch.plots[0].series[0]
for i, m in enumerate(MIX):
    fill_of(ser.points[i].format, m[7], line=BG, lw=1.5)
chart_fonts(ch, ea=FACE["light"][0], latin=FACE["light"][0])
ccx, ccy = DX + DS / 2, DY + DS / 2
text(s, ccx - 1.5, ccy - 0.62, 3.0, 0.9, P([("2,000", S(D3, 54, TXT, spc=-1)), ("억 원", S(D3, 20, TXT))], a="c"), check=False)
text(s, ccx - 1.5, ccy + 0.32, 3.0, 0.2, P("COLLECTION VALUE", CAP(GOLD), a="c"), wrap=False, check=False)
line(s, 6.6, 2.0, MR, 2.0, GOLD, w=0.5)
for i, m in enumerate(MIX):
    y = 2.0 + i * 1.38
    box(s, 6.6, y + 0.3, 0.14, 0.14, fill=m[7])
    text(s, 6.92, y + 0.26, 3.6, 0.2, P(m[1], CAP()), wrap=False, check=False)
    text(s, 6.92, y + 0.56, 3.7, 0.42, P(f"{m[2]:,}{m[3]} × {m[4]:,}{m[5]} = {m[6]:,}억 원", SER20))
    text(s, 10.5, y + 0.22, 2.08, 0.85, P(f"{m[6] / 20:.1f}%", S(D3, 48, GOLD if i == 0 else TXT, spc=-0.5), a="r"), check=False)
    line(s, 6.6, y + 1.38, MR, y + 1.38, DL, w=0.5)
source(s, "주: 기본 사양 단가 기준(부가세·비스포크 옵션 제외), 단위 억 원. 출처: 메종 오르벨 컬렉션 기획실(가상), 2026. 11.")

# ═════════════ 10 사양 비교 표 ═════════════
s = new(L2, "spec-comparison-table",
        "[02 본문 · 골드 헤어라인] 네이티브 표. 헤더 아래만 골드 0.5pt, 행 사이는 #3A3A3C 0.5pt이며 세로선은 없다. "
        "강조 열 하나만 1pt 골드 프레임(오버레이 도형)과 상단 태그로 표시한다. 행을 늘리면 프레임 높이를 표 높이에 맞춘다.")
kicker(s, "II  ·  THE COLLECTION")
head(s, "세 개의 녹턴, 한 장의 사양서")
COLW = [2.35, 3.16, 3.16, 3.16]
ROWH = [0.88] + [0.5] * 7
tb = Table(s, ML, 2.05, COLW, ROWH)
HD = [("NOCTURNE GT", "녹턴 GT"), ("NOCTURNE 28", "녹턴 28"), ("NOCTURNE 30", "녹턴 30")]
tb.cell(0, 0, P("SPECIFICATION", CAP()), anchor="b", ml=0, mb=0.12)
for c, (en, kr) in enumerate(HD, start=1):
    tb.cell(0, c, [P(en, CAP(GOLD)), P(kr, S(D3, 28, TXT), sb=2)], anchor="b", ml=0.2, mb=0.1)
SPEC = [("한정 수량", ["100대", "7척", "1,250병"], True),
        ("기본 단가", ["7억 원", "150억 원", "2,000만 원"], True),
        ("컬렉션 매출", ["700억 원", "1,050억 원", "250억 원"], True),
        ("제작 기간", ["13주 / 대", "14개월 / 척", "30년 숙성 + 병입 6주"], False),
        ("첫 인도", ["2027. 03", "2027. 09", "2028. 03"], False),
        ("핵심 재질", ["카본 트윌 · 네로 나파", "스모크드 티크 · 티타늄", "차링 오크 No.4 캐스크"], False),
        ("비스포크", ["외장 12색 · 스티치 6종", "선체 도장 · 실내 전면", "라벨 각인 · 디캔터"], False)]
for r, (lab, vals, num) in enumerate(SPEC, start=1):
    tb.cell(r, 0, P(lab, B13), ml=0)
    for c, v in enumerate(vals, start=1):
        tb.cell(r, c, P(v, S(D4, 20, TXT) if num else B13T), ml=0.2)
tb.hline(0, GOLD, 0.5)
for r in range(1, 8):
    tb.hline(r, DL, 0.5)
tb.finalize()
gx, gy_, gw, _ = tb.cell_xy(0, 1)
box(s, gx, gy_, gw, sum(ROWH), line=GOLD, lw=1.0)
text(s, gx, 1.78, gw, 0.2, P("FIRST DELIVERY  ·  2027. 03", CAP(GOLD)), wrap=False, check=False)
source(s, "주: 단가는 부가세 제외 기본 사양. 제작 기간은 착수부터 인도 준비 완료까지. 출처: 메종 오르벨(가상), 2026. 11.")

# ═════════════ 11 간지 III ═════════════
s3 = divider("III", [("leather", 0.3, 0.2)], "장인의 시간", "The Hours of the Hand",
             [("12", "여섯 가지 재질"), ("13", "한 대에 1,800시간"), ("14", "창업자의 문장")],
             "NAPPA NERO   ·   8 STITCHES PER INCH   ·   HAND-SEWN", "chapter-divider-leather",
             "[03 간지 · 재질 패널] 나파 가죽 변주 — 패널 안쪽에 롱대시 스티치 프레임이 한 겹 더 들어간다. "
             "재질과 하단 재질 라벨은 장의 내용에 맞춰 짝지어 바꾸고, 제목은 4~6자 한국어로 짧게 쓴다.")
box(s3, 0.75, 0.75, 8.25 - 1.5, H - 1.5, line=G_DK, lw=0.75, dash="lgdash")
num_el = [sh for sh in s3.shapes if sh.has_text_frame and sh.text_frame.text == "III"][0]
front(num_el); front(s3.shapes.title); front(body_ph(s3))

# ═════════════ 12 재질 라이브러리 ═════════════
s = new(L4, "material-library",
        "[04 무대 · 풀블리드] 쇼피스 — 여백 없는 표본 상자. 타일마다 네이티브 재질(패턴 채움 + 조명 + 비네트)과 3단 라벨(번호·영문·용도)을 둔다. "
        "타일 경계는 골드 헤어라인, 가운데 가로 경계는 스티치 심이다. 재질 사진이 있으면 타일을 그림 채우기로 바꾼다.")
TILES = [(4.44, 0, 8.89, 3.75, "carbon", "01", "CARBON TWILL 2×2", "녹턴 GT 차체 외피 · 0.2mm 24겹"),
         (8.89, 0, W, 3.75, "titanium", "02", "BRUSHED TITANIUM", "계기 베젤 · 녹턴 28 난간"),
         (0, 3.75, 3.33, H, "leather", "03", "NAPPA NERO", "GT 실내 · 인치당 8땀 손바느질"),
         (3.33, 3.75, 6.67, H, "teak", "04", "SMOKED TEAK", "녹턴 28 갑판 · 훈증 72시간"),
         (6.67, 3.75, 10.0, H, "lacquer", "05", "OBSIDIAN LACQUER", "12겹 도장 · 겹마다 손 연마"),
         (10.0, 3.75, W, H, "oak", "06", "CHARRED OAK No.4", "녹턴 30 캐스크 · 4단계 차링")]
for x0_, y0_, x1_, y1_, kind, no, en, kr in TILES:
    material(s, x0_, y0_, x1_ - x0_, y1_ - y0_, kind, fx=0.35, fy=0.25, key=0.6)
    corners(s, x0_ + 0.22, y0_ + 0.22, x1_ - x0_ - 0.44, y1_ - y0_ - 0.44, L=0.16)
    text(s, x0_ + 0.4, y1_ - 1.1, 1.0, 0.3, P(no, S(D4, 14, GOLD)), check=False)
    text(s, x0_ + 0.4, y1_ - 0.82, x1_ - x0_ - 0.8, 0.2, P(en, CAP(TXT)), wrap=False, check=False)
    text(s, x0_ + 0.4, y1_ - 0.58, x1_ - x0_ - 0.8, 0.26, P(kr, B11))
tl = box(s, 0, 0, 4.44, 3.75, fill=BG)
set_fill(layer(s, 0, 0, 4.44, 3.75), grad=[(0, "161618", 0.8), (1, "161618", 0.0)], angle=90)
for xx in (4.44, 8.89):
    line(s, xx, 0, xx, 3.75, GOLD, w=0.5)
for xx in (3.33, 6.67, 10.0):
    line(s, xx, 3.75, xx, H, GOLD, w=0.5)
seam(s, 0, 3.75, W, 3.75)
kicker(s, "III  ·  THE CRAFT", x=0.6, y=0.55)
text(s, 0.6, 0.88, 3.7, 1.95, P("여섯 가지 재질이\n어둠 속에서\n각기 다르게 빛난다", S(D3, 28, TXT), ls=1.1))
text(s, 0.6, 2.72, 3.5, 0.8, P("녹턴의 표면은 조명 아래 반사율로 골랐다. 빛을 먹는 재질과 빛을 긁어내는 재질이 한 사물 안에서 만난다.", B11, ls=1.4))

# ═════════════ 13 워터폴 — 1,800시간 ═════════════
s = new(L2, "waterfall-hand-hours",
        "[02 본문 · 골드 헤어라인] 워터폴은 누적 막대 + 투명 기준 계열이다. 합계 막대만 골드, 가장 긴 공정은 #8E8A82, 나머지는 #3A3A3C. "
        "값 라벨·점선 커넥터는 오버레이이므로 값이 바뀌면 bar_geom으로 다시 놓고, 오른쪽 합계·비율 문장도 함께 고친다.")
kicker(s, "III  ·  THE CRAFT")
head(s, "녹턴 GT 한 대에는 1,800시간의 손이 들어간다")
STG = [("차체 판금", 620), ("카본 레이업", 340), ("가죽 실내", 410), ("래커 도장", 280), ("최종 검수", 150)]
tot = sum(v for _, v in STG)
assert tot == 1800
basev, vals, cum = [], [], 0
for _, v in STG:
    basev.append(cum); vals.append(v); cum += v
basev.append(0); vals.append(tot)
CX, CY, CWD, CHT = ML, 1.95, 7.8, 4.3
PL = (0.0, 0.10, 1.0, 0.76)
cd = CategoryChartData(); cd.categories = [n_ for n_, _ in STG] + ["합계"]
cd.add_series("기준", basev, number_format="#,##0"); cd.add_series("시간", vals, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWD), E(CHT), cd).chart
chart_base(ch, 10, MUT, face="light", plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = 2000; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, TXT, 11, line=None, face="light")
pl = ch.plots[0]; pl.gap_width = 100; pl.overlap = 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]; fill_of(sv.format, DL)
fill_of(sv.points[0].format, DD); fill_of(sv.points[5].format, GOLD)
chart_fonts(ch, ea=FACE["light"][0], latin=FACE["light"][0])
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWD, CHT, PL, 6, 100, 2000)
axis_seam(s, PX, PX + PW, PY + PH)
for i in range(6):
    top = basev[i] + vals[i]
    text(s, cc(i) - 0.6, vy(top) - 0.34, 1.2, 0.28, P(f"{vals[i]:,}", S("light", 13, GOLD if i == 5 else TXT), a="c"), check=False)
    if i < 5:
        line(s, cc(i) + bw / 2, vy(top), cc(i + 1) - bw / 2, vy(top), MUT, w=0.5, dash="dot")
kicker(s, "TOTAL HAND HOURS", x=8.95, y=2.05, w=3.5)
text(s, 8.92, 2.3, 3.7, 1.2, P([("1,800", S(D3, 72, TXT, spc=-1)), ("  시간", S(D3, 20, TXT))]), check=False)
line(s, 8.95, 3.6, MR, 3.6, DL, w=0.5)
text(s, 8.95, 3.75, 3.6, 1.0, P("24시간 쉬지 않고 이어 붙이면 75일. 실제로는 13주 동안 장인 아홉 명이 공정을 나눠 맡는다.", B13, ls=1.4))
box(s, 8.95, 4.95, 3.63, 1.35, line=GOLD, lw=0.5)
text(s, 9.17, 5.1, 3.0, 0.2, P("LONGEST STAGE", CAP(GOLD)), wrap=False, check=False)
text(s, 9.17, 5.38, 3.3, 0.8, P("차체 판금 620시간,\n전체의 34%", SER20, ls=1.15))
source(s, "주: 2026년 시제작 3대 평균, 단위 시간. 출처: 메종 오르벨 통영 아틀리에 공정 기록(가상).")

# ═════════════ 14 창업자 인용 ═════════════
s = new(L4, "founder-quote",
        "[04 무대 · 풀블리드] 한 문장 장. 48pt 세리프 인용 2줄 이내, 출처는 이름(20pt) + 직함 캡션(10pt)으로 둔다. "
        "뒤의 거대 따옴표는 각인 윤곽(골드 0.75pt, 채움 없음)이다. 인용이 길어지면 크기를 34pt로 내리고 3줄을 넘기지 않는다.")
material(s, 0, 0, W, H, "lacquer", fx=0.22, fy=0.0, key=0.5)
q = text(s, 1.05, 0.2, 4.0, 4.6, P("“", S(D3, 400, TXT), ls=1.0), wrap=False, check=False)
outline_runs(q, G_DK, 0.75)
kicker(s, "III  ·  THE CRAFT")
text(s, 1.5, 2.45, 10.6, 2.0, P("우리는 빛을 더하지 않는다.\n어둠을 고를 뿐이다.", S(D3, 48, TXT), ls=1.18))
seam(s, 1.5, 4.72, 4.6, 4.72)
text(s, 1.5, 5.0, 4.0, 0.4, P("서윤재", SER20))
text(s, 1.5, 5.42, 5.0, 0.2, P("FOUNDER, MAISON ORVEL  ·  1989", CAP()), wrap=False, check=False)

# ═════════════ 15 간지 IV ═════════════
divider("IV", [("titanium", 0.4, 0.25)], "소유의 의식", "The Ritual of Ownership",
        [("16", "초대에서 인도까지 26주"), ("17", "18.4 대 1"), ("18", "인도 로드맵"), ("19", "배정 조건")],
        "BRUSHED TITANIUM   ·   GRADE 5   ·   0.05 MM GRAIN", "chapter-divider-titanium",
        "[03 간지 · 재질 패널] 브러시드 티타늄 변주 — 다단 그라디언트 밴드와 가는 가로 패턴이 결을 만든다. "
        "포함 쪽이 4개를 넘으면 목록을 2열로 나누지 말고 장을 쪼갠다.")

# ═════════════ 16 소유의 여정(프로세스) ═════════════
s = new(L2, "ownership-journey-process",
        "[02 본문 · 골드 헤어라인] 비례 프로세스 — 단계 폭이 실제 기간(주)에 비례한다. 축은 스티치 심, 역은 골드 윤곽 원, 현재 위치는 1pt 골드 + TONIGHT 태그. "
        "기간을 바꾸면 WEEKS 배열만 고치면 좌표가 다시 계산된다. 번호 원 배지로 바꾸지 않는다.")
kicker(s, "IV  ·  THE RITUAL")
head(s, "녹턴 GT는 초대장에서 인도까지 26주 — 오늘 밤은 13주 차다")
WEEKS = [0, 3, 9, 13, 26]
k_ = CW / 26
SX = [ML + w_ * k_ for w_ in WEEKS]
AY = 4.15
for w_ in range(27):
    xx = ML + w_ * k_
    line(s, xx, AY + 0.17, xx, AY + 0.24 if w_ % 13 else AY + 0.3, DL, w=0.5)
seam(s, ML, AY, MR, AY)
STEPS = [("I", "초대", "3 WEEKS", "2026. 09. 04", "초대장 2,400통\n발송, 21일 안에\n회신"),
         ("II", "심사", "6 WEEKS", "09. 25", "신청 1,840건을 하우스 위원회 5인이 심사, 면담 240명 → 배정 100대"),
         ("III", "상담", "4 WEEKS", "11. 06", "비스포크 상담 2회, 외장색·스티치·각인 승인"),
         ("IV", "제작", "13 WEEKS", "12. 04  TONIGHT", "1,800시간 제작. 래커 7겹째와 마지막 스티치 때 아틀리에 참관 2회")]
for j, (rn, nm, du, dt, ds) in enumerate(STEPS):
    xa, xb = SX[j], SX[j + 1]
    cur = (j == 3)
    line(s, xa, 2.35, xa, AY - 0.1, GOLD if cur else DL, w=1.0 if cur else 0.5)
    text(s, xa + 0.12, 2.3, 0.9, 0.5, P(rn, S(D3, 28, GOLD)), check=False)
    text(s, xa + 0.12, 2.82, 1.2, 0.42, P(nm, SER20))
    text(s, xa + 0.12, 3.28, 1.2, 0.2, P(du, CAP()), wrap=False, check=False)
    text(s, xa + 0.06, AY + 0.4, 2.2, 0.22, P(dt, S("light", 11, GOLD if cur else TXT)), check=False)
    text(s, xa + 0.06, AY + 0.68, (xb - xa) - 0.2, 0.95, P(ds, B11, ls=1.35))
line(s, MR, 2.35, MR, AY - 0.1, DL, w=0.5)
text(s, MR - 1.0, 2.3, 0.88, 0.5, P("V", S(D3, 28, GOLD), a="r"), check=False)
text(s, MR - 1.5, 2.82, 1.38, 0.42, P("인도", SER20, a="r"))
text(s, MR - 1.5, 3.28, 1.38, 0.2, P("DAY 182", CAP(), a="r"), wrap=False, check=False)
text(s, MR - 2.3, AY + 0.4, 2.3, 0.22, P("2027. 03. 05", S("light", 11, TXT), a="r"), check=False)
text(s, MR - 2.3, AY + 0.68, 2.3, 0.5, P("통영 아틀리에 · 오너 동반 4인", B11, a="r"))
for j, xx in enumerate(SX):
    d_ = 0.17
    cur = (j == 3)
    box(s, xx - d_ / 2, AY - d_ / 2, d_, d_, fill=GOLD if cur else BG, line=GOLD, lw=1.0 if cur else 0.75, shape="oval")
for wv, lb in ((17, "VISIT · 래커 7겹째"), (23, "VISIT · 마지막 스티치")):
    xx = ML + wv * k_
    box(s, xx - 0.06, AY - 0.06, 0.12, 0.12, fill=BG, line=G_LT, lw=0.5, shape="diamond")
    text(s, xx - 0.9, AY - 0.36, 1.8, 0.2, P(lb, S("light", 10, G_LT), a="c"), check=False)
text(s, ML, 6.08, 4.0, 0.2, P("1 TICK = 1 WEEK   ·   26 WEEKS = 182 DAYS", CAP()), wrap=False, check=False)
source(s, "주: 녹턴 GT 1호차 기준 일정. 출처: 메종 오르벨 클라이언트 오피스(가상), 2026. 12.", w=7.0)

# ═════════════ 17 퍼널 + 18.4 : 1 ═════════════
s = new(L2, "allocation-funnel-ratio",
        "[02 본문 · 골드 헤어라인] 쇼피스 숫자 + 폭 비례 퍼널 + 10×10 점 격자(1점 = 1대). 퍼널 막대 폭은 값에 비례하고, 최종 단계만 골드로 채운다. "
        "숫자를 바꾸면 경쟁률(신청 ÷ 배정)·단계 전환율·점 격자 구성(합계 100)을 모두 다시 맞춘다.")
kicker(s, "IV  ·  THE RITUAL")
head(s, "녹턴 GT 100대는 공개 전에 주인을 찾았다 — 1,840명이 신청했다")
assert abs(1840 / 100 - 18.4) < 1e-9
text(s, 0.5, 1.2, 6.9, 4.3, P([("18.4", S(D3, 240, TXT, spc=-3)), (" : 1", S("thin", 54, TXT))], ls=1.0), anchor="b", wrap=False, check=False)
kicker(s, "APPLICATIONS PER ALLOCATION", x=0.75, y=5.32, w=5)
text(s, 0.75, 5.6, 5.7, 0.5, P("신청 1,840 ÷ 배정 100. 하우스 한정판 가운데 가장 높은 경쟁률이다.", B13, ls=1.3))
FUN = [("초대", 2400), ("신청", 1840), ("심사 통과", 620), ("면담", 240), ("배정", 100)]
FC, FMAX, FY, FH, FG = 8.95, 3.1, 2.05, 0.4, 0.14
for i, (nm, v) in enumerate(FUN):
    y = FY + i * (FH + FG)
    wv = FMAX * v / FUN[0][1]
    last = (i == len(FUN) - 1)
    box(s, FC - wv / 2, y, wv, FH, fill=GOLD if last else None, line=GOLD, lw=0.5)
    line(s, FC + wv / 2 + 0.06, y + FH / 2, 10.72, y + FH / 2, DL, w=0.5, dash="dot")
    text(s, 10.8, y - 0.04, 0.95, 0.45, P(f"{v:,}", S(D4, 20, GOLD if last else TXT)), check=False)
    text(s, 11.62, y + 0.1, 0.98, 0.25, P(nm, B11), check=False)
    if i:
        text(s, 7.0, y + 0.1, 0.62, 0.22, P(f"{v / FUN[i - 1][1] * 100:.1f}%", S("light", 10, MUT), a="r"), check=False)
text(s, 7.0, FY - 0.3, 1.2, 0.2, P("CONVERSION", CAP()), wrap=False, check=False)
TIER = [(40, DD, None, "하우스 오너", "오르벨 3대 이상 보유"), (35, DL, None, "컬렉터", "레지스트리 등록 5년 이상"),
        (25, None, GOLD, "신규 초대", "하우스 위원회 추천")]
assert sum(t[0] for t in TIER) == 100
gx0, gy0, cs_, pit = 7.2, 5.02, 0.095, 0.124
idx = 0
for n_, fcol, lcol, _, _ in TIER:
    for _ in range(n_):
        r_, c_ = divmod(idx, 10)
        box(s, gx0 + c_ * pit, gy0 + r_ * pit, cs_, cs_, fill=fcol, line=lcol, lw=0.5)
        idx += 1
for j, (n_, fcol, lcol, nm, ds) in enumerate(TIER):
    y = 5.0 + j * 0.42
    text(s, 8.75, y, 0.55, 0.4, P(str(n_), S(D4, 20, TXT)), check=False)
    text(s, 9.3, y + 0.08, 3.28, 0.26, P([(nm + "  ", S("light", 11, TXT)), (ds, B11)]))
source(s, "주: 2026. 09. 25 신청 마감, 11. 06 배정 확정. 1점 = 1대. 출처: 메종 오르벨 클라이언트 오피스(가상).", w=6.2)

# ═════════════ 18 인도 로드맵(타임라인) ═════════════
s = new(L2, "delivery-roadmap-timeline",
        "[02 본문 · 골드 헤어라인] 스윔레인 타임라인. 위쪽 축이 스티치 심이고 한 칸이 한 달이다. 오늘 밤은 세로 1pt 골드선 하나로 표시한다. "
        "마일스톤은 골드 윤곽 원, 인도 구간은 헤어라인 막대로 그린다. 달을 바꾸면 m(시작 월로부터 개월 수)만 고친다.")
kicker(s, "IV  ·  THE RITUAL")
head(s, "인도는 2027년 3월 첫 GT에서 시작해 2028년 9월 일곱 번째 요트로 끝난다")
TX0, TX1, NM = 2.75, MR, 28
km = (TX1 - TX0) / NM


def mx(m):
    return TX0 + m * km


AXY = 2.62
for m in range(NM + 1):
    line(s, mx(m), AXY - 0.06, mx(m), AXY, DL, w=0.5)
seam(s, TX0, AXY, TX1, AXY)
for m in range(NM):
    mo = (9 + m - 1) % 12 + 1
    text(s, mx(m), AXY + 0.13, km, 0.2, P(f"{mo:02d}", S("light", 10, MUT), a="c"), check=False)
for m, yr in ((0, "2026"), (4, "2027"), (16, "2028")):
    text(s, mx(m) + 0.02, 1.95, 1.0, 0.4, P(yr, SER20), check=False)
    if m:
        line(s, mx(m), 1.98, mx(m), 6.15, DL, w=0.5)
LT = [2.95, 3.75, 4.55, 5.35]
LANES = [("HOUSE", "하우스"), ("NOCTURNE GT", "녹턴 GT"), ("NOCTURNE 28", "녹턴 28"), ("NOCTURNE 30", "녹턴 30")]
for i, (en, kr) in enumerate(LANES):
    y = LT[i]
    text(s, ML, y + 0.12, 1.9, 0.2, P(en, CAP()), wrap=False, check=False)
    text(s, ML, y + 0.34, 1.9, 0.4, P(kr, SER20))
    line(s, ML, y + 0.8, MR, y + 0.8, DL, w=0.5)
line(s, ML, LT[0], MR, LT[0], GOLD, w=0.5)


def dot(m, lane, solid=False, d_=0.15, lab=None, below=None):
    cy = LT[lane] + 0.4
    box(s, mx(m) - d_ / 2, cy - d_ / 2, d_, d_, fill=GOLD if solid else BG, line=GOLD, lw=0.75, shape="oval")
    if lab:
        text(s, mx(m) - 0.4, cy - 0.38, 0.8, 0.22, P(lab, S(D4, 14, TXT), a="c"), check=False)
    if below:
        text(s, mx(m) - 0.6, cy + 0.12, 1.2, 0.22, P(below, S("light", 10, MUT), a="c"), check=False)


TON = 3.1
dot(0.1, 0, below="09.04 초대")
dot(2.2, 0)
text(s, mx(2.2) - 0.95, LT[0] + 0.04, 1.0, 0.22, P("11.06 배정", S("light", 10, MUT), a="r"), check=False)
dot(27.5, 0)
text(s, mx(27.5) - 3.1, LT[0] + 0.3, 2.9, 0.22, P("녹턴 레지스트리 발행  2028. 12", B11, a="r"), check=False)
bx0, bx1 = mx(6), mx(13)
box(s, bx0, LT[1] + 0.34, bx1 - bx0, 0.12, fill=DL, line=GOLD, lw=0.5)
dot(6.0, 1, solid=True)
text(s, bx0, LT[1] + 0.06, 3.0, 0.22, P("2027. 03 첫 인도", S("light", 11, TXT)), check=False)
text(s, bx1 + 0.15, LT[1] + 0.28, 2.6, 0.24, P("100대 · 월 14대 안팎", B11), check=False)
for h_, m in enumerate((12, 14, 16, 18, 20, 22, 24), start=1):
    dot(m + 0.5, 2, lab=str(h_))
text(s, mx(24.5) + 0.18, LT[2] + 0.28, 1.2, 0.24, P("7척 · 격월", B11), check=False)
cx_0, cx_1 = mx(18), mx(20)
box(s, cx_0, LT[3] + 0.34, cx_1 - cx_0, 0.12, fill=DL, line=GOLD, lw=0.5)
dot(18.0, 3)
text(s, cx_1 + 0.15, LT[3] + 0.28, 3.5, 0.24, P("캐스크 개봉 의식 · 1,250병 인도", B11), check=False)
xt = mx(TON)
line(s, xt, AXY + 0.02, xt, LT[3] + 0.8, GOLD, w=1.0)
text(s, xt + 0.1, LT[3] + 0.56, 1.6, 0.2, P("TONIGHT · 12.04", CAP(GOLD)), wrap=False, check=False)
source(s, "주: 월 단위, 인도 일정은 2026. 12. 04 기준 계획. 출처: 메종 오르벨 클라이언트 오피스(가상).")

# ═════════════ 19 배정 조건 표 ═════════════
s = new(L2, "terms-table",
        "[02 본문 · 골드 헤어라인] 조건표 원형. 번호 열(세리프 골드) · 항목 · 조건 · 기한 4열이고 행 높이는 넉넉하게(0.62in) 둔다. "
        "금액은 단가 × 비율로 계산해 적고(예: 7억 × 30% = 2.1억), 행을 추가해도 7행을 넘기지 않는다.")
kicker(s, "IV  ·  THE RITUAL")
head(s, "배정 조건 — 계약금 30%, 인도 후 24개월 하우스 선매권")
COLW = [0.75, 2.0, 6.08, 3.0]
ROWH = [0.48] + [0.62] * 6
tb = Table(s, ML, 2.0, COLW, ROWH)
for c, h_ in enumerate(["N°", "항목", "조건", "기한 · 비고"]):
    tb.cell(0, c, P(h_, CAP()), anchor="b", ml=0, mb=0.1)
TERMS = [("01", "계약금", "기본 단가의 30% — GT 2.1억 원 · 28 45억 원 · 30은 병당 2,000만 원 일시", "배정 확정 후 14일 안"),
         ("02", "중도금", "40% — 제작 착수 시점 (녹턴 30 제외)", "GT 2026. 12. 04 · 28 착공 시"),
         ("03", "잔금", "30% — 인도 의식 7일 전", "인도 일정 확정 후 통지"),
         ("04", "비스포크", "기본 단가의 최대 20% 추가 — 외장 · 실내 · 각인", "소재 승인 시 확정"),
         ("05", "재판매", "인도 후 24개월 하우스 선매권, 이후 레지스트리 등록", "위반 시 다음 배정에서 제외"),
         ("06", "인도", "통영 아틀리에 또는 지정 마리나 · 셀러, 오너 동반 4인", "전담 컨시어지 1인")]
for r, (no, it, cond, due) in enumerate(TERMS, start=1):
    tb.cell(r, 0, P(no, S(D4, 20, GOLD)), ml=0)
    tb.cell(r, 1, P(it, SER20), ml=0)
    tb.cell(r, 2, P(cond, B13T, ls=1.25), ml=0)
    tb.cell(r, 3, P(due, B13), ml=0.1)
tb.hline(0, GOLD, 0.5)
for r in range(1, 7):
    tb.hline(r, DL, 0.5)
tb.finalize()
source(s, "주: 금액은 부가세 제외 기본 단가 기준. 세부 조건은 개별 배정 계약서가 우선한다. 출처: 메종 오르벨(가상).")

# ═════════════ 20 클로징 ═════════════
s = new(L4, "closing-poster",
        "[04 무대 · 풀블리드] 포스터급 마무리. 거대 윤곽 컬렉션명이 화면 아래·오른쪽으로 잘려 나가며, 위쪽에 인사 한 문장과 연락 3칸을 둔다. "
        "연락처는 실제 값으로 바꾸고, 윤곽 글자는 표지 제목과 같은 단어로 맞춘다.")
material(s, 0, 0, W, H, "carbon", fx=0.62, fy=1.0, key=0.55, vig=0.92)
big = text(s, -0.25, 3.6, 22.0, 5.6, P("NOCTURNE", S(D3, 300, TXT, spc=14), ls=1.0), anchor="t", wrap=False, check=False)
outline_runs(big, GOLD, 0.75)
kicker(s, "MAISON ORVEL   ·   UNTIL THE NEXT NIGHT", x=0.85, y=0.85, w=6)
text(s, 0.85, 1.15, 10.0, 0.9, P("어둠 속에서 다시 뵙겠습니다.", S(D3, 48, TXT)))
seam(s, 0.85, 2.3, 8.85, 2.3)
for xx, cap_, val in ((0.85, "CONCIERGE", "02-0000-1989"), (3.55, "MAIL", "concierge@orvel.example"), (6.55, "ATELIER", "통영 아틀리에 · 방문 예약제")):
    text(s, xx, 2.55, 2.6, 0.2, P(cap_, CAP()), wrap=False, check=False)
    text(s, xx, 2.8, 2.9, 0.32, P(val, SER14))
text(s, 9.3, 0.85, 3.2, 0.5, P("본 자료는 초대받은 분께만\n제공됩니다.", S("light", 10, MUT), a="r", ls=1.3))

# ── 전환: 220ms 페이드, 간지는 검정을 거친다 ─────────────────────────
THRU = {3, 7, 11, 15, 20}
for i, sl in enumerate(D.prs.slides, start=1):
    el = sl._element
    if el.find(qn("p:transition")) is not None:
        continue
    tr = etree.Element(qn("p:transition"))
    tr.set("spd", "fast")
    fd = etree.SubElement(tr, qn("p:fade"))
    if i in THRU:
        fd.set("thruBlk", "1")
    cmo = el.find(qn("p:clrMapOvr"))
    (cmo if cmo is not None else el.find(qn("p:cSld"))).addnext(tr)

out = os.path.join(HERE, "template.pptx")
D.save(out)
assert len(D.prs.slides) == len(NAMES), (len(D.prs.slides), len(NAMES))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 8, 12, 17, 20], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
