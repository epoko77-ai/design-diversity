# -*- coding: utf-8 -*-
"""ppt-print-first-newspaper — renewal v5 네이티브 템플릿 (21장).
가상 일간지 'The Haesol Ledger(해솔일보)'의 탐사보도 특별판 브리핑.
시그니처 모티프 = 망점(halftone) 스크린: 모든 '사진'과 큰 그래픽은 네이티브 자유형 도형의 망점으로 그린다.
실행: python3 build.py  → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
FONTD = os.path.join(HERE, "..", "fonts")

# ── 팔레트 (원본 팩 hex 그대로 + 잉크/종이 명도 단계) ──────────────────
PAPER, INK, BODY, RED, GRAY = "F4F1E8", "1C1B17", "2E2C26", "A8231B", "8E8B82"
INK2 = "4A4842"      # 잉크 80%
TINT = "B9B5AA"      # 잉크 30% — 보조 룰·비활성 텍스트
TINT2 = "D9D5C9"     # 잉크 15% — 잉크 바탕 위 보조 텍스트
SHEET = "FAF8F2"     # 종이 밝은 단계 — 문건 사본
RED2 = "6E1712"      # 빨강 셰이드

THEME = {
    "name": "Print-First Newspaper",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": BODY, "lt2": TINT2, "accent1": INK, "accent2": RED,
               "accent3": GRAY, "accent4": INK2, "accent5": TINT, "accent6": RED2,
               "hlink": RED, "folHlink": GRAY},
    "major": "Noto Serif KR Black", "minor": "Noto Serif KR",
}

# ── 그리드 — 12열, 거터 0.25in (신문 6단 = 2열 묶음) ────────────────────
W_, H_ = 13.333, 7.5
ML, CW = 0.6, 12.133
CR = ML + CW
GUT = 0.25
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 폰트 ─────────────────────────────────────────────────────────────
SER = lambda w: face("notoserifkr", w, ea="notoserifkr")
PF = lambda w: face("playfairdisplay", w, ea="notoserifkr")


def PP(content, st, lead=1.2, a="l", sb=0, sa=0):
    """정확 행간(pt) 문단. lead = 글자 크기 배수. 세리프 폰트의 큰 줄높이 영향을 없앤다."""
    size = st["s"] if isinstance(content, str) else max(s["s"] for _, s in content)
    return P(content, st, a=a, ls=lead / 1.2, sb=sb, sa=sa, lsp=round(size * lead, 1))


T_KICK = S("semi", 8, RED, spc=1.2)
T_META = S("semi", 7.5, INK, spc=1.0)
T_METAG = S("med", 7.5, GRAY, spc=1.0)
T_CAP = S("reg", 8, BODY)
T_CAPB = S("semi", 8, INK)
T_SRC = S("reg", 7.5, GRAY)
T_SRCB = S("semi", 7.5, INK2, spc=0.6)
T_BODY = S(SER(400), 10, BODY)
T_DECK = S(SER(300), 13, BODY)
T_HEAD = S(SER(900), 30, INK, spc=-1.0)

L_COVER, L_BODY, L_SECT, L_FULL = "NP 1면 표지", "NP 기사면", "NP 섹션 1면", "NP 전면"
D = Deck(THEME)
D.prs.core_properties.title = "프린트-퍼스트 뉴스페이퍼 — 탐사보도 특별판 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_SECT, 6: L_FULL})
bg(D.prs.slide_master, PAPER)
for lo in D.layouts.values():
    bg(lo, PAPER)
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ════════════════════════════════════════════════════════════════════
# 망점(halftone) 엔진 — 톤 배열 → 45° 스크린의 다각형 망점 → 자유형 도형(여러 윤곽을 한 도형에)
# ════════════════════════════════════════════════════════════════════
def ht_points(w, h, arr, pitch, angle=45, rcap=0.47, gamma=1.0, minr=0.0045):
    a = math.radians(angle)
    e1 = np.array([math.cos(a), math.sin(a)])
    e2 = np.array([-math.sin(a), math.cos(a)])
    cs = np.array([(0, 0), (w, 0), (0, h), (w, h)])
    us, vs = cs @ e1 / pitch, cs @ e2 / pitch
    I = np.arange(math.floor(us.min()) - 1, math.ceil(us.max()) + 2)
    J = np.arange(math.floor(vs.min()) - 1, math.ceil(vs.max()) + 2)
    II, JJ = np.meshgrid(I, J)
    X = (II * e1[0] + JJ * e2[0]) * pitch
    Y = (II * e1[1] + JJ * e2[1]) * pitch
    m = (X >= 0) & (X <= w) & (Y >= 0) & (Y <= h)
    X, Y = X[m], Y[m]
    if np.isscalar(arr):
        t = np.full(X.shape, float(arr))
    else:
        Hh, Ww = arr.shape
        t = arr[np.clip((Y / h * (Hh - 1)).round().astype(int), 0, Hh - 1),
                np.clip((X / w * (Ww - 1)).round().astype(int), 0, Ww - 1)]
    t = np.clip(t, 0, 1) ** gamma
    r = np.minimum(pitch * np.sqrt(t / math.pi), rcap * pitch)
    k = r >= minr
    order = np.lexsort((X[k], Y[k]))
    return [(float(X[k][i]), float(Y[k][i]), float(r[k][i])) for i in order]


_TRIG = {n: [(math.cos(2 * math.pi * j / n + math.pi / n), math.sin(2 * math.pi * j / n + math.pi / n)) for j in range(n)] for n in (6, 8)}


def dots(slide, ox, oy, pts, color, chunk=2500, name="halftone"):
    """망점 목록을 자유형 도형으로.
    FreeformBuilder로 경계 사각형 custGeom(avLst·gdLst·rect·pathLst가 갖춰진 유효 골격)을 만든 뒤,
    같은 a:path 안의 윤곽만 moveTo/lnTo/close로 채운다(FreeformBuilder의 O(n²) 좌표 변환 회피)."""
    from lxml import etree as ET
    U = 2000.0
    sc = 914400 / U
    out = []
    for k in range(0, len(pts), chunk):
        polys = []
        for cxx, cyy, r in pts[k:k + chunk]:
            n = 8 if r > 0.011 else 6
            X0, Y0 = (ox + cxx) * U, (oy + cyy) * U
            rr = r * U
            polys.append([(int(round(X0 + rr * c)), int(round(Y0 + rr * s_))) for c, s_ in _TRIG[n]])
        if not polys:
            continue
        xs = [p[0] for pg in polys for p in pg]
        ys = [p[1] for pg in polys for p in pg]
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
        fb = slide.shapes.build_freeform(x0, y0, scale=sc)
        fb.add_line_segments([(x1, y0), (x1, y1), (x0, y1)], close=True)
        s = fb.convert_to_shape()
        path = s._element.find(".//" + qn("a:path"))
        for ch_ in list(path):
            path.remove(ch_)
        for pg in polys:
            for j, (px, py) in enumerate(pg):
                op = ET.SubElement(path, qn("a:moveTo" if j == 0 else "a:lnTo"))
                pt = ET.SubElement(op, qn("a:pt"))
                pt.set("x", str(px - x0))
                pt.set("y", str(py - y0))
            ET.SubElement(path, qn("a:close"))
        _strip_style(s)
        set_fill(s, color)
        s.line.fill.background()
        s.name = name
        out.append(s)
    return out


def screen(slide, x, y, w, h, tone, color=INK, pitch=0.075, name="screen"):
    """균일 망점 스크린(신문 '평망' 10~70%)."""
    return dots(slide, x, y, ht_points(w, h, tone, pitch), color, name=name)


def blur(a, rad):
    im = Image.fromarray((np.clip(a, 0, 1) * 255).astype(np.uint8))
    return np.asarray(im.filter(ImageFilter.GaussianBlur(rad))).astype(float) / 255


def grid(W, H):
    yy, xx = np.mgrid[0:H, 0:W].astype(float)
    return xx / W, yy / H


def plumes(u, v, W, H, specs, seed=3):
    rng = np.random.default_rng(seed)
    pl = np.zeros_like(u)
    for sx, base, n, drift, sc, rise in specs:
        for k in range(n):
            t = k / n
            cx_ = sx + drift * t ** 1.5 + rng.normal(0, 0.007)
            cy_ = base - rise * t + rng.normal(0, 0.008)
            rad = (0.018 + 0.08 * t) * sc
            amp = (1.0 - 0.55 * t) * (0.78 + 0.22 * rng.random())
            pl = np.maximum(pl, amp * np.exp(-((((u - cx_) * W / H) ** 2) + (v - cy_) ** 2) / rad ** 2))
    return blur(pl, 3)


def tower(slide, X, top, base, wd, color=INK, lw=1.5):
    """송전탑 와이어프레임(네이티브 선)."""
    waist = top + (base - top) * 0.42
    line(slide, X - wd / 2, base, X - wd * 0.09, waist, color, lw)
    line(slide, X + wd / 2, base, X + wd * 0.09, waist, color, lw)
    line(slide, X - wd * 0.09, waist, X, top, color, lw)
    line(slide, X + wd * 0.09, waist, X, top, color, lw)
    # 가새
    ys = np.linspace(base, waist, 5)
    for i in range(4):
        y1, y2 = ys[i], ys[i + 1]
        f1 = (y1 - waist) / (base - waist)
        f2 = (y2 - waist) / (base - waist)
        hw1 = wd * 0.09 + (wd / 2 - wd * 0.09) * f1
        hw2 = wd * 0.09 + (wd / 2 - wd * 0.09) * f2
        line(slide, X - hw1, y1, X + hw2, y2, color, lw * 0.5)
        line(slide, X + hw1, y1, X - hw2, y2, color, lw * 0.5)
    for fy, aw in ((0.12, 0.62), (0.30, 0.48)):
        yy = top + (base - top) * fy
        line(slide, X - aw * wd, yy, X + aw * wd, yy, color, lw)
        line(slide, X - aw * wd, yy, X - aw * wd * 0.2, yy + 0.18, color, lw * 0.5)
        line(slide, X + aw * wd, yy, X + aw * wd * 0.2, yy + 0.18, color, lw * 0.5)
    return [(X - 0.62 * wd, top + (base - top) * 0.12), (X + 0.62 * wd, top + (base - top) * 0.12),
            (X - 0.48 * wd, top + (base - top) * 0.30), (X + 0.48 * wd, top + (base - top) * 0.30)]


def wire(slide, p1, p2, sag, color=INK, lw=0.5):
    pts = []
    for i in range(25):
        t = i / 24
        pts.append((p1[0] + (p2[0] - p1[0]) * t, p1[1] + (p2[1] - p1[1]) * t + sag * 4 * t * (1 - t)))
    return poly(slide, pts, line=color, lw=lw, closed=False)


def numeral_tone(ch, W, H, glyph_h, cx_frac=0.5, top=0, grad="tb"):
    """Playfair Display Black 숫자(라이닝)를 높이 glyph_h(px)로 맞춰 그린 뒤 농도 그라디언트를 곱한 톤 배열."""
    path = os.path.join(FONTD, "DD5-PlayfairDisplay-Black.ttf")
    feats = ["lnum"]
    f0 = ImageFont.truetype(path, 1000)
    try:
        bb = f0.getbbox(ch, features=feats)
    except Exception:
        feats = None
        bb = f0.getbbox(ch)
    size = int(1000 * glyph_h / (bb[3] - bb[1]))
    f = ImageFont.truetype(path, size)
    bb = f.getbbox(ch, features=feats) if feats else f.getbbox(ch)
    gw = bb[2] - bb[0]
    off = (int(W * cx_frac - gw / 2 - bb[0]), int(top - bb[1]))
    img = Image.new("L", (W, H), 0)
    d = ImageDraw.Draw(img)
    if feats:
        d.text(off, ch, font=f, fill=255, features=feats)
    else:
        d.text(off, ch, font=f, fill=255)
    m = np.asarray(img.filter(ImageFilter.GaussianBlur(1.2))).astype(float) / 255
    u, v = grid(W, H)
    if grad == "tb":
        g = 0.12 + 0.88 * np.clip(v * 1.1, 0, 1) ** 1.3
    elif grad == "bt":
        g = 0.12 + 0.88 * np.clip((1 - v) * 1.1, 0, 1) ** 1.3
    else:
        g = 0.12 + 0.88 * np.clip(u * 1.15, 0, 1) ** 1.2
    return m * g


# ── 텍스트 헬퍼 ───────────────────────────────────────────────────────
def to_front(shape):
    el = shape._element
    tree = el.getparent()
    tree.remove(el)
    ext = tree.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(el)
    else:
        tree.append(el)


def pageno(target_shapes, x, y, w, h, st, prefix="A", align="r"):
    """'A' + 슬라이드 번호 필드(지면 번호)."""
    from lxml import etree as ET
    tb = target_shapes.add_textbox(E(x), E(y), E(w), E(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    txBody = tf._txBody
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    fc, bold, _, eak = FACE[st["f"]]
    ea = FACE[eak][0]
    rpr = (f'<a:rPr lang="en-US" sz="{int(st["s"]*100)}" b="{1 if bold else 0}" spc="{int(st.get("spc",0)*100)}">'
           f'<a:solidFill><a:srgbClr val="{st["c"]}"/></a:solidFill><a:latin typeface="{fc}"/><a:ea typeface="{ea}"/><a:cs typeface="{ea}"/></a:rPr>')
    xml = (f'<a:p xmlns:a="{A_NS}"><a:pPr algn="{align}"/><a:r>{rpr}<a:t>{prefix}</a:t></a:r>'
           f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{rpr}<a:t>‹#›</a:t></a:fld></a:p>')
    txBody.append(ET.fromstring(xml))
    return tb


def tfit(s, x, y, w, paras, h=None, **kw):
    """높이를 실제 폰트 폭 기준으로 계산해 텍스트 상자 생성. 반환: 하단 y."""
    hh = _check_fit(paras, w, 99) / 72 + 0.04
    text(s, x, y, w, h or hh, paras, check=h is not None, **kw)
    return y + hh


def kick(s, x, y, label, color=RED, w=6):
    text(s, x, y, w, 0.2, P(label, S("semi", 8, color, spc=1.2)), wrap=False, check=False)


def rule2(s, x1, x2, y):
    """신문 섹션 괘선: 2pt + 0.5pt 이중선."""
    line(s, x1, y, x2, y, INK, 2)
    line(s, x1, y + 0.055, x2, y + 0.055, INK, 0.5)


def source(s, txt, w=None):
    paras = []
    for ln in txt.split("\n"):
        if ln.startswith("SOURCE") or ln.startswith("NOTE"):
            k, v = ln.split("—", 1)
            paras.append(P([(k + "— ", T_SRCB), (v.strip(), T_SRC)], ls=1.15))
        else:
            paras.append(P(ln, T_SRC, ls=1.15))
    text(s, ML, 7.05, w or span(10), 0.36, paras)


def body(title, kicker, deck=None, src=None, notes=None, tw=None, tsize=30, deck_w=None, th=0.66):
    s = D.slide(L_BODY, notes)
    t = s.shapes.title
    if tw or th != 0.66:
        t.left, t.top, t.width, t.height = E(ML), E(0.98), E(tw or CW), E(th)
    st = S(SER(900), tsize, INK, spc=-1.0)
    fill_tf(t.text_frame, PP(title, st, 1.12))
    _check_fit(PP(title, st, 1.12), tw or CW, th, label="title")
    kick(s, ML, 0.8, kicker)
    if deck:
        text(s, ML, 1.6, deck_w or (tw or CW), 0.34, PP(deck, T_DECK, 1.3))
    if src:
        source(s, src)
    return s


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 마스터 레이아웃
# ════════════════════════════════════════════════════════════════════
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 2.78, 6.6, 1.9, 60,
                  SER(900), PAPER, spc=-2.0, ls=1.0, prompt="1면 톱 헤드라인 (2줄)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.78, 5.3, 0.95, 14,
                  SER(300), TINT2, ls=1.25, prompt="데크 — 기사의 핵심을 2~3줄로")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.98, CW, 0.66, 30, SER(900), INK,
                  spc=-1.0, ls=1.0, prompt="헤드라인 — 결론 한 줄 (30pt)")
lo = D.layouts[L_SECT]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 2.62, 6.3, 2.0, 58, SER(900), INK,
                  spc=-2.0, ls=0.98, prompt="섹션 제목 (2줄)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 4.72, 5.5, 0.95, 14, SER(300), BODY,
                  ls=1.25, prompt="섹션 데크 — 이 파트가 밝히는 것")

sc = D.scratch()
MAST = "The Haesol Ledger"
DATE = "2026년 12월 1일 화요일"
# 기사면·섹션 1면 폴리오
for lname in (L_BODY, L_SECT):
    D.move_to_layout(text(sc, ML, 0.27, 3.2, 0.28, P(MAST, S(PF(900), 13, INK)), wrap=False, check=False), lname)
    D.move_to_layout(text(sc, ML + 3.0, 0.32, CW - 6.0, 0.2, P("탐사보도 특별판  ·  불 꺼지지 않는 도시  ·  연속 기획 1회",
                                                              S("med", 7.5, INK2, spc=1.0), a="c"), wrap=False, check=False), lname)
    D.move_to_layout(text(sc, CR - 3.0, 0.32, 2.62, 0.2, P(DATE + "  |", S("med", 7.5, INK2, spc=0.6), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(pageno(sc.shapes, CR - 0.36, 0.31, 0.36, 0.2, S("bold", 8, INK, spc=0.4)), lname)
    D.move_to_layout(line(sc, ML, 0.6, CR, 0.6, INK, 2), lname)
    D.move_to_layout(line(sc, ML, 0.655, CR, 0.655, INK, 0.5), lname)
    D.move_to_layout(line(sc, ML, 6.98, CR, 6.98, INK, 0.5), lname)
# 1면 표지 — 귀(ear)·제호·괘선
lc = L_COVER
D.move_to_layout(text(sc, ML, 0.27, 3.5, 0.2, P("VOL. 41  ·  NO. 12,688", T_META), wrap=False, check=False), lc)
D.move_to_layout(text(sc, ML + 3.5, 0.27, CW - 7.0, 0.2, P(DATE + "  ·  탐사보도 특별판", T_META, a="c"), wrap=False, check=False), lc)
D.move_to_layout(text(sc, CR - 3.5, 0.27, 3.5, 0.2, P("1,500원", T_META, a="r"), wrap=False, check=False), lc)
D.move_to_layout(line(sc, ML, 0.5, CR, 0.5, INK, 0.5), lc)
D.move_to_layout(text(sc, 0.3, 0.42, W_ - 0.6, 1.5, P(MAST, S(PF(900), 97, INK, spc=-1.0), a="c"),
                      anchor="m", wrap=False, check=False), lc)
D.move_to_layout(line(sc, ML, 1.9, CR, 1.9, INK, 2), lc)
D.move_to_layout(line(sc, ML, 1.965, CR, 1.965, RED, 0.75), lc)
D.move_to_layout(text(sc, ML, 2.03, 4, 0.2, P("해솔일보  ·  1985년 창간  ·  서부판", T_META), wrap=False, check=False), lc)
D.move_to_layout(text(sc, ML + 3.5, 2.03, CW - 7.0, 0.2, P("INVESTIGATIVE SPECIAL  —  18개월 추적", T_META, a="c"), wrap=False, check=False), lc)
D.move_to_layout(pageno(sc.shapes, CR - 1.0, 2.03, 1.0, 0.2, S("semi", 7.5, INK, spc=1.0)), lc)

# ════════════════════════════════════════════════════════════════════
# 숫자표 (모든 장이 이 표만 참조한다)
# ════════════════════════════════════════════════════════════════════
YEARS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027E", "2028E", "2029E", "2030E"]
DC = [290, 340, 410, 550, 700, 880, 1040, 1240, 1480, 1760, 2050, 2380]
NONDC = [2520, 2500, 2530, 2550, 2560, 2560, 2550, 2550, 2560, 2570, 2580, 2590]
DEMAND = [a + b for a, b in zip(DC, NONDC)]          # 2810 … 3790(2026) … 4970
SUPPLY = [3600, 3600, 3750, 3750, 3900, 3900, 4050, 4050, 4200, 4200, 4600, 4600]
RES = [(s_ - d_) / d_ * 100 for s_, d_ in zip(SUPPLY, DEMAND)]   # 28.1 … 6.9 … −3.0
HOUSE26, IND26, HOUSE19, IND19 = 1180, 1370, 1150, 1370
assert DEMAND[7] == 3790 and DC[7] == HOUSE26 + 60 and DEMAND[0] == DC[0] + HOUSE19 + IND19
CENTERS = [  # 이름, 운영사, 위치, 가동, MW, 심의일수, 비고
    ("동림 DC", "한결데이터", "동림동", 2014, 30, 94, ""),
    ("갈매 엣지센터", "스텔라랙", "갈매동", 2016, 60, 88, ""),
    ("해솔 IDC-A", "한결데이터", "서부산단", 2017, 120, 71, ""),
    ("은하 IDC", "은하넷", "은하동", 2019, 80, 63, ""),
    ("미래로 DC", "모아인프라", "북항구", 2020, 50, 52, "하늘채 2대 주주"),
    ("갈매 2센터", "스텔라랙", "갈매동", 2021, 70, 47, ""),
    ("송림 DC", "청람클라우드", "송림동", 2022, 140, 38, ""),
    ("북항 디지털파크", "북항디지털", "북항구", 2023, 150, 33, ""),
    ("서해 1캠퍼스", "누리스택", "서부산단", 2024, 180, 31, "냉각탑 3기"),
    ("서해 2캠퍼스", "누리스택", "서부산단", 2025, 160, 27, "A20 정정"),
    ("송림 2센터", "청람클라우드", "송림동", 2026, 90, 24, ""),
    ("하늘채 DC", "하늘채데이터(SPC)", "서부산단", 2026, 110, 19, "시 출자 51%"),
]
assert sum(c[4] for c in CENTERS) == 1240
for i, yv in enumerate(range(2019, 2027)):
    assert sum(c[4] for c in CENTERS if c[3] <= yv) == DC[i]
AVG11 = sum(c[5] for c in CENTERS[:-1]) / 11      # 51.6 → 52일
STEPS = [("사전 상담", "투자유치과", 7, 2), ("전력 공급 검토", "에너지계획과", 21, 3), ("건축 심의", "건축위원회", 12, 6),
         ("환경 검토", "환경정책과", 8, 5), ("최종 허가", "시장 결재", 4, 3)]
assert sum(x[2] for x in STEPS) == 52 and sum(x[3] for x in STEPS) == 19

# ════════════════════════════════════════════════════════════════════
# 01 1면 표지 — 역망점 야경(잉크 바탕 + 종이색 망점) + 제호
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[NP 1면 표지] 제호·귀·괘선은 레이아웃에 고정돼 있고, 헤드라인과 데크는 플레이스홀더다. "
            "아래 야경은 잉크 사각형 위에 종이색 망점(역망점)과 송전탑·건물 실루엣을 얹은 네이티브 도형이다 — 실제 사진으로 바꿀 때는 흑백 변환 후 같은 자리(y 2.32in 아래 전폭)에 넣고 헤드라인을 맨 앞으로 올린다. "
            "하단 티저 3개는 이 호의 주요 지면 번호와 맞춘다.")
IY, IH = 2.32, 5.18
box(s, 0, IY, W_, IH, fill=INK, name="photo-bg")
Wp, Hp = 1000, 389
u, v = grid(Wp, Hp)
hz = 0.80
b = 0.015 + 0.64 * np.exp(-(((u - 0.63) / 0.42) ** 2 + ((v - 0.86) / 0.34) ** 2))
pl = plumes(u, v, Wp, Hp, [(0.565, 0.60, 34, 0.20, 1.0, 0.60), (0.668, 0.625, 30, 0.17, 0.9, 0.55), (0.775, 0.655, 24, 0.13, 0.75, 0.46)])
b = np.maximum(b, pl * (0.42 + 0.58 * np.clip((v - 0.05) / 0.6, 0, 1)) * 0.95)
mask = np.clip((u - 0.36) / 0.10, 0, 1) * np.maximum(np.clip((u - 0.47) / 0.12, 0, 1), np.clip((v - 0.60) / 0.08, 0, 1))
b = b * mask
b[v > hz] = 0.0
dots(s, 0, IY, ht_points(W_, IH, b, 0.085), PAPER, name="halftone-night")
Yv = lambda vv: IY + vv * IH
hall = [(4.95, Yv(hz)), (4.95, Yv(0.705)), (6.25, Yv(0.705)), (6.25, Yv(0.672)), (6.95, Yv(0.672)), (6.95, Yv(0.705)),
        (8.05, Yv(0.705)), (8.05, Yv(0.66)), (8.3, Yv(0.66)), (8.3, Yv(0.645)), (8.95, Yv(0.645)), (8.95, Yv(0.66)),
        (10.35, Yv(0.66)), (10.35, Yv(0.692)), (11.55, Yv(0.692)), (11.55, Yv(0.68)), (13.4, Yv(0.68)), (13.4, Yv(hz))]
poly(s, hall, fill=INK, name="silhouette-halls")
for sx_, top in ((0.565, 0.60), (0.668, 0.625), (0.775, 0.655)):
    X = sx_ * W_
    poly(s, [(X - 0.1, Yv(0.71)), (X - 0.075, Yv(top)), (X + 0.075, Yv(top)), (X + 0.1, Yv(0.71))], fill=INK, name="stack")
for k in range(9):  # 홀 외벽 경관등 (종이색 점)
    box(s, 5.3 + k * 0.62, Yv(0.735), 0.05, 0.05, fill=PAPER, shape="oval")
arms = tower(s, 12.35, Yv(0.30), Yv(hz), 0.95, INK, 1.75)
for p in arms[::2]:
    wire(s, p, (8.05, Yv(0.66)), 0.34, INK, 0.6)
for p in arms[1::2]:
    wire(s, p, (13.6, Yv(0.36)), 0.08, INK, 0.6)
for k in range(13):
    box(s, (0.53 + k * 0.036) * W_ - 0.025, Yv(0.862), 0.05, 0.05, fill=PAPER, shape="oval")
# 헤드라인 영역
line(s, ML, 2.6, ML + 0.42, 2.6, RED, 3)
text(s, ML + 0.55, 2.52, 5, 0.2, P("단독  ·  탐사 — 데이터센터와 전력", S("semi", 8, PAPER, spc=1.2)), wrap=False, check=False)
ph = s.shapes.title
fill_tf(ph.text_frame, PP("불 꺼지지 않는\n도시", S(SER(900), 60, PAPER, spc=-2.0), 1.04))
_check_fit(PP("불 꺼지지 않는\n도시", S(SER(900), 60, PAPER, spc=-2.0), 1.04), 6.6, 1.9, label="cover title")
sub = s.placeholders[1]
fill_tf(sub.text_frame, PP("해솔시 데이터센터 12곳이 시민 84만 가구보다 많은 전기를 쓴다. 그중 한 곳은 신청 19일 만에 허가가 났다.",
                           S(SER(300), 14, TINT2), 1.45))
_check_fit(PP("해솔시 데이터센터 12곳이 시민 84만 가구보다 많은 전기를 쓴다. 그중 한 곳은 신청 19일 만에 허가가 났다.",
              S(SER(300), 14, TINT2), 1.45), 5.3, 0.95, label="cover deck")
to_front(ph)
to_front(sub)
text(s, ML, 5.82, 6, 0.2, P("글 한지원·박도윤 기자   데이터 임서연   사진 오태경   그래픽 정하람", S("med", 7.5, TINT, spc=0.6)),
     wrap=False, check=False)
teas = [("A5", "7년 새 4.3배,\n데이터센터의 전기"), ("A11", "입수 문건 — 신청\n46일 전의 ‘확약’"), ("A17", "12곳 전수 조사,\n심의는 짧아졌다")]
for i, (pg, tt) in enumerate(teas):
    x0 = ML + i * 1.95
    if i:
        line(s, x0 - 0.14, 6.3, x0 - 0.14, 7.12, INK2, 0.5)
    text(s, x0, 6.24, 1.0, 0.4, P(pg, S(PF(900), 20, PAPER)), wrap=False, check=False)
    text(s, x0, 6.68, 1.75, 0.46, PP(tt, S("med", 8, TINT2), 1.3))
text(s, 7.0, 7.2, CR - 7.0, 0.2, P("사진 — 서부산업단지 데이터센터 단지, 11월 26일 오전 3시 12분. 오태경 기자", S("reg", 7, TINT), a="r"),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 오늘의 지면 (인덱스)
# ════════════════════════════════════════════════════════════════════
s = body("이번 특별판은 수요·허가·대가 세 갈래로 읽는다", "A2  ·  오늘의 지면",
         deck="18개월 동안 모은 문건 214쪽과 계량 기록 7년 치를 21개 면에 나눴다. 쪽 번호가 곧 지면 번호다.",
         src="NOTE — 지면 번호(A1~A21)는 슬라이드 번호 필드와 연동된다. 순서를 바꾸면 이 목록의 번호도 함께 고친다.",
         notes="[NP 기사면 — 오늘의 지면] 신문 인덱스 원형. 파트 3단(번호·제목·요약·기사 목록) + 우측 '귀' 사이드바(오늘의 수치·취재 노트). "
               "기사 목록의 쪽 번호는 실제 슬라이드 번호와 맞춘다. 파트가 2개면 3단을 2단(각 4.5열)으로 넓힌다.")
parts = [("1", "수요", "전기를 삼키는 건물들", "7년 치 계량 기록으로 데이터센터 전력을 추적했다.",
          [("A5", "7년 새 4.3배, 2030년엔 또 두 배"), ("A6", "84만 가구보다 많은 1,240MW"), ("A7", "예비율 28%에서 7%로"), ("A8", "서부산업단지 한 곳에 46%")]),
         ("2", "허가", "19일 만의 허가", "문건과 등기부, 인사 기록을 맞춰 하늘채의 시간표를 재구성했다.",
          [("A10", "르포 — 아파트 420m 앞 냉각탑"), ("A11", "입수 문건 — 신청 46일 전의 확약"), ("A12", "52일과 19일, 다섯 단계 비교"),
           ("A13", "메모에서 가동까지 21개월"), ("A14", "SPC 지분 구조와 전직 국장")]),
         ("3", "대가", "청구서는 누구에게", "세수와 송전탑, 예비율을 주민의 자리에서 다시 셌다.",
          [("A17", "12곳 전수 조사"), ("A18", "피크 전력의 33%"), ("A19", "두 개의 장부 — 사설"), ("A20", "바로잡습니다 · 취재 방법")])]
for i, (num, nm, ttl, summ, items) in enumerate(parts):
    x = cx(i * 3)
    w = span(3)
    line(s, x, 2.2, x + w, 2.2, INK, 2)
    text(s, x - 0.03, 2.22, 1.0, 1.0, P(num, S(PF(900), 66, INK)), wrap=False, check=False)
    kick(s, x + 0.82, 2.42, f"PART {num}  —  {nm}")
    text(s, x + 0.82, 2.66, w - 0.82, 0.62, PP(ttl, S(SER(900), 17, INK, spc=-0.5), 1.15))
    text(s, x, 3.42, w, 0.62, PP(summ, S(SER(400), 9.5, BODY), 1.5))
    line(s, x, 4.12, x + w, 4.12, INK, 0.5)
    for k, (pg, it) in enumerate(items):
        y = 4.12 + k * 0.5
        text(s, x, y + 0.15, 0.55, 0.22, P(pg, S("bold", 8.5, RED if (i == 1 and k == 1) else INK, spc=0.4)), wrap=False, check=False)
        text(s, x + 0.55, y + 0.13, w - 0.55, 0.26, P(it, S(SER(500), 10, INK)), check=True)
        line(s, x, y + 0.5, x + w, y + 0.5, TINT, 0.5)
# 귀(ear) 사이드바
x, w = cx(9), span(3)
line(s, x, 2.2, x + w, 2.2, INK, 2)
kick(s, x, 2.32, "오늘의 수치 — 피크 예비율")
text(s, x - 0.03, 2.5, w, 1.0, P([("6.9", S(PF(900), 62, RED, spc=-1.5)), ("%", S(PF(900), 30, RED))]), wrap=False, check=False)
text(s, x, 3.5, w, 0.34, PP("해솔시 공급 가능 용량 대비 여유, 2026년 11월. 2019년엔 28.1%였다.", S("reg", 8, BODY), 1.35))
# 예비율 스파크라인
sx0, sx1, sy0, sy1 = x, x + w, 3.98, 4.86
vmin, vmax = -5, 30
yk = lambda r: sy1 - (r - vmin) / (vmax - vmin) * (sy1 - sy0)
xs = [sx0 + (sx1 - sx0) * i / 9 for i in range(10)]
line(s, sx0, yk(0), sx1, yk(0), INK, 0.5, dash="sysdash")
poly(s, [(xs[i], yk(RES[i])) for i in range(8)], line=INK, lw=1.25, closed=False)
poly(s, [(xs[i], yk(RES[i])) for i in range(7, 10)], line=INK, lw=1.0, closed=False)
for i in (0, 7, 9):
    box(s, xs[i] - 0.035, yk(RES[i]) - 0.035, 0.07, 0.07, fill=RED if i == 9 else INK)
text(s, sx0, yk(RES[0]) - 0.22, 1.0, 0.18, P("28.1", S("semi", 7.5, INK)), wrap=False, check=False)
text(s, sx1 - 1.0, yk(RES[9]) + 0.04, 1.0, 0.18, P("2028E −3.0", S("semi", 7.5, RED), a="r"), wrap=False, check=False)
text(s, sx0, sy1 + 0.04, 1.0, 0.16, P("2019", S("reg", 7, GRAY)), wrap=False, check=False)
text(s, sx1 - 1.0, sy1 + 0.04, 1.0, 0.16, P("2028E", S("reg", 7, GRAY), a="r"), wrap=False, check=False)
line(s, x, 5.22, x + w, 5.22, INK, 0.5)
kick(s, x, 5.3, "취재 노트", color=INK)
notes_ = [("정보공개청구", "37건"), ("입수 문건", "214쪽"), ("인터뷰", "41명"), ("현장 취재", "23회")]
for k, (a_, b_) in enumerate(notes_):
    y = 5.52 + k * 0.33
    text(s, x, y + 0.06, 1.6, 0.2, P(a_, S(SER(500), 9.5, INK)), wrap=False, check=False)
    text(s, x + w - 1.2, y, 1.2, 0.3, P(b_, S(PF(900), 14, INK), a="r"), wrap=False, check=False)
    line(s, x, y + 0.33, x + w, y + 0.33, TINT, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 1면 톱기사 — 다단 칼럼·드롭캡·망점 사진·사이드바
# ════════════════════════════════════════════════════════════════════
s = body("데이터센터 12곳, 해솔시\n84만 가구보다 전기를 더 쓴다", "A3  ·  종합 — 탐사보도 1회", tw=span(9), tsize=34, th=1.2,
         src="SOURCE — 해솔시 에너지계획과 계약전력 대장·시간대별 계량자료(정보공개청구), 본지 데이터팀 분석. 모든 수치는 가상 자료.",
         notes="[NP 기사면 — 1면 톱기사] 헤드라인 2줄(34pt)·데크·바이라인 뒤 3단 본문. 첫 단은 3줄 드롭캡, 가운데 6열은 망점 사진+캡션, 그 아래 2단이 이어진다. "
               "우측 3열은 '이번 탐사로 확인한 것' 사이드바. 본문을 교체하면 각 단 하단이 비거나 넘치지 않게 문장 길이로 맞춘다(빌드 경고로 확인).")
text(s, ML, 2.25, span(9), 0.34, PP("7년 새 4.3배. 피크 예비율은 6.9%까지 내려갔고, 한 곳은 신청 19일 만에 허가가 났다.", T_DECK, 1.3))
text(s, ML, 2.68, span(9), 0.2, P([("글  ", T_METAG), ("한지원·박도윤 기자", T_META), ("     사진  ", T_METAG), ("오태경 기자", T_META), ("     해솔시 서부산업단지 현장", T_METAG)]), wrap=False, check=False)
line(s, ML, 2.93, ML + span(9), 2.93, INK, 0.5)
TB = S(SER(400), 10, BODY)
BY0 = 3.08
colA = ("해솔시 서부산업단지에서는 밤에도 불이 꺼지지 않는다. 축구장 30개 넓이의 부지에 들어선 데이터센터 네 곳이 하루 24시간 서버를 돌리고, 냉각탑 세 기가 쉬지 않고 증기를 뿜는다.",
        "본지 탐사보도팀이 18개월 동안 정보공개청구 37건과 내부 문건 214쪽을 분석한 결과, 해솔시에서 가동 중인 데이터센터 12곳의 계약 전력은 1,240MW로 시내 84만 가구의 피크 전력 1,180MW를 넘어섰다. 데이터센터 한 곳이 평균 7만 가구만큼 전기를 쓰는 셈이다.",
        "해솔시는 이 수치를 한 번도 공개하지 않았다. 시 에너지계획과는 “계약 전력은 실제 사용량보다 크다”고 했지만, 2026년 1월 피크일 실측에서도 데이터센터 사용량은 계약 전력의 91%였다. 계약한 전기의 대부분을 실제로 쓰고 있다는 뜻이다.")
# 드롭캡
DC_ST = S(SER(900), 44, INK)
text(s, ML - 0.02, BY0 - 0.08, 0.62, 0.72, P(colA[0][0], DC_ST), wrap=False, check=False)


def split_lines(txt, st, width_in, nlines):
    words = txt.split(" ")
    cur, out, n = "", [], 1
    for i, wd in enumerate(words):
        trial = (cur + " " + wd) if cur else wd
        if text_w(trial, st) <= width_in * 72:
            cur = trial
        else:
            n += 1
            if n > nlines:
                return " ".join(words[:i]), " ".join(words[i:])
            cur = wd
    return txt, ""


head_, rest_ = split_lines(colA[0][1:], TB, span(3) - 0.62, 3)
text(s, ML + 0.6, BY0, span(3) - 0.6, 0.72, PP(head_, TB, 1.5, a="j"))
yA = tfit(s, ML, BY0 + 0.69, span(3), [PP(rest_, TB, 1.5, a="j", sa=5), PP(colA[1], TB, 1.5, a="j", sa=5), PP(colA[2], TB, 1.5, a="j")])
# 망점 사진(낮 — 냉각탑 증기)
PX, PY, PW, PH = cx(3), BY0, span(6), 1.78
Wp, Hp = 700, int(700 * PH / PW)
u, v = grid(Wp, Hp)
t = 0.62 - 0.30 * v
pl = plumes(u, v, Wp, Hp, [(0.30, 0.78, 34, -0.16, 3.4, 0.80), (0.45, 0.80, 32, -0.12, 3.0, 0.78), (0.60, 0.82, 28, -0.09, 2.6, 0.72)], seed=11)
shade = np.clip((v - 0.15) / 0.8, 0, 1)
t = t * (1 - pl * 0.97) + pl * 0.30 * shade * (1 - pl)
t[v > 0.86] = 0.62
dots(s, PX, PY, ht_points(PW, PH, t, 0.06), INK, name="halftone-plumes")
for sx_ in (0.30, 0.45, 0.60):
    X = PX + sx_ * PW
    poly(s, [(X - 0.13, PY + PH * 0.90), (X - 0.08, PY + PH * 0.76), (X + 0.08, PY + PH * 0.76), (X + 0.13, PY + PH * 0.90)], fill=INK)
poly(s, [(PX, PY + PH), (PX, PY + PH * 0.88), (PX + PW * 0.18, PY + PH * 0.88), (PX + PW * 0.18, PY + PH * 0.84), (PX + PW * 0.72, PY + PH * 0.84),
         (PX + PW * 0.72, PY + PH * 0.87), (PX + PW, PY + PH * 0.87), (PX + PW, PY + PH)], fill=INK)
box(s, PX, PY, PW, PH, line=INK, lw=0.5)
text(s, PX, PY + PH + 0.06, PW, 0.34, PP([("사진 — ", T_CAPB), ("서해 1캠퍼스 냉각탑 세 기. 11월 26일 오후, 솔내마을 쪽에서 촬영했다. 오태경 기자", T_CAP)], T_CAP, 1.35))
colB = "증가 속도도 가파르다. 2019년 290MW였던 데이터센터 전력은 7년 만에 4.3배가 됐다. 같은 기간 가정과 산업·상업 수요는 2,520MW에서 2,550MW로 1% 남짓 늘었다. 늘어난 수요 980MW 가운데 950MW가 데이터센터 몫이다. 허가 신청 대기 9건이 모두 들어서면 2030년엔 2,380MW가 된다."
colC = "전력망은 이 속도를 따라가지 못했다. 공급 가능 용량은 3,600MW에서 4,050MW로 늘었을 뿐이고, 피크 예비율은 28.1%에서 6.9%로 떨어졌다. 허가 과정에도 의문이 남는다. 하늘채 데이터센터는 신청 19일 만에 허가를 받았다. 다른 11곳 평균의 3분의 1 남짓이다. 시는 “통상 절차”라고 답했다. (A11–A14)"
BY1 = PY + PH + 0.5
tfit(s, cx(3), BY1, span(3), PP(colB, TB, 1.5, a="j"), h=6.86 - BY1)
tfit(s, cx(6), BY1, span(3), PP(colC, TB, 1.5, a="j"), h=6.86 - BY1)
line(s, cx(3) - GUT / 2, BY1, cx(3) - GUT / 2, 6.86, TINT, 0.5)
line(s, cx(6) - GUT / 2, BY1, cx(6) - GUT / 2, 6.86, TINT, 0.5)
# 사이드바
x, w = cx(9), span(3)
line(s, x, 1.0, x + w, 1.0, INK, 2)
kick(s, x, 1.1, "이번 탐사로 확인한 것")
finds = [("데이터센터 12곳 계약 전력 1,240MW. 시내 84만 가구의 피크 1,180MW보다 많다.", "A5–A6"),
         ("피크 예비율 28.1%(2019) → 6.9%(2026). 2028년엔 수요가 공급을 130MW 넘을 전망이다.", "A7"),
         ("하늘채 허가 19일, 다른 11곳 평균 52일. ‘전력 공급 사전 확약’은 신청 46일 전에 작성됐다.", "A11–A12"),
         ("사업 SPC 2대 주주의 대표는 시 투자유치국장 출신 A씨. 퇴직 한 달 뒤 취임했다.", "A14")]
y = 1.42
for k, (tx, pg) in enumerate(finds):
    text(s, x, y - 0.04, 0.6, 0.45, P(f"0{k+1}", S(PF(900), 22, INK)), wrap=False, check=False)
    yb = tfit(s, x + 0.55, y, w - 0.55, PP(tx, S(SER(500), 10, INK), 1.45))
    text(s, x + 0.55, yb + 0.02, w - 0.55, 0.18, P("→ " + pg, S("semi", 7.5, RED, spc=0.6)), wrap=False, check=False)
    y = yb + 0.3
    if k < 3:
        line(s, x, y, x + w, y, TINT, 0.5)
        y += 0.16

# ════════════════════════════════════════════════════════════════════
# 섹션 1면 공용
# ════════════════════════════════════════════════════════════════════
def section(num, part, title, deck, items, grad, notes):
    s = D.slide(L_SECT, notes)
    fill_tf(s.shapes.title.text_frame, PP(title, S(SER(900), 58, INK, spc=-2.0), 1.04))
    _check_fit(PP(title, S(SER(900), 58, INK, spc=-2.0), 1.04), 6.3, 2.0, label="section title")
    fill_tf(s.placeholders[1].text_frame, PP(deck, S(SER(300), 14, BODY), 1.45))
    _check_fit(PP(deck, S(SER(300), 14, BODY), 1.45), 5.5, 0.95, label="section deck")
    kick(s, ML, 2.25, f"SECTION A  ·  PART {num} / 3  —  {part}")
    line(s, ML, 5.82, ML + 5.6, 5.82, INK, 0.5)
    for k, (pg, it) in enumerate(items):
        y = 5.82 + k * 0.29
        text(s, ML, y + 0.06, 0.6, 0.2, P(pg, S("bold", 8, INK, spc=0.4)), wrap=False, check=False)
        text(s, ML + 0.6, y + 0.05, 5.0, 0.22, P(it, S(SER(400), 9.5, BODY)), wrap=False, check=False)
        line(s, ML, y + 0.29, ML + 5.6, y + 0.29, TINT, 0.5)
    # 망점 숫자
    BX, BYY, BW, BH = 6.7, 0.75, W_ - 6.7, 6.12
    Wn, Hn = int(BW * 100), int(BH * 100)
    arr = numeral_tone(num, Wn, Hn, 640, 0.56, 22, grad)
    dots(s, BX, BYY, ht_points(BW, BH, arr, 0.088), INK, name="halftone-numeral")
    return s


# ════════════════════════════════════════════════════════════════════
# 04 섹션 1 — 수요
# ════════════════════════════════════════════════════════════════════
section("1", "수요", "전기를 삼키는\n건물들", "해솔시 전력 수요 증가분의 97%가 데이터센터에서 나왔다. 7년 치 계량 기록으로 추적했다.",
        [("A5", "7년 새 4.3배, 2030년엔 또 두 배"), ("A6", "84만 가구보다 많은 1,240MW"), ("A7", "예비율 28%에서 7%로"), ("A8", "서부산업단지 한 곳에 46%")],
        "tb", "[NP 섹션 1면] 섹션 제목·데크는 플레이스홀더. 우측 거대 숫자는 Playfair Display 숫자를 망점 스크린으로 분해한 자유형 도형이다 — 파트 번호를 바꾸려면 build.py의 numeral_tone(…)으로 다시 생성하거나 같은 크기의 숫자 텍스트(옅은 잉크)로 대체한다. "
        "하단 목록은 이 파트의 기사와 지면 번호.")

# ════════════════════════════════════════════════════════════════════
# 05 히어로 차트 — 데이터센터 전력 수요 (네이티브 세로 막대)
# ════════════════════════════════════════════════════════════════════
s = body("데이터센터 전력 7년 새 4.3배… 2030년엔 또 두 배", "A5  ·  PART 1 — 수요",
         deck="2019년 290MW에서 2026년 1,240MW로. 허가 신청 대기 9건이 모두 가동하면 2030년 2,380MW가 된다.",
         src="SOURCE — 해솔시 에너지계획과 계약전력 대장(정보공개청구), 본지 데이터팀 분석. 2027E 이후는 허가 신청 대기 물량 기준 추정. 가상 자료.",
         notes="[NP 기사면 — 히어로 차트] 막대는 네이티브 차트(우클릭 > 데이터 편집). 실적은 잉크, 기준 연도 1개만 빨강, 전망은 50% 잉크 회색. "
               "전망 구간 뒤 망점 띠·'실적|전망' 구분선·브래킷·×4.3 주석은 도형이므로 연도 수가 바뀌면 bar_geom 좌표로 함께 옮긴다. 막대 폭:간격 = 3:2(gap 67).")
text(s, ML, 2.1, CW, 0.2, P([("CHART 1  —  ", T_KICK), ("해솔시 데이터센터 전력 수요(계약 전력 기준), 2019–2030E", T_META), ("   단위 MW", T_METAG)]), wrap=False, check=False)
line(s, ML, 2.34, CR, 2.34, INK, 0.5)
CX, CY, CWd, CH = ML, 2.42, CW, 4.46
PL = (0.0, 0.10, 1.0, 0.82)
VMAX = 2650
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 12, 67, VMAX)
xdiv = PX + PW * 8 / 12
# 전망 구간 망점 띠 (시그니처 변주)
Wb, Hb = 300, 270
u, v = grid(Wb, Hb)
dots(s, xdiv, PY, ht_points(PX + PW - xdiv, vy(0) - PY, 0.03 + 0.15 * u ** 1.3, 0.07), TINT, name="halftone-forecast")
cd = CategoryChartData()
cd.categories = YEARS
cd.add_series("데이터센터 전력 수요", DC, number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, INK2, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK2, 9, line=INK, lw=0.75, face="semi")
pl_ = ch.plots[0]
pl_.gap_width = 67
ser = pl_.series[0]
fill_of(ser.format, INK)
for i in range(12):
    if i == 7:
        fill_of(ser.points[i].format, RED)
    elif i > 7:
        fill_of(ser.points[i].format, GRAY)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = "#,##0", False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(12), rgb(INK), "Noto Serif KR"
for i in range(7, 12):
    pdl = ser.points[i].data_label
    pdl.font.size, pdl.font.name = Pt(13 if i == 7 else 12), "Noto Serif KR Black" if i == 7 else "Noto Serif KR"
    pdl.font.color.rgb = rgb(RED if i == 7 else INK2)
    pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch, ea="Noto Serif KR", latin="Pretendard SemiBold")
line(s, xdiv, PY - 0.25, xdiv, vy(0), INK, 0.5, dash="sysdash")
text(s, xdiv - 1.0, PY - 0.3, 0.92, 0.18, P("실적", S("semi", 7.5, INK, spc=1.0), a="r"), wrap=False, check=False)
text(s, xdiv + 0.08, PY - 0.3, 1.0, 0.18, P("전망", S("semi", 7.5, GRAY, spc=1.0)), wrap=False, check=False)
# ×4.3 주석
text(s, ML - 0.02, 2.5, 4.2, 1.5, P([("×", S(PF(400), 60, INK)), ("4.3", S(PF(900), 104, INK, spc=-3))]), wrap=False, check=False)
text(s, ML + 0.05, 4.36, 3.6, 0.5, PP("2019 → 2026  ·  연평균 23.1% 증가\n같은 기간 가정·산업·상업 수요는 +1.2%", S("semi", 8, INK2, spc=0.3), 1.45))
# 2026 주석
yb26 = vy(DC[7]) - 0.3
text(s, cc(4) - 0.6, yb26 - 0.62, 2.9, 0.42, PP("하늘채(110MW)·송림 2센터(90MW)\n2026년 가동", S(SER(500), 9, INK), 1.35, a="r"))
line(s, cc(4) + 2.35, yb26 - 0.4, cc(7) - bw_ / 2 - 0.05, yb26 - 0.4, INK, 0.5)
line(s, cc(7) - bw_ / 2 - 0.05, yb26 - 0.4, cc(7) - bw_ / 2 - 0.05, yb26 + 0.05, INK, 0.5)
# 전망 브래킷
yb = vy(DC[11]) - 0.42
line(s, cc(8), yb, cc(11), yb, INK, 0.5)
line(s, cc(8), yb, cc(8), yb + 0.08, INK, 0.5)
line(s, cc(11), yb, cc(11), yb + 0.08, INK, 0.5)
lab = "+1,140MW  ·  신청 대기 9건"
lw_ = text_fit_w([P(lab, S("semi", 8, INK))]) + 0.16
box(s, (cc(8) + cc(11)) / 2 - lw_ / 2, yb - 0.11, lw_, 0.22, fill=PAPER, paras=P(lab, S("semi", 8, INK), a="c"), inset=0.02, inset_tb=0, check=False)

# ════════════════════════════════════════════════════════════════════
# 06 큰 숫자 — 1,240MW
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[NP 전면 — 큰 숫자] 한 숫자가 지면을 지배하는 쇼피스. 숫자는 Playfair Display Black 300pt(올드스타일 숫자), 단위는 64pt Regular로 크기 대비를 준다. "
            "하단 비교 막대는 잉크 실선(주인공)과 50% 망점(비교 대상)으로 구분한다 — 막대 길이는 값에 비례하게 함께 고친다.")
text(s, ML, 0.4, 5, 0.2, P("A6  ·  PART 1 — 수요", T_KICK), wrap=False, check=False)
text(s, CR - 3.0, 0.36, 3.0, 0.26, P(MAST, S(PF(900), 12, INK), a="r"), wrap=False, check=False)
line(s, ML, 0.68, CR, 0.68, INK, 2)
text(s, 0.28, 0.55, 10.4, 4.3, P("1,240", S(PF(900), 300, INK, spc=-8)), anchor="m", wrap=False, check=False)
text(s, 10.25, 2.52, 2.5, 1.1, P("MW", S(PF(400), 64, INK, spc=-1)), wrap=False, check=False)
line(s, 10.38, 3.7, CR, 3.7, INK, 0.5)
text(s, 10.38, 3.78, CR - 10.38, 0.62, PP("해솔시 데이터센터 12곳의 계약 전력 합계. 2026년 11월 기준.", S("reg", 9, BODY), 1.4))
line(s, ML, 4.92, CR, 4.92, INK, 0.5)
text(s, ML, 5.06, span(9), 0.56, PP("84만 가구가 한꺼번에 켜는 전기보다 많다", S(SER(900), 28, INK, spc=-0.8), 1.1))
BL, BS = ML + 2.15, 8.6 / 1240
rows_ = [("데이터센터 12곳", DC[7], True), ("해솔시 전 가구 84만", HOUSE26, False)]
for k, (lb, val, solid) in enumerate(rows_):
    y = 5.88 + k * 0.42
    text(s, ML, y + 0.03, 2.1, 0.22, P(lb, S("semi", 8.5, INK)), wrap=False, check=False)
    if solid:
        box(s, BL, y, val * BS, 0.28, fill=INK)
    else:
        screen(s, BL, y, val * BS, 0.28, 0.5, INK, pitch=0.06, name="screen-50")
        box(s, BL, y, val * BS, 0.28, line=INK, lw=0.5)
    text(s, BL + val * BS + 0.12, y - 0.02, 1.4, 0.32, P([(N(val), S(PF(900), 16, INK)), (" MW", S("semi", 8, INK))]), wrap=False, check=False)
source(s, "SOURCE — 해솔시 에너지계획과 계약전력 대장, 가정용 피크는 시간대별 계량자료(2026년 1월 피크일). 가구 수는 2026년 10월 주민등록 기준. 가상 자료.")

# ════════════════════════════════════════════════════════════════════
# 07 라인 차트 — 공급 vs 수요
# ════════════════════════════════════════════════════════════════════
s = body("예비율 28%→7%, 2028년엔 수요가 공급을 넘는다", "A7  ·  PART 1 — 수요",
         deck="공급 가능 용량은 7년간 450MW 늘었고 피크 수요는 980MW 늘었다. 시 내부 전망대로면 2028년 130MW가 모자란다.",
         src="SOURCE — 해솔시 에너지계획과 ‘중기 전력 수급 전망(2026.9)’ 내부 자료, 본지 분석. 2027E 이후 점선은 전망. 가상 자료.",
         notes="[NP 기사면 — 라인 + 사이드 표] 네이티브 꺾은선 2계열: 피크 수요(빨강 2pt), 공급 가능 용량(잉크 1.25pt). 2027E부터 점선. "
               "범례 대신 선 끝 직접 라벨, 역전 시점은 빨강 세로선 1개. 우측 예비율 표는 텍스트·룰로 만든 신문식 표다.")
text(s, ML, 2.1, span(8), 0.2, P([("CHART 2  —  ", T_KICK), ("피크 수요와 공급 가능 용량, 2019–2030E", T_META), ("   단위 MW", T_METAG)]), wrap=False, check=False)
line(s, ML, 2.34, ML + span(8) + 0.4, 2.34, INK, 0.5)
CX, CY, CWd, CH = ML, 2.45, span(8) + 0.4, 4.42
PL = (0.0, 0.06, 0.86, 0.84)
VMAX = 5600
cd = CategoryChartData()
cd.categories = YEARS
cd.add_series("공급 가능 용량", SUPPLY, number_format="#,##0")
cd.add_series("피크 수요", DEMAND, number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, INK2, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK2, 9, line=INK, lw=0.75, face="semi")
for si, (col, wdt, ms) in enumerate(((INK, 1.25, 4), (RED, 2.25, 5))):
    ser = ch.plots[0].series[si]
    ser.smooth = False
    ser.format.line.color.rgb = rgb(col)
    ser.format.line.width = Pt(wdt)
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = ms
    fill_of(ser.marker.format, col, line=col, lw=0.75)
    for i in range(8, 12):
        pf = ser.points[i].format
        pf.line.color.rgb = rgb(col)
        pf.line.width = Pt(wdt)
        pf.line.dash_style = MSO_LINE_DASH_STYLE.DASH
chart_fonts(ch, ea="Pretendard", latin="Pretendard SemiBold")
X0, Y0, PWw, PHh = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
xp = lambda i: X0 + PWw * (i + 0.5) / 12
yp = lambda val: Y0 + PHh * (1 - val / VMAX)
text(s, xp(11) + 0.12, yp(DEMAND[11]) - 0.5, 1.3, 0.5, PP([("피크 수요\n", S("semi", 8, RED)), (N(DEMAND[11]), S(PF(900), 14, RED))], S("semi", 8, RED), 1.15))
text(s, xp(11) + 0.12, yp(SUPPLY[11]) + 0.06, 1.3, 0.5, PP([("공급 가능 용량\n", S("semi", 8, INK)), (N(SUPPLY[11]), S(PF(900), 14, INK))], S("semi", 8, INK), 1.15))
line(s, xp(9), Y0 + 0.05, xp(9), yp(0), RED, 0.75)
text(s, xp(9) - 2.9, Y0 + 0.02, 2.8, 0.4, PP([("2028E 역전\n", S("semi", 8, RED, spc=0.8)), ("수요 4,330 > 공급 4,200", S(SER(500), 9, INK))], S("semi", 8, RED), 1.3, a="r"))
for i, lab in ((0, f"여유 {SUPPLY[0]-DEMAND[0]}"), (7, f"여유 {SUPPLY[7]-DEMAND[7]}")):
    xx = xp(i) + 0.14
    line(s, xx, yp(SUPPLY[i]) + 0.04, xx, yp(DEMAND[i]) - 0.04, INK, 0.5, head="triangle", tail="triangle")
    text(s, xx + 0.06, (yp(SUPPLY[i]) + yp(DEMAND[i])) / 2 - 0.09, 1.0, 0.18, P(lab, S("semi", 7.5, INK)), wrap=False, check=False)
text(s, xp(2) - 0.4, yp(DEMAND[2]) + 0.1, 1.2, 0.18, P(N(DEMAND[0]) + " (2019)", S("reg", 7.5, INK2)), wrap=False, check=False)
# 예비율 표
x, w = cx(9), span(3)
line(s, x, 2.1, x + w, 2.1, INK, 2)
kick(s, x, 2.2, "피크 예비율")
text(s, x, 2.42, w, 0.36, PP("(공급 가능 용량 − 피크 수요) ÷ 피크 수요", S("reg", 8, BODY), 1.35))
text(s, x, 2.86, 1.0, 0.18, P("연도", T_METAG), wrap=False, check=False)
text(s, x + w - 1.3, 2.86, 1.3, 0.18, P("예비율", T_METAG, a="r"), wrap=False, check=False)
line(s, x, 3.08, x + w, 3.08, INK, 0.75)
for k, i in enumerate((0, 3, 5, 7, 8, 9)):
    y = 3.08 + k * 0.56
    hot = i == 9
    text(s, x, y + 0.17, 1.2, 0.22, P(YEARS[i], S("semi", 9, RED if hot else INK)), wrap=False, check=False)
    val = f"{RES[i]:.1f}".replace("-", "−")
    text(s, x + w - 1.8, y + 0.04, 1.8, 0.5, P([(val, S(PF(900), 24, RED if hot else INK, spc=-0.5)), ("%", S(PF(900), 12, RED if hot else INK))], a="r"),
         wrap=False, check=False)
    line(s, x, y + 0.56, x + w, y + 0.56, TINT, 0.5)

# ════════════════════════════════════════════════════════════════════
# 08 구(區) 타일 지도 — 망점 단계도
# ════════════════════════════════════════════════════════════════════
s = body("1,240MW 중 570MW가 서부산업단지 한 곳에 몰렸다", "A8  ·  PART 1 — 수요",
         deck="16개 동·구를 같은 크기 타일로 그렸다. 망점이 짙을수록 데이터센터 계약 전력이 크다.",
         src="SOURCE — 해솔시 계약전력 대장(2026.11), 서부 변전소 여유 용량은 시 에너지계획과 답변. 타일 배치는 실제 지리를 단순화했다. 가상 자료.",
         notes="[NP 기사면 — 타일 지도] 행정구역을 같은 크기 정사각 타일로 단순화한 신문 데이터 지도. 값 구간마다 망점 농도(0·13·26·40·62%)를 고정해 쓴다. "
               "구역 이름·값은 텍스트, 망점은 screen() 도형. 강조 구역 1곳만 빨강 1.5pt 테두리.")
TILES = {(1, 0): "북항구", (2, 0): "해맞이동", (3, 0): "강변동", (0, 1): "서부산단", (1, 1): "송림동", (2, 1): "중앙동", (3, 1): "구시가",
         (4, 1): "백운동", (0, 2): "솔내동", (1, 2): "갈매동", (2, 2): "신도심", (3, 2): "동림동", (4, 2): "청림동", (1, 3): "은하동",
         (2, 3): "남항동", (3, 3): "새말동"}
MWD = {}
for c in CENTERS:
    MWD[c[2]] = MWD.get(c[2], 0) + c[4]
NDC = {}
for c in CENTERS:
    NDC[c[2]] = NDC.get(c[2], 0) + 1
assert sum(MWD.values()) == 1240 and MWD["서부산단"] == 570


def tone_of(mw):
    return 0 if mw == 0 else 0.13 if mw < 100 else 0.26 if mw < 200 else 0.40 if mw < 300 else 0.62


TX0, TY0, TS, TG = ML, 2.15, 1.0, 0.06
for (c_, r_), nm in TILES.items():
    x = TX0 + c_ * (TS + TG)
    y = TY0 + r_ * (TS + TG)
    mw = MWD.get(nm, 0)
    t_ = tone_of(mw)
    if t_:
        screen(s, x + 0.04, y + 0.5, TS - 0.08, TS - 0.54, t_, INK, pitch=0.062)
    hot = nm == "서부산단"
    box(s, x, y, TS, TS, line=RED if hot else INK, lw=1.5 if hot else 0.5)
    text(s, x + 0.08, y + 0.06, TS - 0.12, 0.2, P(nm, S(SER(600), 9, INK)), wrap=False, check=False)
    text(s, x + 0.08, y + 0.24, TS - 0.12, 0.3, P(N(mw) if mw else "—", S(PF(900), 14, RED if hot else (INK if mw else TINT))), wrap=False, check=False)
# 범례
ly = TY0 + 4 * (TS + TG) + 0.05
legend = [(0, "0"), (0.13, "1–99"), (0.26, "100–199"), (0.40, "200–299"), (0.62, "500+")]
text(s, TX0, ly + 0.03, 0.9, 0.2, P("MW", T_METAG), wrap=False, check=False)
for k, (t_, lb) in enumerate(legend):
    xx = TX0 + 0.55 + k * 1.02
    if t_:
        screen(s, xx, ly, 0.3, 0.24, t_, INK, pitch=0.06)
    box(s, xx, ly, 0.3, 0.24, line=INK, lw=0.5)
    text(s, xx + 0.36, ly + 0.03, 0.66, 0.2, P(lb, S("reg", 7.5, INK)), wrap=False, check=False)
# 우측 순위
x, w = cx(6) + 0.2, CR - cx(6) - 0.2
line(s, x, 2.2, x + w, 2.2, INK, 2)
kick(s, x, 2.3, "동·구별 데이터센터 계약 전력")
ranked = sorted([(k_, v_) for k_, v_ in MWD.items()], key=lambda z: -z[1])
for k, (nm, mw) in enumerate(ranked):
    y = 2.6 + k * 0.42
    hot = nm == "서부산단"
    text(s, x, y + 0.08, 1.2, 0.22, P(nm, S(SER(600), 10, INK)), wrap=False, check=False)
    text(s, x + 1.2, y + 0.1, 0.5, 0.2, P(f"{NDC[nm]}곳", S("reg", 8, GRAY)), wrap=False, check=False)
    bl = mw / 570 * (w - 2.85)
    box(s, x + 1.75, y + 0.11, bl, 0.2, fill=RED if hot else INK)
    text(s, x + 1.75 + bl + 0.08, y + 0.04, 1.0, 0.3, P(N(mw), S(PF(900), 13, RED if hot else INK)), wrap=False, check=False)
    line(s, x, y + 0.42, x + w, y + 0.42, TINT, 0.5)
yq = 2.6 + 6 * 0.42 + 0.2
text(s, x, yq, w, 1.2, [PP([("46%", S(PF(900), 30, INK, spc=-0.5))], S(PF(900), 30, INK), 1.0),
                         PP("서부산업단지 4곳(570MW)은 모두 서부 변전소 한 곳에 물려 있다. 변전소 여유 용량은 11월 현재 40MW다.", S(SER(400), 10, BODY), 1.5, sb=4)])

# ════════════════════════════════════════════════════════════════════
# 09 섹션 2 — 허가
# ════════════════════════════════════════════════════════════════════
section("2", "허가", "19일 만의\n허가", "다른 11곳이 평균 52일 걸린 심의를 하늘채는 19일에 끝냈다. 문건과 등기부, 인사 기록을 맞춰 봤다.",
        [("A10", "르포 — 아파트 420m 앞 냉각탑"), ("A11", "입수 문건 — 신청 46일 전의 확약"), ("A12", "52일과 19일, 다섯 단계 비교"),
         ("A13", "메모에서 가동까지 21개월")],
        "bt", "[NP 섹션 1면] 섹션 1면 원형의 두 번째 변주. 망점 숫자의 농도 방향을 아래→위(bt)로 바꿔 파트마다 다른 인상을 준다. "
        "목록이 4개를 넘으면 행 높이 0.29in를 유지하고 데크를 2줄로 줄인다.")

# ════════════════════════════════════════════════════════════════════
# 10 르포 사진면 — 풀블리드 망점
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[NP 전면 — 르포 사진면] 지면 전체를 쓰는 망점 사진. 하늘·증기는 망점, 건물·송전탑·땅은 잉크 실루엣, 불 켜진 창은 종이색 사각형이다. "
            "실제 사진으로 바꿀 때는 흑백 변환한 사진을 전체 크기로 넣고 맨 뒤로 보낸 뒤, 좌하단 캡션 패널과 A·B·C 지시선만 남긴다.")
Wp, Hp = 900, 506
u, v = grid(Wp, Hp)
hz = 0.72
t = 0.74 - 0.40 * np.clip(v / hz, 0, 1) ** 1.1
glow = 0.22 * np.exp(-(((u - 0.22) / 0.25) ** 2 + ((v - 0.66) / 0.14) ** 2))
t = t - glow
pl = plumes(u, v, Wp, Hp, [(0.12, 0.49, 40, 0.30, 2.4, 0.50), (0.19, 0.50, 36, 0.25, 2.1, 0.47), (0.26, 0.52, 32, 0.19, 1.8, 0.43)], seed=5)
t = t * (1 - pl * 0.96) + 0.12 * pl * (1 - pl) * np.clip(v * 1.4, 0, 1)
t[v > hz] = 0
dots(s, 0, 0, ht_points(W_, H_, np.clip(t, 0, 1), 0.095), INK, name="halftone-reportage")
hy = hz * H_
poly(s, [(-0.05, H_ + 0.05), (-0.05, 4.62), (1.1, 4.62), (1.1, 4.45), (2.9, 4.45), (2.9, 4.6), (4.2, 4.6), (4.2, 4.72), (5.9, 4.72), (5.9, hy),
         (13.4, hy), (13.4, H_ + 0.05)], fill=INK, name="silhouette-ground")
for sx_ in (0.12, 0.19, 0.26):
    X = sx_ * W_
    poly(s, [(X - 0.15, 4.5), (X - 0.1, 0.49 * H_), (X + 0.1, 0.49 * H_), (X + 0.15, 4.5)], fill=INK)
arms = tower(s, 7.15, 1.75, hy, 1.15, INK, 2.0)
for p in arms[::2]:
    wire(s, p, (5.6, 4.75), 0.3, INK, 0.75)
for p in arms[1::2]:
    wire(s, p, (13.5, 2.95), 0.32, INK, 0.75)
AP = (8.95, 2.2, 12.85)
poly(s, [(AP[0], hy), (AP[0], AP[1]), (AP[2], AP[1]), (AP[2], hy)], fill=INK, name="silhouette-apartment")
poly(s, [(12.6, hy), (12.6, 3.25), (13.4, 3.25), (13.4, hy)], fill=INK)
lit = {(0, 2), (1, 5), (2, 1), (2, 6), (3, 3), (4, 0), (5, 4), (5, 7), (6, 2), (7, 5), (8, 1), (8, 6), (9, 3)}
for r_ in range(10):
    for c_ in range(8):
        if (r_, c_) in lit:
            box(s, AP[0] + 0.28 + c_ * 0.45, AP[1] + 0.25 + r_ * 0.3, 0.16, 0.1, fill=PAPER)
line(s, 6.2, 6.42, W_, 6.42, TINT, 0.5)
for k in range(9):
    box(s, 6.75 + k * 0.78, 6.3, 0.06, 0.06, fill=PAPER, shape="oval")
box(s, 0.45, 5.0, 5.95, 2.08, fill=PAPER, name="caption-panel")
text(s, 0.68, 5.14, 5.4, 0.2, P("A10  ·  르포 — 새벽 3시, 서부산업단지", T_KICK), wrap=False, check=False)
text(s, 0.68, 5.38, 5.6, 0.86, PP("아파트 420m 앞에서\n냉각탑은 밤새 돌았다", S(SER(900), 24, INK, spc=-0.8), 1.12))
text(s, 0.68, 6.28, 5.5, 0.62, PP("11월 26일 오전 3시, 솔내마을 아파트 18층 복도에서 본 서해 1캠퍼스. 본지가 잰 냉각탑 소음은 52dB로 야간 기준(50dB)을 넘었다.",
                                  S(SER(400), 9, BODY), 1.45))
text(s, 0.68, 6.86, 5.5, 0.18, P("사진 오태경 기자  ·  망점 처리 그래픽 정하람", S("semi", 7, GRAY, spc=0.6)), wrap=False, check=False)
callouts = [("A", "서해 1캠퍼스 냉각탑  ·  180MW", 1.42, 3.3, 0.55, 2.1), ("B", "154kV 송전선로  ·  2025년 증설", 7.15, 1.78, 7.55, 0.6),
            ("C", "솔내마을 아파트 1,280가구  ·  최단 420m", 10.9, 2.2, 9.6, 1.25)]
for lt, lb, mx, my, tx, ty in callouts:
    wl = text_fit_w([P(lb, S("semi", 8, INK))]) + 0.55
    box(s, tx, ty, wl, 0.3, fill=PAPER)
    text(s, tx + 0.08, ty + 0.02, 0.3, 0.26, P(lt, S(PF(900), 13, RED)), wrap=False, check=False)
    text(s, tx + 0.36, ty + 0.06, wl - 0.4, 0.2, P(lb, S("semi", 8, INK)), wrap=False, check=False)
    line(s, mx, my, mx, ty + 0.3 if my > ty else ty, PAPER, 2.5)
    line(s, mx, my, mx, ty + 0.3 if my > ty else ty, INK, 0.75)
    box(s, mx - 0.06, my - 0.06, 0.12, 0.12, fill=INK, line=PAPER, lw=1.0)

# ════════════════════════════════════════════════════════════════════
# 11 입수 문건 — 사본 + 가림 처리 + 주석
# ════════════════════════════════════════════════════════════════════
s = body("‘전력 공급 확약’은 허가 신청 46일 전에 쓰였다", "A11  ·  PART 2 — 허가  ·  입수 문건",
         deck="본지가 입수한 해솔시 에너지계획과 문건 B. 수신처에 민간 주주의 대표가 들어 있다.",
         src="SOURCE — 해솔시 에너지계획과 ‘하늘채 데이터센터 전력 공급 사전 확약(안)’(2025.12.18), 본지 입수. 개인정보는 검게 가렸다. 가상 문건.",
         notes="[NP 기사면 — 입수 문건] 문건 사본(밝은 종이 단계 + 0.5pt 테두리) 위에 가림 막대(잉크)와 빨강 밑줄·주석 문자(A·B·C)를 얹는다. "
               "우측 주석은 같은 문자로 짝을 맞춘다. 실제 문건 이미지를 쓸 때는 사본 영역에 넣고 가림·밑줄 도형만 다시 맞춘다.")
DX, DY, DW, DH = ML + 0.35, 2.15, 6.35, 4.72
box(s, DX, DY, DW, DH, fill=SHEET, line=INK, lw=0.5, name="document-sheet")
ix = DX + 0.45
text(s, ix, DY + 0.3, 3, 0.2, P("해솔시 에너지계획과", S(SER(600), 9, INK)), wrap=False, check=False)
text(s, DX + DW - 2.5, DY + 0.3, 2.05, 0.2, P("대외비", S(SER(700), 9, INK), a="r"), wrap=False, check=False)
text(s, DX, DY + 0.68, DW, 0.32, P("하늘채 데이터센터 전력 공급 사전 확약(안)", S(SER(800), 14, INK, spc=-0.3), a="c"), wrap=False, check=False)
line(s, ix, DY + 1.12, DX + DW - 0.45, DY + 1.12, INK, 0.75)
meta = [("문서번호", "에너지계획-2025-1218"), ("시행일자", "2025. 12. 18."), ("수    신", "하늘채데이터(유),                   , 모아인프라 대표"),
        ("제    목", "서부 변전권역 전력 공급 사전 확약")]
for k, (a_, b_) in enumerate(meta):
    y = DY + 1.22 + k * 0.3
    text(s, ix, y, 0.9, 0.22, P(a_, S(SER(600), 9, INK)), wrap=False, check=False)
    text(s, ix + 0.95, y, 4.6, 0.22, P(b_, S(SER(400), 9, INK)), wrap=False, check=False)
line(s, ix, DY + 2.45, DX + DW - 0.45, DY + 2.45, INK, 0.5)
paras_ = ["1. 귀 사가 추진하는 서부산업단지 데이터센터(계약 전력 110MW) 사업과 관련하여,",
          "2. 서부 변전권역 공급 가능 용량 중 110MW를 귀 사에 우선 배정하며,",
          "3. 허가 신청 시 전력 공급 검토는 본 확약으로 갈음함을 알려 드립니다.",
          "4. 담당:                 (내선            )"]
for k, ptxt in enumerate(paras_):
    text(s, ix, DY + 2.6 + k * 0.36, DW - 0.9, 0.24, P(ptxt, S(SER(400), 9.5, INK)), wrap=False, check=False)
# 가림 막대
box(s, ix + 2.48, DY + 1.82, 1.15, 0.17, fill=INK)
box(s, ix + 0.6, DY + 2.6 + 3 * 0.36 + 0.03, 1.0, 0.17, fill=INK)
box(s, ix + 2.25, DY + 2.6 + 3 * 0.36 + 0.03, 0.7, 0.17, fill=INK)
box(s, DX + DW - 2.05, DY + 3.95, 1.55, 0.55, line=INK, lw=0.5, paras=[P("에너지계획과장", S(SER(500), 8, INK), a="c"), P("(전결)", S(SER(400), 7.5, INK2), a="c")],
    inset=0.04, inset_tb=0.04)
box(s, DX + DW - 1.92, DY + 4.02, 1.3, 0.13, fill=INK)
# 빨강 표시
line(s, ix + 0.95, DY + 1.22 + 0.3 + 0.21, ix + 1.95, DY + 1.22 + 0.3 + 0.21, RED, 1.5)
line(s, ix + 2.38, DY + 2.6 + 0.36 + 0.21, ix + 4.85, DY + 2.6 + 0.36 + 0.21, RED, 1.5)
box(s, ix + 3.66, DY + 1.8, 1.2, 0.22, line=RED, lw=1.25)
for lt, yy in (("A", DY + 1.47), ("B", DY + 2.9), ("C", DY + 1.77)):
    xx = DX - 0.36 if lt != "C" else DX + DW + 0.1
    text(s, xx, yy, 0.3, 0.32, P(lt, S(PF(900), 17, RED), a="c"), wrap=False, check=False)
# 우측 주석
x, w = cx(7) + 0.2, CR - cx(7) - 0.2
line(s, x, 2.15, x + w, 2.15, INK, 2)
ann = [("A", "작성일 2025년 12월 18일", "하늘채데이터(유)의 허가 신청일(2026년 2월 2일)보다 46일 앞선다. 확약이 먼저 나오고 신청이 뒤따랐다."),
       ("B", "‘110MW 우선 배정’", "같은 시기 서부 변전권역에 접수된 다른 신청 3건은 모두 ‘검토 중’ 회신을 받았다."),
       ("C", "수신처의 ‘모아인프라 대표’", "SPC 지분 30%를 가진 2대 주주다. 대표 A씨는 2025년 5월까지 시 투자유치국장이었다.")]
y = 2.3
for k, (lt, hd, tx) in enumerate(ann):
    text(s, x, y - 0.06, 0.5, 0.5, P(lt, S(PF(900), 28, RED)), wrap=False, check=False)
    text(s, x + 0.55, y + 0.02, w - 0.55, 0.28, P(hd, S(SER(700), 12, INK)), check=True)
    yb = tfit(s, x + 0.55, y + 0.36, w - 0.55, PP(tx, S(SER(400), 10, BODY), 1.5))
    y = yb + 0.18
    if k < 2:
        line(s, x, y, x + w, y, TINT, 0.5)
        y += 0.16
text(s, x, 6.45, w, 0.4, PP("해솔시는 11월 20일 서면 답변에서 “사전 협의는 대규모 전력 수요 사업의 통상 절차”라고 밝혔다.", S("reg", 8, INK2), 1.4))

# ════════════════════════════════════════════════════════════════════
# 12 프로세스 — 허가 5단계, 11곳 평균 vs 하늘채
# ════════════════════════════════════════════════════════════════════
s = body("11곳은 52일, 하늘채는 19일 — 전력 검토는 3일", "A12  ·  PART 2 — 허가",
         deck="허가는 다섯 단계를 거친다. 하늘채는 모든 단계가 짧았고, 가장 오래 걸리던 전력 공급 검토가 21일에서 3일로 줄었다.",
         src=f"SOURCE — 해솔시 인허가 처리 대장(2014–2026), 본지 분석. 11곳 평균은 하늘채를 뺀 데이터센터 11곳의 단계별 처리 일수 평균({AVG11:.1f}일 → 52일). 가상 자료.",
         notes="[NP 기사면 — 프로세스 비교] 상단 5단계 노드(0.5pt 각진 사각, STEP 킥커), 노드 아래 단계별 일수 막대 2줄, 하단 누적 막대(52일 vs 19일). "
               "쟁점 단계 1개만 빨강. 막대 길이는 일수 × 축척(상단 0.058in/일, 하단 0.233in/일)이므로 값을 바꾸면 길이도 같이 바꾼다.")
NW, NG, NY, NH = 2.1, (CW - 5 * 2.1) / 4, 2.25, 1.05
k_ = 0.058
for i, (nm, own, d11, dh) in enumerate(STEPS):
    x = ML + i * (NW + NG)
    hot = i == 1
    box(s, x, NY, NW, NH, line=RED if hot else INK, lw=1.0 if hot else 0.5)
    text(s, x + 0.12, NY + 0.1, NW - 0.2, 0.18, P(f"STEP 0{i+1}" + ("  —  쟁점" if hot else ""), S("semi", 7.5, RED if hot else INK, spc=1.2)), wrap=False, check=False)
    text(s, x + 0.12, NY + 0.34, NW - 0.2, 0.32, P(nm, S(SER(800), 14, INK, spc=-0.3)), wrap=False, check=False)
    text(s, x + 0.12, NY + 0.7, NW - 0.2, 0.2, P(own, S("reg", 8, GRAY)), wrap=False, check=False)
    if i < 4:
        line(s, x + NW + 0.04, NY + NH / 2, x + NW + NG - 0.04, NY + NH / 2, INK, 0.75, tail="triangle")
    for r_, (lb, dv, col) in enumerate((("11곳 평균", d11, GRAY), ("하늘채", dh, RED if hot else INK))):
        y = NY + NH + 0.3 + r_ * 0.36
        text(s, x, y, 0.75, 0.2, P(lb, S("semi", 7.5, INK2 if r_ == 0 else INK)), wrap=False, check=False)
        box(s, x + 0.72, y + 0.03, dv * k_, 0.15, fill=col)
        text(s, x + 0.72 + dv * k_ + 0.06, y - 0.03, 0.6, 0.26, P([(str(dv), S(PF(900), 13, RED if (hot and r_) else INK)), ("일", S("semi", 7, INK))]),
             wrap=False, check=False)
# 누적 막대
CY0 = 4.62
line(s, ML, CY0 - 0.12, CR, CY0 - 0.12, INK, 0.5)
kick(s, ML, CY0, "누적 처리 일수 — 신청부터 허가까지", color=INK)
KK = CW / 52
for r_, (lb, idx, col) in enumerate((("11곳 평균", 2, GRAY), ("하늘채", 3, INK))):
    y = CY0 + 0.42 + r_ * 0.72
    xx = ML
    text(s, ML, y - 0.22, 2, 0.2, P(lb, S("semi", 8, INK)), wrap=False, check=False)
    for i, st_ in enumerate(STEPS):
        d = st_[idx]
        segc = RED if (r_ == 1 and i == 1) else col
        box(s, xx, y, d * KK, 0.3, fill=segc)
        if d * KK > 0.35:
            text(s, xx + 0.05, y + 0.06, 0.4, 0.18, P(f"0{i+1}", S("semi", 7, PAPER, spc=0.6)), wrap=False, check=False)
        xx += d * KK
        if i < 4:
            line(s, xx, y, xx, y + 0.3, PAPER, 1.0)
    tot = sum(st_[idx] for st_ in STEPS)
    if r_ == 0:
        text(s, CR - 1.3, y - 0.42, 1.3, 0.42, P([(str(tot), S(PF(900), 24, INK)), ("일", S("semi", 9, INK))], a="r"), wrap=False, check=False)
    else:
        text(s, xx + 0.15, y - 0.08, 1.4, 0.46, P([(str(tot), S(PF(900), 26, RED)), ("일", S("semi", 9, RED))]), wrap=False, check=False)
        text(s, xx + 1.25, y + 0.02, 3.6, 0.3, P("11곳 평균의 37% — 33일 빨랐다", S(SER(500), 10, INK)), wrap=False, check=False)
for dd in range(0, 53, 10):
    xx = ML + dd * KK
    line(s, xx, 6.62, xx, 6.68, INK, 0.5)
    text(s, xx - 0.3, 6.7, 0.6, 0.16, P(f"{dd}일", S("reg", 7, GRAY), a="c"), wrap=False, check=False)
line(s, ML, 6.62, CR, 6.62, INK, 0.5)

# ════════════════════════════════════════════════════════════════════
# 13 타임라인 — 3개 레인(시청 / SPC·민간 / 본지 취재)
# ════════════════════════════════════════════════════════════════════
s = body("메모 한 장에서 가동까지 21개월", "A13  ·  PART 2 — 허가  ·  연표",
         deck="문건 A(2024.11)부터 가동(2026.8)까지를 시청·민간·본지 취재의 세 줄로 나눠 재구성했다. 빨강 선은 오늘 보도 시점이다.",
         src="SOURCE — 해솔시 결재 문서·이사회 의사록(정보공개청구), 법인 등기부, 본지 취재 기록. 날짜는 문서 시행일 기준. 가상 자료.",
         notes="[NP 기사면 — 레인 타임라인] 상단 2pt 축(월 눈금), 레인 3줄, 사건은 각진 작은 사각 + 날짜(대문자 메타) + 세리프 설명. "
               "x = 2.25in + (경과 개월) × 0.403in. 현재 시점은 빨강 세로선 1개. 구간 브래킷(46일·19일·21개월)은 사건 위치와 함께 옮긴다.")
AX0, AX1 = 2.25, CR
MW_ = (AX1 - AX0) / 26
mx = lambda yr, mo, dy=1: AX0 + ((yr - 2024) * 12 + mo - 11 + (dy - 1) / 30) * MW_
AY = 2.42
line(s, AX0, AY, AX1, AY, INK, 2)
for m in range(27):
    xx = AX0 + m * MW_
    mo = (10 + m) % 12 + 1
    line(s, xx, AY, xx, AY + (0.1 if mo == 1 else 0.05), INK, 0.75 if mo == 1 else 0.5)
    if mo in (1, 4, 7, 10) and m < 26:
        text(s, xx + 0.03, AY + 0.07, 0.4, 0.16, P(f"{mo}월", S("reg", 6.5, GRAY)), wrap=False, check=False)
for yr, mo in ((2024, 11), (2025, 1), (2026, 1)):
    text(s, mx(yr, mo), AY - 0.24, 0.8, 0.2, P(str(yr), S("bold", 8, INK, spc=0.6)), wrap=False, check=False)
LANES = [("시청", "해솔시·도시공사"), ("민간", "SPC·주주"), ("본지", "탐사보도팀")]
LY0, LH = 2.78, 1.3
for k, (a_, b_) in enumerate(LANES):
    y = LY0 + k * LH
    line(s, ML, y, CR, y, INK if k == 0 else TINT, 0.75 if k == 0 else 0.5)
    text(s, ML, y + 0.12, 1.5, 0.3, P(a_, S(SER(800), 14, INK)), wrap=False, check=False)
    text(s, ML, y + 0.44, 1.5, 0.2, P(b_, S("reg", 7.5, GRAY)), wrap=False, check=False)
    line(s, AX0, y + LH / 2, AX1, y + LH / 2, TINT, 0.5)
line(s, ML, LY0 + 3 * LH, CR, LY0 + 3 * LH, INK, 0.75)
EV = [(0, (2024, 11, 7), "2024.11.7", "문건 A — 투자유치국\n‘SPC 방식 검토’ 메모", "up"),
      (0, (2025, 3, 26), "2025.3.26", "도시공사 이사회\nSPC 출자 51% 의결", "up"),
      (0, (2025, 12, 18), "2025.12.18", "문건 B\n전력 공급 사전 확약", "up"),
      (0, (2026, 2, 21), "2026.2.21", "허가", "dn"),
      (0, (2026, 11, 20), "2026.11.20", "시 서면 답변", "up"),
      (1, (2025, 6, 16), "2025.6.16", "A씨, 시 퇴직 한 달 뒤\n모아인프라 대표 취임", "up"),
      (1, (2025, 9, 8), "2025.9.8", "하늘채데이터(유)\n법인 설립", "dn"),
      (1, (2026, 2, 2), "2026.2.2", "허가 신청", "up"),
      (1, (2026, 8, 3), "2026.8.3", "가동 — 110MW", "up"),
      (2, (2025, 6, 1), "2025.6", "첫 제보", "up"),
      (2, (2025, 8, 1), "2025.8", "정보공개청구\n시작(총 37건)", "dn"),
      (2, (2026, 9, 1), "2026.9", "문건 B 입수", "up")]
for lane, (yr, mo, dy), dt, lb, pos in EV:
    xx = mx(yr, mo, dy)
    yc = LY0 + lane * LH + LH / 2
    box(s, xx - 0.05, yc - 0.05, 0.1, 0.1, fill=INK)
    if pos == "up":
        text(s, xx - 0.03, yc - 0.56, 2.0, 0.16, P(dt, S("semi", 7, INK, spc=0.6)), wrap=False, check=False)
        text(s, xx - 0.03, yc - 0.4, 2.0, 0.34, PP(lb, S(SER(500), 8.5, INK), 1.25), check=False)
    else:
        text(s, xx - 0.03, yc + 0.1, 2.0, 0.16, P(dt, S("semi", 7, INK, spc=0.6)), wrap=False, check=False)
        text(s, xx - 0.03, yc + 0.26, 2.0, 0.34, PP(lb, S(SER(500), 8.5, INK), 1.25), check=False)


def brk(s, x1, x2, y, lab, col=INK):
    line(s, x1, y, x2, y, col, 0.75)
    line(s, x1, y - 0.06, x1, y + 0.06, col, 0.75)
    line(s, x2, y - 0.06, x2, y + 0.06, col, 0.75)
    wl = text_fit_w([P(lab, S("bold", 7.5, col))]) + 0.12
    box(s, (x1 + x2) / 2 - wl / 2, y - 0.1, wl, 0.2, fill=PAPER, paras=P(lab, S("bold", 7.5, col), a="c"), inset=0.02, inset_tb=0, check=False)


yb_ = LY0 + LH + 0.18
brk(s, mx(2025, 12, 18), mx(2026, 2, 2), yb_, "46일")
brk(s, mx(2026, 2, 2), mx(2026, 2, 21), yb_ + 0.27, "19일")
brk(s, mx(2024, 11, 7), mx(2026, 8, 3), LY0 + 3 * LH + 0.2, "문건 A → 가동  21개월")
xn = mx(2026, 12, 1)
line(s, xn, AY - 0.05, xn, LY0 + 3 * LH, RED, 1.25)
text(s, xn - 1.6, AY - 0.27, 1.55, 0.2, P("NOW — 12.1 보도", S("bold", 7.5, RED, spc=0.8), a="r"), wrap=False, check=False)
box(s, xn - 0.06, LY0 + 2 * LH + LH / 2 - 0.06, 0.12, 0.12, fill=RED)

# ════════════════════════════════════════════════════════════════════
# 14 지분 구조도 — 계층·관계
# ════════════════════════════════════════════════════════════════════
s = body("시 출자 공사 51%, 2대 주주 대표는 전직 국장", "A14  ·  PART 2 — 허가  ·  지분 구조",
         deck="하늘채 데이터센터를 소유한 SPC의 자본금 200억 원은 세 주주가 나눠 냈다. 시공은 2대 주주의 계열사가 맡았다.",
         src="SOURCE — 하늘채데이터(유) 법인 등기부·정관, 해솔도시공사 이사회 의사록, 해솔시 인사 기록. 지분은 2026년 11월 등기 기준. 가상 자료.",
         notes="[NP 기사면 — 지분 구조도] 0.5pt 각진 노드 + 0.75pt 직교 커넥터(실선 = 지분·계약, 점선 = 계열·인적 연결). "
               "강조는 인적 연결선 1개(빨강 점선)와 그 라벨뿐. SPC 노드 안 띠 막대는 지분 비율(51·30·19)과 길이가 맞아야 한다.")


def node(s, x, y, w, h, kick_, title, sub=None, hot=False, lw=0.5):
    box(s, x, y, w, h, line=RED if hot else INK, lw=lw)
    text(s, x + 0.12, y + 0.09, w - 0.2, 0.18, P(kick_, S("semi", 7, RED if hot else GRAY, spc=1.0)), wrap=False, check=False)
    text(s, x + 0.12, y + 0.28, w - 0.2, 0.32, P(title, S(SER(800), 13, INK, spc=-0.3)), wrap=False, check=False)
    if sub:
        text(s, x + 0.12, y + 0.6, w - 0.2, 0.2, P(sub, S("reg", 8, BODY)), wrap=False, check=False)


def elab(s, x, y, txt, col=INK, a="l", w=1.6):
    text(s, x if a == "l" else x - w, y, w, 0.2, P(txt, S("semi", 7.5, col, spc=0.4), a=a), wrap=False, check=False)


NH_ = 0.84
R2 = 3.4
n_city = (ML, 2.2, 2.7)
n_corp = (ML, R2, 2.7)
n_moa = (4.55, R2, 3.0)
n_cw = (9.9, R2, 2.83)
n_spc = (4.3, 4.62, 3.5)
n_dc = (4.3, 5.98, 3.5)
n_con = (9.9, 5.98, 2.83)
node(s, *n_city[:2], n_city[2], NH_, "지방자치단체", "해솔시", "투자유치국 · 에너지계획과")
node(s, *n_corp[:2], n_corp[2], NH_, "시 출자 공기업", "해솔도시공사", "시 지분 100%")
node(s, *n_moa[:2], n_moa[2], NH_, "민간 · 2대 주주", "모아인프라", "대표 A씨 — 전 시 투자유치국장")
node(s, *n_cw[:2], n_cw[2], NH_, "민간 · 재무적 투자자", "청운PE", "사모펀드")
box(s, n_spc[0], n_spc[1], n_spc[2], 1.0, line=INK, lw=1.0)
text(s, n_spc[0] + 0.12, n_spc[1] + 0.08, 3, 0.18, P("특수목적법인(SPC)", S("semi", 7, GRAY, spc=1.0)), wrap=False, check=False)
text(s, n_spc[0] + 0.12, n_spc[1] + 0.25, 3.3, 0.32, P("하늘채데이터(유)", S(SER(900), 14, INK, spc=-0.3)), wrap=False, check=False)
text(s, n_spc[0] + n_spc[2] - 1.6, n_spc[1] + 0.3, 1.48, 0.2, P("자본금 200억 원", S("semi", 8, INK), a="r"), wrap=False, check=False)
shares = [(51, INK, "51"), (30, INK2, "30"), (19, GRAY, "19")]
bx = n_spc[0] + 0.12
bwid = n_spc[2] - 0.24
for pct, col, lb in shares:
    box(s, bx, n_spc[1] + 0.66, bwid * pct / 100, 0.22, fill=col, paras=P(lb + "%", S("semi", 7.5, PAPER), a="l"), inset=0.05, inset_tb=0, check=False)
    bx += bwid * pct / 100
node(s, *n_dc[:2], n_dc[2], NH_, "자산 · 2026.8 가동", "하늘채 데이터센터", "계약 전력 110MW · 서부산업단지")
node(s, *n_con[:2], n_con[2], NH_, "시공사 · 모아인프라 계열", "모아건설", "공사비 1,870억 원")
# 커넥터
cxm = n_city[0] + n_city[2] / 2
line(s, cxm, 2.2 + NH_, cxm, R2, INK, 0.75, tail="triangle")
elab(s, cxm + 0.08, 3.12 - 0.05, "출자 100%")
cy_spc = n_spc[1] + 0.5
line(s, cxm, R2 + NH_, cxm, cy_spc, INK, 0.75)
line(s, cxm, cy_spc, n_spc[0], cy_spc, INK, 0.75, tail="triangle")
elab(s, cxm + 0.1, cy_spc - 0.25, "51%  ·  102억 원")
mxm = n_moa[0] + n_moa[2] / 2
line(s, mxm, R2 + NH_, mxm, n_spc[1], INK, 0.75, tail="triangle")
elab(s, mxm + 0.08, 4.36, "30%  ·  60억 원")
cwm = n_cw[0] + n_cw[2] / 2
line(s, cwm, R2 + NH_, cwm, cy_spc, INK, 0.75)
line(s, cwm, cy_spc, n_spc[0] + n_spc[2], cy_spc, INK, 0.75, tail="triangle")
elab(s, cwm - 0.1, cy_spc - 0.25, "19%  ·  38억 원", a="r")
sm = n_spc[0] + n_spc[2] / 2
line(s, sm, n_spc[1] + 1.0, sm, n_dc[1], INK, 0.75, tail="triangle")
elab(s, sm + 0.08, n_spc[1] + 1.1, "소유·운영")
yc_ = n_con[1] + NH_ / 2
line(s, n_spc[0] + n_spc[2], n_spc[1] + 0.82, 8.9, n_spc[1] + 0.82, INK, 0.75)
line(s, 8.9, n_spc[1] + 0.82, 8.9, yc_, INK, 0.75)
line(s, 8.9, yc_, n_con[0], yc_, INK, 0.75, tail="triangle")
elab(s, 8.98, yc_ - 0.24, "시공 계약")
line(s, n_moa[0] + n_moa[2], R2 + NH_ - 0.15, 9.3, R2 + NH_ - 0.15, INK, 0.75, dash="dash")
line(s, 9.3, R2 + NH_ - 0.15, 9.3, n_con[1] + 0.12, INK, 0.75, dash="dash")
line(s, 9.3, n_con[1] + 0.12, n_con[0], n_con[1] + 0.12, INK, 0.75, dash="dash", tail="triangle")
elab(s, 9.38, 4.85, "계열사")
# 인적 연결(빨강)
yr_ = 2.2 + NH_ / 2
line(s, n_city[0] + n_city[2], yr_, mxm, yr_, RED, 1.25, dash="dash")
line(s, mxm, yr_, mxm, R2, RED, 1.25, dash="dash", tail="triangle")
text(s, 3.55, 2.24, 5.0, 0.2, P("인적 연결  —  A씨", S("bold", 7.5, RED, spc=0.8)), wrap=False, check=False)
text(s, mxm + 0.12, 2.6, 4.2, 0.42, PP("2025.5 시 투자유치국장 퇴직 → 2025.6 모아인프라 대표 취임. 문건 A(2024.11)의 결재권자였다.", S(SER(500), 8.5, INK), 1.35))
# 읽는 법
x, w = cx(9) + 0.25, CR - cx(9) - 0.25
line(s, x, 2.2, x + w, 2.2, INK, 0.5)
text(s, x, 2.3, w, 0.9, [P("읽는 법", S("semi", 7.5, INK, spc=1.0), sa=3), PP("실선 = 지분·계약  ·  점선 = 계열·인적 연결\n빨강 = 이해충돌 쟁점", S("reg", 8, BODY), 1.4)])

# ════════════════════════════════════════════════════════════════════
# 15 인용 — 익명 제보자 + 망점 실루엣
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[NP 전면 — 인용] 한 문장 쇼피스. 여는 따옴표는 Playfair Display Black 220pt, 인용문은 Noto Serif KR Bold 36pt. "
            "우측은 망점 역광 배경 + 잉크 실루엣(익명 처리 사진의 대용). 반론 인용을 하단에 반드시 함께 둔다(균형).")
text(s, ML, 0.4, 5, 0.2, P("A15  ·  PART 2 — 허가  ·  인터뷰", T_KICK), wrap=False, check=False)
line(s, ML, 0.68, 7.55, 0.68, INK, 2)
text(s, ML - 0.12, 0.5, 2.6, 2.6, P("“", S(PF(900), 230, INK)), wrap=False, check=False)
text(s, ML, 2.45, 7.0, 1.85, PP("신청서가 들어오기 전에\n결론은 이미 나 있었습니다.", S(SER(700), 36, INK, spc=-1.2), 1.32))
line(s, ML, 4.55, ML + 0.6, 4.55, RED, 2)
text(s, ML, 4.68, 6.6, 0.3, P("해솔시 에너지계획과 전 직원 B씨", S(SER(700), 13, INK)), wrap=False, check=False)
text(s, ML, 5.0, 6.6, 0.4, PP("본인 요청으로 익명 처리. 2026년 10월 14일 본지 인터뷰. B씨는 문건 B 작성 당시 같은 과에 근무했다.", S("reg", 8.5, BODY), 1.45))
line(s, ML, 5.85, 7.55, 5.85, INK, 0.5)
text(s, ML, 5.98, 1.6, 0.2, P("해솔시 반론", S("semi", 7.5, INK, spc=1.0)), wrap=False, check=False)
text(s, ML + 1.4, 5.94, 5.6, 0.62, PP("“사전 협의는 대규모 전력 수요 사업의 통상 절차이며, 특정 사업자에 대한 특혜는 없었다.” — 11월 20일 서면 답변",
                                      S(SER(400), 10, BODY), 1.45))
QX, QW = 7.95, W_ - 7.95
PROF = [(1.06, 1.06), (0.0, 1.06), (0.03, 0.97), (0.14, 0.895), (0.30, 0.83), (0.43, 0.78), (0.48, 0.71), (0.48, 0.645),
        (0.43, 0.615), (0.375, 0.588), (0.338, 0.566), (0.326, 0.546), (0.332, 0.527), (0.323, 0.513), (0.331, 0.499),
        (0.322, 0.487), (0.33, 0.474), (0.312, 0.459), (0.284, 0.444), (0.29, 0.43), (0.31, 0.414), (0.33, 0.386),
        (0.335, 0.36), (0.324, 0.335), (0.33, 0.31), (0.345, 0.27), (0.37, 0.22), (0.42, 0.17), (0.50, 0.13), (0.60, 0.105),
        (0.72, 0.098), (0.84, 0.11), (0.95, 0.14), (1.06, 0.19)]
Wp, Hp = 538, 750
u, v = grid(Wp, Hp)
t = 0.08 + 0.5 * np.clip(np.sqrt(((u - 0.05) / 1.0) ** 2 + ((v - 0.25) / 1.1) ** 2), 0, 1) ** 1.3
for mu in (0.12, 0.66):
    t = np.where((np.abs(u - mu) < 0.025) & (v < 0.80), t + 0.32, t)
t = np.where((np.abs(v - 0.46) < 0.018) & (v < 0.80), t + 0.32, t)
sil = Image.new("L", (Wp, Hp), 0)
ImageDraw.Draw(sil).polygon([(x_ * Wp, y_ * Hp) for x_, y_ in PROF], fill=255)
silm = np.asarray(sil.filter(ImageFilter.GaussianBlur(7))).astype(float) / 255
t = np.maximum(t * (1 - silm), silm)
dots(s, QX, 0, ht_points(QW, H_, np.clip(t, 0, 1), 0.08), INK, name="halftone-backlight")
ccx_, ccy_ = 0.70, 0.62
core = [(QX + QW * (ccx_ + (x_ - ccx_) * 0.965), H_ * (ccy_ + (y_ - ccy_) * 0.965)) for x_, y_ in PROF]
poly(s, core, fill=INK, name="silhouette-person")
text(s, 9.6, 7.12, W_ - 9.85, 0.2, P("사진 — 인터뷰 중인 B씨. 본인 요청으로 얼굴을 가렸다.", S("reg", 7, PAPER), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 섹션 3 — 대가
# ════════════════════════════════════════════════════════════════════
section("3", "대가", "청구서는\n누구에게", "송전탑 34기, 예비율 6.9%, 그리고 지방세 410억 원. 데이터센터가 남긴 숫자를 주민의 자리에서 다시 셌다.",
        [("A17", "12곳 전수 조사"), ("A18", "피크 전력의 33%"), ("A19", "두 개의 장부 — 사설"), ("A20", "바로잡습니다 · 취재 방법")],
        "lr", "[NP 섹션 1면] 섹션 1면 세 번째 변주(망점 농도 좌→우). 제목은 질문형 짧은 헤드라인도 허용한다 — 이 파트의 답은 본문 수치로 준다.")

# ════════════════════════════════════════════════════════════════════
# 17 표 — 12곳 전수 조사
# ════════════════════════════════════════════════════════════════════
s = body("12곳 전수 조사 — 늦게 지은 곳일수록 심의는 짧았다", "A17  ·  PART 3 — 대가  ·  데이터 표",
         deck="가동 순으로 늘어놓으면 심의 기간이 94일에서 19일로 줄어든다. 계약 전력은 같은 기간 30MW에서 180MW급으로 커졌다.",
         src="SOURCE — 해솔시 계약전력 대장·인허가 처리 대장(정보공개청구), 법인 등기부. 신청 대기 9건(1,140MW)은 제외. 가상 자료.",
         notes="[NP 기사면 — 데이터 표] 네이티브 표(신문 아게이트 활자: Pretendard 9pt, 숫자 오른쪽 정렬). 계약 전력·심의 기간 열 옆의 미니 막대는 도형 — 값에 비례(180MW = 1.45in, 94일 = 1.35in). "
               "쟁점 행 1개만 빨강 숫자. 행을 더하면 행 높이 0.29in, 표 하단이 6.85in를 넘지 않게 한다.")
cols = [0.42, 1.75, 1.75, 1.0, 0.62, 0.78, 1.65, 0.78, 1.55]
cols.append(CW - sum(cols))
rows_h = [0.42] + [0.295] * 12 + [0.36]
TBX, TBY = ML, 2.15
tb = Table(s, TBX, TBY, cols, rows_h)
hdr = ["#", "데이터센터", "운영사", "위치", "가동", "계약 전력\nMW", "", "심의 기간\n일", "", "비고"]
for c, h in enumerate(hdr):
    tb.cell(0, c, PP(h, S("semi", 7.5, INK, spc=0.6), 1.15, a="r" if c in (4, 5, 7) else "l"), anchor="b", mb=0.05)
for r, (nm, op, loc, yr, mw, dd, note) in enumerate(CENTERS, 1):
    hot = nm == "하늘채 DC"
    tb.cell(r, 0, P(f"{r:02d}", S("semi", 8, GRAY)))
    tb.cell(r, 1, P(nm, S(SER(700) if hot else SER(500), 9.5, INK)))
    tb.cell(r, 2, P(op, S("reg", 8.5, BODY)))
    tb.cell(r, 3, P(loc, S("reg", 8.5, BODY)))
    tb.cell(r, 4, P(str(yr), S("reg", 8.5, BODY), a="r"))
    tb.cell(r, 5, P(N(mw), S("semi", 9, INK), a="r"))
    tb.cell(r, 6, P("", S("reg", 8, INK)))
    tb.cell(r, 7, P(str(dd), S("bold" if hot else "semi", 9, RED if hot else INK), a="r"))
    tb.cell(r, 8, P("", S("reg", 8, INK)))
    tb.cell(r, 9, P(note, S("reg", 8, RED if hot else GRAY)))
    tb.hline(r, TINT, 0.5)
tb.cell(13, 1, P("합계 · 평균", S(SER(800), 9.5, INK)))
tb.cell(13, 5, P(N(sum(c[4] for c in CENTERS)), S("bold", 9.5, INK), a="r"))
avg12 = sum(c[5] for c in CENTERS) / 12
tb.cell(13, 7, P(f"{avg12:.1f}", S("bold", 9.5, INK), a="r"))
tb.cell(13, 9, P(f"하늘채 제외 {AVG11:.1f}", S("reg", 8, GRAY)))
for c in range(10):
    for rr in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13):
        pass
tb.hline(0, INK, 1.0)
tb.border(0, 0, "T", INK, 2)
for c in range(10):
    tb.border(0, c, "T", INK, 2)
    tb.border(13, c, "T", INK, 1.0)
    tb.border(13, c, "B", INK, 0.5)
tb.finalize()
for r, (nm, op, loc, yr, mw, dd, note) in enumerate(CENTERS, 1):
    hot = nm == "하늘채 DC"
    x, y, w, h = tb.cell_xy(r, 6)
    box(s, x + 0.1, y + h / 2 - 0.055, mw / 180 * 1.42, 0.11, fill=INK)
    x, y, w, h = tb.cell_xy(r, 8)
    box(s, x + 0.1, y + h / 2 - 0.055, dd / 94 * 1.32, 0.11, fill=RED if hot else GRAY)

# ════════════════════════════════════════════════════════════════════
# 18 도넛 + 100% 누적 막대
# ════════════════════════════════════════════════════════════════════
s = body("피크 전력의 33%가 데이터센터 몫, 7년 새 세 배로", "A18  ·  PART 3 — 대가",
         deck="2019년 피크 전력 2,810MW 중 10%였던 데이터센터 비중이 2026년 3,790MW 중 33%가 됐다. 가정 몫은 41%에서 31%로 줄었다.",
         src="SOURCE — 해솔시 시간대별 계량자료(연중 피크일 기준), 데이터센터는 계약 전력. 비율은 반올림해 합이 100이 되게 표기. 가상 자료.",
         notes="[NP 기사면 — 도넛 + 100% 누적 막대] 도넛은 3조각 이하(데이터센터 빨강, 가정 50% 잉크, 산업·상업 잉크), 중앙에 합계. "
               "도넛 라벨은 각도에 맞춰 둔 텍스트 도형이므로 값이 바뀌면 함께 옮긴다. 누적 막대는 네이티브 차트(값 = 비율).")
text(s, ML, 2.1, span(5), 0.2, P([("CHART 3  —  ", T_KICK), ("2026년 피크 전력 구성", T_META), ("   단위 MW, %", T_METAG)]), wrap=False, check=False)
line(s, ML, 2.34, ML + span(5), 2.34, INK, 0.5)
DXc, DYc, DS = ML + 0.55, 2.62, 4.1
cd = CategoryChartData()
cd.categories = ["데이터센터", "가정", "산업·상업"]
cd.add_series("2026 피크", [DC[7], HOUSE26, IND26], number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DXc), E(DYc), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9, INK2, plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    from lxml import etree as ET
    hs = ET.SubElement(dn, qn("c:holeSize"))
hs.set("val", "64")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
ser = ch.plots[0].series[0]
for i, col in enumerate((RED, GRAY, INK)):
    pf = ser.points[i].format
    fill_of(pf, col, line=PAPER, lw=1.5)
chart_fonts(ch)
ccx, ccy, R = DXc + DS / 2, DYc + DS / 2, DS / 2
text(s, ccx - 1.2, ccy - 0.42, 2.4, 0.56, P(N(DEMAND[7]), S(PF(900), 30, INK, spc=-0.5), a="c"), wrap=False, check=False)
text(s, ccx - 1.2, ccy + 0.14, 2.4, 0.2, P("MW  ·  2026 피크", S("semi", 7.5, INK, spc=0.8), a="c"), wrap=False, check=False)
vals = [DC[7], HOUSE26, IND26]
labs = [("데이터센터", RED), ("가정", INK), ("산업·상업", INK)]
acc = 0
for i, val in enumerate(vals):
    mid = (acc + val / 2) / DEMAND[7] * 2 * math.pi
    acc += val
    lx, ly = ccx + (R + 0.28) * math.sin(mid), ccy - (R + 0.28) * math.cos(mid)
    al = "l" if math.sin(mid) >= 0 else "r"
    bx_ = lx if al == "l" else lx - 1.5
    pct = round(val / DEMAND[7] * 100)
    text(s, bx_, ly - 0.32, 1.5, 0.64, [P(f"{pct}%", S(PF(900), 22, labs[i][1]), a=al),
                                        P(f"{labs[i][0]}  {N(val)}", S("semi", 7.5, INK), a=al)], wrap=False, check=False)
# 100% 누적 막대
x0 = cx(5) + 0.15
w0 = span(4)
text(s, x0, 2.1, w0, 0.2, P([("CHART 4  —  ", T_KICK), ("피크 전력 비중, 2019 vs 2026", T_META), ("   %", T_METAG)]), wrap=False, check=False)
line(s, x0, 2.34, x0 + w0, 2.34, INK, 0.5)
cd = CategoryChartData()
cd.categories = ["2019", "2026"]
tot19, tot26 = DEMAND[0], DEMAND[7]
cd.add_series("데이터센터", [DC[0] / tot19 * 100, DC[7] / tot26 * 100], number_format="0")
cd.add_series("가정", [HOUSE19 / tot19 * 100, HOUSE26 / tot26 * 100], number_format="0")
cd.add_series("산업·상업", [IND19 / tot19 * 100, IND26 / tot26 * 100], number_format="0")
SBX, SBY, SBW, SBH = x0, 2.95, w0, 2.4
PLs = (0.13, 0.0, 0.87, 1.0)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(SBX), E(SBY), E(SBW), E(SBH), cd)
ch = gf.chart
chart_base(ch, 9, INK, plot_layout=PLs)
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, INK, 10, face="semi")
ch.category_axis.reverse_order = True
pl_ = ch.plots[0]
pl_.gap_width = 55
pl_.overlap = 100
for si, (col, tc) in enumerate(((RED, PAPER), (GRAY, INK), (INK, PAPER))):
    ser = pl_.series[si]
    fill_of(ser.format, col, line=PAPER, lw=1.0)
    d_ = ser.data_labels
    d_.show_value = True
    d_.number_format, d_.number_format_is_linked = "0", False
    d_.position = XL_LABEL_POSITION.CENTER
    d_.font.size, d_.font.color.rgb, d_.font.name = Pt(12), rgb(tc), "Noto Serif KR"
    d_.font.bold = True
chart_fonts(ch, ea="Noto Serif KR", latin="Pretendard SemiBold")
# 계열 직접 라벨(상단)
pxs = SBX + PLs[0] * SBW
pws = PLs[2] * SBW
acc = 0
for (nm, val) in (("데이터센터", DC[0] / tot19), ("가정", HOUSE19 / tot19), ("산업·상업", IND19 / tot19)):
    text(s, pxs + pws * acc, SBY - 0.26, 1.6, 0.2, P(nm, S("semi", 7.5, RED if nm == "데이터센터" else INK, spc=0.6)), wrap=False, check=False)
    acc += val
text(s, x0, 5.55, w0, 0.9, PP("7년 동안 늘어난 피크 전력 980MW 중 950MW가 데이터센터에서 나왔다. 가정 몫은 절대량으로 30MW 늘었지만 비중은 10%p 줄었다.",
                              S(SER(400), 10, BODY), 1.5))
# 우측 사이드
x, w = cx(9) + 0.25, CR - cx(9) - 0.25
line(s, x, 2.1, x + w, 2.1, INK, 2)
kick(s, x, 2.2, "2019 → 2026 증가분")
inc = [("데이터센터", DC[7] - DC[0], True), ("가정", HOUSE26 - HOUSE19, False), ("산업·상업", IND26 - IND19, False)]
for k, (nm, dv, hot) in enumerate(inc):
    y = 2.5 + k * 0.95
    text(s, x - 0.02, y, w, 0.62, P([(f"+{N(dv)}", S(PF(900), 34, RED if hot else INK, spc=-0.8)), ("MW", S("semi", 9, RED if hot else INK))]),
         wrap=False, check=False)
    text(s, x, y + 0.62, w, 0.2, P(nm, S("semi", 8, INK)), wrap=False, check=False)
    line(s, x, y + 0.88, x + w, y + 0.88, TINT, 0.5)
assert (DC[7] - DC[0]) + (HOUSE26 - HOUSE19) + (IND26 - IND19) == DEMAND[7] - DEMAND[0]

# ════════════════════════════════════════════════════════════════════
# 19 비교 — 두 개의 장부 + 사설
# ════════════════════════════════════════════════════════════════════
s = body("세수 410억 원과 송전탑 34기, 두 개의 장부", "A19  ·  PART 3 — 대가  ·  쟁점과 사설",
         deck="같은 데이터센터를 두고 시와 사업자는 세수와 일자리를, 주민은 송전탑과 소음을 적는다. 셋째 단은 본지의 판단이다.",
         src="SOURCE — 해솔시 세정과(지방세 2026년 부과액), 고용보험 피보험자 수(2026.10), 해솔시 전력망 확충 계획(2025–2027), 본지 소음 측정. 가상 자료.",
         notes="[NP 기사면 — 3단 비교(쟁점·사설)] 신문 오피니언면 원형. 단마다 22pt 세리프 머리 + 2pt 괘선, 항목은 킥커 + 큰 숫자 + 설명. 단 사이는 0.5pt 세로 괘선뿐(박스 금지). "
               "셋째 단은 사설 — 본문과 제안 3개.")
colw = span(4)
for k in (1, 2):
    xx = cx(4 * k) - GUT / 2
    line(s, xx, 2.15, xx, 6.85, INK, 0.5)
heads = [("시와 사업자의 장부", "세수 · 고용 · 투자"), ("주민의 장부", "송전탑 · 예비율 · 거리"), ("사설", "같은 장부에 적어야 한다")]
ledgers = [[("지방세", "410", "억 원", "데이터센터 12곳의 2026년 지방세 부과액 합계."),
            ("상시 고용", "620", "명", "12곳 운영 인력. 계약 전력 1MW당 0.5명꼴이다."),
            ("누적 투자", "4.1", "조 원", "2014년 이후 12곳 건설 투자 합계(시 집계).")],
           [("신설 송전탑", "34", "기", "2025–2027 서부 변전권역 확충 계획. 솔내동에 11기."),
            ("피크 예비율", "6.9", "%", "2019년 28.1%. 2028년엔 −3.0%가 될 전망이다."),
            ("최단 이격 거리", "420", "m", "서해 1캠퍼스 냉각탑과 솔내마을 아파트 사이.")]]
for k in range(3):
    x = cx(4 * k)
    text(s, x, 2.15, colw, 0.42, P(heads[k][0], S(SER(900), 21, INK, spc=-0.6)), wrap=False, check=False)
    text(s, x, 2.6, colw, 0.2, P(heads[k][1], S("semi", 7.5, RED if k == 2 else GRAY, spc=1.0)), wrap=False, check=False)
    rule2(s, x, x + colw, 2.88)
    if k < 2:
        for j, (lb, num, unit, desc) in enumerate(ledgers[k]):
            y = 3.08 + j * 1.27
            text(s, x, y, colw, 0.2, P(lb, S("semi", 7.5, INK, spc=1.0)), wrap=False, check=False)
            text(s, x - 0.02, y + 0.16, colw, 0.62, P([(num, S(PF(900), 36, INK, spc=-1)), (" " + unit, S(SER(600), 11, INK))]), wrap=False, check=False)
            text(s, x, y + 0.8, colw, 0.36, PP(desc, S(SER(400), 9.5, BODY), 1.45))
            if j < 2:
                line(s, x, y + 1.19, x + colw, y + 1.19, TINT, 0.5)
x = cx(8)
ed = ("성장과 부담은 같은 장부에 적어야 한다. 해솔시는 데이터센터가 낸 세수 410억 원을 자랑하지만, 그 전기를 실어 나를 송전탑 34기의 비용과 예비율 6.9%의 위험은 따로 적는다. "
      "하늘채의 19일은 그 분리가 낳은 결과다.")
yb = tfit(s, x, 3.08, colw, PP(ed, S(SER(400), 10, BODY), 1.55, a="j"))
props = ["허가 심의에 전력망 영향 평가를 공개하라", "시 출자 SPC의 이해충돌을 독립 심사하라", "신청 대기 9건(1,140MW)을 다시 검토하라"]
yb += 0.12
for j, pr in enumerate(props):
    line(s, x, yb, x + colw, yb, TINT, 0.5)
    text(s, x, yb + 0.1, 0.8, 0.2, P(f"제안 {j+1}", S("semi", 7.5, RED, spc=0.8)), wrap=False, check=False)
    yb = tfit(s, x + 0.75, yb + 0.07, colw - 0.75, PP(pr, S(SER(700), 10.5, INK), 1.4)) + 0.08
text(s, x, 6.6, colw, 0.2, P("해솔일보 논설위원실", S("semi", 7.5, INK, spc=1.0), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 바로잡습니다 · 취재 방법 · 용어
# ════════════════════════════════════════════════════════════════════
s = body("바로잡습니다, 그리고 이렇게 취재했습니다", "A20  ·  정정 · 취재 방법 · 각주",
         deck="숫자 하나가 틀리면 기사 전체가 흔들린다. 지난 보도의 오류를 먼저 고치고, 이번 탐사의 자료와 방법을 공개한다.",
         notes="[NP 기사면 — 정정·방법론·각주] 신문 고정 지면 원형. 정정은 상하 괘선으로만 구획(박스 금지), 취재 방법은 키–값 아게이트 목록, 각주는 위첨자 번호 1)~3). "
               "탐사·리포트 덱의 마지막 본문 장으로 쓴다. 크레디트의 이름·연락처는 교체한다.")
colw = span(4)
x = cx(0)
rule2(s, x, x + colw, 2.15)
text(s, x, 2.32, colw, 0.4, P("바로잡습니다", S(SER(900), 19, INK, spc=-0.5)), wrap=False, check=False)
yb = tfit(s, x, 2.8, colw, PP("11월 24일 자 A6면 ‘서부산업단지 데이터센터 네 곳’ 기사에서 서해 2캠퍼스의 계약 전력을 150MW로 보도했으나 160MW이므로 바로잡습니다. "
                               "이에 따라 서부산업단지 합계도 560MW가 아니라 570MW입니다.", S(SER(400), 10, BODY), 1.55, a="j"))
line(s, x, yb + 0.1, x + colw, yb + 0.1, INK, 0.5)
text(s, x, yb + 0.3, colw, 0.2, P("반론 보도", S("semi", 7.5, INK, spc=1.0)), wrap=False, check=False)
tfit(s, x, yb + 0.55, colw, PP("해솔시는 “사전 협의는 대규모 전력 수요 사업의 통상 절차이며 특혜는 없었다”고 밝혔다. 모아인프라는 “A 대표 취임은 공직자윤리법상 취업 심사를 거쳤다”고 답했다. "
                                  "하늘채데이터(유)는 답변하지 않았다.", S(SER(400), 10, BODY), 1.55, a="j"))
x = cx(4)
rule2(s, x, x + colw, 2.15)
text(s, x, 2.32, colw, 0.4, P("이렇게 취재했습니다", S(SER(900), 19, INK, spc=-0.5)), wrap=False, check=False)
meth = [("정보공개청구", "37건 — 공개 31 · 부분 공개 4 · 비공개 2"), ("입수 문건", "214쪽 — 결재 문서, 이사회 의사록, 확약서"),
        ("인터뷰", "41명 — 전·현직 공무원 9 · 사업자 7 · 주민 19 · 전문가 6"), ("현장 취재", "23회 — 야간 소음 측정 6회 포함"),
        ("데이터", "계약전력 대장 2014–2026, 시간대별 계량자료 2019–2026"), ("기간", "2025년 6월 – 2026년 11월, 18개월")]
y = 2.82
for a_, b_ in meth:
    text(s, x, y, 1.15, 0.2, P(a_, S("semi", 8, INK)), wrap=False, check=False)
    yb2 = tfit(s, x + 1.15, y - 0.02, colw - 1.15, PP(b_, S(SER(400), 9.5, BODY), 1.45))
    y = max(yb2, y + 0.3) + 0.1
    line(s, x, y - 0.05, x + colw, y - 0.05, TINT, 0.5)
x = cx(8)
rule2(s, x, x + colw, 2.15)
text(s, x, 2.32, colw, 0.4, P("용어와 계산", S(SER(900), 19, INK, spc=-0.5)), wrap=False, check=False)
fns = [("1)", "계약 전력 — 사업자가 전력 공급자와 계약한 최대 사용 전력. 실제 피크보다 크거나 같다."),
       ("2)", "피크 예비율 — (공급 가능 용량 − 피크 수요) ÷ 피크 수요. 2026년 (4,050 − 3,790) ÷ 3,790 = 6.9%."),
       ("3)", "연평균 증가율 — (1,240 ÷ 290)^(1/7) − 1 = 23.1%.")]
y = 2.82
for a_, b_ in fns:
    text(s, x, y, 0.3, 0.2, P(a_, S("bold", 8, RED)), wrap=False, check=False)
    y = tfit(s, x + 0.32, y - 0.02, colw - 0.32, PP(b_, S(SER(400), 9.5, BODY), 1.45)) + 0.12
line(s, x, y + 0.02, x + colw, y + 0.02, INK, 0.5)
cred = [("취재", "한지원 · 박도윤 기자"), ("데이터", "임서연 기자"), ("사진", "오태경 기자"), ("그래픽", "정하람"), ("편집", "윤세라 부장"),
        ("제보", "tips@ledger.example")]
y += 0.14
for a_, b_ in cred:
    text(s, x, y, 0.9, 0.2, P(a_, S("semi", 7.5, GRAY, spc=0.8)), wrap=False, check=False)
    text(s, x + 0.9, y - 0.01, colw - 0.9, 0.2, P(b_, S(SER(500), 9, INK)), wrap=False, check=False)
    y += 0.27

# ════════════════════════════════════════════════════════════════════
# 21 뒤표지 — 다음 회 + 새벽 망점
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[NP 전면 — 뒤표지] 표지의 야경을 새벽으로 변주한 마무리. 하늘은 잉크 망점(위가 짙다), 증기는 망점이 빠진 자리, 도시는 잉크 실루엣, 켜진 창은 종이색. "
            "좌측은 다음 회 예고·제호·발행 정보. 연재가 아니면 '다음 회' 블록을 문의처로 바꾼다.")
BX0 = 5.05
BWd = W_ - BX0
Wp, Hp = 600, 540
u, v = grid(Wp, Hp)
hz = 0.70
t = 0.66 * np.clip(1 - v / hz, 0, 1) ** 1.15 + 0.04
t = t - 0.22 * np.exp(-(((u - 0.5) / 0.35) ** 2 + ((v - hz) / 0.18) ** 2))
pl = plumes(u, v, Wp, Hp, [(0.36, 0.60, 38, 0.34, 3.2, 0.60), (0.50, 0.62, 34, 0.28, 2.8, 0.55), (0.64, 0.64, 30, 0.20, 2.4, 0.48)], seed=9)
t = t * (1 - pl * 0.97)
t[v > hz] = 0
dots(s, BX0, 0, ht_points(BWd, H_, np.clip(t, 0, 1), 0.09), INK, name="halftone-dawn")
hy = hz * H_
skyl = [(BX0, H_ + 0.05), (BX0, hy - 0.2), (5.6, hy - 0.2), (5.6, hy - 0.75), (6.1, hy - 0.75), (6.1, hy - 0.35), (6.7, hy - 0.35), (6.7, hy - 0.12),
        (7.6, hy - 0.12), (7.6, hy - 0.42), (10.8, hy - 0.42), (10.8, hy - 0.1), (11.4, hy - 0.1), (11.4, hy - 1.05), (11.9, hy - 1.05),
        (11.9, hy - 0.6), (12.5, hy - 0.6), (12.5, hy - 1.4), (13.0, hy - 1.4), (13.0, hy - 0.5), (13.4, hy - 0.5), (13.4, H_ + 0.05)]
poly(s, skyl, fill=INK, name="silhouette-city")
for sx_ in (0.36, 0.50, 0.64):
    X = BX0 + sx_ * BWd
    poly(s, [(X - 0.11, hy - 0.4), (X - 0.08, 0.60 * H_), (X + 0.08, 0.60 * H_), (X + 0.11, hy - 0.4)], fill=INK)
for k in range(14):
    box(s, 7.8 + k * 0.21, hy - 0.3, 0.09, 0.05, fill=PAPER)
for (xx, yy) in ((11.5, hy - 0.9), (11.7, hy - 0.7), (12.6, hy - 1.25), (12.75, hy - 1.0), (12.6, hy - 0.75), (5.75, hy - 0.6), (5.9, hy - 0.45)):
    box(s, xx, yy, 0.08, 0.06, fill=PAPER)
text(s, BX0 + 0.25, 7.12, BWd - 0.5, 0.2, P("사진 — 서부산업단지, 11월 27일 오전 5시 40분. 불은 여전히 켜져 있다.", S("reg", 7, PAPER), a="r"), wrap=False, check=False)
text(s, ML, 0.4, 4, 0.2, P("A21  ·  다음 회", T_KICK), wrap=False, check=False)
line(s, ML, 0.68, BX0 - 0.45, 0.68, INK, 2)
text(s, ML, 0.95, 4.2, 0.3, P("연속 기획 ‘불 꺼지지 않는 도시’ 2회  ·  12월 8일 자", S("semi", 8, INK, spc=0.6)), wrap=False, check=False)
text(s, ML, 1.35, 4.1, 2.2, PP("전기요금\n고지서에 숨은\n데이터센터", S(SER(900), 40, INK, spc=-1.5), 1.1))
text(s, ML, 3.6, 3.9, 0.95, PP("송전망 확충비 2,600억 원은 누구의 요금에 얹히나. 84만 가구의 고지서를 한 장씩 따라간다.", S(SER(300), 12, BODY), 1.5))
line(s, ML, 5.25, BX0 - 0.45, 5.25, INK, 0.5)
text(s, ML - 0.02, 5.32, 4.5, 0.75, P(MAST, S(PF(900), 30, INK, spc=-0.6)), wrap=False, check=False)
text(s, ML, 6.02, 4.0, 0.62, PP("해솔일보 탐사보도팀  ·  제보 tips@ledger.example\n본 템플릿의 기관·인물·수치는 모두 가상이다.", S("reg", 8, BODY), 1.5))
line(s, ML, 6.86, BX0 - 0.45, 6.86, RED, 0.75)
text(s, ML, 6.95, 4.0, 0.2, P("VOL. 41  ·  NO. 12,688  ·  " + DATE, T_METAG), wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved slides:", len(D.prs.slides), " size(MB): %.1f" % (os.path.getsize(out) / 1e6))
print("\n".join(WARN) if WARN else "no overflow warnings")
