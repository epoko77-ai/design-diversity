# -*- coding: utf-8 -*-
"""ppt-heritage-luxury-deck — renewal v5 네이티브 템플릿 (20장).
가상 시계 하우스 '메종 베랑주(Maison Vérange, 1891)'의 헤리티지 아카이브 겸 파트너 프레젠테이션.
시그니처 모티프: 기요셰 인장(Guilloché Seal) — 골드 헤어라인 물결 고리를 겹친 로제트 + 원형 각인 글자.
실행: python3 build.py → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _clr
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import XyChartData
from pptx.util import Pt
from PIL import ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5
CXS = W / 2


def hmix(a, b, t):
    a = [int(a[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


# ── 팔레트 (원본 tokens.json hex 그대로 + 같은 계열 명도 단계) ─────────────
BG, SUR, INK, MUT, GOLD, NEU = "EDE6D6", "F4EFE3", "3A2E1F", "8A7C63", "A8893E", "C4B79A"
RULE = hmix(BG, MUT, 0.32)     # 행 헤어라인(샴페인 위)
SHADE = hmix(BG, MUT, 0.12)    # 시대 띠·음영(샴페인 셰이드)
INK2 = hmix(INK, MUT, 0.35)    # 보조 본문(세피아 틴트)
GOLDT = hmix(GOLD, BG, 0.45)   # 다크 지면 위 작은 골드 글자(골드 틴트)
GOLDD = hmix(GOLD, INK, 0.35)  # 골드 셰이드
DMUT = hmix(INK, BG, 0.55)     # 다크 지면 위 보조 글자(토프 틴트)
DRULE = hmix(INK, GOLD, 0.30)  # 다크 지면 위 헤어라인

THEME = {
    "name": "Heritage Luxury",
    "colors": {"dk1": INK, "lt1": BG, "dk2": INK2, "lt2": SUR, "accent1": GOLD, "accent2": NEU,
               "accent3": MUT, "accent4": GOLDD, "accent5": GOLDT, "accent6": DMUT,
               "hlink": GOLD, "folHlink": MUT},
    "major": "Playfair Display", "minor": "Spectral",
}


# ── 폰트 짝 (라틴 + 한글 ea = Noto Serif KR) ──────────────────────────────
def mixf(lat, ea):
    k = f"{lat}+{ea}"
    if k not in FACE:
        t, b, f, _ = FACE[lat]
        FACE[k] = (t, b, f, ea)
    return k


F_H = mixf("playfairdisplay-400", "notoserifkr-500")    # 헤드라인
F_HL = mixf("playfairdisplay-400", "notoserifkr-400")   # 인용·큰 문장
F_NUM = mixf("playfairdisplay-400", "notoserifkr-400")  # 거대 숫자(올드스타일)
F_B = mixf("spectral-400", "notoserifkr-400")         # 본문
F_BL = mixf("spectral-400", "notoserifkr-300")        # 본문 Light
F_BM = mixf("spectral-500", "notoserifkr-500")        # 본문 Medium
F_BS = mixf("spectral-600", "notoserifkr-600")        # 강조
F_CAP = mixf("spectral-500", "notoserifkr-500")       # 대문자 라벨
F_CAPS = mixf("spectral-600", "notoserifkr-600")      # 키커

H_ST = S(F_H, 26, INK, spc=-0.6)
KICK = S(F_CAPS, 8.5, MUT, spc=2.6)
LBL = S(F_CAP, 7.5, MUT, spc=1.6)
BODY = S(F_B, 10.5, INK2)
SMALL = S(F_B, 9, MUT)
SRC = S(F_B, 7.5, MUT)
SRCB = S(F_BS, 7.5, INK2)
ML, MR = 0.95, 12.383
CW = MR - ML

L_COV, L_BODY, L_CH, L_FULL = "01 Couverture · 표지", "02 Chronique · 중앙 헤드", "03 Chapitre · 간지", "04 Plein · 풀블리드"

D = Deck(THEME)
D.prs.core_properties.title = "헤리티지 럭셔리 — 하우스 아카이브·파트너 프레젠테이션 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COV, 2: L_CH, 5: L_BODY, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def patch_theme_fonts():
    tp = D.prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, lat, ea in (("majorFont", "Playfair Display", "Noto Serif KR Medium"),
                          ("minorFont", "Spectral", "Noto Serif KR")):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        cs = f.find("a:cs", ns)
        if cs is not None:
            cs.set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


patch_theme_fonts()
bg(D.prs.slide_master, BG)


# ── 로컬 헬퍼 ─────────────────────────────────────────────────────────
def PP(content, st=None, a="l", f=1.2, sb=0, sa=0, **kw):
    """정확 행간(spcPts) 문단 — Noto Serif KR의 큰 기본 줄 높이를 무력화. 넘침 검사와 같은 값."""
    size = st["s"] if isinstance(content, str) else max(x[1]["s"] for x in content)
    return P(content, st, a=a, ls=f, lsp=round(size * 1.2 * f, 2), sb=sb, sa=sa, **kw)


T = text


def to_front(shape):
    el = shape._element
    par = el.getparent()
    par.remove(el)
    par.append(el)


def transition(s):
    """느린 크로스 디졸브 0.5s — p:transition은 clrMapOvr 뒤(p:timing 앞)."""
    tr = etree.SubElement(s._element, qn("p:transition"))
    tr.set("spd", "fast")
    etree.SubElement(tr, qn("p:fade"))


def outline(tb, color, w=0.75, fill=None):
    """런을 헤어라인 외곽선 글자로(각인 숫자). rPr 순서: ln → fill → ... → latin/ea."""
    for rpr in tb._element.iter(qn("a:rPr")):
        for tag in ("a:ln", "a:solidFill", "a:noFill", "a:gradFill"):
            for e in rpr.findall(qn(tag)):
                rpr.remove(e)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(Pt(w))))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        sf.append(_clr(color))
        rpr.insert(0, ln)
        if fill:
            f = etree.Element(qn("a:solidFill"))
            f.append(_clr(fill))
        else:
            f = etree.Element(qn("a:noFill"))
        rpr.insert(1, f)


_ink_cache = {}


def ink(txt, key, size):
    """글자 잉크 범위(in) — (left, top, right, bottom), 기준선 원점(anchor ls). top은 음수(위)."""
    path = FACE[key][2]
    if path not in _ink_cache:
        _ink_cache[path] = ImageFont.truetype(path, 200)
    l, t, r, b = _ink_cache[path].getbbox(txt, anchor="ls")
    k = size / 200 / 72
    return l * k, t * k, r * k, b * k


def base_top(baseline, size, desc=0.251, f=1.0):
    """정확 행간(size×1.2×f) 상자에서 첫 줄 기준선이 baseline이 되게 하는 상자 위 y."""
    return baseline - (size * 1.2 * f - desc * size) / 72


def ring(s, cx, cy, r, color=GOLD, lw=0.5, alpha=None, fill=None, name=None):
    o = box(s, cx - r, cy - r, 2 * r, 2 * r, fill=fill, line=color, lw=lw, shape="oval", name=name)
    if alpha is not None and alpha < 1:
        line_alpha(o, alpha)
    return o


def diamond(s, cx, cy, d=0.1, fill=GOLD, line=None):
    return box(s, cx - d / 2, cy - d / 2, d, d, fill=fill, line=line, lw=0.5, shape="diamond")


# ── 시그니처 모티프: 기요셰 인장(Guilloché Seal) ─────────────────────────────
def _runs(pts, closed, pad=0.15, x0=None):
    """화면 밖 점을 잘라 보이는 구간만 남긴다(PDF 내보내기 부담 축소). 반환: [(pts, closed)]."""
    inside = [(-pad <= x <= W + pad) and (-pad <= y <= H + pad) for x, y in pts]
    if all(inside):
        return [(pts, closed)]
    n = len(pts)
    runs, cur = [], []
    for i in range(n):
        if inside[i] or (i + 1 < n and inside[i + 1]) or (i > 0 and inside[i - 1]):
            cur.append(pts[i])
        elif cur:
            runs.append(cur)
            cur = []
    if cur:
        runs.append(cur)
    if closed and len(runs) > 1 and inside[0] and inside[-1]:
        runs[0] = runs.pop() + runs[0]
    return [(r, False) for r in runs if len(r) > 1]


def _stroke(s, pts, closed, color, lw, alpha, bgc, name):
    col = hmix(bgc, color, alpha) if bgc else color
    for run, cl in _runs(pts, closed):
        sh = poly(s, run, line=col, lw=lw, closed=cl, name=name)
        if not bgc:
            line_alpha(sh, alpha)


def wave_ring(s, cx, cy, R, A, n, m, color, lw, alpha, ppw=8, bgc=None):
    """r(θ) = R + A·sin(n(θ−φk)) 곡선 m개를 위상만 바꿔 겹친 격자 고리(기요셰 바스켓 패턴).
    bgc를 주면 투명도를 그 바탕색과 미리 섞은 단색으로 칠한다(투명도 평탄화 없이 빠르게 렌더)."""
    npts = n * ppw
    for k in range(m):
        ph = 2 * math.pi * k / (n * m)
        pts = []
        for i in range(npts):
            t = 2 * math.pi * i / npts
            r = R + A * math.sin(n * (t - ph))
            pts.append((cx + r * math.cos(t), cy + r * math.sin(t)))
        _stroke(s, pts, True, color, lw, alpha, bgc, "MOTIF-GUILLOCHE")


BANDS = {
    "full": [("ring", 1.0, 0.75), ("ring", 0.972, 0.25), ("wave", 0.905, 0.055, 44, 4), ("ring", 0.835, 0.5),
             ("wave", 0.70, 0.10, 30, 5), ("ring", 0.585, 0.25), ("wave", 0.45, 0.12, 16, 4), ("ring", 0.30, 0.5),
             ("wave", 0.20, 0.07, 10, 3), ("ring", 0.085, 0.5)],
    "outer": [("ring", 1.0, 0.75), ("ring", 0.972, 0.25), ("wave", 0.905, 0.055, 44, 4), ("ring", 0.835, 0.5),
              ("wave", 0.70, 0.10, 30, 5), ("ring", 0.585, 0.25)],
    "seal_in": [("ring", 0.80, 0.5), ("wave", 0.665, 0.105, 30, 5), ("ring", 0.53, 0.5), ("ring", 0.515, 0.25)],
    "cover": [("ring", 1.0, 0.75), ("ring", 0.972, 0.25), ("wave", 0.905, 0.055, 48, 4), ("ring", 0.835, 0.5),
              ("wave", 0.71, 0.10, 34, 5), ("ring", 0.60, 0.25), ("wave", 0.555, 0.035, 60, 3), ("ring", 0.515, 0.5)],
    "mini": [("ring", 1.0, 0.5), ("wave", 0.70, 0.17, 12, 4), ("ring", 0.40, 0.5)],
    "donut": [("ring", 1.0, 0.75), ("ring", 0.975, 0.25), ("wave", 0.90, 0.055, 40, 4), ("ring", 0.82, 0.5)],
}


def rosette(s, cx, cy, R, kind="full", color=GOLD, alpha=0.55, lw=0.5, ring_alpha=None, bgc=BG):
    ra = min(1.0, alpha + 0.25) if ring_alpha is None else ring_alpha
    for b in BANDS[kind]:
        if b[0] == "ring":
            ring(s, cx, cy, R * b[1], hmix(bgc, color, ra) if bgc else color, b[2], alpha=None if bgc else ra, name="MOTIF-RING")
        else:
            wave_ring(s, cx, cy, R * b[1], R * b[2], b[3], b[4], color, lw, alpha, bgc=bgc)


def arc_text(s, cx, cy, r, txt, st, top=True):
    """원형 각인 글자 — 글자마다 회전한 텍스트 상자. 위 호는 시계방향, 아래 호는 바로 선 글자."""
    ws = [text_w(ch, st) / 72 for ch in txt]
    ang = sum(ws) / r
    cum = 0.0
    hh = st["s"] * 1.3 / 72
    for ch, w in zip(txt, ws):
        mid = cum + w / 2
        cum += w
        if ch == " ":
            continue
        if top:
            a = -ang / 2 + mid / r
            rot = math.degrees(a)
        else:
            a = math.pi + ang / 2 - mid / r
            rot = math.degrees(a) - 180
        px, py = cx + r * math.sin(a), cy - r * math.cos(a)
        bw = w + 0.14
        T(s, px - bw / 2, py - hh / 2, bw, hh, P(ch, st, a="c"), anchor="m", wrap=False, check=False,
          rot=rot % 360, name="SEAL-LETTER")


def seal(s, cx, cy, R, top_txt, bot_txt, st, inner="seal_in", color=GOLD, alpha=0.6, disc=BG, bgc=BG):
    """인장: 바탕 원판 + 이중 고리 + 각인 글자 띠 + 안쪽 기요셰."""
    if disc:
        box(s, cx - R, cy - R, 2 * R, 2 * R, fill=disc, shape="oval", name="SEAL-DISC")
    ring(s, cx, cy, R, color, 0.75)
    ring(s, cx, cy, R * 0.975, color, 0.25)
    rl = R * 0.895
    arc_text(s, cx, cy, rl, top_txt, st, top=True)
    arc_text(s, cx, cy, rl, bot_txt, st, top=False)
    for sx in (-1, 1):
        diamond(s, cx + sx * rl, cy, 0.08, fill=color)
    if inner:
        rosette(s, cx, cy, R, inner, color=color, alpha=alpha, bgc=bgc)


def ribbon(s, x0, x1, cy, A, wl, m, color=GOLD, lw=0.5, alpha=0.5, ppw=10, skip=None, bgc=BG):
    """가로 기요셰 리본 — 위상만 다른 사인 곡선 m개(지폐 테두리 문법). skip=(xa, xb) 구간은 그리지 않는다."""
    npts = int((x1 - x0) / wl * ppw) + 1
    for k in range(m):
        ph = 2 * math.pi * k / m
        pts = [(x0 + (x1 - x0) * i / (npts - 1), 0) for i in range(npts)]
        pts = [(x, cy + A * math.sin(2 * math.pi * (x - x0) / wl + ph)) for x, _ in pts]
        parts = [pts] if not skip else [[p for p in pts if p[0] <= skip[0]], [p for p in pts if p[0] >= skip[1]]]
        for part in parts:
            if len(part) > 1:
                _stroke(s, part, False, color, lw, alpha, bgc, "MOTIF-RIBBON")


# ── 레이아웃 ─────────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def ph_exact(ph, pts):
    """플레이스홀더 lstStyle의 비율 행간 → 정확 행간."""
    for ln in ph._element.iter(qn("a:lnSpc")):
        for ch in list(ln):
            ln.remove(ch)
        etree.SubElement(ln, qn("a:spcPts")).set("val", str(int(pts * 100)))


lo = D.layouts[L_COV]
p_t = _ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0]
style_placeholder(p_t, CXS - 1.85, 2.74, 3.7, 0.9, 24, F_H, INK, spc=-0.4, align="c", prompt="제목 두 줄(줄당 11자 이내)")
ph_exact(p_t, 31)
p_s = _ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
style_placeholder(p_s, CXS - 1.75, 3.98, 3.5, 0.56, 10.5, F_B, INK2, align="c", prompt="부제 — 문서 성격·대상")
ph_exact(p_s, 16)
lo = D.layouts[L_BODY]
p_t = _ph(lo, PP_PLACEHOLDER.TITLE)[0]
style_placeholder(p_t, CXS - 5.0, 1.08, 10.0, 0.98, 26, F_H, INK, spc=-0.6, align="c",
                  prompt="결론을 한 문장으로 — 중앙 정렬, 최대 2줄")
ph_exact(p_t, 33.7)
lo = D.layouts[L_CH]
bg(lo, INK)
p_t = _ph(lo, PP_PLACEHOLDER.TITLE)[0]
style_placeholder(p_t, CXS - 4.5, 1.36, 9.0, 0.8, 40, F_H, BG, spc=-1.2, align="c", prompt="장 제목")
ph_exact(p_t, 48)
p_b = _ph(lo, PP_PLACEHOLDER.BODY)[0]
style_placeholder(p_b, CXS - 3.6, 2.3, 7.2, 0.6, 12, F_BL, DMUT, align="c", prompt="이 장의 핵심 한두 문장")
ph_exact(p_b, 19)

sc = D.scratch()
CORNERS = [(0.32, 0.32), (W - 0.32, 0.32), (0.32, H - 0.32), (W - 0.32, H - 0.32)]


def frame_to(lname, col, inner_a=0.55):
    o = box(sc, 0.32, 0.32, W - 0.64, H - 0.64, line=col, lw=0.75, name="FRAME-OUTER")
    D.move_to_layout(o, lname)
    i = box(sc, 0.385, 0.385, W - 0.77, H - 0.77, line=col, lw=0.25, name="FRAME-INNER")
    line_alpha(i, inner_a)
    D.move_to_layout(i, lname)
    for x, y in CORNERS:
        D.move_to_layout(diamond(sc, x, y, 0.12, fill=col), lname)


def footer_to(lname, col_txt, col_num, col_rule, left=True):
    if left:
        D.move_to_layout(T(sc, ML, 6.86, 4.0, 0.18, P("MAISON VÉRANGE  ·  DEPUIS 1891", S(F_CAP, 7, col_txt, spc=2.0)),
                           wrap=False, check=False), lname)
        D.move_to_layout(T(sc, MR - 4.0, 6.86, 4.0, 0.18, P("ARCHIVES & PERSPECTIVES  ·  MMXXVI", S(F_CAP, 7, col_txt, spc=2.0), a="r"),
                           wrap=False, check=False), lname)
    D.move_to_layout(line(sc, CXS - 0.62, 6.95, CXS - 0.27, 6.95, col_rule, 0.5), lname)
    D.move_to_layout(line(sc, CXS + 0.27, 6.95, CXS + 0.62, 6.95, col_rule, 0.5), lname)
    D.move_to_layout(D.field_box(sc.shapes, CXS - 0.25, 6.84, 0.5, 0.22, S("playfairdisplay-400", 10, col_num), align="ctr"), lname)


frame_to(L_COV, GOLD)
frame_to(L_BODY, GOLD)
frame_to(L_CH, GOLD, 0.45)
frame_to(L_FULL, GOLD)
footer_to(L_BODY, MUT, INK, GOLD)
footer_to(L_CH, GOLDT, GOLDT, GOLD)
footer_to(L_FULL, GOLD, GOLD, GOLD, left=False)
D.move_to_layout(line(sc, CXS - 0.3, 0.98, CXS + 0.3, 0.98, GOLD, 0.75), L_BODY)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def kicker(s, txt, y=0.66, color=MUT, rule=False):
    T(s, CXS - 4.5, y, 9.0, 0.2, P(txt, S(F_CAPS, 8.5, color, spc=2.6), a="c"), wrap=False, check=False)
    if rule:
        line(s, CXS - 0.3, 0.98, CXS + 0.3, 0.98, GOLD, 0.75)


def source(s, note=None, src=None, y=6.36, dark=False, w=9.6):
    a, b = (S(F_B, 7.5, DMUT), S(F_BS, 7.5, GOLDT)) if dark else (SRC, SRCB)
    paras = []
    if note:
        paras.append(PP([("주  ", b), (note, a)], f=1.25))
    if src:
        paras.append(PP([("출처  ", b), (src, a)], f=1.25))
    T(s, ML, y, w, 0.4, paras, name="SOURCE")


def page(title, kick, notes, note=None, src=None, bgc=None):
    s = D.slide(L_BODY, notes)
    if bgc:
        bg(s, bgc)
    para = PP(title, H_ST, a="c", f=1.08)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, 10.0, 0.98, label="title")
    kicker(s, kick)
    if note or src:
        source(s, note, src)
    transition(s)
    return s


def dark(notes, kick=None, title=None, tsize=26):
    s = D.slide(L_FULL, notes)
    bg(s, INK)
    if kick:
        kicker(s, kick, color=GOLDT, rule=True)
    if title:
        st = S(F_H, tsize, BG, spc=-0.6)
        T(s, CXS - 5.2, 1.08, 10.4, 0.98, PP(title, st, a="c", f=1.08), name="TITLE")
    transition(s)
    return s


def chapter(roman, fr, year, title, body, pages, notes):
    s = D.slide(L_CH, notes)
    transition(s)
    rosette(s, CXS, 8.15, 4.75, "full", color=GOLD, alpha=0.5, ring_alpha=0.75, bgc=INK)
    size = 330
    bl = 6.98
    tb = T(s, -1.0, base_top(bl, size), W + 2.0, 4.6, P(year, S(F_NUM, size, GOLD, spc=-4), a="c", lsp=size * 1.2),
           wrap=False, check=False, name="CHAPTER-YEAR")
    outline(tb, GOLDT, 0.9, fill=INK)
    kicker(s, f"CHAPITRE {roman}  ·  {fr}", y=0.86, color=GOLDT)
    line(s, CXS - 0.3, 1.18, CXS + 0.3, 1.18, GOLD, 0.75)
    fill_tf(s.shapes.title.text_frame, PP(title, S(F_H, 40, BG, spc=-1.2), a="c", f=1.0))
    _check_fit(PP(title, S(F_H, 40, BG, spc=-1.2), a="c", f=1.0), 9.0, 0.82, label="ch-title")
    ph = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    bp = PP(body, S(F_BL, 12, DMUT), a="c", f=1.32)
    fill_tf(ph.text_frame, bp)
    _check_fit(bp, 7.2, 0.62, label="ch-body")
    T(s, CXS - 2, 3.0, 4, 0.2, P(f"PAGES  {pages}", S(F_CAP, 7.5, GOLDT, spc=2.4), a="c"), wrap=False, check=False)
    for ph in list(s.placeholders):
        to_front(ph)
    return s


N = lambda v: f"{v:,.0f}"

# ── 숫자 표 (덱 전체 공용) ───────────────────────────────────────────────
REV_YEARS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026E"]
REV = [612, 548, 704, 836, 958, 1067, 1152, 1240]             # 총매출(억 원)
CAGR_19_26 = (REV[-1] / REV[0]) ** (1 / 7) - 1                  # 10.6%
CAGR_21_26 = (REV[-1] / REV[2]) ** (1 / 5) - 1                  # 12.0%
WATCH, SERVICE = 1126, 114                                      # 시계 + 헤리티지 서비스 = 1,240
assert WATCH + SERVICE == REV[-1]
# 컬렉션: (ref, 이름, 한글, 첫 출시, 칼리버, 연 생산, 가격(만 원), 대기)
COLL = [("VR-1903", "Répétition 1903", "미닛 리피터", 1903, "V-19", 24, 90000, "48개월"),
        ("VR-1958", "Quantième Perpétuel", "퍼페추얼 캘린더", 1958, "V-58", 70, 28000, "36개월"),
        ("VR-1924", "Régulateur", "레귤레이터", 1924, "V-24", 1130, 1600, "14개월"),
        ("VR-1937", "Petite Seconde", "스몰 세컨드", 1937, "V-37", 1736, 2000, "18개월"),
        ("VR-1992", "Lune de Combe", "문페이즈", 1992, "V-92", 1240, 1500, "9개월")]
UNITS = sum(c[5] for c in COLL)
assert UNITS == 4200
COLL_REV = [c[5] * c[6] / 10000 for c in COLL]                 # 억 원
assert abs(sum(COLL_REV) - WATCH) < 1e-6
GC_UNITS, GC_REV = COLL[0][5] + COLL[1][5], COLL_REV[0] + COLL_REV[1]  # 94점, 412억
ASP = WATCH * 10000 / UNITS                                     # 만 원
CH = [("직영 부티크", 719), ("공인 판매점", 422), ("프라이빗 의뢰", 99)]
assert sum(v for _, v in CH) == REV[-1]
CH21 = [41, 52, 7]
ALLOC = [("제2 공방", "ATELIER II", 310), ("장인 아카데미", "ACADÉMIE", 120),
         ("아시아 살롱 3곳", "SALONS", 110), ("아카이브 복원 센터", "ARCHIVES", 80)]
ASK = sum(a[2] for a in ALLOC)
assert ASK == 620
STAKE = 0.12
POST = ASK / STAKE                                               # 5,167억
PLAN_YEARS = [2027, 2028, 2029, 2030, 2031]
PLAN_UNITS = [4500, 4900, 5300, 5700, 6000]
PLAN_REV = [1370, 1520, 1700, 1890, 2100]
CAGR_26_31 = (PLAN_REV[-1] / REV[-1]) ** (1 / 5) - 1            # 11.1%
PROC = [("I", "CONCEPTION", "설계·도면", 120, 14, "부품 312개를 손으로 그린 도면에서 시작한다. 1903년 원본 도면과 지금도 대조한다."),
        ("II", "FABRICATION", "부품 가공", 340, 52, "공과 해머, 톱니를 깎는다. 기계가 돕는 유일한 공정이지만 가장 오래 걸린다."),
        ("III", "DÉCORATION", "장식", 280, 38, "기요셰·앵글라주·페를라주. 케이스를 닫으면 보이지 않는 면까지 손으로 마감한다."),
        ("IV", "ASSEMBLAGE", "조립·조정", 260, 61, "소리 조율에만 40시간. 두 개의 공이 내는 음정을 장인이 귀로 맞춘다."),
        ("V", "CONTRÔLE", "검수·인증", 100, 21, "21일 동안 다섯 자세로 오차를 기록하고, 제작 원장에 번호와 이름을 남긴다.")]
HOURS = sum(p[3] for p in PROC)
ARTISANS = sum(p[4] for p in PROC)
assert HOURS == 1100 and ARTISANS == 186
GEN = [("I", "Émile Vérange", "에밀 베랑주", "1864–1931", 1891, 1923, "Répétition No.1(1903) — 첫 미닛 리피터"),
       ("II", "Louis Vérange", "루이 베랑주", "1893–1967", 1923, 1958, "Régulateur(1924)·Petite Seconde(1937)"),
       ("III", "Hélène Vérange", "엘렌 베랑주", "1926–2011", 1958, 1989, "기요셰 아틀리에, 쿼츠 위기에도 해고 0명"),
       ("IV", "Marc Vérange", "마르크 베랑주", "1952–", 1989, 2016, "그랑 컴플리케이션 재개, Lune de Combe(1992)"),
       ("V", "Claire Vérange", "클레르 베랑주", "1984–", 2016, 2026, "아시아 살롱과 제2 공방 계획(2027–)")]
assert sum(g[5] - g[4] for g in GEN) == 135
PROD_Y = list(range(1891, 2027, 5))
PROD = [40, 120, 260, 410, 620, 380, 700, 980, 640, 820, 310, 900, 1450, 2100, 2900, 3600, 4100,
        2300, 900, 520, 780, 1250, 1900, 2600, 3100, 3400, 3700, 4200]
assert len(PROD) == len(PROD_Y) == 28
PEAK, LOW = PROD[PROD_Y.index(1971)], PROD[PROD_Y.index(1986)]
DROP = 1 - LOW / PEAK                                            # 87%
LOTS = [(1903, 41.0), (1908, 18.5), (1912, 22.0), (1921, 14.2), (1926, 16.8), (1934, 11.5), (1937, 12.9),
        (1948, 9.4), (1953, 8.1), (1958, 10.6), (1964, 6.2), (1969, 5.4), (1972, 4.1), (1978, 7.9),
        (1981, 9.2), (1984, 8.4), (1993, 3.1), (1999, 2.6), (2004, 2.2), (2010, 1.7)]
avg = lambda a, b: sum(m for y, m in LOTS if a <= y <= b) / len([1 for y, m in LOTS if a <= y <= b])
AV_CRISIS, AV_PRE, AV_POST = avg(1976, 1986), avg(1964, 1972), avg(1993, 2004)
ff = lambda v: f"{v:.1f}"

# ════════════════════════════════════════════════════════════════════
# 01 표지 — 거대 기요셰 로제트 + 인장 메달리온(포스터)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes="[레이아웃 01 Couverture · 표지] 제목·부제는 메달리온 안의 플레이스홀더입니다(제목 줄당 11자 이내, 두 줄). "
                         "뒤의 기요셰 로제트와 원형 각인 글자는 도형 묶음이므로 하우스 이름을 바꾸면 각인 글자 띠(SEAL-LETTER)를 같은 방식으로 다시 배치하세요. "
                         "네 모서리 라벨은 문서 등급·연도를 적는 자리입니다.")
transition(s)
CY0 = H / 2
rosette(s, CXS, CY0, 4.75, "cover", alpha=0.85, ring_alpha=1.0)
seal(s, CXS, CY0, 2.45, "MAISON VÉRANGE  ·  COMBE-AURINE", "DEPUIS 1891", S(F_CAPS, 9.5, INK, spc=2.4), inner=None)
ring(s, CXS, CY0, 2.45 * 0.80, GOLD, 0.5)
T(s, CXS - 1.3, 2.3, 2.6, 0.2, P("ARCHIVES  ·  N° 135", S(F_CAP, 7.5, MUT, spc=2.4), a="c"), wrap=False, check=False)
line(s, CXS - 0.25, 2.6, CXS + 0.25, 2.6, GOLD, 0.75)
diamond(s, CXS, 3.82, 0.07)
T(s, CXS - 1.3, 4.68, 2.6, 0.2, P("SÉOUL  ·  DÉCEMBRE MMXXVI", S(F_CAP, 7.5, MUT, spc=2.0), a="c"), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, PP("135년의 아카이브,\n다음 세기를 위한 제안", S(F_H, 24, INK, spc=-0.4), a="c", f=1.07))
_check_fit(PP("135년의 아카이브,\n다음 세기를 위한 제안", S(F_H, 24, INK, spc=-0.4), a="c", f=1.07), 3.7, 0.92, label="cover")
fill_tf(s.placeholders[1].text_frame, PP("메종 베랑주 헤리티지 아카이브\n2027–2031 파트너 프레젠테이션", S(F_B, 10.5, INK2), a="c", f=1.27))
for ph in list(s.placeholders):
    to_front(ph)
cst = S(F_CAPS, 7.5, INK, spc=2.4)
T(s, 0.72, 0.6, 3.5, 0.2, P("MAISON VÉRANGE", cst), wrap=False, check=False)
T(s, W - 4.22, 0.6, 3.5, 0.2, P("ÉTABLIE EN 1891", cst, a="r"), wrap=False, check=False)
T(s, 0.72, H - 0.8, 3.5, 0.2, P("CONFIDENTIEL", S(F_CAP, 7.5, MUT, spc=2.4)), wrap=False, check=False)
T(s, W - 4.22, H - 0.8, 3.5, 0.2, P("MMXXVI", S(F_CAP, 7.5, MUT, spc=2.4), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 연도가 장 번호인 연대기형 목차
# ════════════════════════════════════════════════════════════════════
s = page("네 개의 연도로 읽는 메종 베랑주", "TABLE DES MATIÈRES",
         notes="[레이아웃 02 Chronique · 목차] 장 번호 대신 그 장을 대표하는 연도를 쓰는 연대기 목차입니다. "
               "연도·장 이름·포함 페이지·쪽 번호를 실제 덱에 맞게 고치고, 점선 리더는 제목 끝에서 쪽 번호 앞까지 길이를 맞추세요. 마지막(제안) 장의 연도만 골드입니다.")
chaps = [("1891", "I", "L'ORIGINE", "기원 — 한 골짜기의 공방", "135년 · 연대기 · 135년의 생산 · 다섯 세대", "04 – 07"),
         ("1958", "II", "LE MÉTIER", "손 — 1,100시간의 기술", "공정 · 창립자의 문장 · 컬렉션 원장", "09 – 11"),
         ("2026", "III", "LA MAISON", "오늘 — 숫자로 본 메종", "매출 · 판매 채널 · 경매 기록", "13 – 15"),
         ("2031", "IV", "LE SIÈCLE SUIVANT", "다음 세기 — 파트너 제안", "지킬 것과 바꿀 것 · 로드맵 · 투자 제안", "17 – 19")]
y0, rh = 2.3, 0.98
X0, X1 = 1.55, 11.78
line(s, X0, y0, X1, y0, GOLD, 0.5)
for i, (yr, ro, fr, ko, items, pg) in enumerate(chaps):
    y = y0 + i * rh
    last = i == 3
    T(s, X0, base_top(y + 0.72, 50), 2.3, 1.0, P(yr, S(F_NUM, 50, GOLD if last else INK, spc=-1), a="r", lsp=60),
      wrap=False, check=False)
    line(s, 4.15, y + 0.16, 4.15, y + rh - 0.16, GOLD, 0.5)
    T(s, 4.42, y + 0.13, 5, 0.2, P(f"CHAPITRE {ro}  ·  {fr}", LBL), wrap=False, check=False)
    tst = S(F_H, 18, INK, spc=-0.3)
    T(s, 4.42, y + 0.33, 5.6, 0.36, PP(ko, tst, f=1.05), check=False)
    T(s, 4.42, y + 0.68, 5.6, 0.22, PP(items, SMALL, f=1.1), check=False)
    tw = text_fit_w([P(ko, tst)])
    line(s, 4.42 + tw + 0.18, y + 0.56, 10.6, y + 0.56, MUT, 0.75, dash="dot")
    T(s, 10.7, y + 0.42, 1.08, 0.26, P(pg, S(F_BM, 12, INK), a="r"), wrap=False, check=False)
    line(s, X0, y + rh, X1, y + rh, RULE if not last else GOLD, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 간지 I — 1891
# ════════════════════════════════════════════════════════════════════
chapter("I", "L'ORIGINE", "1891", "한 골짜기의 공방",
        "1891년 콩브오린 골짜기 농가 2층에서 장인 세 명으로 시작했다. 공방은 그 뒤 한 번도 골짜기를 떠나지 않았다.", "04 – 07",
        notes="[레이아웃 03 Chapitre · 간지] 다크 세피아 바탕은 레이아웃에 설정돼 있습니다. 장 제목·소개는 플레이스홀더, "
              "아래로 잘려 나가는 거대 연도(CHAPTER-YEAR)는 골드 헤어라인 외곽선 글자입니다 — 숫자만 바꾸세요. 떠오르는 기요셰 로제트는 그대로 둡니다.")

# ════════════════════════════════════════════════════════════════════
# 04 큰 숫자 — 135 (쇼피스)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[레이아웃 04 Plein · 큰 숫자] 300pt 올드스타일 숫자 하나와 9pt 캡션의 극단적 대비가 이 원형의 핵심입니다. "
                          "숫자 뒤의 가로 기요셰 리본은 지폐 테두리 문법의 모티프 변주이므로 숫자 높이에 맞춰 함께 옮기세요. 아래 한 문장과 사실 줄은 근거를 짧게 적는 자리입니다.")
transition(s)
kicker(s, "CHAPITRE I  ·  L'ORIGINE", rule=True)
NB, NS = 4.62, 300
l_, t_, r_, b_ = ink("135", F_NUM, NS)
nw = r_ - l_
nx = CXS - nw / 2 - l_
SK = (nx + l_ - 0.18, nx + r_ + 0.18)
RCY = NB - 0.514 * NS / 72 / 2
ribbon(s, 0.385, W - 0.385, RCY, 0.36, 0.95, 6, alpha=0.7, skip=SK)
ribbon(s, 0.385, W - 0.385, RCY, 0.20, 0.475, 4, alpha=0.5, skip=SK)
for dy in (-0.47, 0.47):
    line(s, 0.385, RCY + dy, SK[0], RCY + dy, GOLD, 0.5)
    line(s, SK[1], RCY + dy, W - 0.385, RCY + dy, GOLD, 0.5)
T(s, nx - 0.2, base_top(NB, NS), nw + 1.2, 4.6, P("135", S(F_NUM, NS, INK, spc=-6), lsp=NS * 1.2), wrap=False, check=False,
  name="BIG-NUMBER")
T(s, nx + r_ + 0.05, NB - 2.05, 2.4, 0.5, [P("ANNÉES", S(F_CAPS, 9, INK, spc=2.6)), P("À COMBE-AURINE", S(F_CAP, 7.5, MUT, spc=2.0))],
  check=False)
T(s, nx + r_ + 0.05, NB - 1.5, 2.4, 0.3, P("1891 — 2026", S(F_BM, 11, GOLD)), wrap=False, check=False)
T(s, CXS - 5, 5.82, 10, 0.4, PP("135년 동안 공방은 한 번도 골짜기를 떠나지 않았다.", S(F_H, 20, INK, spc=-0.3), a="c", f=1.1))
fs = S(F_CAP, 8, INK2, spc=1.6)
dm = ("   ◆   ", S(F_CAP, 7, GOLD))
T(s, CXS - 5.5, 6.32, 11, 0.22, P([("다섯 세대", fs), dm, (f"장인 {ARTISANS}명 · 평균 근속 19년", fs), dm,
                                    ("제작 원장 64,000쪽", fs), dm, ("1971년의 정점을 2026년에 넘다", fs)], a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 05 연대기 타임라인 — 비례 연도 축
# ════════════════════════════════════════════════════════════════════
s = page("135년의 연대기 — 다섯 번의 승계와 한 번의 위기를 같은 골짜기에서 지나왔다", "CHAPITRE I  ·  CHRONIQUE",
         notes="[레이아웃 02 Chronique · 연대기] 축은 연도에 비례합니다(1년 = 0.0802in). 사건을 옮길 때는 x = 1.25 + (연도 − 1891) × 0.0802로 계산하고, "
               "라벨은 위 두 단·아래 두 단에 번갈아 두어 겹치지 않게 하세요. 골드 채움 마커는 '현재' 한 점에만 씁니다.",
         note="연대·인원은 메종 베랑주 제작 원장(1891–2026) 기준. 2026년 생산량은 11월 실적과 12월 계획을 더한 잠정치(2026E).",
         src="메종 베랑주 아카이브, 「제작 원장」 1–64권")
AX, AX0, AX1 = 4.15, 1.25, 12.08
xy = lambda yr: AX0 + (yr - 1891) * (AX1 - AX0) / 135
eras = [(1891, 1914, "FONDATION"), (1914, 1946, "DEUX GUERRES"), (1946, 1975, "ÂGE D'OR"),
        (1975, 1989, "QUARTZ"), (1989, 2026, "RENAISSANCE")]
for k, (a, b, nm) in enumerate(eras):
    box(s, xy(a), AX + 0.06, xy(b) - xy(a), 0.2, fill=SHADE if nm == "QUARTZ" else (SUR if k % 2 == 0 else BG),
        paras=P(nm, S(F_CAP, 7, INK2 if nm == "QUARTZ" else MUT, spc=1.4), a="c"), inset=0.02, inset_tb=0, check=False)
line(s, AX0, AX, AX1, AX, INK, 0.75)
for yr in range(1900, 2026, 10):
    line(s, xy(yr), AX - 0.05, xy(yr), AX, INK, 0.5)
line(s, xy(1976), AX, xy(1986), AX, INK, 3.0)
LEV = {"A1": 2.24, "A2": 3.16, "B1": 4.56, "B2": 5.44}
evs = [(1891, "B1", "l", "창립", "에밀 베랑주, 농가 2층 공방 · 장인 3명"),
       (1903, "A1", "l", "Répétition No.1", "첫 미닛 리피터 완성 — 지금도 VR-1903으로 제작"),
       (1923, "A2", "l", "2대 루이 승계", "이듬해 레귤레이터 출시, 제1공방 증축"),
       (1958, "B1", "l", "3대 엘렌 승계", "기요셰 아틀리에 개설, 퍼페추얼 캘린더"),
       (1971, "A1", "l", f"연 {N(PEAK)}점", "20세기의 생산 정점"),
       (1986, "B2", "l", "쿼츠 위기", f"생산 {DROP*100:.0f}% 감소에도 장인 해고 0명"),
       (1989, "A2", "l", "4대 마르크 승계", "그랑 컴플리케이션 생산 재개"),
       (2016, "B1", "r", "5대 클레르 승계", "아시아 살롱·제2 공방 계획 착수"),
       (2026, "A1", "r", f"연 {N(PROD[-1])}점 · 135주년", "1971년의 정점을 55년 만에 넘다")]
LW = 1.86
for yr, lev, al, head, desc in evs:
    lx = xy(yr)
    ly = LEV[lev]
    cur = yr == 2026
    above = lev.startswith("A")
    if above:
        line(s, lx, ly + 0.02, lx, AX - 0.06, GOLD if cur else INK2, 0.5)
    else:
        line(s, lx, AX + 0.06, lx, ly + 0.8, INK2, 0.5)
    ring(s, lx, AX, 0.05, GOLD, 0.75, fill=GOLD if cur else BG)
    bx = lx + 0.08 if al == "l" else lx - 0.08 - LW
    ylab = "1976–86" if yr == 1986 else str(yr)
    T(s, bx, ly, LW, 0.3, PP(ylab, S(F_NUM, 15, GOLD if cur else INK, spc=-0.2), a=al, f=1.0), check=False)
    T(s, bx, ly + 0.3, LW, 0.2, PP(head, S(F_BM, 9.5, INK), a=al, f=1.1))
    T(s, bx, ly + 0.5, LW, 0.34, PP(desc, S(F_B, 8, MUT), a=al, f=1.22))

# ════════════════════════════════════════════════════════════════════
# 06 히어로 라인 차트 — 135년 생산량 (다크, 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = dark(notes="[레이아웃 04 Plein · 히어로 차트] 네이티브 라인 차트(우클릭 > 데이터 편집)이며 플롯 영역이 수동 레이아웃으로 고정돼 있습니다. "
               "시대 경계선·주석·끝점 인장은 도형이라 값을 바꾸면 x = 0.95 + i × 10.17/27, y = 2.698 + 2.754 × (1 − 값/4500)로 다시 옮기세요. 골드는 선 하나와 끝점 하나에만 씁니다.",
         kick="CHAPITRE I  ·  135 ANS DE PRODUCTION",
         title=f"2026년, 메종은 1971년의 정점을 55년 만에 넘는다")
T(s, CXS - 5, 1.58, 10, 0.26, PP(f"연간 생산량, 1891–2026E (점) — 쿼츠 위기의 바닥 {N(LOW)}점에서 {PROD[-1]/LOW:.0f}배",
                                S(F_BL, 11, DMUT), a="c", f=1.1), check=False)
cd = CategoryChartData()
cd.categories = [str(y) for y in PROD_Y]
cd.add_series("연간 생산량(점)", PROD, number_format="#,##0")
GX, GY, GW, GH = 0.95, 2.05, 11.43, 4.05
PL = (0.0, 0.16, 0.89, 0.68)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(GX), E(GY), E(GW), E(GH), cd)
ch = gf.chart
chart_base(ch, 8, DMUT, face=F_B, plot_layout=PL)
VMAX = 4500
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, DMUT, 8, line=GOLD, lw=0.5, face=F_B)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
ser = ch.plots[0].series[0]
ser.smooth = False
ser.format.line.color.rgb = rgb(GOLD)
ser.format.line.width = Pt(1.5)
ser.marker.style = XL_MARKER_STYLE.NONE
va = ch._chartSpace.find(".//" + qn("c:valAx"))
cr = va.find(qn("c:crosses"))
if cr is None:
    cr = va.find(qn("c:crossAx"))
cb = etree.Element(qn("c:crossBetween"))
cb.set("val", "midCat")
cr.addnext(cb)
chart_fonts(ch, ea="Noto Serif KR", latin="Spectral")
PX, PY, PWd, PHd = GX + PL[0] * GW, GY + PL[1] * GH, PL[2] * GW, PL[3] * GH
BASE = PY + PHd
px = lambda i: PX + i * PWd / 27
pxy = lambda yr: PX + (yr - 1891) / 5 * PWd / 27
py = lambda v: PY + PHd * (1 - v / VMAX)
for a, b, nm in eras:
    if a > 1891:
        l_ = line(s, pxy(a), PY - 0.42, pxy(a), BASE, DRULE, 0.5)
    T(s, pxy(a), PY - 0.47, pxy(b) - pxy(a), 0.18, P(nm, S(F_CAP, 7, GOLDT if nm == "QUARTZ" else DMUT, spc=1.6), a="c"),
      wrap=False, check=False)
for yr in (1891, 1911, 1931, 1951, 1971, 1991, 2011):
    T(s, pxy(yr) - 0.4, BASE + 0.07, 0.8, 0.18, P(str(yr), S(F_B, 8, DMUT), a="c"), wrap=False, check=False)
T(s, px(27) - 0.4, BASE + 0.07, 0.8, 0.18, P("2026E", S(F_B, 8, GOLDT), a="c"), wrap=False, check=False)
for g in GEN:
    gx = pxy(g[4])
    line(s, gx, BASE + 0.32, gx, BASE + 0.44, GOLD, 0.75)
    T(s, gx + 0.06, BASE + 0.3, 1.6, 0.18, P([(g[0] + "  ", S(F_CAPS, 7.5, GOLDT, spc=1)), (f"{g[2].split()[0]} {g[4]}", S(F_B, 8, BG))]),
      wrap=False, check=False)
# 1971 정점
i71 = PROD_Y.index(1971)
ring(s, px(i71), py(PEAK), 0.06, GOLD, 0.75, fill=INK)
T(s, px(i71) - 2.06, py(PEAK) - 0.32, 1.92, 0.3, PP("1971", S(F_NUM, 15, BG), a="r", f=1.0), check=False)
T(s, px(i71) - 2.06, py(PEAK) - 0.04, 1.92, 0.2, PP(f"{N(PEAK)}점 · 20세기의 정점", S(F_B, 8.5, DMUT), a="r", f=1.1), check=False)
# 1986 바닥
i86 = PROD_Y.index(1986)
ring(s, px(i86), py(LOW), 0.06, GOLD, 0.75, fill=INK)
LX86, LY86 = 7.46, 3.5
line(s, px(i86), py(LOW) - 0.07, px(i86), LY86 + 0.52, DRULE, 0.5)
T(s, LX86, LY86, 1.5, 0.3, PP(f"1986", S(F_NUM, 15, BG), f=1.0), check=False)
T(s, LX86, LY86 + 0.28, 1.5, 0.2, PP(f"{N(LOW)}점 · 정점 대비 −{DROP*100:.0f}%", S(F_B, 8.5, DMUT), f=1.1), check=False)
# 2026 끝점 — 인장
ex, ey = px(27), py(PROD[-1])
box(s, ex - 0.3, ey - 0.3, 0.6, 0.6, fill=INK, shape="oval")
rosette(s, ex, ey, 0.3, "mini", alpha=0.85, ring_alpha=1.0, bgc=INK)
box(s, ex - 0.05, ey - 0.05, 0.1, 0.1, fill=GOLD, shape="oval")
T(s, ex + 0.38, ey - 0.62, 1.2, 0.2, P("2026E", S(F_CAPS, 8, GOLDT, spc=1.6)), wrap=False, check=False)
T(s, ex + 0.36, ey - 0.42, 1.3, 0.5, P([(N(PROD[-1]), S(F_NUM, 28, BG, spc=-0.5)), ("점", S(F_B, 10, DMUT))]), wrap=False, check=False)
T(s, ex + 0.38, ey + 0.1, 1.1, 0.4, PP("1971년 이후\n처음 넘은 기록", S(F_B, 8, DMUT), f=1.2), check=False)
source(s, note="5년 간격 표본(1891, 1896 … 2021, 2026E). 2026E는 11월 실적 + 12월 계획. 로마 숫자는 대표의 세대.",
       src="메종 베랑주 「제작 원장」", dark=True, y=6.42)

# ════════════════════════════════════════════════════════════════════
# 07 가계도 — 중앙 축 = 승계선
# ════════════════════════════════════════════════════════════════════
s = page("다섯 세대, 한 줄의 승계 — 가업은 매번 새 대표작과 함께 다음 세대로 넘어갔다", "CHAPITRE I  ·  LA LIGNÉE",
         notes="[레이아웃 02 Chronique · 가계도] 화면 중앙 축이 곧 승계선입니다. 세대를 더하면 행 간격 0.66in를 유지하고, 맨 아래 재임 기간 띠는 길이가 연수에 비례하므로 "
               "합계(135년)를 맞춰 다시 나누세요. 현재 대표의 마커와 띠만 골드입니다.",
         note=f"재임 기간 합계 32 + 35 + 31 + 27 + 10 = 135년(2026년 기준). 방계는 본가와 지분 관계가 없는 독립 공방.",
         src="메종 베랑주 아카이브, 가문 기록부")
GY0, GP = 2.34, 0.66
line(s, CXS, GY0 + 0.05, CXS, GY0 + 4 * GP + 0.3, GOLD, 0.75)
T(s, 9.95, 2.2, 2.43, 0.2, P("BRANCHES COLLATÉRALES", LBL), wrap=False, check=False)
T(s, ML, 2.2, 2.0, 0.2, P("GÉNÉRATION", LBL), wrap=False, check=False)
branch = {1: ("Henri Vérange", "앙리 · 1897–1972", "1931년 케이스 공방 분가 — 지금도 케이스 독점 공급"),
          3: ("Anne Vérange", "안 · 1955–", "1994년부터 아카이브 관장 — 제작 원장 64,000쪽 정리")}
for i, (ro, nm, ko, life, a, b, deed) in enumerate(GEN):
    y = GY0 + i * GP
    cur = i == 4
    T(s, ML, y + 0.06, 0.8, 0.4, PP(ro, S(F_NUM, 20, GOLD if cur else INK), f=1.0), check=False)
    T(s, 2.6, y, 3.82, 0.32, PP(nm, S(F_H, 16, INK, spc=-0.2), a="r", f=1.0), check=False)
    T(s, 2.6, y + 0.31, 3.82, 0.2, PP(f"{ko} · {life}", S(F_B, 8.5, MUT), a="r", f=1.1), check=False)
    diamond(s, CXS, y + 0.2, 0.15, fill=GOLD if cur else BG, line=GOLD)
    ten = f"{a} – {'현재' if cur else b}"
    T(s, 6.93, y + 0.01, 2.9, 0.28, P([(ten, S(F_BM, 12, INK)), (f"   {b - a}년" + ("째" if cur else ""), S(F_B, 8.5, MUT))]),
      wrap=False, check=False)
    T(s, 6.93, y + 0.31, 2.95, 0.36, PP(deed, S(F_B, 8.5, INK2), f=1.2))
    if i in branch:
        bn, bk, bd = branch[i]
        line(s, 9.72, y + 0.2, 9.9, y + 0.2, MUT, 0.75, dash="dot")
        T(s, 9.98, y + 0.0, 2.4, 0.26, PP(bn, S(F_H, 12, INK2), f=1.0), check=False)
        T(s, 9.98, y + 0.24, 2.4, 0.52, PP(f"{bk}\n{bd}", S(F_B, 8, MUT), f=1.2))
# 재임 기간 비례 띠
SY = 5.98
xx = ML
for i, g in enumerate(GEN):
    yrs = g[5] - g[4]
    w = CW * yrs / 135
    cur = i == 4
    box(s, xx, SY, w - 0.04, 0.06, fill=GOLD if cur else NEU)
    T(s, xx, SY - 0.22, max(w, 0.9), 0.18, P([(g[0] + "  ", S(F_CAPS, 7.5, GOLD if cur else INK, spc=1)), (f"{yrs}년", S(F_B, 8, MUT))]),
      wrap=False, check=False)
    xx += w

# ════════════════════════════════════════════════════════════════════
# 08 간지 II — 1958
# ════════════════════════════════════════════════════════════════════
chapter("II", "LE MÉTIER", "1958", "1,100시간의 기술",
        f"그랑 컴플리케이션 한 점은 다섯 공정을 {N(HOURS)}시간 동안 거친다. 그중 4분의 1은 오직 장식에 쓴다.", "09 – 11",
        notes="[레이아웃 03 Chapitre · 간지] 간지 I과 같은 원형입니다. 연도는 그 장을 대표하는 해(엘렌 베랑주가 기요셰 아틀리에를 연 1958년)로 바꾸고, "
              "소개 문장은 두 줄 안에서 수치 하나를 담으세요.")

# ════════════════════════════════════════════════════════════════════
# 09 공정 — 시간 비례 띠 → 같은 폭 단
# ════════════════════════════════════════════════════════════════════
s = page(f"미닛 리피터 한 점에 {N(HOURS)}시간 — 그중 280시간은 케이스를 닫으면 보이지 않는 장식에 쓴다", "CHAPITRE II  ·  LE MÉTIER",
         notes="[레이아웃 02 Chronique · 공정] 위 띠는 공정 시간에 비례하고 아래 다섯 단은 같은 폭입니다. 시간을 바꾸면 띠 길이(전체 11.43in × 시간/총시간)와 "
               "사선 연결선의 위쪽 끝을 함께 옮기세요. 번호는 원 배지가 아니라 로마 숫자 활자로 씁니다. 하우스의 시그니처 공정 하나만 골드입니다.",
         note=f"미닛 리피터 Répétition 1903 1점 기준 평균 작업 시간(2024–2026). 장인 수는 공정별 전담 인원, 합계 {ARTISANS}명.",
         src="메종 베랑주 공방 작업 기록")
BY = 2.72
BANDW = CW - 1.5
xx = ML
segs = []
for ro, fr, ko, h, n, desc in PROC:
    w = BANDW * h / HOURS
    key = fr == "DÉCORATION"
    box(s, xx, BY, w - 0.04, 0.09, fill=GOLD if key else NEU)
    T(s, xx, BY - 0.27, w, 0.2, P([(ro + "  ", S(F_CAPS, 8, GOLD if key else INK, spc=1)), (f"{h}h", S(F_B, 8.5, MUT))]),
      wrap=False, check=False)
    segs.append((xx, xx + w - 0.04))
    xx += w
T(s, MR - 1.4, BY - 0.15, 1.4, 0.3, P([(N(HOURS), S(F_NUM, 15, INK)), ("  시간 · 1점", S(F_B, 8.5, MUT))], a="r"), wrap=False, check=False)
CWD = (CW - 4 * 0.25) / 5
for i, (ro, fr, ko, h, n, desc) in enumerate(PROC):
    key = fr == "DÉCORATION"
    cx0 = ML + i * (CWD + 0.25)
    sx0, sx1 = segs[i]
    line(s, sx0, BY + 0.14, cx0, 3.5, GOLD if key else RULE, 0.5)
    line(s, sx1, BY + 0.14, cx0 + CWD, 3.5, GOLD if key else RULE, 0.5)
    line(s, cx0, 3.56, cx0 + CWD, 3.56, GOLD if key else INK, 0.75)
    T(s, cx0, 3.68, CWD, 0.2, P(f"{ro}  ·  {fr}", S(F_CAPS, 7.5, GOLD if key else MUT, spc=1.6)), wrap=False, check=False)
    T(s, cx0, 3.92, CWD, 0.36, PP(ko, S(F_H, 17, INK, spc=-0.3), f=1.0), check=False)
    T(s, cx0, 4.36, CWD, 0.5, P([(str(h), S(F_NUM, 30, GOLD if key else INK, spc=-0.5)), ("  시간", S(F_B, 9.5, MUT))]),
      wrap=False, check=False)
    T(s, cx0, 4.92, CWD, 0.2, PP(f"장인 {n}명 · 전체 시간의 {h / HOURS * 100:.1f}%", S(F_BM, 8.5, INK2), f=1.1), check=False)
    T(s, cx0, 5.2, CWD, 0.9, PP(desc, S(F_B, 9.5, INK2), f=1.35))

# ════════════════════════════════════════════════════════════════════
# 10 창립자의 문장 — 다크 인용(쇼피스)
# ════════════════════════════════════════════════════════════════════
s = dark(notes="[레이아웃 04 Plein · 인용] 덱에 한 번만 쓰는 인용 원형입니다. 외곽선 따옴표는 골드 헤어라인 글자, 인용문은 두 줄 이내로 줄이세요. "
               "원문(프랑스어)과 출처를 반드시 함께 적고, 아래에서 떠오르는 로제트는 모티프 변주이므로 크기만 조정합니다.")
rosette(s, CXS, 8.35, 3.05, "full", alpha=0.5, ring_alpha=0.75, bgc=INK)
qs = 280
_l, _t, _r, _b = ink("“", F_NUM, qs)
tb = T(s, CXS - 2, base_top(0.8 - _t, qs), 4, 4, P("“", S(F_NUM, qs, GOLD), a="c", lsp=qs * 1.2), wrap=False, check=False, name="QUOTE-MARK")
outline(tb, GOLD, 0.9, fill=INK)
T(s, CXS - 5.2, 2.5, 10.4, 1.2, PP("시간을 파는 것이 아니라,\n시간을 견디는 물건을 만든다.", S(F_HL, 32, BG, spc=-0.8), a="c", f=1.12))
T(s, CXS - 5, 3.86, 10, 0.26, PP("« Nous ne vendons pas le temps ; nous faisons ce qui lui résiste. »", S(F_BL, 12.5, DMUT), a="c", f=1.1))
line(s, CXS - 0.3, 4.42, CXS + 0.3, 4.42, GOLD, 0.75)
T(s, CXS - 3, 4.55, 6, 0.2, P("ÉMILE VÉRANGE  ·  FONDATEUR", S(F_CAPS, 8.5, GOLDT, spc=2.6), a="c"), wrap=False, check=False)
T(s, CXS - 3, 4.8, 6, 0.2, PP("1891년 공방 일지 첫 장", S(F_B, 9, DMUT), a="c", f=1.1), check=False)

# ════════════════════════════════════════════════════════════════════
# 11 컬렉션 원장 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = page(f"다섯 컬렉션, 연 {N(UNITS)}점 — 생산의 2%인 그랑 컴플리케이션 {GC_UNITS}점이 시계 매출의 37%를 낸다", "CHAPITRE II  ·  REGISTRE DES COLLECTIONS",
         notes="[레이아웃 02 Chronique · 원장 표] 네이티브 표입니다(셀 텍스트만 교체). 숫자는 오른쪽 정렬, 컬렉션 이름은 Playfair + 한글 부제 두 줄. "
               "그랑 컴플리케이션 행은 샴페인 면으로 묶었고, 합계 행 위는 이중 룰입니다. 표 아래 골드 마름모 줄이 표의 결론 한 줄입니다.",
         note=f"2026E 기준. 가격은 출고가(부가세 포함). 시계 매출 {N(WATCH)}억 원 + 헤리티지 서비스(복원·수리) {SERVICE}억 원 = 총매출 {N(REV[-1])}억 원(p.13).",
         src="메종 베랑주 경영계획 2026, 생산 계획표")
cw = [0.95, 2.75, 0.85, 1.0, 1.1, 1.3, 1.25, 1.1, 1.13]
rhs = [0.42] + [0.56] * 5 + [0.48]
tb = Table(s, ML, 2.25, cw, rhs, name="REGISTER")
heads = ["RÉF.", "컬렉션", "첫 출시", "칼리버", "연 생산(점)", "가격(만 원)", "매출(억 원)", "시계 매출 비중", "대기 기간"]
for c, hd in enumerate(heads):
    tb.cell(0, c, P(hd, S(F_CAP, 7.5, MUT, spc=1.2), a="r" if c >= 4 and c <= 7 else "l"), anchor="b", mb=0.06, check=False)
    tb.border(0, c, "B", GOLD, 0.75)
for r, (ref, nm, ko, yr, cal, u, pr, wait) in enumerate(COLL, start=1):
    rv = COLL_REV[r - 1]
    gc = r <= 2
    num = S(F_B, 12, INK)
    tb.cell(r, 0, P(ref, S(F_CAP, 8, MUT, spc=1.0)), check=False)
    tb.cell(r, 1, [PP(nm, S(F_H, 12.5, INK, spc=-0.2), f=1.0), PP(ko, S(F_B, 8, MUT), f=1.1)], check=False)
    tb.cell(r, 2, P(str(yr), num), check=False)
    tb.cell(r, 3, P("Cal. " + cal, S(F_B, 10, INK2)), check=False)
    tb.cell(r, 4, P(N(u), num, a="r"), check=False)
    tb.cell(r, 5, P(N(pr), num, a="r"), check=False)
    tb.cell(r, 6, P(f"{rv:,.1f}", num, a="r"), check=False)
    tb.cell(r, 7, P(f"{rv / WATCH * 100:.1f}%", num, a="r"), check=False)
    tb.cell(r, 8, P(wait, S(F_B, 10.5, INK2)), check=False)
    for c in range(9):
        tb.border(r, c, "B", RULE, 0.5)
        if gc:
            tb.fill(r, c, SUR)
last = len(rhs) - 1
tot = [("합계", S(F_CAPS, 8, INK, spc=1.2)), ("5개 컬렉션 · 시계 매출", S(F_BM, 10, INK)), ("", SMALL), ("", SMALL),
       (N(UNITS), S(F_BS, 12, INK)), (f"평균 {N(ASP)}", S(F_B, 10.5, INK2)), (f"{WATCH:,.1f}", S(F_BS, 12, INK)),
       ("100.0%", S(F_BS, 12, INK)), ("", SMALL)]
for c, (t_, st_) in enumerate(tot):
    tb.cell(last, c, P(t_, st_, a="r" if 4 <= c <= 7 else "l"), check=False)
    tb.border(last, c, "T", INK, 0.75)
tb.finalize()
yt = 2.25 + sum(rhs[:-1])
line(s, ML, yt - 0.04, MR, yt - 0.04, INK, 0.5)
diamond(s, ML + 0.06, 6.11, 0.09)
T(s, ML + 0.2, 6.01, 10, 0.22, P([("그랑 컴플리케이션 2종  ", S(F_CAPS, 8, GOLD, spc=1.2)),
                                  (f"생산 {GC_UNITS}점(전체의 {GC_UNITS / UNITS * 100:.1f}%) · 매출 {GC_REV:,.0f}억 원(시계 매출의 {GC_REV / WATCH * 100:.1f}%)",
                                   S(F_BM, 9.5, INK))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 12 간지 III — 2026
# ════════════════════════════════════════════════════════════════════
chapter("III", "LA MAISON", "2026", "숫자로 본 메종",
        f"2026년 매출 {N(REV[-1])}억 원, 생산 {N(UNITS)}점. 2019년 이후 연평균 {CAGR_19_26*100:.1f}%씩 자랐고 직영 비중은 58%가 됐다.", "13 – 15",
        notes="[레이아웃 03 Chapitre · 간지] 세 번째 장 간지입니다. 소개 문장의 수치(매출·생산·성장률·직영 비중)는 13–15쪽 차트 값과 같아야 합니다.")

# ════════════════════════════════════════════════════════════════════
# 13 매출 — 가는 막대(네이티브) + 읽는 법
# ════════════════════════════════════════════════════════════════════
s = page(f"매출은 7년 만에 두 배가 됐다 — 2019년 {REV[0]}억 원에서 2026년 {N(REV[-1])}억 원, 연평균 {CAGR_19_26*100:.1f}%",
         "CHAPITRE III  ·  CHIFFRE D'AFFAIRES",
         notes="[레이아웃 02 Chronique · 막대 + 읽는 법] 네이티브 막대 차트(데이터 편집 가능), 막대:간격 = 2:3(gap 150). 강조 막대 1개만 골드, 나머지는 연한 세피아. "
               "연평균 브래킷과 전년 대비 줄은 도형이므로 값을 바꾸면 함께 고치세요. 오른쪽 '읽는 법'은 숫자 근거 세 줄입니다.",
         note="연결 총매출, 부가세 제외. 2026E는 11월 실적 + 12월 계획. 연평균 = (2026E ÷ 2019)^(1/7) − 1.",
         src="메종 베랑주 재무제표(2019–2025), 경영계획(2026)")
cd = CategoryChartData()
cd.categories = REV_YEARS
cd.add_series("총매출(억 원)", REV, number_format="#,##0")
CX_, CY_, CW_, CH_ = ML, 2.2, 7.9, 3.95
PL = (0.03, 0.17, 0.94, 0.70)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX_), E(CY_), E(CW_), E(CH_), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face=F_B, plot_layout=PL)
VM = 1400
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VM, 0
axis_style(ch.category_axis, MUT, 9, line=GOLD, lw=0.5, face=F_B)
pl = ch.plots[0]
pl.gap_width = 150
ser = pl.series[0]
fill_of(ser.format, NEU)
fill_of(ser.points[7].format, GOLD)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = "#,##0", False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(11), rgb(INK)
pdl = ser.points[7].data_label
pdl.font.size, pdl.font.color.rgb = Pt(13), rgb(GOLD)
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch, ea="Noto Serif KR", latin="Spectral")
cc, bw_, vy, (BX, BY_, BW, BH) = bar_geom(CX_, CY_, CW_, CH_, PL, 8, 150, VM)
BASE = BY_ + BH
yb = vy(REV[-1]) - 0.5
line(s, cc(0), yb, cc(7), yb, MUT, 0.5, dash="dash")
line(s, cc(0), yb, cc(0), vy(REV[0]) - 0.32, MUT, 0.5, dash="dash")
line(s, cc(7), yb, cc(7), vy(REV[-1]) - 0.32, MUT, 0.5, dash="dash")
lab = f"연평균 +{CAGR_19_26*100:.1f}%"
st_ = S(F_BS, 9.5, INK)
lw_ = text_fit_w([P(lab, st_)]) + 0.2
box(s, (cc(0) + cc(7)) / 2 - lw_ / 2, yb - 0.12, lw_, 0.24, fill=BG, paras=P(lab, st_, a="c"), inset=0.02, inset_tb=0, check=False)
T(s, BX - 0.02, BASE + 0.34, 1.0, 0.18, P("전년 대비", S(F_CAP, 7, MUT, spc=1.2)), wrap=False, check=False)
for i in range(1, 8):
    g = REV[i] / REV[i - 1] - 1
    T(s, cc(i) - 0.45, BASE + 0.33, 0.9, 0.2, P(f"{'+' if g > 0 else '−'}{abs(g)*100:.1f}%", S(F_B, 8.5, INK2 if g > 0 else INK), a="c"),
      wrap=False, check=False)
RX0, RW_ = 9.4, MR - 9.4
line(s, RX0, 2.3, RX0, 6.15, GOLD, 0.5)
T(s, RX0 + 0.25, 2.3, 3, 0.2, P("LIRE LE GRAPHIQUE  ·  읽는 법", LBL), wrap=False, check=False)
notes3 = [("2020", f"부티크 휴업으로 한 해 −{(1 - REV[1] / REV[0]) * 100:.1f}%. 장인 고용은 한 명도 줄이지 않았다."),
          ("2021–26", f"연평균 {CAGR_21_26*100:.1f}%. 직영 부티크 비중이 41%에서 58%로 오르며 성장을 이끌었다(p.14)."),
          ("2026E", f"시계 매출 {N(WATCH)}억 원 + 헤리티지 서비스 {SERVICE}억 원. 시계 평균 가격 {N(ASP)}만 원(p.11).")]
yy = 2.66
for k, (hd, tx) in enumerate(notes3):
    T(s, RX0 + 0.25, yy, 2.7, 0.3, PP(hd, S(F_NUM, 15, GOLD if k == 2 else INK), f=1.0), check=False)
    T(s, RX0 + 0.25, yy + 0.32, RW_ - 0.25, 0.62, PP(tx, S(F_B, 9.5, INK2), f=1.35))
    yy += 1.15
    if k < 2:
        line(s, RX0 + 0.25, yy - 0.15, MR, yy - 0.15, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 14 판매 채널 — 도넛 인장 + 기울기 차트 (샴페인 표면색 장)
# ════════════════════════════════════════════════════════════════════
s = page("직영 부티크가 매출의 58%를 맡는다 — 5년 사이 17%p 늘었다", "CHAPITRE III  ·  CANAUX",
         notes="[레이아웃 02 Chronique · 도넛 + 기울기] 도넛은 네이티브 차트(조각 3개 이하, 링 두께 반지름의 18%)이고, 둘레의 기요셰 고리가 인장 모티프입니다. "
               "가운데 숫자와 바깥 라벨은 도형이라 데이터를 바꾸면 함께 고치세요. 오른쪽 기울기 차트는 도형으로 그렸으며 y = 6.0 − 비중 × 0.0471in입니다.",
         note=f"총매출(2026E {N(REV[-1])}억 원) 기준 채널 비중. 직영 {CH[0][1]}억 · 공인 판매점 {CH[1][1]}억 · 프라이빗 의뢰 {CH[2][1]}억 원. 2021년 총매출 {REV[2]}억 원.",
         src="메종 베랑주 채널별 매출 집계", bgc=SUR)
DCX, DCY, DR = 3.75, 4.3, 1.42
rosette(s, DCX, DCY, 2.0, "donut", alpha=0.8, ring_alpha=1.0, bgc=SUR)
cd = CategoryChartData()
cd.categories = [c[0] for c in CH]
cd.add_series("채널 매출(억 원)", [c[1] for c in CH], number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX - DR), E(DCY - DR), E(2 * DR), E(2 * DR), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face=F_B, plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
dn.find(qn("c:holeSize")).set("val", "82")
dn.find(qn("c:firstSliceAng")).set("val", "0")
vc = dn.find(qn("c:varyColors"))
if vc is not None:
    vc.set("val", "1")
ser = ch.plots[0].series[0]
for i, col in enumerate((GOLD, NEU, MUT)):
    fill_of(ser.points[i].format, col, line=SUR, lw=1.5)
chart_fonts(ch, ea="Noto Serif KR", latin="Spectral")
T(s, DCX - 1.0, DCY - 0.62, 2.0, 0.9, P([("58", S(F_NUM, 54, GOLD, spc=-1)), ("%", S(F_NUM, 20, GOLD))], a="c"), wrap=False, check=False)
T(s, DCX - 1.0, DCY + 0.22, 2.0, 0.2, PP("직영 부티크", S(F_BM, 9, INK), a="c", f=1.1), check=False)
T(s, DCX - 1.0, DCY + 0.44, 2.0, 0.2, PP(f"{CH[0][1]}억 원", S(F_B, 9, MUT), a="c", f=1.1), check=False)
# 바깥 라벨
mid = lambda f0, f1: math.radians((f0 + f1) / 2 * 360)
ang_b = mid(0.58, 0.92)
px_, py_ = DCX + 1.3 * math.sin(ang_b), DCY - 1.3 * math.cos(ang_b)
line(s, px_, py_, 1.62, py_, INK2, 0.5)
T(s, ML, py_ - 0.42, 1.3, 0.3, PP("34.0%", S(F_NUM, 15, INK), f=1.0), check=False)
T(s, ML, py_ + 0.05, 1.3, 0.4, PP(f"공인 판매점\n{CH[1][1]}억 원", S(F_B, 8, MUT), f=1.2), check=False)
ang_c = mid(0.92, 1.0)
px_, py_ = DCX + 1.3 * math.sin(ang_c), DCY - 1.3 * math.cos(ang_c)
line(s, px_, py_, px_ - 0.25, 2.55, INK2, 0.5)
line(s, px_ - 0.25, 2.55, 2.2, 2.55, INK2, 0.5)
T(s, ML, 2.28, 1.3, 0.3, PP("8.0%", S(F_NUM, 15, INK), f=1.0), check=False)
T(s, ML, 2.62, 1.3, 0.4, PP(f"프라이빗 의뢰\n{CH[2][1]}억 원", S(F_B, 8, MUT), f=1.2), check=False)
# 기울기 차트
SX0, SX1 = 8.25, 11.05
sy = lambda v: 6.0 - v * 0.0471
T(s, 6.6, 2.24, 5.8, 0.2, P("채널 비중 변화, 2021 → 2026E  (%)", LBL), wrap=False, check=False)
for xx_, lab in ((SX0, "2021"), (SX1, "2026E")):
    line(s, xx_, 2.75, xx_, 6.0, RULE, 0.5)
    T(s, xx_ - 0.5, 2.5, 1.0, 0.2, P(lab, S(F_BM, 10, INK), a="c"), wrap=False, check=False)
for k, (nm, v26) in enumerate(CH):
    p26 = round(v26 / REV[-1] * 100)
    p21 = CH21[k]
    key = k == 0
    col = GOLD if key else INK2
    line(s, SX0, sy(p21), SX1, sy(p26), col, 1.5 if key else 0.75)
    for xx_, v in ((SX0, p21), (SX1, p26)):
        box(s, xx_ - 0.045, sy(v) - 0.045, 0.09, 0.09, fill=col, shape="oval")
    T(s, 6.55, sy(p21) - 0.13, SX0 - 0.15 - 6.55, 0.26, P([(nm + "   ", S(F_B, 9, MUT)), (f"{p21}%", S(F_NUM, 13, INK))], a="r"),
      wrap=False, check=False)
    d = p26 - p21
    T(s, SX1 + 0.15, sy(p26) - 0.15, 1.6, 0.3, P([(f"{p26}%", S(F_NUM, 15, GOLD if key else INK)),
                                                  (f"   {'+' if d >= 0 else '−'}{abs(d)}%p", S(F_B, 8.5, MUT))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 15 경매 기록 — 산점도(네이티브)
# ════════════════════════════════════════════════════════════════════
s = page(f"경매가 먼저 알아봤다 — 생산을 줄였던 1976–86년 제작분이 앞 세대보다 {AV_CRISIS / AV_PRE:.1f}배 높은 배수로 낙찰된다",
         "CHAPITRE III  ·  VENTES AUX ENCHÈRES",
         notes="[레이아웃 02 Chronique · 산점도] 네이티브 산점도 두 계열(일반 낙찰·쿼츠 위기 제작분). 강조 계열 하나만 골드입니다. "
               "쿼츠 위기 띠와 시기별 평균선은 도형 — x = 1.524 + (연도 − 1900) × 7.38/120, y = 2.36 + 3.36 × (1 − 배수/45)로 옮기세요.",
         note=f"2019–2025년 국제 경매 낙찰 {len(LOTS)}점. 배수 = 낙찰가 ÷ 출고 당시 가격(물가 조정, 2025년 기준). 평균은 단순 평균.",
         src="메종 베랑주 아카이브 경매 기록")
SXc, SYc, SWc, SHc = ML, 2.2, 8.2, 4.0
PL = (0.07, 0.04, 0.9, 0.84)
XPX, XPY, XPW, XPH = SXc + PL[0] * SWc, SYc + PL[1] * SHc, PL[2] * SWc, PL[3] * SHc
fx = lambda yr: XPX + (yr - 1900) / 120 * XPW
fy = lambda m: XPY + XPH * (1 - m / 45)
box(s, fx(1976), XPY, fx(1986) - fx(1976), XPH, fill=SHADE)
T(s, fx(1976), XPY + 0.06, fx(1986) - fx(1976), 0.36, [P("QUARTZ", S(F_CAP, 7, INK2, spc=1.2), a="c"), P("1976–86", S(F_B, 7.5, MUT), a="c")],
  check=False)
xd = XyChartData()
s1 = xd.add_series("일반 낙찰")
for y_, m_ in LOTS:
    if not 1976 <= y_ <= 1986:
        s1.add_data_point(y_, m_)
s2 = xd.add_series("1976–86 제작분")
for y_, m_ in LOTS:
    if 1976 <= y_ <= 1986:
        s2.add_data_point(y_, m_)
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(SXc), E(SYc), E(SWc), E(SHc), xd)
ch = gf.chart
chart_base(ch, 8.5, MUT, face=F_B, plot_layout=PL)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, MUT, 8.5, line=GOLD, lw=0.5, face=F_B)
axis_style(ya, MUT, 8.5, face=F_B)
xa.minimum_scale, xa.maximum_scale, xa.major_unit = 1900, 2020, 20
ya.minimum_scale, ya.maximum_scale, ya.major_unit = 0, 45, 10
ya.tick_labels.number_format, ya.tick_labels.number_format_is_linked = '0"×"', False
xa.tick_labels.number_format, xa.tick_labels.number_format_is_linked = "0", False
for k, sr in enumerate(ch.plots[0].series):
    sr.format.line.fill.background()
    sr.marker.style = XL_MARKER_STYLE.CIRCLE
    sr.marker.size = 9 if k else 7
    fill_of(sr.marker.format, GOLD if k else MUT, line=SUR if k else BG, lw=0.75)
chart_fonts(ch, ea="Noto Serif KR", latin="Spectral")
for (a, b), av, col in (((1964, 1972), AV_PRE, INK2), ((1976, 1986), AV_CRISIS, GOLD), ((1993, 2004), AV_POST, INK2)):
    line(s, fx(a) - 0.08, fy(av), fx(b) + 0.08, fy(av), col, 1.0, dash="dash")
T(s, fx(1903) + 0.12, fy(41.0) - 0.12, 2.6, 0.22, P([("Répétition No.1  ", S(F_H, 10, INK)), ("1903년 제작 · 41배", S(F_B, 8.5, MUT))]),
  wrap=False, check=False)
RX0 = 9.55
line(s, RX0, 2.3, RX0, 6.1, GOLD, 0.5)
T(s, RX0 + 0.25, 2.3, 2.6, 0.2, P("제작 시기별 평균 배수", LBL), wrap=False, check=False)
rows3 = [(AV_CRISIS, "1976–86년 제작 · 3점", "생산이 바닥이던 시기 — 남은 시계가 적다", True),
         (AV_PRE, "1964–72년 제작 · 3점", "황금기 대량 생산분", False),
         (AV_POST, "1993–2004년 제작 · 3점", "재개 이후 — 아직 젊은 시계", False)]
yy = 2.62
for v, hd, tx, key in rows3:
    T(s, RX0 + 0.25, yy, 2.6, 0.62, P([(ff(v), S(F_NUM, 36, GOLD if key else INK, spc=-0.8)), ("×", S(F_NUM, 16, GOLD if key else INK))]),
      wrap=False, check=False)
    T(s, RX0 + 0.25, yy + 0.66, 2.6, 0.2, PP(hd, S(F_BM, 9, INK), f=1.1), check=False)
    T(s, RX0 + 0.25, yy + 0.88, 2.6, 0.2, PP(tx, S(F_B, 8.5, MUT), f=1.1), check=False)
    yy += 1.18

# ════════════════════════════════════════════════════════════════════
# 16 간지 IV — 2031
# ════════════════════════════════════════════════════════════════════
chapter("IV", "LE SIÈCLE SUIVANT", "2031", "다음 135년을 위한 제안",
        f"2031년까지 {ASK}억 원으로 공방 하나, 학교 하나, 아카이브 하나, 살롱 셋을 짓는다.", "17 – 19",
        notes="[레이아웃 03 Chapitre · 간지] 마지막 장 간지입니다. 제안 장의 연도는 목표 연도(2031)를 씁니다. 소개 문장의 투자액은 19쪽과 같아야 합니다.")

# ════════════════════════════════════════════════════════════════════
# 17 지킬 것 / 바꿀 것 — 중앙 축 대칭 비교
# ════════════════════════════════════════════════════════════════════
s = page("지킬 것과 바꿀 것을 먼저 정했다 — 손과 골짜기는 그대로 두고, 규모와 문을 연다", "CHAPITRE IV  ·  GARDER ET CHANGER",
         notes="[레이아웃 02 Chronique · 대칭 비교] 중앙 축 양쪽 거울 배치입니다. 왼쪽 글은 오른쪽 정렬, 오른쪽 글은 왼쪽 정렬로 축을 향하게 두고, "
               "가운데 단에는 주제만 짧게 씁니다. 행을 더하면 행 간격 0.6in를 유지하세요.",
         note="2026년 11월 가족 이사회 의결안 기준. 생산 상한·직영 비중·지분율은 19쪽 투자 제안과 같은 값.",
         src="메종 베랑주 가족 이사회 의사록")
CL0, CL1 = CXS - 0.95, CXS + 0.95
T(s, ML, 2.24, CL0 - 0.25 - ML, 0.2, P("CE QUE NOUS GARDONS", LBL, a="r"), wrap=False, check=False)
T(s, ML, 2.44, CL0 - 0.25 - ML, 0.44, PP("지키는 것", S(F_H, 22, INK, spc=-0.4), a="r", f=1.0), check=False)
T(s, CL1 + 0.25, 2.24, MR - CL1 - 0.25, 0.2, P("CE QUE NOUS CHANGEONS", LBL), wrap=False, check=False)
T(s, CL1 + 0.25, 2.44, MR - CL1 - 0.25, 0.44, PP("바꾸는 것", S(F_H, 22, INK, spc=-0.4), f=1.0), check=False)
T(s, CXS - 0.5, 2.6, 1.0, 0.3, P("&", S(F_NUM, 22, GOLD), a="c"), wrap=False, check=False)
rows5 = [("LIEU", "공방 위치", "모든 시계는 콩브오린 골짜기에서 완성한다", "제2 공방을 같은 골짜기 3km 아래에 짓는다 — 2029년 하반기 가동"),
         ("MAIN", "장식 공정", "기요셰·앵글라주는 100% 손으로 한다", "부품 가공의 CNC 비중을 40%에서 55%로 높인다"),
         ("VOLUME", "생산 상한", "연 6,000점을 넘기지 않는다", f"2031년까지 {N(UNITS)}점에서 6,000점으로 늘린다(+{(6000 / UNITS - 1) * 100:.0f}%)"),
         ("CANAL", "판매", "공인 판매점과의 장기 계약을 지킨다", "직영 비중을 58%에서 70%로 — 서울·도쿄·싱가포르 살롱"),
         ("CAPITAL", "지배구조", "가문이 지분 88%와 경영권을 지킨다", "135년 만에 처음으로 외부 지분 12%를 연다")]
RY0, RP = 3.08, 0.62
line(s, ML, RY0, MR, RY0, INK, 0.75)
line(s, CL0, RY0 + 0.1, CL0, RY0 + 5 * RP - 0.1, GOLD, 0.5)
line(s, CL1, RY0 + 0.1, CL1, RY0 + 5 * RP - 0.1, GOLD, 0.5)
for i, (fr, ko, keep, chg) in enumerate(rows5):
    y = RY0 + i * RP
    T(s, CL0 + 0.05, y + 0.12, CL1 - CL0 - 0.1, 0.18, P(fr, S(F_CAPS, 7, GOLD, spc=2.0), a="c"), wrap=False, check=False)
    T(s, CL0 + 0.05, y + 0.31, CL1 - CL0 - 0.1, 0.22, PP(ko, S(F_BM, 10, INK), a="c", f=1.1), check=False)
    T(s, ML, y + 0.08, CL0 - 0.25 - ML, 0.46, PP(keep, S(F_B, 11.5, INK), a="r", f=1.25))
    T(s, CL1 + 0.25, y + 0.08, MR - CL1 - 0.25, 0.46, PP(chg, S(F_B, 11.5, INK), f=1.25))
    line(s, ML, y + RP, MR, y + RP, RULE if i < 4 else INK, 0.5 if i < 4 else 0.75)

# ════════════════════════════════════════════════════════════════════
# 18 로드맵 — 반기 간트 + 네이티브 원장 표
# ════════════════════════════════════════════════════════════════════
s = page(f"5년 로드맵 — 2029년 하반기 제2 공방이 가동하면 2031년 생산 6,000점, 매출 {N(PLAN_REV[-1])}억 원에 이른다",
         "CHAPITRE IV  ·  FEUILLE DE ROUTE",
         notes="[레이아웃 02 Chronique · 로드맵] 반기 10칸 간트입니다. 막대는 x = 3.8 + 반기 번호 × 0.858in, 마일스톤은 마름모. "
               "결정적 마일스톤 하나만 골드 세로 점선으로 표시합니다. 아래 원장은 네이티브 표이므로 셀 값만 교체하세요.",
         note=f"투자 집행 기준 일정. 매출은 기본 시나리오(2026E {N(REV[-1])}억 원 → 2031년 {N(PLAN_REV[-1])}억 원, 연평균 {CAGR_26_31*100:.1f}%).",
         src="메종 베랑주 중기 계획 2027–2031")
GX0, HW = 3.8, (MR - 3.8) / 10
hx = lambda h: GX0 + h * HW
for k, yr in enumerate(PLAN_YEARS):
    T(s, hx(2 * k), 2.2, 2 * HW, 0.3, P(str(yr), S(F_NUM, 15, INK), a="c"), wrap=False, check=False)
    for j, hh in enumerate(("H1", "H2")):
        T(s, hx(2 * k + j), 2.52, HW, 0.16, P(hh, S(F_CAP, 7, MUT, spc=1.2), a="c"), wrap=False, check=False)
for k in range(6):
    line(s, hx(2 * k), 2.24, hx(2 * k), 5.02, RULE, 0.5)
line(s, ML, 2.74, MR, 2.74, INK, 0.75)
rows4 = [("제2 공방", "ATELIER II · 310억 원",
          [("bar", 0, 1, "설계·인허가", INK2), ("bar", 1, 5, "착공 · 공사", INK2), ("ms", 5, "가동", GOLD), ("bar", 5, 10, "증산 · 2031년 6,000점", NEU)]),
         ("장인 아카데미", "ACADÉMIE · 120억 원",
          [("ms", 1, "개교", INK), ("bar", 1, 5, "1기 과정 · 2년", INK2), ("ms", 5, "첫 졸업 24명", INK), ("bar", 5, 10, "연 24명 배출", NEU)]),
         ("아카이브 복원 센터", "ARCHIVES · 80억 원",
          [("bar", 0, 3, "제작 원장 64,000쪽 디지털화", INK2), ("ms", 3, "센터 개관", INK), ("bar", 3, 10, "복원 의뢰 상설 접수", NEU)]),
         ("아시아 살롱 3곳", "SALONS · 110억 원",
          [("ms", 0.5, "서울", INK), ("ms", 2.5, "도쿄", INK), ("ms", 4.5, "싱가포르", INK)])]
for r, (ko, fr, items) in enumerate(rows4):
    y = 2.86 + r * 0.54
    yc = y + 0.27
    T(s, ML, y + 0.04, 2.7, 0.24, PP(ko, S(F_BM, 11, INK), f=1.05), check=False)
    T(s, ML, y + 0.28, 2.7, 0.18, P(fr, S(F_CAP, 7, MUT, spc=1.2)), wrap=False, check=False)
    for it in items:
        if it[0] == "bar":
            _, a, b, lab, col = it
            box(s, hx(a) + 0.04, yc - 0.035, hx(b) - hx(a) - 0.08, 0.07, fill=col)
            T(s, hx(a) + 0.04, yc - 0.26, hx(b) - hx(a), 0.18, P(lab, S(F_B, 8, INK2)), wrap=False, check=False)
        else:
            _, a, lab, col = it
            diamond(s, hx(a), yc, 0.15, fill=col)
            T(s, hx(a) + 0.1, yc + 0.08, 1.4, 0.18, P(lab, S(F_BS if col == GOLD else F_B, 8, GOLD if col == GOLD else INK)),
              wrap=False, check=False)
    if r < 3:
        line(s, ML, y + 0.54, MR, y + 0.54, RULE, 0.5)
line(s, hx(5), 2.74, hx(5), 5.08, GOLD, 0.75, dash="dash")
lt = Table(s, ML, 5.2, [GX0 - ML] + [2 * HW] * 5, [0.36, 0.36], name="PLAN-LEDGER")
for r_, (lab, vals) in enumerate((("생산(점)", PLAN_UNITS), ("매출(억 원)", PLAN_REV))):
    lt.cell(r_, 0, P(lab, S(F_BM, 9.5, INK)), check=False)
    for k, v in enumerate(vals):
        last_ = k == 4
        lt.cell(r_, k + 1, P(N(v), S(F_BS if last_ else F_B, 12, GOLD if (last_ and r_ == 1) else INK), a="c"), check=False)
    for c in range(6):
        lt.border(r_, c, "B", RULE if r_ == 0 else INK, 0.5 if r_ == 0 else 0.75)
        lt.border(0, c, "T", INK, 0.75)
lt.finalize()

# ════════════════════════════════════════════════════════════════════
# 19 투자 제안 — 거대 숫자 + 배분 띠 (다크, 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = dark(notes="[레이아웃 04 Plein · 투자 제안] 230pt 숫자와 9pt 캡션의 대비가 쇼피스입니다. 숫자를 바꾸면 '억 원' 단위와 캡션을 숫자 오른쪽 끝(잉크 기준)에 다시 붙이세요. "
               "아래 배분 띠는 금액에 비례(전체 11.43in)하며, 조건 줄의 기업가치 = 투자액 ÷ 지분율입니다.",
         kick="CHAPITRE IV  ·  LA PROPOSITION", title="135년 만에 처음으로, 한 파트너에게 지분 12%를 연다", tsize=24)
NB, NS = 4.28, 230
l_, t_, r_, b_ = ink(str(ASK), F_NUM, NS)
uw = text_fit_w([P("억 원", S(F_H, 30, BG))])
tot_w = (r_ - l_) + 0.16 + uw
nx = CXS - tot_w / 2 - l_
T(s, nx - 0.1, base_top(NB, NS), (r_ - l_) + 1.0, 3.6, P(str(ASK), S(F_NUM, NS, BG, spc=-5), lsp=NS * 1.2), wrap=False, check=False,
  name="BIG-NUMBER")
T(s, nx + r_ + 0.16, base_top(NB - 0.08, 30, desc=0.288), uw + 0.4, 0.6, P("억 원", S(F_H, 30, BG), lsp=36), wrap=False, check=False)
T(s, nx + r_ + 0.18, NB - 1.56, 2.6, 0.5, [P("2027 — 2031", S(F_CAPS, 9, GOLDT, spc=2.4)), P("신주 발행 총액", S(F_B, 9, DMUT))], check=False)
AY = 4.98
xx = ML
for k, (ko, fr, v) in enumerate(ALLOC):
    w = CW * v / ASK
    key = k == 0
    line(s, xx, AY, xx + w - 0.06, AY, GOLD, 1.25 if key else 0.75)
    line(s, xx, AY - 0.08, xx, AY + 0.08, GOLD, 0.75)
    T(s, xx, AY - 0.27, w, 0.18, P(f"{fr}  ·  {v / ASK * 100:.1f}%", S(F_CAPS, 7.5, GOLDT, spc=1.4)), wrap=False, check=False)
    T(s, xx, AY + 0.1, w, 0.42, P([(str(v), S(F_NUM, 22, GOLD if key else BG)), ("억 원", S(F_B, 9, DMUT))]), wrap=False, check=False)
    T(s, xx, AY + 0.52, w - 0.1, 0.2, PP(ko, S(F_BM, 9, BG), f=1.1), check=False)
    xx += w
ts_, tg = S(F_B, 9.5, BG), ("    ◆    ", S(F_CAP, 7, GOLD))
T(s, CXS - 6, 5.98, 12, 0.24, P([(f"신주 {STAKE*100:.0f}%", ts_), tg, (f"투자 후 기업가치 {N(POST)}억 원", ts_), tg, ("이사회 1석", ts_), tg,
                                 (f"가문 지분 {100 - STAKE*100:.0f}%", ts_), tg, (f"2031년 매출 목표 {N(PLAN_REV[-1])}억 원", ts_)], a="c"),
  wrap=False, check=False)
source(s, note=f"기업가치 = {ASK}억 원 ÷ {STAKE*100:.0f}% (2026E 매출의 {POST / REV[-1]:.1f}배). 조건은 협의 전 제안안.", dark=True, y=6.42)

# ════════════════════════════════════════════════════════════════════
# 20 뒤표지 — 완성 인장(홀마크)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes="[뒤표지] 표지 레이아웃을 재사용하고 제목 플레이스홀더를 지웠습니다. 가운데 인장은 덱의 홀마크 — 하우스 이름·연도만 바꾸고 "
                         "모양은 유지하세요. 좌우 대칭 단에는 주소와 연락처, 아래에는 비공개 고지를 둡니다.")
transition(s)
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
SCY = 3.2
rosette(s, CXS, SCY, 2.85, "outer", alpha=0.6, ring_alpha=0.85)
seal(s, CXS, SCY, 1.85, "MAISON VÉRANGE  ·  COMBE-AURINE", "DEPUIS 1891", S(F_CAPS, 8, INK, spc=2.2), inner="seal_in", alpha=0.85)
T(s, CXS - 0.8, SCY - 0.58, 1.6, 0.9, P("V", S(F_NUM, 64, INK), a="c"), wrap=False, check=False)
T(s, CXS - 0.8, SCY + 0.3, 1.6, 0.2, P("MDCCCXCI", S(F_CAPS, 7.5, GOLD, spc=2.4), a="c"), wrap=False, check=False)
lcol = [P("MAISON VÉRANGE", S(F_CAPS, 8.5, INK, spc=2.4), a="r", sa=6),
        PP("콩브오린 골짜기 12번지\n공방 견학은 예약제로 운영합니다", S(F_B, 9.5, INK2), a="r", f=1.35)]
rcol = [P("PARTENARIATS", S(F_CAPS, 8.5, INK, spc=2.4), sa=6),
        PP("partners@verange.example\n서울 살롱 개관 준비단 +82 2 0000 0000", S(F_B, 9.5, INK2), f=1.35)]
T(s, ML, 3.0, 2.25, 0.9, lcol, check=False)
T(s, MR - 2.25, 3.0, 2.25, 0.9, rcol, check=False)
T(s, CXS - 3, 6.12, 6, 0.2, PP("Fait à Combe-Aurine, décembre 2026", S(F_BL, 10.5, INK2), a="c", f=1.1), check=False)
T(s, CXS - 4.5, 6.42, 9, 0.36, PP("본 자료는 파트너 검토를 위한 비공개 자료입니다. 수치는 2026년 11월 기준이며 2026E는 잠정치입니다. 외부 배포와 복제를 금합니다.",
                                   S(F_B, 7.5, MUT), a="c", f=1.25))
cst = S(F_CAPS, 7.5, INK, spc=2.4)
T(s, 0.72, 0.6, 3.5, 0.2, P("MAISON VÉRANGE", cst), wrap=False, check=False)
T(s, W - 4.22, 0.6, 3.5, 0.2, P("ÉTABLIE EN 1891", cst, a="r"), wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
names = ["cover", "contents", "chapter-1891", "big-number-135", "chronicle-timeline", "hero-line-chart", "lineage-tree",
         "chapter-1958", "process-hours", "founder-quote", "collection-register", "chapter-2026", "revenue-bars",
         "channel-donut-slope", "auction-scatter", "chapter-2031", "keep-and-change", "roadmap", "the-proposal", "back-cover"]
assert len(names) == len(D.prs.slides)
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 3, 4, 6, 9, 19], open(os.path.join(HERE, "_preview.json"), "w"))
print("saved slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
