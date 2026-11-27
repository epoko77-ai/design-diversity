# -*- coding: utf-8 -*-
"""ppt-editorial-magazine — renewal v5 네이티브 템플릿 (20장).
가상 리빙 브랜드 '오롯(OROT)'의 연간 매거진형 브랜드 리포트.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style, _set_theme
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
PAPER, INK, MUT, RULE, ACC = "FBFAF7", "1C1B19", "8A8782", "C9C5BC", "A8312A"
INK2 = "4A4844"      # ink 틴트 — 스탠드퍼스트·보조 본문
PAPER2 = "F3F1EC"    # paper 셰이드 — 음영 띠
QUAD = "EEEDE8"      # rule 25% on paper — 핵심 사분면
DARK2 = "5E5B56"     # 다크 지면 위 헤어라인·보조
ACC_T = "D4A39D"     # vermilion 틴트 (테마 슬롯용)

THEME = {
    "name": "Editorial Magazine",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": INK2, "lt2": PAPER2, "accent1": ACC, "accent2": INK,
               "accent3": MUT, "accent4": RULE, "accent5": ACC_T, "accent6": DARK2,
               "hlink": ACC, "folHlink": MUT},
    "major": "Playfair Display", "minor": "Source Serif 4",
}

# ── 그리드: 12열, 좌우 0.7in, 거터 0.25in ───────────────────────────────
W, H = 13.333, 7.5
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.25
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 폰트 조합 (latin + 한글 ea) ─────────────────────────────────────────
def mix(lat, ea):
    k = f"{lat}+{ea}"
    if k not in FACE:
        t, b, f, _ = FACE[lat]
        FACE[k] = (t, b, f, ea)
    return k


F_HEAD = mix("playfairdisplay-700", "notoserifkr-600")     # 헤드라인
F_HEADB = mix("playfairdisplay-700", "notoserifkr-700")    # 표지 커버라인
F_DISP = mix("playfairdisplay-400", "notoserifkr-400")     # 디스플레이 숫자·폴리오
F_QUOTE = mix("playfairdisplay-400", "notoserifkr-500")    # 풀쿼트
F_MAST = "playfairdisplay-900"                             # 마스트헤드(라틴 전용)
F_BODY = mix("sourceserif4-400", "notoserifkr-400")        # 본문
F_BODYS = mix("sourceserif4-600", "notoserifkr-600")       # 본문 강조·이름
F_DEK = mix("sourceserif4-300", "notoserifkr-300")         # 스탠드퍼스트
F_SANS = mix("arial", "reg")                               # 캡션
F_SANSB = mix("arialb", "semi")                            # 키커·라벨
F_PEN = mix("nanumpen-400", "nanumpen-400")                # 서명

H1 = S(F_HEAD, 32, INK, spc=-0.6)
H1_LS = 1.02
H1_PITCH = 32 * 1.2 * H1_LS / 72
HSIDE = S(F_HEAD, 27, INK, spc=-0.3)
HSIDE_LS = 1.08
DEK = S(F_DEK, 13, INK2)
DEK_LS = 1.38
BODY = S(F_BODY, 10.5, INK)
BODY_LS = 1.42
BODY_PITCH = 10.5 * 1.2 * BODY_LS / 72
KICK = S(F_SANSB, 8, ACC, spc=1.5)
LBL = S(F_SANSB, 7, INK, spc=1.3)
LBLM = S(F_SANSB, 7, MUT, spc=1.3)
CAP = S(F_SANS, 8, MUT)
CAPB = S(F_SANSB, 8, INK)
SRC = S(F_SANS, 7.5, MUT)
SRCB = S(F_SANSB, 7.5, INK2)

L_COVER, L_SIDE, L_OPEN, L_SPREAD, L_BLEED = "01 표지", "02 사이드 헤드", "03 섹션 오프너", "04 펼침면 · 상단 헤드", "05 풀블리드"

D = Deck(THEME)
D.prs.core_properties.title = "에디토리얼 매거진 — 연간 브랜드 리포트 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 1: L_SIDE, 2: L_OPEN, 5: L_SPREAD, 6: L_BLEED})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def patch_theme_fonts():
    """테마 폰트: 제목 Playfair Display + Noto Serif KR, 본문 Source Serif 4 + Noto Serif KR."""
    tp = D.prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, lat, ea in (("majorFont", "Playfair Display", "Noto Serif KR SemiBold"),
                          ("minorFont", "Source Serif 4", "Noto Serif KR")):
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
bg(D.prs.slide_master, PAPER)


# ── 로컬 헬퍼: 정확 행간(spcPts) — 세리프 한글의 큰 기본 행간을 무력화 ───────
def exact(tf):
    for p in tf._txBody.findall(qn("a:p")):
        pPr = p.find(qn("a:pPr"))
        if pPr is None:
            continue
        ln = pPr.find(qn("a:lnSpc"))
        if ln is None:
            continue
        pct = ln.find(qn("a:spcPct"))
        if pct is None:
            continue
        szs = [int(r.get("sz")) for r in p.iter(qn("a:rPr")) if r.get("sz")]
        if not szs:
            continue
        pts = max(szs) / 100 * 1.2 * int(pct.get("val")) / 100000
        ln.remove(pct)
        etree.SubElement(ln, qn("a:spcPts")).set("val", str(int(round(pts * 100))))


def first_indent(tf, inch, skip_first=True):
    for i, p in enumerate(tf._txBody.findall(qn("a:p"))):
        if skip_first and i == 0:
            continue
        pPr = p.find(qn("a:pPr"))
        if pPr is not None:
            pPr.set("indent", str(int(E(inch))))


def T(s, x, y, w, h, paras, **kw):
    tb = text(s, x, y, w, h, paras, **kw)
    exact(tb.text_frame)
    return tb


def B(s, x, y, w, h, **kw):
    sh = box(s, x, y, w, h, **kw)
    if kw.get("paras") is not None:
        exact(sh.text_frame)
    return sh


def tcell(tb, r, c, paras, **kw):
    tb.cell(r, c, paras, **kw)
    exact(tb.tbl.cell(r, c).text_frame)


def fit_h(paras, w):
    return _check_fit(paras, w, 99) / 72


def split_lines(txt, st, width_pt, n):
    words = txt.split(" ")
    lines, cur = [], ""
    for idx, wd in enumerate(words):
        trial = (cur + " " + wd) if cur else wd
        if text_w(trial, st) <= width_pt:
            cur = trial
        else:
            lines.append(cur)
            cur = wd
            if len(lines) == n:
                return lines, " ".join(words[idx:])
    lines.append(cur)
    return lines, ""


DC_SIZE = 52
DC_DY = 0.115


def dropcap(s, x, y, w, para_txt, more=(), st=BODY, ls=BODY_LS, color=ACC, h_max=None, indent=True):
    """드롭캡 문단: 첫 글자 3줄 높이 + 첫 3줄은 좁은 상자, 나머지는 전폭 상자."""
    pitch = st["s"] * 1.2 * ls / 72
    dc = para_txt[0]
    rest = para_txt[1:]
    dst = S(F_HEADB, DC_SIZE, color)
    dcw = text_w(dc, dst) / 72 + 0.07
    head, tail = split_lines(rest, st, (w - dcw) * 72 - 4, 3)
    T(s, x - 0.01, y + DC_DY, dcw + 0.2, DC_SIZE / 72 + 0.1, P(dc, dst, ls=0.86), wrap=False, check=False,
      name="DROPCAP")
    T(s, x + dcw, y, w - dcw, pitch * len(head) + 0.04, P("\n".join(head), st, ls=ls), check=False)
    yy = y + pitch * len(head)
    paras = ([P(tail, st, ls=ls)] if tail else []) + [P(t, st, ls=ls) for t in more]
    if paras:
        hh = (h_max - (yy - y)) if h_max else fit_h(paras, w) + 0.1
        tb = T(s, x, yy, w, hh, paras)
        if indent:
            first_indent(tb.text_frame, st["s"] / 72, skip_first=bool(tail))
    return yy


def prose(s, x, y, w, h, paras_txt, st=BODY, ls=BODY_LS, indent=True, first_skip=True):
    tb = T(s, x, y, w, h, [P(t, st, ls=ls) for t in paras_txt])
    if indent:
        first_indent(tb.text_frame, st["s"] / 72, skip_first=first_skip)
    return tb


# ── 이미지 자리: 톤 채움 그룹 + 추상 정물(네이티브 도형) ────────────────────
TONES = {
    "dark": dict(wall=("35322E", "1F1E1C"), table=("3F3B36", "2A2724"), obj=("EFEAE0", "A39C90"),
                 obj2=("B9B3A7", "6E6A63"), lab="B9B3A7", rim="2A2724"),
    "stone": dict(wall=("D9D4CA", "C4BEB2"), table=("B7B1A5", "A39D91"), obj=("FAF8F4", "CFC9BE"),
                  obj2=("6E6A63", "35322E"), lab="5E5B56", rim="A39D91"),
    "paper": dict(wall=("F1EEE8", "E3DED5"), table=("D8D3C9", "C9C3B8"), obj=("FFFFFF", "D9D4CA"),
                  obj2=("8A8782", "4A4844"), lab="8A8782", rim="C9C3B8"),
}


def _grad(sh, c0, c1, angle=0):
    set_fill(sh, grad=[(0, c0), (1, c1)], angle=angle)
    sh.line.fill.background()


def _shape(g, kind, x, y, w, h):
    sh = g.shapes.add_shape(kind, E(x), E(y), E(w), E(h))
    _strip_style(sh)
    sh.line.fill.background()
    return sh


def draw_item(g, X, Y, PW, PH, tn, it):
    kind = it[0]
    if kind == "ripple":
        _, cxr, cyr, r, n, gap, ring, a0 = it
        ripple(g, X + cxr * PW, Y + cyr * PH, r, n=n, gap=gap, ring=ring, a0=a0, a1=0.03, lw=0.6)
        return
    pal = {"obj": tn["obj"], "obj2": tn["obj2"]}.get(it[-1], tn["obj"]) if isinstance(it[-1], str) else tn["obj"]
    if kind == "sun":
        _, cxr, cyr, dr = it[:4]
        d = dr * PW
        sh = _shape(g, MSO_SHAPE.OVAL, X + cxr * PW - d / 2, Y + cyr * PH - d / 2, d, d)
        set_fill(sh, color=ACC)
        return
    if kind == "arch":
        _, cxr, top, wr, hr = it[:5]
        w, h = wr * PW, hr * PH
        sh = _shape(g, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, X + cxr * PW - w / 2, Y + top * PH, w, h)
        sh.adjustments[0] = 0.5
        sh.adjustments[1] = 0.0
        set_fill(sh, grad=[(0, "FFFFFF", 0.42), (1, "FFFFFF", 0.06)], angle=90)
        return
    if kind == "shelf":
        _, yr, hr = it[:3]
        sh = _shape(g, MSO_SHAPE.RECTANGLE, X, Y + yr * PH, PW, hr * PH)
        _grad(sh, tn["table"][0], tn["table"][1], 90)
        return
    if kind == "folds":
        _, x0, x1, top, bot, n = it[:6]
        fx0, fw = X + x0 * PW, (x1 - x0) * PW / n
        for i in range(n):
            sh = _shape(g, MSO_SHAPE.RECTANGLE, fx0 + i * fw, Y + top * PH, fw + 0.005, (bot - top) * PH)
            c0, c1 = pal
            set_fill(sh, grad=[(0, c1), (0.45, c0), (1, c1)], angle=0)
        return
    _, cxr, base, wr, hr = it[:5]
    w, h = wr * PW, hr * PH
    x0, yb = X + cxr * PW - w / 2, Y + base * PH
    c0, c1 = pal
    if kind == "can":
        sh = _shape(g, MSO_SHAPE.CAN, x0, yb - h, w, h)
        sh.adjustments[0] = min(0.5, 0.26 * w / min(w, h))
        _grad(sh, c0, c1)
    elif kind == "bottle":
        sh = _shape(g, MSO_SHAPE.CAN, x0, yb - h * 0.78, w, h * 0.78)
        sh.adjustments[0] = min(0.5, 0.26 * w / min(w, h * 0.78))
        _grad(sh, c0, c1)
        nw = w * 0.34
        sh = _shape(g, MSO_SHAPE.CAN, x0 + (w - nw) / 2, yb - h, nw, h * 0.26)
        sh.adjustments[0] = 0.3
        _grad(sh, c0, c1)
    elif kind == "bowl":
        sh = _shape(g, MSO_SHAPE.CHORD, x0, yb - 2 * h, w, 2 * h)
        sh.adjustments[0] = 0.0
        sh.adjustments[1] = 180 * 0.6
        _grad(sh, c0, c1)
        rh = w * 0.16
        sh = _shape(g, MSO_SHAPE.OVAL, x0, yb - h - rh / 2, w, rh)
        _grad(sh, c1, c0)
    elif kind == "vase":
        bh = h * 0.72
        sh = _shape(g, MSO_SHAPE.OVAL, x0, yb - bh, w, bh)
        _grad(sh, c0, c1)
        nw = w * 0.36
        sh = _shape(g, MSO_SHAPE.CAN, x0 + (w - nw) / 2, yb - h, nw, h * 0.36)
        sh.adjustments[0] = 0.3
        _grad(sh, c0, c1)
    elif kind == "dish":
        sh = _shape(g, MSO_SHAPE.OVAL, x0, yb - h, w, h)
        _grad(sh, c0, c1)
        sh = _shape(g, MSO_SHAPE.OVAL, x0 + w * 0.18, yb - h + h * 0.17, w * 0.64, h * 0.62)
        _grad(sh, c1, c0)
    elif kind == "slab":
        sh = _shape(g, MSO_SHAPE.RECTANGLE, x0, yb - h, w, h)
        _grad(sh, c0, c1)


SCENES = {
    "cover_full": dict(hz=0.78, items=[("ripple", 0.716, 0.615, 0.82, 17, 0.30, PAPER, 0.42),
                                       ("bottle", 0.505, 0.905, 0.05, 0.33, "obj2"),
                                       ("bowl", 0.618, 0.905, 0.135, 0.095, "obj"), ("can", 0.735, 0.905, 0.044, 0.12, "obj")]),
    "arch_sun": dict(hz=0.74, items=[("arch", 0.56, 0.10, 0.30, 0.60), ("ripple", 0.56, 0.30, 0.40, 10, 0.2, "FFFFFF", 0.6),
                                     ("vase", 0.36, 0.86, 0.17, 0.30, "obj"), ("bowl", 0.68, 0.86, 0.24, 0.08, "obj2")]),
    "cover": dict(hz=0.71, items=[("sun", 0.67, 0.30, 0.20), ("bottle", 0.29, 0.86, 0.095, 0.36, "obj2"),
                                  ("bowl", 0.52, 0.86, 0.27, 0.105, "obj"), ("can", 0.745, 0.86, 0.085, 0.12, "obj")]),
    "arch": dict(hz=0.74, items=[("arch", 0.58, 0.12, 0.30, 0.58), ("vase", 0.40, 0.86, 0.17, 0.30, "obj"),
                                 ("bowl", 0.66, 0.86, 0.24, 0.08, "obj2")]),
    "cups": dict(hz=0.58, items=[("dish", 0.46, 0.84, 0.50, 0.16, "obj"), ("can", 0.46, 0.80, 0.20, 0.26, "obj"),
                                 ("can", 0.80, 0.70, 0.10, 0.13, "obj2")]),
    "shelf": dict(hz=1.0, items=[("shelf", 0.40, 0.025), ("shelf", 0.78, 0.025),
                                 ("can", 0.16, 0.40, 0.11, 0.15, "obj"), ("can", 0.31, 0.40, 0.11, 0.15, "obj"),
                                 ("can", 0.46, 0.40, 0.11, 0.15, "obj2"), ("can", 0.61, 0.40, 0.11, 0.15, "obj"),
                                 ("can", 0.80, 0.40, 0.11, 0.15, "obj"),
                                 ("bowl", 0.22, 0.78, 0.22, 0.08, "obj"), ("bowl", 0.50, 0.78, 0.22, 0.08, "obj2"),
                                 ("bowl", 0.78, 0.78, 0.22, 0.08, "obj")]),
    "desk": dict(hz=0.52, items=[("slab", 0.40, 0.90, 0.40, 0.30, "obj"), ("slab", 0.47, 0.84, 0.34, 0.26, "obj"),
                                 ("can", 0.78, 0.80, 0.16, 0.22, "obj2")]),
    "kiln": dict(hz=0.78, items=[("bowl", 0.36, 0.90, 0.40, 0.11, "obj"), ("bowl", 0.36, 0.77, 0.36, 0.10, "obj"),
                                 ("bowl", 0.36, 0.645, 0.32, 0.09, "obj"), ("can", 0.76, 0.90, 0.16, 0.24, "obj2")]),
    "linen": dict(hz=1.0, items=[("folds", 0.0, 1.0, 0.0, 1.0, 9, "obj")]),
    "tins": dict(hz=0.68, items=[("can", 0.24, 0.88, 0.17, 0.36, "obj2"), ("can", 0.47, 0.88, 0.17, 0.30, "obj"),
                                 ("can", 0.70, 0.88, 0.17, 0.42, "obj2")]),
    "cup": dict(hz=0.62, items=[("dish", 0.50, 0.86, 0.56, 0.17, "obj"), ("can", 0.50, 0.81, 0.26, 0.33, "obj")]),
    "plate": dict(hz=0.42, items=[("dish", 0.50, 0.86, 0.70, 0.40, "obj")]),
    "vase": dict(hz=0.80, items=[("vase", 0.50, 0.90, 0.30, 0.64, "obj")]),
    "runner": dict(hz=0.30, items=[("folds", 0.18, 0.82, 0.30, 1.0, 4, "obj")]),
    "tin": dict(hz=0.70, items=[("can", 0.50, 0.88, 0.30, 0.50, "obj2")]),
}

_PLATE_N = [0]


def plate(s, x, y, w, h, tone="dark", scene="cover", tag=True):
    _PLATE_N[0] += 1
    n = _PLATE_N[0]
    tn = TONES[tone]
    g = s.shapes.add_group_shape()
    base = box(g, x, y, w, h, fill=tn["wall"][0], name="IMG-BASE")
    set_fill(base, grad=[(0, tn["wall"][0]), (1, tn["wall"][1])], angle=90)
    sc_ = SCENES[scene]
    if sc_["hz"] < 1:
        tb = box(g, x, y + h * sc_["hz"], w, h * (1 - sc_["hz"]), fill=tn["table"][0])
        set_fill(tb, grad=[(0, tn["table"][0]), (1, tn["table"][1])], angle=90)
    for it in sc_["items"]:
        draw_item(g, x, y, w, h, tn, it)
    if tag:
        text(g, x + 0.14, y + 0.12, 1.4, 0.16, P(f"IMG {n:02d}", S(F_SANSB, 7, tn["lab"], spc=1.2)), wrap=False, check=False)
    g.name = f"IMAGE SLOT {n:02d} — 그룹째 지우고 사진 삽입, 또는 IMG-BASE에 그림 채우기"
    return g


def credit(s, x, y, h, txt, color=MUT):
    """사진 크레디트 — 이미지 바깥 세로 270° 텍스트. (x, y)는 위쪽 끝, 폭 0.16in 띠."""
    T(s, x + 0.08 - h / 2, y + h / 2 - 0.08, h, 0.16, P(txt, S(F_SANS, 7, color, spc=1.0), a="r"),
      wrap=False, check=False, rot=270)


def caption(s, x, y, w, lead, body, h=None):
    paras = P([(lead + "  ", CAPB), (body, CAP)], ls=1.3)
    hh = h or fit_h(paras, w) + 0.04
    return T(s, x, y, w, hh, paras)


def source(s, x, y, w, note=None, src=None):
    paras = []
    if note:
        paras.append(P([("주  ", SRCB), (note, SRC)], ls=1.25))
    if src:
        paras.append(P([("출처  ", SRCB), (src, SRC)], ls=1.25))
    T(s, x, y, w, fit_h(paras, w) + 0.04, paras)


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 4.04, span(5) + 0.2, 1.8,
                  52, F_HEADB, INK, spc=-1.2, ls=1.0, prompt="커버 스토리 제목 (2줄)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 6.0, span(5) + 0.3, 0.7,
                  12.5, F_DEK, INK2, ls=1.4, prompt="스탠드퍼스트 — 커버 스토리를 두 문장으로")
lo = D.layouts[L_SIDE]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.06, span(4) - 0.1, 2.1, 27, F_HEAD, INK, spc=-0.3,
                  ls=HSIDE_LS, prompt="헤드라인 — 결론 한 문장 (4줄 이내)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY)[0], ML, 3.3, span(4) - 0.15, 1.6,
                  12, F_DEK, INK2, ls=1.4, prompt="스탠드퍼스트 — 근거 수치와 맥락")
lo = D.layouts[L_OPEN]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], cx(8), 3.2, span(4), 0.7, 34, F_HEAD, INK, spc=-0.8,
                  ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], cx(8), 3.98, span(4), 1.0, 12.5, F_DEK, INK2, ls=1.4,
                  prompt="섹션 소개 — 이 장에서 다루는 것")
lo = D.layouts[L_SPREAD]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.06, span(9), 1.2, 32, F_HEAD, INK, spc=-0.4,
                  ls=H1_LS, prompt="헤드라인 — 짧게, 한 줄이 기본")

sc = D.scratch()
for lname in (L_SIDE, L_SPREAD):
    D.move_to_layout(text(sc, ML, 0.39, 3.5, 0.18, P([("OROT", S(F_SANSB, 7, INK, spc=1.8)),
                                                      ("  ANNUAL 2026", S(F_SANS, 7, INK, spc=1.8))]),
                          wrap=False, check=False), lname)
    D.move_to_layout(line(sc, ML, 0.64, CR, 0.64, RULE, 0.5), lname)
for lname in (L_SIDE, L_SPREAD, L_OPEN):
    D.move_to_layout(text(sc, CR - 4.7, 7.02, 4.0, 0.16, P("오롯 애뉴얼  ·  07호", S(F_SANS, 7, MUT, spc=0.8), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.55, 6.96, 0.55, 0.24, S("playfairdisplay-400", 11.5, INK)), lname)
D.move_to_layout(line(sc, cx(4) - GUT / 2 - 0.05, 1.06, cx(4) - GUT / 2 - 0.05, 6.55, RULE, 0.5), L_SIDE)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def place(ph, x, y, w, h):
    ph.left, ph.top, ph.width, ph.height = E(x), E(y), E(w), E(h)


def runhead(s, label, color=MUT):
    T(s, CR - 6, 0.39, 6, 0.18, P(label, S(F_SANS, 7, color, spc=1.2), a="r"), wrap=False, check=False)


def kicker(s, x, y, txt, st=KICK):
    T(s, x, y, 7, 0.18, P(txt, st), wrap=False, check=False)


def spread(title, kick, label, notes, tw=None):
    s = D.slide(L_SPREAD, notes)
    runhead(s, label)
    kicker(s, ML, 0.84, kick)
    tw = tw or span(9)
    ph = s.shapes.title
    place(ph, ML, 1.06, tw, 1.2)
    fill_tf(ph.text_frame, P(title, H1, ls=H1_LS))
    exact(ph.text_frame)
    _check_fit(P(title, H1, ls=H1_LS), tw, 1.2, label="title")
    n = wrap_lines(title, H1, tw * 72)
    return s, 1.06 + n * H1_PITCH


def side(title, kick, label, notes, dek=None):
    s = D.slide(L_SIDE, notes)
    runhead(s, label)
    kicker(s, ML, 0.84, kick)
    tw = span(4) - 0.1
    fill_tf(s.shapes.title.text_frame, P(title, HSIDE, ls=HSIDE_LS))
    exact(s.shapes.title.text_frame)
    _check_fit(P(title, HSIDE, ls=HSIDE_LS), tw, 2.1, label="side title")
    n = wrap_lines(title, HSIDE, tw * 72)
    ty = 1.06 + n * 27 * 1.2 * HSIDE_LS / 72
    ph = s.placeholders[1]
    if dek:
        dp = P(dek, S(F_DEK, 12, INK2), ls=1.4)
        dh = fit_h(dp, span(4) - 0.15)
        place(ph, ML, ty + 0.2, span(4) - 0.15, dh + 0.05)
        fill_tf(ph.text_frame, dp)
        exact(ph.text_frame)
        return s, ty + 0.2 + dh
    ph._element.getparent().remove(ph._element)
    return s, ty


def dek(s, y, txt, w=span(8), st=DEK, ls=DEK_LS):
    p = P(txt, st, ls=ls)
    h = fit_h(p, w)
    T(s, ML, y, w, h + 0.04, p)
    return y + h


def hair(s, x1, x2, y, c=RULE, w=0.5):
    line(s, x1, y, x2, y, c, w)



# ── 시그니처 모티프 '볕과 물결' — 버밀리언 해(원) + 동심원 헤어라인 물결 ─────────
ACC_L, ACC_D = "BE4A41", "8F2822"   # vermilion 명도 단계(같은 계열)


def ripple(t, cx_, cy_, r, n=12, gap=0.28, ring=PAPER, a0=0.45, a1=0.04, lw=0.6, disc=True, halo=True,
           halo_r=None, r0=None):
    """t = slide 또는 group. 해(원판, 방사 그라디언트) + 후광(투명 방사) + 바깥으로 옅어지는 동심원."""
    if halo:
        hr = halo_r or r * 2.5
        h_ = box(t, cx_ - hr, cy_ - hr, 2 * hr, 2 * hr, shape="oval", name="MOTIF-HALO")
        set_fill(h_, grad=[(0, ACC, 0.42), (0.5, ACC, 0.12), (1, ACC, 0.0)], kind="circle")
    base_r = r if r0 is None else r0
    for i in range(n):
        rr = base_r + gap * (i + 1)
        o = box(t, cx_ - rr, cy_ - rr, 2 * rr, 2 * rr, line=ring, lw=lw, shape="oval", name="MOTIF-RING")
        line_alpha(o, a0 + (a1 - a0) * i / max(1, n - 1))
    if disc:
        d = box(t, cx_ - r, cy_ - r, 2 * r, 2 * r, fill=ACC, shape="oval", name="MOTIF-SUN")
        set_fill(d, grad=[(0, ACC_L), (1, ACC_D)], kind="circle")


def base_off(size, ls, desc=0.251):
    """정확 행간 상자 위 → 첫 줄 기준선 거리(in). PowerPoint 실측: 기준선 = 위 + 행간 − hhea descent×크기."""
    return (size * 1.2 * ls - desc * size) / 72


def dark_page(title, kick, label, notes, tw=None, title_color=PAPER):
    """05 풀블리드 레이아웃 + 잉크 배경 + paper 크롬(러닝 헤드·키커·헤드라인·폴리오)."""
    s = D.slide(L_BLEED, notes)
    bg(s, INK)
    T(s, ML, 0.39, 4, 0.18, P([("OROT", S(F_SANSB, 7, PAPER, spc=1.8)), ("  ANNUAL 2026", S(F_SANS, 7, PAPER, spc=1.8))]),
      wrap=False, check=False)
    runhead(s, label, color=MUT)
    hair(s, ML, CR, 0.64, DARK2, 0.5)
    kicker(s, ML, 0.84, kick, st=S(F_SANSB, 8, ACC_T, spc=1.5))
    ty = 1.06
    if title:
        tw = tw or span(9)
        st = S(F_HEAD, 32, title_color, spc=-0.6)
        T(s, ML, 1.06, tw, 1.2, P(title, st, ls=H1_LS), name="TITLE")
        ty = 1.06 + wrap_lines(title, st, tw * 72) * H1_PITCH
    T(s, CR - 4.7, 7.02, 4.0, 0.16, P("오롯 애뉴얼  ·  07호", S(F_SANS, 7, MUT, spc=0.8), a="r"), wrap=False, check=False)
    D.field_box(s.shapes, CR - 0.55, 6.96, 0.55, 0.24, S("playfairdisplay-400", 11.5, PAPER))
    return s, ty


N = lambda v: f"{v:,.0f}"
rv = [48, 71, 96, 128, 162, 205]   # 연 매출 2021–2026(억 원) — 10·12쪽 공용

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[레이아웃 01 표지] 풀블리드 이미지 자리(정물 + 시그니처 모티프 '볕과 물결': 버밀리언 해와 동심원 헤어라인) 위에 12열 폭 마스트헤드 OROT, 커버 스토리 제목·스탠드퍼스트(플레이스홀더), 오른쪽 커버라인 3개를 얹은 매거진 표지입니다. 사진으로 바꿀 때는 그룹째 지우고 사진을 맨 뒤로 보낸 뒤, paper 색 글자가 읽히는지 확인하세요. 커버라인의 쪽 번호는 실제 슬라이드 번호와 맞춥니다.")
_pg = plate(s, 0, 0, W, H, "dark", "cover_full", tag=False)
_tree = s.shapes._spTree
_tree.remove(_pg._element)
_tree.insert(2, _pg._element)   # 이미지 자리를 맨 뒤로 — 제목·스탠드퍼스트 플레이스홀더가 위에 오게
mst0 = S(F_MAST, 100, PAPER, spc=-2)
msz = round(100 * (CW + 0.12) / text_fit_w([P("OROT", mst0)]), 1)
mst = S(F_MAST, msz, PAPER, spc=-2)
MY = 0.0
T(s, ML - 0.08, MY, CW + 0.8, msz / 72 * 1.1, P("OROT", mst, ls=0.86), wrap=False, check=False, name="MASTHEAD")
mb = MY + base_off(msz, 0.86)
rl = line(s, ML, mb + 0.17, CR, mb + 0.17, PAPER, 0.5)
line_alpha(rl, 0.55)
T(s, ML, mb + 0.26, 2.2, 0.18, P("ANNUAL 2026", S(F_SANSB, 7.5, PAPER, spc=2.0)), wrap=False, check=False)
T(s, ML + 1.8, mb + 0.26, 2.2, 0.18, P("ISSUE NO. 07", S(F_SANSB, 7.5, PAPER, spc=2.0)), wrap=False, check=False)
T(s, CR - 5.5, mb + 0.26, 5.5, 0.18, P("오롯 리빙 연간 브랜드 리포트  ·  2027년 1월 15일 발행  ·  비매품", S(F_SANS, 7.5, RULE, spc=0.6), a="r"),
  wrap=False, check=False)
kicker(s, ML, mb + 0.66, "COVER STORY  —  05", st=S(F_SANSB, 8, ACC_T, spc=1.5))
ph = s.shapes.title
place(ph, ML, mb + 0.9, span(5) + 0.2, 1.8)
fill_tf(ph.text_frame, P("느리게\n파는 법", S(F_HEADB, 54, PAPER, spc=-1.6), ls=1.0))
exact(ph.text_frame)
ph1 = s.placeholders[1]
cdek = P("제품 수를 23% 줄인 해, 매출은 26.5% 늘었다. 흙과 리넨, 차를 파는 브랜드 오롯이 기록한 2026년.", S(F_DEK, 12.5, RULE), ls=1.4)
place(ph1, ML, mb + 2.86, span(5) + 0.3, 0.7)
fill_tf(ph1.text_frame, cdek)
exact(ph1.text_frame)
_check_fit(cdek, span(5) + 0.3, 0.7, label="cover dek")
CLX, CLW = 10.85, CR - 10.85
cl = [("07", "인터뷰", "윤도경이 만들지 않은 94개"),
      ("12", "숫자로 본 2026", "매출 205억 원은 어디서 왔나"),
      ("19", "2027 봄 컬렉션", "‘볕’ 다섯 가지를 먼저 본다")]
yy = mb + 0.66
for pg, lead, rest in cl:
    hl = line(s, CLX, yy, CR, yy, PAPER, 0.5)
    line_alpha(hl, 0.45)
    T(s, CLX, yy + 0.08, 0.6, 0.36, P(pg, S(F_DISP, 20, PAPER)), wrap=False, check=False)
    T(s, CLX, yy + 0.46, CLW, 0.22, P(lead, S(F_BODYS, 10.5, PAPER)), check=False)
    T(s, CLX, yy + 0.7, CLW, 0.4, P(rest, S(F_BODY, 8.5, RULE), ls=1.35))
    yy += 1.06
credit(s, W - 0.34, mb + 0.66, 2.6, "COVER  —  이천 공방의 오후 · 사진 김하람", color=MUT)

# ════════════════════════════════════════════════════════════════════
# 02 차례
# ════════════════════════════════════════════════════════════════════
s, ty = side("Contents", "IN THIS ISSUE", "CONTENTS", dek="차례",
             notes="[레이아웃 02 사이드 헤드 — 차례] 왼쪽 단은 'Contents' 디스플레이와 표지 썸네일, 오른쪽 3단은 장별 기사 목록입니다. 쪽 번호(Playfair 22pt)는 실제 슬라이드 번호와 맞추고, 기사가 늘면 행 간격 0.74in를 0.62in까지 줄이세요.")
fill_tf(s.shapes.title.text_frame, P("Contents", S(F_DISP, 58, INK, spc=-1.0), ls=1.0))
exact(s.shapes.title.text_frame)
ph = s.placeholders[1]
dp = P("차례 — 07호는 세 장으로 나뉜다. 한 해 동안 만든 것, 판 것, 그리고 2027년에 내놓을 것.", S(F_DEK, 12, INK2), ls=1.4)
place(ph, ML, 2.05, span(4) - 0.15, fit_h(dp, span(4) - 0.15) + 0.05)
fill_tf(ph.text_frame, dp)
exact(ph.text_frame)
plate(s, ML, 3.55, span(4) - 0.15, 2.3, "dark", "cover")
caption(s, ML, 5.95, span(4) - 0.15, "표지", "이천 공방의 오후. 백소연이 빚은 물결 찻사발을 김하람이 찍었다.")
cols3 = [
    ("01", "FEATURE", "만든 사람들", [("03", "편집장의 글", "덜 만들고, 더 오래 팔았다"),
                                    ("05", "느리게 파는 법", "제품 수를 줄이고 매출을 늘린 1년"),
                                    ("07", "인터뷰 — 윤도경", "팔리는 것보다 남는 것을 고른다"),
                                    ("08", "손의 사람들", "이천·강화·제주의 메이커 세 명"),
                                    ("09", "한 그릇의 42일", "이천 공방의 공정과 수율")]),
    ("02", "THE YEAR IN DATA", "숫자로 본 2026", [("11", "다시 찾아온 고객", "4분기 매출의 46%"),
                                                ("12", "매출 205억 원", "5년 동안 네 배 넘게"),
                                                ("13", "재구매의 곡선", "여덟 분기 연속 상승"),
                                                ("14", "오롯 지수", "열 개의 숫자"),
                                                ("15", "무엇을, 어디서", "품목과 채널의 구성"),
                                                ("16", "여섯 개의 매장", "매장별 성적표")]),
    ("03", "NEXT", "2027년", [("17", "컬렉션 지도", "볕이 들어갈 자리"),
                             ("18", "열두 달의 계획", "매장 하나, 컬렉션 하나"),
                             ("19", "볕, 2027년 봄", "다섯 가지 물건")]),
]
RX = cx(4) + 0.12
cw3 = (CR - RX - 2 * 0.3) / 3
for k, (no, en, ko, items) in enumerate(cols3):
    x = RX + k * (cw3 + 0.3)
    T(s, x, 1.08, cw3, 0.3, P([(no + "  ", S(F_DISP, 15, ACC)), (en, S(F_SANSB, 7, INK, spc=1.3))]), wrap=False, check=False)
    hair(s, x, x + cw3, 1.46, INK, 0.75)
    yy = 1.56
    for pg, t, d in items:
        T(s, x, yy, 0.55, 0.42, P(pg, S(F_DISP, 21, INK)), wrap=False, check=False)
        T(s, x + 0.58, yy + 0.05, cw3 - 0.58, 0.26, P(t, S(F_BODYS, 11.5, INK)), check=True)
        T(s, x + 0.58, yy + 0.32, cw3 - 0.58, 0.24, P(d, S(F_BODY, 9, MUT)))
        yy += 0.72
        hair(s, x + 0.58, x + cw3, yy - 0.1, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 편집장의 글
# ════════════════════════════════════════════════════════════════════
s, ty = spread("덜 만들고, 더 오래 팔았다", "EDITOR’S LETTER", "EDITOR’S LETTER",
               notes="[레이아웃 04 펼침면 — 편집장의 글] 3단 산문 + 첫 단 드롭캡 + 서명. 단 사이에 글이 자동으로 흐르지 않으므로 단별로 문장을 나눠 넣고, 첫 단의 드롭캡 줄(첫 3줄)은 따로 된 상자입니다. 서명은 Nanum Pen, 이름만 바꾸세요.")
plate(s, ML, 2.0, span(3), 3.1, "stone", "cups")
caption(s, ML, 5.2, span(3), "책상 위", "편집장이 1년 내내 쓴 물결 찻잔. 유약이 흘러내린 자국이 잔마다 다르다.")
c1, c2, c3 = cx(3), cx(6), cx(9)
CW3 = span(3)
Y0 = 2.0
dropcap(s, c1, Y0, CW3,
        "올해 오롯이 새로 만든 물건은 지난해보다 적었다. 2025년 말 412개였던 제품 수는 1년 뒤 318개가 됐다. 회의 때마다 무엇을 더할지보다 무엇을 뺄지를 먼저 이야기했고, 그렇게 94개의 물건이 목록에서 빠졌다.",
        more=["줄이는 일이 성장을 멈추게 할 거라는 걱정도 있었다. 결과는 반대였다. 매출은 205억 원으로 26.5% 늘었고, 제품 하나가 벌어들인 돈은 64% 많아졌다."],
        h_max=4.5)
prose(s, c2, Y0, CW3, 4.5, [
    "숫자보다 반가웠던 것은 돌아오는 사람들이다. 4분기 매출의 46%가 이미 한 번 이상 오롯을 찾았던 고객에게서 나왔다. 2년 전에는 33%였다. 같은 찻잔을 하나 더 사러 오는 사람, 해진 리넨 앞치마를 같은 것으로 바꾸러 오는 사람이 늘었다.",
    "이번 호는 그 이유를 따라간다. 이천 공방에서 한 그릇이 완성되기까지 걸리는 42일, 강화의 직조가와 제주의 차 블렌더가 일하는 방식, 그리고 여섯 개 매장의 1년을 기록했다."], first_skip=True)
c3t = ["뒤쪽에는 숫자를 모았다. 매출과 고객, 매장별 실적을 숨기지 않고 실었다. 좋은 숫자만 고르지 않으려고 애썼다.",
       "2027년 봄에는 새 컬렉션 ‘볕’이 나온다. 다섯 가지 물건뿐이다. 오래 쓰일 물건을 조금 만든다는 원칙은 내년에도 그대로다."]
c3h = fit_h([P(t, BODY, ls=BODY_LS) for t in c3t], CW3) + 0.1
prose(s, c3, Y0, CW3, c3h, c3t, first_skip=True)
sy = Y0 + c3h + 0.3
hair(s, c3, c3 + 1.2, sy, INK, 0.5)
T(s, c3, sy + 0.08, CW3, 0.55, P("정나래", S(F_PEN, 30, INK)), wrap=False, check=False)
T(s, c3, sy + 0.66, CW3, 0.18, P("EDITOR-IN-CHIEF  ·  편집장", LBLM), wrap=False, check=False)
for xx in (c2 - GUT / 2, c3 - GUT / 2):
    line(s, xx, Y0 + 0.04, xx, 6.3, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 04 섹션 오프너 (라이트)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_OPEN, notes="[레이아웃 03 섹션 오프너] 화면 60%를 차지하는 블리드 이미지 자리(창 빛 + 볕과 물결 모티프)와, 이미지 경계를 걸쳐 오른쪽 끝까지 흘러나가는 디스플레이 단어 'Feature'(약 150pt). 오른쪽 단에 장 번호 키커, 섹션 제목·소개(플레이스홀더), 이 장의 기사 목록. 장이 바뀌면 영어 단어와 번호만 바꾸고, 단어 길이가 달라지면 크기를 다시 맞춰 오른쪽 끝이 0.1~0.2in 잘리게 둡니다.")
PW4 = 8.0
plate(s, 0, 0, PW4, H, "stone", "arch_sun")
credit(s, PW4 + 0.06, 4.3, 2.8, "사진 김하람")
RX = cx(8)
fx = 6.85
fst0 = S(F_DISP, 100, INK, spc=-4)
fsz = round(100 * (W - fx + 0.12) / text_fit_w([P("Feature", fst0)]), 1)
fst = S(F_DISP, fsz, INK, spc=-4)
FY = 0.62
T(s, fx, FY, W - fx + 0.6, fsz / 72 * 1.2, P("Feature", fst, ls=0.9), wrap=False, check=False, name="SECTION WORD")
fb = FY + base_off(fsz, 0.9)
kicker(s, RX, fb + 0.32, "SECTION 01  —  만든 사람들")
ph = s.shapes.title
place(ph, RX, fb + 0.58, span(4), 0.65)
fill_tf(ph.text_frame, P("느리게 파는 법", S(F_HEAD, 34, INK, spc=-0.8), ls=1.0))
exact(ph.text_frame)
ph1 = s.placeholders[1]
odek = P("제품 수를 줄이고도 매출을 늘린 한 해. 공방과 매장, 그리고 그 물건을 만든 사람들을 찾아갔다.", S(F_DEK, 12.5, INK2), ls=1.4)
place(ph1, RX, fb + 1.36, span(4), fit_h(odek, span(4)) + 0.05)
fill_tf(ph1.text_frame, odek)
exact(ph1.text_frame)
yy = 5.0
hair(s, RX, CR, yy, INK, 0.75)
for pg, t in (("05", "느리게 파는 법"), ("06", "만들지 않은 94개"), ("07", "인터뷰 — 윤도경"), ("08", "손의 사람들"), ("09", "한 그릇의 42일")):
    T(s, RX, yy + 0.07, 0.5, 0.22, P(pg, S(F_DISP, 11, INK)), wrap=False, check=False)
    T(s, RX + 0.5, yy + 0.07, span(4) - 0.5, 0.22, P(t, S(F_BODY, 11, INK)), check=False)
    yy += 0.34
    hair(s, RX, CR, yy, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 05 피처 스프레드
# ════════════════════════════════════════════════════════════════════
s, ty = spread("느리게 파는 법", "FEATURE 01  —  BUSINESS", "FEATURE  ·  느리게 파는 법",
               notes="[레이아웃 04 펼침면 — 피처 스프레드] 헤드라인·스탠드퍼스트·2단 본문(드롭캡)·본문 속 풀쿼트·오른쪽으로 흘러나가는 이미지(오른쪽 블리드)와 캡션. 본문은 단별 상자이므로 글을 바꾸면 두 단의 끝이 맞는지 확인하세요. 풀쿼트는 본문에 실제로 있는 문장을 씁니다.",
               tw=span(6) + 0.3)
yd = dek(s, ty + 0.16, "제품 수를 412개에서 318개로 줄인 해, 매출은 162억 원에서 205억 원이 됐다. 덜 만든 브랜드가 더 많이 판 이유를 찾았다.", w=span(6) + 0.1)
PXF = cx(7)
plate(s, PXF, 1.06, W - PXF, 5.3, "paper", "shelf")
caption(s, PXF, 6.47, span(5), "성수 플래그십 2층", "서른두 종이던 찻잔 진열을 열한 종으로 줄였다. 같은 잔을 색만 달리해 쌓는다.  사진 김하람")
by = yd + 0.32
hair(s, ML, ML + span(6), by - 0.16, RULE, 0.5)
bh = 6.5 - by
dropcap(s, cx(0), by, CW3,
        "성수동 플래그십 매장 2층에는 작년까지 찻잔이 서른두 종 놓여 있었다. 지금은 열한 종이다. 빈자리에는 같은 찻잔을 색만 달리해 여러 개 쌓았다. 매장을 맡은 이수안 점장은 손님이 고르는 시간이 절반으로 줄었다고 했다.",
        more=["정리의 기준은 단순했다. 3년 동안 재주문이 없던 제품, 공방이 1년에 한 번도 다시 굽지 않은 제품부터 뺐다. 그렇게 94개가 목록에서 사라졌다."],
        h_max=bh)
qx = cx(3)
T(s, qx - 0.02, by - 0.02, 0.6, 0.62, P("“", S(F_DISP, 48, ACC), ls=0.8), wrap=False, check=False)
qp = P("고르기 쉬운 가게가 다시 오고 싶은 가게였다.", S(F_QUOTE, 14, INK, spc=-0.2), ls=1.3)
qh = fit_h(qp, CW3 - 0.05)
T(s, qx, by + 0.36, CW3 - 0.05, qh + 0.04, qp)
T(s, qx, by + 0.42 + qh, CW3, 0.18, P("이수안, 성수 플래그십 점장", CAP), wrap=False, check=False)
hair(s, qx, qx + CW3, by + 0.72 + qh, RULE, 0.5)
qy = by + 0.86 + qh
prose(s, qx, qy, CW3, 6.5 - qy, [
    "남은 318개는 더 많이 팔렸다. 제품 하나가 올린 매출은 평균 3,930만 원에서 6,450만 원으로 64% 늘었다. 재고가 줄자 공방은 같은 물건을 더 자주, 더 적게 굽기 시작했다.",
    "대가도 있었다. 신제품을 기다리던 고객 일부는 떠났다. 그 빈자리는 재구매가 채웠다(11쪽)."], first_skip=False)
line(s, qx - GUT / 2, by - 0.05, qx - GUT / 2, 6.45, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 06 풀쿼트
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLEED, notes="[레이아웃 05 풀블리드 — 색면 풀쿼트] 버밀리언 방사 그라디언트 배경 위에 paper 인용문 38pt, 오른쪽 아래로 잘려 나가는 480pt 숫자(배경보다 한 단계 밝은 버밀리언)와 9pt 캡션. 덱에 한 장만 쓰는 쇼피스이므로 반복하지 마세요. 숫자는 인용문 속 숫자와 같아야 하고, 인용은 인터뷰에 실제로 있는 문장만 씁니다.")
bg(s, grad=[(0, "B4392F"), (1, "93281F")], kind="circle")
T(s, ML, 0.39, 4, 0.18, P([("OROT", S(F_SANSB, 7, PAPER, spc=1.8)), ("  ANNUAL 2026", S(F_SANS, 7, PAPER, spc=1.8))]), wrap=False, check=False)
runhead(s, "FEATURE  ·  만들지 않은 94개", color="EBC6C1")
rl = line(s, ML, 0.64, CR, 0.64, PAPER, 0.5)
line_alpha(rl, 0.35)
gst = S(F_DISP, 480, "BE493F", spc=-20)
gb = 6.55
T(s, 6.15, gb - base_off(480, 0.8), 8.2, 7.0, P("94", gst, ls=0.8), wrap=False, check=False, name="GIANT NUMBER")
T(s, cx(1) - 0.32, 1.16, 2.4, 2.6, P("“", S(F_DISP, 200, PAPER), ls=0.8), wrap=False, check=False)
qp = P("우리가 올해 가장 잘한 일은 만들지 않기로 한 94개의 물건이다.", S(F_QUOTE, 38, PAPER, spc=-0.8), ls=1.26)
qh = fit_h(qp, span(8))
T(s, cx(1), 2.62, span(8), qh + 0.05, qp)
ay = 2.62 + qh + 0.32
hair(s, cx(1), cx(1) + 0.7, ay, PAPER, 0.75)
T(s, cx(1), ay + 0.14, 6, 0.3, P([("윤도경", S(F_BODYS, 13, PAPER)), ("   오롯 리빙 대표  ·  인터뷰 07쪽", S(F_SANS, 8.5, "EBC6C1", spc=0.4))]),
  wrap=False, check=False)
T(s, ML, 6.62, span(6), 0.36, [P([("목록에서 빠진 94개  ", S(F_SANSB, 8, PAPER, spc=0.3)),
                                  ("도자 61 · 리넨 22 · 차·향 11 — 2025년 말 412개의 23%", S(F_SANS, 8, "EBC6C1"))])], check=False)
D.field_box(s.shapes, CR - 0.55, 6.96, 0.55, 0.24, S("playfairdisplay-400", 11.5, PAPER))

# ════════════════════════════════════════════════════════════════════
# 07 인터뷰 Q&A
# ════════════════════════════════════════════════════════════════════
s, ty = spread("“팔리는 것보다 남는 것을 고른다”", "INTERVIEW  —  윤도경, 오롯 리빙 대표", "FEATURE  ·  인터뷰",
               notes="[레이아웃 04 펼침면 — 인터뷰 Q&A] 인용형 헤드라인, 리드 문단, 2단 문답. 질문은 버밀리언 'Q' + 세리프 SemiBold, 답은 본문 세리프. 문답 한 쌍은 질문 2줄·답 6줄 안쪽으로 끊고, 왼쪽 이미지 자리는 인물 또는 작업 공간 사진으로 바꾸세요.")
plate(s, ML, 1.95, span(4) - 0.1, 4.15, "dark", "desk")
caption(s, ML, 6.2, span(4) - 0.1, "작업 책상", "반려한 시제품마다 날짜와 이유를 적은 종이가 붙어 있다.  사진 김하람")
RX = cx(4) + 0.05
lp = P("2019년 온라인 숍과 찻잔 열두 종으로 시작한 오롯은 7년 만에 매장 여섯 곳, 연 매출 205억 원의 브랜드가 됐다. 윤도경 대표를 성수 플래그십 3층 작업실에서 만났다.", S(F_DEK, 13, INK), ls=1.38)
lh = fit_h(lp, CR - RX)
T(s, RX, 1.95, CR - RX, lh + 0.04, lp)
qa = [[("제품 수를 줄이자는 결정은 어떻게 나왔나.", "재고표를 보다가 시작됐다. 2025년 말 기준으로 전체 제품의 23%가 1년 넘게 다시 생산되지 않았다. 공방은 그 물건들을 위해 유약과 틀을 계속 보관하고 있었다."),
       ("매출이 줄 거라는 걱정은 없었나.", "있었다. 그래서 한 번에 줄이지 않고 분기마다 스무 개 남짓씩 뺐다. 빠진 제품을 찾는 문의는 생각보다 적었고, 남은 제품의 재주문은 빨라졌다.")],
      [("해외 매장은 어떻게 보나.", "도쿄 기요스미점은 2025년 3월에 열었다. 첫해에는 한국인 관광객이 많았지만, 지금은 방문객의 79%가 현지 손님이다. 6월에 두 번째 매장을 연다."),
       ("2027년에 가장 신경 쓰는 일은.", "공방이다. 이천 공방을 증축해 월 생산량을 3,000점에서 4,500점으로 늘린다. 그래도 신제품은 ‘볕’ 다섯 가지뿐이다.")]]
qy0 = 1.95 + lh + 0.3
hair(s, RX, CR, qy0 - 0.14, RULE, 0.5)
qcw = (CR - RX - 0.35) / 2
for k, col in enumerate(qa):
    x = RX + k * (qcw + 0.35)
    yy = qy0
    for q, a in col:
        qpp = P(q, S(F_BODYS, 11, INK), ls=1.3)
        qhh = fit_h(qpp, qcw - 0.32)
        T(s, x, yy - 0.02, 0.3, 0.3, P("Q", S(F_HEADB, 14, ACC)), wrap=False, check=False)
        T(s, x + 0.32, yy, qcw - 0.32, qhh + 0.03, qpp)
        yy += qhh + 0.06
        app = P(a, BODY, ls=BODY_LS)
        ahh = fit_h(app, qcw - 0.32)
        T(s, x + 0.32, yy, qcw - 0.32, ahh + 0.03, app)
        yy += ahh + 0.22
    if k == 0:
        line(s, x + qcw + 0.175, qy0, x + qcw + 0.175, 6.4, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 08 메이커 — 비대칭 이미지 그리드
# ════════════════════════════════════════════════════════════════════
s, ty = dark_page("물건 뒤에는 세 사람의 손이 있다", "THE MAKERS", "FEATURE  ·  손의 사람들",
                  notes="[레이아웃 05 풀블리드 — 다크 메이커 그리드] 잉크 지면 위에 폭과 높이가 다른 이미지 자리 3개(5·3·4열)와 캡션 체계(직함 라벨·이름·설명·짧은 인용). 크기를 같게 맞추지 마세요 — 비대칭이 이 원형의 핵심입니다. 밝은 장 사이에 넣어 덱의 명암 리듬을 만듭니다.")
GY = 1.95
mk = [
    (cx(0), span(5), 3.45, "stone", "kiln", "CERAMICIST  ·  ICHEON", "백소연", "물결 찻잔과 2027년 ‘볕’ 컬렉션을 빚는다. 2019년 오롯의 첫 찻잔부터 함께했고, 공방의 가마 두 기를 직접 다룬다.", None),
    (cx(5), span(3), 2.55, "paper", "linen", "WEAVER  ·  GANGHWA", "마정우", "식탁보와 앞치마에 쓰는 리넨을 짠다. 한 필(30m)을 짜는 데 나흘이 걸린다.", "실이 고르지 않은 날은 짜지 않는다."),
    (cx(8), span(4), 2.0, "stone", "tins", "TEA BLENDER  ·  JEJU", "오하린", "제주 한림점 뒤편 작업실에서 블렌드 ‘정오’와 향 ‘숨’을 만든다. 찻잎은 계절마다 다시 고른다.", "같은 이름의 차도 봄과 가을의 맛이 다르다."),
]
for x, w, h, tone, scn, role, nm, desc, quote in mk:
    plate(s, x, GY, w, h, tone, scn)
    yy = GY + h + 0.14
    T(s, x, yy, w, 0.16, P(role, S(F_SANSB, 7, MUT, spc=1.3)), wrap=False, check=False)
    T(s, x, yy + 0.2, w, 0.34, P(nm, S(F_HEAD, 16, PAPER)), check=False)
    dpp = P(desc, S(F_BODY, 9.5, RULE), ls=1.4)
    dh = fit_h(dpp, w)
    T(s, x, yy + 0.56, w, dh + 0.04, dpp)
    if quote:
        qy = yy + 0.56 + dh + 0.16
        hair(s, x, x + 0.5, qy, ACC, 1.0)
        T(s, x, qy + 0.1, w, 0.5, P("“" + quote + "”", S(F_QUOTE, 11.5, PAPER), ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 09 한 그릇의 42일 — 공정 + 비례 시간 막대 + 수율
# ════════════════════════════════════════════════════════════════════
s, ty = spread("한 그릇이 식탁에 오르기까지 42일이 걸린다", "MAKING OF  —  이천 공방", "FEATURE  ·  한 그릇의 42일", tw=CW,
               notes="[레이아웃 04 펼침면 — 공정 다이어그램] 위는 같은 폭의 단계 5칸(로마 숫자·단계명·설명), 가운데는 일수에 비례한 시간 막대, 아래는 단계별 남은 수량. 단계 칸 경계와 시간 막대 경계를 잇는 사선 헤어라인은 일수를 바꾸면 함께 옮기세요(폭 = 전체 폭 × 일수/총일수). 가장 긴 단계 하나만 버밀리언.")
yd = dek(s, ty + 0.12, "이천 공방의 물결 찻사발 공정. 성형한 100개 가운데 82개가 매장에 나간다. 가장 오래 걸리는 단계는 18일이 걸리는 건조다.", w=span(9))
steps = [("I", "흙 준비", 6, "이천 흙과 백토를 섞어 거른 뒤 숙성한다.", None, None),
         ("II", "성형", 4, "물레로 빚고 굽을 깎는다. 한 사람이 하루 25개.", 100, None),
         ("III", "건조", 18, "그늘에서 천천히 말린다. 서두르면 갈라진다.", 91, "−9  균열"),
         ("IV", "소성", 9, "초벌 800℃, 재벌 1,250℃. 가마를 식히는 데만 사흘.", 84, "−7  변형"),
         ("V", "검수·포장", 5, "유약 흐름과 굽을 하나씩 본다.", 82, "−2  탈락")]
TOT = sum(st_[2] for st_ in steps)
SW = CW / 5
Y1 = yd + 0.38
hair(s, ML, CR, Y1, INK, 0.75)
for i, (rn, nm, d, desc, left, loss) in enumerate(steps):
    x = ML + i * SW
    key = rn == "III"
    xi = x + (0.0 if i == 0 else 0.2)
    T(s, xi, Y1 + 0.14, 1.2, 0.55, P(rn, S(F_DISP, 30, ACC if key else INK)), wrap=False, check=False)
    T(s, xi, Y1 + 0.74, SW - 0.3, 0.3, P([(nm, S(F_BODYS, 13.5, INK)), (f"   {d}일", S(F_SANS, 9, ACC if key else MUT))]), check=False)
    T(s, xi, Y1 + 1.08, SW - 0.36, 0.5, P(desc, S(F_BODY, 9.5, INK2), ls=1.38))
    if i:
        line(s, x, Y1 + 0.14, x, Y1 + 1.62, RULE, 0.5)
Y2 = Y1 + 1.86
T(s, ML, Y2 - 0.02, 2, 0.16, P("소요 기간 — 총 42일", LBLM), wrap=False, check=False)
TY, TH = Y2 + 0.36, 0.3
acc_d = 0
for i, (rn, nm, d, *_r) in enumerate(steps):
    x0 = ML + CW * acc_d / TOT
    w = CW * d / TOT
    key = rn == "III"
    B(s, x0, TY, w, TH, fill=ACC if key else INK, line=PAPER, lw=1.25,
      paras=P(f"{d}일", S("sourceserif4-400", 10, PAPER), a="c"), inset=0.02, inset_tb=0)
    # 단계 칸 → 시간 막대 연결 헤어라인
    line(s, ML + i * SW, Y1 + 1.68, x0, TY - 0.03, RULE, 0.5)
    T(s, x0 - 0.3, TY + TH + 0.05, 0.6, 0.16, P(str(acc_d), S(F_SANS, 7.5, MUT), a="c"), wrap=False, check=False)
    acc_d += d
line(s, CR, Y1 + 1.68, CR, TY - 0.03, RULE, 0.5)
T(s, CR - 0.6, TY + TH + 0.05, 0.6, 0.16, P("42일", S(F_SANS, 7.5, MUT), a="r"), wrap=False, check=False)
Y3 = TY + TH + 0.36
hair(s, ML, CR, Y3, RULE, 0.5)
T(s, ML, Y3 + 0.1, 2.4, 0.16, P("남은 그릇 — 성형 100개 기준", LBLM), wrap=False, check=False)
for i, (rn, nm, d, desc, left, loss) in enumerate(steps):
    x = ML + i * SW + (0.0 if i == 0 else 0.2)
    bw = SW - 0.95
    yb = Y3 + 0.42
    if left is None:
        T(s, x, yb - 0.12, 1.2, 0.3, P("—", S(F_DISP, 18, RULE)), wrap=False, check=False)
        continue
    B(s, x, yb, bw, 0.11, fill=PAPER2)
    B(s, x, yb, bw * left / 100, 0.11, fill=INK)
    T(s, x + bw + 0.08, yb - 0.18, 0.7, 0.4, P(str(left), S(F_DISP, 19, INK)), wrap=False, check=False)
    if loss:
        T(s, x, yb + 0.17, bw, 0.18, P(loss, S(F_SANS, 7.5, MUT)), wrap=False, check=False)
source(s, ML, 6.62, span(9), note="2026년 10월 물결 찻사발 1회 생산분(성형 100개) 기준. 일수는 작업일이 아니라 달력 기준.",
       src="오롯 이천 공방 생산 일지")

# ════════════════════════════════════════════════════════════════════
# 10 섹션 오프너 (다크)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLEED, notes="[레이아웃 05 풀블리드 — 다크 오프너] 잉크 배경에 124pt 'The Year in Data', 오른쪽 위에서 화면 밖으로 퍼지는 시그니처 모티프(볕과 물결), 왼쪽 아래 이 장의 핵심 수치(연 매출 2021–2026) 추상 막대 6개(마지막만 버밀리언), 오른쪽 아래 기사 목록. 쪽 번호는 슬라이드 번호 필드입니다.")
bg(s, INK)
ripple(s, 10.75, 1.95, 0.6, n=20, gap=0.27, ring=PAPER, a0=0.34, a1=0.03, lw=0.6, halo_r=1.9)
T(s, ML, 0.39, 4, 0.18, P([("OROT", S(F_SANSB, 7, PAPER, spc=1.8)), ("  ANNUAL 2026", S(F_SANS, 7, PAPER, spc=1.8))]), wrap=False, check=False)
runhead(s, "THE YEAR IN DATA", color=MUT)
hl = line(s, ML, 0.64, CR, 0.64, PAPER, 0.5)
line_alpha(hl, 0.25)
kicker(s, ML, 0.86, "SECTION 02", st=S(F_SANSB, 8, ACC_T, spc=1.5))
TYY = 0.92
T(s, ML - 0.06, TYY, span(9), 3.8, P("The Year\nin Data", S(F_DISP, 124, PAPER, spc=-3.5), ls=0.86), wrap=False, check=False, name="SECTION WORD")
tb2 = TYY + base_off(124, 0.86) + 124 * 1.2 * 0.86 / 72
T(s, ML, tb2 + 0.42, span(6), 0.6, P("숫자로 본 2026", S(F_HEAD, 30, PAPER, spc=-0.6)), check=False)
dp = P("매출과 고객, 매장, 제품. 모든 수치는 2026년 연간 잠정 실적이다.", S(F_DEK, 12.5, RULE), ls=1.4)
T(s, ML, tb2 + 1.08, span(6), fit_h(dp, span(6)) + 0.04, dp)
bx0, bw_, bg_, bmax, bbase = ML, 0.3, 0.16, 0.78, 6.72
for i, v in enumerate(rv):
    hh = bmax * v / 205
    B(s, bx0 + i * (bw_ + bg_), bbase - hh, bw_, hh, fill=ACC if i == 5 else DARK2)
T(s, bx0 + 6 * (bw_ + bg_) + 0.08, bbase - bmax - 0.1, 2.2, 0.5, P([("205", S(F_DISP, 26, PAPER, spc=-0.5)), ("  억 원", S(F_SANS, 8, MUT))]),
  wrap=False, check=False)
T(s, bx0 + 6 * (bw_ + bg_) + 0.08, bbase - bmax + 0.38, 2.6, 0.18, P("2026년 매출 — 2021년의 4.3배", S(F_SANS, 7.5, MUT)), wrap=False, check=False)
RX = cx(8)
T(s, RX, 3.62, span(4), 0.16, P("이 장에 실린 것", S(F_SANSB, 7, RULE, spc=1.3)), wrap=False, check=False)
hair(s, RX, CR, 3.86, PAPER, 0.75)
yy = 3.86
for pg, t, d in (("11", "다시 찾아온 고객", "46%"), ("12", "매출 205억 원", "5년 동안 네 배"),
                 ("13", "재구매의 곡선", "여덟 분기 연속"), ("14", "오롯 지수", "열 개의 숫자"),
                 ("15", "무엇을, 어디서", "품목과 채널"), ("16", "여섯 개의 매장", "매장별 성적표")):
    T(s, RX, yy + 0.07, 0.55, 0.32, P(pg, S(F_DISP, 15, PAPER)), wrap=False, check=False)
    T(s, RX + 0.55, yy + 0.11, span(4) - 0.55, 0.24, P([(t, S(F_BODYS, 10.5, PAPER)), ("   " + d, S(F_SANS, 7.5, MUT))]), check=False)
    yy += 0.46
    hl = line(s, RX, yy, CR, yy, PAPER, 0.5)
    line_alpha(hl, 0.2)
D.field_box(s.shapes, CR - 0.55, 6.96, 0.55, 0.24, S("playfairdisplay-400", 11.5, PAPER))

# ════════════════════════════════════════════════════════════════════
# 11 큰 숫자
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_SPREAD, notes="[레이아웃 04 펼침면 — 큰 숫자] 290pt 숫자 하나와 같은 기준선의 버밀리언 단위(%), 숫자 뒤로 퍼지는 물결 동심원(시그니처 모티프의 변주), 9pt 캡션, 오른쪽 결론 헤드라인과 근거 두 개. 숫자는 13쪽 라인 차트 마지막 점과 같아야 합니다. KPI 타일로 늘어놓지 말고 숫자는 한 장에 하나만.")
runhead(s, "THE YEAR IN DATA  ·  고객")
kicker(s, ML, 0.84, "다시 찾아온 고객  —  2026년 4분기")
bst = S(F_DISP, 290, INK, spc=-10)
bnw = text_fit_w([P("46", bst)])
BY0 = 1.06
base_ = BY0 + base_off(290, 0.8)
ripple(s, ML - 0.12 + bnw / 2, base_ - 1.0, 0.0, n=14, gap=0.34, ring=RULE, a0=0.95, a1=0.12, lw=0.6,
       disc=False, halo=False, r0=1.45)
T(s, ML - 0.12, BY0, bnw + 0.4, 4.2, P("46", bst, ls=0.8), wrap=False, check=False, name="BIG NUMBER")
T(s, ML - 0.12 + bnw + 0.02, base_ - base_off(120, 0.8), 1.8, 1.8, P("%", S(F_DISP, 120, ACC), ls=0.8), wrap=False, check=False)
hair(s, ML, ML + span(6), 5.22, INK, 0.75)
T(s, ML, 5.32, span(6), 0.2, P([("재구매 고객 매출 비중", S(F_SANSB, 9, INK, spc=0.3)), ("   2026년 4분기 · 2년 전 33%", S(F_SANS, 9, MUT))]),
  wrap=False, check=False)
ph = s.shapes.title
place(ph, cx(7), 1.12, span(5), 1.7)
hp = P("4분기 매출의 46%는 다시 찾아온 고객에게서 나왔다", S(F_HEAD, 26, INK, spc=-0.6), ls=1.12)
fill_tf(ph.text_frame, hp)
exact(ph.text_frame)
_check_fit(hp, span(5), 1.7, label="bignum title")
facts = [("33", "→ 46%", "2024년 4분기와 비교하면 13%p 높다. 멤버십 ‘오롯 노트’를 시작한 2025년 2분기부터 오름폭이 커졌다."),
         ("16", "%p", "같은 분기 리빙 브랜드 공동 패널 평균(30%)과의 차이. 2년 전에는 6%p였다.")]
yy = 3.05
for big, unit, tx in facts:
    hair(s, cx(7), CR, yy, RULE, 0.5)
    T(s, cx(7), yy + 0.1, span(5), 0.62, P([(big, S(F_DISP, 34, INK, spc=-0.8)), (" " + unit, S(F_SANS, 10, MUT, spc=0.3))]), wrap=False, check=False)
    tp = P(tx, S(F_BODY, 10.5, INK2), ls=1.42)
    th = fit_h(tp, span(5))
    T(s, cx(7), yy + 0.78, span(5), th + 0.04, tp)
    yy += 0.9 + th + 0.22
source(s, ML, 6.6, span(9), note="재구매 고객 = 해당 분기 이전에 한 번 이상 구매한 회원. 매출 기준.",
       src="오롯 CRM, 리빙 브랜드 공동 패널(국내 14개사)")

# ════════════════════════════════════════════════════════════════════
# 12 세로 막대 — 연 매출 (네이티브 차트)
# ════════════════════════════════════════════════════════════════════
s, ty = spread("매출은 5년 만에 네 배 넘게 늘었다", "THE YEAR IN DATA  ·  매출", "THE YEAR IN DATA  ·  매출 205억 원",
               notes="[레이아웃 04 펼침면 — 히어로 막대 차트] 콘텐츠 폭 전체를 쓰는 네이티브 막대 차트(우클릭 > 데이터 편집). 막대는 잉크, 기준 연도 하나만 버밀리언, 값 라벨 Playfair 22pt. 낮은 막대 위 빈 공간에 연평균 성장률(큰 숫자)과 증가분 내역을 주석으로 얹고, 차트 아래에 전년 대비·새 매장 행을 둡니다. 값을 바꾸면 주석 행의 위치와 숫자를 함께 고치세요.")
years = ["2021", "2022", "2023", "2024", "2025", "2026"]
cd = CategoryChartData()
cd.categories = years
cd.add_series("매출(억 원)", rv, number_format='0')
CX0, CY, CWd, CH = ML, 1.78, CW, 4.4
PL = (0.0, 0.06, 1.0, 0.74)
VMAX, GAP = 230, 80
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX0), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face="arial", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK2, 9.5, line=INK, lw=0.75, face="arial")
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, INK)
fill_of(ser.points[5].format, ACC)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(22), rgb(INK), "Playfair Display"
pdl = ser.points[5].data_label
pdl.font.size, pdl.font.color.rgb, pdl.font.name = Pt(22), rgb(ACC), "Playfair Display"
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch, ea="Pretendard", latin="Arial")
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX0, CY, CWd, CH, PL, 6, GAP, VMAX)
AX = ML
T(s, AX, 1.86, 3.0, 0.16, P("연평균 성장률  ·  2021 → 2026", S(F_SANSB, 7, MUT, spc=1.2)), wrap=False, check=False)
T(s, AX - 0.04, 2.0, 3.2, 0.9, P([("+33.7", S(F_DISP, 56, INK, spc=-2)), ("%", S(F_DISP, 24, INK))]), wrap=False, check=False)
T(s, AX, 3.04, 2.8, 0.2, P("48억 원 → 205억 원, 4.3배", S(F_SANS, 8.5, INK2)), wrap=False, check=False)
IX, iy = 3.75, 1.86
T(s, IX, iy, 2.6, 0.16, P("2026년 증가분 43억 원", S(F_SANSB, 7, MUT, spc=1.2)), wrap=False, check=False)
hair(s, IX, IX + 2.6, iy + 0.25, INK, 0.75)
yy = iy + 0.34
for nm, v in (("온라인 자사몰", 20), ("직영 매장", 16), ("홀세일", 7)):
    T(s, IX, yy, 1.1, 0.22, P(nm, S(F_BODY, 9.5, INK)), wrap=False, check=False)
    B(s, IX + 1.12, yy + 0.08, 0.85 * v / 20, 0.08, fill=INK)
    T(s, IX + 1.95, yy - 0.02, 0.65, 0.24, P(f"+{v}억", S("sourceserif4-400", 10, INK), a="r"), wrap=False, check=False)
    yy += 0.29
line(s, IX - 0.25, iy + 0.02, IX - 0.25, iy + 1.2, RULE, 0.5)
hair(s, ML, CR, 5.62, RULE, 0.5)
T(s, ML, 5.7, 1.0, 0.16, P("전년 대비", S(F_SANSB, 7, MUT, spc=1.0)), wrap=False, check=False)
for i in range(1, 6):
    g_ = (rv[i] / rv[i - 1] - 1) * 100
    T(s, cc(i) - 0.6, 5.68, 1.2, 0.2, P(f"+{g_:.1f}%", S("sourceserif4-600" if i == 5 else "sourceserif4-400", 10, ACC if i == 5 else INK2), a="c"),
      wrap=False, check=False)
hair(s, ML, CR, 5.95, RULE, 0.5)
T(s, ML, 6.03, 1.0, 0.16, P("새 매장", S(F_SANSB, 7, MUT, spc=1.0)), wrap=False, check=False)
for i, nm in ((0, "연희"), (1, "부산 전포"), (2, "제주 한림"), (4, "도쿄 기요스미"), (5, "대전 소제")):
    B(s, cc(i) - 0.035, 6.06, 0.07, 0.07, fill=INK, shape="oval")
    T(s, cc(i) - 0.8, 6.16, 1.6, 0.16, P(nm, S(F_SANS, 7.5, INK2), a="c"), wrap=False, check=False)
hair(s, ML, CR, 6.42, RULE, 0.5)
source(s, ML, 6.6, span(9), note="2026년은 잠정 실적, 단위 억 원. 새 매장은 개점 연도에 표시.", src="오롯 리빙 재무팀")

# ════════════════════════════════════════════════════════════════════
# 13 라인 — 재구매 비중 (네이티브 차트)
# ════════════════════════════════════════════════════════════════════
s, ty = spread("재구매 비중은 여덟 분기 연속 올랐다", "THE YEAR IN DATA  ·  재구매", "THE YEAR IN DATA  ·  재구매의 곡선",
               notes="[레이아웃 04 펼침면 — 라인 차트 + 주석] 라인은 네이티브 차트. 자사 잉크 2pt, 비교 계열 muted 1pt, 마지막 점만 버밀리언. 차트 위 숫자 1·2·3은 오른쪽 '읽는 법' 주석과 짝을 이루는 도형이므로 값을 바꾸면 위치를 함께 옮기세요.")
yd = dek(s, ty + 0.12, "멤버십 ‘오롯 노트’를 시작한 2025년 2분기 이후 오름폭이 커졌다. 같은 기간 리빙 브랜드 패널 평균은 27%에서 30%로 3%p 오르는 데 그쳤다.", w=span(8))
own = [31, 32, 34, 33, 35, 37, 38, 40, 41, 43, 44, 46]
pan = [26, 26, 27, 27, 27, 28, 28, 28, 29, 29, 29, 30]
cd = CategoryChartData()
cd.categories = ["1Q", "2Q", "3Q", "4Q"] * 3
cd.add_series("오롯", own)
cd.add_series("리빙 브랜드 패널 평균", pan)
CX0, CY, CWd, CH = ML, yd + 0.45, span(8) + 0.1, 6.15 - (yd + 0.45)
T(s, CX0, CY - 0.3, 6, 0.24, P([("재구매 고객 매출 비중, 분기별", S(F_BODYS, 11.5, INK)), ("   %", S(F_SANS, 8.5, MUT))]), wrap=False, check=False)
PL = (0.06, 0.1, 0.80, 0.78)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX0), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face="arial", plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 8, face="arial")
va.maximum_scale, va.minimum_scale, va.major_unit = 50, 20, 10
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '0"%"', False
axis_style(ch.category_axis, MUT, 8.5, line=INK, lw=0.75, face="arial")
for k, (col, wdt) in enumerate(((INK, 2.0), (MUT, 1.0))):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wdt)
    if k == 1:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    sr.marker.style = XL_MARKER_STYLE.NONE
    lp = sr.points[11]
    lp.marker.style = XL_MARKER_STYLE.CIRCLE
    lp.marker.size = 7 if k == 0 else 5
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(ACC if k == 0 else MUT)
    lp.marker.format.line.color.rgb = rgb(PAPER)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, ea="Pretendard", latin="Arial")
X0, Y0, W0, H0 = CX0 + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
pxl = lambda i: X0 + W0 / 12 * (i + 0.5)
pyl = lambda v: Y0 + H0 * (1 - (v - 20) / 30)
for k, yr in enumerate(("2024", "2025", "2026")):
    T(s, X0 + W0 / 3 * k, Y0 + H0 + 0.26, W0 / 3, 0.16, P(yr, S(F_SANSB, 7.5, INK2, spc=0.6), a="c"), wrap=False, check=False)
    if k:
        line(s, X0 + W0 / 3 * k, Y0 + H0 + 0.02, X0 + W0 / 3 * k, Y0 + H0 + 0.4, RULE, 0.5)
ripple(s, pxl(11), pyl(46), 0.0, n=4, gap=0.1, ring=ACC, a0=0.75, a1=0.15, lw=0.5, disc=False, halo=False, r0=0.02)
T(s, pxl(11) + 0.5, pyl(46) - 0.2, 1.4, 0.4, [P("오롯", S(F_BODYS, 9.5, INK)), P("46%", S("sourceserif4-600", 13, ACC))], check=False)
T(s, pxl(11) + 0.5, pyl(30) - 0.1, 1.5, 0.4, [P("패널 평균", S(F_BODYS, 9.5, MUT)), P("30%", S("sourceserif4-400", 12, MUT))], check=False)
T(s, pxl(0) - 0.6, pyl(31) - 0.12, 0.5, 0.2, P("31%", S("sourceserif4-400", 10, INK), a="r"), wrap=False, check=False)
xm = X0 + W0 / 12 * 5
line(s, xm, Y0 - 0.05, xm, Y0 + H0, MUT, 0.5, dash="dash")
T(s, xm + 0.06, Y0 - 0.08, 2.6, 0.2, P("2025.04  멤버십 ‘오롯 노트’ 시작", S(F_SANS, 7.5, INK2)), wrap=False, check=False)
marks = [(3, 33, "1", -0.36), (5, 37, "2", -0.36), (11, 46, "3", -0.4)]
for i, v, n, dy in marks:
    xx_, yy_ = pxl(i), pyl(v)
    line(s, xx_, yy_ - 0.08, xx_, yy_ + dy + 0.16, INK, 0.5)
    T(s, xx_ - 0.15, yy_ + dy - 0.1, 0.3, 0.24, P(n, S(F_HEADB, 11, INK), a="c"), wrap=False, check=False)
RX = cx(9) - 0.1
T(s, RX, CY - 0.3, CR - RX, 0.18, P("읽는 법", LBL), wrap=False, check=False)
hair(s, RX, CR, CY - 0.05, INK, 0.75)
notes_ = [("1", "2024년 4분기 33%", "연말 선물 수요로 신규 고객이 몰려 비중이 잠시 낮아졌다."),
          ("2", "2025년 2분기 37%", "멤버십 도입 첫 분기. 이후 분기마다 1~2%p씩 올랐다."),
          ("3", "2026년 4분기 46%", "2년 전보다 13%p 높다. 패널 평균과의 차이는 16%p.")]
yy = CY + 0.08
for n, hd, tx in notes_:
    T(s, RX, yy - 0.02, 0.3, 0.3, P(n, S(F_HEADB, 14, INK)), wrap=False, check=False)
    T(s, RX + 0.32, yy, CR - RX - 0.32, 0.24, P(hd, S(F_BODYS, 10.5, INK)), check=False)
    tp = P(tx, S(F_BODY, 9.5, INK2), ls=1.4)
    th = fit_h(tp, CR - RX - 0.32)
    T(s, RX + 0.32, yy + 0.27, CR - RX - 0.32, th + 0.04, tp)
    yy += 0.27 + th + 0.22
    hair(s, RX + 0.32, CR, yy - 0.1, RULE, 0.5)
source(s, ML, 6.6, span(9), note="재구매 고객 = 해당 분기 이전에 한 번 이상 구매한 회원. 세로축은 20%에서 시작.",
       src="오롯 CRM, 리빙 브랜드 공동 패널(국내 14개사)")

# ════════════════════════════════════════════════════════════════════
# 14 도넛 + 100% 누적 막대 (네이티브 차트 2종)
# ════════════════════════════════════════════════════════════════════
s, ty = spread("차와 향이 가장 빨리 컸다", "THE YEAR IN DATA  ·  매출 구성", "THE YEAR IN DATA  ·  무엇을, 어디서",
               notes="[레이아웃 04 펼침면 — 도넛 + 100% 누적 막대] 두 차트 모두 네이티브. 도넛은 조각 3개까지, 가장 빨리 큰 품목 하나만 버밀리언. 도넛 바깥 라벨과 가운데 합계는 도형이므로 값을 바꾸면 함께 고치세요. 누적 막대의 값은 비율(합 100)로 입력합니다.")
yd = dek(s, ty + 0.12, "2026년 차·향 매출은 45억 원으로 50% 늘었다. 채널에서는 온라인 비중이 2년 만에 34%에서 40%로 올랐지만, 매출의 47%는 여전히 매장에서 나온다.", w=span(8))
cats = [("도자", 90, 75, INK), ("리넨", 70, 57, MUT), ("차·향", 45, 30, ACC)]
TOTC = sum(c[1] for c in cats)
cd = CategoryChartData()
cd.categories = [c[0] for c in cats]
cd.add_series("2026 매출(억 원)", [c[1] for c in cats])
DS = 3.1
DCX, DCY = ML + 3.0, yd + 0.95 + DS / 2
T(s, ML, yd + 0.42, 5, 0.24, P([("품목별 매출, 2026", S(F_BODYS, 11.5, INK)), ("   억 원 · 비중 · 전년 대비", S(F_SANS, 8.5, MUT))]), wrap=False, check=False)
hair(s, ML, ML + span(6), yd + 0.76, INK, 0.75)
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX - DS / 2), E(DCY - DS / 2), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face="arial", plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "66")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
sr = ch.plots[0].series[0]
for i, c in enumerate(cats):
    pt = sr.points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(c[3])
    pt.format.line.color.rgb = rgb(PAPER)
    pt.format.line.width = Pt(2)
chart_fonts(ch, ea="Pretendard", latin="Arial")
for k_, rr_ in enumerate((DS / 2 + 0.1, DS / 2 + 0.22, DS / 2 + 0.34)):
    o_ = B(s, DCX - rr_, DCY - rr_, 2 * rr_, 2 * rr_, line=RULE, lw=0.5, shape="oval")
    line_alpha(o_, (0.9, 0.55, 0.25)[k_])
T(s, DCX - 0.9, DCY - 0.36, 1.8, 0.5, P("205", S(F_DISP, 34, INK, spc=-0.5), a="c"), wrap=False, check=False)
T(s, DCX - 0.9, DCY + 0.16, 1.8, 0.18, P("억 원, 2026", S(F_SANS, 8, MUT), a="c"), wrap=False, check=False)
acc_s = 0
R = DS / 2
for nm, v, v0, col in cats:
    sh_ = v / TOTC
    mid = (acc_s + sh_ / 2) * 2 * math.pi
    acc_s += sh_
    ex, ey = DCX + (R + 0.12) * math.sin(mid), DCY - (R + 0.12) * math.cos(mid)
    right = math.sin(mid) >= 0
    lx = ex + (0.32 if right else -0.32)
    line(s, DCX + (R - 0.05) * math.sin(mid), DCY - (R - 0.05) * math.cos(mid), ex, ey, MUT, 0.5)
    line(s, ex, ey, lx, ey, MUT, 0.5)
    pct = round(v / TOTC * 100)
    yo = round((v / v0 - 1) * 100)
    tx_ = lx + 0.06 if right else lx - 1.56
    al = "l" if right else "r"
    T(s, tx_, ey - 0.3, 1.5, 0.62, [P([(nm + "  ", S(F_BODYS, 11, INK)), (f"{pct}%", S("sourceserif4-600", 11, ACC if col == ACC else INK))], a=al),
                                     P(f"{v}억 원 · +{yo}%", S(F_SANS, 8, MUT), a=al)], check=False)
RX = cx(7)
T(s, RX, yd + 0.42, span(5), 0.24, P([("판매 채널 구성", S(F_BODYS, 11.5, INK)), ("   %", S(F_SANS, 8.5, MUT))]), wrap=False, check=False)
hair(s, RX, CR, yd + 0.76, INK, 0.75)
chs = [("직영 매장", [55, 47], INK, PAPER), ("온라인 자사몰", [34, 40], MUT, PAPER), ("홀세일", [11, 13], RULE, INK)]
cd = CategoryChartData()
cd.categories = ["2024", "2026"]
for nm, vals, *_ in chs:
    cd.add_series(nm, vals)
BY, BH = yd + 1.25, 1.75
PLB = (0.1, 0.02, 0.9, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(RX), E(BY), E(span(5)), E(BH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, face="arial", plot_layout=PLB)
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, INK, 9.5, face="arial")
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 100
for k, (nm, vals, fc, tc) in enumerate(chs):
    sr = pl.series[k]
    fill_of(sr.format, fc, line=PAPER, lw=1.25)
    d_ = sr.data_labels
    d_.show_value = True
    d_.number_format, d_.number_format_is_linked = '0"%"', False
    d_.position = XL_LABEL_POSITION.CENTER
    d_.font.size, d_.font.color.rgb, d_.font.name = Pt(11), rgb(tc), "Source Serif 4"
chart_fonts(ch, ea="Pretendard", latin="Arial")
bx_l, bx_w = RX + PLB[0] * span(5), PLB[2] * span(5)
acc_p = 0
for nm, vals, fc, tc in chs:
    T(s, bx_l + bx_w * acc_p / 100, BY - 0.24, 1.6, 0.18, P(nm, S(F_SANS, 7.5, INK2)), wrap=False, check=False)
    acc_p += vals[0]
ny_ = BY + BH + 0.2
hair(s, RX, CR, ny_, RULE, 0.5)
for k, (lab_, val_) in enumerate((("온라인", "+6%p"), ("매장", "−8%p"), ("홀세일", "+2%p"))):
    x = RX + k * span(5) / 3
    T(s, x, ny_ + 0.1, span(5) / 3, 0.44, [P(val_, S(F_DISP, 17, INK)), P(lab_ + " 비중 변화", S(F_SANS, 7.5, MUT))], check=False)
source(s, ML, 6.6, span(9), note="2026년 잠정 실적, 억 원. 비중은 반올림. 전년 대비는 2025년(도자 75억·리넨 57억·차·향 30억 원) 기준.",
       src="오롯 리빙 재무팀")

# ════════════════════════════════════════════════════════════════════
# 15 매장 성적표 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s, ty = spread("제주 한림점이 가장 빨리 자랐다", "THE YEAR IN DATA  ·  매장", "THE YEAR IN DATA  ·  여섯 개의 매장",
               notes="[레이아웃 04 펼침면 — 매장 표] 네이티브 표. 헤더는 Arial 대문자 라벨, 숫자는 Source Serif 4 오른쪽 정렬, 행 구분 0.5pt 헤어라인, 합계 행 위 잉크 룰. 강조는 증감 칸 하나만 버밀리언. ㎡당 매출 미니 막대는 도형이라 값을 바꾸면 길이를 함께 조정합니다.")
yd = dek(s, ty + 0.12, "2025년 한 해를 온전히 영업한 네 매장 가운데 제주 한림점의 매출이 27% 늘어 가장 빨랐다. 성수 플래그십은 매장 매출의 40%를 맡는다.", w=span(8))
stores = [("성수 플래그십", "서울", "2020.04", 210, 186, 34, 38),
          ("연희", "서울", "2021.09", 120, 92, 17, 18),
          ("부산 전포", "부산", "2022.05", 150, 81, 14, 16),
          ("제주 한림", "제주", "2023.07", 180, 63, 11, 14),
          ("도쿄 기요스미", "도쿄", "2025.03", 95, 38, 4, 7),
          ("대전 소제", "대전", "2026.10", 110, 14, None, 3)]
cols = [2.6, 1.15, 1.05, 1.4, 1.25, 1.25, 1.15]
cols.append(CW - sum(cols))
rows_h = [0.52] + [0.42] * 6 + [0.46]
TY0 = yd + 0.38
tb = Table(s, ML, TY0, cols, rows_h)
heads = [("매장", "l"), ("개점", "l"), ("면적 ㎡", "r"), ("방문객 천 명", "r"), ("매출 2025", "r"), ("매출 2026", "r"), ("증감", "r"), ("㎡당 매출 만 원", "r")]
for c, (h_, al) in enumerate(heads):
    tcell(tb, 0, c, P(h_, S(F_SANSB, 7, MUT, spc=1.0), a=al), anchor="b", mb=0.08)
NUM = lambda st_c=INK, w_=400: S(f"sourceserif4-{w_}", 11, st_c)
maxsq = max(st_[6] / st_[3] * 10000 for st_ in stores)
for r, (nm, city, op, area, vis, r25, r26) in enumerate(stores, 1):
    tcell(tb, r, 0, P([(nm, S(F_BODYS, 11, INK)), ("  " + city, S(F_SANS, 7.5, MUT))]))
    tcell(tb, r, 1, P(op, S(F_SANS, 8.5, INK2)))
    tcell(tb, r, 2, P(N(area), NUM(), a="r"))
    tcell(tb, r, 3, P(N(vis), NUM(), a="r"))
    tcell(tb, r, 4, P(N(r25) if r25 else "—", NUM(INK2 if r25 else MUT), a="r"))
    tcell(tb, r, 5, P(N(r26), NUM(INK, 600), a="r"))
    full = op < "2025"
    if full:
        g_ = round((r26 / r25 - 1) * 100)
        tcell(tb, r, 6, P(f"+{g_}%", NUM(ACC, 600) if nm == "제주 한림" else NUM(), a="r"))
    else:
        tcell(tb, r, 6, P("신규", S(F_SANS, 8, MUT), a="r"))
    sq = r26 / area * 10000
    tcell(tb, r, 7, P(N(round(sq, -1)) if op < "2026" else "—", NUM(), a="r"))
    tb.hline(r, RULE, 0.5)
tot = (sum(x[3] for x in stores), sum(x[4] for x in stores), sum(x[5] or 0 for x in stores), sum(x[6] for x in stores))
rT = len(rows_h) - 1
tcell(tb, rT, 0, P("합계 · 6개 매장", S(F_BODYS, 11, INK)))
tcell(tb, rT, 1, P("", SRC))
tcell(tb, rT, 2, P(N(tot[0]), NUM(INK, 600), a="r"))
tcell(tb, rT, 3, P(N(tot[1]), NUM(INK, 600), a="r"))
tcell(tb, rT, 4, P(N(tot[2]), NUM(INK, 600), a="r"))
tcell(tb, rT, 5, P(N(tot[3]), NUM(INK, 600), a="r"))
tcell(tb, rT, 6, P(f"+{round((tot[3] / tot[2] - 1) * 100)}%", NUM(INK, 600), a="r"))
tcell(tb, rT, 7, P(N(round(tot[3] / tot[0] * 10000, -1)), NUM(INK, 600), a="r"))
tb.hline(0, INK, 0.75)
tb.hline(rT, INK, 0.75, side="T")
tb.hline(rT, RULE, 0.5)
tb.finalize()
for r, (nm, city, op, area, vis, r25, r26) in enumerate(stores, 1):
    if op >= "2026":
        continue
    x, y, w, h = tb.cell_xy(r, 7)
    sq = r26 / area * 10000
    B(s, x + 0.1, y + h / 2 - 0.035, 0.75 * sq / maxsq, 0.07, fill=INK if nm == "성수 플래그십" else RULE)
source(s, ML, 6.6, span(10), note="매출 단위 억 원, 2026년 잠정. 방문객은 매장 입구 계수기 기준. 증감은 2025년 한 해를 온전히 영업한 매장만 표기. 대전 소제점은 2026년 10월 개점(3개월 영업)으로 ㎡당 매출 제외, 합계에는 포함.",
       src="오롯 리테일팀")

# ════════════════════════════════════════════════════════════════════
# 16 오롯 지수 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s, ty = dark_page("열 개의 숫자로 2026년을 적는다", "THE YEAR IN DATA  ·  INDEX", "THE YEAR IN DATA  ·  오롯 지수",
                  notes="[레이아웃 05 풀블리드 — 다크 인덱스 표] 한 줄 진술과 숫자 하나를 짝지은 매거진식 숫자 목록(네이티브 표, 잉크 지면). 숫자는 Playfair 24pt, 단위는 9pt로 크기를 대비시킵니다. 괄호 안 쪽 번호는 그 숫자가 처음 나오는 슬라이드이며 값이 같아야 합니다. 10행을 넘기지 마세요.")
dp = P("이번 호에 실린 숫자 가운데 열 개를 골랐다. 괄호 안은 그 숫자가 나오는 쪽이다.", S(F_DEK, 13, RULE), ls=DEK_LS)
T(s, ML, ty + 0.12, span(8), fit_h(dp, span(8)) + 0.04, dp)
yd = ty + 0.12 + fit_h(dp, span(8))
idx = [("2026년 매장과 온라인에서 팔린 찻잔", "48,200", "개"),
       ("그중 물결 찻잔의 비중", "61", "%"),
       ("한 그릇이 식탁에 오르기까지 걸리는 날 (9쪽)", "42", "일"),
       ("성형한 그릇 100개 가운데 매장에 나가는 그릇 (9쪽)", "82", "개"),
       ("2026년 목록에서 뺀 제품 (6쪽)", "94", "개"),
       ("제품 하나가 올린 평균 매출 (5쪽)", "6,450", "만 원"),
       ("여섯 개 매장의 연간 방문객 (16쪽)", "47.4", "만 명"),
       ("도쿄 기요스미점 방문객 가운데 현지 고객 (7쪽)", "79", "%"),
       ("4분기 매출 가운데 재구매 고객의 몫 (11쪽)", "46", "%"),
       ("리넨 한 필(30m)을 짜는 데 걸리는 날 (8쪽)", "4", "일")]
TY0 = yd + 0.34
ix = cx(2)
rh = (6.5 - TY0) / len(idx)
tb = Table(s, ix, TY0, [0.55, CR - ix - 0.55 - 2.6, 2.6], [rh] * len(idx))
for r, (st_, v, u) in enumerate(idx):
    key = r == 8
    tcell(tb, r, 0, P(f"{r + 1:02d}", S(F_SANSB, 7.5, MUT, spc=0.6)))
    tcell(tb, r, 1, P(st_, S(F_BODY, 12, PAPER)))
    tcell(tb, r, 2, P([(v, S(F_DISP, 24, ACC_T if key else PAPER, spc=-0.5)), (" " + u, S(F_BODY, 9, MUT))], a="r", ls=0.95))
    tb.hline(r, DARK2, 0.5)
tb.hline(0, PAPER, 0.75, side="T")
tb.finalize()
T(s, ML, TY0 + 0.12, span(2) - 0.1, 2.2, [P("INDEX", S(F_SANSB, 7, MUT, spc=1.6), sa=6),
                                          P("한 해를 요약하는 방법은 여러 가지다. 우리는 셀 수 있는 것부터 셌다.", S(F_BODY, 9.5, RULE), ls=1.45)])
T(s, ML, 6.62, span(10), 0.3, [P([("주  ", S(F_SANSB, 7.5, RULE)), ("찻잔 판매량은 낱개 기준(세트는 구성 수로 환산). 방문객 비중은 도쿄 기요스미점 결제 국적 기준.  ", S(F_SANS, 7.5, MUT)),
                                  ("출처  ", S(F_SANSB, 7.5, RULE)), ("오롯 리빙 재무팀·리테일팀·이천 공방", S(F_SANS, 7.5, MUT))], ls=1.25)])

# ════════════════════════════════════════════════════════════════════
# 17 컬렉션 지도 — 2×2 매트릭스
# ════════════════════════════════════════════════════════════════════
s, yt = side("‘볕’은 값은 낮고 손은 많이 가는 칸에 들어간다", "NEXT  ·  COLLECTION MAP", "NEXT  ·  컬렉션 지도",
             notes="[레이아웃 02 사이드 헤드 — 2×2 매트릭스] 가운데 십자 축(0.5pt 잉크)과 헤어라인 테두리, 핵심 사분면 하나만 옅은 음영, 점 하나만 버밀리언. 점 좌표 = 원점 + 값/최댓값 × 한 변(4.6in). 축 기준값(7만 5천 원·50%)을 바꾸면 사분면 이름도 고치세요.",
             dek="기존 컬렉션 여섯 개를 평균 판매가와 수작업 비중으로 놓으면, 7만 5천 원 이하이면서 손이 절반 넘게 가는 칸에는 물결 하나뿐이다.")
gx, gy, gs = 5.6, 1.25, 4.5
B(s, gx, gy, gs / 2, gs / 2, fill=QUAD)
B(s, gx, gy, gs, gs, line=RULE, lw=0.5)
line(s, gx + gs / 2, gy, gx + gs / 2, gy + gs, INK, 0.5)
line(s, gx, gy + gs / 2, gx + gs, gy + gs / 2, INK, 0.5)
for (qx_, qy_, lab, al) in ((gx + 0.12, gy + 0.12, "일상의 공예", "l"), (gx + gs - 2.12, gy + gs / 2 - 0.28, "소장품", "r"),
                            (gx + 0.12, gy + gs - 0.3, "매일 쓰는 소모품", "l"), (gx + gs - 2.12, gy + gs - 0.3, "생활 리넨", "r")):
    T(s, qx_, qy_, 2.0, 0.18, P(lab, S(F_SANSB, 7, INK if lab == "일상의 공예" else MUT, spc=1.0), a=al), wrap=False, check=False)
T(s, gx, gy + gs + 0.08, gs, 0.18, P("평균 판매가  →  15만 원", S(F_SANSB, 7, INK, spc=0.8), a="r"), wrap=False, check=False)
T(s, gx, gy + gs + 0.08, 1.0, 0.18, P("0원", S(F_SANS, 7.5, MUT)), wrap=False, check=False)
T(s, gx + gs / 2 - 0.6, gy + gs + 0.08, 1.2, 0.18, P("7만 5천 원", S(F_SANS, 7.5, MUT), a="c"), wrap=False, check=False)
T(s, gx - 0.24 - gs / 2 + 0.09, gy + gs / 2 - 0.09, gs, 0.18, P("수작업 공정 비중  →  100%", S(F_SANSB, 7, INK, spc=0.8), a="r"), wrap=False, check=False, rot=270)
T(s, gx - 0.62, gy + gs / 2 - 0.09, 0.55, 0.18, P("50%", S(F_SANS, 7.5, MUT), a="r"), wrap=False, check=False)
T(s, gx - 0.62, gy + gs - 0.18, 0.55, 0.18, P("0%", S(F_SANS, 7.5, MUT), a="r"), wrap=False, check=False)
pts = [("물결", "도자", 3.2, 55, "a"), ("소금", "리넨 홈웨어", 7.8, 40, "r"), ("정오", "차", 2.4, 20, "r"),
       ("숨", "향", 4.5, 30, "l"), ("결", "리넨 침구", 11.0, 60, "a"), ("달항아리 에디션", "도자", 13.5, 95, "l"),
       ("볕", "2027 봄 출시", 6.5, 80, "l")]
for nm, cat, xv, yv, side_ in pts:
    key = nm == "볕"
    px_, py_ = gx + xv / 15 * gs, gy + (1 - yv / 100) * gs
    d = 0.2 if key else 0.13
    B(s, px_ - d / 2, py_ - d / 2, d, d, fill=ACC if key else INK, shape="oval")
    al_ = {"r": "l", "l": "r", "a": "c"}[side_]
    lp = [P(nm, S(F_BODYS, 12 if key else 10.5, ACC if key else INK), a=al_),
          P(f"{cat} · {xv:g}만 원 · {yv}%", S(F_SANS, 7.5, MUT), a=al_)]
    if side_ == "r":
        T(s, px_ + d / 2 + 0.08, py_ - 0.17, 1.9, 0.42, lp, check=False)
    elif side_ == "l":
        T(s, px_ - d / 2 - 0.08 - 1.9, py_ - 0.17, 1.9, 0.42, lp, check=False)
    else:
        T(s, px_ - 0.95, py_ - d / 2 - 0.46, 1.9, 0.42, lp, check=False)
NX = gx + gs + 0.35
hair(s, NX, CR, gy, INK, 0.75)
T(s, NX, gy + 0.12, CR - NX, 0.18, P("NEW  ·  2027", S(F_SANSB, 7, ACC, spc=1.3)), wrap=False, check=False)
T(s, NX, gy + 0.36, CR - NX, 0.4, P("볕", S(F_HEAD, 22, INK)), check=False)
np_ = P("3월 2일 출시, 다섯 가지. 평균 판매가 6만 5천 원, 공정의 80%를 손으로 한다. 물결과 같은 칸이지만 값은 두 배다.", S(F_BODY, 9.5, INK2), ls=1.42)
T(s, NX, gy + 0.85, CR - NX, fit_h(np_, CR - NX) + 0.04, np_)
source(s, cx(4) + 0.15, 6.6, CR - cx(4) - 0.15, note="평균 판매가 = 컬렉션 안 제품 판매가의 단순 평균(2026년 12월). 수작업 공정 비중 = 전체 공정 시간 가운데 손으로 하는 공정의 비율. 볕은 출시 예정가 기준.",
       src="오롯 상품기획팀")

# ════════════════════════════════════════════════════════════════════
# 18 2027 타임라인
# ════════════════════════════════════════════════════════════════════
s, ty = dark_page("2027년에는 매장 하나와 컬렉션 하나를 더한다", "NEXT  ·  2027", "NEXT  ·  열두 달의 계획", tw=CW,
                  notes="[레이아웃 05 풀블리드 — 다크 타임라인] 잉크 지면 위 0.5pt paper 축과 월 눈금 12칸, 이벤트는 위·아래로 번갈아 배치. 현재 시점 하나만 버밀리언 해 + 물결 동심원(시그니처 모티프). 이벤트 x = 축 시작 + (월−1 + (일−1)/월 일수) × 월 폭(0.994in). 라벨이 오른쪽 끝을 넘으면 왼쪽으로 붙이세요.")
dp = P("목표 매출은 250억 원으로 올해보다 22% 많다. 새 제품은 볕 다섯 가지로 제한하고, 늘어날 수요는 이천 공방 증축으로 받는다.", S(F_DEK, 13, RULE), ls=DEK_LS)
T(s, ML, ty + 0.12, span(8), fit_h(dp, span(8)) + 0.04, dp)
yd = ty + 0.12 + fit_h(dp, span(8))
UPY = yd + 0.42
AXY = UPY + 1.42
DNY = AXY + 0.56
MW = CW / 12
DIM = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
x_cur = ML + (14 / 31) * MW
ripple(s, x_cur, AXY, 0.085, n=7, gap=0.13, ring=ACC_T, a0=0.6, a1=0.06, lw=0.5, halo_r=0.6)
line(s, ML, AXY, CR, AXY, PAPER, 0.5)
for m in range(12):
    x = ML + m * MW
    line(s, x, AXY, x, AXY + 0.06, PAPER, 0.5)
    T(s, x, AXY + 0.1, MW, 0.16, P(f"{m + 1}월", S(F_SANS, 7.5, MUT), a="c"), wrap=False, check=False)
line(s, CR, AXY, CR, AXY + 0.06, PAPER, 0.5)
ev = [(1, 15, "01.15", "애뉴얼 07호 발행", "지금 읽고 있는 이 책", True, "up"),
      (3, 2, "03.02", "‘볕’ 컬렉션 출시", "찻잔·접시·화병·러너·블렌드 다섯 가지", False, "down"),
      (4, 20, "04.20", "성수 플래그십 리뉴얼", "210㎡에서 260㎡로 넓힌다", False, "up"),
      (6, 12, "06.12", "도쿄 나카메구로점 개점", "일곱 번째 매장, 해외 두 번째", False, "down"),
      (9, 1, "09.01", "이천 공방 증축 완료", "월 생산 3,000점 → 4,500점", False, "up"),
      (11, 18, "11.18", "연말 에디션 ‘겨울 찻자리’", "찻잔과 블렌드 한정 세트", False, "down")]
for m, d, dt, nm, sub, cur, pos in ev:
    x = ML + (m - 1 + (d - 1) / DIM[m - 1]) * MW
    BW_ = 2.45
    right_edge = x + BW_ > CR
    tx_ = x - BW_ if right_edge else x
    al = "r" if right_edge else "l"
    pad = -0.1 if right_edge else 0.1
    if pos == "up":
        line(s, x, AXY - 0.1, x, UPY - 0.03, ACC_T if cur else PAPER, 0.5)
        T(s, tx_ + pad, UPY, BW_, 0.18, P(dt, S(F_SANSB, 7.5, ACC_T if cur else MUT, spc=0.8), a=al), wrap=False, check=False)
        T(s, tx_ + pad, UPY + 0.22, BW_, 0.3, P(nm, S(F_BODYS, 12.5, PAPER), a=al), check=False)
        T(s, tx_ + pad, UPY + 0.54, BW_, 0.22, P(sub, S(F_BODY, 9, RULE), a=al))
    else:
        line(s, x, AXY + 0.05, x, DNY + 0.14, PAPER, 0.5)
        T(s, tx_ + pad, DNY, BW_, 0.18, P(dt, S(F_SANSB, 7.5, MUT, spc=0.8), a=al), wrap=False, check=False)
        T(s, tx_ + pad, DNY + 0.22, BW_, 0.3, P(nm, S(F_BODYS, 12.5, PAPER), a=al), check=False)
        T(s, tx_ + pad, DNY + 0.54, BW_, 0.22, P(sub, S(F_BODY, 9, RULE), a=al))
    if cur:
        dd = 0.17
        dsh = B(s, x - dd / 2, AXY - dd / 2, dd, dd, fill=ACC, shape="oval")
        set_fill(dsh, grad=[(0, ACC_L), (1, ACC_D)], kind="circle")
    else:
        B(s, x - 0.05, AXY - 0.05, 0.1, 0.1, fill=PAPER, shape="oval")
hl = line(s, ML, 6.1, CR, 6.1, PAPER, 0.5)
line_alpha(hl, 0.3)
qs = [("1Q", "볕 출시"), ("2Q", "도쿄 2호점"), ("3Q", "공방 증축"), ("4Q", "연말 에디션")]
for k, (q, t) in enumerate(qs):
    T(s, ML + k * CW / 4, 6.18, CW / 4, 0.2, P([(q + "  ", S(F_SANSB, 7.5, PAPER, spc=0.8)), (t, S(F_SANS, 7.5, MUT))]), wrap=False, check=False)
T(s, ML, 6.62, span(10), 0.2, P([("주  ", S(F_SANSB, 7.5, RULE)), ("2027년 1월 기준 계획. 일정이 바뀌면 멤버십 소식지 ‘오롯 노트’로 알린다.  ", S(F_SANS, 7.5, MUT)),
                                 ("출처  ", S(F_SANSB, 7.5, RULE)), ("오롯 경영기획팀", S(F_SANS, 7.5, MUT))], ls=1.25), check=False)

# ════════════════════════════════════════════════════════════════════
# 19 컬렉션 그리드 — 룩북
# ════════════════════════════════════════════════════════════════════
s, ty = spread("볕, 2027년 봄", "NEXT  ·  COLLECTION", "NEXT  ·  볕",
               notes="[레이아웃 04 펼침면 — 컬렉션 그리드] 큰 이미지 1개(5열) + 작은 이미지 4개(2×2)와 번호 캡션(번호·이름·사양·가격). 가격은 오른쪽 정렬 세리프. 이미지 자리는 그룹째 제품 사진으로 바꾸고, 제품이 6개 이상이면 작은 칸을 3열로 늘리세요.")
yd = dek(s, ty + 0.12, "창으로 드는 오후 볕의 색을 유약으로 옮겼다. 다섯 가지, 3월 2일 출시. 평균 판매가는 6만 5천 원이다.", w=span(8))
items = [("01", "볕 찻잔", "180ml · 백토, 재유", 38000, "stone", "cup"),
         ("02", "볕 접시 24cm", "백토, 재유", 52000, "paper", "plate"),
         ("03", "볕 화병", "높이 21cm · 조합토", 120000, "dark", "vase"),
         ("04", "리넨 러너 ‘볕’", "40×180cm · 강화 직조", 89000, "stone", "runner"),
         ("05", "블렌드 ‘정오’ 볕 에디션", "40g · 제주 한림 블렌딩", 28000, "paper", "tin")]
GY = yd + 0.36
GB = 5.88
sw = (span(7) - GUT) / 2
sh_ = (GB - GY - 0.62) / 2
geo = [(ML, GY, span(5), GB - GY)]
for k in range(4):
    geo.append((cx(5) + (k % 2) * (sw + GUT), GY + (k // 2) * (sh_ + 0.62), sw, sh_))
for (no, nm, spec, price, tone, scn), (x, y, w, h) in zip(items, geo):
    plate(s, x, y, w, h, tone, scn)
    cy = y + h + 0.08
    T(s, x, cy, w - 1.2, 0.26, P([(no + "  ", S(F_SANSB, 7.5, MUT, spc=0.6)), (nm, S(F_BODYS, 11, INK))]), check=False)
    T(s, x + 0.33, cy + 0.26, w - 1.5, 0.18, P(spec, S(F_SANS, 7.5, MUT)), wrap=False, check=False)
    T(s, x + w - 1.3, cy, 1.3, 0.26, P(f"{price:,}원", S("sourceserif4-400", 11, INK), a="r"), wrap=False, check=False)
source(s, ML, 6.62, span(9), note="출시 예정가(부가세 포함). 평균 판매가 6만 5천 원은 다섯 가지 판매가의 단순 평균.",
       src="오롯 상품기획팀")

# ════════════════════════════════════════════════════════════════════
# 20 판권면 · 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLEED, notes="[레이아웃 05 풀블리드 — 다크 판권면] 잉크 지면 아래에서 떠오르는 해와 물결 동심원(시그니처 모티프의 마지막 변주), 마스트헤드, 다음 호 예고, 크레디트 2단, 발행 정보와 고지. 크레디트는 라벨(Arial 대문자)과 이름(세리프)의 짝으로만 쓰고, 고지 문구는 회사 정책에 맞게 바꿉니다.")
bg(s, INK)
ripple(s, 9.9, H + 0.55, 1.75, n=22, gap=0.3, ring=PAPER, a0=0.36, a1=0.03, lw=0.6, halo_r=3.8)
mst = S(F_MAST, 150, PAPER, spc=-2)
T(s, ML - 0.06, 0.38, span(8), 2.4, P("OROT", mst, ls=0.86), wrap=False, check=False, name="MASTHEAD")
mb = 0.38 + base_off(150, 0.86)
hl = line(s, ML, mb + 0.16, ML + span(6), mb + 0.16, PAPER, 0.5)
line_alpha(hl, 0.5)
T(s, ML, mb + 0.26, span(6), 0.18, P("ANNUAL 2026  ·  ISSUE NO. 07", S(F_SANSB, 7.5, PAPER, spc=2.0)), wrap=False, check=False)
T(s, ML, mb + 0.82, span(6), 1.3, P("다음 호는\n2028년 1월에 나온다.", S(F_HEAD, 30, PAPER, spc=-0.8), ls=1.12), check=False)
T(s, ML, mb + 2.25, span(5), 0.7, P("멤버십 ‘오롯 노트’ 회원에게는 발행 첫 주에 우편으로 보낸다. 매장에서는 비매품으로 나눠 준다.", S(F_DEK, 12, RULE), ls=1.4))
crd = [("PUBLISHER", "윤도경"), ("EDITOR-IN-CHIEF", "정나래"), ("ART DIRECTOR", "문이결"), ("PHOTOGRAPHY", "김하람"),
       ("WORDS", "정나래, 서지안"), ("DATA", "오롯 재무팀·리테일팀"), ("COPY EDITING", "한도윤"), ("PRINTING", "가상인쇄 성수점")]
RX = cx(7)
hair(s, RX, CR, 0.9, PAPER, 0.75)
T(s, RX, 0.98, span(5), 0.18, P("CREDITS", S(F_SANSB, 7, PAPER, spc=1.6)), wrap=False, check=False)
ccw = (CR - RX - 0.3) / 2
for i, (k, v) in enumerate(crd):
    x = RX + (i % 2) * (ccw + 0.3)
    y = 1.36 + (i // 2) * 0.62
    T(s, x, y, ccw, 0.16, P(k, S(F_SANSB, 7, MUT, spc=1.3)), wrap=False, check=False)
    T(s, x, y + 0.2, ccw, 0.28, P(v, S(F_BODY, 12, PAPER)), check=False)
    hl = line(s, x, y + 0.53, x + ccw, y + 0.53, PAPER, 0.5)
    line_alpha(hl, 0.22)
T(s, RX, 3.95, span(5), 0.5, [P("발행  오롯 리빙 주식회사  ·  서울시 성동구 연무장길 00", S(F_SANS, 8, RULE), ls=1.5),
                               P("발행일  2027년 1월 15일  ·  문의  annual@orot.example", S(F_SANS, 8, RULE), ls=1.5)])
T(s, ML, 6.5, span(6), 0.6, [P("© 2027 오롯 리빙. 이 책에 실린 글과 사진은 허락 없이 옮겨 쓰지 않는다.", S(F_SANS, 7.5, MUT), ls=1.3),
                             P("수치는 2026년 연간 잠정 실적이며, 확정 실적과 차이가 나면 다음 호에서 바로잡는다. 이 책에 나오는 회사·인물은 모두 가상이다.", S(F_SANS, 7.5, MUT), ls=1.3)])

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.drop_scratch()
_lst = D.prs.slides._sldIdLst
_ids = list(_lst)
_idx = _ids[15]            # 오롯 지수(빌드 16번째) → 14번째 자리: 데이터 장의 명암·밀도 리듬
_lst.remove(_idx)
_lst.insert(13, _idx)
D.prs.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
