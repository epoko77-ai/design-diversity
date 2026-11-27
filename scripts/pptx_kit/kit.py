# -*- coding: utf-8 -*-
"""pptx_kit — 디자인 팩 네이티브 .pptx 템플릿 엔진 (renewal v5).

원칙
- 모든 요소는 PowerPoint 네이티브 객체(텍스트·도형·표·차트). 슬라이드 통째 이미지 금지.
- 테마 색·폰트를 theme1.xml에 주입 → 사용자가 새로 넣는 도형·차트도 팩 색/폰트를 따른다.
- 마스터 레이아웃을 팩 전용으로 재구성(불필요 레이아웃 제거, 플레이스홀더 재배치).
- PIL로 실제 폰트 폭을 재서 텍스트 넘침을 빌드 시점에 경고한다(결정적 QA).
"""
import os
import copy
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, PP_PLACEHOLDER
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK,
                            XL_TICK_LABEL_POSITION, XL_MARKER_STYLE)
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import ImageFont

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

FONTDIR = os.path.expanduser("~/Library/Fonts")

# ── 폰트 레지스트리 ─────────────────────────────────────────────────
# FACE[key] = (latin typeface, bold flag, measuring file(abs), default ea face key)
# PowerPoint 타입페이스명은 legacy family(ID1) — 예: 'Pretendard SemiBold', 'Playfair Display Black'.
_HERE = os.path.dirname(os.path.abspath(__file__))
_PF = lambda f: os.path.join(FONTDIR, f)
FACE = {
    "thin":  ("Pretendard Thin", False, _PF("Pretendard-Thin.otf"), "thin"),
    "light": ("Pretendard Light", False, _PF("Pretendard-Light.otf"), "light"),
    "reg":   ("Pretendard", False, _PF("Pretendard-Regular.otf"), "reg"),
    "med":   ("Pretendard Medium", False, _PF("Pretendard-Medium.otf"), "med"),
    "semi":  ("Pretendard SemiBold", False, _PF("Pretendard-SemiBold.otf"), "semi"),
    "bold":  ("Pretendard", True, _PF("Pretendard-Bold.otf"), "bold"),
    "xbold": ("Pretendard ExtraBold", False, _PF("Pretendard-ExtraBold.otf"), "xbold"),
    "black": ("Pretendard Black", False, _PF("Pretendard-Black.otf"), "black"),
    "mono":  ("IBM Plex Mono", False, _PF("IBMPlexMono-Regular.ttf"), "reg"),
    "monob": ("IBM Plex Mono", True, _PF("IBMPlexMono-Bold.ttf"), "semi"),
    # 시스템 폰트(윈도우·맥 공통)
    "arial":    ("Arial", False, "/System/Library/Fonts/Supplemental/Arial.ttf", "reg"),
    "arialb":   ("Arial", True, "/System/Library/Fonts/Supplemental/Arial Bold.ttf", "bold"),
    "arialblk": ("Arial Black", False, "/System/Library/Fonts/Supplemental/Arial Black.ttf", "black"),
    "georgia":  ("Georgia", False, "/System/Library/Fonts/Supplemental/Georgia.ttf", "reg"),
    "georgiab": ("Georgia", True, "/System/Library/Fonts/Supplemental/Georgia Bold.ttf", "bold"),
    "courier":  ("Courier New", False, "/System/Library/Fonts/Supplemental/Courier New.ttf", "reg"),
    "times":    ("Times New Roman", False, "/System/Library/Fonts/Supplemental/Times New Roman.ttf", "reg"),
}
_PRET_BY_W = {100: "thin", 200: "thin", 300: "light", 400: "reg", 500: "med", 600: "semi", 700: "bold", 800: "xbold", 900: "black"}
for _w, _k in _PRET_BY_W.items():
    FACE[f"pretendard-{_w}"] = FACE[_k]
FACE["ibmplexmono-400"], FACE["ibmplexmono-700"] = FACE["mono"], FACE["monob"]
_REG = os.path.join(_HERE, "fonts", "fonts.json")
if os.path.exists(_REG):
    import json as _json
    for _k, _v in _json.load(open(_REG)).items():
        FACE[_k] = (_v["typeface"], _v["bold"], _v["file"], _PRET_BY_W.get(_v["weight"], "reg"))


def face(family, weight, ea=None):
    """레지스트리 키 생성 + (선택) 한글 짝 폰트 지정. 예: face('playfairdisplay', 700, ea='notoserifkr')"""
    key = f"{family}-{weight}"
    if key not in FACE:
        raise KeyError(f"폰트 없음: {key} — fonts/fonts.json 참고")
    if ea:
        ek = f"{ea}-{weight}"
        if ek not in FACE:
            ws = sorted(int(k.rsplit('-', 1)[1]) for k in FACE if k.startswith(ea + "-"))
            ek = f"{ea}-{min(ws, key=lambda x: abs(x - weight))}"
        t, b, f, _ = FACE[key]
        nk = f"{key}+{ek}"
        FACE[nk] = (t, b, f, ek)
        return nk
    return key


ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}

WARN = []          # 빌드 중 수집되는 넘침 경고
_CUR = {"slide": 0}


def E(inches):
    return Emu(int(round(inches * 914400)))


def rgb(h):
    return RGBColor.from_string(h.lstrip("#").upper())


# ───────────────────────────── text measuring ─────────────────────────────
_fcache = {}


def _font(path, size):
    key = (path, size)
    if key not in _fcache:
        _fcache[key] = ImageFont.truetype(path if os.path.isabs(path) else os.path.join(FONTDIR, path), size=max(1, int(size * 20)))
    return _fcache[key]


def _is_hangul(ch):
    o = ord(ch)
    return 0xAC00 <= o <= 0xD7A3 or 0x3130 <= o <= 0x318F or 0x1100 <= o <= 0x11FF


def text_w(s, st):
    """문자열 폭(pt). 한글은 그 런의 ea 폰트 파일로 측정."""
    k = st["f"]
    _, _, path, eak = FACE[k]
    eak = st.get("ea", eak)
    size = st["s"]
    f1 = _font(path, size)
    f2 = _font(FACE[eak][2], size)
    total = 0.0
    for ch in s:
        total += (f2 if _is_hangul(ch) else f1).getlength(ch) / 20
    total += st.get("spc", 0) * len(s)
    return total


def wrap_lines(text, st, width_pt):
    """공백 단위(한국어 어절) 줄바꿈 시뮬레이션. 줄 수 반환."""
    lines = 0
    for hard in text.split("\n"):
        words = hard.split(" ")
        cur = ""
        n = 1
        for w in words:
            trial = (cur + " " + w) if cur else w
            if text_w(trial, st) <= width_pt:
                cur = trial
            else:
                if cur:
                    n += 1
                cur = w
                # 단어 하나가 폭보다 길면 글자 단위로 쪼갬
                while text_w(cur, st) > width_pt and len(cur) > 1:
                    cut = len(cur)
                    while cut > 1 and text_w(cur[:cut], st) > width_pt:
                        cut -= 1
                    cur = cur[cut:]
                    n += 1
        lines += n
    return lines


# ───────────────────────────── style helpers ─────────────────────────────
def S(f, s, c, **kw):
    d = {"f": f, "s": s, "c": c}
    d.update(kw)
    return d


def P(content, st=None, a="l", ls=1.15, sb=0, sa=0, bullet=None, indent=0.0, lvl_indent=0.16, lsp=None):
    """문단. content=str(→st 적용) 또는 [(text, st), ...]."""
    runs = [(content, st)] if isinstance(content, str) else list(content)
    return {"runs": runs, "a": a, "ls": ls, "sb": sb, "sa": sa, "bullet": bullet,
            "indent": indent, "lvl_indent": lvl_indent, "lsp": lsp}


def _norm(paras, st=None):
    if isinstance(paras, str):
        return [P(paras, st)]
    if isinstance(paras, dict):
        return [paras]
    return list(paras)


def _set_run(r, text, st):
    r.text = text
    f = r.font
    face, bold, _, eak = FACE[st["f"]]
    ea = FACE[st.get("ea", eak)][0]
    f.size = Pt(st["s"])
    f.bold = bool(bold or st.get("b", False))
    f.italic = False
    f.color.rgb = rgb(st["c"])
    f.name = face
    rPr = r._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", ea)
    if st.get("spc"):
        rPr.set("spc", str(int(round(st["spc"] * 100))))
    rPr.set("lang", "ko-KR")
    rPr.set("altLang", "en-US")
    if st.get("sup"):
        rPr.set("baseline", "30000")
    if st.get("strike"):
        rPr.set("strike", "sngStrike")
    if st.get("u"):
        rPr.set("u", "sng")



def _split_bold_hangul(runs):
    """라틴 폰트가 bold 플래그 없이 굵은 면(예: 'Archivo Bold')이고 한글 짝이 Pretendard Bold(=플래그 필요)이면
    한글 구간만 별도 런('bold' 면)으로 분리 — 한글이 Regular로 렌더되는 문제 방지."""
    out = []
    for text, st in runs:
        _, lbold, _, eak = FACE[st["f"]]
        eak = st.get("ea", eak)
        if lbold or not FACE[eak][1] or not any(_is_hangul(c) for c in text):
            out.append((text, st))
            continue
        cur, mode = "", None
        for ch in text:
            m = "h" if _is_hangul(ch) else ("s" if ch == " " else "l")
            if m == "s":
                m = mode or "l"
            if mode is not None and m != mode:
                out.append((cur, dict(st, f=eak) if mode == "h" else st))
                cur = ""
            cur += ch
            mode = m
        if cur:
            out.append((cur, dict(st, f=eak) if mode == "h" else st))
    return out


def fill_tf(tf, paras):
    paras = _norm(paras)
    # 기존 문단 제거(첫 문단은 비움)
    txBody = tf._txBody
    for p in list(txBody.findall(qn("a:p")))[1:]:
        txBody.remove(p)
    first = tf.paragraphs[0]
    for r in list(first._p):
        if r.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
            first._p.remove(r)
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[para["a"]]
        p.line_spacing = Pt(para["lsp"]) if para.get("lsp") else para["ls"]
        if para["sb"]:
            p.space_before = Pt(para["sb"])
        if para["sa"]:
            p.space_after = Pt(para["sa"])
        pPr = p._p.get_or_add_pPr()
        pPr.set("eaLnBrk", "0")        # 한국어 어절 단위 줄바꿈
        pPr.set("latinLnBrk", "0")
        if para["bullet"]:
            ind = para["lvl_indent"]
            pPr.set("marL", str(int(E(ind + para["indent"]))))
            pPr.set("indent", str(-int(E(ind))))
            bst = para["runs"][0][1]
            bc = etree.SubElement(pPr, qn("a:buClr"))
            etree.SubElement(bc, qn("a:srgbClr")).set("val", para.get("bullet_color", bst["c"]).lstrip("#"))
            etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Pretendard")
            etree.SubElement(pPr, qn("a:buChar")).set("char", para["bullet"])
        elif para["indent"]:
            pPr.set("marL", str(int(E(para["indent"]))))
        for text, st in _split_bold_hangul(para["runs"]):
            parts = text.split("\n")
            for j, part in enumerate(parts):
                if j > 0:
                    br = etree.SubElement(p._p, qn("a:br"))
                    brp = etree.SubElement(br, qn("a:rPr"))
                    brp.set("sz", str(int(st["s"] * 100)))
                    brp.set("lang", "ko-KR")
                if part:
                    r = p.add_run()
                    _set_run(r, part, st)
        # 빈 문단 높이 유지용 endParaRPr
        st0 = para["runs"][0][1] if para["runs"] else None
        if st0:
            epr = p._p.find(qn("a:endParaRPr"))
            if epr is None:
                epr = etree.SubElement(p._p, qn("a:endParaRPr"))
            else:
                p._p.remove(epr)
                p._p.append(epr)   # endParaRPr는 반드시 a:p의 마지막 자식(복구 경고 방지)
            epr.set("sz", str(int(st0["s"] * 100)))
            epr.set("lang", "ko-KR")


def _check_fit(paras, w, h, inset_lr=0.0, inset_tb=0.0, label=""):
    paras = _norm(paras)
    width_pt = (w - 2 * inset_lr) * 72
    total = 0.0
    for para in paras:
        if not para["runs"]:
            continue
        text = "".join(t for t, _ in para["runs"])
        st = max((s for _, s in para["runs"]), key=lambda s: s["s"])
        # 혼합 런의 폭: 런별 실측 합 → 대표 스타일 줄바꿈 근사
        indent_pt = (para["indent"] + (para["lvl_indent"] if para["bullet"] else 0)) * 72
        n = wrap_lines(text, st, max(10, width_pt - indent_pt))
        lh = para["lsp"] if para.get("lsp") else st["s"] * 1.2 * para["ls"]
        total += n * lh + para["sb"] + para["sa"]
    avail = (h - 2 * inset_tb) * 72
    if total > avail + 1.5:
        snippet = "".join(t for t, _ in paras[0]["runs"])[:28].replace("\n", " ")
        WARN.append(f"[s{_CUR['slide']:02d}] 넘침 {total:.0f}pt > {avail:.0f}pt {label} «{snippet}»")
    return total


def text(slide, x, y, w, h, paras, st=None, anchor="t", inset=0.0, inset_tb=None,
         wrap=True, name=None, check=True, rot=0):
    paras = _norm(paras, st)
    tb = slide.shapes.add_textbox(E(x), E(y), E(w), E(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    itb = inset if inset_tb is None else inset_tb
    tf.margin_left = tf.margin_right = E(inset)
    tf.margin_top = tf.margin_bottom = E(itb)
    tf.vertical_anchor = ANCHOR[anchor]
    fill_tf(tf, paras)
    if name:
        tb.name = name
    if rot:
        tb.rotation = rot
    if check and wrap:
        _check_fit(paras, w, h, inset, itb, name or "")
    return tb


def text_fit_w(paras):
    """한 줄 텍스트 폭(in) — 배치 계산용."""
    paras = _norm(paras)
    return max(sum(text_w(t, s) for t, s in p["runs"]) for p in paras) / 72


# ───────────────────────────── shapes ─────────────────────────────
_SHAPES = {
    "rect": MSO_SHAPE.RECTANGLE, "oval": MSO_SHAPE.OVAL, "diamond": MSO_SHAPE.DIAMOND,
    "pie": MSO_SHAPE.PIE, "chevron": MSO_SHAPE.CHEVRON, "pent": MSO_SHAPE.PENTAGON,
    "tri": MSO_SHAPE.ISOSCELES_TRIANGLE, "rtri": MSO_SHAPE.RIGHT_TRIANGLE,
    "round": MSO_SHAPE.ROUNDED_RECTANGLE, "chord": MSO_SHAPE.CHORD, "arc": MSO_SHAPE.BLOCK_ARC,
}
_DASH = {"dash": MSO_LINE_DASH_STYLE.DASH, "sysdash": MSO_LINE_DASH_STYLE.SQUARE_DOT,
         "dot": MSO_LINE_DASH_STYLE.ROUND_DOT, "lgdash": MSO_LINE_DASH_STYLE.LONG_DASH}


def _strip_style(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def box(slide, x, y, w, h, fill=None, line=None, lw=0.75, dash=None, shape="rect",
        name=None, adj=None, paras=None, anchor="m", inset=0.08, inset_tb=0.04, rot=0, check=True):
    s = slide.shapes.add_shape(_SHAPES[shape], E(x), E(y), E(w), E(h))
    _strip_style(s)
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(lw)
        if dash:
            s.line.dash_style = _DASH[dash]
    else:
        s.line.fill.background()
    if adj:
        for i, v in enumerate(adj):
            s.adjustments[i] = v
    if rot:
        s.rotation = rot
    tf = s.text_frame
    tf.margin_left = tf.margin_right = E(inset)
    tf.margin_top = tf.margin_bottom = E(inset_tb)
    tf.vertical_anchor = ANCHOR[anchor]
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    if paras is not None:
        fill_tf(tf, paras)
        if check:
            _check_fit(paras, w, h, inset, inset_tb, name or "box")
    if name:
        s.name = name
    return s


def line(slide, x1, y1, x2, y2, color, w=0.75, dash=None, head=None, tail=None, name=None):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, E(x1), E(y1), E(x2), E(y2))
    _strip_style(c)
    c.line.color.rgb = rgb(color)
    c.line.width = Pt(w)
    if dash:
        c.line.dash_style = _DASH[dash]
    ln = c.line._get_or_add_ln()
    for tag, kind in (("a:headEnd", head), ("a:tailEnd", tail)):
        if kind:
            el = etree.SubElement(ln, qn(tag))
            el.set("type", kind)
            el.set("w", "sm")
            el.set("len", "sm")
    if name:
        c.name = name
    return c


def harvey(slide, cx, cy, d, level, color, ring=None, lw=0.75):
    """하비볼 0~4. 네이티브 원 + 파이."""
    ring = ring or color
    x, y = cx - d / 2, cy - d / 2
    if level >= 4:
        box(slide, x, y, d, d, fill=color, line=color, lw=lw, shape="oval")
        return
    box(slide, x, y, d, d, fill="FFFFFF", line=ring, lw=lw, shape="oval")
    if level <= 0:
        return
    # pie: adj1=start, adj2=end. 각도는 1/60000도, python-pptx는 /100000 정규화 → deg*0.6
    # 0°=3시 방향, 시계방향. 12시 = 270°
    end = {1: 0.0, 2: 90.0, 3: 180.0}[level]
    s = slide.shapes.add_shape(MSO_SHAPE.PIE, E(x), E(y), E(d), E(d))
    _strip_style(s)
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background()
    s.adjustments[0] = 270.0 * 0.6
    s.adjustments[1] = end * 0.6


# ───────────────────────────── tables ─────────────────────────────
NOSTYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


class Table:
    def __init__(self, slide, x, y, col_w, row_h, name=None):
        self.col_w, self.row_h = col_w, row_h
        self.x, self.y = x, y
        gf = slide.shapes.add_table(len(row_h), len(col_w), E(x), E(y), E(sum(col_w)), E(sum(row_h)))
        if name:
            gf.name = name
        self.gf = gf
        self.tbl = gf.table
        tblPr = self.tbl._tbl.tblPr
        for k in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
            if tblPr.get(k) is not None:
                tblPr.set(k, "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
        sid.text = NOSTYLE
        for i, w in enumerate(col_w):
            self.tbl.columns[i].width = E(w)
        for i, h in enumerate(row_h):
            self.tbl.rows[i].height = E(h)
        self.spec = {}
        for r in range(len(row_h)):
            for c in range(len(col_w)):
                self.spec[(r, c)] = {"L": None, "R": None, "T": None, "B": None, "fill": None}
                cell = self.tbl.cell(r, c)
                cell.margin_left = cell.margin_right = E(0.06)
                cell.margin_top = cell.margin_bottom = E(0.02)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    def cell(self, r, c, paras, st=None, anchor="m", ml=0.06, mr=0.06, mt=0.02, mb=0.02, check=True):
        cell = self.tbl.cell(r, c)
        cell.margin_left, cell.margin_right = E(ml), E(mr)
        cell.margin_top, cell.margin_bottom = E(mt), E(mb)
        cell.vertical_anchor = ANCHOR[anchor]
        paras = _norm(paras, st)
        fill_tf(cell.text_frame, paras)
        if check:
            _check_fit(paras, self.col_w[c], self.row_h[r] + 0.01, (ml + mr) / 2, (mt + mb) / 2, f"table r{r}c{c}")

    def fill(self, r, c, color):
        self.spec[(r, c)]["fill"] = color

    def border(self, r, c, side, color, w=0.75):
        self.spec[(r, c)][side] = (color, w)

    def hline(self, r, color, w=0.75, side="B", cols=None):
        for c in (cols if cols is not None else range(len(self.col_w))):
            self.border(r, c, side, color, w)

    def cell_xy(self, r, c):
        x = self.x + sum(self.col_w[:c])
        y = self.y + sum(self.row_h[:r])
        return x, y, self.col_w[c], self.row_h[r]

    def finalize(self):
        for (r, c), sp in self.spec.items():
            tc = self.tbl.cell(r, c)._tc
            tcPr = tc.get_or_add_tcPr()
            for ch in list(tcPr):
                tcPr.remove(ch)
            for side in ("L", "R", "T", "B"):
                ln = etree.SubElement(tcPr, qn("a:ln" + side))
                if sp[side]:
                    color, w = sp[side]
                    ln.set("w", str(int(Pt(w))))
                    ln.set("cap", "flat")
                    ln.set("cmpd", "sng")
                    sf = etree.SubElement(ln, qn("a:solidFill"))
                    etree.SubElement(sf, qn("a:srgbClr")).set("val", color.lstrip("#"))
                    etree.SubElement(ln, qn("a:prstDash")).set("val", "solid")
                else:
                    ln.set("w", "0")
                    etree.SubElement(ln, qn("a:noFill"))
            if sp["fill"]:
                sf = etree.SubElement(tcPr, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr")).set("val", sp["fill"].lstrip("#"))
            else:
                etree.SubElement(tcPr, qn("a:noFill"))


# ───────────────────────────── charts ─────────────────────────────
def _el(tag, **attrs):
    ns = C_NS if tag.startswith("c:") else A_NS
    e = etree.Element("{%s}%s" % (ns, tag.split(":")[1]))
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def _nofill_sppr():
    sp = _el("c:spPr")
    sp.append(_el("a:noFill"))
    ln = _el("a:ln")
    ln.append(_el("a:noFill"))
    sp.append(ln)
    return sp


def chart_base(chart, size=9, color="6B7280", face="reg", plot_layout=None):
    """차트 공통: 범례·테두리·배경 제거, 폰트(latin+ea), 수동 플롯 레이아웃."""
    chart.has_legend = False
    chart.has_title = False
    chart.font.size = Pt(size)
    chart.font.name = FACE[face][0]
    chart.font.color.rgb = rgb(color)
    cs = chart._chartSpace
    # roundedCorners=0
    rc = cs.find(qn("c:roundedCorners"))
    if rc is None:
        rc = _el("c:roundedCorners", val=0)
        anchor = cs.find(qn("c:date1904"))
        lang = cs.find(qn("c:lang"))
        (lang if lang is not None else anchor).addnext(rc) if (lang is not None or anchor is not None) else cs.insert(0, rc)
    else:
        rc.set("val", "0")
    # chartSpace spPr
    old = cs.find(qn("c:spPr"))
    if old is not None:
        cs.remove(old)
    cs.find(qn("c:chart")).addnext(_nofill_sppr())
    pa = cs.find(".//" + qn("c:plotArea"))
    old = pa.find(qn("c:spPr"))
    if old is not None:
        pa.remove(old)
    ext = pa.find(qn("c:extLst"))
    if ext is not None:
        ext.addprevious(_nofill_sppr())
    else:
        pa.append(_nofill_sppr())
    if plot_layout:
        lay = pa.find(qn("c:layout"))
        if lay is None:
            lay = _el("c:layout")
            pa.insert(0, lay)
        for ch in list(lay):
            lay.remove(ch)
        ml = etree.SubElement(lay, qn("c:manualLayout"))
        px, py, pw, ph = plot_layout
        for tag, val in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"),
                         ("x", px), ("y", py), ("w", pw), ("h", ph)):
            etree.SubElement(ml, qn("c:" + tag)).set("val", str(val))
    # autoTitleDeleted
    ch = cs.find(qn("c:chart"))
    atd = ch.find(qn("c:autoTitleDeleted"))
    if atd is None:
        atd = _el("c:autoTitleDeleted", val=1)
        ch.insert(0, atd)
    else:
        atd.set("val", "1")


def chart_fonts(chart, ea="Pretendard", latin="Pretendard"):
    """차트 내 모든 defRPr/rPr에 ea·cs 폰트를 박는다(한글 라벨 깨짐 방지)."""
    for tag in ("a:defRPr", "a:rPr"):
        for el in chart._chartSpace.iter(qn(tag)):
            lat = el.find(qn("a:latin"))
            if lat is None:
                lat = etree.SubElement(el, qn("a:latin"))
                lat.set("typeface", latin)
            for t2 in ("a:ea", "a:cs"):
                e2 = el.find(qn(t2))
                if e2 is None:
                    e2 = etree.SubElement(el, qn(t2))
                e2.set("typeface", ea)


def axis_style(ax, color="6B7280", size=9, line=None, lw=0.75, visible=True, face="reg"):
    ax.visible = visible
    ax.major_tick_mark = XL_TICK_MARK.NONE
    ax.minor_tick_mark = XL_TICK_MARK.NONE
    ax.has_major_gridlines = False
    ax.has_minor_gridlines = False
    ax.tick_labels.font.size = Pt(size)
    ax.tick_labels.font.color.rgb = rgb(color)
    ax.tick_labels.font.name = FACE[face][0]
    if line:
        ax.format.line.color.rgb = rgb(line)
        ax.format.line.width = Pt(lw)
    else:
        ax.format.line.fill.background()


def fill_of(fmt, color, line=None, lw=0.75, dash=None):
    if color:
        fmt.fill.solid()
        fmt.fill.fore_color.rgb = rgb(color)
    else:
        fmt.fill.background()
    if line:
        fmt.line.color.rgb = rgb(line)
        fmt.line.width = Pt(lw)
        if dash:
            fmt.line.dash_style = _DASH[dash]
    else:
        fmt.line.fill.background()


def bar_geom(x, y, w, h, plot_layout, n, gap, vmax, vmin=0.0, horizontal=False):
    """수동 레이아웃 차트의 막대 좌표 계산기. 반환: (cat_center(i), bar_w, val_to_coord(v))."""
    px, py, pw, ph = plot_layout
    X, Y, W, H = x + px * w, y + py * h, pw * w, ph * h
    if not horizontal:
        cw = W / n
        bw = cw / (1 + gap / 100.0)
        return (lambda i: X + cw * (i + 0.5)), bw, (lambda v: Y + H * (1 - (v - vmin) / (vmax - vmin))), (X, Y, W, H)
    ch = H / n
    bh = ch / (1 + gap / 100.0)
    return (lambda i: Y + ch * (i + 0.5)), bh, (lambda v: X + W * ((v - vmin) / (vmax - vmin))), (X, Y, W, H)


# ───────────────────────────── presentation setup ─────────────────────────────
def _set_theme(prs, theme):
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    th = root
    th.set("name", theme["name"])
    clr = root.find(".//a:clrScheme", ns)
    clr.set("name", theme["name"])
    for tag, hexv in theme["colors"].items():
        el = clr.find("a:" + tag, ns)
        for ch in list(el):
            el.remove(ch)
        etree.SubElement(el, qn("a:srgbClr")).set("val", hexv.lstrip("#"))
    fs = root.find(".//a:fontScheme", ns)
    fs.set("name", theme["name"])
    for kind, face in (("majorFont", theme["major"]), ("minorFont", theme["minor"])):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", face)
        f.find("a:ea", ns).set("typeface", face)
        cs = f.find("a:cs", ns)
        if cs is not None:
            cs.set("typeface", face)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", face)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _lststyle_xml(size, face_key, color, spc=0, ls=1.1, anchor="t", align="l"):
    face, bold, _, eak = FACE[face_key]
    ea = FACE[eak][0]
    return (f'<a:lstStyle xmlns:a="{A_NS}"><a:lvl1pPr marL="0" indent="0" algn="{align}" eaLnBrk="0" latinLnBrk="0">'
            f'<a:lnSpc><a:spcPct val="{int(ls*100000)}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef>'
            f'<a:buNone/><a:defRPr sz="{int(size*100)}" b="{1 if bold else 0}" spc="{int(spc*100)}">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{face}"/><a:ea typeface="{ea}"/><a:cs typeface="{ea}"/></a:defRPr></a:lvl1pPr></a:lstStyle>')


def style_placeholder(ph, x, y, w, h, size, face_key, color, spc=0, ls=1.1, anchor="t", prompt=None, align="l"):
    ph.left, ph.top, ph.width, ph.height = E(x), E(y), E(w), E(h)
    txBody = ph._element.find(qn("p:txBody"))
    bp = txBody.find(qn("a:bodyPr"))
    for ch in list(bp):
        bp.remove(ch)
    for k in ("lIns", "tIns", "rIns", "bIns"):
        bp.set(k, "0")
    bp.set("anchor", {"t": "t", "m": "ctr", "b": "b"}[anchor])
    bp.set("wrap", "square")
    etree.SubElement(bp, qn("a:noAutofit"))
    old = txBody.find(qn("a:lstStyle"))
    new = etree.fromstring(_lststyle_xml(size, face_key, color, spc, ls, align={"l": "l", "c": "ctr", "r": "r"}[align]))
    if old is not None:
        old.addprevious(new)
        txBody.remove(old)
    else:
        bp.addnext(new)
    if prompt is not None:
        for p in txBody.findall(qn("a:p")):
            txBody.remove(p)
        p = etree.SubElement(txBody, qn("a:p"))
        r = etree.SubElement(p, qn("a:r"))
        etree.SubElement(r, qn("a:rPr")).set("lang", "ko-KR")
        etree.SubElement(r, qn("a:t")).text = prompt


def slide_number_field(paras_style, align="r"):
    """슬라이드 번호 필드 문단 XML."""
    st = paras_style
    face, bold, _, eak = FACE[st["f"]]
    ea = FACE[st.get("ea", eak)][0]
    algn = {"l": "l", "c": "ctr", "r": "r", "ctr": "ctr"}.get(align, "r")   # OOXML 정렬값(“c”는 무효 → 복구 경고)
    return (f'<a:p xmlns:a="{A_NS}"><a:pPr algn="{algn}"/><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">'
            f'<a:rPr lang="en-US" sz="{int(st["s"]*100)}" b="{1 if bold else 0}" spc="{int(st.get("spc",0)*100)}">'
            f'<a:solidFill><a:srgbClr val="{st["c"]}"/></a:solidFill><a:latin typeface="{face}"/><a:ea typeface="{ea}"/></a:rPr>'
            f'<a:t>‹#›</a:t></a:fld></a:p>')


def add_page_number(slide_or_layout_shapes_target, x, y, w, h, st, align="r"):
    pass


class Deck:
    """프레젠테이션 + 팩 레이아웃 관리."""

    def __init__(self, theme, w=13.333, h=7.5):
        self.prs = Presentation()
        self.prs.slide_width = E(w)
        self.prs.slide_height = E(h)
        self.W, self.H = w, h
        _set_theme(self.prs, theme)
        self.layouts = {}
        self._scratch = None
        self.notes = []

    # 레이아웃 재구성 ------------------------------------------------------
    def keep_layouts(self, mapping):
        """mapping: {원래 인덱스: 새 이름}. 나머지 레이아웃 제거."""
        master = self.prs.slide_master
        los = list(master.slide_layouts)
        for i, lo in enumerate(los):
            if i in mapping:
                lo.name = mapping[i]
                self.layouts[mapping[i]] = lo
            else:
                master.slide_layouts.remove(lo)
        # 날짜/바닥글/번호 플레이스홀더 제거(필드 텍스트박스로 대체)
        for lo in self.layouts.values():
            for ph in list(lo.placeholders):
                if ph.placeholder_format.type in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
                    ph._element.getparent().remove(ph._element)

    def scratch(self):
        if self._scratch is None:
            lo = list(self.layouts.values())[-1]
            self._scratch = self.prs.slides.add_slide(lo)
        return self._scratch

    def move_to_layout(self, shape, layout_name):
        """스크래치 슬라이드에서 만든 도형을 레이아웃으로 이동(정적 장식용)."""
        lo = self.layouts[layout_name]
        el = shape._element
        el.getparent().remove(el)
        spTree = lo.shapes._spTree
        # id 재할당
        ids = [int(e.get("id")) for e in spTree.iter(qn("p:cNvPr")) if e.get("id", "").isdigit()]
        nid = max(ids + [1]) + 1
        el.find(".//" + qn("p:cNvPr")).set("id", str(nid))
        spTree.append(el)

    def drop_scratch(self):
        if self._scratch is None:
            return
        sldIdLst = self.prs.slides._sldIdLst
        for sldId in list(sldIdLst):
            if self.prs.part.related_part(sldId.rId) is self._scratch.part:
                self.prs.part.drop_rel(sldId.rId)
                sldIdLst.remove(sldId)
        self._scratch = None

    def field_box(self, target_shapes, x, y, w, h, st, align="r", prefix_paras=None):
        tb = target_shapes.add_textbox(E(x), E(y), E(w), E(h))
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.word_wrap = False
        txBody = tf._txBody
        for p in txBody.findall(qn("a:p")):
            txBody.remove(p)
        txBody.append(etree.fromstring(slide_number_field(st, align)))
        return tb

    # 슬라이드 -----------------------------------------------------------
    def slide(self, layout_name, notes=None):
        s = self.prs.slides.add_slide(self.layouts[layout_name])
        _CUR["slide"] = len(self.prs.slides) - (1 if self._scratch is not None else 0)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def save(self, path):
        self.drop_scratch()
        self.prs.save(path)


# ───────────────────────────── fills / backgrounds / images ─────────────────────────────
def _clr(hexv, alpha=None):
    c = etree.Element(qn("a:srgbClr"))
    c.set("val", hexv.lstrip("#").upper())
    if alpha is not None and alpha < 1:
        etree.SubElement(c, qn("a:alpha")).set("val", str(int(alpha * 100000)))
    return c


def _gradfill(stops, angle=90, kind="lin"):
    """stops=[(pos 0~1, hex, alpha)], angle 도(0=좌→우, 90=위→아래). kind=lin|circle."""
    g = etree.Element(qn("a:gradFill"))
    g.set("rotWithShape", "1")
    gs = etree.SubElement(g, qn("a:gsLst"))
    for st in stops:
        pos, hexv = st[0], st[1]
        alpha = st[2] if len(st) > 2 else None
        e = etree.SubElement(gs, qn("a:gs"))
        e.set("pos", str(int(pos * 100000)))
        e.append(_clr(hexv, alpha))
    if kind == "lin":
        lin = etree.SubElement(g, qn("a:lin"))
        lin.set("ang", str(int(angle * 60000)))
        lin.set("scaled", "0")
    else:
        pth = etree.SubElement(g, qn("a:path"))
        pth.set("path", "circle")
        ftr = etree.SubElement(pth, qn("a:fillToRect"))
        for k in ("l", "t", "r", "b"):
            ftr.set(k, "50000")
    return g


def set_fill(shape, color=None, alpha=None, grad=None, angle=90, kind="lin"):
    """도형 채움 교체: 단색(+투명도) 또는 그라디언트. 선은 건드리지 않음."""
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    if grad:
        new = _gradfill(grad, angle, kind)
    elif color:
        new = etree.Element(qn("a:solidFill"))
        new.append(_clr(color, alpha))
    else:
        new = etree.Element(qn("a:noFill"))
    geom = spPr.find(qn("a:prstGeom"))
    if geom is None:
        geom = spPr.find(qn("a:custGeom"))
    geom.addnext(new)
    return shape


def bg(target, color=None, grad=None, angle=90, kind="lin"):
    """슬라이드·레이아웃·마스터 배경. target = slide | layout | prs.slide_master"""
    cSld = target._element.find(qn("p:cSld"))
    old = cSld.find(qn("p:bg"))
    if old is not None:
        cSld.remove(old)
    bgel = etree.Element(qn("p:bg"))
    bgPr = etree.SubElement(bgel, qn("p:bgPr"))
    if grad:
        bgPr.append(_gradfill(grad, angle, kind))
    else:
        sf = etree.SubElement(bgPr, qn("a:solidFill"))
        sf.append(_clr(color or "FFFFFF"))
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.insert(0, bgel)


def picture(slide, path, x, y, w=None, h=None, crop=None, name=None):
    """이미지 삽입(사진·생성 이미지 자리). crop=(l,t,r,b) 0~1."""
    pic = slide.shapes.add_picture(path, E(x), E(y), E(w) if w else None, E(h) if h else None)
    if crop:
        pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = crop
    if name:
        pic.name = name
    return pic


def line_alpha(shape, alpha):
    """선 투명도."""
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is None:
        return
    sf = ln.find(qn("a:solidFill"))
    if sf is not None and len(sf):
        etree.SubElement(sf[0], qn("a:alpha")).set("val", str(int(alpha * 100000)))


def to_back(shape):
    """도형을 맨 뒤로(z-order). 배경 장식용."""
    el = shape._element
    tree = el.getparent()
    tree.remove(el)
    tree.insert(2, el)   # nvGrpSpPr, grpSpPr 다음
    return shape


def poly(slide, pts, fill=None, line=None, lw=0.75, closed=True, alpha=None, name=None):
    """자유형 다각형/꺾은선. pts=[(x_in, y_in), ...]. python-pptx FreeformBuilder 사용(유효한 custGeom 생성)."""
    fb = slide.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in pts[1:]], close=closed)
    s = fb.convert_to_shape()
    _strip_style(s)
    if fill:
        set_fill(s, fill, alpha=alpha)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(lw)
    else:
        s.line.fill.background()
    if name:
        s.name = name
    return s
