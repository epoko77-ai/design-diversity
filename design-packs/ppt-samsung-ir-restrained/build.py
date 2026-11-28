# -*- coding: utf-8 -*-
"""ppt-samsung-ir-restrained v5 — 글로벌 대기업 분기 IR 컨퍼런스 콜 덱 미러 템플릿 (가상 회사 '한결전자').
원본 근거: premium10v3/pages_src/samsung/p-01~p-15 (원본 PDF 페이지 이미지) + v3 page_mirror_plan.
"""
import os, sys, json, math
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                                   # noqa
from kit import _check_fit, _gradfill
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from pptx.util import Pt

# ── 팔레트 (원본 tokens.json 실측 hex + 같은 계열 명도 단계만) ──────────────────────
NAVY, NAVYF, INK, WHITE = "06122A", "030414", "010821", "FFFFFF"
BLUE, NLINE = "0028A8", "0D2062"
GRAY, GRAYD, PALE = "A5B3C6", "6F7986", "D9E0EA"       # GRAYD·PALE = A5B3C6 셰이드·틴트
SEC, THEAD, HAIR = "3D4E6F", "5C6B90", "D8DBE2"
ROWF, ROWF2 = "BBD2E8", "DDE8F3"                       # ROWF2 = BBD2E8 틴트
OFF, FOOT, NAV2 = "F6F8FA", "0E1930", "1C2955"         # NAV2 = 0D2062~3D4E6F 사이 네이비 단계
SW, SH = 13.333, 7.5
WM = "HANGYUL"

D = Deck({"name": "HANGYUL IR", "colors": {
    "dk1": INK, "lt1": WHITE, "dk2": NAVY, "lt2": OFF, "accent1": BLUE, "accent2": NLINE,
    "accent3": GRAY, "accent4": ROWF, "accent5": SEC, "accent6": THEAD, "hlink": BLUE, "folHlink": NLINE},
    "major": "Pretendard", "minor": "Pretendard"})
L1, L2, L3, L4 = "01 표지 · 사옥 사진", "02 다크 · 인덱스", "03 본문 · 실적 헤더", "04 마무리 · 사옥 사진"
D.keep_layouts({0: L1, 1: L3, 2: L4, 5: L2})


def ph_of(lo, idx):
    return [p for p in lo.placeholders if p.placeholder_format.idx == idx][0]


def wordmark(tgt, xr, y, size, color):
    st = S("xbold", size, color, spc=round(size * 0.14, 1))
    w = text_fit_w(P(WM, st)) + 0.06
    return text(tgt, xr - w, y, w, size / 72 * 1.45, P(WM, st, a="r"), anchor="m", check=False, name="워드마크")


def kr_mark(tgt, xr, y):
    """표지·마무리 사명 표기 — 한글 사명 한 줄(Pretendard Bold)."""
    return text(tgt, xr - 2.0, y, 2.0, 0.3, P("한결전자", S("bold", 14, WHITE), a="r"), anchor="m", check=False, name="사명")


# ── 마스터·레이아웃 ─────────────────────────────────────────────────────────
bg(D.prs.slide_master, WHITE)
bg(D.layouts[L1], grad=[(0, NAV2), (0.5, NAVY), (1, NAVYF)], angle=60)
bg(D.layouts[L2], NAVYF)
bg(D.layouts[L3], WHITE)
bg(D.layouts[L4], grad=[(0, NAVYF), (0.55, NAVY), (1, NAV2)], angle=100)

TT = PP_PLACEHOLDER.TITLE
for lo in (L2, L3):
    style_placeholder(ph_of(D.layouts[lo], 0), 0.49, 0.40, 10.5, 0.58, 30, "bold", WHITE, spc=-0.6, ls=1.0,
                      anchor="b", prompt="헤드라인 — 짧은 IR 표제")
style_placeholder(ph_of(D.layouts[L3], 1), 0.49, 1.02, 10.5, 0.30, 14, "semi", WHITE, prompt="부제 — 작성 기준·단위")
style_placeholder(ph_of(D.layouts[L1], 0), 0.49, 0.62, 8.0, 1.05, 60, "bold", WHITE, spc=-1.5, ls=1.0,
                  prompt="회사명")
style_placeholder(ph_of(D.layouts[L1], 1), 0.49, 5.98, 7.0, 0.72, 16, "reg", WHITE, ls=1.25, prompt="실적 발표:\n0000년 0분기 경영실적")
style_placeholder(ph_of(D.layouts[L4], 0), 2.2, 2.42, 8.93, 1.2, 66, "bold", WHITE, spc=-1.5, anchor="m", align="c",
                  prompt="감사합니다")
_b = ph_of(D.layouts[L4], 1)
_b._element.getparent().remove(_b._element)

sc = D.scratch()
# 본문: 헤더 그라데이션(원본 실측 0→23%: 검정→네이비→회청→흰색) + 상단 헤어라인 + 우상단 워드마크
hdr = box(sc, 0, 0, SW, 1.76, fill=NAVYF, name="헤더 그라데이션")
set_fill(hdr, grad=[(0, NAVYF), (0.25, FOOT), (0.42, NAV2), (0.59, SEC), (0.77, GRAY), (0.92, OFF), (1, WHITE)], angle=90)
for lo in (L3,):
    D.move_to_layout(hdr, lo)
for lo in (L2, L3):
    D.move_to_layout(line(sc, 0.507, 0.255, 11.10, 0.255, HAIR, 0.75, name="상단 헤어라인"), lo)
    D.move_to_layout(wordmark(sc, 12.88, 0.27, 12.5, WHITE), lo)


# ── 공통 헬퍼 ───────────────────────────────────────────────────────────────
def set_title(s, t, size=30, w=10.5, h=0.58):
    st = S("bold", size, WHITE, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(t, st, ls=1.0))
    _check_fit(P(t, st, ls=1.0), w, h, label="title")


def set_sub(s, t):
    fill_tf(ph_of(s, 1).text_frame, P(t, S("semi", 14, WHITE)))


def clean(s):
    for ph in list(s.placeholders):
        if ph.has_text_frame and not ph.text_frame.text.strip():
            ph._element.getparent().remove(ph._element)


class Grp:
    """사진 슬롯 그룹 — 그룹째 지우고 사진을 넣는다."""
    def __init__(self, s, name):
        self.g = s.shapes.add_group_shape()
        self.g.name = name
        self.shapes = self.g.shapes

    def done(self):
        try:
            self.shapes._recalculate_extents()
        except Exception:
            pass
        return self.g


def lerp(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)


def clip_seg(x1, y1, x2, y2, r):
    x0, y0, xa, ya = r
    dx, dy = x2 - x1, y2 - y1
    u1, u2 = 0.0, 1.0
    for p, q in ((-dx, x1 - x0), (dx, xa - x1), (-dy, y1 - y0), (dy, ya - y1)):
        if p == 0:
            if q < 0:
                return None
        else:
            t = q / p
            if p < 0:
                u1 = max(u1, t)
            else:
                u2 = min(u2, t)
    if u1 >= u2:
        return None
    return (x1 + u1 * dx, y1 + u1 * dy, x1 + u2 * dx, y1 + u2 * dy)


def clip_poly(pts, r):
    x0, y0, x1, y1 = r

    def cl(pts, inside, inter):
        out = []
        for i in range(len(pts)):
            cur, prev = pts[i], pts[i - 1]
            if inside(cur):
                if not inside(prev):
                    out.append(inter(prev, cur))
                out.append(cur)
            elif inside(prev):
                out.append(inter(prev, cur))
        return out

    ix = lambda xc: (lambda a, b: (xc, a[1] + (b[1] - a[1]) * (xc - a[0]) / (b[0] - a[0])))
    iy = lambda yc: (lambda a, b: (a[0] + (b[0] - a[0]) * (yc - a[1]) / (b[1] - a[1]), yc))
    for inside, inter in ((lambda p: p[0] >= x0, ix(x0)), (lambda p: p[0] <= x1, ix(x1)),
                          (lambda p: p[1] >= y0, iy(y0)), (lambda p: p[1] <= y1, iy(y1))):
        pts = cl(pts, inside, inter)
        if not pts:
            return []
    return pts


def seg(tgt, a, b, r, color, alpha, w=0.5):
    c = clip_seg(a[0], a[1], b[0], b[1], r)
    if c:
        ln = line(tgt, *c, color, w)
        line_alpha(ln, alpha)


def facade(s, name, faces, rect, edge=None, k=1.0):
    """원본 사옥 사진 자리 — 유리 커튼월의 원근 격자를 네이비 톤으로 흉내 낸 이미지 슬롯."""
    g = Grp(s, name)
    for f in faces:
        q = f["q"]
        pts = clip_poly(q, rect)
        if len(pts) >= 3:
            sh = poly(g, pts, fill=FOOT)
            set_fill(sh, grad=[(p, c, a * k) for p, c, a in f["grad"]], angle=f.get("ang", 90))
        TL, TR, BR, BL = q
        for i in range(1, f["nf"]):
            t = (i / f["nf"]) ** f.get("ef", 1.0)
            seg(g, lerp(TL, BL, t), lerp(TR, BR, t), rect, GRAY, f.get("af", 0.12) * k)
        for j in range(1, f["nc"]):
            u = (j / f["nc"]) ** f.get("ec", 1.0)
            seg(g, lerp(TL, TR, u), lerp(BL, BR, u), rect, GRAY, f.get("ac", 0.16) * k)
        if f.get("glint"):
            u0, u1, v0, v1, a = f["glint"]
            gp = clip_poly([lerp(TL, TR, u0), lerp(TL, TR, u1), lerp(BL, BR, v1), lerp(BL, BR, v0)], rect)
            if len(gp) >= 3:
                sh = poly(g, gp, fill=SEC)
                set_fill(sh, grad=[(0, SEC, 0), (0.5, GRAY, a * k), (1, SEC, 0)], angle=0)
    if edge:
        seg(g, edge[0], edge[1], rect, HAIR, 0.32 * k, 1.0)
    return g


def plot_frame(X, Y, W, H, l=0.12, t=0.45, r=0.12, b=0.40):
    x, y, w, h = X - l, Y - t, W + l + r, H + t + b
    return (x, y, w, h), ((X - x) / w, (Y - y) / h, W / w, H / h)


GPAST = [(0, GRAY), (1, GRAYD)]          # 원본 과거 막대: A5B3C6 → 6F7986 세로 그라데이션
GCUR = [(0, BLUE), (1, NLINE)]           # 원본 p-08 현재 막대: 0028A8 → 짙은 네이비


def grad_pt(fmt, stops):
    spPr = fmt._element.get_or_add_spPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)
    g = _gradfill(stops, 90)
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(g)
    else:
        spPr.insert(0, g)


def bars(s, X, Y, W, H, cats, series, vmax, gap, colors, labels, stacked=False, cat_size=10.5, sep=False):
    (x, y, w, h), pl = plot_frame(X, Y, W, H)
    cd = CategoryChartData()
    cd.categories = cats
    for nm, v in series:
        cd.add_series(nm, v, number_format='0.0')
    ct = XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED
    ch = s.shapes.add_chart(ct, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 10, SEC, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = vmax, 0
    axis_style(ch.category_axis, SEC, cat_size, line=HAIR, face="semi")
    ch.category_axis.tick_labels.font.bold = True
    pp = ch.plots[0]
    pp.gap_width = gap
    if stacked:
        pp.overlap = 100
    for si, ser in enumerate(pp.series):
        for pi, c in enumerate(colors[si]):
            fmt = ser.points[pi].format
            if isinstance(c, list):
                fill_of(fmt, GRAY)
                grad_pt(fmt, c)
            else:
                fill_of(fmt, c, line=WHITE if (sep and si > 0) else None, lw=0.75)
        if labels[si]:
            pos, col, sz = labels[si]
            dl = ser.data_labels
            dl.show_value = True
            dl.position = pos
            dl.number_format, dl.number_format_is_linked = '0.0', False
            dl.font.size, dl.font.bold = Pt(sz), True
            dl.font.color.rgb = rgb(col)
    chart_fonts(ch)
    return bar_geom(x, y, w, h, pl, len(cats), gap, vmax)


def op_line(s, X, Y, W, H, cats, vals, vmax, sz=10, lab=WHITE):
    (x, y, w, h), pl = plot_frame(X, Y, W, H)
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("영업이익", vals, number_format='0.0')
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 10, SEC, plot_layout=pl)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = vmax, 0
    axis_style(ch.category_axis, visible=False)
    ser = ch.plots[0].series[0]
    ser.smooth = False
    ser.format.line.color.rgb = rgb(GRAYD)
    ser.format.line.width = Pt(1.5)
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 7
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = rgb(WHITE)
    ser.marker.format.line.color.rgb = rgb(GRAYD)
    ser.marker.format.line.width = Pt(1)
    dl = ser.data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.ABOVE
    dl.number_format, dl.number_format_is_linked = '0.0', False
    dl.font.size, dl.font.bold = Pt(sz), True
    dl.font.color.rgb = rgb(lab)
    for va in ch._chartSpace.iter(qn("c:valAx")):
        cb = va.find(qn("c:crossBetween"))
        if cb is None:
            cb = etree.SubElement(va, qn("c:crossBetween"))
            anchor = va.find(qn("c:crosses"))
            if anchor is None:
                anchor = va.find(qn("c:crossesAt"))
            if anchor is not None:
                anchor.addnext(cb)
        cb.set("val", "between")
    chart_fonts(ch)


def axis_break(s, xm, yb):
    """원본의 불연속 시간축 표시(≈) — 분기를 건너뛸 때만."""
    text(s, xm - 0.2, yb - 0.08, 0.4, 0.4, P("≈", S("semi", 21, GRAYD), a="c"), anchor="m", rot=90, check=False)


def legend(s, x, y, gap=0.36, size=10.5):
    b1 = box(s, x, y + 0.03, 0.2, 0.2, fill=GRAY)
    set_fill(b1, grad=[(0, OFF), (1, GRAY)], angle=0)
    box(s, x + 0.2, y + 0.03, 0.2, 0.2, fill=BLUE)
    text(s, x + 0.5, y, 1.35, 0.26, P("매출(조원)", S("semi", size, INK)), anchor="m")
    yy = y + gap + 0.13
    line(s, x, yy, x + 0.4, yy, GRAYD, 1.25)
    for cx in (x, x + 0.4):
        box(s, cx - 0.055, yy - 0.055, 0.11, 0.11, fill=WHITE, line=GRAYD, lw=0.75, shape="oval")
    text(s, x + 0.5, yy - 0.13, 1.35, 0.26, P("영업이익(조원)", S("semi", size, INK)), anchor="m")


def yoy_arrow(s, a, b, label):
    line(s, a[0], a[1], b[0], b[1], BLUE, 1.25, tail="triangle")
    m = lerp(a, b, 0.5)
    st = S("bold", 10.5, INK)
    w = text_fit_w(P(label, st)) + 0.3
    box(s, m[0] - w / 2, m[1] - 0.14, w, 0.28, fill=WHITE, line=BLUE, lw=0.75, shape="round", adj=[0.5],
        paras=P(label, st, a="c"), inset=0.04, inset_tb=0)


def growth(cur, prev, pct=True):
    if pct:
        g = (cur / prev - 1) * 100
        if abs(g) < 0.05:
            return "-"
        s = f"{abs(g):.1f}%" if abs(g) < 1 else f"{abs(g):.0f}%"
    else:
        g = round(cur - prev, 1)
        if g == 0:
            return "-"
        s = f"{abs(g):.1f}"
    return s + ("↑" if g > 0 else "↓")


def num(v, d=1, comma=False):
    if v is None:
        return ""
    s = f"{abs(v):,.{d}f}" if comma else f"{abs(v):.{d}f}"
    return f"({s})" if v < 0 else s


def set_dash(tb, cells):
    for (r, c, side) in cells:
        ln = tb.tbl.cell(r, c)._tc.get_or_add_tcPr().find(qn("a:ln" + side))
        if ln is not None and ln.find(qn("a:prstDash")) is not None:
            ln.find(qn("a:prstDash")).set("val", "sysDot")


def ir_table(s, x, y, colw, rowh, header, rows, kinds, boxes=(), size=9.5, hsize=9.5, unit_size=8,
             label_size=None, indent_guides=True):
    """원본 IR 표 문법: 헤더 아래 잉크 룰, 행간 점선 헤어라인, 라벨열 오른쪽 잉크 세로선, 데이터열 점선,
    핵심 행 #BBD2E8 채움, 하위 그룹 행 틴트 채움, 계층 들여쓰기, 강조열은 #0028A8 상자."""
    label_size = label_size or size
    tb = Table(s, x, y, colw, rowh)
    nC, nR = len(colw), len(rows) + 1
    dashed = []
    for c, h in enumerate(header):
        if c == 0:
            tb.cell(0, 0, P(h, S("reg", unit_size, INK)), anchor="b", mb=0.04)
        else:
            col = BLUE if kinds[c] in ("pct", "chg") else INK
            tb.cell(0, c, P(h, S("semi", hsize, col), a="r", ls=1.0), anchor="b", mb=0.04)
        tb.border(0, c, "B", INK, 1.25)
    for r, row in enumerate(rows, start=1):
        lv, fill, bold = row.get("level", 0), row.get("fill"), row.get("bold", False)
        lab_align = row.get("align", "l")
        lab = row["label"]
        if isinstance(lab, tuple):
            paras = [P(lab[0], S("semi" if bold else "reg", label_size, INK), ls=1.0),
                     P(lab[1], S("reg", 7.5, THEAD), ls=1.0)]
        else:
            paras = P(lab, S("semi" if bold else "reg", label_size, INK), a=lab_align)
        tb.cell(r, 0, paras, ml=0.06 + 0.17 * lv, mr=0.12 if lab_align == "r" else 0.06)
        for c in range(1, nC):
            v = row["cells"][c - 1]
            k = kinds[c]
            col = BLUE if k in ("pct", "chg") else INK
            face_ = "semi" if (bold and k == "num") else ("semi" if k == "chg" else "reg")
            tb.cell(r, c, P(v, S(face_, size, col), a="r"))
        for c in range(nC):
            if fill:
                tb.fill(r, c, fill)
            if r < nR - 1:
                tb.border(r, c, "B", GRAY, 0.5)
                dashed.append((r, c, "B"))
            else:
                tb.border(r, c, "B", INK, 0.75)
    for r in range(nR):
        tb.border(r, 0, "R", INK, 0.75)
        for c in range(1, nC - 1):
            tb.border(r, c, "R", GRAY, 0.5)
            dashed.append((r, c, "R"))
    tb.finalize()
    set_dash(tb, dashed)
    # 들여쓰기 영역은 채움 없이(원본: 하위 행 채움은 들여쓰기 시작점부터)
    for r, row in enumerate(rows, start=1):
        lv = row.get("level", 0)
        cx, cy, cw, chh = tb.cell_xy(r, 0)
        if lv >= 1 and row.get("fill"):
            box(s, cx, cy + 0.006, 0.06 + 0.17 * (lv - 1) + 0.1, chh - 0.012, fill=WHITE)
    if indent_guides:
        for r, row in enumerate(rows, start=1):
            lv = row.get("level", 0)
            kids = []
            for r2 in range(r + 1, nR):
                if rows[r2 - 1].get("level", 0) > lv:
                    kids.append(r2)
                else:
                    break
            if kids and lv >= 0 and rows[kids[0] - 1].get("level", 0) >= 1 and row.get("guide", True):
                gx = x + 0.06 + 0.17 * lv + 0.1
                _, y0, _, _ = tb.cell_xy(kids[0], 0)
                _, y1, _, hh = tb.cell_xy(kids[-1], 0)
                line(s, gx, y0, gx, y1 + hh, GRAY, 0.5)
    for c0, c1 in boxes:
        bx, by, _, _ = tb.cell_xy(0, c0)
        bw = sum(colw[c0:c1 + 1])
        box(s, bx + 0.01, by, bw - 0.02, sum(rowh), line=BLUE, lw=2.0, name="강조열 상자")
    return tb


def panel(s, x=0.3, y=1.86, w=3.45, h=5.27):
    line(s, x + w, y, x + w, y + h, HAIR, 1.5)
    line(s, x, y + h, x + w, y + h, HAIR, 1.5)


def panel_label(s, y, label, unit="단위: 조원"):
    text(s, 0.5, y, 3.0, 0.32, P(label, S("semi", 15, BLUE)), anchor="m")
    text(s, 0.5, y + 0.32, 3.0, 0.22, P(unit, S("semi", 9, BLUE)), anchor="m")


def side_label(s, x, ymid, t):
    text(s, x, ymid - 0.2, 0.75, 0.4, P(t, S("semi", 9, BLUE), ls=1.0), anchor="m")


def timeframes(s, sections, ys=(1.62, 3.47, 5.32), x0=3.95, x1=12.95, bottom=7.25):
    for k, (lab, kind, items) in enumerate(sections):
        y = ys[k]
        st = S("semi", 10.5, WHITE if kind == "fill" else BLUE)
        pw = max(1.8, text_fit_w(P(lab, st)) + 0.5)
        box(s, x0, y, pw, 0.26, fill=BLUE if kind == "fill" else ROWF2, line=None if kind == "fill" else BLUE,
            lw=0.75, shape="round", adj=[0.5], paras=P(lab, st, a="c"), inset=0.04, inset_tb=0, name="타임프레임 라벨")
        line(s, x0 + pw, y + 0.13, x1, y + 0.13, NLINE, 0.75)
        paras = []
        for kk, t in items:
            if kk == "c":
                paras.append(P(t, S("semi", 10.5, INK), sb=3, ls=1.15))
            elif kk == "h":
                paras.append(P(t, S("semi", 11.5, INK), sb=4, ls=1.15))
            else:
                paras.append(P(t, S("reg", 10.5, INK), bullet="•", indent=0.1, lvl_indent=0.16, ls=1.22))
        y2 = ys[k + 1] if k + 1 < len(ys) else bottom
        text(s, x0 + 0.1, y + 0.3, x1 - x0 - 0.1, y2 - y - 0.36, paras)


# ── 데이터 (모든 수치는 아래에서 계산·교차 확인) ──────────────────────────────────
Q3 = ["4Q25", "3Q26", "4Q26"]
Y3 = ["2024", "2025", "2026"]
Q5 = ["4Q25", "1Q26", "2Q26", "3Q26", "4Q26"]
SALES_5, OP_5 = [61.2, 64.8, 68.7, 68.4, 74.6], [4.8, 7.6, 8.6, 8.9, 12.3]
SALES_Q, OP_Q = [SALES_5[0], SALES_5[3], SALES_5[4]], [OP_5[0], OP_5[3], OP_5[4]]
SALES_Y, OP_Y = [228.4, 246.0, 276.5], [9.6, 21.7, 37.4]
assert round(sum(SALES_5[1:]), 1) == SALES_Y[2] and round(sum(OP_5[1:]), 1) == OP_Y[2]
# 손익 (4Q25, 3Q26, 4Q26, 2025, 2026)
P5 = ["4Q25", "3Q26", "4Q26", "2025", "2026"]
SAL = [61.2, 68.4, 74.6, 246.0, 276.5]
OPR = [4.8, 8.9, 12.3, 21.7, 37.4]
COGS = [41.9, 44.5, 46.3, 166.6, 177.9]
GP = [round(a - b, 1) for a, b in zip(SAL, COGS)]
SGA = [round(a - b, 1) for a, b in zip(GP, OPR)]
RND = [7.2, 7.6, 8.1, 28.9, 31.0]
OTH = [0.1, -0.2, -0.1, 0.3, -0.4]
EQM = [0.2, 0.3, 0.2, 0.7, 1.0]
FIN = [0.9, 1.1, 1.0, 3.6, 4.2]
PBT = [round(a + b + c + d, 1) for a, b, c, d in zip(OPR, OTH, EQM, FIN)]
TAX = [0.9, 1.8, 2.4, 4.4, 7.6]
NP = [round(a - b, 1) for a, b in zip(PBT, TAX)]
NPC = [4.9, 8.0, 10.6, 21.1, 33.4]
SHARES = 4.2e9
EPS = [v * 1e12 / SHARES for v in NPC]
DEP = [10.60, 11.30, 11.48, 41.27, 45.13]
assert NP == [5.1, 8.3, 11.0, 21.9, 34.6], NP
# 재무상태 (십억원) 25.12.31 / 26.09.30 / 26.12.31
BS_A = [("현금성자산※", [88412.6, 92105.3, 101876.4]), ("매출채권", [36208.1, 41577.9, 42930.2]),
        ("재고자산", [44016.7, 45880.4, 43512.9]), ("투자자산", [27553.2, 29104.6, 33870.5]),
        ("유형자산", [171340.8, 176902.1, 182455.7]), ("무형자산", [19872.4, 20416.8, 21903.6]),
        ("기타자산", [35690.5, 37218.0, 38104.9])]
BS_L = [("차입금", [16204.5, 14388.2, 17906.1]), ("매입채무", [10512.8, 12077.4, 11240.6]),
        ("기타채무·미지급비용", [40833.0, 37615.9, 45718.3]), ("당기법인세부채", [3602.7, 5218.4, 6033.1]),
        ("선수수익·기타선수금", [2416.9, 2508.2, 2497.0]), ("기타부채", [21560.4, 22904.1, 24183.7])]
TA = [round(sum(v[i] for _, v in BS_A), 1) for i in range(3)]
TL = [round(sum(v[i] for _, v in BS_L), 1) for i in range(3)]
EQ = [round(a - b, 1) for a, b in zip(TA, TL)]
CASH = BS_A[0][1]
DEBT = BS_L[0][1]
NETCASH = [round((c - d) / 1000, 2) for c, d in zip(CASH, DEBT)]
# 수익성 지표 (분기는 연환산, 기말 잔액 기준) — 4Q25↔25.12.31, 3Q26↔26.09.30, 4Q26·2026↔26.12.31, 2025↔25.12.31
BIDX = [0, 1, 2, 0, 2]
ANN = [4, 4, 4, 1, 1]
ROE = [NP[i] * ANN[i] / (EQ[BIDX[i]] / 1000) * 100 for i in range(5)]
PROF = [NP[i] / SAL[i] for i in range(5)]
TURN = [SAL[i] * ANN[i] / (TA[BIDX[i]] / 1000) for i in range(5)]
LEV = [TA[BIDX[i]] / EQ[BIDX[i]] for i in range(5)]
EBM = [(OPR[i] + DEP[i]) / SAL[i] * 100 for i in range(5)]
# 현금흐름 (조원) 2025 / 4Q26 / 2026
CF = [("기초 현금※", [79.62, round(CASH[1] / 1000, 2), round(CASH[0] / 1000, 2)], "fill"),
      ("영업활동 현금흐름", [66.35, 24.62, 81.36], "fill"),
      ("순이익", [NP[3], NP[2], NP[4]], 1), ("감가상각비", [DEP[3], DEP[2], DEP[4]], 1),
      ("투자활동 현금흐름", [-49.72, -11.93, -55.49], "fill"), ("유형자산 취득", [-45.08, -12.06, -48.77], 1),
      ("재무활동 현금흐름", [-7.84, -2.92, -12.40], "fill"), ("차입금 증감", [3.12, round((DEBT[2] - DEBT[1]) / 1000, 2),
                                                                  round((DEBT[2] - DEBT[0]) / 1000, 2)], 1),
      ("자기주식 취득", [-1.05, -4.00, -4.20], 1), ("배당금 지급", [-9.81, -2.46, -9.84], 1)]
for i, (beg, end) in enumerate(((79.62, CASH[0]), (CASH[1], CASH[2]), (CASH[0], CASH[2]))):
    flow = round(CF[1][1][i] + CF[4][1][i] + CF[6][1][i], 2)
    assert abs(round(end / 1000, 2) - round(beg if beg < 1000 else beg / 1000, 2) - flow) < 0.011, (i, flow)
# 부문 (조원)
SEG_S = [("전사 합계", 0, ROWF, [61.2, 68.4, 74.6, 246.0, 276.5]),
         ("CX 부문", 1, ROWF2, [36.0, 37.2, 39.5, 150.4, 155.2]),
         ("MN", 2, None, [22.8, 25.4, 24.6, 98.2, 103.5]),
         ("모바일", 3, None, [22.1, 24.8, 23.9, 95.6, 100.9]),
         ("VA", 2, None, [12.6, 11.3, 14.2, 49.8, 50.6]),
         ("영상", 3, None, [7.4, 6.1, 8.2, 27.3, 27.9]),
         ("SC 부문", 1, ROWF2, [19.4, 25.1, 28.4, 75.2, 98.0]),
         ("메모리", 2, None, [14.6, 19.8, 24.1, 56.4, 77.9]),
         ("HD", 1, ROWF2, [6.1, 6.4, 7.1, 23.6, 25.3]),
         ("오토", 1, ROWF2, [2.6, 2.7, 3.0, 10.3, 11.0])]
SEG_O = [("전사 합계", 0, ROWF, [4.8, 8.9, 12.3, 21.7, 37.4]),
         ("CX 부문", 1, ROWF2, [2.1, 3.4, 2.6, 12.8, 13.9]),
         ("MN", 2, None, [1.8, 3.1, 2.0, 11.0, 12.1]),
         ("VA", 2, None, [0.2, 0.1, 0.4, 1.4, 1.2]),
         ("SC 부문", 1, ROWF2, [1.9, 4.6, 8.7, 6.2, 20.3]),
         ("HD", 1, ROWF2, [0.6, 0.8, 1.0, 2.3, 3.0]),
         ("오토", 1, ROWF2, [0.2, 0.2, 0.3, 0.8, 0.9])]
assert SEG_S[0][3] == SAL and SEG_O[0][3] == OPR
SEGD = {r[0]: r[3] for r in SEG_S}
SEGOD = {r[0]: r[3] for r in SEG_O}
SC_S = [SEGD["SC 부문"][i] for i in range(3)]
MEM = [SEGD["메모리"][i] for i in range(3)]
LF = [round(a - b, 1) for a, b in zip(SC_S, MEM)]
VA_S, VID = SEGD["VA"][:3], SEGD["영상"][:3]
VA_REST = [round(a - b, 1) for a, b in zip(VA_S, VID)]
YOY_Q = growth(SALES_Q[2], SALES_Q[0])            # 22%↑
QOQ_Q = growth(SALES_Q[2], SALES_Q[1])            # 9%↑
YOY_Y = growth(SALES_Y[2], SALES_Y[1])            # 12%↑
NAV = ["발표자", "2026년 4분기\n경영실적", "사업부문별\n실적", "부록"]
NAV_X = [1.44, 3.71, 6.73, 10.07]

# ═══════════════════════════════ 슬라이드 ═══════════════════════════════
FULL = (0, 0, SW, SH)

# 01 표지 — p-01
s = D.slide(L1, f"[{L1}] 원본 p-01 미러. 한글 사명은 제목 개체(한 줄), 영문 사명은 그 아래 작은 보조 라벨, 발표명은 부제 개체(1행 굵게 + 2행 보통)에 넣는다. "
                "'사진 슬롯' 그룹을 지우고 사옥·제품 사진을 넣은 뒤 맨 뒤로 보내고, 사진 위 바닥 밴드·헤어라인·워드마크는 그대로 둔다.")
fill_tf(s.shapes.title.text_frame, P("한결전자", S("bold", 60, WHITE, spc=-1.5), ls=1.0))
text(s, 0.52, 1.72, 6.0, 0.26, P("HANGYUL ELECTRONICS", S("semi", 10, HAIR, spc=2.4)), anchor="m", name="영문 보조 라벨")
fill_tf(ph_of(s, 1).text_frame, [P("실적 발표:", S("bold", 16, WHITE), ls=1.25),
                                  P("2026년 4분기 경영실적", S("reg", 16, WHITE), ls=1.25)])
band_ = box(s, 0, 5.69, SW, SH - 5.69, fill=FOOT, name="바닥 밴드")
set_fill(band_, FOOT, alpha=0.72)
to_back(band_)
g = facade(s, "사진 슬롯 — 사옥 외관(사진으로 교체)", [
    dict(q=[(5.2, 0.35), (8.75, -0.5), (8.4, 7.9), (4.1, 8.7)], nf=30, nc=12, ef=1.08, ec=0.8,
         grad=[(0, SEC, 0.42), (1, NAV2, 0.30)], ang=90, af=0.13, ac=0.17),
    dict(q=[(8.75, -0.5), (14.2, 0.7), (14.6, 8.9), (8.4, 7.9)], nf=30, nc=16, ef=1.08, ec=1.15,
         grad=[(0, NAV2, 0.55), (0.6, FOOT, 0.25), (1, SEC, 0.30)], ang=0, af=0.10, ac=0.13,
         glint=(0.52, 0.66, 0.30, 0.44, 0.22))], FULL, edge=((8.75, -0.5), (8.4, 7.9)))
text(g, 10.75, 5.36, 2.1, 0.2, P("PHOTO · 사옥 외관 사진으로 교체", S("reg", 7, THEAD, spc=0.4), a="r"), check=False)
to_back(Grp.done(g))
hl = line(s, 0, 5.69, SW, 5.69, WHITE, 0.75)
line_alpha(hl, 0.55)
kr_mark(s, 12.85, 6.0)
clean(s)

# 02 유의사항 — p-02
s = D.slide(L2, f"[{L2}] 원본 p-02(디스클레이머) 미러. 다크 플랫 배경 위 본문 11pt 흰 글씨, 좌측 정렬, 문단 간격으로만 구분한다. "
                "우측 '사진 슬롯' 그룹은 사옥 사진으로 바꾸거나 지워도 된다(상단 0.62in 아래만 쓴다).")
set_title(s, "유의사항")
g = facade(s, "사진 슬롯 — 사옥 외관(사진으로 교체)", [
    dict(q=[(7.4, 0.2), (10.6, -0.4), (10.2, 8.0), (6.2, 8.8)], nf=26, nc=10, ef=1.1, ec=0.8,
         grad=[(0, SEC, 0.30), (1, NAV2, 0.15)], af=0.09, ac=0.11),
    dict(q=[(10.6, -0.4), (14.6, 0.9), (14.9, 9.0), (10.2, 8.0)], nf=26, nc=12, ef=1.1, ec=1.15,
         grad=[(0, NAV2, 0.40), (1, FOOT, 0.15)], ang=0, af=0.08, ac=0.10, glint=(0.5, 0.64, 0.3, 0.44, 0.14))],
    (6.0, 0.62, SW, SH), edge=((10.6, -0.4), (10.2, 8.0)), k=0.85)
to_back(Grp.done(g))
BODY = S("reg", 11, OFF)
paras = [P("이 자료의 수치는 한국채택국제회계기준(K-IFRS) 연결 기준으로 집계한 잠정치이며, 외부 감사인의 검토를 마치지 않았습니다.", BODY, ls=1.45, sa=9),
         P("감사 과정에서 수치가 조정되면 확정 공시로 다시 알려 드립니다.", BODY, ls=1.45, sa=9),
         P("전망·계획·목표로 표시한 내용은 발표일 현재 회사가 가진 정보와 가정에 근거합니다. "
           "회사는 이후 사정이 바뀌어도 이 내용을 갱신할 의무를 지지 않습니다.", BODY, ls=1.45, sa=9),
         P("실제 결과는 다음 요인에 따라 전망과 달라질 여지가 있습니다.", BODY, ls=1.45, sa=5),
         P("주요 시장의 수요 변화와 경쟁사 가격 정책", BODY, bullet="·", indent=0.05, lvl_indent=0.15, ls=1.45),
         P("환율과 원자재 조달 비용의 변동", BODY, bullet="·", indent=0.05, lvl_indent=0.15, ls=1.45),
         P("각국의 통상 규제와 공급망 차질", BODY, bullet="·", indent=0.05, lvl_indent=0.15, ls=1.45, sa=9),
         P("투자 판단은 투자자 본인의 책임으로 하시기 바랍니다.", BODY, ls=1.45)]
text(s, 0.49, 1.95, 9.6, 4.9, paras)
clean(s)


def index_slide(title, active, notes):
    s = D.slide(L2, notes)
    set_title(s, title)
    g = Grp(s, "사진 슬롯 — 제품 매크로(사진으로 교체)")
    r = (0, 0.62, SW, SH)
    p0, p1 = (0.2, 0.75), (10.4, 7.2)
    dx, dy = p1[0] - p0[0], p1[1] - p0[1]
    L = math.hypot(dx, dy)
    nx, ny = -dy / L, dx / L
    for wf, col, a in ((2.6, SEC, 0.10), (1.3, THEAD, 0.10), (0.34, GRAY, 0.09)):
        hw = wf / 2
        pts = clip_poly([(p0[0] + nx * hw, p0[1] + ny * hw), (p1[0] + nx * hw, p1[1] + ny * hw),
                         (p1[0] - nx * hw, p1[1] - ny * hw), (p0[0] - nx * hw, p0[1] - ny * hw)], r)
        poly(g, pts, fill=col, alpha=a)
    for kk in range(12):
        off = (-0.5 + (kk + 0.5) / 12) * 2.2
        seg(g, (p0[0] + nx * off, p0[1] + ny * off), (p1[0] + nx * off, p1[1] + ny * off), r, GRAY, 0.09)
    for i in range(7):            # 다이 격자 — 칩 표면 질감
        for j in range(5):
            cx_, cy_ = 7.25 + i * 0.16 + j * 0.10, 4.75 + j * 0.16 - i * 0.06
            sq = box(g, cx_, cy_, 0.1, 0.1, fill=GRAY)
            set_fill(sq, GRAY, alpha=0.07 + 0.02 * ((i + j) % 3))
    text(g, 10.6, 6.95, 2.3, 0.2, P("PHOTO · 제품 매크로 사진으로 교체", S("reg", 7, THEAD, spc=0.4), a="r"), check=False)
    to_back(g.done())
    for i, (lab, x) in enumerate(zip(NAV, NAV_X)):
        on = active is None or i == active
        col = WHITE if on else THEAD
        line(s, x, 3.72, x, 4.36, col, 1.0)
        nxt = NAV_X[i + 1] if i + 1 < len(NAV_X) else 12.9
        text(s, x + 0.13, 3.70, nxt - x - 0.35, 0.7,
             P(lab, S("semi" if (on and active is not None) else "reg", 15, col, spc=0.3), ls=1.15))
    clean(s)
    return s


# 03 목차 — p-03
index_slide("목차", None, f"[{L2}] 원본 p-03(Index) 미러. 라벨 3~6개를 번호 없이 가로 한 줄로 두고, 각 라벨 앞에 흰 1pt 세로선만 둔다. "
                         "라벨을 상자로 감싸거나 연결선·화살표를 넣지 않는다. 배경 '사진 슬롯'은 제품 사진으로 교체한다.")

# 04 발표자 — p-04
s = D.slide(L2, f"[{L2}] 원본 p-04(Presenters) 미러 — 섹션 표지 겸 발표자 소개. 사진 슬롯(톤 채움 + 실루엣)을 인물 사진으로 바꾸고 "
                "이름·직책·담당 3줄 캡션만 교체한다. 같은 부문 발표자는 아래 꺾쇠 괄호선과 부문명으로 묶는다.")
set_title(s, "2026년 4분기 실적 발표")
glow = box(s, 6.2, 3.1, 7.13, 4.4, fill=NAV2, shape="oval", name="배경 광원")
set_fill(glow, grad=[(0, NAV2, 0.55), (1, NAVYF, 0)], kind="circle")
to_back(glow)
text(s, 0.33, 2.02, 3.0, 0.3, P("발표자", S("semi", 13, WHITE)), anchor="m")
text(s, 11.35, 2.02, 1.6, 0.3, P("진행", S("semi", 13, WHITE), a="r"), anchor="m")
for x1_, x2_ in ((0.3, 11.0), (11.35, 13.03)):
    l_ = line(s, x1_, 2.38, x2_, 2.38, WHITE, 0.75)
    line_alpha(l_, 0.7)
PEOPLE = [("정민혁", "부사장", "최고재무책임자"), ("한지원", "부사장", "메모리"), ("서동욱", "부사장", "로직"),
          ("문채은", "부사장", "파운드리"), ("윤가람", "부사장", "한결디스플레이"), ("김태윤", "부사장", "모바일·네트워크"),
          ("이수빈", "부사장", "영상·가전"), ("박은서", "상무", "IR팀장")]
PCX = [0.95, 2.57, 4.15, 5.77, 7.27, 8.81, 10.32, 12.32]
for (nm, tt, role), cx in zip(PEOPLE, PCX):
    x0, y0, pw, ph = cx - 0.58, 2.62, 1.16, 1.58
    slot = box(s, x0, y0, pw, ph, fill=HAIR, name=f"사진 슬롯 — {nm}")
    set_fill(slot, grad=[(0, OFF), (1, GRAY)], angle=90)
    ex, ey, rx, ry = cx, y0 + ph + 0.22, 0.5, 0.62
    pts = [(ex + rx * math.cos(a), ey - ry * math.sin(a)) for a in [math.pi * k / 24 for k in range(25)]]
    pts = clip_poly(pts, (x0, y0, x0 + pw, y0 + ph))
    set_fill(poly(s, pts, fill=SEC), SEC, alpha=0.6)
    set_fill(box(s, cx - 0.21, y0 + 0.5, 0.42, 0.54, fill=THEAD, shape="oval"), THEAD, alpha=0.6)
    text(s, cx - 0.75, 4.3, 1.5, 0.72, [P(nm + ",", S("semi", 10.5, WHITE), a="c", ls=1.1),
                                       P(tt, S("semi", 9.5, WHITE), a="c", ls=1.1),
                                       P(role, S("reg", 8.5, HAIR), a="c", ls=1.1)])
for i0, i1, lab in ((1, 3, "반도체(SC) 부문"), (5, 6, "세트(CX) 부문")):
    xa, xb, yb = PCX[i0] - 0.62, PCX[i1] + 0.62, 5.2
    for a_, b_ in (((xa, yb - 0.12), (xa, yb)), ((xa, yb), (xb, yb)), ((xb, yb), (xb, yb - 0.12))):
        l_ = line(s, a_[0], a_[1], b_[0], b_[1], WHITE, 0.75)
        line_alpha(l_, 0.8)
    text(s, xa, yb + 0.1, xb - xa, 0.28, P(lab, S("semi", 10, WHITE), a="c"), anchor="m")
clean(s)

# 05 하이라이트 — p-05
s = D.slide(L3, f"[{L3}] 원본 p-05(Highlights) 미러 — 덱의 시그니처. 섹션 라벨(파랑+밑줄) → 지표명 → 거대 KPI(숫자·단위 같은 크기·같은 파랑) → "
                "막대+영업이익선 콤보 순서를 지킨다. 차트는 '데이터 편집'으로 값만 바꾸고, 분기를 건너뛰지 않으면 ≈ 표시는 지운다.")
set_title(s, "2026년 4분기 실적 하이라이트")
set_sub(s, "연결 재무제표 기준")
for (xa, xb, lab, kp, kx) in ((1.13, 5.38, "분기 실적", [("매출", f"{SALES_Q[2]}조"), ("영업이익", f"{OP_Q[2]}조")], [2.07, 4.37]),
                              (8.28, 12.58, "연간 실적", [("매출", f"{SALES_Y[2]}조"), ("영업이익", f"{OP_Y[2]}조")], [9.32, 11.67])):
    text(s, xa, 1.86, xb - xa, 0.4, P(lab, S("med", 20, BLUE), a="c"), anchor="m")
    line(s, xa, 2.31, xb, 2.31, BLUE, 1.0)
    for (nm, v), cx in zip(kp, kx):
        text(s, cx - 1.1, 2.42, 2.2, 0.28, P(nm, S("reg", 14, BLUE), a="c"), anchor="m")
        text(s, cx - 1.1, 2.68, 2.2, 0.62, P(v, S("med", 40, BLUE, spc=-0.5), a="c"), anchor="m")
VQ = 78.0
cc, bw, vy, _ = bars(s, 0.765, 3.9, 4.6, 2.98, Q3, [("매출", SALES_Q)], VQ, 156, [[GPAST, GPAST, BLUE]],
                     [(XL_LABEL_POSITION.OUTSIDE_END, INK, 12)], cat_size=11)
op_line(s, 0.765, 3.9, 4.6, 2.98, Q3, OP_Q, VQ, sz=11)
axis_break(s, (cc(0) + cc(1)) / 2, 6.88)
VY = 280.9
bars(s, 8.18, 3.7, 4.62, 3.18, Y3, [("매출", SALES_Y)], VY, 156, [[GPAST, GPAST, BLUE]],
     [(XL_LABEL_POSITION.OUTSIDE_END, INK, 12)], cat_size=11)
op_line(s, 8.18, 3.7, 4.62, 3.18, Y3, OP_Y, VY, sz=11)
legend(s, 5.85, 6.05)
clean(s)

# 06 핵심 메시지 — p-05 KPI 부분
s = D.slide(L3, f"[{L3}] 원본 p-05의 KPI 쌍만 키운 임팩트 원형. KPI는 상자·외곽선 없이 맨 숫자로 두고, 증감은 ↑·↓ 모두 파랑으로 쓴다. "
                "녹색·빨강 증감 표기와 KPI 카드화는 금지. 숫자는 표·차트 슬라이드와 같은 값을 쓴다.")
set_title(s, "2026년 4분기 핵심 성과")
set_sub(s, "연결 재무제표 기준 · 단위: 조원")
jo = lambda g_: g_[:-1] + "조" + g_[-1]
KM = [(0.9, 6.25, "분기 실적", [("매출", SALES_Q[2], [("전년 동기 대비", YOY_Q), ("전분기 대비", QOQ_Q)]),
                                ("영업이익", OP_Q[2], [("전년 동기 대비", jo(growth(OP_Q[2], OP_Q[0], False))),
                                                    ("전분기 대비", jo(growth(OP_Q[2], OP_Q[1], False)))])], [2.25, 4.9]),
      (7.08, 12.43, "연간 실적", [("매출", SALES_Y[2], [("전년 대비", YOY_Y), ("2024년 대비", growth(SALES_Y[2], SALES_Y[0]))]),
                                ("영업이익", OP_Y[2], [("전년 대비", jo(growth(OP_Y[2], OP_Y[1], False))),
                                                    ("영업이익률", f"{OP_Y[2] / SALES_Y[2] * 100:.1f}%")])], [8.5, 11.2])]
for xa, xb, lab, kp, kx in KM:
    text(s, xa, 2.5, xb - xa, 0.42, P(lab, S("med", 22, BLUE), a="c"), anchor="m")
    line(s, xa, 3.0, xb, 3.0, BLUE, 1.0)
    for (nm, v, sub), cx in zip(kp, kx):
        text(s, cx - 1.3, 3.25, 2.6, 0.32, P(nm, S("reg", 16, BLUE), a="c"), anchor="m")
        text(s, cx - 1.5, 3.6, 3.0, 0.95, P(f"{v}조", S("med", 56, BLUE, spc=-1.2), a="c"), anchor="m")
        for k, (a_, b_) in enumerate(sub):
            text(s, cx - 1.3, 4.8 + k * 0.32, 2.6, 0.3, P([(a_ + "  ", S("reg", 11, INK)), (b_, S("semi", 11, BLUE))], a="c"),
                 anchor="m")
line(s, 0.49, 6.75, 12.84, 6.75, HAIR, 0.75)
text(s, 0.49, 6.82, 12.3, 0.24, P("※ 영업이익 증감은 금액(조원) 기준. 연간 영업이익률 = 영업이익 ÷ 매출", S("reg", 8, THEAD)))
clean(s)

# 07 분기 추이 히어로 차트 — p-06 우상단 차트 확장
s = D.slide(L3, f"[{L3}] 원본 p-06 우상단 '매출·영업이익 성장' 차트를 전폭으로 키운 원형(막대 3~5개 허용 범위). 과거 분기 회색 그라데이션, "
                "현재 분기만 파랑. 막대·선은 네이티브 차트이므로 데이터 편집 후 YoY 화살표와 라벨 상자 위치를 막대 머리에 맞춰 옮긴다.")
set_title(s, "분기별 매출·영업이익 추이")
set_sub(s, "연결 재무제표 기준")
text(s, 0.6, 1.92, 6.0, 0.36, P([("매출·영업이익 성장 ", S("semi", 16, BLUE)), ("(조원)", S("semi", 10, BLUE))]), anchor="m")
legend(s, 10.55, 1.9, gap=0.3, size=10)
V5 = 87.8
cc, bw, vy, _ = bars(s, 1.0, 2.75, 11.4, 4.0, Q5, [("매출", SALES_5)], V5, 128, [[GPAST] * 4 + [BLUE]],
                     [(XL_LABEL_POSITION.OUTSIDE_END, INK, 14)], cat_size=12)
op_line(s, 1.0, 2.75, 11.4, 4.0, Q5, OP_5, V5, sz=12)
yoy_arrow(s, (cc(0), vy(SALES_5[0]) - 0.55), (cc(4), vy(SALES_5[4]) - 0.55), f"{YOY_Q[:-1]} YoY")
text(s, 0.6, 7.12, 12.2, 0.24, P(f"※ 2026년 4개 분기 합계 = 연간 실적(매출 {SALES_Y[2]}조, 영업이익 {OP_Y[2]}조). YoY는 4Q25 대비 4Q26 매출 증가율",
                                 S("reg", 8, THEAD)))
clean(s)

# 08 실적 및 재무 데이터 — p-06
s = D.slide(L3, f"[{L3}] 원본 p-06 미러. 좌측 손익 표(핵심 행 #BBD2E8 채움, 매출액 대비 비율은 파랑, 현재 분기·연도 열은 파랑 상자), "
                "우측 상단 콤보 차트 + YoY 화살표, 우측 하단 수익성 지표 표. 표 값은 셀 텍스트만 바꾸고 상자·선은 유지한다.")
set_title(s, "2026년 4분기 실적 및 재무 데이터")
set_sub(s, "연결 재무제표 기준")


def pct(v, base):
    return f"{v / base * 100:.1f}%"


def row5(vals, pc=True, d=1, comma=False, dash=False):
    out = []
    for i in range(5):
        out.append(num(vals[i], d, comma))
        if i in (1, 2, 3, 4):
            out.append("-" if dash else (pct(vals[i], SAL[i]) if pc else ""))
    return out


# 열: 라벨 | 4Q25 | 3Q26 | % | 4Q26 | % | 2025 | % | 2026 | %
ISR = [("매출액", SAL, ROWF, True, 0, False), ("매출원가", COGS, None, False, 0, False),
       ("매출총이익", GP, ROWF, True, 0, False), ("판매비와관리비", SGA, None, False, 0, False),
       ("연구개발비", RND, None, False, 1, False), ("영업이익", OPR, ROWF, True, 0, False),
       ("기타영업외손익", OTH, None, False, 0, True), ("지분법손익", EQM, None, False, 0, True),
       ("금융손익", FIN, None, False, 0, True), ("법인세차감전이익", PBT, ROWF, True, 0, False),
       ("법인세비용", TAX, None, False, 0, True), ("순이익", NP, ROWF, True, 0, False),
       ("지배주주 순이익", NPC, None, False, 0, False)]
rows = [dict(label=l, cells=row5(v, dash=dsh), fill=f, bold=b, level=lv, guide=False) for l, v, f, b, lv, dsh in ISR]
rows.append(dict(label="주당순이익(원)", cells=[x for i in range(5) for x in ([f"{EPS[i]:,.0f}"] + ([""] if i else []))],
                 fill=ROWF, bold=True))
ir_table(s, 0.3, 1.92, [1.62] + [0.6] * 9, [0.42] + [0.344] * 14,
         ["단위: 조원", "4Q25", "3Q26", "매출액\n대비", "4Q26", "매출액\n대비", "2025", "매출액\n대비", "2026", "매출액\n대비"],
         rows, ["l", "num", "num", "pct", "num", "pct", "num", "pct", "num", "pct"], boxes=[(4, 5), (8, 9)],
         size=9, hsize=9, indent_guides=False)
text(s, 7.75, 1.86, 3.6, 0.34, P([("매출·영업이익 성장 ", S("semi", 14, BLUE)), ("(조원)", S("semi", 9, BLUE))]), anchor="m")
legend(s, 11.25, 1.86, gap=0.24, size=9)
V8 = 86.1
cc, bw, vy, _ = bars(s, 7.95, 2.72, 4.2, 1.5, Q3, [("매출", SALES_Q)], V8, 126, [[BLUE, BLUE, BLUE]],
                     [(XL_LABEL_POSITION.INSIDE_END, WHITE, 10)], cat_size=9.5)
op_line(s, 7.95, 2.72, 4.2, 1.5, Q3, OP_Q, V8, sz=9.5)
axis_break(s, (cc(0) + cc(1)) / 2, 4.22)
yoy_arrow(s, (cc(0), vy(SALES_Q[0]) - 0.22), (cc(2), vy(SALES_Q[2]) - 0.22), f"{YOY_Q[:-1]} YoY")
text(s, 7.75, 4.62, 4.0, 0.34, P("주요 수익성 지표", S("semi", 14, BLUE)), anchor="m")
mr = [dict(label="ROE", cells=[f"{v:.0f}%" for v in ROE], fill=ROWF),
      dict(label=("수익성", "(순이익/매출)"), cells=[f"{v:.2f}" for v in PROF]),
      dict(label=("자산회전율", "(매출/자산)"), cells=[f"{v:.2f}" for v in TURN]),
      dict(label=("레버리지", "(자산/자본)"), cells=[f"{v:.2f}" for v in LEV]),
      dict(label="EBITDA 마진", cells=[f"{v:.0f}%" for v in EBM], fill=ROWF)]
ir_table(s, 7.8, 4.98, [1.45] + [0.7] * 5, [0.3] + [0.38] * 5, ["", "4Q25", "3Q26", "4Q26", "2025", "2026"], mr,
         ["l"] + ["num"] * 5, boxes=[(3, 3), (5, 5)], size=9, hsize=9, indent_guides=False)
text(s, 7.8, 7.22, 5.0, 0.2, P("※ 분기 지표는 연환산, 자산·자본은 기말 잔액 기준", S("reg", 7.5, THEAD)))
clean(s)


def divider(title, active, notes):
    return index_slide(title, active, notes)


# 09 섹션 간지 — p-03 확장
divider("사업부문별 실적", 2, f"[{L2}] 원본 p-03(Index) 문법을 섹션 간지로 확장한 원형. 현재 섹션 라벨만 흰색 SemiBold, 나머지는 #5C6B90으로 낮춘다. "
                           "새 색·번호·띠를 더하지 않는다. 섹션이 바뀌면 active 라벨만 바꿔 복제한다.")

# 10 사업부문별 실적 — p-07
s = D.slide(L3, f"[{L3}] 원본 p-07 미러. 좌 매출 · 우 영업이익 표 2개를 50:50으로 두고, 계층은 들여쓰기 + 점선 안내선으로 표시한다. "
                "증감은 매출 %, 영업이익 금액(조원)이며 ↑·↓ 모두 파랑. 행을 추가할 때 같은 들여쓰기 단계의 서식을 복사한다.")
set_title(s, "사업부문별 실적")
for x0, lab in ((0.3, "매출"), (6.85, "영업이익")):
    text(s, x0, 1.95, 3.0, 0.36, P(lab, S("semi", 18, BLUE)), anchor="m")
HDR = ["단위: 조원", "4Q25", "3Q26", "4Q26", "QoQ", "YoY", "2025", "2026", "YoY"]
KND = ["l", "num", "num", "num", "chg", "chg", "num", "num", "chg"]


def seg_rows(src, pctg):
    out = []
    for lab, lv, f, v in src:
        cells = [num(v[0]), num(v[1]), num(v[2]), growth(v[2], v[1], pctg), growth(v[2], v[0], pctg),
                 num(v[3]), num(v[4]), growth(v[4], v[3], pctg)]
        out.append(dict(label=lab, cells=cells, fill=f, bold=lv <= 1, level=lv))
    return out


CW = [1.45] + [0.585] * 8
ir_table(s, 0.3, 2.42, CW, [0.4] + [0.41] * 10, HDR, seg_rows(SEG_S, True), KND, boxes=[(3, 3), (7, 7)], size=10, hsize=9.5)
ir_table(s, 6.85, 2.42, CW, [0.4] + [0.41 * 10 / 7] * 7, HDR, seg_rows(SEG_O, False), KND, boxes=[(3, 3), (7, 7)], size=10, hsize=9.5)
text(s, 0.3, 6.96, 12.6, 0.42, [P("※ 부문 실적은 내부거래 제거 전 기준이며, 부문 합계와 전사 합계의 차이는 내부거래 제거분. 영업이익 증감은 금액(조원) 기준", S("reg", 7.5, THEAD)),
                                 P("※ CX: 세트 부문(MN 모바일·네트워크, VA 영상·가전) · SC: 반도체 부문 · HD: 한결디스플레이 · 오토: 한결오토모티브", S("reg", 7.5, THEAD))])
clean(s)

# 11 SC 부문 — p-08 (누적 막대 + 영업이익선)
s = D.slide(L3, f"[{L3}] 원본 p-08(Memory) 미러 — 좌 28% 패널 차트 + 우 타임프레임 해설. 현재 실적 라벨은 파랑 채움, 전망 라벨은 옅은 틴트 + 파랑 외곽선이고 "
                "오른쪽으로 #0D2062 헤어라인이 이어진다. 해설은 굵은 요지 1줄 + • 근거 1~2줄로 쓴다.")
set_title(s, "반도체(SC) 부문")
panel(s)
panel_label(s, 2.2, "SC 부문 실적")
VS = 36.6
X_, W_ = 0.45, 2.7
cc, bw, vy, _ = bars(s, X_, 3.4, W_, 2.9, Q3, [("메모리", MEM), ("기타 SC", LF)], VS, 61,
                     [[GPAST, GPAST, GCUR], [PALE, PALE, PALE]],
                     [(XL_LABEL_POSITION.INSIDE_END, WHITE, 10), None], stacked=True, cat_size=10, sep=True)
op_line(s, X_, 3.4, W_, 2.9, Q3, SEGOD["SC 부문"][:3], VS, sz=9.5)
for i in range(3):
    text(s, cc(i) - 0.4, vy(SC_S[i]) - 0.28, 0.8, 0.25, P(f"{SC_S[i]:.1f}", S("bold", 11, INK), a="c"), anchor="m")
axis_break(s, (cc(0) + cc(1)) / 2, 6.3)
side_label(s, cc(2) + bw / 2 + 0.06, vy(SC_S[2]) + 0.12, "매출\n(SC)")
side_label(s, cc(2) + bw / 2 + 0.06, vy(MEM[2]) + 0.2, "매출\n(메모리)")
side_label(s, cc(2) + bw / 2 + 0.06, vy(SEGOD["SC 부문"][2]) - 0.02, "영업이익\n(SC)")
timeframes(s, [
    ("2026년 4분기 실적", "fill", [("h", f"메모리 매출 {MEM[2]}조, 분기 기준 처음으로 20조 돌파"),
                              ("b", f"서버용 고대역폭 메모리 출하 비중이 늘며 전분기 대비 {growth(MEM[2], MEM[1])[:-1]} 성장"),
                              ("b", "장기 공급 계약 물량의 단가 재협상 효과가 4분기부터 반영"),
                              ("h", f"부문 영업이익 {SEGOD['SC 부문'][2]}조, 전분기 대비 {growth(SEGOD['SC 부문'][2], SEGOD['SC 부문'][1], False)[:-1]}조 증가"),
                              ("b", "낸드는 감산 기조를 유지하며 재고 일수를 8주 수준으로 정상화")]),
    ("2027년 1분기 전망", "line", [("h", "모바일 비수기 영향을 서버향 출하로 상쇄"),
                              ("b", "서버 고객 3곳과 2027년 상반기 공급 물량 협의 완료"),
                              ("h", "원가 절감 과제 지속"),
                              ("b", "신규 공정 전환 라인의 수율 목표 조기 달성에 집중")]),
    ("2027년 연간 전망", "line", [("h", "고객 공동 설계 제품으로 매출 구성 고도화"),
                             ("b", "고객 요구 사양을 반영한 맞춤형 메모리 매출 비중 30% 목표"),
                             ("b", "CXL·PIM 등 차세대 인터페이스 제품의 고객 검증 완료 목표"),
                             ("h", "낸드는 수익성 중심 운영 유지"),
                             ("b", "데이터센터용 대용량 제품 위주로 생산 믹스 조정")])])
clean(s)

# 12 로직·파운드리 — p-09 (구성비 누적, 영업이익선 없음)
s = D.slide(L3, f"[{L3}] 원본 p-09(S.LSI/Foundry) 미러 — 상위 부문 막대(옅은 틴트) 안에서 해당 사업 몫만 회색·파랑으로 칠한 구성비 차트, 영업이익선 없음. "
                "해설은 하위 사업명(굵게) → • 근거 순으로 쓴다.")
set_title(s, "로직·파운드리(LF)")
panel(s)
panel_label(s, 2.2, "SC 부문 실적")
cc, bw, vy, _ = bars(s, X_, 3.4, W_, 2.9, Q3, [("로직·파운드리", LF), ("메모리", MEM)], VS, 61,
                     [[GPAST, GPAST, GCUR], [PALE, PALE, PALE]],
                     [(XL_LABEL_POSITION.INSIDE_END, WHITE, 9.5), None], stacked=True, cat_size=10, sep=True)
for i in range(3):
    text(s, cc(i) - 0.4, vy(SC_S[i]) - 0.28, 0.8, 0.25, P(f"{SC_S[i]:.1f}", S("bold", 11, INK), a="c"), anchor="m")
axis_break(s, (cc(0) + cc(1)) / 2, 6.3)
side_label(s, cc(2) + bw / 2 + 0.06, vy(SC_S[2]) + 0.12, "매출\n(SC)")
side_label(s, cc(2) + bw / 2 + 0.06, vy(LF[2]) + 0.1, "매출\n(LF)")
timeframes(s, [
    ("2026년 4분기 실적", "fill", [("c", "로직"), ("b", "고객 재고 조정 영향으로 모바일 SoC 출하가 전분기보다 줄어듦"),
                              ("b", "차량용 센서 신규 공급이 시작되며 매출 감소 폭을 일부 만회"),
                              ("c", "파운드리"), ("b", "첨단 패키징 수주 2건 확보, 매출 인식은 2027년부터"),
                              ("b", "신규 라인 감가상각 개시로 영업손실 폭은 전분기와 비슷한 수준")]),
    ("2027년 1분기 전망", "line", [("c", "로직"), ("b", "신규 플래그십 모델 탑재로 SoC 출하 반등 예상"),
                              ("c", "파운드리"), ("b", "가동률은 70%대 초반으로 전분기와 비슷할 전망"),
                              ("b", "AI 가속기 고객 1곳과 시제품 생산 계약 체결")]),
    ("2027년 연간 전망", "line", [("c", "로직"), ("b", "센서·전력반도체 등 비모바일 매출 비중을 40%까지 확대"),
                             ("c", "파운드리"), ("b", "연간 가동률 80% 회복과 분기 흑자 전환이 목표"),
                             ("b", "메모리 부문과 공동 영업으로 패키징 일괄 수주 확대")])])
clean(s)

# 13 디스플레이 — p-10 (단일 막대 + 영업이익선)
s = D.slide(L3, f"[{L3}] 원본 p-10(SDC) 미러 — 단일 계열 막대(과거 회색 그라데이션, 현재 파랑) + 흰 점 영업이익선. 해설은 제품군(중소형·대형)별로 나눈다. "
                "막대 값은 막대 위, 영업이익 값은 점 위 흰 글씨.")
set_title(s, "한결디스플레이(HD)")
panel(s)
panel_label(s, 2.2, "HD 실적")
HD_S, HD_O = SEGD["HD"][:3], SEGOD["HD"][:3]
VH = 9.15
cc, bw, vy, _ = bars(s, X_, 3.4, W_, 2.9, Q3, [("매출", HD_S)], VH, 61, [[GPAST, GPAST, GCUR]],
                     [(XL_LABEL_POSITION.OUTSIDE_END, INK, 11)], cat_size=10)
op_line(s, X_, 3.4, W_, 2.9, Q3, HD_O, VH, sz=9.5)
axis_break(s, (cc(0) + cc(1)) / 2, 6.3)
side_label(s, cc(2) + bw / 2 + 0.06, vy(HD_S[2]) + 0.15, "매출")
side_label(s, cc(2) + bw / 2 + 0.06, vy(HD_O[2]) - 0.02, "영업이익")
timeframes(s, [
    ("2026년 4분기 실적", "fill", [("c", "중소형"), ("b", f"플래그십 패널 출하가 계획을 웃돌며 매출 {HD_S[2]}조 달성"),
                              ("b", "노트북용 OLED 신규 고객 2곳 추가"),
                              ("c", "대형"), ("b", "모니터 패널 판매가 늘며 적자 폭 축소")]),
    ("2027년 1분기 전망", "line", [("c", "중소형"), ("b", "신모델 출시 전 재고 소진 구간으로 출하 감소 예상"),
                              ("b", "폴더블 패널 공급 준비, 2분기 출하 시작"),
                              ("c", "대형"), ("b", "게이밍 모니터용 고주사율 패널 2종 추가")]),
    ("2027년 연간 전망", "line", [("c", "중소형"), ("b", "저전력 패널 비중을 높여 단가 하락 압력에 대응"),
                             ("c", "대형"), ("b", "TV: 초대형 제품 비중을 높여 면적 기준 출하 확대"),
                             ("b", "모니터: 사무용 시장으로 고객층 확장")])])
clean(s)

# 14 VA · 오토 — p-12 (차트 2개 위아래)
s = D.slide(L3, f"[{L3}] 원본 p-12(VD/DA/Harman) 미러 — 좌측 패널에 차트 2개를 위아래로 쌓고 같은 2색 팔레트를 쓴다. 각 차트 위에 파랑 섹션 라벨과 단위를 둔다. "
                "해설은 사업별 소제목(영상·가전·오토)으로 나눈다.")
set_title(s, "영상·가전(VA) · 오토")
panel(s)
panel_label(s, 2.0, "VA 실적")
VV = 16.5
cc, bw, vy, _ = bars(s, X_, 2.85, W_, 1.65, Q3, [("영상", VID), ("가전·기타", VA_REST)], VV, 61,
                     [[GPAST, GPAST, GCUR], [PALE, PALE, PALE]],
                     [(XL_LABEL_POSITION.INSIDE_END, WHITE, 9), None], stacked=True, cat_size=9.5, sep=True)
op_line(s, X_, 2.85, W_, 1.65, Q3, SEGOD["VA"][:3], VV, sz=8.5)
for i in range(3):
    text(s, cc(i) - 0.4, vy(VA_S[i]) - 0.26, 0.8, 0.23, P(f"{VA_S[i]:.1f}", S("bold", 10, INK), a="c"), anchor="m")
axis_break(s, (cc(0) + cc(1)) / 2, 4.5)
side_label(s, cc(2) + bw / 2 + 0.06, vy(VA_S[2]) + 0.1, "매출\n(VA)")
side_label(s, cc(2) + bw / 2 + 0.06, vy(VID[2]) + 0.16, "매출\n(영상)")
panel_label(s, 4.9, "오토 실적")
AU_S, AU_O = SEGD["오토"][:3], SEGOD["오토"][:3]
VA2 = 3.9
cc, bw, vy, _ = bars(s, X_, 5.75, W_, 1.0, Q3, [("매출", AU_S)], VA2, 61, [[GPAST, GPAST, GCUR]],
                     [(XL_LABEL_POSITION.OUTSIDE_END, INK, 10)], cat_size=9.5)
op_line(s, X_, 5.75, W_, 1.0, Q3, AU_O, VA2, sz=8.5)
axis_break(s, (cc(0) + cc(1)) / 2, 6.75)
side_label(s, cc(2) + bw / 2 + 0.06, vy(AU_S[2]) + 0.12, "매출")
timeframes(s, [
    ("2026년 4분기 실적", "fill", [("c", "영상"), ("b", f"초대형 TV 판매 비중이 늘며 영상 매출 {VID[2]}조 기록, 패널 원가 부담은 지속"),
                              ("c", "가전"), ("b", "유럽 유통 재고 조정으로 판매량 감소"),
                              ("c", "오토"), ("b", "완성차 고객 2곳의 신차 출시로 인포테인먼트 매출 증가")]),
    ("2027년 1분기 전망", "line", [("c", "영상"), ("b", "연간 신제품 출시 전 재고 운영 효율화"),
                              ("c", "가전"), ("b", "북미 빌트인 가전 신규 유통 채널 입점"),
                              ("c", "오토"), ("b", "전기차 플랫폼용 제어 모듈 양산 공급 시작")]),
    ("2027년 연간 전망", "line", [("c", "영상"), ("b", "구독형 콘텐츠 서비스를 하드웨어 밖 수익원으로 육성"),
                             ("c", "가전"), ("b", "기업 고객 대상 설치·유지보수 계약 확대"),
                             ("c", "오토"), ("b", "수주 잔고를 연 매출의 2.5배 수준으로 유지")])])
clean(s)

# 15 부록 간지
divider("부록", 3, f"[{L2}] 섹션 간지(부록). 원본 Index 문법 그대로 현재 섹션만 흰색으로 둔다. 부록 앞에 두거나, 필요 없으면 삭제한다.")

# 16 부록 1 재무상태표 — p-13
s = D.slide(L3, f"[{L3}] 원본 p-13 미러 — 좌 60% 메인 비교 표 + 우 보조 지표 표, 최신 열 하나만 파랑 상자. 그룹 행(자산·부채·자본·총계)은 #BBD2E8 채움, "
                "총계 라벨은 오른쪽 정렬. 행을 바꿔도 합계 행은 SUM으로 다시 맞춘다.")
set_title(s, "부록 1: 재무상태표(요약)")
fr = [dict(label="자산", cells=[num(v, 1, True) for v in TA], fill=ROWF, bold=True, guide=False)]
fr += [dict(label=l, cells=[num(x, 1, True) for x in v], level=1) for l, v in BS_A]
fr += [dict(label="자산총계", cells=[num(v, 1, True) for v in TA], fill=ROWF, bold=True, align="r")]
fr += [dict(label="부채", cells=[num(v, 1, True) for v in TL], fill=ROWF, bold=True, guide=False)]
fr += [dict(label=l, cells=[num(x, 1, True) for x in v], level=1) for l, v in BS_L]
fr += [dict(label="자본", cells=[num(v, 1, True) for v in EQ], fill=ROWF, bold=True, guide=False),
       dict(label="자본금", cells=["1,240.0"] * 3, level=1),
       dict(label="부채와 자본총계", cells=[num(round(a + b, 1), 1, True) for a, b in zip(TL, EQ)], fill=ROWF, bold=True, align="r")]
ir_table(s, 0.5, 1.95, [3.05, 1.15, 1.15, 1.15], [0.3] + [0.255] * 19, ["단위: 십억원", "25.12.31", "26.09.30", "26.12.31"], fr,
         ["l", "num", "num", "num"], boxes=[(3, 3)], size=9, hsize=9.5, indent_guides=False)
mr = [dict(label="유동비율※", cells=["238%", "251%", "246%"]),
      dict(label="부채비율", cells=[f"{a / b * 100:.0f}%" for a, b in zip(TL, EQ)]),
      dict(label="차입금비율", cells=[f"{a / b * 100:.0f}%" for a, b in zip(DEBT, EQ)]),
      dict(label="순차입금비율", cells=[num((d - c) / e * 100, 0) + ("%" if d > c else "") for c, d, e in zip(CASH, DEBT, EQ)])]
for r_ in mr[3:]:
    r_["cells"] = [c.replace(")", "%)") for c in r_["cells"]]
ir_table(s, 7.45, 1.95, [2.15, 1.1, 1.1, 1.1], [0.32] + [0.36] * 4, ["", "25.12.31", "26.09.30", "26.12.31"], mr,
         ["l", "num", "num", "num"], boxes=[(3, 3)], size=10, hsize=10, indent_guides=False)
text(s, 7.45, 3.8, 5.4, 0.36, [P("※ 유동비율 = 유동자산 ÷ 유동부채. 부채비율·차입금비율·순차입금비율은 자본총계 대비", S("reg", 7.5, THEAD)),
                               P("※ 현금성자산 = 현금및현금성자산 + 단기금융상품 + 단기상각후원가금융자산 등", S("reg", 7.5, THEAD))])
clean(s)

# 17 부록 2 현금흐름표 — p-14
s = D.slide(L3, f"[{L3}] 원본 p-14 미러 — 좌 현금흐름 표 + 우 '순현금 현황' 미니 표(파랑 제목). 활동별 합계 행은 채움, 세부 항목은 들여쓰기. "
                "기초·기말 현금은 재무상태표의 현금성자산과 같은 값이어야 한다.")
set_title(s, "부록 2: 현금흐름표(요약)")
cr = []
for lab, v, kind in CF:
    if kind == "fill":
        cr.append(dict(label=lab, cells=[num(x, 2) for x in v], fill=ROWF, bold=True, guide=False))
    else:
        cr.append(dict(label=lab, cells=[num(x, 2) for x in v], level=1))
INC = [round(CASH[0] / 1000 - 79.62, 2), round((CASH[2] - CASH[1]) / 1000, 2), round((CASH[2] - CASH[0]) / 1000, 2)]
cr.append(dict(label="현금 증감", cells=[num(x, 2) for x in INC], bold=True))
cr.append(dict(label="기말 현금※", cells=[num(x, 2) for x in (CASH[0] / 1000, CASH[2] / 1000, CASH[2] / 1000)], fill=ROWF,
               bold=True, align="r"))
ir_table(s, 0.5, 1.95, [3.0, 1.0, 1.0, 1.0], [0.36] + [0.36] * 12, ["단위: 조원", "2025", "4Q26", "2026"], cr,
         ["l", "num", "num", "num"], boxes=[(3, 3)], size=10, hsize=10, indent_guides=False)
text(s, 0.5, 6.66, 6.0, 0.22, P("※ 현금 = 현금및현금성자산 + 단기금융상품 + 단기상각후원가금융자산 등", S("reg", 7.5, THEAD)))
text(s, 7.2, 1.95, 5.7, 0.36, P([("순현금 현황 ", S("semi", 16, BLUE)), ("(순현금 = 현금※ − 차입금)", S("semi", 10, BLUE))]), anchor="m")
ir_table(s, 7.2, 2.42, [2.1, 1.2, 1.2, 1.2], [0.32, 0.42], ["단위: 조원", "25.12.31", "26.09.30", "26.12.31"],
         [dict(label="순현금", cells=[num(v, 2) for v in NETCASH], fill=ROWF, bold=True)],
         ["l", "num", "num", "num"], boxes=[(3, 3)], size=10.5, hsize=10, indent_guides=False)
text(s, 7.2, 3.2, 5.7, 0.22, P("※ 현금은 좌측 표의 기말 현금과 같은 기준", S("reg", 7.5, THEAD)))
clean(s)

# 18 마무리 — p-15
s = D.slide(L4, f"[{L4}] 원본 p-15 미러. 가운데 한 줄 인사말(66pt, 여러 줄 금지)과 하단 헤어라인·우하단 워드마크만 둔다. 바닥 밴드·연락처·로고 추가 금지. "
                "'사진 슬롯' 그룹은 표지와 다른 각도의 사옥 사진으로 교체한다.")
fill_tf(s.shapes.title.text_frame, P("감사합니다", S("bold", 66, WHITE, spc=-1.5), a="c"))
g = facade(s, "사진 슬롯 — 사옥 외관(다른 각도, 사진으로 교체)", [
    dict(q=[(-0.6, 2.3), (2.7, 1.25), (2.7, 8.4), (-0.6, 8.0)], nf=22, nc=6, ef=1.0, ec=1.0,
         grad=[(0, SEC, 0.30), (1, NAV2, 0.25)], af=0.12, ac=0.14),
    dict(q=[(2.7, 1.25), (14.2, 4.0), (14.2, 8.0), (2.7, 8.4)], nf=22, nc=26, ef=1.0, ec=1.35,
         grad=[(0, NAV2, 0.50), (0.55, FOOT, 0.30), (1, SEC, 0.22)], ang=0, af=0.13, ac=0.12,
         glint=(0.25, 0.36, 0.25, 0.36, 0.16))], FULL, edge=((2.7, 1.25), (2.7, 8.4)))
text(g, 10.75, 5.36, 2.1, 0.2, P("PHOTO · 사옥 외관 사진으로 교체", S("reg", 7, THEAD, spc=0.4), a="r"), check=False)
to_back(Grp.done(g))
hl = line(s, 0, 5.6, SW, 5.6, WHITE, 0.75)
line_alpha(hl, 0.55)
kr_mark(s, 12.85, 5.86)
clean(s)

D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "disclaimer", "index", "presenters", "highlights", "kpi-message", "quarterly-trend-hero-chart",
         "results-financial-data", "section-index", "segment-tables", "segment-commentary-stacked",
         "segment-commentary-share", "segment-commentary-single", "segment-commentary-two-charts",
         "section-index-appendix", "appendix-financial-position", "appendix-cash-flow", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 5, 8, 10, 11, 16], open(os.path.join(HERE, "_preview.json"), "w"))
