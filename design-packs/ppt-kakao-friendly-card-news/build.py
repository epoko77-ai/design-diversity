# v5 — 레퍼런스 미러(exact_document) · 보수 IR 분기 실적발표 템플릿
# 원본: 국내 플랫폼 기업 1Q26 실적발표(4:3, 15p) → 16:9 변환(세로 절대값 유지, 가로 존 ×1.333)
import os, sys, math, re, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
import kit
from kit import *
from kit import _check_fit, _el
from pptx.oxml.ns import qn
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_TICK_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Pt

# ── 로컬 헬퍼: 이탤릭(원본 표 YoY/QoQ·비율 행) — kit은 italic을 항상 False로 둔다 → kit 제안
_orig_set_run = kit._set_run
def _set_run_it(r, t, st):
    _orig_set_run(r, t, st)
    if st.get("it"):
        r.font.italic = True
kit._set_run = _set_run_it

# ── 팔레트(원본 tokens.json) + 같은 계열 명도 단계
K, G2, G1, G3, GA, GD = "000000", "7F7F7F", "BFBFBF", "D9D9D9", "A9A9A9", "404040"
BG, WH = "F2F2F2", "FFFFFF"
Y, YP, YL, YT = "FBE100", "FAE232", "FDD000", "FEF9D6"
BL, BD, BLT, R = "99CCFF", "007ABF", "D6EAFF", "FF0000"
SKY = "C1E9F3"
W, H = 13.333, 7.5
Q5 = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26"]

def st(f, s, c=K, **kw):
    return S(f, s, c, **kw)

# ── 숫자표(가상 · 십억원) — 모든 장이 이 표 하나를 참조한다
AD = [182, 196, 203, 231, 217]; CM = [154, 139, 142, 167, 159]
MSG = [a + b for a, b in zip(AD, CM)]                    # 메신저비즈
PORTAL = [52, 50, 49, 47, 45]; PETC = [238, 268, 287, 308, 314]
PLAT = [a + b + c for a, b, c in zip(MSG, PORTAL, PETC)]
WEBTOON = [88, 86, 85, 81, 81]; ENT = [48, 47, 44, 45, 41]
STORY = [a + b for a, b in zip(WEBTOON, ENT)]
MUSIC = [263, 301, 318, 297, 302]; MEDIA = [48, 57, 61, 66, 71]
CONT = [a + b + c for a, b, c in zip(STORY, MUSIC, MEDIA)]
REV = [a + b for a, b in zip(PLAT, CONT)]
OI_HQ = [88, 104, 108, 121, 128]; OI_SUB = [12, 25, 40, 42, 51]; OI_AI = [-32, -32, -36, -35, -38]
OI = [a + b + c for a, b, c in zip(OI_HQ, OI_SUB, OI_AI)]
OPEX = [r - o for r, o in zip(REV, OI)]
CO = {  # 영업비용 항목
    "인건비": [271, 278, 283, 292, 288], "매출연동비": [412, 437, 451, 462, 447],
    "외주/인프라비": [118, 124, 129, 138, 125], "마케팅비": [49, 55, 53, 66, 47],
    "상각비": [103, 104, 106, 108, 117], "기타": [52, 49, 55, 48, 65]}
NI_P = [70, 61, 80, 14, 104]; NI_M = [12, 15, 15, -35, 24]
NI = [a + b for a, b in zip(NI_P, NI_M)]
HC_HQ = [2614, 2598, 2571, 2560, 2603]; HC_SUB = [7925, 7904, 7812, 7640, 6318]
HC = [a + b for a, b in zip(HC_HQ, HC_SUB)]
CX_T = [62, 44, 85, 104, 52]; CX_I = [19, 17, 23, 21, 14]
CX = [a + b for a, b in zip(CX_T, CX_I)]
MAU_Q = ["1Q24", "2Q24", "3Q24", "4Q24", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26"]
MAU_D = [28416, 28537, 28602, 28690, 28815, 28941, 29038, 29104, 29187]
MAU_G = [31205, 31388, 31446, 31512, 31690, 31802, 31955, 32011, 32140]

assert REV == [1073, 1144, 1189, 1242, 1230], REV
assert OI == [68, 97, 112, 128, 141], OI
assert NI == [82, 76, 95, -21, 128], NI
for i in range(5):
    assert sum(v[i] for v in CO.values()) == OPEX[i], (i, OPEX[i])

def pct(a, b):
    return round((a / b - 1) * 100)
def yoy(v): return pct(v[4], v[0])
def qoq(v): return pct(v[4], v[3])
def sg(n): return f"{n:+d}%"
def share(parts, tot):
    out = [round(p / tot * 100) for p in parts]
    assert sum(out) == 100, (parts, out)
    return out
def fm(v): return f"{v:,}"
def rate(n, d): return n / d * 100

# ── 덱·레이아웃
D = Deck({"name": "Hamo IR Mirror",
          "colors": {"dk1": K, "lt1": WH, "dk2": G2, "lt2": BG, "accent1": Y, "accent2": G1,
                     "accent3": BL, "accent4": BD, "accent5": YP, "accent6": R, "hlink": BD, "folHlink": G2},
          "major": "Pretendard", "minor": "Pretendard"})
L_COV, L_BODY, L_DOC, L_SEC, L_END = "01 표지", "02 본문 · 알약 타이틀", "03 문서 · 유의사항", "04 간지 · Appendix", "05 마무리 · 감사"
D.keep_layouts({0: L_COV, 1: L_DOC, 2: L_SEC, 5: L_BODY, 7: L_END})
KEEP = {L_COV: (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE)}
for nm, lo in D.layouts.items():
    keep = KEEP.get(nm, (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE))
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in keep:
            ph._element.getparent().remove(ph._element)

def ph(lo, *types):
    return [p for p in D.layouts[lo].placeholders if p.placeholder_format.type in types][0]

bg(D.prs.slide_master, BG)
for nm in (L_COV, L_BODY, L_DOC, L_SEC):
    bg(D.layouts[nm], BG)
bg(D.layouts[L_END], WH)

style_placeholder(ph(L_COV, PP_PLACEHOLDER.CENTER_TITLE), 0.5, 1.36, 8.5, 0.58, 30, "bold", K, spc=-0.6, anchor="t", prompt="2026년 1분기 실적발표")
style_placeholder(ph(L_COV, PP_PLACEHOLDER.SUBTITLE), 0.5, 1.98, 8.5, 0.28, 11, "reg", K, anchor="t", prompt="2026. 5. 7  |  Hamo Investor Relations")
style_placeholder(ph(L_BODY, PP_PLACEHOLDER.TITLE), 0.12, 0.22, 2.95, 0.59, 19, "bold", K, spc=-0.4, anchor="m", align="c", prompt="알약 타이틀")
style_placeholder(ph(L_DOC, PP_PLACEHOLDER.TITLE), 0.62, 0.5, 6.0, 0.4, 15, "bold", K, anchor="t", prompt="유의사항")
style_placeholder(ph(L_SEC, PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE), 0.5, 1.36, 8.5, 0.58, 30, "bold", K, spc=-0.6, anchor="t", prompt="Appendix")
style_placeholder(ph(L_END, PP_PLACEHOLDER.TITLE), 3.67, 3.32, 6.0, 0.8, 40, "bold", K, spc=-1.0, anchor="m", align="c", prompt="감사합니다")

sc = D.scratch()
# 반쪽 알약: 좌측 x=0에 붙은 직각 + 우측 반원 캡(원본 2.61in/10in → 26%)
PW, PY, PH = 3.48, 0.22, 0.59
rr = PH / 2
pts = [(0, PY), (PW - rr, PY)]
for k in range(1, 24):
    t = math.radians(-90 + 180 * k / 24)
    pts.append((PW - rr + rr * math.cos(t), PY + rr + rr * math.sin(t)))
pts += [(PW - rr, PY + PH), (0, PY + PH)]
D.move_to_layout(poly(sc, pts, fill=YP, name="half-pill"), L_BODY)
D.move_to_layout(text(sc, 9.4, 0.1, 3.72, 0.24, P("1Q26 Earnings Release", st("reg", 11, G2), a="r"), anchor="m", name="release-caption"), L_BODY)
D.move_to_layout(D.field_box(sc.shapes, 6.17, 7.21, 1.0, 0.17, st("reg", 7.5, G2), align="c"), L_BODY)
D.move_to_layout(text(sc, 12.0, 7.14, 1.17, 0.28, P([("Hamo", st("bold", 13, GD)), (".", st("bold", 13, Y))], a="r"), anchor="m", name="wordmark"), L_BODY)
for nm in (L_COV, L_DOC, L_SEC, L_END):
    D.move_to_layout(text(sc, 11.5, 7.2, 1.57, 0.18, P("© Hamo Corp.", st("reg", 7, G2), a="r"), anchor="m", name="copyright"), nm)

# ── 공통 헬퍼
def notes(layout, body):
    return f"[{layout}] {body}"

def pill(s, main, sub=None):
    runs = [(main, st("bold", 19, K, spc=-0.4))]
    if sub:
        runs += [("  |  ", st("reg", 15, K)), (sub, st("bold", 15, K, spc=-0.3))]
    para = P(runs, a="c")
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, 2.95, 0.59, label="pill")

def yq(t, size, color, bold=True):
    """'1Q26 +16% YoY, -10% QoQ' → YoY/QoQ만 한 단계 작게(원본 메트릭 표기)."""
    f = "bold" if bold else "reg"
    out = []
    for part in re.split(r"(?<=\s)(YoY|QoQ)(?!\))", t):
        if part in ("YoY", "QoQ"):
            out.append((part, st(f, max(6.5, round(size * 0.72, 1)), color)))
        elif part:
            out.append((part, st(f, size, color)))
    return out

def rich(t, size, color=K, f="reg"):
    """**굵게** 표기 + YoY/QoQ 축소."""
    out = []
    for seg in re.split(r"(\*\*.+?\*\*)", t):
        if not seg:
            continue
        if seg.startswith("**"):
            out += yq(seg[2:-2], size, color, True)
        else:
            out += yq(seg, size, color, f == "bold") if f in ("reg", "bold") else [(seg, st(f, size, color))]
    return out

def bullets(s, x, y, w, h, items, size=9.5, lsp=None, sa=3.5):
    paras = []
    for it in items:
        if isinstance(it, tuple):          # 들여쓴 연속 줄(불릿 없음)
            paras.append(P(rich(it[1], size), indent=0.16, ls=1.45, sa=sa))
        else:
            paras.append(P(rich(it, size), bullet="▪", ls=1.45, sa=sa, lvl_indent=0.16))
    return text(s, x, y, w, h, paras)

def subhead(s, x, y, title, metric=None, w=5.6, tsize=14, msize=9.5, inline=None, mcolor=G2):
    runs = [(title, st("bold", tsize, K, spc=-0.3))]
    if inline:
        runs += [("   ", st("bold", tsize, K))] + yq(inline, msize, K, True)
    text(s, x, y, w, 0.34, P(runs), anchor="b")
    if metric:
        text(s, x + 0.3, y + 0.38, w - 0.3, 0.24, P(yq(metric, msize, mcolor, False)), anchor="t")

def metric(s, x, y, t, w=5.6, size=12):
    text(s, x, y, w, 0.3, P(yq(t, size, K, True)), anchor="b")

def unit(s, x, y, t="(단위: 십억원)", w=1.8, a="l"):
    text(s, x, y, w, 0.18, P(t, st("reg", 7.5, K), a=a), anchor="m")

def foot(s, x, y, lines, w=6.0):
    text(s, x, y, w, 0.15 * len(lines) + 0.04, [P(l, st("reg", 7, G2), ls=1.2) for l in lines])

def sup(t):
    return (t, st("reg", 7, K, sup=True))

def legend(s, x, y, items, size=8):
    cur = x
    for label, color, kind in items:
        if kind == "box":
            box(s, cur, y + 0.045, 0.17, 0.09, fill=color)
            cur += 0.22
        else:
            line(s, cur, y + 0.09, cur + 0.32, y + 0.09, BD, 1.0, dash="dash")
            box(s, cur + 0.125, y + 0.055, 0.07, 0.07, fill=BD)
            cur += 0.37
        runs = label if isinstance(label, list) else [(label, st("reg", size, K))]
        tw = text_fit_w([P(runs)]) + 0.06
        text(s, cur, y, tw, 0.18, P(runs), anchor="m", check=False)
        cur += tw + 0.18
    return cur

def legend_w(items, size=8):
    cur = 0
    for label, color, kind in items:
        cur += 0.22 if kind == "box" else 0.37
        runs = label if isinstance(label, list) else [(label, st("reg", size, K))]
        cur += text_fit_w([P(runs)]) + 0.06 + 0.18
    return cur - 0.18

def _cat_axis(ch, size=9.5, low=False):
    axis_style(ch.category_axis, K, size, line=G1, lw=0.75)
    ch.category_axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
    if low:
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW

def _dl(ser, size=9, color=K, bold=False, pos=XL_LABEL_POSITION.CENTER, fmt="#,##0"):
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format = fmt
    dl.number_format_is_linked = False
    dl.position = pos
    dl.font.size = Pt(size)
    dl.font.bold = bold
    dl.font.color.rgb = rgb(color)
    dl.font.name = "Pretendard"

def point_labels(ser, per_point, pos=XL_LABEL_POSITION.CENTER):
    """점별 다줄 라벨(원본 '1,022 / (58%)' 표기). 값이 바뀌면 텍스트도 함께 교체."""
    for i, lines in enumerate(per_point):
        dl = ser.points[i].data_label
        tf = dl.text_frame
        for li, (t, s_) in enumerate(lines):
            p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = t
            r.font.size = Pt(s_["s"])
            r.font.bold = s_["f"] in ("bold", "semi")
            r.font.color.rgb = rgb(s_["c"])
            r.font.name = "Pretendard"
        dl.position = pos

def column_chart(s, x, y, w, h, PL, cats, series, vmax, vmin=0, gap=55, overlap=0, stacked=False,
                 cat_size=9.5, low=False):
    """series: [(name, vals, color, label) ...] 아래→위. label: dict(size,bold,color,pos,fmt) | 'custom' | None"""
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals, _, _ in series:
        cd.add_series(nm, vals, number_format="#,##0")
    kind = XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED
    ch = s.shapes.add_chart(kind, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 9, K, plot_layout=PL)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = vmax
    ch.value_axis.minimum_scale = vmin
    _cat_axis(ch, cat_size, low)
    pl = ch.plots[0]
    pl.gap_width = gap
    pl.overlap = 100 if stacked else overlap
    for (nm, vals, color, lab), ser in zip(series, pl.series):
        ser.invert_if_negative = False      # 음수 막대도 같은 회색 채움(원본)
        fill_of(ser.format, color)
        if isinstance(lab, dict):
            _dl(ser, lab.get("size", 9), lab.get("color", K), lab.get("bold", False),
                lab.get("pos", XL_LABEL_POSITION.CENTER), lab.get("fmt", "#,##0"))
    return ch

def line_overlay(s, x, y, w, h, PL, cats, vals, ylo, yhi, vlo, vhi, fmt="0.0%", pos=XL_LABEL_POSITION.ABOVE,
                 name="비율"):
    """막대 차트 위 점선 콤보 라인(원본: 1.5px 점선 #007ABF + 6×6 사각 마커). 같은 plot_layout으로 겹친다.
    (vlo,vhi) 값이 플롯 안 y좌표 (ylo,yhi)in에 오도록 축 범위를 역산."""
    px, py, pw, ph_ = PL
    top, bot = y + py * h, y + (py + ph_) * h
    k = (yhi - ylo) / (vhi - vlo)            # in per unit (ylo for vlo, yhi for vhi; yhi<ylo)
    amax = vhi + (yhi - top) / -k
    amin = amax - (bot - top) / -k
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series(name, vals, number_format=fmt)
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(x), E(y), E(w), E(h), cd).chart
    chart_base(ch, 9, K, plot_layout=PL)
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale = amax
    ch.value_axis.minimum_scale = amin
    axis_style(ch.category_axis, visible=False)
    cr = ch.value_axis._element.find(qn("c:crosses"))
    cr.addnext(_el("c:crossBetween", val="between"))   # 막대 범주 중앙과 정렬
    ser = ch.plots[0].series[0]
    ser.smooth = False
    ln = ser.format.line
    ln.color.rgb = rgb(BD)
    ln.width = Pt(1.25)
    ln.dash_style = MSO_LINE_DASH_STYLE.DASH
    ser.marker.style = XL_MARKER_STYLE.SQUARE
    ser.marker.size = 5
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = rgb(BD)
    ser.marker.format.line.color.rgb = rgb(BD)
    _dl(ser, 9, K, True, pos, fmt)
    chart_fonts(ch)
    return ch

def totals(s, x, y, w, h, PL, n, gap, vmin, vmax, tops, labels, size=10, bold=False, dy=0.02):
    cc, bw, vy, _ = bar_geom(x, y, w, h, PL, n, gap, vmax, vmin)
    for i, (tp, lb) in enumerate(zip(tops, labels)):
        text(s, cc(i) - 0.55, vy(tp) - 0.25 - dy, 1.1, 0.24, P(lb, st("bold" if bold else "reg", size, K), a="c"),
             anchor="b", check=False)

def PLm(x, y, w, h, X0, Y0, X1, Y1):
    """차트 상자 대비 플롯 영역(in 절대좌표) → plot_layout 비율."""
    return ((X0 - x) / w, (Y0 - y) / h, (X1 - X0) / w, (Y1 - Y0) / h)

def ir_table(s, x, y, colw, rowh, header, rows, red_col=None, fs=9, it_from=None, hfs=9.5):
    """원본 어닝 표: 옐로우 헤더 · 회색 합계(#D9D9D9) · 본문 #F2F2F2 · 흰 헤어라인 · YoY/QoQ 이탤릭 · 1Q26 빨강 사각."""
    n = len(rows) + 1
    tb = Table(s, x, y, colw, [rowh] * n)
    nc = len(colw)
    it_from = nc - 2 if it_from is None else it_from
    for c, hd in enumerate(header):
        tb.fill(0, c, Y)
        tb.cell(0, c, P(hd, st("bold", hfs, K), a="l" if c == 0 else "c"))
    for r, (kind, label, vals) in enumerate(rows, start=1):
        fill = G3 if kind == "sub" else BG
        bold = kind in ("sub", "bold")
        col = G2 if kind == "rate" else K
        for c in range(nc):
            tb.fill(r, c, fill)
            tb.border(r, c, "B", WH, 0.75)
        tb.cell(r, 0, P(label, st("bold" if bold else "reg", fs, col, it=(kind == "rate")),
                        indent=0.14 if kind == "item" else 0))
        for c, v in enumerate(vals, start=1):
            special = v in ("흑자전환", "적자전환", "Flat")
            itc = c >= it_from or kind == "rate"
            f = "bold" if (bold and not itc) or special else "reg"
            tb.cell(r, c, P(v, st(f, fs, col if not special else K, it=itc or special), a="r"), mr=0.1)
    for c in range(nc):
        tb.border(n - 1, c, "B", G1, 0.75)
    tb.finalize()
    if red_col is not None:
        cx, cy, cw, _ = tb.cell_xy(0, red_col)
        box(s, cx, cy, cw, rowh * n, line=R, lw=1.5, name="current-quarter-box")
    return tb

kit._SHAPES["bubble"] = MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT

def pill_cloud(s, x, y, w, h):
    box(s, x, y, w, h, fill=WH, shape="round", adj=[0.5], name="cloud-pill")

def bubble(s, x, y, w, h, fill, tail=-0.28, name="speech-bubble"):
    return box(s, x, y, w, h, fill=fill, shape="bubble", adj=[tail, 0.8, 0.5], name=name)

def dots(s, cx, cy, d, color, gap=0.12):
    for i in (-1, 0, 1):
        box(s, cx + i * (d + gap) - d / 2, cy - d / 2, d, d, fill=color, shape="oval")

def scene_sky(s):
    """표지 일러스트 자리: 원본 구성(하늘·구름·언덕)만 — 구름은 흰 알약 반복. 캐릭터·추가 모티프 없음."""
    for x, y, w, h in ((8.35, 3.0, 2.3, 0.42), (10.35, 3.42, 1.55, 0.32), (11.45, 2.86, 1.3, 0.3),
                       (0.7, 3.22, 2.1, 0.42), (1.7, 3.72, 1.3, 0.3), (4.1, 4.05, 2.6, 0.46),
                       (5.85, 4.6, 1.5, 0.32), (8.9, 4.4, 1.9, 0.38)):
        pill_cloud(s, x, y, w, h)

def scene_talk(s):
    """말풍선 도형 2개(대화 플랫폼 은유) — 언덕 위."""
    bubble(s, 3.25, 3.35, 2.6, 1.05, WH, tail=-0.3)
    dots(s, 4.55, 3.87, 0.14, G2)
    bubble(s, 5.35, 4.42, 1.75, 0.76, BL, tail=0.3)
    box(s, 5.62, 4.64, 1.2, 0.09, fill=WH, shape="round", adj=[0.5])
    box(s, 5.62, 4.82, 0.75, 0.09, fill=WH, shape="round", adj=[0.5])

def wordmark(s, x, y, size=36):
    """일반 텍스트 로고타입(Pretendard Bold 검정) + 옐로 점 하나."""
    text(s, x, y, 3.0, 0.72, P([("Hamo", st("bold", size, K, spc=-0.5)), (".", st("bold", size, Y))]), anchor="m", name="cover-wordmark")

# ════════════════════════════════════ 슬라이드 ════════════════════════════════════
# 01 표지 — 미러 p-01
s = D.slide(L_COV, notes(L_COV, "표지 원형. 상단 34% 회색 띠에 옐로우 소문자 워드마크·검정 굵은 제목·날짜 메타 한 줄, 하단 56%는 하늘색(#C1E9F3) 일러스트 패널(흰 구름 알약 + 크림 언덕)이다. 워드마크는 자사 로고로, 패널은 자사 일러스트로 교체하되 패널 위치(y 2.54–6.75in)는 유지한다."))
wordmark(s, 0.46, 0.66)
fill_tf(s.shapes.title.text_frame, P("2026년 1분기 실적발표", st("bold", 30, K, spc=-0.6)))
fill_tf(s.placeholders[1].text_frame, P("2026. 5. 7  |  Hamo Investor Relations", st("reg", 11, K)))
box(s, 0, 2.54, W, 4.21, fill=SKY, name="cover-illustration-panel")
scene_sky(s)
hill = []
for i in range(0, 68):
    xx = i * W / 67
    h1 = 1.05 * max(0, math.cos(min(math.pi / 2, abs(xx - 4.7) / 4.8 * math.pi / 2))) ** 1.2
    h2 = 0.55 * max(0, math.cos(min(math.pi / 2, abs(xx - 11.6) / 3.2 * math.pi / 2))) ** 1.2
    hill.append((xx, 6.75 - max(h1, h2, 0.12)))
poly(s, hill + [(W, 6.75), (0, 6.75)], fill=YT, name="cover-hill")

# 02 유의사항 — 원본 p-02
s = D.slide(L_DOC, notes(L_DOC, "유의사항(디스클레이머) 원형. 알약·쪽 번호 없이 굵은 제목과 문단만 둔다. 법무 검토 문안으로 교체하고, 문단 간격(10pt)과 행간(1.6)은 유지한다."))
fill_tf(s.shapes.title.text_frame, P("유의사항", st("bold", 15, K)))
DISC = [
    "이 문서에 담긴 2026년 1분기 수치는 K-IFRS를 적용해 산출한 잠정치입니다. 단독 기준이라고 따로 밝힌 항목을 빼면, 손익과 사업 지표는 모두 자회사 실적을 합산해 집계한 연결 숫자입니다.",
    "감사인의 검토 절차가 끝나기 전에 투자 판단을 돕고자 먼저 공개하는 문서이므로, 최종 확정 과정에서 일부 금액이 조정될 가능성이 있습니다.",
    "㈜하모는 여기 실린 재무 수치와 사업 지표가 오류 없이 완전하다고 단언하지 않으며, 공개일 이후 사정이 바뀌더라도 이 문서를 고쳐 다시 배포할 의무를 부담하지 않습니다.",
    "또 이 문서에 적힌 전망이나 계획이 그대로 이루어진다거나, 회사가 내다본 효과가 실제로 나타난다고 약속하는 것도 아닙니다.",
    "앞으로의 실적에 관한 서술은 공개일 시점의 판단에 근거하며, 회사는 그 판단을 흔드는 변수나 전망치를 새로 고쳐 알릴 계획이 없다는 점을 참고해 주십시오.",
    "이 문서는 어떤 투자 손익에 대해서도 법적 근거가 되지 않으며, ㈜하모는 이 문서의 내용을 믿고 내린 투자 판단의 결과에 책임을 부담하지 않습니다. 투자 결정은 각자의 독립적인 판단과 책임 아래 이루어져야 합니다."]
text(s, 0.62, 1.15, 11.2, 5.6, [P(t, st("reg", 10, K), ls=1.6, sa=10) for t in DISC])

# 03 목차 — 원본 표 문법(옐로우 헤더·회색 합계 행)으로 확장
s = D.slide(L_BODY, notes(L_BODY, "목차 원형(원본 표 문법 확장). 옐로우 헤더 행과 #F2F2F2 본문 행, Appendix 행만 회색 합계 음영으로 구분한다. 행을 추가·삭제할 때 행 높이 0.5in과 페이지 열 우정렬을 유지한다."))
pill(s, "목차")
text(s, 0.8, 1.2, 8, 0.34, P(rich("**1Q26 Earnings Release 구성**  ·  본문 6개 장 + Appendix", 14), ), anchor="b")
TOC = [("01", "연결 실적", "매출 구성, 부문별 매출", "4–5"),
       ("02", "플랫폼 부문", "메신저비즈, 포털비즈, 플랫폼 기타", "6–7"),
       ("03", "콘텐츠 부문", "스토리, 뮤직, 미디어", "8"),
       ("04", "손익", "실적요약, 영업비용, 영업이익, 당기순이익", "9–10"),
       ("05", "인원·투자·이용자", "인원, CapEx, 메신저 MAU", "11–12"),
       ("06", "과제·ESG", "2026 중점 과제 추진 일정, ESG 활동성과", "13–14")]
tb = Table(s, 0.77, 1.8, [1.0, 2.7, 6.5, 1.5], [0.32] + [0.5] * 7)
for c, hd in enumerate(["번호", "구분", "내용", "페이지"]):
    tb.fill(0, c, Y); tb.cell(0, c, P(hd, st("bold", 10, K), a="l" if c < 3 else "r"), ml=0.14, mr=0.14)
for r, row in enumerate(TOC + [("A", "Appendix", "요약 손익계산서, 영업비용 상세", "16–17")], start=1):
    sub = row[0] == "A"
    for c, v in enumerate(row):
        tb.fill(r, c, G3 if sub else BG); tb.border(r, c, "B", WH, 0.75)
        f = "bold" if (c in (0, 1) or sub) else "reg"
        tb.cell(r, c, P(v, st(f, 11, K), a="l" if c < 3 else "r"), ml=0.14, mr=0.14)
for c in range(4):
    tb.border(7, c, "B", G1, 0.75)
tb.finalize()

# 04 매출 구성 — v3 #2 · 미러 p-03
s = D.slide(L_BODY, notes(L_BODY, "매출 구성 원형(v3 #2). 좌 5분기 스택 막대(플랫폼 옐로우 위·콘텐츠 회색 아래, 구간 라벨 '값 / (비중%)')와 우 매출 구성 계층도. 차트 데이터는 replace_data로 바꾸고, 구간 라벨은 점별 텍스트이므로 값·비중을 함께 고친다. 합계 라벨 텍스트박스는 막대 높이에 맞춰 옮긴다."))
pill(s, "매출 구성")
text(s, 0.8, 1.18, 6.0, 0.34, P(yq(f"총 매출 {sg(yoy(REV))} YoY / {sg(qoq(REV))} QoQ", 14, K)), anchor="b")
psh = [share([p, c], t) for p, c, t in zip(PLAT, CONT, REV)]
text(s, 1.1, 1.56, 5.6, 0.26, P(f"1분기 부문별 구성비 : 플랫폼 {psh[4][0]}% · 콘텐츠 {psh[4][1]}%", st("reg", 10, G2)))
unit(s, 3.8, 2.02, w=1.8, a="r")
lg = [("플랫폼", Y, "box"), ("콘텐츠", G1, "box")]
legend(s, 3.3 - legend_w(lg) / 2, 2.4, lg)
cx_, cy_, cw_, ch_ = 0.8, 2.72, 5.0, 4.45
PL = PLm(cx_, cy_, cw_, ch_, 1.0, 3.0, 5.6, 6.72)
c = column_chart(s, cx_, cy_, cw_, ch_, PL, Q5, [("콘텐츠", CONT, G1, None), ("플랫폼", PLAT, Y, None)], 1415, stacked=True, gap=50)
sers = c.plots[0].series
point_labels(sers[0], [[(fm(v), st("reg", 9.5, K)), (f"({sh[1]}%)", st("reg", 8, G2))] for v, sh in zip(CONT, psh)])
point_labels(sers[1], [[(fm(v), st("reg", 9.5, K)), (f"({sh[0]}%)", st("reg", 8, G2))] for v, sh in zip(PLAT, psh)])
chart_fonts(c)
totals(s, cx_, cy_, cw_, ch_, PL, 5, 50, 0, 1415, REV, [fm(v) for v in REV])
# 계층도(D1): 옐로우 '플랫폼' · 회색 '콘텐츠' 병합 블록 + 하위 사업 + 설명
X0, C1, C2, C3 = 6.55, 0.95, 1.3, 3.75
box(s, X0, 1.62, C1 + C2 + C3, 0.28, fill=GA, paras=P("매출 구성", st("bold", 10, WH), a="c"), inset=0.05, name="tree-header")
TREE = [("플랫폼", Y, [("메신저비즈", [("광고형 :\n배너·피드 광고, 알림 메시지, 정기 구독", 0.9),
                                          ("거래형 :\n기프트샵, 하모스토어, 굿즈 커머스", 0.74)]),
                        ("포털비즈", [("검색 포털(웹·앱)\n뉴스 피드, 계열 매체 광고", 0.66)]),
                        ("플랫폼 기타", [("모빌리티, 간편결제, 기업용 SaaS\n그 밖의 연결 자회사", 0.6)])]),
        ("콘텐츠", G1, [("스토리", [("글로벌 웹툰", 0.4), ("엔터테인먼트", 0.4)]),
                       ("뮤직", [("음원 유통, 아티스트 매니지먼트\n공연·MD", 0.62)]),
                       ("미디어", [("영상 제작, 배우 매니지먼트", 0.45)])])]
yy = 1.9
for seg, col, subs in TREE:
    seg_h = sum(hh for _, rows in subs for _, hh in rows)
    box(s, X0, yy, C1, seg_h, fill=col, paras=P(seg, st("bold", 10, K), a="c"), inset=0.04)
    y2 = yy
    for sub_name, rows in subs:
        sh_ = sum(hh for _, hh in rows)
        text(s, X0 + C1, y2, C2, sh_, P(sub_name, st("reg", 9.5, K), a="c"), anchor="m")
        y3 = y2
        for desc, hh in rows:
            text(s, X0 + C1 + C2 + 0.12, y3, C3 - 0.16, hh, P(desc, st("reg", 9.5, K), ls=1.3), anchor="m")
            y3 += hh
            line(s, X0 + C1 + C2, y3, X0 + C1 + C2 + C3, y3, G3, 0.75)
        y2 += sh_
        line(s, X0 + C1, y2, X0 + C1 + C2 + C3, y2, G3, 0.75)
    line(s, X0 + C1 + C2, yy, X0 + C1 + C2, yy + seg_h, G3, 0.75)
    yy += seg_h

# 05 부문별 매출 — v3 #3 · 미러 p-04
s = D.slide(L_BODY, notes(L_BODY, "부문별 매출 원형(v3 #3). 좌·우 두 스택 막대에 구간 비중(%)만 표기하고, 옐로우는 페이지 의도에 따라 다른 사업에 배정한다(고정 매핑 아님). 비중 라벨은 점별 텍스트라 데이터 교체 시 함께 고친다."))
pill(s, "부문별 매출")
for k_, (title, tot, parts, names, cols, vmax) in enumerate([
        ("플랫폼 부문", PLAT, [MSG, PORTAL, PETC], ["메신저비즈", "포털비즈", "플랫폼 기타"], [G1, Y, BL], 835),
        ("콘텐츠 부문", CONT, [MUSIC, STORY, MEDIA], ["뮤직", "스토리", "미디어"], [BL, G2, Y], 565)]):
    ox = 0.8 + k_ * 6.35
    subhead(s, ox, 1.18, title, f"1Q26 {sg(yoy(tot))} YoY, {sg(qoq(tot))} QoQ")
    unit(s, ox + 3.0, 2.48, w=1.8, a="r")
    lg = [(n_, c_, "box") for n_, c_ in zip(names, cols)]
    legend(s, ox + 2.5 - legend_w(lg) / 2, 2.98, lg)
    cy_, ch_ = 3.3, 3.9
    PL = PLm(ox, cy_, 5.0, ch_, ox + 0.2, 3.55, ox + 4.8, 6.72)
    c = column_chart(s, ox, cy_, 5.0, ch_, PL, Q5, [(n_, v_, c_, None) for n_, v_, c_ in zip(names, parts, cols)], vmax, stacked=True, gap=50)
    shs = [share([p[i] for p in parts], tot[i]) for i in range(5)]
    for j, ser in enumerate(c.plots[0].series):
        point_labels(ser, [[(f"{shs[i][j]}%", st("reg", 9, K))] for i in range(5)])
    chart_fonts(c)
    totals(s, ox, cy_, 5.0, ch_, PL, 5, 50, 0, vmax, tot, [fm(v) for v in tot])

# 06 플랫폼 부문 | 메신저비즈 — v3 #4 · 미러 p-05
def two_row(s, rows, vmaxes, colors):
    for k_, (title, vals, met, items) in enumerate(rows):
        oy = 1.15 + k_ * 3.05
        text(s, 0.8, oy, 4, 0.34, P(title, st("bold", 15, K, spc=-0.3)), anchor="b")
        unit(s, 0.8, oy + 0.55)
        cy_ = oy + 0.7
        PL = PLm(0.8, cy_, 5.0, 2.1, 1.0, oy + 0.95, 5.6, oy + 2.33)
        column_chart(s, 0.8, cy_, 5.0, 2.1, PL, Q5, [(title, vals, colors[k_], dict(size=10, bold=True, pos=XL_LABEL_POSITION.OUTSIDE_END))], vmaxes[k_], gap=50)
        metric(s, 7.1, oy + 0.32, met)
        bullets(s, 7.1, oy + 0.72, 5.7, 2.1, items)
    line(s, 0.8, 4.05, 12.55, 4.05, G3, 0.75)

s = D.slide(L_BODY, notes(L_BODY, "2단 차트+메트릭 원형(v3 #4). 위·아래 행마다 단색 막대 차트, 오른쪽에 '1Q26 ±% YoY, ±% QoQ' 메트릭 한 줄과 ▪ 불릿 3~5개. 전략 사업은 옐로우, 중립 사업은 회색 단색으로 칠한다."))
pill(s, "플랫폼 부문", "메신저비즈")
two_row(s, [("광고", AD, f"1Q26 {sg(yoy(AD))} YoY, {sg(qoq(AD))} QoQ",
             ["**(YoY)** ① 알림 메시지 +24%, 금융·리테일 고객사의 발송 물량이 늘고 요금제 선택지가 넓어진 효과",
              ("c", "② 피드 광고 +9%, 노출 면 증설로 소상공인 광고 예산 유입 확대"),
              "**(QoQ)** 연초 광고 집행이 줄어드는 계절 요인"]),
            ("커머스", CM, f"1Q26 {sg(yoy(CM))} YoY, {sg(qoq(CM))} QoQ",
             ["**전체 거래액 :** 1.7조 원, +7% YoY, -4% QoQ", "**기프트샵 거래액 :** +5% YoY, -2% QoQ",
              "**하모스토어 거래액 :** +12% YoY, -6% QoQ",
              "**(YoY)** 명절 선물 기획전과 대규모 할인 행사로 거래 규모는 커졌지만, 일부 품목의 매출 반영 시점이 다음 분기로 밀리며 성장률은 낮게 유지",
              "**(QoQ)** 연말 성수기 이후 거래 규모가 평소 수준으로 복귀"])],
        [295, 210], [Y, G1])

# 07 플랫폼 부문 | 포털비즈·기타 (+엔터테인먼트 인셋) — v3 #5 · 미러 p-06 + p-07 일부
s = D.slide(L_BODY, notes(L_BODY, "2단 차트+인셋 원형(v3 #5). 포털비즈(진회색)·플랫폼 기타(라이트 블루)는 같은 축(최대 600)으로 규모 차이를 그대로 보이고, 오른쪽 빈 칸에 옐로우 소형 차트 인셋을 컨테이너 없이 얹는다. 인셋은 지우거나 다른 사업으로 교체해도 된다."))
pill(s, "플랫폼 부문", "포털비즈·기타")
two_row(s, [("포털비즈", PORTAL, f"1Q26 {sg(yoy(PORTAL))} YoY, {sg(qoq(PORTAL))} QoQ", ["**(YoY/QoQ)** 검색·뉴스 이용 시간 축소"]),
            ("플랫폼 기타", PETC, f"1Q26 {sg(yoy(PETC))} YoY, {sg(qoq(PETC))} QoQ",
             ["**모빌리티 :** 주차·대리운전·퀵 배송 등 신규 서비스가 거래를 견인",
              "**페이 :** 간편결제·대출 중개·보험 판매가 고르게 10% 넘게 늘며 분기 거래액 2.6조 원 달성"])],
        [370, 370], [G2, BL])
text(s, 7.1, 2.5, 3.0, 0.3, P([("엔터테인먼트", st("bold", 11, K)), ("   ", st("reg", 9, K))] + yq(f"1Q26 {sg(yoy(ENT))} YoY, {sg(qoq(ENT))} QoQ", 8.5, G2, False)), anchor="b")
PL = PLm(7.1, 2.82, 3.5, 1.1, 7.2, 3.02, 10.5, 3.66)
column_chart(s, 7.1, 2.82, 3.5, 1.1, PL, Q5, [("엔터테인먼트", ENT, Y, dict(size=8.5, pos=XL_LABEL_POSITION.OUTSIDE_END))], 60, gap=55, cat_size=8)
text(s, 10.75, 3.05, 1.95, 0.6, P(rich("**(YoY/QoQ)** 작품 판매·배급 매출 축소", 8.5), ls=1.35))

# 08 콘텐츠 부문 | 세부 사업 — 원본 단색 차트 문법의 3열 확장(p-07·p-08)
s = D.slide(L_BODY, notes(L_BODY, "3열 소형 다중 원형(원본 단색 차트 문법 확장). 사업 3개를 같은 순서(제목→메트릭→단위→차트→불릿)로 나란히 둔다. 열 폭 3.6in·간격 0.55in를 유지하고, 사업이 2개면 2열 원형(6번)을 쓴다."))
pill(s, "콘텐츠 부문", "세부 사업")
for k_, (title, vals, col, vmax, items) in enumerate([
        ("스토리", STORY, G1, 170, ["**(현지 통화)** 글로벌 웹툰 거래액 -2% YoY, +1% QoQ", "**(YoY)** 현지 만화 수요가 줄고 흥행 신작 공백이 이어진 결과"]),
        ("뮤직", MUSIC, BL, 400, ["**(YoY)** 소속 가수 음반 판매량과 해외 투어 관객 수 증가", "**(QoQ)** 신보 발매가 이어지며 직전 분기 수준을 소폭 상회"]),
        ("미디어", MEDIA, BL, 90, ["**(YoY)** 납품 편수가 늘고 공정률이 올라 수익 반영 확대", "**(QoQ)** 시즌제 드라마 2편 납품 일정이 1분기에 집중"])]):
    ox = 0.8 + k_ * 4.15
    text(s, ox, 1.15, 3.6, 0.34, P(title, st("bold", 15, K, spc=-0.3)), anchor="b")
    metric(s, ox, 1.55, f"1Q26 {sg(yoy(vals))} YoY, {sg(qoq(vals))} QoQ", w=3.6, size=11)
    unit(s, ox, 2.1)
    PL = PLm(ox, 2.25, 3.6, 2.65, ox + 0.1, 2.55, ox + 3.5, 4.62)
    column_chart(s, ox, 2.25, 3.6, 2.65, PL, Q5, [(title, vals, col, dict(size=9.5, bold=True, pos=XL_LABEL_POSITION.OUTSIDE_END))], vmax, gap=50, cat_size=9)
    line(s, ox, 5.12, ox + 3.6, 5.12, G3, 0.75)
    bullets(s, ox, 5.25, 3.6, 1.6, items, size=9.5)

# 09 실적요약 / 영업비용 — v3 #6 · 미러 p-09 + p-10
s = D.slide(L_BODY, notes(L_BODY, "표 2분할 원형(v3 #6). 좌 실적요약·우 영업비용 표 모두 1Q26 열을 빨강 1.5pt 직각 사각형으로 두른다(헤더 포함). 표 음수는 검정, 합계 행은 #D9D9D9, 비율 행은 회색 이탤릭. 열을 바꾸면 빨강 사각형을 새 현재 분기 열로 옮긴다."))
pill(s, "실적요약 / 영업비용")
def r3(v): return [fm(v[0]), fm(v[3]), fm(v[4])]
def yq_(v, q=True):
    a, b = yoy(v), qoq(v)
    return [("Flat" if a == 0 else f"{a}%"), ("Flat" if b == 0 else f"{b}%")]
def ratepair(n, d):
    r0, r3_, r4 = rate(n[0], d[0]), rate(n[3], d[3]), rate(n[4], d[4])
    return [f"{r0:.1f}%", "-" if n[3] < 0 else f"{r3_:.1f}%", f"{r4:.1f}%",
            f"{r4 - r0:+.1f}%pt", "흑자전환" if n[3] < 0 else f"{r4 - r3_:+.1f}%pt"]
def turn(v):
    a = yoy(v)
    return ["Flat" if a == 0 else f"{a}%", "흑자전환" if v[3] < 0 <= v[4] else f"{qoq(v)}%"]
SUMROWS = [("sub", "매출", r3(REV) + yq_(REV)), ("bold", "플랫폼 부문", r3(PLAT) + yq_(PLAT)),
           ("item", "메신저비즈", r3(MSG) + yq_(MSG)), ("item", "포털비즈", r3(PORTAL) + yq_(PORTAL)),
           ("item", "플랫폼 기타", r3(PETC) + yq_(PETC)), ("bold", "콘텐츠 부문", r3(CONT) + yq_(CONT)),
           ("item", "스토리", r3(STORY) + yq_(STORY)), ("item", "뮤직", r3(MUSIC) + yq_(MUSIC)),
           ("item", "미디어", r3(MEDIA) + yq_(MEDIA)), ("sub", "영업비용", r3(OPEX) + yq_(OPEX)),
           ("sub", "영업이익", r3(OI) + yq_(OI)), ("rate", "영업이익률", ratepair(OI, REV)),
           ("sub", "당기순이익", r3(NI) + turn(NI)), ("item", "지배주주순이익", r3(NI_P) + turn(NI_P)),
           ("item", "비지배주주순이익", r3(NI_M) + turn(NI_M)), ("rate", "당기순이익률", ratepair(NI, REV))]
HDR3 = ["(단위: 십억원)", "1Q25", "4Q25", "1Q26", "YoY", "QoQ"]
CW3 = [1.55, 0.86, 0.86, 0.86, 0.78, 0.84]
ir_table(s, 0.6, 1.2, CW3, 0.27, HDR3, SUMROWS, red_col=3, fs=9, hfs=9)
foot(s, 0.6, 5.88, ["주: K-IFRS 연결 기준 잠정 실적(가상 데이터). 표 음수는 검정으로 표기"])
OPROWS3 = [("sub", "영업비용", r3(OPEX) + yq_(OPEX))] + [("item", k2, r3(v) + yq_(v)) for k2, v in CO.items()]
ir_table(s, 6.95, 1.2, CW3, 0.27, HDR3, OPROWS3, red_col=3, fs=9, hfs=9)
text(s, 6.95, 3.6, 5.75, 0.3, P("1분기 비용 변동 요인", st("bold", 11, K)), anchor="b")
VAR = [("인건비", "계열사 임금 협약 결과 반영", "4분기 성과 보상 집중 지급의 역기저"),
       ("매출연동비", "음원·공연 정산금과 영상 제작비 증가", "4분기 연말 정산금 일시 반영의 역기저"),
       ("외주/인프라비", "클라우드·서버 사용량 증가", "4분기 제작 대행비·1회성 지출 소멸"),
       ("마케팅비", "성과형 광고 위주로 예산 효율 관리", "4분기 연말 할인 행사 비용 집중"),
       ("상각비", "신규 데이터센터 설비 감가 시작", "판권 등 무형자산 상각 증가")]
bullets(s, 6.95, 4.0, 5.75, 2.9, [f"**{a}**  {b}(YoY), {c_}(QoQ)" for a, b, c_ in VAR], size=9, sa=4)

# 10 영업이익 / 당기순이익 — v3 #7 · 미러 p-11
s = D.slide(L_BODY, notes(L_BODY, "콤보 차트 원형(v3 #7). 스택 막대(본사 옐로우·종속 라이트 블루·AI 음수 회색+빨강 라벨) 위에 같은 플롯 좌표의 점선 라인 차트(OPM)를 겹쳤다. 막대 데이터와 라인 데이터는 각각 replace_data로 바꾸고, 합계 라벨 텍스트박스는 막대 꼭대기로 옮긴다."))
pill(s, "영업이익 / 당기순이익")
cy_, chh, cw_ = 2.6, 3.95, 5.4
for k_ in range(2):
    ox = 0.8 + k_ * 6.65
    PL = PLm(ox, cy_, cw_, chh, ox + 0.2, 2.75, ox + 5.2, 6.27)
    if k_ == 0:
        subhead(s, ox, 1.18, "영업이익(률)", f"1Q26 {sg(yoy(OI))} YoY, {sg(qoq(OI))} QoQ")
        legend(s, ox + 0.2, 1.98, [([("하모(별도)", st("reg", 8, K)), sup("1)")], Y, "box"), ([("종속회사", st("reg", 8, K)), sup("2)")], BL, "box"),
                                  ([("AI", st("reg", 8, K)), sup("3)")], G1, "box"), ("OPM", BD, "line")])
        unit(s, ox, 2.42)
        vmin, vmax = -60, 290
        c = column_chart(s, ox, cy_, cw_, chh, PL, Q5, [("하모(별도)", OI_HQ, Y, dict(size=9)), ("종속회사", OI_SUB, BL, dict(size=9)),
                                                       ("AI", OI_AI, G1, dict(size=9, color=R, fmt="#,##0;[Red]-#,##0"))],
                         vmax, vmin, stacked=True, gap=50, low=True)
        chart_fonts(c)
        totals(s, ox, cy_, cw_, chh, PL, 5, 50, vmin, vmax, [a + b for a, b in zip(OI_HQ, OI_SUB)], [fm(v) for v in OI], size=10, bold=True)
        opm = [o / r for o, r in zip(OI, REV)]
        line_overlay(s, ox, cy_, cw_, chh, PL, Q5, opm, 3.5, 2.95, 0.063, 0.115, name="OPM")
        foot(s, ox, 6.6, ["1) 하모(별도): 본사 단독 영업손익, AI 사업 손익은 따로 집계", "2) 종속회사: 본사·AI 외 연결 자회사 합산, 계열 간 거래 상계 후", "3) AI: 본사 조직 안의 AI 에이전트 사업"], w=5.6)
    else:
        subhead(s, ox, 1.18, "당기순이익(률)", f"1Q26 {sg(yoy(NI))} YoY, 흑자전환 QoQ")
        legend(s, ox + 0.2, 1.98, [("당기순이익", BL, "box"), ("당기순이익률", BD, "line")])
        unit(s, ox, 2.42)
        vmin, vmax = -70, 175
        c = column_chart(s, ox, cy_, cw_, chh, PL, Q5, [("당기순이익", NI, BL, dict(size=10, pos=XL_LABEL_POSITION.OUTSIDE_END, fmt="#,##0;[Red]-#,##0"))],
                         vmax, vmin, gap=50, low=True)
        chart_fonts(c)
        nim = [n / r for n, r in zip(NI, REV)]
        line_overlay(s, ox, cy_, cw_, chh, PL, Q5, nim, 5.57, 4.05, -0.0169, 0.1041, fmt="0.0%;;", name="당기순이익률")
        foot(s, ox, 6.6, ["1) 4Q25: 인수 자회사 관련 영업권 640억원·판권 410억원 손상 반영(가상)"], w=5.6)

# 11 인원 / CapEx — v3 #8 · 미러 p-12
s = D.slide(L_BODY, notes(L_BODY, "스택+비율선 원형(v3 #8). 좌 인원(본사 회색·종속 라이트 블루), 우 CapEx(유형 회색·무형 옐로우)+매출액 대비 점선. 제목 옆에 굵은 메트릭, 그 아래 회색 사유 문장을 둔다. 단위(명·십억원)를 차트마다 따로 표기한다."))
pill(s, "인원 / CapEx")
for k_ in range(2):
    ox = 0.8 + k_ * 6.65
    PL = PLm(ox, cy_, cw_, chh, ox + 0.2, 2.75, ox + 5.2, 6.27)
    if k_ == 0:
        subhead(s, ox, 1.18, "임직원 수", None, inline=f"1Q26 {HC[4] - HC[0]:+,}명 YoY, {HC[4] - HC[3]:+,}명 QoQ", w=6.0)
        text(s, ox + 0.3, 1.56, 5.6, 0.24, P("자회사 1곳이 연결 범위에서 빠지고 신규 채용을 최소화한 결과", st("reg", 9.5, G2)))
        legend(s, ox + 0.2, 1.98, [("하모", G1, "box"), ([("종속회사", st("reg", 8, K)), sup("1)")], BL, "box")])
        unit(s, ox, 2.42, "(단위: 명)")
        vmax = 12500
        c = column_chart(s, ox, cy_, cw_, chh, PL, Q5, [("하모", HC_HQ, G1, dict(size=9)), ("종속회사", HC_SUB, BL, dict(size=9))], vmax, stacked=True, gap=50)
        chart_fonts(c)
        totals(s, ox, cy_, cw_, chh, PL, 5, 50, 0, vmax, HC, [fm(v) for v in HC], size=10, bold=True)
        foot(s, ox, 6.6, ["1) 매출 기여 상위 연결 자회사 합산", "2) 1Q26 자회사 1곳 연결 범위 이탈, 이전 분기 수치는 이탈 전 기준"], w=5.6)
    else:
        subhead(s, ox, 1.18, "CapEx", None, inline=f"1Q26 {(CX[4] - CX[0]) * 10:+,}억원 YoY, {(CX[4] - CX[3]) * 10:+,}억원 QoQ", w=6.0)
        text(s, ox + 0.3, 1.5, 5.6, 0.4, [P("(YoY) 지난해 1분기 GPU 일괄 도입분이 빠진 영향", st("reg", 9, G2), ls=1.15),
                                          P("(QoQ) 4분기 데이터센터 설비 대량 취득 뒤 투자 속도 조절", st("reg", 9, G2), ls=1.15)])
        legend(s, ox + 0.2, 1.98, [([("유형자산", st("reg", 8, K)), sup("1)")], G1, "box"), ([("무형자산", st("reg", 8, K)), sup("2)")], Y, "box"), ("매출액 대비", BD, "line")])
        unit(s, ox, 2.42)
        vmax = 155
        c = column_chart(s, ox, cy_, cw_, chh, PL, Q5, [("유형자산", CX_T, G1, dict(size=9)), ("무형자산", CX_I, Y, dict(size=9))], vmax, stacked=True, gap=50)
        chart_fonts(c)
        totals(s, ox, cy_, cw_, chh, PL, 5, 50, 0, vmax, CX, [fm(v) for v in CX], size=10, bold=True)
        cxr = [a / b for a, b in zip(CX, REV)]
        line_overlay(s, ox, cy_, cw_, chh, PL, Q5, cxr, 6.0, 5.55, 0.0533, 0.1006, fmt="0%", pos=XL_LABEL_POSITION.BELOW, name="매출액 대비")
        foot(s, ox, 6.6, ["1) 유형자산: 증축 중인 센터 공사비, 서버·스위치 등 설비", "2) 무형자산: 웹툰·영상 판권, 소프트웨어 라이선스"], w=5.6)

# 12 메신저 MAU — v3 #9 · 미러 p-14 (단일 옐로우 클라이맥스)
s = D.slide(L_BODY, notes(L_BODY, "단일 옐로우 시계열 원형(v3 #9). 9개 막대 중 마지막 분기만 옐로우·볼드 라벨, 나머지는 회색. 회색·옐로우를 별도 계열(빈 값 교차)로 둬 점별 서식 없이 편집된다. 하단 표의 열은 차트 막대와 정렬되고 마지막 셀만 #FEF9D6."))
pill(s, "하모톡 MAU")
text(s, 1.0, 1.12, 11.33, 0.42, P("하모톡 국내 MAU 2,919만 명 — 9개 분기 연속 늘어난 이용 기반", st("semi", 17, K, spc=-0.3), a="c"), anchor="m")
unit(s, 0.95, 2.05, "(단위: 천명)")
PL = PLm(0.95, 2.2, 11.4, 3.75, 1.75, 2.6, 12.3, 5.45)
past = MAU_D[:-1] + [None]
cur = [None] * 8 + [MAU_D[-1]]
column_chart(s, 0.95, 2.2, 11.4, 3.75, PL, MAU_Q,
             [("국내 MAU", past, G1, dict(size=10, pos=XL_LABEL_POSITION.OUTSIDE_END)),
              ("국내 MAU(현재 분기)", cur, Y, dict(size=11.5, bold=True, pos=XL_LABEL_POSITION.OUTSIDE_END))],
             33300, gap=57, overlap=100)
tb = Table(s, 0.95, 5.88, [0.8] + [10.55 / 9] * 9, [0.27, 0.27])
for r, (lab, vals) in enumerate([("국내", MAU_D), ("글로벌", MAU_G)]):
    tb.cell(r, 0, P(lab, st("reg", 9, K), a="c"))
    for c_, v in enumerate(vals, start=1):
        last = c_ == 9
        if last:
            tb.fill(r, c_, YT)
        tb.cell(r, c_, P(fm(v), st("bold" if last else "reg", 9, K), a="c"))
    for c_ in range(10):
        tb.border(r, c_, "B", G1 if r == 1 else G3, 0.75)
        if r == 0:
            tb.border(r, c_, "T", G1, 0.75)
tb.finalize()
foot(s, 0.95, 6.5, ["분기 중 월별 MAU의 산술평균. 글로벌 수치에 국내분 합산(가상 데이터)"], w=8)

# 13 중점 과제 | 추진 일정 — 원본 표 문법 + 1Q26 빨강 사각으로 확장한 간트(D2)
s = D.slide(L_BODY, notes(L_BODY, "분기 간트 원형(원본 표 문법 확장). 옐로우 헤더 표 위에 직각 막대(완료=옐로우, 계획=회색)와 #007ABF 사각 마커(마일스톤)를 얹고, 현재 분기 열은 빨강 사각형으로 두른다. 막대는 표 셀 좌표(분기 열 폭 1.85in)에 맞춰 옮긴다."))
pill(s, "중점 과제", "추진 일정")
text(s, 0.8, 1.18, 11.5, 0.34, P(rich("**6대 중점 과제 중 2개 1분기 완료, AI 에이전트는 3분기 정식 출시**", 14)), anchor="b")
text(s, 1.1, 1.56, 7.0, 0.24, P("2026년 경영계획 기준, 1분기 말 진척 점검 결과 반영", st("reg", 10, G2)))
lg = [("1Q26 완료", Y, "box"), ("계획", G1, "box")]
lx = legend(s, 12.47 - legend_w(lg) - 1.05, 1.62, lg)
box(s, lx + 0.03, 1.665, 0.08, 0.08, fill=BD)
text(s, lx + 0.17, 1.62, 0.9, 0.18, P("마일스톤", st("reg", 8, K)), anchor="m", check=False)
GC = [3.0, 1.3, 1.85, 1.85, 1.85, 1.85]
TASKS = [("알림 메시지 요금제 개편", "요금제 단순화·업종별 템플릿", "메신저비즈", [(0, 0, Y, "요금제 개편 완료"), (1, 1, G1, "광고주 확대 적용")], [(2, 0.0, "전 업종 적용")]),
         ("AI 에이전트 '하모 메이트'", "메신저 내 대화형 비서", "AI", [(0, 1, G1, "베타 운영 · 이용 지표 검증"), (2, 3, G1, "정식 출시 · 유료 플랜")], [(2, 0.0, "정식 출시")]),
         ("데이터센터 2단계 증설", "GPU 서버 수용 능력 2배", "인프라", [(0, 3, G1, "증축 공사 → 서버 반입 → 시험 가동")], [(3, 1.0, "가동")]),
         ("비핵심 종속회사 정리", "연결 범위 조정", "경영지원", [(0, 0, Y, "1곳 지분 매각 완료")], []),
         ("글로벌 웹툰 거래액 회복", "일본 현지 신작 라인업", "스토리", [(1, 3, G1, "현지 신작 12편 순차 공개")], [(3, 1.0, "거래액 플러스 전환")]),
         ("주주환원 정책 이행", "배당·자사주", "IR·재무", [], [(1, 0.5, "결산 배당 지급"), (3, 0.5, "자사주 소각")])]
tb = Table(s, 0.77, 2.02, GC, [0.3] + [0.66] * 6)
for c_, hd in enumerate(["과제", "담당", "1Q26", "2Q26", "3Q26", "4Q26"]):
    tb.fill(0, c_, Y); tb.cell(0, c_, P(hd, st("bold", 10, K), a="l" if c_ == 0 else "c"), ml=0.12)
for r, (nm, dsc, own, bars, ms) in enumerate(TASKS, start=1):
    for c_ in range(6):
        tb.fill(r, c_, BG); tb.border(r, c_, "B", WH, 0.75)
        if c_ >= 2:
            tb.border(r, c_, "L", WH, 0.75)
    tb.cell(r, 0, [P(nm, st("bold", 10, K)), P(dsc, st("reg", 8.5, G2), sb=1)], ml=0.12)
    tb.cell(r, 1, P(own, st("reg", 9.5, K), a="c"))
for c_ in range(6):
    tb.border(6, c_, "B", G1, 0.75)
tb.finalize()
for r, (nm, dsc, own, bars, ms) in enumerate(TASKS, start=1):
    _, ry, _, rh = tb.cell_xy(r, 0)
    for q0, q1, col, lab in bars:
        bx = tb.cell_xy(r, 2 + q0)[0] + 0.08
        bx1 = tb.cell_xy(r, 2 + q1)[0] + GC[2 + q1] - 0.08
        box(s, bx, ry + 0.13, bx1 - bx, 0.24, fill=col, paras=P(lab, st("reg", 8.5, K)), anchor="m", inset=0.08, inset_tb=0.0)
    for q, frac, lab in ms:
        mx = tb.cell_xy(r, 2 + q)[0] + 0.12 + frac * (GC[2] - 0.5)
        if frac >= 0.9:                      # 분기 말 마일스톤: 마커는 열 끝, 라벨은 왼쪽
            mx = tb.cell_xy(r, 2 + q)[0] + GC[2 + q] - 0.17
            text(s, mx - 1.75, ry + 0.4, 1.68, 0.19, P(lab, st("reg", 8, K), a="r"), anchor="m", check=False)
        else:
            text(s, mx + 0.14, ry + 0.4, 1.5, 0.19, P(lab, st("reg", 8, K)), anchor="m", check=False)
        box(s, mx, ry + 0.45, 0.09, 0.09, fill=BD)
cx0, cy0, cw0, _ = tb.cell_xy(0, 2)
box(s, cx0, cy0, cw0, 0.3 + 0.66 * 6, line=R, lw=1.5, name="current-quarter-box")
foot(s, 0.77, 6.38, ["주: 2026년 5월 7일 기준 계획(가상). 일정은 시장 상황에 따라 변경 가능"], w=8)

# 14 ESG 활동성과 — 원본 p-13 (사진 자리 → 톤 이미지 슬롯)
def img_slot(s, x, y, w, h, tone, big, small, cap, accent):
    box(s, x, y, w, h, fill=tone, name="image-slot")
    box(s, x + 0.2, y + 0.17, w * 0.4, h - 0.34, fill=WH)
    box(s, x + 0.28, y + 0.27, w * 0.4 - 0.16, 0.09, fill=accent)
    for i in range(4):
        line(s, x + 0.28, y + 0.5 + i * 0.13, x + 0.12 + w * 0.4 - 0.08, y + 0.5 + i * 0.13, G3, 0.75)
    text(s, x + w * 0.4 + 0.3, y + 0.24, w * 0.6 - 0.4, 0.5, P(big, st("xbold", 24, K, spc=-0.8)), anchor="b", check=False)
    text(s, x + w * 0.4 + 0.3, y + 0.76, w * 0.6 - 0.4, 0.22, P(small, st("reg", 8, K)), anchor="t", check=False)
    box(s, x, y + h - 0.2, text_fit_w([P(cap, st("reg", 7, G2))]) + 0.16, 0.2, fill=WH, paras=P(cap, st("reg", 7, G2)), inset=0.08, inset_tb=0, anchor="m", check=False)

s = D.slide(L_BODY, notes(L_BODY, "이미지+본문 원형(원본 p-13). 왼쪽 2.25×1.35in 이미지 슬롯 3개(톤 채움+캡션 칩)에 인증서·포스터 이미지를 넣고, 오른쪽에 굵은 결론 소제목+▪ 불릿 2개를 짝지어 둔다. 사진을 넣을 때는 슬롯 도형을 지우고 같은 좌표에 배치한다."))
pill(s, "ESG 활동성과")
ESG = [(BLT, "A", "ESG 통합 등급 · 2년 연속", "IMAGE · 평가 인증서", BD, "지속가능경영 평가에서 2년 연속 통합 A등급",
        ["국내 평가기관 종합 평가에서 업종 상위 5% 안에 포함", "기후 공시 신설 항목에 맞춰 Scope 1·2 배출량 외부 검증 완료"]),
       (YT, "300억", "AI 캠퍼스 조성 기금", "IMAGE · 캠퍼스 포스터", Y, "권역 대학과 함께 '하모 AI 캠퍼스' 개교",
        ["300억 원 기금으로 4개 권역 대학과 공동 교육과정 개설", "연 1,200명에게 AI 실무 과정을 열고 수료생과 지역 창업팀을 연결"]),
       (G3, "AA", "준법 평가 등급", "IMAGE · 프로그램 로고", G2, "공정거래 준법 평가 AA등급",
        ["입점 파트너 중개료 한도 설정과 약관 개정으로 거래 조건 개선", "준법 점검 체계를 상시 운영해 분쟁 소지를 미리 줄이는 관리 방식 안착"])]
for i, (tone, big, small, cap, acc, head, items) in enumerate(ESG):
    y0 = 1.3 + i * 1.75
    img_slot(s, 0.87, y0, 2.25, 1.35, tone, big, small, cap, acc)
    text(s, 3.55, y0 - 0.02, 9.0, 0.3, P(head, st("bold", 11.5, K)), anchor="m")
    bullets(s, 3.55, y0 + 0.36, 9.0, 0.9, items, size=9.5)

# 15 Appendix 간지 — 표지 문법(상단 락업)으로 확장
s = D.slide(L_SEC, notes(L_SEC, "간지 원형(표지 상단 락업 문법 확장). 원본에 풀블리드 섹션 페이지가 없으므로 표지의 워드마크·제목·메타 한 줄 구성을 그대로 쓰고 하단은 비운다. 목차 행은 2~4개까지 둔다."))
wordmark(s, 0.46, 0.66)
fill_tf(s.shapes.title.text_frame, P("Appendix", st("bold", 30, K, spc=-0.6)))
text(s, 0.5, 1.98, 8.0, 0.28, P("요약 손익계산서  |  영업비용 상세", st("reg", 11, K)))
line(s, 0.5, 2.75, 6.5, 2.75, G1, 0.75)
for i, (a, b, pnum) in enumerate([("A1", "요약 손익계산서 (5개 분기)", "16"), ("A2", "영업비용 상세 · 비용 변동 요인", "17")]):
    yy = 2.85 + i * 0.42
    text(s, 0.5, yy, 0.6, 0.3, P(a, st("bold", 11, K)), anchor="m")
    text(s, 1.1, yy, 4.6, 0.3, P(b, st("reg", 11, K)), anchor="m")
    text(s, 5.7, yy, 0.8, 0.3, P(pnum, st("reg", 11, G2), a="r"), anchor="m")
    line(s, 0.5, yy + 0.38, 6.5, yy + 0.38, G3, 0.75)

# 16 요약 손익계산서 — 원본 p-09 전폭 표(5개 분기)
s = D.slide(L_BODY, notes(L_BODY, "전폭 어닝 표 원형(원본 p-09). 5개 분기+YoY·QoQ 8열, 현재 분기 열만 빨강 사각형. 합계 행(#D9D9D9)·부문 행(굵게)·하위 행(들여쓰기)·비율 행(회색 이탤릭) 위계를 유지하고 행 높이 0.29in을 지킨다."))
pill(s, "요약 손익계산서")
def r5(v): return [fm(x) for x in v]
def rate5(n, d):
    rs = [rate(a, b) for a, b in zip(n, d)]
    cells = ["-" if a < 0 else f"{r_:.1f}%" for a, r_ in zip(n, rs)]
    return cells + [f"{rs[4] - rs[0]:+.1f}%pt", "흑자전환" if n[3] < 0 else f"{rs[4] - rs[3]:+.1f}%pt"]
ROWS5 = [("sub", "매출", r5(REV) + yq_(REV)), ("bold", "플랫폼 부문", r5(PLAT) + yq_(PLAT)),
         ("item", "메신저비즈", r5(MSG) + yq_(MSG)), ("item", "포털비즈", r5(PORTAL) + yq_(PORTAL)),
         ("item", "플랫폼 기타", r5(PETC) + yq_(PETC)), ("bold", "콘텐츠 부문", r5(CONT) + yq_(CONT)),
         ("item", "스토리", r5(STORY) + yq_(STORY)), ("item", "뮤직", r5(MUSIC) + yq_(MUSIC)),
         ("item", "미디어", r5(MEDIA) + yq_(MEDIA)), ("sub", "영업비용", r5(OPEX) + yq_(OPEX)),
         ("sub", "영업이익", r5(OI) + yq_(OI)), ("rate", "영업이익률", rate5(OI, REV)),
         ("sub", "당기순이익", r5(NI) + turn(NI)), ("item", "지배주주순이익", r5(NI_P) + turn(NI_P)),
         ("item", "비지배주주순이익", r5(NI_M) + turn(NI_M)), ("rate", "당기순이익률", rate5(NI, REV))]
HDR5 = ["(단위: 십억원)"] + Q5 + ["YoY", "QoQ"]
ir_table(s, 0.77, 1.27, [2.3] + [1.25] * 5 + [1.55, 1.6], 0.29, HDR5, ROWS5, red_col=5, fs=9.5, hfs=10)
foot(s, 0.77, 6.28, ["주: K-IFRS 연결 기준 잠정 실적(가상 데이터). 2Q25·3Q25는 직전 공시 확정치"], w=8)

# 17 영업비용 | 1분기 증감 분석 — 원본 p-10 (전폭 표 + 항목×YoY/QoQ 비교 매트릭스 D3)
s = D.slide(L_BODY, notes(L_BODY, "비용 표+증감 매트릭스 원형(원본 p-10). 위 전폭 표(현재 분기 빨강 사각), 아래 항목 열·(YoY)/(QoQ) 두 줄 사유 열을 헤어라인으로 나눈 비교 매트릭스. 항목 순서는 표 행 순서와 같게 맞춘다."))
pill(s, "영업비용")
OPROWS5 = [("sub", "영업비용", r5(OPEX) + yq_(OPEX))] + [("item", k2, r5(v) + yq_(v)) for k2, v in CO.items()]
ir_table(s, 0.77, 1.27, [2.3] + [1.25] * 5 + [1.55, 1.6], 0.27, HDR5, OPROWS5, red_col=5, fs=9.5, hfs=10)
text(s, 0.77, 3.72, 6.0, 0.3, P("1분기 비용 변동 요인", st("bold", 11, K)), anchor="b")
VAR2 = [("인건비", "계열사 임금 협약 결과가 1분기부터 적용", "4분기 성과 보상금이 한꺼번에 지급된 데 대한 역기저"),
        ("매출연동비", "음원·공연 정산금과 영상 제작비가 함께 증가", "4분기 연말 정산금이 일시에 반영된 데 대한 역기저"),
        ("외주/인프라비", "서비스 트래픽 증가로 클라우드·서버 사용량 확대", "4분기에 몰린 제작 대행비와 1회성 지출이 빠진 영향"),
        ("마케팅비", "성과형 광고 위주로 예산 효율을 관리", "4분기 연말 할인 행사 비용이 집중된 데 대한 반작용"),
        ("상각비", "신규 데이터센터 설비의 감가상각 시작", "판권 등 무형자산 상각액 증가")]
line(s, 0.77, 4.1, 12.47, 4.1, G1, 0.75)
for i, (lab, a, b) in enumerate(VAR2):
    yy = 4.16 + i * 0.44
    v = CO[lab]
    text(s, 0.77, yy, 1.9, 0.4, P([("▪  ", st("reg", 9.5, K)), (lab, st("bold", 9.5, K))]), anchor="m")
    text(s, 2.67, yy, 1.35, 0.4, [P([("YoY ", st("reg", 7.5, G2)), (sg(yoy(v)), st("bold", 9.5, K, it=True))], a="r", ls=1.25),
                                   P([("QoQ ", st("reg", 7.5, G2)), (sg(qoq(v)), st("bold", 9.5, K, it=True))], a="r", ls=1.25)], anchor="m")
    text(s, 4.3, yy, 8.1, 0.4, [P(rich(f"**(YoY)** {a}", 9.5), ls=1.25), P(rich(f"**(QoQ)** {b}", 9.5), ls=1.25)], anchor="m")
    line(s, 0.77, yy + 0.44, 12.47, yy + 0.44, G3 if i < 4 else G1, 0.75)

# 18 감사합니다 — v3 #10 · 미러 p-15
s = D.slide(L_END, notes(L_END, "마무리 원형(v3 #10). 흰 캔버스 중앙에 40pt 검정 굵은 '감사합니다' 한 줄, 맨 아래 저작권 표기만 둔다. 원본의 우하단 캐릭터 자리는 비워 두며, 필요하면 자사 심벌을 같은 위치(x 11.0–12.4in, y 5.2–6.7in)에 넣는다."))
fill_tf(s.shapes.title.text_frame, P("감사합니다", st("bold", 40, K, spc=-1.0), a="c"))

D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "disclaimer", "contents-table", "revenue-mix-tree", "segment-share-stack", "two-row-chart-metric",
         "two-row-chart-inset", "three-col-small-multiples", "two-table-red-box", "combo-profit", "stack-ratio-line",
         "single-yellow-mau", "quarter-gantt", "esg-image-slots", "appendix-divider", "full-earnings-table",
         "opex-variance-matrix", "closing-thanks"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 9, 10, 12, 18], open(os.path.join(HERE, "_preview.json"), "w"))
