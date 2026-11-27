# -*- coding: utf-8 -*-
"""ppt-neo-brutalism — renewal v5 네이티브 템플릿 (21장).
장르: 크리에이티브 에이전시 캠페인 제안서.
시나리오(가상): 에이전시 '블록파티'가 바삭제과의 쌀과자 브랜드 '오독' 2027 리런치 캠페인 'CHEW LOUD'를 제안한다.
실행: python3 build.py  → template.pptx
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ───────────────────
INK, WHT, YEL, RED, BLU = "0A0A0A", "FFFFFF", "FFE14D", "FF5A36", "2D5BFF"
GRY = "4D4D4D"      # ink 틴트 — 보조 텍스트
YLT = "FFF1A1"      # yellow 틴트 — 표 강조 행

THEME = {
    "name": "Neo Brutalism",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": "3A3A3A", "lt2": YEL, "accent1": RED, "accent2": BLU,
               "accent3": YEL, "accent4": INK, "accent5": "FF9B85", "accent6": "8DA5FF",
               "hlink": BLU, "folHlink": RED},
    "major": "Pretendard Black", "minor": "Pretendard SemiBold",
}

# ── 그리드 ────────────────────────────────────────────────────────────
ML, CW = 0.5, 12.333
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 보더·하드 섀도 (그림자 = 오프셋된 검정 도형, 효과 아님) ───────────────
BL, BM, BS = 3.0, 2.25, 1.5         # 보더 pt: 큰 블록 / 차트·중간 / 작은 요소
SH, SHM, SHS = 0.11, 0.075, 0.05    # 그림자 오프셋 in

# ── 폰트 ──────────────────────────────────────────────────────────────
F_BLK = face("archivo", 900)   # Archivo Black + Pretendard Black
F_XB = face("archivo", 800)    # Archivo ExtraBold + Pretendard ExtraBold
F_SB = face("archivo", 600)    # Archivo SemiBold + Pretendard SemiBold (본문)
F_MD = face("archivo", 500)    # Archivo Medium + Pretendard Medium (각주)
P_BLK = "black"                # Pretendard Black (■□ 같은 기호용)

T_TITLE = S(F_BLK, 30, INK, spc=-1.0)
T_SRC = S(F_MD, 7.5, GRY)
T_SRCB = S(F_XB, 7.5, INK)

SECTIONS = [("01", "PROBLEM"), ("02", "IDEA"), ("03", "PLAN")]

D = Deck(THEME)
D.prs.core_properties.title = "네오브루탈리즘 — 캠페인 제안서 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "01 표지", 1: "02 본문 · 화이트", 2: "03 간지", 5: "04 본문 · 옐로", 6: "05 풀블리드"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
LO = D.layouts


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
bg(D.prs.slide_master, WHT)
for nm, c in (("01 표지", YEL), ("02 본문 · 화이트", WHT), ("03 간지", YEL), ("04 본문 · 옐로", YEL), ("05 풀블리드", WHT)):
    bg(LO[nm], c)
for ph in list(LO["02 본문 · 화이트"].placeholders):
    if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        ph._element.getparent().remove(ph._element)


COV_T = (0.4, 1.02, 9.6, 5.0)                       # 표지 캠페인명 상자
COV_S = (cx(9) + 0.2, 3.62, span(3) - SH - 0.4, 1.9)  # 표지 부제(슬랩 안)
style_placeholder(_ph(LO["01 표지"], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  *COV_T, 200, F_BLK, INK, spc=-7, ls=0.8, prompt="캠페인명")
style_placeholder(_ph(LO["01 표지"], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  *COV_S, 17, F_BLK, INK, ls=1.2, anchor="t", prompt="제안명 — 클라이언트 · 기간 · 예산")
for lname in ("02 본문 · 화이트", "04 본문 · 옐로"):
    style_placeholder(_ph(LO[lname], PP_PLACEHOLDER.TITLE)[0], ML, 0.86, 11.2, 1.12, 30, F_BLK, INK,
                      spc=-0.6, ls=1.08, prompt="결론을 한 문장으로 — 최대 2줄")
DIV_SX, DIV_SY, DIV_SW, DIV_SH = cx(7), 0.95, span(5) - SH, 4.12   # 간지 흰 슬랩
DIV_X, DIV_W = DIV_SX + 0.3, span(5) - SH - 0.6
style_placeholder(_ph(LO["03 간지"], PP_PLACEHOLDER.TITLE)[0], DIV_X, 1.5, DIV_W, 1.36, 34, F_BLK, INK,
                  spc=-1.2, ls=1.05, anchor="b", prompt="섹션 질문")
style_placeholder(_ph(LO["03 간지"], PP_PLACEHOLDER.BODY)[0], DIV_X, 3.0, DIV_W, 0.86, 12, F_SB, INK,
                  ls=1.4, prompt="이 섹션이 답하는 것 1~2문장")

sc = D.scratch()
DOC = "BLOCKPARTY × 바삭제과  /  CHEW LOUD  /  2026.12"


def _pagebox(lname):
    D.move_to_layout(box(sc, CR - 0.5, 7.03, 0.5, 0.27, fill=INK), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.5, 7.085, 0.5, 0.18, S("monob", 8, WHT), align="c"), lname)


for lname in ("02 본문 · 화이트", "04 본문 · 옐로"):
    D.move_to_layout(line(sc, ML, 6.92, CR, 6.92, INK, 2.25), lname)
    D.move_to_layout(text(sc, CR - 0.66 - 4.6, 7.09, 4.6, 0.2, P(DOC, S("mono", 7, INK, spc=0.3), a="r"),
                          wrap=False, check=False), lname)
    _pagebox(lname)
for lname in ("03 간지", "05 풀블리드"):
    _pagebox(lname)
# 표지 — 에이전시 마크, 부제 블록(그림자 포함), 하단 룰
_st = S(F_BLK, 11, WHT, spc=1.6)
D.move_to_layout(box(sc, ML, 0.5, text_fit_w(P("BLOCKPARTY", _st)) + 0.36, 0.34, fill=INK,
                     paras=P("BLOCKPARTY", _st, a="c"), inset=0.02, inset_tb=0, check=False), "01 표지")
D.move_to_layout(line(sc, ML, 6.08, CR, 6.08, INK, 3.0), "01 표지")
# 간지·표지의 슬랩은 거대 숫자·에코 타이포 '위'에 와야 하므로 레이아웃이 아니라 슬라이드에 만든다(아래 divider·cover).


# ── 공용 헬퍼 ─────────────────────────────────────────────────────────
SIMPLE = True   # PowerPoint for Mac PDF 내보내기 안정성: 그룹·z순서 조작을 쓰지 않는다


def group(s, shapes, name=None):
    if SIMPLE:
        return None
    g = s.shapes.add_group_shape(shapes)
    if name:
        g.name = name
    return g


def drop_placeholders(s):
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)


def slab(s, x, y, w, h, fill=WHT, lw=BL, sh=SH, paras=None, anchor="m", inset=0.16, inset_tb=0.08,
         rot=0, name=None, check=True):
    """브루탈 블록 = 오프셋 검정 사각형(하드 섀도) + 검정 보더 평면 블록. [그림자, 본체] 반환."""
    out = []
    if sh:
        out.append(box(s, x + sh, y + sh, w, h, fill=INK, line=INK, lw=lw, rot=rot))
    m = box(s, x, y, w, h, fill=fill, line=INK, lw=lw, paras=paras, anchor=anchor, inset=inset,
            inset_tb=inset_tb, rot=rot, check=check)
    if name:
        m.name = name
    out.append(m)
    return out


def outline_runs(tb, color=INK, w=2.25):
    """텍스트 외곽선(런 a:ln) — 에코 레이어용."""
    for p in tb.text_frame.paragraphs:
        for r in p.runs:
            rPr = r._r.get_or_add_rPr()
            old = rPr.find(qn("a:ln"))
            if old is not None:
                rPr.remove(old)
            ln = etree.Element(qn("a:ln"))
            ln.set("w", str(int(Pt(w))))
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
            etree.SubElement(ln, qn("a:miter")).set("lim", "800000")
            rPr.insert(0, ln)


def echo(s, x, y, w, h, build, layers, step, outline_w=2.25, name="echo"):
    """시그니처 모티프 '오프셋 에코': 같은 글자를 오른쪽 아래로 step씩 밀어 2~3겹 쌓는다.
    build(color) → paras, layers = [(fill, outline|None), ...] 뒤→앞 순서. 맨 앞 레이어가 (x, y)."""
    n = len(layers)
    out = []
    for k, (fill, outl) in enumerate(layers):
        off = (n - 1 - k) * step
        tb = text(s, x + off, y + off, w, h, build(fill), wrap=False, check=False, name=f"{name}-{k+1}")
        if outl:
            outline_runs(tb, outl, outline_w)
        out.append(tb)
    return out


def to_back(s, shapes):
    tree = s.shapes._spTree
    for i, sh in enumerate(shapes):
        el = sh._element
        tree.remove(el)
        tree.insert(2 + i, el)


def to_front(s, shapes):
    tree = s.shapes._spTree
    for sh in shapes:
        el = sh._element
        tree.remove(el)
        tree.append(el)


def dot_grid(s, x0, y0, cols, rows, pitch, d, color=INK, name="dot-grid"):
    dots = [box(s, x0 + c * pitch, y0 + r * pitch, d, d, fill=color, shape="oval")
            for r in range(rows) for c in range(cols)]
    return group(s, dots, name=name)


def wave_bars(s, x0, base, width, n, heights, hmax, gap, fill=WHT, peak=RED, echo_fills=(INK,), step=SHS, lw=BM, name="wave"):
    """소리 파형 막대 + 오프셋 에코(뒤 레이어부터)."""
    bw = (width - gap * (n - 1)) / n
    shapes = []
    for i, hv in enumerate(heights):
        hh = hmax * hv
        xx = x0 + i * (bw + gap)
        ne = len(echo_fills)
        for k, ef in enumerate(echo_fills):
            off = (ne - k) * step
            shapes.append(box(s, xx + off, base - hh + off, bw, hh - off, fill=ef, line=INK, lw=lw))
        shapes.append(box(s, xx, base - hh, bw, hh, fill=peak if hv == 1.0 else fill, line=INK, lw=lw))
    return group(s, shapes, name=name), bw


def tag(s, x, y, label, fill=INK, color=WHT, size=8.5, h=0.27, line_c=None, pad=0.3, right=False, spc=1.4):
    st = S(F_BLK, size, color, spc=spc)
    w = text_fit_w(P(label, st)) + pad
    if right:
        x = x - w
    b = box(s, x, y, w, h, fill=fill, line=line_c, lw=BS, paras=P(label, st, a="c"), inset=0.02, inset_tb=0, check=False)
    return b, w


def sticker(s, x, y, label, fill=YEL, color=INK, rot=-4, size=10, h=0.38):
    st = S(F_BLK, size, color, spc=0.8)
    w = text_fit_w(P(label, st)) + 0.42
    a = box(s, x + SHS + 0.01, y + SHS + 0.01, w, h, fill=INK, line=INK, lw=BM, rot=rot)
    b = box(s, x, y, w, h, fill=fill, line=INK, lw=BM, paras=P(label, st, a="c"), inset=0.03, inset_tb=0,
            rot=rot, check=False)
    group(s, [a, b], name="sticker")
    return w


def tracker(s, active=None, kicker=None, dark=False):
    y, h = 0.42, 0.27
    if kicker:
        tag(s, ML, y, kicker, spc=1.8)
        return
    x = ML
    for i, (n, nm) in enumerate(SECTIONS):
        on = i == active
        lab = f"{n}  {nm}"
        st = S(F_BLK, 8, (INK if on else WHT) if dark else (WHT if on else INK), spc=1.8)
        w = text_fit_w(P(lab, st)) + 0.34
        fc, lc = (WHT, WHT) if dark else (INK, INK)
        box(s, x, y, w, h, fill=fc if on else None, line=lc, lw=BS, paras=P(lab, st, a="c"),
            inset=0.02, inset_tb=0, check=False)
        x += w


def source(s, src):
    paras = []
    for ln in src.split("\n"):
        if ln.startswith("주:") or ln.startswith("출처:"):
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", T_SRCB), (v, T_SRC)], ls=1.2))
        else:
            paras.append(P(ln, T_SRC, ls=1.2))
    text(s, ML, 7.0, 9.9, 0.44, paras)


def body(title, layout="w", active=None, kicker=None, src=None, notes=None):
    lname = "02 본문 · 화이트" if layout == "w" else "04 본문 · 옐로"
    s = D.slide(lname, notes)
    tp = P(title, T_TITLE, ls=1.08)
    fill_tf(s.shapes.title.text_frame, tp)
    _check_fit(tp, 11.2, 1.12, label="title")
    tracker(s, active, kicker)
    if src:
        source(s, src)
    return s


def arrow(s, x1, y1, x2, y2, w=4.5, color=INK, size="med"):
    c = line(s, x1, y1, x2, y2, color, w)
    ln = c.line._get_or_add_ln()
    el = etree.SubElement(ln, qn("a:tailEnd"))
    el.set("type", "triangle")
    el.set("w", size)
    el.set("len", size)
    return c


def block_arrow(s, x, y, w, h, fill=INK):
    a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, E(x), E(y), E(w), E(h))
    a._element.remove(a._element.find(qn("p:style")))
    a.fill.solid()
    a.fill.fore_color.rgb = rgb(fill)
    a.line.fill.background()
    a.adjustments[0] = 0.5
    a.adjustments[1] = 0.62
    return a


def rule(s, x1, x2, y, w=BS):
    return line(s, x1, y, x2, y, INK, w)


# ── 차트 헬퍼 ─────────────────────────────────────────────────────────
def new_chart(s, kind, x, y, w, h, cats, series, PL, size=10):
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals, fmt in series:
        cd.add_series(nm, vals, number_format=fmt)
    gf = s.shapes.add_chart(kind, E(x), E(y), E(w), E(h), cd)
    ch = gf.chart
    chart_base(ch, size, INK, face=F_XB, plot_layout=PL)
    return ch


def badge_labels(ser, fmt, size=10, fill=INK, color=WHT, pos=XL_LABEL_POSITION.OUTSIDE_END, fname="Archivo Black"):
    """계열 수준 값 라벨 = 검정 배지(라벨 도형 채움) + 흰 숫자. 데이터 편집 시 자동 추종."""
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = fmt, False
    if pos is not None:
        dl.position = pos
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)
    dl.font.name = fname
    el = dl._element
    if fill == "none":          # 누적 막대: 채움·위치 지정 없이 기본(가운데) — PowerPoint for Mac에서 ctr+noFill 조합이 렌더를 멈춘다
        return dl
    old = el.find(qn("c:spPr"))
    if old is not None:
        el.remove(old)
    sp = etree.Element(qn("c:spPr"))
    if fill:
        sf = etree.SubElement(sp, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", fill)
    else:
        etree.SubElement(sp, qn("a:noFill"))
    ln = etree.SubElement(sp, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))
    tx = el.find(qn("c:txPr"))
    tx.addprevious(sp)
    return dl


def col_shadows(s, cc, bw, vy, vals, base_y, off=SHM, lw=BM):
    for i, v in enumerate(vals):
        top = vy(v)
        box(s, cc(i) - bw / 2 + off, top + off, bw, base_y - top - off, fill=INK, line=INK, lw=lw, name=f"bar-shadow-{i+1}")


def hbar_shadows(s, cc, bh, vx, vals, base_x, off=SHM, lw=BM):
    for i, v in enumerate(vals):
        right = vx(v)
        box(s, base_x, cc(i) - bh / 2 + off, right - base_x + off, bh, fill=INK, line=INK, lw=lw, name=f"bar-shadow-{i+1}")


def table_shadow(s, x, y, w, h, off=SHM):
    box(s, x + off, y + off, w, h, fill=INK, line=INK, lw=BM, name="table-shadow")


def kv_rows(s, x, y, w, rows, lab_w=0.9, pitch=0.38, lab_size=8.5, val_st=None):
    val_st = val_st or S(F_SB, 11, INK)
    for i, (k, v) in enumerate(rows):
        yy = y + i * pitch
        rule(s, x, x + w, yy, BS)
        text(s, x, yy + 0.1, lab_w, 0.22, P(k, S(F_BLK, lab_size, INK, spc=0.6)), wrap=False, check=False)
        text(s, x + lab_w, yy + 0.08, w - lab_w, 0.26, P(v, val_st), check=False)


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지", notes="[레이아웃 01 표지 — 포스터] 캠페인명(Archivo Black 200pt)은 텍스트 상자 3겹(검정·빨강·검정)으로 된 시그니처 '오프셋 에코'라 바꿀 때 세 상자를 모두 고치세요. 제안명은 흰 부제 슬랩 위 텍스트 상자, 도트 그리드는 원 80개, 회전 스티커는 표지당 1개.")
CT = "CHEW\nLOUD."
ct_st = lambda c: P(CT, S(F_BLK, 200, c, spc=-7), ls=0.8)
drop_placeholders(s)
echo(s, COV_T[0], COV_T[1], COV_T[2], COV_T[3], ct_st, [(INK, None), (RED, None), (INK, None)], step=0.11,
     name="cover-title")
text(s, CR - 5.2, 0.57, 5.2, 0.24, P("CAMPAIGN PROPOSAL  —  NO. BP-2026-118", S("mono", 8, INK, spc=1.0), a="r"),
     wrap=False, check=False)
dot_grid(s, 9.95, 1.0, 10, 8, 0.3, 0.065)
it = slab(s, cx(9), 3.42, span(3) - SH, 2.36, fill=WHT)
it.append(rule(s, COV_S[0], COV_S[0] + COV_S[2], 5.02, BS))
it.append(text(s, COV_S[0], 5.1, COV_S[2], 0.5, [P("12주 · 18억 원", S(F_BLK, 11, INK), ls=1.2),
                                              P("2027.03.01 – 05.23", S("mono", 8, INK, spc=0.4), ls=1.3)], check=False))
group(s, it, name="cover-subtitle-slab")
text(s, *COV_S, [P("오독 2027\n리런치 캠페인 제안", S(F_BLK, 17, INK, spc=-0.4), ls=1.2),
                  P("바삭제과 마케팅본부 경쟁 PT", S(F_SB, 10.5, INK), ls=1.3, sb=5)], name="cover-subtitle")
sticker(s, cx(9) + 0.12, 3.12, "경쟁 PT 제출본", fill=RED, rot=-4)
# 파형 데이터(뒤표지·한 문장 장에서 재사용) — 첫 입 소리 오-독, 두 번의 버스트
wave = [0.16, 0.36, 0.7, 0.44, 0.22, 0.1, 0.34, 1.0, 0.62, 0.3, 0.48, 0.18]
wgap = 0.085
meta = [("PREPARED FOR", "바삭제과 마케팅본부"), ("PREPARED BY", "블록파티 크리에이티브 2팀"),
        ("DATE", "2026년 12월 10일"), ("DOCUMENT", "BP-2026-118 · v1.0")]
for i, (k, v) in enumerate(meta):
    text(s, cx(i * 3), 6.24, span(3), 0.2, P(k, S(F_BLK, 7.5, INK, spc=1.8)), wrap=False, check=False)
    text(s, cx(i * 3), 6.48, span(3), 0.26, P(v, S(F_SB, 11, INK)), check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 계단식 블록
# ════════════════════════════════════════════════════════════════════
s = body("오늘 답할 질문은 세 개다", layout="y", kicker="CONTENTS",
         notes="[레이아웃 04 본문 · 옐로 — 목차] 섹션 블록은 한 열(1.044in)씩 오른쪽으로 계단처럼 밀어 배치합니다. 아이디어 섹션처럼 제안의 심장인 섹션 하나만 빨강, 나머지는 흰색. 블록을 옮길 때는 그림자·본체·글자를 함께 선택하고, 쪽 번호는 실제 간지 번호와 맞추세요.")
ag = [("01", "PROBLEM", "오독은 왜 조용해졌나", "20대 인지도 9% · 6년 매출 −12.5% · 포지셔닝 · 20대가 과자를 고르는 방식", "04", WHT),
      ("02", "IDEA", "무엇을 들려줄 것인가", "빅 아이디어 CHEW LOUD · 크리에이티브 루트 3안 · 키 비주얼 · 참여 루프", "09", RED),
      ("03", "PLAN", "12주, 어떻게 키우나", "타임라인 · 미디어 믹스 · KPI · 예산 18억 원 · 전담 팀 15명", "14", WHT)]
RH, RG = 1.12, 0.26
for i, (n, en, q, d, pg, fill) in enumerate(ag):
    x, y, w = cx(i), 2.2 + i * (RH + RG), span(9) - SH
    it = slab(s, x, y, w, RH, fill=fill)
    it.append(box(s, x, y, 1.12, RH, fill=INK, line=INK, lw=BL, paras=P(n, S(F_BLK, 34, WHT, spc=-1), a="c"),
                  inset=0, inset_tb=0, check=False))
    it.append(text(s, x + 1.4, y + 0.16, 3, 0.2, P(en, S(F_BLK, 8, INK, spc=1.2)), wrap=False, check=False))
    it.append(text(s, x + 1.4, y + 0.36, w - 2.7, 0.4, P(q, S(F_BLK, 21, INK, spc=-0.4)), check=False))
    it.append(text(s, x + 1.4, y + 0.78, w - 2.7, 0.24, P(d, S(F_SB, 9.5, INK))))
    it.append(text(s, x + w - 1.25, y + 0.38, 1.05, 0.4, P("p." + pg, S(F_BLK, 18, INK), a="r"), wrap=False, check=False))
    group(s, it, name=f"agenda-{n}")
sticker(s, cx(9) + 0.45, 2.42, "결정 요청은 p.20", fill=WHT, rot=3)

# ════════════════════════════════════════════════════════════════════
# 03 브리프 재정의
# ════════════════════════════════════════════════════════════════════
s = body("“사게 해 달라”는 브리프를 “들려주게 하자”로 바꿨다", kicker="THE BRIEF",
         src="주: 20대 = 만 19–29세. 38%는 숏폼 간식 ASMR 시청 경험자(n=852) 중 같은 간식을 산 비율\n출처: 바삭제과 RFP(2026.11.02), 블록파티 20대 간식 인식 조사(2026.10)",
         notes="[레이아웃 02 본문 · 화이트 — 브리프 재정의] 왼쪽은 클라이언트가 준 질문(흰 블록), 오른쪽은 에이전시가 바꾼 질문(빨강 블록)으로 0.4in 낮춰 비대칭으로 둡니다. 하단 노랑 띠는 성공 기준 3개 — KPI 쪽(p.17)과 숫자가 같아야 합니다.")
lw_ = span(5) - SH
it = slab(s, ML, 2.2, lw_, 3.15, fill=WHT)
it.append(tag(s, ML + 0.26, 2.46, "바삭제과의 브리프")[0])
it.append(text(s, ML + 0.26, 2.9, lw_ - 0.52, 1.05, P("20대가 오독을\n사게 해 달라.", S(F_BLK, 27, INK, spc=-0.5), ls=1.12)))
group(s, it, name="brief-client")
kv_rows(s, ML + 0.26, 4.1, lw_ - 0.52, [("예산", "18억 원 (VAT 별도)"), ("기간", "2027.03.01 – 05.23 · 12주"),
                                         ("목표", "20대 매출 비중 14% → 20%")], lab_w=0.75)
block_arrow(s, 5.74, 3.62, 0.82, 0.66)
rx, rw = cx(6), span(6) - SH
it = slab(s, rx, 2.6, rw, 3.15, fill=RED)
it.append(tag(s, rx + 0.26, 2.86, "블록파티가 바꾼 질문")[0])
it.append(text(s, rx + 0.26, 3.3, rw - 0.52, 1.1, P("20대가 오독을\n들려주게 하자.", S(F_BLK, 29, INK, spc=-0.5), ls=1.12)))
it.append(text(s, rx + 0.26, 4.5, rw - 0.52, 1.0,
               P("사는 이유보다 올리는 이유가 먼저다. 숏폼에서 간식 ASMR을 본 20대의 38%가 같은 과자를 샀다(p.08). 소리를 퍼뜨리면 구매는 뒤따른다.",
                 S(F_SB, 11.5, INK), ls=1.42)))
group(s, it, name="brief-agency")
it = slab(s, ML, 6.08, CW - SH, 0.58, fill=YEL, sh=SHM)
it.append(tag(s, ML + 0.2, 6.235, "성공의 기준")[0])
kp = [("20대 비보조 인지도", "9% → 25%"), ("챌린지 영상", "4.2만 건"), ("20대 매출 비중", "14% → 20%")]
for k, (a, b) in enumerate(kp):
    xx = 2.25 + k * 3.55
    if k:
        it.append(line(s, xx - 0.28, 6.2, xx - 0.28, 6.54, INK, 2.25))
    it.append(text(s, xx, 6.22, 3.2, 0.3, P([(a + "  ", S(F_SB, 11, INK)), (b, S(F_BLK, 14, INK))]), wrap=False, check=False))
group(s, it, name="success-criteria")

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════


DIV_LAYERS = {YEL: [(RED, None), (INK, None)],
              BLU: [(YEL, None), (INK, None)],
              RED: [(YEL, None), (INK, None)]}


def divider(num, en, title, summary, pages, bgc, stick, notes):
    """포스터형 간지(단순판): 거대 번호(오프셋 에코 2겹, 바닥 띠에 잠김) + 영문 단어 + 흰 슬랩."""
    s = D.slide("03 간지", notes)
    if bgc != YEL:
        bg(s, bgc)
    echo(s, 0.24, 2.88, 8.2, 4.3, lambda c: P(num, S(F_BLK, 380, c, spc=-10), ls=0.9), DIV_LAYERS[bgc],
         step=0.14, name="div-number")
    # 바닥 띠 — 번호 아랫부분을 배경색 면으로 덮고 3pt 룰을 그어 '바닥에 잠긴' 크롭을 만든다(글자는 슬라이드 안에 둔다)
    box(s, 0, 6.55, 8.75, 0.95, fill=bgc, name="div-floor")
    line(s, 0, 6.55, 8.75, 6.55, INK, BL)
    text(s, ML, 0.86, 7.0, 1.1, P(en, S(F_BLK, 66, INK, spc=5), ls=1.0), wrap=False, check=False, name="div-word")
    text(s, ML + 0.04, 1.98, 6.0, 0.24, P(f"PART {num} / 03  —  CHEW LOUD 2027", S("mono", 9, INK, spc=1.2)), wrap=False, check=False)
    it = slab(s, DIV_SX, DIV_SY, DIV_SW, DIV_SH, fill=WHT)
    it.append(tag(s, DIV_X, DIV_SY + 0.3, f"SECTION {num}", spc=2.2)[0])
    it.append(rule(s, DIV_X, DIV_X + DIV_W, 4.0, BM))
    rows = 3 if len(pages) > 4 else 2
    for k, (pg, lab) in enumerate(pages):
        col, row = k // rows, k % rows
        x, y = DIV_X + col * 2.18, 4.13 + row * 0.3
        it.append(box(s, x, y, 0.4, 0.23, fill=INK, paras=P(pg, S(F_BLK, 8.5, WHT), a="c"), inset=0, inset_tb=0, check=False))
        it.append(text(s, x + 0.5, y + 0.01, 1.66, 0.22, P(lab, S(F_XB, 9.5, INK)), wrap=False, check=False))
    group(s, it, name="divider-slab")
    drop_placeholders(s)
    text(s, DIV_X, 1.5, DIV_W, 1.36, P(title, S(F_BLK, 34, INK, spc=-1.2), ls=1.05), anchor="b", name="div-title")
    text(s, DIV_X, 3.0, DIV_W, 0.86, P(summary, S(F_SB, 12, INK), ls=1.4), name="div-summary")
    sticker(s, DIV_SX + DIV_SW - 1.25, DIV_SY - 0.24, stick, fill=RED if bgc == YEL else YEL, rot=4)
    return s


# ════════════════════════════════════════════════════════════════════
# 04 간지 01
# ════════════════════════════════════════════════════════════════════
divider("01", "PROBLEM", "오독은 왜 조용해졌나", "보여주면 아는 브랜드가 왜 먼저 떠오르지 않는지, 네 장의 근거로 확인한다.",
        [("05", "9%의 함정"), ("06", "시장과 거꾸로 간 6년"), ("07", "비어 있는 자리"), ("08", "듣고 사는 20대")],
        YEL, "4 PAGES",
        "[레이아웃 03 간지 — 포스터] 섹션 질문·요약은 흰 슬랩 위 텍스트 상자입니다(에코·슬랩 위에 오도록 플레이스홀더 대신 사용). 거대 번호는 시그니처 '오프셋 에코' — 같은 숫자 텍스트 상자 2개(원색 / 검정)를 0.14in 밀어 쌓았으니 번호를 바꿀 때 두 상자를 모두 고치세요. 배경은 섹션마다 노랑→파랑→빨강으로 돌리고 뒤 레이어 색만 바꿉니다.")

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 + 근거 막대
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 풀블리드", notes="[레이아웃 05 풀블리드 — 큰 숫자 쇼피스] 왼쪽 빨강 면은 슬라이드 밖까지 이어지는 풀블리드 도형, 오른쪽 경계의 검정 띠가 하드 섀도입니다. 숫자 '9'(400pt)와 '%'(170pt)는 크기를 대비시키고 흰 에코 1겹을 뒤에 깝니다. 오른쪽 막대는 네이티브 차트(값 라벨 검정 배지 자동), 막대 그림자는 도형이라 값을 바꾸면 높이를 맞추세요.")
PW_ = 7.35
box(s, 0, 0, PW_, 7.5, fill=RED, name="panel-bleed")
box(s, PW_, 0, SH, 7.5, fill=INK, name="panel-shadow")
line(s, PW_, 0, PW_, 7.5, INK, BL)
tracker(s, 0)
text(s, ML, 0.86, PW_ - 0.9, 1.12, P("보여주면 아는데,\n먼저 떠올리지는 않는다", T_TITLE, ls=1.08))
nine = lambda c: P([("9", S(F_BLK, 400, c, spc=-10)), ("%", S(F_BLK, 170, c, spc=-4))], ls=0.86)
echo(s, 0.36, 1.96, 7.0, 5.3, nine, [(WHT, None), (INK, None)], step=0.13, name="big-number")
text(s, 4.12, 3.92, 3.0, 0.42, [P("20대 비보조 인지도", S(F_BLK, 9, INK, spc=0.6), ls=1.2),
                                P("만 19–29세 · n=1,200 · 2026.10", S("mono", 8, INK), ls=1.25)], check=False)
text(s, ML, 6.62, PW_ - 0.9, 0.3, P("쌀과자 하면 오독을 먼저 떠올린 20대는 열 명 중 한 명이 안 된다.", S(F_XB, 11, INK)), check=False)
gx, gw = 7.95, CR - 7.95
text(s, gx, 0.48, gw, 0.2, P("BRAND RECALL  /  AGE 19–29", S(F_BLK, 8, INK, spc=2.4)), wrap=False, check=False)
text(s, gx, 0.86, gw, 0.3, P([("20대 비보조 인지도", S(F_XB, 13, INK)), ("   브랜드별, %", S(F_SB, 10, GRY))]), wrap=False, check=False)
rule(s, gx, CR, 1.32, BL)
aw = [("크런칩", 34), ("쌀로칩", 27), ("톡톡미", 19), ("오독", 9)]
CX, CY, CWd, CH = gx, 1.5, gw, 3.95
PL, VMAX, GAP = (0.02, 0.12, 0.96, 0.76), 40, 75
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 4, GAP, VMAX)
col_shadows(s, cc, bw_, vy, [v for _, v in aw], PY + PH)
ch = new_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, CX, CY, CWd, CH, [a for a, _ in aw], [("비보조 인지도", [v for _, v in aw], '0')], PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 11, line=INK, lw=3, face=F_XB)
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, BLU, line=INK, lw=BM)
fill_of(ser.points[3].format, RED, line=INK, lw=BM)
badge_labels(ser, '0"%"', size=11)
chart_fonts(ch, ea="Pretendard ExtraBold", latin="Archivo ExtraBold")
rule(s, gx, CR, 5.72, BS)
text(s, gx, 5.8, 1.6, 0.8, P([("63", S(F_BLK, 44, INK, spc=-1.5)), ("%", S(F_BLK, 18, INK))]), wrap=False, check=False)
text(s, gx + 1.62, 5.92, gw - 1.62, 0.66, [P("보조 인지도", S(F_BLK, 9, INK, spc=0.6), ls=1.2),
                                          P("로고를 보여주면 안다. 떠올리지 않을 뿐이다.", S(F_SB, 10.5, INK), ls=1.3)], check=False)
line(s, gx, 6.92, CR, 6.92, INK, 2.25)
text(s, gx, 7.0, gw - 0.6, 0.44, [P([("주:", T_SRCB), (" 비보조 = ‘쌀과자 하면 떠오르는 브랜드’ 자유 응답, 보조 = 로고 제시 후 ‘안다’", T_SRC)], ls=1.2),
                                  P([("출처:", T_SRCB), (" 블록파티 20대 간식 인식 조사(2026.10.08–10.19, 온라인)", T_SRC)], ls=1.2)])

# ════════════════════════════════════════════════════════════════════
# 06 히어로 차트 — 지수 라인 (다크)
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 풀블리드", notes="[레이아웃 05 풀블리드 — 히어로 차트, 다크] 슬라이드 폭 전체를 쓰는 네이티브 라인 차트(5pt, 사각 마커). 검정 배경에서는 보더·마커 테두리를 흰색으로 뒤집고, 강조 계열 빨강·주석 노랑 두 색만 더합니다. 끝 라벨·100 기준선·격차 브래킷·점유율 주석은 도형이라 값을 바꾸면 위치를 옮기세요.")
bg(s, INK)
tracker(s, 0, dark=True)
text(s, ML, 0.86, 11.2, 1.12, P("시장이 20.7% 크는 동안 오독은 12.5% 줄었다", S(F_BLK, 30, WHT, spc=-1.0), ls=1.08))
yrs = ["2019", "2020", "2021", "2022", "2023", "2024", "2025"]
mkt = [100, 103.1, 106.1, 109.6, 113.0, 116.9, 120.7]
odk = [100, 98.5, 96.0, 94.5, 92.5, 90.5, 87.5]
CX, CY, CWd, CH = ML, 1.95, CW, 4.78
PL, LMIN, LMAX = (0.0, 0.06, 0.83, 0.8), 75, 128
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X0 + W0 / 7 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - (v - LMIN) / (LMAX - LMIN))
line(s, X0, py_(100), X0 + W0 + 0.1, py_(100), WHT, 1.0, dash="dash")
text(s, X0 + W0 + 0.18, py_(100) - 0.1, 1.4, 0.2, P("2019 = 100", S("mono", 8, WHT)), wrap=False, check=False)
ch = new_chart(s, XL_CHART_TYPE.LINE, CX, CY, CWd, CH, yrs, [("쌀과자 시장", mkt, '0.0'), ("오독", odk, '0.0')], PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = LMAX, LMIN
axis_style(ch.category_axis, WHT, 12, line=None, face=F_XB)
for k, (col, mfill) in enumerate(((WHT, INK), (RED, RED))):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(5)
    sr.marker.style = XL_MARKER_STYLE.SQUARE
    sr.marker.size = 12
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.rgb = rgb(mfill)
    sr.marker.format.line.color.rgb = rgb(WHT)
    sr.marker.format.line.width = Pt(2.25)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, ea="Pretendard ExtraBold", latin="Archivo ExtraBold")
ex = px_(6) + 0.3
box(s, ex, py_(120.7) - 0.17, 1.32, 0.34, fill=WHT, paras=P("시장 120.7", S(F_BLK, 10.5, INK), a="c"), inset=0, inset_tb=0, check=False)
box(s, ex, py_(87.5) - 0.17, 1.32, 0.34, fill=RED, line=WHT, lw=BS, paras=P("오독 87.5", S(F_BLK, 10.5, INK), a="c"), inset=0, inset_tb=0, check=False)
gxb = px_(6)
for yy in (py_(120.7) + 0.22, py_(87.5) - 0.22):
    line(s, gxb - 0.12, yy, gxb + 0.12, yy, YEL, 3.0)
line(s, gxb, py_(120.7) + 0.22, gxb, py_(87.5) - 0.22, YEL, 3.0)
gy = (py_(120.7) + py_(87.5)) / 2
text(s, gxb - 3.6, py_(100) - 0.9, 3.35, 0.8, P([("2025 격차  ", S(F_XB, 10, WHT)), ("33.2", S(F_BLK, 54, YEL, spc=-2)), ("p", S(F_BLK, 22, YEL))], a="r"),
     wrap=False, check=False)
text(s, ML, 2.12, 5.4, 0.2, P("MARKET SHARE  /  2019 → 2025", S(F_BLK, 8, WHT, spc=2.4)), wrap=False, check=False)
text(s, ML, 2.36, 6.0, 0.8, P([("17.4", S(F_BLK, 44, WHT, spc=-1.5)), ("%", S(F_BLK, 18, WHT)), ("   →   ", S(F_BLK, 20, WHT)),
                                ("12.6", S(F_BLK, 44, RED, spc=-1.5)), ("%", S(F_BLK, 18, RED))]), wrap=False, check=False)
text(s, ML, 3.16, 6.0, 0.24, P([("시장 +540억 원", S(F_XB, 11, WHT)), ("   ·   ", S(F_SB, 11, WHT)), ("오독 −57억 원", S(F_XB, 11, RED)),
                                ("   ·   매출의 62%가 40대 이상", S(F_SB, 11, WHT))]), wrap=False, check=False)
line(s, ML, 6.92, CR, 6.92, WHT, 2.25)
text(s, ML, 7.0, 9.9, 0.44, [P([("주:", S(F_XB, 7.5, WHT)), (" 매출 지수(2019년 = 100), 출고가 기준. 시장 = 국내 쌀과자 소매 판매액 2,610억 → 3,150억 원, 오독 455억 → 398억 원", S(F_MD, 7.5, WHT))], ls=1.2),
                             P([("출처:", S(F_XB, 7.5, WHT)), (" 바삭제과 영업실적, 스낵인덱스(가상) 2025 연간 보고서", S(F_MD, 7.5, WHT))], ls=1.2)])

# ════════════════════════════════════════════════════════════════════
# 07 포지셔닝 2×2
# ════════════════════════════════════════════════════════════════════
s = body("‘가장 시끄러운 과자’ 자리는 아직 비어 있다", active=0,
         src="주: 만 19–29세 n=1,200이 브랜드별로 ‘조용한–시끄러운’, ‘옛날 과자–요즘 과자’를 10점 척도로 평가한 평균. 점 옆 숫자 = 시끄러움 / 요즘다움\n출처: 블록파티 20대 간식 인식 조사(2026.10)",
         notes="[레이아웃 02 본문 · 화이트 — 2×2 포지셔닝] 목표 사분면 하나만 노랑, 나머지는 흰색. 십자 축 4.5pt, 축 이름은 네 끝의 검정 배지. 점은 0.26in 사각형(보더+하드 섀도), 현재 자사는 검정, 목표는 빨강 0.4in. 점 좌표 = 축 시작 + 점수/10 × 4.25in.")
MX, MY, MS = 1.12, 2.32, 4.25
slab(s, MX, MY, MS, MS, fill=WHT)
box(s, MX + MS / 2, MY, MS / 2, MS / 2, fill=YEL)
line(s, MX + MS / 2, MY, MX + MS / 2, MY + MS, INK, 4.5)
line(s, MX, MY + MS / 2, MX + MS, MY + MS / 2, INK, 4.5)
box(s, MX, MY, MS, MS, line=INK, lw=BL)
for lab, x, y, al in (("조용한 신상", MX + 0.14, MY + 0.12, "l"), ("비어 있는 자리", MX + MS - 2.14, MY + 0.12, "r"),
                      ("추억 속 과자", MX + 0.14, MY + MS - 0.32, "l"), ("요란한 옛날 과자", MX + MS - 2.14, MY + MS - 0.32, "r")):
    text(s, x, y, 2.0, 0.2, P(lab, S(F_BLK, 8.5, INK), a=al), wrap=False, check=False)
for lab, (ax, ay) in (("요즘 과자", (MX + MS / 2, MY)), ("옛날 과자", (MX + MS / 2, MY + MS)),
                      ("조용한", (MX, MY + MS / 2)), ("시끄러운", (MX + MS, MY + MS / 2))):
    st = S(F_BLK, 8.5, WHT, spc=0.9)
    w = text_fit_w(P(lab, st)) + 0.26
    box(s, ax - w / 2, ay - 0.135, w, 0.27, fill=INK, paras=P(lab, st, a="c"), inset=0.02, inset_tb=0, check=False)
pts = [("크런칩", 6.2, 7.2, WHT, "r"), ("쌀로칩", 5.6, 3.6, WHT, "r"), ("톡톡미", 2.6, 6.8, WHT, "r"),
       ("오독 2026", 2.0, 2.2, INK, "r")]
P_ = lambda sx, sy: (MX + sx / 10 * MS, MY + (1 - sy / 10) * MS)
o0, o1 = P_(2.0, 2.2), P_(8.8, 8.6)
arrow(s, o0[0] + 0.2, o0[1] - 0.2, o1[0] - 0.3, o1[1] + 0.3, w=3.0, size="med")
for nm, sx, sy, f, side in pts:
    x, y = P_(sx, sy)
    d = 0.26
    box(s, x - d / 2 + SHS, y - d / 2 + SHS, d, d, fill=INK, line=INK, lw=BM)
    box(s, x - d / 2, y - d / 2, d, d, fill=f, line=INK, lw=BM)
    text(s, x + 0.22, y - 0.2, 1.4, 0.4, [P(nm, S(F_XB, 9.5, INK), ls=1.05), P(f"{sx:.1f} / {sy:.1f}", S("mono", 7.5, INK), ls=1.05)], check=False)
x, y = o1
d = 0.4
box(s, x - d / 2 + SHS, y - d / 2 + SHS, d, d, fill=INK, line=INK, lw=BM)
box(s, x - d / 2, y - d / 2, d, d, fill=RED, line=INK, lw=BM)
text(s, x - 1.75, y - 0.12, 1.5, 0.42, [P("오독 2027 목표", S(F_BLK, 10, INK), a="r", ls=1.05), P("8.8 / 8.6", S("mono", 7.5, INK), a="r", ls=1.05)], check=False)
rx, rw = cx(6), span(6)
items = [("크런칩이 가장 가깝지만 ‘소리’를 쓰지 않는다", "크런칩의 20대 연상어 1위는 ‘얇다’(31%)다. 소리와 관련된 연상은 4%에 그친다."),
         ("오독은 이름이 곧 소리다", "‘오독오독’은 단단한 것을 씹는 소리를 뜻하는 의성어다. 1994년부터 포장지 위에 있었지만 한 번도 캠페인에 쓰지 않았다."),
         ("12주 목표 — 왼쪽 아래에서 오른쪽 위 끝으로", "시끄러움 2.0 → 8.8, 요즘다움 2.2 → 8.6. 사후 조사(2027.06)에서 같은 문항으로 다시 잰다.")]
yy = 2.32
rule(s, rx, rx + rw, yy, BL)
for i, (h, d_) in enumerate(items):
    text(s, rx, yy + 0.18, 0.5, 0.3, P(f"0{i+1}", S(F_BLK, 13, RED if i == 2 else INK)), wrap=False, check=False)
    text(s, rx + 0.55, yy + 0.16, rw - 0.55, 0.34, P(h, S(F_BLK, 15, INK, spc=-0.3)), check=False)
    dh = _check_fit(P(d_, S(F_SB, 10.5, INK), ls=1.4), rw - 0.55, 5) / 72
    text(s, rx + 0.55, yy + 0.58, rw - 0.55, dh + 0.04, P(d_, S(F_SB, 10.5, INK), ls=1.4))
    yy += 0.58 + dh + 0.3
    rule(s, rx, rx + rw, yy, BS if i < 2 else BL)

# ════════════════════════════════════════════════════════════════════
# 08 설문 가로 막대 + 인용
# ════════════════════════════════════════════════════════════════════
s = body("20대는 먹기 전에 듣는다. 간식 ASMR을 본 38%가 같은 과자를 샀다", active=0,
         src="주: 숏폼 간식 ASMR 시청 경험자 기준(n=852), 복수 응답. 시청 경험률 71% = 852 ÷ 1,200\n출처: 블록파티 20대 간식 인식 조사, FGI 4그룹(그룹당 6명, 2026.10)",
         notes="[레이아웃 02 본문 · 화이트 — 설문 막대 + 인용] 가로 막대는 네이티브 차트(내림차순, 위가 1위). 결론과 직결된 항목 하나만 빨강, ‘아무것도 안 함’ 같은 잔여 항목은 흰색. 오른쪽 검정 블록은 모수 수치, 인용은 FGI 원문을 한두 문장으로 줄여 연령·직업·출처를 붙입니다.")
text(s, ML, 2.2, span(7), 0.28, P([("숏폼 간식 ASMR을 본 뒤 한 행동", S(F_XB, 12, INK)), ("   복수 응답, %", S(F_SB, 10, GRY))]), wrap=False, check=False)
box(s, ML + span(7) - 0.75, 2.2, 0.75, 0.26, line=INK, lw=BS, paras=P("n=852", S(F_BLK, 8, INK), a="c"), inset=0, inset_tb=0, check=False)
sv = [("영상 속 간식을 검색했다", 58), ("친구에게 영상을 공유했다", 46), ("같은 간식을 샀다", 38), ("따라 찍어 올렸다", 21), ("아무것도 하지 않았다", 17)]
CX, CY, CWd, CH = ML, 2.62, span(7), 3.98
PL, VMAX, GAP = (0.35, 0.02, 0.57, 0.96), 70, 62
cc, bh_, vx, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 5, GAP, VMAX, horizontal=True)
hbar_shadows(s, cc, bh_, vx, [v for _, v in sv], PX)
ch = new_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, CX, CY, CWd, CH, [a for a, _ in sv], [("응답 비율", [v for _, v in sv], '0')], PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 10.5, line=INK, lw=3, face=F_XB)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, BLU, line=INK, lw=BM)
fill_of(ser.points[2].format, RED, line=INK, lw=BM)
fill_of(ser.points[4].format, WHT, line=INK, lw=BM)
badge_labels(ser, '0"%"', size=10.5)
chart_fonts(ch, ea="Pretendard ExtraBold", latin="Archivo ExtraBold")
qx = cx(7) + 0.2
qw = CR - qx
box(s, qx, 2.2, qw, 1.5, fill=INK)
text(s, qx + 0.22, 2.26, 1.8, 0.95, P([("71", S(F_BLK, 56, WHT, spc=-2)), ("%", S(F_BLK, 22, WHT))]), wrap=False, check=False)
text(s, qx + 2.0, 2.42, qw - 2.2, 1.1, P("만 19–29세 1,200명 중 852명이 숏폼에서 간식 ASMR을 본 적 있다.", S(F_SB, 10.5, WHT), ls=1.4))
it = slab(s, qx, 3.98, qw - SH, 2.62, fill=WHT)
it.append(text(s, qx + 0.2, 3.92, 0.8, 0.9, P("“", S(F_BLK, 66, RED)), wrap=False, check=False))
it.append(text(s, qx + 0.3, 4.62, qw - SH - 0.6, 0.8, P("바삭한 소리 나는 영상을 보면 그냥 사요. 맛은 그다음이에요.", S(F_BLK, 16, INK, spc=-0.3), ls=1.3)))
it.append(text(s, qx + 0.3, 5.48, qw - SH - 0.6, 0.22, P("— 24세 대학생, FGI 2그룹 · 2026.10", S(F_SB, 9.5, INK)), check=False))
it.append(rule(s, qx + 0.3, qx + qw - SH - 0.3, 5.86, BS))
it.append(text(s, qx + 0.3, 5.96, qw - SH - 0.6, 0.5, P("FGI 4그룹 중 3그룹에서 ‘소리’가 구매 이유로 맛보다 먼저 나왔다.", S(F_SB, 9.5, INK), ls=1.35)))
group(s, it, name="quote")

# ════════════════════════════════════════════════════════════════════
# 09 간지 02
# ════════════════════════════════════════════════════════════════════
divider("02", "IDEA", "무엇을 들려줄 것인가", "빅 아이디어 한 문장과, 그 문장을 20대가 직접 퍼뜨리게 만드는 장치를 보여 준다.",
        [("10", "빅 아이디어"), ("11", "크리에이티브 루트 3안"), ("12", "키 비주얼"), ("13", "참여 루프")],
        BLU, "4 PAGES",
        "[레이아웃 03 간지 — 파랑 배경] 같은 간지에 슬라이드 배경만 파랑 #2D5BFF로 바꾸고, 에코 가운데 레이어와 스티커를 노랑으로 바꿨습니다. 영문 단어(IDEA)는 자간 +5pt 검정 66pt입니다.")

# ════════════════════════════════════════════════════════════════════
# 10 빅 아이디어 — 한 문장
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 풀블리드", notes="[레이아웃 05 풀블리드 — 한 문장 쇼피스] 빨강 배경 위 Pretendard Black 92pt 두 줄, 뒤에 흰 에코 1겹(0.09in). 문장을 바꾸면 에코 상자도 같은 글자로 고치고, 한 줄은 아홉 글자 안팎으로 끊으세요. 오른쪽 아래 파형은 표지·뒤표지와 같은 데이터의 변주입니다.")
bg(s, RED)
tag(s, ML, 0.55, "02  IDEA  —  THE BIG IDEA", spc=2.2)
stmt = lambda c: P("조용히 먹을 거면,\n다른 과자 드세요.", S(F_BLK, 92, c, spc=-3), ls=1.0)
echo(s, ML, 1.42, 12.0, 3.3, stmt, [(WHT, None), (INK, None)], step=0.09, name="statement")
sticker(s, 9.35, 1.62, "CHEW LOUD", fill=YEL, rot=-5, size=20, h=0.68)
rule(s, ML, cx(8) - 0.3, 4.96, BL)
text(s, ML, 5.1, 7.9, 0.3, P([("CHEW LOUD", S(F_BLK, 12, INK, spc=2.4)), ("     캠페인 슬로건 — 모든 접점의 마지막 문장", S(F_SB, 10.5, INK))]), wrap=False, check=False)
text(s, ML, 5.56, 7.9, 0.95, [P("오독은 이름부터 소리다. 1994년 출시 때부터 ‘오독오독’이었다.", S(F_XB, 14, INK), ls=1.4),
                              P("우리는 그 소리를 줄이지 않고, 20대가 직접 키우게 만든다.", S(F_XB, 14, INK), ls=1.4)])
wave_bars(s, cx(8) + 0.1, 6.55, CR - cx(8) - 0.1, 12, wave, 1.45, wgap, fill=WHT, peak=YEL, echo_fills=(INK,), step=SHS, name="statement-wave")
line(s, cx(8), 6.55, CR, 6.55, INK, 3.0)
text(s, cx(8) + 0.1, 6.62, 3.6, 0.2, P("첫 입 78 dB  ·  입에서 5cm", S("mono", 8, INK, spc=0.6)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 11 크리에이티브 루트 3안
# ════════════════════════════════════════════════════════════════════
s = body("세 갈래를 검토했다. 참여가 쌓이는 ‘오독 데시벨’을 추천한다", layout="y", active=1,
         src="주: 예상 UGC = 12주 누적 업로드 영상 수, 파일럿 참여율과 크리에이터 40명 도달 기준 추정. 난이도 = 제작·개발 일정 위험 5단계\n출처: 블록파티 크리에이티브 2팀 내부 평가(2026.11)",
         notes="[레이아웃 04 본문 · 옐로 — 루트 비교] 추천안만 6열 폭·빨강·0.4in 위로 올리고, 대안 2개는 3열 폭·흰색. 행 위치(y 3.62부터 0.59in 간격)는 세 블록이 같아야 가로로 비교됩니다. 난이도 칸의 ■□는 Pretendard 기호이므로 개수만 바꾸세요.")
routes = [
    ("A", "오독 데시벨", "씹는 소리를 재고, 그 숫자로 겨룬다", RED, ML, span(6) - SH, 2.15,
     ["데시벨 측정 필터 + 매주 갱신 랭킹", "첫 입 소리를 찍어 #오독데시벨로 올린다", "4.2만 건", "■■■□□  중간", "필터 개발 8주 — 12.21 착수 필요"]),
    ("B", "1994 리믹스", "30년 된 CM송을 다시 튼다", WHT, cx(6), span(3) - SH, 2.55,
     ["1994 CM송 리믹스 음원", "음원 깔고 먹방 업로드", "0.9만 건", "■■□□□  낮음", "원곡 저작권 재협의"]),
    ("C", "정숙 구역", "조용한 곳에서 금지한다", WHT, cx(9), span(3) - SH, 2.55,
     ["‘오독 금지’ 역발상 OOH", "금지 포스터 앞 인증샷", "0.4만 건", "■■■□□  중간", "공공장소 민원 가능성"]),
]
labels = ["핵심 장치", "참여 방식", "예상 UGC", "제작 난이도", "리스크"]
ROW0, RP = 3.62, 0.59
for key, nm, concept, fill, x, w, y, vals in routes:
    big = key == "A"
    it = slab(s, x, y, w, 6.6 - y, fill=fill)
    it.append(tag(s, x + 0.22, y + 0.22, f"ROUTE {key}")[0])
    if big:
        it.append(text(s, x + 0.22, y + 0.56, w - 0.44, 0.48, P(nm, S(F_BLK, 26, INK, spc=-0.6)), check=False))
        it.append(text(s, x + 0.22, y + 1.06, w - 0.44, 0.28, P(concept, S(F_SB, 11, INK)), check=False))
    else:
        it.append(text(s, x + 0.2, y + 0.52, w - 0.4, 0.34, P(nm, S(F_BLK, 17, INK, spc=-0.4)), check=False))
        it.append(text(s, x + 0.2, y + 0.84, w - 0.4, 0.22, P(concept, S(F_SB, 9.5, INK)), check=False))
    for r, (lab, v) in enumerate(zip(labels, vals)):
        yy = ROW0 + r * RP
        it.append(rule(s, x + 0.2, x + w - 0.2, yy, BS))
        it.append(text(s, x + 0.2, yy + 0.07, w - 0.4, 0.18, P(lab, S(F_BLK, 7.5, INK, spc=0.6)), wrap=False, check=False))
        if lab == "예상 UGC":
            st = S(F_BLK, 15 if big else 12.5, INK)
        elif lab == "제작 난이도":
            st = S(P_BLK, 11 if big else 10, INK, spc=1)
        else:
            st = S(F_SB, 11 if big else 9.5, INK)
        it.append(text(s, x + 0.2, yy + 0.25, w - 0.4, 0.3, P(v, st), check=True))
    group(s, it, name=f"route-{key}")
sticker(s, ML + span(6) - 2.05, 1.95, "추천 — OUR PICK", fill=WHT, rot=4)

# ════════════════════════════════════════════════════════════════════
# 12 키 비주얼 시안 — 네이티브 도형 목업
# ════════════════════════════════════════════════════════════════════
s = body("포스터·숏폼·패키지, 세 접점이 같은 문장으로 끝난다", active=1,
         src="주: 시안 단계. 사진·모델 없이 타이포와 색 블록만 쓴다. 78 dB = 블록파티 사운드 랩 실측(입에서 5cm, 첫 입, 2026.11)\n출처: 블록파티 크리에이티브 2팀",
         notes="[레이아웃 02 본문 · 화이트 — 키 비주얼 목업] 포스터(B1 비율 0.707)·숏폼(9:16)·패키지·슬로건 락업을 네이티브 도형으로 그린 이미지 슬롯입니다. 실제 시안 이미지가 생기면 각 슬롯을 그림으로 바꾸고(크기 유지) 아래 모노 캡션의 KV 번호·규격만 고치세요.")
KT, KB = 2.15, 6.14
cap = S("mono", 7.5, INK, spc=0.2)
# KV-01 포스터
pw = span(3) - SH
ph_ = KB - KT
it = slab(s, ML, KT, pw, ph_, fill=RED)
it.append(text(s, ML + 0.2, KT + 0.18, 1.5, 0.26, P("ODOK", S(F_BLK, 13, INK, spc=0.5)), wrap=False, check=False))
it.append(text(s, ML + pw - 1.6, KT + 0.22, 1.4, 0.2, P("SINCE 1994", S("mono", 7, INK, spc=0.4), a="r"), wrap=False, check=False))
it.append(text(s, ML + 0.2, KT + 0.66, pw - 0.4, 2.3, P("조용히\n먹을 거면\n다른 과자\n드세요.", S(F_BLK, 29, INK, spc=-1.0), ls=1.0)))
it.append(box(s, ML, KB - 0.44, pw, 0.44, fill=INK, line=INK, lw=BL,
              paras=P("#오독데시벨  ·  3.15 시작", S(F_BLK, 9.5, WHT, spc=0.4)), inset=0.2, inset_tb=0, anchor="m", check=False))
group(s, it, name="kv-01-poster")
text(s, ML, KB + 0.2, pw + 0.2, 0.36, [P("KV-01  OOH 포스터 1,030×1,456mm", cap, ls=1.2), P("2호선 성수·홍대입구·강남", cap, ls=1.2)], check=False)
# KV-02 숏폼 화면
fx, fw = cx(3), 2.24
it = slab(s, fx, KT, fw, ph_, fill=WHT)
it.append(box(s, fx + 0.12, KT + 0.12, fw - 0.24, ph_ - 0.24, fill=INK))
it.append(text(s, fx + 0.28, KT + 0.3, fw - 0.5, 0.2, P("@crunch_mina", S("mono", 7.5, WHT)), wrap=False, check=False))
it.append(box(s, fx + fw - 0.72, KT + 0.28, 0.44, 0.2, fill=RED, paras=P("REC", S(F_BLK, 7, INK, spc=0.6), a="c"), inset=0, inset_tb=0, check=False))
eq = [0.2, 0.42, 0.8, 0.5, 0.28, 1.0, 0.64, 0.36, 0.18]
ebw, egp, ebase, emax = 0.13, 0.055, KT + 2.05, 0.95
ex0 = fx + (fw - (9 * ebw + 8 * egp)) / 2
for i, hv in enumerate(eq):
    it.append(box(s, ex0 + i * (ebw + egp), ebase - emax * hv, ebw, emax * hv, fill=RED if hv == 1.0 else WHT))
it.append(text(s, fx + 0.28, ebase + 0.1, fw - 0.5, 0.62, P("78 dB", S(F_BLK, 36, WHT, spc=-1)), wrap=False, check=False))
it.append(text(s, fx + 0.28, ebase + 0.74, fw - 0.5, 0.22, P("첫 입 데시벨 · 이번 주 12위", S(F_SB, 8.5, WHT)), check=False))
it.append(box(s, fx + 0.28, KB - 0.72, fw - 0.56, 0.36, fill=RED, paras=P("#오독데시벨 챌린지", S(F_BLK, 9, INK), a="c"),
              inset=0.02, inset_tb=0, check=False))
group(s, it, name="kv-02-shortform")
text(s, fx, KB + 0.2, span(3), 0.36, [P("KV-02  숏폼 9:16 · 15초", cap, ls=1.2), P("챌린지 템플릿 24편", cap, ls=1.2)], check=False)
# KV-03 패키지
kx, kw, kh = cx(6), span(3) - SH, 2.3
it = slab(s, kx, KT, kw, kh, fill=YEL)
it.append(text(s, kx + 0.2, KT + 0.12, 2.2, 0.8, P("ODOK", S(F_BLK, 46, INK, spc=-1.5)), wrap=False, check=False))
it.append(text(s, kx + 0.22, KT + 0.95, 2.0, 0.22, P("오독 쌀과자 · 오리지널 60g", S(F_SB, 8.5, INK)), wrap=False, check=False))
it.append(box(s, kx + kw - 1.3, KT + 1.24, 1.12, 0.56, fill=RED, line=INK, lw=BM, rot=-7,
              paras=[P("LOUD EDITION", S(F_BLK, 7.5, INK, spc=0.5), a="c"), P("78 dB", S(F_BLK, 14, INK), a="c")],
              inset=0.02, inset_tb=0, check=False))
it.append(box(s, kx, KT + kh - 0.38, kw, 0.38, fill=INK, line=INK, lw=BL,
              paras=P("조용히 먹을 거면, 다른 과자 드세요.", S(F_XB, 8, WHT)), inset=0.18, inset_tb=0, check=False))
group(s, it, name="kv-03-package")
text(s, kx, KT + kh + 0.16, kw + 0.2, 0.36, [P("KV-03  한정 패키지 ‘라우드 에디션’", cap, ls=1.2), P("4.26 출시 · 30만 봉", cap, ls=1.2)], check=False)
# KV-04 슬로건 락업
ly = 5.12
it = slab(s, kx, ly, kw, KB - ly, fill=WHT)
it.append(text(s, kx + 0.2, ly + 0.12, kw - 0.4, 0.5, P("CHEW LOUD.", S(F_BLK, 26, INK, spc=-0.8)), wrap=False, check=False))
it.append(text(s, kx + 0.22, ly + 0.62, kw - 0.4, 0.24, P("크게 씹어라 — 오독", S(F_BLK, 10, RED)), wrap=False, check=False))
group(s, it, name="kv-04-lockup")
text(s, kx, KB + 0.2, kw + 0.2, 0.36, [P("KV-04  슬로건 락업", cap, ls=1.2), P("모든 접점 우하단 고정", cap, ls=1.2)], check=False)
# 규칙 패널
rx, rw = cx(9), span(3)
text(s, rx, KT, rw, 0.3, P("세 가지 규칙", S(F_BLK, 15, INK)), check=False)
rule(s, rx, rx + rw, KT + 0.44, BL)
rules_ = [("마지막 줄은 언제나 슬로건", "포스터·숏폼·패키지·팝업 모두 같은 문장으로 끝낸다."),
          ("사진 대신 타이포와 색 블록", "모델·제품 사진을 쓰지 않는다. 20대가 같은 문법으로 따라 만들기 쉽다."),
          ("숫자는 실측값만", "‘78 dB’는 사운드 랩 실측값이다. 과장 수치를 만들지 않는다.")]
yy = KT + 0.6
for i, (h, d_) in enumerate(rules_):
    text(s, rx, yy, 0.42, 0.24, P(f"0{i+1}", S(F_BLK, 11, INK)), wrap=False, check=False)
    text(s, rx + 0.42, yy - 0.01, rw - 0.42, 0.26, P(h, S(F_BLK, 11.5, INK)), check=False)
    dh = _check_fit(P(d_, S(F_SB, 10, INK), ls=1.4), rw - 0.42, 5) / 72
    text(s, rx + 0.42, yy + 0.32, rw - 0.42, dh + 0.04, P(d_, S(F_SB, 10, INK), ls=1.4))
    yy += 0.32 + dh + 0.28
    rule(s, rx, rx + rw, yy - 0.14, BS)

# ════════════════════════════════════════════════════════════════════
# 13 참여 루프 (사이클)
# ════════════════════════════════════════════════════════════════════
s = body("한 번 씹은 사람이 다음 사람을 데려온다 — 4단계 참여 루프", active=1,
         src="주: 파일럿 = 2026.11.04–11.24, 수도권 대학 3곳. 참여자 412명이 영상 1,154건 업로드(1인당 2.8건)\n출처: 블록파티 파일럿 테스트 리포트",
         notes="[레이아웃 02 본문 · 화이트 — 사이클 다이어그램] 노드 4개(2.85×1.18in)를 사각형 고리로 놓고 6pt 화살표로 시계 방향 연결, 가운데 검정 블록이 루프를 돌리는 장치입니다. 루프의 병목·핵심 단계 하나만 빨강. 오른쪽은 파일럿 실측 숫자 세 줄.")
NW, NH = 2.85, 1.18
LX, RX_, TY, BY = ML, ML + NW + 1.5, 2.25, 5.25
nodes = [("01", "씹는다", "편의점에서 산 오독을 카메라 앞에서 첫 입. 15초 템플릿 제공", LX, TY, YEL),
         ("02", "잰다", "측정 필터가 첫 입 데시벨을 화면에 바로 띄운다", RX_, TY, YEL),
         ("03", "올린다", "#오독데시벨로 업로드하고 친구 3명을 태그한다", RX_, BY, RED),
         ("04", "붙는다", "주간 랭킹 상위 100명에게 라우드 에디션 박스", LX, BY, YEL)]
arrow(s, LX + NW + 0.14, TY + NH / 2, RX_ - 0.18, TY + NH / 2, w=6, size="med")
arrow(s, RX_ + NW / 2, TY + NH + 0.16, RX_ + NW / 2, BY - 0.2, w=6, size="med")
arrow(s, RX_ - 0.08, BY + NH / 2, LX + NW + 0.26, BY + NH / 2, w=6, size="med")
arrow(s, LX + NW / 2, BY - 0.08, LX + NW / 2, TY + NH + 0.26, w=6, size="med")
for n, t, d_, x, y, f in nodes:
    it = slab(s, x, y, NW, NH, fill=f)
    it.append(box(s, x, y, 0.52, 0.42, fill=INK, line=INK, lw=BL, paras=P(n, S(F_BLK, 13, WHT), a="c"), inset=0, inset_tb=0, check=False))
    it.append(text(s, x + 0.68, y + 0.06, NW - 0.8, 0.36, P(t, S(F_BLK, 19, INK, spc=-0.4)), check=False))
    it.append(text(s, x + 0.2, y + 0.52, NW - 0.4, 0.6, P(d_, S(F_SB, 10, INK), ls=1.35)))
    group(s, it, name=f"loop-{n}")
cxm = LX + NW / 2 + 0.42
box(s, cxm, 3.82, (RX_ + NW / 2 - 0.42) - cxm, 1.06, fill=INK, anchor="m", inset=0.2,
    paras=[P("데시벨 랭킹", S(F_BLK, 18, WHT, spc=-0.3), a="c"), P("매주 월요일 0시 갱신 · 상위 100명 보상", S(F_SB, 9.5, WHT), a="c", sb=3)])
rx, rw = cx(8), span(4)
tag(s, rx, 2.25, "PILOT  ·  2026.11")
rule(s, rx, rx + rw, 2.72, BL)
pilot = [(("1,154", "건"), "참여자 412명이 올린 영상. 1인당 평균 2.8건"), (("11", "%"), "영상을 받은 친구 중 직접 참여로 이어진 비율"),
         (("4.2", "만 건"), "본 캠페인 목표 = 참여자 1.5만 명 × 2.8건 (p.17)")]
for i, ((nb, un), d_) in enumerate(pilot):
    y = 2.86 + i * 1.22
    cl = RED if i == 2 else INK
    text(s, rx, y - 0.06, rw, 0.7, P([(nb, S(F_BLK, 38, cl, spc=-1.5)), (un, S(F_BLK, 15, cl))]), wrap=False, check=False)
    text(s, rx, y + 0.64, rw, 0.4, P(d_, S(F_SB, 10.5, INK), ls=1.3))
    rule(s, rx, rx + rw, y + 1.1, BS if i < 2 else BL)

# ════════════════════════════════════════════════════════════════════
# 14 간지 03
# ════════════════════════════════════════════════════════════════════
divider("03", "PLAN", "12주, 어떻게 키우나", "타임라인, 미디어 믹스, KPI, 예산 18억 원, 전담 팀까지 실행 숫자를 한 번에 맞춰 두었다.",
        [("15", "12주 타임라인"), ("16", "미디어 믹스"), ("17", "KPI 퍼널"), ("18", "예산 18억 원"), ("19", "전담 팀 15명"), ("20", "결정 요청")],
        RED, "6 PAGES",
        "[레이아웃 03 간지 — 빨강 배경] 배경 빨강 #FF5A36, 에코 가운데 레이어는 노랑. 포함 쪽 목록이 5개 이상이면 2열 3행으로 흘립니다. 간지는 도형 수를 줄인 단순판입니다.")

# ════════════════════════════════════════════════════════════════════
# 15 12주 타임라인
# ════════════════════════════════════════════════════════════════════
s = body("3주 차 월요일, 런칭 필름과 챌린지를 동시에 연다", layout="y", active=2,
         src="주: 2027년 기준, 주차는 월요일 시작(W1 = 03.01–03.07, W12 = 05.17–05.23). 막대 = 채널별 집행 기간\n출처: 블록파티 캠페인 운영 계획 v1.0",
         notes="[레이아웃 04 본문 · 옐로 — 타임라인] 12주 = 12열 그리드와 1:1로 맞물립니다(주차 i의 x = 열 i). 단계 띠·마일스톤·채널 막대 모두 열 경계에 정렬하세요. 핵심 마일스톤 하나만 빨강 0.42in 마커와 아래 단으로 내린 배지, 나머지는 흰 0.3in 마커.")
weeks = ["03.01", "03.08", "03.15", "03.22", "03.29", "04.05", "04.12", "04.19", "04.26", "05.03", "05.10", "05.17"]
for i, d_ in enumerate(weeks):
    text(s, cx(i), 2.18, COLW, 0.22, P(f"W{i+1}", S(F_BLK, 10, INK)), wrap=False, check=False)
    text(s, cx(i), 2.4, COLW, 0.18, P(d_, S("mono", 7, INK)), wrap=False, check=False)
phases = [(0, 2, "티징", "소리만 공개", WHT), (2, 8, "런칭", "필름 + 챌린지 + 팝업", RED), (8, 12, "지속", "랭킹 + 한정판", WHT)]
for a, b, nm, d_, f in phases:
    slab(s, cx(a), 2.74, span(b - a) - SHM, 0.5, fill=f, sh=SHM, lw=BM, anchor="m", inset=0.14,
         paras=P([(nm + "  ", S(F_BLK, 12, INK)), (f"W{a+1}–{b}  ·  {d_}", S(F_SB, 9.5, INK))]), check=False)
AX = 4.0
line(s, ML, AX, CR, AX, INK, 4.5)
for i in range(13):
    xx = cx(i) - GUT / 2 if 0 < i < 12 else (ML if i == 0 else CR)
    line(s, xx, AX - 0.07, xx, AX + 0.07, INK, 2.0)
ms = [(0, "03.02", "티저 — 소리만 15초", False, 0), (2, "03.15", "런칭 필름 + 챌린지 오픈", True, 1),
      (3, "03.22", "성수 팝업 ‘데시벨 랩’", False, 0), (5, "04.05", "크리에이터 2차 웨이브", False, 0),
      (8, "04.26", "라우드 에디션 출시", False, 0), (11, "05.17", "랭킹 결선 · 시상", False, 0)]
for wk, dt, ev, key, lvl in ms:
    d = 0.42 if key else 0.3
    right = wk == 11
    ml_ = (cx(wk) + COLW - d) if right else cx(wk)      # 마커 왼쪽 = 주차 열 왼쪽(마지막 주는 오른쪽 정렬)
    mx = ml_ + d / 2
    by = AX + 0.44 + lvl * 0.46
    line(s, mx, AX + d / 2, mx, by, INK, 1.5)
    box(s, ml_ + SHS, AX - d / 2 + SHS, d, d, fill=INK, line=INK, lw=BM)
    box(s, ml_, AX - d / 2, d, d, fill=RED if key else WHT, line=INK, lw=BM)
    st = S(F_BLK, 12 if key else 11, INK)
    dw = text_fit_w(P(dt, st))
    text(s, (ml_ + d - dw - 0.02) if right else ml_, AX - d / 2 - 0.32, dw + 0.05, 0.24, P(dt, st, a="r" if right else "l"),
         wrap=False, check=False)
    tag(s, (ml_ + d) if right else ml_, by, ev, fill=RED if key else INK, color=INK if key else WHT,
        size=9.5 if key else 8.5, h=0.32 if key else 0.28, line_c=INK if key else None, right=right)
lanes = [(0, 0, 12, "숏폼 광고 · 15초 24편 순환"), (1, 2, 8, "2호선 OOH · 성수·홍대입구·강남"), (2, 3, 7, "팝업 ‘데시벨 랩’ · 성수 4주"),
         (3, 2, 5, "크리에이터 1차 24명"), (3, 5, 8, "크리에이터 2차 16명")]
LY0, LP = 5.62, 0.28
text(s, ML, LY0 - 0.3, 3, 0.2, P("채널별 집행 기간", S(F_BLK, 8, INK, spc=0.6)), wrap=False, check=False)
for row, a, b, lab in lanes:
    y = LY0 + row * LP
    box(s, cx(a) + 0.035, y + 0.035, span(b - a) - SHS, 0.2, fill=INK, line=INK, lw=BS)
    box(s, cx(a), y, span(b - a) - SHS, 0.2, fill=WHT, line=INK, lw=BS, paras=P(lab, S(F_XB, 7.5, INK)),
        inset=0.08, inset_tb=0, anchor="m", check=False)

# ════════════════════════════════════════════════════════════════════
# 16 미디어 믹스 — 누적 막대
# ════════════════════════════════════════════════════════════════════
s = body("예산의 60%를 런칭 6주에 몰아 쓴다", active=2,
         src="주: 단위 억 원, VAT 별도. 페이드 미디어 = 숏폼 광고 + OOH, 경험·제작 = 팝업 + 제작 + 측정·리서치\n출처: 블록파티 미디어 플랜 v1.0 (예산 상세 p.18)",
         notes="[레이아웃 02 본문 · 화이트 — 누적 막대 + 구성] 네이티브 누적 막대(계열 3개 = 색 3개 이하, 데이터 편집 가능). 구간 값·합계 배지·그림자는 도형입니다 — 누적 막대에 네이티브 데이터 라벨을 달면 Mac PowerPoint의 PDF 내보내기가 멈추므로 값을 바꾸면 도형 라벨을 함께 고치세요. 오른쪽 구성표 합계는 18.00억 원과 맞아야 합니다.")
text(s, ML, 2.2, span(8), 0.28, P([("단계별 집행 예산", S(F_XB, 12, INK)), ("   억 원", S(F_SB, 10, GRY))]), wrap=False, check=False)
mcats = ["티징\n2주", "런칭\n6주", "지속\n4주"]
mser = [("페이드 미디어", [1.40, 6.04, 2.10], BLU, WHT), ("크리에이터", [0.80, 2.00, 0.80], RED, INK),
        ("경험·제작", [0.80, 2.76, 1.30], WHT, INK)]
tots = [round(sum(sv_[1][i] for sv_ in mser), 2) for i in range(3)]
CX, CY, CWd, CH = ML, 2.62, span(8) - 0.2, 4.0
PL, VMAX, GAP = (0.02, 0.12, 0.96, 0.72), 12.6, 70
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 3, GAP, VMAX)
col_shadows(s, cc, bw_, vy, tots, PY + PH)
ch = new_chart(s, XL_CHART_TYPE.COLUMN_STACKED, CX, CY, CWd, CH, mcats, [(nm, v, '0.00') for nm, v, _, _ in mser], PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 10.5, line=INK, lw=3, face=F_XB)
pl = ch.plots[0]
pl.gap_width, pl.overlap = GAP, 100
for k, (nm, v, f, tc) in enumerate(mser):
    sr = pl.series[k]
    fill_of(sr.format, f, line=INK, lw=BM)
chart_fonts(ch, ea="Pretendard ExtraBold", latin="Archivo ExtraBold")
# 구간 값 라벨 = 도형(누적 막대에 네이티브 데이터 라벨을 달면 PowerPoint for Mac PDF 내보내기가 멈춘다)
for i in range(3):
    base_v = 0.0
    for nm, v, f, tc in mser:
        mid = base_v + v[i] / 2
        text(s, cc(i) - bw_ / 2, vy(mid) - 0.11, bw_, 0.22, P(f"{v[i]:.2f}", S(F_BLK, 10, tc), a="c"),
             wrap=False, check=False, name=f"seg-label-{i+1}")
        base_v += v[i]
shares = ["17%", "60%", "23%"]
for i, t in enumerate(tots):
    lab = f"{t:.2f}억 · {shares[i]}"
    st = S(F_BLK, 11 if i == 1 else 10, WHT if i != 1 else INK)
    w = text_fit_w(P(lab, st)) + 0.3
    box(s, cc(i) - w / 2, vy(t) - 0.46, w, 0.32, fill=RED if i == 1 else INK, line=INK, lw=BS,
        paras=P(lab, st, a="c"), inset=0, inset_tb=0, check=False)
rx = cx(8) + 0.1
rw = CR - rx
rule(s, rx, CR, 2.24, BL)
mix = [("페이드 미디어", "53%", "9.54억", "숏폼 광고 6.30 + 2호선 OOH 3.24", BLU),
       ("크리에이터", "20%", "3.60억", "ASMR 크리에이터 40명, 1·2차 웨이브", RED),
       ("경험·제작", "27%", "4.86억", "팝업 2.16 + 제작 1.80 + 측정·리서치 0.90", WHT)]
y = 2.4
for nm, sh_, amt, det, f in mix:
    box(s, rx + SHS, y + 0.06 + SHS, 0.3, 0.3, fill=INK, line=INK, lw=BM)
    box(s, rx, y + 0.06, 0.3, 0.3, fill=f, line=INK, lw=BM)
    text(s, rx + 0.46, y + 0.04, 2.2, 0.32, P([(nm + "  ", S(F_BLK, 13, INK)), (sh_, S(F_SB, 10.5, INK))]), wrap=False, check=False)
    text(s, CR - 1.5, y - 0.04, 1.5, 0.44, P([(amt[:-1], S(F_BLK, 22, INK, spc=-0.8)), ("억", S(F_BLK, 11, INK))], a="r"), wrap=False, check=False)
    text(s, rx + 0.46, y + 0.48, rw - 0.46, 0.24, P(det, S(F_SB, 9.5, INK)), check=False)
    y += 0.92
    rule(s, rx, CR, y - 0.1, BS)
text(s, rx, y + 0.02, 1.5, 0.32, P("합계", S(F_BLK, 13, INK)), wrap=False, check=False)
text(s, CR - 2.2, y - 0.06, 2.2, 0.44, P([("18.00", S(F_BLK, 22, INK, spc=-0.8)), ("억", S(F_BLK, 11, INK))], a="r"), wrap=False, check=False)
rule(s, rx, CR, y + 0.48, BL)
text(s, rx, y + 0.62, rw, 0.62, [P("주당 집행액", S(F_BLK, 8.5, INK, spc=0.5), sa=2),
                               P("티징 1.50억 · 런칭 1.80억 · 지속 1.05억", S(F_SB, 10.5, INK))], check=False)

# ════════════════════════════════════════════════════════════════════
# 17 KPI 퍼널 + 목표 표
# ════════════════════════════════════════════════════════════════════
s = body("20대 400만 명에게 닿아 20만 명이 처음 산다", layout="y", active=2,
         src="주: 20대 = 만 19–29세(약 620만 명, 2026 추계). 단계 전환율은 업계 벤치마크와 파일럿 결과로 설정, 사후 조사 2027.06\n출처: 블록파티 KPI 모델 v1.0, 블록파티 파일럿 테스트 리포트",
         notes="[레이아웃 04 본문 · 옐로 — 계단 퍼널 + KPI 표] 퍼널은 왼쪽 정렬 계단(단마다 폭 −1.2in)이고, 결과 단 하나만 빨강. 단 오른쪽 검정 배지가 직전 단 대비 전환율 — 단 값끼리 곱해서 맞아야 합니다. 오른쪽 KPI 표는 표지·브리프의 목표치와 같은 숫자.")
fun = [("REACH · 도달", "400", "20대 620만 명 중 64.5%", None, WHT),
       ("VIEW · 15초 이상 시청", "160", None, "도달의 40%", WHT),
       ("SEARCH · 브랜드 검색", "40", None, "시청의 25%", WHT),
       ("BUY · 첫 구매", "20", None, "검색의 50%", RED)]
fw0, fh, fg = 7.1, 0.9, 0.2
for i, (lab, val, inner, conv, f) in enumerate(fun):
    w = fw0 - 1.2 * i
    y = 2.2 + i * (fh + fg)
    it = slab(s, ML, y, w, fh, fill=f)
    it.append(text(s, ML + 0.22, y + 0.12, w - 0.4, 0.2, P(lab, S(F_BLK, 8, INK, spc=1.6)), wrap=False, check=False))
    it.append(text(s, ML + 0.22, y + 0.26, 2.6, 0.6, P([(val, S(F_BLK, 32, INK, spc=-1.2)), ("만 명", S(F_BLK, 13, INK))]), wrap=False, check=False))
    if inner:
        it.append(text(s, ML + w - 3.3, y + 0.42, 3.1, 0.3, P(inner, S(F_SB, 11, INK), a="r"), wrap=False, check=False))
    group(s, it, name=f"funnel-{i+1}")
    if conv:
        tag(s, ML + w + SH + 0.22, y + fh / 2 - 0.15, conv, h=0.3, size=9)
kx = cx(8) + 0.1
kw = CR - kx - SHM
text(s, kx, 2.2, kw, 0.28, P("12주 KPI", S(F_XB, 12, INK)), wrap=False, check=False)
cols = [1.7, 0.92, kw - 1.7 - 0.92]
rows_h = [0.4, 0.5, 0.5, 0.5, 0.5]
table_shadow(s, kx, 2.6, kw, sum(rows_h))
tb = Table(s, kx, 2.6, cols, rows_h)
for c, h in enumerate(("지표", "현재", "목표")):
    tb.cell(0, c, P(h, S(F_BLK, 9, WHT), a="l" if c == 0 else "r"), ml=0.12, mr=0.12)
    tb.fill(0, c, INK)
kpis = [("20대 비보조 인지도", "9%", "25%"), ("20대 매출 비중", "14%", "20%"), ("챌린지 영상(UGC)", "—", "4.2만 건"),
        ("포지셔닝 · 시끄러움", "2.0", "8.8")]
for r, (a, b, c_) in enumerate(kpis, 1):
    key = r == 1
    tb.cell(r, 0, P(a, S(F_XB, 10, INK)), ml=0.12)
    tb.cell(r, 1, P(b, S(F_SB, 11, INK), a="r"), mr=0.12)
    tb.cell(r, 2, P(c_, S(F_BLK, 12.5, INK), a="r"), mr=0.12)
    for c in range(3):
        tb.fill(r, c, YLT if key else WHT)
for r in range(5):
    tb.border(r, 0, "L", INK, BM)
    tb.border(r, 2, "R", INK, BM)
    tb.hline(r, INK, BS if r < 4 else BM)
tb.hline(0, INK, BM, side="T")
tb.hline(0, INK, BL)
tb.finalize()
fy = 2.6 + sum(rows_h) + 0.35
rule(s, kx, CR, fy, BL)
forms = [("UGC 4.2만 건", "= 참여자 1.5만 명 × 1인당 2.8건(파일럿 실측)"),
         ("첫 구매 매출 14.4억 원", "= 20만 명 × 7,200원(2,400원 × 3봉)")]
for i, (a, b) in enumerate(forms):
    yy = fy + 0.14 + i * 0.68
    text(s, kx, yy, kw, 0.26, P(a, S(F_BLK, 11.5, INK)), check=False)
    text(s, kx, yy + 0.28, kw, 0.26, P(b, S(F_SB, 10, INK)), check=False)
    if i == 0:
        rule(s, kx, CR, yy + 0.62, BS)

# ════════════════════════════════════════════════════════════════════
# 18 예산 표
# ════════════════════════════════════════════════════════════════════
s = body("18억 원 중 53%는 미디어에, 47%는 사람과 경험에 쓴다", active=2,
         src="주: 단위 억 원, VAT 별도. 대행 수수료(미디어 집행액의 10%)는 미디어 금액에 포함, 패키지 인쇄비는 바삭제과 부담\n출처: 블록파티 견적서 BP-2026-118-Q1",
         notes="[레이아웃 02 본문 · 화이트 — 예산 표] 네이티브 표: 머리 행 검정, 그룹 경계 2.25pt·그룹 안 1pt 검정 룰, 합계 행 노랑 + 3pt 윗선, 표 전체 뒤에 하드 섀도 도형. 오른쪽 미니 막대 폭 = 비중 ÷ 35% × 0.7in. 금액을 바꾸면 비중·미니 막대·합계를 함께 고치세요.")
bt_w = CW - SHM
cols = [1.55, 2.15, 4.05, 1.3, 1.2, 0.9]
cols.append(bt_w - sum(cols))
rows_h = [0.42] + [0.52] * 6 + [0.56]
by0 = 2.2
table_shadow(s, ML, by0, bt_w, sum(rows_h))
tb = Table(s, ML, by0, cols, rows_h)
heads = [("구분", "l"), ("항목", "l"), ("내용", "l"), ("시기", "l"), ("금액", "r"), ("비중", "r"), ("", "l")]
for c, (h, al) in enumerate(heads):
    tb.cell(0, c, P(h, S(F_BLK, 9, WHT), a=al), ml=0.14, mr=0.14)
    tb.fill(0, c, INK)
budget = [("페이드 미디어", "숏폼 광고", "틱톡·릴스·쇼츠, 15초 24편 순환 집행", "W1–W12", 6.30, 35),
          ("", "2호선 OOH", "성수·홍대입구·강남 역사 포스터·스크린도어", "W3–W8", 3.24, 18),
          ("크리에이터", "ASMR 크리에이터", "1차 24명(W3–5), 2차 16명(W6–8)", "W3–W8", 3.60, 20),
          ("경험·제작", "팝업 ‘데시벨 랩’", "성수 4주, 측정 부스·랭킹 보드", "W4–W7", 2.16, 12),
          ("", "제작", "런칭 필름 1편, 숏폼 24편, OOH 3종, 패키지 디자인", "12월–2월", 1.80, 10),
          ("", "측정·리서치", "데시벨 측정 필터 개발, 사전·사후 조사", "12월–6월", 0.90, 5)]
assert abs(sum(b[4] for b in budget) - 18.0) < 1e-6 and sum(b[5] for b in budget) == 100
group_end = {2, 3, 6}
for r, (g, item, desc, when, amt, sh_) in enumerate(budget, 1):
    tb.cell(r, 0, P(g, S(F_BLK, 10.5, INK)), ml=0.14)
    tb.cell(r, 1, P(item, S(F_XB, 11, INK)), ml=0.14)
    tb.cell(r, 2, P(desc, S(F_SB, 9.5, INK)), ml=0.14)
    tb.cell(r, 3, P(when, S("mono", 8.5, INK)), ml=0.14)
    tb.cell(r, 4, P(f"{amt:.2f}", S(F_BLK, 12, INK), a="r"), mr=0.14)
    tb.cell(r, 5, P(f"{sh_}%", S(F_XB, 10.5, INK), a="r"), mr=0.14)
    tb.cell(r, 6, P("", S(F_SB, 9, INK)))
    if r in group_end:
        tb.hline(r, INK, BM)
    else:
        tb.hline(r, INK, 1.0, cols=range(1, 7))
tb.cell(7, 0, P("합계", S(F_BLK, 11.5, INK)), ml=0.14)
tb.cell(7, 1, P("6개 항목", S(F_SB, 10, INK)), ml=0.14)
tb.cell(7, 2, P("페이드 미디어 9.54 · 크리에이터 3.60 · 경험·제작 4.86", S(F_SB, 9.5, INK)), ml=0.14)
tb.cell(7, 3, P("W1–W12", S("mono", 8.5, INK)), ml=0.14)
tb.cell(7, 4, P("18.00", S(F_BLK, 14, INK), a="r"), mr=0.14)
tb.cell(7, 5, P("100%", S(F_BLK, 11, INK), a="r"), mr=0.14)
tb.cell(7, 6, P("", S(F_SB, 9, INK)))
for c in range(7):
    tb.fill(7, c, YEL)
    for r in range(1, 7):
        tb.fill(r, c, WHT)
for r in range(8):
    tb.border(r, 0, "L", INK, BM)
    tb.border(r, 6, "R", INK, BM)
tb.hline(0, INK, BM, side="T")
tb.hline(0, INK, BL)
tb.hline(7, INK, BL, side="T")
tb.hline(7, INK, BM)
tb.finalize()
for r, b in enumerate(budget, 1):
    x, y, w, h = tb.cell_xy(r, 6)
    box(s, x + 0.14, y + h / 2 - 0.09, 0.7 * b[5] / 35, 0.18, fill=BLU, line=INK, lw=BS)
sticker(s, CR - 1.5, 0.36, "VAT 별도", fill=WHT, rot=3, size=9, h=0.34)

# ════════════════════════════════════════════════════════════════════
# 19 전담 팀 조직도
# ════════════════════════════════════════════════════════════════════
s = body("15명이 12주 동안 이 캠페인만 맡는다", layout="y", active=2,
         src="주: 전원 블록파티 정규직, 캠페인 기간 전담(타 프로젝트 배정 없음). 인원 = ECD 1 + AD 1 + 3개 팀 13명\n출처: 블록파티 인력 운영 계획",
         notes="[레이아웃 04 본문 · 옐로 — 조직도] 최상위 1개(빨강)와 팀 3개는 4열씩 같은 폭이라 연결선이 블록 중심에 정확히 떨어집니다. 클라이언트 측 창구는 그림자 없는 점선 블록으로 구분. 이름·역할은 텍스트만 바꾸고 팀 인원 합계(15명)를 제목과 맞추세요.")
TW = span(4) - SH
tops = [(cx(0), RED, "ECD", "한보람", "총괄 크리에이티브 디렉터 · 경력 15년"),
        (cx(4), WHT, "AD", "강도윤", "어카운트 디렉터 · 바삭제과 단일 창구")]
TY0, TH0 = 2.2, 0.98
line(s, cx(0) + TW, TY0 + TH0 / 2, cx(4), TY0 + TH0 / 2, INK, 3.0)
line(s, cx(4) + TW, TY0 + TH0 / 2, cx(8), TY0 + TH0 / 2, INK, 2.25, dash="dash")
for x, f, role, nm, d_ in tops:
    it = slab(s, x, TY0, TW, TH0, fill=f)
    it.append(tag(s, x + 0.2, TY0 + 0.18, role)[0])
    it.append(text(s, x + 0.2, TY0 + 0.5, 1.4, 0.36, P(nm, S(F_BLK, 18, INK)), wrap=False, check=False))
    it.append(text(s, x + 1.32, TY0 + 0.57, TW - 1.5, 0.3, P(d_, S(F_SB, 9.5, INK)), check=False))
    group(s, it, name=f"org-{role}")
it = [box(s, cx(8), TY0, TW, TH0, fill=None, line=INK, lw=BM, dash="dash")]
it.append(tag(s, cx(8) + 0.2, TY0 + 0.18, "CLIENT", fill=None, color=INK, line_c=INK)[0])
it.append(text(s, cx(8) + 0.2, TY0 + 0.5, 1.4, 0.36, P("오유진", S(F_BLK, 18, INK)), wrap=False, check=False))
it.append(text(s, cx(8) + 1.32, TY0 + 0.5, TW - 1.5, 0.44, P("바삭제과 오독 브랜드매니저 · 주 2회 정례 보고", S(F_SB, 9.5, INK), ls=1.3), check=False))
group(s, it, name="org-client")
bus = 3.62
tcs = [cx(i) + TW / 2 for i in (0, 4, 8)]
line(s, tcs[0], TY0 + TH0, tcs[0], bus, INK, 3.0)
line(s, tcs[0] - 0.02, bus, tcs[2] + 0.02, bus, INK, 3.0)
TTY = 4.0
for c in tcs:
    line(s, c, bus, c, TTY, INK, 3.0)
teams = [("크리에이티브", "5명", [("CD", "정우진 — 런칭 필름·KV 총괄"), ("카피라이터 2", "이서윤, 박지호"), ("아트 디렉터 2", "최다은, 김하람")]),
         ("소셜·크리에이터", "4명", [("리드", "문하율 — 챌린지 설계"), ("크리에이터 매니저 2", "윤채원, 송민재"), ("퍼포먼스 마케터 1", "장예린")]),
         ("경험·테크", "4명", [("리드", "서지안 — 팝업 ‘데시벨 랩’"), ("팝업 PD 1", "임도현"), ("개발자 2", "한도율, 노지원 — 측정 필터")])]
for k, (tn, cnt, mem) in enumerate(teams):
    x = cx(k * 4)
    it = slab(s, x, TTY, TW, 2.6, fill=WHT)
    it.append(box(s, x, TTY, TW, 0.44, fill=INK, line=INK, lw=BL, check=False))
    it.append(text(s, x + 0.2, TTY + 0.1, TW - 1.2, 0.26, P(tn, S(F_BLK, 12, WHT)), wrap=False, check=False))
    it.append(text(s, x + TW - 1.0, TTY + 0.1, 0.8, 0.26, P(cnt, S(F_BLK, 12, YEL), a="r"), wrap=False, check=False))
    for j, (role, names) in enumerate(mem):
        yy = TTY + 0.6 + j * 0.64
        if j:
            it.append(rule(s, x + 0.2, x + TW - 0.2, yy - 0.1, BS))
        it.append(text(s, x + 0.2, yy, TW - 0.4, 0.2, P(role, S(F_BLK, 8, INK, spc=0.4)), wrap=False, check=False))
        it.append(text(s, x + 0.2, yy + 0.2, TW - 0.4, 0.26, P(names, S(F_SB, 11, INK))))
    group(s, it, name=f"team-{k+1}")

# ════════════════════════════════════════════════════════════════════
# 20 결정 요청 + 다음 단계
# ════════════════════════════════════════════════════════════════════
s = body("12월 17일까지 세 가지를 정하면 3월 1일에 시작한다", kicker="NEXT STEPS",
         src="주: 일정은 2026년 12월 10일 기준. 측정 필터는 개발 8주 + 앱 심사 2주\n출처: 블록파티 캠페인 운영 계획 v1.0",
         notes="[레이아웃 02 본문 · 화이트 — 결정 요청 + 일정] 결정 사항은 3개 이하, 행마다 이유와 기한을 붙입니다. 가장 가까운 기한 하나만 빨강 배지. 아래 일정 마커는 같은 간격(날짜 비례 아님)으로 두고, 오늘 마커만 빨강 0.42in.")
decs = [("1", "크리에이티브 루트 A ‘오독 데시벨’ 확정", "콘티·촬영 준비에 4주가 필요하다. 런칭 필름 촬영은 1월 셋째 주.", "12.17"),
        ("2", "측정 필터 개발 착수 승인", "개발 8주 + 앱 심사 2주. 12월 21일에 시작해야 3월 1일에 심사가 끝난다.", "12.21"),
        ("3", "크리에이터 1차 24명 섭외 시작", "상위 ASMR 크리에이터의 3월 일정은 1월 중순에 마감된다.", "01.06")]
DY, DH = 2.2, 0.92
rule(s, ML, CR, DY, BL)
for i, (n, d_, why, dl) in enumerate(decs):
    y = DY + i * DH
    box(s, ML + SHS, y + 0.2 + SHS, 0.5, 0.5, fill=INK, line=INK, lw=BM)
    box(s, ML, y + 0.2, 0.5, 0.5, fill=WHT, line=INK, lw=BM, paras=P(n, S(F_BLK, 16, INK), a="c"), inset=0, inset_tb=0, check=False)
    text(s, ML + 0.78, y + 0.27, 5.6, 0.4, P(d_, S(F_BLK, 16, INK, spc=-0.3)), check=False)
    text(s, cx(6) + 0.3, y + 0.2, 4.3, 0.55, P(why, S(F_SB, 10.5, INK), ls=1.35))
    tag(s, CR, y + 0.29, dl, fill=RED if i == 0 else INK, color=INK if i == 0 else WHT, size=12, h=0.36,
        line_c=INK if i == 0 else None, pad=0.34, right=True)
    rule(s, ML, CR, y + DH, BS if i < 2 else BL)
tl = [("12.10", "오늘 · 경쟁 PT"), ("12.17", "루트 확정 · 사운드 시안 시연"), ("12.21", "측정 필터 개발 착수"),
      ("01.06", "크리에이터 섭외 · 제작 착수"), ("02.19", "최종 시사"), ("03.01", "W1 캠페인 시작")]
AXY = 5.86
line(s, ML, AXY, CR, AXY, INK, 4.5)
step = (CW - 2.0) / 5
for k, (dt, ev) in enumerate(tl):
    key = k == 0
    d = 0.42 if key else 0.3
    mx = ML + 0.21 + k * step
    box(s, mx - d / 2 + SHS, AXY - d / 2 + SHS, d, d, fill=INK, line=INK, lw=BM)
    box(s, mx - d / 2, AXY - d / 2, d, d, fill=RED if key else WHT, line=INK, lw=BM)
    text(s, mx - d / 2, AXY - d / 2 - 0.34, 1.2, 0.26, P(dt, S(F_BLK, 12, INK)), wrap=False, check=False)
    text(s, mx - d / 2, AXY + 0.3, 1.9, 0.45, P(ev, S(F_SB, 10, INK), ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 21 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 풀블리드", notes="[레이아웃 05 풀블리드 — 뒤표지 포스터] 파랑 배경, 다음 행동을 약속하는 문장 56pt 흰색. 아래 24개 파형 막대는 슬라이드 아래 끝에 붙은 풀블리드 도형으로, 각 막대에 노랑·검정 오프셋 에코 2겹을 깔았습니다. 연락처·문서 정보는 문장 아래 3칸.")
bg(s, BLU)
tag(s, ML, 0.55, "BLOCKPARTY", size=10, h=0.32, pad=0.4, spc=2.2)  # 쪽 번호 상자는 파형 뒤에 가려진다
text(s, CR - 5.2, 0.6, 5.2, 0.24, P("CHEW LOUD  —  SEE YOU ON 12.17", S("mono", 8, WHT, spc=1.0), a="r"), wrap=False, check=False)
text(s, ML, 1.1, span(10), 2.0, P("다음 미팅에는\n소리를 들고 가겠습니다.", S(F_BLK, 56, WHT, spc=-2.0), ls=1.08))
text(s, ML, 3.1, span(8), 0.4, P("런칭 필름 사운드 시안 3종과 측정 필터 시제품을 12월 17일에 시연합니다.", S(F_SB, 13, WHT), ls=1.3), check=False)
sticker(s, cx(9) + 0.25, 1.32, "CHEW LOUD", fill=YEL, rot=-5, size=16, h=0.56)
back = [("CONTACT", "블록파티 크리에이티브 2팀 · hello@blockparty.example"), ("DOCUMENT", "BP-2026-118 · v1.0 · 2026.12.10"),
        ("CONFIDENTIAL", "바삭제과 마케팅본부 한정 배포")]
for i, (k, v) in enumerate(back):
    x = cx(i * 4)
    line(s, x, 3.72, x + span(4) - 0.1, 3.72, WHT, 2.25)
    text(s, x, 3.82, span(4), 0.2, P(k, S(F_BLK, 7.5, WHT, spc=2.0)), wrap=False, check=False)
    text(s, x, 4.04, span(4) - 0.1, 0.26, P(v, S(F_SB, 9.5, WHT)), check=False)
wave24 = [0.22, 0.38, 0.62, 0.45, 0.3, 0.52, 0.8, 0.58, 0.36, 0.24, 0.42, 0.7, 1.0, 0.76, 0.5, 0.34, 0.6, 0.86, 0.64, 0.4, 0.28, 0.46, 0.3, 0.18]
wave_bars(s, ML, 7.5, CW - 0.14, 24, wave24, 2.95, 0.09, fill=WHT, peak=INK, echo_fills=(INK, YEL), step=0.07, name="back-wave")

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
