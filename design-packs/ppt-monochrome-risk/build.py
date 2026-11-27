# -*- coding: utf-8 -*-
"""모노크롬 리스크 — v5 네이티브 템플릿 (가상 금융그룹 리스크관리위원회 보고, 22장).
색 0개: 잉크 #0A0A0A · 회색 4단계 · 흰색. 강조 = 흑백 반전, 경고 = 삼각형 + 45° 해치.
시그니처 모티프: '한도선 + 해치 구역' — 굵은 한도선 너머를 45° 해치로 채운다."""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.dml import MSO_PATTERN, MSO_LINE_DASH_STYLE
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree

# ── 팔레트 (원본 tokens.json 그대로) ───────────────────────────────────
INK, DK, MID, LT, PALE, WH = "0A0A0A", "3D3D3D", "767676", "B0B0B0", "E6E6E6", "FFFFFF"
THEME = {"name": "Monochrome Risk",
         "colors": {"dk1": INK, "lt1": WH, "dk2": DK, "lt2": PALE, "accent1": INK, "accent2": MID,
                    "accent3": LT, "accent4": DK, "accent5": PALE, "accent6": MID, "hlink": INK, "folHlink": MID},
         "major": "Pretendard ExtraBold", "minor": "Pretendard"}

# ── 그리드 ────────────────────────────────────────────────────────────
SW, SH = 13.333, 7.5
ML, CR = 0.7, 12.633
CW = CR - ML
GUT = 0.2
COL = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COL + GUT)


def span(n):
    return n * COL + (n - 1) * GUT


T_HEAD = S("xbold", 24, INK, spc=-0.6)
T_SRC, T_SRCB = S("reg", 7.5, MID), S("bold", 7.5, DK)
MINUS = "−"

SECTIONS = [("01", "STRESS TEST", "스트레스 테스트"), ("02", "RISK PROFILE", "리스크 프로파일"),
            ("03", "LIMITS & EARLY WARNING", "한도와 조기경보"), ("04", "RESPONSE & DECISION", "대응과 결의")]

L_COV, L_INV, L_DIV, L_BODY, L_BLANK = ("MR-01 표지 · 반전", "MR-05 임팩트 · 반전", "MR-03 간지 · 한도선",
                                        "MR-02 본문 · 경고 헤드라인", "MR-04 임팩트 · 백지")
D = Deck(THEME)
D.prs.core_properties.title = "모노크롬 리스크 — 리스크관리위원회 보고 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COV, 1: L_INV, 2: L_DIV, 5: L_BODY, 6: L_BLANK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


for ph in list(D.layouts[L_INV].placeholders):
    if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        ph._element.getparent().remove(ph._element)

bg(D.prs.slide_master, color=WH)
for ln_ in (L_COV, L_INV, L_DIV):
    bg(D.layouts[ln_], color=INK)

style_placeholder(_ph(D.layouts[L_COV], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML + 0.3, 4.86, span(8) - 0.6, 1.15, 30, "black", WH, spc=-1.0, ls=1.08, prompt="보고서 제목 (2줄 이내)")
style_placeholder(_ph(D.layouts[L_COV], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML + 0.3, 6.08, span(8) - 0.6, 0.3, 12, "reg", LT, prompt="회의체 · 안건 번호 · 일자")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.70, CW, 0.92, 24, "xbold", INK,
                  spc=-0.6, ls=1.08, prompt="결론을 한 문장으로 — 주어 + 수치 + 판단 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_INV], PP_PLACEHOLDER.TITLE)[0], ML, 0.70, CW, 0.92, 24, "xbold", WH,
                  spc=-0.6, ls=1.08, prompt="임팩트 문장 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], cx(6), 1.32, span(6), 0.9, 48, "black", WH,
                  spc=-1.5, ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], cx(6), 2.36, span(6), 0.75, 12.5, "reg", LT,
                  ls=1.4, prompt="이 섹션에서 보는 것 1~2문장")

sc = D.scratch()
DOC = "한결금융그룹  ·  리스크관리위원회 2026 Q4  ·  대외비"
for lname in (L_BODY, L_BLANK):
    D.move_to_layout(line(sc, ML, 6.82, CR, 6.82, INK, 1.5), lname)
    D.move_to_layout(text(sc, CR - 5.6, 6.92, 4.95, 0.2, P(DOC, S("bold", 7, MID, spc=0.8), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.55, 6.885, 0.55, 0.26, S("black", 11, INK)), lname)
D.move_to_layout(line(sc, ML, 1.70, CR, 1.70, INK, 2.25), L_BODY)
D.move_to_layout(line(sc, ML, 1.70, CR, 1.70, WH, 2.25), L_INV)
D.move_to_layout(line(sc, ML, 6.82, CR, 6.82, DK, 1.0), L_INV)
D.move_to_layout(text(sc, CR - 5.6, 6.92, 4.95, 0.2, P(DOC, S("bold", 7, MID, spc=0.8), a="r"),
                      wrap=False, check=False), L_INV)
D.move_to_layout(D.field_box(sc.shapes, CR - 0.55, 6.885, 0.55, 0.26, S("black", 11, WH)), L_INV)
for lname in (L_COV, L_DIV):
    D.move_to_layout(text(sc, ML, 0.45, 6.0, 0.24, P("HANGYUL FINANCIAL GROUP", S("bold", 8.5, WH, spc=2.2)),
                          wrap=False, check=False), lname)
    D.move_to_layout(line(sc, ML, 0.88, CR, 0.88, WH, 2.25), lname)


# ── 로컬 헬퍼 ─────────────────────────────────────────────────────────
def T(s, x, y, w, h, content, st=None, a="l", anchor="t", ls=1.15, wrap=True, check=True, sb=0):
    if isinstance(content, list) and content and isinstance(content[0], dict):
        paras = content
    else:
        paras = [P(content, st, a=a, ls=ls, sb=sb)]
    return text(s, x, y, w, h, paras, anchor=anchor, wrap=wrap, check=check)


def to_front(shape):
    el = shape._element
    p = el.getparent()
    p.remove(el)
    p.append(el)


def _clip(poly, f):
    out = []
    for i in range(len(poly)):
        a, b = poly[i], poly[(i + 1) % len(poly)]
        fa, fb = f(a), f(b)
        if fa >= 0:
            out.append(a)
        if (fa >= 0) != (fb >= 0):
            t = fa / (fa - fb)
            out.append((a[0] + t * (b[0] - a[0]), a[1] + t * (b[1] - a[1])))
    return out


R2 = math.sqrt(2)


def hatch(s, x, y, w, h, color=INK, pitch=0.12, thick=0.02):
    """시그니처 해치: 45°(↗) 줄무늬를 사각형에 클리핑해 자유형 1개(다중 윤곽)로 만든다. 위상은 전역 고정."""
    rect = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    step, band = pitch * R2, thick * R2
    c = math.floor((x + y) / step) * step - step
    polys = []
    while c < x + w + y + h:
        c1, c2 = c, c + band
        pg = _clip(rect, lambda p_: p_[0] + p_[1] - c1)
        if pg:
            pg = _clip(pg, lambda p_: c2 - (p_[0] + p_[1]))
        if len(pg) >= 3:
            ar = 0.5 * abs(sum(pg[i][0] * pg[(i + 1) % len(pg)][1] - pg[(i + 1) % len(pg)][0] * pg[i][1]
                               for i in range(len(pg))))
            if ar > 1e-5:
                polys.append(pg)
        c += step
    fb = s.shapes.build_freeform(E(polys[0][0][0]), E(polys[0][0][1]), scale=1.0)
    for k, pg in enumerate(polys):
        if k:
            fb.move_to(E(pg[0][0]), E(pg[0][1]))
        fb.add_line_segments([(E(a), E(b)) for a, b in pg[1:]], close=True)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    set_fill(sh, color)
    sh.line.fill.background()
    sh.name = "hatch"
    return sh


def outline_text(tb, color=WH, w=1.5):
    """런 글자를 외곽선만 남긴다(rPr: ln → noFill → latin/ea/cs 순서)."""
    for r in tb.text_frame._txBody.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        for tag in ("a:solidFill", "a:noFill", "a:ln"):
            for el in rPr.findall(qn(tag)):
                rPr.remove(el)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(Pt(w))))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        rPr.insert(0, ln)
        ln.addnext(etree.Element(qn("a:noFill")))


def tri(s, x, y, w, h, fill=None, ln=None, lw=1.0):
    return box(s, x, y, w, h, fill=fill, line=ln, lw=lw, shape="tri")


def tag(s, xr, y, level, dark=False):
    lab = {"경보": "경보  ALERT", "주의": "주의  WATCH", "정상": "정상  NORMAL"}[level]
    if level == "경보":
        fc, lc, tc = (WH if dark else INK), None, (INK if dark else WH)
    elif level == "주의":
        fc, lc, tc = (INK if dark else WH), (WH if dark else INK), (WH if dark else INK)
    else:
        fc, lc, tc = None, LT, (LT if dark else MID)
    st = S("bold", 7.5, tc, spc=0.8)
    tw = text_fit_w(P(lab, st))
    w = 0.34 + tw + 0.1
    x = xr - w
    box(s, x, y, w, 0.24, fill=fc, line=lc, lw=1.0)
    if level == "정상":
        box(s, x + 0.11, y + 0.07, 0.1, 0.1, fill=None, line=tc, lw=1.0)
    else:
        tri(s, x + 0.09, y + 0.055, 0.15, 0.13, fill=(tc if level == "경보" else None),
            ln=(None if level == "경보" else tc))
    text(s, x + 0.31, y, tw + 0.1, 0.24, P(lab, st), anchor="m", wrap=False, check=False)
    return x


def kicker(s, sec=None, label=None, dark=False):
    c1, c2, c3 = (WH, LT, LT) if dark else (INK, DK, MID)
    if sec is not None:
        n, en, ko = SECTIONS[sec]
        runs = [(n, S("black", 9, c1)), ("   " + en, S("bold", 8, c2, spc=1.6)),
                ("   ·   " + (label or ko), S("med", 8.5, c3))]
    else:
        runs = [(label, S("bold", 8, c2, spc=1.6))]
    text(s, ML, 0.34, 8.5, 0.26, P(runs), anchor="m", wrap=False, check=False)


def source(s, note, src, dark=False):
    a, b = (S("bold", 7.5, LT), S("reg", 7.5, MID)) if dark else (T_SRCB, T_SRC)
    text(s, ML, 6.9, 7.1, 0.44, [P([("주: ", a), (note, b)], ls=1.15), P([("출처: ", a), (src, b)], ls=1.15)])


def body(title, notes, sec=None, label=None, level=None, layout=L_BODY, dark=False):
    s = D.slide(layout, notes=notes)
    st = S("xbold", 24, WH if dark else INK, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.08))
    _check_fit(P(title, st, ls=1.08), CW, 0.92, label="title")
    kicker(s, sec, label, dark)
    if level:
        tag(s, CR, 0.35, level, dark)
    return s


def big(s, x, base, runs, size, w=9.0):
    """거대 숫자: 기준선(base) 위치로 배치. Pretendard 상승부 0.952em."""
    em = size / 72.0
    return text(s, x, base - 0.952 * em, w, 1.25 * em, P(runs, ls=1.0), wrap=False, check=False)


def cat_axis(ch, size=8.5, color=DK, lw=1.0):
    axis_style(ch.category_axis, color, size, line=INK, lw=lw)
    ch.category_axis.tick_labels.font.bold = True


def patt(fmt, lw=0.75):
    fmt.fill.patterned()
    fmt.fill.pattern = MSO_PATTERN.WIDE_UPWARD_DIAGONAL
    fmt.fill.fore_color.rgb = rgb(INK)
    fmt.fill.back_color.rgb = rgb(WH)
    fmt.line.color.rgb = rgb(INK)
    fmt.line.width = Pt(lw)


def between(ch):
    for cb in ch._chartSpace.iter(qn("c:crossBetween")):
        cb.set("val", "between")


def hl(s, x1, x2, y, c=INK, w=0.75, dash=None):
    return line(s, x1, y, x2, y, c, w, dash=dash)


def vl(s, x, y1, y2, c=INK, w=0.75, dash=None):
    return line(s, x, y1, x, y2, c, w, dash=dash)


# ══════════════════════════════════════════════════════════════════════
# 01 표지
s = D.slide(L_COV, notes="[MR-01 표지 · 반전] 거대 영문 단어(STRESS)는 덱 주제어 1개로 교체하고 폭이 좌우 여백(0.7in)에 정확히 맞도록 크기를 조정한다. "
            "한도선(흰 4.5pt) 아래는 해치 구역이며, 제목은 반드시 검정 녹아웃 패널 안 플레이스홀더에 쓴다. 메타 3칸(작성·보고·문서)은 텍스트만 바꾼다.")
T(s, CR - 6.0, 0.43, 5.0, 0.26, "RISK COMMITTEE   ·   2026 Q4   ·   안건 제3호", S("bold", 8, LT, spc=1.4), a="r", anchor="m")
box(s, CR - 0.88, 0.43, 0.88, 0.26, fill=WH, paras=P("대외비", S("bold", 8.5, INK), a="c"), inset=0, inset_tb=0)
_sz = 240 * CW / text_fit_w(P("STRESS", S("black", 240, WH, spc=-6)))
_sz = math.floor(_sz * 2) / 2
_em = _sz / 72
text(s, ML - 0.06, 1.2 - (0.952 - 0.707) * _em, CW + 1.0, 1.25 * _em, P("STRESS", S("black", _sz, WH, spc=-6), ls=1.0),
     wrap=False, check=False)
T(s, ML, 3.70, 7.0, 0.24, "2027 GROUP STRESS TEST  —  3 SCENARIOS × 8 QUARTERS", S("bold", 9, WH, spc=1.6), anchor="m")
T(s, CR - 4.5, 3.86, 4.5, 0.22, "REGULATORY FLOOR   CET1 8.0%", S("bold", 8, LT, spc=1.4), a="r", anchor="m")
hatch(s, 0, 4.15, SW, SH - 4.15, DK, 0.16, 0.045)
line(s, 0, 4.15, SW, 4.15, WH, 4.5)
box(s, ML, 4.62, span(8), 2.42, fill=INK)
fill_tf(s.shapes.title.text_frame, P("2027 그룹 스트레스 테스트\n결과와 리스크 한도 재설정안", S("black", 30, WH, spc=-1.0), ls=1.08))
_check_fit(P("2027 그룹 스트레스 테스트\n결과와 리스크 한도 재설정안", S("black", 30, WH, spc=-1.0), ls=1.08), span(8) - 0.6, 1.15, label="cover")
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
fill_tf(sub.text_frame, P("그룹 리스크관리위원회 보고  ·  2026년 12월 8일", S("reg", 12, LT)))
to_front(s.shapes.title)
to_front(sub)
for k, (lab, val) in enumerate([("작성", "그룹리스크관리부"), ("보고", "그룹 CRO 정민혁"), ("문서", "HG-RC-26Q4-03")]):
    T(s, ML + 0.3 + k * 2.6, 6.55, 2.5, 0.24, [(lab + "   ", S("bold", 7.5, MID, spc=1.2)), (val, S("med", 9, WH))], anchor="m")

# 02 목차
s = D.slide(L_BLANK, notes="[MR-04 임팩트 · 백지 — 목차] 왼쪽 4열은 결의 안건 요약, 오른쪽 8열은 섹션 4행이다. 행 높이 1.46in와 맨 위 3pt 룰을 유지하고, "
            "섹션 번호·제목·포함 내용·쪽 번호를 교체한다. 경보 태그는 그 섹션에 경보 수준 결론이 있을 때만 단다.")
kicker(s, label="AGENDA  ·  안건 제3호")
T(s, ML, 0.80, span(4) + 0.3, 2.1, "오늘 결의할\n안건은\n세 건이다", S("black", 38, INK, spc=-1.4), ls=1.02)
hl(s, ML, ML + span(4), 3.02, INK, 3)
for k, (code, ttl, meta) in enumerate([("안건 3-1", "부동산 PF 한도 13.0 → 12.0조 원", "복합 위기 CET1 +0.5%p  ·  p.21"),
                                       ("안건 3-2", "해외 대체투자 신규 집행 중단", "복합 위기 CET1 +0.1%p  ·  p.21"),
                                       ("안건 3-3", "배당성향 상한 30%", "복합 위기 CET1 +0.3%p  ·  p.21")]):
    y = 3.2 + k * 0.82
    T(s, ML, y, 1.5, 0.2, code, S("bold", 7.5, DK, spc=1.4))
    T(s, ML, y + 0.21, span(4), 0.3, ttl, S("bold", 12, INK))
    T(s, ML, y + 0.51, span(4), 0.22, meta, S("reg", 9, MID))
    if k < 2:
        hl(s, ML, ML + span(4), y + 0.79, LT, 0.75)
T(s, ML, 6.12, span(4), 0.5, [P([("보고   ", S("bold", 7.5, MID, spc=1.2)), ("그룹 CRO 정민혁", S("med", 9, INK))]),
                             P([("작성   ", S("bold", 7.5, MID, spc=1.2)), ("그룹리스크관리부 리스크기획팀", S("med", 9, INK))], sb=2)])
x0 = cx(5)
for k, (n, ko, en, cont, pg, lv) in enumerate([
        ("01", "스트레스 테스트", "STRESS TEST", "시나리오 3개  ·  CET1 경로  ·  하락 요인 분해", 4, "경보"),
        ("02", "리스크 프로파일", "RISK PROFILE", "히트맵  ·  신용손실 분포  ·  PF 전이 경로", 9, "경보"),
        ("03", "한도와 조기경보", "LIMITS & EARLY WARNING", "PF 한도 96%  ·  한도 8개  ·  조기경보 지표 8개", 13, "경보"),
        ("04", "대응과 결의", "RESPONSE & DECISION", "위기 단계  ·  조치 효과  ·  로드맵  ·  결의 요청", 17, "주의")]):
    y0 = 0.72 + k * 1.46
    hl(s, x0, CR, y0, INK, 3 if k == 0 else 1.25)
    T(s, x0, y0 + 0.08, 1.5, 1.0, n, S("black", 56, INK, spc=-2.5), ls=1.0)
    T(s, x0 + 1.6, y0 + 0.2, 4.0, 0.42, ko, S("bold", 21, INK, spc=-0.4))
    T(s, x0 + 1.6, y0 + 0.66, 4.0, 0.2, en, S("bold", 7.5, MID, spc=1.8))
    T(s, x0 + 1.6, y0 + 0.9, 4.2, 0.24, cont, S("reg", 9.5, MID))
    T(s, CR - 1.0, y0 + 0.2, 1.0, 0.34, f"p.{pg:02d}", S("black", 14, INK), a="r")
    tag(s, CR, y0 + 0.68, lv)

# 03 요약
s = body("복합 위기에서도 자본은 버티지만 규제 최저선까지 여유는 0.3%p다 — 오늘 세 안건을 결의하면 여유가 1.2%p로 늘어난다",
         "[MR-02 본문 · 경고 헤드라인 — 요약] 왼쪽 검정 반전 블록은 결론 1개만 담는다(본문 6줄 이하). 오른쪽 3행은 영역 라벨·경고 태그·메시지·근거·큰 수치 순서다. "
         "행을 늘리지 말고 수치와 문장만 교체하며, 큰 수치는 같은 덱의 다른 장 값과 일치시킨다.",
         label="EXECUTIVE SUMMARY  ·  요약", level="경보")
box(s, ML, 1.95, span(4), 4.62, fill=INK)
T(s, ML + 0.28, 2.2, 3.3, 0.2, "CONCLUSION  ·  결론", S("bold", 8, LT, spc=1.6))
T(s, ML + 0.28, 2.55, 3.3, 2.6, "현재 자본으로 복합 위기를 견딘다. 다만 규제 최저선까지 남는 거리는 0.3%p다. "
  "세 안건을 결의하면 그 거리가 1.2%p로 늘어난다.", S("bold", 17, WH, spc=-0.3), ls=1.38)
hl(s, ML + 0.28, ML + span(4) - 0.28, 5.72, DK, 1)
T(s, ML + 0.28, 5.84, 3.3, 0.3, "결의 요청  —  안건 3건", S("bold", 12, WH))
T(s, ML + 0.28, 6.16, 3.3, 0.22, "PF 한도 축소 · 해외 대체 신규 중단 · 배당성향 상한  ·  p.21", S("reg", 8.5, LT))
xr0 = cx(4)
rows = [("01", "CAPITAL  ·  자본", "경보", "복합 위기에서 CET1은 12.8%에서 8.3%로 4.5%p 떨어진다",
         "규제 최저 8.0%까지 0.3%p  ·  내부 한도 10.0%는 6개 분기 하회(2027.2Q–2028.3Q)", "8.3%", "CET1 최저  ·  2028.2Q"),
        ("02", "LIMITS  ·  한도", "경보", "한도 8개 중 부동산 PF(96%)와 해외 대체투자(91%)가 경보선 90%를 넘었다",
         "조기경보 지표 8개: 경보 2  ·  주의 2  ·  정상 4", "96%", "PF 한도 소진율  ·  2026.9말"),
        ("03", "ACTION  ·  조치", "주의", "PF 한도 축소·해외 대체 신규 중단·배당성향 상한으로 최저치를 9.2%로 올린다",
         "규제 최저 대비 여유 0.3 → 1.2%p  ·  내부 한도 10.0%에는 0.8%p 못 미침", "+0.9%p", "CET1 최저치 개선폭")]
for k, (n, lab, lv, msg, sup, num, cap) in enumerate(rows):
    y0 = 1.95 + k * 1.54
    hl(s, xr0, CR, y0, INK, 3 if k == 0 else 1)
    T(s, xr0, y0 + 0.16, 0.4, 0.24, n, S("black", 11, INK), anchor="m")
    T(s, xr0 + 0.45, y0 + 0.16, 2.2, 0.24, lab, S("bold", 8, DK, spc=1.4), anchor="m")
    tag(s, xr0 + 0.45 + 2.0 + text_fit_w(P("경보  ALERT", S("bold", 7.5, INK, spc=0.8))) + 0.44, y0 + 0.16, lv)
    T(s, xr0 + 0.45, y0 + 0.52, 4.75, 0.52, msg, S("bold", 13.5, INK, spc=-0.2), ls=1.2)
    T(s, xr0 + 0.45, y0 + 1.08, 4.9, 0.36, sup, S("reg", 9, MID), ls=1.25)
    T(s, CR - 2.3, y0 + 0.22, 2.3, 0.75, num, S("black", 42, INK, spc=-1.5), a="r", ls=1.0)
    T(s, CR - 2.3, y0 + 1.04, 2.3, 0.22, cap, S("reg", 8.5, MID), a="r")
source(s, "CET1 = 보통주자본비율, 2026년 9월 말 실적 12.8% 기준. 최저치는 2026.4Q–2028.3Q 8개 분기 예측 중 최저",
       "그룹리스크관리부 스트레스 테스트 모형 v3.2(가상)")


# 간지 공용
def divider(i, desc, items, hh, keynum, notes):
    n, en, ko = SECTIONS[i]
    s = D.slide(L_DIV, notes=notes)
    T(s, CR - 4.0, 0.45, 4.0, 0.24, f"SECTION {n} / 04", S("bold", 8.5, LT, spc=1.8), a="r", anchor="m")
    ytop = SH - hh
    hatch(s, 0, ytop, SW, hh, DK, 0.16, 0.045)
    em = 320 / 72
    tb = text(s, 0.42, 6.55 - 0.952 * em, 7.0, 1.25 * em, P(n, S("black", 320, WH, spc=-8), ls=1.0), wrap=False, check=False)
    outline_text(tb, WH, 1.5)
    line(s, 0, ytop, SW, ytop, WH, 4.5)
    T(s, CR - 4.0, ytop - 0.33, 4.0, 0.24, keynum, S("bold", 9, WH, spc=1.0), a="r", anchor="m")
    T(s, cx(6), 1.08, span(6), 0.2, en, S("bold", 8, LT, spc=1.8))
    fill_tf(s.shapes.title.text_frame, P(ko, S("black", 48, WH, spc=-1.5), ls=1.0))
    _check_fit(P(ko, S("black", 48, WH, spc=-1.5), ls=1.0), span(6), 0.9, label="div title")
    bp = _ph(s, PP_PLACEHOLDER.BODY)[0]
    fill_tf(bp.text_frame, P(desc, S("reg", 12.5, LT), ls=1.4))
    _check_fit(P(desc, S("reg", 12.5, LT), ls=1.4), span(6), 0.75, label="div body")
    for k, (pg, ttl) in enumerate(items):
        y = 3.3 + k * 0.36
        hl(s, cx(6), CR, y, DK, 0.75)
        T(s, cx(6), y + 0.06, 0.6, 0.24, f"p.{pg:02d}", S("bold", 8.5, LT), anchor="m")
        T(s, cx(6) + 0.7, y + 0.06, span(6) - 0.7, 0.24, ttl, S("med", 11, WH), anchor="m")
    to_front(s.shapes.title)
    to_front(bp)
    return s


DIVNOTE = ("[MR-03 간지 · 한도선] 외곽선 거대 번호(320pt)·흰 한도선·해치 구역이 한 세트다. 해치 높이는 섹션마다 0.3in씩 올라가 위험 수위를 표현하니, "
           "섹션을 추가하면 1.7 → 2.0 → 2.3 → 2.6in 규칙을 잇는다. 제목·설명은 플레이스홀더, 포함 쪽 목록은 4행 이하로 교체한다.")
divider(0, "세 가지 거시 시나리오를 8개 분기 동안 적용해 그룹 CET1이 어디까지 내려가는지 본다.",
        [(5, "시나리오 설계 — 세 갈래의 충격"), (6, "규제 최저선까지 0.3%p"), (7, "CET1 경로 — 8개 분기"), (8, "하락 요인 분해")],
        1.7, "CET1 최저  8.3%", DIVNOTE)

# 05 시나리오 표
s = body("복합 위기 시나리오는 금리 4.25%, 주택가격 −18%, 환율 1,690원이 한꺼번에 오는 경우다",
         "[MR-02 본문 · 경고 헤드라인 — 시나리오 표] 네이티브 표, 가장 가혹한 시나리오 열만 머리글을 검정 반전한다. 결과 행(CET1 최저)은 3pt 룰로 분리하고 "
         "최악 값 셀 1개만 검정 채움이다. 변수 행은 6개 이하로 유지하고 값과 단위만 바꾼다.", sec=0, label="시나리오 설계", level="주의")
cw = [3.25, 1.0, 2.5, 2.5, 2.683]
rh = [0.66] + [0.5] * 6 + [0.66]
tb = Table(s, ML, 2.0, cw, rh)
hdr = [("변수", None), ("단위", None), ("기본", "BASELINE"), ("심각 — PF 충격", "SEVERE"), ("복합 위기", "COMBINED")]
for c, (ko, en) in enumerate(hdr):
    inv = c == 4
    col = WH if inv else INK
    paras = [P(ko, S("bold", 12, col), a=("l" if c < 2 else "r"))]
    if en:
        paras.append(P(en, S("bold", 7.5, LT if inv else MID, spc=1.6), a="r", sb=1))
    tb.cell(0, c, paras, anchor="b", ml=0.12, mr=0.18, mb=0.08)
    if inv:
        tb.fill(0, c, INK)
tb.hline(0, INK, 2.25)
tb.hline(0, INK, 3, side="T")
data = [("실질 GDP 성장률 (2027)", "%", "+1.9", MINUS + "0.8", MINUS + "2.4"),
        ("기준금리 정점", "%", "2.75", "3.50", "4.25"),
        ("주택가격 (2년 누적)", "%", "+1.5", MINUS + "12.0", MINUS + "18.0"),
        ("원/달러 환율 정점", "원", "1,380", "1,520", "1,690"),
        ("주가지수 (2년 누적)", "%", "+4", MINUS + "22", MINUS + "35"),
        ("부동산 PF 부실률 정점", "%", "3.2", "11.5", "16.0")]
for r, row in enumerate(data, start=1):
    for c, v in enumerate(row):
        st = S("bold" if c == 4 else ("med" if c == 0 else "reg"), 11.5 if c >= 2 else 11, INK if c != 1 else MID)
        tb.cell(r, c, P(v, st, a=("l" if c < 2 else "r")), ml=0.12, mr=0.18)
    tb.hline(r, LT, 0.75)
r = 7
tb.hline(r, INK, 3, side="T")
res = [("CET1 최저 (결과)", S("bold", 12, INK)), ("%", S("reg", 11, MID)),
       ("12.1  · 2028.1Q", S("bold", 13, INK)), ("9.4  · 2028.1Q", S("bold", 13, INK)), ("8.3  · 2028.2Q", S("black", 15, WH))]
for c, (v, st) in enumerate(res):
    tb.cell(r, c, P(v, st, a=("l" if c < 2 else "r")), ml=0.12, mr=0.18)
tb.fill(r, 4, INK)
tb.hline(r, INK, 1.5)
tb.finalize()
T(s, ML, 6.36, CW, 0.24, [("시나리오 강도   ", S("bold", 7.5, DK, spc=1.2)),
                         ("기본 = 2026년 11월 기관 합의 전망  ·  심각 = 1990년대 말 수준 부동산 충격  ·  복합 = 심각 + 금리·환율 동시 충격", S("reg", 8.5, MID))],
  anchor="m")
source(s, "예측 기간 2026.4Q–2028.3Q(8개 분기), 기준 2026년 9월 말. 부실률 = 요주의 이하 PF 비중",
       "그룹 경제연구소 시나리오 위원회(2026.11), 스트레스 테스트 모형 v3.2(가상)")

# 06 임팩트 — 0.3%p
s = body("복합 위기가 오면 규제 최저선까지 남는 거리는 0.3%p다",
         "[MR-05 임팩트 · 반전] 슬라이드의 결론 숫자 1개를 280pt로 놓고 단위는 100pt로 대비시킨다. 오른쪽 3행은 숫자의 근거(현재값·기준선·내부 한도)이고, "
         "하단 눈금자는 한도선 왼쪽을 해치로 채운다. 숫자를 바꾸면 눈금자 마커 위치 x = 0.7 + (값 − 7.0) ÷ 6.0 × 11.933in도 옮긴다.",
         sec=0, label="복합 위기 시나리오", level="경보", layout=L_INV, dark=True)
big(s, 0.5, 5.05, [("0.3", S("black", 280, WH, spc=-10)), ("%p", S("black", 100, WH, spc=-2))], 280, w=8.7)
for k, (lab, val, cap) in enumerate([("CET1 최저치", "8.3%", "복합 위기  ·  2028년 2분기"),
                                     ("규제 최저", "8.0%", "최저 4.5 + 보전 완충 2.5 + D-SIB 1.0"),
                                     ("내부 한도", "10.0%", "6개 분기 하회  ·  2027.2Q–2028.3Q")]):
    y = 2.05 + k * 0.98
    hl(s, 9.35, CR, y, WH if k == 0 else DK, 2.25 if k == 0 else 1)
    T(s, 9.35, y + 0.1, 3.28, 0.2, lab, S("bold", 8, LT, spc=1.4))
    T(s, 9.35, y + 0.3, 3.28, 0.46, val, S("black", 26, WH, spc=-0.8), ls=1.0)
    T(s, 9.35, y + 0.74, 3.28, 0.2, cap, S("reg", 8.5, LT))


def xr_(v):
    return ML + (v - 7.0) / 6.0 * CW


x8, x83, x10, x128 = xr_(8.0), xr_(8.3), xr_(10.0), xr_(12.8)
hatch(s, 0, 5.62, x8, 0.58, DK, 0.13, 0.04)
hl(s, 0, SW, 6.2, WH, 1)
for k in range(13):
    v = 7.0 + 0.5 * k
    vl(s, xr_(v), 6.2, 6.3 if k % 2 == 0 else 6.26, LT, 0.75)
    if k % 2 == 0:
        T(s, xr_(v) - 0.3, 6.33, 0.6, 0.2, f"{int(v)}%", S("bold", 8, LT), a="c")
vl(s, x10, 5.42, 6.2, LT, 1.25, dash="dash")
T(s, x10 + 0.1, 5.42, 2.0, 0.2, "내부 한도 10.0%", S("bold", 8.5, LT))
vl(s, x8, 5.38, 6.36, WH, 4.5)
T(s, x8 - 2.1, 5.36, 2.0, 0.2, "규제 최저 8.0%", S("bold", 8.5, WH), a="r")
hl(s, x8 + 0.05, x83, 5.52, WH, 1)
vl(s, x83, 5.52, 5.6, WH, 1)
T(s, (x8 + x83) / 2 - 0.45, 5.28, 0.9, 0.22, "0.3%p", S("black", 9.5, WH), a="c")
line(s, x128 - 0.12, 6.06, x83 + 0.16, 6.06, LT, 1, tail="triangle")
T(s, (x83 + x128) / 2 - 1.6, 5.82, 3.2, 0.2, "8개 분기 동안 " + MINUS + "4.5%p", S("bold", 8.5, LT), a="c")
box(s, x83 - 0.09, 6.11, 0.18, 0.18, fill=WH)
T(s, x83 + 0.16, 5.66, 2.0, 0.2, "최저 8.3%  ·  2028.2Q", S("bold", 8.5, WH))
box(s, x128 - 0.08, 6.12, 0.16, 0.16, fill=INK, line=WH, lw=1.25)
T(s, x128 - 2.65, 5.62, 2.5, 0.2, "기준 12.8%  ·  2026.9말", S("bold", 8.5, LT), a="r")
source(s, "CET1 기준치 12.8%는 2026년 9월 말 실적, 최저치는 복합 위기 시나리오 8개 분기 예측",
       "그룹 스트레스 테스트 모형 v3.2(가상)", dark=True)

# 07 히어로 라인 차트
s = body("복합 위기에서 CET1은 2028년 2분기 8.3%로 바닥을 찍고, 내부 한도 10.0%를 6개 분기 동안 밑돈다",
         "[MR-02 본문 · 경고 헤드라인 — 히어로 라인] 네이티브 라인 차트, 플롯 영역은 수동 레이아웃으로 고정돼 있다. 최악 시나리오만 잉크 3pt, 나머지는 회색 2단계(대시·실선)다. "
         "규제 최저선 아래는 해치 구역, 한도선·주석·끝 라벨은 도형이므로 데이터를 바꾸면 vy(v) = 플롯 상단 + 높이 × (14 − v) ÷ 8로 옮긴다.",
         sec=0, label="CET1 경로", level="경보")
Q = ["26.3Q", "26.4Q", "27.1Q", "27.2Q", "27.3Q", "27.4Q", "28.1Q", "28.2Q", "28.3Q"]
BASE = [12.8, 12.7, 12.5, 12.4, 12.3, 12.2, 12.1, 12.1, 12.2]
SEV = [12.8, 12.1, 11.2, 10.4, 9.8, 9.5, 9.4, 9.5, 9.7]
COMB = [12.8, 11.6, 10.4, 9.5, 8.9, 8.5, 8.4, 8.3, 8.6]
gx, gy, gw, gh = ML, 1.92, 9.75, 4.78
pl_ = (0.055, 0.03, 0.935, 0.87)
X, Y, W, H = gx + pl_[0] * gw, gy + pl_[1] * gh, pl_[2] * gw, pl_[3] * gh


def vy(v):
    return Y + H * (14 - v) / 8.0


def cxi(i):
    return X + W / 9 * (i + 0.5)


hatch(s, X, vy(8.0), W, vy(6.0) - vy(8.0), INK, 0.1, 0.014)
cd = CategoryChartData()
cd.categories = Q
cd.add_series("기본", BASE, number_format="0.0")
cd.add_series("심각 — PF 충격", SEV, number_format="0.0")
cd.add_series("복합 위기", COMB, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(gx), E(gy), E(gw), E(gh), cd).chart
chart_base(ch, 8.5, DK, plot_layout=pl_)
axis_style(ch.value_axis, MID, 8, visible=True)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale, ch.value_axis.major_unit = 6, 14, 2
ch.value_axis.tick_labels.number_format = '0"%"'
ch.value_axis.tick_labels.number_format_is_linked = False
cat_axis(ch, 8.5)
between(ch)
for sr, (c, w_, dash) in zip(ch.plots[0].series, [(LT, 2.0, None), (MID, 2.0, MSO_LINE_DASH_STYLE.DASH), (INK, 3.0, None)]):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(c)
    sr.format.line.width = Pt(w_)
    if dash:
        sr.format.line.dash_style = dash
    pt = sr.points[8]
    pt.marker.style = XL_MARKER_STYLE.SQUARE
    pt.marker.size = 7
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(c)
    pt.marker.format.line.fill.background()
pt = ch.plots[0].series[2].points[7]
pt.marker.style = XL_MARKER_STYLE.SQUARE
pt.marker.size = 10
pt.marker.format.fill.solid()
pt.marker.format.fill.fore_color.rgb = rgb(INK)
pt.marker.format.line.fill.background()
chart_fonts(ch)
hl(s, X, X + W, vy(8.0), INK, 3)
T(s, X + 0.08, vy(8.0) - 0.27, 2.2, 0.22, "규제 최저 8.0%", S("bold", 9, INK), anchor="m")
hl(s, X, X + W, vy(10.0), INK, 1.5, dash="dash")
T(s, X + 0.08, vy(10.0) - 0.27, 2.2, 0.22, "내부 한도 10.0%", S("bold", 9, INK), anchor="m")
yb = vy(10.0) - 0.35
hl(s, cxi(3), cxi(8), yb, INK, 1)
vl(s, cxi(3), yb, yb + 0.08, INK, 1)
vl(s, cxi(8), yb, yb + 0.08, INK, 1)
T(s, (cxi(3) + cxi(8)) / 2 - 2.4, yb - 0.25, 4.8, 0.22, "복합 위기  ·  내부 한도 하회 6개 분기 (2027.2Q–2028.3Q)", S("bold", 8.5, INK), a="c", anchor="m")
vl(s, cxi(7), vy(8.3) + 0.08, 5.44, INK, 1)
box(s, cxi(7) - 0.95, 5.44, 1.9, 0.6, fill=WH, line=INK, lw=1.25,
    paras=[P("최저 8.3%  ·  2028.2Q", S("bold", 10, INK)), P("규제 최저까지 0.3%p", S("reg", 8.5, DK))], anchor="m", inset=0.12)
T(s, cxi(6) - 0.3, vy(9.4) + 0.06, 0.6, 0.2, "9.4", S("bold", 8.5, MID), a="c")
T(s, cxi(0) - 0.35, vy(12.8) - 0.28, 0.7, 0.22, "12.8", S("bold", 9.5, INK), a="c")
for v, lab, c, st in [(12.2, "기본", MID, "bold"), (9.7, "심각 — PF 충격", DK, "bold"), (8.6, "복합 위기", INK, "black")]:
    T(s, X + W + 0.15, vy(v) - 0.13, 2.2, 0.26, [(f"{v:.1f}   ", S("black", 12, c)), (lab, S(st, 9, c))], anchor="m")
source(s, "보통주자본비율(CET1), 분기 말. 26.3Q는 실적, 이후는 예측. 세로축은 6%에서 시작(비율 추이 차트)",
       "그룹 스트레스 테스트 모형 v3.2(가상)  ·  시나리오 설계 p.05")

# 08 워터폴
s = body("CET1 하락 요인 5.5%p 중 3.1%p가 신용손실이다 — 그 대부분이 부동산 PF·건설 여신에서 나온다",
         "[MR-02 본문 · 경고 헤드라인 — 워터폴] 네이티브 누적 막대(투명 기준 계열). 합계는 잉크, 핵심 감소 요인 1개는 45° 해치, 나머지 감소는 라이트 그레이, 증가는 흰 채움 + 잉크 외곽선이다. "
         "값 라벨·점선 커넥터·브래킷은 도형이므로 데이터 변경 시 vy(v) = 2.442 + 3.604 × (1 − v ÷ 14)로 다시 놓는다.",
         sec=0, label="하락 요인 분해", level="경보")
cats = ["기준\n2026.9말", "신용손실", "시장손실", "운영·기타", "RWA 증가", "이익 유보", "최저\n2028.2Q"]
basev = [0, 9.7, 8.5, 8.2, 7.3, 7.3, 0]
valv = [12.8, 3.1, 1.2, 0.3, 0.9, 1.0, 8.3]
gx, gy, gw, gh = ML, 1.98, span(8), 4.62
pl_ = (0.01, 0.1, 0.98, 0.78)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준", basev, number_format="0.0")
cd.add_series("변동", valv, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(gx), E(gy), E(gw), E(gh), cd).chart
chart_base(ch, 8.5, DK, plot_layout=pl_)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 14
cat_axis(ch, 8.5)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 50, 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
for i in range(7):
    f = sv.points[i].format
    if i in (0, 6):
        fill_of(f, INK)
    elif i == 1:
        patt(f, 1.0)
    elif i == 5:
        fill_of(f, WH, line=INK, lw=1.25)
    else:
        fill_of(f, LT)
chart_fonts(ch)
cc, bw, vyw, (PX, PY, PW, PH) = bar_geom(gx, gy, gw, gh, pl_, 7, 50, 14)
labs = ["12.8", MINUS + "3.1", MINUS + "1.2", MINUS + "0.3", MINUS + "0.9", "+1.0", "8.3"]
for i in range(7):
    top = basev[i] + valv[i]
    st = S("black", 13, INK) if i in (0, 6) else S("bold", 11, INK if i == 1 else DK)
    T(s, cc(i) - 0.5, vyw(top) - 0.3, 1.0, 0.24, labs[i], st, a="c", anchor="b")
lv = [12.8, 9.7, 8.5, 8.2, 7.3, 8.3]
for i in range(6):
    hl(s, cc(i) + bw / 2, cc(i + 1) - bw / 2, vyw(lv[i]), MID, 0.75, dash="sysdash")
yb = vyw(12.8) - 0.5
hl(s, cc(1) - bw / 2, cc(4) + bw / 2, yb, INK, 1)
vl(s, cc(1) - bw / 2, yb, yb + 0.08, INK, 1)
vl(s, cc(4) + bw / 2, yb, yb + 0.08, INK, 1)
T(s, (cc(1) + cc(4)) / 2 - 1.2, yb - 0.27, 2.4, 0.22, "하락 요인  " + MINUS + "5.5%p", S("bold", 9, INK), a="c", anchor="m")
hl(s, PX, PX + PW, vyw(8.0), INK, 1.25, dash="dash")
T(s, cc(1) - bw / 2, vyw(8.0) + 0.04, 2.0, 0.2, "규제 최저 8.0%", S("bold", 8.5, INK))
xp = 9.29
wp = CR - xp
T(s, xp, 1.98, wp, 0.2, "SHARE OF DECLINE  ·  하락 요인 비중", S("bold", 8, DK, spc=1.4))
T(s, xp - 0.04, 2.2, wp, 1.35, [("56", S("black", 80, INK, spc=-3)), ("%", S("black", 32, INK))], ls=1.0)
T(s, xp, 3.52, wp, 0.26, "하락 요인 5.5%p 중 신용손실 3.1%p", S("bold", 10.5, INK))
segs = [(3.1, "h"), (1.2, LT), (0.9, LT), (0.3, LT)]
xx = xp
for k, (v, c) in enumerate(segs):
    ww = v / 5.5 * wp - (0.03 if k < 3 else 0)
    if c == "h":
        box(s, xx, 3.92, ww, 0.28, fill=WH)
        hatch(s, xx, 3.92, ww, 0.28, INK, 0.08, 0.016)
        box(s, xx, 3.92, ww, 0.28, fill=None, line=INK, lw=1)
    else:
        box(s, xx, 3.92, ww, 0.28, fill=c)
    xx += ww + 0.03
T(s, xp, 4.26, 1.9, 0.2, "신용 3.1", S("bold", 8.5, INK))
T(s, xp + 1.9, 4.26, wp - 1.9, 0.2, "시장 1.2 · RWA 0.9 · 운영 0.3", S("reg", 8, MID), a="r")
hl(s, xp, CR, 4.66, INK, 1)
T(s, xp, 4.8, wp, 1.85, [P("신용손실 3.1%p 가운데 1.9%p(61%)가 부동산 PF·건설 여신에서 나온다.", S("reg", 10, INK), ls=1.35),
                        P("시장손실 1.2%p는 주가지수 " + MINUS + "35% 충격에 따른 주식 평가손이 대부분이다.", S("reg", 10, INK), ls=1.35, sb=6),
                        P("RWA 증가 0.9%p는 차주 신용등급 하락에 따른 위험가중치 상승 효과다.", S("reg", 10, INK), ls=1.35, sb=6)])
source(s, "2026년 9월 말 CET1 12.8% 대비 복합 위기 최저 시점(2028.2Q) 기준, 단위 %p",
       "그룹 스트레스 테스트 모형 v3.2(가상)")

# 09 간지 02
divider(1, "리스크 8개의 위치, 신용손실 분포의 꼬리, 그리고 PF 부실이 번지는 경로를 본다.",
        [(10, "리스크 히트맵과 레지스터"), (11, "신용손실 분포와 VaR"), (12, "PF 부실의 전이 경로")],
        2.0, "임계 리스크  2건", DIVNOTE)

# 10 히트맵 + 레지스터
s = body("임계 리스크는 2건 — 부동산 PF와 해외 대체투자가 한 분기 만에 가능성 한 단계씩 올라섰다",
         "[MR-02 본문 · 경고 헤드라인 — 히트맵] 5×5 도형 그리드, 점수(가능성×영향) 구간을 명도로 인코딩한다: 15+ 잉크, 10–14 해치, 5–9 페일, 1–4 흰색. "
         "리스크 칩(R1…)과 전 분기 위치(점선 칩)·이동 화살표는 도형이니 셀 좌표 x = 1.55 + (영향−1)×0.86, y = 2.08 + (5−가능성)×0.75로 옮긴다. 오른쪽 레지스터는 네이티브 표다.",
         sec=1, label="리스크 히트맵", level="경보")
gx0, gy0, cwd, chh = 1.55, 2.08, 0.86, 0.75


def cls(sc_):
    return "c" if sc_ >= 15 else ("h" if sc_ >= 10 else ("m" if sc_ >= 5 else "l"))


for L in range(1, 6):
    for I in range(1, 6):
        x, y = gx0 + (I - 1) * cwd + 0.02, gy0 + (5 - L) * chh + 0.02
        w_, h_ = cwd - 0.04, chh - 0.04
        k = cls(L * I)
        if k == "c":
            box(s, x, y, w_, h_, fill=INK)
        elif k == "m":
            box(s, x, y, w_, h_, fill=PALE)
        elif k == "h":
            box(s, x, y, w_, h_, fill=WH)
            hatch(s, x, y, w_, h_, INK, 0.09, 0.018)
            box(s, x, y, w_, h_, fill=None, line=LT, lw=0.75)
            box(s, x + 0.04, y + 0.04, 0.24, 0.17, fill=WH)
        else:
            box(s, x, y, w_, h_, fill=WH, line=LT, lw=0.75)
        T(s, x + 0.05, y + 0.04, 0.3, 0.16, str(L * I), S("bold", 7, WH if k == "c" else MID), anchor="m")
for L in range(1, 6):
    T(s, 1.15, gy0 + (5 - L) * chh, 0.3, chh, str(L), S("black", 10, INK), a="r", anchor="m")
    T(s, gx0 + (L - 1) * cwd, gy0 + 5 * chh + 0.05, cwd, 0.22, str(L), S("black", 10, INK), a="c")
text(s, 0.82 - 1.875, gy0 + 1.875 - 0.13, 3.75, 0.26, P("발생 가능성  LIKELIHOOD  →", S("bold", 8, DK, spc=1.4), a="c"),
     anchor="m", rot=270, wrap=False, check=False)
T(s, gx0, gy0 + 5 * chh + 0.3, 4.3, 0.22, "영향도  IMPACT  →", S("bold", 8, DK, spc=1.4), a="c")


def cell_c(L, I, pos=0.5):
    return gx0 + (I - 1) * cwd + cwd * pos, gy0 + (5 - L) * chh + chh / 2 + 0.06


def chip(rid, L, I, pos=0.5, prev=False):
    mx, my = cell_c(L, I, pos)
    dark = cls(L * I) == "c"
    if prev:
        box(s, mx - 0.17, my - 0.12, 0.34, 0.24, fill=None if dark else WH, line=WH if dark else INK, lw=1, dash="dash",
            paras=P(rid, S("bold", 7.5, LT if dark else MID), a="c"), inset=0, inset_tb=0)
    else:
        box(s, mx - 0.17, my - 0.12, 0.34, 0.24, fill=WH if dark else INK,
            paras=P(rid, S("black", 8.5, INK if dark else WH), a="c"), inset=0, inset_tb=0)
    return mx, my


chip("R1", 4, 5, 0.28)
chip("R1", 3, 5, 0.28, prev=True)
chip("R8", 3, 5, 0.72)
chip("R8", 2, 5, 0.72, prev=True)
chip("R3", 2, 5, 0.28)
chip("R2", 3, 4)
chip("R4", 4, 3)
chip("R5", 3, 3)
chip("R6", 2, 3)
chip("R7", 2, 2)
m1x, m1y = cell_c(3, 5, 0.28)
line(s, m1x, m1y - 0.13, m1x, cell_c(4, 5, 0.28)[1] + 0.14, WH, 1.5, tail="triangle")
m8x, m8y = cell_c(2, 5, 0.72)
yb_ = gy0 + 3 * chh
line(s, m8x, m8y - 0.13, m8x, yb_, INK, 1.5)
line(s, m8x, yb_, m8x, cell_c(3, 5, 0.72)[1] + 0.14, WH, 1.5, tail="triangle")
mx6, my6 = cell_c(2, 3)
T(s, mx6 + 0.18, my6 - 0.1, 0.4, 0.2, "NEW", S("bold", 6.5, DK, spc=0.6), anchor="m")
rx = 6.97
cw = [0.48, 1.95, 0.62, 0.55, 0.62, 0.6, CR - rx - 4.82]
tb = Table(s, rx, gy0, cw, [0.42] * 9)
for c, h_ in enumerate(["ID", "리스크", "가능성", "영향", "점수", "등급", "담당"]):
    tb.cell(0, c, P(h_, S("bold", 8.5, DK), a=("l" if c in (0, 1, 6) else "c")), anchor="b", mb=0.06)
tb.hline(0, INK, 3, side="T")
tb.hline(0, INK, 2.25)
reg = [("R1", "부동산 PF 부실 확대", 4, 5, "여신리스크부"), ("R8", "해외 대체투자 손상", 3, 5, "투자리스크부"),
       ("R2", "금리 재상승·조달비용", 3, 4, "ALM부"), ("R4", "자영업자 대출 연체", 4, 3, "여신리스크부"),
       ("R3", "환율 급등·외화유동성", 2, 5, "자금부"), ("R5", "사이버 침해·IT 장애", 3, 3, "정보보호부"),
       ("R6", "AI 신용평가 모형", 2, 3, "모형검증팀"), ("R7", "기후 전환 리스크", 2, 2, "ESG전략팀")]
GR = {"c": "임계", "h": "높음", "m": "중간", "l": "낮음"}
for r, (rid, nm, L, I, own) in enumerate(reg, start=1):
    k = cls(L * I)
    tb.cell(r, 0, P(rid, S("black", 9.5, INK)))
    tb.cell(r, 1, P(nm, S("med", 9.5, INK)))
    tb.cell(r, 2, P(str(L), S("reg", 9.5, INK), a="c"))
    tb.cell(r, 3, P(str(I), S("reg", 9.5, INK), a="c"))
    tb.cell(r, 4, P(str(L * I), S("black", 10, INK), a="c"))
    tb.cell(r, 5, P(GR[k], S("bold" if k in "ch" else "reg", 9, WH if k == "c" else (INK if k == "h" else MID)), a="c"))
    if k == "c":
        tb.fill(r, 5, INK)
    tb.cell(r, 6, P(own, S("reg", 8.5, MID)))
    tb.hline(r, LT if r < 8 else INK, 0.5 if r < 8 else 1.5)
tb.finalize()
lx = rx
ly = 6.12
for kind, lab in [("c", "임계 15+"), ("h", "높음 10–14"), ("m", "중간 5–9"), ("l", "낮음 1–4"), ("p", "전 분기 위치")]:
    if kind == "c":
        box(s, lx, ly + 0.03, 0.22, 0.15, fill=INK)
    elif kind == "m":
        box(s, lx, ly + 0.03, 0.22, 0.15, fill=PALE)
    elif kind == "h":
        hatch(s, lx, ly + 0.03, 0.22, 0.15, INK, 0.06, 0.014)
        box(s, lx, ly + 0.03, 0.22, 0.15, fill=None, line=LT, lw=0.75)
    elif kind == "l":
        box(s, lx, ly + 0.03, 0.22, 0.15, fill=WH, line=LT, lw=0.75)
    else:
        box(s, lx, ly + 0.03, 0.22, 0.15, fill=None, line=INK, lw=0.75, dash="dash")
    st = S("reg", 8, DK)
    tw = text_fit_w(P(lab, st))
    T(s, lx + 0.28, ly, tw + 0.05, 0.21, lab, st, anchor="m")
    lx += 0.28 + tw + 0.24
if lx > CR + 0.1:
    print("WARN legend overflow s10", round(lx, 2))
source(s, "가능성·영향 1~5점, 점수 = 가능성 × 영향. 점선 칩은 2026년 3분기 위치, R6은 이번 분기 신규 등재",
       "그룹 리스크 자가평가(RCSA) 2026년 4분기, 계열사 리스크 담당 워크숍(가상)")

# 11 손실 분포
s = body("1년 신용손실의 99% 지점은 3.0조 원 — 복합 위기의 2년 누적 신용손실과 같은 크기다",
         "[MR-02 본문 · 경고 헤드라인 — 분포 히스토그램] 네이티브 세로 막대, 간격 20%. 꼬리 구간 막대만 45° 해치 패턴 채움이고 몸통은 라이트 그레이 한 단계다. "
         "EL·VaR 세로선은 도형이며 손실값 v의 x = 플롯 왼쪽 + (v ÷ 구간 폭) × 슬롯 폭으로 계산한다. 구간 수를 바꾸면 해치 대상 point 인덱스도 다시 지정한다.",
         sec=1, label="신용손실 분포", level="주의")
bins = ["0–0.4", "0.4–0.8", "0.8–1.2", "1.2–1.6", "1.6–2.0", "2.0–2.4", "2.4–2.8", "2.8–3.2", "3.2–3.6", "3.6+"]
freq = [6.0, 24.0, 28.0, 19.0, 11.5, 6.4, 3.5, 1.2, 0.3, 0.1]
gx, gy, gw, gh = ML, 2.2, span(8), 4.4
pl_ = (0.02, 0.17, 0.96, 0.71)
cd = CategoryChartData()
cd.categories = bins
cd.add_series("발생 빈도", freq, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(gx), E(gy), E(gw), E(gh), cd).chart
chart_base(ch, 8.5, DK, plot_layout=pl_)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 32
cat_axis(ch, 8)
pl = ch.plots[0]
pl.gap_width = 20
sr = pl.series[0]
fill_of(sr.format, LT)
for i in (7, 8, 9):
    patt(sr.points[i].format, 1.0)
dl = sr.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = "0.0"
dl.number_format_is_linked = False
dl.font.size = Pt(9)
dl.font.bold = True
dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
cc, bw, vyh, (PX, PY, PW, PH) = bar_geom(gx, gy, gw, gh, pl_, 10, 20, 32)
cwl = PW / 10


def xl_(v):
    return PX + v / 0.4 * cwl


for v, lw_, c, dash, lab, side in [(1.2, 1.25, MID, "dash", "기대손실 EL\n1.2조 원", "r"),
                                   (3.0, 2.25, INK, None, "VaR 99%\n3.0조 원", "l"),
                                   (3.6, 1.0, INK, None, "VaR 99.9%\n3.6조 원", "r")]:
    vl(s, xl_(v), PY - 0.42, PY + PH, c, lw_, dash=dash)
    xx = xl_(v) + 0.06 if side == "r" else xl_(v) - 1.16
    T(s, xx, PY - 0.42, 1.1, 0.38, [P(lab.split("\n")[0], S("bold", 8.5, c), a=side),
                                    P(lab.split("\n")[1], S("black", 9.5, INK), a=side)], ls=1.05)
yb = PY - 0.6
hl(s, xl_(1.2), xl_(3.6), yb, INK, 1)
vl(s, xl_(1.2), yb, yb + 0.08, INK, 1)
vl(s, xl_(3.6), yb, yb + 0.08, INK, 1)
T(s, (xl_(1.2) + xl_(3.6)) / 2 - 2.0, yb - 0.27, 4.0, 0.22, "비기대손실 UL = 3.6 " + MINUS + " 1.2 = 2.4조 원  →  경제적 자본",
  S("bold", 8.5, INK), a="c", anchor="m")
T(s, PX, PY + PH + 0.3, 3.0, 0.2, "손실 구간 (조 원)  ·  막대 = 발생 빈도 (%)", S("reg", 8, MID))
xp = 9.29
wp = CR - xp
T(s, xp, 2.0, wp, 0.2, "STRESS vs DISTRIBUTION  ·  비교", S("bold", 8, DK, spc=1.4))
hl(s, xp, CR, 2.3, INK, 3)
cmp_ = [("기대손실 EL", 1.2, "l"), ("1년 VaR 99%", 3.0, "k"), ("복합 위기 2년 누적", 3.0, "h"), ("1년 VaR 99.9%", 3.6, "o")]
for k, (lab, v, kind) in enumerate(cmp_):
    y = 2.45 + k * 0.62
    T(s, xp, y, wp, 0.2, lab, S("bold", 8.5, INK if kind in "kh" else DK))
    bl = v / 3.6 * (wp - 0.75)
    if kind == "l":
        box(s, xp, y + 0.24, bl, 0.2, fill=LT)
    elif kind == "k":
        box(s, xp, y + 0.24, bl, 0.2, fill=INK)
    elif kind == "h":
        box(s, xp, y + 0.24, bl, 0.2, fill=WH)
        hatch(s, xp, y + 0.24, bl, 0.2, INK, 0.08, 0.016)
        box(s, xp, y + 0.24, bl, 0.2, fill=None, line=INK, lw=1)
    else:
        box(s, xp, y + 0.24, bl, 0.2, fill=None, line=INK, lw=1)
    T(s, xp + bl + 0.08, y + 0.22, 0.7, 0.24, f"{v:.1f}", S("black", 11, INK), anchor="m")
hl(s, xp, CR, 5.0, INK, 1)
T(s, xp, 5.12, wp, 1.5, [P("경제적 자본 2.4조 원은 CET1 12.5조 원의 19%다.", S("reg", 10, INK), ls=1.35),
                        P("2.8조 원 이상 꼬리 구간의 확률은 1.6%다.", S("reg", 10, INK), ls=1.35, sb=6)])
source(s, "1년 보유기간, 몬테카를로 10만 회, 신용 EAD 142조 원. 복합 위기 신용손실 = RWA 98.0조 원 × 3.1%p",
       "그룹 경제적 자본 모형 v2.4, 스트레스 테스트 모형 v3.2(가상)")

# 12 전이 경로
s = body("PF 부실은 다섯 단계를 거쳐 그룹 유동성까지 번진다 — 단계마다 차단 장치를 하나씩 둔다",
         "[MR-02 본문 · 경고 헤드라인 — 전이 경로] 위 레인은 전이 단계(직각 노드 + 2pt 직교 화살표), 시작 노드만 검정 반전이다. 3pt 방화벽 룰 아래 레인은 단계별 차단 장치이며, "
         "T자 막대가 달린 세로선이 '막는다'는 뜻이다. 단계는 4~6개로 조정하고 노드 폭 = (11.933 − (n−1)×0.38) ÷ n을 지킨다.",
         sec=1, label="PF 전이 경로", level="경보")
n5 = 5
gap = 0.38
nw = (CW - (n5 - 1) * gap) / n5
T(s, ML, 1.95, 6, 0.2, "TRANSMISSION  ·  전이 경로 (복합 위기)", S("bold", 8, DK, spc=1.4))
stages = [("부동산 PF 부실", "부실률 3.2% → 16.0%", "익스포저 12.5조 원"),
          ("시공사 유동성 경색", "건설 업종 17.6조 원", "한도 소진율 88%"),
          ("2금융 계열사 손실", "저축은행·캐피탈", "PF 비중 27%"),
          ("그룹 조달비용 상승", "회사채 스프레드 +180bp", "이자비용 +0.42조 원/년"),
          ("유동성 비율 하락", "원화 LCR 104% → 97%", "경보선 100% 하회")]
lags = ["1Q", "1Q", "2Q", "1Q"]
ny, nh = 2.3, 1.4
for i, (nm, m1, m2) in enumerate(stages):
    x = ML + i * (nw + gap)
    inv = i == 0
    box(s, x, ny, nw, nh, fill=INK if inv else WH, line=INK, lw=1.5)
    box(s, x, ny, 0.36, 0.36, fill=WH if inv else INK, paras=P(str(i + 1), S("black", 11, INK if inv else WH), a="c"),
        inset=0, inset_tb=0)
    T(s, x + 0.46, ny + 0.08, nw - 0.5, 0.2, f"STAGE {i + 1}", S("bold", 7.5, LT if inv else MID, spc=1.4), anchor="m")
    T(s, x + 0.16, ny + 0.5, nw - 0.3, 0.3, nm, S("bold", 12.5, WH if inv else INK, spc=-0.3))
    T(s, x + 0.16, ny + 0.88, nw - 0.3, 0.22, m1, S("med", 9.5, WH if inv else INK))
    T(s, x + 0.16, ny + 1.12, nw - 0.3, 0.22, m2, S("reg", 9, LT if inv else MID))
    if i < n5 - 1:
        line(s, x + nw, ny + nh / 2, x + nw + gap, ny + nh / 2, INK, 2, tail="triangle")
        T(s, x + nw - 0.05, ny + nh / 2 - 0.3, gap + 0.1, 0.2, lags[i], S("bold", 8, DK), a="c")
fy = 4.2
hl(s, ML, CR, fy, INK, 3)
box(s, ML, fy - 0.13, 1.9, 0.26, fill=INK, paras=P("FIREWALL  ·  차단 장치", S("bold", 7.5, WH, spc=1.2), a="c"), inset=0, inset_tb=0)
ctrls = [("PF 한도 13.0 → 12.0조 원", "2027년 말 익스포저 10.2조 원, 신규 약정 건별 300억 원 상한"),
         ("건설 업종 한도 20.0조 원 동결", "시공 능력 50위 밖 시공사 신규 보증 중단"),
         ("계열사 간 신용공여 상한 10%", "자기자본 대비, 저축은행·캐피탈 우선 적용"),
         ("1년 내 만기 조달 25% 이하", "현재 31% → 2027년 말 25%로 만기 분산"),
         ("비상조달계획 3단계 사전 승인", "원화 LCR 100% 하회 즉시 발동, 적격 담보 9.4조 원")]
owners = ["여신리스크부  ·  2027.01", "여신리스크부  ·  2027.01", "그룹 재무부  ·  2027.03", "자금부  ·  2027.12", "자금부  ·  승인 2026.12"]
for i, (c1, c2) in enumerate(ctrls):
    x = ML + i * (nw + gap)
    xm = x + nw / 2
    vl(s, xm, 4.55, ny + nh + 0.1, INK, 1.5)
    hl(s, xm - 0.2, xm + 0.2, ny + nh + 0.1, INK, 3)
    T(s, x, 4.62, nw, 0.2, f"C{i + 1}", S("black", 9, INK))
    T(s, x, 4.86, nw, 0.46, c1, S("bold", 10.5, INK, spc=-0.2), ls=1.2)
    T(s, x, 5.34, nw, 0.56, c2, S("reg", 8.5, MID), ls=1.3)
    hl(s, x, x + nw, 5.98, LT, 0.75)
    T(s, x, 6.06, nw, 0.22, [("주관   ", S("bold", 7.5, MID, spc=1.0)), (owners[i], S("bold", 8.5, DK))], anchor="m")
source(s, "복합 위기 시나리오 기준 전이 경로. 화살표 위 숫자는 직전 단계 대비 시차(분기)",
       "그룹 유동성 스트레스 모형, 계열사 PF 익스포저 집계 2026년 9월 말(가상)")

# 13 간지 03
divider(2, "한도 8개와 조기경보 지표 8개의 현재 위치를 주의선·경보선 기준으로 본다.",
        [(14, "부동산 PF 한도 96%"), (15, "한도 소진율 8개"), (16, "조기경보 지표 8개")],
        2.3, "경보 한도  2개", DIVNOTE)

# 14 임팩트 — 96% 게이지
s = D.slide(L_BLANK, notes="[MR-04 임팩트 · 백지 — 게이지] 거대 숫자(320pt)와 슬라이드 폭 전체를 쓰는 소진율 게이지가 한 세트다. 게이지는 왼쪽 끝에서 잘려 나가는 잉크 막대, "
            "경보선 너머 해치, 남은 여유는 흰 칸, 한도선은 4.5pt다. 값을 바꾸면 x(p) = 0.7 + p ÷ 100 × 11.933in로 막대 끝과 마커를 옮긴다.")
kicker(s, 2, "부동산 PF 익스포저 한도")
tag(s, CR, 0.35, "경보")
T(s, ML, 0.74, CW, 0.5, "부동산 PF 한도는 이미 96%가 찼다", S("xbold", 24, INK, spc=-0.6))
big(s, 0.5, 5.0, [("96", S("black", 320, INK, spc=-10)), ("%", S("black", 120, INK, spc=-2))], 320, w=7.5)
xp = 7.9
for k, (lab, val, cap) in enumerate([("사용액", "12.5조 원", "대출 + 지급보증 + 유동화 매입약정"),
                                     ("한도", "13.0조 원", "2026년 3월 위원회 승인"),
                                     ("경보선 초과", "+6%p", "경보 90%  ·  주의 80%")]):
    y = 1.9 + k * 0.86
    hl(s, xp, CR, y, INK, 3 if k == 0 else 1)
    T(s, xp, y + 0.12, 1.5, 0.2, lab, S("bold", 8, DK, spc=1.4))
    T(s, xp + 1.5, y + 0.06, CR - xp - 1.5, 0.44, val, S("black", 24, INK, spc=-0.6), a="r", ls=1.0)
    T(s, xp + 1.5, y + 0.52, CR - xp - 1.5, 0.2, cap, S("reg", 8.5, MID), a="r")
T(s, xp, 4.55, CR - xp, 0.26, "2026년 6월 말 89%에서 한 분기 만에 7%p 올랐다.", S("bold", 10.5, INK))


def xg(p):
    return ML + p / 100 * CW


gy1, gy2 = 5.62, 6.2
box(s, 0, gy1, xg(90), gy2 - gy1, fill=INK)
box(s, xg(90), gy1, xg(100) - xg(90), gy2 - gy1, fill=WH, line=INK, lw=1.5)
hatch(s, xg(90), gy1, xg(96) - xg(90), gy2 - gy1, INK, 0.11, 0.03)
vl(s, xg(96), gy1, gy2, INK, 1.5)
vl(s, xg(80), gy1, gy2, WH, 1)
vl(s, xg(100), 5.38, 6.42, INK, 4.5)
vl(s, xg(90), 5.38, gy1, INK, 1.5)
vl(s, xg(80), 5.42, gy1, MID, 1)
T(s, xg(80) - 0.9, 5.2, 0.85, 0.2, "주의 80%", S("bold", 8.5, MID), a="r")
T(s, xg(90) - 0.95, 5.2, 0.9, 0.2, "경보 90%", S("bold", 8.5, INK), a="r")
T(s, xg(100) - 0.9, 5.16, 0.9, 0.2, "한도 100%", S("black", 8.5, INK), a="r")
tri(s, xg(96) - 0.08, 6.26, 0.16, 0.13, fill=INK)
T(s, xg(96) - 2.6, 6.24, 2.45, 0.2, "현재 96%  ·  12.5조 원", S("bold", 8.5, INK), a="r")
T(s, ML, 6.26, 1.0, 0.2, "0%", S("bold", 8.5, MID))
T(s, xg(50) - 0.4, 6.26, 0.8, 0.2, "50%", S("bold", 8.5, MID), a="c")
source(s, "부동산 PF 익스포저 = 대출 + 지급보증 + 유동화증권 매입약정, 2026년 9월 말",
       "그룹 한도 관리 시스템(가상)")

# 15 한도 소진율 가로 막대
s = body("한도 8개 중 2개가 경보선 90%를, 2개가 주의선 80%를 넘었다",
         "[MR-02 본문 · 경고 헤드라인 — 한도 소진율] 네이티브 가로 막대(위가 1위). 막대 명도 = 상태: 경보 잉크, 주의 미드 그레이, 정상 라이트 그레이. 경보 구간(90–100%)은 차트 뒤 해치다. "
         "오른쪽 소진율·사용/한도·상태 열은 막대 중심에 맞춘 텍스트이니 행 수를 바꾸면 bar_geom(horizontal=True)로 다시 계산한다.",
         sec=2, label="한도 소진율", level="경보")
lim = [("부동산 PF 익스포저", 96, "12.5 / 13.0 조 원"), ("해외 대체투자", 91, "4.55 / 5.00 조 원"),
       ("건설 업종 집중", 88, "17.6 / 20.0 조 원"), ("자영업자 대출", 83, "24.9 / 30.0 조 원"),
       ("단일 차주 집중", 78, "1.95 / 2.50 조 원"), ("금리리스크 ΔEVE", 72, "1.08 / 1.50 조 원"),
       ("시장 VaR (99%, 1일)", 64, "192 / 300 억 원"), ("외화유동성 갭", 58, "2.9 / 5.0 억 달러")]
gx, gy, gw, gh = ML, 2.28, 7.0, 4.22
pl_ = (0.33, 0.0, 0.64, 1.0)
X, Y, W, H = gx + pl_[0] * gw, gy, pl_[2] * gw, gh


def xb(p):
    return X + p / 100 * W


hatch(s, xb(90), Y, xb(100) - xb(90), H, INK, 0.1, 0.014)
cd = CategoryChartData()
cd.categories = [a for a, _, _ in lim]
cd.add_series("소진율", [b for _, b, _ in lim], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(gx), E(gy), E(gw), E(gh), cd).chart
chart_base(ch, 9.5, DK, plot_layout=pl_)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
cat_axis(ch, 9.5)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 80
sr = pl.series[0]
for i, (_, v, _) in enumerate(lim):
    fill_of(sr.points[i].format, INK if v >= 90 else (MID if v >= 80 else LT))
chart_fonts(ch)
cy_, bh, _, _ = bar_geom(gx, gy, gw, gh, pl_, 8, 80, 100, horizontal=True)
slot = H / 8
for i in range(9):
    hl(s, ML, CR, Y + slot * i, INK if i in (0, 8) else PALE, 1.5 if i in (0, 8) else 0.5)
for p, c, w_, dash, lab in [(80, MID, 1.25, "dash", "80\n주의"), (90, INK, 1.5, None, "90\n경보"), (100, INK, 3, None, "100\n한도")]:
    vl(s, xb(p), Y - 0.04, Y + H, c, w_, dash=dash)
    T(s, xb(p) - 0.3, 1.86, 0.6, 0.38, [P(lab.split("\n")[0], S("black", 8.5, c), a="c"),
                                       P(lab.split("\n")[1], S("bold", 7.5, c), a="c")], ls=1.0)
T(s, ML, 2.02, 2.3, 0.2, "한도 항목", S("bold", 8, DK, spc=1.2))
T(s, 7.75, 2.02, 1.0, 0.2, "소진율", S("bold", 8, DK, spc=1.2), a="r")
T(s, 8.95, 2.02, 2.1, 0.2, "사용 / 한도", S("bold", 8, DK, spc=1.2), a="r")
T(s, 11.2, 2.02, CR - 11.2, 0.2, "상태", S("bold", 8, DK, spc=1.2), a="r")
for i, (_, v, amt) in enumerate(lim):
    yc = cy_(i)
    T(s, 7.75, yc - 0.15, 1.0, 0.3, f"{v}%", S("black", 14, INK if v >= 80 else DK), a="r", anchor="m")
    T(s, 8.95, yc - 0.12, 2.1, 0.24, amt, S("reg", 9.5, DK), a="r", anchor="m")
    tag(s, CR, yc - 0.12, "경보" if v >= 90 else ("주의" if v >= 80 else "정상"))
source(s, "소진율 = 사용액 ÷ 한도, 2026년 9월 말. 시장 VaR는 99%·1일 보유, 외화유동성 갭은 3개월 누적",
       "그룹 한도 관리 시스템(가상)")

# 16 조기경보 표
s = body("조기경보 지표 8개 중 경보 2개, 주의 2개 — 원화 LCR은 한 분기 만에 주의선 105% 아래로 내려왔다",
         "[MR-02 본문 · 경고 헤드라인 — 조기경보 표] 네이티브 표 + '위치' 열의 도형 게이지. 게이지는 지표별 눈금 범위에서 경보 구간을 해치로, 주의선은 가는 틱, 경보선은 굵은 틱, 현재값은 잉크 사각형이다. "
         "값을 바꾸면 GAUGE 목록의 (하한, 상한, 주의, 경보, 현재)만 고치고 다시 빌드한다.",
         sec=2, label="조기경보 지표", level="경보")
cw = [0.42, 2.55, 1.0, 1.0, 0.85, 0.85, 3.7, CR - ML - 10.37]
tb = Table(s, ML, 1.98, cw, [0.42] + [0.5] * 8)
for c, h_ in enumerate(["#", "지표", "현재", "직전 분기", "주의선", "경보선", "위치  (해치 = 경보 구간)", "상태"]):
    tb.cell(0, c, P(h_, S("bold", 8.5, DK), a=("l" if c in (0, 1, 6) else "r")), anchor="b", mb=0.06,
            mr=0.12 if c in (2, 3, 4, 5, 7) else 0.06)
tb.hline(0, INK, 3, side="T")
tb.hline(0, INK, 2.25)
EWI = [("그룹 CET1 비율", "낮을수록 위험  ·  분기 말", "12.8%", "13.1%", "11.0%", "10.0%", (8, 14, 11.0, 10.0, 12.8, False), "정상"),
       ("부동산 PF 한도 소진율", "높을수록 위험", "96%", "89%", "80%", "90%", (40, 110, 80, 90, 96, True), "경보"),
       ("해외 대체투자 한도 소진율", "높을수록 위험", "91%", "84%", "80%", "90%", (40, 110, 80, 90, 91, True), "경보"),
       ("자영업자 대출 연체율", "30일 이상  ·  높을수록 위험", "1.42%", "1.21%", "1.20%", "1.60%", (0.6, 2.0, 1.2, 1.6, 1.42, True), "주의"),
       ("원화 LCR", "낮을수록 위험", "104%", "109%", "105%", "100%", (90, 130, 105, 100, 104, False), "주의"),
       ("외화 LCR", "낮을수록 위험", "118%", "126%", "90%", "80%", (60, 140, 90, 80, 118, False), "정상"),
       ("고정이하여신비율 (NPL)", "높을수록 위험", "0.92%", "0.84%", "1.00%", "1.30%", (0.4, 1.6, 1.0, 1.3, 0.92, True), "정상"),
       ("시장 VaR 한도 소진율", "높을수록 위험", "64%", "58%", "80%", "90%", (40, 110, 80, 90, 64, True), "정상")]
gx0_ = ML + sum(cw[:6]) + 0.15
gw_ = cw[6] - 0.35
for r, (nm, sub, cur, prv, wn, al, g, stt) in enumerate(EWI, start=1):
    hot = stt != "정상"
    tb.cell(r, 0, P(f"{r:02d}", S("black", 9, INK)))
    tb.cell(r, 1, [P(nm, S("bold", 9.5, INK)), P(sub, S("reg", 7.5, MID), sb=1)])
    tb.cell(r, 2, P(cur, S("black" if hot else "bold", 11 if hot else 10, INK), a="r"), mr=0.12)
    tb.cell(r, 3, P(prv, S("reg", 9.5, MID), a="r"), mr=0.12)
    tb.cell(r, 4, P(wn, S("reg", 9.5, DK), a="r"), mr=0.12)
    tb.cell(r, 5, P(al, S("bold", 9.5, INK), a="r"), mr=0.12)
    tb.hline(r, LT if r < 8 else INK, 0.5 if r < 8 else 1.5)
    lo, hi, w_t, a_t, v, high_bad = g

    def gxp(val, lo=lo, hi=hi):
        return gx0_ + (val - lo) / (hi - lo) * gw_

    _, yy, _, hh_ = tb.cell_xy(r, 6)
    yc = yy + hh_ / 2
    hl(s, gx0_, gx0_ + gw_, yc, LT, 1)
    if high_bad:
        hatch(s, gxp(a_t), yc - 0.08, gxp(hi) - gxp(a_t), 0.16, INK, 0.07, 0.014)
    else:
        hatch(s, gxp(lo), yc - 0.08, gxp(a_t) - gxp(lo), 0.16, INK, 0.07, 0.014)
    vl(s, gxp(w_t), yc - 0.11, yc + 0.11, MID, 1)
    vl(s, gxp(a_t), yc - 0.13, yc + 0.13, INK, 2)
    box(s, gxp(v) - 0.07, yc - 0.07, 0.14, 0.14, fill=INK, line=WH, lw=0.75)
    _, yy, _, _ = tb.cell_xy(r, 7)
    tag(s, CR - 0.06, yc - 0.12, stt)
tb.finalize()
source(s, "주의·경보선은 2026년 3월 위원회 승인 기준, 값은 2026년 9월 말. 게이지 눈금 범위는 지표마다 다름",
       "그룹 조기경보 시스템(EWS)(가상)")

# 17 간지 04
divider(3, "위기 단계 규정에 따른 대응, 조치의 효과, 감축 일정과 결의 사항을 정리한다.",
        [(18, "위기 단계와 현재 위치"), (19, "조치 효과 — 전과 후"), (20, "2027 감축 로드맵"), (21, "결의 요청")],
        2.6, "조치 효과  +0.9%p", DIVNOTE)

# 18 위기 단계 사다리
s = body("PF·해외 대체투자는 지금 3단계 '경보'다 — 복합 위기가 오면 2028년 1분기에 5단계 '비상'까지 오른다",
         "[MR-02 본문 · 경고 헤드라인 — 위기 단계] 5단 계단 도형. 현재 단계만 검정 반전, 그 아래는 흰색·페일, 위 단계는 해치(5단계는 촘촘한 해치)로 '한도 너머'를 표현한다. "
         "해치 단계의 글은 흰 녹아웃 상자 안에 둔다. 현재 위치 표지(검정)·주의 표지(외곽선)는 해당 단계 위로 옮긴다.",
         sec=3, label="위기 단계", level="경보")
lv5 = [("1", "정상", "모든 지표 주의선 미만", "월간 모니터링\n리스크관리부 정례 보고"),
       ("2", "주의", "주의선 도달 · 소진율 80%", "주간 모니터링\n부서장 대응안 2주 내 제출"),
       ("3", "경보", "경보선 도달 · 소진율 90%", "CRO 보고 · 신규 취급 제한\n30일 내 감축 계획 상정"),
       ("4", "위기", "한도 초과 · CET1 9.0% 하회", "위원회 임시 소집\n신규 중단 · 자본 조치 검토"),
       ("5", "비상", "CET1 8.5%·LCR 95% 하회", "이사회 보고\n비상자본조달계획 발동")]
swd = CW / 5
base_y = 6.5
for i, (n, nm, trg, act) in enumerate(lv5):
    sx = ML + i * swd
    hgt = 1.55 + 0.5 * i
    top = base_y - hgt
    w_ = swd - 0.05
    if i == 0:
        box(s, sx, top, w_, hgt, fill=WH, line=INK, lw=1.5)
    elif i == 1:
        box(s, sx, top, w_, hgt, fill=PALE, line=INK, lw=1.5)
    elif i == 2:
        box(s, sx, top, w_, hgt, fill=INK)
    else:
        hatch(s, sx, top, w_, hgt, INK, 0.16 if i == 3 else 0.085, 0.03)
        box(s, sx, top, w_, hgt, fill=None, line=INK, lw=1.5)
        box(s, sx + 0.1, top + 0.1, w_ - 0.2, 1.38, fill=WH, line=INK, lw=0.75)
    inv = i == 2
    c1, c2, c3 = (WH, LT, LT) if inv else (INK, MID, DK)
    ins = 0.24 if i >= 3 else 0.16
    T(s, sx + ins, top + (0.2 if i >= 3 else 0.14), w_ - 2 * ins, 1.25,
      [P(f"LEVEL {n}", S("bold", 7.5, c2, spc=1.6)), P(nm, S("black", 21, c1, spc=-0.5), sb=1),
       P(trg, S("bold", 8.5, c1), sb=3), P(act, S("reg", 8.5, c3), ls=1.3, sb=3)])
x3 = ML + 2 * swd
box(s, x3, 3.46, 2.3, 0.3, fill=INK, paras=P("현재  ·  PF 96%  ·  해외 대체 91%", S("bold", 8, WH), a="l"), inset=0.1, inset_tb=0)
line(s, x3 + 0.25, 3.76, x3 + 0.25, 3.93, INK, 1.5, tail="triangle")
x2 = ML + swd
box(s, x2, 4.0, 2.3, 0.28, fill=WH, line=INK, lw=1, paras=P("연체율 1.42%  ·  원화 LCR 104%", S("bold", 7.5, INK), a="l"),
    inset=0.1, inset_tb=0)
line(s, x2 + 0.25, 4.28, x2 + 0.25, 4.43, INK, 1.5, tail="triangle")
for i, (q, cv) in [(3, ("2027.3Q", "8.9%")), (4, ("2028.1Q", "8.4%"))]:
    sx = ML + i * swd
    top = base_y - (1.55 + 0.5 * i)
    tri(s, sx, top - 0.3, 0.17, 0.15, fill=None, ln=INK, lw=1.25)
    T(s, sx + 0.25, top - 0.34, swd - 0.3, 0.22, f"복합 위기 시 {q} 진입  ·  CET1 {cv}", S("bold", 8, DK), anchor="m")
T(s, ML, 1.98, span(6), 0.2, "ESCALATION RULE  ·  단계 상향 규칙", S("bold", 8, DK, spc=1.4))
T(s, ML, 2.26, span(5), 1.1, [P("지표 하나라도 경보선에 닿으면 그 지표에 3단계를 적용한다. 그룹 단계는 지표 중 가장 높은 단계를 따른다.", S("reg", 10.5, INK), ls=1.38),
                             P("단계는 당일 올리고, 내릴 때는 2개 분기 연속 해소를 확인한다.", S("reg", 10.5, INK), ls=1.38, sb=4)])
source(s, "단계 판정은 지표 단위. CET1 경로는 p.07 복합 위기 시나리오",
       "그룹 위기관리 규정 제12조(2026년 3월 개정)(가상)")

# 19 전과 후 비교
s = body("세 가지 조치로 복합 위기 CET1 최저치는 8.3%에서 9.2%로 오른다 — 내부 한도 10.0%에는 여전히 0.8%p 못 미친다",
         "[MR-02 본문 · 경고 헤드라인 — 전후 비교] 왼쪽은 조치 목록과 효과(합계 행 3pt 룰), 오른쪽은 비교 열이다. 4px 세로 룰로 지표 열을 가르고, "
         "개선된 열(조치 후)만 검정 반전한다. 행은 6개 이하, 값 뒤 삼각형은 상태(채움 = 경보, 외곽선 = 주의)다.",
         sec=3, label="조치 효과", level="주의")
T(s, ML, 1.98, span(4), 0.2, "ACTIONS  ·  조치 3건", S("bold", 8, DK, spc=1.4))
acts = [("PF 한도 축소", "한도 13.0 → 12.0조 원\n익스포저 12.5 → 10.2조 원", "+0.5"),
        ("해외 대체 신규 중단", "4.55 → 4.0조 원\n만기 회수분 재투자 금지", "+0.1"),
        ("배당성향 상한 30%", "2027–2028 회계연도\n2025년 실적 34%", "+0.3")]
for k, (nm, det, ef) in enumerate(acts):
    y0 = 2.3 + k * 1.22
    hl(s, ML, ML + span(4), y0, INK if k == 0 else LT, 3 if k == 0 else 0.75)
    T(s, ML, y0 + 0.13, 0.5, 0.22, f"A{k + 1}", S("black", 10, INK), anchor="m")
    T(s, ML + 0.5, y0 + 0.1, 2.2, 0.3, nm, S("bold", 12.5, INK))
    T(s, ML + 0.5, y0 + 0.46, 2.1, 0.6, det, S("reg", 9, MID), ls=1.3)
    T(s, ML + 2.3, y0 + 0.06, span(4) - 2.3, 0.5, [(ef, S("black", 20, INK, spc=-0.5)), ("%p", S("black", 11, INK))], a="r")
hl(s, ML, ML + span(4), 5.98, INK, 2.25)
T(s, ML, 6.08, 1.5, 0.4, "합계", S("bold", 11, INK), anchor="m")
T(s, ML + 1.5, 6.02, span(4) - 1.5, 0.5, [("+0.9", S("black", 24, INK, spc=-0.6)), ("%p", S("black", 12, INK))], a="r")
mx0, bx0, ax0 = cx(5), 8.456, 10.644
box(s, 10.494, 1.98, CR - 10.494, 4.57, fill=INK)
vl(s, 8.306, 1.98, 6.55, INK, 3)
T(s, mx0, 2.42, 2.4, 0.2, "지표", S("bold", 8, DK, spc=1.4))
T(s, bx0, 2.06, 1.9, 0.36, "조치 전", S("bold", 17, INK))
T(s, bx0, 2.44, 1.9, 0.2, "BEFORE  ·  현재", S("bold", 7.5, MID, spc=1.6))
T(s, ax0, 2.06, 1.85, 0.36, "조치 후", S("bold", 17, WH))
T(s, ax0, 2.44, 1.85, 0.2, "AFTER  ·  2027년 말", S("bold", 7.5, LT, spc=1.6))
hl(s, mx0, 10.494, 2.75, INK, 2.25)
hl(s, 10.644, CR - 0.15, 2.75, WH, 1)
cmp_rows = [("CET1 최저 (복합 위기)", "8.3%", "9.2%", None),
            ("규제 최저 8.0% 대비", "+0.3%p", "+1.2%p", None),
            ("내부 한도 10.0% 대비", MINUS + "1.7%p", MINUS + "0.8%p", None),
            ("PF 익스포저 / 한도", "12.5 / 13.0조", "10.2 / 12.0조", None),
            ("PF 한도 소진율", "96%", "85%", ("경보", "주의")),
            ("해외 대체투자 소진율", "91%", "80%", ("경보", "주의"))]
for k, (lab, b, a_, stt) in enumerate(cmp_rows):
    y = 2.85 + k * 0.61
    T(s, mx0, y + 0.08, 2.45, 0.42, lab, S("bold", 10, INK), anchor="m")
    sb_ = S("black", 17, INK, spc=-0.4)
    sa_ = S("black", 17, WH, spc=-0.4)
    T(s, bx0, y + 0.06, 1.8, 0.46, b, sb_, anchor="m", ls=1.0)
    T(s, ax0, y + 0.06, 1.8, 0.46, a_, sa_, anchor="m", ls=1.0)
    if stt:
        tri(s, bx0 + text_fit_w(P(b, sb_)) + 0.12, y + 0.22, 0.17, 0.15, fill=INK)
        tri(s, ax0 + text_fit_w(P(a_, sa_)) + 0.12, y + 0.22, 0.17, 0.15, fill=None, ln=WH, lw=1.25)
    if k < 5:
        hl(s, mx0, 10.494, y + 0.61, LT, 0.75)
        hl(s, 10.644, CR - 0.15, y + 0.61, DK, 0.75)
source(s, "조치 효과는 복합 위기 시나리오 재산출(2026.11) 기준, 세 효과는 서로 독립으로 가정해 합산. 삼각형 채움 = 경보, 외곽선 = 주의",
       "그룹리스크관리부, 그룹 재무부(가상)")

# 20 로드맵 타임라인
s = body("감축은 2027년 말까지 분기마다 점검한다 — 신 한도 12.0조 원이 적용되는 7월이 가장 빠듯하다",
         "[MR-02 본문 · 경고 헤드라인 — 로드맵] 2레인 스윔레인. 위 레인은 2px 축 위 사각 마커(현재 = 큰 검정, 위험 이정표 = 삼각형)와 위·아래 교차 라벨, "
         "아래 레인은 점검 시점별 익스포저 막대(0 기준)와 계단식 한도선이다. 경보선(한도 90%)을 넘는 부분만 해치로 칠한다. 시점 x = 2.5 + 개월 × 0.66in.",
         sec=3, label="2027 감축 로드맵", level="주의")


def xm(m):
    return 2.5 + m * 0.66


for m, lab in [(0, "2026.12"), (3, "2027.03"), (6, "2027.06"), (9, "2027.09"), (12, "2027.12"), (15, "2028.03")]:
    T(s, xm(m) - 0.5, 1.92, 1.0, 0.2, lab, S("bold", 8.5, DK, spc=0.6), a="c")
    vl(s, xm(m), 2.16, 6.5, PALE, 0.75)
T(s, ML, 2.3, 1.6, 0.4, [P("MILESTONE", S("bold", 7.5, MID, spc=1.4)), P("이정표", S("bold", 11, INK))])
T(s, ML, 4.72, 1.6, 0.62, [P("EXPOSURE", S("bold", 7.5, MID, spc=1.4)), P("PF 익스포저", S("bold", 11, INK)),
                           P("조 원, 0 기준", S("reg", 8, MID))])
ay = 3.32
hl(s, 2.3, CR, ay, INK, 2.25)
hl(s, ML, CR, 4.55, LT, 0.75)
for m in (3, 6, 9, 12, 15):
    box(s, xm(m) - 0.08, ay - 0.08, 0.16, 0.16, fill=INK if m < 15 else WH, line=INK, lw=1.25)
box(s, xm(1) - 0.08, ay - 0.08, 0.16, 0.16, fill=INK)
box(s, xm(0) - 0.13, ay - 0.13, 0.26, 0.26, fill=INK)
tri(s, xm(7) - 0.13, ay - 0.14, 0.26, 0.22, fill=WH, ln=INK, lw=1.75)
above = [(0, "위원회 결의 — 현재", "안건 3건 의결, 신 한도 확정", "l"),
         (3, "1차 점검", "PF 11.8조 · 구 한도 대비 91%", "l"),
         (6, "2차 점검", "PF 11.0조 · 구 한도 대비 85%", "l"),
         (9, "3차 점검", "PF 10.6조 · 신 한도 대비 88%", "l"),
         (15, "2028 스트레스 테스트", "재산출 · 한도 재검토", "r")]
for m, h1, h2, al in above:
    x = xm(m) - 0.08 if al == "l" else xm(m) - 1.92
    T(s, x, 2.42, 2.0, 0.66, [P(h1, S("bold", 10, INK), a=al), P(h2, S("reg", 8.5, MID), a=al, sb=1)], anchor="b")
below = [(1, "신규 취급 제한 시행", "PF 건별 300억 원 상한 · 해외 대체 신규 중단", 3.6),
         (7, "신 한도 12.0조 원 적용", "같은 11.0조가 92%로 바뀐다 — 경보선 위", 2.9),
         (12, "목표 달성 점검", "PF 10.2조 · 85%  /  해외 대체 4.0조 · 80%", 2.3)]
for m, h1, h2, w_ in below:
    T(s, xm(m) - 0.08, 3.56, w_, 0.62, [P(h1, S("bold", 10, INK)), P(h2, S("reg", 8.5, MID), sb=1)])
by = 6.3


def yv(v):
    return by - v / 14.0 * 1.55


exp_ = [(0, 12.5, 13.0), (3, 11.8, 13.0), (6, 11.0, 13.0), (9, 10.6, 12.0), (12, 10.2, 12.0)]
for m, v, lm in exp_:
    x = xm(m) - 0.25
    wl = 0.9 * lm
    lo_top = min(v, wl)
    box(s, x, yv(lo_top), 0.5, by - yv(lo_top), fill=INK if m == 12 else LT)
    if v > wl:
        box(s, x, yv(v), 0.5, yv(wl) - yv(v), fill=WH)
        hatch(s, x, yv(v), 0.5, yv(wl) - yv(v), INK, 0.05, 0.012)
        box(s, x, yv(v), 0.5, yv(wl) - yv(v), fill=None, line=INK, lw=0.75)
    T(s, x + 0.56, (yv(v) + by) / 2 - 0.18, 1.2, 0.36, [P(f"{v:.1f}", S("black", 10, INK)), P(f"{round(v / lm * 100)}%", S("bold", 7.5, MID))], ls=1.0)
hl(s, 2.3, CR, by, INK, 1.5)
line(s, 2.3, yv(13.0), xm(7), yv(13.0), INK, 2.25)
line(s, xm(7), yv(13.0), xm(7), yv(12.0), INK, 2.25)
line(s, xm(7), yv(12.0), CR, yv(12.0), INK, 2.25)
T(s, 2.32, yv(13.0) - 0.24, 1.6, 0.2, "한도 13.0", S("black", 8.5, INK))
T(s, xm(12) + 0.6, yv(12.0) - 0.24, 1.6, 0.2, "신 한도 12.0", S("black", 8.5, INK))
line(s, 2.3, yv(11.7), xm(7), yv(11.7), MID, 1, dash="dash")
line(s, xm(7), yv(10.8), CR, yv(10.8), MID, 1, dash="dash")
T(s, CR - 1.4, yv(10.8) + 0.03, 1.4, 0.2, "경보선 90%", S("bold", 7.5, MID), a="r")
source(s, "신 한도 12.0조 원은 2027년 7월 1일 적용. 점검 시점 익스포저는 목표치, 비율은 해당 시점 한도 대비",
       "그룹리스크관리부 감축 계획(2026.11)(가상)")

# 21 결의 요청 표
s = body("위원회 결의 요청은 3건이다 — 원안대로 의결하면 2027년 1월부터 차례로 시행한다",
         "[MR-02 본문 · 경고 헤드라인 — 결의 표] 네이티브 표: 번호 · 안건 · 현행 · 변경안 · CET1 효과 · 시행 · 주관. 합계 행은 3pt 룰 위, 효과 합계만 검정 반전 셀이다. "
         "하단 검정 블록은 요청 문장 1개만 담는다. 안건이 늘면 행을 추가하고 합계를 다시 계산한다.",
         sec=3, label="결의 요청", level="경보")
cw = [0.5, 2.55, 1.95, 3.35, 1.2, 1.1, CR - ML - 10.65]
tb = Table(s, ML, 2.0, cw, [0.46, 0.86, 0.86, 0.86, 0.56])
for c, h_ in enumerate(["#", "안건", "현행", "변경안", "CET1 효과", "시행", "주관"]):
    tb.cell(0, c, P(h_, S("bold", 8.5, DK), a=("r" if c == 4 else "l")), anchor="b", mb=0.06, ml=0.1, mr=0.14)
tb.hline(0, INK, 3, side="T")
tb.hline(0, INK, 2.25)
dec = [("3-1", "부동산 PF 익스포저 한도 축소", "13.0조 원", "12.0조 원 (2027.7 적용)\n2027년 말 익스포저 10.2조 원", "+0.5%p", "2027.01", "여신리스크부"),
       ("3-2", "해외 대체투자 신규 집행 중단", "한도 5.0조 원 내 집행", "신규 중단, 만기 회수분 재투자 금지\n2027년 말 4.0조 원", "+0.1%p", "2027.01", "투자리스크부"),
       ("3-3", "배당성향 상한 설정", "상한 없음\n2025년 실적 34%", "2027–2028 회계연도 30% 상한", "+0.3%p", "2027.03 주총", "그룹 재무부")]
for r, row in enumerate(dec, start=1):
    for c, v in enumerate(row):
        if c == 0:
            st = S("black", 10, INK)
        elif c == 1:
            st = S("bold", 11, INK)
        elif c == 4:
            st = S("black", 14, INK)
        else:
            st = S("reg", 9.5, INK if c == 3 else DK)
        paras = [P(t_, st, a=("r" if c == 4 else "l"), ls=1.25) for t_ in v.split("\n")]
        tb.cell(r, c, paras, ml=0.1, mr=0.14)
    tb.hline(r, LT, 0.75)
tb.hline(4, INK, 3, side="T")
tb.cell(4, 1, P("합계", S("bold", 11, INK)), ml=0.1)
tb.cell(4, 3, P("복합 위기 CET1 최저 8.3% → 9.2%", S("bold", 10, INK)), ml=0.1)
tb.cell(4, 4, P("+0.9%p", S("black", 15, WH), a="r"), mr=0.14)
tb.fill(4, 4, INK)
tb.hline(4, INK, 1.5)
tb.finalize()
T(s, ML, 5.82, 1.6, 0.2, "VOTING  ·  의결 방식", S("bold", 8, DK, spc=1.4))
T(s, ML, 6.08, span(7), 0.5, "재적 위원 7인 중 과반 출석, 출석 위원 과반 찬성. 안건 3-2는 이해관계 위원 1인이 표결에서 빠진다.",
  S("reg", 10, INK), ls=1.35)
box(s, cx(8), 5.78, span(4), 0.84, fill=INK)
T(s, cx(8) + 0.22, 5.88, span(4) - 0.4, 0.2, "DECISION REQUESTED", S("bold", 7.5, LT, spc=1.6))
T(s, cx(8) + 0.22, 6.12, span(4) - 0.4, 0.34, "안건 3-1 · 3-2 · 3-3 원안 의결", S("bold", 13, WH))
source(s, "CET1 효과는 복합 위기 시나리오 최저치 기준, 세부는 p.19", "그룹리스크관리부(가상)")

# 22 마무리
s = D.slide(L_DIV, notes="[MR-03 간지 · 한도선 — 뒤표지] 간지 레이아웃을 재사용해 제목 플레이스홀더를 위로 옮겼다. 다음 일정 1개를 190pt 숫자로 두고, "
            "한도선 아래 해치 구역에 검정 녹아웃 패널(문의·문서·보안)을 얹는다. 날짜와 연락처만 교체한다.")
T(s, CR - 4.0, 0.45, 4.0, 0.24, "END OF REPORT", S("bold", 8.5, LT, spc=1.8), a="r", anchor="m")
hatch(s, 0, 5.3, SW, SH - 5.3, DK, 0.16, 0.045)
line(s, 0, 5.3, SW, 5.3, WH, 4.5)
ttl = s.shapes.title
ttl.left, ttl.top, ttl.width, ttl.height = E(ML), E(1.1), E(CW), E(0.5)
fill_tf(ttl.text_frame, P("다음 점검은 2027년 3월 위원회다", S("xbold", 24, WH, spc=-0.6)))
_check_fit(P("다음 점검은 2027년 3월 위원회다", S("xbold", 24, WH, spc=-0.6)), CW, 0.5, label="close title")
bp = _ph(s, PP_PLACEHOLDER.BODY)[0]
bp.left, bp.top, bp.width, bp.height = E(ML), E(4.62), E(CW), E(0.3)
fill_tf(bp.text_frame, P("1차 점검 목표 — PF 익스포저 11.8조 원, 구 한도 대비 91%, 해외 대체투자 신규 집행 0건", S("med", 13, WH)))
T(s, ML, 1.72, 4.0, 0.2, "NEXT CHECKPOINT", S("bold", 8.5, LT, spc=1.8))
big(s, ML - 0.05, 4.4, [("2027.03", S("black", 190, WH, spc=-6))], 190, w=12.0)
box(s, ML, 5.62, span(8), 1.5, fill=INK)
for k, (lab, l1, l2) in enumerate([("문의", "그룹리스크관리부 리스크기획팀", "내선 4417"),
                                   ("문서", "HG-RC-26Q4-03  ·  v1.2", "2026년 12월 8일"),
                                   ("보안", "대외비  ·  위원 한정", "회의 종료 후 회수")]):
    x = ML + 0.3 + k * 2.7
    T(s, x, 5.86, 2.6, 0.2, lab, S("bold", 7.5, MID, spc=1.4))
    T(s, x, 6.12, 2.6, 0.5, [P(l1, S("med", 10, WH)), P(l2, S("reg", 9, LT), sb=1)])
to_front(ttl)
to_front(bp)

# ── 저장 ─────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "agenda", "executive-summary", "section-01", "scenario-table", "impact-number", "hero-line-chart",
         "waterfall", "section-02", "risk-heatmap", "loss-distribution", "contagion-path", "section-03", "limit-gauge",
         "limit-bars", "early-warning-table", "section-04", "escalation-ladder", "before-after", "roadmap-timeline",
         "decision-table", "back-cover"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 6, 7, 10, 14, 17], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides", len(D.prs.slides))
from kit import WARN as _W
print("\n".join(_W) if _W else "no overflow warnings")
