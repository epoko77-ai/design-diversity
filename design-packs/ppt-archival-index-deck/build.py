# -*- coding: utf-8 -*-
"""ppt-archival-index-deck v5 — 국립 기록원 아카이브 디지털화 사업 중간보고 템플릿(21장)."""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, _strip_style, A_NS, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_PATTERN, MSO_LINE_DASH_STYLE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from lxml import etree

# ── 팔레트(원본 tokens.json 그대로 + 같은 계열 명도 단계) ──
INK, IDX, MUT, RUL, BOR = "33302A", "5A5448", "7A7468", "9A9180", "C9C0AC"
BG, SUR, SAL = "EFE9DD", "F6F2E8", "FBF8F0"
T1 = "E4DDCE"                                   # 베이지 한 단계 어둡게(뒤 카드)
L, R, CW = 0.6, 12.733, 12.133

SR = {w: face("sourceserif4", w, ea="notoserifkr") for w in (300, 400, 500, 600, 700)}
def sr(w, s, c=INK, **k): return S(SR[w], s, c, **k)
def mo(s, c=INK, b=False, **k): return S("monob" if b else "mono", s, c, **k)

D = Deck({"name": "Archival Index",
          "colors": {"dk1": INK, "lt1": SAL, "dk2": IDX, "lt2": BG, "accent1": INK, "accent2": IDX,
                     "accent3": MUT, "accent4": RUL, "accent5": BOR, "accent6": SUR, "hlink": IDX, "folHlink": MUT},
          "major": "Source Serif 4 SemiBold", "minor": "Source Serif 4"})

# 테마 한글(ea) 글꼴을 Noto Serif KR로 — 새로 입력한 한글도 세리프
tp = D.prs.slide_master.part.part_related_by(RT.THEME)
_root = etree.fromstring(tp.blob)
for kind, ea in (("majorFont", "Noto Serif KR SemiBold"), ("minorFont", "Noto Serif KR")):
    f = _root.find(".//a:fontScheme/a:" + kind, {"a": A_NS})
    f.find("a:ea", {"a": A_NS}).set("typeface", ea)
    for fo in f.findall("a:font", {"a": A_NS}):
        if fo.get("script") == "Hang":
            fo.set("typeface", ea)
tp._blob = etree.tostring(_root, xml_declaration=True, encoding="UTF-8", standalone=True)

LC, LB, LD, LP, LI = "01 표지 · 카드 서랍", "02 본문 · 색인 대장", "03 간지 · 잉크 탭", "04 빈 면 · 종이", "05 빈 면 · 잉크"
D.keep_layouts({0: LC, 2: LD, 5: LB, 6: LP, 7: LI})
for ph in list(D.layouts[LI].placeholders):
    ph._element.getparent().remove(ph._element)
bg(D.prs.slide_master, BG)
bg(D.layouts[LD], INK)
bg(D.layouts[LI], INK)


def ph_of(name, typ):
    return [p for p in D.layouts[name].placeholders if p.placeholder_format.type == typ][0]


style_placeholder(ph_of(LC, PP_PLACEHOLDER.CENTER_TITLE), 0.6, 0.9, 8.6, 1.6, 46, SR[600], INK, spc=-1.4, ls=1.02,
                  anchor="b", prompt="결론형 표지 제목 2줄")
style_placeholder(ph_of(LC, PP_PLACEHOLDER.SUBTITLE), 9.35, 0.98, 3.383, 1.5, 11.5, SR[400], IDX, ls=1.35,
                  anchor="t", prompt="사업명 · 발행 부서 · 일자")
style_placeholder(ph_of(LB, PP_PLACEHOLDER.TITLE), 0.6, 0.66, 12.133, 0.84, 23, SR[600], INK, spc=-0.5, ls=1.08,
                  anchor="b", prompt="결론 문장 제목 — 주어 + 수치 + 판단, 2줄 이내")
style_placeholder(ph_of(LD, PP_PLACEHOLDER.TITLE), 7.5, 1.32, 5.233, 0.95, 40, SR[600], BG, spc=-1.2, ls=1.0,
                  anchor="t", prompt="섹션 이름")
style_placeholder(ph_of(LD, PP_PLACEHOLDER.BODY), 7.5, 2.38, 5.233, 0.9, 14, SR[400], BOR, ls=1.35,
                  anchor="t", prompt="섹션 결론 한 문장")


def folio(shapes, x, y, w, h, c_num, c_lab):
    tb = shapes.add_textbox(E(x), E(y), E(w), E(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tx = tf._txBody
    for p in tx.findall(qn("a:p")):
        tx.remove(p)
    rp = lambda sz, c: (f'<a:rPr lang="en-US" sz="{sz}" b="0" spc="100"><a:solidFill><a:srgbClr val="{c}"/></a:solidFill>'
                        f'<a:latin typeface="IBM Plex Mono"/><a:ea typeface="Pretendard"/><a:cs typeface="IBM Plex Mono"/></a:rPr>')
    tx.append(etree.fromstring(
        f'<a:p xmlns:a="{A_NS}"><a:pPr algn="r"/><a:r>{rp(700, c_lab)}<a:t>FOL. </a:t></a:r>'
        f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{rp(900, c_num)}<a:t>‹#›</a:t></a:fld></a:p>'))
    return tb


DOC = "CNA-DIG-2026-07 · 디지털 전환 2차 사업 중간보고"
sc = D.scratch()
for name, dark in ((LB, False), (LP, False), (LI, True), (LD, True)):
    if name == LB:
        D.move_to_layout(line(sc, L, 1.56, R, 1.56, INK, 1.25), name)
        D.move_to_layout(line(sc, L, 1.615, R, 1.615, INK, 0.5), name)
    if name != LD:
        D.move_to_layout(line(sc, L, 6.9, R, 6.9, IDX if dark else BOR, 0.5), name)
    D.move_to_layout(text(sc, 7.0, 6.985, 4.75, 0.2, P(DOC, mo(7, RUL if dark else MUT), a="r")), name)
    D.move_to_layout(folio(sc.shapes, 11.9, 6.96, 0.833, 0.24, BG if dark else INK, RUL if dark else MUT), name)


# ───────────────────────── 로컬 헬퍼 ─────────────────────────
def hatch(s, rects, color, gap=0.075, lw=0.5):
    """45° 빗금(하나의 자유형 도형, 선분 여러 개). rects=[(x,y,w,h)]."""
    segs, step = [], gap * math.sqrt(2)
    for (x, y, w, h) in rects:
        c = x + y + step * 0.5
        while c < x + w + y + h:
            a, b = max(x, c - (y + h)), min(x + w, c - y)
            if b - a > 0.012:
                segs.append(((a, c - a), (b, c - b)))
            c += step
    if not segs:
        return None
    (p0, p1) = segs[0]
    fb = s.shapes.build_freeform(E(p0[0]), E(p0[1]), scale=1.0)
    fb.add_line_segments([(E(p1[0]), E(p1[1]))], close=False)
    for p0, p1 in segs[1:]:
        fb.move_to(E(p0[0]), E(p0[1]))
        fb.add_line_segments([(E(p1[0]), E(p1[1]))], close=False)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = Pt(lw)
    sh.name = "hatch"
    return sh


def tab(s, x, y, w, h, fill=None, ln=None, down=True, k=0.06, lw=0.75):
    pts = ([(x, y), (x + w, y), (x + w - k, y + h), (x + k, y + h)] if down else
           [(x + k, y), (x + w - k, y), (x + w, y + h), (x, y + h)])
    return poly(s, pts, fill=fill, line=ln, lw=lw)


SEC = ["소장", "진척", "이용", "보존"]
SECF = ["소장과 분류", "디지털화 진척", "이용과 공개", "보존 계획"]


def tracker(s, n, dark=False):
    w, g = 0.98, 0.06
    x0 = R - 4 * w - 3 * g
    for i, lab in enumerate(SEC):
        x, on = x0 + i * (w + g), (i + 1 == n)
        if on:
            tab(s, x, -0.03, w, 0.4, fill=BG if dark else INK)
        else:
            tab(s, x, -0.03, w, 0.4, ln=IDX if dark else RUL)
        c = (INK if dark else BG) if on else (RUL if dark else MUT)
        text(s, x, 0.07, w, 0.24, P(f"{i+1:02d} {lab}", mo(7.5, c, b=on), a="c"), anchor="m")


def kicker(s, t, dark=False):
    text(s, L, 0.25, 7.2, 0.24, P(t, mo(8, RUL if dark else MUT, spc=1.2)), anchor="m")


def title(s, t):
    pp = P(t, sr(600, 23, INK, spc=-0.5), ls=1.08)
    fill_tf(s.shapes.title.text_frame, pp)
    _check_fit(pp, 12.133, 0.84, label="title")


def foot(s, note, src, dark=False):
    c1, c2 = (BOR, RUL) if dark else (INK, MUT)
    text(s, L, 6.965, 6.3, 0.38, [P([("주  ", mo(7, c1, b=True)), (note, mo(7, c2))], ls=1.15),
                                  P([("출처  ", mo(7, c1, b=True)), (src, mo(7, c2))], ls=1.15)])


def figtab(s, x, y, w, code, ttl, unit="", dark=False):
    st = mo(7.5, INK if dark else BG, b=True, spc=0.8)
    tw = text_fit_w(P(code, st)) + 0.22
    box(s, x, y, tw, 0.25, fill=BG if dark else INK, paras=P(code, st, a="c"), inset=0.02, inset_tb=0)
    line(s, x, y + 0.25, x + w, y + 0.25, BG if dark else INK, 0.75)
    text(s, x + tw + 0.12, y - 0.04, w - tw - 0.12, 0.28,
         P([(ttl, sr(600, 11.5, BG if dark else INK)), ("   " + unit, sr(400, 9.5, RUL if dark else MUT))]), anchor="b")


def swatch(s, x, y, kind, d=0.17, dark=False):
    ink, paper = (BG, INK) if dark else (INK, SAL)
    if kind == "solid":
        box(s, x, y, d, d, fill=ink)
    elif kind == "hatch":
        box(s, x, y, d, d, line=ink, lw=0.75)
        hatch(s, [(x, y, d, d)], ink, gap=0.045, lw=0.5)
    elif kind == "outline":
        box(s, x, y, d, d, fill=None if dark else paper, line=ink, lw=0.75)
    elif kind == "dash":
        box(s, x, y, d, d, line=IDX if not dark else RUL, lw=0.75, dash="dash")
    elif kind == "mid":
        box(s, x, y, d, d, fill=RUL)
    elif kind == "light":
        box(s, x, y, d, d, fill=BOR)
    elif kind == "dots":
        b = box(s, x, y, d, d, line=ink, lw=0.5)
        b.fill.patterned(); b.fill.pattern = MSO_PATTERN.PERCENT_25
        b.fill.fore_color.rgb = rgb(INK); b.fill.back_color.rgb = rgb(SUR)


def tex(fmt, kind):
    """차트 텍스처 인코딩 — 색 대신 채움 질감."""
    if kind == "solid":
        fill_of(fmt, INK, line=BG, lw=1)
    elif kind == "hatch":
        fmt.fill.patterned(); fmt.fill.pattern = MSO_PATTERN.WIDE_UPWARD_DIAGONAL
        fmt.fill.fore_color.rgb = rgb(INK); fmt.fill.back_color.rgb = rgb(SUR)
        fmt.line.color.rgb = rgb(INK); fmt.line.width = Pt(0.75)
    elif kind == "dots":
        fmt.fill.patterned(); fmt.fill.pattern = MSO_PATTERN.PERCENT_25
        fmt.fill.fore_color.rgb = rgb(INK); fmt.fill.back_color.rgb = rgb(SUR)
        fmt.line.color.rgb = rgb(INK); fmt.line.width = Pt(0.75)
    elif kind == "outline":
        fill_of(fmt, SAL, line=INK, lw=0.75)
    elif kind == "dash":
        fill_of(fmt, BG, line=IDX, lw=0.75, dash="dash")
    elif kind == "mid":
        fill_of(fmt, RUL, line=BG, lw=1)
    elif kind == "light":
        fill_of(fmt, BOR, line=BG, lw=1)


def card_stack(s, tabs, strips, y0, dy=0.40, hot=None, hatched=None, dark=False):
    """시그니처 모티프 — 색인 탭이 엇갈린 카드 서랍. 마지막 카드가 목록 카드(앞면)."""
    n = len(tabs)
    tones = (["3A3730", "3F3B34", "443F38", "49453D", "4E4A42", "534F46"] if dark else
             ["D7CFBF", "DCD5C6", "E2DCCF", "E8E3D8", "EEEAE1", "F3F0E8"])
    ln = MUT if dark else RUL
    tabw, step, tx0 = 1.62, 1.66, 0.85
    for i in range(n):
        top, tx = y0 + i * dy, tx0 + i * step
        front = (i == n - 1)
        fill = (SAL if front else (INK if i == hot else tones[i % 6]))
        if dark and front:
            fill = BG
        poly(s, [(L, 7.75), (L, top), (tx, top), (tx + 0.07, top - 0.34), (tx + tabw - 0.07, top - 0.34),
                 (tx + tabw, top), (R, top), (R, 7.75)], fill=fill, line=ln, lw=0.75)
        on_ink = (i == hot) or (dark and not front)
        lab_c = BG if on_ink else INK
        code, nm = tabs[i]
        text(s, tx + 0.13, top - 0.33, tabw - 0.2, 0.32,
             P([(code + "  ", mo(8.5, lab_c, b=True)), (nm, mo(8, lab_c))]), anchor="m")
        nxt = tx0 + (i + 1) * step
        right = nxt < 6.0
        if i == hatched:
            hx0, hx1 = (L + 0.04, nxt - 0.15) if right else (L + 4.1, nxt - 0.15)
            if right:
                hx1 = min(nxt, R - 4.0) - 0.15
            hatch(s, [(hx0, top + 0.035, hx1 - hx0, dy - 0.07)], IDX if not dark else MUT, gap=0.06, lw=0.5)
        if not front and strips[i]:
            sx = R - 4.0 if right else L + 0.15
            text(s, sx, top + 0.075, 3.85, 0.24, P(strips[i], mo(7.5, BOR if on_ink else IDX), a="r" if right else "l"),
                 anchor="m")
    return y0 + (n - 1) * dy


def catalog_lines(s, top, call, lines, dark=False):
    """목록 카드 앞면 — 청구기호 칸 + 괘선 + 타자 행 + 철봉 구멍."""
    ink = INK
    for k in range(5):
        y = top + 0.52 + k * 0.3
        if y < 7.45:
            line(s, L + 0.02, y, R - 0.02, y, BOR, 0.25)
    line(s, 2.72, top + 0.14, 2.72, 7.6, RUL, 0.5)
    text(s, 0.85, top + 0.2, 1.75, 0.6, [P(c, mo(10, ink, b=True), ls=1.25) for c in call])
    for k, t in enumerate(lines):
        text(s, 2.9, top + 0.27 + k * 0.3, 9.6, 0.25, P(t, mo(9.5, ink)), anchor="b")
    box(s, 6.667 - 0.14, 7.06, 0.28, 0.28, shape="oval", fill="D7CFBF" if not dark else IDX, line=RUL, lw=0.75)


CLASSES = [("A", "행정기록"), ("B", "지도·도면"), ("C", "사진·필름"), ("D", "시청각"), ("E", "간행물"), ("F", "박물")]
HOLD = [1920, 410, 1150, 280, 860, 240]
DONE = [1152, 287, 460, 84, 602, 36]
SERIES = [412, 96, 238, 74, 151, 63]


# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(LC, notes="[01 표지 · 카드 서랍] 제목은 결론형 2줄, 46pt 세리프. 아래 카드 서랍은 분류 탭(A~F)과 목록 카드로 된 시그니처 모티프다. "
                      "탭 글자와 앞면 목록 카드의 타자 행만 바꾸고, 잉크 카드(강조)는 1장만 둔다.")
text(s, L, 0.4, 7.0, 0.22, P("국립청람기록원  ·  CHEONGRAM NATIONAL ARCHIVES", mo(8.5, MUT, spc=1.5)), anchor="m")
text(s, 8.2, 0.4, 4.533, 0.22, P("CNA-DIG-2026-07 / REV.02", mo(8.5, INK, b=True, spc=1.0), a="r"), anchor="m")
line(s, L, 0.7, R, 0.7, BOR, 0.5)
tt = [P("486만 건의 기록,", sr(600, 46, INK, spc=-1.4), ls=1.02), P("절반을 화면으로 옮겼다", sr(600, 46, INK, spc=-1.4), ls=1.02)]
fill_tf(s.shapes.title.text_frame, tt)
_check_fit(tt, 8.6, 1.6, label="cover title")
sub = [P("소장 기록물 디지털 전환 2차 사업", sr(600, 11.5, INK), ls=1.35), P("(2024–2028) 중간보고", sr(400, 11.5, IDX), ls=1.35),
       P("디지털보존과 · 2026년 11월 20일", sr(400, 11.5, IDX), ls=1.35)]
fill_tf(s.placeholders[1].text_frame, sub)
strips = [f"{c}-0001 — {c}-{n:04d}   ·   {h:,}천 건" for (c, _), n, h in zip(CLASSES, SERIES, HOLD)]
ftop = card_stack(s, CLASSES + [("CNA", "DIG-2026-07")], strips + [None], y0=3.08, hot=2, hatched=4)
catalog_lines(s, ftop, ["CNA-DIG", "2026-07"], [
    "소장 기록물 디지털 전환 2차 사업 중간보고 / 국립청람기록원 디지털보존과 편.",
    "— 청람 : 국립청람기록원, 2026. 11.   21 folios : 도판 11, 표 2 ; 13.33 × 7.5 in.",
    "1. 기록물 디지털화   2. 보존 계획   I. 2차 사업(2024–2028)   II. 중간보고"])

# ═════════════════════════ 02 목차 — 목록 카드 ═════════════════════════
s = D.slide(LP, notes="[04 빈 면 · 종이 — 목차 카드] 목차는 도서관 목록 카드 한 장으로 짠다. 번호(모노)·섹션명(세리프)·점선 리더·FOL. 쪽 번호 순서를 지킨다. "
                      "섹션을 늘리면 행 간격 0.9in를 유지해 카드 안에 5행까지 넣고, 오른쪽 표기 범례는 덱의 텍스처 규칙과 맞춘다.")
kicker(s, "CONTENTS  ·  목차")
box(s, 0.74, 0.93, 8.2, 4.92, fill=T1, line=RUL)
box(s, 0.6, 1.07, 8.2, 4.92, fill=SAL, line=RUL)
text(s, 0.85, 1.2, 3.0, 0.4, P([("목차", sr(600, 18)), ("   CONTENTS", mo(8, MUT, spc=1.2))]), anchor="b")
text(s, 4.6, 1.27, 3.95, 0.3, P("CNA-DIG-2026-07  ·  4 SECTIONS  ·  21 FOLIOS", mo(7.5, MUT), a="r"), anchor="b")
line(s, 0.85, 1.66, 8.55, 1.66, INK, 1.25)
line(s, 0.85, 1.71, 8.55, 1.71, INK, 0.5)
line(s, 1.55, 1.71, 1.55, 5.99, BOR, 0.5)
TOC = [("01", "소장과 분류", "총 소장량과 구성 · 분류 체계표 · 청구기호와 기술 계층", "04"),
       ("02", "디지털화 진척", "누적 진척률 · 연간 처리량 · 100칸 진척 지도 · 분류별 진척 · 공정과 병목", "08"),
       ("03", "이용과 공개", "공개·열람 깔때기 · 단가 × 이용률 우선순위 · 자문 기록", "14"),
       ("04", "보존 계획", "잔여 27개월 일정과 예산 · 서고 배치와 환경 · 판권", "18")]
for k, (no, nm, ds, fol) in enumerate(TOC):
    y = 1.9 + k * 0.9
    text(s, 0.85, y, 0.6, 0.36, P(no, mo(14, IDX)), anchor="b")
    st = sr(600, 19, INK, spc=-0.3)
    text(s, 1.75, y, 4.6, 0.38, P(nm, st), anchor="b")
    x1 = 1.75 + text_fit_w(P(nm, st)) + 0.12
    line(s, x1, y + 0.31, 7.85, y + 0.31, RUL, 1.0, dash="dot")
    text(s, 7.9, y, 0.65, 0.36, P(fol, mo(13, INK), a="r"), anchor="b")
    text(s, 1.75, y + 0.42, 6.6, 0.26, P(ds, sr(400, 10, MUT)), anchor="t")
    line(s, 1.55, y + 0.8, 8.55, y + 0.8, BOR, 0.25)
box(s, 4.7 - 0.14, 5.55, 0.28, 0.28, shape="oval", fill=BG, line=RUL)
# 오른쪽 — 표기 범례
text(s, 9.3, 1.12, 3.433, 0.32, P("이 보고서의 표기", sr(600, 12.5)), anchor="b")
line(s, 9.3, 1.5, R, 1.5, INK, 0.75)
LEG = [("FOL. 09", "쪽 번호. 모든 장 오른쪽 아래"), ("FIG. 03", "도판 번호. 차트·도식 왼쪽 위 탭"),
       ("TAB. 01", "표 번호. 표 왼쪽 위 탭"), ("A – F", "기록물 분류 코드 · FOL. 06"), ("2027E", "전망치. 2026년 10월 이후")]
for k, (a, b) in enumerate(LEG):
    y = 1.6 + k * 0.42
    text(s, 9.3, y, 1.0, 0.3, P(a, mo(9, INK, b=True)), anchor="m")
    text(s, 10.35, y, 2.383, 0.3, P(b, sr(400, 9.5, IDX)), anchor="m")
    line(s, 9.3, y + 0.38, R, y + 0.38, BOR, 0.5)
text(s, 9.3, 3.85, 3.433, 0.28, P("텍스처 — 색 대신 채움으로 구분", sr(600, 10)), anchor="b")
for k, (kd, lab) in enumerate([("solid", "완료 · 실적 · 핵심 한 칸"), ("hatch", "계획 · 2028년까지 추가"),
                               ("outline", "잔여 · 비교 기준"), ("dash", "전망(E) · 미확정")]):
    y = 4.28 + k * 0.38
    swatch(s, 9.32, y + 0.04, kd)
    text(s, 9.65, y, 3.083, 0.26, P(lab, sr(400, 9.5, IDX)), anchor="m")
text(s, 9.3, 5.85, 3.433, 0.7, P("모든 수치는 2026년 9월 30일 등록 대장 기준이며, 단위가 없는 기록물 수는 천 건이다.",
                                 sr(400, 9, MUT), ls=1.35))

# ═════════════════════════ 03 요약 — 판단 대장 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 요약 대장] 판단 4행을 대장 행으로 쓴다. 행마다 번호(S-0N)·판단(15pt)·근거(10.5pt)·수치(모노 32pt)·참조 FOL.을 둔다. "
                      "핵심 행 1개만 번호 칸을 잉크로 채우고, 맨 아래 잉크 띠에는 승인 요청 한 문장만 넣는다.")
kicker(s, "EXECUTIVE SUMMARY  ·  판단 대장")
title(s, "디지털화는 절반을 넘겼지만, 남은 절반은 더 느리고 더 비싸다 — 병목인 기술 공정과 필름 서고에 먼저 투입한다")
hy = 1.8
for x, w, t, a in ((0.6, 0.8, "No.", "l"), (1.55, 3.9, "판단", "l"), (5.65, 4.2, "근거", "l"), (9.95, 1.85, "수치", "r"), (12.0, 0.733, "FOL.", "r")):
    text(s, x, hy, w, 0.22, P(t, sr(600, 8.5, MUT, spc=0.8), a=a), anchor="b")
line(s, L, 2.06, R, 2.06, INK, 0.75)
SUM = [("S-01", "디지털화는 절반을 넘겼다", "486만 건 중 262만 1천 건을 마쳤다. 사업 전 연 3.0%p였던 진척 속도가 연 10.8%p로 올랐다.", "53.9", "%", "09"),
       ("S-02", "병목은 메타데이터 기술이다", "6개 공정 중 하루 2,950건으로 가장 느리고, 대기 물량 6만 4천 건이 이 공정 앞에 쌓여 있다.", "2,950", "건/일", "13"),
       ("S-03", "공개한 기록은 실제로 읽힌다", "공개 기록 214만 8천 건 중 28.5%가 올해 1–9월에 한 번 이상 열람됐다. 시청각은 60.0%다.", "28.5", "%", "15"),
       ("S-04", "필름 서고가 가장 급하다", "아세테이트 필름 11만 2천 건 중 31%가 식초증후군 위험 단계다. 냉동 보관고는 2027년 6월 준공한다.", "31", "%", "20")]
for k, (no, jd, ev, num, unit, fol) in enumerate(SUM):
    y = 2.08 + k * 0.95
    if k == 1:
        box(s, L, y + 0.02, 0.8, 0.91, fill=INK)
    text(s, 0.68, y + 0.16, 0.7, 0.3, P(no, mo(11, BG if k == 1 else IDX, b=k == 1)), anchor="m")
    text(s, 1.55, y + 0.12, 3.95, 0.7, P(jd, sr(600, 15, spc=-0.3), ls=1.15))
    text(s, 5.65, y + 0.12, 4.1, 0.8, P(ev, sr(400, 10.5, IDX), ls=1.35))
    text(s, 9.7, y + 0.08, 2.1, 0.66, P([(num, mo(32, INK, spc=-1)), (" " + unit, sr(400, 11, MUT))], a="r"), anchor="m", wrap=False)
    text(s, 12.0, y + 0.16, 0.733, 0.3, P(fol, mo(9, MUT), a="r"), anchor="m")
    line(s, L, y + 0.95, R, y + 0.95, BOR, 0.5)
box(s, L, 6.12, CW, 0.58, fill=INK)
text(s, 0.82, 6.12, 1.2, 0.58, P("REQUEST", mo(8.5, BOR, b=True, spc=1.5)), anchor="m")
text(s, 2.1, 6.12, 10.4, 0.58, P("2027년 메타데이터 기술 인력 18명 증원과 필름 우선 처리 예산 23억 원 재배정을 승인 요청한다.",
                                 sr(600, 13, BG)), anchor="m")
foot(s, "진척률은 2026.09.30 소장량 4,860천 건 기준. 연 진척 속도는 2018–2023년과 2024.01–2026.09 평균.", "국립청람기록원 등록 대장, 디지털보존과 공정 일지(2026.09)")


# ═════════════════════════ 간지 ═════════════════════════
def divider(n, en, concl, pages):
    s = D.slide(LD, notes=f"[03 간지 · 잉크 탭] 섹션 {n:02d}. 맨 위 색인 탭 4개 중 현재 섹션 탭만 베이지로 채운다. 거대 번호(모노 460pt)는 아래로 잘리게 두고, "
                          "오른쪽 제목·결론은 플레이스홀더에, 포함 쪽 목록은 FOL. 번호와 함께 교체한다.")
    w = (CW - 3 * 0.1) / 4
    for i, nm in enumerate(SECF):
        x, on = L + i * (w + 0.1), (i + 1 == n)
        tab(s, x, -0.03, w, 0.55, fill=BG if on else None, ln=None if on else IDX, k=0.09)
        text(s, x + 0.2, 0.08, w - 0.4, 0.32, P([(f"{i+1:02d}  ", mo(9, INK if on else RUL, b=on)), (nm, mo(9, INK if on else RUL))]), anchor="m")
    hatch(s, [(L, 1.0, 6.3, 6.7)], IDX, gap=0.085, lw=0.8)
    box(s, L, 1.0, 1.9, 0.3, fill=INK, paras=P(f"SECTION {n:02d} / 04", mo(8, RUL, b=True, spc=1.2)), inset=0.1)
    text(s, 0.2, 2.72, 7.6, 6.4, P(f"{n:02d}", mo(460, BG, spc=-24), ls=0.9), check=False, wrap=False)
    text(s, 7.5, 0.98, 5.233, 0.26, P(en, mo(8.5, RUL, spc=1.5)), anchor="m")
    fill_tf(s.shapes.title.text_frame, P(SECF[n - 1], sr(600, 40, BG, spc=-1.2), ls=1.0))
    s.placeholders[1].text_frame.text = ""
    pc = P(concl, sr(400, 14, BOR), ls=1.35)
    fill_tf(s.placeholders[1].text_frame, pc)
    _check_fit(pc, 5.233, 0.9, label="div concl")
    text(s, 7.5, 3.55, 5.233, 0.24, P("이 섹션의 장", sr(600, 9, RUL, spc=0.8)), anchor="b")
    line(s, 7.5, 3.84, R, 3.84, BOR, 0.75)
    for k, (fol, nm) in enumerate(pages):
        y = 3.9 + k * 0.44
        text(s, 7.5, y, 1.0, 0.38, P(f"FOL. {fol}", mo(9, RUL)), anchor="m")
        text(s, 8.55, y, 4.18, 0.38, P(nm, sr(400, 12.5, BG)), anchor="m")
        line(s, 7.5, y + 0.44, R, y + 0.44, IDX, 0.5)
    return s


divider(1, "HOLDINGS & CLASSIFICATION", "486만 건을 여섯 분류, 다섯 단계 기술 계층으로 색인한다.",
        [("05", "총 소장량과 분류별 구성"), ("06", "분류 체계표"), ("07", "청구기호와 기술 계층")])

# ═════════════════════════ 05 큰 숫자 — 총 소장량 ═════════════════════════
s = D.slide(LP, notes="[04 빈 면 · 종이 — 큰 숫자 + 구성 막대] 덱에서 가장 큰 수 하나를 250pt 모노로 세운다. 단위는 44pt 세리프로 작게 붙인다. "
                      "오른쪽 100% 누적 막대는 네이티브 차트이니 데이터 편집으로 값을 바꾸고, 오른쪽 라벨 6행 위치를 구간 중앙에 맞춰 옮긴다.")
kicker(s, "§01  ·  HOLDINGS  /  총 소장량")
tracker(s, 1)
text(s, L, 1.0, 7.0, 0.24, P("TOTAL HOLDINGS  ·  2026.09.30  ·  등록 대장 기준", mo(8.5, MUT, spc=1.2)), anchor="m")
text(s, 0.36, 1.05, 8.0, 3.5, P([("486", mo(250, INK, spc=-8)), ("만 건", sr(600, 44, INK, spc=-1))], ls=0.9), wrap=False, check=False)
line(s, L, 4.62, 7.4, 4.62, INK, 0.75)
text(s, L, 4.75, 6.8, 1.0, P("여섯 분류, 48개 기록물군, 1,034개 계열, 21만 7천 철. 행정기록이 39.5%로 가장 많고 박물은 4.9%다.",
                            sr(400, 17, INK, spc=-0.2), ls=1.32))
text(s, L, 5.95, 6.8, 0.5, P("소장량 = 등록 대장의 고유 기록물 건수(복본 포함). 1칸(FOL. 11) = 1% = 4만 8,600건.", mo(8, MUT), ls=1.3))
# 자(ruler) + 100% 누적 막대(네이티브)
cx, cy, cw_, chh = 8.75, 1.05, 1.0, 5.5
line(s, 8.62, cy, 8.62, cy + chh, INK, 0.75)
for p in range(0, 101, 5):
    yy = cy + chh * (1 - p / 100)
    major = p % 25 == 0
    line(s, 8.62 - (0.2 if major else 0.1), yy, 8.62, yy, INK if major else RUL, 0.75 if major else 0.5)
    if major:
        text(s, 7.95, yy - 0.1, 0.42, 0.2, P(str(p), mo(7.5, MUT), a="r"), anchor="m")
KIND5 = ["solid", "light", "hatch", "outline", "mid", "dots"]
cd = CategoryChartData(); cd.categories = ["소장"]
SHARE = [round(h / 4860 * 100, 1) for h in HOLD]
for (c, nm), v in zip(CLASSES, SHARE):
    cd.add_series(f"{c} {nm}", (v,), number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED_100, E(cx), E(cy), E(cw_), E(chh), cd).chart
chart_base(ch, 9, MUT, face="mono", plot_layout=(0, 0, 1, 1))
axis_style(ch.value_axis, visible=False); axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]; pl.gap_width = 0; pl.overlap = 100
for ser, kd in zip(pl.series, KIND5):
    tex(ser.format, kd)
chart_fonts(ch)
cum = 0
for (c, nm), v, h in zip(CLASSES, SHARE, HOLD):
    mid = cy + chh * (1 - (cum + v / 2) / 100); cum += v
    line(s, 9.8, mid, 9.98, mid, INK, 0.5)
    text(s, 10.05, mid - 0.13, 0.3, 0.26, P(c, mo(10, INK, b=True)), anchor="m")
    text(s, 10.35, mid - 0.13, 1.25, 0.26, P(nm, sr(600, 11)), anchor="m")
    text(s, 11.45, mid - 0.13, 1.283, 0.26, P([(f"{h:,}", mo(9.5, INK)), (f"  {v:.1f}%", mo(9.5, MUT))], a="r"), anchor="m")
text(s, 8.75, 6.6, 3.983, 0.22, P("FIG. 01  ·  분류별 구성비(%) · 천 건", mo(7.5, MUT)), anchor="m")

# ═════════════════════════ 06 분류 체계표 (네이티브 표) ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 분류 체계표] 네이티브 표. 머리 행은 잉크 채움 + 베이지 글자, 수치는 모노 우측 정렬, 합계 행 위에 잉크 룰. "
                      "구성비 칸의 막대는 표 위에 얹은 도형이므로 값이 바뀌면 너비(최대 1.15in = 최댓값)를 다시 맞추고, 최대 항목 1개만 빗금으로 둔다.")
kicker(s, "§01  ·  CLASSIFICATION SCHEME  /  분류 체계표")
tracker(s, 1)
title(s, "여섯 분류 중 행정기록과 사진·필름 두 분류가 소장량의 63.2%를 차지한다")
figtab(s, L, 1.86, CW, "TAB. 01", "국립청람기록원 기록물 분류 체계", "2026.09.30 기준 · 천 건")
cols = [0.75, 1.65, 3.35, 0.95, 1.2, 0.95, 1.35, 1.933]
rows = [0.42] + [0.56] * 6 + [0.48]
tb = Table(s, L, 2.28, cols, rows)
HD = ["코드", "분류", "주요 기록", "계열 수", "소장", "구성비", "", "디지털화 규격"]
for c, t in enumerate(HD):
    tb.cell(0, c, P(t, sr(600, 9, BG, spc=0.6), a="r" if c in (3, 4, 5) else "l"))
    tb.fill(0, c, INK)
DESC = ["중앙·지방 행정기관 이관 문서, 회의록, 인허가 대장", "도시계획도, 지적 원도, 건축 도면", "항공사진, 보도사진, 유리건판·아세테이트 필름",
        "릴테이프, 비디오카세트, 구술 녹음", "관보, 기관 간행물, 연감", "인장, 현판, 행정 집기, 기념물"]
STD = ["TIFF 400dpi · PDF/A", "TIFF 600dpi 대형 스캔", "TIFF 16bit · 4,000dpi", "WAV 96kHz · FFV1", "PDF/A-2u 400dpi", "3D 사진측량 · TIFF"]
for r, ((c, nm), d_, sv, h, sh, sd) in enumerate(zip(CLASSES, DESC, SERIES, HOLD, SHARE, STD), start=1):
    tb.cell(r, 0, P(c, mo(13, IDX)))
    tb.cell(r, 1, P(nm, sr(600, 12)))
    tb.cell(r, 2, P(d_, sr(400, 9.5, IDX), ls=1.25))
    tb.cell(r, 3, P(f"{sv:,}", mo(11), a="r"))
    tb.cell(r, 4, P(f"{h:,}", mo(11), a="r"))
    tb.cell(r, 5, P(f"{sh:.1f}%", mo(11), a="r"))
    tb.cell(r, 6, P("", mo(8)))
    tb.cell(r, 7, P(sd, mo(8.5, INK)))
    tb.hline(r, BOR, 0.5)
tb.cell(7, 1, P("계", sr(600, 12)))
for c, t in ((3, "1,034"), (4, "4,860"), (5, "100.0%")):
    tb.cell(7, c, P(t, mo(11, INK, b=True), a="r"))
tb.hline(7, INK, 1.0, side="T")
tb.hline(7, INK, 0.75, side="B")
tb.finalize()
for r, sh in enumerate(SHARE, start=1):
    x, y, w, h = tb.cell_xy(r, 6)
    bw = 1.15 * sh / max(SHARE)
    b = box(s, x + 0.1, y + h / 2 - 0.09, bw, 0.18, fill=SAL, line=INK, lw=0.75)
    if sh == max(SHARE):
        hatch(s, [(x + 0.1, y + h / 2 - 0.09, bw, 0.18)], INK, gap=0.05, lw=0.5)
foot(s, "계열 수는 기록물군 아래 기술 단위. 구성비는 소장 건수 기준, 반올림 합계 100.0%.", "국립청람기록원 등록 대장(2026.09.30), 기록물 분류 기준표 제4판")

# ═════════════════════════ 07 청구기호 해부 + 기술 계층 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 청구기호 해부] 위: 청구기호를 마디별 고정 슬롯(2.02in)에 놓고 아래 대괄호 룰로 뜻을 단다. 아래 왼쪽: 목차식 번호(1 / 1.1 / 1.1.1) 들여쓰기 트리. "
                      "마디 수가 바뀌면 슬롯 폭 = 12.13 ÷ 마디 수로 다시 나누고, 강조 마디(잉크 채움)는 1개만 둔다.")
kicker(s, "§01  ·  CALL NUMBER  /  청구기호와 기술 계층")
tracker(s, 1)
title(s, "청구기호 여섯 마디만 읽으면 486만 건 가운데 한 건의 서가 위치와 기술 계층이 정해진다")
figtab(s, L, 1.86, CW, "FIG. 02", "청구기호 해부", "예: 1972년 하천 정비 항공사진 중 1건")
SEG = [("CNA", "기관", "국립청람기록원", "기관 식별 부호"), ("C", "분류", "사진·필름", "A–F 6개 분류 중"),
       ("03", "기록물군 FONDS", "도시계획국", "48개 군 중"), ("117", "계열 SERIES", "하천 정비 항공사진", "1,034개 계열 중"),
       ("08", "철 FILE", "청람천 하구 구간", "21만 7천 철 중"), ("0042", "건 ITEM", "1972.10.14 촬영분", "486만 건 중 1건")]
slot = CW / 6
for i, (seg, lv, nm, ds) in enumerate(SEG):
    x = L + i * slot
    st = mo(54, BG if i == 1 else INK, spc=-1)
    sw = text_fit_w(P(seg, st))
    if i == 1:
        box(s, x - 0.06, 2.36, sw + 0.12, 0.86, fill=INK)
    text(s, x, 2.3, slot, 0.95, P(seg, st), anchor="m", wrap=False)
    if i < 5:
        text(s, x + slot - 0.42, 2.3, 0.3, 0.95, P("·", mo(54, RUL), a="c"), anchor="m", wrap=False)
    line(s, x, 3.34, x + sw, 3.34, INK, 0.75)
    line(s, x, 3.26, x, 3.34, INK, 0.75)
    line(s, x + sw, 3.26, x + sw, 3.34, INK, 0.75)
    text(s, x, 3.42, slot - 0.12, 0.2, P(lv, mo(7.5, MUT, spc=0.8)), anchor="m")
    text(s, x, 3.63, slot - 0.12, 0.28, P(nm, sr(600, 11.5)), anchor="m")
    text(s, x, 3.92, slot - 0.12, 0.24, P(ds, sr(400, 9.5, MUT)), anchor="m")
# 아래 왼쪽 — 들여쓰기 인덱스 트리
text(s, L, 4.4, 6.0, 0.24, P("기술 계층과 단위 수", sr(600, 9, MUT, spc=0.8)), anchor="b")
line(s, L, 4.68, 6.6, 4.68, INK, 0.75)
TREE = [("1", "분류", "CLASS", "6"), ("1.1", "기록물군", "FONDS", "48"), ("1.1.1", "기록물계열", "SERIES", "1,034"),
        ("1.1.1.1", "기록물철", "FILE", "217,000"), ("1.1.1.1.1", "기록물건", "ITEM", "4,860,000")]
for k, (no, nm, en, cnt) in enumerate(TREE):
    y, ind = 4.72 + k * 0.4, k * 0.35
    text(s, L + ind, y, 1.1, 0.36, P(no, mo(9.5, IDX)), anchor="m")
    st = sr(600 if k in (0, 4) else 400, 12, INK)
    nx = L + ind + 0.25 + 0.12 * len(no)
    text(s, nx, y, 2.2, 0.36, P([(nm, st), ("  " + en, mo(7.5, MUT, spc=0.6))]), anchor="m")
    x1 = nx + text_fit_w(P([(nm, st), ("  " + en, mo(7.5, MUT, spc=0.6))])) + 0.1
    line(s, x1, y + 0.24, 5.3, y + 0.24, RUL, 1.0, dash="dot")
    text(s, 5.35, y, 1.25, 0.36, P(cnt, mo(11, INK, b=k == 4), a="r"), anchor="m")
    line(s, L, y + 0.4, 6.6, y + 0.4, BOR, 0.5)
# 아래 오른쪽 — 단위별 필수 기술 요소
text(s, 7.1, 4.4, 5.6, 0.24, P("단위별 필수 기술 요소 · CNA-MD 3.0", sr(600, 9, MUT, spc=0.8)), anchor="b")
line(s, 7.1, 4.68, R, 4.68, INK, 0.75)
EL = [("기록물군", 26), ("기록물계열", 18), ("기록물철", 12), ("기록물건", 9)]
for k, (nm, v) in enumerate(EL):
    y = 4.72 + k * 0.4
    text(s, 7.1, y, 1.3, 0.36, P(nm, sr(400, 11)), anchor="m")
    bw = 3.0 * v / 26
    box(s, 8.5, y + 0.11, bw, 0.16, fill=SAL, line=INK, lw=0.75)
    if k == 3:
        box(s, 8.5, y + 0.11, bw, 0.16, fill=INK)
    text(s, 8.5 + bw + 0.08, y, 0.6, 0.36, P(f"{v}", mo(11, INK, b=k == 3)), anchor="m")
    line(s, 7.1, y + 0.4, R, y + 0.4, BOR, 0.5)
text(s, 7.1, 6.34, 5.633, 0.4, P("건 단위 9개 요소를 사람이 확인하는 공정이 하루 2,950건에서 막힌다 (FOL. 13)", sr(400, 9.5, IDX), ls=1.3))
foot(s, "청구기호 예시는 가상 기록. 기술 요소 수는 CNA-MD 3.0 필수 요소 기준.", "국립청람기록원 기록물 기술 규칙(2024.11 개정)")

# ═════════════════════════ 간지 02 ═════════════════════════
divider(2, "DIGITISATION PROGRESS", "2026년 9월 53.9%. 속도는 올랐지만 남은 분량은 더 어렵다.",
        [("09", "누적 진척률 2018–2028E"), ("10", "연간 처리량"), ("11", "100칸 진척 지도"), ("12", "분류별 진척"), ("13", "공정과 병목")])

# ═════════════════════════ 09 히어로 라인 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 히어로 라인 차트] 슬라이드 폭 전체를 쓰는 네이티브 꺾은선. 실적은 1.5pt 잉크 실선, 전망(E)은 점선(점 서식). "
                      "데이터 편집으로 값을 바꾸면 목표선·착수선·기울기 브래킷·2026.09 표식(차트 위 도형)을 새 좌표로 옮긴다. 플롯 영역은 수동 레이아웃으로 고정돼 있다.")
kicker(s, "§02  ·  DIGITISATION PROGRESS  /  누적 진척률")
tracker(s, 2)
title(s, "누적 진척률은 사업 전 연 3.0%p에서 연 10.8%p로 빨라져 2026년 9월 53.9%에 닿았다")
figtab(s, L, 1.86, 8.2, "FIG. 03", "누적 디지털화 진척률, 2018–2028E", "% · 2026.09 소장량 4,860천 건 기준")
line(s, 9.15, 2.0, 9.6, 2.0, INK, 1.5)
text(s, 9.65, 1.88, 1.0, 0.24, P("실적", sr(400, 9.5, IDX)), anchor="m")
line(s, 10.35, 2.0, 10.8, 2.0, INK, 1.5, dash="dash")
text(s, 10.85, 1.88, 1.9, 0.24, P("전망(E)", sr(400, 9.5, IDX)), anchor="m")
CAT = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E"]
CUM = [9.3, 11.2, 13.7, 16.6, 20.1, 24.3, 32.8, 43.0, 57.6, 69.2, 80.0]
hx, hy, hw, hh = L, 2.3, CW, 4.45
PLy = (0.02, 0.06, 0.96, 0.82)
cc, bw_, vy, (X, Y, Wp, Hp) = bar_geom(hx, hy, hw, hh, PLy, 11, 0, 100)
cwid = Wp / 11
box(s, X + cwid * 8, Y, cwid * 3, Hp, fill=SUR)
text(s, X + cwid * 8 + 0.1, Y + 0.05, cwid * 3 - 0.2, 0.22, P("전망 E  ·  2026.10–2028.12", mo(7.5, MUT, spc=0.6)), anchor="m")
cd = CategoryChartData(); cd.categories = CAT
cd.add_series("누적 진척률", CUM, number_format='0.0')
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(hx), E(hy), E(hw), E(hh), cd)
ch = gf.chart
chart_base(ch, 10, MUT, face=SR[400], plot_layout=PLy)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale = 100; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MUT, 10.5, line=RUL, face="mono")
for cb in ch._chartSpace.iter(qn("c:crossBetween")):
    cb.set("val", "between")
ser = ch.plots[0].series[0]
ser.smooth = False
ser.format.line.color.rgb = rgb(INK); ser.format.line.width = Pt(1.5)
ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = 8
ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(BG)
ser.marker.format.line.color.rgb = rgb(INK); ser.marker.format.line.width = Pt(1.25)
for i in (8, 9, 10):
    lf = ser.points[i].format.line
    lf.color.rgb = rgb(INK); lf.width = Pt(1.5); lf.dash_style = MSO_LINE_DASH_STYLE.DASH
dl = ser.data_labels
dl.show_value = True; dl.position = XL_LABEL_POSITION.ABOVE
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(10.5); dl.font.name = "IBM Plex Mono"; dl.font.color.rgb = rgb(INK)
chart_fonts(ch, ea="Noto Serif KR", latin="Source Serif 4")
# 오버레이: 목표선, 착수선, 기울기 브래킷, 2026.09 표식
line(s, X, vy(80), X + Wp, vy(80), INK, 0.75, dash="dash")
text(s, X + 0.05, vy(80) - 0.3, 4.0, 0.26, P([("사업 목표 80.0%", mo(9, INK, b=True)), ("  ·  3,888천 건 · 2028.12", mo(8.5, MUT))]), anchor="m")
xb = X + cwid * 6
line(s, xb, Y + 0.3, xb, Y + Hp, IDX, 0.75, dash="dot")
text(s, xb + 0.07, vy(52) , 1.9, 0.42, [P("2차 사업 착수", mo(8, INK, b=True)), P("2024.03 · 412억 원", mo(8, MUT))], anchor="t")
def bracket(x1, x2, y, lab):
    line(s, x1, y, x2, y, INK, 0.75)
    line(s, x1, y, x1, y + 0.08, INK, 0.75)
    line(s, x2, y, x2, y + 0.08, INK, 0.75)
    text(s, x1, y - 0.3, x2 - x1, 0.26, P(lab, mo(10, INK, b=True), a="c"), anchor="m")
bracket(cc(0), cc(5), vy(40), "연 +3.0%p")
x26 = cc(7) + 0.75 * cwid
bracket(cc(5), x26, vy(70), "연 +10.8%p")
box(s, x26 - 0.07, vy(53.9) - 0.07, 0.14, 0.14, fill=INK)
text(s, x26 + 0.12, vy(53.9) + 0.02, 2.2, 0.42, [P("2026.09 실적 53.9%", mo(9.5, INK, b=True)), P("2,621천 건", mo(8.5, MUT))])
foot(s, "2018년 이전 처리분 450천 건 포함. 2026E는 1–9월 실적 531천 건 + 10–12월 전망 180천 건.", "국립청람기록원 디지털보존과 연도별 처리 실적, 2차 사업 실행계획(2026 개정)")

# ═════════════════════════ 10 연간 처리량 — 텍스처 막대 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 텍스처 막대 + 대장 메모] 색 대신 질감으로 시기를 구분한다: 사업 전=윤곽, 사업 실적=빗금, 강조 1개=잉크, 전망=점선 윤곽. "
                      "막대 질감은 점 서식으로 지정돼 있으니 막대 수가 바뀌면 점별 서식을 다시 맞춘다. 값 라벨은 계열 수준이라 데이터만 바꾸면 따라온다.")
kicker(s, "§02  ·  DIGITISATION PROGRESS  /  연간 처리량")
tracker(s, 2)
title(s, "연간 처리량은 2026년 71만 1천 건(전망)으로 정점을 찍고, 잔여분이 어려워지는 2027년부터 줄어든다")
figtab(s, L, 1.86, 8.45, "FIG. 04", "연간 디지털화 처리량, 2019–2028E", "천 건")
YRS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E"]
ANN = [96, 118, 142, 171, 203, 412, 498, 711, 560, 527]
KIND = ["outline"] * 5 + ["hatch"] * 2 + ["solid"] + ["dash"] * 2
bx, by, bw0, bh0 = L, 2.45, 8.45, 4.2
PLb = (0.0, 0.14, 1.0, 0.76)
cd = CategoryChartData(); cd.categories = YRS
cd.add_series("처리량", ANN, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(bx), E(by), E(bw0), E(bh0), cd).chart
chart_base(ch, 10, MUT, face="mono", plot_layout=PLb)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale = 800; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, MUT, 10, line=RUL, face="mono")
pl = ch.plots[0]; pl.gap_width = 67
ser = pl.series[0]
for i, kd in enumerate(KIND):
    tex(ser.points[i].format, kd)
dl = ser.data_labels
dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '#,##0'; dl.number_format_is_linked = False
dl.font.size = Pt(11); dl.font.name = "IBM Plex Mono"; dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
cc, bwd, vy, (X, Y, Wp, Hp) = bar_geom(bx, by, bw0, bh0, PLb, 10, 67, 800)
def bracket2(i1, i2, top, lab):
    x1, x2 = cc(i1) - bwd / 2, cc(i2) + bwd / 2
    line(s, x1, top, x2, top, INK, 0.75)
    line(s, x1, top, x1, top + 0.08, INK, 0.75)
    line(s, x2, top, x2, top + 0.08, INK, 0.75)
    text(s, x1, top - 0.28, x2 - x1, 0.25, P(lab, mo(9.5, INK, b=True), a="c"), anchor="m")
bracket2(0, 4, vy(203) - 0.5, "연평균 146")
bracket2(5, 7, vy(711) - 0.45, "연평균 540")
yb = vy(531)
line(s, cc(7) - bwd / 2, yb, cc(7) + bwd / 2, yb, BG, 1.25)
text(s, cc(7) - bwd / 2, yb + 0.06, bwd, 0.42, [P("531", mo(9, BG, b=True), a="c"), P("1–9월", mo(7, BOR), a="c")])
# 범례
for k, (kd, lab) in enumerate([("outline", "1차 사업 이전"), ("hatch", "2차 사업 실적"), ("solid", "2026E 정점"), ("dash", "전망")]):
    x = L + k * 1.75
    swatch(s, x, 2.34, kd, d=0.15)
    text(s, x + 0.22, 2.28, 1.5, 0.26, P(lab, sr(400, 9, IDX)), anchor="m")
# 오른쪽 대장 메모
mx = 9.4
text(s, mx, 1.86, 3.333, 0.25, P("읽는 법", sr(600, 9, MUT, spc=0.8)), anchor="b")
line(s, mx, 2.11, R, 2.11, INK, 0.75)
MEMO = [("3.7", "×", "사업 전 연평균 146천 건이 사업 기간(2024–2026E) 연평균 540천 건으로 늘었다."),
        ("531", "천 건", "2026년 1–9월 실적. 병목 공정 하루 2,950건 × 180일과 같다."),
        ("41.7", "%", "2026.10 이후 처리할 1,267천 건 중 필름·시청각·박물 비중. 지금까지 처리분은 22.1%다.")]
for k, (n_, u, ds) in enumerate(MEMO):
    y = 2.2 + k * 1.45
    text(s, mx, y, 3.333, 0.7, P([(n_, mo(40, INK, spc=-1.5)), (" " + u, sr(400, 13, MUT))]), anchor="m", wrap=False)
    text(s, mx, y + 0.72, 3.333, 0.62, P(ds, sr(400, 10, IDX), ls=1.32))
    if k < 2:
        line(s, mx, y + 1.4, R, y + 1.4, BOR, 0.5)
foot(s, "2026E = 1–9월 실적 531 + 10–12월 전망 180. 2027E 이후 감소는 건당 공수 증가 반영.", "국립청람기록원 디지털보존과 처리 실적, 2차 사업 실행계획(2026 개정)")

# ═════════════════════════ 11 100칸 진척 지도 (잉크) ═════════════════════════
s = D.slide(LI, notes="[05 빈 면 · 잉크 — 100칸 진척 지도] 전체를 100칸(1칸 = 1%)으로 접어 서가처럼 왼쪽 열부터 아래→위로 채운다. 완료=베이지 채움, 계획=빗금, 잔여=윤곽. "
                      "비율이 바뀌면 칸 개수만 다시 세어 채움을 옮기고, 왼쪽 큰 숫자(170pt)와 범례 3행의 값을 함께 고친다.")
kicker(s, "§02  ·  DIGITISATION PROGRESS  /  100칸 진척 지도", dark=True)
tracker(s, 2, dark=True)
text(s, L, 0.72, 6.1, 0.95, P("486만 건을 100칸으로 접으면, 54칸이 채워졌고 26칸이 2028년까지 남았다", sr(600, 20, BG, spc=-0.4), ls=1.15))
text(s, 0.4, 1.7, 6.6, 2.6, P([("53.9", mo(170, BG, spc=-7)), ("%", sr(400, 40, BOR))], ls=0.9), wrap=False, check=False)
text(s, L, 4.28, 6.0, 0.24, P("FIG. 05  ·  2026.09.30 기준  ·  1칸 = 1% = 4만 8,600건", mo(8, RUL, spc=0.6)), anchor="m")
line(s, L, 4.62, 6.6, 4.62, BOR, 0.75)
LG = [("solid", "완료", "54칸", "262만 1천 건 · 53.9%"), ("hatch", "2028년까지 추가", "26칸", "126만 7천 건 · 26.1%p"),
      ("outline", "사업 이후 잔여", "20칸", "97만 2천 건 · 20.0%")]
for k, (kd, nm, cnt, ds) in enumerate(LG):
    y = 4.7 + k * 0.6
    swatch(s, L, y + 0.17, kd, d=0.22, dark=True)
    text(s, 0.98, y + 0.06, 2.4, 0.44, P(nm, sr(600, 13, BG)), anchor="m")
    text(s, 3.2, y + 0.06, 0.9, 0.44, P(cnt, mo(12, BG, b=True), a="r"), anchor="m")
    text(s, 4.2, y + 0.06, 2.4, 0.44, P(ds, mo(9, BOR), a="r"), anchor="m")
    line(s, L, y + 0.6, 6.6, y + 0.6, IDX, 0.5)
cs_, gp = 0.5, 0.07
gx0, gy0 = R - (10 * cs_ + 9 * gp), 0.98
hrects = []
for c in range(10):
    for r in range(10):
        k = c * 10 + (9 - r)
        x, y = gx0 + c * (cs_ + gp), gy0 + r * (cs_ + gp)
        if k < 54:
            box(s, x, y, cs_, cs_, fill=BG)
        elif k < 80:
            box(s, x, y, cs_, cs_, line=RUL, lw=0.75)
            hrects.append((x + 0.02, y + 0.02, cs_ - 0.04, cs_ - 0.04))
        else:
            box(s, x, y, cs_, cs_, line=IDX, lw=0.75)
hatch(s, hrects, RUL, gap=0.07, lw=0.6)
gy1 = gy0 + 10 * cs_ + 9 * gp
for c in range(10):
    text(s, gx0 + c * (cs_ + gp), gy1 + 0.05, cs_, 0.2, P(f"{(c+1)*10}", mo(7, RUL), a="c"), anchor="m")
xt = gx0 + 8 * (cs_ + gp) - gp / 2
line(s, xt, gy0 - 0.12, xt, gy1 + 0.02, BG, 1.0, dash="dash")
text(s, xt - 1.6, gy0 - 0.34 + 0.0, 1.52, 0.22, P("2028 목표선 80%", mo(8, BG, b=True), a="r"), anchor="m")

# ═════════════════════════ 12 분류별 진척 — 100% 누적 가로 막대 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 분류별 100% 누적 막대] 네이티브 가로 누적 막대(완료=잉크, 2028년까지=빗금, 잔여=윤곽). 분류 이름과 오른쪽 수치 3열은 막대 중심선에 맞춘 텍스트다. "
                      "데이터는 % 값으로 넣는다(행 합계 100). 분류 수가 바뀌면 행 높이 = 플롯 높이 ÷ 분류 수로 라벨을 다시 정렬한다.")
kicker(s, "§02  ·  DIGITISATION PROGRESS  /  분류별 진척")
tracker(s, 2)
title(s, "분류별 격차가 크다 — 지도·도면과 간행물은 70.0%에 이르렀고, 박물은 15.0%, 시청각은 30.0%에 머문다")
figtab(s, L, 1.86, CW, "FIG. 06", "분류별 디지털화 진척과 2028년 목표", "% · 소장 건수 기준")
P1 = [60.0, 70.0, 40.0, 30.0, 70.0, 15.0]
P2 = [28.0, 25.1, 34.8, 30.0, 11.4, 18.3]
P3 = [12.0, 4.9, 25.2, 40.0, 18.6, 66.7]
TGT = [88.0, 95.1, 74.8, 60.0, 81.4, 33.3]
kx, ky, kw, kh = 2.35, 2.55, 6.55, 3.85
PLk = (0, 0, 1, 1)
cd = CategoryChartData(); cd.categories = [f"{c} {n}" for c, n in CLASSES]
for nm, vals in (("완료", P1), ("2028년까지 추가", P2), ("사업 이후 잔여", P3)):
    cd.add_series(nm, vals, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(kx), E(ky), E(kw), E(kh), cd).chart
chart_base(ch, 9, MUT, face="mono", plot_layout=PLk)
axis_style(ch.value_axis, visible=False); axis_style(ch.category_axis, visible=False)
ch.category_axis.reverse_order = True
pl = ch.plots[0]; pl.gap_width = 70; pl.overlap = 100
for ser, kd in zip(pl.series, ("solid", "hatch", "outline")):
    tex(ser.format, kd)
dl = pl.series[0].data_labels
dl.show_value = True; dl.position = XL_LABEL_POSITION.INSIDE_BASE
dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.font.size = Pt(10); dl.font.name = "IBM Plex Mono"; dl.font.color.rgb = rgb(BG)
chart_fonts(ch)
cy_, bh_, vx, (X, Y, Wp, Hp) = bar_geom(kx, ky, kw, kh, PLk, 6, 70, 100, horizontal=True)
for xv, lab in ((53.9, "전체 53.9%"), (80.0, "목표 80.0%")):
    line(s, vx(xv), ky - 0.2, vx(xv), ky + kh, IDX, 0.75, dash="dash")
    text(s, vx(xv) - 0.8, ky - 0.42, 1.6, 0.2, P(lab, mo(8, INK, b=True), a="c"), anchor="m")
for x, w, t in ((9.2, 1.1, "소장"), (10.35, 1.1, "완료"), (11.55, 1.183, "2028 목표")):
    text(s, x, 2.18, w, 0.22, P(t, sr(600, 8.5, MUT, spc=0.8), a="r"), anchor="b")
line(s, 9.2, 2.44, R, 2.44, INK, 0.75)
for i, ((c, nm), h, d_, t) in enumerate(zip(CLASSES, HOLD, DONE, TGT)):
    yc = cy_(i)
    text(s, L, yc - 0.18, 0.35, 0.36, P(c, mo(12, IDX, b=True)), anchor="m")
    text(s, 0.98, yc - 0.18, 1.3, 0.36, P(nm, sr(600, 11.5)), anchor="m")
    text(s, 9.2, yc - 0.18, 1.1, 0.36, P(f"{h:,}", mo(10.5), a="r"), anchor="m")
    text(s, 10.35, yc - 0.18, 1.1, 0.36, P(f"{d_:,}", mo(10.5), a="r"), anchor="m")
    text(s, 11.55, yc - 0.18, 1.183, 0.36, P(f"{t:.1f}%", mo(10.5, INK, b=True), a="r"), anchor="m")
    line(s, 9.2, yc + Hp / 12, R, yc + Hp / 12, BOR, 0.5)
text(s, 9.2, 6.42, 3.533, 0.3, P([("계  ", sr(600, 10)), ("4,860   2,621   80.0%", mo(10.5, INK, b=True))], a="r"), anchor="m")
for k, (kd, lab) in enumerate([("solid", "완료(2026.09)"), ("hatch", "2028년까지 추가"), ("outline", "사업 이후 잔여")]):
    x = 2.35 + k * 2.1
    swatch(s, x, 6.5, kd, d=0.15)
    text(s, x + 0.22, 6.44, 1.8, 0.26, P(lab, sr(400, 9, IDX)), anchor="m")
foot(s, "막대 안 수치는 완료율(%). 소장·완료 단위 천 건. 2028 목표 합계 3,888천 건.", "국립청람기록원 등록 대장(2026.09.30), 2차 사업 실행계획(2026 개정)")

# ═════════════════════════ 13 공정 대장 — 병목 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 공정 대장] 화살표 없이 번호 연속과 행 룰로 흐름을 만든다. 병목 1행만 왼쪽 잉크 바와 잉크 막대로 강조하고, 처리 상한은 세로 점선 1개로 표시한다. "
                      "처리 능력이 바뀌면 막대 길이 = 4.2in × 값 ÷ 4,500으로 다시 계산하고 점선 위치도 옮긴다.")
kicker(s, "§02  ·  DIGITISATION PROGRESS  /  공정과 병목")
tracker(s, 2)
title(s, "6개 공정 중 메타데이터 기술이 하루 2,950건으로 가장 느려, 전체 처리량의 상한을 정한다")
STEPS = [("01", "반출·인수", "서고에서 작업실로 상자 단위 인수·대조", "보존과 · 운반 카트 12대", 4200, 12),
         ("02", "정리·보존처리", "철 해체, 금속 클립 제거, 훼손 보강", "보존처리실 · 9명", 3600, 18),
         ("03", "스캔·촬영", "고속 스캐너 14대, 필름 스캐너 4대", "촬영팀 · 2교대", 3800, 9),
         ("04", "메타데이터 기술", "건 단위 필수 요소 9개 입력·확인", "기술팀 · 26명", 2950, 64),
         ("05", "품질 검수", "표본 5% 육안 검수, 반려율 3.2%", "검수팀 · 6명", 3400, 7),
         ("06", "적재·공개", "보존 포맷 저장, 권리 검토 후 공개", "정보화팀 · 자동", 4500, 3)]
BX0, BW = 5.95, 4.2
hy = 1.82
for x, w, t, a in ((0.6, 0.6, "공정", "l"), (1.35, 2.5, "", "l"), (3.95, 1.8, "담당 · 장비", "l"), (BX0, 4.5, "처리 능력 · 건/일", "l"),
                   (10.85, 0.9, "대기 · 천 건", "r"), (11.85, 0.883, "대기 일수", "r")):
    text(s, x, hy, w, 0.22, P(t, sr(600, 8.5, MUT, spc=0.6), a=a), anchor="b")
line(s, L, 2.08, R, 2.08, INK, 0.75)
for k, (no, nm, ds, who, cap, q) in enumerate(STEPS):
    y, hot = 2.1 + k * 0.66, (k == 3)
    if hot:
        box(s, L, y + 0.04, 0.1, 0.58, fill=INK)
        box(s, 0.7, y + 0.04, CW - 0.1, 0.58, fill=SUR)
    text(s, 0.78, y, 0.55, 0.66, P(no, mo(13, INK if hot else IDX, b=hot)), anchor="m")
    text(s, 1.35, y + 0.08, 2.55, 0.3, P(nm, sr(600, 13)), anchor="m")
    text(s, 1.35, y + 0.36, 2.55, 0.24, P(ds, sr(400, 8.5, MUT)), anchor="m")
    text(s, 3.95, y, 1.85, 0.66, P(who, mo(8, IDX)), anchor="m")
    bl = BW * cap / 4500
    if hot:
        box(s, BX0, y + 0.22, bl, 0.22, fill=INK)
    else:
        box(s, BX0, y + 0.22, bl, 0.22, fill=SAL, line=INK, lw=0.75)
    text(s, BX0 + bl + 0.08, y, 0.8, 0.66, P(f"{cap:,}", mo(11, INK, b=hot)), anchor="m")
    text(s, 10.85, y, 0.9, 0.66, P(f"{q}", mo(11, INK, b=hot), a="r"), anchor="m")
    text(s, 11.85, y, 0.883, 0.66, P(f"{q*1000/cap:.1f}", mo(11, INK, b=hot), a="r"), anchor="m")
    line(s, L, y + 0.66, R, y + 0.66, BOR, 0.5)
xl = BX0 + BW * 2950 / 4500
line(s, xl, 2.08, xl, 6.08, INK, 0.75, dash="dash")
text(s, xl - 1.4, 6.12, 2.8, 0.22, P("처리 상한 2,950건/일", mo(8, INK, b=True), a="c"), anchor="m")
hatch(s, [(xl, 6.42, BX0 + BW - xl, 0.2)], IDX, gap=0.05, lw=0.5)
box(s, xl, 6.42, BX0 + BW - xl, 0.2, line=IDX, lw=0.5)
text(s, BX0 + BW + 0.08, 6.38, 2.4, 0.28, P("다른 공정의 남는 능력", sr(400, 9, IDX)), anchor="m")
text(s, L, 6.3, 5.2, 0.52, [P("연간 상한 = 2,950건 × 245일 = 72만 2,750건", mo(9, INK), ls=1.3),
                          P("2026.01–09 실적 = 2,950건 × 180일 = 53만 1,000건", mo(9, MUT), ls=1.3)])
foot(s, "대기 일수 = 대기 물량 ÷ 일 처리 능력. 근무일 연 245일, 1–9월 180일.", "디지털보존과 공정 일지(2026.07–09 평균)")

# ═════════════════════════ 간지 03 ═════════════════════════
divider(3, "ACCESS & DISCLOSURE", "공개한 기록의 28.5%가 올해 다시 읽혔다. 공개 속도가 이용을 정한다.",
        [("15", "공개·열람 깔때기"), ("16", "단가 × 이용률 우선순위"), ("17", "자문 기록")])

# ═════════════════════════ 15 깔때기 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 너비 비례 깔때기] 단계마다 각진 막대 너비를 값에 비례(최대 6.6in = 첫 단계)시킨다. 윤곽 막대가 기본이고 핵심 단계는 빗금, 결과 단계는 잉크다. "
                      "가운데 전환율과 오른쪽 감소분은 앞뒤 단계 값으로 다시 계산한다.")
kicker(s, "§03  ·  ACCESS & DISCLOSURE  /  공개·열람 깔때기")
tracker(s, 3)
title(s, "디지털화한 262만 1천 건 중 82.0%를 공개했고, 공개 기록의 28.5%가 올해 한 번 이상 열람됐다")
figtab(s, L, 1.86, CW, "FIG. 08", "소장에서 열람까지 5단계", "천 건 · 2026.01–09")
FUN = [("F1", "소장", 4860, "outline", None, None), ("F2", "디지털화 대상", 4380, "outline", "90.1%", "−480  중복·복본 제외"),
       ("F3", "디지털화 완료", 2621, "outline", "59.8%", "−1,759  미처리"),
       ("F4", "온라인 공개", 2148, "hatch", "82.0%", "−473  권리·개인정보 검토 대기"),
       ("F5", "2026년 열람", 612, "solid", "28.5%", "−1,536  올해 미열람")]
FX = 2.75
text(s, 9.95, 2.2, 0.8, 0.22, P("전환율", sr(600, 8.5, MUT, spc=0.6), a="r"), anchor="b")
text(s, 10.95, 2.2, 1.783, 0.22, P("감소분", sr(600, 8.5, MUT, spc=0.6)), anchor="b")
line(s, FX, 2.45, FX, 6.62, INK, 0.75)
for k, (code, nm, v, kd, conv, drop) in enumerate(FUN):
    y = 2.5 + k * 0.82
    bw = 6.6 * v / 4860
    text(s, L, y, 0.5, 0.5, P(code, mo(9.5, IDX)), anchor="m")
    text(s, 1.05, y, 1.65, 0.5, P(nm, sr(600, 12.5)), anchor="m")
    if kd == "solid":
        box(s, FX, y + 0.04, bw, 0.42, fill=INK)
    else:
        box(s, FX, y + 0.04, bw, 0.42, fill=SAL, line=INK, lw=0.75)
        if kd == "hatch":
            hatch(s, [(FX, y + 0.04, bw, 0.42)], INK, gap=0.06, lw=0.5)
    text(s, FX + bw + 0.1, y, 1.0, 0.5, P(f"{v:,}", mo(13, INK, b=kd == "solid")), anchor="m")
    if conv:
        line(s, 9.95, y - 0.16, R, y - 0.16, BOR, 0.5)
        text(s, 9.95, y - 0.3, 0.8, 0.28, P(conv, mo(11, INK, b=True), a="r"), anchor="m")
        text(s, 10.95, y - 0.3, 1.783, 0.28, P(drop, sr(400, 9, IDX)), anchor="m")
text(s, 9.95, 6.32, 2.783, 0.4, P("권리 검토 대기 473천 건 중 61%(289천 건)가 개인정보 포함 기록이다.", sr(400, 9, MUT), ls=1.3))
foot(s, "열람 = 2026.01–09 1회 이상 열람된 고유 기록. 전환율 = 다음 단계 ÷ 앞 단계.", "국립청람기록원 온라인 열람 로그, 공개 심의 대장(2026.09)")

# ═════════════════════════ 16 우선순위 매트릭스 — 로그 산점도 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 표 형식 2×2 산점도] 네이티브 XY 산점도(가로축 로그 척도). 사분면 경계(10천 원, 36%)와 코드 A1–B2, 점 라벨은 차트 위 도형이다. "
                      "데이터를 바꾸면 점 라벨을 새 좌표로 옮기고, 오른쪽 조치 대장 4행의 분류 배정을 다시 확인한다.")
kicker(s, "§03  ·  ACCESS & DISCLOSURE  /  우선순위 매트릭스")
tracker(s, 3)
title(s, "단가가 낮고 이용률이 높은 사진·필름과 지도·도면부터 처리량을 늘리고, 박물은 원본 보존을 먼저 한다")
figtab(s, L, 1.86, 7.7, "FIG. 09", "분류별 건당 단가 × 이용률", "이용률 = 2026.01–09 열람 고유 기록 ÷ 공개 기록")
PTS = [("A", "행정기록", 1.85, 21.0, (0.12, -0.42)), ("B", "지도·도면", 6.4, 38.2, (-1.47, 0.13)),
       ("C", "사진·필름", 3.2, 46.0, (0.12, -0.36)), ("D", "시청각", 21.5, 60.0, (0.12, 0.08)),
       ("E", "간행물", 1.2, 17.1, (0.12, 0.06)), ("F", "박물", 38.0, 34.6, (-1.45, 0.02))]
sx, sy, sw, shh = L, 2.3, 7.7, 4.3
PLs = (0.075, 0.03, 0.9, 0.84)
X, Y, Wp, Hp = sx + sw * PLs[0], sy + shh * PLs[1], sw * PLs[2], shh * PLs[3]
lx = lambda v: X + Wp * math.log10(v) / 2
ly = lambda v: Y + Hp * (1 - v / 70)
box(s, X, Y, lx(10) - X, ly(36) - Y, fill=SUR)
hatch(s, [(X, Y, lx(10) - X, ly(36) - Y)], BOR, gap=0.09, lw=0.4)
cd = XyChartData()
srs = cd.add_series("분류")
for _, _, xv, yv, _ in PTS:
    srs.add_data_point(xv, yv)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(sx), E(sy), E(sw), E(shh), cd).chart
chart_base(ch, 9.5, MUT, face="mono", plot_layout=PLs)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, MUT, 9.5, line=RUL, face="mono"); axis_style(ya, MUT, 9.5, line=RUL, face="mono")
xa.minimum_scale = 1; xa.maximum_scale = 100
ya.minimum_scale = 0; ya.maximum_scale = 70; ya.major_unit = 10
xa.has_major_gridlines = False; ya.has_major_gridlines = False
scl = xa._element.find(qn("c:scaling"))
lb_ = etree.Element(qn("c:logBase")); lb_.set("val", "10"); scl.insert(0, lb_)
xa.tick_labels.number_format = '0'; xa.tick_labels.number_format_is_linked = False
ya.tick_labels.number_format = '0"%"'; ya.tick_labels.number_format_is_linked = False
ser = ch.plots[0].series[0]
ser.format.line.fill.background()
ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = 11
ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(INK)
ser.marker.format.line.color.rgb = rgb(INK)
chart_fonts(ch)
line(s, lx(10), Y, lx(10), Y + Hp, IDX, 0.75, dash="dash")
line(s, X, ly(36), X + Wp, ly(36), IDX, 0.75, dash="dash")
for code, nm, qx, qy, a in (("A1", "즉시 확대", X + 0.1, Y + 0.06, "l"), ("A2", "선별 투자", X + Wp - 1.9, Y + 0.06, "r"),
                            ("B1", "일괄 처리", X + 0.1, Y + Hp - 0.36, "l"), ("B2", "원본 보존 우선", X + Wp - 1.9, Y + Hp - 0.36, "r")):
    text(s, qx, qy, 1.8, 0.3, P([(code + "  ", mo(12, INK, b=True)), (nm, sr(600, 10, IDX))], a=a), anchor="m")
for c, nm, xv, yv, (dx, dy) in PTS:
    px, py = lx(xv), ly(yv)
    al = "r" if dx < 0 else "l"
    text(s, px + dx, py + dy, 1.35, 0.38, [P([(c + " ", mo(9, INK, b=True)), (nm, sr(600, 9.5))], a=al),
                                         P(f"{xv:g}천 원 · {yv:.1f}%", mo(8, MUT), a=al)], anchor="t")
text(s, X, sy + shh - 0.02, Wp, 0.24, P("건당 직접 공정 단가 · 천 원 · 로그 척도", mo(8, MUT), a="r"), anchor="m")
# 오른쪽 조치 대장
qx0 = 8.75
text(s, qx0, 1.86, 3.983, 0.25, P("사분면별 조치", sr(600, 9, MUT, spc=0.8)), anchor="b")
line(s, qx0, 2.11, R, 2.11, INK, 0.75)
ACT = [("A1", "즉시 확대", "C 사진·필름 · B 지도·도면", "2027년 처리량의 52%를 배정한다. 필름은 냉동 이관 전 우선."),
       ("A2", "선별 투자", "D 시청각", "변환 라인 2기로 일 840건. 이용률 60.0%로 가장 높다."),
       ("B1", "일괄 처리", "A 행정기록 · E 간행물", "자동 기술 보조로 단가를 더 낮추고 공개 심의를 묶는다."),
       ("B2", "원본 보존 우선", "F 박물", "3D 촬영은 대표 소장품 8천 건만. 나머지는 사진 1면.")]
for k, (code, nm, cls, ds) in enumerate(ACT):
    y = 2.18 + k * 1.1
    if k == 0:
        box(s, qx0, y + 0.02, 0.56, 1.04, fill=INK)
    text(s, qx0 + 0.06, y + 0.06, 0.5, 0.3, P(code, mo(11, BG if k == 0 else INK, b=True)), anchor="m")
    text(s, qx0 + 0.68, y + 0.06, 3.3, 0.3, P([(nm, sr(600, 12)), ("   " + cls, mo(8, IDX))]), anchor="m")
    text(s, qx0 + 0.68, y + 0.4, 3.3, 0.62, P(ds, sr(400, 9.5, IDX), ls=1.32))
    line(s, qx0, y + 1.08, R, y + 1.08, BOR, 0.5)
foot(s, "단가 = 인건비·외주비 등 직접 공정비 ÷ 처리 건수, 장비·시스템 제외. 경계값 10천 원 · 36%.", "디지털보존과 원가 분석(2026.06), 온라인 열람 로그(2026.01–09)")

# ═════════════════════════ 17 인용 ═════════════════════════
s = D.slide(LP, notes="[04 빈 면 · 종이 — 자문 기록 인용] 한 문장 인용 슬라이드. 34pt 세리프 라이트, 3줄 이내. 출처는 등폭 기록 코드 + 이름 + 직함 순서로 단다. "
                      "따옴표(300pt)와 오른쪽 아래 빗금 블록은 장식이 아니라 리듬용 여백 장치이므로 지우지 말고 위치만 유지한다.")
kicker(s, "§03  ·  ADVISORY RECORD  /  자문 기록")
tracker(s, 3)
text(s, 0.75, 0.55, 2.5, 3.0, P("“", sr(300, 300, BOR)), check=False, wrap=False)
text(s, 1.9, 2.05, 9.6, 2.4, P("디지털화는 원본을 대신하지 않는다. 원본이 사라지는 날을 대비해 기억을 한 벌 더 만들어 두는 일이다.",
                              sr(300, 34, INK, spc=-0.6), ls=1.32))
line(s, 1.9, 4.75, 3.2, 4.75, INK, 1.0)
text(s, 1.9, 4.88, 6.0, 0.24, P("Q-01  ·  CNA-ADV-2026-03  ·  p.14", mo(8.5, MUT, spc=0.8)), anchor="m")
text(s, 1.9, 5.16, 6.0, 0.34, P([("윤서경", sr(600, 14)), ("   국립청람기록원 보존과학실장", sr(400, 11, IDX))]), anchor="m")
text(s, 1.9, 5.5, 6.0, 0.28, P("2026년 5월 디지털 전환 자문회의 회의록에서", sr(400, 10, MUT)), anchor="m")
hatch(s, [(9.6, 5.55, 3.85, 2.05)], BOR, gap=0.08, lw=0.6)
box(s, 9.6, 5.55, 3.75, 2.0, line=RUL, lw=0.75)
text(s, 10.45, 2.9, 4.0, 0.4, P("CNA·ADV·2026·03 — 영구 보존", mo(7.5, MUT, spc=1.5), a="c"), anchor="m", rot=270, check=False)

# ═════════════════════════ 간지 04 ═════════════════════════
divider(4, "PRESERVATION PLAN", "필름 서고가 가장 급하다. 2027년 6월 냉동 보관고 준공이 관문이다.",
        [("19", "잔여 27개월 일정과 예산"), ("20", "서고 배치와 보존 환경"), ("21", "판권")])

# ═════════════════════════ 19 수직 인덱스 타임라인 + 예산 대장 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 수직 인덱스 타임라인] 왼쪽 등폭 연월 칸(우측 정렬) + 1pt 세로 룰 + 오른쪽 세리프 사건. 완료=잉크 사각, 계획=윤곽 사각, 현재=큰 잉크 사각 + CURRENT. "
                      "오른쪽 예산 대장은 텍스트 표이므로 연도를 추가하면 행 간격 0.42in를 유지한다. 아래 두 진척 막대(집행률·처리율)를 함께 고친다.")
kicker(s, "§04  ·  PRESERVATION PLAN  /  잔여 일정과 예산")
tracker(s, 4)
title(s, "남은 27개월의 관문은 2027년 6월 필름 냉동 보관고 준공이며, 예산 집행률보다 처리율이 1.3%p 앞서 있다")
figtab(s, L, 1.86, 6.9, "FIG. 10", "2차 사업 이정표", "2024.03–2028.12")
TL = [("2024.03", "d", "2차 사업 착수", "고속 스캐너 14대 · 필름 스캐너 4대 도입"),
      ("2024.11", "d", "메타데이터 표준 CNA-MD 3.0 적용", "건 단위 필수 기술 요소 9개로 통일"),
      ("2025.06", "d", "온라인 열람 서비스 개편", "공개 기록 150만 건 돌파"),
      ("2026.06", "d", "누적 진척률 50% 돌파", "243만 건"),
      ("2026.09", "n", "중간 점검 — 현재", "262만 1천 건 · 53.9%"),
      ("2027.06", "p", "필름 냉동 보관고 준공", "−5℃ · 35%, 아세테이트 필름 11만 2천 건 이관"),
      ("2027.12", "p", "시청각 변환 라인 2기 가동", "릴테이프·비디오 하루 420건에서 840건으로"),
      ("2028.12", "p", "2차 사업 종료", "목표 388만 8천 건 · 80.0%")]
RX = 1.95
line(s, RX, 2.28, RX, 6.62, INK, 1.0)
for k, (ym, st_, ev, ds) in enumerate(TL):
    y = 2.3 + k * 0.54
    text(s, L, y, 1.2, 0.3, P(ym, mo(10, INK if st_ != "p" else MUT, b=st_ == "n"), a="r"), anchor="m")
    d = 0.2 if st_ == "n" else 0.12
    if st_ == "p":
        box(s, RX - d / 2, y + 0.15 - d / 2, d, d, fill=BG, line=INK, lw=0.75)
    else:
        box(s, RX - d / 2, y + 0.15 - d / 2, d, d, fill=INK)
    lab = [(ev, sr(600, 12, INK if st_ != "p" else IDX))]
    if st_ == "n":
        lab.append(("   CURRENT", mo(7.5, INK, b=True, spc=1.0)))
    text(s, 2.2, y, 5.2, 0.3, P(lab), anchor="m")
    text(s, 2.2, y + 0.27, 5.2, 0.22, P(ds, sr(400, 9, MUT)), anchor="m")
    if st_ == "n":
        line(s, RX + 0.12, y + 0.15, 2.15, y + 0.15, INK, 0.75)
# 오른쪽 예산 대장
ex = 7.95
text(s, ex, 1.86, 4.783, 0.25, P("연도별 예산 · 처리량", sr(600, 9, MUT, spc=0.8)), anchor="b")
line(s, ex, 2.11, R, 2.11, INK, 0.75)
EC = [(ex, 0.75, "연도", "l"), (ex + 0.8, 1.0, "예산 억 원", "r"), (ex + 1.85, 1.0, "집행", "r"), (ex + 2.9, 1.1, "처리 천 건", "r"), (ex + 4.05, 0.733, "상태", "r")]
for x, w, t, a in EC:
    text(s, x, 2.16, w, 0.24, P(t, sr(600, 8.5, MUT, spc=0.4), a=a), anchor="m")
line(s, ex, 2.44, R, 2.44, BOR, 0.5)
BUD = [("2024", "78", "78", "412", "완료"), ("2025", "86", "86", "498", "완료"), ("2026", "92", "50", "711E", "진행"),
       ("2027", "84", "—", "560E", "계획"), ("2028", "72", "—", "527E", "계획")]
for k, row in enumerate(BUD):
    y = 2.48 + k * 0.42
    if k == 2:
        box(s, ex, y, R - ex, 0.4, fill=SUR)
    for (x, w, _, a), v in zip(EC, row):
        text(s, x, y, w, 0.4, P(v, mo(10.5, INK if k < 3 else MUT, b=(k == 2)), a=a), anchor="m")
    line(s, ex, y + 0.42, R, y + 0.42, BOR, 0.5)
y = 2.48 + 5 * 0.42
line(s, ex, y, R, y, INK, 1.0)
for (x, w, _, a), v in zip(EC, ("계", "412", "214", "2,708", "")):
    text(s, x, y + 0.02, w, 0.38, P(v, mo(10.5, INK, b=True) if x != ex else sr(600, 10.5), a=a), anchor="m")
for k, (lab, v, kd, ds) in enumerate([("예산 집행률", 51.9, "solid", "214 ÷ 412억 원"), ("목표 대비 처리율", 53.2, "hatch", "1,441 ÷ 2,708천 건")]):
    y = 5.25 + k * 0.68
    text(s, ex, y, 2.6, 0.26, P([(lab, sr(600, 10)), ("   " + ds, mo(8, MUT))]), anchor="m")
    text(s, R - 1.0, y, 1.0, 0.26, P(f"{v:.1f}%", mo(11, INK, b=True), a="r"), anchor="m")
    box(s, ex, y + 0.3, R - ex, 0.16, fill=SAL, line=INK, lw=0.5)
    bw = (R - ex) * v / 100
    if kd == "solid":
        box(s, ex, y + 0.3, bw, 0.16, fill=INK)
    else:
        hatch(s, [(ex, y + 0.3, bw, 0.16)], INK, gap=0.045, lw=0.5)
        box(s, ex, y + 0.3, bw, 0.16, line=INK, lw=0.75)
foot(s, "처리 합계 2,708천 건 = 2028 목표 3,888 − 사업 전 누적 1,180. 2026 집행은 9월 말 기준.", "2차 사업 실행계획(2026 개정), 재정 집행 대장(2026.09)")

# ═════════════════════════ 20 서고 배치도 + 환경 표 ═════════════════════════
s = D.slide(LB, notes="[02 본문 · 색인 대장 — 서고 배치도 + 네이티브 표] 왼쪽 배치도는 서고 4실 × 서가 열 6개를 각진 도형으로 그린다. 긴급=잉크, 위험=빗금, 안정=윤곽. "
                      "오른쪽 환경 표는 네이티브 표이며 조치가 가장 급한 칸 1개만 잉크로 채운다. 서가 수가 바뀌면 열 폭 0.3in·간격 0.14in를 유지한다.")
kicker(s, "§04  ·  PRESERVATION PLAN  /  서고 배치와 보존 환경")
tracker(s, 4)
title(s, "제2보존동 서가 24개 열 중 긴급 이관 대상 3개 열이 모두 필름 서고(S3)에 몰려 있다")
figtab(s, L, 1.86, 5.92, "FIG. 11", "제2보존동 서고 배치", "서가 열 24개")
ROOM = [("S1", "종이 기록 · A·E", (0.6, 2.3), {3: "h", 4: "h"}), ("S2", "지도·도면 · B", (3.62, 2.3), {}),
        ("S3", "필름·사진 · C", (0.6, 4.4), {0: "h", 1: "s", 2: "s", 3: "h", 4: "s"}), ("S4", "시청각 · D", (3.62, 4.4), {1: "h", 2: "h", 5: "h"})]
hr = []
for code, nm, (rx, ry), flag in ROOM:
    box(s, rx, ry, 2.9, 1.98, line=INK, lw=0.75, fill=SAL)
    text(s, rx + 0.12, ry + 0.06, 2.7, 0.28, P([(code + "  ", mo(9.5, INK, b=True)), (nm, sr(400, 9.5, IDX))]), anchor="m")
    for j in range(6):
        x, y = rx + 0.2 + j * 0.46, ry + 0.45
        f = flag.get(j)
        if f == "s":
            box(s, x, y, 0.3, 1.18, fill=INK)
        else:
            box(s, x, y, 0.3, 1.18, fill=BG if f == "h" else None, line=INK if f == "h" else RUL, lw=0.75)
            if f == "h":
                hr.append((x, y, 0.3, 1.18))
        text(s, x - 0.05, ry + 1.66, 0.4, 0.22, P(f"{j+1:02d}", mo(7, MUT), a="c"), anchor="m")
hatch(s, hr, INK, gap=0.055, lw=0.5)
for k, (kd, lab) in enumerate([("solid", "긴급 3"), ("hatch", "위험 7"), ("outline", "안정 14")]):
    x = L + k * 1.6
    swatch(s, x, 6.52, kd, d=0.15)
    text(s, x + 0.22, 6.46, 1.3, 0.26, P(lab, sr(400, 9, IDX)), anchor="m")
figtab(s, 6.95, 1.86, 5.783, "TAB. 02", "서고별 보존 환경", "기준 대비 2026.09 측정")
tb = Table(s, 6.95, 2.28, [0.6, 1.4, 1.05, 1.05, 1.683], [0.42, 0.78, 0.78, 0.78, 0.78])
for c, t in enumerate(["서고", "보존 대상", "기준", "측정", "조치 · 시기"]):
    tb.cell(0, c, P(t, sr(600, 9, BG, spc=0.4)))
    tb.fill(0, c, INK)
ENV = [("S1", "종이 기록\nA 행정 · E 간행물", "18℃ · 50%", "21.4℃ · 58%", "항온항습기 교체\n2027.03"),
       ("S2", "지도·도면\nB", "18℃ · 50%", "18.6℃ · 51%", "현 상태 유지"),
       ("S3", "필름·사진\nC 아세테이트 포함", "2℃ · 35%", "9.8℃ · 44%", "냉동 보관고 이관\n2027.06"),
       ("S4", "시청각\nD 릴·비디오", "15℃ · 40%", "17.2℃ · 46%", "재생 장비 확보\n2028 전량 변환")]
for r, (code, tgt, std, cur, act) in enumerate(ENV, start=1):
    a1, a2 = tgt.split("\n")
    tb.cell(r, 0, P(code, mo(11, INK, b=True)))
    tb.cell(r, 1, [P(a1, sr(600, 10.5)), P(a2, sr(400, 8.5, MUT))])
    tb.cell(r, 2, P(std, mo(9, IDX)))
    tb.cell(r, 3, P(cur, mo(9, INK, b=(r == 3))))
    b1 = act.split("\n")
    hot = (r == 3)
    tb.cell(r, 4, [P(b1[0], sr(600, 10, BG if hot else INK))] + ([P(b1[1], mo(8.5, BOR if hot else MUT))] if len(b1) > 1 else []))
    if hot:
        tb.fill(r, 4, INK)
        for c in range(4):
            tb.fill(r, c, SUR)
    tb.hline(r, BOR, 0.5)
tb.finalize()
text(s, 6.95, 5.95, 5.783, 0.6, [P([("식초증후군 위험", sr(600, 10)), ("   A-D 지수 1.5 이상", mo(8, MUT))]),
                                P("아세테이트 필름 112천 건 중 34.7천 건(31%). 냉동 이관 전 S3-02·03·05 열부터 디지털화한다.", sr(400, 9.5, IDX), ls=1.3)])
foot(s, "F 박물은 제1보존동 별도 수장고. 측정값은 2026.07–09 일평균의 평균.", "보존과학실 서고 환경 기록(2026.09), 필름 열화 조사(2026.04)")

# ═════════════════════════ 21 판권 (잉크) ═════════════════════════
s = D.slide(LI, notes="[05 빈 면 · 잉크 — 판권 · 뒤표지] 표지의 카드 서랍을 잉크 바탕으로 반복해 덱을 닫는다. 맨 앞 목록 카드만 베이지로 두고 발행·문의·공개 구분·보존 기간을 타자 행으로 적는다. "
                      "위 문장은 문서 등록 사실을 말하는 한 문장으로 교체한다.")
kicker(s, "COLOPHON  ·  판권", dark=True)
text(s, L, 0.85, 9.5, 1.5, [P("이 보고서는 CNA-DIG-2026-07로 등록되어", sr(600, 32, BG, spc=-0.8), ls=1.12),
                            P("영구 보존된다.", sr(600, 32, BG, spc=-0.8), ls=1.12)])
text(s, L, 2.38, 7.5, 0.3, P("다음 보고 2027년 5월 — 2027년 상반기 실적과 냉동 보관고 이관 결과", sr(400, 12, BOR)), anchor="m")
ftop = card_stack(s, CLASSES + [("CNA", "DIG-2026-07")], [None] * 7, y0=3.15, dark=True)
catalog_lines(s, ftop, ["CNA-DIG", "2026-07"], [
    "발행  국립청람기록원 디지털보존과        문의  기록정보팀 · 내선 4127",
    "공개 구분  공개        보존 기간  영구        등록  2026. 11. 20.",
    "21 folios  ·  도판 11  ·  표 2  ·  이 문서의 수치는 2026.09.30 등록 대장 기준"], dark=True)

D.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.pptx"))
for w in WARN:
    print("WARN", w)
print(f"slides={len(D.prs.slides)} warns={len(WARN)}")
