# -*- coding: utf-8 -*-
"""ppt-soft-pastel-system-deck v5 — 하루곁 사용자 리서치 보고 템플릿 (21장)."""
import os, sys, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, FACE, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from lxml import etree

# ───────── 팔레트 (원본 tokens.json) ─────────
BG, WH, INK, MUT = "FAF7F4", "FFFFFF", "3A3640", "8A8492"
LIL, MIN, PEA = "C9BEEB", "A6DAC9", "F2C9AE"
LILD, MIND, PEAD = "8B72D9", "3FA98C", "E08A4E"
CORAL = "E0746C"
# 같은 계열 명도 단계
LILT, MINTT, PEAT = "EEE9FA", "E3F4EE", "FBEDE3"
LIL1, LIL2 = "DFD8F3", "D4CBEF"
HAIR, AXIS, BASE, SAND = "EDE8E2", "D6CFC7", "E3DDD6", "F3EFEB"
NL, NM, NR = "C9C3CF", "B9B3C0", "57525E"      # 새벽(잉크) 장 위 텍스트·룰

# ───────── 폰트: Quicksand(라틴) + Pretendard(한글 ea) / Nunito Sans + Pretendard ─────────
def _reg(key, latin, ea):
    t, b, f, _ = FACE[latin]
    FACE[key] = (t, b, f, ea)
    return key

QS7 = _reg("qs7", "quicksand-700", "semi")
QS6 = _reg("qs6", "quicksand-600", "semi")
QS5 = _reg("qs5", "quicksand-500", "med")
QS3 = _reg("qs3", "quicksand-300", "light")
NU4 = _reg("nu4", "nunitosans-400", "reg")
NU6 = _reg("nu6", "nunitosans-600", "semi")
NU8 = _reg("nu8", "nunitosans-800", "xbold")


def st(k, size, c, spc=0, **kw):
    return S(k, size, c, spc=spc, **kw)


ML, MR, W, H = 0.85, 12.483, 13.333, 7.5
TITLE_W, TITLE_H = 10.6, 1.0

D = Deck({"name": "Soft Pastel System",
          "colors": {"dk1": INK, "lt1": WH, "dk2": MUT, "lt2": BG,
                     "accent1": LILD, "accent2": MIND, "accent3": PEAD,
                     "accent4": LIL, "accent5": MIN, "accent6": PEA,
                     "hlink": LILD, "folHlink": MUT},
          "major": "Pretendard SemiBold", "minor": "Pretendard"})
L_COVER, L_NIGHT, L_SEC, L_BODY, L_CANVAS = ("01 표지 · 버블 블룸", "05 캔버스 · 새벽", "03 간지 · 파스텔 색면",
                                             "02 본문 · 결론 제목", "04 캔버스 · 오프화이트")
D.keep_layouts({0: L_COVER, 1: L_NIGHT, 2: L_SEC, 5: L_BODY, 6: L_CANVAS})


# ───────── 로컬 헬퍼 ─────────
def rbox(s, x, y, w, h, fill=None, r=0.22, line=None, lw=0.75, dash=None, paras=None, anchor="m",
         inset=0.12, inset_tb=0.04, alpha=None, check=True):
    sh = box(s, x, y, w, h, fill=fill, line=line, lw=lw, dash=dash, shape="round",
             adj=[min(0.5, r / min(w, h))], paras=paras, anchor=anchor, inset=inset, inset_tb=inset_tb, check=check)
    if alpha is not None and fill:
        set_fill(sh, fill, alpha=alpha)
    return sh


def pill(s, x, y, w, h, fill=None, **kw):
    return rbox(s, x, y, w, h, fill=fill, r=h / 2, **kw)


def circ(s, cx, cy, d, fill=None, line=None, lw=1.0, alpha=None, lalpha=None, dash=None):
    sh = box(s, cx - d / 2, cy - d / 2, d, d, fill=fill, line=line, lw=lw, dash=dash, shape="oval")
    if alpha is not None and fill:
        set_fill(sh, fill, alpha=alpha)
    if lalpha is not None and line:
        line_alpha(sh, lalpha)
    return sh


def shadow(sh, color=LIL, alpha=0.26, blur=20, dist=6):
    """소프트 컬러 섀도(정체성) — effectLst는 spPr의 ln 뒤에 둔다."""
    spPr = sh._element.spPr
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    eff = etree.Element(qn("a:effectLst"))
    o = etree.SubElement(eff, qn("a:outerShdw"))
    for k, v in (("blurRad", str(int(Pt(blur)))), ("dist", str(int(Pt(dist)))), ("dir", "5400000"),
                 ("algn", "t"), ("rotWithShape", "0")):
        o.set(k, v)
    c = etree.SubElement(o, qn("a:srgbClr"))
    c.set("val", color)
    etree.SubElement(c, qn("a:alpha")).set("val", str(int(alpha * 100000)))
    anchor = spPr.find(qn("a:ln"))
    if anchor is None:
        for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:prstGeom", "a:custGeom"):
            anchor = spPr.find(qn(tag))
            if anchor is not None:
                break
    anchor.addnext(eff)
    return sh


def rcap(sh):
    ln = sh._element.spPr.find(qn("a:ln"))
    if ln is not None:
        ln.set("cap", "rnd")
    return sh


def send_back(shapes):
    for sh in reversed(shapes):
        to_back(sh)


def rings(s, cx, cy, ds, color, lw=1.0, alphas=None):
    out = []
    for i, d in enumerate(ds):
        out.append(circ(s, cx, cy, d, None, color, lw, lalpha=(alphas[i] if alphas else None)))
    return out


def dotgrid(s, x, y, cols, rows, pitch, d, color, alpha=None):
    out = []
    for r in range(rows):
        for c in range(cols):
            out.append(circ(s, x + c * pitch, y + r * pitch, d, color, alpha=alpha))
    return out


def halo(s, cx, cy, d0, n, step, color, a=0.05):
    return [circ(s, cx, cy, d0 - i * step, color, alpha=a) for i in range(n)]


def spline(pts, k=14):
    out, n = [], len(pts)
    for i in range(n - 1):
        p0, p1, p2, p3 = pts[max(i - 1, 0)], pts[i], pts[i + 1], pts[min(i + 2, n - 1)]
        for j in range(k):
            t = j / k
            t2, t3 = t * t, t * t * t
            out.append(tuple(0.5 * (2 * p1[q] + (-p0[q] + p2[q]) * t + (2 * p0[q] - 5 * p1[q] + 4 * p2[q] - p3[q]) * t2
                                    + (-p0[q] + 3 * p1[q] - 3 * p2[q] + p3[q]) * t3) for q in (0, 1)))
    out.append(pts[-1])
    return out


SECS = [("01", "발견", LIL, LILD), ("02", "진단", MIN, MIND), ("03", "처방", PEA, PEAD)]


def tracker(s, cur, night=False):
    w, h, g = 0.98, 0.3, 0.08
    x0 = MR - 3 * w - 2 * g
    for i, (n, name, pc, dc) in enumerate(SECS):
        on = i == cur
        off_c = NM if night else MUT
        pill(s, x0 + i * (w + g), 0.5, w, h, fill=pc if on else None,
             line=None if on else (NR if night else AXIS), lw=0.75,
             paras=P([(n + "  ", st(QS7, 8.5, INK if on else off_c)), (name, st(QS6, 9, INK if on else off_c))], a="c"),
             inset=0.04, inset_tb=0)


def kicker(s, txt, color, x=ML, y=0.52, w=7.0):
    text(s, x, y, w, 0.26, P(txt, st(QS6, 9, color, spc=1.6)), anchor="m")


def title(s, txt, size=26):
    para = P(txt, st(QS7, size, INK, spc=-0.6), ls=1.1)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, TITLE_W, TITLE_H, label="title")


def ph_of(s, kinds):
    return [p for p in s.placeholders if p.placeholder_format.type in kinds][0]


def note(s, txt, y=6.56, w=10.4, color=MUT):
    text(s, ML, y, w, 0.34, P(txt, st(NU4, 8.5, color), ls=1.2))


def set_cross_between(ch, val="between"):
    for va in ch._chartSpace.iter(qn("c:valAx")):
        cb = va.find(qn("c:crossBetween"))
        if cb is None:
            cr = va.find(qn("c:crosses"))
            if cr is None:
                cr = va.find(qn("c:crossesAt"))
            cb = etree.Element(qn("c:crossBetween"))
            cr.addnext(cb)
        cb.set("val", val)


def dlab(ser, size, color, key=QS7, fmt=None, pos=XL_LABEL_POSITION.OUTSIDE_END):
    dl = ser.data_labels
    dl.show_value = True
    if fmt:
        dl.number_format = fmt
        dl.number_format_is_linked = False
    dl.position = pos
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)
    dl.font.name = FACE[key][0]


# ───────── 마스터·레이아웃 ─────────
bg(D.prs.slide_master, BG)
for nm in (L_NIGHT,):
    for ph in list(D.layouts[nm].placeholders):
        ph._element.getparent().remove(ph._element)
bg(D.layouts[L_NIGHT], NIGHT := INK)
bg(D.layouts[L_SEC], LIL)

lo = D.layouts[L_COVER]
style_placeholder(ph_of(lo, (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)), 0.85, 1.4, 5.7, 3.1, 60, QS7, INK,
                  spc=-2.0, ls=1.02, prompt="표지 제목 — 세 줄 이하")
style_placeholder(ph_of(lo, (PP_PLACEHOLDER.SUBTITLE,)), 0.85, 4.62, 4.9, 0.9, 13, NU4, INK, ls=1.4,
                  prompt="부제 — 보고서 범위와 결론 한 줄")
style_placeholder(ph_of(D.layouts[L_BODY], (PP_PLACEHOLDER.TITLE,)), ML, 0.86, TITLE_W, TITLE_H, 26, QS7, INK,
                  spc=-0.6, ls=1.1, prompt="결론을 한 문장으로 — 주어 + 수치 + 판단 (최대 2줄)")
lo = D.layouts[L_SEC]
style_placeholder(ph_of(lo, (PP_PLACEHOLDER.TITLE,)), 7.0, 2.0, 5.3, 1.6, 40, QS7, INK, spc=-1.2, ls=1.08,
                  prompt="장 제목 — 질문형 두 줄")
style_placeholder(ph_of(lo, (PP_PLACEHOLDER.BODY,)), 7.0, 3.72, 4.95, 1.0, 13, NU4, INK, ls=1.45,
                  prompt="이 장에서 답하는 것 — 두 문장")

sc = D.scratch()
for nm, lab_c, num_c in ((L_BODY, MUT, INK), (L_CANVAS, MUT, INK), (L_SEC, INK, INK), (L_NIGHT, NM, BG)):
    for cx, cy, c in ((0.915, 7.055, LIL), (1.005, 7.055, MIN), (0.96, 7.13, PEA)):
        D.move_to_layout(circ(sc, cx, cy, 0.13, c, alpha=0.9), nm)
    D.move_to_layout(text(sc, 1.15, 6.97, 4.0, 0.24, P("하루곁 사용자 리서치  ·  2026 H2", st(NU6, 8.5, lab_c)),
                          anchor="m"), nm)
    D.move_to_layout(D.field_box(sc.shapes, 11.98, 6.97, 0.5, 0.24, st(QS7, 9, num_c), align="r"), nm)


# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 버블 블룸] 시그니처 '버블 블룸'(라일락·민트·피치 반투명 원 3개 + 펄스 링)이 화면의 60% 이상을 덮는다. "
            "제목은 세 줄 이하로 줄바꿈해 플레이스홀더에 넣고, 원의 위치·크기는 바꾸지 않는다. 펄스 링 옆 '03:12'는 덱의 핵심 수치 하나로 교체한다.")
deco = [circ(s, 10.6, 2.6, 8.0, LIL, alpha=0.88), circ(s, 7.6, 5.9, 5.6, MIN, alpha=0.8),
        circ(s, 12.6, 6.4, 4.0, PEA, alpha=0.85)]
deco += dotgrid(s, 9.25, 0.85, 12, 9, 0.29, 0.05, WH, alpha=0.7)
send_back(deco)
circ(s, 8.95, 4.35, 0.28, LILD)
rings(s, 8.95, 4.35, [0.62, 1.0], LILD, 1.25, [0.7, 0.35])
text(s, 9.35, 4.12, 2.6, 0.5, [P("03:12", st(QS7, 15, INK)), P("가장 많은 기록이 시작되는 시각", st(NU6, 8.5, INK))])
text(s, ML, 0.78, 6.0, 0.3, P("HARUGYEOT  ·  UX RESEARCH REPORT  ·  2026 H2", st(QS6, 9, LILD, spc=2.2)), anchor="m")
para = [P("새벽 3시의", st(QS7, 60, INK, spc=-2.0), ls=1.02), P("부모에게", st(QS7, 60, INK, spc=-2.0), ls=1.02),
        P("더 가까이", st(QS7, 60, INK, spc=-2.0), ls=1.02)]
fill_tf(s.shapes.title.text_frame, para)
_check_fit(para, 5.7, 3.1, label="cover title")
para = [P("하루곁 사용자 리서치 결과 보고 —", st(NU4, 13, INK), ls=1.4),
        P("페르소나·여정·만족도로 정한 2027 개선 과제", st(NU4, 13, INK), ls=1.4)]
fill_tf(ph_of(s, (PP_PLACEHOLDER.SUBTITLE,)).text_frame, para)
_check_fit(para, 4.9, 0.9, label="cover sub")
text(s, ML, 6.2, 3.9, 0.62, [P("곁랩스 UX리서치팀  ·  2026. 11. 28", st(NU6, 10, INK)),
                             P("GL-UXR-2026-11  ·  INTERNAL", st(QS6, 8.5, MUT, spc=1.2), sb=3)])


# ═════════════════════════ 02 목차 ═════════════════════════
s = D.slide(L_CANVAS, notes="[04 캔버스 · 오프화이트] 목차 원형. 왼쪽은 덱을 요약하는 헤드라인, 오른쪽은 장마다 Quicksand 큰 번호(장 색의 진한 톤)·제목·포함 내용·쪽 범위 알약이다. "
            "장이 4개 이상이면 행 높이를 1.6in에서 1.2in로 줄이고, 쪽 범위 알약 색은 장 색의 옅은 틴트를 유지한다.")
kicker(s, "CONTENTS", LILD, y=0.75)
text(s, ML, 1.25, 4.3, 1.9, P("세 장으로\n읽는 하반기", st(QS7, 40, INK, spc=-1.5), ls=1.08))
text(s, ML, 3.1, 3.9, 1.1, P("누가 언제 앱을 여는지 보고, 어디서 떠나는지 진단한 뒤, 2027년에 고칠 여섯 가지를 정했다.",
                            st(NU4, 12, MUT), ls=1.45))
deco = [circ(s, 1.75, 5.55, 1.7, LIL, alpha=0.85), circ(s, 2.75, 5.25, 1.25, MIN, alpha=0.8),
        circ(s, 2.45, 6.25, 0.95, PEA, alpha=0.85)]
rings(s, 2.45, 6.25, [1.3], PEAD, 1.0, [0.45])
rows = [("01", "발견 — 누가, 언제 앱을 여는가", "핵심 페르소나 · 세 유형 비교 · 사용 여정 · 새벽 3시 12분 · 시간대별 기록", "p.04–09", LILT, LILD),
        ("02", "진단 — 어디서 떠나고 왜 실망하는가", "리텐션 곡선 · 중요도×만족도 · 상담 퍼널 · NPS와 비추천 이유 · 인터뷰의 한 문장", "p.10–15", MINTT, MIND),
        ("03", "처방 — 2027년에 무엇을 고치는가", "원탭 기록 · 리텐션 브리지 · 2027 로드맵 · 과제 카드표", "p.16–20", PEAT, PEAD)]
line(s, 5.4, 1.15, MR, 1.15, HAIR, 0.75)
for i, (n, t, sub, pg, tint, dc) in enumerate(rows):
    y = 1.15 + i * 1.6
    text(s, 5.4, y + 0.18, 1.4, 1.0, P(n, st(QS7, 58, dc, spc=-2)), wrap=False)
    text(s, 6.95, y + 0.3, 5.5, 0.42, P(t, st(QS7, 20, INK, spc=-0.4)))
    text(s, 6.95, y + 0.82, 4.1, 0.6, P(sub, st(NU4, 10.5, MUT), ls=1.35))
    pill(s, 11.25, y + 0.88, 1.23, 0.34, tint, paras=P(pg, st(QS7, 10, dc), a="c"), inset=0.04, inset_tb=0)
    line(s, 5.4, y + 1.6, MR, y + 1.6, HAIR, 0.75)


# ═════════════════════════ 03 리서치 설계 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 리서치 설계 원형 — 큰 숫자 1개 + 방법 목록 + 벤 다이어그램(버블 블룸 변주). "
            "원 크기는 표본 규모의 순서만 반영하고, 세 원이 겹치는 중앙 알약에는 모든 방법이 공통으로 짚은 결론을 쓴다. 방법이 2개면 원 2개로 줄인다.")
kicker(s, "RESEARCH DESIGN  ·  2026.07–09", LILD)
title(s, "설문·인터뷰·다이어리가 같은 두 지점을 가리켰다 —\n새벽 기록, 그리고 생후 100일")
text(s, ML, 1.84, 4.7, 1.45, P("1,282", st(QS7, 96, INK, spc=-3)), wrap=False)
text(s, ML, 3.52, 4.6, 0.36, P("명·가구가 세 가지 방법으로 참여했다", st(QS7, 13, INK)))
meth = [("설문", "1,240명", "앱 내 설문, 9월 3주", LIL), ("심층 인터뷰", "24명", "90분 화상, 9월", MIN),
        ("다이어리 스터디", "18가구", "14일 기록, 8월", PEA), ("로그 분석", "2,140만 건", "기록 로그, 7–9월", AXIS)]
line(s, ML, 4.02, 5.6, 4.02, HAIR, 0.75)
for i, (a, b, c, col) in enumerate(meth):
    y = 4.02 + i * 0.56
    circ(s, ML + 0.07, y + 0.28, 0.13, col)
    text(s, ML + 0.24, y, 1.3, 0.56, P(a, st(NU6, 10.5, INK)), anchor="m")
    text(s, 2.3, y, 1.4, 0.56, P(b, st(QS7, 15, INK)), anchor="m")
    text(s, 3.72, y, 1.9, 0.56, P(c, st(NU4, 9.5, MUT)), anchor="m")
    line(s, ML, y + 0.56, 5.6, y + 0.56, HAIR, 0.75)
deco = [circ(s, 7.9, 3.75, 3.4, LIL, alpha=0.78), circ(s, 10.2, 3.6, 3.0, MIN, alpha=0.75),
        circ(s, 9.1, 5.05, 2.8, PEA, alpha=0.78)]
text(s, 6.45, 2.95, 1.5, 0.75, [P("설문", st(QS7, 11, INK)), P("1,240명", st(QS7, 20, INK))])
text(s, 10.4, 2.85, 1.4, 0.75, [P("인터뷰", st(QS7, 11, INK), a="r"), P("24명", st(QS7, 20, INK), a="r")])
text(s, 8.35, 5.55, 1.5, 0.75, [P("다이어리", st(QS7, 11, INK), a="c"), P("18가구", st(QS7, 20, INK), a="c")])
cp = pill(s, 8.33, 3.95, 1.55, 0.6, WH, paras=[P("새벽 기록", st(QS7, 10.5, INK), a="c"),
                                              P("생후 100일", st(QS7, 10.5, INK), a="c")], inset=0.06, inset_tb=0.02)
shadow(cp, LILD, 0.25, 16, 5)
line(s, 9.88, 4.3, 10.62, 5.2, LILD, 0.75)
circ(s, 10.62, 5.2, 0.07, LILD)
text(s, 10.72, 5.08, 1.76, 0.95, [P("세 방법이 모두 짚은 문제", st(QS6, 8.5, LILD, spc=0.4)),
                                  P("새벽 한 손 기록, 100일 이후 '다음 단계' 부재", st(NU6, 10, INK), ls=1.3, sb=2)])
note(s, "주: 참여자 중복 없음. 로그 분석은 MAU 41.2만 가구의 익명 집계.   출처: 곁랩스 UX리서치팀, 2026 H2 사용자 리서치")


# ═════════════════════════ 간지 공통 ═════════════════════════
def section(num, kick, ttl, body, items, col, others, notes):
    s = D.slide(L_SEC, notes=notes)
    if col != LIL:
        bg(s, col)
    deco = rings(s, 3.1, 4.35, [4.6, 5.8, 7.0, 8.2], WH, 1.0, [0.75, 0.55, 0.38, 0.22])
    deco += [circ(s, 12.6, 0.8, 4.4, others[0], alpha=0.85), circ(s, 11.0, 6.95, 2.6, others[1], alpha=0.9)]
    deco += rings(s, 11.0, 6.95, [3.2], WH, 1.0, [0.6])
    send_back(deco)
    text(s, ML, 0.6, 5.0, 0.28, P(kick, st(QS6, 9.5, INK, spc=2.5)), anchor="m")
    text(s, 0.45, 1.25, 6.4, 4.5, P(num, st(QS7, 300, WH, spc=-12)), wrap=False)
    para = P(ttl, st(QS7, 40, INK, spc=-1.2), ls=1.08)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, 5.3, 1.6, label="sec title")
    para = P(body, st(NU4, 13, INK), ls=1.45)
    fill_tf(ph_of(s, (PP_PLACEHOLDER.BODY,)).text_frame, para)
    _check_fit(para, 4.95, 1.0, label="sec body")
    line(s, 7.0, 4.92, 11.9, 4.92, INK, 0.75)
    text(s, 7.0, 5.02, 4.95, 1.62, [P([(a + "   ", st(QS7, 10, INK)), (b, st(NU6, 10.5, INK))], lsp=22) for a, b in items])
    return s


section("01", "CHAPTER 01  ·  발견", "누가, 언제\n앱을 여는가",
        "세 유형의 부모, 하루 24시간의 기록 리듬, 설치부터 돌까지의 여정을 본다. 그리고 새벽 3시 12분.",
        [("05", "핵심 페르소나 — 새벽 당번 서윤"), ("06", "세 유형 비교"), ("07", "설치부터 돌까지의 사용 여정"),
         ("08", "새벽 3시 12분"), ("09", "시간대별 기록 비중")], LIL, (MIN, PEA),
        "[03 간지 · 파스텔 색면] 장 색(라일락→민트→피치)으로 배경 전체를 칠하고, 흰색 300pt 장 번호와 흰 동심원(리플)을 왼쪽에 둔다. "
        "나머지 두 파스텔 원은 오른쪽 위·아래에서 화면 밖으로 잘린다. 제목은 질문형 두 줄, 아래 목록은 이 장의 쪽 번호와 제목이다.")


# ═════════════════════════ 05 페르소나 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 핵심 페르소나 원형 — 왼쪽 잘린 큰 원 안의 비중 숫자, 오른쪽 이름·인용·24시간 기록 스트립·바라는 것/불편한 것. "
            "24시간 스트립의 점은 시각(시)×0.33in로 놓고, 핵심 사건 1개만 진한 라일락 + 펄스 링으로 표시한다. 다른 페르소나는 원 색을 민트·피치로 바꾼다.")
tracker(s, 0)
kicker(s, "01 발견  —  PRIMARY PERSONA", LILD)
title(s, "핵심 페르소나 '새벽 당번 서윤' — 응답자의 46%이고, 기록의 48%를 자정부터 새벽 6시 사이에 남긴다")
deco = [circ(s, 1.55, 4.55, 4.3, LIL, alpha=0.9), circ(s, 3.55, 6.15, 1.3, MIN, alpha=0.85)]
text(s, ML, 3.3, 3.0, 1.55, P([("46", st(QS7, 110, INK, spc=-4)), ("%", st(QS7, 40, INK))]), wrap=False)
text(s, ML, 4.95, 2.7, 0.6, P("설문 응답자 1,240명 중\n서윤형으로 분류된 비율", st(NU6, 10, INK), ls=1.3))
RX, RW = 4.55, MR - 4.55
text(s, RX, 2.0, RW, 0.45, P([("서윤", st(QS7, 22, INK)), ("   34세 · 맞벌이 · 첫째 4개월 · 육아휴직 중", st(NU4, 12, MUT))]), anchor="m")
text(s, RX, 2.5, RW, 0.98, P([("“ ", st(QS7, 22, LILD)),
                              ("밤에는 기록이 아니라 생존이에요. 일단 먹이고, 기억나면 아침에 몰아서 적어요.", st(QS5, 15, INK))], ls=1.3))
text(s, RX, 3.5, RW, 0.26, P("서윤의 24시간  —  다이어리 스터디 7일 차, 2026.08.14", st(QS6, 9, MUT, spc=0.4)), anchor="m")
TY, HR = 4.0, RW / 24
pill(s, RX, TY, RW, 0.34, HAIR)
pill(s, RX, TY, 6 * HR, 0.34, LIL, alpha=0.6)
pill(s, RX + 22 * HR, TY, 2 * HR, 0.34, LIL, alpha=0.6)
for hh in (0.667, 5.833, 9.167, 12.5, 15.75, 19.083, 22.333):
    circ(s, RX + hh * HR, TY + 0.17, 0.17, LILD)
for hh in (1.5, 4.083, 10.5, 14.0, 20.5):
    circ(s, RX + hh * HR, TY + 0.17, 0.13, MIND)
for hh in (7.0, 11.667, 17.333, 23.167):
    circ(s, RX + hh * HR, TY + 0.17, 0.13, PEAD)
fx = RX + 3.2 * HR
circ(s, fx, TY + 0.17, 0.19, LILD)
rings(s, fx, TY + 0.17, [0.44, 0.68], LILD, 1.0, [0.6, 0.3])
for hh in (0, 6, 12, 18, 24):
    text(s, RX + hh * HR - 0.3, 4.42, 0.6, 0.2, P(f"{hh:02d}", st(QS6, 8.5, MUT), a="c"), anchor="m")
text(s, fx - 0.5, 4.62, 1.0, 0.22, P("03:12 수유", st(QS7, 9, LILD), a="c"), anchor="m")
text(s, 8.6, 4.42, 3.88, 0.22, P([("●", st(QS7, 8.5, LILD)), (" 수유 8회   ", st(NU4, 8.5, MUT)), ("●", st(QS7, 8.5, MIND)),
                                  (" 수면 5회   ", st(NU4, 8.5, MUT)), ("●", st(QS7, 8.5, PEAD)), (" 기저귀 4회", st(NU4, 8.5, MUT))], a="r"),
     anchor="m")
line(s, RX, 5.0, MR, 5.0, HAIR, 0.75)
for x0, lab, col, items in ((RX, "바라는 것", MIND, ["잠금화면에서 손가락 하나로 기록", "새벽에는 눈부시지 않은 어두운 화면", "아침에 밤사이 기록을 한 장으로 확인"]),
                            (8.6, "불편한 것", PEAD, ["수유 기록 한 건에 탭 5회, 7.4초", "알림이 하루 9회 — 밤에도 울린다", "100일이 지나자 볼 것이 없어졌다"])):
    text(s, x0, 5.1, 3.7, 0.26, P(lab, st(QS7, 10, col)), anchor="m")
    text(s, x0, 5.4, 3.85, 0.95, [P(t, st(NU4, 10.5, INK), lsp=19) for t in items])
note(s, "주: 페르소나는 설문 군집 분석(k=3)과 인터뷰 24명을 결합해 정의. 자정~6시 기록 비중 48%는 서윤형 가구의 기록 로그 기준.   출처: 곁랩스 UX리서치팀")


# ═════════════════════════ 06 페르소나 비교 표 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 유형 비교 표 원형 — 흰 라운드 카드(소프트 컬러 섀도) 위 네이티브 표. 셀 텍스트만 교체하고, "
            "비중 숫자는 유형 색의 진한 톤, 핵심 유형 행만 아주 옅은 라일락으로 칠한다. 열을 늘리면 열 폭 합계가 11.13in를 넘지 않게 맞춘다.")
tracker(s, 0)
kicker(s, "01 발견  —  THREE TYPES", LILD)
title(s, "세 유형 모두 매일 기록하지만, 앱을 여는 시간과 이유가 다르다")
card = rbox(s, ML, 2.0, MR - ML, 4.3, WH, r=0.25)
shadow(card, LIL, 0.22, 22, 6)
cols = [2.0, 0.9, 1.1, 1.55, 1.75, 2.05, 1.78]
tb = Table(s, 1.1, 2.18, cols, [0.48, 1.18, 1.18, 1.18])
hdr = ["유형", "비중", "자녀 월령", "주 사용 시간대", "가장 많이 쓰는 기능", "핵심 불편", "하루곁에 바라는 것"]
for c, h_ in enumerate(hdr):
    tb.cell(0, c, P(h_, st(QS6, 9, MUT, spc=0.4)), anchor="b", mb=0.08)
data = [("서윤형", "새벽 당번", "46%", "0–6개월", "00–06시\n기록의 48%", "수유·수면 기록", "새벽 한 손 기록 한 건에 7.4초가 걸린다", "잠금화면에서 바로 기록", LILD, LIL),
        ("도현형", "주말 아빠", "31%", "6–12개월", "19–23시, 주말", "성장 곡선·예방접종", "평일 기록의 맥락을 몰라 대화가 끊긴다", "배우자 기록 요약 알림", MIND, MIN),
        ("정숙형", "함께 키우는 할머니", "23%", "3–9개월", "09–17시", "수유 기록·소아과 상담", "글씨가 작고 메뉴 위치가 자꾸 바뀐다", "큰 글씨 모드, 고정된 홈", PEAD, PEA)]
for r, (nm, sub, pct, age, tm, feat, pain, want, dc, pc) in enumerate(data, start=1):
    tb.cell(r, 0, [P(nm, st(QS7, 14, INK)), P(sub, st(NU4, 10, MUT), sb=2)], ml=0.34)
    tb.cell(r, 1, P(pct, st(QS7, 22, dc)))
    tb.cell(r, 2, P(age, st(NU6, 10.5, INK)))
    tb.cell(r, 3, P(tm, st(NU4, 10.5, INK), ls=1.3))
    tb.cell(r, 4, P(feat, st(NU4, 10.5, INK), ls=1.3))
    tb.cell(r, 5, P(pain, st(NU4, 10.5, INK), ls=1.3), mr=0.18)
    tb.cell(r, 6, P(want, st(NU6, 10.5, INK), ls=1.3))
    if r == 1:
        for c in range(len(cols)):
            tb.fill(r, c, "F6F3FC")
tb.hline(0, AXIS, 1.0)
tb.hline(1, HAIR, 0.75)
tb.hline(2, HAIR, 0.75)
tb.finalize()
for r, (*_, dc, pc) in enumerate(data, start=1):
    x, y, w_, h_ = tb.cell_xy(r, 0)
    circ(s, x + 0.17, y + 0.36, 0.16, pc)
note(s, "주: 비중은 설문 응답자 1,240명 군집 분석(k=3) 결과. 시간대는 각 유형 가구의 기록 로그 최빈 구간.   출처: 곁랩스 UX리서치팀, 하루곁 기록 로그 2026.07–09")


# ═════════════════════════ 07 사용 여정 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 사용 여정 원형 — 단계 알약, 감정 곡선(진한 라일락 곡선 + 부푼 점), 하는 일·불편 2행. "
            "점의 y는 0선(3.75in)에서 점수×0.38in. 가장 낮은 단계 하나만 피치 진 채움 + 펄스 링 + 열 전체 피치 틴트 밴드로 강조한다.")
tracker(s, 0)
kicker(s, "01 발견  —  JOURNEY MAP", LILD)
title(s, "여정의 바닥은 생후 100일 — 수유 루틴이 바뀌는 3개월 차에 감정 점수가 −1.4까지 떨어진다")
CX0 = 2.15
CW_ = (MR - CX0) / 6
cxs = [CX0 + CW_ * (i + 0.5) for i in range(6)]
band = rbox(s, CX0 + 3 * CW_ + 0.04, 1.98, CW_ - 0.08, 4.5, PEAT, r=0.22)
stages = [("설치·첫 기록", "D1"), ("첫 2주", "D2–14"), ("새벽 수유 루틴", "3–8주"), ("100일 전환", "3개월"),
          ("이유식 시작", "5–6개월"), ("돌·성장 리포트", "12개월")]
for i, (nm, tm) in enumerate(stages):
    on = i == 3
    pl_ = pill(s, cxs[i] - (CW_ - 0.16) / 2, 2.08, CW_ - 0.16, 0.36, PEAD if on else WH,
               paras=P([(f"0{i + 1}  ", st(QS7, 9, WH if on else MUT)), (nm, st(QS7, 10, WH if on else INK))], a="c"),
               inset=0.04, inset_tb=0)
    if not on:
        shadow(pl_, LIL, 0.18, 10, 3)
    text(s, cxs[i] - 0.7, 2.5, 1.4, 0.2, P(tm, st(QS6, 8.5, MUT), a="c"), anchor="m")
Y0, U = 3.75, 0.38
for v, dash_ in ((2, "dot"), (0, "dash"), (-2, "dot")):
    line(s, CX0, Y0 - v * U, MR, Y0 - v * U, AXIS if v == 0 else HAIR, 0.75, dash=dash_)
    text(s, 1.6, Y0 - v * U - 0.1, 0.45, 0.2, P(("+" if v > 0 else ("−" if v < 0 else "")) + str(abs(v)), st(QS6, 8, MUT), a="r"),
         anchor="m")
text(s, ML, 3.2, 1.25, 0.55, [P("감정 점수", st(QS7, 10, INK)), P("−2 ~ +2", st(NU4, 8.5, MUT))])
vals = [1.2, 0.8, -0.6, -1.4, 0.2, 1.5]
pts = [(cxs[i], Y0 - v * U) for i, v in enumerate(vals)]
cv = poly(s, spline(pts), None, LILD, 2.75, closed=False)
rcap(cv)
for i, (v, (px, py)) in enumerate(zip(vals, pts)):
    if i == 3:
        rings(s, px, py, [0.55, 0.85], PEAD, 1.0, [0.6, 0.28])
        circ(s, px, py, 0.27, PEAD, WH, 2.0)
        text(s, px + 0.42, py - 0.17, 0.8, 0.34, P("−1.4", st(QS7, 14, PEAD)), anchor="m")
    else:
        circ(s, px, py, 0.25, MIN if v >= 0 else PEA, WH, 2.0)
        lab = ("+" if v > 0 else "−") + f"{abs(v):.1f}"
        yy = py - 0.42 if v >= 0 else py + 0.17
        text(s, px - 0.4, yy, 0.8, 0.25, P(lab, st(QS7, 10.5, INK), a="c"), anchor="m")
line(s, ML, 4.7, MR, 4.7, HAIR, 0.75)
line(s, ML, 5.52, MR, 5.52, HAIR, 0.75)
text(s, ML, 4.8, 1.25, 0.3, P("하는 일", st(QS7, 10, INK)))
text(s, ML, 5.62, 1.25, 0.3, P("불편·기회", st(QS7, 10, INK)))
does = ["출산 전후 설치, 첫 수유 기록", "수유·배변 매일 기록, 알림 설정", "새벽 2–4시 기록 집중, 아침에 몰아 적기",
        "수유 간격·수면이 바뀌고 기록 빈도가 준다", "이유식 메뉴와 알레르기 확인", "성장 리포트 저장, 가족과 공유"]
pains = ["가입 3분 — 무난하다", "알림이 하루 9회로 많다", "한 손 기록 7.4초, 화면이 너무 밝다",
         "'이제 뭘 기록하지' — 다음 단계 안내가 없다", "레시피는 있으나 계획 기능이 없다", "앨범 공유에 만족, 인쇄 요청이 많다"]
for i in range(6):
    x = CX0 + i * CW_ + 0.1
    text(s, x, 4.78, CW_ - 0.2, 0.7, P(does[i], st(NU4, 9.5, INK), ls=1.25))
    text(s, x, 5.6, CW_ - 0.2, 0.85, P(pains[i], st(NU6 if i == 3 else NU4, 9.5, PEAD if i == 3 else INK), ls=1.25))
note(s, "주: 감정 점수는 다이어리 스터디 18가구의 일일 응답(−2~+2)을 단계별로 평균.   출처: 곁랩스 다이어리 스터디 2026.08(14일), 심층 인터뷰 24명")


# ═════════════════════════ 08 새벽 3시 12분 (쇼피스) ═════════════════════════
s = D.slide(L_NIGHT, notes="[05 캔버스 · 새벽] 잉크 배경 임팩트 원형. 230pt 숫자 하나가 화면을 지배하고, 뒤에 라일락 5% 원 9겹을 겹친 후광을 둔다(그라디언트 대신 투명도 적층). "
            "숫자는 덱에서 가장 감정적인 수치 하나로 교체하고, 오른쪽 근거 수치는 2개를 넘기지 않는다.")
deco = halo(s, 3.9, 3.35, 7.6, 9, 0.7, LIL, 0.05)
deco += dotgrid(s, 8.4, 0.95, 14, 6, 0.3, 0.035, MUT, alpha=0.7)
tracker(s, 0, night=True)
kicker(s, "01 발견  —  NIGHT SHIFT", LIL)
text(s, 0.6, 1.05, 9.3, 3.7, P([("03", st(QS7, 230, BG, spc=-8)), (":", st(QS7, 230, LIL, spc=-8)),
                               ("12", st(QS7, 230, BG, spc=-8))]), wrap=False)
text(s, ML, 4.78, 8.8, 0.5, P([("새벽 3시 12분", st(QS7, 24, BG, spc=-0.5)),
                              ("   하루 중 수유 기록이 가장 많이 시작되는 시각", st(NU4, 13, NL))]), anchor="m")
text(s, ML, 5.36, 8.0, 0.26, P("기록 로그 2,140만 건  ·  2026.07–09  ·  분 단위 최빈값", st(QS6, 8.5, LIL, spc=1.4)), anchor="m")
for y, big, unit, desc in ((2.2, "14.6", "%", "02–04시 구간이 하루 기록에서 차지하는 비중"),
                           (3.95, "7.4", "초", "새벽 기록 1건 평균 소요 시간 — 낮(4.1초)의 1.8배")):
    line(s, 9.85, y, MR, y, NR, 0.75)
    text(s, 9.85, y + 0.12, 2.63, 0.78, P([(big, st(QS7, 44, LIL, spc=-1)), (unit, st(QS7, 18, LIL))]), wrap=False)
    text(s, 9.85, y + 0.92, 2.63, 0.6, P(desc, st(NU4, 10, NL), ls=1.35))
note(s, "출처: 하루곁 기록 로그(익명 집계), MAU 41.2만 가구, 2026.07.01–09.30. 소요 시간은 다이어리 스터디 18가구 화면 녹화 평균.", color=NM)


# ═════════════════════════ 09 시간대별 기록 (세로 막대) ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 세로 막대 + 해석 원형. replace_data로 12개 구간 값만 바꾸고, 정점 막대 1개만 진한 라일락(point 색)으로 다시 칠한다. "
            "야간 밴드(라일락 틴트 라운드 사각)와 34.2% 브래킷은 bar_geom으로 구간 위치를 계산해 옮긴다.")
tracker(s, 0)
kicker(s, "01 발견  —  24-HOUR RHYTHM", LILD)
title(s, "기록 3건 중 1건(34.2%)은 자정부터 새벽 6시 사이에 남겨진다")
text(s, ML, 2.0, 7.9, 0.3, P([("시간대별 기록 비중", st(QS7, 12, INK)), ("   2시간 구간 시작 시각 기준, %", st(NU4, 10, MUT))]), anchor="m")
hv = [9.4, 14.6, 10.2, 9.8, 8.1, 7.0, 6.9, 7.2, 6.8, 7.6, 6.4, 6.0]
cats = [f"{h_:02d}" for h_ in range(0, 24, 2)]
CXc, CYc, CWc, CHc, PL = ML, 2.35, 7.95, 4.05, (0.02, 0.16, 0.96, 0.74)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CXc, CYc, CWc, CHc, PL, 12, 45, 18)
cwid = PW / 12
rbox(s, PX + 0.03, PY - 0.05, 3 * cwid - 0.06, PH + 0.42, LILT, r=0.18)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기록 비중", hv, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CXc), E(CYc), E(CWc), E(CHc), cd).chart
chart_base(ch, 9, MUT, face=QS6, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 18, 0
axis_style(ch.category_axis, MUT, 9.5, line=AXIS, face=QS6)
pl = ch.plots[0]
pl.gap_width = 45
ser = pl.series[0]
fill_of(ser.format, LIL)
fill_of(ser.points[1].format, LILD)
dlab(ser, 10, INK, QS6, '0.0')
chart_fonts(ch, ea="Pretendard Medium")
yb = vy(14.6) - 0.5
x1, x2 = cc(0) - bw / 2, cc(2) + bw / 2
line(s, x1, yb, x2, yb, LILD, 1.0)
line(s, x1, yb, x1, yb + 0.09, LILD, 1.0)
line(s, x2, yb, x2, yb + 0.09, LILD, 1.0)
text(s, cc(1) - 1.0, yb - 0.32, 2.0, 0.3, P([("34.2%", st(QS7, 15, LILD)), ("  자정–06시", st(NU6, 9, INK))], a="c"), anchor="m")
kicker(s, "WHAT IT MEANS", LILD, x=9.25, y=2.02, w=3.2)
for i, (hd, ds) in enumerate((("02–04시가 하루의 정점", "14.6%로 낮 시간대(08–20시) 평균 7.3%의 2.0배다."),
                               ("밤 기록은 아침 몰아 쓰기로 이어진다", "06–08시 기록 9.8% 가운데 41%가 새벽 일을 나중에 적은 사후 입력이다."),
                               ("새벽 화면이 너무 밝다", "다이어리 18가구 중 13가구가 '화면 밝기'를 불편으로 적었다."))):
    y = 2.42 + i * 1.3
    line(s, 9.25, y, MR, y, HAIR, 0.75)
    text(s, 9.25, y + 0.12, 3.23, 0.32, P(hd, st(QS7, 13, INK)), anchor="m")
    text(s, 9.25, y + 0.48, 3.23, 0.72, P(ds, st(NU4, 10, MUT), ls=1.35))
note(s, "주: 기록 시작 시각 기준 2시간 구간, 12개 구간 합계 100%. 낮 시간대 평균 = 08–20시 6개 구간 평균.   출처: 하루곁 기록 로그 2,140만 건, 2026.07–09")


section("02", "CHAPTER 02  ·  진단", "어디서 떠나고\n왜 실망하는가",
        "3개월 차 리텐션 절벽, 중요도와 만족도의 어긋남, 상담 연결의 누수, 그리고 추천하지 않는 이유를 본다.",
        [("11", "리텐션 곡선 — 100일 절벽"), ("12", "중요도 × 만족도 매트릭스"), ("13", "소아과 상담 퍼널"),
         ("14", "NPS와 비추천 이유"), ("15", "인터뷰의 한 문장")], MIN, (LIL, PEA),
        "[03 간지 · 파스텔 색면] 2장 간지 — 배경은 민트, 버블은 라일락·피치. 구성은 1장 간지와 같고 장 번호·제목·목록만 바꾼다. "
        "장 색 순서(라일락→민트→피치)는 덱 전체 트래커 색과 같아야 한다.")


# ═════════════════════════ 11 히어로 리텐션 라인 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 히어로 라인 차트 원형 — 슬라이드 폭 전체. 계열 2개(자사 진한 라일락 3pt 곡선 + 속 빈 원 마커, 비교군 회보라 점선)만 쓴다. "
            "replace_data 후 절벽 밴드·펄스 링·−17%p 콜아웃·끝 라벨을 bar_geom 좌표(범주 중앙)로 옮긴다. 강조는 절벽 한 곳만 피치 진.")
tracker(s, 1)
kicker(s, "02 진단  —  RETENTION CURVE", MIND)
title(s, "첫 두 달은 업계보다 오래 붙잡지만, 3개월 차에 41%로 떨어져 업계 평균(49%)보다 8%p 낮아진다")
CXc, CYc, CWc, CHc, PL = ML, 2.0, MR - ML, 4.45, (0.06, 0.05, 0.78, 0.83)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CXc, CYc, CWc, CHc, PL, 7, 100, 100)
rbox(s, cc(2) - 0.18, PY - 0.02, cc(3) - cc(2) + 0.36, PH + 0.04, PEAT, r=0.2)
text(s, cc(2) - 0.18, PY + 0.06, cc(3) - cc(2) + 0.36, 0.26, P("100일 절벽", st(QS7, 10.5, PEAD), a="c"), anchor="m")
ours, ind = [100, 72, 58, 41, 37, 35, 34], [100, 68, 55, 49, 45, 43, 42]
cd = CategoryChartData()
cd.categories = ["가입", "1개월", "2개월", "3개월", "4개월", "5개월", "6개월"]
cd.add_series("하루곁", ours, number_format='0')
cd.add_series("업계 평균", ind, number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CXc), E(CYc), E(CWc), E(CHc), cd).chart
chart_base(ch, 9, MUT, face=QS6, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 9, face=QS6)
va.maximum_scale, va.minimum_scale, va.major_unit = 100, 0, 25
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(HAIR)
va.major_gridlines.format.line.width = Pt(0.75)
va.tick_labels.number_format = '0"%"'
va.tick_labels.number_format_is_linked = False
axis_style(ch.category_axis, MUT, 10, line=AXIS, face=QS6)
set_cross_between(ch, "between")
s1, s2 = ch.plots[0].series
for sr, col, wd in ((s1, LILD, 3.0), (s2, MUT, 1.5)):
    sr.smooth = True
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wd)
s2.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
s2.marker.style = XL_MARKER_STYLE.NONE
s1.marker.style = XL_MARKER_STYLE.CIRCLE
s1.marker.size = 9
s1.marker.format.fill.solid()
s1.marker.format.fill.fore_color.rgb = rgb(WH)
s1.marker.format.line.color.rgb = rgb(LILD)
s1.marker.format.line.width = Pt(2)
chart_fonts(ch, ea="Pretendard Medium")
mx, my = cc(3), vy(41)
rings(s, mx, my, [0.5, 0.85], PEAD, 1.25, [0.65, 0.3])
line(s, mx, my + 0.43, mx, 5.02, PEAD, 0.75, dash="dot")
text(s, mx + 0.12, 4.86, 2.6, 0.5, P("−17%p", st(QS7, 30, PEAD, spc=-0.5)), anchor="m", wrap=False)
text(s, mx + 0.12, 5.38, 3.2, 0.26, P("2개월 → 3개월, 생후 100일 전후", st(NU6, 10, INK)), anchor="m")
text(s, mx + 0.12, 5.68, 3.6, 0.26, P("같은 시점 업계 평균 49% 대비 −8%p", st(NU4, 9.5, MUT)), anchor="m")
text(s, cc(1) + 0.16, vy(72) - 0.44, 1.4, 0.26, P("업계보다 +4%p", st(QS7, 10, MIND)), anchor="m")
ex = cc(6) + 0.3
text(s, ex, vy(42) - 0.46, 2.2, 0.4, P([("42%", st(QS7, 20, MUT)), ("  업계 평균", st(NU6, 10, MUT))]), anchor="m")
text(s, ex, vy(34) - 0.06, 2.2, 0.4, P([("34%", st(QS7, 20, LILD)), ("  하루곁", st(NU6, 10, INK))]), anchor="m")
note(s, "주: 월간 활성 리텐션 = 가입 후 N개월 차에 1회 이상 기록한 가구 비율. 하루곁은 2026.01–06 가입 코호트 8.6만 가구, 업계 평균은 육아 앱 6종 패널(가상).   출처: 하루곁 데이터팀")


# ═════════════════════════ 12 중요도 × 만족도 매트릭스 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 2×2 버블 매트릭스 원형 — 4개 라운드 존(파스텔 틴트), 버블 지름 = 0.35 + 0.85×√(사용률/최대). "
            "x = 1.35 + (만족도−2.9)/1.8×6.9, y = 5.95 − (중요도−10)/80×3.9. 개선 최우선 구역의 1위 기능 하나만 피치 진으로 칠한다.")
tracker(s, 1)
kicker(s, "02 진단  —  IMPORTANCE × SATISFACTION", MIND)
title(s, "가장 중요한 수유 기록의 만족도가 3.4점으로 낮다 — 개선 1순위는 기록 경험이다")
X0, X1, Y0m, Y1m, XS, YS, g = 1.35, 8.25, 2.05, 5.95, 4.8, 4.0, 0.06
rbox(s, X0, Y0m, XS - X0 - g, YS - Y0m - g, PEAT)
rbox(s, XS + g, Y0m, X1 - XS - g, YS - Y0m - g, MINTT)
rbox(s, X0, YS + g, XS - X0 - g, Y1m - YS - g, LILT)
rbox(s, XS + g, YS + g, X1 - XS - g, Y1m - YS - g, SAND)
text(s, X0 + 0.16, Y0m + 0.1, 2.0, 0.26, P("개선 최우선", st(QS7, 10, PEAD)), anchor="m")
text(s, XS + 0.22, Y0m + 0.1, 2.0, 0.26, P("강점 유지", st(QS7, 10, MIND)), anchor="m")
text(s, X0 + 0.16, Y1m - 0.36, 2.0, 0.26, P("관찰", st(QS7, 10, LILD)), anchor="m")
text(s, X1 - 2.16, Y1m - 0.36, 2.0, 0.26, P("과잉 투자 점검", st(QS7, 10, MUT), a="r"), anchor="m")
for xv, al in ((2.9, "l"), (3.8, "c"), (4.7, "r")):
    xx = X0 + (xv - 2.9) / 1.8 * (X1 - X0)
    text(s, xx - (0 if al == "l" else (0.3 if al == "c" else 0.6)), Y1m + 0.06, 0.6, 0.22, P(f"{xv:.1f}", st(QS6, 8.5, MUT), a=al), anchor="m")
text(s, 5.3, Y1m + 0.06, 2.3, 0.22, P("만족도 (5점 척도) →", st(QS6, 8.5, MUT), a="r"), anchor="m")
text(s, -0.82, 3.85, 3.6, 0.3, P("중요도 (상위 3개 선택 비율, 10–90%) →", st(QS6, 8.5, MUT), a="c"), anchor="m", rot=270)
feats = [("수유 기록", 3.4, 78, 92, PEAD, "L"), ("수면 기록", 3.7, 61, 74, PEA, "R"), ("성장 곡선", 4.4, 54, 38, MIN, "B"),
         ("예방접종 알림", 4.5, 66, 45, MIN, "T"), ("소아과 상담", 3.1, 48, 9, LIL, "R"), ("이유식 가이드", 3.6, 39, 21, LIL, "R"),
         ("커뮤니티", 3.3, 18, 12, LIL, "R")]
for nm, sat, imp, use, col, side in feats:
    bx = X0 + (sat - 2.9) / 1.8 * (X1 - X0)
    by = Y1m - (imp - 10) / 80 * (Y1m - Y0m)
    d = 0.35 + 0.85 * (use / 92) ** 0.5
    b_ = circ(s, bx, by, d, col, WH, 1.5, alpha=0.9)
    if nm == "수유 기록":
        shadow(b_, PEAD, 0.3, 16, 5)
    paras = [P(nm, st(QS7, 10.5, INK), a="r" if side == "L" else ("c" if side in "TB" else "l")),
             P(f"{sat:.1f}점 · {imp}%", st(QS6, 9, MUT), a="r" if side == "L" else ("c" if side in "TB" else "l"))]
    if side == "L":
        text(s, bx - d / 2 - 1.38, by - 0.23, 1.3, 0.46, paras)
    elif side == "R":
        text(s, bx + d / 2 + 0.08, by - 0.23, 1.3, 0.46, paras)
    elif side == "T":
        text(s, bx - 0.7, by - d / 2 - 0.5, 1.4, 0.46, paras)
    else:
        text(s, bx - 0.7, by + d / 2 + 0.03, 1.4, 0.46, paras)
text(s, 8.8, 1.98, 3.68, 1.1, P([("3.4", st(QS7, 66, PEAD, spc=-2)), (" /5", st(QS7, 22, MUT))]), wrap=False)
text(s, 8.8, 3.1, 3.68, 0.6, P("수유 기록 만족도 — 중요도 1위(78%) 기능 가운데 가장 낮다", st(NU6, 11, INK), ls=1.35))
for i, (hd, ds) in enumerate((("수면 기록 3.7점", "중요도 61%로 개선 최우선 구역의 두 번째 기능"),
                               ("예방접종 알림 4.5점", "만족도 1위 — 현재 구조를 유지한다"))):
    y = 3.88 + i * 0.85
    line(s, 8.8, y, MR, y, HAIR, 0.75)
    text(s, 8.8, y + 0.1, 3.68, 0.3, P(hd, st(QS7, 12, INK)), anchor="m")
    text(s, 8.8, y + 0.42, 3.68, 0.36, P(ds, st(NU4, 10, MUT)))
line(s, 8.8, 5.58, MR, 5.58, HAIR, 0.75)
circ(s, 9.0, 5.98, 0.36, None, AXIS, 1.0)
circ(s, 9.62, 5.98, 0.7, None, AXIS, 1.0)
text(s, 10.08, 5.75, 2.4, 0.46, P("원 크기 = 주간 사용 가구 비율\n9%(상담) ~ 92%(수유)", st(NU4, 9, MUT), ls=1.3), anchor="m")
note(s, "주: n=1,240. 중요도 = '가장 중요한 기능 3개' 선택 비율, 만족도 = 기능별 5점 척도 평균. 구역 경계는 만족도 3.8점·중요도 50%.   출처: 하루곁 사용자 설문 2026.09")


# ═════════════════════════ 13 상담 퍼널 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 퍼널 원형 — 폭이 값에 비례하는 라운드 적층 단(라일락 명도 단계, 마지막 단만 진한 라일락). "
            "가장 큰 누수 1곳만 코럴로 표시하고, 왼쪽 흰 카드에 그 누수의 절대 규모와 원인을 쓴다. 단 폭 = 4.9in × 진입 대비 비율.")
tracker(s, 1)
kicker(s, "02 진단  —  CARE FUNNEL", MIND)
title(s, "소아과 상담은 증상 입력 화면에서 38%가 떠나, 진입 가구의 28%만 상담을 마친다")
card = rbox(s, ML, 2.05, 3.85, 4.3, WH, r=0.25)
shadow(card, PEA, 0.3, 22, 6)
text(s, 1.15, 2.3, 3.3, 0.24, P("LARGEST LEAK", st(QS6, 8.5, MUT, spc=1.6)), anchor="m")
text(s, 1.15, 2.6, 3.4, 1.0, P([("7,000", st(QS7, 58, CORAL, spc=-2)), (" 가구", st(QS7, 18, INK))]), wrap=False)
text(s, 1.15, 3.62, 3.3, 0.75, P("증상 입력 화면에서 상담을 포기했다 — 진입 18,400가구의 38%", st(NU4, 11, INK), ls=1.35))
line(s, 1.15, 4.5, 4.4, 4.5, HAIR, 0.75)
text(s, 1.15, 4.6, 3.3, 0.34, P("입력 항목 11개 · 평균 4분 20초", st(QS7, 12.5, INK)), anchor="m")
text(s, 1.15, 5.0, 3.3, 1.1, P("인터뷰 24명 중 15명이 '아이가 우는데 질문이 너무 많다'고 답했다.", st(NU4, 10, MUT), ls=1.4))
XC, MAXW = 7.85, 4.9
fun = [("상담 탭 진입", 18400, 100, None, LIL1), ("증상 입력 완료", 11400, 62, 62, LIL2),
       ("의사 매칭", 7540, 41, 66, LIL), ("상담 완료", 5150, 28, 68, LILD)]
for i, (nm, n_, pct, conv, col) in enumerate(fun):
    y = 2.15 + i * 1.0
    w_ = MAXW * pct / 100
    t_ = rbox(s, XC - w_ / 2, y, w_, 0.8, col, r=0.26, paras=P(nm, st(QS7, 11.5, WH if i == 3 else INK), a="c"), inset=0.05)
    if i == 3:
        shadow(t_, LILD, 0.3, 16, 5)
    lines_ = [P([(f"{n_:,}", st(QS7, 20, INK)), (f"  {pct}%", st(QS6, 10.5, MUT))])]
    if conv:
        lines_.append(P(f"단계 전환 {conv}%", st(NU4, 8.5, MUT)))
    text(s, 10.55, y, 1.93, 0.8, lines_, anchor="m")
    if i > 0:
        gy = y - 0.1
        lab, col2 = [("−38%p", CORAL), ("−21%p", MUT), ("−13%p", MUT)][i - 1]
        text(s, XC - w_ / 2 - 1.25, gy - 0.14, 1.05, 0.28, P(lab, st(QS7, 12 if i == 1 else 10.5, col2), a="r"), anchor="m")
note(s, "주: 2026.07–09 상담 탭에 진입한 가구 기준. 단계 옆 비율은 진입 대비, '단계 전환'은 직전 단계 대비.   출처: 하루곁 케어연결 로그")


# ═════════════════════════ 14 NPS 도넛 + 비추천 이유 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 도넛 + 가로 막대 원형. 도넛은 3조각 이하(추천 민트·중립 샌드·비추천 피치 진), 가운데 NPS 숫자. "
            "가로 막대는 내림차순, 1위 항목만 피치 진. replace_data 후 가운데 숫자와 아래 한 줄 결론의 수치를 함께 고친다.")
tracker(s, 1)
kicker(s, "02 진단  —  NET PROMOTER SCORE", MIND)
title(s, "NPS는 +24지만, 비추천자 273명의 61%가 '새벽 기록이 번거롭다'를 이유로 꼽았다")
cd = CategoryChartData()
cd.categories = ["추천", "중립", "비추천"]
cd.add_series("NPS 구성", [46, 32, 22], number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(ML), E(2.0), E(4.0), E(4.0), cd).chart
chart_base(ch, 9, MUT, face=QS6, plot_layout=(0.05, 0.05, 0.9, 0.9))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.Element(qn("c:holeSize"))
    fsa = dn.find(qn("c:firstSliceAng"))
    (fsa.addnext(hs) if fsa is not None else dn.append(hs))
hs.set("val", "72")
ser = ch.plots[0].series[0]
for i, col in enumerate((MIN, BASE, PEAD)):
    fill_of(ser.points[i].format, col, line=WH, lw=2)
chart_fonts(ch)
text(s, ML, 3.42, 4.0, 0.8, P("+24", st(QS7, 50, INK, spc=-1.5), a="c"), anchor="m", wrap=False)
text(s, ML, 4.22, 4.0, 0.26, P("NPS  ·  n=1,240", st(QS6, 9, MUT, spc=1.2), a="c"), anchor="m")
for i, (nm, pc, nn, col) in enumerate((("추천", 46, 570, MIN), ("중립", 32, 397, BASE), ("비추천", 22, 273, PEAD))):
    x = 0.95 + i * 1.36
    circ(s, x + 0.07, 6.17, 0.13, col)
    text(s, x + 0.2, 6.04, 1.18, 0.26, P([(f"{nm} {pc}%", st(QS7, 10, INK)), (f"  {nn}명", st(NU4, 8.5, MUT))]), anchor="m")
text(s, 5.5, 2.0, 6.98, 0.3, P([("비추천 이유", st(QS7, 12, INK)), ("   복수 응답 · 비추천자 n=273 · %", st(NU4, 10, MUT))]), anchor="m")
cd = CategoryChartData()
cd.categories = ["새벽 기록이 번거롭다", "알림이 너무 많다", "상담 대기가 길다", "광고가 거슬린다", "원하는 기능을 찾기 어렵다"]
cd.add_series("비추천 이유", [61, 38, 29, 22, 17], number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(5.5), E(2.4), E(6.98), E(3.55), cd).chart
chart_base(ch, 10, INK, face=QS6, plot_layout=(0.37, 0.02, 0.55, 0.96))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 70, 0
axis_style(ch.category_axis, INK, 10.5, face=QS6)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 70
ser = pl.series[0]
fill_of(ser.format, PEA)
fill_of(ser.points[0].format, PEAD)
dlab(ser, 11, INK, QS7, '0"%"')
chart_fonts(ch, ea="Pretendard Medium")
text(s, 5.5, 6.02, 6.98, 0.4, P([("167명", st(QS7, 13, PEAD)),
                                 ("  비추천자 273명 가운데 새벽 기록을 이유로 든 사람 — 원탭 기록(p.17)의 직접 근거", st(NU4, 10.5, INK))]), anchor="m")
note(s, "주: NPS = 추천(9–10점) 46% − 비추천(0–6점) 22%. 비추천 이유는 복수 응답.   출처: 하루곁 사용자 설문 2026.09, n=1,240")


# ═════════════════════════ 15 인용 (쇼피스) ═════════════════════════
s = D.slide(L_CANVAS, notes="[04 캔버스 · 오프화이트] 풀쿼트 원형 — 320pt 라일락 따옴표, 34pt 인용 2줄, 핵심 구절만 진한 라일락. "
            "인용은 실제 인터뷰 원문(가상 참여자 코드 P07 형식)으로 바꾸고 두 줄을 넘기지 않는다. 아래 한 줄은 이 인용이 어떤 과제로 이어졌는지 쓴다.")
deco = [circ(s, 11.4, 5.6, 3.0, LIL, alpha=0.85), circ(s, 9.95, 6.35, 2.0, MIN, alpha=0.8), circ(s, 12.35, 4.35, 1.6, PEA, alpha=0.85)]
deco += rings(s, 12.35, 4.35, [2.1, 2.7], PEAD, 1.0, [0.5, 0.25])
kicker(s, "02 진단  —  VOICE OF PARENTS", MIND, y=0.6)
text(s, 0.75, 0.45, 3.6, 3.4, P("“", st("georgiab", 300, LIL, ea="georgiab")), wrap=False)
text(s, 1.55, 2.35, 10.6, 1.4, [P("새벽 세 시에 아이를 한 팔로 안고 있으면,", st(QS7, 34, INK, spc=-1.0), ls=1.25),
                               P([("버튼 다섯 개", st(QS7, 34, LILD, spc=-1.0)), ("는 너무 멀어요.", st(QS7, 34, INK, spc=-1.0))], ls=1.25)])
line(s, 1.55, 4.05, 2.35, 4.05, LILD, 1.5)
text(s, 1.55, 4.2, 9.0, 0.32, P([("P07", st(QS7, 12, LILD)), ("   34세 · 첫째 4개월 · 서윤형 · 심층 인터뷰 2026.09.17", st(NU4, 11, MUT))]), anchor="m")
text(s, 1.55, 4.62, 9.0, 0.32, P("이 한 문장이 2027년 1순위 과제가 됐다 — 수유 기록 탭 5회 → 1회 (p.17)", st(NU6, 11, INK)), anchor="m")


section("03", "CHAPTER 03  ·  처방", "2027년,\n무엇을 고치는가",
        "탭 5회를 1회로, 100일 절벽을 완만하게, 상담까지의 질문을 짧게. 여섯 과제가 M3 리텐션을 41%에서 54%로 올린다.",
        [("17", "원탭 기록 — 탭 5회에서 1회로"), ("18", "리텐션 브리지 41% → 54%"), ("19", "2027 로드맵"),
         ("20", "개선 과제 카드표")], PEA, (LIL, MIN),
        "[03 간지 · 파스텔 색면] 3장 간지 — 배경은 피치, 버블은 라일락·민트. 본문 두 문장에 이 장의 결론 수치(41% → 54%)를 넣는다. "
        "목록 항목이 4개 이하면 그대로 두고 아래 여백을 남긴다.")


# ═════════════════════════ 17 원탭 기록 (프로세스 전·후) ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 프로세스 전·후 원형 — 위 줄은 지금 단계(흰 알약 + 연결선), 아래 줄은 개선안(진한 라일락 큰 알약 1개 + 사라진 단계의 점선 유령 알약). "
            "단계별 소요 시간 합계가 오른쪽 '지금' 숫자와 같아야 한다(1.6+1.4+1.5+1.7+1.2 = 7.4초).")
tracker(s, 2)
kicker(s, "03 처방  —  ONE-TAP LOGGING", PEAD)
title(s, "수유 기록을 탭 5회에서 1회로 줄여, 새벽 기록 시간을 7.4초에서 2.5초로 단축한다")
text(s, ML, 2.0, 6.0, 0.28, P([("NOW", st(QS7, 9, MUT, spc=1.6)), ("    탭 5회 · 평균 7.4초", st(NU6, 10, INK))]), anchor="m")
steps = [("앱 열기", "1.6초"), ("홈 → 기록", "1.4초"), ("수유 선택", "1.5초"), ("왼쪽·오른쪽", "1.7초"), ("저장", "1.2초")]
NW, NG = 1.42, 0.28
nx = [ML + i * (NW + NG) for i in range(5)]
for i, (nm, tm) in enumerate(steps):
    text(s, nx[i], 2.32, NW, 0.22, P(tm, st(QS6, 9, MUT), a="c"), anchor="m")
    n_ = pill(s, nx[i], 2.58, NW, 0.66, WH, paras=P(nm, st(QS7, 11.5, INK), a="c"), inset=0.05)
    shadow(n_, LIL, 0.22, 14, 4)
    if i < 4:
        rcap(line(s, nx[i] + NW + 0.04, 2.91, nx[i + 1] - 0.04, 2.91, AXIS, 2.0))
text(s, ML, 3.55, 6.0, 0.28, P([("2027 Q1", st(QS7, 9, LILD, spc=1.6)), ("    탭 1회 · 목표 2.5초", st(NU6, 10, INK))]), anchor="m")
FW = nx[1] + NW - ML
text(s, ML, 3.87, FW, 0.22, P("2.5초", st(QS7, 9.5, LILD), a="c"), anchor="m")
fp = pill(s, ML, 4.13, FW, 0.9, LILD, paras=[P("잠금화면 위젯 길게 누르기", st(QS7, 13, WH), a="c"),
                                         P("타이머 자동 시작 · 끝나면 한 번 더", st(NU6, 9.5, LILT), a="c", sb=2)], inset=0.1)
shadow(fp, LILD, 0.32, 20, 6)
for i in (2, 3, 4):
    pill(s, nx[i], 4.25, NW, 0.66, None, line=AXIS, lw=1.0, dash="dash",
         paras=P(steps[i][0], st(QS6, 10.5, MUT, strike=True), a="c"), inset=0.05)
text(s, nx[2], 5.0, 4.8, 0.26, P("세부 항목(분량·좌우)은 아침 요약에서 채운다", st(NU4, 9.5, MUT)), anchor="m")
line(s, ML, 5.45, nx[4] + NW, 5.45, HAIR, 0.75)
text(s, ML, 5.55, 1.3, 0.3, P("설계 원칙", st(QS7, 10, INK)), anchor="m")
text(s, 2.25, 5.53, 6.9, 0.95, [P([(a + "   ", st(QS7, 10.5, LILD)), (b, st(NU4, 10.5, INK))], lsp=19) for a, b in
                                (("한 손", "엄지가 닿는 화면 아래 1/3 안에서 끝낸다"),
                                 ("어둠", "00–06시에는 화면 밝기 30% 이하, 흰 배경을 쓰지 않는다"),
                                 ("나중", "분량·좌우 같은 세부 항목은 아침 요약에서 채운다"))])
text(s, 9.65, 2.0, 2.83, 0.24, P("NIGHT LOG TIME", st(QS6, 8.5, MUT, spc=1.5)), anchor="m")
text(s, 9.65, 2.3, 2.83, 0.8, P([("7.4", st(QS3, 44, MUT, spc=-1, strike=True)), ("초", st(QS5, 16, MUT))]), wrap=False)
line(s, 10.05, 3.2, 10.05, 3.62, LILD, 1.25, tail="triangle")
text(s, 9.65, 3.6, 2.83, 1.5, P([("2.5", st(QS7, 100, LILD, spc=-3)), ("초", st(QS7, 28, LILD))]), wrap=False)
text(s, 9.65, 5.12, 2.83, 0.55, P("새벽 기록 1건 평균 소요 시간 목표 (2027 Q2 측정)", st(NU4, 10, INK), ls=1.35))
text(s, 9.65, 5.72, 2.83, 0.36, P([("−66%", st(QS7, 18, MIND)), ("  7.4초 대비", st(NU4, 9.5, MUT))]), anchor="m")
note(s, "주: 지금 값은 다이어리 스터디 18가구 화면 녹화 평균. 목표는 프로토타입 사용성 테스트(n=12) 중앙값 2.4초에 여유를 둔 값.   출처: 곁랩스 UX리서치팀")


# ═════════════════════════ 18 리텐션 브리지 (워터폴) ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 워터폴 원형 — 네이티브 누적 막대(투명 기준 계열 + 값 계열). 시작·목표 막대는 라일락/진한 라일락, 증가는 민트, 감소는 피치. "
            "값을 바꾸면 기준 계열 = 직전 누적값으로 다시 계산하고, 값 라벨·점선 커넥터·업계 평균선을 bar_geom 좌표로 옮긴다.")
tracker(s, 2)
kicker(s, "03 처방  —  RETENTION BRIDGE", PEAD)
title(s, "네 가지 개선이 3개월 차 리텐션을 41%에서 54%로 13%p 끌어올려 업계 평균(49%)을 넘는다")
CXc, CYc, CWc, CHc, PL = ML, 2.0, 8.4, 4.4, (0.02, 0.1, 0.96, 0.78)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CXc, CYc, CWc, CHc, PL, 6, 55, 60)
rbox(s, 9.4, 1.98, 4.6, 4.42, LILT, r=0.3)
cats = ["현재 M3", "원탭 기록", "야간 모드", "100일 가이드", "알림 재설계", "2027 목표"]
base, val = [0, 41, 48, 52, 54, 0], [41, 7, 4, 3, 1, 54]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준", base, number_format='0')
cd.add_series("값", val, number_format='0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CXc), E(CYc), E(CWc), E(CHc), cd).chart
chart_base(ch, 9, MUT, face=QS6, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 60, 0
axis_style(ch.category_axis, INK, 10, line=AXIS, face=QS6)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 55, 100
sb_, sv = pl.series
fill_of(sb_.format, None)
for i, col in enumerate((LIL, MIN, MIN, MIN, PEA, LILD)):
    fill_of(sv.points[i].format, col)
chart_fonts(ch, ea="Pretendard Medium")
lv = [41, 48, 52, 55, 54]
for i in range(5):
    line(s, cc(i) + bw / 2, vy(lv[i]), cc(i + 1) - bw / 2, vy(lv[i]), AXIS, 0.75, dash="dash")
line(s, PX, vy(49), PX + PW, vy(49), MUT, 1.0, dash="sysdash")
text(s, PX + 0.02, vy(49) - 0.3, 1.8, 0.24, P("업계 평균 49%", st(QS6, 9, MUT)), anchor="m")
labs = [("41%", 41, INK, 13), ("+7", 48, MIND, 13), ("+4", 52, MIND, 13), ("+3", 55, MIND, 13), ("−1", 55, CORAL, 13), ("54%", 54, LILD, 17)]
for i, (t_, top, col, sz) in enumerate(labs):
    text(s, cc(i) - 0.6, vy(top) - 0.4, 1.2, 0.34, P(t_, st(QS7, sz, col), a="c"), anchor="b")
text(s, 9.7, 2.12, 2.78, 1.05, P([("+13", st(QS7, 64, LILD, spc=-2)), ("%p", st(QS7, 22, LILD))]), wrap=False)
text(s, 9.7, 3.18, 2.78, 0.6, P("M3 리텐션 41% → 54%, 업계 평균 49%를 5%p 웃돈다", st(NU6, 10.5, INK), ls=1.35))
for i, (dv, nm, ds, col) in enumerate((("+7%p", "원탭 기록", "새벽 기록 7.4초 → 2.5초", MIND), ("+4%p", "야간 모드", "새벽 세션 이탈 18% → 9%", MIND),
                                       ("+3%p", "100일 가이드", "3개월 차 '다음 단계' 안내", MIND), ("−1%p", "알림 재설계", "하루 9회 → 4회, 단기 재방문 감소", CORAL))):
    y = 3.86 + i * 0.6
    line(s, 9.7, y, MR, y, LIL2, 0.75)
    text(s, 9.7, y + 0.04, 2.78, 0.54, [P([(dv + "  ", st(QS7, 11, col)), (nm, st(QS7, 11, INK))]),
                                        P(ds, st(NU4, 9.5, MUT), sb=1)], anchor="m")
note(s, "주: 기여분은 2026.10 A/B 테스트(군별 4,000가구, 4주) 효과를 3개월 차로 환산한 추정치(E).   출처: 하루곁 그로스팀, 곁랩스 UX리서치팀")


# ═════════════════════════ 19 로드맵 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 스윔레인 로드맵 원형 — 레인 3개(레인 색 = 파스텔 3색), 분기 4칸(2.43in), 현재 분기만 라일락 틴트 밴드. "
            "과제 알약은 x = 2.75 + 시작분기×2.43 + 0.08. 확정 과제는 채움, 검토 중 과제는 점선 외곽선, 1순위 과제 하나만 진한 라일락.")
tracker(s, 2)
kicker(s, "03 처방  —  ROADMAP 2027", PEAD)
title(s, "2027년 네 분기에 걸쳐 기록 → 100일 → 상담 순서로 고친다")
QX0 = 2.75
QW = (MR - QX0) / 4
rbox(s, QX0 + 0.04, 1.95, QW - 0.08, 4.0, LILT, r=0.22)
for i, mo in enumerate(("1–3월", "4–6월", "7–9월", "10–12월")):
    text(s, QX0 + i * QW + 0.16, 2.0, QW - 0.3, 0.42, P([(f"Q{i + 1}", st(QS7, 16, INK)), (f"   {mo}", st(NU4, 9.5, MUT))]), anchor="m")
    if i:
        line(s, QX0 + i * QW, 2.55, QX0 + i * QW, 5.15, AXIS, 0.75, dash="dot")
line(s, ML, 2.5, MR, 2.5, HAIR, 0.75)
lanes = [("기록 경험", "기록경험팀 · 그로스팀", LIL, 2.6), ("100일 전환", "성장콘텐츠팀", MIN, 3.62), ("상담 연결", "케어연결팀", PEA, 4.64)]
for nm, team, col, y in lanes:
    pill(s, ML, y + 0.1, 1.62, 0.32, col, paras=P(nm, st(QS7, 10, INK), a="c"), inset=0.04, inset_tb=0)
    text(s, ML, y + 0.48, 1.8, 0.24, P(team, st(NU4, 8.5, MUT)), anchor="m")
line(s, ML, 3.55, MR, 3.55, HAIR, 0.75)
line(s, ML, 4.57, MR, 4.57, HAIR, 0.75)
items = [("원탭 수유 위젯", 0, 1, 2.66, LILD, WH, False), ("알림 재설계 — 하루 9회 → 4회", 3, 4, 2.66, LIL, INK, False),
         ("야간 모드 베타 → 정식", 0.5, 2, 3.08, LIL, INK, False),
         ("100일 전환 가이드", 1, 2, 3.68, MIN, INK, False), ("이유식 플래너", 2, 3, 4.1, MIN, INK, False),
         ("증상 입력 11개 → 4개", 2, 3, 4.7, PEA, INK, False), ("야간 상담 시간 확대 (검토)", 3, 4, 5.12, None, MUT, True)]
for nm, q0, q1, y, col, tc, ghost in items:
    x = QX0 + q0 * QW + 0.08
    w_ = (q1 - q0) * QW - 0.16
    p_ = pill(s, x, y, w_, 0.36, col, line=PEAD if ghost else None, lw=1.0, dash="dash" if ghost else None,
              paras=P(nm, st(QS7, 10, tc), a="c"), inset=0.06, inset_tb=0)
    if col == LILD:
        shadow(p_, LILD, 0.3, 14, 4)
text(s, ML, 5.66, 1.7, 0.26, P("마일스톤", st(QS7, 10, INK)), anchor="m")
rcap(line(s, QX0, 5.79, MR, 5.79, BASE, 3.0))
ms = [(QX0 + 0.12, "2027.01", "착수", LILD, True, "c"), (QX0 + QW, "Q1 말", "원탭 위젯 출시", LIL, False, "c"),
      (QX0 + 2 * QW, "Q2 말", "중간 측정 M3 48%", MIN, False, "c"), (MR - 0.14, "Q4 말", "M3 54% 확인", MIND, False, "r")]
for x, a, b, col, cur, al in ms:
    if cur:
        rings(s, x, 5.79, [0.42, 0.66], LILD, 1.0, [0.6, 0.3])
    circ(s, x, 5.79, 0.24, col, WH, 1.5)
    bx = x - 0.9 if al == "c" else MR - 1.8
    text(s, bx, 6.0, 1.8, 0.48, [P(a, st(QS7, 9.5, INK), a=al), P(b, st(NU4, 9, MUT), a=al)])
note(s, "주: Q2 말 중간 측정 목표 48% = 현재 41% + 원탭 기록 기여 7%p. 점선 과제는 예산 미확정.   출처: 곁랩스 제품전략실, 2027 계획안 v1.2", y=6.6)


# ═════════════════════════ 20 과제 카드표 ═════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · 결론 제목] 과제 카드표 원형 — 흰 라운드 카드 위 네이티브 표, 과제마다 근거·지표·현재→목표·기여·분기·담당을 한 줄로 잠근다. "
            "1순위 행만 옅은 라일락, M3 기여 합계(+13%p)가 워터폴·로드맵 숫자와 같아야 한다.")
tracker(s, 2)
kicker(s, "03 처방  —  ACTION TABLE", PEAD)
title(s, "여섯 과제의 목표를 모두 숫자로 잠근다 — 3개월 차 리텐션 기여 합계 +13%p")
card = rbox(s, ML, 1.98, MR - ML, 4.5, WH, r=0.25)
shadow(card, PEA, 0.24, 22, 6)
cols = [0.45, 1.85, 2.6, 1.75, 1.6, 0.95, 0.8, 1.13]
tb = Table(s, 1.1, 2.1, cols, [0.44] + [0.56] * 6 + [0.5])
for c, h_ in enumerate(["#", "과제", "근거", "핵심 지표", "현재 → 목표", "M3 기여", "분기", "담당"]):
    tb.cell(0, c, P(h_, st(QS6, 9, MUT, spc=0.4)), anchor="b", mb=0.08)
rows = [("원탭 수유 기록", "새벽 기록 7.4초 · 수유 만족 3.4점", "새벽 기록 소요 시간", ("7.4초", "2.5초"), "+7%p", "Q1", "기록경험팀"),
        ("야간 모드", "00–06시 기록 34.2% · '밝기' 불편 13가구", "새벽 세션 이탈률", ("18%", "9%"), "+4%p", "Q1–Q2", "기록경험팀"),
        ("100일 전환 가이드", "2→3개월 리텐션 −17%p", "100일 전후 주간 기록", ("3.1회", "4.5회"), "+3%p", "Q2", "성장콘텐츠팀"),
        ("증상 입력 축소", "증상 입력 단계 이탈 38%(7,000가구)", "상담 완료율", ("28%", "40%"), "—", "Q3", "케어연결팀"),
        ("이유식 플래너", "이유식 가이드 만족 3.6점", "5–6개월 차 주간 사용", ("21%", "35%"), "—", "Q3", "성장콘텐츠팀"),
        ("알림 재설계", "알림 하루 9회 · 비추천 이유 38%", "하루 알림 수", ("9회", "4회"), "−1%p", "Q4", "그로스팀")]
for r, (nm, why, kpi, (a, b), ctb, q, own) in enumerate(rows, start=1):
    tb.cell(r, 0, P(f"{r:02d}", st(QS7, 11, LILD if r == 1 else MUT)))
    tb.cell(r, 1, P(nm, st(QS7, 11.5, INK)))
    tb.cell(r, 2, P(why, st(NU4, 9.5, INK), ls=1.25), mr=0.14)
    tb.cell(r, 3, P(kpi, st(NU4, 10, INK), ls=1.25))
    tb.cell(r, 4, P([(a, st(QS6, 10.5, MUT)), ("  →  ", st(QS6, 10, MUT)), (b, st(QS7, 12, INK))]))
    tb.cell(r, 5, P(ctb, st(QS7, 13, MIND if ctb.startswith("+") else (CORAL if ctb.startswith("−") else MUT))))
    tb.cell(r, 6, P(q, st(QS7, 10.5, INK)))
    tb.cell(r, 7, P(own, st(NU4, 9.5, MUT)))
    if r == 1:
        for c in range(len(cols)):
            tb.fill(r, c, "F6F3FC")
    if r < 6:
        tb.hline(r, HAIR, 0.75)
tb.hline(0, AXIS, 1.0)
tb.hline(6, INK, 1.0)
tb.cell(7, 1, P("합계", st(QS7, 11.5, INK)))
tb.cell(7, 3, P("M3 리텐션", st(NU6, 10, INK)))
tb.cell(7, 4, P([("41%", st(QS6, 10.5, MUT)), ("  →  ", st(QS6, 10, MUT)), ("54%", st(QS7, 12, LILD))]))
tb.cell(7, 5, P("+13%p", st(QS7, 13, LILD)))
tb.finalize()
note(s, "주: M3 기여는 A/B 테스트 기반 추정치(E), 합계 +13%p = 41% → 54%. '—'는 리텐션이 아닌 별도 지표 과제.   출처: 곁랩스 제품전략실, 하루곁 그로스팀")


# ═════════════════════════ 21 마무리 (새벽) ═════════════════════════
s = D.slide(L_NIGHT, notes="[05 캔버스 · 새벽] 마무리 원형 — 잉크 배경, 오른쪽에 후광 + 한데 모인 버블 블룸 + 동심원. 왼쪽 50pt 두 줄 마무리 문장에 덱의 목표 수치 하나만 라일락으로. "
            "연락처는 가상 도메인(.example)으로 둔다. 표지와 같은 모티프를 반대 명도로 반복해 덱을 닫는다.")
deco = halo(s, 9.8, 3.8, 7.0, 8, 0.65, LIL, 0.05)
deco += rings(s, 9.85, 3.85, [5.3, 6.5], LIL, 0.75, [0.4, 0.2])
deco += [circ(s, 9.25, 3.35, 3.0, LIL, alpha=0.9), circ(s, 10.55, 3.7, 2.5, MIN, alpha=0.85), circ(s, 9.8, 4.65, 2.1, PEA, alpha=0.9)]
circ(s, 9.85, 3.95, 0.24, LILD)
rings(s, 9.85, 3.95, [0.55, 0.85], WH, 1.0, [0.7, 0.35])
kicker(s, "THANK YOU  ·  질의응답", LIL, y=0.6)
text(s, ML, 1.85, 6.8, 2.4, [P("다음 새벽은", st(QS7, 50, BG, spc=-1.5), ls=1.12),
                             P([("2.5", st(QS7, 50, LIL, spc=-1.5)), ("초면 충분하도록", st(QS7, 50, BG, spc=-1.5))], ls=1.12)])
text(s, ML, 4.35, 6.4, 0.34, P("하루곁 사용자 리서치 2026 H2  —  곁랩스 UX리서치팀", st(NU4, 12, NL)), anchor="m")
line(s, ML, 5.45, 5.6, 5.45, NR, 0.75)
text(s, ML, 5.58, 6.4, 0.75, [P([("문의   ", st(QS6, 9, LIL, spc=1.2)), ("ux-research@gyeotlabs.example", st(NU6, 10.5, BG))], lsp=20),
                              P([("원자료   ", st(QS6, 9, LIL, spc=1.2)), ("설문 원표·인터뷰 녹취록 — 리서치 저장소 GL-UXR-2026-11", st(NU4, 10, NL))], lsp=20)])

# ───────── 저장 ─────────
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "agenda", "research-design-venn", "section-divider", "persona-primary", "persona-table", "journey-map",
         "impact-number-night", "column-chart-insight", "section-divider-2", "hero-line-chart", "bubble-matrix", "funnel",
         "donut-bar-combo", "pull-quote", "section-divider-3", "process-before-after", "waterfall-bridge", "swimlane-roadmap",
         "action-table", "closing-night"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 7, 8, 11, 12, 17], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warn={len(WARN)}")
