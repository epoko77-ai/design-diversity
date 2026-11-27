# -*- coding: utf-8 -*-
"""스트래티지 네이비 v5 — 그룹 지주사 중장기 전략(이사회 보고) 네이티브 템플릿."""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트(원본 팩 hex 유지 + 네이비 명도 단계) ─────────────────────────
NAVY, BLUE, MUT, RUL, SURF, WHITE = "14213D", "2563EB", "5B6472", "C7D0DD", "F1F4F9", "FFFFFF"
SLATE, SKY, GRID = "A8B4C6", "7CA0F0", "E3E8F0"
N_TONE, N_HAIR, N_RULE = "1B2A4B", "26375C", "34476F"     # 네이비 명도 단계(같은 계열)

W, H = 13.333, 7.5
ML, CR, CW = 0.6, 12.733, 12.133
COL, GUT = 0.8828, 0.14


def cx(i):
    return ML + i * (COL + GUT)


def span(n):
    return n * COL + (n - 1) * GUT


# ── 폰트 ──────────────────────────────────────────────────────────────
SB = face("ptserif", 700, ea="notoserifkr")      # 헤드라인·숫자(한글 = Noto Serif KR Bold)
SR = face("ptserif", 400, ea="notoserifkr")      # 인용·부제 세리프
DL = face("sourceserif4", 300)                    # 디스플레이 숫자(라틴 전용)
SRC_ST = S("reg", 7.5, MUT)
LBL = lambda c=MUT, s=7.5: S("semi", s, c, spc=1.3)

THEME = {"name": "Strategy Navy", "major": "PT Serif", "minor": "Pretendard",
         "colors": {"dk1": NAVY, "lt1": WHITE, "dk2": MUT, "lt2": SURF, "accent1": BLUE, "accent2": NAVY,
                    "accent3": SLATE, "accent4": SKY, "accent5": RUL, "accent6": MUT, "hlink": BLUE, "folHlink": MUT}}
D = Deck(THEME)
D.prs.core_properties.title = "스트래티지 네이비 — 그룹 중장기 전략 이사회 보고 템플릿"
D.prs.core_properties.author = "design-diversity"
# 테마 헤드라인 한글 = Noto Serif KR
tp = D.prs.slide_master.part.part_related_by(RT.THEME)
_root = etree.fromstring(tp.blob)
_ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
_mf = _root.find(".//a:majorFont", _ns)
_mf.find("a:ea", _ns).set("typeface", "Noto Serif KR")
for _f in _mf.findall("a:font", _ns):
    if _f.get("script") == "Hang":
        _f.set("typeface", "Noto Serif KR")
tp._blob = etree.tostring(_root, xml_declaration=True, encoding="UTF-8", standalone=True)

L_COVER, L_DARK, L_DIV, L_BODY, L_FREE = "01 표지 · 네이비", "02 본문 · 네이비 쇼피스", "03 간지", "04 본문 · 액션 타이틀", "05 여백 · 임팩트"
D.keep_layouts({0: L_COVER, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_FREE})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


for _p in _ph(D.layouts[L_DARK], PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
    _p._element.getparent().remove(_p._element)
for n in (L_COVER, L_DARK, L_DIV):
    bg(D.layouts[n], NAVY)

style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 2.0, 6.9, 1.8, 42, SB, WHITE, spc=-1.0, ls=0.9, prompt="보고서 제목 — 결론 문장 2줄")
style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.0, 5.6, 0.75, 13, "reg", SLATE, ls=1.35, prompt="부제 — 문서 이름 · 범위")
style_placeholder(_ph(D.layouts[L_DARK], PP_PLACEHOLDER.TITLE)[0], ML, 0.9, CW, 0.9, 23, SB, WHITE,
                  spc=-0.3, ls=0.9, prompt="결론을 한 문장으로 쓴 액션 타이틀 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], ML, 1.2, 7.4, 0.8, 40, SB, WHITE,
                  spc=-0.8, ls=0.9, prompt="장 제목")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], ML, 2.15, 6.0, 0.7, 13, "reg", SLATE,
                  ls=1.35, prompt="이 장의 결론 1~2문장")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.9, CW, 0.9, 23, SB, NAVY,
                  spc=-0.3, ls=0.9, prompt="결론을 한 문장으로 쓴 액션 타이틀 (최대 2줄)")

sc = D.scratch()
RH = "CHEONGRAM GROUP  ·  2026–2030 STRATEGY  ·  REPORT TO THE BOARD"
for lname, dark in ((L_BODY, False), (L_DARK, True)):
    D.move_to_layout(text(sc, 6.2, 0.36, 6.533, 0.18, P(RH, LBL(SLATE if dark else MUT, 6.5), a="r"), wrap=False), lname)
    D.move_to_layout(line(sc, ML, 1.92, CR, 1.92, N_RULE if dark else NAVY, 0.75), lname)
    D.move_to_layout(line(sc, ML, 1.92, ML + 0.9, 1.92, BLUE, 3.0), lname)
    if not dark:
        D.move_to_layout(line(sc, ML, 6.96, CR, 6.96, RUL, 0.5), lname)
        D.move_to_layout(text(sc, 8.6, 7.05, 3.6, 0.18, P("대외비  ·  2026.12.10 정기 이사회", S("reg", 7, MUT), a="r"), wrap=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, 12.33, 7.01, 0.4, 0.22, S(face("ptserif", 400), 9, SLATE if dark else NAVY)), lname)
D.move_to_layout(D.field_box(sc.shapes, 12.33, 7.01, 0.4, 0.22, S(face("ptserif", 400), 9, NAVY)), L_FREE)


# ── 공통 헬퍼 ─────────────────────────────────────────────────────────
KT = 0.254   # 디스플레이 숫자: 상자 top → 글리프 top 오프셋(em), PowerPoint 실측


def kick(s, roman, label, dark=False, x=ML, y=0.62):
    text(s, x, y, 9.0, 0.22, P([(roman, S(SB, 10, SKY if dark else BLUE)),
                               ("    " + label, S("semi", 8, SLATE if dark else MUT, spc=1.4))]), wrap=False)


def title(s, t, w=CW, dark=False, size=23, lsp=30):
    paras = P(t, S(SB, size, WHITE if dark else NAVY, spc=-0.3), lsp=lsp)
    fill_tf(s.shapes.title.text_frame, paras)
    _check_fit(paras, w, 0.92, label="title")


def src(s, items, dark=False, w=None):
    c = SLATE if dark else MUT
    paras = [P([(k + ": ", S("semi", 7.5, c)), (v, S("reg", 7.5, c))], ls=1.1) for k, v in items]
    text(s, ML, 7.02, w or span(8), 0.42, paras)


def ring_pt(r, phi, c=(W, H)):
    a = math.radians(phi)
    return c[0] - r * math.cos(a), c[1] - r * math.sin(a)


def arc(s, r, color, lw, c=(W, H), a0=90, a1=180, dash=None):
    n = max(24, int(abs(a1 - a0) / 180 * math.pi * r / 0.035))
    pts = []
    for k in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * k / n)
        pts.append((c[0] + r * math.cos(a), c[1] - r * math.sin(a)))
    ins = [(-0.02 <= x <= W + 0.02 and -0.02 <= y <= H + 0.02) for x, y in pts]
    best, cur = (0, -1), None
    for i, ok in enumerate(ins):
        if ok and cur is None:
            cur = i
        if (not ok or i == len(ins) - 1) and cur is not None:
            end = i if ok else i - 1
            if end - cur > best[1] - best[0]:
                best = (cur, end)
            cur = None
    a, b = best
    if b - a < 1:
        return None
    run = pts[max(0, a - 1): min(len(pts), b + 2)]
    sh = poly(s, run, fill=None, line=color, lw=lw, closed=False)
    if dash:
        sh.line.dash_style = MSO_LINE_DASH_STYLE.SQUARE_DOT
    return sh


def horizon(s, rmin, rmax, step, hair, rings, c=(W, H)):
    """시그니처 모티프 — 우하단 모서리에서 퍼지는 '호라이즌 아크'(헤어라인 필드 + 강조 링)."""
    r = rmin
    while r <= rmax + 1e-6:
        arc(s, r, hair, 0.5, c)
        r += step
    for rr, col, lw, dash in rings:
        arc(s, rr, col, lw, c, dash=dash)


def dot(s, x, y, d, fill=None, ln=None, lw=1.0, dash=None):
    return box(s, x - d / 2, y - d / 2, d, d, fill=fill, line=ln, lw=lw, shape="oval", dash=dash)


def hl(s, x1, x2, y, c=RUL, w=0.5):
    return line(s, x1, y, x2, y, c, w)


# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 네이비] 네이비 풀블리드 위에 '호라이즌 아크'(우하단 모서리 동심 호)가 화면의 60%를 차지한다. "
            "제목·부제는 플레이스홀더에서 교체하고, 'H2' 파란 링은 덱이 강조하는 수평선 하나에만 둔다. 2030 톤 숫자는 목표연도로 바꾼다.")
text(s, 4.2, 5.4 - KT * 250 / 72, 8.75, 3.37, P("2030", S(DL, 250, N_TONE, spc=-4), a="r", ls=1.0), wrap=False)
horizon(s, 0.9, 8.5, 0.4, N_HAIR, [(2.9, SLATE, 1.0, None), (5.3, BLUE, 2.75, None), (7.7, SLATE, 1.0, "d")])
for r, lab, col in ((2.9, "H1  CORE", SLATE), (5.3, "H2  GROWTH", SKY), (7.7, "H3  OPTION", SLATE)):
    text(s, W - r + 0.08, 7.12, 1.4, 0.18, P(lab, LBL(col, 7)), wrap=False)
for r, phi, d, f, ln in ((5.3, 24, 0.2, BLUE, None), (5.3, 47, 0.13, BLUE, None), (2.9, 58, 0.11, WHITE, None),
                         (7.7, 33, 0.15, NAVY, SLATE)):
    x, y = ring_pt(r, phi)
    dot(s, x, y, d, f, ln)
text(s, ML, 0.55, 6.0, 0.25, P([("CHEONGRAM", S(SB, 12, WHITE, spc=3)), ("   HOLDINGS", LBL(SLATE, 7.5)),
                                 ("          대외비  ·  정기 이사회 보고 자료", S("reg", 7.5, SLATE))]), wrap=False)
text(s, ML, 1.6, 6.0, 0.22, P("2026–2030  GROUP STRATEGY", LBL(SKY, 8.5)), wrap=False)
p = P("포트폴리오를 다시 짜고\n자본을 다시 배분한다", S(SB, 42, WHITE, spc=-1.0), lsp=52)
fill_tf(s.shapes.title.text_frame, p)
_check_fit(p, 6.9, 1.8, label="cover title")
p = P("청람그룹 2026–2030 중장기 전략\n포트폴리오 재편  ·  자본 배분  ·  실행 거버넌스", S("reg", 13, SLATE), ls=1.35)
fill_tf(s.placeholders[1].text_frame, p)
hl(s, ML, 4.85, 5.92, N_RULE, 0.75)
for i, (k, v) in enumerate((("DATE", "2026. 12. 10"), ("PREPARED BY", "포트폴리오전략실"), ("DOC NO.", "CRH-BD-2026-11"))):
    text(s, ML + i * 1.45, 6.04, 1.4, 0.18, P(k, LBL(SLATE, 6.5)), wrap=False)
    text(s, ML + i * 1.45, 6.25, 1.4, 0.22, P(v, S("med", 9, WHITE)), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 02 보고 순서
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 보고 순서] 장마다 로마 숫자·장 제목·결론 한 줄·포함 쪽·보고 시간을 한 행에 둔다. "
            "행 수는 장 수와 같게 하고, 쪽 번호는 실제 슬라이드 번호와 맞춘다.")
kick(s, "—", "AGENDA  ·  보고 30분 · 질의 20분")
title(s, "보고는 세 장으로 이어진다 — 어디서 가치를 잃었는지, 무엇을 재편하는지, 어떻게 실행하는지")
chap = [("I", "진단", "가치를 잃은 곳", "매출은 1.9배가 됐지만 ROIC는 자본비용 아래로 내려왔다.",
         [("05", "그룹 ROIC 6.2%"), ("06", "규모와 수익성의 엇갈림"), ("07", "계열사별 경제적 이익")], [], "8"),
        ("II", "재편", "무엇을 바꾸는가", "계열사마다 역할을 정하고 5년 재원 12.6조 원을 다시 나눈다.",
         [("09", "포트폴리오 위치"), ("10", "계열사 역할과 자본"), ("11", "세 개의 수평선")],
         [("12", "2030 매출 구성"), ("13", "재원 조달과 배분"), ("14", "M&A 파이프라인")], "14"),
        ("III", "실행", "어떻게 굴리는가", "이사회가 자본 배분을 직접 관리하고 분기마다 점검한다.",
         [("16", "실행 로드맵"), ("17", "거버넌스 체계"), ("18", "이사회 KPI")],
         [("19", "회장 메시지"), ("20", "의결 요청 의안")], "8")]
for i, (rn, k, t, sub, pa, pb, mins) in enumerate(chap):
    y = 2.22 + i * 1.46
    if i:
        hl(s, ML, CR, y, RUL, 0.5)
    text(s, ML, y + 0.12 - 0.366 * 54 / 72 + 0.12, 1.3, 1.0, P(rn, S(DL, 54, NAVY), ls=1.0), wrap=False)
    text(s, cx(2) - 0.5, y + 0.2, 4.0, 0.2, P(f"CHAPTER {rn}  ·  {k}", LBL(BLUE)), wrap=False)
    text(s, cx(2) - 0.5, y + 0.42, 4.6, 0.42, P(t, S(SB, 19, NAVY, spc=-0.3)), wrap=False)
    text(s, cx(2) - 0.5, y + 0.88, 4.4, 0.45, P(sub, S("reg", 9.5, MUT), ls=1.3))
    for j, col in enumerate((pa, pb)):
        for m, (pg, nm) in enumerate(col):
            text(s, cx(6) + 0.3 + j * 2.2, y + 0.24 + m * 0.3, 2.1, 0.24,
                 P([(pg, S(face("ptserif", 700), 10, BLUE)), ("   " + nm, S("reg", 9.5, NAVY))]), wrap=False)
    text(s, cx(11) - 0.4, y + 0.14, 1.28, 0.55, P([(mins, S(SB, 26, NAVY)), ("분", S(SB, 11, NAVY))], a="r"), wrap=False)
    text(s, cx(11) - 0.4, y + 0.7, 1.28, 0.2, P("보고 시간", S("reg", 7.5, MUT), a="r"), wrap=False)
hl(s, ML, CR, 6.6, NAVY, 0.75)
text(s, ML, 6.68, 8.0, 0.2, P([("의결 요청 3건", S("semi", 8.5, NAVY)), ("  —  레저 매각 · 5개년 자본 배분 · 투자심의위원회 신설 (p.20)", S("reg", 8.5, MUT))]), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 03 요약
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 요약] 왼쪽은 2025→2030E 원장(4개 지표), 오른쪽은 장별 결론 3개다. "
            "원장 숫자는 본문 장의 수치와 반드시 같게 하고, 파란색은 덱의 핵심 목표 1개(여기선 ROIC)에만 쓴다.")
kick(s, "—", "EXECUTIVE SUMMARY")
title(s, "요약 — 청람그룹은 몸집을 키웠지만 자본 효율을 잃었다. 2030년까지 포트폴리오와 자본 배분을 바꿔 ROIC 9.0%를 회복한다")
text(s, ML, 2.24, 3.9, 0.18, P("2025  →  2030E", LBL(MUT)), wrap=False)
hl(s, ML, ML + span(4), 2.5, NAVY, 0.75)
ledger = [("매출 (조 원)", "23.0", "35.0", NAVY), ("ROIC (%)", "6.2", "9.0", BLUE),
          ("경제적 이익 (억 원)", "−2,180", "+3,840", NAVY), ("성장·육성 매출 비중 (%)", "24", "43", NAVY)]
for i, (k, a, b, c) in enumerate(ledger):
    y = 2.6 + i * 1.03
    text(s, ML, y + 0.06, 3.9, 0.18, P(k, S("semi", 8.5, MUT)), wrap=False)
    text(s, ML, y + 0.3, 3.95, 0.5, P([(a, S(SB, 24, SLATE, spc=-0.5)), ("   →   ", S("reg", 13, SLATE)),
                                       (b, S(SB, 24, c, spc=-0.5))]), wrap=False)
    if i < 3:
        hl(s, ML, ML + span(4), y + 0.95, RUL, 0.5)
pts = [("I", "규모의 성장은 끝났다.",
        "매출은 10년간 1.9배가 됐지만 ROIC는 9.1%에서 6.2%로 내려왔다. 8개 계열사 중 5개가 자본비용 7.4%를 밑돌아 그룹 경제적 이익은 연 −2,180억 원이다."),
       ("II", "자본을 성장 사업으로 옮긴다.",
        "5년 투자 10.0조 원의 70%를 에너지솔루션·디지털·바이오에 배분하고, 레저를 매각해 1.1조 원을 회수한다. 성장·육성 매출 비중은 24%에서 43%로 오른다."),
       ("III", "자본 배분은 이사회가 직접 관리한다.",
        "투자심의위원회를 신설해 500억 원 이상 투자를 심의하고 분기마다 계열사 ROIC를 점검한다. 오늘 의안 3건의 승인을 요청한다(p.20).")]
for i, (rn, lead, body) in enumerate(pts):
    y = 2.24 + i * 1.47
    text(s, cx(5), y + 0.02, 0.5, 0.3, P(rn, S(SB, 14, BLUE)), wrap=False)
    text(s, cx(5) + 0.55, y, 6.45, 0.34, P(lead, S(SB, 15, NAVY, spc=-0.2)), wrap=False)
    text(s, cx(5) + 0.55, y + 0.44, 6.45, 0.85, P(body, S("reg", 10.5, NAVY), lsp=16))
    if i < 2:
        hl(s, cx(5), CR, y + 1.36, RUL, 0.5)
src(s, [("주", "ROIC = 세후 영업이익 ÷ 투하자본. 경제적 이익 = (ROIC − WACC 7.4%) × 투하자본. 2030E는 본 계획 기준."),
        ("출처", "청람홀딩스 포트폴리오전략실, 2025년 연결 실적")])


# ════════════════════════════════════════════════════════════════════
# 간지 헬퍼
# ════════════════════════════════════════════════════════════════════
def divider(roman, k, ttl, body, pages, active_r, light=False, notes=""):
    s = D.slide(L_DIV, notes=notes)
    fg, sub, hair, ring_off = (NAVY, MUT, RUL, SLATE) if light else (WHITE, SLATE, N_HAIR, SLATE)
    if light:
        bg(s, SURF)
    text(s, 0.38, 3.75 - KT * 440 / 72, 7.4, 5.2, P(roman, S(DL, 440, fg, spc=-8), ls=1.0), wrap=False)
    rings = [(r, BLUE if r == active_r else ring_off, 2.75 if r == active_r else 0.75, None) for r in (2.4, 4.0, 5.6)]
    horizon(s, 0.8, 6.0, 0.4, hair, rings)
    for r, lab in ((2.4, "I  진단"), (4.0, "II  재편"), (5.6, "III  실행")):
        on = r == active_r
        text(s, W - r + 0.08, 7.12, 1.2, 0.18, P(lab, LBL((BLUE if light else SKY) if on else sub, 7)), wrap=False)
    text(s, ML, 0.88, 6.0, 0.22, P(f"CHAPTER {roman}  ·  {k}", LBL(BLUE if light else SKY, 8.5)), wrap=False)
    pt = P(ttl, S(SB, 40, fg, spc=-0.8), lsp=48)
    fill_tf(s.shapes.title.text_frame, pt)
    _check_fit(pt, 7.4, 0.8, label="div title")
    pb = P(body, S("reg", 13, sub), ls=1.35)
    fill_tf(s.placeholders[1].text_frame, pb)
    _check_fit(pb, 6.0, 0.7, label="div body")
    text(s, 8.0, 0.9, 3.9, 0.2, P("이 장의 페이지", LBL(sub, 7)), wrap=False)
    for m, (pg, nm) in enumerate(pages):
        text(s, 8.0, 1.14 + m * 0.24, 3.6, 0.22, P([(pg, S(face("ptserif", 700), 9.5, BLUE if light else SKY)),
                                                    ("   " + nm, S("reg", 9.5, fg))]), wrap=False)
    return s


divider("I", "진단", "가치를 잃은 곳", "매출은 1.9배로 커졌지만 2022년부터 그룹 ROIC가 자본비용을 밑돈다.",
        [("05", "그룹 ROIC 6.2%"), ("06", "규모와 수익성의 엇갈림"), ("07", "계열사별 경제적 이익")], 2.4,
        notes="[03 간지 — 네이비] 거대 로마 숫자(Source Serif 4 Light 440pt)는 하단에서 잘리게 둔다. "
              "우하단 호라이즌 아크 중 현재 장의 링만 파란색 2.75pt로 바꾸고, 링 라벨은 장 이름으로 교체한다.")

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FREE, notes="[05 여백 · 임팩트 — 큰 숫자] 300pt 숫자 하나와 9pt 캡션의 대비가 이 장의 전부다. "
            "숫자는 덱의 핵심 지표 1개만, 하단 눈금자에 기준선(자본비용)과 과거값을 함께 표시한다. 눈금자 위치는 값×1.011in.")
kick(s, "I", "진단  —  자본 효율")
st6 = S(DL, 300, BLUE, spc=-6)
text(s, 0.4, 2.35 - KT * 300 / 72, 6.2, 3.6, P("6.2", st6, ls=1.0), wrap=False)
wn = text_fit_w(P("6.2", st6))
text(s, 0.4 + wn + 0.06, 2.35 - KT * 80 / 72, 1.2, 1.2, P("%", S(DL, 80, BLUE), ls=1.0), wrap=False)
text(s, ML, 5.26, 5.5, 0.2, P("그룹 ROIC  ·  2025년  ·  투하자본 18.0조 원 기준", S("semi", 8, MUT, spc=0.6)), wrap=False)
text(s, cx(7), 2.24, 4.9, 0.2, P("자본비용과의 거리", LBL(BLUE)), wrap=False)
text(s, cx(7), 2.52, span(5), 1.35, P("그룹 ROIC는 5년 만에 8.4%에서 6.2%로 내려와, 자본비용 7.4%를 4년째 밑돈다.",
                                       S(SB, 21, NAVY, spc=-0.4), lsp=29))
text(s, cx(7), 3.98, span(5) - 0.3, 0.9, P("투하자본 18.0조 원 기준으로 매년 2,180억 원의 경제적 이익이 사라진다. "
                                           "매출이 커질수록 손실도 함께 커지는 구조다.", S("reg", 10.5, MUT), lsp=16))
X0, K = ML, (CR - ML) / 12
y0 = 6.22
hl(s, X0, CR, y0, NAVY, 0.75)
for v in range(13):
    line(s, X0 + v * K, y0, X0 + v * K, y0 + (0.09 if v % 2 == 0 else 0.05), NAVY, 0.5)
    if v % 2 == 0:
        text(s, X0 + v * K - 0.3, y0 + 0.13, 0.6, 0.18, P(f"{v}%", S("reg", 7.5, MUT), a="c"), wrap=False)
xa, xw, xb = X0 + 6.2 * K, X0 + 7.4 * K, X0 + 8.4 * K
gap = box(s, xa, y0 - 0.07, xw - xa, 0.14, fill=BLUE)
set_fill(gap, BLUE, alpha=0.18)
line(s, xw, 5.8, xw, y0, NAVY, 1.0)
text(s, xw - 1.0, 5.56, 2.0, 0.2, P("자본비용 7.4%", S("semi", 8.5, NAVY), a="c"), wrap=False)
line(s, xb - 0.08, y0 - 0.2, xa + 0.12, y0 - 0.2, MUT, 0.75, tail="triangle")
dot(s, xb, y0, 0.14, WHITE, NAVY, 1.0)
dot(s, xa, y0, 0.18, BLUE)
text(s, xb + 0.12, 5.9, 1.3, 0.18, P("2020  8.4%", S("reg", 8, MUT)), wrap=False)
text(s, xa - 1.42, 5.9, 1.3, 0.18, P("2025  6.2%", S("semi", 8, BLUE), a="r"), wrap=False)
text(s, xa, y0 + 0.13, xw - xa, 0.18, P("−1.2%p", S("semi", 7.5, BLUE), a="c"), wrap=False)
src(s, [("주", "ROIC = 세후 영업이익 ÷ 연평균 투하자본. 자본비용은 그룹 가중평균자본비용(WACC)."),
        ("출처", "청람홀딩스 재무·자본배분실, 2020–2025년 연결 기준")])

# ════════════════════════════════════════════════════════════════════
# 06 스몰 멀티플: 매출 막대 + ROIC/WACC 라인
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 스몰 멀티플] 같은 x축을 공유하는 두 네이티브 차트(매출 막대 위, ROIC·WACC 라인 아래). "
            "replace_data로 값을 바꾸면 끝점 라벨·음영(ROIC<WACC 구간) 도형도 옮긴다. 이중축은 쓰지 않는다.")
kick(s, "I", "진단  —  규모와 수익성")
title(s, "매출은 10년간 1.9배로 커졌지만 ROIC는 9.1%에서 6.2%로 내려와, 2022년부터 자본비용 7.4%를 밑돈다")
yrs = [str(y) for y in range(2016, 2026)]
rev = [12.4, 13.1, 13.9, 14.6, 15.8, 17.2, 19.5, 21.0, 22.1, 23.0]
roic = [9.1, 9.4, 8.9, 8.7, 8.4, 8.0, 7.3, 6.9, 6.5, 6.2]
CWID = span(8)
text(s, ML, 2.2, 4.0, 0.2, P([("매출", S("semi", 9.5, NAVY)), ("  조 원", S("reg", 8.5, MUT))]), wrap=False)
cd = CategoryChartData(); cd.categories = yrs; cd.add_series("매출", rev, number_format="0.0")
gl1 = (0.0, 0.22, 1.0, 0.78)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(ML), E(2.4), E(CWID), E(1.55), cd).chart
chart_base(ch, 8, MUT, plot_layout=gl1)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 26
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]; pl.gap_width = 67; ser = pl.series[0]; fill_of(ser.format, SLATE)
fill_of(ser.points[9].format, NAVY)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = "0.0"; dl.number_format_is_linked = False; dl.font.size = Pt(8); dl.font.color.rgb = rgb(MUT)
chart_fonts(ch)
_, _, _, (PX, PY, PW, PH) = bar_geom(ML, 2.4, CWID, 1.55, gl1, 10, 67, 26)
hl(s, PX, PX + PW, PY + PH, NAVY, 0.75)
text(s, ML, 4.12, 4.0, 0.2, P([("ROIC와 자본비용", S("semi", 9.5, NAVY)), ("  %", S("reg", 8.5, MUT))]), wrap=False)
cd = CategoryChartData(); cd.categories = yrs
cd.add_series("ROIC", roic, number_format="0.0"); cd.add_series("WACC", [7.4] * 10, number_format="0.0")
gl2 = (0.0, 0.08, 1.0, 0.76)
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(ML), E(4.3), E(CWID), E(2.5), cd).chart
chart_base(ch, 8.5, MUT, plot_layout=gl2)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 10.5
axis_style(ch.category_axis, MUT, 8.5, line=NAVY)
for ax in ch._chartSpace.iter(qn("c:valAx")):
    cb = ax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
for sr, col, w_, dsh in ((ch.plots[0].series[0], BLUE, 2.25, None), (ch.plots[0].series[1], NAVY, 1.25, MSO_LINE_DASH_STYLE.DASH)):
    sr.smooth = False; sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col); sr.format.line.width = Pt(w_)
    if dsh:
        sr.format.line.dash_style = dsh
chart_fonts(ch)
cc, _, vy, (PX, PY, PW, PH) = bar_geom(ML, 4.3, CWID, 2.5, gl2, 10, 0, 10.5)
t = (8.0 - 7.4) / (8.0 - 7.3)
xc = cc(5) + t * (cc(6) - cc(5))
shade = [(xc, vy(7.4))] + [(cc(i), vy(7.4)) for i in range(6, 10)] + [(cc(i), vy(roic[i])) for i in range(9, 5, -1)]
sh = poly(s, shade, fill=BLUE, alpha=0.14)
dot(s, cc(0), vy(roic[0]), 0.1, BLUE); dot(s, cc(9), vy(roic[9]), 0.12, BLUE); dot(s, cc(9), vy(7.4), 0.09, NAVY)
text(s, cc(0) - 0.3, vy(roic[0]) - 0.3, 0.8, 0.2, P("9.1", S("semi", 9, BLUE)), wrap=False)
text(s, cc(9) + 0.12, vy(7.4) - 0.24, 1.3, 0.2, P([("WACC ", S("reg", 8.5, NAVY)), ("7.4%", S("semi", 8.5, NAVY))]), wrap=False)
text(s, cc(9) + 0.12, vy(6.2) - 0.02, 1.3, 0.2, P([("ROIC ", S("reg", 8.5, BLUE)), ("6.2%", S("semi", 8.5, BLUE))]), wrap=False)
text(s, cc(6) - 0.1, vy(6.9) + 0.12, 2.6, 0.2, P("2022–25  자본비용 미달 4년", S("semi", 7.5, BLUE)), wrap=False)
xr = cx(9)
text(s, xr, 2.22, span(3), 0.18, P("읽는 법", LBL()), wrap=False)
hl(s, xr, CR, 2.48, NAVY, 0.75)
notes6 = [("규모는 연 7.1%씩 커졌다.", "2016년 12.4조 원에서 2025년 23.0조 원으로 10.6조 원이 늘었다."),
          ("수익성은 2017년이 정점이다.", "ROIC는 9.4%에서 6.2%로 3.2%p 내려왔다. 투하자본이 이익보다 빨리 커졌다."),
          ("2022년부터 자본비용 아래다.", "2025년 WACC와의 차이는 1.2%p. 다음 장에서 계열사별로 나눠 본다.")]
for i, (a, b) in enumerate(notes6):
    y = 2.62 + i * 1.32
    text(s, xr, y, span(3), 0.26, P(a, S("semi", 10.5, NAVY)), wrap=False)
    text(s, xr, y + 0.3, span(3), 0.85, P(b, S("reg", 9.5, MUT), lsp=14))
    if i < 2:
        hl(s, xr, CR, y + 1.18, RUL, 0.5)
src(s, [("주", "매출은 연결 기준, ROIC는 세후 영업이익 ÷ 연평균 투하자본. WACC는 2016–2025년 그룹 평균 7.4%로 고정해 표시."),
        ("출처", "청람홀딩스 재무·자본배분실")])

# ════════════════════════════════════════════════════════════════════
# 07 히어로 차트: 계열사별 경제적 이익(+누적 곡선)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 히어로 차트] 슬라이드 전폭 네이티브 막대(음수 포함, 내림차순) 위에 누적 곡선·그룹 브래킷을 얹었다. "
            "값을 바꾸면 내림차순을 유지하고, 누적 곡선 점(막대 오른쪽 끝)·브래킷·하단 투하자본/ROIC 행을 함께 고친다. 파란색은 그룹 합계 1곳뿐이다.")
kick(s, "I", "진단  —  계열사별 경제적 이익")
title(s, "케미칼 등 3개사가 만든 경제적 이익 1,880억 원을 5개사가 4,060억 원 깎아, 그룹 전체는 연 −2,180억 원이다")
aff = ["케미칼", "디지털", "로지스", "리테일", "레저", "바이오", "건설", "에너지솔루션"]
ep = [1400, 300, 180, -480, -560, -810, -1050, -1160]
icv = ["5.0", "0.5", "1.5", "2.0", "1.0", "1.5", "2.5", "4.0"]
rov = ["10.2", "13.4", "8.6", "5.0", "1.8", "2.0", "3.2", "4.5"]
cd = CategoryChartData(); cd.categories = aff; cd.add_series("경제적 이익", ep, number_format="#,##0")
gl = (0.0, 0.13, 0.885, 0.72)
CX0, CY0, CWW, CHH = ML, 2.4, CW, 3.95
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX0), E(CY0), E(CWW), E(CHH), cd).chart
chart_base(ch, 9, NAVY, plot_layout=gl)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = -2500; ch.value_axis.maximum_scale = 2100
axis_style(ch.category_axis, NAVY, 9, line=NAVY)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
pl = ch.plots[0]; pl.gap_width = 67; ser = pl.series[0]; fill_of(ser.format, SLATE)
ser.invert_if_negative = False
for i, v in enumerate(ep):
    fill_of(ser.points[i].format, NAVY if v > 0 else SLATE)
for dpt in ser._element.findall(qn("c:dPt")):          # 점 단위 invertIfNegative=0 (없으면 음수 막대가 흰색으로 반전됨)
    if dpt.find(qn("c:invertIfNegative")) is None:
        dpt.find(qn("c:idx")).addnext(etree.fromstring('<c:invertIfNegative xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="0"/>'))
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format = '+#,##0;"−"#,##0'; dl.number_format_is_linked = False
dl.font.size = Pt(9.5); dl.font.bold = True; dl.font.color.rgb = rgb(NAVY)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX0, CY0, CWW, CHH, gl, 8, 67, 2100, -2500)
cum, run = [], 0
for v in ep:
    run += v; cum.append(run)
cpts = [(cc(0) - bw / 2, vy(0))] + [(cc(i) + bw / 2, vy(cum[i])) for i in range(8)]
poly(s, cpts, fill=None, line=NAVY, lw=1.25, closed=False)
for i, (x, y) in enumerate(cpts[1:]):
    dot(s, x, y, 0.13 if i == 7 else 0.07, BLUE if i == 7 else NAVY)
text(s, cpts[3][0] - 0.6, cpts[3][1] - 0.27, 1.2, 0.2, P("누적 +1,880", S("semi", 8.5, NAVY), a="c"), wrap=False)
xe, ye = cpts[8]
text(s, xe + 0.16, ye - 0.36, 1.25, 0.18, P("그룹 합계", S("semi", 7.5, MUT)), wrap=False)
text(s, xe + 0.16, ye - 0.18, 1.3, 0.34, P([("−2,180", S(SB, 15, BLUE, spc=-0.3)), (" 억", S(SB, 9, BLUE))]), wrap=False)
for (a, b, lab, c) in ((0, 2, "가치 창출 3개사   +1,880억 원", NAVY), (3, 7, "가치 훼손 5개사   −4,060억 원", MUT)):
    x1, x2 = cc(a) - bw / 2, cc(b) + bw / 2
    line(s, x1, 2.6, x2, 2.6, c, 0.75); line(s, x1, 2.6, x1, 2.68, c, 0.75); line(s, x2, 2.6, x2, 2.68, c, 0.75)
    text(s, x1, 2.36, x2 - x1, 0.2, P(lab, S("semi", 8.5, c)), wrap=False)
for i in range(8):
    text(s, cc(i) - 0.7, PY + PH + 0.34, 1.4, 0.18, P(icv[i], S("reg", 8, MUT), a="c"), wrap=False)
    text(s, cc(i) - 0.7, PY + PH + 0.54, 1.4, 0.18, P(rov[i] + "%", S("semi", 8, NAVY if ep[i] > 0 else MUT), a="c"), wrap=False)
hl(s, ML, PX + PW, PY + PH + 0.3, RUL, 0.5)
text(s, xe + 0.16, PY + PH + 0.34, 1.3, 0.18, P("← 투하자본 (조 원)", S("reg", 7.5, MUT)), wrap=False)
text(s, xe + 0.16, PY + PH + 0.54, 1.3, 0.18, P("← ROIC", S("reg", 7.5, MUT)), wrap=False)
text(s, xe + 0.16, 2.36, 1.4, 0.36, [P([("— ", S("semi", 7.5, NAVY)), ("누적 경제적 이익", S("reg", 7.5, MUT))]),
                                      P([("■ ", S("semi", 7.5, SLATE)), ("계열사별 (억 원)", S("reg", 7.5, MUT))])])
src(s, [("주", "경제적 이익 = (ROIC − WACC 7.4%) × 투하자본, 2025년. 누적 곡선은 경제적 이익이 큰 순서로 더한 값."),
        ("출처", "청람홀딩스 재무·자본배분실, 계열사 관리회계")])

# ════════════════════════════════════════════════════════════════════
# 08 간지 II (밝은 변주)
# ════════════════════════════════════════════════════════════════════
divider("II", "재편", "무엇을 바꾸는가", "계열사마다 역할을 하나씩 정하고, 5년 재원 12.6조 원을 역할에 따라 다시 나눈다.",
        [("09", "포트폴리오 위치"), ("10", "계열사 역할과 자본"), ("11", "세 개의 수평선"), ("12", "2030 매출 구성"),
         ("13", "재원 조달과 배분"), ("14", "M&A 파이프라인")], 4.0, light=True,
        notes="[03 간지 — 밝은 변주] 같은 간지 레이아웃에 슬라이드 배경만 #F1F4F9로 바꾼 변주다. 네이비 간지와 번갈아 써서 리듬을 만든다. "
              "로마 숫자·링·라벨 색은 네이비/회청색으로, 현재 장 링만 파란색으로 둔다.")

# ════════════════════════════════════════════════════════════════════
# 09 포트폴리오 매트릭스
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 포트폴리오 매트릭스] 도형으로 그린 2×2(x 시장 성장률, y ROIC−WACC). 버블 지름 ∝ √투하자본. "
            "좌표 = 1.15 + 성장률×0.45, 4.377 − 스프레드×0.2533(in). 파란 화살표는 '투자로 위치를 옮길' 계열사에만 쓴다.")
kick(s, "II", "재편  —  포트폴리오 위치")
title(s, "8개 계열사 중 5개가 자본비용 아래에 있다 — 고성장 2개는 투자를 늘려 끌어올리고, 저성장 3개는 고치거나 판다")
GX0, GX1, GY0, GY1 = 1.15, 8.35, 2.35, 6.15
gx = lambda g: GX0 + g * (GX1 - GX0) / 16
gy = lambda sp: GY0 + (8 - sp) * (GY1 - GY0) / 15
box(s, gx(6), GY0, GX1 - gx(6), gy(0) - GY0, fill=SURF)
line(s, gx(6), GY0, gx(6), GY1, SLATE, 0.75, dash="dash")
hl(s, GX0, GX1, GY1, RUL, 0.5)
line(s, GX0, GY0, GX0, GY1, NAVY, 0.75)
line(s, GX0, gy(0), GX1, gy(0), NAVY, 0.75)
for g in (0, 4, 8, 12, 16):
    text(s, gx(g) - 0.3, GY1 + 0.05, 0.6, 0.18, P(str(g), S("reg", 7.5, MUT), a="c"), wrap=False)
for sp in (6, 3, 0, -3, -6):
    text(s, GX0 - 0.5, gy(sp) - 0.09, 0.42, 0.18, P(("+" if sp > 0 else ("−" if sp < 0 else "")) + str(abs(sp)), S("reg", 7.5, MUT), a="r"), wrap=False)
text(s, GX0, GY1 + 0.25, 7.2, 0.18, P("시장 성장률  2025–30E 연평균, %  →", S("semi", 7.5, MUT), a="r"), wrap=False)
text(s, -1.38, 4.15, 3.6, 0.2, P("ROIC − WACC  %p, 2025  →", S("semi", 7.5, MUT), a="c"), wrap=False, rot=270)
for (x, y, t_, c) in ((GX0 + 0.1, GY0 + 0.07, "성숙 · 가치 창출", MUT), (gx(6) + 0.1, GY0 + 0.07, "성장 · 가치 창출", NAVY),
                      (GX0 + 0.1, GY1 - 0.25, "저성장 · 가치 훼손", MUT), (gx(6) + 0.1, GY1 - 0.25, "고성장 · 투자 회수 전", MUT)):
    text(s, x, y, 2.5, 0.18, P(t_, LBL(c, 7)), wrap=False)
bub = [("케미칼", 3.0, 2.8, 5.0, "10.2", NAVY, "tl"), ("로지스", 5.5, 1.2, 1.5, "8.6", NAVY, "r"), ("디지털", 10.5, 6.0, 0.5, "13.4", NAVY, "r"),
       ("에너지솔루션", 14.0, -2.9, 4.0, "4.5", SLATE, "r"), ("바이오", 12.0, -5.4, 1.5, "2.0", SLATE, "r"),
       ("리테일", 2.2, -2.0, 2.0, "5.0", SLATE, "r"), ("건설", 0.8, -4.2, 2.5, "3.2", SLATE, "r")]
for nm, g, sp, icap, ro, col, side in bub:
    d = 0.425 * math.sqrt(icap)
    x, y = gx(g), gy(sp)
    dot(s, x, y, d, col, WHITE, 0.75)
    paras = [P(nm, S("semi", 9, NAVY)), P(f"ROIC {ro}%", S("reg", 7.5, MUT))]
    if side == "tl":
        text(s, x - d / 2 - 0.2, y - d / 2 - 0.42, 1.4, 0.4, paras, wrap=False)
    else:
        text(s, x + d / 2 + 0.06, y - 0.17, 1.4, 0.4, paras, wrap=False)
x, y = gx(3.4), gy(-5.6)
dot(s, x, y, 0.425, None, MUT, 0.75, dash="dash")
text(s, x + 0.27, y - 0.17, 0.9, 0.4, [P("레저", S("semi", 9, MUT)), P("2027 매각", S("reg", 7.5, MUT))], wrap=False)
for g, sp0, sp1, d0 in ((14.0, -2.9, 1.6, 0.85), (12.0, -5.4, -1.4, 0.52)):
    x = gx(g)
    line(s, x, gy(sp0) - d0 / 2 - 0.02, x, gy(sp1) + 0.1, BLUE, 1.5, tail="triangle")
    dot(s, x, gy(sp1), 0.18, WHITE, BLUE, 1.5)
text(s, gx(14.0) - 1.25, gy(1.6) - 0.1, 1.1, 0.2, P("2030E 목표", S("semi", 7.5, BLUE), a="r"), wrap=False)
xr = cx(8) + 0.2
text(s, xr, 2.24, 3.7, 0.18, P("역할 배정", LBL()), wrap=False)
hl(s, xr, CR, 2.5, NAVY, 0.75)
roles = [("■", NAVY, "핵심", "케미칼 · 로지스", "현금 창출. 유지 투자만 하고 남는 현금은 지주로 올린다."),
         ("■", BLUE, "성장", "디지털 · 에너지솔루션", "집중 투자. 에너지솔루션은 2028년 자본비용을 넘긴다."),
         ("■", SKY, "육성", "바이오", "단계 투자. 수주 잔고 게이트를 통과할 때만 증액한다."),
         ("■", SLATE, "개선", "리테일 · 건설", "신규 투자 동결. 점포·자산 정리로 수익성을 되찾는다."),
         ("□", MUT, "매각", "레저", "2027년 상반기 지분 100% 매각, 하한 1.1조 원.")]
for i, (m, c, r, who, desc) in enumerate(roles):
    y = 2.62 + i * 0.78
    text(s, xr, y, 3.9, 0.24, P([(m + " ", S("reg", 9, c)), (r, S("semi", 10, NAVY)), ("   " + who, S("reg", 9, MUT))]), wrap=False)
    text(s, xr + 0.2, y + 0.26, 3.75, 0.45, P(desc, S("reg", 9, NAVY), lsp=13))
    if i < 4:
        hl(s, xr, CR, y + 0.72, RUL, 0.5)
src(s, [("주", "버블 크기 ∝ 투하자본(2025). 시장 성장률은 각 사업 주력 시장의 2025–30E 연평균 전망. 화살표 끝 = 2030E 목표 스프레드."),
        ("출처", "청람홀딩스 포트폴리오전략실, 외부 시장 전망 종합")])

# ════════════════════════════════════════════════════════════════════
# 10 역할·자본 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 역할·자본 표] 네이티브 표. 행은 역할 순(핵심→성장→육성→개선→매각)으로 묶고, "
            "역할 표식(■ 색)은 매트릭스·매출 구성 차트와 같은 색을 쓴다. 5년 배분 열만 음영으로 강조한다. 합계 행은 각 열의 합과 맞춘다.")
kick(s, "II", "재편  —  계열사 역할과 자본")
title(s, "계열사마다 역할을 하나씩 정하고 그에 맞춰 자본을 나눈다 — 성장·육성 3개사가 5년 투자 10.0조 원의 70%를 받는다")
cw = [1.6, 1.0, 0.85, 0.9, 0.82, 0.85, 0.9, 1.05, 4.163]
rh = [0.3, 0.36] + [0.385] * 8 + [0.42]
tb = Table(s, ML, 2.25, cw, rh)
hdr_g = {2: "매출 (조 원)", 5: "ROIC (%)", 7: "5년 배분"}
for c, t_ in hdr_g.items():
    tb.cell(0, c, P(t_, S("semi", 8, MUT)), anchor="b")
for c in (2, 3, 4):
    tb.border(0, c, "B", SLATE, 0.5)
for c in (5, 6):
    tb.border(0, c, "B", SLATE, 0.5)
hdr = ["계열사", "역할", "2025", "2030E", "CAGR", "2025", "2030E", "조 원", "핵심 과제"]
for c, t_ in enumerate(hdr):
    tb.cell(1, c, P(t_, S("semi", 8.5, NAVY), a="l" if c in (0, 1, 8) else "r"), anchor="b")
tb.hline(1, NAVY, 0.75)
rows = [("케미칼", "■", NAVY, "핵심", "6.8", "8.0", "3.3%", "10.2", "11.0", "1.2", "범용 2개 라인 정리, 고부가 제품 비중 35% → 50%"),
        ("로지스", "■", NAVY, "핵심", "2.4", "3.4", "7.2%", "8.6", "9.0", "1.0", "콜드체인 인수(아틀라스) 후 운영 통합"),
        ("에너지솔루션", "■", BLUE, "성장", "3.2", "9.0", "23.0%", "4.5", "9.0", "4.6", "양극재 2단계 증설, 리사이클링 인수(오리온)"),
        ("디지털", "■", BLUE, "성장", "1.4", "3.6", "20.8%", "13.4", "13.4", "0.9", "그룹 외 매출 비중 30% → 55%, 산업 AI 인수(리라)"),
        ("바이오", "■", SKY, "육성", "0.9", "2.6", "23.6%", "2.0", "6.0", "1.5", "2공장 단계 투자, 수주 잔고 1.5조 원 게이트"),
        ("리테일", "■", SLATE, "개선", "3.6", "4.0", "2.1%", "5.0", "7.5", "0.5", "저수익 점포 38곳 정리, 온라인 손익분기 달성"),
        ("건설", "■", SLATE, "개선", "4.1", "4.4", "1.4%", "3.2", "6.0", "0.3", "비핵심 부동산 0.8조 원 매각, 주택 비중 축소"),
        ("레저", "□", MUT, "매각", "0.6", "—", "—", "1.8", "—", "—", "2027년 상반기 지분 100% 매각, 하한 1.1조 원")]
for i, rw in enumerate(rows):
    r = i + 2
    nm, mk, mc, role = rw[:4]
    muted = role == "매각"
    tc = MUT if muted else NAVY
    tb.cell(r, 0, P(nm, S("semi", 10, tc)))
    tb.cell(r, 1, P([(mk + " ", S("reg", 9, mc)), (role, S("med", 9.5, tc))]))
    for c, v in zip(range(2, 8), rw[4:10]):
        grow = role in ("성장", "육성") and c == 7
        tb.cell(r, c, P(v, S("semi" if grow else "reg", 10, BLUE if grow else tc), a="r"))
    tb.cell(r, 8, P(rw[10], S("reg", 9, MUT if muted else NAVY)), ml=0.25)
    tb.fill(r, 7, SURF)
    if i in (1, 3, 4, 6):
        tb.hline(r, SLATE, 0.5)
    elif i < 7:
        tb.hline(r, GRID, 0.5)
tb.fill(1, 7, SURF); tb.fill(0, 7, SURF)
tb.hline(9, NAVY, 0.75)
tot = ["그룹", "", "23.0", "35.0", "8.8%", "6.2", "9.0", "10.0", "성장·육성 7.0 · 핵심 2.2 · 개선 0.8 (조 원)"]
for c, v in enumerate(tot):
    if c == 0:
        tb.cell(10, c, P(v, S(SB, 11, NAVY)))
    elif c == 8:
        tb.cell(10, c, P(v, S("reg", 9, MUT)), ml=0.25)
    elif v:
        tb.cell(10, c, P(v, S(SB, 11, NAVY), a="r"))
tb.fill(10, 7, SURF)
tb.finalize()
src(s, [("주", "CAGR은 2025→2030E 연평균. 2030E 수치는 우선 협상 M&A 4건 편입 기준. 5년 배분 = 성장 투자 + M&A + 유지 투자(2026–2030 누적)."),
        ("출처", "청람홀딩스 포트폴리오전략실")])

# ════════════════════════════════════════════════════════════════════
# 11 세 개의 수평선 (네이비 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[02 본문 · 네이비 쇼피스 — 호라이즌 오빗] 시그니처 모티프를 다이어그램으로 쓴 장. 우하단 모서리를 중심으로 H1 2.7in, H2 4.7in, H3 6.7in 링. "
            "점 위치 = (13.333 − r·cosφ, 7.5 − r·sinφ), 점 지름 ∝ √2030E 매출. 속이 빈 점은 M&A 대상, 점선 링은 옵션(H3)이다.")
kick(s, "II", "재편  —  세 개의 수평선", dark=True)
_t = s.shapes.title
_t.left, _t.top, _t.width, _t.height = E(ML), E(0.9), E(8.1), E(0.9)
title(s, "2030년 매출 35.0조 원을 세 개의 수평선에 나눠 쌓고, 5년 투자의 55%를 두 번째 수평선에 둔다", w=8.1, dark=True)
horizon(s, 0.7, 7.0, 0.5, N_HAIR, [(2.7, SLATE, 1.0, None), (4.7, BLUE, 2.5, None), (6.7, SLATE, 1.0, "d")])
for r, lab, col in ((2.7, "H1  현재의 현금", SLATE), (4.7, "H2  다음의 성장", SKY), (6.7, "H3  미래의 선택", SLATE)):
    box(s, W - r + 0.05, 7.1, 1.25, 0.2, fill=NAVY, paras=P(lab, LBL(col, 7)), anchor="m", inset=0.03, inset_tb=0, check=False)
nodes = [("케미칼", "8.0조", 2.7, 16, SLATE, False, "l"), ("로지스", "3.4조", 2.7, 36, SLATE, False, "l"),
         ("리테일", "4.0조", 2.7, 54, SLATE, False, "l"), ("건설", "4.4조", 2.7, 70, SLATE, False, "l"),
         ("에너지솔루션", "9.0조", 4.7, 20, BLUE, False, "l"), ("오리온", "인수", 4.7, 33, BLUE, True, "l"),
         ("디지털", "3.6조", 4.7, 52, BLUE, False, "l"), ("리라", "인수", 4.7, 68, BLUE, True, "l"),
         ("바이오", "2.6조", 6.7, 26, SKY, False, "r"), ("베가", "인수", 6.7, 44, SKY, True, "r")]
revn = {"8.0조": 8.0, "3.4조": 3.4, "4.0조": 4.0, "4.4조": 4.4, "9.0조": 9.0, "3.6조": 3.6, "2.6조": 2.6}
for nm, v, r, phi, col, hollow, side in nodes:
    x, y = ring_pt(r, phi)
    d = 0.16 * math.sqrt(revn[v]) if v in revn else 0.2
    dot(s, x, y, d, NAVY if hollow else col, col if hollow else NAVY, 1.25 if hollow else 1.0)
    paras = P([(nm, S("semi", 9, WHITE)), ("  " + v, S(SB, 9, SKY if col == BLUE else SLATE))], a="r" if side == "l" else "l")
    tw = text_fit_w(paras) + 0.1
    lx = x - d / 2 - 0.06 - tw if side == "l" else x + d / 2 + 0.06
    box(s, lx, y - 0.11, tw, 0.22, fill=NAVY, paras=paras, anchor="m", inset=0.04, inset_tb=0, check=False)
x, y = ring_pt(1.2, 50)
dot(s, x, y, 0.2, NAVY, SLATE, 0.75, dash="dash")
pp = P([("레저", S("semi", 9, SLATE)), ("  2027 매각", S("reg", 8, SLATE))], a="r")
tw = text_fit_w(pp) + 0.1
box(s, x - 0.16 - tw, y - 0.11, tw, 0.22, fill=NAVY, paras=pp, anchor="m", inset=0.04, inset_tb=0, check=False)
hz = [("H1", SLATE, "현재의 현금", "핵심·개선 4개사", "19.8조", "3.0조 · 30%", "유지 투자는 감가상각의 80% 이내. 남는 현금은 지주로 올린다."),
      ("H2", SKY, "다음의 성장", "성장 2개사 + 인수 2건", "12.6조", "5.5조 · 55%", "투자 후 5년 안에 ROIC 9% 이상. 미달하면 증액을 멈춘다."),
      ("H3", SLATE, "미래의 선택", "육성 1개사 + 인수 1건", "2.6조", "1.5조 · 15%", "수주 잔고 1.5조 원을 넘길 때만 2단계 투자를 집행한다.")]
hl(s, ML, 6.3, 2.42, N_RULE, 0.75)
for i, (h, c, nm, who, rv, iv, crit) in enumerate(hz):
    y = 2.56 + i * 1.36
    on = h == "H2"
    text(s, ML, y - 0.04, 0.7, 0.45, P(h, S(SB, 22, c)), wrap=False)
    text(s, ML + 0.75, y, 4.9, 0.26, P([(nm, S("semi", 11.5, WHITE)), ("   " + who, S("reg", 8.5, SLATE))]), wrap=False)
    text(s, ML + 0.75, y + 0.32, 4.9, 0.36, P([(rv, S(SB, 15, SKY if on else WHITE)), ("  2030E 매출       ", S("reg", 8, SLATE)),
                                                (iv, S(SB, 15, SKY if on else WHITE)), ("  5년 투자", S("reg", 8, SLATE))]), wrap=False)
    text(s, ML + 0.75, y + 0.74, 4.9, 0.42, P(crit, S("reg", 9, SLATE), lsp=13))
    hl(s, ML, 6.3, y + 1.24, N_RULE, 0.5)
text(s, ML, 6.68, 5.6, 0.2, P([("합계  ", S("semi", 8.5, WHITE)), ("2030E 매출 35.0조 원  ·  5년 투자 10.0조 원", S("reg", 8.5, SLATE))]), wrap=False)
src(s, [("주", "점 크기 ∝ 2030E 매출. 속이 빈 점 = 우선 협상 M&A(p.14).")], dark=True, w=5.6)

# ════════════════════════════════════════════════════════════════════
# 12 매출 구성 이동 (누적 막대)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 구성 이동] 네이티브 누적 막대 2개(2025·2030E)와 구간 연결선, 오른쪽 증가분 분해 막대. "
            "구간은 4개 이하, 강조 구간(성장·육성)은 맨 아래에 두어 기준선에서 비교되게 한다. 값을 바꾸면 연결선·합계·증가분 막대를 다시 계산한다.")
kick(s, "II", "재편  —  2030 매출 구성")
title(s, "2030년 매출 35.0조 원 중 15.2조 원(43%)을 성장·육성 사업이 만든다 — 늘어나는 12.0조 원의 81%가 여기서 나온다")
segs = [("성장·육성", [5.5, 15.2], BLUE, WHITE), ("핵심", [9.2, 11.4], NAVY, WHITE), ("개선", [7.7, 8.4], SLATE, NAVY), ("매각", [0.6, 0.0], GRID, MUT)]
cd = CategoryChartData(); cd.categories = ["2025 실적", "2030E 목표"]
for nm, v, _, _ in segs:
    cd.add_series(nm, v, number_format="0.0")
gl = (0.06, 0.1, 0.6, 0.8)
CX0, CY0, CWW, CHH = ML, 2.3, span(7), 4.45
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX0), E(CY0), E(CWW), E(CHH), cd).chart
chart_base(ch, 9.5, NAVY, plot_layout=gl)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 36
axis_style(ch.category_axis, NAVY, 9.5, line=NAVY)
pl = ch.plots[0]; pl.gap_width = 70; pl.overlap = 100
for k, (nm, v, col, lc) in enumerate(segs):
    sr = pl.series[k]
    fill_of(sr.format, col, line=WHITE, lw=0.75)
    if k < 3:
        dl = sr.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.CENTER
        dl.number_format = "0.0"; dl.number_format_is_linked = False
        dl.font.size = Pt(11); dl.font.bold = True; dl.font.color.rgb = rgb(lc)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX0, CY0, CWW, CHH, gl, 2, 70, 36)
c25 = [5.5, 14.7, 22.4]; c30 = [15.2, 26.6, 35.0]
for a, b in zip(c25, c30):
    line(s, cc(0) + bw / 2, vy(a), cc(1) - bw / 2, vy(b), SLATE, 0.75, dash="dash")
for i, (tv, dv) in enumerate((("23.0", ""), ("35.0", ""))):
    top = vy(23.0 if i == 0 else 35.0)
    text(s, cc(i) - 0.8, top - 0.42, 1.6, 0.36, P([(tv, S(SB, 18, NAVY, spc=-0.3)), (" 조 원", S("reg", 9, MUT))], a="c"), wrap=False)
text(s, cc(0) - bw / 2 - 0.85, vy(22.7) - 0.1, 0.8, 0.2, P("매각 0.6", S("reg", 8, MUT), a="r"), wrap=False)
for nm, mid, col in (("성장·육성", 7.6, BLUE), ("핵심", 20.9, NAVY), ("개선", 30.8, MUT)):
    text(s, cc(1) + bw / 2 + 0.12, vy(mid) - 0.1, 1.3, 0.2, P(nm, S("semi", 9, col)), wrap=False)
xr = cx(7) + 0.1
text(s, xr, 2.24, 4.8, 0.2, P("증가분 12.0조 원은 어디서 오는가", LBL()), wrap=False)
hl(s, xr, CR, 2.5, NAVY, 0.75)
x0b, kb = xr + 1.75, 0.21
br = [("성장·육성", 9.7, "81%", BLUE, "에너지솔루션 +5.8, 디지털 +2.2, 바이오 +1.7"), ("핵심", 2.2, "18%", NAVY, "케미칼 +1.2, 로지스 +1.0"),
      ("개선", 0.7, "6%", SLATE, "리테일 +0.4, 건설 +0.3"), ("매각", -0.6, "−5%", None, "레저 2027년 매각")]
for i, (nm, v, pc, col, det) in enumerate(br):
    y = 2.68 + i * 0.74
    text(s, xr, y, 1.6, 0.22, P(nm, S("semi", 10, NAVY)), wrap=False)
    text(s, xr, y + 0.25, 1.65, 0.36, P(det, S("reg", 7.5, MUT), lsp=10))
    if v > 0:
        box(s, x0b, y + 0.04, v * kb, 0.16, fill=col)
        lx = x0b + v * kb + 0.08
    else:
        box(s, x0b + v * kb, y + 0.04, -v * kb, 0.16, fill=None, line=MUT, lw=0.75)
        lx = x0b + 0.08
    text(s, lx, y - 0.02, 1.4, 0.26, P([(("+" if v > 0 else "−") + f"{abs(v):.1f}", S(SB, 12, BLUE if col == BLUE else NAVY)),
                                        ("  " + pc, S("reg", 8.5, MUT))]), wrap=False)
line(s, x0b, 2.6, x0b, 5.55, NAVY, 0.5)
hl(s, xr, CR, 5.62, NAVY, 0.75)
text(s, xr, 5.72, 1.6, 0.24, P("합계", S("semi", 10, NAVY)), wrap=False)
text(s, x0b + 0.08, 5.68, 2.0, 0.3, P([("+12.0", S(SB, 13, NAVY)), ("  100%", S("reg", 8.5, MUT))]), wrap=False)
text(s, xr, 6.15, span(5) - 0.1, 0.5, P("성장·육성 = 에너지솔루션 · 디지털 · 바이오. 2030E에는 우선 협상 M&A 4건의 편입 매출을 포함한다.", S("reg", 8.5, MUT), lsp=12))
src(s, [("주", "연결 매출, 조 원. 2025년 실적, 2030E는 본 계획 목표. 비율은 증가분 12.0조 원 대비."),
        ("출처", "청람홀딩스 포트폴리오전략실")])

# ════════════════════════════════════════════════════════════════════
# 13 재원 워터폴 + 투자 배분 도넛
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 재원 워터폴] 네이티브 누적 막대(투명 기준 계열)로 조달→배분을 잇는다. 합계는 네이비, 조달은 회청색, "
            "성장 배분 2개만 파란색, 기타 배분은 흰 채움+외곽선. 값 라벨·점선 커넥터·브래킷은 도형이므로 값이 바뀌면 함께 옮긴다. 오른쪽 도넛은 3조각 이하.")
kick(s, "II", "재편  —  재원 조달과 배분")
title(s, "5년간 12.6조 원을 마련해 60%인 7.6조 원을 성장 투자와 M&A에 쓰고, 0.8조 원은 재무 완충으로 남긴다")
wcat = ["영업현금", "자산 매각", "차입", "가용 재원", "성장 투자", "M&A", "유지 투자", "주주환원", "재무 완충"]
base = [0, 9.4, 11.8, 0, 8.0, 5.0, 2.6, 0.8, 0]
val = [9.4, 2.4, 0.8, 12.6, 4.6, 3.0, 2.4, 1.8, 0.8]
lab = ["+9.4", "+2.4", "+0.8", "12.6", "−4.6", "−3.0", "−2.4", "−1.8", "0.8"]
cols = [SLATE, SLATE, SLATE, NAVY, BLUE, BLUE, WHITE, WHITE, NAVY]
cd = CategoryChartData(); cd.categories = wcat
cd.add_series("기준", base, number_format="0.0"); cd.add_series("값", val, number_format="0.0")
gl = (0.0, 0.14, 1.0, 0.72)
CX0, CY0, CWW, CHH = ML, 2.3, span(8), 4.3
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX0), E(CY0), E(CWW), E(CHH), cd).chart
chart_base(ch, 9, NAVY, plot_layout=gl)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 14
axis_style(ch.category_axis, NAVY, 9, line=NAVY)
pl = ch.plots[0]; pl.gap_width = 45; pl.overlap = 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
for i, c in enumerate(cols):
    fill_of(sv.points[i].format, c, line=SLATE if c == WHITE else None, lw=0.75)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX0, CY0, CWW, CHH, gl, 9, 45, 14)
lvl = [9.4, 11.8, 12.6, 12.6, 8.0, 5.0, 2.6, 0.8]
for i in range(8):
    line(s, cc(i) + bw / 2, vy(lvl[i]), cc(i + 1) - bw / 2, vy(lvl[i]), MUT, 0.5, dash="sysdash")
for i in range(9):
    top = vy(base[i] + val[i])
    tot_ = i in (3, 8)
    text(s, cc(i) - 0.5, top - 0.27, 1.0, 0.24, P(lab[i], S(SB if tot_ else "semi", 11 if tot_ else 9.5,
                                                         BLUE if cols[i] == BLUE else NAVY), a="c"), wrap=False)
x1, x2 = cc(4) - bw / 2, cc(5) + bw / 2
yb = vy(12.6) - 0.42
line(s, x1, yb, x2, yb, BLUE, 0.75); line(s, x1, yb, x1, yb + 0.07, BLUE, 0.75); line(s, x2, yb, x2, yb + 0.07, BLUE, 0.75)
text(s, x1 - 0.3, yb - 0.24, x2 - x1 + 1.6, 0.2, P("성장 배분 7.6조 원 · 60%", S("semi", 8.5, BLUE)), wrap=False)
for a, b, t_ in ((0, 2, "조달"), (4, 7, "배분")):
    xa_, xb_ = cc(a) - bw / 2, cc(b) + bw / 2
    line(s, xa_, 6.38, xb_, 6.38, SLATE, 0.5)
    text(s, xa_, 6.42, xb_ - xa_, 0.18, P(t_, LBL(MUT, 7), a="c"), wrap=False)
xr = cx(8) + 0.15
text(s, xr, 2.24, 3.8, 0.2, P("투자 10.0조 원의 역할별 배분", LBL()), wrap=False)
hl(s, xr, CR, 2.5, NAVY, 0.75)
cd = CategoryChartData(); cd.categories = ["성장·육성", "핵심", "개선"]; cd.add_series("배분", [7.0, 2.2, 0.8], number_format="0.0")
DX, DY, DD = xr + 0.55, 2.72, 2.3
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DD), E(DD), cd).chart
chart_base(ch, 9, NAVY, plot_layout=(0.02, 0.02, 0.96, 0.96))
dn = ch.plots[0]
for i, c in enumerate((BLUE, NAVY, SLATE)):
    fill_of(dn.series[0].points[i].format, c, line=WHITE, lw=1.5)
dc = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dc.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dc, qn("c:holeSize"))
hs.set("val", "70")
fsa = dc.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
chart_fonts(ch)
text(s, DX, DY + DD / 2 - 0.36, DD, 0.5, P([("70", S(SB, 28, BLUE, spc=-0.5)), ("%", S(SB, 13, BLUE))], a="c"), wrap=False)
text(s, DX, DY + DD / 2 + 0.12, DD, 0.2, P("성장·육성", S("semi", 8, MUT), a="c"), wrap=False)
for i, (nm, v, pc, c) in enumerate((("성장·육성", "7.0조", "70%", BLUE), ("핵심", "2.2조", "22%", NAVY), ("개선", "0.8조", "8%", SLATE))):
    y = 5.22 + i * 0.3
    text(s, xr, y, 1.8, 0.22, P([("■ ", S("reg", 9, c)), (nm, S("semi", 9.5, NAVY))]), wrap=False)
    text(s, xr + 1.8, y, 1.9, 0.22, P([(v, S(SB, 10, NAVY)), ("   " + pc, S("reg", 8.5, MUT))], a="r"), wrap=False)
hl(s, xr, CR, 6.14, RUL, 0.5)
text(s, xr, 6.2, 3.8, 0.4, P("투자 10.0 = 성장 투자 4.6 + M&A 3.0 + 유지 투자 2.4 (조 원)", S("reg", 7.5, MUT), lsp=10))
src(s, [("주", "2026–2030년 누적, 조 원. 자산 매각 = 레저 1.1 + 건설 비핵심 부동산 0.8 + 금융 지분 0.5. 차입 확대 후 순차입금/EBITDA 상한 2.8배."),
        ("출처", "청람홀딩스 재무·자본배분실 5개년 자금 계획")])

# ════════════════════════════════════════════════════════════════════
# 14 M&A 파이프라인
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — M&A 파이프라인] 왼쪽은 단계별 건수(막대 길이 ∝ 건수, 48건 = 3.3in), 오른쪽은 네이티브 표 + 하비볼(0~4). "
            "프로젝트명은 코드네임으로만 쓴다. 우선 협상 합계 행은 M&A 한도와 비교한다.")
kick(s, "II", "재편  —  M&A 파이프라인")
title(s, "M&A 후보 48건을 실사 5건으로 좁혔고, 우선 협상 4건의 기업가치 합계 3.0조 원은 5년 M&A 한도와 같다")
text(s, ML, 2.24, 4.6, 0.2, P("후보 압축  ·  2026년 11월 기준", LBL()), wrap=False)
hl(s, ML, ML + span(5) - 0.2, 2.5, NAVY, 0.75)
fun = [("48", "롱리스트", "4개 성장 축의 인접 사업, 기업가치 2조 원 이하"), ("16", "숏리스트", "전략 적합도 3 이상, 5년 안에 ROIC 9% 이상 가능"),
       ("5", "실사", "재무·법률·기술 실사 진행 중"), ("4", "우선 협상", "기업가치 합계 3.0조 원 — M&A 한도와 일치")]
for i, (n, stg, crit) in enumerate(fun):
    y = 2.64 + i * 0.94
    last = i == 3
    text(s, ML, y - 0.04, 1.05, 0.55, P(n, S(SB, 30, BLUE if last else NAVY, spc=-0.5)), wrap=False)
    text(s, ML + 1.15, y + 0.02, 3.6, 0.24, P(stg, S("semi", 10.5, NAVY)), wrap=False)
    text(s, ML + 1.15, y + 0.28, 3.6, 0.22, P(crit, S("reg", 8.5, MUT)), wrap=False)
    box(s, ML + 1.15, y + 0.6, int(n) / 48 * 3.3, 0.07, fill=BLUE if last else NAVY)
    if i < 3:
        hl(s, ML, ML + span(5) - 0.2, y + 0.86, RUL, 0.5)
cw = [1.15, 1.75, 1.3, 0.95, 0.95, 0.92]
rh = [0.42, 0.5, 0.5, 0.5, 0.5, 0.44, 0.5]
TX = cx(5)
tb = Table(s, TX, 2.24, cw, rh)
for c, t_ in enumerate(["프로젝트", "사업 분야", "편입 계열사", "기업가치\n조 원", "전략 적합도", "목표 종결"]):
    tb.cell(0, c, P(t_, S("semi", 8.5, NAVY), a="r" if c == 3 else ("c" if c == 4 else "l"), ls=1.05), anchor="b")
tb.hline(0, NAVY, 0.75)
deals = [("오리온", "배터리 리사이클링", "에너지솔루션", "1.2", 4, "2027.03"), ("베가", "바이오 CDMO 설비", "바이오", "0.7", 3, "2027.06"),
         ("아틀라스", "콜드체인 물류", "로지스", "0.6", 3, "2027.09"), ("리라", "산업 AI 소프트웨어", "디지털", "0.5", 4, "2027.12")]
for i, (pj, sec, to, ev, hv, dt) in enumerate(deals):
    r = i + 1
    tb.cell(r, 0, P(pj, S(SB, 10.5, NAVY)))
    tb.cell(r, 1, P(sec, S("reg", 9.5, NAVY)))
    tb.cell(r, 2, P(to, S("reg", 9.5, NAVY)))
    tb.cell(r, 3, P(ev, S("semi", 10.5, NAVY), a="r"))
    tb.cell(r, 5, P(dt, S("reg", 9.5, NAVY)))
    tb.hline(r, GRID if i < 3 else NAVY, 0.5 if i < 3 else 0.75)
tb.cell(5, 0, P("우선 협상 4건", S("semi", 9.5, NAVY)))
tb.cell(5, 2, P("M&A 한도 3.0", S("reg", 8.5, MUT), a="r"))
tb.cell(5, 3, P("3.0", S(SB, 12, BLUE), a="r"))
tb.cell(5, 5, P("한도 이내", S("semi", 8.5, BLUE)))
for c in range(6):
    tb.fill(5, c, SURF)
tb.hline(5, RUL, 0.5)
for c, v in enumerate(("카펠라", "전해액 첨가제", "에너지솔루션", "0.5", None, "예비 · 대안")):
    if v:
        tb.cell(6, c, P(v, S("reg" if c else "semi", 9.5, MUT), a="r" if c == 3 else "l"))
tb.finalize()
for i, hv in enumerate([4, 3, 3, 4, None, 2]):
    if hv is None:
        continue
    x_, y_, w_, h_ = tb.cell_xy(i + 1, 4)
    harvey(s, x_ + w_ / 2, y_ + h_ / 2, 0.2, hv, MUT if i == 5 else NAVY)
ly = 2.24 + sum(rh) + 0.18
text(s, TX, ly, 1.2, 0.2, P("전략 적합도", S("semi", 7.5, MUT)), wrap=False)
for k, nm in enumerate(("없음", "낮음", "보통", "높음", "최고")):
    harvey(s, TX + 1.05 + k * 0.82, ly + 0.1, 0.15, k, NAVY)
    text(s, TX + 1.18 + k * 0.82, ly + 0.01, 0.6, 0.2, P(nm, S("reg", 7.5, MUT)), wrap=False)
text(s, TX, ly + 0.36, span(7), 0.4, P("4건은 모두 성장·육성 수평선(H2·H3)과 핵심 로지스의 병목을 메운다. 카펠라는 오리온 협상이 결렬될 때만 진행한다.",
                                        S("reg", 9, NAVY), lsp=13))
src(s, [("주", "기업가치(EV)는 실사 전 추정 중간값. 전략 적합도는 시너지·통합 난이도·ROIC 기여를 0~4로 평가."),
        ("출처", "청람홀딩스 포트폴리오전략실 M&A 데이터룸")])

# ════════════════════════════════════════════════════════════════════
# 15 간지 III
# ════════════════════════════════════════════════════════════════════
divider("III", "실행", "어떻게 굴리는가", "이사회가 자본 배분을 직접 관리하고, 분기마다 계열사 ROIC를 점검한다.",
        [("16", "실행 로드맵"), ("17", "거버넌스 체계"), ("18", "이사회 KPI"), ("19", "회장 메시지"), ("20", "의결 요청 의안")], 5.6,
        notes="[03 간지 — 네이비] 세 번째 장 간지. 링이 바깥으로 갈수록 장이 진행된다(I 2.4in → II 4.0in → III 5.6in). "
              "페이지 목록은 실제 쪽 번호와 맞춘다.")

# ════════════════════════════════════════════════════════════════════
# 16 실행 로드맵 (간트)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 실행 로드맵] 반기 10칸(0.873in) 간트. 막대 x = 4.0 + 시작반기×0.873. "
            "임계 경로만 파란색, 나머지는 회청색. 분기 리뷰는 반복 눈금으로, 보고 시점은 파란 점선으로 표시한다. 하단 마일스톤 3개는 KPI 장과 같은 수치를 쓴다.")
kick(s, "III", "실행  —  로드맵")
title(s, "2027년 상반기까지 매각과 조직 정비를 끝내고, 2028년에 그룹 ROIC가 자본비용을 넘어서게 한다")
TX0, HW = 4.0, (CR - 4.0) / 10
hx = lambda hidx: TX0 + hidx * HW
for (a, b, nm) in ((0, 3, "정비"), (3, 6, "전환"), (6, 10, "확장")):
    line(s, hx(a) + 0.03, 2.38, hx(b) - 0.03, 2.38, NAVY, 1.5)
    text(s, hx(a) + 0.03, 2.17, 2.0, 0.18, P(nm, LBL(NAVY, 7.5)), wrap=False)
for yi in range(5):
    text(s, hx(yi * 2), 2.46, 2 * HW, 0.26, P(str(2026 + yi), S(SB, 11, NAVY), a="c"), wrap=False)
    for hh in range(2):
        text(s, hx(yi * 2 + hh), 2.72, HW, 0.16, P("상" if hh == 0 else "하", S("reg", 7, MUT), a="c"), wrap=False)
RY0, RH_ = 2.98, 0.32
for yi in range(6):
    line(s, hx(yi * 2), 2.46, hx(yi * 2), RY0 + 10 * RH_, GRID if 0 < yi < 5 else RUL, 0.5)
hl(s, ML, CR, RY0 - 0.04, NAVY, 0.75)
text(s, ML, 2.72, 1.2, 0.16, P("워크스트림", LBL(MUT, 6.5)), wrap=False)
text(s, ML + 1.3, 2.72, 1.2, 0.16, P("과제", LBL(MUT, 6.5)), wrap=False)
gantt = [("포트폴리오", "레저 매각 (지분 100%)", 1, 2, True), ("", "건설 비핵심 부동산 매각", 1, 3, False), ("", "리테일 점포 38곳 정리", 1, 3, False),
         ("성장 투자", "에너지솔루션 양극재 2단계 증설", 1, 5, True), ("", "바이오 2공장 (2028 상반기 게이트)", 2, 7, False),
         ("M&A", "오리온 인수 · 통합", 1, 3, True), ("", "베가 · 아틀라스 · 리라 인수", 2, 5, False),
         ("거버넌스", "투자심의위원회 출범 · 운영", 2, 9, False), ("", "ROIC 연동 보상 도입", 2, 9, False), ("", "분기 포트폴리오 리뷰", 2, 9, None)]
for i, (ws, act, a, b, crit) in enumerate(gantt):
    y = RY0 + i * RH_
    if ws:
        text(s, ML, y + 0.06, 1.3, 0.2, P(ws, S("semi", 9, NAVY)), wrap=False)
        if i:
            hl(s, ML, CR, y, RUL, 0.5)
    text(s, ML + 1.3, y + 0.065, 2.1, 0.2, P(act, S("reg", 8.5, NAVY)), wrap=False)
    if crit is None:
        for q in range(16):
            box(s, hx(a) + q * HW / 2 + HW / 4 - 0.035, y + RH_ / 2 - 0.035, 0.07, 0.07, fill=NAVY)
    else:
        box(s, hx(a) + 0.04, y + RH_ / 2 - 0.06, (b - a + 1) * HW - 0.08, 0.12, fill=BLUE if crit else SLATE)
x4 = hx(4)
box(s, x4 - 0.07, RY0 + 4 * RH_ + RH_ / 2 - 0.07, 0.14, 0.14, fill=WHITE, line=NAVY, lw=1.0, shape="diamond")
box(s, hx(3) - 0.07, RY0 + 0 * RH_ + RH_ / 2 - 0.07, 0.14, 0.14, fill=NAVY, shape="diamond")
box(s, hx(2) + HW / 2 - 0.07, RY0 + 5 * RH_ + RH_ / 2 - 0.07, 0.14, 0.14, fill=NAVY, shape="diamond")
xt = hx(1) + HW * 0.94
line(s, xt, 2.9, xt, RY0 + 10 * RH_, BLUE, 0.75, dash="dash")
text(s, xt - 1.8, RY0 + 9 * RH_ + 0.08, 1.74, 0.16, P("보고 시점 2026.12", S("semi", 7, BLUE), a="r"), wrap=False)
hl(s, ML, CR, RY0 + 10 * RH_, NAVY, 0.75)
ms = [(hx(3), "2027.06", "레저 매각 종결 · 1.1조 원 회수", "l"), (hx(6), "2028.12", "ROIC 7.6% — 자본비용 상회", "l"),
      (hx(10), "2030.12", "ROIC 9.0% · 매출 35.0조 원", "r")]
for x, dt, t_, al in ms:
    box(s, x - 0.07, 6.33, 0.14, 0.14, fill=BLUE if dt == "2028.12" else NAVY, shape="diamond")
    bx = x + 0.12 if al == "l" else x - 2.32
    text(s, bx, 6.26, 2.2, 0.2, P(dt, S(face("ptserif", 700), 9, BLUE if dt == "2028.12" else NAVY), a=al), wrap=False)
    text(s, bx, 6.46, 2.2, 0.2, P(t_, S("reg", 8, NAVY), a=al), wrap=False)
text(s, ML, 6.3, 3.2, 0.2, P("핵심 마일스톤", LBL(MUT, 7)), wrap=False)
text(s, ML, 6.58, 6.0, 0.2, P([("■ ", S("reg", 8, BLUE)), ("임계 경로   ", S("reg", 7.5, MUT)), ("■ ", S("reg", 8, SLATE)),
                                ("일반 과제   ", S("reg", 7.5, MUT)), ("◆ ", S("reg", 8, NAVY)), ("종결 · 게이트   ", S("reg", 7.5, MUT)),
                                ("▪ ", S("reg", 8, NAVY)), ("분기 리뷰", S("reg", 7.5, MUT))]), wrap=False)
src(s, [("주", "반기 단위. 2028.12 ROIC 목표는 2027년 중간 목표 7.0%와 2030년 목표 9.0% 사이의 계획 경로."),
        ("출처", "청람홀딩스 포트폴리오전략실 실행 계획 v1.0")])

# ════════════════════════════════════════════════════════════════════
# 17 거버넌스 체계 (조직도)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 거버넌스 체계] 3단 조직도(이사회·위원회 / 대표이사·지주 3실 / 계열사 7)와 하단 투자 승인 권한 눈금. "
            "직각 박스, 0.75pt 연결선, 신설 조직만 파란 1.5pt 테두리와 '신설' 태그. 계열사 상단 3pt 띠 색은 역할 색이다.")
kick(s, "III", "실행  —  거버넌스")
title(s, "이사회 산하에 투자심의위원회를 신설해 500억 원 이상 투자를 모두 심의하고, 지주는 자본 배분에만 집중한다")
box(s, ML, 2.3, 2.6, 0.66, fill=NAVY, paras=[P("이사회", S(SB, 13, WHITE)), P("9인 · 사외이사 6인", S("reg", 8, SLATE))], anchor="m", inset=0.14)
cmt = [("투자심의위원회", "500억 원 이상 투자 심의", True), ("감사위원회", "회계·내부통제", False),
       ("보상위원회", "ROIC 연동 보상 설계", False), ("ESG · 리스크위원회", "포트폴리오 리스크 한도", False)]
for i, (nm, ds, new) in enumerate(cmt):
    x = 3.75 + i * 2.27
    box(s, x, 2.3, 2.08, 0.66, fill=WHITE, line=BLUE if new else RUL, lw=1.5 if new else 0.75,
        paras=[P(nm, S("semi", 9.5, NAVY)), P(ds, S("reg", 8, MUT))], anchor="m", inset=0.12)
    if new:
        box(s, x + 2.08 - 0.5, 2.2, 0.42, 0.19, fill=BLUE, paras=P("신설", S("semi", 7, WHITE), a="c"), anchor="m", inset=0.02, inset_tb=0)
    line(s, x - (0.55 if i == 0 else 0.19), 2.63, x, 2.63, NAVY, 0.75)
line(s, ML + 1.3, 2.96, ML + 1.3, 3.42, NAVY, 0.75)
box(s, ML, 3.42, 2.6, 0.66, fill=WHITE, line=NAVY, lw=1.25, paras=[P("지주 대표이사", S(SB, 12, NAVY)), P("자본 배분 최종 책임", S("reg", 8, MUT))], anchor="m", inset=0.14)
offs = [("포트폴리오전략실", "역할 배정 · 분기 리뷰 · M&A"), ("재무 · 자본배분실", "5개년 재원 12.6조 원 관리"), ("인재 · 성과실", "계열사 대표 평가 · 보상 연동")]
ow = (CR - 3.75 - 2 * 0.19) / 3
for i, (nm, ds) in enumerate(offs):
    x = 3.75 + i * (ow + 0.19)
    box(s, x, 3.42, ow, 0.66, fill=SURF, paras=[P(nm, S("semi", 9.5, NAVY)), P(ds, S("reg", 8, MUT))], anchor="m", inset=0.12)
    line(s, x - (0.55 if i == 0 else 0.19), 3.75, x, 3.75, NAVY, 0.75)
aw, ag = (CW - 6 * 0.12) / 7, 0.12
affs = [("핵심", NAVY, "케미칼", "10.2 → 11.0"), ("핵심", NAVY, "로지스", "8.6 → 9.0"), ("성장", BLUE, "에너지솔루션", "4.5 → 9.0"),
        ("성장", BLUE, "디지털", "13.4 → 13.4"), ("육성", SKY, "바이오", "2.0 → 6.0"), ("개선", SLATE, "리테일", "5.0 → 7.5"), ("개선", SLATE, "건설", "3.2 → 6.0")]
BY = 4.5
line(s, ML + 1.3, 4.08, ML + 1.3, BY, NAVY, 0.75)
line(s, ML + aw / 2, BY, ML + 6 * (aw + ag) + aw / 2, BY, NAVY, 0.75)
for i, (rl, rc, nm, ro) in enumerate(affs):
    x = ML + i * (aw + ag)
    line(s, x + aw / 2, BY, x + aw / 2, 4.68, NAVY, 0.75)
    box(s, x, 4.68, aw, 0.82, fill=SURF)
    box(s, x, 4.68, aw, 0.04, fill=rc)
    text(s, x + 0.1, 4.8, aw - 0.15, 0.16, P(rl, LBL(BLUE if rc == BLUE else MUT, 6.5)), wrap=False)
    text(s, x + 0.1, 4.98, aw - 0.15, 0.24, P(nm, S("semi", 10, NAVY)), wrap=False)
    text(s, x + 0.1, 5.24, aw - 0.15, 0.2, P([("ROIC ", S("reg", 7.5, MUT)), (ro, S("med", 8, NAVY))]), wrap=False)
text(s, ML, 5.76, 6.0, 0.18, P("투자 승인 권한  ·  건당 투자액 기준", LBL()), wrap=False)
seg = [(ML, 4.65, SLATE, "500억 원 미만", "계열사 이사회 승인 · 지주 사후 보고"),
       (4.65, 8.7, BLUE, "500억 – 3,000억 원", "투자심의위원회 심의 → 대표이사 승인"),
       (8.7, CR, NAVY, "3,000억 원 이상", "투자심의위원회 심의 → 이사회 의결")]
for x1, x2, c, a, b in seg:
    box(s, x1, 6.04, x2 - x1 - 0.04, 0.08, fill=c)
    text(s, x1, 6.2, x2 - x1 - 0.1, 0.22, P(a, S("semi", 9.5, BLUE if c == BLUE else NAVY)), wrap=False)
    text(s, x1, 6.44, x2 - x1 - 0.1, 0.2, P(b, S("reg", 8.5, MUT)), wrap=False)
src(s, [("주", "계열사 ROIC는 2025 실적 → 2030E 목표(%). 투자심의위원회는 사외이사 3인 포함 5인, 2027년 1월 출범."),
        ("출처", "청람홀딩스 이사회 규정 개정안(제3호 의안)")])

# ════════════════════════════════════════════════════════════════════
# 18 이사회 KPI 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — KPI 표] 네이티브 표 7행. 2030 목표 열은 상단 2pt 파란 테두리 + 음영으로 강조한다. "
            "같은 지표가 다른 장에 나오면 값이 같아야 한다(ROIC 6.2/9.0, 경제적 이익 −2,180/+3,840억, 매출 23.0/35.0). 보상 연동 비중 합은 100%.")
kick(s, "III", "실행  —  이사회 KPI")
title(s, "이사회는 일곱 개 지표로 진척을 본다 — 2027년에 중간 점검하고, 2030년 ROIC 9.0%와 경제적 이익 +3,840억 원을 목표로 한다")
cw = [2.05, 3.25, 1.15, 1.15, 1.3, 1.0, 2.233]
rh = [0.46] + [0.47] * 7
tb = Table(s, ML, 2.25, cw, rh)
for c, t_ in enumerate(["지표", "정의", "2025 실적", "2027 중간", "2030 목표", "보상 연동", "책임 조직"]):
    tb.cell(0, c, P(t_, S("semi", 8.5, BLUE if c == 4 else NAVY), a="r" if 2 <= c <= 5 else "l"), anchor="b")
tb.hline(0, NAVY, 0.75)
kpi = [("ROIC", "세후 영업이익 ÷ 연평균 투하자본", "6.2%", "7.0%", "9.0%", "30%", "재무 · 자본배분실"),
       ("경제적 이익", "(ROIC − WACC 7.4%) × 투하자본", "−2,180억", "−820억", "+3,840억", "20%", "지주 대표이사"),
       ("매출", "연결 기준", "23.0조", "27.2조", "35.0조", "10%", "계열사 대표이사"),
       ("성장·육성 매출 비중", "성장·육성 3개사 매출 ÷ 그룹 매출", "24%", "31%", "43%", "15%", "포트폴리오전략실"),
       ("순차입금 / EBITDA", "연결 기준, 상한 2.8배", "2.1배", "2.6배", "2.2배", "—", "재무 · 자본배분실"),
       ("자산 매각 회수", "매각 대금 누적", "—", "2.4조", "2.4조", "10%", "포트폴리오전략실"),
       ("주주환원", "배당 + 자사주 매입, 2026년부터 누적", "—", "0.6조", "1.8조", "15%", "이사회")]
for i, rw in enumerate(kpi):
    r = i + 1
    tb.cell(r, 0, P(rw[0], S("semi", 10.5, NAVY)))
    tb.cell(r, 1, P(rw[1], S("reg", 9, MUT)))
    tb.cell(r, 2, P(rw[2], S("reg", 10.5, MUT), a="r"))
    tb.cell(r, 3, P(rw[3], S("reg", 10.5, NAVY), a="r"))
    tb.cell(r, 4, P(rw[4], S(SB, 11.5, BLUE if i < 2 else NAVY), a="r"), mr=0.14)
    tb.cell(r, 5, P(rw[5], S("reg", 10, NAVY), a="r"))
    tb.cell(r, 6, P(rw[6], S("reg", 9, NAVY)), ml=0.3)
    tb.hline(r, GRID if i < 6 else NAVY, 0.5 if i < 6 else 0.75)
for r in range(8):
    tb.fill(r, 4, SURF)
tb.border(0, 4, "T", BLUE, 2.0)
tb.finalize()
text(s, ML, 6.18, 9.0, 0.2, P([("중간 점검 규칙  ", S("semi", 8.5, NAVY)),
                                ("2027년 ROIC가 7.0%에 못 미치면 투자심의위원회가 미집행 성장 투자를 재심의한다. 보상 연동 비중 합계 100%.", S("reg", 8.5, MUT))]), wrap=False)
src(s, [("주", "2027 중간 목표는 계획 경로 기준. 순차입금/EBITDA는 보상에 연동하지 않고 상한으로만 관리."),
        ("출처", "청람홀딩스 포트폴리오전략실 · 인재·성과실")])

# ════════════════════════════════════════════════════════════════════
# 19 회장 메시지 (인용)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FREE, notes="[05 여백 · 임팩트 — 인용] 밝은 표면(#F1F4F9) 위에 세리프 인용 한 개. 따옴표는 Source Serif 4 Light 260pt 파란색, 본문은 PT Serif·Noto Serif KR 28pt. "
            "인용은 3줄 이하, 출처는 이름·직함·자리만. 우하단 아크는 작은 서명처럼 남긴다.")
bg(s, SURF)
horizon(s, 0.8, 4.4, 0.4, RUL, [(3.2, BLUE, 1.5, None)])
kick(s, "III", "실행  —  회장 메시지")
text(s, 0.72, 1.32 - KT * 260 / 72, 2.0, 2.4, P("“", S(DL, 260, BLUE), ls=1.0), wrap=False)
text(s, cx(1) + 0.2, 2.45, 9.2, 2.2, P("지난 10년 동안 우리가 키운 것은 매출이었다.\n앞으로 5년 동안 키울 것은\n자본 1원이 남기는 가치다.",
                                     S(SR, 30, NAVY, spc=-0.6), lsp=44))
line(s, cx(1) + 0.2, 4.95, cx(1) + 0.8, 4.95, NAVY, 0.75)
text(s, cx(1) + 0.2, 5.08, 6.0, 0.28, P("윤재혁", S(SB, 12, NAVY)), wrap=False)
text(s, cx(1) + 0.2, 5.38, 6.0, 0.2, P("청람홀딩스 대표이사 회장  ·  2026년 11월 그룹 경영전략회의", S("reg", 9, MUT)), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 20 의결 요청 의안
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BODY, notes="[04 본문 · 액션 타이틀 — 의결 요청] 의안 번호(제N호)·의안명·요지·핵심 수치·결의 방식을 한 행에 둔다. 의안은 3건 이하. "
            "근거 쪽 번호를 반드시 달고, 하단 다음 일정은 의결일(파란 점)부터 시작한다.")
kick(s, "III", "실행  —  의결 요청")
title(s, "이사회에 의안 3건의 승인을 요청한다 — 레저 매각, 5개년 자본 배분 12.6조 원, 투자심의위원회 신설")
res = [("제1호", "청람레저 지분 100% 매각 추진", "매각 하한 1.1조 원(EV/EBITDA 9.5배). 2027년 6월 종결을 목표로 하고, 대금은 성장 투자 재원으로 넣는다.",
        "1.1조 원", "회수 하한", "보통결의", "근거 p.09 · 10", NAVY),
       ("제2호", "2026–2030 자본 배분 계획과 투자 한도", "가용 재원 12.6조 원 중 투자 10.0조 원(성장·육성 70%), 주주환원 1.8조 원, 재무 완충 0.8조 원. 순차입금/EBITDA 상한 2.8배.",
        "12.6조 원", "5개년 재원", "보통결의", "근거 p.13 · 18", BLUE),
       ("제3호", "투자심의위원회 신설과 위임 규정 개정", "사외이사 3인 포함 5인. 500억–3,000억 원 투자를 심의하고, 3,000억 원 이상은 이사회에 올린다. 2027년 1월 출범.",
        "5인", "위원 구성", "특별결의", "근거 p.17", NAVY)]
for i, (no, nm, body, fig, figc, how, ref, fc) in enumerate(res):
    y = 2.24 + i * 1.18
    text(s, ML, y + 0.02, 1.3, 0.4, P(no, S(SB, 20, NAVY, spc=-0.3)), wrap=False)
    text(s, ML, y + 0.46, 1.3, 0.18, P("의안", LBL(MUT, 7)), wrap=False)
    text(s, cx(1) + 0.4, y + 0.02, 6.6, 0.32, P(nm, S(SB, 14.5, NAVY, spc=-0.2)), wrap=False)
    text(s, cx(1) + 0.4, y + 0.4, 6.3, 0.62, P(body, S("reg", 9.5, MUT), lsp=14))
    text(s, cx(8) + 0.1, y, 2.0, 0.42, P(fig, S(SB, 19, fc, spc=-0.3)), wrap=False)
    text(s, cx(8) + 0.1, y + 0.46, 2.0, 0.18, P(figc, S("reg", 8, MUT)), wrap=False)
    box(s, cx(10) + 0.25, y + 0.05, 0.95, 0.24, fill=None, line=NAVY, lw=0.75, paras=P("의결 요청", S("semi", 8, NAVY), a="c"), anchor="m", inset=0.02, inset_tb=0)
    text(s, cx(10) + 0.25, y + 0.38, 1.8, 0.2, P(how, S("med", 8.5, NAVY)), wrap=False)
    text(s, cx(10) + 0.25, y + 0.58, 1.8, 0.2, P(ref, S("reg", 8, MUT)), wrap=False)
    hl(s, ML, CR, y + 1.1, RUL if i < 2 else NAVY, 0.5 if i < 2 else 0.75)
text(s, ML, 5.92, 3.0, 0.18, P("다음 일정", LBL()), wrap=False)
hl(s, ML, CR, 6.32, NAVY, 0.75)
nxt = [("2026.12.10", "이사회 의결"), ("2027.01", "투자심의위원회 출범"), ("2027.03", "1분기 포트폴리오 리뷰"),
       ("2027.06", "레저 매각 종결"), ("2027.12", "중간 점검 보고")]
for i, (dt, ev) in enumerate(nxt):
    x = ML + 0.07 + i * (CW - 0.14) / 4
    dot(s, x, 6.32, 0.14 if i == 0 else 0.11, BLUE if i == 0 else WHITE, None if i == 0 else NAVY, 1.0)
    al = "r" if i == 4 else "l"
    bx = x - 2.4 + 0.07 if i == 4 else x - 0.07
    text(s, bx, 6.44, 2.4, 0.2, P(dt, S(face("ptserif", 700), 9, BLUE if i == 0 else NAVY), a=al), wrap=False)
    text(s, bx, 6.64, 2.4, 0.2, P(ev, S("reg", 8.5, MUT), a=al), wrap=False)

# ════════════════════════════════════════════════════════════════════
# 21 마무리
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 네이비 — 마무리] 표지 레이아웃을 재사용한다. 2030은 흰색 Source Serif 4 Light 230pt, 링 세 개를 모두 실선으로 닫아 표지와 짝을 이룬다. "
            "제목 자리에 다음 보고 일정을, 부제 자리에 수치 기준일 고지를 둔다.")
horizon(s, 0.8, 7.0, 0.4, N_HAIR, [(2.7, SLATE, 1.0, None), (4.7, BLUE, 2.75, None), (6.7, SLATE, 1.0, None)])
for r, phi, d, f, ln in ((4.7, 24, 0.2, BLUE, None), (4.7, 52, 0.14, BLUE, None), (2.7, 40, 0.12, WHITE, None), (6.7, 30, 0.14, SKY, None)):
    x, y = ring_pt(r, phi)
    dot(s, x, y, d, f, ln)
text(s, 0.42, 1.25 - KT * 230 / 72, 8.0, 3.2, P("2030", S(DL, 230, WHITE, spc=-4), ls=1.0), wrap=False)
tt = s.shapes.title
tt.left, tt.top, tt.width, tt.height = E(ML), E(3.8), E(6.6), E(1.0)
p = P("다음 보고는 2027년 3월,\n첫 분기 포트폴리오 리뷰다", S(SB, 26, WHITE, spc=-0.5), lsp=34)
fill_tf(tt.text_frame, p)
_check_fit(p, 6.6, 1.0, label="closing title")
ph = s.placeholders[1]
ph.left, ph.top, ph.width, ph.height = E(ML), E(4.95), E(5.6), E(0.5)
p = P("이 문서의 수치는 2026년 11월 28일 기준이며, 외부 배포와 복제를 금한다.", S("reg", 11, SLATE), ls=1.35)
fill_tf(ph.text_frame, p)
_check_fit(p, 5.6, 0.5, label="closing sub")
hl(s, ML, 5.3, 5.92, N_RULE, 0.75)
for i, (k, v) in enumerate((("CONTACT", "포트폴리오전략실\nstrategy@cheongram.example"), ("DOC NO.", "CRH-BD-2026-11\nv1.0 · 2026.12.10"),
                            ("CLASSIFICATION", "대외비\n배포 9부 · 번호 관리"))):
    text(s, ML + i * 1.6, 6.04, 1.55, 0.18, P(k, LBL(SLATE, 6.5)), wrap=False)
    text(s, ML + i * 1.6, 6.25, 1.6, 0.42, P(v, S("reg", 8.5, WHITE), ls=1.25), wrap=False)

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover", "agenda", "executive-summary", "section-divider-navy", "big-number", "small-multiples-line",
         "hero-economic-profit", "section-divider-light", "portfolio-matrix", "role-capital-table", "horizon-orbit",
         "mix-shift-stacked", "capital-waterfall-donut", "ma-funnel-pipeline", "section-divider-navy-2", "roadmap-gantt",
         "governance-org", "board-kpi-table", "quote", "board-resolutions", "closing"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
if not os.path.exists(os.path.join(HERE, "_preview.json")):
    json.dump([1, 11, 7, 5, 13, 15], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warns={len(WARN)}")
