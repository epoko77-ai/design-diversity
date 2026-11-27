# -*- coding: utf-8 -*-
"""ppt-mckinsey-ghost-deck — renewal v5 네이티브 템플릿 (20장).
장르: 고스트 덱 — 데이터를 모으기 전에 결론(지배 메시지)·스토리라인·가설을 먼저 세우는 문제 해결 초안 덱.
시나리오: 가상 소비재 기업 '하람생활'의 2029년 매출 1조 원 성장 전략, 1차 스티어링 커미티 배포본 v0.3.
실행: python3 build.py → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_PATTERN
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 틴트/셰이드) ─────────────────
INK, SLT, MID, LGR, NAV, WHT = "1A1A1A", "3D4350", "7A828F", "C9CDD3", "1F3A5F", "FFFFFF"
G60, G30 = "DFE1E5", "EFF0F2"            # 라이트 그레이 틴트 60% / 30%
NAV40, NAV80, NAVD = "A5B0BF", "4C617F", "162942"   # 네이비 틴트 40% / 80%, 셰이드 70%

THEME = {
    "name": "MBB Ghost Deck",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": SLT, "lt2": G30, "accent1": NAV, "accent2": SLT,
               "accent3": MID, "accent4": LGR, "accent5": NAV40, "accent6": NAVD,
               "hlink": NAV, "folHlink": MID},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 그리드: 12열, 좌우 0.6in, 거터 0.2in ──────────────────────────────
ML, CW = 0.6, 12.133
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("semi", 24, INK, spc=-0.5)
T_KICK = S("mono", 7.5, MID, spc=1.0)
T_LBL = S("mono", 7, MID, spc=0.8)
T_SRC = S("reg", 7.5, MID)
T_SRCB = S("semi", 7.5, SLT)
N = lambda v: f"{v:,.0f}"

D = Deck(THEME)
D.prs.core_properties.title = "MBB 고스트 덱 — 스토리라인·가설 설계 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "01 표지 · 고스트", 1: "04 고스트 장표", 2: "03 간지 · 네이비 필드",
                5: "02 본문 · 액션 타이틀", 6: "05 여백 · 임팩트"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ── 로컬 헬퍼 (kit 제안 후보) ─────────────────────────────────────────
def hatch(s, x, y, w, h, color, gap=0.1, lw=0.5, oval=False, name=None):
    """45° 헤어라인 빗금 — 여러 선분을 한 자유형 도형(moveTo 하위 경로)으로. oval=True면 원 안으로 클리핑."""
    segs = []
    d = gap * math.sqrt(2)
    c = x + y + d / 2
    a, b, r = x + w / 2, y + h / 2, w / 2
    while c < x + w + y + h:
        if not oval:
            xa, xb = max(x, c - (y + h)), min(x + w, c - y)
        else:
            k = a + c - b
            disc = k * k - 2 * (a * a + (c - b) ** 2 - r * r)
            if disc <= 0:
                c += d
                continue
            xa, xb = (k - math.sqrt(disc)) / 2, (k + math.sqrt(disc)) / 2
        if xb - xa > 0.012:
            segs.append(((xa, c - xa), (xb, c - xb)))
        c += d
    if not segs:
        return None
    (p0, p1) = segs[0]
    fb = s.shapes.build_freeform(E(p0[0]), E(p0[1]), scale=1.0)
    fb.add_line_segments([(E(p1[0]), E(p1[1]))], close=False)
    for q0, q1 in segs[1:]:
        fb.move_to(E(q0[0]), E(q0[1]))
        fb.add_line_segments([(E(q1[0]), E(q1[1]))], close=False)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = Pt(lw)
    sh.name = name or "hatch"
    return sh


def ghost(s, x, y, w, h, color=MID, hcol=None, lw=0.75, gap=0.1, hlw=0.5, oval=False, white=True, name=None):
    """시그니처 '고스트 프레임' — 흰 바탕 + 45° 빗금 + 점선 외곽선. 데이터가 오기 전 자리."""
    if white:
        box(s, x, y, w, h, fill=WHT, shape="oval" if oval else "rect")
    hatch(s, x, y, w, h, hcol or color, gap=gap, lw=hlw, oval=oval)
    return box(s, x, y, w, h, line=color, lw=lw, dash="dash", shape="oval" if oval else "rect", name=name)


def outline_text(tb, color, w=1.5, dash="dash"):
    """텍스트를 점선 외곽선(채움 없음)으로 — rPr 자식 순서 ln → noFill → latin/ea/cs."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        for t in ("a:ln", "a:solidFill", "a:noFill"):
            for el in rPr.findall(qn(t)):
                rPr.remove(el)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(Pt(w))))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        if dash:
            etree.SubElement(ln, qn("a:prstDash")).set("val", dash)
        rPr.insert(0, ln)
        rPr.insert(1, etree.Element(qn("a:noFill")))


def pat(fmt, fore, back=WHT, line=None, lw=0.75, dash=None, prst=MSO_PATTERN.LIGHT_UPWARD_DIAGONAL):
    """차트 계열/점 빗금 채움(네이티브 패턴 — 데이터 편집 후에도 유지)."""
    fmt.fill.patterned()
    fmt.fill.pattern = prst
    fmt.fill.fore_color.rgb = rgb(fore)
    fmt.fill.back_color.rgb = rgb(back)
    if line:
        fmt.line.color.rgb = rgb(line)
        fmt.line.width = Pt(lw)
        if dash:
            fmt.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        fmt.line.fill.background()


def glyph(s, x, y, kind, d=0.13):
    """상태 글리프: ok 채움 / part 반 채움 / wait 빗금+점선(고스트) / no 사선."""
    if kind == "ok":
        box(s, x, y, d, d, fill=INK)
    elif kind == "part":
        box(s, x, y, d, d, fill=WHT, line=INK, lw=0.75)
        box(s, x, y, d / 2, d, fill=INK)
    elif kind == "wait":
        box(s, x, y, d, d, fill=WHT)
        hatch(s, x, y, d, d, MID, gap=0.032, lw=0.5)
        box(s, x, y, d, d, line=MID, lw=0.75, dash="sysdash")
    elif kind == "no":
        box(s, x, y, d, d, fill=WHT, line=MID, lw=0.75)
        line(s, x, y + d, x + d, y, MID, 0.75)
    elif kind == "navy":
        box(s, x, y, d, d, fill=NAV)


def frame_glyph(s, x, y, w, h, kind):
    """페이지 프레임형 상태 표식(목차·스토리라인용)."""
    if kind == "ok":
        box(s, x, y, w, h, fill=INK)
    elif kind == "part":
        box(s, x, y, w, h, fill=WHT, line=INK, lw=0.75)
        box(s, x, y, w * 0.5, h, fill=INK)
    else:
        ghost(s, x, y, w, h, MID, gap=0.045, hlw=0.5)


STATUS_WORD = {"ok": "확인", "part": "초안", "wait": "고스트"}
CHIP = {"ok": ("확인", "데이터 반영"), "part": ("초안", "일부 데이터"), "wait": ("고스트", "데이터 대기"),
        "hyp": ("가설", "2027.01.12 판정")}


def chip(s, kind, y=0.24):
    name, desc = CHIP[kind]
    runs = [(name, S("semi", 7.5, INK)), ("  ·  " + desc, S("reg", 7.5, SLT))]
    w = text_fit_w([P(runs)]) + 0.42
    x, h = CR - w, 0.24
    dashed = kind in ("wait", "hyp")
    box(s, x, y, w, h, fill=WHT, line=MID if dashed else INK, lw=0.75, dash="dash" if dashed else None)
    glyph(s, x + 0.09, y + 0.065, "wait" if kind == "hyp" else kind, d=0.11)
    text(s, x + 0.27, y + 0.035, w - 0.3, 0.18, P(runs), wrap=False, check=False)


def tracker(s, sec):
    num, name = sec
    text(s, ML, 0.27, 6, 0.2, P([(num, S("mono", 7.5, NAV, spc=0.6)), ("   " + name, S("med", 8, SLT))]),
         wrap=False, check=False)


def kicker(s, label, y=1.36):
    text(s, ML, y, 9, 0.18, P(label, T_KICK), wrap=False, check=False)


def source(s, src, w=8.2):
    paras = []
    for ln_ in src.split("\n"):
        if ln_.startswith(("주:", "출처:")):
            k, v = ln_.split(":", 1)
            paras.append(P([(k + ":", T_SRCB), (v, T_SRC)], a="r", ls=1.2))
        else:
            paras.append(P(ln_, T_SRC, a="r", ls=1.2))
    text(s, CR - w, 6.86, w, 0.44, paras)


SEC = {0: ("00", "프레임"), 1: ("01", "왜 지금인가"), 2: ("02", "어디서 채우나"), 3: ("03", "무엇을 확인하나")}


def body(title, sec, kick, src=None, chip_kind=None, notes=None, layout="02 본문 · 액션 타이틀"):
    s = D.slide(layout, notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.08))
    _check_fit(P(title, T_TITLE, ls=1.08), CW, 0.9, label="title")
    tracker(s, SEC[sec])
    kicker(s, kick)
    if src:
        source(s, src)
    if chip_kind:
        chip(s, chip_kind)
    return s


def exhibit(s, x, y, num, title, unit=None, w=8):
    runs = [(f"EXHIBIT {num:02d}   ", S("mono", 7.5, NAV, spc=0.6)), (title, S("semi", 11, INK))]
    if unit:
        runs.append(("  " + unit, S("reg", 9, MID)))
    text(s, x, y, w, 0.24, P(runs), wrap=False, check=False)


def legend(s, x, y, items, size=8):
    """[(label, kind, color)] kind: solid | ghost | dashline | navyghost"""
    for label, kind, col in items:
        if kind == "solid":
            box(s, x, y + 0.03, 0.14, 0.12, fill=col)
        elif kind == "ghost":
            ghost(s, x, y + 0.03, 0.14, 0.12, col, gap=0.035, hlw=0.5, lw=0.75)
        elif kind == "dashline":
            line(s, x, y + 0.09, x + 0.2, y + 0.09, col, 1.0, dash="dash")
        st = S("reg", size, SLT)
        w = text_fit_w([P(label, st)])
        off = 0.26 if kind == "dashline" else 0.2
        text(s, x + off, y, w + 0.05, 0.18, P(label, st), wrap=False, check=False)
        x += off + w + 0.3


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def strip_ph(lo, keep=()):
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in keep:
            ph._element.getparent().remove(ph._element)


bg(D.prs.slide_master, WHT)
lo_cover = D.layouts["01 표지 · 고스트"]
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.62, 5.0, 2.85, 54, "semi", INK, spc=-2.2, ls=1.0, prompt="표지 제목\n3줄 이내")
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.62, 4.9, 0.72, 12, "reg", SLT, ls=1.4, prompt="부제 — 회사·기간·버전 / 가설·데이터 요청 수")

lo_body = D.layouts["02 본문 · 액션 타이틀"]
strip_ph(lo_body, keep=(PP_PLACEHOLDER.TITLE,))
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.TITLE)[0], ML, 0.44, CW, 0.88, 24, "semi", INK,
                  spc=-0.5, ls=1.08, anchor="b", prompt="결론을 완결된 평서문으로 쓴 액션 타이틀 (최대 2줄)")

lo_div = D.layouts["03 간지 · 네이비 필드"]
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.TITLE)[0], 8.6, 1.55, 4.13, 1.25, 30, "semi", INK,
                  spc=-1.0, ls=1.08, anchor="b", prompt="섹션 핵심 논거 (2줄)")
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.BODY)[0], 8.6, 3.05, 4.0, 1.0, 11, "reg", SLT,
                  ls=1.45, prompt="이 섹션이 증명할 것 1~2문장")

lo_gh = D.layouts["04 고스트 장표"]
style_placeholder(_ph(lo_gh, PP_PLACEHOLDER.TITLE)[0], ML, 0.44, CW, 0.88, 24, "semi", INK,
                  spc=-0.5, ls=1.08, anchor="b", prompt="가설형 액션 타이틀 — 미확정 수치는 [ ]로")
style_placeholder(_ph(lo_gh, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT)[0], 9.02, 1.9, CR - 9.02, 4.7,
                  10, "reg", SLT, ls=1.4, prompt="필요 데이터 · 판정 기준 · 담당/기한")

lo_imp = D.layouts["05 여백 · 임팩트"]
strip_ph(lo_imp)

sc = D.scratch()
DOC = "하람생활 2029 성장 전략  ·  GHOST DECK v0.3"
for lname in ("02 본문 · 액션 타이틀", "04 고스트 장표"):
    D.move_to_layout(line(sc, ML, 1.62, CR, 1.62, LGR, 0.75), lname)
for lname in ("02 본문 · 액션 타이틀", "04 고스트 장표", "05 여백 · 임팩트"):
    D.move_to_layout(D.field_box(sc.shapes, ML, 6.98, 0.35, 0.2, S("mono", 8, INK), align="l"), lname)
    D.move_to_layout(text(sc, ML + 0.42, 6.99, 4.0, 0.18, P(DOC, S("mono", 6.8, MID, spc=0.3)),
                          wrap=False, check=False), lname)
# 고스트 장표 레이아웃 — 빈 프레임(빗금 + 점선) 자체가 레이아웃 장식
GX, GY, GW, GH = ML, 1.9, 8.1, 4.7
D.move_to_layout(box(sc, GX, GY, GW, GH, fill=WHT), "04 고스트 장표")
D.move_to_layout(hatch(sc, GX, GY, GW, GH, LGR, gap=0.12, lw=0.75), "04 고스트 장표")
D.move_to_layout(box(sc, GX, GY, GW, GH, line=MID, lw=0.75, dash="dash"), "04 고스트 장표")
D.move_to_layout(box(sc, GX + 0.15, GY + 0.15, 2.2, 0.24, fill=WHT, line=MID, lw=0.75,
                     paras=P("GHOST FRAME · 데이터 도착 전", S("mono", 7, SLT, spc=0.4)), inset=0.07, inset_tb=0),
                 "04 고스트 장표")
# 간지 레이아웃 — 네이비 필드(화면 60%) + 점선 인셋 프레임 + 빗금 필드
D.move_to_layout(box(sc, 0, 0, 8.0, 7.5, fill=NAV, name="navy field"), "03 간지 · 네이비 필드")
D.move_to_layout(hatch(sc, 4.6, 0.35, 3.05, 3.1, NAV80, gap=0.12, lw=0.6), "03 간지 · 네이비 필드")
D.move_to_layout(box(sc, 0.35, 0.35, 7.3, 6.8, line=NAV40, lw=0.75, dash="dash"), "03 간지 · 네이비 필드")
D.move_to_layout(D.field_box(sc.shapes, 8.6, 6.98, 0.35, 0.2, S("mono", 8, INK), align="l"), "03 간지 · 네이비 필드")
D.move_to_layout(text(sc, 9.02, 6.99, 3.7, 0.18, P(DOC, S("mono", 6.8, MID, spc=0.3)), wrap=False, check=False),
                 "03 간지 · 네이비 필드")
# 표지 레이아웃 크롬
D.move_to_layout(text(sc, ML, 0.42, 3.4, 0.2, P([("HARAM LIVING", S("monob", 8.5, INK, spc=1.4)),
                                                 ("   /   성장전략 TF", S("mono", 8, MID, spc=0.4))]),
                      wrap=False, check=False), "01 표지 · 고스트")
D.move_to_layout(line(sc, ML, 5.62, 5.4, 5.62, INK, 0.75), "01 표지 · 고스트")


def notes(layout, rule):
    return f"[{layout}] {rule}"


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 포스터: 화면 60%를 차지하는 고스트 막대(실적 실선 → 가설 빗금 → 1조 원 네이비)
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지 · 고스트", notes=notes("레이아웃 01 표지 · 고스트",
            "제목·부제는 플레이스홀더입니다. 오른쪽 막대 9개는 덱의 핵심 수치(매출 실적 5개 + 1조 원 경로 가설 4개)를 슬라이드 하단에 붙여 그린 도형이며, 높이는 값 × 0.00069in입니다. 실적은 실선, 가설값은 빗금+점선, 목표 1개만 네이비로 두고 값 라벨의 대괄호 [ ]는 미확정 표기입니다."))
fill_tf(s.shapes.title.text_frame, P("1조 원으로\n가는 길을\n먼저 그린다", S("semi", 54, INK, spc=-2.2), ls=1.0))
fill_tf(s.placeholders[1].text_frame, [P("하람생활 2026–2029 성장 전략 · 고스트 덱 v0.3", S("reg", 12, SLT), ls=1.4),
                                       P("가설 6개 · 데이터 요청 10건 · 6주 검증 계획", S("reg", 12, MID), ls=1.4)])
text(s, ML, 1.22, 5, 0.2, P("GHOST DECK  —  STORYLINE FIRST, DATA SECOND", S("mono", 7.5, NAV, spc=1.0)),
     wrap=False, check=False)
box(s, 3.62, 0.38, 1.78, 0.26, line=MID, lw=0.75, dash="dash",
    paras=P("DRAFT · 수치는 가설값", S("mono", 7, SLT, spc=0.3), a="c"), inset=0.02, inset_tb=0)
REV = [("2021", 5310), ("2022", 5580), ("2023", 5820), ("2024", 6010), ("2025", 6240),
       ("2026H", 7020), ("2027H", 7900), ("2028H", 8890), ("2029H", 10000)]
K = 6.9 / 10000
bx0, pitch, bw = 5.95, 0.82, 0.58
line(s, 5.75, 7.5 - K * 10000, 12.5, 7.5 - K * 10000, LGR, 0.75, dash="dash")
text(s, 5.75, 7.5 - K * 10000 - 0.22, 2.4, 0.18, P("TARGET  10,000억 원", S("mono", 7, MID, spc=0.6)),
     wrap=False, check=False)
for i, (yr, v) in enumerate(REV):
    x = bx0 + i * pitch
    hgt = K * v
    top = 7.5 - hgt
    if i < 5:
        box(s, x, top, bw, hgt, fill=SLT if i == 4 else LGR)
        lab = N(v)
        vs = S("mono", 8.5, INK)
    elif i < 8:
        ghost(s, x, top, bw, hgt, MID, gap=0.11, hlw=0.6)
        lab = f"[{N(v)}]"
        vs = S("mono", 8.5, MID)
    else:
        ghost(s, x, top, bw, hgt, NAV, gap=0.11, hlw=0.75, lw=1.25)
        lab = f"[{N(v)}]"
        vs = S("monob", 9, NAV)
    if i < 8:
        text(s, x - 0.25, top - 0.42, bw + 0.5, 0.18, P(yr, S("mono", 7, MID), a="c"), wrap=False, check=False)
        text(s, x - 0.3, top - 0.25, bw + 0.6, 0.2, P(lab, vs, a="c"), wrap=False, check=False)
# 목표 막대 안 — 현 궤도(7,330)와 갭(2,670)
xl = bx0 + 8 * pitch
ytr = 7.5 - K * 7330
line(s, xl - 0.12, ytr, xl + bw + 0.12, ytr, NAV, 1.25)
box(s, xl + 0.04, (7.5 - K * 10000 + ytr) / 2 - 0.3, bw - 0.08, 0.6, fill=WHT,
    paras=[P("갭", S("semi", 8, NAV), a="c"), P("2,670", S("monob", 8.5, NAV), a="c")], inset=0, inset_tb=0.02)
box(s, xl - 1.42, ytr + 0.05, 1.3, 0.36, fill=WHT, anchor="m", inset=0.05, inset_tb=0.01, check=False,
    paras=[P("현 궤도 연 4.1%", S("mono", 6.8, NAV), a="r"), P("→ 2029년 7,330", S("mono", 6.8, NAV), a="r")])
text(s, xl - 0.05, 7.5 - K * 10000 - 0.44, bw + 0.3, 0.18, P("2029H", S("mono", 7, NAV), a="l"), wrap=False, check=False)
text(s, xl - 0.05, 7.5 - K * 10000 - 0.27, bw + 0.5, 0.2, P("[10,000]", S("monob", 9, NAV), a="l"), wrap=False, check=False)
meta = [("PREPARED BY", "하람생활 성장전략 TF"), ("DATE", "2026년 11월 30일"),
        ("VERSION", "v0.3 — 1차 스티어코 배포본"), ("CLASSIFICATION", "대외비 · 데이터 반영 전")]
for i, (k, v) in enumerate(meta):
    xx, yy = ML + (i % 2) * 2.45, 5.78 + (i // 2) * 0.58
    text(s, xx, yy, 2.3, 0.16, P(k, T_LBL), wrap=False, check=False)
    text(s, xx, yy + 0.19, 2.35, 0.24, P(v, S("reg", 9.5, INK)), check=False)

# ════════════════════════════════════════════════════════════════════
# 02 지배 메시지 — Day-1 Answer (한 문장 임팩트)
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 여백 · 임팩트", notes=notes("레이아웃 05 여백 · 임팩트 — 지배 메시지",
            "고스트 덱의 첫 장은 데이터보다 먼저 쓰는 결론(Day-1 Answer)입니다. 첫 문장은 SemiBold 잉크로 결론을, 둘째 문장은 Light 슬레이트로 조건을 씁니다. 하단 세 칸은 핵심 논거 3개와 해당 섹션 쪽 번호이며, 우상단 '가설' 칩의 판정일을 실제 일정으로 바꾸세요."))
tracker(s, SEC[0])
chip(s, "hyp")
text(s, ML, 1.12, 6, 0.2, P("DAY-1 ANSWER  —  GOVERNING THOUGHT", T_KICK), wrap=False, check=False)
box(s, ML, 1.62, 0.045, 3.12, fill=NAV)
text(s, ML + 0.42, 1.5, 11.4, 3.5, [
    P("하람생활은 2029년 매출 1조 원에\n닿을 수 있다.", S("semi", 46, INK, spc=-1.8), ls=1.05),
    P("단, 성장분의 62%를 온라인과\n동남아에서 만들어야 한다.", S("light", 46, SLT, spc=-1.8), ls=1.05, sb=8)], check=False)
line(s, ML, 5.28, CR, 5.28, INK, 0.75)
KL = [("KEY LINE 1  ·  p.06–09", "지금 궤도로는 2029년 7,330억 원에 그쳐 목표와 2,670억 원이 벌어진다"),
      ("KEY LINE 2  ·  p.10–13", "필요 성장분 3,760억 원은 다섯 레버로 채우고, 온라인·동남아가 62%를 맡는다"),
      ("KEY LINE 3  ·  p.14–19", "가설 6개를 6주 안에 데이터 10건으로 판정한다 — 12월 22일, 1월 12일 두 번에 나눠")]
for i, (k, v) in enumerate(KL):
    x = cx(i * 4)
    text(s, x, 5.42, span(4), 0.18, P(k, S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
    text(s, x, 5.68, span(4) - 0.1, 0.66, P(v, S("semi", 11.5, INK), ls=1.3))
source(s, "주: 성장분 = 2029년 목표 10,000억 − 2025년 실적 6,240억 = 3,760억 원. 62% = (온라인 1,420억 + 동남아 910억) ÷ 3,760억\n출처: 하람생활 연결 재무제표(2025), 성장전략 TF 추정 — 2026년 11월 30일 기준 가설")


# ════════════════════════════════════════════════════════════════════
# 03 스토리라인 맵 — 지배 메시지 → 핵심 논거 3 → 근거 장표 9 (미니 장표 썸네일)
# ════════════════════════════════════════════════════════════════════
def mini(s, x, y, w, h, kind, status):
    gh = status == "wait"
    box(s, x, y, w, h, fill=WHT, line=MID if gh else LGR, lw=0.75, dash="dash" if gh else None)
    box(s, x + 0.07, y + 0.07, w * 0.62, 0.028, fill=SLT if gh else INK)
    box(s, x + 0.07, y + 0.125, w * 0.38, 0.022, fill=G60)
    ax, ay, aw, ah = x + 0.1, y + 0.24, w - 0.2, h - 0.32
    base = ay + ah
    fc, lc, dd = (WHT, MID, "sysdash") if gh else (LGR, None, None)
    if gh:
        hatch(s, ax, ay, aw, ah, LGR, gap=0.05, lw=0.5)
    if kind == "col":
        vals = [0.42, 0.46, 0.5, 0.53, 0.56, 0.66, 0.76, 0.86, 1.0]
        bw_ = aw / len(vals) * 0.62
        for i, v in enumerate(vals):
            xx = ax + i * aw / len(vals)
            if i < 5:
                box(s, xx, base - ah * v, bw_, ah * v, fill=SLT if i == 4 else LGR)
            else:
                box(s, xx, base - ah * v, bw_, ah * v, fill=WHT, line=NAV if i == 8 else MID, lw=0.5, dash="sysdash")
    elif kind == "line":
        poly(s, [(ax, base - ah * 0.3), (ax + aw * 0.6, base - ah * 0.7), (ax + aw, base - ah * 0.9)], line=SLT, lw=1, closed=False)
        poly(s, [(ax, base - ah * 0.1), (ax + aw * 0.6, base - ah * 0.28), (ax + aw, base - ah * 0.42)], line=NAV, lw=1.25, closed=False)
    elif kind == "gap":
        box(s, ax, base - ah * 0.34, aw * 0.62, ah * 0.34, fill=SLT)
        box(s, ax + aw * 0.62, base - ah * 0.34, aw * 0.38, ah * 0.34, fill=WHT, line=NAV, lw=0.75, dash="sysdash")
        box(s, ax, ay + 0.02, aw * 0.7, ah * 0.4, fill=WHT, line=NAV, lw=0.75, dash="sysdash")
    elif kind == "wf":
        steps = [(0, 0.62), (0.62, 0.03), (0.65, 0.05), (0.7, 0.08), (0.78, 0.09), (0.87, 0.13), (0, 1.0)]
        bw_ = aw / 7 * 0.66
        for i, (b0, hv) in enumerate(steps):
            xx = ax + i * aw / 7
            if i == 0:
                box(s, xx, base - ah * hv, bw_, ah * hv, fill=WHT if gh else SLT, line=MID if gh else None, lw=0.5, dash=dd)
            else:
                box(s, xx, base - ah * (b0 + hv), bw_, max(ah * hv, 0.012), fill=WHT, line=NAV if i == 6 else MID, lw=0.5, dash="sysdash")
    elif kind == "mx":
        line(s, ax + aw / 2, ay, ax + aw / 2, base, LGR, 0.5)
        line(s, ax, ay + ah / 2, ax + aw, ay + ah / 2, LGR, 0.5)
        for (px, py, dd_, f) in [(0.66, 0.3, 0.13, NAV), (0.3, 0.2, 0.1, None), (0.2, 0.12, 0.07, None), (0.8, 0.75, 0.1, LGR)]:
            if f:
                box(s, ax + aw * px - dd_ / 2, ay + ah * py, dd_, dd_, fill=f, shape="oval")
            else:
                box(s, ax + aw * px - dd_ / 2, ay + ah * py, dd_, dd_, fill=WHT, line=MID, lw=0.5, dash="sysdash", shape="oval")
    elif kind == "stack":
        for j, segs in enumerate([[0.75, 0.19, 0.06], [0.53, 0.26, 0.13, 0.08]]):
            xx = ax
            yy = ay + 0.04 + j * ah * 0.5
            for k, v in enumerate(segs):
                col = [LGR, NAV, MID, SLT][k]
                if j == 0 and not gh:
                    box(s, xx, yy, aw * v, ah * 0.32, fill=col, line=WHT, lw=0.5)
                else:
                    box(s, xx, yy, aw * v, ah * 0.32, fill=WHT, line=col, lw=0.5, dash="sysdash")
                xx += aw * v
    elif kind == "table":
        box(s, ax, ay, aw, ah * 0.18, fill=SLT)
        for j in range(4):
            yy = ay + ah * (0.34 + j * 0.2)
            line(s, ax, yy, ax + aw, yy, LGR, 0.5)
            box(s, ax + aw * 0.78, yy - 0.08, 0.06, 0.06, fill=INK if j == 0 else WHT, line=INK, lw=0.5)
    elif kind == "check":
        for j in range(4):
            yy = ay + ah * (0.12 + j * 0.24)
            box(s, ax, yy, 0.06, 0.06, fill=INK if j < 1 else WHT, line=INK if j < 1 else MID, lw=0.5,
                dash=None if j < 1 else "sysdash")
            box(s, ax + 0.1, yy + 0.015, aw * (0.75 - 0.1 * (j % 2)), 0.025, fill=G60)
    elif kind == "time":
        yy = ay + ah * 0.55
        line(s, ax, yy, ax + aw, yy, SLT, 0.75)
        for j, px in enumerate([0.05, 0.12, 0.45, 0.55, 0.92]):
            box(s, ax + aw * px - 0.035, yy - 0.035, 0.07, 0.07, fill=NAV if j == 1 else WHT, line=SLT, lw=0.5, shape="diamond")
        for j, (a0, a1) in enumerate([(0.05, 0.5), (0.1, 0.85), (0.1, 0.85)][:2]):
            box(s, ax + aw * a0, ay + ah * (0.72 + j * 0.15), aw * (a1 - a0), 0.035, fill=WHT, line=MID, lw=0.5, dash="sysdash")


s = body("스토리라인 — 지배 메시지 하나를 핵심 논거 셋과 근거 장표 아홉 장이 받친다", 0, "STORYLINE MAP — PYRAMID, LEFT TO RIGHT",
         src="주: 장표 프레임 — 실선 = 데이터 반영, 점선·빗금 = 데이터 대기(고스트). 장표 번호는 이 덱의 쪽 번호\n출처: 성장전략 TF 스토리라인 워크숍(2026.11.27)",
         notes=notes("레이아웃 02 본문 · 스토리라인 맵",
                     "왼쪽에서 오른쪽으로 읽는 피라미드입니다. 지배 메시지(네이비 채움 1칸) → 핵심 논거 3개 → 근거 장표 썸네일 9개 순서이며, 썸네일은 미니 장표 도형 묶음이라 장표 형태가 바뀌면 같은 종류의 썸네일로 교체합니다. 연결선은 1pt 직각 꺾임 선이므로 행을 추가하면 세로 축선 길이를 함께 늘리세요."))
for xx, lab in ((ML, "GOVERNING THOUGHT"), (3.95, "KEY LINES"), (7.75, "SUPPORTING SLIDES — 장표 · 상태")):
    text(s, xx, 1.84, 4, 0.18, P(lab, T_LBL), wrap=False, check=False)
line(s, ML, 2.08, CR, 2.08, LGR, 0.5)
ROWS = [(2.3, "01", "왜 지금인가", "지금 궤도로는 2029년 7,330억 원에 그친다", "p.06–09",
         [(7, "매출 궤도와 갭", "col", "ok"), (8, "온라인 이동", "line", "part"), (9, "비어 있는 2,670억", "gap", "ok")]),
        (3.75, "02", "어디서 채우나", "성장분 3,760억 원을 다섯 레버로 채운다", "p.10–13",
         [(11, "1조 원 브리지", "wf", "wait"), (12, "성장 영역 매트릭스", "mx", "part"), (13, "2029 매출 구성", "stack", "wait")]),
        (5.2, "03", "무엇을 확인하나", "가설 6개를 6주 안에 판정한다", "p.14–19",
         [(15, "가설 판정표", "table", "part"), (17, "데이터 요청 10건", "check", "part"), (18, "6주 검증 스프린트", "time", "ok")])]
RH = 1.3
box(s, ML, 2.3, 2.95, 4.2, fill=NAV, anchor="t", inset=0.2, inset_tb=0.2, paras=[
    P("지배 메시지 · 가설", S("mono", 7.5, NAV40, spc=0.6), sa=8),
    P("하람생활은 2029년 매출 1조 원에 닿을 수 있다.", S("semi", 15, WHT), ls=1.3, sa=8),
    P("단, 성장분 3,760억 원의 62%를 온라인과 동남아에서 만들어야 한다.", S("reg", 11, NAV40), ls=1.4)])
text(s, ML + 0.2, 6.08, 2.6, 0.2, P("판정 — 2027.01.12 최종 보고", S("mono", 7, NAV40, spc=0.3)), wrap=False, check=False)
mids = [y + RH / 2 for y, *_ in ROWS]
line(s, ML + 2.95, mids[1], 3.75, mids[1], SLT, 1.0)
line(s, 3.75, mids[0], 3.75, mids[2], SLT, 1.0)
TW, TH, TG = 1.52, 0.855, 0.205
for (y, num, sec, kl, pr, thumbs), m in zip(ROWS, mids):
    line(s, 3.75, m, 3.95, m, SLT, 1.0)
    box(s, 3.95, y, 3.4, RH, fill=WHT, line=INK, lw=0.75)
    text(s, 4.12, y + 0.14, 3.1, 0.2, P([(num, S("mono", 7.5, NAV, spc=0.6)), ("   " + sec, S("med", 8.5, SLT))]),
         wrap=False, check=False)
    text(s, 4.12, y + 0.42, 3.1, 0.56, P(kl, S("semi", 12, INK), ls=1.25))
    text(s, 4.12, y + 1.03, 3.1, 0.18, P(pr, S("mono", 7, MID)), wrap=False, check=False)
    line(s, 7.35, m - 0.2, 7.75, m - 0.2, SLT, 1.0, tail="triangle")
    for k, (pg, nm, kind, stt) in enumerate(thumbs):
        tx = 7.75 + k * (TW + TG)
        mini(s, tx, y, TW, TH, kind, stt)
        glyph(s, tx, y + TH + 0.12, stt, d=0.11)
        text(s, tx + 0.17, y + TH + 0.08, TW - 0.15, 0.2,
             P([(f"p.{pg:02d}  ", S("mono", 7, MID)), (nm, S("med", 8, INK))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 04 읽는 법 — 표기 체계(범례)
# ════════════════════════════════════════════════════════════════════
s = body("읽는 법 — 결론은 먼저 쓰고, 아직 없는 데이터는 빗금으로 비워 둔다", 0, "NOTATION — HOW TO READ A GHOST DECK",
         notes=notes("레이아웃 02 본문 · 표기 범례",
                     "덱 전체에서 쓰는 표기 규칙의 견본입니다. 실선 = 확인된 데이터, 빗금+점선 = 가설값, 네이비 = 결론 1칸, 대괄호 [ ] = 미확정 수치입니다. 팀이 새 표기를 추가하면 이 장에 먼저 등록하고, 견본 도형을 복사해 쓰세요."))
text(s, ML, 1.92, span(4), 1.12, P("고스트 덱은 데이터를 모으기 전에 결론과 장표 순서부터 정하는 초안이다.",
                                  S("semi", 15, INK, spc=-0.3), ls=1.3))
steps = [("STEP 1", "결론을 액션 타이틀로 먼저 쓴다", "틀려도 된다. 무엇이 맞아야 하는지와 판정 기준이 함께 적혀 있으면 된다."),
         ("STEP 2", "근거 장표를 고스트로 그린다", "차트 형태, 축, 강조할 막대 하나, 필요한 데이터만 정하고 값은 비워 둔다."),
         ("STEP 3", "데이터 요청으로 빈칸을 채운다", "데이터가 도착하면 빗금을 실선으로, [ ]를 실측값으로 바꾸고 칩을 '확인'으로 올린다.")]
yy = 3.15
for k, (lab, head, desc) in enumerate(steps):
    line(s, ML, yy, ML + span(4), yy, LGR if k else INK, 0.75)
    text(s, ML, yy + 0.12, 0.8, 0.18, P(lab, S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
    text(s, ML + 0.78, yy + 0.09, span(4) - 0.78, 0.26, P(head, S("semi", 11, INK)), check=False)
    text(s, ML + 0.78, yy + 0.38, span(4) - 0.78, 0.62, P(desc, S("reg", 9.5, SLT), ls=1.4))
    yy += 1.12
RX = cx(4) + 0.45
RW = CR - RX
SPW = 1.25
groups = [
    ("수치 표기", [
        ("solid", "실적", "확인된 데이터. 단위·기준연도·출처를 반드시 단다."),
        ("ghost", "가설값", "데이터 도착 전 추정. 값은 대괄호로 [7,020]처럼 적는다."),
        ("navy", "목표 · 결론", "덱이 증명하려는 수치. 한 장에 한 곳만 네이비로 칠한다."),
        ("frame", "고스트 장표", "형태만 정한 빈 장표. 필요한 데이터와 판정 기준을 적어 둔다.")]),
]
text(s, RX, 1.95, 3, 0.18, P("01  수치 표기", S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
line(s, RX, 2.2, CR, 2.2, INK, 0.75)
y0 = 2.3
for kind, name, rule in groups[0][1]:
    if kind == "solid":
        box(s, RX, y0 + 0.08, SPW, 0.34, fill=LGR)
        box(s, RX + SPW * 0.7, y0 + 0.08, SPW * 0.3, 0.34, fill=SLT)
    elif kind == "ghost":
        ghost(s, RX, y0 + 0.08, SPW, 0.34, MID, gap=0.07, hlw=0.5)
    elif kind == "navy":
        ghost(s, RX, y0 + 0.08, SPW, 0.34, NAV, gap=0.07, hlw=0.6, lw=1.25)
    else:
        box(s, RX, y0 + 0.02, SPW, 0.46, fill=WHT, line=MID, lw=0.75, dash="dash")
        box(s, RX + 0.08, y0 + 0.08, SPW * 0.55, 0.03, fill=SLT)
        hatch(s, RX + 0.08, y0 + 0.17, SPW - 0.16, 0.24, LGR, gap=0.05, lw=0.5)
    text(s, RX + SPW + 0.3, y0 + 0.12, 1.4, 0.26, P(name, S("semi", 11, INK)), check=False)
    text(s, RX + SPW + 1.75, y0 + 0.1, RW - SPW - 1.75, 0.4, P(rule, S("reg", 9.5, SLT), ls=1.35))
    y0 += 0.56
    line(s, RX, y0 - 0.02, CR, y0 - 0.02, LGR, 0.5)
yb = y0 + 0.2
text(s, RX, yb, 3, 0.18, P("02  상태 표기 — 가설 · 데이터 · 장표 공통", S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
line(s, RX, yb + 0.25, CR, yb + 0.25, INK, 0.75)
stt = [("ok", "지지 · 수령 · 확인"), ("part", "검증 중 · 일부 · 초안"), ("wait", "데이터 대기 · 고스트"), ("no", "기각")]
cw4 = RW / 4
for k, (g, lab) in enumerate(stt):
    glyph(s, RX + k * cw4, yb + 0.44, g, d=0.16)
    text(s, RX + k * cw4 + 0.26, yb + 0.41, cw4 - 0.3, 0.22, P(lab, S("med", 9, INK)), wrap=False, check=False)
yc = yb + 0.95
text(s, RX, yc, 3, 0.18, P("03  번호 체계", S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
line(s, RX, yc + 0.25, CR, yc + 0.25, INK, 0.75)
ids = [("H1–H6", "가설"), ("D-01–10", "데이터 요청"), ("p.07", "장표 참조"), ("[  ]", "미확정 수치")]
for k, (code, lab) in enumerate(ids):
    text(s, RX + k * cw4, yc + 0.38, cw4 - 0.1, 0.24, P(code, S("monob", 11, INK)), wrap=False, check=False)
    text(s, RX + k * cw4, yc + 0.66, cw4 - 0.1, 0.2, P(lab, S("reg", 9, SLT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 05 목차 — 세 질문 + 장표 작성 상태 스트립
# ════════════════════════════════════════════════════════════════════
s = body("세 개의 질문에 차례로 답한다 — 분석 장표 11장 중 3장은 아직 데이터를 기다린다", 0, "CONTENTS — QUESTIONS AND SLIDE MATURITY",
         notes=notes("레이아웃 02 본문 · 목차",
                     "섹션 번호·질문·핵심 논거·장표 작성 상태·쪽 번호의 5열 목차입니다. 오른쪽 프레임은 장표 하나당 1개이며 채움(확인)·반 채움(초안)·빗금(고스트)으로 진척을 보여 줍니다. 장표 상태가 바뀌면 프레임 종류만 교체하고, 하단 합계 숫자도 고치세요."))
for xx, lab in ((cx(0), "#"), (cx(1), "질문"), (cx(4), "핵심 논거"), (cx(8), "장표 · 작성 상태")):
    text(s, xx, 1.84, 3, 0.18, P(lab, T_LBL), wrap=False, check=False)
text(s, cx(11), 1.84, span(1), 0.18, P("쪽", T_LBL, a="r"), wrap=False, check=False)
line(s, ML, 2.08, CR, 2.08, INK, 0.75)
text(s, cx(0), 2.22, 0.6, 0.24, P("00", S("mono", 10, MID)), wrap=False, check=False)
text(s, cx(1), 2.2, span(7), 0.26, P("지배 메시지 · 스토리라인 맵 · 읽는 법", S("med", 11, MID)), check=False)
text(s, cx(11), 2.22, span(1), 0.22, P("02–04", S("mono", 9, MID), a="r"), wrap=False, check=False)
line(s, ML, 2.6, CR, 2.6, LGR, 0.5)
SECS = [("01", "왜 지금인가", "지금 궤도로는 2029년 7,330억 원에 그쳐 목표와 2,670억 원이 벌어진다.", "06–09",
         [(7, "ok"), (8, "part"), (9, "ok")]),
        ("02", "어디서 채우나", "필요 성장분 3,760억 원을 다섯 레버로 채우며, 온라인과 동남아가 62%를 맡는다.", "10–13",
         [(11, "wait"), (12, "part"), (13, "wait")]),
        ("03", "무엇을 확인하나", "가설 6개를 6주 안에 데이터 10건으로 판정한다. 기준은 먼저 합의한다.", "14–19",
         [(15, "part"), (16, "wait"), (17, "part"), (18, "ok"), (19, "part")])]
for i, (n_, q, kl, pr, pages) in enumerate(SECS):
    y = 2.6 + i * 1.3
    text(s, cx(0) - 0.04, y + 0.12, 1.2, 0.85, P(n_, S("light", 48, INK, spc=-2)), wrap=False, check=False)
    text(s, cx(1) + 0.15, y + 0.3, span(3), 0.4, P(q, S("semi", 19, INK, spc=-0.5)), check=False)
    text(s, cx(4), y + 0.28, span(4), 0.88, P(kl, S("reg", 11, SLT), ls=1.4))
    for k, (pg, st_) in enumerate(pages):
        fx = cx(8) + k * 0.6
        frame_glyph(s, fx, y + 0.34, 0.48, 0.27, st_)
        text(s, fx, y + 0.66, 0.5, 0.18, P(f"{pg:02d}", S("mono", 7, MID)), wrap=False, check=False)
    text(s, cx(11), y + 0.36, span(1), 0.22, P(pr, S("mono", 9, INK), a="r"), wrap=False, check=False)
    line(s, ML, y + 1.3, CR, y + 1.3, LGR, 0.5)
ly = 6.62
for k, (st_, lab) in enumerate([("ok", "확인 3"), ("part", "초안 5"), ("wait", "고스트 3")]):
    frame_glyph(s, cx(8) + k * 1.1, ly, 0.3, 0.17, st_)
    text(s, cx(8) + k * 1.1 + 0.38, ly - 0.01, 0.8, 0.2, P(lab, S("med", 8.5, SLT)), wrap=False, check=False)
text(s, ML, ly - 0.01, 6, 0.2, P("20  마무리 — 다음 일정과 연락처", S("med", 9, MID)), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════
def divider(num, title, body_, pages, kl, pr, note):
    s = D.slide("03 간지 · 네이비 필드", notes=notes("레이아웃 03 간지 · 네이비 필드", note))
    fill_tf(s.shapes.title.text_frame, P(title, S("semi", 30, INK, spc=-1.0), ls=1.08))
    fill_tf(s.placeholders[1].text_frame, P(body_, S("reg", 11, SLT), ls=1.45))
    tb = text(s, 0.42, 2.3, 7.6, 6.2, P(num, S("semi", 430, WHT, spc=-14), ls=1.0), wrap=False, check=False)
    text(s, 0.62, 0.62, 3, 0.2, P(f"SECTION {num} / 03", S("mono", 8, WHT, spc=1.2)), wrap=False, check=False)
    text(s, 0.62, 0.86, 3.6, 0.2, P(kl, S("mono", 7.5, NAV40, spc=0.8)), wrap=False, check=False)
    text(s, 0.62, 1.1, 3.6, 0.2, P(pr, S("mono", 7.5, NAV40, spc=0.8)), wrap=False, check=False)
    text(s, 8.6, 1.3, 3, 0.2, P(f"SECTION {num}", S("mono", 7.5, NAV, spc=1.0)), wrap=False, check=False)
    y = 4.45
    line(s, 8.6, y, CR, y, INK, 0.75)
    for pg, nm, st_ in pages:
        glyph(s, 8.6, y + 0.15, st_, d=0.12)
        text(s, 8.85, y + 0.1, 0.4, 0.2, P(f"{pg:02d}", S("mono", 8, MID)), wrap=False, check=False)
        text(s, 9.25, y + 0.09, CR - 9.25 - 0.6, 0.24, P(nm, S("reg", 10.5, INK)), check=False)
        text(s, CR - 0.6, y + 0.11, 0.6, 0.2, P(STATUS_WORD[st_], S("med", 8, MID), a="r"), wrap=False, check=False)
        y += 0.42
        line(s, 8.6, y, CR, y, LGR, 0.5)
    return s


divider("01", "지금 궤도로는\n7,330억 원에서 멈춘다",
        "지난 4년의 연 4.1% 성장을 이어 가면 2029년 목표와 2,670억 원이 벌어진다. 시장은 온라인으로 옮겨 가는데 하람생활은 따라가지 못했다.",
        [(7, "매출 궤도와 1조 원 사이의 갭", "ok"), (8, "온라인 이동과 하람생활의 비중", "part"), (9, "비어 있는 2,670억 원", "ok")],
        "KEY LINE 1  ·  왜 지금인가", "p.07 — p.09",
        "왼쪽 60%는 레이아웃에 고정된 네이비 필드(점선 인셋 프레임 + 빗금 필드)입니다. 거대 섹션 번호는 430pt 텍스트 상자로 하단 가장자리에서 잘리게 둡니다. 오른쪽 제목은 핵심 논거 문장, 목록은 이 섹션의 장표와 작성 상태입니다.")

# ════════════════════════════════════════════════════════════════════
# 07 히어로 차트 — 실적 vs 고스트 막대 (네이티브 묶은 세로 막대, 겹침 100)
# ════════════════════════════════════════════════════════════════════
s = body("지난 4년의 성장률(연 4.1%)을 이어 가면 2029년 매출은 7,330억 원 — 1조 원까지 2,670억 원이 빈다", 1,
         "REVENUE TRAJECTORY — ACTUALS VS. GHOST PATH, 2021–2029H",
         src="주: 2026H 이후는 1조 원 경로 가설값(2025–29 연 12.5%). 현 궤도 = 2021–25 연평균 4.1% 연장. 반올림 표기\n출처: 하람생활 연결 재무제표(2021–2025), 성장전략 TF 추정",
         chip_kind="ok",
         notes=notes("레이아웃 02 본문 · 히어로 차트",
                     "네이티브 차트 2계열(실적·가설)을 겹침 100으로 같은 자리에 둡니다 — 우클릭 > 데이터 편집에서 실적 열과 가설 열 중 한쪽만 값을 넣으세요. 가설 계열은 빗금 패턴 + 점선이고 목표 막대 1개만 네이비입니다. 현 궤도 점선·갭 라벨·좌상단 성장률 블록은 도형이므로 값이 바뀌면 함께 옮깁니다."))
exhibit(s, ML, 1.84, 1, "하람생활 매출, 2021–2029H", "(억 원)")
legend(s, cx(7) + 0.3, 1.87, [("실적", "solid", LGR), ("가설값 — 1조 원 경로", "ghost", MID), ("현 궤도 연 4.1%", "dashline", NAV)])
cats = [c for c, _ in REV]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("실적", [v for _, v in REV[:5]] + [None] * 4, number_format='#,##0')
cd.add_series("가설", [None] * 5 + [v for _, v in REV[5:]], number_format='#,##0')
CX, CY, CWd, CH = ML, 2.2, CW, 4.5
PL = (0.0, 0.07, 1.0, 0.85)
VMAX = 11000
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MID, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, SLT, 9.5, line=SLT, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 100
sa, sg = pl.series
fill_of(sa.format, LGR)
fill_of(sa.points[4].format, SLT)
pat(sg.format, MID, line=MID, lw=0.75, dash=True)
pat(sg.points[8].format, NAV, line=NAV, lw=1.25, dash=True)
for sr, fmt, col in ((sa, '#,##0', INK), (sg, '"["#,##0"]"', MID)):
    dl = sr.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = fmt, False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.color.rgb = Pt(10), rgb(col)
p8 = sg.points[8].data_label
p8.font.size, p8.font.bold, p8.font.color.rgb = Pt(11), True, rgb(NAV)
p8.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 9, 70, VMAX)
# 현 궤도 점선 (2025 → 2029 7,330)
mom = [6240 * (1.0412 ** k) for k in range(5)]
for k in range(4):
    line(s, cc(4 + k), vy(mom[k]), cc(5 + k), vy(mom[k + 1]), NAV, 1.25, dash="dash")
box(s, cc(8) - 0.05, vy(7330) - 0.05, 0.1, 0.1, fill=NAV)
box(s, cc(8) - bw_ / 2 - 1.36, vy(7330) - 0.13, 1.24, 0.26, fill=WHT, inset=0.05, inset_tb=0, check=False,
    paras=P([("현 궤도  ", S("reg", 8.5, NAV)), ("7,330", S("semi", 9.5, NAV))], a="r"))
box(s, cc(8) - bw_ / 2 + 0.06, (vy(10000) + vy(7330)) / 2 - 0.27, bw_ - 0.12, 0.54, fill=WHT, line=NAV, lw=0.75,
    paras=[P("갭", S("semi", 8.5, NAV), a="c"), P("2,670", S("semi", 11, NAV), a="c")], inset=0, inset_tb=0.02)
# 좌상단 성장률 블록 (빈 공간을 쓰는 주석)
text(s, ML, 2.45, 2.6, 0.18, P("2021–25 연평균 성장률", S("mono", 7.5, MID, spc=0.4)), wrap=False, check=False)
text(s, ML - 0.03, 2.62, 2.6, 0.8, P([("4.1", S("light", 46, MID, spc=-1.5)), ("%", S("light", 22, MID))]), wrap=False, check=False)
text(s, ML + 2.75, 2.45, 2.8, 0.18, P("2025–29 필요 성장률", S("mono", 7.5, INK, spc=0.4)), wrap=False, check=False)
text(s, ML + 2.72, 2.62, 2.6, 0.8, P([("12.5", S("semi", 46, INK, spc=-1.5)), ("%", S("semi", 22, INK))]), wrap=False, check=False)
line(s, ML + 2.55, 2.5, ML + 2.55, 3.35, LGR, 0.75)
text(s, ML, 3.45, 5.3, 0.4, P("필요 성장률이 지난 4년의 3배다. 갭 2,670억 원을 메울 레버는 섹션 02(p.11)에서 분해한다.", S("reg", 9.5, SLT), ls=1.35))
box(s, cc(6) - 0.75, vy(7900) - 0.66, 1.5, 0.22, fill=WHT, line=MID, lw=0.75, dash="dash",
    paras=P("D-01 수령 후 갱신", S("mono", 7, SLT), a="c"), inset=0.02, inset_tb=0)

# ════════════════════════════════════════════════════════════════════
# 08 채널 이동 — 라인(실적 실선 + 전망·목표 점선)
# ════════════════════════════════════════════════════════════════════
s = body("시장 매출의 44%가 온라인에서 나오지만 하람생활은 19%에 그친다 — 2029년까지 26%로 올려야 경로에 선다", 1,
         "CHANNEL SHIFT — ONLINE SHARE OF SALES, 2019–2029",
         src="주: 시장 = 국내 생활용품(홈케어·퍼스널케어) 소매 판매액 기준, 2026년 이후 전망(E). 하람생활 2026년 이후는 1조 원 경로 목표(H)\n출처: 업계 협회 판매 통계, 하람생활 채널별 매출(D-01 일부 수령), 성장전략 TF 추정",
         chip_kind="part",
         notes=notes("레이아웃 02 본문 · 라인 차트 8 + 표 4",
                     "네이티브 라인 차트 4계열(시장 실적·전망, 하람 실적·목표)입니다. 전망·목표 계열은 점선이며 2025년 값을 실적과 같게 두어 선이 이어지게 합니다. 끝 라벨과 25%p 브래킷, 전망 구간 음영은 도형이므로 값이 바뀌면 옮기세요."))
exhibit(s, ML, 1.84, 2, "온라인 판매 비중, 2019–2029", "(%)")
yrs = [str(y) for y in range(2019, 2030)]
mkt = [21, 29, 33, 36, 39, 42, 44]
mkf = [44, 47, 50, 52, 54]
hrm = [9, 12, 14, 15, 17, 18, 19]
hrf = [19, 21, 23, 24, 26]
CX, CY, CWd, CH = ML, 2.2, span(8) + 0.1, 4.45
PL = (0.02, 0.06, 0.84, 0.84)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X0 + W0 / 11 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - v / 60)
box(s, px_(6.5), Y0, px_(10.5) - px_(6.5), H0, fill=G30)
text(s, px_(6.5) + 0.08, Y0 + 0.06, 2.5, 0.18, P("전망 · 목표 구간", S("mono", 7, MID, spc=0.4)), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = yrs
cd.add_series("시장 실적", mkt + [None] * 4)
cd.add_series("시장 전망", [None] * 6 + mkf)
cd.add_series("하람 실적", hrm + [None] * 4)
cd.add_series("하람 목표", [None] * 6 + hrf)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MID, plot_layout=PL)
va = ch.value_axis
axis_style(va, visible=False)
va.maximum_scale, va.minimum_scale = 60, 0
axis_style(ch.category_axis, SLT, 9, line=SLT, lw=0.75)
for k, (col, w, dash) in enumerate([(SLT, 1.75, None), (SLT, 1.75, "dash"), (NAV, 2.5, None), (NAV, 2.5, "dash")]):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w)
    if dash:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    sr.marker.style = XL_MARKER_STYLE.NONE
for k, idx in ((0, 6), (2, 6), (1, 10), (3, 10)):
    sr = ch.plots[0].series[k]
    pt = sr.points[idx]
    pt.marker.style = XL_MARKER_STYLE.CIRCLE if k in (0, 2) else XL_MARKER_STYLE.SQUARE
    pt.marker.size = 7
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(WHT if k in (1, 3) else (SLT if k < 2 else NAV))
    pt.marker.format.line.color.rgb = rgb(SLT if k < 2 else NAV)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch)
for v, i, col, nm in ((44, 6, SLT, None), (19, 6, NAV, None)):
    text(s, px_(i) - 0.62, py_(v) - (0.32 if v == 44 else -0.08), 0.6, 0.24, P(f"{v}%", S("semi", 11, col), a="r"),
         wrap=False, check=False)
text(s, px_(10) + 0.12, py_(54) - 0.2, 1.4, 0.4, [P("시장  [54%]", S("semi", 9.5, SLT)), P("2029E", S("mono", 7, MID))], check=False)
text(s, px_(10) + 0.12, py_(26) - 0.2, 1.4, 0.4, [P("하람생활  [26%]", S("semi", 9.5, NAV)), P("2029 목표", S("mono", 7, MID))], check=False)
bx = px_(6) + 0.12
line(s, bx, py_(44), bx, py_(19), INK, 0.75)
line(s, bx - 0.05, py_(44), bx + 0.05, py_(44), INK, 0.75)
line(s, bx - 0.05, py_(19), bx + 0.05, py_(19), INK, 0.75)
box(s, bx + 0.07, (py_(44) + py_(19)) / 2 - 0.13, 0.62, 0.26, fill=G30 if False else WHT,
    paras=P("25%p", S("semi", 10.5, INK)), inset=0.02, inset_tb=0)
RX = cx(9) - 0.05
RW = CR - RX
text(s, RX, 1.84, RW, 0.18, P("2025 채널별 매출", S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
tb = Table(s, RX, 2.12, [RW - 1.75, 0.95, 0.8], [0.32, 0.36, 0.36, 0.36, 0.38])
tb.cell(0, 0, P("채널", S("med", 8.5, WHT)))
tb.cell(0, 1, P("억 원", S("med", 8.5, WHT), a="r"))
tb.cell(0, 2, P("비중", S("med", 8.5, WHT), a="r"))
for c in range(3):
    tb.fill(0, c, SLT)
rows_ = [("국내 오프라인", 4680, "75.0%"), ("국내 온라인", 1190, "19.1%"), ("해외", 370, "5.9%"), ("합계", 6240, "100%")]
for r, (nm, v, sh) in enumerate(rows_, 1):
    last = r == 4
    on = nm == "국내 온라인"
    st = S("semi", 10, INK) if (last or on) else S("reg", 10, INK)
    tb.cell(r, 0, P(nm, st))
    tb.cell(r, 1, P(N(v), st, a="r"))
    tb.cell(r, 2, P(sh, S("semi", 10, NAV) if on else st, a="r"))
    tb.hline(r, LGR, 0.5)
tb.hline(3, INK, 0.75)
tb.finalize()
text(s, RX, 4.05, RW, 2.6, [
    P("온라인 비중 격차는 2019년 12%p에서 2025년 25%p로 두 배가 됐다.", S("reg", 10, SLT), ls=1.4, sa=8, bullet="–"),
    P("1조 원 경로에서 온라인은 2029년 2,610억 원(26%)이 되어야 한다. 그래도 시장 평균의 절반이다.", S("reg", 10, SLT), ls=1.4, sa=8, bullet="–"),
    P("2026년 이후 시장 전망은 외부 리서치 기준이며, D-03 수령 후 재추정한다.", S("reg", 10, MID), ls=1.4, bullet="–")])

# ════════════════════════════════════════════════════════════════════
# 09 큰 숫자 — 비어 있는 2,670억 (점선 외곽선 숫자 = 고스트)
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 여백 · 임팩트", notes=notes("레이아웃 05 여백 · 임팩트 — 고스트 숫자",
            "아직 채워지지 않은 금액은 채움 없이 점선 외곽선(네이비 1.75pt)으로 씁니다 — 텍스트 상자이므로 숫자만 바꾸면 됩니다. 하단 눈금 막대는 실적(실선)·현 궤도(회색)·갭(빗금)의 비례 도형이며 전체 폭 12.13in = 1조 원입니다."))
tracker(s, SEC[1])
chip(s, "ok")
text(s, ML, 1.0, 6, 0.2, P("THE GAP  —  2029 TARGET MINUS CURRENT TRAJECTORY", T_KICK), wrap=False, check=False)
big = text(s, 0.32, 0.92, 10.6, 4.4, P("2,670", S("semi", 270, NAV, spc=-8), ls=1.0), wrap=False, check=False)
outline_text(big, NAV, 1.75, "dash")
bw_big = text_fit_w([P("2,670", S("semi", 270, NAV, spc=-8))])
text(s, 0.32 + bw_big + 0.15, 3.96, 2.4, 0.8, P("억 원", S("semi", 40, SLT, spc=-1)), wrap=False, check=False)
text(s, cx(8) + 0.4, 4.72, CR - cx(8) - 0.4, 0.3, P("2029년 목표 1조 원 − 현 궤도 7,330억 원", S("semi", 12, INK)), check=False)
text(s, cx(8) + 0.4, 5.05, CR - cx(8) - 0.4, 0.66, P("2021–25년 연평균 4.1% 성장을 그대로 이어 가면 2029년 매출은 7,330억 원이다. 비어 있는 2,670억 원이 이 덱이 채워야 할 빈칸이다.",
                                                  S("reg", 9, SLT), ls=1.4))
SBY = 6.15
k_ = CW / 10000
box(s, ML, SBY, 6240 * k_, 0.3, fill=SLT)
box(s, ML + 6240 * k_, SBY, 1090 * k_, 0.3, fill=LGR)
ghost(s, ML + 7330 * k_, SBY, 2670 * k_, 0.3, NAV, gap=0.07, hlw=0.6, lw=1.25)
for xv, lab, val, col in ((0, "2025 실적", "6,240", INK), (6240, "현 궤도 +4.1%/년", "+1,090", SLT), (7330, "갭", "2,670", NAV)):
    x = ML + xv * k_
    line(s, x, SBY - 0.3, x, SBY + 0.3, INK if xv == 0 else MID, 0.75)
    text(s, x + 0.08, SBY - 0.3, 2.5, 0.2, P([(lab + "  ", S("reg", 8.5, SLT)), (val, S("semi", 9, col))]), wrap=False, check=False)
line(s, CR, SBY - 0.3, CR, SBY + 0.3, NAV, 1.25)
text(s, CR - 2.5, SBY + 0.36, 2.5, 0.2, P([("목표  ", S("reg", 8.5, SLT)), ("10,000억 원", S("semi", 9, NAV))], a="r"), wrap=False, check=False)
text(s, ML, SBY + 0.36, 3, 0.2, P("0", S("mono", 7, MID)), wrap=False, check=False)
source(s, "주: 현 궤도 = 2025년 실적 6,240억 원 × 1.041⁴ = 7,330억 원(반올림). 갭 = 10,000 − 7,330\n출처: 하람생활 연결 재무제표(2021–2025), 성장전략 TF 추정")

# ════════════════════════════════════════════════════════════════════
# 10 간지 02
# ════════════════════════════════════════════════════════════════════
divider("02", "성장분 3,760억 원은\n다섯 레버로 채운다",
        "온라인 D2C와 동남아가 62%를 맡고, 펫케어·가격·오프라인 코어가 나머지를 메운다. 레버마다 '믿어야 할 조건'을 함께 적었다.",
        [(11, "1조 원 브리지 — 믿어야 할 것", "wait"), (12, "성장 영역 매트릭스", "part"), (13, "2029년 매출 구성", "wait")],
        "KEY LINE 2  ·  어디서 채우나", "p.11 — p.13",
        "간지 원형입니다. 섹션 번호 텍스트만 바꾸고(430pt, 자간 −14pt) 오른쪽 목록의 상태 글리프는 장표 칩과 같은 값으로 맞춥니다. 네이비 필드는 레이아웃에 있으므로 슬라이드에서 지워지지 않습니다.")

# ════════════════════════════════════════════════════════════════════
# 11 고스트 워터폴 — 믿어야 할 것(What you'd have to believe) 브리지
# ════════════════════════════════════════════════════════════════════
s = body("1조 원까지 필요한 3,760억 원은 다섯 레버로 채우며, 온라인과 동남아 두 가설이 그중 62%를 맡는다", 2,
         "WHAT YOU'D HAVE TO BELIEVE — REVENUE BRIDGE 2025 → 2029H",
         src="주: 레버 기여는 2029년 매출 증분 기준, 서로 겹치지 않게 배분(가격·믹스는 오프라인 코어에만 적용). 빗금 막대 = 데이터 대기 가설값\n출처: 성장전략 TF 가설 모델 v0.3 — 데이터 요청 D-01~D-10 반영 전",
         chip_kind="wait",
         notes=notes("레이아웃 02 본문 · 고스트 워터폴",
                     "네이티브 누적 막대 3계열(투명 기준·합계·증가)입니다. 데이터 편집에서 '기준' 열이 누적값이며, 증가 계열은 빗금 패턴 + 점선이라 값만 바꾸면 고스트 표기가 유지됩니다. 막대 아래 '믿어야 할 것' 문단·값 라벨·62% 브래킷은 도형이므로 레버 순서를 바꾸면 함께 옮기세요."))
WCAT = ["2025\n실적", "H1\n오프라인 코어", "H5\n가격·믹스", "H4\n펫케어", "H3\n동남아", "H2\n온라인 D2C", "2029\n목표"]
base_ = [0, 6240, 6480, 6890, 7670, 8580, 0]
tot_ = [6240, 0, 0, 0, 0, 0, 10000]
inc_ = [0, 240, 410, 780, 910, 1420, 0]
cd = CategoryChartData()
cd.categories = WCAT
for nm, v in (("기준", base_), ("합계", tot_), ("증가", inc_)):
    cd.add_series(nm, v)
CX, CY, CWd, CH = ML, 1.92, CW, 4.82
PL = (0.0, 0.07, 1.0, 0.8)
WMAX = 10800
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MID, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, SLT, 9, line=SLT, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 42, 100
sb_, st_, su_ = pl.series
fill_of(sb_.format, None)
fill_of(st_.format, SLT)
pat(st_.points[6].format, NAV, line=NAV, lw=1.25, dash=True)
pat(su_.format, MID, line=MID, lw=0.75, dash=True)
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 7, 42, WMAX)
tops = [6240, 6480, 6890, 7670, 8580, 10000, 10000]
for i in range(6):
    line(s, cc(i) + bw_ / 2, vy(tops[i]), cc(i + 1) - bw_ / 2, vy(tops[i]), MID, 0.5, dash="dash")
labels = ["6,240", "+240", "+410", "+780", "+910", "+1,420", "[10,000]"]
for i, lab in enumerate(labels):
    if i == 6:
        stl = S("semi", 11, NAV)
    elif i == 0:
        stl = S("semi", 11, INK)
    else:
        stl = S("semi", 10.5, INK)
    text(s, cc(i) - 0.7, vy(tops[i]) - 0.27, 1.4, 0.22, P(lab, stl, a="c"), wrap=False, check=False)
# 62% 브래킷 (H3 + H2)
yb = vy(10000) - 0.36
x1, x2 = cc(4) - bw_ / 2, cc(5) + bw_ / 2
line(s, x1, yb, x2, yb, NAV, 0.75)
line(s, x1, yb, x1, yb + 0.08, NAV, 0.75)
line(s, x2, yb, x2, yb + 0.08, NAV, 0.75)
lab62 = [("온라인 + 동남아  ", S("reg", 9, NAV)), ("2,330억 = 62%", S("semi", 9.5, NAV))]
wl = text_fit_w([P(lab62)]) + 0.16
box(s, (x1 + x2) / 2 - wl / 2, yb - 0.12, wl, 0.24, fill=WHT, paras=P(lab62, a="c"), inset=0.02, inset_tb=0, check=False)
# 믿어야 할 것 — 떠 있는 막대 아래 빈 공간
BEL = [(1, "드럭스토어·편의점 입점 확대가 대형마트 역성장을 상쇄해 오프라인 코어가 연 1.3% 성장", "ok", "지지"),
       (2, "프리미엄 비중 18% → 30%로 오프라인 평균 판가 +8.3%, 물량 감소 3% 이내", "part", "검증 중"),
       (3, "펫 샴푸·탈취 카테고리에서 2029년 점유율 6.5% (시장 1.2조 원)", "wait", "데이터 대기"),
       (4, "베트남·인도네시아 현지 파트너 2곳으로 해외 매출 370억 → 1,280억 원", "wait", "데이터 대기"),
       (5, "D2C 회원 120만 → 260만 명, 재구매율 38% → 45%로 온라인 매출 2.2배", "part", "검증 중")]
ytxt = vy(6240) + 0.22
for i, belief, g, word in BEL:
    tx = cc(i) - bw_ / 2
    text(s, tx, ytxt, bw_, 0.18, P("믿어야 할 것", S("mono", 7, MID, spc=0.4)), wrap=False, check=False)
    line(s, tx, ytxt + 0.24, tx + bw_, ytxt + 0.24, INK, 0.75)
    text(s, tx, ytxt + 0.32, bw_, 1.15, P(belief, S("reg", 9, SLT), ls=1.38))
    glyph(s, tx, ytxt + 1.56, g, d=0.12)
    text(s, tx + 0.2, ytxt + 1.52, bw_ - 0.2, 0.2, P(word, S("med", 8.5, INK)), wrap=False, check=False)
text(s, cc(0) - bw_ / 2 + 0.1, vy(0) - 0.32, bw_ - 0.2, 0.2, P("확인된 실적", S("mono", 7, WHT, spc=0.4)), wrap=False, check=False)
box(s, cc(6) - bw_ / 2 + 0.1, vy(0) - 0.42, bw_ - 0.2, 0.26, fill=WHT,
    paras=P("목표 · 가설", S("mono", 7, NAV, spc=0.4), a="c"), inset=0.02, inset_tb=0)

# ════════════════════════════════════════════════════════════════════
# 12 2×2 매트릭스 — 성장 영역 (고스트 버블 = 규모 추정 대기)
# ════════════════════════════════════════════════════════════════════
s = body("온라인 D2C는 시장 매력과 승산이 모두 높은 유일한 영역이고, 동남아와 펫케어는 규모 추정이 끝나야 판정할 수 있다", 2,
         "WHERE TO PLAY — MARKET GROWTH × RIGHT TO WIN",
         src="주: 버블 면적 = 2029E 시장 규모(국내, 동남아는 베트남·인도네시아 합). 승산 = TF 워크숍 역량 평가(5점 척도, 2026.11)\n출처: 업계 리포트, 성장전략 TF 추정 — 동남아·펫케어 규모는 외부 리서치(D-06·D-08) 수령 전 추정치",
         chip_kind="part",
         notes=notes("레이아웃 02 본문 · 2×2 매트릭스 + 해설 1/3",
                     "버블은 원 도형이며 지름 = 0.5 × √(시장 규모, 조 원)in입니다. 확인된 영역은 무채색, 결론 영역 1개만 네이비, 규모가 미확정인 영역은 빗금+점선 고스트 버블로 둡니다. 축 범위를 바꾸면 버블 중심 좌표(승산 1–5, 성장률 0–20%)를 다시 계산하세요."))
items = [("01", "온라인 D2C — 지금 투자", "2029E 시장 4.1조 원, 연 9.5% 성장. 회원 120만 명과 리뷰 자산으로 승산 3.6 — 매트릭스에서 유일하게 우상단이다."),
         ("02", "동남아 · 펫케어 — 고스트 버블", "성장률은 가장 높지만(연 13.8% · 16.2%) 규모는 아직 추정치다. D-06·D-08이 들어오면 버블 크기와 위치를 확정한다."),
         ("03", "오프라인 홈케어 — 수익 방어", "승산 4.3으로 가장 높지만 연 2.4% 성장에 그친다. 가격·믹스(H5)로 이익을 지키는 영역이다.")]
yy = 1.92
for n_, head, desc in items:
    line(s, ML, yy, ML + span(4) - 0.2, yy, INK if n_ == "01" else LGR, 0.75)
    text(s, ML, yy + 0.12, 0.4, 0.2, P(n_, S("mono", 7.5, NAV)), wrap=False, check=False)
    text(s, ML + 0.42, yy + 0.09, span(4) - 0.62, 0.26, P(head, S("semi", 11, INK)), check=False)
    text(s, ML + 0.42, yy + 0.4, span(4) - 0.62, 0.92, P(desc, S("reg", 9.5, SLT), ls=1.4))
    yy += 1.5
MX0, MX1, MY0, MY1 = 5.35, 11.4, 2.0, 6.15
X_ = lambda v: MX0 + (v - 1) / 4 * (MX1 - MX0)
Y_ = lambda v: MY1 - v / 20 * (MY1 - MY0)
box(s, X_(3.0), MY0, MX1 - X_(3.0), Y_(8) - MY0, fill=G30)
line(s, X_(3.0), MY0, X_(3.0), MY1, LGR, 0.75)
line(s, MX0, Y_(8), MX1, Y_(8), LGR, 0.75)
line(s, MX0, MY1, MX1 + 0.1, MY1, SLT, 0.75, tail="triangle")
line(s, MX0, MY1, MX0, MY0 - 0.1, SLT, 0.75, tail="triangle")
text(s, MX1 - 3.2, MY1 + 0.28, 3.2, 0.2, P("하람생활의 승산 — 역량 점수 1–5", S("med", 8.5, SLT), a="r"), wrap=False, check=False)
text(s, MX0 - 2.62, (MY0 + MY1) / 2 - 0.1, 4.0, 0.2, P("시장 성장률 2025–29E — 연 %", S("med", 8.5, SLT), a="c"),
     wrap=False, check=False, rot=270)
for v in (0, 8, 20):
    text(s, MX0 - 0.42, Y_(v) - 0.09, 0.36, 0.18, P(f"{v}", S("mono", 7, MID), a="r"), wrap=False, check=False)
for v in (1, 3, 5):
    text(s, X_(v) - 0.2, MY1 + 0.1, 0.4, 0.18, P(f"{v}", S("mono", 7, MID), a="c"), wrap=False, check=False)
for (qx, qy, lab, al) in ((X_(3.0) + 0.12, MY0 + 0.08, "지금 투자", "l"), (MX0 + 0.12, MY0 + 0.08, "역량 확보 후 진입", "l"),
                          (MX1 - 2.1, MY1 - 0.28, "수익 방어", "r"), (MX0 + 0.12, MY1 - 0.3, "후순위", "l")):
    text(s, qx, qy, 2.0, 0.2, P(lab, S("mono", 7.5, MID, spc=0.4), a=al), wrap=False, check=False)
BUB = [("국내 온라인 D2C", 3.6, 9.5, 4.1, "navy", "4.1조 · 연 9.5%", "r"),
       ("동남아 홈케어", 2.6, 13.8, 3.4, "ghost", "[3.4조] · 연 13.8% · D-06 대기", "r"),
       ("펫케어", 2.1, 16.2, 1.2, "ghost", "[1.2조] · 연 16.2% · D-08 대기", "r"),
       ("프리미엄 퍼스널케어", 3.1, 6.8, 2.2, "gray", "2.2조 · 연 6.8%", "l"),
       ("국내 오프라인 홈케어", 4.3, 2.4, 3.6, "gray", "3.6조 · 연 2.4%", "r"),
       ("B2B 업소용 위생", 3.4, 3.5, 0.8, "gray", "0.8조 · 연 3.5%", "l")]
for nm, xv, yv, sz, kind, sub, side in BUB:
    d = 0.5 * math.sqrt(sz)
    bx_, by_ = X_(xv) - d / 2, Y_(yv) - d / 2
    if kind == "navy":
        box(s, bx_, by_, d, d, fill=NAV, shape="oval")
    elif kind == "ghost":
        ghost(s, bx_, by_, d, d, MID, gap=0.07, hlw=0.5, oval=True)
    else:
        box(s, bx_, by_, d, d, fill=LGR, line=WHT, lw=1.0, shape="oval")
    lw_ = 2.3
    tx = X_(xv) + d / 2 + 0.08 if side == "r" else X_(xv) - d / 2 - 0.08 - lw_
    al = "l" if side == "r" else "r"
    text(s, tx, Y_(yv) - (0.42 if nm == "펫케어" else 0.2), lw_, 0.4, [P(nm, S("semi", 9.5, NAV if kind == "navy" else INK), a=al),
                                       P(sub, S("mono", 7, MID), a=al)], check=False)
text(s, CR - 2.3, 2.0, 2.3, 0.18, P("버블 면적 = 2029E 시장 규모", S("mono", 6.8, MID), a="r"), wrap=False, check=False)
for sz, lab in ((4.0, "4조"), (1.0, "1조")):
    d = 0.5 * math.sqrt(sz)
    box(s, CR - 0.5 - d / 2, 3.25 - d, d, d, line=MID, lw=0.5, shape="oval")
    text(s, CR - 1.5, 3.25 - d - 0.02, 0.45, 0.16, P(lab, S("mono", 6.8, MID), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 13 매출 구성 — 100% 누적 가로 막대 (2029 목표 행 = 빗금 고스트)
# ════════════════════════════════════════════════════════════════════
s = body("1조 원 경로에서 오프라인 비중은 75%에서 53%로 내려가고, 온라인·해외·펫케어가 매출의 47%를 맡는다", 2,
         "REVENUE MIX — 2025 ACTUAL VS. 2029 GHOST",
         src="주: 2029년은 레버 가설(p.11)을 세그먼트에 배분한 가설값. 비중 합계는 반올림으로 100%와 다를 수 있음\n출처: 하람생활 연결 재무제표(2025), 성장전략 TF 가설 모델 v0.3",
         chip_kind="wait",
         notes=notes("레이아웃 02 본문 · 100% 누적 막대 + 표",
                     "네이티브 100% 누적 가로 막대입니다. 위 행(2025)은 실선, 아래 행(2029 목표)은 같은 색의 빗금 패턴 + 점선이라 데이터 편집 후에도 고스트 표기가 남습니다. 세그먼트 라벨·점선 연결선은 도형이므로 비중이 바뀌면 옮기고, 아래 표의 금액은 p.11 브리지와 같은 값을 유지하세요."))
SEGS = [("오프라인 코어", [75.0, 53.3], LGR, INK), ("온라인 D2C", [19.1, 26.1], NAV, WHT),
        ("해외", [5.9, 12.8], MID, WHT), ("펫케어", [0.0, 7.8], SLT, WHT)]
cd = CategoryChartData()
cd.categories = ["2029 목표", "2025 실적"]
for nm, v, _, _ in SEGS:
    cd.add_series(nm, [v[1], v[0]], number_format='0.0')
CX, CY, CWd, CH = ML + 1.55, 1.92, CW - 1.55, 2.5
PL = (0.0, 0.08, 1.0, 0.84)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MID, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 95, 100
for k, (nm, v, col, tc) in enumerate(SEGS):
    sr = pl.series[k]
    fill_of(sr.format, col, line=WHT, lw=1.0)
    pat(sr.points[0].format, col, line=col, lw=1.0, dash=True,
        prst=MSO_PATTERN.WIDE_UPWARD_DIAGONAL if col == LGR else MSO_PATTERN.LIGHT_UPWARD_DIAGONAL)
chart_fonts(ch)
cc, bh_, vx, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 2, 95, 100, horizontal=True)
rows_y = {1: cc(0), 0: cc(1)}   # 카테고리 1(2025)=위, 0(2029)=아래
for ci, lab, tot in ((1, "2025 실적", "6,240억 원"), (0, "2029 목표", "[10,000억 원]")):
    text(s, ML, rows_y[ci] - 0.24, 1.5, 0.48, [P(lab, S("semi", 11, INK if ci else NAV)),
                                               P(tot, S("mono", 8, MID if ci else NAV))], check=False)
cum = {0: 0.0, 1: 0.0}
bounds = {0: [], 1: []}
for k, (nm, v, col, tc) in enumerate(SEGS):
    for ci, val in ((1, v[0]), (0, v[1])):
        x0_, x1_ = vx(cum[ci]), vx(cum[ci] + val)
        cum[ci] += val
        bounds[ci].append(x1_)
        if val <= 0:
            continue
        yc = rows_y[ci]
        if ci == 1:
            if x1_ - x0_ > 0.75:
                text(s, x0_ + 0.1, yc - 0.26, x1_ - x0_ - 0.15, 0.52, [P(nm, S("med", 8.5, tc)), P(f"{val:.1f}%", S("semi", 12, tc))], check=False)
            else:
                text(s, x0_ + 0.06, yc - 0.12, 0.8, 0.24, P(f"{val:.1f}", S("semi", 10, tc)), wrap=False, check=False)
        else:
            lab_ = [(f"{val:.1f}%", S("semi", 10.5, NAV if col == NAV else INK))]
            wl = text_fit_w([P(lab_)]) + 0.12
            box(s, (x0_ + x1_) / 2 - wl / 2, yc - 0.13, wl, 0.26, fill=WHT, paras=P(lab_, a="c"), inset=0.02, inset_tb=0, check=False)
            if x1_ - x0_ > 0.75:
                text(s, x0_ + 0.06, yc + bh_ / 2 + 0.04, 2.2, 0.2, P(nm, S("med", 8, SLT)), wrap=False, check=False)
for k in range(3):
    line(s, bounds[1][k], rows_y[1] + bh_ / 2, bounds[0][k], rows_y[0] - bh_ / 2, MID, 0.5, dash="dash")
TY = 4.72
text(s, ML, TY - 0.3, 4, 0.18, P("세그먼트별 매출 — 억 원", S("mono", 7.5, NAV, spc=0.6)), wrap=False, check=False)
tb = Table(s, ML, TY, [2.25, 1.35, 1.45, 1.35, 1.7], [0.3, 0.3, 0.3, 0.3, 0.3, 0.34])
for c, h in enumerate(["세그먼트", "2025", "2029 목표", "증감", "담당 가설"]):
    tb.cell(0, c, P(h, S("med", 8.5, WHT), a="l" if c in (0, 4) else "r"))
    tb.fill(0, c, SLT)
trs = [("오프라인 코어", 4680, 5330, "H1 · H5"), ("온라인 D2C", 1190, 2610, "H2"), ("해외", 370, 1280, "H3"),
       ("펫케어", 0, 780, "H4"), ("합계", 6240, 10000, "")]
for r, (nm, a, b, h) in enumerate(trs, 1):
    last = r == 5
    st = S("semi", 9.5, INK) if last else S("reg", 9.5, INK)
    tb.cell(r, 0, P(nm, st))
    tb.cell(r, 1, P(N(a) if a else "—", st, a="r"))
    tb.cell(r, 2, P(f"[{N(b)}]", S("semi", 9.5, NAV) if last else S("reg", 9.5, MID), a="r"))
    tb.cell(r, 3, P(f"+{N(b - a)}", st, a="r"))
    tb.cell(r, 4, P(h, S("mono", 8, SLT)))
    tb.hline(r, LGR, 0.5)
tb.hline(4, INK, 0.75)
tb.finalize()
RX = cx(8) + 0.35
text(s, RX, TY - 0.3, CR - RX, 0.18, P("SO WHAT", S("mono", 7.5, NAV, spc=0.8)), wrap=False, check=False)
line(s, RX, TY - 0.04, CR, TY - 0.04, INK, 0.75)
text(s, RX, TY + 0.1, CR - RX, 1.9, [
    P("오프라인 매출은 650억 원 늘지만 비중은 21.7%p 줄어든다.", S("semi", 10.5, INK), ls=1.35, sa=3),
    P("성장의 83%가 지금 매출의 25%인 사업에서 나와야 한다.", S("reg", 9.5, SLT), ls=1.4, sa=10),
    P("펫케어 780억 원은 현재 0에서 시작한다.", S("semi", 10.5, INK), ls=1.35, sa=3),
    P("규모 추정(D-08) 전까지 이 칸은 고스트로 둔다.", S("reg", 9.5, SLT), ls=1.4)])

# ════════════════════════════════════════════════════════════════════
# 14 간지 03
# ════════════════════════════════════════════════════════════════════
divider("03", "가설 6개를\n6주 안에 판정한다",
        "데이터 10건을 12월 18일까지 받고, 판정 기준을 먼저 합의한다. 12월 22일과 1월 12일, 두 번에 나눠 결론을 낸다.",
        [(15, "가설 판정표", "part"), (16, "고스트 장표 — 가격 탄력성", "wait"), (17, "데이터 요청 10건", "part"),
         (18, "6주 검증 스프린트", "ok"), (19, "판정 기준", "part")],
        "KEY LINE 3  ·  무엇을 확인하나", "p.15 — p.19",
        "간지 원형입니다. 장표가 5장 이상이면 목록 행 높이 0.42in를 유지한 채 아래로 늘립니다(최대 6행). 섹션 번호는 텍스트이므로 '03'만 바꾸세요.")

# ════════════════════════════════════════════════════════════════════
# 15 가설 판정표 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("가설 6개 중 지지된 것은 하나뿐이고, 브리지 기여가 가장 큰 H2·H3는 아직 검증 중이거나 데이터를 기다린다", 3,
         "HYPOTHESIS REGISTER — WHAT MUST BE TRUE",
         src="주: 기여 = 2029년 매출 증분(억 원), 합계 3,760억 = 10,000 − 6,240. H6는 매출이 아니라 수익성 가드레일. 상태는 2026.11.30 기준\n출처: 성장전략 TF 가설 모델 v0.3, 데이터 요청 트래커(p.17)",
         chip_kind="part",
         notes=notes("레이아웃 02 본문 · 가설 판정표",
                     "네이티브 표입니다. 헤더 행만 슬레이트 채움, 행 구분은 0.75pt 헤어라인입니다. 상태 열의 글리프는 표 위에 얹은 도형이므로 상태가 바뀌면 같은 종류의 글리프로 교체하고, 기여 합계가 p.11 브리지와 같은지 확인하세요."))
cols = [0.6, 4.55, 1.0, 2.2, 1.45, 0.85, 1.48]
rh = [0.36] + [0.6] * 6 + [0.4]
TX, TY = ML, 1.9
tb = Table(s, TX, TY, cols, rh)
for c, h in enumerate(["ID", "가설 — 믿어야 할 것", "기여", "핵심 분석", "데이터", "판정일", "상태"]):
    tb.cell(0, c, P(h, S("med", 8.5, WHT), a="r" if c == 2 else "l"))
    tb.fill(0, c, SLT)
HYP = [("H1", "드럭스토어·편의점 확대로 대형마트 역성장을 상쇄해 오프라인 코어가 연 1.3% 성장한다", "+240", "채널별 매출 분해, 입점 효과", "D-01 · D-05", "12.22", "ok", "지지"),
       ("H2", "D2C 회원 120만 → 260만 명, 재구매율 38% → 45%로 온라인 매출이 2.2배가 된다", "+1,420", "코호트 재구매, CAC 회수 기간", "D-01 · 02 · 03", "12.22", "part", "검증 중"),
       ("H3", "베트남·인도네시아 현지 파트너 2곳으로 해외 매출이 370억 → 1,280억 원이 된다", "+910", "시장 규모, 파트너 조건 비교", "D-06 · D-07", "01.12", "wait", "데이터 대기"),
       ("H4", "펫 샴푸·탈취 카테고리에서 2029년 점유율 6.5%(시장 1.2조 원)를 얻는다", "+780", "시장 규모, 구매 의향 설문", "D-08 · D-09", "01.12", "wait", "데이터 대기"),
       ("H5", "프리미엄 비중 18% → 30%로 오프라인 평균 판가가 8.3% 오르고 물량 감소는 3% 이내다", "+410", "가격 탄력성 실험", "D-04", "12.22", "part", "검증 중"),
       ("H6", "누적 투자 1,150억 원을 쓰고도 2029년 영업이익률 9% 이상을 지킨다", "가드레일", "채널별 공헌이익", "D-10", "01.12", "wait", "데이터 대기")]
for r, (hid, hy, ctb, an, dt, dd_, g, word) in enumerate(HYP, 1):
    big_ = hid in ("H2", "H3")
    tb.cell(r, 0, P(hid, S("monob", 9.5, INK)))
    tb.cell(r, 1, P(hy, S("reg", 9.5, INK), ls=1.3))
    tb.cell(r, 2, P(ctb, S("semi", 10.5, INK) if big_ else S("reg", 10, INK if ctb != "가드레일" else MID), a="r"))
    tb.cell(r, 3, P(an, S("reg", 9, SLT), ls=1.3))
    tb.cell(r, 4, P(dt, S("mono", 8, SLT)))
    tb.cell(r, 5, P(dd_, S("mono", 8.5, INK)))
    tb.cell(r, 6, P(word, S("med", 9, INK)), ml=0.3)
    tb.hline(r, LGR, 0.75)
tb.cell(7, 0, P("", S("reg", 9, INK)))
tb.cell(7, 1, P("합계 — 2029년 10,000억 − 2025년 6,240억", S("semi", 9.5, INK)))
tb.cell(7, 2, P("+3,760", S("semi", 10.5, NAV), a="r"))
for c in range(3, 7):
    tb.cell(7, c, P("", S("reg", 9, INK)))
tb.hline(6, INK, 0.75)
tb.finalize()
for r, h_ in enumerate(HYP, 1):
    x, y, w, hh = tb.cell_xy(r, 6)
    glyph(s, x + 0.08, y + hh / 2 - 0.065, h_[6], d=0.13)
sx = sum(cols[:2]) + TX
text(s, ML, TY + sum(rh) + 0.12, 8, 0.2, P([("지지 1", S("semi", 8.5, INK)), ("  ·  검증 중 2  ·  데이터 대기 3  ·  기각 0", S("reg", 8.5, SLT))]),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 고스트 장표 원형 — 빈 프레임 위에 차트 형태·판정선만 그린 장표
# ════════════════════════════════════════════════════════════════════
s = D.slide("04 고스트 장표", notes=notes("레이아웃 04 고스트 장표",
            "빗금+점선 프레임은 레이아웃에 고정돼 있습니다. 슬라이드에는 차트 형태(흰 점선 막대), 판정선, 강조할 막대 1개, 콜아웃 A–C만 그립니다. 데이터가 도착하면 프레임 위에 네이티브 차트를 넣고 레이아웃을 '02 본문 · 액션 타이틀'로 바꾸면 빗금이 사라집니다. 제목의 [ ]는 실측값으로 교체하세요."))
fill_tf(s.shapes.title.text_frame, P("프리미엄 라인 가격을 [8]% 올려도 판매량 감소는 [3]% 이내에 그친다", T_TITLE, ls=1.08))
tracker(s, SEC[3])
kicker(s, "GHOST SLIDE — PRICE ELASTICITY TEST, H5")
chip(s, "wait")
zx0, zx1 = GX + 1.0, GX + GW - 0.45
zy = GY + 1.5
VB = [("현재가", 0), ("+4%", -1.2), ("+8%", -3.0), ("+12%", -6.5), ("+16%", -11.0)]
sc_ = 2.55 / 12
box(s, GX + 0.7, GY + 0.62, 5.6, 0.3, fill=WHT,
    paras=P([("A  ", S("monob", 8, NAV)), ("가격 인상 폭별 판매량 변화 — 점포 40곳, 12주 (%)", S("semi", 10, INK))]), inset=0.08, inset_tb=0)
line(s, zx0, zy, zx1, zy, SLT, 1.0)
box(s, zx0 - 0.62, zy - 0.12, 0.5, 0.24, fill=WHT, paras=P("0%", S("mono", 7.5, SLT), a="r"), inset=0.02, inset_tb=0)
pw = (zx1 - zx0) / 5
for i, (lab, v) in enumerate(VB):
    x = zx0 + i * pw + pw * 0.2
    w = pw * 0.6
    h = max(abs(v) * sc_, 0.04)
    box(s, x, zy, w, h, fill=WHT, line=NAV if i == 2 else MID, lw=1.25 if i == 2 else 0.75, dash="dash")
    box(s, x, zy - 0.36, w, 0.26, fill=WHT, paras=P(lab, S("semi", 9.5, INK), a="c"), inset=0, inset_tb=0)
    box(s, x + 0.05, zy + h + 0.06, w - 0.1, 0.24, fill=WHT, paras=P("[   ]", S("mono", 8.5, NAV if i == 2 else MID), a="c"), inset=0, inset_tb=0)
yj = zy + 3.0 * sc_
line(s, zx0, yj, zx1, yj, NAV, 1.25, dash="dash")
box(s, zx0, yj + 0.08, 2.5, 0.26, fill=WHT,
    paras=P([("B  ", S("monob", 8, NAV)), ("판정선 −3% (탄력성 0.4)", S("semi", 9, NAV))]), inset=0.06, inset_tb=0)
xc = zx0 + 2 * pw + pw * 0.5
box(s, zx0 + 0.6, 4.95, 2.2, 0.46, fill=WHT, line=NAV, lw=0.75,
    paras=[P([("C  ", S("monob", 8, NAV)), ("강조 막대 1개", S("semi", 9, INK))]), P("+8%만 네이비 — 제목의 수치", S("reg", 8, SLT))],
    inset=0.08, inset_tb=0.03)
line(s, zx0 + 2.8, 5.18, xc, 5.18, NAV, 0.75)
line(s, xc, 5.18, xc, zy + 3.0 * sc_ + 0.36, NAV, 0.75)
NOTE = [("필요 데이터", "D-04  POS 가격 실험 결과 — 점포 40곳, 12주, 가격대 5개"),
        ("판정 기준", "탄력성 절댓값 0.4 이하 → H5 지지\n0.8 초과 → 기각"),
        ("연결", "H5 가격·믹스 · 브리지 +410억 원(p.11) · 판정 12.22"),
        ("담당 · 기한", "마케팅전략팀 · 12월 11일"),
        ("채워지면", "빗금 프레임을 지우고 네이티브 막대 차트로 바꾼다. 제목의 [ ]를 실측값으로, 칩을 '확인'으로 올린다.")]
paras = []
for k, (h_, v) in enumerate(NOTE):
    paras.append(P(h_.upper() if False else h_, S("mono", 7.5, NAV, spc=0.6), sb=0 if k == 0 else 12, sa=3))
    paras.append(P(v, S("reg", 10, INK if k < 4 else SLT), ls=1.4))
fill_tf(s.placeholders[1].text_frame, paras)
_check_fit(paras, CR - 9.02, 4.7, label="ghost notes")
line(s, 9.02, 1.9, CR, 1.9, INK, 0.75)

# ════════════════════════════════════════════════════════════════════
# 17 데이터 요청 체크리스트 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("데이터 요청 10건 중 5건이 아직 들어오지 않았고, 그중 4건이 동남아·펫케어 가설에 걸려 있다", 3,
         "DATA REQUEST CHECKLIST — DUE 12.18 FOR STEERCO 2",
         src="주: 요청일은 모두 2026.11.30(킥오프). 기한은 영업일 기준, 12.18 이후 수령분은 01.12 최종 보고에만 반영\n출처: 성장전략 TF 데이터 요청 트래커(2026.11.30 기준)",
         chip_kind="part",
         notes=notes("레이아웃 02 본문 · 데이터 요청 체크리스트",
                     "네이티브 표 10행입니다. 상태 글리프(수령 채움·일부 반 채움·대기 빗금)는 표 위 도형이고 상단 10칸 진행 막대와 개수를 같이 맞춥니다. 가설 열의 ID는 p.15 판정표, 기한은 p.18 스프린트의 데이터 표식과 같은 값이어야 합니다."))
DREQ = [("D-01", "채널별 월 매출 36개월 (SKU 단위)", "H1 · H2", "영업기획팀", "ERP", "12.04", "ok", "수령"),
        ("D-02", "D2C 회원 코호트 · 재구매 로그", "H2", "디지털커머스팀", "CRM", "12.04", "ok", "수령"),
        ("D-03", "오픈마켓 검색 · 전환 데이터", "H2", "이커머스팀", "플랫폼 리포트", "12.09", "part", "일부"),
        ("D-04", "프리미엄 라인 가격 실험 결과 (점포 40곳)", "H5", "마케팅전략팀", "POS 실험", "12.11", "wait", "대기"),
        ("D-05", "드럭스토어 · 편의점 입점률과 회전율", "H1", "영업본부", "유통사 데이터", "12.11", "part", "일부"),
        ("D-06", "베트남 · 인도네시아 홈케어 시장 규모와 채널 구조", "H3", "해외사업팀", "외부 리서치", "12.16", "wait", "대기"),
        ("D-07", "현지 유통 파트너 후보 4곳 조건표", "H3", "해외사업팀", "현지 실사", "12.18", "wait", "대기"),
        ("D-08", "국내 펫케어 시장 규모 · 경쟁 점유율", "H4", "신사업 TF", "외부 리서치", "12.16", "wait", "대기"),
        ("D-09", "펫 오너 구매 의향 설문 원자료 (n=600)", "H4", "신사업 TF", "설문 패널", "12.18", "wait", "대기"),
        ("D-10", "채널별 공헌이익 · 물류비", "H6", "재무기획팀", "관리회계", "12.11", "part", "일부")]
# 상단 진행 막대
text(s, ML, 1.86, 3, 0.2, P([("요청 10건", S("semi", 10, INK)), ("   2026.11.30 발송", S("reg", 8.5, MID))]), wrap=False, check=False)
for k, row in enumerate(DREQ):
    frame_glyph(s, cx(4) + k * 0.36, 1.9, 0.28, 0.16, row[6])
text(s, cx(4) + 3.72, 1.86, 2.2, 0.2, P([("수령 2", S("semi", 8.5, INK)), ("  ·  일부 3  ·  대기 5", S("reg", 8.5, SLT))]),
     wrap=False, check=False)
text(s, CR - 2.6, 1.87, 2.6, 0.2, P("마감 12.18 → 2차 스티어코 12.22", S("mono", 7.5, NAV), a="r"), wrap=False, check=False)
cols = [0.65, 4.05, 0.95, 1.5, 1.55, 0.85, 1.05, 1.533]
rh = [0.34] + [0.385] * 10
tb = Table(s, ML, 2.25, cols, rh)
for c, h in enumerate(["ID", "요청 데이터", "가설", "담당", "원천", "기한", "상태", "판정 영향"]):
    tb.cell(0, c, P(h, S("med", 8.5, WHT)))
    tb.fill(0, c, SLT)
IMPACT = {"ok": "반영 완료", "part": "12.22 판정 가능", "wait": "01.12로 이월 위험"}
for r, (did, item, hy, own, src_, due, g, word) in enumerate(DREQ, 1):
    tb.cell(r, 0, P(did, S("monob", 8.5, INK)))
    tb.cell(r, 1, P(item, S("reg", 9.5, INK)))
    tb.cell(r, 2, P(hy, S("mono", 8, SLT)))
    tb.cell(r, 3, P(own, S("reg", 9, INK)))
    tb.cell(r, 4, P(src_, S("reg", 9, SLT)))
    tb.cell(r, 5, P(due, S("mono", 8.5, INK)))
    tb.cell(r, 6, P(word, S("med", 9, INK)), ml=0.28)
    imp = IMPACT[g] if not (g == "wait" and hy == "H5") else "12.22 판정 지연"
    tb.cell(r, 7, P(imp, S("reg", 8.5, MID if g == "ok" else SLT)))
    tb.hline(r, LGR, 0.75)
    if g == "wait" and hy in ("H3", "H4"):
        for c in range(8):
            tb.fill(r, c, G30)
tb.finalize()
for r, row in enumerate(DREQ, 1):
    x, y, w, hh = tb.cell_xy(r, 6)
    glyph(s, x + 0.07, y + hh / 2 - 0.06, row[6], d=0.12)

# ════════════════════════════════════════════════════════════════════
# 18 검증 스프린트 — 타임라인(마름모 마일스톤 + 페이즈 괄호 + 워크스트림)
# ════════════════════════════════════════════════════════════════════
s = body("6주 검증 스프린트 — 12월 22일에 국내 가설 셋을, 1월 12일에 나머지 셋을 판정한다", 3,
         "VALIDATION SPRINT — 2026.11.30 – 2027.01.15",
         src="주: 날짜 비례 축(1일 = 0.217in). 빗금 막대 = 계획(진행 전), 사각 표식 = 데이터 수령 기한(p.17)\n출처: 성장전략 TF 작업 계획 v0.3",
         chip_kind="ok",
         notes=notes("레이아웃 02 본문 · 검증 스프린트 타임라인",
                     "날짜에 비례하는 수평 축입니다(x = 2.75 + 일수 × 0.217in, 11.30 = 0일). 마일스톤은 마름모 0.18in — 지난 것은 슬레이트, 다음 것 1개만 네이비 채움입니다. 워크스트림 막대는 빗금(계획)으로 두고 끝난 구간만 실선으로 바꾸세요."))
TX0, TX1, DAYS = 2.75, CR, 46
xd = lambda d: TX0 + d / DAYS * (TX1 - TX0)
weeks = [(0, "W1", "11.30"), (7, "W2", "12.07"), (14, "W3", "12.14"), (21, "W4", "12.21"), (28, "W5", "12.28"), (35, "W6", "01.04"), (42, "W7", "01.11")]
for d, wk, dt in weeks:
    line(s, xd(d), 1.85, xd(d), 6.3, G60, 0.5)
    text(s, xd(d) + 0.06, 1.85, 1.2, 0.2, P([(wk + "  ", S("monob", 7.5, INK)), (dt, S("mono", 7.5, MID))]), wrap=False, check=False)
line(s, TX1, 1.85, TX1, 6.3, G60, 0.5)
for d0, d1, lab in ((0, 7, "가설 정렬"), (7, 28, "분석 · 검증"), (28, 42, "종합 · 스토리 확정"), (42, 46, "보고")):
    x0_, x1_ = xd(d0) + 0.04, xd(d1) - 0.04
    yb_ = 2.42
    line(s, x0_, yb_, x1_, yb_, SLT, 0.75)
    line(s, x0_, yb_, x0_, yb_ + 0.07, SLT, 0.75)
    line(s, x1_, yb_, x1_, yb_ + 0.07, SLT, 0.75)
    text(s, x0_, yb_ - 0.27, x1_ - x0_, 0.22, P(lab, S("med", 9, SLT), a="c"), wrap=False, check=False)
BY = 3.55
line(s, TX0, BY, TX1, BY, SLT, 0.75)
MS = [(0, "킥오프 · 데이터 요청 발송", "11.30", "done", 0), (2, "1차 스티어코 — 스토리라인 합의", "12.02", "next", 1),
      (18, "데이터 마감", "12.18", "todo", 1), (22, "2차 스티어코 — H1·H2·H5", "12.22", "todo", 0),
      (39, "분석 종료", "01.08", "todo", 1), (43, "최종 보고 — H3·H4·H6", "01.12", "todo", 0)]
for d, lab, dt, stt_, tier in MS:
    x = xd(d)
    dsz = 0.2
    fill = SLT if stt_ == "done" else (NAV if stt_ == "next" else WHT)
    ty = 2.72 if tier == 0 else 3.0
    line(s, x, ty + 0.24, x, BY - dsz / 2, LGR, 0.5)
    box(s, x - dsz / 2, BY - dsz / 2, dsz, dsz, fill=fill, line=NAV if stt_ == "next" else SLT, lw=0.75, shape="diamond")
    st = S("semi", 9.5, NAV) if stt_ == "next" else (S("semi", 9.5, INK) if tier == 0 else S("reg", 9, SLT))
    al = "r" if d == 43 else "l"
    tx = x - 3.0 + 0.0 if al == "r" else x + 0.06
    text(s, tx if al == "l" else x - 3.0, ty, 3.0 if al == "r" else 2.9, 0.24, P(lab, st, a=al), wrap=False, check=False)
    if d == 0:
        text(s, x - 0.86, BY + 0.14, 0.8, 0.18, P(dt, S("mono", 7.5, MID), a="r"), wrap=False, check=False)
    else:
        text(s, x - 0.4, BY + 0.14, 0.8, 0.18, P(dt, S("mono", 7.5, NAV if stt_ == "next" else MID), a="c"), wrap=False, check=False)
line(s, xd(0), 3.72, xd(0), 6.3, NAV, 1.0)
box(s, xd(0) - 0.4, 6.3, 0.8, 0.2, fill=NAV, paras=P("오늘", S("semi", 7.5, WHT), a="c"), inset=0, inset_tb=0)
WS = [("국내 성장", "H1 · H2 · H5", 2, 21, 22, [(4, "D-01·02"), (9, "D-03"), (11, "D-04·05")]),
      ("해외", "H3", 4, 39, 43, [(16, "D-06"), (18, "D-07")]),
      ("신사업 · 재무", "H4 · H6", 4, 39, 43, [(11, "D-10"), (16, "D-08"), (18, "D-09")])]
for k, (nm, hs, d0, d1, dv, dmk) in enumerate(WS):
    y = 4.25 + k * 0.68
    line(s, ML, y - 0.12, TX0 - 0.15, y - 0.12, LGR if k else INK, 0.75)
    text(s, ML, y - 0.04, 1.9, 0.24, P(nm, S("semi", 10.5, INK)), check=False)
    text(s, ML, y + 0.22, 1.9, 0.18, P(hs, S("mono", 7.5, SLT)), wrap=False, check=False)
    ghost(s, xd(d0), y + 0.06, xd(d1) - xd(d0), 0.2, MID, gap=0.06, hlw=0.5)
    box(s, xd(dv) - 0.09, y + 0.07, 0.18, 0.18, fill=WHT, line=NAV, lw=1.0, shape="diamond")
    for d, lab in dmk:
        box(s, xd(d) - 0.05, y - 0.08, 0.1, 0.1, fill=WHT, line=INK, lw=0.75)
        text(s, xd(d) + 0.07, y - 0.12, 0.8, 0.16, P(lab, S("mono", 6.8, SLT)), wrap=False, check=False)
legend(s, 3.35, 6.42, [("계획 — 진행 전", "ghost", MID)])
box(s, 5.1, 6.47, 0.1, 0.1, fill=WHT, line=INK, lw=0.75)
text(s, 5.28, 6.42, 1.6, 0.2, P("데이터 수령 기한", S("reg", 8, SLT)), wrap=False, check=False)
box(s, 6.62, 6.44, 0.15, 0.15, fill=WHT, line=NAV, lw=1.0, shape="diamond")
text(s, 6.85, 6.42, 1.6, 0.2, P("판정 시점", S("reg", 8, SLT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 19 판정 기준 — 기각 조건 ← 가설 → 지지 조건 (발산형 비교 다이어그램)
# ════════════════════════════════════════════════════════════════════
s = body("판정 기준을 먼저 정해 두면, 데이터가 도착하는 날 가설을 바로 지지하거나 기각할 수 있다", 3,
         "KILL CRITERIA — AGREED BEFORE THE DATA ARRIVES",
         src="주: 지지 조건은 모두 충족해야 지지, 기각 조건은 하나만 맞아도 기각. 그 사이는 '검증 중'으로 두고 추가 데이터를 요청한다\n출처: 성장전략 TF, 1차 스티어코 합의안(2026.12.02 상정)",
         chip_kind="part",
         notes=notes("레이아웃 02 본문 · 판정 기준 발산형",
                     "가운데 축에 가설, 왼쪽에 기각 조건, 오른쪽에 지지 조건을 둡니다. 가장 큰 레버(H2) 1개만 네이비 채움입니다. 조건 문장은 측정 가능한 수치 하나를 포함하게 쓰고, 기준값은 p.15 판정표·p.16 고스트 장표와 같아야 합니다."))
LX1, CX0, CX1, RX0 = 4.75, 5.05, 7.95, 8.25
text(s, ML, 1.86, LX1 - ML, 0.2, P([("기각 조건", S("semi", 10, INK)), ("  —  하나라도 맞으면", S("reg", 8.5, MID))], a="r"), wrap=False, check=False)
text(s, CX0, 1.86, CX1 - CX0, 0.2, P("가설 · 기여", S("mono", 7.5, MID, spc=0.6), a="c"), wrap=False, check=False)
text(s, RX0, 1.86, CR - RX0, 0.2, P([("지지 조건", S("semi", 10, INK)), ("  —  모두 맞아야", S("reg", 8.5, MID))]), wrap=False, check=False)
line(s, ML, 2.12, LX1, 2.12, INK, 0.75)
line(s, RX0, 2.12, CR, 2.12, INK, 0.75)
KC = [("H1", "오프라인 코어", "+240", "드럭스토어·편의점 매출 성장 연 5% 미만", "드럭스토어·편의점 연 8% 이상, 대형마트 감소 −3% 이내"),
      ("H2", "온라인 D2C", "+1,420", "D2C 12개월 재구매율 40% 미만", "재구매율 42% 이상, 신규 회원 CAC 1.8만 원 이하"),
      ("H3", "동남아", "+910", "조건 충족 파트너 후보 1곳 이하", "파트너 2곳 이상, 2029년 2개국 시장 3조 원 이상"),
      ("H4", "펫케어", "+780", "펫 오너 구매 의향 25% 미만", "구매 의향 35% 이상, 2029년 시장 1.1조 원 이상"),
      ("H5", "가격 · 믹스", "+410", "가격 탄력성 절댓값 0.8 초과", "탄력성 절댓값 0.4 이하 (+8% 가격 시 물량 −3% 이내)"),
      ("H6", "수익성", "가드레일", "2029년 영업이익률 7% 미만", "2029년 영업이익률 9% 이상, 누적 투자 1,150억 원 이내")]
y = 2.3
RHh = 0.64
for hid, nm, ctb, kill, keep in KC:
    em = hid == "H2"
    cy_ = y + RHh / 2
    box(s, CX0, y + 0.06, CX1 - CX0, RHh - 0.12, fill=NAV if em else WHT, line=None if em else INK, lw=0.75, anchor="m", inset=0.12,
        paras=P([(hid + "  ", S("monob", 9.5, WHT if em else INK)), (nm, S("semi", 10.5, WHT if em else INK)),
                 ("   " + ctb, S("mono", 8, NAV40 if em else MID))], a="c"))
    line(s, CX0, cy_, LX1 + 0.02, cy_, SLT, 1.0, tail="triangle")
    line(s, CX1, cy_, RX0 - 0.02, cy_, SLT, 1.0, tail="triangle")
    text(s, ML, y + 0.08, LX1 - ML - 0.1, RHh - 0.16, P(kill, S("reg", 10, SLT), a="r", ls=1.3), anchor="m")
    text(s, RX0 + 0.1, y + 0.08, CR - RX0 - 0.1, RHh - 0.16, P(keep, S("med" if em else "reg", 10, INK), ls=1.3), anchor="m")
    y += RHh
    line(s, ML, y, LX1, y, LGR, 0.5)
    line(s, RX0, y, CR, y, LGR, 0.5)
box(s, ML, 6.28, CW, 0.38, fill=G30)
text(s, ML + 0.15, 6.37, CW - 0.3, 0.22, P([("판정 일정   ", S("mono", 7.5, NAV, spc=0.6)),
                                            ("12.22  2차 스티어코 — H1 · H2 · H5", S("semi", 9.5, INK)),
                                            ("      01.12  최종 보고 — H3 · H4 · H6", S("semi", 9.5, INK))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 포스터: 네이비 필드 + 고스트 프레임
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 여백 · 임팩트", notes=notes("레이아웃 05 여백 · 임팩트 — 마무리 포스터",
            "왼쪽 네이비 필드(9.0in)는 슬라이드 도형입니다. 오른쪽 빗금 프레임은 '아직 채우지 않은 결론'을 뜻하는 시그니처 고스트 프레임이며, 최종본에서는 실측 결론 수치로 바꿉니다. 오른쪽 흰 띠에는 다음 일정·연락처·문서 정보만 둡니다."))
box(s, 0, 0, 9.0, 7.5, fill=NAV)
box(s, 0.35, 0.35, 8.3, 6.8, line=NAV40, lw=0.75, dash="dash")
hatch(s, 5.35, 0.75, 2.95, 6.0, NAV80, gap=0.12, lw=0.6)
box(s, 5.35, 0.75, 2.95, 6.0, line=WHT, lw=1.25, dash="dash")
box(s, 5.55, 3.2, 2.55, 1.1, fill=NAV, paras=[P("[ 2029 ]", S("mono", 9, NAV40, spc=1.0), a="c", sa=2),
                                            P([("10,000", S("semi", 30, WHT, spc=-1.0)), ("억 원", S("semi", 13, NAV40))], a="c")],
    inset=0, inset_tb=0.04)
text(s, 0.75, 0.72, 4, 0.2, P("HARAM LIVING  —  GHOST DECK v0.3", S("mono", 8, WHT, spc=1.2)), wrap=False, check=False)
text(s, 0.72, 1.45, 4.6, 3.6, P("빈칸은\n데이터로\n채운다.", S("semi", 64, WHT, spc=-2.5), ls=1.0), wrap=False, check=False)
text(s, 0.75, 5.35, 4.4, 0.9, P("2027년 1월 12일 최종 보고에서 가설 6개를 판정하고, 1조 원 경로의 빗금을 실선으로 바꾼다.",
                                S("reg", 12, NAV40), ls=1.45))
RX = 9.55
text(s, RX, 0.72, 3, 0.2, P("NEXT", S("mono", 7.5, NAV, spc=1.0)), wrap=False, check=False)
line(s, RX, 0.98, CR, 0.98, INK, 0.75)
nxt = [("12.02", "1차 스티어코", "스토리라인 · 판정 기준 합의", True), ("12.18", "데이터 마감", "요청 10건", False),
       ("12.22", "2차 스티어코", "H1 · H2 · H5 판정", False), ("01.12", "최종 보고", "H3 · H4 · H6 판정", False)]
yy = 1.1
for dt, ev, sub, on in nxt:
    box(s, RX, yy + 0.1, 0.13, 0.13, fill=NAV if on else WHT, line=NAV if on else SLT, lw=0.75, shape="diamond")
    text(s, RX + 0.25, yy + 0.04, 0.6, 0.22, P(dt, S("mono", 9, NAV if on else INK)), wrap=False, check=False)
    text(s, RX + 0.95, yy + 0.02, CR - RX - 0.95, 0.24, P(ev, S("semi", 10.5, INK)), check=False)
    text(s, RX + 0.95, yy + 0.28, CR - RX - 0.95, 0.2, P(sub, S("reg", 8.5, SLT)), check=False)
    yy += 0.66
    line(s, RX, yy, CR, yy, LGR, 0.5)
info = [("CONTACT", "하람생활 성장전략 TF\nstrategy@haram.example"), ("DOCUMENT", "HR-GD-2026-03  ·  v0.3\n2026년 11월 30일"),
        ("CLASSIFICATION", "대외비 — 스티어코 위원 한정\n수치는 데이터 반영 전 가설값")]
yy = 4.25
for k, v in info:
    text(s, RX, yy, 3, 0.16, P(k, T_LBL), wrap=False, check=False)
    text(s, RX, yy + 0.2, CR - RX, 0.46, P(v, S("reg", 9.5, INK), ls=1.35), check=False)
    yy += 0.82

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
