# -*- coding: utf-8 -*-
"""ppt-startup-pitch-colorful — renewal v5 네이티브 템플릿 (21장).
가상 스타트업 '모락랩스'(외식 매장 AI 식자재 발주 SaaS)의 시리즈 A 피치덱.
실행: python3 build.py  → template.pptx
"""
import os, sys, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
INK, WHT, SURF, BRD = "15161B", "FFFFFF", "F4F6FF", "E5E7F0"
MUT, FNT = "5D5E66", "9A9BA3"                      # ink 틴트
IND, COR, AMB, MIN, VIO = "5B5BFF", "FF5C8A", "FFB020", "15C39A", "9B5BFF"
IND_T1, IND_T2, IND_T3, IND_L, IND_S = "EEEEFF", "D6D6FF", "ADADFF", "7C7CFF", "4444BF"
COR_T1, COR_T2, COR_L, COR_S = "FFEFF3", "FFD6E2", "FF7DA1", "CC4A6E"
AMB_T1, AMB_T2, AMB_S = "FFF7E9", "FFE7BC", "996A13"
MIN_T1, MIN_T2, MIN_L, MIN_S = "E8F9F5", "B9EDE1", "44CFAE", "0F896C"

THEME = {
    "name": "Startup Pitch Colorful",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": SURF, "accent1": IND, "accent2": COR,
               "accent3": AMB, "accent4": MIN, "accent5": VIO, "accent6": IND_S,
               "hlink": IND, "folHlink": VIO},
    "major": "Pretendard ExtraBold", "minor": "Pretendard",
}

# ── 폰트 키 (Poppins 라틴 + Pretendard 한글) ──────────────────────────────
PX = face("poppins", 800, ea="pretendard")   # 거대 숫자·워드마크
P6 = face("poppins", 600, ea="pretendard")   # 알약 라벨·차트 수치
P5 = face("poppins", 500, ea="pretendard")   # 바닥글

# ── 그리드: 12열, 여백 0.75in, 거터 0.2in ───────────────────────────────
ML, CW = 0.75, 11.833
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12
DX = 6.35            # 간지 우측 텍스트 시작


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


T_HEAD = S("bold", 26, INK, spc=-0.5)
T_LBL = S("semi", 10.5, MUT)
T_BODY = S("reg", 12, INK)
T_DESC = S("reg", 10.5, MUT)

CH = [("01", "문제와 해결", COR, COR_L, COR_S, COR_T1),
      ("02", "시장과 성장", MIN, MIN_L, MIN_S, MIN_T1),
      ("03", "팀과 투자", IND, IND_L, IND_S, IND_T1)]

D = Deck(THEME)
D.prs.core_properties.title = "스타트업 피치 컬러풀 — 시리즈 A 피치덱 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "PITCH 01 표지", 5: "PITCH 02 헤드라인", 2: "PITCH 03 챕터 간지", 6: "PITCH 04 임팩트",
                1: "PITCH 05 다크 헤드라인"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1400")
bg(D.prs.slide_master, WHT)

# 다크 장(ink 바탕)용 ink 명도 단계
DK_SURF, DK_RULE, DK_LINE = "1E1F24", "34353C", "444549"


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts["PITCH 01 표지"]
bg(lo, IND)
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 2.35, 6.3, 1.75, 46, "xbold", WHT,
                  spc=-1.5, ls=1.08, prompt="한 문장 약속 (2줄 이내)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.35, 5.6, 0.8, 15, "reg", IND_T2,
                  ls=1.4, prompt="회사명 · 라운드 · 한 줄 설명")
lo = D.layouts["PITCH 02 헤드라인"]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.0, 11.3, 1.0, 26, "bold", INK, spc=-0.5, ls=1.12,
                  prompt="결론을 말하는 헤드라인 — 숫자 하나를 넣는다 (최대 2줄)")
lo = D.layouts["PITCH 05 다크 헤드라인"]
bg(lo, INK)
for ph in list(lo.placeholders):
    if ph.placeholder_format.type not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
        ph._element.getparent().remove(ph._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.0, 11.3, 1.0, 26, "bold", WHT, spc=-0.5, ls=1.12,
                  prompt="결론을 말하는 헤드라인 — 숫자 하나를 넣는다 (최대 2줄)")
lo = D.layouts["PITCH 03 챕터 간지"]
bg(lo, IND)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.25, 6.4, 0.85, 48, "xbold", WHT, spc=-1.8, ls=1.0,
                  prompt="챕터 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 2.22, 5.5, 0.85, 14, "reg", WHT, ls=1.45,
                  prompt="이 챕터가 답하는 질문 1~2문장")

# 레이아웃 크롬: 워드마크 바닥글 + 쪽 번호 필드
sc = D.scratch()


def _footer(lname, x0, ink=INK, faint=FNT, mark=True):
    if mark:
        D.move_to_layout(text(sc, x0, 7.0, 5.2, 0.2, P([("morak", S(PX, 9, ink, spc=-0.2)), (".", S(PX, 9, COR)),
                                                       ("     Series A  ·  2026.11  ·  Confidential", S(P5, 7.5, faint, spc=0.3))]),
                              wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, 6.99, 0.6, 0.2, S(P6, 9, ink)), lname)


for lname in ("PITCH 02 헤드라인", "PITCH 04 임팩트"):
    _footer(lname, ML)
_footer("PITCH 05 다크 헤드라인", ML, ink=WHT, faint=FNT)
_footer("PITCH 03 챕터 간지", ML, mark=False)


# ── 공용 컴포넌트 ─────────────────────────────────────────────────────
def pill(s, x, y, runs, h=0.28, fill=WHT, line_c=None, lw=0.75, padx=0.13, align="l", dot=None, tri=None, name=None,
         alpha=None):
    """알약 배지. runs=(text, st) 또는 [(text, st), ...]. dot/tri = 앞에 붙는 색 점/삼각형. 반환 (x, w)."""
    if isinstance(runs, tuple):
        runs = [runs]
    tw = text_fit_w([P(runs)]) + 0.05
    lead = 0.17 if (dot or tri) else 0.0
    w = tw + 2 * padx + lead
    if align == "r":
        x -= w
    elif align == "c":
        x -= w / 2
    b = box(s, x, y, w, h, fill=fill, line=line_c, lw=lw, shape="round", adj=[0.5],
            paras=P(runs, a="l" if lead else "c"), inset=0, inset_tb=0, check=False, name=name)
    tf = b.text_frame
    tf.word_wrap = False
    tf.margin_left, tf.margin_right = E(padx + lead), E(padx)
    if alpha is not None:
        set_fill(b, fill, alpha=alpha)
    if dot:
        box(s, x + padx, y + h / 2 - 0.045, 0.09, 0.09, fill=dot, shape="oval")
    if tri:
        col, up = tri
        box(s, x + padx, y + h / 2 - 0.045, 0.1, 0.085, fill=col, shape="tri", rot=0 if up else 180)
    return x, w


def chapter_tag(s, k, dark=False):
    num, name, col = CH[k][0], CH[k][1], CH[k][2]
    pill(s, ML, 0.5, [(num + "   ", S(P6, 8.5, FNT, spc=0.4)), (name, S("semi", 9, WHT if dark else INK))], h=0.3,
         fill=None if dark else WHT, line_c=DK_LINE if dark else BRD, dot=col)


def progress(s, k, dark=False):
    w, g = 0.42, 0.07
    x0 = CR - (3 * w + 2 * g)
    for i in range(3):
        box(s, x0 + i * (w + g), 0.615, w, 0.07, fill=CH[i][2] if i <= k else (DK_LINE if dark else BRD),
            shape="round", adj=[0.5])


def source(s, txt, y=6.6, dark=False):
    text(s, ML, y, 9.6, 0.34, [P(l, S("reg", 7.5, FNT if dark else MUT), ls=1.2) for l in txt.split("\n")])


def hslide(title, k, notes, src=None, kicker=None, dark=False):
    s = D.slide("PITCH 05 다크 헤드라인" if dark else "PITCH 02 헤드라인", notes)
    para = P(title, S("bold", 26, WHT if dark else INK, spc=-0.5), ls=1.12)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, 11.3, 1.0, label="title")
    if kicker:
        pill(s, ML, 0.5, (kicker, S(P6, 8.5, INK, spc=0.8)), h=0.3, fill=WHT, line_c=BRD)
    else:
        chapter_tag(s, k, dark)
        progress(s, k, dark)
    if src:
        source(s, src, dark=dark)
    return s


# ── 시그니처 모티프: 24시간 다이얼 ──────────────────────────────────────
# 동심원 + 96눈금(15분 간격, 시각 눈금 24개 강조) + '밤의 호'(21:40→07:00).
# 표지(밤)·간지(챕터 진행 호)·한 문장 소개·투자 요청 도넛(24개월 눈금)·마무리(아침)에 변주한다.
import math


def tang(t):
    """시각(시간) → OOXML 각도(0=3시, 시계방향). 0시 = 12시 방향."""
    return (-90 + t * 15) % 360


def dial(s, cxp, cyp, R, col=WHT, ring_a=0.22, tick_a=0.55, rings=(1.0, 0.64, 0.4), discs=(), labels=None,
         lab_col=None, n=96, band=(0.875, 0.93), lab_r=None):
    for k, a in discs:
        r = R * k
        set_fill(box(s, cxp - r, cyp - r, 2 * r, 2 * r, fill=col, shape="oval"), col, alpha=a)
    for k in rings:
        r = R * k
        line_alpha(box(s, cxp - r, cyp - r, 2 * r, 2 * r, fill=None, line=col, lw=0.75, shape="oval"), ring_a)
    step = n // 24
    for i in range(n):
        ang = math.radians(-90 + i * 360 / n)
        hour, quart = i % step == 0, i % (n // 4) == 0
        r1 = R * (band[0] - 0.035 if quart else band[0] if hour else band[0] + 0.025)
        r2 = R * band[1]
        ln = line(s, cxp + r1 * math.cos(ang), cyp + r1 * math.sin(ang), cxp + r2 * math.cos(ang),
                  cyp + r2 * math.sin(ang), col, 1.5 if quart else 1.0 if hour else 0.5)
        line_alpha(ln, tick_a if hour else tick_a * 0.6)
    for t, lab in (labels or []):
        ang = math.radians(-90 + t * 15)
        rr = R * (lab_r or band[0] - 0.11)
        text(s, cxp + rr * math.cos(ang) - 0.4, cyp + rr * math.sin(ang) - 0.11, 0.8, 0.22,
             P(lab, S(P6, 8.5, lab_col or col, spc=1.0), a="c"), wrap=False, check=False)


def arc_deg(s, cxp, cyp, r, a1, a2, col, th, alpha=None, caps=True):
    """중심선 반지름 r, 두께 th의 호(블록 호). a1→a2 시계방향(도, 0=3시). caps=둥근 끝."""
    D_ = 2 * r + th
    a = box(s, cxp - D_ / 2, cyp - D_ / 2, D_, D_, fill=col, shape="arc",
            adj=[(a1 % 360) * 0.6, (a2 % 360) * 0.6, th / D_])
    if alpha is not None:
        set_fill(a, col, alpha=alpha)
    if caps:
        for ang in (a1, a2):
            rad = math.radians(ang)
            c = box(s, cxp + r * math.cos(rad) - th / 2, cyp + r * math.sin(rad) - th / 2, th, th, fill=col, shape="oval")
            if alpha is not None:
                set_fill(c, col, alpha=alpha)
    return a


def dial_pt(cxp, cyp, r, t):
    rad = math.radians(-90 + t * 15)
    return cxp + r * math.cos(rad), cyp + r * math.sin(rad)


def big(s, x, cap_top, w, runs, size, a="l", name=None):
    """Poppins 거대 숫자. cap_top = 숫자 윗선 y (PowerPoint 렌더 실측으로 역산, cap 높이 0.709em)."""
    top = cap_top - 0.175 * size / 72   # PowerPoint 실측: cap top = 상자 위 + 0.175em
    return text(s, x, top, w, 1.5 * size / 72, P(runs, a=a, ls=1.0), wrap=False, check=False, name=name)


def rule(s, x1, x2, y, color=BRD, w=0.75):
    return line(s, x1, y, x2, y, color, w)


def kv_rows(s, x, y, w, rows, rh=0.44, vst=None, lst=None, first_rule=True):
    """라벨–값 행. rows=[(label, value)]."""
    vst = vst or S(P6, 12, INK)
    lst = lst or S("reg", 10.5, MUT)
    if first_rule:
        rule(s, x, x + w, y)
    for i, (k, v) in enumerate(rows):
        yy = y + i * rh
        text(s, x, yy + (rh - 0.24) / 2, w * 0.55, 0.24, P(k, lst), wrap=False, check=False)
        text(s, x + w * 0.4, yy + (rh - 0.26) / 2, w * 0.6, 0.26, P(v, vst, a="r"), wrap=False, check=False)
        rule(s, x, x + w, yy + rh)


C15 = "http://schemas.microsoft.com/office/drawing/2012/chart"


def pillify(lbls, fill, line_c=None):
    """차트 데이터 레이블(c:dLbls 또는 c:dLbl)을 알약 모양으로: c:spPr 채움 + c15:spPr roundRect 형상."""
    old = lbls.find(qn("c:spPr"))
    if old is not None:
        lbls.remove(old)
    sp = etree.Element(qn("c:spPr"))
    sf = etree.SubElement(sp, qn("a:solidFill"))
    etree.SubElement(sf, qn("a:srgbClr")).set("val", fill)
    ln = etree.SubElement(sp, qn("a:ln"))
    if line_c:
        ln.set("w", "9525")
        lf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(lf, qn("a:srgbClr")).set("val", line_c)
    else:
        etree.SubElement(ln, qn("a:noFill"))
    anchor = None
    for tag in ("c:txPr", "c:dLblPos", "c:showLegendKey", "c:showVal"):
        anchor = lbls.find(qn(tag))
        if anchor is not None:
            break
    anchor.addprevious(sp)
    txPr = lbls.find(qn("c:txPr"))
    if txPr is not None:
        bp = txPr.find(qn("a:bodyPr"))
        for k, v in (("wrap", "none"), ("lIns", "82296"), ("tIns", "27432"), ("rIns", "82296"),
                     ("bIns", "27432"), ("anchor", "ctr")):
            bp.set(k, v)
        if bp.find(qn("a:spAutoFit")) is None:
            etree.SubElement(bp, qn("a:spAutoFit"))
    el = lbls.find(qn("c:extLst"))
    if el is None:
        el = etree.SubElement(lbls, qn("c:extLst"))
    ext = etree.SubElement(el, qn("c:ext"))
    ext.set("uri", "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}")
    c15sp = etree.SubElement(ext, "{%s}spPr" % C15, nsmap={"c15": C15})
    geom = etree.SubElement(c15sp, qn("a:prstGeom"))
    geom.set("prst", "roundRect")
    av = etree.SubElement(geom, qn("a:avLst"))
    gd = etree.SubElement(av, qn("a:gd"))
    gd.set("name", "adj")
    gd.set("fmla", "val 50000")


def chart_text(ch):
    chart_fonts(ch, ea="Pretendard Medium", latin="Poppins Medium")


def pie_shape(s, cxp, cyp, r, a0, a1, fill):
    """원점(cxp, cyp) 반지름 r의 부채꼴. 각도: 0=3시, 시계방향(도)."""
    return box(s, cxp - r, cyp - r, 2 * r, 2 * r, fill=fill, shape="pie", adj=[a0 * 0.6, a1 * 0.6])


def capsule_note(s, x, y, w, time_, title, sub, dotc, h=0.78):
    """알림 캡슐 — 제품 화면 조각을 추상화한 표지 모티프."""
    box(s, x, y, w, h, fill=WHT, shape="round", adj=[0.5])
    box(s, x + 0.27, y + h / 2 - 0.06, 0.12, 0.12, fill=dotc, shape="oval")
    text(s, x + 0.55, y + 0.13, w - 0.7, 0.3, P([(time_ + "   ", S(P6, 9, MUT)), (title, S("semi", 11.5, INK))]),
         wrap=False, check=False)
    text(s, x + 0.55, y + 0.43, w - 0.7, 0.24, P(sub, S("reg", 9, MUT)), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 밤의 인디고 원 + 알림 캡슐
# ════════════════════════════════════════════════════════════════════
s = D.slide("PITCH 01 표지", notes="[레이아웃 PITCH 01 표지 · 밤] 인디고 풀블리드 위 24시간 다이얼이 시그니처입니다. 코랄 호는 '밤의 창'(21:40 발주안 → 07:00 입고)이고 양 끝 점이 두 시각을 가리킵니다. 제품의 핵심 시각이 다르면 tang(시각)으로 호의 각도만 바꾸고, 알림 캡슐 두 개의 문구를 같은 순간으로 맞추세요. 제목·부제는 플레이스홀더입니다.")
fill_tf(s.shapes.title.text_frame, P("사장님이 잠든 사이,\n내일 장보기가 끝난다", S("xbold", 44, WHT, spc=-1.8), ls=1.08))
fill_tf(s.placeholders[1].text_frame, P("모락랩스 시리즈 A 투자 제안서\n외식 매장 AI 식자재 발주·재고 플랫폼", S("reg", 15, IND_T2), ls=1.4))
CVX, CVY, CVR = 10.05, 3.75, 3.9
dial(s, CVX, CVY, CVR, WHT, ring_a=0.28, tick_a=0.6, rings=(1.0, 0.62, 0.38), discs=((0.62, 0.07), (0.38, 0.08)),
     labels=((0, "00"), (12, "12")), lab_col=IND_T2, lab_r=0.5)
AR = CVR * 0.76
arc_deg(s, CVX, CVY, AR, tang(7), tang(21 + 40 / 60), WHT, 0.05, alpha=0.18, caps=False)
arc_deg(s, CVX, CVY, AR, tang(21 + 40 / 60), tang(7), COR, 0.16)
for t, col, lab, dx, dy in ((21 + 40 / 60, COR, "21:40", -0.98, -0.13), (7, AMB, "07:00", -0.35, 0.27)):
    px, py = dial_pt(CVX, CVY, AR, t)
    box(s, px - 0.2, py - 0.2, 0.4, 0.4, fill=col, line=IND, lw=3.0, shape="oval")
    text(s, px + dx, py + dy, 0.7, 0.26, P(lab, S(P6, 11, WHT, spc=0.6), a="r" if t > 12 else "c"), wrap=False, check=False)
capsule_note(s, 8.3, 3.05, 3.7, "21:40", "내일 발주안이 준비됐어요", "23개 품목 · 거래처 4곳 · 412,800원", COR)
capsule_note(s, 8.8, 4.0, 3.2, "22:00", "승인 완료", "거래처 4곳에 주문을 보냈어요", MIN)
text(s, ML, 0.62, 3, 0.45, P([("morak", S(PX, 22, WHT, spc=-0.6)), (".", S(PX, 22, COR))]), wrap=False, check=False)
_, w1 = pill(s, ML, 1.75, ("SERIES A", S(P6, 9, IND, spc=1.6)), h=0.32, fill=WHT, padx=0.16)
pill(s, ML + w1 + 0.1, 1.75, ("2026.11", S(P6, 9, WHT, spc=1.0)), h=0.32, fill=None, line_c=IND_T3, padx=0.16)
text(s, ML, 6.42, 6, 0.26, P([("정하린 대표이사", S("semi", 11, WHT)), ("    harin@morak.example", S(P5, 10, IND_T2))]),
     wrap=False, check=False)
text(s, ML, 6.72, 6, 0.2, P("CONFIDENTIAL  ·  투자 검토 목적 외 배포·복제 금지", S(P5, 8, IND_T3, spc=0.8)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 챕터 색 체계 소개
# ════════════════════════════════════════════════════════════════════
s = hslide("세 가지 질문에 차례로 답한다", None, kicker="CONTENTS",
           notes="[레이아웃 PITCH 02 헤드라인 · 목차] 챕터마다 고유 색(01 코랄·02 민트·03 인디고)을 배정하고, 그 색이 이후 모든 슬라이드의 챕터 태그와 진행 막대에 쓰입니다. 챕터가 4개가 되면 앰버를 추가하되 행 높이를 1.0in로 줄이세요. 오른쪽 숫자는 시작–끝 쪽 번호입니다.")
rows = [("01", "문제와 해결", "점주는 무엇을 잃고 있고, 모락은 그것을 어떻게 없애는가", "05–08", COR),
        ("02", "시장과 성장", "시장은 얼마나 크고, 모락은 얼마나 빨리 크고 있는가", "10–15", MIN),
        ("03", "팀과 투자", "누가 해내고, 120억 원으로 어디까지 가는가", "17–20", IND)]
y0, rh = 2.4, 1.28
rule(s, ML, CR, y0, INK, 1.0)
for i, (n, t, q, pg, col) in enumerate(rows):
    y = y0 + i * rh
    big(s, ML, y + 0.395, 1.6, [(n, S(PX, 50, col, spc=-1.5))], 50)
    text(s, cx(2), y + 0.44, span(4), 0.42, P(t, S("xbold", 24, INK, spc=-0.6)), check=False)
    text(s, cx(6), y + 0.53, span(4) + 0.4, 0.3, P(q, S("reg", 13, MUT), ls=1.2))
    text(s, CR - 1.2, y + 0.52, 1.2, 0.3, P(pg, S(P6, 12, INK), a="r"), wrap=False, check=False)
    rule(s, ML, CR, y + rh)

# ════════════════════════════════════════════════════════════════════
# 03 한 문장 소개 (임팩트)
# ════════════════════════════════════════════════════════════════════
s = D.slide("PITCH 04 임팩트", notes="[레이아웃 PITCH 04 임팩트 · 한 문장] 회사를 한 문장(2줄)으로 말하는 장입니다. 핵심 구절 하나만 인디고로 칠하고, 아래 근거 문장의 숫자는 인디고 SemiBold로 강조합니다. 우상단 사분원·코랄 점은 위치를 바꾸지 말고 색만 챕터에 맞춰 바꿀 수 있습니다.")
pill(s, ML, 1.5, ("ONE-LINER", S(P6, 8.5, INK, spc=0.8)), h=0.3, fill=WHT, line_c=BRD, dot=COR)
text(s, ML, 2.05, 10.6, 1.9, [P("모락은 외식 매장의 식자재 발주를", S("xbold", 40, INK, spc=-1.2), ls=1.18),
                             P([("매일 밤 AI가 대신 끝내는", S("xbold", 40, IND, spc=-1.2)),
                                (" 플랫폼입니다.", S("xbold", 40, INK, spc=-1.2))], ls=1.18)])
B = S("reg", 16, INK)
H = S("semi", 16, IND)
text(s, ML, 4.4, 8.4, 1.0, P([("2026년 9월 말 유료 매장 ", B), ("2,400곳", H), (", ARR ", B), ("50.4억 원", H),
                              (". 1년 전보다 ", B), ("4.2배", H), (" 커졌고, 도입 매장의 발주 시간은 하루 ", B),
                              ("84분에서 12분", H), ("으로 줄었다.", B)], ls=1.5))
OLX, OLY, OLR = 13.25, 3.9, 2.45
dial(s, OLX, OLY, OLR, IND, ring_a=0.35, tick_a=0.7, rings=(1.0, 0.62), discs=((0.62, 0.06),))
arc_deg(s, OLX, OLY, OLR * 0.76, tang(21 + 40 / 60), tang(7), COR, 0.12)
px_, py_ = dial_pt(OLX, OLY, OLR * 0.76, 21 + 40 / 60)
box(s, px_ - 0.15, py_ - 0.15, 0.3, 0.3, fill=COR, line=WHT, lw=2.5, shape="oval")
text(s, px_ - 0.4, py_ + 0.22, 0.8, 0.24, P("21:40", S(P6, 10, COR_S, spc=0.6), a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════


def divider(k, title, summary, items, pages, notes):
    s = D.slide("PITCH 03 챕터 간지", notes)
    num, name, col, light, shade, tint = CH[k]
    txt = WHT if col == IND else INK
    bg(s, col)
    # 다이얼 변주: 챕터 진행 호 (덱 전체 = 한 바퀴, 챕터 = 120°)
    GX, GY, GR = 11.15, 3.75, 3.85
    dial(s, GX, GY, GR, WHT, ring_a=0.3, tick_a=0.55, rings=(1.0, 0.5), discs=((0.5, 0.1),))
    rr = GR * 0.74
    trk = box(s, GX - rr, GY - rr, 2 * rr, 2 * rr, fill=None, line=WHT, lw=11, shape="oval")
    line_alpha(trk, 0.2)
    for j in range(3):
        a1, a2 = -90 + 120 * j + 4, -90 + 120 * (j + 1) - 4
        if j < k:
            arc_deg(s, GX, GY, rr, a1, a2, WHT, 0.155, alpha=0.5, caps=False)
        elif j == k:
            arc_deg(s, GX, GY, rr, a1, a2, WHT, 0.155)
    text(s, GX - 1.5, GY - 0.5, 3.0, 0.7, P(pages, S(PX, 40, WHT, spc=-1.2), a="c"), wrap=False, check=False)
    text(s, GX - 1.5, GY + 0.25, 3.0, 0.24, P("PAGES", S(P6, 9, WHT, spc=3.0), a="c"), wrap=False, check=False)
    # 거대 번호 — 아래로 잘려 나가는 크롭
    big(s, 0.42, 4.3, 6.4, [(num, S(PX, 360, WHT, spc=-14))], 360, name="chapter-number")
    text(s, ML, 0.85, 5, 0.25, P([(f"CHAPTER {num}", S(P6, 10, txt, spc=2.8)), ("   /  03", S(P6, 10, txt, spc=2.0))]),
         wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S("xbold", 48, txt, spc=-1.8)))
    fill_tf(s.placeholders[1].text_frame, P(summary, S("reg", 14, txt), ls=1.45))
    _check_fit(P(summary, S("reg", 14, txt), ls=1.45), 5.5, 0.85, label="divider summary")
    x, y = ML, 3.2
    for pg, t in items:
        runs = [(pg + "  ", S(P6, 9, txt, spc=0.4)), (t, S("semi", 9.5, txt))]
        w = text_fit_w([P(runs)]) + 0.05 + 0.28
        if x + w > 6.9:
            x, y = ML, y + 0.4
        pill(s, x, y, runs, h=0.32, fill=WHT, alpha=0.16 if col == IND else 0.3, padx=0.14)
        x += w + 0.08
    return s


# ════════════════════════════════════════════════════════════════════
# 04 간지 — 01 문제와 해결
# ════════════════════════════════════════════════════════════════════
divider(0, "문제와 해결", "점주는 매일 밤 재고를 세고 거래처에 문자를 돌린다. 모락은 그 시간을 승인 한 번으로 줄인다.",
        [("05", "점주가 매일 잃는 것"), ("06", "모락의 하룻밤"), ("07", "발주안 화면"), ("08", "도입 매장의 6개월")], "05–08",
        notes="[레이아웃 PITCH 03 챕터 간지] 배경은 챕터 색 풀블리드(01 코랄·02 민트·03 인디고), 글자는 코랄·민트 위 ink, 인디고 위 흰색. 다이얼의 흰 호는 덱 전체에서 이 챕터가 차지하는 구간(챕터당 120°)이고 지난 챕터는 반투명입니다. 360pt 번호는 아래로 잘리게 둔 의도된 크롭입니다.")

# ════════════════════════════════════════════════════════════════════
# 05 문제 — 큰 숫자 1개 + 근거 행
# ════════════════════════════════════════════════════════════════════
s = hslide("점주는 식자재 구매액의 11%를 버리고, 발주에만 매일 84분을 쓴다", 0,
           src="주: 외식 점주 설문(n=1,200, 2026년 3월), 월 매출 2,000만~1억 원 매장 평균. 폐기 사유 비중은 폐기 금액 기준\n출처: 모락랩스 점주 실태 조사(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 문제 큰 숫자] 쇼피스 장. 왼쪽은 문제를 대표하는 숫자 하나(Poppins ExtraBold 250pt, 챕터 색, 9pt 캡션과 극단 대비)와 비율 캡슐 막대, 오른쪽은 같은 문제의 다른 비용 3행입니다. 숫자를 바꾸면 캡슐 막대의 앞쪽(밝은) 막대 폭을 비율에 맞추세요. 행은 카드로 감싸지 않습니다.")
LW = span(5)
text(s, ML, 2.38, LW, 0.26, P([("THE PROBLEM", S(P6, 9, COR_S, spc=2.6)), ("    식자재 구매액 중 버려지는 비율", T_LBL)]),
     wrap=False, check=False)
big(s, ML - 0.12, 2.82, LW + 0.6, [("11", S(PX, 250, COR, spc=-10)), ("%", S(PX, 140, COR, spc=-4))], 250, name="hero-number")
bw_, bx_ = 4.75, ML
box(s, bx_, 5.55, bw_, 0.3, fill=COR, shape="round", adj=[0.5])
box(s, bx_, 5.55, bw_ * 0.89 + 0.15, 0.3, fill=IND_T2, shape="round", adj=[0.5])
text(s, bx_ + 0.16, 5.58, 2, 0.24, P("사용 89%", S("semi", 9, IND_S)), wrap=False, check=False)
text(s, bx_ + bw_ - 2.6, 5.92, 2.6, 0.22, P("폐기 11% · 월 130만 원", S("semi", 9, COR_S), a="r"), wrap=False, check=False)
text(s, ML, 6.18, 5.6, 0.22, P("월 식자재 구매 1,180만 원 매장 기준. 폐기 사유는 유통기한 경과 54%, 과잉 발주 31%",
                              S("reg", 9, MUT)), wrap=False, check=False)
rx, rw = cx(6) + 0.2, CR - cx(6) - 0.2
text(s, rx, 2.4, rw, 0.26, P("그리고 매일 반복되는 비용", T_LBL), wrap=False, check=False)
rule(s, rx, CR, 2.74, INK, 1.0)
pains = [("84분", "마감 뒤 재고를 세고, 거래처마다 전화·문자로 주문한다",
          "거래처 평균 4.3곳, 품목 46개. 월 26일 영업이면 36시간이다."),
         ("4.0%", "인기 메뉴가 떨어져 놓치는 매출",
          "주 2.1회 품절. 월 매출 4,000만 원 매장이면 160만 원이다."),
         ("9%", "같은 품목도 거래처마다 단가가 다르다",
          "거래처 간 단가 차이 평균 9%. 비교할 시간이 없어 늘 쓰던 곳에 주문한다.")]
yy = 2.92
tx_ = rx + 1.75
for i, (num, head, desc) in enumerate(pains):
    hs, ds = S("bold", 13.5, INK), S("reg", 10.5, MUT)
    hh = _check_fit(P(head, hs, ls=1.25), CR - tx_, 5) / 72
    dh = _check_fit(P(desc, ds, ls=1.35), CR - tx_, 5) / 72
    big(s, rx, yy + 0.08, 1.7, [(num, S(PX, 30, INK, spc=-1))], 30)
    text(s, tx_, yy, CR - tx_, hh + 0.02, P(head, hs, ls=1.25), check=False)
    text(s, tx_, yy + hh + 0.06, CR - tx_, dh + 0.02, P(desc, ds, ls=1.35), check=False)
    yy += max(hh + dh + 0.06, 0.62) + 0.2
    if i < 2:
        rule(s, rx, CR, yy - 0.1)

# ════════════════════════════════════════════════════════════════════
# 06 해결 — 하룻밤 파이프라인 (시간축 프로세스)
# ════════════════════════════════════════════════════════════════════
s = hslide("POS 마감부터 다음 날 입고까지, 점주가 하는 일은 승인 한 번이다", 0,
           src="주: 시각은 21:30 마감 매장 기준 예시. 승인 소요 시간은 2026년 9월 도입 매장 평균\n출처: 모락랩스 제품 로그(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 시간축 프로세스] 굵은 둥근 트랙 위에 단계 점을 놓고, 사람이 개입하는 단계 하나만 코랄 점+링으로 표시합니다. 점 위는 시각 알약, 아래는 단계명과 설명. 단계가 6개를 넘으면 설명을 2줄로 줄이고, 긴 공백 구간은 점선 트랙으로 처리하세요.")
TY = 3.85
xs = [1.65, 3.6, 5.55, 7.5, 9.45, 11.68]
steps = [("21:30", "판매 데이터 수집", "POS 마감과 동시에 메뉴별 판매량과 남은 재고를 가져온다", "자동", IND),
         ("21:35", "내일 수요 예측", "요일·날씨·예약·주변 행사를 넣어 품목별 사용량을 계산한다", "자동", IND),
         ("21:40", "발주안 생성", "재고를 빼고 거래처별 최소 주문·단가를 비교해 묶는다", "자동", IND),
         ("22:00", "점주 승인", "앱에서 수량을 확인하고 한 번 누른다. 평균 4분", "점주", COR),
         ("22:05", "자동 주문·결제", "거래처 4곳에 동시에 주문하고 대금은 모락 결제로 처리한다", "자동", IND),
         ("07:00", "입고·재고 반영", "검수 결과가 재고에 바로 반영되고 다음 예측에 쓰인다", "거래처", MIN)]
trk = line(s, xs[0], TY, xs[4], TY, BRD, 5)
trk.line._get_or_add_ln().set("cap", "rnd")
line(s, xs[4], TY, xs[5], TY, BRD, 2.5, dash="dash")
text(s, xs[4] + 0.3, TY - 0.36, xs[5] - xs[4] - 0.6, 0.22, P("밤사이 거래처 출고", S("reg", 9, FNT), a="c"), wrap=False, check=False)
for i, (t, title, desc, who, col) in enumerate(steps):
    x = xs[i]
    if col == COR:
        box(s, x - 0.3, TY - 0.3, 0.6, 0.6, fill=COR_T2, shape="oval")
    box(s, x - 0.16, TY - 0.16, 0.32, 0.32, fill=col, line=WHT, lw=2.0, shape="oval")
    tint = {IND: IND_T1, COR: COR, MIN: MIN_T1}[col]
    tcol = {IND: IND_S, COR: WHT, MIN: MIN_S}[col]
    pill(s, x, 3.12, (t, S(P6, 10, tcol, spc=0.3)), h=0.3, fill=tint, align="c", padx=0.14)
    text(s, x - 0.9, 2.74, 1.8, 0.22, P(who, S("semi", 8.5, COR_S if col == COR else FNT), a="c"), wrap=False, check=False)
    text(s, x - 0.9, 4.32, 1.8, 0.3, P(title, S("bold", 13, INK), a="c"), check=False)
    text(s, x - 0.9, 4.66, 1.8, 0.9, P(desc, S("reg", 10, MUT), a="c", ls=1.35))
box(s, ML, 5.82, CW, 0.56, fill=SURF, shape="round", adj=[0.5])
box(s, ML + 0.28, 6.05, 0.11, 0.11, fill=COR, shape="oval")
text(s, ML + 0.55, 5.95, CW - 0.8, 0.3,
     P([("점주가 직접 하는 일은 승인 한 번, 평균 4분이다.  ", S("semi", 11.5, INK)),
        ("23:00까지 승인하지 않은 발주안은 자동 보류되고, 다음 날 아침 다시 알린다.", S("reg", 11.5, MUT))]), check=False)

# ════════════════════════════════════════════════════════════════════
# 07 제품 — 네이티브 도형 휴대폰 화면 + 주석
# ════════════════════════════════════════════════════════════════════
s = hslide("발주안 한 화면에 예측 근거와 거래처 단가가 함께 보인다", 0,
           src="주: 화면은 예시. 금액은 부가세 포함, 예측 근거는 품목별 상위 3개 요인을 표시\n출처: 모락 앱 v2.4(가상 제품)",
           notes="[레이아웃 PITCH 02 헤드라인 · 제품 주석] 휴대폰과 화면 요소는 모두 네이티브 도형이라 텍스트를 바로 고칠 수 있습니다. 스크린샷을 쓰려면 흰 화면 사각형 위에 이미지를 넣고 화면 내부 도형을 지우세요. 주석은 대상 요소와 같은 높이에 두고 가로 지시선으로만 연결합니다.")
PCX = 6.667
box(s, PCX - 2.15, 2.18, 4.3, 4.3, fill=IND_T1, shape="oval")
phx, phy, phw, phh = PCX - 1.25, 2.2, 2.5, 4.3
box(s, phx, phy, phw, phh, fill=INK, shape="round", adj=[0.14])
sx0, sy0, sw0, sh0 = phx + 0.09, phy + 0.09, phw - 0.18, phh - 0.18
box(s, sx0, sy0, sw0, sh0, fill=WHT, shape="round", adj=[0.11])
box(s, PCX - 0.35, sy0 + 0.07, 0.7, 0.13, fill=INK, shape="round", adj=[0.5])
sx, sw = sx0 + 0.16, sw0 - 0.32
text(s, sx, sy0 + 0.05, 0.6, 0.16, P("22:00", S(P6, 7, INK)), wrap=False, check=False)
text(s, sx, 2.6, 1.3, 0.28, P("내일 발주안", S("bold", 12, INK)), wrap=False, check=False)
pill(s, sx + sw, 2.62, ("11.28 금", S(P6, 7.5, IND_S)), h=0.22, fill=IND_T1, align="r", padx=0.08)
text(s, sx, 2.94, sw, 0.18, P("23개 품목 · 거래처 4곳", S("reg", 7.5, MUT)), wrap=False, check=False)
text(s, sx, 3.12, 1.6, 0.36, P("412,800원", S(PX, 17, INK, spc=-0.4)), wrap=False, check=False)
pill(s, sx + sw, 3.2, ("+6.2%", S(P6, 7.5, AMB_S)), h=0.22, fill=AMB_T1, align="r", padx=0.08)
rule(s, sx, sx + sw, 3.62, BRD, 0.75)
items = [("삼겹살", "정육 B상회", "9kg", "+25%", "up"), ("양파", "청과 A마트", "12kg", "+18%", "up"),
         ("대파", "청과 A마트", "4단", "0%", "flat"), ("두부", "C두부공방", "30모", "−10%", "dn"),
         ("계란", "D농산", "5판", "0%", "flat")]
for i, (nm, sup, q, dlt, kind) in enumerate(items):
    y = 3.66 + i * 0.4
    text(s, sx, y + 0.04, 1.0, 0.18, P(nm, S("semi", 8.5, INK)), wrap=False, check=False)
    text(s, sx, y + 0.21, 1.0, 0.16, P(sup, S("reg", 7, MUT)), wrap=False, check=False)
    text(s, sx + 0.9, y + 0.1, 0.5, 0.2, P(q, S(P6, 8.5, INK), a="r"), wrap=False, check=False)
    fl, tc = {"up": (AMB_T1, AMB_S), "flat": (SURF, MUT), "dn": (IND_T1, IND_S)}[kind]
    pill(s, sx + sw, y + 0.1, (dlt, S(P6, 7, tc)), h=0.2, fill=fl, align="r", padx=0.07)
    rule(s, sx, sx + sw, y + 0.4, BRD, 0.5)
box(s, sx, 5.8, sw, 0.36, fill=COR, shape="round", adj=[0.5],
    paras=P("전체 승인 · 412,800원", S("semi", 9, WHT), a="c"), inset=0, inset_tb=0, check=False)
box(s, PCX - 0.3, 6.29, 0.6, 0.04, fill=INK, shape="round", adj=[0.5])


def note(s, x, y, w, head, desc, a="l"):
    text(s, x, y, w, 0.3, P(head, S("bold", 13, INK), a=a), check=False)
    text(s, x, y + 0.34, w, 0.62, P(desc, S("reg", 10.5, MUT), a=a, ls=1.38))


LX, LW_ = ML, 3.75
RXn = 8.85
annos = [("l", 3.18, (sx - 0.1, 3.3), "총액과 변화를 먼저 보여 준다", "어제보다 6.2% 늘었다. 월 예산을 넘으면 줄일 품목을 먼저 제안한다."),
         ("l", 4.62, (sx - 0.1, 4.74), "거래처 4곳을 한 장바구니로", "거래처별 최소 주문 금액과 배송 마감을 맞춰 자동으로 묶는다."),
         ("r", 3.64, (sx + sw + 0.04, 3.76), "품목마다 예측 근거가 붙는다", "금요일·비 예보·단체 예약 2건이 반영돼 삼겹살이 25% 늘었다."),
         ("r", 5.86, (sx + sw + 0.04, 5.98), "승인은 한 번이면 끝난다", "수량을 고치면 재고와 원가율이 바로 다시 계산된다. 평균 승인 시간 4분.")]
for side, ny, (tx2, ty2), head, desc in annos:
    if side == "l":
        note(s, LX, ny, LW_, head, desc, a="r")
        line(s, LX + LW_ + 0.12, ty2, tx2, ty2, INK, 0.75)
        box(s, LX + LW_ + 0.08, ty2 - 0.04, 0.08, 0.08, fill=INK, shape="oval")
    else:
        note(s, RXn, ny, CR - RXn, head, desc)
        line(s, tx2, ty2, RXn - 0.12, ty2, INK, 0.75)
        box(s, RXn - 0.16, ty2 - 0.04, 0.08, 0.08, fill=INK, shape="oval")
    box(s, tx2 - 0.05, ty2 - 0.05, 0.1, 0.1, fill=IND, line=WHT, lw=1.0, shape="oval")

# ════════════════════════════════════════════════════════════════════
# 08 고객의 목소리 + 도입 전후 덤벨 (임팩트)
# ════════════════════════════════════════════════════════════════════
s = D.slide("PITCH 05 다크 헤드라인", notes="[레이아웃 PITCH 05 다크 · 인용 + 전후 비교] 덱의 리듬을 끊는 어두운 장입니다(제목 플레이스홀더는 지웠음). 왼쪽은 실명 동의를 받은 고객 인용 1개(26pt, 3줄 이내), 오른쪽은 도입 전후 덤벨. 도입 전 값은 트랙 오른쪽 끝(100%), 도입 후 값은 비율 위치이므로 값을 바꾸면 민트 점 x = 트랙 시작 + 트랙 폭 × (후/전)으로 옮기세요.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
chapter_tag(s, 0, dark=True)
progress(s, 0, dark=True)
text(s, ML - 0.08, 1.05, 2.4, 2.0, P("“", S(PX, 170, COR)), wrap=False, check=False)
quote = "새벽마다 거래처 네 곳에 문자 돌리던 일이 없어졌어요. 버리는 재료가 줄어든 게 통장에 찍힙니다."
text(s, ML, 2.55, 6.6, 1.9, P(quote, S("semi", 26, WHT, spc=-0.6), ls=1.36))
line(s, ML, 4.72, ML + 0.6, 4.72, COR, 2.0)
text(s, ML, 4.9, 6.5, 0.3, P([("정다은", S("bold", 13, WHT)), ("    한식 주점 3개 매장 대표 · 2025년 4월 도입", S("reg", 11, FNT))]),
     wrap=False, check=False)
source(s, "주: 도입 6개월 이상 매장 312곳의 도입 전 3개월 평균과 도입 후 4~6개월 평균 비교, 중앙값. 인용은 가상 인물\n출처: 모락랩스 고객 성과 분석(가상 데이터)", dark=True)
rx, rw = 8.15, CR - 8.15
text(s, rx, 2.05, rw, 0.26, P([("BEFORE / AFTER", S(P6, 9, MIN_L, spc=2.4)), ("   6개월 · 매장 312곳 중앙값", S("semi", 10.5, FNT))]),
     wrap=False, check=False)
rule(s, rx, CR, 2.4, WHT, 1.0)
dumb = [("폐기율", 11.0, 6.5, "{:.1f}%", "−41%"), ("발주·재고 관리 시간", 84, 12, "{:.0f}분", "−86%"),
        ("품절로 놓친 매출", 4.0, 1.6, "{:.1f}%", "−60%"), ("식자재 원가율", 34.2, 32.1, "{:.1f}%", "−2.1%p")]
t0, t1 = rx + 0.1, CR - 0.75
for i, (nm, b_, a_, fmt, chg) in enumerate(dumb):
    y = 2.55 + i * 0.96
    text(s, rx, y, 2.6, 0.26, P(nm, S("semi", 11.5, WHT)), wrap=False, check=False)
    pill(s, CR, y, (chg, S(P6, 9, WHT)), h=0.26, fill=MIN_S, align="r", padx=0.1)
    ty = y + 0.5
    xa = t0 + (t1 - t0) * a_ / b_
    rule(s, t0, t1, ty, DK_LINE, 1.5)
    hl = line(s, xa, ty, t1, ty, MIN, 6)
    hl.line._get_or_add_ln().set("cap", "rnd")
    line_alpha(hl, 0.35)
    box(s, t1 - 0.08, ty - 0.08, 0.16, 0.16, fill=INK, line=FNT, lw=1.5, shape="oval")
    box(s, xa - 0.1, ty - 0.1, 0.2, 0.2, fill=MIN, line=INK, lw=1.5, shape="oval")
    text(s, xa + 0.1 - 1.0, ty + 0.14, 1.0, 0.24, P(fmt.format(a_), S(P6, 10.5, MIN_L), a="r"), wrap=False, check=False)
    text(s, t1 - 0.08, ty + 0.15, 0.8, 0.22, P("전 " + fmt.format(b_), S(P5, 9, FNT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 09 간지 — 02 시장과 성장
# ════════════════════════════════════════════════════════════════════
divider(1, "시장과 성장", "발주는 모든 외식 매장이 매일 하는 일이다. 모락은 그 시장에서 1년 만에 ARR을 4.2배로 키웠다.",
        [("10", "시장 규모"), ("11", "ARR 성장"), ("12", "코호트"), ("13", "비즈니스 모델"), ("14", "유닛 이코노믹스"),
         ("15", "경쟁 구도")], "10–15",
        notes="[레이아웃 PITCH 03 챕터 간지] 02 챕터는 민트 바탕에 ink 글자. 흰 글씨는 민트 위에서 대비가 낮으므로 40pt 이상(번호·쪽 범위)에만 씁니다. 쪽 칩은 흰색 30% 알약이며 6개를 넘으면 두 줄로 흐릅니다.")

# ════════════════════════════════════════════════════════════════════
# 10 시장 — TAM/SAM/SOM 면적 비례 원
# ════════════════════════════════════════════════════════════════════
s = hslide("외식 매장 72만 곳의 발주 시장은 연 1.5조 원이다 — 2029년까지 그중 2만 곳, ARR 420억 원을 잡는다", 1,
           src="주: 매장 수는 2025년 말 일반·휴게음식점 합계. 원 면적은 금액에 비례. 매장당 연 매출은 2026년 9월 실적, 가격 인상 미반영\n출처: 모락랩스 시장 추정 모델(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · TAM/SAM/SOM] 세 원은 바닥을 맞춘 동심원이며 면적이 금액에 비례합니다(지름 비 = √금액 비). 금액을 바꾸면 TAM 지름 4.0in 기준으로 SAM·SOM 지름을 다시 계산하세요. 목표 시장(SOM)만 코랄입니다.")
CXm, BY, DT = 3.3, 6.35, 4.0
dS, dO = DT * (5040 / 15120) ** 0.5, DT * (420 / 15120) ** 0.5
box(s, CXm - DT / 2, BY - DT, DT, DT, fill=IND_T1, shape="oval")
box(s, CXm - dS / 2, BY - dS, dS, dS, fill=IND_T2, shape="oval")
box(s, CXm - dO / 2, BY - dO, dO, dO, fill=COR, shape="oval")
text(s, CXm - 1.5, BY - DT + 0.3, 3.0, 0.22, P("TAM", S(P6, 9.5, IND_S, spc=1.0), a="c"), wrap=False, check=False)
text(s, CXm - 1.5, BY - DT + 0.52, 3.0, 0.5, P("1조 5,120억 원", S(PX, 22, INK, spc=-0.6), a="c"), wrap=False, check=False)
text(s, CXm - 1.2, BY - dS + 0.26, 2.4, 0.22, P("SAM", S(P6, 9.5, IND_S, spc=1.0), a="c"), wrap=False, check=False)
text(s, CXm - 1.2, BY - dS + 0.48, 2.4, 0.42, P("5,040억 원", S(PX, 17, INK, spc=-0.4), a="c"), wrap=False, check=False)
soy = BY - dO / 2
line(s, CXm + dO / 2 + 0.04, soy, 5.55, soy, COR_S, 0.75)
text(s, 5.62, soy - 0.16, 1.2, 0.32, P([("SOM  ", S(P6, 9.5, COR_S, spc=1.0)), ("420억 원", S(PX, 13, INK))]), wrap=False, check=False)
rx = cx(6) + 0.2
rw = CR - rx
mrows = [("TAM", IND_T1, IND_S, "국내 외식 매장 전체", "72만 곳 × 연 210만 원 = ", "1조 5,120억 원"),
         ("SAM", IND_T2, IND_S, "POS를 쓰고 월 식자재 구매가 300만 원 이상인 매장", "24만 곳 × 연 210만 원 = ", "5,040억 원"),
         ("SOM", COR, WHT, "2029년 말 목표 — SAM의 8.3%", "2만 곳 × 연 210만 원 = ", "420억 원")]
rule(s, rx, CR, 2.42, INK, 1.0)
for i, (tg, fl, tc, dfn, fml, res) in enumerate(mrows):
    y = 2.42 + i * 1.08
    pill(s, rx, y + 0.22, (tg, S(P6, 9, tc, spc=1.0)), h=0.28, fill=fl, padx=0.14)
    text(s, rx + 0.95, y + 0.2, rw - 0.95, 0.3, P(dfn, S("semi", 13, INK)), check=False)
    text(s, rx + 0.95, y + 0.56, rw - 0.95, 0.3, P([(fml, S("reg", 11.5, MUT)), (res, S("semi", 11.5, INK))]), check=False)
    rule(s, rx, CR, y + 1.08)
text(s, rx, 5.82, rw, 0.6, P("매장당 연 210만 원 = 매장이 내는 구독료 120만 원 + 거래처가 내는 발주 수수료 90만 원(월 발주 500만 원 × 1.5%)",
                             S("reg", 10, MUT), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 11 트랙션 — 큰 숫자 + 누적 막대 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = hslide("ARR은 1년 만에 4.2배 늘어 50.4억 원이 됐고, 그중 43%가 발주 수수료다", 1,
           src="주: ARR = 분기 말 월 반복 매출 × 12. 구독 = 월 구독료, 수수료 = 모락 결제를 거친 발주 금액의 1.5%. 매장당 연 매출 210만 원\n출처: 모락랩스 매출 원장(가상 데이터), 2026년 9월 30일 기준",
           notes="[레이아웃 PITCH 02 헤드라인 · 히어로 차트] 슬라이드 폭 전체를 쓰는 네이티브 누적 막대이고, 초기 막대가 낮아 비는 왼쪽 위에 120pt ARR 숫자를 앉힌 구성입니다. 데이터는 우클릭 > 데이터 편집. 합계 알약·계열 직접 라벨·출시 주석은 도형이니 값을 바꾸면 옮기고, 큰 숫자가 막대 알약과 겹치지 않는지 확인하세요.")
text(s, ML, 2.38, 6, 0.26, P([("TRACTION", S(P6, 9, IND_S, spc=2.6)), ("    ARR · 2026년 9월 말", T_LBL)]), wrap=False, check=False)
big(s, ML - 0.06, 2.8, 5.2, [("50.4", S(PX, 120, IND, spc=-4)), ("억 원", S("xbold", 30, INK, spc=-0.6))], 120, name="hero-number")
pill(s, ML, 4.18, [("4.2배", S(P6, 10, MIN_S)), ("   1년 전 12.0억 원", S("reg", 9.5, MIN_S))], h=0.3,
     fill=MIN_T1, tri=(MIN, True), padx=0.14)
text(s, ML, 4.56, 4.0, 0.22, P([("유료 매장 ", S("reg", 10, MUT)), ("2,400곳", S("semi", 10, INK)),
                                ("   ·   월 이탈 ", S("reg", 10, MUT)), ("2.0%", S("semi", 10, INK))]), wrap=False, check=False)
qs = ["25.Q1", "25.Q2", "25.Q3", "25.Q4", "26.Q1", "26.Q2", "26.Q3"]
sub_ = [3.6, 6.0, 9.6, 13.2, 18.0, 22.8, 28.8]
fee_ = [0.0, 0.0, 2.4, 5.5, 10.5, 15.2, 21.6]
tot_ = [round(a + b, 1) for a, b in zip(sub_, fee_)]
cd = CategoryChartData()
cd.categories = qs
cd.add_series("구독", sub_, number_format="0.0")
cd.add_series("발주 수수료", fee_, number_format="0.0")
CX_, CY_, CW_, CH_ = ML, 2.15, CW, 4.3
PL = (0.0, 0.06, 0.9, 0.82)
VMAX = 60
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX_), E(CY_), E(CW_), E(CH_), cd)
gf.name = "hero-chart"
ch = gf.chart
chart_base(ch, 9.5, MUT, face="poppins-500", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 10, line=BRD, lw=1.5, face="poppins-500")
pl = ch.plots[0]
pl.gap_width, pl.overlap = 66, 100
fill_of(pl.series[0].format, IND)
fill_of(pl.series[1].format, AMB)
chart_text(ch)
cc, bwd, vy, (PX0, PY0, PW0, PH0) = bar_geom(CX_, CY_, CW_, CH_, PL, 7, 66, VMAX)
for i, t in enumerate(tot_):
    last = i == len(tot_) - 1
    pill(s, cc(i), vy(t) - 0.37, (f"{t:.1f}", S(P6, 10.5 if last else 9.5, WHT if last else INK)), h=0.3 if last else 0.27,
         fill=COR if last else IND_T1, align="c", padx=0.12)
lx = cc(6) + bwd / 2 + 0.14
text(s, lx, vy(sub_[6] / 2) - 0.2, 1.2, 0.4, [P("구독", S("semi", 10, IND_S)), P("28.8 · 57%", S(P6, 9.5, INK))], wrap=False, check=False)
text(s, lx, vy(sub_[6] + fee_[6] / 2) - 0.2, 1.2, 0.4, [P("발주 수수료", S("semi", 10, AMB_S)), P("21.6 · 43%", S(P6, 9.5, INK))],
     wrap=False, check=False)
pill(s, cc(2), 6.24, [("2025.07  ", S(P6, 8.5, AMB_S)), ("발주 결제 출시", S("semi", 8.5, INK))], h=0.26,
     fill=WHT, line_c=AMB, dot=AMB, align="c", padx=0.1)
line(s, cc(2), PY0 + PH0 + 0.3, cc(2), 6.24, AMB, 0.75)

# ════════════════════════════════════════════════════════════════════
# 12 코호트 — 순매출유지율 라인 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = hslide("도입 매장은 시간이 갈수록 더 많이 쓴다 — 12개월 순매출유지율은 137%다", 1, dark=True,
           src="주: 코호트 = 해당 반기에 유료 전환한 매장(25 상반기 430곳, 25 하반기 690곳, 26 상반기 980곳). 도입 월 매출 = 100, 관측 가능한 시점까지만 표시\n출처: 모락랩스 매출 원장(가상 데이터), 2026년 9월 30일 기준",
           notes="[레이아웃 PITCH 05 다크 헤드라인 · 코호트 라인] 어두운 데이터 장. 네이티브 꺾은선 — 3pt 둥근 선과 8pt 꼭짓점 원. 핵심 코호트 1개만 코랄, 나머지는 인디고·앰버. 범례 대신 마지막 점 위에 알약 라벨을 붙이므로 값을 바꾸면 알약 위치를 함께 옮기세요. 오른쪽 식은 NRR = 로고 유지율 × 매장당 매출 배수입니다.")
cats = ["도입 월", "3개월", "6개월", "9개월", "12개월"]
cser = [("25 상반기", [100, 106, 117, 127, 137], COR, 3.0),
        ("25 하반기", [100, 109, 121, 132, None], IND_L, 2.25),
        ("26 상반기", [100, 112, 126, None, None], AMB, 2.25)]
cd = CategoryChartData()
cd.categories = cats
for nm, vals, _, _ in cser:
    cd.add_series(nm, vals)
CX_, CY_, CW_, CH_ = ML, 2.3, span(8), 4.15
PL = (0.06, 0.1, 0.8, 0.78)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(CX_), E(CY_), E(CW_), E(CH_), cd)
ch = gf.chart
chart_base(ch, 9.5, FNT, face="poppins-500", plot_layout=PL)
va = ch.value_axis
axis_style(va, FNT, 8.5, face="poppins-500")
va.maximum_scale, va.minimum_scale, va.major_unit = 150, 0, 50
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(DK_RULE)
va.major_gridlines.format.line.width = Pt(0.75)
axis_style(ch.category_axis, FNT, 9.5, line=DK_LINE, lw=1.5, face="pretendard-500")
for k, (nm, vals, col, w) in enumerate(cser):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w)
    sr.format.line._get_or_add_ln().set("cap", "rnd")
    sr.marker.style = XL_MARKER_STYLE.CIRCLE
    sr.marker.size = 8
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.rgb = rgb(col)
    sr.marker.format.line.color.rgb = rgb(INK)
    sr.marker.format.line.width = Pt(1.5)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_text(ch)
X0, Y0, W0, H0 = CX_ + PL[0] * CW_, CY_ + PL[1] * CH_, PL[2] * CW_, PL[3] * CH_
px_ = lambda i: X0 + W0 / 5 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - v / 150)
line(s, X0, py_(100), X0 + W0, py_(100), FNT, 0.75, dash="dash")
pill(s, px_(4) + 0.18, py_(137) - 0.15, [("25 상반기  ", S("semi", 8.5, WHT)), ("137%", S(P6, 9.5, WHT))], h=0.3, fill=COR, padx=0.12)
pill(s, px_(3), py_(132) - 0.5, [("25 하반기  ", S("semi", 8.5, WHT)), ("132%", S(P6, 9.5, WHT))], h=0.3, fill=IND, align="c", padx=0.12)
pill(s, px_(2), py_(126) - 0.5, [("26 상반기  ", S("semi", 8.5, INK)), ("126%", S(P6, 9.5, INK))], h=0.3, fill=AMB, align="c", padx=0.12)
text(s, X0 + W0 - 2.0, py_(100) + 0.06, 1.98, 0.2, P("100 = 도입 월 매출", S("reg", 8.5, FNT), a="r"), wrap=False, check=False)
rx = cx(8) + 0.35
rw = CR - rx
text(s, rx, 2.4, rw, 0.26, P([("NRR", S(P6, 9, COR_L, spc=2.6)), ("    137%는 이렇게 나온다", S("semi", 10.5, FNT))]), wrap=False, check=False)
rule(s, rx, CR, 2.74, WHT, 1.0)
eq = [("78.5%", WHT, "12개월 뒤에도 남아 있는 매장 (월 이탈 2.0%)"),
      ("× 1.75배", WHT, "남은 매장의 매출 증가 — 구독 120만 원에서 구독+수수료 210만 원으로")]
yy = 2.9
for v, col, cap in eq:
    big(s, rx, yy + 0.06, rw, [(v, S(PX, 30, col, spc=-1))], 30)
    text(s, rx, yy + 0.62, rw, 0.5, P(cap, S("reg", 10, FNT), ls=1.35))
    yy += 1.25
rule(s, rx, CR, yy - 0.05, WHT, 1.0)
big(s, rx, yy + 0.16, rw, [("= 137%", S(PX, 36, COR, spc=-1.2))], 36)
text(s, rx, yy + 0.82, rw, 0.26, P("12개월 순매출유지율(NRR)", S("semi", 10.5, WHT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 13 비즈니스 모델 — 돈의 흐름
# ════════════════════════════════════════════════════════════════════
s = hslide("매장 한 곳에서 연 210만 원 — 구독료 120만 원에 발주 금액의 1.5%를 더한다", 1,
           src="주: 2026년 9월 기준 매장 평균. 수수료는 거래처 정산액에서 차감되며 점주의 추가 부담은 없다\n출처: 모락랩스 요금 정책·매출 원장(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 돈의 흐름] 참여자는 원(접시) 노드, 돈은 색 화살표(구독=인디고, 발주 대금·수수료=앰버), 물건은 점선 화살표입니다. 아래 분할 캡슐은 매장당 매출 구성이며 두 캡슐 폭의 비 = 금액 비로 맞추세요.")
NY = 3.75
nodes = [(2.0, 1.7, "외식 매장", "2,400곳"), (6.667, 2.0, None, None), (11.33, 1.7, "식자재 거래처", "1,300곳")]
for x, d, t1, t2 in nodes:
    if t1:
        box(s, x - d / 2, NY - d / 2, d, d, fill=WHT, line=INK, lw=1.25, shape="oval")
        text(s, x - 0.8, NY - 0.28, 1.6, 0.3, P(t1, S("bold", 14, INK), a="c"), wrap=False, check=False)
        text(s, x - 0.8, NY + 0.06, 1.6, 0.26, P(t2, S(P6, 10.5, MUT), a="c"), wrap=False, check=False)
    else:
        box(s, x - d / 2, NY - d / 2, d, d, fill=IND, shape="oval")
        text(s, x - 0.9, NY - 0.32, 1.8, 0.42, P([("morak", S(PX, 20, WHT, spc=-0.5)), (".", S(PX, 20, COR_T2))], a="c"),
             wrap=False, check=False)
        text(s, x - 0.9, NY + 0.12, 1.8, 0.24, P("발주·결제 플랫폼", S("semi", 9.5, IND_T2), a="c"), wrap=False, check=False)


def flow(s, x1, x2, y, col, w, label, above=True, lcol=INK):
    line(s, x1, y, x2, y, col, w, tail="triangle")
    text(s, min(x1, x2), y - 0.34 if above else y + 0.1, abs(x2 - x1), 0.24, P(label, S("semi", 10.5, lcol), a="c"),
         wrap=False, check=False)


flow(s, 2.9, 5.62, 3.35, IND, 2.25, "구독료 월 10만 원", True, IND_S)
flow(s, 2.9, 5.62, 4.15, AMB, 2.25, "발주 대금 월 500만 원", False, AMB_S)
flow(s, 7.72, 10.42, 3.35, INK, 1.25, "주문서 전송", True, INK)
flow(s, 7.72, 10.42, 4.15, AMB, 2.25, "대금 492.5만 원 · 다음 날 정산", False, AMB_S)
line(s, 11.33, NY + 0.88, 11.33, 5.2, INK, 1.0, dash="dash")
line(s, 11.33, 5.2, 2.0, 5.2, INK, 1.0, dash="dash")
line(s, 2.0, 5.2, 2.0, NY + 0.9, INK, 1.0, dash="dash", tail="triangle")
box(s, 6.667 - 1.4, 5.06, 2.8, 0.28, fill=WHT, paras=P("식자재 직배송 · 다음 날 07시", S("semi", 10, INK), a="c"),
    inset=0, inset_tb=0, check=False)
line(s, 6.667, 2.62, 6.667, NY - 1.02, AMB, 1.25)
pill(s, 6.667, 2.3, [("수수료 1.5%  ", S("semi", 10, INK)), ("월 7.5만 원", S(P6, 10, INK))], h=0.32, fill=AMB, align="c", padx=0.16)
text(s, ML, 5.52, 4, 0.24, P("매장 한 곳의 연 매출", T_LBL), wrap=False, check=False)
BX, BW, BYb = ML, 9.8, 5.82
w_sub = BW * 120 / 210 - 0.03
box(s, BX, BYb, w_sub, 0.46, fill=IND, shape="round", adj=[0.5],
    paras=P([("구독료 120만 원", S("semi", 11, WHT)), ("   57%", S(P6, 10, IND_T2))], a="c"), inset=0, inset_tb=0, check=False)
box(s, BX + w_sub + 0.06, BYb, BW - w_sub - 0.06, 0.46, fill=AMB, shape="round", adj=[0.5],
    paras=P([("발주 수수료 90만 원", S("semi", 11, INK)), ("   43%", S(P6, 10, AMB_S))], a="c"), inset=0, inset_tb=0, check=False)
big(s, BX + BW + 0.2, BYb + 0.07, CR - BX - BW - 0.2, [("210", S(PX, 26, INK, spc=-0.8)), ("만 원", S("xbold", 13, INK))], 26, a="r")

# ════════════════════════════════════════════════════════════════════
# 14 유닛 이코노믹스 — 매장당 워터폴 (네이티브) + LTV/CAC
# ════════════════════════════════════════════════════════════════════
s = hslide("매장 한 곳이 연 151만 원의 공헌이익을 내고, 획득 비용 140만 원은 11개월 만에 돌아온다", 1,
           src="주: 2026년 3분기 신규 매장 평균(만 원/년). 공헌이익 = 매출 − 매장 단위 변동비. 평균 유지 기간 = 1 ÷ 월 이탈률 2.0%\n출처: 모락랩스 관리회계(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 워터폴 + 큰 숫자] 네이티브 누적 막대(투명 '기준' 계열 + 합계 + 감소). 데이터 편집에서 기준 열이 누적값입니다. 값 알약과 점선 커넥터는 도형이니 값을 바꾸면 함께 옮기세요. 시작 합계는 인디고, 결과 합계는 민트, 감소는 코랄 틴트. 오른쪽 인디고 패널은 화면 밖으로 이어지는 분할 색면입니다.")
wc = ["연 매출", "결제·PG\n원가", "클라우드·\nAI 추론", "온보딩·CS", "공헌이익"]
base_ = [0, 176, 162, 151.2, 0]
totw = [210, 0, 0, 0, 151.2]
dn_ = [0, 34, 14, 10.8, 0]
cd = CategoryChartData()
cd.categories = wc
for nm, v in (("기준", base_), ("합계", totw), ("감소", dn_)):
    cd.add_series(nm, v, number_format="0.0")
CX_, CY_, CW_, CH_ = ML, 2.3, span(7), 4.15
PL = (0.0, 0.14, 1.0, 0.68)
WMAX = 240
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX_), E(CY_), E(CW_), E(CH_), cd)
ch = gf.chart
chart_base(ch, 9.5, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 9.5, line=BRD, lw=1.5, face="pretendard-500")
pl = ch.plots[0]
pl.gap_width, pl.overlap = 55, 100
sb, stt, sdd = pl.series
fill_of(sb.format, None)
fill_of(stt.format, IND)
fill_of(stt.points[4].format, MIN)
fill_of(sdd.format, COR_T2, line=COR, lw=0.75)
chart_text(ch)
cc, bwd, vy, _ = bar_geom(CX_, CY_, CW_, CH_, PL, 5, 55, WMAX)
lv = [210, 176, 162, 151.2]
for i in range(4):
    line(s, cc(i) + bwd / 2, vy(lv[i]), cc(i + 1) - bwd / 2, vy(lv[i]), FNT, 0.75, dash="dash")
labs = [("210.0", 210, IND_T1, IND_S), ("−34.0", 210, COR_T1, COR_S), ("−14.0", 176, COR_T1, COR_S),
        ("−10.8", 162, COR_T1, COR_S), ("151.2", 151.2, MIN, WHT)]
for i, (t, top, fl, tc) in enumerate(labs):
    pill(s, cc(i), vy(top) - 0.37, (t, S(P6, 10, tc)), h=0.28, fill=fl, align="c", padx=0.12)
PNX = 8.2
box(s, PNX, 2.15, 14.0 - PNX, 4.6, fill=IND, shape="round", adj=[0.35 / 4.6], name="split-panel")
rx = PNX + 0.42
rw = CR - rx
text(s, rx, 2.42, rw, 0.26, P([("UNIT ECONOMICS", S(P6, 9, IND_T2, spc=2.6)), ("    LTV ÷ CAC", S("semi", 10.5, WHT))]),
     wrap=False, check=False)
big(s, rx - 0.08, 2.86, rw + 0.3, [("4.5", S(PX, 150, WHT, spc=-5)), ("×", S(PX, 80, WHT))], 150, name="hero-number")
text(s, rx, 4.5, rw, 0.24, P("생애 공헌이익 630만 원 ÷ 획득 비용 140만 원", S("reg", 10, IND_T2)), wrap=False, check=False)
urows = [("월 공헌이익", "151.2 ÷ 12", "12.6만 원"), ("획득 비용(CAC)", "영업·설치·첫 달 무료", "140만 원"),
         ("회수 기간", "140 ÷ 12.6", "11개월"), ("평균 유지 기간", "1 ÷ 월 이탈 2.0%", "50개월")]
y0 = 4.86
rule(s, rx, CR, y0, WHT, 1.0)
for i, (k, n, v) in enumerate(urows):
    y = y0 + i * 0.44
    text(s, rx, y + 0.1, 1.5, 0.24, P(k, S("reg", 10.5, WHT)), wrap=False, check=False)
    text(s, rx + 1.45, y + 0.12, 1.6, 0.22, P(n, S("reg", 8.5, IND_T2)), wrap=False, check=False)
    text(s, CR - 1.2, y + 0.09, 1.2, 0.26, P(v, S(P6, 12, WHT), a="r"), wrap=False, check=False)
    if i < 3:
        rule(s, rx, CR, y + 0.44, IND_L, 0.75)

# ════════════════════════════════════════════════════════════════════
# 15 경쟁 — 2×2 포지셔닝 + 기능 비교 표 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = hslide("기존 도구는 기록만 하거나 주문만 받는다 — 예측부터 결제까지 잇는 곳은 모락뿐이다", 1,
           src="주: 원 크기 = 사용 매장 수 추정치의 제곱근 비례, 점선 원 = 전용 도구 없이 관리하는 매장(점주 설문 65%). 경쟁사는 익명 처리\n출처: 점주 설문(n=1,200), 각 사 공개 요금표, 모락랩스 분석(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 2×2 + 기능 표] 사분면은 둥근 사각형 4개, 우상단만 인디고 틴트. 원 위치는 두 축 점수, 지름은 사용 매장 수의 제곱근에 비례합니다. 오른쪽 표는 네이티브 표이고 점·링 기호는 표 위에 얹은 도형이므로 행을 바꾸면 함께 옮기세요.")
MX, MY, MW, MH, MG = 1.25, 2.4, 5.0, 3.72, 0.12
qw, qh = (MW - MG) / 2, (MH - MG) / 2
quads = [(0, 0, "주문만 받는 도구", WHT), (1, 0, "예측 + 주문 + 결제", IND_T1), (0, 1, "수동 관리", WHT), (1, 1, "기록·분석 도구", WHT)]
for qx, qy, nm, fl in quads:
    x = MX + qx * (qw + MG)
    y = MY + qy * (qh + MG)
    box(s, x, y, qw, qh, fill=fl, line=None if fl != WHT else BRD, lw=0.75, shape="round", adj=[0.08])
    text(s, x + 0.16, (y + 0.12) if qy == 0 else (y + qh - 0.34), qw - 0.3, 0.22,
         P(nm, S("semi", 9, IND_S if fl != WHT else FNT), a="l" if qx == 0 else "r"), wrap=False, check=False)
text(s, MX, MY + MH + 0.08, MW, 0.22, P([("발주 자동화  →", S("semi", 9.5, INK))], a="c"), wrap=False, check=False)
text(s, MX, MY + MH + 0.08, 1.5, 0.22, P("수동 기록", S("reg", 8.5, FNT)), wrap=False, check=False)
text(s, MX + MW - 1.5, MY + MH + 0.08, 1.5, 0.22, P("AI 자동 발주", S("reg", 8.5, FNT), a="r"), wrap=False, check=False)
text(s, MX - 0.36 - 1.6, MY + MH / 2 - 0.11, 3.2, 0.22, P("거래처 연결  →", S("semi", 9.5, INK), a="c"), wrap=False, check=False, rot=270)
bub = [(0.2, 0.24, 1.1, None, "전화·문자·엑셀", "점주의 65%"), (0.46, 0.27, 0.0122 * 9000 ** 0.5, IND_T2, "A사", "POS 재고 기능"),
       (0.27, 0.77, 0.0122 * 6500 ** 0.5, IND_T2, "B사", "도매 주문 앱"), (0.70, 0.36, 0.0122 * 1800 ** 0.5, IND_T2, "C사", None),
       (0.86, 0.83, 0.0122 * 2400 ** 0.5, COR, "모락", None)]
for fx, fy, d, fl, t1, t2 in bub:
    bx = MX + fx * MW
    by = MY + MH - fy * MH
    if fl is None:
        box(s, bx - d / 2, by - d / 2, d, d, fill=None, line=FNT, lw=1.0, dash="dash", shape="oval")
    else:
        box(s, bx - d / 2, by - d / 2, d, d, fill=fl, line=WHT, lw=1.5, shape="oval")
    if t1 == "C사":
        text(s, bx + d / 2 + 0.08, by - 0.2, 1.6, 0.4, [P("C사", S("semi", 9.5, IND_S)), P("재고관리 SaaS", S("reg", 8, MUT))], wrap=False, check=False)
    elif t1 == "모락":
        text(s, bx - 0.8, by + d / 2 + 0.05, 1.6, 0.4, [P("모락", S("bold", 11, COR_S), a="c"), P("2,400곳", S(P6, 8.5, MUT), a="c")],
             wrap=False, check=False)
    else:
        tc = MUT if fl is None else IND_S
        text(s, bx - d / 2, by - 0.21, d, 0.42, [P(t1, S("semi", 9.5 if fl else 8.5, tc), a="c"), P(t2, S("reg", 8, MUT), a="c")],
             wrap=False, check=False)
tx0 = 7.3
colw = [1.68, 0.9, 0.9, 0.9, 0.9]
rowh = [0.46] + [0.48] * 5
tb = Table(s, tx0, 2.4, colw, rowh, name="feature-table")
hdr = ["", "A사", "B사", "C사", "모락"]
for c, h in enumerate(hdr):
    tb.cell(0, c, P(h, S("bold" if h == "모락" else "semi", 10, IND_S if h == "모락" else MUT), a="c" if c else "l"))
feat = [("수요 예측", [0, 0, 1, 2]), ("자동 발주안", [0, 0, 1, 2]), ("거래처 주문·결제", [0, 2, 0, 2]),
        ("재고 자동 반영", [2, 0, 2, 2]), ("월 요금", ["3만 원", "무료*", "7만 원", "10만 원"])]
for r, (nm, vals) in enumerate(feat, 1):
    tb.cell(r, 0, P(nm, S("reg", 10.5, INK)))
    for c, v in enumerate(vals, 1):
        if isinstance(v, str):
            tb.cell(r, c, P(v, S("semi" if c == 4 else "reg", 10, INK), a="c"))
        elif v == 0:
            tb.cell(r, c, P("—", S("reg", 10, FNT), a="c"))
        else:
            tb.cell(r, c, P("", S("reg", 10, INK)))
    tb.hline(r, BRD, 0.5)
for r in range(6):
    tb.fill(r, 4, IND_T1)
tb.hline(0, INK, 1.0)
tb.finalize()
for r, (nm, vals) in enumerate(feat, 1):
    for c, v in enumerate(vals, 1):
        if isinstance(v, str) or v == 0:
            continue
        x, y, w, h = tb.cell_xy(r, c)
        ccx, ccy = x + w / 2, y + h / 2
        if v == 2:
            box(s, ccx - 0.08, ccy - 0.08, 0.16, 0.16, fill=IND, shape="oval")
        else:
            box(s, ccx - 0.08, ccy - 0.08, 0.16, 0.16, fill=WHT, line=IND, lw=1.25, shape="oval")
ly = 2.4 + sum(rowh) + 0.2
box(s, tx0, ly + 0.04, 0.13, 0.13, fill=IND, shape="oval")
text(s, tx0 + 0.2, ly, 0.6, 0.22, P("지원", S("reg", 9, MUT)), wrap=False, check=False)
box(s, tx0 + 0.75, ly + 0.04, 0.13, 0.13, fill=WHT, line=IND, lw=1.25, shape="oval")
text(s, tx0 + 0.95, ly, 0.9, 0.22, P("부분 지원", S("reg", 9, MUT)), wrap=False, check=False)
text(s, tx0 + 1.85, ly, 0.6, 0.22, P("— 없음", S("reg", 9, MUT)), wrap=False, check=False)
text(s, tx0, ly + 0.32, sum(colw), 0.22, P("* B사는 거래처에 판매액의 6%를 수수료로 받는다", S("reg", 9, MUT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 간지 — 03 팀과 투자
# ════════════════════════════════════════════════════════════════════
divider(2, "팀과 투자", "외식 현장·수요 예측·B2B 영업을 아는 세 사람이 시리즈 A 120억 원으로 2029년 흑자까지 간다.",
        [("17", "창업팀과 조직"), ("18", "마일스톤"), ("19", "재무 계획"), ("20", "투자 요청")], "17–20",
        notes="[레이아웃 PITCH 03 챕터 간지] 03 챕터는 인디고 바탕에 흰 글자(레이아웃 기본값). 간지를 추가할 때는 이 슬라이드를 복제해 배경색·번호·쪽 범위·칩만 바꾸고, 진행 호는 지난 챕터 반투명·현재 챕터 흰색 규칙을 지키세요.")

# ════════════════════════════════════════════════════════════════════
# 17 팀 — 창업자 행 + 조직 확장 막대
# ════════════════════════════════════════════════════════════════════
s = hslide("외식 운영 12년, 수요 예측 9년, B2B 영업 10년 — 세 창업자가 각자의 병목을 맡는다", 2,
           src="주: 인원은 정규직 기준, 2027년 말은 시리즈 A 채용 계획. 인물은 가상\n출처: 모락랩스 인사 현황(가상 데이터), 2026년 10월",
           notes="[레이아웃 PITCH 02 헤드라인 · 팀] 창업자는 카드가 아니라 행으로 — 모노그램 원(성 한 글자), 이름·역할 알약, 핵심 경력 1줄 + 맡는 일 1줄. 사진을 쓰려면 모노그램 원을 같은 크기의 원형 사진으로 바꾸세요. 오른쪽 막대는 인디고 명도 단계로 직무를 구분합니다.")
founders = [("정", COR, WHT, "정하린", "CEO · 대표이사",
             "외식 프랜차이즈 운영본부장 7년 — 직영·가맹 180개 매장의 발주 체계를 설계했다",
             "한식 주점 2곳을 5년간 직접 운영. 점주 영업과 현장 운영을 맡는다."),
            ("한", IND, WHT, "한도윤", "CTO",
             "물류 플랫폼 수요예측팀 리드 — 하루 30만 건 주문 예측 모델을 운영했다",
             "산업공학 박사, 수요 예측 9년. 예측·발주 엔진을 맡는다."),
            ("윤", AMB, INK, "윤서진", "CBO",
             "B2B SaaS 영업총괄 — 영업 조직을 4명에서 60명으로 키웠다",
             "B2B 영업 10년, 식자재 유통사 제휴 경험. 거래처 네트워크와 영업을 맡는다.")]
y0 = 2.4
rule(s, ML, cx(8) - 0.1, y0, INK, 1.0)
for i, (sur, col, tc, nm, role, l1, l2) in enumerate(founders):
    y = y0 + i * 1.27
    box(s, ML, y + 0.2, 0.86, 0.86, fill=col, shape="oval",
        paras=P(sur, S("xbold", 22, tc), a="c"), inset=0, inset_tb=0, check=False)
    text(s, 1.85, y + 0.26, 2.2, 0.32, P(nm, S("bold", 16, INK)), wrap=False, check=False)
    pill(s, 1.85, y + 0.68, (role, S(P6, 8.5, INK, spc=0.4)), h=0.26, fill=WHT, line_c=BRD, padx=0.11)
    TWc = cx(8) - 0.1 - 4.1
    p1, p2 = P(l1, S("semi", 11, INK), ls=1.3), P(l2, S("reg", 10.5, MUT), ls=1.3)
    h1, h2 = _check_fit(p1, TWc, 5) / 72, _check_fit(p2, TWc, 5) / 72
    ty0 = y + (1.27 - (h1 + 0.1 + h2)) / 2
    text(s, 4.1, ty0, TWc, h1 + 0.03, p1, check=False)
    text(s, 4.1, ty0 + h1 + 0.1, TWc, h2 + 0.03, p2, check=False)
    rule(s, ML, cx(8) - 0.1, y + 1.27)
rx = cx(8) + 0.35
rw = CR - rx
text(s, rx, 2.4, rw, 0.26, P("조직 · 2026년 10월 → 2027년 말", T_LBL), wrap=False, check=False)
big(s, rx, 2.85, rw, [("38", S(PX, 40, INK, spc=-1.2)), ("  →  ", S(PX, 22, FNT)), ("85", S(PX, 40, IND, spc=-1.2)), ("명", S("xbold", 18, INK))], 40)
funcs = [("개발·데이터", 17, 38, IND, WHT), ("영업·온보딩", 12, 30, IND_L, WHT), ("거래처·운영", 6, 11, IND_T3, INK), ("경영지원", 3, 6, IND_T2, INK)]
unit = rw / 85
for j, (lab, key) in enumerate((("2026.10", 1), ("2027 말", 2))):
    by_ = 3.82 + j * 0.62
    text(s, rx, by_ - 0.22, 1.5, 0.2, P(lab, S(P6, 8.5, FNT)), wrap=False, check=False)
    xx = rx
    for f in funcs:
        w = f[key] * unit
        box(s, xx, by_, w - 0.02, 0.3, fill=f[3],
            paras=P(str(f[key]), S(P6, 8.5, f[4]), a="c") if w > 0.24 else None, inset=0, inset_tb=0, check=False)
        xx += w
y0 = 5.12
for i, (lab, a, b, col, _) in enumerate(funcs):
    y = y0 + i * 0.34
    box(s, rx, y + 0.11, 0.12, 0.12, fill=col, shape="round", adj=[0.3])
    text(s, rx + 0.22, y + 0.06, 1.8, 0.22, P(lab, S("reg", 10, INK)), wrap=False, check=False)
    text(s, CR - 1.2, y + 0.06, 1.2, 0.22, P(f"{a} → {b}", S(P6, 10, INK), a="r"), wrap=False, check=False)
    rule(s, rx, CR, y + 0.34)

# ════════════════════════════════════════════════════════════════════
# 18 로드맵 — 날짜 비례 타임라인
# ════════════════════════════════════════════════════════════════════
s = hslide("시리즈 A 이후 18개월 안에 ARR 200억 원을 넘기고, 2029년 말 흑자로 돌아선다", 2, dark=True,
           src="주: 매장 수·ARR은 연말 또는 해당 월 말 목표. ARR = 매장 수 × 매장당 연 210만 원\n출처: 모락랩스 사업 계획(가상 데이터)",
           notes="[레이아웃 PITCH 05 다크 헤드라인 · 타임라인] 어두운 장. 마커 위치는 날짜에 비례합니다(2026.10–2030.01, 39개월). 마일스톤은 축 위·아래로 번갈아 배치하고, 지금 단계 하나만 코랄 점+링, 흑자 전환은 민트. 아래 캡슐은 투자금이 버티는 기간(런웨이)입니다.")
TX0, TX1, AY = 1.0, 12.3, 4.15
xm = lambda m: TX0 + (TX1 - TX0) * m / 39
for yr, m0, m1, fl in (("2026", 0, 3, None), ("2027", 3, 15, DK_SURF), ("2028", 15, 27, None), ("2029", 27, 39, DK_SURF)):
    if fl:
        box(s, xm(m0), 2.32, xm(m1) - xm(m0), 3.95, fill=fl)
    text(s, xm(m0) + 0.1, 2.38, 1.0, 0.22, P(yr, S(P6, 9.5, FNT, spc=2.0)), wrap=False, check=False)
ax = line(s, TX0, AY, TX1, AY, DK_LINE, 3.5)
ax.line._get_or_add_ln().set("cap", "rnd")
mil = [(2, "2026.12", "시리즈 A 클로징", "120억 원 · 리드 확약 60억 원", "2,900곳", COR, True),
       (8, "2027.06", "5대 광역시 진출", "부산·대구·광주·대전·울산 거점", "4,800곳", IND, False),
       (14, "2027.12", "거래처 선정산 출시", "대금 정산을 다음 날에서 당일로", "7,000곳 · ARR 147억", IND, True),
       (20, "2028.06", "ARR 200억 원 돌파", "시리즈 B 착수", "9,600곳 · ARR 202억", IND, False),
       (26, "2028.12", "프랜차이즈 본사 콘솔", "다점포 통합 발주·원가 관리", "1.3만 곳 · ARR 273억", IND, True),
       (38, "2029.12", "영업이익 흑자 전환", "연간 영업이익 28억 원", "2만 곳 · ARR 420억", MIN, False)]
for m, dt, ttl, dsc, stores, col, up in mil:
    x = xm(m)
    right = m > 30
    a = "r" if right else "l"
    bx_ = x + 0.13 - 3.0 if right else x - 0.13
    if col == COR:
        set_fill(box(s, x - 0.28, AY - 0.28, 0.56, 0.56, fill=COR, shape="oval"), COR, alpha=0.3)
    yb = 2.68 if up else 4.66
    if up:
        line(s, x, AY - 0.16, x, 3.8, DK_LINE, 1.0)
    else:
        line(s, x, AY + 0.16, x, 4.6, DK_LINE, 1.0)
    pill(s, x + 0.13 if right else x - 0.13, yb, (dt, S(P6, 9, INK if col == MIN else WHT)), h=0.26,
         fill=col, align="r" if right else "l", padx=0.1)
    text(s, bx_, yb + 0.31, 3.0, 0.28, P(ttl, S("bold", 12.5, WHT), a=a), wrap=False, check=False)
    text(s, bx_, yb + 0.58, 3.0, 0.22, P(dsc, S("reg", 9.5, FNT), a=a), wrap=False, check=False)
    text(s, bx_, yb + 0.81, 3.0, 0.22, P(stores, S(P6, 9.5, WHT), a=a), wrap=False, check=False)
    box(s, x - 0.14, AY - 0.14, 0.28, 0.28, fill=col, line=INK, lw=2.5, shape="oval")
box(s, xm(2), 5.9, xm(26) - xm(2), 0.32, fill=IND, shape="round", adj=[0.5],
    paras=P([("시리즈 A 120억 원", S("semi", 10, WHT)), ("   런웨이 24개월 · 2028년 12월까지", S("reg", 10, IND_T2))], a="c"),
    inset=0, inset_tb=0, check=False)

# ════════════════════════════════════════════════════════════════════
# 19 재무 계획 — 매출 막대 (네이티브) + 재무 표 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = hslide("매출은 2029년 347억 원까지 연평균 107% 늘고, 영업이익은 2029년 흑자로 전환한다", 2,
           src="주: 2026E는 1–9월 실적 + 10–12월 전망. 매출 = 연초·연말 ARR 평균. 연평균 성장률은 2026E→2029E 기준\n출처: 모락랩스 재무 모델 v3.2(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 재무 차트 + 표] 막대는 네이티브 차트(값 레이블 알약 포함), 표는 네이티브 표입니다. 실적 열은 흰 바탕, 전망 열(2027E~)은 연한 틴트. 표의 매출 행과 차트 값이 같아야 하며, 아래 영업이익 알약은 도형이므로 값을 바꾸면 함께 고치세요.")
yrs = ["2025A", "2026E", "2027E", "2028E", "2029E"]
rev = [7.9, 39.2, 104.0, 210.0, 346.5]
op = [-38.0, -62.0, -85.0, -40.0, 28.0]
text(s, ML, 2.4, 3, 0.26, P("매출 (억 원)", T_LBL), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = yrs
cd.add_series("매출", rev, number_format="0.0")
CX_, CY_, CW_, CH_ = ML + 0.95, 2.55, span(6) - 1.05, 3.25
PL = (0.0, 0.14, 1.0, 0.72)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX_), E(CY_), E(CW_), E(CH_), cd)
ch = gf.chart
chart_base(ch, 9.5, MUT, face="poppins-500", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 400, 0
axis_style(ch.category_axis, MUT, 9.5, line=BRD, lw=1.5, face="pretendard-500")
pl = ch.plots[0]
pl.gap_width = 66
ser = pl.series[0]
fill_of(ser.format, IND)
for i in (2, 3):
    fill_of(ser.points[i].format, IND_T3)
fill_of(ser.points[4].format, COR)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = "0.0", False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(9.5), rgb(INK)
dl.font.name = "Poppins SemiBold"
pillify(ser._element.find(qn("c:dLbls")), IND_T1)
chart_text(ch)
cc, bwd, vy, _ = bar_geom(CX_, CY_, CW_, CH_, PL, 5, 66, 400)
text(s, ML, 6.0, 0.95, 0.24, P("영업이익", S("semi", 9.5, MUT)), wrap=False, check=False)
for i, v in enumerate(op):
    t = f"{'+' if v > 0 else '−'}{abs(v):.0f}"
    pill(s, cc(i), 5.98, (t, S(P6, 9.5, MIN_S if v > 0 else COR_S)), h=0.28, fill=MIN_T1 if v > 0 else COR_T1, align="c", padx=0.12)
tx0 = cx(6) + 0.3
colw = [1.72] + [(CR - tx0 - 1.72) / 5] * 5
rowh = [0.44] + [0.41] * 6
tb = Table(s, tx0, 2.4, colw, rowh, name="financial-table")
tb.cell(0, 0, P("억 원", S("reg", 9, FNT)))
for c, y_ in enumerate(yrs, 1):
    tb.cell(0, c, P(y_, S(P6, 9.5, MUT), a="r"))
fin = [("연말 유료 매장(곳)", ["1,100", "2,900", "7,000", "13,000", "20,000"], False),
       ("연말 ARR", ["18.7", "60.9", "147.0", "273.0", "420.0"], False),
       ("매출", ["7.9", "39.2", "104.0", "210.0", "346.5"], True),
       ("매출총이익", ["4.8", "26.7", "74.9", "155.4", "259.9"], False),
       ("매출총이익률", ["61%", "68%", "72%", "74%", "75%"], False),
       ("영업이익", ["−38.0", "−62.0", "−85.0", "−40.0", "+28.0"], True)]
for r, (nm, vals, strong) in enumerate(fin, 1):
    tb.cell(r, 0, P(nm, S("semi" if strong else "reg", 10.5, INK if strong else MUT)))
    for c, v in enumerate(vals, 1):
        col = MIN_S if v.startswith("+") else INK
        tb.cell(r, c, P(v, S("semi" if strong else "reg", 10.5, col), a="r"))
    tb.hline(r, BRD, 0.5)
for r in range(7):
    for c in (3, 4, 5):
        tb.fill(r, c, SURF)
tb.hline(0, INK, 1.0)
tb.hline(5, INK, 0.75)
tb.finalize()
text(s, tx0, 5.5, CR - tx0, 0.9, [
    P("매장당 연 매출 210만 원과 월 이탈률 2.0%를 유지한다고 가정했다(가격 인상 미반영).", S("reg", 10, MUT), ls=1.35, sa=4, bullet="–"),
    P("2027~28년 영업손실 합계 125억 원은 보유 현금 35억 원 + 시리즈 A 120억 원 안에서 소화한다.", S("reg", 10, MUT), ls=1.35, bullet="–")])

# ════════════════════════════════════════════════════════════════════
# 20 투자 요청 — 큰 숫자 + 도넛 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = hslide("시리즈 A로 120억 원을 조달해 24개월 동안 매장 1.3만 곳까지 키운다", 2,
           src="주: 자금 사용처는 24개월 누적 계획. 인원 증가는 2026년 10월 대비 2027년 말 기준\n출처: 모락랩스 사업 계획(가상 데이터)",
           notes="[레이아웃 PITCH 02 헤드라인 · 투자 요청] 왼쪽 120pt 숫자는 요청 금액, 아래는 조건 4행. 도넛은 네이티브(조각 3개 이하, 구멍 64%)이고, 바깥 24눈금은 런웨이 24개월(다이얼 모티프 변주), 코랄 호는 ARR 200억 원 도달 시점(18개월)입니다. 금액을 바꾸면 중앙 합계와 오른쪽 사용처 목록의 금액·비율을 같이 고치세요.")
text(s, ML, 2.4, 5, 0.26, P([("THE ASK", S(P6, 9, IND_S, spc=2.6)), ("    투자 요청", T_LBL)]), wrap=False, check=False)
big(s, ML - 0.06, 2.85, span(4) + 0.5, [("120", S(PX, 120, IND, spc=-4)), ("억 원", S("xbold", 28, INK, spc=-0.5))], 120, name="hero-number")
kv_rows(s, ML, 4.45, span(4) - 0.1, [("라운드", "시리즈 A · 상환전환우선주"), ("클로징 목표", "2026년 12월"),
                                     ("리드 투자 확약", "60억 원"), ("런웨이", "24개월 · 2028년 12월까지")],
        rh=0.44, vst=S("semi", 11, INK))
uses = [("제품·AI", 54, IND, "개발·데이터 인력 17명 → 38명, 수요 예측 v3, 프랜차이즈 본사 콘솔"),
        ("영업·마케팅", 42, COR, "영업·온보딩 인력 12명 → 30명, 5대 광역시 거점, 첫 달 무료 온보딩"),
        ("거래처 연동·운영", 24, AMB, "연동 거래처 1,300곳 → 3,000곳, 선정산 운영 자금")]
cd = CategoryChartData()
cd.categories = [u[0] for u in uses]
cd.add_series("자금 사용처", [u[1] for u in uses])
DS = 3.3
DXc, DYc = cx(4) + 0.78, 2.62
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DXc), E(DYc), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9.5, MUT, plot_layout=(0.04, 0.04, 0.92, 0.92))
pl = ch.plots[0]
pl.has_data_labels = False
for i, u in enumerate(uses):
    pt = pl.series[0].points[i]
    fill_of(pt.format, u[2], line=WHT, lw=2.5)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "64")
fa = dn.find(qn("c:firstSliceAng"))
if fa is not None:
    fa.set("val", "0")
chart_text(ch)
ccx, ccy = DXc + DS / 2, DYc + DS / 2
# 다이얼 변주: 24개월 런웨이 눈금 + 18개월 ARR 200억 호
RD = 1.95
dial(s, ccx, ccy, RD, INK, ring_a=0.12, tick_a=0.45, rings=(1.0,), n=24, band=(0.875, 0.93))
arc_deg(s, ccx, ccy, RD * 1.04, -90, -90 + 18 * 15, COR, 0.05)
ex, ey = ccx + RD * 1.04 * math.cos(math.radians(180)), ccy + RD * 1.04 * math.sin(math.radians(180))
box(s, ex - 0.11, ey - 0.11, 0.22, 0.22, fill=COR, line=WHT, lw=2.0, shape="oval")
text(s, ex - 1.45, ey - 0.42, 1.35, 0.4, [P("18개월", S(P6, 9.5, COR_S), a="r"), P("ARR 200억 원", S("semi", 9, INK), a="r")],
     wrap=False, check=False)
text(s, ccx - 1.0, ccy - 0.42, 2.0, 0.5, P([("120", S(PX, 28, INK, spc=-0.8)), ("억 원", S("xbold", 14, INK))], a="c"),
     wrap=False, check=False)
text(s, ccx - 1.0, ccy + 0.14, 2.0, 0.24, P("눈금 1칸 = 1개월", S("reg", 9, MUT), a="c"), wrap=False, check=False)
rx = 9.6
rw = CR - rx
rule(s, rx, CR, 2.55, INK, 1.0)
for i, (nm, v, col, dsc) in enumerate(uses):
    y = 2.55 + i * 1.17
    box(s, rx, y + 0.24, 0.14, 0.14, fill=col, shape="oval")
    text(s, rx + 0.24, y + 0.16, rw - 1.3, 0.3, P(nm, S("bold", 12.5, INK)), wrap=False, check=False)
    text(s, CR - 1.2, y + 0.16, 1.2, 0.3, P([(f"{v}억", S(P6, 12, INK)), (f"  {round(v / 1.2)}%", S(P6, 10, FNT))], a="r"),
         wrap=False, check=False)
    text(s, rx + 0.24, y + 0.52, rw - 0.24, 0.55, P(dsc, S("reg", 10, MUT), ls=1.35))
    rule(s, rx, CR, y + 1.17)

# ════════════════════════════════════════════════════════════════════
# 21 마무리 — 아침의 앰버 원
# ════════════════════════════════════════════════════════════════════
s = D.slide("PITCH 01 표지", notes="[레이아웃 PITCH 01 표지 · 마무리 — 아침] 표지 레이아웃을 재사용하고 플레이스홀더를 지웠습니다. 표지의 '밤'(인디고, 21:40 코랄 점)과 짝을 이루는 '아침'(앰버 풀블리드, 지나간 밤의 흰 호, 07:00 코랄 점)입니다. 표지 시각을 바꾸면 이 장의 호와 캡슐 문구도 함께 바꾸세요.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
bg(s, AMB)
CLX, CLY, CLR = 10.05, 3.75, 3.9
dial(s, CLX, CLY, CLR, WHT, ring_a=0.5, tick_a=0.85, rings=(1.0, 0.62, 0.38), discs=((0.62, 0.14), (0.38, 0.16)),
     labels=((0, "00"), (12, "12")), lab_col=WHT, lab_r=0.5)
AR2 = CLR * 0.76
arc_deg(s, CLX, CLY, AR2, tang(7), tang(21 + 40 / 60), WHT, 0.05, alpha=0.35, caps=False)
arc_deg(s, CLX, CLY, AR2, tang(21 + 40 / 60), tang(7), WHT, 0.16)
px, py = dial_pt(CLX, CLY, AR2, 21 + 40 / 60)
box(s, px - 0.14, py - 0.14, 0.28, 0.28, fill=IND, line=AMB, lw=3.0, shape="oval")
px, py = dial_pt(CLX, CLY, AR2, 7)
set_fill(box(s, px - 0.42, py - 0.42, 0.84, 0.84, fill=COR, shape="oval"), COR, alpha=0.3)
box(s, px - 0.22, py - 0.22, 0.44, 0.44, fill=COR, line=AMB, lw=3.0, shape="oval")
text(s, px - 0.6, py + 0.42, 1.2, 0.26, P("07:00", S(P6, 11, INK, spc=0.6), a="c"), wrap=False, check=False)
capsule_note(s, 8.3, 3.05, 3.7, "07:00", "입고 완료", "23개 품목을 재고에 반영했어요", MIN)
capsule_note(s, 8.8, 4.0, 3.2, "21:40", "오늘 밤 발주안 예정", "평소처럼 승인만 하세요", COR)
text(s, ML, 0.62, 3, 0.45, P([("morak", S(PX, 22, INK, spc=-0.6)), (".", S(PX, 22, WHT))]), wrap=False, check=False)
text(s, ML, 1.8, 4, 0.26, P("THANK YOU", S(P6, 10, INK, spc=3.2)), wrap=False, check=False)
text(s, ML, 2.3, 6.2, 1.75, P("내일 장보기는\n오늘 밤 끝납니다.", S("xbold", 44, INK, spc=-1.8), ls=1.08), check=False)
text(s, ML, 4.3, 5.6, 0.4, P("모락랩스 시리즈 A — 120억 원, 2026년 12월 클로징 목표", S("reg", 14, INK)), check=False)
rule(s, ML, ML + 5.2, 5.55, INK, 1.0)
text(s, ML, 5.72, 3, 0.26, P("정하린 대표이사", S("semi", 12, INK)), wrap=False, check=False)
text(s, ML, 6.02, 4, 0.24, P("harin@morak.example", S(P5, 11, INK)), wrap=False, check=False)
text(s, ML + 2.9, 5.72, 2.4, 0.26, P("IR 자료실", S("semi", 12, INK)), wrap=False, check=False)
text(s, ML + 2.9, 6.02, 2.4, 0.24, P("morak.example/ir", S(P5, 11, INK)), wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
names = ["cover", "agenda", "one-liner", "chapter-divider-problem", "problem-big-number", "solution-overnight-pipeline",
         "product-annotated-screen", "customer-quote-dark", "chapter-divider-market", "market-tam-sam-som",
         "traction-hero-chart", "cohort-retention-line", "business-model-money-flow", "unit-economics-waterfall",
         "competition-matrix-table", "chapter-divider-team-ask", "team-founders-org", "roadmap-timeline",
         "financial-plan", "the-ask-use-of-funds", "closing"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 5, 11, 14, 21], open(os.path.join(HERE, "_preview.json"), "w"))
print("saved", out, "slides:", len(D.prs.slides), "names:", len(names))
print("\n".join(WARN) if WARN else "no overflow warnings")
