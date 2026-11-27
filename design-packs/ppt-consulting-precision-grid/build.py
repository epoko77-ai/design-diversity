# -*- coding: utf-8 -*-
"""ppt-consulting-precision-grid — renewal v5 네이티브 템플릿 (20장).
실행: python3 build.py  → template.pptx
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (기존 팩 색 그대로) ─────────────────────────────────────────
INK, MUT, FNT, RUL, SUR = "1A1A1A", "6B7280", "9CA3AF", "D1D5DB", "F4F5F7"
ACC, NEU, LGT, WHT = "0B5FFF", "C9CDD3", "E5E7EB", "FFFFFF"
TINT = "EEF3FF"

THEME = {
    "name": "Consulting Precision Grid",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": SUR, "accent1": ACC, "accent2": "9CA3AF",
               "accent3": NEU, "accent4": MUT, "accent5": "8FB0FF", "accent6": "0A3FA8",
               "hlink": ACC, "folHlink": MUT},
    "major": "Pretendard SemiBold", "minor": "Pretendard",
}

# ── 그리드 ────────────────────────────────────────────────────────────
ML, CW = 0.6, 12.133
CR = ML + CW
GUT = 0.15
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("semi", 22, INK, spc=-0.3)
T_H2 = S("semi", 12, INK)
T_H3 = S("semi", 11, INK)
T_BODY = S("reg", 11, INK)
T_BODYM = S("reg", 10, MUT)
T_SMALL = S("reg", 9, MUT)
T_SRC = S("reg", 7.5, MUT)
T_SRCB = S("semi", 7.5, MUT)
T_EXH = S("mono", 7.5, MUT, spc=0.6)
T_LBL = S("mono", 7.5, FNT, spc=0.5)

SECTIONS = ["현황 진단", "고객·경쟁", "전략 옵션", "실행 계획"]

D = Deck(THEME)
D.prs.core_properties.title = "컨설팅 정밀그리드 — 전략 보고서 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "01 표지", 5: "02 본문 · 액션 타이틀", 2: "03 간지", 6: "04 빈 화면"})

# 기본 텍스트 크기 12pt
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo_cover = D.layouts["01 표지"]
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 2.45, span(8), 1.5, 40, "semi", INK, spc=-1.0, ls=1.04, prompt="보고서 제목 (2줄 이내)")
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.15, span(7), 0.8, 14, "reg", MUT, ls=1.35, prompt="부제 — 목적·대상·범위")
lo_body = D.layouts["02 본문 · 액션 타이틀"]
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.TITLE)[0], ML, 0.62, CW, 0.86, 22, "semi", INK,
                  spc=-0.3, ls=1.08, prompt="결론을 한 문장으로 쓴 액션 타이틀 (최대 2줄)")
lo_div = D.layouts["03 간지"]
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.TITLE)[0], cx(5), 2.55, span(7), 0.75, 36, "semi", INK,
                  spc=-0.8, ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.BODY)[0], cx(5), 3.45, span(6), 0.85, 13, "reg", MUT,
                  ls=1.4, prompt="섹션의 핵심 결론 1~2문장")

sc = D.scratch()
DOC = "NOVALINK  ·  BOARD PRE-READ  ·  2026.12"
# 본문 레이아웃 장식
D.move_to_layout(line(sc, ML, 1.56, CR, 1.56, INK, 0.75), "02 본문 · 액션 타이틀")
for lname in ("02 본문 · 액션 타이틀", "03 간지", "04 빈 화면"):
    D.move_to_layout(line(sc, ML, 6.84, CR, 6.84, RUL, 0.5), lname)
    D.move_to_layout(text(sc, CR - 4.6, 6.93, 4.0, 0.2, P(DOC, S("mono", 7, FNT, spc=0.4), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.5, 6.92, 0.5, 0.2, S("mono", 8, INK)), lname)
# 표지 레이아웃 장식
D.move_to_layout(text(sc, ML, 0.55, 5, 0.22, P([("NOVALINK", S("monob", 8.5, INK, spc=1.2)),
                                                 ("   /   BOARD PRE-READ", S("mono", 8.5, FNT, spc=1.2))]),
                      wrap=False, check=False), "01 표지")
D.move_to_layout(line(sc, ML, 5.95, CR, 5.95, INK, 0.75), "01 표지")


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def tracker(s, active=None, kicker=None):
    y = 0.3
    if kicker:
        text(s, ML, y, 6, 0.2, P(kicker, S("mono", 7.5, MUT, spc=0.8)), wrap=False, check=False)
        return
    x = ML
    for i, name in enumerate(SECTIONS):
        on = i == active
        runs = [(f"0{i+1}  ", S("mono", 7.5, ACC if on else FNT)),
                (name, S("semi", 8.5, INK) if on else S("med", 8.5, FNT))]
        w = text_fit_w([P(runs)])
        text(s, x, y, w + 0.1, 0.2, P(runs), wrap=False, check=False)
        if on:
            line(s, x, y + 0.255, x + w, y + 0.255, ACC, 1.25)
        x += w + 0.34


def sticker(s, label):
    st = S("mono", 7, INK, spc=0.6)
    w = text_fit_w([P(label, st)]) + 0.22
    box(s, CR - w, 0.27, w, 0.24, line=INK, lw=0.75, paras=P(label, st, a="c"), inset=0.05, inset_tb=0.0)


def source(s, src):
    paras = []
    for ln in src.split("\n"):
        if ":" in ln[:4]:
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", T_SRCB), (v, T_SRC)], ls=1.2))
        else:
            paras.append(P(ln, T_SRC, ls=1.2))
    text(s, ML, 6.93, span(8) + 0.4, 0.42, paras)


def body(title, src=None, active=None, kicker=None, notes=None, stick=None):
    s = D.slide("02 본문 · 액션 타이틀", notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.08))
    _check_fit(P(title, T_TITLE, ls=1.08), CW, 0.9, label="title")
    tracker(s, active, kicker)
    if src:
        source(s, src)
    if stick:
        sticker(s, stick)
    return s


def exhibit(s, x, y, w, num, title, unit=None):
    text(s, x, y, w, 0.18, P(f"EXHIBIT {num:02d}", T_EXH), wrap=False, check=False)
    runs = [(title, T_H2)] + ([("  " + unit, S("reg", 10, MUT))] if unit else [])
    text(s, x, y + 0.2, w, 0.26, P(runs), wrap=False, check=False)


def sowhat(s, x, y, w, items, label="SO WHAT", gap=0.16, head_size=11.5, body_size=10):
    text(s, x, y, w, 0.18, P(label, S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
    line(s, x, y + 0.27, x + w, y + 0.27, INK, 0.75)
    yy = y + 0.42
    for i, (head, desc) in enumerate(items):
        hs = S("semi", head_size, INK)
        ds = S("reg", body_size, MUT)
        hh = _check_fit(P(head, hs, ls=1.2), w - 0.32, 5) / 72
        dh = _check_fit(P(desc, ds, ls=1.35), w - 0.32, 5) / 72
        text(s, x, yy + 0.01, 0.3, 0.2, P(f"{i+1:02d}", S("mono", 8, ACC)), wrap=False, check=False)
        text(s, x + 0.32, yy, w - 0.32, hh + 0.02, P(head, hs, ls=1.2), check=False)
        text(s, x + 0.32, yy + hh + 0.06, w - 0.32, dh + 0.02, P(desc, ds, ls=1.35), check=False)
        yy += hh + dh + 0.06 + gap
        if i < len(items) - 1:
            line(s, x + 0.32, yy - gap / 2, x + w, yy - gap / 2, RUL, 0.5)
    return yy


def legend_sq(s, x, y, items, size=8.5):
    """[(label, fill, line, dash)] 가로 범례."""
    for label, fill, ln, dash in items:
        box(s, x, y + 0.035, 0.11, 0.11, fill=fill, line=ln, lw=0.75, dash=dash)
        st = S("reg", size, MUT)
        w = text_fit_w([P(label, st)])
        text(s, x + 0.16, y, w + 0.05, 0.18, P(label, st), wrap=False, check=False)
        x += 0.16 + w + 0.28


def tag(s, x, y, w, label, kind, h=0.24, size=8):
    if kind == "solid":
        box(s, x, y, w, h, fill=ACC, paras=P(label, S("semi", size, WHT), a="c"), inset=0.02, inset_tb=0)
    elif kind == "outline":
        box(s, x, y, w, h, fill=WHT, line=ACC, lw=0.75, paras=P(label, S("semi", size, ACC), a="c"), inset=0.02, inset_tb=0)
    elif kind == "muted":
        box(s, x, y, w, h, fill=WHT, line=FNT, lw=0.75, paras=P(label, S("med", size, MUT), a="c"), inset=0.02, inset_tb=0)
    elif kind == "dashed":
        box(s, x, y, w, h, fill=WHT, line=FNT, lw=0.75, dash="dash", paras=P(label, S("med", size, MUT), a="c"), inset=0.02, inset_tb=0)


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지", notes="[레이아웃 01 표지] 제목·부제는 플레이스홀더입니다. 우측 막대 모티프는 덱의 핵심 수치(시장 규모 추이)를 추상화한 도형이므로, 주제에 맞게 막대 높이만 조정하거나 삭제하세요. 하단 메타 4칸은 작성 부서·일자·버전·문서 번호.")
fill_tf(s.shapes.title.text_frame, P("물류 SaaS의 2막,\n통합 플랫폼으로 다시 성장한다", S("semi", 40, INK, spc=-1.0), ls=1.04))
fill_tf(s.placeholders[1].text_frame, P("노바링크 2027–2029 중기 성장 전략\n이사회 사전 검토 자료 — TMS–WMS 통합 전환과 380억 원 투자안", S("reg", 14, MUT), ls=1.35))
text(s, ML, 2.1, 6, 0.2, P("STRATEGY REVIEW  —  FY2027–29", S("mono", 8.5, ACC, spc=1.0)), wrap=False, check=False)
sticker(s, "CONFIDENTIAL · 이사회 사전 배포용")
# 데이터 모티프 — 시장 규모 2021–2030E
mk = [0.82, 0.97, 1.15, 1.36, 1.58, 1.84, 2.15, 2.49, 2.88, 3.31]
mx0, mw, base, mh = cx(8) + 0.1, CR - cx(8) - 0.1, 4.55, 2.55
bw = (mw - 9 * 0.1) / 10
for i, v in enumerate(mk):
    h = mh * v / 3.31
    xx = mx0 + i * (bw + 0.1)
    if i == 4:
        box(s, xx, base - h, bw, h, fill=ACC)
    elif i < 4:
        box(s, xx, base - h, bw, h, fill=NEU)
    else:
        box(s, xx, base - h, bw, h, fill=WHT, line=FNT, lw=0.75)
line(s, mx0 - 0.05, base, CR, base, INK, 0.75)
text(s, mx0, base + 0.06, 1, 0.18, P("2021", S("mono", 7, FNT)), wrap=False, check=False)
text(s, CR - 1, base + 0.06, 1, 0.18, P("2030E", S("mono", 7, FNT), a="r"), wrap=False, check=False)
text(s, mx0 + 4 * (bw + 0.1) - 0.3, base - mh * 1.58 / 3.31 - 0.24, bw + 0.6, 0.18,
     P("1.6조", S("mono", 7.5, ACC), a="c"), wrap=False, check=False)
text(s, mx0 + 9 * (bw + 0.1) - 0.3, base - mh - 0.24, bw + 0.6, 0.18, P("3.3조", S("mono", 7.5, INK), a="c"), wrap=False, check=False)
text(s, mx0, base + 0.26, mw, 0.18, P("국내 물류 SaaS 시장, 조 원", S("reg", 7.5, FNT)), wrap=False, check=False)
meta = [("PREPARED BY", "전략기획실 · 경영지원본부"), ("DATE", "2026년 12월 4일"),
        ("VERSION", "v2.3 — 이사회 사전 배포본"), ("DOCUMENT NO.", "NL-STR-2026-014")]
for i, (k, v) in enumerate(meta):
    text(s, cx(i * 3), 6.1, span(3), 0.18, P(k, T_LBL), wrap=False, check=False)
    text(s, cx(i * 3), 6.32, span(3), 0.25, P(v, S("reg", 10, INK)), check=False)

# ════════════════════════════════════════════════════════════════════
# 02 요약
# ════════════════════════════════════════════════════════════════════
s = body("요약 — 시장은 두 배로 커지지만 노바링크는 뒤처지고 있으며, TMS–WMS 통합 플랫폼 전환이 가장 큰 가치를 만든다",
         src="주: 점유율은 국내 물류 SaaS 시장(TMS·WMS·화물중개·라스트마일) 매출 기준\n출처: 노바링크 재무제표, 노바링크 시장 추정 모델(부록 p.19), 고객 설문(n=214)",
         kicker="EXECUTIVE SUMMARY",
         notes="[레이아웃 요약 — SCR 3단] 핵심 메시지 3개를 상황→문제→해결 순으로. 메시지는 완결된 문장(주어+결론), 근거는 2줄 이내, 우측에는 메시지를 대표하는 숫자 하나. 하단 띠는 이사회·경영진에 요청하는 결정 사항.")
text(s, cx(0), 1.8, 0.6, 0.18, P("#", T_LBL), wrap=False, check=False)
text(s, cx(1), 1.8, 3, 0.18, P("핵심 메시지", T_LBL), wrap=False, check=False)
text(s, cx(9), 1.8, span(3), 0.18, P("핵심 수치", T_LBL, a="r"), wrap=False, check=False)
line(s, ML, 2.04, CR, 2.04, RUL, 0.5)
rows = [
    ("시장은 2030년 3.3조 원까지 두 배로 커지지만, 노바링크는 2024년부터 시장보다 느리게 성장해 점유율이 2023년 13.6%에서 11.6%로 2%p 낮아졌다.",
     "2023–25년 연평균 성장률 8.6% — 같은 기간 시장 17.2%, 1위 A사 24.4%. 격차는 WMS와 통합 수요에서 벌어졌다.",
     "11.6%", "노바링크 점유율, 2025년 (2023년 13.6%)"),
    ("고객이 공급사를 바꾸는 1·2위 이유는 API 통합(58%)과 AI 자동화(51%)로, 노바링크가 경쟁사 대비 가장 약한 두 영역과 겹친다.",
     "역량 평가에서 노바링크는 대기업 고객 기반은 1위지만, API 통합과 AI 기능은 모두 5개사 중 공동 4위다.",
     "58%", "교체 사유 1위 ‘API 통합 부족’ (n=214)"),
    ("TMS–WMS 통합 플랫폼(옵션 B)이 2029년 매출 4,050억 원, 영업이익률 14%로 세 옵션 중 NPV가 가장 높다.",
     "누적 투자 380억 원, NPV 1,180억 원. 다각화(옵션 C)는 매출은 더 크지만 투자 900억 원에 이익률 7%로 가치가 낮다.",
     "4,050억", "옵션 B 2029년 매출 (2025년 1,840억 원)"),
]
y0 = 2.16
for i, (head, sub, fig, cap) in enumerate(rows):
    y = y0 + i * 1.3
    text(s, cx(0), y + 0.06, 0.6, 0.22, P(f"0{i+1}", S("mono", 10, ACC)), wrap=False, check=False)
    text(s, cx(1), y, span(7) + 0.2, 0.56, P(head, S("semi", 13.5, INK), ls=1.22))
    text(s, cx(1), y + 0.66, span(7) + 0.2, 0.5, P(sub, S("reg", 10, MUT), ls=1.35))
    text(s, cx(9), y - 0.04, span(3), 0.6, P(fig, S("light", 34, INK, spc=-0.6), a="r"), check=False)
    text(s, cx(9), y + 0.66, span(3), 0.36, P(cap, S("reg", 8.5, MUT), a="r", ls=1.3))
    line(s, ML, y + 1.2, CR, y + 1.2, RUL, 0.5)
box(s, ML, 6.12, CW, 0.5, fill=SUR)
text(s, ML + 0.18, 6.27, 2.2, 0.2, P("DECISION REQUESTED", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
text(s, cx(2) + 0.2, 6.23, span(9), 0.28,
     P([("2027–29 투자 한도 380억 원 승인 및 WMS 사업부 신설", S("semi", 11, INK)), ("   상세 p.18", S("reg", 9, MUT))]), check=False)

# ════════════════════════════════════════════════════════════════════
# 03 이슈 트리
# ════════════════════════════════════════════════════════════════════
s = body("핵심 질문 — ‘2029년 매출 4,000억 원은 가능한가’를 세 갈래로 나눠 검증했다. 여섯 가설 중 둘은 지지됐고 하나는 기각됐다",
         src="주: 가설 상태는 2026년 11월 28일 기준. 지지 = 독립 근거 2개 이상 확보, 검증 중 = 근거 수집 진행, 기각 = 반증 근거 확보\n출처: 노바링크 전략기획실 이슈 트래커",
         kicker="KEY QUESTION",
         notes="[레이아웃 이슈 트리] 핵심 질문 → 하위 질문(MECE) → 검증 가능한 가설. 오른쪽 상태 태그는 지지(채움)·검증 중(외곽선)·기각·데이터 부족 4종. 연결선은 직선 도형이므로 박스를 옮기면 함께 조정하세요.")
for xx, lab in ((ML, "핵심 질문"), (3.75, "하위 질문"), (7.5, "가설"), (11.65, "상태")):
    text(s, xx, 1.8, 2, 0.18, P(lab, T_LBL), wrap=False, check=False)
line(s, ML, 2.04, CR, 2.04, RUL, 0.5)
LH, leaf_y = 0.58, [2.22, 2.9, 3.74, 4.42, 5.26, 5.94]
leaves = [("H1.1", "이탈률을 8.1%에서 4%대로 낮출 수 있다", "검증 중", "outline"),
          ("H1.2", "가격 체계 개편으로 고객당 매출을 연 7% 높일 수 있다", "지지", "solid"),
          ("H2.1", "TMS–WMS 통합 패키지에 대한 지불 의향이 충분하다", "지지", "solid"),
          ("H2.2", "C사 대비 WMS 기능 격차를 18개월 안에 해소할 수 있다", "검증 중", "outline"),
          ("H3.1", "화물중개 진입 시 B사와의 가격 경쟁을 피할 수 있다", "기각", "muted"),
          ("H3.2", "동남아 TMS 파일럿이 2027년 안에 손익분기에 도달한다", "데이터 부족", "dashed")]
branches = [("Q1", "기존 TMS 고객 기반에서 성장을 회복할 수 있는가?"),
            ("Q2", "WMS 점유율을 11%에서 17%로 끌어올릴 수 있는가?"),
            ("Q3", "신규 영역 진입이 수익성을 훼손하지 않는가?")]
root_c = (leaf_y[0] + leaf_y[5] + LH) / 2
box(s, ML, root_c - 0.8, 2.75, 1.6, fill=INK, anchor="m", inset=0.18, paras=[
    P("핵심 질문", S("mono", 7.5, FNT, spc=0.6), sa=4),
    P("노바링크는 2029년 매출 4,000억 원을 달성할 수 있는가?", S("semi", 13.5, WHT), ls=1.25, sa=6),
    P("2025년 1,840억 원 → 연평균 21% 성장 필요", S("reg", 9, FNT), ls=1.3)])
line(s, ML + 2.75, root_c, 3.55, root_c, MUT, 0.75)
bcs = []
for g, (code, q) in enumerate(branches):
    a, b = leaf_y[2 * g], leaf_y[2 * g + 1]
    c = (a + b + LH) / 2
    bcs.append(c)
    box(s, 3.75, c - 0.45, 3.3, 0.9, fill=WHT, line=INK, lw=0.75, anchor="m", inset=0.14, paras=[
        P(code, S("mono", 7.5, ACC, spc=0.4), sa=3), P(q, S("semi", 11, INK), ls=1.25)])
    line(s, 3.55, c, 3.75, c, MUT, 0.75)
    line(s, 7.05, c, 7.3, c, MUT, 0.75)
    line(s, 7.3, a + LH / 2, 7.3, b + LH / 2, MUT, 0.75)
line(s, 3.55, bcs[0], 3.55, bcs[2], MUT, 0.75)
for i, (code, h, stt, kind) in enumerate(leaves):
    y = leaf_y[i]
    line(s, 7.3, y + LH / 2, 7.5, y + LH / 2, MUT, 0.75)
    box(s, 7.5, y, 3.95, LH, fill=SUR, anchor="m", inset=0.12, paras=P([(code + "   ", S("mono", 7.5, MUT)), (h, S("reg", 10, INK))], ls=1.25))
    tag(s, 11.65, y + (LH - 0.26) / 2, 1.08, stt, kind, h=0.26)

# ════════════════════════════════════════════════════════════════════
# 04 목차
# ════════════════════════════════════════════════════════════════════
s = body("목차", kicker="CONTENTS",
         notes="[레이아웃 목차] 섹션 번호·제목·포함 내용·시작 페이지. 부록은 회색으로 낮춥니다. 섹션이 5개를 넘으면 행 높이를 0.72in로 줄이세요.")
secs = [("01", "현황 진단", "시장 규모와 성장률, 노바링크의 성장 궤적, 세그먼트별 점유율, 2026년 수익성 브리지", "05"),
        ("02", "고객·경쟁", "경쟁사 5개사 역량 비교, 고객 설문(n=214)과 심층 인터뷰 24건", "10"),
        ("03", "전략 옵션", "성장 영역 우선순위, 세 가지 전략 옵션 비교, 2029년 매출 드라이버 분해", "12"),
        ("04", "실행 계획", "24개월 로드맵, 재무 전망, 핵심 리스크, 이사회 결정 요청 사항", "15"),
        ("A", "부록", "시장 규모 추정 방법론, 조사 개요, 용어 정의", "19")]
line(s, ML, 1.98, CR, 1.98, RUL, 0.5)
for i, (n, t, d, p) in enumerate(secs):
    y = 1.98 + i * 0.9
    last = n == "A"
    text(s, cx(0), y + 0.31, 0.8, 0.25, P(n, S("mono", 11, FNT if last else ACC)), wrap=False, check=False)
    text(s, cx(1), y + 0.24, span(4), 0.42, P(t, S("semi", 20, MUT if last else INK, spc=-0.3)), check=False)
    text(s, cx(5), y + 0.2, span(5) + 0.4, 0.5, P(d, S("reg", 10.5, FNT if last else MUT), ls=1.35))
    text(s, cx(11), y + 0.33, span(1), 0.22, P(p, S("mono", 10, FNT if last else INK), a="r"), wrap=False, check=False)
    line(s, ML, y + 0.9, CR, y + 0.9, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 05 간지
# ════════════════════════════════════════════════════════════════════
s = D.slide("03 간지", notes="[레이아웃 03 간지] 섹션 번호(Pretendard Thin)·제목·핵심 결론은 레이아웃 플레이스홀더. 하단 목록은 이 섹션에 포함된 페이지 — 번호와 제목을 실제 덱에 맞게 고치세요.")
tracker(s, 0)
fill_tf(s.shapes.title.text_frame, P("현황 진단", S("semi", 36, INK, spc=-0.8)))
fill_tf(s.placeholders[1].text_frame, P("시장은 빠르게 커지고 있지만, 노바링크의 성장은 2024년을 기점으로 시장을 밑돌기 시작했다.", S("reg", 13, MUT), ls=1.4))
text(s, 0.42, 1.25, 4.8, 2.9, P("01", S("thin", 190, ACC, spc=-6)), wrap=False, check=False)
text(s, ML, 4.32, 3, 0.2, P("SECTION 01 / 04", T_LBL), wrap=False, check=False)
text(s, cx(5), 2.25, 3, 0.2, P("SECTION 01", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
line(s, cx(5), 4.55, CR, 4.55, INK, 0.75)
items = [("06", "시장 규모와 성장률 전망"), ("07", "노바링크와 시장의 성장 궤적"), ("08", "세그먼트별 경쟁 구도"), ("09", "2026년 영업이익 브리지")]
for i, (p, t) in enumerate(items):
    y = 4.55 + i * 0.4
    text(s, cx(5), y + 0.11, 0.5, 0.2, P(p, S("mono", 8.5, ACC)), wrap=False, check=False)
    text(s, cx(5) + 0.55, y + 0.09, span(6), 0.24, P(t, S("reg", 11, INK)), check=False)
    line(s, cx(5), y + 0.4, CR, y + 0.4, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 06 시장 규모 — 세로 막대 (네이티브 차트)
# ════════════════════════════════════════════════════════════════════
s = body("국내 물류 SaaS 시장은 2030년 3.3조 원으로 5년 만에 두 배가 되지만, 연평균 성장률은 18%에서 16%로 낮아진다",
         src="주: 2026E 이후는 기본 시나리오. 소프트웨어 구독·라이선스 매출 기준(하드웨어·구축 컨설팅 제외)\n출처: 노바링크 시장 추정 모델(부록 p.19), 통계청 물류산업조사, 업계 인터뷰",
         active=0,
         notes="[레이아웃 차트 8 + 시사점 4] 막대는 네이티브 차트 — 우클릭 > 데이터 편집. 강조 막대 1개만 코발트, 실적은 회색, 전망은 점선 외곽선. CAGR 브래킷과 실적/전망 구분선은 도형이므로 값을 바꾸면 위치를 함께 옮기세요.")
exhibit(s, ML, 1.82, span(8), 1, "국내 물류 SaaS 시장 규모, 2021–2030E", "(조 원)")
legend_sq(s, cx(4) + 0.6, 2.04, [("실적", NEU, None, None), ("2025 기준", ACC, None, None), ("전망", WHT, FNT, "sysdash")])
cats = ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E"]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("시장 규모", mk, number_format='0.00')
CX, CY, CWd, CH = ML, 2.5, span(8), 3.95
PL = (0.0, 0.12, 1.0, 0.78)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, plot_layout=PL)
VMAX = 3.9
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 9, line=INK, lw=0.75)
pl = ch.plots[0]
pl.gap_width = 55
ser = pl.series[0]
fill_of(ser.format, NEU)
for i in range(10):
    pt = ser.points[i]
    if i == 4:
        fill_of(pt.format, ACC)
    elif i > 4:
        fill_of(pt.format, WHT, line=FNT, lw=0.75, dash="sysdash")
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0.00', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(9), rgb(INK)
pdl = ser.points[4].data_label
pdl.font.size, pdl.font.bold, pdl.font.color.rgb = Pt(9.5), True, rgb(ACC)
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 10, 55, VMAX)


def bracket(s, x1, x2, y, label, color=INK, st=None):
    line(s, x1, y, x2, y, FNT, 0.75)
    line(s, x1, y, x1, y + 0.07, FNT, 0.75)
    line(s, x2, y, x2, y + 0.07, FNT, 0.75)
    st = st or S("semi", 9, color)
    w = text_fit_w([P(label, st)]) + 0.16
    box(s, (x1 + x2) / 2 - w / 2, y - 0.11, w, 0.22, fill=WHT, paras=P(label, st, a="c"), inset=0.02, inset_tb=0, check=False)


bracket(s, cc(0), cc(4), vy(1.58) - 0.42, "CAGR +18%")
bracket(s, cc(4), cc(9), vy(3.31) - 0.4, "CAGR +16%")
xdiv = (cc(4) + cc(5)) / 2
line(s, xdiv, vy(1.84) - 0.55, xdiv, PY + PH, FNT, 0.5, dash="dash")
text(s, xdiv - 0.62, vy(1.84) - 0.55, 0.55, 0.18, P("실적", S("mono", 7.5, FNT), a="r"), wrap=False, check=False)
text(s, xdiv + 0.07, vy(1.84) - 0.55, 0.55, 0.18, P("전망", S("mono", 7.5, FNT)), wrap=False, check=False)
sowhat(s, cx(8) + 0.25, 1.82, CR - cx(8) - 0.25, [
    ("성장의 무게중심이 WMS로 이동한다", "2030년까지 늘어나는 1.7조 원 가운데 38%가 WMS에서 나온다. 단일 세그먼트로는 가장 큰 증가분이다."),
    ("둔화는 완만하다", "2025–30년 연평균 16%로 둔화 폭은 2%p다. 시장 포화가 아니라 도입률 상승의 감속이다."),
    ("점유율 1%p = 연 매출 330억 원", "2030년 시장 규모 기준. 점유율을 지키는 것만으로도 매출 수백억 원이 걸려 있다.")])

# ════════════════════════════════════════════════════════════════════
# 07 성장 지수 — 라인 (네이티브 차트)
# ════════════════════════════════════════════════════════════════════
s = body("노바링크는 2024년부터 시장보다 느리게 성장했고, 2025년에는 누적 성장 지수마저 시장 아래로 내려왔다",
         src="주: 매출 기준 지수(2020년 = 100). A사는 공시 매출 기준\n출처: 노바링크 재무제표, 금융감독원 전자공시(DART), 노바링크 시장 추정 모델",
         active=0,
         notes="[레이아웃 라인 차트 8 + 표 4] 라인은 네이티브 차트. 자사 계열만 코발트 2.25pt, 비교 계열은 잉크·회색 1.25pt. 범례 대신 선 끝 직접 라벨(텍스트 상자). 값을 바꾸면 끝 라벨 위치를 맞추세요.")
exhibit(s, ML, 1.82, span(8), 2, "매출 성장 지수, 2020–2025", "(2020년 = 100)")
yrs = ["2020", "2021", "2022", "2023", "2024", "2025"]
ser_d = [("A사", [100, 122, 151, 188, 236, 291], FNT, 1.25), ("시장", [100, 119, 141, 167, 197, 229], INK, 1.25),
         ("노바링크", [100, 126, 160, 190, 212, 224], ACC, 2.25)]
cd = CategoryChartData()
cd.categories = yrs
for nm, vals, _, _ in ser_d:
    cd.add_series(nm, vals)
CX, CY, CWd, CH = ML, 2.5, span(8), 3.95
PL = (0.06, 0.06, 0.78, 0.84)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, FNT, 8.5)
va.maximum_scale, va.minimum_scale, va.major_unit = 320, 0, 100
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(LGT)
va.major_gridlines.format.line.width = Pt(0.5)
axis_style(ch.category_axis, MUT, 9, line=INK, lw=0.75)
for k, (nm, vals, col, w) in enumerate(ser_d):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w)
    sr.marker.style = XL_MARKER_STYLE.NONE
    lp = sr.points[5]
    lp.marker.style = XL_MARKER_STYLE.CIRCLE
    lp.marker.size = 7 if nm == "노바링크" else 5
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(col)
    lp.marker.format.line.color.rgb = rgb(WHT)
# crossBetween=between 명시
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X0 + W0 / 6 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - v / 320)
ends = [("A사", 291, FNT, S("semi", 9.5, MUT)), ("시장", 229, INK, S("semi", 9.5, INK)), ("노바링크", 224, ACC, S("semi", 9.5, ACC))]
lab_y = {"A사": py_(291), "시장": py_(229) - 0.13, "노바링크": py_(224) + 0.13}
for nm, v, col, st in ends:
    text(s, px_(5) + 0.14, lab_y[nm] - 0.1, 1.5, 0.2, P([(nm + "  ", st), (str(v), S("mono", 9, col))]), wrap=False, check=False)
xa = (px_(3) + px_(4)) / 2
line(s, xa, Y0 + 0.05, xa, Y0 + H0, FNT, 0.5, dash="dash")
text(s, xa - 2.68, Y0 + 0.02, 2.6, 0.4, [P("2024  성장률 역전", S("semi", 8.5, INK), a="r"),
                                          P("노바링크 +11.5%  vs  시장 +18.3%", S("reg", 8, MUT), a="r")], check=False)
# 우측: CAGR 표
rx, rw = cx(8) + 0.25, CR - cx(8) - 0.25
text(s, rx, 1.82, rw, 0.18, P("연평균 성장률", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
tb = Table(s, rx, 2.12, [rw - 2.1, 1.05, 1.05], [0.36, 0.42, 0.42, 0.42])
tb.cell(0, 0, P("", T_SMALL))
tb.cell(0, 1, P("2020–23", S("mono", 8, MUT), a="r"))
tb.cell(0, 2, P("2023–25", S("mono", 8, MUT), a="r"))
for r, (nm, a, b) in enumerate([("노바링크", "23.9%", "8.6%"), ("시장", "18.6%", "17.2%"), ("A사", "23.4%", "24.4%")], 1):
    on = nm == "노바링크"
    tb.cell(r, 0, P(nm, S("semi", 10.5, INK) if on else S("reg", 10.5, INK)))
    tb.cell(r, 1, P(a, S("reg", 10.5, INK), a="r"))
    tb.cell(r, 2, P(b, S("semi", 10.5, ACC) if on else S("reg", 10.5, INK), a="r"))
    tb.hline(r, RUL, 0.5)
tb.hline(0, INK, 0.75, side="T")
tb.hline(0, INK, 0.75)
tb.finalize()
text(s, rx, 3.95, rw, 2.6, [
    P("2023–25년 노바링크의 성장률은 시장의 절반 수준으로 떨어졌다(8.6% vs 17.2%).", S("reg", 10.5, INK), ls=1.4, sa=8, bullet="–"),
    P("같은 기간 A사는 24.4%로 오히려 가속했다. 격차의 대부분은 WMS·통합 수요에서 생겼다(p.8).", S("reg", 10.5, INK), ls=1.4, sa=8, bullet="–"),
    P("2025년 노바링크 성장 지수 224는 시장(229)을 처음으로 밑돌았다.", S("reg", 10.5, INK), ls=1.4, bullet="–")])

# ════════════════════════════════════════════════════════════════════
# 08 마리메코 (도형)
# ════════════════════════════════════════════════════════════════════
s = body("노바링크 매출의 68%가 TMS 한 세그먼트에 몰려 있고, 가장 빠르게 크는 WMS에서는 점유율 11%로 3위에 그친다",
         src="주: 2025년 매출 기준. 반올림으로 합계가 100%가 아닐 수 있음. 기타 = 연 매출 300억 원 미만 사업자 합계\n출처: DART 공시, 사업자 인터뷰, 노바링크 시장 추정 모델",
         active=0,
         notes="[레이아웃 마리메코] 열 너비 = 세그먼트 시장 규모, 열 안 높이 = 점유율. 도형으로 그렸으므로 수치를 바꾸면 도형 크기를 함께 조정하세요(열 너비 합 = 차트 폭). 자사만 코발트, 경쟁사는 회색 단계.")
exhibit(s, ML, 1.82, span(8), 3, "세그먼트별 시장 규모와 점유율, 2025", "(억 원, %)")
segs = [("TMS", 5200, [("노바링크", 24), ("A사", 31), ("B사", 17), ("기타", 28)]),
        ("WMS", 4600, [("노바링크", 11), ("A사", 18), ("C사", 29), ("기타", 42)]),
        ("화물중개", 3400, [("노바링크", 0), ("A사", 14), ("B사", 38), ("기타", 48)]),
        ("라스트마일", 2600, [("노바링크", 3), ("A사", 9), ("D사", 35), ("기타", 53)])]
COL = {"노바링크": (ACC, WHT), "A사": (MUT, WHT), "B사": (NEU, INK), "C사": (NEU, INK), "D사": (NEU, INK), "기타": ("EEF0F2", MUT)}
mx, mtop, mwid, mhgt = 1.05, 2.82, 7.5, 3.3
tot = sum(sg[1] for sg in segs)
usable = mwid - 3 * 0.05
xx = mx
for name, size, shares in segs:
    w = usable * size / tot
    text(s, xx, 2.5, w, 0.3, P([(name + "  ", S("semi", 10, INK)), (f"{size:,}억 · {size/tot*100:.0f}%", S("reg", 8.5, MUT))]), wrap=False, check=False)
    yb = mtop + mhgt
    for pl_, sh in shares:
        if sh == 0:
            continue
        h = mhgt * sh / 100
        fill, tc = COL[pl_]
        box(s, xx, yb - h, w, h, fill=fill, line=WHT, lw=1.0)
        if h >= 0.3:
            text(s, xx + 0.08, yb - h + 0.06, w - 0.12, 0.4,
                 [P(pl_, S("med", 8.5, tc), ls=1.1), P(f"{sh}%", S("semi", 10, tc), ls=1.1)], check=False)
        elif pl_ == "노바링크":
            line(s, xx + w, yb - h / 2, xx + w + 0.18, yb - h / 2, ACC, 0.75)
            text(s, xx + w + 0.22, yb - h / 2 - 0.17, 0.9, 0.36, [P("노바링크", S("med", 8, ACC)), P(f"{sh}%", S("semi", 9, ACC))], check=False)
        yb -= h
    xx += w + 0.05
line(s, mx, mtop + mhgt, mx + mwid, mtop + mhgt, INK, 0.75)
for k, lab in enumerate(["0", "25", "50", "75", "100%"]):
    text(s, mx + mwid * k / 4 - 0.3, mtop + mhgt + 0.06, 0.6, 0.18, P(lab, S("mono", 7.5, FNT), a="c"), wrap=False, check=False)
text(s, mx, mtop + mhgt + 0.24, mwid, 0.18, P("시장 규모 비중 — 2025년 1조 5,800억 원 = 100%", S("reg", 8, MUT), a="c"), wrap=False, check=False)
for k, lab in enumerate(["100%", "50", "0"]):
    text(s, mx - 0.5, mtop + mhgt * k / 2 - 0.09, 0.42, 0.18, P(lab, S("mono", 7.5, FNT), a="r"), wrap=False, check=False)
sowhat(s, cx(8) + 0.75, 1.82, CR - cx(8) - 0.75, [
    ("TMS 의존도 68%", "TMS 매출 1,248억 원(점유율 24%, 2위). 1위 A사(31%)와의 격차는 2023년 이후 4%p 벌어졌다."),
    ("WMS는 3위지만 가장 큰 기회", "4,600억 원 시장에서 11%. 1위 C사(29%)는 WMS 단일 제품, A사(18%)는 TMS 결합 판매로 컸다."),
    ("화물중개는 들어가지 않은 시장", "B사가 38%를 쥔 가격 경쟁 시장으로, 직접 진입 매력은 낮다(p.12).")], head_size=11, body_size=9.5)

# ════════════════════════════════════════════════════════════════════
# 09 워터폴 (네이티브 누적 차트 + 커넥터)
# ════════════════════════════════════════════════════════════════════
s = body("가격 인상과 신규 고객이 영업이익을 116억 원 늘리지만, 이탈과 비용 증가가 그중 81%를 상쇄해 2026년 개선 폭은 22억 원에 그친다",
         src="주: 2026E는 1–10월 실적과 11–12월 전망 합산. 기타 = 환율·감가상각 변동\n출처: 노바링크 관리회계",
         active=0,
         notes="[레이아웃 워터폴] 네이티브 누적 막대(투명 기준 계열 + 합계·증가·감소 계열). 데이터 편집에서 '기준' 열이 누적값입니다. 값 라벨·점선 커넥터·브래킷은 도형이므로 값을 바꾸면 함께 맞추세요.")
exhibit(s, ML, 1.82, span(8), 4, "영업이익 변동 요인, 2025 → 2026E", "(억 원)")
wcats = ["2025\n영업이익", "가격 인상", "신규 고객", "기타", "고객 이탈", "인건비", "클라우드\n비용", "2026E\n영업이익"]
base_ = [0, 184, 246, 294, 265, 224, 206, 0]
tot_ = [184, 0, 0, 0, 0, 0, 0, 206]
up_ = [0, 62, 48, 6, 0, 0, 0, 0]
dn_ = [0, 0, 0, 0, 35, 41, 18, 0]
cd = CategoryChartData()
cd.categories = wcats
for nm, v in (("기준", base_), ("합계", tot_), ("증가", up_), ("감소", dn_)):
    cd.add_series(nm, v)
CX, CY, CWd, CH = ML, 2.5, span(8) + 0.2, 3.95
PL = (0.0, 0.1, 1.0, 0.74)
WMAX = 330
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 9, line=INK, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 45, 100
sb, st_, su, sd = pl.series
fill_of(sb.format, None)
fill_of(st_.format, INK)
fill_of(su.format, NEU)
fill_of(sd.format, WHT, line=MUT, lw=0.75)
fill_of(sd.points[4].format, ACC)
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 8, 45, WMAX)
tops = [184, 246, 294, 300, 265, 224, 206, 206]
for i in range(7):
    lvl = tops[i]
    line(s, cc(i) + bw_ / 2, vy(lvl), cc(i + 1) - bw_ / 2, vy(lvl), FNT, 0.5, dash="dash")
labels = [("184", INK, True, 184), ("+62", INK, False, 246), ("+48", INK, False, 294), ("+6", INK, False, 300),
          ("−35", ACC, False, 300), ("−41", INK, False, 265), ("−18", INK, False, 224), ("206", INK, True, 206)]
for i, (lab, col, bold, top) in enumerate(labels):
    st = S("semi", 10, col) if (bold or col == ACC) else S("reg", 9.5, col)
    text(s, cc(i) - 0.5, vy(top) - 0.26, 1.0, 0.2, P(lab, st, a="c"), wrap=False, check=False)
yb = vy(300) - 0.62
bracket(s, cc(1) - bw_ / 2, cc(3) + bw_ / 2, yb, "증가 요인 +116", st=S("semi", 9, INK))
bracket(s, cc(4) - bw_ / 2, cc(6) + bw_ / 2, yb, "감소 요인 −94", st=S("semi", 9, INK))
rx, rw = cx(8) + 0.45, CR - cx(8) - 0.45
text(s, rx, 1.82, rw, 0.18, P("SO WHAT", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
line(s, rx, 2.09, rx + rw, 2.09, INK, 0.75)
text(s, rx, 2.2, rw, 0.75, P("81%", S("light", 44, ACC, spc=-1.0)), check=False)
text(s, rx, 2.98, rw, 0.4, P("증가분 116억 원 중 이탈·비용 증가로 상쇄된 비율", S("reg", 9.5, MUT), ls=1.35))
line(s, rx, 3.5, rx + rw, 3.5, RUL, 0.5)
text(s, rx, 3.62, rw, 2.9, [
    P("이탈 −35억 원이 단일 최대 감소 요인이다.", S("semi", 10.5, INK), ls=1.35, sa=2),
    P("연 이탈률 8.1%는 업계 평균(5.2%)의 1.6배다.", S("reg", 10, MUT), ls=1.4, sa=10),
    P("인건비 증가 −41억 원은 투자 성격이다.", S("semi", 10.5, INK), ls=1.35, sa=2),
    P("WMS 개발 인력 충원분으로, 2027년 이후 매출로 회수된다.", S("reg", 10, MUT), ls=1.4)])

# ════════════════════════════════════════════════════════════════════
# 10 경쟁사 벤치마크 — 표 + 하비볼
# ════════════════════════════════════════════════════════════════════
s = body("노바링크는 대기업 고객 기반이 가장 두텁지만, 고객이 가장 중시하는 API 통합과 AI 기능에서는 5개사 중 최하위권이다",
         src="주: 역량은 고객 설문(n=214)과 전문가 패널(6인) 평가 평균을 5단계로 환산. 성장률은 2024→2025 매출 기준. 고객 중요도 순위는 p.11\n출처: DART 공시, 고객 설문(2026.09), 전문가 패널 인터뷰",
         active=1,
         notes="[레이아웃 벤치마크 표] 네이티브 표 + 하비볼(원+파이 도형, 0~4단계). 고객이 중시하는 열은 연한 코발트로 음영, 자사 행은 회색 음영. 하비볼 단계를 바꾸려면 파이 도형의 노란 조절점을 끌거나 복사해 쓰세요.")
cols = [2.0, 1.25, 1.05] + [1.08] * 6 + [1.35]
rows_h = [0.3, 0.56] + [0.66] * 5
tbx, tby = ML, 1.92
tb = Table(s, tbx, tby, cols, rows_h)
crit = ["제품 폭", "API 통합", "가격 경쟁력", "대기업 고객", "고객 지원", "AI 기능"]
hot = {4: "#1", 8: "#2"}
for c in range(len(cols)):
    tb.cell(0, c, P("", T_SMALL))
tb.cell(0, 3, P("역량 평가", S("mono", 7.5, MUT, spc=0.5)), anchor="b")
for c in range(3, 9):
    tb.border(0, c, "B", RUL, 0.5)
heads = [("회사", "l"), ("매출\n2025, 억 원", "r"), ("성장률\nYoY", "r")] + [(cname, "c") for cname in crit] + [("종합\n24점 만점", "r")]
for c, (h, al) in enumerate(heads):
    hs = S("semi", 9, ACC if c in hot else MUT)
    tb.cell(1, c, P(h, hs, a=al, ls=1.15), anchor="b", mb=0.06)
comp = [("A사", 3150, "+23%", [4, 4, 2, 3, 2, 3]), ("노바링크", 1840, "+6%", [3, 2, 3, 4, 3, 1]),
        ("B사", 2180, "+31%", [2, 3, 4, 1, 2, 2]), ("C사", 1330, "+9%", [2, 2, 3, 2, 4, 1]),
        ("D사", 910, "+44%", [1, 3, 3, 1, 2, 4])]
for r, (nm, rev, g, sc_) in enumerate(comp, 2):
    me = nm == "노바링크"
    tb.cell(r, 0, P(nm, S("semi", 11, INK) if me else S("reg", 11, INK)), ml=0.16 if me else 0.06)
    tb.cell(r, 1, P(N(rev), S("reg", 10.5, INK), a="r"))
    tb.cell(r, 2, P(g, S("reg", 10.5, INK), a="r"))
    for c in range(3, 10):
        tb.cell(r, c, P("", T_SMALL))
    tb.cell(r, 9, P(str(sum(sc_)), S("semi", 11, ACC if me else INK), a="r"))
    tb.hline(r, RUL, 0.5)
    for c in range(len(cols)):
        f = None
        if c in hot:
            f = "E3EBFF" if me else TINT
        elif me:
            f = SUR
        if f:
            tb.fill(r, c, f)
for c in hot:
    tb.fill(1, c, TINT)
tb.hline(1, INK, 0.75)
tb.finalize()
for r, (nm, rev, g, sc_) in enumerate(comp, 2):
    for k, lv in enumerate(sc_):
        x, y, w, h = tb.cell_xy(r, 3 + k)
        harvey(s, x + w / 2, y + h / 2, 0.22, lv, INK)
    x, y, w, h = tb.cell_xy(r, 9)
    box(s, x + 0.12, y + h / 2 - 0.04, 0.75 * sum(sc_) / 24, 0.08, fill=ACC if nm == "노바링크" else NEU)
    if nm == "노바링크":
        x, y, w, h = tb.cell_xy(r, 0)
        box(s, x + 0.06, y + h / 2 - 0.04, 0.08, 0.08, fill=ACC)
for c, lab in hot.items():
    x, y, w, h = tb.cell_xy(1, c)
    text(s, x, y + 0.03, w, 0.16, P("고객 중요도 " + lab, S("mono", 6.5, ACC), a="c"), wrap=False, check=False)
ly = tby + sum(rows_h) + 0.22
text(s, ML, ly, 1.0, 0.2, P("평가 기준", T_LBL), wrap=False, check=False)
lx = ML + 1.0
for lv, lab in enumerate(["없음", "기초", "보통", "우수", "최고"]):
    harvey(s, lx + 0.09, ly + 0.09, 0.17, lv, INK)
    text(s, lx + 0.25, ly, 0.6, 0.2, P(lab, S("reg", 8.5, MUT)), wrap=False, check=False)
    lx += 0.82

# ════════════════════════════════════════════════════════════════════
# 11 고객 설문 — 가로 막대 + 인용
# ════════════════════════════════════════════════════════════════════
s = body("고객이 공급사를 바꾸는 1·2위 이유는 API 통합(58%)과 AI 자동화(51%) — 노바링크가 가장 약한 두 영역과 정확히 겹친다",
         src="주: 최근 12개월 안에 공급사 교체를 검토했거나 실행한 응답자 기준(n=214), 복수 응답\n출처: 노바링크 고객·비고객 설문(2026.09.02–09.20, 온라인), 심층 인터뷰 24건",
         active=1,
         notes="[레이아웃 설문 막대 + 고객의 목소리] 가로 막대는 네이티브 차트(값 내림차순, 위가 1위). 자사 약점과 겹치는 항목만 코발트. 인용은 실제 인터뷰 원문을 짧게 — 직함·사용 이력을 출처로 붙입니다.")
exhibit(s, ML, 1.82, span(7), 5, "물류 SaaS 공급사 교체를 고려한 이유", "(복수 응답, %)")
box(s, cx(6) + 0.3, 1.84, 0.62, 0.22, line=INK, lw=0.75, paras=P("n=214", S("mono", 7.5, INK), a="c"), inset=0.02, inset_tb=0)
reasons = [("API·ERP 통합 부족", 58), ("AI·자동화 기능 부족", 51), ("총소유비용(TCO) 부담", 44), ("장애 대응 속도", 31),
           ("보안·규정 대응", 22), ("사용성(UI)", 19), ("기타", 7)]
cd = CategoryChartData()
cd.categories = [r[0] for r in reasons]
cd.add_series("응답 비율", [r[1] for r in reasons])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(ML), E(2.45), E(span(7) + 0.3), E(3.95), cd)
ch = gf.chart
chart_base(ch, 9.5, INK, plot_layout=(0.31, 0.01, 0.6, 0.98))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 70, 0
axis_style(ch.category_axis, INK, 10, line=INK, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 55
ser = pl.series[0]
fill_of(ser.format, NEU)
for i in (0, 1):
    fill_of(ser.points[i].format, ACC)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0"%"', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(9.5), rgb(INK)
for i in (0, 1):
    d1 = ser.points[i].data_label
    d1.font.size, d1.font.bold, d1.font.color.rgb = Pt(10), True, rgb(ACC)
    d1.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
qx, qw = cx(8) + 0.1, CR - cx(8) - 0.1
text(s, qx, 1.82, qw, 0.18, P("VOICE OF CUSTOMER  —  인터뷰 24건 중", S("mono", 7.5, ACC, spc=0.6)), wrap=False, check=False)
line(s, qx, 2.09, qx + qw, 2.09, INK, 0.75)
quotes = [("ERP와 연동하는 데만 넉 달이 걸렸습니다. 다음 입찰에서는 연동 기간을 가장 먼저 봅니다.", "중견 유통사 물류팀장 · TMS 사용 6년"),
          ("기능은 충분합니다. 문제는 배차를 아직도 사람이 엑셀로 한다는 거죠.", "3PL 운영본부장 · WMS·TMS 병행")]
yq = 2.25
for qt, who in quotes:
    text(s, qx - 0.02, yq - 0.08, 0.5, 0.6, P("“", S("light", 40, ACC)), wrap=False, check=False)
    text(s, qx + 0.42, yq + 0.04, qw - 0.42, 1.15, P(qt, S("med", 13, INK, spc=-0.1), ls=1.42))
    text(s, qx + 0.42, yq + 1.26, qw - 0.42, 0.2, P("— " + who, S("reg", 8.5, MUT)), check=False)
    yq += 1.82
    line(s, qx, yq - 0.2, qx + qw, yq - 0.2, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 12 2×2 성장 영역 매트릭스 (버블)
# ════════════════════════════════════════════════════════════════════
s = body("여섯 개 성장 영역 가운데 WMS 확장이 시장 매력도와 노바링크의 우위가 함께 높은 유일한 영역이다",
         src="주: 버블 크기 = 2029E 시장 규모. 시장 매력도 = 규모 50%·성장률 30%·수익성 20% 가중 점수, 상대적 우위 = 역량 평가(p.10) 기반\n출처: 노바링크 시장 추정 모델, 전문가 패널",
         active=2, stick="PRELIMINARY",
         notes="[레이아웃 2×2 버블 매트릭스] 버블 면적 = 규모(지름 ∝ √값). 우상단 사분면만 옅은 회색, 핵심 영역 1개만 코발트. 축 이름은 판단 기준이 드러나게 쓰고 가중치는 각주로 밝힙니다.")
gx, gy, gw, gh = 1.25, 2.05, 7.1, 4.2
box(s, gx + gw / 2, gy, gw / 2, gh / 2, fill=SUR)
line(s, gx + gw / 2, gy, gx + gw / 2, gy + gh, RUL, 0.75, dash="dash")
line(s, gx, gy + gh / 2, gx + gw, gy + gh / 2, RUL, 0.75, dash="dash")
line(s, gx, gy, gx, gy + gh, INK, 0.75)
line(s, gx, gy + gh, gx + gw, gy + gh, INK, 0.75, tail="triangle")
line(s, gx, gy + gh, gx, gy - 0.05, INK, 0.75, tail="triangle")
for (qx_, qy_, lab, col, al) in ((gx + 0.1, gy + 0.08, "선택적 투자", FNT, "l"), (gx + gw - 2.1, gy + 0.08, "우선 투자", ACC, "r"),
                                 (gx + 0.1, gy + gh - 0.28, "관망", FNT, "l"), (gx + gw - 2.1, gy + gh - 0.28, "수익 관리", FNT, "r")):
    text(s, qx_, qy_, 2.0, 0.2, P(lab, S("mono", 8, col, spc=0.4), a=al), wrap=False, check=False)
text(s, gx, gy + gh + 0.1, gw, 0.2, P("노바링크의 상대적 우위  →", S("semi", 9, INK), a="r"), wrap=False, check=False)
text(s, gx, gy + gh + 0.1, 1.5, 0.2, P("낮음", S("reg", 8, FNT)), wrap=False, check=False)
yl = text(s, gx - 0.42 - gh / 2 + 0.11, gy + gh / 2 - 0.11, gh, 0.22, P("시장 매력도  →", S("semi", 9, INK), a="r"), wrap=False, check=False, rot=270)
bub = [("TMS 고도화", 0.80, 0.40, 0.96, False), ("WMS 확장", 0.68, 0.80, 0.98, True), ("화물중개 진입", 0.20, 0.66, 0.62, False),
       ("라스트마일 진입", 0.28, 0.28, 0.32, False), ("동남아 TMS", 0.44, 0.62, 0.40, False), ("탄소관리 모듈", 0.58, 0.16, 0.12, False)]
for nm, bx, by, sz, key in bub:
    d = 1.0 * (sz / 0.98) ** 0.5
    cxp, cyp = gx + bx * gw, gy + (1 - by) * gh
    box(s, cxp - d / 2, cyp - d / 2, d, d, fill=ACC if key else NEU, line=WHT, lw=1.0, shape="oval")
    text(s, cxp + d / 2 + 0.08, cyp - 0.19, 1.9, 0.4,
         [P(nm, S("semi", 9.5, ACC if key else INK), ls=1.1), P(f"{sz:.2f}조 원", S("mono", 8, MUT), ls=1.1)], check=False)
rx, rw = cx(8) + 0.75, CR - cx(8) - 0.75
yy = sowhat(s, rx, 1.82, rw, [
    ("WMS 확장 — 우선 투자", "2029년 0.98조 원 시장. TMS 고객 1,040개사가 바로 교차판매 대상이다."),
    ("TMS 고도화 — 수익 관리", "이탈 방어와 가격 체계 개편으로 현금 창출력을 지킨다."),
    ("동남아 TMS — 선택적 투자", "베트남 1개국 파일럿으로 옵션 가치만 확보한다."),
    ("화물중개·라스트마일 — 관망", "B사·D사가 선점했고 노바링크의 우위 근거가 부족하다.")], gap=0.1, head_size=10.5, body_size=9)
text(s, rx, 5.95, 1.2, 0.18, P("버블 크기", T_LBL), wrap=False, check=False)
for k, (v, lab) in enumerate(((0.98, "1.0조"), (0.30, "0.3조"))):
    d = (v / 0.98) ** 0.5 * 0.55
    bxp = rx + 1.15 + k * 0.95
    box(s, bxp, 6.38 - d, d, d, fill=WHT, line=FNT, lw=0.75, shape="oval")
    text(s, bxp + d + 0.05, 6.2, 0.6, 0.18, P(lab, S("mono", 7.5, MUT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 13 전략 옵션 비교 — 표
# ════════════════════════════════════════════════════════════════════
s = body("세 가지 옵션 중 ‘인접 확장(TMS+WMS 통합)’이 투자 대비 가치가 가장 높다 — NPV 1,180억 원, 실행 리스크 중간",
         src="주: NPV는 2027–2036년 현금흐름, 할인율 10%, 영구성장률 2% 기준. 투자는 개발비 자본화분 포함. 실행 난이도는 경영진 워크숍 평가(5점)\n출처: 노바링크 전략기획실 재무 모델 v4.2",
         active=2,
         notes="[레이아웃 옵션 비교] 권고 옵션 열만 상단 코발트 3pt 룰 + 옅은 음영 + ‘권고’ 태그. 행 라벨은 회색, 핵심 수치는 13pt SemiBold. 옵션이 2개면 열 너비를 4.9in로, 4개면 2.45in로 조정하세요.")
cols = [2.3, 3.2, 3.4, 3.233]
rows_h = [1.0, 0.62, 0.46, 0.46, 0.46, 0.46, 0.46, 0.62]
tb = Table(s, ML, 1.92, cols, rows_h)
opts = [("A", "수성", "TMS 집중 — 이탈 방어와 가격 체계 개편"),
        ("B", "인접 확장", "TMS–WMS 통합 플랫폼, WMS 사업부 신설"),
        ("C", "다각화", "통합 플랫폼 + 화물중개·동남아 동시 진입")]
tb.cell(0, 0, P("평가 기준", T_LBL), anchor="b", mb=0.1)
for k, (l, nm, d) in enumerate(opts, 1):
    rec = l == "B"
    tb.cell(0, k, [P("OPTION " + l, S("mono", 7.5, ACC if rec else MUT, spc=0.6), sa=3),
                   P(nm, S("semi", 15, INK, spc=-0.3), sa=3), P(d, S("reg", 9.5, MUT), ls=1.3)], anchor="b", ml=0.14, mb=0.1)
data = [("핵심 내용", ["기존 고객 유지에 자원 집중, 신규 개발 최소화", "공통 데이터 모델 기반 통합 패키지, TMS 고객 교차판매", "B안 + 화물중개 플랫폼 인수, 베트남·태국 법인 설립"], "txt"),
        ("2029년 매출", ["2,900억 원", "4,050억 원", "4,600억 원"], "num"),
        ("누적 투자 2027–29", ["120억 원", "380억 원", "900억 원"], "num"),
        ("2029년 영업이익률", ["12%", "14%", "7%"], "num"),
        ("NPV", ["610억 원", "1,180억 원", "740억 원"], "num"),
        ("실행 난이도", ["■■□□□", "■■■□□", "■■■■■"], "sq"),
        ("핵심 리스크", ["시장 성장 대비 점유율 지속 하락(2029년 10%)", "통합 패키지 출시 지연 시 WMS 목표 미달", "인수 통합 실패, 해외 손실 3년 지속"], "txt")]
for r, (lab, vals, kind) in enumerate(data, 1):
    tb.cell(r, 0, P(lab, S("semi", 9.5, MUT)))
    for k, v in enumerate(vals, 1):
        rec = k == 2
        if kind == "txt":
            st = S("reg", 9.5, INK)
        elif kind == "sq":
            st = S("reg", 11, INK, spc=1.0)
        else:
            st = S("semi", 13, ACC if (rec and lab in ("NPV",)) else INK)
        tb.cell(r, k, P(v, st, ls=1.3), ml=0.14)
    tb.hline(r, RUL, 0.5)
for r in range(len(rows_h)):
    tb.fill(r, 2, "F5F8FF")
tb.hline(0, INK, 0.75)
tb.border(0, 2, "T", ACC, 3.0)
tb.finalize()
x, y, w, h = tb.cell_xy(0, 2)
tag(s, x + w - 0.72, y + 0.12, 0.6, "권고", "solid", h=0.24)

# ════════════════════════════════════════════════════════════════════
# 14 매출 드라이버 트리
# ════════════════════════════════════════════════════════════════════
s = body("옵션 B의 2029년 매출 4,050억 원에서 가장 큰 증가분은 WMS 고객 수 확대(460→1,100개사)에서 나온다",
         src="주: ARPA = 고객사당 연 매출(억 원). 2025년 실적 → 2029년 옵션 B 기본 시나리오. 증분은 고객 수 효과(2025 ARPA 기준)와 ARPA 효과(2029 고객 수 기준)로 분해\n출처: 노바링크 전략기획실 재무 모델 v4.2",
         active=2,
         notes="[레이아웃 드라이버 트리] 결과 지표 → 사업 → 드라이버(고객 수 × ARPA) → 레버와 증분 기여. 증분 합계가 결과 증가분(2,210억 원)과 일치해야 합니다. 가장 큰 레버 하나만 코발트 테두리.")
for xx, lab in ((ML, "매출"), (3.25, "사업별 매출"), (6.0, "드라이버"), (8.75, "레버와 증분 기여 (2025→2029)")):
    text(s, xx, 1.8, 3.5, 0.18, P(lab, T_LBL), wrap=False, check=False)
line(s, ML, 2.0, CR, 2.0, RUL, 0.5)


def dnode(s, x, y, w, h, lab, a, b, delta, key=False):
    box(s, x, y, w, h, fill=WHT, line=ACC if key else INK, lw=1.5 if key else 0.75, anchor="m", inset=0.12, paras=[
        P(lab, S("mono", 7.5, ACC if key else MUT, spc=0.3), sa=2),
        P([(a + "  →  ", S("reg", 10, MUT)), (b, S("semi", 14, ACC if key else INK, spc=-0.2))]),
        P(delta, S("mono", 7.5, MUT), sb=1)], check=False)


L2 = [(2.12, "TMS 고객 수", "1,040", "1,350", "+30%", False), (3.12, "TMS ARPA", "1.20", "1.60", "+33%", False),
      (4.32, "WMS 고객 수", "460", "1,100", "×2.4", True), (5.32, "WMS ARPA", "1.10", "1.50", "+36%", False)]
NH = 0.78
for y, lab, a, b, dlt, key in L2:
    dnode(s, 6.0, y, 2.3, NH, lab, a, b, dlt, key)
for y1, y2 in ((2.12, 3.12), (4.32, 5.32)):
    text(s, 6.0, y1 + NH, 2.3, y2 - y1 - NH, P("×", S("reg", 11, MUT), a="c"), anchor="m", wrap=False, check=False)
tms_c, wms_c = (2.12 + 3.12 + NH) / 2, (4.32 + 5.32 + NH) / 2
etc_y, etc_h = 6.18, 0.5
dnode(s, 3.25, tms_c - 0.45, 2.3, 0.9, "TMS 매출", "1,248", "2,160", "CAGR 14.7%")
dnode(s, 3.25, wms_c - 0.45, 2.3, 0.9, "WMS 매출", "506", "1,650", "CAGR 34.4%")
box(s, 3.25, etc_y, 2.3, etc_h, fill=WHT, line=INK, lw=0.75, anchor="m", inset=0.12,
    paras=P([("기타   ", S("mono", 7.5, MUT)), ("86  →  ", S("reg", 10, MUT)), ("240", S("semi", 12, INK))]), check=False)
root_y = (tms_c + etc_y + etc_h / 2) / 2
dnode(s, ML, root_y - 0.6, 2.25, 1.2, "매출 (억 원)", "1,840", "4,050", "CAGR 21.8%")
line(s, ML + 2.25, root_y, 3.03, root_y, MUT, 0.75)
line(s, 3.03, tms_c, 3.03, etc_y + etc_h / 2, MUT, 0.75)
for c in (tms_c, wms_c, etc_y + etc_h / 2):
    line(s, 3.03, c, 3.25, c, MUT, 0.75)
for c in ((tms_c + wms_c) / 2, (wms_c + etc_y + etc_h / 2) / 2):
    text(s, 2.84, c - 0.1, 0.18, 0.2, P("+", S("reg", 10, MUT), a="c"), wrap=False, check=False)
for (c, ya, yb_) in ((tms_c, 2.12, 3.12), (wms_c, 4.32, 5.32)):
    line(s, 5.55, c, 5.78, c, MUT, 0.75)
    line(s, 5.78, ya + NH / 2, 5.78, yb_ + NH / 2, MUT, 0.75)
    for yy_ in (ya, yb_):
        line(s, 5.78, yy_ + NH / 2, 6.0, yy_ + NH / 2, MUT, 0.75)
levers = [("+372억", "이탈률 8.1% → 4.0%, 순신규 연 80개사", False),
          ("+540억", "가격 체계 개편(연 +4%), 분석 모듈 업셀", False),
          ("+704억", "TMS 고객 교차판매 전환율 35%(약 360개사) + 신규 280개사", True),
          ("+440억", "통합 패키지 프리미엄 +20%, 로봇 연동 옵션", False)]
for (y, *_), (amt, desc, key) in zip(L2, levers):
    line(s, 8.3, y + NH / 2, 8.6, y + NH / 2, FNT, 0.5, dash="dot")
    text(s, 8.75, y + 0.08, 1.1, 0.3, P(amt, S("semi", 13, ACC if key else INK, spc=-0.2)), wrap=False, check=False)
    text(s, 9.9, y + 0.1, CR - 9.9, 0.6, P(desc, S("reg", 9.5, INK if key else MUT), ls=1.35))
line(s, 5.55, etc_y + etc_h / 2, 8.6, etc_y + etc_h / 2, FNT, 0.5, dash="dot")
text(s, 8.75, etc_y + 0.1, 1.1, 0.3, P("+154억", S("semi", 13, INK, spc=-0.2)), wrap=False, check=False)
text(s, 9.9, etc_y + 0.12, CR - 9.9, 0.4, P("탄소관리 모듈, 데이터 API 과금", S("reg", 9.5, MUT), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 15 실행 로드맵 — 간트
# ════════════════════════════════════════════════════════════════════
s = body("24개월 실행 로드맵 — 통합 패키지 정식 출시(2028년 1분기)가 전체 일정의 임계 경로다",
         src="주: 임계 경로 = 공통 데이터 모델 → 통합 베타 → 정식 출시. 게이트마다 투자 집행 여부를 이사회에 보고\n출처: 노바링크 PMO 실행 계획 v1.3",
         active=3,
         notes="[레이아웃 간트] 분기 그리드 도형. 막대 x = 시작 분기, 너비 = 기간 × 분기 폭(1.098in). 임계 경로 워크스트림만 코발트, 마일스톤은 마름모, 게이트는 세로 점선 + 하단 태그.")
GX0, GX1 = 3.95, CR
QW = (GX1 - GX0) / 8
text(s, ML, 1.86, 1.4, 0.18, P("워크스트림", T_LBL), wrap=False, check=False)
text(s, 2.1, 1.86, 1.8, 0.18, P("주요 활동", T_LBL), wrap=False, check=False)
for yi, yr in enumerate(("2027", "2028")):
    text(s, GX0 + yi * 4 * QW + 0.06, 1.82, 1, 0.2, P(yr, S("monob", 9, INK)), wrap=False, check=False)
    for q in range(4):
        text(s, GX0 + (yi * 4 + q) * QW, 2.1, QW, 0.18, P(f"{q+1}Q", S("mono", 7.5, MUT), a="c"), wrap=False, check=False)
line(s, GX0, 2.06, GX1, 2.06, RUL, 0.5)
line(s, ML, 2.34, CR, 2.34, INK, 0.75)
ws = [("이탈 방어", "CS본부", False, [("고객 건강도 모델 구축", 0, 2), ("상위 200개사 전담 CSM", 1, 4), ("갱신 가격 체계 개편", 2, 4)]),
      ("TMS–WMS 통합", "CPO · 임계 경로", True, [("공통 데이터 모델", 0, 3), ("통합 패키지 베타(20개사)", 2.5, 4), ("정식 출시·전환 영업", 4, 8)]),
      ("WMS 고도화", "WMS사업부", False, [("자동 슬로팅", 0, 3), ("로봇 연동 API", 3, 6)]),
      ("AI 배차", "CTO", False, [("PoC (3PL 3개사)", 1, 3), ("상용화", 3, 6)]),
      ("조직·역량", "CHRO", False, [("WMS 사업부 신설", None, 0.1), ("엔지니어 60명 채용", 0, 8)])]
RH = 0.322
y = 2.38
for k in range(9):
    xg = GX0 + k * QW
    line(s, xg, 2.34, xg, 2.38 + RH * 12 + 0.04, RUL if k in (0, 4, 8) else LGT, 0.75 if k == 4 else 0.5)
for wi, (wn, owner, crit, acts) in enumerate(ws):
    y_top = y
    text(s, ML, y + 0.05, 1.45, 0.42, [P(wn, S("semi", 10, ACC if crit else INK)), P(owner, S("mono", 7, MUT), sb=1)], check=False)
    for an, a0, a1 in acts:
        text(s, 2.1, y + 0.07, 1.82, 0.2, P(an, S("reg", 9, INK)), wrap=False, check=False)
        if a0 is None:
            dm = 0.16
            xm = GX0 + a1 * QW
            box(s, xm - dm / 2, y + RH / 2 - dm / 2, dm, dm, fill=INK, shape="diamond")
            text(s, xm + 0.12, y + 0.06, 1.6, 0.2, P("2027.01", S("mono", 7.5, MUT)), wrap=False, check=False)
        else:
            box(s, GX0 + a0 * QW + 0.03, y + RH / 2 - 0.065, (a1 - a0) * QW - 0.06, 0.13, fill=ACC if crit else "9CA3AF")
        y += RH
    if crit:
        dm = 0.2
        xm = GX0 + 4 * QW
        box(s, xm - dm / 2, y - RH / 2 - dm / 2 - RH * 0, dm, dm, fill=INK, line=WHT, lw=1.0, shape="diamond")
        text(s, xm - 1.75, y - RH + 0.05, 1.62, 0.2, P("정식 출시  2028.01", S("semi", 8, INK), a="r"), wrap=False, check=False)
    if wi < len(ws) - 1:
        line(s, ML, y + 0.02, CR, y + 0.02, RUL, 0.5)
    y += 0.04
gates = [(2, "G1", "중간 점검"), (4, "G2", "베타 평가 · 2차 투자 결정"), (6, "G3", "손익 점검")]
for q, g, lab in gates:
    xg = GX0 + q * QW
    line(s, xg, 2.34, xg, y + 0.04, INK, 0.75, dash="dash")
    box(s, xg - 0.17, y + 0.1, 0.34, 0.22, fill=INK, paras=P(g, S("monob", 7.5, WHT), a="c"), inset=0, inset_tb=0, check=False)
    text(s, xg + 0.22, y + 0.12, 2.2, 0.2, P(lab, S("reg", 8.5, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 재무 전망 — 표
# ════════════════════════════════════════════════════════════════════
s = body("옵션 B를 실행하면 매출은 연 22% 늘어 2029년 4,050억 원에 이르고, 영업이익률은 2027년 투자기에 9%로 낮아졌다가 14%로 회복한다",
         src="주: 2026E는 10월까지 실적 + 11–12월 전망. K-IFRS 연결 기준, CAPEX는 개발비 자본화 포함. 반올림 차이 있음\n출처: 노바링크 재무제표, 전략기획실 재무 모델 v4.2",
         active=3,
         notes="[레이아웃 재무 표 + 핵심 가정] 실적 열은 흰 바탕, 전망 열은 회색 음영. 소계는 SemiBold, 구성 항목은 들여쓰기 + 회색. 비율 행의 CAGR 칸은 %p 변화로 표기합니다.")
yrs = ["2024", "2025", "2026E", "2027E", "2028E", "2029E"]
fin = [("매출", [1740, 1840, 2120, 2610, 3270, 4050], "21.8%", "total"),
       ("TMS", [1190, 1248, 1420, 1640, 1890, 2160], "14.7%", "sub"),
       ("WMS", [480, 506, 600, 830, 1180, 1650], "34.4%", "sub"),
       ("기타", [70, 86, 100, 140, 200, 240], "29.2%", "sub"),
       ("매출총이익", [1079, 1132, 1314, 1631, 2076, 2592], "23.0%", "line"),
       ("매출총이익률", ["62.0%", "61.5%", "62.0%", "62.5%", "63.5%", "64.0%"], "+2.5%p", "ratio"),
       ("판매관리비", [888, 948, 1108, 1396, 1684, 2025], "20.9%", "line"),
       ("영업이익", [191, 184, 206, 235, 392, 567], "32.5%", "total"),
       ("영업이익률", ["11.0%", "10.0%", "9.7%", "9.0%", "12.0%", "14.0%"], "+4.0%p", "ratio"),
       ("CAPEX", [64, 71, 88, 142, 131, 107], "—", "line")]
cols = [2.1] + [0.92] * 6 + [1.0]
rows_h = [0.5] + [0.37] * len(fin)
tb = Table(s, ML, 1.92, cols, rows_h)
tb.cell(0, 0, P("억 원", S("mono", 7.5, MUT)), anchor="b", mb=0.07)
for k, yv in enumerate(yrs, 1):
    act = "E" not in yv
    tb.cell(0, k, [P("실적" if act else "전망", S("reg", 7.5, FNT), a="r"), P(yv, S("semi", 9.5, INK), a="r")], anchor="b", mb=0.07)
tb.cell(0, 7, [P("2025–29", S("reg", 7.5, FNT), a="r"), P("CAGR", S("semi", 9.5, INK), a="r")], anchor="b", mb=0.07)
for r, (lab, vals, cg, kind) in enumerate(fin, 1):
    if kind == "total":
        ls_, vs_ = S("semi", 10.5, INK), S("semi", 10.5, INK)
    elif kind == "sub":
        ls_, vs_ = S("reg", 9.5, MUT), S("reg", 9.5, MUT)
    elif kind == "ratio":
        ls_, vs_ = S("reg", 9.5, MUT), S("reg", 9.5, MUT)
    else:
        ls_, vs_ = S("reg", 10.5, INK), S("reg", 10.5, INK)
    tb.cell(r, 0, P(lab, ls_), ml=0.26 if kind in ("sub", "ratio") else 0.06)
    for k, v in enumerate(vals, 1):
        st = vs_
        if lab == "영업이익률" and yrs[k - 1] in ("2027E", "2029E"):
            st = S("semi", 9.5, ACC)
        tb.cell(r, k, P(N(v) if isinstance(v, int) else v, st, a="r"))
    tb.cell(r, 7, P(cg, S("semi", 10, ACC) if lab in ("매출", "영업이익") else vs_, a="r"))
    tb.hline(r, RUL, 0.5)
for r in range(len(rows_h)):
    for k in range(3, 7):
        tb.fill(r, k, SUR)
tb.hline(0, INK, 0.75)
tb.hline(7, INK, 0.75, side="T")
tb.finalize()
rx = ML + sum(cols) + 0.45
rw = CR - rx
text(s, rx, 1.92, rw, 0.18, P("KEY ASSUMPTIONS", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
line(s, rx, 2.19, rx + rw, 2.19, INK, 0.75)
assum = [("시장 성장률", "연 16% (기본 시나리오)"), ("TMS 이탈률", "8.1% → 2028년 4.0%"),
         ("WMS 교차판매", "전환율 35%, 통합 패키지 프리미엄 20%"), ("인력", "엔지니어 순증 60명, 평균 인건비 1.1억 원"),
         ("개발비 자본화", "비율 35% 유지")]
yy = 2.32
for k, v in assum:
    text(s, rx, yy, rw, 0.2, P(k, S("semi", 9.5, INK)), check=False)
    text(s, rx, yy + 0.22, rw, 0.22, P(v, S("reg", 9.5, MUT)), check=False)
    yy += 0.56
    line(s, rx, yy - 0.08, rx + rw, yy - 0.08, RUL, 0.5)
box(s, rx, yy + 0.05, rw, 0.82, fill=SUR, anchor="m", inset=0.14, paras=[
    P("민감도", S("mono", 7.5, ACC, spc=0.6), sa=3),
    P("WMS 교차판매 전환율 ±10%p → 2029년 매출 ±156억 원", S("semi", 9.5, INK), ls=1.3)])

# ════════════════════════════════════════════════════════════════════
# 17 리스크 히트맵
# ════════════════════════════════════════════════════════════════════
s = body("여섯 개 핵심 리스크 중 ‘통합 패키지 출시 지연’과 ‘엔지니어 채용 미달’은 가능성과 영향이 모두 높아 선제 대응이 필요하다",
         src="주: 가능성·영향은 경영진 워크숍(2026.11.14, 12인) 평가의 중앙값. 영향 ‘상’ = 2029년 매출 목표 대비 10% 이상 차질\n출처: 노바링크 리스크 워크숍",
         active=3,
         notes="[레이아웃 리스크 히트맵 + 레지스터] 3×3 셀 색은 점수(가능성×영향)에 따라 코발트 명도 단계. 마커는 R번호 사각형, 우선 대응 리스크 행만 회색 음영 + 코발트 ID.")
HX, HY, HC = 1.35, 2.12, 1.28
heat = {1: "F7F8FA", 2: "EEF1F6", 3: "E3EAFB", 4: "D3E0FF", 6: "A9C2FF", 9: "6F98FF"}
for li in (1, 2, 3):
    for ii in (1, 2, 3):
        x = HX + (ii - 1) * HC
        y = HY + (3 - li) * HC
        box(s, x, y, HC, HC, fill=heat[li * ii], line=WHT, lw=1.5)
for k, lab in enumerate(("상", "중", "하")):
    text(s, HX - 0.35, HY + k * HC + HC / 2 - 0.1, 0.25, 0.2, P(lab, S("reg", 9, MUT), a="r"), wrap=False, check=False)
    text(s, HX + k * HC, HY + 3 * HC + 0.06, HC, 0.2, P(("하", "중", "상")[k], S("reg", 9, MUT), a="c"), wrap=False, check=False)
text(s, HX, HY + 3 * HC + 0.3, 3 * HC, 0.2, P("영향  →", S("semi", 9, INK), a="c"), wrap=False, check=False)
text(s, HX - 0.62 - 3 * HC / 2 + 0.1, HY + 3 * HC / 2 - 0.1, 3 * HC, 0.2, P("가능성  →", S("semi", 9, INK), a="c"), wrap=False, check=False, rot=270)
risks = [("R1", "통합 패키지 출시 지연", 2, 3, "공통 데이터 모델 선행 개발, 베타 고객 20개사 조기 확보, G2에서 범위 조정", "CPO", True),
         ("R2", "엔지니어 60명 채용 미달", 3, 2, "보상 체계 개편, 하노이 개발센터 20명 병행 채용", "CHRO", True),
         ("R3", "A사 가격 인하 공세", 2, 2, "갱신 시점 2년 계약 전환, 번들 할인 상한 15%", "CSO", False),
         ("R4", "WMS 대형 고객 이탈", 1, 3, "상위 30개사에 경영진 후원자 지정", "CS본부장", False),
         ("R5", "클라우드 비용 상승", 3, 1, "예약 인스턴스 70% 전환, 분기별 단가 재협상", "CTO", False),
         ("R6", "데이터 규제 강화", 1, 2, "개인정보 영향평가 연 2회, 국내 리전 이중화", "CISO", False)]
for rid, nm, li, ii, *_ in risks:
    x = HX + (ii - 1) * HC + HC / 2 - 0.19
    y = HY + (3 - li) * HC + HC / 2 - 0.15
    box(s, x, y, 0.38, 0.3, fill=INK, paras=P(rid, S("monob", 8, WHT), a="c"), inset=0, inset_tb=0, check=False)
RX = 6.0
cols = [0.55, 2.25, 3.13, CR - RX - 0.55 - 2.25 - 3.13]
rows_h = [0.34] + [0.62] * 6
tb = Table(s, RX, 2.0, cols, rows_h)
for c, h in enumerate(("ID", "리스크", "대응 방안", "담당")):
    tb.cell(0, c, P(h, S("semi", 8.5, MUT)), anchor="b", mb=0.05)
for r, (rid, nm, li, ii, mit, own, top) in enumerate(risks, 1):
    tb.cell(r, 0, P(rid, S("monob", 8.5, ACC if top else INK)))
    tb.cell(r, 1, [P(nm, S("semi", 10, INK), ls=1.2), P(f"가능성 {'하중상'[li-1]} · 영향 {'하중상'[ii-1]}", S("reg", 8, MUT), sb=1)])
    tb.cell(r, 2, P(mit, S("reg", 9, INK), ls=1.3))
    tb.cell(r, 3, P(own, S("reg", 9, MUT)))
    tb.hline(r, RUL, 0.5)
    if top:
        for c in range(4):
            tb.fill(r, c, SUR)
tb.hline(0, INK, 0.75)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 18 이사회 결정 요청 + 다음 단계
# ════════════════════════════════════════════════════════════════════
s = body("이사회 결정 요청 — 옵션 B 채택과 투자 한도 380억 원이 승인되면 1월 첫 주에 PMO가 출범한다",
         src="주: 일정은 계획 기준이며 이사회 일정에 따라 조정될 수 있음\n출처: 노바링크 전략기획실",
         active=3,
         notes="[레이아웃 결정 요청 + 다음 단계] 권고 태그 3종: 승인(채움)·동의(외곽선)·논의(회색). 근거 열에 해당 페이지를 적어 사전 검토자가 바로 찾게 합니다. 하단 타임라인은 결정 직후 90~180일.")
cols = [0.5, 5.0, 1.25, 1.85, 1.45, CR - ML - 0.5 - 5.0 - 1.25 - 1.85 - 1.45]
rows_h = [0.34] + [0.55] * 5
tb = Table(s, ML, 1.92, cols, rows_h)
for c, h in enumerate(("#", "결정 사항", "권고", "시점", "담당", "근거")):
    tb.cell(0, c, P(h, S("semi", 8.5, MUT), a="c" if c == 2 else "l"), anchor="b", mb=0.05)
dec = [("전략 옵션 B(인접 확장) 채택", "승인", "solid", "2026.12.18 이사회", "CEO", "p.13"),
       ("2027–29 투자 한도 380억 원, 1차분 210억 원 즉시 집행", "승인", "solid", "2026.12.18 이사회", "CFO", "p.16"),
       ("WMS 사업부 신설 및 사업부장 외부 영입", "승인", "solid", "2027.01", "CHRO", "p.15"),
       ("화물중개 진입 보류, 2028년 상반기 재검토", "동의", "outline", "2026.12.18 이사회", "전략기획실", "p.12"),
       ("동남아 TMS 파일럿 범위 — 베트남 1개국, 12개월", "논의", "muted", "2027.03 이사회", "해외사업TF", "p.12")]
for r, (d, rec, kind, when, own, ref) in enumerate(dec, 1):
    tb.cell(r, 0, P(f"{r:02d}", S("mono", 9, ACC)))
    tb.cell(r, 1, P(d, S("semi", 11, INK), ls=1.25))
    tb.cell(r, 2, P("", T_SMALL))
    tb.cell(r, 3, P(when, S("reg", 9.5, INK)))
    tb.cell(r, 4, P(own, S("reg", 9.5, INK)))
    tb.cell(r, 5, P(ref, S("mono", 8.5, MUT)))
    tb.hline(r, RUL, 0.5)
tb.hline(0, INK, 0.75)
tb.finalize()
for r, (d, rec, kind, *_ ) in enumerate(dec, 1):
    x, y, w, h = tb.cell_xy(r, 2)
    tag(s, x + (w - 0.7) / 2, y + (h - 0.25) / 2, 0.7, rec, kind, h=0.25)
ny = 5.38
text(s, ML, ny, 3, 0.18, P("NEXT STEPS", S("mono", 7.5, ACC, spc=0.8)), wrap=False, check=False)
line(s, ML, ny + 0.62, CR, ny + 0.62, RUL, 0.75)
steps = [("2026.12.18", "이사회 결정"), ("2027.01.05", "PMO 출범 · WMS 사업부 신설"), ("2027.03.31", "1분기 점검 — 이사회 보고"),
         ("2027.06.30", "G1 중간 점검"), ("2027.12.31", "G2 베타 평가 · 2차 투자 결정")]
sw = CW / 5
for k, (dt, lab) in enumerate(steps):
    x = ML + k * sw
    text(s, x, ny + 0.3, sw - 0.1, 0.2, P(dt, S("mono", 8.5, ACC if k == 0 else INK)), wrap=False, check=False)
    box(s, x, ny + 0.56, 0.12, 0.12, fill=ACC if k == 0 else INK)
    text(s, x, ny + 0.8, sw - 0.15, 0.42, P(lab, S("reg", 9.5, INK), ls=1.3))

# ════════════════════════════════════════════════════════════════════
# 19 부록 — 방법론
# ════════════════════════════════════════════════════════════════════
s = body("부록 — 시장 규모 추정 방법과 조사 개요",
         src="출처: 통계청 물류산업조사·전국사업체조사, 노바링크 전략기획실",
         kicker="APPENDIX",
         notes="[레이아웃 부록 3단] 방법론·조사 개요·용어 정의. 본문보다 작은 9.5pt, 3단 균등. 각 단 제목 앞에 A1~A3 번호를 붙여 본문 각주에서 참조합니다.")
colw3 = span(4)
blocks = [
    ("A1", "시장 규모 추정", [
        ("box", "시장 규모 = 대상 사업체 수 × 도입률 × 고객당 연 지출(ARPA)"),
        ("p", "대상 사업체: 통계청 물류산업조사·전국사업체조사 기준 화주·3PL·유통 4.2만 개사"),
        ("p", "도입률: 설문 응답에 업종·규모 가중치를 적용, 매출 규모 4개 구간별 산출"),
        ("p", "ARPA: 공급사 6곳 가격표와 고객 인터뷰로 교차 검증"),
        ("p", "전망: 구간별 도입률 S-곡선, 2030년 포화도 62% 가정")]),
    ("A2", "조사 개요", [
        ("kv", ("고객 설문", "2026.09.02–09.20, 온라인, n=214")),
        ("kv", ("응답자", "물류·유통·제조 기업의 물류 SaaS 의사결정자(팀장 이상)")),
        ("kv", ("표본 오차", "±6.7%p (95% 신뢰수준), 매출 규모별 할당")),
        ("kv", ("심층 인터뷰", "24건 — 고객 14, 비고객 6, 업계 전문가 4")),
        ("kv", ("전문가 패널", "6인 — 역량 평가(p.10) 담당"))]),
    ("A3", "용어 정의", [
        ("kv", ("TMS", "운송관리시스템. 배차·운행·정산 관리")),
        ("kv", ("WMS", "창고관리시스템. 입출고·재고·피킹 관리")),
        ("kv", ("ARPA", "고객사당 연 매출(Average Revenue per Account)")),
        ("kv", ("이탈률", "연초 고객사 중 연내 계약을 해지한 비율")),
        ("kv", ("NPV", "순현재가치. 할인율 10%, 영구성장률 2%"))]),
]
for b, (code, head, items) in enumerate(blocks):
    x = cx(b * 4)
    text(s, x, 1.85, colw3, 0.3, P([(code + "  ", S("mono", 9, ACC)), (head, S("semi", 13, INK))]), check=False)
    line(s, x, 2.25, x + colw3, 2.25, INK, 0.75)
    yy = 2.4
    for kind, val in items:
        if kind == "box":
            box(s, x, yy, colw3, 0.62, fill=SUR, anchor="m", inset=0.14, paras=P(val, S("semi", 10, INK), ls=1.3))
            yy += 0.78
        elif kind == "p":
            hgt = _check_fit(P(val, S("reg", 9.5, INK), ls=1.4, bullet="–"), colw3, 9) / 72 + 0.04
            text(s, x, yy, colw3, hgt, P(val, S("reg", 9.5, INK), ls=1.4, bullet="–"))
            yy += hgt + 0.12
        else:
            k, v = val
            text(s, x, yy, 1.05, 0.22, P(k, S("semi", 9.5, INK)), check=False)
            hgt = _check_fit(P(v, S("reg", 9.5, MUT), ls=1.4), colw3 - 1.1, 9) / 72 + 0.04
            text(s, x + 1.1, yy, colw3 - 1.1, hgt, P(v, S("reg", 9.5, MUT), ls=1.4))
            yy += max(hgt, 0.24) + 0.14
            line(s, x, yy - 0.07, x + colw3, yy - 0.07, LGT, 0.5)

# ════════════════════════════════════════════════════════════════════
# 20 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지", notes="[뒤표지] 표지 레이아웃을 재사용하되 제목 플레이스홀더를 지웠습니다. 문의처·문서 정보·고지 문구만 남깁니다.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
text(s, ML, 2.45, span(7), 1.3, P("본 자료는 이사회 사전 검토를 위한\n내부 자료입니다.", S("semi", 28, INK, spc=-0.6), ls=1.15), check=False)
text(s, ML, 3.85, span(6), 0.6, P("수치는 2026년 11월 28일 기준이며 확정 실적과 다를 수 있습니다. 외부 배포와 복제를 금합니다.", S("reg", 12, MUT), ls=1.4))
back = [("CONTACT", "전략기획실\nstrategy@novalink.example"), ("DOCUMENT NO.", "NL-STR-2026-014\nv2.3 — 2026.12.04"),
        ("CLASSIFICATION", "기밀 — 이사회·경영위원회 한정")]
for i, (k, v) in enumerate(back):
    text(s, cx(i * 4), 6.1, span(4), 0.18, P(k, T_LBL), wrap=False, check=False)
    text(s, cx(i * 4), 6.32, span(4), 0.45, P(v, S("reg", 10, INK), ls=1.3), check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
