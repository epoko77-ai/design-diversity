# -*- coding: utf-8 -*-
"""ppt-bain-results-deck — renewal v5 네이티브 템플릿 (20장).
가상 리테일 '누리온리테일' 비용 절감 프로그램 LIFT 18개월 결과 보고.
실행: python3 build.py  → template.pptx (WARN만 출력)
"""
import os, sys, json, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import XyChartData

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ──────────────
INK, MUT, DD, DL, SUR, RED, WHT = "111827", "9CA3AF", "6B7280", "D1D5DB", "F4F5F6", "CC0000", "FFFFFF"
INK2, INK3, HAIR = "1F2937", "374151", "E5E7EB"     # 잉크·회색 계열 명도 단계(신규 색상 계열 아님)

THEME = {
    "name": "Bain Results Deck",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": DD, "lt2": SUR, "accent1": RED, "accent2": DD,
               "accent3": DL, "accent4": MUT, "accent5": INK3, "accent6": "A30000",
               "hlink": RED, "folHlink": DD},
    "major": "Pretendard", "minor": "Pretendard",
}

W, H = 13.333, 7.5
ML = 0.667
MR = W - ML
CX = W / 2

# ── 타입 ────────────────────────────────────────────────────────────
T_TTL = S("bold", 26, INK, spc=-0.6)
T_KICK = S("semi", 8, MUT, spc=1.8)
T_SRC = S("reg", 7.5, MUT)
T_LBL = S("semi", 8, MUT, spc=1.6)

SECS = [("성과 총괄", "116%"), ("레버별 성과", "4 / 4"), ("재투자와 고객", "+43만"), ("다음 단계", "2,300억")]

L_COVER, L_BODY, L_DIV, L_HERO = "01 표지 · 결과 수치", "02 본문 · 중앙축 타이틀", "03 간지 · 잉크 스테이지", "04 메트릭 히어로"

D = Deck(THEME)
D.prs.core_properties.title = "베인 리절츠 덱 — 성과 보고 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_DIV, 6: L_HERO})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


# ── 레이아웃 ─────────────────────────────────────────────────────────
lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], 1.167, 4.24, 11.0, 0.58, 30, "bold", INK,
                  spc=-0.9, ls=1.05, anchor="t", prompt="보고서 제목 — 한 줄", align="c")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], 1.667, 4.86, 10.0, 0.34, 13, "reg", DD,
                  ls=1.2, prompt="부제 — 핵심 결과 수치 3개를 한 줄로", align="c")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 1.167, 0.62, 11.0, 0.92, 26, "bold", INK,
                  spc=-0.6, ls=1.1, anchor="m", prompt="결과를 담은 결론 문장 (최대 2줄, 가운데 정렬)", align="c")
lo = D.layouts[L_DIV]
bg(lo, INK)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 1.667, 1.08, 10.0, 0.72, 40, "bold", WHT,
                  spc=-1.6, ls=1.0, anchor="m", prompt="섹션 헤드라인 — 결과 문장", align="c")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 1.667, 1.9, 10.0, 0.4, 13, "reg", MUT,
                  ls=1.2, prompt="섹션 결과 수치 한 줄", align="c")

sc = D.scratch()
KICK = "NURION RETAIL   ·   PROGRAM LIFT   ·   RESULTS REVIEW"
for lname, dark in ((L_BODY, False), (L_HERO, False), (L_DIV, True)):
    D.move_to_layout(text(sc, ML, 0.28, 7.0, 0.22, P(KICK, S("semi", 7.5, DD if dark else MUT, spc=1.6)),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.92, 0.6, 0.2, S("semi", 8, DD), align="r"), lname)
D.move_to_layout(text(sc, ML, 0.38, 5, 0.22, P("NURION RETAIL", S("bold", 8.5, INK, spc=2.2)), wrap=False, check=False), L_COVER)
D.move_to_layout(text(sc, MR - 6, 0.38, 6, 0.22, P("RESULTS REVIEW   ·   2026.11", S("semi", 8.5, RED, spc=2.2), a="r"),
                      wrap=False, check=False), L_COVER)
D.move_to_layout(line(sc, ML, 0.7, MR, 0.7, RED, 1.5), L_COVER)


# ── 헬퍼 ────────────────────────────────────────────────────────────
def sec_label(s, i, dark=False):
    runs = [(f"0{i+1}", S("bold", 8, RED, spc=1.2)), ("    " + SECS[i][0], S("semi", 8, DD if dark else MUT, spc=1.2))]
    text(s, MR - 4.5, 0.28, 4.5, 0.22, P(runs, a="r"), wrap=False, check=False)


def source(s, src, dark=False):
    c = DD if dark else MUT
    text(s, ML, 6.86, 10.4, 0.4, [P(ln, S("reg", 7.5, c), ls=1.15) for ln in src.split("\n")])


def body(title, sec, src, notes):
    s = D.slide(L_BODY, notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TTL, a="c", ls=1.1))
    _check_fit(P(title, T_TTL, ls=1.1), 11.0, 0.95, label="title")
    sec_label(s, sec)
    source(s, src)
    return s


def tri(s, cx, cy, w, color, down=False, line_c=None):
    h = w * 0.86
    t = box(s, cx - w / 2, cy - h / 2, w, h, fill=color, line=line_c, lw=1.0, shape="tri", rot=180 if down else 0)
    return t


def ctext(s, cx, y, w, h, paras, anchor="t", check=True):
    return text(s, cx - w / 2, y, w, h, paras, anchor=anchor, check=check)


def hatch(s, x0, x1, base, top_at, step, color, lw=0.5):
    """계단 아래 수직 헤어라인 필드 — 한 개의 자유형(여러 하위 경로)."""
    segs = []
    x = x0 + step / 2
    while x < x1:
        t = top_at(x)
        if t is not None and t < base - 0.02:
            segs.append((x, t))
        x += step
    if not segs:
        return None
    fb = s.shapes.build_freeform(E(segs[0][0]), E(base), scale=1.0)
    for k, (x, t) in enumerate(segs):
        if k:
            fb.move_to(E(x), E(base))
        fb.add_line_segments([(E(x), E(t))], close=False)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = Pt(lw)
    return sh


def stair_pts(x0, tw, tops, base):
    pts = [(x0, base)]
    for k, t in enumerate(tops):
        pts += [(x0 + k * tw, t), (x0 + (k + 1) * tw, t)]
    return pts


def top_fn(x0, tw, tops):
    def f(x):
        k = int((x - x0) // tw)
        return tops[k] if 0 <= k < len(tops) else None
    return f


# ── 수치 SSOT ─────────────────────────────────────────────────────────
Q = ["25 Q1", "25 Q2", "25 Q3", "25 Q4", "26 Q1", "26 Q2", "26 Q3"]
RR = [120, 380, 690, 960, 1250, 1520, 1740]              # 분기말 연환산 절감 run-rate(억 원)
PLAN = [100, 300, 550, 800, 1050, 1250, 1400, 1500]       # 계획(26 Q4 = 목표 1,500)
LEV = [("구매·상품원가", 600, 720), ("물류·재고", 380, 410), ("매장 운영", 320, 380), ("본사 간접비", 200, 230)]
INIT = [[("공급사 통합 입찰", 310), ("PB 비중 확대 18→26%", 260), ("판촉비 재협상", 150)],
        [("DC 7곳 → 4곳 통합", 190), ("재고일수 38→29일", 140), ("배송 경로 최적화", 80)],
        [("인력 스케줄링", 210), ("냉장 설비 에너지 효율", 110), ("셀프 계산대 확대", 60)],
        [("조직 계층 축소", 120), ("간접 구매 통합", 70), ("IT 시스템 통합", 40)]]
assert sum(a for _, _, a in LEV) == 1740 and sum(t for _, t, _ in LEV) == 1500
assert all(sum(v for _, v in INIT[i]) == LEV[i][2] for i in range(4))
OP0, SAV, VOL, PRICE, INFL = 756, 1740, 114, 520, 400
OP1 = OP0 + SAV + VOL - PRICE - INFL
assert OP1 == 1690 and round(OP1 / OP0, 1) == 2.2 and round(OP1 / 43100 * 100, 1) == 3.9

# 매장 182곳 산점도 데이터(결정적) — 평균 재투자율 1.21% = 520억 ÷ 43,100억, 평균 동일점 매출 +2.6%
rnd = random.Random(11)
xs = [0.3 + 2.0 * rnd.random() ** 1.15 for _ in range(182)]
mx = sum(xs) / 182
xs = [round(min(2.45, max(0.25, x + 1.21 - mx)), 2) for x in xs]
ys = [2.6 + 3.4 * (x - 1.21) + rnd.gauss(0, 1.35) for x in xs]
my = sum(ys) / 182
ys = [round(y + 2.6 - my, 1) for y in ys]
order = sorted(range(182), key=lambda i: -xs[i])
TOP, REST = set(order[:36]), order[36:]
t_mean = sum(ys[i] for i in TOP) / 36
r_mean = sum(ys[i] for i in REST) / 146
t_x = sum(xs[i] for i in TOP) / 36
r_x = sum(xs[i] for i in REST) / 146
_mx, _my = sum(xs) / 182, sum(ys) / 182
SLOPE = sum((xs[i] - _mx) * (ys[i] - _my) for i in range(182)) / sum((x - _mx) ** 2 for x in xs)
ICPT = _my - SLOPE * _mx
_ssr = sum((ys[i] - ICPT - SLOPE * xs[i]) ** 2 for i in range(182))
_sst = sum((y - _my) ** 2 for y in ys)
R2 = 1 - _ssr / _sst
assert round(_my, 1) == 2.6
TS, RS, SL = f"{t_mean:+.1f}%", f"{r_mean:+.1f}%", f"{SLOPE:+.1f}%p"


# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 결과 수치] 표지의 주인공은 제목이 아니라 덱 전체를 대표하는 결과 수치 하나입니다. "
            "거대 숫자(250pt, 베인 레드)와 단위만 바꾸고, 아래 계단선(리프트 라인)은 분기별 run-rate 실제 값으로 높이를 다시 계산하세요. "
            "제목·부제는 레이아웃 플레이스홀더입니다.")
fill_tf(_ph(s, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0].text_frame,
        P("프로그램 LIFT 18개월 결과 보고", S("bold", 30, INK, spc=-0.9), a="c"))
fill_tf(_ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0].text_frame,
        P("비용 절감 run-rate 1,740억 원  ·  목표 대비 116%  ·  영업이익률 1.8% → 3.9%", S("reg", 13, DD), a="c"))
ctext(s, CX, 0.84, 11.0, 0.24, P("연간 비용 절감 RUN-RATE   ·   2026년 3분기 기준", S("semi", 9, MUT, spc=2.4), a="c"), check=False)
text(s, ML, 1.02, 12.0, 3.0, P([("1,740", S("black", 250, RED, spc=-12)), ("  억 원", S("bold", 40, INK, spc=-1))],
                                a="c", ls=0.8), check=False)
base, hmax, tw = 6.42, 1.0, (MR - ML) / 7
tops = [base - v / 1740 * hmax for v in RR]
hatch(s, ML, MR, base, top_fn(ML, tw, tops), 0.07, HAIR, 0.5)
yt = base - 1500 / 1740 * hmax
line(s, ML, yt, MR, yt, MUT, 0.75, dash="dash")
text(s, ML, yt - 0.2, 2.0, 0.18, P("목표 1,500", S("semi", 7.5, DD)), wrap=False, check=False)
line(s, ML, base, MR, base, DL, 0.75)
poly(s, stair_pts(ML, tw, tops, base), line=INK, lw=1.25, closed=False)
for k in range(7):
    last = k == 6
    text(s, ML + k * tw + 0.06, tops[k] - 0.22, 1.2, 0.2,
         P(f"{RR[k]:,}", S("bold", 10, RED) if last else S("semi", 8, DD)), wrap=False, check=False)
    ctext(s, ML + (k + 0.5) * tw, base + 0.06, tw, 0.18, P(Q[k], S("semi", 7.5, MUT, spc=0.6), a="c"), check=False)
tri(s, MR - 0.16, tops[6] - 0.11, 0.24, RED)
text(s, ML, 6.95, 6, 0.2, P("누리온리테일 전략기획실 PMO   ·   경영위원회 보고", S("semi", 8, DD)), wrap=False, check=False)
text(s, MR - 6, 6.95, 6, 0.2, P("2026년 11월 28일   ·   대외비", S("semi", 8, DD), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 결과 수치가 붙은 목차
# ════════════════════════════════════════════════════════════════════
s = body("결과를 먼저 보고하고, 원인과 다음 단계는 그다음에 설명한다", 0,
         "주: 각 행 오른쪽 수치는 해당 섹션의 대표 결과(2026년 3분기 run-rate 기준)\n출처: 누리온리테일 PMO(가상)",
         "[02 본문 · 중앙축 타이틀 — 결과 목차] 목차 행마다 그 섹션의 대표 결과 수치를 오른쪽에 붙입니다. "
         "행은 4~5개까지, 수치는 간지의 계단 라벨과 같은 값이어야 합니다. 쪽 번호는 간지 위치로 고치세요.")
AG = [("성과 총괄", "목표 대비 달성률 · 영업이익 브리지 · 기준연도 비교", "116%", "목표 대비 절감 달성률", "04"),
      ("레버별 성과", "구매·물류·매장·본사 4개 레버와 12개 이니셔티브", "4 / 4", "목표를 넘긴 레버", "08"),
      ("재투자와 고객", "절감액의 쓰임 · 가격 재투자와 매장 매출의 관계", "+43만", "멤버십 활성 고객 증가", "12"),
      ("다음 단계", "Phase 2 우선순위 · 2027 로드맵 · 절감 지속성", "2,300억", "2027년 말 목표 run-rate", "16")]
x0, x1, y0, rh = 1.667, 11.667, 1.95, 1.0
line(s, x0, y0, x1, y0, INK, 0.75)
for i, (nm, ds, fig, fl, pg) in enumerate(AG):
    y = y0 + i * rh
    text(s, x0, y + 0.2, 1.0, 0.6, P(f"0{i+1}", S("thin", 34, INK, spc=-1)), check=False)
    text(s, x0 + 1.05, y + 0.2, 4.6, 0.36, P(nm, S("semi", 18, INK, spc=-0.4)))
    text(s, x0 + 1.05, y + 0.58, 5.2, 0.24, P(ds, S("reg", 10, DD)))
    text(s, x0 + 5.6, y + 0.12, 3.3, 0.55, P(fig, S("bold", 30, INK, spc=-0.8), a="r"), check=False)
    text(s, x0 + 5.6, y + 0.64, 3.3, 0.2, P(fl, S("reg", 8.5, MUT), a="r"))
    tri(s, x0 + 5.6 + 3.3 - text_fit_w([P(fig, S("bold", 30, INK, spc=-0.8))]) - 0.2, y + 0.42, 0.15, RED)
    text(s, x1 - 0.7, y + 0.38, 0.7, 0.22, P(f"p.{pg}", S("semi", 9, MUT), a="r"))
    line(s, x0, y + rh, x1, y + rh, DL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 결과 스코어카드 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("18개월 만에 비용 1,740억 원을 걷어냈고, 영업이익은 2.2배가 됐다", 0,
         "주: 2026 Q3 실적 = 분기 실적 연환산 run-rate. 영업이익률 = 영업이익 ÷ 매출. 매장 수 182곳 변동 없음\n출처: 누리온리테일 재무팀 관리회계, PMO 이니셔티브 트래커(가상)",
         "[02 본문 · 중앙축 타이틀 — 결과 스코어카드] 기준·목표·실적·목표 대비·기준 대비 5열 표입니다. "
         "강조 행은 1개만(회색 음영), 기준 대비 열의 ▲▼ 삼각형만 레드입니다. 행을 바꾸면 다른 장의 같은 수치도 함께 고치세요.")
cw = [3.4, 1.65, 1.65, 1.65, 1.55, 1.7]
tb = Table(s, CX - sum(cw) / 2, 1.9, cw, [0.48] + [0.52] * 6)
hdr = ["지표", "FY2024 기준", "2026 목표", "2026 Q3 실적", "목표 대비", "기준 대비"]
for c, hname in enumerate(hdr):
    tb.cell(0, c, P(hname, S("semi", 9, DD, spc=0.4), a="l" if c == 0 else "r"), anchor="b", mb=0.08)
    tb.border(0, c, "B", INK, 0.75)
ROWS = [("연간 비용 절감 run-rate", "억 원", "—", "1,500", "1,740", "116%", "+1,740억"),
        ("영업이익", "억 원", "756", "1,400", "1,690", "121%", "2.2×"),
        ("영업이익률", "%", "1.8", "3.3", "3.9", "+0.6%p", "+2.1%p"),
        ("매출", "억 원", "42,000", "42,800", "43,100", "101%", "+2.6%"),
        ("재고일수", "일", "38", "32", "29", "3일 단축", "−9일"),
        ("멤버십 활성 고객", "만 명", "412", "440", "455", "103%", "+43만")]
for r, (nm, unit, b0, tg, ac, vs, dl) in enumerate(ROWS, start=1):
    key = r == 2
    tb.cell(r, 0, P([(nm, S("semi" if key else "med", 12, INK)), ("  " + unit, S("reg", 9, MUT))]), ml=0.1)
    tb.cell(r, 1, P(b0, S("reg", 12, DD), a="r"))
    tb.cell(r, 2, P(tg, S("reg", 12, DD), a="r"))
    tb.cell(r, 3, P(ac, S("bold" if key else "semi", 13, INK), a="r"))
    tb.cell(r, 4, P(vs, S("reg", 12, INK), a="r"))
    tb.cell(r, 5, P(dl, S("bold", 14, RED) if key else S("semi", 12, INK), a="r"), mr=0.1)
    for c in range(6):
        tb.border(r, c, "B", DL, 0.5)
        if key:
            tb.fill(r, c, SUR)
tb.finalize()
for r, (*_, dl) in enumerate(ROWS, start=1):
    if r == 2:
        continue
    x, y, w_, h_ = tb.cell_xy(r, 5)
    tw_ = text_fit_w([P(dl, S("semi", 12, INK))])
    tri(s, x + w_ - 0.1 - tw_ - 0.14, y + h_ / 2, 0.12, RED, down=dl.startswith("−"))
box(s, CX - 4.45, 5.62, 8.9, 0.62, fill=SUR)
tri(s, CX - 3.95, 5.93, 0.15, RED)
text(s, CX - 3.7, 5.62, 7.9, 0.62, P([("여섯 지표 모두 목표를 넘었다", S("bold", 13, INK)),
                                      ("   —   영업이익은 목표 1,400억 원보다 290억 원 많은 1,690억 원", S("reg", 12, DD))]),
     anchor="m", check=False)


# ════════════════════════════════════════════════════════════════════
# 간지 (잉크 스테이지 + 리프트 라인 4계단)
# ════════════════════════════════════════════════════════════════════
def divider(i, title, sub, notes):
    s = D.slide(L_DIV, notes)
    fill_tf(s.shapes.title.text_frame, P(title, S("bold", 40, WHT, spc=-1.6), a="c"))
    _check_fit(P(title, S("bold", 40, WHT, spc=-1.6)), 10.0, 0.75, label="div title")
    fill_tf(_ph(s, PP_PLACEHOLDER.BODY)[0].text_frame, P(sub, S("reg", 13, MUT), a="c"))
    ctext(s, CX, 0.76, 6, 0.22, P([(f"SECTION 0{i+1}", S("bold", 9, RED, spc=2.6)), ("   /   04", S("semi", 9, DD, spc=2.6))], a="c"),
          check=False)
    x0, x1, base, rise = 1.167, 12.167, 6.42, 0.7
    tw = (x1 - x0) / 4
    tops = [base - rise * (k + 1) for k in range(4)]
    for k in range(4):
        col = DD if k == i else INK3 if k < i else INK2
        hatch(s, x0 + k * tw, x0 + (k + 1) * tw, base, lambda x, t=tops[k]: t, 0.09, col, 0.75 if k != i else 0.5)
    line(s, ML, base, MR, base, INK3, 0.75)
    poly(s, stair_pts(x0, tw, tops, base), line=DD, lw=1.0, closed=False)
    xa = x0 + i * tw
    poly(s, [(xa, tops[i - 1] if i else base), (xa, tops[i]), (xa + tw, tops[i])], line=WHT, lw=2.5, closed=False)
    for k in range(4):
        on = k == i
        ctext(s, x0 + (k + 0.5) * tw, base + 0.08, tw, 0.2,
              P([(f"0{k+1}", S("bold", 8, RED if on else DD, spc=1)), ("   " + SECS[k][0], S("semi", 8, WHT if on else DD, spc=1))], a="c"),
              check=False)
        if not on:
            text(s, x0 + k * tw + 0.14, tops[k] - 0.42, tw - 0.3, 0.34, P(SECS[k][1], S("semi", 16, DD, spc=-0.3)),
                 wrap=False, check=False)
    text(s, xa + 0.04, tops[i] - 1.94, tw - 0.5, 2.36, P(f"0{i+1}", S("light", 130, WHT, spc=-6), ls=0.9), anchor="b",
         check=False)
    tri(s, xa + tw - 0.2, tops[i] - 0.13, 0.28, RED)
    mw = text_fit_w([P(SECS[i][1], S("bold", 20, RED, spc=-0.5))]) + 0.24
    box(s, xa + 0.1, tops[i] + 0.1, mw, 0.42, fill=INK)
    text(s, xa + 0.22, tops[i] + 0.1, mw, 0.42, P(SECS[i][1], S("bold", 20, RED, spc=-0.5)), anchor="m", wrap=False,
         check=False)
    return s


divider(0, "목표보다 240억 원을 더 줄였다", "연간 비용 절감 run-rate 1,740억 원  ·  목표 1,500억 원 대비 116%",
        "[03 간지 · 잉크 스테이지] 섹션 헤드라인은 결과 문장으로, 부제는 결과 수치 한 줄로 씁니다. "
        "아래 리프트 라인은 4계단 = 4섹션이며 현재 섹션 계단만 흰 선·거대 번호·레드 ▲로 켜집니다. 계단 위 수치는 목차 오른쪽 수치와 같아야 합니다.")

# ════════════════════════════════════════════════════════════════════
# 05 히어로 메트릭 — 116%
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HERO, notes="[04 메트릭 히어로] 슬라이드당 거대 결과 수치 1개(300pt)만 둡니다. 아래 불릿 눈금자는 0~2,000억 축에 목표 구간(회색)과 실적(잉크·레드 초과분)을 "
            "0.005in/억 비율로 그린 도형입니다. 값이 바뀌면 막대 길이·목표선·라벨 x좌표를 같은 비율로 다시 계산하세요.")
sec_label(s, 0)
ctext(s, CX, 0.64, 11.0, 0.24, P("목표 대비 달성률   ·   연간 비용 절감 RUN-RATE", S("semi", 9, MUT, spc=2.4), a="c"), check=False)
text(s, ML, 1.0, 12.0, 3.6, P([("116", S("black", 300, RED, spc=-14)), ("%", S("black", 110, RED, spc=-2))], a="c", ls=0.8),
     check=False)
ctext(s, CX, 4.28, 11.0, 0.26, P("목표 1,500억 원 대비 실적 1,740억 원  ·  2026년 3분기 run-rate", S("reg", 12, DD), a="c"))
rx0, sc_ = 1.667, 0.005
bx = lambda v: rx0 + v * sc_
box(s, bx(0), 5.0, bx(1500) - bx(0), 0.4, fill=SUR)
box(s, bx(0), 5.14, bx(1500) - bx(0), 0.12, fill=DD)
box(s, bx(1500), 5.14, bx(1740) - bx(1500), 0.12, fill=RED)
line(s, bx(1500), 4.9, bx(1500), 5.5, INK, 1.5)
ctext(s, bx(1500), 4.66, 1.4, 0.2, P("목표 1,500", S("semi", 9, INK), a="c"), check=False)
text(s, bx(1740) + 0.12, 5.04, 2.0, 0.32, P([("+240억", S("bold", 14, RED)), ("  초과", S("reg", 9, DD))]), wrap=False, check=False)
for v in (0, 500, 1000, 1500, 2000):
    line(s, bx(v), 5.44, bx(v), 5.52, MUT, 0.5)
    ctext(s, bx(v), 5.55, 0.8, 0.18, P(f"{v:,}", S("reg", 8, MUT), a="c"), check=False)
text(s, bx(2000) - 1.2, 5.75, 1.2, 0.18, P("억 원", S("reg", 8, MUT), a="r"), check=False)
box(s, CX - 4.45, 6.02, 8.9, 0.5, fill=SUR)
EV = ["4개 레버 모두 목표 초과", "12개 이니셔티브 중 10개 완료", "계획보다 2분기 먼저 목표 돌파"]
for k, e in enumerate(EV):
    cxk = CX - 4.45 + (k + 0.5) * 8.9 / 3
    ew = text_fit_w([P(e, S("semi", 10.5, INK))])
    tri(s, cxk - ew / 2 - 0.08, 6.27, 0.13, RED)
    ctext(s, cxk + 0.08, 6.02, ew + 0.2, 0.5, P(e, S("semi", 10.5, INK), a="c"), anchor="m", check=False)
source(s, "주: run-rate = 분기 실적 연환산. 목표 = 2026년 4분기까지 연간 1,500억 원(2025년 1월 이사회 승인)\n출처: 누리온리테일 PMO 이니셔티브 트래커(가상)")

# ════════════════════════════════════════════════════════════════════
# 06 영업이익 브리지 — 히어로 워터폴(네이티브 누적 막대)
# ════════════════════════════════════════════════════════════════════
s = body("절감액의 절반 이상을 가격과 비용 상승에 쓰고도 영업이익은 2.2배가 됐다", 0,
         "주: 매출 성장 효과 = 매출 증가 1,100억 원 × 공헌이익률 10.4%. 비용 인플레이션 = 임금·임차료·전력 단가 상승분. 단위 억 원\n출처: 누리온리테일 재무팀 관리회계(가상)",
         "[02 본문 · 중앙축 타이틀 — 히어로 워터폴] 네이티브 누적 막대(투명 기준 계열 + 합계·증가·감소 계열)입니다. "
         "데이터는 차트 데이터 편집으로 바꾸고, 위에 얹은 값 라벨·점선 커넥터·2.2× 브래킷은 bar_geom 좌표대로 함께 옮기세요. 결과 막대 하나만 레드입니다.")
cats = ["FY2024\n영업이익", "비용 절감", "매출 성장", "가격 재투자", "비용 인플레이션", "2026 Q3\nrun-rate"]
lv = [OP0, OP0 + SAV, OP0 + SAV + VOL, OP0 + SAV + VOL - PRICE, OP1]
basev = [0, OP0, lv[1], lv[3], OP1, 0]
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준", basev)
cd.add_series("합계", [OP0, None, None, None, None, OP1])
cd.add_series("증가", [None, SAV, VOL, None, None, None])
cd.add_series("감소", [None, None, None, PRICE, INFL, None])
fx, fy, fw, fh = ML, 1.72, 12.0, 4.9
PL = (0.0, 0.14, 0.86, 0.72)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 10, DD, plot_layout=PL)
VMAX = 2800
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, DD, 10, line=MUT)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 45, 100
sr = pl.series
fill_of(sr[0].format, None)
fill_of(sr[1].format, MUT)
fill_of(sr[1].points[5].format, RED)
fill_of(sr[2].format, DD)
fill_of(sr[3].format, DL)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 6, 45, VMAX)
for i in range(5):
    line(s, cc(i) + bw / 2, vy(lv[i]), cc(i + 1) - bw / 2, vy(lv[i]), MUT, 0.75, dash="dash")
VL = [(0, OP0, "756", S("semi", 14, INK), None), (1, lv[1], "+1,740", S("bold", 18, INK), "4개 레버 · 12개 이니셔티브"),
      (2, lv[2], "+114", S("semi", 14, INK), "매출 +1,100억 × 10.4%")]
for i, top, lab, st, cap in VL:
    ctext(s, cc(i), vy(top) - 0.36, 1.9, 0.32, P(lab, st, a="c"), check=False)
    if cap:
        ctext(s, cc(i), vy(top) - 0.6, 1.9, 0.22, P(cap, S("reg", 8.5, DD), a="c"), check=False)
for i, bot, lab, cap in ((3, lv[3], "−520", "절감액의 30%"), (4, OP1, "−400", "임금 +4.8% · 임차료 +3.1%")):
    ctext(s, cc(i), vy(bot) + 0.05, 1.9, 0.3, P(lab, S("semi", 14, INK), a="c"), check=False)
    ctext(s, cc(i), vy(bot) + 0.34, 1.9, 0.22, P(cap, S("reg", 8.5, DD), a="c"), check=False)
ctext(s, cc(5), vy(OP1) - 0.5, 1.9, 0.46, P("1,690", S("black", 26, RED, spc=-0.6), a="c"), check=False)
line(s, cc(0) + bw / 2, vy(OP0), cc(5) - bw / 2, vy(OP0), DL, 0.75, dash="dash")
bxr = cc(5) + bw / 2 + 0.16
line(s, bxr, vy(OP0), bxr, vy(OP1), RED, 1.25, head="triangle")
line(s, bxr - 0.07, vy(OP0), bxr + 0.07, vy(OP0), RED, 1.25)
ym = (vy(OP0) + vy(OP1)) / 2
text(s, bxr + 0.14, ym - 0.5, 1.7, 0.62, P("2.2×", S("black", 40, RED, spc=-1.2)), check=False)
text(s, bxr + 0.16, ym + 0.12, 1.6, 0.42, [P("+934억 원", S("bold", 11, INK)), P("영업이익 증가분", S("reg", 8.5, DD))], check=False)

# ════════════════════════════════════════════════════════════════════
# 07 Before / After — 중심선 대칭 비교
# ════════════════════════════════════════════════════════════════════
s = body("기준연도와 비교하면 여섯 개 핵심 지표가 모두 좋아졌다", 0,
         "주: BEFORE = FY2024 연간 실적, AFTER = 2026년 3분기 run-rate. 가격 인식 지수 = 고객 조사 '싸다' 응답 비율(n=3,000)\n출처: 누리온리테일 재무팀, 고객조사(가상)",
         "[02 본문 · 중앙축 타이틀 — Before / After] 중심선 기준 좌우 대칭 2칼럼입니다. BEFORE는 회색 패널·회색 값, AFTER는 흰 패널·레드 값, "
         "가운데 열은 ▲▼ 델타입니다. 행은 4~7개, 두 칼럼의 행 순서와 단위를 반드시 맞추세요.")
pw_, gap_ = 4.7, 1.433
bxl, bxa = CX - gap_ / 2 - pw_, CX + gap_ / 2
box(s, bxl, 1.85, pw_, 3.72, fill=SUR)
box(s, bxa, 1.85, pw_, 3.72, line=DL, lw=0.75)
ctext(s, bxl + pw_ / 2, 2.02, pw_, 0.22, P("BEFORE   ·   FY2024", S("semi", 9, MUT, spc=2.4), a="c"), check=False)
ctext(s, bxa + pw_ / 2, 2.02, pw_, 0.22, P("AFTER   ·   2026 Q3 RUN-RATE", S("bold", 9, INK, spc=2.4), a="c"), check=False)
BA = [("매출", "42,000억", "43,100억", "+2.6%", False), ("영업이익률", "1.8%", "3.9%", "+2.1%p", False),
      ("재고일수", "38일", "29일", "−9일", True), ("PB 매출 비중", "18%", "26%", "+8%p", False),
      ("멤버십 활성 고객", "412만", "455만", "+43만", False), ("가격 인식 지수", "31%", "44%", "+13%p", False)]
ry0, rh_ = 2.42, 0.5
for k, (nm, b, a, d, down) in enumerate(BA):
    y = ry0 + k * rh_
    for px, val, st in ((bxl, b, S("semi", 16, DD)), (bxa, a, S("bold", 16, RED))):
        text(s, px + 0.3, y, 2.4, rh_, P(nm, S("reg", 12, INK)), anchor="m")
        text(s, px + pw_ - 2.0, y, 1.7, rh_, P(val, st, a="r"), anchor="m")
        if k < len(BA) - 1:
            line(s, px + 0.3, y + rh_, px + pw_ - 0.3, y + rh_, DL, 0.5)
    tri(s, CX - 0.36, y + rh_ / 2, 0.13, RED, down=down)
    text(s, CX - 0.24, y, 0.9, rh_, P(d, S("semi", 11, INK)), anchor="m")
box(s, CX - 4.45, 5.82, 8.9, 0.66, fill=SUR)
text(s, CX - 4.45, 5.82, 8.9, 0.66, P([("+934억 원", S("black", 24, RED, spc=-0.6)),
                                       ("     영업이익 756억 → 1,690억 원 (2.2×) — 여섯 지표의 동반 개선이 만든 결과", S("reg", 12, INK))], a="c"),
     anchor="m", check=False)

divider(1, "네 개 레버가 모두 목표를 넘었다", "구매 720 · 물류 410 · 매장 380 · 본사 230억 원  ·  12개 이니셔티브 중 10개 완료",
        "[03 간지 · 잉크 스테이지] 두 번째 계단이 켜진 변주입니다. 헤드라인·부제만 바꾸고, 계단 라벨과 수치는 목차와 맞추세요. "
        "섹션이 3개뿐이면 계단을 3개로 다시 나누세요(폭 = 11.0in ÷ 섹션 수).")

# ════════════════════════════════════════════════════════════════════
# 09 레버별 목표 대비 실적 — 네이티브 가로 막대
# ════════════════════════════════════════════════════════════════════
s = body("네 레버 모두 목표를 넘겼고, 초과분 240억 원의 절반은 구매 레버에서 나왔다", 1,
         "주: 2026년 3분기 run-rate 기준, 단위 억 원. 초과분 = 실적 − 목표\n출처: 누리온리테일 PMO 이니셔티브 트래커(가상)",
         "[02 본문 · 중앙축 타이틀 — 목표 대비 실적 막대] 네이티브 묶은 가로 막대(목표 연회색·실적 진회색)이며 결론이 걸린 막대 1개만 레드입니다. "
         "레버 이름·달성률·초과분은 막대 중심 y에 맞춘 도형이므로 레버 수가 바뀌면 bar_geom(horizontal=True)로 다시 배치하세요.")
fx, fy, fw, fh = 3.2, 2.05, 6.8, 3.7
PL = (0.0, 0.0, 0.86, 1.0)
cd = CategoryChartData()
cd.categories = [n for n, _, _ in LEV]
cd.add_series("목표", [t for _, t, _ in LEV], number_format="#,##0")
cd.add_series("실적", [a for _, _, a in LEV], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 10, DD, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 800, 0
axis_style(ch.category_axis, DD, 10, line=MUT)
ch.category_axis.reverse_order = True
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 0
fill_of(pl.series[0].format, DL)
fill_of(pl.series[1].format, DD)
fill_of(pl.series[1].points[0].format, RED)
for j, ser in enumerate(pl.series):
    dl = ser.data_labels
    dl.show_value = True
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format, dl.number_format_is_linked = "#,##0", False
    dl.font.size = Pt(10 if j == 0 else 11)
    dl.font.bold = j == 1
    dl.font.color.rgb = rgb(MUT if j == 0 else INK)
chart_fonts(ch)
cyc, bh, vx, _ = bar_geom(fx, fy, fw, fh, PL, 4, 70, 800, horizontal=True)
text(s, 0.9, 1.72, 2.1, 0.2, P("레버", T_LBL, a="r"), check=False)
box(s, fx, 1.78, 0.11, 0.11, fill=DL)
text(s, fx + 0.17, 1.72, 0.6, 0.22, P("목표", S("reg", 9, DD)), check=False)
box(s, fx + 0.8, 1.78, 0.11, 0.11, fill=DD)
text(s, fx + 0.97, 1.72, 0.6, 0.22, P("실적", S("reg", 9, DD)), check=False)
ctext(s, 10.7, 1.72, 1.0, 0.2, P("달성률", T_LBL, a="c"), check=False)
ctext(s, 11.85, 1.72, 1.2, 0.2, P("초과분", T_LBL, a="c"), check=False)
line(s, 0.9, 1.98, 12.45, 1.98, INK, 0.75)
for i, (nm, tg, ac) in enumerate(LEV):
    yc = cyc(i)
    text(s, 0.9, yc - 0.32, 2.15, 0.64, [P(nm, S("semi", 13, INK), a="r"),
                                         P(f"목표 {tg:,} · 이니셔티브 3개", S("reg", 8.5, MUT), a="r")], anchor="m")
    ctext(s, 10.7, yc - 0.2, 1.0, 0.4, P(f"{round(ac / tg * 100)}%", S("semi", 16, INK), a="c"), anchor="m")
    tri(s, 11.45, yc, 0.12, RED)
    text(s, 11.58, yc - 0.2, 0.9, 0.4, P(f"+{ac - tg}억", S("semi", 12, INK)), anchor="m", check=False)
    if i:
        line(s, 0.9, yc - (cyc(1) - cyc(0)) / 2, 12.45, yc - (cyc(1) - cyc(0)) / 2, HAIR, 0.5)
line(s, 0.9, 5.88, 12.45, 5.88, INK, 0.75)
text(s, 0.9, 5.95, 2.15, 0.45, P("합계", S("bold", 13, INK), a="r"), anchor="m")
text(s, fx, 5.95, 5.5, 0.45, P([("목표 1,500억  →  실적 ", S("reg", 12, DD)), ("1,740억 원", S("bold", 12, INK))]), anchor="m")
ctext(s, 10.7, 5.95, 1.0, 0.45, P("116%", S("bold", 16, INK), a="c"), anchor="m")
tri(s, 11.45, 6.175, 0.12, RED)
text(s, 11.58, 5.95, 0.9, 0.45, P("+240억", S("bold", 12, INK)), anchor="m", check=False)

# ════════════════════════════════════════════════════════════════════
# 10 드라이버 트리 — 1,740 = 4 레버 × 3 이니셔티브
# ════════════════════════════════════════════════════════════════════
s = body("1,740억 원의 45%는 상위 이니셔티브 세 개에서 나왔다", 1,
         "주: 2026년 3분기 run-rate 기준, 단위 억 원. 막대 길이 = 이니셔티브 절감액(최대 310억 = 칼럼 폭)\n출처: 누리온리테일 PMO 이니셔티브 트래커(가상)",
         "[02 본문 · 중앙축 타이틀 — 드라이버 트리] 루트 결과(레드) → 레버 4칸 → 이니셔티브 3행의 중앙 대칭 트리입니다. "
         "합계가 맞아야 합니다(레버 = 이니셔티브 합, 루트 = 레버 합). 상위 3개 이니셔티브만 진회색 막대, 나머지는 연회색입니다.")
ctext(s, CX, 1.66, 5.0, 0.72, P([("1,740", S("black", 40, RED, spc=-1.2)), (" 억 원", S("semi", 14, INK))], a="c"), check=False)
ctext(s, CX, 2.36, 6.0, 0.2, P("연간 절감 run-rate  ·  목표 1,500억 원 대비 116%", S("reg", 9, MUT), a="c"))
colw_, cgap = 2.75, 0.2
xs0 = [CX - (4 * colw_ + 3 * cgap) / 2 + k * (colw_ + cgap) for k in range(4)]
ccs = [x + colw_ / 2 for x in xs0]
line(s, CX, 2.62, CX, 2.8, DD, 0.75)
line(s, ccs[0], 2.8, ccs[3], 2.8, DD, 0.75)
TOP3 = sorted([v for g in INIT for _, v in g], reverse=True)[:3]
assert sum(TOP3) == 780 and round(780 / 1740 * 100) == 45
for k, (nm, tg, ac) in enumerate(LEV):
    x = xs0[k]
    line(s, ccs[k], 2.8, ccs[k], 2.96, DD, 0.75)
    ctext(s, ccs[k], 3.0, colw_, 0.24, P(nm, S("semi", 12, INK), a="c"))
    ctext(s, ccs[k], 3.22, colw_, 0.52, P([(f"{ac:,}", S("bold", 28, INK, spc=-0.6)), (" 억", S("reg", 11, DD))], a="c"), check=False)
    ctext(s, ccs[k], 3.74, colw_, 0.2, P(f"목표 {tg:,}  ·  달성 {round(ac / tg * 100)}%", S("reg", 9, MUT), a="c"))
    line(s, x, 4.02, x + colw_, 4.02, INK, 0.75)
    for r, (inm, v) in enumerate(INIT[k]):
        y = 4.1 + r * 0.6
        text(s, x, y + 0.04, 2.05, 0.26, P(inm, S("reg", 10, INK)))
        text(s, x + 2.0, y + 0.02, 0.75, 0.28, P(f"{v}", S("semi", 12, INK), a="r"))
        box(s, x, y + 0.38, colw_ * v / 310, 0.07, fill=DD if v in TOP3 else DL)
        if r < 2:
            line(s, x, y + 0.56, x + colw_, y + 0.56, HAIR, 0.5)
box(s, CX - 3.3, 6.27, 0.3, 0.07, fill=DD)
text(s, CX - 2.9, 6.12, 7.0, 0.36, P([("상위 3개  ", S("semi", 10.5, INK)),
                                      ("공급사 통합 입찰 310 + PB 확대 260 + 인력 스케줄링 210 = ", S("reg", 10.5, DD)),
                                      ("780억 원 (45%)", S("bold", 10.5, INK))]), anchor="m", check=False)

# ════════════════════════════════════════════════════════════════════
# 11 run-rate 추이 — 네이티브 라인
# ════════════════════════════════════════════════════════════════════
s = body("run-rate는 2026년 2분기에 목표 1,500억 원을 넘었다 — 계획보다 두 분기 빠르다", 1,
         "주: 분기말 연환산 run-rate, 단위 억 원. 계획 = 2025년 1월 이사회 승인 경로\n출처: 누리온리테일 PMO(가상)",
         "[02 본문 · 중앙축 타이틀 — 추이 라인] 네이티브 꺾은선 2계열(실적 잉크 2pt, 계획 회색 점선)입니다. 결과 시점 1곳에만 레드 ▲ 마커와 큰 레드 값을 답니다. "
         "목표 점선·값 라벨은 bar_geom 좌표의 도형이므로 데이터가 바뀌면 함께 옮기세요.")
fx, fy, fw, fh = ML, 1.85, 9.25, 4.75
PL = (0.02, 0.12, 0.95, 0.76)
QQ = Q + ["26 Q4"]
cd = CategoryChartData()
cd.categories = QQ
cd.add_series("계획", PLAN, number_format="#,##0")
cd.add_series("실적", RR + [None], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 10, DD, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 2000, 0
axis_style(ch.category_axis, DD, 10, line=MUT)
pl = ch.plots[0]
for j, ser in enumerate(pl.series):
    ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
    ser.format.line.color.rgb = rgb(DL if j == 0 else INK)
    ser.format.line.width = Pt(1.75 if j == 0 else 2.25)
    if j == 0:
        ser.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
pt = pl.series[1].points[6]
pt.marker.style = XL_MARKER_STYLE.TRIANGLE
pt.marker.size = 14
pt.marker.format.fill.solid()
pt.marker.format.fill.fore_color.rgb = rgb(RED)
pt.marker.format.line.fill.background()
chart_fonts(ch)
cc, cwid, vy, (PX, PY, PW, PH) = bar_geom(fx, fy, fw, fh, PL, 8, 0, 2000)
line(s, PX, vy(1500), PX + PW, vy(1500), INK, 0.75, dash="dash")
text(s, PX + PW - 1.6, vy(1500) - 0.24, 1.6, 0.2, P("목표 1,500", S("semi", 8.5, INK), a="r"), check=False)
for i in range(6):
    lab = f"{RR[i]:,}" + ("  목표 돌파" if i == 5 else "")
    st = S("semi", 9, INK) if i == 5 else S("reg", 9, DD)
    ctext(s, cc(i) - (0.35 if i == 5 else 0), vy(RR[i]) - 0.3, 1.6, 0.2, P(lab, st, a="c"), check=False)
text(s, cc(6) - 1.95, vy(1740) - 0.42, 1.75, 0.5, P("1,740", S("black", 28, RED, spc=-0.8), a="r"), check=False)
ctext(s, cc(3), vy(PLAN[3]) + 0.14, 1.4, 0.2, P("계획", S("semi", 9, MUT), a="c"), check=False)
text(s, PX, 1.86, 3.0, 0.2, P("분기말 연환산 run-rate, 억 원", S("reg", 9, MUT)), check=False)
RP = [("목표 돌파", "26 Q2", "계획(26 Q4)보다 2분기 빠름"), ("분기 평균 증가", "+270억", "25 Q1 120억 → 26 Q3 1,740억, 6분기"),
      ("계획 대비", "+340억", "26 Q3 계획 1,400억 대비 실적")]
assert (1740 - 120) / 6 == 270 and 1740 - PLAN[6] == 340
for k, (lab, fig, cap) in enumerate(RP):
    y = 2.0 + k * 1.45
    text(s, 10.25, y, 2.4, 0.2, P(lab, T_LBL), check=False)
    text(s, 10.25, y + 0.24, 2.4, 0.55, P(fig, S("bold", 28, INK, spc=-0.8)), check=False)
    text(s, 10.25, y + 0.8, 2.4, 0.4, P(cap, S("reg", 9, DD), ls=1.2))
    if k < 2:
        line(s, 10.25, y + 1.3, MR, y + 1.3, DL, 0.5)

divider(2, "절감액의 30%를 가격에 돌려줬다", "가격 재투자 520억 원  →  멤버십 활성 고객 +43만 명 · 매출 +2.6%",
        "[03 간지 · 잉크 스테이지] 세 번째 계단 변주입니다. 간지 헤드라인은 섹션의 결론을 결과 문장으로 씁니다. "
        "계단 위 회색 수치는 다른 섹션의 대표 결과이며, 현재 섹션 수치만 흰색으로 커집니다.")

# ════════════════════════════════════════════════════════════════════
# 13 절감액의 쓰임 — 네이티브 도넛(3조각)
# ════════════════════════════════════════════════════════════════════
s = body("절감액 1,740억 원 중 이익으로 남긴 것은 47%이고, 30%는 가격으로 돌려줬다", 2,
         "주: 2026년 3분기 run-rate 기준. 이익 개선 820억 원 + 매출 성장 효과 114억 원 = 영업이익 증가 934억 원\n출처: 누리온리테일 재무팀 관리회계(가상)",
         "[02 본문 · 중앙축 타이틀 — 단일 도넛] 조각은 3개 이하, 결론 조각 1개만 레드입니다. 범례 대신 꺾인 지시선과 직접 라벨을 씁니다. "
         "데이터를 바꾸면 조각 중앙 각도(12시 기준 시계 방향)에 맞춰 지시선 끝점을 다시 계산하세요.")
DN = [("이익 개선", 820, DD), ("가격 재투자", 520, RED), ("비용 인플레이션 상쇄", 400, DL)]
assert sum(v for _, v, _ in DN) == 1740 and [round(v / 1740 * 100) for _, v, _ in DN] == [47, 30, 23]
dsz, dcy = 4.1, 4.08
cd = CategoryChartData()
cd.categories = [n for n, _, _ in DN]
cd.add_series("절감액 쓰임", [v for _, v, _ in DN], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(CX - dsz / 2), E(dcy - dsz / 2), E(dsz), E(dsz), cd).chart
chart_base(ch, 10, DD, plot_layout=(0.0, 0.0, 1.0, 1.0))
ser = ch.plots[0].series[0]
for i, (_, _, c) in enumerate(DN):
    fill_of(ser.points[i].format, c, line=WHT, lw=2.0)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "66")
chart_fonts(ch)
ctext(s, CX, dcy - 0.42, 2.4, 0.6, P("1,740", S("black", 36, INK, spc=-1), a="c"), check=False)
ctext(s, CX, dcy + 0.16, 2.4, 0.22, P("억 원  ·  연간 절감", S("reg", 10, MUT), a="c"), check=False)
import math
R_ = dsz / 2 + 0.04
cum = 0
LBL = [("47%", "이익 개선 820억 원", "영업이익 증가 934억 원 중 절감 기여분", INK),
       ("30%", "가격 재투자 520억 원", "신선·생필품 1,200개 품목 가격 인하", RED),
       ("23%", "비용 인플레이션 상쇄 400억 원", "임금 +4.8% · 임차료 +3.1% 흡수", DD)]
for k, (_, v, _) in enumerate(DN):
    mid = (cum + v / 2) / 1740 * 2 * math.pi
    cum += v
    px, py = CX + R_ * math.sin(mid), dcy - R_ * math.cos(mid)
    right = math.sin(mid) > 0
    ex = px + 0.45 if right else px - 0.45
    line(s, px, py, ex, py, MUT, 0.75)
    big, l1, l2, col = LBL[k]
    if right:
        text(s, ex + 0.1, py - 0.3, 3.2, 1.2, [P(big, S("bold", 30, col, spc=-0.8)), P(l1, S("semi", 12, INK)), P(l2, S("reg", 9, DD))],
             check=False)
    else:
        text(s, ex - 3.3, py - 0.3, 3.2, 1.2, [P(big, S("bold", 30, col, spc=-0.8), a="r"), P(l1, S("semi", 12, INK), a="r"),
                                               P(l2, S("reg", 9, DD), a="r")], check=False)

# ════════════════════════════════════════════════════════════════════
# 14 한 문장 임팩트
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_HERO, notes="[04 메트릭 히어로 — 한 문장] 덱에서 가장 기억돼야 할 관찰 한 문장(60pt, 2줄)과 그것을 입증하는 두 수치만 둡니다. "
            "문장에는 숫자를 넣지 않고, 증거 수치는 중심선 좌우 대칭으로 배치합니다. 레드는 결론 쪽 수치 하나에만 씁니다.")
sec_label(s, 2)
ctext(s, CX, 1.42, 6.0, 0.22, P("FIELD EVIDENCE   ·   2026 Q3", S("semi", 9, MUT, spc=2.4), a="c"), check=False)
tri(s, CX, 1.86, 0.2, RED)
ctext(s, CX, 2.1, 12.0, 2.3, P("가격을 내린 매장에서\n고객이 먼저 돌아왔다.", S("bold", 62, INK, spc=-3), a="c", ls=1.05))
line(s, CX - 0.8, 4.62, CX + 0.8, 4.62, DL, 0.75)
ctext(s, CX, 4.74, 8.0, 0.24, P("— 점포운영본부장, 2026년 10월 PMO 리뷰", S("reg", 11, DD), a="c"))
for sgn, fig, cap, col in ((-1, TS, "가격 재투자 상위 20% 매장 36곳  ·  동일점 매출", RED),
                           (1, RS, "나머지 146곳  ·  동일점 매출", DD)):
    cxk = CX + sgn * 2.1
    ctext(s, cxk, 5.38, 3.8, 0.55, P(fig, S("bold", 30, col, spc=-0.8), a="c"), check=False)
    ctext(s, cxk, 5.94, 3.8, 0.22, P(cap, S("reg", 9.5, DD), a="c"))
line(s, CX, 5.45, CX, 6.12, DL, 0.75)
source(s, f"주: 동일점 매출 = 2026년 1~9월 누적 YoY. 상위 20% = 매출 대비 가격 재투자율 기준 상위 36곳(평균 {t_x:.2f}%), 전사 평균 재투자율 1.21%\n출처: 누리온리테일 점포운영본부, PMO(가상)")

# ════════════════════════════════════════════════════════════════════
# 15 매장 산점도 — 네이티브 XY
# ════════════════════════════════════════════════════════════════════
s = body(f"가격 재투자율이 1%p 높은 매장은 동일점 매출이 {SLOPE:.1f}%p 더 올랐다", 2,
         f"주: 매장 182곳, 재투자율 = 2026년 1~9월 가격 인하액 ÷ 매출. 동일점 매출 = 누적 YoY. 회귀선 = 최소제곱 직선(R² {R2:.2f})\n출처: 누리온리테일 점포운영본부, 재무팀(가상)",
         "[02 본문 · 중앙축 타이틀 — 산점도] 네이티브 XY 분산형 2계열(나머지 회색, 강조 집단 레드)입니다. 회귀선은 도형이며 축 범위(x 0~2.5, y −4~10)에 맞춰 좌표를 계산합니다. "
         "데이터를 바꾸면 기울기·집단 평균 텍스트와 회귀선 끝점을 함께 다시 계산하세요.")
fx, fy, fw, fh = ML, 1.95, 8.7, 4.55
PL = (0.07, 0.03, 0.9, 0.85)
XMIN, XMAX, YMIN, YMAX = 0.0, 2.5, -4.0, 10.0
xd = XyChartData()
s1 = xd.add_series("나머지 146곳")
for i in REST:
    s1.add_data_point(xs[i], ys[i])
s2 = xd.add_series("상위 20% 36곳")
for i in sorted(TOP):
    s2.add_data_point(xs[i], ys[i])
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(fx), E(fy), E(fw), E(fh), xd).chart
chart_base(ch, 9, DD, plot_layout=PL)
for ax, lo_, hi_, mu, nf in ((ch.category_axis, XMIN, XMAX, 0.5, "0.0"), (ch.value_axis, YMIN, YMAX, 2, "0")):
    axis_style(ax, MUT, 9, line=MUT)
    ax.minimum_scale, ax.maximum_scale, ax.major_unit = lo_, hi_, mu
    ax.tick_labels.number_format, ax.tick_labels.number_format_is_linked = nf, False
for j, ser in enumerate(ch.plots[0].series):
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 6 if j else 5
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = rgb(RED if j else DD)
    ser.marker.format.line.fill.background()
    ser.format.line.fill.background()
chart_fonts(ch)
PX, PY, PW, PH = fx + PL[0] * fw, fy + PL[1] * fh, PL[2] * fw, PL[3] * fh
gx = lambda v: PX + (v - XMIN) / (XMAX - XMIN) * PW
gy = lambda v: PY + PH * (1 - (v - YMIN) / (YMAX - YMIN))
line(s, PX, gy(0), PX + PW, gy(0), DL, 0.5)
xa_, xb_ = min(xs), max(xs)
line(s, gx(xa_), gy(ICPT + SLOPE * xa_), gx(xb_), gy(ICPT + SLOPE * xb_), INK, 1.25)
text(s, gx(xb_) - 2.2, gy(ICPT + SLOPE * xb_) - 0.62, 2.0, 0.2, P(f"회귀선  y = {ICPT:.1f} + {SLOPE:.1f}x", S("semi", 8.5, INK), a="r"),
     check=False)
text(s, PX, fy - 0.14, 3.2, 0.2, P("동일점 매출 성장률, %", S("reg", 9, MUT)), check=False)
ctext(s, PX + PW / 2, fy + fh + 0.02, 4.0, 0.2, P("가격 재투자율 (매출 대비, %)", S("reg", 9, MUT), a="c"), check=False)
rx = 9.75
text(s, rx, 2.0, 2.9, 0.2, P("회귀 기울기", T_LBL), check=False)
text(s, rx, 2.22, 2.9, 0.75, P(SL, S("black", 40, RED, spc=-1.2)), check=False)
text(s, rx, 2.98, 2.9, 0.4, P(f"재투자율 1%p당 동일점 매출 상승폭 · n=182 · R² {R2:.2f}", S("reg", 9, DD), ls=1.2))
line(s, rx, 3.55, MR, 3.55, DL, 0.5)
for k, (lab, fig, cap, col) in enumerate(((f"상위 20%  ·  36곳", TS, f"평균 재투자율 {t_x:.2f}%", RED),
                                          ("나머지  ·  146곳", RS, f"평균 재투자율 {r_x:.2f}%", DD))):
    y = 3.72 + k * 1.3
    box(s, rx, y + 0.05, 0.1, 0.1, fill=col, shape="oval")
    text(s, rx + 0.18, y, 2.7, 0.2, P(lab, T_LBL), check=False)
    text(s, rx, y + 0.24, 2.9, 0.55, P(fig, S("bold", 28, INK, spc=-0.8)), check=False)
    text(s, rx, y + 0.8, 2.9, 0.22, P(cap, S("reg", 9, DD)))
    if k == 0:
        line(s, rx, y + 1.17, MR, y + 1.17, DL, 0.5)

divider(3, "2027년 말 run-rate 2,300억 원을 겨눈다", "Phase 2 이니셔티브 10개 · 추가 절감 560억 원 · 구조적 절감 비중 87% 유지",
        "[03 간지 · 잉크 스테이지] 마지막 계단 변주입니다. 앞 계단이 모두 회색 해치로 채워져 진행 상황이 드러납니다. "
        "헤드라인은 다음 단계의 목표 수치를 담은 문장으로 씁니다.")

# ════════════════════════════════════════════════════════════════════
# 17 2×2 우선순위 매트릭스
# ════════════════════════════════════════════════════════════════════
s = body("쉽고 효과 큰 과제 3개가 Phase 2 추가 절감액 560억 원의 57%다", 3,
         "주: 효과 = 2027년 말 연간 run-rate 추정, 단위 억 원. 실행 용이성 = PMO 평가(투자·기간·조직 변화 0~10점)\n출처: 누리온리테일 PMO Phase 2 후보 평가(가상)",
         "[02 본문 · 중앙축 타이틀 — 2×2 매트릭스] 0.75pt 십자축과 같은 크기 점만 씁니다. 목표 사분면의 점만 레드입니다. "
         "점 좌표 = 용이성(0~10) × 효과(0~140억). 오른쪽 사분면 합계는 점 데이터와 맞아야 합니다.")
MX0, MX1, MY0, MY1 = 1.55, 8.55, 1.95, 6.25
mxp = lambda e: MX0 + e / 10 * (MX1 - MX0)
myp = lambda v: MY1 - v / 140 * (MY1 - MY0)
PH2 = [("자동 발주 확대", 7.5, 120, "r"), ("PB 2단계 26→32%", 6.2, 110, "r"), ("신선 폐기 감축", 8.0, 90, "r"),
       ("DC 자동화", 2.2, 80, "r"), ("매장 포맷 재편", 1.5, 60, "r"), ("에너지 2단계", 8.6, 35, "l"),
       ("간접구매 2단계", 7.0, 25, "r"), ("판촉 효율화", 3.6, 20, "r"), ("점포 인력 공유", 2.4, 15, "l"),
       ("반품 물류 통합", 5.8, 5, "r")]
assert sum(v for _, _, v, _ in PH2) == 560
line(s, mxp(5), MY0, mxp(5), MY1, INK, 0.75)
line(s, MX0, myp(70), MX1, myp(70), INK, 0.75)
text(s, MX0, myp(70) + 0.05, 2.0, 0.2, P("← 실행 어려움", S("reg", 8.5, MUT)), check=False)
text(s, MX1 - 2.0, myp(70) + 0.05, 2.0, 0.2, P("실행 쉬움 →", S("reg", 8.5, MUT), a="r"), check=False)
text(s, mxp(5) + 0.08, MY0 - 0.02, 2.0, 0.2, P("↑ 연간 효과 큼", S("reg", 8.5, MUT)), check=False)
text(s, mxp(5) - 2.08, MY1 - 0.2, 2.0, 0.2, P("효과 작음", S("reg", 8.5, MUT), a="r"), check=False)
QL = [("지금 실행", MX1, MY0 + 0.25, "r", INK), ("구조 과제", MX0, MY0 + 0.25, "l", DD),
      ("빠른 정리", MX1, MY1 - 0.3, "r", DD), ("장기 검토", MX0, MY1 - 0.3, "l", DD)]
for nm, x, y, a, col in QL:
    text(s, x - (2.0 if a == "r" else 0), y, 2.0, 0.24, P(nm, S("bold", 11, col), a=a), check=False)
for nm, e, v, side in PH2:
    hot = e > 5 and v > 70
    x, y = mxp(e), myp(v)
    box(s, x - 0.085, y - 0.085, 0.17, 0.17, fill=RED if hot else DD, shape="oval")
    runs = [(nm, S("semi" if hot else "reg", 9, INK)), (f"  {v}", S("semi", 9, RED if hot else DD))]
    if side == "r":
        text(s, x + 0.14, y - 0.11, 2.0, 0.22, P(runs), wrap=False, check=False)
    else:
        text(s, x - 2.14, y - 0.11, 2.0, 0.22, P(runs, a="r"), wrap=False, check=False)
QS = [("지금 실행", 3, 320, RED), ("구조 과제", 1, 80, INK), ("빠른 정리", 3, 65, INK), ("장기 검토", 3, 95, INK)]
assert sum(v for _, _, v, _ in QS) == 560
qx = 9.35
text(s, qx, 1.95, 3.3, 0.2, P("사분면별 합계", T_LBL), check=False)
line(s, qx, 2.22, MR, 2.22, INK, 0.75)
for k, (nm, n, v, col) in enumerate(QS):
    y = 2.3 + k * 0.86
    text(s, qx, y + 0.08, 1.6, 0.24, P(nm, S("semi", 11, INK)))
    text(s, qx, y + 0.34, 1.6, 0.2, P(f"이니셔티브 {n}건", S("reg", 8.5, MUT)))
    text(s, qx + 1.5, y + 0.04, 1.4, 0.55, P([(f"{v}", S("bold", 24, col, spc=-0.6)), ("억", S("reg", 10, DD))], a="r"), check=False)
    text(s, MR - 0.55, y + 0.16, 0.55, 0.3, P(f"{round(v / 560 * 100)}%", S("semi", 11, DD), a="r"))
    line(s, qx, y + 0.8, MR, y + 0.8, DL, 0.5)
text(s, qx, 5.8, 3.3, 0.3, P([("합계  ", S("semi", 11, INK)), ("10건 · 560억 원", S("bold", 11, INK))]), check=False)

# ════════════════════════════════════════════════════════════════════
# 18 Phase 2 로드맵 타임라인
# ════════════════════════════════════════════════════════════════════
s = body("2027년 말 run-rate 2,300억 원 — 다섯 분기 동안 560억 원을 더한다", 3,
         "주: 각 시점 = 분기말 연환산 run-rate 추정, 단위 억 원. 빠른 실행 3건 320억 + 구조 과제 7건 240억 = 560억\n출처: 누리온리테일 PMO Phase 2 계획(가상)",
         "[02 본문 · 중앙축 타이틀 — 타임라인] 0.75pt 수평 축, 무채색 마일스톤 점, 결과 시점만 레드 점 + 거대 수치입니다. "
         "위쪽 두 줄은 추진 묶음 기간 막대이고, 축 위 +수치는 분기 증분입니다(증분 합 = 목표 − 현재).")
TL = [("2026 Q3", "Phase 1 종료\nrun-rate 확정", 1740), ("2026 Q4", "Phase 2 착수\n에너지·간접구매 2단계", 1800),
      ("2027 Q1", "자동 발주\n전 점포 확대", 1950), ("2027 Q2", "PB 2단계 출시\n비중 26→32%", 2080),
      ("2027 Q3", "신선 폐기 감축\nDC 자동화 1차", 2200), ("2027 Q4", "포맷 재편 시범\n잔여 과제 완료", 2300)]
assert TL[-1][2] - TL[0][2] == 560
ax_y, px0, px1 = 4.5, 1.5, 11.6
pxs = [px0 + k * (px1 - px0) / 5 for k in range(6)]
line(s, 0.9, ax_y, 12.35, ax_y, MUT, 0.75)
box(s, pxs[1], 2.42, pxs[3] - pxs[1], 0.1, fill=DD)
text(s, pxs[1], 2.12, 4.5, 0.26, P([("빠른 실행 3건", S("semi", 10, INK)), ("   320억 원 · 26 Q4–27 Q2", S("reg", 9, DD))]), check=False)
box(s, pxs[2], 3.02, pxs[5] - pxs[2], 0.1, fill=DL)
text(s, pxs[2], 2.72, 5.0, 0.26, P([("구조 과제 7건", S("semi", 10, INK)), ("   240억 원 · 27 Q1–27 Q4", S("reg", 9, DD))]), check=False)
for k, (q, desc, v) in enumerate(TL):
    x = pxs[k]
    if k == 5:
        box(s, x - 0.12, ax_y - 0.12, 0.24, 0.24, fill=RED, shape="oval")
        text(s, x - 2.6, 3.28, 2.6 + (MR - x), 0.95, P([("2,300", S("black", 48, RED, spc=-1.5)), ("억", S("bold", 16, RED))], a="r"),
             anchor="b", check=False)
    elif k == 0:
        box(s, x - 0.09, ax_y - 0.09, 0.18, 0.18, fill=WHT, line=INK, lw=1.5, shape="oval")
        ctext(s, x, 3.62, 1.6, 0.2, P("현재", S("semi", 8.5, MUT), a="c"), check=False)
        ctext(s, x, 3.82, 1.6, 0.36, P(f"{v:,}", S("bold", 18, INK), a="c"), check=False)
    else:
        box(s, x - 0.07, ax_y - 0.07, 0.14, 0.14, fill=DD, shape="oval")
        ctext(s, x, 3.82, 1.6, 0.36, P(f"{v:,}", S("semi", 16, INK), a="c"), check=False)
    if k:
        mx_ = (pxs[k - 1] + x) / 2
        ctext(s, mx_, ax_y - 0.3, 1.0, 0.2, P(f"+{v - TL[k - 1][2]}", S("semi", 9, DD), a="c"), check=False)
    ctext(s, x, 4.72, 1.9, 0.26, P(q, S("bold" if k == 5 else "semi", 11, RED if k == 5 else INK), a="c"))
    ctext(s, x, 5.02, 1.9, 0.5, P(desc, S("reg", 9.5, DD), a="c", ls=1.2))
box(s, CX - 4.45, 5.85, 8.9, 0.6, fill=SUR)
text(s, CX - 4.45, 5.85, 8.9, 0.6, P([("2,300억 원", S("bold", 13, INK)), (" = 현재 1,740억 원 + Phase 2 560억 원 (빠른 실행 320 + 구조 과제 240)", S("reg", 12, DD))],
                                     a="c"), anchor="m", check=False)

# ════════════════════════════════════════════════════════════════════
# 19 절감 지속성 점검 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("1,740억 원 중 1,520억 원(87%)은 구조적 절감이라 되돌아가지 않는다", 3,
         "주: 구조적 절감 = 계약·설비·조직 변경으로 고정된 금액. 되돌림 위험 = 재협상·준수율 하락 시 사라질 수 있는 금액. 단위 억 원\n출처: 누리온리테일 PMO 지속성 리뷰(2026년 10월, 가상)",
         "[02 본문 · 중앙축 타이틀 — 지속성 표] 레버별 run-rate를 구조적 절감과 되돌림 위험으로 나눈 표입니다. 비중 열의 막대는 셀 좌표에 얹은 도형이며 "
         "강조 셀은 합계의 구조적 절감 1곳(레드)뿐입니다. 행 합계를 반드시 검산하세요.")
SU = [("구매·상품원가", 720, 640, 80, "판촉비 재협상분 80억 원은 2027년 공급사 계약 갱신 때 다시 협상"),
      ("물류·재고", 410, 400, 10, "DC 통합은 되돌릴 수 없음 · 재고일수는 성수기 관리 대상"),
      ("매장 운영", 380, 300, 80, "스케줄링 준수율 하락 위험 — 점포장 KPI에 반영"),
      ("본사 간접비", 230, 180, 50, "조직 재팽창 방지 — 본사 정원 상한제 도입")]
assert sum(r[1] for r in SU) == 1740 and sum(r[2] for r in SU) == 1520 and sum(r[3] for r in SU) == 220
cw = [2.25, 1.35, 1.45, 1.45, 2.2, 2.9]
tx0 = CX - sum(cw) / 2
tb = Table(s, tx0, 1.95, cw, [0.46] + [0.64] * 4 + [0.6])
for c, hname in enumerate(["레버", "run-rate", "구조적 절감", "되돌림 위험", "구조적 비중", "위험과 대응"]):
    tb.cell(0, c, P(hname, S("semi", 9, DD, spc=0.4), a="r" if c in (1, 2, 3) else "l"), anchor="b", mb=0.08,
            ml=0.1 if c in (0, 4, 5) else 0.06)
    tb.border(0, c, "B", INK, 0.75)
rows_ = SU + [("합계", 1740, 1520, 220, "")]
for r, (nm, a, st_, rk, note) in enumerate(rows_, start=1):
    tot = r == 5
    tb.cell(r, 0, P(nm, S("bold" if tot else "semi", 12, INK)), ml=0.1)
    tb.cell(r, 1, P(f"{a:,}", S("bold" if tot else "reg", 12, INK), a="r"))
    tb.cell(r, 2, P(f"{st_:,}", S("bold", 14, RED) if tot else S("semi", 12, INK), a="r"))
    tb.cell(r, 3, P(f"{rk:,}", S("bold" if tot else "reg", 12, DD), a="r"))
    tb.cell(r, 4, P(f"{round(st_ / a * 100)}%", S("bold" if tot else "semi", 11, INK), a="r"), mr=0.1)
    tb.cell(r, 5, P(note, S("reg", 9, DD), ls=1.2), ml=0.15)
    for c in range(6):
        tb.border(r, c, "B", INK if tot else DL, 0.75 if tot else 0.5)
        if tot:
            tb.border(r, c, "T", INK, 0.75)
tb.finalize()
for r, (nm, a, st_, rk, note) in enumerate(rows_, start=1):
    x, y, w_, h_ = tb.cell_xy(r, 4)
    bw_ = 1.4
    box(s, x + 0.1, y + h_ / 2 - 0.04, bw_, 0.08, fill=HAIR)
    box(s, x + 0.1, y + h_ / 2 - 0.04, bw_ * st_ / a, 0.08, fill=INK if r == 5 else DD)
box(s, CX - 4.45, 5.82, 8.9, 0.62, fill=SUR)
tri(s, CX - 4.05, 6.13, 0.14, RED, down=True)
text(s, CX - 3.82, 5.82, 8.1, 0.62, P([("되돌림 위험 220억 원", S("bold", 12, INK)),
                                       ("은 분기 PMO 리뷰에서 레버별로 추적하고, 2027년 계약 갱신 전에 재협상안을 확정한다", S("reg", 11.5, DD))]),
     anchor="m", check=False)

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 잉크 스테이지 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DIV, notes="[03 간지 · 잉크 스테이지 — 마무리] 간지 레이아웃에서 플레이스홀더를 지운 마무리 장입니다. 덱의 대표 결과 수치 1개를 260pt 레드로 두고, "
            "아래 리프트 라인은 실적 7분기(실선) + 다음 목표 5분기(점선)로 표지의 계단을 이어 받습니다. 연락처·문서 정보만 바꾸세요.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
ctext(s, CX, 0.6, 8, 0.22, P("PROGRAM LIFT   ·   18개월의 결과", S("semi", 9, DD, spc=2.6), a="c"), check=False)
text(s, ML, 1.0, 12.0, 3.1, P([("2.2", S("black", 250, RED, spc=-10)), ("×", S("black", 170, RED))], a="c", ls=0.8), check=False)
ctext(s, CX, 3.86, 11.0, 0.26, P("영업이익 756억 → 1,690억 원   ·   FY2024 대비 2026년 3분기 run-rate", S("reg", 12, MUT), a="c"))
ctext(s, CX, 4.28, 11.0, 0.42, P("다음 목표는 2027년 말 run-rate 2,300억 원이다.", S("semi", 20, WHT, spc=-0.4), a="c"))
FUT = [1800, 1950, 2080, 2200, 2300]
QF = ["26 Q4", "27 Q1", "27 Q2", "27 Q3", "27 Q4"]
allv, allq = RR + FUT, Q + QF
base, hmax = 6.38, 1.1
tw = (MR - ML) / 12
tops = [base - v / 2300 * hmax for v in allv]
hatch(s, ML, ML + 7 * tw, base, top_fn(ML, tw, tops), 0.07, INK3, 0.5)
hatch(s, ML + 7 * tw, MR, base, top_fn(ML, tw, tops), 0.14, INK2, 0.5)
line(s, ML, base, MR, base, INK3, 0.75)
pa = stair_pts(ML, tw, tops[:7], base)
poly(s, pa, line=WHT, lw=1.25, closed=False)
pf = [(ML + 7 * tw, tops[6])]
for k in range(7, 12):
    pf += [(ML + k * tw, tops[k]), (ML + (k + 1) * tw, tops[k])]
ff = poly(s, pf, line=DD, lw=1.0, closed=False)
ff.line.dash_style = MSO_LINE_DASH_STYLE.DASH
for k in range(12):
    if k in (6, 11):
        lab = S("bold", 10, RED) if k == 6 else S("bold", 10, WHT)
    else:
        lab = S("semi", 7.5, DD)
    text(s, ML + k * tw + 0.04, tops[k] - 0.22, 1.0, 0.2, P(f"{allv[k]:,}", lab), wrap=False, check=False)
    ctext(s, ML + (k + 0.5) * tw, base + 0.05, tw, 0.18, P(allq[k], S("semi", 7, DD, spc=0.4), a="c"), check=False)
tri(s, ML + 7 * tw - 0.16, tops[6] - 0.11, 0.22, RED)
tri(s, MR - 0.16, tops[11] - 0.11, 0.22, None, line_c=WHT)
text(s, ML, 6.92, 8, 0.2, P("누리온리테일 전략기획실 PMO   ·   pmo@nurion-retail.example   ·   문서번호 NR-PMO-2026-11", S("semi", 7.5, DD)),
     wrap=False, check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "results-agenda", "results-scorecard-table", "divider-results", "hero-metric-achievement",
         "value-bridge-waterfall", "before-after-panels", "divider-levers", "lever-target-vs-actual", "driver-tree",
         "runrate-trend-line", "divider-reinvest", "savings-use-donut", "one-line-insight", "store-scatter",
         "divider-next", "priority-matrix-2x2", "roadmap-timeline", "sustainability-table", "closing-poster"]
assert len(NAMES) == len(D.prs.slides)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 6, 7, 16, 20], open(os.path.join(HERE, "_preview.json"), "w"))
if WARN:
    print("\n".join(WARN))
print(f"stats: top {TS} rest {RS} slope {SL} R2 {R2:.2f} tx {t_x:.2f} rx {r_x:.2f}")
