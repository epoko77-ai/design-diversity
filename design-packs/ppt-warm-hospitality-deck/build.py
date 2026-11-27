# -*- coding: utf-8 -*-
"""ppt-warm-hospitality-deck — renewal v5 네이티브 템플릿 (20장).
가상 부티크 리조트 '오르담 남해' 신규 개관 + 공동투자 제안서.
시그니처 모티프: 아치와 해(Arch & Sun) — 둥근 머리 아치 창, 그 안의 해와 바다 줄, 바깥으로 번지는 아치 리플.
실행: python3 build.py  → template.pptx
"""
import os, sys, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────
WHT, SUR, INK, MUT = "FFFFFF", "FBF7F4", "2B2B2E", "79767A"
ACC, TNT, BRD = "F4625F", "FBD9D7", "EDE8E4"
CO2, CO3, CSH = "F79A97", "FDECEB", "D9524F"      # 산호 중간 틴트 / 아주 옅은 틴트 / 셰이드
WG = "B9B4B0"                                       # muted의 밝은 단계

THEME = {
    "name": "Warm Hospitality",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": SUR, "accent1": ACC, "accent2": TNT,
               "accent3": CO2, "accent4": CSH, "accent5": BRD, "accent6": WG,
               "hlink": ACC, "folHlink": MUT},
    "major": "Poppins SemiBold", "minor": "Pretendard",
}

# ── 그리드: 12열, 좌우 0.7in, 거터 0.18in ────────────────────────────
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.18
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 폰트: Poppins(라틴·숫자) + Pretendard(한글 ea) ─────────────────────
def POP(w):
    return face("poppins", w, ea="pretendard")


F2, F3, F4, F5, F6 = POP(200), POP(300), POP(400), POP(500), POP(600)

T_TITLE = S(F6, 25, INK, spc=-0.6)
T_KICK = S(F6, 8.5, ACC, spc=2.4)
T_KICK2 = S("med", 8.5, MUT, spc=0.3)
T_BODY = S("reg", 12, INK)
T_BODYM = S("reg", 10.5, MUT)
T_CAP = S("reg", 9, MUT)
T_SRC = S("reg", 8, MUT)
T_LBL = S(F6, 7.5, MUT, spc=1.6)
T_H3 = S("semi", 12, INK)

D = Deck(THEME)
D.prs.core_properties.title = "Warm Hospitality — 리조트 개관·투자 제안 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_BODY, L_DAY, L_NIGHT, L_FULL = ("01 아치 표지", "02 본문 · 키커 헤드라인", "03 장 간지 · 데이(코랄)",
                                            "04 장 간지 · 나이트(차콜)", "05 풀블리드 · 쇼피스")
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_DAY, 1: L_NIGHT, 6: L_FULL})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ── 로컬 헬퍼 (kit 제안 후보) ─────────────────────────────────────────
def capr(shape):
    """선 끝 둥글게(rounded cap)."""
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is not None:
        ln.set("cap", "rnd")
    return shape


def arch(s, x, y, w, h, fill=None, alpha=None, grad=None, angle=90, line=None, lw=0.75, lalpha=None, rot=0):
    """둥근 머리 아치(round2SameRect, 위 두 모서리 반경 = w/2). h >= w 여야 반원이 된다."""
    sh = s.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, E(x), E(y), E(w), E(h))
    _strip_style(sh)
    sh.adjustments[0] = 0.5
    sh.adjustments[1] = 0.0
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(lw)
        if lalpha is not None:
            line_alpha(sh, lalpha)
    else:
        sh.line.fill.background()
    if grad:
        set_fill(sh, grad=grad, angle=angle)
    elif fill:
        set_fill(sh, fill, alpha=alpha)
    else:
        set_fill(sh)
    if rot:
        sh.rotation = rot
    return sh


def oval(s, cx_, cy_, d, fill=None, alpha=None, line=None, lw=0.75, lalpha=None, grad=None, kind="circle"):
    o = box(s, cx_ - d / 2, cy_ - d / 2, d, d, fill=fill or WHT, line=line, lw=lw, shape="oval")
    if grad:
        set_fill(o, grad=grad, kind=kind)
    elif fill is None:
        set_fill(o)
    elif alpha is not None:
        set_fill(o, fill, alpha=alpha)
    if line and lalpha is not None:
        line_alpha(o, lalpha)
    return o


def ripple(s, x, y, w, bottom, n=3, step=0.21, color=ACC, alphas=(0.55, 0.32, 0.16), lw=0.75):
    """아치 리플: 같은 중심의 아치 외곽선이 바깥으로 번진다."""
    for k in range(1, n + 1):
        o = k * step
        arch(s, x - o, y - o, w + 2 * o, bottom - y + o, line=color, lw=lw, lalpha=alphas[k - 1])


def semi(cx_, cy_, r, n=72):
    return [(cx_ + r * math.cos(math.pi * k / n), cy_ - r * math.sin(math.pi * k / n)) for k in range(n + 1)]


def pill(s, x, y, w, h, fill, alpha=None):
    b = box(s, x, y, w, h, fill=fill, shape="round", adj=[0.5])
    if alpha is not None:
        set_fill(b, fill, alpha=alpha)
    return b


def card(s, x, y, w, h, fill=SUR, r=0.21, **kw):
    return box(s, x, y, w, h, fill=fill, shape="round", adj=[min(0.5, r / min(w, h))], **kw)


def rline(s, x1, y1, x2, y2, color=ACC, w=2.0, **kw):
    return capr(line(s, x1, y1, x2, y2, color, w, **kw))


MOODS = {
    "day": dict(sky=[(0, ACC), (0.55, CO2), (1, TNT)], sea=[(0, CO2), (1, ACC)], sun=(WHT, CO3), halo=WHT),
    "dusk": dict(sky=[(0, CSH), (0.58, ACC), (1, CO2)], sea=[(0, ACC), (1, CSH)], sun=(WHT, TNT), halo=WHT),
    "dawn": dict(sky=[(0, TNT), (0.6, CO3), (1, SUR)], sea=[(0, TNT), (1, CO2)], sun=(ACC, CO2), halo=ACC),
}


def sunset(s, x, y, w, bottom, hz, scx, scy, sd, mood="day", label=None, photo_r=None, fade_left=False):
    """이미지 슬롯: 아치(또는 둥근 사각) 안의 하늘·해·바다 줄. 실제 사진으로 교체하는 자리."""
    m = MOODS[mood]
    h = bottom - y
    if photo_r:
        sky = card(s, x, y, w, h, fill=WHT, r=photo_r)
        set_fill(sky, grad=m["sky"], angle=90)
    else:
        arch(s, x, y, w, h, grad=m["sky"])
    for k, a in ((2.7, 0.10), (2.05, 0.15), (1.5, 0.24)):
        oval(s, scx, scy, sd * k, fill=m["halo"], alpha=a)
    oval(s, scx, scy, sd, fill=m["sun"][0], grad=[(0, m["sun"][0]), (1, m["sun"][1])])
    vb = min(bottom, 7.5)
    if photo_r:   # 아래 두 모서리가 둥근 바다 — 180° 회전, 그라디언트도 뒤집어 지정
        sea = s.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, E(x), E(hz), E(w), E(bottom - hz))
        _strip_style(sea)
        sea.adjustments[0] = min(0.5, photo_r / (bottom - hz))
        sea.adjustments[1] = 0.0
        sea.line.fill.background()
        set_fill(sea, grad=[(0, m["sea"][1][1]), (1, m["sea"][0][1])], angle=90)
        sea.rotation = 180
        ylim = bottom - photo_r - 0.04
    else:
        sea = box(s, x, hz, w, bottom - hz, fill=WHT)
        set_fill(sea, grad=m["sea"], angle=90)
        ylim = vb - 0.03
    yy, g, k = hz + 0.07, 0.075, 0
    while yy < ylim:
        ln_ = box(s, x, yy, w, 0.011, fill=WHT)
        if fade_left:
            set_fill(ln_, grad=[(0, WHT, 0.0), (0.42, WHT, 0.0), (0.62, WHT, 0.42), (1, WHT, 0.42)], angle=0)
        else:
            set_fill(ln_, WHT, alpha=0.38)
        if k < 7:
            L = sd * 0.95 * (0.83 ** k)
            pill(s, scx - L / 2, yy - 0.012, L, 0.035, WHT, alpha=0.62)
        yy += g
        g *= 1.3
        k += 1
    if label:
        lx = x + 0.28
        text(s, lx, vb - 0.42 if not photo_r else bottom - 0.42, w - 0.56, 0.2,
             P(label, S(F5, 7, WHT, spc=1.2), a="r" if photo_r else "l"), wrap=False, check=False)


def brand(sh, x_right, y, color=INK):
    st = S(F6, 8.5, color, spc=3.0)
    tw = text_fit_w([P("ORDAM", st)]) + 0.06
    arch(sh, x_right - tw - 0.2, y + 0.015, 0.12, 0.16, line=ACC, lw=1.0)
    text(sh, x_right - tw, y - 0.02, tw + 0.02, 0.22, P("ORDAM", st, a="r"), wrap=False, check=False)


def kick(s, num, en, ko=None, y=0.58, color=ACC, kcolor=MUT):
    runs = [(f"{num}   {en}", S(F6, 8.5, color, spc=2.4))]
    if ko:
        runs.append(("   ·   " + ko, S("med", 8.5, kcolor, spc=0.3)))
    text(s, ML, y, 8, 0.22, P(runs), wrap=False, check=False)


def src(s, t):
    text(s, CR - 7.6, 6.9, 7.6, 0.36, P(t, T_SRC, a="r", ls=1.25), anchor="b")


def body(title, notes, num, en, ko=None, source=None):
    s = D.slide(L_BODY, notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.12))
    _check_fit(P(title, T_TITLE, ls=1.12), CW, 0.92, label="title")
    kick(s, num, en, ko)
    if source:
        src(s, source)
    return s


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def catmull(pts, n=14):
    Q = [pts[0]] + pts + [pts[-1]]
    out = []
    for i in range(1, len(Q) - 2):
        p0, p1, p2, p3 = Q[i - 1], Q[i], Q[i + 1], Q[i + 2]
        for k in range(n):
            t = k / n
            out.append(tuple(0.5 * (2 * p1[j] + (-p0[j] + p2[j]) * t + (2 * p0[j] - 5 * p1[j] + 4 * p2[j] - p3[j]) * t * t
                                    + (-p0[j] + 3 * p1[j] - 3 * p2[j] + p3[j]) * t ** 3) for j in (0, 1)))
    out.append(pts[-1])
    return out


def num(v, d=1):
    s_ = f"{abs(v):,.{d}f}"
    return ("−" if v < 0 else "") + s_


# ══════════════════════════════════════════════════════════════════════
# 숫자 SSOT — 모든 장이 여기서 값을 가져온다
# ══════════════════════════════════════════════════════════════════════
KEYS = 64
ARN = KEYS * 365                                   # 가용 객실 박수 23,360
YRS = ["1년 차", "2년 차", "3년 차", "4년 차", "5년 차"]
OCC = [0.58, 0.68, 0.74, 0.76, 0.77]
ADR = [368, 392, 415, 432, 446]                    # 천 원
FBR = [0.38, 0.36, 0.35, 0.35, 0.35]               # 식음 / 객실 매출
WLR = [0.10, 0.11, 0.12, 0.12, 0.12]               # 웰니스·체험 / 객실 매출
GOPM = [0.30, 0.36, 0.40, 0.41, 0.42]
RVP = [a * o for a, o in zip(ADR, OCC)]            # RevPAR 천 원
ROOMS = [r * ARN / 1e5 for r in RVP]               # 억 원
FB = [r * f for r, f in zip(ROOMS, FBR)]
WL = [r * f for r, f in zip(ROOMS, WLR)]
TOT = [a + b + c for a, b, c in zip(ROOMS, FB, WL)]
GOP = [t * g for t, g in zip(TOT, GOPM)]
OPEX = [t - g for t, g in zip(TOT, GOP)]
BELOW = [t * 0.06 + 1.8 for t in TOT]              # 운영수수료 3% + FF&E 적립 3% + 보험·재산세 1.8억
EBITDA = [g - b for g, b in zip(GOP, BELOW)]
EM = [e / t for e, t in zip(EBITDA, TOT)]
COST = [("토지", 80), ("건축·조경", 352), ("FF&E", 58), ("개관 준비·금융", 50)]
TCOST = sum(v for _, v in COST)                    # 540
LOAN, EQ_G, EQ_P = 300, 120, 120
EQ = EQ_G + EQ_P
INT = LOAN * 0.052                                 # 15.6억
COC = [(e - INT) / EQ for e in EBITDA]
CAGR = lambda a, b, n=4: (b / a) ** (1 / n) - 1
# 객실 유형 (3년 차)
RT = [("오션 스튜디오", "OCEAN STUDIO", 36, 42, 306, 0.76, TNT),
      ("테라스 스위트", "TERRACE SUITE", 20, 68, 446, 0.74, CO2),
      ("풀빌라", "POOL VILLA", 8, 125, 900, 0.65, ACC)]
RT_REV = [n * 365 * o * a / 1e5 for _, _, n, _, a, o, _ in RT]   # 억 원
RT_SH = [v / sum(RT_REV) for v in RT_REV]
# 시장 계절성 (남해군 4성급 이상, 2025, %)
MON = [f"{i}월" for i in range(1, 13)]
MKT = [38, 41, 52, 63, 71, 69, 89, 93, 72, 74, 55, 49]
ORD = [58, 60, 66, 72, 78, 76, 92, 95, 80, 82, 70, 59]
PEAK = (MKT[6] + MKT[7]) / 2                        # 91
WIN_M = (MKT[11] + MKT[0] + MKT[1]) / 3            # 42.7
WIN_O = (ORD[11] + ORD[0] + ORD[1]) / 3            # 59
assert round(sum(ORD) / 12, 1) == OCC[2] * 100 and TCOST == LOAN + EQ

Y3 = 2
f1 = lambda v: f"{v:.1f}"


def fmt_ok(v):
    return f"{v:,.0f}"


# ══════════════════════════════════════════════════════════════════════
# 레이아웃
# ══════════════════════════════════════════════════════════════════════
lo = D.layouts
style_placeholder(_ph(lo[L_COVER], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 2.2, 4.75, 2.1, 48, F6, INK, spc=-1.6, ls=1.08, prompt="표지 제목 (2줄)")
style_placeholder(_ph(lo[L_COVER], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.5, 4.4, 0.75, 13, "reg", MUT, ls=1.4, prompt="부제 — 사업명·목적")
style_placeholder(_ph(lo[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.9, CW, 0.92, 25, F6, INK,
                  spc=-0.6, ls=1.12, prompt="결론을 한 문장으로 쓴 헤드라인 (최대 2줄)")
style_placeholder(_ph(lo[L_DAY], PP_PLACEHOLDER.TITLE)[0], 6.55, 2.6, 6.08, 1.6, 42, F6, WHT,
                  spc=-1.4, ls=1.06, prompt="장 헤드라인")
style_placeholder(_ph(lo[L_DAY], PP_PLACEHOLDER.BODY)[0], 6.55, 4.3, 5.6, 0.85, 13, "reg", WHT,
                  ls=1.45, prompt="이 장의 결론 1~2문장")
style_placeholder(_ph(lo[L_NIGHT], PP_PLACEHOLDER.TITLE)[0], ML, 2.6, 6.1, 1.6, 42, F6, WHT,
                  spc=-1.4, ls=1.06, prompt="장 헤드라인")
style_placeholder(_ph(lo[L_NIGHT], PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT)[0], ML, 4.3, 5.6, 0.85, 13, "reg",
                  BRD, ls=1.45, prompt="이 장의 결론 1~2문장")
bg(lo[L_DAY], ACC)
bg(lo[L_NIGHT], INK)

sc = D.scratch()
# 본문 크롬: 우상단 워드마크, 좌하단 해 점 + 쪽 번호 + 문서 라벨
for nm in (L_BODY, L_COVER):
    st = S(F6, 8.5, INK, spc=3.0)
    tw = text_fit_w([P("ORDAM", st)]) + 0.06
    D.move_to_layout(arch(sc, CR - tw - 0.2, 0.615, 0.12, 0.16, line=ACC, lw=1.0), nm)
    D.move_to_layout(text(sc, CR - tw, 0.58, tw + 0.02, 0.22, P("ORDAM", st, a="r"), wrap=False, check=False), nm)
D.move_to_layout(oval(sc, ML + 0.035, 7.1, 0.07, fill=ACC), L_BODY)
D.move_to_layout(D.field_box(sc.shapes, ML + 0.14, 7.0, 0.4, 0.2, S(F6, 8, INK), align="l"), L_BODY)
D.move_to_layout(text(sc, ML + 0.52, 7.025, 4.5, 0.18, P("ORDAM NAMHAE  ·  PARTNER PROPOSAL 2026", S(F5, 7, MUT, spc=1.4)),
                      wrap=False, check=False), L_BODY)
D.move_to_layout(text(sc, ML, 0.58, 5, 0.22, P("PARTNER PROPOSAL  ·  2026.12", S(F6, 8.5, ACC, spc=2.4)),
                      wrap=False, check=False), L_COVER)

# ══════════════════════════════════════════════════════════════════════
# 01 표지
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 아치 표지] 오른쪽 아치는 대표 사진 자리입니다. 사진을 넣을 때는 아치 도형에 '그림으로 채우기'를 쓰고 해·바다 줄 도형은 지웁니다. 제목은 2줄, 숫자 하나를 넣어 사업의 규모를 말합니다.")
ripple(s, 5.9, 0.5, 6.733, 9.3)
sunset(s, 5.9, 0.5, 6.733, 9.3, 5.15, 9.27, 4.92, 1.45, "day",
       label="IMAGE SLOT  ·  앵강만 일몰, 오션 스튜디오 테라스 시점")
fill_tf(s.shapes.title.text_frame, P("바다 쪽으로\n열린 64개의 방", S(F6, 48, INK, spc=-1.6), ls=1.08))
_check_fit(P("바다 쪽으로\n열린 64개의 방", S(F6, 48, INK, spc=-1.6), ls=1.08), 4.75, 2.1, label="cover")
fill_tf(s.placeholders[1].text_frame, P("오르담 남해 — 64실 부티크 리조트 신규 개관과\n공동투자 제안", S("reg", 13, MUT), ls=1.4))
for i, (k, v) in enumerate([("PREPARED BY", "오르담 스테이\n개발본부"), ("DATE", "2026년 12월"), ("GRAND OPENING", "2027년 5월 1일")]):
    x = ML + i * 1.5
    text(s, x, 6.12, 1.45, 0.18, P(k, S(F6, 7, MUT, spc=1.4)), wrap=False, check=False)
    text(s, x, 6.34, 1.45, 0.45, P(v, S("med", 9.5, INK), ls=1.3))
line(s, ML, 5.95, ML + 4.4, 5.95, BRD, 0.75)

# ══════════════════════════════════════════════════════════════════════
# 02 목차
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[05 풀블리드 · 쇼피스 — 목차] 왼쪽 새벽 아치는 덱의 첫 이미지 슬롯입니다. 장 번호는 Poppins Light 34pt 산호, 쪽 범위는 오른쪽 정렬로 둡니다. 장이 5개를 넘으면 행 높이를 0.82in로 줄입니다.")
ripple(s, 0.7, 0.9, 3.7, 6.65, n=2, step=0.2, alphas=(0.35, 0.16))
sunset(s, 0.7, 0.9, 3.7, 6.65, 4.95, 2.55, 4.55, 0.9, "dawn", label="IMAGE SLOT  ·  새벽 객실 복도")
text(s, 5.45, 0.98, 6, 0.22, P("CONTENTS", T_KICK), wrap=False, check=False)
text(s, 5.45, 1.3, 7.1, 0.95, P("입지에서 투자 구조까지,\n네 장으로 나눠 설명합니다", S(F6, 25, INK, spc=-0.6), ls=1.12))
TOC = [("01", "왜 남해인가", "권역과 접근성 · 계절성과 비수기 전략", "p.04–06"),
       ("02", "64개의 방과 하루", "객실 구성 · 경쟁 세트 · 고객 여정 · 시그니처 순간", "p.07–11"),
       ("03", "숫자로 보는 사업", "RevPAR 램프업 · 5개년 손익 · 사업비와 재원", "p.12–15"),
       ("04", "함께 여는 방법", "투자 구조 · 개관 일정 · 투자 제안", "p.16–19")]
for i, (n_, t_, d_, p_) in enumerate(TOC):
    y = 2.62 + i * 1.0
    line(s, 5.45, y, CR, y, BRD, 0.75)
    text(s, 5.45, y + 0.14, 1.0, 0.7, P(n_, S(F3, 34, ACC, spc=-1.0)), wrap=False, check=False)
    text(s, 6.6, y + 0.2, 4.8, 0.36, P(t_, S("semi", 18, INK, spc=-0.3)))
    text(s, 6.6, y + 0.58, 4.8, 0.26, P(d_, T_BODYM))
    text(s, CR - 1.2, y + 0.26, 1.2, 0.22, P(p_, S(F5, 9.5, MUT, spc=0.5), a="r"), wrap=False, check=False)
line(s, 5.45, 6.62, CR, 6.62, BRD, 0.75)

# ══════════════════════════════════════════════════════════════════════
# 03 임팩트 — 시장 공백 91%
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[05 풀블리드 · 쇼피스 — 큰 숫자] 덱 전체에서 숫자 하나를 가장 크게 보여 주는 장입니다. 숫자는 Poppins ExtraLight 280pt, 근거 캡션은 9pt로 극단적으로 대비시킵니다. 바닥의 수평선·바다 줄과 지는 해는 시그니처 모티프이므로 지우지 않습니다.")
HZ = 6.12
line(s, 0, HZ, 13.333, HZ, BRD, 0.75)
yy, g = HZ + 0.1, 0.08
while yy < 7.45:
    l_ = box(s, 0, yy, 13.333, 0.011, fill=TNT)
    set_fill(l_, grad=[(0, TNT, 0.0), (0.5, CO2, 0.55), (1, TNT, 0.0)], angle=0)
    yy += g
    g *= 1.32
poly(s, semi(10.95, HZ, 0.62), fill=ACC)
text(s, 0.45, 0.62, 6.4, 5.3, P([(f"{PEAK:.0f}", S(F2, 280, ACC, spc=-10)), ("%", S(F3, 80, ACC, spc=-2))], ls=0.86),
     wrap=False, check=False)
text(s, 6.75, 1.25, 5.8, 0.22, P([("01   MARKET GAP", T_KICK), ("   ·   시장 공백", T_KICK2)]), wrap=False, check=False)
text(s, 6.75, 1.62, 5.85, 1.65, P("남해 4성급 객실은 한여름 밤 91%가 찬다.\n그런데 모두 합쳐 312실뿐이다.", S("semi", 26, INK, spc=-0.8), ls=1.24))
text(s, 6.75, 3.42, 5.4, 0.62, P("7개 시설 312실 가운데 120실이 한 곳에 몰려 있고, 나머지 6곳은 평균 32실이다. 바다를 정면으로 보는 객실은 그중 41%다.",
                                 S("reg", 11.5, MUT), ls=1.45))
for i, (v, u, c) in enumerate([("312", "실", "남해군 4성급 이상 객실 합계"), ("7", "곳", "4성급 이상 숙박시설")]):
    x = 6.75 + i * 2.35
    line(s, x, 4.42, x + 2.05, 4.42, INK, 0.75)
    text(s, x, 4.5, 2.1, 0.75, P([(v, S(F3, 40, INK, spc=-1.2)), (" " + u, S("reg", 13, INK))]), wrap=False, check=False)
    text(s, x, 5.28, 2.1, 0.22, P(c, T_CAP))
text(s, 0.62, 5.62, 5.6, 0.22, P("2025년 7~8월 평균 객실 점유율 · 남해군 4성급 이상 7개 시설", S("reg", 9, MUT)), wrap=False, check=False)
src(s, "출처: 오르담 스테이 시장조사(가상), 남해군 숙박업 현황 재구성 · 2025")

# ══════════════════════════════════════════════════════════════════════
# 간지 헬퍼
# ══════════════════════════════════════════════════════════════════════


def chapter(no, title, desc, pages, night, notes):
    s = D.slide(L_NIGHT if night else L_DAY, notes)
    ax = 7.73 if night else 0.7
    tx = ML if night else 6.55
    aw, ay = 4.9, 0.85
    if night:
        ripple(s, ax, ay, aw, 9.3, color=ACC, alphas=(0.62, 0.36, 0.18))
        sunset(s, ax, ay, aw, 9.3, 5.6, ax + aw / 2, 5.62, 1.15, "dusk", label="IMAGE SLOT  ·  해 진 뒤의 앵강만")
    else:
        ripple(s, ax, ay, aw, 9.3, color=WHT, alphas=(0.5, 0.3, 0.15))
        arch(s, ax, ay, aw, 9.3 - ay, grad=[(0, WHT, 0.30), (0.62, WHT, 0.07), (1, WHT, 0.0)])
        poly(s, semi(ax + aw / 2, 5.6, 0.62), fill=WHT)
        yy, g = 5.68, 0.075
        while yy < 7.45:
            l_ = box(s, ax, yy, aw, 0.011, fill=WHT)
            set_fill(l_, WHT, alpha=0.4)
            yy += g
            g *= 1.3
    text(s, ax, 1.42, aw, 3.6, P(no, S(F2, 230, WHT, spc=-8), a="c", ls=0.9), wrap=False, check=False)
    text(s, tx, 2.2, 5, 0.22, P(f"CHAPTER {no}", S(F6, 9, ACC if night else WHT, spc=3.0)), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S(F6, 42, WHT, spc=-1.4), ls=1.06))
    _check_fit(P(title, S(F6, 42, WHT, spc=-1.4), ls=1.06), 6.08, 1.6, label="chapter")
    fill_tf(s.placeholders[1].text_frame, P(desc, S("reg", 13, BRD if night else WHT), ls=1.45))
    _check_fit(P(desc, S("reg", 13, WHT), ls=1.45), 5.6, 0.85, label="chapter desc")
    for i, (pn, pt) in enumerate(pages):
        y = 5.42 + i * 0.36
        l_ = line(s, tx, y, tx + 5.0, y, WHT if not night else MUT, 0.5)
        line_alpha(l_, 0.45)
        text(s, tx, y + 0.08, 5.0, 0.22, P([(pn, S(F6, 9, ACC if night else WHT, spc=1.0)),
                                           ("    " + pt, S("med", 10.5, BRD if night else WHT))]), wrap=False, check=False)
    return s


chapter("01", "남해는 비어 있는\n고급 시장이다",
        f"성수기 점유율 {PEAK:.0f}%에도 4성급 이상 객실은 312실이다. 차로 2시간 안에 790만 명이 산다.",
        [("05", "권역과 접근성"), ("06", "계절성과 비수기 전략")], False,
        "[03 장 간지 · 데이(코랄)] 산호 바탕에 반투명 아치와 떠오르는 해를 둡니다. 장 번호는 Poppins ExtraLight 230pt 흰색, 헤드라인은 2줄 이내의 짧은 단정문입니다. 데이·나이트 간지를 번갈아 써서 리듬을 만듭니다.")

# ══════════════════════════════════════════════════════════════════════
# 05 권역 아치 (다이어그램)
# ══════════════════════════════════════════════════════════════════════
s = body("오르담 남해는 차로 2시간 안에 790만 명이 사는 자리에 있고,\n예상 투숙객의 35%는 4시간 반 거리의 수도권에서 온다",
         "[02 본문 · 키커 헤드라인 — 권역 아치] 반원 링은 차로 걸리는 시간(분)에 비례합니다(1분 = 0.0148in). 강조 권역 하나만 산호 실선으로 두고, 도시 점은 큰 시장만 산호로 채웁니다. 권역 표의 인구 합은 링 누적값과 일치해야 합니다.",
         "01", "WHY NAMHAE", "권역과 접근성", "주: 시간은 오르담 남해 기준 승용차 평일 낮 소요(가상 추정). 인구는 권역별 주민등록 인구 재구성(가상)\n출처: 오르담 스테이 수요조사, 2026")
X0, Y0, K = 4.9, 6.2, 3.95 / 270
for t, a in ((270, 0.045), (180, 0.06), (120, 0.09), (60, 0.15)):
    poly(s, semi(X0, Y0, t * K), fill=ACC, alpha=a)
for t in (270, 180, 120, 60):
    sh = poly(s, semi(X0, Y0, t * K), line=ACC, lw=1.75 if t == 120 else 0.75, closed=False)
    if t != 120:
        line_alpha(sh, 0.55)
    text(s, X0 + t * K - 0.42, Y0 + 0.05, 0.4, 0.18, P(f"{t}분", S(F6, 7.5, ACC if t == 120 else MUT, spc=0.4), a="r"),
         wrap=False, check=False)
line(s, 0.7, Y0, 9.15, Y0, INK, 0.75)
yy, g = Y0 + 0.09, 0.07
while yy < 6.72:
    l_ = box(s, 0.7, yy, 8.45, 0.011, fill=CO2)
    set_fill(l_, grad=[(0, CO2, 0.0), (0.5, CO2, 0.6), (1, CO2, 0.0)], angle=0)
    yy += g
    g *= 1.35
oval(s, X0, Y0, 0.52, fill=ACC, alpha=0.18)
oval(s, X0, Y0, 0.2, fill=ACC)
text(s, X0 - 1.0, Y0 + 0.24, 2.0, 0.2, P("오르담 남해", S("semi", 9, ACC), a="c"), wrap=False, check=False)
CITIES = [("사천공항", 40, 75, 0, "r"), ("진주", 55, 100, 0, "l"), ("창원", 80, 45, 0, "r"), ("부산", 100, 15, 1, "r"),
          ("여수", 85, 170, 0, "l"), ("광주", 120, 152, 0, "l"), ("대구", 150, 55, 0, "r"), ("대전", 190, 110, 0, "l"),
          ("서울·수도권", 270, 97, 1, "r")]
for nm, t, ang, big, side in CITIES:
    px, py = X0 + t * K * math.cos(math.radians(ang)), Y0 - t * K * math.sin(math.radians(ang))
    if big:
        oval(s, px, py, 0.15, fill=ACC)
    else:
        oval(s, px, py, 0.11, fill=WHT, line=ACC, lw=1.25)
    runs = [(nm, S("semi", 9.5, INK)), (f"  {t}분", S(F5, 8, MUT))]
    w_ = text_fit_w([P(runs)]) + 0.08
    text(s, px + 0.13 if side == "r" else px - 0.13 - w_, py - 0.11, w_, 0.22, P(runs, a="l"), wrap=False, check=False)
# 오른쪽 권역 표
RX, RW = 9.55, CR - 9.55
text(s, RX, 2.2, RW, 0.2, P("차로 2시간 안의 거주 인구", T_CAP), wrap=False, check=False)
text(s, RX, 2.42, RW, 0.95, P([("790", S(F3, 60, INK, spc=-2)), (" 만 명", S("reg", 15, INK))]), wrap=False, check=False)
BANDS = [("~60분", "85만", "6%"), ("60~120분", "705만", "38%"), ("120~180분", "630만", "21%"), ("180~270분", "2,540만", "35%")]
line(s, RX, 3.62, CR, 3.62, INK, 0.75)
for j, h_ in enumerate(("권역", "권역 인구", "투숙 비중")):
    hx, hw = ((RX, 1.0), (RX + 0.95, 1.0), (RX + 1.95, RW - 1.95))[j]
    text(s, hx, 3.68, hw, 0.18, P(h_, S("med", 8, MUT), a="l" if j == 0 else "r"), wrap=False, check=False)
for i, (b_, p_, sh_) in enumerate(BANDS):
    y = 3.96 + i * 0.48
    if i == 1:
        card(s, RX - 0.08, y - 0.02, RW + 0.16, 0.44, fill=SUR, r=0.12)
    line(s, RX, y + 0.44, CR, y + 0.44, BRD, 0.5)
    text(s, RX, y + 0.09, 1.2, 0.24, P(b_, S("semi" if i == 1 else "reg", 10.5, INK)), wrap=False, check=False)
    text(s, RX + 0.95, y + 0.09, 1.0, 0.24, P(p_, S(F5, 10.5, INK), a="r"), wrap=False, check=False)
    text(s, RX + 1.95, y + 0.06, RW - 1.95, 0.3, P(sh_, S(F6, 13, ACC if i == 1 else INK), a="r"), wrap=False, check=False)
text(s, RX, 5.95, RW, 0.4, P("링 누적: 60분 85만 · 120분 790만 · 180분 1,420만 · 270분 3,960만 명", T_CAP, ls=1.3))

# ══════════════════════════════════════════════════════════════════════
# 06 계절성 라인 차트
# ══════════════════════════════════════════════════════════════════════
s = body(f"남해 고급 숙박은 겨울에 점유율 {WIN_M:.0f}%로 비고,\n오르담은 웰니스 프로그램으로 그 계절을 {WIN_O:.0f}%까지 채운다",
         "[02 본문 · 키커 헤드라인 — 계절성 라인] 네이티브 꺾은선 차트입니다. 데이터는 차트 우클릭 > 데이터 편집으로 바꾸고, 끝점 라벨·겨울 음영·주석은 값이 바뀌면 함께 옮깁니다. 자사 선은 산호 3pt, 비교 선은 회색 1.5pt, 격자선은 두지 않습니다.",
         "01", "WHY NAMHAE", "계절성과 비수기 전략",
         "주: 월별 객실 점유율(%). 오르담은 3년 차 목표, 연평균 74.0% = 월 점유율 단순평균. 겨울 = 12~2월\n출처: 남해군 4성급 이상 7개 시설 2025 실적 재구성(가상), 오르담 스테이 사업계획")
CX_, CY_, CWc, CHc = 0.7, 2.1, 8.1, 4.55
PL = (0.02, 0.07, 0.90, 0.82)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX_, CY_, CWc, CHc, PL, 12, 0, 100)
cw_ = PW / 12
for x0, x1 in ((PX, PX + 2 * cw_), (PX + 11 * cw_, PX + PW)):
    box(s, x0, PY, x1 - x0, PH, fill=SUR)
text(s, PX + 0.08, PY + 0.06, 1.2, 0.18, P("WINTER", S(F6, 7, MUT, spc=1.6)), wrap=False, check=False)
text(s, PX + 11 * cw_, PY + 0.06, cw_, 0.18, P("겨울", S("med", 8, MUT), a="c"), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = MON
cd.add_series("남해 4성급 시장", MKT, number_format="0")
cd.add_series("오르담 남해 목표", ORD, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX_), E(CY_), E(CWc), E(CHc), cd).chart
chart_base(ch, 9, MUT, face=F4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 100, 0
axis_style(ch.category_axis, MUT, 9, line=BRD, face=F4)
cb = ch.value_axis._element.find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
for k, (sr, col, wd) in enumerate(zip(ch.plots[0].series, (WG, ACC), (1.5, 3.0))):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wd)
    sr.format.line._get_or_add_ln().set("cap", "rnd")
chart_fonts(ch, ea="Pretendard", latin="Poppins")
for vals, col, nm_, dy in ((MKT, MUT, "시장", 0.06), (ORD, ACC, "오르담", -0.3)):
    oval(s, cc(11), vy(vals[11]), 0.12, fill=col if col == ACC else WHT, line=col, lw=1.5)
    text(s, cc(11) + 0.12, vy(vals[11]) + dy, 0.95, 0.4,
         [P(nm_, S("med", 8, col)), P(f"{vals[11]}%", S(F6, 11, col if col == ACC else INK))], check=False)
oval(s, cc(7), vy(ORD[7]), 0.12, fill=ACC)
text(s, cc(7) - 0.6, vy(ORD[7]) - 0.34, 1.2, 0.22, P(f"8월 {ORD[7]}%", S(F6, 9, ACC), a="c"), wrap=False, check=False)
oval(s, cc(0), vy(MKT[0]), 0.1, fill=WHT, line=MUT, lw=1.25)
text(s, cc(0) - 0.25, vy(MKT[0]) + 0.1, 1.3, 0.2, P(f"1월 {MKT[0]}% · 연중 최저", S("med", 8, MUT)), wrap=False, check=False)
# 오른쪽 해석
RX = 9.25
text(s, RX, 2.2, 3.3, 0.2, P("겨울 점유율 차이 · 12~2월 평균", T_CAP), wrap=False, check=False)
text(s, RX, 2.42, 3.4, 0.95, P([(f"+{WIN_O - WIN_M:.0f}", S(F3, 54, ACC, spc=-2)), ("%p", S(F4, 18, ACC))]), wrap=False, check=False)
text(s, RX, 3.36, 3.3, 0.26, P(f"시장 {WIN_M:.0f}%  →  오르담 {WIN_O:.0f}%", S("semi", 11, INK)), wrap=False, check=False)
LEV = [("겨울 웰니스 3박", "12~2월 객실의 30%를 온천수 스파·해변 요가 3박 패키지로 판매한다."),
       ("주중 기업 리트리트", "20~40인 워크숍 수요를 화~목에 받아 주중 점유율을 끌어올린다."),
       ("일몰 시각 요금", "일몰이 이른 겨울에는 디너 포함 요금으로 체류 시간을 늘린다.")]
for i, (h_, d_) in enumerate(LEV):
    y = 3.92 + i * 0.86
    line(s, RX, y, CR, y, BRD, 0.75)
    text(s, RX, y + 0.1, 3.35, 0.24, P(h_, T_H3))
    text(s, RX, y + 0.36, 3.35, 0.46, P(d_, S("reg", 9.5, MUT), ls=1.35))

chapter("02", "64개의 방,\n일몰에 맞춘 하루",
        "객실은 세 유형으로 단순하게 짓고, 하루의 흐름은 그날의 일몰 시각에 맞춘다.",
        [("08", "객실 구성"), ("09", "경쟁 세트 비교"), ("10", "고객 여정"), ("11", "시그니처 순간")], True,
        "[04 장 간지 · 나이트(차콜)] 차콜 바탕에 노을 아치를 오른쪽에 둡니다. 데이 간지와 좌우가 반대이며, 장 번호는 노을 하늘 위에 흰색으로 얹습니다. 쪽 목록은 4개까지 들어갑니다.")

# ══════════════════════════════════════════════════════════════════════
# 08 객실 구성 — 이중 도넛
# ══════════════════════════════════════════════════════════════════════
vsh = RT_SH[2] * 100
s = body(f"풀빌라 8실은 객실 수의 13%지만\n3년 차 객실 매출의 {vsh:.0f}%를 만든다",
         "[02 본문 · 키커 헤드라인 — 이중 도넛] 네이티브 도넛 차트 2계열입니다. 안쪽 링 = 객실 수, 바깥 링 = 객실 매출. 조각은 3개까지, 강조 유형 하나만 산호로 칠합니다. 오른쪽 사양 표의 비중은 차트 데이터와 같은 값을 씁니다.",
         "02", "ROOMS", "객실 구성",
         "주: 객실 매출 = 객실 수 × 365일 × 유형별 점유율 × ADR, 3년 차 기준(억 원). 반올림으로 합계가 다를 수 있음\n출처: 오르담 스테이 사업계획 v3.2")
DX, DY, DS = 0.75, 2.05, 4.55
cd = CategoryChartData()
cd.categories = [r[0] for r in RT]
cd.add_series("객실 수", [r[2] for r in RT], number_format="0")
cd.add_series("객실 매출(억 원)", [round(v, 1) for v in RT_REV], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 9, MUT, face=F4, plot_layout=(0.03, 0.03, 0.94, 0.94))
pl = ch.plots[0]
hs = pl._element.find(qn("c:holeSize"))
if hs is not None:
    hs.set("val", "46")
for sr in pl.series:
    for i, r in enumerate(RT):
        fill_of(sr.points[i].format, r[6], line=WHT, lw=2.5)
chart_fonts(ch, ea="Pretendard", latin="Poppins")
ccx, ccy = DX + DS / 2, DY + DS / 2
text(s, ccx - 0.8, ccy - 0.52, 1.6, 0.8, P([("64", S(F3, 48, INK, spc=-1.5)), ("실", S("reg", 14, INK))], a="c"), wrap=False, check=False)
text(s, ccx - 0.8, ccy + 0.26, 1.6, 0.2, P("64 KEYS", S(F6, 7, MUT, spc=1.8), a="c"), wrap=False, check=False)
text(s, DX, DY + DS + 0.02, DS, 0.2, P([("안쪽 링 ", S("semi", 8.5, INK)), ("객실 수", S("reg", 8.5, MUT)),
                                       ("     바깥 링 ", S("semi", 8.5, INK)), ("3년 차 객실 매출", S("reg", 8.5, MUT))], a="c"),
     wrap=False, check=False)
TX = 6.0
cols = [TX, TX + 2.55, TX + 3.35, TX + 4.2, TX + 5.05]
hdr = ["유형", "객실", "면적", "ADR", "객실 매출 비중"]
line(s, TX, 2.42, CR, 2.42, INK, 0.75)
for j, h_ in enumerate(hdr):
    text(s, cols[j], 2.2, 1.5, 0.18, P(h_, S("med", 8, MUT)), wrap=False, check=False)
for i, (ko, en, n_, a_, adr, o_, col) in enumerate(RT):
    y = 2.55 + i * 1.02
    if i == 2:
        card(s, TX - 0.12, y - 0.04, CR - TX + 0.24, 0.94, fill=SUR, r=0.18)
    arch(s, TX, y + 0.14, 0.2, 0.28, fill=col)
    text(s, TX + 0.32, y + 0.08, 2.2, 0.3, P(ko, S("semi", 14, INK, spc=-0.2)))
    text(s, TX + 0.32, y + 0.42, 2.2, 0.18, P(en, S(F6, 7, MUT, spc=1.6)), wrap=False, check=False)
    text(s, cols[1], y + 0.12, 0.8, 0.3, P([(f"{n_}", S(F5, 14, INK)), ("실", S("reg", 9, MUT))]), wrap=False, check=False)
    text(s, cols[2], y + 0.12, 0.85, 0.3, P([(f"{a_}", S(F5, 14, INK)), ("m²", S("reg", 9, MUT))]), wrap=False, check=False)
    text(s, cols[3], y + 0.12, 0.85, 0.3, P(f"{adr}", S(F5, 14, INK)), wrap=False, check=False)
    text(s, cols[3], y + 0.44, 0.85, 0.18, P("천 원", S("reg", 8, MUT)), wrap=False, check=False)
    bwid = 1.05 * RT_SH[i] / max(RT_SH)
    pill(s, cols[4], y + 0.2, 1.05, 0.13, BRD)
    pill(s, cols[4], y + 0.2, bwid, 0.13, ACC if i == 2 else CO2)
    text(s, cols[4] + 1.12, y + 0.1, 0.6, 0.3, P(f"{RT_SH[i] * 100:.1f}%", S(F6, 12, ACC if i == 2 else INK), a="r"), wrap=False, check=False)
    text(s, cols[4], y + 0.44, 1.7, 0.18, P(f"객실 비중 {n_ / KEYS * 100:.0f}%", S("reg", 8, MUT)), wrap=False, check=False)
    if i < 2:
        line(s, TX, y + 0.98, CR, y + 0.98, BRD, 0.5)
line(s, TX, 5.66, CR, 5.66, INK, 0.75)
text(s, TX, 5.76, CR - TX, 0.3, P([("합계  ", S("semi", 11, INK)), (f"{KEYS}실 · 블렌디드 ADR {ADR[Y3]}천 원 · 점유율 {OCC[Y3] * 100:.0f}% · 객실 매출 {f1(ROOMS[Y3])}억 원", S("reg", 11, INK))]),
     wrap=False, check=False)
text(s, TX, 6.1, CR - TX, 0.42, P("풀빌라는 전용 풀과 125m² 면적으로 ADR 90만 원을 받는다. 점유율은 65%로 가장 낮아도 객실당 매출은 스튜디오의 2.5배다.", T_CAP, ls=1.35))

# ══════════════════════════════════════════════════════════════════════
# 09 경쟁 세트 표
# ══════════════════════════════════════════════════════════════════════
s = body("경쟁 4곳 중 RevPAR 30만 원을 넘는 곳은 없고,\n오르담은 3년 차에 30만 7천 원을 목표로 한다",
         "[02 본문 · 키커 헤드라인 — 경쟁 세트 표] 네이티브 표입니다. RevPAR 열의 둥근 막대와 평점 점은 표 위에 얹은 도형이므로 값이 바뀌면 길이(최댓값 330 기준)와 점 개수를 다시 맞춥니다. 자사 행 하나만 표면색 음영과 산호 수치를 씁니다.",
         "02", "COMP SET", "경쟁 세트 비교",
         "주: RevPAR = ADR × 점유율(천 원). 경쟁 시설은 2025 연간, 오르담은 3년 차 목표. 평점은 OTA 3곳 평균(5점)\n출처: 오르담 스테이 경쟁 세트 조사(가상 시설명), 2025")
COMP = [("해솔 리조트 남해", "남해", 120, 268, 0.66, 4.3, "가족형 대형"),
        ("물빛 스테이 통영", "통영", 48, 352, 0.71, 4.6, "디자인 소형"),
        ("바람채 호텔 여수", "여수", 210, 214, 0.78, 4.1, "도심형 대형"),
        ("노을재 풀빌라 거제", "거제", 36, 498, 0.58, 4.5, "프라이빗 풀빌라"),
        ("오르담 남해", "남해", KEYS, ADR[Y3], OCC[Y3], 4.7, "오션 부티크")]
cw = [2.55, 0.85, 0.85, 1.05, 1.05, 2.75, 1.5, 1.333]
rh = [0.42] + [0.66] * 5
tb = Table(s, ML, 2.2, cw, rh)
H = ["시설", "지역", "객실", "ADR 천 원", "점유율", "RevPAR 천 원", "고객 평점", "포지션"]
for j, h_ in enumerate(H):
    tb.cell(0, j, P(h_, S("med", 8.5, MUT), a="l" if j in (0, 1, 5, 6, 7) else "r"), anchor="b", mb=0.06)
tb.hline(0, INK, 1.0)
for i, (nm, rg, k_, a_, o_, rt, pos) in enumerate(COMP):
    r = i + 1
    me = i == 4
    tb.cell(r, 0, P([(nm, S("semi", 11.5, INK))] + ([("  3년 차 목표", S("semi", 8, ACC))] if me else [])))
    tb.cell(r, 1, P(rg, S("reg", 10.5, INK)))
    tb.cell(r, 2, P(f"{k_}", S(F4, 11, INK), a="r"))
    tb.cell(r, 3, P(f"{a_}", S(F4, 11, INK), a="r"))
    tb.cell(r, 4, P(f"{o_ * 100:.0f}%", S(F4, 11, INK), a="r"))
    tb.cell(r, 5, P("", S("reg", 10, INK)))
    tb.cell(r, 6, P("", S("reg", 10, INK)))
    tb.cell(r, 7, P(pos, S("reg", 10, MUT)))
    tb.hline(r, BRD, 0.5)
    if me:
        for j in range(8):
            tb.fill(r, j, SUR)
tb.finalize()
for i, (nm, rg, k_, a_, o_, rt, pos) in enumerate(COMP):
    r = i + 1
    me = i == 4
    x, y, w, h = tb.cell_xy(r, 5)
    rv = a_ * o_
    L = 1.85 * rv / 330
    pill(s, x + 0.08, y + h / 2 - 0.075, L, 0.15, ACC if me else TNT)
    text(s, x + 0.08 + L + 0.1, y + h / 2 - 0.14, 0.7, 0.28, P(f"{rv:.0f}", S(F6, 12, ACC if me else INK)), wrap=False, check=False)
    x, y, w, h = tb.cell_xy(r, 6)
    for d in range(5):
        oval(s, x + 0.14 + d * 0.17, y + h / 2, 0.11, fill=ACC if d < round(rt) else TNT)
    text(s, x + 0.98, y + h / 2 - 0.12, 0.5, 0.24, P(f"{rt:.1f}", S(F5, 10, INK)), wrap=False, check=False)
avg_occ = sum(c[4] for c in COMP[:4]) / 4
text(s, ML, 6.32, 9, 0.24, P(f"경쟁 4곳 평균 점유율 {avg_occ * 100:.0f}% · 평균 ADR {sum(c[3] for c in COMP[:4]) / 4:.0f}천 원 — 오르담은 점유율 {OCC[Y3] * 100 - avg_occ * 100:.0f}%p, ADR {ADR[Y3] - sum(c[3] for c in COMP[:4]) / 4:.0f}천 원 높게 잡았다.", T_CAP), wrap=False, check=False)

# ══════════════════════════════════════════════════════════════════════
# 10 고객 여정 감정 곡선
# ══════════════════════════════════════════════════════════════════════
s = body("고객 여정은 도착 후 첫 7분과 둘째 날 아침에\n감정의 정점을 두도록 설계한다",
         "[02 본문 · 키커 헤드라인 — 여정 곡선] 점 8개의 목표 점수(10점)를 잇는 곡선입니다. 점수를 바꾸면 점과 곡선(자유형)을 함께 다시 그립니다. 정점은 2곳까지만 산호 채움 + 후광으로 표시하고, 나머지 점은 흰 바탕에 산호 테두리입니다.",
         "02", "GUEST JOURNEY", "고객 여정",
         "주: 감정 점수는 설계 목표(10점 척도), 사전 투숙 테스트 n=48 인터뷰 기반\n출처: 오르담 스테이 서비스 디자인팀, 2026")
JR = [("예약", "D−21", "객실 방향과 그날 일몰 시각을 함께 안내", 6),
      ("도착", "15:00", "주차 즉시 컨시어지가 차량 옆에서 맞이", 5),
      ("첫 7분", "15:07", "데스크 없이 테라스로, 웰컴 티와 태블릿 체크인", 9),
      ("일몰 디너", "18:40", "그날 일몰 시각에 맞춰 코스를 시작", 8),
      ("밤", "21:30", "해변 불멍과 스파, 객실 조명 자동 감광", 7),
      ("아침", "07:00", "바다 수영 뒤 셰프의 남해 제철 조식", 9),
      ("체크아웃", "11:00", "카운터 없는 결제, 남해 유자청 선물", 6),
      ("재방문", "D+90", "다음 계절 일몰 시각과 함께 재초대", 8)]
X1, X2, YB, YT = 1.45, 11.9, 5.08, 2.6
gx = lambda i: X1 + i * (X2 - X1) / 7
gy = lambda v: YB - (v - 3) / 7 * (YB - YT)
pts = [(gx(i), gy(j[3])) for i, j in enumerate(JR)]
curve = catmull(pts, 16)
area = poly(s, curve + [(X2, YB), (X1, YB)], fill=ACC)
set_fill(area, grad=[(0, ACC, 0.26), (1, ACC, 0.0)], angle=90)
for i in range(8):
    l_ = line(s, gx(i), gy(JR[i][3]), gx(i), YB, ACC, 0.75, dash="dot")
    line_alpha(l_, 0.5)
capr(poly(s, curve, line=ACC, lw=2.75, closed=False))
line(s, ML, YB, CR, YB, INK, 0.75)
for i, (nm, tm, ds, v) in enumerate(JR):
    px, py = pts[i]
    pk = v >= 9
    if pk:
        oval(s, px, py, 0.5, fill=ACC, alpha=0.18)
        oval(s, px, py, 0.22, fill=ACC)
        text(s, px - 0.7, py - 0.58, 1.4, 0.18, P("PEAK", S(F6, 7, ACC, spc=2.0), a="c"), wrap=False, check=False)
    else:
        oval(s, px, py, 0.17, fill=WHT, line=ACC, lw=2.0)
    text(s, px - 0.5, py - (0.42 if pk else 0.36), 1.0, 0.22, P(f"{v}", S(F6, 11, ACC if pk else INK), a="c"), wrap=False, check=False)
    text(s, px - 0.72, YB + 0.14, 1.44, 0.2, P(tm, S(F5, 8, ACC if pk else MUT, spc=0.6), a="c"), wrap=False, check=False)
    text(s, px - 0.72, YB + 0.36, 1.44, 0.3, P(nm, S("semi", 11.5, INK), a="c"))
    text(s, px - 0.7, YB + 0.68, 1.4, 0.62, P(ds, S("reg", 8.5, MUT), a="c", ls=1.3))
text(s, ML, YT - 0.08, 0.6, 0.2, P("10", S(F5, 7.5, MUT)), wrap=False, check=False)
text(s, ML, YB - 0.24, 0.6, 0.2, P("3", S(F5, 7.5, MUT)), wrap=False, check=False)
text(s, ML, (YT + YB) / 2 - 0.1, 0.7, 0.4, [P("감정", S("med", 7.5, MUT)), P("점수", S("med", 7.5, MUT))], check=False)

# ══════════════════════════════════════════════════════════════════════
# 11 시그니처 순간 — 풀블리드 사진 슬롯
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[05 풀블리드 · 쇼피스 — 시그니처 순간] 둥근 모서리(0.3in) 대형 이미지 슬롯 위에 숫자 하나를 올립니다. 사진으로 바꿀 때는 하늘 도형에 그림 채우기를 하고 해·바다 줄·반사 도형을 지웁니다. 흰 글씨가 읽히도록 사진 왼쪽 위가 어두운 컷을 고릅니다.")
sunset(s, 0.3, 0.3, 12.733, 7.2, 5.15, 9.75, 4.95, 2.3, "dusk", label="IMAGE SLOT  ·  오션 스튜디오 테라스에서 본 앵강만, 15:07",
       photo_r=0.3, fade_left=True)
text(s, 0.95, 0.85, 6, 0.22, P([("SIGNATURE MOMENT", S(F6, 8.5, WHT, spc=2.6)), ("   ·   시그니처 순간", S("med", 8.5, WHT))]),
     wrap=False, check=False)
text(s, 0.75, 0.82, 6.5, 4.4, P([("7", S(F2, 300, WHT, spc=-6)), ("분", S("light", 60, WHT))], ls=0.86), wrap=False, check=False)
text(s, 0.95, 4.42, 6, 0.45, P("차에서 내려 바다를 보기까지", S("semi", 22, WHT, spc=-0.5)), wrap=False, check=False)
text(s, 0.95, 5.62, 5.1, 0.9, P("체크인 데스크를 두지 않는다. 컨시어지가 차량 옆에서 맞아 객실 테라스로 바로 안내하고, 웰컴 티를 내는 동안 태블릿으로 체크인을 끝낸다.",
                                 S("reg", 12, WHT), ls=1.5))

chapter("03", "3년 차에\n안정화되는 사업",
        f"RevPAR {RVP[Y3]:.0f}천 원, 총매출 {f1(TOT[Y3])}억 원, EBITDA 마진 {EM[Y3] * 100:.1f}%.",
        [("13", "RevPAR 램프업"), ("14", "5개년 손익"), ("15", "사업비와 재원")], False,
        "[03 장 간지 · 데이(코랄)] 1장과 같은 데이 간지입니다. 설명 문장에는 이 장에서 가장 중요한 숫자 2~3개를 넣고, 그 숫자는 본문 장의 값과 같아야 합니다.")

# ══════════════════════════════════════════════════════════════════════
# 13 히어로 차트 — 아치 막대 RevPAR
# ══════════════════════════════════════════════════════════════════════
cg = CAGR(RVP[0], RVP[4])
s = body(f"RevPAR는 1년 차 {RVP[0]:.0f}천 원에서 3년 차 {RVP[Y3]:.0f}천 원으로 올라\n경쟁 세트 최고치 289천 원을 넘어선다",
         "[02 본문 · 키커 헤드라인 — 아치 막대 히어로] 네이티브 세로 막대 위에 같은 색 원(지름 = 막대 폭)을 얹어 아치 머리를 만듭니다. 데이터를 바꾸면 원·값 라벨·ADR/점유율 줄을 bar_geom 좌표로 다시 맞춥니다. 강조 막대는 하나(안정화 연도)만 산호입니다.",
         "03", "THE NUMBERS", "RevPAR 램프업",
         "주: RevPAR = ADR × 점유율(천 원). 1년 차 = 2027.05–2028.04. 점선 = 경쟁 세트 최고 RevPAR(노을재 풀빌라 거제, 2025)\n출처: 오르담 스테이 사업계획 v3.2")
CX_, CY_, CWc, CHc = 0.7, 2.1, 9.5, 4.2
PL = (0.13, 0.12, 0.86, 0.76)
VMAX = 420
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX_, CY_, CWc, CHc, PL, 5, 67, VMAX)
ry = vy(289)
l_ = line(s, PX - 0.05, ry, PX + PW, ry, MUT, 0.75, dash="dash")
text(s, ML, ry - 0.3, PX - ML - 0.12, 0.6, [P("경쟁 세트 최고", S("med", 8, MUT), a="r"), P("289", S(F6, 11, MUT), a="r")], check=False)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("RevPAR(천 원)", [round(v) for v in RVP], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX_), E(CY_), E(CWc), E(CHc), cd).chart
chart_base(ch, 10, INK, face=F5, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 10, line=BRD, lw=1.0, face=F5)
pl = ch.plots[0]
pl.gap_width = 67
ser = pl.series[0]
fill_of(ser.format, TNT)
fill_of(ser.points[Y3].format, ACC)
chart_fonts(ch, ea="Pretendard", latin="Poppins")
for i, v in enumerate(RVP):
    col = ACC if i == Y3 else TNT
    oval(s, cc(i), vy(round(v)), bw, fill=col)
    top = vy(round(v)) - bw / 2
    text(s, cc(i) - 0.7, top - 0.48, 1.4, 0.42, P(f"{v:.0f}", S(F6 if i == Y3 else F5, 20, ACC if i == Y3 else INK, spc=-0.4), a="c"),
         wrap=False, check=False)
sx = PX + 2 * PW / 5
l_ = line(s, sx, PY + 0.25, sx, PY + PH, MUT, 0.75, dash="dot")
text(s, sx - 1.25, PY + 0.2, 1.17, 0.2, P("램프업", S("med", 8, MUT), a="r"), wrap=False, check=False)
text(s, sx + 0.08, PY + 0.2, 1.2, 0.2, P("안정화", S("semi", 8, ACC)), wrap=False, check=False)
for r, (lab, vals) in enumerate((("ADR 천 원", [f"{a}" for a in ADR]), ("점유율", [f"{o * 100:.0f}%" for o in OCC]))):
    y = 6.14 + r * 0.25
    text(s, ML, y, PX - ML - 0.12, 0.2, P(lab, S("med", 8, MUT), a="r"), wrap=False, check=False)
    for i, v in enumerate(vals):
        text(s, cc(i) - 0.5, y, 1.0, 0.2, P(v, S(F5, 9.5, ACC if i == Y3 else INK), a="c"), wrap=False, check=False)
line(s, ML, 6.11, PX + PW, 6.11, BRD, 0.5)
RX = 10.55
text(s, RX, 2.2, CR - RX, 0.2, P("STABILIZED  ·  3년 차", S(F6, 7.5, ACC, spc=1.6)), wrap=False, check=False)
text(s, RX, 2.42, CR - RX, 0.9, P([(f"{RVP[Y3]:.0f}", S(F3, 54, INK, spc=-2)), (" 천 원", S("reg", 12, INK))]), wrap=False, check=False)
text(s, RX, 3.32, CR - RX, 0.4, P(f"RevPAR = ADR {ADR[Y3]} × 점유율 {OCC[Y3] * 100:.0f}%", T_CAP, ls=1.3))
for i, (k, v) in enumerate([("객실 매출", f"{f1(ROOMS[Y3])}억 원"), ("총매출", f"{f1(TOT[Y3])}억 원"),
                            ("EBITDA", f"{f1(EBITDA[Y3])}억 원"), ("1→5년 차 CAGR", f"+{cg * 100:.1f}%")]):
    y = 3.9 + i * 0.5
    line(s, RX, y, CR, y, BRD, 0.75)
    text(s, RX, y + 0.13, 1.2, 0.24, P(k, S("reg", 9.5, MUT)), wrap=False, check=False)
    text(s, RX + 0.9, y + 0.1, CR - RX - 0.9, 0.28, P(v, S(F6, 12, ACC if i == 3 else INK), a="r"), wrap=False, check=False)

# ══════════════════════════════════════════════════════════════════════
# 14 5개년 손익 표
# ══════════════════════════════════════════════════════════════════════
s = body(f"3년 차 총매출 {f1(TOT[Y3])}억 원, EBITDA {f1(EBITDA[Y3])}억 원 — EBITDA 마진은\n1년 차 {EM[0] * 100:.1f}%에서 3년 차 {EM[Y3] * 100:.1f}%로 오른다",
         "[02 본문 · 키커 헤드라인 — 5개년 손익] 네이티브 표입니다. 안정화 연도 열 하나만 표면색 음영과 산호 머리글을 씁니다. 소계 행은 SemiBold, 비율 행은 회색으로 낮춥니다. 숫자를 바꾸면 RevPAR·도넛·투자 제안 장의 같은 값도 함께 고칩니다.",
         "03", "THE NUMBERS", "5개년 손익",
         "주: 억 원, 운영 연차 기준(1년 차 = 2027.05–2028.04). 수수료·적립·보험 = 운영수수료 매출 3% + FF&E 적립 3% + 보험·재산세 연 1.8억 원. 반올림 차이 있음\n출처: 오르담 스테이 사업계획 v3.2")
pp = lambda a, b: f"+{(b - a) * 100:.1f}%p"
pc = lambda a, b: f"+{CAGR(abs(a), abs(b)) * 100:.1f}%"
ROWS = [("점유율", [f"{o * 100:.1f}%" for o in OCC], pp(OCC[0], OCC[4]), "m"),
        ("ADR (천 원)", [f"{a}" for a in ADR], pc(ADR[0], ADR[4]), "n"),
        ("RevPAR (천 원)", [f"{r:.0f}" for r in RVP], pc(RVP[0], RVP[4]), "n"),
        ("객실 매출", [f1(v) for v in ROOMS], pc(ROOMS[0], ROOMS[4]), "n"),
        ("식음 매출", [f1(v) for v in FB], pc(FB[0], FB[4]), "n"),
        ("웰니스·체험 매출", [f1(v) for v in WL], pc(WL[0], WL[4]), "n"),
        ("총매출", [f1(v) for v in TOT], pc(TOT[0], TOT[4]), "b"),
        ("영업비용", [num(-v) for v in OPEX], pc(OPEX[0], OPEX[4]), "n"),
        ("GOP", [f1(v) for v in GOP], pc(GOP[0], GOP[4]), "b"),
        ("GOP 마진", [f"{g * 100:.1f}%" for g in GOPM], pp(GOPM[0], GOPM[4]), "m"),
        ("수수료·적립·보험", [num(-v) for v in BELOW], pc(BELOW[0], BELOW[4]), "n"),
        ("EBITDA", [f1(v) for v in EBITDA], pc(EBITDA[0], EBITDA[4]), "b"),
        ("EBITDA 마진", [f"{m * 100:.1f}%" for m in EM], pp(EM[0], EM[4]), "m")]
cw = [2.15] + [0.98] * 5 + [1.15]
rh = [0.36] + [0.3] * len(ROWS)
tb = Table(s, ML, 2.1, cw, rh)
for j, h_ in enumerate(["구분"] + YRS + ["1→5년 차"]):
    me = j == Y3 + 1
    tb.cell(0, j, P(h_, S("semi" if me else "med", 8.5, ACC if me else MUT), a="l" if j == 0 else "r"), anchor="b", mb=0.05)
tb.hline(0, INK, 1.0)
for r, (lab, vals, g_, kind) in enumerate(ROWS, start=1):
    bold = kind == "b"
    mut = kind == "m"
    st = S("semi" if bold else "reg", 10, MUT if mut else INK)
    stn = S(F6 if bold else F4, 9.5 if mut else 10, MUT if mut else INK)
    tb.cell(r, 0, P(lab, st), ml=0.06 if not mut else 0.2)
    for j, v in enumerate(vals):
        stv = stn if j != Y3 else S(F6 if bold else F5, stn["s"], ACC if bold else stn["c"])
        tb.cell(r, j + 1, P(v, stv, a="r"))
    tb.cell(r, 6, P(g_, S(F5, 9, MUT), a="r"))
    tb.hline(r, INK if lab in ("영업비용", "수수료·적립·보험") else BRD, 0.75 if lab in ("영업비용", "수수료·적립·보험") else 0.5)
    tb.fill(r, Y3 + 1, SUR)
tb.fill(0, Y3 + 1, SUR)
tb.finalize()
RX = 9.55
text(s, RX, 2.18, CR - RX, 0.2, P("KEY ASSUMPTIONS  ·  핵심 가정", S(F6, 7.5, ACC, spc=1.4)), wrap=False, check=False)
ASM = [(f"점유율 3년 차 {OCC[Y3] * 100:.0f}%", f"경쟁 4곳 평균 {avg_occ * 100:.0f}%보다 6%p 높다. 겨울 웰니스 패키지로 비수기를 채운 값이다."),
       (f"ADR 연 {CAGR(ADR[0], ADR[4]) * 100:.1f}% 상승", "개관 첫해는 할인 판매 비중 30%, 3년 차부터 15%로 낮춘다."),
       ("식음 35~38%, 웰니스 10~12%", "객실 매출 대비 비율. 디너 포함 요금과 스파 패키지가 비율을 지탱한다."),
       (f"5년 차 EBITDA {f1(EBITDA[4])}억 원", f"총사업비 {TCOST}억 원 대비 수익률 {EBITDA[4] / TCOST * 100:.1f}%.")]
for i, (h_, d_) in enumerate(ASM):
    y = 2.5 + i * 1.0
    line(s, RX, y, CR, y, INK if i == 0 else BRD, 0.75)
    text(s, RX, y + 0.1, CR - RX, 0.26, P(h_, S("semi", 11, INK)))
    text(s, RX, y + 0.38, CR - RX, 0.56, P(d_, S("reg", 9.5, MUT), ls=1.35))

# ══════════════════════════════════════════════════════════════════════
# 15 사업비와 재원 — 둥근 누적 가로 막대
# ══════════════════════════════════════════════════════════════════════
s = body(f"총사업비 {TCOST}억 원 중 건축·조경이 {COST[1][1] / TCOST * 100:.0f}%이고,\n지분 {EQ}억 원은 그룹과 파트너가 절반씩 낸다",
         "[02 본문 · 키커 헤드라인 — 사용·조달 막대] 네이티브 누적 가로 막대 1개 차트입니다(계열 7개, 각 범주에 해당 계열만 값). 양 끝 원 두 개가 알약 모양을 만들고, 라벨은 막대 위에 얹습니다. 값이 바뀌면 원 위치와 라벨 x를 bar_geom으로 다시 계산합니다.",
         "03", "THE NUMBERS", "사업비와 재원",
         "주: 억 원, 부가세 제외. 대출 금리 5.2%, 만기 7년 가정. 제안 대상 = 파트너 지분\n출처: 오르담 스테이 사업계획 v3.2, 대주단 조건 협의안(가상)")
SRC_ = [("선순위 대출", LOAN, TNT), ("그룹 지분", EQ_G, CO2), ("파트너 지분", EQ_P, ACC)]
USE_ = [(n_, v, c) for (n_, v), c in zip(COST, (CO2, TNT, CO2, BRD))]
CX_, CY_, CWc, CHc = 0.7, 2.15, 11.933, 3.35
PL = (0.13, 0.06, 0.85, 0.88)
VMAX = 560
cc, bh, vx, (PX, PY, PW, PH) = bar_geom(CX_, CY_, CWc, CHc, PL, 2, 90, VMAX, horizontal=True)
cd = CategoryChartData()
cd.categories = ["사용", "조달"]
for n_, v, c in USE_:
    cd.add_series(n_, [v, 0], number_format="0")
for n_, v, c in SRC_:
    cd.add_series(n_, [0, v], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, E(CX_), E(CY_), E(CWc), E(CHc), cd).chart
chart_base(ch, 9, MUT, face=F4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, visible=False)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 90
pl.overlap = 100
for sr, (_, _, c) in zip(pl.series, USE_ + SRC_):
    fill_of(sr.format, c, line=WHT, lw=1.5)
chart_fonts(ch, ea="Pretendard", latin="Poppins")
for r, (grp, en, segs) in enumerate((("사용", "USES", USE_), ("조달", "SOURCES", SRC_))):
    yc = cc(r)
    oval(s, vx(0), yc, bh, fill=segs[0][2])
    oval(s, vx(TCOST), yc, bh, fill=segs[-1][2])
    text(s, ML, yc - 0.3, PX - ML - 0.55, 0.2, P(en, S(F6, 7.5, ACC, spc=1.8)), wrap=False, check=False)
    text(s, ML, yc - 0.08, PX - ML - 0.55, 0.36, P([(grp, S("semi", 13, INK)), (f"  {TCOST}억", S(F5, 11, MUT))]), wrap=False, check=False)
    acc_ = 0
    for n_, v, c in segs:
        x0 = vx(acc_)
        l_ = line(s, x0, yc - bh / 2 - 0.5, x0, yc - bh / 2 - 0.06, INK if c == ACC else WG, 0.75)
        text(s, x0 + 0.06, yc - bh / 2 - 0.54, 2.2, 0.2, P(n_, S("med", 8.5, ACC if c == ACC else MUT)), wrap=False, check=False)
        text(s, x0 + 0.06, yc - bh / 2 - 0.34, 2.2, 0.28, P([(f"{v}", S(F6, 14, ACC if c == ACC else INK)),
                                                            (f"  {v / TCOST * 100:.1f}%", S(F4, 8.5, MUT))]), wrap=False, check=False)
        acc_ += v
TERMS = [("선순위 대출", f"{LOAN}억 원 · LTC {LOAN / TCOST * 100:.1f}% · 금리 5.2% · 7년", f"연 이자 {INT:.1f}억 원, 3년 차 EBITDA의 {INT / EBITDA[Y3] * 100:.0f}%"),
         ("지분", f"{EQ}억 원 · 그룹 {EQ_G}억 / 파트너 {EQ_P}억", "지분율 50 : 50, 이사회 2석씩"),
         ("집행 순서", "지분 선투입 → 대출 인출", "착공(2026.03) 전 지분 100% 납입, 이후 공정률에 맞춰 대출 인출")]
for i, (k, v, d_) in enumerate(TERMS):
    x = ML + i * 4.03
    line(s, x, 5.72, x + 3.8, 5.72, INK if i == 1 else BRD, 0.75)
    text(s, x, 5.8, 3.8, 0.2, P(k, S("med", 8.5, MUT)), wrap=False, check=False)
    text(s, x, 6.02, 3.8, 0.26, P(v, S("semi", 10.5, INK)))
    text(s, x, 6.3, 3.8, 0.4, P(d_, S("reg", 9, MUT), ls=1.3))

chapter("04", "같은 금액,\n같은 지분",
        f"그룹과 파트너가 {EQ_G}억 원씩 출자하고, 2027년 5월 1일 문을 연다.",
        [("17", "투자 구조"), ("18", "개관 일정"), ("19", "투자 제안")], True,
        "[04 장 간지 · 나이트(차콜)] 마지막 장 간지입니다. 투자 제안의 핵심 조건을 설명 문장 한 줄에 담습니다. 노을 아치의 해는 수평선에 걸쳐 두어 '마무리'의 느낌을 줍니다.")

# ══════════════════════════════════════════════════════════════════════
# 17 투자 구조도
# ══════════════════════════════════════════════════════════════════════
s = body(f"오르담남해 PFV에 그룹과 파트너가 {EQ_G}억 원씩 출자하고,\n운영은 오르담 매니지먼트가 15년 위탁 계약으로 맡는다",
         "[02 본문 · 키커 헤드라인 — 투자 구조도] 노드는 반경 0.21in 둥근 카드, 연결선은 2pt 산호 둥근 끝 선입니다. 강조 노드(PFV) 하나만 산호 채움입니다. 제안 대상 노드에는 산호 외곽선과 '제안 대상' 라벨을 붙입니다.",
         "04", "PARTNERSHIP", "투자 구조",
         "주: PFV = 프로젝트금융투자회사(가칭). 금액은 억 원. 운영위탁 수수료는 매출의 3%\n출처: 오르담 스테이 투자구조안 v2(가상)")


def node(x, y, w, h, kicker, title, sub, kind="n"):
    fill = ACC if kind == "key" else SUR
    c = card(s, x, y, w, h, fill=fill, r=0.21, line=ACC if kind == "me" else None, lw=1.5)
    tc = WHT if kind == "key" else INK
    mc = WHT if kind == "key" else MUT
    text(s, x + 0.22, y + 0.14, w - 0.44, 0.18, P(kicker, S(F6, 7, WHT if kind == "key" else ACC, spc=1.6)), wrap=False, check=False)
    text(s, x + 0.22, y + 0.34, w - 0.44, 0.3, P(title, S("semi", 13, tc, spc=-0.2)))
    text(s, x + 0.22, y + 0.64, w - 0.44, 0.24, P(sub, S("reg", 9, mc)))


NY1, NY2, NY3 = 2.2, 3.85, 5.55
node(3.1, NY1, 2.2, 0.95, "SPONSOR", "오르담 스테이", f"출자 {EQ_G}억 원 · 50%")
node(5.6, NY1, 2.2, 0.95, "PARTNER", "전략적 파트너", f"출자 {EQ_P}억 원 · 50%", kind="me")
pill(s, 6.86, NY1 - 0.15, 0.82, 0.24, ACC)
text(s, 6.86, NY1 - 0.15, 0.82, 0.24, P("제안 대상", S("semi", 8, WHT), a="c"), anchor="m", wrap=False, check=False)
node(3.35, NY2, 4.2, 1.0, "SPV", "오르담남해 PFV (가칭)", f"총사업비 {TCOST}억 원 · 자본금 {EQ}억 원", kind="key")
node(ML, NY2, 2.0, 1.0, "LENDER", "선순위 대주단", f"대출 {LOAN}억 원 · LTC {LOAN / TCOST * 100:.1f}%")
node(8.2, NY2, 2.25, 1.0, "OPERATOR", "오르담 매니지먼트", "운영위탁 15년 · 매출 3%")
node(3.35, NY3, 4.2, 0.95, "ASSET", f"오르담 남해 리조트 {KEYS}실", "대지 21,400m² · 연면적 9,800m²")
for x_ in (4.2, 6.7):
    rline(s, x_, NY1 + 0.95, x_, NY2, tail="triangle")
    text(s, x_ + 0.1, NY1 + 1.12, 1.0, 0.2, P("출자", S("med", 8, ACC)), wrap=False, check=False)
rline(s, ML + 2.0, NY2 + 0.5, 3.35, NY2 + 0.5, tail="triangle")
text(s, ML + 2.05, NY2 + 0.25, 0.7, 0.2, P("대출", S("med", 8, ACC)), wrap=False, check=False)
rline(s, 7.55, NY2 + 0.5, 8.2, NY2 + 0.5, tail="triangle")
text(s, 7.6, NY2 + 0.25, 0.7, 0.2, P("위탁", S("med", 8, ACC)), wrap=False, check=False)
rline(s, 5.45, NY2 + 1.0, 5.45, NY3, tail="triangle")
text(s, 5.55, NY2 + 1.17, 0.7, 0.2, P("소유", S("med", 8, ACC)), wrap=False, check=False)
capr(poly(s, [(9.33, NY2 + 1.0), (9.33, NY3 + 0.47), (7.62, NY3 + 0.47)], line=ACC, lw=2.0, closed=False))
poly(s, [(7.55, NY3 + 0.47), (7.68, NY3 + 0.4), (7.68, NY3 + 0.54)], fill=ACC)
text(s, 9.43, NY3 + 0.1, 0.9, 0.2, P("운영", S("med", 8, ACC)), wrap=False, check=False)
GX = 10.95
text(s, GX, 2.2, CR - GX, 0.2, P("GOVERNANCE", S(F6, 7.5, ACC, spc=1.6)), wrap=False, check=False)
GOV = [("이사회", "4석 · 그룹 2, 파트너 2"), ("만장일치 사항", "추가 차입, 운영사 교체, 자산 매각"),
       ("배당", "지분율대로 연 1회"), ("운영 보고", "월간 KPI, 분기 이사회")]
for i, (k, v) in enumerate(GOV):
    y = 2.5 + i * 0.95
    line(s, GX, y, CR, y, INK if i == 0 else BRD, 0.75)
    text(s, GX, y + 0.1, CR - GX, 0.22, P(k, S("semi", 10.5, INK)))
    text(s, GX, y + 0.36, CR - GX, 0.5, P(v, S("reg", 9, MUT), ls=1.35))

# ══════════════════════════════════════════════════════════════════════
# 18 개관 로드맵
# ══════════════════════════════════════════════════════════════════════
s = body("2026년 3월 착공해 14개월 뒤인\n2027년 5월 1일 그랜드 오픈한다",
         "[02 본문 · 키커 헤드라인 — 개관 로드맵] 월 단위 21칸(2025.10–2027.06) 위에 업무 줄 5개를 알약 막대로 그립니다. 임계 경로(건축 공사) 하나만 산호, 나머지는 옅은 산호입니다. 마일스톤은 위쪽 축의 점으로, 그랜드 오픈만 채운 점입니다.",
         "04", "PARTNERSHIP", "개관 일정",
         "주: 일정은 인허가 완료(2026.02) 기준. 직원 52명(객실당 0.81명) 채용은 개관 3개월 전 완료\n출처: 오르담 스테이 개발본부 마스터 일정 v4")
TX0, NM = 2.75, 21
MW = (CR - TX0) / NM
mx = lambda m: TX0 + m * MW                 # m = 2025.10 기준 개월(소수 = 월 내 위치)
AXY = 2.98
rline(s, TX0, AXY, CR, AXY, BRD, 2.0)
MS = [(3 + 29 / 31, "파트너 투자 확정", "2026.01.30", "r"), (5 + 1 / 31, "착공", "2026.03.02", "l"),
      (12.5, "골조 완료", "2026.10", "l"), (18 + 9 / 30, "소프트 오픈", "2027.04.10", "r"), (19, "그랜드 오픈", "2027.05.01", "l")]
for m, nm, dt, side in MS:
    x = mx(m)
    go = nm == "그랜드 오픈"
    if go:
        oval(s, x, AXY, 0.4, fill=ACC, alpha=0.2)
        oval(s, x, AXY, 0.2, fill=ACC)
    else:
        oval(s, x, AXY, 0.15, fill=WHT, line=ACC, lw=2.25)
    bx = x - 1.72 if side == "r" else x - 0.06
    text(s, bx, AXY - 0.62, 1.78, 0.24, P(nm, S("semi", 10, ACC if go else INK), a="r" if side == "r" else "l"), wrap=False, check=False)
    text(s, bx, AXY - 0.38, 1.78, 0.2, P(dt, S(F5, 8, MUT), a="r" if side == "r" else "l"), wrap=False, check=False)
for m in range(NM):
    mon = (10 + m - 1) % 12 + 1
    text(s, mx(m), AXY + 0.13, MW, 0.18, P(f"{mon}", S(F5, 7, MUT), a="c"), wrap=False, check=False)
    if mon == 1 or m == 0:
        yr = 2025 + (m + 9) // 12
        text(s, mx(m) + 0.04, AXY + 0.32, 0.8, 0.18, P(f"{yr}", S(F6, 8, INK, spc=0.6)), wrap=False, check=False)
        if m:
            line(s, mx(m), AXY + 0.12, mx(m), 6.55, BRD, 0.75)
LANES = [("설계·인허가", "2025.10–2026.02", 0, 5, "5개월"), ("건축 공사", "2026.03–2027.01", 5, 16, "11개월 · 임계 경로"),
         ("인테리어·FF&E", "2026.11–2027.03", 13, 18, "5개월"), ("채용·교육", "2026.12–2027.04 · 52명", 14, 19, "5개월"),
         ("사전 판매·PR", "2027.01–2027.05", 15, 20, "5개월")]
for i, (nm, per, a, b, dur) in enumerate(LANES):
    y = 3.72 + i * 0.58
    crit = i == 1
    text(s, ML, y, TX0 - ML - 0.1, 0.24, P(nm, S("semi", 11, ACC if crit else INK)))
    text(s, ML, y + 0.26, TX0 - ML - 0.1, 0.2, P(per, S("reg", 8, MUT)))
    pill(s, mx(a) + 0.03, y + 0.12, mx(b) - mx(a) - 0.06, 0.22, ACC if crit else TNT)
    text(s, mx(b) + 0.06, y + 0.12, 1.7, 0.22, P(dur, S(F5 if not crit else F6, 8, ACC if crit else MUT)), anchor="m", wrap=False, check=False)
    if i < len(LANES) - 1:
        line(s, ML, y + 0.53, CR, y + 0.53, BRD, 0.5)
gl = line(s, mx(19), AXY + 0.1, mx(19), 6.55, ACC, 1.0, dash="dash")

# ══════════════════════════════════════════════════════════════════════
# 19 투자 제안 — 큰 숫자 (코랄 풀블리드)
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[05 풀블리드 · 쇼피스 — 투자 제안] 코랄 풀블리드에 요청 금액 하나를 220pt로 둡니다. 오른쪽 조건 4줄은 앞 장의 수치(지분·대출·현금수익률·일정)와 같아야 합니다. 각주의 계산식을 지우지 않습니다.")
bg(s, ACC)
ripple(s, 0.7, 1.45, 6.1, 9.3, n=4, step=0.24, color=WHT, alphas=(0.42, 0.28, 0.17, 0.09))
arch(s, 0.7, 1.45, 6.1, 9.3 - 1.45, grad=[(0, WHT, 0.22), (0.6, WHT, 0.05), (1, WHT, 0.0)])
text(s, ML, 0.62, 6, 0.22, P([("THE ASK", S(F6, 8.5, WHT, spc=2.6)), ("   ·   투자 제안", S("med", 8.5, WHT))]), wrap=False, check=False)
text(s, 0.62, 1.55, 7.6, 3.6, P([(f"{EQ_P}", S(F2, 220, WHT, spc=-8)), ("억 원", S("light", 40, WHT))], ls=0.88), wrap=False, check=False)
text(s, 0.95, 4.95, 6.2, 0.4, P(f"오르담남해 PFV 지분 50%", S("semi", 20, WHT, spc=-0.4)), wrap=False, check=False)
text(s, 0.95, 5.42, 6.2, 0.3, P("2026년 1월 30일 투자 확정 · 2027년 5월 1일 개관", S("reg", 12, WHT)), wrap=False, check=False)
TX = 8.35
ASK = [("EQUITY", "지분율 50% · 이사회 2석", f"그룹과 같은 금액({EQ_G}억 원), 같은 권리"),
       ("CASH YIELD", f"{COC[Y3] * 100:.1f}% → {COC[4] * 100:.1f}%", "예상 지분 현금수익률, 3년 차 → 5년 차"),
       ("LEVERAGE", f"대출 {LOAN}억 원 · LTC {LOAN / TCOST * 100:.1f}%", f"금리 5.2% 가정, 연 이자 {INT:.1f}억 원"),
       ("TIMELINE", "착공 2026.03 · 개관 2027.05", "착공 전 지분 100% 납입")]
for i, (k, v, d_) in enumerate(ASK):
    y = 1.5 + i * 1.12
    l_ = line(s, TX, y, CR, y, WHT, 0.75)
    line_alpha(l_, 0.6 if i else 1.0)
    text(s, TX, y + 0.12, CR - TX, 0.18, P(k, S(F6, 7.5, WHT, spc=1.8)), wrap=False, check=False)
    text(s, TX, y + 0.34, CR - TX, 0.36, P(v, S(F6, 17, WHT, spc=-0.3)), wrap=False, check=False)
    text(s, TX, y + 0.72, CR - TX, 0.24, P(d_, S("reg", 10, WHT)))
text(s, ML, 6.98, 9.5, 0.2, P(f"현금수익률 = (EBITDA − 이자비용 {INT:.1f}억 원) ÷ 지분 {EQ}억 원. 세전·원금 상환 전, 가상 추정", S("reg", 8, WHT)),
     wrap=False, check=False)

# ══════════════════════════════════════════════════════════════════════
# 20 뒤표지
# ══════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[05 풀블리드 · 쇼피스 — 뒤표지] 표지 아치를 왼쪽으로 옮기고 해를 수평선에 반쯤 걸쳐 '하루의 끝'으로 닫습니다. 문의처·문서 번호·등급 3줄만 남깁니다.")
ripple(s, 0.7, 0.9, 5.0, 9.3)
sunset(s, 0.7, 0.9, 5.0, 9.3, 5.35, 3.2, 5.42, 1.35, "dusk", label="IMAGE SLOT  ·  해 질 녘 풀빌라 데크")
brand(s, CR, 0.58)
text(s, 6.6, 1.95, 6, 0.22, P("THANK YOU  ·  ORDAM STAY", T_KICK), wrap=False, check=False)
text(s, 6.6, 2.35, 6.0, 2.0, P("바다가 보이는 방에서\n다음 이야기를\n이어 가겠습니다", S(F6, 34, INK, spc=-1.0), ls=1.16))
BACK = [("CONTACT", "오르담 스테이 개발본부 투자협력팀 · partners@ordam.example"),
        ("DOCUMENT", "ORD-NH-IM-2026-12 · v1.0 · 2026년 12월"),
        ("CLASSIFICATION", "대외비 — 수신 파트너 한정, 외부 배포 금지")]
for i, (k, v) in enumerate(BACK):
    y = 5.0 + i * 0.55
    line(s, 6.6, y, CR, y, INK if i == 0 else BRD, 0.75)
    text(s, 6.6, y + 0.12, 1.5, 0.18, P(k, S(F6, 7, MUT, spc=1.4)), wrap=False, check=False)
    text(s, 8.2, y + 0.1, CR - 8.2, 0.26, P(v, S("reg", 10, INK)))

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
NAMES = ["cover", "contents", "market-gap-number", "chapter-day-01", "catchment-arches", "seasonality-line",
         "chapter-night-02", "room-mix-donut", "comp-set-table", "guest-journey-curve", "signature-moment",
         "chapter-day-03", "revpar-hero-arches", "pnl-five-year", "sources-uses-pills", "chapter-night-04",
         "deal-structure", "opening-roadmap", "investment-ask", "back-cover"]
assert len(NAMES) == len(D.prs.slides), (len(NAMES), len(D.prs.slides))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 3, 11, 13, 10, 19], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
