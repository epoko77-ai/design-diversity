# -*- coding: utf-8 -*-
"""ppt-editorial-product-deck v5 — 단일 제품 런칭 브리핑 네이티브 템플릿 (온새 R1, 가상)."""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.chart import XL_AXIS_CROSSES
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json 그대로 + 같은 계열 명도 단계) ──────────────────
BG, SURF, INK, MUTED, ACC, LINE = "F7F4EE", "FCFAF5", "1F1B16", "7A7164", "B5503A", "DAD3C4"
NEU, SER2 = "C8BFAD", "9B917F"                    # 원본 chart.neutral_bar / data_series2
WALL, FLOOR = "EFE9DE", "E3DCCD"                  # 크림·보더 계열 중간 단계(스튜디오 벽·바닥)
ACC_D, ACC_DD, ACC_T, ACC_TT = "9A4230", "7E3426", "C46A55", "E9C8BC"   # 테라코타 명도 단계
INK2, INK3 = "2C2721", "4A433A"                   # 잉크 명도 단계(다크 장 면·헤어라인)

D = Deck({"name": "Editorial Product v5",
          "colors": {"dk1": INK, "lt1": SURF, "dk2": MUTED, "lt2": BG,
                     "accent1": ACC, "accent2": SER2, "accent3": NEU, "accent4": LINE,
                     "accent5": ACC_D, "accent6": INK3, "hlink": ACC, "folHlink": MUTED},
          "major": "Source Serif 4 SemiBold", "minor": "Pretendard"})

SER6 = face("sourceserif4", 600, ea="notoserifkr")
SER4 = face("sourceserif4", 400, ea="notoserifkr")
SER3 = face("sourceserif4", 300, ea="notoserifkr")

L_STUDIO, L_BODY, L_DIV, L_FULL, L_DARK = ("01 표지 · 스튜디오", "02 본문 · 세리프 헤딩",
                                           "03 간지 · 테라코타", "04 전면 · 크림", "05 본문 · 잉크")
D.keep_layouts({0: L_STUDIO, 1: L_DARK, 2: L_DIV, 5: L_BODY, 6: L_FULL})
MX, CW, W, H = 0.8, 11.733, 13.333, 7.5
DOC = "ONSAE R1 — PARTNER BRIEFING · 2027.01"


def phs(target, t):
    return [p for p in target.placeholders if p.placeholder_format.type == t]


# ── 레이아웃 ──────────────────────────────────────────────────────────────
bg(D.prs.slide_master, BG)
bg(D.layouts[L_STUDIO], WALL)
bg(D.layouts[L_DIV], ACC)
bg(D.layouts[L_DARK], INK)
for name, lo in D.layouts.items():
    for ph in list(lo.placeholders):
        t = ph.placeholder_format.type
        keep = {L_STUDIO: (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE),
                L_DIV: (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.BODY),
                L_BODY: (PP_PLACEHOLDER.TITLE,), L_DARK: (PP_PLACEHOLDER.TITLE,), L_FULL: ()}[name]
        if t not in keep:
            ph._element.getparent().remove(ph._element)

style_placeholder(phs(D.layouts[L_STUDIO], PP_PLACEHOLDER.CENTER_TITLE)[0], 0.8, 1.55, 5.9, 2.1, 58, SER6, INK,
                  spc=-2.0, ls=1.05, anchor="t", prompt="흙으로 구운\n라디오, R1")
style_placeholder(phs(D.layouts[L_STUDIO], PP_PLACEHOLDER.SUBTITLE)[0], 0.8, 3.78, 5.6, 0.7, 14, "reg", MUTED,
                  ls=1.45, anchor="t", prompt="제품명 — 한 줄 설명")
style_placeholder(phs(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], MX, 0.80, CW, 0.92, 28, SER6, INK,
                  spc=-0.6, ls=1.1, anchor="t", prompt="결론 문장 헤드라인, 최대 2줄")
style_placeholder(phs(D.layouts[L_DARK], PP_PLACEHOLDER.TITLE)[0], MX, 0.80, CW, 0.92, 28, SER6, BG,
                  spc=-0.6, ls=1.1, anchor="t", prompt="결론 문장 헤드라인, 최대 2줄")
style_placeholder(phs(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], 7.75, 1.32, 4.78, 1.0, 48, SER6, BG,
                  spc=-1.5, ls=1.05, anchor="t", prompt="장 제목")
style_placeholder(phs(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], 7.75, 2.5, 4.6, 1.3, 13.5, "reg", BG,
                  ls=1.5, anchor="t", prompt="이 장의 요지 2~3줄")

sc = D.scratch()


def rule(target_shapes_slide, y, col, x1=MX, x2=MX + CW):
    a = line(target_shapes_slide, x1, y, x2, y, col, 0.75)
    b = box(target_shapes_slide, x1, y - 0.0125, 0.12, 0.025, fill=ACC)
    return [a, b]


def footer_to(layout, ncol, lcol, label=True):
    D.move_to_layout(D.field_box(sc.shapes, MX, 6.98, 0.45, 0.2, S("semi", 9, ncol), align="l"), layout)
    if label:
        D.move_to_layout(text(sc, 1.25, 7.0, 4.6, 0.2, P(DOC, S("med", 8, lcol, spc=1.2)), check=False), layout)


for sh in rule(sc, 1.80, LINE):
    D.move_to_layout(sh, L_BODY)
for sh in rule(sc, 1.80, INK3):
    D.move_to_layout(sh, L_DARK)
fl = box(sc, 0, 5.62, W, H - 5.62, fill=FLOOR)
D.move_to_layout(fl, L_STUDIO)
footer_to(L_BODY, INK, MUTED)
footer_to(L_DARK, BG, SER2)
D.move_to_layout(D.field_box(sc.shapes, 12.08, 6.98, 0.45, 0.2, S("semi", 9, BG), align="r"), L_DIV)
footer_to(L_FULL, INK, MUTED)


# ── 공통 헬퍼 ─────────────────────────────────────────────────────────────
def title(s, txt, col=INK, size=28, w=CW, h=0.92):
    p = P(txt, S(SER6, size, col, spc=-0.6), ls=1.1)
    fill_tf(s.shapes.title.text_frame, [p])
    _check_fit([p], w, h, label="title")


def kicker(s, txt, col=MUTED, x=MX, y=0.5, w=10):
    return text(s, x, y, w, 0.22, P(txt, S("med", 9, col, spc=1.6)))


def src(s, txt, col=MUTED):
    return text(s, 6.0, 6.93, 6.533, 0.42, P(txt, S("reg", 8, col), a="r", ls=1.25))


def dim_h(s, x1, x2, y, label, col=INK, lc=None, size=9.5, above=True, f=None, tick=0.10):
    line(s, x1, y, x2, y, col, 0.6)
    for xx in (x1, x2):
        line(s, xx, y - tick / 2, xx, y + tick / 2, col, 0.6)
    st = S(f or SER4, size, lc or col, spc=0.3)
    hh = size / 72 * 1.35
    if label:
        wl = text_fit_w(P(label, st)) + 0.12
        text(s, (x1 + x2) / 2 - wl / 2 - 0.2, (y - 0.04 - hh) if above else (y + 0.04), wl + 0.4, hh, P(label, st, a="c"), check=False, wrap=False)


def dim_v(s, x, y1, y2, label, col=INK, lc=None, size=9.5, right=True, f=None, tick=0.10):
    line(s, x, y1, x, y2, col, 0.6)
    for yy in (y1, y2):
        line(s, x - tick / 2, yy, x + tick / 2, yy, col, 0.6)
    st = S(f or SER4, size, lc or col, spc=0.3)
    hh = size / 72 * 1.35
    if label:
        wl = text_fit_w(P(label, st)) + 0.12
        cx = x + (0.06 + hh / 2) * (1 if right else -1)
        text(s, cx - wl / 2 - 0.2, (y1 + y2) / 2 - hh / 2, wl + 0.4, hh, P(label, st, a="c"), check=False, rot=270, wrap=False)


def dot(s, cx, cy, d, col, alpha=None):
    o = box(s, cx - d / 2, cy - d / 2, d, d, fill=col, shape="oval")
    if alpha is not None:
        set_fill(o, col, alpha=alpha)
    return o


def chip(s, x, y, col, d=0.13, edge=None):
    return box(s, x, y, d, d, fill=col, line=edge, lw=0.5)


# ── 제품 정물: 온새 R1 정면도 (네이티브 도형) ─────────────────────────────
FIN = {
    "cream": dict(body=SURF, edge=NEU, seam=LINE, dots=MUTED, da=0.55, window=BG, tick=MUTED,
                  dial=ACC, dialedge=ACC_D, ind=SURF, needle=ACC, base=SER2),
    "terra": dict(body=ACC, edge=ACC_D, seam=ACC_D, dots=INK, da=0.42, window=ACC_T, tick=ACC_DD,
                  dial=SURF, dialedge=LINE, ind=ACC, needle=INK, base=SER2),
    "ink": dict(body=INK, edge=INK, seam=INK3, dots=SER2, da=0.6, window=INK2, tick=SER2,
                dial=LINE, dialedge=NEU, ind=ACC, needle=ACC, base=SER2),
}


def radio(s, x, y, w, fin="cream", detail=True, outline=None):
    f = FIN.get(fin, FIN["cream"])
    H_ = w * 212 / 286
    hb = H_ * 0.06
    bh = H_ - hb
    F = (lambda k: None) if outline else (lambda k: f[k])
    L = (lambda k: outline) if outline else (lambda k: f[k])
    box(s, x + 0.05 * w, y + bh, 0.9 * w, hb, fill=F("base"), line=outline, lw=0.75)
    box(s, x, y, w, bh, fill=F("body"), line=L("edge"), lw=0.75, shape="round", adj=[0.045 * w / bh])
    line(s, x + 0.02 * w, y + 0.15 * bh, x + 0.98 * w, y + 0.15 * bh, L("seam"), 0.75)
    gx, gy, Dg = x + 0.30 * w, y + 0.565 * bh, 0.66 * bh
    box(s, gx - Dg / 2, gy - Dg / 2, Dg, Dg, line=L("seam"), lw=0.75, shape="oval")
    n = 0
    if detail:
        sp, dd = Dg / 14, Dg / 14 * 0.45
        for i in range(-7, 8):
            for j in range(-7, 8):
                if math.hypot(i, j) <= 6.45:
                    dot(s, gx + i * sp, gy + j * sp, dd, outline or f["dots"], alpha=0.55 if outline else f["da"])
                    n += 1
    else:
        dot(s, gx, gy, Dg * 0.9, outline or f["dots"], alpha=0.25 if outline else f["da"] * 0.45)
    wx, wy, ww, wh = x + 0.60 * w, y + 0.25 * bh, 0.31 * w, 0.085 * bh
    box(s, wx, wy, ww, wh, fill=F("window"), line=L("seam"), lw=0.5)
    if detail:
        for k in range(11):
            tx = wx + ww * (0.07 + 0.86 * k / 10)
            tl = wh * (0.42 if k % 5 == 0 else 0.26)
            line(s, tx, wy + wh * 0.84 - tl, tx, wy + wh * 0.84, L("tick"), 0.5)
    line(s, wx + ww * 0.42, wy + wh * 0.12, wx + ww * 0.42, wy + wh * 0.88, ACC if outline else f["needle"], 1.25)
    dcx, dcy, Dd = x + 0.765 * w, y + 0.63 * bh, 0.36 * bh
    if detail:
        for k in range(24):
            a = 2 * math.pi * k / 24
            r1, r2 = Dd * 0.57, Dd * (0.68 if k % 6 == 0 else 0.63)
            line(s, dcx + r1 * math.cos(a), dcy - r1 * math.sin(a), dcx + r2 * math.cos(a), dcy - r2 * math.sin(a),
                 L("tick"), 0.5)
    box(s, dcx - Dd / 2, dcy - Dd / 2, Dd, Dd, fill=F("dial"), line=L("dialedge"), lw=0.75, shape="oval")
    box(s, dcx - Dd * 0.4, dcy - Dd * 0.4, Dd * 0.8, Dd * 0.8, line=L("dialedge"), lw=0.5, shape="oval")
    a = math.radians(120)
    dot(s, dcx + Dd * 0.3 * math.cos(a), dcy - Dd * 0.3 * math.sin(a), Dd * 0.09, ACC if outline else f["ind"])
    if detail:
        for sx in (x + 0.055 * w, x + 0.945 * w):
            box(s, sx - 0.012 * w, y + 0.9 * bh - 0.012 * w, 0.024 * w, 0.024 * w, line=L("seam"), lw=0.5, shape="oval")
    return dict(H=H_, bh=bh, n=n, grille=(gx, gy, Dg), window=(wx, wy, ww, wh), dial=(dcx, dcy, Dd),
                screw=(x + 0.945 * w, y + 0.9 * bh), base_y=y + bh + hb / 2, seam_y=y + 0.15 * bh)


# 타공 수(도면과 문구가 같은 값이 되도록 격자에서 계산)
N_HOLES = sum(1 for i in range(-7, 8) for j in range(-7, 8) if math.hypot(i, j) <= 6.45)

# ── 숫자 표 (덱 전체 SSOT) ─────────────────────────────────────────────────
DAILY = [620, 310, 240, 180, 150, 210, 230, 140, 120, 150, 690, 280, 210, 190, 110, 100, 90, 100, 130, 220, 350]
CUM = [sum(DAILY[:i + 1]) for i in range(21)]
assert CUM[-1] == 4820 and CUM[10] == 3040 and CUM[2] == 1170 and sum(DAILY[18:]) == 700
FINISH = [("크림 유약", 2217, NEU), ("테라코타 무유", 1494, ACC), ("잉크 유약", 1109, INK)]
assert sum(v for _, v, _ in FINISH) == 4820
SKU = [("R1 mini", 259000, 1060), ("R1", 389000, 2840), ("R1 페어", 729000, 920)]
assert sum(u for *_, u in SKU) == 4820
PLAN_D = [5200, 4400, 4080, 5800]
PLAN_P = [2800, 3600, 4420, 7700]
assert sum(PLAN_D) + sum(PLAN_P) == 38000
MASS = [("세라믹 셸", 1.32, ACC), ("드라이버", 0.31, NEU), ("베이스", 0.24, SER2), ("회로", 0.14, LINE), ("배터리", 0.09, FLOOR)]
assert abs(sum(m for _, m, _ in MASS) - 2.10) < 1e-9

NAMES = []


def new(layout, name, notes):
    NAMES.append(name)
    return D.slide(layout, notes=notes)


# ═════════════════════════════ 01 표지 ═════════════════════════════
s = new(L_STUDIO, "cover",
        f"[{L_STUDIO}] 벽·바닥 수평선(y 5.62)은 레이아웃에 고정돼 있다. 제품 정물은 도형 묶음이며 다른 제품으로 바꿀 때 받침대 위 같은 자리(가로 5.0in)에 놓고, "
        "치수선 라벨(286 mm·212 mm)을 실제 치수로 고친다. 제목은 2줄, 하단 메타 3칸만 교체한다.")
# 받침대
box(s, 6.55, 5.12, 6.0, 0.14, fill=BG)
box(s, 6.55, 5.26, 6.0, 1.69, fill=LINE)
g = radio(s, 7.05, 5.19 - 5.0 * 212 / 286, 5.0, "terra")
top = 5.19 - g["H"]
for xx in (7.05, 12.05):
    line(s, xx, top - 0.06, xx, top - 0.42, NEU, 0.5)
line(s, 12.1, top, 12.45, top, NEU, 0.5)
line(s, 12.1, 5.19, 12.45, 5.19, NEU, 0.5)
dim_h(s, 7.05, 12.05, top - 0.32, "286 mm", INK, ACC, 10)
dim_v(s, 12.36, top, 5.19, "212 mm", INK, ACC, 10)
text(s, 6.55, 7.04, 6.0, 0.2, P("FIG. 00 — 온새 R1 · 테라코타 무유 마감 · 정면", S("med", 8, MUTED, spc=0.6), a="r"))
kicker(s, "ONSAE SOUND — PARTNER BRIEFING 2027", INK, y=1.18)
fill_tf(s.shapes.title.text_frame, [P("흙으로 구운", S(SER6, 58, INK, spc=-2.0), ls=1.05),
                                    P([("라디오, ", S(SER6, 58, INK, spc=-2.0)), ("R1", S(SER6, 58, ACC, spc=-2.0))], ls=1.05)])
_check_fit([P("흙으로 구운", S(SER6, 58, INK, spc=-2.0), ls=1.05), P("라디오, R1", S(SER6, 58, INK, spc=-2.0), ls=1.05)], 5.9, 2.1, label="cover")
sub = phs(s, PP_PLACEHOLDER.SUBTITLE)[0]
fill_tf(sub.text_frame, [P("세라믹 바디 데스크 라디오 스피커", S("reg", 14, INK), ls=1.45),
                         P("2027년 1월 15일 정식 출시 — 리테일 파트너 브리핑", S("reg", 14, MUTED), ls=1.45)])
rule(s, 6.12, INK, MX, 6.2)
for i, (k, v) in enumerate([("PRESENTED BY", "온새 사운드 상품기획팀"), ("DATE", "2027. 01. 06"), ("FOR", "리테일 파트너 22곳")]):
    text(s, MX + i * 1.82, 6.27, 1.75, 0.2, P(k, S("med", 7.5, MUTED, spc=1.4)))
    text(s, MX + i * 1.82, 6.5, 1.75, 0.25, P(v, S("med", 10, INK)))

# ═════════════════════════════ 02 목차 ═════════════════════════════
s = new(L_BODY, "contents",
        f"[{L_BODY}] 목차 행은 1.1in 간격 4개다. 장이 늘면 행 높이를 0.9in로 줄이고 5행까지 쓴다. 오른쪽 유약 시편 3장은 제품 마감 색과 예약 비중을 담는다. "
        "마감이 바뀌면 시편 색과 캡션 비율(합 100%)을 함께 바꾼다.")
kicker(s, "CONTENTS")
title(s, "R1을 네 개의 장면으로 소개한다")
rows = [("01", "왜 흙인가", "버튼 7개를 1개로, 플라스틱을 0g으로 줄인 이유", "p.04–06"),
        ("02", "디테일과 소재", "셸·그릴·다이얼의 해부와 1,250°C 소성 공정", "p.07–12"),
        ("03", "하루의 R1", "아침 라디오부터 수면 타이머까지, 하루 7.75시간", "p.13–15"),
        ("04", "가격과 출시", "라인업 3종, 사전 예약 4,820대, 2027 판매 계획", "p.16–20")]
for i, (n, t, d, pg) in enumerate(rows):
    y0 = 2.08 + i * 1.08
    line(s, MX, y0, 8.56, y0, INK if i == 0 else LINE, 0.75)
    text(s, MX, y0 + 0.12, 0.95, 0.7, P(n, S(SER3, 34, INK, spc=-1)))
    text(s, 1.9, y0 + 0.17, 4.8, 0.42, P(t, S(SER6, 21, INK, spc=-0.4)))
    text(s, 1.9, y0 + 0.6, 5.6, 0.3, P(d, S("reg", 10.5, MUTED)))
    text(s, 7.5, y0 + 0.24, 1.06, 0.26, P(pg, S("med", 9.5, INK, spc=0.4), a="r"))
line(s, MX, 2.08 + 4 * 1.08, 8.56, 2.08 + 4 * 1.08, LINE, 0.75)
tiles = [("GLAZE 01", "크림 유약", "예약 46%", SURF), ("GLAZE 02", "테라코타 무유", "예약 31%", ACC), ("GLAZE 03", "잉크 유약", "예약 23%", INK)]
dim_h(s, 8.742, 12.533, 2.2, "유약 시편 3종 · 각 40 × 130 mm", INK, MUTED, 8.5, f="med")
for i, (k, nm, pct, col) in enumerate(tiles):
    tx = 8.742 + i * 1.326
    box(s, tx, 2.42, 1.14, 3.7, fill=col, line=NEU if col == SURF else None, lw=0.5)
    dot(s, tx + 0.57, 2.66, 0.11, BG if col != SURF else LINE)
    text(s, tx, 6.2, 1.2, 0.18, P(k, S("med", 7.5, MUTED, spc=1.2)))
    text(s, tx, 6.38, 1.25, 0.22, P(nm, S("semi", 9.5, INK)))
    text(s, tx, 6.6, 1.2, 0.2, P(pct, S("reg", 9, MUTED)))

# ═════════════════════════════ 03 한 문장 ═════════════════════════════
s = new(L_DARK, "manifesto",
        f"[{L_DARK}] 한 문장 원형. 제목 플레이스홀더를 화면 중앙 높이로 옮겨 48pt 두 줄로 쓰고, 강조 어절 하나만 테라코타로 칠한다. "
        "아래 짧은 테라코타 룰과 화자 표기만 둔다. 다른 요소를 더하지 않는다.")
s._element.set("showMasterSp", "0")
kicker(s, "WHY R1", SER2, y=1.95)
tp = s.shapes.title
tp.left, tp.top, tp.width, tp.height = E(MX), E(2.3), E(11.0), E(2.25)
qs = S(SER4, 48, BG, spc=-1.5)
fill_tf(tp.text_frame, [P("더 큰 소리 대신,", qs, ls=1.15),
                        P([("소리가 머무는 ", qs), ("그릇", S(SER4, 48, ACC, spc=-1.5)), ("을 만들었다.", qs)], ls=1.15)])
_check_fit([P("더 큰 소리 대신,", qs, ls=1.15), P("소리가 머무는 그릇을 만들었다.", qs, ls=1.15)], 11.0, 2.25, label="manifesto")
box(s, MX, 4.95, 0.5, 0.025, fill=ACC)
text(s, MX, 5.12, 6, 0.26, P([("한서윤", S("semi", 11, BG)), ("   온새 사운드 대표 · 도예가 출신", S("reg", 11, SER2))]))
text(s, MX, 5.42, 7, 0.24, P("2026년 11월, 첫 시생산 1,200대를 가마에서 꺼낸 날의 기록에서", S("reg", 9.5, SER2)))


# ═════════════════════════════ 간지 ═════════════════════════════
def divider(num, ttl, intro, pages, items, rng):
    s = new(L_DIV, f"chapter-{num}",
            f"[{L_DIV}] 장 간지. 왼쪽 거대 숫자(Source Serif 4 Light 460pt)는 화면 아래로 잘리게 두고, 그 위 치수선 라벨에 이 장의 쪽 범위를 적는다. "
            "제목·요지는 플레이스홀더, 오른쪽 목록은 이 장의 쪽 번호와 제목으로 교체한다.")
    nst = S(SER3, 460, ACC_TT, spc=-14)
    nw = text_fit_w(P(num, nst))
    text(s, 0.4, 3.5, nw + 0.6, 6.6, P(num, nst, ls=0.85), check=False)
    dim_h(s, 0.68, 0.68 + nw * 0.766, 3.62, rng, BG, BG, 10)
    kicker(s, f"CHAPTER {num} / 04", BG, x=7.75, y=1.02, w=4)
    fill_tf(s.shapes.title.text_frame, [P(ttl, S(SER6, 48, BG, spc=-1.5), ls=1.05)])
    _check_fit([P(ttl, S(SER6, 48, BG, spc=-1.5), ls=1.05)], 4.78, 1.0, label="divtitle")
    bp = phs(s, PP_PLACEHOLDER.BODY)[0]
    pp = [P(intro, S("reg", 13.5, BG), ls=1.5)]
    fill_tf(bp.text_frame, pp)
    _check_fit(pp, 4.6, 1.3, label="divbody")
    y = 4.45
    for pg, it in items:
        line(s, 7.75, y, 12.533, y, ACC_T, 0.75)
        text(s, 7.75, y + 0.13, 0.7, 0.25, P(pg, S("med", 9.5, ACC_TT, spc=0.6)))
        text(s, 8.5, y + 0.09, 4.0, 0.32, P(it, S(SER4, 15, BG)))
        y += 0.52
    line(s, 7.75, y, 12.533, y, ACC_T, 0.75)
    return s


divider("01", "왜 흙인가", "스피커의 소리는 드라이버만큼 그것을 감싼 그릇이 정한다. 우리는 플라스틱 대신 1,250°C에 구운 흙을 골랐다.",
        None, [("p.05", "덜어낸 것 — 버튼 7개에서 다이얼 1개로"), ("p.06", "1,250°C — 흙이 자기가 되는 온도")], "p.04 — p.06")

# ═════════════════════════════ 05 비교 ═════════════════════════════
s = new(L_BODY, "subtraction-compare",
        f"[{L_BODY}] 비교 원형. 왼쪽은 대비 숫자 한 쌍(기준 회색, 자사 테라코타), 오른쪽은 헤어라인 2열 대조표다. 열 배경은 칠하지 않고 수직 구분선과 세리프 'vs'로만 가른다. "
        "행은 5개까지, 숫자는 같은 조사 기준으로 바꾼다.")
kicker(s, "CHAPTER 01 · WHY CLAY — COMPARISON")
title(s, "버튼은 7개에서 1개로, 플라스틱은 0g으로 줄였다")
big = S(SER3, 168, NEU, spc=-6)
text(s, MX - 0.05, 1.95, 1.9, 2.6, P("7", big, ls=0.9))
line(s, 2.35, 3.35, 3.0, 3.35, INK, 0.75, tail="triangle")
text(s, 3.05, 1.95, 1.9, 2.6, P("1", S(SER3, 168, ACC, spc=-6), ls=0.9))
text(s, MX, 4.55, 2.2, 0.62, [P("일반 블루투스 스피커", S("semi", 10, INK)), P("물리 버튼 평균 · 12종 조사", S("reg", 9, MUTED))])
text(s, 3.05, 4.55, 2.2, 0.62, [P("온새 R1", S("semi", 10, ACC)), P("다이얼 하나로 모든 조작", S("reg", 9, MUTED))])
text(s, MX, 5.45, 4.6, 0.95, P("버튼을 줄인 만큼 표면이 남았다. 그 면적을 그릴과 유약에 썼다. 조작은 다이얼의 24개 클릭과 누름 두 가지로 끝난다.",
                               S("reg", 11, INK), ls=1.5))
cx0, ca, cb, cdiv = 5.95, 7.95, 10.55, 10.25
text(s, cx0, 2.05, 1.8, 0.2, P("항목", S("med", 8.5, MUTED, spc=1.2)))
text(s, ca, 2.05, 2.2, 0.2, P("일반 스피커 12종", S("med", 8.5, MUTED, spc=1.2)))
text(s, cb, 2.05, 2.0, 0.2, P("온새 R1", S("med", 8.5, ACC, spc=1.2)))
rule(s, 2.36, INK, cx0, 12.533)
text(s, cdiv - 0.25, 1.98, 0.5, 0.3, P("vs", S(SER4, 14, MUTED), a="c"))
cmp_rows = [("물리 버튼", "7개", "평균, 전원·볼륨·페어링 분리", "1개", "다이얼 — 돌리기·누르기"),
            ("표시등 LED", "5개", "배터리·연결 상태 점멸", "0개", "짧은 신호음과 다이얼 위치"),
            ("외장 플라스틱", "92%", "외장 면적 기준", "0%", "세라믹 셸 + 애쉬 원목 베이스"),
            ("앱 설치", "9종 필수", "12종 중 초기 설정에 필요", "필요 없음", "모든 기능이 본체에서 끝난다"),
            ("배터리 교체", "10종 불가", "12종 중 접착 고정", "나사 4개", "하단 나사만 풀면 교체")]
for i, (lab, a, asub, b, bsub) in enumerate(cmp_rows):
    y0 = 2.5 + i * 0.8
    text(s, cx0, y0 + 0.08, 1.9, 0.3, P(lab, S("semi", 11, INK)))
    text(s, ca, y0, 2.2, 0.36, P(a, S(SER4, 17, MUTED)))
    text(s, ca, y0 + 0.38, 2.25, 0.24, P(asub, S("reg", 8.5, MUTED)))
    text(s, cb, y0, 2.0, 0.36, P(b, S(SER6, 17, INK)))
    text(s, cb, y0 + 0.38, 2.0, 0.24, P(bsub, S("reg", 8.5, MUTED)))
    line(s, cx0, y0 + 0.72, 12.533, y0 + 0.72, LINE, 0.5)
line(s, cdiv, 2.5, cdiv, 6.42, LINE, 0.75)
src(s, "주: 일반 스피커 = 2026년 국내 판매 상위 20~40만 원대 블루투스 스피커 12종. 버튼은 물리 버튼, 외장 플라스틱은 면적 기준.\n출처: 온새 사운드 상품기획팀 자체 조사(2026.10)")

# ═════════════════════════════ 06 큰 숫자 ═════════════════════════════
s = new(L_FULL, "big-number",
        f"[{L_FULL}] 큰 숫자 원형. 숫자는 Source Serif 4 Light 260pt, 단위는 64pt 테라코타로 숫자 오른쪽 위에 붙인다. "
        "아래 테라코타 끝점 룰 밑에 근거 3칸(9~10pt)을 둔다. 숫자를 바꾸면 단위 위치는 숫자 폭에 맞춰 옮긴다.")
kicker(s, "CHAPTER 01 · WHY CLAY — FIG. 02")
nst = S(SER3, 260, INK, spc=-8)
nw = text_fit_w(P("1,250", nst))
text(s, 0.62, 0.72, nw + 0.4, 4.0, P("1,250", nst, ls=0.92))
text(s, 0.62 + nw + 0.05, 1.32, 1.6, 1.25, P("°C", S(SER4, 64, ACC, spc=-1)))
rule(s, 4.78, INK)
cols3 = [("재벌 소성 최고 온도", "초벌 1,000°C로 형태를 굳힌 뒤 유약을 입혀 1,250°C에서 14시간 다시 굽는다. 점토가 유리질로 바뀌는 온도다."),
         ("흡수율 0.5% 이하", "물을 거의 머금지 않는 자기질 셸이 된다. 습기에 따라 소리가 달라지지 않는다."),
         ("두께 9 mm · 1.32 kg", "본체 무게 2.1 kg의 63%가 셸이다. 두드려도 울리지 않는 무거운 벽이 중저음을 붙잡는다.")]
for i, (h_, b_) in enumerate(cols3):
    x0 = MX + i * 3.97
    text(s, x0, 4.98, 3.6, 0.3, P(h_, S(SER6, 14, INK)))
    text(s, x0, 5.36, 3.55, 0.95, P(b_, S("reg", 10, MUTED), ls=1.5))
text(s, 6.0, 6.93, 6.533, 0.22, P("출처: 온새 사운드 소성 기록(2026.11 시생산 1,200대)", S("reg", 8, MUTED), a="r"))

divider("02", "디테일과 소재", "정면에서 보이는 부품은 여섯 가지다. 무게의 63%는 흙이고, 한 대가 완성되기까지 8일이 걸린다.",
        None, [("p.08", "디테일 해부 — 손이 닿는 여섯 곳"), ("p.09", "분해도 — 2.1 kg의 구성"), ("p.10", "공정 — 가마 안의 24시간"),
               ("p.11", "음향 — 저음 한계 62 Hz"), ("p.12", "사양 — R1과 R1 mini")], "p.07 — p.12")

# ═════════════════════════════ 08 디테일 해부 ═════════════════════════════
s = new(L_STUDIO, "anatomy-callout",
        f"[{L_STUDIO}] 해부 원형. 제품 정면도를 가운데 두고 좌우 3개씩 콜아웃을 단다. 콜아웃은 테라코타 점 → 수평 지시선 → 번호·이름·설명 순이며, "
        "번호 원 배지는 쓰지 않는다. 부품이 바뀌면 점 좌표를 도형 위치에 맞춰 옮긴다.")
D.field_box(s.shapes, MX, 6.98, 0.45, 0.2, S("semi", 9, INK), align="l")
kicker(s, "CHAPTER 02 · DETAIL & MATERIAL — FIG. 03 ANATOMY", MUTED, y=0.5)
tp = s.shapes.title
tp.left, tp.top, tp.width, tp.height = E(MX), E(0.8), E(7.2), E(0.95)
ap = [P("손이 닿는 곳은 여섯 군데뿐이다", S(SER6, 30, INK, spc=-0.8), ls=1.1)]
fill_tf(tp.text_frame, ap)
_check_fit(ap, 7.2, 0.95, label="anat")
sb = phs(s, PP_PLACEHOLDER.SUBTITLE)[0]
sb.left, sb.top, sb.width, sb.height = E(8.75), E(0.82), E(3.78), E(0.8)
sp_ = [P("정면에서 보이는 부품은 여섯 가지다. 나머지는 하단 나사 4개를 풀면 모두 꺼낼 수 있다.", S("reg", 11, MUTED), ls=1.45)]
fill_tf(sb.text_frame, sp_)
_check_fit(sp_, 3.78, 0.8, label="anatsub")
PW_ = 5.6
px0 = W / 2 - PW_ / 2
g = radio(s, px0, 6.12 - PW_ * 212 / 286, PW_, "cream")
dim_h(s, px0, px0 + PW_, 6.36, "286 × 212 × 128 mm", INK, ACC, 9.5, above=False)
gx, gy, Dg = g["grille"]
wx, wy, ww, wh = g["window"]
dcx, dcy, Dd = g["dial"]


def callout(pxp, pyp, side, num, ttl, desc):
    dot(s, pxp, pyp, 0.08, ACC)
    if side == "l":
        line(s, 3.45, pyp, pxp - 0.04, pyp, INK, 0.5)
        text(s, MX, pyp - 0.13, 2.55, 0.26, P([(num + "  ", S(SER6, 11, ACC)), (ttl, S("semi", 11, INK))], a="r"))
        text(s, MX, pyp + 0.15, 2.55, 0.5, P(desc, S("reg", 9, MUTED), a="r", ls=1.35))
    else:
        line(s, pxp + 0.04, pyp, 9.95, pyp, INK, 0.5)
        text(s, 10.05, pyp - 0.13, 2.48, 0.26, P([(num + "  ", S(SER6, 11, ACC)), (ttl, S("semi", 11, INK))]))
        text(s, 10.05, pyp + 0.15, 2.48, 0.5, P(desc, S("reg", 9, MUTED), ls=1.35))


callout(px0 + 0.4, g["seam_y"], "l", "01", "세라믹 셸", "석기질 점토, 두께 9 mm.\n1,250°C 재벌 소성")
callout(gx - Dg / 2 + 0.3, gy, "l", "02", "그릴", f"타공 {N_HOLES}개, 구멍 지름 4.2 mm.\n셸과 한 몸으로 성형")
callout(px0 + 0.6, g["base_y"], "l", "05", "애쉬 원목 베이스", "진동 분리 고무 4점.\n책상 울림을 끊는다")
callout(wx + ww - 0.08, wy + wh / 2, "r", "04", "주파수 창", "FM 87.5–108 MHz 눈금.\n바늘은 테라코타 유약")
callout(dcx + Dd / 2 - 0.02, dcy, "r", "03", "다이얼", "24 클릭. 돌리면 볼륨,\n누르면 소스 전환")
callout(g["screw"][0], g["screw"][1], "r", "06", "하단 나사", "4개만 풀면 배터리·\n드라이버 교체")

# ═════════════════════════════ 09 분해도 ═════════════════════════════
s = new(L_BODY, "exploded-view",
        f"[{L_BODY}] 분해도 원형. 왼쪽에 조립 상태 측면(치수선 2개), 오른쪽에 같은 축선(점선) 위로 부품을 펼친다. 하단 무게 막대는 부품 무게 비례이며 "
        "합계와 비율(합 100%)을 함께 바꾼다. 가장 중요한 부품 1개만 테라코타.")
kicker(s, "CHAPTER 02 · DETAIL & MATERIAL — FIG. 04 EXPLODED VIEW")
title(s, "무게 2.1 kg 중 63%가 흙이다 — 그래서 소리가 떨리지 않는다")
AX = 3.575
box(s, 0.9, 2.42, 1.509, 2.33, fill=SURF, line=NEU, lw=0.75, shape="round", adj=[0.06])
box(s, 0.95, 4.75, 1.409, 0.15, fill=SER2)
line(s, 0.9, 2.42 + 0.35, 2.409, 2.42 + 0.35, LINE, 0.75)
dim_h(s, 0.9, 2.409, 5.12, "128 mm", INK, ACC, 9, above=False)
dim_v(s, 2.66, 2.42, 4.9, "212 mm", INK, ACC, 9)
text(s, 0.9, 2.04, 2.0, 0.2, P("조립 상태 · 측면", S("med", 8.5, MUTED, spc=0.8)))
line(s, 3.15, AX, 11.3, AX, NEU, 0.6, dash="dash")
box(s, 3.3, 2.42, 0.38, 2.33, fill=SURF, line=NEU, lw=0.75)
for k in range(9):
    line(s, 3.6, 2.75 + k * 0.2, 3.68, 2.75 + k * 0.2, MUTED, 0.5)
poly(s, [(4.35, 2.85), (4.5, 2.85), (4.95, 3.25), (4.95, 3.9), (4.5, 4.3), (4.35, 4.3)], fill=NEU)
box(s, 4.95, 3.33, 0.25, 0.49, fill=SER2)
box(s, 5.95, 2.75, 0.1, 1.65, fill=SER2)
for (cx_, cy_, cw_, ch_) in [(6.05, 3.0, 0.08, 0.25), (6.05, 3.45, 0.08, 0.42), (5.87, 3.2, 0.08, 0.18), (5.87, 3.9, 0.08, 0.22)]:
    box(s, cx_, cy_, cw_, ch_, fill=INK)
box(s, 6.95, 3.1, 0.42, 0.95, fill=NEU)
box(s, 7.08, 3.04, 0.16, 0.06, fill=SER2)
box(s, 8.06, 2.9, 0.16, 1.35, line=SER2, lw=0.75)
box(s, 8.1, 2.95, 0.08, 1.25, fill=NEU)
box(s, 9.0, 2.42, 0.38, 2.33, fill=SURF, line=NEU, lw=0.75)
box(s, 9.0, 4.2, 0.05, 0.13, fill=INK)
box(s, 9.95, 4.6, 1.35, 0.15, fill=SER2)
for (bx, by) in ((10.05, 4.75), (11.12, 4.75)):
    box(s, bx, by, 0.08, 0.05, fill=INK3)
parts = [(3.49, 2.0, "A", "전면 셸", "세라믹 9 mm"), (4.78, 2.43, "B", "드라이버", "3인치 풀레인지"),
         (6.0, 2.33, "C", "회로", "블루투스 5.3 · FM"), (7.16, 2.6, "D", "배터리", "14.8 Wh"),
         (8.14, 2.48, "E", "라디에이터", "패시브 · 저음 보강"), (9.19, 2.0, "F", "후면 셸", "USB-C 포트"),
         (10.62, 4.18, "G", "베이스", "애쉬 원목")]
for (cx_, ty, L_, nm, sub_) in parts:
    text(s, cx_ - 0.6, ty - 0.02, 1.2, 0.22, P([(L_ + "  ", S(SER6, 10, ACC if L_ == "A" else INK)), (nm, S("semi", 9.5, INK))], a="c"))
    text(s, cx_ - 0.65, ty + 0.19, 1.3, 0.2, P(sub_, S("reg", 8, MUTED), a="c"))
text(s, MX, 5.5, 4, 0.22, P("무게 구성 — 합계 2.10 kg", S("med", 8.5, MUTED, spc=1.2)))
x0 = MX
for i, (nm, m, col) in enumerate(MASS):
    wseg = CW * m / 2.10
    box(s, x0, 5.78, wseg - 0.02, 0.18, fill=col)
    pct = round(m / 2.10 * 100)
    if i == 0:
        text(s, x0, 6.0, 3.2, 0.75, [P(f"{pct}%", S(SER6, 26, ACC, spc=-0.6), ls=1.0), P(f"{nm} · {m:.2f} kg", S("semi", 9.5, INK))])
    else:
        text(s, x0, 6.02, wseg - 0.04, 0.6, [P(nm, S("semi", 8.5, INK)), P(f"{m:.2f} kg", S("reg", 8, MUTED)), P(f"{pct}%", S("reg", 8, MUTED))], check=True)
    x0 += wseg
src(s, "주: 셸 = 전면·후면 합계. 무게는 마감 공차 ±3% 이내 평균값.\n출처: 온새 사운드 설계 BOM v3.2(2026.11)")

# ═════════════════════════════ 10 공정 (다크) ═════════════════════════════
s = new(L_DARK, "firing-process",
        f"[{L_DARK}] 공정 곡선 원형. 가로축은 단계(비례 아님), 세로축은 온도다. 가마 구간만 한 톤 밝은 면으로 깔고, 곡선은 테라코타 2pt 한 줄이다. "
        "단계 폭 합계는 콘텐츠 폭 11.733in로 유지하고, 피크 라벨과 점선 기준선을 온도에 맞춘다.")
kicker(s, "CHAPTER 02 · DETAIL & MATERIAL — FIG. 05 PROCESS", SER2)
title(s, "한 대가 완성되기까지 8일, 그중 24시간은 가마 안에 있다", BG)
Y0, YT = 5.55, 2.85                       # 0°C, 1250°C
ty_ = lambda t: Y0 - (Y0 - YT) * t / 1250
stages = [("성형", "24시간", "석고 몰드 주입 성형", 1.6), ("건조", "120시간", "40°C 건조실", 2.4), ("초벌", "10시간", "1,000°C · 형태 고정", 2.0),
          ("시유", "24시간", "유약 3종 · 침지", 1.6), ("재벌", "14시간", "1,250°C · 40분 유지", 2.6), ("조립·청음", "2시간", "전수 청음 검사", 1.533)]
assert abs(sum(st[3] for st in stages) - CW) < 1e-6
xs = [MX]
for st in stages:
    xs.append(xs[-1] + st[3])
for k in (2, 4):
    box(s, xs[k], 2.3, stages[k][3], Y0 - 2.3, fill=INK2)
    text(s, xs[k] + 0.1, 2.36, 1.3, 0.2, P(f"KILN · {stages[k][1]}", S("med", 7.5, SER2, spc=1.2)))
for t_, lab in ((1000, "1,000°C"), (1250, "1,250°C")):
    line(s, MX, ty_(t_), MX + CW, ty_(t_), INK3, 0.5, dash="dash")
    text(s, MX + CW - 1.0, ty_(t_) - 0.22, 1.0, 0.2, P(lab, S("med", 8, SER2), a="r"))
for xx in xs[1:-1]:
    line(s, xx, 2.3, xx, Y0, INK3, 0.5)
line(s, MX, Y0, MX + CW, Y0, SER2, 0.75)
pts = [(xs[0], ty_(20)), (xs[1], ty_(20)), (xs[1] + 0.3, ty_(40)), (xs[2] - 0.3, ty_(40)), (xs[2], ty_(20)),
       (xs[2] + 1.1, ty_(1000)), (xs[2] + 1.3, ty_(1000)), (xs[3] - 0.05, ty_(60)), (xs[3] + 0.2, ty_(20)), (xs[4], ty_(20)),
       (xs[4] + 1.45, ty_(1250)), (xs[4] + 1.75, ty_(1250)), (xs[5] - 0.05, ty_(60)), (xs[5] + 0.2, ty_(20)), (xs[6], ty_(20))]
poly(s, pts + [(xs[6], Y0), (xs[0], Y0)], fill=ACC, alpha=0.14)
poly(s, pts, line=ACC, lw=2.0, closed=False)
for (px_, t_, lab) in ((xs[2] + 1.2, 1000, "1,000"), (xs[4] + 1.6, 1250, "1,250")):
    dot(s, px_, ty_(t_), 0.1, ACC)
    text(s, px_ - 0.9, ty_(t_) - 0.55, 1.8, 0.46, P([(lab, S(SER4, 22, BG, spc=-0.5)), ("°C", S(SER4, 11, SER2))], a="c"))
for i, (nm, du, nt, wd) in enumerate(stages):
    x0 = xs[i] + 0.08
    text(s, x0, 5.68, wd - 0.12, 0.18, P(f"0{i + 1}", S("med", 8, SER2, spc=1)))
    text(s, x0, 5.88, wd - 0.12, 0.32, P(nm, S(SER6, 15, BG if i not in (2, 4) else ACC_TT)))
    text(s, x0, 6.22, wd - 0.12, 0.2, P(du, S("semi", 9, BG)))
    text(s, x0, 6.44, wd - 0.12, 0.2, P(nt, S("reg", 8, SER2)))
src(s, "주: 가로축은 단계 구분용(시간 비례 아님). 합계 194시간 ≈ 8일. 재벌 후 균열·핀홀 검사 통과율 82%.\n출처: 온새 사운드 이천 공방 시생산 기록(2026.11, 1,200대 중 984대 통과)", SER2)

# ═════════════════════════════ 11 주파수 응답 차트 ═════════════════════════════
s = new(L_BODY, "response-chart",
        f"[{L_BODY}] 라인 차트 원형(데이터 편집 가능). 자사 계열 테라코타 2.25pt, 비교 계열 #9B917F 점선. ±3 dB 대역은 차트 뒤 면(#EFE9DE)으로, "
        "공진 차이는 치수선으로 표시한다. 값을 바꾸면 bar_geom 좌표로 대역·치수선·주석을 다시 맞춘다.")
kicker(s, "CHAPTER 02 · DETAIL & MATERIAL — EXHIBIT 01")
title(s, "같은 드라이버를 흙에 담자 저음 한계가 108 Hz에서 62 Hz로 내려갔다")
FREQ = ["40", "63", "100", "200", "400", "800", "1.6k", "3.15k", "6.3k", "12.5k", "20k"]
R1V = [-9.5, -3.0, -1.0, 0.5, 0.8, 0.0, -0.5, 0.6, 0.4, -1.2, -6.5]
ABSV = [-14.0, -7.5, -3.5, -0.5, 4.2, 1.5, -0.8, 0.9, -0.2, -2.0, -7.5]
text(s, MX, 2.0, 4.6, 0.22, P([("주파수 응답", S("semi", 11, INK)), ("  1 kHz 기준 상대값 (dB)", S("reg", 9, MUTED))]))
line(s, 5.1, 2.11, 5.45, 2.11, ACC, 2.25)
text(s, 5.5, 2.01, 1.3, 0.2, P("R1 세라믹 셸", S("med", 8.5, INK)))
line(s, 6.8, 2.11, 7.15, 2.11, SER2, 1.5, dash="sysdash")
text(s, 7.2, 2.01, 1.3, 0.2, P("ABS 셸 시제품", S("med", 8.5, INK)))
cx_, cy_, cw_, chh = MX, 2.35, 7.75, 4.2
PL = (0.075, 0.06, 0.915, 0.80)
cc, _, vy, (PX, PY, PWW, PHH) = bar_geom(cx_, cy_, cw_, chh, PL, 11, 0, 6, vmin=-15)
box(s, PX, vy(3), PWW, vy(-3) - vy(3), fill=WALL)
line(s, PX, vy(0), PX + PWW, vy(0), NEU, 0.5)
for v, lab in ((3, "+3"), (0, "0 dB"), (-3, "−3"), (-15, "−15")):
    text(s, MX, vy(v) - 0.1, PX - MX - 0.08, 0.2, P(lab, S("reg", 8, MUTED), a="r"))
cd = CategoryChartData()
cd.categories = FREQ
cd.add_series("R1 세라믹 셸", R1V, number_format='0.0')
cd.add_series("ABS 셸 시제품", ABSV, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 8.5, MUTED, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = -15, 6
ch.value_axis.has_major_gridlines = False
ch.value_axis.crosses = XL_AXIS_CROSSES.MINIMUM
axis_style(ch.category_axis, MUTED, 8.5, line=LINE)
for i, (col, wpt) in enumerate(((ACC, 2.25), (SER2, 1.5))):
    sr = ch.plots[0].series[i]
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(wpt)
    if i == 1:
        sr.format.line.dash_style = MSO_LINE_DASH_STYLE.SQUARE_DOT
chart_fonts(ch)
text(s, PX, PY + PHH + 0.3, PWW, 0.2, P("주파수 (Hz) — 로그 간격", S("reg", 8, MUTED), a="c"))
# 저음 한계 표식
xr = cc(1)
xa = cc(2) + (0.5 / 3.0) * (cc(3) - cc(2))
for (xx, col, lab, lx) in ((xr, ACC, "62 Hz", xr - 0.81), (xa, SER2, "108 Hz", xa + 0.06)):
    dot(s, xx, vy(-3), 0.08, col)
    line(s, xx, vy(-3) - 0.05, xx, vy(3) - 0.22, col, 0.5)
    text(s, lx, vy(3) - 0.44, 0.75, 0.22, P(lab, S(SER6, 11, col if col == ACC else MUTED), a="r" if lx < xx else "l"))
# 400 Hz 공진 치수선
x4 = cc(4) + 0.16
dim_v(s, x4, vy(4.2), vy(0.8), "", INK, INK, 8)
text(s, x4 + 0.12, vy(4.2) - 0.32, 2.6, 0.22, P([("400 Hz 공진  ", S("semi", 9, INK)), ("+4.2 → +0.8 dB", S(SER6, 10, ACC))]))
rx = 8.93
text(s, rx, 2.0, 3.6, 0.2, P("READING", S("med", 8.5, ACC, spc=1.6)))
rule(s, 2.3, INK, rx, 12.533)
reads = [("저음 한계 62 Hz", "−3 dB 기준. 같은 드라이버를 ABS 셸에 넣으면 108 Hz에서 끊긴다. 46 Hz만큼 더 내려간다."),
         ("400 Hz 공진 +0.8 dB", "ABS 셸의 +4.2 dB에서 5분의 1로 줄었다. 목소리가 웅웅거리지 않는다."),
         ("±3 dB 대역 62 Hz–18 kHz", "사양표(p.12)에 같은 값으로 적는다. 측정은 무향실 1 m 거리.")]
for i, (h_, b_) in enumerate(reads):
    y0 = 2.45 + i * 1.33
    text(s, rx, y0, 3.6, 0.3, P(h_, S(SER6, 14, INK)))
    text(s, rx, y0 + 0.36, 3.6, 0.8, P(b_, S("reg", 9.5, MUTED), ls=1.45))
    if i < 2:
        line(s, rx, y0 + 1.2, 12.533, y0 + 1.2, LINE, 0.5)
src(s, "주: 무향실 1 m, 2.83 V 입력, 1 kHz 기준 상대값. ABS 셸은 같은 드라이버·같은 내부 용적의 시제품.\n출처: 온새 음향 랩 측정(2026.10)")

# ═════════════════════════════ 12 사양표 ═════════════════════════════
s = new(L_BODY, "spec-table",
        f"[{L_BODY}] 네이티브 표 원형. 머리 행에 실측 비율 실루엣(같은 축척)을 얹고, 주력 모델 열만 #FCFAF5 음영과 상단 1.5pt 테라코타 테두리로 구분한다. "
        "셀은 런 서식을 유지한 채 텍스트만 바꾼다. 강조 셀은 1개만.")
kicker(s, "CHAPTER 02 · DETAIL & MATERIAL — SPECIFICATIONS")
title(s, "mini는 무게가 절반이고, R1은 저음이 23 Hz 더 깊다")
cols = [2.3, 3.0, 3.6, 2.833]
rowsH = [1.42] + [0.335] * 10
tb = Table(s, MX, 2.0, cols, rowsH)
spec = [("크기 (W × H × D)", "198 × 148 × 96 mm", "286 × 212 × 128 mm", "가로 88 mm 차이"),
        ("무게", "1.1 kg", "2.1 kg", "mini가 1.0 kg 가볍다"),
        ("셸", "세라믹 7 mm", "세라믹 9 mm", "두께 2 mm"),
        ("드라이버", "2인치 풀레인지", "3인치 풀레인지 + 패시브 라디에이터", "R1만 라디에이터"),
        ("출력", "15 W", "30 W", "2배"),
        ("주파수 응답 (±3 dB)", "85 Hz – 18 kHz", "62 Hz – 18 kHz", "R1이 23 Hz 더 낮다"),
        ("배터리", "7.4 Wh · 14시간", "14.8 Wh · 18시간", "4시간 차이"),
        ("충전", "USB-C 20 W · 2.5시간", "USB-C 30 W · 3시간", "—"),
        ("연결", "블루투스 5.3 · FM · USB-C", "블루투스 5.3 · FM · USB-C", "같음"),
        ("가격 (부가세 포함)", "259,000원", "389,000원", "130,000원 차이")]
for r in range(11):
    tb.fill(r, 2, SURF)
tb.cell(0, 0, P("항목", S("med", 8.5, MUTED, spc=1.2)), anchor="b", mb=0.08)
tb.cell(0, 3, P("차이", S("med", 8.5, MUTED, spc=1.2)), anchor="b", mb=0.08)
tb.cell(0, 1, P("R1 mini", S(SER6, 15, INK)), anchor="b", mb=0.06, ml=0.12)
tb.cell(0, 2, P("R1", S(SER6, 15, ACC)), anchor="b", mb=0.06, ml=0.12)
for r, (a, b, c, d) in enumerate(spec, start=1):
    tb.cell(r, 0, P(a, S("med", 9.5, INK)), ml=0.0)
    tb.cell(r, 1, P(b, S("reg", 10, INK)), ml=0.12)
    hi = (r == 6)
    tb.cell(r, 2, P(c, S("semi" if hi else "reg", 10, ACC if hi else INK)), ml=0.12)
    tb.cell(r, 3, P(d, S("reg", 9.5, MUTED)), ml=0.12)
for r in range(11):
    tb.hline(r, LINE if r else INK, 0.5 if r else 0.75)
tb.border(0, 2, "T", ACC, 1.5)
tb.finalize()
k_ = 0.005
x1, _, w1, _ = tb.cell_xy(0, 1)
x2, _, w2, _ = tb.cell_xy(0, 2)
radio(s, x1 + 0.12, 2.0 + 1.1 - 148 * k_, 198 * k_, "cream", detail=False)
radio(s, x2 + 0.12, 2.0 + 1.1 - 212 * k_, 286 * k_, "terra", detail=False)
line(s, x1 + 0.12, 3.12, x2 + w2 - 0.12, 3.12, LINE, 0.5)
text(s, x2 + w2 - 1.82, 2.88, 1.7, 0.2, P("같은 축척", S("reg", 8, MUTED), a="r"))
src(s, "주: 배터리 시간은 볼륨 8/24, 블루투스 재생 기준. 가격은 2027년 1월 출시가.\n출처: 온새 사운드 제품 사양서 v1.4(2026.12)")

divider("03", "하루의 R1", "아침 라디오, 오후 작업 음악, 저녁 식탁, 잠들기 전 45분. 다이얼 하나로 하루 7.75시간을 켠다.",
        None, [("p.14", "하루 7.75시간 — 배터리 57%가 남는다"), ("p.15", "다이얼 하나 — 동작 셋")], "p.13 — p.15")

# ═════════════════════════════ 14 하루 타임라인 ═════════════════════════════
s = new(L_BODY, "day-timeline",
        f"[{L_BODY}] 시간축 시나리오 원형. 위 트랙은 장면(검은 막대 = 재생 시간), 아래는 배터리 잔량 곡선이다. 장면 라벨은 트랙 위아래로 번갈아 둔다. "
        "시각을 바꾸면 TX() 좌표와 배터리 소모(시간당 100/18%)를 다시 계산한다.")
kicker(s, "CHAPTER 03 · A DAY WITH R1 — FIG. 06 SCENARIO")
title(s, "하루 7.75시간을 켜 두어도 배터리는 57% 남는다")
T0, T1 = 2.05, 12.40
TX = lambda h: T0 + (h - 6) / 18 * (T1 - T0)
scenes = [(7.0, 8.5, "아침 라디오", "FM 93.1 · 볼륨 8", True), (10.0, 13.0, "작업 음악", "블루투스 · 볼륨 6", False),
          (19.0, 21.5, "저녁 식탁", "블루투스 · 볼륨 10", True), (23.0, 23.75, "잠들기 전", "FM · 수면 타이머 45분", False)]
assert abs(sum(b - a for a, b, *_ in scenes) - 7.75) < 1e-9
TRK = 3.55
text(s, MX, TRK - 0.1, 1.1, 0.2, P("장면", S("med", 8.5, MUTED, spc=1.2)))
line(s, T0, TRK, T1, TRK, LINE, 0.75)
for (a, b, nm, md, up) in scenes:
    box(s, TX(a), TRK - 0.08, TX(b) - TX(a), 0.16, fill=INK)
    hh = f"{int(a):02d}:{int(round((a % 1) * 60)):02d}–{int(b):02d}:{int(round((b % 1) * 60)):02d}"
    if b == 23.75:
        lx, al = TX(b) - 2.4, "r"
    else:
        lx, al = TX(a), "l"
    yb = 2.12 if up else 3.75
    if up:
        line(s, TX(a), 2.9, TX(a), TRK - 0.08, NEU, 0.5)
    else:
        line(s, TX(a) if al == "l" else TX(b), TRK + 0.08, TX(a) if al == "l" else TX(b), 3.78, NEU, 0.5)
        yb = 3.84
    text(s, lx + (0.06 if al == "l" else -0.06), yb, 2.4, 0.2, P(hh, S("med", 8.5, MUTED, spc=0.6), a=al))
    text(s, lx + (0.06 if al == "l" else -0.06), yb + 0.2, 2.4, 0.34, P(nm, S(SER6, 15, INK), a=al))
    text(s, lx + (0.06 if al == "l" else -0.06), yb + 0.54, 2.4, 0.2, P(md, S("reg", 8.5, MUTED), a=al))
BY0, BY1 = 6.2, 4.75
BYv = lambda p: BY0 - (BY0 - BY1) * p / 100
text(s, MX, BY1 - 0.1, 1.1, 0.2, P("배터리", S("med", 8.5, MUTED, spc=1.2)))
text(s, MX, BY0 - 0.12, 1.1, 0.2, P("0%", S("reg", 8, MUTED)))
line(s, T0, BY0, T1, BY0, LINE, 0.75)
line(s, T0, BYv(100), T1, BYv(100), LINE, 0.5, dash="dash")
lvl, bpts, t = 100.0, [(TX(6), BYv(100))], 6.0
for (a, b, *_r) in scenes:
    bpts.append((TX(a), BYv(lvl)))
    lvl -= (b - a) * 100 / 18
    bpts.append((TX(b), BYv(lvl)))
bpts.append((TX(24), BYv(lvl)))
assert round(lvl) == 57
poly(s, bpts + [(TX(24), BY0), (TX(6), BY0)], fill=NEU, alpha=0.28)
poly(s, bpts, line=INK, lw=1.25, closed=False)
text(s, T0 + 0.05, BYv(100) - 0.24, 1.0, 0.2, P("100%", S("med", 8.5, INK)))
dim_v(s, T1 + 0.0, BYv(100), BYv(lvl), "", ACC, ACC, 8)
text(s, T1 - 1.7, BYv(lvl) - 0.74, 1.62, 0.7, [P([("57", S(SER6, 26, ACC, spc=-0.6)), ("%", S(SER4, 12, ACC))], a="r"),
                                              P("하루 소모 43%p", S("reg", 8.5, MUTED), a="r")])
for h in range(6, 25, 3):
    line(s, TX(h), BY0, TX(h), BY0 + 0.06, MUTED, 0.5)
    text(s, TX(h) - 0.4, BY0 + 0.1, 0.8, 0.2, P(f"{h:02d}:00", S("reg", 8, MUTED), a="c"))
src(s, "주: 볼륨 8/24 평균, 실내 22°C. 블루투스·FM 소모 차이 ±5% 이내로 같은 기울기로 그렸다.\n출처: 온새 사운드 내부 사용 시험(2026.11, 30명 × 14일)")

# ═════════════════════════════ 15 다이얼 크롭 ═════════════════════════════
s = new(L_FULL, "dial-crop",
        f"[{L_FULL}] 크롭 쇼피스. 제품의 한 부분(다이얼)을 지름 7in 넘게 키워 오른쪽 화면 밖으로 잘라 낸다. 왼쪽은 동작 3행, 궤도 위 점 3개는 순환하는 상태다. "
        "부품을 바꾸면 눈금 수(24)와 궤도 라벨을 제품 사양에 맞춘다.")
kicker(s, "CHAPTER 03 · A DAY WITH R1 — FIG. 07 DIAL")
CX, CY = 11.05, 3.75
box(s, CX - 3.4, CY - 3.4, 6.8, 6.8, fill=SURF, line=LINE, lw=0.75, shape="oval")
for k in range(24):
    a = 2 * math.pi * k / 24
    r1, r2 = 2.95, (3.3 if k % 6 == 0 else 3.18)
    line(s, CX + r1 * math.cos(a), CY - r1 * math.sin(a), CX + r2 * math.cos(a), CY - r2 * math.sin(a), INK if k % 6 == 0 else MUTED, 0.75)
box(s, CX - 2.7, CY - 2.7, 5.4, 5.4, fill=ACC, shape="oval")
box(s, CX - 2.25, CY - 2.25, 4.5, 4.5, line=ACC_D, lw=0.75, shape="oval")
a = math.radians(125)
dot(s, CX + 1.85 * math.cos(a), CY - 1.85 * math.sin(a), 0.36, SURF)
ORB = 3.72
arc = [(CX + ORB * math.cos(math.radians(d)), CY - ORB * math.sin(math.radians(d))) for d in range(146, 216, 2)]
poly(s, arc, line=INK, lw=0.6, closed=False)
for d, lab, sub_ in ((152, "FM", "87.5–108 MHz"), (180, "블루투스", "5.3 · 멀티포인트 2대"), (208, "USB-C", "유선 오디오 입력")):
    px_, py_ = CX + ORB * math.cos(math.radians(d)), CY - ORB * math.sin(math.radians(d))
    dot(s, px_, py_, 0.13, INK if d != 180 else ACC)
    text(s, px_ - 1.9, py_ - 0.2, 1.75, 0.26, P(lab, S(SER6, 13, INK), a="r"))
    text(s, px_ - 1.9, py_ + 0.05, 1.75, 0.2, P(sub_, S("reg", 8, MUTED), a="r"))
text(s, MX, 0.95, 5.2, 1.75, [P("다이얼 하나,", S(SER6, 44, INK, spc=-1.5), ls=1.05), P("동작은 셋", S(SER6, 44, INK, spc=-1.5), ls=1.05)])
gest = [("돌리기", "24", "클릭", "볼륨 0–24단계. 한 클릭이 2.5 dB다."),
        ("누르기", "3", "소스", "FM → 블루투스 → USB-C 순서로 돈다."),
        ("길게 누르기", "2", "초", "수면 타이머 15 → 30 → 45분, 다시 누르면 끈다.")]
rule(s, 3.12, INK, MX, 5.55)
for i, (gn, num, unit, ds) in enumerate(gest):
    y0 = 3.28 + i * 1.08
    text(s, MX, y0, 2.6, 0.36, P(gn, S(SER6, 17, INK)))
    text(s, MX, y0 + 0.42, 3.0, 0.45, P(ds, S("reg", 9.5, MUTED), ls=1.4))
    text(s, 3.75, y0 - 0.12, 1.8, 0.75, P([(num, S(SER3, 38, ACC if i == 0 else INK, spc=-1)), (" " + unit, S("reg", 10, MUTED))], a="r"))
    line(s, MX, y0 + 0.98, 5.55, y0 + 0.98, LINE, 0.5)

divider("04", "가격과 출시", "세 가지 구성, 21일 사전 예약 4,820대. 2027년 38,000대 판매 계획과 파트너 매장 22곳의 일정.",
        None, [("p.17", "라인업 — 세 가지 구성과 가격"), ("p.18", "사전 예약 — 21일 4,820대"), ("p.19", "2027 판매 계획 — 38,000대"),
               ("p.20", "출시 일정 — 파트너 22곳")], "p.16 — p.20")

# ═════════════════════════════ 17 라인업 ═════════════════════════════
s = new(L_BODY, "lineup-price",
        f"[{L_BODY}] 라인업 원형. 실루엣은 실제 치수 비율(같은 축척)로 한 바닥선에 세우고, 표 열 폭을 실루엣 칸과 맞춘다. "
        "주력 열만 음영과 테라코타 가격. 예약 비중 막대는 셀 안 미니 막대이며 합 100%를 유지한다.")
kicker(s, "CHAPTER 04 · PRICE & LAUNCH — LINEUP")
title(s, "세 가지 구성 중 예약의 59%가 389,000원 R1 단품에 몰렸다")
k_ = 0.008
colsL = [1.625, 2.084, 2.788, 5.236]
FLR = 3.78
xs_ = [MX]
for c_ in colsL:
    xs_.append(xs_[-1] + c_)
line(s, MX, FLR + 0.075 * 0, MX + CW, FLR, LINE, 0.75)
pr = [(1, 198, 148, "cream"), (2, 286, 212, "terra")]
for (ci, wmm, hmm, fin) in pr:
    wv = wmm * k_
    xl = xs_[ci] + (colsL[ci] - wv) / 2
    radio(s, xl, FLR - hmm * k_, wv, fin, detail=False)
    dim_h(s, xl, xl + wv, FLR + 0.17, f"{wmm} mm", MUTED, MUTED, 8, above=False, f="reg")
wv = 286 * k_
gap_ = 0.16
xl = xs_[3] + (colsL[3] - 2 * wv - gap_) / 2
for j in range(2):
    radio(s, xl + j * (wv + gap_), FLR - 212 * k_, wv, "ink", detail=False)
dim_h(s, xl, xl + 2 * wv + gap_, FLR + 0.17, "286 mm × 2 · 스테레오", MUTED, MUTED, 8, above=False, f="reg")
text(s, MX, 2.05, 1.5, 0.4, [P("실측 비율", S("med", 8.5, MUTED, spc=1.2)), P("세 모델 같은 축척", S("reg", 8, MUTED))])
tb = Table(s, MX, 4.25, colsL, [0.5, 0.52, 0.5, 0.46, 0.44])
lab = ["모델", "가격 (부가세 포함)", "구성", "사전 예약 대수", "예약 비중"]
data = [["R1 mini", "R1", "R1 페어"],
        ["259,000원", "389,000원", "729,000원"],
        ["본체 1대 · 15 W · 크림 외 2색", "본체 1대 · 30 W · 3색", "본체 2대 · 60 W 스테레오 · 단품 2대보다 49,000원 낮다"],
        ["1,060대", "2,840대", "920대 (460세트)"],
        ["22.0%", "58.9%", "19.1%"]]
for c in range(1, 4):
    if c == 2:
        for r in range(5):
            tb.fill(r, c, SURF)
for r in range(5):
    tb.cell(r, 0, P(lab[r], S("med", 9, MUTED)), ml=0.0)
    for c in range(3):
        v = data[r][c]
        if r == 0:
            st = S(SER6, 16, INK)
        elif r == 1:
            st = S(SER6, 18, ACC if c == 1 else INK, spc=-0.3)
        elif r == 4:
            st = S("semi", 10, ACC if c == 1 else INK)
        else:
            st = S("reg", 9.5, INK)
        tb.cell(r, c + 1, P(v, st), ml=0.14)
    tb.hline(r, INK if r == 0 else LINE, 0.75 if r == 0 else 0.5, side="T")
tb.hline(4, LINE, 0.5, side="B")
tb.border(0, 2, "T", ACC, 1.5)
tb.finalize()
for c, pct in ((1, 22.0), (2, 58.9), (3, 19.1)):
    x_, y_, w_, h_ = tb.cell_xy(4, c)
    box(s, x_ + 0.85, y_ + h_ / 2 - 0.04, 1.1 * pct / 58.9, 0.08, fill=ACC if c == 2 else NEU)
    x_, y_, w_, h_ = tb.cell_xy(0, c)
    for j, col in enumerate((SURF, ACC, INK)):
        chip(s, x_ + w_ - 0.62 + j * 0.18, y_ + h_ / 2 - 0.065, col, 0.13, edge=NEU if col == SURF else None)
src(s, "주: 사전 예약 2026.12.09–12.29, 대수 기준(페어 1세트 = 2대). 비중 합계 100.0%.\n출처: 온새 사운드 자사몰 주문 데이터(2026.12.30 집계)")

# ═════════════════════════════ 18 히어로 차트 (다크) ═════════════════════════════
s = new(L_DARK, "hero-preorder-chart",
        f"[{L_DARK}] 히어로 차트(데이터 편집 가능). 슬라이드 폭 전체를 쓰는 누적 라인 1개와 직접 주석(돌파 시점·목표선·마감 치수선)이 디자인이다. "
        "값을 바꾸면 bar_geom으로 점 좌표를 다시 계산해 주석·치수선을 옮기고, 큰 숫자와 목표 대비 비율을 함께 고친다.")
kicker(s, "CHAPTER 04 · PRICE & LAUNCH — EXHIBIT 02 PRE-ORDER", SER2)
title(s, "사전 예약 21일, 목표 3,000대를 11일 만에 넘겨 4,820대로 마감했다", BG)
hx, hy, hw, hh = MX, 2.0, CW, 4.55
HPL = (0.01, 0.06, 0.88, 0.85)
cc, _, vy, (PX, PY, PWW, PHH) = bar_geom(hx, hy, hw, hh, HPL, 21, 0, 5000)
for wk in (7, 14):
    xb = (cc(wk - 1) + cc(wk)) / 2
    line(s, xb, PY + 0.4, xb, PY + PHH, INK3, 0.5, dash="dash")
for i, lab in enumerate(("1주차", "2주차", "3주차")):
    text(s, cc(i * 7), PY + PHH - 0.24, 1.0, 0.2, P(lab, S("med", 8, SER2, spc=0.8)))
line(s, PX, vy(3000), PX + PWW, vy(3000), SER2, 0.75, dash="dash")
text(s, PX + PWW - 2.6, vy(3000) + 0.05, 2.5, 0.2, P("목표 3,000대", S("med", 8.5, SER2), a="r"))
cd = CategoryChartData()
cd.categories = [f"D{i + 1}" for i in range(21)]
cd.add_series("누적 예약(대)", CUM, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(hx), E(hy), E(hw), E(hh), cd).chart
chart_base(ch, 8, SER2, plot_layout=HPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 5000
ch.value_axis.has_major_gridlines = False
axis_style(ch.category_axis, SER2, 8, line=INK3)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.marker.style = XL_MARKER_STYLE.NONE
sr.format.line.color.rgb = rgb(ACC)
sr.format.line.width = Pt(2.75)
chart_fonts(ch)
text(s, MX, 1.95, 5.0, 1.55, P([("4,820", S(SER3, 96, BG, spc=-3)), ("대", S("reg", 22, BG))], ls=0.95))
text(s, MX + 0.05, 3.36, 5.0, 0.22, P("목표 3,000대 대비 161% · 예약 매출 17.1억 원", S("reg", 10, SER2)))
for (i, lab, dx, dy, al) in ((2, "D3 · 누적 1,000대 돌파", 0.1, 0.1, "l"), (10, "D11 · 리뷰 공개 당일 690대 — 목표 달성", 0.1, 0.16, "l")):
    dot(s, cc(i), vy(CUM[i]), 0.11, ACC if i == 10 else BG)
    line(s, cc(i), vy(CUM[i]) + 0.06, cc(i), vy(CUM[i]) + dy + 0.14, SER2, 0.5)
    text(s, cc(i) + dx - 0.1, vy(CUM[i]) + dy + 0.16, 3.4, 0.22, P(lab, S("med", 9, BG if i == 10 else SER2)))
dot(s, cc(20), vy(CUM[20]), 0.11, ACC)
dim_v(s, cc(20) + 0.24, vy(CUM[20]), vy(CUM[17]), "", BG, BG, 8)
text(s, cc(20) + 0.4, vy(CUM[20]) - 0.16, 1.3, 0.3, P("4,820", S(SER6, 15, BG)))
text(s, cc(20) + 0.4, vy(CUM[20]) + 0.16, 1.3, 0.4, [P("+700대", S("semi", 9, ACC_TT)), P("마감 3일", S("reg", 8, SER2))])
src(s, "주: 2026.12.09(D1)–12.29(D21) 자사몰 사전 예약, 대수 기준. 예약 매출 = 모델별 대수 × 출시가.\n출처: 온새 사운드 자사몰 주문 데이터(2026.12.30 집계)", SER2)

# ═════════════════════════════ 19 판매 계획 + 도넛 ═════════════════════════════
s = new(L_BODY, "sales-plan-donut",
        f"[{L_BODY}] 차트 2개 비대칭 원형(7열 + 5열). 왼쪽 누적 막대는 두 톤(직영 #C8BFAD, 파트너 테라코타)과 위 합계 라벨, 아래 파트너 비중 행. "
        "오른쪽 도넛은 3조각 이하, 중앙에 세리프 수치. replace_data 후 합계 라벨·비중 행을 다시 계산한다.")
kicker(s, "CHAPTER 04 · PRICE & LAUNCH — EXHIBIT 03–04")
title(s, "2027년 38,000대를 팔고, 파트너 채널 비중을 35%에서 57%로 올린다")
text(s, MX, 2.0, 4.2, 0.22, P([("분기별 판매 계획", S("semi", 11, INK)), ("  대", S("reg", 9, MUTED))]))
chip(s, 4.75, 2.06, NEU)
text(s, 4.93, 2.0, 0.8, 0.22, P("직영", S("med", 8.5, INK)))
chip(s, 5.6, 2.06, ACC)
text(s, 5.78, 2.0, 1.2, 0.22, P("파트너", S("med", 8.5, INK)))
bx_, by_, bw_, bh_ = MX, 2.3, 6.6, 3.95
BPL = (0.0, 0.11, 1.0, 0.8)
cd = CategoryChartData()
cd.categories = ["1Q 2027", "2Q", "3Q", "4Q"]
cd.add_series("직영", PLAN_D, number_format='#,##0')
cd.add_series("파트너", PLAN_P, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(bx_), E(by_), E(bw_), E(bh_), cd).chart
chart_base(ch, 9, MUTED, plot_layout=BPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 15000
ch.value_axis.has_major_gridlines = False
axis_style(ch.category_axis, MUTED, 9, line=LINE)
pl = ch.plots[0]
pl.gap_width = 67
pl.overlap = 100
for i, (col, lc) in enumerate(((NEU, INK), (ACC, SURF))):
    sr = pl.series[i]
    fill_of(sr.format, col)
    dl = sr.data_labels
    dl.show_value = True
    dl.number_format = '#,##0'
    dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.CENTER
    dl.font.size = Pt(9)
    dl.font.color.rgb = rgb(lc)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PWW, PHH) = bar_geom(bx_, by_, bw_, bh_, BPL, 4, 67, 15000)
for i in range(4):
    tot = PLAN_D[i] + PLAN_P[i]
    text(s, cc(i) - 0.8, vy(tot) - 0.34, 1.6, 0.3, P(f"{tot:,}", S(SER6, 14, INK), a="c"))
    text(s, cc(i) - 0.8, PY + PHH + 0.3, 1.6, 0.2, P(f"파트너 {round(PLAN_P[i] / tot * 100)}%", S("semi" if i in (0, 3) else "reg", 8.5, ACC if i in (0, 3) else MUTED), a="c"))
line(s, 7.62, 2.0, 7.62, 6.6, LINE, 0.5)
text(s, 7.85, 2.0, 4.6, 0.22, P([("사전 예약 마감별 비중", S("semi", 11, INK)), ("  n = 4,820대", S("reg", 9, MUTED))]))
cd = CategoryChartData()
cd.categories = [f[0] for f in FINISH]
cd.add_series("예약 대수", [f[1] for f in FINISH], number_format='#,##0')
dg = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(7.85), E(2.55), E(2.75), E(2.75), cd).chart
chart_base(dg, 9, MUTED, plot_layout=(0.03, 0.03, 0.94, 0.94))
dn = dg._chartSpace.find('.//' + qn('c:doughnutChart'))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "68")):
    el = dn.find(qn(tag))
    if el is not None:
        el.set("val", val)
for i, (_, _, col) in enumerate(FINISH):
    fill_of(dg.plots[0].series[0].points[i].format, col, line=BG, lw=1.5)
chart_fonts(dg)
text(s, 7.85, 3.55, 2.75, 0.75, [P([("4,820", S(SER6, 24, INK, spc=-0.5)), ("대", S("reg", 10, MUTED))], a="c"), P("사전 예약", S("reg", 8.5, MUTED), a="c")])
for i, (nm, v, col) in enumerate(FINISH):
    y0 = 2.85 + i * 0.72
    chip(s, 10.8, y0 + 0.08, col, 0.14, edge=None)
    text(s, 11.02, y0, 1.5, 0.24, P(nm, S("semi", 10, INK)))
    text(s, 11.02, y0 + 0.25, 1.5, 0.2, P(f"{v:,}대", S("reg", 8.5, MUTED)))
    text(s, 11.6, y0 - 0.02, 0.93, 0.4, P([(f"{round(v / 4820 * 100)}", S(SER6, 20, INK, spc=-0.4)), ("%", S("reg", 9, MUTED))], a="r"))
    line(s, 10.8, y0 + 0.6, 12.533, y0 + 0.6, LINE, 0.5)
text(s, 7.85, 5.55, 4.68, 0.7, P("1분기 시유 계획은 예약 비율 46 : 31 : 23을 그대로 따른다. 테라코타는 무유 마감이라 시유 공정을 건너뛴다.",
                                 S("reg", 9.5, MUTED), ls=1.45))
src(s, "주: 판매 계획은 대수 기준이며 1분기 직영에 사전 예약 4,820대 출고를 포함한다. 연간 파트너 비중 48.7%.\n출처: 온새 사운드 2027 사업 계획(2027.01)")

# ═════════════════════════════ 20 출시 로드맵 ═════════════════════════════
s = new(L_BODY, "launch-roadmap",
        f"[{L_BODY}] 다중 트랙 로드맵 원형. 월 칸 1.448in, 트랙 4개(직영·파트너·프레스·생산). 오늘 선만 테라코타 점선이다. "
        "날짜를 바꾸면 DX(월, 일)로 좌표를 다시 계산하고, 생산 막대 높이는 월 생산 대수에 비례시킨다.")
kicker(s, "CHAPTER 04 · PRICE & LAUNCH — ROADMAP")
title(s, "1월 15일 직영 출시 후, 4월까지 파트너 매장을 22곳으로 넓힌다")
RX0, MW = 2.4, (12.533 - 2.4) / 7
DAYS = [31, 31, 28, 31, 30, 31, 30]
DX = lambda m, d: RX0 + (m + (d - 1) / DAYS[m]) * MW
for m, nm in enumerate(["12월", "1월", "2월", "3월", "4월", "5월", "6월"]):
    line(s, RX0 + m * MW, 2.3, RX0 + m * MW, 6.6, LINE, 0.5)
    text(s, RX0 + m * MW + 0.06, 2.02, 0.7, 0.24, P(nm, S(SER6, 12, INK)))
    if m in (0, 1):
        text(s, RX0 + m * MW + 0.6, 2.06, 0.7, 0.2, P("2026" if m == 0 else "2027", S("reg", 8, MUTED)))
line(s, RX0, 2.3, 12.533, 2.3, INK, 0.75)
tracks = [("직영", "자사몰 · 쇼룸", 2.42), ("파트너", "편집숍 · 백화점", 3.62), ("프레스", "미디어", 4.72), ("생산", "월 생산 대수", 5.5)]
for (nm, sub_, y0) in tracks:
    text(s, MX, y0 + 0.02, 1.5, 0.3, P(nm, S(SER6, 14, INK)))
    text(s, MX, y0 + 0.32, 1.5, 0.2, P(sub_, S("reg", 8.5, MUTED)))
for yy in (3.5, 4.6, 5.38):
    line(s, MX, yy, 12.533, yy, LINE, 0.5)
# 직영
box(s, DX(0, 9), 2.98, DX(0, 30) - DX(0, 9), 0.13, fill=INK)
text(s, DX(0, 9), 2.5, 1.28, 0.42, [P("12.09–12.29 사전 예약", S("med", 8.5, INK)), P("4,820대", S("reg", 8.5, MUTED))])
dot(s, DX(1, 15), 3.045, 0.14, INK)
line(s, DX(1, 15) + 0.1, 3.045, 12.533, 3.045, NEU, 1.0, dash="dash")
text(s, DX(1, 15) + 0.12, 2.66, 3.4, 0.22, P("01.15 정식 출시 · 성수 쇼룸 개장 → 자사몰 상시 판매", S("med", 8.5, INK)))
# 파트너
for (m, d, lab, up) in ((2, 3, "02.03 편집숍 18곳 입점", True), (4, 7, "04.07 백화점 4곳 정식 입점 — 합계 22곳", True)):
    dot(s, DX(m, d), 4.12, 0.14, INK)
    text(s, DX(m, d) + 0.1, 3.8, 3.3, 0.22, P(lab, S("med", 8.5, INK)))
box(s, DX(3, 10), 4.32, DX(4, 7) - DX(3, 10), 0.11, fill=NEU)
text(s, DX(3, 10), 4.36 + 0.06, 2.6, 0.2, P("03.10–04.06 백화점 팝업 4곳", S("reg", 8, MUTED)))
# 프레스
line(s, RX0, 5.08, 12.533, 5.08, LINE, 0.5)
for (m, d, lab, up) in ((0, 2, "12.02 프레스 프리뷰", True), (0, 19, "12.19 리뷰 공개 (D11)", False), (5, 20, "05.20 봄 한정 유약 공개", True)):
    dot(s, DX(m, d), 5.08, 0.12, INK)
    if up:
        text(s, DX(m, d) + 0.08, 4.8, 2.2, 0.22, P(lab, S("med", 8.5, INK)))
    else:
        text(s, DX(m, d) - 1.6, 5.17, 1.52, 0.22, P(lab, S("med", 8.5, MUTED), a="r"))
# 생산
PROD = [2000, 2400, 2600, 3000, 2600, 2700, 2700]
assert sum(PROD[1:4]) == 8000 and sum(PROD[4:7]) == 8000
for m, v in enumerate(PROD):
    hbar = 0.95 * v / 3000
    box(s, RX0 + m * MW + 0.1, 6.55 - hbar, MW - 0.2, hbar, fill=NEU if m else LINE)
    text(s, RX0 + m * MW + 0.1, 6.55 - hbar + 0.04, MW - 0.2, 0.2, P(f"{v:,}", S("semi", 8.5, INK), a="c"))
# 오늘 선
xt = DX(1, 6)
line(s, xt, 2.3, xt, 6.6, ACC, 1.0, dash="sysdash")
text(s, xt + 0.06, 3.52, 1.6, 0.2, P("오늘 · 01.06 브리핑", S("semi", 8.5, ACC)))
src(s, "주: 12월 생산 2,000대는 예약 출고용 초도 물량. 분기 생산 1Q·2Q 각 8,000대 = 판매 계획(p.19)과 같다.\n출처: 온새 사운드 2027 출시·생산 계획(2027.01)")

# ═════════════════════════════ 21 마무리 (다크) ═════════════════════════════
s = new(L_DARK, "closing",
        f"[{L_DARK}] 마무리 원형. 0.5in 도면 격자 위에 제품을 헤어라인 도면(채움 없음)으로 그리고 치수선 2개를 테라코타 라벨로 단다. "
        "제목 플레이스홀더를 왼쪽 큰 문장(48pt)으로 쓰고 아래 연락처 3칸만 교체한다.")
for i in range(1, 27):
    line(s, i * 0.5, 0, i * 0.5, H, INK2, 0.5)
for j in range(1, 15):
    line(s, 0, j * 0.5, W, j * 0.5, INK2, 0.5)
s._element.set("showMasterSp", "0")
CWD = 5.6
cxl = 6.55
ctop = 1.95
g = radio(s, cxl, ctop + 0.25, CWD, "ink", outline=LINE)
bot = ctop + 0.25 + g["H"]
dim_h(s, cxl, cxl + CWD, ctop - 0.05, "W 286", LINE, ACC, 11)
dim_v(s, cxl + CWD + 0.35, ctop + 0.25, bot, "H 212", LINE, ACC, 11)
text(s, cxl, bot + 0.18, CWD, 0.2, P("FIG. 08 — 온새 R1 · 정면도 · 단위 mm", S("med", 8, SER2, spc=0.6), a="r"))
kicker(s, "SEE YOU IN STORE", SER2, y=0.5)
tp = s.shapes.title
tp.left, tp.top, tp.width, tp.height = E(MX), E(2.2), E(5.6), E(2.4)
cs = S(SER6, 48, BG, spc=-1.8)
fill_tf(tp.text_frame, [P("흙으로 구운 소리,", cs, ls=1.1), P([("1월 15일", S(SER6, 48, ACC, spc=-1.8)), ("부터.", cs)], ls=1.1)])
_check_fit([P("흙으로 구운 소리,", cs, ls=1.1), P("1월 15일부터.", cs, ls=1.1)], 5.6, 2.4, label="closing")
rule(s, 5.25, INK3, MX, 6.0)
for i, (k, v1, v2) in enumerate([("PARTNER DESK", "박도윤 리테일 리드", "partners@onsae.example"),
                                 ("ORDER", "발주 마감 매월 20일", "최소 발주 R1 6대"),
                                 ("DEMO", "매장 시연기 무상 대여", "2주 · 매장당 1대")]):
    x0 = MX + i * 1.75
    text(s, x0, 5.4, 1.7, 0.2, P(k, S("med", 7.5, SER2, spc=1.4)))
    text(s, x0, 5.62, 1.7, 0.22, P(v1, S("med", 9.5, BG)))
    text(s, x0, 5.84, 1.7, 0.22, P(v2, S("reg", 8.5, SER2)))

D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
if not os.path.exists(os.path.join(HERE, "_preview.json")):
    json.dump([1, 8, 18, 15, 4, 17], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(NAMES)} holes={N_HOLES} warns={len(WARN)}")
