# -*- coding: utf-8 -*-
"""Folio 포트폴리오 키노트 — v5 네이티브 템플릿 (가상 크리에이티브 스튜디오 '결 스튜디오' 크리덴셜 21장)."""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *                      # noqa
from kit import _check_fit, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 tokens.json + 같은 계열 명도 단계) ─────────────────────────
BG, SUR, INK, MUT, COR, DL = "F7F7F5", "FFFFFF", "141414", "9A9A9A", "FF5C35", "CFCFCB"
INK2, INK3, INK4 = "3A3A38", "2A2A2A", "5C5C5A"           # 잉크 틴트
LINE = "E2E1DC"                                            # 데이터 연 계열의 밝은 단계
COR_T, COR_D = "FFB8A6", "D9441F"                          # coral 틴트·셰이드
STONE = ("E6E4DE", "C2BFB6")

D = Deck({"name": "Folio Portfolio", "colors": {
    "dk1": INK, "lt1": SUR, "dk2": INK2, "lt2": BG, "accent1": COR, "accent2": MUT,
    "accent3": DL, "accent4": INK2, "accent5": COR_T, "accent6": COR_D, "hlink": COR, "folHlink": MUT},
    "major": "Plus Jakarta Sans", "minor": "Pretendard"})
L1, L2, L3, L4, L5 = "F1 표지·포스터", "F2 본문 · 인덱스 타이틀", "F3 케이스 스프레드 7:5", "F4 다크 간지", "F5 풀블리드"
D.keep_layouts({0: L1, 5: L2, 1: L3, 2: L4, 6: L5})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")

# ── 그리드 (1280×720 원본 px × 0.75 = pt, 64px = 0.667in) ──────────────────
W, H = 13.333, 7.5
ML, MR = 0.667, 12.666
COL, GUT = 0.7708, 0.25
def cx(i): return ML + i * (COL + GUT)
def span(n): return n * COL + (n - 1) * GUT
SPLIT = 7.688            # 7:5 경계 (이미지 쪽 끝)
RX = cx(7) + 0.125       # 7:5 콘텐츠 시작 7.938
RW = MR - RX

JK8, JK7, JK6, JK5, JK4, JK3 = (face("plusjakartasans", w) for w in (800, 700, 600, 500, 400, 300))
K_TOP = 0.108            # 거대 숫자: 상자 top → 숫자 윗선 오프셋(em) — 렌더 보정값

def tag(t, c=MUT, s=8, f=None): return (t, S(f or JK7, s, c, spc=1.6))
def ST(f, s, c=INK, **k): return S(f, s, c, **k)
T_TITLE = ST("bold", 27, INK, spc=-1.0)


def ph(s, idx):
    return next(p for p in s.placeholders if p.placeholder_format.idx == idx)


def drop_ph(s, idx):
    for p in list(s.placeholders):
        if p.placeholder_format.idx == idx:
            p._element.getparent().remove(p._element)


def put(shape, x, y, w, h):
    shape.left, shape.top, shape.width, shape.height = E(x), E(y), E(w), E(h)


def title(s, paras, box=None, label="title"):
    t = s.shapes.title
    if box:
        put(t, *box)
    paras = paras if isinstance(paras, list) else [paras]
    for q in paras:
        if q["ls"] == 1.15:
            q["ls"] = 1.08
    fill_tf(t.text_frame, paras)
    _check_fit(paras, t.width / 914400, t.height / 914400, label=label)


def body_ph(s, idx, paras, box=None):
    p = ph(s, idx)
    if box:
        put(p, *box)
    paras = paras if isinstance(paras, list) else [paras]
    fill_tf(p.text_frame, paras)
    _check_fit(paras, p.width / 914400, p.height / 914400, label=f"ph{idx}")


def kicker(s, num, label, dark=False, x=ML, y=0.6):
    text(s, x, y, 6.0, 0.22, P([(num, ST(JK8, 8.5, COR, spc=1)),
                                ("  —  " + label, ST(JK7, 8, MUT if dark else INK, spc=1.8))]), wrap=False, check=False)


def fnote(s, t, y=6.46, w=10.6, c=MUT):
    text(s, ML, y, w, 0.26, P(t, ST("reg", 7.5, c), ls=1.2))


def bignum(s, x, gy, runs, size, w=None, a="l", h=None):
    """거대 숫자 — gy = 숫자 윗선(cap top) y. 상자 위치는 K_TOP으로 보정."""
    paras = P(runs, a=a, ls=0.9)
    w = w or text_fit_w(paras) + 0.3
    return text(s, x, gy - K_TOP * size / 72, w, h or size * 1.1 / 72, paras, check=False, wrap=False)


def crop(s, x, y, w, h, color=COR, arm=0.2, off=0.08, lw=1.0):
    """시그니처 — 인쇄 교정쇄의 재단 표시(crop mark)."""
    for (px, py, sx, sy) in ((x, y, -1, -1), (x + w, y, 1, -1), (x, y + h, -1, 1), (x + w, y + h, 1, 1)):
        line(s, px + sx * off, py, px + sx * (off + arm), py, color, lw)
        line(s, px, py + sy * off, px, py + sy * (off + arm), color, lw)


# ── 작품 플레이트 (이미지 슬롯을 대신하는 네이티브 추상 비주얼) ─────────────
TONES = {
    "coral": ([(0, "FF8A66"), (0.5, COR), (1, COR_D)], 45, "lin"),
    "ink":   ([(0, INK2), (1, INK)], 60, "lin"),
    "night": ([(0, INK2), (1, INK)], 0, "circle"),
    "stone": ([(0, STONE[0]), (1, STONE[1])], 45, "lin"),
    "paper": ([(0, SUR), (1, "E6E4DE")], 90, "lin"),
    "ember": ([(0, COR), (0.55, COR_D), (1, INK)], 50, "lin"),
}
DARK_TONES = {"coral", "ink", "night", "ember"}


def plate(s, x, y, w, h, tone):
    r = box(s, x, y, w, h, fill=INK)
    g, ang, kind = TONES[tone]
    set_fill(r, grad=g, angle=ang, kind=kind)
    return r


def grain(s, x, y, w, h, n=24, color="FFFFFF", alpha=0.5, lw=0.75, accent=None, amp=0.18, steps=40, cxr=0.62):
    """결(grain) — 등고선 필드. 스튜디오 이름에서 온 표지 아트워크."""
    for k in range(n):
        t = k / (n - 1)
        y0 = y + h * (0.03 + 0.94 * t)
        hk = math.sin(math.pi * t)
        pts = []
        for j in range(steps + 1):
            u = j / steps
            g = math.exp(-((u - cxr) / 0.2) ** 2) + 0.4 * math.exp(-((u - 0.18) / 0.11) ** 2)
            d = h * amp * hk * g + h * 0.01 * math.sin(2 * math.pi * (u * 1.4 + t * 0.7))
            pts.append((x + w * u, min(y + h, max(y, y0 - d))))
        acc = accent and k == n // 2 + 2
        sh = poly(s, pts, line=accent if acc else color, lw=1.5 if acc else lw, closed=False)
        if not acc and alpha < 1:
            line_alpha(sh, alpha)


def art_screens(s, x, y, w, h, rows=4):
    sw = min(0.25 * w, 0.78 * h * 0.47)
    sh = sw / 0.47
    gap = (w - 3 * sw) / 4
    for i in range(3):
        sx = x + gap + i * (sw + gap)
        sy = y + (h - sh) / 2 + (-0.05 * h if i == 1 else 0.04 * h)
        p = sw * 0.09
        box(s, sx, sy, sw, sh, fill=SUR)
        box(s, sx + p, sy + p * 1.2, sw * 0.42, sh * 0.024, fill=INK)
        cf = (INK, COR, BG)[i]
        box(s, sx + p, sy + sh * 0.12, sw - 2 * p, sh * 0.22, fill=cf, line=DL if i == 2 else None, lw=0.5)
        box(s, sx + p * 2, sy + sh * 0.25, sw * 0.42, sh * 0.03, fill=SUR if i < 2 else INK)
        for r in range(rows):
            ry = sy + sh * (0.42 + r * 0.095)
            box(s, sx + p, ry, sh * 0.045, sh * 0.045, fill=DL)
            box(s, sx + p + sh * 0.07, ry + sh * 0.012, sw * 0.42, sh * 0.016, fill=DL)
            box(s, sx + sw - p - sw * 0.16, ry + sh * 0.012, sw * 0.16, sh * 0.016, fill=INK if r == 0 else DL)
        box(s, sx + p, sy + sh - p - sh * 0.065, sw - 2 * p, sh * 0.065, fill=COR if i == 0 else INK)


def art_bags(s, x, y, w, h, before=False):
    base = y + h * 0.92
    line(s, x + w * 0.04, base, x + w * 0.96, base, "FFFFFF" if not before else INK4, 0.5)
    if before:
        spec = [(0.13, 0.62, "B9B6AD", "rect"), (0.12, 0.48, SUR, "oval"), (0.14, 0.7, INK4, "rect"),
                (0.11, 0.55, "E6E4DE", "diamond"), (0.13, 0.66, INK2, "oval"), (0.12, 0.44, SUR, "rect")]
        xs = x + w * 0.06
        for (bw, bh, c, lab) in spec:
            bw, bh = bw * w, bh * h
            box(s, xs, base - bh, bw, bh, fill=c)
            box(s, xs, base - bh, bw, bh * 0.07, fill=MUT)
            lc = COR if lab == "oval" else (INK if c != INK2 else SUR)
            d = bw * 0.42
            box(s, xs + (bw - d) / 2, base - bh * 0.62, d, d * (0.6 if lab == "rect" else 1), fill=lc, shape=lab)
            xs += bw + w * 0.025
        return
    spec = [(0.2, 0.66, BG, "CFCFCB"), (0.22, 0.78, INK, INK2), (0.2, 0.6, "FFE3DB", COR_T)]
    tot = sum(b[0] for b in spec) * w
    xs = x + (w - tot - 2 * w * 0.05) / 2
    for (bw, bh, c, band) in spec:
        bw, bh = bw * w, bh * h
        box(s, xs, base - bh, bw, bh, fill=c)
        box(s, xs, base - bh, bw, bh * 0.07, fill=band)
        d = bw * 0.44
        box(s, xs + (bw - d) / 2, base - bh * 0.66, d, d, fill=COR, shape="oval")
        box(s, xs + bw * 0.25, base - bh * 0.66 + d + bh * 0.06, bw * 0.5, bh * 0.025, fill=SUR if c == INK else INK)
        box(s, xs + bw * 0.25, base - bh * 0.66 + d + bh * 0.11, bw * 0.3, bh * 0.018, fill=MUT)
        xs += bw + w * 0.05


def art_rings(s, x, y, w, h, n=8, dots=True):
    ccx, ccy = x + w * 0.56, y + h * 0.5
    rmax = min(0.44 * w, 0.44 * h)
    line(s, x + w * 0.04, ccy, x + w * 0.96, ccy, "FFFFFF", 0.5)
    for k in range(n):
        r = rmax * (k + 1) / n
        o = box(s, ccx - r, ccy - r, 2 * r, 2 * r, line=COR, lw=1.25 if k < 3 else 0.75, shape="oval")
        line_alpha(o, max(0.18, 1 - k * 0.11))
    d = rmax * 0.22
    box(s, ccx - d / 2, ccy - d / 2, d, d, fill=COR, shape="oval")
    if dots:
        rr = rmax * 1.0
        for k in range(16):
            a = 2 * math.pi * k / 16
            dd = rmax * 0.035
            o = box(s, ccx + rr * math.cos(a) - dd / 2, ccy + rr * math.sin(a) - dd / 2, dd, dd, fill=SUR, shape="oval")


def art_speed(s, x, y, w, h):
    lens = [0.55, 0.78, 0.38, 0.9, 0.62, 0.3, 0.7]
    bh = h * 0.042
    for i, ln_ in enumerate(lens):
        box(s, x + w * 0.06, y + h * (0.16 + i * 0.1), w * 0.62 * ln_, bh, fill=COR if i == 3 else INK)
    d = min(w * 0.3, h * 0.42)
    wx, wy = x + w * 0.9 - d, y + h * 0.9 - d
    box(s, wx, wy, d, d, line=INK, lw=2.0, shape="oval")
    box(s, wx + d * 0.36, wy + d * 0.36, d * 0.28, d * 0.28, fill=INK, shape="oval")


def art_bottles(s, x, y, w, h):
    base = y + h * 0.9
    line(s, x + w * 0.04, base, x + w * 0.96, base, DL, 0.5)
    spec = [(0.13, 0.5, COR_T, INK), (0.17, 0.68, INK, DL), (0.11, 0.42, SUR, INK), (0.15, 0.58, COR, INK)]
    tot = sum(b[0] for b in spec) * w + 3 * w * 0.06
    xs = x + (w - tot) / 2
    for (bw, bh, c, cap) in spec:
        bw, bh = bw * w, bh * h
        ch_ = bh * 0.16
        box(s, xs, base - bh + ch_, bw, bh - ch_, fill=c, line=DL if c == SUR else None, lw=0.5)
        box(s, xs + bw * 0.28, base - bh, bw * 0.44, ch_, fill=cap)
        box(s, xs + bw * 0.18, base - bh * 0.45, bw * 0.64, bh * 0.03, fill=SUR if c in (INK, COR) else INK)
        xs += bw + w * 0.06


def art_type(s, x, y, w, h, glyph="섬"):
    for k in range(5):
        ly = y + h * (0.2 + k * 0.15)
        o = line(s, x + w * 0.04, ly, x + w * 0.96, ly, "FFFFFF", 0.5)
        line_alpha(o, 0.35)
    size = min(h * 0.78, w * 0.62) * 72
    text(s, x + w * 0.06, y + h * 0.06, w * 0.9, h * 0.9, P(glyph, ST("black", size, "FFFFFF", spc=-2), ls=0.9),
         check=False, wrap=False)


CASES = [
    dict(n="01", c="하루온 뱅크", en="HARUON BANK", work="모바일 뱅킹 앱 리디자인", disc="DIGITAL PRODUCT", yr="2024",
         tone="ink", art="screens", kpi="MAU +61%"),
    dict(n="02", c="솔레 로스터스", en="SOLE ROASTERS", work="브랜드 아이덴티티·패키지", disc="BRAND", yr="2025",
         tone="coral", art="bags", kpi="보조 인지도 +23%p"),
    dict(n="03", c="마루시티 문화재단", en="MARUCITY", work="빛축제 아이덴티티·사인", disc="SPACE", yr="2022—25",
         tone="night", art="rings", kpi="방문객 2.2배"),
    dict(n="04", c="누비 모빌리티", en="NUBI", work="전기 스쿠터 브랜드·앱", disc="BRAND + DIGITAL", yr="2023",
         tone="stone", art="speed", kpi="출시 90일 설치 21만"),
    dict(n="05", c="온결 스킨랩", en="ONGYEOL", work="패키지·D2C 커머스", disc="BRAND + DIGITAL", yr="2025",
         tone="paper", art="bottles", kpi="D2C 비중 12→34%"),
    dict(n="06", c="모래섬 미술관", en="MORAESEOM", work="전시 그래픽·웨이파인딩", disc="SPACE", yr="2026",
         tone="ember", art="type", kpi="개관 첫 달 4.8만 명"),
]


def case_art(s, cs, x, y, w, h, small=False):
    a = cs["art"]
    if a == "screens":
        art_screens(s, x, y, w, h, rows=2 if small else 4)
    elif a == "bags":
        art_bags(s, x, y, w, h)
    elif a == "rings":
        art_rings(s, x, y, w, h, n=5 if small else 8, dots=not small)
    elif a == "speed":
        art_speed(s, x, y, w, h)
    elif a == "bottles":
        art_bottles(s, x, y, w, h)
    elif a == "type":
        art_type(s, x, y, w, h)


def case_plate(s, cs, x, y, w, h, mode="grid"):
    """mode: grid(번호+캡션) / thumb(번호만) / bare."""
    plate(s, x, y, w, h, cs["tone"])
    dark = cs["tone"] in DARK_TONES
    fg, sub = ("FFFFFF", "E6E4DE") if dark else (INK, INK4)
    if mode == "bare":
        return
    if mode == "thumb":
        case_art(s, cs, x + w * 0.06, y + h * 0.1, w * 0.88, h * 0.82, small=True)
        text(s, x + 0.07, y + 0.05, 0.6, 0.2, P(cs["n"], ST(JK8, 8, fg)), wrap=False, check=False)
        return
    big = w > 3.0
    ah = h - (0.62 if big else 0.5)
    case_art(s, cs, x + w * 0.05, y + 0.32, w * 0.9, ah - 0.32, small=not big)
    text(s, x + 0.14, y + 0.12, 0.8, 0.26, P(cs["n"], ST(JK8, 13.5 if big else 10.5, fg, spc=-0.3)), wrap=False, check=False)
    text(s, x + w - 2.4, y + 0.14, 2.26, 0.2, P(cs["disc"], ST(JK7, 6.5 if not big else 7, sub, spc=1.4), a="r"),
         wrap=False, check=False) if big else None
    cap = [P([(cs["c"], ST("semi", 10 if big else 8.5, fg)),
              ("  " + cs["work"] if big else "", ST("reg", 9, sub))], ls=1.1)]
    cap.append(P([(cs["kpi"], ST(JK7, 7.5 if big else 7, COR if not dark else ("FFFFFF" if cs["tone"] in ("coral", "ember") else COR_T), spc=0.4)),
                  ("   " + cs["yr"], ST("mono", 7.5, sub))], ls=1.1))
    text(s, x + 0.14, y + h - (0.5 if big else 0.43), w - 0.28, 0.42, cap)


# ── 레이아웃 구성 ─────────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L1]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 2.48, 4.2, 1.95, 50, "bold", INK,
                  spc=-1.6, ls=1.05, prompt="표지 제목 — 숫자가 든 두 줄")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.6, 3.9, 0.9, 12, "reg", MUT,
                  ls=1.4, prompt="부제 — 무엇을 담은 문서인지 한 문장")
lo = D.layouts[L2]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.88, 10.2, 1.05, 27, "bold", INK, spc=-1.0, ls=1.08,
                  prompt="결론을 담은 한 문장 헤드라인 (최대 2줄)")
lo = D.layouts[L3]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], RX, 2.35, RW, 1.05, 27, "bold", INK, spc=-1.0, ls=1.08,
                  prompt="케이스 결과를 담은 한 문장")
_body3 = [p for p in lo.placeholders if p.placeholder_format.idx == 1][0]
style_placeholder(_body3, RX, 3.42, RW, 0.9, 12, "reg", INK2, ls=1.45, prompt="케이스 캡션 — 무엇을 했고 무엇이 바뀌었나 (3줄 이내)")
lo = D.layouts[L4]
bg(lo, INK)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 2.2, 6.0, 0.85, 40, "bold", BG, spc=-1.6, ls=1.05,
                  prompt="섹션 이름")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 3.15, 5.2, 0.8, 12, "reg", MUT, ls=1.45,
                  prompt="이 섹션이 증명하는 것 한 문장")
for nm in (L1, L2, L3, L5):
    bg(D.layouts[nm], BG)
bg(D.prs.slide_master, BG)

sc = D.scratch()
FOOT = "GYEOL STUDIO  —  CREDENTIALS 2027"
for nm, dark in ((L2, False), (L4, True)):
    D.move_to_layout(text(sc, ML, 6.84, 5.0, 0.2, P(FOOT, ST(JK7, 7, MUT, spc=1.6)), wrap=False, check=False), nm)
for nm in (L2, L3, L4, L5):
    D.move_to_layout(text(sc, MR - 1.4, 6.845, 0.85, 0.2, P("FOLIO", ST("mono", 7.5, MUT, spc=0.6), a="r"),
                          wrap=False, check=False), nm)
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.5, 6.82, 0.5, 0.22, ST(JK7, 9, MUT if nm in (L4, L5) else INK)), nm)
D.move_to_layout(text(sc, RX, 6.84, 3.0, 0.2, P(FOOT, ST(JK7, 7, MUT, spc=1.6)), wrap=False, check=False), L3)

# ════════════════════════════════════════════════════════════════════════
# 01 표지
s = D.slide(L1, notes="[F1 표지·포스터] 오른쪽 63%를 coral 아트워크 플레이트가 지배한다. 플레이트 안 등고선(결)과 흰 재단 표시는 고정 모티프이니 지우지 말고, 제목·부제 플레이스홀더와 하단 메타 3칸의 글만 바꾼다. 제목은 숫자가 든 두 줄로 쓴다.")
plate(s, 4.95, 0, W - 4.95, H, "coral")
ax, ay, aw, ah = 5.85, 1.1, 6.65, 4.95
grain(s, ax, ay, aw, ah, n=26, alpha=0.55, accent=INK)
crop(s, ax, ay, aw, ah, color="FFFFFF", arm=0.24, off=0.1, lw=0.75)
text(s, ax, 0.6, 4.5, 0.2, P("GYEOL — 결  /  COVER ARTWORK  /  GRAIN STUDY №26", ST("mono", 7.5, "FFFFFF", spc=0.6)), wrap=False, check=False)
text(s, ax + aw - 2.0, 0.6, 2.0, 0.2, P("2019 — 2026", ST("mono", 7.5, "FFFFFF", spc=0.6), a="r"), wrap=False, check=False)
text(s, ax, 6.42, 4.8, 0.22, P([("결(grain)", ST("semi", 9.5, "FFFFFF")), ("  —  스튜디오의 이름이자 일하는 방식", ST("reg", 9.5, "FFE3DB"))]), wrap=False, check=False)
text(s, ax + aw - 2.4, 6.44, 2.4, 0.2, P("SELECTED WORK", ST(JK7, 7.5, "FFFFFF", spc=2.2), a="r"), wrap=False, check=False)
text(s, ML, 0.6, 4.0, 0.3, P([("GYEOL", ST(JK8, 15, INK, spc=3)), ("   결 스튜디오", ST("semi", 9.5, MUT))]), wrap=False, check=False)
text(s, ML, 2.22, 4.0, 0.2, P([tag("CREDENTIALS 2027", COR)]), wrap=False, check=False)
title(s, P([("64개의 브랜드,\n", ST("bold", 50, INK, spc=-2.2)), ("112번의 증명", ST("bold", 50, INK, spc=-2.2))], ls=1.05))
body_ph(s, 1, P("결 스튜디오 크리덴셜 — 선별 작업 6선과 일하는 방식, 그리고 지표로 확인한 결과 (2019.03–2026.11)", ST("reg", 12, MUT), ls=1.4))
line(s, ML, 5.78, 4.55, 5.78, INK, 0.75)
for i, (k, v) in enumerate((("PREPARED FOR", "제안 대상 기업명"), ("DATE", "2026.11"), ("EDITION", "v3.2 · 21p"))):
    xx = ML + i * 1.32
    text(s, xx, 5.92, 1.3, 0.18, P([tag(k, MUT, 7)]), wrap=False, check=False)
    text(s, xx, 6.14, 1.3, 0.25, P(v, ST("med", 10, INK)), wrap=False, check=False)

# 02 인덱스
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 섹션 인덱스. 왼쪽 거대 번호 행은 섹션 수만큼(3~5행) 복제하고, 오른쪽 컨택트 시트는 케이스 플레이트 축소판 6칸이다. 쪽 번호(p.)는 덱을 재배열한 뒤 다시 맞춘다.")
kicker(s, "00", "INDEX")
title(s, P("네 개의 장, 여섯 개의 작업", T_TITLE))
SECS = [("01", "스튜디오", "STUDIO", "결 스튜디오가 무엇으로 증명하는가 — 재의뢰율, 7년의 연표", "p.03—05"),
        ("02", "선별 작업", "SELECTED WORK", "지표로 결과를 확인한 여섯 개의 케이스", "p.06—11"),
        ("03", "방법", "METHOD", "16주, 다섯 단계 — 그리고 작업의 위치", "p.12—14"),
        ("04", "성과와 협업", "PROOF & PARTNERSHIP", "클라이언트의 말, 숫자, 팀, 계약 방식", "p.15—21")]
y0, rh = 1.95, 1.12
line(s, ML, y0, 8.1, y0, INK, 0.75)
for i, (n, kr, en, desc, pg) in enumerate(SECS):
    yy = y0 + i * rh
    bignum(s, ML - 0.04, yy + 0.2, [(n, ST(JK8, 60, COR if i == 0 else INK, spc=-2))], 60, w=1.9)
    text(s, 2.55, yy + 0.2, 4.4, 0.2, P([tag(en, MUT, 7.5)]), wrap=False, check=False)
    text(s, 2.55, yy + 0.4, 4.4, 0.4, P(kr, ST("bold", 19.5, INK, spc=-0.5)), wrap=False, check=False)
    text(s, 2.55, yy + 0.78, 4.6, 0.24, P(desc, ST("reg", 9.5, MUT)), wrap=False, check=False)
    text(s, 7.1, yy + 0.24, 1.0, 0.2, P(pg, ST("mono", 8, INK, spc=0.3), a="r"), wrap=False, check=False)
    line(s, ML, yy + rh, 8.1, yy + rh, DL, 0.5)
gx, tw, th = 8.65, 1.93, 1.18
text(s, gx, 1.95, 4.0, 0.2, P([tag("CONTACT SHEET — 6 CASES", INK, 7.5)]), wrap=False, check=False)
for i, cs in enumerate(CASES):
    xx, yy = gx + (i % 2) * (tw + 0.15), 2.27 + (i // 2) * 1.5
    case_plate(s, cs, xx, yy, tw, th, mode="thumb")
    text(s, xx, yy + th + 0.05, tw, 0.2, P([(cs["c"], ST("semi", 8.5, INK)), ("  " + cs["disc"], ST(JK6, 6.5, MUT, spc=0.8))]),
         wrap=False, check=False)

# 03 스테이트먼트 (임팩트)
s = D.slide(L4, notes="[F4 다크 간지] 섹션을 여는 한 문장. 제목 플레이스홀더에 3줄 이내 선언문을 넣고, 핵심 구절 하나만 coral로 칠한다. 본문 플레이스홀더에는 선언을 받치는 근거 수치 한 줄을 둔다. 재단 표시는 문장 블록에 맞춰 옮긴다.")
kicker(s, "01", "STUDIO", dark=True)
st54 = ST("bold", 54, BG, spc=-2.2)
title(s, [P("로고를 납품하는 대신,", st54, ls=1.08), P([("다시 찾아올 이유", ST("bold", 54, COR, spc=-2.2)), ("를", st54)], ls=1.08),
          P("설계합니다.", st54, ls=1.08)], box=(ML, 1.75, 9.6, 3.05))
crop(s, ML - 0.12, 1.62, 9.0, 3.25, arm=0.22)
body_ph(s, 1, [P([("64곳의 클라이언트 중 37곳이 두 번째 프로젝트를 맡겼다.", ST("semi", 12, BG))], ls=1.4),
               P("2019.03 창업부터 2026.11까지 누적. 재의뢰 = 첫 프로젝트 종료 후 24개월 안의 추가 계약.", ST("reg", 10.5, MUT), ls=1.4)],
        box=(ML, 5.3, 6.4, 0.75))
text(s, 9.3, 5.3, 3.37, 0.2, P([tag("RE-COMMISSION RATE", MUT, 7.5)], a="r"), wrap=False, check=False)
text(s, 9.3, 5.5, 3.37, 0.9, P([("37", ST(JK8, 48, BG, spc=-1.5)), (" / 64", ST(JK7, 19.5, MUT))], a="r", ls=0.95), check=False)

# 04 큰 숫자 (쇼피스)
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 쇼피스 — 덱의 핵심 수치 1개를 330pt로 키운다. 숫자는 Plus Jakarta Sans ExtraBold, 단위(%)는 1/3 크기 coral. 오른쪽 스펙 시트 5행은 숫자+단위+정의로만 쓰고 카드로 만들지 않는다.")
kicker(s, "01", "STUDIO")
title(s, P("클라이언트 열 곳 중 여섯 곳이 두 번째 프로젝트를 다시 맡겼다", T_TITLE), box=(ML, 0.88, 7.6, 1.05))
nb = bignum(s, ML - 0.12, 2.15, [("58", ST(JK8, 330, INK, spc=-14)), ("%", ST(JK8, 110, COR, spc=-2))], 330, w=7.6)
crop(s, ML - 0.05, 1.98, 7.45, 3.75, arm=0.22)
text(s, ML, 5.98, 7.2, 0.4, [P([("재의뢰율 57.8%", ST("semi", 9.5, INK)),
                                ("  —  64곳 중 37곳이 첫 프로젝트 종료 후 24개월 안에 두 번째 계약을 맺었다.", ST("reg", 9.5, MUT))], ls=1.3)])
sx0 = cx(8)
line(s, sx0, 1.98, MR, 1.98, INK, 0.75)
SPEC = [("112", "건", "누적 프로젝트", "2019.03—2026.11"), ("64", "곳", "클라이언트", "5개 산업"),
        ("26", "명", "팀", "4개 프랙티스 · 창업자 2명 포함"), ("48.0", "억 원", "FY2025 매출", "프로젝트 20건"),
        ("2.4", "억 원", "프로젝트당 평균", "FY2025 · 48.0억 ÷ 20건")]
for i, (v, u, k, d) in enumerate(SPEC):
    yy = 1.98 + i * 0.8
    text(s, sx0, yy + 0.14, 2.1, 0.55, P([(v, ST(JK8, 27, INK, spc=-0.8)), (" " + u, ST("semi", 10.5, INK))], ls=1.0), check=False)
    text(s, sx0 + 2.05, yy + 0.16, MR - sx0 - 2.05, 0.5, [P(k, ST("semi", 9.5, INK)), P(d, ST("reg", 8.5, MUT), ls=1.2)])
    line(s, sx0, yy + 0.8, MR, yy + 0.8, DL, 0.5)
fnote(s, "주: 재의뢰율 = 재의뢰 클라이언트 ÷ 전체 클라이언트(37 ÷ 64). 출처: 결 스튜디오 프로젝트 원장(가상), 2026.11 기준.")

# 05 타임라인
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 연표 원형. 위는 연도·사건, 수평 축의 원은 마일스톤(현재만 coral), 아래 막대는 같은 연도의 팀 규모다. 연도 수가 바뀌면 열 폭 = 12in ÷ 연도 수로 다시 나눈다.")
kicker(s, "01", "STUDIO")
title(s, P("세 명으로 시작해 7년 만에 26명, 네 개의 프랙티스가 됐다", T_TITLE))
TL = [("2019", "결 스튜디오 설립 — 브랜드 아이덴티티 3인 팀", 3), ("2020", "첫 공공 프로젝트, 지역 도서관 사인 시스템", 5),
      ("2021", "디지털 프로덕트 프랙티스 신설", 11), ("2022", "마루시티 빛축제 아이덴티티 (CASE 03)", 14),
      ("2023", "첫 해외 출시 — 누비 모빌리티 (CASE 04)", 16), ("2024", "하루온 뱅크 앱 출시 (CASE 01) · 공간·사인 신설", 19),
      ("2025", "솔레 로스터스 리브랜딩 (CASE 02) · 매출 48.0억", 23), ("2026", "스트래티지 프랙티스 신설 · 누적 112건", 26)]
colw, AXY, BASE, BMAX = 1.5, 3.62, 6.12, 1.75
line(s, ML, AXY, MR, AXY, INK, 0.75)
line(s, ML, BASE, MR, BASE, INK, 0.75)
for i, (yr, ev, hc) in enumerate(TL):
    xx = ML + i * colw
    cur = i == len(TL) - 1
    text(s, xx, 1.9, 0.6, 0.18, P(f"{i + 1:02d}", ST("mono", 7.5, MUT)), wrap=False, check=False)
    text(s, xx - 0.02, 2.06, 1.45, 0.5, P(yr, ST(JK8, 27, COR if cur else INK, spc=-1)), wrap=False, check=False)
    text(s, xx, 2.62, 1.36, 0.85, P(ev, ST("reg", 9.5, INK2), ls=1.3))
    box(s, xx, AXY - 0.07, 0.14, 0.14, fill=COR if cur else INK, shape="oval")
    bh = hc / 26 * BMAX
    box(s, xx, BASE - bh, 0.42, bh, fill=COR if cur else DL)
    text(s, xx, BASE - bh - 0.36, 1.2, 0.32, P([(str(hc), ST(JK8, 15, INK, spc=-0.5)), (" 명", ST("med", 8.5, MUT))]), wrap=False, check=False)
    ln_ = line(s, xx + 0.07, AXY + 0.1, xx + 0.07, BASE - bh - 0.42, DL, 0.75, dash="dot")
text(s, ML + 0.25, AXY + 0.16, 3.2, 0.2, P([tag("TEAM SIZE — 연말 기준, 2026 = 11월", MUT, 7)]), wrap=False, check=False)
fnote(s, "출처: 결 스튜디오 인사 기록(가상). 프랙티스 신설 — 브랜드 2019 · 디지털 프로덕트 2021 · 공간·사인 2024 · 스트래티지 2026.")

# 06 다크 간지
s = D.slide(L4, notes="[F4 다크 간지] 섹션 간지. 오른쪽 거대 번호(400pt)는 바닥에서 25% 이내로 잘려 나가는 것이 의도다. 번호 텍스트만 바꾸고 위치는 유지한다. 왼쪽 목록은 이 섹션이 담는 케이스와 쪽 번호다.")
kicker(s, "02", "SELECTED WORK", dark=True)
title(s, P("선별 작업 6선", ST("bold", 40, BG, spc=-1.6), ls=1.05))
body_ph(s, 1, P("2022년부터 2026년까지 출시한 작업 중 출시 지표로 결과를 확인한 여섯 건. 브랜드, 디지털 프로덕트, 공간을 고르게 담았다.", ST("reg", 12, MUT), ls=1.45))
bignum(s, 5.5, 2.62, [("02", ST(JK8, 500, BG, spc=-20))], 500, w=9.0)
crop(s, 5.72, 2.47, 7.75, 5.3, arm=0.26)
y0 = 4.28
line(s, ML, y0, 5.2, y0, INK4, 0.75)
for i, cs in enumerate(CASES):
    yy = y0 + i * 0.36
    text(s, ML, yy + 0.09, 0.4, 0.2, P(cs["n"], ST("mono", 8, COR)), wrap=False, check=False)
    text(s, ML + 0.45, yy + 0.07, 3.6, 0.24, P([(cs["c"], ST("semi", 10.5, BG)), ("   " + cs["work"], ST("reg", 9, MUT))]), wrap=False, check=False)
    pg = {"01": "08—09", "02": "10", "03": "11"}.get(cs["n"], "07")
    text(s, 4.4, yy + 0.09, 0.8, 0.2, P("p." + pg, ST("mono", 8, MUT), a="r"), wrap=False, check=False)
    line(s, ML, yy + 0.36, 5.2, yy + 0.36, INK3, 0.5)

# 07 작품 그리드
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 작품 그리드 — 크기가 다른 플레이트 6칸(5+4+3 / 3+2+2열). 플레이트는 사진 자리이므로 실제 작업 이미지를 같은 크기로 넣고 추상 도형은 지운다. 캡션 2줄(클라이언트·작업 / 지표·연도)은 유지한다.")
kicker(s, "02", "SELECTED WORK")
title(s, P("출시 지표로 결과를 확인한 여섯 개의 작업, 2022—2026", T_TITLE))
gy, g1, g2 = 1.9, 2.62, 1.98
GRID = [(2, ML, gy, span(5), g1 + 0.25 + g2), (0, cx(5), gy, span(4), g1), (1, cx(9), gy, span(3), g1),
        (3, cx(5), gy + g1 + 0.25, span(3), g2), (4, cx(8), gy + g1 + 0.25, span(2), g2), (5, cx(10), gy + g1 + 0.25, span(2), g2)]
for (ci, xx, yy, ww, hh) in GRID:
    case_plate(s, CASES[ci], xx, yy, ww, hh, mode="grid")

# 08 케이스 스프레드 01
s = D.slide(L3, notes="[F3 케이스 스프레드 7:5] 왼쪽 7열은 작업 이미지(블리드), 오른쪽 5열은 거대 케이스 번호·결과 헤드라인·캡션·결과 수치·메타 표. 이미지는 플레이트 위치에 그대로 넣는다. 결과 수치는 coral 1개만.")
case_plate(s, CASES[0], 0, 0, SPLIT, H, mode="bare")
art_screens(s, 0.45, 0.85, SPLIT - 0.9, H - 1.8)
text(s, 0.45, 0.42, 1.5, 0.3, P("№ 01", ST(JK8, 12, "FFFFFF", spc=0.5)), wrap=False, check=False)
text(s, 0.45, H - 0.52, 6.8, 0.2, P("HARUON BANK  /  APP REDESIGN  /  SCREENS 03 OF 48  /  LAUNCH 2024.07", ST("mono", 7.5, DL, spc=0.5)), wrap=False, check=False)
bignum(s, RX - 0.07, 0.62, [("01", ST(JK8, 120, INK, spc=-5))], 120, w=2.6)
text(s, RX + 2.35, 1.7, 1.0, 0.2, P("/ 06", ST("mono", 9, MUT)), wrap=False, check=False)
text(s, RX, 2.1, RW, 0.2, P([tag("DIGITAL PRODUCT  ·  2024", COR)]), wrap=False, check=False)
title(s, P("이체를 3단계로 줄이자 월 사용자가 61% 늘었다", T_TITLE))
body_ph(s, 1, P("하루온 뱅크의 이체·조회 흐름을 48개 화면으로 다시 설계했다. 출시 12개월 뒤 월간 활성 사용자는 42.6만 명에서 68.6만 명이 됐다.", ST("reg", 12, INK2), ls=1.45))
line(s, RX, 4.45, MR, 4.45, INK, 0.75)
text(s, RX - 0.03, 4.55, 2.3, 0.85, P("+61%", ST(JK8, 44, COR, spc=-1.5), ls=1.0), check=False)
text(s, RX, 5.24, 2.2, 0.2, P("MAU  2024.06 → 2025.06", ST("mono", 7.5, MUT)), wrap=False, check=False)
for i, (v, k) in enumerate((("4.6", "앱 평점 · 출시 전 3.1"), ("−38%", "이체 완료 시간 · 52초 → 32초"))):
    yy = 4.6 + i * 0.42
    text(s, 10.25, yy, 0.9, 0.3, P(v, ST(JK8, 15, INK, spc=-0.4)), wrap=False, check=False)
    text(s, 11.05, yy + 0.06, 1.62, 0.25, P(k, ST("reg", 8.5, MUT)), wrap=False, check=False)
tb = Table(s, RX, 5.6, [0.95, RW - 0.95], [0.26] * 4)
for r, (k, v) in enumerate((("CLIENT", "하루온 뱅크 (가상)"), ("PERIOD", "2023.11—2024.07 · 36주"),
                            ("SCOPE", "UX 리서치 · UI 시스템 · 48개 화면"), ("TEAM", "6명 — 디지털 5 · 브랜드 1"))):
    tb.cell(r, 0, P(k, ST(JK7, 7, MUT, spc=1.4)), ml=0, mt=0, mb=0)
    tb.cell(r, 1, P(v, ST("reg", 9, INK)), mt=0, mb=0)
    tb.hline(r, DL, 0.5)
tb.finalize()

# 09 히어로 라인 차트
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 히어로 차트 — 슬라이드 폭 전체를 쓰는 네이티브 라인 차트. 출시 이후 구간은 점 단위 선색으로 coral 처리한다. replace_data 후 출시선·흰 띠·끝 라벨·평균선의 x좌표를 '플롯 x + (i+0.5)×플롯폭/n'으로 다시 계산한다.")
kicker(s, "02", "CASE 01  ·  HARUON BANK  ·  RESULT")
title(s, P("출시 12개월 만에 월 사용자 42.6만 → 68.6만 명, 출시 전 6개월은 제자리였다", T_TITLE))
MAU = [41.2, 41.8, 42.0, 41.5, 42.3, 42.6, 44.9, 48.3, 51.0, 53.6, 55.2, 57.9, 59.4, 60.8, 62.7, 64.1, 66.8, 68.6]
MON = ["24.01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12", "25.01", "02", "03", "04", "05", "06"]
chx, chy, chw, chh = ML, 1.95, 12.0, 4.35
PL = (0.02, 0.04, 0.86, 0.84)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(chx, chy, chw, chh, PL, len(MAU), 0, 90)
lx = cc(6) - PW / len(MAU) / 2
box(s, lx, PY, PX + PW - lx, PH, fill=SUR)
cd = CategoryChartData(); cd.categories = MON; cd.add_series("MAU(만 명)", MAU, number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(chx), E(chy), E(chw), E(chh), cd).chart
chart_base(ch, 8, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 90
axis_style(ch.category_axis, MUT, 8, line=INK)
cb = ch._chartSpace.find(".//" + qn("c:valAx")).find(qn("c:crossBetween"))
if cb is not None:
    cb.set("val", "between")
sr = ch.plots[0].series[0]
sr.smooth = False
sr.marker.style = XL_MARKER_STYLE.NONE
sr.format.line.color.rgb = rgb(INK); sr.format.line.width = Pt(2.25)
for i in range(6, len(MAU)):
    pf = sr.points[i].format.line
    pf.color.rgb = rgb(COR); pf.width = Pt(2.75)
chart_fonts(ch)
line(s, lx, PY - 0.05, lx, PY + PH, INK, 0.75, dash="dash")
text(s, lx + 0.08, PY - 0.02, 2.6, 0.2, P([tag("2024.07  리디자인 출시 →", INK, 7.5)]), wrap=False, check=False)
avg = sum(MAU[:6]) / 6
line(s, cc(0) - 0.2, vy(avg), cc(5) + 0.2, vy(avg), MUT, 0.75, dash="dash")
text(s, cc(0) - 0.2, vy(avg) + 0.1, 3.0, 0.2, P(f"출시 전 6개월 평균 {avg:.1f}만", ST("reg", 8, MUT)), wrap=False, check=False)
text(s, cc(5) - 0.32, vy(42.6) + 0.06, 0.8, 0.22, P("42.6", ST(JK7, 11, INK)), wrap=False, check=False)
text(s, cc(11) - 0.45, vy(57.9) - 0.32, 0.8, 0.22, P("57.9", ST(JK7, 11, INK)), wrap=False, check=False)
box(s, cc(17) - 0.08, vy(68.6) - 0.08, 0.16, 0.16, fill=COR, shape="oval")
text(s, cc(17) + 0.16, vy(68.6) - 0.2, 1.3, 0.4, P([("68.6", ST(JK8, 19.5, COR, spc=-0.5)), ("만", ST("semi", 9, COR))]), wrap=False, check=False)
bignum(s, PX + 0.12, PY + 0.32, [("+61", ST(JK8, 96, INK, spc=-4)), ("%", ST(JK8, 44, COR))], 96, w=4.2)
crop(s, PX + 0.04, PY + 0.2, 3.0, 1.27, arm=0.18)
for (ei, em, ev) in ((8, "24.09", "간편 이체 2.0"), (11, "24.12", "자동 저축 탭"), (14, "25.03", "가계부 연동"), (16, "25.05", "알림 개편")):
    ey = vy(MAU[ei])
    line(s, cc(ei), ey + 0.07, cc(ei), PY + PH - 0.62, DL, 0.75)
    box(s, cc(ei) - 0.055, ey - 0.055, 0.11, 0.11, fill=SUR, line=COR, lw=1.25, shape="oval")
    text(s, cc(ei) + 0.07, PY + PH - 0.62, 1.05, 0.42, [P(em, ST("mono", 7.5, MUT)), P(ev, ST("semi", 8.5, INK), ls=1.1)])
text(s, PX + 0.14, PY + 1.6, 3.5, 0.3, P("월간 활성 사용자 증가율 · 2024.06 → 2025.06", ST("reg", 8.5, MUT)), wrap=False, check=False)
fnote(s, "주: MAU = 월 1회 이상 로그인한 고유 사용자, 단위 만 명. 증가율 = 68.6 ÷ 42.6 − 1. 출처: 하루온 뱅크 제공 데이터(가상), 2025.07.")

# 10 비포·애프터
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 비포·애프터 비교. 왼쪽 플레이트(작게·무채)와 오른쪽 플레이트(크게·coral)의 크기 차이가 결론을 말한다. 아래 표의 변화 열은 실제로 계산한 값만 쓰고, 오른쪽 VERDICT에는 가장 중요한 지표 1개만 올린다.")
kicker(s, "02", "CASE 02  ·  SOLE ROASTERS")
title(s, P("패키지를 31종에서 12종으로 줄이자 보조 인지도가 18%에서 41%로 올랐다", T_TITLE))
bx, bw2, ax2, aw2, py2, ph2 = ML, span(4), cx(4), span(5), 1.95, 2.5
plate(s, bx, py2, bw2, ph2, "stone")
art_bags(s, bx + 0.1, py2 + 0.35, bw2 - 0.2, ph2 - 0.75, before=True)
text(s, bx + 0.14, py2 + 0.12, 2.5, 0.2, P([tag("BEFORE — 2024", INK, 7.5)]), wrap=False, check=False)
text(s, bx + 0.14, py2 + ph2 - 0.3, bw2 - 0.3, 0.2, P("SKU 31종 · 로고 4종 혼용", ST("mono", 7.5, INK4)), wrap=False, check=False)
plate(s, ax2, py2, aw2, ph2, "coral")
art_bags(s, ax2 + 0.3, py2 + 0.3, aw2 - 0.6, ph2 - 0.7)
text(s, ax2 + 0.14, py2 + 0.12, 2.5, 0.2, P([tag("AFTER — 2025", "FFFFFF", 7.5)]), wrap=False, check=False)
text(s, ax2 + 0.14, py2 + ph2 - 0.3, aw2 - 0.3, 0.2, P("SKU 12종 · 로고 1 · 색 3 · 라벨 그리드 1", ST("mono", 7.5, "FFFFFF")), wrap=False, check=False)
tb = Table(s, ML, 4.7, [2.9, 2.0, 2.0, 2.037], [0.3] + [0.36] * 4)
for c, hd in enumerate(("지표", "BEFORE · 2024", "AFTER · 2025", "변화")):
    tb.cell(0, c, P(hd, ST(JK7, 7.5, MUT, spc=1.2), a="l" if c == 0 else "r"), ml=0 if c == 0 else 0.06)
tb.hline(0, INK, 0.75)
ROWS = [("보조 인지도 (n=1,200)", "18%", "41%", "+23%p"), ("온라인몰 월 매출", "1.9억 원", "3.4억 원", "+79%"),
        ("재구매율 (6개월)", "24%", "37%", "+13%p"), ("패키지 SKU", "31종", "12종", "−61%")]
for r, row in enumerate(ROWS, start=1):
    for c, v in enumerate(row):
        hi = r == 1 and c == 3
        st = ST("semi" if c == 3 else "reg", 10.5, COR if hi else INK) if c else ST("reg", 10.5, INK)
        tb.cell(r, c, P(v, st, a="l" if c == 0 else "r"), ml=0 if c == 0 else 0.06)
    tb.hline(r, DL, 0.5)
tb.finalize()
vx = cx(9)
text(s, vx, 1.95, 2.8, 0.2, P([tag("VERDICT", COR)]), wrap=False, check=False)
text(s, vx - 0.03, 2.15, 2.85, 0.9, P("+23%p", ST(JK8, 42, INK, spc=-1.5), ls=1.0), check=False)
text(s, vx, 2.9, 2.8, 0.42, P("보조 인지도 18% → 41%\n리브랜딩 12개월 뒤 · 수도권 20—49세", ST("reg", 8.5, MUT), ls=1.3))
line(s, vx, 3.5, MR, 3.5, INK, 0.75)
text(s, vx, 3.62, 2.81, 0.95, P("패키지 수를 줄이자 매대에서 브랜드가 한 덩어리로 보였다.", ST("bold", 13.5, INK, spc=-0.3), ls=1.3))
text(s, vx, 4.62, 2.81, 1.7, P("로고 4종을 하나로 합치고 라벨 그리드를 통일했다. 같은 진열 면적에서 솔레의 블록이 먼저 읽힌다. 온라인몰 매출은 월 1.9억 원에서 3.4억 원이 됐다.", ST("reg", 10, INK2), ls=1.45))
fnote(s, "주: 변화 = AFTER − BEFORE(%p) 또는 AFTER ÷ BEFORE − 1. 출처: 솔레 로스터스 브랜드 트래킹 조사(가상), 2024.03 · 2025.09.")

# 11 케이스 스프레드 03 (반전)
s = D.slide(L3, notes="[F3 케이스 스프레드 7:5] 반전형 — 플레이트를 오른쪽에 두고 플레이스홀더를 왼쪽 5열로 옮긴 변형. 케이스가 연속될 때 좌우를 번갈아 리듬을 만든다. 하단 네이티브 막대 차트는 데이터만 교체한다.")
PXL = cx(5) - 0.125
case_plate(s, CASES[2], PXL, 0, W - PXL, H, mode="bare")
art_rings(s, PXL + 0.3, 0.7, W - PXL - 0.6, H - 1.4, n=9)
text(s, PXL + 0.35, 0.42, 1.5, 0.3, P("№ 03", ST(JK8, 12, "FFFFFF", spc=0.5)), wrap=False, check=False)
text(s, PXL + 0.35, H - 0.52, 5.5, 0.2, P("MARUCITY LIGHT FESTIVAL  /  RING WAYFINDING  /  2022—2025", ST("mono", 7.5, DL, spc=0.5)), wrap=False, check=False)
LW_ = span(5) - 0.1
bignum(s, ML - 0.07, 0.62, [("03", ST(JK8, 120, INK, spc=-5))], 120, w=2.8)
text(s, ML + 2.6, 1.7, 1.0, 0.2, P("/ 06", ST("mono", 9, MUT)), wrap=False, check=False)
text(s, ML, 2.1, LW_, 0.2, P([tag("SPACE  ·  IDENTITY  ·  2022—2025", COR)]), wrap=False, check=False)
title(s, P("같은 정체성으로 4년, 축제 방문객은 2.2배가 됐다", T_TITLE), box=(ML, 2.35, LW_, 1.05))
body_ph(s, 1, P("마루시티 빛축제의 로고·서체·고리형 사인을 2022년에 만들고, 해마다 같은 문법으로 확장했다.", ST("reg", 12, INK2), ls=1.45),
        box=(ML, 3.42, LW_, 0.62))
text(s, ML, 4.25, 3.0, 0.2, P([tag("연간 방문객 · 만 명", MUT, 7.5)]), wrap=False, check=False)
text(s, ML + LW_ - 1.5, 4.22, 1.5, 0.22, P([("CAGR ", ST(JK7, 7.5, MUT, spc=1)), ("22%", ST(JK8, 11, INK))], a="r"), wrap=False, check=False)
VIS = [32, 47, 58, 66, 71]
cd = CategoryChartData(); cd.categories = ["2021", "2022", "2023", "2024", "2025"]; cd.add_series("방문객", VIS, number_format="0")
PL2 = (0.0, 0.16, 1.0, 0.72)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(ML), E(4.45), E(LW_), E(1.95), cd).chart
chart_base(ch, 8, MUT, plot_layout=PL2)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 80
axis_style(ch.category_axis, MUT, 8, line=INK)
pl = ch.plots[0]; pl.gap_width = 67
ser = pl.series[0]; fill_of(ser.format, INK)
fill_of(ser.points[0].format, DL); fill_of(ser.points[4].format, COR)
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(10); dl.font.bold = False; dl.font.name = "Plus Jakarta Sans Bold"; dl.font.color.rgb = rgb(INK)
chart_fonts(ch)
fnote(s, "주: 2021 = 아이덴티티 도입 전. CAGR = (71 ÷ 32)^(1/4) − 1. 출처: 마루시티 문화재단(가상).", y=6.5, w=4.8)

# 12 분할 간지 (coral 플레이트)
s = D.slide(L4, notes="[F4 다크 간지] 밝은 변형 — 배경을 오프화이트로 바꾸고 왼쪽 39%를 coral 플레이트로 채운 간지. 플레이트 안 거대 번호는 바닥에서 잘린다. 다크 간지와 번갈아 써서 리듬을 만든다.")
bg(s, BG)
plate(s, 0, 0, 5.2, H, "coral")
grain(s, 0.35, 0.6, 4.5, 3.3, n=16, alpha=0.4, amp=0.16, cxr=0.5)
bignum(s, 0.22, 4.78, [("03", ST(JK8, 300, "FFFFFF", spc=-12))], 300, w=5.6)
text(s, 0.4, 0.38, 3.0, 0.2, P("№ 03 / 04", ST("mono", 7.5, "FFFFFF", spc=0.5)), wrap=False, check=False)
kicker(s, "03", "METHOD", x=5.95)
title(s, P("16주, 다섯 단계", ST("bold", 40, INK, spc=-1.6), ls=1.05), box=(5.95, 2.2, 6.6, 0.85))
body_ph(s, 1, P("발견에서 출시까지 모든 프로젝트를 같은 순서로 진행한다. 단계마다 클라이언트가 결정하는 게이트가 하나씩 있다.", ST("reg", 12, MUT), ls=1.45),
        box=(5.95, 3.15, 5.6, 0.8))
crop(s, 5.83, 2.08, 6.0, 1.95, arm=0.2)
y0 = 4.7
line(s, 5.95, y0, MR, y0, INK, 0.75)
for i, (n, kr, pg) in enumerate((("13", "다섯 단계와 표준 일정 16주", "p.13"), ("14", "여섯 작업의 위치 — 전략 관여 × 실행 범위", "p.14"))):
    yy = y0 + i * 0.5
    text(s, 5.95, yy + 0.14, 0.6, 0.22, P(n, ST(JK8, 11, COR)), wrap=False, check=False)
    text(s, 6.55, yy + 0.13, 5.0, 0.25, P(kr, ST("semi", 11.5, INK)), wrap=False, check=False)
    text(s, MR - 0.8, yy + 0.15, 0.8, 0.2, P(pg, ST("mono", 8, MUT), a="r"), wrap=False, check=False)
    line(s, 5.95, yy + 0.5, MR, yy + 0.5, DL, 0.5)

# 13 프로세스 (기간 비례 열)
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 프로세스 = 일정표. 각 단계 열의 폭이 기간(주)에 비례한다(12in × 주 ÷ 총 주). 가장 긴 단계 하나만 coral. 단계 수나 기간이 바뀌면 열 폭과 아래 눈금 막대를 같은 비율로 다시 계산한다.")
kicker(s, "03", "METHOD")
title(s, P("모든 프로젝트는 같은 16주를 거치고, 그중 6주를 형태를 만드는 데 쓴다", T_TITLE))
PH_ = [("01", "DISCOVER", "발견", 3, "인터뷰 12회와 현장 관찰로 고객이 실제로 쓰는 말을 모은다.", "INTERVIEW ×12\nAUDIT"),
       ("02", "DEFINE", "정의", 2, "문제를 한 문장으로 줄이고 성공 지표 3개를 합의한다.", "BRIEF\nKPI ×3"),
       ("03", "FORM", "형태", 6, "시안 3개를 실물 크기로 만들고, 주 2회 클라이언트와 같은 화면을 보며 하나로 좁힌다.", "PROTOTYPE · SYSTEM\nGUIDELINE"),
       ("04", "PROVE", "검증", 3, "실사용자 40명 이상에게 테스트하고, 지표가 움직이지 않으면 03으로 되돌린다.", "TEST n≥40\nITERATION"),
       ("05", "LAUNCH", "출시", 2, "출시 후 90일 동안 지표를 함께 본다.", "HANDOFF\n90-DAY REVIEW")]
xx = ML
RY = 5.62
for (n, en, kr, wk, desc, dlv) in PH_:
    ww = 12.0 * wk / 16
    key = n == "03"
    line(s, xx, 1.95, xx, RY + 0.22, INK if key else DL, 1.0 if key else 0.75)
    tx, tw2 = xx + 0.14, ww - 0.24
    bignum(s, tx - 0.04, 2.08, [(n, ST(JK8, 60, COR if key else INK, spc=-2.5))], 60, w=min(1.6, ww - 0.1))
    text(s, tx, 3.02, tw2, 0.2, P([tag(en, COR if key else MUT, 7.5)]), wrap=False, check=False)
    text(s, tx, 3.22, tw2, 0.4, P(kr, ST("bold", 19.5, INK, spc=-0.5)), wrap=False, check=False)
    text(s, tx, 3.7, tw2, 1.05, P(desc, ST("reg", 9.5, INK2), ls=1.35))
    text(s, tx, 4.82, tw2, 0.4, P(dlv, ST("mono", 7.5, MUT), ls=1.25))
    box(s, xx, RY, ww - 0.04, 0.22, fill=COR if key else (INK if n == "05" else DL))
    text(s, xx + 0.1, RY + 0.3, 1.0, 0.22, P([(str(wk), ST(JK8, 11, INK)), ("주", ST("med", 8, MUT))]), wrap=False, check=False)
    xx += ww
line(s, MR, 1.95, MR, RY + 0.22, DL, 0.75)
for k, lab in enumerate("ABC"):
    mx_ = 6.55 + k * 0.74
    box(s, mx_, 4.5, 0.6, 0.78, fill=COR if k == 2 else None, line=None if k == 2 else DL, lw=0.75)
    text(s, mx_ + 0.06, 4.54, 0.4, 0.18, P(lab, ST(JK7, 7.5, "FFFFFF" if k == 2 else MUT)), wrap=False, check=False)
text(s, 6.55, 5.32, 2.2, 0.18, P("시안 3 → 1 · 실물 크기", ST("mono", 7.5, MUT)), wrap=False, check=False)
text(s, MR - 2.6, RY + 0.58, 2.6, 0.22, P([("총 ", ST("med", 8, MUT)), ("16", ST(JK8, 11, INK)), ("주 · 게이트 5회", ST("med", 8, MUT))], a="r"), wrap=False, check=False)
fnote(s, "주: 프로젝트 모델(12—16주) 기준 표준 일정. 스프린트 모델은 02—04를 4—6주로 압축한다. 열 폭 = 기간에 비례.")

# 14 매트릭스
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 2×2 매트릭스. 점은 0.16in 원 + 케이스 번호, 핵심 1개만 coral. 오른쪽 분포 막대는 같은 사분면 이름을 쓰고 합계가 전체 건수와 맞아야 한다.")
kicker(s, "03", "METHOD")
title(s, P("여섯 작업 중 넷이 전략과 실행을 함께 맡은 오른쪽 위에 있다", T_TITLE))
MX, MY, MW, MH = ML + 0.35, 2.05, 7.2, 4.15
mx0, my0 = MX + MW / 2, MY + MH / 2
line(s, MX, my0, MX + MW, my0, INK, 0.75, tail="triangle")
line(s, mx0, MY + MH, mx0, MY, INK, 0.75, tail="triangle")
for (qx, qy, en, kr, a) in ((MX, MY, "STRATEGY-LED", "전략 중심", "l"), (MX + MW - 2.6, MY, "FULL PARTNER", "전략 + 실행", "r"),
                            (MX, MY + MH - 0.45, "CRAFT ONLY", "제작 중심", "l"), (MX + MW - 2.6, MY + MH - 0.45, "EXECUTION-LED", "실행 중심", "r")):
    text(s, qx, qy, 2.6, 0.45, [P([tag(en, INK if en == "FULL PARTNER" else MUT, 7.5)], a=a), P(kr, ST("reg", 8.5, MUT), a=a)])
text(s, MX + MW - 1.6, my0 + 0.06, 1.6, 0.2, P("실행 범위 →", ST("med", 8, INK), a="r"), wrap=False, check=False)
text(s, mx0 + 0.08, MY - 0.02, 1.4, 0.2, P("↑ 전략 관여", ST("med", 8, INK)), wrap=False, check=False)
PTS = {"01": (0.78, 0.7), "02": (0.62, 0.84), "03": (0.88, 0.9), "04": (0.72, 0.28), "05": (0.3, 0.62), "06": (0.6, 0.58)}
for cs in CASES:
    xr, yr = PTS[cs["n"]]
    ppx, ppy = MX + xr * MW, MY + (1 - yr) * MH
    key = cs["n"] == "03"
    box(s, ppx - 0.08, ppy - 0.08, 0.16, 0.16, fill=COR if key else INK, shape="oval")
    text(s, ppx + 0.14, ppy - 0.17, 2.2, 0.36, [P([(cs["n"], ST(JK8, 12, COR if key else INK)), ("  " + cs["c"], ST("semi", 8.5, INK))], ls=1.0)],
         wrap=False, check=False)
qx0 = cx(8) + 0.1
qw = MR - qx0
text(s, qx0, 1.98, qw, 0.2, P([tag("112건의 유형 분포", INK, 7.5)]), wrap=False, check=False)
line(s, qx0, 2.24, MR, 2.24, INK, 0.75)
QD = [("FULL PARTNER", "전략 수립부터 출시 후 운영까지", 41), ("EXECUTION-LED", "정해진 전략을 형태로", 33),
      ("CRAFT ONLY", "단일 산출물 제작", 20), ("STRATEGY-LED", "리서치·네이밍·포지셔닝", 18)]
for i, (en, kr, v) in enumerate(QD):
    yy = 2.24 + i * 0.86
    key = i == 0
    text(s, qx0, yy + 0.12, 2.5, 0.2, P([tag(en, COR if key else INK, 7.5)]), wrap=False, check=False)
    text(s, qx0, yy + 0.33, 2.6, 0.22, P(kr, ST("reg", 8.5, MUT)), wrap=False, check=False)
    text(s, MR - 1.1, yy + 0.08, 1.1, 0.5, P([(str(v), ST(JK8, 24, COR if key else INK, spc=-0.8)), ("건", ST("med", 8.5, MUT))], a="r"), wrap=False, check=False)
    box(s, qx0, yy + 0.64, qw * v / 41 * 0.98, 0.07, fill=COR if key else DL)
    line(s, qx0, yy + 0.86, MR, yy + 0.86, DL, 0.5)
text(s, qx0, 5.75, qw, 0.55, P("재의뢰 프로젝트 48건 중 29건(60%)이 FULL PARTNER 유형에서 나왔다.", ST("semi", 9.5, INK), ls=1.35))
fnote(s, "주: 축 위치는 프로젝트 범위 기술서 기준 정성 평가. 41 + 33 + 20 + 18 = 112건. 출처: 결 스튜디오 프로젝트 원장(가상).")

# 15 인용 (쇼피스)
s = D.slide(L4, notes="[F4 다크 간지] 클라이언트 인용. 260pt coral 따옴표가 시그니처이고, 인용문은 3줄 이내 34pt. 본문 플레이스홀더에 이름·직함(가상 인물)을 쓰고, 오른쪽 아래 결과 수치는 같은 케이스의 숫자와 일치시킨다.")
kicker(s, "04", "PROOF", dark=True)
text(s, ML - 0.14, 0.62, 2.8, 2.6, P("“", ST("black", 300, COR), ls=0.9), check=False, wrap=False)
title(s, P("결 스튜디오는 시안보다 질문을 먼저 들고 왔습니다. 덕분에 우리가 몰랐던 우리 고객을 처음 만났습니다.", ST("semi", 34, BG, spc=-1.0), ls=1.25),
      box=(ML, 2.55, 10.6, 2.25))
crop(s, ML - 0.12, 2.42, 10.75, 2.5, arm=0.22)
body_ph(s, 1, [P("윤서희 — 솔레 로스터스 대표 (가상 인물)", ST("semi", 12, BG), ls=1.4),
               P("CASE 02  ·  브랜드 아이덴티티·패키지  ·  2025", ST("mono", 8, MUT), ls=1.6)], box=(ML, 5.3, 6.0, 0.7))
text(s, 8.6, 5.28, 4.07, 0.2, P([tag("보조 인지도 · 리브랜딩 12개월 뒤", MUT, 7)], a="r"), wrap=False, check=False)
text(s, 8.6, 5.5, 4.07, 0.7, P([("18% ", ST(JK7, 19.5, MUT)), ("→ ", ST(JK7, 19.5, MUT)), ("41%", ST(JK8, 40, BG, spc=-1.2))], a="r", ls=0.95), check=False)

# 16 누적 막대
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 누적 막대(신규 연회색 / 재의뢰 잉크) + 강조 점 1개 coral. 값 라벨은 계열 수준, 0은 숫자 서식 '0;;;'로 숨긴다. 막대 위 합계는 오버레이 텍스트이므로 데이터 교체 시 bar_geom으로 다시 계산한다.")
kicker(s, "04", "PROOF")
title(s, P("2026년 프로젝트 21건 중 12건이 다시 찾아온 클라이언트에게서 왔다", T_TITLE))
YRS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026*"]
NEW = [3, 6, 8, 9, 10, 10, 9, 9]
RET = [0, 1, 3, 5, 7, 9, 11, 12]
assert sum(NEW) == 64 and sum(RET) == 48 and sum(NEW) + sum(RET) == 112
sbx, sby, sbw, sbh = ML, 1.95, span(8), 4.35
PL3 = (0.0, 0.1, 1.0, 0.8)
cd = CategoryChartData(); cd.categories = YRS
cd.add_series("신규 클라이언트", NEW, number_format="0"); cd.add_series("재의뢰", RET, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(sbx), E(sby), E(sbw), E(sbh), cd).chart
chart_base(ch, 8, MUT, plot_layout=PL3)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 24
axis_style(ch.category_axis, MUT, 8.5, line=INK)
pl = ch.plots[0]; pl.gap_width = 67; pl.overlap = 100
for k, (col, lc) in enumerate(((DL, INK), (INK, "FFFFFF"))):
    sr = pl.series[k]; fill_of(sr.format, col)
    d_ = sr.data_labels; d_.show_value = True; d_.number_format = "0;;;"; d_.number_format_is_linked = False
    d_.position = XL_LABEL_POSITION.CENTER; d_.font.size = Pt(8.5); d_.font.color.rgb = rgb(lc); d_.font.name = "Plus Jakarta Sans SemiBold"
fill_of(pl.series[1].points[7].format, COR)
chart_fonts(ch)
cc3, bw3, vy3, _ = bar_geom(sbx, sby, sbw, sbh, PL3, 8, 67, 24)
for i in range(8):
    tot = NEW[i] + RET[i]
    text(s, cc3(i) - 0.4, vy3(tot) - 0.3, 0.8, 0.24, P(str(tot), ST(JK8, 11, INK), a="c"), wrap=False, check=False)
crop(s, cc3(7) - bw3 / 2, vy3(21) - 0.36, bw3, vy3(0) - vy3(21) + 0.36, arm=0.14, off=0.06)
for k, (lab, col) in enumerate((("신규 클라이언트", DL), ("재의뢰", INK))):
    lx_ = ML + k * 1.45
    box(s, lx_, 2.02, 0.11, 0.11, fill=col)
    text(s, lx_ + 0.17, 1.97, 1.3, 0.2, P(lab, ST("med", 8.5, INK)), wrap=False, check=False)
rx3 = cx(9)
text(s, rx3, 1.98, 2.8, 0.2, P([tag("2026 · 1—11월", COR)]), wrap=False, check=False)
text(s, rx3 - 0.04, 2.18, 2.9, 1.2, P([("12", ST(JK8, 72, INK, spc=-3)), (" / 21건", ST(JK7, 15, MUT))], ls=0.95), check=False)
text(s, rx3, 3.35, 2.8, 0.22, P("재의뢰 프로젝트 · 비중 57%", ST("reg", 9, MUT)), wrap=False, check=False)
line(s, rx3, 3.75, MR, 3.75, INK, 0.75)
text(s, rx3, 3.84, 2.8, 0.2, P([tag("재의뢰 비중 추이", MUT, 7)]), wrap=False, check=False)
for i, (yr, a_, b_) in enumerate((("2022", 5, 14), ("2024", 9, 19), ("2026*", 12, 21))):
    yy = 4.1 + i * 0.5
    text(s, rx3, yy + 0.1, 0.8, 0.25, P(yr, ST("mono", 9, INK)), wrap=False, check=False)
    text(s, rx3 + 0.85, yy + 0.12, 1.1, 0.25, P(f"{a_} / {b_}건", ST("reg", 9, MUT)), wrap=False, check=False)
    text(s, MR - 0.9, yy + 0.04, 0.9, 0.34, P(f"{round(100 * a_ / b_)}%", ST(JK8, 15, COR if i == 2 else INK), a="r"), wrap=False, check=False)
    line(s, rx3, yy + 0.5, MR, yy + 0.5, DL, 0.5)
fnote(s, "주: 2026*은 1—11월. 재의뢰 = 이전 계약 클라이언트의 추가 프로젝트. 누적 112건 = 신규 64건 + 재의뢰 48건. 출처: 결 스튜디오 프로젝트 원장(가상).")

# 17 도넛 (다크)
s = D.slide(L4, notes="[F4 다크 간지] 데이터 다크 변형 — 리듬을 위해 밝은 장 사이에 넣는다. 도넛은 3조각 이하, 강조 조각 1개만 coral. 오른쪽 행의 % 색은 조각 색과 같게 맞춘다. 본문 플레이스홀더는 쓰지 않으면 삭제한다.")
kicker(s, "04", "PROOF", dark=True)
title(s, P("2021년에 만든 디지털 프로덕트가 FY2025 매출 48.0억 원의 38%를 차지했다", ST("bold", 27, BG, spc=-1.0), ls=1.08),
      box=(ML, 0.88, 10.2, 1.05))
drop_ph(s, 1)
REV = [("브랜드 아이덴티티", "BRAND", "2019—", 22.1, 9, BG), ("디지털 프로덕트", "DIGITAL PRODUCT", "2021—", 18.2, 7, COR),
       ("공간·사인", "SPACE", "2024—", 7.7, 4, MUT)]
assert abs(sum(r[3] for r in REV) - 48.0) < 1e-6 and sum(r[4] for r in REV) == 20
dx, dy, dd = ML + 0.15, 2.05, 4.2
cd = CategoryChartData(); cd.categories = [r[0] for r in REV]; cd.add_series("매출(억 원)", [r[3] for r in REV], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dx), E(dy), E(dd), E(dd), cd).chart
chart_base(ch, 8, MUT, plot_layout=(0.02, 0.02, 0.96, 0.96))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag_, val in (("c:firstSliceAng", "0"), ("c:holeSize", "72")):
    el = dn.find(qn(tag_))
    if el is not None:
        el.set("val", val)
sr = ch.plots[0].series[0]
for i, r in enumerate(REV):
    fill_of(sr.points[i].format, r[5], line=INK, lw=2.5)
chart_fonts(ch)
ccx, ccy = dx + dd / 2, dy + dd / 2
text(s, ccx - 1.2, ccy - 0.5, 2.4, 0.65, P([("48.0", ST(JK8, 40, BG, spc=-1.2))], a="c", ls=0.95), check=False)
text(s, ccx - 1.2, ccy + 0.2, 2.4, 0.4, [P("억 원", ST("semi", 10, BG), a="c"), P("FY2025 매출", ST(JK7, 7, MUT, spc=1.2), a="c")])
crop(s, dx, dy, dd, dd, arm=0.22)
rx4 = 6.15
line(s, rx4, 2.05, MR, 2.05, INK4, 0.75)
for i, (kr, en, since, v, n, col) in enumerate(REV):
    yy = 2.05 + i * 1.33
    text(s, rx4, yy + 0.22, 2.5, 0.2, P([tag(en, MUT, 7)]), wrap=False, check=False)
    text(s, rx4, yy + 0.42, 2.6, 0.4, P(kr, ST("bold", 17, BG, spc=-0.4)), wrap=False, check=False)
    text(s, rx4, yy + 0.84, 2.5, 0.2, P("since " + since, ST("mono", 7.5, MUT)), wrap=False, check=False)
    text(s, 8.7, yy + 0.16, 2.0, 0.85, P([(f"{round(100 * v / 48)}", ST(JK8, 42, col, spc=-1.5)), ("%", ST(JK8, 17, col))]), wrap=False, check=False)
    text(s, 10.75, yy + 0.3, 1.92, 0.3, P(f"{v:.1f}억 원", ST(JK7, 13.5, BG), a="r"), wrap=False, check=False)
    text(s, 10.25, yy + 0.66, 2.42, 0.25, P(f"{n}건 · 건당 {v / n:.2f}억", ST("reg", 8.5, MUT), a="r"), wrap=False, check=False)
    line(s, rx4, yy + 1.33, MR, yy + 1.33, INK3, 0.5)
fnote(s, "주: FY2025 = 2025.01—12, 프로젝트 20건. 스트래티지 프랙티스(2026 신설)는 FY2025 매출 없음. 디지털 비중 2022년 21% → 2025년 38%. 출처: 결 스튜디오 재무제표(가상).", c=MUT)

# 18 클라이언트 (로고 월 + 표)
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 클라이언트 크리덴셜. 위 로고 월 10칸은 실제 클라이언트 로고(사용 허락분)로 교체하고, 아래 네이티브 표는 산업별 집계다. 합계 행이 덱의 다른 수치(64곳·37곳·58%)와 일치해야 한다.")
kicker(s, "04", "PROOF")
title(s, P("64개 클라이언트 중 37곳이 다시 찾아왔고, 재의뢰율은 공공·문화가 64%로 가장 높다", T_TITLE))
LOGOS = [[("HARUON", ST(JK8, 15, INK, spc=1)), (" BANK", ST(JK5, 7.5, INK, spc=2.5))], [("sole roasters", ST(JK4, 15, INK, spc=-0.3))],
         [("MARU—CITY", ST("mono", 12, INK, spc=2))], [("nubi", ST(JK8, 22, INK, spc=-1))], [("온결 스킨랩", ST("light", 15, INK))],
         [("MORAESEOM", ST(JK3, 12, INK, spc=3.5))], [("별길여행", ST("black", 15, INK))], [("DARAM", ST(JK7, 13, INK, spc=0.5)), (" FOODS", ST(JK4, 9, INK, spc=1))],
         [("ondo living", ST(JK5, 14, INK, spc=-0.5))], [("SEONU/PAY", ST("monob", 12, INK, spc=0.5))]]
lw0, lh0, ly0 = 2.4, 0.8, 1.95
line(s, ML, ly0, MR, ly0, INK, 0.75)
for i, runs in enumerate(LOGOS):
    xx, yy = ML + (i % 5) * lw0, ly0 + (i // 5) * lh0
    text(s, xx, yy, lw0, lh0, P(runs, a="c"), anchor="m", wrap=False, check=False)
    if i % 5:
        line(s, xx, yy + 0.14, xx, yy + lh0 - 0.14, DL, 0.5)
line(s, ML, ly0 + lh0, MR, ly0 + lh0, DL, 0.5)
line(s, ML, ly0 + 2 * lh0, MR, ly0 + 2 * lh0, DL, 0.5)
SEC = [("금융·핀테크", 12, 7, "하루온 뱅크 앱 리디자인 (CASE 01) · 선우페이"), ("식음료·리테일", 16, 10, "솔레 로스터스 리브랜딩 (CASE 02) · 다람푸드"),
       ("공공·문화", 14, 9, "마루시티 빛축제 (CASE 03) · 모래섬 미술관 (CASE 06)"), ("모빌리티·테크", 11, 6, "누비 모빌리티 (CASE 04) · 별길여행"),
       ("뷰티·라이프스타일", 11, 5, "온결 스킨랩 (CASE 05) · 온도리빙")]
assert sum(r[1] for r in SEC) == 64 and sum(r[2] for r in SEC) == 37
tb = Table(s, ML, 3.82, [2.7, 1.45, 1.45, 1.45, 4.95], [0.3] + [0.34] * 6)
for c, hd in enumerate(("산업", "클라이언트", "재의뢰", "재의뢰율", "대표 작업")):
    tb.cell(0, c, P(hd, ST(JK7, 7.5, MUT, spc=1.2), a="r" if c in (1, 2, 3) else "l"), ml=0 if c == 0 else 0.06, mr=0.12 if c in (1, 2, 3) else 0.06)
tb.hline(0, INK, 0.75)
best = max(SEC, key=lambda r: r[2] / r[1])
for r, (sct, n, rt, ex) in enumerate(SEC + [("합계", 64, 37, "")], start=1):
    tot = sct == "합계"
    fw = "bold" if tot else "reg"
    hi = (sct, n) == (best[0], best[1])
    vals = (sct, f"{n}곳", f"{rt}곳", f"{int(100 * rt / n + 0.5)}%", ex)
    for c, v in enumerate(vals):
        st = ST("bold" if (hi and c == 3) or tot else fw, 10, COR if hi and c == 3 else INK)
        tb.cell(r, c, P(v, st, a="r" if c in (1, 2, 3) else "l"), ml=0 if c == 0 else 0.06, mr=0.12 if c in (1, 2, 3) else 0.06)
    tb.hline(r, INK if r == 5 else DL, 0.75 if r == 5 else 0.5)
tb.finalize()
fnote(s, "주: 재의뢰율 = 재의뢰 클라이언트 ÷ 클라이언트(산업별). 로고는 가상 클라이언트의 예시 워드마크. 출처: 결 스튜디오 프로젝트 원장(가상), 2026.11.")

# 19 팀 (조직도)
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 팀 조직도. 왼쪽 창업자 2명의 초상 슬롯(3:4 톤 플레이트)에 사진을 넣고, 오른쪽 프랙티스 열은 인원수(거대 숫자)·리드·역할로 쓴다. 인원 합계가 덱의 '26명'과 같아야 한다.")
kicker(s, "04", "PARTNERSHIP")
title(s, P("26명이 네 개의 프랙티스로 일하고, 모든 프로젝트에 창업자 한 명이 직접 들어간다", T_TITLE))
FOUND = [("한도윤", "공동창업 · 크리에이티브 디렉터", "브랜드·공간 총괄"), ("서지안", "공동창업 · 디자인 디렉터", "디지털·스트래티지 총괄")]
pw_, phh = 1.12, 1.5
BUSY = 2.12
for i, (nm, role, scope) in enumerate(FOUND):
    yy = 1.98 + i * 2.05
    plate(s, ML, yy, pw_, phh, "stone")
    hd = pw_ * 0.36
    o = box(s, ML + (pw_ - hd) / 2, yy + phh * 0.2, hd, hd, fill=SUR, shape="oval"); set_fill(o, SUR, alpha=0.7)
    pts = [(ML + pw_ * 0.5 + pw_ * 0.36 * math.cos(math.pi * k / 20), yy + phh - (phh * 0.32) * math.sin(math.pi * k / 20)) for k in range(21)]
    poly(s, pts, fill=SUR, alpha=0.7)
    text(s, ML + 0.06, yy + phh - 0.2, 1.0, 0.16, P("PHOTO 3:4", ST("mono", 7, INK4)), wrap=False, check=False)
    text(s, ML + pw_ + 0.18, yy + 0.02, 2.2, 0.35, P(nm, ST("bold", 15, INK)), wrap=False, check=False)
    text(s, ML + pw_ + 0.18, yy + 0.4, 2.0, 0.6, [P(role, ST("reg", 8.5, INK2), ls=1.3), P(scope, ST("reg", 8.5, MUT), ls=1.3)])
fx = 3.95
line(s, fx, BUSY, fx, 1.98 + 2.05 + 0.2, INK, 1.0)
line(s, 3.5, BUSY, fx, BUSY, INK, 1.0)
line(s, 3.5, 1.98 + 2.05 + 0.2, fx, 1.98 + 2.05 + 0.2, INK, 1.0)
PRAC = [("09", "브랜드", "BRAND", "리드 정하람", "IDENTITY · PACKAGING\nTYPE · MOTION"),
        ("10", "디지털 프로덕트", "DIGITAL PRODUCT", "리드 박로운", "UX · UI · DESIGN SYSTEM\nFRONT-END"),
        ("04", "공간·사인", "SPACE", "리드 김새벽", "SIGNAGE · EXHIBITION\nWAYFINDING"),
        ("03", "스트래티지", "STRATEGY", "리드 이도해", "RESEARCH · NAMING\nMETRICS")]
assert sum(int(p[0]) for p in PRAC) == 26
px0, pcw = 4.3, 2.09
line(s, fx, BUSY, px0 + 3 * pcw + 0.0, BUSY, INK, 1.0)
for i, (hc, kr, en, lead, roles) in enumerate(PRAC):
    xx = px0 + i * pcw
    key = i == 1
    line(s, xx, BUSY, xx, BUSY + 0.3, INK, 1.0)
    bignum(s, xx - 0.05, BUSY + 0.5, [(hc, ST(JK8, 88, COR if key else INK, spc=-3.5)), ("명", ST("semi", 13, MUT))], 88, w=2.0)
    text(s, xx, BUSY + 1.62, 1.95, 0.2, P([tag(en, COR if key else MUT, 7)]), wrap=False, check=False)
    text(s, xx, BUSY + 1.82, 1.95, 0.35, P(kr, ST("bold", 14, INK, spc=-0.3)), wrap=False, check=False)
    text(s, xx, BUSY + 2.2, 1.95, 0.22, P(lead, ST("med", 9, INK2)), wrap=False, check=False)
    text(s, xx, BUSY + 2.5, 1.95, 0.4, P(roles, ST("mono", 7.5, MUT), ls=1.3))
    box(s, xx, BUSY + 3.2, (pcw - 0.2) * int(hc) / 10, 0.07, fill=COR if key else DL)
    line(s, xx, BUSY + 3.42, xx + pcw - 0.2, BUSY + 3.42, DL, 0.5)
text(s, px0, BUSY + 3.55, 7.0, 0.22, P("인원 비례 막대 · 2026.11 · 창업자 2명은 브랜드·디지털 인원에 포함", ST("reg", 8, MUT)), wrap=False, check=False)
fnote(s, "출처: 결 스튜디오 인사 기록(가상). 인물명은 모두 가상이다.")

# 20 계약 방식 (표)
s = D.slide(L2, notes="[F2 본문 · 인덱스 타이틀] 계약 방식 비교 표(네이티브). 권장 열 하나만 흰 면 + 상단 0.08in coral 룰. FY2025 건수 합계가 덱의 '20건'과 같아야 한다. 행을 추가할 때는 행 높이 0.48in을 유지한다.")
kicker(s, "04", "PARTNERSHIP")
title(s, P("세 가지 방식으로 일한다 — FY2025 20건 중 11건이 16주 프로젝트였다", T_TITLE))
CW_ = [2.0, 3.333, 3.334, 3.333]
RH_ = [0.95] + [0.48] * 7
tx0, ty0 = ML, 1.98
box(s, tx0 + CW_[0] + CW_[1], ty0 - 0.08, CW_[2], 0.08, fill=COR)
tb = Table(s, tx0, ty0, CW_, RH_)
HEAD = [("01", "SPRINT", "스프린트"), ("02", "PROJECT", "프로젝트"), ("03", "PARTNERSHIP", "파트너십")]
for c, (n, en, kr) in enumerate(HEAD, start=1):
    key = c == 2
    tb.cell(0, c, [P([(n, ST(JK8, 24, COR if key else INK, spc=-0.8)), ("   " + en, ST(JK7, 7.5, COR if key else MUT, spc=1.6))], ls=1.0),
                   P(kr, ST("bold", 13.5, INK), ls=1.2)], anchor="m", ml=0.18)
tb.cell(0, 0, P([tag("ENGAGEMENT", MUT, 7.5)]), ml=0, anchor="b", mb=0.1)
ENG = [("기간", "4—6주", "12—16주", "12개월 이상"), ("팀", "3명", "5—7명", "전담 4명 + 프랙티스 지원"),
       ("산출물", "네이밍·로고·핵심 화면 중 1개", "아이덴티티 시스템 또는 프로덕트 리디자인", "브랜드·프로덕트 운영 전반"),
       ("리뷰", "주 1회, 총 5회", "격주 1회 + 단계 게이트 5회", "월 1회 운영 + 분기 전략 리뷰"),
       ("예산", "0.6—1.2억 원", "1.8—3.5억 원", "월 4,000만 원부터"), ("FY2025", "6건", "11건", "3건"),
       ("맞는 경우", "출시가 임박한 단일 과제", "정체성·경험을 처음부터 다시 짤 때", "출시 후에도 지표를 함께 책임질 때")]
assert sum(int(r) for r in ("6", "11", "3")) == 20
for r, row in enumerate(ENG, start=1):
    for c, v in enumerate(row):
        if c == 0:
            tb.cell(r, c, P(v, ST("semi", 10, INK)), ml=0)
        else:
            big_ = row[0] in ("기간", "FY2025")
            tb.cell(r, c, P(v, ST(JK7 if big_ else "reg", 13 if big_ else 10, COR if (big_ and c == 2 and row[0] == "FY2025") else INK)), ml=0.18)
    tb.hline(r, DL, 0.5)
tb.hline(0, INK, 0.75)
for r in range(len(RH_)):
    tb.fill(r, 2, SUR)
tb.finalize()
fnote(s, "주: 예산은 부가세 별도, 범위는 FY2025 계약 실적 기준. 파트너십은 최소 12개월. 출처: 결 스튜디오 계약 원장(가상).")

# 21 클로징
s = D.slide(L1, notes="[F1 표지·포스터] 클로징 — 다음 케이스 번호(07)를 400pt coral로 오른쪽에 크롭한다. 마지막 케이스 번호 + 1로 바꾸고, 연락처 3행만 교체한다. 재단 표시는 거대 번호를 감싸는 시그니처다.")
bignum(s, 6.55, 1.62, [("07", ST(JK8, 420, COR, spc=-16))], 420, w=8.0)
crop(s, 6.75, 1.47, 7.0, 4.78, color=INK, arm=0.26)
text(s, ML, 0.6, 4.0, 0.3, P([("GYEOL", ST(JK8, 15, INK, spc=3)), ("   결 스튜디오", ST("semi", 9.5, MUT))]), wrap=False, check=False)
text(s, ML, 1.98, 4.0, 0.2, P([tag("NEXT CASE  —  № 07", COR)]), wrap=False, check=False)
title(s, P([("다음 케이스의\n번호는 07입니다", ST("bold", 52, INK, spc=-2.2))], ls=1.05), box=(ML, 2.25, 5.6, 1.95))
body_ph(s, 1, P("첫 미팅은 질문 목록으로 시작합니다. 2주 안에 범위·일정·견적을 한 장으로 드립니다.", ST("reg", 12, MUT), ls=1.4),
        box=(ML, 4.32, 5.0, 0.65))
line(s, ML, 5.1, 5.9, 5.1, INK, 0.75)
for i, (k, v) in enumerate((("NEW BUSINESS", "한도윤 · new@gyeol.example"), ("STUDIO", "서울 성동구 (가상 주소)"), ("WORK", "gyeol.example/work"))):
    yy = 5.22 + i * 0.36
    text(s, ML, yy + 0.04, 1.6, 0.2, P([tag(k, MUT, 7)]), wrap=False, check=False)
    text(s, ML + 1.65, yy, 4.2, 0.26, P(v, ST("med", 10.5, INK)), wrap=False, check=False)
    line(s, ML, yy + 0.34, 5.9, yy + 0.34, DL, 0.5)
text(s, ML, 6.84, 5.0, 0.2, P("GYEOL STUDIO  —  CREDENTIALS 2027", ST(JK7, 7, MUT, spc=1.6)), wrap=False, check=False)

out = os.path.join(HERE, "template.pptx")
D.save(out)
names = ["cover", "index", "statement", "big-number", "timeline", "divider-dark", "work-grid", "case-spread",
         "hero-line-chart", "before-after", "case-spread-reverse", "divider-split", "process-schedule", "matrix-2x2",
         "quote", "stacked-bar", "donut-dark", "client-table", "team-org", "engagement-table", "closing"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 6, 7, 8, 9, 21], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warns={len(WARN)}")
