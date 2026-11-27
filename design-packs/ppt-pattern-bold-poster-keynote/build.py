# -*- coding: utf-8 -*-
"""ppt-pattern-bold-poster-keynote — renewal v5 네이티브 템플릿 (20장).
장르: 가상 스포츠·스트리트 브랜드 '랠리나인(RALLY NINE)'의 SS27 시즌 'NIGHT COURT' 런칭 키노트.
시그니처 모티프: 쿼터 패턴 코드 — Q1 사선 줄무늬 · Q2 체커 · Q3 하프톤 도트 · Q4 지그재그.
표지·마무리에서 4패턴이 스와치로 합쳐지고, 데이터 장은 우측 끝 '패턴 탭'으로 현재 쿼터를 표시한다.
실행: python3 build.py → template.pptx
"""
import os, sys, math, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, FACE, WARN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_PATTERN
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트: 원본 4색 + 같은 계열 셰이드/틴트(톤온톤 패턴·테마 슬롯 전용) ──────────
B, V, W, K = "1F3DFF", "FF4D2E", "FFFFFF", "0E0E0E"
BD, VD = "1A33DB", "E3442A"        # 블루·버밀리언 셰이드 — 톤온톤 패턴
BT, VT = "8F9EFF", "FFA696"        # 틴트 — 테마 슬롯
THEME = {"name": "Pattern Bold Poster",
         "colors": {"dk1": K, "lt1": W, "dk2": BD, "lt2": "E9ECFF", "accent1": B, "accent2": V,
                    "accent3": K, "accent4": BT, "accent5": VT, "accent6": VD, "hlink": B, "folHlink": V},
         "major": "Pretendard Black", "minor": "Pretendard"}

# ── 폰트: Anton(라틴 디스플레이, 한글 짝 Pretendard Black) · Archivo · Pretendard ──
_t, _b, _f, _ = FACE["anton-400"]
FACE["anton-400+black"] = (_t, _b, _f, "black")
AN, A6, A7, A8 = "anton-400+black", "archivo-600", "archivo-700", "archivo-800"
DESC = {AN: 0.291, "black": 0.241, A6: 0.21, A7: 0.21, A8: 0.21, "semi": 0.241, "bold": 0.241, "med": 0.241}


def an(sz, c=W, spc=0):
    return S(AN, sz, c, spc=spc)


def kb(sz, c=W, spc=0):
    return S("black", sz, c, spc=spc)


def lab(sz=9.5, c=W, spc=2.0, f=A7):
    return S(f, sz, c, spc=spc)


def bd(sz=13, c=W, f="semi", spc=0):
    return S(f, sz, c, spc=spc)


M, R, GW, SW, SH = 0.667, 12.667, 12.0, 13.333, 7.5

D = Deck(THEME)


def theme_fonts(prs, major, minor):
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    fs = root.find(".//a:fontScheme", {"a": A_NS})
    for kind, (lat, ea) in (("majorFont", major), ("minorFont", minor)):
        f = fs.find("a:" + kind, {"a": A_NS})
        f.find("a:latin", {"a": A_NS}).set("typeface", lat)
        f.find("a:ea", {"a": A_NS}).set("typeface", ea)
        for font in f.findall("a:font", {"a": A_NS}):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


theme_fonts(D.prs, ("Anton", "Pretendard Black"), ("Archivo", "Pretendard"))

L_COVER, L_DV, L_DIV, L_DB, L_SPLIT = ("01 포스터 · 표지/마무리", "04 데이터 · 버밀리언", "02 포스터 · 쿼터 간지",
                                       "03 데이터 · 블루", "05 분할 · 비교")
D.keep_layouts({0: L_COVER, 1: L_DV, 2: L_DIV, 5: L_DB, 6: L_SPLIT})


def keep_ph(lo, keep=()):
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in keep:
            ph._element.getparent().remove(ph._element)


def title_ph(lo):
    return [p for p in lo.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.TITLE][0]


keep_ph(D.layouts[L_COVER])
keep_ph(D.layouts[L_SPLIT])
for lo in (L_DB, L_DV):
    keep_ph(D.layouts[lo], (PP_PLACEHOLDER.TITLE,))
    style_placeholder(title_ph(D.layouts[lo]), M, 0.80, 9.9, 1.36, 40, "black", W, spc=-1.0, ls=1.0,
                      prompt="결론을 담은 헤드라인, 최대 2줄")
keep_ph(D.layouts[L_DIV], (PP_PLACEHOLDER.TITLE,))
style_placeholder(title_ph(D.layouts[L_DIV]), M, 4.95, 6.0, 1.05, 60, AN, W, spc=0, ls=1.0, prompt="THE SECTION")

bg(D.prs.slide_master, color=B)
for lo, c in ((L_COVER, B), (L_DIV, V), (L_DB, B), (L_DV, V), (L_SPLIT, B)):
    bg(D.layouts[lo], color=c)

sc = D.scratch()
D.move_to_layout(box(sc, 6.667, 0, 6.667, 7.5, fill=V), L_SPLIT)
for lo in (L_DB, L_DV, L_SPLIT):
    D.move_to_layout(text(sc, M, 0.40, 6.0, 0.24, P("RALLY NINE  ·  SS27 NIGHT COURT", lab(9.5))), lo)
    D.move_to_layout(D.field_box(sc.shapes, 11.667, 6.86, 1.0, 0.26, S(A7, 10, W, spc=1.5)), lo)


# ═════════════════════════ 패턴 엔진 (로컬 헬퍼 — kit 제안 후보) ═════════════════════════
def clip_poly(pts, x0, y0, x1, y1):
    """Sutherland–Hodgman: 사각 창으로 다각형 자르기."""
    def clip(pts, inside, inter):
        out = []
        for i in range(len(pts)):
            cur, prev = pts[i], pts[i - 1]
            if inside(cur):
                if not inside(prev):
                    out.append(inter(prev, cur))
                out.append(cur)
            elif inside(prev):
                out.append(inter(prev, cur))
        return out

    def ix(xc):
        return lambda p, q: (xc, p[1] + (q[1] - p[1]) * (xc - p[0]) / (q[0] - p[0]))

    def iy(yc):
        return lambda p, q: (p[0] + (q[0] - p[0]) * (yc - p[1]) / (q[1] - p[1]), yc)

    for inside, inter in ((lambda p: p[0] >= x0, ix(x0)), (lambda p: p[0] <= x1, ix(x1)),
                          (lambda p: p[1] >= y0, iy(y0)), (lambda p: p[1] <= y1, iy(y1))):
        if not pts:
            break
        pts = clip(pts, inside, inter)
    return pts


def _area(pts):
    return abs(sum(pts[i - 1][0] * pts[i][1] - pts[i][0] * pts[i - 1][1] for i in range(len(pts)))) / 2


def pat_diag(s, x, y, w, h, c, t, pitch, phase=0.0):
    """Q1 사선 줄무늬 '/' — 수직 두께 t, 간격 pitch."""
    d, step = t * math.sqrt(2), pitch * math.sqrt(2)
    ylo, yhi = y - 0.2, y + h + 0.2
    k = x + y - d + phase * step
    while k < x + w + y + h + d:
        pts = [(k - ylo, ylo), (k + d - ylo, ylo), (k + d - yhi, yhi), (k - yhi, yhi)]
        cp = clip_poly(pts, x, y, x + w, y + h)
        if len(cp) >= 3 and _area(cp) > 0.0015:
            poly(s, cp, fill=c)
        k += step


def pat_checker(s, x, y, w, h, c, cell, phase=0):
    """Q2 체커."""
    for i in range(int(math.ceil(h / cell - 1e-6))):
        for j in range(int(math.ceil(w / cell - 1e-6))):
            if (i + j) % 2 != phase:
                continue
            x0, y0 = x + j * cell, y + i * cell
            x1, y1 = min(x0 + cell, x + w), min(y0 + cell, y + h)
            if x1 - x0 > 0.01 and y1 - y0 > 0.01:
                box(s, x0, y0, x1 - x0, y1 - y0, fill=c)


def pat_dots(s, x, y, w, h, c, pitch, dfn, keep=None):
    """Q3 하프톤 도트 — dfn(cx, cy) → 지름(in). keep(cx, cy)가 False면 건너뜀."""
    for i in range(int(round(h / pitch))):
        for j in range(int(round(w / pitch))):
            cx, cy = x + (j + 0.5) * pitch, y + (i + 0.5) * pitch
            if keep and not keep(cx, cy):
                continue
            d = dfn(cx, cy)
            if d < 0.035:
                continue
            box(s, cx - d / 2, cy - d / 2, d, d, fill=c, shape="oval")


def zig_band(s, x0, x1, yc, amp, period, t, c, clip=None):
    """Q4 지그재그 띠 1개(채움 다각형)."""
    top, k, xx = [], 0, x0 - period
    while xx <= x1 + period:
        top.append((xx, yc + (-amp if k % 2 == 0 else amp)))
        xx += period / 2
        k += 1
    pts = top + [(px, py + t) for px, py in reversed(top)]
    pts = clip_poly(pts, *(clip or (x0, -9, x1, 99)))
    if len(pts) >= 3:
        poly(s, pts, fill=c)


def pat_zig(s, x, y, w, h, c, amp, period, t, pitch):
    yc = y + amp + 0.02
    while yc + amp + t <= y + h + 1e-6:
        zig_band(s, x, x + w, yc, amp, period, t, c, clip=(x, y, x + w, y + h))
        yc += pitch


def swatch(s, kind, x, y, w, h, u=1.0, fg=W, bgc=None, grad=True):
    """패턴 1칸. u = 스케일(1.0 = 표지 타일 기준)."""
    if bgc:
        box(s, x, y, w, h, fill=bgc)
    if kind == "stripe":
        pat_diag(s, x, y, w, h, fg, 0.17 * u, 0.40 * u)
    elif kind == "checker":
        pat_checker(s, x, y, w, h, fg, 0.44 * u)
    elif kind == "dot":
        p = 0.30 * u
        f = (lambda cx, cy: p * (0.18 + 0.72 * (0.5 * (cx - x) / w + 0.5 * (cy - y) / h))) if grad else (lambda cx, cy: p * 0.5)
        pat_dots(s, x, y, w, h, fg, p, f)
    elif kind == "zig":
        pat_zig(s, x, y, w, h, fg, 0.16 * u, 0.72 * u, 0.13 * u, 0.44 * u)


def tab(s, kind, field):
    """데이터 장 우측 끝 패턴 탭 — 현재 쿼터의 패턴 코드."""
    x, w = 13.083, 0.25
    if kind == "stripe":
        pat_diag(s, x, 0, w, SH, W, 0.07, 0.2)
    elif kind == "checker":
        pat_checker(s, x, 0, w, SH, W, 0.125)
    elif kind == "dot":
        pat_dots(s, x, 0, w, SH, W, 0.25, lambda cx, cy: 0.12)
    elif kind == "zig":
        pts, k, yy = [], 0, 0.0
        while yy <= SH + 0.001:
            pts.append((x + (0.0 if k % 2 == 0 else 0.13), yy))
            yy += 0.15
            k += 1
        poly(s, pts + [(SW, pts[-1][1]), (SW, 0)], fill=W)


# ═════════════════════════ 공통 헬퍼 ═════════════════════════
def big(s, x, yb, w, runs, a="l", name=None):
    """마지막 줄 베이스라인을 yb에 맞춘 단일 행 거대 타이포(하단 앵커)."""
    if isinstance(runs, tuple):
        runs = [runs]
    size = max(st["s"] for _, st in runs)
    d = max(DESC.get(st["f"], 0.25) * st["s"] for _, st in runs) / 72
    h = size * 1.2 / 72 + 0.04
    return text(s, x, yb + d - h, w, h, P(runs, a=a, ls=1.0), anchor="b", name=name)


def behind(s, fn):
    """fn이 그린 도형을 모두 맨 뒤(플레이스홀더 아래)로 보낸다."""
    n0 = len(s.shapes)
    fn()
    for sh in reversed(list(s.shapes)[n0:]):
        to_back(sh)


def tw(txt, st):
    return text_fit_w(P(txt, st))


def fit(txt, f, max_w, max_size, spc=0):
    size = max_size
    while size > 10 and tw(txt, S(f, size, W, spc=spc)) > max_w:
        size -= 2
    return size


def title(s, txt=None, size=40, bx=None, c=W, spc=-1.0, ls=1.0, runs=None, f="black"):
    t = s.shapes.title
    if bx:
        t.left, t.top, t.width, t.height = E(bx[0]), E(bx[1]), E(bx[2]), E(bx[3])
    para = P(runs if runs else txt, S(f, size, c, spc=spc), ls=ls)
    fill_tf(t.text_frame, para)
    _check_fit(para, t.width / 914400, t.height / 914400, label="title")
    return t


def sec(s, txt):
    text(s, 7.667, 0.40, 5.0, 0.24, P(txt, lab(9.5), a="r"))


def src(s, txt, w=10.6):
    text(s, M, 6.86, w, 0.26, P(txt, S(A6, 9, W, spc=0.3)))


def rule(s, x1, y1, x2, y2, c=W, w=0.75):
    return line(s, x1, y1, x2, y2, c, w=w)


Q = {1: ("Q1 · THE SEASON", "stripe"), 2: ("Q2 · THE PRODUCT", "checker"),
     3: ("Q3 · THE COMMUNITY", "dot"), 4: ("Q4 · THE GOAL", "zig")}


def data_slide(layout, q, notes):
    s = D.slide(layout, notes=notes)
    field = B if layout == L_DB else V
    sec(s, Q[q][0])
    tab(s, Q[q][1], field)
    return s


# ═════════════════════════ 01 표지 ═════════════════════════
s = D.slide(L_COVER, notes="[01 포스터 · 표지/마무리] 표지. 화면 오른쪽 40%는 4패턴 스와치(줄무늬·체커·도트·지그재그)가 블리드로 차지하고, 왼쪽은 Anton 거대 타이틀 2줄이 지배한다. "
            "시즌명은 영문 대문자 2단어 이내로 바꾸고, 글자 폭이 6.9in를 넘으면 크기를 줄이되 스와치는 건드리지 않는다.")
X0, G = 7.95, 0.1
cw_, rh_ = (SW - X0 - G) / 2, (SH - G) / 2
swatch(s, "stripe", X0, 0, cw_, rh_)
swatch(s, "checker", X0 + cw_ + G, 0, cw_ + 0.01, rh_)
swatch(s, "dot", X0, rh_ + G, cw_, rh_)
swatch(s, "zig", X0 + cw_ + G, rh_ + G, cw_ + 0.01, rh_, bgc=V)
text(s, M, 0.40, 7.0, 0.24, P("RALLY NINE  ·  SS27 SEASON LAUNCH KEYNOTE", lab(9.5)))
cs = min(fit("COURT", AN, 6.95, 210), fit("NIGHT", AN, 6.95, 210))
cap = 0.859 * cs / 72
big(s, 0.60, 5.80 - cap - 0.14, 7.2, ("NIGHT", an(cs)))
big(s, 0.60, 5.80, 7.2, ("COURT", an(cs)))
text(s, M, 6.06, 7.0, 0.40, P("랠리나인 2027 봄·여름 시즌 런칭 키노트", bd(20, f="bold", spc=-0.4)))
text(s, M, 6.62, 7.1, 0.26, P("2026.12.10 THU   ·   성수 하프코트 홀   ·   FOR PARTNERS & BUYERS", lab(9.5, spc=1.6)))

# ═════════════════════════ 02 목차 (라인업) ═════════════════════════
s = D.slide(L_DV, notes="[04 데이터 · 버밀리언] 목차 '라인업'. 행마다 패턴 칩 · Q 번호(Anton 80pt) · 섹션명 · 쪽 범위를 둔다. 패턴 칩은 그 쿼터의 패턴 코드라서 간지·탭과 반드시 같아야 한다. "
            "섹션이 3개면 행을 지우고 남은 행 간격을 1.42in 그대로 유지한다.")
sec(s, "LINE-UP")
title(s, "4쿼터로 읽는\n이번 시즌", 54, bx=(M, 0.95, 4.2, 1.85), spc=-2.0)
text(s, M, 4.62, 3.7, 1.25, P("오늘 발표는 농구 경기처럼 네 쿼터로 진행한다. 쿼터가 바뀌면 패턴도 바뀐다 — 사선 줄무늬, 체커, 도트, 지그재그.",
                              bd(14, f="med"), ls=1.4))
AG = [("Q1", "THE SEASON", "시즌 콘셉트 · 제작 4단계 · 매출 4년", "03—07", "stripe"),
      ("Q2", "THE PRODUCT", "SS27 로스터 · 드롭 일정 · 포지셔닝", "08—12", "checker"),
      ("Q3", "THE COMMUNITY", "리그 성장 · 구매 전환 · 채널 · 선수의 말", "13—17", "dot"),
      ("Q4", "THE GOAL", "2027 목표와 다음 경기", "18—20", "zig")]
y0, rh = 0.95, 1.42
rule(s, 5.0, y0, R, y0)
for i, (q, nm, ds, pg, kind) in enumerate(AG):
    y = y0 + i * rh
    box(s, 5.0, y + 0.22, 0.98, 0.98, line=W, lw=0.75)
    swatch(s, kind, 5.08, y + 0.30, 0.82, 0.82, u=0.42, grad=False)
    big(s, 6.25, y + 1.13, 1.5, (q, an(80)))
    big(s, 7.75, y + 0.70, 4.0, (nm, an(30, spc=0.3)))
    text(s, 7.75, y + 0.82, 3.6, 0.30, P(ds, bd(13)))
    text(s, 11.2, y + 0.46, 1.467, 0.26, P(pg, lab(11, spc=1.5), a="r"))
    rule(s, 5.0, y + rh, R, y + rh)

# ═════════════════════════ 03 간지 Q1 (사선 줄무늬) ═════════════════════════
s = D.slide(L_DIV, notes="[02 포스터 · 쿼터 간지] Q1 간지 — 패턴 코드 '사선 줄무늬'. 오른쪽 48%를 줄무늬 패널이 블리드로 덮고, 왼쪽에 Q 번호 300pt와 섹션명을 둔다. "
            "섹션명은 제목 개체 틀에 영문 대문자로 넣고, 쪽 목록 한 줄만 바꾼다.")
bg(s, color=B)
pat_diag(s, 6.9, 0, SW - 6.9, SH, W, 0.30, 0.66)
text(s, M, 0.40, 5.0, 0.24, P("QUARTER 01 / 04", lab(9.5)))
big(s, 0.55, 4.38, 6.0, ("Q1", an(300)))
title(s, "THE SEASON", 60, bx=(M, 4.98, 6.0, 1.05), spc=0, f=AN)
text(s, M, 5.98, 6.0, 0.36, P("시즌 콘셉트와 지난 4년의 성적", bd(18, f="bold")))
text(s, M, 6.60, 6.0, 0.28, P([("04 ", lab(10.5)), ("시즌 선언     ", bd(10.5)), ("05 ", lab(10.5)), ("제작 4단계     ", bd(10.5)),
                                ("06 ", lab(10.5)), ("매출 4년     ", bd(10.5)), ("07 ", lab(10.5)), ("완판 11분", bd(10.5))]))

# ═════════════════════════ 04 스테이트먼트 ═════════════════════════
s = data_slide(L_DV, 1, "[04 데이터 · 버밀리언] 스테이트먼트 — 한 문장 임팩트 장. 제목 개체 틀을 92pt로 키워 2줄 선언문을 넣고, 강조 단어 아래에만 8px 흰 룰을 둔다(크기로 강조하지 않는다). "
                "본문은 3줄 이하, 오른쪽 아래 줄무늬 블록은 Q1 패턴 코드라 쿼터가 바뀌면 그 쿼터 패턴으로 교체한다.")
L1, L2a, L2b, L2c = "밤 10시의 코트가", "우리의 ", "런웨이", "다."
ST = kb(92, spc=-3.0)
title(s, None, 92, bx=(M, 1.45, 12.0, 3.15), spc=-3.0, runs=[(L1 + "\n" + L2a + L2b + L2c, ST)])
ux = M + tw(L2a, ST)
rule_y = 1.45 + 92 / 72 * (1.193 + 0.952) + 0.10
box(s, ux, rule_y, tw(L2b, ST), 0.083, fill=W)
text(s, M, 5.02, 7.4, 1.2, P("NIGHT COURT는 퇴근 후 밤 10시, 야간 코트에서 뛰는 2030 플레이어를 위한 시즌이다. 반사 소재와 통기 메시, 9인치 쇼츠가 중심에 선다.",
                             bd(17, f="semi"), ls=1.38))
pat_diag(s, 9.0, 5.0, 4.083 - 0.0, 1.55, W, 0.13, 0.36)

# ═════════════════════════ 05 프로세스 ═════════════════════════
s = data_slide(L_DB, 1, "[03 데이터 · 블루] 프로세스 — 박스 없는 거대 단계 번호(Anton 120pt) 4개와 굵은 흰 트랙 선(4pt). 흐름은 번호와 간격으로만 보여 준다. "
                "핵심 단계 1개만 번호를 잉크로 반전한다. 단계가 3개면 열 폭을 4.0in로 넓힌다.")
title(s, "시즌은 거리에서 시작해\n리그에서 끝난다")
STEPS = [("01", "STREET LAB", "거리 관찰", "서울 9개 야간 코트에서 플레이어 1,200명의 착용과 움직임을 기록한다.", "6 WEEKS"),
         ("02", "COURT TEST", "코트 테스트", "리그 선수 90명이 시제품을 3라운드에 걸쳐 실제 경기에서 입는다.", "8 WEEKS"),
         ("03", "DROP", "월간 드롭", "2월부터 6월까지 매달 셋째 토요일, 다섯 번 한정 발매한다.", "5 DROPS"),
         ("04", "LEAGUE", "시즌 리그", "리그 참가자에게 시즌 키트를 지급하고 경기 후 피드백을 받는다.", "12 WEEKS")]
TY = 4.55
line(s, M, TY, 13.083, TY, W, w=4)
for i, (n, en, kr, ds, dur) in enumerate(STEPS):
    x = M + i * 3.05
    big(s, x - 0.05, 4.22, 2.4, (n, an(120, K if i == 2 else W)))
    text(s, x + 1.55, 3.92, 1.3, 0.22, P(dur, lab(9, spc=1.5), a="r"))
    box(s, x, TY - 0.11, 0.22, 0.22, fill=K if i == 2 else W, shape="oval")
    text(s, x, 4.82, 2.8, 0.26, P(en, lab(12, spc=2.0, f=A8)))
    text(s, x, 5.12, 2.8, 0.38, P(kr, kb(18, spc=-0.4)))
    text(s, x, 5.55, 2.7, 0.85, P(ds, bd(11.5, f="med"), ls=1.4))
src(s, "기간은 SS27 시즌 기준 · 출처: 랠리나인 프로덕트팀(가상)")

# ═════════════════════════ 06 히어로 막대 차트 ═════════════════════════
s = data_slide(L_DV, 1, "[04 데이터 · 버밀리언] 히어로 막대 차트 — 슬라이드 전폭 네이티브 막대. 실적은 흰 솔리드, 기준연도 1개만 잉크, 목표 연도는 흰 사선 패턴 채움(Q1 패턴 코드)이다. "
                "데이터는 차트 데이터 편집으로 바꾸고, 값이 바뀌면 CAGR 브래킷과 막대 안 주석, +25% 태그를 막대 중심에 맞춰 옮긴다.")
title(s, "4년 만에 매출 3배,\n2027년엔 1,200억 원을 겨눈다")
REV = [318, 452, 610, 780, 960, 1200]
CX, CY, CWd, CH = 0.567, 2.45, 12.2, 4.25
PL = (0.0, 0.16, 1.0, 0.74)
cd = CategoryChartData()
cd.categories = ["2022", "2023", "2024", "2025", "2026E", "2027T"]
cd.add_series("매출(억 원)", REV, number_format='#,##0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 14, W, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 1200, 0
axis_style(ch.category_axis, W, 16, line=W, lw=0.75, face=AN)
pl = ch.plots[0]
pl.gap_width = 50
ser = pl.series[0]
fill_of(ser.format, W)
fill_of(ser.points[4].format, K)
pf = ser.points[5].format
pf.fill.patterned()
pf.fill.pattern = MSO_PATTERN.WIDE_UPWARD_DIAGONAL
pf.fill.fore_color.rgb = rgb(W)
pf.fill.back_color.rgb = rgb(V)
pf.line.color.rgb = rgb(W)
pf.line.width = Pt(1.5)
dl = ser.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(34)
dl.font.color.rgb = rgb(W)
chart_fonts(ch, ea="Pretendard Black", latin="Anton")
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 6, 50, 1200)
yb_ = vy(960) - 0.80
rule(s, cc(0), yb_, cc(4), yb_, W, 1)
rule(s, cc(0), yb_, cc(0), yb_ + 0.14, W, 1)
rule(s, cc(4), yb_, cc(4), yb_ + 0.14, W, 1)
text(s, cc(2) - 1.2, yb_ - 0.56, 2.4, 0.52, P([("CAGR ", lab(11, spc=2)), ("+31.8%", an(24))], a="c"), anchor="b")
box(s, cc(5) - 0.55, vy(1200) + 0.16, 1.1, 0.36, fill=W, paras=P("+25% vs 26E", S(A8, 10.5, K, spc=0.5), a="c"), inset=0.02)
base = PY + PH
text(s, cc(2) - bw / 2 + 0.1, base - 0.72, bw - 0.2, 0.6, P("NIGHT COURT\n리그 출범 2024.10", bd(10, K, "bold"), ls=1.25), anchor="b")
text(s, cc(4) - bw / 2 + 0.1, base - 0.72, bw - 0.2, 0.6, P("D2C 비중\n45%", bd(10, W, "bold"), ls=1.25), anchor="b")
src(s, "단위: 억 원 · 2026E = 1~10월 실적 + 11~12월 전망 · 2027T = 목표 · 출처: 랠리나인 경영지원실(가상)")

# ═════════════════════════ 07 거대 숫자 (11분) ═════════════════════════
s = data_slide(L_DB, 1, "[03 데이터 · 블루] 거대 숫자 쇼피스 — 숫자 1개를 화면 높이의 75%로 키우고, 단위는 72pt로 작게 대비한다. 오른쪽은 '박스 스코어' 4행(라벨 좌·수치 우, 흰 0.75pt 룰). "
                "배경의 톤온톤 사선 줄무늬는 Q1 패턴 코드다. 숫자는 2자리까지 권장, 3자리 이상이면 크기를 줄인다.")
behind(s, lambda: pat_diag(s, 0, 0.78, 13.083, 5.94, BD, 0.12, 0.42))
n11 = fit("11", AN, 5.6, 470)
w11 = tw("11", an(n11))
big(s, 0.40, 6.40, w11 + 0.4, ("11", an(n11)))
big(s, 0.40 + w11 + 0.12, 6.40, 1.4, ("분", kb(72)))
text(s, 0.40 + w11 + 0.16, 5.00, 1.3, 0.24, P("MINUTES", lab(10, spc=2.5)))
text(s, 7.6, 1.02, 5.07, 0.24, P("FW26 DROP 03  ·  NIGHT RUNNER 1  ·  2026.09.19 SAT", lab(9.5, spc=1.4)))
title(s, "1차 물량 3,000족이\n11분 만에 완판됐다", 34, bx=(7.6, 1.38, 5.07, 1.2), spc=-1.0)
ROWS = [("대기열 최대 접속", "QUEUE PEAK", "182,000", "명"), ("재입고 알림 신청", "RESTOCK ALERTS", "42,000", "건"),
        ("구매자 중 신규 회원", "NEW MEMBERS", "61", "%"), ("구매자 중 리그 참가자", "LEAGUE PLAYERS", "38", "%")]
ry = 3.12
rule(s, 7.6, ry, R, ry)
for i, (kr, en, v, u) in enumerate(ROWS):
    y = ry + i * 0.84
    text(s, 7.6, y + 0.17, 2.8, 0.3, P(kr, bd(14, f="bold")))
    text(s, 7.6, y + 0.50, 2.8, 0.22, P(en, lab(8.5, spc=1.6)))
    big(s, 9.4, y + 0.70, 3.267, [(v, an(44)), (" " + u, bd(15, f="bold"))], a="r")
    rule(s, 7.6, y + 0.84, R, y + 0.84)
src(s, "기준: 2026.09.19 10:00 랠리나인 앱 단독 발매 · 출처: 랠리나인 D2C팀(가상)")

# ═════════════════════════ 08 간지 Q2 (체커) ═════════════════════════
s = D.slide(L_DIV, notes="[02 포스터 · 쿼터 간지] Q2 간지 — 패턴 코드 '체커'. 아래 39%를 0.72in 체커 띠가 블리드로 덮는다(레이싱 피니시 플래그). "
            "Q 번호는 좌상, 섹션명은 그 오른쪽. 체커 칸 크기는 바꾸지 않는다.")
pat_checker(s, 0, 4.62, SW, SH - 4.62, W, 0.72)
text(s, M, 0.40, 5.0, 0.24, P("QUARTER 02 / 04", lab(9.5)))
big(s, 0.55, 4.15, 4.6, ("Q2", an(300)))
title(s, "THE PRODUCT", 60, bx=(5.25, 1.50, 7.4, 1.05), spc=0, f=AN)
text(s, 5.28, 2.58, 7.0, 0.36, P("SS27 로스터와 다섯 번의 드롭", bd(18, f="bold")))
text(s, 5.28, 3.25, 7.3, 0.28, P([("09 ", lab(10.5)), ("로스터     ", bd(10.5)), ("10 ", lab(10.5)), ("드롭 일정     ", bd(10.5)),
                                   ("11 ", lab(10.5)), ("포지셔닝     ", bd(10.5)), ("12 ", lab(10.5)), ("SS26 vs SS27", bd(10.5))]))

# ═════════════════════════ 09 로스터 표 ═════════════════════════
s = data_slide(L_DB, 2, "[03 데이터 · 블루] 로스터 표 — 네이티브 표. 번호·제품명·핵심 수치는 Anton, 나머지는 Archivo. 흰 0.75pt 행 룰만 쓰고 세로선은 없다. "
                "대표 제품 1행만 흰 채움 + 잉크 글자로 반전한다. 행을 늘리면 행 높이 0.56in를 유지하고 합계 행을 다시 계산한다.")
title(s, "다섯 번의 드롭,\n1차 물량만으로 92.5억 원")
cols = [0.85, 3.1, 1.75, 1.55, 1.35, 1.55, 1.85]
rows = [0.42] + [0.56] * 5 + [0.58]
tb = Table(s, M, 2.62, cols, rows)
HD = [("NO.", "l"), ("PRODUCT", "l"), ("CATEGORY", "l"), ("PRICE (원)", "r"), ("DROP", "r"), ("1ST RUN (개)", "r"), ("1차 매출 (억 원)", "r")]
for c, (h_, a_) in enumerate(HD):
    tb.cell(0, c, P(h_, lab(8.5, spc=1.4), a=a_), anchor="b", mb=0.08)
RO = [("01", "NIGHT RUNNER 2", "러닝화", "189,000", "02.20", "18,000", "34.0"),
      ("02", "COURT SHELL", "코트 재킷", "239,000", "03.20", "6,000", "14.3"),
      ("03", 'LEAGUE SHORT 9"', "쇼츠 · 협업", "79,000", "04.17", "15,000", "11.9"),
      ("04", "HALF-TIME TEE 3P", "그래픽 티 3팩", "69,000", "05.15", "30,000", "20.7"),
      ("05", "SUMMER LEAGUE KIT", "팀 키트", "129,000", "06.19", "9,000", "11.6")]
for r, row in enumerate(RO, start=1):
    c_ = K if r == 1 else W
    tb.cell(r, 0, P(row[0], an(26, c_)))
    tb.cell(r, 1, P(row[1], an(21, c_, spc=0.2)))
    tb.cell(r, 2, P(row[2], bd(12.5, c_)))
    for c in (3, 4, 5):
        tb.cell(r, c, P(row[c], S(A7, 16, c_), a="r"))
    tb.cell(r, 6, P(row[6], an(24, c_), a="r"))
    if r == 1:
        for c in range(7):
            tb.fill(r, c, W)
tb.cell(6, 0, P("TOTAL", lab(10, spc=2.0)))
tb.cell(6, 1, P("5 DROPS · 46 SKU", an(18, spc=0.4)))
tb.cell(6, 5, P("78,000", S(A7, 16, W), a="r"))
tb.cell(6, 6, P("92.5", an(28), a="r"))
tb.hline(0, W, 1.5)
for r in range(1, 6):
    tb.hline(r, W, 0.75)
tb.hline(6, W, 2.0, side="T")
tb.finalize()
src(s, "1차 매출 = 정가 × 1차 물량(할인·반품 제외) · 발매는 모두 토요일 10:00 · 출처: 랠리나인 MD팀(가상)")

# ═════════════════════════ 10 픽스처 타임라인 ═════════════════════════
s = data_slide(L_DV, 2, "[04 데이터 · 버밀리언] 픽스처 타임라인 — 경기 일정 포스터 문법. 흰 4pt 트랙 선이 왼쪽 끝에서 오른쪽 체커 탭(피니시 라인)까지 이어진다. "
                "날짜는 Anton 54pt, 마일스톤은 흰 원, 협업 등 핵심 1회만 잉크 원 + COLLAB 태그. 드롭 수가 바뀌면 열 간격 2.45in를 다시 나눈다.")
title(s, "2월부터 6월까지,\n매달 셋째 토요일에 드롭한다")
FX = [("DROP 01", "02.20", "NIGHT RUNNER 2", "반사 갑피 러닝화.\n시즌의 얼굴.", "18,000족"),
      ("DROP 02", "03.20", "COURT SHELL", "경량 방풍\n코트 재킷.", "6,000장"),
      ("DROP 03", "04.17", 'LEAGUE SHORT 9"', "언더독 리그와 협업한\n9인치 쇼츠.", "15,000장"),
      ("DROP 04", "05.15", "HALF-TIME TEE 3P", "하프타임 그래픽\n티셔츠 3장 팩.", "30,000팩"),
      ("DROP 05", "06.19", "SUMMER LEAGUE KIT", "여름 리그 팀 키트.\n리그 참가자 우선.", "9,000세트")]
TY = 4.30
line(s, 0, TY, 13.083, TY, W, w=4)
for i, (dn, dt, pn, ds, qt) in enumerate(FX):
    x = 0.75 + i * 2.45
    cw2 = 2.3 if i < 4 else R - x
    text(s, x, 2.70, 1.2, 0.24, P(dn, lab(10, spc=2.0)))
    if i == 2:
        box(s, x + 1.05, 2.69, 0.78, 0.24, fill=K, paras=P("COLLAB", S(A8, 8.5, W, spc=1.4), a="c"), inset=0.02)
    big(s, x - 0.03, 3.96, cw2, (dt, an(54)))
    d_ = 0.34 if i == 2 else 0.26
    box(s, x + 0.02, TY - d_ / 2, d_, d_, fill=K if i == 2 else W, shape="oval")
    text(s, x, 4.62, cw2, 0.4, P(pn, an(19, spc=0.2)))
    text(s, x, 5.08, cw2, 0.62, P(ds, bd(11.5, f="med"), ls=1.3))
    text(s, x, 5.80, cw2, 0.26, P(qt, S(A7, 11, W, spc=0.8)))
src(s, "발매: 토요일 10:00 KST, 랠리나인 앱·플래그십 동시 · 수량은 1차 물량 · 출처: 랠리나인 MD팀(가상)")

# ═════════════════════════ 11 2×2 포지셔닝 ═════════════════════════
s = data_slide(L_DB, 2, "[03 데이터 · 블루] 2×2 매트릭스 — 흰 0.75pt 십자 축, 목표 사분면만 톤온톤 체커(Q2 패턴 코드)로 채운다. 점은 흰 솔리드(지름 ∝ √1차 물량), 지난 시즌 비교점은 흰 윤곽. "
                "점 좌표는 0~10 점수로 계산해 옮기고, 오른쪽 큰 숫자는 목표 사분면 매출 비중과 같아야 한다.")
title(s, "1차 매출의 52%를\n'코트에서 거리까지' 구역에 걸었다")
MX, MY, MW, MH = M, 2.62, 7.6, 3.98
cxm, cym = MX + MW / 2, MY + MH / 2
pat_checker(s, cxm, MY, MW / 2, MH / 2, BD, 0.249)
rule(s, MX, cym, MX + MW, cym)
rule(s, cxm, MY, cxm, MY + MH)
text(s, MX, cym + 0.06, 1.6, 0.22, P("← COURT 코트", lab(8.5, spc=1.2)))
text(s, MX + MW - 1.8, cym + 0.06, 1.8, 0.22, P("STREET 거리 →", lab(8.5, spc=1.2), a="r"))
text(s, cxm + 0.08, MY, 2.0, 0.22, P("↑ 고기능 HIGH-TECH", lab(8.5, spc=1.2)))
text(s, cxm + 0.08, MY + MH - 0.22, 2.0, 0.22, P("↓ 기본 BASIC", lab(8.5, spc=1.2)))
for (qx, qy, t_) in ((MX + 0.1, MY + 0.05, "퍼포먼스 전용"), (cxm + 2.1, MY + 0.05, "코트에서 거리까지"),
                     (MX + 0.1, MY + MH - 0.45, "팀 기본기"), (cxm + 2.1, MY + MH - 0.45, "스트리트 베이직")):
    text(s, qx, qy, 1.8, 0.4, P(t_, kb(15, spc=-0.3)))


def mp(sx, sy):
    return MX + sx / 10 * MW, MY + MH - sy / 10 * MH


PTS = [("NIGHT RUNNER 2", 6.5, 8.0, 18000, True, "r"), ("COURT SHELL", 7.4, 6.6, 6000, True, "r"),
       ('LEAGUE SHORT 9"', 2.9, 6.4, 15000, True, "r"), ("HALF-TIME TEE 3P", 7.6, 2.5, 30000, True, "l"),
       ("SUMMER LEAGUE KIT", 2.3, 3.1, 9000, True, "r"), ("NIGHT RUNNER 1 · FW26", 4.0, 8.9, 0, False, "l"),
       ("CONCRETE HOODIE · FW26", 8.7, 3.9, 0, False, "l")]
for nm, sx, sy, q, solid, side in PTS:
    px, py = mp(sx, sy)
    d = 0.62 * math.sqrt(q / 18000) if solid else 0.26
    box(s, px - d / 2, py - d / 2, d, d, fill=W if solid else None, line=None if solid else W, lw=1.0, shape="oval")
    lw_ = 2.2
    if side == "r":
        text(s, px + d / 2 + 0.08, py - 0.13, lw_, 0.26, P(nm, an(12.5, spc=0.3)))
    else:
        text(s, px - d / 2 - 0.08 - lw_, py - 0.13, lw_, 0.26, P(nm, an(12.5, spc=0.3), a="r"))
RX = 8.95
text(s, RX, 2.62, 3.7, 0.24, P("TARGET ZONE SHARE", lab(9.5)))
big(s, RX - 0.05, 4.30, 3.8, [("52", an(120)), ("%", an(60))])
text(s, RX, 4.42, 3.7, 0.5, P("우상단 2개 제품의 1차 매출 48.3억 원 ÷ 전체 92.5억 원", bd(11, f="med"), ls=1.35))
rule(s, RX, 5.08, R, 5.08)
text(s, RX, 5.18, 3.7, 0.62, P([("LEAGUE SHORT", an(12.5, spc=0.3)), ("는 코트 쪽에 남긴다. 리그 선수용 기능이 먼저다.", bd(11, f="med"))], ls=1.35))
rule(s, RX, 5.86, R, 5.86)
text(s, RX, 5.96, 3.7, 0.62, P([("HALF-TIME TEE", an(12.5, spc=0.3)), ("는 69,000원 진입가로 신규 고객을 연다.", bd(11, f="med"))], ls=1.35))
src(s, "점 크기 ∝ √1차 물량, 윤곽 점 = FW26 베스트셀러(비교용) · 좌표는 MD팀 내부 평가 0~10점 · 출처: 랠리나인 MD팀(가상)")

# ═════════════════════════ 12 분할 비교 ═════════════════════════
s = D.slide(L_SPLIT, notes="[05 분할 · 비교] 좌 블루 / 우 버밀리언 색면 분할. 경계선은 체커 이음매(Q2 패턴 코드)와 VS 칩이다. 양쪽 모두 시즌 코드(Anton 150pt) · 시즌명 · 4행 스탯 순서를 지킨다. "
            "오른쪽 증감은 잉크 글자로만 표시하고, 같은 지표를 같은 행에 둔다.")
pat_checker(s, 6.667 - 0.25, 0, 0.5, SH, W, 0.25)
box(s, 6.667 - 0.45, 3.27, 0.9, 0.9, fill=W, paras=P("VS", an(36, K), a="c"), inset=0)
SIDES = [(M, "LAST SEASON", "SS26", "CONCRETE", [("드롭", "4", "회", ""), ("SKU", "38", "개", ""), ("1차 물량", "61,000", "개", ""), ("시즌 매출", "430", "억 원", "실적")]),
         (7.42, "NEXT SEASON", "SS27", "NIGHT COURT", [("드롭", "5", "회", "+1회"), ("SKU", "46", "개", "+8개"), ("1차 물량", "78,000", "개", "+27.9%"), ("시즌 매출", "540", "억 원", "목표 · +25.6%")])]
for x, lb, code, nm, st_rows in SIDES:
    wcol = 5.25
    text(s, x, 0.95, 3.0, 0.24, P(lb, lab(9.5)))
    big(s, x - 0.04, 3.00, wcol, (code, an(150)))
    big(s, x, 3.62, wcol, (nm, an(32, spc=0.6)))
    ry = 4.0
    rule(s, x, ry, x + wcol, ry)
    for i, (k_, v_, u_, dlt) in enumerate(st_rows):
        y = ry + i * 0.64
        text(s, x, y + 0.12, 2.2, 0.28, P(k_, bd(13, f="bold")))
        if dlt:
            text(s, x, y + 0.38, 2.4, 0.22, P(dlt, S(A8, 9.5, K if x > 6 else W, spc=0.6)))
        big(s, x + 1.8, y + 0.54, wcol - 1.8, [(v_, an(32)), (" " + u_, bd(12, f="bold"))], a="r")
        rule(s, x, y + 0.64, x + wcol, y + 0.64)
src(s, "SS26 = 실적, SS27 = 목표 · 출처: 랠리나인 경영지원실(가상)", w=5.4)

# ═════════════════════════ 13 간지 Q3 (도트) ═════════════════════════
s = D.slide(L_DIV, notes="[02 포스터 · 쿼터 간지] Q3 간지 — 패턴 코드 '하프톤 도트'. 우상단 바깥 한 점에서 퍼지는 방사형 도트(지름 0.36in→0)가 화면 오른쪽을 덮는다. "
            "섹션명은 좌상, Q 번호는 좌하. 도트는 텍스트 영역(x<5.4in)에 들어오지 않게 둔다.")
OX, OY, RR = 13.7, -0.4, 9.6
pat_dots(s, 5.4, 0, SW - 5.4 + 0.3, SH, W, 0.50,
         lambda cx, cy: 0.40 * max(0.0, 1 - math.hypot(cx - OX, cy - OY) / RR),
         keep=lambda cx, cy: cx - 0.2 < SW)
text(s, M, 0.40, 5.0, 0.24, P("QUARTER 03 / 04", lab(9.5)))
title(s, "THE COMMUNITY", 60, bx=(M, 0.92, 6.5, 1.05), spc=0, f=AN)
text(s, M, 1.98, 5.0, 0.36, P("리그가 고객을 만든다", bd(18, f="bold")))
text(s, M, 2.55, 5.0, 0.56, P([("14 ", lab(10.5)), ("리그 성장     ", bd(10.5)), ("15 ", lab(10.5)), ("구매 전환\n", bd(10.5)),
                                ("16 ", lab(10.5)), ("채널·카테고리     ", bd(10.5)), ("17 ", lab(10.5)), ("선수의 말", bd(10.5))], ls=1.5))
big(s, 0.55, 6.68, 5.0, ("Q3", an(300)))

# ═════════════════════════ 14 라인 차트 ═════════════════════════
s = data_slide(L_DB, 3, "[03 데이터 · 블루] 굵은 흰 추세선(4.5pt) 네이티브 라인 차트. 끝점만 마커와 값 라벨(Anton 40pt)을 달고, 전환점 2곳에 가는 지시선 주석을 둔다. "
                "오른쪽은 배수 1개 + 박스 스코어 3행. 데이터를 바꾸면 주석 위치를 점에 맞춰 옮긴다.")
title(s, "리그 등록자 21.2만 명,\n7분기 만에 5.6배로 늘었다")
LG = [38, 61, 94, 120, 141, 168, 212]
CX, CY, CWd, CH = 0.567, 2.55, 8.6, 4.05
PL = (0.03, 0.14, 0.94, 0.74)
cd = CategoryChartData()
cd.categories = ["25 Q1", "Q2", "Q3", "Q4", "26 Q1", "Q2", "Q3"]
cd.add_series("리그 등록자(천 명)", LG, number_format='0"K"')
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 13, W, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 250, 0
axis_style(ch.category_axis, W, 14, line=W, lw=0.75, face=AN)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb = rgb(W)
sr.format.line.width = Pt(4.5)
sr.marker.style = XL_MARKER_STYLE.NONE
lp = sr.points[6]
lp.marker.style = XL_MARKER_STYLE.CIRCLE
lp.marker.size = 9
fill_of(lp.marker.format, W, line=W)
pdl = lp.data_label
pdl.position = XL_LABEL_POSITION.ABOVE
pdl.font.size = Pt(40)
pdl.font.color.rgb = rgb(W)
chart_fonts(ch, ea="Pretendard Black", latin="Anton")
cc, _, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 7, 0, 250)
for i, t_, side in ((2, "25 Q3 · 9개 도시로 리그 확대", "l"), (5, "26 Q2 · 여름 리그 시즌 2 개막", "l")):
    px, py = cc(i), vy(LG[i])
    rule(s, px, py - 0.12, px, py - 0.55, W, 0.75)
    text(s, px - 2.45, py - 0.88, 2.5, 0.3, P(t_, bd(10.5, f="bold"), a="r"))
RX = 9.55
text(s, RX, 2.62, 3.1, 0.24, P("7 QUARTERS", lab(9.5)))
big(s, RX - 0.04, 4.05, 3.2, [("5.6", an(96)), ("×", an(54))])
text(s, RX, 4.16, 3.1, 0.26, P("38천 명 → 212천 명", bd(11, f="med")))
for i, (k_, v_, u_) in enumerate((("참가 도시", "9", "곳"), ("등록 팀", "1,140", "팀"), ("26 Q3 경기 수", "3,420", "경기"))):
    y = 4.66 + i * 0.6
    rule(s, RX, y, R, y)
    text(s, RX, y + 0.17, 1.6, 0.28, P(k_, bd(12, f="bold")))
    big(s, RX + 1.3, y + 0.5, R - RX - 1.3, [(v_, an(26)), (" " + u_, bd(11, f="bold"))], a="r")
rule(s, RX, 6.46, R, 6.46)
src(s, "단위: 천 명, 분기 말 누적 등록 기준 · 출처: 랠리나인 커뮤니티팀(가상)")

# ═════════════════════════ 15 퍼널 ═════════════════════════
s = data_slide(L_DV, 3, "[04 데이터 · 버밀리언] 퍼널 — 너비 ∝ 값인 흰 사각 적층(좌측 정렬). 홀수 단은 흰 솔리드, 짝수 단은 흰 윤곽 + 하프톤 도트(Q3 패턴 코드). "
                "단계 전환율은 오른쪽 열에, 핵심 1개만 잉크로. 값을 바꾸면 막대 너비 = 값 ÷ 최댓값 × 7.6in로 다시 계산한다.")
title(s, "리그 참가자 4명 중 1명이 사고,\n구매자 10명 중 4명이 다시 산다")
FN = [(212000, "리그 등록", "LEAGUE"), (128000, "앱 회원", "MEMBERS"), (54000, "구매 고객", "BUYERS"), (21600, "재구매 고객", "REPEAT")]
FY0, FH, FG, FWm = 2.72, 0.78, 0.22, 7.6
for i, (v, kr, en) in enumerate(FN):
    y = FY0 + i * (FH + FG)
    wv = v / FN[0][0] * FWm
    if i % 2 == 0:
        box(s, M, y, wv, FH, fill=W)
    else:
        box(s, M, y, wv, FH, line=W, lw=1.0)
        pat_dots(s, M + 0.02, y + 0.02, wv - 0.04, FH - 0.04, W, 0.195, lambda cx, cy: 0.085)
    lx = M + wv + 0.22
    big(s, lx, y + 0.56, 2.6, (f"{v:,}", an(36)))
    text(s, lx + tw(f"{v:,}", an(36)) + 0.14, y + 0.20, 2.0, 0.24, P(kr, bd(12.5, f="bold")))
    text(s, lx + tw(f"{v:,}", an(36)) + 0.14, y + 0.44, 2.0, 0.2, P(en, lab(8.5, spc=1.6)))
CVX = 10.95
text(s, CVX, 2.62, 1.72, 0.24, P("CONVERSION", lab(9.5), a="r"))
for i, (pc, t_) in enumerate((("60%", "등록 → 회원"), ("42%", "회원 → 구매"), ("40%", "구매 → 재구매"))):
    yb_ = FY0 + (i + 1) * (FH + FG) - FG / 2
    c_ = K if i == 2 else W
    big(s, CVX, yb_ + 0.12, 1.72, (pc, an(34, c_)), a="r")
    text(s, CVX, yb_ + 0.16, 1.72, 0.22, P(t_, bd(10, c_, "bold"), a="r"))
rule(s, CVX, 6.62, R, 6.62)
src(s, "기준: 2026.09.30 누적 · 재구매 = 2회 이상 구매 · 등록 → 구매 25.5% · 출처: 랠리나인 CRM팀(가상)")

# ═════════════════════════ 16 도넛 + 묶은 막대 ═════════════════════════
s = data_slide(L_DB, 3, "[03 데이터 · 블루] 2모듈 데이터 장 — 왼쪽 도넛(3조각: 흰 솔리드 · 잉크 · 톤 블루), 오른쪽 묶은 막대(전년 흰 윤곽 / 당해 흰 솔리드). 모듈은 흰 0.75pt 윤곽, 내부 여백 0.2in. "
                "도넛 합계(중앙 숫자)와 막대 당해 합계는 같은 연도 총매출과 같아야 한다.")
title(s, "자사몰이 매출의 45%,\n러닝과 바스켓볼이 성장을 끌었다")
LMx, LMw, RMx, RMw, MYt, MHt = M, 4.9, 5.967, 6.7, 2.62, 3.98
box(s, LMx, MYt, LMw, MHt, line=W, lw=0.75)
box(s, RMx, MYt, RMw, MHt, line=W, lw=0.75)
text(s, LMx + 0.2, MYt + 0.2, 4.4, 0.22, P("CHANNEL MIX · 2026E", lab(9)))
text(s, LMx + 0.2, MYt + 0.44, 4.4, 0.36, P("채널별 매출 비중", kb(15, spc=-0.3)))
CHN = [("자사몰", 432, W), ("플래그십", 288, K), ("홀세일", 240, BD)]
cd = CategoryChartData()
cd.categories = [c[0] for c in CHN]
cd.add_series("2026E 매출(억 원)", [c[1] for c in CHN])
DX, DY, DS = LMx + 0.12, MYt + 0.95, 2.85
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd).chart
chart_base(ch, 10, W, plot_layout=(0.04, 0.04, 0.92, 0.92))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is not None:
    hs.set("val", "60")
dser = ch.plots[0].series[0]
for i, (_, _, c_) in enumerate(CHN):
    fill_of(dser.points[i].format, c_, line=B, lw=2.5)
chart_fonts(ch, ea="Pretendard Black", latin="Anton")
big(s, DX, DY + DS / 2 + 0.22, DS, ("960", an(40)), a="c")
text(s, DX, DY + DS / 2 + 0.30, DS, 0.22, P("억 원 · 2026E", bd(10, f="bold"), a="c"))
LX = LMx + 3.1
for i, (nm, v, c_) in enumerate(CHN):
    y = MYt + 1.25 + i * 0.86
    box(s, LX, y + 0.13, 0.16, 0.16, fill=c_, line=W if c_ == BD else None, lw=0.75)
    big(s, LX + 0.26, y + 0.42, 1.5, (f"{round(v / 960 * 100)}%", an(28)))
    text(s, LX, y + 0.50, 1.6, 0.24, P(f"{nm} · {v}억", bd(10.5, f="bold")))
text(s, RMx + 0.2, MYt + 0.2, 3.5, 0.22, P("CATEGORY · 2025 → 2026E", lab(9)))
text(s, RMx + 0.2, MYt + 0.44, 4.0, 0.36, P("카테고리별 매출 (억 원)", kb(15, spc=-0.3)))
box(s, RMx + 4.55, MYt + 0.27, 0.14, 0.14, line=W, lw=1.0)
text(s, RMx + 4.75, MYt + 0.22, 0.6, 0.22, P("2025", lab(9, spc=1)))
box(s, RMx + 5.45, MYt + 0.27, 0.14, 0.14, fill=W)
text(s, RMx + 5.65, MYt + 0.22, 0.85, 0.22, P("2026E", lab(9, spc=1)))
CAT = [("러닝", 312, 403), ("바스켓볼", 234, 307), ("라이프스타일", 234, 250)]
cd = CategoryChartData()
cd.categories = [c[0] for c in CAT]
cd.add_series("2025", [c[1] for c in CAT], number_format='#,##0')
cd.add_series("2026E", [c[2] for c in CAT], number_format='#,##0')
CX, CY, CWd, CH = RMx + 0.15, MYt + 0.95, RMw - 0.3, 2.95
PL = (0.02, 0.17, 0.96, 0.70)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 13, W, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 470, 0
axis_style(ch.category_axis, W, 13, line=W, lw=0.75, face=AN)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, -8
fill_of(pl.series[0].format, None, line=W, lw=1.25)
fill_of(pl.series[1].format, W)
for sr_ in pl.series:
    d_ = sr_.data_labels
    d_.show_value = True
    d_.position = XL_LABEL_POSITION.OUTSIDE_END
    d_.font.size = Pt(18)
    d_.font.color.rgb = rgb(W)
chart_fonts(ch, ea="Pretendard Black", latin="Anton")
cc, _, vy, _ = bar_geom(CX, CY, CWd, CH, PL, 3, 70, 470)
for i, (_, a_, b_) in enumerate(CAT):
    g = (b_ / a_ - 1) * 100
    c_ = K if i == 1 else W
    text(s, cc(i) - 0.8, vy(max(a_, b_)) - 0.78, 1.6, 0.26, P(f"+{g:.1f}%", S(A8, 13, c_, spc=0.4), a="c"))
src(s, "2026E = 1~10월 실적 + 11~12월 전망 · 합계 960억 원(2025년 780억 원) · 출처: 랠리나인 경영지원실(가상)")

# ═════════════════════════ 17 인용 (하프톤 볼) ═════════════════════════
s = data_slide(L_DV, 3, "[04 데이터 · 버밀리언] 인용 쇼피스 — 왼쪽 Pretendard Black 50pt 인용 3줄, 오른쪽은 하프톤 도트로 그린 공(Q3 패턴 코드)이 화면 밖으로 잘려 나간다. "
                "인용은 3줄 이하, 출처는 이름 · 직함 · 맥락 순. 공의 이음매 선은 배경색으로 도트를 가른다.")
X0b, Y0b, RB = 11.2, 3.72, 3.15
lx_, ly_ = -0.62, -0.70


def ball_d(cx, cy):
    nx, ny = (cx - X0b) / RB, (cy - Y0b) / RB
    rr = nx * nx + ny * ny
    if rr > 1:
        return 0
    nz = math.sqrt(1 - rr)
    b = max(0.0, lx_ * nx + ly_ * ny + 0.36 * nz)
    return 0.05 + 0.28 * min(1.0, b / 0.95)


pat_dots(s, X0b - RB, Y0b - RB, 2 * RB, 2 * RB, W, 0.38, ball_d, keep=lambda cx, cy: cx + 0.2 < 13.05)
box(s, X0b - RB, Y0b - RB, 2 * RB, 2 * RB, line=W, lw=1.0, shape="oval")
SEAM = 5.5
line(s, X0b, Y0b - RB, X0b, Y0b + RB, V, w=SEAM)
line(s, X0b - RB, Y0b, X0b + 1.85, Y0b, V, w=SEAM)
for sgn in (-1,):
    ccx, rr2 = X0b + sgn * 1.55 * RB, 1.18 * RB
    pts = []
    for a in range(-70, 71, 5):
        px = ccx - sgn * rr2 * math.cos(math.radians(a))
        py = Y0b + rr2 * math.sin(math.radians(a))
        if (px - X0b) ** 2 + (py - Y0b) ** 2 <= RB * RB * 1.0005:
            pts.append((px, py))
    if len(pts) > 2:
        poly(s, pts, line=V, lw=SEAM, closed=False)
big(s, M - 0.05, 2.62, 2.0, ("“", an(150)))
title(s, "코트에서 세 시간을\n버티는 옷이면,\n거리에선 하루를 버틴다.", 50, bx=(M, 2.30, 7.4, 2.6), spc=-2.0)
rule(s, M, 5.30, M + 0.9, 5.30, W, 4)
text(s, M, 5.48, 6.5, 0.32, P("강도윤", kb(16)))
text(s, M, 5.82, 6.8, 0.5, P("NIGHT COURT 리그 2026 시즌 MVP · 랠리나인 앰배서더 · COURT TEST 3라운드 참가", bd(11.5, f="med"), ls=1.3))

# ═════════════════════════ 18 간지 Q4 (지그재그) ═════════════════════════
s = D.slide(L_DIV, notes="[02 포스터 · 쿼터 간지] Q4 간지 — 패턴 코드 '지그재그'. 상단 1/3을 흰 지그재그 띠 4줄이 좌우 블리드로 가로지른다. Q 번호는 좌하 300pt, 섹션명은 우측. "
            "띠의 진폭 0.28in·주기 1.3in를 지켜 다른 장의 지그재그와 같은 리듬을 유지한다.")
bg(s, color=B)
for i in range(4):
    zig_band(s, 0, SW, 1.30 + i * 0.62, 0.28, 1.3, 0.22, W, clip=(0, 0, SW, SH))
text(s, M, 0.40, 5.0, 0.24, P("QUARTER 04 / 04", lab(9.5)))
big(s, 0.55, 6.68, 5.6, ("Q4", an(300)))
title(s, "THE GOAL", 60, bx=(6.6, 3.98, 6.0, 1.05), spc=0, f=AN)
text(s, 6.63, 5.06, 6.0, 0.36, P("2027년 목표와 다음 경기", bd(18, f="bold")))
text(s, 6.63, 5.70, 6.0, 0.28, P([("19 ", lab(10.5)), ("목표 1,200억     ", bd(10.5)), ("20 ", lab(10.5)), ("다음 경기", bd(10.5))]))

# ═════════════════════════ 19 목표 큰 숫자 ═════════════════════════
s = data_slide(L_DV, 4, "[04 데이터 · 버밀리언] 목표 쇼피스 — 배경 전체에 톤온톤 지그재그(Q4 패턴 코드), 거대 숫자 1개 + 작은 단위, 오른쪽 '게임 플랜' 3행(현재 → 목표). "
                "숫자는 반드시 덱 앞쪽 차트의 목표값과 같아야 한다(여기서는 06장 2027T 1,200).")
yc = 0.30
s.shapes.title._element.getparent().remove(s.shapes.title._element)
while yc < SH:
    zig_band(s, 0, 13.083, yc, 0.26, 1.3, 0.15, VD, clip=(0, 0.78, 13.083, 6.72))
    yc += 0.62
text(s, M, 0.95, 4.0, 0.26, P("2027 TARGET · 연간 매출", lab(11, spc=2.5)))
n12 = fit("1,200", AN, 7.4, 300)
w12 = tw("1,200", an(n12))
big(s, 0.50, 5.30, w12 + 0.3, ("1,200", an(n12)))
big(s, 0.50 + w12 + 0.1, 5.30, 1.6, ("억 원", kb(44, spc=-1)))
text(s, M, 6.05, 8.2, 0.34, P("SS27 540억 원 + FW27 660억 원  ·  2026E 960억 원 대비 +25%", bd(15, f="bold")))
GX = 9.75
text(s, GX, 1.62, 2.9, 0.24, P("GAME PLAN", lab(9.5)))
GP = [("자사몰 비중", "45", "50", "%"), ("플래그십", "3", "5", "곳"), ("리그 등록자", "21.2", "35", "만 명")]
for i, (k_, a_, b_, u_) in enumerate(GP):
    y = 1.98 + i * 1.18
    rule(s, GX, y, R, y)
    text(s, GX, y + 0.16, 2.9, 0.28, P(k_, bd(12.5, f="bold")))
    big(s, GX - 1.2, y + 1.0, 4.12, [(a_ + " → ", an(26)), (b_, an(48)), (" " + u_, bd(12, f="bold"))], a="r")
rule(s, GX, 1.98 + 3 * 1.18, R, 1.98 + 3 * 1.18)
src(s, "2027 목표는 이사회 승인 전 잠정치 · 2026E 기준값은 06·16장과 같다 · 출처: 랠리나인 경영지원실(가상)")

# ═════════════════════════ 20 마무리 ═════════════════════════
s = D.slide(L_COVER, notes="[01 포스터 · 표지/마무리] 마무리 — 4패턴 타일이 하단 39%를 가로 띠로 채워 표지 스와치를 다시 조립한다. 상단에 Anton 2줄 클로징과 다음 일정 1개. "
            "타일 순서(줄무늬 → 체커 → 도트 → 지그재그)는 쿼터 순서와 같아야 한다.")
TY0, TG = 4.62, 0.1
tw_ = (SW - 3 * TG) / 4
for i, kind in enumerate(("stripe", "checker", "dot", "zig")):
    swatch(s, kind, i * (tw_ + TG), TY0, tw_ + (0.01 if i == 3 else 0), SH - TY0, bgc=V if kind == "zig" else None)
text(s, M, 0.40, 6.0, 0.24, P("RALLY NINE  ·  FINAL WHISTLE", lab(9.5)))
cs2 = fit("ON COURT.", AN, 7.6, 150)
cap2 = 0.859 * cs2 / 72
big(s, 0.60, 4.25 - cap2 - 0.12, 8.0, ("SEE YOU", an(cs2)))
big(s, 0.60, 4.25, 8.0, ("ON COURT.", an(cs2)))
text(s, 8.95, 1.55, 3.7, 0.24, P("NEXT GAME", lab(9.5)))
big(s, 8.92, 2.55, 3.8, ("02.20 SAT", an(44)))
text(s, 8.95, 2.70, 3.7, 0.3, P("DROP 01 · NIGHT RUNNER 2 · 10:00", S(A7, 11, W, spc=1.0)))
rule(s, 8.95, 3.18, R, 3.18)
text(s, 8.95, 3.30, 3.7, 0.62, P("파트너 문의는 랠리나인 리테일팀으로.\n바이어 샘플은 1월 둘째 주에 발송한다.", bd(11.5, f="med"), ls=1.4))

# ═════════════════════════ 저장 ═════════════════════════
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "agenda-lineup", "divider-stripe", "statement", "process-steps", "hero-bar-chart", "big-number",
         "divider-checker", "roster-table", "fixture-timeline", "matrix-2x2", "split-versus", "divider-dots",
         "line-chart", "funnel", "donut-and-bars", "quote-halftone", "divider-zigzag", "target-number", "closing"]
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 7, 6, 12, 17, 19], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"built {len(D.prs.slides)} slides, warn={len(WARN)}")
