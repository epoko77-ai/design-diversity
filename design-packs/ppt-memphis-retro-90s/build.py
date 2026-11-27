# -*- coding: utf-8 -*-
"""ppt-memphis-retro-90s — renewal v5 네이티브 템플릿 (19장).
장르: 가상 팝업 컬처 페스티벌 '스퀴글 서울'의 시즌 3 런칭 + 파트너(협찬) 제안서.
시그니처 모티프: 스퀴글 리본 — 잉크 외곽선 + 하드 오프셋 섀도를 단 원색 물결 띠.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 잉크/크림 혼합 명도 단계) ─────────────────
CREAM, INK = "F4ECD8", "1A1A1A"
PINK, CYAN, YEL, VIO, ORA = "FF3B7F", "00B5C9", "FFC400", "7C4DFF", "FF5722"
MUT = "5B5953"     # 잉크 70% + 크림 30%
FNT = "878379"     # 잉크 50% + 크림 50%
SHADE = "E4DCC9"   # 크림 92% + 잉크 8% (면 구분용)
MUTD = "A8A295"    # 잉크 바탕 위 보조 텍스트 (크림 65%)
INK2 = "302F2D"    # 잉크 바탕 위 패널
SEC = {1: PINK, 2: CYAN, 3: VIO}

THEME = {
    "name": "Memphis Retro 90s",
    "colors": {"dk1": INK, "lt1": CREAM, "dk2": MUT, "lt2": SHADE, "accent1": PINK, "accent2": CYAN,
               "accent3": YEL, "accent4": VIO, "accent5": ORA, "accent6": FNT,
               "hlink": VIO, "folHlink": PINK},
    "major": "Archivo Black", "minor": "Poppins",
}

# ── 폰트 키: Archivo Black(디스플레이) + Poppins(본문·캡션), 한글은 Pretendard ─────
DISP = "archivo-900"                                         # Archivo Black + Pretendard Black
FACE["head"] = (FACE[DISP][0], False, FACE[DISP][2], "xbold")  # Archivo Black + Pretendard ExtraBold
HEAD = "head"
B4, B5, B6, B7 = "poppins-400", "poppins-500", "poppins-600", "poppins-700"

# ── 그리드: 12열, 좌우 0.7in, 거터 0.2in ──────────────────────────────
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


def cap(size=8, c=MUT, spc=1.4, f=B6):
    return S(f, size, c, spc=spc)


T_TITLE = S(HEAD, 26, INK, spc=-0.6)
T_TITLE_D = S(HEAD, 26, CREAM, spc=-0.6)
T_SRC, T_SRCB = S(B4, 7.5, MUT), S(B6, 7.5, INK)

D = Deck(THEME)
D.prs.core_properties.title = "90s 멤피스 레트로 — 팝업 페스티벌 시즌 런칭·파트너 제안 템플릿"
D.prs.core_properties.author = "design-diversity"


def theme_fonts(prs, major, minor):
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, (lat, ea) in (("majorFont", major), ("minorFont", minor)):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


theme_fonts(D.prs, ("Archivo Black", "Pretendard ExtraBold"), ("Poppins", "Pretendard"))

LO_COVER, LO_BODY, LO_DIV, LO_INK, LO_BLANK = ("01 표지 · 포스터", "02 본문 · 크림", "03 간지 · 컬러필드",
                                               "04 본문 · 잉크", "05 빈 화면 · 크림")
D.keep_layouts({0: LO_COVER, 1: LO_BODY, 2: LO_DIV, 5: LO_INK, 6: LO_BLANK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def strip_ph(lo, keep=()):
    for ph in list(lo.placeholders):
        if ph.placeholder_format.type not in keep:
            ph._element.getparent().remove(ph._element)


def invert_clrmap(lo):
    sl = lo._element
    old = sl.find(qn("p:clrMapOvr"))
    if old is not None:
        sl.remove(old)
    ov = etree.SubElement(sl, qn("p:clrMapOvr"))
    m = etree.SubElement(ov, qn("a:overrideClrMapping"))
    for k, v in (("bg1", "dk1"), ("tx1", "lt1"), ("bg2", "dk2"), ("tx2", "lt2"), ("accent1", "accent1"),
                 ("accent2", "accent2"), ("accent3", "accent3"), ("accent4", "accent4"), ("accent5", "accent5"),
                 ("accent6", "accent6"), ("hlink", "hlink"), ("folHlink", "folHlink")):
        m.set(k, v)


# ═════════════════════════ 멤피스 로컬 헬퍼 (kit 제안 후보) ═════════════════════════
def _eff(dist_pt, color):
    eff = etree.Element(qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    for k, v in (("blurRad", "0"), ("dist", str(int(dist_pt * 12700))), ("dir", "2700000"),
                 ("algn", "tl"), ("rotWithShape", "0")):
        sh.set(k, v)
    etree.SubElement(sh, qn("a:srgbClr")).set("val", color)
    return eff


def _put_eff(spPr, dist_pt, color):
    """spPr 자식 순서 xfrm→geom→fill→ln→effectLst 를 지켜 하드 섀도 삽입."""
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    eff = _eff(dist_pt, color)
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addnext(eff)
        return
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:pattFill", "a:prstGeom", "a:custGeom", "a:xfrm"):
        el = spPr.find(qn(tag))
        if el is not None:
            el.addnext(eff)
            return
    spPr.insert(0, eff)


def shadow(shape, dist=6, color=INK):
    """하드 오프셋 섀도(블러 0, 45°, 불투명) — 멤피스 시그니처."""
    _put_eff(shape._element.spPr, dist, color)
    return shape


def ser_shadow(ser, dist=5, color=INK):
    """계열 spPr에만 하드 섀도(점 단위 dPt에는 넣지 않는다 — 색은 계열로 나눈다)."""
    _put_eff(ser._element.find(qn("c:spPr")), dist, color)


def del_label(ser, idx):
    """계열 수준 라벨 중 한 점만 숨김(c:dLbl delete — PowerPoint 표준 구조)."""
    dls = ser._element.find(qn("c:dLbls"))
    d = etree.Element(qn("c:dLbl"))
    etree.SubElement(d, qn("c:idx")).set("val", str(idx))
    etree.SubElement(d, qn("c:delete")).set("val", "1")
    n = len(dls.findall(qn("c:dLbl")))
    dls.insert(n, d)


def round_cap(shape):
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is not None:
        ln.set("cap", "rnd")
        etree.SubElement(ln, qn("a:round"))
    return shape


def rect(s, x, y, w, h, fill, line=INK, lw=2.25, sh=6, shc=INK, shape="rect", rot=0, **kw):
    b = box(s, x, y, w, h, fill=fill, line=line, lw=lw, shape=shape, rot=rot, **kw)
    if sh:
        shadow(b, sh, shc)
    return b


def ribbon(s, x0, x1, cy, amp, wl, thick, fill, line=INK, lw=2.25, phase=0.0, angle=0.0, sh=6, shc=INK, step=0.03):
    """스퀴글 리본: 물결 중심선의 법선 방향으로 두께를 준 닫힌 띠(곡률 반경 ≥ 두께/2 확인)."""
    k = 2 * math.pi / wl
    assert amp * k * k <= 2.0 / thick + 1e-6, f"ribbon cusp: amp={amp} wl={wl} thick={thick}"
    n = max(8, int((x1 - x0) / step))
    top, bot = [], []
    xm = (x0 + x1) / 2
    ca, sa = math.cos(math.radians(angle)), math.sin(math.radians(angle))
    for i in range(n + 1):
        x = x0 + (x1 - x0) * i / n
        y = cy + amp * math.sin(k * (x - x0) + phase)
        d = amp * k * math.cos(k * (x - x0) + phase)
        nl = math.hypot(d, 1.0)
        nx, ny = -d / nl, 1.0 / nl
        for arr, sg in ((top, -1), (bot, 1)):
            px, py = x + sg * nx * thick / 2, y + sg * ny * thick / 2
            rx = xm + (px - xm) * ca - (py - cy) * sa
            ry = cy + (px - xm) * sa + (py - cy) * ca
            arr.append((rx, ry))
    shp = poly(s, top + bot[::-1], fill=fill, line=line, lw=lw)
    if sh:
        shadow(shp, sh, shc)
    return shp


def squiggle(s, x0, x1, cy, amp, wl, color, lw=2.0, phase=0.0, step=0.01):
    """선형 스퀴글(작은 변주 — 밑줄·바닥글)."""
    k = 2 * math.pi / wl
    n = max(8, int((x1 - x0) / step))
    pts = [(x0 + (x1 - x0) * i / n, cy + amp * math.sin(k * (x1 - x0) * i / n + phase)) for i in range(n + 1)]
    return round_cap(poly(s, pts, line=color, lw=lw, closed=False))


def zigzag(s, x, y, w, h, n, color, lw=2.0):
    pts = [(x + w * i / (2 * n), y + (h if i % 2 else 0)) for i in range(2 * n + 1)]
    return poly(s, pts, line=color, lw=lw, closed=False)


def dots(s, x, y, cols, rows, pitch, d, color):
    for r in range(rows):
        for c in range(cols):
            box(s, x + c * pitch, y + r * pitch, d, d, fill=color, shape="oval")


def stripes(s, x, y, w, h, pitch, color, lw=1.5):
    """사각 영역 안의 45° 사선 줄무늬('/' 방향)."""
    d = pitch
    while d < w + h - 1e-6:
        if d <= w:
            x1, y1 = x + d, y
        else:
            x1, y1 = x + w, y + d - w
        if d <= h:
            x2, y2 = x, y + d
        else:
            x2, y2 = x + d - h, y + h
        line(s, x1, y1, x2, y2, color, lw)
        d += pitch


def arc_pts(cx_, cy_, r, a0, a1, n=48):
    return [(cx_ + r * math.cos(math.radians(a0 + (a1 - a0) * i / n)),
             cy_ + r * math.sin(math.radians(a0 + (a1 - a0) * i / n))) for i in range(n + 1)]


def halfdisc(s, cx_, cy_, r, a0, fill, line=INK, lw=2.25, sh=6, shc=INK):
    """반원판. a0=180 → 위쪽 반원(지름이 아래)."""
    shp = poly(s, arc_pts(cx_, cy_, r, a0, a0 + 180), fill=fill, line=line, lw=lw)
    if sh:
        shadow(shp, sh, shc)
    return shp


def tri(s, pts, fill, line=INK, lw=2.25, sh=5, shc=INK):
    shp = poly(s, pts, fill=fill, line=line, lw=lw)
    if sh:
        shadow(shp, sh, shc)
    return shp


def terrazzo(s, x, y, w, h, n, seed, colors=(PINK, CYAN, YEL, VIO, ORA, INK), smin=0.07, smax=0.2):
    rnd = random.Random(seed)
    placed = []
    tries = 0
    while len(placed) < n and tries < n * 40:
        tries += 1
        r = rnd.uniform(smin, smax)
        px, py = rnd.uniform(x + r, x + w - r), rnd.uniform(y + r, y + h - r)
        if any(math.hypot(px - qx, py - qy) < r + qr + 0.06 for qx, qy, qr in placed):
            continue
        placed.append((px, py, r))
        k = rnd.choice((3, 3, 4))
        a0 = rnd.uniform(0, 360)
        pts = []
        for j in range(k):
            a = math.radians(a0 + 360 * j / k + rnd.uniform(-25, 25))
            rr = r * rnd.uniform(0.6, 1.0)
            pts.append((px + rr * math.cos(a), py + rr * math.sin(a)))
        poly(s, pts, fill=colors[len(placed) % len(colors)])


def dtext(s, x, y, w, h, runs, back, d=0.07, a="l", ls=0.9):
    """미스레지스트레이션 이중 인쇄 — 같은 글자를 오프셋 색으로 한 번 더 깐다."""
    back_runs = [(t, dict(st, c=back)) for t, st in runs]
    text(s, x + d, y + d, w, h, P(back_runs, a=a, ls=ls), wrap=False, check=False)
    return text(s, x, y, w, h, P(runs, a=a, ls=ls), wrap=False, check=False)


def sticker(s, x, y, w, h, label, fill=YEL, color=INK, rot=-5, size=8.5, sub=None):
    paras = [P(label, S(DISP, size, color, spc=1.0), a="c", ls=1.0)]
    if sub:
        paras.append(P(sub, S(B6, size - 1.5, color), a="c", ls=1.1, sb=1))
    b = rect(s, x, y, w, h, fill, lw=1.75, sh=4, rot=rot, paras=paras, inset=0.05, inset_tb=0.02, check=False)
    return b


def kicker(s, sec, label, dark=False, lab_c=None):
    c = SEC[sec]
    box(s, ML, 0.56, 0.14, 0.14, fill=c, line=None if dark else INK, lw=1.0)
    t = CREAM if dark else INK
    text(s, ML + 0.25, 0.5, 7.5, 0.26, P([(f"0{sec}   ", S(DISP, 9, t, spc=0.6)), (label, cap(8, lab_c or (MUTD if dark else MUT), 1.6))]),
         wrap=False, check=False)


def source(s, src, dark=False, c=None):
    paras = []
    for ln in src.split("\n"):
        k, v = ln.split(":", 1)
        paras.append(P([(k + ":", S(B6, 7.5, CREAM if dark else INK)), (v, S(B4, 7.5, c or (MUTD if dark else MUT)))], ls=1.2))
    text(s, ML, 6.42, span(9), 0.44, paras)


def body(title, sec, label, notes, dark=False, src=None, tw=None):
    s = D.slide(LO_INK if dark else LO_BODY, notes)
    st = T_TITLE_D if dark else T_TITLE
    fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.04))
    _check_fit(P(title, st, ls=1.04), tw or span(9), 0.98, label="title")
    kicker(s, sec, label, dark)
    if src:
        source(s, src, dark)
    return s


def dlabel_ea(ser, ea="Pretendard ExtraBold"):
    for el in ser._element.iter(qn("a:defRPr")):
        for t in ("a:ea", "a:cs"):
            e2 = el.find(qn(t))
            if e2 is None:
                e2 = etree.SubElement(el, qn(t))
            e2.set("typeface", ea)


def N1(v):
    return f"{v:.1f}"


# ═════════════════════════ 레이아웃 ═════════════════════════
bg(D.prs.slide_master, CREAM)

lo = D.layouts[LO_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 4.5, span(7), 0.95, 34, HEAD, INK,
                  spc=-1.0, ls=1.0, prompt="표지 제목 — 시즌·목적 한 줄")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 5.42, span(7), 0.42, 14, B5, MUT,
                  ls=1.3, prompt="기간 · 장소 · 규모")

lo = D.layouts[LO_BODY]
strip_ph(lo, keep=(PP_PLACEHOLDER.TITLE,))
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.86, span(9), 0.98, 26, HEAD, INK, spc=-0.6, ls=1.04,
                  prompt="결론을 한 문장으로 (최대 2줄)")

lo = D.layouts[LO_DIV]
bg(lo, PINK)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.2, span(6), 1.05, 60, DISP, INK, spc=-1.5, ls=1.0,
                  prompt="장 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 2.38, span(5), 1.0, 14, B5, INK, ls=1.4,
                  prompt="이 장의 결론 1~2문장")

lo = D.layouts[LO_INK]
bg(lo, INK)
invert_clrmap(lo)
strip_ph(lo, keep=(PP_PLACEHOLDER.TITLE,))
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.86, span(9), 0.98, 26, HEAD, CREAM, spc=-0.6, ls=1.04,
                  prompt="결론을 한 문장으로 (최대 2줄)")

# 바닥글 크롬 — 워드마크 · 캡션 · 미니 스퀴글 · 쪽 번호 원
sc = D.scratch()
for lname, t, m, sq in ((LO_BODY, INK, MUT, PINK), (LO_INK, CREAM, MUTD, CYAN),
                        (LO_DIV, INK, INK, INK), (LO_BLANK, INK, INK, INK)):
    D.move_to_layout(text(sc, ML, 6.99, 1.8, 0.22, P("SQUIGGLE SEOUL ’27", S(DISP, 8, t, spc=0.4)), wrap=False, check=False), lname)
    D.move_to_layout(text(sc, ML + 1.72, 7.005, 4.2, 0.2, P("SEASON 3  ·  PARTNER DECK  ·  2026.12", cap(6.5, m, 1.4)),
                          wrap=False, check=False), lname)
    D.move_to_layout(squiggle(sc, CR - 1.12, CR - 0.56, 7.1, 0.045, 0.19, sq, 1.5), lname)
    D.move_to_layout(box(sc, CR - 0.36, 6.93, 0.36, 0.36, fill=YEL, line=INK, lw=1.25, shape="oval"), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.36, 7.035, 0.36, 0.2, S(DISP, 8.5, INK), align="ctr"), lname)

N_SL = []


def note(name):
    N_SL.append(name)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide(LO_COVER, notes="[레이아웃 01 표지 · 포스터] 워드마크 'SQUIGGLE / SEOUL'은 텍스트 상자 두 겹(앞 글자 + 오프셋 잉크 글자)이므로 두 상자를 함께 고치세요. "
            "오른쪽 구성(옐로 원·핑크 스퀴글 리본·시안 반원·바이올렛 삼각형)은 덱의 시그니처이니 크기만 조정하고, 제목·부제는 플레이스홀더에 씁니다.")
note("cover")
# 구성 — 오른쪽 60%
circ = rect(s, 7.85, 1.05, 5.0, 5.0, YEL, lw=3.0, sh=8, shape="oval")
dots(s, 11.05, 1.95, 5, 4, 0.22, 0.075, INK)
halfdisc(s, 12.25, 7.5, 1.75, 180, CYAN, lw=3.0, sh=8)
tri(s, [(11.65, 1.25), (12.2, 0.32), (12.85, 1.18)], VIO, lw=2.5, sh=6)
shadow(box(s, 12.42, 1.42, 0.72, 0.72, fill=ORA, line=INK, lw=2.25), 5)
stripes(s, 12.42, 1.42, 0.72, 0.72, 0.15, INK, 1.5)
box(s, 12.42, 1.42, 0.72, 0.72, line=INK, lw=2.25)
ribbon(s, 7.0, 14.2, 4.95, 0.32, 2.1, 0.5, PINK, lw=3.0, angle=-24, sh=8)
# 워드마크
text(s, ML, 0.56, 6.2, 0.22, P("NORIDOSI PRESENTS   ·   POP-UP CULTURE FESTIVAL", cap(8.5, INK, 2.2)), wrap=False, check=False)
text(s, 0.55, 0.92, 11, 2.2, P("SQUIGGLE", S(DISP, 128, INK, spc=-3), ls=0.9), wrap=False, check=False)
dtext(s, 0.55, 2.55, 8, 2.2, [("SEOUL", S(DISP, 128, PINK, spc=-3))], INK, d=0.09)
sticker(s, 7.32, 2.8, 1.55, 0.62, "SEASON 3", fill=CYAN, rot=8, size=10, sub="58 DAYS · SUMMER")
fill_tf(s.shapes.title.text_frame, P("시즌 3 런칭 & 파트너 제안", S(HEAD, 34, INK, spc=-1.0)))
fill_tf(s.placeholders[1].text_frame, P("2027.07.03 – 08.29  ·  성수동 옛 물류창고 6,800㎡  ·  58일", S(B5, 14, MUT)))
meta = [("PRESENTED BY", "㈜놀이도시 파트너십팀"), ("DATE", "2026.12.07"), ("REPLY BY", "2026.12.15")]
for i, (k, v) in enumerate(meta):
    x = ML + [0, 2.55, 4.3][i]
    text(s, x, 6.36, 2.4, 0.18, P(k, cap(7, FNT, 1.6)), wrap=False, check=False)
    text(s, x, 6.56, 2.4, 0.26, P(v, S(B6, 10.5, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 라인업(목차) — 잉크
# ════════════════════════════════════════════════════════════════════
s = body("세 무대, 30분이면 충분합니다", 1, "LINE-UP  ·  오늘의 순서", dark=True,
         notes="[레이아웃 04 본문 · 잉크 — 라인업 목차] 페스티벌 라인업 포스터처럼 장 번호를 크게, 장 제목과 한 줄 요약을 옆에 둡니다. "
               "장 번호 색은 장 색 코드(01 핑크 · 02 시안 · 03 바이올렛)와 같아야 하며, 오른쪽 쪽 범위는 실제 덱에 맞게 고치세요.")
note("lineup-contents")
rows = [("01", PINK, "지난 여름", "18.6만 명이 놀다 간 42일 — 누가 왔고, 무엇을 했고, 무엇을 남겼나", "P.04 – 09"),
        ("02", CYAN, "이번 여름", "6,800㎡ 다섯 존, 58일 일정, 매출 78억 원 계획", "P.10 – 13"),
        ("03", VIO, "같이 놀 파트너", "세 등급 12개사, 21억 원 — 무엇을 얻고 어떻게 참여하나", "P.14 – 18")]
y0 = 2.12
for i, (n, c, t, d, p) in enumerate(rows):
    y = y0 + i * 1.32
    text(s, ML - 0.05, y - 0.12, 2.0, 1.2, P(n, S(DISP, 72, c, spc=-3)), wrap=False, check=False)
    text(s, cx(2) + 0.1, y + 0.08, span(4), 0.6, P(t, S(HEAD, 30, CREAM, spc=-0.8)), wrap=False, check=False)
    text(s, cx(2) + 0.1, y + 0.66, span(6), 0.3, P(d, S(B4, 11, MUTD)), check=False)
    text(s, cx(9), y + 0.2, span(2) - 0.2, 0.3, P(p, S(DISP, 11, CREAM, spc=0.6), a="r"), wrap=False, check=False)
    line(s, ML, y + 1.18, cx(11) - 0.2, y + 1.18, "4A4845", 0.75, dash="dot")
text(s, cx(2) + 0.1, y0 + 3 * 1.32 + 0.05, span(6), 0.3,
     P([("+  ", S(DISP, 11, YEL)), ("마무리 — 연락처와 회신 일정  ", S(B6, 11, CREAM)), ("P.19", S(DISP, 9, MUTD, spc=0.6))]),
     wrap=False, check=False)
halfdisc(s, 13.333, 3.6, 1.15, 90, PINK, line=CREAM, lw=2.0, sh=0)
dots(s, 12.15, 5.15, 3, 5, 0.22, 0.07, CREAM)
tri(s, [(12.0, 1.0), (12.62, 1.0), (12.62, 0.38)], YEL, line=CREAM, lw=1.5, sh=0)

# ════════════════════════════════════════════════════════════════════
# 03 선언 — 한 문장
# ════════════════════════════════════════════════════════════════════
s = D.slide(LO_BLANK, notes="[레이아웃 05 빈 화면 · 크림 — 선언] 한 문장 임팩트 장. 핵심 단어 하나만 옐로 마커 + 핑크 스퀴글 밑줄로 강조합니다. "
            "문장은 2줄 이내, 아래 두 단락은 행사 소개와 숫자 요약입니다. 마커 상자 폭은 단어 길이에 맞춰 조정하세요.")
note("manifesto")
kicker(s, 1, "ABOUT  ·  스퀴글 서울은")
st_big = S(DISP, 74, INK, spc=-2.5)
w_noli = text_fit_w([P("놀이", st_big)])
box(s, ML - 0.04, 2.72, w_noli + 0.1, 0.78, fill=YEL)
text(s, ML, 1.3, 9.5, 2.5, P("줄 서는 시간까지\n놀이가 되는 곳.", st_big, ls=1.0), wrap=False, check=False)
squiggle(s, ML, ML + w_noli + 0.05, 3.72, 0.07, 0.36, PINK, 4.5)
line(s, ML, 4.5, cx(9) - 0.2, 4.5, INK, 2.25)
text(s, ML, 4.68, span(4), 1.5, P("스퀴글 서울은 매년 여름 성수동 옛 물류창고를 놀이터로 바꾸는 팝업 컬처 페스티벌입니다. "
                                  "볼풀, 터널, 아케이드, 마켓이 한 동선으로 이어지고, 입장부터 퇴장까지 모든 장면이 사진이 됩니다.",
                                  S(B4, 11.5, INK), ls=1.5))
facts = [("2025", "시즌 1 — 4주, 6.2만 명"), ("2026", "시즌 2 — 6주, 18.6만 명"), ("2027", "시즌 3 — 58일, 목표 30만 명")]
for i, (k, v) in enumerate(facts):
    y = 4.7 + i * 0.5
    text(s, cx(5), y, 1.0, 0.3, P(k, S(DISP, 15, INK)), wrap=False, check=False)
    text(s, cx(5) + 1.05, y + 0.06, span(3) + 0.4, 0.3, P(v, S(B6, 11, INK)), wrap=False, check=False)
    line(s, cx(5), y + 0.44, cx(9) - 0.2, y + 0.44, INK, 0.75, dash="dot")
# 장식 — 오른쪽 위 크롭된 시안 원 + 도트 + 삼각형 + 지그재그
rect(s, 10.35, -1.25, 3.9, 3.9, CYAN, lw=3.0, sh=8, shape="oval")
dots(s, 10.55, 3.05, 6, 3, 0.24, 0.08, INK)
tri(s, [(11.2, 5.55), (12.55, 5.05), (12.25, 6.3)], VIO, lw=2.5, sh=6)
zigzag(s, 10.1, 4.2, 1.9, 0.26, 5, ORA, 3.5)

# ════════════════════════════════════════════════════════════════════
# 04 간지 01 — 핑크 컬러필드
# ════════════════════════════════════════════════════════════════════


def divider(color, num, title, desc, items, notes, name, num_xy, num_c, num_back, txt=INK, mut=None, tpos=None):
    s = D.slide(LO_DIV, notes=notes)
    note(name)
    bg(s, color)
    nx, ny, nsz = num_xy
    dtext(s, nx, ny, 9.5, 7.0, [(num, S(DISP, nsz, num_c, spc=-12))], num_back, d=0.13, ls=0.8)
    tx = tpos if tpos is not None else ML
    t_ph, b_ph = s.shapes.title, s.placeholders[1]
    if tpos is not None:
        for ph, yy, hh in ((t_ph, 1.2, 1.05), (b_ph, 2.38, 1.0)):
            ph.left, ph.top, ph.width, ph.height = E(tx), E(yy), E(CR - tx), E(hh)
    fill_tf(t_ph.text_frame, P(title, S(DISP, 60, txt, spc=-1.5)))
    fill_tf(b_ph.text_frame, P(desc, S(B5, 14, txt), ls=1.4))
    text(s, tx, 0.56, 4, 0.22, P(f"PART {num} / 03", S(DISP, 9, txt, spc=1.6)), wrap=False, check=False)
    yy = 3.95
    line(s, tx, yy, tx + span(4), yy, txt, 2.0)
    for p_, t_ in items:
        text(s, tx, yy + 0.1, 0.5, 0.24, P(p_, S(DISP, 10, txt)), wrap=False, check=False)
        text(s, tx + 0.55, yy + 0.09, span(4) - 0.55, 0.26, P(t_, S(B6, 11, txt)), wrap=False, check=False)
        yy += 0.4
        line(s, tx, yy, tx + span(4), yy, txt, 0.75, dash="dot")
    return s


s = divider(PINK, "01", "지난 여름", "2026 시즌 2 — 42일 동안 18.6만 명이 다녀갔습니다. 누가 왔고, 무엇을 했고, 무엇을 남겼나.",
            [("05", "18.6만 명"), ("06", "주간 입장객 6주"), ("07", "누가 왔나 — 관객 구성"), ("08", "무엇을 했나 — 여정 퍼널"), ("09", "무엇을 남겼나 — 목소리")],
            "[레이아웃 03 간지 · 컬러필드] 장마다 배경 색을 장 색 코드로 바꿉니다(01 핑크 · 02 시안 · 03 바이올렛). 거대 숫자는 오프셋 이중 인쇄(앞 잉크 + 뒤 크림) 텍스트 상자 두 개이며 화면 밖으로 잘리게 둡니다. "
            "하단 스퀴글 리본은 시그니처 모티프 — 색만 바꿔 쓰세요.", "section-divider-01",
            (5.55, -0.35, 470), INK, CREAM)
ribbon(s, -0.4, 13.8, 6.42, 0.17, 1.9, 0.34, YEL, lw=2.5, sh=6)

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 — 18.6만
# ════════════════════════════════════════════════════════════════════
s = body("시즌 2는 42일 동안 18.6만 명을 불러 모았다 — 시즌 1의 3배", 1, "RECAP  ·  누적 입장객",
         src="주: 유료·초대권 입장 합계, 같은 날 재입장 제외. 시즌 1(2025, 4주) 6.2만 명\n출처: ㈜놀이도시 티켓 시스템(가상), 2026.08.21 마감 기준",
         notes="[레이아웃 02 본문 · 크림 — 큰 숫자] 쇼피스 장. 숫자는 핑크 + 잉크 오프셋 이중 인쇄, 단위 '만 명'은 숫자의 1/4 크기로 대비합니다. "
               "오른쪽 근거 3줄은 숫자 하나를 받치는 증거이며, 숫자를 바꾸면 세 줄과 각주를 함께 고치세요.")
note("big-number")
ST_BN = S(DISP, 240, PINK, spc=-9)
dtext(s, 0.42, 1.7, 9.0, 4.2, [("18.6", ST_BN)], INK, d=0.11)
text(s, 0.42 + text_fit_w([P("18.6", ST_BN)]) + 0.12, 4.2, 2.2, 1.0, P("만 명", S(DISP, 54, INK, spc=-1.5)), wrap=False, check=False)
squiggle(s, 0.75, 7.0, 5.62, 0.075, 0.42, INK, 3.5)
fx = cx(9) + 0.1
facts = [("3.0", "배", "시즌 1(6.2만 명) 대비 — 운영일은 4주에서 6주로 1.5배"),
         ("4,429", "명", "일평균 입장객 — 18.6만 명 ÷ 42일"),
         ("9,820", "명", "일 최다 — 8월 15일(토) 광복절")]
line(s, fx, 2.2, CR, 2.2, INK, 2.25)
for i, (n, u, d) in enumerate(facts):
    y = 2.32 + i * 1.32
    text(s, fx, y, span(3), 0.6, P([(n, S(DISP, 34, INK, spc=-1)), (" " + u, S(HEAD, 13, INK))]), wrap=False, check=False)
    text(s, fx, y + 0.66, span(3) - 0.1, 0.5, P(d, S(B4, 9, MUT), ls=1.35))
    if i < 2:
        line(s, fx, y + 1.22, CR, y + 1.22, INK, 0.75, dash="dot")
terrazzo(s, 10.3, 0.35, 2.3, 1.0, 9, 7)

# ════════════════════════════════════════════════════════════════════
# 06 히어로 차트 — 주간 입장객 (네이티브 막대)
# ════════════════════════════════════════════════════════════════════
s = body("6주 내내 방문객이 늘었고, 마지막 주에는 첫 주의 1.9배가 왔다", 1, "RECAP  ·  WEEKLY VISITORS",
         src="주: 주간 입장객(만 명), 유료·초대권 합계, 같은 날 재입장 제외. 1주차 = 7.11–7.17\n출처: ㈜놀이도시 티켓 시스템(가상)",
         notes="[레이아웃 02 본문 · 크림 — 히어로 막대] 네이티브 막대 차트 — 우클릭 > 데이터 편집. 색마다 계열 하나(오픈기 시안 · 확산기 옐로 · 피크 바이올렛 · 최고 주 핑크, 겹침 100)이므로 막대 색을 바꾸려면 값을 해당 계열 열로 옮기세요. "
               "막대 외곽선 2.25pt + 하드 섀도는 차트 서식에 들어 있습니다. 국면 브래킷·말풍선은 도형이니 값을 바꾸면 위치를 맞추세요.")
note("hero-column-chart")
wk = [2.1, 2.6, 3.0, 3.4, 3.6, 3.9]
assert abs(sum(wk) - 18.6) < 1e-9
cats = ["1주차\n7.11–17", "2주차\n7.18–24", "3주차\n7.25–31", "4주차\n8.01–07", "5주차\n8.08–14", "6주차\n8.15–21"]
PHASES = [("오픈기", [0, 1], CYAN), ("확산기", [2, 3], YEL), ("피크", [4], VIO), ("최고 주", [5], PINK)]
cd = CategoryChartData()
cd.categories = cats
for nm_, idxs, _ in PHASES:
    cd.add_series(nm_, [wk[i] if i in idxs else None for i in range(6)], number_format='0.0')
CX, CY, CWd, CH = ML, 1.98, span(9) + 0.3, 4.38
PL = (0.0, 0.2, 1.0, 0.66)
VMAX = 4.6
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, INK, face=B6, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 9, line=INK, lw=2.5, face=B6)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 67, 100
for k_, (_, _, c) in enumerate(PHASES):
    ser = pl.series[k_]
    fill_of(ser.format, c, line=INK, lw=2.25)
    ser_shadow(ser, 6)
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = '0.0"만"', False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.color.rgb, dl.font.name = Pt(22), rgb(INK), "Archivo Black"
chart_fonts(ch, ea="Pretendard SemiBold", latin="Poppins SemiBold")
for ser in pl.series:
    dlabel_ea(ser)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 6, 67, VMAX)
# 국면 브래킷
for (a, b, lab, c) in ((0, 1, "오픈기", CYAN), (2, 3, "확산기", YEL), (4, 5, "피크", VIO)):
    yb = CY + 0.18
    x1, x2 = cc(a) - bw_ / 2, cc(b) + bw_ / 2
    line(s, x1, yb + 0.3, x2, yb + 0.3, INK, 1.5)
    line(s, x1, yb + 0.3, x1, yb + 0.42, INK, 1.5)
    line(s, x2, yb + 0.3, x2, yb + 0.42, INK, 1.5)
    box(s, x1, yb + 0.02, 0.15, 0.15, fill=c, line=INK, lw=1.0)
    text(s, x1 + 0.22, yb - 0.02, 2.0, 0.24, P([(lab, S(B7, 10, INK)), (f"   W{a+1}–W{b+1}", cap(7.5, MUT, 1.2))]),
         wrap=False, check=False)
# 말풍선 주석
text(s, cc(2) - 0.85, CY + 0.72, 1.7, 0.46, [P("+15%  vs 2주차", S(DISP, 11, INK), a="c"),
                                              P("인플루언서 나이트(7.25) 직후", S(B5, 8, MUT), a="c", sb=1)], check=False)
sticker(s, cc(5) - 0.68, vy(1.75), 1.36, 0.52, "PEAK WEEK", fill=YEL, rot=-6, size=8.5, sub="일 최다 9,820명")
# 오른쪽 합계 패널
rx, rw = cx(9) + 0.45, CR - cx(9) - 0.45
line(s, rx, 2.2, CR, 2.2, INK, 2.25)
text(s, rx, 2.32, rw, 0.2, P("SEASON 2 TOTAL", cap(7.5, MUT, 1.6)), wrap=False, check=False)
text(s, rx, 2.52, rw, 0.7, P([("18.6", S(DISP, 40, INK, spc=-1.5)), ("만 명", S(HEAD, 14, INK))]), wrap=False, check=False)
text(s, rx, 3.28, rw, 0.5, P("6주 합계 = 2.1 + 2.6 + 3.0 + 3.4 + 3.6 + 3.9", S(B4, 8.5, MUT), ls=1.35))
line(s, rx, 3.86, CR, 3.86, INK, 0.75, dash="dot")
text(s, rx, 3.98, rw, 0.6, P([("1.9", S(DISP, 28, INK, spc=-1)), ("배", S(HEAD, 12, INK))]), wrap=False, check=False)
text(s, rx, 4.56, rw, 0.5, P("6주차 3.9만 ÷ 1주차 2.1만 — 오픈 후 매주 평균 13% 증가", S(B4, 8.5, MUT), ls=1.35))
line(s, rx, 5.14, CR, 5.14, INK, 0.75, dash="dot")
text(s, rx, 5.26, rw, 0.9, P("주말이 주간 입장의 52%. 시즌 3는 평일 야간 프로그램 ‘나이트 스퀴글’로 평일 비중을 높인다.",
                             S(B5, 8.5, INK), ls=1.4))
dots(s, 11.25, 0.42, 6, 3, 0.22, 0.07, INK)

# ════════════════════════════════════════════════════════════════════
# 07 관객 — 도넛 (잉크)
# ════════════════════════════════════════════════════════════════════
s = body("방문객 83%가 20–30대 — 평균 94분을 머물렀다", 1, "RECAP  ·  AUDIENCE", dark=True,
         src="주: 현장 QR 설문 n=3,412(2026.07.11–08.21). 체류 시간은 입·퇴장 태그 기준 평균. 연령은 응답자 기준\n출처: ㈜놀이도시 방문객 조사(가상)",
         notes="[레이아웃 04 본문 · 잉크 — 도넛 + 근거 열] 네이티브 도넛(3조각 이하) — 데이터 편집으로 비율을 바꿉니다. 조각 사이 틈은 잉크 3pt 외곽선입니다. "
               "도넛 바깥 라벨과 가운데 숫자는 도형이므로 비율을 바꾸면 함께 고치세요. 오른쪽은 큰 숫자 1개 + 근거 3줄 구조입니다.")
note("audience-donut")
ages = [("20대", 54, PINK), ("30대", 29, CYAN), ("기타", 17, YEL)]
assert sum(a[1] for a in ages) == 100
cd = CategoryChartData()
cd.categories = [a[0] for a in ages]
cd.add_series("연령 구성(%)", [a[1] for a in ages])
DX, DY, DS = 1.75, 2.08, 3.8
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9, CREAM, face=B6, plot_layout=(0.04, 0.04, 0.92, 0.92))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "56")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
ser = ch.plots[0].series[0]
for i, (_, _, c) in enumerate(ages):
    fill_of(ser.points[i].format, c, line=INK, lw=4.0)
chart_fonts(ch)
ccx, ccy, R = DX + DS / 2, DY + DS / 2, DS * 0.92 / 2
text(s, ccx - 1.2, ccy - 0.55, 2.4, 0.7, P("83%", S(DISP, 44, CREAM, spc=-1.5), a="c"), wrap=False, check=False)
text(s, ccx - 1.2, ccy + 0.2, 2.4, 0.3, P("20–30대", S(B6, 11, MUTD), a="c"), wrap=False, check=False)
acc = 0
for name, v, c in ages:
    mid = (acc + v / 2) / 100 * 360 - 90
    acc += v
    ex, ey = ccx + (R + 0.12) * math.cos(math.radians(mid)), ccy + (R + 0.12) * math.sin(math.radians(mid))
    right = math.cos(math.radians(mid)) >= 0
    lx = ex + (0.35 if right else -0.35)
    line(s, ex, ey, lx, ey, CREAM, 1.0)
    tx_ = lx + 0.06 if right else lx - 1.0
    text(s, tx_, ey - 0.26, 0.94, 0.52, [P(f"{v}%", S(DISP, 18, c), a="l" if right else "r"),
                                        P(name, S(B6, 9, CREAM), a="l" if right else "r")], check=False)
# 오른쪽 — 큰 숫자 + 근거
rx = cx(6) + 0.3
text(s, rx, 2.0, 3, 0.2, P("AVERAGE STAY", cap(7.5, MUTD, 1.6)), wrap=False, check=False)
text(s, rx - 0.04, 2.15, 5, 1.4, P([("94", S(DISP, 96, YEL, spc=-4)), ("분", S(HEAD, 26, YEL))]), wrap=False, check=False)
text(s, rx + 3.05, 2.6, span(3) + 0.4, 0.8, P("시즌 1(61분)보다 33분 길다. 다섯 개 존 중 평균 3.4개를 거쳤다.", S(B5, 10, CREAM), ls=1.45))
aud = [("68", "%", "여성 응답자 비율"), ("2.4", "명", "평균 동반 인원 — 친구 61% · 연인 24% · 가족 15%"),
       ("41", "%", "현장 사진을 SNS에 올린 비율 — 7.6만 명, 게시물 9.4만 건")]
yy = 3.72
for n, u, d in aud:
    line(s, rx, yy, CR, yy, "4A4845", 0.75)
    text(s, rx, yy + 0.12, 1.5, 0.5, P([(n, S(DISP, 24, CREAM, spc=-0.8)), (u, S(HEAD, 11, CREAM))]), wrap=False, check=False)
    text(s, rx + 1.6, yy + 0.22, CR - rx - 1.6, 0.4, P(d, S(B4, 10, MUTD), ls=1.3))
    yy += 0.8
dots(s, 12.15, 0.4, 3, 3, 0.2, 0.065, CREAM)
halfdisc(s, 13.333, 6.15, 0.75, 90, ORA, line=CREAM, lw=2.0, sh=0)

# ════════════════════════════════════════════════════════════════════
# 08 여정 퍼널 — 계단 막대
# ════════════════════════════════════════════════════════════════════
s = body("입장객 10명 중 4명이 사진을 올렸고, 2명은 다시 왔다", 1, "RECAP  ·  VISITOR JOURNEY",
         src="주: 시즌 2 입장객 18.6만 명 기준 단계별 인원(중복 제외). 재방문 = 시즌 중 2회 이상 입장\n출처: 티켓·POS 데이터, 현장 QR 설문(가상)",
         notes="[레이아웃 02 본문 · 크림 — 계단 막대 퍼널] 막대 폭 = 단계 인원 비율(입장 = 6.0in = 100%). 계단은 왼쪽 정렬, 중앙 정렬 금지. "
               "강조 단계 1개(SNS 인증)만 핑크이고, 오른쪽 열은 각 단계에서 파트너가 만나는 접점입니다. 값을 바꾸면 막대 폭을 비율대로 조정하세요.")
note("journey-funnel")
fun = [("입장", "ENTRY", 18.6, CYAN, "게이트 네이밍 · 웰컴 샘플"),
       ("3개 존 이상 체험", "PLAY", 15.1, YEL, "존 체험 부스 · 미션 스탬프"),
       ("SNS 인증", "SHARE", 7.6, PINK, "포토 스팟 브랜딩 — 게시물 9.4만 건"),
       ("굿즈·F&B 구매", "BUY", 7.1, ORA, "콜라보 굿즈 · 시그니처 음료"),
       ("재방문", "RETURN", 4.3, VIO, "재방문 리워드 쿠폰 · 멤버십")]
bx, bmax, bh, bgap, by0 = 2.75, 6.0, 0.62, 0.2, 2.25
text(s, ML, 1.96, 2, 0.2, P("STAGE", cap(7.5, MUT, 1.6)), wrap=False, check=False)
text(s, bx, 1.96, 3, 0.2, P("인원 (만 명)", cap(7.5, MUT, 1.2)), wrap=False, check=False)
text(s, 8.85, 1.96, 0.9, 0.2, P("입장 대비", cap(7.5, MUT, 1.2), a="r"), wrap=False, check=False)
text(s, 10.1, 1.96, 2.5, 0.2, P("PARTNER TOUCHPOINT", cap(7.5, MUT, 1.6)), wrap=False, check=False)
for i, (k, e, v, c, tp) in enumerate(fun):
    y = by0 + i * (bh + bgap)
    pct = v / 18.6 * 100
    w = bmax * v / 18.6
    text(s, ML, y + 0.06, 2.0, 0.3, P(k, S(B7, 12, INK)), wrap=False, check=False)
    text(s, ML, y + 0.36, 2.0, 0.2, P(e, cap(7, MUT, 1.6)), wrap=False, check=False)
    rect(s, bx, y, w, bh, c, lw=2.25, sh=5)
    text(s, bx + 0.12, y + 0.13, 1.5, 0.4, P(N1(v), S(DISP, 17, CREAM if c == VIO else INK)), wrap=False, check=False)
    text(s, 8.75, y + 0.1, 1.0, 0.45, P(f"{pct:.0f}%", S(DISP, 20, INK, spc=-0.5), a="r"), wrap=False, check=False)
    text(s, 10.1, y + 0.17, 2.55, 0.3, P(tp, S(B5, 9.5, INK)), check=False)
    line(s, 10.1, y + bh + bgap / 2, CR, y + bh + bgap / 2, INK, 0.5, dash="dot") if i < 4 else None
zigzag(s, 11.4, 0.5, 1.2, 0.2, 4, CYAN, 3.0)

# ════════════════════════════════════════════════════════════════════
# 09 인용 — 옐로 필드
# ════════════════════════════════════════════════════════════════════
s = D.slide(LO_BLANK, notes="[레이아웃 05 빈 화면 · 크림 → 배경 옐로 — 인용] 슬라이드 배경을 옐로로 바꾼 인용 장. 거대 따옴표는 핑크 + 잉크 오프셋 이중 인쇄 텍스트입니다. "
            "주 인용은 3줄 이내, 오른쪽 아래 보조 인용은 파트너 목소리. 응답자 정보는 실명 대신 속성으로만 적습니다.")
note("pull-quote")
bg(s, YEL)
kicker(s, 1, "VOICES  ·  방문객과 파트너의 말")
dtext(s, 0.45, 0.9, 3.5, 4.0, [("“", S(DISP, 330, PINK))], INK, d=0.1, ls=0.8)
text(s, cx(3), 1.75, span(8), 2.6, P("줄 서는 동안에도\n사진을 찍게 되는 곳은\n처음이었어요.", S(DISP, 44, INK, spc=-1.5), ls=1.12), check=False)
line(s, cx(3), 4.45, cx(3) + 0.9, 4.45, INK, 3.0)
text(s, cx(3), 4.58, span(5), 0.5, [P("방문객 설문 자유 응답 · 27세 · 시즌 2 재방문객", S(B6, 10.5, INK)),
                                     P("VISITOR SURVEY, N=3,412", cap(7, INK, 1.6), sb=2)], check=False)
rect(s, cx(8) + 0.3, 4.95, CR - cx(8) - 0.3, 1.3, CREAM, lw=2.25, sh=6,
     paras=[P("“3주 차부터 샘플이 모자랐습니다. 시즌 3는 부스를 두 배로 잡고 싶어요.”", S(B6, 10.5, INK), ls=1.4),
            P("시즌 2 음료 파트너 브랜드 매니저", cap(7, MUT, 1.0), sb=4)], anchor="m", inset=0.18, inset_tb=0.1)
terrazzo(s, 10.2, 0.4, 2.45, 1.7, 11, 21)
stripes(s, ML, 5.55, 1.3, 0.85, 0.16, INK, 2.0)

# ════════════════════════════════════════════════════════════════════
# 10 간지 02 — 시안
# ════════════════════════════════════════════════════════════════════
s = divider(CYAN, "02", "이번 여름", "2027 시즌 3 — 6,800㎡에 다섯 개의 존, 58일. 목표 입장객 30만 명, 매출 78억 원.",
            [("11", "다섯 개의 존 — 조닝 맵"), ("12", "58일까지의 일정"), ("13", "매출 계획과 파트너 비중")],
            "[레이아웃 03 간지 · 컬러필드 → 배경 시안] 두 번째 간지는 숫자를 왼쪽에서 잘라 내고 제목을 오른쪽으로 옮겨 01 간지와 배치를 바꿉니다. "
            "숫자 상자·리본 위치를 그대로 두고 장 제목과 목록만 고치세요.", "section-divider-02",
            (-0.95, 0.75, 470), INK, CREAM, tpos=cx(7) + 0.1)
ribbon(s, 6.2, 14.0, 0.62, 0.15, 1.7, 0.3, PINK, lw=2.5, angle=-3, sh=6)
tri(s, [(cx(7) + 0.1, 6.5), (cx(7) + 0.75, 5.45), (cx(7) + 1.4, 6.5)], YEL, lw=2.5, sh=6)
dots(s, cx(9) + 0.3, 5.7, 7, 3, 0.24, 0.08, INK)

# ════════════════════════════════════════════════════════════════════
# 11 조닝 맵 — 다이어그램 + 표
# ════════════════════════════════════════════════════════════════════
s = body("6,800㎡를 다섯 존으로 — 모든 동선이 파트너 스테이지를 지나 출구로 간다", 2, "SEASON 3  ·  ZONING MAP",
         src="주: 개략도(축척 없음). 존별 체류는 시즌 2 유사 존 실측 평균, 합계 94분 = 시즌 2 평균 체류와 같음\n출처: ㈜놀이도시 공간기획팀 기본설계안 v2(가상)",
         notes="[레이아웃 02 본문 · 크림 — 조닝 맵] 평면도는 도형으로 그렸습니다. 존 하나 = 도형 하나(원·리본·사각·반원)이고 동선은 점선 화살표입니다. "
               "오른쪽 표는 네이티브 표로 면적 합계가 6,800㎡가 되도록 맞추세요. 존 색은 표의 존 칸 색과 같아야 합니다.")
note("zoning-map")
PX0, PY0, PW0, PH0 = ML, 2.1, 7.0, 4.15
rect(s, PX0, PY0, PW0, PH0, SHADE, lw=3.0, sh=7)
# A 볼룸
rect(s, 0.95, 2.3, 1.45, 1.45, PINK, lw=2.25, sh=4, shape="oval",
     paras=[P("A", S(DISP, 18, INK), a="c", ls=1.0), P("핑크 볼룸", S(B7, 9, INK), a="c")], inset=0.02, inset_tb=0.0)
# C 아케이드
cbx = rect(s, 2.7, 2.3, 2.25, 1.2, YEL, lw=2.25, sh=4)
for r_ in range(2):
    for c_ in range(5):
        box(s, 3.62 + c_ * 0.25, 2.47 + r_ * 0.3, 0.16, 0.2, line=INK, lw=1.0)
text(s, 2.82, 2.42, 0.8, 0.9, [P("C", S(DISP, 18, INK), ls=1.0), P("아케이드", S(B7, 9, INK))], check=False)
# D 마켓
rect(s, 5.3, 2.3, 2.2, 2.35, ORA, lw=2.25, sh=4)
text(s, 5.45, 2.42, 1.9, 0.9, [P("D", S(DISP, 18, INK), ls=1.0), P("마켓 · 굿즈 & F&B", S(B7, 9, INK))], check=False)
stripes(s, 5.3, 3.55, 2.2, 1.1, 0.2, INK, 1.25)
box(s, 5.3, 3.55, 2.2, 1.1, line=INK, lw=2.25)
# B 터널 — 시그니처 리본
ribbon(s, 0.95, 4.95, 4.3, 0.2, 1.7, 0.46, CYAN, lw=2.25, sh=4)
text(s, 1.0, 4.84, 3.0, 0.3, P([("B  ", S(DISP, 12, INK)), ("스퀴글 터널", S(B7, 9, INK))]), wrap=False, check=False)
# E 스테이지
halfdisc(s, 3.65, 6.25, 1.3, 180, VIO, lw=2.25, sh=0)
text(s, 2.75, 5.38, 1.8, 0.7, [P("E", S(DISP, 18, CREAM), a="c", ls=1.0), P("파트너 스테이지", S(B7, 9, CREAM), a="c")], check=False)
# 기타
box(s, 5.65, 5.15, 1.85, 0.9, line=INK, lw=1.25, dash="dash",
    paras=[P("보관함 · 화장실 · 동선", S(B5, 8, INK), a="c"), P("600㎡", S(DISP, 9, INK), a="c")], inset=0.04)
# 동선
line(s, 0.35, 4.3, 0.92, 4.3, INK, 3.0, tail="triangle")
text(s, 0.1, 3.98, 0.6, 0.22, P("IN", S(DISP, 9, INK)), wrap=False, check=False)
line(s, 5.0, 4.3, 5.27, 4.3, INK, 1.5, dash="dash", tail="triangle")
line(s, 1.67, 3.78, 1.67, 4.05, INK, 1.5, dash="dash", head="triangle")
line(s, 3.8, 3.53, 3.8, 4.03, INK, 1.5, dash="dash", head="triangle")
line(s, 5.55, 4.68, 5.55, 5.0, INK, 1.5, dash="dash")
line(s, 5.55, 5.0, 4.85, 5.62, INK, 1.5, dash="dash", tail="triangle")
line(s, 2.45, 5.62, 0.92, 5.62, INK, 1.5, dash="dash")
line(s, 0.92, 5.62, 0.35, 5.62, INK, 3.0, tail="triangle")
text(s, 0.1, 5.3, 0.6, 0.22, P("OUT", S(DISP, 9, INK)), wrap=False, check=False)
# 표
zones = [("A", PINK, "핑크 볼룸", 1400, 22, "헤드라이너 네이밍"), ("B", CYAN, "스퀴글 터널", 900, 9, "프렌즈 8사 로고 월"),
         ("C", YEL, "아케이드", 1100, 18, "스테이지 1사"), ("D", ORA, "마켓", 1600, 25, "스테이지 1사 · F&B"),
         ("E", VIO, "파트너 스테이지", 1200, 20, "스테이지 1사 · 쇼케이스")]
assert sum(z[3] for z in zones) + 600 == 6800 and sum(z[4] for z in zones) == 94
tx0 = 8.05
cols = [0.42, 1.38, 0.82, 0.62, CR - tx0 - 3.24]
tb = Table(s, tx0, 2.1, cols, [0.36] + [0.5] * 5 + [0.4, 0.46])
for c_, h_ in enumerate(["", "존", "면적 ㎡", "체류", "파트너 슬롯"]):
    tb.cell(0, c_, P(h_, cap(7.5, MUT, 1.0), a="r" if c_ in (2, 3) else "l"))
for r_, (z, c, nm, a, t, slot) in enumerate(zones, 1):
    tb.cell(r_, 0, P(z, S(DISP, 11, CREAM if c == VIO else INK), a="c"))
    tb.fill(r_, 0, c)
    tb.cell(r_, 1, P(nm, S(B6, 10, INK)))
    tb.cell(r_, 2, P(f"{a:,}", S(DISP, 10, INK), a="r"))
    tb.cell(r_, 3, P(f"{t}분", S(B6, 10, INK), a="r"))
    tb.cell(r_, 4, P(slot, S(B4, 8.5, INK), ls=1.15))
    tb.hline(r_, INK, 0.5)
tb.cell(6, 1, P("동선 · 기타", S(B5, 9.5, MUT)))
tb.cell(6, 2, P("600", S(DISP, 10, MUT), a="r"))
tb.cell(6, 3, P("—", S(B5, 9.5, MUT), a="r"))
tb.cell(6, 4, P("", S(B4, 9, MUT)))
tb.cell(7, 1, P("합계", S(B7, 10.5, INK)))
tb.cell(7, 2, P("6,800", S(DISP, 11, INK), a="r"))
tb.cell(7, 3, P("94분", S(B7, 10.5, INK), a="r"))
tb.cell(7, 4, P("12개사", S(B6, 9, INK)))
tb.hline(0, INK, 2.25)
tb.hline(0, INK, 2.25, side="T")
tb.hline(6, INK, 2.25)
tb.hline(7, INK, 2.25)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 12 타임라인 — 잉크
# ════════════════════════════════════════════════════════════════════
s = body("2월 말까지 파트너를 확정하고, 7월 3일 문을 연다", 2, "SEASON 3  ·  ROADMAP", dark=True,
         src="주: 일정은 2026.12.07 기준 계획. 시공 기간은 공간 임대 계약(2027.06.01–09.10)에 맞춤\n출처: ㈜놀이도시 시즌 3 마스터 플랜(가상)",
         notes="[레이아웃 04 본문 · 잉크 — 타임라인] 굵은 크림 축 1개, 마일스톤은 원색 정원으로 위아래 교차, 현재 시점은 핑크 원 + 옐로 삼각 포인터. "
               "아래 국면 막대는 기간(간트) 표시입니다. 날짜를 바꾸면 x = 시작 + (월 순번 + (일−1)/월 일수) × 1.15in 로 다시 놓으세요.")
note("roadmap-timeline")
TX0, MW, AY = 0.95, 1.15, 3.72
MDAYS = [31, 31, 28, 31, 30, 31, 30, 31, 31, 30]
MNAME = ["DEC", "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP"]


def tx(mi, d):
    return TX0 + (mi + (d - 1) / MDAYS[mi]) * MW


line(s, TX0 - 0.15, AY, TX0 + 10 * MW + 0.1, AY, CREAM, 4.0)
for mi in range(11):
    xx = TX0 + mi * MW
    line(s, xx, AY - 0.07, xx, AY + 0.07, CREAM, 1.5)
ms = [(0, 7, "NOW · 12.07", "파트너 제안 시작", "제안서 발송, 미팅 접수", PINK, "u"),
      (0, 15, "12.15", "1차 회신 마감", "얼리버드 혜택 기준일", CYAN, "d"),
      (2, 26, "02.26", "파트너 계약 마감", "12개사 등급 확정", YEL, "u"),
      (4, 30, "04.30", "공간 설계 확정", "부스 위치·규격 고정", ORA, "d"),
      (5, 17, "05.17", "얼리버드 티켓 오픈", "파트너 노출 시작", CYAN, "u"),
      (6, 10, "06.10", "시공 시작", "6.30 완료", YEL, "d"),
      (7, 3, "07.03", "시즌 3 오픈", "58일 운영 시작", PINK, "u"),
      (7, 31, "07.31", "나이트 스퀴글", "미드시즌 야간 행사", ORA, "d"),
      (8, 29, "08.29", "폐막", "누적 입장 집계", CYAN, "u"),
      (9, 30, "09.30", "성과 리포트", "파트너별 EMV·전환", YEL, "d")]
for mi, d, dt, t, sub, c, side in ms:
    xx = tx(mi, d)
    last = xx > 11.6
    lw_ = 1.6
    if side == "u":
        line(s, xx, AY - 0.2, xx, 3.08, CREAM, 0.75)
        ty = 2.12
    else:
        line(s, xx, AY + 0.2, xx, 4.36, CREAM, 0.75)
        ty = 4.42
    al = "r" if last else "l"
    lx = xx - lw_ + 0.05 if last else xx - 0.05
    text(s, lx, ty, lw_, 0.95, [P(dt, S(DISP, 11, c if c != VIO else CREAM), a=al),
                                P(t, S(B7, 10.5, CREAM), a=al, sb=2), P(sub, S(B4, 8.5, MUTD), a=al, sb=1)], check=False)
    d_ = 0.34 if dt.startswith("NOW") or t == "시즌 3 오픈" else 0.26
    box(s, xx - d_ / 2, AY - d_ / 2, d_, d_, fill=c, line=CREAM, lw=1.75, shape="oval")
nx_ = tx(0, 7)
tri(s, [(nx_ - 0.13, 1.82), (nx_ + 0.13, 1.82), (nx_, 2.05)], YEL, line=None, sh=0)
phases = [((0, 7), (2, 26), "파트너 영업", PINK, INK), ((3, 1), (5, 31), "공동 기획 · 설계", CYAN, INK),
          ((6, 10), (6, 30), "시공", ORA, INK), ((7, 3), (8, 29), "시즌 운영 58일", YEL, INK), ((9, 1), (9, 30), "리포트", VIO, CREAM)]
for (m0, d0), (m1, d1), lab, c, tc in phases:
    x0_, x1_ = tx(m0, d0), tx(m1, d1) + MW / MDAYS[m1]
    w_ = x1_ - x0_
    lab_st = S(B7, 8.5, tc)
    fits = text_fit_w([P(lab, lab_st)]) + 0.16 < w_
    box(s, x0_, 5.5, w_, 0.36, fill=c, paras=P(lab if fits else "", lab_st, a="c") if fits else None, inset=0.03, inset_tb=0)
    if not fits:
        text(s, x0_, 5.9, 1.2, 0.2, P(lab, S(B7, 8, c)), wrap=False, check=False)
for mi in range(10):
    text(s, TX0 + mi * MW, 6.1, MW, 0.2, P(MNAME[mi], cap(7, MUTD, 1.4), a="c"), wrap=False, check=False)
text(s, TX0, 1.62, 1.2, 0.2, P("2026", cap(7, MUTD, 1.4)), wrap=False, check=False)
text(s, TX0 + MW, 1.62, 1.2, 0.2, P("2027", cap(7, MUTD, 1.4)), wrap=False, check=False)
line(s, TX0 + MW, 1.84, TX0 + MW, 1.98, MUTD, 0.75)
line(s, TX0, 1.84, TX0, 1.98, MUTD, 0.75)
zigzag(s, 11.45, 0.5, 1.15, 0.2, 4, YEL, 3.0)

# ════════════════════════════════════════════════════════════════════
# 13 매출 계획 — 누적 막대 + 표
# ════════════════════════════════════════════════════════════════════
s = body("파트너 매출 비중은 시즌마다 커져, 시즌 3에는 전체 매출의 27%가 된다", 2, "SEASON 3  ·  REVENUE PLAN",
         src="주: 억 원, 부가세 제외. 시즌 3는 목표(입장객 30만 명 가정). 영업이익 = 매출 − 공간·콘텐츠·운영·마케팅 비용\n출처: ㈜놀이도시 결산(시즌 1·2), 시즌 3 사업계획(가상)",
         notes="[레이아웃 02 본문 · 크림 — 누적 막대 + 표] 네이티브 누적 막대 — 데이터 편집으로 계열 값을 바꿉니다. 파트너 계열만 핑크(강조), 누적 막대는 섀도 대신 잉크 외곽선만 씁니다. "
               "시즌 1의 작은 조각(굿즈·파트너)은 라벨을 숨겼고 정확한 값은 오른쪽 표가 받칩니다. 막대 위 합계·비중 라벨은 도형입니다.")
note("revenue-stacked")
rev = {"티켓": [8.1, 24.8, 38.4], "굿즈·F&B": [3.2, 11.2, 18.6], "파트너": [1.5, 9.0, 21.0]}
tot = [round(sum(v[i] for v in rev.values()), 1) for i in range(3)]
assert tot == [12.8, 45.0, 78.0]
share = [rev["파트너"][i] / tot[i] * 100 for i in range(3)]
cd = CategoryChartData()
cd.categories = ["시즌 1 · 2025", "시즌 2 · 2026", "시즌 3 · 2027 목표"]
for k_, v_ in rev.items():
    cd.add_series(k_, v_, number_format='0.0')
CX, CY, CWd, CH = ML, 2.0, span(6) + 0.3, 4.3
PL = (0.0, 0.12, 0.82, 0.76)
VMAX = 90
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, INK, face=B6, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 9.5, line=INK, lw=2.5, face=B6)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 90, 100
for k_, c in zip(range(3), (CYAN, YEL, PINK)):
    sr = pl.series[k_]
    fill_of(sr.format, c, line=INK, lw=2.0)
    d_ = sr.data_labels
    d_.show_value = True
    d_.number_format, d_.number_format_is_linked = '0.0', False
    d_.position = XL_LABEL_POSITION.CENTER
    d_.font.size, d_.font.color.rgb, d_.font.name = Pt(13), rgb(INK), "Archivo Black"
del_label(pl.series[1], 0)
del_label(pl.series[2], 0)
chart_fonts(ch, ea="Pretendard SemiBold", latin="Poppins SemiBold")
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 3, 90, VMAX)
for i in range(3):
    text(s, cc(i) - 0.9, vy(tot[i]) - 0.42, 1.8, 0.36, P([(N1(tot[i]), S(DISP, 18, INK, spc=-0.5)), ("억", S(HEAD, 10, INK))], a="c"),
         wrap=False, check=False)
    yp = vy(tot[i] - rev["파트너"][i] / 2)
    line(s, cc(i) + bw_ / 2 + 0.04, yp, cc(i) + bw_ / 2 + 0.17, yp, PINK, 2.0)
    text(s, cc(i) + bw_ / 2 + 0.2, yp - 0.13, 0.9, 0.26, P(f"{share[i]:.1f}%", S(DISP, 10.5, INK)), wrap=False, check=False)
lx_ = CX + 0.05
for k_, c in zip(("티켓", "굿즈·F&B", "파트너"), (CYAN, YEL, PINK)):
    box(s, lx_, 2.06, 0.15, 0.15, fill=c, line=INK, lw=1.0)
    w_ = text_fit_w([P(k_, S(B6, 9, INK))])
    text(s, lx_ + 0.22, 2.02, w_ + 0.1, 0.22, P(k_, S(B6, 9, INK)), wrap=False, check=False)
    lx_ += 0.22 + w_ + 0.35
text(s, lx_ + 0.1, 2.03, 2.5, 0.22, P("오른쪽 숫자 = 파트너 비중", cap(7.5, MUT, 0.8)), wrap=False, check=False)
# 표
tx0 = cx(7) + 0.2
cols = [1.48, 1.08, 1.08, CR - tx0 - 3.64]
tb = Table(s, tx0, 2.1, cols, [0.5] + [0.44] * 7)
for c_, h_ in enumerate(["억 원", "시즌 1", "시즌 2", "시즌 3 목표"]):
    tb.cell(0, c_, P(h_, S(B7, 9.5, INK) if c_ else cap(7.5, MUT, 1.0), a="r" if c_ else "l"))
rows_t = [("입장객(만 명)", [6.2, 18.6, 30.0], N1, False), ("티켓", rev["티켓"], N1, False), ("굿즈·F&B", rev["굿즈·F&B"], N1, False),
          ("파트너", rev["파트너"], N1, True), ("매출 합계", tot, N1, False), ("파트너 비중", share, lambda v: f"{v:.1f}%", True),
          ("영업이익", [-1.1, 5.5, 14.0], lambda v: ("−" + N1(-v)) if v < 0 else N1(v), False)]
assert abs((45.0 - 39.5) - 5.5) < 1e-9 and abs((78.0 - 64.0) - 14.0) < 1e-9
for r_, (k_, vals, fmt, hot) in enumerate(rows_t, 1):
    bold = k_ in ("매출 합계", "영업이익")
    tb.cell(r_, 0, P(k_, S(B7 if (bold or hot) else B5, 10, INK)))
    for c_, v in enumerate(vals, 1):
        tb.cell(r_, c_, P(fmt(v), S(DISP if (bold or hot or c_ == 3) else B5, 10.5, INK), a="r"))
    tb.hline(r_, INK, 0.5)
for c_ in range(4):
    tb.fill(4, c_, PINK)
tb.hline(0, INK, 2.25, side="T")
tb.hline(0, INK, 2.25)
tb.hline(4, INK, 2.25)
tb.hline(7, INK, 2.25)
tb.finalize()
text(s, tx0, 5.75, CR - tx0, 0.5, P("파트너 매출 9.0억 → 21.0억, 2.3배. 시즌 3 영업이익률 17.9%(시즌 2 12.2%).", S(B6, 9.5, INK), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 14 간지 03 — 바이올렛
# ════════════════════════════════════════════════════════════════════
s = divider(VIO, "03", "같이 놀 파트너", "세 등급 12개사, 21억 원. 무엇을 얻고, 어떻게 참여하나.",
            [("15", "카테고리 우선순위"), ("16", "세 등급과 혜택"), ("17", "4.2배 — 시즌 2 성과"), ("18", "참여까지 다섯 걸음")],
            "[레이아웃 03 간지 · 컬러필드 → 배경 바이올렛] 바이올렛 위에서는 글자를 크림으로 바꿉니다(잉크 대비 부족). 거대 숫자는 아래로 잘려 나가게 두고, "
            "오렌지 스퀴글 리본이 숫자 뒤를 지나갑니다.", "section-divider-03",
            (5.3, 1.35, 470), CREAM, INK, txt=CREAM)
r_ = ribbon(s, 4.6, 14.2, 3.0, 0.24, 2.2, 0.42, ORA, lw=2.5, angle=-8, sh=6)
to_back(r_)
terrazzo(s, cx(4), 0.45, 1.9, 0.95, 7, 33, colors=(YEL, CYAN, PINK, CREAM, ORA))

# ════════════════════════════════════════════════════════════════════
# 15 매트릭스 2×2
# ════════════════════════════════════════════════════════════════════
s = body("음료·뷰티·포토가 오른쪽 위에 모였다 — 헤드라이너와 스테이지는 이 셋에서 찾는다", 3, "PARTNERS  ·  CATEGORY FIT",
         src="주: 관심도 = 시즌 2 설문 ‘다음 시즌에 보고 싶은 브랜드 카테고리’ 5점 척도 평균(n=3,412). 체험 적합도 = 공간기획팀 평가(현장 체험 가능성, 5점)\n출처: ㈜놀이도시 방문객 조사·내부 평가(가상)",
         notes="[레이아웃 02 본문 · 크림 — 매트릭스 2×2] 사분면 4색은 의미 고정: 핑크 = 핵심 유치, 옐로 = 노출형, 시안 = 체험형 기회, 크림 음영 = 보류. "
               "점은 도형(크림 원 + 잉크 외곽선 + 하드 섀도)으로, 좌표 = 축 시작 + (점수 − 1) / 4 × 축 길이. 오른쪽 열은 등급 배정 결론입니다.")
note("partner-matrix")
MX, MY, MWd, MHt = 1.3, 2.1, 6.3, 4.05
qx, qy = MX + MWd / 2, MY + MHt / 2
for (x_, y_, c, lab, sub) in ((MX, MY, YEL, "노출형", "FRIENDS"), (qx, MY, PINK, "핵심 유치", "HEADLINER · STAGE"),
                              (MX, qy, SHADE, "보류", "NEXT SEASON"), (qx, qy, CYAN, "체험형 기회", "STAGE")):
    box(s, x_, y_, MWd / 2, MHt / 2, fill=c, line=INK, lw=2.25)
    right = x_ > MX
    text(s, x_ + 0.14 if not right else x_ + MWd / 2 - 2.34, y_ + 0.1 if y_ == MY else y_ + MHt / 2 - 0.5, 2.2, 0.42,
         [P(lab, S(B7, 10, INK), a="r" if right else "l"), P(sub, cap(6.5, INK, 1.2), a="r" if right else "l")], check=False)
line(s, qx, MY - 0.1, qx, MY + MHt + 0.1, INK, 3.5)
line(s, MX - 0.1, qy, MX + MWd + 0.1, qy, INK, 3.5)
text(s, MX, MY + MHt + 0.08, MWd, 0.22, P("체험 적합도 →   현장에서 직접 해볼 수 있는가", cap(7.5, INK, 1.0), a="r"), wrap=False, check=False)
text(s, MX - 2.33, qy - 0.11, 4.0, 0.22, P("방문객 관심도 →", cap(7.5, INK, 1.0), a="c"), wrap=False, check=False, rot=270)
pts = [("음료", 4.5, 4.3, "r"), ("뷰티", 4.15, 4.0, "l"), ("포토·카메라", 3.65, 4.55, "l"), ("게임", 4.25, 3.35, "r"),
       ("식품", 3.35, 3.65, "l"), ("패션", 2.35, 4.0, "r"), ("모빌리티", 3.6, 2.25, "r"), ("가전", 2.6, 2.1, "r"), ("핀테크", 1.75, 2.6, "r")]
for nm, xv, yv, side in pts:
    px_ = MX + (xv - 1) / 4 * MWd
    py_ = MY + MHt - (yv - 1) / 4 * MHt
    d_ = 0.3
    b_ = box(s, px_ - d_ / 2, py_ - d_ / 2, d_, d_, fill=CREAM, line=INK, lw=2.0, shape="oval")
    shadow(b_, 3.5)
    st_ = S(B7, 9.5, INK)
    w_ = text_fit_w([P(nm, st_)]) + 0.06
    text(s, px_ + 0.22 if side == "r" else px_ - 0.22 - w_, py_ - 0.12, w_, 0.24, P(nm, st_, a="l" if side == "r" else "r"),
         wrap=False, check=False)
rx = cx(8) + 0.1
tiers = [("HEADLINER", PINK, "1사", "음료 또는 뷰티", "관심도 4.0 이상 · 체험 4.0 이상 — 볼룸 네이밍을 걸 수 있는 브랜드"),
         ("STAGE", CYAN, "3사", "포토·게임·식품", "부스 60㎡ 안에서 손으로 해볼 수 있는 체험이 있는 카테고리"),
         ("FRIENDS", YEL, "8사", "패션 외 노출형", "체험보다 노출·샘플링이 맞는 카테고리 — 로고 월과 굿즈백")]
yy = 2.1
for k_, c, n_, who, why in tiers:
    box(s, rx, yy + 0.04, 0.15, 0.15, fill=c, line=INK, lw=1.0)
    text(s, rx + 0.25, yy, 2.0, 0.24, P([(k_, S(DISP, 10, INK, spc=1.0)), ("   " + n_, S(B6, 9.5, MUT))]), wrap=False, check=False)
    text(s, rx, yy + 0.32, CR - rx, 0.34, P(who, S(HEAD, 15, INK, spc=-0.3)), wrap=False, check=False)
    text(s, rx, yy + 0.72, CR - rx, 0.5, P(why, S(B4, 9, MUT), ls=1.35))
    yy += 1.38
    if k_ != "FRIENDS":
        line(s, rx, yy - 0.14, CR, yy - 0.14, INK, 0.75, dash="dot")

# ════════════════════════════════════════════════════════════════════
# 16 파트너 등급 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("파트너는 세 등급 12개사 — 합계 21억 원 규모로 모집한다", 3, "PARTNERS  ·  TIERS",
         src="주: 금액은 부가세 제외, 현물 협찬은 시가의 70%로 환산. 예상 노출 = 현장 입장객 30만 명 × 접점 수 + SNS 도달(시즌 2 실측 기반)\n출처: ㈜놀이도시 파트너십팀(가상)",
         notes="[레이아웃 02 본문 · 크림 — 등급 비교표] 네이티브 표. 등급 머리 칸 색은 매트릭스 사분면 색과 같습니다(핑크·시안·옐로). "
               "표 뒤 잉크 사각형은 하드 섀도이므로 표 크기를 바꾸면 함께 맞추세요. 금액 합계(1×8.0 + 3×3.0 + 8×0.5 = 21.0억)가 맞는지 확인합니다.")
note("tier-table")
tiers_t = [("HEADLINER", "헤드라이너", PINK, 1, 8.0), ("STAGE", "스테이지", CYAN, 3, 3.0), ("FRIENDS", "프렌즈", YEL, 8, 0.5)]
assert abs(sum(n * p for _, _, _, n, p in tiers_t) - 21.0) < 1e-9
cols = [2.35, 3.19, 3.19, 3.19]
rh = [0.62, 0.4, 0.4, 0.4, 0.46, 0.4, 0.4, 0.46, 0.4]
TBX, TBY = ML, 2.0
box(s, TBX + 0.09, TBY + 0.09, sum(cols), sum(rh), fill=INK)
tb = Table(s, TBX, TBY, cols, rh)
for r_ in range(len(rh)):
    for c_ in range(4):
        tb.fill(r_, c_, CREAM)
tb.cell(0, 0, P("등급", cap(7.5, MUT, 1.2)), ml=0.14)
for c_, (en, ko, c, n, p) in enumerate(tiers_t, 1):
    tb.cell(0, c_, [P(en, S(DISP, 13, INK, spc=1.2), ls=1.0), P(ko, S(B6, 9, INK))], ml=0.14)
    tb.fill(0, c_, c)
body_rows = [("모집 규모", ["1사", "3사", "8사"]),
             ("참여 금액 (사당)", ["8.0억 원", "3.0억 원", "0.5억 원"]),
             ("등급 합계", ["8.0억 원", "9.0억 원", "4.0억 원"]),
             ("현장 공간", ["핑크 볼룸 네이밍 + 스테이지 쇼케이스", "체험 부스 60㎡ (C·D·E 존 중 1)", "터널 로고 월 · 샘플링 데스크"]),
             ("굿즈 콜라보", ["시그니처 굿즈 2종", "1종", "굿즈백 인서트"]),
             ("SNS 콘텐츠", ["공식 계정 8편 + 크리에이터 3팀", "공식 계정 4편", "합동 2편"]),
             ("데이터 리포트", ["주간 + 시즌 종합 (존별 체류·전환)", "시즌 종합", "요약본"]),
             ("예상 노출", ["1,200만 회", "사당 400만 회", "사당 80만 회"])]
for r_, (k_, vals) in enumerate(body_rows, 1):
    tb.cell(r_, 0, P(k_, S(B7, 10, INK)), ml=0.14)
    for c_, v in enumerate(vals, 1):
        num = r_ in (1, 2, 3, 8)
        tb.cell(r_, c_, P(v, S(DISP, 12, INK) if num else S(B5, 10, INK), ls=1.15), ml=0.14)
    tb.hline(r_, INK, 0.5)
tb.hline(0, INK, 2.25)
tb.hline(3, INK, 2.25)
for r_ in range(len(rh)):
    tb.border(r_, 0, "L", INK, 2.25)
    tb.border(r_, 3, "R", INK, 2.25)
    for c_ in (1, 2):
        tb.border(r_, c_, "R", INK, 0.75)
tb.hline(0, INK, 2.25, side="T")
tb.hline(len(rh) - 1, INK, 2.25)
tb.finalize()
sticker(s, 10.55, 0.62, 2.05, 0.66, "EARLY BIRD", fill=ORA, rot=-5, size=10, sub="12.15까지 회신 시 굿즈 1종 추가")
text(s, ML, 6.1, 9, 0.28, P([("합계  ", cap(7.5, MUT, 1.4)), ("12개사 · 21.0억 원", S(DISP, 11, INK)),
                             ("  = 시즌 3 매출 계획 78.0억 원의 26.9%", S(B6, 9.5, INK))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 17 4.2배 — 오렌지 필드 + 가로 막대
# ════════════════════════════════════════════════════════════════════
s = D.slide(LO_BLANK, notes="[레이아웃 05 빈 화면 · 크림 → 배경 오렌지 — 큰 숫자 + 비교 막대] 쇼피스 장. 숫자 '4.2'와 단위 '배'는 크기를 5배 이상 대비합니다. "
            "오른쪽 가로 막대는 네이티브 차트(데이터 편집 가능)로 자사 막대 1개만 잉크로 채웁니다. 숫자를 바꾸면 각주의 계산식도 같이 고치세요.")
note("roi-big-number")
bg(s, ORA)
kicker(s, 3, "PARTNERS  ·  SEASON 2 RESULT", lab_c=INK)
text(s, ML, 0.86, span(7), 0.9, P("시즌 2 파트너가 쓴 1억 원은\n4.2억 원어치 미디어 가치가 됐다", S(HEAD, 22, INK, spc=-0.5), ls=1.1), check=False)
ST_R = S(DISP, 290, CREAM, spc=-10)
dtext(s, 0.38, 1.85, 8.0, 4.4, [("4.2", ST_R)], INK, d=0.12)
text(s, 0.38 + text_fit_w([P("4.2", ST_R)]) + 0.1, 4.05, 1.4, 1.2, P("배", S(DISP, 60, INK)), wrap=False, check=False)
text(s, ML, 5.78, span(6), 0.5, P("파트너 7개사 집행 9.0억 원 → 미디어 가치(EMV) 37.8억 원", S(B7, 11, INK)), wrap=False, check=False)
chv = [("스퀴글 시즌 2 파트너", 4.2), ("단독 브랜드 팝업", 2.6), ("디지털 배너", 1.8), ("옥외 광고", 1.3)]
cd = CategoryChartData()
cd.categories = [c[0] for c in chv]
cd.add_series("스퀴글 파트너", [chv[0][1], None, None, None], number_format='0.0')
cd.add_series("비교 채널", [None] + [c[1] for c in chv[1:]], number_format='0.0')
CX, CY, CWd, CH = cx(8) - 0.15, 2.2, CR - cx(8) + 0.15, 3.3
PL = (0.36, 0.02, 0.5, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9, INK, face=B6, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 5.0, 0
axis_style(ch.category_axis, INK, 9.5, line=INK, lw=2.5, face=B6)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width, pl.overlap = 55, 100
for k_, c in enumerate((INK, CREAM)):
    ser = pl.series[k_]
    fill_of(ser.format, c, line=INK, lw=2.0)
    if c == CREAM:
        ser_shadow(ser, 4)
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = '0.0"배"', False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.color.rgb, dl.font.name = Pt(14), rgb(INK), "Archivo Black"
chart_fonts(ch, ea="Pretendard SemiBold", latin="Poppins SemiBold")
for ser in pl.series:
    dlabel_ea(ser)
text(s, CX, 1.86, CWd, 0.22, P("1억 원당 미디어 가치 — 채널 비교", cap(7.5, INK, 1.2)), wrap=False, check=False)
line(s, CX, 2.12, CR, 2.12, INK, 2.25)
source(s, "주: EMV = SNS 게시물·언론 보도·현장 노출을 채널별 광고 단가로 환산. 37.8 = 9.0 × 4.2\n출처: ㈜놀이도시 시즌 2 파트너 리포트, 2026 마케팅 채널 벤치마크(가상)", c=INK)
halfdisc(s, 12.3, 0.0, 0.85, 0, YEL, lw=2.5, sh=5)
dots(s, cx(8), 5.85, 9, 2, 0.22, 0.075, INK)

# ════════════════════════════════════════════════════════════════════
# 18 참여 절차 — 계단 다이어그램
# ════════════════════════════════════════════════════════════════════
s = body("참여까지 다섯 걸음 — 12월 15일까지 1차 회신을 받는다", 3, "PARTNERS  ·  NEXT STEPS",
         notes="[레이아웃 02 본문 · 크림 — 계단 절차] 왼쪽 아래에서 오른쪽 위로 오르는 계단. 단마다 다른 기하 도형(원·사각·삼각·반원·마름모)이 단계 표지이고, "
               "현재 단계 1개만 핑크입니다. 단계를 늘리면 단 폭(2.3in)을 줄이고, 날짜·제목·설명 3단 위계를 유지하세요.")
note("next-steps-stairs")
steps = [("~ 12.15", "제안 검토 · 1차 회신", "관심 등급과 카테고리를 알려 주세요. 회신 순서대로 미팅을 잡습니다.", PINK, "oval"),
         ("2027.01", "1:1 기획 미팅", "존 배치와 부스 콘셉트 스케치를 함께 봅니다.", CYAN, "rect"),
         ("~ 02.26", "계약 · 등급 확정", "등급별 선착순. 얼리버드는 굿즈 콜라보 1종 추가.", YEL, "tri"),
         ("03 – 05월", "공동 기획", "굿즈·콘텐츠·현장 운영 시나리오를 확정합니다.", VIO, "half"),
         ("07.03 →", "오픈 · 운영 · 리포트", "58일 운영, 주간 리포트와 9.30 성과 리포트.", ORA, "diamond")]
SW, SX0 = 2.33, ML
pts_ = []
for i in range(5):
    y_ = 6.0 - i * 0.68
    x0_, x1_ = SX0 + i * SW, SX0 + (i + 1) * SW
    pts_ += [(x0_, y_), (x1_, y_)]
st_line = poly(s, pts_, line=INK, lw=4.0, closed=False)
for i, (dt, t, d, c, shp) in enumerate(steps):
    y_ = 6.0 - i * 0.68
    x0_ = SX0 + i * SW
    mx_, my_ = x0_ + 0.32, y_ - 0.24
    if shp == "oval":
        rect(s, mx_ - 0.22, my_ - 0.22, 0.44, 0.44, c, lw=2.25, sh=4, shape="oval")
    elif shp == "rect":
        rect(s, mx_ - 0.2, my_ - 0.2, 0.4, 0.4, c, lw=2.25, sh=4, rot=12)
    elif shp == "tri":
        tri(s, [(mx_ - 0.25, my_ + 0.2), (mx_, my_ - 0.24), (mx_ + 0.25, my_ + 0.2)], c, sh=4)
    elif shp == "half":
        halfdisc(s, mx_, my_ + 0.2, 0.27, 180, c, sh=4)
    else:
        rect(s, mx_ - 0.24, my_ - 0.24, 0.48, 0.48, c, lw=2.25, sh=4, shape="diamond")
    tx_ = x0_ + 0.72
    text(s, tx_, y_ - 1.32, SW - 0.78, 0.3, P(dt, S(DISP, 13, INK, spc=-0.3)), wrap=False, check=False)
    text(s, tx_, y_ - 1.0, SW - 0.78, 0.3, P(t, S(B7, 11, INK)), wrap=False, check=False)
    text(s, tx_, y_ - 0.72, SW - 0.74, 0.62, P(d, S(B4, 8.5, MUT), ls=1.3))
sticker(s, 1.05, 2.45, 2.1, 0.72, "REPLY BY 12.15", fill=PINK, rot=-6, size=11, sub="partner@squiggle.example")
dots(s, 3.75, 2.2, 6, 4, 0.24, 0.08, INK)
zigzag(s, 11.35, 5.6, 1.25, 0.24, 4, VIO, 3.0)

# ════════════════════════════════════════════════════════════════════
# 19 마무리 — 잉크 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide(LO_INK, notes="[레이아웃 04 본문 · 잉크 — 마무리 포스터] 표지 구성을 잉크 바탕에서 거꾸로 변주한 마무리. 제목 플레이스홀더를 크게 키워 결론 한 문장을 쓰고, "
            "'줄' 한 글자만 옐로로 칠합니다. 오른쪽 구성(핑크 원·옐로 스퀴글 리본·시안 삼각형)은 크림 오프셋 섀도를 씁니다. 연락처만 바꾸세요.")
note("closing-poster")
rect(s, 8.6, 0.55, 5.6, 5.6, PINK, line=CREAM, lw=3.0, sh=8, shc=CREAM, shape="oval")
dots(s, 9.4, 1.35, 5, 4, 0.24, 0.08, INK)
ribbon(s, 7.4, 14.4, 4.7, 0.3, 2.2, 0.5, YEL, line=INK, lw=3.0, angle=-18, sh=8, shc=CREAM)
tri(s, [(8.15, 6.45), (8.75, 5.4), (9.45, 6.45)], CYAN, line=CREAM, lw=2.5, sh=5, shc=CREAM)
text(s, ML, 0.56, 6, 0.22, P("SEE YOU IN SEONGSU   ·   SUMMER 2027", cap(8.5, CREAM, 2.2)), wrap=False, check=False)
t_ph = s.shapes.title
t_ph.left, t_ph.top, t_ph.width, t_ph.height = E(ML), E(1.25), E(span(8)), E(3.4)
st_c = S(DISP, 64, CREAM, spc=-2.5)
y_line2 = 1.25 + 64 * 1.02 / 72
fill_tf(t_ph.text_frame, P([("올여름 성수에서\n가장 긴 ", st_c), ("줄", dict(st_c, c=YEL)), (",\n같이 세워요.", st_c)], ls=1.02))
line(s, ML, 5.25, ML + 5.6, 5.25, CREAM, 2.0)
cont = [("CONTACT", "김도담 · 파트너십 리드\npartner@squiggle.example"), ("REPLY BY", "2026.12.15 (화)\n1차 회신 마감"),
        ("ORGANIZER", "㈜놀이도시\n스퀴글 서울 운영사")]
for i, (k_, v_) in enumerate(cont):
    x_ = ML + [0, 2.35, 4.1][i]
    text(s, x_, 5.4, 2.2, 0.2, P(k_, cap(7, MUTD, 1.6)), wrap=False, check=False)
    text(s, x_, 5.62, 2.3, 0.5, P(v_, S(B6, 10, CREAM), ls=1.3), check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
json.dump(N_SL, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 6, 11, 17, 19], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides), "names:", len(N_SL))
print("\n".join(WARN) if WARN else "no overflow warnings")
