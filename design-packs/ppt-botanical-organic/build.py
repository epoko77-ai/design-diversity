# -*- coding: utf-8 -*-
"""ppt-botanical-organic — renewal v5 네이티브 템플릿 (21장).
가상 웰니스·친환경 브랜드 '온결 웰니스(Ongyeol)'의 2025 지속가능성 보고서 겸 브랜드 소개.
실행: python3 build.py  → template.pptx

로컬 헬퍼(kit 제안 후보): ff()=cubic Bézier custGeom 자유곡선, cr_closed/cr_open=Catmull-Rom 스플라인,
pebble()=비균일 유기 블롭, ring_set()=나이테 등고선, arch_cmds()=아치 이미지 슬롯, bez_sub()=곡선 트림,
area_line_combo()=면적+윤곽선 콤보 차트.
"""
import os, sys, math, random, copy
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style, _DASH, _gradfill
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
LINEN, SAND, BARK = "F2EAD9", "E5D9C3", "3A352C"          # bg / surface / text (원본)
TERRA, MOSS, OCHRE = "B5654A", "7C8B5A", "C99A5B"          # 어스 3색 (원본)
MOSS_L = "A4AE86"                                           # 원본 모스 명도 단계
MOSS_LL, MOSS_D = "CDD1B5", "56623E"                        # 모스 틴트/셰이드
TERRA_L, TERRA_LL, TERRA_D = "D49A84", "E8C7B8", "954F38"   # 테라코타 틴트/셰이드
OCHRE_L, OCHRE_LL = "DFC08F", "ECDDBE"                      # 오커 틴트
SAND_D, PAPER, COLHL = "D6C6A8", "F7F2E8", "EAE0CC"         # 베이지 단계
BARK2, BARK3, RULE = "6B6253", "988E7C", "CBBDA3"           # 브라운 단계(보조 글자/선)
MOSS_DD, TERRA_DD, OCHRE_D = "434D30", "7E412D", "B88A4F"  # 간지 그라디언트용 셰이드
BARK_L, LINEN_D = "4A443A", "EDE3CF"                         # 다크 장 방사 그라디언트 / 표지 바탕 그라디언트

THEME = {
    "name": "Botanical Organic",
    "colors": {"dk1": BARK, "lt1": LINEN, "dk2": MOSS_D, "lt2": SAND, "accent1": TERRA, "accent2": MOSS,
               "accent3": OCHRE, "accent4": MOSS_L, "accent5": TERRA_L, "accent6": BARK2,
               "hlink": TERRA_D, "folHlink": MOSS_D},
    "major": "Noto Serif KR Medium", "minor": "Pretendard",
}

# ── 폰트 ─────────────────────────────────────────────────────────────
SER3 = face("notoserifkr", 300, ea="notoserifkr")
SER4 = face("notoserifkr", 400, ea="notoserifkr")
SER5 = face("notoserifkr", 500, ea="notoserifkr")
SER6 = face("notoserifkr", 600, ea="notoserifkr")
CG3 = face("cormorantgaramond", 300, ea="notoserifkr")
CG5 = face("cormorantgaramond", 500, ea="notoserifkr")
CG6 = face("cormorantgaramond", 600, ea="notoserifkr")
CG7 = face("cormorantgaramond", 700, ea="notoserifkr")
# 숫자 전용: Spectral(라이닝 숫자). Cormorant의 올드스타일 '1'은 대문자 I처럼 읽혀 수치에 쓰지 않는다.
SP2 = face("spectral", 200, ea="notoserifkr")
SP3 = face("spectral", 300, ea="notoserifkr")
SP4 = face("spectral", 400, ea="notoserifkr")
SP5 = face("spectral", 500, ea="notoserifkr")
SER_CH = "notoserifkr-400"
SP_ASC, SP_CAP = 1.059, 0.66   # Spectral hhea ascent / cap height (em)
SP_BASE = 1.2 * 1059 / (1059 + 463)   # PowerPoint 첫 기준선 = 행간 × 1.2 × 크기 × ascent/(ascent+descent) — 렌더 실측으로 보정

# ── 그리드: 12열, 여백 0.9in, 거터 0.2in ───────────────────────────────
ML, CW = 0.9, 11.533
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


KICK_Y, TITLE_Y, TITLE_W, TITLE_H = 0.5, 0.82, span(10), 1.0
BODY_Y, SRC_Y, WAVE_Y, FOOT_Y = 2.25, 6.42, 6.98, 7.06

# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S(SER5, 24, BARK, spc=-0.4)
T_BODY = S("reg", 10.5, BARK)
T_BODYM = S("reg", 9.5, BARK2)
T_SMALL = S("reg", 9, BARK2)
T_SRC = S("reg", 7.5, BARK2)
T_SRCB = S("semi", 7.5, BARK2)
T_H3 = S(SER5, 13, BARK)

N = lambda v: f"{v:,.0f}"
MINUS = "−"

# ════════════════════════════════════════════════════════════════════
# 로컬 곡선 헬퍼
# ════════════════════════════════════════════════════════════════════
KAPPA = 0.5523


def _bbox(cmds):
    xs, ys = [], []
    for c in cmds:
        v = c[1:]
        xs += list(v[0::2])
        ys += list(v[1::2])
    return min(xs), min(ys), max(xs), max(ys)


def ff(slide, cmds, fill=None, line=None, lw=0.75, alpha=None, lalpha=None, dash=None,
       head=None, tail=None, end_size="sm", cap=None, name=None):
    """자유곡선 도형. cmds = [("M",x,y), ("L",x,y), ("C",x1,y1,x2,y2,x,y), ("Z",)] (in)."""
    x0, y0, x1, y1 = _bbox(cmds)
    w, h = max(x1 - x0, 0.005), max(y1 - y0, 0.005)
    fb = slide.shapes.build_freeform(E(x0), E(y0))
    fb.add_line_segments([(E(x0 + w), E(y0)), (E(x0 + w), E(y0 + h))], close=True)
    shp = fb.convert_to_shape()
    shp.left, shp.top, shp.width, shp.height = E(x0), E(y0), E(w), E(h)
    _strip_style(shp)
    cg = shp._element.spPr.find(qn("a:custGeom"))
    pl = cg.find(qn("a:pathLst"))
    for ch in list(pl):
        pl.remove(ch)
    path = etree.SubElement(pl, qn("a:path"))
    path.set("w", str(int(E(w))))
    path.set("h", str(int(E(h))))

    def pt(parent, x, y):
        p = etree.SubElement(parent, qn("a:pt"))
        p.set("x", str(int(round((x - x0) * 914400))))
        p.set("y", str(int(round((y - y0) * 914400))))

    for c in cmds:
        k = c[0]
        if k == "M":
            pt(etree.SubElement(path, qn("a:moveTo")), c[1], c[2])
        elif k == "L":
            pt(etree.SubElement(path, qn("a:lnTo")), c[1], c[2])
        elif k == "C":
            el = etree.SubElement(path, qn("a:cubicBezTo"))
            pt(el, c[1], c[2]); pt(el, c[3], c[4]); pt(el, c[5], c[6])
        elif k == "Z":
            etree.SubElement(path, qn("a:close"))
    set_fill(shp, fill, alpha) if fill else set_fill(shp, None)
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(lw)
        if dash:
            shp.line.dash_style = _DASH[dash]
        if lalpha is not None:
            line_alpha(shp, lalpha)
        ln = shp.line._get_or_add_ln()
        if cap:
            ln.set("cap", cap)
        for tag, kind in (("a:headEnd", head), ("a:tailEnd", tail)):
            if kind:
                el = etree.SubElement(ln, qn(tag))
                el.set("type", kind)
                el.set("w", end_size)
                el.set("len", end_size)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def cr_closed(pts):
    n = len(pts)
    cmds = [("M", pts[0][0], pts[0][1])]
    for i in range(n):
        p0, p1, p2, p3 = pts[(i - 1) % n], pts[i], pts[(i + 1) % n], pts[(i + 2) % n]
        cmds.append(("C", p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6,
                     p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6, p2[0], p2[1]))
    cmds.append(("Z",))
    return cmds


def cr_open(pts):
    n = len(pts)
    cmds = [("M", pts[0][0], pts[0][1])]
    for i in range(n - 1):
        p0 = pts[i - 1] if i > 0 else pts[i]
        p1, p2 = pts[i], pts[i + 1]
        p3 = pts[i + 2] if i + 2 < n else pts[i + 1]
        cmds.append(("C", p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6,
                     p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6, p2[0], p2[1]))
    return cmds


def pebble_pts(cx_, cy_, rx, ry, seed=1, wob=0.07, n=8, rot=0.0):
    rnd = random.Random(seed)
    pts = []
    for k in range(n):
        a = rot + 2 * math.pi * k / n + rnd.uniform(-0.12, 0.12)
        r = 1 + rnd.uniform(-wob, wob)
        pts.append((cx_ + rx * r * math.cos(a), cy_ + ry * r * math.sin(a)))
    return pts


def pebble(slide, cx_, cy_, rx, ry, seed=1, wob=0.07, n=8, rot=0.0, **kw):
    return ff(slide, cr_closed(pebble_pts(cx_, cy_, rx, ry, seed, wob, n, rot)), **kw)


def ring_set(slide, cx_, cy_, r0, step, n, seed, color, lw=0.75, alpha=None, aspect=1.0, npts=11, amp=0.1):
    """나이테 등고선 — 같은 지터를 공유해 서로 교차하지 않는 동심 유기 링."""
    rnd = random.Random(seed)
    base = [rnd.uniform(-1, 1) for _ in range(npts)]
    angs = [2 * math.pi * k / npts + rnd.uniform(-0.08, 0.08) for k in range(npts)]
    rmax = r0 + (n - 1) * step
    for j in range(n):
        r = r0 + j * step
        a_ = amp * (0.45 + 0.55 * r / rmax)
        pts = []
        for k in range(npts):
            rr = r + a_ * base[k] + rnd.uniform(-0.012, 0.012)
            pts.append((cx_ + rr * math.cos(angs[k]), cy_ + rr * aspect * math.sin(angs[k])))
        ff(slide, cr_closed(pts), line=color, lw=lw, lalpha=alpha)


def arch_cmds(x, y, w, h):
    r = w / 2
    k = KAPPA * r
    return [("M", x, y + h), ("L", x, y + r), ("C", x, y + r - k, x + r - k, y, x + r, y),
            ("C", x + r + k, y, x + w, y + r - k, x + w, y + r), ("L", x + w, y + h), ("Z",)]


def hill_pts(x0, x1, base, amp, per, ph, n=22):
    return [(x0 + (x1 - x0) * i / (n - 1),
             base + amp * (math.sin(ph + 2 * math.pi * per * i / (n - 1))
                           + 0.35 * math.sin(2.3 * ph + 2 * math.pi * per * 2.1 * i / (n - 1))))
            for i in range(n)]


def band_cmds(top, ybot):
    return cr_open(top) + [("L", top[-1][0], ybot), ("L", top[0][0], ybot), ("Z",)]


def wave_line(slide, x0, x1, y, amp=0.035, periods=3.5, color=MOSS_L, lw=0.75, phase=0.0, n=40):
    pts = [(x0 + (x1 - x0) * i / n, y + amp * math.sin(phase + 2 * math.pi * periods * i / n)) for i in range(n + 1)]
    return ff(slide, cr_open(pts), line=color, lw=lw, cap="rnd")


def _lerp(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)


def _split(Pq, t):
    p0, p1, p2, p3 = Pq
    a, b, c = _lerp(p0, p1, t), _lerp(p1, p2, t), _lerp(p2, p3, t)
    d, e = _lerp(a, b, t), _lerp(b, c, t)
    f = _lerp(d, e, t)
    return (p0, a, d, f), (f, e, c, p3)


def bez_sub(Pq, t0, t1):
    _, right = _split(Pq, t0)
    left, _ = _split(right, (t1 - t0) / (1 - t0))
    return left


def bez_at(Pq, t):
    p0, p1, p2, p3 = Pq
    u = 1 - t
    return (u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
            u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1])


def ctext(s, x_c, y_c, w, h, paras):
    return text(s, x_c - w / 2, y_c - h / 2, w, h, paras, anchor="m", check=False)


def lab(s, x, y, w, txt, st, a="l", h=None):
    return text(s, x, y, w, h or st["s"] / 72 * 1.45, P(txt, st, a=a), wrap=False, check=False)


def ph_(paras, w):
    return _check_fit(paras, w, 99) / 72


def cgr(txt, size, color, wf=None, nf=None, **kw):
    """라틴 단어는 Cormorant, 숫자 묶음은 Spectral로 나눈 런 목록."""
    import re
    wf, nf = wf or CG6, nf or SP4
    out = []
    for part in re.split(r"(\d[\d,.%]*)", txt):
        if part:
            out.append((part, S(nf if part[0].isdigit() else wf, size, color, **kw)))
    return out


def hero(s, x, glyph_top, w, runs, size, ls=0.9, a="l"):
    """Spectral 큰 숫자를 '글자 윗선' 기준으로 배치. 첫 기준선 = 상자 위 + 0.835 × ls × size."""
    base = glyph_top + SP_CAP * size / 72
    y = base - SP_BASE * ls * size / 72
    h = 1.2 * ls * size / 72 + 0.1
    return text(s, x, y, w, h, P(runs, a=a, ls=ls), wrap=False, check=False)


class RingGeo:
    """나이테 기하 — 모든 링이 같은 지터를 비례 공유하므로 절대 교차하지 않는다(r1<r2면 어느 각도에서도 안쪽)."""

    def __init__(self, cx_, cy_, seed, npts=12, wob=0.045, guide_idx=None, guide_deg=None):
        rnd = random.Random(seed)
        self.cx, self.cy, self.wob = cx_, cy_, wob
        self.k = [rnd.uniform(-1, 1) for _ in range(npts)]
        self.a = [2 * math.pi * i / npts + rnd.uniform(-0.06, 0.06) for i in range(npts)]
        if guide_idx is not None:
            self.a[guide_idx] = math.radians(guide_deg)
        self.gi = guide_idx

    def pts(self, r):
        return [(self.cx + r * (1 + self.wob * self.k[i]) * math.cos(self.a[i]),
                 self.cy + r * (1 + self.wob * self.k[i]) * math.sin(self.a[i])) for i in range(len(self.a))]

    def cmds(self, r):
        return cr_closed(self.pts(r))

    def on_guide(self, r):
        f = r * (1 + self.wob * self.k[self.gi])
        return self.cx + f * math.cos(self.a[self.gi]), self.cy + f * math.sin(self.a[self.gi])


REFILL = [("2021", 38), ("2022", 71), ("2023", 112), ("2024", 158), ("2025", 214)]   # 만 건 — 20번 부록과 동일


def tree_section(s, cx_, cy_, seed=17, core=1.2, outer=5.12, labels=True, next_ring=False, contours=(5.7, 6.25, 6.9, 7.6)):
    """시그니처 — 나이테 단면. 링 두께 = 그해 리필 판매량(2021–2025). 안쪽 짙은 모스 → 바깥 옅은 오커, 바깥 껍질 짙은 모스."""
    G = RingGeo(cx_, cy_, seed, npts=12, wob=0.045, guide_idx=7, guide_deg=210)
    for j, r in enumerate(sorted(contours, reverse=True)):
        ff(s, G.cmds(r), line=MOSS_L, lw=0.75, lalpha=0.28 + 0.09 * j)
    if next_ring:
        ff(s, G.cmds(outer + 0.95), line=TERRA, lw=1.5, dash="dash")
    tot = sum(v for _, v in REFILL)
    bounds = [core]
    for _, v in REFILL:
        bounds.append(bounds[-1] + (outer - core) * v / tot)
    ff(s, G.cmds(outer + 0.2), fill=MOSS_D)                                   # 껍질
    fills = [(MOSS, MOSS_L), (MOSS_L, MOSS_LL), (MOSS_LL, SAND), (OCHRE_L, OCHRE_LL), (OCHRE_LL, LINEN)]
    for i in range(4, -1, -1):                                                 # 바깥 → 안
        c1, c2 = fills[i]
        shp = ff(s, G.cmds(bounds[i + 1]), fill=c1)
        set_fill(shp, grad=[(0, c2), (1, c1)], angle=45)
        n_hair = int((bounds[i + 1] - bounds[i]) / 0.105)
        for h in range(1, n_hair):
            rr = bounds[i] + (bounds[i + 1] - bounds[i]) * h / n_hair
            ff(s, G.cmds(rr), line=BARK, lw=0.4, lalpha=0.13)
    ff(s, G.cmds(core), fill=MOSS_D)
    ff(s, G.cmds(core * 0.45), fill=TERRA)                                     # 심
    ff(s, G.cmds(outer), line=TERRA, lw=2.0)                                   # 올해 링
    if not labels:
        return G, bounds
    g0, g1 = G.on_guide(core * 0.45), G.on_guide(outer + 0.55)
    line(s, g0[0], g0[1], g1[0], g1[1], BARK, 0.5)
    for i, (yr, v) in enumerate(REFILL):
        tx, ty_ = G.on_guide(bounds[i + 1])
        box(s, tx - 0.035, ty_ - 0.035, 0.07, 0.07, fill=TERRA if yr == "2025" else BARK, shape="oval")
        if yr == "2025":                     # 껍질(0.2in) 바깥으로 라벨을 뺀다
            tx, ty_ = G.on_guide(bounds[i + 1] + 0.3)
        runs = [(yr, S(SP5, 9.5, TERRA_D if yr == "2025" else BARK)), ("   " + f"{v}만 건", S("reg", 8.5, BARK))]
        w = text_fit_w([P(runs)]) + 0.1
        text(s, tx - 0.12 - w, ty_ - 0.11, w, 0.22, P(runs, a="r"), wrap=False, check=False)
    ex, ey = G.on_guide(outer + 0.55)
    text(s, ex - 2.6, ey - 0.48, 2.65, 0.4, [P(cgr("RING WIDTH  =  REFILL SALES", 8.5, BARK2, spc=1.2), a="r"),
                                            P("나이테 두께 = 그해 리필 판매량", S(SER4, 8, BARK2), a="r")], check=False)
    return G, bounds


def ser_alpha(ser, alpha):
    sp = ser._element.find(qn("c:spPr"))
    clr = sp.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 100000)))


def chart_serif(ch):
    chart_fonts(ch, ea="Noto Serif KR", latin="Noto Serif KR")


# ════════════════════════════════════════════════════════════════════
# 덱 · 레이아웃
# ════════════════════════════════════════════════════════════════════
D = Deck(THEME)
D.prs.core_properties.title = "보태니컬 오가닉 — 지속가능성 보고서·브랜드 소개 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_BODY, L_CHAP, L_BLANK = "01 표지 · Cover", "02 본문 · 헤드라인", "03 간지 · 챕터", "04 빈 화면 · 풀블리드"
L_DARK = "05 다크 · 히어로"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_CHAP, 6: L_BLANK, 1: L_DARK})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, LINEN)
for nm, lo in D.layouts.items():
    bg(lo, MOSS_D if nm == L_CHAP else (BARK if nm == L_DARK else LINEN))


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 2.05, 5.0, 2.75, 48, SER5, BARK,
                  spc=-1.5, ls=1.12, prompt="보고서 제목 — 세 줄, 문장형")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 4.95, 4.6, 0.75, 13, "med", BARK,
                  ls=1.4, prompt="보고서 이름 · 보고 기간")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, TITLE_Y, TITLE_W, TITLE_H, 24, SER5, BARK,
                  spc=-0.4, ls=1.22, prompt="결론을 한 문장으로 — 주어 + 수치 + 결론 (최대 2줄)")
lo = D.layouts[L_CHAP]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], cx(7) + 0.1, 2.62, span(5), 0.95, 46, SER5, LINEN,
                  spc=-1.5, ls=1.1, prompt="챕터 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], cx(7) + 0.1, 3.66, span(5) - 0.1, 1.2, 14, "reg", LINEN,
                  ls=1.55, prompt="이 장의 결론 1~2문장")
lo = D.layouts[L_DARK]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, TITLE_Y, TITLE_W, TITLE_H, 24, SER5, LINEN,
                  spc=-0.4, ls=1.22, prompt="결론을 한 문장으로 (다크 히어로 장)")
for p_ in _ph(lo, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
    p_._element.getparent().remove(p_._element)

sc = D.scratch()
for lname in (L_BODY, L_BLANK):
    D.move_to_layout(wave_line(sc, ML, CR, WAVE_Y), lname)
    D.move_to_layout(text(sc, ML, FOOT_Y, 6, 0.24, P([("Ongyeol", S(CG6, 11, BARK2)),
                                                       ("    온결 웰니스  2025 지속가능성 보고서", S(SER4, 8, BARK2))]),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, FOOT_Y - 0.01, 0.6, 0.24, S(SP4, 10.5, BARK), align="r"), lname)
D.move_to_layout(text(sc, ML, 0.55, 6, 0.34, P([("Ongyeol", S(CG7, 19, BARK)), ("    온결 웰니스", S(SER5, 9.5, BARK2))]),
                      wrap=False, check=False), L_COVER)
D.move_to_layout(wave_line(sc, ML, 5.55, 5.92, amp=0.04, periods=1.6, color=MOSS, lw=0.75), L_COVER)
wv = wave_line(sc, ML, CR, WAVE_Y, color=LINEN)
line_alpha(wv, 0.3)
D.move_to_layout(wv, L_DARK)
D.move_to_layout(text(sc, ML, FOOT_Y, 6, 0.24, P([("Ongyeol", S(CG6, 11, SAND)),
                                                   ("    온결 웰니스  2025 지속가능성 보고서", S(SER4, 8, SAND))]),
                      wrap=False, check=False), L_DARK)
D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, FOOT_Y - 0.01, 0.6, 0.24, S(SP4, 10.5, SAND), align="r"), L_DARK)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def kicker(s, num, ko, en, x=ML, y=KICK_Y, color=TERRA_D, sub=BARK2):
    runs = []
    if num:
        runs.append((num + "    ", S(SP5, 12, color)))
    runs.append((ko, S(SER5, 10.5, color)))
    if en:
        runs += cgr("     " + en.upper(), 10, sub, wf=CG6, spc=1.6)
    text(s, x, y, 9, 0.32, P(runs), wrap=False, check=False)


def source(s, src, w=None, color=BARK2):
    paras = []
    tb_, tr_ = S("semi", 7.5, color), S("reg", 7.5, color)
    for ln in src.split("\n"):
        if ":" in ln[:4]:
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", tb_), (v, tr_)], ls=1.2))
        else:
            paras.append(P(ln, tr_, ls=1.2))
    text(s, ML, SRC_Y, w or span(10), 0.42, paras)


def body(title, kick, notes, src=None):
    s = D.slide(L_BODY, notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.22))
    _check_fit(P(title, T_TITLE, ls=1.22), TITLE_W, TITLE_H, label="title")
    kicker(s, *kick)
    if src:
        source(s, src)
    return s


def legend_dots(s, x, y, items, size=9, tcol=BARK2):
    """[(label, color, kind)] 가로 범례. kind: dot | line | dash."""
    for label, col, kind in items:
        if kind == "dot":
            pebble(s, x + 0.06, y + 0.1, 0.065, 0.06, seed=len(label), wob=0.05, fill=col)
            tx = x + 0.2
        else:
            line(s, x, y + 0.1, x + 0.32, y + 0.1, col, 1.75 if kind == "line" else 1.25,
                 dash="dash" if kind == "dash" else None)
            tx = x + 0.42
        st = S("reg", size, tcol)
        w = text_fit_w([P(label, st)])
        text(s, tx, y, w + 0.05, 0.22, P(label, st), wrap=False, check=False)
        x = tx + w + 0.3


def arch_scene(s, x, y, w, h, outer=0.14, sun=True, furrows=True):
    """아치 창 안의 들판 — 하늘(샌드)·해(오커)·언덕 4겹(모스 단계 + 테라코타 흙)·고랑선."""
    if outer:
        ff(s, arch_cmds(x - outer, y - outer, w + 2 * outer, h + 2 * outer), line=MOSS, lw=0.75)
    ff(s, arch_cmds(x, y, w, h), fill=SAND)
    r = w / 2
    ground = y + r + (h - r) * 0.28
    yb = y + h
    if sun:
        d = w * 0.27
        box(s, x + w * 0.6 - d / 2, ground - d * 0.62, d, d, fill=OCHRE, shape="oval")
    rem = yb - ground
    bands = [(0.00, 0.048, 0.9, 0.4, MOSS_LL), (0.19, 0.058, 1.1, 2.0, MOSS_L),
             (0.42, 0.042, 0.8, 3.5, TERRA_L), (0.68, 0.052, 1.25, 1.0, MOSS)]
    for k, (off, amp, per, ph, col) in enumerate(bands):
        top = hill_pts(x, x + w, ground + off * rem, amp * w, per, ph)
        ff(s, band_cmds(top, yb), fill=col)
        if furrows and col == TERRA_L:
            for j in range(1, 5):
                fp = [(px, py + j * rem * 0.055) for px, py in top]
                ff(s, cr_open(fp), line=LINEN, lw=0.6, lalpha=0.55)


# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · Cover] 오른쪽 나이테 단면이 이 팩의 시그니처입니다. 링 두께 = 그해 리필 판매량(2021–2025, 부록과 같은 값)이고, 바깥 테라코타 링이 올해입니다. 값을 바꾸려면 build.py의 REFILL을 고쳐 다시 빌드하거나, 링 도형의 크기를 같은 비율로 조정하세요. 제목·부제는 플레이스홀더입니다.")
bg(s, grad=[(0, LINEN), (1, LINEN_D)], angle=0)
tree_section(s, 10.85, 4.35, seed=17, labels=True)
fill_tf(s.shapes.title.text_frame, P("흙에서 시작해\n흙으로 돌아가는\n한 해", S(SER5, 48, BARK, spc=-1.5), ls=1.12))
_check_fit(P("흙에서 시작해\n흙으로 돌아가는\n한 해", S(SER5, 48, BARK, spc=-1.5), ls=1.12), 5.0, 2.75, label="cover title")
fill_tf(s.placeholders[1].text_frame, [P("온결 웰니스 2025 지속가능성 보고서", S("med", 13, BARK), ls=1.4),
                                       P("보고 기간 2025년 1월 1일 – 12월 31일", S("reg", 11, BARK2), ls=1.45)])
for ph_el in (s.shapes.title._element, s.placeholders[1]._element):      # 제목을 맨 위 z-order로
    par = ph_el.getparent()
    par.remove(ph_el)
    par.append(ph_el)
text(s, ML, 1.62, 6, 0.3, P(cgr("IMPACT REPORT   2025", 11, TERRA_D, spc=2.4)), wrap=False, check=False)
meta = [("PUBLISHED", "2026년 6월 · 제4호"), ("BOUNDARY", "본사 · 제천 공장 · 매장 38곳"),
        ("ASSURANCE", "온실가스 제3자 제한적 보증")]
for i, (k, v) in enumerate(meta):
    x = ML + i * 1.62
    text(s, x, 6.08, 1.55, 0.2, P(cgr(k, 9, TERRA_D, spc=1.6)), wrap=False, check=False)
    text(s, x, 6.34, 1.52, 0.44, P(v, S("reg", 9, BARK), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 02 차례
# ════════════════════════════════════════════════════════════════════
s = body("흙에서 손끝까지 — 2025년을 세 개의 장으로 읽는다", ("", "차례", "Contents"),
         notes="[02 본문 · 차례] 왼쪽 나이테는 '한 해'를 뜻하는 등고선 도형(자유곡선 7겹)입니다. 가운데 연도만 고치세요. 오른쪽 행은 큰 숫자가 시작 쪽 번호이고, 장이 늘면 행 높이 0.8in를 0.68in로 줄입니다.")
ring_set(s, 2.78, 4.32, 0.6, 0.205, 7, seed=5, color=MOSS_L, lw=0.75)
pebble(s, 2.78, 4.32, 0.5, 0.47, seed=9, wob=0.05, fill=SAND)
ctext(s, 2.78, 4.3, 1.2, 0.6, P("2025", S(SP3, 26, BARK), a="c"))
rows = [("03", "Intro", "들어가며", "대표 서신 · 브랜드 소개 · 2025 한눈에 · 중대성 평가"),
        ("07", "Chapter 01", "기후", "Scope 1·2·3 배출 구성, 2030 감축 경로, 2021→2025 감축 요인"),
        ("11", "Chapter 02", "원료와 공급망", "원료군별 추적률, 67개 협력사 공급망, 재생농업 전환"),
        ("15", "Chapter 03", "순환과 2030", "리필 순환 구조, 만들지 않은 병, 성과표와 2030 로드맵"),
        ("20", "Appendix", "환경 데이터", "2021–2025 온실가스·에너지·용수·순환 지표와 GRI 대응")]
x0 = cx(5)
for i, (pg, en, ko, desc) in enumerate(rows):
    y = 2.3 + i * 0.8
    hero(s, x0, y + 0.2, 0.9, [(pg, S(SP3, 30, TERRA))], 30)
    text(s, x0 + 1.0, y + 0.1, 2.6, 0.22, P(cgr(en.upper(), 8.5, BARK2, spc=1.8)), wrap=False, check=False)
    lab(s, x0 + 1.0, y + 0.33, 2.7, ko, S(SER5, 17, BARK))
    text(s, x0 + 3.85, y + 0.17, CR - x0 - 3.85, 0.46, P(desc, S("reg", 10, BARK2), ls=1.4))
    if i < len(rows) - 1:
        line(s, x0, y + 0.8, CR, y + 0.8, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 대표 서신
# ════════════════════════════════════════════════════════════════════
s = body("덜 만드는 법보다 돌려받는 법을 먼저 배운 한 해였습니다", ("00", "대표 서신", "A letter from our founder"),
         notes="[02 본문 · 서신 2단] 본문 10.5pt 2단 + 오른쪽 단 상단 인용. 페블 모양 도형은 인물 사진 자리입니다 — 도형 선택 후 '채우기 > 그림'으로 사진을 넣으면 페블 마스크가 그대로 유지됩니다. 서신은 존댓말, 나머지 본문은 평서문을 씁니다.")
pebble(s, 2.15, 3.42, 1.2, 1.08, seed=21, wob=0.06, n=9, fill=SAND_D)
lab(s, 1.3, 4.05, 1.8, "Portrait", S(CG6, 11, BARK2))
lab(s, 1.3, 4.24, 1.8, "대표 사진 · 페블 마스크", S(SER4, 7.5, BARK2))
lab(s, ML, 4.82, 2.6, "윤서하", S(SER5, 15, BARK))
lab(s, ML, 5.18, 2.6, "공동창업자 · 대표", S("reg", 9.5, BARK2))
lab(s, ML, 5.85, 2.6, "2026년 6월, 제천에서", S(SER4, 9, BARK2))
wave_line(s, ML, ML + 1.6, 5.68, amp=0.025, periods=1.5, color=MOSS, lw=0.75)
LS = 1.62
c1 = [P("2025년 온결의 매출은 842억 원으로 4년 전의 두 배가 됐습니다. 같은 기간 온실가스 배출량은 12% 줄었습니다. 숫자만 보면 좋은 해였지만, 저희가 세운 2030년 감축 경로와 비교하면 아직 1,070톤이 남아 있습니다.", T_BODY, ls=LS, sa=9),
      P("배출의 90%는 공장 밖에서 나옵니다. 농가에서 기른 원료, 그 원료를 담는 병, 병을 옮기는 트럭입니다. 그래서 올해는 공장 안의 효율보다 원료를 다시 설계하는 데 더 많은 시간을 썼습니다. 원료 재설계로 줄인 2,860톤은 전체 감축량의 40%입니다.", T_BODY, ls=LS)]
text(s, cx(3), 2.3, span(4), 4.0, c1)
text(s, cx(7) + 0.02, 1.98, 0.8, 0.9, P("“", S(CG3, 72, OCHRE)), wrap=False, check=False)
text(s, cx(7) + 0.02, 2.62, span(4), 1.0, P("잘한 일과 못 한 일을 같은 크기로 적는 것이 이 보고서의 원칙입니다.", S(SER4, 15, TERRA_D), ls=1.5))
c2 = [P("리필은 저희가 가장 오래 붙잡고 있는 실험입니다. 올해 리필 판매는 214만 건이었고, 그만큼의 새 병이 만들어지지 않았습니다. 다만 돌아오는 병은 아직 78%입니다.", T_BODY, ls=LS, sa=9),
      P("내년에는 향료 공급망의 2차 협력사까지 추적하고, 2027년까지 공장 전력을 모두 재생에너지로 바꿉니다. 내년 이맘때 같은 형식으로 보고드리겠습니다.", T_BODY, ls=LS)]
text(s, cx(7) + 0.02, 3.86, span(4), 2.45, c2)

# ════════════════════════════════════════════════════════════════════
# 04 브랜드 컬렉션 — 아치 이미지 슬롯
# ════════════════════════════════════════════════════════════════════
s = body("6개국 46개 농가의 원료로 64가지 제품을 만들고, 38곳의 매장에서 다시 채운다", ("00", "브랜드 소개", "About Ongyeol"),
         notes="[02 본문 · 아치 컬렉션] 아치 3개는 크기를 일부러 다르게 둔 이미지 슬롯입니다. 도형 선택 후 '채우기 > 그림(타일 해제)'으로 제품 사진을 넣고 슬롯 라벨은 지우세요. 캡션은 영문 라인명(Cormorant) + 국문 라인명 + 대표 원료 순서를 지킵니다.")


def slot_label(s, x, y, n, ko):
    text(s, x, y, 2.2, 0.2, P(cgr(f"Image {n:02d}", 10.5, BARK2, nf=SP4)), wrap=False, check=False)
    lab(s, x, y + 0.2, 2.4, ko, S(SER4, 7.5, BARK2))


ff(s, arch_cmds(ML, 2.25, span(4), 4.1), fill=SAND_D)
slot_label(s, ML + 0.25, 5.78, 1, "바디 라인 제품 사진 · 아치 마스크")
text(s, cx(4), 2.3, span(3), 2.2, P("온결은 2017년 충북 제천의 비누 공방에서 출발했다. 지금은 식물 유래 원료로 바디 28종, 헤어 22종, 핸드·홈 14종을 만들고, 직영 매장 38곳에서 빈 병을 다시 채워 판다.", T_BODY, ls=1.6))


def line_caption(s, x, y, w, en, ko, desc, origin):
    lab(s, x, y, w, en, S(CG6, 15, TERRA_D))
    lab(s, x, y + 0.3, w, ko, S(SER5, 14, BARK))
    hh = ph_(P(desc, T_BODYM, ls=1.45), w)
    text(s, x, y + 0.7, w, hh + 0.04, P(desc, T_BODYM, ls=1.45))
    text(s, x, y + 0.76 + hh, w, 0.42, P([("대표 원료  ", S("semi", 9, BARK2)), (origin, S("reg", 9, BARK2))], ls=1.4))


line_caption(s, cx(4), 4.62, span(3), "Body", "바디 케어 — 28종",
             "동백 오일을 베이스로 한 세정·보습 라인. 계면활성제는 모두 식물 유래다.", "제주 동백 오일 · 계약 농가 9곳")
ff(s, arch_cmds(cx(7), 2.25, span(2), 2.15), fill=MOSS_LL)
slot_label(s, cx(7) + 0.16, 3.78, 2, "헤어 라인 사진")
line_caption(s, cx(9), 2.3, span(3), "Hair", "헤어 케어 — 22종",
             "실리콘 대신 쌀겨 유래 컨디셔닝 성분을 쓴다.", "국산 쌀겨 추출물 · 계약 농가 14곳")
ff(s, arch_cmds(cx(10), 3.95, span(2), 2.4), fill=TERRA_LL)
slot_label(s, cx(10) + 0.16, 5.78, 3, "리필 스테이션 사진")
line_caption(s, cx(7), 4.62, span(3) - 0.15, "Refill", "리필 스테이션 — 38곳",
             "제품 18종을 매장 디스펜서에서 다시 채운다. 2025년 리필 판매 214만 건.", "용기 회수율 78% · 평균 4.1회 사용")

# ════════════════════════════════════════════════════════════════════
# 05 2025 한눈에 — 큰 숫자 + 면적 차트 + 원장 표
# ════════════════════════════════════════════════════════════════════
s = body("매출이 두 배가 되는 동안, 매출 1억 원당 탄소는 절반 아래로 줄었다", ("00", "2025 한눈에", "At a glance"),
         src="주: 탄소 집약도 = Scope 1·2·3 합계 ÷ 매출(억 원). 매출은 연결 기준, 2025년 확정 실적\n출처: 온결 웰니스 사업보고서, 온실가스 인벤토리 2021–2025(제3자 검증)",
         notes="[02 본문 · 큰 숫자 + 원장] 왼쪽은 덱의 대표 수치 1개(Cormorant Light 올드스타일 숫자)와 그 근거 면적 차트, 오른쪽은 숫자 원장 표입니다. 면적 차트는 면적·윤곽선 두 계열이 같은 값을 쓰므로 '데이터 편집'에서 B·C열을 함께 고치세요. KPI 타일로 쪼개지 마세요.")
hero(s, ML - 0.06, 2.42, span(6), [("−57%", S(SP3, 100, TERRA, spc=-2))], 100)
lab(s, ML, 3.6, span(6), "탄소 집약도, 2021 → 2025", S(SER5, 12.5, BARK))
lab(s, ML, 3.9, span(6), "tCO₂e / 매출 억 원 · 38.6 → 16.6", S("reg", 9.5, BARK2))
INT = [38.6, 32.9, 26.5, 20.9, 16.6]
cd = CategoryChartData()
cd.categories = ["2021", "2022", "2023", "2024", "2025"]
cd.add_series("집약도(면적)", INT, number_format="0.0")
cd.add_series("집약도(윤곽선)", INT, number_format="0.0")
ACX, ACY, ACW, ACH = ML, 4.22, span(6) - 0.2, 2.1
APL = (0.05, 0.2, 0.9, 0.62)
gf = s.shapes.add_chart(XL_CHART_TYPE.AREA, E(ACX), E(ACY), E(ACW), E(ACH), cd)
ch = gf.chart
chart_base(ch, 9, BARK2, face=SER_CH, plot_layout=APL)
axis_style(ch.value_axis, visible=False, face=SER_CH)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 42, 0
axis_style(ch.category_axis, BARK2, 9, line=MOSS, lw=1.0, face=SER_CH)
sa, sl = ch.plots[0].series
fill_of(sa.format, TERRA)
ser_alpha(sa, 0.26)
fill_of(sl.format, None, line=TERRA, lw=1.5)


def area_line_combo(ch, idxs=(1,)):
    """면적 차트의 지정 계열을 lineChart로 옮겨 '옅은 면적 + 선' 콤보를 만든다(같은 워크북 열 유지)."""
    pa = ch._chartSpace.find(".//" + qn("c:plotArea"))
    ac = pa.find(qn("c:areaChart"))
    allser = ac.findall(qn("c:ser"))
    lc = etree.Element(qn("c:lineChart"))
    etree.SubElement(lc, qn("c:grouping")).set("val", "standard")
    etree.SubElement(lc, qn("c:varyColors")).set("val", "0")
    for ix in idxs:
        ser2 = allser[ix]
        ac.remove(ser2)
        sp = ser2.find(qn("c:spPr"))
        mk = etree.Element(qn("c:marker"))
        etree.SubElement(mk, qn("c:symbol")).set("val", "none")
        sp.addnext(mk)
        po = ser2.find(qn("c:pictureOptions"))
        if po is not None:
            ser2.remove(po)
        sm = etree.Element(qn("c:smooth"))
        sm.set("val", "0")
        ser2.find(qn("c:val")).addnext(sm)
        lc.append(ser2)
    etree.SubElement(lc, qn("c:marker")).set("val", "1")
    for ax in ac.findall(qn("c:axId")):
        lc.append(copy.deepcopy(ax))
    ac.addnext(lc)


area_line_combo(ch)
chart_serif(ch)
X_, Y_, W_, H_ = ACX + APL[0] * ACW, ACY + APL[1] * ACH, APL[2] * ACW, APL[3] * ACH
apx = lambda i: X_ + W_ * i / 4
apy = lambda v: Y_ + H_ * (1 - v / 42)
for i in (0, 4):
    box(s, apx(i) - 0.045, apy(INT[i]) - 0.045, 0.09, 0.09, fill=TERRA, line=LINEN, lw=1.0, shape="oval")
lab(s, apx(0) + 0.08, apy(INT[0]) - 0.3, 1.0, "38.6", S(SER5, 10, BARK))
lab(s, apx(4) - 1.08, apy(INT[4]) - 0.32, 1.0, "16.6", S(SER6, 10.5, TERRA_D), a="r")
# 오른쪽 원장
rx, rw = cx(7), span(5)
lab(s, rx, 2.3, rw, "숫자로 본 2025", S(SER5, 13, BARK))
text(s, rx + 1.62, 2.36, 3, 0.22, P(cgr("THE YEAR IN NUMBERS", 9, BARK2, spc=1.6)), wrap=False, check=False)
ledger = [("매출", "842", "억 원", "2021년 412억 원\n연평균 +19.6%"),
          ("온실가스 배출", "14,000", "tCO₂e", "2021년 대비 −12%\n2030 목표 9,220"),
          ("재생전력 비율", "82", "%", "2021년 18%\n2027년 100% 목표"),
          ("추적 가능 원료", "79", "%", "구매액 가중\n2025 목표 80%"),
          ("리필로 대체한 새 용기", "214", "만 개", "플라스틱 89.9톤 절감"),
          ("계약 농가", "46", "곳", "6개국 · 재생농업 인증 17곳")]
tb = Table(s, rx, 2.72, [1.4, 1.75, rw - 3.15], [0.6] * 6)
for r, (k, v, u, note) in enumerate(ledger):
    tb.cell(r, 0, P(k, S("med", 9.5, BARK2)), ml=0)
    tb.cell(r, 1, P([(v, S(SER5, 18, BARK)), (" " + u, S("reg", 9, BARK2))]), check=False)  # 혼합 런: 실측 폭 1.2in 이내
    tb.cell(r, 2, P(note, S("reg", 9, BARK2), ls=1.3))
    tb.hline(r, RULE, 0.5)
tb.hline(0, MOSS, 1.0, side="T")
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 06 중대성 평가 — 2×2 매트릭스
# ════════════════════════════════════════════════════════════════════
s = body("이해관계자 1,240명이 꼽은 중대 이슈 다섯 가운데 셋이 환경 영역이다", ("00", "중대성 평가", "Materiality"),
         src="주: 점수는 5점 척도 평균. 이해관계자 설문 n=1,240(고객 1,080 · 협력사 96 · 임직원 64), 사업 영향은 경영진 워크숍 평가\n출처: 온결 웰니스 중대성 평가(2026년 2월)",
         notes="[02 본문 · 중대성 매트릭스] 점은 페블 도형이고, 좌표 = 축 시작점 + (점수 − 2) ÷ 3 × 축 길이입니다. 상위 5개만 번호를 단 큰 페블, 나머지는 작은 페블. 회색 박스 대신 샌드색 유기 블롭이 '중대 이슈 영역'을 표시합니다.")
X0, X1, Y0, Y1 = 1.6, 7.3, 2.65, 5.98
mx = lambda v: X0 + (v - 2) / 3 * (X1 - X0)
my = lambda v: Y1 - (v - 2) / 3 * (Y1 - Y0)
pebble(s, mx(4.33), my(4.38), 1.78, 0.95, seed=13, wob=0.06, n=9, fill=SAND)
lab(s, mx(4.33) + 0.55, my(4.38) - 1.12, 1.6, "중대 이슈 영역", S(SER5, 9, TERRA_D))
line(s, X0, Y1, X1 + 0.2, Y1, MOSS, 1.0)
line(s, X0, Y1, X0, Y0 - 0.25, MOSS, 1.0)
lab(s, X1 - 2.6, Y1 + 0.08, 2.8, "사업 영향 (재무 · 운영)", S(SER5, 9.5, BARK), a="r")
lab(s, X0, Y1 + 0.08, 0.6, "낮음", S("reg", 8.5, BARK2))
text(s, X0 - 0.38 - 1.5, (Y0 + Y1) / 2 - 0.12, 3.0, 0.24, P("이해관계자 관심도", S(SER5, 9.5, BARK), a="c"),
     wrap=False, check=False, rot=270)
legend_dots(s, X0 + 0.25, 2.25, [("환경", MOSS, "dot"), ("사회", OCHRE, "dot"), ("지배구조", BARK2, "dot")])
CAT = {"E": MOSS, "S": OCHRE, "G": BARK2}
issues = [("포장재 순환", 4.4, 4.7, "E", 1, "r"), ("기후변화 대응", 4.6, 4.4, "E", 2, "r"),
          ("원료 추적성 · 생물다양성", 4.8, 4.0, "E", 3, "b"), ("제품 안전 · 성분 투명성", 3.9, 4.8, "S", 4, "l"),
          ("농가 공정거래", 3.6, 4.1, "S", 5, "b"), ("용수 관리", 3.0, 3.4, "E", None, "r"),
          ("정보보호", 2.9, 3.7, "G", None, "r"), ("윤리 · 컴플라이언스", 3.3, 2.9, "G", None, "r"),
          ("임직원 건강 · 다양성", 2.7, 3.1, "S", None, "r"), ("지역사회 상생", 2.4, 2.6, "S", None, "r")]
for k, (nm, sx, sy, c, rk, side) in enumerate(issues):
    px, py = mx(sx), my(sy)
    big = rk is not None
    rr = 0.17 if big else 0.085
    pebble(s, px, py, rr, rr * 0.94, seed=40 + k, wob=0.06, n=7, fill=CAT[c])
    if big:
        ctext(s, px, py, 0.4, 0.3, P(str(rk), S("semi", 10.5, LINEN if c == "E" else BARK), a="c"))
    st = S("med", 9, BARK) if big else S("reg", 8.5, BARK2)
    w = text_fit_w([P(nm, st)]) + 0.06
    if side == "r":
        lab(s, px + rr + 0.07, py - 0.12, w, nm, st)
    elif side == "l":
        lab(s, px - rr - 0.07 - w, py - 0.12, w, nm, st, a="r")
    else:
        lab(s, px - w / 2, py + rr + 0.03, w, nm, st, a="c")
rx, rw = cx(8) + 0.1, CR - cx(8) - 0.1
lab(s, rx, 2.25, rw, "중대 이슈 다섯", S(SER5, 13, BARK))
line(s, rx, 2.62, rx + rw, 2.62, MOSS, 1.0)
top5 = [("포장재 순환", "리필 회수율 78% · 재활용 가능 포장 92%", "p.16"),
        ("기후변화 대응", "2030년 절대 배출 −42% 경로 관리", "p.08"),
        ("원료 추적성 · 생물다양성", "구매액 가중 추적률 79%", "p.12"),
        ("제품 안전 · 성분 투명성", "전 성분 공개 · 2025년 회수 0건", "별도 보고"),
        ("농가 공정거래", "공정거래 인증 41곳 / 46곳", "p.14")]
for i, (nm, d, pg) in enumerate(top5):
    y = 2.74 + i * 0.7
    hero(s, rx, y + 0.07, 0.5, [(str(i + 1), S(SP3, 24, TERRA))], 24)
    lab(s, rx + 0.48, y + 0.02, rw - 1.3, nm, S(SER5, 12, BARK))
    lab(s, rx + 0.48, y + 0.3, rw - 0.5, d, S("reg", 9, BARK2))
    text(s, rx + rw - 0.9, y + 0.05, 0.9, 0.22, P(cgr(pg, 10.5, BARK2, wf=SER4, nf=SP4), a="r"), wrap=False, check=False)
    if i < 4:
        line(s, rx + 0.48, y + 0.64, rx + rw, y + 0.64, RULE, 0.5)


# ════════════════════════════════════════════════════════════════════
# 간지 (3종 색 변주)
# ════════════════════════════════════════════════════════════════════
def divider(num, en, title, statement, pages, bg1, bg2, fg, numc, ring_fill, ring_alpha, line_c, line_alpha, notes,
            seed, rc=(2.55, 4.2)):
    """포스터급 간지 — 장 색 그라디언트 풀블리드 + 반투명 나이테 누적(중심으로 갈수록 밝아짐/짙어짐) + 심에 장 번호."""
    s = D.slide(L_CHAP, notes)
    bg(s, grad=[(0, bg1), (1, bg2)], angle=55)
    G = RingGeo(rc[0], rc[1], seed, npts=12, wob=0.05)
    for j, r in enumerate([9.4, 8.6, 7.85, 7.15, 6.5, 5.9, 5.35]):
        ff(s, G.cmds(r), line=line_c, lw=0.6, lalpha=line_alpha * (0.35 + 0.08 * j))
    for r in [4.65, 4.12, 3.62, 3.17, 2.76, 2.4, 2.08, 1.8]:
        ff(s, G.cmds(r), fill=ring_fill, alpha=ring_alpha, line=line_c, lw=0.75, lalpha=line_alpha)
    hero(s, rc[0] - 2.2, rc[1] - SP_CAP * 175 / 72 / 2, 4.4, [(num, S(SP2, 175, numc, spc=-4))], 175, a="c")
    x0, w0 = cx(7) + 0.1, CR - cx(7) - 0.1
    text(s, x0, 2.15, w0, 0.3, P(cgr(f"CHAPTER {num}   ·   {en.upper()}", 10.5, numc, spc=2.0)), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S(SER5, 46, fg, spc=-1.5), ls=1.1))
    fill_tf(s.placeholders[1].text_frame, P(statement, S("reg", 14, fg), ls=1.55))
    _check_fit(P(statement, S("reg", 14, fg), ls=1.55), w0 - 0.1, 1.2, label="chapter body")
    y = 5.05
    ln_ = line(s, x0, y, CR, y, fg, 0.5)
    for i, (pg, t) in enumerate(pages):
        yy = y + 0.1 + i * 0.29
        lab(s, x0, yy + 0.01, 0.6, pg, S(SP4, 11, numc))
        lab(s, x0 + 0.55, yy + 0.02, w0 - 0.55, t, S("reg", 10.5, fg))
    text(s, CR - 3.4, 7.04, 3.4, 0.24, P(cgr("ONGYEOL  ·  2025 ", 9, numc, spc=1.4) + [("지속가능성 보고서", S(SER4, 8, numc))], a="r"),
         wrap=False, check=False)
    return s


divider("01", "Climate", "기후",
        "2025년 배출량은 14,000톤이다. 그중 90%가 원료와 포장, 운송에서 나온다. 그래서 감축은 공급망에서 시작한다.",
        [("08", "배출의 90%는 공장 밖에 있다"), ("09", "2030년 감축 경로와 1,070톤의 격차"), ("10", "2021 → 2025 감축 요인")],
        MOSS_D, MOSS_DD, LINEN, LINEN, LINEN, 0.07, MOSS_LL, 0.42,
        "[03 간지 · 챕터 — 모스] 시그니처 나이테를 반투명 린넨(7%) 8겹으로 쌓아 중심으로 갈수록 밝아지게 하고, 심에 장 번호(Spectral ExtraLight 175pt)를 둡니다. 배경은 모스 셰이드 2색 그라디언트이며, 다른 장은 배경 그라디언트와 링 색만 바꿉니다.", seed=31)

# ════════════════════════════════════════════════════════════════════
# 08 Scope 도넛
# ════════════════════════════════════════════════════════════════════
s = body("2025년 배출량 14,000톤의 90%는 공장 밖, 원료와 포장과 운송에서 나온다", ("01", "기후", "Scope 1 · 2 · 3"),
         src="주: GHG 프로토콜 기준, Scope 2는 시장 기반. Scope 3는 구매 원료·포장재·운송·사용 후 처리 등 6개 범주 산정\n출처: 온결 웰니스 온실가스 인벤토리 2025(제3자 제한적 보증)",
         notes="[02 본문 · 도넛 + 구성 막대] 도넛은 네이티브 차트(우클릭 > 데이터 편집), 조각 3개 이하. 가장 큰 조각만 테라코타, 나머지는 모스·오커. 가운데 수치와 오른쪽 지시선 라벨은 텍스트 상자이므로 값을 바꾸면 함께 고치세요.")
SC = [380, 1020, 12600]
cd = CategoryChartData()
cd.categories = ["Scope 1", "Scope 2", "Scope 3"]
cd.add_series("배출량 (tCO₂e)", SC, number_format="#,##0")
DS = 3.7
DX, DY = 1.25, 2.45
DPL = (0.02, 0.02, 0.96, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9, BARK2, face=SER_CH, plot_layout=DPL)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
dn.find(qn("c:holeSize")).set("val", "70")
dn.find(qn("c:firstSliceAng")).set("val", "60")
ser = ch.plots[0].series[0]
for i, col in enumerate([OCHRE, MOSS, TERRA]):
    fill_of(ser.points[i].format, col, line=LINEN, lw=1.5)
chart_serif(ch)
ccx, ccy, R = DX + DS / 2, DY + DS / 2, DS * 0.48
hero(s, ccx - 1.0, ccy - 0.62, 2.0, [("90%", S(SP3, 50, BARK, spc=-1))], 50, a="c")
ctext(s, ccx, ccy + 0.3, 2.0, 0.26, P(cgr("Scope 3", 13, TERRA_D), a="c"))
ctext(s, ccx, ccy + 0.56, 2.0, 0.24, P("12,600 tCO₂e", S("reg", 9, BARK2), a="c"))


def polar(deg, r):
    a = math.radians(deg)
    return ccx + r * math.sin(a), ccy - r * math.cos(a)


tot = sum(SC)
FSA = 60
callouts = [(FSA + SC[0] / tot * 360 / 2, "Scope 1", "380t · 2.7%", "공장 보일러 · 업무용 차량"),
            (FSA + (SC[0] + SC[1] / 2) / tot * 360, "Scope 2", "1,020t · 7.3%", "전력 사용(시장 기반)")]
lys = []
for ang, nm, val, desc in callouts:
    x1, y1 = polar(ang, R * 1.02)
    x2, y2 = polar(ang, R * 1.12)
    ly = y2 - 0.13
    if lys and ly - lys[-1] < 0.62:
        ly = lys[-1] + 0.62
    lys.append(ly)
    lx = 5.3
    line(s, x1, y1, x2, y2, BARK3, 0.5)
    line(s, x2, y2, x2 + 0.18, ly + 0.13, BARK3, 0.5)
    line(s, x2 + 0.18, ly + 0.13, lx - 0.08, ly + 0.13, BARK3, 0.5)
    text(s, lx, ly, 2.3, 0.26, P(cgr(nm + "   ", 13, BARK) + [(val, S("semi", 9.5, BARK))]), wrap=False, check=False)
    lab(s, lx, ly + 0.27, 2.3, desc, S("reg", 9, BARK2))
rx, rw = cx(7) + 0.2, CR - cx(7) - 0.2
lab(s, rx, 2.3, rw, "Scope 3 배출 12,600톤은 어디서 나오나", S(SER5, 13, BARK))
line(s, rx, 2.68, rx + rw, 2.68, MOSS, 1.0)
s3 = [("구매 원료", 6930, TERRA), ("포장재", 2520, MOSS_L), ("운송 · 물류", 1890, MOSS_L), ("사용 후 처리 · 기타", 1260, MOSS_L)]
for i, (nm, v, col) in enumerate(s3):
    y = 2.86 + i * 0.66
    lab(s, rx, y, 2.6, nm, S("med", 10.5, BARK))
    lab(s, rx + rw - 1.6, y, 1.6, f"{N(v)}t · {v / 12600 * 100:.0f}%", S("semi" if i == 0 else "reg", 10, TERRA_D if i == 0 else BARK), a="r")
    box(s, rx, y + 0.33, rw, 0.1, fill=SAND, shape="round", adj=[0.5])
    box(s, rx, y + 0.33, rw * v / 12600 * 1.6, 0.1, fill=col, shape="round", adj=[0.5])
text(s, rx, 5.6, rw, 0.7, P("구매 원료 한 범주가 전체 배출의 절반(49.5%)이다. 감축 계획이 원료에서 출발하는 이유다.", S("reg", 10, BARK), ls=1.5))

# ════════════════════════════════════════════════════════════════════
# 09 감축 경로 — 라인
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[05 다크 · 히어로 차트] 슬라이드 전폭을 쓰는 네이티브 콤보 차트입니다. 면적(감축 경로, 위→아래 투명 그라디언트) + 선 2개(실적 린넨 2.5pt, 경로 점선). 데이터 편집에서 '경로 면적'과 '감축 경로' 열은 같은 값을 둡니다. 경로 초과 띠·레버 스택·끝 라벨은 도형이므로 값을 바꾸면 함께 옮기세요.")
bg(s, grad=[(0, MOSS_D), (1, MOSS_DD)], angle=90)
HT = "절대 배출은 2021년보다 12% 줄었지만, 2030년 −42% 경로보다 아직 1,070톤 높다"
fill_tf(s.shapes.title.text_frame, P(HT, S(SER5, 24, LINEN, spc=-0.4), ls=1.22))
_check_fit(P(HT, T_TITLE, ls=1.22), TITLE_W, TITLE_H, label="title")
kicker(s, "01", "기후", "Reduction pathway", color=OCHRE_L, sub=MOSS_LL)
source(s, "주: 감축 경로 = 2021년 15,900톤에서 2030년 9,220톤(−42%)까지 연 742톤 선형 감축. 1.5℃ 정렬 절대 감축 방식 준용. 레버별 감축량은 성장 효과 반영 후 순감축\n출처: 온결 웰니스 온실가스 인벤토리 2021–2025, 감축 목표 수립 보고서(2024)", color=SAND)
yrs = [str(y) for y in range(2021, 2031)]
act = [15900, 16400, 15800, 14900, 14000, None, None, None, None, None]
path = [round(15900 - i * (15900 - 9222) / 9) for i in range(10)]
assert path[4] == 12932 and path[9] == 9222
LX, LY, LW, LH = ML, 2.2, CW, 4.1
LPL = (0.025, 0.09, 0.765, 0.8)   # 왼쪽 0.29in: midCat 첫 라벨이 프레임 안에 들어가야 플롯이 밀리지 않는다
VM = 18000
X_, Y_, W_, H_ = LX + LPL[0] * LW, LY + LPL[1] * LH, LPL[2] * LW, LPL[3] * LH
lpx = lambda i: X_ + W_ * i / 9            # 면적 차트(midCat) — 점이 플롯 양 끝에 놓인다
lpy = lambda v: Y_ + H_ * (1 - v / VM)
# 경로 초과 띠 (차트 아래 z-order)
gap = [("M", lpx(0), lpy(act[0]))] + [("L", lpx(i), lpy(act[i])) for i in range(1, 5)] + \
      [("L", lpx(i), lpy(path[i])) for i in range(4, -1, -1)] + [("Z",)]
ff(s, gap, fill=TERRA, alpha=0.6)
cd = CategoryChartData()
cd.categories = yrs
cd.add_series("경로 면적", path, number_format="#,##0")
cd.add_series("실적", act, number_format="#,##0")
cd.add_series("감축 경로", path, number_format="#,##0")
gf = s.shapes.add_chart(XL_CHART_TYPE.AREA, E(LX), E(LY), E(LW), E(LH), cd)
ch = gf.chart
chart_base(ch, 9, SAND, face=SER_CH, plot_layout=LPL)
axis_style(ch.value_axis, visible=False, face=SER_CH)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VM, 0
axis_style(ch.category_axis, SAND, 9.5, line=MOSS_L, lw=1.0, face=SER_CH)
s_area, s_act, s_path = ch.plots[0].series
fill_of(s_area.format, MOSS_L)
spx = s_area._element.find(qn("c:spPr"))
for el in spx.findall(qn("a:solidFill")):
    spx.remove(el)
spx.insert(0, _gradfill([(0, MOSS_L, 0.5), (0.7, MOSS_L, 0.12), (1, MOSS_L, 0.0)], angle=90))
fill_of(s_act.format, None, line=LINEN, lw=2.5)
fill_of(s_path.format, None, line=MOSS_LL, lw=1.5, dash="dash")
area_line_combo(ch, idxs=(1, 2))
ch._chartSpace.find(".//" + qn("c:dispBlanksAs")).set("val", "gap")   # 2026 이후 실적 빈칸 = 끊김
lp = ch.plots[1]
for i in range(5):
    pt = lp.series[0].points[i]
    pt.marker.style = XL_MARKER_STYLE.CIRCLE
    pt.marker.size = 8 if i in (0, 4) else 6
    pt.marker.format.fill.solid()
    pt.marker.format.fill.fore_color.rgb = rgb(LINEN)
    pt.marker.format.line.color.rgb = rgb(MOSS_D)
pt = lp.series[1].points[9]
pt.marker.style = XL_MARKER_STYLE.CIRCLE
pt.marker.size = 8
pt.marker.format.fill.solid()
pt.marker.format.fill.fore_color.rgb = rgb(MOSS_LL)
pt.marker.format.line.color.rgb = rgb(MOSS_D)
chart_serif(ch)
legend_dots(s, ML, 2.2, [("실적", LINEN, "line"), ("1.5℃ 정렬 감축 경로", MOSS_LL, "dash"), ("경로 초과", TERRA, "dot")], tcol=SAND)
lab(s, lpx(0) + 0.1, lpy(15900) - 0.4, 1.2, "15,900", S(SER5, 11, LINEN))
lab(s, lpx(4) - 0.5, lpy(14000) - 0.42, 1.0, "14,000", S(SER6, 12, LINEN), a="c")
lab(s, lpx(4) - 0.5, lpy(12932) + 0.12, 1.0, "12,930", S(SER5, 10.5, MOSS_LL), a="c")
text(s, lpx(1.55), lpy(14000) + 0.18, 2.6, 0.46, [P("경로 초과 +1,070t", S("semi", 10.5, TERRA_LL)),
                                                 P("2025년 실적 14,000t − 경로 12,930t", S("reg", 8.5, SAND))], check=False)
text(s, lpx(9) - 2.45, lpy(9222) + 0.14, 2.4, 0.46, [P("2030 목표  9,220t", S(SER5, 11, LINEN), a="r"),
                                                    P("2021년 대비 −42%", S("reg", 8.5, SAND), a="r")], check=False)
# 레버 스택 — 2025 실적에서 2030 목표까지
xs_, sw_ = lpx(9) + 0.34, 0.2
line(s, lpx(4) + 0.12, lpy(14000), xs_ - 0.04, lpy(14000), SAND, 0.5, dash="dash")
line(s, lpx(9) + 0.1, lpy(9222), xs_ - 0.04, lpy(9222), SAND, 0.5, dash="dash")
text(s, xs_ - 0.02, 2.2, CR - xs_, 0.22, P("2030년까지 더 줄일 양", S(SER4, 9.5, SAND)), wrap=False, check=False)
hero(s, xs_ - 0.04, 2.52, CR - xs_, [("4,780", S(SP3, 34, LINEN, spc=-0.6)), (" tCO₂e", S("reg", 9, SAND))], 34)
LEV = [("원료 재설계", 2100, TERRA_L), ("재생전력 100%", 1020, OCHRE_L), ("리필 40% · 경량 용기", 1060, MOSS_LL), ("물류 모달 전환", 600, SAND)]
assert sum(v for _, v, _ in LEV) == 4780
top = 14000
for k, (nm, v, col) in enumerate(LEV):
    y1, y2 = lpy(top), lpy(top - v)
    box(s, xs_, y1, sw_, y2 - y1, fill=col, line=MOSS_D, lw=0.75)
    ly_ = 3.28 + k * 0.33
    line(s, xs_ + sw_, (y1 + y2) / 2, xs_ + sw_ + 0.14, ly_ + 0.11, SAND, 0.5)
    text(s, xs_ + sw_ + 0.18, ly_, CR - xs_ - sw_ - 0.18, 0.24,
         P([(nm + "  ", S("reg", 9, LINEN)), (f"{MINUS}{N(v)}", S("semi", 9, TERRA_LL if k == 0 else SAND))]), wrap=False, check=False)
    top -= v

# ════════════════════════════════════════════════════════════════════
# 10 감축 요인 — 워터폴
# ════════════════════════════════════════════════════════════════════
s = body("사업이 두 배로 크며 늘어난 5,200톤을 상쇄하고도, 배출을 1,900톤 더 줄였다", ("01", "기후", "Reduction drivers"),
         src="주: 사업 성장 = 2021년 배출 원단위를 2025년 생산량에 적용했을 때의 증가분. 기타 = 배출계수 갱신·냉매 교체\n출처: 온결 웰니스 온실가스 인벤토리 2021·2025, 감축 사업별 모니터링 기록",
         notes="[02 본문 · 워터폴] 네이티브 누적 막대(투명 '기준' 계열 + 합계·증가·감소 계열). 데이터 편집의 '기준' 열은 누적값입니다. 가장 큰 감축 요인 하나만 테라코타. 값 라벨·점선 커넥터·브래킷은 도형이므로 값을 바꾸면 함께 옮기세요.")
wc = ["2021\n배출량", "사업\n성장", "재생전력\n전환", "원료\n재설계", "리필·경량\n포장", "물류\n효율", "기타", "2025\n배출량"]
base_ = [0, 15900, 19620, 16760, 15120, 14300, 14000, 0]
tot_ = [15900, 0, 0, 0, 0, 0, 0, 14000]
up_ = [0, 5200, 0, 0, 0, 0, 0, 0]
dn_ = [0, 0, 1480, 2860, 1640, 820, 300, 0]
assert 15900 + 5200 - sum(dn_) == 14000
cd = CategoryChartData()
cd.categories = wc
for nm, v in (("기준", base_), ("합계", tot_), ("증가", up_), ("감소", dn_)):
    cd.add_series(nm, v, number_format="#,##0")
WX, WY, WW, WH = ML, 2.35, span(8), 3.95
WPL = (0.0, 0.14, 1.0, 0.66)
WM = 23500
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(WX), E(WY), E(WW), E(WH), cd)
ch = gf.chart
chart_base(ch, 9, BARK2, face=SER_CH, plot_layout=WPL)
axis_style(ch.value_axis, visible=False, face=SER_CH)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WM, 0
axis_style(ch.category_axis, BARK2, 9, line=MOSS, lw=1.0, face=SER_CH)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 62, 100
sb, st_, su, sd = pl.series
fill_of(sb.format, None)
fill_of(st_.format, MOSS_D)
fill_of(su.format, OCHRE)
fill_of(sd.format, MOSS_L)
fill_of(sd.points[3].format, TERRA)
chart_serif(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(WX, WY, WW, WH, WPL, 8, 62, WM)
levels = [15900, 21100, 19620, 16760, 15120, 14300, 14000]
for i in range(7):
    line(s, cc(i) + bw_ / 2, vy(levels[i]), cc(i + 1) - bw_ / 2, vy(levels[i]), BARK3, 0.5, dash="dash")
tops = [15900, 21100, 21100, 19620, 16760, 15120, 14300, 14000]
labs = ["15,900", "+5,200", "−1,480", "−2,860", "−1,640", "−820", "−300", "14,000"]
for i, (lb, tp) in enumerate(zip(labs, tops)):
    st = S(SER6, 10.5, TERRA_D) if i == 3 else (S(SER5, 10, BARK) if i in (0, 7) else S(SER4, 9.5, BARK))
    lab(s, cc(i) - 0.55, vy(tp) - 0.27, 1.1, lb, st, a="c")


def bracket(s, x1, x2, y, label, st):
    line(s, x1, y, x2, y, BARK3, 0.75)
    line(s, x1, y, x1, y + 0.07, BARK3, 0.75)
    line(s, x2, y, x2, y + 0.07, BARK3, 0.75)
    w = text_fit_w([P(label, st)]) + 0.18
    box(s, (x1 + x2) / 2 - w / 2, y - 0.12, w, 0.24, fill=LINEN, paras=P(label, st, a="c"), inset=0.02, inset_tb=0, check=False)


bracket(s, cc(2) - bw_ / 2, cc(6) + bw_ / 2, vy(21100) - 0.42, "감축 합계  −7,100t", S(SER5, 9.5, BARK))
legend_dots(s, ML, 2.28, [("합계", MOSS_D, "dot"), ("증가", OCHRE, "dot"), ("감축", MOSS_L, "dot"), ("최대 감축 요인", TERRA, "dot")])
rx, rw = cx(8) + 0.35, CR - cx(8) - 0.35
hero(s, rx - 0.04, 2.32, rw, [("40%", S(SP3, 66, TERRA, spc=-1.5))], 66)
text(s, rx, 3.32, rw, 0.42, P("감축량 7,100톤 가운데 원료 재설계의 몫 (2,860톤)", S("reg", 9.5, BARK2), ls=1.4))
line(s, rx, 3.85, rx + rw, 3.85, MOSS, 1.0)
notes_ = [("원료 재설계  −2,860t", "팜 유래 계면활성제를 쌀겨·코코넛 유래로 바꾸고, 향료 원료 9종의 산지를 옮겼다."),
          ("리필 · 경량 포장  −1,640t", "용기 무게를 18% 줄이고, 리필 판매 214만 건으로 새 병 생산을 대체했다."),
          ("재생전력 전환  −1,480t", "제천 공장 지붕 태양광 2.4MW와 전력구매계약으로 재생전력 82%.")]
yy = 3.98
for hd, ds in notes_:
    lab(s, rx, yy, rw, hd, S(SER5, 10.5, BARK))
    hh = ph_(P(ds, S("reg", 9, BARK2), ls=1.4), rw)
    text(s, rx, yy + 0.28, rw, hh + 0.03, P(ds, S("reg", 9, BARK2), ls=1.4))
    yy += 0.28 + hh + 0.16

# ════════════════════════════════════════════════════════════════════
# 11 간지 02
# ════════════════════════════════════════════════════════════════════
divider("02", "Ingredients & supply chain", "원료와 공급망",
        "병 속 원료의 79%는 어느 농가에서 왔는지 안다. 남은 21%를 찾는 일이 다음 3년의 과제다.",
        [("12", "원료군별 추적률"), ("13", "67개 협력사를 잇는 공급망"), ("14", "재생농업 전환 퍼널")],
        TERRA_D, TERRA_DD, LINEN, LINEN, LINEN, 0.07, TERRA_LL, 0.42,
        "[03 간지 · 챕터 — 테라코타] 간지 레이아웃의 배경을 테라코타 셰이드(#954F38→#7E412D) 그라디언트로 덮은 변주입니다. 본문 14pt 대비를 위해 원색 #B5654A 대신 셰이드를 씁니다. 나이테 중심은 위로 올려 01장과 다른 크롭을 만듭니다.", seed=47, rc=(2.4, 3.3))

# ════════════════════════════════════════════════════════════════════
# 12 원료 추적률 — 가로 막대 + 가중 계산 표
# ════════════════════════════════════════════════════════════════════
s = body("식물성 오일은 96%까지 산지를 추적하지만, 향료와 첨가물은 절반에도 못 미친다", ("02", "원료와 공급망", "Traceability"),
         src="주: 추적 = 농가 단위까지 원산지·재배 기록이 확인된 원료, 구매액 기준. 가중 추적률은 반올림 전 값의 합(78.7%)\n출처: 온결 웰니스 원료 추적 시스템(2025년 12월 말), 구매 원장",
         notes="[02 본문 · 가로 막대 7 + 계산 표 5] 네이티브 가로 막대, 위가 1위. 기준(50%) 미만 막대만 테라코타. 2027 목표 점선은 도형이므로 목표가 바뀌면 x = 플롯 시작 + 목표 ÷ 100 × 플롯 폭으로 옮기세요. 오른쪽 표의 기여도 = 구매 비중 × 추적률.")
ING = [("식물성 오일", 96, 34), ("허브 · 식물 추출물", 88, 22), ("계면활성제 원료", 74, 26), ("향료", 46, 8), ("기타 첨가물", 38, 10)]
cd = CategoryChartData()
cd.categories = [n for n, _, _ in ING]
cd.add_series("추적률(%)", [v for _, v, _ in ING], number_format='0"%"')
BX, BY, BW, BH = ML, 2.5, span(7), 3.75
BPL = (0.25, 0.03, 0.66, 0.9)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(BX), E(BY), E(BW), E(BH), cd)
ch = gf.chart
chart_base(ch, 10, BARK, face=SER_CH, plot_layout=BPL)
axis_style(ch.value_axis, visible=False, face=SER_CH)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 100, 0
axis_style(ch.category_axis, BARK, 10, line=MOSS, lw=1.0, face=SER_CH)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 85
ser = pl.series[0]
fill_of(ser.format, MOSS)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0"%"', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(10.5), rgb(BARK)
for i in (3, 4):
    fill_of(ser.points[i].format, TERRA)
    pd = ser.points[i].data_label
    pd.position = XL_LABEL_POSITION.OUTSIDE_END
    pd.font.size, pd.font.bold, pd.font.color.rgb = Pt(10.5), True, rgb(TERRA_D)
chart_serif(ch)
cy_, bh_, vx, (PX, PY, PW, PH) = bar_geom(BX, BY, BW, BH, BPL, 5, 85, 100, horizontal=True)
tx_ = vx(90)
line(s, tx_, PY - 0.1, tx_, PY + PH, MOSS_D, 0.75, dash="dash")
lab(s, tx_ - 1.6, PY - 0.36, 1.55, "2027 목표 90%", S(SER5, 9, MOSS_D), a="r")
lab(s, ML, 2.25, 4, "원료군별 추적률, 2025", S(SER5, 11.5, BARK))
rx = cx(8) - 0.05
cw_ = [1.45, 0.82, 0.72, CR - rx - 2.99]
lab(s, rx, 2.25, CR - rx, "가중 추적률 = Σ 구매 비중 × 추적률", S(SER5, 11.5, BARK))
tb = Table(s, rx, 2.68, cw_, [0.4] + [0.4] * 5 + [0.48])
for c, h in enumerate(["원료군", "구매 비중", "추적률", "기여(%p)"]):
    tb.cell(0, c, P(h, S("med", 8.5, BARK2), a="l" if c == 0 else "r"), ml=0 if c == 0 else 0.06)
tot = 0
for r, (nm, v, wgt) in enumerate(ING, 1):
    con = round(wgt * v / 100, 1)
    tot += con
    lowv = v < 50
    tb.cell(r, 0, P(nm, S("reg", 9.5, BARK)), ml=0)
    tb.cell(r, 1, P(f"{wgt}%", S("reg", 9.5, BARK), a="r"))
    tb.cell(r, 2, P(f"{v}%", S("semi" if lowv else "reg", 9.5, TERRA_D if lowv else BARK), a="r"))
    tb.cell(r, 3, P(f"{con:.1f}", S("reg", 9.5, BARK), a="r"))
    tb.hline(r, RULE, 0.5)
assert abs(tot - 78.7) < 0.05
tb.cell(6, 0, P("합계", S("semi", 10, BARK)), ml=0)
tb.cell(6, 1, P("100%", S("semi", 10, BARK), a="r"))
tb.cell(6, 2, P("", S("reg", 9.5, BARK)))
tb.cell(6, 3, P("78.7 ≈ 79%", S(SER6, 10.5, TERRA_D), a="r"))
tb.hline(0, MOSS, 1.0, side="T")
tb.hline(0, MOSS, 0.5)
tb.hline(5, MOSS, 0.75)
tb.finalize()
text(s, rx, 5.72, CR - rx, 0.6, P("향료·첨가물은 구매액의 18%지만, 추적되지 않은 원료 21%p 가운데 10.5%p를 차지한다.", S("reg", 9.5, BARK), ls=1.45))

# ════════════════════════════════════════════════════════════════════
# 13 공급망 줄기 다이어그램
# ════════════════════════════════════════════════════════════════════
s = body("원료가 매장에 닿기까지 67개 협력사를 거치며, 가공 단계의 2차 농가 추적률은 58%다", ("02", "원료와 공급망", "Supply chain"),
         src="주: 협력사 67곳 = 계약 농가 46 + 1차 가공 12 + 포장 7 + 물류 2. 제천 공장은 자사. 2차 농가 = 가공사가 직접 구매하는 비계약 농가\n출처: 온결 웰니스 협력사 등록부·현장 감사 기록(2025)",
         notes="[02 본문 · 줄기 프로세스] 단계 노드는 페블, 연결은 줄기처럼 굽이치는 1.5pt 곡선입니다. 라벨은 잎이 나듯 위·아래로 번갈아 둡니다. 문제 단계 1곳만 테라코타로 칠하고, 단계 수가 바뀌면 노드 x 간격을 균등하게 다시 잡으세요.")
stem_y = lambda x: 4.32 + 0.24 * math.sin(2 * math.pi * (x - ML) / 5.6 + 0.4)
spts = [(ML + 0.1 + i * (CR - ML - 0.2) / 40, stem_y(ML + 0.1 + i * (CR - ML - 0.2) / 40)) for i in range(41)]
ff(s, cr_open(spts), line=MOSS, lw=1.5, cap="rnd", tail="triangle", end_size="med")
nodes = [("원료 재배", "46", "곳", "계약 농가 · 6개국", "한국 31 · 스리랑카 5 · 인도 4 · 가나 3 · 페루 2 · 프랑스 1", ("1차 추적률 ", "100%")),
         ("1차 가공", "12", "곳", "착유 · 추출 협력사", "가공사가 따로 사들이는 2차 농가 원료가 섞인다", ("2차 농가 추적률 ", "58%")),
         ("제조", "자사", "", "제천 공장 1곳", "충전 · 포장 · 리필 병 세척까지 한 공장에서", ("재생전력 ", "82%")),
         ("포장", "7", "곳", "용기 · 라벨 협력사", "HDPE 용기 · 재생 종이 라벨 · 펌프", ("재생원료 함량 ", "61%")),
         ("물류 · 판매", "2", "곳", "물류 협력사 → 매장 38곳 · 온라인", "리필 병 회수도 같은 차량이 맡는다", ("리필 판매 ", "214만 건"))]
nx = [1.75, 4.1, 6.55, 9.0, 11.35]
for i, (nm, cnt, unit, who, desc, (mk, mv)) in enumerate(nodes):
    x = nx[i]
    y = stem_y(x)
    hot = i == 1
    pebble(s, x, y, 0.5, 0.36, seed=60 + i, wob=0.07, n=8, fill=TERRA if hot else SAND,
           line=None if hot else MOSS, lw=1.0)
    fg = LINEN if hot else BARK
    cst = S(SER5, 13, fg) if not cnt.isdigit() else S(SP3, 22, fg)
    ctext(s, x, y - 0.01, 1.0, 0.5, P([(cnt, cst)] + ([(unit, S(SER4, 10, fg))] if unit else []), a="c"))
    up = i % 2 == 0
    bw = 2.25
    bx = min(max(x - bw / 2, ML), CR - bw)
    if up:
        by = 2.28
        line(s, x, y - 0.38, x, 3.62, MOSS_L, 0.5)
    else:
        by = 5.02
        line(s, x, y + 0.38, x, 4.98, MOSS_L, 0.5)
    lab(s, bx, by, bw, nm, S(SER5, 13, BARK), a="c")
    lab(s, bx, by + 0.3, bw, who, S("med", 9.5, BARK), a="c")
    dh = ph_(P(desc, S("reg", 8.5, BARK2), a="c", ls=1.35), bw)
    text(s, bx, by + 0.55, bw, dh + 0.03, P(desc, S("reg", 8.5, BARK2), a="c", ls=1.35))
    text(s, bx, by + 0.62 + dh, bw, 0.26, P([(mk, S("reg", 9, BARK2)), (mv, S("semi", 10, TERRA_D if hot else BARK))], a="c"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 14 재생농업 전환 퍼널 — 가로 흐름
# ════════════════════════════════════════════════════════════════════
s = body("계약 농가 46곳 중 17곳이 재생농업 인증을 받았다. 병목은 토양 진단 단계다", ("02", "원료와 공급망", "Regenerative farming"),
         src="주: 2023–2025년 누적. 토양 진단 = 유기물·미생물 2회 검사, 인증 = 제3자 재생농업 인증. 진단비는 회당 120만 원\n출처: 온결 웰니스 농가 파트너십 프로그램 기록",
         notes="[02 본문 · 가로 퍼널] 단의 높이 = 농가 수 ÷ 46 × 2.8in. 단 사이 곡선 전환부는 자유곡선이므로 수치를 바꾸면 build 스크립트의 높이 계산을 따르거나 노드를 직접 끌어 맞추세요. 가장 큰 이탈 구간 1곳만 테라코타로 표시합니다.")
FN = [("계약 농가", 46, "전체 계약 농가"), ("전환 교육 이수", 43, "3회 과정 · 2023–25"), ("토양 진단 완료", 29, "유기물 · 미생물 2회"),
      ("재생농업 인증", 17, "제3자 인증")]
FC = [MOSS_LL, MOSS_L, MOSS, MOSS_D]
FT = [BARK, BARK, LINEN, LINEN]
yc, HMAX, bwid, tw = 4.2, 2.8, 1.32, 0.66
hs = [HMAX * n / 46 for _, n, _ in FN]
xs_ = [ML + i * (bwid + tw) for i in range(4)]
for i in range(4):
    h = hs[i]
    xa, xb = xs_[i], xs_[i] + bwid
    if i == 0:
        cmds = [("M", xa + 0.12, yc - h / 2), ("L", xb, yc - h / 2), ("L", xb, yc + h / 2), ("L", xa + 0.12, yc + h / 2),
                ("C", xa - 0.04, yc + h / 2, xa - 0.04, yc - h / 2, xa + 0.12, yc - h / 2), ("Z",)]
    else:
        hp = hs[i - 1]
        xt = xa - tw
        d = tw * 0.5
        cmds = [("M", xt, yc - hp / 2), ("C", xt + d, yc - hp / 2, xa - d, yc - h / 2, xa, yc - h / 2), ("L", xb, yc - h / 2)]
        if i == 3:
            cmds += [("C", xb + 0.16, yc - h / 2, xb + 0.16, yc + h / 2, xb, yc + h / 2)]
        else:
            cmds += [("L", xb, yc + h / 2)]
        cmds += [("L", xa, yc + h / 2), ("C", xa - d, yc + h / 2, xt + d, yc + hp / 2, xt, yc + hp / 2), ("Z",)]
    ff(s, cmds, fill=FC[i])
    hero(s, xa, yc - 0.27, bwid, [(str(FN[i][1]), S(SP3, 38, FT[i]))], 38, a="c")
    lab(s, xa - 0.1, yc + HMAX / 2 + 0.14, bwid + 0.3, FN[i][0], S(SER5, 11, BARK))
    lab(s, xa - 0.1, yc + HMAX / 2 + 0.42, bwid + 0.4, FN[i][2], S("reg", 8.5, BARK2))
for i in range(1, 4):
    n0, n1 = FN[i - 1][1], FN[i][1]
    xm = xs_[i] - tw / 2
    hot = i == 2
    col = TERRA_D if hot else BARK2
    lab(s, xm - 0.5, yc - hs[i - 1] / 2 - 0.5, 1.0, f"{MINUS}{n0 - n1}", S(SER6 if hot else SER5, 12 if hot else 10.5, col), a="c")
    lab(s, xm - 0.5, yc - hs[i - 1] / 2 - 0.27, 1.0, f"전환율 {n1 / n0 * 100:.0f}%", S("semi" if hot else "reg", 8.5, col), a="c")
    if hot:
        ff(s, [("M", xm - 0.32, yc - hs[i - 1] / 2 - 0.04), ("C", xm - 0.1, yc - hs[i - 1] / 2 - 0.14, xm + 0.1, yc - hs[i - 1] / 2 - 0.14,
                xm + 0.32, yc - hs[i - 1] / 2 - 0.04)], line=TERRA, lw=1.0, cap="rnd")
rx, rw = cx(8) + 0.35, CR - cx(8) - 0.35
lab(s, rx, 2.3, rw, "Bottleneck", S(CG6, 14, TERRA_D))
lab(s, rx, 2.6, rw, "병목은 토양 진단이다", S(SER5, 16, BARK))
text(s, rx, 3.08, rw, 1.1, P("교육을 마친 43곳 중 14곳이 진단을 받지 못했다. 회당 120만 원인 진단비를 소농이 먼저 내기 어려웠기 때문이다.", T_BODY, ls=1.55))
line(s, rx, 4.28, rx + rw, 4.28, MOSS, 1.0)
lab(s, rx, 4.38, rw, "2026년 조치", S(SER5, 11, BARK))
acts = [("진단비 전액 지원", "14곳 × 120만 원 = 1,680만 원"), ("인증 심사 동행", "진단을 마친 미인증 12곳"), ("2027년 목표", "인증 농가 30곳 (계약 농가의 65%)")]
for i, (a, b) in enumerate(acts):
    y = 4.7 + i * 0.5
    lab(s, rx, y, rw, a, S("med", 9.5, BARK))
    lab(s, rx, y + 0.22, rw, b, S("reg", 9, BARK2))

# ════════════════════════════════════════════════════════════════════
# 15 간지 03
# ════════════════════════════════════════════════════════════════════
divider("03", "Circularity & 2030", "순환과 2030",
        "리필 병은 평균 4.1번 쓰이고 돌아온다. 회수율을 90%로 올리면 7.9번이 된다.",
        [("16", "리필 병의 순환 구조"), ("17", "만들지 않은 병 214만 개"), ("18", "2025 성과표"), ("19", "2030 로드맵"), ("20", "부록 — 환경 데이터")],
        OCHRE, OCHRE_D, BARK, BARK, BARK, 0.055, BARK, 0.3,
        "[03 간지 · 챕터 — 오커] 오커 배경에는 밝은 글자 대신 웜 브라운 #3A352C를 씁니다(대비 4.8:1). 나이테는 브라운 5.5%를 쌓아 중심이 짙어지는 반대 변주. 포함 쪽이 5개를 넘으면 행 간격 0.29in를 0.26in로 줄입니다.", seed=59, rc=(2.7, 5.0))

# ════════════════════════════════════════════════════════════════════
# 16 리필 순환 — 사이클
# ════════════════════════════════════════════════════════════════════
s = body("리필 병 하나는 평균 4.1번 쓰인다. 회수율을 78%에서 90%로 올리면 7.9번이 된다", ("03", "순환", "Refill loop"),
         src="주: 사용 횟수 = 1 ÷ (1 − 회수율 × 검사 통과율 97%). 회수율 = 리필 병 출고량 대비 매장·택배 반납량, 연간 기준\n출처: 온결 웰니스 리필 병 이력 관리 시스템(2023–2025)",
         notes="[02 본문 · 순환 사이클] 고리는 노드 다섯 개를 지나는 닫힌 스플라인을 구간별로 잘라 화살촉을 단 곡선입니다. 손실(미회수·불합격)은 바깥으로 빠지는 점선 가지로 표시하고, 개선 레버인 단계 1곳만 테라코타로 칠합니다.")
CCX, CCY, RX_, RY_ = 4.05, 4.1, 2.45, 1.32
stages = [("구매", "매장 · 온라인", -90, 1.0), ("사용", "평균 5주", -18, 1.03), ("반납", "회수율 78%", 58, 0.98),
          ("세척 · 검사", "통과율 97%", 128, 1.02), ("재충전", "제천 공장", 200, 1.0)]
NP = [(CCX + RX_ * k * math.cos(math.radians(a)), CCY + RY_ * k * math.sin(math.radians(a))) for _, _, a, k in stages]
NRX, NRY = 0.66, 0.34
n_ = len(NP)
for i in range(n_):
    p0, p1, p2, p3 = NP[(i - 1) % n_], NP[i], NP[(i + 1) % n_], NP[(i + 2) % n_]
    Q = (p1, (p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6),
         (p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6), p2)

    def inside(pt, c):
        return ((pt[0] - c[0]) / (NRX + 0.1)) ** 2 + ((pt[1] - c[1]) / (NRY + 0.1)) ** 2 < 1

    t0 = next(t / 100 for t in range(1, 50) if not inside(bez_at(Q, t / 100), p1))
    t1 = next(t / 100 for t in range(99, 50, -1) if not inside(bez_at(Q, t / 100), p2))
    a_, b_, c_, d_ = bez_sub(Q, t0, t1)
    ff(s, [("M", a_[0], a_[1]), ("C", b_[0], b_[1], c_[0], c_[1], d_[0], d_[1])], line=MOSS, lw=1.5, tail="triangle", end_size="med", cap="rnd")
for i, ((nm, sub, a, k), (px, py)) in enumerate(zip(stages, NP)):
    hot = nm == "반납"
    pebble(s, px, py, NRX, NRY, seed=80 + i, wob=0.06, n=8, fill=TERRA if hot else SAND)
    fg, fg2 = (LINEN, LINEN) if hot else (BARK, BARK2)
    ctext(s, px, py, 1.3, 0.62, [P(nm, S(SER5, 11.5, fg), a="c", ls=1.1), P(sub, S("reg" if not hot else "semi", 8.5, fg2), a="c", ls=1.1)])
hero(s, CCX - 1.1, CCY - 0.5, 2.2, [("4.1", S(SP3, 50, BARK, spc=-1)), (" 회", S(SER4, 15, BARK))], 50, a="c")
ctext(s, CCX, CCY + 0.36, 2.4, 0.26, P("리필 병 1개의 평균 사용 횟수", S("reg", 9, BARK2), a="c"))
# 손실 가지
px, py = NP[2]
ff(s, [("M", px + 0.52, py + 0.18), ("C", px + 0.8, py + 0.42, px + 1.0, py + 0.62, px + 1.3, py + 0.66)], line=TERRA, lw=1.0, dash="dash", cap="rnd")
text(s, px + 1.38, py + 0.5, 1.7, 0.42, [P("미회수 22%", S("semi", 9.5, TERRA_D)), P("재활용 선별장으로", S("reg", 8.5, BARK2))], check=False)
px, py = NP[3]
ff(s, [("M", px - 0.5, py + 0.18), ("C", px - 0.75, py + 0.4, px - 0.95, py + 0.6, px - 1.2, py + 0.64)], line=BARK3, lw=1.0, dash="dash", cap="rnd")
text(s, ML, py + 0.72, 1.9, 0.42, [P("검사 불합격 3%", S("semi", 9.5, BARK2)), P("파쇄 후 재생원료", S("reg", 8.5, BARK2))], check=False)
rx, rw = cx(8) + 0.25, CR - cx(8) - 0.25
lab(s, rx, 2.3, rw, "회수율이 오르면", S(SER5, 13, BARK))
lab(s, rx, 2.6, rw, "사용 횟수는 가파르게 는다", S(SER5, 13, BARK))
tb = Table(s, rx, 3.08, [0.95, 1.05, rw - 2.0], [0.4, 0.46, 0.46, 0.46, 0.46])
for c, h in enumerate(["연도", "회수율", "병 1개 사용 횟수"]):
    tb.cell(0, c, P(h, S("med", 8.5, BARK2), a="l" if c == 0 else "r"), ml=0 if c == 0 else 0.06)
RF = [("2023", 61), ("2024", 71), ("2025", 78), ("2028 목표", 90)]
for r, (yv, rr_) in enumerate(RF, 1):
    uses = 1 / (1 - rr_ / 100 * 0.97)
    on = yv == "2025"
    tb.cell(r, 0, P(yv, S("semi" if on else "reg", 10, BARK)), ml=0)
    tb.cell(r, 1, P(f"{rr_}%", S("semi" if on else "reg", 10, BARK), a="r"))
    tb.cell(r, 2, P(f"{uses:.1f}회", S(SER6, 11, TERRA_D) if on else S(SER4, 11, BARK), a="r"))
    tb.hline(r, RULE, 0.5)
    if on:
        for c in range(3):
            tb.fill(r, c, COLHL)
tb.hline(0, MOSS, 1.0, side="T")
tb.hline(0, MOSS, 0.5)
tb.finalize()
text(s, rx, 5.48, rw, 0.85, P("회수율 12%p를 올리면 같은 병이 두 배 가까이 더 쓰인다. 2028년 목표를 90%로 잡은 이유다.", S("reg", 9.5, BARK), ls=1.5))

# ════════════════════════════════════════════════════════════════════
# 17 임팩트 — 214만 + 해바라기 씨앗 배열(점 1개 = 1톤)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DARK, notes="[05 다크 · 임팩트 숫자] 웜 브라운 방사 그라디언트 위에 숫자 하나(Spectral ExtraLight 210pt)와 8pt 주석의 극단 대비. 오른쪽 점 배열은 해바라기 씨앗 배열(황금각 137.508°) 데이터 도형으로 점 1개 = 플라스틱 1톤, 중심 오커 점 16개 = 2021년입니다. 값이 바뀌면 점 개수를 다시 그리고 두 나이테 링의 반지름(= 0.235 × √개수)도 맞춥니다.")
for p_ in list(s.placeholders):
    p_._element.getparent().remove(p_._element)
bg(s, grad=[(0, BARK_L), (1, BARK)], kind="circle")
kicker(s, "03", "순환", "What we did not make", y=1.2, color=OCHRE_L, sub=SAND)
hero(s, ML - 0.16, 1.9, 7.4, [("214", S(SP2, 210, TERRA_L, spc=-7)), (" 만 개", S(SER3, 46, SAND))], 210, ls=0.9)
text(s, ML, 4.3, 6.9, 1.26, P("2025년, 새 플라스틱 병 214만 개가 만들어지지 않았다.", S(SER5, 28, LINEN, spc=-0.8), ls=1.3))
text(s, ML, 5.6, 6.6, 0.62, P("리필 판매 214만 건 × 표준 용기(500mL HDPE) 42g = 플라스틱 89.9톤. 2021년(16.0톤)의 5.6배다.", S("reg", 10.5, SAND), ls=1.5))
PCX, PCY, PC = 10.3, 3.95, 0.235
G = RingGeo(PCX, PCY, 73, npts=10, wob=0.03)
ff(s, G.cmds(PC * math.sqrt(91) + 0.16), line=SAND, lw=0.6, lalpha=0.35)
ff(s, G.cmds(PC * math.sqrt(91) + 0.42), line=SAND, lw=0.5, lalpha=0.18)
for k in range(1, 91):
    r = PC * math.sqrt(k)
    th = math.radians(k * 137.508)
    d = 0.13 + 0.05 * (k / 90)
    px, py = PCX + r * math.cos(th), PCY + r * math.sin(th)
    dot = box(s, px - d / 2, py - d / 2, d, d, fill=OCHRE if k <= 16 else TERRA_L, shape="oval")
    if k > 16:
        set_fill(dot, TERRA_L, alpha=1.0 - 0.4 * (k - 16) / 74)
ff(s, G.cmds(PC * math.sqrt(16.5) + 0.02), line=OCHRE_L, lw=0.75, dash="dash")
c1 = (PCX + (PC * math.sqrt(16.5) + 0.05) * math.cos(math.radians(-35)), PCY + (PC * math.sqrt(16.5) + 0.05) * math.sin(math.radians(-35)))
ra_, rb_ = PC * math.sqrt(16.5) + 0.04, PC * math.sqrt(91) + 0.5
line(s, PCX + ra_ * math.cos(math.radians(128)), PCY + ra_ * math.sin(math.radians(128)),
     PCX + rb_ * math.cos(math.radians(128)), PCY + rb_ * math.sin(math.radians(128)), OCHRE_L, 0.5)
text(s, PCX + rb_ * math.cos(math.radians(128)) - 1.65, PCY + rb_ * math.sin(math.radians(128)) - 0.2, 1.6, 0.4,
     [P(cgr("2021", 8.5, OCHRE_L, nf=SP5), a="r"), P("중심 16개 = 16.0톤", S("reg", 8, OCHRE_L), a="r")], check=False)
ro = PC * math.sqrt(91) + 0.16
text(s, PCX + ro * 0.72 - 0.1, PCY - ro * 0.72 - 0.38, 1.5, 0.36, [P(cgr("2025", 8.5, SAND, nf=SP5)), P("누적 89.9톤", S("reg", 8, SAND))], check=False)
text(s, CR - 3.6, 6.5, 3.6, 0.22, P([("●", S("reg", 8, TERRA_L)), ("  점 1개 = 플라스틱 1톤  ·  90개 ≈ 89.9톤", S("reg", 8, SAND))], a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 18 성과표
# ════════════════════════════════════════════════════════════════════
s = body("일곱 개 목표 중 넷을 달성하고 둘은 근접했지만, 배출량은 경로에 못 미쳤다", ("03", "목표와 성과", "Scorecard"),
         src="주: 달성 = 2025 목표 충족, 근접 = 목표의 95% 이상, 미달 = 95% 미만. 용수 원단위는 낮을수록 좋음\n출처: 온결 웰니스 지속가능경영위원회 성과 점검(2026년 3월)",
         notes="[02 본문 · 성과표] 네이티브 표. 2025 열만 옅은 베이지 음영, 평가 열의 페블은 달성(모스)·근접(오커)·미달(테라코타) 3종 도형입니다. 행을 추가하면 페블을 복사해 새 행 높이 가운데에 맞추세요.")
G = [("기후", "온실가스 배출량 (tCO₂e)", "15,800", "14,900", "14,000", "12,930", "9,220", "미달"),
     ("", "재생전력 비율 (%)", "47", "64", "82", "80", "100 (2027)", "달성"),
     ("원료", "추적 가능 원료 비중 (%, 구매액 가중)", "61", "72", "79", "80", "100", "근접"),
     ("", "공정거래 인증 농가 (곳, 전체 46곳)", "26", "33", "41", "40", "46", "달성"),
     ("순환", "리필 판매 비중 (%, 매출 대비)", "14", "19", "24", "25", "40", "근접"),
     ("", "재활용 가능 포장 비율 (%)", "81", "88", "92", "90", "100", "달성"),
     ("운영", "제조 용수 원단위 (L/병)", "2.9", "2.4", "2.1", "2.2", "1.5", "달성")]
STC = {"달성": MOSS, "근접": OCHRE, "미달": TERRA}
cw_ = [0.9, 3.55, 1.0, 1.0, 1.05, 1.15, 1.35]
cw_.append(CW - sum(cw_))
tb = Table(s, ML, 2.3, cw_, [0.48] + [0.5] * 7)
hdr = ["영역", "지표 (단위)", "2023", "2024", "2025", "2025 목표", "2030 목표", "평가"]
for c, h in enumerate(hdr):
    st = S(SP5, 11, BARK) if h in ("2023", "2024", "2025") else S("med", 9, BARK2)
    tb.cell(0, c, P(h, st, a="l" if c in (0, 1, 7) else "r"), ml=0 if c == 0 else 0.06, mr=0.12 if c >= 2 else 0.06)
for r, row in enumerate(G, 1):
    for c, v in enumerate(row):
        if c == 7:
            tb.cell(r, c, P(v, S("med", 9.5, TERRA_D if v == "미달" else BARK)), ml=0.38)
            continue
        if c == 0:
            tb.cell(r, c, P(v, S(SER5, 10.5, BARK)), ml=0)
        elif c == 1:
            tb.cell(r, c, P(v, S("reg", 10, BARK)))
        else:
            st = S("semi", 10.5, BARK) if c == 4 else S("reg", 10, BARK if c >= 5 else BARK2)
            tb.cell(r, c, P(v, st, a="r"), mr=0.12)
    tb.fill(r, 4, COLHL)
    tb.hline(r, MOSS if r in (2, 4, 6) else RULE, 0.75 if r in (2, 4, 6) else 0.5)
tb.fill(0, 4, COLHL)
tb.hline(0, MOSS, 1.0, side="T")
tb.hline(0, MOSS, 0.75)
tb.hline(7, MOSS, 1.0)
tb.finalize()
for r, row in enumerate(G, 1):
    x, y, w, h = tb.cell_xy(r, 7)
    pebble(s, x + 0.2, y + h / 2, 0.085, 0.08, seed=100 + r, wob=0.06, n=7, fill=STC[row[7]])
legend_dots(s, ML, 6.08, [("달성 4", MOSS, "dot"), ("근접 2", OCHRE, "dot"), ("미달 1", TERRA, "dot")])

# ════════════════════════════════════════════════════════════════════
# 19 2030 로드맵 — 줄기 타임라인
# ════════════════════════════════════════════════════════════════════
s = body("2030년까지 배출 −42%, 원료 100% 추적, 리필 비중 40%로 간다", ("03", "2030", "Roadmap"),
         src="주: 2026년 이후는 계획. 목표 수치는 2025년 12월 이사회 의결 기준\n출처: 온결 웰니스 2030 지속가능경영 로드맵",
         notes="[02 본문 · 줄기 타임라인] 줄기는 지난 구간 실선, 남은 구간 점선(1.5pt 모스). 이정표는 잎이 나듯 위·아래로 번갈아 두고, '지금'은 테라코타 페블 + 링 하나로만 표시합니다. 이정표를 옮기면 가는 연결선(0.5pt)도 함께 옮기세요.")
ty = lambda x: 4.3 + 0.2 * math.sin(2 * math.pi * (x - ML) / 4.4 + 0.9)
NOWX = 4.75


def stem_pts(a, b, n):
    return [(a + (b - a) * i / n, ty(a + (b - a) * i / n)) for i in range(n + 1)]


ff(s, cr_open(stem_pts(ML, NOWX, 14)), line=MOSS, lw=1.5, cap="rnd")
ff(s, cr_open(stem_pts(NOWX, CR, 26)), line=MOSS, lw=1.5, dash="dash", cap="rnd")
MS = [(1.3, "2021", "기준연도", "배출 15,900t 산정 · 제천에 첫 리필 스테이션", "u", "past"),
      (2.95, "2023", "추적의 시작", "원료 추적 시스템 도입 · 재생전력 47%", "d", "past"),
      (NOWX, "2025", "지금", "재생전력 82% · 리필 매장 38곳 · 배출 14,000t", "u", "now"),
      (6.45, "2026", "향료 공급망", "향료 2차 협력사 전수 추적 · 토양 진단비 지원 14곳", "d", "fut"),
      (8.15, "2027", "전력 전환 완료", "재생전력 100% · 추적 가능 원료 90%", "u", "fut"),
      (9.85, "2028", "회수의 해", "리필 병 회수율 90% · 리필 매장 80곳", "d", "fut"),
      (12.05, "2030", "약속", "배출 9,220t (−42%) · 원료 100% 추적 · 리필 비중 40%", "u", "fut")]
for x, yr, ttl, desc, side, kind in MS:
    y = ty(x)
    if kind == "now":
        pebble(s, x, y, 0.27, 0.25, seed=7, wob=0.05, line=TERRA, lw=0.75)
        pebble(s, x, y, 0.13, 0.12, seed=8, wob=0.05, fill=TERRA)
    elif kind == "past":
        pebble(s, x, y, 0.1, 0.095, seed=int(yr), wob=0.06, fill=MOSS)
    else:
        pebble(s, x, y, 0.1, 0.095, seed=int(yr), wob=0.06, fill=LINEN, line=MOSS, lw=1.0)
    last = yr == "2030"
    bw = 2.0 if last else (1.85 if yr == "2027" else 2.3)
    bx = x - bw + 0.02 if last else x - 0.02
    al = "r" if last else "l"
    if side == "u":
        line(s, x, 3.62, x, y - (0.3 if kind == "now" else 0.14), MOSS_L, 0.5)
        by = 2.3
    else:
        line(s, x, y + 0.14, x, 4.98, MOSS_L, 0.5)
        by = 5.02
    ins = 0.1
    col = TERRA_D if kind == "now" else BARK
    lab(s, bx + (0 if last else ins), by, bw - ins, yr, S(SP4, 17, TERRA if kind == "now" else BARK), a=al)
    lab(s, bx + (0 if last else ins), by + 0.4, bw - ins, ttl, S(SER5, 11.5, col), a=al)
    text(s, bx + (0 if last else ins), by + 0.7, bw - ins - (ins if last else 0), 0.58, P(desc, S("reg", 9, BARK2), a=al, ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 20 부록 — 환경 데이터 표
# ════════════════════════════════════════════════════════════════════
s = body("부록 — 환경 데이터 5개년, 2021–2025", ("A", "부록", "Environmental data"),
         src="주: Scope 2는 시장 기반. 집약도·플라스틱 절감은 반올림 전 값으로 계산. 리필 1건 = 표준 용기(500mL HDPE, 42g) 1개 대체\n출처: 온결 웰니스 온실가스 인벤토리(제3자 제한적 보증), 사업보고서, 리필 이력 관리 시스템",
         notes="[02 본문 · 데이터 부록] 9.5pt 네이티브 표. 영역이 바뀌는 행 위에만 모스 0.75pt 선, 나머지는 0.5pt 베이지 선입니다. 2025 열은 옅은 베이지 음영. GRI 열은 지표 번호만 적고 본문 각주에서 참조합니다.")
AP = [("온실가스", "Scope 1", "tCO₂e", ["420", "430", "410", "400", "380"], "305-1"),
      ("", "Scope 2 (시장 기반)", "tCO₂e", ["2,050", "1,880", "1,620", "1,310", "1,020"], "305-2"),
      ("", "Scope 3", "tCO₂e", ["13,430", "14,090", "13,770", "13,190", "12,600"], "305-3"),
      ("", "합계", "tCO₂e", ["15,900", "16,400", "15,800", "14,900", "14,000"], "—"),
      ("", "탄소 집약도", "tCO₂e/억 원", ["38.6", "32.9", "26.5", "20.9", "16.6"], "305-4"),
      ("에너지", "재생전력 비율", "%", ["18", "31", "47", "64", "82"], "302-1"),
      ("용수", "제조 용수 원단위", "L/병", ["3.6", "3.3", "2.9", "2.4", "2.1"], "303-5"),
      ("순환", "리필 판매", "만 건", ["38", "71", "112", "158", "214"], "301-3"),
      ("", "플라스틱 절감", "t", ["16.0", "29.8", "47.0", "66.4", "89.9"], "301-3"),
      ("경영", "매출", "억 원", ["412", "498", "596", "712", "842"], "201-1")]
# 정합성 검사
for j in range(5):
    s1, s2, s3, tt = (int(AP[k][3][j].replace(",", "")) for k in range(4))
    assert s1 + s2 + s3 == tt
    rev = int(AP[9][3][j])
    assert abs(tt / rev - float(AP[4][3][j])) < 0.06, (tt / rev, AP[4][3][j])
    assert abs(int(AP[7][3][j]) * 0.42 - float(AP[8][3][j])) < 0.06
cw_ = [1.05, 2.6, 1.35] + [1.05] * 5 + [0]
cw_[-1] = CW - sum(cw_)
tb = Table(s, ML, 2.25, cw_, [0.42] + [0.36] * 10)
for c, h in enumerate(["영역", "지표", "단위", "2021", "2022", "2023", "2024", "2025", "GRI"]):
    st = S(SP5, 11, BARK) if h.isdigit() else S("med", 9, BARK2)
    tb.cell(0, c, P(h, st, a="r" if c >= 3 else "l"), ml=0 if c == 0 else 0.06, mr=0.12 if c >= 3 else 0.06)
for r, (grp, nm, unit, vals, gri) in enumerate(AP, 1):
    tot_row = nm == "합계"
    tb.cell(r, 0, P(grp, S(SER5, 10, BARK)), ml=0)
    tb.cell(r, 1, P(nm, S("semi" if tot_row else "reg", 9.5, BARK)))
    tb.cell(r, 2, P(unit, S("reg", 8.5, BARK2)))
    for j, v in enumerate(vals):
        st = S("semi", 9.5, BARK) if (j == 4 or tot_row) else S("reg", 9.5, BARK)
        tb.cell(r, 3 + j, P(v, st, a="r"), mr=0.12)
    tb.cell(r, 8, P(gri, S("reg", 8.5, BARK2), a="r"), mr=0.12)
    tb.fill(r, 7, COLHL)
    tb.hline(r, MOSS if r in (5, 6, 7, 9) else RULE, 0.75 if r in (5, 6, 7, 9) else 0.5)
tb.fill(0, 7, COLHL)
tb.hline(0, MOSS, 1.0, side="T")
tb.hline(0, MOSS, 0.75)
tb.hline(10, MOSS, 1.0)
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 21 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[뒤표지] 표지의 나이테 단면을 오른쪽 아래로 크롭해 다시 쓰고, 바깥에 테라코타 점선 링 하나(= 다음 해, 2026)를 더했습니다. 표지 REFILL 값을 바꾸면 이 장도 같이 바뀝니다. 의견 요청 문장·발행 안내·문의처 3칸만 남깁니다.")
for p_ in list(s.placeholders):
    p_._element.getparent().remove(p_._element)
bg(s, grad=[(0, LINEN), (1, LINEN_D)], angle=0)
G, bnd = tree_section(s, 11.35, 6.75, seed=23, core=0.85, outer=3.75, labels=False, next_ring=True, contours=(5.4, 6.1))
nr = 3.75 + 0.95
text(s, 11.45, 6.75 - nr * 1.0 - 0.52, 1.9, 0.44, [P(cgr("2026", 11, TERRA_D, nf=SP5)), P("다음 나이테 — 2027년 6월 보고", S(SER4, 8, TERRA_D))], check=False)
text(s, ML, 1.72, 6, 0.3, P(cgr("THANK YOU FOR READING", 11, TERRA_D, spc=2.4)), wrap=False, check=False)
text(s, ML, 2.1, 6.2, 1.5, P("이 보고서에 대한\n의견을 기다립니다", S(SER5, 40, BARK, spc=-1.5), ls=1.15), check=False)
text(s, ML, 3.85, 5.4, 0.8, P("온결 웰니스는 매년 6월 지속가능성 보고서를 낸다. 수치는 2026년 5월 31일 기준이며, 온실가스 데이터는 제3자 제한적 보증을 받았다.", S("reg", 11, BARK2), ls=1.55))
back = [("CONTACT", "지속가능경영실\nimpact@ongyeol.example"), ("ADDRESS", "충청북도 제천시 봉양읍\n숲길 120 (가상 주소)"),
        ("NEXT REPORT", "2027년 6월 발행 예정")]
for i, (k, v) in enumerate(back):
    x = ML + i * 1.95
    text(s, x, 6.08, 1.85, 0.2, P(cgr(k, 9, TERRA_D, spc=1.6)), wrap=False, check=False)
    text(s, x, 6.34, 1.85, 0.48, P(v, S("reg", 9, BARK), ls=1.35), check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
