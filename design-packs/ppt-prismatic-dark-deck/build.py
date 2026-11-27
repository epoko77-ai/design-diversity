# -*- coding: utf-8 -*-
"""ppt-prismatic-dark-deck v5 — 가상 XR 광학 기업 '베일라 옵틱스' 기술 쇼케이스 겸 시리즈 B 덱 템플릿.
시그니처: 분광 팬(백색 입사광 → 프리즘 → 시안·마젠타·앰버 3밴드 + 헤어라인 광선 + 굴절각 주석)과 스펙트럼 라인.
"""
import os, sys, math, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                                   # noqa
from kit import _check_fit, _clr, _gradfill, _DASH  # noqa
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from lxml import etree

# ── 팔레트(원본 tokens.json 그대로 + 같은 계열 셰이드 1) ──────────────────────
BG, SURF, TXT, MUT = "0B0E1A", "141A2E", "E8EAF0", "8A90A6"
CY, MG, AM, BRD, DN = "22D3EE", "D946EF", "FBBF24", "1E2336", "F87171"
MUT2 = "5A6078"                     # text_muted 셰이드(같은 색상 계열)
PRISM_H = [(0, CY), (0.5, MG), (1, AM)]
PRISM_V = [(0, AM), (0.5, MG), (1, CY)]

GM3, GM4, GM5 = face("geistmono", 300), face("geistmono", 400), face("geistmono", 500)
GMN = "Geist Mono"
ML, MR, CW = 0.7, 12.633, 11.933


def mono(s, c=MUT, spc=0.6, k=None):
    return S(k or GM4, s, c, spc=spc)


def kick(c=CY, s=9):
    return S(GM5, s, c, spc=1.8)


# ── 로컬 헬퍼(kit 제안 대상) ────────────────────────────────────────────────
def _sp(x):
    return x if isinstance(x, etree._Element) else x._element.spPr


def glow(shape, color, rad=5, alpha=0.3):
    """spPr에 a:effectLst/a:glow 삽입(ln 뒤)."""
    spPr = _sp(shape)
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    eff = etree.Element(qn("a:effectLst"))
    g = etree.SubElement(eff, qn("a:glow"))
    g.set("rad", str(int(rad * 12700)))
    g.append(_clr(color, alpha))
    anchor = None
    for tag in ("a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill",
                "a:prstGeom", "a:custGeom", "a:xfrm"):
        anchor = spPr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is None:
        spPr.insert(0, eff)
    else:
        anchor.addnext(eff)
    return shape


def grad_ln(shape, stops, angle=0):
    """선 채움을 그라디언트로(a:ln 첫 자식)."""
    ln = _sp(shape).find(qn("a:ln"))
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        for el in ln.findall(qn(tag)):
            ln.remove(el)
    ln.insert(0, _gradfill(stops, angle))
    return shape


def gtext(tb, stops, angle=90):
    """텍스트 런 채움을 그라디언트로(프리즘 그라디언트 텍스트)."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        sf = rPr.find(qn("a:solidFill"))
        if sf is not None:
            sf.addprevious(_gradfill(stops, angle))
            rPr.remove(sf)
    return tb


def lerp(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)


def _ang(p0, p1):
    return math.degrees(math.atan2(abs(p1[1] - p0[1]), abs(p1[0] - p0[0])))


def adir(p0, p1):
    return math.degrees(math.atan2(p1[1] - p0[1], p1[0] - p0[0]))


def far(p, deg, L):
    return (p[0] + L * math.cos(math.radians(deg)), p[1] + L * math.sin(math.radians(deg)))


def arc_pts(c, r, a0, a1, n=40):
    return [far(c, a0 + (a1 - a0) * i / n, r) for i in range(n + 1)]


def ray(s, p0, p1, col, w=0.75, a0=0.9, a1=None, src=None, gl=None, dash=None):
    ln = line(s, p0[0], p0[1], p1[0], p1[1], col, w, dash=dash)
    grad_ln(ln, [(0, src or col, a0), (1, col, a0 if a1 is None else a1)], _ang(p0, p1))
    if gl:
        glow(ln, col, gl[0], gl[1])
    return ln


def gline(s, x1, y1, x2, y2, w=1.25, stops=PRISM_H, gl=(5, .3), gc=MG):
    ln = line(s, x1, y1, x2, y2, TXT, w)
    grad_ln(ln, stops, _ang((x1, y1), (x2, y2)))
    if gl:
        glow(ln, gc, gl[0], gl[1])
    return ln


def dot(s, c, d, col, gl=(6, .45)):
    o = box(s, c[0] - d / 2, c[1] - d / 2, d, d, fill=col, shape="oval")
    if gl:
        glow(o, col, *gl)
    return o


def ring(s, c, d, col, lw=1.0, fill=BG, gl=(5, .4), stops=None):
    o = box(s, c[0] - d / 2, c[1] - d / 2, d, d, fill=fill, line=col, lw=lw, shape="oval")
    if stops:
        grad_ln(o, stops, 90)
    if gl:
        glow(o, col, *gl)
    return o


def prism(s, apex, side, up=True, lw=1.25, ga=.10):
    h = side * math.sqrt(3) / 2
    by = apex[1] + h if up else apex[1] - h
    B, C = (apex[0] - side / 2, by), (apex[0] + side / 2, by)
    sh = poly(s, [apex, C, B], fill=TXT, line=TXT, lw=lw, closed=True)
    set_fill(sh, grad=[(0, TXT, .11), (1, CY, .03)], angle=90 if up else 270)
    grad_ln(sh, [(0, TXT, .95), (0.55, CY, .9), (1, MG, .9)], 90 if up else 270)
    glow(sh, CY, 4, ga)
    return apex, B, C


def bands(s, o, dirs, L, alphas=(.5, .04), fade_angle=0, cols=(AM, MG, CY)):
    """분광 밴드 3개: o에서 dirs[0..3] 사이를 3등분한 쐐기, 거리 방향 알파 페이드."""
    for k, col in enumerate(cols):
        w = poly(s, [o, far(o, dirs[k], L), far(o, dirs[k + 1], L)], fill=col)
        set_fill(w, grad=[(0, col, alphas[0]), (1, col, alphas[1])], angle=fade_angle)


def hairs(s, o, d0, d1, L, n=25, cols=(AM, MG, CY), w=0.5, src=TXT, rev=False):
    for k in range(n):
        t = k / (n - 1)
        col = cols[min(2, int(t * 3))]
        a = .22 + .5 * abs(math.sin(k * 1.9))
        p = far(o, d0 + (d1 - d0) * t, L)
        if rev:
            ray(s, p, o, col, w, a0=a * .35, a1=.85, src=None)
        else:
            ln = line(s, o[0], o[1], p[0], p[1], col, w)
            grad_ln(ln, [(0, src, .85), (0.22, col, a), (1, col, a * .3)], _ang(o, p))


def angle_mark(s, v, a0, a1, r, runs, lab, col=MUT, lw=0.75):
    poly(s, arc_pts(v, r, a0, a1, 18), line=col, lw=lw, closed=False)
    text(s, lab[0], lab[1], lab[2], 0.22, P(runs, a=lab[3] if len(lab) > 3 else "l"), wrap=False)


def theta(label, val, col=MUT, size=9):
    return [(label + " ", S("reg", size, col)), (val, mono(size, col, 0.2))]


def tick(s, x=ML, y=0.635):
    gline(s, x, y, x + 0.36, y, 2.0, gl=(4, .45))


# chart XML 헬퍼
def c_sp(fmt):
    return fmt._element.get_or_add_spPr()


def cfill(fmt, stops=None, color=None, alpha=None, angle=90, none=False):
    spPr = c_sp(fmt)
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    if none:
        new = etree.Element(qn("a:noFill"))
    elif stops:
        new = _gradfill(stops, angle)
    else:
        new = etree.Element(qn("a:solidFill"))
        new.append(_clr(color, alpha))
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(new)
    else:
        spPr.insert(0, new)


def cline(fmt, color=None, w=1.0, stops=None, angle=0, dash=None, none=False):
    if none:
        fmt.line.fill.background()
        return
    fmt.line.width = Pt(w)
    if stops:
        ln = c_sp(fmt).find(qn("a:ln"))
        for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
            for el in ln.findall(qn(tag)):
                ln.remove(el)
        ln.insert(0, _gradfill(stops, angle))
    else:
        fmt.line.color.rgb = rgb(color)
    if dash:
        fmt.line.dash_style = _DASH[dash]


def cglow(fmt, color, rad=5, alpha=.3):
    glow(c_sp(fmt), color, rad, alpha)


def vlabels(ser, size=11, col=TXT, pos=XL_LABEL_POSITION.OUTSIDE_END, fmt="#,##0"):
    dl = ser.data_labels
    dl.show_value = True
    dl.position = pos
    dl.number_format = fmt
    dl.number_format_is_linked = False
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(col)
    dl.font.name = GMN


def add_chart(s, kind, x, y, w, h, cd):
    return s.shapes.add_chart(kind, E(x), E(y), E(w), E(h), cd).chart


# ── 덱·레이아웃 ─────────────────────────────────────────────────────────────
D = Deck({"name": "VEYLA Prismatic Dark",
          "colors": {"dk1": BG, "lt1": TXT, "dk2": SURF, "lt2": MUT, "accent1": CY, "accent2": MG,
                     "accent3": AM, "accent4": DN, "accent5": BRD, "accent6": MUT2, "hlink": CY, "folHlink": MG},
          "major": "Pretendard SemiBold", "minor": "Pretendard"})
L_COV, L_FIELD, L_DIV = "VX 01 표지 · 분광 팬", "VX 05 색면 · 프리즘 필드", "VX 03 간지 · 굴절"
L_BODY, L_BLANK = "VX 02 본문 · 스펙트럼 라인", "VX 04 풀블리드 쇼피스"
D.keep_layouts({0: L_COV, 1: L_FIELD, 2: L_DIV, 5: L_BODY, 6: L_BLANK})

master = D.prs.slide_master
cm = master._element.find(qn("p:clrMap"))
for k, v in (("bg1", "dk1"), ("tx1", "lt1"), ("bg2", "dk2"), ("tx2", "lt2")):
    cm.set(k, v)                                      # 다크 매핑: 새 텍스트 기본색 = 밝은 글자
bg(master, BG)
for n in (L_COV, L_BODY, L_BLANK):
    bg(D.layouts[n], BG)
bg(D.layouts[L_DIV], grad=[(0, BG), (0.55, BG), (1, SURF)], angle=90)
bg(D.layouts[L_FIELD], grad=PRISM_H, angle=20)
for ph in list(D.layouts[L_FIELD].placeholders):
    if ph.placeholder_format.type not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
        ph._element.getparent().remove(ph._element)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


T, CT, SUB, BODY = PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY
style_placeholder(_ph(D.layouts[L_COV], CT, T)[0], 0.7, 4.25, 6.2, 2.0, 58, "semi", TXT, spc=-2.2, ls=1.02,
                  anchor="b", prompt="표지 제목 — 58pt, 두 줄")
style_placeholder(_ph(D.layouts[L_COV], SUB, BODY)[0], 0.7, 6.32, 6.2, 0.6, 13, "reg", MUT, ls=1.3,
                  prompt="부제 — 13pt, 두 줄 이내")
style_placeholder(_ph(D.layouts[L_BODY], T)[0], ML, 0.92, 10.4, 1.0, 28, "semi", TXT, spc=-0.8, ls=1.05,
                  prompt="결론 문장 헤드라인 — 28pt, 최대 2줄")
style_placeholder(_ph(D.layouts[L_DIV], T)[0], ML, 4.85, 6.6, 0.8, 40, "semi", TXT, spc=-1.6, ls=1.05,
                  prompt="섹션 이름 — 40pt")
style_placeholder(_ph(D.layouts[L_DIV], BODY)[0], ML, 5.72, 6.0, 0.8, 13, "reg", MUT, ls=1.4,
                  prompt="섹션의 결론 한두 문장 — 13pt")
style_placeholder(_ph(D.layouts[L_FIELD], T, CT)[0], 0.9, 1.45, 11.0, 4.0, 64, "semi", BG, spc=-2.6, ls=1.06,
                  prompt="한 문장 선언 — 64pt, 3줄 이내")

sc = D.scratch()
# 본문 레이아웃: 스펙트럼 틱 + 바닥 룰 + 문서 라벨 + 쪽 번호
D.move_to_layout(gline(sc, ML, 0.635, ML + 0.36, 0.635, 2.0, gl=(4, .45)), L_BODY)
D.move_to_layout(line(sc, ML, 6.9, MR, 6.9, BRD, 0.75), L_BODY)
for lname, col in ((L_BODY, MUT2), (L_BLANK, MUT2)):
    D.move_to_layout(text(sc, 8.6, 6.99, 3.4, 0.2, P("VEYLA OPTICS — VX-3 SERIES B", mono(7.5, col, 1.2), a="r"),
                          wrap=False), lname)
for lname, col in ((L_BODY, MUT), (L_BLANK, MUT), (L_DIV, MUT), (L_FIELD, BG)):
    D.move_to_layout(D.field_box(sc.shapes, 12.13, 6.97, 0.5, 0.2, mono(8, col, 0.4)), lname)
# 표지 레이아웃: 워드마크(가상 브랜드, 타이포만)
_tri = poly(sc, [(0.79, 0.53), (0.88, 0.69), (0.70, 0.69)], line=TXT, lw=1.0)
grad_ln(_tri, [(0, TXT), (0.5, CY), (1, MG)], 90)
D.move_to_layout(_tri, L_COV)
D.move_to_layout(text(sc, 1.0, 0.5, 3.0, 0.24, P([("VEYLA", S(face("geistmono", 600), 11, TXT, spc=3.2)),
                                                 ("  OPTICS", mono(11, MUT, 3.2))]), wrap=False), L_COV)

SECN = {0: ("00", "PROLOGUE", TXT), 1: ("01", "THE OPTICS", CY), 2: ("02", "PERFORMANCE & MARKET", MG),
        3: ("03", "ROADMAP & ASK", AM)}


def chrome(s, sec, sub, x0=1.2, col_override=None):
    n, name, col = SECN[sec]
    text(s, x0, 0.53, 8.0, 0.22, P([(n + "  ", kick(col_override or col)),
                                    (name + "  /  " + sub, kick(col_override or MUT))]), wrap=False)
    for i in (1, 2, 3):
        x = 11.45 + (i - 1) * 0.41
        c = SECN[i][2] if i == sec else (col_override or BRD)
        ln = line(s, x, 0.635, x + 0.33, 0.635, c, 2.0 if i == sec else 1.0)
        if i == sec:
            glow(ln, c, 4, .45)


def source(s, txt, w=8.0, col=MUT):
    text(s, ML, 6.98, w, 0.4, P(txt, S("reg", 7.5, col), ls=1.22))


def title_of(s, t, size=28, w=10.4, h=1.0, col=TXT, spc=-0.8, ls=1.05):
    st = S("semi", size, col, spc=spc)
    fill_tf(s.shapes.title.text_frame, P(t, st, ls=ls))
    _check_fit(P(t, st, ls=ls), w, h, label="title")


def body(t, sec, sub, notes, src=None):
    s = D.slide(L_BODY, notes)
    chrome(s, sec, sub)
    title_of(s, t)
    if src:
        source(s, src)
    return s


def big(s, x, y, w, h, runs, stops=PRISM_V, anchor="t", a="l", angle=90, ls=0.92):
    tb = text(s, x, y, w, h, P(runs, a=a, ls=ls), anchor=anchor, wrap=False)
    if stops:
        gtext(tb, stops, angle)
    return tb


NB = "[{}] "
# ════════════════════════════════════════════════════════════════════════════
# 01 표지 — 분광 팬 포스터
# ════════════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes=NB.format(L_COV) + "덱의 시그니처인 분광 팬 포스터입니다. 제목·부제는 플레이스홀더라 글만 바꾸면 되고, "
            "프리즘·광선·각도계는 위치를 고정해 둔 장식이므로 옮기지 마세요. 우상단 메타와 하단 굴절각 라벨만 문서에 맞게 고칩니다.")
A, B, C = (5.9, 1.05), None, None
src = (0.0, 3.45)
h_ = 3.2 * math.sqrt(3) / 2
B, C = (5.9 - 1.6, 1.05 + h_), (5.9 + 1.6, 1.05 + h_)
ent = lerp(B, A, 0.35)
ex = lerp(A, C, 0.62)
a_in = adir(src, ent)
d0, d3 = a_in + 12, a_in + 50
dirs = [d0 + (d3 - d0) * k / 3 for k in range(4)]
# 각도계(뒤)
for r, a in ((3.0, .5), (4.7, .7)):
    p = poly(s, arc_pts(ex, r, a_in - 3, d3 + 5, 60), line=MUT2, lw=0.5, closed=False)
    line_alpha(p, a)
for dd in range(0, 55, 2):
    ang = a_in + dd
    L0, L1 = 4.7, 4.7 + (0.16 if dd % 10 == 0 else 0.06)
    tl = line(s, *far(ex, ang, L0), *far(ex, ang, L1), MUT if dd % 10 == 0 else MUT2, 0.5)
    if dd % 10 == 0 and dd > 0:
        q = far(ex, ang, 5.0)
        text(s, q[0] - 0.3, q[1] - 0.1, 0.6, 0.2, P(f"{dd}°", mono(7.5, MUT, 0.3), a="c"), wrap=False)
ray(s, ent, far(ent, a_in, 7.3), TXT, 0.75, a0=.35, a1=.05, dash="sysdash")       # 무굴절 경로(기준선)
bands(s, ex, dirs, 9.5, alphas=(.42, .03))
hairs(s, ex, d0, d3, 9.5, n=29)
ray(s, ex, far(ex, d0, 9.5), AM, 1.25, a0=1, a1=.5, src=TXT, gl=(5, .45))
ray(s, ex, far(ex, (dirs[1] + dirs[2]) / 2, 9.5), MG, 1.25, a0=1, a1=.5, src=TXT, gl=(5, .45))
ray(s, ex, far(ex, d3, 9.5), CY, 1.25, a0=1, a1=.5, src=TXT, gl=(5, .45))
# 프리즘 내부 분산 쐐기 + 입사광
wd = poly(s, [ent, lerp(A, C, 0.60), lerp(A, C, 0.645)], fill=MG)
set_fill(wd, grad=[(0, TXT, .7), (1, MG, .6)], angle=0)
prism(s, A, 3.2)
ray(s, src, ent, TXT, 2.0, a0=.25, a1=1.0, gl=(7, .35))
dot(s, ent, 0.07, TXT, gl=(8, .6))
# 법선 + 입사각
u = ((A[0] - B[0]) / 3.2, (A[1] - B[1]) / 3.2)
nrm = (u[1], -u[0])                                              # 바깥 법선(좌상)
if nrm[0] > 0:
    nrm = (-nrm[0], -nrm[1])
line(s, ent[0] - 0.75 * nrm[0], ent[1] - 0.75 * nrm[1], ent[0] + 0.75 * nrm[0], ent[1] + 0.75 * nrm[1], MUT, 0.5,
     dash="sysdash")
na = math.degrees(math.atan2(nrm[1], nrm[0])) % 360
ra = adir(ent, src) % 360
th = abs(na - ra)
a0_, a1_ = sorted((ra, na))
angle_mark(s, ent, a0_, a1_, 0.5, theta("θ", f"{th:.1f}°"), (ent[0] - 1.55, ent[1] - 0.62, 0.9, "r"))
text(s, ex[0] + 4.2, ex[1] - 0.52, 2.4, 0.22, P(theta("δ", f"{dirs[0]-a_in:.0f}° — {d3-a_in:.0f}°", MUT, 8.5)),
     wrap=False)
# 밴드 라벨
yA = ex[1] + (12.0 - ex[0]) * math.tan(math.radians(d0))
text(s, 10.6, yA + 0.08, 2.03, 0.2, P("L3 · 장파장", mono(8, AM, 0.4), a="r"), wrap=False)
dm = (dirs[1] + dirs[2]) / 2
yM = ex[1] + (12.63 - ex[0]) * math.tan(math.radians(dm))
text(s, 10.6, yM + 0.06, 2.03, 0.2, P("L2 · 중파장", mono(8, MG, 0.4), a="r"), wrap=False)
xC = ex[0] + (7.12 - ex[1]) / math.tan(math.radians(d3))
text(s, xC - 1.75, 7.0, 1.5, 0.2, P("L1 · 단파장", mono(8, CY, 0.4), a="r"), wrap=False)
# 메타·텍스트
text(s, 7.9, 0.5, 4.733, 0.5, [P("INVESTOR PRESENTATION  ·  2026.12", mono(8.5, MUT, 1.6), a="r"),
                                P("대외비 — 투자 검토 목적 외 배포 금지", S("reg", 8.5, MUT2), a="r", sb=3)], wrap=False)
text(s, ML, 3.96, 6.0, 0.22, P("VX-3 OPTICAL ENGINE  /  SERIES B", kick(CY)), wrap=False)
st = S("semi", 58, TXT, spc=-2.2)
fill_tf(s.shapes.title.text_frame, P("빛의 경로를\n다시 설계하다", st, ls=1.02))
_check_fit(P("빛의 경로를\n다시 설계하다", st, ls=1.02), 6.2, 2.0, label="cover title")
fill_tf(s.placeholders[1].text_frame, P("1.4 mm 회절 도파관 광학 엔진 VX-3 — 기술 설명과 시리즈 B 450억 원 투자 제안",
                                        S("reg", 13, MUT), ls=1.3))

# ════════════════════════════════════════════════════════════════════════════
# 02 목차 — 세 갈래 광선
# ════════════════════════════════════════════════════════════════════════════
s = body("하나의 빛, 세 갈래의 질문", 0, "CONTENTS",
         NB.format(L_BODY) + "목차 원형입니다. 왼쪽 프리즘에서 나온 세 광선이 섹션 행에 닿고, 광선 색이 곧 섹션 색(01 시안·02 마젠타·03 앰버)입니다. "
         "섹션 수가 바뀌면 행과 광선 끝점(y)을 함께 옮기고, 오른쪽 쪽 번호를 실제 덱에 맞춥니다.")
pa = (1.95, 4.5)
_, pB, pC = prism(s, pa, 1.5, up=False, lw=1.0)
pent = lerp(pB, pa, 0.42)
pex = lerp(pC, pa, 0.42)
rows = [(2.9, CY, "01", "THE OPTICS", "광학 원리와 엔진 구조", "1.4 mm 스택 하나로 52° 시야각을 만드는 방법", "p. 04 — 08"),
        (4.2, MG, "02", "PERFORMANCE & MARKET", "성능과 시장", "얼마나 밝고 가벼우며, 누가 언제 사는가", "p. 09 — 14"),
        (5.5, AM, "03", "ROADMAP & ASK", "양산 계획과 투자 제안", "450억 원으로 2028년까지 여는 것", "p. 15 — 19")]
ends = [(4.25, r[0]) for r in rows]
for k, col in enumerate((CY, MG, AM)):
    if k < 2:
        w_ = poly(s, [pex, ends[k], ends[k + 1]], fill=col)
        set_fill(w_, grad=[(0, (CY, MG)[k], .30), (1, (MG, AM)[k], .05)], angle=90)
ray(s, (0, 3.5), pent, TXT, 1.75, a0=.2, a1=1, gl=(6, .35))
for (y, col, *_r), e in zip(rows, ends):
    ray(s, pex, e, col, 1.25, a0=1, a1=1, src=TXT, gl=(4, .45))
    dot(s, e, 0.09, col)
for yy in (2.25, 3.55, 4.85, 6.15):
    line(s, 4.6, yy, MR, yy, BRD, 0.75)
for y, col, n, en, t, q, pg in rows:
    text(s, 4.6, y - 0.5, 5.0, 0.2, P([(n + "   ", kick(col, 10)), (en, kick(col, 8.5))]), wrap=False)
    text(s, 4.6, y - 0.24, 6.6, 0.45, P(t, S("semi", 24, TXT, spc=-0.8)), wrap=False)
    text(s, 4.6, y + 0.26, 6.6, 0.25, P(q, S("reg", 12, MUT)), wrap=False)
    text(s, 10.8, y - 0.12, 1.833, 0.25, P(pg, mono(11, MUT, 0.6), a="r"), wrap=False)
text(s, 0.7, 6.3, 3.4, 0.4, P([("00  ", kick(TXT, 8.5)), ("PROLOGUE  ·  p. 03", kick(MUT, 8.5))]), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 03 프롤로그 — 큰 숫자 쇼피스
# ════════════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes=NB.format(L_BLANK) + "큰 숫자 쇼피스입니다. 숫자는 Pretendard Thin 340pt에 프리즘 그라디언트 텍스트 채움이며, 단위(%)는 같은 상자 안 작은 런입니다. "
            "숫자를 바꿀 때 런 서식을 유지한 채 텍스트만 교체하고, 아래 스펙트럼 막대의 구간 폭(=비율)도 함께 고칩니다.")
tick(s)
chrome(s, 0, "WHY THEY TAKE IT OFF")
big(s, 0.3, 0.7, 7.7, 6.3, [("68", S("thin", 340, TXT, spc=-12)), ("%", S("thin", 96, TXT))], anchor="b")
X0, X1 = 8.0, MR
text(s, X0, 1.62, 4.6, 0.22, P("착용 40분 안에 안경을 벗은 사용자 비율", mono(9, MUT, 0.4)), wrap=False)
gline(s, X0, 1.95, X0 + 0.6, 1.95, 1.25)
text(s, X0, 2.2, 4.633, 2.0, P("3명 중 2명 이상이\n40분을 넘기지 못하고\n안경을 벗었다", S("semi", 32, TXT, spc=-1.2), ls=1.12))
text(s, X0, 4.25, 4.5, 0.7, P("가장 큰 이유는 앞쪽으로 쏠린 무게다. 시야 가장자리에 번지는 무지개가 두 번째다.",
                              S("reg", 12, MUT), ls=1.45))
segs = [(54, "전면 무게 쏠림", CY), (23, "무지개 번짐", MG), (14, "발열", AM), (9, "기타", MUT2)]
usable = (X1 - X0) - 0.05 * 3
x = X0
for pct, nm, col in segs:
    w_ = usable * pct / 100
    b_ = box(s, x, 5.55, w_, 0.06, fill=col)
    if col != MUT2:
        glow(b_, col, 5, .45)
    text(s, x, 5.12, w_, 0.3, P(f"{pct}%", mono(15, TXT, 0)), wrap=False)
    text(s, x, 5.7, w_ + 0.1, 0.22, P(nm, S("reg", 10, MUT)), wrap=False)
    x += w_ + 0.05
text(s, X0, 6.2, 4.633, 0.55, P("n = 1,240명, 2026년 3–6월, 시판 AR 글래스 4종 착용 시험. 이탈 사유는 1순위 응답 기준(합계 100%). "
                                "출처: 베일라 옵틱스 사용자 연구실", S("reg", 7.5, MUT2), ls=1.3))


# ════════════════════════════════════════════════════════════════════════════
# 간지 공통
# ════════════════════════════════════════════════════════════════════════════
def divider(num, stops, title, lead, pages, motif, notes):
    s = D.slide(L_DIV, notes=NB.format(L_DIV) + notes)
    motif(s)
    big(s, 0.38, 0.1, 7.4, 4.0, [(num, S("thin", 270, TXT, spc=-9))], stops=stops, anchor="b")
    fill_tf(s.shapes.title.text_frame, P(title, S("semi", 40, TXT, spc=-1.6), ls=1.05))
    _check_fit(P(title, S("semi", 40, TXT, spc=-1.6), ls=1.05), 6.6, 0.8, label="div title")
    fill_tf(s.placeholders[1].text_frame, P(lead, S("reg", 13, MUT), ls=1.4))
    _check_fit(P(lead, S("reg", 13, MUT), ls=1.4), 6.0, 0.8, label="div lead")
    text(s, ML, 6.62, 7.5, 0.2, P(pages, mono(8.5, MUT2, 0.6)), wrap=False)
    return s


def motif_prism(s):
    A_ = (9.0, 3.25)
    _, B_, C_ = (None, (9.0 - 1.15, 3.25 + 1.992), (9.0 + 1.15, 3.25 + 1.992))
    e_ = lerp(B_, A_, 0.45)
    x_ = lerp(A_, C_, 0.55)
    sr = (0.0, 4.45)
    ai = adir(sr, e_)
    q0, q3 = ai + 9, ai + 44
    ds = [q0 + (q3 - q0) * k / 3 for k in range(4)]
    for r in (2.2, 3.4):
        p = poly(s, arc_pts(x_, r, ai - 2, q3 + 4, 40), line=MUT2, lw=0.5, closed=False)
        line_alpha(p, .6)
    ray(s, e_, far(e_, ai, 5.0), TXT, 0.75, a0=.3, a1=.04, dash="sysdash")
    bands(s, x_, ds, 6.0, alphas=(.5, .04), cols=(MG, CY, CY))
    hairs(s, x_, q0, q3, 6.0, n=21, cols=(MG, CY, CY))
    ray(s, x_, far(x_, ds[1], 6.0), CY, 1.5, a0=1, a1=.5, src=TXT, gl=(6, .55))
    ray(s, x_, far(x_, q0, 6.0), MG, 1.0, a0=.9, a1=.4, src=TXT, gl=(4, .35))
    wd_ = poly(s, [e_, lerp(A_, C_, 0.53), lerp(A_, C_, 0.575)], fill=CY)
    set_fill(wd_, grad=[(0, TXT, .7), (1, CY, .6)], angle=0)
    prism(s, A_, 2.3)
    ray(s, sr, e_, TXT, 2.0, a0=.15, a1=1, gl=(7, .35))
    dot(s, e_, 0.07, TXT, gl=(8, .6))
    text(s, x_[0] + 2.35, x_[1] - 0.45, 1.8, 0.2, P(theta("δ", f"{q0-ai:.0f}° — {q3-ai:.0f}°", MUT, 8.5)), wrap=False)


def zigzag(x0, x1, ytop, ybot, sp, start_top=True):
    pts, x, top = [(x0, ytop if start_top else ybot)], x0, start_top
    while x < x1:
        nx = x + sp
        ny = ybot if top else ytop
        if nx > x1:
            t = (x1 - x) / sp
            pts.append((x1, pts[-1][1] + (ny - pts[-1][1]) * t))
            break
        pts.append((nx, ny))
        x, top = nx, not top
    return pts


def motif_tir(s):
    yt, yb = 3.72, 4.42
    set_fill(box(s, 0, yt, 13.333, yb - yt, fill=SURF), SURF, alpha=.55)
    for yy in (yt, yb):
        gline(s, 0, yy, 13.333, yy, 0.75, stops=[(0, TXT, .1), (0.5, TXT, .35), (1, TXT, .1)], gl=None)
    for sp, col, w, a, off in ((0.52, CY, 0.75, .55, 0.0), (0.74, AM, 0.75, .55, 0.0), (0.62, MG, 1.5, 1.0, 0.0)):
        pl_ = poly(s, zigzag(-0.1, 13.45, yt, yb, sp), line=col, lw=w, closed=False)
        grad_ln(pl_, [(0, col, a * .5), (0.5, col, a), (1, col, a)], 0)
        glow(pl_, col, 3 if w < 1 else 6, .35 if w < 1 else .5)
    xh = -0.1 + 0.62 * 17
    line(s, xh, yb, xh, yt + 0.12, MUT, 0.5, dash="sysdash")
    ang = adir((xh, yb), (xh - 0.62, yt)) % 360
    angle_mark(s, (xh, yb), ang, 270, 0.32, theta("θ", "41.5°", MG, 8.5), (xh + 0.12, yb + 0.1, 1.4))
    text(s, 0.7, yb + 0.1, 3.5, 0.2, P("L2 · 0.35 mm  ·  n = 1.80  ·  임계각 33.7°", mono(8, MUT2, 0.4)), wrap=False)


def lens_pts(cx, cy, hh, b, n=24):
    R = (hh * hh + b * b) / (2 * b)
    a = math.degrees(math.asin(hh / R))
    right = [far((cx + b - R, cy), -a + 2 * a * i / n, R) for i in range(n + 1)]
    left = [far((cx - b + R, cy), 180 - a + 2 * a * i / n, R) for i in range(n + 1)]
    return right + left


def motif_lens(s):
    cy_, lx, fx = 4.22, 9.3, 11.75
    ys = [3.82, 4.02, 4.22, 4.42, 4.62]
    cols = [CY, MG, AM, MG, CY]
    for y, col in zip(ys, cols):
        main = col == AM
        ray(s, (0, y), (lx, y), col, 1.5 if main else 0.75, a0=.15, a1=1 if main else .7, gl=(6, .5) if main else (3, .3))
        e2 = far((lx, y), adir((lx, y), (fx, cy_)), 6.0)
        ln = line(s, lx, y, e2[0], e2[1], col, 1.5 if main else 0.75)
        grad_ln(ln, [(0, col, 1 if main else .7), (0.45, col, .9), (1, col, .1)], _ang((lx, y), e2))
        glow(ln, col, 5 if main else 3, .4)
    for r in (0.45, 0.9):
        ring(s, (fx, cy_), r, MUT2, 0.5, fill=None, gl=None)
    ln_ = poly(s, lens_pts(lx, cy_, 1.25, 0.26), fill=TXT, line=TXT, lw=1.25)
    set_fill(ln_, grad=[(0, TXT, .10), (1, AM, .04)], angle=0)
    grad_ln(ln_, [(0, TXT, .95), (0.5, AM, .9), (1, MG, .9)], 90)
    glow(ln_, AM, 6, .25)
    dot(s, (fx, cy_), 0.11, AM, gl=(10, .7))
    text(s, fx - 0.6, cy_ + 0.55, 1.2, 0.2, P("F  ·  f 2.45", mono(8, MUT, 0.4), a="c"), wrap=False)
    line(s, lx, cy_ + 1.45, fx, cy_ + 1.45, MUT2, 0.5, head="triangle", tail="triangle")


# ════════════════════════════════════════════════════════════════════════════
# 04 간지 01
# ════════════════════════════════════════════════════════════════════════════
divider("01", [(0, CY), (1, MG)], "광학 원리와 엔진 구조",
        "얇은 판 안에 빛을 가두고, 파장마다 다른 길로 보낸 뒤, 눈앞에서 다시 꺼낸다.",
        "05 광경로   ·   06 설계 원칙   ·   07 엔진 구조   ·   08 방식별 성능", motif_prism,
        "간지 원형 1(프리즘 분광). 거대 번호는 Thin 300pt 그라디언트 텍스트, 섹션 이름·결론은 플레이스홀더입니다. "
        "간지 3종은 같은 구도(번호 위, 광선 띠 가운데, 이름 아래)에 모티프만 다르니 섹션 성격에 맞는 것을 고르세요.")

# ════════════════════════════════════════════════════════════════════════════
# 05 광경로 단면
# ════════════════════════════════════════════════════════════════════════════
s = body("빛은 0.35 mm 도파관 안에서 88번 전반사한 뒤 눈앞에 52° 화면을 띄운다", 1, "LIGHT PATH",
         NB.format(L_BODY) + "광경로 단면 다이어그램입니다. 판 두께는 과장 표현이며, 세 광선의 반사 간격이 파장별 회절각 차이를 나타냅니다. "
         "A–D 태그와 아래 범례 4칸은 같은 x 구간에 맞춰 있으니 구간을 옮기면 범례 칸도 함께 조정합니다.",
         "주: 단면도(두께 방향 과장). 광선 색은 파장 구간 표기. 반사 횟수 = 전파 거리 27.3 mm ÷ 반사 간격 0.31 mm(= 0.35 × tan 41.5°) ≈ 88회.\n"
         "출처: 베일라 옵틱스 VX-3 광학 설계 문서 rev.7")
x0s, x1s, yt, yb = 1.35, 11.95, 3.55, 4.25
sl = box(s, x0s, yt, x1s - x0s, yb - yt, fill=SURF)
set_fill(sl, SURF, alpha=.6)
for yy in (yt, yb):
    gline(s, x0s, yy, x1s, yy, 1.0, stops=[(0, CY, .8), (0.5, MG, .8), (1, AM, .8)], gl=None)
line(s, 1.12, yt, 1.12, yb, MUT, 0.5)
line(s, 1.06, yt, 1.18, yt, MUT, 0.5)
line(s, 1.06, yb, 1.18, yb, MUT, 0.5)
text(s, 0.62, 3.7, 0.44, 0.4, P("0.35\nmm", mono(8, MUT, 0), a="r", ls=1.05), wrap=False)
pj = box(s, 1.75, 2.15, 1.3, 0.62, fill=SURF, line=TXT, lw=0.75,
         paras=[P("μLED 프로젝터", S("semi", 10, TXT), a="c"), P("0.4 cc · 3파장", mono(7.5, MUT, 0.2), a="c", sb=1)])
set_fill(pj, SURF, alpha=.8)
grad_ln(pj, [(0, TXT, .9), (1, CY, .9)], 90)
ray(s, (2.4, 2.77), (2.4, yt), TXT, 2.0, a0=.9, a1=1, gl=(6, .4))
for k in range(10):
    xx = 2.05 + k * 0.075
    l_ = line(s, xx, yt, xx + 0.05, yt + 0.08, TXT, 0.75)
    line_alpha(l_, .8)
for k in range(42):
    xx = 7.9 + k * 0.09
    l_ = line(s, xx, yt, xx + 0.04, yt + 0.06, TXT, 0.5)
    line_alpha(l_, .45)
exits = []
for sp, col, w in ((0.52, CY, 0.9), (0.74, AM, 0.9), (0.62, MG, 1.25)):
    pts = zigzag(2.4, 11.6, yt, yb, sp)
    pl_ = poly(s, pts, line=col, lw=w, closed=False)
    glow(pl_, col, 3, .4)
    for p in pts:
        if abs(p[1] - yb) < 1e-6 and 7.9 <= p[0] <= 11.6:
            exits.append((p[0], col))
for xx, col in exits:
    ray(s, (xx, yb), (xx, 5.0), col, 0.75, a0=.85, a1=.0)
xh = 2.4 + 0.62 * 5
line(s, xh, yb, xh, yt + 0.1, MUT, 0.5, dash="sysdash")
ang = adir((xh, yb), (xh - 0.62, yt)) % 360
angle_mark(s, (xh, yb), ang, 270, 0.3, theta("θ", "41.5°", MG, 9), (xh - 1.05, yb + 0.1, 1.0, "r"))
text(s, xh + 0.1, yb + 0.1, 2.6, 0.2, P(theta("> 임계각", "33.7°  (n = 1.80)", MUT, 8.5)), wrap=False)
text(s, 3.2, 2.36, 2.8, 0.2, P([("A  ", kick(CY, 8.5)), ("IN-COUPLER  ·  피치 400 nm", kick(MUT, 8.5))]), wrap=False)
for xa, xb, tg, lab, col in ((2.85, 7.75, "B", "TIR  ·  27.3 mm", MG), (7.9, 11.6, "C", "OUT-COUPLER  ·  EPE", AM)):
    line(s, xa, 3.32, xb, 3.32, MUT2, 0.75)
    line(s, xa, 3.32, xa, 3.42, MUT2, 0.75)
    line(s, xb, 3.32, xb, 3.42, MUT2, 0.75)
    text(s, xa, 3.07, 3.6, 0.2, P([(tg + "  ", kick(col, 8.5)), (lab, kick(MUT, 8.5))]), wrap=False)
line(s, 8.3, 5.1, 11.3, 5.1, MUT, 0.75)
line(s, 8.3, 5.04, 8.3, 5.16, MUT, 0.75)
line(s, 11.3, 5.04, 11.3, 5.16, MUT, 0.75)
text(s, 8.3, 5.17, 3.0, 0.2, P([("D  ", kick(TXT, 8.5)), ("EYEBOX  12 × 10 mm", kick(MUT, 8.5))], a="c"), wrap=False)
line(s, ML, 5.6, MR, 5.6, BRD, 0.75)
leg = [(0.7, 2.4, "A", CY, "입력 결합", "μLED 빛을 표면 격자(피치 400 nm)가 41.5°로 꺾어 판 안에 가둔다."),
       (3.4, 4.0, "B", MG, "전반사 전파", "임계각 33.7°보다 깊게 꺾인 빛은 새지 않고 27.3 mm를 88번 반사하며 나아간다."),
       (7.8, 2.4, "C", AM, "출력 결합 · 동공 확장", "반사할 때마다 일부만 꺼내 눈앞 넓은 면적에 고르게 뿌린다."),
       (10.5, 2.133, "D", TXT, "아이박스", "12 × 10 mm 안 어디에 눈이 있어도 52° 화면 전체가 보인다.")]
for xx, ww, tg, col, t, d in leg:
    text(s, xx, 5.72, ww, 0.2, P(tg, kick(col, 9)), wrap=False)
    text(s, xx, 5.94, ww, 0.25, P(t, S("semi", 12, TXT)), wrap=False)
    text(s, xx, 6.2, ww, 0.62, P(d, S("reg", 9.5, MUT), ls=1.35))

# ════════════════════════════════════════════════════════════════════════════
# 06 선언 — 프리즘 색면
# ════════════════════════════════════════════════════════════════════════════
s = D.slide(L_FIELD, notes=NB.format(L_FIELD) + "한 문장 선언 원형입니다. 배경은 레이아웃의 프리즘 그라디언트 색면이고 글자는 잉크색입니다. "
            "덱 전체에서 1–2장만 쓰고, 문장은 플레이스홀더에서 교체합니다. 뒤쪽 헤어라인 광선 필드는 장식이니 그대로 둡니다.")
o_ = (-2.2, 3.9)
for k in range(30):
    yy = -1.6 + k * 0.38
    l_ = line(s, o_[0], o_[1], 13.6, yy, BG, 0.5)
    line_alpha(l_, .16 if k % 5 else .3)
    to_back(l_)
for r in (3.1, 5.4, 7.7):
    p = poly(s, arc_pts(o_, r, -34, 34, 40), line=BG, lw=0.5, closed=False)
    line_alpha(p, .25)
    to_back(p)
text(s, 0.9, 0.53, 8, 0.22, P([("01  ", kick(BG)), ("THE OPTICS  /  DESIGN PRINCIPLE", kick(BG))]), wrap=False)
title_of(s, "무게를 정하는 것은\n렌즈가 아니라\n빛의 경로다.", size=64, w=11.0, h=4.0, col=BG, spc=-2.6, ls=1.06)
line(s, 0.9, 5.88, 1.5, 5.88, BG, 1.5)
text(s, 0.9, 6.0, 8.0, 0.5, [P("한서윤", S("semi", 13, BG)),
                             P("베일라 옵틱스 공동창업자·CTO  ·  회절 광학 설계 14년", S("reg", 11, BG), sb=2)])

# ════════════════════════════════════════════════════════════════════════════
# 07 엔진 분해도
# ════════════════════════════════════════════════════════════════════════════
s = body("여섯 겹을 합쳐 1.4 mm — 도파관 세 장이 파장을 나눠 맡는다", 1, "ENGINE STACK",
         NB.format(L_BODY) + "분해도(계층) 원형입니다. 각 층은 투명 채움 평행사변형 + 색 윤곽선이고, 도파관 층만 프리즘 색을 씁니다. "
         "층을 더하거나 빼면 아래 층 y를 0.6in 간격으로 다시 쌓고, 오른쪽 표의 두께 합계가 맞는지 확인합니다.",
         "주: 두께는 공칭값, 광학부 무게는 도파관·결합 격자·프로젝터 양안 합계. 격자 피치는 각 도파관이 맡은 파장 구간의 설계값.\n"
         "출처: 베일라 옵틱스 VX-3 광학 설계 문서 rev.7")
x0e, we, dxe, dye = 1.0, 4.4, 1.5, 0.8
layers = [("COVER", "보호 커버", "강화 폴리머 · 반사 방지 코팅", "0.20", MUT),
          ("L1", "단파장 도파관", "격자 피치 340 nm · 입력·출력 결합 격자", "0.35", CY),
          ("L2", "중파장 도파관", "격자 피치 400 nm · 굴절률 1.80", "0.35", MG),
          ("L3", "장파장 도파관", "격자 피치 470 nm · 무지개 억제 패턴", "0.35", AM),
          ("DIM", "전기변색 디밍 필름", "투과율 15–80% 가변 · 실외 대비 확보", "0.10", MUT),
          ("RX", "처방 렌즈 접합층", "시력 교정 인서트 직접 접합", "0.05", MUT)]
Y0 = [2.95 + i * 0.6 for i in range(6)]


def pp(i, u, v):
    return (x0e + u * we + v * dxe, Y0[i] - v * dye)


for (u, v) in ((0, 0), (1, 0), (1, 1), (0, 1)):
    a_, b_ = pp(0, u, v), pp(5, u, v)
    l_ = line(s, a_[0], a_[1], b_[0], b_[1], MUT2, 0.5, dash="sysdash")
for i in range(5, -1, -1):
    code, nm, spec, th_, col = layers[i]
    pg = poly(s, [pp(i, 0, 0), pp(i, 1, 0), pp(i, 1, 1), pp(i, 0, 1)], fill=SURF, line=col, lw=1.0 if col != MUT else 0.75)
    set_fill(pg, SURF, alpha=.62)
    if col != MUT:
        grad_ln(pg, [(0, col, 1), (1, col, .35)], 0)
        glow(pg, col, 4, .3)
        for k in range(4):
            uu = 0.07 + k * 0.027
            a_, b_ = pp(i, uu, 0.55), pp(i, uu, 0.85)
            l_ = line(s, a_[0], a_[1], b_[0], b_[1], col, 0.5)
            line_alpha(l_, .7)
        for k in range(11):
            uu = 0.55 + k * 0.035
            a_, b_ = pp(i, uu, 0.2), pp(i, uu, 0.8)
            l_ = line(s, a_[0], a_[1], b_[0], b_[1], col, 0.5)
            line_alpha(l_, .45)
    else:
        line_alpha(pg, .7)
LX = 7.75
text(s, LX, 2.08, 4.88, 0.2, P([("LAYER", mono(8, MUT2, 1.2))]), wrap=False)
text(s, 10.6, 2.08, 2.033, 0.2, P("두께 mm", S("reg", 8.5, MUT2), a="r"), wrap=False)
line(s, LX, 2.32, MR, 2.32, BRD, 0.75)
for i, (code, nm, spec, th_, col) in enumerate(layers):
    yy = Y0[i] - 0.4
    a_ = pp(i, 1, 0.5)
    line(s, a_[0] + 0.06, yy, LX - 0.12, yy, col if col != MUT else MUT2, 0.5)
    dot(s, (a_[0] + 0.06, yy), 0.05, col if col != MUT else MUT, gl=None if col == MUT else (4, .4))
    text(s, LX, yy - 0.2, 0.7, 0.2, P(code, kick(col if col != MUT else MUT, 8.5)), wrap=False)
    text(s, LX + 0.75, yy - 0.23, 3.4, 0.25, P(nm, S("semi", 13, TXT)), wrap=False)
    text(s, LX + 0.75, yy + 0.03, 3.6, 0.2, P(spec, S("reg", 9.5, MUT)), wrap=False)
    text(s, 11.6, yy - 0.16, 1.033, 0.25, P(th_, mono(13, TXT if col != MUT else MUT, 0), a="r"), wrap=False)
line(s, LX, 6.06, MR, 6.06, TXT, 0.75)
text(s, LX, 6.16, 3.6, 0.25, P("합계", S("semi", 13, TXT)), wrap=False)
text(s, LX, 6.42, 3.8, 0.2, P("광학부 9.6 g(양안) · 대각 시야각 52°", S("reg", 9.5, MUT)), wrap=False)
gtext(text(s, 10.6, 6.1, 2.033, 0.45, P("1.40", S("light", 26, TXT, spc=-0.6), a="r"), wrap=False), PRISM_H, 0)

# ════════════════════════════════════════════════════════════════════════════
# 08 방식별 성능 표
# ════════════════════════════════════════════════════════════════════════════
s = body("비슷한 무게보다 시야각이 1.7배 넓고, 비슷한 시야각보다 2.5배 가볍다", 1, "SPEC COMPARISON",
         NB.format(L_BODY) + "네이티브 표 원형입니다. 열마다 가장 좋은 값만 시안으로, 자사 행은 표면색 + 위아래 스펙트럼 라인으로 구분합니다. "
         "셀 텍스트는 런 서식을 유지한 채 교체하고, 시야각·무게 열의 미니 막대 길이(값 비례)도 함께 고칩니다.",
         "주: 시야각은 대각, 무게는 광학부(도파관·결합기·프로젝터) 양안 합계, 원가는 모듈 1세트(양안). VX-3 원가는 2027년 양산 추정(E). "
         "무지개 아티팩트는 시야 가장자리 회절 색번짐.\n출처: 베일라 옵틱스 벤치마크 시험(2026.09), 각 방식 대표 제품 공개 사양")
cols_w = [2.6, 1.45, 1.6, 1.35, 1.65, 1.55, 1.733]
rows_h = [0.62] + [0.66] * 5
tb = Table(s, ML, 2.2, cols_w, rows_h)
heads = [("방식", ""), ("시야각", "° 대각"), ("광학부 무게", "g · 양안"), ("두께", "mm"), ("광효율", "nits/lm"),
         ("무지개 아티팩트", "가장자리"), ("모듈 원가", "만 원 · 양안")]
data = [("버드배스", "반사 결합기 · 소비자형 주력", "46", "38", "21.0", "1,200", "없음", "4.2"),
        ("자유곡면 프리즘", "굴절 프리즘 · 산업용", "40", "46", "17.0", "900", "없음", "6.8"),
        ("반사형 도파관", "부분 반사 거울 배열", "50", "24", "2.6", "410", "약함", "14.9"),
        ("기존 회절 도파관", "단일층 표면 격자", "30", "12", "1.8", "180", "강함", "11.5"),
        ("VX-3  베일라", "3층 회절 도파관", "52", "9.6", "1.4", "620", "억제 −92%", "7.4E")]
best = {2: 4, 3: 4, 4: 4, 5: 0, 7: 0}
for c, (h1, h2) in enumerate(heads):
    al = "l" if c == 0 else "r"
    tb.cell(0, c, [P(h1, S("semi", 10, TXT), a=al), P(h2, mono(7.5, MUT, 0.4), a=al, sb=1)] if h2 else
            [P(h1, S("semi", 10, TXT), a=al)], anchor="b", mb=0.08)
tb.hline(0, MUT2, 0.75)
for r, row in enumerate(data, start=1):
    me = r == 5
    tb.cell(r, 0, [P(row[0], S("semi", 12.5, TXT if me else TXT)), P(row[1], S("reg", 9, MUT), sb=1)], ml=0.12 if me else 0.06)
    for c in range(2, 8):
        v = row[c]
        if c == 6:
            colr = DN if v == "강함" else (CY if me else (TXT if v == "없음" else MUT))
            tb.cell(r, c - 1, P(v, S("reg", 11, colr), a="r"))
        else:
            colr = CY if best.get(c) == (r - 1) else TXT
            k = GM5 if me else GM4
            tb.cell(r, c - 1, P(v, S(k, 13, colr, spc=0), a="r"), anchor="t", mt=0.14)
    if r < 5:
        tb.hline(r, BRD, 0.75)
    if me:
        for c in range(7):
            tb.fill(r, c, SURF)
tb.finalize()
for r in range(1, 6):
    me = r == 5
    for c, vmax, wmax in ((1, 60.0, 1.0), (2, 50.0, 1.1)):
        cx_, cy_, cw_, ch_ = tb.cell_xy(r, c)
        v = float(data[r - 1][c + 1])
        wv = wmax * v / vmax
        b_ = box(s, cx_ + cw_ - 0.06 - wv, cy_ + 0.5, wv, 0.035, fill=CY if me else MUT2)
        if me:
            set_fill(b_, grad=[(0, CY), (1, MG)], angle=0)
yt5 = 2.2 + 0.62 + 0.66 * 4
gline(s, ML, yt5, MR, yt5, 1.0, gl=(4, .35))
gline(s, ML, yt5 + 0.66, MR, yt5 + 0.66, 1.0, gl=(4, .35))
text(s, ML, 6.32, 11.9, 0.22, P([("READ  ", kick(CY, 8)), ("시안 = 열별 최고값. 광효율·원가는 버드배스가 앞서지만 21.0 mm 두께와 38 g 무게가 안경 폼팩터를 막는다.",
                                                         S("reg", 9.5, MUT))]), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 09 간지 02
# ════════════════════════════════════════════════════════════════════════════
divider("02", [(0, MG), (1, AM)], "성능과 시장",
        "같은 무게에서 더 넓게, 같은 넓이에서 더 가볍게. 그 차이를 사는 시장은 2031년 9.0조 원이다.",
        "10 광효율   ·   11 포지셔닝   ·   12 시장 규모   ·   13 목표 시장   ·   14 고객 전환", motif_tir,
        "간지 원형 2(전반사 지그재그). 판 띠는 화면 전체를 가로지르고, 마젠타 광선만 굵게 발광시켜 섹션 색을 표시합니다. "
        "이름·결론은 플레이스홀더, 하단 쪽 목록은 텍스트 상자입니다.")

# ════════════════════════════════════════════════════════════════════════════
# 10 히어로 차트 — 광효율
# ════════════════════════════════════════════════════════════════════════════
s = body("광효율 3.5년 만에 6.5배 — 업계 평균의 3.4배에 도달했다", 2, "OPTICAL EFFICIENCY",
         NB.format(L_BODY) + "히어로 막대 차트(네이티브). 막대는 시안 페이드, 결론 막대 1개만 프리즘 그라디언트, 목표치는 점선 외곽선입니다. "
         "데이터는 차트 데이터 편집으로 바꾸고, 막대 윗면 캡·세대 태그·기울기 주석·평균선(180)은 값이 바뀌면 함께 옮깁니다.",
         "주: 광효율 = 아이박스 중심 휘도(nits) ÷ 프로젝터 광속(lm), L2 단일 도파관 기준. 2028E는 VX-4 설계 목표. 업계 평균 = 회절 도파관 공개 사양 12종 중앙값.\n"
         "출처: 베일라 옵틱스 광학 시험실(2022–2026)")
cats = ["2022 H2", "2023 H1", "2023 H2", "2024 H1", "2024 H2", "2025 H1", "2025 H2", "2026 H1", "2028E"]
vals = [95, 130, 170, 240, 310, 400, 510, 620, 1100]
VMAX, GAP = 1250, 70
cx0, cy0, cw0, chh = ML, 2.0, CW, 4.6
PL = (0.0, 0.10, 1.0, 0.78)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("광효율 (nits/lm)", vals, number_format="#,##0")
ch = add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cx0, cy0, cw0, chh, cd)
chart_base(ch, 10, MUT, face=GM4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 10, line=None, face=GM4)
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
cfill(ser.format, stops=[(0, CY, .85), (1, CY, .08)])
cline(ser.format, none=True)
p7 = ser.points[7].format
cfill(p7, stops=[(0, AM, 1), (0.5, MG, .95), (1, CY, .5)])
cline(p7, none=True)
cglow(p7, MG, 8, .35)
p8 = ser.points[8].format
cfill(p8, none=True)
cline(p8, color=AM, w=1.0, dash="dash")
vlabels(ser, 12, TXT)
chart_fonts(ch, latin=GMN)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(cx0, cy0, cw0, chh, PL, 9, GAP, VMAX)
for i, v in enumerate(vals[:8]):
    c_ = AM if i == 7 else CY
    l_ = line(s, cc(i) - bw / 2, vy(v), cc(i) + bw / 2, vy(v), c_, 2.0)
    glow(l_, c_, 5, .55)
for i, tg, c_ in ((0, "VX-1", CY), (3, "VX-2", CY), (7, "VX-3", AM), (8, "VX-4 목표", AM)):
    text(s, cc(i) - 0.7, vy(vals[i]) - 0.53, 1.4, 0.2, P(tg, kick(c_, 8.5), a="c"), wrap=False)
cw_ = PW / 9
ya = vy(180)
line(s, cc(3) - bw / 2, ya, PX + PW, ya, TXT, 0.75, dash="sysdash")
line_alpha(s.shapes[-1], .5)
text(s, cc(2) + bw / 2 + 0.02, ya - 0.15, cc(3) - cc(2) - bw - 0.04, 0.3,
     [P("AVG", mono(7, MUT, 0.4), a="c", ls=1.0), P("180", mono(7, MUT, 0.4), a="c", ls=1.0)], wrap=False)
pA = (cc(0), vy(95) - 0.62)
pBb = (cc(7), vy(620) - 0.62)
l_ = line(s, pA[0], pA[1], pBb[0], pBb[1], TXT, 0.75, dash="dash")
line_alpha(l_, .55)
dot(s, pA, 0.06, TXT, gl=None)
dot(s, pBb, 0.06, AM, gl=(5, .5))
rot = math.degrees(math.atan2(pBb[1] - pA[1], pBb[0] - pA[0]))
mid = lerp(pA, pBb, 0.47)
nx, ny = math.sin(math.radians(rot)), -math.cos(math.radians(rot))
ctr = (mid[0] + nx * 0.2, mid[1] + ny * 0.2)
text(s, ctr[0] - 1.8, ctr[1] - 0.12, 3.6, 0.24, P([("연평균 +71%", S("semi", 10.5, TXT)), ("   ·   3.5년 ×6.5", mono(9, MUT, 0.4))], a="c"),
     wrap=False, rot=rot % 360)
big(s, 0.8, 2.12, 4.2, 1.6, [("×6.5", S("thin", 96, TXT, spc=-3))], stops=PRISM_H, angle=0)
text(s, 0.85, 3.78, 4.2, 0.22, P("VX-1 95 → VX-3 620 nits/lm  ·  점선 = 업계 평균 180", mono(8.5, MUT, 0.3)), wrap=False)
gline(s, PX, PY + PH, PX + PW, PY + PH, 1.25, gl=(5, .35))

# ════════════════════════════════════════════════════════════════════════════
# 11 포지셔닝 산점도
# ════════════════════════════════════════════════════════════════════════════
s = body("넓으면서 가벼운 오른쪽 아래 칸에 든 방식은 지금 VX-3 하나다", 2, "POSITIONING",
         NB.format(L_BODY) + "산점도 + 2×2 매트릭스 원형(네이티브 XY 차트). 축 범위를 고정해 두었으므로 점 라벨·기준선·목표 칸 글로우는 같은 좌표계로 계산해 옮깁니다. "
         "오른쪽 읽기 패널은 숫자 1개 + 근거 1줄 구조를 유지합니다.",
         "주: 시야각은 대각, 무게는 광학부 양안 합계. 기준선(45°, 20 g)은 일상 착용 안경형 요구 조건. VX-4는 2028년 설계 목표.\n"
         "출처: 베일라 옵틱스 벤치마크 시험(2026.09), 각 방식 대표 제품 공개 사양")
pts = {"comp": [("버드배스", 46, 38), ("자유곡면 프리즘", 40, 46), ("반사형 도파관", 50, 24), ("기존 회절 도파관", 30, 12),
                ("홀로그래픽 HOE", 36, 15)], "vx3": [("VX-3", 52, 9.6)], "vx4": [("VX-4 목표", 60, 8.0)]}
xd = XyChartData()
for key, nm in (("comp", "경쟁 방식"), ("vx3", "VX-3"), ("vx4", "VX-4 목표")):
    sr_ = xd.add_series(nm)
    for _, a, b in pts[key]:
        sr_.add_data_point(a, b)
sx, sy, sw, sh_ = ML, 2.05, 8.2, 4.55
SPL = (0.07, 0.04, 0.9, 0.84)
ch = add_chart(s, XL_CHART_TYPE.XY_SCATTER, sx, sy, sw, sh_, xd)
chart_base(ch, 9, MUT, face=GM4, plot_layout=SPL)
xa_, ya_ = ch.category_axis, ch.value_axis
for ax, lo, hi, nf in ((xa_, 20, 65, '0"°"'), (ya_, 0, 50, '0" g"')):
    axis_style(ax, MUT, 9, line=BRD, face=GM4)
    ax.minimum_scale, ax.maximum_scale, ax.major_unit = lo, hi, 10
    ax.tick_labels.number_format = nf
    ax.tick_labels.number_format_is_linked = False
for i, sr_ in enumerate(ch.plots[0].series):
    sr_.format.line.fill.background()
    sr_.marker.style = XL_MARKER_STYLE.CIRCLE
    if i == 0:
        sr_.marker.size = 9
        cfill(sr_.marker.format, color=SURF)
        cline(sr_.marker.format, color=MUT, w=1.0)
    elif i == 1:
        sr_.marker.size = 15
        cfill(sr_.marker.format, stops=[(0, AM), (0.5, MG), (1, CY)], angle=90)
        cline(sr_.marker.format, color=TXT, w=0.75)
        cglow(sr_.marker.format, MG, 9, .55)
    else:
        sr_.marker.size = 11
        cfill(sr_.marker.format, none=True)
        cline(sr_.marker.format, color=AM, w=1.0, dash="dash")
chart_fonts(ch, latin=GMN)
X_, Y_, W_, H_ = sx + SPL[0] * sw, sy + SPL[1] * sh_, SPL[2] * sw, SPL[3] * sh_


def px_(v):
    return X_ + W_ * (v - 20) / 45


def py_(v):
    return Y_ + H_ * (1 - v / 50)


gz = box(s, px_(45), py_(20), px_(65) - px_(45), py_(0) - py_(20), fill=CY)
set_fill(gz, grad=[(0, CY, .16), (1, CY, 0)], kind="circle")
to_back(gz)
line(s, px_(45), Y_, px_(45), Y_ + H_, MUT2, 0.75, dash="sysdash")
line(s, X_, py_(20), X_ + W_, py_(20), MUT2, 0.75, dash="sysdash")
text(s, px_(65) - 3.0, py_(20) + 0.08, 2.95, 0.2, P("TARGET  —  넓고 가볍다", kick(CY, 8), a="r"), wrap=False)
text(s, X_ + 0.06, Y_ + 0.04, 2.6, 0.2, P("무겁고 좁다", mono(8, MUT2, 0.8)), wrap=False)
lab = {"버드배스": (0.13, -0.1, "l"), "자유곡면 프리즘": (0.13, -0.1, "l"), "반사형 도파관": (0.13, -0.1, "l"),
       "기존 회절 도파관": (-0.13, 0.04, "r"), "홀로그래픽 HOE": (0.13, -0.13, "l")}
for nm, a, b in pts["comp"]:
    dx_, dy_, al = lab[nm]
    x_, y_ = px_(a), py_(b)
    tw = 2.0
    xx = x_ + dx_ if al == "l" else x_ + dx_ - tw
    if nm == "홀로그래픽 HOE":
        text(s, xx, y_ + dy_, 1.3, 0.38, [P(nm, S("reg", 9.5, TXT)), P(f"{a}° · {b} g", mono(8, MUT, 0.2))], wrap=False)
    else:
        text(s, xx, y_ + dy_, tw, 0.2, P([(nm + "  ", S("reg", 9.5, TXT)), (f"{a}° · {b:g} g", mono(8, MUT, 0.2))], a=al),
             wrap=False)
v3, v4 = (px_(52), py_(9.6)), (px_(60), py_(8.0))
line(s, v3[0] + 0.12, v3[1] + 0.01, v4[0] - 0.1, v4[1], AM, 0.75, dash="dash", tail="triangle")
text(s, v3[0] - 1.32, v3[1] - 0.48, 1.2, 0.4, [P("VX-3", S("semi", 12, TXT), a="r"), P("52° · 9.6 g", mono(8.5, CY, 0.2), a="r")],
     wrap=False)
text(s, v4[0] - 0.55, v4[1] + 0.14, 1.1, 0.38, [P("VX-4", S("semi", 10, AM), a="c"), P("2028 목표", mono(8, MUT, 0.2), a="c")],
     wrap=False)
text(s, X_ - 0.55, sy - 0.13, 3.0, 0.2, P("광학부 무게 (g, 양안)", S("reg", 8.5, MUT)), wrap=False)
text(s, X_ + W_ - 3.0, Y_ + H_ + 0.32, 3.0, 0.2, P("시야각 (°, 대각) →", S("reg", 8.5, MUT), a="r"), wrap=False)
RX = 9.3
text(s, RX, 2.1, 3.3, 0.2, P("READING", kick(MG, 8.5)), wrap=False)
reads = [("×1.7", PRISM_H, "시야각", "비슷한 무게(12 g)의 기존 회절 도파관 30° 대비 52°"),
         ("÷2.5", PRISM_H, "무게", "비슷한 시야각(50°)의 반사형 도파관 24 g 대비 9.6 g"),
         ("1/15", PRISM_H, "두께", "버드배스 21.0 mm 대비 1.4 mm")]
for k, (n, stp, t, d) in enumerate(reads):
    y_ = 2.42 + k * 1.38
    line(s, RX, y_, MR, y_, BRD, 0.75)
    big(s, RX, y_ + 0.1, 3.3, 0.75, [(n, S("light", 40, TXT, spc=-1.2))], stops=stp, angle=0)
    text(s, RX, y_ + 0.86, 3.333, 0.22, P(t, S("semi", 11, TXT)), wrap=False)
    text(s, RX, y_ + 1.08, 3.333, 0.22, P(d, S("reg", 9.5, MUT)), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 12 시장 라인
# ════════════════════════════════════════════════════════════════════════════
s = body("AR 광학 모듈 시장은 2031년 9.0조 원 — 절반 이상이 회절 도파관 몫이다", 2, "MARKET SIZE",
         NB.format(L_BODY) + "라인 차트(네이티브) 원형입니다. 전체 계열은 시안→마젠타 그라디언트 선 + 약한 글로우, 비교 계열은 앰버 단색이며 "
         "세로 드롭 라인이 '스펙트럼 빗'을 만듭니다. 데이터는 차트 데이터 편집으로 바꾸고 오른쪽 끝 라벨 y와 CAGR 수치를 다시 계산합니다.",
         "단위: 조 원. 글로벌 AR 글래스용 광학 모듈(도파관·결합기·프로젝터) 출하 금액, 2026년 이후 추정(E). CAGR은 2025→2031E 6년 기준.\n"
         "출처: 베일라 옵틱스 시장 모델 v3, 업계 출하 통계 종합")
tot = [1.2, 1.7, 2.5, 3.6, 5.0, 6.8, 9.0]
wg = [0.2, 0.4, 0.8, 1.4, 2.2, 3.3, 4.7]
cd = CategoryChartData()
cd.categories = ["2025", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
cd.add_series("AR 광학 모듈 전체", tot, number_format="0.0")
cd.add_series("회절 도파관", wg, number_format="0.0")
lx0, ly0, lw0, lh0 = ML, 2.0, CW, 4.6
LPL = (0.03, 0.06, 0.80, 0.80)
ch = add_chart(s, XL_CHART_TYPE.LINE, lx0, ly0, lw0, lh0, cd)
chart_base(ch, 10, MUT, face=GM4, plot_layout=LPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 10, 0
axis_style(ch.category_axis, MUT, 10, line=None, face=GM4)
for cb in ch._chartSpace.iter(qn("c:crossBetween")):
    cb.set("val", "between")
s0, s1 = ch.plots[0].series
for sr_ in (s0, s1):
    sr_.smooth = False
    sr_.marker.style = XL_MARKER_STYLE.NONE
cline(s0.format, w=2.5, stops=[(0, CY), (1, MG)], angle=0)
cglow(s0.format, MG, 6, .3)
cline(s1.format, color=AM, w=1.75)
cglow(s1.format, AM, 4, .25)
vlabels(s0, 10, TXT, XL_LABEL_POSITION.ABOVE, "0.0")
vlabels(s1, 9, AM, XL_LABEL_POSITION.BELOW, "0.0")
lc = ch._chartSpace.find(".//" + qn("c:lineChart"))
dl_ = etree.fromstring(f'<c:dropLines xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                       f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:spPr><a:ln w="6350">'
                       f'<a:solidFill><a:srgbClr val="{CY}"><a:alpha val="35000"/></a:srgbClr></a:solidFill></a:ln></c:spPr></c:dropLines>')
anchor = None
for tag in ("c:hiLowLines", "c:upDownBars", "c:marker", "c:smooth", "c:axId"):
    anchor = lc.find(qn(tag))
    if anchor is not None:
        break
anchor.addprevious(dl_)
for sr_, col in ((s0, TXT), (s1, AM)):
    mk = sr_.points[6].marker
    mk.style = XL_MARKER_STYLE.CIRCLE
    mk.size = 7
    cfill(mk.format, color=col)
    cline(mk.format, none=True)
    cglow(mk.format, col, 6, .55)
chart_fonts(ch, latin=GMN)
LX_, LY_, LW_, LH_ = lx0 + LPL[0] * lw0, ly0 + LPL[1] * lh0, LPL[2] * lw0, LPL[3] * lh0


def lpy(v):
    return LY_ + LH_ * (1 - v / 10)


gline(s, LX_, LY_ + LH_, LX_ + LW_, LY_ + LH_, 1.25, gl=(5, .35))
EX = LX_ + LW_ + 0.25
text(s, EX, lpy(9.0) - 0.2, 2.2, 0.42, [P("AR 광학 모듈 전체", S("semi", 12, TXT)), P("2031E 9.0조 원", mono(8.5, MUT, 0.3), sb=1)],
     wrap=False)
text(s, EX, lpy(4.7) - 0.2, 2.2, 0.42, [P("회절 도파관", S("semi", 12, AM)), P("2031E 4.7조 원 · 52%", mono(8.5, MUT, 0.3), sb=1)],
     wrap=False)
big(s, 1.25, 2.22, 2.6, 0.95, [("+40%", S("light", 50, TXT, spc=-1.5))], stops=[(0, CY), (1, MG)], angle=0)
text(s, 1.3, 3.16, 2.6, 0.2, P("전체 · 연평균 성장률", mono(8.5, MUT, 0.3)), wrap=False)
big(s, 4.0, 2.22, 2.6, 0.95, [("+69%", S("light", 50, AM, spc=-1.5))], stops=None)
text(s, 4.05, 3.16, 2.6, 0.2, P("회절 도파관 · 연평균 성장률", mono(8.5, MUT, 0.3)), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 13 TAM·SAM·SOM 동심원
# ════════════════════════════════════════════════════════════════════════════
s = body("2031년 목표는 회절 도파관 시장의 8%, 매출 3,760억 원", 2, "TARGET MARKET",
         NB.format(L_BODY) + "동심원(조리개) 다이어그램 원형입니다. 원 면적이 시장 규모에 비례하도록 반지름 = 2.15 × √(값/TAM)으로 계산했습니다. "
         "값을 바꾸면 반지름과 지시선 시작점을 다시 계산하고, 오른쪽 세 행의 수식(점유율 × 물량 × 단가)이 맞는지 확인합니다.",
         "주: 2031E 기준. TAM·SAM은 p.12 시장 모델과 같은 값. SOM = SAM 4.7조 원 × 8% = 3,760억 원 = 470만 세트 × 평균 판매가 8.0만 원.\n"
         "출처: 베일라 옵틱스 시장 모델 v3")
cc_ = (3.55, 4.35)
R0 = 2.15
radii = [R0, R0 * math.sqrt(4.7 / 9.0), R0 * math.sqrt(0.376 / 9.0)]
for k in range(72):
    ang = k * 5
    L1 = R0 + (0.24 if k % 6 == 0 else 0.1)
    l_ = line(s, *far(cc_, ang, R0 + 0.06), *far(cc_, ang, L1), MUT if k % 6 == 0 else MUT2, 0.5)
for k, (r, col) in enumerate(zip(radii, (CY, MG, AM))):
    o = box(s, cc_[0] - r, cc_[1] - r, 2 * r, 2 * r, fill=col, line=col, lw=1.0, shape="oval")
    if k < 2:
        set_fill(o, grad=[(0, col, .0), (1, col, .08)], kind="circle")
        grad_ln(o, [(0, col, 1), (1, col, .3)], 90)
        glow(o, col, 4, .12)
    else:
        set_fill(o, grad=[(0, AM, 1), (1, MG, .9)], angle=90)
        glow(o, AM, 10, .5)
for r in (0.95, 1.85):
    ring(s, cc_, 2 * r, MUT2, 0.5, fill=None, gl=None)
line(s, cc_[0] - R0 - 0.35, cc_[1], cc_[0] + R0 + 0.35, cc_[1], MUT2, 0.5, dash="sysdash")
line(s, cc_[0], cc_[1] - R0 - 0.35, cc_[0], cc_[1] + R0 + 0.35, MUT2, 0.5, dash="sysdash")
LX2 = 6.95
rowsM = [(2.85, CY, "TAM", "9.0조 원", "AR 글래스용 광학 모듈 전체 · 2031E", 0),
         (4.25, MG, "SAM", "4.7조 원", "회절 도파관 방식 · 전체의 52%", 1),
         (5.65, AM, "SOM", "3,760억 원", "SAM의 8% · 470만 세트 × 평균 판매가 8.0만 원", 2)]
for yy, col, tg, val, d, k in rowsM:
    if k < 2:
        dy = yy - cc_[1]
        xs = cc_[0] + math.sqrt(max(radii[k] ** 2 - dy ** 2, 0))
        line(s, xs, yy, LX2 - 0.15, yy, col, 0.75)
        dot(s, (xs, yy), 0.07, col, gl=(4, .5))
    else:
        st_ = far(cc_, 40, radii[2])
        p = poly(s, [st_, (5.1, yy), (LX2 - 0.15, yy)], line=col, lw=0.75, closed=False)
        dot(s, st_, 0.07, TXT, gl=(4, .5))
    line(s, LX2, yy - 0.62, MR, yy - 0.62, BRD, 0.75)
    text(s, LX2, yy - 0.5, 1.0, 0.2, P(tg, kick(col, 9)), wrap=False)
    tbx = text(s, LX2 + 1.0, yy - 0.42, 3.5, 0.7, P(val, S("light", 38, TXT, spc=-1.2)), wrap=False, anchor="m")
    if k == 2:
        gtext(tbx, [(0, AM), (1, MG)], 0)
    text(s, LX2 + 1.0, yy + 0.3, 4.7, 0.22, P(d, S("reg", 10, MUT)), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 14 고객 전환 — 조리개 퍼널
# ════════════════════════════════════════════════════════════════════════════
s = body("평가 키트 14곳 가운데 1곳이 양산 발주를 냈다 — 첫 출하는 2027년 2분기 12만 세트", 2, "TRACTION",
         NB.format(L_BODY) + "조리개 퍼널 원형입니다. 빛이 네 개의 슬릿을 지나며 좁아지고, 슬릿 높이는 단계별 고객 수에 비례합니다(14곳 = 1.6in). "
         "단계 수치가 바뀌면 슬릿 높이·빛 다각형 꼭짓점·전환율 라벨을 함께 다시 계산합니다.",
         "주: 2026년 11월 기준 누적. 전환율 = 다음 단계 수 ÷ 이전 단계 수(6/14 = 43%, 3/6 = 50%, 1/3 = 33%). 고객사명은 계약상 비공개.\n"
         "출처: 베일라 옵틱스 사업개발 파이프라인")
apx = [1.3, 4.35, 7.4, 10.45]
cnt = [14, 6, 3, 1]
cy4 = 4.05
hh = [1.6 * c / 14 / 2 for c in cnt]
top = [(0, cy4 - hh[0])] + [(x, cy4 - h) for x, h in zip(apx, hh)] + [(13.333, cy4 - hh[3])]
bot = [(p[0], 2 * cy4 - p[1]) for p in reversed(top)]
bm = poly(s, top + bot, fill=CY)
set_fill(bm, grad=[(0, CY, .30), (0.55, MG, .32), (1, AM, .5)], angle=0)
for j in range(9):
    f = j / 8 - 0.5
    ptsj = [(0, cy4 + f * 2 * hh[0])] + [(x, cy4 + f * 2 * h) for x, h in zip(apx, hh)] + [(13.333, cy4 + f * 2 * hh[3])]
    pj_ = poly(s, ptsj, line=TXT, lw=0.5 if j != 4 else 1.0, closed=False)
    line_alpha(pj_, .2 if j != 4 else .55)
ray(s, (apx[3], cy4), (13.333, cy4), AM, 1.75, a0=1, a1=.4, src=TXT, gl=(7, .6))
for x, h, c in zip(apx, hh, cnt):
    for y1, y2 in ((cy4 - h - 0.35, cy4 - h), (cy4 + h, cy4 + h + 0.35)):
        line(s, x, y1, x, y2, MUT, 2.5)
    line(s, x - 0.07, cy4 - h, x + 0.07, cy4 - h, TXT, 0.75)
    line(s, x - 0.07, cy4 + h, x + 0.07, cy4 + h, TXT, 0.75)
    tb_ = text(s, x + 0.12, 2.12, 2.0, 0.8, P(str(c), S("light", 54, TXT, spc=-1.5)), wrap=False)
    if c == 1:
        gtext(tb_, [(0, AM), (1, MG)])
conv = ["43%", "50%", "33%"]
for k in range(3):
    mx = (apx[k] + apx[k + 1]) / 2
    hm = (hh[k] + hh[k + 1]) / 2
    text(s, mx - 0.6, cy4 - hm - 0.3, 1.2, 0.2, P("→ " + conv[k], mono(9.5, TXT, 0.4), a="c"), wrap=False)
stg = [("평가 키트 출하", "스마트글래스 OEM·ODM 14곳\n2025년 9월 – 2026년 6월"),
       ("PoC 착용 시험", "6곳 · 시제품 8주 착용 시험"),
       ("설계 채택", "3곳이 2027–28년 모델에\nVX-3을 광학 엔진으로 지정"),
       ("양산 발주", "OEM-A 12만 세트\n2027년 2분기 첫 출하")]
for x, (t, d) in zip(apx, stg):
    text(s, x + 0.12, 5.42, 2.6, 0.25, P(t, S("semi", 13, TXT)), wrap=False)
    text(s, x + 0.12, 5.72, 2.06 if x > 10 else 2.8, 0.6, P(d, S("reg", 9.5, MUT), ls=1.4))

# ════════════════════════════════════════════════════════════════════════════
# 15 간지 03
# ════════════════════════════════════════════════════════════════════════════
divider("03", [(0, AM), (1, MG)], "양산 계획과 투자 제안",
        "2027년 2분기 첫 출하부터 2028년 4분기 월 6만 세트까지의 일정과, 그 일정에 필요한 자금.",
        "16 로드맵   ·   17 원가 구조   ·   18 투자 요청", motif_lens,
        "간지 원형 3(렌즈 집광). 여러 색 광선이 렌즈를 지나 초점 F에 모입니다. 결론·요청 섹션에 씁니다. "
        "이름·결론은 플레이스홀더이고 광선·렌즈는 장식입니다.")

# ════════════════════════════════════════════════════════════════════════════
# 16 로드맵 — 그라디언트 빔 타임라인
# ════════════════════════════════════════════════════════════════════════════
s = body("2027년 2분기에 첫 출하하고, 2028년 4분기에 월 6만 세트 체제를 갖춘다", 3, "ROADMAP",
         NB.format(L_BODY) + "타임라인 원형입니다. 분기 눈금은 균등 간격(1.1875in)이고, 마일스톤 라벨은 빔 위아래로 번갈아 둡니다. "
         "아래 지표 띠의 값은 해당 분기 노드의 x에 맞춰 있으니, 일정을 옮기면 지표 열도 같은 x로 옮깁니다.",
         "주: 모듈 원가는 1세트(양안) 기준, p.17 원가 구조와 같은 값. 생산능력은 월 최대 출하 가능 세트.\n출처: 베일라 옵틱스 양산 계획 v4(2026.11)")
q = [2.6 + i * 1.1875 for i in range(9)]
yb_ = 3.75
gline(s, 2.3, yb_, 12.4, yb_, 3.0, gl=(7, .4))
for i, xq in enumerate(q):
    line(s, xq, yb_ - 0.07, xq, yb_ + 0.07, MUT, 0.75)
text(s, 1.45, yb_ - 0.1, 0.75, 0.2, P("2026", mono(8, MUT2, 0.8), a="r"), wrap=False)
for xq, yr in ((q[1] - 0.55, "2027"), (q[5] - 0.55, "2028")):
    text(s, xq, yb_ - 0.32, 0.8, 0.2, P(yr, mono(8, MUT2, 0.8)), wrap=False)
for xq in (q[1] - 0.6, q[5] - 0.6):
    line(s, xq, 2.3, xq, 5.2, BRD, 0.75, dash="sysdash")
ms = [(0, "up", "2026 Q4  ·  NOW", "시리즈 B 클로징", "450억 원 · 리드 투자자 확정 후 12월", CY),
      (1, "dn", "2027 Q1", "나노임프린트 라인 1 가동", "월 2만 세트 · 경기 남부 공장", MG),
      (2, "up", "2027 Q2", "첫 양산 출하", "OEM-A 12만 세트", AM),
      (4, "dn", "2027 Q4", "수율 78% · 원가 7.4만 원", "VX-3 양산 원가 목표 달성", MG),
      (6, "up", "2028 Q2", "VX-4 엔지니어링 샘플", "60° · 8.0 g · 1,100 nits/lm", AM),
      (8, "dn", "2028 Q4", "라인 2 증설", "월 6만 세트 생산 체제", AM)]
for i, side, dt, t, d, col in ms:
    xq = q[i]
    if i == 0:
        ring(s, (xq, yb_), 0.3, CY, 1.25, fill=CY, gl=(10, .6))
    else:
        ring(s, (xq, yb_), 0.2, col, 1.25, fill=BG, gl=(6, .5))
    al = "r" if i == 8 else "l"
    if side == "up":
        line(s, xq, yb_ - 0.2, xq, 3.22, col, 0.5)
        tx, ty = xq - 0.02, 2.28
    else:
        line(s, xq, yb_ + 0.2, xq, 4.3, col, 0.5)
        tx, ty = xq - 0.02, 4.38
    if al == "r":
        tx = xq + 0.02 - 2.3
    text(s, tx, ty, 2.3, 0.2, P(dt, kick(col, 8.5), a=al), wrap=False)
    text(s, tx, ty + 0.24, 2.3, 0.26, P(t, S("semi", 13, TXT), a=al), wrap=False)
    text(s, tx, ty + 0.53, 2.3, 0.22, P(d, S("reg", 9.5, MUT), a=al), wrap=False)
text(s, ML, 5.48, 1.6, 0.2, P("METRIC", mono(8, MUT2, 1.2)), wrap=False)
mrows = [("월 생산능력", ["3천", "2만", "2만", "6만"], "세트"), ("공정 수율", ["41%", "63%", "78%", "84%"], ""),
         ("모듈 원가", ["12.9", "9.8", "7.4", "6.1"], "만 원")]
mcols = [q[0], q[2], q[4], q[8]]
for xq, lab_ in zip(mcols, ("26 Q4", "27 Q2", "27 Q4", "28 Q4")):
    text(s, xq - 0.6, 5.48, 1.2, 0.2, P(lab_, mono(8, MUT2, 0.6), a="c"), wrap=False)
for r, (nm, vs, unit) in enumerate(mrows):
    yy = 5.74 + r * 0.36
    line(s, ML, yy, MR, yy, BRD, 0.75)
    text(s, ML, yy + 0.07, 1.6, 0.22, P([(nm, S("semi", 10.5, TXT)), ("  " + unit, S("reg", 8.5, MUT))]), wrap=False)
    for k, (xq, v) in enumerate(zip(mcols, vs)):
        text(s, xq - 0.6, yy + 0.06, 1.2, 0.24, P(v, mono(11, AM if k == 3 else TXT, 0.2), a="c"), wrap=False)
    for k in range(3):
        l_ = line(s, mcols[k] + 0.42, yy + 0.18, mcols[k + 1] - 0.42, yy + 0.18, MUT2, 0.5, dash="sysdash")

# ════════════════════════════════════════════════════════════════════════════
# 17 원가 워터폴
# ════════════════════════════════════════════════════════════════════════════
s = body("모듈 원가 18.6만 원 → 7.4만 원 — 절감분의 46%가 나노임프린트 전환에서 나온다", 3, "UNIT COST",
         NB.format(L_BODY) + "워터폴 원형(네이티브 누적 막대 + 투명 기준 계열). 시작 막대는 시안 페이드, 감소분은 마젠타 반투명, 결과 막대는 프리즘 그라디언트입니다. "
         "값 라벨·점선 커넥터는 오버레이 도형이므로 데이터가 바뀌면 기준 계열(누적 잔액)과 함께 다시 배치합니다.",
         "주: 모듈 1세트(양안) 제조 원가, 2025년 시제품 실적 → 2027년 양산 추정(E). 수율은 최종 검사 통과율. 감소 요인 합계 −11.2만 원 = 18.6 − 7.4.\n"
         "출처: 베일라 옵틱스 원가 모델 v4(2026.11)")
wcats = ["2025 시제품", "나노임프린트 전환", "수율 41→78%", "고굴절 폴리머 기판", "광원 모듈 통합", "검사 자동화", "2027 양산"]
base = [0, 13.4, 9.8, 8.4, 7.8, 7.4, 0]
totv = [18.6, 0, 0, 0, 0, 0, 7.4]
dec = [0, 5.2, 3.6, 1.4, 0.6, 0.4, 0]
cd = CategoryChartData()
cd.categories = wcats
cd.add_series("기준", base, number_format="0.0")
cd.add_series("합계", totv, number_format="0.0")
cd.add_series("절감", dec, number_format="0.0")
wx, wy, ww, wh = ML, 2.05, CW, 4.5
WPL = (0.0, 0.08, 1.0, 0.80)
WMAX, WGAP = 21, 60
ch = add_chart(s, XL_CHART_TYPE.COLUMN_STACKED, wx, wy, ww, wh, cd)
chart_base(ch, 10, MUT, face=GM4, plot_layout=WPL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 10, line=None, face="reg")
pl = ch.plots[0]
pl.overlap, pl.gap_width = 100, WGAP
sb_, st_, sd_ = pl.series
cfill(sb_.format, none=True)
cline(sb_.format, none=True)
cfill(st_.format, stops=[(0, CY, .85), (1, CY, .1)])
cline(st_.format, none=True)
cfill(st_.points[6].format, stops=[(0, AM, 1), (0.5, MG, .95), (1, CY, .55)])
cline(st_.points[6].format, none=True)
cglow(st_.points[6].format, MG, 8, .35)
cfill(sd_.format, color=MG, alpha=.16)
cline(sd_.format, color=MG, w=0.75)
cfill(sd_.points[1].format, color=MG, alpha=.42)
cline(sd_.points[1].format, color=MG, w=1.0)
cglow(sd_.points[1].format, MG, 6, .4)
chart_fonts(ch)
wc, wb, wv, (WX, WY, WW, WH) = bar_geom(wx, wy, ww, wh, WPL, 7, WGAP, WMAX)
lvl = [18.6, 13.4, 9.8, 8.4, 7.8, 7.4]
for i in range(6):
    l_ = line(s, wc(i) + wb / 2, wv(lvl[i]), wc(i + 1) - wb / 2, wv(lvl[i]), MUT, 0.75, dash="sysdash")
for i, v, col in ((0, 18.6, TXT), (6, 7.4, AM)):
    text(s, wc(i) - 0.6, wv(v) - 0.34, 1.2, 0.26, P(f"{v:.1f}", mono(14, col, 0), a="c"), wrap=False)
    cap = line(s, wc(i) - wb / 2, wv(v), wc(i) + wb / 2, wv(v), CY if i == 0 else AM, 2.0)
    glow(cap, CY if i == 0 else AM, 5, .55)
for i in range(1, 6):
    text(s, wc(i) - 0.6, wv(base[i]) + 0.05, 1.2, 0.24, P(f"−{dec[i]:.1f}", mono(12, MG, 0), a="c"), wrap=False)
gline(s, WX, WY + WH, WX + WW, WY + WH, 1.25, gl=(5, .35))
big(s, 7.75, 2.12, 4.88, 1.55, [("−60%", S("thin", 96, TXT, spc=-3))], stops=PRISM_H, angle=0)
text(s, 7.8, 3.72, 4.8, 0.2, P("모듈 1세트(양안) 원가 18.6 → 7.4만 원  ·  −11.2만 원", mono(8.5, MUT, 0.3)), wrap=False)
text(s, 7.8, 3.98, 4.8, 0.24, P("나노임프린트와 수율 개선, 두 요인이 절감분의 79%", S("semi", 11, TXT)), wrap=False)

# ════════════════════════════════════════════════════════════════════════════
# 18 투자 요청 — 450억 쇼피스 + 도넛
# ════════════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes=NB.format(L_BLANK) + "투자 요청 쇼피스입니다. 왼쪽 금액은 Thin 230pt 그라디언트 텍스트, 오른쪽 도넛은 네이티브 차트(3조각 이하)입니다. "
            "도넛 데이터를 바꾸면 범례 행의 비율·금액과 왼쪽 문장 속 비율(80%)을 함께 고치고, 조건 표는 텍스트만 교체합니다.")
tick(s)
chrome(s, 3, "THE ASK")
big(s, 0.35, 0.8, 7.2, 4.0, [("450", S("thin", 230, TXT, spc=-8)), ("억 원", S("light", 40, TXT, spc=-1))], anchor="b")
text(s, ML, 5.0, 6.4, 1.0, P("양산 라인을 세우고 VX-4를 완성하는 데\n450억 원이 필요하다", S("semi", 24, TXT, spc=-0.8), ls=1.15))
text(s, ML, 6.08, 6.3, 0.5, P("자금의 80%를 생산 능력과 차세대 엔진에 쓰고, 2028년 4분기에 월 6만 세트 체제를 갖춘다.",
                              S("reg", 11, MUT), ls=1.4))
use = [("양산 라인", 216, 48, CY, "나노임프린트 라인 2개 · 검사 자동화"), ("R&D", 144, 32, MG, "VX-4 · 60° · 1,100 nits/lm"),
       ("사업개발·운영", 90, 20, AM, "OEM 공동 개발 · 인력 30명 충원")]
cd = CategoryChartData()
cd.categories = [u[0] for u in use]
cd.add_series("사용처 (억 원)", [u[1] for u in use], number_format="0")
dx_, dy_, dd_ = 7.6, 1.25, 2.9
ch = add_chart(s, XL_CHART_TYPE.DOUGHNUT, dx_, dy_, dd_, dd_, cd)
chart_base(ch, 9, MUT, face=GM4, plot_layout=(0.03, 0.03, 0.94, 0.94))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "76")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
dser = ch.plots[0].series[0]
for i, u in enumerate(use):
    f_ = dser.points[i].format
    cfill(f_, stops=[(0, u[3], 1), (1, u[3], .75)], angle=90)
    cline(f_, color=BG, w=2.5)
    cglow(f_, u[3], 6, .3)
chart_fonts(ch)
ccx, ccy = dx_ + dd_ / 2, dy_ + dd_ / 2
text(s, ccx - 0.8, ccy - 0.42, 1.6, 0.55, P([("30", S("light", 36, TXT, spc=-1)), ("개월", S("reg", 12, MUT))], a="c"), wrap=False)
text(s, ccx - 0.8, ccy + 0.16, 1.6, 0.2, P("RUNWAY", kick(MUT, 8), a="c"), wrap=False)
LG = 10.75
for k, (nm, amt, pct, col, d) in enumerate(use):
    yy = 1.45 + k * 0.92
    l_ = line(s, LG, yy + 0.06, LG + 0.3, yy + 0.06, col, 2.0)
    glow(l_, col, 4, .5)
    text(s, LG + 0.4, yy - 0.08, 1.5, 0.3, P(f"{pct}%", mono(16, col, 0)), wrap=False)
    text(s, LG, yy + 0.24, 1.9, 0.24, P([(nm + "  ", S("semi", 11, TXT)), (f"{amt}억", mono(9, MUT, 0))]), wrap=False)
    text(s, LG, yy + 0.47, 1.883, 0.2, P(d, S("reg", 8, MUT2)), wrap=False)
kv = [("라운드", "시리즈 B"), ("규모", "450억 원 · 보통주 전환우선주"), ("목표 클로징", "2026년 12월"),
      ("런웨이", "30개월 · 2029년 2분기까지"), ("핵심 마일스톤", "2028년 4분기 월 6만 세트 · VX-4 샘플")]
text(s, 7.6, 4.5, 3.0, 0.2, P("TERMS", kick(AM, 8.5)), wrap=False)
for k, (kk, vv) in enumerate(kv):
    yy = 4.78 + k * 0.38
    line(s, 7.6, yy, MR, yy, BRD, 0.75)
    text(s, 7.6, yy + 0.08, 1.5, 0.22, P(kk, S("reg", 10, MUT)), wrap=False)
    text(s, 9.1, yy + 0.07, 3.53, 0.24, P(vv, S("semi", 11, TXT if k else AM)), wrap=False)
line(s, 7.6, 4.78 + 5 * 0.38, MR, 4.78 + 5 * 0.38, BRD, 0.75)

# ════════════════════════════════════════════════════════════════════════════
# 19 마무리 — 재결합
# ════════════════════════════════════════════════════════════════════════════
s = D.slide(L_COV, notes=NB.format(L_COV) + "마무리 원형입니다. 표지의 분광을 거꾸로 돌려 세 색 광선이 프리즘에서 다시 흰 빛 하나로 합쳐집니다. "
            "표지 레이아웃을 재사용하므로 제목·부제(연락처)는 플레이스홀더에서 바꾸고, 광선 장식은 그대로 둡니다.")
A2 = (6.9, 1.35)
_, B2, C2 = (None, (6.9 - 1.45, 1.35 + 2.511), (6.9 + 1.45, 1.35 + 2.511))
e2 = lerp(B2, A2, 0.4)
x2 = lerp(A2, C2, 0.577)
srcs = [(0, 0.55), (0, 2.3), (0, 4.05)]
dl0, dl3 = adir(e2, srcs[0]) % 360, adir(e2, srcs[2]) % 360          # 0~360으로 펴서 보간(짧은 쪽)
Lr = math.hypot(e2[0], e2[1] - 2.3) + 0.4
dsr = [dl0 + (dl3 - dl0) * k / 3 for k in range(4)]
for k, col in enumerate((AM, MG, CY)):
    w_ = poly(s, [e2, far(e2, dsr[k], Lr), far(e2, dsr[k + 1], Lr)], fill=col)
    set_fill(w_, grad=[(0, col, .04), (1, col, .42)], angle=0)
hairs(s, e2, dl0, dl3, Lr, n=25, rev=True)
for sp_, col in zip((dl0, (dsr[1] + dsr[2]) / 2, dl3), (AM, MG, CY)):
    p = far(e2, sp_, Lr)
    ray(s, p, e2, col, 1.25, a0=.4, a1=1, gl=(5, .45))
wd = poly(s, [x2, lerp(B2, A2, 0.38), lerp(B2, A2, 0.42)], fill=TXT)
set_fill(wd, grad=[(0, MG, .5), (1, TXT, .8)], angle=0)
prism(s, A2, 2.9)
xe = (13.333, x2[1] - 0.22)
ray(s, x2, xe, TXT, 2.5, a0=1, a1=.85, gl=(10, .45))
dot(s, x2, 0.08, TXT, gl=(10, .7))
for r in (1.6, 3.0):
    p = poly(s, arc_pts(x2, r, -25, 25, 30), line=MUT2, lw=0.5, closed=False)
    line_alpha(p, .6)
text(s, x2[0] + 3.2, x2[1] - 0.52, 2.6, 0.22, P(theta("δ", "0° · 백색광 재결합", MUT, 8.5)), wrap=False)
text(s, 7.9, 0.5, 4.733, 0.5, [P("THANK YOU  ·  2026.12", mono(8.5, MUT, 1.6), a="r"),
                                P("VX-IR-2026-12 · 대외비", S("reg", 8.5, MUT2), a="r", sb=3)], wrap=False)
text(s, ML, 3.96 + 0.3, 6.0, 0.22, P("NEXT  /  DATA ROOM & TECHNICAL DEEP DIVE", kick(CY)), wrap=False)
st = S("semi", 58, TXT, spc=-2.2)
fill_tf(s.shapes.title.text_frame, P("다시,\n하나의 빛으로", st, ls=1.02))
_check_fit(P("다시,\n하나의 빛으로", st, ls=1.02), 6.2, 2.0, label="close title")
fill_tf(s.placeholders[1].text_frame, [P("ir@veyla.example  ·  한서윤 CTO · 정민재 CEO", S("reg", 13, MUT), ls=1.3),
                                       P("데이터룸·광학 시험 영상·고객 레퍼런스는 NDA 후 공유", S("reg", 11, MUT2), ls=1.3)])

# ── 저장 ────────────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
names = ["cover-dispersion-fan", "contents-three-rays", "prologue-big-number", "section-divider-prism",
         "light-path-cross-section", "statement-prism-field", "exploded-engine-stack", "spec-comparison-table",
         "section-divider-tir", "hero-efficiency-column", "positioning-scatter-matrix", "market-line-droplines",
         "tam-sam-som-aperture", "traction-aperture-funnel", "section-divider-lens", "roadmap-beam-timeline",
         "unit-cost-waterfall", "ask-big-number-doughnut", "closing-recombination"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 5, 10, 7, 18], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join(WARN) if WARN else "no overflow warnings")
