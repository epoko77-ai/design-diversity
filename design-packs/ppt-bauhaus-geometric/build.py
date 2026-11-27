# -*- coding: utf-8 -*-
"""ppt-bauhaus-geometric — renewal v5 네이티브 템플릿 (21장).
장르: 가상 건축·디자인 학교 '원방각 조형학교'의 개교 100주년 기념전 「형태의 문법」 전시 기획안.
원(파랑)·삼각(노랑)·사각(빨강) 세 기본형과 삼원색만으로, 도형 자체가 차트·다이어그램이 된다.
실행: python3 build.py  → template.pptx
"""
import os, sys, math, json
import datetime as dt
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
SQ3 = 3 ** 0.5

# ── 팔레트 (원본 팩 hex 그대로 + 잉크·페이퍼 명도 단계) ─────────────────────
PAPER, WHITE, INK = "F0EDE4", "FFFFFF", "1A1A1A"
RED, YEL, BLU = "D62828", "F4C20D", "1D4ED8"
MUT = "6E6A62"      # 잉크 60 — 보조 글자
RULE = "CFCABD"     # 페이퍼 셰이드 — 구조 격자·헤어라인
TRACK = "E2DDD0"    # 페이퍼 셰이드 — 빈 트랙·재현품
INK_L = "3A3936"    # 잉크 틴트 — 잉크 위 헤어라인
ON_INK = "A9A498"   # 잉크 위 보조 글자

THEME = {
    "name": "Bauhaus Geometric",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": INK_L, "lt2": WHITE, "accent1": RED, "accent2": YEL,
               "accent3": BLU, "accent4": INK, "accent5": MUT, "accent6": RULE,
               "hlink": BLU, "folHlink": MUT},
    "major": "Poppins Bold", "minor": "Pretendard",
}

# ── 폰트 — Futura → Poppins(기하 산세리프), Inter → Pretendard ───────────────
DISP = "poppins-900"     # Poppins Black + Pretendard Black
B8 = "poppins-800"
B7 = "poppins-700"
CAPF = "poppins-600"
NUMM = "poppins-500"
FACE["head"] = (FACE["poppins-700"][0], False, FACE["poppins-700"][2], "xbold")   # Poppins Bold + Pretendard ExtraBold
HEAD = "head"

# ── 그리드: 12열, 좌우 0.7in, 거터 0.2in ──────────────────────────────
W, H = 13.333, 7.5
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


def cap(size=7.5, c=MUT, f=CAPF, spc=1.4):
    return S(f, size, c, spc=spc)


def klab(size=7.5, c=MUT, f="semi"):
    """한글 라벨 — 라틴 대문자 라벨과 달리 자간을 넓히지 않는다."""
    return S(f, size, c, spc=0.2)


def TP(content, st, lh=1.2, a="l", sb=0, sa=0):
    """정확 행간(pt) 문단 — 넘침 검사 행간도 맞춘다."""
    return P(content, st, a=a, ls=lh / 1.2, sb=sb, sa=sa, lsp=round(st["s"] * lh, 1))


T_TITLE = S(HEAD, 26, INK, spc=-0.6)
T_BODY = S("reg", 10.5, INK)
T_BODYM = S("reg", 9.5, MUT)
T_SRC = S("reg", 7.5, MUT)
T_SRCB = S("semi", 7.5, INK)

SECS = [("c", "기획", BLU), ("t", "전시", YEL), ("s", "운영", RED)]

D = Deck(THEME)
D.prs.core_properties.title = "바우하우스 지오메트릭 — 전시 기획안 템플릿"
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
            if font.get("script") == "Hang":
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


theme_fonts(D.prs, ("Poppins Bold", "Pretendard ExtraBold"), ("Pretendard", "Pretendard"))
D.keep_layouts({0: "01 표지 · 작도", 5: "02 본문 · 페이퍼", 2: "03 간지 · 색면",
                6: "04 빈 화면 · 페이퍼", 1: "05 임팩트 · 잉크"})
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


# ── 기하 헬퍼 ─────────────────────────────────────────────────────────
def circle(s, x0, y0, r, fill=None, line=None, lw=2.0, name=None):
    return box(s, x0 - r, y0 - r, 2 * r, 2 * r, fill=fill, line=line, lw=lw, shape="oval", name=name)


def tri_up(s, x, y_base, side, fill=None, line=None, lw=2.0, name=None):
    h = side * SQ3 / 2
    return box(s, x, y_base - h, side, h, fill=fill, line=line, lw=lw, shape="tri", name=name)


def tri_c(s, x0, y0, side, direction="up", fill=None, line=None, lw=1.0, name=None):
    """중심 (x0,y0) 정삼각형. direction: up/down/right/left (0/180/90/270° 회전만)."""
    h = side * SQ3 / 2
    rot = {"up": 0, "down": 180, "right": 90, "left": 270}[direction]
    return box(s, x0 - side / 2, y0 - h / 2, side, h, fill=fill, line=line, lw=lw, shape="tri", rot=rot, name=name)


def circ_pts(x0, y0, r, n=160):
    return [(x0 + r * math.cos(2 * math.pi * i / n), y0 + r * math.sin(2 * math.pi * i / n)) for i in range(n)]


def tri_pts(x, y_base, side):
    h = side * SQ3 / 2
    return [(x, y_base), (x + side, y_base), (x + side / 2, y_base - h)]


def rect_pts(x, y, w, h):
    return [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]


def clip(subject, clipper):
    """Sutherland–Hodgman — 볼록 다각형 교집합(겹침면 계산)."""
    area = sum(clipper[i][0] * clipper[(i + 1) % len(clipper)][1] - clipper[(i + 1) % len(clipper)][0] * clipper[i][1]
               for i in range(len(clipper)))
    sg = 1 if area > 0 else -1

    def ins(p, a, b):
        return sg * ((b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0])) >= 0

    def inter(p1, p2, a, b):
        x1, y1 = p1; x2, y2 = p2; x3, y3 = a; x4, y4 = b
        den = (x1 - x2) * (y3 - y4) - (y1 - y2) * (x3 - x4)
        t = ((x1 - x3) * (y3 - y4) - (y1 - y3) * (x3 - x4)) / den
        return (x1 + t * (x2 - x1), y1 + t * (y2 - y1))

    out = list(subject)
    for i in range(len(clipper)):
        a, b = clipper[i], clipper[(i + 1) % len(clipper)]
        inp, out = out, []
        if not inp:
            break
        sp = inp[-1]
        for e in inp:
            if ins(e, a, b):
                if not ins(sp, a, b):
                    out.append(inter(sp, e, a, b))
                out.append(e)
            elif ins(sp, a, b):
                out.append(inter(sp, e, a, b))
            sp = e
    return out


def overlap(s, A, B, fill, name="overlap-face"):
    """겹침면 = 남은 원색. 두 볼록 도형의 교집합을 자유형으로 칠한다."""
    pts = clip(A, B)
    if len(pts) >= 3:
        return poly(s, pts, fill=fill, name=name)


def ring(s, x0, y0, r, t, fill, name=None):
    sh = s.shapes.add_shape(MSO_SHAPE.DONUT, E(x0 - r), E(y0 - r), E(2 * r), E(2 * r))
    _strip_style(sh)
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.fill.background()
    sh.adjustments[0] = t / (2 * r)
    if name:
        sh.name = name
    return sh


def sector(s, x0, y0, r, t, a0, a1, fill, name=None):
    """링 조각(BLOCK_ARC). 각도: 3시=0°, 시계방향."""
    sh = s.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, E(x0 - r), E(y0 - r), E(2 * r), E(2 * r))
    _strip_style(sh)
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.fill.background()
    sh.adjustments[0] = (a0 % 360) * 0.6
    sh.adjustments[1] = (a1 % 360) * 0.6
    sh.adjustments[2] = t / (2 * r)
    if name:
        sh.name = name
    return sh


def glyph(s, kind, x, y, size, fill=None, line=None, lw=1.0, center=False):
    """기본형 기호(size×size 상자). 삼각형은 밑변 정렬(center=True면 세로 중앙)."""
    if kind == "c":
        return circle(s, x + size / 2, y + size / 2, size / 2, fill=fill, line=line, lw=lw)
    if kind == "t":
        h = size * SQ3 / 2
        yy = y + (size - h) / 2 if center else y + size - h
        return box(s, x, yy, size, h, fill=fill, line=line, lw=lw, shape="tri")
    return box(s, x, y, size, size, fill=fill, line=line, lw=lw)


def trio(s, x, y, size=0.13, gap=0.06):
    out = []
    for k, (kind, _, col) in enumerate(SECS):
        out.append(glyph(s, kind, x + k * (size + gap), y, size, fill=col))
    return out


def cross(s, x0, y0, L, color, lw=0.75):
    line(s, x0 - L, y0, x0 + L, y0, color, lw)
    line(s, x0, y0 - L, x0, y0 + L, color, lw)


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
bg(D.prs.slide_master, PAPER)

lo_cover = D.layouts["01 표지 · 작도"]
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.2, 5.3, 3.1, 112, DISP, INK, spc=-4, ls=0.98, prompt="전시\n제목")
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 4.86, 5.0, 0.7, 14, "med", INK, ls=1.35, prompt="부제 — 기관·행사·문서 성격")

lo_body = D.layouts["02 본문 · 페이퍼"]
strip_ph(lo_body, keep=(PP_PLACEHOLDER.TITLE,))
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.TITLE)[0], ML, 1.14, span(9), 0.9, 26, HEAD, INK,
                  spc=-0.6, ls=0.994, prompt="결론을 한 문장으로 쓴 제목 (최대 2줄)")

lo_div = D.layouts["03 간지 · 색면"]
bg(lo_div, BLU)
invert_clrmap(lo_div)
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.TITLE)[0], ML, 1.32, 4.3, 1.45, 84, DISP, PAPER,
                  spc=-2.5, ls=1.0, prompt="장 제목")
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.BODY)[0], ML, 3.3, 4.1, 1.15, 13, "reg", PAPER,
                  ls=1.45, prompt="이 장의 결론 1~2문장")

lo_blank = D.layouts["04 빈 화면 · 페이퍼"]
strip_ph(lo_blank)
lo_ink = D.layouts["05 임팩트 · 잉크"]
strip_ph(lo_ink)
bg(lo_ink, INK)
invert_clrmap(lo_ink)

sc = D.scratch()
RUN_A = "형태의 문법"
RUN_B = "  —  원방각 조형학교 개교 100주년 기념전 · 전시 기획안"


def running_head(lname, dark=False):
    tc, mc = (PAPER, ON_INK) if dark else (INK, MUT)
    for sh in trio(sc, ML, 0.43):
        D.move_to_layout(sh, lname)
    D.move_to_layout(text(sc, ML + 0.66, 0.39, 5.5, 0.2, P([(RUN_A, S("bold", 8, tc)), (RUN_B, S("med", 8, mc))]),
                          wrap=False, check=False), lname)
    D.move_to_layout(line(sc, ML, 0.7, CR, 0.7, tc, 2.0), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.5, 0.385, 0.5, 0.2, S(B7, 9, tc)), lname)
    D.move_to_layout(text(sc, CR - 3.2, 7.0, 3.2, 0.18, P("WONBANGGAK SCHOOL OF FORM  ·  2026.12", cap(6.5, mc, spc=1.2), a="r"),
                          wrap=False, check=False), lname)


running_head("02 본문 · 페이퍼")
running_head("04 빈 화면 · 페이퍼")
running_head("05 임팩트 · 잉크", dark=True)
# 표지 크롬
D.move_to_layout(text(sc, ML, 0.5, 5.2, 0.22, P([("WONBANGGAK SCHOOL OF FORM", S(B7, 8.5, INK, spc=2.0)),
                                                  ("    1927 — 2027", S(NUMM, 8.5, MUT, spc=1.2))]),
                      wrap=False, check=False), "01 표지 · 작도")
for sh in trio(sc, 4.75, 0.535, 0.14, 0.06):
    D.move_to_layout(sh, "01 표지 · 작도")


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def tracker(s, active, dark=False):
    on_c, off_c = (PAPER, ON_INK) if dark else (INK, MUT)
    items = []
    for i, (kind, name, col) in enumerate(SECS):
        st = S("semi", 8, on_c) if i == active else S("med", 8, off_c)
        items.append((kind, name, col, st, text_fit_w([P(name, st)])))
    total = sum(0.11 + 0.07 + it[4] for it in items) + 0.26 * 2
    x = CR - 0.72 - total
    for i, (kind, name, col, st, w) in enumerate(items):
        if i == active:
            glyph(s, kind, x, 0.435, 0.11, fill=col, center=True)
        else:
            glyph(s, kind, x, 0.435, 0.11, line=off_c, lw=0.75, center=True)
        text(s, x + 0.18, 0.39, w + 0.08, 0.2, P(name, st), wrap=False, check=False)
        x += 0.18 + w + 0.26


def kicker(s, sec, num, label, y=0.93, dark=False, x=ML):
    kind, _, col = SECS[sec]
    glyph(s, kind, x, y + 0.03, 0.12, fill=col, center=True)
    tc, mc = (PAPER, ON_INK) if dark else (INK, MUT)
    text(s, x + 0.2, y - 0.02, 6, 0.2, P([(num, S(B7, 9, tc)), ("   " + label, cap(7.5, mc))]), wrap=False, check=False)


def foot(s, src, x=ML, w=None, y=6.86, h=0.42, dark=False):
    w = w or span(9)
    c1, c2 = (PAPER, ON_INK) if dark else (INK, MUT)
    paras = []
    for ln in src.split("\n"):
        if ln.startswith("주:") or ln.startswith("출처:"):
            k, v = ln.split(":", 1)
            paras.append(P([(k + ":", S("semi", 7.5, c1)), (v, S("reg", 7.5, c2))], ls=1.2))
        else:
            paras.append(P(ln, S("reg", 7.5, c2), ls=1.2))
    text(s, x, y, w, h, paras)


def body(title, sec, num, label, src=None, notes=None, tw=None):
    s = D.slide("02 본문 · 페이퍼", notes)
    tp = TP(title, T_TITLE, 1.2)
    fill_tf(s.shapes.title.text_frame, tp)
    if tw:
        t_ = s.shapes.title
        t_.left, t_.top, t_.width, t_.height = E(ML), E(1.14), E(tw), E(0.9)
    _check_fit(tp, tw or span(9), 0.92, label="title")
    tracker(s, sec)
    kicker(s, sec, num, label)
    if src:
        foot(s, src)
    return s


def ink_title(s, title, w, y=1.14, h=1.3):
    tp = TP(title, S(HEAD, 26, PAPER, spc=-0.6), 1.2)
    text(s, ML, y, w, h, tp, name="title")


def divider_chrome(s, tc):
    text(s, ML, 0.39, 5.5, 0.2, P([(RUN_A, S("bold", 8, tc)), (RUN_B, S("med", 8, tc))]), wrap=False, check=False)
    D.field_box(s.shapes, CR - 0.5, 0.385, 0.5, 0.2, S(B7, 9, tc))


def page_list(s, rows, x, y, w, tc, rc, pitch=0.36):
    line(s, x, y, x + w, y, tc, 2.0)
    for k, (pg, label) in enumerate(rows):
        yy = y + k * pitch
        text(s, x, yy + 0.09, 0.5, 0.2, P(pg, S(B7, 9, tc)), wrap=False, check=False)
        text(s, x + 0.55, yy + 0.08, w - 0.55, 0.22, P(label, S("med", 10, tc)), wrap=False, check=False)
        line(s, x, yy + pitch, x + w, yy + pitch, rc, 0.75)


N0 = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 01 표지 — 작도된 3원소
# ════════════════════════════════════════════════════════════════════
s = D.slide("01 표지 · 작도", notes="[01 표지 · 작도] 제목·부제는 플레이스홀더입니다. 오른쪽 구성은 덱의 시그니처 모티프로, 원(파랑)·사각(빨강)·삼각(노랑)이 겹친 면을 남은 원색으로 칠한 자유형 도형(이름 overlap-face)과 0.75pt 작도선(중심 십자·바깥 원·45° 축)으로 이루어집니다. 큰 도형을 옮기면 겹침면을 지우고 build.py의 overlap()으로 다시 계산하세요.")
fill_tf(s.shapes.title.text_frame, TP("형태의\n문법", S(DISP, 112, INK, spc=-4), 0.95))
fill_tf(s.placeholders[1].text_frame, P("원방각 조형학교 개교 100주년 기념전\n전시 기획안 — 2026년 12월 이사회 심의용", S("med", 14, INK), ls=1.35))
text(s, ML, 4.42, 5.0, 0.3, P("THE GRAMMAR OF FORM", S(B7, 13, INK, spc=4.5)), wrap=False, check=False)
line(s, ML, 6.02, 5.55, 6.02, INK, 2.0)
meta = [("PERIOD", "2027.04.09 — 08.29\n123일 운영 · 월요일 휴관"), ("VENUE", "신관 전시동 1층\n1,800㎡ · 세 개의 방"),
        ("PREPARED BY", "전시기획팀\n2026.12.04 · v1.2")]
for i, (k, v) in enumerate(meta):
    xx = ML + i * 1.65
    text(s, xx, 6.14, 1.6, 0.18, P(k, cap(6.5, MUT)), wrap=False, check=False)
    text(s, xx, 6.34, 1.62, 0.5, P(v, S("reg", 8.5, INK), ls=1.3))
CXc, CYc, Rc = 10.35, 3.05, 3.2
circle(s, CXc, CYc, Rc, fill=BLU, name="motif-circle")
box(s, 6.2, 4.5, 3.0, 3.0, fill=RED, name="motif-square")
tri_up(s, 9.75, 7.5, 3.4, fill=YEL, name="motif-triangle")
Cc = circ_pts(CXc, CYc, Rc)
overlap(s, Cc, rect_pts(6.2, 4.5, 3.0, 3.0), YEL)
overlap(s, Cc, tri_pts(9.75, 7.5, 3.4), RED)
box(s, 6.2, 0.95, 0.5, 0.5, fill=INK, name="motif-module")
# 작도선
circle(s, CXc, CYc, Rc + 0.45, line=INK, lw=0.75, name="construction")
line(s, CXc - Rc - 0.75, CYc, W, CYc, INK, 0.75, name="construction")
line(s, CXc, 0, CXc, H, INK, 0.75, name="construction")
line(s, 5.9, H, W, H - (W - 5.9), INK, 2.0, name="axis-45")
text(s, CXc - Rc + 0.2, CYc - 0.24, 1.2, 0.18, P("R 3.20", cap(6.5, PAPER, B7, 1.2)), wrap=False, check=False)
text(s, CXc + 0.1, CYc + 0.06, 0.8, 0.18, P("Ø 6.40", cap(6.5, PAPER, B7, 1.2)), wrap=False, check=False)
text(s, 6.85, 7.08, 0.8, 0.18, P("45°", cap(7, PAPER, B7, 1.0)), wrap=False, check=False)
text(s, 6.82, 1.08, 1.6, 0.18, P("M = 0.50", cap(6.5, INK, B7, 1.2)), wrap=False, check=False)
text(s, 10.08, 7.16, 1.0, 0.18, P("60°", cap(7, INK, B7, 1.0)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = body("세 도형을 따라 세 장으로 읽는다", 0, "0", "CONTENTS",
         notes="[02 본문 · 페이퍼 — 목차] 장마다 기본형 하나(원·삼각·사각)와 그 원색을 배정합니다. 장 이름·한 줄 요약·포함 쪽을 바꾸고, 도형 기호는 그대로 둡니다. 쪽 번호는 실제 슬라이드 번호와 맞추세요.")
text(s, ML, 2.42, span(4), 1.6, P("이 기획안은 전시의 세 방과 같은 문법으로 짜였다. 원의 장에서 왜 지금인지를, 삼각의 장에서 무엇을 보여 줄지를, 사각의 장에서 언제·얼마로 할지를 정한다.", S("reg", 11, INK), ls=1.5))
line(s, ML, 4.55, ML + span(4), 4.55, INK, 2.0)
text(s, ML, 4.66, span(4), 0.2, P("이사회 결정 요청  ·  2026.12.18", klab(7.5, MUT)), wrap=False, check=False)
asks = [("24억 원", "총예산 — 절반은 학교 밖 재원"), ("8만 6천 명", "관람객 목표 — 123일 운영"), ("2027.04.09", "개막 — 승인 후 16주")]
for k, (big, small) in enumerate(asks):
    yy = 4.95 + k * 0.5
    text(s, ML, yy, 1.75, 0.34, P(big, S(B7, 15, INK, spc=-0.3)), wrap=False, check=False)
    text(s, ML + 1.8, yy + 0.07, span(4) - 1.8, 0.24, P(small, S("reg", 9.5, MUT)), wrap=False, check=False)
    line(s, ML, yy + 0.44, ML + span(4), yy + 0.44, RULE, 0.75)
toc = [("c", BLU, "01", "기획", "WHY NOW", "100년 된 학교가 왜 지금 기본형으로 돌아가는가",
        [("05", "학생 38명에서 640명으로"), ("06", "커리큘럼 바퀴"), ("07", "역대 기념전과 목표"), ("08", "관람객 구성")]),
       ("t", YEL, "02", "전시", "WHAT WE SHOW", "세 방, 120점, 75분의 동선",
        [("10", "평면과 동선"), ("11", "대표작 5점"), ("12", "동문의 말"), ("13", "색-형 설문"), ("14", "전시실 사양")]),
       ("s", RED, "03", "운영", "WHEN & HOW MUCH", "10개월 일정과 24억 원 예산",
        [("16", "준비 일정"), ("17", "주별 관람객"), ("18", "목표 8만 6천 명"), ("19", "예산 24억 원"), ("20", "교육 프로그램")])]
X0 = cx(5)
RW = CR - X0
line(s, X0, 2.3, CR, 2.3, INK, 2.0)
for k, (kind, col, no, name, eng, one, pages) in enumerate(toc):
    y = 2.3 + k * 1.46
    glyph(s, kind, X0, y + 0.26, 0.92, fill=col)
    text(s, X0 + 1.18, y + 0.14, 1.0, 0.62, P(no, S(DISP, 34, INK, spc=-1)), wrap=False, check=False)
    text(s, X0 + 2.15, y + 0.2, 2.2, 0.5, P(name, S("black", 26, INK, spc=-0.8)), wrap=False, check=False)
    text(s, X0 + 2.17, y + 0.72, 2.3, 0.18, P(eng, cap(6.5, MUT)), wrap=False, check=False)
    text(s, X0 + 2.17, y + 0.94, 2.45, 0.42, P(one, S("reg", 9, INK), ls=1.3))
    px = X0 + 4.75
    for j, (pg, lab) in enumerate(pages):
        text(s, px, y + 0.16 + j * 0.235, 0.35, 0.2, P(pg, S(B7, 8.5, INK)), wrap=False, check=False)
        text(s, px + 0.38, y + 0.155 + j * 0.235, RW - 4.75 - 0.38, 0.2, P(lab, S("reg", 8.5, INK)), wrap=False, check=False)
    line(s, X0, y + 1.46, CR, y + 1.46, INK, 0.75 if k < 2 else 2.0)

# ════════════════════════════════════════════════════════════════════
# 03 한 문장 — 리버스
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[05 임팩트 · 잉크 — 한 문장 리버스] 문장 가운데 단어를 기본형 도형으로 바꿔 쓰는 원형입니다. 도형 높이는 글자 크기의 1.2배 안팎, 밑변을 글자 기준선에 맞춥니다. 아래 근거 3칸은 숫자 + 출처 쪽 번호로 씁니다.")
kicker(s, 0, "0", "PREMISE", dark=True)
ST_BIG = S("black", 76, PAPER, spc=-3)
text(s, ML - 0.04, 1.3, 9, 1.3, P("모든 건물은", ST_BIG, ls=1.0), wrap=False, check=False)
BASE = 2.9 + 0.952 * 76 / 72 + 0.02
gs = 1.22
circle(s, ML + gs / 2, BASE - gs / 2, gs / 2, fill=BLU, name="rebus-circle")
tri_up(s, ML + gs + 0.22, BASE, gs * 1.155, fill=YEL, name="rebus-triangle")
box(s, ML + gs * 2.155 + 0.44, BASE - gs, gs, gs, fill=RED, name="rebus-square")
text(s, ML + gs * 3.155 + 0.62, 2.9, 4, 1.3, P("에서", ST_BIG, ls=1.0), wrap=False, check=False)
text(s, ML - 0.04, 4.28, 9, 1.3, P("시작한다.", ST_BIG, ls=1.0), wrap=False, check=False)
line(s, ML, 5.78, CR, 5.78, INK_L, 0.75)
ev = [("1927", "첫 학기 기초조형 과제는 원·삼각·사각, 세 도형뿐이었다."),
      ("62%", "2026년 오픈하우스 응답자 1,240명 중 삼각형에 노랑을 고른 비율 (p.13)"),
      ("120점", "출품작 전부를 세 도형의 방에 나눠 건다 (p.14)")]
for i, (big, small) in enumerate(ev):
    xx = cx(i * 4)
    text(s, xx, 5.92, span(4), 0.45, P(big, S(B7, 22, PAPER, spc=-0.5)), wrap=False, check=False)
    text(s, xx, 6.42, span(3) + 0.3, 0.42, P(small, S("reg", 9, ON_INK), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 04 간지 01 — 원
# ════════════════════════════════════════════════════════════════════
s = D.slide("03 간지 · 색면", notes="[03 간지 · 색면 — 원] 장 색(파랑)을 배경 전면에, 장의 기본형(원)을 페이퍼로 크게 올려 오른쪽·아래로 잘리게 둡니다. 원 위 0.75pt 작도선(지름·중심선)과 반지름 라벨은 원과 함께 움직이세요. 왼쪽 쪽 목록은 이 장에 들어 있는 슬라이드 번호입니다.")
divider_chrome(s, PAPER)
DCX, DCY, DR = 9.55, 4.95, 4.4
circle(s, DCX, DCY, DR, fill=PAPER, name="giant-circle")
line(s, DCX - DR, DCY, W, DCY, BLU, 0.75, name="construction")
line(s, DCX, DCY - DR, DCX, H, BLU, 0.75, name="construction")
circle(s, DCX, DCY, 0.07, fill=BLU)
text(s, DCX + 0.18, DCY - 0.26, 1.4, 0.18, P("R 4.40", cap(7, BLU, B7, 1.2)), wrap=False, check=False)
text(s, DCX - DR + 0.25, DCY - 0.26, 1.6, 0.18, P("Ø 8.80", cap(7, BLU, B7, 1.2)), wrap=False, check=False)
text(s, 6.6, 1.2, 5.0, 3.2, P("01", S(DISP, 250, BLU, spc=-12), ls=1.0), wrap=False, check=False, name="giant-number")
text(s, ML, 1.0, 4, 0.2, P("PART 01 / 03", cap(8, PAPER, B7, 2.0)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("기획", S(DISP, 84, PAPER, spc=-2.5), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("100주년 전시는 회고전이 아니다. 학교가 처음 가르친 세 도형으로 오늘의 관객에게 다시 말을 건다.", S("reg", 13, PAPER), ls=1.45))
text(s, ML, 2.88, 4.2, 0.2, P("PLANNING  —  WHY NOW", cap(8, PAPER, CAPF, 2.0)), wrap=False, check=False)
page_list(s, [("05", "학생 38명에서 640명으로"), ("06", "커리큘럼 바퀴"), ("07", "역대 기념전과 목표"), ("08", "관람객 구성")],
          ML, 4.85, 4.1, PAPER, PAPER)

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 — 도형으로 쓴 100
# ════════════════════════════════════════════════════════════════════
s = D.slide("04 빈 화면 · 페이퍼", notes="[04 빈 화면 — 도형 숫자] 숫자 100을 막대(1)와 두 링(0)으로 조립한 쇼피스입니다. 링 구멍 안의 수치는 텍스트 상자이므로 값만 바꾸세요. 다른 숫자에 쓰려면 막대 = 1, 링 = 0, 반원·사각 조합으로 자릿수를 만들고 높이를 같게 맞춥니다.")
tracker(s, 0)
kicker(s, 0, "1.1", "CENTENNIAL")
text(s, ML, 1.14, span(8), 0.95, TP("1927년 3월, 학생 38명으로 문을 연 학교가\n100번째 봄을 맞는다", T_TITLE, 1.2), name="title")
text(s, cx(9), 1.2, span(3), 0.6, [P("개교기념일  2027.03.07", S("med", 8.5, INK), a="r"),
                                   P("전시 개막  2027.04.09", S("med", 8.5, MUT), a="r", sb=2)], check=False)
Y0, DD, TH = 2.2, 5.3, 1.08
box(s, ML, Y0, TH, DD, fill=RED, name="numeral-1")
R1X, R2X = ML + TH + 0.4 + DD / 2, ML + TH + 0.4 + DD + 0.35 + DD / 2
RY = Y0 + DD / 2
ring(s, R1X, RY, DD / 2, TH, BLU, name="numeral-0")
ring(s, R2X, RY, DD / 2, TH, YEL, name="numeral-0")
for (rx, big, unit, lab) in ((R1X, "38→640", "명", "재학생  ·  1927 → 2026"), (R2X, "12,400", "명", "누적 졸업생  ·  2026.02")):
    text(s, rx - 1.5, RY - 0.42, 3.0, 0.6, P([(big, S(B7, 34, INK, spc=-1)), (unit, S("bold", 13, INK))], a="c"), wrap=False, check=False)
    text(s, rx - 1.5, RY + 0.22, 3.0, 0.2, P(lab, klab(8, MUT), a="c"), wrap=False, check=False)
    cross(s, rx, RY - 0.72, 0.09, INK, 0.75)
text(s, ML + TH + 0.2 - 0.7, Y0 + 0.75 - 0.1, 1.4, 0.2, P("SINCE 1927", cap(7, INK, B7, 1.6), a="c"), wrap=False, check=False, rot=270)

# ════════════════════════════════════════════════════════════════════
# 06 커리큘럼 바퀴 — 동심원 계층
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[05 임팩트 · 잉크 — 동심원 계층] 바깥에서 안으로 들어가는 과정을 링으로 그립니다. 바깥 링(DONUT)·가운데 조각(BLOCK_ARC 6개, 노랑·파랑 교대)·중심 원(빨강, 핵심)으로, 조각 수를 바꾸면 360을 조각 수로 나눠 각도를 다시 지정하세요. 왼쪽 단 수치의 합은 재학생 수와 맞아야 합니다.")
tracker(s, 0, dark=True)
kicker(s, 0, "1.2", "CURRICULUM", dark=True)
ink_title(s, "6개월 기초과정을 거쳐야 공방에 들고,\n공방을 거쳐야 건축에 닿는다", span(6), h=1.35)
tiers = [("160", "기초과정  ·  6개월", "전원 필수. 색·형·재료의 기초를 같은 과제로 배운다.", "ring"),
         ("324", "공방 과정  ·  2년", "나무·금속·흙·유리·직물·색, 6개 공방에 54명씩.", "seg"),
         ("156", "건축 과정  ·  1.5년", "통합 설계와 현장 실습. 졸업 작품은 실제 건물 1채.", "core")]
line(s, ML, 2.88, ML + span(6), 2.88, PAPER, 2.0)
for k, (num, head, desc, kind) in enumerate(tiers):
    y = 2.88 + k * 1.0
    if kind == "ring":
        ring(s, ML + 0.17, y + 0.5, 0.17, 0.06, PAPER)
    elif kind == "seg":
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 270, 330, YEL)
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 330, 30, BLU)
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 30, 90, YEL)
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 90, 150, BLU)
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 150, 210, YEL)
        sector(s, ML + 0.17, y + 0.5, 0.17, 0.08, 210, 270, BLU)
    else:
        circle(s, ML + 0.17, y + 0.5, 0.12, fill=RED)
    text(s, ML + 0.52, y + 0.16, 1.6, 0.66, P([(num, S(DISP, 36, PAPER, spc=-1)), ("명", S("bold", 13, PAPER))]), wrap=False, check=False)
    text(s, ML + 2.15, y + 0.2, span(6) - 2.15, 0.26, P(head, S("bold", 12, PAPER)), wrap=False, check=False)
    text(s, ML + 2.15, y + 0.5, span(6) - 2.15, 0.42, P(desc, S("reg", 9.5, ON_INK), ls=1.35))
    line(s, ML, y + 1.0, ML + span(6), y + 1.0, INK_L, 0.75)
text(s, ML, 5.98, span(6), 0.24, P([("640", S(B7, 13, PAPER)), ("명  재학생  ·  2026년 4월 1일 기준", S("med", 9, ON_INK))]), wrap=False, check=False)
WX, WY = 9.65, 4.15
for a in range(0, 360, 30):
    r1, r2 = 2.98, 3.18 if a % 60 == 30 else 3.08
    t = math.radians(a - 90)
    line(s, WX + r1 * math.cos(t), WY + r1 * math.sin(t), WX + r2 * math.cos(t), WY + r2 * math.sin(t), ON_INK, 0.75)
ring(s, WX, WY, 2.9, 0.62, PAPER, name="ring-foundation")
text(s, WX - 1.0, WY - 2.9 + 0.2, 2.0, 0.22, P("기초과정  ·  6개월", S("bold", 10, INK), a="c"), wrap=False, check=False)
text(s, WX - 1.2, WY + 2.9 - 0.42, 2.4, 0.2, P("FOUNDATION  ·  6 MONTHS", cap(6.5, INK, B7, 1.6), a="c"), wrap=False, check=False)
shops = ["나무", "금속", "흙", "유리", "직물", "색"]
RO, RT_ = 2.18, 0.98
for i, nm in enumerate(shops):
    a0 = -90 + 60 * i + 1.2
    a1 = -90 + 60 * (i + 1) - 1.2
    col = YEL if i % 2 == 0 else BLU
    sector(s, WX, WY, RO, RT_, a0, a1, col, name="workshop-segment")
    mid = math.radians(-90 + 60 * i + 30)
    rm = RO - RT_ / 2
    text(s, WX + rm * math.cos(mid) - 0.5, WY + rm * math.sin(mid) - 0.17, 1.0, 0.3,
         P(nm, S("black", 14, INK if col == YEL else PAPER), a="c"), wrap=False, check=False)
circle(s, WX, WY, 1.1, fill=RED, name="core-architecture")
text(s, WX - 0.8, WY - 0.3, 1.6, 0.4, P("건축", S("black", 20, PAPER), a="c"), wrap=False, check=False)
text(s, WX - 0.8, WY + 0.1, 1.6, 0.2, P("1.5년 · 156명", S("med", 8, PAPER), a="c"), wrap=False, check=False)
text(s, CR - 1.5, 1.32, 1.5, 0.4, [P("공방 6개", S("bold", 9, PAPER), a="r"), P("각 54명 · 2년", S("reg", 8, ON_INK), a="r")], check=False)
foot(s, "주: 인원은 2026년 4월 1일 재적 기준. 공방 과정은 2학년 진급 시 공방 1개를 고른다.\n출처: 원방각 조형학교 학사지원팀", dark=True)

# ════════════════════════════════════════════════════════════════════
# 07 역대 기념전 — 세로 막대 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = body("목표 8만 6천 명은 하루 관람객을\n90주년보다 5%만 늘리면 닿는다", 0, "1.3", "BENCHMARK",
         src="주: 관람객은 유·무료 합계. 2027년은 목표치. 일평균 = 관람객 ÷ 운영일\n출처: 원방각 조형학교 기념사업 백서(1997·2007·2017), 전시기획팀 추정",
         notes="[02 본문 — 막대 차트 8 + 사이드바 4] 막대는 네이티브 차트(우클릭 > 데이터 편집). 막대는 직각 사각형 그 자체이고 폭:간격 = 3:2, 목표 막대 1개만 빨강입니다. 막대 사이 배수(▲×1.9)와 아래 운영일 막대(파랑, 길이 ∝ 일수)는 도형이므로 값을 바꾸면 함께 고치세요.")
hist = [("1997", "70주년", 9800, 24), ("2007", "80주년", 18400, 40), ("2017", "90주년", 41200, 62), ("2027", "100주년 목표", 86000, 123)]
cd = CategoryChartData()
cd.categories = [f"{y} · {n}" for y, n, _, _ in hist]
cd.add_series("관람객(명)", [v for _, _, v, _ in hist], number_format='#,##0')
CX, CY, CWd, CH = ML, 2.2, span(8), 3.55
PL = (0.01, 0.13, 0.98, 0.77)
VMAX = 96000
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 9.5, INK, face=NUMM, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, INK, 9.5, line=INK, lw=2.0, face=NUMM)
pl = ch.plots[0]
pl.gap_width = 67
ser = pl.series[0]
fill_of(ser.format, INK)
fill_of(ser.points[3].format, RED)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '#,##0', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb = Pt(15), rgb(INK)
dl.font.name = "Poppins SemiBold"
pdl = ser.points[3].data_label
pdl.font.size, pdl.font.color.rgb = Pt(15), rgb(RED)
pdl.font.name = "Poppins SemiBold"
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch, ea="Pretendard", latin="Poppins Medium")
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 4, 67, VMAX)
for i, mult in enumerate(("×1.9", "×2.2", "×2.1")):
    xm = (cc(i) + cc(i + 1)) / 2
    ym = (vy(hist[i][2]) + vy(hist[i + 1][2])) / 2 - 0.45
    tri_c(s, xm - 0.28, ym + 0.12, 0.13, "up", fill=BLU)
    text(s, xm - 0.18, ym, 0.7, 0.24, P(mult, S(B7, 11, BLU)), wrap=False, check=False)
# 운영일 막대 — 막대 = 기간
DY = 5.9
text(s, ML, DY - 0.02, 1.2, 0.18, P("운영일", klab(7, MUT)), wrap=False, check=False)
for i, (yy, nm, v, days) in enumerate(hist):
    x0 = cc(i) - bw_ / 2
    L = (CWd / 4 - 0.12) * days / 123
    box(s, x0, DY + 0.2, L, 0.13, fill=BLU)
    text(s, x0, DY + 0.38, 1.8, 0.2, P([(f"{days}일", S(B7, 9, INK)), (f"   하루 {v / days:,.0f}명", S("reg", 8.5, MUT))]), wrap=False, check=False)
SX = cx(9)
SW = CR - SX
text(s, SX, 2.25, SW, 0.18, P("일평균 관람객 목표", klab(7.5, MUT)), wrap=False, check=False)
line(s, SX, 2.5, CR, 2.5, INK, 2.0)
text(s, SX - 0.04, 2.55, SW, 1.0, P([("699", S(DISP, 60, INK, spc=-2)), ("명", S("bold", 16, INK))]), wrap=False, check=False)
text(s, SX, 3.6, SW, 0.26, P([("90주년 665명 → ", S("semi", 11, INK)), ("+5%", S(B7, 11, RED))]), wrap=False, check=False)
line(s, SX, 4.02, CR, 4.02, INK, 0.75)
text(s, SX, 4.14, SW, 1.05, P("늘어나는 44,800명 중 90%는 운영일이 62일에서 123일로 늘어난 몫이다. 하루 관람객은 거의 그대로다.", T_BODY, ls=1.45))
line(s, SX, 5.3, CR, 5.3, INK, 0.75)
tri_c(s, SX + 0.08, 5.52, 0.15, "up", fill=BLU)
text(s, SX + 0.24, 5.4, SW - 0.24, 0.62, P("10년 단위 성장률 ×2.1은 지난 두 번(×1.9, ×2.2)과 같은 수준이다.", T_BODYM, ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 08 관람객 구성 — 비례 원 (원 = 비중)
# ════════════════════════════════════════════════════════════════════
s = body("관람객 8만 6천 명 중 2만 2천 명은 학교 단체로 온다 —\n교사 연수가 관문이다", 0, "1.4", "AUDIENCE",
         src="주: 원의 면적 = 관람객 수. 유료 = 일반 중 38,000명 + 전문가 12,000명. 학생 단체·어린이·회원은 무료\n출처: 전시기획팀 관람객 추정 모델(90주년 실적 × 운영일 보정)",
         notes="[02 본문 — 비례 원] 원 면적이 값에 비례합니다(지름 = 기준 지름 × √(값/최댓값)). 원은 크기순으로 2pt 기준선 위에 밑변을 맞춰 세우고, 메시지가 걸린 원 1개만 빨강입니다. 값을 바꾸면 지름을 다시 계산해 원과 라벨을 함께 옮기세요.", tw=span(8))
aud = [("가족·어린이", 8000, INK, PAPER), ("디자인·건축 전문가", 12000, YEL, INK), ("학생·교사 단체", 22000, RED, PAPER), ("일반 관람", 44000, BLU, PAPER)]
TOT = sum(a[1] for a in aud)
DMAX = 4.05
ds = [DMAX * math.sqrt(a[1] / 44000) for a in aud]
gap = (CW - sum(ds)) / 3
BL = 6.02
x = ML
for (nm, v, col, tc), d in zip(aud, ds):
    circle(s, x + d / 2, BL - d / 2, d / 2, fill=col, name="proportion-circle")
    pct = round(v / TOT * 100)
    sz = max(15, min(50, d * 12))
    text(s, x, BL - d / 2 - sz / 144 - 0.06, d, sz / 72 + 0.1, P(f"{pct}%", S(DISP, sz, tc, spc=-1), a="c"), wrap=False, check=False)
    text(s, x - 0.2, BL + 0.1, d + 0.4, 0.3, P(f"{v:,}명", S(B7, 13, RED if col == RED else INK), a="c"), wrap=False, check=False)
    text(s, x - 0.3, BL + 0.42, d + 0.6, 0.2, P(nm, S("med", 9, MUT), a="c"), wrap=False, check=False)
    x += d + gap
line(s, ML, BL, CR, BL, INK, 2.0)
text(s, ML, 2.3, 4.3, 0.2, P("유료 관람객", klab(7.5, MUT)), wrap=False, check=False)
text(s, ML - 0.03, 2.48, 4.3, 0.7, P([("50,000", S(DISP, 34, INK, spc=-1)), ("명  · 58%", S("bold", 12, INK))]), wrap=False, check=False)
text(s, ML, 3.16, 4.0, 0.62, P("자체 수입 4.0억 원의 근거다. 단체 2만 2천 명은 무료지만, 교사 연수(p.20)가 단체 예약의 문을 연다.", T_BODYM, ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 09 간지 02 — 삼각
# ════════════════════════════════════════════════════════════════════
s = D.slide("03 간지 · 색면", notes="[03 간지 · 색면 — 삼각] 배경을 장 색(노랑)으로 바꾸고 잉크 정삼각형을 크게 올립니다. 노랑 0.75pt 작도선은 내접원과 높이선입니다. 노랑 배경에서는 글자를 잉크로 바꿉니다(플레이스홀더 기본색은 페이퍼).")
bg(s, YEL)
divider_chrome(s, INK)
TS = 9.0
TH_ = TS * SQ3 / 2
TX0, TB = 4.75, 7.6
tri_up(s, TX0, TB, TS, fill=INK, name="giant-triangle")
ir = TS / (2 * SQ3)
circle(s, TX0 + TS / 2, TB - ir, ir, line=YEL, lw=0.75, name="construction")
line(s, TX0 + TS / 2, TB - TH_, TX0 + TS / 2, TB, YEL, 0.75, name="construction")
line(s, TX0, TB, TX0 + TS * 0.75, TB - TH_ / 2, YEL, 0.75, name="construction")
text(s, TX0 + TS / 2 + 0.12, TB - ir - 0.26, 1.2, 0.18, P("r 2.60", cap(7, YEL, B7, 1.2)), wrap=False, check=False)
text(s, TX0 + 1.05, TB - 0.5, 0.8, 0.18, P("60°", cap(7, YEL, B7, 1.0)), wrap=False, check=False)
text(s, TX0 + TS / 2 - 2.6, TB - ir - 2.12, 5.2, 3.0, P("02", S(DISP, 220, YEL, spc=-10), a="c", ls=1.0), wrap=False, check=False, name="giant-number")
text(s, ML, 1.0, 4, 0.2, P("PART 02 / 03", cap(8, INK, B7, 2.0)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("전시", S(DISP, 84, INK, spc=-2.5), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("세 도형마다 방이 하나다. 120점을 원·삼각·사각의 방에 나눠 걸고, 관람객은 75분 동안 세 방을 차례로 지난다.", S("reg", 13, INK), ls=1.45))
text(s, ML, 2.88, 4.2, 0.2, P("EXHIBITION  —  WHAT WE SHOW", cap(8, INK, CAPF, 2.0)), wrap=False, check=False)
page_list(s, [("10", "평면과 동선"), ("11", "대표작 5점"), ("12", "동문의 말"), ("13", "색-형 설문"), ("14", "전시실 사양")],
          ML, 4.75, 3.9, INK, INK, pitch=0.34)

# ════════════════════════════════════════════════════════════════════
# 10 평면도와 동선
# ════════════════════════════════════════════════════════════════════
s = body("관람객은 원에서 들어와 삼각을 지나\n사각에서 나간다 — 평균 75분", 1, "2.1", "FLOOR PLAN & ROUTE",
         src="주: 1층 평면 개략, 기둥 간격 7.5 × 6.0m. 체류 시간은 90주년 관람 동선 조사(n=320)를 면적·작품 수로 보정\n출처: 전시기획팀, 신관 전시동 준공 도면(2025)",
         notes="[02 본문 — 평면도 + 동선] 방 자체를 기본형으로 그립니다(원 = 파랑, 삼각 = 노랑, 사각 = 빨강). 동선은 2pt 잉크 직선(0·90°)과 정삼각형 화살촉, 정류 지점은 정사각 번호입니다. 아래 띠는 구간별 체류 시간 막대로, 합계가 제목의 75분과 같아야 합니다.")
K = 0.14
PX0, PY0 = 1.45, 2.52
BWm, BHm = 75, 24
X = lambda m: PX0 + m * K
Y = lambda m: PY0 + m * K
box(s, X(0), Y(0), BWm * K, BHm * K, fill=WHITE, line=INK, lw=2.0, name="building")
for i in range(1, 10):
    line(s, X(i * 7.5), Y(0), X(i * 7.5), Y(BHm), RULE, 0.5)
for j in range(1, 4):
    line(s, X(0), Y(j * 6), X(BWm), Y(j * 6), RULE, 0.5)
for i in range(11):
    text(s, X(i * 7.5) - 0.1, PY0 - 0.2, 0.2, 0.16, P("ABCDEFGHIJK"[i], S(B7, 7, MUT), a="c"), wrap=False, check=False)
for j in range(5):
    text(s, PX0 - 0.25, Y(j * 6) - 0.08, 0.18, 0.16, P(str(j + 1), S(B7, 7, MUT), a="r"), wrap=False, check=False)
text(s, cx(9), PY0 - 0.42, span(3), 0.16, P("1F  ·  75.0 × 24.0 m  =  1,800㎡", cap(6.5, MUT, B7, 1.2), a="r"), wrap=False, check=False)
circle(s, X(14), Y(12), 10 * K, fill=BLU, name="room-circle")
tri_up(s, X(28.5), Y(21.5), 22 * K, fill=YEL, name="room-triangle")
box(s, X(54), Y(2.5), 19 * K, 19 * K, fill=RED, name="room-square")
rooms_lbl = [(14, 7.2, "원의 방", "교육 · 36점 · 314㎡", PAPER), (39.5, 11.8, "삼각의 방", "구조 · 34점 · 210㎡", INK),
             (63.5, 7.2, "사각의 방", "생활 · 50점 · 361㎡", PAPER)]
for mx, my, nm, sub, tc in rooms_lbl:
    text(s, X(mx) - 1.0, Y(my) - 0.02, 2.0, 0.28, P(nm, S("black", 13, tc), a="c"), wrap=False, check=False)
    text(s, X(mx) - 1.0, Y(my) + 0.27, 2.0, 0.18, P(sub, S("med", 7.5, tc), a="c"), wrap=False, check=False)
text(s, X(28), Y(22.2), 4.0, 0.2, P("로비 · 아카이브 · 워크숍  915㎡", S("med", 7.5, MUT)), wrap=False, check=False)
RY_ = 17
route = [((14, 24.6), (14, RY_)), ((14, RY_), (63.5, RY_)), ((63.5, RY_), (63.5, 24.6))]
for (a, b) in route:
    line(s, X(a[0]), Y(a[1]), X(b[0]), Y(b[1]), INK, 2.0, name="route")
for (mx, my, d) in ((14, 20.7, "up"), (26.3, RY_, "right"), (52.2, RY_, "right"), (63.5, 22.6, "down")):
    tri_c(s, X(mx), Y(my), 0.16, d, fill=INK)
for no, (mx, my) in enumerate(((14, 24.0), (14, RY_), (39.5, RY_), (63.5, RY_), (63.5, 24.0)), 1):
    box(s, X(mx) - 0.12, Y(my) - 0.12, 0.24, 0.24, fill=INK, paras=P(str(no), S(B7, 9, PAPER), a="c"), inset=0, inset_tb=0, check=False)
text(s, X(14) + 0.2, Y(24) + 0.04, 1.2, 0.2, P("입구", S("bold", 8.5, INK)), wrap=False, check=False)
text(s, X(63.5) + 0.2, Y(24) + 0.04, 1.4, 0.2, P("출구 · 숍", S("bold", 8.5, INK)), wrap=False, check=False)
# 체류 시간 띠
SY = 6.2
text(s, ML, SY - 0.02, 1.6, 0.2, P([("75", S(B7, 13, INK)), ("분  평균 체류", S("med", 8.5, INK))]), wrap=False, check=False)
seg = [("로비", 5, None), ("원의 방", 20, BLU), ("삼각의 방", 15, YEL), ("사각의 방", 25, RED), ("워크숍·숍", 10, INK)]
sx0, sw = 2.5, CR - 2.5
xx = sx0
for nm, mins, col in seg:
    L = sw * mins / 75
    if col:
        box(s, xx, SY + 0.02, L - 0.03, 0.16, fill=col)
    else:
        box(s, xx, SY + 0.02, L - 0.03, 0.16, line=INK, lw=1.0)
    text(s, xx, SY + 0.22, L, 0.18, P([(f"{mins}분 ", S(B7, 8, INK)), (nm, S("reg", 7.5, MUT))]), wrap=False, check=False)
    xx += L

# ════════════════════════════════════════════════════════════════════
# 11 대표작 5점 — 컬렉션 그리드
# ════════════════════════════════════════════════════════════════════
s = body("대표작 5점은 모두 학생 과제에서 출발했다", 1, "2.2", "KEY WORKS",
         notes="[02 본문 — 컬렉션 그리드] 큰 칸 1 + 작은 칸 4의 비대칭 그리드입니다. 각 칸의 흰 면은 이미지 자리이며, 지금은 작품을 기본형으로 추상화한 도형 그림이 들어 있습니다. 사진으로 바꿀 때는 칸 크기에 맞춰 자르고, 캡션 두 줄(번호·작품명 / 연도·재료·출처·전시실)은 유지하세요.")
GY = 2.22
BIGW, BIGH = span(5), 3.42
SX0 = cx(5)
SWt = (CR - SX0 - 0.2) / 2
SHt = 1.4
works = [
    ("01", "삼각 지붕 실험주택 모형", "1934 · 나무·석고 · 건축과 3학년 과제 · ▲ 삼각의 방", (ML, GY, BIGW, BIGH)),
    ("02", "원형 탁상등", "1929 · 금속·유리 · 금속 공방 · ■ 사각의 방", (SX0, GY, SWt, SHt)),
    ("03", "모듈 의자 M-3", "1931 · 강관·합판 · 나무 공방 · ■ 사각의 방", (SX0 + SWt + 0.2, GY, SWt, SHt)),
    ("04", "색채 교본 12색표", "1928 · 과슈·종이 · 기초과정 · ● 원의 방", (SX0, GY + 2.02, SWt, SHt)),
    ("05", "원형 극장 계획안", "1936 · 잉크·종이 · 건축과 졸업 설계 · ▲ 삼각의 방", (SX0 + SWt + 0.2, GY + 2.02, SWt, SHt)),
]
for no, nm, sub, (x0, y0, w0, h0) in works:
    box(s, x0, y0, w0, h0, fill=WHITE, name="image-slot")
    text(s, x0 + 0.12, y0 + 0.1, 1.0, 0.16, P(f"No.{no}", cap(6.5, MUT, B7, 1.2)), wrap=False, check=False)
    text(s, x0, y0 + h0 + 0.08, w0, 0.24, P([(no + "  ", S(B7, 10, INK)), (nm, S("bold", 10.5, INK))]), wrap=False, check=False)
    text(s, x0, y0 + h0 + 0.33, w0, 0.2, P(sub, S("reg", 8, MUT)), wrap=False, check=False)
# 01 — 삼각 지붕 실험주택: 사각 몸체 + 삼각 지붕(처마 겹침 = 파랑) + 해
x0, y0 = ML, GY
gl = y0 + 3.05
line(s, x0 + 0.35, gl, x0 + BIGW - 0.35, gl, INK, 2.0)
hx, hs = x0 + 1.15, 1.45
box(s, hx, gl - hs, hs, hs, fill=RED)
rs = 1.95
rx = hx + hs / 2 - rs / 2
tri_up(s, rx, gl - hs + 0.32, rs, fill=YEL)
overlap(s, rect_pts(hx, gl - hs, hs, hs), tri_pts(rx, gl - hs + 0.32, rs), BLU)
box(s, hx + hs * 0.58, gl - 0.62, 0.32, 0.62, fill=INK)
circle(s, x0 + 3.75, y0 + 0.95, 0.42, fill=BLU)
box(s, x0 + 3.15, gl - 0.9, 0.9, 0.9, line=INK, lw=1.0)
text(s, x0 + 3.15, gl - 1.12, 1.4, 0.16, P("1 : 50", cap(6.5, INK, B7, 1.2)), wrap=False, check=False)
# 02 — 원형 탁상등
x0, y0 = SX0, GY
lx = x0 + SWt / 2
circle(s, lx, y0 + 0.45, 0.3, fill=BLU)
box(s, lx - 0.03, y0 + 0.75, 0.06, 0.38, fill=INK)
tri_up(s, lx - 0.28, y0 + 1.25, 0.56, fill=YEL)
line(s, x0 + 0.5, y0 + 1.25, x0 + SWt - 0.5, y0 + 1.25, INK, 1.0)
# 03 — 모듈 의자 M-3 (0.2in 모듈 격자 위)
x0, y0 = SX0 + SWt + 0.2, GY
mx0 = x0 + SWt / 2 - 0.6
for k in range(7):
    line(s, mx0 + k * 0.2, y0 + 0.2, mx0 + k * 0.2, y0 + 1.2, RULE, 0.5)
for k in range(6):
    line(s, mx0, y0 + 0.2 + k * 0.2, mx0 + 1.2, y0 + 0.2 + k * 0.2, RULE, 0.5)
box(s, mx0 + 0.2, y0 + 0.2, 0.12, 0.8, fill=INK)
box(s, mx0 + 0.2, y0 + 0.8, 0.8, 0.12, fill=RED)
box(s, mx0 + 0.2, y0 + 0.92, 0.06, 0.28, fill=INK)
box(s, mx0 + 0.94, y0 + 0.92, 0.06, 0.28, fill=INK)
# 04 — 색채 교본 12색표 (4×3)
x0, y0 = SX0, GY + 2.02
cols = [RED, YEL, BLU, INK, YEL, BLU, INK, RED, BLU, INK, RED, YEL]
gx0 = x0 + SWt / 2 - 0.98
for k, c_ in enumerate(cols):
    box(s, gx0 + (k % 4) * 0.5, y0 + 0.22 + (k // 4) * 0.34, 0.46, 0.3, fill=c_)
# 05 — 원형 극장 계획안: 반원 단 + 무대
x0, y0 = SX0 + SWt + 0.2, GY + 2.02
tx_, ty_ = x0 + SWt / 2, y0 + 1.22
for k, (rr, col) in enumerate(((0.95, BLU), (0.72, INK), (0.5, BLU))):
    sector(s, tx_, ty_, rr, 0.18, 180, 360, col)
box(s, tx_ - 0.22, ty_ - 0.3, 0.44, 0.3, fill=RED)
tri_up(s, tx_ - 0.13, ty_ - 0.3, 0.26, fill=YEL)
line(s, x0 + 0.5, ty_, x0 + SWt - 0.5, ty_, INK, 1.0)

# ════════════════════════════════════════════════════════════════════
# 12 풀쿼트 — 동문의 말
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[05 임팩트 · 잉크 — 풀쿼트] 왼쪽 거대 삼각형(90° 회전, 화면 밖으로 잘림)이 따옴표 역할을 합니다. 내접원 작도선은 삼각형과 함께 움직이세요. 인용은 3줄 이내, 아래에 화자·근거 수치를 둡니다.")
tracker(s, 1, dark=True)
kicker(s, 1, "2.3", "ALUMNI VOICE", dark=True, x=5.0)
QS = 6.6
qh = QS * SQ3 / 2
qx0, qcy = -1.6, 3.75
box(s, qx0 + qh / 2 - QS / 2, qcy - qh / 2, QS, qh, fill=YEL, shape="tri", rot=90, name="giant-triangle")
qir = QS / (2 * SQ3)
circle(s, qx0 + qir, qcy, qir, line=INK, lw=0.75, name="construction")
line(s, qx0, qcy, qx0 + qh, qcy, INK, 0.75, name="construction")
text(s, 5.0, 1.75, 7.6, 2.3, TP("“도형을 외운 게 아니라,\n도형으로 생각하는 법을 배웠다.”", S("bold", 38, PAPER, spc=-1.2), 1.32), check=True)
box(s, 5.0, 4.32, 0.9, 0.06, fill=YEL)
text(s, 5.0, 4.5, 6.0, 0.28, P("윤도경", S("bold", 13, PAPER)), wrap=False, check=False)
text(s, 5.0, 4.8, 7.4, 0.24, P("건축가 · 1971년 졸업 — ‘삼각 지붕 실험주택’ 재해석 신작 참여", S("reg", 9.5, ON_INK)), wrap=False, check=False)
line(s, 5.0, 5.45, CR, 5.45, INK_L, 0.75)
text(s, 4.96, 5.58, 1.9, 0.75, P([("74", S(DISP, 44, YEL, spc=-1.5)), ("%", S(B7, 18, YEL))]), wrap=False, check=False)
text(s, 6.95, 5.68, 5.6, 0.62, P("동문 인터뷰 42명 중 31명이 기초과정을 ‘가장 오래 남은 수업’으로 꼽았다. 인터뷰 영상 12편을 원의 방 출구에서 상영한다.", S("reg", 9.5, ON_INK), ls=1.4))
foot(s, "출처: 전시기획팀 동문 인터뷰(2026.06–09, n=42, 졸업 연도 1958–2024)", x=5.0, dark=True)

# ════════════════════════════════════════════════════════════════════
# 13 히어로 차트 — 색-형 설문 (100% 누적 가로 막대)
# ════════════════════════════════════════════════════════════════════
s = body("100년 뒤에도 삼각형은 노랑이었다 —\n응답자 62%가 1927년 첫 설문과 같은 색을 골랐다", 1, "2.4", "COLOUR × FORM SURVEY",
         src="주: 세 도형 각각에 빨강·노랑·파랑 중 한 색을 고르게 함. 2026.10.17–18 개교기념 오픈하우스 방문객 n=1,240\n출처: 전시기획팀 현장 설문, 1927년 원 설문(첫 입학생 38명) — 학교 아카이브",
         notes="[02 본문 — 히어로 100% 누적 막대] 막대 색이 곧 응답 색이라 범례가 없습니다. 네이티브 차트이므로 값(행 합 100)만 바꾸고, 1927년 답을 감싼 2.25pt 잉크 상자와 라벨은 해당 조각 위치에 맞춰 옮기세요. 행 머리의 도형 기호가 범주 라벨입니다.")
rows_sv = [("원", "CIRCLE", "c", [23, 33, 44], 2), ("사각형", "SQUARE", "s", [21, 48, 31], 1), ("삼각형", "TRIANGLE", "t", [62, 24, 14], 0)]
cd = CategoryChartData()
cd.categories = [r[0] for r in rows_sv]
for k, nm in enumerate(("노랑", "빨강", "파랑")):
    cd.add_series(nm, [r[3][k] for r in rows_sv])
HX, HY, HW, HH = 2.55, 2.3, CR - 2.55, 3.75
HPL = (0.0, 0.02, 1.0, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, E(HX), E(HY), E(HW), E(HH), cd)
ch = gf.chart
chart_base(ch, 10, INK, face=NUMM, plot_layout=HPL)
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, visible=False)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 48, 100
for k, (col, tc) in enumerate(((YEL, INK), (RED, PAPER), (BLU, PAPER))):
    sr = pl.series[k]
    fill_of(sr.format, col, line=PAPER, lw=2.0)
    d_ = sr.data_labels
    d_.show_value = True
    d_.number_format, d_.number_format_is_linked = '0"%"', False
    d_.position = XL_LABEL_POSITION.CENTER
    d_.font.size, d_.font.color.rgb = Pt(20), rgb(tc)
    d_.font.name = "Poppins Bold"
chart_fonts(ch, ea="Pretendard", latin="Poppins Bold")
rc, bh_, vx, (QX, QY, QW, QH) = bar_geom(HX, HY, HW, HH, HPL, 3, 48, 100, horizontal=True)
for i, (nm, eng, kind, vals, ans) in enumerate(rows_sv):
    yc = rc(2 - i)
    glyph(s, kind, ML, yc - 0.42, 0.84, fill=INK, center=True)
    text(s, ML + 1.0, yc - 0.24, 0.9, 0.26, P(nm, S("black", 13, INK)), wrap=False, check=False)
    text(s, ML + 1.0, yc + 0.05, 0.9, 0.18, P(eng, cap(6.5, MUT, B7, 1.2)), wrap=False, check=False)
    a0 = sum(vals[:ans])
    xa, xb = vx(a0), vx(a0 + vals[ans])
    box(s, xa + 0.01, yc - bh_ / 2 - 0.05, xb - xa - 0.02, bh_ + 0.1, line=INK, lw=2.25, name="answer-1927")
    lab_y = yc - bh_ / 2 - 0.26
    tri_c(s, xa + 0.13, lab_y + 0.1, 0.12, "down", fill=INK)
    text(s, xa + 0.24, lab_y, 1.4, 0.2, P("1927년 답", S("bold", 8, INK)), wrap=False, check=False)
text(s, ML, 6.18, span(9), 0.3, P("▲ 삼각의 방 입구 ‘색-형 설문 벽’에서 관람객이 같은 질문에 답한다. 결과는 매일 밤 갱신해 다음 날 벽에 건다.", S("med", 9.5, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 14 전시실 사양 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = body("세 방에 120점을 나눠 건다 —\n가장 오래 머무는 곳은 사각의 방, 25분", 1, "2.5", "GALLERY SPEC",
         src="주: 면적은 평면도(p.10) 기준. 전시실 합계 885㎡, 나머지 915㎡는 로비·아카이브·워크숍·통로. 재현 = 원본 도면으로 다시 만든 것\n출처: 전시기획팀 작품 목록 v0.9(2026.11.20)",
         notes="[02 본문 — 사양 표] 네이티브 표입니다. 첫 열 도형 기호와 '구성' 열의 막대(원본 잉크 · 재현 셰이드 · 신작 빨강, 길이 ∝ 점수)는 표 위 도형이므로 값을 바꾸면 길이를 다시 계산하세요. 합계 행 위는 2pt 룰, 행 구분은 0.75pt 잉크.")
colw = [0.55, 1.85, 2.7, 0.95, 0.85, 2.0, 2.2, 0.833]
colw[-1] = CW - sum(colw[:-1])
rh = [0.42, 0.74, 0.74, 0.74, 0.74, 0.5]
tb = Table(s, ML, 2.3, colw, rh)
heads = ["", "전시실", "주제", "면적 ㎡", "작품", "구성", "대표작", "체류 분"]
for c, h_ in enumerate(heads):
    tb.cell(0, c, P(h_, S("semi", 8, MUT), a="r" if c in (3, 4, 7) else "l"), anchor="b", mb=0.06)
grow = [("c", BLU, "원의 방", "교육 — 기초과정·커리큘럼·색채", 314, 36, (24, 8, 4), "커리큘럼 바퀴(1931)\n색채 교본 12색표(1928)", 20),
        ("t", YEL, "삼각의 방", "구조 — 지붕·트러스·실험주택", 210, 34, (18, 10, 6), "삼각 지붕 실험주택(1934)\n원형 극장 계획안(1936)", 15),
        ("s", RED, "사각의 방", "생활 — 모듈 가구·조명·주거", 361, 50, (30, 12, 8), "모듈 의자 M-3(1931)\n원형 탁상등(1929)", 25),
        ("o", None, "로비·워크숍", "참여 — 색-형 설문 벽·만들기 테이블", 915, None, None, "동문 인터뷰 영상 12편", 15)]
for r, (kind, col, nm, theme_, area, n, mix, rep, mins) in enumerate(grow, 1):
    tb.cell(r, 1, P(nm, S("black", 12, INK)))
    tb.cell(r, 2, P(theme_, S("reg", 9.5, INK), ls=1.3))
    tb.cell(r, 3, P(f"{area:,}", S(NUMM, 11, INK), a="r"))
    tb.cell(r, 4, P("—" if n is None else str(n), S(B7, 11, INK), a="r"))
    tb.cell(r, 5, P("", S("reg", 9, INK)))
    tb.cell(r, 6, P(rep, S("reg", 9, INK), ls=1.3))
    tb.cell(r, 7, P(str(mins), S(B7, 11, RED if mins == 25 else INK), a="r"))
    tb.hline(r, INK, 0.75)
tb.cell(5, 1, P("합계", S("black", 12, INK)))
tb.cell(5, 3, P("1,800", S(B7, 11, INK), a="r"))
tb.cell(5, 4, P("120", S(B7, 11, INK), a="r"))
tb.cell(5, 5, P("72 · 30 · 18", S(B7, 9.5, INK)), ml=0.12)
tb.cell(5, 7, P("75", S(B7, 11, INK), a="r"))
tb.hline(0, INK, 2.0)
tb.hline(4, INK, 2.0)
tb.hline(5, INK, 2.0)
tb.finalize()
x_, y_, w_, h_ = tb.cell_xy(0, 5)
kx = x_ + 0.5
for nm, c_ in (("원본", INK), ("재현", TRACK), ("신작", RED)):
    box(s, kx, y_ + h_ - 0.17, 0.1, 0.1, fill=c_)
    text(s, kx + 0.14, y_ + h_ - 0.215, 0.4, 0.18, P(nm, S("semi", 8, MUT)), wrap=False, check=False)
    kx += 0.5
for r, (kind, col, nm, theme_, area, n, mix, rep, mins) in enumerate(grow, 1):
    x_, y_, w_, h_ = tb.cell_xy(r, 0)
    if kind == "o":
        box(s, x_ + 0.08, y_ + h_ / 2 - 0.15, 0.3, 0.3, line=INK, lw=1.0)
    else:
        glyph(s, kind, x_ + 0.06, y_ + h_ / 2 - 0.17, 0.34, fill=col, center=True)
    if mix:
        x_, y_, w_, h_ = tb.cell_xy(r, 5)
        unit = 1.05 / 50
        xx = x_ + 0.12
        for v, c_ in zip(mix, (INK, TRACK, RED)):
            box(s, xx, y_ + h_ / 2 - 0.08, v * unit, 0.16, fill=c_)
            xx += v * unit
        text(s, xx + 0.08, y_ + h_ / 2 - 0.1, 0.9, 0.2, P(" · ".join(str(v) for v in mix), S(NUMM, 8.5, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 15 간지 03 — 사각
# ════════════════════════════════════════════════════════════════════
s = D.slide("03 간지 · 색면", notes="[03 간지 · 색면 — 사각] 배경 빨강, 오른쪽에 화면 높이와 같은 7.5in 잉크 정사각형을 붙였습니다. 빨강 0.75pt 작도선(대각선 2개 + 내접원)은 사각 안에 원과 삼각을 함께 그려 세 기본형을 한 장에 모읍니다.")
bg(s, RED)
divider_chrome(s, PAPER)
QX0 = W - H
box(s, QX0, 0, H, H, fill=INK, name="giant-square")
line(s, QX0, 0, W, H, RED, 0.75, name="construction")
line(s, QX0, H, W, 0, RED, 0.75, name="construction")
circle(s, QX0 + H / 2, H / 2, H / 2, line=RED, lw=0.75, name="construction")
text(s, QX0 + 0.35, H - 0.45, 1.6, 0.18, P("7.50 × 7.50", cap(7, RED, B7, 1.2)), wrap=False, check=False)
text(s, QX0 + 0.25, 3.0, 5.2, 3.2, P("03", S(DISP, 240, RED, spc=-12), ls=1.0), wrap=False, check=False, name="giant-number")
text(s, ML, 1.0, 4, 0.2, P("PART 03 / 03", cap(8, PAPER, B7, 2.0)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("운영", S(DISP, 84, PAPER, spc=-2.5), ls=1.0))
fill_tf(s.placeholders[1].text_frame, P("승인부터 결과 보고까지 10개월. 예산 24억 원과 관람객 8만 6천 명, 교육 프로그램 150회를 한 일정표에 묶는다.", S("reg", 13, PAPER), ls=1.45))
text(s, ML, 2.88, 4.2, 0.2, P("OPERATIONS  —  WHEN & HOW MUCH", cap(8, PAPER, CAPF, 2.0)), wrap=False, check=False)
page_list(s, [("16", "준비 일정"), ("17", "주별 관람객"), ("18", "목표 8만 6천 명"), ("19", "예산 24억 원"), ("20", "교육 프로그램")],
          ML, 4.75, 4.1, PAPER, PAPER, pitch=0.34)

# ════════════════════════════════════════════════════════════════════
# 16 준비 일정 — 간트 (막대 = 기간)
# ════════════════════════════════════════════════════════════════════
s = body("12월 18일 승인 후 16주 만에 연다 —\n제작·시공은 2월 8일부터 8주", 2, "3.1", "SCHEDULE",
         src="주: 막대 길이 = 실제 일수. 전시 운영 123일(월요일 휴관 20일 제외)\n출처: 전시기획팀 마스터 일정 v1.2",
         notes="[02 본문 — 간트] 막대 길이가 실제 기간(일 단위)입니다. 색은 단계(준비 파랑 · 제작 노랑 · 운영 빨강 · 홍보 잉크 · 마무리 외곽선), 마일스톤은 기본형(승인 원 · 개막 삼각 · 폐막 삼각 · 보고 사각)입니다. 날짜를 바꾸면 x = 시작 + 일수 × 0.0294in로 다시 계산하세요.")
G0 = dt.date(2026, 12, 1)
GD = (dt.date(2027, 9, 30) - G0).days + 1
GX0, GX1 = 3.75, CR
GWd = GX1 - GX0
gx = lambda d: GX0 + (d - G0).days / GD * GWd
mon = [dt.date(2026, 12, 1)] + [dt.date(2027, m, 1) for m in range(1, 10)]
for k, m in enumerate(mon):
    x0 = gx(m)
    x1 = gx(mon[k + 1]) if k + 1 < len(mon) else GX1
    runs = [(f"{m.month}월", S(B7, 8.5, INK))] + ([("  " + str(m.year), cap(6.5, MUT, B7, 1.0))] if k < 2 else [])
    text(s, x0 + 0.06, 2.12, 1.2, 0.2, P(runs), wrap=False, check=False)
    line(s, x0, 2.36, x0, 6.15, RULE, 0.5)
line(s, ML, 2.36, CR, 2.36, INK, 2.0)
D_ = lambda m, d, y=2027: dt.date(y, m, d)
tasks = [("준비", BLU, "이사회 승인·예산 확정", D_(12, 1, 2026), D_(12, 18, 2026)),
         ("준비", BLU, "작품 조사·대여 협의", D_(12, 7, 2026), D_(2, 26)),
         ("준비", BLU, "공간·그래픽 설계", D_(1, 4), D_(2, 19)),
         ("제작", YEL, "도록·출판", D_(1, 11), D_(3, 26)),
         ("제작", YEL, "제작·시공", D_(2, 8), D_(4, 4)),
         ("제작", YEL, "작품 반입·설치", D_(3, 22), D_(4, 7)),
         ("운영", RED, "전시 운영 123일", D_(4, 9), D_(8, 29)),
         ("운영", RED, "교육 프로그램 150회", D_(4, 10), D_(8, 29)),
         ("홍보", INK, "홍보 캠페인", D_(2, 1), D_(8, 29)),
         ("마무리", None, "철거·작품 반환", D_(8, 30), D_(9, 17))]
RY0, RHh = 2.78, 0.335
for k, (grp, col, nm, a, b) in enumerate(tasks):
    y = RY0 + k * RHh
    text(s, ML, y + 0.04, 0.9, 0.2, P(grp if (k == 0 or tasks[k - 1][0] != grp) else "", S("semi", 8, MUT)), wrap=False, check=False)
    text(s, ML + 0.85, y + 0.03, 2.2, 0.22, P(nm, S("med", 9.5, INK)), wrap=False, check=False)
    x0, x1 = gx(a), gx(b + dt.timedelta(1))
    if col:
        box(s, x0, y + 0.07, x1 - x0, 0.17, fill=col, name="duration-bar")
    else:
        box(s, x0, y + 0.07, x1 - x0, 0.17, line=INK, lw=1.0, name="duration-bar")
    dur = (b - a).days + 1
    lbl = f"{a.month}.{a.day:02d}–{b.month}.{b.day:02d}  ·  {dur}일"
    if x1 + 1.5 < GX1:
        text(s, x1 + 0.07, y + 0.05, 1.6, 0.18, P(lbl, S(NUMM, 7.5, MUT)), wrap=False, check=False)
    else:
        text(s, x0 - 1.67, y + 0.05, 1.6, 0.18, P(lbl, S(NUMM, 7.5, MUT), a="r"), wrap=False, check=False)
    line(s, ML, y + RHh, CR, y + RHh, RULE, 0.5)
my = 2.56
ms = [("c", BLU, D_(12, 18, 2026), "승인 12.18", "r"), ("t", RED, D_(4, 9), "개막 4.09", "r"),
      ("t", INK, D_(8, 29), "폐막 8.29", "l"), ("s", INK, D_(9, 30), "보고 9.30", "l")]
for kind, col, d, lab, side in ms:
    xm = gx(d + dt.timedelta(1)) if kind != "s" else gx(d)
    glyph(s, kind, xm - 0.09, my - 0.09, 0.18, fill=col, center=True)
    line(s, xm, my + 0.12, xm, 6.15, RED if col == RED else INK, 0.75, dash="dash")
    stl = S("bold", 8, RED if col == RED else INK)
    if side == "r":
        text(s, xm + 0.14, my - 0.1, 1.0, 0.18, P(lab, stl), wrap=False, check=False)
    else:
        text(s, xm - 1.14, my - 0.1, 1.0, 0.18, P(lab, stl, a="r"), wrap=False, check=False)
xa, xb = gx(D_(12, 19, 2026)) + 0.95, gx(D_(4, 10)) - 0.15
line(s, xa, my, xb, my, RED, 1.0)
box(s, (xa + xb) / 2 - 0.55, my - 0.1, 1.1, 0.2, fill=PAPER, paras=P("16주 · 112일", S(B7, 8.5, RED), a="c"), inset=0, inset_tb=0, check=False)
lg = [("준비", BLU), ("제작", YEL), ("운영", RED), ("홍보", INK), ("마무리", None)]
lx = GX0
for nm, col in lg:
    if col:
        box(s, lx, 6.32, 0.3, 0.12, fill=col)
    else:
        box(s, lx, 6.32, 0.3, 0.12, line=INK, lw=1.0)
    text(s, lx + 0.36, 6.27, 0.8, 0.2, P(nm, S("med", 8, INK)), wrap=False, check=False)
    lx += 1.0

# ════════════════════════════════════════════════════════════════════
# 17 주별 관람객 — 꺾은선 (네이티브)
# ════════════════════════════════════════════════════════════════════
s = body("관람객은 어린이날과 여름방학에 두 번 몰린다 —\n폐막 주 5,800명이 최고", 2, "3.2", "WEEKLY FORECAST",
         src="주: 주 = 화–일 6일(1주차는 4.9–4.11, 3일). 주 평균 4,195명 = 86,000명 ÷ 123일 × 6일. 월 묶음은 주 시작일 기준\n출처: 전시기획팀 관람객 추정 모델 — 90주년 주별 실적 패턴에 2027년 학사 일정·공휴일 반영",
         notes="[02 본문 — 히어로 꺾은선] 2.5pt 파랑 직선 하나에 주석을 얹는 원형입니다. 노랑 띠(여름방학)와 아래 월 막대는 기간을 막대로 그린 것, 빨강 삼각형은 정점, 잉크 역삼각형은 저점입니다. 플롯 영역이 고정돼 있어 점 x = 플롯 시작 + 폭/21 × (주차 − 0.5)로 도형을 옮기면 됩니다.")
wk = [3600, 4300, 4000, 4100, 5600, 3900, 3600, 3500, 3400, 3200, 3000, 2800, 2900, 3200, 3600, 4300, 5200, 5600, 5400, 5000, 5800]
assert sum(wk) == 86000
LX, LY, LW, LH = ML, 2.2, CW, 3.55
LPL = (0.0, 0.1, 1.0, 0.84)
LV = 7000
X_, Y_, W_, H_ = LX + LPL[0] * LW, LY + LPL[1] * LH, LPL[2] * LW, LPL[3] * LH
px = lambda i: X_ + W_ / 21 * (i + 0.5)
py = lambda v: Y_ + H_ * (1 - v / LV)
box(s, px(15) - W_ / 42, Y_ - 0.05, W_ / 21 * 5, H_ + 0.05, fill=YEL, name="summer-band")
text(s, px(15) - W_ / 42 + 0.1, Y_ + 0.04, 2.2, 0.18, P("여름방학  7.20 — 8.22", S("bold", 8, INK)), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = [str(i + 1) for i in range(21)]
cd.add_series("주별 관람객(명)", wk, number_format='#,##0')
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(LX), E(LY), E(LW), E(LH), cd)
ch = gf.chart
chart_base(ch, 9, INK, face=NUMM, plot_layout=LPL)
va = ch.value_axis
axis_style(va, visible=False)
va.maximum_scale, va.minimum_scale = LV, 0
axis_style(ch.category_axis, INK, 8, line=INK, lw=2.0, face=NUMM)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
sr = ch.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb = rgb(BLU)
sr.format.line.width = Pt(2.5)
sr.marker.style = XL_MARKER_STYLE.NONE
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, ea="Pretendard", latin="Poppins Medium")
avg = 86000 / 123 * 6
line(s, X_, py(avg), X_ + W_, py(avg), INK, 0.75, dash="dash")
text(s, X_ + W_ - 2.2, py(avg) - 0.24, 2.2, 0.2, P([("주 평균 ", S("med", 8, INK)), ("4,195", S(B7, 8.5, INK)), ("명", S("med", 8, INK))], a="r"), wrap=False, check=False)
notes_pts = [(0, "개막 주 3,600", "3일 · 하루 1,200명", "up", INK), (4, "어린이날 주 5,600", "5.04–5.09", "up", RED),
             (11, "장마 2,800", "6.22–6.27 · 최저", "down", INK), (20, "폐막 주 5,800", "8.24–8.29 · 최고", "up", RED)]
for i, head, sub, d, col in notes_pts:
    xx, yy = px(i), py(wk[i])
    box(s, xx - 0.06, yy - 0.06, 0.12, 0.12, fill=col if col == RED else INK)
    if d == "up":
        tri_c(s, xx, yy - 0.26, 0.16, "up", fill=col)
        ty0 = yy - 0.78
    else:
        tri_c(s, xx, yy + 0.26, 0.16, "down", fill=col)
        ty0 = yy + 0.4
    al = "r" if i == 20 else ("l" if i == 0 else "c")
    bx = {"r": xx - 1.72, "l": xx - 0.08, "c": xx - 0.9}[al]
    text(s, bx, ty0, 1.8, 0.22, P(head, S("bold", 9, col), a=al), wrap=False, check=False)
    text(s, bx, ty0 + 0.21, 1.8, 0.18, P(sub, S("reg", 7.5, MUT), a=al), wrap=False, check=False)
mons = [("4월", 0, 4), ("5월", 4, 8), ("6월", 8, 13), ("7월", 13, 17), ("8월", 17, 21)]
my0 = Y_ + H_ + 0.12
for k, (nm, a, b) in enumerate(mons):
    x0 = X_ + W_ / 21 * a + 0.02
    x1 = X_ + W_ / 21 * b - 0.02
    box(s, x0, my0, x1 - x0, 0.12, fill=INK if k % 2 == 0 else MUT)
    tot = sum(wk[a:b])
    text(s, x0, my0 + 0.17, x1 - x0, 0.2, P([(nm + "  ", S("bold", 8.5, INK)), (f"{tot:,}명", S(NUMM, 8, MUT))]), wrap=False, check=False)
text(s, X_ - 0.05, my0 + 0.42, 3, 0.16, P("주차  1 → 21", klab(7, MUT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 18 목표 숫자 — 86,000
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[05 임팩트 · 잉크 — 목표 숫자] 200pt 숫자 하나와 그 숫자를 만드는 계산 3행입니다. 뒤의 빨강 원은 위·오른쪽으로 잘리는 배경 도형이며 숫자 일부가 원 위에 겹치도록 둡니다. 계산 행의 값은 p.7·p.17·p.19와 같아야 합니다.")
tracker(s, 2, dark=True)
kicker(s, 2, "3.3", "TARGET", dark=True)
circle(s, 11.3, 1.9, 3.4, fill=RED, name="motif-circle")
circle(s, 11.3, 1.9, 3.85, line=INK_L, lw=0.75, name="construction")
text(s, ML, 1.18, 6.6, 0.95, TP("이 숫자 하나가 자체 수입 4.8억 원을 정한다", S(HEAD, 24, PAPER, spc=-0.6), 1.2), name="title")
text(s, ML - 0.12, 1.9, 12.4, 3.2, P([("86,000", S(DISP, 200, PAPER, spc=-9)), ("명", S("black", 46, YEL))]), wrap=False, check=False, name="giant-number")
line(s, ML, 5.42, CR, 5.42, PAPER, 2.0)
calc = [("123일 × 699명", "운영일 × 일평균 ≈ 관람객 86,000명 (p.7)"),
        ("50,000명 × 8,000원", "유료 관람객 × 일반 요금 = 입장료 4.0억 원"),
        ("4.0억 + 0.8억", "입장료 + 도록·굿즈 = 자체 수입 4.8억 원, 총예산의 20% (p.19)")]
for i, (big, small) in enumerate(calc):
    xx = cx(i * 4)
    text(s, xx, 5.56, span(4), 0.42, P(big, S(B7, 20, PAPER, spc=-0.4)), wrap=False, check=False)
    text(s, xx, 6.04, span(4) - 0.2, 0.42, P(small, S("reg", 9, ON_INK), ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 19 예산 — 도넛(재원) + 모듈 띠(지출)
# ════════════════════════════════════════════════════════════════════
s = body("예산 24억 원의 절반을 학교 밖에서 마련한다 —\n자체 수입 4.8억 원은 관람객 목표에 달렸다", 2, "3.4", "BUDGET",
         src="주: 단위 억 원, 부가세 포함. 자체 수입 = 입장료 4.0억(유료 50,000명 × 8,000원) + 도록·굿즈 0.8억\n출처: 전시기획팀 예산안 v1.2, 원방각 문화재단 후원 협약(가서명 2026.11)",
         notes="[02 본문 — 도넛 + 모듈 띠] 재원은 네이티브 도넛(조각 3개, 구멍 58%, 12시 시작), 지출은 폭이 금액에 비례하는 사각 블록 띠입니다. 도넛 바깥 직접 라벨과 중심 십자 눈금은 도형이므로 값이 바뀌면 함께 옮기세요. 지출 블록 폭 = 띠 전체 폭 × 금액 ÷ 24.")
LW_ = span(6)
line(s, ML, 2.3, ML + LW_, 2.3, INK, 2.0)
text(s, ML, 2.38, 4, 0.2, P("재원  ·  들어오는 돈", klab(7.5, MUT)), wrap=False, check=False)
fund = [("학교 발전기금", 12.0, BLU, PAPER), ("문화재단 후원", 7.2, YEL, INK), ("자체 수입", 4.8, RED, PAPER)]
cd = CategoryChartData()
cd.categories = [f[0] for f in fund]
cd.add_series("재원(억 원)", [f[1] for f in fund], number_format='0.0')
DCX2, DCY2, DS = 3.35, 4.42, 3.0
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX2 - DS / 2), E(DCY2 - DS / 2), E(DS), E(DS), cd)
ch = gf.chart
chart_base(ch, 9, INK, face=NUMM, plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs_ = dn.find(qn("c:holeSize"))
if hs_ is None:
    hs_ = etree.SubElement(dn, qn("c:holeSize"))
hs_.set("val", "58")
fsa = dn.find(qn("c:firstSliceAng"))
if fsa is not None:
    fsa.set("val", "0")
sr = ch.plots[0].series[0]
for i, f in enumerate(fund):
    pt = sr.points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(f[2])
    pt.format.line.color.rgb = rgb(PAPER)
    pt.format.line.width = Pt(2.5)
chart_fonts(ch, ea="Pretendard", latin="Poppins Medium")
RR = DS / 2
for a in (0, 90, 180, 270):
    t = math.radians(a - 90)
    line(s, DCX2 + (RR + 0.08) * math.cos(t), DCY2 + (RR + 0.08) * math.sin(t),
         DCX2 + (RR + 0.26) * math.cos(t), DCY2 + (RR + 0.26) * math.sin(t), INK, 0.75)
text(s, DCX2 - 0.9, DCY2 - 0.42, 1.8, 0.6, P([("24", S(DISP, 36, INK, spc=-1)), ("억 원", S("bold", 11, INK))], a="c"), wrap=False, check=False)
text(s, DCX2 - 0.9, DCY2 + 0.18, 1.8, 0.18, P("총예산 · 2027", klab(7, MUT), a="c"), wrap=False, check=False)
acc = 0
for nm, v, col, tc in fund:
    mid = (acc + v / 2) / 24.0 * 2 * math.pi
    acc += v
    ex, ey = DCX2 + (RR + 0.12) * math.sin(mid), DCY2 - (RR + 0.12) * math.cos(mid)
    right = math.sin(mid) >= 0
    lx_ = ex + (0.25 if right else -0.25)
    line(s, DCX2 + (RR - 0.05) * math.sin(mid), DCY2 - (RR - 0.05) * math.cos(mid), ex, ey, INK, 0.75)
    line(s, ex, ey, lx_, ey, INK, 0.75)
    al = "l" if right else "r"
    tx = lx_ + 0.06 if right else lx_ - 1.36
    text(s, tx, ey - 0.3, 1.3, 0.62, [P(nm, S("med", 9, INK), a=al),
                                      P([(f"{v:.1f}억", S(B7, 13, RED if col == RED else INK)), (f"  {v / 24 * 100:.0f}%", S(NUMM, 9, MUT))], a=al)], check=False)
RX0 = cx(6)
RWd = CR - RX0
line(s, RX0, 2.3, CR, 2.3, INK, 2.0)
text(s, RX0, 2.38, 4, 0.2, P("지출  ·  나가는 돈", klab(7.5, MUT)), wrap=False, check=False)
spend = [("전시 제작·설치", 10.8, INK, PAPER, "가벽·조명·그래픽, 재현품 30점"),
         ("작품 대여·운송·보험", 6.0, BLU, PAPER, "원본 72점, 대여처 9곳"),
         ("교육 프로그램", 3.6, RED, PAPER, "6종 150회, 5,370명 (p.20)"),
         ("홍보·도록", 2.4, YEL, INK, "도록 3,000부 포함"),
         ("운영·예비비", 1.2, None, INK, "안내·지킴이 인력, 예비 2%")]
xx = RX0
for nm, v, col, tc, _ in spend:
    L = RWd * v / 24.0
    if col:
        box(s, xx, 2.78, L - 0.04, 0.95, fill=col, name="module-block")
    else:
        box(s, xx, 2.78, L - 0.04, 0.95, line=INK, lw=1.0, name="module-block")
    if v >= 2.4:
        text(s, xx + 0.08, 2.84, L - 0.12, 0.3, P(f"{v / 24 * 100:.0f}%", S(B7, 13 if v > 3 else 10, tc)), wrap=False, check=False)
    xx += L
for k, (nm, v, col, tc, det) in enumerate(spend):
    y = 3.98 + k * 0.42
    if col:
        box(s, RX0, y + 0.11, 0.14, 0.14, fill=col)
    else:
        box(s, RX0, y + 0.11, 0.14, 0.14, line=INK, lw=1.0)
    text(s, RX0 + 0.24, y + 0.06, 2.0, 0.22, P(nm, S("semi", 10, INK)), wrap=False, check=False)
    text(s, RX0 + 2.15, y + 0.06, 2.5, 0.22, P(det, S("reg", 8.5, MUT)), wrap=False, check=False)
    text(s, CR - 1.3, y + 0.03, 0.8, 0.26, P(f"{v:.1f}", S(B7, 12, RED if col == RED else INK), a="r"), wrap=False, check=False)
    text(s, CR - 0.45, y + 0.07, 0.45, 0.2, P(f"{v / 24 * 100:.0f}%", S(NUMM, 8.5, MUT), a="r"), wrap=False, check=False)
    line(s, RX0, y + 0.42, CR, y + 0.42, RULE if k < 4 else INK, 0.75 if k < 4 else 2.0)
yt = 3.98 + 5 * 0.42
text(s, RX0 + 0.24, yt + 0.06, 2.0, 0.22, P("합계", S("black", 10, INK)), wrap=False, check=False)
text(s, CR - 1.3, yt + 0.03, 0.8, 0.26, P("24.0", S(B7, 12, INK), a="r"), wrap=False, check=False)
text(s, CR - 0.45, yt + 0.07, 0.45, 0.2, P("100%", S(NUMM, 8.5, MUT), a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 교육 프로그램 — 네이티브 표 + 기간 막대
# ════════════════════════════════════════════════════════════════════
s = body("교육 프로그램 6종 150회에 5,370명이 참여한다 —\n1인당 6만 7천 원", 2, "3.5", "PROGRAMMES",
         src="주: 참여 = 회차 × 정원(정원 100% 가정). 1인당 = 3.6억 원 ÷ 5,370명 = 67,039원. 기간 막대는 전시 기간 4.09–8.29 기준\n출처: 전시기획팀 교육 프로그램 계획 v0.8",
         notes="[02 본문 — 표 + 기간 막대] 네이티브 표입니다. '운영 기간' 열의 막대는 표 위 도형으로, 전시 기간(4.09–8.29, 143일)을 열 폭에 맞춘 축척입니다. 첫 열 기호는 프로그램이 열리는 방(● 원 · ▲ 삼각 · ■ 사각)입니다. 합계 행은 회차·참여·예산을 다시 더해 확인하세요.")
pcol = [0.45, 3.0, 1.45, 3.15, 0.8, 0.8, 0.95, 1.333]
pcol[-1] = CW - sum(pcol[:-1])
prh = [0.5] + [0.5] * 6 + [0.46]
tb = Table(s, ML, 2.24, pcol, prh)
ph = ["", "프로그램", "대상", "운영 기간", "회차", "정원", "참여", "예산 만 원"]
for c, h_ in enumerate(ph):
    tb.cell(0, c, P(h_, S("semi", 8, MUT), a="r" if c >= 4 else "l"), anchor="b", mb=0.06)
progs = [("c", BLU, "기초조형 원데이 클래스", "성인", D_(4, 13), D_(8, 27), 40, 20, 7200),
         ("c", BLU, "어린이 도형 놀이터", "가족·어린이", D_(5, 1), D_(8, 22), 60, 24, 8600),
         ("t", YEL, "교사 연수 ‘도형으로 가르치기’", "초·중등 교사", D_(4, 20), D_(6, 26), 8, 30, 3200),
         ("s", RED, "공방 시연 — 나무·금속·직물", "전체 관람객", D_(4, 10), D_(8, 29), 20, 60, 6000),
         ("t", YEL, "건축 답사 ‘삼각 지붕을 찾아서’", "전문가·대학생", D_(5, 15), D_(7, 10), 10, 25, 4000),
         ("s", RED, "강연·대담 ‘기본형 100년’", "전체 관람객", D_(4, 10), D_(8, 28), 12, 120, 7000)]
assert sum(p[6] for p in progs) == 150 and sum(p[6] * p[7] for p in progs) == 5370 and sum(p[8] for p in progs) == 36000
for r, (kind, col, nm, aud_, a, b, n, cap_, bud) in enumerate(progs, 1):
    tb.cell(r, 1, P(nm, S("semi", 10.5, INK)))
    tb.cell(r, 2, P(aud_, S("reg", 9.5, INK)))
    tb.cell(r, 3, P("", S("reg", 9, INK)))
    tb.cell(r, 4, P(str(n), S(NUMM, 10.5, INK), a="r"))
    tb.cell(r, 5, P(str(cap_), S(NUMM, 10.5, INK), a="r"))
    tb.cell(r, 6, P(f"{n * cap_:,}", S(B7, 10.5, INK), a="r"))
    tb.cell(r, 7, P(f"{bud:,}", S(NUMM, 10.5, INK), a="r"))
    tb.hline(r, RULE, 0.75)
tb.cell(7, 1, P("합계  6종", S("black", 10.5, INK)))
tb.cell(7, 4, P("150", S(B7, 10.5, INK), a="r"))
tb.cell(7, 6, P("5,370", S(B7, 10.5, RED), a="r"))
tb.cell(7, 7, P("36,000", S(B7, 10.5, INK), a="r"))
tb.hline(0, INK, 2.0)
tb.hline(6, INK, 2.0)
tb.hline(7, INK, 2.0)
tb.finalize()
E0, E1 = D_(4, 9), D_(8, 29)
ED = (E1 - E0).days + 1
x_, y_, w_, h_ = tb.cell_xy(0, 3)
tx0, tw_ = x_ + 0.08, w_ - 0.16
ex = lambda d: tx0 + (d - E0).days / ED * tw_
for m in (4, 5, 6, 7, 8):
    xm = ex(max(D_(m, 1), E0))
    text(s, xm, y_ + 0.06, 0.4, 0.16, P(f"{m}월", S(B7, 7, MUT)), wrap=False, check=False)
for r, (kind, col, nm, aud_, a, b, n, cap_, bud) in enumerate(progs, 1):
    x_, y_, w_, h_ = tb.cell_xy(r, 0)
    glyph(s, kind, x_ + 0.08, y_ + h_ / 2 - 0.13, 0.26, fill=col, center=True)
    x_, y_, w_, h_ = tb.cell_xy(r, 3)
    box(s, tx0, y_ + h_ / 2 - 0.015, tw_, 0.03, fill=TRACK)
    box(s, ex(a), y_ + h_ / 2 - 0.08, ex(b + dt.timedelta(1)) - ex(a), 0.16, fill=col, name="duration-bar")

# ════════════════════════════════════════════════════════════════════
# 21 마무리 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide("05 임팩트 · 잉크", notes="[05 임팩트 · 잉크 — 마무리 포스터] 표지의 세 기본형을 한 기준선 위에 나란히 세워 겹친 마무리 구성입니다(원∩삼각 = 빨강, 삼각∩사각 = 파랑). 왼쪽 결정 요청 3행과 연락처만 바꾸세요. 사각형은 오른쪽으로 잘리도록 둡니다.")
BLY = 6.55
cs_ = 3.0
c1x = 6.2 + cs_ / 2
circle(s, c1x, BLY - cs_ / 2, cs_ / 2, fill=BLU, name="motif-circle")
ts_ = cs_ * 2 / SQ3
t1x = 8.7
tri_up(s, t1x, BLY, ts_, fill=YEL, name="motif-triangle")
q1x = t1x + ts_ - 0.56
box(s, q1x, BLY - cs_, cs_, cs_, fill=RED, name="motif-square")
overlap(s, circ_pts(c1x, BLY - cs_ / 2, cs_ / 2), tri_pts(t1x, BLY, ts_), RED)
overlap(s, rect_pts(q1x, BLY - cs_, cs_, cs_), tri_pts(t1x, BLY, ts_), BLU)
line(s, 5.9, BLY, W, BLY, PAPER, 2.0)
apx, apy = t1x + ts_ / 2, BLY - cs_
line(s, apx - (H - apy), H, W, apy - (W - apx), ON_INK, 0.75, name="axis-45")
cross(s, c1x, BLY - cs_ / 2, 0.16, INK, 0.75)
text(s, ML - 0.04, 1.15, 6.4, 2.3, TP("기본형에서\n다시 시작합니다.", S("black", 60, PAPER, spc=-2.5), 1.12), check=True)
text(s, ML, 3.65, 5.0, 0.2, P("이사회 결정 요청  ·  2026.12.18", klab(8, YEL, "bold")), wrap=False, check=False)
line(s, ML, 3.92, ML + 5.0, 3.92, PAPER, 2.0)
asks = [("01", "기획안 승인", "「형태의 문법」 2027.04.09 — 08.29, 123일"), ("02", "예산 24억 원", "학교 발전기금 12.0억 원 집행 승인"),
        ("03", "대여 협의 착수", "원본 72점, 대여처 9곳 — 12월 21일부터")]
for k, (no, h1, h2) in enumerate(asks):
    y = 4.02 + k * 0.56
    text(s, ML, y + 0.08, 0.4, 0.2, P(no, S(B7, 9, YEL)), wrap=False, check=False)
    text(s, ML + 0.45, y + 0.04, 1.6, 0.24, P(h1, S("bold", 11, PAPER)), wrap=False, check=False)
    text(s, ML + 1.95, y + 0.07, 3.1, 0.22, P(h2, S("reg", 9, ON_INK)), wrap=False, check=False)
    line(s, ML, y + 0.56, ML + 5.0, y + 0.56, INK_L, 0.75)
text(s, ML, 6.0, 5.2, 0.4, [P("전시기획팀  ·  exhibit@wonbanggak.example  ·  내선 2027", S("med", 9, PAPER)),
                            P("TYPE  Poppins · Pretendard     COLOUR  D62828 · F4C20D · 1D4ED8     GRID  12 COL", cap(6.5, ON_INK, B7, 1.0), sb=4)], check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
names = ["cover", "contents", "statement-rebus", "section-circle", "big-number-100", "curriculum-wheel",
         "column-benchmark", "proportion-circles", "section-triangle", "floor-plan-route", "works-grid",
         "pull-quote", "hero-stacked-survey", "gallery-table", "section-square", "gantt-duration",
         "line-weekly", "target-number", "budget-donut-module", "programmes-table", "closing-poster"]
out = os.path.join(HERE, "template.pptx")
D.save(out)
assert len(D.prs.slides) == len(names)
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 5, 9, 6, 13, 18], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
