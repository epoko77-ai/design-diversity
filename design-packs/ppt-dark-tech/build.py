# -*- coding: utf-8 -*-
"""ppt-dark-tech — renewal v5 네이티브 템플릿 (20장).
장르: AI 인프라·개발자 플랫폼 기술 발표(엔지니어링 딥다이브).
실행: python3 build.py  → template.pptx
"""
import os, sys, re
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _clr
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
BG, SUR, TXT, MUT = "0C0D10", "16181D", "E4E6EB", "8A8F9A"
CY, VI, BOR, NEU, WHT = "3DF5E0", "9D7BFF", "2A2D35", "3A3D45", "FFFFFF"
CY2, CY3 = "2BAFA0", "1E7A70"      # 시안 셰이드(계층 척도용)
VI2 = "5E4A99"                     # 바이올렛 셰이드
SUR2 = "1F2228"                    # 표면 틴트(표 강조 행)

THEME = {
    "name": "Dark Tech",
    "colors": {"dk1": BG, "lt1": TXT, "dk2": SUR, "lt2": MUT, "accent1": CY, "accent2": VI,
               "accent3": NEU, "accent4": MUT, "accent5": CY3, "accent6": VI2,
               "hlink": CY, "folHlink": VI},
    "major": "Geist SemiBold", "minor": "Geist",
}

# ── 폰트 (Space Grotesk → Geist, JetBrains Mono → Geist Mono, 한글 → Pretendard) ──
G3, G4, G5, G6 = face("geist", 300), face("geist", 400), face("geist", 500), face("geist", 600)
M3, M4, M5 = face("geistmono", 300), face("geistmono", 400), face("geistmono", 500)


def mo(sz, c=MUT, spc=0.3, **kw):
    return S(M4, sz, c, spc=spc, **kw)


T_TITLE = S(G6, 24, WHT, spc=-0.3)
T_BODY = S(G4, 11, TXT)
T_BODYM = S(G4, 10, MUT)

# ── 그리드: 12열, 좌우 0.6in, 거터 0.2in ─────────────────────────────────
ML, CW = 0.6, 12.133
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12
W, H = 13.333, 7.5


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 숫자 표 (덱 전체가 이 값을 공유한다) ──────────────────────────────────
TRACE_V24 = [("gateway.auth", "게이트웨이 인증", 6), ("scheduler.queue", "큐 대기", 148),
             ("tokenizer.encode", "토크나이즈", 9), ("kv.lookup", "KV 캐시 조회", 21),
             ("prefill.forward", "prefill 연산", 214), ("stream.first_token", "첫 토큰 전송", 14)]
TRACE_V30 = {"gateway.auth": 6, "scheduler.queue": 22, "tokenizer.encode": 9, "kv.lookup": 12,
             "prefill.forward": 137, "stream.first_token": 12}
assert sum(v for *_, v in TRACE_V24) == 412 and sum(TRACE_V30.values()) == 198
CONC = ["8", "16", "32", "64", "128", "256"]
LAT_V24 = [168, 196, 262, 412, 790, 1540]
LAT_V30 = [121, 134, 152, 198, 286, 520]
assert LAT_V24[3] == 412 and LAT_V30[3] == 198
THRU = [("MF-8B", 4120, 6980), ("MF-34B", 1560, 2710), ("MF-70B", 820, 1510), ("MF-MoE-141B", 640, 1290)]
GPU_HOUR = 2540  # 원, GPU 1장 시간당
COST_V24 = round(GPU_HOUR / (820 * 3600 / 1e6))
COST_V30 = round(GPU_HOUR / (1510 * 3600 / 1e6))
assert (COST_V24, COST_V30) == (860, 467)
WF = [("P/D 분리", -176), ("프리픽스 재사용", -129), ("FP8 KV", -74), ("SLO 스케줄러", -38), ("RDMA 전송", +24)]
assert 860 + sum(v for _, v in WF) == 467
TOKSRC = [("L1  HBM", 24, CY), ("L2  DRAM", 10, CY2), ("L3  NVMe", 4, CY3), ("재계산", 62, NEU)]
assert sum(v for _, v, _ in TOKSRC) == 100
assert round(214 * 0.62 + 4) == 137
LAT_DELTA = [-126, +4, -81, -9, -2]          # 큐, RDMA, prefill 재사용, 조회, 스트림
assert sum(LAT_DELTA) == 198 - 412

# ── Deck / 테마 보정 ───────────────────────────────────────────────────
D = Deck(THEME)
D.prs.core_properties.title = "다크모드 테크 — 기술 발표 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "01 표지 · 그리드", 5: "02 본문 · 모노 키커", 2: "03 간지 · 섹션 번호", 6: "04 빈 화면 · 임팩트"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def _patch_theme_fonts(prs):
    """테마 폰트: 라틴 Geist / 한글 Pretendard (kit 기본은 라틴=한글 동일 폰트)."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, lat, ea in (("majorFont", "Geist SemiBold", "Pretendard SemiBold"), ("minorFont", "Geist", "Pretendard")):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") == "Hang":
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _dark_clrmap(master):
    """다크 마스터: 배경=dk1, 텍스트=lt1 로 매핑 → 새 텍스트·차트가 자동으로 밝은 글자."""
    cm = master._element.find(qn("p:clrMap"))
    cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")


_patch_theme_fonts(D.prs)
_dark_clrmap(D.prs.slide_master)
bg(D.prs.slide_master, color=BG)
for lo in D.layouts.values():
    bg(lo, color=BG)


# ── 로컬 헬퍼 (kit 제안 후보) ─────────────────────────────────────────────
def _glow_el(color, rad, alpha):
    eff = etree.Element(qn("a:effectLst"))
    g = etree.SubElement(eff, qn("a:glow"))
    g.set("rad", str(int(Pt(rad))))
    g.append(_clr(color, alpha))
    return eff


def glow(shape, color=CY, rad=6, alpha=0.35):
    """도형·커넥터 네온 글로우(a:glow). 강조 1곳에만."""
    spPr = shape._element.spPr
    for e in spPr.findall(qn("a:effectLst")):
        spPr.remove(e)
    eff = _glow_el(color, rad, alpha)
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addnext(eff)
    else:
        spPr.append(eff)
    return shape


def tglow(tb, color=CY, rad=8, alpha=0.3):
    """텍스트 런 글로우(KPI 숫자용)."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        sf = rPr.find(qn("a:solidFill"))
        sf.addnext(_glow_el(color, rad, alpha))


def ser_glow(ser, color, rad=4, alpha=0.35):
    spPr = ser._element.find(qn("c:spPr"))
    ln = spPr.find(qn("a:ln"))
    ln.addnext(_glow_el(color, rad, alpha))


R4 = 0.045  # 4px 모서리


def node(s, x, y, w, h, fill=SUR, ln=BOR, lw=0.75, paras=None, anchor="t", inset=0.14, inset_tb=0.1,
         dash=None, check=True):
    return box(s, x, y, w, h, fill=fill, line=ln, lw=lw, shape="round", adj=[R4 / min(w, h)], paras=paras,
               anchor=anchor, inset=inset, inset_tb=inset_tb, dash=dash, check=check)


def polyline(s, pts, color, w=1.5, dash=None):
    """열린 꺾은선(직선 세그먼트) — 프리폼 1개."""
    ff = s.shapes.build_freeform(int(E(pts[0][0])), int(E(pts[0][1])), scale=1.0)
    ff.add_line_segments([(int(E(x)), int(E(y))) for x, y in pts[1:]], close=False)
    shp = ff.convert_to_shape()
    shp.fill.background()
    shp.line.color.rgb = rgb(color)
    shp.line.width = Pt(w)
    if dash:
        shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return shp


def area_under(s, pts, base_y, color, a0=0.22, a1=0.0):
    """라인 아래 페이드 면적(계열색 22%→0%) — 차트 뒤에 깐다."""
    ff = s.shapes.build_freeform(int(E(pts[0][0])), int(E(base_y)), scale=1.0)
    ff.add_line_segments([(int(E(x)), int(E(y))) for x, y in pts] + [(int(E(pts[-1][0])), int(E(base_y)))], close=True)
    shp = ff.convert_to_shape()
    set_fill(shp, grad=[(0, color, a0), (1, color, a1)], angle=90)
    shp.line.fill.background()
    return shp


def dot(s, cx_, cy_, d, fill, ln=None, lw=0.75):
    return box(s, cx_ - d / 2, cy_ - d / 2, d, d, fill=fill, line=ln, lw=lw, shape="oval")


def lab(s, x, y, w, content, st=None, a="l", h=0.2):
    return text(s, x, y, w, h, P(content, st, a=a), wrap=False, check=False)


def footer_statics(lname):
    D.move_to_layout(line(sc, ML, 7.0, CR, 7.0, BOR, 0.5), lname)
    D.move_to_layout(text(sc, ML, 7.1, 6, 0.2, P([("MIRAFOLD DEV SUMMIT 2026", mo(7, MUT, spc=0.6)),
                                                    ("   ·   T-07   ·   SERVE 3.0", mo(7, NEU, spc=0.6))]),
                          wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, 7.09, 0.6, 0.2, mo(8, TXT, spc=0.4)), lname)


def grid_statics(lname, color=SUR2):
    """0.5in 격자(#1F2228) + 2in마다 진한 선(#2A2D35). v5.1: 표지 격자가 안 보이던 문제 수정."""
    for i in range(1, 27):
        D.move_to_layout(line(sc, i * 0.5, 0, i * 0.5, H, BOR if i % 4 == 0 else color, 0.75), lname)
    for j in range(1, 15):
        D.move_to_layout(line(sc, 0, j * 0.5, W, j * 0.5, BOR if j % 4 == 0 else color, 0.75), lname)


# ── 레이아웃 구성 ─────────────────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


L_COVER, L_BODY, L_DIV, L_BLANK = "01 표지 · 그리드", "02 본문 · 모노 키커", "03 간지 · 섹션 번호", "04 빈 화면 · 임팩트"
lo = D.layouts[L_COVER]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 3.68, span(8), 1.65,
                  54, G6, WHT, spc=-1.6, ls=1.04, prompt="발표 제목 (2줄 이내)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 5.5, span(7), 0.62,
                  12.5, G4, MUT, ls=1.4, prompt="부제 — 무엇을 바꿨고 결과가 무엇인지 한두 줄")
lo = D.layouts[L_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.68, CW, 0.95, 24, G6, WHT, spc=-0.3, ls=1.12,
                  prompt="결론을 한 문장으로 쓴 헤드라인 (최대 2줄, 수치 포함)")
lo = D.layouts[L_DIV]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 6.7, 2.05, CR - 6.7, 0.75, 40, G6, WHT, spc=-1.0, ls=1.0,
                  prompt="섹션 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 6.7, 2.85, CR - 6.7, 0.6, 12.5, G4, MUT, ls=1.45,
                  prompt="이 섹션에서 보여줄 것 1~2문장")

sc = D.scratch()
grid_statics(L_COVER)
grid_statics(L_DIV)
D.move_to_layout(text(sc, ML, 0.5, 4, 0.24, P([("mirafold", S(M5, 10, WHT, spc=0.2)), ("/serve", mo(10, MUT, spc=0.2))]),
                      wrap=False, check=False), L_COVER)
D.move_to_layout(text(sc, CR - 5, 0.53, 5, 0.2, P("DEV SUMMIT 2026  ·  SEOUL  ·  HALL B", mo(7.5, MUT, spc=0.8), a="r"),
                      wrap=False, check=False), L_COVER)
D.move_to_layout(line(sc, ML, 6.15, CR, 6.15, BOR, 0.75), L_COVER)
D.move_to_layout(text(sc, CR - 5, 0.38, 5, 0.2, P("SERVE 3.0  —  ENGINEERING DEEP DIVE", mo(7, MUT, spc=0.8), a="r"),
                      wrap=False, check=False), L_BODY)
for lname in (L_BODY, L_DIV, L_BLANK):
    footer_statics(lname)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def kicker(s, num, name, y=0.38):
    runs = [(num, mo(8, CY, spc=0.8)), ("  /  " + name, mo(8, MUT, spc=0.8))]
    lab(s, ML, y, 6, runs)


def src(s, line_):
    parts = line_.split("  //  ")
    runs = []
    for k, p_ in enumerate(parts):
        if k:
            runs.append(("   //   ", mo(7, NEU)))
        if ":" in p_[:7]:
            key, val = p_.split(":", 1)
            runs += [(key + ":", mo(7, TXT)), (val, mo(7, MUT))]
        else:
            runs.append((p_, mo(7, MUT)))
    text(s, ML, 6.66, CW - 0.8, 0.22, P(runs), wrap=False, check=False)


def body(title, sec, notes, source=None):
    s = D.slide(L_BODY, notes)
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.12))
    _check_fit(P(title, T_TITLE, ls=1.12), CW, 0.95, label="title")
    kicker(s, *sec)
    if source:
        src(s, source)
    return s


def readout_head(s, x, y, w, label="// READOUT"):
    lab(s, x, y, w, label, mo(8, CY, spc=0.8))


def hair(s, x1, y, x2, color=BOR, w=0.5):
    return line(s, x1, y, x2, y, color, w)


# ── 시그니처 모티프: 트레이스 스팬 레일 ─────────────────────────────────
# 가는 가로 막대(스팬)가 계단식으로 밀려 내려가는 트레이스 워터폴을 추상화한 장치.
# 표지(요청 1건 크리티컬 패스) · TL;DR(412 vs 198 실척) · 간지(발표 30분 전체 트레이스)
# · 인용(고객 실척) · 마무리(모든 스팬이 GA 선에서 끝남)에 변주해 반복한다.
DECK_T = [(0, .5), (.5, 1), (1.5, 1.5), (3, .5), (3.5, 2), (5.5, 2), (7.5, 2), (9.5, 2), (11.5, 2),
          (13.5, .5), (14, 2), (16, 1.5), (17.5, 1.5), (19, 2), (21, .5), (21.5, 2), (23.5, 2), (25.5, 1),
          (26.5, .5), (27, 3)]   # 장별 (시작 분, 길이 분) — 목차의 시간 배분과 같다
assert len(DECK_T) == 20 and DECK_T[-1][0] + DECK_T[-1][1] == 30
assert all(abs(a + d - DECK_T[i + 1][0]) < 1e-9 for i, (a, d) in enumerate(DECK_T[:-1]))


class _Rng:
    def __init__(self, seed):
        self.v = seed

    def __call__(self):
        self.v = (self.v * 1103515245 + 12345) & 0x7FFFFFFF
        return self.v / 0x7FFFFFFF


def rail(s, x, y, w, h, color, alpha=None):
    b = box(s, x, y, max(w, 0.03), h, fill=color, line=None)
    if alpha is not None and alpha < 0.999:
        set_fill(b, color, alpha=alpha)
    return b


def ghost_field(s, x0, x1, y0, y1, pitch, seed, h=0.045, a=(0.15, 0.6), color=NEU, avoid=(),
                gap=(0.3, 2.0), wl=(0.2, 2.6)):
    """배경 스팬 필드 — 행마다 간격·길이가 다른 가는 스팬. avoid=[(x0,y0,x1,y1)] 영역은 비운다."""
    r = _Rng(seed)
    y = y0
    while y + h <= y1 + 1e-6:
        t = x0 - r() * 1.2
        while True:
            t += gap[0] + r() * (gap[1] - gap[0])
            w_ = wl[0] + (r() ** 2) * (wl[1] - wl[0])
            if t >= x1:
                break
            xa, xb = max(t, x0), min(t + w_, x1)
            t += w_
            if xb - xa < 0.08 or any(xa < q[2] and xb > q[0] and y < q[3] and y + h > q[1] for q in avoid):
                continue
            f = ((xa + xb) / 2 - x0) / (x1 - x0)
            rail(s, xa, y, xb - xa, h, color, a[0] + (a[1] - a[0]) * f ** 1.5)
        y += pitch


def hide_master(s):
    """레이아웃 격자·푸터 숨김 — 색면·라이트 리듬 장 전용."""
    s._element.set("showMasterSp", "0")


def own_footer(s, line_c, txt_c, sub_c, num_c):
    line(s, ML, 7.0, CR, 7.0, line_c, 0.5)
    text(s, ML, 7.1, 6, 0.2, P([("MIRAFOLD DEV SUMMIT 2026", mo(7, txt_c, spc=0.6)),
                                ("   ·   T-07   ·   SERVE 3.0", mo(7, sub_c, spc=0.6))]), wrap=False, check=False)
    D.field_box(s.shapes, CR - 0.6, 7.09, 0.6, 0.2, mo(8, num_c, spc=0.4))


# 코드 하이라이트 ─────────────────────────────────────────────────────────
KW = {"from", "import", "for", "in", "True", "False", "None", "def", "return", "print"}
_TOK = re.compile(r'(#.*$)|("[^"]*")|(\b\d[\d_]*\b)|([A-Za-z_][A-Za-z_0-9]*)|(\s+)|(.)')


def _merge(runs):
    out = []
    for t, st in runs:
        if out and out[-1][1] is st:
            out[-1] = (out[-1][0] + t, st)
        else:
            out.append((t, st))
    return out


def hl_py(src_, sz):
    sK, sS, sN, sT, sC, sM, sP = mo(sz, VI, spc=0), mo(sz, CY, spc=0), mo(sz, VI, spc=0), mo(sz, TXT, spc=0), \
        mo(sz, MUT, spc=0), mo(sz, CY, spc=0), mo(sz, MUT, spc=0)
    runs = []
    for m in _TOK.finditer(src_):
        com, st, num, word, ws, other = m.groups()
        if com:
            mm = re.match(r"(#\s*)(\[\d\])(.*)", com)
            if mm:
                runs += [(mm.group(1), sC), (mm.group(2), sM)] + ([(mm.group(3), sC)] if mm.group(3) else [])
            else:
                runs.append((com, sC))
        elif st:
            runs.append((st, sS))
        elif num:
            runs.append((num, sN))
        elif word:
            runs.append((word, sK if word in KW else sT))
        elif ws:
            runs.append((ws, sT))
        else:
            runs.append((other, sP if other in "(){}[],:=." else sT))
    return _merge(runs) or [("", sT)]


def code_panel(s, x, y, w, h, fname, meta, lines, sz=10.5, lh=0.21, bands=(), gutter=None, num_color=NEU, x_code=0.62):
    """코드 블록 표면 + 파일 탭 + 줄번호 + 하이라이트 띠. lines = [[(text, st), ...], ...]"""
    node(s, x, y, w, h)
    lab(s, x + 0.18, y + 0.12, w / 2, fname, mo(8.5, TXT, spc=0.2))
    lab(s, x + w / 2, y + 0.13, w / 2 - 0.18, meta, mo(7.5, MUT, spc=0.4), a="r")
    hair(s, x, y + 0.42, x + w, BOR, 0.75)
    y0 = y + 0.58
    for (i0, i1, color, alpha) in bands:
        b = box(s, x + 0.012, y0 + i0 * lh, w - 0.024, (i1 - i0 + 1) * lh)
        set_fill(b, color, alpha=alpha)
    ex = Pt(lh * 72)
    nums = [P(str(i + 1), mo(sz - 1, num_color, spc=0), a="r", ls=ex) for i in range(len(lines))]
    text(s, x + 0.08, y0, 0.36, len(lines) * lh + 0.05, nums, check=False)
    if gutter:
        gp = [P(g or " ", mo(sz, {"+": CY, "-": VI}.get(g, MUT), spc=0), ls=ex) for g in gutter]
        text(s, x + 0.54, y0, 0.18, len(lines) * lh + 0.05, gp, check=False)
    text(s, x + x_code, y0, w - x_code - 0.15, len(lines) * lh + 0.05, [P(r, ls=ex) for r in lines], check=False)
    return y0


def chart_dark(ch, size=8.5, pl=None):
    chart_base(ch, size, MUT, face=M4, plot_layout=pl)


def bracket(s, x1, x2, y, label_, st, color=MUT):
    line(s, x1, y, x2, y, color, 0.75)
    line(s, x1, y, x1, y + 0.07, color, 0.75)
    line(s, x2, y, x2, y + 0.07, color, 0.75)
    w_ = text_fit_w([P(label_, st)]) + 0.16
    box(s, (x1 + x2) / 2 - w_ / 2, y - 0.11, w_, 0.22, fill=BG, paras=P(label_, st, a="c"), inset=0.02, inset_tb=0, check=False)


def dark_table_head(tb, cols, labels, aligns):
    for c, (t, a) in enumerate(zip(labels, aligns)):
        tb.cell(0, c, P(t, mo(7.5, MUT, spc=0.5), a=a), anchor="b", mb=0.06)
    tb.hline(0, MUT, 0.75)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 지연 곡선 데이터 모티프
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[레이아웃 01 표지 · 그리드] 시그니처 '트레이스 스팬 레일'의 표지 변주입니다. 위쪽 계단 두 줄은 요청 1건의 크리티컬 패스(회색 v2.4 412ms / 시안 v3.0 198ms, 같은 ms 눈금 실척)이고, 뒤의 가는 스팬 필드는 동시에 흐르는 다른 요청들입니다. 주제가 바뀌면 TRACE 표의 구간 값만 바꾸면 계단 길이가 따라 바뀝니다. 제목·부제는 플레이스홀더, 하단 메타 4칸은 발표자·일시·장소·빌드 버전. 격자(0.5in, 2in마다 진한 선)는 레이아웃에 들어 있습니다.")
fill_tf(s.shapes.title.text_frame, P("추론 지연을 절반으로,\nServe 3.0 아키텍처", S(G6, 54, WHT, spc=-1.6), ls=1.04))
fill_tf(s.placeholders[1].text_frame, P("prefill·decode 분리, KV 캐시 3계층, SLO 스케줄러로\n같은 GPU 64장에서 첫 토큰 p99를 412ms에서 198ms로 줄인 과정", S(G4, 12.5, MUT), ls=1.4))
lab(s, ML, 3.36, 6, [("// ", mo(9, CY)), ("SESSION T-07  ·  INFRA TRACK", mo(9, CY, spc=1.0))])
# 시그니처: 크리티컬 패스 계단 2줄(실척) + 배경 스팬 필드
KX = 11.2 / 412
xs = lambda ms: ML + KX * ms
RY, RP, RH, CO, ry = 1.28, 0.34, 0.13, 0.15, 1.08   # 행 시작·간격·막대 두께·시안 오프셋·눈금 y
avoid = [(0, 3.28, 8.4, 6.2), (0, 0, W, ry + 0.08)]
line(s, ML, ry, xs(420), ry, NEU, 0.75)
for ms in range(0, 421, 50):
    line(s, xs(ms), ry - (0.08 if ms % 100 == 0 else 0.045), xs(ms), ry, MUT, 0.5)
    if ms % 100 == 0 and min(abs(ms - 198), abs(ms - 412)) > 30:
        lab(s, xs(ms) - (0 if ms == 0 else 0.3), ry - 0.29, 0.6, "0 ms" if ms == 0 else str(ms), mo(7, MUT),
            a="l" if ms == 0 else "c")
y_end = RY + 5 * RP + CO + RH
for ms, c_, st in ((198, CY, mo(9, CY, spc=0.2)), (412, MUT, mo(9, TXT, spc=0.2))):
    line(s, xs(ms), ry, xs(ms), y_end, c_, 0.75, dash="dash")
    lab(s, xs(ms) - 0.5, ry - 0.31, 1.0, str(ms), st, a="c")
    avoid.append((xs(ms) - 0.07, ry, xs(ms) + 0.07, y_end + 0.1))
t24 = t30 = 0
for r_, (key, _, v) in enumerate(TRACE_V24):
    v3 = TRACE_V30[key]
    y = RY + r_ * RP
    rail(s, xs(t24), y, v * KX, RH, MUT, 0.6)
    c_ = rail(s, xs(t30), y + CO, v3 * KX, RH, CY)
    if key == "prefill.forward":
        glow(c_, CY, 6, 0.4)
    avoid += [(xs(t24) - 0.12, y - 0.05, xs(t24 + v) + 0.12, y + RH + 0.01),
              (xs(t30) - 0.12, y + CO - 0.01, xs(t30 + v3) + 0.12, y + CO + RH + 0.05)]
    if r_ < len(TRACE_V24) - 1:
        line(s, xs(t24 + v), y + RH, xs(t24 + v), y + RP, NEU, 0.5)
        line(s, xs(t30 + v3), y + CO + RH, xs(t30 + v3), y + RP + CO, CY3, 0.5)
    if key in ("scheduler.queue", "prefill.forward"):
        nm = "queue" if key == "scheduler.queue" else "prefill"
        lab(s, xs(t24 + v) + 0.08, y + RH / 2 - 0.1, 1.0, f"{nm} {v}ms", mo(7, MUT))
        lab(s, xs(t30 + v3) + 0.08, y + CO + RH / 2 - 0.1, 1.0, f"{nm} {v3}ms", mo(7, CY))
        avoid += [(xs(t24 + v), y - 0.06, xs(t24 + v) + 1.05, y + RH + 0.01),
                  (xs(t30 + v3), y + CO - 0.02, xs(t30 + v3) + 1.05, y + CO + RH + 0.05)]
    t24 += v
    t30 += v3
ghost_field(s, 0, W, 1.2, 6.0, 0.135, 7, h=0.05, a=(0.22, 0.9), avoid=avoid)
meta = [("// SPEAKER", "한지운 · 추론 플랫폼 팀 리드"), ("// DATE", "2026.12.09  14:20"),
        ("// ROOM", "Hall B · 30분"), ("// BUILD", "serve 3.0.0-rc2")]
for i, (k, v) in enumerate(meta):
    lab(s, cx(i * 3), 6.32, span(3), k, mo(7.5, MUT, spc=0.6))
    lab(s, cx(i * 3), 6.56, span(3), v, S(G4, 10.5, TXT) if i == 0 else mo(9.5, TXT, spc=0.2), h=0.24)

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 타임스탬프 인덱스
# ════════════════════════════════════════════════════════════════════
s = body("30분 동안 세 가지를 본다 — 무엇을 바꿨고, 얼마나 빨라졌고, 언제 쓸 수 있나",
         ("00", "AGENDA"),
         "[레이아웃 목차 · 타임스탬프] 기술 발표의 목차는 '발표 시간 인덱스'로 씁니다. 상단 막대는 30분 배분(구간 너비 = 분)이므로 시간을 바꾸면 막대 너비도 비례로 고치세요. 행은 시작 시각·섹션 번호·제목·포함 내용·쪽 번호 순.")
rows = [("00:00", "—", "TL;DR", "결과부터: 같은 GPU에서 첫 토큰 p99 −52%", "p.03", 3.0),
        ("03:00", "01", "아키텍처", "지연 분해, prefill·decode 분리, KV 캐시 3계층, SDK·설정 변경", "p.04", 10.5),
        ("13:30", "02", "벤치마크", "동시성별 지연 곡선, GPU당 처리량, 결과 표, 100만 토큰당 비용", "p.10", 7.5),
        ("21:00", "03", "롤아웃", "카나리 진행 현황, 2027년 로드맵, 베타 고객 사례", "p.15", 5.5),
        ("26:30", "—", "Q&A", "부록: 벤치마크 조건과 재현 방법(p.19)", "p.20", 3.5)]
assert sum(r[5] for r in rows) == 30
# 시간 배분 막대
bx, by = ML, 2.12
gap = 0.04
usable = CW - gap * (len(rows) - 1)
xx = bx
for i, r in enumerate(rows):
    w_ = usable * r[5] / 30
    box(s, xx, by, w_, 0.07, fill=NEU)
    lab(s, xx, by - 0.24, 1.0, r[0], mo(7.5, MUT))
    xx += w_ + gap
lab(s, CR - 1, by - 0.24, 1, "30:00", mo(7.5, MUT), a="r")
y0 = 2.55
hair(s, ML, y0, CR)
for i, (ts, n, t, d, pg, _) in enumerate(rows):
    y = y0 + i * 0.78
    lab(s, cx(0), y + 0.3, 1.0, ts, mo(10, MUT, spc=0.2))
    lab(s, cx(1) + 0.2, y + 0.3, 0.6, n, mo(10, CY if n != "—" else NEU, spc=0.2))
    text(s, cx(2), y + 0.21, span(3), 0.42, P(t, S(G5, 19, WHT if n != "—" else TXT, spc=-0.3)), check=False)
    text(s, cx(5) + 0.2, y + 0.27, span(5), 0.3, P(d, S(G4, 10.5, MUT)))
    lab(s, cx(11), y + 0.3, span(1), pg, mo(9.5, TXT, spc=0.2), a="r")
    hair(s, ML, y + 0.78, CR)
s.shapes[-1]  # noqa

# ════════════════════════════════════════════════════════════════════
# 03 TL;DR — 큰 숫자 1개 + 판독 표
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[레이아웃 04 빈 화면 · 쇼피스 — TL;DR] 결과 숫자 하나를 250pt로 먼저 보여 주는 장입니다(숫자 글로우는 덱 전체에서 이 장 하나). 아래 레일 두 줄은 시그니처 '트레이스 스팬 레일'의 실척 변주 — 막대 길이가 곧 ms이고 구간 경계는 p.05 트레이스의 스팬과 같습니다. 점선 상자는 줄어든 214ms. 하단 한 줄 판독은 지표 키(모노 소문자)–값–변화이며, 카드로 쪼개지 않습니다.")
lab(s, ML, 0.62, 4, [("// ", mo(9, CY)), ("TL;DR", mo(9, CY, spc=1.0))])
BIG = S(G6, 250, CY, spc=-8)
big = text(s, ML - 0.16, 0.78, 7.4, 3.6, P("198", BIG, ls=0.9), wrap=False, check=False)
tglow(big, CY, 6, 0.14)
wb = text_fit_w([P("198", BIG)])
lab(s, ML - 0.16 + wb + 0.08, 3.14, 1.4, "ms", S(G5, 44, CY, spc=-1), h=0.75)
rx = 8.35
lab(s, rx, 1.12, CR - rx, "ttft_p99  ·  MF-70B  ·  c=64", mo(8, MUT, spc=0.4))
text(s, rx, 1.36, CR - rx, 1.0, P([("412", S(G6, 60, MUT, spc=-2, strike=True)), (" ms", S(G5, 20, MUT))], ls=1.0),
     wrap=False, check=False)
text(s, rx, 2.42, CR - rx, 1.0, P([("−52", S(G6, 60, WHT, spc=-2)), ("%", S(G5, 30, WHT))], ls=1.0),
     wrap=False, check=False)
text(s, rx, 3.55, CR - rx, 0.5, P("API 하위 호환 — 업그레이드만으로 효과가 난다. 요청에 cache_key를 지정하면 프리픽스 재사용이 더해진다(p.08).",
                                  S(G4, 10, TXT), ls=1.4))
# 시그니처 변주: 실척 레일 2줄
X0 = ML + 0.72
KR = (CR - X0) / 412
xr = lambda ms: X0 + KR * ms
R1, R2, RHH = 4.62, 5.04, 0.3
lab(s, ML, R1 + 0.05, 0.7, "v2.4", mo(8, MUT))
lab(s, ML, R2 + 0.05, 0.7, "v3.0", mo(8, CY))
t24 = t30 = 0
for key, _, v in TRACE_V24:
    v3 = TRACE_V30[key]
    rail(s, xr(t24), R1, v * KR - 0.02, RHH, NEU)
    rail(s, xr(t30), R2, v3 * KR - 0.02, RHH, CY)
    if key in ("scheduler.queue", "prefill.forward"):
        nm = "queue" if key == "scheduler.queue" else "prefill"
        lab(s, xr(t24), R1 - 0.22, 2, f"{nm}  {v}", mo(7, MUT))
        lab(s, xr(t30), R2 + RHH + 0.04, 2, f"{nm}  {v3}", mo(7, CY))
    t24 += v
    t30 += v3
lab(s, CR - 1.2, R1 + 0.05, 1.12, "412 ms", mo(9, TXT), a="r")
box(s, xr(198), R2, xr(412) - xr(198), RHH, line=MUT, lw=0.75, dash="dash",
    paras=P("−214 ms  ·  −52%", mo(8.5, TXT, spc=0.2), a="c"), anchor="m", check=False)
lab(s, xr(186) - 1.28, R2 + 0.05, 1.2, "198 ms", mo(9, BG), a="r")
lab(s, ML, 5.66, CW, "막대 길이 = 지연 실척(ms)  ·  구간 = p.05 트레이스 스팬  ·  같은 GPU 64장 · MF-70B · 동시 요청 64 · 프롬프트 2,048 / 출력 256 토큰",
    mo(7.5, MUT, spc=0.2))
hair(s, ML, 6.02, CR)
runs = []
for i, (k, a_, b_, d_) in enumerate([("throughput_tok_s_gpu", "820", "1,510", "+84%"),
                                     ("slo_max_concurrency", "32", "128", "×4"),
                                     ("cost_per_1m_tok_krw", "860", "467", "−46%")]):
    if i:
        runs.append(("     //     ", mo(8.5, NEU)))
    runs += [(k + "  ", mo(8.5, MUT, spc=0)), (f"{a_} → {b_}  ", mo(8.5, TXT, spc=0)), (d_, mo(8.5, WHT, spc=0))]
lab(s, ML, 6.16, CW, runs, h=0.24)
lab(s, ML, 6.44, CW, "MF-70B · c=64 · 비용은 GPU 1장 시간당 2,540원 가정", mo(7, MUT, spc=0.2))

# ════════════════════════════════════════════════════════════════════
# 간지 공용
# ════════════════════════════════════════════════════════════════════
def divider(num, title, desc, items, notes, cyan=False):
    """간지 = 280pt 번호 + 발표 전체 트레이스(20행, DECK_T 실척). 이 섹션 장은 시안, 지금 장은 [ NOW ]."""
    s = D.slide(L_DIV, notes)
    pages = dict(items)
    now = int(items[0][0]) - 1
    if cyan:   # 색면 리듬 장
        bg(s, color=CY)
        hide_master(s)
        own_footer(s, NEU, BG, NEU, BG)
        c_off, a_off, c_on, c_now, c_pg, c_lab, c_num, c_k, c_t, c_d = BG, 0.16, BG, BG, BG, NEU, BG, BG, BG, NEU
    else:
        c_off, a_off, c_on, c_now, c_pg, c_lab, c_num, c_k, c_t, c_d = NEU, None, CY, VI, CY, TXT, WHT, CY, WHT, MUT
    X = lambda t: ML + CW * t / 30
    y0, p, h = 1.62, 0.245, 0.12
    lab(s, ML, 0.95, 4, [("// SECTION ", mo(8.5, c_k, spc=1.0)), (f"{num} / 03", mo(8.5, c_k, spc=1.0))])
    lab(s, ML, y0 - 0.25, 4, "trace  t-07.serve_v3", mo(7, c_lab if cyan else MUT, spc=0.3))
    lab(s, CR - 2, y0 - 0.25, 2, "00:00 → 30:00", mo(7, c_lab if cyan else MUT, spc=0.3), a="r")
    rail(s, ML, y0, CW, h, c_off, a_off)
    for i, (t0, d) in enumerate(DECK_T, 1):
        y = y0 + i * p
        pg = f"{i:02d}"
        on = pg in pages or i == now
        rail(s, X(t0) + 0.015, y, CW * d / 30 - 0.03, h, c_now if i == now else (c_on if on else c_off),
             None if on else a_off)
        if not on:
            continue
        runs = [("[ NOW ]", mo(7.5, c_now, spc=0.4))] if i == now else \
            [(f"p.{pg}  ", mo(7.5, c_pg, spc=0.2)), (pages[pg], S(G4, 8.5, c_lab))]
        lw_ = text_fit_w([P(runs)]) + 0.06
        if X(t0 + d) + 0.1 + lw_ <= CR:
            lab(s, X(t0 + d) + 0.08, y - 0.04, lw_, runs)
        else:
            lab(s, X(t0) - 0.08 - lw_, y - 0.04, lw_, runs, a="r")
    text(s, 0.3, 3.42, 6.0, 3.6, P(num, S(G3, 320, c_num, spc=-12), ls=0.85), wrap=False, check=False)
    ln_ = line(s, 6.7, 1.92, 7.6, 1.92, c_k, 2.0)
    if not cyan:
        glow(ln_, CY, 5, 0.35)
    fill_tf(s.shapes.title.text_frame, P(title, S(G6, 40, c_t, spc=-1.0)))
    fill_tf(s.placeholders[1].text_frame, P(desc, S(G4, 12.5, c_d), ls=1.45))
    return s


s = divider("01", "아키텍처", "412ms가 어디서 생기는지 먼저 쪼개고, 그 구간마다 v3.0이 무엇을 바꿨는지 본다.",
            [("05", "요청 1건의 412ms 분해"), ("06", "v3.0 시스템 구성"), ("07", "KV 캐시 3계층"),
             ("08", "SDK 호출 예시"), ("09", "serve.yaml 변경 diff")],
            "[레이아웃 03 간지 · 섹션 번호] 280pt 섹션 번호 + 시그니처 '발표 전체 트레이스' — 20행 스팬이 각 장의 발표 시각(DECK_T, 분 단위 실척)을 그리고, 이 섹션의 장만 시안, 지금 장은 바이올렛 [ NOW ]로 표시합니다. 라벨은 쪽 번호와 내용(목차 역할). 장을 더하거나 빼면 DECK_T와 items를 함께 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 05 트레이스 워터폴 — 지연 분해
# ════════════════════════════════════════════════════════════════════
s = body("첫 토큰 p99 지연 412ms 가운데 88%가 큐 대기(148ms)와 prefill(214ms) 두 구간에서 생긴다",
         ("01", "ARCHITECTURE"),
         "[레이아웃 트레이스 워터폴] 분산 트레이싱 화면을 도형으로 옮긴 원형입니다. 막대 x = 시작 시각, 너비 = 소요 시간(0.0114in/ms). 병목 구간 2개만 색(대기 바이올렛, 연산 시안), 나머지는 중립 회색. 구간 값을 바꾸면 막대 위치·길이와 우측 판독 수치를 함께 고치세요.",
         "src: mirafold 분산 트레이싱, 레퍼런스 워크로드 p99 요청 1건 (2026.10)  //  unit: ms  //  MF-70B, GPU 64장, 동시 요청 64")
X0T, X1T, TMAX = 3.3, 8.45, 450
tx = lambda ms: X0T + (X1T - X0T) * ms / TMAX
lab(s, ML, 1.98, 2, "SPAN", mo(7.5, MUT, spc=0.6))
RY0, RH = 2.32, 0.5
nrow = len(TRACE_V24) + 1
for k in range(0, TMAX + 1, 50):
    lab(s, tx(k) - 0.4, 1.98, 0.8, f"{k}" + ("ms" if k == TMAX else ""), mo(7.5, MUT), a="c")
    line(s, tx(k), 2.24, tx(k), RY0 + nrow * RH - 0.05, BOR, 0.5, dash="dash")
hair(s, ML, 2.24, X1T + 0.1, MUT, 0.75)
# root span
y = RY0
lab(s, ML, y + 0.06, 2.6, "POST /v1/generate", mo(9, WHT, spc=0))
lab(s, ML, y + 0.26, 2.6, "요청 전체 · TTFT", S(G4, 8.5, MUT))
box(s, tx(0), y + 0.17, tx(412) - tx(0), 0.16, fill=NEU)
lab(s, tx(412) + 0.08, y + 0.14, 1.0, "412ms", mo(9, WHT))
line(s, ML + 0.06, y + 0.46, ML + 0.06, RY0 + (nrow - 1) * RH + 0.25, BOR, 0.75)
t0 = 0
for i, (sid, kr, ms) in enumerate(TRACE_V24, 1):
    y = RY0 + i * RH
    line(s, ML + 0.06, y + 0.25, ML + 0.2, y + 0.25, BOR, 0.75)
    col = VI if sid == "scheduler.queue" else CY if sid == "prefill.forward" else NEU
    hot = col != NEU
    lab(s, ML + 0.28, y + 0.06, 2.4, sid, mo(8.5, TXT if hot else MUT, spc=0))
    lab(s, ML + 0.28, y + 0.26, 2.4, kr, S(G4, 8.5, MUT))
    bw_ = max(tx(t0 + ms) - tx(t0), 0.025)
    box(s, tx(t0), y + 0.14, bw_, 0.22, fill=col)
    lbl = [(f"{ms}ms", mo(8.5, col if hot else MUT))]
    if hot:
        lbl.append((f"  ·  {ms / 412 * 100:.0f}%", mo(8.5, col)))
    lab(s, tx(t0 + ms) + 0.08, y + 0.15, 1.6, lbl)
    t0 += ms
ly = RY0 + nrow * RH + 0.12
for k, (nm, c) in enumerate((("대기 wait", VI), ("연산 compute", CY), ("기타", NEU))):
    box(s, ML + k * 1.55, ly + 0.05, 0.1, 0.1, fill=c)
    lab(s, ML + k * 1.55 + 0.17, ly, 1.3, nm, mo(7.5, MUT))
rx = cx(8) + 0.3
rw = CR - rx
readout_head(s, rx, 1.98, rw)
text(s, rx - 0.04, 2.2, rw, 0.9, P("88%", S(G6, 54, WHT, spc=-1.5)), wrap=False, check=False)
text(s, rx, 3.12, rw, 0.4, [P("= queue 148 + prefill 214", mo(8.5, MUT, spc=0)), P("  / ttft_p99 412 ms", mo(8.5, MUT, spc=0))], check=False)
hair(s, rx, 3.66, CR)
lab(s, rx, 3.8, rw, "scheduler.queue  ·  148ms", mo(8.5, VI, spc=0))
text(s, rx, 4.04, rw, 0.68, P("decode 배치가 GPU를 점유하는 동안 새 요청의 prefill이 줄을 선다. 동시 요청 64에서 대기열 중앙값은 11건이다.", S(G4, 10, TXT), ls=1.38))
lab(s, rx, 4.86, rw, "prefill.forward  ·  214ms", mo(8.5, CY, spc=0))
text(s, rx, 5.1, rw, 0.68, P("2,048토큰을 매번 처음부터 계산한다. 프롬프트 토큰의 41%가 다른 요청과 겹치는데도 재사용하지 않는다.", S(G4, 10, TXT), ls=1.38))
hair(s, rx, 5.92, CR)
lab(s, rx, 6.02, rw, [("→ v3.0 대응  ", mo(8, MUT, spc=0)), ("큐 p.06  ·  prefill p.07", mo(8, TXT, spc=0))])

# ════════════════════════════════════════════════════════════════════
# 06 아키텍처 다이어그램
# ════════════════════════════════════════════════════════════════════
s = body("v3.0은 prefill과 decode를 서로 다른 GPU 풀로 나누고, 그 사이를 KV 캐시 3계층이 잇는다",
         ("01", "ARCHITECTURE"),
         "[레이아웃 아키텍처 다이어그램] 노드는 코드 블록 표면(#16181D, 1px 테두리, 4px 모서리), 연결선은 직교 직선만 씁니다. 요청·스트림 경로 = 시안 실선, KV 이동 = 바이올렛 점선, 제어 = 회색 점선. 활성 노드(이 장의 주인공) 1개만 시안 테두리 + 글로우. 풀 안 작은 사각형은 GPU 1장 = 1칸입니다.",
         "src: Serve 3.0 설계 문서 rev.12  //  GPU 64장 = prefill 16 + decode 48  //  로드 시간은 2,048토큰 프리픽스 기준")
MY = 2.95
NH = 1.0


def arch_node(x, y, w, h, tag, name, spec, new=False, active=False):
    paras = [P([("// " + tag, mo(7.5, MUT, spc=0.2))] + ([("  NEW", mo(7.5, VI, spc=0.4))] if new else []), sa=3),
             P(name, S(G6, 12, WHT), sa=2), P(spec, mo(8, MUT, spc=0))]
    n_ = node(s, x, y, w, h, ln=CY if active else BOR, lw=1.0 if active else 0.75, paras=paras, inset=0.14, inset_tb=0.12, check=False)
    if active:
        glow(n_, CY, 6, 0.35)
    return n_


xc, xg, xs, xp, xk = 0.6, 2.75, 5.1, 7.6, 10.3
wc, wg, ws_, wp, wk = 1.6, 1.8, 1.95, 2.15, CR - 10.3
arch_node(xc, MY - NH / 2, wc, NH, "client", "SDK · REST", "python · ts · go")
arch_node(xg, MY - NH / 2, wg, NH, "edge-gateway", "엣지 게이트웨이", "인증 · 레이트 리밋")
arch_node(xs, MY - NH / 2, ws_, NH, "scheduler", "SLO 스케줄러", "ttft_p99 ≤ 300ms", new=True, active=True)
PY0, PH_ = 2.2, 1.5
DY0 = 4.3
arch_node(xp, PY0, wp, PH_, "prefill-pool", "Prefill 풀", "GPU 16 · 노드 2", new=True)
arch_node(xp, DY0, wp, PH_, "decode-pool", "Decode 풀", "GPU 48 · 노드 6", new=True)
for (y_, n_, per) in ((PY0, 16, 8), (DY0, 48, 12)):
    for g in range(n_):
        r_, c_ = divmod(g, per)
        box(s, xp + 0.14 + c_ * 0.135, y_ + 0.86 + r_ * 0.135, 0.095, 0.095, fill=NEU)
# KV 캐시 컨테이너
node(s, xk, 2.2, wk, 3.6)
text(s, xk + 0.14, 2.32, wk - 0.28, 0.5, [P([("// kv-cache", mo(7.5, MUT, spc=0.2)), ("  NEW", mo(7.5, VI, spc=0.4))], sa=3),
                                         P("KV 캐시 3계층", S(G6, 12, WHT))], check=False)
tiers = [("L1  HBM", "1.8 TB", "로드 0.3ms · 토큰 24%", CY), ("L2  호스트 DRAM", "6.1 TB", "로드 2.1ms · 토큰 10%", CY2),
         ("L3  NVMe 풀", "256 TB", "로드 9.8ms · 토큰 4%", CY3)]
for i, (nm, cap, sp, c) in enumerate(tiers):
    ty_ = 2.98 + i * 0.92
    hair(s, xk + 0.14, ty_, xk + wk - 0.14, BOR, 0.5)
    box(s, xk + 0.14, ty_ + 0.15, 0.09, 0.09, fill=c)
    lab(s, xk + 0.3, ty_ + 0.1, wk - 0.4, nm, mo(8.5, TXT, spc=0))
    lab(s, xk + 0.3, ty_ + 0.32, wk - 0.4, cap, S(G6, 14, WHT), h=0.28)
    lab(s, xk + 0.3, ty_ + 0.62, wk - 0.4, sp, mo(7.5, MUT, spc=0))
# 연결선
for (x1, x2, t) in ((xc + wc, xg, "gRPC"), (xg + wg, xs, "요청"), (xs + ws_, xp, "배치")):
    line(s, x1, MY, x2, MY, CY, 1.25, tail="triangle")
    lab(s, x1, MY - 0.24, x2 - x1, t, mo(7, MUT, spc=0), a="c")
pcx = xp + wp / 2
line(s, pcx, PY0 + PH_, pcx, DY0, VI, 1.25, dash="dash", tail="triangle")
lab(s, pcx + 0.1, PY0 + PH_ + 0.12, 2.0, "KV 블록 · RDMA 400Gb/s", mo(7.5, VI, spc=0))
scx = xs + ws_ / 2
dcy = DY0 + PH_ / 2
line(s, scx, MY + NH / 2, scx, dcy, MUT, 0.75, dash="dash")
line(s, scx, dcy, xp, dcy, MUT, 0.75, dash="dash", tail="triangle")
lab(s, scx + 0.1, dcy - 0.26, 1.6, "decode 슬롯 배정", mo(7, MUT, spc=0))
for yy_, t in ((MY, "저장"), (dcy, "조회")):
    line(s, xp + wp, yy_, xk, yy_, VI, 1.0, dash="dash", head="triangle", tail="triangle")
    lab(s, xp + wp, yy_ - 0.24, xk - xp - wp, t, mo(7, VI, spc=0), a="c")
sy_ = 6.1
ccx = xc + wc / 2
line(s, pcx, DY0 + PH_, pcx, sy_, CY, 1.25)
line(s, pcx, sy_, ccx, sy_, CY, 1.25)
line(s, ccx, sy_, ccx, MY + NH / 2, CY, 1.25, tail="triangle")
box(s, 3.2, sy_ - 0.11, 1.75, 0.22, fill=BG, paras=P("토큰 스트림 (SSE)", mo(7.5, CY, spc=0), a="c"), inset=0.02, inset_tb=0, check=False)
lgx = xk - 0.1
for k, (nm, c, d) in enumerate((("요청·스트림", CY, None), ("KV 이동", VI, "dash"), ("제어", MUT, "dash"))):
    yy_ = 6.02 + k * 0.0
    x_ = lgx - 0.15 + k * 1.05
    line(s, x_, 6.12, x_ + 0.25, 6.12, c, 1.25, dash=d)
    lab(s, x_ + 0.3, 6.03, 0.7, nm, mo(7, MUT, spc=0))

# ════════════════════════════════════════════════════════════════════
# 07 KV 캐시 3계층 — 계층도 + 도넛
# ════════════════════════════════════════════════════════════════════
s = body("프롬프트 토큰의 38%를 다시 계산하지 않고 KV 캐시에서 읽어, prefill이 214ms에서 137ms로 줄었다",
         ("01", "ARCHITECTURE"),
         "[레이아웃 계층도 + 도넛] 좌측 막대 너비 = 계층 용량(로그 눈금), 색 = 도넛 조각과 같은 시안 명도 단계. 도넛은 네이티브 차트(우클릭 > 데이터 편집), 가운데 숫자는 텍스트 상자이므로 값이 바뀌면 함께 고치세요. 재계산(미적중)은 항상 점선 외곽선으로 둡니다.",
         "src: mfbench rag-v2, v3.0.0-rc2, c=64 (2026.11)  //  unit: TB, ms, % of prompt tokens  //  로드 = 2,048토큰 프리픽스 1건")
import math
lab(s, ML, 1.98, 3, "계층", mo(7.5, MUT, spc=0.6))
cols_x = (5.45, 6.55, 7.65)
for x_, t in zip(cols_x, ("용량", "로드", "토큰 비중")):
    lab(s, x_ - 1.0, 1.98, 1.0, t, mo(7.5, MUT, spc=0.6), a="r")
hair(s, ML, 2.24, cols_x[-1], MUT, 0.75)
tiers2 = [("L1", "HBM", 1.8, "0.3", 24, CY, BG), ("L2", "호스트 DRAM", 6.1, "2.1", 10, CY2, BG), ("L3", "NVMe 풀", 256, "9.8", 4, CY3, TXT)]
WMAXB, RP7 = 3.75, 0.78
for i, (code, nm, tb_, ms, pct, c, tc) in enumerate(tiers2):
    y = 2.42 + i * RP7
    wbar = WMAXB * math.log10(tb_ * 10) / math.log10(2560)
    box(s, ML, y, wbar, 0.56, fill=c, anchor="m", inset=0.12,
        paras=P([(code + "  ", S(M5, 9, tc, spc=0)), (nm, S(G5, 10, tc))]), check=False)
    lab(s, cols_x[0] - 1.0, y + 0.15, 1.0, f"{tb_:g} TB", mo(10, TXT, spc=0), a="r", h=0.26)
    lab(s, cols_x[1] - 1.0, y + 0.15, 1.0, f"{ms} ms", mo(10, TXT, spc=0), a="r", h=0.26)
    lab(s, cols_x[2] - 1.0, y + 0.15, 1.0, f"{pct}%", mo(10, c if c != CY3 else CY2, spc=0), a="r", h=0.26)
y = 2.42 + 3 * RP7
box(s, ML, y, WMAXB, 0.56, line=MUT, lw=0.75, dash="dash", anchor="m", inset=0.12,
    paras=P([("MISS  ", S(M5, 9, MUT, spc=0)), ("재계산", S(G5, 10, TXT))]), check=False)
lab(s, cols_x[0] - 1.0, y + 0.15, 1.0, "—", mo(10, MUT, spc=0), a="r", h=0.26)
lab(s, cols_x[1] - 1.0, y + 0.15, 1.0, "214 ms", mo(10, TXT, spc=0), a="r", h=0.26)
lab(s, cols_x[2] - 1.0, y + 0.15, 1.0, "62%", mo(10, MUT, spc=0), a="r", h=0.26)
hair(s, ML, 5.52, cols_x[-1])
text(s, ML, 5.62, cols_x[-1] - ML, 0.3, P([("겹치는 프리픽스 41% 중 38%p 적중", S(G5, 10.5, WHT)),
                                          ("  —  3%p는 24시간 축출 정책으로 놓쳤다.", S(G4, 9.5, MUT))]), check=False)
lab(s, ML, 5.98, 7.2, "막대 너비 = 클러스터 용량(로그 눈금)  ·  L3 로드 9.8ms도 재계산 214ms의 1/22", mo(7.5, MUT, spc=0.2))
lab(s, ML, 6.2, 7.2, "prefill 137ms = 214 × 0.62 + 전송 4ms", mo(7.5, MUT, spc=0.2))
# 도넛 — 히어로(지름 4.35in), 범례 대신 좌측 계층 표가 색·비중을 직접 읽어 준다
dd = 4.35
dx, dy = CR - dd, 1.98
cd = CategoryChartData()
cd.categories = [t[0] for t in TOKSRC]
cd.add_series("프롬프트 토큰 출처", [t[1] for t in TOKSRC], number_format='0"%"')
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dx), E(dy), E(dd), E(dd), cd)
ch = gf.chart
chart_dark(ch, 8, pl=(0.02, 0.02, 0.96, 0.96))
ser = ch.plots[0].series[0]
for i, (_, _, c) in enumerate(TOKSRC):
    pt = ser.points[i]
    fill_of(pt.format, c, line=BG, lw=2.5)
for el in ch._chartSpace.iter(qn("c:holeSize")):
    el.set("val", "72")
for el in ch._chartSpace.iter(qn("c:firstSliceAng")):
    el.set("val", "0")
vary = ch._chartSpace.find(".//" + qn("c:varyColors"))
if vary is not None:
    vary.set("val", "1")
chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
text(s, dx, dy + dd / 2 - 0.86, dd, 1.25, P("38%", S(G6, 84, CY, spc=-3), a="c"), wrap=False, check=False)
text(s, dx, dy + dd / 2 + 0.42, dd, 0.4, [P("캐시에서 읽은", S(G4, 9.5, MUT), a="c"), P("프롬프트 토큰", S(G4, 9.5, MUT), a="c")], check=False)

# ════════════════════════════════════════════════════════════════════
# 08 코드 블록 — SDK 호출
# ════════════════════════════════════════════════════════════════════
s = body("기존 호출에 두 줄을 더하면 된다 — cache_key로 프리픽스를 공유하고, slo로 지연 예산을 알린다",
         ("01", "ARCHITECTURE"),
         "[레이아웃 코드 블록 + 주석] 코드는 한 텍스트 상자에 줄마다 한 문단(Geist Mono 10.5pt, 줄 간격 고정 15pt)이라 줄을 고쳐도 줄번호와 맞습니다. 색은 키워드 바이올렛 · 문자열 시안 · 주석 회색 · 나머지 흰색 네 가지만. 강조 줄 띠(시안 7% 투명)는 위치를 줄 번호에 맞춰 옮기세요.",
         "src: mirafold Python SDK 3.0.0rc2  //  v2.4 호출 코드는 수정 없이 동작")
CODE = ['from mirafold import Serve', '', 'client = Serve(region="kr-central-1")', '',
        'stream = client.generate(', '    model="mf-70b",', '    prompt=build_prompt(doc, question),',
        '    max_tokens=256,', '    cache_key="policy-kb/v7",      # [1]', '    slo={"ttft_p99_ms": 300},      # [2]',
        '    stream=True,', ')', '', 'for tok in stream:', '    print(tok.text, end="")', '',
        'print(stream.metrics)              # [3]']
CW_ = span(7)
code_panel(s, ML, 1.98, CW_, 4.48, "generate.py", "python  ·  mirafold 3.0", [hl_py(l_, 10.5) for l_ in CODE],
           sz=10.5, lh=0.208, bands=[(8, 9, CY, 0.08)])
rx = cx(7) + 0.35
rw = CR - rx
ann = [("[1]", "cache_key", "같은 키를 가진 요청끼리 프리픽스 KV 블록을 공유한다. 블록은 L1→L3로 내려가며 24시간 뒤 축출된다."),
       ("[2]", "slo", "스케줄러가 TTFT 예산이 가장 급한 요청부터 prefill에 넣는다. 지정하지 않으면 클러스터 기본값 300ms."),
       ("[3]", "stream.metrics", "응답마다 서버 측 계측값을 돌려준다.")]
yy = 1.98
for i, (k, nm, d) in enumerate(ann):
    lab(s, rx, yy, rw, [(k + "  ", mo(9, CY, spc=0)), (nm, mo(9, WHT, spc=0))])
    hgt = _check_fit(P(d, S(G4, 10.5, TXT), ls=1.4), rw, 5) / 72 + 0.04
    text(s, rx, yy + 0.28, rw, hgt, P(d, S(G4, 10.5, TXT), ls=1.4))
    yy += 0.28 + hgt + 0.14
    if i == 2:
        node(s, rx, yy - 0.04, rw, 0.62, inset=0.12, inset_tb=0.08, paras=[
            P([("ttft_ms", mo(8.5, MUT, spc=0)), ("=187  ", mo(8.5, WHT, spc=0)), ("queue_ms", mo(8.5, MUT, spc=0)), ("=19", mo(8.5, WHT, spc=0))], ls=1.3),
            P([("kv_hit_tier", mo(8.5, MUT, spc=0)), ("=", mo(8.5, WHT, spc=0)), ('"L1"', mo(8.5, CY, spc=0)), ("  reused_tokens", mo(8.5, MUT, spc=0)), ("=778", mo(8.5, WHT, spc=0))], ls=1.3)],
            anchor="m", check=False)
        yy += 0.72
    else:
        hair(s, rx, yy - 0.07, CR)
text(s, rx, 5.95, rw, 0.45, P("두 인자는 선택 사항이다. 넣지 않아도 v3.0 서버에서 큐 대기 단축 효과는 그대로 난다.", S(G4, 9.5, MUT), ls=1.38))

# ════════════════════════════════════════════════════════════════════
# 09 설정 diff + 효과 표
# ════════════════════════════════════════════════════════════════════
s = body("설정 변경은 serve.yaml 세 블록 — TTFT 214ms 단축과 100만 토큰당 393원 절감이 모두 여기서 나온다",
         ("01", "ARCHITECTURE"),
         "[레이아웃 diff + 효과 표] 좌측은 diff 형식 코드 블록(삭제 줄 바이올렛 띠 10%, 추가 줄 시안 띠 7%), 우측은 변경 블록 A·B·C별 효과를 적은 네이티브 표입니다. 표의 지연 합계(−214ms)와 비용 합계(−393원)가 p.13·p.14 수치와 같아야 합니다.",
         "src: serve.yaml v2.4.7 → v3.0.0-rc2  //  unit: ms(TTFT p99), 원(출력 100만 토큰당)  //  MF-70B, c=64")
DIFF = [(" ", "model: mf-70b"), (" ", "gpus: 64"), ("-", "scheduler: fifo"), ("+", "scheduler: slo_aware"),
        ("+", "  ttft_p99_ms: 300"), ("-", "pools: { unified: 64 }"), ("+", "pools:"), ("+", "  prefill: 16"),
        ("+", "  decode: 48"), ("+", "  kv_transfer: rdma"), ("-", "kv_cache: { tiers: [hbm], dtype: fp16 }"),
        ("+", "kv_cache:"), ("+", "  tiers: [hbm, dram, nvme]"), ("+", "  dtype: fp8"), ("+", "  prefix_reuse: true")]


def hl_yaml(mark, t, sz):
    base = TXT if mark != "-" else MUT
    m_ = re.match(r"(\s*)([\w_]+)(:)(.*)", t)
    if not m_:
        return [(t, mo(sz, base, spc=0))]
    ind, key, colon, val = m_.groups()
    vcol = MUT if mark == "-" else (CY if mark == "+" else TXT)
    return _merge([(ind, mo(sz, base, spc=0)), (key, mo(sz, base, spc=0)), (colon, mo(sz, MUT, spc=0))] +
                  ([(val, mo(sz, vcol, spc=0))] if val else []))


bands = []
for i, (m_, _) in enumerate(DIFF):
    if m_ == "-":
        bands.append((i, i, VI, 0.12))
    elif m_ == "+":
        bands.append((i, i, CY, 0.07))
DW = span(6) + 0.1
y0d = code_panel(s, ML, 1.98, DW, 4.48, "serve.yaml", "diff  v2.4.7 → v3.0.0-rc2", [hl_yaml(m_, t, 10) for m_, t in DIFF],
                 sz=10, lh=0.24, bands=bands, gutter=[m_.strip() for m_, _ in DIFF], x_code=0.8)
for code, i0, i1 in (("A", 2, 4), ("B", 5, 9), ("C", 10, 14)):
    lab(s, ML + DW - 0.4, y0d + i0 * 0.24 + 0.02, 0.25, code, S(M5, 9, TXT, spc=0), a="r")
rx = cx(6) + 0.45
rw = CR - rx
cols = [0.3, rw - 0.3 - 1.55 - 0.85, 1.55, 0.85]
rh = [0.34, 0.5, 0.5, 0.5, 0.5, 0.5, 0.42, 0.56]
tb = Table(s, rx, 1.98, cols, rh)
dark_table_head(tb, 4, ["", "변경", "TTFT p99", "비용"], ["l", "l", "r", "r"])
EFF = [("A", "scheduler: slo_aware", "큐 대기", "−126ms", "−38원"),
       ("B", "pools 분리 16 / 48", "TPOT p99 61→44", "±0", "−176원"),
       ("B", "kv_transfer: rdma", "prefill 전송", "+4ms", "+24원"),
       ("C", "tiers + prefix_reuse", "prefill·조회", "−90ms", "−129원"),
       ("C", "dtype: fp8", "KV 용량 ×2", "±0", "−74원"),
       ("", "기타 (스트림 플러시)", "", "−2ms", "—")]
assert -126 + 4 - 90 - 2 == -214 and -38 - 176 + 24 - 129 - 74 == -393
for r, (code, ch_, sub, lat, cost) in enumerate(EFF, 1):
    tb.cell(r, 0, P(code, S(M5, 9, TXT, spc=0)))
    tb.cell(r, 1, [P(ch_, mo(8.5, TXT, spc=0), ls=1.2)] + ([P(sub, S(G4, 8.5, MUT), ls=1.2)] if sub else []))
    tb.cell(r, 2, P(lat, mo(10, CY if lat.startswith("−") else MUT, spc=0), a="r"))
    tb.cell(r, 3, P(cost, mo(10, VI if cost == "−176원" else TXT, spc=0), a="r"))
    tb.hline(r, BOR, 0.5)
R_ = len(EFF) + 1
tb.cell(R_, 0, P("Σ", S(M5, 10, WHT, spc=0)))
tb.cell(R_, 1, P("합계", S(G6, 10.5, WHT)))
tb.cell(R_, 2, [P("−214ms", S(M5, 11, CY, spc=0), a="r"), P("412 → 198", mo(7.5, MUT, spc=0), a="r")])
tb.cell(R_, 3, [P("−393원", S(M5, 11, WHT, spc=0), a="r"), P("860 → 467", mo(7.5, MUT, spc=0), a="r")])
tb.hline(R_ - 1, MUT, 0.75)
for c in range(4):
    tb.fill(R_, c, SUR)
tb.finalize()
text(s, rx, 5.98, rw, 0.42, P("TTFT에 영향이 없는 B·C 일부는 처리량을 올려 비용으로 돌아온다(p.12, p.14).", S(G4, 9.5, MUT), ls=1.38))

# ════════════════════════════════════════════════════════════════════
# 10 간지 02
# ════════════════════════════════════════════════════════════════════
s = divider("02", "벤치마크", "v2.4와 v3.0을 같은 GPU 64장, 같은 워크로드로 동시 요청 8~256 구간에서 비교했다.",
            [("11", "동시성별 TTFT p99 곡선"), ("12", "모델별 GPU당 처리량"), ("13", "결과 요약 표"), ("14", "100만 토큰당 비용 분해")],
            "[색면 리듬 장 · 간지] 두 번째 간지는 시안 풀블리드로 다크 장의 연속을 끊습니다. 레이아웃 격자·푸터는 숨기고(showMasterSp=0) 슬라이드 자체 푸터를 씁니다. 색면 위에서는 모든 요소를 #0C0D10 한 색으로, 비활성 스팬은 16% 불투명도. 색면 간지는 덱당 1장만.", cyan=True)

# ════════════════════════════════════════════════════════════════════
# 11 지연 곡선 — 네이티브 라인 차트
# ════════════════════════════════════════════════════════════════════
s = body("첫 토큰 p99 300ms를 지키는 최대 동시 요청이 32에서 128로 네 배가 됐다",
         ("02", "BENCHMARK"),
         "[레이아웃 라인 차트 + 판독] 네이티브 라인 차트(우클릭 > 데이터 편집). v3.0 시안 2.25pt + 약한 글로우, v2.4 회색 1.5pt, 직선 세그먼트만. 선 아래 페이드 면적·SLO 점선·끝 라벨·교차점 표시는 도형이므로 값을 바꾸면 위치를 함께 맞추세요(점 x = 플롯 왼쪽 + 폭/6 × (i+0.5)).",
         "src: mfbench rag-v2, 각 단계 30분 × 3회 중앙값 (2026.11)  //  unit: ms  //  x축 = 동시 요청 수(2배 간격)  //  MF-70B, GPU 64장")
lab(s, ML, 1.98, 6, [("TTFT p99", S(G6, 12, WHT)), ("   동시 요청 수별, ms", S(G4, 10, MUT))], h=0.26)
CX, CY_, CWd, CH = ML, 2.35, span(8), 4.1
PL = (0.07, 0.04, 0.84, 0.84)
VMAX = 1600
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY_ + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X0 + W0 / 6 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - v / VMAX)
area_under(s, [(px_(i), py_(v)) for i, v in enumerate(LAT_V30)], py_(0), CY, 0.2, 0.0)
cd = CategoryChartData()
cd.categories = CONC
cd.add_series("v2.4", LAT_V24)
cd.add_series("v3.0", LAT_V30)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY_), E(CWd), E(CH), cd)
ch = gf.chart
chart_dark(ch, 8.5, pl=PL)
va = ch.value_axis
axis_style(va, MUT, 8, face=M4)
va.maximum_scale, va.minimum_scale, va.major_unit = VMAX, 0, 400
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '#,##0', False
axis_style(ch.category_axis, MUT, 8.5, line=BOR, lw=0.75, face=M4)
for k, (col, w_) in enumerate(((MUT, 1.5), (CY, 2.25))):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w_)
    sr.marker.style = XL_MARKER_STYLE.NONE
    if k == 1:
        ser_glow(sr, CY, 4, 0.3)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
line(s, X0, py_(300), X0 + W0, py_(300), VI, 0.75, dash="dash")
lab(s, X0 + 0.08, py_(300) - 0.24, 1.6, "SLO  ttft_p99 ≤ 300", mo(7.5, VI, spc=0))
for i, v, c in ((2, LAT_V24[2], MUT), (4, LAT_V30[4], CY)):
    line(s, px_(i), py_(v), px_(i), py_(0), c, 0.5, dash="dash")
    dot(s, px_(i), py_(v), 0.12, BG, ln=c, lw=1.5)
lab(s, px_(2) - 1.2, py_(262) - 0.3, 1.1, "32  ·  262ms", mo(8, TXT, spc=0), a="r")
lab(s, px_(4) + 0.12, py_(286) + 0.04, 1.15, "128  ·  286ms", mo(8, CY, spc=0))
lab(s, px_(3) - 0.62, py_(412) - 0.24, 0.55, "412", mo(8, MUT, spc=0), a="r")
lab(s, px_(3) + 0.06, py_(198) + 0.02, 0.6, "198", mo(8, CY, spc=0))
lab(s, px_(5) - 1.35, py_(1540) - 0.08, 1.25, [("v2.4  ", mo(8.5, MUT, spc=0)), ("1,540", mo(8.5, TXT, spc=0))], a="r")
lab(s, px_(5) + 0.1, py_(520) - 0.1, 1.2, [("v3.0  ", mo(8.5, CY, spc=0)), ("520", mo(8.5, CY, spc=0))])
rx = cx(8) + 0.35
rw = CR - rx
readout_head(s, rx, 1.98, rw)
text(s, rx - 0.04, 2.2, rw, 0.95, P("×4", S(G6, 60, WHT, spc=-1.5)), wrap=False, check=False)
lab(s, rx, 3.2, rw, [("slo_max_concurrency  ", mo(8.5, MUT, spc=0)), ("32 → 128", mo(8.5, WHT, spc=0))])
hair(s, rx, 3.55, CR)
items = ["레퍼런스 동시성 64에서 412ms → 198ms(−52%).",
         "v2.4는 64에서 큐 대기가 지연의 36%를 차지하고, 256에서는 1.5초까지 치솟는다.",
         "v3.0은 prefill 풀이 분리돼 256에서도 520ms. 같은 SLO로 받을 수 있는 트래픽이 늘어 비용이 내려간다(p.14)."]
yy = 3.7
for t in items:
    hgt = _check_fit(P(t, S(G4, 10, TXT), ls=1.38, bullet="–"), rw, 5) / 72 + 0.04
    text(s, rx, yy, rw, hgt, P(t, S(G4, 10, TXT), ls=1.38, bullet="–"))
    yy += hgt + 0.12

# ════════════════════════════════════════════════════════════════════
# 12 처리량 — 스몰 멀티플 막대 4개
# ════════════════════════════════════════════════════════════════════
s = body("GPU당 처리량은 모델이 클수록 더 크게 늘었다 — 8B는 1.69배, 70B는 1.84배, MoE 141B는 2.02배",
         ("02", "BENCHMARK"),
         "[레이아웃 스몰 멀티플] 모델마다 축이 다른 네이티브 막대 차트 4개를 나란히 둡니다(규모가 달라도 비율 비교가 됩니다). v2.4 중립 회색(#3A3D45), v3.0 밝은 회색(#8A8F9A), 레퍼런스 모델(MF-70B)의 v3.0 막대·배율만 시안 — 시안은 한 모델에만 씁니다. 차트를 늘리거나 줄일 때는 4개 크기를 같게 유지하세요.",
         "src: mfbench rag-v2, 동시 요청 64, 출력 토큰 기준 (2026.11)  //  unit: tokens/s per GPU  //  차트마다 세로축 범위가 다름")
lab(s, ML, 1.98, 7, [("GPU당 출력 처리량", S(G6, 12, WHT)), ("   tokens/s, 동시 요청 64", S(G4, 10, MUT))], h=0.26)
sm_x0, sm_w, sm_gap = ML, 1.92, 0.2
for k, (nm, a, b) in enumerate(THRU):
    x_ = sm_x0 + k * (sm_w + sm_gap)
    ref = nm == "MF-70B"
    lab(s, x_, 2.45, sm_w, nm, mo(9, WHT if ref else TXT, spc=0.2))
    hair(s, x_, 2.72, x_ + sm_w, CY if ref else BOR, 0.75)
    cd = CategoryChartData()
    cd.categories = ["v2.4", "v3.0"]
    cd.add_series(nm, [a, b], number_format="#,##0")
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(x_), E(2.85), E(sm_w), E(2.45), cd)
    ch = gf.chart
    chart_dark(ch, 8, pl=(0.06, 0.13, 0.88, 0.75))
    axis_style(ch.value_axis, visible=False)
    ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = b * 1.08, 0
    axis_style(ch.category_axis, MUT, 8, line=BOR, lw=0.75, face=M4)
    pl = ch.plots[0]
    pl.gap_width = 60
    sr = pl.series[0]
    fill_of(sr.format, NEU)
    fill_of(sr.points[1].format, CY if ref else MUT)
    dl = sr.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = "#,##0", False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.color.rgb = Pt(8.5), rgb(TXT)
    for bp in sr._element.iter(qn("a:bodyPr")):
        bp.set("wrap", "none")
    chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
    lab(s, x_, 5.42, sm_w, f"×{b / a:.2f}", S(G6, 24, CY if ref else WHT, spc=-0.6), h=0.42)
    lab(s, x_, 5.88, sm_w, f"{a:,} → {b:,}", mo(8, MUT, spc=0))
rx = cx(9) + 0.1
rw = CR - rx
readout_head(s, rx, 2.45, rw, "// WHY")
hair(s, rx, 2.72, CR, BOR, 0.75)
expl = [("메모리 대역폭", "decode는 연산보다 메모리에 묶인다. FP8 KV로 GPU당 동시 시퀀스가 두 배가 되면서, KV가 큰 모델일수록 배치 확대 효과가 커진다."),
        ("MoE", "전문가 라우팅 탓에 prefill 비중이 커서 P/D 분리 효과가 가장 크다.")]
yy = 2.86
for k, d in expl:
    lab(s, rx, yy, rw, k, S(G6, 10.5, WHT))
    hgt = _check_fit(P(d, S(G4, 9.5, TXT), ls=1.4), rw, 5) / 72 + 0.04
    text(s, rx, yy + 0.26, rw, hgt, P(d, S(G4, 9.5, TXT), ls=1.4))
    yy += 0.26 + hgt + 0.18

# ════════════════════════════════════════════════════════════════════
# 13 결과 요약 표
# ════════════════════════════════════════════════════════════════════
s = body("MF-70B·동시 요청 64에서 지연은 18~52% 줄고, 처리량은 84% 늘고, 비용은 46% 내려갔다",
         ("02", "BENCHMARK"),
         "[레이아웃 벤치마크 결과 표] 네이티브 표 전폭. 지표 키는 모노 소문자, 수치는 모노 우측 정렬, 그룹(지연·처리량·비용) 경계는 0.75pt 회색 룰. 이 장의 결론 행 하나만 표면 틴트 + 시안. 우측 막대는 변화율 크기(도형, 100% = 1.1in)이므로 값을 바꾸면 길이도 고치세요.",
         "src: mfbench rag-v2, v2.4.7 vs v3.0.0-rc2, 각 30분 × 3회 중앙값 (2026.11)  //  비용 = GPU 1장 시간당 2,540원 ÷ 시간당 출력 토큰")
cols = [1.05, 2.15, 3.7, 0.8, 1.05, 1.05, 0.95, CW - (1.05 + 2.15 + 3.7 + 0.8 + 1.05 + 1.05 + 0.95)]
rows_h = [0.36] + [0.52] * 7
tb = Table(s, ML, 1.98, cols, rows_h)
dark_table_head(tb, 8, ["구분", "지표", "정의", "단위", "v2.4", "v3.0", "변화", "변화율"], ["l", "l", "l", "l", "r", "r", "r", "l"])
BT = [("지연", "ttft_p50", "첫 토큰까지 시간, 중앙값", "ms", 236, 118),
      ("", "ttft_p99", "첫 토큰까지 시간, 99번째 백분위", "ms", 412, 198),
      ("", "tpot_p50", "출력 토큰 사이 간격, 중앙값", "ms", 38, 31),
      ("", "tpot_p99", "출력 토큰 사이 간격, 99번째 백분위", "ms", 61, 44),
      ("처리량", "throughput", "GPU 1장당 출력 토큰", "tok/s", 820, 1510),
      ("", "slo_concurrency", "TTFT p99 300ms 이내 최대 동시 요청", "요청", 32, 128),
      ("비용", "cost_1m", "출력 100만 토큰당 GPU 비용", "원", 860, 467)]
for r, (g, k, d, u, a, b) in enumerate(BT, 1):
    hot = k == "ttft_p99"
    pct = (b - a) / a * 100
    dl_ = "×4" if k == "slo_concurrency" else f"{'+' if pct > 0 else '−'}{abs(pct):.0f}%"
    tb.cell(r, 0, P(g, S(G6, 10, WHT)))
    tb.cell(r, 1, P(k, mo(9.5, CY if hot else TXT, spc=0)))
    tb.cell(r, 2, P(d, S(G4, 10, TXT if hot else MUT)))
    tb.cell(r, 3, P(u, mo(8.5, MUT, spc=0)))
    tb.cell(r, 4, P(f"{a:,}", mo(10.5, MUT, spc=0), a="r"))
    tb.cell(r, 5, P(f"{b:,}", mo(10.5, WHT, spc=0), a="r"))
    tb.cell(r, 6, P(dl_, mo(10.5, CY if hot else TXT, spc=0), a="r"))
    tb.cell(r, 7, P("", mo(8, MUT)))
    tb.hline(r, MUT if r in (4, 6) else BOR, 0.75 if r in (4, 6) else 0.5)
    if hot:
        for c in range(8):
            tb.fill(r, c, SUR2)
tb.finalize()
for r, (g, k, d, u, a, b) in enumerate(BT, 1):
    x_, y_, w_, h_ = tb.cell_xy(r, 7)
    if k == "slo_concurrency":
        box(s, x_ + 0.15, y_ + h_ / 2 - 0.045, w_ - 0.3, 0.09, fill=NEU)
        lab(s, x_ + 0.15, y_ + h_ / 2 + 0.06, w_ - 0.3, "+300% (축 넘침)", mo(7, MUT, spc=0), a="r")
        continue
    pct = abs(b - a) / a
    box(s, x_ + 0.15, y_ + h_ / 2 - 0.045, 1.1 * pct, 0.09, fill=CY if k == "ttft_p99" else NEU)
lab(s, ML, 6.28, 8, "변화율 막대: 100% = 1.1in  ·  지연·비용은 감소, 처리량은 증가가 개선", mo(7.5, MUT, spc=0.2))

# ════════════════════════════════════════════════════════════════════
# 14 비용 워터폴 — 네이티브 누적 막대
# ════════════════════════════════════════════════════════════════════
s = body("100만 토큰당 비용은 860원에서 467원으로 46% 내려갔고, 가장 큰 몫은 prefill·decode 분리(−176원)다",
         ("02", "BENCHMARK"),
         "[레이아웃 워터폴] 네이티브 누적 막대(투명 기준 계열 + 합계·감소·증가 계열). 시작 합계 회색, 끝 합계 시안, 최대 요인 1개만 바이올렛, 나머지 감소는 외곽선만. 값 라벨·점선 커넥터·브래킷은 도형이므로 데이터 편집 후 위치를 맞추세요.",
         "src: Serve 비용 모델 v3, mfbench rag-v2 c=64 (2026.11)  //  unit: 원 / 출력 100만 토큰  //  GPU 1장 시간당 2,540원 가정")
lab(s, ML, 1.98, 7, [("100만 토큰당 GPU 비용", S(G6, 12, WHT)), ("   v2.4 → v3.0, 원", S(G4, 10, MUT))], h=0.26)
wcats = ["v2.4"] + [n for n, _ in WF] + ["v3.0"]
lv = [860]
for _, v in WF:
    lv.append(lv[-1] + v)
base_, tot_, dn_, up_ = [0], [860], [0], [0]
for i, (_, v) in enumerate(WF):
    prev, cur = lv[i], lv[i + 1]
    base_.append(min(prev, cur)); tot_.append(0)
    dn_.append(-v if v < 0 else 0); up_.append(v if v > 0 else 0)
base_.append(0); tot_.append(467); dn_.append(0); up_.append(0)
cd = CategoryChartData()
cd.categories = wcats
for nm, v in (("기준", base_), ("합계", tot_), ("감소", dn_), ("증가", up_)):
    cd.add_series(nm, v)
CX, CY_, CWd, CH = ML, 2.4, span(8), 3.95
PL = (0.0, 0.1, 1.0, 0.78)
WMAX = 1000
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY_), E(CWd), E(CH), cd)
ch = gf.chart
chart_dark(ch, 8.5, pl=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = WMAX, 0
axis_style(ch.category_axis, MUT, 8.5, line=BOR, lw=0.75, face=M4)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 50, 100
sb, st_, sd, su = pl.series
fill_of(sb.format, None)
fill_of(st_.format, NEU)
fill_of(st_.points[6].format, CY)
fill_of(sd.format, None, line=MUT, lw=0.75)
fill_of(sd.points[1].format, VI)
fill_of(su.format, BOR, line=MUT, lw=0.75, dash="dash")
chart_fonts(ch, ea="Pretendard", latin="Geist Mono")
cc, bw_, vy_, (PX, PY, PW, PH) = bar_geom(CX, CY_, CWd, CH, PL, 7, 50, WMAX)
for i in range(6):
    line(s, cc(i) + bw_ / 2, vy_(lv[i]), cc(i + 1) - bw_ / 2, vy_(lv[i]), MUT, 0.5, dash="dash")
wl = [("860", MUT, 860)] + [(f"{'+' if v > 0 else '−'}{abs(v)}", VI if i == 0 else TXT, max(lv[i], lv[i + 1])) for i, (_, v) in enumerate(WF)] + [("467", CY, 467)]
for i, (t, c, top) in enumerate(wl):
    lab(s, cc(i) - 0.5, vy_(top) - 0.26, 1.0, t, S(M5, 10, c, spc=0), a="c")
bracket(s, cc(1) - bw_ / 2, cc(4) + bw_ / 2, vy_(860) - 0.5, "절감 −417", mo(8.5, TXT, spc=0))
rx = cx(8) + 0.35
rw = CR - rx
readout_head(s, rx, 1.98, rw)
text(s, rx - 0.04, 2.2, rw, 0.95, P("42%", S(G6, 60, WHT, spc=-1.5)), wrap=False, check=False)
text(s, rx, 3.15, rw, 0.42, P("총 절감 417원 가운데 P/D 분리(−176원)가 차지하는 몫", S(G4, 10, MUT), ls=1.35))
hair(s, rx, 3.72, CR)
node(s, rx, 3.88, rw, 1.0, inset=0.14, inset_tb=0.1, anchor="m", paras=[
    P([("  860 ", mo(9, TXT, spc=0)), ("− 417 ", mo(9, CY, spc=0)), ("+ 24 ", mo(9, VI, spc=0)), ("= 467", mo(9, WHT, spc=0))], ls=1.5),
    P([("  467 / 860 = 0.543", mo(9, MUT, spc=0))], ls=1.5),
    P([("  → ", mo(9, MUT, spc=0)), ("−46%", mo(9, CY, spc=0))], ls=1.5)], check=False)
text(s, rx, 5.05, rw, 0.9, P("RDMA 전송(+24원)은 prefill과 decode가 다른 노드에 있어서 생긴 비용이다. 분리로 얻는 176원에 비하면 작다.", S(G4, 9.5, TXT), ls=1.4))

# ════════════════════════════════════════════════════════════════════
# 15 간지 03
# ════════════════════════════════════════════════════════════════════
s = divider("03", "롤아웃", "12월 현재 트래픽의 25%를 v3.0이 처리한다. 1월 12일 GA까지의 관문과 그 이후 로드맵.",
            [("16", "단계별 롤아웃과 관문"), ("17", "2027년 로드맵"), ("18", "베타 고객 사례")],
            "[레이아웃 03 간지 · 섹션 번호] 세 번째 섹션 간지. 섹션이 4개 이상이면 키커의 분모(/ 03)를 함께 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 16 롤아웃 파이프라인 + 관문 표
# ════════════════════════════════════════════════════════════════════
s = body("카나리 25% 단계에서 관문 세 개를 모두 충족하고 있다 — 12월 21일 판정 후 1월 12일 GA",
         ("03", "ROLLOUT"),
         "[레이아웃 파이프라인 + 관문 표] 단계 노드는 코드 블록 표면, 진행 중 단계 1개만 시안 테두리 + 글로우, 완료는 회색 [done], 예정은 점선 [next]. 아래 네이티브 표의 열 너비가 노드 너비와 같아 세로로 정렬됩니다. 단계를 늘리면 노드 폭과 표 열을 함께 나누세요.",
         "src: Serve 운영 대시보드, 단계별 최근 7일 p99 (2026.12.08 기준)  //  unit: ms, %, 분:초  //  관문 = 7일 연속 충족")
STG = [("01", "섀도 트래픽", "11.03 – 11.16", "미러링 100% · 응답 미사용", "done"),
       ("02", "카나리 5%", "11.17 – 11.30", "kr-central-1 단일 리전", "done"),
       ("03", "카나리 25%", "12.01 – 12.21", "리전 2개 · 테넌트 412곳", "live"),
       ("04", "GA 100%", "2027.01.12 –", "전 리전 · v2.4 종료 예고", "next")]
LW0 = 2.0
nw = (CW - LW0 - 3 * 0.3) / 4
for k, (n, t, d, sub, stt) in enumerate(STG):
    x_ = ML + LW0 + k * (nw + 0.3)
    live = stt == "live"
    col = CY if live else (MUT if stt == "done" else NEU)
    n_ = node(s, x_, 1.98, nw, 1.25, ln=CY if live else BOR, lw=1.0 if live else 0.75,
              dash="dash" if stt == "next" else None, inset=0.14, inset_tb=0.12, check=False, paras=[
                  P([("// " + n, mo(8, CY if live else MUT, spc=0.2)), (f"   [{stt}]", mo(8, col, spc=0.2))], sa=4),
                  P(t, S(G6, 13, WHT if stt != "next" else TXT), sa=2),
                  P(d, mo(8, TXT, spc=0), sa=2), P(sub, S(G4, 8.5, MUT))])
    if live:
        glow(n_, CY, 6, 0.35)
    if k < 3:
        line(s, x_ + nw + 0.04, 2.6, x_ + nw + 0.26, 2.6, MUT, 1.0, tail="triangle")
lab(s, ML, 2.1, LW0, "STAGE", mo(7.5, MUT, spc=0.6))
cols = [LW0] + [nw + (0.3 if k < 3 else 0) for k in range(4)]
cols[-1] = CW - sum(cols[:-1])
rows_h = [0.36, 0.5, 0.5, 0.5]
tb = Table(s, ML, 3.5, cols, rows_h)
dark_table_head(tb, 5, ["관문 기준", "", "", "", ""], ["l"] * 5)
GATE = [("ttft_p99 ≤ 300ms", ["203ms", "196ms", "201ms", "—"]),
        ("error_rate ≤ 0.1%", ["0.03%", "0.05%", "0.04%", "—"]),
        ("rollback ≤ 5:00", ["3:10", "2:40", "2:55", "—"])]
for r, (k, vals) in enumerate(GATE, 1):
    tb.cell(r, 0, P(k, mo(9, TXT, spc=0)))
    for c, v in enumerate(vals, 1):
        live = c == 3
        if v == "—":
            tb.cell(r, c, P("판정 대기", S(G4, 9.5, MUT)), ml=0.14)
        else:
            tb.cell(r, c, P([(v, mo(11, WHT if live else TXT, spc=0)), ("   pass", mo(7.5, CY if live else MUT, spc=0.3))]), ml=0.14)
        if live:
            tb.fill(r, c, SUR)
    tb.hline(r, BOR, 0.5)
tb.fill(0, 3, SUR)
tb.finalize()
yb = 3.5 + sum(rows_h) + 0.25
hair(s, ML, yb, CR, MUT, 0.75)
lab(s, ML, yb + 0.14, LW0, "NEXT", mo(7.5, CY, spc=0.6))
text(s, ML + LW0, yb + 0.1, CW - LW0, 0.3, P([("12.21 18:00  ", mo(10, WHT, spc=0)),
                                              ("관문 세 개가 7일 연속 충족이면 GA 진행, 하나라도 깨지면 5% 단계로 자동 롤백", S(G4, 10.5, TXT))]), check=False)
text(s, ML + LW0, yb + 0.45, CW - LW0, 0.3, P("25% 단계 TTFT p99 201ms는 벤치마크 198ms와 3ms 차이 — 실제 트래픽의 프롬프트 길이 분포 차이로 본다.", S(G4, 9.5, MUT)), check=False)

# ════════════════════════════════════════════════════════════════════
# 17 로드맵 — 2레인 타임라인
# ════════════════════════════════════════════════════════════════════
s = body("GA 다음은 멀티리전 KV 공유(3월)와 투기적 디코딩 기본값(6월) — 그때 목표는 TTFT p99 150ms",
         ("03", "ROLLOUT"),
         "[레이아웃 2레인 타임라인] 가로축 = 월(1칸 0.68in), 레인 = 엔진 / SDK·API. 지난 마일스톤 회색 점, 현재 시점은 바이올렛 [ NOW ] 세로 점선, 핵심 마일스톤(GA) 1개만 시안 + 글로우, 예정은 속이 빈 점. 라벨은 위·아래로 번갈아 놓아 겹치지 않게 합니다.",
         "src: Serve 제품 로드맵 rev.5 (2026.12)  //  2027년 일정은 계획이며 분기 단위로 조정될 수 있음")
TX0, TX1 = ML + 1.75, CR
M_N = 15  # 2026.07 ~ 2027.09
mxp = lambda m: TX0 + (TX1 - TX0) * (m + 0.5) / M_N
qy = 2.05
for q, (lbl_, m0) in enumerate((("2026 Q3", 0), ("Q4", 3), ("2027 Q1", 6), ("Q2", 9), ("Q3", 12))):
    xq = TX0 + (TX1 - TX0) * m0 / M_N
    lab(s, xq + 0.06, qy, 1.5, lbl_, mo(8, TXT if q else TXT, spc=0.4))
    line(s, xq, qy - 0.02, xq, 6.2, BOR, 0.5)
for m in range(M_N):
    mm = (m + 7 - 1) % 12 + 1
    lab(s, mxp(m) - 0.3, qy + 0.27, 0.6, f"{mm:02d}", mo(7, NEU, spc=0), a="c")
hair(s, TX0, qy + 0.52, TX1, BOR, 0.75)
LANES = [("엔진", "serve", 3.55), ("SDK·API", "client", 5.3)]
for nm, sub, ly_ in LANES:
    lab(s, ML, ly_ - 0.2, 1.6, nm, S(G6, 12, WHT), h=0.26)
    lab(s, ML, ly_ + 0.06, 1.6, "// " + sub, mo(7.5, MUT, spc=0.2))
    line(s, TX0, ly_, TX1, ly_, BOR, 1.0)
NOW = 5
line(s, mxp(NOW), qy + 0.62, mxp(NOW), 6.2, VI, 1.0, dash="dash")
box(s, mxp(NOW) - 0.5, qy + 0.62, 1.0, 0.22, fill=BG, line=VI, lw=0.75, paras=P("[ NOW ]", mo(8, VI, spc=0.4), a="c"), inset=0.02, inset_tb=0, check=False)
EV = [  # (lane y, month, title, sub, state, above)
    (3.55, 1, "v3.0 알파", "내부 트래픽", "past", True),
    (3.55, 4, "섀도 트래픽", "미러링 100%", "past", False),
    (3.55, 6, "v3.0 GA", "1월 12일", "key", True),
    (3.55, 8, "v3.1 멀티리전 KV 공유", "리전 간 프리픽스 재사용", "future", False),
    (3.55, 11, "v3.2 투기적 디코딩 기본값", "TTFT p99 목표 150ms", "future", True),
    (3.55, 14, "v4.0 프리뷰", "decode 풀 오토스케일", "future", False),
    (5.3, 3, "SDK 3.0 베타", "cache_key · slo 인자", "past", True),
    (5.3, 6, "SDK 3.0 정식", "GA와 동시", "future", False),
    (5.3, 9, "SDK 3.1", "배치 API", "future", True),
    (5.3, 12, "TypeScript · Go SDK 3.x", "Python과 기능 동일", "future", False)]
for ly_, m, t, sub, stt, above in EV:
    xm = mxp(m)
    if stt == "past":
        dot(s, xm, ly_, 0.12, MUT)
    elif stt == "key":
        glow(dot(s, xm, ly_, 0.15, CY), CY, 6, 0.45)
    else:
        dot(s, xm, ly_, 0.12, BG, ln=TXT, lw=1.0)
    right = m >= 12
    w_ = 2.2
    x_ = xm - w_ + 0.06 if right else xm - 0.06
    a_ = "r" if right else "l"
    ty_ = ly_ - 0.62 if above else ly_ + 0.16
    tc = CY if stt == "key" else (MUT if stt == "past" else WHT)
    lab(s, x_, ty_, w_, t, S(G6, 10.5, tc), a=a_, h=0.24)
    lab(s, x_, ty_ + 0.25, w_, sub, S(G4, 8.5, MUT) if not re.search(r"[A-Za-z0-9]", sub[:3]) else mo(7.5, MUT, spc=0), a=a_)

# ════════════════════════════════════════════════════════════════════
# 18 인용 — 베타 고객
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_BLANK, notes="[라이트 리듬 장 · 인용] 덱에서 유일한 밝은 장(#E4E6EB)으로, 다크 장이 이어진 뒤 호흡을 바꿉니다. 레이아웃 푸터를 숨기고(showMasterSp=0) 슬라이드 자체 푸터를 씁니다. 인용문 40pt 3줄 이내, 아래 레일 두 줄은 시그니처 스팬 레일의 고객 실측 변주(640→305ms 실척, 점선 = 줄어든 몫). 밝은 장의 글자 강조는 진한 시안 #1E7A70, 순수 시안은 검정 막대 안에서만.")
bg(s, color=TXT)
hide_master(s)
own_footer(s, MUT, BG, MUT, BG)
lab(s, ML, 0.62, 4, [("// ", mo(9, CY3)), ("FROM THE BETA", mo(9, CY3, spc=1.0))])
text(s, ML - 0.03, 1.02, 11.9, 2.45, P("cache_key 한 줄, slo 한 줄을 넣었을 뿐인데\np99가 절반이 됐습니다.\nGPU는 한 장도 늘리지 않았습니다.",
                                       S(G5, 40, BG, spc=-1.4), ls=1.18))
lab(s, ML, 3.6, span(9), [("— 오세린", S(G6, 11, BG)), ("   파인버치 검색팀 스태프 엔지니어  ·  v3.0 베타 고객", S(G4, 10, NEU))], h=0.26)
QX0 = ML + 0.72
KQ = (CR - QX0) / 640
lab(s, ML, 4.2, 6, "ttft_p99  ·  막대 길이 = 지연 실척", mo(7.5, NEU, spc=0.3))
lab(s, ML, 4.54, 0.7, "v2.4", mo(8, NEU))
lab(s, ML, 4.98, 0.7, "v3.0", mo(8, BG))
rail(s, QX0, 4.48, 640 * KQ, 0.32, MUT, 0.45)
lab(s, CR - 1.2, 4.54, 1.1, "640 ms", mo(9, BG), a="r")
rail(s, QX0, 4.92, 305 * KQ, 0.32, BG)
lab(s, QX0 + 305 * KQ - 1.3, 4.98, 1.2, "305 ms", mo(9, CY), a="r")
box(s, QX0 + 305 * KQ, 4.92, 335 * KQ, 0.32, line=NEU, lw=0.75, dash="dash",
    paras=P("−335 ms  ·  −52%", mo(8.5, CY3, spc=0.2), a="c"), anchor="m", check=False)
hair(s, ML, 5.52, CR, MUT, 0.5)
for i, (k, v) in enumerate([("workload", "RAG 검색 답변 · 프롬프트 평균 3,100 토큰 · 일 1,900만 요청"),
                            ("gpu_count", "변동 없음 (24장)")]):
    y = 5.64 + i * 0.4
    lab(s, ML, y, 2.0, k, mo(9, NEU, spc=0))
    lab(s, ML + 2.0, y, 8, v, S(G4, 10.5, BG), h=0.24)
    hair(s, ML, y + 0.34, CR, MUT, 0.5)

# ════════════════════════════════════════════════════════════════════
# 19 부록 — 벤치마크 조건과 재현
# ════════════════════════════════════════════════════════════════════
s = body("부록 — 벤치마크 조건과 재현 방법",
         ("A", "APPENDIX"),
         "[레이아웃 부록 · 스펙 시트 + 재현 명령] 좌측 2열 네이티브 표(키 모노, 값 본문), 우측 셸 코드 블록. 발표 중 인용한 모든 수치의 측정 조건을 여기 한 장에 모읍니다. 명령은 복사해 바로 실행할 수 있게 실제 플래그 그대로 적습니다.",
         "src: mfbench 1.8.2 문서  //  모든 수치는 동일 클러스터·동일 드라이버에서 측정")
SPEC = [("cluster", "GPU 노드 8대 × 8장 = 64장, 장당 HBM 80GB"),
        ("interconnect", "노드 내 GPU 직결 900GB/s, 노드 간 RDMA 400Gb/s × 8"),
        ("model", "MF-70B(가중치 FP8). 비교: MF-8B · MF-34B · MF-MoE-141B"),
        ("workload", "mfbench rag-v2 — 요청 120만 건, 프롬프트 2,048 / 출력 256 토큰, 겹치는 프리픽스 41%"),
        ("measure", "동시성 단계마다 워밍업 10분 후 30분 측정, 3회 반복 중앙값"),
        ("cost", "GPU 1장 시간당 2,540원 ÷ 시간당 출력 토큰 = 100만 토큰당 비용"),
        ("versions", "v2.4.7 vs v3.0.0-rc2, 같은 드라이버·커널·모델 가중치")]
LWs = span(6) + 0.2
tb = Table(s, ML, 1.98, [1.35, LWs - 1.35], [0.36] + [0.52] * len(SPEC))
dark_table_head(tb, 2, ["key", "value"], ["l", "l"])
for r, (k, v) in enumerate(SPEC, 1):
    tb.cell(r, 0, P(k, mo(9, CY, spc=0)))
    tb.cell(r, 1, P(v, S(G4, 9.5, TXT), ls=1.3))
    tb.hline(r, BOR, 0.5)
tb.finalize()


def hl_sh(t, sz):
    runs = []
    for tok in re.split(r"(\s+)", t):
        if not tok:
            continue
        if tok == "$":
            runs.append((tok, mo(sz, CY, spc=0)))
        elif tok.startswith("--"):
            runs.append((tok, mo(sz, VI, spc=0)))
        elif tok == "\\":
            runs.append((tok, mo(sz, MUT, spc=0)))
        else:
            runs.append((tok, mo(sz, TXT, spc=0)))
    return _merge(runs)


SH = ["$ pip install mfbench==1.8.2", "$ mfbench run --suite rag-v2 \\", "    --target serve-3.0.0-rc2 \\",
      "    --model mf-70b --gpus 64 \\", "    --concurrency 8,16,32,64,128,256 \\", "    --warmup 10m --duration 30m --repeat 3",
      "$ mfbench report --at 64 \\", "    --metric ttft_p99,tpot_p99,tok_s_gpu", "", "concurrency  ttft_p99  tpot_p99  tok_s_gpu",
      "64           198       44        1510"]
shl = [hl_sh(l_, 10) for l_ in SH[:9]] + [[(SH[9], mo(10, MUT, spc=0))], [(SH[10][:13], mo(10, TXT, spc=0)), (SH[10][13:], mo(10, CY, spc=0))]]
rx = ML + LWs + 0.35
code_panel(s, rx, 1.98, CR - rx, 4.0, "reproduce.sh", "shell  ·  출력 예시 포함", shl, sz=10, lh=0.232, num_color=NEU,
           bands=[(9, 10, CY, 0.06)])

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — GA 날짜 + 리소스
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[마무리 · 표지 레이아웃 재사용] 시그니처 스팬 레일의 마무리 변주 — 길이가 제각각인 스팬이 모두 시안 GA 선에서 끝납니다(지금까지의 작업이 한 날짜로 수렴). 날짜는 200pt, 오른쪽은 리소스 목록(키 모노 시안 – 값 모노 흰색, 실제 URL·명령어). 제목·부제 플레이스홀더는 지웠습니다. GA 선의 x좌표(XG)를 옮기면 스팬 필드가 따라 맞춰집니다.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
XG = 8.45
rg = _Rng(29)
yy = 1.0
while yy < 5.95:
    L_ = 0.35 + (rg() ** 1.35) * (XG - ML - 0.35)
    rail(s, XG - L_, yy, L_, 0.05, NEU, 0.22 + 0.5 * rg())
    yy += 0.125
gl = line(s, XG, 0.92, XG, 6.02, CY, 1.5)
glow(gl, CY, 6, 0.4)
lab(s, XG + 0.12, 0.92, 2.5, [("GA", mo(9, CY, spc=0.8)), ("   2027.01.12", mo(9, MUT, spc=0.4))])
lab(s, ML, 3.3, 6, [("// ", mo(9, CY)), ("Q&A  ·  GENERAL AVAILABILITY", mo(9, CY, spc=1.0))])
text(s, ML - 0.12, 3.53, 7.9, 3.0, P("01.12", S(G6, 200, WHT, spc=-6), ls=0.9), wrap=False, check=False)
RES = [("docs", "docs.mirafold.example/serve/v3"), ("sdk", "pip install mirafold==3.0.0rc2"),
       ("bench", "git.mirafold.example/mfbench"), ("ask", "#serve-v3  ·  세션 후 Hall B 부스")]
rx = XG + 0.4
text(s, rx, 1.32, CR - rx, 1.0, P("Serve 3.0 GA,\n2027년 1월 12일", S(G6, 26, WHT, spc=-0.6), ls=1.1))
lab(s, rx, 2.62, 3, "// RESOURCES", mo(8, CY, spc=0.8))
for i, (k, v) in enumerate(RES):
    y = 2.95 + i * 0.5
    lab(s, rx, y, 0.75, k, mo(9.5, CY, spc=0.2))
    lab(s, rx + 0.75, y, CR - rx - 0.75, v, mo(9.5, WHT, spc=0) if i < 3 else S(G4, 10.5, WHT), h=0.24)
    hair(s, rx, y + 0.36, CR)
meta = [("// SPEAKER", "한지운 · 추론 플랫폼 팀 리드"), ("// CONTACT", "jiwoon.han@mirafold.example"),
        ("// SLIDES", "summit.mirafold.example/t-07"), ("// BUILD", "serve 3.0.0-rc2")]
for i, (k, v) in enumerate(meta):
    lab(s, cx(i * 3), 6.32, span(3), k, mo(7.5, MUT, spc=0.6))
    lab(s, cx(i * 3), 6.56, span(3), v, S(G4, 10.5, TXT) if i == 0 else mo(9, TXT, spc=0), h=0.24)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
