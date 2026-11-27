# -*- coding: utf-8 -*-
"""ppt-minimal-mono-note — renewal v5 네이티브 템플릿 (21장).
가상 결제 스타트업 '파도셈' 결제플랫폼팀의 RFC-0042 설계 리뷰 덱.
실행: python3 build.py  → template.pptx (WARN만 출력)
"""
import os, sys, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from lxml import etree
from pptx.oxml.ns import qn
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트: 원본 3색(#FFFFFF·#111111·#8A8A8A) + 같은 무채 계열 명도 단계만 ──────────
INK, GRY, WHT = "111111", "8A8A8A", "FFFFFF"
G2 = "BDBDBD"   # 행 번호·보조 외곽선
G3 = "E2E2E2"   # 월 구분선 같은 최약 헤어라인
G1 = "5C5C5C"   # 테마 슬롯용 셰이드

THEME = {
    "name": "Minimal Mono Note",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": GRY, "lt2": "F4F4F4", "accent1": INK, "accent2": GRY,
               "accent3": G2, "accent4": G1, "accent5": G3, "accent6": "333333",
               "hlink": INK, "folHlink": GRY},
    "major": "Geist Mono Medium", "minor": "IBM Plex Mono",
}

# ── 폰트: Geist Mono(표시) · IBM Plex Mono(본문·코드) · 한글은 Pretendard(ea) ──────
GL = face("geistmono", 300)          # 거대 숫자
GM = face("geistmono", 500)          # 제목
GSB = face("geistmono", 600)

T_TITLE = S(GM, 24, INK, spc=-0.4)
T_BODY = S("mono", 12, INK)
T_BODYM = S("mono", 12, GRY)
T_SM = S("mono", 10.5, INK)
T_SMM = S("mono", 10.5, GRY)
T_SMB = S("monob", 10.5, INK)
T_CAP = S("mono", 9, GRY)
T_CAPI = S("mono", 9, INK)
T_LBL = S("mono", 8.5, GRY)
T_LBLI = S("mono", 8.5, INK)
T_SRC = S("mono", 8, GRY)

# ── 그리드: 좌우 여백 1.4in(원본), 0.25in(18pt) 행 그리드 ──────────────────────
ML, MR = 1.40, 11.933
CW = MR - ML
N_SLIDES = 21


def ROW(k):
    return 0.5 + 0.25 * k


# 거대 타이포 보정 상수(첫 렌더 실측으로 보정): 기준선 = 상자 top + K × size
K_G = 0.931   # Geist Mono (1차 렌더 실측 보정)
K_P = 0.929   # Pretendard(한글) 런


D = Deck(THEME)
D.prs.core_properties.title = "미니멀 모노 노트 — RFC 설계 리뷰 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "01 mono · 표지", 5: "02 mono · 본문", 2: "03 mono · 간지", 6: "04 mono · 빈 지면"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def patch_theme_fonts(prs):
    """테마 글꼴: 라틴은 모노, 한글(ea)은 Pretendard로 분리."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    fs = root.find(".//a:fontScheme", ns)
    for kind, lat, ea in (("majorFont", "Geist Mono Medium", "Pretendard Medium"),
                          ("minorFont", "IBM Plex Mono", "Pretendard")):
        f = fs.find("a:" + kind, ns)
        f.find("a:latin", ns).set("typeface", lat)
        f.find("a:ea", ns).set("typeface", ea)
        cs = f.find("a:cs", ns)
        if cs is not None:
            cs.set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


patch_theme_fonts(D.prs)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


L_COVER, L_BODY, L_DIV, L_BLANK = "01 mono · 표지", "02 mono · 본문", "03 mono · 간지", "04 mono · 빈 지면"

style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 4.66, 9.0, 0.62, 32, GM, INK, spc=-0.8, ls=1.0, prompt="문서 제목 — 결론형 한 줄")
style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 5.34, 9.0, 0.4, 12, "mono", GRY, ls=1.2, prompt="범위 · 방식 · 리뷰 회차")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.25, CW, 1.0, 24, GM, INK, spc=-0.4, ls=1.25, anchor="b",
                  prompt="결론을 한 문장으로 — 주어 + 수치 + 판단 (최대 2줄)")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0],
                  ML, 5.86, 6.2, 0.6, 30, GM, INK, spc=-0.8, ls=1.0, prompt="섹션 제목")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0],
                  7.75, 5.62, MR - 7.75, 0.9, 10, "mono", GRY, ls=1.3, prompt="섹션의 결론 1~2문장")


def page_field(shapes, x, y, w, h, st):
    """'7 / 21' 형식 쪽 번호(슬라이드 번호 필드 + 총 장수 텍스트)."""
    tb = D.field_box(shapes, x, y, w, h, st, align="r")
    p = tb.text_frame._txBody.find(qn("a:p"))
    r = etree.SubElement(p, qn("a:r"))
    rPr = etree.SubElement(r, qn("a:rPr"))
    rPr.set("lang", "en-US")
    rPr.set("sz", str(int(st["s"] * 100)))
    sf = etree.SubElement(rPr, qn("a:solidFill"))
    etree.SubElement(sf, qn("a:srgbClr")).set("val", st["c"])
    etree.SubElement(rPr, qn("a:latin")).set("typeface", FACE[st["f"]][0])
    etree.SubElement(rPr, qn("a:ea")).set("typeface", "Pretendard")
    etree.SubElement(r, qn("a:t")).text = f" / {N_SLIDES}"
    return tb


def gutter(target, labels=None, color=G2):
    """에디터 행 번호 거터: 0.25in 피치, 1~23."""
    labels = labels or [str(i) for i in range(1, 24)]
    paras = [P(l, S("mono", 7.5, color), a="r", lsp=18) for l in labels]
    return text(target, 0.38, ROW(2), 0.62, 0.25 * len(labels), paras, wrap=False, check=False, name="gutter")


sc = D.scratch()
HDR_L = "padosem / payments-platform / rfc-0042.md"
HDR_R = "rev.3 · in review"
FTR_L = "설계 리뷰 · 2026-12-03 · 사내 한정"
for lname in (L_BODY, L_BLANK):
    D.move_to_layout(text(sc, ML, ROW(0), 6.0, 0.25, P(HDR_L, T_LBL), anchor="m", wrap=False, check=False), lname)
    D.move_to_layout(text(sc, MR - 4.0, ROW(0), 4.0, 0.25, P(HDR_R, T_LBL, a="r"), anchor="m", wrap=False, check=False), lname)
for lname in (L_BODY, L_BLANK, L_DIV):
    D.move_to_layout(text(sc, ML, 6.93, 6.0, 0.22, P(FTR_L, T_SRC), anchor="m", wrap=False, check=False), lname)
    D.move_to_layout(page_field(sc.shapes, MR - 1.2, 6.93, 1.2, 0.22, S("mono", 8.5, GRY)), lname)
D.move_to_layout(gutter(sc), L_BODY)
D.move_to_layout(line(sc, ML, 2.375, MR, 2.375, INK, 1.0), L_BODY)
# 표지 레이아웃
D.move_to_layout(text(sc, ML, ROW(0), 6.0, 0.25, P("padosem / payments-platform", T_LBL), anchor="m", wrap=False, check=False), L_COVER)
D.move_to_layout(text(sc, MR - 4.5, ROW(0), 4.5, 0.25, P("request for comments · 2026-12-03", T_LBL, a="r"),
                      anchor="m", wrap=False, check=False), L_COVER)
D.move_to_layout(gutter(sc), L_COVER)
D.move_to_layout(line(sc, ML, 6.0, MR, 6.0, INK, 1.0), L_COVER)


# ── 공통 헬퍼 ───────────────────────────────────────────────────────────
def kicker(s, num, name, y=ROW(2)):
    text(s, ML, y, 7.0, 0.25, P([("## ", S("mono", 9.5, G2)), (num, S("mono", 9.5, INK)),
                                 ("  ·  " + name, S("mono", 9.5, GRY))]), anchor="m", wrap=False, check=False)


def title(s, t):
    pp = P(t, T_TITLE, ls=1.25)
    fill_tf(s.shapes.title.text_frame, pp)
    _check_fit(pp, CW, 1.0, label="title")


def src(s, t, y=6.42, h=0.36):
    text(s, ML, y, CW, h, P(t, T_SRC, ls=1.25))


def cursor(s, x, y, w, h):
    return box(s, x, y, w, h, fill=INK, name="cursor")


def giant(s, txt, st, x_ink, baseline, lsb=53, k=None):
    """거대 모노 타이포. x_ink=첫 글자 잉크 시작, baseline=기준선(in). 상자 좌표 반환."""
    k = K_G if k is None else k
    size = st["s"]
    x = x_ink - lsb / 1000 * size / 72
    top = baseline - k * size / 72
    w = text_w(txt, st) / 72 + 0.4
    text(s, x, top, w, size * 1.4 / 72, P(txt, st, ls=1.0), wrap=False, check=False, name="giant")
    return x, top


def node(s, x, y, w, h, name, sub=None, emph=False, dash=None, color=INK, size=10.5):
    paras = [P(name, S("mono", size, color), ls=1.1)]
    if sub:
        paras.append(P(sub, S("mono", 8, GRY), ls=1.1))
    return box(s, x, y, w, h, fill=WHT, line=color, lw=1.5 if emph else 1.0, dash=dash,
               paras=paras, anchor="m", inset=0.12, inset_tb=0.03)


def arrow(s, x1, y1, x2, y2, color=INK, w=1.0, dash=None):
    return line(s, x1, y1, x2, y2, color, w, dash=dash, tail="arrow")


def notes(lname, rule):
    return f"[{lname}] {rule}"


def tracker(s, cur):
    names = ["problem", "proposal", "alternatives", "migration", "decision"]
    runs = []
    for i, n in enumerate(names):
        on = (i + 1) == cur
        runs.append((f"{i + 1:02d} {n}", S("monob" if on else "mono", 8.5, INK if on else G2)))
        if i < 4:
            runs.append(("     ", S("mono", 8.5, G2)))
    text(s, ML, ROW(0), CW, 0.25, P(runs), anchor="m", wrap=False, check=False)


# 데이터(덱 전체 SSOT) ─────────────────────────────────────────────────────
Q = ["25-q1", "25-q2", "25-q3", "25-q4", "26-q1", "26-q2", "26-q3"]
P99 = [48, 61, 79, 104, 131, 168, 212]          # ms
VOL = [1.6, 2.0, 2.4, 2.9, 3.3, 3.8, 4.2]       # 백만 건/일
SLO = 150
BRK_NOW = [("행 잠금 대기", 118), ("인덱스 갱신", 46), ("복제·fsync", 31), ("앱 처리", 17)]   # = 212
BRK_C = [("복제", 29), ("append", 21), ("앱", 14)]                                           # = 64
CAP = [("현행", 1400), ("a 수직 확장", 2600), ("b 샤딩 16", 12000), ("c 이벤트 로그", 18000)]
PEAK_NOW, PEAK_28 = 1850, 6700
assert sum(v for _, v in BRK_NOW) == 212 and sum(v for _, v in BRK_C) == 64

NAMES = []


def new(layout, name, rule):
    NAMES.append(name)
    return D.slide(layout, notes=notes(layout.split(" ", 1)[1], rule))


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 거대 문서 번호 + 블록 커서
# ════════════════════════════════════════════════════════════════════
s = new(L_COVER, "cover", "문서 번호를 Geist Mono Light 300pt로 크게 두고, 마지막 글자 뒤에 잉크 블록 커서를 붙입니다. "
        "번호를 바꾸면 커서 x 좌표를 '마지막 글자 잉크 끝 + 0.22in'로 옮기세요. 제목·부제는 플레이스홀더, 하단 상태 줄 4칸은 키:값입니다.")
text(s, ML, ROW(2), 4, 0.25, P([("rfc", S("mono", 10, INK)), ("  /  request for comments", S("mono", 10, GRY))]),
     anchor="m", wrap=False, check=False)
st = S(GL, 300, INK, spc=-9)
bx, _ = giant(s, "0042", st, ML, 4.30)
pitch = (0.6 * 300 - 9) / 72
ink_r = bx + 3 * pitch + 0.547 * 300 / 72
cursor(s, ink_r + 0.24, 4.30 - 0.71 * 300 / 72, 0.5, 0.71 * 300 / 72)
fill_tf(s.shapes.title.text_frame, P("정산 원장을 이벤트 로그로 옮긴다", S(GM, 32, INK, spc=-0.8), ls=1.0))
sub = _ph(s, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
fill_tf(sub.text_frame, P("append-only 원장 · cqrs 투영 · 24주 무중단 전환 — 설계 리뷰 rev.3", S("mono", 12, GRY), ls=1.2))
meta = [("author", "한지원 · 박도윤"), ("reviewers", "sre · 보안 · 재무시스템"),
        ("status", "in review · rev.3"), ("comments due", "2026-12-10 18:00")]
for i, (k, v) in enumerate(meta):
    x = ML + i * 2.65
    text(s, x, 6.12, 2.5, 0.2, P(k, T_LBL), wrap=False, check=False)
    text(s, x, 6.34, 2.55, 0.25, P(v, S("mono", 10.5, INK)))

# ════════════════════════════════════════════════════════════════════
# 02 목차 — 파일 트리
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "contents", "목차를 파일 트리로 씁니다. 트리 연결선은 0.75pt 도형이고 행을 추가하면 세로선 끝을 마지막 가지 높이까지 늘리세요. "
        "오른쪽 끝 쪽 번호와 읽는 시간은 모노 숫자로 우측 정렬합니다.")
kicker(s, "0.1", "contents")
title(s, "다섯 개 절을 20분 안에 읽도록 썼고, 결정 요청은 마지막 5절에 있다")
text(s, ML, 2.62, 3, 0.3, P("rfc-0042/", S("monob", 12, INK)), anchor="m", wrap=False, check=False)
toc = [("01-problem.md", "원장 하나가 모든 쓰기를 잠근다", "p99 212ms · slo 150ms 2개 분기 연속 위반", "4 min", "04"),
       ("02-proposal.md", "고치지 않고 덧붙이는 원장", "append-only 이벤트 로그 · cqrs 투영 · 스키마 v1", "5 min", "08"),
       ("03-alternatives.md", "세 가지 대안과 그 대가", "수직 확장 · 샤딩 · 이벤트 로그 — 처리 한계와 3년 tco", "5 min", "13"),
       ("04-migration.md", "24주, 다운타임 0으로 옮긴다", "dual-write 8주 · 그림자 읽기 6주 · 1→100% 전환", "4 min", "17"),
       ("05-decision.md", "adr-0042와 남은 질문 둘", "서명 2/4 · 12월 10일 결정", "2 min", "20")]
TX = ML + 0.14
for i, (f, t, d, m, pg) in enumerate(toc):
    y = 3.12 + i * 0.66
    cy = y + 0.19
    line(s, TX, cy, TX + 0.3, cy, GRY, 0.75)
    text(s, ML + 0.55, y, 2.6, 0.38, P(f, S("mono", 11.5, INK)), anchor="m", wrap=False, check=False)
    text(s, 4.35, y, 5.6, 0.38, P(t, S(GM, 15.5, INK, spc=-0.3)), anchor="m")
    text(s, 4.35, y + 0.36, 5.6, 0.24, P(d, T_CAP), anchor="m")
    text(s, 10.25, y, 0.9, 0.38, P(m, T_CAP, a="r"), anchor="m", wrap=False, check=False)
    text(s, MR - 0.6, y, 0.6, 0.38, P(pg, S("mono", 12, INK), a="r"), anchor="m", wrap=False, check=False)
line(s, TX, 2.9, TX, 3.12 + 4 * 0.66 + 0.19, GRY, 0.75)
text(s, ML, 6.33, CW, 0.25, P([("// ", S("mono", 9.5, G2)), ("시간이 없으면 0.2 tl;dr와 5.1 결정 기록만 읽는다.", S("mono", 9.5, GRY))]),
     anchor="m")

# ════════════════════════════════════════════════════════════════════
# 03 tl;dr — 정의 목록
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "tldr", "요약을 키:값 정의 목록으로 씁니다. 키는 소문자 영문 1단어, 값은 한 줄 평서문입니다. "
        "마지막 '> ask' 줄만 크게 쓰고 끝에 블록 커서를 붙입니다 — 요청이 바뀌면 커서 x를 값 끝으로 옮기세요.")
kicker(s, "0.2", "tl;dr")
title(s, "쓰기 경로에서 행 잠금을 없애면 p99는 212ms에서 64ms로 내려가고, 3년 비용은 2.6억 원 줄어든다")
tl = [("problem", "쓰기 p99 212ms — slo 150ms를 2개 분기 연속 넘었다 (2026-q2·q3)"),
      ("cause", "p99의 56%(118ms)가 ledger-db 단일 프라이머리의 행 잠금 대기다"),
      ("proposal", "잔액을 고치는 update 대신 append-only 이벤트를 쓰고, 잔액은 투영으로 읽는다"),
      ("impact", "7,000 tps 부하 시험에서 p99 64ms, 처리 한계 18,000 tps"),
      ("cost", "3년 tco 11.8억 원 — a안(수직 확장) 14.4억 원보다 2.6억 원 적다"),
      ("plan", "2027-01-04 착수, dual-write 8주를 거쳐 24주 뒤 레거시 쓰기를 끈다")]
for i, (k, v) in enumerate(tl):
    y = 2.62 + i * 0.5
    text(s, ML, y, 1.5, 0.4, P(k, T_SMM), anchor="m", wrap=False, check=False)
    text(s, 3.05, y, 8.8, 0.4, P(v, T_BODY), anchor="m")
text(s, ML, 5.78, 1.5, 0.5, P("> ask", S("monob", 10.5, INK)), anchor="m", wrap=False, check=False)
ask = "12월 10일까지 c안 승인 · 엔지니어 4명 24주 배정"
ast = S(GM, 17, INK, spc=-0.4)
text(s, 3.05, 5.78, 8.5, 0.5, P(ask, ast), anchor="m", wrap=False, check=False)
cursor(s, 3.05 + text_w(ask, ast) / 72 + 0.1, 5.78 + 0.25 - 0.13, 0.11, 0.26)

# ════════════════════════════════════════════════════════════════════
# 간지 — 거대 섹션 번호 + 밑줄 커서
# ════════════════════════════════════════════════════════════════════
def divider(num, name, ttl, summ, pages, rule):
    s = new(L_DIV, "section-divider", rule)
    tracker(s, num)
    st = S(GL, 430, INK, spc=-13)
    bx, _ = giant(s, f"{num:02d}", st, ML, 5.22)
    pitch = (0.6 * 430 - 13) / 72
    ux = bx + 2 * pitch + 0.053 * 430 / 72
    cursor(s, ux, 5.22 + 0.06, 0.494 * 430 / 72, 0.14)
    kicker(s, f"{num:02d}", f"{name}  ·  {pages}", y=5.55)
    fill_tf(s.shapes.title.text_frame, P(ttl, S(GM, 30, INK, spc=-0.8), ls=1.0))
    _check_fit(P(ttl, S(GM, 30, INK, spc=-0.8), ls=1.0), 6.2, 0.6, label="div title")
    body = _ph(s, PP_PLACEHOLDER.BODY)[0]
    fill_tf(body.text_frame, P(summ, S("mono", 10, GRY), ls=1.3))
    _check_fit(P(summ, S("mono", 10, GRY), ls=1.3), MR - 7.75, 0.9, label="div body")
    return s


DIV_RULE = ("섹션 번호를 Geist Mono Light 440pt로 두고, 다음 칸 자리에 밑줄 커서(입력 대기)를 놓습니다. "
            "번호만 바꾸면 되고 커서 위치는 두 자리 기준으로 고정입니다. 상단 트래커는 현재 절만 굵게 잉크로 바꾸세요.")
divider(1, "problem", "원장 하나가 모든 쓰기를 잠근다",
        "쓰기 p99가 7개 분기 만에 4.4배로 늘었다. 원인의 56%는 단일 프라이머리의 행 잠금 대기다.", "p.05-07", DIV_RULE)

# ════════════════════════════════════════════════════════════════════
# 05 큰 숫자 — 212ms
# ════════════════════════════════════════════════════════════════════
s = new(L_BLANK, "big-number", "숫자 하나를 300pt로 두고 단위는 48pt로 낮춥니다(크기 대비). 오른쪽에 그 숫자의 분해를 미니 막대로, "
        "아래에 9pt 캡션과 13pt 판단 문장을 둡니다. 숫자 자릿수가 바뀌면 단위·분해 블록의 x를 함께 옮기세요.")
kicker(s, "1.1", "symptom")
st = S(GL, 300, INK, spc=-9)
BL5 = 4.72
bx, _ = giant(s, "212", st, ML, BL5)
pitch = (0.6 * 300 - 9) / 72
ink_r = bx + 2 * pitch + 0.547 * 300 / 72
ust = S(GM, 48, INK, spc=-1)
giant(s, "ms", ust, ink_r + 0.2, BL5, lsb=43)
text(s, ML, 5.02, 8, 0.22, P("p99 쓰기 지연 · ledger-db 프라이머리 · 2026-q3 분기 평균", T_CAP), anchor="m", wrap=False, check=False)
text(s, ML, 5.3, 8.2, 0.36, P("slo 150ms의 1.41배 — 2026-q2부터 2개 분기 연속 위반", S(GM, 14, INK, spc=-0.3)), anchor="m")
BX = 9.55
text(s, BX, 1.82, 2.4, 0.22, P([("// ", S("mono", 9, G2)), ("212ms는 어디서 오나", T_CAP)]), anchor="m", wrap=False, check=False)
for i, (nm, v) in enumerate(BRK_NOW):
    y = 2.16 + i * 0.44
    text(s, BX, y, 2.4, 0.24, P([(f"{v:>3}", S("monob" if i == 0 else "mono", 10.5, INK)), ("  " + nm, T_SMM)]),
         anchor="m", wrap=False, check=False)
    L = v / 118 * 2.3
    if i == 0:
        box(s, BX, y + 0.28, L, 0.07, fill=INK)
    else:
        box(s, BX, y + 0.28, L, 0.07, line=INK, lw=0.75)
line(s, BX, 3.98, MR, 3.98, INK, 0.75)
text(s, BX, 4.04, 2.4, 0.26, P([("212", S("monob", 10.5, INK)), ("  ms 합계", T_SMM)]), anchor="m", wrap=False, check=False)
src(s, "출처: padosem 관측 플랫폼(가상) · 쓰기 api 분산 추적 스팬 기준, 2026-11-20 추출. 기여도는 스팬 p99 분해값.", y=6.45, h=0.2)

# ════════════════════════════════════════════════════════════════════
# 06 히어로 라인 차트 — p99 추세
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "hero-line-chart", "네이티브 라인 차트(데이터 편집 가능). 실측은 1.75pt 잉크 실선, 기준선(slo)은 1pt 회색 점선. 범례 대신 선 끝에 이름을 붙이고, "
        "마지막 점만 사각 마커(커서)로 둡니다. 값이 바뀌면 주석 점선(2026-q2)과 끝 라벨의 y를 vy(v)로 다시 계산하세요.")
kicker(s, "1.2", "trend")
title(s, "쓰기 p99는 7개 분기 만에 48ms에서 212ms로 4.4배가 됐고, 2026년 2분기부터 slo 150ms를 넘었다")
cx_, cy_, cw_, chh = ML, 2.55, CW, 3.55
PL = (0.0, 0.10, 0.90, 0.78)
cd = CategoryChartData()
cd.categories = Q
cd.add_series("p99 쓰기 지연 (ms)", P99, number_format="0")
cd.add_series("slo (ms)", [SLO] * 7, number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(cx_), E(cy_), E(cw_), E(chh), cd).chart
chart_base(ch, 9, GRY, face="mono", plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 240, 0
axis_style(ch.category_axis, GRY, 9, line=INK, lw=1.0, face="mono")
pl = ch.plots[0]
s0, s1 = pl.series[0], pl.series[1]
for sr in (s0, s1):
    sr.smooth = False
    sr.marker.style = XL_MARKER_STYLE.NONE
s0.format.line.color.rgb = rgb(INK)
s0.format.line.width = Pt(1.75)
s1.format.line.color.rgb = rgb(GRY)
s1.format.line.width = Pt(1.0)
s1.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
pt = s0.points[6]
pt.marker.style = XL_MARKER_STYLE.SQUARE
pt.marker.size = 9
pt.marker.format.fill.solid()
pt.marker.format.fill.fore_color.rgb = rgb(INK)
pt.marker.format.line.color.rgb = rgb(INK)
dl = s0.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.ABOVE
dl.number_format, dl.number_format_is_linked = "0", False
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(10), rgb(INK), "IBM Plex Mono"
chart_fonts(ch, ea="Pretendard", latin="IBM Plex Mono")
cc, _bw, vy, (PX, PY, PW, PH) = bar_geom(cx_, cy_, cw_, chh, PL, 7, 0, 240)
x5 = cc(5)
line(s, x5, PY + 0.25, x5, PY + PH, GRY, 0.75, dash="dot")
text(s, x5 - 3.35, PY + PH - 0.78, 3.27, 0.5,
     [P("// 2026-q2 첫 위반: 168ms", T_CAPI, a="r"), P("// 같은 분기 일 거래량 3.8m 건", T_CAP, a="r")], anchor="b")
text(s, PX + PW + 0.12, vy(212) - 0.12, 1.0, 0.24, P("p99", S("monob", 10, INK)), anchor="m", wrap=False, check=False)
text(s, PX + PW + 0.12, vy(SLO) - 0.12, 1.0, 0.24, P("slo 150", T_CAP), anchor="m", wrap=False, check=False)
for i, v in enumerate(VOL):
    text(s, cc(i) - 0.45, 6.0, 0.9, 0.2, P(f"{v:.1f}m", T_LBL, a="c"), anchor="m", wrap=False, check=False)
text(s, PX + PW + 0.12, 6.0, 1.2, 0.2, P("← 일 거래량", T_LBL), anchor="m", wrap=False, check=False)
src(s, "주: 분기별 일 p99의 평균, ledger-db 쓰기 api 기준. slo = 쓰기 p99 150ms(2024-07 합의). "
       "출처: padosem 관측 플랫폼(가상), 2026-11-20 추출.", y=6.36, h=0.4)

# ════════════════════════════════════════════════════════════════════
# 07 목표 / 비목표 — diff 문법 2열
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "goals-non-goals", "목표는 '+'(잉크), 비목표는 '-'(회색 취소선)로 diff처럼 씁니다. 두 열 사이에는 1pt 세로 헤어라인 하나만 둡니다. "
        "항목은 열마다 4개 이하, 각 항목 아래에 측정 기준 또는 '// 이유'를 한 줄 답니다.")
kicker(s, "1.3", "scope")
title(s, "목표는 넷, 비목표도 넷 — 정산 리포트와 다중 리전 쓰기는 이번 rfc에서 다루지 않는다")
goals = [("쓰기 p99 80ms 이하", "7,000 tps 부하 기준 · 현재 212ms"),
         ("잔액 변경 100%를 이벤트로 남긴다", "재생으로 어느 시점 잔액이든 복원"),
         ("월말 정산 배치를 쓰기 경로에서 뗀다", "배치 중 쓰기 p99 영향 0ms"),
         ("컷오버 다운타임 0분", "대조 불일치 0건이 14일 연속일 때만 전환")]
nongoals = [("정산 리포트 ui 개편", "2027-h2 별도 rfc"),
            ("다중 리전 동시 쓰기", "단일 리전 + 재해 복구 체계 유지"),
            ("외부 pg 연동 프로토콜 변경", "어댑터 계층에서 흡수"),
            ("2019–2023 과거 원장 재구축", "읽기 전용으로 보관")]
CX2 = 6.85
text(s, ML, 2.62, 4.5, 0.36, P([("goals", S(GM, 15, INK)), ("   4", S("mono", 10, GRY))]), anchor="m", wrap=False, check=False)
text(s, CX2 + 0.3, 2.62, 4.5, 0.36, P([("non-goals", S(GM, 15, GRY)), ("   4", S("mono", 10, GRY))]), anchor="m", wrap=False, check=False)
line(s, CX2, 2.66, CX2, 6.15, INK, 1.0)
for i, ((g, gm), (n, nr)) in enumerate(zip(goals, nongoals)):
    y = 3.22 + i * 0.74
    text(s, ML, y, 0.3, 0.32, P("+", S("monob", 13, INK)), anchor="m", wrap=False, check=False)
    text(s, ML + 0.35, y, 5.0, 0.32, P(g, S(GM, 13.5, INK, spc=-0.2)), anchor="m")
    text(s, ML + 0.35, y + 0.32, 5.0, 0.24, P(gm, T_CAP), anchor="m")
    text(s, CX2 + 0.3, y, 0.3, 0.32, P("-", S("monob", 13, GRY)), anchor="m", wrap=False, check=False)
    text(s, CX2 + 0.65, y, 4.4, 0.32, P(n, S(GM, 13.5, GRY, spc=-0.2, strike=True)), anchor="m")
    text(s, CX2 + 0.65, y + 0.32, 4.4, 0.24, P([("// ", S("mono", 9, G2)), (nr, T_CAP)]), anchor="m")

divider(2, "proposal", "고치지 않고 덧붙이는 원장",
        "잔액을 바꾸던 update를 append-only 이벤트 한 줄로 바꾼다. 잔액·명세·리포트는 이벤트를 투영해 만든다.", "p.09-12", DIV_RULE)

# ════════════════════════════════════════════════════════════════════
# 09 한 문장 — 원칙
# ════════════════════════════════════════════════════════════════════
s = new(L_BLANK, "one-sentence", "원칙 한 문장을 64pt 두 줄로 씁니다. 부정(하지 않는 것)은 회색, 긍정(하는 것)은 잉크, 끝에 커서. "
        "아래 diff 두 줄이 문장을 코드로 증명합니다 — '-' 줄은 회색 취소선, '+' 줄은 잉크.")
kicker(s, "2.1", "principle")
bst = S(GM, 64, GRY, spc=-1.5)
bst2 = S(GM, 64, INK, spc=-1.5)
giant(s, "원장은 고치지 않는다.", bst, ML, 2.72, lsb=58 / 2048 * 1000, k=K_P)
giant(s, "덧붙인다", bst2, ML, 3.86, lsb=164 / 2048 * 1000, k=K_P)
cx9 = ML - 164 / 2048 * 64 / 72 + text_w("덧붙인다", bst2) / 72 + 0.12
cursor(s, cx9, 3.86 - 0.78 * 64 / 72, 0.12, 0.80 * 64 / 72)
for i, (ln, mk, code, stc) in enumerate([
        ("41", "-", "update balances set amount = amount - 5000 where account_id = 812;", S("mono", 12, GRY, strike=True)),
        ("42", "+", "append ledger_entry_posted { account_id: 812, amount_minor: -5000 }", S("mono", 12, INK))]):
    y = 4.62 + i * 0.3
    text(s, ML, y, 0.35, 0.28, P(ln, S("mono", 9, G2), a="r"), anchor="m", wrap=False, check=False)
    text(s, ML + 0.55, y, 0.25, 0.28, P(mk, S("monob", 12, INK if mk == "+" else GRY)), anchor="m", wrap=False, check=False)
    text(s, ML + 0.85, y, 9.5, 0.28, P(code, stc), anchor="m", wrap=False, check=False)
text(s, ML, 5.5, 9.0, 0.5, P([("// ", S("mono", 10, G2)),
                             ("잔액은 이벤트의 합이다. 잘못 쓴 줄도 지우지 않고, 반대 부호의 새 줄(reversal)로 바로잡는다.", S("mono", 10, GRY))],
                            ls=1.35))

# ════════════════════════════════════════════════════════════════════
# 10 아키텍처 — 쓰기 경로 / 읽기 경로
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "architecture", "노드는 채움 없는 1pt 외곽선 사각, 핵심 노드 하나만 1.5pt. 연결선은 1pt + 열린 화살촉(>). "
        "노드 위 '01'~'05'는 처리 순서입니다. 노드를 옮기면 연결선 끝점을 노드 가장자리에 맞추세요.")
kicker(s, "2.2", "architecture")
title(s, "쓰기는 이벤트 로그 한곳에만 하고, 잔액·명세·리포트는 투영기가 읽기 모델로 따로 만든다")
WY, WH = 3.05, 0.72
nodes_w = [(ML, 1.95, "payments-api", "결제 승인 · 환불", "01"),
           (3.95, 1.95, "ledger-writer", "멱등 검사 · 검증", "02"),
           (6.5, 2.35, "event-log", "append-only · 3 복제 · 파티션 32", "03")]
for x, w, nm, sb, n in nodes_w:
    node(s, x, WY, w, WH, nm, sb, emph=(nm == "event-log"))
    text(s, x, WY - 0.24, 0.5, 0.2, P(n, T_LBL), anchor="m", wrap=False, check=False)
arrow(s, ML + 1.95, WY + WH / 2, 3.95, WY + WH / 2)
arrow(s, 3.95 + 1.95, WY + WH / 2, 6.5, WY + WH / 2)
text(s, ML + 1.98, WY + WH / 2 - 0.25, 0.6, 0.2, P("POST", T_LBL), anchor="m", wrap=False, check=False)
text(s, 3.95 + 1.98, WY + WH / 2 - 0.25, 0.6, 0.2, P("append", T_LBL), anchor="m", wrap=False, check=False)
# 투영기
PYn = 4.55
node(s, 6.5, PYn, 2.35, WH, "projector", "이벤트 → 읽기 모델")
text(s, 6.5, PYn - 0.24, 0.5, 0.2, P("04", T_LBL), anchor="m", wrap=False, check=False)
arrow(s, 6.5 + 1.175, WY + WH, 6.5 + 1.175, PYn)
text(s, 7.75, WY + WH + 0.15, 1.6, 0.2, P("구독 · 순서 보장", T_LBL), anchor="m", wrap=False, check=False)
# 읽기 모델 3
RX, RW = 9.55, MR - 9.55
rms = [("balances", "잔액"), ("statements", "명세"), ("settlement-reports", "정산 리포트")]
spine = 9.2
text(s, RX, 3.92, 0.5, 0.2, P("05", T_LBL), anchor="m", wrap=False, check=False)
line(s, 6.5 + 2.35, PYn + WH / 2, spine, PYn + WH / 2, INK, 1.0)
ys = [4.16, 4.83, 5.5]
line(s, spine, ys[0] + 0.27, spine, ys[2] + 0.27, INK, 1.0)
for (nm, sb), y in zip(rms, ys):
    node(s, RX, y, RW, 0.54, nm, sb, size=10)
    arrow(s, spine, y + 0.27, RX, y + 0.27)
# 레거시
node(s, 3.95, PYn, 1.95, WH, "ledger-db", "legacy · 읽기 전용 예정", dash="dash", color=GRY)
line(s, 3.95 + 1.95, PYn + WH / 2, 6.5, PYn + WH / 2, GRY, 0.75, dash="dash")
text(s, 5.95, PYn + WH / 2 + 0.04, 0.6, 0.2, P("백필", T_LBL), anchor="m", wrap=False, check=False)
text(s, ML, 4.5, 2.45, 0.62, [P("// write path 01-03", T_CAPI, ls=1.3), P("행 잠금 없음 · p99 64ms", T_CAP, ls=1.3)], anchor="t")
text(s, ML, 5.3, 2.45, 0.62, [P("// read path 03-05", T_CAPI, ls=1.3), P("투영 지연 p99 2초 이하", T_CAP, ls=1.3)], anchor="t")
text(s, ML, 6.18, CW, 0.25, P([("// ", S("mono", 9.5, G2)),
                               ("정산 배치와 가맹점 대시보드는 읽기 모델만 조회한다 — ledger-db 프라이머리에는 더 붙지 않는다.", S("mono", 9.5, GRY))]),
     anchor="m")

# ════════════════════════════════════════════════════════════════════
# 11 코드 목록 — 이벤트 스키마
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "code-listing", "코드는 IBM Plex Mono 11.5pt, 0.25in 행 피치(거터와 같은 그리드)로 붙입니다. 주석은 회색, 키워드만 굵게. "
        "핵심 줄은 왼쪽 2pt 변경 막대로 표시하고, 오른쪽 여백 노트와 헤어라인 지시선으로 잇습니다.")
kicker(s, "2.3", "schema")
title(s, "이벤트 한 건은 필드 여덟 개 — 멱등 키와 정수 금액이 이중 기록과 반올림 오차를 막는다")
CK = S("mono", 11.5, INK)
CKB = S("monob", 11.5, INK)
CC = S("mono", 11.5, GRY)
code = [
    [("// ledger/events/v1/entry_posted.proto", CC)],
    [("message", CKB), (" LedgerEntryPosted {", CK)],
    [("  string entry_id       = 1;", CK), ("  // uuid v7, 멱등 키", CC)],
    [("  int64  account_id     = 2;", CK)],
    [("  int64  amount_minor   = 3;", CK), ("  // 원 단위 정수", CC)],
    [("  string currency       = 4;", CK), ('  // "KRW"', CC)],
    [("  string reason         = 5;", CK), ("  // payment | refund | fee | payout", CC)],
    [("  string correlation_id = 6;", CK), ("  // 원거래 연결", CC)],
    [("  int64  occurred_at_ms = 7;", CK)],
    [("  int32  schema_version = 8;", CK), ("  // 추가만 허용", CC)],
    [("}", CK)],
]
CY0 = ROW(8) + 0.06
text(s, ML, CY0, 7.4, 0.25 * len(code), [P(r, lsp=18) for r in code], wrap=False, check=False)
mark = {2: ("entry_id", "같은 결제가 두 번 들어와도 한 줄만 남는다. 재시도 부하 시험 중복 0건."),
        4: ("amount_minor", "부동소수 금액 금지. 2026-q3 반올림 대사 차이 1,284건이 사라진다."),
        9: ("schema_version", "필드 추가만 허용. 삭제·의미 변경은 새 이벤트 타입으로 낸다.")}
NX = 8.5
ny = [2.62, 3.72, 4.82]
for (li, (fld, msg)), y in zip(mark.items(), ny):
    ly = CY0 + li * 0.25 + 0.125
    box(s, ML - 0.14, ly - 0.1, 0.03, 0.2, fill=INK)
    endx = ML + text_w("".join(t for t, _ in code[li]), CK) / 72 + 0.1
    line(s, endx, ly, NX - 0.12, ly, G2, 0.5)
    line(s, NX - 0.12, ly, NX - 0.12, y + 0.12, G2, 0.5)
    text(s, NX, y, MR - NX, 0.24, P(fld, S("monob", 10.5, INK)), anchor="m", wrap=False, check=False)
    text(s, NX, y + 0.27, MR - NX, 0.62, P(msg, S("mono", 9.5, GRY), ls=1.3))
text(s, ML, 5.68, CW, 0.25, P([("// ", S("mono", 9.5, G2)),
                               ("이벤트 타입 6종: posted · reversed · held · released · settled · adjusted", S("mono", 9.5, GRY))]),
     anchor="m")
src(s, "주: 필드 번호는 바꾸지 않는다. 금액 단위는 통화의 최소 단위(KRW = 1원). 출처: payments-platform 스키마 저장소 v1 초안(가상).", y=6.36, h=0.36)

# ════════════════════════════════════════════════════════════════════
# 12 누적 가로 막대 — 지연 분해
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "stacked-breakdown", "네이티브 누적 가로 막대. 구간은 흰 채움 + 1pt 잉크 외곽선, 결론 구간 하나만 잉크 솔리드. "
        "값·이름은 막대 위(현행)·아래(제안)에 직접 표기하고, 기준선(slo·목표)은 차트 뒤에 두어 막대가 가리게 합니다.")
kicker(s, "2.4", "result")
title(s, "행 잠금 대기 118ms가 사라지면서 p99는 212ms에서 64ms로 70% 줄어든다")
fx, fy, fw, fh = ML, 2.72, CW, 3.2
PL2 = (0.16, 0.06, 0.62, 0.88)
cc2, bh2, vx2, (X2, Y2, W2, H2) = bar_geom(fx, fy, fw, fh, PL2, 2, 160, 240, horizontal=True)
for v, lab, dsh, col in ((SLO, "slo 150", "dash", GRY), (80, "목표 80", "dot", INK)):
    line(s, vx2(v), Y2 - 0.02, vx2(v), Y2 + H2, col, 0.75, dash=dsh)
    text(s, vx2(v) - 0.05, Y2 + H2 + 0.03, 1.0, 0.2, P(lab, S("mono", 8.5, col)), anchor="m", wrap=False, check=False)
segs = ["행 잠금 대기", "인덱스 갱신", "복제·fsync", "로그 append", "앱 처리"]
now = [118, 46, 31, None, 17]
prop = [None, None, 29, 21, 14]
cd = CategoryChartData()
cd.categories = ["현행", "제안 c"]
for nm, a, b in zip(segs, now, prop):
    cd.add_series(nm, [a, b], number_format="0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 9, GRY, face="mono", plot_layout=PL2)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 240, 0
axis_style(ch.category_axis, visible=False)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width, pl.overlap = 160, 100
for i, sr in enumerate(pl.series):
    if i == 0:
        fill_of(sr.format, INK, line=INK, lw=1.0)
    else:
        fill_of(sr.format, WHT, line=INK, lw=1.0)
chart_fonts(ch, ea="Pretendard", latin="IBM Plex Mono")
yb0, yb1 = cc2(0), cc2(1)
acc = 0
for nm, v in BRK_NOW:
    x0 = vx2(acc)
    text(s, x0 + 0.04, yb0 - bh2 / 2 - 0.5, max(0.45, vx2(acc + v) - x0 - 0.06), 0.46,
         [P(str(v), S("monob" if acc == 0 else "mono", 11.5, INK), ls=1.0), P(nm, T_LBL, ls=1.0)],
         anchor="b", wrap=False, check=False)
    acc += v
acc = 0
for nm, v in BRK_C:
    x0 = vx2(acc)
    text(s, x0 + 0.04, yb1 + bh2 / 2 + 0.04, 0.6, 0.46,
         [P(str(v), S("mono", 11.5, INK), ls=1.0), P(nm, T_LBL, ls=1.0)], anchor="t", wrap=False, check=False)
    acc += v
for yb, a, b in ((yb0, "현행", "ledger-db"), (yb1, "제안 c", "event-log")):
    text(s, ML, yb - 0.28, 1.5, 0.56, [P(a, S(GM, 14, INK, spc=-0.3), ls=1.0), P(b, T_LBL, ls=1.0)], anchor="m",
         wrap=False, check=False)
text(s, vx2(212) + 0.15, yb0 - 0.32, 2.0, 0.64, P([("212", S(GL, 40, INK, spc=-1)), (" ms", S("mono", 12, GRY))]),
     anchor="m", wrap=False, check=False)
text(s, vx2(80) + 0.15, yb1 - 0.32, 1.6, 0.64, P([("64", S(GL, 40, INK, spc=-1)), (" ms", S("mono", 12, GRY))]),
     anchor="m", wrap=False, check=False)
text(s, 7.4, yb1 - 0.3, MR - 7.4, 0.6, [P("-148ms  (-70%)", S(GSB, 14, INK)),
                                   P("잠금 -118 · 인덱스 -46 · 복제 -2 · 앱 -3 · append +21", T_CAP)], anchor="m")
src(s, "주: 7,000 tps 합성 부하 30분(2026-11-18), 분산 추적 스팬으로 p99 기여도를 분해. 현행은 2026-q3 운영 실측. "
       "출처: payments-platform 부하 시험 리포트 lt-2611(가상).", y=6.3, h=0.4)

divider(3, "alternatives", "세 가지 대안과 그 대가",
        "수직 확장(a)은 2027-q1에 다시 한계에 닿는다. 샤딩(b)은 교차 샤드 이체 7.4%가 발목을 잡는다.", "p.14-16", DIV_RULE)

# ════════════════════════════════════════════════════════════════════
# 14 대안 비교 표
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "options-table", "네이티브 표. 면 채움 없이 머리글 아래 1pt 잉크, 행 사이 0.5pt 회색 헤어라인. 제안 열만 1.5pt 외곽선으로 두르고 값을 굵게, "
        "위에 'proposed' 라벨과 커서를 붙입니다. 판정 행은 [x]/[ ] 체크박스 문법.")
kicker(s, "3.1", "options")
title(s, "c안은 구축이 가장 오래 걸리지만(24주) 처리 한계·3년 비용·감사 추적에서 모두 앞선다")
cols = [2.45, 2.62, 2.62, 2.843]
hdr = ["기준", "a · 수직 확장", "b · 샤딩 16개", "c · 이벤트 로그"]
rows = [("접근", "192 vcpu로 증설 + 읽기 복제 4", "account_id 해시 16 샤드", "append-only 로그 + cqrs 투영"),
        ("처리 한계 · p99 150ms", "2,600 tps", "12,000 tps", "18,000 tps"),
        ("p99 쓰기 @ 7,000 tps", "한계 초과", "96 ms", "64 ms"),
        ("3년 tco", "14.4억 원", "14.0억 원", "11.8억 원"),
        ("구축 기간", "4주", "20주", "24주"),
        ("감사 추적", "부분 — 트리거 로그", "부분 — 샤드별 로그", "완전 — 이벤트 재생"),
        ("2028 피크 6,700 tps", "[ ] 0.39x", "[x] 1.79x", "[x] 2.69x")]
TY = 2.82
tb = Table(s, ML, TY, cols, [0.42] + [0.44] * len(rows))
for c, h in enumerate(hdr):
    tb.cell(0, c, P(h, S(GM, 11.5, INK if c else GRY, spc=-0.2)), anchor="m", ml=0.1)
for r, row in enumerate(rows, start=1):
    for c, v in enumerate(row):
        if c == 0:
            stc = T_SMM
        elif c == 3:
            stc = S("monob", 10.5, INK)
        else:
            stc = S("mono", 10.5, GRY if v.startswith("[ ]") or v == "한계 초과" else INK)
        tb.cell(r, c, P(v, stc), anchor="m", ml=0.1)
tb.hline(0, INK, 1.0)
for r in range(1, len(rows)):
    tb.hline(r, G2, 0.5)
for r in range(len(rows) + 1):
    tb.border(r, 3, "L", INK, 1.5)
    tb.border(r, 3, "R", INK, 1.5)
tb.border(0, 3, "T", INK, 1.5)
tb.border(len(rows), 3, "B", INK, 1.5)
tb.finalize()
pxc = ML + sum(cols[:3])
text(s, pxc, TY - 0.3, 1.5, 0.24, P("proposed", S("mono", 9, INK)), anchor="m", wrap=False, check=False)
cursor(s, pxc + text_w("proposed", S("mono", 9, INK)) / 72 + 0.06, TY - 0.27, 0.07, 0.17)
src(s, "주: 처리 한계 = p99 150ms를 30분 유지한 최대 tps(스테이징, 2026-11). 3년 tco = 인프라 + 구축 인건비 + 운영 인건비. "
       "2028 피크는 2026-q3 피크 1,850 tps에 연 1.9배 성장 가정. 출처: lt-2611, 재무시스템팀 tco 모델(가상).", y=6.34, h=0.4)

# ════════════════════════════════════════════════════════════════════
# 15 세로 막대 — 처리 한계
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "capacity-bars", "네이티브 세로 막대, 막대 폭:간격 = 3:2. 비교 막대는 흰 채움 + 1pt 외곽선, 결론 막대 하나만 잉크 솔리드(커서). "
        "기준선 두 개(현재 피크·2028 예측)는 차트 뒤에 그리고 오른쪽 끝에 이름을 직접 붙입니다.")
kicker(s, "3.2", "capacity")
title(s, "p99 150ms를 지키며 2028년 예측 피크 6,700 tps의 2배 이상을 받는 안은 c 하나다")
fx, fy, fw, fh = ML, 2.6, 8.55, 3.45
PL3 = (0.0, 0.10, 1.0, 0.80)
cc3, bw3, vy3, (X3, Y3, W3, H3) = bar_geom(fx, fy, fw, fh, PL3, 4, 67, 20000)
RLX = X3 + W3 + 0.15
for v, dsh, col, lab, sub_ in ((PEAK_NOW, "dot", GRY, "현재 피크 1,850", "2026-q3"),
                               (PEAK_28, "dash", INK, "2028-q3 예측 6,700", "연 1.9배 성장 가정")):
    line(s, X3, vy3(v), RLX - 0.05, vy3(v), col, 0.75, dash=dsh)
    text(s, RLX, vy3(v) - 0.2, MR - RLX, 0.4, [P(lab, S("mono", 9.5, col), ls=1.0), P(sub_, T_LBL, ls=1.0)], anchor="m",
         wrap=False, check=False)
cd = CategoryChartData()
cd.categories = [c for c, _ in CAP]
cd.add_series("최대 지속 처리량 (tps)", [v for _, v in CAP], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(fx), E(fy), E(fw), E(fh), cd).chart
chart_base(ch, 9.5, GRY, face="mono", plot_layout=PL3)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 20000, 0
axis_style(ch.category_axis, INK, 10, line=INK, lw=1.0, face="mono")
pl = ch.plots[0]
pl.gap_width = 67
sr = pl.series[0]
fill_of(sr.format, WHT, line=INK, lw=1.0)
fill_of(sr.points[3].format, INK, line=INK, lw=1.0)
dl = sr.data_labels
dl.show_value = True
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.number_format, dl.number_format_is_linked = "#,##0", False
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(11), rgb(INK), "IBM Plex Mono"
chart_fonts(ch, ea="Pretendard", latin="IBM Plex Mono")
for i, (_, v) in enumerate(CAP):
    text(s, cc3(i) - 0.6, 6.1, 1.2, 0.2, P(f"{v / PEAK_28:.2f}x", S("monob" if i == 3 else "mono", 9, INK if i == 3 else GRY), a="c"),
         anchor="m", wrap=False, check=False)
text(s, RLX, 6.1, 1.6, 0.2, P("← 2028 피크 대비", T_LBL), anchor="m", wrap=False, check=False)
text(s, RLX, 2.66, MR - RLX, 1.5, [P("// 측정 조건", S("mono", 9, G2), ls=1.3),
                                   P("p99 150ms를 30분 유지한 최대 tps. 스테이징, 운영 데이터 10% 샘플.", T_CAP, ls=1.3)])
src(s, "주: c안 18,000 tps는 파티션 32개 기준, 파티션 64개 시험 예정. 출처: lt-2611 부하 시험(가상), 2026-11.", y=6.42, h=0.22)

# ════════════════════════════════════════════════════════════════════
# 16 2×2 트레이드오프
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "tradeoff-matrix", "두 축은 1pt 잉크 실선, 사분면 채움 없음. 의미 있는 경계(2028 피크 = 1.0x)는 잉크 점선으로, 중간값 경계는 회색 점선으로 긋습니다. "
        "비교안은 외곽선 원, 제안안만 잉크 사각(커서). 점을 옮기면 라벨을 점 오른쪽 0.12in에 다시 붙이세요.")
kicker(s, "3.3", "trade-off")
title(s, "b안도 2028 피크를 넘지만 운영 복잡도가 가장 높다 — 교차 샤드 이체 7.4%에 2단계 커밋이 필요하다")
OX, OY, XL_, YT = 2.25, 6.05, 8.55, 2.85


def mx(c):
    return OX + (XL_ - OX) * c / 10


def my(h):
    return OY - (OY - YT) * h / 3.0


line(s, mx(5), YT, mx(5), OY, G2, 0.75, dash="dot")
line(s, OX, my(1.0), XL_, my(1.0), INK, 0.75, dash="dash")
line(s, OX, OY, XL_ + 0.05, OY, INK, 1.0, tail="arrow")
line(s, OX, OY, OX, YT - 0.08, INK, 1.0, tail="arrow")
for h in (1.0, 2.0, 3.0):
    text(s, OX - 0.6, my(h) - 0.1, 0.5, 0.2, P(f"{h:.1f}x", T_LBL, a="r"), anchor="m", wrap=False, check=False)
for c in (0, 5, 10):
    text(s, mx(c) - 0.3, OY + 0.05, 0.6, 0.2, P(str(c), T_LBL, a="c"), anchor="m", wrap=False, check=False)
text(s, XL_ - 3.0, OY + 0.05, 2.75, 0.2, P("운영 복잡도 (0-10)", T_LBLI, a="r"), anchor="m", wrap=False, check=False)
text(s, OX - 0.6, YT - 0.36, 4.0, 0.22, P("처리 여유 — 2028 피크 대비 배수", T_LBLI), anchor="m", wrap=False, check=False)
text(s, XL_ - 3.0, my(1.0) - 0.24, 3.0, 0.2, P("1.0x = 2028 피크 6,700 tps", T_LBL, a="r"), anchor="m", wrap=False, check=False)
for (qx, qy, qt) in ((OX + 0.12, YT + 0.05, "단순 · 충분 — 해당 안 없음"), (mx(5) + 0.12, YT + 0.05, "충분 · 복잡"),
                     (OX + 0.12, my(1.0) + 0.08, "단순 · 부족"), (mx(5) + 0.12, my(1.0) + 0.08, "복잡 · 부족")):
    text(s, qx, qy, 3.0, 0.2, P(qt, T_CAP), anchor="m", wrap=False, check=False)
pts = [("현행", 1.5, 0.21, "0.21x"), ("a 수직 확장", 2.5, 0.39, "0.39x"), ("b 샤딩", 8.0, 1.79, "1.79x"), ("c 이벤트 로그", 5.5, 2.69, "2.69x")]
R = 0.055
for nm, c, h, lab in pts:
    x, y = mx(c), my(h)
    if nm.startswith("c"):
        cursor(s, x - 0.065, y - 0.065, 0.13, 0.13)
        text(s, x + 0.14, y - 0.13, 2.6, 0.26, P([(nm, S("monob", 10.5, INK)), ("  " + lab, S("mono", 10.5, INK))]),
             anchor="m", wrap=False, check=False)
    else:
        box(s, x - R, y - R, 2 * R, 2 * R, fill=WHT, line=INK, lw=1.0, shape="oval")
        if nm.startswith("a"):
            text(s, x + 0.12, y - 0.32, 2.0, 0.24, P([(nm, T_SM), ("  " + lab, T_SMM)]), anchor="m", wrap=False, check=False)
        else:
            text(s, x + 0.12, y - 0.12, 2.0, 0.24, P([(nm, T_SM), ("  " + lab, T_SMM)]), anchor="m", wrap=False, check=False)
x1, y1, x2, y2 = mx(1.5), my(0.21), mx(5.5), my(2.69)
arrow(s, x1 + 0.05, y1 - 0.07, x2 - 0.09, y2 + 0.1, GRY, 0.75, dash="dash")
text(s, (x1 + x2) / 2 + 0.08, (y1 + y2) / 2 - 0.05, 1.6, 0.2, P("전환 경로 · 24주", T_LBL), anchor="m", wrap=False, check=False)
NX = 9.15
side = [("// 복잡도 점수", "현행 1.5 · a 2.5 · b 8.0 · c 5.5", "운영 구성 요소 수 + 장애 모드 수, sre 3인 평가 평균"),
        ("// b의 대가", "교차 샤드 이체 7.4%가 2단계 커밋을 거친다", "리샤딩 연 1회 예상, 회당 쓰기 동결 40분"),
        ("// c의 대가", "투영 지연과 스키마 버전 규칙을 운영한다", "투영 지연 p99 2초 이하 · 필드 추가만 허용")]
for i, (h, a, b) in enumerate(side):
    y = 2.72 + i * 1.2
    text(s, NX, y, MR - NX, 0.2, P(h, S("mono", 9, G2)), anchor="m", wrap=False, check=False)
    text(s, NX, y + 0.24, MR - NX, 0.42, P(a, S("mono", 10.5, INK), ls=1.2))
    text(s, NX, y + 0.66, MR - NX, 0.4, P(b, T_CAP, ls=1.2))

divider(4, "migration", "24주, 다운타임 0으로 옮긴다",
        "8주 동안 두 원장에 함께 쓰고, 6주 동안 그림자 읽기로 대조한 뒤 1%에서 100%까지 단계적으로 옮긴다.", "p.18-19", DIV_RULE)

# ════════════════════════════════════════════════════════════════════
# 18 마이그레이션 간트 + 체크리스트
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "migration-gantt", "주 단위 간트. 단계 막대는 1pt 외곽선, 임계 단계 하나만 잉크 솔리드(주차 경계는 흰 헤어라인). "
        "게이트는 잉크 작은 사각(커서) + 세로 점선, 'now'는 축 시작 앞의 커서. 하단 체크리스트는 [x] 완료(회색) · [~] 진행 · [ ] 대기.")
kicker(s, "4.1", "plan")
title(s, "dual-write 8주와 그림자 읽기 6주를 겹쳐 돌리고, 불일치 0건이 14일 이어져야 트래픽을 옮긴다")
GX0, GX1 = 4.55, MR
WK = (GX1 - GX0) / 24


def wx(n):
    return GX0 + (n - 1) * WK


for n, lab in ((1, "2027-01"), (5, "02"), (9, "03"), (13, "04"), (17, "05"), (22, "06")):
    text(s, wx(n) + 0.03, 2.56, 0.9, 0.22, P(lab, S("mono", 9, INK)), anchor="m", wrap=False, check=False)
    line(s, wx(n), 2.58, wx(n), 5.42, G3, 0.75)
for n in range(1, 25):
    text(s, wx(n), 2.8, WK, 0.2, P(str(n), S("mono", 7.5, G2), a="c"), anchor="m", wrap=False, check=False)
cursor(s, GX0 - 0.14, 2.82, 0.07, 0.16)
text(s, GX0 - 1.25, 2.8, 1.05, 0.2, P("now 12-03", S("mono", 8, INK), a="r"), anchor="m", wrap=False, check=False)
phases = [("p0", "준비 · 스키마·클러스터", 1, 3), ("p1", "dual-write", 4, 11), ("p2", "그림자 읽기·대조", 9, 14),
          ("p3", "단계 전환 1→100%", 15, 20), ("p4", "레거시 쓰기 종료", 21, 24)]
for i, (pid, nm, a, b) in enumerate(phases):
    y = 3.18 + i * 0.44
    cyb = y + 0.22
    text(s, ML, y, 0.4, 0.44, P(pid, S("monob", 10.5, INK)), anchor="m", wrap=False, check=False)
    text(s, ML + 0.45, y, 2.2, 0.44, P(nm, T_SM), anchor="m", wrap=False, check=False)
    text(s, 3.6, y, 0.75, 0.44, P(f"w{a}-{b}", T_LBL, a="r"), anchor="m", wrap=False, check=False)
    if pid == "p3":
        box(s, wx(a), cyb - 0.08, wx(b + 1) - wx(a), 0.16, fill=INK, line=INK, lw=1.0)
        for n in range(a + 1, b + 1):
            line(s, wx(n), cyb - 0.08, wx(n), cyb + 0.08, WHT, 0.75)
        for n, pct in zip(range(15, 20), ("1%", "5%", "25%", "50%", "100%")):
            text(s, wx(n), cyb - 0.31, 0.5, 0.18, P(pct, S("mono", 7.5, INK)), anchor="m", wrap=False, check=False)
    else:
        box(s, wx(a), cyb - 0.08, wx(b + 1) - wx(a), 0.16, fill=WHT, line=INK, lw=1.0)
gates = [("g1", "dual-write 시작 · 01-25", wx(4), 0), ("g2", "불일치 0 · 14일 · 04-11", wx(15), 1),
         ("g3", "100% 전환 · 05-23", wx(21), 0), ("g4", "레거시 쓰기 중단 · 05-31", wx(22), 1)]
GY = 5.47
for g, lab, x, rowi in gates:
    line(s, x, 3.12, x, GY, G2, 0.75, dash="dot")
    box(s, x - 0.05, GY - 0.05, 0.1, 0.1, fill=INK)
    ly = GY + 0.12 + rowi * 0.22
    if g in ("g2", "g3", "g4"):
        text(s, x - 2.4 + 0.06, ly, 2.4, 0.2, P([(g + " ", S("monob", 8.5, INK)), (lab, T_LBLI)], a="r"), anchor="m",
             wrap=False, check=False)
    else:
        text(s, x - 0.06, ly, 2.6, 0.2, P([(g + " ", S("monob", 8.5, INK)), (lab, T_LBLI)]), anchor="m", wrap=False, check=False)
text(s, ML, GY - 0.1, 2.5, 0.2, P("gates", T_LBL), anchor="m", wrap=False, check=False)
chk = [("[x]", "스파이크: append 18,000 tps 부하 시험 (2026-11)", GRY), ("[~]", "이벤트 스키마 rev.3 리뷰 중", INK),
       ("[ ]", "reconciler 구현 · 불일치 알림 연동", INK), ("[ ]", "롤백 런북 작성 · 리허설 2회", INK)]
for i, (bx_, t, col) in enumerate(chk):
    x = ML + (i % 2) * 5.3
    y = 6.12 + (i // 2) * 0.28
    text(s, x, y, 5.2, 0.26, P([(bx_ + " ", S("monob", 10.5, col)), (t, S("mono", 10.5, col))]), anchor="m")

# ════════════════════════════════════════════════════════════════════
# 19 시퀀스 다이어그램 — dual-write
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "sequence-diagram", "시퀀스 다이어그램. 참여자 머리는 1pt 외곽선 사각(핵심 하나만 1.5pt), 생명선은 회색 점선, 호출은 실선 + 열린 화살촉, "
        "응답은 점선. 메시지 번호 01~09를 라벨 앞에 붙입니다. 참여자를 늘리면 x 간격 2.2in를 유지하세요.")
kicker(s, "4.2", "dual-write")
title(s, "dual-write 동안 한 건을 두 원장에 함께 쓰고, 대조기가 매일 밤 잔액 차이 0을 확인한다")
LX = [2.2, 4.4, 6.6, 8.8, 11.0]
heads = [("payments-api", "client"), ("ledger-writer", "쓰기 서비스"), ("ledger-db", "legacy · postgres"),
         ("event-log", "append-only"), ("reconciler", "매일 02:00")]
HY, HH = 2.55, 0.5
for x, (nm, sb) in zip(LX, heads):
    node(s, x - 0.85, HY, 1.7, HH, nm, sb, emph=(nm == "event-log"), size=10)
    line(s, x, HY + HH, x, 6.6, G2, 0.75, dash="dash")
box(s, LX[1] - 0.05, 3.32, 0.1, 1.76, fill=WHT, line=INK, lw=0.75)
box(s, LX[4] - 0.05, 5.62, 0.1, 0.86, fill=WHT, line=INK, lw=0.75)
msgs = [(0, 1, 3.40, "01", "POST /entries · idem-key", False), (1, 2, 3.72, "02", "insert · update (tx)", False),
        (1, 3, 4.04, "03", "append(entry_posted)", False), (3, 1, 4.36, "04", "ack · offset 8,812,345", True),
        (1, 2, 4.68, "05", "COMMIT", False), (1, 0, 5.00, "06", "201 created · p99 +9ms", True),
        (4, 2, 5.72, "07", "잔액 스냅숏 읽기", False), (4, 3, 6.04, "08", "재생 -> 투영 잔액", False)]
for a, b, y, n, lab, ret in msgs:
    xa = LX[a] + (0.05 if b > a else -0.05)
    xb = LX[b] + (-0.05 if b > a else 0.05)
    arrow(s, xa, y, xb, y, INK, 0.75, dash="dash" if ret else None)
    lx0 = min(xa, xb) + 0.1
    text(s, lx0, y - 0.22, abs(xb - xa) - 0.15, 0.2, P([(n + " ", S("mono", 8.5, GRY)), (lab, T_LBLI)]), anchor="m",
         wrap=False, check=False)
line(s, ML, 5.3, MR, 5.3, G2, 0.5, dash="dot")
text(s, ML, 5.33, 3.0, 0.2, P("// 매일 02:00 kst — 대조", T_LBL), anchor="m", wrap=False, check=False)
xs = LX[4] + 0.05
line(s, xs, 6.22, xs + 0.32, 6.22, INK, 0.75)
line(s, xs + 0.32, 6.22, xs + 0.32, 6.42, INK, 0.75)
arrow(s, xs + 0.32, 6.42, xs + 0.02, 6.42, INK, 0.75)
text(s, 7.0, 6.22, LX[4] - 0.2 - 7.0, 0.2, P([("09 ", S("mono", 8.5, GRY)), ("차이 0 -> 계속 / 차이 > 0 -> 전환 중단", T_LBLI)], a="r"),
     anchor="m", wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 20 결정 기록 (ADR)
# ════════════════════════════════════════════════════════════════════
s = new(L_BODY, "decision-record", "결정 기록(ADR). 왼쪽은 status·decision·consequences 키:값, 결과는 +/- diff 문법. 오른쪽은 서명 체크리스트와 남은 질문. "
        "서명이 늘면 '[ ]'를 '[x]'로 바꾸고 날짜를 붙이세요. 마지막 줄 끝 커서는 다음 행동을 가리킵니다.")
kicker(s, "5.1", "decision")
title(s, "adr-0042: c안을 채택한다 — 남은 질문 두 개는 12월 10일 리뷰에서 닫는다")
KX, VX = ML, 3.0
for y, k, v in ((2.6, "status", "proposed -> accepted (12-10 예정)"), (2.9, "date", "2026-12-03 · rev.3")):
    text(s, KX, y, 1.5, 0.26, P(k, T_SMM), anchor="m", wrap=False, check=False)
    text(s, VX, y, 4.8, 0.26, P(v, T_SM), anchor="m", wrap=False, check=False)
text(s, KX, 3.3, 1.5, 0.3, P("decision", T_SMM), anchor="m", wrap=False, check=False)
text(s, VX, 3.3, 4.9, 1.0, P("정산 원장을 append-only 이벤트 로그로 옮기고, 잔액·명세·정산 리포트는 투영으로 만든다. 2027-01-04 착수, 24주.",
                             S(GM, 14.5, INK, spc=-0.3), lsp=22))
text(s, KX, 4.45, 1.5, 0.3, P("consequences", T_SMM), anchor="m", wrap=False, check=False)
cons = [("+", "쓰기 경로의 행 잠금이 사라진다 — p99 212 -> 64ms"),
        ("+", "잔액 변화를 모두 재생한다 — 감사 대응 3일 -> 2시간"),
        ("-", "읽기 모델은 최종 일관성 — 투영 지연 p99 2초 이하"),
        ("-", "dual-write 8주 동안 쓰기 비용 1.3배"),
        ("-", "스키마는 필드 추가만 — 변경은 새 이벤트 타입")]
for i, (m, t) in enumerate(cons):
    y = 4.45 + i * 0.34
    text(s, VX, y, 0.25, 0.3, P(m, S("monob", 11, INK if m == "+" else GRY)), anchor="m", wrap=False, check=False)
    text(s, VX + 0.3, y, 4.75, 0.3, P(t, S("mono", 10.5, INK if m == "+" else GRY)), anchor="m")
RX2 = 8.45
text(s, RX2, 2.6, 3.4, 0.26, P([("sign-off", T_SMM), ("   2/4", S("mono", 10.5, INK))]), anchor="m", wrap=False, check=False)
signs = [("[x]", "sre", "서민재 · 12-01", True), ("[x]", "보안", "정하늘 · 12-02", True),
         ("[ ]", "재무", "오세라", False), ("[ ]", "cto", "강태오", False)]
for i, (b, role, who, done) in enumerate(signs):
    y = 2.92 + i * 0.3
    text(s, RX2, y, 3.48, 0.28, P([(b + " ", S("monob", 10.5, INK if done else GRY)), (f"{role:<5}", S("mono", 10.5, INK)),
                                  (who, S("mono", 10.5, GRY))]), anchor="m", wrap=False, check=False)
text(s, RX2, 4.25, 3.4, 0.26, P("open questions", T_SMM), anchor="m", wrap=False, check=False)
qs = [("q1", "투영 지연 2초를 정산팀 마감 업무가 받아들이는가"),
      ("q2", "이벤트 보존 기간 — 보존 의무 5년 vs 스토리지 비용 연 0.4억 원")]
for i, (q, t) in enumerate(qs):
    y = 4.57 + i * 0.66
    text(s, RX2, y, 0.4, 0.26, P(q, S("monob", 10.5, INK)), anchor="m", wrap=False, check=False)
    text(s, RX2 + 0.42, y + 0.01, MR - RX2 - 0.42, 0.58, P(t, S("mono", 10, INK), ls=1.25))
nx_ = "-> 12-10 14:00 리뷰에서 둘 다 닫는다"
nst = S("mono", 10.5, INK)
text(s, RX2, 6.05, 3.48, 0.28, P(nx_, nst), anchor="m", wrap=False, check=False)
cursor(s, RX2 + text_w(nx_, nst) / 72 + 0.06, 6.05 + 0.06, 0.08, 0.17)

# ════════════════════════════════════════════════════════════════════
# 21 마무리 — eof
# ════════════════════════════════════════════════════════════════════
s = new(L_BLANK, "closing-eof", "마무리. 'eof'를 300pt로 두고 블록 커서를 붙여 표지와 짝을 맞춥니다. 거터는 행 번호 대신 '~'(버퍼 끝)로 바꿨습니다. "
        "하단 상태 줄 4칸에 의견 채널·리뷰 일정·문서 번호·작성자를 씁니다.")
gutter(s, ["~"] * 23)
text(s, ML, ROW(2), 9, 0.25, P([("// ", S("mono", 9.5, G2)), ("끝까지 읽어 주셔서 고맙습니다. 의견은 12월 10일 18:00까지 받습니다.", S("mono", 9.5, GRY))]),
     anchor="m", wrap=False, check=False)
st = S(GL, 300, INK, spc=-9)
BLc = 4.62
bx, _ = giant(s, "eof", st, ML, BLc, lsb=67)
pitch = (0.6 * 300 - 9) / 72
ink_r = bx + 2 * pitch + 0.527 * 300 / 72
cursor(s, ink_r + 0.24, BLc - 0.71 * 300 / 72, 0.5, 0.71 * 300 / 72)
line(s, ML, 6.0, MR, 6.0, INK, 1.0)
cl = [("comments", "#payments-platform 채널"), ("review", "2026-12-10 14:00 · 8층 b"),
      ("doc", "rfc-0042 · rev.3"), ("authors", "한지원 · 박도윤")]
for i, (k, v) in enumerate(cl):
    x = ML + i * 2.65
    text(s, x, 6.12, 2.5, 0.2, P(k, T_LBL), wrap=False, check=False)
    text(s, x, 6.34, 2.55, 0.25, P(v, S("mono", 10.5, INK)))

# ── 저장 ──────────────────────────────────────────────────────────────
assert len(NAMES) == N_SLIDES, len(NAMES)
D.save(os.path.join(HERE, "template.pptx"))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 4, 5, 6, 11, 18], open(os.path.join(HERE, "_preview.json"), "w"))
if WARN:
    print("\n".join(WARN))
