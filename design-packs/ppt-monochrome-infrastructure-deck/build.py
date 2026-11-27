# -*- coding: utf-8 -*-
"""ppt-monochrome-infrastructure-deck v5 — 인프라 펀드 투자자 총회 네이티브 템플릿(21장).
가상 운용사 '세로인프라자산운용', 가상 펀드 'SIP 코어인프라 II'. 모든 수치는 서로 맞물린다(하단 NUM 표 참고).
"""
import os, sys, json
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))
from kit import *                      # noqa
from kit import _check_fit, _strip_style
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn

# ── 팔레트(원본 tokens.json 그대로 + 회색 틴트 2개) ─────────────────────
INK, MUT, DIS, SUR, WHT = "000000", "666666", "999999", "F2F2F2", "FFFFFF"
FNT = "CCCCCC"          # 추가 틴트: 간트 분기선 전용
G3, G4, G5, G6, G7 = "geist-300", "geist-400", "geist-500", "geist-600", "geist-700"
M3, M4, M5, M6 = "geistmono-300", "geistmono-400", "geistmono-500", "geistmono-600"

SW, SH = 13.333, 7.5
ML, CR = 0.7, 12.633
CW = CR - ML
GUT = 0.16
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


KICK = S(M4, 8, MUT, spc=1.2)
FOOT = S(M4, 7, MUT)

# ── 숫자 원장(덱 전체 SSOT) ─────────────────────────────────────────
VALS = [3.1, 4.4, 5.2, 5.9, 6.3, 6.5, 6.8, 7.1]           # 분배수익률 2019~2026E
YRS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026E"]
# 자산: id, 이름, 섹터, 구조, 지분, 투자금, 가동률, 잔여, 매출, EBITDA, 마진
ASSETS = [
    ("A1", "서해연결 유료도로", "교통", "수요 연동 · BTO", "100%", 2600, 99.4, "21.0", 560, 412, "73.6", "BTO · 34.2km"),
    ("A2", "광양 컨테이너터미널", "교통", "수요 연동", "51%", 1400, 84.0, "24.0", 350, 198, "56.6", "선석 3 · 연 140만 TEU"),
    ("A3", "평택 데이터센터", "디지털", "장기 임대", "70%", 2400, 92.4, "8.6", 620, 336, "54.2", "IT 40MW · 임차 11곳"),
    ("A4", "영암 태양광 단지", "에너지", "장기 PPA", "100%", 1200, 99.1, "18.0", 190, 152, "80.0", "120MW · PPA 20년"),
    ("A5", "세종 ESS", "에너지", "가용성 지급", "80%", 900, 97.2, "13.0", 160, 114, "71.3", "200MWh · 용량 계약"),
    ("A6", "남부 하수처리시설", "환경", "가용성 · BTL", "100%", 1500, 98.6, "17.0", 240, 168, "70.0", "BTL · 일 18만 톤"),
]
assert sum(a[5] for a in ASSETS) == 10000 and sum(a[9] for a in ASSETS) == 1380 and sum(a[8] for a in ASSETS) == 2120
assert abs(sum(a[5] * a[6] for a in ASSETS) / 10000 - 95.2) < 0.05
assert 1380 - 90 - 140 - 300 - 140 - 30 == 680

# ── 덱·레이아웃 ───────────────────────────────────────────────────
D = Deck({"name": "SIP Mono Infrastructure",
          "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": SUR, "accent1": INK, "accent2": MUT,
                     "accent3": DIS, "accent4": FNT, "accent5": SUR, "accent6": "333333",
                     "hlink": INK, "folHlink": MUT},
          "major": "Pretendard SemiBold", "minor": "Pretendard"})
L_COVER, L_BODY, L_DIV, L_SHOW = "IF 01 표지 · 스카이라인", "IF 02 본문 · 결론 제목", "IF 03 간지 · 블랙 슬래브", "IF 04 쇼피스 · 빈 도면"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_DIV, 6: L_SHOW})


def ph_of(obj, *types):
    return [p for p in obj.placeholders if p.placeholder_format.type in types]


lc, lb, ld = D.layouts[L_COVER], D.layouts[L_BODY], D.layouts[L_DIV]
style_placeholder(ph_of(lc, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 1.03, 6.0, 1.62, 46, G7, INK,
                  spc=-1.4, ls=1.04, anchor="b", prompt="표지 제목 — 두 줄 메시지")
style_placeholder(ph_of(lc, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 2.85, 4.75, 0.62, 11.5, G4, MUT,
                  ls=1.35, prompt="부제 — 행사명 · 핵심 수치")
style_placeholder(ph_of(lb, PP_PLACEHOLDER.TITLE)[0], ML, 0.80, CW, 0.92, 26, G6, INK, spc=-0.6, ls=1.05,
                  anchor="b", prompt="결론 문장 제목 — 주어 + 수치 + 결론, 최대 2줄")
style_placeholder(ph_of(ld, PP_PLACEHOLDER.TITLE)[0], 8.55, 1.55, 4.08, 1.3, 36, G7, INK, spc=-1.0, ls=1.08,
                  anchor="b", prompt="섹션 제목")
style_placeholder(ph_of(ld, PP_PLACEHOLDER.BODY)[0], 8.55, 3.05, 4.08, 1.0, 11, G4, MUT, ls=1.45,
                  prompt="이 섹션이 답하는 질문 한 문장")


# ── 로컬 헬퍼 ────────────────────────────────────────────────────
def segs(s, lst, color, lw=0.5, dash=None):
    """여러 선분을 자유형 1개로(move_to 서브패스). 2차원으로 퍼진 묶음에만 쓴다."""
    a = lst[0]
    fb = s.shapes.build_freeform(E(a[0]), E(a[1]), scale=1.0)
    fb.add_line_segments([(E(a[2]), E(a[3]))], close=False)
    for (x1, y1, x2, y2) in lst[1:]:
        fb.move_to(E(x1), E(y1))
        fb.add_line_segments([(E(x2), E(y2))], close=False)
    sh = fb.convert_to_shape()
    _strip_style(sh)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = Pt(lw)
    if dash:
        sh.line.dash_style = dash
    return sh


def crosses(s, xs, ys, arm, color, lw=0.5, skip=()):
    """도면 정합 표식(+) 필드."""
    lst = []
    for x in xs:
        for y in ys:
            if any(r[0] - arm <= x <= r[0] + r[2] + arm and r[1] - arm <= y <= r[1] + r[3] + arm for r in skip):
                continue
            lst += [(x - arm, y, x + arm, y), (x, y - arm, x, y + arm)]
    return segs(s, lst, color, lw)


def kick(s, t, color=MUT, y=0.55):
    text(s, ML, y, 9.0, 0.22, P(t, S(M4, 8, color, spc=1.2)))


def foot(s, note, src):
    text(s, ML, 6.9, 8.65, 0.4, [P(note, FOOT, ls=1.2), P(src, FOOT, ls=1.2)])


def title(s, t):
    st = S(G6, 26, INK, spc=-0.6)
    fill_tf(s.shapes.title.text_frame, P(t, st, ls=1.05))
    _check_fit(P(t, st, ls=1.05), CW, 0.92, label="title")


def sq(s, x, y, d=0.1, fill=WHT, lw=1.0, color=INK):
    return box(s, x - d / 2, y - d / 2, d, d, fill, color, lw)


def bracket(s, x1, x2, y, t=0.07, color=INK, lw=0.75):
    return poly(s, [(x1, y + t), (x1, y), (x2, y), (x2, y + t)], None, color, lw, closed=False)


def dimline(s, x1, x2, y, label, st, color=INK):
    line(s, x1, y, x2, y, color, 0.5)
    line(s, x1, y - 0.07, x1, y + 0.07, color, 0.5)
    line(s, x2, y - 0.07, x2, y + 0.07, color, 0.5)
    w = text_fit_w(P(label, st)) + 0.18
    box(s, (x1 + x2) / 2 - w / 2, y - 0.1, w, 0.2, WHT, None, paras=P(label, st, a="c"), inset=0.0, inset_tb=0.0)


def step_pts(x0, bw, base, scale, vals, close_base=True):
    pts = [(x0, base)] if close_base else []
    for i, v in enumerate(vals):
        y = base - v * scale
        pts += [(x0 + i * bw, y), (x0 + (i + 1) * bw, y)]
    return pts


def dashed(sh, style=MSO_LINE_DASH_STYLE.DASH):
    sh.line.dash_style = style
    return sh


def bignum(txt, f, size, color=INK, spc=-1.0):
    """모노 큰 숫자: 소수점 앞뒤 빈 칸을 좁힌다(소수점 좌우 런만 음수 자간)."""
    i = txt.find(".")
    if i <= 0:
        return [(txt, S(f, size, color, spc=spc))]
    tight = -0.2 * size
    runs = [(txt[:i - 1], S(f, size, color, spc=spc))] if i > 1 else []
    runs += [(txt[i - 1], S(f, size, color, spc=tight)), (".", S(f, size, color, spc=tight))]
    if txt[i + 1:]:
        runs.append((txt[i + 1:], S(f, size, color, spc=spc)))
    return runs


def kv(s, x, y, w, label, val, unit, big=13):
    text(s, x, y, w, 0.18, P(label, S(M4, 7, MUT, spc=0.4)))
    text(s, x, y + 0.19, w, 0.32, P([(val, S(M5, big, INK, spc=-0.2)), (unit, S(G4, 8.5, MUT))]))


# ── 레이아웃 정적 장식 ─────────────────────────────────────────────
sc = D.scratch()
D.move_to_layout(line(sc, ML, 1.80, CR, 1.80, INK, 1.0), L_BODY)


def title_block(lname):
    """도면 표제란 바닥글: 펀드 코드 | 문서 | SHEET 번호(필드)."""
    x0, y0, h = 9.533, 6.96, 0.27
    ws = [1.2, 1.05, 0.85]
    D.move_to_layout(box(sc, x0, y0, sum(ws), h, None, INK, 0.75), lname)
    xa, xb = x0 + ws[0], x0 + ws[0] + ws[1]
    D.move_to_layout(line(sc, xa, y0, xa, y0 + h, INK, 0.75), lname)
    D.move_to_layout(line(sc, xb, y0, xb, y0 + h, INK, 0.75), lname)
    D.move_to_layout(text(sc, x0 + 0.08, y0, ws[0] - 0.1, h, P("SIP · CIF II", S(M6, 7, INK, spc=0.8)), anchor="m"), lname)
    D.move_to_layout(text(sc, xa + 0.08, y0, ws[1] - 0.1, h, P("LP 2026.11", S(M4, 7, MUT, spc=0.6)), anchor="m"), lname)
    D.move_to_layout(text(sc, xb + 0.08, y0, 0.45, h, P("SHEET", S(M4, 6.5, MUT, spc=0.6)), anchor="m"), lname)
    D.move_to_layout(D.field_box(sc.shapes, xb + 0.5, y0 + 0.06, ws[2] - 0.58, 0.16, S(M6, 8, INK)), lname)


for _ln in (L_BODY, L_DIV, L_SHOW):
    title_block(_ln)
# 간지: 좌측 블랙 슬래브(60%) + 회색 정합 표식 필드
D.move_to_layout(box(sc, 0, 0, 8.0, SH, INK, None), L_DIV)
D.move_to_layout(crosses(sc, [ML + i * CW / 12 for i in range(8)], [0.55 + j * 0.6 for j in range(12)], 0.05, MUT, 0.5,
                         skip=[(0.6, 0.4, 3.0, 0.45), (6.1, 0.4, 1.8, 1.4)]), L_DIV)

# =====================================================================
# 01 표지
# =====================================================================
s = D.slide(L_COVER, notes="[IF 01 표지 · 스카이라인] 오른쪽 블록 8개는 분배수익률 2019~2026E를 그대로 높이로 쓴 데이터 스카이라인이다. "
            "값을 바꾸면 VALS 비례(최댓값 = 높이 6.5in)로 블록 높이와 블록 안 값 라벨을 함께 고친다. 전망 연도 블록만 점선 외곽선으로 둔다.")
X0c = 4.6
BWc = (SW - X0c) / 8
HM = 6.5


def topc(v):
    return SH - v / 7.1 * HM


blocks = [(X0c + i * BWc, topc(v)) for i, v in enumerate(VALS)]
skip = [(0.6, 0.45, 7.3, 0.4), (0.6, 1.1, 6.2, 1.6), (0.6, 2.75, 5.0, 0.8), (0.6, 5.85, 3.95, 1.3),
        (CR - 2.5, 0.42, 2.6, 0.45)] + [(bx, by - 0.08, BWc, SH) for bx, by in blocks]
crosses(s, [x for x in (ML + i * CW / 12 for i in range(13)) if x > 4.4], [0.55 + j * 0.6 for j in range(12)], 0.055, DIS, 0.5, skip)
for i, (bx, by) in enumerate(blocks):
    if i < 7:
        box(s, bx, by, BWc + 0.004, SH - by, INK, None)
    else:
        dashed(box(s, bx, by, BWc + 0.1, SH - by + 0.1, WHT, INK, 1.0))
fl = []
for i, (bx, by) in enumerate(blocks[:7]):
    for k in range(1, 8):
        yk = SH - k / 7.1 * HM
        if yk > by + 0.55:
            fl.append((bx, yk, bx + BWc, yk))
    if i < 6:
        fl.append((bx + BWc, by, bx + BWc, SH))
segs(s, fl, WHT, 0.5)
for i, ((bx, by), v, yr) in enumerate(zip(blocks, VALS, YRS)):
    c = WHT if i < 7 else INK
    text(s, bx + 0.1, by + 0.1, BWc - 0.15, 0.3, P(f"{v:.1f}", S(M5, 13, c, spc=-0.2)))
    text(s, bx + 0.1, SH - 0.36, BWc - 0.15, 0.2, P(yr, S(M4, 7.5, c, spc=0.6)))
text(s, blocks[0][0] + 0.1, blocks[0][1] + 0.4, BWc - 0.15, 0.2, P("분배수익률 %", S(M4, 7, WHT)))
text(s, ML, 0.55, 7.2, 0.22, P([("SERO INFRASTRUCTURE PARTNERS", S(M6, 8, INK, spc=1.4)),
                               ("   /   LP ANNUAL MEETING 2026", S(M4, 8, MUT, spc=1.4))]))
box(s, CR - 2.35, 0.5, 2.35, 0.28, None, INK, 0.75, paras=P("CONFIDENTIAL — LP 한정", S(M5, 7.5, INK, spc=1.0), a="c"))
st = S(G7, 46, INK, spc=-1.4)
fill_tf(s.shapes.title.text_frame, [P("멈추지 않는 자산,", st, ls=1.04), P("늘어나는 분배", st, ls=1.04)])
_check_fit([P("멈추지 않는 자산,", st, ls=1.04), P("늘어나는 분배", st, ls=1.04)], 6.0, 1.62, label="cover title")
sub = [p for p in s.placeholders if p.placeholder_format.idx == 1][0]
fill_tf(sub.text_frame, [P("SIP 코어인프라 II · 2026 연례 투자자 총회", S(G5, 11.5, INK), ls=1.35),
                         P("6개 자산 · 투자 1조 원 · 2025년 분배수익률 6.8%", S(G4, 11.5, MUT), ls=1.35)])
line(s, ML, 5.98, 4.35, 5.98, INK, 0.75)
for (lx, ly, lab, val) in ((ML, 6.08, "PREPARED BY", "세로인프라자산운용 IR실"), (ML + 1.85, 6.08, "DATE", "2026.11.27"),
                           (ML, 6.58, "DOC NO.", "SIP-CIF2-LP-2611"), (ML + 1.85, 6.58, "VERSION", "v1.0 — 총회 배포본")):
    text(s, lx, ly, 1.75, 0.18, P(lab, S(M4, 6.5, MUT, spc=0.8)))
    text(s, lx, ly + 0.18, 1.75, 0.24, P(val, S(G5, 9, INK)))

# =====================================================================
# 02 목차 + 시트 인덱스
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 목차 원형. 섹션 행은 번호·제목·요약·포함 시트·쪽 범위 5요소로 고정한다. "
            "하단 시트 인덱스는 도면 목록처럼 전 장을 정사각 셀로 보여 주며, 현재 장은 검정 채움, 간지는 굵은 테두리로 바꾼다.")
kick(s, "CONTENTS — 3 SECTIONS · 21 SHEETS")
title(s, "보고는 세 부분이다 — 무엇을 가졌고, 얼마를 벌었고, 다음 3년에 무엇을 하는가")
rows = [("01", "포트폴리오", "펀드 구조, 6개 자산, 매출이 어떤 계약에서 나오는가",
         ["06  펀드 구조", "07  자산 원장", "08  매출의 계약 구조"], "05—08"),
        ("02", "운영과 현금흐름", "가동률, 운영 루프, 분배수익률, EBITDA에서 분배까지",
         ["10  가동률", "11  운영 루프", "12  분배수익률 추이", "13  현금흐름 폭포"], "09—14"),
        ("03", "리스크와 다음 3년", "재금융 금리, 민감도, 파이프라인, 2028년까지의 일정",
         ["16  리스크 지도", "17  민감도", "19  파이프라인", "20  로드맵"], "15—20")]
y0, rh = 2.05, 1.12
for i, (no, t, d, items, pr) in enumerate(rows):
    y = y0 + i * rh
    line(s, ML, y, CR, y, INK, 0.75)
    text(s, ML, y + 0.08, 1.7, 0.95, P(no, S(M3, 54, INK, spc=-2), ls=0.9))
    text(s, cx(2), y + 0.16, span(4), 0.45, P(t, S(G6, 22, INK, spc=-0.5)))
    text(s, cx(2), y + 0.62, span(4), 0.4, P(d, S(G4, 10, MUT), ls=1.3))
    text(s, cx(6), y + 0.18, span(4), 0.88, [P(it, S(M4, 8.5, INK), ls=1.35) for it in items])
    text(s, cx(10), y + 0.16, span(2), 0.4, P(pr, S(M5, 14, INK), a="r"))
line(s, ML, y0 + 3 * rh, CR, y0 + 3 * rh, INK, 0.75)
text(s, ML, 5.66, 2.2, 0.2, P("SHEET INDEX", KICK))
sqw = 0.46
gap = (CW - 21 * sqw) / 20
sx = lambda n: ML + (n - 1) * (sqw + gap)
for (a, b, lab) in ((5, 8, "01 포트폴리오"), (9, 14, "02 운영과 현금흐름"), (15, 20, "03 리스크와 다음 3년")):
    bracket(s, sx(a), sx(b) + sqw, 5.97, 0.07)
    text(s, sx(a), 5.74, sx(b) + sqw - sx(a), 0.2, P(lab, S(M4, 7, INK, spc=0.4)))
for n in range(1, 22):
    cur = n == 2
    div = n in (5, 9, 15)
    box(s, sx(n), 6.1, sqw, 0.42, INK if cur else None, INK, 2.25 if div else 0.75,
        paras=P(f"{n:02d}", S(M5 if (cur or div) else M4, 7.5, WHT if cur else INK), a="c"), inset=0, inset_tb=0)

# =====================================================================
# 03 핵심 숫자 (쇼피스)
# =====================================================================
s = D.slide(L_SHOW, notes="[IF 04 쇼피스 · 빈 도면] 덱의 핵심 수치 1개를 260pt 모노 숫자로 세우는 원형. 단위는 80pt로 낮추고, 아래 치수선에 산식(분자 ÷ 분모)을 적는다. "
            "숫자를 바꾸면 치수선 길이를 숫자 폭에 맞추고, 오른쪽 계단 스파크라인의 끝값도 같은 값으로 고친다.")
kick(s, "KEY FIGURE — FY2025 DISTRIBUTION YIELD")
text(s, 0.42, 0.95, 8.2, 4.25, P(bignum("6.8", M5, 260, spc=-12) + [("%", S(M4, 80, INK))], ls=0.9), anchor="b", check=False)
dimline(s, 0.5, 0.42 + text_fit_w(P(bignum("6.8", M5, 260, spc=-12))) - 0.05, 5.5, "680억 원 ÷ 10,000억 원", S(M5, 8, INK))
text(s, 0.6, 5.75, 7.0, 0.4, [P("FY2025 · 분배금 ÷ 투자원금(납입 기준)", S(M4, 8, MUT, spc=0.4))])
xr, wr = cx(8), span(4)
text(s, xr, 1.35, wr, 0.2, P("WHAT IT MEANS", KICK))
text(s, xr, 1.62, wr, 0.8, P("목표 6.0%를 0.8%p 넘겼고, 7년 연속 올랐다", S(G6, 20, INK, spc=-0.5), ls=1.18))
text(s, xr, 2.55, wr, 1.05, P("투자원금 1조 원에 대해 680억 원을 분배했다. 2022년 데이터센터 편입 이후 계약 기반 매출이 57.1%로 늘어 분배 변동 폭이 줄었다.",
                             S(G4, 10.5, MUT), ls=1.45))
bx0, bwm, base, scl = xr, wr / 8, 5.15, 1.4 / 8
line(s, bx0, base, bx0 + wr, base, INK, 0.75)
line(s, bx0, base - 6.0 * scl, bx0 + wr, base - 6.0 * scl, MUT, 0.5, dash="dash")
text(s, bx0 + wr - 1.0, base - 6.0 * scl + 0.03, 1.0, 0.18, P("목표 6.0", S(M4, 7, MUT), a="r"))
poly(s, step_pts(bx0, bwm, base, scl, VALS[:7]), None, INK, 1.75, closed=False)
dashed(poly(s, [(bx0 + 7 * bwm, base - 6.8 * scl), (bx0 + 7 * bwm, base - 7.1 * scl), (bx0 + 8 * bwm, base - 7.1 * scl)],
            None, INK, 1.25, closed=False))
sq(s, bx0, base - 3.1 * scl, 0.09)
sq(s, bx0 + 7 * bwm, base - 6.8 * scl, 0.11, INK)
text(s, bx0 + 0.06, base - 3.1 * scl - 0.24, 0.8, 0.18, P("3.1", S(M4, 7.5, INK)))
text(s, bx0 + 5.6 * bwm, base - 6.8 * scl - 0.42, 1.2, 0.2, P("6.8", S(M6, 9, INK)))
text(s, bx0, base + 0.05, 1.0, 0.18, P("2019", S(M4, 7, MUT)))
text(s, bx0 + wr - 1.0, base + 0.05, 1.0, 0.18, P("2026E", S(M4, 7, MUT), a="r"))
foot(s, "주: 분배수익률 = 연간 분배금 ÷ 투자원금(납입 기준). 2019년은 4월 설정 이후 연환산.",
     "출처: SIP 코어인프라 II 2025 회계연도 감사보고서(가상), 세로인프라자산운용 운용보고서")

# =====================================================================
# 04 펀드 데이터시트
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 데이터시트 원형. 3그룹(키·값) 네이티브 표에 펀드의 핵심 사양을 모으고, 이 덱에서 가장 중요한 값 1칸만 2.25pt 테두리로 감싼다. "
            "값은 숫자(모노 15pt)와 단위(9.5pt)를 다른 런으로 유지한 채 텍스트만 바꾼다.")
kick(s, "FUND DATASHEET — AS OF 2026.09.30")
title(s, "6개 자산 1조 원이 2025년 EBITDA 1,380억 원을 만들었고, 그중 680억 원을 분배했다")
cw = [1.45, 2.528, 1.45, 2.528, 1.45, 2.527]
rhs = [0.34] + [0.5] * 5
tb = Table(s, ML, 2.05, cw, rhs)
groups = [("FUND", "펀드 개요"), ("PORTFOLIO", "자산 운영"), ("RETURNS", "수익 · 분배")]
data = [
    [("약정 총액", "12,000", "억 원"), ("투자 자산", "6", "개 · 4개 섹터"), ("2025 매출", "2,120", "억 원")],
    [("투자 집행", "10,000", "억 원 · 83.3%"), ("가중 평균 가동률", "95.2", "%"), ("2025 EBITDA", "1,380", "억 원 · 65.1%")],
    [("잔여 투자 여력", "2,000", "억 원"), ("가중 평균 잔여 계약", "16.8", "년"), ("2025 분배금", "680", "억 원")],
    [("설정일", "2019.04", ""), ("계약 기반 매출", "57.1", "%"), ("분배수익률", "6.8", "% · 목표 6.0%")],
    [("만기", "2034.04", " + 연장 2년"), ("포트폴리오 DSCR", "2.61", "x"), ("순 IRR", "9.4", "% · 설정 이후")],
]
for g, (en, ko) in enumerate(groups):
    tb.fill(0, 2 * g, SUR)
    tb.fill(0, 2 * g + 1, SUR)
    tb.cell(0, 2 * g, P(en, S(M6, 7.5, INK, spc=1.4)))
    tb.cell(0, 2 * g + 1, P(ko, S(G5, 8, MUT), a="r"))
for r, row in enumerate(data, start=1):
    for g, (k, v, u) in enumerate(row):
        tb.cell(r, 2 * g, P(k, S(G4, 9.5, MUT)))
        tb.cell(r, 2 * g + 1, P([(v, S(M6 if (r, g) == (4, 2) else M5, 15, INK, spc=-0.3)), (u, S(G4, 9, MUT))], a="r"))
for r in range(6):
    for c in range(6):
        tb.border(r, c, "T", INK, 1.0 if r == 0 else 0.5)
        tb.border(r, c, "B", INK, 1.0 if r == 5 else 0.5)
    for c in (0, 2, 4):
        tb.border(r, c, "L", INK, 0.75)
    tb.border(r, 5, "R", INK, 0.75)
    for c in (1, 3):
        tb.border(r, c, "R", INK, 0.75)
tb.finalize()
ex, ey, _, eh = tb.cell_xy(4, 4)
box(s, ex, ey, cw[4] + cw[5], eh, None, INK, 2.25)
stmts = [("01", "운영", "항만을 뺀 5개 자산의 가동률이 92%를 넘었다. 가중 평균 95.2%.", "p.10"),
         ("02", "현금", "분배수익률이 7년 연속 올랐고, 2026년 7.1%를 전망한다.", "p.12"),
         ("03", "다음 3년", "승인된 2건 1,950억 원으로 잔여 여력의 97.5%를 집행한다.", "p.19")]
xe = cx(8) - 0.3
for i, (no, lead, sent, pg) in enumerate(stmts):
    y = 5.2 + i * 0.48
    line(s, ML, y, xe, y, INK, 0.5)
    text(s, ML, y + 0.12, 0.4, 0.24, P(no, S(M5, 9, INK)))
    text(s, ML + 0.45, y + 0.1, 1.0, 0.28, P(lead, S(G6, 10.5, INK)))
    text(s, ML + 1.45, y + 0.1, 5.4, 0.28, P(sent, S(G4, 10.5, INK)))
    text(s, xe - 0.6, y + 0.12, 0.6, 0.24, P(pg, S(M4, 8, MUT), a="r"))
line(s, ML, 5.2 + 3 * 0.48, xe, 5.2 + 3 * 0.48, INK, 0.5)
xi, wi = cx(8), span(4)
text(s, xi, 5.2, wi, 0.2, P("NET IRR — 설정 이후, 2026.09 기준", S(M4, 7.5, MUT, spc=0.4)))
text(s, xi, 5.36, wi, 0.62, P([*bignum("9.4", M5, 36, spc=-1), ("%", S(M4, 14, INK))], ls=0.95))
irx = lambda p: xi + (p - 6) / 6 * wi
line(s, xi, 6.32, xi + wi, 6.32, INK, 0.75)
line(s, irx(8), 6.32, irx(10), 6.32, INK, 4.0)
for p in (6, 8, 10, 12):
    line(s, irx(p), 6.27, irx(p), 6.37, INK, 0.5)
    text(s, irx(p) - 0.3, 6.39, 0.6, 0.17, P(f"{p}%", S(M4, 7, MUT), a="c"))
sq(s, irx(9.4), 6.32, 0.13)
text(s, irx(8), 6.06, irx(10) - irx(8), 0.18, P("목표 8–10%", S(M4, 7, INK), a="c"))
foot(s, "주: 가동률·잔여 계약은 투자금 가중 평균. DSCR = CFADS ÷ 원리금(p.13). 순 IRR은 보수·비용 차감 후, 2026.09.30 NAV 기준.",
     "출처: SIP 코어인프라 II 분기 운용보고서 2026 3Q(가상)")


# =====================================================================
# 간지 공통
# =====================================================================
def divider(no, idx, ttl, body, items, notes):
    s = D.slide(L_DIV, notes=notes)
    text(s, ML, 0.55, 3.0, 0.22, P(f"SECTION {no} / 03", S(M5, 8, WHT, spc=1.4)))
    for k in range(3):                     # 계단 표식: 현재 섹션 칸만 흰 채움
        x = 6.3 + k * 0.42
        y = 0.55 + (2 - k) * 0.38
        box(s, x, y, 0.36, 0.36, WHT if k == idx else None, WHT, 0.75)
    text(s, 0.28, 3.0, 7.7, 5.6, P(no, S(M3, 380, WHT, spc=-20), ls=0.85), anchor="b", check=False)
    fill_tf(s.shapes.title.text_frame, P(ttl, S(G7, 36, INK, spc=-1.0), ls=1.08))
    _check_fit(P(ttl, S(G7, 36, INK, spc=-1.0), ls=1.08), 4.08, 1.3, label="div title")
    bph = [p for p in s.placeholders if p.placeholder_format.idx == 1][0]
    fill_tf(bph.text_frame, P(body, S(G4, 11, MUT), ls=1.45))
    _check_fit(P(body, S(G4, 11, MUT), ls=1.45), 4.08, 1.0, label="div body")
    y = 4.35
    line(s, 8.55, y, CR, y, INK, 0.75)
    for i, (pg, t) in enumerate(items):
        yy = y + i * 0.42
        text(s, 8.55, yy + 0.11, 0.5, 0.22, P(pg, S(M4, 8, MUT)))
        text(s, 9.1, yy + 0.09, 3.5, 0.26, P(t, S(G5, 11, INK)))
        line(s, 8.55, yy + 0.42, CR, yy + 0.42, INK, 0.5)
    return s


divider("01", 0, "포트폴리오", "6개 자산, 4개 섹터, 1조 원 — 어떤 구조로 소유하고, 매출은 어떤 계약에서 나오는가.",
        [("06", "펀드 구조 — SPV와 지분"), ("07", "자산 원장 — 6개 자산의 사양"), ("08", "매출의 계약 구조")],
        "[IF 03 간지 · 블랙 슬래브] 왼쪽 8in 블랙 슬래브와 회색 정합 표식은 레이아웃에 고정돼 있다. 슬라이드에서는 380pt 모노 번호(아래가 화면 밖으로 잘림), "
        "계단 표식의 현재 칸, 오른쪽 제목·질문·포함 시트 목록만 바꾼다.")

# =====================================================================
# 06 펀드 구조
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 계층도 원형(LP → 펀드 → SPV 6 → 섹터). 노드는 직각·채움 없음·1pt 테두리, 연결선은 직교만 쓴다. "
            "펀드 노드만 2.25pt로 강조한다. SPV를 늘리면 버스선 길이와 섹터 브래킷 범위를 함께 고친다.")
kick(s, "01 — PORTFOLIO / FUND STRUCTURE")
title(s, "펀드는 6개 SPV를 거쳐 자산을 소유하며, 3곳은 지분 100%, 나머지 3곳도 과반 지분으로 경영권을 쥔다")
fx, fw = cx(4), span(4)
fc = fx + fw / 2
box(s, fx, 2.02, fw, 0.5, None, INK, 0.75)
text(s, fx + 0.14, 2.02, fw - 0.28, 0.5, P([("LP   ", S(M6, 7.5, MUT, spc=1)), ("기관투자자 14곳 · 약정 12,000억 원", S(G5, 10.5, INK))]), anchor="m")
line(s, fc, 2.52, fc, 2.85, INK, 1.0)
box(s, fx, 2.85, fw, 0.78, None, INK, 2.25)
text(s, fx + 0.16, 2.93, 2.6, 0.2, P("FUND", S(M6, 7.5, MUT, spc=1.2)))
text(s, fx + 0.16, 3.13, 2.6, 0.36, P("SIP 코어인프라 II", S(G7, 14, INK, spc=-0.3)))
text(s, fx + fw - 1.8, 3.05, 1.64, 0.4, P([("10,000", S(M5, 15, INK)), ("억 원", S(G4, 8.5, MUT))], a="r"), anchor="m")
gx, gw = cx(0), span(3)
box(s, gx, 2.85, gw, 0.78, None, INK, 0.75)
text(s, gx + 0.16, 2.93, gw - 0.3, 0.2, P("GP", S(M6, 7.5, MUT, spc=1.2)))
text(s, gx + 0.16, 3.13, gw - 0.3, 0.36, P("세로인프라자산운용", S(G6, 12, INK)))
line(s, gx + gw, 3.24, fx, 3.24, INK, 0.75, dash="dash")
text(s, gx + gw, 3.02, fx - gx - gw, 0.2, P("운용 위탁", S(M4, 7, MUT), a="c"))
lx_, lw_ = cx(9), span(3)
box(s, lx_, 2.85, lw_, 0.78, None, INK, 0.75)
text(s, lx_ + 0.16, 2.93, lw_ - 0.3, 0.2, P("LENDERS", S(M6, 7.5, MUT, spc=1.2)))
text(s, lx_ + 0.16, 3.13, lw_ - 0.3, 0.36, P([("대주단 9곳 · ", S(G6, 12, INK)), ("6,000", S(M5, 12, INK)), ("억 원", S(G4, 9, MUT))]))
spv_c = [cx(2 * k) + span(2) / 2 for k in range(6)]
BUS = 4.0
line(s, fc, 3.63, fc, BUS, INK, 1.0)
line(s, spv_c[0], BUS, spv_c[5], BUS, INK, 1.0)
lend_x = lx_ + 0.55
line(s, lend_x, 3.63, lend_x, BUS, INK, 0.75, dash="dash")
text(s, lend_x + 0.06, 3.7, 1.2, 0.2, P("SPV 단위 대출", S(M4, 7, MUT)))
for k, a in enumerate(ASSETS):
    x, c = cx(2 * k), spv_c[k]
    line(s, c, BUS, c, 4.3, INK, 1.0)
    text(s, c + 0.06, 4.06, 0.7, 0.2, P(a[4], S(M6, 7.5, INK)))
    box(s, x, 4.3, span(2), 1.2, None, INK, 0.75)
    text(s, x + 0.12, 4.38, 0.6, 0.2, P(a[0], S(M6, 8, INK, spc=0.6)))
    text(s, x + span(2) - 0.9, 4.38, 0.78, 0.2, P("SPV", S(M4, 7, MUT, spc=0.6), a="r"))
    text(s, x + 0.12, 4.6, span(2) - 0.2, 0.28, P(a[1], S(G6, 10.5, INK)))
    text(s, x + 0.12, 4.86, span(2) - 0.2, 0.2, P(a[11], S(M4, 7, MUT)))
    text(s, x + 0.12, 5.1, span(2) - 0.2, 0.32, P([(f"{a[5]:,}", S(M5, 14, INK)), ("억 원", S(G4, 8, MUT))]))
for (k0, k1, sec, amt, pct, eb) in ((0, 1, "교통", "4,000", "40%", "610"), (2, 2, "디지털", "2,400", "24%", "336"),
                                     (3, 4, "에너지", "2,100", "21%", "266"), (5, 5, "환경", "1,500", "15%", "168")):
    x1, x2 = cx(2 * k0), cx(2 * k1) + span(2)
    bracket(s, x1, x2, 5.68, -0.07)
    text(s, x1, 5.76, x2 - x1, 0.26, P([(sec, S(G6, 10.5, INK)), (f"  {amt}억 원 · {pct}", S(M4, 8, INK))]))
    text(s, x1, 6.02, x2 - x1, 0.2, P(f"EBITDA 2025  {eb}억 원", S(M4, 7.5, MUT)))
foot(s, "주: 투자금은 펀드 지분 투자액 기준(억 원). 섹터 비중 = 섹터 투자금 ÷ 10,000억 원. EBITDA는 SPV 100% 기준.",
     "출처: SIP 코어인프라 II 투자 원장, SPV별 2025 감사보고서(가상)")

# =====================================================================
# 07 자산 원장(표)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 네이티브 표 원형. 헤더만 #F2F2F2, 전체 0.5pt 순흑 격자, 합계 행 위 1pt. 강조는 색이 아니라 굵기로만(A1·A3 행 Bold). "
            "아래 두 비례 막대는 표의 투자금·EBITDA 열을 100%로 환산한 것이니 표를 바꾸면 함께 고친다.")
kick(s, "01 — PORTFOLIO / ASSET LEDGER")
title(s, "도로와 데이터센터 2곳이 투자금의 50%, EBITDA의 54%를 차지한다")
cw = [0.6, 2.5, 0.95, 1.35, 0.85, 1.2, 1.1, 1.2, 1.15, 1.033]
hdr = ["ID", "자산", "섹터", "수익 구조", "지분", "투자금\n억 원", "가동률\n2025, %", "잔여 계약\n년", "EBITDA\n2025, 억 원", "마진\n%"]
rhs = [0.52] + [0.42] * 6 + [0.46]
tb = Table(s, ML, 2.05, cw, rhs)
NUMC = {4, 5, 6, 7, 8, 9}
for c, h in enumerate(hdr):
    tb.fill(0, c, SUR)
    tb.cell(0, c, [P(t, S(M4 if j else G5, 7.5 if j else 8.5, MUT if j else INK), a="r" if c in NUMC else "l")
                   for j, t in enumerate(h.split("\n"))], anchor="b", mb=0.05)
for r, a in enumerate(ASSETS, start=1):
    bold = a[0] in ("A1", "A3")
    vals = [a[0], a[1], a[2], a[3], a[4], f"{a[5]:,}", f"{a[6]:.1f}", a[7], f"{a[9]:,}", a[10]]
    for c, v in enumerate(vals):
        if c in NUMC:
            stl = S(M6 if bold else M4, 10, INK)
        elif c == 0:
            stl = S(M6 if bold else M4, 8.5, INK)
        else:
            stl = S(G7 if bold else (G5 if c == 1 else G4), 10 if c == 1 else 9.5, INK)
        tb.cell(r, c, P(v, stl, a="r" if c in NUMC else "l"))
tot = ["", "합계 · 6개 자산", "4개", "계약 기반 57.1%", "", "10,000", "95.2*", "16.8*", "1,380", "65.1"]
for c, v in enumerate(tot):
    tb.cell(7, c, P(v, S(M6 if c in NUMC else G6, 10 if c in NUMC else 9.5, INK), a="r" if c in NUMC else "l"))
n_r = len(rhs)
for r in range(n_r):
    for c in range(len(cw)):
        tb.border(r, c, "T", INK, 1.0 if r in (0, 1, 7) else 0.5)
        tb.border(r, c, "B", INK, 1.0 if r in (0, 6, 7) else 0.5)
        tb.border(r, c, "L", INK, 0.5)
        tb.border(r, c, "R", INK, 0.5)
tb.finalize()
inv = [26, 14, 24, 12, 9, 15]
ebs = [29.9, 14.3, 24.3, 11.0, 8.3, 12.2]
assert abs(sum(ebs) - 100) < 0.01 and sum(inv) == 100
bx0, bwid = ML + 2.0, CW - 2.0
for j, (lab, shares, yb) in enumerate((("투자금 10,000억 원", inv, 5.85), ("EBITDA 1,380억 원", ebs, 6.27))):
    text(s, ML, yb, 1.95, 0.26, P(lab, S(M4, 7.5, INK)), anchor="m")
    xx = bx0
    for k, sh_ in enumerate(shares):
        w = bwid * sh_ / 100
        dark = k in (0, 2)
        box(s, xx, yb, w, 0.26, INK if dark else WHT, INK, 0.75,
            paras=P(f"A{k + 1}  {sh_:g}%", S(M5 if dark else M4, 7, WHT if dark else INK)), anchor="m", inset=0.07, inset_tb=0)
        xx += w
foot(s, "주: 가동률 정의 — 도로·태양광·ESS·하수 = 설비 가용률, 데이터센터 = 임대율, 항만 = 선석 점유율. * 투자금 가중 평균. 잔여 계약: 데이터센터는 임대 가중 평균(WALE).",
     "출처: SPV별 2025 감사보고서, 자산 운영 월보(가상)")

# =====================================================================
# 08 매출 계약 구조(도넛)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 도넛 원형(조각 3개 이하). 검정·#666·흰 외곽선 3단으로만 구분하고 범례 대신 오른쪽 원장이 범례 역할을 한다. "
            "chart.replace_data로 값을 바꾼 뒤 중앙 비율과 원장의 금액·비중·자산 내역을 함께 고친다.")
kick(s, "01 — PORTFOLIO / REVENUE BY CONTRACT TYPE")
title(s, "매출의 57.1%는 교통량·물동량과 무관하게 계약으로 들어온다")
cd = CategoryChartData()
cd.categories = ["가용성 지급", "장기 계약", "수요 연동"]
cd.add_series("2025 매출(억 원)", [400, 810, 910], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(ML), E(2.0), E(4.6), E(4.6), cd).chart
chart_base(ch, 8, MUT, face=M4, plot_layout=(0.03, 0.03, 0.94, 0.94))
ser = ch.plots[0].series[0]
fill_of(ser.points[0].format, INK, line=WHT, lw=1.5)
fill_of(ser.points[1].format, MUT, line=WHT, lw=1.5)
fill_of(ser.points[2].format, WHT, line=INK, lw=1.0)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "64")):
    el = dn.find(qn(tag))
    if el is not None:
        el.set("val", val)
chart_fonts(ch, latin="Geist Mono")
dcx, dcy = ML + 2.3, 4.3
text(s, dcx - 1.2, dcy - 0.55, 2.4, 0.66, P([*bignum("57.1", M5, 40, spc=-1), ("%", S(M4, 16, INK))], a="c", ls=0.95), anchor="b")
text(s, dcx - 1.2, dcy + 0.14, 2.4, 0.42, [P("계약 기반 매출", S(G5, 9.5, INK), a="c"), P("1,210 / 2,120억 원", S(M4, 7.5, MUT), a="c")])
x0 = cx(6)
led = [(INK, None, "가용성 지급", "400억 원 · A5 세종 ESS 160 + A6 남부 하수처리 240", "18.9",
        "설비가 가동 가능 상태이면 정부·전력거래소가 지급한다. 이용량과 무관하다."),
       (MUT, None, "장기 계약", "810억 원 · A3 평택 데이터센터 620 + A4 영암 태양광 190", "38.2",
        "임대·PPA 계약, 매출 가중 평균 잔여 10.8년. 물가 연동 조항이 있다."),
       (WHT, INK, "수요 연동", "910억 원 · A1 서해연결 유료도로 560 + A2 광양 터미널 350", "42.9",
        "통행료·하역료. A1 교통량이 1% 바뀌면 매출이 5.6억 원 움직인다.")]
for i, (fc_, lc_, nm, amt, pct, desc) in enumerate(led):
    y = 2.1 + i * 1.4
    line(s, x0, y, CR, y, INK, 0.75)
    box(s, x0, y + 0.2, 0.16, 0.16, fc_, lc_ or fc_, 1.0)
    text(s, x0 + 0.3, y + 0.1, 3.4, 0.36, P(nm, S(G6, 15, INK, spc=-0.3)))
    text(s, x0 + 0.3, y + 0.5, 3.9, 0.22, P(amt, S(M4, 7.5, MUT)))
    text(s, x0 + 0.3, y + 0.78, 3.9, 0.5, P(desc, S(G4, 9.5, MUT), ls=1.35))
    text(s, CR - 1.7, y + 0.08, 1.7, 0.66, P([*bignum(pct, M5, 32, spc=-0.5), ("%", S(M4, 13, INK))], a="r"))
line(s, x0, 2.1 + 3 * 1.4, CR, 2.1 + 3 * 1.4, INK, 0.75)
poly(s, [(x0 - 0.1, 2.2), (x0 - 0.2, 2.2), (x0 - 0.2, 4.8), (x0 - 0.1, 4.8)], None, INK, 0.75, closed=False)
text(s, x0 - 0.38 - 1.2, 3.5 - 0.11, 2.4, 0.22, P("계약 기반 1,210억 · 57.1%", S(M5, 7.5, INK), a="c"), rot=270)
foot(s, "주: 2025 회계연도 SPV 매출 합계 2,120억 원(100% 기준), 내부 거래 제외. 계약 기반 = 가용성 지급 + 장기 계약.",
     "출처: SPV별 2025 감사보고서(가상), 세로인프라자산운용 운용보고서")

divider("02", 1, "운영과 현금흐름", "자산은 얼마나 멈추지 않았고, 그 시간이 어떻게 분배금이 되었는가.",
        [("10", "가동률 — 6개 자산 비교"), ("11", "운영 루프와 계획 외 중단"), ("12", "분배수익률 7년 추이"),
         ("13", "EBITDA에서 분배까지"), ("14", "CIO 운영 원칙")],
        "[IF 03 간지 · 블랙 슬래브] 두 번째 섹션 간지. 계단 표식의 가운데 칸을 흰색으로 채워 3개 섹션 중 위치를 보인다. 포함 시트는 최대 5행까지 둔다.")

# =====================================================================
# 10 가동률(가로 막대)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 가로 막대 원형. 막대는 채움 없는 외곽선, 메시지가 걸린 1개만 검정. 축은 0에서 시작한다. "
            "가중 평균 점선은 bar_geom으로 계산한 x 좌표에 둔다. 오른쪽 패널은 강조 자산의 분기 분해다.")
kick(s, "02 — OPERATIONS / AVAILABILITY 2025")
title(s, "항만을 뺀 5개 자산의 가동률은 92%를 넘고, 투자금 가중 평균은 95.2%다")
order = sorted(ASSETS, key=lambda a: -a[6])
defs = {"A1": "설비 가용률", "A2": "선석 점유율", "A3": "임대율", "A4": "설비 가용률", "A5": "설비 가용률", "A6": "설비 가용률"}
cx0, cy0, cwd, chh = 3.3, 2.2, 5.2, 3.85
PL = (0.0, 0.0, 0.84, 1.0)
cd = CategoryChartData()
cd.categories = [a[1] for a in order]
cd.add_series("가동률 2025(%)", [a[6] for a in order], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(cx0), E(cy0), E(cwd), E(chh), cd).chart
chart_base(ch, 8, MUT, face=M4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 100
axis_style(ch.category_axis, MUT, 8, line=INK, face=M4)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 67
ser = pl.series[0]
fill_of(ser.format, WHT, line=INK, lw=1.0)
fill_of(ser.points[5].format, INK, line=INK, lw=1.0)
chart_fonts(ch, latin="Geist Mono")
cc, bh, v2x, (PX, PY, PW, PH) = bar_geom(cx0, cy0, cwd, chh, PL, 6, 67, 100, horizontal=True)
for i, a in enumerate(order):
    y = cc(i)
    text(s, ML, y - 0.24, cx0 - ML - 0.12, 0.48, [P([(a[0] + "  ", S(M5, 8, MUT)), (a[1], S(G5, 10.5, INK))], a="r"),
                                                P(defs[a[0]], S(M4, 7, MUT), a="r")], anchor="m")
    text(s, v2x(a[6]) + 0.08, y - 0.15, 0.9, 0.3, P([(f"{a[6]:.1f}", S(M6 if a[0] == "A2" else M5, 11, INK)), ("%", S(M4, 8, INK))]), anchor="m")
xa = v2x(95.2)
line(s, xa, 2.05, xa, 6.1, INK, 0.75, dash="dash")
text(s, xa - 1.62, 1.9, 1.55, 0.2, P("가중 평균 95.2%", S(M6, 8, INK), a="r"))
for v, lab in ((0, "0"), (50, "50"), (100, "100%")):
    text(s, v2x(v) - 0.3, 6.1, 0.6, 0.18, P(lab, S(M4, 7, MUT), a="c"))
xr, wr = cx(8) + 0.1, span(4) - 0.1
text(s, xr, 2.1, wr, 0.2, P("A2 — 선석 점유율, 2025 분기", KICK))
text(s, xr, 2.36, wr, 0.62, P("크레인 교체로 2분기 78.2%까지 내렸다가 4분기 91.3%로 회복했다", S(G6, 12.5, INK, spc=-0.2), ls=1.25))
qv = [("Q1", 86.5), ("Q2", 78.2), ("Q3", 80.0), ("Q4", 91.3)]
assert abs(sum(v for _, v in qv) / 4 - 84.0) < 1e-9
qb, qh, slot = 4.75, 1.3, wr / 4
line(s, xr, qb, xr + wr, qb, INK, 0.75)
for k, (q, v) in enumerate(qv):
    bx = xr + k * slot + (slot - 0.5) / 2
    h = v / 100 * qh
    box(s, bx, qb - h, 0.5, h, INK if q == "Q4" else WHT, INK, 1.0)
    text(s, bx - 0.2, qb - h - 0.24, 0.9, 0.2, P(f"{v:.1f}", S(M6 if q == "Q4" else M4, 8, INK), a="c"))
    text(s, bx - 0.2, qb + 0.05, 0.9, 0.18, P(q, S(M4, 7.5, MUT), a="c"))
text(s, xr, 5.2, wr, 0.8, P("공사 71일 동안 선석 3개 중 1개를 닫았다. 연간 84.0%는 네 분기 평균이며, 2026년 목표는 90%다.", S(G4, 9.5, MUT), ls=1.4))
foot(s, "주: 2025.01–12 월평균의 연평균. 가동률 정의는 자산별로 다르다(p.07 주). 가중 평균은 투자금 기준.",
     "출처: 자산 운영 월보, SCADA·터미널 운영 시스템 집계(가상)")

# =====================================================================
# 11 운영 루프(프로세스) + 계획 외 중단
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 프로세스 원형. 직각 노드 4개, 1pt 직선 커넥터, 강조 단계 1개만 2.25pt. 위쪽 귀환선이 루프를 닫는다. "
            "아래 분해 막대는 시간 축척이 같은 두 막대(2024 전체, 2025 자산별)이므로 값을 바꾸면 단위 폭(in/시간)을 다시 계산한다.")
kick(s, "02 — OPERATIONS / O&M LOOP")
title(s, "6개 자산은 같은 4단계 운영 루프로 관리되며, 2025년 계획 외 중단은 합산 14시간으로 36% 줄었다")
nw = 2.45
ngap = (CW - 4 * nw) / 3
nodes = [("01", "실시간 감시", "SCADA·센서 1,840개\n1분 주기 수집", "1,840", "개", "센서 · 1분 주기"),
         ("02", "이상 감지", "임계값 + 패턴 모델\n자산별 경보 기준 212개", "4.2", "분", "평균 감지 시간"),
         ("03", "정비 실행", "O&M 협력사 9곳 · 24시간 대기\n예비 부품 자산별 확보", "2.6", "시간", "평균 복구 시간"),
         ("04", "성과 검증", "SLA 대비 월간 보고\n원인 분석 → 기준 개정", "72", "건", "월간 SLA 보고 · 6개 자산 × 12개월")]
ny, nh = 2.32, 1.15
for i, (no, t, cap, big, unit, bl) in enumerate(nodes):
    x = ML + i * (nw + ngap)
    emph = i == 2
    box(s, x, ny, nw, nh, None, INK, 2.25 if emph else 0.75)
    text(s, x + 0.15, ny + 0.12, 0.6, 0.2, P(no, S(M6, 8.5, INK)))
    text(s, x + 0.15, ny + 0.36, nw - 0.3, 0.32, P(t, S(G7 if emph else G6, 14, INK)))
    text(s, x + 0.15, ny + 0.7, nw - 0.25, 0.4, [P(c_, S(M4, 7, MUT), ls=1.25) for c_ in cap.split("\n")])
    if i < 3:
        line(s, x + nw, ny + nh / 2, x + nw + ngap, ny + nh / 2, INK, 1.0, tail="triangle")
    line(s, x + 0.15, ny + nh, x + 0.15, ny + nh + 0.18, INK, 0.5)
    text(s, x + 0.15, ny + nh + 0.2, nw, 0.52, P([*bignum(big, M5, 28, spc=-0.6), (" " + unit, S(G5, 10, INK))]))
    text(s, x + 0.15, ny + nh + 0.72, nw, 0.2, P(bl, S(M4, 7, MUT)))
x1c, x4c = ML + nw / 2, ML + 3 * (nw + ngap) + nw / 2
line(s, x4c, ny, x4c, 2.06, INK, 0.75)
line(s, x4c, 2.06, x1c, 2.06, INK, 0.75)
line(s, x1c, 2.06, x1c, ny, INK, 0.75, tail="triangle")
lw_ = text_fit_w(P("월간 피드백 — 경보 기준 개정", S(M4, 7, INK))) + 0.2
box(s, (x1c + x4c) / 2 - lw_ / 2, 1.97, lw_, 0.18, WHT, None, paras=P("월간 피드백 — 경보 기준 개정", S(M4, 7, INK), a="c"), inset=0, inset_tb=0)
text(s, ML, 4.78, 9.0, 0.2, P("UNPLANNED DOWNTIME — 6개 자산 합산 계획 외 중단, 시간", KICK))
BX = ML + 0.9
u = (CR - BX) / 22
text(s, ML, 5.06, 0.8, 0.28, P("2024", S(M5, 8, INK)), anchor="m")
box(s, BX, 5.06, 22 * u, 0.28, SUR, INK, 0.75, paras=P("22.0", S(M5, 8, INK), a="r"), anchor="m", inset=0.08, inset_tb=0)
text(s, ML, 5.48, 0.8, 0.42, P("2025", S(M6, 8, INK)), anchor="m")
dt = [("A2", "항만", 5.0), ("A4", "", 3.0), ("A5", "", 2.5), ("A1", "", 1.5), ("A6", "", 1.5), ("A3", "", 0.5)]
assert sum(v for *_, v in dt) == 14.0
xx = BX
for k, (aid, nm, v) in enumerate(dt):
    w = v * u
    dark = k == 0
    lab = f"{aid} {nm} {v:.1f}".replace("  ", " ") if w >= 0.6 else ""
    box(s, xx, 5.48, w, 0.42, INK if dark else WHT, INK, 0.75,
        paras=P(lab, S(M5 if dark else M4, 7.5, WHT if dark else INK)) if lab else None, anchor="m", inset=0.07, inset_tb=0)
    if not lab:
        line(s, xx + w / 2, 5.9, xx + w / 2, 6.02, INK, 0.5)
        text(s, xx + w / 2 - 0.4, 6.03, 0.8, 0.18, P(f"{aid} {v:.1f}", S(M4, 7, INK), a="c"))
    xx += w
text(s, xx + 0.3, 5.3, CR - xx - 0.3, 0.6, P([*bignum("14.0", M5, 30, spc=-0.6), (" 시간", S(G5, 11, INK)), ("   −36%", S(M6, 14, INK))]), anchor="b")
text(s, xx + 0.3, 5.92, CR - xx - 0.3, 0.2, P("2024년 22.0시간 → 2025년 14.0시간", S(M4, 7.5, MUT)))
foot(s, "주: 계획 외 중단 = 사전 공지 없는 설비 정지 시간의 자산 합계(계획 정비·A2 크레인 교체 공사 제외). 감지·복구 시간은 2025년 경보 1,126건의 평균.",
     "출처: 통합 운영 센터 경보 로그, O&M 협력사 작업 지시서(가상)")

# =====================================================================
# 12 히어로 계단 차트(분배수익률)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 히어로 계단 차트 원형(시그니처). 네이티브 분산형 차트로 x값을 두 번씩 넣어 직각 계단을 만든다(실적 2.5pt, 전망 점선, 목표 0.75pt 점선). "
            "값을 바꾸면 XyChartData의 y값과 위쪽 값 라벨·주석 위치를 함께 옮긴다. 축 라벨은 차트 밖 텍스트다.")
kick(s, "02 — CASH / DISTRIBUTION YIELD 2019–2026E")
title(s, "분배수익률은 7년 동안 한 번도 내려가지 않았고, 2026년에는 7.1%에 이른다")
hx, hy, hw, hh = ML, 1.95, CW, 4.85
PL = (0.045, 0.06, 0.85, 0.82)
X0, Y0, W, H = hx + PL[0] * hw, hy + PL[1] * hh, PL[2] * hw, PL[3] * hh
X1, Y1 = X0 + W, Y0 + H
vx = lambda yr: X0 + (yr - 2019) / 8 * W
vy = lambda v: Y1 - v / 8 * H
cd = XyChartData()
s1 = cd.add_series("실적")
for i in range(7):
    s1.add_data_point(2019 + i, VALS[i])
    s1.add_data_point(2020 + i, VALS[i])
s2 = cd.add_series("전망")
for (a_, b_) in ((2026, 6.8), (2026, 7.1), (2027, 7.1)):
    s2.add_data_point(a_, b_)
s3 = cd.add_series("목표")
s3.add_data_point(2019, 6.0)
s3.add_data_point(2027, 6.0)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, E(hx), E(hy), E(hw), E(hh), cd).chart
chart_base(ch, 8, MUT, face=M4, plot_layout=PL)
for ax, lo, hi in ((ch.category_axis, 2019, 2027), (ch.value_axis, 0, 8)):
    axis_style(ax, MUT, 8, line=INK, lw=0.75, face=M4)
    ax.minimum_scale, ax.maximum_scale, ax.major_unit = lo, hi, 1
    ax.tick_label_position = XL_TICK_LABEL_POSITION.NONE
for ser, w, dash in zip(ch.plots[0].series, (2.5, 1.75, 0.75), (None, MSO_LINE_DASH_STYLE.DASH, MSO_LINE_DASH_STYLE.DASH)):
    ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
    ser.format.line.color.rgb = rgb(INK)
    ser.format.line.width = Pt(w)
    if dash:
        ser.format.line.dash_style = dash
chart_fonts(ch, latin="Geist Mono")
for i, (v, yr) in enumerate(zip(VALS, YRS)):
    c = vx(2019 + i + 0.5)
    text(s, c - 0.6, Y1 + 0.08, 1.2, 0.2, P(yr, S(M5 if i == 6 else M4, 8, INK if i == 6 else MUT), a="c"))
    if i < 7:
        text(s, c - 0.6, vy(v) - 0.3, 1.2, 0.24, P(f"{v:.1f}", S(M6 if i == 6 else M5, 13 if i == 6 else 11, INK), a="c"))
text(s, X0 - 0.5, Y1 - 0.1, 0.42, 0.2, P("0", S(M4, 7.5, MUT), a="r"))
text(s, X0 - 0.5, Y0 - 0.1, 0.42, 0.2, P("8%", S(M4, 7.5, MUT), a="r"))
sq(s, vx(2019), vy(3.1), 0.1)
sq(s, vx(2026), vy(6.8), 0.12, INK)
sq(s, vx(2027), vy(7.1), 0.1)
text(s, X1 + 0.12, vy(7.1) - 0.3, 1.3, 0.4, P([*bignum("7.1", M6, 20, spc=-0.4), ("%", S(M4, 9, INK))]))
text(s, X1 + 0.12, vy(7.1) + 0.1, 1.3, 0.18, P("2026E · 예산 기준", S(M4, 7, MUT)))
text(s, X1 + 0.12, vy(6.0) + 0.04, 1.3, 0.18, P("목표 6.0%", S(M4, 7.5, INK)))
line(s, vx(2026), Y0, vx(2026), Y1, MUT, 0.5, dash="sysdash")
text(s, vx(2026) - 1.05, Y0 - 0.02, 1.0, 0.18, P("ACTUAL", S(M4, 6.5, MUT, spc=1), a="r"))
text(s, vx(2026) + 0.06, Y0 - 0.02, 1.0, 0.18, P("ESTIMATE", S(M4, 6.5, MUT, spc=1)))
text(s, X0 + 0.15, Y0 + 0.05, 2.6, 0.7, P([*bignum("+3.7", M5, 44, spc=-1.5), ("%p", S(M4, 14, INK))], ls=0.92))
text(s, X0 + 0.18, Y0 + 0.78, 2.6, 0.2, P("2019 3.1% → 2025 6.8%", S(M4, 8, MUT)))
xa = vx(2022)
line(s, xa, Y0 + 0.62, xa, vy(5.9) - 0.04, INK, 0.5, dash="sysdash")
text(s, xa + 0.08, Y0 + 0.04, 2.9, 0.56, [P("2022.03  A3 평택 데이터센터 편입", S(M6, 8, INK)),
                                          P("장기 임대 매출이 더해져 +0.7%p", S(G4, 9, MUT), ls=1.3)])
xb = vx(2023)
line(s, xb, vy(6.3) + 0.06, xb, 4.55, INK, 0.5, dash="sysdash")
text(s, xb + 0.08, 4.45, 3.0, 0.56, [P("2023  기준금리 3.50% 구간", S(M6, 8, INK)),
                                     P("차입금 72%가 고정금리여서 +0.4%p 유지", S(G4, 9, MUT), ls=1.3)])
foot(s, "주: 분배수익률 = 연간 분배금 ÷ 투자원금. 2019년은 4월 설정 후 연환산. 2026E는 2026.10 이사회 승인 예산 기준.",
     "출처: SIP 코어인프라 II 운용보고서 2019–2025(가상)")

# =====================================================================
# 13 현금흐름 폭포(워터폴)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 워터폴 원형. 누적 막대 + 투명 기준 계열. 합계는 검정, 소계(CFADS)는 #F2F2F2 + 외곽선, 차감은 흰 채움 + 외곽선. "
            "값을 바꾸면 기준 계열(직전 누계)을 다시 계산하고, 점선 커넥터·값 라벨·원리금 브래킷을 bar_geom 좌표로 옮긴다.")
kick(s, "02 — CASH / FROM EBITDA TO DISTRIBUTION, FY2025")
title(s, "EBITDA 1,380억 원 중 49.3%인 680억 원이 분배됐고, 원리금 상환 여력은 2.61배다")
cats = ["EBITDA", "법인세", "유지 CAPEX", "CFADS", "이자", "원금 상환", "적립", "분배금"]
basev = [0, 1290, 1150, 0, 850, 710, 680, 0]
valv = [1380, 90, 140, 1150, 300, 140, 30, 680]
wx, wy, ww, wh = ML, 2.05, span(8), 4.55
PL = (0.0, 0.16, 1.0, 0.72)
cd = CategoryChartData()
cd.categories = cats
cd.add_series("기준", basev, number_format="#,##0")
cd.add_series("금액(억 원)", valv, number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(wx), E(wy), E(ww), E(wh), cd).chart
chart_base(ch, 8.5, INK, face=M4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 1500
axis_style(ch.category_axis, INK, 8.5, line=INK, face=M4)
pl = ch.plots[0]
pl.gap_width = 67
pl.overlap = 100
fill_of(pl.series[0].format, None)
sv = pl.series[1]
for i in range(8):
    if i in (0, 7):
        fill_of(sv.points[i].format, INK, line=INK, lw=1.0)
    elif i == 3:
        fill_of(sv.points[i].format, SUR, line=INK, lw=1.0)
    else:
        fill_of(sv.points[i].format, WHT, line=INK, lw=1.0)
chart_fonts(ch, latin="Geist Mono")
cc, bw, wvy, _ = bar_geom(wx, wy, ww, wh, PL, 8, 67, 1500)
run = [1380, 1290, 1150, 1150, 850, 710, 680]
for i in range(7):
    line(s, cc(i) + bw / 2, wvy(run[i]), cc(i + 1) - bw / 2, wvy(run[i]), INK, 0.5, dash="sysdash")
for i in range(8):
    top = basev[i] + valv[i]
    lab = f"{valv[i]:,}" if i in (0, 3, 7) else f"−{valv[i]:,}"
    text(s, cc(i) - 0.5, wvy(top) - 0.27, 1.0, 0.22, P(lab, S(M6 if i in (0, 7) else M4, 11 if i == 7 else 10, INK), a="c"))
by = wy + 0.42
bracket(s, cc(4) - bw / 2, cc(5) + bw / 2, by + 0.1, 0.07)
text(s, cc(4) - bw / 2 - 0.3, by - 0.14, cc(5) - cc(4) + bw + 0.6, 0.2, P("원리금 440", S(M6, 8, INK), a="c"))
bracket(s, cc(0) - bw / 2, cc(3) + bw / 2, by + 0.1, 0.07)
text(s, cc(0) - bw / 2, by - 0.14, cc(3) - cc(0) + bw, 0.2, P("CFADS = EBITDA − 법인세 − 유지 CAPEX", S(M4, 7.5, INK), a="c"))
xr, wr = cx(8) + 0.15, span(4) - 0.15
text(s, xr, 2.1, wr, 0.2, P("PAYOUT — FY2025", KICK))
text(s, xr, 2.3, wr, 0.95, P([*bignum("49.3", M5, 54, spc=-1.5), ("%", S(M4, 20, INK))], ls=1.0), anchor="b")
text(s, xr, 3.28, wr, 0.2, P("EBITDA 대비 분배 = 680 ÷ 1,380", S(M4, 8, MUT)))
line(s, xr, 3.65, CR, 3.65, INK, 0.75)
ledg = [("CFADS", "1,150억 원", False), ("원리금 (이자 300 + 원금 140)", "440억 원", False),
        ("DSCR = 1,150 ÷ 440", "2.61x", True), ("대출 약정 최저 DSCR", "1.20x", False)]
for i, (k, v, b) in enumerate(ledg):
    y = 3.7 + i * 0.36
    text(s, xr, y, wr - 1.2, 0.34, P(k, S(G6 if b else G4, 9.5, INK if b else MUT)), anchor="m")
    text(s, CR - 1.2, y, 1.2, 0.34, P(v, S(M6 if b else M4, 10, INK), a="r"), anchor="m")
    line(s, xr, y + 0.36, CR, y + 0.36, INK, 0.5)
text(s, xr, 5.3, wr, 0.8, P("DSCR은 약정 기준의 2.2배다. 적립 30억 원은 2027년 A1 재금융 비용 준비금이다.", S(G4, 9.5, MUT), ls=1.4))
foot(s, "주: 억 원, SPV 합산(100% 기준). CFADS = 원리금 상환에 쓸 수 있는 현금흐름. 분배금 680억 원 = 투자원금 10,000억 원 × 6.8%.",
     "출처: SPV별 2025 감사보고서, 펀드 현금흐름표(가상)")

# =====================================================================
# 14 인용(임팩트, 여백)
# =====================================================================
s = D.slide(L_SHOW, notes="[IF 04 쇼피스 · 빈 도면] 인용 원형. 빽빽한 장 사이에 두는 여백 장이다. 인용은 36pt 2줄 이내, 출처는 이름 SemiBold + 직함 Regular. "
            "하단 계단선은 시그니처 모티프의 가장 가벼운 변주이니 지우지 말고 값만 맞춘다.")
kick(s, "FROM THE CIO — OPERATING PRINCIPLE")
line(s, cx(1), 1.45, cx(1) + 0.9, 1.45, INK, 3.0)
text(s, cx(1), 1.8, span(10), 1.9, P("수익률은 결과다. 우리가 매일 관리하는 것은 자산이 멈추지 않는 시간이다.", S(G5, 36, INK, spc=-1.0), ls=1.28))
line(s, cx(1), 4.05, cx(1) + 0.6, 4.05, INK, 1.0)
text(s, cx(1), 4.18, span(8), 0.3, P([("한도윤", S(G6, 11, INK)), ("   최고투자책임자(CIO) · 세로인프라자산운용", S(G4, 10, MUT))]))
qbase, qscl, qbw = 6.5, 1.25 / 8, CW / 8
line(s, ML, qbase, CR, qbase, INK, 0.5)
poly(s, step_pts(ML, qbw, qbase, qscl, VALS[:7]), None, INK, 1.25, closed=False)
dashed(poly(s, [(ML + 7 * qbw, qbase - 6.8 * qscl), (ML + 7 * qbw, qbase - 7.1 * qscl), (CR, qbase - 7.1 * qscl)], None, INK, 1.0, closed=False))
sq(s, CR, qbase - 7.1 * qscl, 0.1)
text(s, CR - 3.0, qbase - 7.1 * qscl - 0.3, 2.9, 0.2, P("분배수익률 3.1% → 7.1%E", S(M4, 7.5, INK), a="r"))
text(s, ML, qbase + 0.04, 1.0, 0.18, P("2019", S(M4, 7, MUT)))

divider("03", 2, "리스크와 다음 3년", "무엇이 분배를 흔들 수 있고, 남은 2,000억 원을 언제 어디에 쓰는가.",
        [("16", "리스크 지도 — 발생 가능성 × 영향"), ("17", "분배율 민감도"), ("18", "다음 3년의 두 가지 일"), ("19", "파이프라인 — 48건에서 2건"), ("20", "2028년까지 로드맵")],
        "[IF 03 간지 · 블랙 슬래브] 세 번째 섹션 간지. 계단 표식의 맨 위 칸을 흰색으로 채운다. 번호는 모노 Light 380pt로 고정하고 크기를 줄이지 않는다.")

# =====================================================================
# 16 리스크 매트릭스
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 2×2 매트릭스 원형. 0.75pt 축 + 0.5pt 사분면 분할, 채움 없음, 점은 9px 정사각형이며 1위 리스크만 검정 채움. "
            "점 좌표는 (가능성, 영향) 0~1 값을 매트릭스 폭·높이에 곱해 둔다. 오른쪽 대응표는 상위 3개 리스크만 남긴다.")
kick(s, "03 — RISK / LIKELIHOOD × IMPACT")
title(s, "최대 리스크는 2027년 2,400억 원 재금융 시점의 금리이며, 전체 차입금의 72%는 이미 고정금리다")
ox, oy, mw, mh = 1.35, 6.1, 5.25, 3.9
line(s, ox, oy, ox, oy - mh - 0.1, INK, 0.75, tail="triangle")
line(s, ox, oy, ox + mw + 0.1, oy, INK, 0.75, tail="triangle")
line(s, ox + mw / 2, oy - mh, ox + mw / 2, oy, INK, 0.5)
line(s, ox, oy - mh / 2, ox + mw, oy - mh / 2, INK, 0.5)
for (qx, qy, t, al) in ((ox + 0.1, oy - mh + 0.02, "대응 계획", "l"), (ox + mw - 2.1, oy - mh + 0.02, "집중 관리", "r"),
                        (ox + 0.1, oy - 0.26, "수용", "l"), (ox + mw - 2.1, oy - 0.26, "모니터링", "r")):
    text(s, qx, qy, 2.0, 0.2, P(t, S(M5, 7.5, MUT, spc=0.6), a=al))
text(s, ox, oy + 0.08, mw, 0.2, P("발생 가능성  LIKELIHOOD →", S(M4, 7.5, MUT, spc=0.6), a="r"))
text(s, ox - 0.3 - 1.5, oy - mh / 2 - 0.1, 3.0, 0.2, P("영향  IMPACT →", S(M4, 7.5, MUT, spc=0.6), a="c"), rot=270)
risks = [("R1", "재금융 금리", 0.62, 0.88, "r"), ("R2", "교통량 둔화", 0.45, 0.58, "l"), ("R3", "임차 만기 집중", 0.30, 0.78, "l"),
         ("R4", "항만 물동량", 0.78, 0.55, "r"), ("R5", "출력 제한", 0.85, 0.22, "r"), ("R6", "지급 지연", 0.15, 0.18, "r")]
for rid, nm, lk, im, side in risks:
    px, py = ox + lk * mw, oy - im * mh
    sq(s, px, py, 0.13, INK if rid == "R1" else WHT)
    lab = P([(rid + " ", S(M6, 8, INK)), (nm, S(G6 if rid == "R1" else G5, 9, INK))], a="l" if side == "r" else "r")
    if side == "r":
        text(s, px + 0.12, py - 0.12, 1.5, 0.24, lab, anchor="m")
    else:
        text(s, px - 1.62, py - 0.12, 1.5, 0.24, lab, anchor="m")
x0 = cx(7)
text(s, x0, 2.05, CR - x0, 0.2, P("PRIORITY RISKS — 대응 현황", KICK))
reg = [("R1", "2027.03 A1 대출 2,400억 원 만기", "재무팀 · 2026.12",
        "2026.12까지 선도 금리스왑으로 1,200억 원을 고정한다. 대주단 3곳과 차환 조건을 협의 중이다."),
       ("R4", "A2 항만 — 인접 신항 2027년 개장", "자산운영팀 · 2027.06",
        "선사 2곳과 10년 장기 하역 계약을 협상 중이다. 물동량 하한 보장 60%를 목표로 한다."),
       ("R3", "A3 임대 계약 31%가 2028년 만료", "디지털자산팀 · 2027.12",
        "주요 임차인 2곳과 조기 갱신을 협상 중이며, 갱신 시 임대료 +6%를 제시했다.")]
for i, (rid, t, own, resp) in enumerate(reg):
    y = 2.3 + i * 1.0
    line(s, x0, y, CR, y, INK, 0.75)
    text(s, x0, y + 0.1, 0.5, 0.26, P(rid, S(M6, 11, INK)))
    text(s, x0 + 0.55, y + 0.09, CR - x0 - 2.1, 0.28, P(t, S(G6, 11, INK)))
    text(s, CR - 1.5, y + 0.12, 1.5, 0.2, P(own, S(M4, 7, MUT), a="r"))
    text(s, x0 + 0.55, y + 0.42, CR - x0 - 0.55, 0.52, P(resp, S(G4, 9, MUT), ls=1.35))
line(s, x0, 2.3 + 3 * 1.0, CR, 2.3 + 3 * 1.0, INK, 0.75)
text(s, x0, 5.48, CR - x0, 0.2, P("차입금 6,000억 원 — 금리 구조", S(M4, 7.5, MUT, spc=0.4)))
bwd = CR - x0
box(s, x0, 5.72, bwd * 0.72, 0.3, INK, INK, 0.75, paras=P("고정 4,320 · 72%", S(M5, 7.5, WHT)), anchor="m", inset=0.08, inset_tb=0)
box(s, x0 + bwd * 0.72, 5.72, bwd * 0.28, 0.3, WHT, INK, 0.75, paras=P("변동 1,680 · 28%", S(M4, 7.5, INK)), anchor="m", inset=0.08, inset_tb=0)
text(s, x0, 6.1, CR - x0, 0.4, P("R1 스왑이 끝나면 고정 비중은 92%(5,520억 원)로 오른다.", S(G4, 9, MUT), ls=1.35))
foot(s, "주: 가능성·영향은 리스크위원회 2026.10 평가(0~1 척도). 차입금은 SPV 대출 합계.",
     "출처: 세로인프라자산운용 리스크위원회 의사록, 대출 약정서(가상)")

# =====================================================================
# 17 민감도(토네이도)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 토네이도 원형. 네이티브 가로 막대 2계열(악화 = 검정, 개선 = 외곽선)을 overlap 100으로 겹친다. "
            "변수는 영향 폭이 큰 순서로 위에서 아래로 둔다. 하단 눈금은 %p가 아니라 결과 분배율로 표기한다.")
kick(s, "03 — RISK / SENSITIVITY OF 2027E DISTRIBUTION YIELD")
title(s, "어느 단일 변수도 2027E 분배율 7.0%를 목표 6.0% 밑으로 끌어내리지 못하며, 최대 변수는 금리다")
sens = [("금리", "기준금리 +100bp / −100bp", -0.41, 0.41), ("교통량", "A1 −10% / +10%", -0.36, 0.36),
        ("운영비", "전 자산 +5% / −5%", -0.29, 0.29), ("DC 임대율", "A3 −5%p / +5%p", -0.21, 0.19),
        ("전력 단가", "A4·A5 −15% / +15%", -0.14, 0.14)]
assert abs(sum(r[2] for r in sens) + 1.41) < 1e-9
tx0, ty0, tw, th = 3.9, 2.3, 6.2, 3.6
PL = (0.1, 0.0, 0.8, 1.0)
cd = CategoryChartData()
cd.categories = [r[0] for r in sens]
cd.add_series("악화(%p)", [r[2] for r in sens], number_format="0.00")
cd.add_series("개선(%p)", [r[3] for r in sens], number_format="0.00")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(tx0), E(ty0), E(tw), E(th), cd).chart
chart_base(ch, 8, MUT, face=M4, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = -0.6, 0.6
axis_style(ch.category_axis, MUT, 8, line=INK, face=M4)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 67
pl.overlap = 100
fill_of(pl.series[0].format, INK, line=INK, lw=1.0)
fill_of(pl.series[1].format, WHT, line=INK, lw=1.0)
chart_fonts(ch, latin="Geist Mono")
cc, bh, t2x, _ = bar_geom(tx0, ty0, tw, th, PL, 5, 67, 0.6, vmin=-0.6, horizontal=True)
for i, (nm, rg, dn_, up_) in enumerate(sens):
    y = cc(i)
    text(s, ML, y - 0.25, 3.0, 0.5, [P(nm, S(G6, 11.5, INK)), P(rg, S(M4, 7.5, MUT))], anchor="m")
    text(s, t2x(dn_) - 0.78, y - 0.13, 0.7, 0.26, P(f"−{abs(dn_):.2f}", S(M6 if i == 0 else M5, 10, INK), a="r"), anchor="m")
    text(s, t2x(up_) + 0.08, y - 0.13, 0.7, 0.26, P(f"+{up_:.2f}", S(M4, 10, INK)), anchor="m")
text(s, t2x(0) - 1.0, 2.0, 2.0, 0.22, P("기준 2027E 7.0%", S(M6, 8, INK), a="c"))
box(s, tx0, 2.06, 0.11, 0.11, INK, INK, 0.75)
text(s, tx0 + 0.16, 2.0, 0.6, 0.22, P("악화", S(M4, 7.5, INK)))
box(s, tx0 + 0.7, 2.06, 0.11, 0.11, WHT, INK, 0.75)
text(s, tx0 + 0.86, 2.0, 0.6, 0.22, P("개선", S(M4, 7.5, INK)))
for v, lab in ((-0.6, "6.4%"), (0, "7.0%"), (0.6, "7.6%")):
    line(s, t2x(v), 5.92, t2x(v), 6.0, INK, 0.5)
    text(s, t2x(v) - 0.4, 6.02, 0.8, 0.18, P(lab, S(M4, 7.5, MUT), a="c"))
text(s, ML, 6.0, 3.1, 0.2, P("← 목표 6.0%까지 여유 1.00%p", S(M6, 8, INK)))
xr, wr = 10.45, CR - 10.45
line(s, xr, 2.3, CR, 2.3, INK, 0.75)
text(s, xr, 2.38, wr, 0.2, P("STRESS — 5개 동시 악화", S(M4, 7, MUT, spc=0.4)))
text(s, xr, 2.58, wr, 0.6, P([*bignum("5.59", M5, 32, spc=-1), ("%", S(M4, 12, INK))]))
text(s, xr, 3.2, wr, 0.2, P("7.0% − 1.41%p", S(M4, 8, INK)))
text(s, xr, 3.5, wr, 1.6, P("다섯 변수가 한꺼번에 나빠질 때만 목표를 0.41%p 밑돈다. 이때도 포트폴리오 DSCR은 2.0x 이상이다.", S(G4, 9, MUT), ls=1.4))
foot(s, "주: 2027E 분배율 7.0%는 A1 재금융(2,400억 원) 반영 예산 기준. 금리 충격은 변동금리 1,680억 원 + 재금융 2,400억 원에 적용. 법인세 효과 반영.",
     "출처: 세로인프라자산운용 재무 모델 v7(가상)")

# =====================================================================
# 18 다음 3년(한 문장 + 두 행)
# =====================================================================
s = D.slide(L_SHOW, notes="[IF 04 쇼피스 · 빈 도면] 한 문장 원형. 64pt 헤드라인 한 줄, 치수선 1개, 번호 행 2개만 둔다. 행은 번호·과제·근거(모노)·큰 숫자 4요소이며, "
            "숫자는 본문 장(p.16 리스크, p.19 파이프라인)의 값과 같아야 한다. 빽빽한 장 사이에 넣어 리듬을 만든다.")
kick(s, "03 — NEXT / THE NEXT 3 YEARS")
text(s, ML, 1.25, CW, 1.1, P("다음 3년, 할 일은 둘이다", S(G7, 64, INK, spc=-2.4), ls=1.0))
dimline(s, ML + 0.02, cx(7), 2.72, "2026.11 → 2028.06 · 19개월", S(M5, 8, INK))
rows2 = [("01", "재금융", "2027.03 A1 대출 만기 · 1,200억 원은 2026.12까지 선도 스왑으로 고정", "2,400"),
         ("02", "신규 편입", "2026.12 P1 1,100억 원 · 2027.06 P2 850억 원 · 잔여 여력의 97.5%", "1,950")]
for i, (no, t_, d_, n_) in enumerate(rows2):
    y = 3.35 + i * 1.45
    line(s, ML, y, CR, y, INK, 1.0 if i == 0 else 0.5)
    text(s, ML, y + 0.24, 0.8, 0.3, P(no, S(M5, 11, INK)))
    text(s, cx(1), y + 0.16, span(4), 0.52, P(t_, S(G6, 26, INK, spc=-0.6)))
    text(s, cx(1), y + 0.8, span(7), 0.3, P(d_, S(M4, 8.5, MUT)))
    text(s, cx(7), y + 0.12, span(5), 1.0, P([(n_, S(M5, 60, INK, spc=-2)), ("억 원", S(G5, 14, INK))], a="r", ls=0.95), anchor="m")
line(s, ML, 3.35 + 2 * 1.45, CR, 3.35 + 2 * 1.45, INK, 1.0)
foot(s, "주: 금액은 펀드 지분 기준(억 원). 일정은 p.20 로드맵과 같다.", "출처: 세로인프라자산운용 투자위원회 실행 계획(가상)")

# =====================================================================
# 18 파이프라인(퍼널)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 계단형 퍼널 원형. 띠는 왼쪽 정렬, 단계마다 폭 18% 축소 — 오른쪽 가장자리가 시그니처 계단을 만든다. 최종 단계만 2.25pt. "
            "오른쪽 승인 건 원장과 하단 투자 여력 막대의 합계(1,950 + 50 = 2,000)를 맞춰 고친다.")
kick(s, "03 — NEXT / PIPELINE 2025.01–2026.10")
title(s, "48건을 검토해 2건(1,950억 원)이 투자심의를 통과했고, 잔여 투자 여력 2,000억 원의 97.5%를 채운다")
fw0 = 6.6
stages = [("1차 검토", "총사업비 12.6조 원", "48"), ("예비 실사", "투자 검토액 9,800억 원", "14"),
          ("본 실사", "투자 검토액 4,300억 원", "5"), ("투자심의 승인", "투자 확정액 1,950억 원", "2")]
conv = ["29%", "36%", "40%"]
for k, (nm, sub_, n) in enumerate(stages):
    w = fw0 * 0.82 ** k
    y = 2.15 + k * 0.84
    box(s, ML, y, w, 0.7, None, INK, 2.25 if k == 3 else 0.75)
    text(s, ML + 0.16, y + 0.1, w - 1.7, 0.3, P(nm, S(G7 if k == 3 else G6, 12, INK)))
    text(s, ML + 0.16, y + 0.4, w - 1.7, 0.2, P(sub_, S(M4, 7.5, MUT)))
    text(s, ML + w - 1.6, y, 1.45, 0.7, P([(n, S(M5, 22, INK, spc=-0.5)), ("건", S(G5, 10, INK))], a="r"), anchor="m")
    if k > 0:
        text(s, ML + w + 0.2, y + 0.12, 1.4, 0.24, P(conv[k - 1], S(M6, 10, INK)))
        text(s, ML + w + 0.2, y + 0.36, 1.4, 0.2, P("통과율", S(M4, 7, MUT)))
text(s, ML, 5.62, fw0, 0.22, P([("검토 48건 섹터 구성  ", S(M4, 7.5, MUT)), ("디지털 17 · 에너지 15 · 교통 9 · 환경 7", S(M5, 8, INK))]))
x0 = cx(7)
text(s, x0, 2.1, CR - x0, 0.2, P("APPROVED — 투자심의 통과 2건", KICK))
deals = [("P1", "수도권 광역 상수관로 개량", "BTL · 2026.12 클로징", [("투자금", "1,100", "억 원"), ("지분", "100", "%"),
                                                                    ("기대 분배수익률", "6.4", "%"), ("잔여 계약", "20", "년")]),
         ("P2", "동해 해상변전소 지분 40%", "송전 이용 계약 · 2027.06 클로징", [("투자금", "850", "억 원"), ("지분", "40", "%"),
                                                                       ("기대 분배수익률", "7.8", "%"), ("잔여 계약", "25", "년")])]
for i, (pid, nm, tag, kvs) in enumerate(deals):
    y = 2.36 + i * 1.62
    line(s, x0, y, CR, y, INK, 0.75)
    text(s, x0, y + 0.1, 0.5, 0.26, P(pid, S(M6, 10, INK)))
    text(s, x0 + 0.5, y + 0.08, 2.6, 0.3, P(nm, S(G6, 12.5, INK)))
    text(s, CR - 2.2, y + 0.12, 2.2, 0.2, P(tag, S(M4, 7, MUT), a="r"))
    cwk = (CR - x0 - 0.5) / 4
    for j, (lab, v, unit) in enumerate(kvs):
        kv(s, x0 + 0.5 + j * cwk, y + 0.55, cwk - 0.05, lab, v, unit, big=14)
line(s, x0, 2.36 + 2 * 1.62, CR, 2.36 + 2 * 1.62, INK, 0.75)
bwd = CR - x0
text(s, x0, 5.72, 3.0, 0.2, P("잔여 투자 여력 2,000억 원", S(M4, 7.5, MUT, spc=0.4)))
text(s, CR - 1.6, 5.72, 1.6, 0.2, P("미배정 50", S(M4, 7.5, MUT), a="r"))
box(s, x0, 5.94, bwd * 0.55, 0.28, INK, INK, 0.75, paras=P("P1 1,100", S(M5, 7.5, WHT)), anchor="m", inset=0.08, inset_tb=0)
box(s, x0 + bwd * 0.55, 5.94, bwd * 0.425, 0.28, WHT, INK, 0.75, paras=P("P2 850", S(M4, 7.5, INK)), anchor="m", inset=0.08, inset_tb=0)
dashed(box(s, x0 + bwd * 0.975, 5.94, bwd * 0.025, 0.28, None, INK, 0.75))
text(s, x0, 6.3, bwd, 0.3, P("가중 평균 기대 분배수익률 7.0% — 2025년 포트폴리오 6.8%보다 높다", S(G4, 9, MUT)))
foot(s, "주: 통과율 = 다음 단계 건수 ÷ 이전 단계 건수. 가중 평균 기대 분배수익률 = (1,100 × 6.4% + 850 × 7.8%) ÷ 1,950.",
     "출처: 세로인프라자산운용 투자심의위원회 자료 2025–2026(가상)")

# =====================================================================
# 19 로드맵(타임라인 · 간트)
# =====================================================================
s = D.slide(L_BODY, notes="[IF 02 본문 · 결론 제목] 타임라인 원형. 분기 칸 9개, 연도 경계는 순흑 0.75pt, 분기 경계는 #CCCCCC. 임계 경로만 검정 막대·검정 마일스톤, 나머지는 외곽선. "
            "날짜 → x는 tx(개월) 함수로 계산하니 일정이 바뀌면 개월 값만 고친다. NOW 선은 보고일에 맞춘다.")
kick(s, "03 — NEXT / ROADMAP 2026 Q4 – 2028 Q4")
title(s, "2027년은 재금융과 신규 편입이 겹치므로, 3월 재금융을 먼저 마치고 6월에 두 번째 자산을 편입한다")
GX = ML + 1.9
QW = (CR - GX) / 9
tx = lambda m: GX + m / 3 * QW
qlab = ["Q4"] + ["Q1", "Q2", "Q3", "Q4"] * 2
for q in range(9):
    text(s, GX + q * QW + 0.06, 2.24, QW, 0.18, P(qlab[q], S(M4, 7.5, MUT)))
for (q0, yr) in ((0, "2026"), (1, "2027"), (5, "2028")):
    text(s, GX + q0 * QW + 0.06, 2.02, 1.0, 0.2, P(yr, S(M6, 9, INK)))
RY0, RH = 2.5, 0.74
for q in range(10):
    xq = GX + q * QW
    yearb = q in (0, 1, 5, 9)
    line(s, xq, 2.05 if yearb else 2.45, xq, RY0 + 5 * RH, INK if yearb else FNT, 0.75 if yearb else 0.5)
rws = [("투자", "신규 편입"), ("재무", "재금융 · 헤지"), ("운영", "계약 갱신"), ("투자자", "분배 · 보고"), ("회수", "옵션")]
for r, (a_, b_) in enumerate(rws):
    y = RY0 + r * RH
    line(s, ML, y, CR, y, INK, 0.5)
    text(s, ML, y + 0.14, 1.8, 0.24, P(a_, S(G6, 11, INK)))
    text(s, ML, y + 0.4, 1.8, 0.2, P(b_, S(M4, 7, MUT)))
line(s, ML, RY0 + 5 * RH, CR, RY0 + 5 * RH, INK, 0.75)
xn = tx(1.9)
line(s, xn, 2.45, xn, RY0 + 5 * RH + 0.08, INK, 1.25)


def gbar(m0, m1, y, crit=False, dash_=False, h=0.12):
    b = box(s, tx(m0), y - h / 2, tx(m1) - tx(m0), h, INK if crit else WHT, INK, 0.75)
    if dash_:
        dashed(b)
    return b


def gms(m, y, crit=False, d=0.13):
    sq(s, tx(m), y, d, INK if crit else WHT)


def glab(x, y, t, w=2.2, a="l", b=False):
    """간트 라벨: 흰 바탕 상자로 격자선을 가린다."""
    st_ = S(G6 if b else G5, 8, INK)
    tw_ = text_fit_w(P(t, st_)) + 0.1
    xx = x - 0.05 if a == "l" else (x - tw_ / 2 if a == "c" else x - tw_)
    box(s, xx, y + 0.01, tw_, 0.18, WHT, None, paras=P(t, st_, a="c"), inset=0, inset_tb=0)


yc = RY0 + 0 * RH + 0.46
gbar(0, 3, yc); gms(3, yc)
gbar(3, 9, yc, crit=True); gms(9, yc, crit=True)
gms(15, yc)
glab(tx(0) + 0.04, yc - 0.3, "P1 클로징 · 12월", 1.4)
glab(tx(3) + 0.04, yc - 0.3, "P2 실사 → 클로징 · 6월", 2.0, b=True)
glab(tx(15) - 0.12, yc - 0.3, "투자기간 종료", 1.4, a="r")
ya, yb_ = RY0 + 1 * RH + 0.24, RY0 + 1 * RH + 0.54
gbar(0, 3, ya)
glab(tx(3) + 0.1, ya - 0.1, "선도 스왑 1,200억 원 고정", 2.2)
gbar(1, 6, yb_, crit=True); gms(6, yb_, crit=True)
glab(tx(6) + 0.12, yb_ - 0.1, "A1 재금융 2,400억 원 · 3월", 2.4, b=True)
yc = RY0 + 2 * RH + 0.46
gbar(0, 9, yc); gms(9, yc)
glab(tx(0) + 0.04, yc - 0.3, "A2 장기 하역 계약 협상", 2.0)
gbar(12, 21, yc); gms(21, yc)
glab(tx(12) + 0.04, yc - 0.3, "A3 임차 갱신 — 계약의 31%", 2.4)
yc = RY0 + 3 * RH + 0.48
for m in range(3, 28, 3):
    sq(s, tx(m), yc, 0.08)
for m, t in ((7.9, "2027.05 총회"), (19.9, "2028.05 총회")):
    gms(m, yc, crit=False, d=0.15)
    glab(tx(m), yc - 0.32, t, 1.3, a="c")
glab(tx(0) + 0.04, yc - 0.32, "분기 분배", 0.9)
yc = RY0 + 4 * RH + 0.46
gbar(21, 27, yc, dash_=True)
glab(tx(21) + 0.04, yc - 0.3, "A5 지분 일부 매각 검토", 2.0)
text(s, xn - 0.5, RY0 + 5 * RH + 0.08, 1.0, 0.18, P("NOW 11.27", S(M6, 7, INK), a="c"))
lgx = cx(4)
box(s, lgx, 6.5, 0.4, 0.1, INK, INK, 0.75)
text(s, lgx + 0.48, 6.44, 1.0, 0.2, P("임계 경로", S(M4, 7.5, INK)))
box(s, lgx + 1.45, 6.5, 0.4, 0.1, WHT, INK, 0.75)
text(s, lgx + 1.93, 6.44, 0.8, 0.2, P("일반", S(M4, 7.5, INK)))
sq(s, lgx + 2.7, 6.55, 0.11)
text(s, lgx + 2.82, 6.44, 1.0, 0.2, P("마일스톤", S(M4, 7.5, INK)))
text(s, cx(7), 6.42, CR - cx(7), 0.26, P("3월 재금융이 늦어지면 P2 클로징을 9월로 미루는 조건을 투자약정에 넣었다.", S(G4, 8.5, MUT), a="r"))
foot(s, "주: 일정은 2026.11.27 기준 계획. 분기 분배는 분기 말 기준일, 지급은 익월 15일.",
     "출처: 세로인프라자산운용 투자위원회 실행 계획(가상)")

# =====================================================================
# 20 마무리(블랙 슬래브 + 반전 계단선)
# =====================================================================
s = D.slide(L_SHOW, notes="[IF 04 쇼피스 · 빈 도면] 마무리 원형. 상단 5.0in 블랙 슬래브에 표지 스카이라인을 흰 계단선으로 뒤집어 다시 그린다(북엔드). "
            "헤드라인은 덱이 증명한 사실 한 문장으로 쓴다. 하단 4칸은 문의·다음 보고·문서 번호·등급이다.")
box(s, 0, 0, SW, 5.0, INK, None)
X0e = 6.2
BWe = (SW - X0e) / 8
esc = 3.9 / 7.1
skip = [(0.6, 0.45, 7.0, 0.4), (0.6, 1.1, 6.4, 2.4)]
skip += [(X0e + i * BWe, 5.0 - v * esc - 0.12, BWe, 5.0) for i, v in enumerate(VALS)]
crosses(s, [ML + i * CW / 12 for i in range(13)], [0.55 + j * 0.6 for j in range(8)], 0.05, MUT, 0.5, skip)
pts = step_pts(X0e, BWe, 5.0, esc, VALS[:7])
poly(s, pts, None, WHT, 1.5, closed=False)
dashed(poly(s, [(X0e + 7 * BWe, 5.0 - 6.8 * esc), (X0e + 7 * BWe, 5.0 - 7.1 * esc), (SW + 0.05, 5.0 - 7.1 * esc)], None, WHT, 1.25, closed=False))
for i in range(1, 7):
    line(s, X0e + i * BWe, 5.0 - VALS[i - 1] * esc, X0e + i * BWe, 5.0, MUT, 0.5)
for i, (v, yr) in enumerate(zip(VALS, YRS)):
    text(s, X0e + i * BWe + 0.08, 5.0 - v * esc + 0.08, BWe - 0.12, 0.2, P(f"{v:.1f}", S(M5, 9, WHT)))
    text(s, X0e + i * BWe + 0.08, 4.72, BWe - 0.12, 0.18, P(yr, S(M4, 6.5, DIS, spc=0.4)))
sq(s, X0e + 7 * BWe, 5.0 - 6.8 * esc, 0.12, WHT, 1.0, WHT)
text(s, ML, 0.55, 7.0, 0.22, P("SIP CORE INFRASTRUCTURE FUND II — END OF REPORT", S(M5, 8, WHT, spc=1.4)))
st = S(G7, 42, WHT, spc=-1.3)
text(s, ML, 1.2, 6.3, 1.5, [P("7년 동안 한 번도", st, ls=1.06), P("분배를 줄이지 않았다", st, ls=1.06)])
text(s, ML, 2.85, 5.3, 0.25, P("2019년 설정 이후 분배수익률 3.1% → 6.8%, 2026년 7.1% 전망", S(M4, 8.5, DIS)))
line(s, ML, 5.45, CR, 5.45, INK, 0.75)
for k, (lab, val) in enumerate((("IR 문의", "세로인프라자산운용 IR실\nir@sero-infra.example"), ("다음 보고", "2027.05 정기 투자자 총회\n2026 4Q 운용보고서 2027.01"),
                                ("문서 번호", "SIP-CIF2-LP-2611\nv1.0 — 총회 배포본"), ("등급", "CONFIDENTIAL\nLP 한정 배포 · 재배포 금지"))):
    x = cx(3 * k)
    text(s, x, 5.56, span(3), 0.18, P(lab, S(M4, 7, MUT, spc=0.6)))
    text(s, x, 5.76, span(3), 0.48, [P(t, S(G5 if j == 0 else G4, 10 if j == 0 else 9, INK if j == 0 else MUT), ls=1.3)
                                     for j, t in enumerate(val.split("\n"))])
text(s, ML, 6.55, 8.6, 0.36, P("본 자료의 전망치는 2026.10 이사회 승인 예산 기준이며 실제 결과와 다를 수 있다. 등장하는 회사·자산·인물은 모두 가상이다.", S(G4, 7.5, MUT), ls=1.3))

# ── 저장 ─────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
names = ["cover", "agenda-sheet-index", "key-figure", "fund-datasheet", "section-divider-portfolio", "fund-structure",
         "asset-ledger-table", "contract-mix-donut", "section-divider-operations", "availability-bars", "operations-loop",
         "hero-step-chart", "cashflow-waterfall", "quote", "section-divider-risk", "risk-matrix", "sensitivity-tornado",
         "statement-next-3-years", "pipeline-funnel", "roadmap-timeline", "closing"]
json.dump(names, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 3, 5, 12, 13, 21], open(os.path.join(HERE, "_preview.json"), "w"))
print("\n".join(WARN) if WARN else "no overflow warnings")
