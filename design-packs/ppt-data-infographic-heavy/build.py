# -*- coding: utf-8 -*-
"""ppt-data-infographic-heavy — renewal v5 네이티브 템플릿 (21장).
가상 리서치 기관 '윤슬산업데이터연구소'의 연간 산업 리포트 「전기차 충전 산업 모니터 2026」.
실행: python3 build.py  → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _strip_style, _clr, _gradfill
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData, BubbleChartData

HERE = os.path.dirname(os.path.abspath(__file__))


def mix(c, t, base="FFFFFF"):
    """c를 base 쪽으로 섞는다. t=1 → c, t=0 → base (같은 색 계열의 틴트/셰이드)."""
    a = [int(c[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(base[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{int(round(b[k] + (a[k] - b[k]) * t)):02X}" for k in range(3))


# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
INK, MUT, BRD, BG, WHT = "1E2229", "6E7480", "E2E5EA", "F7F8FA", "FFFFFF"
BLUE, TEAL, AMBER, CORAL = "2563EB", "0EA5A4", "F59E0B", "EF4444"
DEEM, UP, DN = "C7D2E8", "16A34A", "DC2626"
SEQ = [mix(BLUE, t) for t in (0.10, 0.28, 0.50, 0.75, 1.0)]   # 순차 척도(블루 명도 5단)
BLUE_D = mix(BLUE, 0.70, "000000")                             # 블루 셰이드(초급속)
BLUE_L = mix(BLUE, 0.40)                                       # 블루 틴트(완속)
HATCH = mix(BLUE, 0.55)                                        # 전망 해칭
TINT6 = mix(BLUE, 0.06)                                        # 강조 열 음영
BAND = mix(BLUE, 0.16)                                         # 시나리오 범위 띠
FNT = mix(MUT, 0.45)                                           # 옅은 회색(비활성)
DMUT = mix(MUT, 0.65)                                          # 어두운 바탕 위 보조 텍스트
DLINE = mix(INK, 0.84)                                         # 어두운 바탕 위 헤어라인
LOSS = mix(DN, 0.14)                                           # 이탈 구간 틴트
DSURF = mix(INK, 0.94)                                         # 어두운 그라디언트 밝은 끝
BLUE_LT = mix(BLUE, 0.62)                                      # 어두운 바탕 위 최고 단계
HSEQ = [mix(BLUE, 0.16, INK), mix(BLUE, 0.34, INK), mix(BLUE, 0.58, INK), BLUE, BLUE_LT]  # 다크 순차 척도

THEME = {
    "name": "Data Infographic Heavy",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": MUT, "lt2": BG, "accent1": BLUE, "accent2": TEAL,
               "accent3": AMBER, "accent4": CORAL, "accent5": DEEM, "accent6": BLUE_D,
               "hlink": BLUE, "folHlink": MUT},
    "major": "Pretendard", "minor": "Pretendard",
}

# ── 폰트 ──────────────────────────────────────────────────────────────
MONO, MONOM, MONOB = face("geistmono", 400), face("geistmono", 500), face("geistmono", 600)

# ── 그리드 ────────────────────────────────────────────────────────────
ML, CW = 0.5, 12.333
CR = ML + CW
GUT = 0.15
COLW = (CW - 11 * GUT) / 12
Y0, Y1 = 1.62, 6.84
BH = Y1 - Y0


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("bold", 22, INK, spc=-0.6)
T_FIG = S(MONOM, 7.5, MUT, spc=1.2)
T_PT = S("semi", 11, INK)
T_UNIT = S("reg", 9, MUT)
T_SRC, T_SRCB = S("reg", 7.5, MUT), S("semi", 7.5, MUT)
T_LBL = S(MONO, 7.5, MUT, spc=0.4)

# ════════════════════════════════════════════════════════════════════
# 데이터 — 모든 수치는 여기서 한 번만 정의하고 슬라이드는 이 값을 참조한다
# ════════════════════════════════════════════════════════════════════
YRS = [str(y) for y in range(2021, 2026)] + [f"{y}E" for y in range(2026, 2031)]
MKT = [2100, 3050, 4280, 5720, 7400, 9300, 11400, 13600, 15800, 18000]   # 충전 서비스 매출, 억 원


def cagr(a, b, n):
    return (b / a) ** (1 / n) - 1


CAGR_A, CAGR_F = cagr(MKT[0], MKT[4], 4), cagr(MKT[4], MKT[9], 5)
YOY = [MKT[i] / MKT[i - 1] - 1 for i in range(1, 10)]
assert round(CAGR_A * 100, 1) == 37.0 and round(CAGR_F * 100, 1) == 19.5

CATS = [("충전 전문", BLUE), ("에너지 계열", TEAL), ("완성차 계열", AMBER), ("공공·지자체", CORAL)]
CN = [c for c, _ in CATS]
CCOL = dict(CATS)
REV = {"충전 전문": [504, 854, 1370, 2002, 2812], "에너지 계열": [378, 641, 1027, 1487, 1998],
       "완성차 계열": [210, 397, 685, 1087, 1554], "공공·지자체": [1008, 1158, 1198, 1144, 1036]}
for i in range(5):
    assert sum(REV[k][i] for k in CN) == MKT[i]
INC = {k: REV[k][4] - REV[k][0] for k in CN}
INC_T = sum(INC.values())
assert INC_T == MKT[4] - MKT[0] == 5300
SH = {k: [REV[k][i] / MKT[i] * 100 for i in range(5)] for k in CN}
PRIV = [100 - SH["공공·지자체"][i] for i in range(5)]
PRIV_INC = (INC_T - INC["공공·지자체"]) / INC_T * 100

QTR = ["1Q", "2Q", "3Q", "4Q"] * 3
UTIL = {"충전 전문": [14.2, 15.1, 16.0, 15.6, 16.8, 17.9, 18.6, 18.1, 19.4, 20.6, 21.8, 21.2],
        "에너지 계열": [12.8, 13.4, 14.1, 13.9, 14.6, 15.2, 15.9, 15.4, 16.1, 16.8, 17.5, 17.0],
        "완성차 계열": [9.6, 10.2, 11.0, 10.8, 12.1, 13.4, 14.6, 14.9, 15.9, 17.8, 19.0, 19.3],
        "공공·지자체": [16.9, 16.4, 15.8, 15.1, 14.6, 14.0, 13.5, 13.2, 12.8, 12.4, 12.1, 11.8]}
FAST_CAT = {"충전 전문": 23600, "에너지 계열": 15200, "완성차 계열": 9300, "공공·지자체": 13900}
FAST25, FAST24 = 62000, 50000
assert sum(FAST_CAT.values()) == FAST25
UTIL25_CAT = sum(FAST_CAT[k] * sum(UTIL[k][8:]) / 4 for k in CN) / FAST25

# 충전기 유형 (이름, 출력, 충전기 수, 충전량 GWh, 매출 억 원)
TYPES = [("완속", "7–11kW", 434000, 1190, 2975), ("급속", "50–100kW", 49000, 868, 2813),
         ("초급속", "200kW 이상", 13000, 422, 1612)]
TCOL = [BLUE_L, BLUE, BLUE_D]
E_TOT = sum(t[3] for t in TYPES)
assert E_TOT == 2480 and sum(t[4] for t in TYPES) == MKT[4] and TYPES[1][2] + TYPES[2][2] == FAST25
CH_TOT = sum(t[2] for t in TYPES)
PRICE = [t[4] * 1e8 / (t[3] * 1e6) for t in TYPES]          # 원/kWh
KWH_PER = [t[3] * 1e6 / t[2] for t in TYPES]                # 1기당 연 충전량 kWh

# 시도 (이름, 타일 열, 타일 행, 전기차 천 대, 급속충전기 기, 급속 가동률 %)
REG = [("인천", 0, 0, 46, 2610, 18.6), ("서울", 1, 0, 138, 7300, 23.8), ("경기", 2, 0, 230, 13950, 21.7),
       ("강원", 3, 0, 22, 2630, 11.0), ("충남", 0, 1, 34, 3130, 14.0), ("세종", 1, 1, 7, 810, 12.8),
       ("충북", 2, 1, 26, 2550, 13.6), ("경북", 3, 1, 33, 3680, 11.4), ("전북", 0, 2, 21, 2220, 12.2),
       ("대전", 1, 2, 24, 1790, 17.0), ("대구", 2, 2, 49, 3260, 22.6), ("울산", 3, 2, 15, 1180, 16.2),
       ("전남", 0, 3, 27, 3440, 10.2), ("광주", 1, 3, 19, 1300, 18.9), ("경남", 2, 3, 51, 4300, 15.4),
       ("부산", 3, 3, 67, 3150, 25.4), ("제주", 0, 4, 41, 4700, 9.4)]
EV25 = 850
assert sum(r[3] for r in REG) == EV25 and sum(r[4] for r in REG) == FAST25
RATIO = {r[0]: r[3] * 1000 / r[4] for r in REG}          # 급속 1기당 전기차(대)
DENS = {r[0]: r[4] / r[3] for r in REG}                  # 전기차 1,000대당 급속충전기(기)
RU = {r[0]: r[5] for r in REG}
NAT_RATIO = EV25 * 1000 / FAST25
NAT_DENS = FAST25 / EV25
UTIL25 = sum(r[4] * r[5] for r in REG) / FAST25
assert round(UTIL25, 1) == round(UTIL25_CAT, 1) == 17.5
EDGES = [10, 13, 16, 19]


def binof(v):
    return sum(v >= e for e in EDGES)


BIN_LBL = ["10대 미만", "10–13대", "13–16대", "16–19대", "19대 이상"]
TIGHT = [r[0] for r in REG if DENS[r[0]] < NAT_DENS and r[5] > UTIL25]
LOOSE = [r[0] for r in REG if r[0] not in TIGHT]
TIGHT_EV = sum(r[3] for r in REG if r[0] in TIGHT) / EV25 * 100
TIGHT_FAST = sum(r[4] for r in REG if r[0] in TIGHT) / FAST25 * 100
_xs = [DENS[r[0]] for r in REG]
_ys = [r[5] for r in REG]
_mx, _my = sum(_xs) / 17, sum(_ys) / 17
CORR = sum((a - _mx) * (b - _my) for a, b in zip(_xs, _ys)) / math.sqrt(
    sum((a - _mx) ** 2 for a in _xs) * sum((b - _my) ** 2 for b in _ys))
RMAX = max(RATIO, key=RATIO.get)
RMIN = min(RATIO, key=RATIO.get)

# 권역별 급속 충전량 (급속+초급속 1,290 GWh를 충전기×가동률 비중으로 배분)
KW = [("수도권", ["서울", "경기", "인천"]), ("충청권", ["대전", "세종", "충북", "충남"]),
      ("호남권", ["광주", "전북", "전남"]), ("대경권", ["대구", "경북"]),
      ("동남권", ["부산", "울산", "경남"]), ("강원·제주", ["강원", "제주"])]
KW_G = {"수도권": 0.24, "충청권": 0.31, "호남권": 0.18, "대경권": 0.27, "동남권": 0.35, "강원·제주": 0.09}
FE25 = TYPES[1][3] + TYPES[2][3]
_w = {k: sum(dict((r[0], r[4] * r[5]) for r in REG)[m] for m in mem) for k, mem in KW}
KW_E25 = {k: FE25 * _w[k] / sum(_w.values()) for k, _ in KW}
KW_E24 = {k: KW_E25[k] / (1 + KW_G[k]) for k, _ in KW}
SEAS = [1.12, 0.98, 0.96, 0.93, 0.97, 0.98, 1.04, 1.10, 1.00, 0.98, 0.95, 1.09]


KW_ADJ = {  # 권역별 계절 편차(월) — 수도권 겨울, 동남·강원·제주 여름 휴가철, 호남 추석 성수기
    "수도권": [0.04, 0.03, 0, -0.01, -0.02, -0.02, -0.02, -0.04, -0.01, 0, 0.02, 0.03],
    "충청권": [0, 0, 0.01, 0.02, 0.02, 0, -0.01, -0.02, 0, 0.01, 0, -0.03],
    "호남권": [-0.02, -0.03, 0, 0, 0.01, 0, 0, 0.02, 0.06, 0.04, -0.02, -0.06],
    "대경권": [0, -0.02, -0.02, -0.01, 0, 0.03, 0.05, 0.04, 0, -0.02, -0.02, -0.03],
    "동남권": [-0.02, -0.03, -0.02, 0, 0.01, 0.02, 0.06, 0.09, 0, -0.03, -0.04, -0.04],
    "강원·제주": [-0.06, -0.08, -0.05, -0.02, 0.03, 0.04, 0.14, 0.22, 0.02, 0.02, -0.08, -0.08]}
KW_TR = {"수도권": (0.06, 0.08), "충청권": (0.08, 0.16), "호남권": (0.05, 0.06), "대경권": (0.07, 0.12),
         "동남권": (0.08, 0.18), "강원·제주": (0.02, 0.03)}


def monthly(annual, a=0.10, adj=None, seed=0):
    """연간값을 월로 배분(계절 + 권역 편차 + 연내 추세 + 결정적 잡음). 합계 = 연간값."""
    adj = adj or [0] * 12
    w = [(SEAS[m] + adj[m] + 0.012 * math.sin((m + 1) * (seed + 3) * 1.7)) * (1 + a * (m - 5.5) / 11) for m in range(12)]
    t = sum(w)
    return [annual * x / t for x in w]


KW_IDX = {}
for i, (k, _) in enumerate(KW):
    base = KW_E24[k] / 12
    m24 = monthly(KW_E24[k], KW_TR[k][0], KW_ADJ[k], seed=2 * i)
    m25 = monthly(KW_E25[k], KW_TR[k][1], KW_ADJ[k], seed=2 * i + 1)
    assert abs(sum(m24) - KW_E24[k]) < 1e-6 and abs(sum(m25) - KW_E25[k]) < 1e-6
    KW_IDX[k] = ([v / base * 100 for v in m24], [v / base * 100 for v in m25])
KW_FAST = sorted(KW_G, key=KW_G.get, reverse=True)

# 요일 × 2시간 급속 가동률(%)
DAYS = ["월", "화", "수", "목", "금", "토", "일"]
HBIN = ["00", "02", "04", "06", "08", "10", "12", "14", "16", "18", "20", "22"]
HEAT = [[9, 4, 4, 12, 22, 20, 21, 22, 24, 28, 21, 14], [9, 4, 4, 12, 22, 20, 21, 22, 24, 28, 21, 14],
        [9, 4, 4, 12, 22, 20, 21, 22, 24, 29, 22, 14], [9, 4, 4, 12, 22, 20, 21, 22, 24, 29, 22, 14],
        [10, 4, 4, 12, 21, 20, 22, 24, 26, 30, 24, 17], [11, 4, 4, 8, 17, 27, 33, 38, 32, 26, 19, 13],
        [12, 5, 3, 6, 15, 26, 32, 35, 30, 24, 17, 11]]
assert sum(map(sum, HEAT)) == round(UTIL25 * 84)
HPEAK = max(((v, d, h) for d, row in enumerate(HEAT) for h, v in enumerate(row)))
WKD = sum(map(sum, HEAT[:5])) / 60
WKE = sum(map(sum, HEAT[5:])) / 24
HOURS = UTIL25 / 100 * 24

# 충전 시도 퍼널 (2025.09 운전자 패널, 시도 = 100)
ATT = 12480
FUN = [("충전소 도착", "앱 경로 안내 후 도착", 100.0), ("빈 충전기 있음", "대기·점유 차량 없음", 91.6),
       ("충전기 정상 작동", "고장·통신 오류 없음", 84.9), ("인증·결제 성공", "회원카드·앱·로밍", 81.8),
       ("목표 충전량 도달", "중단·강제 종료 없음", 78.4)]
DROP = [round(FUN[i - 1][2] - FUN[i][2], 1) for i in range(1, 5)]
FAIL = round(100 - FUN[-1][2], 1)
assert round(sum(DROP), 1) == FAIL == 21.6
FAILC = {"충전 전문": (5.1, 38), "에너지 계열": (6.0, 25), "완성차 계열": (3.9, 15), "공공·지자체": (12.2, 22)}
assert round(sum(v * w for v, w in FAILC.values()) / 100, 1) == DROP[1]

# 사업자 (이름, 범주, 급속충전기 2021–2025, 2025 초급속 수, 2025 가동률)
OPS = [("볼타로", "충전 전문", [900, 2100, 4200, 7200, 9800], 3330, 21.6),
       ("모아차지", "충전 전문", [1300, 2000, 3300, 4700, 5400], 920, 19.2),
       ("충전숲", "충전 전문", [700, 1100, 1700, 3300, 4300], 1250, 20.1),
       ("한누리에너지", "에너지 계열", [1900, 3600, 5100, 6900, 8900], 1600, 17.4),
       ("서해에너지", "에너지 계열", [1000, 1700, 2600, 3800, 3900], 350, 15.6),
       ("라온모터스", "완성차 계열", [500, 1300, 2700, 4600, 6100], 2500, 18.6),
       ("다솜오토", "완성차 계열", [400, 800, 1600, 2300, 2100], 500, 16.1),
       ("공공통합망", "공공·지자체", [3200, 4100, 5300, 5700, 5900], 240, 13.1)]
RANK = {}
for yi in range(5):
    order = sorted(OPS, key=lambda o: -o[2][yi])
    for r, o in enumerate(order, 1):
        RANK.setdefault(o[0], []).append(r)
TOP8 = sum(o[2][4] for o in OPS)
OTH25, OTH24 = FAST25 - TOP8, FAST24 - sum(o[2][3] for o in OPS)
OTH_ULTRA = TYPES[2][2] - sum(o[3] for o in OPS)
OTH_UTIL = (UTIL25 * FAST25 - sum(o[2][4] * o[4] for o in OPS)) / OTH25
LEAGUE = sorted(OPS, key=lambda o: -o[2][4])

# 밸류체인 (단계, 매출 억 원, 영업이익률 %)
VC = [("충전기 제조", 4600, 6.0), ("설치·시공", 2100, 4.0), ("유지보수(O&M)", 1300, 11.0),
      ("충전 운영(CPO)", 7400, 2.5), ("로밍·결제 플랫폼", 900, 18.0)]
VC_REV = sum(v[1] for v in VC)
VC_PROF = [v[1] * v[2] / 100 for v in VC]
VC_PT = sum(VC_PROF)
assert VC[3][1] == MKT[4] and round(VC_PT) == 850

# 전기차 보급과 시나리오 (만 대)
EVH = [23.1, 38.0, 54.4, 68.0, 85.0]
SCN = {"저성장": [85.0, 98, 111, 124, 136, 148], "기본": [85.0, 104, 124, 145, 163, 180],
       "고성장": [85.0, 110, 136, 165, 193, 220]}
assert EVH[-1] * 10 == EV25
PACE25 = (FAST25 - FAST24) / 1e4                       # 2025년 급속 증설, 만 기


def need(ev30):
    n = ev30 / 10
    add = n - FAST25 / 1e4
    return n, add, add / 5, add / 5 / PACE25


N_BASE = need(SCN["기본"][-1])

# 그림 목록 (번호, 짧은 제목, 쪽)
FIGS = [("FIG 01", "시장 규모 2021–2030E", 5), ("FIG 02", "전년 대비 성장률", 5),
        ("FIG 03", "범주별 매출 2021–2025", 6), ("FIG 04", "범주별 매출 증가분", 6),
        ("FIG 05", "범주별 매출 비중 변화", 6), ("FIG 06", "범주별 급속 가동률", 7),
        ("FIG 07", "유형별 충전량·매출 비중", 8), ("FIG 08", "유형별 kWh당 요금", 8),
        ("FIG 09", "시도별 급속 1기당 전기차", 9), ("FIG 10", "시도별 순위", 9),
        ("FIG 11", "충전기 밀도와 가동률", 10), ("FIG 12", "권역별 월 충전량 지수", 11),
        ("FIG 13", "요일·시간대별 가동률", 12), ("FIG 14", "급속 충전 단계별 성공률", 13),
        ("FIG 15", "범주별 고장 조우율", 13), ("FIG 16", "사업자 순위 변화", 14),
        ("TABLE 01", "상위 8개 사업자 현황", 15), ("FIG 17", "밸류체인 이익 풀", 16),
        ("FIG 18", "정책·시장 연표", 17), ("FIG 19", "전기차 보급 시나리오", 19),
        ("TABLE 02", "시나리오별 충전기 소요", 19)]
FIG_SEEN = {}
NFIG = sum(f[0].startswith("FIG") for f in FIGS)
NTAB = len(FIGS) - NFIG

CHAPTERS = [("01", "시장 규모와 구조", "5–8"), ("02", "인프라와 지역", "9–13"),
            ("03", "경쟁과 수익성", "14–16"), ("04", "정책과 전망", "17–19")]

N0 = lambda v: f"{v:,.0f}"
N1 = lambda v: f"{v:,.1f}"
SG = lambda v, d=1: ("+" if v >= 0 else "−") + f"{abs(v):,.{d}f}"

# ════════════════════════════════════════════════════════════════════
# 덱 · 레이아웃
# ════════════════════════════════════════════════════════════════════
D = Deck(THEME)
D.prs.core_properties.title = "데이터 인포그래픽 헤비 — 산업 리서치 리포트 템플릿"
D.prs.core_properties.author = "design-diversity"
D.keep_layouts({0: "DI 01 표지", 1: "DI 05 본문 · 다크", 2: "DI 03 간지", 5: "DI 02 본문 · 피겨", 6: "DI 04 빈 화면"})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")
bg(D.prs.slide_master, BG)
for nm, c in (("DI 05 본문 · 다크", INK), ("DI 02 본문 · 피겨", BG), ("DI 04 빈 화면", BG)):
    bg(D.layouts[nm], c)
bg(D.layouts["DI 01 표지"], grad=[(0, DSURF), (1, INK)], angle=60)
bg(D.layouts["DI 03 간지"], grad=[(0, DSURF), (0.55, INK), (1, INK)], angle=120)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts["DI 01 표지"]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0], ML, 1.85, 4.9, 1.45, 40, "bold", WHT,
                  spc=-1.4, ls=1.04, prompt="리포트 제목 (2줄 이내)")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0], ML, 5.38, 4.6, 0.95, 12.5, "reg", DMUT,
                  ls=1.45, prompt="이번 호의 결론 1~2문장")
lo = D.layouts["DI 02 본문 · 피겨"]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.62, CW, 0.86, 22, "bold", INK, spc=-0.4, ls=1.08,
                  prompt="결론을 숫자와 함께 한 문장으로 (최대 2줄)")
lo = D.layouts["DI 03 간지"]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 4.05, 4.9, 0.7, 36, "bold", WHT, spc=-1.2, ls=1.0,
                  prompt="장 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], ML, 4.85, 4.55, 1.2, 12.5, "reg", DMUT, ls=1.45,
                  prompt="이 장의 결론 1~2문장")
lo = D.layouts["DI 05 본문 · 다크"]
for ph in list(lo.placeholders):
    if ph.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        ph._element.getparent().remove(ph._element)
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 0.62, CW, 0.86, 22, "bold", WHT, spc=-0.6, ls=1.08,
                  prompt="결론을 숫자와 함께 한 문장으로 (최대 2줄)")

sc = D.scratch()
FOOT = "YUNSEUL INDUSTRY DATA LAB  ·  전기차 충전 산업 모니터 2026  ·  YS-IM-2026-07"


def logo(sl, x, y, d=0.075, g=0.022):
    """2×2 유닛 타일 로고 — 범주 4색. 반환: 도형 목록."""
    return [box(sl, x + (i % 2) * (d + g), y + (i // 2) * (d + g), d, d, fill=c) for i, (_, c) in enumerate(CATS)]


for lname, rl, tc, nc in (("DI 02 본문 · 피겨", BRD, MUT, INK), ("DI 04 빈 화면", BRD, MUT, INK),
                          ("DI 05 본문 · 다크", DLINE, DMUT, WHT), ("DI 03 간지", DLINE, DMUT, WHT)):
    D.move_to_layout(line(sc, ML, 6.98, CR, 6.98, rl, 0.5), lname)
    for shp in logo(sc, ML, 7.085, 0.06, 0.018):
        D.move_to_layout(shp, lname)
    D.move_to_layout(text(sc, ML + 0.22, 7.07, 7, 0.2, P(FOOT, S(MONO, 7, tc, spc=0.4)), wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.6, 7.06, 0.6, 0.2, S(MONOM, 8, nc)), lname)
for shp in logo(sc, ML, 0.535, 0.075, 0.022):
    D.move_to_layout(shp, "DI 01 표지")
D.move_to_layout(text(sc, ML + 0.28, 0.5, 6, 0.24, P([("YUNSEUL", S(MONOB, 9, WHT, spc=2.4)),
                                                      ("    윤슬산업데이터연구소", S("semi", 9, DMUT))]),
                      wrap=False, check=False), "DI 01 표지")


# ════════════════════════════════════════════════════════════════════
# 공용 컴포넌트
# ════════════════════════════════════════════════════════════════════
def header(s, ch=None, kicker=None, filt=None, dark=False):
    y = 0.3
    if ch is not None:
        for i in range(4):
            box(s, ML + i * 0.2, y + 0.08, 0.16, 0.045, fill=(WHT if dark else INK) if i == ch else (DLINE if dark else FNT))
        n, name, _ = CHAPTERS[ch]
        text(s, ML + 0.92, y, 5, 0.2, P([(n + "  ", S(MONOB, 8, WHT if dark else INK)),
                                          (name, S("semi", 8.5, WHT if dark else INK))]), wrap=False, check=False)
    elif kicker:
        text(s, ML, y, 6, 0.2, P(kicker, S(MONOM, 7.5, MUT, spc=0.8)), wrap=False, check=False)
    if filt:
        x = CR
        kst, vst = S(MONO, 7, DMUT if dark else MUT, spc=0.6), S("med", 8, WHT if dark else INK)
        for i, (k, v) in enumerate(reversed(filt)):
            runs = [(k + "  ", kst), (v, vst)]
            w = text_fit_w([P(runs)]) + 0.04
            x -= w
            text(s, x, y, w + 0.04, 0.2, P(runs), wrap=False, check=False)
            if i < len(filt) - 1:
                x -= 0.18
                line(s, x + 0.09, y + 0.03, x + 0.09, y + 0.19, DLINE if dark else FNT, 0.75)


def body(title, ch=None, kicker=None, filt=None, notes=None, layout="DI 02 본문 · 피겨"):
    s = D.slide(layout, notes)
    dark = "다크" in layout
    if title is not None:
        st = dict(T_TITLE, c=WHT) if dark else T_TITLE
        fill_tf(s.shapes.title.text_frame, P(title, st, ls=1.08))
        _check_fit(P(title, st, ls=1.08), CW, 0.88, label="title")
    header(s, ch, kicker, filt, dark=dark)
    return s


def open_fig(s, x, y, fig, title, unit=None, dark=False, w=9.0):
    """패널 없는(오픈) 그림 머리: FIG 번호 + 제목 + 단위."""
    fig_mark(fig)
    text(s, x, y, 3, 0.18, P(fig, dict(T_FIG, c=DMUT) if dark else T_FIG), wrap=False, check=False)
    runs = [(title, S("semi", 11, WHT if dark else INK))] + ([("  " + unit, S("reg", 9, DMUT if dark else MUT))] if unit else [])
    text(s, x, y + 0.2, w, 0.26, P(runs), wrap=False, check=False)


def open_src(s, src, x=ML, y=6.5, w=None, dark=False):
    w = w or span(9)
    ps = src_paras(src, dict(T_SRC, c=DMUT) if dark else T_SRC, dict(T_SRCB, c=DMUT) if dark else T_SRCB)
    hh = _check_fit(ps, w, 5) / 72 + 0.02
    text(s, x, y, w, hh, ps, check=False)


def grad_runs(tb, stops, angle=90):
    """텍스트 런 채움을 그라디언트로 (거대 숫자용)."""
    for r in tb._element.iter(qn("a:r")):
        rPr = r.find(qn("a:rPr"))
        sf = rPr.find(qn("a:solidFill"))
        sf.addprevious(_gradfill(stops, angle))
        rPr.remove(sf)


def ser_alpha(sr, a):
    ln = sr.format.line._get_or_add_ln()
    clr = ln.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(a * 100000)))


def lfield(s, xs, ys, x0, x1, y0, y1, color=DLINE, alpha=0.6, w=0.5):
    """라인 필드(정밀 격자): xs 세로선, ys 가로선."""
    for x in xs:
        line_alpha(line(s, x, y0, x, y1, color, w), alpha)
    for y in ys:
        line_alpha(line(s, x0, y, x1, y, color, w), alpha)


def src_paras(src, st=T_SRC, stb=T_SRCB):
    out = []
    for ln in src.split("\n"):
        if ":" in ln[:4]:
            k, v = ln.split(":", 1)
            out.append(P([(k + ":", stb), (v, st)], ls=1.25))
        else:
            out.append(P(ln, st, ls=1.25))
    return out


def fig_mark(code):
    FIG_SEEN[code] = len(D.prs.slides) - 1


def panel(s, x, y, w, h, fig=None, title=None, unit=None, src=None, label=None, pad=0.2):
    """흰 모듈 패널: FIG 번호 · 제목(+단위) · 하단 출처. 반환: (내용 상단 y, 내용 하단 y)."""
    box(s, x, y, w, h, fill=WHT, line=BRD, lw=0.75)
    tag = fig or label
    if fig:
        fig_mark(fig)
    if tag:
        text(s, x + pad, y + 0.17, w - 2 * pad, 0.18, P(tag, T_FIG), wrap=False, check=False)
    if title:
        runs = [(title, T_PT)] + ([("  " + unit, T_UNIT)] if unit else [])
        if text_fit_w([P(runs)]) > w - 2 * pad:
            WARN.append(f"[s{len(D.prs.slides) - 1:02d}] 패널 제목 넘침 «{title[:20]}»")
        text(s, x + pad, y + 0.37, w - 2 * pad, 0.26, P(runs), wrap=False, check=False)
    bot = y + h - 0.14
    if src:
        ps = src_paras(src)
        hh = _check_fit(ps, w - 2 * pad, 5) / 72 + 0.02
        text(s, x + pad, bot - hh, w - 2 * pad, hh, ps, check=False)
        bot -= hh + 0.08
    top = y + (0.78 if title else (0.5 if tag else pad))
    return top, bot


def key(s, x, y, items, size=8, right=False, gap=0.24, color=MUT):
    """인라인 범례. items=[(라벨, 색, 종류)] 종류: sq | line | dash | hatch."""
    st = S("reg", size, color)
    mw = {"sq": 0.1, "hatch": 0.1, "line": 0.24, "dash": 0.24}
    ws = [mw[k] + 0.06 + text_fit_w([P(l, st)]) for l, _, k in items]
    tot = sum(ws) + gap * (len(items) - 1)
    if right:
        x -= tot
    for (l, c, k), w in zip(items, ws):
        if k == "sq":
            box(s, x, y + 0.05, 0.1, 0.1, fill=c)
        elif k == "hatch":
            hatch_shape(box(s, x, y + 0.05, 0.1, 0.1, line=c, lw=0.5), c)
        else:
            line(s, x, y + 0.1, x + 0.24, y + 0.1, c, 2.0, dash="dash" if k == "dash" else None)
        text(s, x + mw[k] + 0.06, y, w, 0.2, P(l, st), wrap=False, check=False)
        x += w + gap
    return tot


def catkey(s, x, y, right=True, size=8):
    return key(s, x, y, [(n, c, "sq") for n, c in CATS], size=size, right=right)


def callout(s, px, py, tx, ty, w, head, desc=None, a="l", elbow="v", dot=True, hs=8.5):
    """주석: 데이터 점 (px,py)의 점 + 0.5pt 지시선 + (tx,ty) 텍스트 블록(굵은 첫 구절 + 설명).
    elbow: v = 점에서 세로로 간 뒤 텍스트 첫 줄 높이에서 꺾음 / vonly = 세로선만 / d = 사선."""
    ps = [P(head, S("semi", hs, INK), a=a, ls=1.2)]
    if desc:
        ps.append(P(desc, S("reg", hs - 0.5, MUT), a=a, ls=1.3))
    hh = _check_fit(ps, w, 5) / 72 + 0.03
    text(s, tx, ty, w, hh, ps, check=False)
    ly = ty + 0.09
    if px < tx - 0.02:
        lx = tx - 0.06
    elif px > tx + w + 0.02:
        lx = tx + w + 0.06
    else:
        lx = None
    if lx is None or elbow == "vonly":
        line(s, px, py, px, ty - 0.03 if ty > py else ty + hh, INK, 0.5)
    elif elbow == "v":
        line(s, px, py, px, ly, INK, 0.5)
        line(s, px, ly, lx, ly, INK, 0.5)
    else:
        line(s, px, py, lx, ly, INK, 0.5)
    if dot:
        box(s, px - 0.035, py - 0.035, 0.07, 0.07, fill=INK, shape="oval")
    return hh


def hatch_shape(shape, fg, bgc=WHT, prst="ltUpDiag"):
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    pf = etree.Element(qn("a:pattFill"))
    pf.set("prst", prst)
    etree.SubElement(pf, qn("a:fgClr")).append(_clr(fg))
    etree.SubElement(pf, qn("a:bgClr")).append(_clr(bgc))
    spPr.find(qn("a:prstGeom")).addnext(pf)
    return shape


def hatch_fmt(fmt, fg, bgc=WHT, prst="ltUpDiag", line_c=None, lw=0.75):
    """차트 막대(계열·점) 해칭 채움 — 전망치 표기."""
    fill_of(fmt, fg, line=line_c, lw=lw)
    spPr = fmt._element.find(qn("c:spPr"))
    sf = spPr.find(qn("a:solidFill"))
    pf = etree.Element(qn("a:pattFill"))
    pf.set("prst", prst)
    etree.SubElement(pf, qn("a:fgClr")).append(_clr(fg))
    etree.SubElement(pf, qn("a:bgClr")).append(_clr(bgc))
    sf.addprevious(pf)
    spPr.remove(sf)


def poly(s, pts, color, w=1.5, fill=None, close=False, alpha=None, dash=None):
    """네이티브 자유형(꺾은선) — 스파크라인·범프·슬로프."""
    fb = s.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
    fb.add_line_segments([(E(x), E(y)) for x, y in pts[1:]], close=close)
    shp = fb.convert_to_shape()
    _strip_style(shp)
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if color:
        shp.line.color.rgb = rgb(color)
        shp.line.width = Pt(w)
        if dash:
            shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        ln = shp.line._get_or_add_ln()
        etree.SubElement(ln, qn("a:round"))
        if alpha:
            line_alpha(shp, alpha)
    else:
        shp.line.fill.background()
    return shp


def spark(s, x, y, w, h, vals, color, lw=1.5, vmin=None, vmax=None, split=None):
    vmin = min(vals) if vmin is None else vmin
    vmax = max(vals) if vmax is None else vmax
    pts = [(x + w * i / (len(vals) - 1), y + h * (1 - (v - vmin) / (vmax - vmin))) for i, v in enumerate(vals)]
    if split:
        poly(s, pts[:split + 1], color, lw)
        poly(s, pts[split:], color, lw, dash=True)
    else:
        poly(s, pts, color, lw)
    ex, ey = pts[-1]
    box(s, ex - 0.04, ey - 0.04, 0.08, 0.08, fill=color, shape="oval")


def cross_between(ch, val="between"):
    for vax in ch._chartSpace.iter(qn("c:valAx")):
        cb = vax.find(qn("c:crossBetween"))
        if cb is not None:
            cb.set("val", val)


def gridlines(ax, color=BRD, w=0.5):
    ax.has_major_gridlines = True
    ax.major_gridlines.format.line.color.rgb = rgb(color)
    ax.major_gridlines.format.line.width = Pt(w)


def labels(ser, fmt, size=8.5, color=INK, f="semi", pos=None):
    dl = ser.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = fmt, False
    if pos is not None:
        dl.position = pos
    dl.font.size, dl.font.color.rgb = Pt(size), rgb(color)
    dl.font.name = FACE[f][0]
    return dl


def delta_run(v, d=1, unit="%", size=8.5, f="semi"):
    if abs(v) < 1e-9:
        return ("—", S(f, size, MUT))
    return (("▲ " if v > 0 else "▼ ") + f"{abs(v):,.{d}f}{unit}", S(f, size, UP if v > 0 else DN))


def chip(s, x, y, color, d=0.1):
    box(s, x, y, d, d, fill=color)


# ════════════════════════════════════════════════════════════════════
# 01 표지 — 시그니처 '유닛 타일' 와플(화면 오른쪽 58%, 사방 크롭) + 격자 라인 필드
# ════════════════════════════════════════════════════════════════════
s = D.slide("DI 01 표지", notes="[DI 01 표지] 시그니처 모티프 '유닛 타일'의 원형 — 오른쪽 와플(100칸 = 100%, 행 우선 채움)이 화면 밖으로 잘려 나가며 표지를 지배합니다. 칸 색은 범주 비중대로 다시 칠하고, 띠 안의 큰 비중 숫자도 함께 고치세요. 왼쪽의 옅은 격자선은 와플 격자를 연장한 라인 필드, 제목·부제는 플레이스홀더입니다.")
WP, WC = 0.81, 0.74
wx0, wy0 = 5.62, -0.27
gx_ = [wx0 - (WP - WC) / 2 - k * WP for k in range(7)]
gy_ = [wy0 + j * WP - (WP - WC) / 2 for j in range(1, 10)]
lfield(s, gx_, gy_, 0, wx0 - (WP - WC) / 2, 0, 7.5, DLINE, 0.55)
cells = []
for n, c in CATS:
    cells += [c] * int(round(SH[n][4]))
assert len(cells) == 100
for k, c in enumerate(cells):
    r, col = divmod(k, 10)
    t = box(s, wx0 + col * WP, wy0 + r * WP, WC, WC, fill=c)
    set_fill(t, grad=[(0, c), (1, mix(c, 0.84, "000000"))], angle=45)
for (n, c), (col, r) in zip(CATS, ((0, 1), (0, 4), (0, 7), (6, 8))):
    tc = WHT if c in (BLUE, CORAL) else INK
    text(s, wx0 + col * WP + 0.12, wy0 + r * WP + 0.06, 3.0, 0.95,
         [P([(f"{SH[n][4]:.0f}", S("bold", 44, tc, spc=-1.5)), ("%", S("bold", 20, tc))], ls=1.0),
          P(n, S("med", 10, tc), ls=1.1)], check=False)
text(s, wx0 - 0.27 - 2.1 + 0.1, 3.75 - 0.1, 4.2, 0.2,
     P("2025 충전 서비스 매출 7,400억 원  ·  사업자 범주별  ·  1칸 = 1%", S(MONO, 7, DMUT, spc=0.5), a="c"),
     wrap=False, check=False, rot=270)
text(s, ML, 1.55, 5, 0.2, P("INDUSTRY MONITOR  ·  VOL. 07", S(MONOM, 8, DEEM, spc=2.4)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("전기차 충전\n산업 모니터", S("bold", 40, WHT, spc=-1.4), ls=1.04))
_check_fit(P("전기차 충전\n산업 모니터", S("bold", 40, WHT, spc=-1.4), ls=1.04), 4.9, 1.45, label="cover title")
yr_tb = text(s, ML - 0.12, 2.98, 5.1, 2.2, P("2026", S("light", 150, WHT, spc=-7)), wrap=False, check=False)
grad_runs(yr_tb, [(0, WHT), (1, DEEM)], 90)
if text_fit_w([P("2026", S("light", 150, WHT, spc=-7))]) > wx0 - ML - 0.3:
    WARN.append("[s01] 2026 폭 초과")
sub_ = "충전 서비스 시장은 4년 만에 3.5배가 됐다. 그 사이 가동률과 수익은 지역과 사업자에 따라 크게 벌어졌다."
fill_tf(s.placeholders[1].text_frame, P(sub_, S("reg", 12.5, DMUT), ls=1.45))
_check_fit(P(sub_, S("reg", 12.5, DMUT), ls=1.45), 4.6, 0.95, label="cover sub")
text(s, ML, 6.42, 4.9, 0.45, [P([("발간 ", S(MONO, 7.5, DMUT, spc=0.4)), ("2026.11.20", S(MONOM, 7.5, WHT, spc=0.4)),
                                 ("     보고서 ", S(MONO, 7.5, DMUT, spc=0.4)), ("YS-IM-2026-07", S(MONOM, 7.5, WHT, spc=0.4))], ls=1.5),
                              P([("데이터 기준 ", S(MONO, 7.5, DMUT, spc=0.4)), ("2025.12.31", S(MONOM, 7.5, WHT, spc=0.4)),
                                 (f"     21쪽 · 그림 {NFIG} · 표 {NTAB}", S(MONO, 7.5, DMUT, spc=0.4))], ls=1.5)], check=False)

# ════════════════════════════════════════════════════════════════════
# 02 목차 + 그림 목차
# ════════════════════════════════════════════════════════════════════
s = body(f"목차 — 네 개의 장, 그림 {NFIG}개와 표 {NTAB}개", kicker="CONTENTS",
         notes="[DI 02 본문 — 목차 + 그림·표 목차] 왼쪽은 장 번호·제목·포함 내용·쪽 범위, 오른쪽은 리서치 리포트의 '그림 목차'로 FIG·TABLE 번호와 쪽을 2단으로 나열합니다. 그림을 추가·삭제하면 번호를 다시 매기고 본문 패널의 FIG 라벨과 함께 고치세요.")
chs = [("01", "시장 규모와 구조", "5–8", "시장 규모와 전망, 사업자 범주별 매출, 가동률, 충전기 유형"),
       ("02", "인프라와 지역", "9–13", "시도별 충전기 밀도와 가동률, 권역별 충전량, 시간대, 충전 성공률"),
       ("03", "경쟁과 수익성", "14–16", "사업자 순위 변화, 상위 8개사 현황, 밸류체인 이익 풀"),
       ("04", "정책과 전망", "17–19", "정책·시장 연표, 2030년 급속충전기 소요, 보급 시나리오"),
       ("A", "부록", "20", "데이터 출처, 조사 설계, 용어 정의")]
lw5 = span(5)
line(s, ML, 1.86, ML + lw5, 1.86, INK, 0.75)
for i, (n, t, p, d) in enumerate(chs):
    y = 1.86 + i * 0.86
    last = n == "A"
    text(s, ML, y + 0.17, 0.5, 0.22, P(n, S(MONOM, 10, FNT if last else MUT)), wrap=False, check=False)
    text(s, ML + 0.55, y + 0.1, 3.6, 0.34, P(t, S("semi", 16, MUT if last else INK, spc=-0.3)), wrap=False, check=False)
    text(s, ML + lw5 - 1.0, y + 0.16, 1.0, 0.22, P("p." + p, S(MONOM, 9, FNT if last else INK), a="r"), wrap=False, check=False)
    if not last:
        lo_, hi_ = map(int, p.split("–"))
        nf = sum(lo_ <= f[2] <= hi_ for f in FIGS)
        for q in range(nf):
            box(s, ML + lw5 - 1.85 + q * 0.105, y + 0.2, 0.08, 0.08, fill=INK)
        text(s, ML + lw5 - 1.85 - 0.62, y + 0.16, 0.58, 0.18, P(f"그림 {nf}", S(MONO, 7, MUT), a="r"), wrap=False, check=False)
    text(s, ML + 0.55, y + 0.48, lw5 - 0.55, 0.26, P(d, S("reg", 9, FNT if last else MUT)))
    line(s, ML, y + 0.86, ML + lw5, y + 0.86, BRD, 0.5)
rx0, rw = cx(6), span(6)
text(s, rx0, 1.66, 4, 0.18, P("그림·표 목차", S(MONOM, 7.5, MUT, spc=0.6)), wrap=False, check=False)
line(s, rx0, 1.86, CR, 1.86, INK, 0.75)
colw2 = (rw - 0.3) / 2
for k, (code, t, p) in enumerate(FIGS):
    c, r = divmod(k, 11)
    x, y = rx0 + c * (colw2 + 0.3), 1.86 + r * 0.38
    tab = code.startswith("TABLE")
    text(s, x, y + 0.11, 0.72, 0.18, P(code, S(MONOM, 7.5, INK if tab else MUT)), wrap=False, check=False)
    text(s, x + 0.74, y + 0.09, colw2 - 1.05, 0.22, P(t, S("reg", 9, INK)), wrap=False, check=False)
    if text_fit_w([P(t, S("reg", 9, INK))]) > colw2 - 1.05:
        WARN.append(f"[s02] 그림 목차 넘침 «{t}»")
    text(s, x + colw2 - 0.3, y + 0.11, 0.3, 0.18, P(str(p), S(MONOM, 8, INK), a="r"), wrap=False, check=False)
    line(s, x, y + 0.38, x + colw2, y + 0.38, BRD, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 핵심 결과 요약
# ════════════════════════════════════════════════════════════════════
s = body(f"요약 — 충전 서비스 시장은 4년간 연 {CAGR_A*100:.0f}%씩 커졌지만, 성장은 민간 사업자에 몰렸고 급속 충전 다섯 번 중 한 번은 실패한다",
         kicker="KEY FINDINGS", filt=[("기준", "2025년"), ("범위", "전국 17개 시도")],
         notes="[DI 02 본문 — 핵심 결과 요약] 왼쪽은 리포트 전체를 꿰는 한 문장과 대표 수치 하나, 오른쪽은 결과 6개를 '문장 · 핵심 수치 · 미니 추이 · 쪽' 표로 정리합니다. 미니 차트는 본문 그림과 같은 색 규칙(범주=고정 색상, 순서형=블루 명도)을 따르며 자유형 도형이므로 값을 바꾸면 꺾은선 점을 함께 옮기세요.")
lw4 = span(4)
text(s, ML, 1.72, lw4, 0.18, P("이번 호의 한 줄", S(MONOM, 7.5, MUT, spc=0.6)), wrap=False, check=False)
line(s, ML, 1.96, ML + lw4, 1.96, INK, 0.75)
text(s, ML, 2.12, lw4 - 0.1, 1.5, P("충전 인프라의 질문이 ‘얼마나 많이’에서 ‘얼마나 잘 돌아가나’로 바뀌었다.", S("semi", 17, INK, spc=-0.3), ls=1.35))
text(s, ML, 3.66, lw4, 1.0, P([(f"{HOURS:.1f}", S("bold", 60, BLUE, spc=-1.5)), ("시간", S("bold", 24, BLUE))]), check=False)
text(s, ML, 4.72, lw4 - 0.2, 0.62, P(f"급속충전기 1기가 하루 24시간 중 실제로 충전하는 시간. 2025년 평균 가동률 {UTIL25:.1f}% 기준 (p.12)", S("reg", 9.5, MUT), ls=1.4))
line(s, ML, 5.5, ML + lw4, 5.5, BRD, 0.5)
text(s, ML, 5.62, lw4 - 0.2, 0.9, [P("읽는 법", S("semi", 8.5, INK), sa=2),
                                    P("오른쪽 표의 미니 차트는 각 결과의 추이다. 색은 본문 그림과 같은 규칙을 따른다 — 사업자 범주는 고정 색상, 순서가 있는 값은 블루 명도.", S("reg", 8.5, MUT), ls=1.4)])
px0, pw0 = cx(4), span(8)
panel(s, px0, Y0, pw0, BH, label="결과 6개 — 본문 그림에서 뽑은 것")
x0 = px0 + 0.2
cols = {"n": x0, "t": x0 + 0.38, "f": x0 + 4.45, "s": x0 + 5.95, "p": x0 + 7.35}
hy = Y0 + 0.5
for k, lab, a, w in (("n", "#", "l", 0.3), ("t", "결과", "l", 3), ("f", "핵심 수치", "r", 1.3), ("s", "추이", "l", 1.3), ("p", "쪽", "r", 0.42)):
    text(s, cols[k], hy, w, 0.18, P(lab, T_LBL, a=a), wrap=False, check=False)
line(s, x0, hy + 0.24, x0 + pw0 - 0.4, hy + 0.24, INK, 0.75)
srt = sorted(RATIO.values(), reverse=True)
finds = [
    (f"충전 서비스 매출 {N0(MKT[4])}억 원, 4년 만에 {MKT[4]/MKT[0]:.1f}배", f"2021–25년 연평균 +{CAGR_A*100:.1f}%, 2030년 1조 {MKT[9]-10000:,}억 원 전망", f"+{CAGR_A*100:.1f}%", "mkt", 5),
    (f"시장 증가분의 {PRIV_INC:.0f}%를 민간 사업자가 가져갔다", f"공공·지자체 매출 비중 {SH['공공·지자체'][0]:.0f}% → {SH['공공·지자체'][4]:.0f}%, 증가분 {N0(INC_T)}억 원 중 {INC['공공·지자체']}억 원", f"{PRIV_INC:.0f}%", "priv", 6),
    ("완성차 계열 급속 가동률, 3년 새 두 배", f"{UTIL['완성차 계열'][0]}% → {UTIL['완성차 계열'][-1]}%, 같은 기간 공공은 {UTIL['공공·지자체'][0]}% → {UTIL['공공·지자체'][-1]}%", f"{UTIL['완성차 계열'][-1]}%", "util", 7),
    (f"급속 1기당 전기차, {RMAX} {RATIO[RMAX]:.1f}대 vs {RMIN} {RATIO[RMIN]:.1f}대", f"전국 {NAT_RATIO:.1f}대 — 전기차 {TIGHT_EV:.0f}%가 있는 {len(TIGHT)}개 시도에 급속충전기는 {TIGHT_FAST:.0f}%", f"{RATIO[RMAX]/RATIO[RMIN]:.1f}배", "reg", 9),
    (f"급속 충전 시도 다섯 번 중 한 번이 실패", f"빈 충전기 없음 {DROP[0]}%, 고장 {DROP[1]}% — 공공·지자체 고장 조우율 {FAILC['공공·지자체'][0]}%", f"{FAIL}%", "fun", 13),
    (f"2030년까지 급속충전기 {N_BASE[1]:.1f}만 기 추가 필요", f"연 {N_BASE[2]:.1f}만 기, 2025년 증설 속도({PACE25:.1f}만 기)의 {N_BASE[3]:.1f}배", f"{N_BASE[1]:.1f}만", "scn", 18),
]
RH = (BH - 0.95) / 6
for i, (h, d, f, kind, p) in enumerate(finds):
    y = hy + 0.32 + i * RH
    text(s, cols["n"], y + 0.1, 0.3, 0.2, P(f"{i+1:02d}", S(MONOM, 8.5, MUT)), wrap=False, check=False)
    text(s, cols["t"], y + 0.06, 3.95, 0.26, P(h, S("semi", 10.5, INK)), check=True)
    text(s, cols["t"], y + 0.34, 3.95, 0.24, P(d, S("reg", 8.5, MUT)), check=True)
    text(s, cols["f"], y + 0.06, 1.3, 0.45, P(f, S("bold", 20, INK, spc=-0.5), a="r"), check=False)
    sx, sy, sw, sh = cols["s"], y + 0.12, 1.25, 0.38
    if kind == "mkt":
        spark(s, sx, sy, sw, sh, MKT[:5], BLUE)
    elif kind == "priv":
        spark(s, sx, sy, sw, sh, PRIV, BLUE)
    elif kind == "util":
        spark(s, sx, sy, sw, sh, UTIL["완성차 계열"], AMBER)
    elif kind == "reg":
        bw = sw / 17
        for j, v in enumerate(srt):
            hh = sh * v / srt[0]
            box(s, sx + j * bw + 0.01, sy + sh - hh, bw - 0.02, hh, fill=SEQ[binof(v)])
    elif kind == "fun":
        bw = sw / 5
        for j, (_, _, v) in enumerate(FUN):
            hh = sh * v / 100
            box(s, sx + j * bw + 0.02, sy + sh - hh, bw - 0.04, hh, fill=BLUE if j == 4 else DEEM)
    elif kind == "scn":
        spark(s, sx, sy, sw, sh, EVH + SCN["기본"][1:], BLUE, split=4)
    text(s, cols["p"], y + 0.1, 0.42, 0.2, P(f"p.{p}", S(MONOM, 8, MUT), a="r"), wrap=False, check=False)
    if i < 5:
        line(s, x0, y + RH - 0.04, x0 + pw0 - 0.4, y + RH - 0.04, BRD, 0.5)

# ════════════════════════════════════════════════════════════════════
# 04 장 간지 — 거대 장 번호 + 유닛 타일 막대(1칸 = 1,000억 원)
# ════════════════════════════════════════════════════════════════════
s = D.slide("DI 03 간지", notes="[DI 03 간지] 거대 장 번호(Pretendard Light 210pt, 그라디언트 채움)와 오른쪽 '유닛 타일 막대'가 화면을 나눠 갖습니다. 타일 1칸 = 1,000억 원(반올림), 실적은 위로 갈수록 밝아지는 블루, 기준연도는 순수 블루, 전망은 외곽선 타일. 장을 복제할 때는 그 장의 대표 데이터로 타일 수를 바꾸고 번호·제목·결론을 고치세요.")
header(s, ch=0, dark=True)
nb = text(s, ML - 0.16, 0.5, 5.0, 3.0, P("01", S("light", 210, WHT, spc=-8)), wrap=False, check=False)
grad_runs(nb, [(0, WHT), (1, mix(DEEM, 0.55, INK))], 90)
text(s, ML, 3.72, 4.8, 0.2, P("CHAPTER 01 / 04   ·   p.5–8", S(MONOM, 8, DEEM, spc=2.0)), wrap=False, check=False)
fill_tf(s.shapes.title.text_frame, P("시장 규모와 구조", S("bold", 36, WHT, spc=-1.2)))
dsum = f"충전 서비스 매출은 2025년 {N0(MKT[4])}억 원으로 4년 만에 {MKT[4]/MKT[0]:.1f}배가 됐다. 늘어난 {N0(INC_T)}억 원은 거의 전부 민간 사업자에게 돌아갔다."
fill_tf(s.placeholders[1].text_frame, P(dsum, S("reg", 12.5, DMUT), ls=1.45))
_check_fit(P(dsum, S("reg", 12.5, DMUT), ls=1.45), 4.55, 1.2, label="divider body")
text(s, ML, 6.4, 4.8, 0.2, P(f"이 장의 그림  FIG 01–08   ·   그림 {sum(5 <= f[2] <= 8 for f in FIGS)}개",
                             S(MONO, 7.5, DMUT, spc=0.5)), wrap=False, check=False)
TX0, TX1, TYB, TYT = 5.85, 12.95, 6.42, 0.95
NT = [int(round(v / 1000)) for v in MKT]
pyt = (TYB - TYT) / max(NT)
pxt = (TX1 - TX0) / 10
tw_, th_ = pxt - 0.1, pyt - 0.055
lfield(s, [TX0 + pxt * i - 0.05 for i in range(11)], [TYB - pyt * j + 0.0275 for j in range(max(NT) + 1)],
       TX0 - 0.05, TX1 - 0.05, TYT - 0.03, TYB + 0.03, DLINE, 0.45)
for i, n in enumerate(NT):
    x = TX0 + i * pxt
    for r in range(n):
        y = TYB - (r + 1) * pyt + 0.0275
        if i < 4:
            box(s, x, y, tw_, th_, fill=mix(BLUE, 0.28 + 0.42 * r / max(NT), INK))
        elif i == 4:
            t = box(s, x, y, tw_, th_, fill=BLUE)
            set_fill(t, grad=[(0, BLUE_LT), (1, BLUE)], angle=90)
        else:
            t = box(s, x, y, tw_, th_, line=mix(BLUE, 0.75, INK), lw=0.75)
            set_fill(t, color=BLUE, alpha=0.14)
    top_y = TYB - n * pyt
    st_ = S("bold", 11, WHT) if i == 4 else S(MONO, 7.5, DEEM if i == 9 else DMUT)
    text(s, x - 0.1, top_y - 0.24, tw_ + 0.2, 0.2, P(N0(MKT[i]), st_, a="c"), wrap=False, check=False)
    text(s, x - 0.1, TYB + 0.07, tw_ + 0.2, 0.18, P(YRS[i], S(MONO, 7, WHT if i == 4 else DMUT), a="c"), wrap=False, check=False)
text(s, TX0, TYT - 0.02, 3.6, 0.42, [P("충전 서비스 매출, 억 원", S("semi", 8.5, WHT)),
                                     P("1칸 = 1,000억 원 (반올림)  ·  외곽선 = 전망", S(MONO, 7, DMUT, spc=0.3))], check=False)
xa_, xb_ = TX0 + 4 * pxt + tw_ / 2, TX0 + 9 * pxt + tw_ / 2
text(s, TX0 + 4 * pxt - 3.05, TYB - NT[4] * pyt - 0.62, 2.95, 0.36,
     [P(f"2021–25 연평균 +{CAGR_A*100:.1f}%", S("semi", 9, WHT), a="r"), P(f"2025→30E 연평균 +{CAGR_F*100:.1f}%", S("reg", 8, DMUT), a="r")], check=False)

# ════════════════════════════════════════════════════════════════════
# 05 막대(실적+전망 해칭) + 성장률 라인 + 요약 표
# ════════════════════════════════════════════════════════════════════
s = body(f"충전 서비스 시장은 2025년 {N0(MKT[4])}억 원으로 4년간 연 {CAGR_A*100:.1f}% 커졌고, 2030년 1조 {MKT[9]-10000:,}억 원까지 연 {CAGR_F*100:.1f}%로 성장 속도가 낮아진다",
         ch=0, filt=[("기간", "2021–2030E"), ("범위", "전국"), ("단위", "억 원")],
         notes="[DI 02 본문 — 막대 8열 + 보조 4열] 막대는 네이티브 차트(우클릭 > 데이터 편집). 실적은 #C7D2E8, 기준연도 1개만 블루, 전망은 블루 해칭(패턴 채움)으로 구분합니다. 축 아래 기간 스팬·실적/전망 점선·2025 주석은 도형이므로 값을 바꾸면 위치를 함께 옮기세요.")
pw8 = span(8)
top, bot = panel(s, ML, Y0, pw8, BH, fig="FIG 01", title="충전 서비스 시장 규모, 2021–2030E", unit="(억 원)",
                 src="주: 충전 요금 매출 기준(충전기 판매·설치 제외). 2026E 이후는 기본 시나리오\n출처: 윤슬 충전 인프라 DB(YS-CID), 사업자 공시 집계, 윤슬연구소 전망 모델")
key(s, ML + pw8 - 0.2, Y0 + 0.4, [("실적", DEEM, "sq"), ("2025 기준", BLUE, "sq"), ("전망", HATCH, "hatch")], right=True)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("시장 규모", MKT, number_format="#,##0")
CX, CY, CWd, CH = ML + 0.2, top, pw8 - 0.4, 3.45
PL = (0.0, 0.08, 1.0, 0.84)
VMAX = 20500
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 8.5, line=MUT, lw=0.75)
pl = ch.plots[0]
pl.gap_width = 60
ser = pl.series[0]
fill_of(ser.format, DEEM)
for i in range(10):
    if i == 4:
        fill_of(ser.points[i].format, BLUE)
    elif i > 4:
        hatch_fmt(ser.points[i].format, HATCH, line_c=HATCH, lw=0.75)
labels(ser, "#,##0", 8.5, INK, pos=XL_LABEL_POSITION.OUTSIDE_END)
p4 = ser.points[4].data_label
p4.font.size, p4.font.bold, p4.font.color.rgb = Pt(9.5), True, rgb(BLUE)
p4.position = XL_LABEL_POSITION.OUTSIDE_END
for i in range(5, 10):
    pdl = ser.points[i].data_label
    pdl.font.size, pdl.font.color.rgb = Pt(8.5), rgb(MUT)
    pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 10, 60, VMAX)
xdiv = (cc(4) + cc(5)) / 2
line(s, xdiv, vy(MKT[5]) - 0.45, xdiv, PY + PH, FNT, 0.75, dash="dash")
text(s, xdiv - 0.62, vy(MKT[5]) - 0.47, 0.56, 0.18, P("실적", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)
text(s, xdiv + 0.06, vy(MKT[5]) - 0.47, 0.56, 0.18, P("전망", S(MONO, 7.5, MUT)), wrap=False, check=False)


def span_under(s, x1, x2, y, label, st=None):
    line(s, x1, y, x2, y, INK, 0.75)
    line(s, x1, y - 0.07, x1, y, INK, 0.75)
    line(s, x2, y - 0.07, x2, y, INK, 0.75)
    st = st or S("semi", 8.5, INK)
    w = text_fit_w([P(label, st)]) + 0.16
    box(s, (x1 + x2) / 2 - w / 2, y - 0.1, w, 0.2, fill=WHT, paras=P(label, st, a="c"), inset=0.02, inset_tb=0, check=False)


ys = PY + PH + 0.42
span_under(s, cc(0) - bw_ / 2, cc(4) + bw_ / 2, ys, f"2021–25 실적 · 연평균 +{CAGR_A*100:.1f}%")
span_under(s, cc(5) - bw_ / 2, cc(9) + bw_ / 2, ys, f"2025→30E 전망 · 연평균 +{CAGR_F*100:.1f}%")
callout(s, cc(4), vy(MKT[4]) - 0.27, cc(0) - bw_ / 2, PY + 0.02, 2.55, f"2025년 {N0(MKT[4])}억 원",
        f"전년 대비 +{YOY[3]*100:.1f}%, 2021년({N0(MKT[0])}억 원)의 {MKT[4]/MKT[0]:.1f}배", a="l", elbow="v")
# 오른쪽 위 — 성장률 라인
rx, rw4 = cx(8), span(4)
h1 = 2.62
top, bot = panel(s, rx, Y0, rw4, h1, fig="FIG 02", title="전년 대비 성장률, 2022–2030E", unit="(%)",
                 src="출처: 윤슬연구소 전망 모델")
cd = CategoryChartData()
cd.categories = [y.replace("20", "’", 1) for y in YRS[1:]]
cd.add_series("성장률", [round(v * 100, 1) for v in YOY])
CX2, CY2, CW2, CH2 = rx + 0.15, top - 0.05, rw4 - 0.3, bot - top + 0.05
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX2), E(CY2), E(CW2), E(CH2), cd).chart
chart_base(ch, 8, MUT, plot_layout=(0.03, 0.2, 0.94, 0.62))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 50, 0
axis_style(ch.category_axis, MUT, 7.5, line=MUT, lw=0.75)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb, sr.format.line.width = rgb(BLUE), Pt(2)
sr.marker.style, sr.marker.size = XL_MARKER_STYLE.CIRCLE, 5
sr.marker.format.fill.solid()
sr.marker.format.fill.fore_color.rgb = rgb(WHT)
sr.marker.format.line.color.rgb = rgb(BLUE)
for i in range(4, 9):
    pf = sr.points[i].format
    pf.line.color.rgb, pf.line.width = rgb(BLUE), Pt(2)
    pf.line.dash_style = MSO_LINE_DASH_STYLE.DASH
labels(sr, "0.0", 7.5, INK, f="med", pos=XL_LABEL_POSITION.ABOVE)
cross_between(ch)
chart_fonts(ch)
# 오른쪽 아래 — 요약 표
top, bot = panel(s, rx, Y0 + h1 + 0.15, rw4, BH - h1 - 0.15, label="요약 수치")
tb = Table(s, rx + 0.2, top - 0.08, [1.45, 1.15, rw4 - 0.4 - 2.6], [0.4] * 4)
rows = [("2025년 매출", f"{N0(MKT[4])}억 원", [delta_run(YOY[3] * 100), (" YoY", S("reg", 8, MUT))]),
        ("2021–25 연평균", f"+{CAGR_A*100:.1f}%", [(f"4년 {MKT[4]/MKT[0]:.1f}배", S("reg", 8.5, MUT))]),
        ("2025–30E 연평균", f"+{CAGR_F*100:.1f}%", [(f"5년 {MKT[9]/MKT[4]:.1f}배", S("reg", 8.5, MUT))]),
        ("2030E 매출", f"1조 {MKT[9]-10000:,}억 원", [("기본 시나리오", S("reg", 8.5, MUT))])]
for r, (k, v, note) in enumerate(rows):
    tb.cell(r, 0, P(k, S("reg", 9, MUT)))
    tb.cell(r, 1, P(v, S("semi", 10.5, INK), a="r"))
    tb.cell(r, 2, P(note, a="r"))
    tb.hline(r, BRD, 0.5)
tb.hline(0, INK, 0.75, side="T")
tb.finalize()

# ════════════════════════════════════════════════════════════════════
# 06 누적 막대 + 증가분 막대 + 슬로프
# ════════════════════════════════════════════════════════════════════
s = body(f"2021–25년 시장 증가분 {N0(INC_T)}억 원 중 {PRIV_INC:.0f}%를 민간 사업자가 가져갔고, 공공·지자체의 매출 비중은 {SH['공공·지자체'][0]:.0f}%에서 {SH['공공·지자체'][4]:.0f}%로 줄었다",
         ch=0, filt=[("기간", "2021–2025"), ("범위", "전국"), ("단위", "억 원")],
         notes="[DI 02 본문 — 누적 막대 + 증가분 + 슬로프] 범주 색은 덱 전체에서 고정입니다(충전 전문 블루·에너지 틸·완성차 앰버·공공 코랄). 누적 막대 값 라벨은 숫자 서식 '[>=450]#,##0;\"\"'로 작은 조각을 자동으로 숨깁니다. 범례 대신 마지막 막대 오른쪽에 직접 라벨을 답니다.")
top, bot = panel(s, ML, Y0, pw8, BH, fig="FIG 03", title="사업자 범주별 충전 서비스 매출, 2021–2025", unit="(억 원)",
                 src="주: 450억 원 미만 조각은 값 표기 생략. 막대 위는 연간 합계\n출처: 윤슬 충전 인프라 DB(YS-CID), 사업자 공시 집계")
cd = CategoryChartData()
cd.categories = YRS[:5]
for n in CN:
    cd.add_series(n, REV[n], number_format="#,##0")
CX, CY, CWd, CH = ML + 0.2, top + 0.05, pw8 - 0.4 - 2.05, bot - top - 0.12
PL = (0.0, 0.08, 1.0, 0.84)
VMAX = 8400
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 9, line=MUT, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 70, 100
for k, n in enumerate(CN):
    sr = pl.series[k]
    fill_of(sr.format, CCOL[n], line=WHT, lw=0.75)
    labels(sr, '[>=450]#,##0;""', 8, WHT if CCOL[n] in (BLUE, CORAL) else INK, f="med", pos=XL_LABEL_POSITION.CENTER)
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 5, 70, VMAX)
for i in range(5):
    text(s, cc(i) - 0.5, vy(MKT[i]) - 0.25, 1.0, 0.2, P(N0(MKT[i]), S("semi", 9.5, INK), a="c"), wrap=False, check=False)
acc = 0
for n in CN:
    v = REV[n][4]
    ym = vy(acc + v / 2)
    acc += v
    lx = cc(4) + bw_ / 2
    line(s, lx + 0.04, ym, lx + 0.16, ym, INK, 0.5)
    chip(s, lx + 0.22, ym - 0.05, CCOL[n])
    text(s, lx + 0.38, ym - 0.1, 1.7, 0.2, P([(n + "  ", S("semi", 8.5, INK)), (f"{SH[n][4]:.0f}%", S(MONOM, 8.5, MUT))]),
         wrap=False, check=False)
# 오른쪽 위 — 증가분 막대
h1 = 2.3
top, bot = panel(s, rx, Y0, rw4, h1, fig="FIG 04", title="범주별 매출 증가분, 2021→2025", unit="(억 원)",
                 src=f"주: 증가분 합계 {N0(INC_T)}억 원")
cd = CategoryChartData()
cd.categories = CN
cd.add_series("증가분", [INC[n] for n in CN])
CX2, CY2, CW2, CH2 = rx + 0.2, top - 0.02, rw4 - 0.4, bot - top
PL2 = (0.27, 0.02, 0.58, 0.96)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX2), E(CY2), E(CW2), E(CH2), cd).chart
chart_base(ch, 8.5, INK, plot_layout=PL2)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 2900, 0
axis_style(ch.category_axis, INK, 8.5, line=MUT, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 55
sr = pl.series[0]
for i, n in enumerate(CN):
    fill_of(sr.points[i].format, CCOL[n])
labels(sr, '+#,##0', 8.5, INK, pos=XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
# 오른쪽 아래 — 슬로프
top, bot = panel(s, rx, Y0 + h1 + 0.15, rw4, BH - h1 - 0.15, fig="FIG 05", title="매출 비중 변화, 2021 → 2025", unit="(%)",
                 src="출처: 윤슬 충전 인프라 DB(YS-CID)")
sx1, sx2 = rx + 0.85, rx + rw4 - 1.75
yt, yb = top + 0.22, bot - 0.06
vy_s = lambda v: yb - (v - 5) / 45 * (yb - yt)
text(s, sx1 - 0.4, top - 0.06, 0.8, 0.18, P("2021", S(MONOM, 7.5, MUT), a="c"), wrap=False, check=False)
text(s, sx2 - 0.4, top - 0.06, 0.8, 0.18, P("2025", S(MONOM, 7.5, MUT), a="c"), wrap=False, check=False)
line(s, sx1, yt - 0.04, sx1, yb, BRD, 0.75)
line(s, sx2, yt - 0.04, sx2, yb, BRD, 0.75)
for n in CN:
    a, b = SH[n][0], SH[n][4]
    c = CCOL[n]
    line(s, sx1, vy_s(a), sx2, vy_s(b), c, 2.0)
    for xx, vv in ((sx1, a), (sx2, b)):
        box(s, xx - 0.045, vy_s(vv) - 0.045, 0.09, 0.09, fill=c, shape="oval")
    text(s, sx1 - 0.55, vy_s(a) - 0.1, 0.45, 0.2, P(f"{a:.0f}", S(MONOM, 8.5, INK), a="r"), wrap=False, check=False)
    text(s, sx2 + 0.1, vy_s(b) - 0.1, 1.6, 0.2, P([(f"{b:.0f}  ", S(MONOM, 8.5, INK)), (n, S("reg", 8, MUT))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 07 히어로 차트 — 주석 달린 라인(범주 4색), 패널 없이 슬라이드 전폭
# ════════════════════════════════════════════════════════════════════
s = body(f"완성차 계열의 급속충전기 가동률은 3년 새 두 배({UTIL['완성차 계열'][0]}→{UTIL['완성차 계열'][-1]}%)가 됐고, 공공·지자체는 {UTIL['공공·지자체'][0]}%에서 {UTIL['공공·지자체'][-1]}%로 떨어졌다",
         ch=0, filt=[("기간", "2023 1Q–2025 4Q"), ("대상", "급속·초급속"), ("단위", "%")],
         notes="[DI 02 본문 — 히어로 차트] 패널 없이 슬라이드 전폭을 쓰는 네이티브 라인. 범주 색 고정, 제목이 말하는 두 계열만 3.5pt 실선, 나머지는 2pt 반투명. 범례 대신 선 끝 직접 라벨(값 + 3년 변화). 이벤트 이후 구간의 옅은 블루 띠·세로 점선·교차 주석은 도형이므로 데이터가 바뀌면 함께 옮기세요.")
open_fig(s, ML, Y0 - 0.02, "FIG 06", "사업자 범주별 급속충전기 평균 가동률, 분기", "(%)")
CX, CY, CWd, CH = ML - 0.05, Y0 + 0.45, CW - 2.3, 4.4
PL = (0.035, 0.03, 0.955, 0.86)
X0p, Y0p, W0p, H0p = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
pxl = lambda i: X0p + W0p / 12 * (i + 0.5)
pyl = lambda v: Y0p + H0p * (1 - v / 25)
xe = (pxl(5) + pxl(6)) / 2
box(s, xe, Y0p, X0p + W0p - xe, H0p, fill=TINT6)
cd = CategoryChartData()
cd.categories = QTR
for n in CN:
    cd.add_series(n, UTIL[n])
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 9, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 8.5, face="reg")
va.maximum_scale, va.minimum_scale, va.major_unit = 25, 0, 10
gridlines(va)
axis_style(ch.category_axis, MUT, 8.5, line=MUT, lw=0.75)
WID = {"충전 전문": 2.0, "에너지 계열": 2.0, "완성차 계열": 3.5, "공공·지자체": 3.5}
for k, n in enumerate(CN):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb, sr.format.line.width = rgb(CCOL[n]), Pt(WID[n])
    if WID[n] < 3:
        ser_alpha(sr, 0.55)
    sr.marker.style = XL_MARKER_STYLE.NONE
    lp = sr.points[11]
    lp.marker.style, lp.marker.size = XL_MARKER_STYLE.CIRCLE, 9 if WID[n] > 3 else 6
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(CCOL[n])
    lp.marker.format.line.color.rgb = rgb(WHT)
cross_between(ch)
chart_fonts(ch)
for g, yr in enumerate(("2023", "2024", "2025")):
    text(s, pxl(g * 4) - 0.25, Y0p + H0p + 0.26, pxl(g * 4 + 3) - pxl(g * 4) + 0.5, 0.18, P(yr, S(MONOM, 8.5, INK), a="c"), wrap=False, check=False)
    if g:
        line(s, X0p + W0p / 3 * g, Y0p + H0p + 0.04, X0p + W0p / 3 * g, Y0p + H0p + 0.44, BRD, 0.75)
lx_ = X0p + W0p + 0.28
for n in sorted(CN, key=lambda n: -UTIL[n][-1]):
    v, d_ = UTIL[n][-1], UTIL[n][-1] - UTIL[n][0]
    on = WID[n] > 3
    text(s, lx_, pyl(v) - 0.16, 2.1, 0.32, P([(f"{v}", S("bold", 17 if on else 13, CCOL[n] if on else INK, spc=-0.3)),
                                              ("  " + n, S("semi" if on else "reg", 9, INK if on else MUT))]), wrap=False, check=False)
text(s, lx_, pyl(UTIL["충전 전문"][-1]) - 0.62, 2.1, 0.2, P("2025 4Q · 3년 변화", S(MONO, 7, MUT, spc=0.5)), wrap=False, check=False)
for n in CN:
    v, d_ = UTIL[n][-1], UTIL[n][-1] - UTIL[n][0]
    text(s, lx_ + 1.45, pyl(v) - 0.11, 0.6, 0.2, P([delta_run(d_, 1, "", 8)], a="r"), wrap=False, check=False)
line(s, xe, Y0p, xe, Y0p + H0p, MUT, 0.75, dash="dash")
text(s, xe + 0.08, Y0p + 0.02, 2.6, 0.4, [P("2024.07  완성차 3사 회원 요금 할인", S("semi", 8.5, INK)),
                                          P("이후 완성차 계열 가동률이 분기당 1%p 이상 상승", S("reg", 8, MUT))], check=False)
callout(s, pxl(6), pyl(UTIL["완성차 계열"][6]), pxl(6) + 0.08, pyl(8.2), 1.6, "2024 3Q",
        "완성차가 공공·지자체를 앞지름", elbow="vonly", hs=9)
callout(s, pxl(9), pyl(UTIL["완성차 계열"][9]), pxl(9) + 0.08, pyl(8.2), 1.6, "2025 2Q",
        "완성차가 에너지 계열도 추월", elbow="vonly", hs=9)
gap_a = max(UTIL[n][0] for n in CN) - min(UTIL[n][0] for n in CN)
gap_b = max(UTIL[n][-1] for n in CN) - min(UTIL[n][-1] for n in CN)
callout(s, pxl(0), pyl(UTIL["공공·지자체"][0]), pxl(0) + 0.08, pyl(23.6), 2.4, f"범주 간 격차 {gap_a:.1f}%p → {gap_b:.1f}%p",
        f"2025년 가중 평균 {UTIL25_CAT:.1f}% (시도별 집계 p.10과 같다)", elbow="vonly", hs=9)
open_src(s, "주: 가동률 = 월 충전 시간 ÷ 가용 시간(24시간 × 일수), 분기 평균. 옅은 띠 = 회원 할인 도입 이후\n출처: 윤슬 충전 세션 로그(급속 6.2만 기, 2025년 기준)", y=6.52)

# ════════════════════════════════════════════════════════════════════
# 08 도넛 2개(순서형 블루 명도) + 요금 가로 막대 + 운영 지표 표
# ════════════════════════════════════════════════════════════════════
s = body(f"초급속 충전기는 충전량의 {TYPES[2][3]/E_TOT*100:.0f}%를 맡지만 매출의 {TYPES[2][4]/MKT[4]*100:.0f}%를 만든다 — kWh당 요금이 급속보다 {(PRICE[2]/PRICE[1]-1)*100:.0f}% 높다",
         ch=0, filt=[("기준", "2025년"), ("범위", "전국"), ("단위", "%, 원/kWh")],
         notes="[DI 02 본문 — 도넛 비교 + 막대 + 표] 도넛은 조각 3개까지. 충전기 유형처럼 순서가 있는 값은 범주 4색이 아니라 블루 명도 3단(옅음→짙음)으로 칠합니다. 도넛 중앙 합계와 두 도넛 사이 화살표 주석은 도형이며, 도넛 값은 데이터 편집으로 바꿉니다.")
pw7, pw5 = span(7), span(5)
top, bot = panel(s, ML, Y0, pw7, BH, fig="FIG 07", title="충전기 유형별 비중, 2025 — 충전량과 매출", unit="(%)",
                 src="주: 완속 7–11kW, 급속 50–100kW, 초급속 200kW 이상. 반올림으로 합계가 100이 아닐 수 있음\n출처: 윤슬 충전 세션 로그, 사업자 공시 집계")
DD = 2.7
dxs = [ML + 0.35, ML + pw7 - 0.35 - DD]
dy = top + 0.42
for j, (lab, tot, unit, vals) in enumerate((("충전량", N0(E_TOT), "GWh", [t[3] for t in TYPES]),
                                             ("매출", N0(MKT[4]), "억 원", [t[4] for t in TYPES]))):
    text(s, dxs[j], top, DD, 0.22, P(lab, S("semi", 10, INK), a="c"), wrap=False, check=False)
    pct = [v / sum(vals) * 100 for v in vals]
    cd = CategoryChartData()
    cd.categories = [t[0] for t in TYPES]
    cd.add_series(lab, [round(p, 1) for p in pct])
    ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(dxs[j]), E(dy), E(DD), E(DD), cd).chart
    chart_base(ch, 9, INK, plot_layout=(0.02, 0.02, 0.96, 0.96))
    dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
    for tag, val in (("c:firstSliceAng", 0), ("c:holeSize", 60)):
        el = dn.find(qn(tag))
        if el is None:
            el = etree.SubElement(dn, qn(tag))
        el.set("val", str(val))
    sr = ch.plots[0].series[0]
    for i in range(3):
        fill_of(sr.points[i].format, TCOL[i], line=WHT, lw=1.5)
    labels(sr, '0"%"', 9, WHT, f="semi")
    d0 = sr.points[0].data_label
    d0.number_format, d0.number_format_is_linked = '0"%"', False
    d0.font.size, d0.font.color.rgb = Pt(9), rgb(INK)
    chart_fonts(ch)
    text(s, dxs[j], dy + DD / 2 - 0.3, DD, 0.4, P(tot, S("bold", 20, INK, spc=-0.4), a="c"), check=False)
    text(s, dxs[j], dy + DD / 2 + 0.1, DD, 0.2, P(unit, S("reg", 8.5, MUT), a="c"), wrap=False, check=False)
gx = (dxs[0] + DD + dxs[1]) / 2
text(s, gx - 0.6, dy + DD / 2 - 0.5, 1.2, 0.2, P("초급속", S("semi", 8.5, INK), a="c"), wrap=False, check=False)
line(s, gx - 0.45, dy + DD / 2 - 0.18, gx + 0.45, dy + DD / 2 - 0.18, INK, 0.75, tail="triangle")
text(s, gx - 0.65, dy + DD / 2 - 0.1, 1.3, 0.4, [P(f"{TYPES[2][3]/E_TOT*100:.0f} → {TYPES[2][4]/MKT[4]*100:.0f}%", S(MONOM, 8.5, INK), a="c"),
                                                 P(f"+{(TYPES[2][4]/MKT[4]-TYPES[2][3]/E_TOT)*100:.1f}%p", S("reg", 8, MUT), a="c")], check=False)
key(s, ML + pw7 / 2, dy + DD + 0.18, [(f"{t[0]} {t[1]}", TCOL[i], "sq") for i, t in enumerate(TYPES)], right=False,
    size=8)
# 오른쪽 위 — kWh당 요금
h1 = 2.3
top, bot = panel(s, cx(7), Y0, pw5, h1, fig="FIG 08", title="유형별 kWh당 평균 요금, 2025", unit="(원)",
                 src="주: 매출 ÷ 충전량. 회원·비회원 가중 평균")
cd = CategoryChartData()
cd.categories = [t[0] for t in TYPES]
cd.add_series("요금", [round(p) for p in PRICE])
CX2, CY2, CW2, CH2 = cx(7) + 0.2, top - 0.04, pw5 - 0.4 - 1.35, bot - top
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX2), E(CY2), E(CW2), E(CH2), cd).chart
chart_base(ch, 8.5, INK, plot_layout=(0.16, 0.02, 0.7, 0.96))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 460, 0
axis_style(ch.category_axis, INK, 8.5, line=MUT, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 50
sr = pl.series[0]
for i in range(3):
    fill_of(sr.points[i].format, TCOL[i])
labels(sr, '#,##0', 9, INK, pos=XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
text(s, cx(7) + pw5 - 1.5, top + 0.05, 1.3, 1.0, [P(f"+{(PRICE[2]/PRICE[1]-1)*100:.0f}%", S("bold", 20, INK, spc=-0.4)),
                                                  P("초급속 요금 프리미엄 (급속 대비)", S("reg", 8, MUT), ls=1.3)], check=False)
# 오른쪽 아래 — 운영 지표 표
top, bot = panel(s, cx(7), Y0 + h1 + 0.15, pw5, BH - h1 - 0.15, label="유형별 운영 지표, 2025")
tw = pw5 - 0.4
tb = Table(s, cx(7) + 0.2, top - 0.06, [0.9, 0.9, 0.85, 0.85, tw - 3.5], [0.4] + [0.36] * 4)
for c, h in enumerate(("유형", "충전기\n(만 기)", "충전량\n(GWh)", "매출\n(억 원)", "1기당 연 충전량\n(kWh)")):
    tb.cell(0, c, P(h, S("semi", 7.5, MUT), a="l" if c == 0 else "r", ls=1.1), anchor="b", mb=0.04)
for r, t in enumerate(TYPES, 1):
    tb.cell(r, 0, P(t[0], S("reg", 9, INK)), ml=0.2)
    tb.cell(r, 1, P(f"{t[2]/1e4:.1f}", S("reg", 9, INK), a="r"))
    tb.cell(r, 2, P(N0(t[3]), S("reg", 9, INK), a="r"))
    tb.cell(r, 3, P(N0(t[4]), S("reg", 9, INK), a="r"))
    tb.cell(r, 4, P(N0(KWH_PER[r - 1]), S("semi" if r == 3 else "reg", 9, INK), a="r"))
    tb.hline(r, BRD, 0.5)
tb.cell(4, 0, P("합계", S("semi", 9, INK)))
tb.cell(4, 1, P(f"{CH_TOT/1e4:.1f}", S("semi", 9, INK), a="r"))
tb.cell(4, 2, P(N0(E_TOT), S("semi", 9, INK), a="r"))
tb.cell(4, 3, P(N0(MKT[4]), S("semi", 9, INK), a="r"))
tb.cell(4, 4, P(N0(E_TOT * 1e6 / CH_TOT), S("semi", 9, INK), a="r"))
tb.hline(0, INK, 0.75)
tb.hline(3, INK, 0.75)
tb.finalize()
for r in range(1, 4):
    x, y, w, h = tb.cell_xy(r, 0)
    chip(s, x + 0.06, y + h / 2 - 0.045, TCOL[r - 1], 0.09)
text(s, cx(7) + 0.2, top - 0.06 + 0.4 + 4 * 0.36 + 0.1, tw, 0.3,
     P(f"초급속 1기는 완속 {KWH_PER[2]/KWH_PER[0]:.1f}기만큼 충전한다.", S("reg", 8.5, MUT)), check=False)

# ════════════════════════════════════════════════════════════════════
# 09 그리드 카토그램(쇼피스) + 순위 막대
# ════════════════════════════════════════════════════════════════════
s = body(f"급속충전기 1기가 맡는 전기차는 {RMAX} {RATIO[RMAX]:.1f}대, 서울 {RATIO['서울']:.1f}대로 {RMIN}({RATIO[RMIN]:.1f}대)의 두 배가 넘는다",
         ch=1, filt=[("기준", "2025년 말"), ("범위", "17개 시도"), ("단위", "대")],
         notes="[DI 02 본문 — 그리드 카토그램] 지도 대신 같은 크기 정사각 타일 17개(시그니처 유닛 타일)로 시도를 배치해 면적 왜곡을 없앱니다. 타일 색 = 5단 블루 명도 구간, 짙은 3단은 흰 글씨, 숫자는 크게·단위는 작게. 값을 바꾸면 타일 색 구간과 오른쪽 네이티브 막대의 점 색을 같은 규칙으로 다시 칠하세요.")
open_fig(s, ML, Y0 - 0.02, "FIG 09", "시도별 급속충전기 1기당 전기차, 2025", "(대)", w=6.5)
T, G = 0.8, 0.07
gx0, gy0 = ML, Y0 + 0.5
for nm, c, r, ev, fast, u in REG:
    v = RATIO[nm]
    b = binof(v)
    tx, ty = gx0 + c * (T + G), gy0 + r * (T + G)
    box(s, tx, ty, T, T, fill=SEQ[b])
    tc = WHT if b >= 2 else INK
    text(s, tx + 0.08, ty + 0.06, T - 0.1, 0.22, P(nm, S("semi", 9.5, tc)), wrap=False, check=False)
    text(s, tx + 0.08, ty + T - 0.38, T - 0.1, 0.34, P([(f"{v:.1f}", S("bold", 15, tc, spc=-0.4)), ("대", S("reg", 7.5, tc))]),
         wrap=False, check=False)
lgx = gx0 + 4 * (T + G) + 0.45
lgw = cx(7) - 0.35 - lgx
text(s, lgx, gy0, lgw, 0.18, P("구간", T_LBL), wrap=False, check=False)
cnt = [sum(binof(v) == b for v in RATIO.values()) for b in range(5)]
for b in range(4, -1, -1):
    yy = gy0 + 0.26 + (4 - b) * 0.3
    box(s, lgx, yy, 0.22, 0.22, fill=SEQ[b])
    text(s, lgx + 0.32, yy + 0.02, 1.2, 0.2, P(BIN_LBL[b], S("reg", 8.5, INK)), wrap=False, check=False)
    text(s, lgx + lgw - 0.75, yy + 0.02, 0.75, 0.2, P(f"{cnt[b]}곳", S(MONO, 8, MUT), a="r"), wrap=False, check=False)
ay = gy0 + 0.26 + 5 * 0.3 + 0.18
line(s, lgx, ay, lgx + lgw, ay, INK, 0.75)
text(s, lgx, ay + 0.12, lgw, 0.2, P("전국", S(MONOM, 7.5, MUT, spc=1.0)), wrap=False, check=False)
text(s, lgx - 0.04, ay + 0.3, lgw, 0.85, P([(f"{NAT_RATIO:.1f}", S("bold", 44, INK, spc=-1.5)), ("대", S("semi", 14, INK))]), check=False)
text(s, lgx, ay + 1.15, lgw, 1.3, [
    P(f"최고 {RMAX} {RATIO[RMAX]:.1f} · 최저 {RMIN} {RATIO[RMIN]:.1f}", S("semi", 8.5, INK), ls=1.35, sa=4),
    P(f"수도권 3개 시도와 {RMAX}이 16대를 넘고, 남서부·강원·제주는 10대 미만이다.", S("reg", 8.5, MUT), ls=1.4)], check=False)
open_src(s, "주: 전기차 = 누적 등록 대수, 급속충전기 = 50kW 이상(초급속 포함). 타일 배치는 실제 위치를 단순화\n출처: 윤슬 충전 인프라 DB(YS-CID)",
         y=6.52, w=span(7))
top, bot = panel(s, cx(7), Y0, pw5, BH, fig="FIG 10", title="시도별 순위", unit="(대, 높은 순)",
                 src="출처: 윤슬 충전 인프라 DB(YS-CID)")
order = sorted(RATIO, key=RATIO.get, reverse=True)
cd = CategoryChartData()
cd.categories = order
cd.add_series("급속 1기당 전기차", [round(RATIO[n], 1) for n in order])
CX2, CY2, CW2, CH2 = cx(7) + 0.2, top + 0.12, pw5 - 0.4, bot - top - 0.12
PL2 = (0.12, 0.0, 0.76, 1.0)
VM2 = 24
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX2), E(CY2), E(CW2), E(CH2), cd).chart
chart_base(ch, 8.5, INK, plot_layout=PL2)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VM2, 0
axis_style(ch.category_axis, INK, 8.5, line=MUT, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 45
sr = pl.series[0]
for i, n in enumerate(order):
    fill_of(sr.points[i].format, SEQ[binof(RATIO[n])])
labels(sr, "0.0", 8, INK, f="med", pos=XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
_, _, vx, (BX, BY, BW, BHh) = bar_geom(CX2, CY2, CW2, CH2, PL2, 17, 45, VM2, horizontal=True)
xn = vx(NAT_RATIO)
line(s, xn, BY - 0.12, xn, BY + BHh, INK, 0.75, dash="dash")
text(s, xn + 0.05, BY - 0.15, 1.2, 0.18, P(f"전국 {NAT_RATIO:.1f}", S("semi", 8, INK)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 10 버블(산점도) + 사분면 표
# ════════════════════════════════════════════════════════════════════
lo_n = sorted([n for n in LOOSE if DENS[n] > 114], key=lambda n: -DENS[n])
hi = lo_n + [RMAX, "서울"]
s = body(f"전기차 대비 급속충전기가 많은 지역일수록 가동률이 낮다 — {'·'.join(lo_n)}는 1,000대당 {int(min(DENS[n] for n in lo_n))}기 이상이지만 가동률은 {min(RU[n] for n in lo_n)}~{max(RU[n] for n in lo_n)}%다",
         ch=1, filt=[("기준", "2025년"), ("범위", "17개 시도"), ("버블", "전기차 대수")],
         notes="[DI 02 본문 — 버블 산점도 8열 + 사분면 표 4열] 네이티브 버블 차트(데이터 편집에서 X·Y·크기). 단일 계열이므로 제목이 지목한 점만 블루, 나머지는 #C7D2E8. 점 라벨은 점별 사용자 지정 라벨이며, 전국 평균 기준선 2개와 사분면 이름은 도형입니다.")
top, bot = panel(s, ML, Y0, pw8, BH, fig="FIG 11", title="급속충전기 밀도와 가동률, 시도별 2025", unit="(기, %)",
                 src=f"주: 버블 면적 = 전기차 누적 등록 대수. 기준선은 전국 값(밀도 {NAT_DENS:.1f}기, 가동률 {UTIL25:.1f}%). 상관계수 r = {CORR:.2f}\n출처: 윤슬 충전 인프라 DB(YS-CID), 윤슬 충전 세션 로그")
cd = BubbleChartData()
bs = cd.add_series("시도")
for r in REG:
    bs.add_data_point(round(DENS[r[0]], 1), r[5], r[3])
CX, CY, CWd, CH = ML + 0.2, top, pw8 - 0.4, bot - top - 0.05
PL = (0.075, 0.03, 0.9, 0.82)
XM, YM = 140, 30
ch = s.shapes.add_chart(XL_CHART_TYPE.BUBBLE, E(CX), E(CY), E(CWd), E(CH), cd).chart
chart_base(ch, 8, MUT, plot_layout=PL)
pl = ch.plots[0]
pl.bubble_scale = 60
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, MUT, 8, line=MUT, lw=0.75)
axis_style(ya, MUT, 8)
xa.minimum_scale, xa.maximum_scale, xa.major_unit = 0, XM, 20
ya.minimum_scale, ya.maximum_scale, ya.major_unit = 0, YM, 10
gridlines(ya)
sr = pl.series[0]
fill_of(sr.format, DEEM, line=WHT, lw=0.75)
POS = {"부산": "l", "서울": "t", "인천": "b", "경기": "r", "대구": "t", "광주": "b", "대전": "t", "울산": "b",
       "경남": "b", "충남": "t", "충북": "t", "전북": "b", "경북": "l", "세종": "t", "강원": "t", "전남": "r", "제주": "b"}
LP = {"l": XL_LABEL_POSITION.LEFT, "r": XL_LABEL_POSITION.RIGHT, "t": XL_LABEL_POSITION.ABOVE, "b": XL_LABEL_POSITION.BELOW}
for i, r in enumerate(REG):
    pt = sr.points[i]
    on = r[0] in hi
    fill_of(pt.format, BLUE if on else DEEM, line=WHT, lw=0.75)
    dl = pt.data_label
    tf = dl.text_frame
    tf.text = r[0]
    run = tf.paragraphs[0].runs[0]
    run.font.size = Pt(8)
    run.font.bold = False
    run.font.name = FACE["semi" if on else "reg"][0]
    run.font.color.rgb = rgb(INK if on else MUT)
    dl.position = LP[POS[r[0]]]
chart_fonts(ch)
X0p, Y0p, W0p, H0p = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
bxp = lambda v: X0p + W0p * v / XM
byp = lambda v: Y0p + H0p * (1 - v / YM)
line(s, bxp(NAT_DENS), Y0p, bxp(NAT_DENS), Y0p + H0p, INK, 0.75, dash="dash")
line(s, X0p, byp(UTIL25), X0p + W0p, byp(UTIL25), INK, 0.75, dash="dash")
text(s, bxp(NAT_DENS) + 0.05, Y0p + 0.0, 1.6, 0.18, P(f"전국 밀도 {NAT_DENS:.1f}기", S("semi", 7.5, INK)), wrap=False, check=False)
text(s, X0p + W0p - 1.6, byp(UTIL25) - 0.2, 1.6, 0.18, P(f"전국 가동률 {UTIL25:.1f}%", S("semi", 7.5, INK), a="r"), wrap=False, check=False)
text(s, X0p + 0.08, Y0p + 0.02, 2.4, 0.2, P("충전기 부족 · 높은 가동률", S(MONOM, 7.5, MUT, spc=0.3)), wrap=False, check=False)
text(s, X0p + W0p - 2.5, Y0p + H0p - 0.26, 2.42, 0.2, P("충전기 여유 · 낮은 가동률", S(MONOM, 7.5, MUT, spc=0.3), a="r"), wrap=False, check=False)
text(s, X0p, Y0p + H0p + 0.24, W0p, 0.2, P("전기차 1,000대당 급속충전기 (기)  →", S("semi", 8, INK), a="r"), wrap=False, check=False)
text(s, X0p - 0.42 - 1.4 + 0.1, Y0p + H0p / 2 - 0.1, 2.8, 0.2, P("급속충전기 가동률 (%)  →", S("semi", 8, INK), a="c"),
     wrap=False, check=False, rot=270)
top, bot = panel(s, rx, Y0, rw4, BH, label="두 그룹", title=f"{len(TIGHT)}개 시도 대 {len(LOOSE)}개 시도", unit="(%)")
tb = Table(s, rx + 0.2, top, [1.55, 1.0, rw4 - 0.4 - 2.55], [0.42, 0.56, 0.56])
for c, h in enumerate(("구분", "전기차 비중", "급속 비중")):
    tb.cell(0, c, P(h, S("semi", 7.5, MUT), a="l" if c == 0 else "r"), anchor="b", mb=0.04)
tb.cell(1, 0, [P("부족·고가동", S("semi", 9, INK)), P(f"{len(TIGHT)}개 시도", S("reg", 7.5, MUT))])
tb.cell(1, 1, P(f"{TIGHT_EV:.1f}", S("semi", 11, INK), a="r"))
tb.cell(1, 2, P(f"{TIGHT_FAST:.1f}", S("semi", 11, BLUE), a="r"))
tb.cell(2, 0, [P("여유·저가동", S("semi", 9, INK)), P(f"{len(LOOSE)}개 시도", S("reg", 7.5, MUT))])
tb.cell(2, 1, P(f"{100-TIGHT_EV:.1f}", S("reg", 11, INK), a="r"))
tb.cell(2, 2, P(f"{100-TIGHT_FAST:.1f}", S("reg", 11, INK), a="r"))
for r in (1, 2):
    tb.hline(r, BRD, 0.5)
tb.hline(0, INK, 0.75)
tb.finalize()
yy = top + 1.54 + 0.25
text(s, rx + 0.2, yy, rw4 - 0.4, 2.6, [
    P("부족·고가동 그룹", S("semi", 9, INK), sa=2),
    P("·".join(sorted(TIGHT, key=lambda n: DENS[n])), S("reg", 8.5, MUT), ls=1.35, sa=8),
    P("여유·저가동 그룹", S("semi", 9, INK), sa=2),
    P("·".join(sorted(LOOSE, key=lambda n: DENS[n])), S("reg", 8.5, MUT), ls=1.35, sa=8),
    P("시사점", S("semi", 9, INK), sa=2),
    P(f"전기차의 {TIGHT_EV:.0f}%가 몰린 {len(TIGHT)}개 시도에 급속충전기는 {TIGHT_FAST:.0f}%다. 신규 설치를 이 그룹에 우선 배정해야 가동률 격차가 줄어든다.", S("reg", 8.5, MUT), ls=1.4)])

# ════════════════════════════════════════════════════════════════════
# 11 스몰 멀티플 (권역 6개, 공유 축)
# ════════════════════════════════════════════════════════════════════
k1, k2 = KW_FAST[0], KW_FAST[1]
s = body(f"2025년 급속 충전량은 여섯 권역 모두 늘었고, {k1}(+{KW_G[k1]*100:.0f}%)과 {k2}(+{KW_G[k2]*100:.0f}%)이 가장 빨랐다",
         ch=1, filt=[("기간", "2024.01–2025.12"), ("대상", "급속·초급속"), ("지수", "2024 월평균 = 100")],
         notes="[DI 02 본문 — 스몰 멀티플 3×2] 같은 축 범위를 공유하는 네이티브 라인 차트 6개. 2024년은 #C7D2E8, 2025년은 블루 2pt로 겹쳐 그려 계절성을 걸러 냅니다. 패널 머리의 연간 충전량과 증감률은 텍스트 상자이므로 데이터를 바꾸면 함께 고치세요. 100 기준선은 도형입니다.")
top, bot = panel(s, ML, Y0, CW, BH, fig="FIG 12", title="권역별 월 급속 충전량 지수, 2024–2025", unit="(2024년 월평균 = 100)",
                 src=f"주: 권역 충전량 = 시도별 급속충전기 수 × 가동률 비중으로 급속·초급속 충전량 {N0(FE25)} GWh를 배분\n출처: 윤슬 충전 세션 로그")
key(s, CR - 0.2, Y0 + 0.4, [("2024", DEEM, "line"), ("2025", BLUE, "line"), ("100 기준선", MUT, "dash")], right=True)
allv = [v for k in KW_IDX for ser_ in KW_IDX[k] for v in ser_]
YMIN, YMAX = math.floor(min(allv) / 10) * 10 - 10, math.ceil(max(allv) / 10) * 10 + 10
gw = (CW - 0.4) / 3
gh = (bot - top) / 2
for i, (k, mem) in enumerate(KW):
    c, r = i % 3, i // 3
    x, y = ML + 0.2 + c * gw, top + r * gh
    if c:
        line(s, x, y + 0.05, x, y + gh - 0.1, BRD, 0.5)
    if r:
        line(s, x + (0.15 if c else 0), y - 0.02, x + gw - (0.15 if c < 2 else 0), y - 0.02, BRD, 0.5)
    ix = x + (0.2 if c else 0)
    iw = gw - (0.4 if c else 0.2)
    text(s, ix, y + 0.06, 2, 0.24, P(k, S("semi", 10.5, INK)), wrap=False, check=False)
    text(s, ix, y + 0.3, iw, 0.18, P("·".join(mem), S("reg", 7.5, MUT)), wrap=False, check=False)
    text(s, ix + iw - 2.2, y + 0.06, 2.2, 0.24, P([(f"{N0(KW_E25[k])} GWh   ", S(MONOM, 8.5, INK)), delta_run(KW_G[k] * 100, 0, "%", 9)], a="r"),
         wrap=False, check=False)
    cd = CategoryChartData()
    cd.categories = ["1월", "", "", "4월", "", "", "7월", "", "", "10월", "", "12월"]
    cd.add_series("2024", [round(v, 1) for v in KW_IDX[k][0]])
    cd.add_series("2025", [round(v, 1) for v in KW_IDX[k][1]])
    mx, my, mw, mh = ix - 0.05, y + 0.52, iw + 0.05, gh - 0.62
    MPL = (0.07, 0.04, 0.9, 0.78)
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(mx), E(my), E(mw), E(mh), cd).chart
    chart_base(ch, 7.5, MUT, plot_layout=MPL)
    va = ch.value_axis
    axis_style(va, FNT if c else MUT, 7)
    va.minimum_scale, va.maximum_scale, va.major_unit = YMIN, YMAX, (YMAX - YMIN) / 2
    axis_style(ch.category_axis, MUT, 7, line=MUT, lw=0.5)
    for j, (col, w) in enumerate(((DEEM, 1.5), (BLUE, 2.0))):
        sr = ch.plots[0].series[j]
        sr.smooth = False
        sr.format.line.color.rgb, sr.format.line.width = rgb(col), Pt(w)
        sr.marker.style = XL_MARKER_STYLE.NONE
    lp = ch.plots[0].series[1].points[11]
    lp.marker.style, lp.marker.size = XL_MARKER_STYLE.CIRCLE, 5
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(BLUE)
    lp.marker.format.line.color.rgb = rgb(WHT)
    cross_between(ch)
    chart_fonts(ch)
    PX0, PY0, PW0, PH0 = mx + MPL[0] * mw, my + MPL[1] * mh, MPL[2] * mw, MPL[3] * mh
    yr = PY0 + PH0 * (1 - (100 - YMIN) / (YMAX - YMIN))
    line(s, PX0, yr, PX0 + PW0, yr, MUT, 0.5, dash="dash")

# ════════════════════════════════════════════════════════════════════
# 12 다크 히트맵 (네이티브 표, 어두운 장)
# ════════════════════════════════════════════════════════════════════
pv, pd, ph = HPEAK
s = body(f"급속충전기는 주말 오후에 가장 붐비고({DAYS[pd]} {HBIN[ph]}–{int(HBIN[ph])+2}시 {pv}%), 평일 새벽(02–06시)에는 {max(HEAT[d][h] for d in range(5) for h in (1, 2))}%까지 비어 있다",
         ch=1, filt=[("기간", "2025년"), ("대상", "급속·초급속"), ("단위", "%")], layout="DI 05 본문 · 다크",
         notes="[DI 05 본문 · 다크 — 히트맵] 덱의 리듬을 끊는 어두운 장. 히트맵은 네이티브 표 하나(셀 채움 = 어두운 바탕용 5단 블루, 셀 사이 2pt 바탕색 경계 = 유닛 타일). 값을 바꾸면 셀 채움을 범례 구간대로 다시 칠하고 행·열 평균을 다시 계산하세요. 최고 단계(밝은 블루)만 잉크 글씨.")
open_fig(s, ML, Y0 - 0.02, "FIG 13", "요일·시간대별 급속충전기 가동률, 2025년 평균", "(%)", dark=True)
HB = [0, 10, 18, 26, 34]


def hb(v):
    return sum(v >= e for e in HB[1:])


cw_ = [0.62] + [0.715] * 12 + [0.78]
rh_ = [0.32] + [0.5] * 7 + [0.4]
tbx = ML
tb = Table(s, tbx, Y0 + 0.5, cw_, rh_)
tb.cell(0, 0, P("", T_LBL))
for h, lab in enumerate(HBIN):
    tb.cell(0, h + 1, P(lab + "시", S(MONOM, 7.5, DMUT), a="c"), anchor="b", mb=0.05)
tb.cell(0, 13, P("평균", S("semi", 7.5, DMUT), a="c"), anchor="b", mb=0.05)
for d, row in enumerate(HEAT, 1):
    tb.cell(d, 0, P(DAYS[d - 1], S("semi", 10, WHT), a="c"))
    for h, v in enumerate(row, 1):
        b = hb(v)
        tcol = INK if b == 4 else (WHT if b >= 2 else DMUT)
        tb.cell(d, h, P(str(v), S("bold" if b >= 3 else "reg", 9.5 if b >= 3 else 8.5, tcol), a="c"))
        tb.fill(d, h, HSEQ[b])
        for side in "LRTB":
            tb.border(d, h, side, INK, 2.0)
    tb.cell(d, 13, P(f"{sum(row)/12:.1f}", S(MONO, 8.5, WHT), a="c"))
tb.cell(8, 0, P("평균", S("semi", 7.5, DMUT), a="c"))
for h in range(12):
    tb.cell(8, h + 1, P(f"{sum(HEAT[d][h] for d in range(7))/7:.1f}", S(MONO, 7.5, DMUT), a="c"))
tb.cell(8, 13, P(f"{UTIL25:.1f}", S("bold", 10, BLUE_LT), a="c"))
tb.hline(7, DLINE, 0.75)
tb.finalize()
key(s, tbx + sum(cw_), Y0 + 0.2, [(lab, HSEQ[b], "sq") for b, lab in enumerate(("10 미만", "10–17", "18–25", "26–33", "34 이상 (%)"))],
    right=True, color=DMUT, gap=0.2)
open_src(s, "주: 시간대는 시작 시각 기준 2시간 구간(예: 14시 = 14:00–15:59). 오른쪽 열·아래 행은 단순 평균\n출처: 윤슬 충전 세션 로그(2025.01.01–12.31)",
         y=6.52, dark=True)
tx = ML + sum(cw_) + 0.4
tw3 = CR - tx
yy = Y0 + 0.5
for head, num, unit, desc in ((f"피크 · {DAYS[pd]} {HBIN[ph]}시", f"{pv}", "%", "주말 낮에 대기 차량이 생기기 시작한다."),
                              ("주말 평균", f"{WKE:.1f}", "%", f"평일({WKD:.1f}%)보다 {WKE-WKD:.1f}%p 높다."),
                              ("평일 최고 · 금 18시", f"{HEAT[4][9]}", "%", "퇴근 시간대가 평일 정점.")):
    text(s, tx, yy, tw3, 0.2, P(head, S(MONOM, 7.5, DEEM, spc=0.6)), check=False)
    text(s, tx - 0.03, yy + 0.2, tw3, 0.62, P([(num, S("bold", 34, WHT, spc=-1.2)), (unit, S("semi", 14, WHT))]), check=False)
    text(s, tx, yy + 0.84, tw3, 0.4, P(desc, S("reg", 8.5, DMUT), ls=1.35))
    yy += 1.45
    line(s, tx, yy - 0.18, CR, yy - 0.18, DLINE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 13 이탈 퍼널 (도형) + 범주별 고장 조우율 (네이티브 막대)
# ════════════════════════════════════════════════════════════════════
s = body(f"급속 충전 시도 100번 중 {FAIL:.0f}번은 실패한다 — 가장 큰 원인은 빈 충전기 부족({DROP[0]}%)과 고장({DROP[1]}%)이다",
         ch=1, filt=[("기간", "2025.09"), ("표본", f"시도 {N0(ATT)}건"), ("단위", "시도 = 100")],
         notes="[DI 02 본문 — 이탈 퍼널 8열 + 범주 막대 4열] 퍼널 막대는 도형입니다: 블루 막대 폭 = 남은 비율, 오른쪽 옅은 빨강 구간 = 그 단계에서 빠진 비율(하락 색 #DC2626 틴트). 이탈 합계가 최종 실패율과 같아야 합니다. 오른쪽 막대는 네이티브 차트, 점 색은 범주 고정 색.")
top, bot = panel(s, ML, Y0, pw8, BH, fig="FIG 14", title="급속 충전 시도의 단계별 성공률, 2025년 9월", unit="(시도 = 100)",
                 src=f"주: 운전자 패널 1,520명이 30일간 기록한 급속 충전 시도 {N0(ATT)}건. 단계별 이탈은 시도 전체 대비 %p\n출처: 윤슬 운전자 패널 조사(2025.09.01–09.30)")
lx0 = ML + 0.2
bx0 = ML + 2.35
bmax = 4.3
vx0 = ML + pw8 - 0.2 - 0.95
text(s, lx0, top - 0.04, 2, 0.18, P("단계", T_LBL), wrap=False, check=False)
text(s, bx0, top - 0.04, 2, 0.18, P("남은 비율  ·  이탈", T_LBL), wrap=False, check=False)
text(s, vx0, top - 0.04, 0.95, 0.18, P("성공률", T_LBL, a="r"), wrap=False, check=False)
line(s, lx0, top + 0.2, ML + pw8 - 0.2, top + 0.2, INK, 0.75)
rh = 0.62
prev = None
for i, (nm, desc, v) in enumerate(FUN):
    y = top + 0.3 + i * rh
    last = i == len(FUN) - 1
    text(s, lx0, y + 0.08, 2.1, 0.22, P(nm, S("semi", 10, INK)), wrap=False, check=False)
    text(s, lx0, y + 0.32, 2.1, 0.2, P(f"{desc} · {N0(ATT*v/100)}건", S("reg", 7.5, MUT)), wrap=False, check=False)
    bwv = bmax * v / 100
    box(s, bx0, y + 0.13, bwv, 0.34, fill=BLUE if last else mix(BLUE, 0.75))
    if i:
        dv = DROP[i - 1]
        box(s, bx0 + bwv, y + 0.13, bmax * dv / 100, 0.34, fill=LOSS)
        text(s, bx0 + bwv + bmax * dv / 100 + 0.06, y + 0.2, 1.0, 0.2, P(f"−{dv}", S("semi", 9, DN)), wrap=False, check=False)
        line(s, bx0 + bmax * prev / 100, y + 0.13 - (rh - 0.34) - 0.0, bx0 + bmax * prev / 100, y + 0.13, FNT, 0.5, dash="dash")
    text(s, vx0, y + 0.1, 0.95, 0.4, P(f"{v:.1f}", S("bold", 16, BLUE if last else INK, spc=-0.3), a="r"), check=False)
    prev = v
    if not last:
        line(s, lx0, y + rh - 0.02, ML + pw8 - 0.2, y + rh - 0.02, BRD, 0.5)
fy = top + 0.3 + 5 * rh + 0.12
line(s, lx0, fy, ML + pw8 - 0.2, fy, INK, 0.75)
text(s, lx0, fy + 0.1, pw8 - 0.4, 0.24, P([("실패 ", S("semi", 9.5, INK)), (f"{FAIL}", S("bold", 11, DN)),
                                           ("  =  대기·점유 " + f"{DROP[0]}" + "  +  고장 " + f"{DROP[1]}" + "  +  인증·결제 " + f"{DROP[2]}" + "  +  충전 중단 " + f"{DROP[3]}", S("reg", 9.5, INK))]),
     wrap=False, check=False)
top, bot = panel(s, rx, Y0, rw4, BH, fig="FIG 15", title="사업자 범주별 고장 조우율", unit="(시도 대비 %)",
                 src="주: 고장 조우율 = 고장·통신 오류로 충전을 시작하지 못한 시도 비율\n출처: 윤슬 운전자 패널 조사(2025.09)")
cd = CategoryChartData()
cd.categories = CN
cd.add_series("고장 조우율", [FAILC[n][0] for n in CN])
CX2, CY2, CW2, CH2 = rx + 0.2, top + 0.15, rw4 - 0.4, 2.2
PL2 = (0.28, 0.02, 0.6, 0.96)
VM2 = 15
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX2), E(CY2), E(CW2), E(CH2), cd).chart
chart_base(ch, 8.5, INK, plot_layout=PL2)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VM2, 0
axis_style(ch.category_axis, INK, 8.5, line=MUT, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 50
sr = pl.series[0]
for i, n in enumerate(CN):
    fill_of(sr.points[i].format, CCOL[n])
labels(sr, '0.0', 9, INK, pos=XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
_, _, vx, (BX, BY, BW, BHh) = bar_geom(CX2, CY2, CW2, CH2, PL2, 4, 50, VM2, horizontal=True)
line(s, vx(DROP[1]), BY - 0.12, vx(DROP[1]), BY + BHh, INK, 0.75, dash="dash")
text(s, vx(DROP[1]) + 0.05, BY - 0.16, 1.2, 0.18, P(f"전체 {DROP[1]}", S("semi", 8, INK)), wrap=False, check=False)
ny = CY2 + CH2 + 0.25
line(s, rx + 0.2, ny, rx + rw4 - 0.2, ny, BRD, 0.5)
text(s, rx + 0.2, ny + 0.12, rw4 - 0.4, 1.4, [
    P([(f"{FAILC['공공·지자체'][0]}%", S("bold", 18, INK, spc=-0.3)), (f"  공공·지자체 — 전체의 {FAILC['공공·지자체'][0]/DROP[1]:.1f}배", S("semi", 9, INK))], sa=6),
    P("시도 비중: " + " · ".join(f"{n} {FAILC[n][1]}%" for n in CN), S("reg", 8, MUT), ls=1.4)], check=False)

# ════════════════════════════════════════════════════════════════════
# 14 범프 차트 (순위 변화)
# ════════════════════════════════════════════════════════════════════
up1 = max(OPS, key=lambda o: RANK[o[0]][0] - RANK[o[0]][4])
s = body(f"볼타로는 4년 만에 급속충전기 수 {RANK['볼타로'][0]}위에서 1위로, 라온모터스는 {RANK['라온모터스'][0]}위에서 {RANK['라온모터스'][4]}위로 올랐고, 공공통합망은 1위에서 {RANK['공공통합망'][4]}위로 내려왔다",
         ch=2, filt=[("기간", "2021–2025"), ("대상", "급속충전기 상위 8개사"), ("기준", "연말 운영 대수")],
         notes="[DI 02 본문 — 범프 차트] 선 색 = 사업자 범주(고정 색). 제목이 말하는 사업자만 3pt 선 + 채운 점, 나머지는 1.25pt 반투명 선 + 빈 점. 선은 자유형 도형이므로 순위가 바뀌면 꼭짓점을 옮기세요(세로 간격 0.5in = 1순위). 오른쪽 열은 2025년 대수와 4년간 순위 변동.")
open_fig(s, ML, Y0 - 0.02, "FIG 16", "급속충전기 운영 대수 순위, 2021–2025", "(위)")
catkey(s, CR, Y0 + 0.18)
open_src(s, "주: 각 연도 12월 31일 운영 중인 급속충전기(50kW 이상) 기준. 순위 변동은 2021→2025\n출처: 사업자 공시 집계, 윤슬 충전 인프라 DB(YS-CID)", y=6.52)
top = Y0 + 0.62
lcw, rcw = 2.0, 3.0
bx_0 = ML + lcw + 0.3
bx_1 = CR - rcw - 0.3
yr_x = [bx_0 + (bx_1 - bx_0) * i / 4 for i in range(5)]
ry0, rstep = top + 0.42, 0.5
ryp = lambda r: ry0 + (r - 1) * rstep
for i in range(5):
    text(s, yr_x[i] - 0.4, top - 0.02, 0.8, 0.18, P(YRS[i], S(MONOM, 8, INK), a="c"), wrap=False, check=False)
    line(s, yr_x[i], top + 0.2, yr_x[i], ryp(8) + 0.2, BRD, 0.5)
text(s, bx_1 + 0.25 + 1.0, top - 0.02, 2.0, 0.18, P("2025 대수 · 4년 순위 변동", T_LBL, a="r"), wrap=False, check=False)
HL = {"볼타로", "라온모터스", "공공통합망"}
for o in sorted(OPS, key=lambda o: o[0] in HL):
    nm, cat = o[0], o[1]
    c = CCOL[cat]
    on = nm in HL
    pts = [(yr_x[i], ryp(RANK[nm][i])) for i in range(5)]
    poly(s, pts, c, 5.0 if on else 1.75, alpha=None if on else 0.45)
    for (x, y) in pts:
        d = 0.22 if on else 0.12
        box(s, x - d / 2, y - d / 2, d, d, fill=c if on else WHT, line=c, lw=1.25, shape="oval")
for o in OPS:
    nm = o[0]
    on = nm in HL
    r0, r4 = RANK[nm][0], RANK[nm][4]
    text(s, ML, ryp(r0) - 0.11, lcw, 0.22, P([(nm + "   ", S("semi" if on else "reg", 10 if on else 9, INK if on else MUT)), (str(r0), S(MONOM, 9, INK))], a="r"),
         wrap=False, check=False)
    rx_ = bx_1 + 0.25
    text(s, rx_, ryp(r4) - 0.1, 0.3, 0.2, P(str(r4), S(MONOM, 9, INK)), wrap=False, check=False)
    text(s, rx_ + 0.3, ryp(r4) - 0.11, 1.4, 0.22, P(nm, S("semi" if on else "reg", 10 if on else 9, INK if on else MUT)), wrap=False, check=False)
    text(s, rx_ + 1.55, ryp(r4) - 0.1, 0.8, 0.2, P(f"{N0(o[2][4])}기", S(MONO, 8.5, MUT), a="r"), wrap=False, check=False)
    dr = r0 - r4
    text(s, rx_ + 2.4, ryp(r4) - 0.1, 0.6, 0.2, P([delta_run(dr, 0, "", 8.5)], a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 15 리그 테이블 (네이티브 표 + 점유율 막대)
# ════════════════════════════════════════════════════════════════════
t2 = LEAGUE[0][2][4] / FAST25 * 100 + LEAGUE[1][2][4] / FAST25 * 100
s = body(f"상위 8개 사업자가 급속충전기의 {TOP8/FAST25*100:.1f}%를 운영하며, 1위 {LEAGUE[0][0]}({LEAGUE[0][2][4]/FAST25*100:.1f}%)와 2위 {LEAGUE[1][0]}({LEAGUE[1][2][4]/FAST25*100:.1f}%)가 {t2:.0f}%를 넘게 쥐고 있다",
         ch=2, filt=[("기준", "2025년 말"), ("대상", "급속·초급속"), ("단위", "기, %")],
         notes="[DI 02 본문 — 리그 테이블] 네이티브 표. 범주 칩·점유율 막대는 셀 위에 얹은 도형(막대 폭 = 점유율 × 0.1in/%p). 증감은 상승 #16A34A ▲ / 하락 #DC2626 ▼로만 표시합니다. 기타·합계 행 위에 잉크 룰을 두고, 합계는 다른 장(p.8·p.10)의 총량과 일치해야 합니다.")
top, bot = panel(s, ML, Y0, CW, BH, fig="TABLE 01", title="급속충전기 상위 8개 사업자 현황, 2025", unit="(기, %)",
                 src="주: 순위 변동은 2024→2025. 증감률은 운영 대수 기준. 가동률은 연평균\n출처: 사업자 공시 집계, 윤슬 충전 인프라 DB(YS-CID), 윤슬 충전 세션 로그")
lc = [0.55, 0.7, 1.9, 1.75, 1.25, 2.55, 1.05, 0.95, CW - 0.4 - 10.7]
lr = [0.42] + [0.355] * 8 + [0.355, 0.38]
tb = Table(s, ML + 0.2, top - 0.08, lc, lr)
heads = [("순위", "l"), ("변동", "c"), ("사업자", "l"), ("범주", "l"), ("급속충전기\n(기)", "r"), ("점유율", "l"),
         ("증감률\nYoY", "r"), ("초급속\n비중", "r"), ("가동률\n(%)", "r")]
for c, (h, a) in enumerate(heads):
    tb.cell(0, c, P(h, S("semi", 8, MUT), a=a, ls=1.1), anchor="b", mb=0.05)
SHW = 0.1
for r, o in enumerate(LEAGUE, 1):
    nm, cat, cnt_, ult, ut = o
    r24, r25 = RANK[nm][3], RANK[nm][4]
    tb.cell(r, 0, P(str(r25), S(MONOM, 9.5, INK)))
    tb.cell(r, 1, P([delta_run(r24 - r25, 0, "", 8.5)], a="c"))
    tb.cell(r, 2, P(nm, S("semi", 10, INK)))
    tb.cell(r, 3, P(cat, S("reg", 9, MUT)), ml=0.24)
    tb.cell(r, 4, P(N0(cnt_[4]), S("reg", 9.5, INK), a="r"))
    tb.cell(r, 5, P(f"{cnt_[4]/FAST25*100:.1f}%", S("reg", 9, INK), a="r"))
    tb.cell(r, 6, P([delta_run((cnt_[4] / cnt_[3] - 1) * 100, 1, "%", 9, "reg")], a="r"))
    tb.cell(r, 7, P(f"{ult/cnt_[4]*100:.0f}%", S("reg", 9.5, INK), a="r"))
    tb.cell(r, 8, P(f"{ut:.1f}", S("reg", 9.5, INK), a="r"))
    tb.hline(r, BRD, 0.5)
tb.cell(9, 0, P("", T_LBL))
tb.cell(9, 1, P("", T_LBL))
tb.cell(9, 2, P("기타 사업자", S("reg", 9.5, MUT)))
tb.cell(9, 3, P("—", S("reg", 9, MUT)), ml=0.24)
tb.cell(9, 4, P(N0(OTH25), S("reg", 9.5, MUT), a="r"))
tb.cell(9, 5, P(f"{OTH25/FAST25*100:.1f}%", S("reg", 9, MUT), a="r"))
tb.cell(9, 6, P([delta_run((OTH25 / OTH24 - 1) * 100, 1, "%", 9, "reg")], a="r"))
tb.cell(9, 7, P(f"{OTH_ULTRA/OTH25*100:.0f}%", S("reg", 9.5, MUT), a="r"))
tb.cell(9, 8, P(f"{OTH_UTIL:.1f}", S("reg", 9.5, MUT), a="r"))
tb.cell(10, 0, P("", T_LBL))
tb.cell(10, 1, P("", T_LBL))
tb.cell(10, 2, P("합계", S("semi", 10, INK)))
tb.cell(10, 3, P("", T_LBL))
tb.cell(10, 4, P(N0(FAST25), S("semi", 9.5, INK), a="r"))
tb.cell(10, 5, P("100%", S("semi", 9, INK), a="r"))
tb.cell(10, 6, P([delta_run((FAST25 / FAST24 - 1) * 100, 1, "%", 9)], a="r"))
tb.cell(10, 7, P(f"{TYPES[2][2]/FAST25*100:.0f}%", S("semi", 9.5, INK), a="r"))
tb.cell(10, 8, P(f"{UTIL25:.1f}", S("semi", 9.5, INK), a="r"))
tb.hline(0, INK, 0.75)
tb.hline(8, INK, 0.75)
tb.hline(9, INK, 0.75)
tb.finalize()
for r, o in enumerate(LEAGUE, 1):
    x, y, w, h = tb.cell_xy(r, 3)
    chip(s, x + 0.07, y + h / 2 - 0.05, CCOL[o[1]], 0.1)
    x, y, w, h = tb.cell_xy(r, 5)
    box(s, x + 0.08, y + h / 2 - 0.06, SHW * o[2][4] / FAST25 * 100, 0.12, fill=CCOL[o[1]])

# ════════════════════════════════════════════════════════════════════
# 16 밸류체인 이익 풀 (폭 = 매출, 높이 = 이익률)
# ════════════════════════════════════════════════════════════════════
pi = 4
s = body(f"충전 운영은 산업 매출의 {VC[3][1]/VC_REV*100:.0f}%를 차지하지만 이익은 {VC_PROF[3]/VC_PT*100:.0f}%에 그치고, 매출 비중 {VC[pi][1]/VC_REV*100:.0f}%인 로밍·결제 플랫폼이 이익의 {VC_PROF[pi]/VC_PT*100:.0f}%를 가져간다",
         ch=2, filt=[("기준", "2025년"), ("범위", "국내 충전 산업"), ("단위", "억 원, %")],
         notes="[DI 02 본문 — 이익 풀(프로핏 풀) 차트] 열 폭 = 단계별 매출, 높이 = 영업이익률, 면적 = 이익. 도형으로 그렸으므로 수치를 바꾸면 폭(0.000677in/억 원)과 높이(0.125in/%p)를 다시 계산하세요. 단일 강조 규칙: 결론이 걸린 단계 1개만 블루, 나머지 #C7D2E8. 위쪽 단계 흐름은 밸류체인 순서.")
open_fig(s, ML, Y0 - 0.02, "FIG 17", "밸류체인 단계별 매출과 영업이익률, 2025", "(억 원, %)")
open_src(s, f"주: 열 폭 = 매출, 높이 = 영업이익률, 면적 = 이익. 충전 운영 매출 = 충전 서비스 시장(p.5)\n출처: 사업자 공시·감사보고서 집계, 윤슬연구소 추정", y=6.52)
top = Y0 + 0.62
ax0 = ML + 0.75
ax1 = CR
gapc = 0.05
uw = (ax1 - ax0 - gapc * 4) / VC_REV
ybase = top + 2.85
ys_ = 0.105
for gv in (0, 10, 20):
    yy = ybase - gv * ys_
    line(s, ax0, yy, ax1, yy, INK if gv == 0 else BRD, 0.75 if gv == 0 else 0.5)
    text(s, ML, yy - 0.1, 0.65, 0.2, P(f"{gv}%", S(MONO, 7.5, MUT), a="r"), wrap=False, check=False)
xx = ax0
xs_ = []
for i, (nm, rv, m) in enumerate(VC):
    w = rv * uw
    hgt = m * ys_
    on = i == pi
    box(s, xx, ybase - hgt, w, hgt, fill=BLUE if on else DEEM)
    xs_.append((xx, w))
    lw_ = max(w, 1.15)
    lx_ = xx + w / 2 - lw_ / 2 if i < len(VC) - 1 else xx + w - lw_
    text(s, lx_, ybase - hgt - 0.44, lw_, 0.4, [P(f"{m:.1f}%", S("bold", 12, BLUE if on else INK), a="c" if i < 4 else "r"),
                                               P(f"이익 {VC_PROF[i]:,.0f}억", S(MONO, 7.5, MUT), a="c" if i < 4 else "r")], check=False)
    text(s, lx_, ybase + 0.08, lw_, 0.42, [P(nm, S("semi", 9, INK), a="c" if i < 4 else "r"),
                                         P(f"{rv:,}억 · {rv/VC_REV*100:.0f}%", S(MONO, 7.5, MUT), a="c" if i < 4 else "r")], check=False)
    xx += w + gapc
# 단계 흐름(밸류체인)
fy = top + 0.02
text(s, ax0 - 0.75, fy + 0.02, 0.7, 0.18, P("흐름", T_LBL, a="r"), wrap=False, check=False)
for i, (x_, w_) in enumerate(xs_):
    cxm = x_ + w_ / 2
    box(s, cxm - 0.04, fy + 0.06, 0.08, 0.08, fill=INK)
    if i < len(xs_) - 1:
        nx = xs_[i + 1][0] + xs_[i + 1][1] / 2
        line(s, cxm + 0.08, fy + 0.1, nx - 0.1, fy + 0.1, MUT, 0.75, tail="triangle")
    text(s, cxm - 0.6, fy + 0.18, 1.2, 0.18, P(f"{i+1:02d}", S(MONO, 7, MUT), a="c"), wrap=False, check=False)
x3, w3 = xs_[3]
callout(s, x3 + w3 * 0.3, ybase - VC[3][2] * ys_, x3 + 0.45, ybase - 1.3, 3.1,
        f"충전 운영 — 매출 {VC[3][1]/VC_REV*100:.0f}%, 이익 {VC_PROF[3]/VC_PT*100:.0f}%",
        f"이익률 {VC[3][2]}%. 가동률 {UTIL25:.1f}%로는 전기요금·임대료를 넘기 어렵다.", elbow="vonly")
x4, w4 = xs_[4]
callout(s, x4 - 0.02, ybase - 1.7 + 0.09, x4 - 2.55, ybase - 1.7, 2.4,
        f"플랫폼 — 매출 {VC[4][1]/VC_REV*100:.0f}%, 이익 {VC_PROF[4]/VC_PT*100:.0f}%", "로밍 정산 수수료가 충전 건수에 비례해 쌓인다.", a="r", elbow="v")
sy_ = ybase + 0.62
line(s, ML, sy_, CR, sy_, INK, 0.75)
kx = ML
for lab, val in (("산업 매출", f"{VC_REV:,}억 원"), ("이익 풀", f"{VC_PT:,.0f}억 원"), ("평균 영업이익률", f"{VC_PT/VC_REV*100:.1f}%"),
                 ("이익 1위 단계", f"충전기 제조 {VC_PROF[0]/VC_PT*100:.0f}%")):
    text(s, kx, sy_ + 0.12, 2.9, 0.18, P(lab, T_LBL), wrap=False, check=False)
    text(s, kx, sy_ + 0.3, 2.9, 0.4, P(val, S("bold", 16, INK, spc=-0.3)), wrap=False, check=False)
    kx += 3.0

# ════════════════════════════════════════════════════════════════════
# 17 타임라인 (시장·제도 2레인 + 전기차 막대)
# ════════════════════════════════════════════════════════════════════
s = body("2024년 하반기부터 제도와 시장의 기준이 ‘설치 대수’에서 ‘가동률·충전 성공률’로 옮겨 가고 있다",
         ch=3, filt=[("기간", "2021–2026"), ("범위", "국내"), ("막대", "전기차 누적, 만 대")],
         notes="[DI 02 본문 — 2레인 타임라인] 축 위 = 시장 사건(점 색 = 해당 사업자 범주), 축 아래 = 제도 변화(잉크 마름모). 같은 레인의 이웃 사건은 높이를 번갈아 둬 겹치지 않게 합니다. 아래 막대는 네이티브 차트이며 연도 칸 중심이 축의 연도 구간 중심과 맞습니다.")
top, bot = panel(s, ML, Y0, CW, BH, fig="FIG 18", title="정책·시장 연표와 전기차 보급, 2021–2026", unit="(만 대)",
                 src="주: 제도 항목은 시행일 기준. 2026E 전기차는 기본 시나리오\n출처: 윤슬연구소 정책 데이터베이스, 사업자 보도자료, 윤슬 충전 인프라 DB(YS-CID)")
tl0, tl1 = ML + 1.25, CR - 0.35
yw = (tl1 - tl0) / 6
yax = top + 1.6
tx_ = lambda yr, m: tl0 + yw * (yr - 2021 + (m - 0.5) / 12)
xh = tx_(2024, 7)
box(s, xh, top - 0.05, tl1 - xh, yax + 1.32 - top + 0.05, fill=TINT6)
text(s, xh + 0.06, top - 0.02, 3, 0.18, P("전환기  2024.07 –", S(MONOM, 7.5, MUT, spc=0.4)), wrap=False, check=False)
line(s, tl0, yax, tl1, yax, INK, 1.0)
for i in range(7):
    line(s, tl0 + yw * i, yax - 0.06, tl0 + yw * i, yax + 0.06, INK, 0.75)
    if i < 6:
        for q in (1, 2, 3):
            xq = tl0 + yw * (i + q / 4)
            line(s, xq, yax - 0.03, xq, yax + 0.03, FNT, 0.5)
text(s, ML + 0.2, yax - 0.42, 1.0, 0.36, [P("시장", S("semi", 8.5, INK)), P("사업자 사건", S("reg", 7.5, MUT))], check=False)
text(s, ML + 0.2, yax + 0.1, 1.0, 0.36, [P("제도", S("semi", 8.5, INK)), P("정책·규제", S("reg", 7.5, MUT))], check=False)
MEV = [(2021, 6, "충전 전문", "볼타로, 첫 200kW 초급속 허브 개소"),
       (2022, 3, "에너지 계열", "한누리에너지, 주유소 200곳 급속충전 전환 착수"),
       (2023, 5, "완성차 계열", "라온모터스, 고객 전용 급속망 300기 개방"),
       (2024, 7, "완성차 계열", "완성차 3사 회원 요금 할인 도입 (p.7)"),
       (2025, 2, "공공·지자체", "공공통합망, 신규 설치 중단·민간 위탁 전환"),
       (2026, 3, "충전 전문", "볼타로·모아차지 로밍 상호 개방")]
PEV = [(2021, 11, "급속충전 요금 시간대별 차등제 도입"), (2022, 9, "충전 사업자 등록제 시행"),
       (2023, 10, "충전기 고장 수리 기한 72시간 의무화"), (2024, 11, "설치 보조금, 가동률 연동 방식으로 전환"),
       (2025, 6, "로밍 정산 표준 API 적용"), (2026, 9, "충전 성공률 분기 공시 의무화")]
for k, (yr, m, cat, t) in enumerate(MEV):
    x = tx_(yr, m)
    hgt = 0.62 if k % 2 == 0 else 1.25
    line(s, x, yax, x, yax - hgt, MUT, 0.5)
    box(s, x - 0.07, yax - 0.07, 0.14, 0.14, fill=CCOL[cat], line=WHT, lw=1.0, shape="oval")
    avail = CR - 0.15 - (x + 0.06)
    rt = avail < 1.3
    bw = 1.85 if rt else min(1.85, avail)
    ps = [P(f"{yr}.{m:02d}", S(MONOM, 7.5, INK), a="r" if rt else "l"), P(t, S("reg", 8, INK), ls=1.25, a="r" if rt else "l")]
    text(s, x - 0.06 - bw if rt else x + 0.06, yax - hgt - 0.02, bw, _check_fit(ps, bw, 5) / 72 + 0.04, ps, check=False)
for k, (yr, m, t) in enumerate(PEV):
    x = tx_(yr, m)
    hgt = 0.18 if k % 2 == 0 else 0.78
    line(s, x, yax, x, yax + hgt + 0.02, MUT, 0.5)
    box(s, x - 0.07, yax - 0.07, 0.14, 0.14, fill=INK, line=WHT, lw=1.0, shape="diamond")
    avail = CR - 0.15 - (x + 0.06)
    rt = avail < 1.3
    bw = 1.85 if rt else min(1.85, avail)
    ps = [P(f"{yr}.{m:02d}", S(MONOM, 7.5, INK), a="r" if rt else "l"), P(t, S("reg", 8, INK), ls=1.25, a="r" if rt else "l")]
    text(s, x - 0.06 - bw if rt else x + 0.06, yax + hgt, bw, _check_fit(ps, bw, 5) / 72 + 0.04, ps, check=False)
cd = CategoryChartData()
cd.categories = YRS[:6]
cd.add_series("전기차 누적", EVH + [SCN["기본"][1]], number_format="0.0")
ecy = yax + 1.36
ech = bot - ecy + 0.05
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(tl0), E(ecy), E(tl1 - tl0), E(ech), cd).chart
chart_base(ch, 8, MUT, plot_layout=(0.0, 0.2, 1.0, 0.56))
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 110, 0
axis_style(ch.category_axis, MUT, 7.5, line=MUT, lw=0.75)
pl = ch.plots[0]
pl.gap_width = 140
sr = pl.series[0]
fill_of(sr.format, DEEM)
fill_of(sr.points[4].format, BLUE)
hatch_fmt(sr.points[5].format, HATCH, line_c=HATCH)
labels(sr, "0.0", 8, INK, f="med", pos=XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
text(s, ML + 0.2, ecy + 0.1, 1.0, 0.5, [P("전기차", S("semi", 8.5, INK)), P("누적 등록, 만 대", S("reg", 7.5, MUT))], check=False)

# ════════════════════════════════════════════════════════════════════
# 18 임팩트 — 210pt 숫자 + 유닛 타일 180칸 (어두운 쇼피스)
# ════════════════════════════════════════════════════════════════════
s = body("2030년까지 더 설치해야 할 급속충전기", ch=3, filt=[("기준", "기본 시나리오"), ("목표", "급속 1기당 전기차 10대")],
         layout="DI 05 본문 · 다크",
         notes="[DI 05 본문 · 다크 — 임팩트 숫자 + 유닛 타일] 숫자 하나를 210pt(그라디언트 채움)로 세우고, 아래 180칸 타일(1칸 = 1,000기)이 그 숫자를 셉니다: 회색 = 2025년 운영분, 블루 = 지금 속도로 채워지는 몫, 외곽선 = 부족분. 값을 바꾸면 칸 수와 위 브래킷 라벨을 함께 고치세요(열 우선 채움, 6행).")
big = text(s, ML - 0.1, 0.95, 8.2, 3.0, P([(f"{N_BASE[1]:.1f}", S("bold", 210, BLUE, spc=-9)), ("만 기", S("bold", 54, BLUE, spc=-1.5))]),
           anchor="b", check=False)
grad_runs(big, [(0, BLUE_LT), (1, BLUE)], 90)
rx_ = 8.75
text(s, rx_, 1.45, CR - rx_, 0.2, P("BASE SCENARIO  ·  2025 → 2030", S(MONOM, 7.5, DEEM, spc=1.6)), wrap=False, check=False)
line(s, rx_, 1.72, CR, 1.72, DLINE, 0.5)
st_ = f"2030년 전기차는 {SCN['기본'][-1]:.0f}만 대가 된다. 급속 1기당 10대를 맞추려면 {FAST25/1e4:.1f}만 기를 {N_BASE[0]:.1f}만 기로 늘려야 한다."
text(s, rx_, 1.86, CR - rx_, 1.1, P(st_, S("reg", 13, WHT), ls=1.45))
text(s, rx_, 3.05, CR - rx_, 0.6, [P([("연 ", S("reg", 9, DMUT)), (f"{N_BASE[2]:.1f}만 기", S("semi", 9, WHT)),
                                      (f" — 2025년 증설 속도({PACE25:.1f}만 기)의 ", S("reg", 9, DMUT)), (f"{N_BASE[3]:.1f}배", S("semi", 9, WHT))], ls=1.4),
                                   P("출처: 윤슬 충전 인프라 DB(YS-CID), 윤슬연구소 전망 모델 · 시나리오 p.19", S("reg", 7.5, DMUT), ls=1.4)], check=False)
NC, NR = 30, 6
gpx = CW / NC
gtw = gpx - 0.065
gy0_ = 4.3
n_have, n_pace = int(round(FAST25 / 1000)), int(round(PACE25 * 5 * 10))
n_tot = int(round(N_BASE[0] * 10))
n_gap = n_tot - n_have - n_pace
for k in range(n_tot):
    col, row = divmod(k, NR)
    x, y = ML + col * gpx, gy0_ + row * gpx
    if k < n_have:
        box(s, x, y, gtw, gtw, fill=mix(MUT, 0.55, INK))
    elif k < n_have + n_pace:
        t = box(s, x, y, gtw, gtw, fill=BLUE)
        set_fill(t, grad=[(0, BLUE_LT), (1, BLUE)], angle=90)
    else:
        t = box(s, x, y, gtw, gtw, line=BLUE_LT, lw=1.0)
        set_fill(t, color=BLUE, alpha=0.16)


def brk(s, k0, k1, y, label, st, up=True):
    x0, x1 = ML + k0 / NR * gpx, ML + k1 / NR * gpx - 0.065
    line(s, x0, y, x1, y, DMUT, 0.75)
    for xx in (x0, x1):
        line(s, xx, y, xx, y + (0.08 if up else -0.08), DMUT, 0.75)
    text(s, x0, y - 0.25, x1 - x0, 0.2, P(label, st), wrap=False, check=False)


brk(s, 0, n_have, gy0_ - 0.12, f"2025년 운영 {FAST25/1e4:.1f}만 기", S("reg", 8.5, DMUT))
brk(s, n_have, n_have + n_pace, gy0_ - 0.12, f"지금 속도로 5년 +{n_pace/10:.1f}만 기", S("semi", 8.5, WHT))
brk(s, n_have + n_pace, n_tot, gy0_ - 0.12, f"부족분 {n_gap/10:.1f}만 기", S("bold", 9, BLUE_LT))
brk(s, n_have, n_tot, gy0_ - 0.52, f"추가 필요 {N_BASE[1]:.1f}만 기 = {n_pace + n_gap}칸", S("semi", 8.5, WHT))
text(s, ML, gy0_ - 0.52 - 0.25, 5.0, 0.2, P(f"1칸 = 급속충전기 1,000기  ·  {n_tot}칸 = 2030년 필요 {N_BASE[0]:.1f}만 기",
                                              S(MONO, 7.5, DMUT, spc=0.5)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 19 시나리오 팬 차트 (네이티브 면적+라인 2겹) + 시나리오 표
# ════════════════════════════════════════════════════════════════════
s = body(f"기본 시나리오에서 2030년 전기차는 {SCN['기본'][-1]:.0f}만 대가 되고, 10대당 급속 1기를 맞추려면 해마다 {N_BASE[2]:.1f}만 기씩 늘려야 한다",
         ch=3, filt=[("기간", "2021–2030E"), ("시나리오", "3개"), ("단위", "만 대, 만 기")],
         notes="[DI 02 본문 — 팬 차트 8열 + 시나리오 표 4열] 같은 위치·같은 축 범위의 네이티브 차트 두 장을 겹쳤습니다. 아래 = 누적 면적(투명 하단 + 범위 띠), 위 = 라인(실적 잉크, 기본 블루). 값을 바꿀 때 두 차트의 축 최댓값(240)을 같게 유지하세요. 오른쪽 표의 기본 열은 블루 2pt 윗선 + 옅은 블루 음영.")
top, bot = panel(s, ML, Y0, pw8, BH, fig="FIG 19", title="전기차 누적 등록 실적과 시나리오, 2021–2030E", unit="(만 대)",
                 src="주: 저성장 = 2027년 보조금 축소, 고성장 = 충전 성공률 90% 달성과 신차 중 전기차 비중 45%\n출처: 윤슬연구소 전망 모델(2026.10)")
key(s, ML + pw8 - 0.2, Y0 + 0.4, [("실적", INK, "line"), ("기본", BLUE, "line"), ("저성장–고성장 범위", BAND, "sq")], right=True)
lowv = EVH[:4] + SCN["저성장"]
rngv = [0, 0, 0, 0] + [h - l for h, l in zip(SCN["고성장"], SCN["저성장"])]
CX, CY, CWd, CH = ML + 0.2, top, pw8 - 0.4, bot - top - 0.05
PL = (0.05, 0.06, 0.82, 0.82)
YMX = 240
for layer in ("area", "line"):
    cd = CategoryChartData()
    cd.categories = YRS
    if layer == "area":
        cd.add_series("하단(저성장)", lowv)
        cd.add_series("범위(고성장−저성장)", rngv)
        ch = s.shapes.add_chart(XL_CHART_TYPE.AREA_STACKED, E(CX), E(CY), E(CWd), E(CH), cd).chart
    else:
        cd.add_series("실적", EVH + [None] * 5)
        cd.add_series("기본", [None] * 4 + SCN["기본"])
        ch = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd).chart
    chart_base(ch, 8, MUT, plot_layout=PL)
    va = ch.value_axis
    va.minimum_scale, va.maximum_scale, va.major_unit = 0, YMX, 80
    if layer == "area":
        axis_style(va, MUT, 8)
        gridlines(va)
        axis_style(ch.category_axis, MUT, 8, line=MUT, lw=0.75)
        s0, s1 = ch.plots[0].series
        fill_of(s0.format, None)
        fill_of(s1.format, BAND)
    else:
        axis_style(va, visible=False)
        axis_style(ch.category_axis, visible=False)
        for j, (col, w) in enumerate(((INK, 2.25), (BLUE, 2.25))):
            sr = ch.plots[0].series[j]
            sr.smooth = False
            sr.format.line.color.rgb, sr.format.line.width = rgb(col), Pt(w)
            sr.marker.style = XL_MARKER_STYLE.NONE
        lp = ch.plots[0].series[0].points[4]
        lp.marker.style, lp.marker.size = XL_MARKER_STYLE.CIRCLE, 7
        lp.marker.format.fill.solid()
        lp.marker.format.fill.fore_color.rgb = rgb(INK)
        lp.marker.format.line.color.rgb = rgb(WHT)
    cross_between(ch)
    chart_fonts(ch)
X0p, Y0p, W0p, H0p = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
fx = lambda i: X0p + W0p / 10 * (i + 0.5)
fyy = lambda v: Y0p + H0p * (1 - v / YMX)
for nm in ("고성장", "기본", "저성장"):
    v = SCN[nm][-1]
    text(s, fx(9) + 0.12, fyy(v) - 0.1, 1.3, 0.2, P([(nm + "  ", S("semi", 8.5, BLUE if nm == "기본" else INK)), (f"{v:.0f}", S(MONOM, 8.5, MUT))]),
         wrap=False, check=False)
callout(s, fx(4), fyy(EVH[-1]), fx(1) - 0.3, fyy(150), 1.9, f"2025 실적 {EVH[-1]:.1f}만 대", f"2021년({EVH[0]}만 대)의 {EVH[-1]/EVH[0]:.1f}배", elbow="v")
line(s, (fx(4) + fx(5)) / 2, Y0p, (fx(4) + fx(5)) / 2, Y0p + H0p, FNT, 0.75, dash="dash")
text(s, (fx(4) + fx(5)) / 2 + 0.06, Y0p, 0.6, 0.18, P("전망", S(MONO, 7.5, MUT)), wrap=False, check=False)
top, bot = panel(s, rx, Y0, rw4, BH, fig="TABLE 02", title="시나리오별 2030년 급속충전기 소요", unit="")
tc = [1.5, 0.7, 0.7, rw4 - 0.4 - 2.9]
tr = [0.36] + [0.48] * 5
tb = Table(s, rx + 0.2, top - 0.04, tc, tr)
tb.cell(0, 0, P("", T_LBL))
for c, nm in enumerate(("저성장", "기본", "고성장"), 1):
    tb.cell(0, c, P(nm, S("semi", 9, BLUE if nm == "기본" else INK), a="r"), anchor="b", mb=0.05)
mrows = [("2030 전기차", "만 대", lambda n: f"{SCN[n][-1]:.0f}"), ("필요 급속충전기", "만 기, 10대당 1기", lambda n: f"{need(SCN[n][-1])[0]:.1f}"),
         ("추가 설치", "만 기, 2025년 대비", lambda n: f"{need(SCN[n][-1])[1]:.1f}"),
         ("연평균 증설", "만 기/년", lambda n: f"{need(SCN[n][-1])[2]:.2f}"),
         ("2025년 속도 대비", "배", lambda n: f"{need(SCN[n][-1])[3]:.1f}")]
for r, (lab, u, fn) in enumerate(mrows, 1):
    tb.cell(r, 0, [P(lab, S("semi", 9, INK)), P(u, S("reg", 7, MUT))])
    for c, nm in enumerate(("저성장", "기본", "고성장"), 1):
        tb.cell(r, c, P(fn(nm), S("semi" if nm == "기본" else "reg", 10.5, BLUE if (nm == "기본" and r == 3) else INK), a="r"))
    tb.hline(r, BRD, 0.5)
for r in range(len(tr)):
    tb.fill(r, 2, TINT6)
tb.border(0, 2, "T", BLUE, 2.0)
tb.hline(0, INK, 0.75)
tb.finalize()
ay = top - 0.04 + sum(tr) + 0.25
text(s, rx + 0.2, ay, rw4 - 0.4, 1.5, [
    P("계산식", S("semi", 9, INK), sa=2),
    P("필요 급속 = 2030년 전기차 ÷ 10. 추가 설치 = 필요 − 2025년 6.2만 기. 연평균 = 추가 ÷ 5년.", S("reg", 8.5, MUT), ls=1.4, sa=6),
    P(f"2025년 실제 증설은 {PACE25:.1f}만 기({FAST24/1e4:.1f}→{FAST25/1e4:.1f}만 기)였다.", S("reg", 8.5, MUT), ls=1.4)])

# ════════════════════════════════════════════════════════════════════
# 20 부록 — 데이터·방법·용어
# ════════════════════════════════════════════════════════════════════
s = body("부록 — 이 리포트가 쓴 데이터 5종과 조사 설계, 용어 정의", kicker="APPENDIX",
         notes="[DI 02 본문 — 부록 3패널] A1 데이터 출처(네이티브 표), A2 조사 설계(키–값), A3 용어 정의(키–값). 본문 각주의 '출처' 이름과 A1 표의 데이터 이름을 똑같이 맞추세요. 본문보다 작은 8.5–9pt.")
p4w = span(4)
blocks = [("A1", "데이터 출처와 범위"), ("A2", "운전자 패널 조사 설계"), ("A3", "용어 정의")]
tops = []
for b, (code, head) in enumerate(blocks):
    t_, b_ = panel(s, cx(b * 4), Y0, p4w, BH, label=code, title=head)
    tops.append((t_, b_))
t_, b_ = tops[0]
tb = Table(s, cx(0) + 0.2, t_ - 0.06, [1.3, 1.31, p4w - 0.4 - 2.61], [0.32] + [0.62] * 5)
for c, h in enumerate(("데이터", "범위", "기간")):
    tb.cell(0, c, P(h, S("semi", 7.5, MUT)), anchor="b", mb=0.04)
srcs = [("충전 인프라 DB\n(YS-CID)", f"충전기 {CH_TOT/1e4:.1f}만 기 전수", "2021.01–\n2025.12"),
        ("충전 세션 로그", f"급속 {FAST25/1e4:.1f}만 기,\n{FE25*1e6/30/1e4:,.0f}만 건", "2025.01–12"),
        ("사업자 공시 집계", "상위 8개사 +\n기타 사업자", "2021–2025"),
        ("운전자 패널 조사", f"1,520명,\n시도 {N0(ATT)}건", "2025.09"),
        ("전망 모델", "시나리오 3개", "2026–2030E")]
for r, (a, b2, c2) in enumerate(srcs, 1):
    tb.cell(r, 0, P(a, S("semi", 8.5, INK), ls=1.2))
    tb.cell(r, 1, P(b2, S("reg", 8.5, INK), ls=1.25))
    tb.cell(r, 2, P(c2, S(MONO, 7.5, MUT), ls=1.25))
    tb.hline(r, BRD, 0.5)
tb.hline(0, INK, 0.75)
tb.finalize()
text(s, cx(0) + 0.2, t_ - 0.06 + 0.32 + 5 * 0.62 + 0.15, p4w - 0.4, 0.6,
     P("세션 수는 급속·초급속 충전량을 회당 평균 30kWh로 나눈 값이다.", S("reg", 8, MUT), ls=1.35), check=False)


def kv(s, x, y, w, items, kw=1.05):
    for k, v in items:
        text(s, x, y, kw, 0.22, P(k, S("semi", 8.5, INK)), check=False)
        hh = _check_fit(P(v, S("reg", 8.5, MUT), ls=1.4), w - kw - 0.05, 9) / 72 + 0.04
        text(s, x + kw + 0.05, y, w - kw - 0.05, hh, P(v, S("reg", 8.5, MUT), ls=1.4))
        y += max(hh, 0.24) + 0.14
        line(s, x, y - 0.07, x + w, y - 0.07, BRD, 0.5)
    return y


t_, b_ = tops[1]
kv(s, cx(4) + 0.2, t_, p4w - 0.4, [
    ("모집단", "전기차를 주 3회 이상 운전하는 만 20세 이상 운전자"),
    ("표본", "1,520명 — 17개 시도 전기차 등록 비례 할당, 차급·연령 가중"),
    ("기록 방식", "앱 충전 일지 30일(2025.09.01–09.30). 시도마다 단계별 결과를 선택"),
    ("표본 오차", f"±{1.96*math.sqrt(0.25/1520)*100:.1f}%p (95% 신뢰수준, 응답자 기준)"),
    ("시도", f"충전을 목적으로 충전소에 도착한 경우. 총 {N0(ATT)}건"),
    ("검증", "세션 로그와 대조해 결제 단계 결과 일치율 96%")])
t_, b_ = tops[2]
kv(s, cx(8) + 0.2, t_, p4w - 0.4, [
    ("가동률", "충전기 1기의 충전 시간 ÷ 가용 시간(24시간 × 일수)"),
    ("급속·초급속", "50–100kW / 200kW 이상. 본문 ‘급속충전기’는 둘을 합친 수"),
    ("고장 조우율", "고장·통신 오류로 충전을 시작하지 못한 시도 비율"),
    ("사업자 범주", "충전 전문 · 에너지 계열 · 완성차 계열 · 공공·지자체"),
    ("로밍", "다른 사업자 회원 카드·앱으로 충전하고 사후 정산하는 방식"),
    ("이익 풀", "밸류체인 단계별 영업이익의 합과 그 분포")], kw=0.95)

# ════════════════════════════════════════════════════════════════════
# 21 뒤표지 — 범주 4색 트리맵(면적 = 2025 매출 비중) 포스터
# ════════════════════════════════════════════════════════════════════
s = D.slide("DI 01 표지", notes="[DI 01 표지 재사용 — 뒤표지] 오른쪽 트리맵은 덱 전체의 색 규칙(범주 4색)을 2025년 매출 비중 면적으로 다시 보여 주는 마무리 포스터입니다(유닛 타일의 변주). 비중이 바뀌면 열 폭(왼쪽 열 = 충전 전문+공공 합)과 칸 높이를 비례로 다시 계산하세요. 왼쪽은 데이터 내려받기·인용 표기·문의.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
TM0, TMW, TMH, TG = 5.9, 13.333 - 5.9, 7.5, 0.07
L = ["충전 전문", "공공·지자체"]
R = ["에너지 계열", "완성차 계열"]
lw_ = TMW * sum(SH[n][4] for n in L) / 100
for colx, colw, grp in ((TM0, lw_ - TG / 2, L), (TM0 + lw_ + TG / 2, TMW - lw_ - TG / 2, R)):
    tot = sum(SH[n][4] for n in grp)
    yy = 0
    for j, n in enumerate(grp):
        hgt = TMH * SH[n][4] / tot
        c = CCOL[n]
        t = box(s, colx, yy + (TG / 2 if j else 0), colw, hgt - TG / 2, fill=c)
        set_fill(t, grad=[(0, c), (1, mix(c, 0.82, "000000"))], angle=60)
        tc = WHT if c in (BLUE, CORAL) else INK
        big_ = 60 if hgt > 4 else 40
        text(s, colx + 0.22, yy + 0.25 + (TG / 2 if j else 0), colw - 0.4, 1.5,
             [P([(f"{SH[n][4]:.0f}", S("bold", big_, tc, spc=-2)), ("%", S("bold", big_ * 0.42, tc))], ls=1.0),
              P(n, S("semi", 12, tc), ls=1.2),
              P(f"{N0(REV[n][4])}억 원 · 2021–25 연 +{cagr(REV[n][0], REV[n][4], 4)*100:.1f}%", S(MONO, 8, tc, spc=0.3), ls=1.4)], check=False)
        yy += hgt
text(s, TM0 - 0.27 - 2.1 + 0.1, 3.75 - 0.1, 4.2, 0.2, P("2025 충전 서비스 매출 7,400억 원  ·  면적 = 비중", S(MONO, 7, DMUT, spc=0.5), a="c"),
     wrap=False, check=False, rot=270)
text(s, ML, 1.55, 5, 0.2, P("DATA  ·  CITATION  ·  CONTACT", S(MONOM, 8, DEEM, spc=2.4)), wrap=False, check=False)
text(s, ML, 1.88, 4.9, 1.6, P("이 리포트의 표와 차트는 원자료와 함께 내려받을 수 있습니다.", S("bold", 26, WHT, spc=-0.9), ls=1.22))
text(s, ML, 3.55, 4.9, 0.3, P("data.yunseul.example/im-2026-07", S(MONOM, 10.5, DEEM, spc=0.3)), wrap=False, check=False)
box(s, ML, 4.1, 4.9, 1.15, line=DLINE, lw=0.75)
text(s, ML + 0.22, 4.25, 4.5, 0.2, P("인용 표기", S(MONOM, 7.5, DMUT, spc=1.2)), wrap=False, check=False)
text(s, ML + 0.22, 4.5, 4.5, 0.7, P("윤슬산업데이터연구소 (2026). 「전기차 충전 산업 모니터 2026」. YS-IM-2026-07.", S("reg", 10.5, WHT), ls=1.4))
for i, (k, v) in enumerate((("문의", "data@yunseul.example"), ("라이선스", "CC BY 4.0 — 출처 표기 시 인용·재가공 허용"),
                            ("다음 호", "2027년 5월 — 충전 요금과 전력 계통"))):
    y = 5.55 + i * 0.4
    text(s, ML, y, 0.95, 0.2, P(k, S(MONO, 7.5, DMUT, spc=0.6)), wrap=False, check=False)
    text(s, ML + 1.0, y - 0.02, 3.9, 0.24, P(v, S("reg", 9.5, WHT)), check=False)
    line(s, ML, y + 0.3, ML + 4.9, y + 0.3, DLINE, 0.5)

# ── 그림 번호·쪽 일치 검사 ─────────────────────────────────────────────
for code, t, p in FIGS:
    if FIG_SEEN.get(code) != p:
        WARN.append(f"[FIG] {code} 목차 쪽 {p} ≠ 실제 {FIG_SEEN.get(code)}")

out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print(f"check: util25 region={UTIL25:.3f} cat={UTIL25_CAT:.3f} corr={CORR:.3f} tight={TIGHT} ev={TIGHT_EV:.1f} fast={TIGHT_FAST:.1f}")
print("\n".join(WARN) if WARN else "no overflow warnings")
