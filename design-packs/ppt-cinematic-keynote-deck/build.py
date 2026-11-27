# -*- coding: utf-8 -*-
"""ppt-cinematic-keynote-deck — renewal v5 네이티브 템플릿 (20장).
장르: 비전 키노트 × 영화 타이틀 시퀀스. 가상 기업 '이오스필드(EOSFIELD)'의 VISION 2040 「여명 이후」.
세 사업 — LUMARA(궤도 태양광 위성군) · DUSKWELL(수신·저장 전력망) · ARKEN(전기차 플랫폼) — 을 3막 구조로 발표한다.
시그니처 모티프: '조리개(APERTURE)' — 2.39:1 레터박스 사이로 새어 나오는 수평 광선. 막이 진행될수록 열린다.
실행: python3 build.py → template.pptx
"""
import os, sys, json, math, copy
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, _gradfill
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────
BLK, SURF, TXT, MUT, HAIR, AMB, NEU = "000000", "0E0E0E", "F5F5F7", "8A8A8E", "262626", "E8B341", "4A4A4E"
DEEP, DIM = "161616", "6A6A6E"                        # 회색 계열 단계
AMB_PALE, AMB_LT, AMB_DK, AMB_DD, AMB_NT = "FBEFD2", "F2CE7A", "A67C22", "4D3910", "1F1706"   # 앰버 틴트/셰이드

THEME = {
    "name": "Cinematic Keynote",
    "colors": {"dk1": BLK, "lt1": TXT, "dk2": SURF, "lt2": MUT, "accent1": AMB, "accent2": NEU,
               "accent3": DIM, "accent4": AMB_LT, "accent5": AMB_DK, "accent6": HAIR,
               "hlink": AMB, "folHlink": MUT},
    "major": "Pretendard Light", "minor": "Pretendard",
}

# ── 캔버스 · 레터박스(2.39:1) ─────────────────────────────────────────
W, H = 13.333, 7.5
BAR = 0.96                     # 레터박스 바 높이 → 화면 13.333 × 5.58 = 2.39:1
PY0, PY1 = BAR, H - BAR        # 0.96 / 6.54
ML = 1.0
CR = W - ML
CW = CR - ML
MIDX = W / 2

# ── 폰트 (Inter → Pretendard, 원본 대체 1순위 Manrope는 숫자·영문 캡션) ─
NUM = face("manrope", 300, ea="pretendard")      # 거대 숫자
NUMR = face("manrope", 400, ea="pretendard")
CAPS = face("manrope", 500, ea="pretendard")     # 넓게 띄운 영문 대문자 라벨
CAPSB = face("manrope", 600, ea="pretendard")

T_HEAD = S("reg", 36, TXT, spc=-1.0)
T_SRC = S("reg", 8, MUT)

D = Deck(THEME)
D.prs.core_properties.title = "시네마틱 키노트 — 비전 키노트 템플릿 (레터박스 2.39:1)"
D.prs.core_properties.author = "design-diversity"
L_TITLE, L_SCENE, L_ACT, L_WIDE = "01 타이틀 카드", "02 장면 · 헤드라인", "03 막 · 간지", "04 와이드 · 레터박스"
D.keep_layouts({0: L_TITLE, 5: L_SCENE, 2: L_ACT, 6: L_WIDE})
for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1800")

# 다크 마스터: 배경=dk1, 글자=lt1 → 사용자가 새로 넣는 텍스트·차트도 밝은 글자
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BLK)
for lo in D.layouts.values():
    bg(lo, BLK)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


lo = D.layouts[L_TITLE]
style_placeholder(_ph(lo, PP_PLACEHOLDER.CENTER_TITLE)[0], ML, 2.0, CW, 2.35, 150, "light", TXT, spc=-4, ls=1.0,
                  anchor="b", prompt="영화 제목처럼 4~6자", align="c")
style_placeholder(_ph(lo, PP_PLACEHOLDER.SUBTITLE)[0], ML, 5.3, CW, 0.4, 15, "reg", MUT, ls=1.2,
                  prompt="행사명 — 한 줄 로그라인", align="c")
lo = D.layouts[L_SCENE]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.3, CW, 1.25, 36, "reg", TXT, spc=-1.0, ls=1.08,
                  prompt="결론을 한 문장으로 (최대 2줄)")
lo = D.layouts[L_ACT]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 6.9, 1.85, 5.43, 1.1, 64, "light", TXT, spc=-2.0, ls=1.0,
                  prompt="막 제목")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 6.9, 3.02, 5.1, 0.75, 15, "reg", MUT, ls=1.4,
                  prompt="이 막이 답하는 질문 1~2문장")

sc = D.scratch()
for lname in (L_SCENE, L_ACT):
    D.move_to_layout(text(sc, CR - 4.3, 7.0, 3.45, 0.2, P("EOSFIELD  ·  VISION 2040", S(CAPS, 7, DIM, spc=2.5), a="r"),
                          wrap=False, check=False), lname)
    D.move_to_layout(text(sc, CR - 0.72, 7.0, 0.3, 0.2, P("SC", S("mono", 7.5, DIM)), wrap=False, check=False), lname)
    D.move_to_layout(D.field_box(sc.shapes, CR - 0.4, 6.99, 0.4, 0.2, S("mono", 8, MUT)), lname)


# ── 공용 크롬 ─────────────────────────────────────────────────────────
def topbar(s, code, name, tc, dark=False):
    text(s, ML, 0.4, 6.5, 0.22, P([(code, S(CAPSB, 7.5, TXT, spc=3)), ("    " + name, S("reg", 8.5, MUT))]),
         wrap=False, check=False)
    text(s, CR - 3.0, 0.4, 3.0, 0.22, P([("TC  ", S("mono", 7.5, DIM)), (tc, S("mono", 7.5, MUT, spc=0.4))], a="r"),
         wrap=False, check=False)


def source(s, txt, w=8.3):
    text(s, ML, 6.66, w, 0.3, P(txt, T_SRC, ls=1.2))


def bars(s):
    """레터박스 바 — 화면을 넘는 요소를 잘라 내는 검정 마스크. 슬라이드 맨 마지막에 덮는다."""
    box(s, 0, 0, W, PY0, fill=BLK, name="Letterbox Top")
    box(s, 0, PY1, W, H - PY1, fill=BLK, name="Letterbox Bottom")


def wide_chrome(s, code, name, tc, src=None, sc_label=True):
    bars(s)
    topbar(s, code, name, tc)
    if sc_label:
        text(s, CR - 4.3, 7.0, 3.45, 0.2, P("EOSFIELD  ·  VISION 2040", S(CAPS, 7, DIM, spc=2.5), a="r"), wrap=False, check=False)
        text(s, CR - 0.72, 7.0, 0.3, 0.2, P("SC", S("mono", 7.5, DIM)), wrap=False, check=False)
        D.field_box(s.shapes, CR - 0.4, 6.99, 0.4, 0.2, S("mono", 8, MUT))
    if src:
        source(s, src)


def scene(code, name, tc, title, src=None, notes=None):
    s = D.slide(L_SCENE, notes)
    para = P(title, T_HEAD, ls=1.08)
    fill_tf(s.shapes.title.text_frame, para)
    _check_fit(para, CW, 1.25, label="title")
    topbar(s, code, name, tc)
    if src:
        source(s, src)
    return s


def lab(s, x, y, w, txt, st, a="l", h=None):
    return text(s, x, y, w, h or st["s"] / 72 * 1.5, P(txt, st, a=a), wrap=False, check=False)


def num(s, x, y, w, n, unit, size, usize, color=TXT, ucolor=None, a="l", spc=None, ufont="light"):
    """숫자-단위 크기 대비. 상자 top = y, 기준선 ≈ y + 1.066 × size."""
    sp = -round(size * 0.02, 1) if spc is None else spc
    runs = [(n, S(NUM, size, color, spc=sp))]
    if unit:
        runs.append((unit, S(ufont, usize, ucolor or color)))
    return text(s, x, y, w, size / 72 * 1.45, P(runs, a=a, ls=1.0), wrap=False, check=False)


# ── 빛 — 시그니처 모티프 '조리개' ─────────────────────────────────────
def band(s, x, y, w, h, peak, color=AMB, angle=90, core=None, mid=0.5):
    """가장자리 투명 → 중심 peak. angle 90 = 위→아래, 0 = 왼→오른."""
    r = box(s, x, y, w, h)
    set_fill(r, grad=[(0, color, 0.0), (mid, core or color, peak), (1, color, 0.0)], angle=angle)
    return r


def ramp(s, x, y, w, h, stops, angle=90):
    r = box(s, x, y, w, h)
    set_fill(r, grad=stops, angle=angle)
    return r


def pool(s, cx, cy, w, h, peak, core=AMB_LT, color=AMB):
    """타원형 빛 웅덩이(방사형). 효과(glow)가 아니라 그라디언트 도형."""
    o = box(s, cx - w / 2, cy - h / 2, w, h, shape="oval")
    set_fill(o, grad=[(0, core, peak), (0.42, color, peak * 0.38), (1, color, 0.0)], kind="circle")
    return o


def slit(s, x, y, w, peak=1.0, t=0.014, core=AMB_PALE, vertical=False):
    """빛의 심지선 — 가운데가 가장 밝다."""
    if vertical:
        return band(s, x - t / 2, y, t, w, peak, AMB, angle=90, core=core)
    return band(s, x, y - t / 2, w, t, peak, AMB, angle=0, core=core)


def aperture(s, cy, open_h, wash_h, x=0, w=W, peak=0.55, pool_w=None):
    band(s, x, cy - wash_h / 2, w, wash_h, peak * 0.3)
    band(s, x, cy - open_h / 2, w, open_h, peak)
    pool(s, x + w / 2, cy, pool_w or w * 0.6, max(open_h * 1.7, 0.9), 0.5)
    slit(s, x, cy, w)


def pillar(s, cx, color=TXT, wash=True, y0=PY0, y1=PY1, peak=1.0, t=0.1):
    """막 번호를 세는 빛기둥(ACT I = 1개 …)."""
    if wash:
        band(s, cx - 0.55, y0, 1.1, y1 - y0, 0.2, angle=0)
    r = box(s, cx - t / 2, y0, t, y1 - y0)
    set_fill(r, grad=[(0, color, 0.12 * peak), (0.5, color, peak), (1, color, 0.12 * peak)], angle=90)
    return r


N = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 숫자 SSOT — 여러 장에 나오는 값은 여기서만 정의
# ════════════════════════════════════════════════════════════════════
LAUNCH_YRS = [2028, 2029, 2030, 2031, 2032, 2033, 2034, 2035]
LAUNCH = [1, 3, 8, 14, 18, 22, 26, 28]                     # 연간 발사 기수
CUM = [sum(LAUNCH[:i + 1]) for i in range(len(LAUNCH))]    # 1, 4, 12, 26, 44, 66, 92, 120
SAT_MW = 25                                                # 위성 1기 지상 수전
assert CUM[-1] == 120 and CUM[2] == 12
GW2035 = CUM[-1] * SAT_MW / 1000                           # 3.0
SAT2040 = 200
GW2040 = SAT2040 * SAT_MW / 1000                           # 5.0
CF_ORBIT, CF_GROUND = 0.99, 0.15                           # 이용률
ORBIT_TWH = round(GW2040 * 8760 * CF_ORBIT / 1000, 1)       # 43.4
MIX = [("궤도 · LUMARA", ORBIT_TWH, AMB), ("지상 재생 · 태양광·풍력", 35.8, NEU), ("계통 구매", 15.1, DEEP)]
TOTAL_TWH = round(sum(v for _, v, _ in MIX), 1)            # 94.3
SHARE = [round(v / TOTAL_TWH * 100) for _, v, _ in MIX]    # 46, 38, 16
assert ORBIT_TWH == 43.4 and TOTAL_TWH == 94.3 and SHARE == [46, 38, 16]
EFF = [("포집", "태양광 → 직류", 0.34), ("송신", "마이크로파 빔 → 렉테나", 0.72), ("저장", "DUSKWELL 왕복 효율", 0.92), ("충전", "충전기 → 배터리", 0.95)]
IDX = [100.0]
for _, _, e in EFF:
    IDX.append(IDX[-1] * e)                                # 100, 34.0, 24.48, 22.52, 21.40
IDXR = [round(v, 1) for v in IDX]                          # 100.0, 34.0, 24.5, 22.5, 21.4
assert IDXR[-1] == 21.4
COST_YRS = list(range(2030, 2041))
COST_LUM = [410, 290, 215, 168, 132, 109, 96, 87, 80, 75, 71]   # 원/kWh, LUMARA 지상 인도 단가
COST_GRID = [157, 159, 161, 164, 166, 169, 171, 174, 176, 179, 182]  # 원/kWh, 지상 계통 평균
CROSS = next(y for y, a, b in zip(COST_YRS, COST_LUM, COST_GRID) if a < b)
assert CROSS == 2034
CHEAPER = round((1 - COST_LUM[-1] / COST_GRID[-1]) * 100)  # 61
DROP = round((1 - COST_LUM[-1] / COST_LUM[0]) * 100)       # 83
# 1,000km 전력비 (2035 기준)
EV_KMKWH, ARK_KMKWH = 5.2, 7.4
EV_WON, ARK_WON = 347, COST_LUM[COST_YRS.index(2035)]      # 347원 / 109원
EV_1000 = round(1000 / EV_KMKWH * EV_WON, -2)              # 66,700
ARK_1000 = round(1000 / ARK_KMKWH * ARK_WON, -2)           # 14,700
RATIO = round((1000 / EV_KMKWH * EV_WON) / (1000 / ARK_KMKWH * ARK_WON), 1)   # 4.5
assert (EV_1000, ARK_1000, RATIO) == (66700, 14700, 4.5)
ARK_RANGE = 910
ARK_PACK = round(ARK_RANGE / ARK_KMKWH)                    # 123 kWh
INVEST = [("LUMARA", 9.8), ("DUSKWELL", 4.6), ("ARKEN", 4.2)]
INV_TOTAL = round(sum(v for _, v in INVEST), 1)            # 18.6
ARK_2035, ARK_2040 = 50, 210                               # 누적 만 대

# ════════════════════════════════════════════════════════════════════
# 01 표지 — 타이틀 카드(포스터)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_TITLE, notes="[01 타이틀 카드 · 표지] 제목·부제는 플레이스홀더라 글만 바꾸면 됩니다. 지평선 빛(하늘 그라디언트·빛 웅덩이·심지선·반사선)은 모두 네이티브 도형이며, 지평선 높이를 옮길 때는 묶음 전체를 같이 옮기세요. 아래 바의 크레딧 블록은 발표자·일시·장소로 교체합니다.")
HZ = 4.62
ramp(s, 0, PY0, W, HZ - PY0, [(0, AMB, 0.0), (0.5, AMB, 0.05), (1, AMB, 0.42)])
pool(s, MIDX, HZ, 10.5, 2.3, 0.62)
ramp(s, 0, HZ, W, PY1 - HZ, [(0, BLK, 0.35), (0.35, BLK, 0.85), (1, BLK, 1.0)])
for k in range(1, 12):
    yy = HZ + 0.045 * k ** 1.55
    if yy > PY1 - 0.08:
        break
    ww = 4.6 + 0.9 * k
    band(s, MIDX - ww / 2, yy - 0.004, ww, 0.008, 0.62 * 0.8 ** k, angle=0, core=AMB_LT)
band(s, 0, HZ - 0.09, W, 0.18, 0.55)
slit(s, 0, HZ, W, t=0.016)
topbar(s, "VISION KEYNOTE", "2027년 3월 18일 · 서울", "00:00:00")
lab(s, ML, 1.5, CW, "EOSFIELD   PRESENTS", S(CAPS, 9, TXT, spc=9), a="c")
fill_tf(s.shapes.title.text_frame, P("여명 이후", S("light", 150, TXT, spc=-4), a="c", ls=1.0))
lab(s, ML, 4.84, CW, "AFTER  DAWN", S(NUM, 12, TXT, spc=16), a="c")
fill_tf(s.placeholders[1].text_frame, P("이오스필드 비전 키노트 2040 — 궤도에서 바퀴까지, 하나의 빛의 사슬", S("reg", 15, MUT), a="c"))
role = S("reg", 7.5, MUT)
nm = S("semi", 7.5, TXT)
bill = []
for r_, n_ in (("기조연설", "강서윤"), ("궤도 시스템", "한도윤"), ("전력망", "백서진"), ("차량 플랫폼", "문가람"), ("무대 연출", "송미르")):
    bill += [(r_ + "  ", role), (n_ + "        ", nm)]
text(s, ML, 6.8, CW, 0.2, P(bill, a="c"), wrap=False, check=False)
lab(s, ML, 7.03, CW, "2027년 3월 18일 목요일   ·   서울 성수 이오스필드 스테이지   ·   러닝타임 42분", S("reg", 7.5, DIM), a="c")

# ════════════════════════════════════════════════════════════════════
# 02 콜드 오픈 — 거대 숫자 + 바 아래로 잘림
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_WIDE, notes="[04 와이드 · 콜드 오픈] 화면 아래 레터박스 바가 거대 숫자의 밑동을 잘라 내는 쇼피스 원형입니다. 숫자·단위는 각각 별도 텍스트 상자이므로 값을 바꾸면 단위 상자의 가로 위치만 맞추세요. 오른쪽 문장은 3~4줄, 강조 1어절만 앰버.")
ramp(s, 0, 3.7, W, PY1 - 3.7, [(0, AMB, 0.0), (1, AMB, 0.3)])
pool(s, 4.4, PY1, 9.5, 1.9, 0.5)
slit(s, 0, PY1 - 0.01, W, t=0.02)
st_big = S(NUM, 250, TXT, spc=-6)
BASE = 6.86
ytop = BASE - 1.066 * 250 / 72
x0 = 0.78
w8 = text_w("8", st_big) / 72
text(s, x0, ytop, 3.0, 4.8, P("8", st_big, ls=1.0), wrap=False, check=False)
ux = x0 + w8 + 0.06
CAPTOP = BASE - 0.72 * 250 / 72
text(s, ux, CAPTOP - 0.13, 0.8, 0.7, P("분", S("light", 40, TXT)), wrap=False, check=False)
x19 = ux + 0.82
w19 = text_w("19", st_big) / 72
text(s, x19, ytop, 5.0, 4.8, P("19", st_big, ls=1.0), wrap=False, check=False)
text(s, x19 + w19 + 0.06, CAPTOP - 0.13, 0.8, 0.7, P("초", S("light", 40, TXT)), wrap=False, check=False)
RX = 9.15
lab(s, RX, 1.55, 3.2, "SUN  →  EARTH", S(CAPS, 8, MUT, spc=3))
text(s, RX, 1.82, 3.2, 0.45, P("태양을 떠난 빛이 지구에 닿는 시간\n1억 4,960만 km ÷ 초속 29만 9,792km = 499초", S("reg", 9, MUT), ls=1.35))
text(s, RX, 2.62, 3.18, 2.2, P([("그 빛의 절반은 밤에, 또 일부는 구름에 막힌다. 우리는 그 빛을 ", S("reg", 21, TXT)),
                                 ("구름 위에서", S("reg", 21, AMB)), (" 받는다.", S("reg", 21, TXT))], ls=1.35))
wide_chrome(s, "PROLOGUE", "콜드 오픈", "00:01:10", src="주: 1AU(1억 4,960만 km) ÷ 광속(초속 29만 9,792km) = 499초. 이후 장의 수치는 이오스필드 계획·목표치(가상)")

# ════════════════════════════════════════════════════════════════════
# 03 러닝타임 — 목차를 편집 타임라인으로
# ════════════════════════════════════════════════════════════════════
s = scene("PROLOGUE", "러닝타임", "00:02:30", "42분, 세 개의 막.",
          notes="[02 장면 · 러닝타임 목차] 막의 폭은 실제 분량(분)에 비례합니다: 폭 = 분 × (본문 폭 11.33in ÷ 총 42분). 막을 늘리거나 줄이면 눈금·경계 시각·앰버 재생 헤드(현재 위치 02:30)를 함께 옮기세요.")
PM = CW / 42.0
mx = lambda m: ML + m * PM
AG = 0.35
RY = 4.55 + AG
SEG = [("PROLOGUE", "프롤로그", 0, 4, None), ("ACT I", "빛을 붙잡다", 4, 16, "LUMARA 위성군이 고도 1,200km에서\n연중 99%의 시간 동안 발전한다"),
       ("ACT II", "빛을 담다", 16, 27, "DUSKWELL이 2040년 공급량의\n46%를 궤도에서 받는다"),
       ("ACT III", "빛으로 달리다", 27, 40, "ARKEN이 1,000km 전력비를\n1만 4,700원으로 낮춘다"), ("EPILOGUE", "에필로그", 40, 42, None)]
line(s, ML, RY, CR, RY, NEU, 0.75)
for m in range(43):
    major = m % 5 == 0
    line(s, mx(m), RY - (0.13 if major else 0.06), mx(m), RY, NEU if major else HAIR, 0.75)
for code, ko, a, b, desc in SEG:
    act = desc is not None
    box(s, mx(a) + 0.02, RY - 0.025, mx(b) - mx(a) - 0.04, 0.05, fill=TXT if act else NEU)
    line(s, mx(a), RY - 0.32, mx(a), RY + 0.12, NEU, 0.75)
    lab(s, mx(a) + 0.05, RY + 0.12, 1.2, f"{a:02d}:00", S("mono", 7.5, MUT))
    if act:
        ww = mx(b) - mx(a) - 0.2
        x = mx(a) + 0.02
        lab(s, x, 2.28 + AG, ww, code, S(CAPSB, 8, MUT, spc=3))
        lab(s, x, 2.5 + AG, ww, ko, S("light", 24, TXT, spc=-0.6))
        num(s, x - 0.03, 3.02 + AG, ww, str(b - a), "분", 54, 15, ucolor=MUT)
        text(s, x, 4.92 + AG, ww, 0.5, P(desc, S("reg", 10.5, MUT), ls=1.35))
lab(s, ML, 4.92 + AG, 1.0, "프롤로그 4분", S("reg", 8.5, MUT))
lab(s, CR - 1.4, 4.92 + AG, 1.4, "에필로그 2분", S("reg", 8.5, MUT), a="r")
ph = mx(2.5)
line(s, ph, RY - 0.42, ph, RY + 0.1, AMB, 1.25)
box(s, ph - 0.06, RY - 0.5, 0.12, 0.09, fill=AMB, shape="tri", rot=180)
lab(s, ph + 0.08, RY - 0.66, 1.2, "지금 02:30", S("mono", 7.5, AMB))


# ════════════════════════════════════════════════════════════════════
# 막 간지 — 빛기둥(막 번호) × 수평 조리개
# ════════════════════════════════════════════════════════════════════
def act_card(n, en, title, desc, scenes, tc, open_h, wash_h, peak, notes, flood=False):
    s = D.slide(L_ACT, notes)
    roman = ["I", "II", "III"][n - 1]
    if flood:
        ramp(s, 0, PY0, W, PY1 - PY0, [(0, BLK, 1.0), (0.42, AMB_NT, 1.0), (0.74, AMB_DK, 1.0), (1, AMB, 1.0)])
        pool(s, MIDX, PY1, 12, 2.6, 0.55, core=AMB_PALE)
        slit(s, 0, PY1 - 0.012, W, t=0.024)
    else:
        aperture(s, 3.75, open_h, wash_h, peak=peak)
    xs = [3.05 + (i - (n - 1) / 2) * 0.78 for i in range(n)]
    for x in xs:
        pillar(s, x, color=BLK if flood else TXT, wash=not flood, peak=1.0)
    ink, sub = (TXT, MUT)
    text(s, 6.9, 1.5, 5.4, 0.25, P([("ACT " + roman, S(CAPSB, 9, TXT, spc=5)), ("    —    " + en, S(CAPS, 9, MUT, spc=5))]), wrap=False, check=False)
    fill_tf(s.shapes.title.text_frame, P(title, S("light", 64, ink, spc=-2.0), ls=1.0))
    _check_fit(P(title, S("light", 64, ink, spc=-2.0), ls=1.0), 5.43, 1.1, label="act title")
    bp = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    fill_tf(bp.text_frame, P(desc, S("reg", 15, sub), ls=1.4))
    _check_fit(P(desc, S("reg", 15, sub), ls=1.4), 5.1, 0.75, label="act desc")
    sl_ink = BLK if flood else TXT
    sl_sub = AMB_NT if flood else MUT
    sl_hair = AMB_NT if flood else HAIR
    y = 4.72
    line(s, 6.9, y, CR, y, sl_hair, 0.5)
    for no, name, t_ in scenes:
        lab(s, 6.9, y + 0.1, 0.8, no, S("mono", 8, sl_sub))
        lab(s, 7.62, y + 0.06, 3.6, name, S("reg", 12, sl_ink))
        lab(s, CR - 1.2, y + 0.1, 1.2, t_, S("mono", 8, sl_sub), a="r")
        y += 0.38
        line(s, 6.9, y, CR, y, sl_hair, 0.5)
    if flood:   # 빛 웅덩이가 아래 바로 번지지 않게 바를 덮고 크롬을 다시 올린다
        box(s, 0, PY1, W, H - PY1, fill=BLK, name="Letterbox Bottom")
        text(s, CR - 4.3, 7.0, 3.45, 0.2, P("EOSFIELD  ·  VISION 2040", S(CAPS, 7, DIM, spc=2.5), a="r"), wrap=False, check=False)
        text(s, CR - 0.72, 7.0, 0.3, 0.2, P("SC", S("mono", 7.5, DIM)), wrap=False, check=False)
        D.field_box(s.shapes, CR - 0.4, 6.99, 0.4, 0.2, S("mono", 8, MUT))
    topbar(s, "ACT " + roman, title, tc)
    return s


act_card(1, "CAPTURE", "빛을 붙잡다", "구름과 밤이 없는 고도 1,200km에서, 태양광을 연중 99%의 시간 동안 전기로 바꾼다.",
         [("SC.05", "고도 1,200km의 단면", "00:05:40"), ("SC.06", "지지 않는 태양 — 이용률 99%", "00:09:15"), ("SC.07", "발사 계획 — 2035년 누적 120기", "00:12:20")],
         "00:04:00", 0.34, 1.5, 0.5,
         notes="[03 막 · 간지] 빛기둥의 개수가 막 번호입니다(ACT I = 1개). 수평 조리개는 막이 진행될수록 넓어지도록 ACT I 0.34in → ACT II 1.4in → ACT III 화면 전체로 엽니다. 제목·설명은 플레이스홀더, 장면 목록은 이 막에 속한 슬라이드 번호·제목·타임코드로 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 05 궤도 단면 — 다이어그램 쇼피스
# ════════════════════════════════════════════════════════════════════
s = scene("ACT I", "빛을 붙잡다", "00:05:40", "고도 1,200km, 구름 위에서는 해가 지지 않는다.",
          src="주: 고도 축척은 비선형. LUMARA는 여명-황혼 태양동기궤도(가상 설계). 수신 기지 평균 전력밀도 = 25MW ÷ 지름 2.4km 원 면적(4.52km²)\n출처: 이오스필드 궤도시스템실 개념설계 v3(2027.02)",
          notes="[02 장면 · 단면 다이어그램] 고도선 4개(궤도·카르만 선·구름 상한·지표)는 가로 헤어라인, 빔은 사다리꼴 자유형 도형 1개(위→아래 그라디언트)입니다. 위성 위치를 옮기면 빔 꼭짓점과 주석 지시선을 같이 옮기세요. 강조는 빔 하나만 앰버.")
LV = [(2.72, "1,200 KM", "LUMARA 궤도 — 여명-황혼 태양동기", TXT, None), (4.5, "100 KM", "카르만 선 — 우주의 경계", NEU, "dash"),
      (5.42, "12 KM", "구름 상한", NEU, "sysdash"), (6.12, "0 KM", "지표", TXT, None)]
band(s, ML, 5.22, CW, 0.82, 0.26, color=DIM, mid=0.45)
for y, alt, nm_, col, dash in LV:
    line(s, ML, y, CR, y, col, 0.75, dash=dash)
    lab(s, ML, y - 0.25, 1.2, alt, S("mono", 7.5, MUT))
    lab(s, CR - 4.0, y - 0.27, 4.0, nm_, S("reg", 9, MUT), a="r")
SX = 8.05
# 지상 태양광 — 구름에서 끊기는 빛
gp = poly(s, [(2.1, 2.98), (2.62, 2.98), (3.62, 5.42), (3.1, 5.42)])
set_fill(gp, grad=[(0, AMB, 0.22), (0.8, AMB, 0.06), (1, AMB, 0.0)], angle=90)
text(s, 3.75, 4.78, 4.0, 0.4, P([("지상 태양광", S("semi", 9.5, TXT)), ("  밤과 구름에 막혀 이용률 15%", S("reg", 9.5, MUT))]), check=False)
# 궤도 햇빛 — 왼쪽에서 위성으로
ramp(s, 2.3, 2.72 - 0.2, SX - 0.62 - 2.3, 0.4, [(0, AMB, 0.0), (1, AMB, 0.42)], angle=0)
for dy in (-0.12, 0.0, 0.12):
    band(s, ML + 1.2, 2.72 + dy - 0.004, SX - 0.62 - ML - 1.2, 0.008, 0.7, angle=0, core=AMB_LT, mid=0.85)
lab(s, ML, 2.84, 3.4, "SUNLIGHT  1,361 W/m²", S("mono", 7.5, AMB))
# 빔
bm = poly(s, [(SX - 0.05, 2.86), (SX + 0.05, 2.86), (SX + 0.78, 6.12), (SX - 0.78, 6.12)])
set_fill(bm, grad=[(0, AMB_LT, 0.62), (0.55, AMB, 0.24), (1, AMB, 0.1)], angle=90)
slit(s, SX, 2.86, 3.26, peak=0.75, t=0.012, vertical=True)
# 위성
for side in (-1, 1):
    px = SX + 0.1 if side > 0 else SX - 0.1 - 0.95
    box(s, px, 2.72 - 0.055, 0.95, 0.11, fill=AMB_DK)
    for k in range(1, 6):
        line(s, px + k * 0.95 / 6, 2.72 - 0.055, px + k * 0.95 / 6, 2.72 + 0.055, BLK, 0.5)
box(s, SX - 0.1, 2.72 - 0.1, 0.2, 0.2, fill=TXT)
# 수신 기지
for k in range(17):
    xx = SX - 0.72 + k * 0.09
    line(s, xx, 6.12, xx, 6.04, AMB_LT, 0.75)
# 주석
AX = 9.25
line(s, SX + 1.1, 2.72, AX - 0.08, 2.2, NEU, 0.5)
text(s, AX, 1.98, 3.1, 0.6, [P("LUMARA 위성 1기", S("semi", 11, TXT)), P("태양전지 날개 폭 1.1km · 지상 수전 25MW", S("reg", 9, MUT), ls=1.3)], check=False)
line(s, SX + 0.42, 4.25, AX - 0.08, 4.0, NEU, 0.5)
text(s, AX, 3.78, 3.1, 0.75, [P("5.8GHz 마이크로파 빔", S("semi", 11, AMB)), P("지상 평균 5.5W/m² — 한낮 햇빛의 1/180", S("reg", 9, MUT), ls=1.3)], check=False)
line(s, SX + 0.8, 6.02, AX - 0.08, 5.82, NEU, 0.5)
text(s, AX, 5.62, 3.1, 0.4, [P("수신 기지 지름 2.4km", S("semi", 11, TXT))], check=False)

# ════════════════════════════════════════════════════════════════════
# 06 이용률 99% — 거대 숫자 + 크롭
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_WIDE, notes="[04 와이드 · 빅 넘버 크롭] 300pt 숫자의 밑동을 아래 레터박스 바가 잘라 냅니다(바는 맨 위 레이어의 검정 사각형). 숫자를 바꾸면 오른쪽 비교 막대의 길이 = 값 × 3.9in ÷ 100으로 맞추세요. 비교 막대는 앰버 1개 + 중립 회색 1개만.")
ramp(s, 0, 3.4, 8.6, PY1 - 3.4, [(0, AMB, 0.0), (1, AMB, 0.26)])
pool(s, 3.6, PY1, 8.2, 1.7, 0.5)
slit(s, 0, PY1 - 0.01, 8.6, t=0.02)
st99 = S(NUM, 330, TXT, spc=-10)
B99 = 6.95
text(s, 0.55, B99 - 1.066 * 330 / 72, 6.6, 6.2, P("99", st99, ls=1.0), wrap=False, check=False)
w99 = text_w("99", st99) / 72
lab(s, 0.55 + w99 + 0.05, B99 - 0.72 * 330 / 72 - 0.2, 1.4, "%", S(NUM, 72, MUT))
RX = 8.75
text(s, RX, 1.45, 3.6, 1.2, P("궤도의 태양은\n지지 않는다.", S("reg", 32, TXT, spc=-0.8), ls=1.12))
lab(s, RX, 2.86, 3.6, "LUMARA 궤도 이용률 · 연간 시간 기준", S("reg", 9, MUT))
for i, (nm_, v, col) in enumerate((("궤도 · LUMARA", 99, AMB), ("지상 · 서울 태양광", 15, NEU))):
    y = 3.45 + i * 0.62
    lab(s, RX, y, 2.4, nm_, S("reg", 10, TXT if i == 0 else MUT))
    box(s, RX, y + 0.27, 3.5 * v / 100, 0.05, fill=col)
    lab(s, RX + 3.5 * v / 100 + 0.08, y + 0.16, 0.8, f"{v}%", S("mono", 9, AMB if i == 0 else MUT))
text(s, RX, 4.95, 3.55, 1.0, P([("하루로 환산하면 ", S("reg", 13, MUT)), ("23.8시간", S("semi", 13, TXT)),
                                 (" 대 ", S("reg", 13, MUT)), ("3.6시간", S("semi", 13, TXT)), (". 같은 패널이 여섯 배 넘게 일한다.", S("reg", 13, MUT))], ls=1.4))
wide_chrome(s, "ACT I", "빛을 붙잡다", "00:09:15", src="주: 이용률 = 연간 실제 발전량 ÷ (설비용량 × 8,760시간). 궤도 99%는 설계 목표, 지상 15%는 서울 지역 태양광 평균 가정\n출처: 이오스필드 궤도시스템실(가상)")

# ════════════════════════════════════════════════════════════════════
# 07 발사 계획 — 세로 막대(네이티브) + 스포트라이트
# ════════════════════════════════════════════════════════════════════
s = scene("ACT I", "빛을 붙잡다", "00:12:20", "2028년 1기에서, 2035년 누적 120기로.",
          src="주: 연간 발사 기수(계획). 위성 1기 = 지상 수전 25MW → 누적 120기 = 3.0GW. Σ는 연말 누적\n출처: 이오스필드 궤도사업부 발사 계획(2027.02, 가상)",
          notes="[02 장면 · 세로 막대 + 거대 숫자] 막대는 네이티브 차트입니다(우클릭 > 데이터 편집). 강조 막대 1개만 앰버, 나머지 #4A4A4E. 뒤의 빛기둥(스포트라이트)과 아래 Σ 누적 라벨은 도형이라 강조 연도를 바꾸면 함께 옮기세요.")
CX, CY, CWd, CH = ML, 2.15, CW, 4.15
PL = (0.0, 0.1, 1.0, 0.78)
VMAX = 32
GAP = 67
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 8, GAP, VMAX)
ramp(s, cc(7) - 0.6, PY0 + 0.02, 1.2, PY + PH - PY0 - 0.02, [(0, AMB, 0.0), (1, AMB, 0.2)])
slit(s, cc(7), PY0 + 0.02, PY + PH - PY0 - 0.02, peak=0.35, t=0.01, vertical=True)
cd = CategoryChartData()
cd.categories = [str(y) for y in LAUNCH_YRS]
cd.add_series("연간 발사 기수", LAUNCH, number_format="0")
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 12, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 12, line=NEU, lw=0.75)
pl = ch.plots[0]
pl.gap_width = GAP
ser = pl.series[0]
fill_of(ser.format, NEU)
fill_of(ser.points[7].format, AMB)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = "0", False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.name = Pt(15), rgb(TXT), "Pretendard SemiBold"
pdl = ser.points[7].data_label
pdl.font.size, pdl.font.color.rgb, pdl.font.name = Pt(15), rgb(AMB), "Pretendard SemiBold"
pdl.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
for i, c_ in enumerate(CUM):
    lab(s, cc(i) - 0.5, 6.2, 1.0, f"Σ {c_}", S("mono", 8, AMB if i == 7 else DIM), a="c")
num(s, ML - 0.04, 2.25, 4.6, "120", "기", 104, 28, color=TXT, ucolor=MUT)
lab(s, ML, 3.86, 4.2, f"2035년 누적 · 지상 수전 {GW2035:.1f}GW", S("reg", 11, MUT))

act_card(2, "STORE", "빛을 담다", "궤도에서 내려온 전력을 수신·저장해, 해가 진 뒤에도 같은 값으로 공급한다.",
         [("SC.09", "햇빛 100 중 21.4가 바퀴에 닿는다", "00:17:30"), ("SC.10", "2040년 공급 구성 — 궤도 46%", "00:21:45"), ("SC.11", "2034년, 단가 교차", "00:24:10")],
         "00:16:00", 1.4, 3.2, 0.6,
         notes="[03 막 · 간지 — ACT II] ACT I과 같은 원형이며 빛기둥 2개, 조리개 1.4in로 한 단계 더 열렸습니다. 제목·설명은 플레이스홀더, 장면 목록은 실제 슬라이드에 맞게 고치세요.")

# ════════════════════════════════════════════════════════════════════
# 09 에너지 사슬 — 스토리보드 프로세스 + 손실 리본
# ════════════════════════════════════════════════════════════════════
s = scene("ACT II", "빛을 담다", "00:17:30", f"햇빛 100 중 {IDXR[-1]}가 바퀴에 닿는다.",
          src="주: 단계 효율은 2031년 상용 설계 목표. 송신 = 직류→마이크로파 변환 × 빔 수집 × 렉테나 정류. 지수는 누적 곱(100 × 0.34 × 0.72 × 0.92 × 0.95)\n출처: 이오스필드 시스템엔지니어링실(가상)",
          notes="[02 장면 · 스토리보드 4컷] 컷은 2.39:1 프레임 4개, 안의 그림은 모두 네이티브 도형입니다. 아래 리본의 두께 = 누적 지수 × 0.7in ÷ 100이므로 효율을 바꾸면 리본 꼭짓점(자유형 도형)도 다시 그리세요. 마지막 컷만 앰버 테두리.")
FW, FG = 2.55, (CW - 4 * 2.55) / 3
FH = FW / 2.39
FY = 2.48


def fx(i):
    return ML + i * (FW + FG)


for i, (nm_, desc, e) in enumerate(EFF):
    x = fx(i)
    last = i == 3
    lab(s, x, FY - 0.32, 0.7, f"SC.0{i+1}", S("mono", 8, AMB if last else MUT))
    lab(s, x + 0.62, FY - 0.36, 1.6, nm_, S("reg", 13, TXT))
    box(s, x, FY, FW, FH, fill=SURF, line=AMB if last else NEU, lw=1.0 if last else 0.5)
    cy_ = FY + FH / 2
    if i == 0:      # 포집: 왼쪽에서 들어오는 햇빛 → 패널
        ramp(s, x + 0.04, cy_ - 0.28, 1.5, 0.56, [(0, AMB, 0.0), (1, AMB, 0.5)], angle=0)
        for dy in (-0.18, -0.06, 0.06, 0.18):
            band(s, x + 0.3, cy_ + dy - 0.003, 1.24, 0.006, 0.8, angle=0, core=AMB_LT, mid=0.9)
        box(s, x + 1.56, FY + 0.14, 0.06, FH - 0.28, fill=TXT)
        box(s, x + 1.66, cy_ - 0.07, 0.14, 0.14, fill=NEU)
        line(s, x + 1.8, cy_, x + 2.3, cy_, NEU, 0.5)
    elif i == 1:    # 송신: 위→아래 빔
        b2 = poly(s, [(x + FW / 2 - 0.03, FY + 0.16), (x + FW / 2 + 0.03, FY + 0.16), (x + FW / 2 + 0.42, FY + FH - 0.14), (x + FW / 2 - 0.42, FY + FH - 0.14)])
        set_fill(b2, grad=[(0, AMB_LT, 0.7), (1, AMB, 0.12)], angle=90)
        box(s, x + FW / 2 - 0.3, FY + 0.12, 0.6, 0.05, fill=AMB_DK)
        box(s, x + FW / 2 - 0.05, FY + 0.1, 0.1, 0.09, fill=TXT)
        line(s, x + 0.3, FY + FH - 0.14, x + FW - 0.3, FY + FH - 0.14, TXT, 0.75)
    elif i == 2:    # 저장: 셀 격자, 채움 92%
        cols, rows_ = 8, 3
        cw_, chh = 0.2, 0.17
        gx = x + (FW - (cols * cw_ + (cols - 1) * 0.05)) / 2
        gy = FY + (FH - (rows_ * chh + (rows_ - 1) * 0.05)) / 2
        filled = round(cols * rows_ * 0.92)
        k = 0
        for r_ in range(rows_ - 1, -1, -1):
            for c_ in range(cols):
                on = k < filled
                box(s, gx + c_ * (cw_ + 0.05), gy + r_ * (chh + 0.05), cw_, chh, fill=AMB_DK if on else None, line=None if on else NEU, lw=0.5)
                k += 1
    else:           # 충전·주행: 차체 + 빛의 궤적
        for k, dy in enumerate((-0.12, -0.04, 0.04)):
            band(s, x + 0.12, cy_ + dy - 0.003, 1.1, 0.006, 0.85 - k * 0.2, angle=0, core=AMB_LT, mid=0.95)
        body = poly(s, [(x + 1.15, cy_ + 0.12), (x + 1.3, cy_ - 0.1), (x + 1.75, cy_ - 0.16), (x + 2.25, cy_ - 0.05), (x + 2.32, cy_ + 0.12)])
        set_fill(body, TXT)
        for wx in (x + 1.36, x + 2.08):
            box(s, wx, cy_ + 0.06, 0.17, 0.17, fill=BLK, line=TXT, lw=1.0, shape="oval")
        line(s, x + 0.1, cy_ + 0.235, x + FW - 0.1, cy_ + 0.235, NEU, 0.5)
    if i < 3:
        line(s, x + FW + 0.06, cy_, x + FW + FG - 0.06, cy_, MUT, 0.75, tail="triangle")
    num(s, x - 0.02, FY + FH + 0.14, 1.6, f"{round(e*100)}", "%", 34, 14, color=TXT, ucolor=MUT)
    lab(s, x, FY + FH + 0.74, FW, desc, S("reg", 10, MUT))
# 손실 리본
RB_C = 5.45
RB_K = 0.7 / 100
xs_ = [ML] + [fx(i) + FW / 2 for i in range(4)] + [CR]
hs_ = IDX
top, bot = [], []
for i in range(5):
    h_ = hs_[i] * RB_K
    top += [(xs_[i], RB_C - h_ / 2), (xs_[i + 1], RB_C - h_ / 2)]
    bot += [(xs_[i], RB_C + h_ / 2), (xs_[i + 1], RB_C + h_ / 2)]
rb = poly(s, top + bot[::-1])
set_fill(rb, grad=[(0, AMB, 0.22), (1, AMB, 0.9)], angle=0)
lab(s, ML, RB_C - 0.58, 1.4, "햇빛 100", S("mono", 8, MUT))
for i in range(1, 4):
    lab(s, xs_[i] + 0.06, RB_C - hs_[i] * RB_K / 2 - 0.24, 0.8, f"{IDXR[i]:.1f}", S("mono", 8, MUT))
num(s, CR - 2.4, RB_C - 0.98, 2.4, f"{IDXR[4]}", "", 40, 10, color=AMB, a="r")

# ════════════════════════════════════════════════════════════════════
# 10 공급 구성 — 도넛(네이티브)
# ════════════════════════════════════════════════════════════════════
s = scene("ACT II", "빛을 담다", "00:21:45", f"2040년, 전력망의 {SHARE[0]}%는 궤도에서 온다.",
          src=f"주: DUSKWELL 연간 공급량, 2040 목표. 궤도 = LUMARA {SAT2040}기 × {SAT_MW}MW = {GW2040:.1f}GW × 8,760시간 × 이용률 99%\n출처: 이오스필드 전력사업부 장기 수급 계획(가상)",
          notes="[02 장면 · 도넛 + 원장] 도넛은 네이티브 차트(조각 3개 이하), 가운데 숫자와 오른쪽 원장은 텍스트입니다. 데이터 편집에서 TWh를 바꾸면 비중(%)과 가운데 숫자를 같이 고치세요. 강조 조각 1개만 앰버.")
DX, DY, DS = 1.15, 2.18, 4.15
cd = CategoryChartData()
cd.categories = [n for n, _, _ in MIX]
cd.add_series("2040 공급량(TWh)", [v for _, v, _ in MIX], number_format="0.0")
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DS), E(DS), cd)
ch = gf.chart
DPL = (0.04, 0.04, 0.92, 0.92)
chart_base(ch, 10, MUT, plot_layout=DPL)
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
hs = dn.find(qn("c:holeSize"))
if hs is None:
    hs = etree.SubElement(dn, qn("c:holeSize"))
hs.set("val", "74")
fa = dn.find(qn("c:firstSliceAng"))
if fa is None:
    fa = etree.Element(qn("c:firstSliceAng"))
    hs.addprevious(fa)
fa.set("val", "0")
sr = ch.plots[0].series[0]
for i, (_, _, col) in enumerate(MIX):
    fill_of(sr.points[i].format, col, line=BLK, lw=2.5)
chart_fonts(ch)
ccx, ccy = DX + DS / 2, DY + DS / 2
num(s, ccx - 1.5, ccy - 0.92, 3.0, str(SHARE[0]), "%", 80, 30, color=AMB, a="c")
lab(s, ccx - 1.5, ccy + 0.42, 3.0, "궤도 · LUMARA", S("reg", 10, MUT), a="c")
RX = 6.75
lab(s, RX, 2.3, 5.5, "DUSKWELL 연간 공급량 · 2040 목표", S("reg", 10, MUT))
num(s, RX - 0.03, 2.55, 4.5, f"{TOTAL_TWH}", " TWh", 56, 18, color=TXT, ucolor=MUT)
y = 3.82
line(s, RX, y, CR, y, NEU, 0.75)
for (nm_, v, col), sh in zip(MIX, SHARE):
    box(s, RX, y + 0.2, 0.14, 0.14, fill=col, line=NEU if col == DEEP else None, lw=0.5)
    lab(s, RX + 0.3, y + 0.12, 3.2, nm_, S("reg", 13, TXT if col == AMB else MUT))
    lab(s, CR - 2.6, y + 0.12, 1.4, f"{v:.1f} TWh", S("mono", 10, MUT), a="r")
    lab(s, CR - 1.0, y + 0.06, 1.0, f"{sh}%", S(NUM, 18, AMB if col == AMB else TXT), a="r")
    y += 0.56
    line(s, RX, y, CR, y, HAIR, 0.5)
lab(s, RX, 5.68, 5.6, f"{GW2040:.1f}GW × 8,760h × 0.99 = {ORBIT_TWH}TWh", S("mono", 8.5, DIM))

# ════════════════════════════════════════════════════════════════════
# 11 히어로 라인 — 단가 교차(네이티브 면적+선 콤보)
# ════════════════════════════════════════════════════════════════════
s = scene("ACT II", "빛을 담다", "00:24:10", f"{CROSS}년, 궤도 전력이 지상 계통보다 싸진다.",
          src="주: 원/kWh, 2027년 불변가격. LUMARA = 위성·발사·수신 기지 감가상각 포함 지상 인도 단가(계획), 계통 = 산업용 평균 판매단가 전망\n출처: 이오스필드 전략실 단가 모델 v5(가상)",
          notes="[02 장면 · 히어로 라인] 면적(12%)·선 두 계열이 같은 값을 쓰는 콤보 차트입니다 — 데이터 편집에서 B·C열을 함께 고치세요. 교차 연도의 빛기둥, 끝점 마커, 71원 거대 숫자는 도형이며 위치 = 플롯 좌표로 계산되어 있습니다.")
CX, CY, CWd, CH = 0.75, 2.05, W - 1.5, 4.35
PL = (0.03, 0.06, 0.8, 0.84)
YMAX = 450
cd = CategoryChartData()
cd.categories = [str(y) for y in COST_YRS]
cd.add_series("LUMARA(면적)", COST_LUM, number_format="0")
cd.add_series("LUMARA 궤도 전력", COST_LUM, number_format="0")
cd.add_series("지상 계통 평균", COST_GRID, number_format="0")
X_, Y_, W_, H_ = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X_ + W_ * i / (len(COST_YRS) - 1)
py_ = lambda v: Y_ + H_ * (1 - v / YMAX)
ic = COST_YRS.index(CROSS)
ramp(s, px_(ic) - 0.55, 2.15, 1.1, Y_ + H_ - 2.15, [(0, AMB, 0.0), (1, AMB, 0.16)])
slit(s, px_(ic), 2.62, Y_ + H_ - 2.62, peak=0.4, t=0.01, vertical=True)
gf = s.shapes.add_chart(XL_CHART_TYPE.AREA, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 11, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = YMAX, 0
axis_style(ch.category_axis, MUT, 11, line=NEU, lw=0.75)
sa = ch.plots[0].series[0]
fill_of(sa.format, AMB)
sp = sa._element.find(qn("c:spPr"))
sp.replace(sp.find(qn("a:solidFill")), _gradfill([(0, AMB, 0.12), (1, AMB, 0.0)], 90))
fill_of(ch.plots[0].series[1].format, None, line=AMB, lw=2.25)
fill_of(ch.plots[0].series[2].format, None, line=NEU, lw=1.5)
pa = ch._chartSpace.find(".//" + qn("c:plotArea"))
ac = pa.find(qn("c:areaChart"))
allser = ac.findall(qn("c:ser"))
lc = etree.Element(qn("c:lineChart"))
etree.SubElement(lc, qn("c:grouping")).set("val", "standard")
etree.SubElement(lc, qn("c:varyColors")).set("val", "0")
for ser2 in allser[1:]:
    ac.remove(ser2)
    sp2 = ser2.find(qn("c:spPr"))
    mk = etree.Element(qn("c:marker"))
    etree.SubElement(mk, qn("c:symbol")).set("val", "none")
    sp2.addnext(mk)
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
for cb in pa.iter(qn("c:crossBetween")):
    cb.set("val", "midCat")
chart_fonts(ch)


def mark(x, y, col, d=0.11):
    box(s, x - d / 2, y - d / 2, d, d, fill=col, line=BLK, lw=1.5, shape="oval")


for i in (0, ic, len(COST_YRS) - 1):
    mark(px_(i), py_(COST_GRID[i]), NEU)
    mark(px_(i), py_(COST_LUM[i]), AMB)
lab(s, px_(0) + 0.12, py_(COST_LUM[0]) - 0.12, 1.2, f"{COST_LUM[0]}원", S("semi", 13, TXT))
lab(s, px_(0) + 0.12, py_(COST_GRID[0]) - 0.38, 1.4, f"{COST_GRID[0]}원", S("reg", 11, MUT))
lab(s, px_(2) + 0.1, py_(COST_LUM[2]) - 0.42, 2.6, "LUMARA 궤도 전력", S("semi", 11, AMB))
lab(s, px_(5) + 0.05, py_(COST_GRID[5]) - 0.36, 2.0, "지상 계통 평균", S("reg", 11, MUT))
text(s, px_(ic) - 1.3, 2.12, 2.6, 0.5, [P(f"{CROSS}  교차", S("mono", 8.5, AMB), a="c"),
                                              P(f"{COST_LUM[ic]}원 < {COST_GRID[ic]}원", S("reg", 10, TXT), a="c")], check=False)
lab(s, px_(10) + 0.14, py_(COST_GRID[10]) - 0.12, 1.4, f"{COST_GRID[10]}원", S("reg", 11, MUT))
EX = px_(10)
num(s, CR - 3.2, 2.4, 3.25, f"{COST_LUM[-1]}", "원", 96, 28, color=AMB, ucolor=AMB, a="r")
lab(s, CR - 3.2, 3.9, 3.25, "2040년 LUMARA 지상 인도 단가 / kWh", S("reg", 10, MUT), a="r")
lab(s, CR - 3.2, 4.14, 3.25, f"계통 평균보다 {CHEAPER}% 싸다 · 2030년 대비 −{DROP}%", S("reg", 10, TXT), a="r")
line(s, EX, py_(COST_LUM[-1]) - 0.1, EX, 4.45, AMB, 0.75, dash="sysdash")

# ════════════════════════════════════════════════════════════════════
# 12 한 문장 — 인터타이틀
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_WIDE, notes="[04 와이드 · 한 문장] 무성영화의 인터타이틀처럼 한 문장만 둡니다. 2줄 이내, 두 번째 줄의 핵심 구절만 앰버. 아래 광선은 문장 시작점에서 출발해 화면 오른쪽 밖으로 빠져나가도록 길이를 유지하세요.")
text(s, ML, 2.3, CW, 2.2, [P("우리는 연료를 태우지 않는다.", S("light", 58, TXT, spc=-2.0), ls=1.08),
                           P("빛을 옮긴다.", S("light", 58, AMB, spc=-2.0), ls=1.08)])
LY = 4.78
band(s, ML, LY - 0.35, W - ML, 0.7, 0.16)
ramp(s, ML, LY - 0.01, W - ML, 0.02, [(0, AMB_PALE, 1.0), (0.55, AMB, 0.7), (1, AMB, 0.0)], angle=0)
box(s, ML - 0.03, LY - 0.03, 0.06, 0.06, fill=AMB_PALE, shape="oval")
lab(s, ML, LY + 0.22, 6, "ACT II 마지막 장면  —  다음 막: 빛으로 달리다", S("reg", 10, MUT))
wide_chrome(s, "ACT II", "빛을 담다", "00:26:30")

act_card(3, "DRIVE", "빛으로 달리다", "궤도의 전력으로 달리는 차는 같은 거리를 4.5분의 1의 전력비로 간다.",
         [("SC.14", "1,000km 전력비 — 4.5분의 1", "00:28:40"), ("SC.16", "2040년까지의 편집선", "00:34:20"), ("SC.17", "세 개의 기계, 18.6조 원", "00:37:30")],
         "00:27:00", 0, 0, 0, flood=True,
         notes="[03 막 · 간지 — 풀 오픈] 마지막 막에서 조리개가 화면 전체로 열립니다: 화면 영역이 검정→앰버 그라디언트로 차고, 빛기둥 3개는 검정 실루엣이 됩니다. 아래쪽 장면 목록은 밝은 면 위라 검정 글자를 씁니다.")

# ════════════════════════════════════════════════════════════════════
# 14 분할 화면 — 비교
# ════════════════════════════════════════════════════════════════════
s = scene("ACT III", "빛으로 달리다", "00:28:40", f"1,000km를 달리는 전력비, {RATIO}분의 1.",
          src=f"주: 2035년 기준. 1,000km 전력비 = 1,000 ÷ kWh당 주행 × kWh당 단가. ARKEN 충전 단가 = 2035년 LUMARA 인도 단가 {ARK_WON}원\n출처: 이오스필드 차량플랫폼실(가상)",
          notes="[02 장면 · 분할 화면 비교] 두 패널을 상자로 나누지 않고, 가운데 세로 광선 하나로 화면을 가릅니다. 오른쪽(결과)만 앰버 숫자. 행을 추가할 때는 좌우 같은 높이에 같은 항목을 두세요.")
slit(s, MIDX, 2.2, 4.1, peak=1.0, t=0.016, vertical=True)
pool(s, MIDX, 4.25, 4.2, 4.6, 0.2)
SPL = [("10→80% 충전", "26분", "9분"), ("kWh당 주행", f"{EV_KMKWH}km", f"{ARK_KMKWH}km"),
       ("kWh당 충전 단가", f"{EV_WON}원", f"{ARK_WON}원"), ("1회 충전 주행", "480km", f"{ARK_RANGE}km")]
for side, (x, kicker, val, colr) in enumerate(((ML, "2026  ·  표준 전기차 + 계통 급속충전", N(EV_1000), TXT),
                                               (MIDX + 0.62, "2035  ·  ARKEN-1 + DUSKWELL 충전", N(ARK_1000), AMB))):
    ww = 4.7
    lab(s, x, 2.32, ww, kicker, S("reg", 10, MUT))
    num(s, x - 0.04, 2.55, ww, val, "원", 84, 24, color=colr, ucolor=colr if side else MUT)
    lab(s, x, 3.95, ww, "1,000km 전력비", S("reg", 11, MUT))
    y = 4.42
    line(s, x, y, x + ww, y, NEU, 0.75)
    for k, (lbl, a_, b_) in enumerate(SPL):
        lab(s, x, y + 0.12, 2.4, lbl, S("reg", 11, MUT))
        lab(s, x + ww - 2.0, y + 0.07, 2.0, b_ if side else a_, S("semi" if side else "reg", 15, TXT), a="r")
        y += 0.42
        line(s, x, y, x + ww, y, HAIR, 0.5)

# ════════════════════════════════════════════════════════════════════
# 15 자막 인용 — 장면 + 자막
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_WIDE, notes="[04 와이드 · 자막 인용] 인용문을 영화 자막처럼 화면 아래 가운데에 둡니다(24pt, 2줄 이내). 위쪽 장면은 하늘 그라디언트·지평선 광선·수신 기지 불빛(작은 원) 도형이며, 사진으로 바꿀 때는 이 묶음을 지우고 화면 영역(13.33×5.58in)에 맞춰 넣으세요.")
QH = 4.2
ramp(s, 0, PY0, W, QH - PY0, [(0, BLK, 1.0), (0.6, AMB_NT, 1.0), (1, AMB_DD, 1.0)])
pool(s, 9.2, QH, 9.0, 1.4, 0.55)
slit(s, 0, QH, W, t=0.014)
ramp(s, 0, QH, W, PY1 - QH, [(0, BLK, 0.6), (0.3, BLK, 1.0), (1, BLK, 1.0)])
for k in range(1, 7):
    yy = QH + 0.05 * k ** 1.5
    ww = 3.2 + 0.7 * k
    band(s, 9.2 - ww / 2, yy - 0.003, ww, 0.006, 0.5 * 0.75 ** k, angle=0, core=AMB_LT)
import random as _r
_r.seed(7)
for k in range(46):
    xx = 6.4 + _r.random() * 5.6
    d = 0.018 + _r.random() * 0.03
    box(s, xx, QH - 0.05 - _r.random() * 0.05, d, d, fill=AMB_PALE if _r.random() > 0.6 else AMB_LT, shape="oval")
line(s, 3.1, QH, 3.1, QH - 1.15, NEU, 0.75)
line(s, 3.02, QH, 3.1, QH - 1.15, NEU, 0.5)
line(s, 3.18, QH, 3.1, QH - 1.15, NEU, 0.5)
box(s, 3.08, QH - 1.21, 0.04, 0.04, fill=AMB, shape="oval")
text(s, ML, 5.15, CW, 1.12, [P("우리가 파는 것은 차도, 위성도 아닙니다.", S("reg", 24, TXT, spc=-0.3), a="c", ls=1.3),
                           P("해가 지지 않는 시간입니다.", S("reg", 24, TXT, spc=-0.3), a="c", ls=1.3)])
lab(s, ML, 6.72, CW, "강서윤  —  이오스필드 창업자·CEO, 2026년 주주 서한", S("reg", 9, MUT), a="c")
wide_chrome(s, "ACT III", "빛으로 달리다", "00:32:05", sc_label=False)

# ════════════════════════════════════════════════════════════════════
# 16 편집 타임라인 — 로드맵
# ════════════════════════════════════════════════════════════════════
s = scene("ACT III", "빛으로 달리다", "00:34:20", "세 개의 트랙이 2040년, 한 장면에서 만난다.",
          src="주: 클립 길이 = 추진 구간. 앰버 테두리 = 2040 목표. 점선 = SC.11 단가 교차(2034). 재생 헤드 = 발표 시점(2027.03)\n출처: 이오스필드 VISION 2040 실행 계획(가상)",
          notes="[02 장면 · 편집 타임라인 로드맵] 영상 편집기의 트랙 문법입니다. 1년 = 0.699in, 클립 x = 2.55 + (시작 연도 − 2027) × 0.699. 클립을 옮기거나 늘릴 때 이 식으로 맞추고, 앰버 테두리는 각 트랙의 최종 목표 클립에만 씁니다.")
TX0, TX1 = 2.55, CR
YR = (TX1 - TX0) / 14
xo = lambda yv: TX0 + (yv - 2027) * YR
RY = 2.42
line(s, TX0, RY, TX1, RY, NEU, 0.75)
for yv in range(2027, 2041):
    line(s, xo(yv), RY - 0.12, xo(yv), RY, NEU, 0.75)
    for q in (0.25, 0.5, 0.75):
        line(s, xo(yv + q), RY - 0.05, xo(yv + q), RY, HAIR, 0.5)
    lab(s, xo(yv) + 0.04, RY - 0.3, 0.6, str(yv), S("mono", 7.5, MUT))
TRK = [("V1", "궤도", "LUMARA", [(2028.0, 2029.25, "LUMARA-1", "2028.03 발사"), (2029.25, 2031.0, "1차 군집 12기", "2030 · 300MW"),
                                (2031.0, 2036.0, "상용 확장", f"2035 · {CUM[-1]}기 · {GW2035:.1f}GW"), (2036.0, 2041.0, "2차 확장", f"2040 · {SAT2040}기 · {GW2040:.1f}GW")]),
       ("V2", "전력망", "DUSKWELL", [(2027.25, 2029.5, "파일럿 저장소", "1GWh · 2027"), (2029.5, 2032.0, "수신 기지 3곳", "2031 · 3.6GW 수전"),
                                    (2032.0, 2036.0, "전국망 연결", "2035 · 저장 24GWh"), (2036.0, 2041.0, f"연 공급 {TOTAL_TWH}TWh", f"2040 · 궤도 {SHARE[0]}%")]),
       ("V3", "지상", "ARKEN", [(2027.0, 2031.0, "플랫폼 개발", f"{ARK_PACK}kWh 팩 · 2029 시험"), (2031.0, 2033.0, "ARKEN-1 출시", "2031.09"),
                               (2033.0, 2036.0, f"누적 {ARK_2035}만 대", "2035"), (2036.0, 2041.0, f"누적 {ARK_2040}만 대", "2040")])]
TY0, TH_, TG = 2.62, 0.95, 0.1
for t_i, (code, ko, en, clips) in enumerate(TRK):
    ty = TY0 + t_i * (TH_ + TG)
    box(s, ML, ty, TX0 - ML - 0.12, TH_, fill=SURF)
    lab(s, ML + 0.12, ty + 0.18, 0.5, code, S("mono", 8, MUT))
    lab(s, ML + 0.12, ty + 0.44, 1.3, ko, S("reg", 13, TXT))
    lab(s, ML + 0.55, ty + 0.19, 1.0, en, S(CAPS, 6.5, DIM, spc=1.5))
    line(s, TX0, ty + TH_, TX1, ty + TH_, HAIR, 0.5)
    for k, (a, b, nm_, sub) in enumerate(clips):
        key = k == len(clips) - 1
        cx0, cw0 = xo(a) + 0.025, xo(b) - xo(a) - 0.05
        box(s, cx0, ty + 0.1, cw0, TH_ - 0.2, fill=DEEP if not key else AMB_NT, line=AMB if key else NEU, lw=1.0 if key else 0.5)
        text(s, cx0 + 0.07, ty + 0.24, cw0 - 0.12, 0.25, P(nm_, S("semi" if key else "reg", 9, AMB if key else TXT)), wrap=False, check=False)
        text(s, cx0 + 0.07, ty + 0.52, cw0 - 0.12, 0.2, P(sub, S("mono", 7, MUT)), wrap=False, check=False)
TB = TY0 + 3 * (TH_ + TG) - TG
line(s, xo(2034), RY, xo(2034), TB + 0.1, MUT, 0.75, dash="sysdash")
lab(s, xo(2034) + 0.06, TB + 0.06, 2.4, "2034 단가 교차 · SC.11", S("mono", 7.5, MUT))
PHX = xo(2027.2)
line(s, PHX, RY - 0.05, PHX, TB + 0.1, TXT, 1.25)
box(s, PHX - 0.07, RY - 0.14, 0.14, 0.1, fill=TXT, shape="tri", rot=180)
lab(s, PHX + 0.06, TB + 0.06, 1.6, "지금 · 2027.03", S("mono", 7.5, TXT))

# ════════════════════════════════════════════════════════════════════
# 17 사양 표 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s = scene("ACT III", "빛으로 달리다", "00:37:30", f"세 개의 기계, {INV_TOTAL}조 원의 한 사슬.",
          src="주: 목표치는 VISION 2040 실행 계획 기준, 투자는 2027–2040 누적 설비·개발 투자(명목)\n출처: 이오스필드 재무실(가상)",
          notes="[02 장면 · 사양 표] 네이티브 표입니다(셀 채움 없음, 헤어라인만). 첫 열은 항목, 나머지 세 열은 사업. 마지막 행(투자)은 Manrope 숫자로 키우고, 합계는 표 아래 한 줄로 둡니다. 행을 늘리면 행 높이 0.46in를 유지하세요.")
cols = [2.1, 3.05, 3.05, 3.133]
rows = [0.66] + [0.44] * 5 + [0.6]
tb = Table(s, ML, 2.18, cols, rows)
hdr = [("", ""), ("LUMARA", "궤도 · 포집"), ("DUSKWELL", "전력망 · 저장"), ("ARKEN", "지상 · 이동")]
for c, (en, ko) in enumerate(hdr):
    if en:
        tb.cell(0, c, [P(en, S(CAPSB, 10, TXT, spc=3)), P(ko, S("reg", 9, MUT))], anchor="b", ml=0, mb=0.08, check=False)
    else:
        tb.cell(0, c, P("항목", S("reg", 9, MUT)), anchor="b", ml=0, mb=0.08)
body_rows = [("첫 가동", "2028 실증 위성 1기", "2027 파일럿 저장소 1GWh", "2031 ARKEN-1 출시"),
             ("단위 규모", f"위성 1기 {SAT_MW}MW", "수신 기지 1곳 1.2GW", f"차량 1대 {ARK_PACK}kWh"),
             ("2035 목표", f"{CUM[-1]}기 · {GW2035:.1f}GW", "저장 24GWh", f"누적 {ARK_2035}만 대"),
             ("2040 목표", f"{SAT2040}기 · {GW2040:.1f}GW", f"연 공급 {TOTAL_TWH}TWh", f"누적 {ARK_2040}만 대"),
             ("핵심 수치", "이용률 99%", "왕복 효율 92%", f"1,000km 전력비 {N(ARK_1000)}원")]
for r, row in enumerate(body_rows, start=1):
    for c, v in enumerate(row):
        tb.cell(r, c, P(v, S("reg", 10, MUT) if c == 0 else S("reg", 12, TXT)), ml=0)
tb.cell(6, 0, P("투자 2027–2040", S("reg", 10, MUT)), ml=0)
for c, (_, v) in enumerate(INVEST, start=1):
    tb.cell(6, c, P([(f"{v}", S(NUM, 24, TXT, spc=-0.5)), ("조 원", S("light", 11, MUT))]), ml=0, check=False)
tb.hline(0, TXT, 0.75)
for r in range(1, 6):
    tb.hline(r, HAIR, 0.5)
tb.hline(6, NEU, 0.75)
tb.finalize()
yT = 2.18 + sum(rows) + 0.16
text(s, CR - 6, yT, 6, 0.5, P([("누적 투자 합계   ", S("reg", 11, MUT)), (f"{INV_TOTAL}", S(NUM, 30, AMB, spc=-0.6)), ("조 원", S("light", 13, AMB))], a="r"), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 18 서머리 — 2×2 (원본 팩의 서머리 슬라이드)
# ════════════════════════════════════════════════════════════════════
s = scene("EPILOGUE", "서머리", "00:40:00", "2040년, 여명 이후의 네 숫자.",
          src="주: 모든 수치는 VISION 2040 목표치(가상). 21.4%는 SC.09 단계 효율의 곱, 71원은 SC.11 단가 모델\n출처: 이오스필드 전략실",
          notes="[02 장면 · 서머리 2×2] 원본 팩의 서머리 슬라이드입니다. 카드 상자 대신 십자 헤어라인 하나로 4칸을 나누고, 핵심 1칸만 앰버 숫자. 증감 줄의 ▲는 앰버, ▼는 회색으로 씁니다.")
GX0, GY0, GY1 = ML, 2.2, 6.3
GM = (GY0 + GY1) / 2
line(s, MIDX, GY0, MIDX, GY1, NEU, 0.75)
line(s, ML, GM, CR, GM, NEU, 0.75)
cells = [(f"{GW2040:.1f}", "GW", "궤도 전력 — LUMARA 200기", f"▲ 2035년 {GW2035:.1f}GW 대비 +{round((GW2040/GW2035-1)*100)}%", True),
         (f"{COST_LUM[-1]}", "원/kWh", "궤도 전력 지상 인도 단가", f"▼ 2030년 {COST_LUM[0]}원 대비 −{DROP}%", False),
         (f"{IDXR[-1]}", "%", "햇빛이 바퀴에 닿는 비율", "포집 34% × 송신 72% × 저장 92% × 충전 95%", False),
         (f"{ARK_2040}", "만 대", "ARKEN 누적 보급", f"▲ 2035년 {ARK_2035}만 대의 {ARK_2040/ARK_2035:.1f}배", False)]
for k, (v, u, lbl, dlt, key) in enumerate(cells):
    x = ML + 0.05 if k % 2 == 0 else MIDX + 0.45
    y = GY0 + 0.12 if k < 2 else GM + 0.14
    num(s, x - 0.04, y - 0.06, 5.3, v, " " + u, 80, 22, color=AMB if key else TXT, ucolor=MUT)
    lab(s, x, y + 1.3, 5.0, lbl, S("reg", 12, TXT))
    tri, rest = (dlt[0], dlt[1:]) if dlt[0] in "▲▼" else ("", dlt)
    text(s, x, y + 1.58, 5.0, 0.25, P([(tri, S("reg", 10, AMB if tri == "▲" else MUT)), (rest, S("reg", 10, MUT))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 19 엔드 크레딧
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_WIDE, notes="[04 와이드 · 엔드 크레딧] 영화 엔딩 크레딧 문법: 가운데 축을 기준으로 역할은 오른쪽 정렬(회색), 이름은 왼쪽 정렬(흰색). 행을 추가하면 0.34in 간격을 유지하고, 맨 아래 고지는 1줄로 둡니다.")
lab(s, ML, 1.42, CW, "CREDITS", S(CAPS, 9, TXT, spc=10), a="c")
slit(s, MIDX - 1.2, 1.86, 2.4, peak=0.9, t=0.01)
CRED = [("기조연설", "강서윤  ·  창업자·CEO"), ("궤도 시스템 LUMARA", "한도윤   이레아"), ("전력망 DUSKWELL", "백서진   오태건"),
        ("차량 플랫폼 ARKEN", "문가람   정하율"), ("재무 · 투자", "류지안"), ("무대 연출", "송미르   차은솔"), ("키노트 디자인", "이오스필드 브랜드 스튜디오")]
y = 2.2
for r_, n_ in CRED:
    lab(s, MIDX - 4.5, y, 4.25, r_, S("reg", 11, MUT), a="r")
    lab(s, MIDX + 0.25, y, 4.5, n_, S("reg", 11, TXT))
    y += 0.4
lab(s, ML, y + 0.3, CW, "이 발표의 2028년 이후 수치는 계획·목표이며 확정 실적이 아닙니다.", S("reg", 9, DIM), a="c")
wide_chrome(s, "EPILOGUE", "엔드 크레딧", "00:41:10")

# ════════════════════════════════════════════════════════════════════
# 20 마무리 — 다음 장면(포스터)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_TITLE, notes="[01 타이틀 카드 · 마무리] 표지 레이아웃을 재사용하되 제목·부제 플레이스홀더를 위쪽 왼편으로 옮겼습니다. 거대 연도는 아래 레터박스 바에 밑동이 잘리고, 바 아래에서 빛이 올라옵니다. 다음 일정(연도·월)만 바꿔 쓰세요.")
ramp(s, 0, 2.9, W, PY1 - 2.9, [(0, AMB, 0.0), (0.7, AMB, 0.16), (1, AMB, 0.5)])
pool(s, MIDX, PY1, 12.5, 2.4, 0.7, core=AMB_PALE)
st28 = S(NUM, 290, TXT, spc=-8)
B28 = 7.02
w28 = text_w("2028", st28) / 72
text(s, MIDX - w28 / 2 - 0.2, B28 - 1.066 * 290 / 72, w28 + 0.4, 5.6, P("2028", st28, a="c", ls=1.0), wrap=False, check=False)
slit(s, 0, PY1 - 0.012, W, t=0.024)
t_ = s.shapes.title
t_.left, t_.top, t_.width, t_.height = E(ML), E(1.32), E(7.5), E(0.85)
fill_tf(t_.text_frame, P("다음 장면은 궤도에서.", S("light", 44, TXT, spc=-1.4), ls=1.0))
st_ = s.placeholders[1]
st_.left, st_.top, st_.width, st_.height = E(ML), E(2.18), E(7.5), E(0.4)
fill_tf(st_.text_frame, P("LUMARA-1 실증 위성 발사  ·  2028년 3월  ·  서해 해상 발사 플랫폼 '물마루'", S("reg", 14, MUT)))
lab(s, CR - 3.2, 1.45, 3.2, "NEXT  SCENE", S(CAPS, 8, MUT, spc=6), a="r")
lab(s, CR - 3.2, 1.7, 3.2, "T − 15개월", S("mono", 9, AMB), a="r")
bars(s)
topbar(s, "EPILOGUE", "다음 장면", "00:42:00")
lab(s, ML, 6.86, 4, "EOSFIELD", S(CAPSB, 9, TXT, spc=9))
lab(s, CR - 6, 6.88, 6, "keynote@eosfield.example   ·   2027년 3월 18일, 서울", S("reg", 8, MUT), a="r")

# ── 플레이스홀더를 맨 앞으로(빛 도형이 제목을 덮지 않게) ─────────────────
for sl in D.prs.slides:
    tree = sl.shapes._spTree
    for ph_ in list(sl.placeholders):
        tree.remove(ph_._element)
        tree.append(ph_._element)

# ── 전환: 크로스 디졸브 0.5s, 막 간지·마무리는 검정을 거치는 페이드 ─────────
THRU = {4, 8, 13, 20}
for i, sl in enumerate(D.prs.slides, start=1):
    el = sl._element
    if el.find(qn("p:transition")) is not None:
        continue
    tr = etree.Element(qn("p:transition"))
    tr.set("spd", "fast")
    fd = etree.SubElement(tr, qn("p:fade"))
    if i in THRU:
        fd.set("thruBlk", "1")
    el.find(qn("p:clrMapOvr")).addnext(tr)

NAMES = ["cover", "cold-open-big-number", "agenda-runtime", "act-1-title-card", "orbit-cross-section", "big-number-crop",
         "column-launch-plan", "act-2-title-card", "storyboard-process", "donut-energy-mix", "hero-line-chart", "one-sentence",
         "act-3-title-card-flood", "split-screen-compare", "subtitle-quote", "edit-timeline-roadmap", "spec-table", "summary-2x2",
         "end-credits", "closing-poster"]
out = os.path.join(HERE, "template.pptx")
D.save(out)
assert len(D.prs.slides) == len(NAMES), len(D.prs.slides)
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"))
json.dump([1, 6, 11, 13, 15, 16], open(os.path.join(HERE, "_preview.json"), "w"))
print("slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
