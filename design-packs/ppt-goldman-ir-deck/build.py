# -*- coding: utf-8 -*-
"""ppt-goldman-ir-deck · v5 네이티브 템플릿 — 가상 상장사 IPO 로드쇼(투자은행 피치북 문법).
시그니처 모티프: '프라이스 코리도(price corridor)' — 희망 공모가 밴드를 세로 골드 헤어라인 두 줄로 세우고,
네이비 레인지 바가 그 사이를 가로지른다(표지·목차·간지·풋볼필드·공모가 산정·마무리에 변주)."""
import os, sys, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *
from kit import _check_fit, A_NS, RT
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트(원본 tokens.json 6색 + 같은 계열 명도 2단계) ─────────────────────
BG, PNL, TXT, MUT, GOLD, NAVL = "0A1A33", "1F3A5F", "E8E5DE", "9AA6BC", "C8A24B", "3A5A85"
MID, NAV2 = "142B4A", "2C4A72"          # BG↔PNL, PNL↔NAVL 사이 명도 단계

# ── 폰트 ─────────────────────────────────────────────────────────────────
SER6 = face("sourceserif4", 600, ea="notoserifkr")
SER4 = face("sourceserif4", 400, ea="notoserifkr")
SER3 = face("sourceserif4", 300, ea="notoserifkr")

# ── 그리드 ───────────────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, MR, CW = 0.667, 12.667, 12.0
C7 = 6.917                 # 7열 폭
X5, C5 = 7.784, 4.883      # 5열 시작·폭
RULE_Y, FOOT_Y, NOTE_Y = 1.56, 6.833, 6.40

LBL = S("med", 11, GOLD, spc=1.6)
H26 = S(SER6, 26, TXT, spc=-0.3)
F8, F8B = S("reg", 8, MUT), S("semi", 8, MUT)
M8, M8G, M10 = S("mono", 8, MUT, spc=0.6), S("mono", 8, GOLD, spc=0.6), S("mono", 10, MUT)
TH = S("semi", 10, MUT, spc=0.4)
N11, N11B, N11G, N11M = S("reg", 11, TXT), S("semi", 11, TXT), S("semi", 11, GOLD), S("reg", 11, MUT)
N10M = S("reg", 10, MUT)

D = Deck({"name": "Goldman IR · IPO Roadshow",
          "colors": {"dk1": BG, "lt1": TXT, "dk2": PNL, "lt2": MUT, "accent1": GOLD, "accent2": NAVL,
                     "accent3": TXT, "accent4": MUT, "accent5": PNL, "accent6": NAV2, "hlink": GOLD, "folHlink": MUT},
          "major": "Source Serif 4 SemiBold", "minor": "Pretendard"})
D.prs.core_properties.author = "design-diversity"


def _patch_major_ea(prs, ea_face):
    """테마 제목 글꼴: 라틴 Source Serif 4, 한글 Noto Serif KR."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    f = root.find(".//a:fontScheme/a:majorFont", ns)
    f.find("a:ea", ns).set("typeface", ea_face)
    for font in f.findall("a:font", ns):
        if font.get("script") == "Hang":
            font.set("typeface", ea_face)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


_patch_major_ea(D.prs, "Noto Serif KR SemiBold")

L_COVER, L_BODY, L_DIV, L_IMP = "01 표지 · 프라이스 코리도", "02 본문 · IR 헤더", "03 간지 · 네이비 패널", "04 임팩트 · 패널 전면"
D.keep_layouts({0: L_COVER, 5: L_BODY, 2: L_DIV, 6: L_IMP})
cm = D.prs.slide_master._element.find(qn("p:clrMap"))
cm.set("bg1", "dk1"); cm.set("tx1", "lt1"); cm.set("bg2", "dk2"); cm.set("tx2", "lt2")
bg(D.prs.slide_master, BG)
for nm, lo in D.layouts.items():
    bg(lo, PNL if nm == L_IMP else BG)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.CENTER_TITLE)[0], ML, 2.3, 5.2, 2.15, 40, SER6, TXT,
                  spc=-0.8, ls=1.04, prompt="회사명\n상장 투자설명회")
style_placeholder(_ph(D.layouts[L_COVER], PP_PLACEHOLDER.SUBTITLE)[0], ML, 4.68, 5.1, 0.62, 13, "reg", MUT, ls=1.4,
                  prompt="사업 한 줄 · 공모 주식수 · 희망 공모가 밴드")
style_placeholder(_ph(D.layouts[L_BODY], PP_PLACEHOLDER.TITLE)[0], ML, 0.58, CW, 0.9, 26, SER6, TXT, spc=-0.3,
                  ls=1.04, anchor="b", prompt="결론 문장 헤딩 — 주어 + 수치 + 결론, 최대 2줄")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.TITLE)[0], 7.85, 1.95, 4.8, 1.35, 40, SER6, TXT, spc=-0.8,
                  ls=1.1, anchor="b", prompt="섹션명")
style_placeholder(_ph(D.layouts[L_DIV], PP_PLACEHOLDER.BODY)[0], 7.85, 3.68, 4.8, 0.95, 14, "reg", MUT, ls=1.4,
                  prompt="이 섹션의 결론 한 문장")

# ── 레이아웃 정적 장식: 풋라인(골드 헤어라인 + 디스클레이머 + 쪽 번호) ─────────────
sc = D.scratch()
DISC = "본 자료는 투자 권유를 목적으로 하지 않으며 증권신고서와 (예비)투자설명서를 대체하지 않습니다. 2026E 이후 수치는 회사 추정치입니다."
D.move_to_layout(box(sc, 0, 0, 7.2, 7.5, fill=PNL), L_DIV)
for L in (L_COVER, L_BODY, L_DIV, L_IMP):
    D.move_to_layout(line(sc, ML, FOOT_Y, MR, FOOT_Y, GOLD, 0.5), L)
    D.move_to_layout(text(sc, ML, 6.9, 7.7, 0.3, P(DISC, F8, ls=1.2)), L)
    D.move_to_layout(text(sc, 8.55, 6.9, 3.62, 0.2, P("율하정밀 · 유가증권시장 상장 투자설명회 · 2026.12", F8, a="r"),
                          wrap=False), L)
    D.move_to_layout(D.field_box(sc.shapes, MR - 0.42, 6.9, 0.42, 0.2, S("semi", 8, TXT), align="r"), L)
D.move_to_layout(line(sc, ML, RULE_Y, MR, RULE_Y, GOLD, 0.5), L_BODY)


# ── 공통 헬퍼 ────────────────────────────────────────────────────────────
def head(s, label, title, right=None):
    text(s, ML, 0.3, 7.6, 0.24, P(label, LBL), wrap=False)
    if right:
        text(s, MR - 4.6, 0.32, 4.6, 0.22, P(right, M8, a="r"), wrap=False)
    p = P(title, H26, ls=1.04)
    fill_tf(s.shapes.title.text_frame, p)
    _check_fit(p, CW, 0.9, label="title")


def note(s, n, src, y=NOTE_Y, w=11.2):
    text(s, ML, y, w, 0.4, [P([("주: ", F8B), (n, F8)], ls=1.2), P([("출처: ", F8B), (src, F8)], ls=1.2)])


def outline_text(shape, color, w=0.75):
    """텍스트를 골드 윤곽선 글자로(채움 없음). rPr 자식 순서: ln → noFill → … → latin/ea/cs."""
    for r in shape._element.iter(qn("a:rPr")):
        for t in ("a:solidFill", "a:noFill"):
            for el in r.findall(qn(t)):
                r.remove(el)
        ln = etree.Element(qn("a:ln"))
        ln.set("w", str(int(Pt(w))))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        r.insert(0, ln)
        r.insert(1, etree.Element(qn("a:noFill")))


def bracket(s, x1, x2, y, y1b, y2b, label, color=GOLD):
    line(s, x1, y1b, x1, y, color, 0.5)
    line(s, x1, y, x2, y, color, 0.5)
    line(s, x2, y, x2, y2b, color, 0.5)
    text(s, (x1 + x2) / 2 - 1.2, y - 0.3, 2.4, 0.24, P(label, S("semi", 11, color), a="c"))


def chevron(s, cx, cy, color=MUT):
    poly(s, [(cx - 0.05, cy - 0.1), (cx + 0.05, cy), (cx - 0.05, cy + 0.1)], line=color, lw=1.0, closed=False)


def dlabels(ser, size, color, fmt, pos):
    dl = ser.data_labels
    dl.show_value = True
    dl.position = pos
    dl.number_format = fmt
    dl.number_format_is_linked = False
    dl.font.size = Pt(size)
    dl.font.color.rgb = rgb(color)


def kv_swatch(s, x, y, c, outline=None):
    box(s, x, y, 0.11, 0.11, fill=c, line=outline, lw=0.5)


def fmt(v):
    return f"{v:,}"


def cagr(a, b, n=2):
    return ((b / a) ** (1 / n) - 1) * 100


# ── 숫자표(정합성 SSOT) ─────────────────────────────────────────────────────
YRS = ["2023A", "2024A", "2025A", "2026E", "2027E"]
REV = [1120, 1860, 2940, 4180, 5650]
HB = [660, 1260, 2300, 3400, 4640]
TC = [400, 490, 440, 450, 490]
SV = [60, 110, 200, 330, 520]
GP = [347, 651, 1147, 1714, 2373]
OP = [84, 223, 529, 878, 1243]
DA = [36, 52, 83, 102, 137]
EBITDA = [o + d for o, d in zip(OP, DA)]
NI = [61, 172, 418, 690, 980]
SGA = [g - o for g, o in zip(GP, OP)]
SH_POST = 4000  # 만주
for i in range(5):
    assert HB[i] + TC[i] + SV[i] == REV[i]
OPM = [o / r * 100 for o, r in zip(OP, REV)]
EPS = [n * 1e8 / (SH_POST * 1e4) for n in NI]
PEERS = [  # 회사, 국가, 주력, 시총(조원), CAGR, OPM, PER26E, EV/EBITDA26E
    ("미르세미텍", "KR", "TC·하이브리드 본더", 8.4, 41.5, 24.1, 31.2, 19.8),
    ("소담테크", "KR", "TC 본더·검사", 2.1, 22.8, 16.8, 26.8, 15.6),
    ("Veldt Systems", "NL", "하이브리드 본더(W2W)", 31.6, 18.4, 27.3, 29.5, 18.2),
    ("Kaito Bonding", "JP", "다이 본더", 4.7, 15.1, 19.5, 24.9, 14.1),
    ("Arcadia Packaging", "US", "패키징 장비 종합", 12.9, 27.6, 22.4, 29.6, 17.8),
]
avg = lambda k: sum(p[k] for p in PEERS) / len(PEERS)
med = lambda k: sorted(p[k] for p in PEERS)[2]
PER_AVG = round(avg(6), 1)                 # 28.4
assert PER_AVG == 28.4 and round(avg(7), 1) == 17.1 and round(avg(5), 1) == 22.0 and round(avg(4), 1) == 25.1
VAL_MCAP = round(NI[3] * PER_AVG)          # 19,596억원
FAIR = round(VAL_MCAP * 1e8 / (SH_POST * 1e4) / 10) * 10   # 48,990원
assert FAIR == 48990
BAND = (36000, 44000)
METHODS = [  # 이름, 근거, low, high
    ("피어 PER 2026E", "순이익 690억원 × 24.9–31.2배", 42950, 53820),
    ("피어 EV/EBITDA 2026E", "EBITDA 980억원 × 14.1–19.8배 + 순현금", 41390, 55355),
    ("현금흐름할인(DCF)", "WACC 9.5–11.0% · 영구성장 2.0–3.0%", 45200, 58600),
    ("2027E PER (보수 적용)", "순이익 980억원 × 18.0–22.0배", 44100, 53900),
]
NOTES = []

# ═════════════════════════════ 01 표지 ═════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 · 프라이스 코리도] 오른쪽 그래픽은 실제 풋볼필드(p.16) 수치를 추상화한 것이다. 세로 골드 헤어라인 두 줄이 희망 공모가 밴드, 네이비 막대가 평가 방법별 주당 가치 범위다. 밴드나 평가값이 바뀌면 fx() 축척(30,000~60,000원 → x 6.3~13.7in)으로 막대와 코리도를 다시 놓고, 제목·부제는 플레이스홀더 텍스트만 교체한다.")
text(s, ML, 0.48, 7.5, 0.24, P("PRELIMINARY · KOSPI INITIAL PUBLIC OFFERING", LBL), wrap=False)
text(s, MR - 4.5, 0.5, 4.5, 0.22, P("2026.12 · 기관투자자 설명회 한정", M8, a="r"), wrap=False)
line(s, ML, 0.86, MR, 0.86, GOLD, 0.5)
FX0, FW = 6.3, 7.4
fx = lambda v: FX0 + (v - 30000) / 30000 * FW
c = box(s, fx(BAND[0]), 0.86, fx(BAND[1]) - fx(BAND[0]), FOOT_Y - 0.86, fill=PNL)
set_fill(c, PNL, alpha=0.55)
for v in range(30000, 60001, 5000):
    x = fx(v)
    if x < W - 0.2:
        line(s, x, 1.25, x, 5.85, PNL, 0.5)
        text(s, x - 0.4, 5.93, 0.8, 0.2, P(f"{v // 1000}", M8, a="c"), wrap=False)
text(s, FX0 - 0.05, 6.18, 1.4, 0.2, P("KRW '000", M8), wrap=False)
text(s, MR - 2.8, 1.04, 2.8, 0.2, P("VALUATION RANGE / SHARE", M8, a="r"), wrap=False)
for v in BAND:
    line(s, fx(v), 0.86, fx(v), FOOT_Y, GOLD, 0.75)
text(s, fx(BAND[0]) + 0.14, 1.04, 1.9, 0.2, P("INDICATIVE RANGE", M8G), wrap=False)
text(s, fx(BAND[0]) + 0.14, 1.26, 1.9, 0.3, P("36,000–44,000원", S(SER4, 14, TXT)), wrap=False)
CVR = [("PER 2026E", 42950, 53820), ("EV/EBITDA 2026E", 41390, 55355), ("DCF", 45200, 58600), ("PER 2027E", 44100, 53900)]
for i, (nm, lo_, hi_) in enumerate(CVR):
    y = 1.98 + i * 0.8
    box(s, fx(lo_), y, fx(hi_) - fx(lo_), 0.4, fill=NAVL)
    line(s, fx((lo_ + hi_) / 2), y - 0.07, fx((lo_ + hi_) / 2), y + 0.47, TXT, 1.25)
    text(s, fx(lo_), y - 0.24, 2.6, 0.2, P(nm, M8), wrap=False)
box(s, fx(BAND[0]), 1.98 + 4 * 0.8, fx(BAND[1]) - fx(BAND[0]), 0.4, fill=None, line=GOLD, lw=1.0)
text(s, fx(BAND[0]), 1.98 + 4 * 0.8 - 0.24, 2.0, 0.2, P("OFFER RANGE", M8G), wrap=False)
text(s, ML, 2.0, 5.0, 0.24, P("YULHA PRECISION CO., LTD.", S("med", 11, MUT, spc=2.0)), wrap=False)
tp = P("율하정밀\n유가증권시장 상장\n투자설명회", S(SER6, 40, TXT, spc=-0.8), ls=1.04)
fill_tf(s.shapes.title.text_frame, tp)
_check_fit(tp, 5.2, 2.15, label="cover title")
line(s, ML, 4.56, ML + 3.2, 4.56, GOLD, 0.5)
sub = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE][0]
sp_ = P("HBM 하이브리드 본딩 장비 · 공모 800만주\n희망 공모가 36,000–44,000원 · 2026.12.29 상장 예정", S("reg", 13, MUT), ls=1.4)
fill_tf(sub.text_frame, sp_)
_check_fit(sp_, 5.1, 0.62, label="cover sub")
meta = [("OFFER", "신주 6,000,000주 + 구주매출 2,000,000주"), ("PROCEEDS", "2,880억–3,520억원 (밴드 하단–상단)"),
        ("BOOKRUNNERS", "대표 청람투자증권 · 공동 도원증권")]
for i, (k, v) in enumerate(meta):
    y = 5.52 + i * 0.34
    line(s, ML, y, ML + 5.1, y, PNL, 0.75)
    text(s, ML, y + 0.08, 1.3, 0.2, P(k, M8), wrap=False)
    text(s, ML + 1.35, y + 0.05, 3.8, 0.24, P(v, S("reg", 12, TXT)), wrap=False)
line(s, ML, 5.52 + 3 * 0.34, ML + 5.1, 5.52 + 3 * 0.34, PNL, 0.75)

# ═════════════════════════════ 02 유의사항 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 유의사항] 투자은행 피치북의 첫 장은 면책 고지다. 2단 법률 문안(세리프 소제목 13pt + 본문 10pt)과 오른쪽 표기 기준 패널로 구성한다. 문안은 주관회사 법무 검토본으로 통째 교체하고, 표기 기준 패널의 기준일·환율·주식수는 덱 전체 수치와 같게 맞춘다.")
head(s, "IMPORTANT NOTICE", "본 자료는 예비투자설명서의 요약이며, 확정 공모 조건은 수요예측을 거쳐 정해진다", right="LEGAL · 기관투자자 설명회 한정")
blocks = [
    ("1. 자료의 성격", "본 자료는 율하정밀 주식회사(이하 '회사')의 유가증권시장 상장을 위한 기관투자자 설명회 요약 자료입니다. 증권의 매수 청약이나 매도 권유가 아니며, 투자 판단은 금융감독원 전자공시시스템에 공시된 증권신고서와 투자설명서에 근거해야 합니다."),
    ("2. 미래 예측 진술", "2026E 이후의 매출·이익·시장 규모는 2026년 10월 말 기준 회사 계획과 가정에 근거한 추정치입니다. 반도체 설비투자 주기, 환율, 주요 고객의 HBM 증설 일정에 따라 실제 결과가 추정치와 다를 위험이 있습니다."),
    ("3. 수치의 기준", "재무 수치는 K-IFRS 연결 기준입니다. 2023~2025년은 감사받은 확정치, 2026E·2027E는 회사 추정치입니다. 금액은 억원, 주당 지표는 상장 후 40,000,000주 기준이며 비율은 반올림 전 값으로 계산했습니다."),
    ("4. 배포 제한", "본 자료는 설명회 참석 기관에 한해 제공되며, 회사와 대표주관회사의 서면 동의 없이 복제·배포·인용할 수 없습니다. 증권 법규상 공모가 제한되는 지역에는 배포하지 않습니다."),
]
for i, (hd, body) in enumerate(blocks):
    x = ML if i < 2 else ML + 4.067
    y = 1.9 if i % 2 == 0 else 4.1
    text(s, x, y, 3.867, 0.3, P(hd, S(SER6, 13, TXT)))
    line(s, x, y + 0.36, x + 3.867, y + 0.36, PNL, 0.75)
    text(s, x, y + 0.48, 3.867, 1.6, P(body, S("reg", 10, MUT), ls=1.5))
px = ML + 8.134
pw = MR - px
box(s, px, 1.9, pw, 4.3, fill=PNL, line=GOLD, lw=0.5)
text(s, px + 0.2, 2.06, pw - 0.4, 0.24, P("DEFINITIONS · 표기 기준", S("med", 11, GOLD, spc=1.2)), wrap=False)
defs = [("기준일", "2026.10.31 (재무 2026.09 말)"), ("통화", "KRW 억원 · USD 1 = 1,370원"), ("결산", "12월 결산 · K-IFRS 연결"),
        ("추정 표기", "E = 회사 추정치"), ("주당 지표", "상장 후 40,000,000주"), ("공모가 기준", "밴드 중간값 40,000원"),
        ("피어 기준", "2026.11.20 종가·컨센서스")]
for i, (k, v) in enumerate(defs):
    y = 2.5 + i * 0.5
    line(s, px + 0.2, y, MR - 0.2, y, NAVL, 0.5)
    text(s, px + 0.2, y + 0.13, 1.0, 0.24, P(k, N10M), wrap=False)
    text(s, px + 1.15, y + 0.12, pw - 1.35, 0.26, P(v, S("reg", 11, TXT), a="r"), wrap=False)

# ═════════════════════════════ 03 목차 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 목차] 행마다 등폭 골드 번호, 세리프 섹션명, 포함 내용, 점선 리더, 쪽 번호를 둔다. 오른쪽 레인지 바는 그 섹션이 덱 전체(01~22쪽)에서 차지하는 구간이다. 섹션을 늘리면 행 높이 1.05in를 유지하고, 쪽 범위가 바뀌면 px() 축척으로 막대를 다시 놓는다.")
head(s, "CONTENTS", "투자 하이라이트에서 공모 일정까지 네 개의 장으로 설명한다")
AG = [("01", "투자 하이라이트", "다섯 가지 투자 근거 · 매출 성장률 · 하이브리드 본딩 시장", 5, 8),
      ("02", "사업·재무 실적", "장비 수명 주기와 반복 매출 · 손익 2023–2027E", 9, 12),
      ("03", "밸류에이션", "피어 비교 · 성장–수익성 매트릭스 · 풋볼필드 · 공모가 산정", 13, 17),
      ("04", "공모 구조·주주 구성", "배정 · 지분 변동 · 공모자금 사용 · 일정", 18, 21)]
TX0, TXW = 9.05, 2.75
pxp = lambda p: TX0 + (p - 1) / 21 * TXW
text(s, TX0, 1.7, TXW, 0.2, P("PAGES 01 — 22", M8), wrap=False)
y0, rh = 1.95, 1.05
line(s, ML, y0, MR, y0, GOLD, 0.5)
for i, (no, nm, ds, a, b) in enumerate(AG):
    y = y0 + i * rh
    text(s, ML, y + 0.24, 0.6, 0.24, P(no, S("mono", 11, GOLD)), wrap=False)
    nst = S(SER6, 17, TXT)
    text(s, 1.45, y + 0.17, 6.0, 0.36, P(nm, nst), wrap=False)
    text(s, 1.45, y + 0.58, 7.2, 0.24, P(ds, N11M), wrap=False)
    lx = 1.45 + text_fit_w(P(nm, nst)) + 0.2
    line(s, lx, y + 0.42, 8.8, y + 0.42, NAVL, 0.5, dash="sysdash")
    line(s, TX0, y + 0.42, TX0 + TXW, y + 0.42, NAVL, 0.5)
    for p_ in (1, 22):
        line(s, pxp(p_), y + 0.36, pxp(p_), y + 0.48, NAVL, 0.5)
    box(s, pxp(a), y + 0.36, pxp(b) - pxp(a), 0.12, fill=NAVL)
    line(s, pxp(a), y + 0.27, pxp(a), y + 0.57, GOLD, 1.0)
    text(s, 12.0, y + 0.2, 0.667, 0.36, P(f"{a:02d}", S(SER4, 17, TXT), a="r"), wrap=False)
    line(s, ML, y + rh, MR, y + rh, GOLD, 0.5)

# ═════════════════════════════ 04 공모 개요 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 공모 개요(텀시트)] 왼쪽 7열은 2열 텀시트 표, 오른쪽 5열은 희망 공모가 밴드를 40pt 세리프로 크게 보여 주고 그 아래 레인지 바로 주당 평가가액과의 거리를 표시한다. 표 셀은 런 서식을 유지한 채 텍스트만 바꾸고, 공모 금액·시가총액은 밴드 × 주식수로 다시 계산해 넣는다.")
head(s, "OFFERING SUMMARY", "신주 600만주와 구주 200만주, 총 800만주를 주당 36,000~44,000원에 공모한다", right="TERM SHEET · 2026.11.13 증권신고서 기준")
TS = [("발행회사", "율하정밀 주식회사 (YULHA Precision Co., Ltd.)"), ("상장 예정 시장", "유가증권시장 (KOSPI)"),
      ("공모 주식수", "8,000,000주 — 신주 6,000,000 · 구주매출 2,000,000"), ("희망 공모가", "36,000원 ~ 44,000원 (액면가 500원)"),
      ("공모 금액", "2,880억원 ~ 3,520억원"), ("상장 후 주식수", "40,000,000주 (공모 비중 20.0%)"),
      ("배정", "기관 440만주 55% · 일반 200만주 25% · 우리사주 160만주 20%"), ("주관회사", "대표 청람투자증권 · 공동 도원증권"),
      ("주요 일정", "수요예측 12.07–12.11 · 청약 12.16–12.17 · 상장 12.29")]
tb = Table(s, ML, 1.85, [1.75, 5.167], [0.36] + [0.43] * len(TS))
tb.cell(0, 0, P("항목", TH)); tb.cell(0, 1, P("내용", TH))
tb.hline(0, GOLD, 0.5)
for r, (k, v) in enumerate(TS, start=1):
    tb.cell(r, 0, P(k, N11M))
    tb.cell(r, 1, P(v, S("semi", 12, GOLD) if k == "희망 공모가" else S("reg", 12, TXT)))
    tb.hline(r, PNL, 0.75)
tb.finalize()
text(s, X5, 1.85, C5, 0.24, P("INDICATIVE PRICE RANGE", LBL), wrap=False)
text(s, X5, 2.12, C5, 0.75, P([("36,000–44,000", S(SER6, 40, TXT, spc=-0.8)), ("원", S(SER4, 14, MUT))]), wrap=False)
rx = lambda v: X5 + (v - 30000) / 20000 * C5
line(s, X5, 3.32, MR, 3.32, NAVL, 0.75)
box(s, rx(BAND[0]), 3.24, rx(BAND[1]) - rx(BAND[0]), 0.16, fill=PNL, line=GOLD, lw=0.75)
line(s, rx(FAIR), 3.14, rx(FAIR), 3.5, TXT, 1.25)
text(s, MR - 2.2, 2.92, 2.2, 0.2, P(f"주당 평가가액 {fmt(FAIR)}", M8, a="r"), wrap=False)
for v in (30000, 35000, 40000, 45000):
    text(s, rx(v) - (0 if v == 30000 else 0.4), 3.47, 0.8, 0.2, P(f"{v // 1000}K", M8, a="l" if v == 30000 else "c"), wrap=False)
for i, (k, v1, unit) in enumerate([("공모 금액", "2,880–3,520", "억원"), ("상장 후 시가총액", "14,400–17,600", "억원")]):
    y = 3.92 + i * 1.0
    line(s, X5, y, MR, y, PNL, 0.75)
    text(s, X5, y + 0.12, C5, 0.22, P(k, N10M), wrap=False)
    text(s, X5, y + 0.36, C5, 0.5, P([(v1, S(SER6, 26, TXT, spc=-0.3)), (" " + unit, S("reg", 13, MUT))]), wrap=False)
line(s, X5, 5.92, MR, 5.92, PNL, 0.75)
text(s, X5, 6.0, C5, 0.22, P("밴드 중간값 40,000원 → 시가총액 16,000억원 · 2026E PER 23.2배", N10M), wrap=False)
note(s, "공모 금액·시가총액 = 희망 공모가 하단~상단 × 주식수. 상장 후 40,000,000주 = 상장 전 34,000,000주 + 신주 6,000,000주.",
     "증권신고서(2026.11.13 제출), 대표주관회사", w=6.9)


# ═════════════════════════════ 간지 ═════════════════════════════
SECS = ["투자 하이라이트", "사업·재무", "밸류에이션", "공모 구조"]


def divider(k, title, concl, items):
    s = D.slide(L_DIV, notes=f"[03 간지 · 네이비 패널] 왼쪽 패널은 레이아웃에 고정돼 있고, 슬라이드에는 400pt 골드 윤곽 번호와 섹션 진행 바만 얹는다. 섹션명·결론은 플레이스홀더에서 교체하고, 오른쪽 목록은 이 섹션의 쪽 번호와 제목으로 바꾼다. 진행 바의 흰 막대와 골드 눈금은 현재 섹션({k:02d}) 위치로 옮긴다.")
    text(s, ML, 0.5, 4.0, 0.22, P(f"SECTION {k:02d} / 04", M8G), wrap=False)
    tx0, tx1 = ML, 6.53
    seg = (tx1 - tx0) / 4
    line(s, tx0, 1.05, tx1, 1.05, NAVL, 0.75)
    for j in range(5):
        line(s, tx0 + j * seg, 0.99, tx0 + j * seg, 1.11, NAVL, 0.75)
    for j in range(4):
        text(s, tx0 + j * seg + 0.02, 1.2, seg - 0.04, 0.2,
             P(f"{j + 1:02d} {SECS[j]}", S("reg", 8, TXT if j == k - 1 else MUT)), wrap=False)
    box(s, tx0 + (k - 1) * seg, 1.0, seg, 0.1, fill=TXT)
    line(s, tx0 + (k - 1) * seg, 0.86, tx0 + (k - 1) * seg, 1.26, GOLD, 1.0)
    t = text(s, -0.32, 1.45, 7.6, 6.4, P(f"{k:02d}", S(SER3, 400, TXT, spc=-14), ls=0.86), check=False)
    outline_text(t, GOLD, 0.75)
    text(s, 7.85, 1.68, 4.0, 0.24, P(f"SECTION {k:02d}", LBL), wrap=False)
    tp = P(title, S(SER6, 40, TXT, spc=-0.8), ls=1.1)
    fill_tf(s.shapes.title.text_frame, tp)
    _check_fit(tp, 4.8, 1.35, label="div title")
    bp = P(concl, S("reg", 14, MUT), ls=1.4)
    body = [p for p in s.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.BODY][0]
    fill_tf(body.text_frame, bp)
    _check_fit(bp, 4.8, 0.95, label="div body")
    line(s, 7.85, 3.47, 11.85, 3.47, GOLD, 0.5)
    for i, (pg, nm) in enumerate(items):
        y = 4.78 + i * 0.42
        line(s, 7.85, y, MR, y, PNL, 0.75)
        text(s, 7.85, y + 0.1, 0.5, 0.22, P(f"{pg:02d}", S("mono", 11, GOLD)), wrap=False)
        text(s, 8.45, y + 0.08, 4.2, 0.26, P(nm, S("reg", 13, TXT)), wrap=False)
    line(s, 7.85, 4.78 + len(items) * 0.42, MR, 4.78 + len(items) * 0.42, PNL, 0.75)
    return s


divider(1, "투자 하이라이트", "하이브리드 본딩 양산 레퍼런스, 장기 공급 계약, 2년 2.6배 성장이 공모의 근거다.",
        [(6, "다섯 가지 투자 근거"), (7, "매출 성장률 62.0%"), (8, "하이브리드 본딩 장비 시장")])

# ═════════════════════════════ 06 투자 하이라이트 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 투자 하이라이트] 로마 숫자 행 5개: 세리프 헤드라인 14pt + 근거 11pt, 오른쪽에 핵심 수치 1개와 캡션. 카드로 나누지 않고 행 구분선으로만 끊는다. 수치는 다른 장의 값(점유율 p.8, 수주잔고, CAGR p.7, 이익률 p.11)과 반드시 같게 유지한다.")
head(s, "01 · INVESTMENT HIGHLIGHTS", "다섯 가지 근거가 2025년 매출 2,940억원과 영업이익률 18.0%를 만들었다")
HL = [("I", "HBM 하이브리드 본딩 양산 장비를 공급하는 국내 유일 업체", "2024년 3분기 첫 양산 라인 검수 통과 · 2025년 글로벌 점유율 3위",
       [("14.0", S(SER6, 26, TXT)), ("%", S("reg", 13, MUT))], "글로벌 점유율\n2025 · 매출 기준"),
      ("II", "메모리 3사와 2029년까지 장기 공급 계약을 맺었다", "수주잔고는 2026E 매출의 1.16배 — 2027년 상반기 출하분까지 확보",
       [("4,860", S(SER6, 26, TXT)), ("억원", S("reg", 13, MUT))], "수주잔고\n2026.09 말"),
      ("III", "매출이 2년 만에 2.6배로 늘었다", "1,120억원(2023) → 2,940억원(2025) · 하이브리드 본딩 비중 58.9% → 78.2%",
       [("62.0", S(SER6, 26, TXT)), ("%", S("reg", 13, MUT))], "매출 CAGR\n2023–2025"),
      ("IV", "영업이익률이 해마다 4.5~6.0%p씩 올랐다", "7.5% → 12.0% → 18.0% · 2027E 22.0%로 피어 평균에 도달",
       [("+10.5", S(SER6, 26, TXT)), ("%p", S("reg", 13, MUT))], "영업이익률 변화\n2023 → 2025"),
      ("V", "설치 기반이 서비스·부품 반복 매출을 만든다", "누적 설치 312대 · 장비가의 연 4% 수준 서비스 매출, 2025년 200억원",
       [("312", S(SER6, 26, TXT)), ("대", S("reg", 13, MUT))], "누적 설치 장비\n2026.09 말")]
for i, (rn, hl, sub_, num, cap) in enumerate(HL):
    y = 1.84 + i * 0.89
    text(s, ML, y + 0.14, 0.75, 0.42, P(rn, S(SER4, 26, GOLD)), wrap=False)
    text(s, 1.55, y + 0.15, 7.0, 0.3, P(hl, S(SER6, 14, TXT)), wrap=False)
    text(s, 1.55, y + 0.5, 7.0, 0.24, P(sub_, N11M), wrap=False)
    text(s, 8.4, y + 0.14, 2.3, 0.5, P(num, a="r"), wrap=False)
    text(s, 10.9, y + 0.17, 1.767, 0.44, P(cap, S("reg", 10, MUT), ls=1.2))
    line(s, ML, y + 0.89, MR, y + 0.89, PNL, 0.75)
note(s, "점유율 = 회사 하이브리드 본딩 매출 2,300억원 ÷ 2025년 시장 12억 달러(USD 1 = 1,370원). 수주잔고 4,860억원 ÷ 2026E 매출 4,180억원 = 1.16배.",
     "회사 제시, 가상 리서치 Semiconductor Equipment Outlook(2026.10)")

# ═════════════════════════════ 07 임팩트 ═════════════════════════════
s = D.slide(L_IMP, notes="[04 임팩트 · 패널 전면] 덱에서 가장 중요한 숫자 하나를 280pt 세리프로 놓는 쇼피스다. 아래 트랙은 피어 5개사 값(흰 눈금)·피어 평균(점선)·자사(골드)를 한 축에 찍는 프라이스 코리도 변주다. 숫자를 바꾸면 트랙의 tx() 축척(0~70%)에서 골드 선 위치도 함께 옮긴다.")
text(s, ML, 0.5, 6.0, 0.24, P("01 · INVESTMENT HIGHLIGHTS", LBL), wrap=False)
text(s, MR - 4.0, 0.52, 4.0, 0.22, P("REVENUE CAGR · 2023–2025", M8, a="r"), wrap=False)
text(s, ML - 0.1, 0.9, 8.2, 4.1, P([("62.0", S(SER3, 280, TXT, spc=-8)), ("%", S(SER3, 110, MUT))], ls=0.9), check=False)
text(s, ML, 5.02, 7.6, 0.22, P("매출 연평균 성장률(CAGR), 2023–2025  ·  1,120억원 → 2,940억원", N10M), wrap=False)
tx = lambda v: ML + v / 70 * 7.233
line(s, ML, 5.88, tx(70), 5.88, NAVL, 0.75)
for v in range(0, 71, 10):
    line(s, tx(v), 5.84, tx(v), 5.92, NAVL, 0.75)
    text(s, tx(v) - 0.3, 5.98, 0.6, 0.2, P(f"{v}%", M8, a="c"), wrap=False)
for p_ in PEERS:
    line(s, tx(p_[4]), 5.74, tx(p_[4]), 6.02, TXT, 0.75)
line(s, tx(25.1), 5.56, tx(25.1), 6.1, MUT, 0.75, dash="dash")
text(s, tx(25.1) - 0.9, 5.34, 1.8, 0.2, P("피어 평균 25.1%", M8, a="c"), wrap=False)
line(s, tx(62.0), 5.5, tx(62.0), 6.1, GOLD, 1.25)
text(s, tx(62.0) - 0.9, 5.28, 1.8, 0.2, P("율하정밀 62.0%", M8G, a="c"), wrap=False)
RX_ = 8.95
text(s, RX_, 1.35, MR - RX_, 1.6, P("같은 기간 피어 5개사의 매출 CAGR은 평균 25.1%였다. 율하정밀은 그 2.5배 속도로 컸다.", S(SER4, 17, TXT), ls=1.4))
line(s, RX_, 3.08, MR, 3.08, GOLD, 0.5)
text(s, RX_, 3.18, MR - RX_, 0.2, P("SEGMENT CAGR · 2023–2025", M8), wrap=False)
for i, (k, v) in enumerate([("하이브리드 본딩", cagr(HB[0], HB[2])), ("TC 본더", cagr(TC[0], TC[2])), ("서비스·부품", cagr(SV[0], SV[2]))]):
    y = 3.48 + i * 0.5
    text(s, RX_, y + 0.12, 2.0, 0.24, P(k, N11M), wrap=False)
    text(s, RX_ + 1.8, y + 0.05, MR - RX_ - 1.8, 0.36, P(f"{v:.1f}%", S(SER4, 17, TXT), a="r"), wrap=False)
    line(s, RX_, y + 0.5, MR, y + 0.5, NAVL, 0.5)
note(s, "CAGR = (2,940 ÷ 1,120)^(1/2) − 1. 피어 평균은 p.14 피어 5개사 단순 평균. 부문 CAGR은 p.12 손익계산서 부문 매출 기준.",
     "회사 감사보고서(2023–2025), 대표주관회사")

# ═════════════════════════════ 08 시장 차트 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 시장 규모 세로 막대] 네이티브 막대 차트(데이터 편집 가능). 실적은 #3A5A85 채움, 추정(E)은 골드 0.75pt 윤곽 + 채움 없음, CAGR 브래킷은 골드 헤어라인이다. chart.replace_data()로 값을 바꾼 뒤 브래킷 끝점은 bar_geom으로 다시 계산한다. 오른쪽 점유율 막대와 콜아웃은 텍스트만 교체한다.")
head(s, "01 · INVESTMENT HIGHLIGHTS", "하이브리드 본딩 장비 시장은 2025년 12억 달러에서 2030E 64억 달러로 연 39.8% 커진다", right="USD bn · 2023–2030E")
MK = [0.4, 0.7, 1.2, 1.9, 2.8, 3.9, 5.1, 6.4]
MY = ["2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E"]
text(s, ML, 1.82, C7, 0.3, P([("하이브리드 본딩 장비 시장 규모  ", S(SER6, 14, TXT)), ("USD bn", N10M)]), wrap=False)
cd = CategoryChartData(); cd.categories = MY; cd.add_series("시장 규모", MK, number_format="0.0")
CX, CY, CWd, CHt = ML, 2.2, C7, 4.05
PL = (0.0, 0.12, 1.0, 0.78)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CHt), cd).chart
chart_base(ch, 10, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 8.0
axis_style(ch.category_axis, MUT, 10, line=NAVL, lw=0.75)
pl = ch.plots[0]; pl.gap_width = 67; ser = pl.series[0]
fill_of(ser.format, NAVL)
for i in range(3, 8):
    fill_of(ser.points[i].format, None, line=GOLD, lw=0.75)
dlabels(ser, 12, TXT, "0.0", XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CHt, PL, 8, 67, 8.0)
yb = vy(6.4) - 0.42
bracket(s, cc(2), cc(7), yb, vy(1.2) - 0.32, vy(6.4) - 0.32, "CAGR 39.8%")
xs = (cc(2) + cc(3)) / 2
line(s, xs, vy(3.2), xs, PY + PH, NAVL, 0.75, dash="dash")
text(s, xs - 1.05, vy(3.2) - 0.02, 1.0, 0.2, P("ACTUAL", M8, a="r"), wrap=False)
text(s, xs + 0.06, vy(3.2) - 0.02, 1.0, 0.2, P("ESTIMATE", M8), wrap=False)
text(s, X5, 1.82, C5, 0.24, P("MARKET SHARE 2025", LBL), wrap=False)
SH = [("Veldt Systems", 38.0, NAVL), ("Kaito Bonding", 21.5, NAV2), ("율하정밀", 14.0, TXT), ("Arcadia Packaging", 9.5, PNL), ("기타", 17.0, MID)]
x = X5
for nm, v, c_ in SH:
    w_ = C5 * v / 100
    box(s, x, 2.2, w_, 0.3, fill=c_, line=BG, lw=1.0)
    x += w_
for i, (nm, v, c_) in enumerate(SH):
    y = 2.7 + i * 0.3
    kv_swatch(s, X5, y + 0.07, c_, outline=NAVL if c_ == MID else None)
    hot = nm == "율하정밀"
    text(s, X5 + 0.22, y, 3.0, 0.24, P(nm, N11G if hot else N11), wrap=False)
    text(s, MR - 1.2, y, 1.2, 0.24, P(f"{v:.1f}%", N11G if hot else N11, a="r"), wrap=False)
box(s, X5, 4.4, C5, 1.85, fill=PNL, line=GOLD, lw=0.5)
text(s, X5 + 0.16, 4.55, C5 - 0.32, 0.24, P("WHY HYBRID BONDING", S("med", 11, GOLD, spc=1.2)), wrap=False)
text(s, X5 + 0.16, 4.88, C5 - 0.32, 1.25, P("HBM 적층이 16단을 넘으면 범프 간격이 10μm 아래로 줄어 TC 본딩으로는 접합 수율을 지키기 어렵다. 하이브리드 본딩 채택률은 2025년 9%에서 2030E 46%로 오른다.", S("reg", 13, TXT), ls=1.4))
note(s, "하이브리드 본딩 장비 = 다이투웨이퍼(D2W)·웨이퍼투웨이퍼(W2W) 본더 합계. CAGR 2025–2030E = (6.4 ÷ 1.2)^(1/5) − 1. 2026E 이후 추정치.",
     "가상 리서치 Semiconductor Equipment Outlook(2026.10), 회사 제시")

divider(2, "사업·재무 실적", "장비 매출이 2년 만에 2.6배로 늘었고, 설치 기반에서 나오는 서비스 매출이 이익률을 끌어올린다.",
        [(10, "장비 수명 주기와 반복 매출"), (11, "매출·영업이익률 2023–2027E"), (12, "요약 손익계산서")])

# ═════════════════════════════ 10 프로세스 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 장비 수명 주기 프로세스] 네이비 패널 노드 5개 + 골드 헤어라인 + 1pt 셰브론. 강조 단계 1개만 골드 1pt 테두리. 아래 레인지 바는 고객 관계 기간을 개월 비례로 그린 것이며, 골드 세로선이 매출 인식 시점이다. 단계 기간이 바뀌면 lx() 축척(0~100개월)으로 막대를 다시 나눈다.")
head(s, "02 · BUSINESS & FINANCIALS", "장비 한 대가 출하되면 이후 7년 동안 서비스·부품 매출이 이어진다")
ND = [("01", "공동 평가", "데모 장비로 고객 라인\n접합 수율 검증", "6–9개월"), ("02", "양산 수주", "양산 라인 발주\n계약금 30% 선수취", "계약 시점"),
      ("03", "제조·출하", "평택 1공장 조립\n출하 리드타임 5개월", "5개월"), ("04", "설치·검수", "고객 팹 반입\nSAT 통과 시 매출 인식", "1–2개월"),
      ("05", "서비스·부품", "소모 부품·업그레이드\n장비가의 연 4%", "설치 후 7년")]
nw, ng = 2.16, 0.3
for j, (no, hd, bd, du) in enumerate(ND):
    x = ML + j * (nw + ng)
    box(s, x, 1.92, nw, 1.55, fill=PNL, line=GOLD, lw=1.0 if j == 4 else 0.5)
    text(s, x + 0.15, 2.03, 0.6, 0.22, P(no, S("mono", 11, GOLD)), wrap=False)
    text(s, x + 0.15, 2.3, nw - 0.3, 0.3, P(hd, S(SER6, 14, TXT)), wrap=False)
    text(s, x + 0.15, 2.64, nw - 0.3, 0.44, P(bd, S("reg", 11, MUT), ls=1.15))
    text(s, x + 0.15, 3.15, nw - 0.3, 0.22, P(du, S("mono", 10, TXT)), wrap=False)
    if j < 4:
        chevron(s, x + nw + ng / 2, 2.695)
text(s, ML, 3.78, 6.0, 0.2, P("고객 1곳과의 관계 기간 · 개월", M8), wrap=False)
lx_ = lambda m: ML + m / 100 * CW
segs = [(0, 9, NAVL, "평가 9개월"), (9, 14, NAV2, "제조 5"), (14, 16, NAVL, "")]
for a, b, c_, lb in segs:
    box(s, lx_(a), 4.0, lx_(b) - lx_(a), 0.3, fill=c_, line=BG, lw=1.0,
        paras=P(lb, S("reg", 8, TXT)) if lb else None, inset=0.05, anchor="m")
box(s, lx_(16), 4.0, lx_(100) - lx_(16), 0.3, fill=PNL, line=GOLD, lw=0.75,
    paras=P("서비스·부품 매출 84개월 (7년)", S("reg", 10, TXT)), inset=0.12, anchor="m")
line(s, lx_(16), 3.88, lx_(16), 4.34, GOLD, 1.25)
text(s, lx_(16) + 0.06, 3.78, 2.5, 0.2, P("검수 통과 = 매출 인식", M8G), wrap=False)
for m in (0, 9, 14, 16, 100):
    al = {0: "l", 14: "r", 16: "l", 100: "r"}.get(m, "c")
    xo = {0: 0, 14: -0.83, 16: 0.05, 100: -0.8}.get(m, -0.4)
    text(s, lx_(m) + xo, 4.36, 0.8, 0.2, P(f"{m}", M8, a=al), wrap=False)
mix = Table(s, ML, 4.72, [2.3, 1.15, 1.15, 1.15, 1.167], [0.34, 0.31, 0.31, 0.31, 0.33])
for c_, h_ in enumerate(["부문 · 억원", "2023A", "2025A", "2027E", "비중 23→27E"]):
    mix.cell(0, c_, P(h_, TH, a="l" if c_ == 0 else "r"))
mix.hline(0, GOLD, 0.5)
for r, (nm, arr) in enumerate([("하이브리드 본딩", HB), ("TC 본더", TC), ("서비스·부품", SV)], start=1):
    mix.cell(r, 0, P(nm, N11))
    for c_, k in enumerate((0, 2, 4), start=1):
        mix.cell(r, c_, P(fmt(arr[k]), N11, a="r"))
    sh0, sh1 = arr[0] / REV[0] * 100, arr[4] / REV[4] * 100
    mix.cell(r, 4, P(f"{sh0:.1f}→{sh1:.1f}%", N11G if nm == "서비스·부품" else S("reg", 11, MUT), a="r"))
    mix.hline(r, PNL, 0.75)
mix.cell(4, 0, P("매출액", N11B))
for c_, k in enumerate((0, 2, 4), start=1):
    mix.cell(4, c_, P(fmt(REV[k]), N11B, a="r"))
mix.cell(4, 4, P("100.0%", N11B, a="r"))
mix.hline(3, GOLD, 0.5)
mix.finalize()
box(s, X5, 4.72, C5, 1.6, fill=PNL, line=GOLD, lw=0.5)
text(s, X5 + 0.16, 4.86, C5 - 0.32, 0.24, P("RECURRING REVENUE", S("med", 11, GOLD, spc=1.2)), wrap=False)
text(s, X5 + 0.16, 5.18, C5 - 0.32, 1.05, P("서비스·부품 매출은 60억원(2023)에서 520억원(2027E)으로 늘어 비중이 5.4%에서 9.2%로 오른다. 설치 기반 312대가 장비 사이클의 골을 받친다.", S("reg", 13, TXT), ls=1.4))
note(s, "관계 기간은 하이브리드 본더 1대 기준 평균. 서비스 매출 = 설치 장비가 × 연 4% 내외.", "회사 제시(2026.09), 증권신고서 '사업의 내용'")

# ═════════════════════════════ 11 히어로 차트 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 히어로 차트] 슬라이드 전폭을 쓰는 두 개의 네이티브 차트: 위는 매출 막대(실적 #3A5A85, 최근 실적 오프화이트, 추정 골드 윤곽), 아래는 영업이익률 라인(골드). 두 차트는 같은 플롯 x 범위(0.02~0.98)를 써서 연도 축이 정렬된다. 데이터는 replace_data()로 바꾸고, CAGR 브래킷 두 개와 실적/추정 구분선은 bar_geom으로 다시 놓는다.")
head(s, "02 · BUSINESS & FINANCIALS", "매출은 2년 만에 2.6배가 됐고, 영업이익률은 2027E 22.0%까지 오른다", right="억원 · K-IFRS 연결 · 12월 결산")
text(s, ML, 1.8, 5.0, 0.3, P([("매출액  ", S(SER6, 14, TXT)), ("억원", N10M)]), wrap=False)
cd = CategoryChartData(); cd.categories = YRS; cd.add_series("매출액", REV, number_format="#,##0")
CX, CY, CWd, CHt = ML, 2.0, CW, 3.3
PL = (0.02, 0.16, 0.96, 0.72)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(CX), E(CY), E(CWd), E(CHt), cd).chart
chart_base(ch, 11, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 7000
axis_style(ch.category_axis, MUT, 11, line=NAVL, lw=0.75)
pl = ch.plots[0]; pl.gap_width = 67; ser = pl.series[0]
fill_of(ser.format, NAVL)
fill_of(ser.points[2].format, TXT)
for i in (3, 4):
    fill_of(ser.points[i].format, None, line=GOLD, lw=0.75)
dlabels(ser, 14, TXT, "#,##0", XL_LABEL_POSITION.OUTSIDE_END)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CHt, PL, 5, 67, 7000)
bracket(s, cc(0), cc(2) - 0.06, vy(2940) - 0.44, vy(1120) - 0.34, vy(2940) - 0.34, f"CAGR {cagr(REV[0], REV[2]):.1f}%")
bracket(s, cc(2) + 0.06, cc(4), vy(5650) - 0.44, vy(2940) - 0.34, vy(5650) - 0.34, f"CAGR {cagr(REV[2], REV[4]):.1f}%")
xs = (cc(2) + cc(3)) / 2
line(s, xs, vy(4300), xs, PY + PH, NAVL, 0.75, dash="dash")
text(s, xs - 1.05, vy(4300) - 0.02, 1.0, 0.2, P("ACTUAL", M8, a="r"), wrap=False)
text(s, xs + 0.06, vy(4300) - 0.02, 1.0, 0.2, P("ESTIMATE", M8), wrap=False)
line(s, ML, 5.36, MR, 5.36, PNL, 0.75)
text(s, ML, 5.46, 1.6, 0.3, P([("영업이익률  ", S(SER6, 14, TXT)), ("%", N10M)]), wrap=False)
cd = CategoryChartData(); cd.categories = YRS; cd.add_series("영업이익률", [round(v, 1) for v in OPM], number_format="0.0")
ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, E(ML), E(5.4), E(CW), E(0.98), cd).chart
chart_base(ch, 11, MUT, plot_layout=(0.02, 0.32, 0.96, 0.6))
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 25
axis_style(ch.category_axis, visible=False)
sr = ch.plots[0].series[0]
sr.smooth = False
sr.format.line.color.rgb = rgb(GOLD); sr.format.line.width = Pt(1.25)
sr.marker.style = XL_MARKER_STYLE.CIRCLE; sr.marker.size = 7
fill_of(sr.marker.format, GOLD, line=GOLD, lw=1.0)
for i in (3, 4):
    fill_of(sr.points[i].marker.format, BG, line=GOLD, lw=1.0)
dlabels(sr, 12, TXT, '0.0"%"', XL_LABEL_POSITION.ABOVE)
chart_fonts(ch)
note(s, "2026E·2027E는 회사 추정치(2026.10). CAGR 2023–2025 = (2,940 ÷ 1,120)^(1/2) − 1, 2025–2027E = (5,650 ÷ 2,940)^(1/2) − 1.",
     "회사 감사보고서(2023–2025), 증권신고서")

# ═════════════════════════════ 12 손익계산서 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 요약 손익계산서] 네이티브 표 전폭. 헤더 아래 골드 0.5pt 룰, 행 사이 #1F3A5F 룰, 소계(영업이익·순이익) 위 골드 룰 + SemiBold. 강조 셀은 1개만 골드 텍스트(공모가 산정 기준 이익). 실적/추정 구분은 표 위 등폭 라벨로 한다. 숫자를 바꾸면 CAGR 열과 다른 장의 같은 값(p.11·p.16·p.17)을 함께 고친다.")
head(s, "02 · BUSINESS & FINANCIALS", "2026E 순이익 690억원이 희망 공모가 산정의 기준 이익이다", right="억원 · K-IFRS 연결")
cw = [3.15] + [1.25] * 5 + [1.3, 1.3]
rows = [("매출액", REV, "sum"), ("하이브리드 본딩", HB, "sub"), ("TC 본더", TC, "sub"), ("서비스·부품", SV, "sub"),
        ("매출총이익", GP, "line"), ("매출총이익률", [g / r * 100 for g, r in zip(GP, REV)], "pct"),
        ("판매비와관리비", SGA, "line"), ("영업이익", OP, "total"), ("영업이익률", OPM, "pct"),
        ("EBITDA", EBITDA, "line"), ("당기순이익", NI, "total"), ("순이익률", [n / r * 100 for n, r in zip(NI, REV)], "pct"),
        ("주당순이익(원) · 상장 후 4,000만주", EPS, "eps")]
tb = Table(s, ML, 1.98, cw, [0.4] + [0.305] * len(rows))
x_a0 = ML + cw[0]
text(s, x_a0, 1.66, 3 * 1.25, 0.2, P("ACTUAL", M8, a="c"), wrap=False)
text(s, x_a0 + 3.75, 1.66, 2 * 1.25, 0.2, P("ESTIMATE", M8, a="c"), wrap=False)
line(s, x_a0 + 0.08, 1.88, x_a0 + 3.75 - 0.08, 1.88, NAVL, 0.5)
line(s, x_a0 + 3.75 + 0.08, 1.88, x_a0 + 6.25 - 0.08, 1.88, NAVL, 0.5)
for c_, h_ in enumerate(["억원"] + YRS + ["CAGR 23–25", "CAGR 25–27E"]):
    tb.cell(0, c_, P(h_, TH, a="l" if c_ == 0 else "r"))
tb.hline(0, GOLD, 0.5)
for r, (nm, arr, kind) in enumerate(rows, start=1):
    bold = kind in ("sum", "total")
    lst = N11B if bold else (S("reg", 10, MUT) if kind in ("sub", "pct") else N11)
    tb.cell(r, 0, P(nm, lst), ml=0.26 if kind in ("sub", "pct") else 0.06)
    for k in range(5):
        if kind == "pct":
            v = f"{arr[k]:.1f}%"
        elif kind == "eps":
            v = fmt(int(round(arr[k])))
        else:
            v = fmt(arr[k])
        st = N11G if (nm == "당기순이익" and k == 3) else lst
        tb.cell(r, 1 + k, P(v, st, a="r"))
    if kind == "pct":
        g1, g2 = arr[2] - arr[0], arr[4] - arr[2]
        c1, c2 = f"+{g1:.1f}%p", f"+{g2:.1f}%p"
    else:
        c1, c2 = f"{cagr(arr[0], arr[2]):.1f}%", f"{cagr(arr[2], arr[4]):.1f}%"
    tb.cell(r, 6, P(c1, lst, a="r")); tb.cell(r, 7, P(c2, lst, a="r"))
    tb.hline(r, PNL, 0.75)
    if kind == "total":
        tb.hline(r - 1, GOLD, 0.5)
tb.finalize()
note(s, "EBITDA = 영업이익 + 감가상각비. 주당순이익 = 당기순이익 ÷ 상장 후 40,000,000주. 비율 행의 CAGR 열은 %p 변화. 2026E 순이익 × 피어 PER 28.4배 → p.17.",
     "회사 감사보고서(2023–2025), 회사 추정치(2026.10)")

divider(3, "밸류에이션", "피어 PER 28.4배로 구한 주당 평가가액 48,990원에서 10.2~26.5%를 할인해 밴드를 정했다.",
        [(14, "피어 5개사 비교"), (15, "성장–수익성 매트릭스"), (16, "밸류에이션 풋볼필드"), (17, "희망 공모가 산정")])

# ═════════════════════════════ 14 피어 비교표 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 피어 비교표 + 선정 퍼널] 왼쪽 네이티브 표: 헤더 골드 룰, 평균 행 위 골드 룰 + SemiBold, 자사 행은 골드 1pt 룰 아래 골드 텍스트(강조 행 1개). 오른쪽 퍼널은 모집단 수에 비례하지 않고 단계 순서를 보이는 폭 감소 적층이다. 피어를 바꾸면 평균·중간값을 다시 계산하고 p.15·p.16의 배수 범위도 함께 고친다.")
head(s, "03 · VALUATION", "국내외 피어 5개사의 2026E PER 평균은 28.4배, 율하정밀은 밴드 기준 20.9~25.5배다", right="2026.11.20 종가 기준")
pcw = [2.0, 0.55, 0.95, 1.1, 1.1, 1.05, 1.25]
prh = [0.56] + [0.44] * 5 + [0.36, 0.36, 0.5]
tb = Table(s, ML, 1.85, pcw, prh)
for c_, h_ in enumerate(["회사", "국가", "시가총액\n조원", "매출 CAGR\n2023–25", "영업이익률\n2025", "PER\n2026E", "EV/EBITDA\n2026E"]):
    tb.cell(0, c_, P(h_, TH, a="l" if c_ < 2 else "r", ls=1.1))
tb.hline(0, GOLD, 0.5)
for r, p_ in enumerate(PEERS, start=1):
    tb.cell(r, 0, [P(p_[0], N11, ls=1.0), P(p_[2], S("reg", 8, MUT), ls=1.0)])
    tb.cell(r, 1, P(p_[1], S("mono", 10, MUT)))
    for c_, (v, f_) in enumerate([(p_[3], "{:.1f}"), (p_[4], "{:.1f}%"), (p_[5], "{:.1f}%"), (p_[6], "{:.1f}x"), (p_[7], "{:.1f}x")], start=2):
        tb.cell(r, c_, P(f_.format(v), N11, a="r"))
    tb.hline(r, PNL, 0.75)
for r, (lab, fn, st) in enumerate([("평균", avg, N11B), ("중간값", med, S("reg", 11, MUT))], start=6):
    tb.cell(r, 0, P(lab, st)); tb.cell(r, 1, P("", st))
    for c_, (k, f_) in enumerate([(3, "{:.1f}"), (4, "{:.1f}%"), (5, "{:.1f}%"), (6, "{:.1f}x"), (7, "{:.1f}x")], start=2):
        tb.cell(r, c_, P(f_.format(fn(k)), st, a="r"))
tb.hline(5, GOLD, 0.5)
tb.hline(7, GOLD, 1.0)
yl = [("율하정밀", N11G), ("KR", S("mono", 10, GOLD)), ("1.44–1.76", N11G), ("62.0%", N11G), ("18.0%", N11G), ("20.9–25.5x", N11G), ("12.1–14.9x", N11G)]
for c_, (v, st) in enumerate(yl):
    if c_ == 0:
        tb.cell(8, 0, [P(v, st, ls=1.0), P("희망 공모가 밴드 기준", S("reg", 8, GOLD), ls=1.0)])
    else:
        tb.cell(8, c_, P(v, st, a="l" if c_ < 2 else "r"))
tb.hline(8, GOLD, 0.5)
tb.finalize()
FX = 9.1
text(s, FX, 1.85, MR - FX, 0.24, P("PEER SELECTION", LBL), wrap=False)
FN = [(38, "1차 모집단", "글로벌 반도체 후공정\n장비 상장사", 1.9, PNL, None),
      (11, "2차 필터", "본딩 장비 매출 비중\n30% 이상", 1.15, NAV2, None),
      (5, "최종 피어", "컨센서스 3건 이상\n시가총액 1조원 이상", 0.55, NAVL, GOLD)]
for i, (n_, lb, ds, w_, c_, ol) in enumerate(FN):
    y = 2.3 + i * 1.22
    box(s, FX, y, w_, 0.86, fill=c_, line=ol, lw=1.0)
    text(s, FX + 0.1, y + 0.08, 1.0, 0.5, P(str(n_), S(SER6, 26, TXT)), wrap=False)
    text(s, FX + 2.05, y + 0.02, MR - FX - 2.05, 0.24, P(lb, S("med", 11, GOLD if ol else TXT)), wrap=False)
    text(s, FX + 2.05, y + 0.3, MR - FX - 2.05, 0.5, P(ds, S("reg", 10, MUT), ls=1.2))
    if i < 2:
        line(s, FX + 0.25, y + 0.86, FX + 0.25, y + 1.22, NAVL, 0.75)
note(s, "율하정밀 시가총액·배수는 희망 공모가 36,000~44,000원 × 40,000,000주. EV = 시가총액 − 공모 후 순현금(밴드 하단 2,505억원, 상단 2,971억원). 해외 피어는 동일일 환율로 원화 환산.",
     "가상 금융정보 단말(2026.11.20), 대표주관회사")

# ═════════════════════════════ 15 성장–수익성 매트릭스 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 2×2 매트릭스(네이티브 산점도)] x = 매출 CAGR, y = 영업이익률. 십자축은 피어 평균에 골드 0.5pt 헤어라인으로 긋고, 피어는 골드 윤곽 원, 자사는 골드 솔리드, 추정 위치는 윤곽 원 + 점선 화살표. 산점도 데이터를 바꾸면 fx()/fy()로 십자선·라벨·화살표를 다시 놓는다.")
head(s, "03 · VALUATION", "율하정밀의 성장률은 피어 평균의 2.5배이고, 이익률 격차 4.0%p는 2027E에 해소된다")
xd = XyChartData()
s1 = xd.add_series("피어")
for p_ in PEERS:
    s1.add_data_point(p_[4], p_[5])
s2 = xd.add_series("율하정밀 2025"); s2.add_data_point(62.0, 18.0)
s3 = xd.add_series("율하정밀 2027E"); s3.add_data_point(round(cagr(REV[2], REV[4]), 1), 22.0)
SX, SY, SW, SHh = ML, 1.85, 8.1, 4.45
SPL = (0.07, 0.03, 0.9, 0.86)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(SX), E(SY), E(SW), E(SHh), xd).chart
chart_base(ch, 10, MUT, plot_layout=SPL)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, MUT, 10, line=NAVL, lw=0.75); axis_style(ya, MUT, 10, line=NAVL, lw=0.75)
xa.minimum_scale, xa.maximum_scale, xa.major_unit = 0, 70, 10
ya.minimum_scale, ya.maximum_scale, ya.major_unit = 10, 30, 5
for ax_ in (xa, ya):
    ax_.tick_labels.number_format = '0"%"'; ax_.tick_labels.number_format_is_linked = False
for k, sr in enumerate(ch.plots[0].series):
    sr.format.line.fill.background()
    sr.marker.style = XL_MARKER_STYLE.CIRCLE
    sr.marker.size = [10, 13, 11][k]
    fill_of(sr.marker.format, GOLD if k == 1 else None, line=GOLD, lw=0.75)
chart_fonts(ch)
X_, Y_, W_, H_ = SX + SPL[0] * SW, SY + SPL[1] * SHh, SPL[2] * SW, SPL[3] * SHh
fxs = lambda v: X_ + v / 70 * W_
fys = lambda v: Y_ + H_ * (1 - (v - 10) / 20)
line(s, fxs(25.1), Y_, fxs(25.1), Y_ + H_, GOLD, 0.5)
line(s, X_, fys(22.0), X_ + W_, fys(22.0), GOLD, 0.5)
text(s, fxs(25.1) + 0.06, Y_ + H_ - 0.24, 1.6, 0.2, P("피어 평균 25.1%", M8G), wrap=False)
text(s, X_ + W_ - 1.6, fys(22.0) - 0.24, 1.6, 0.2, P("피어 평균 22.0%", M8G, a="r"), wrap=False)
QS = S(SER4, 14, MUT)
text(s, X_ + W_ - 2.6, Y_ + 0.08, 2.5, 0.3, P("고성장 · 고수익", QS, a="r"), wrap=False)
text(s, fxs(25.1) - 2.6, Y_ + 0.08, 2.5, 0.3, P("저성장 · 고수익", QS, a="r"), wrap=False)
text(s, X_ + 0.12, Y_ + H_ - 0.62, 2.5, 0.3, P("저성장 · 저수익", QS), wrap=False)
text(s, X_ + W_ - 3.0, Y_ + H_ - 0.62, 2.9, 0.3, P("고성장 · 이익률 확대 구간", QS, a="r"), wrap=False)
offs = {"미르세미텍": (0.12, -0.12), "소담테크": (0.12, -0.1), "Veldt Systems": (0.12, -0.12), "Kaito Bonding": (0.12, -0.1), "Arcadia Packaging": (0.12, 0.13)}
for p_ in PEERS:
    dx, dy = offs[p_[0]]
    text(s, fxs(p_[4]) + dx, fys(p_[5]) + dy, 1.8, 0.2, P(p_[0], S("reg", 10, TXT)), wrap=False)
x25, y25 = fxs(62.0), fys(18.0)
x27, y27 = fxs(cagr(REV[2], REV[4])), fys(22.0)
line(s, x25 - 0.1, y25 - 0.04, x27 + 0.15, y27 + 0.05, GOLD, 0.75, dash="dash", tail="triangle")
text(s, x25 - 1.9, y25 + 0.14, 2.0, 0.24, P("율하정밀 2025", N11G, a="r"), wrap=False)
text(s, x27 + 0.12, y27 - 0.32, 2.0, 0.22, P("2027E · 38.6% / 22.0%", S("reg", 10, GOLD)), wrap=False)
text(s, X_ + 0.08, Y_ + 0.08, 2.0, 0.2, P("↑ 영업이익률", M8), wrap=False)
text(s, X_ + W_ - 2.3, Y_ + H_ - 0.24, 2.25, 0.2, P("매출 CAGR 2023–25 →", M8, a="r"), wrap=False)
RX_ = 9.25
text(s, RX_, 1.85, MR - RX_, 0.24, P("READING THE MATRIX", LBL), wrap=False)
RD = [("01", "성장률 62.0%", "피어 평균 25.1%의 2.5배이고, 피어 최고치 41.5%보다 20.5%p 높다."),
      ("02", "영업이익률 18.0%", "피어 평균 22.0%보다 4.0%p 낮다. 공모가 할인 폭을 정한 근거다."),
      ("03", "2027E 22.0%", "평택 2공장 가동과 서비스 비중 9.2%로 피어 평균에 도달한다.")]
for i, (no, hd, bd) in enumerate(RD):
    y = 2.25 + i * 1.32
    line(s, RX_, y, MR, y, GOLD if i == 0 else PNL, 0.5 if i == 0 else 0.75)
    text(s, RX_, y + 0.14, 0.5, 0.22, P(no, S("mono", 11, GOLD)), wrap=False)
    text(s, RX_ + 0.5, y + 0.1, MR - RX_ - 0.5, 0.3, P(hd, S(SER6, 14, TXT)), wrap=False)
    text(s, RX_ + 0.5, y + 0.46, MR - RX_ - 0.5, 0.8, P(bd, S("reg", 11, MUT), ls=1.35))
note(s, "x축 = 매출 CAGR 2023–2025, y축 = 2025년 영업이익률. 십자선 = 피어 5개사 단순 평균. 2027E 점은 2025–2027E CAGR과 2027E 영업이익률.",
     "p.14 피어 비교표, 회사 추정치(2026.10)")

# ═════════════════════════════ 16 풋볼필드 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 밸류에이션 풋볼필드(히어로)] 네이티브 누적 가로 막대: 투명 기준 계열(하단값) + 범위 계열(상단−하단). 차트 뒤에 희망 공모가 코리도(네이비 반투명 + 골드 점선 경계)를 깔고, 막대 안 흰 눈금은 방법별 중간값이다. 값을 바꾸면 replace_data() 후 vx() 축척(30,000~62,000원)으로 라벨·눈금·코리도를 다시 놓는다. 가격 축은 구간을 나타내므로 0에서 시작하지 않는다.")
head(s, "03 · VALUATION", "희망 공모가 상단 44,000원은 네 가지 평가 방법의 중간값보다 9.0~15.2% 낮다", right="KRW / 주 · 상장 후 4,000만주")
FXc, FYc, FWc, FHc = 3.95, 2.05, 8.717, 4.0
FPL = (0.0, 0.0, 1.0, 0.9)
VMIN, VMAX = 30000, 62000
vx = lambda v: FXc + (v - VMIN) / (VMAX - VMIN) * FWc
PYb = FYc + FHc * 0.9
c = box(s, vx(BAND[0]), FYc - 0.07, vx(BAND[1]) - vx(BAND[0]), PYb - FYc + 0.14, fill=PNL)
set_fill(c, PNL, alpha=0.6)
for v in range(30000, 60001, 5000):
    line(s, vx(v), FYc, vx(v), PYb, PNL, 0.5)
    text(s, vx(v) - 0.5, PYb + 0.08, 1.0, 0.2, P(fmt(v), S("mono", 10, MUT), a="c"), wrap=False)
for v in BAND:
    line(s, vx(v), FYc - 0.07, vx(v), PYb + 0.07, GOLD, 0.75, dash="dash")
text(s, vx(BAND[0]), FYc - 0.32, vx(BAND[1]) - vx(BAND[0]), 0.22, P("희망 공모가 밴드", S("semi", 10, GOLD), a="c"), wrap=False)
rowsF = METHODS + [("희망 공모가 밴드", f"평가가액 {fmt(FAIR)}원 대비 10.2–26.5% 할인", BAND[0], BAND[1])]
cd = CategoryChartData(); cd.categories = [r[0] for r in rowsF]
cd.add_series("하단", [r[2] for r in rowsF], number_format="#,##0")
cd.add_series("범위", [r[3] - r[2] for r in rowsF], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, E(FXc), E(FYc), E(FWc), E(FHc), cd).chart
chart_base(ch, 10, MUT, plot_layout=FPL)
axis_style(ch.value_axis, visible=False); ch.value_axis.minimum_scale = VMIN; ch.value_axis.maximum_scale = VMAX
axis_style(ch.category_axis, visible=False); ch.category_axis.reverse_order = True
pl = ch.plots[0]; pl.gap_width = 80; pl.overlap = 100
fill_of(pl.series[0].format, None)
fill_of(pl.series[1].format, NAVL)
fill_of(pl.series[1].points[4].format, None, line=GOLD, lw=1.0)
chart_fonts(ch)
cy_, bh, _, _ = bar_geom(FXc, FYc, FWc, FHc, FPL, 5, 80, VMAX, VMIN, horizontal=True)
for i, (nm, basis, lo_, hi_) in enumerate(rowsF):
    yc = cy_(i)
    band = i == 4
    text(s, ML, yc - 0.3, 3.2, 0.3, P(nm, S(SER6, 14, GOLD if band else TXT)), wrap=False)
    text(s, ML, yc - 0.02, 3.25, 0.22, P(basis, S("reg", 10, MUT)), wrap=False)
    mid = (lo_ + hi_) / 2
    text(s, ML, yc + 0.18, 3.2, 0.2, P(f"중간값 {fmt(int(mid + 0.5))}", S("mono", 8, GOLD if band else MUT)), wrap=False)
    if band:
        text(s, vx(lo_) - 1.08, yc - 0.12, 1.0, 0.24, P(fmt(lo_), N11G, a="r"), wrap=False)
        text(s, vx(hi_) + 0.08, yc - 0.12, 1.0, 0.24, P(fmt(hi_), N11G), wrap=False)
    else:
        text(s, vx(lo_) + 0.08, yc - 0.12, 1.0, 0.24, P(fmt(lo_), S("reg", 11, TXT)), wrap=False)
        text(s, vx(hi_) + 0.08, yc - 0.12, 1.0, 0.24, P(fmt(hi_), S("reg", 11, TXT)), wrap=False)
        line(s, vx(mid), yc - bh / 2 - 0.05, vx(mid), yc + bh / 2 + 0.05, TXT, 1.5)
note(s, "주당 가치 = 지분가치 ÷ 상장 후 40,000,000주. EV/EBITDA는 공모 후 순현금 2,738억원(밴드 중간값)을 더했다. 막대 안 흰 눈금 = 방법별 중간값.",
     "p.14 피어 비교표, 회사 추정치(2026.10), 대표주관회사 DCF 모형")

# ═════════════════════════════ 17 공모가 산정 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 희망 공모가 산정 브리지] 위는 등식 스트립(네이비 패널 5개 + 골드 연산자), 마지막 결과 노드만 골드 1pt. 아래 왼쪽은 평가가액에서 밴드까지의 할인을 레인지 바로, 오른쪽은 최근 비교 IPO 할인율 표. 순이익·PER·주식수 중 하나를 바꾸면 등식 전체와 할인율을 다시 계산한다.")
head(s, "03 · VALUATION", f"피어 PER 28.4배로 구한 주당 평가가액 {fmt(FAIR)}원에 10.2~26.5% 할인을 적용했다")
EQ = [("2026E 순이익", [("690", S(SER6, 26, TXT)), ("억원", S("reg", 13, MUT))], "p.12 손익계산서", False),
      ("적용 PER", [("28.4", S(SER6, 26, TXT)), ("배", S("reg", 13, MUT))], "피어 5개사 평균", False),
      ("평가 시가총액", [(fmt(VAL_MCAP), S(SER6, 26, TXT)), ("억원", S("reg", 13, MUT))], "690 × 28.4", False),
      ("상장 후 주식수", [("4,000", S(SER6, 26, TXT)), ("만주", S("reg", 13, MUT))], "상장 전 3,400 + 신주 600", False),
      ("주당 평가가액", [(fmt(FAIR), S(SER6, 26, TXT)), ("원", S("reg", 13, MUT))], "19,596억원 ÷ 4,000만주", True)]
OPS = ["×", "=", "÷", "="]
enw, eg = 2.04, 0.45
for j, (lb, val, sb, key) in enumerate(EQ):
    x = ML + j * (enw + eg)
    box(s, x, 1.92, enw, 1.38, fill=PNL, line=GOLD, lw=1.0 if key else 0.5)
    text(s, x + 0.15, 2.04, enw - 0.3, 0.22, P(lb, S("reg", 10, GOLD if key else MUT)), wrap=False)
    text(s, x + 0.15, 2.36, enw - 0.3, 0.5, P(val), wrap=False)
    text(s, x + 0.15, 2.94, enw - 0.3, 0.22, P(sb, S("reg", 10, MUT)), wrap=False)
    if j < 4:
        text(s, x + enw, 2.33, eg, 0.5, P(OPS[j], S(SER4, 26, GOLD), a="c"), wrap=False)
DX0, DXW = ML, 6.713
dx = lambda v: DX0 + (v - 30000) / 20000 * DXW
text(s, DX0, 3.62, 4.0, 0.2, P("DISCOUNT TO FAIR VALUE · KRW / 주", M8), wrap=False)
for v in (30000, 35000, 40000, 45000):
    text(s, dx(v) - (0 if v == 30000 else 0.45), 4.0, 0.9, 0.2, P(fmt(v), M8, a="l" if v == 30000 else "c"), wrap=False)
line(s, DX0, 4.5, DX0 + DXW, 4.5, NAVL, 0.75)
for v in range(30000, 50001, 5000):
    line(s, dx(v), 4.44, dx(v), 4.56, NAVL, 0.75)
box(s, dx(BAND[0]), 4.4, dx(BAND[1]) - dx(BAND[0]), 0.2, fill=PNL, line=GOLD, lw=0.75)
line(s, dx(FAIR), 4.22, dx(FAIR), 4.78, TXT, 1.25)
text(s, dx(FAIR) - 2.0, 3.92, 2.05, 0.24, P(f"평가가액 {fmt(FAIR)}", S("semi", 11, TXT), a="r"), wrap=False)
line(s, dx(FAIR), 4.92, dx(BAND[1]), 4.92, GOLD, 0.75, tail="triangle")
text(s, dx(BAND[1]), 4.97, dx(FAIR) - dx(BAND[1]), 0.22, P("−10.2%", S("semi", 10, GOLD), a="c"), wrap=False)
line(s, dx(FAIR), 5.3, dx(BAND[0]), 5.3, GOLD, 0.75, tail="triangle")
text(s, dx(BAND[0]), 5.35, dx(FAIR) - dx(BAND[0]), 0.22, P("−26.5% → 밴드 하단 36,000", S("semi", 10, GOLD), a="c"), wrap=False)
text(s, DX0, 5.72, DXW, 0.55, P("할인율은 최근 반도체 장비 IPO 4건 평균(상단 11.8%, 하단 26.4%)과 같은 구간에 둔다. 밴드 중간값 40,000원은 2026E PER 23.2배다.", S("reg", 11, MUT), ls=1.35))
text(s, X5, 3.62, C5, 0.2, P("RECENT SECTOR IPO DISCOUNTS", M8), wrap=False)
IP = [("가람에이티 · 2025.03", "11.8%", "25.6%", "밴드 상단"), ("누리온 · 2025.09", "13.5%", "28.2%", "상단 초과"),
      ("벼리솔루션 · 2026.04", "9.7%", "24.9%", "밴드 상단"), ("해윰테크 · 2026.08", "12.1%", "26.8%", "밴드 중간")]
tb = Table(s, X5, 3.88, [1.95, 0.9, 0.9, 1.133], [0.36] + [0.31] * 4 + [0.31, 0.34])
for c_, h_ in enumerate(["회사 · 상장월", "상단 할인", "하단 할인", "확정 위치"]):
    tb.cell(0, c_, P(h_, TH, a="l" if c_ == 0 else "r"))
tb.hline(0, GOLD, 0.5)
for r, row in enumerate(IP, start=1):
    for c_, v in enumerate(row):
        tb.cell(r, c_, P(v, S("reg", 10, TXT) if c_ < 3 else S("reg", 10, MUT), a="l" if c_ == 0 else "r"))
    tb.hline(r, PNL, 0.75)
for c_, v in enumerate(["평균", "11.8%", "26.4%", "—"]):
    tb.cell(5, c_, P(v, S("semi", 10, TXT), a="l" if c_ == 0 else "r"))
tb.hline(4, GOLD, 0.5)
for c_, v in enumerate(["율하정밀", "10.2%", "26.5%", "수요예측 예정"]):
    tb.cell(6, c_, P(v, S("semi", 10, GOLD), a="l" if c_ == 0 else "r"))
tb.hline(5, GOLD, 1.0); tb.hline(6, GOLD, 0.5)
tb.finalize()
note(s, f"할인율 = 1 − 공모가 ÷ 평가가액 {fmt(FAIR)}원. 비교 IPO는 2025~2026년 유가증권·코스닥 반도체 장비 상장 4건(가상).",
     "대표주관회사, 각 사 증권신고서(가상)")

divider(4, "공모 구조·주주 구성", "공모 후 최대주주 지분은 37.4%, 상장일 유통 가능 물량은 26.3%로 묶는다.",
        [(19, "공모 구조와 주주 구성"), (20, "공모자금 사용 계획"), (21, "공모 일정")])

# ═════════════════════════════ 19 공모 구조·주주 구성 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 공모 구조 + 캡 테이블] 왼쪽 위는 폭 비례 적층 2단(발행 구분 → 배정 대상), 아래는 상장 전후 주주 표(강조 셀 1개 골드). 오른쪽은 네이티브 100% 누적 막대(상장 전/후)이고 공모주주 세그먼트만 골드다. 주식수를 바꾸면 표·막대 데이터·세그먼트 % 라벨·유통 가능 물량을 함께 다시 계산한다.")
head(s, "04 · OFFERING & OWNERSHIP", "공모 후 최대주주 지분은 37.4%, 상장일 유통 가능 물량은 26.3%다", right="만주 · 상장 후 4,000만주")
text(s, ML, 1.82, 3.0, 0.2, P("발행 구분 · 공모 800만주", M8), wrap=False)
x = ML
for nm, v, c_ in [("신주 600만주 · 75%", 600, NAVL), ("구주매출 200만주 · 25%", 200, NAV2)]:
    w_ = C7 * v / 800
    box(s, x, 2.05, w_, 0.42, fill=c_, line=BG, lw=1.0, paras=P(nm, S("reg", 10, TXT)), inset=0.08, anchor="m")
    x += w_
text(s, ML, 2.66, 3.0, 0.2, P("배정 대상", M8), wrap=False)
x = ML
for nm, v, c_ in [("기관 440만주 · 55%", 440, NAVL), ("일반 200만주 · 25%", 200, NAV2), ("우리사주 160 · 20%", 160, PNL)]:
    w_ = C7 * v / 800
    box(s, x, 2.89, w_, 0.42, fill=c_, line=BG, lw=1.0, paras=P(nm, S("reg", 10, TXT)), inset=0.06, anchor="m")
    x += w_
CAP = [("최대주주 등", 1496, 1496, "12개월"), ("재무적투자자 3곳", 1224, 1024, "1개월 612 · 미확약 412"),
       ("전략적투자자", 340, 340, "6개월"), ("임직원·기타", 340, 340, "12개월"), ("공모주주", 0, 800, "우리사주 160 · 12개월")]
assert sum(c[1] for c in CAP) == 3400 and sum(c[2] for c in CAP) == 4000
tb = Table(s, ML, 3.62, [1.6, 0.95, 0.8, 0.95, 0.8, 1.817], [0.5] + [0.32] * 5 + [0.34])
for c_, h_ in enumerate(["주주", "상장 전\n만주", "지분율", "상장 후\n만주", "지분율", "보호예수"]):
    tb.cell(0, c_, P(h_, TH, a="l" if c_ in (0, 5) else "r", ls=1.1))
tb.hline(0, GOLD, 0.5)
for r, (nm, a_, b_, lk) in enumerate(CAP, start=1):
    tb.cell(r, 0, P(nm, N11))
    tb.cell(r, 1, P(fmt(a_) if a_ else "—", N11, a="r"))
    tb.cell(r, 2, P(f"{a_ / 34:.1f}%" if a_ else "—", S("reg", 11, MUT), a="r"))
    tb.cell(r, 3, P(fmt(b_), N11, a="r"))
    tb.cell(r, 4, P(f"{b_ / 40:.1f}%", N11G if r == 1 else S("reg", 11, MUT), a="r"))
    tb.cell(r, 5, P(lk, S("reg", 10, MUT)))
    tb.hline(r, PNL, 0.75)
for c_, v in enumerate(["합계", "3,400", "100.0%", "4,000", "100.0%", "유통 가능 1,052 (26.3%)"]):
    tb.cell(6, c_, P(v, N11B if c_ < 5 else S("semi", 10, TXT), a="l" if c_ in (0, 5) else "r"))
tb.hline(5, GOLD, 0.5)
tb.finalize()
cd = CategoryChartData(); cd.categories = ["상장 전", "상장 후"]
CAPC = [TXT, MUT, NAVL, PNL, GOLD]
for nm, a_, b_, _ in CAP:
    cd.add_series(nm, [a_, b_], number_format="#,##0")
BX, BY, BW_, BH_ = 7.95, 1.85, 3.1, 4.4
BPL = (0.06, 0.02, 0.88, 0.88)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED_100, E(BX), E(BY), E(BW_), E(BH_), cd).chart
chart_base(ch, 11, MUT, plot_layout=BPL)
axis_style(ch.value_axis, visible=False)
axis_style(ch.category_axis, TXT, 11, line=NAVL, lw=0.75)
pl = ch.plots[0]; pl.gap_width = 70; pl.overlap = 100
for k, sr in enumerate(pl.series):
    fill_of(sr.format, CAPC[k], line=BG, lw=1.0)
chart_fonts(ch)
cc, bw, vy, (PX, PY, PW, PH) = bar_geom(BX, BY, BW_, BH_, BPL, 2, 70, 100)
cum = [[0], [0]]
for nm, a_, b_, _ in CAP:
    cum[0].append(cum[0][-1] + a_ / 34)
    cum[1].append(cum[1][-1] + b_ / 40)
for k in range(5):
    for j in range(2):
        lo_, hi_ = cum[j][k], cum[j][k + 1]
        if hi_ - lo_ >= 7:
            dark = CAPC[k] in (TXT, MUT, GOLD)
            text(s, cc(j) - bw / 2, (vy(lo_) + vy(hi_)) / 2 - 0.12, bw, 0.24,
                 P(f"{hi_ - lo_:.1f}%", S("semi", 11, BG if dark else TXT), a="c"), wrap=False)
    if k < 4:
        line(s, cc(0) + bw / 2, vy(cum[0][k + 1]), cc(1) - bw / 2, vy(cum[1][k + 1]), MUT, 0.5, dash="dash")
for k, (nm, a_, b_, _) in enumerate(CAP):
    ym = (vy(cum[1][k]) + vy(cum[1][k + 1])) / 2
    line(s, cc(1) + bw / 2 + 0.05, ym, 11.18, ym, NAVL, 0.5)
    text(s, 11.24, ym - 0.12, MR - 11.24, 0.24, P(nm, S("reg", 10, GOLD if k == 4 else TXT)), wrap=False)
note(s, "유통 가능 물량 = 기관 배정 440 + 일반 청약 200 + 재무적투자자 미확약 412 = 1,052만주(26.3%), 기관 의무보유확약 전 기준.",
     "증권신고서(2026.11.13), 대표주관회사")

# ═════════════════════════════ 20 공모자금 사용 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 공모자금 사용 계획] 네이티브 도넛 1개(조각 4개 이하, 핵심 조각만 골드) + 가운데 세리프 합계. 오른쪽 표의 첫 열 색 사각형이 범례다. 아래 레인지 바는 생산능력 증설(현재 → 목표)이며 추정 구간은 골드 윤곽이다. 금액을 바꾸면 도넛 데이터, 표 비중, 각주의 순유입 계산을 함께 고친다.")
head(s, "04 · OFFERING & OWNERSHIP", "신주 공모 순유입 2,328억원의 55.0%를 평택 2공장 증설에 쓴다", right="억원 · 밴드 중간값 40,000원 기준")
UP = [("시설투자", "평택 2공장 — 생산능력 연 120대 → 280대", 1280, "2027.01–2028.06", GOLD),
      ("연구개발", "차세대 W2W 본더 · 인라인 검사 모듈", 582, "2027–2029", TXT),
      ("운영자금", "원재료·반제품 재고 · 해외 서비스 거점 2곳", 349, "2027", NAVL),
      ("채무상환", "1공장 시설자금 차입금", 117, "2027.03", PNL)]
TOT = sum(u[2] for u in UP)
assert TOT == 2328
DS, DCX, DCY = 3.9, 2.85, 3.98
cd = CategoryChartData(); cd.categories = [u[0] for u in UP]; cd.add_series("금액", [u[2] for u in UP], number_format="#,##0")
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DCX - DS / 2), E(DCY - DS / 2), E(DS), E(DS), cd).chart
chart_base(ch, 10, MUT, plot_layout=(0.04, 0.04, 0.92, 0.92))
pl = ch.plots[0]; pl.vary_by_categories = False
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", "0"), ("c:holeSize", "74")):
    e = dn.find(qn(tag))
    if e is not None:
        e.set("val", val)
for i, u in enumerate(UP):
    fill_of(pl.series[0].points[i].format, u[4], line=BG, lw=1.5)
chart_fonts(ch)
text(s, DCX - 1.3, DCY - 0.5, 2.6, 0.55, P([("2,328", S(SER6, 26, TXT)), ("억원", S("reg", 13, MUT))], a="c"), wrap=False)
text(s, DCX - 1.3, DCY + 0.08, 2.6, 0.4, P("순유입 · 밴드 중간값", S("reg", 10, MUT), a="c"), wrap=False)
TX = 5.4
tb = Table(s, TX, 1.95, [0.3, 3.3, 1.05, 0.9, 1.717], [0.4] + [0.62] * 4 + [0.38])
for c_, h_ in enumerate(["", "용도", "금액", "비중", "집행 시기"]):
    tb.cell(0, c_, P(h_, TH, a="r" if c_ in (2, 3) else "l"))
tb.hline(0, GOLD, 0.5)
for r, (nm, ds, v, when, c_) in enumerate(UP, start=1):
    tb.cell(r, 1, [P(nm, S(SER6, 13, TXT), ls=1.05), P(ds, S("reg", 10, MUT), ls=1.15)])
    tb.cell(r, 2, P(fmt(v), N11, a="r"))
    tb.cell(r, 3, P(f"{v / TOT * 100:.1f}%", N11G if r == 1 else N11, a="r"))
    tb.cell(r, 4, P(when, S("mono", 10, MUT)))
    tb.hline(r, PNL, 0.75)
tb.cell(5, 1, P("합계", N11B)); tb.cell(5, 2, P(fmt(TOT), N11B, a="r")); tb.cell(5, 3, P("100.0%", N11B, a="r"))
tb.hline(4, GOLD, 0.5)
tb.finalize()
for r, u in enumerate(UP, start=1):
    x_, y_, w_, h_ = tb.cell_xy(r, 0)
    kv_swatch(s, x_ + 0.08, y_ + 0.15, u[4], outline=NAVL if u[4] == PNL else None)
text(s, TX, 5.5, 6.0, 0.2, P("생산능력 · 연간 장비 대수", M8), wrap=False)
CPW = MR - TX
cx_ = lambda v: TX + v / 300 * CPW
line(s, TX, 5.95, MR, 5.95, NAVL, 0.75)
box(s, TX, 5.86, cx_(120) - TX, 0.18, fill=NAVL)
box(s, cx_(120), 5.86, cx_(280) - cx_(120), 0.18, fill=None, line=GOLD, lw=0.75)
line(s, cx_(280), 5.74, cx_(280), 6.16, GOLD, 1.25)
text(s, cx_(120) - 2.0, 5.62, 1.95, 0.2, P("현재 120대", S("reg", 10, TXT), a="r"), wrap=False)
text(s, cx_(280) - 2.06, 5.62, 2.0, 0.2, P("2028.06 목표 280대", S("semi", 10, GOLD), a="r"), wrap=False)
for v in (0, 100, 200, 300):
    al = "l" if v == 0 else ("r" if v == 300 else "c")
    text(s, cx_(v) + (0 if v == 0 else (-0.6 if v == 300 else -0.3)), 6.08, 0.6, 0.2, P(str(v), M8, a=al), wrap=False)
note(s, "순유입 = 40,000원 × 신주 6,000,000주 − 발행 제비용 72억원(3.0%). 밴드 하단이면 2,095억원, 상단이면 2,561억원이며 차액은 운영자금에서 조정한다.",
     "증권신고서 '자금의 사용 목적'(2026.11.13)")

# ═════════════════════════════ 21 공모 일정 ═════════════════════════════
s = D.slide(L_BODY, notes="[02 본문 · IR 헤더 — 공모 일정 타임라인] 수평 축 0.75pt #3A5A85, 단일 날짜는 골드 윤곽 마름모(현재 단계만 솔리드), 기간은 축 위 레인지 바. 11월과 12월 사이는 축 생략 표시(//)로 끊는다. 날짜를 바꾸면 dxd() 축척(12.01~12.29)으로 마름모·막대·라벨을 옮기고, 아래 배정 표의 일정 열도 함께 고친다.")
head(s, "04 · OFFERING & OWNERSHIP", "12월 7일부터 수요예측을 거쳐 12월 29일 유가증권시장에 상장한다", right="2026년 · 영업일 기준")
AX = 3.4
dxd = lambda d: 2.6 + (d - 1) * 0.3464
line(s, ML, AX, 1.95, AX, NAVL, 0.75)
line(s, 2.2, AX, MR, AX, NAVL, 0.75)
for xo in (1.98, 2.08):
    line(s, xo, AX + 0.1, xo + 0.08, AX - 0.1, NAVL, 0.75)
for a_, b_, cur in [(1, 4, True), (7, 11, False), (16, 17, False)]:
    box(s, dxd(a_), AX - 0.07, dxd(b_) - dxd(a_), 0.14, fill=GOLD if cur else NAVL)
for x_, cur in [(1.017, False), (dxd(14), False), (dxd(21), False), (dxd(29), False)]:
    box(s, x_ - 0.07, AX - 0.07, 0.14, 0.14, fill=None, line=GOLD, lw=0.75, shape="diamond")
EV_ = [(1.017, "증권신고서 제출", "2026.11.13", "효력 발생 12.04", "up"),
       (dxd(1), "기관 투자설명회", "12.01–12.04 · 진행 중", "서울·홍콩·싱가포르 32회", "dn"),
       (dxd(7), "수요예측", "12.07–12.11", "기관 440만주 대상", "up"),
       (dxd(14), "공모가 확정", "12.14", "확정 공시 · 배정 통보", "dn"),
       (dxd(16), "일반 청약", "12.16–12.17", "200만주 · 균등 50%", "up"),
       (dxd(21), "납입·환불", "12.21", "청약 증거금 환불", "dn"),
       (dxd(29), "유가증권시장 상장", "12.29", "매매 개시 09:00", "up")]
for i, (x_, t1, t2, t3, pos) in enumerate(EV_):
    last = i == len(EV_) - 1
    bx = MR - 2.0 if last else x_
    al = "r" if last else "l"
    cur = i == 1
    if pos == "up":
        line(s, x_, 2.72, x_, AX - 0.1, NAVL, 0.5)
        yb_ = 1.96
    else:
        line(s, x_, AX + 0.1, x_, 3.72, NAVL, 0.5)
        yb_ = 3.78
    text(s, bx, yb_, 2.0, 0.28, P(t1, S(SER6, 13, GOLD if cur else TXT), a=al), wrap=False)
    text(s, bx, yb_ + 0.3, 2.0, 0.2, P(t2, S("mono", 10, GOLD if cur else MUT), a=al), wrap=False)
    text(s, bx, yb_ + 0.5, 2.0, 0.2, P(t3, S("reg", 10, MUT), a=al), wrap=False)
text(s, ML, 4.66, 4.0, 0.2, P("ALLOCATION BY STAGE", M8), wrap=False)
AL = [("수요예측", "12.07–12.11", "국내외 기관투자자", "440만주 · 55%", "의무보유확약 기간별 차등 배정"),
      ("일반 청약", "12.16–12.17", "개인 투자자", "200만주 · 25%", "균등 배정 50% · 비례 배정 50%"),
      ("우리사주", "12.16", "우리사주조합", "160만주 · 20%", "상장 후 12개월 보호예수")]
tb = Table(s, ML, 4.9, [1.7, 1.6, 2.4, 2.2, 4.1], [0.36] + [0.36] * 3)
for c_, h_ in enumerate(["단계", "일정", "대상", "배정 물량", "배정 방식"]):
    tb.cell(0, c_, P(h_, TH, a="r" if c_ == 3 else "l"))
tb.hline(0, GOLD, 0.5)
for r, row in enumerate(AL, start=1):
    for c_, v in enumerate(row):
        st = S(SER6, 12, TXT) if c_ == 0 else (S("mono", 10, MUT) if c_ == 1 else N11)
        tb.cell(r, c_, P(v, st, a="r" if c_ == 3 else "l"))
    tb.hline(r, PNL, 0.75)
tb.finalize()
note(s, "일정은 증권신고서 정정 시 변경된다. 수요예측 결과에 따라 공모가는 밴드 밖에서 확정될 가능성이 있다.", "증권신고서(2026.11.13), 대표주관회사")

# ═════════════════════════════ 22 툼스톤 마무리 ═════════════════════════════
s = D.slide(L_COVER, notes="[01 표지 레이아웃 — 툼스톤 마무리] 투자은행 딜 툼스톤(이중 골드 헤어라인 액자 안 가운데 정렬 고지) + 오른쪽 상장일 120pt 세리프와 IR 연락처. 이 장에서는 표지 플레이스홀더를 지웠다. 확정 후에는 '희망 공모가'를 확정 공모가로, NEW ISSUE 날짜를 납입일로 바꾼다.")
for ph in list(s.placeholders):
    ph._element.getparent().remove(ph._element)
TBX, TBY, TBW, TBH = ML, 0.7, 6.9, 5.85
box(s, TBX, TBY, TBW, TBH, fill=MID, line=GOLD, lw=0.75)
box(s, TBX + 0.1, TBY + 0.1, TBW - 0.2, TBH - 0.2, fill=None, line=GOLD, lw=0.5)
cx0, cw0 = TBX + 0.4, TBW - 0.8
TL = [(1.0, 0.2, P("NEW ISSUE · 2026년 12월", S("mono", 8, GOLD, spc=1.6), a="c")),
      (1.55, 0.5, P("율하정밀 주식회사", S(SER6, 26, TXT, spc=-0.3), a="c")),
      (2.1, 0.22, P("YULHA PRECISION CO., LTD.", S("med", 10, MUT, spc=2.0), a="c")),
      (2.62, 0.36, P("기명식 보통주 8,000,000주", S(SER4, 17, TXT), a="c")),
      (3.05, 0.26, P("희망 공모가 36,000 – 44,000원", S("reg", 13, TXT), a="c")),
      (3.35, 0.26, P("공모 금액 2,880 – 3,520억원", S("reg", 13, TXT), a="c")),
      (3.85, 0.22, P("유가증권시장 상장 예정 · 2026.12.29", S("reg", 11, MUT), a="c")),
      (4.45, 0.18, P("대표주관회사", S("reg", 8, MUT), a="c")),
      (4.66, 0.36, P("청람투자증권", S(SER6, 17, TXT), a="c")),
      (5.12, 0.18, P("공동주관회사", S("reg", 8, MUT), a="c")),
      (5.32, 0.3, P("도원증권", S(SER4, 14, TXT), a="c"))]
for y_, h_, p_ in TL:
    text(s, cx0, y_, cw0, h_, p_, wrap=False)
for y_ in (1.38, 3.72, 4.3):
    line(s, TBX + TBW / 2 - 0.45, y_, TBX + TBW / 2 + 0.45, y_, GOLD, 0.5)
text(s, cx0, 5.95, cw0, 0.2, P("본 고지는 기록 목적이며 청약 권유가 아닙니다.", S("reg", 8, MUT), a="c"), wrap=False)
RX_ = 8.15
text(s, RX_, 0.78, 4.0, 0.24, P("LISTING DATE", LBL), wrap=False)
text(s, RX_ - 0.08, 0.98, 4.6, 1.7, P("12.29", S(SER3, 120, TXT, spc=-3), ls=0.95), check=False)
text(s, RX_, 2.62, 4.5, 0.24, P("2026 · 유가증권시장 매매 개시 09:00", N11M), wrap=False)
line(s, RX_, 3.12, MR, 3.12, GOLD, 0.5)
text(s, RX_, 3.24, 4.0, 0.2, P("INVESTOR CONTACTS", M8G), wrap=False)
CT = [("율하정밀 IR팀", "한도윤 전무 · CFO", "ir@yulha-precision.example"),
      ("청람투자증권 ECM본부", "서지안 이사", "ecm@cheongnam-sec.example"),
      ("도원증권 IB부문", "문태오 부장", "ib@dowon-sec.example")]
for i, (org, nm, em) in enumerate(CT):
    y = 3.52 + i * 0.95
    text(s, RX_, y, MR - RX_, 0.28, P(org, S(SER6, 13, TXT)), wrap=False)
    text(s, RX_, y + 0.3, MR - RX_, 0.22, P(nm, N11M), wrap=False)
    text(s, RX_, y + 0.52, MR - RX_, 0.2, P(em, S("mono", 10, MUT)), wrap=False)
    line(s, RX_, y + 0.84, MR, y + 0.84, PNL, 0.75)

# ── 저장 ─────────────────────────────────────────────────────────────────
D.save(os.path.join(HERE, "template.pptx"))
NAMES = ["cover", "important-notice", "agenda", "offering-summary", "section-divider-01", "investment-highlights",
         "impact-number", "market-column-chart", "section-divider-02", "equipment-lifecycle-process", "hero-revenue-margin",
         "income-statement-table", "section-divider-03", "peer-comps-table", "growth-margin-matrix",
         "valuation-football-field", "price-range-derivation", "section-divider-04", "offering-structure-cap-table",
         "use-of-proceeds-donut", "offering-timeline", "tombstone-closing"]
assert len(NAMES) == len(D.prs.slides), (len(NAMES), len(D.prs.slides))
json.dump(NAMES, open(os.path.join(HERE, "_names.json"), "w"), ensure_ascii=False)
json.dump([1, 16, 11, 7, 14, 19], open(os.path.join(HERE, "_preview.json"), "w"))
for w_ in WARN:
    print("WARN", w_)
print(f"slides={len(D.prs.slides)} warn={len(WARN)}")
