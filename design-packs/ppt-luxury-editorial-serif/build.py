# -*- coding: utf-8 -*-
"""ppt-luxury-editorial-serif — renewal v5 네이티브 템플릿 (20장).
장르: 럭셔리 하우스의 컬렉션 브랜드 북 겸 파트너 프레젠테이션.
시나리오: 가상 조명·오브제 하우스 '메종 벨로르(Maison Vellaure)' 컬렉션 07 「Lumière Lente」 파트너 북.
실행: python3 build.py  → template.pptx
"""
import os, sys, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit, FACE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.chart.data import XyChartData
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))


# ── 팔레트 (원본 팩 4색 + 같은 계열 명도 단계만) ─────────────────────────
def mix(a, b, t):
    pa = [int(a[i:i + 2], 16) for i in (0, 2, 4)]
    pb = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join("%02X" % int(round(x * (1 - t) + y * t)) for x, y in zip(pa, pb))


PAPER, INK, MUT, GOLD = "FAF8F3", "1A1814", "8C887E", "A8884E"   # 원본 tokens.json 그대로
INK2 = mix(INK, MUT, 0.40)      # 보조 본문(차콜 틴트)
MUTL = mix(PAPER, MUT, 0.55)    # 연한 웜그레이 — 비활성·보조 계열
RULE = mix(PAPER, MUT, 0.28)    # 행 헤어라인
TONE_HI = mix(PAPER, GOLD, 0.07)   # 이미지 슬롯 벽면(위)
TONE_LO = mix(PAPER, MUT, 0.20)    # 이미지 슬롯 벽면(아래)
FLOOR_HI = mix(PAPER, MUT, 0.33)   # 이미지 슬롯 바닥면
FLOOR_LO = mix(PAPER, MUT, 0.24)
GOLDL = mix(PAPER, GOLD, 0.45)  # 골드 틴트
GOLDD = mix(GOLD, INK, 0.28)    # 골드 셰이드(에이지드 브라스)
INKR = mix(INK, PAPER, 0.16)    # 차콜 지면 위 헤어라인
TRAV = mix(PAPER, MUT, 0.22)    # 트래버틴 스와치
LINEN = mix(PAPER, GOLD, 0.12)  # 리넨 스와치

THEME = {
    "name": "Luxury Editorial Serif",
    "colors": {"dk1": INK, "lt1": PAPER, "dk2": INK2, "lt2": TONE_HI, "accent1": GOLD, "accent2": MUT,
               "accent3": INK2, "accent4": GOLDL, "accent5": MUTL, "accent6": GOLDD,
               "hlink": GOLD, "folHlink": MUT},
    "major": "Bodoni Moda", "minor": "Noto Serif KR",
}

# ── 폰트 짝 (라틴 Bodoni Moda / 한글 Noto Serif KR) ─────────────────────
_B, _NL, _NR, _NM = FACE["bodonimoda-400"], FACE["notoserifkr-300"], FACE["notoserifkr-400"], FACE["notoserifkr-500"]
FACE["bod"] = (_B[0], False, _B[2], "notoserifkr-300")    # 디스플레이: 디돈 라틴 + 한글 Light
FACE["bodr"] = (_B[0], False, _B[2], "notoserifkr-400")   # 표·수치: 디돈 라틴 + 한글 Regular
FACE["nsl"] = (_NL[0], False, _NL[2], "notoserifkr-300")  # 본문 Light
FACE["nsr"] = (_NR[0], False, _NR[2], "notoserifkr-400")  # 본문 Regular
FACE["nsm"] = (_NM[0], False, _NM[2], "notoserifkr-500")  # 강조 Medium

# ── 그리드 ────────────────────────────────────────────────────────────
W, H = 13.333, 7.5
ML, MR = 1.0, 12.333
CW = MR - ML
GUT = 0.25
COLW = (CW - 11 * GUT) / 12


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


RX = cx(8) + 0.35          # 우측 해석 칼럼 시작
RW = MR - RX

# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("bod", 26, INK)
T_STAND = S("nsl", 12, INK2)
T_BODY = S("nsr", 10, INK2)
T_BODYL = S("nsl", 11, INK2)
T_CAP = S("med", 7, MUT, spc=1.6)          # 라틴 대문자 캡션 (0.22em)
T_CAPG = S("med", 7, GOLD, spc=1.6)
T_CAPK = S("reg", 8, MUT, spc=0.2)         # 한글 캡션
T_NOTE = S("reg", 7, MUT)
T_NOTEB = S("semi", 7, MUT)

DOC = "MAISON VELLAURE  —  PARTNER BOOK  ·  COLLECTION 07"

# ── 데이터 (모든 슬라이드가 이 표를 참조 — 정합성 검사) ──────────────────
YRS = ["2020", "2021", "2022", "2023", "2024", "2025", "2026E"]
TOTAL = [62, 78, 96, 118, 141, 168, 204]          # 억 원
PARTNER = [0, 9, 21, 36, 52, 71, 92]
DIRECT = [t - p for t, p in zip(TOTAL, PARTNER)]   # 62 69 75 82 89 97 112
CAGR = (TOTAL[5] / TOTAL[0]) ** (1 / 5) - 1
assert abs(CAGR - 0.2206) < 0.001
assert TOTAL[5] - TOTAL[0] == 106 and PARTNER[5] == 71
CAT = [("조명", 70, 79), ("가구", 44, 50), ("테이블웨어·오브제", 21, 27), ("홈 프래그런스", 6, 12)]
assert sum(c[1] for c in CAT) == TOTAL[4] and sum(c[2] for c in CAT) == TOTAL[5]
WEEKS = list(range(0, 25, 2))
ST06 = [0, 9, 18, 27, 35, 42, 49, 55, 61, 66, 71, 75, 78]
ST05 = [0, 6, 12, 18, 24, 30, 35, 40, 45, 50, 54, 58, 61]
# 컬렉션 06 오브제: 이름, 소비자가(만 원), 24주 셀스루(%), 배분 수량
OBJ06 = [("Halo 펜던트", 680, 92, 60), ("Halo 테이블 램프", 420, 88, 90), ("Sillage 사이드보드", 1450, 84, 24),
         ("Lente 라운지 체어", 980, 81, 40), ("Ombre 플로어 램프", 560, 79, 50), ("Arc 벽거울", 290, 74, 70),
         ("Cire 캔들 홀더", 38, 64, 600), ("Ligne 트레이", 46, 69, 500), ("Brume 디퓨저", 24, 58, 1200),
         ("Pli 화병", 62, 71, 400)]
_v = sum(p * u for _, p, _, u in OBJ06)
_s = sum(p * u * st / 100 for _, p, st, u in OBJ06)
assert round(_s / _v * 100) == ST06[-1] == 78
_hi = [st for _, p, st, _ in OBJ06 if p >= 300]
_lo = [st for _, p, st, _ in OBJ06 if p < 100]
assert len(_hi) == 5 and round(sum(_hi) / 5) == 85 and len(_lo) == 4 and round(sum(_lo) / 4) == 66
# 컬렉션 07 라인시트: 코드, 이름(라틴), 이름(한글), 소재, 크기, 소비자가(만 원), 최소 발주, 리드타임(주)
C07 = [("01", "Halo II", "펜던트", "황동 · 핸드블로운 유리", "Ø48 × H32", 720, 2, 6),
       ("02", "Halo II", "테이블 램프", "황동 · 리넨 셰이드", "Ø30 × H46", 440, 2, 6),
       ("03", "Aube", "플로어 램프", "에이지드 브라스", "Ø36 × H158", 590, 1, 8),
       ("04", "Repos", "라운지 체어", "훈증 오크 · 울 부클레", "W78 × D82 × H70", 1020, 1, 10),
       ("05", "Strate", "사이드보드", "훈증 오크 · 트래버틴", "W200 × D48 × H72", 1580, 1, 12),
       ("06", "Seuil", "벽거울", "에이지드 브라스", "W60 × H110", 310, 2, 6),
       ("07", "Galet", "화병", "트래버틴", "Ø18 × H34", 68, 6, 4),
       ("08", "Brume II", "룸 디퓨저", "황동 캡 · 유리 200 mL", "Ø9 × H21", 26, 12, 2)]
WS = 0.58   # 메종 파트너 공급가율(마진 42%)
WHOLE = [round(r[5] * WS) for r in C07]
OPEN_W = sum(w * r[6] for w, r in zip(WHOLE, C07))
OPEN_R = sum(r[5] * r[6] for r in C07)
assert OPEN_W == 3970 and OPEN_R == 6850
assert sum(1 for r in C07 if r[5] >= 300) == 6
STEPS = [("01", "원재료 선별", 6, "판재 두께 편차 0.05 mm 이내만 쓴다"),
         ("02", "스피닝·주조", 12, "선반 위에서 황동 원판을 한 장씩 성형"),
         ("03", "수작업 연마", 22, "#120에서 #1500까지 사포 일곱 단계, 전부 손으로"),
         ("04", "파티나", 12, "황화 칼륨 착색을 세 번 올리고 왁스로 고정"),
         ("05", "조립·검수", 10, "점등 48시간 뒤 색온도 편차 ±50K 이내 출고")]
assert sum(s[2] for s in STEPS) == 62
MATS = [("브러시드 브라스", "Laiton brossé", "C2600 황동 판재 · #400 헤어라인 마감", 38, GOLD),
        ("훈증 오크", "Chêne fumé", "프랑스산 화이트 오크 · 암모니아 훈증 72시간", 24, INK2),
        ("에이지드 브라스", "Laiton patiné", "황화 칼륨 파티나 3회 · 밀랍 마감", 17, GOLDD),
        ("트래버틴", "Travertin", "이탈리아산 · 기공 무충전 · 혼드 마감", 13, TRAV),
        ("리넨", "Lin", "벨기에산 리넨 · 셰이드·쿠션 커버", 8, LINEN)]
assert sum(m[3] for m in MATS) == 100

# ── 덱 · 레이아웃 ─────────────────────────────────────────────────────
D = Deck(THEME)
D.prs.core_properties.title = "럭셔리 에디토리얼 세리프 — 컬렉션 브랜드 북 템플릿"
D.prs.core_properties.author = "design-diversity"
LO_COVER, LO_BODY, LO_CH, LO_FREE, LO_INV = "01 표지", "02 본문 · 헤드라인", "03 챕터 간지", "04 빈 지면", "05 인버스 · 차콜"
D.keep_layouts({0: LO_COVER, 1: LO_INV, 2: LO_CH, 5: LO_BODY, 6: LO_FREE})

for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


def theme_ea(prs, major_ea, minor_ea):
    """kit는 테마 latin=ea 동일 폰트로 넣는다 → 한글(ea·Hang)만 세리프 한글로 교체(로컬 헬퍼)."""
    tp = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tp.blob)
    ns = {"a": A_NS}
    fs = root.find(".//a:fontScheme", ns)
    for kind, ea in (("majorFont", major_ea), ("minorFont", minor_ea)):
        f = fs.find("a:" + kind, ns)
        f.find("a:ea", ns).set("typeface", ea)
        for font in f.findall("a:font", ns):
            if font.get("script") in ("Hang", "Jpan", "Hans", "Hant"):
                font.set("typeface", ea)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


theme_ea(D.prs, "Noto Serif KR Light", "Noto Serif KR")
bg(D.prs.slide_master, PAPER)
for lo in D.layouts.values():
    bg(lo, PAPER)
bg(D.layouts[LO_INV], INK)


def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def center_ph(ph):
    lvl = ph._element.find(".//" + qn("a:lvl1pPr"))
    lvl.set("algn", "ctr")


# 01 표지
lo = D.layouts[LO_COVER]
ph = _ph(lo, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0]
style_placeholder(ph, 1.667, 2.35, 10.0, 1.5, 76, "bod", INK, ls=1.0, anchor="b", prompt="Collection Title")
center_ph(ph)
ph = _ph(lo, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0]
style_placeholder(ph, 2.667, 4.38, 8.0, 0.9, 16, "nsl", INK, ls=1.5, prompt="컬렉션 번호 — 한글 부제")
center_ph(ph)
# 02 본문
lo = D.layouts[LO_BODY]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], ML, 1.12, 9.4, 1.05, 26, "bod", INK, ls=1.16,
                  prompt="결론을 품은 짧은 헤드라인 (최대 2줄)")
# 03 챕터 간지
lo = D.layouts[LO_CH]
style_placeholder(_ph(lo, PP_PLACEHOLDER.TITLE)[0], 6.85, 2.62, 5.3, 0.95, 50, "bod", INK, ls=1.0, anchor="b",
                  prompt="Chapter")
style_placeholder(_ph(lo, PP_PLACEHOLDER.BODY)[0], 6.85, 3.78, 4.9, 0.95, 12.5, "nsl", INK2, ls=1.6,
                  prompt="이 장의 요지를 한두 문장으로")
# 05 인버스 — 제목만 남김
lo = D.layouts[LO_INV]
for p in list(lo.placeholders):
    if p.placeholder_format.type != PP_PLACEHOLDER.TITLE:
        p._element.getparent().remove(p._element)
ph = _ph(lo, PP_PLACEHOLDER.TITLE)[0]
style_placeholder(ph, 1.667, 2.3, 10.0, 2.4, 36, "nsl", PAPER, ls=1.42, anchor="m", prompt="한 문장 선언")
center_ph(ph)

# 레이아웃 정적 장식 — 스크래치에서 만들어 이동
sc = D.scratch()
wm = S("bod", 10, INK, spc=5)
D.move_to_layout(text(sc, W / 2 - 2 + 0.035, 0.38, 4, 0.26, P("VELLAURE", wm, a="c"), wrap=False, check=False), LO_BODY)
D.move_to_layout(line(sc, ML, 1.0, ML + 0.42, 1.0, GOLD, 0.75), LO_BODY)
D.move_to_layout(text(sc, ML, 6.99, 7, 0.2, P(DOC, T_CAP), wrap=False, check=False), LO_BODY)
D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.95, 0.6, 0.26, S("bod", 10.5, GOLD), align="r"), LO_BODY)
D.move_to_layout(D.field_box(sc.shapes, MR - 0.6, 6.95, 0.6, 0.26, S("bod", 10.5, GOLD), align="r"), LO_CH)
D.move_to_layout(D.field_box(sc.shapes, ML, 6.95, 0.6, 0.26, S("bod", 10.5, GOLD), align="l"), LO_FREE)
D.move_to_layout(text(sc, W / 2 - 3 + 0.07, 0.82, 6, 0.4, P("VELLAURE", S("bod", 20, INK, spc=10), a="c"),
                      wrap=False, check=False), LO_COVER)
D.move_to_layout(text(sc, W / 2 - 3, 1.3, 6, 0.2, P("MAISON DE LUMIÈRE  —  SÉOUL, DEPUIS 2011", T_CAP, a="c"),
                      wrap=False, check=False), LO_COVER)
D.move_to_layout(line(sc, W / 2 - 0.35, 4.13, W / 2 + 0.35, 4.13, GOLD, 0.75), LO_COVER)


def reorder_layouts(order):
    m = D.prs.slide_master
    lst = m._element.find(qn("p:sldLayoutIdLst"))
    items = list(lst)
    items.sort(key=lambda el: order.index(m.part.related_part(el.get(qn("r:id"))).slide_layout.name))
    for el in items:
        lst.remove(el)
        lst.append(el)


reorder_layouts([LO_COVER, LO_BODY, LO_CH, LO_FREE, LO_INV])


# ── 공용 크롬 · 헬퍼 ─────────────────────────────────────────────────
def fade(s):
    """Fade 전환(원본 팩 사양) — 로컬 헬퍼."""
    tr = etree.SubElement(s._element, qn("p:transition"))
    tr.set("spd", "slow")
    etree.SubElement(tr, qn("p:fade"))


def new(layout, notes):
    s = D.slide(layout, notes)
    fade(s)
    return s


def kicker(s, num, label, color=MUT, x=ML, y=0.4):
    runs = ([(num, S("bod", 9.5, GOLD)), ("      ", T_CAP)] if num else []) + [(label.upper(), S("med", 7, color, spc=1.6))]
    text(s, x, y, 6, 0.26, P(runs), wrap=False, check=False)


def title(s, t, size=26):
    para = P(t, S("bod", size, INK), ls=1.16)
    fill_tf(s.shapes.title.text_frame, para)
    return _check_fit(para, 9.4, 1.05, label="title") / 72


def body(t, num, label, notes):
    s = new(LO_BODY, notes)
    kicker(s, num, label)
    th = title(s, t)
    return s, 1.12 + th


def stand(s, y, txt, w=7.8, h=0.62):
    text(s, ML, y, w, h, P(txt, T_STAND, ls=1.55))


def note(s, txt, y=6.42, w=8.2):
    paras = []
    for ln in txt.split("\n"):
        k, v = ln.split(":", 1) if ":" in ln[:4] else ("", ln)
        paras.append(P(([(k + ":", T_NOTEB)] if k else []) + [(v, T_NOTE)], ls=1.25))
    text(s, ML, y, w, 0.4, paras)


def cap(s, x, y, w, t, st=T_CAP, a="l", h=0.2):
    text(s, x, y, w, h, P(t, st, a=a), wrap=False, check=False)


def dot(s, cxx, cyy, d, color):
    box(s, cxx - d / 2, cyy - d / 2, d, d, fill=color, shape="oval")


def freeform(s, pts, fill_grad, angle=90):
    fb = s.shapes.build_freeform(int(E(pts[0][0])), int(E(pts[0][1])), scale=1.0)
    fb.add_line_segments([(int(E(x)), int(E(y))) for x, y in pts[1:]], close=True)
    sh = fb.convert_to_shape()
    st = sh._element.find(qn("p:style"))
    if st is not None:
        sh._element.remove(st)
    sh.line.fill.background()
    set_fill(sh, grad=fill_grad, angle=angle)
    return sh


def plate(s, x, y, w, h, variant=0, label=None, horizon=0.72):
    """이미지 슬롯 — 벽·바닥 톤 + 창으로 든 빛 조각(네이티브 도형). 사진은 '도형 서식 > 그림 채우기'로 교체."""
    base = box(s, x, y, w, h, fill=TONE_HI, name="IMAGE SLOT")
    set_fill(base, grad=[(0, TONE_HI), (1, TONE_LO)], angle=90)
    hz = y + h * horizon
    fl = box(s, x, hz, w, y + h - hz, fill=FLOOR_HI)
    set_fill(fl, grad=[(0, FLOOR_HI), (1, FLOOR_LO)], angle=90)
    # 빛 조각: 벽면 평행사변형 + 바닥으로 꺾이는 사다리꼴
    a0, a1, sk = [(0.30, 0.54, 0.16), (0.52, 0.76, -0.16), (0.40, 0.62, 0.12), (0.18, 0.40, 0.10)][variant % 4]
    top = y + h * 0.13
    wl, wr = x + w * a0, x + w * a1
    bl, br = wl + w * sk, wr + w * sk
    # 불투명 그라디언트(투명도 없이) — PDF·타 앱 변환 시 가장자리 이음선 방지
    wall_at = lambda t: mix(TONE_HI, TONE_LO, t)
    freeform(s, [(wl, top), (wr, top), (br, hz), (bl, hz)],
             [(0, mix(wall_at(0.13), PAPER, 0.88)), (1, mix(wall_at(horizon), PAPER, 0.55))], angle=90)
    fd = (y + h - hz) * 0.55
    freeform(s, [(bl, hz), (br, hz), (br + w * sk * 0.9 + w * 0.05, hz + fd), (bl + w * sk * 0.9 - w * 0.02, hz + fd)],
             [(0, mix(FLOOR_HI, PAPER, 0.5)), (1, mix(FLOOR_HI, FLOOR_LO, 0.55))], angle=90)
    if label:
        pl, txt = label
        text(s, x + 0.32, y + h - 0.5, w - 0.64, 0.22,
             P([(pl, S("bod", 9, GOLDD)), ("    " + txt, S("reg", 7.5, INK2, spc=0.3))]), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = new(LO_COVER, "[레이아웃 01 표지] 워드마크·태그라인·골드 룰은 레이아웃(마스터)에 고정돼 있다 — 브랜드를 바꿀 때는 보기 > 슬라이드 마스터에서 한 번만 고친다. "
                  "제목은 라틴 컬렉션명 한 줄(Bodoni Moda 76pt, 굵게 금지), 부제는 한글 두 줄. 하단 세 칸은 호수·문서 성격·발행월이며 중앙 정렬 구성은 표지에만 쓴다.")
fill_tf(s.shapes.title.text_frame, P("Lumière Lente", S("bod", 76, INK), a="c", ls=1.0))
fill_tf(s.placeholders[1].text_frame, [P("컬렉션 07 — 느린 빛", S("nsl", 16, INK), a="c", ls=1.5),
                                       P("2027 파트너 프레젠테이션", S("nsl", 12.5, MUT), a="c", ls=1.5)])
text(s, ML, 6.72, 2, 0.3, P("N° 07", S("bod", 13, GOLD)), wrap=False, check=False)
cap(s, W / 2 - 3, 6.79, 6, "PARTNER BOOK   ·   COLLECTION 2027   ·   CONFIDENTIEL", a="c")
cap(s, MR - 3, 6.79, 3, "DÉCEMBRE 2026", a="r")

# ════════════════════════════════════════════════════════════════════
# 02 목차
# ════════════════════════════════════════════════════════════════════
s = new(LO_BODY, "[레이아웃 02 본문 · 헤드라인 — 목차] 제목 자리에 'Sommaire'를 54pt로 크게 넣고, 오른쪽 6열에 장 번호(로마 숫자)·라틴 장 제목·한글 부제·쪽 번호를 0.5pt 헤어라인으로 나눈다. "
                 "장이 늘면 행 높이를 1.15in에서 0.95in로 줄이고, 마지막 행(콜로폰)은 웜그레이로 낮춘다.")
kicker(s, "N° 07", "Partner book")
fill_tf(s.shapes.title.text_frame, P("Sommaire", S("bod", 54, INK), ls=1.0))
text(s, ML, 2.2, 3, 0.35, P("목차", S("nsl", 14, MUT)), wrap=False, check=False)
text(s, ML, 4.95, 4.1, 1.2, P("이 북은 메종 벨로르의 파트너 매장 18곳과 신규 파트너 후보에게만 배포한다. 컬렉션 07의 이야기와 숫자, "
                              "2027년 거래 조건을 한 권에 담았다.", T_BODY, ls=1.75))
TOC = [("I", "La Maison", "하우스", "연혁 · 램프 한 점의 62시간", "04"),
       ("II", "La Collection", "컬렉션 07", "Halo II · 여덟 점의 오브제 · 소재", "07"),
       ("III", "Partenariat", "파트너십", "매출 · 셀스루 · 라인시트 · 거래 조건 · 2027 일정", "11"),
       ("", "Colophon", "콜로폰", "연락처 · 문서 정보", "20")]
x0, y0, rh = 6.0, 1.45, 1.17
line(s, x0, y0, MR, y0, INK, 0.5)
for i, (rn, lat, kor, inc, pg) in enumerate(TOC):
    y = y0 + i * rh
    last = not rn
    c1 = MUT if last else INK
    text(s, x0, y + 0.2, 0.8, 0.5, P(rn, S("bod", 26, GOLD)), wrap=False, check=False)
    text(s, x0 + 0.9, y + 0.2, 4.2, 0.5, P([(lat, S("bod", 24, c1)), ("    " + kor, S("nsl", 13, MUT))]), wrap=False, check=False)
    text(s, x0 + 0.9, y + 0.72, 4.6, 0.25, P(inc, S("reg", 8.5, MUT, spc=0.2)), check=False)
    text(s, MR - 0.8, y + 0.3, 0.8, 0.3, P(pg, S("bod", 14, c1), a="r"), wrap=False, check=False)
    line(s, x0, y + rh, MR, y + rh, RULE, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 선언 (임팩트 · 인버스)
# ════════════════════════════════════════════════════════════════════
s = new(LO_INV, "[레이아웃 05 인버스 · 차콜] 덱 전체에서 두 번만 쓰는 차콜 지면이다(선언·뒤표지). 제목 플레이스홀더에 한 문장(최대 2줄, Noto Serif KR Light 36pt)만 넣고, "
                "위에 골드 캡션, 아래 골드 룰과 서명·원문 한 줄을 둔다. 문장을 늘리지 말고 줄여서 맞춘다.")
cap(s, W / 2 - 3, 1.72, 6, "MANIFESTE", st=T_CAPG, a="c")
fill_tf(s.shapes.title.text_frame, [P("빛은 서두르지 않는다.", S("nsl", 36, PAPER), a="c", ls=1.42),
                                    P("우리는 그 속도로 만든다.", S("nsl", 36, PAPER), a="c", ls=1.42)])
line(s, W / 2 - 0.3, 5.05, W / 2 + 0.3, 5.05, GOLD, 0.75)
text(s, W / 2 - 3, 5.25, 6, 0.28, P("서윤재  —  크리에이티브 디렉터, 메종 벨로르", S("reg", 9, MUT, spc=0.4), a="c"), wrap=False, check=False)
text(s, W / 2 - 3, 5.62, 6, 0.32, P("« La lumière ne se presse pas. »", S("bod", 13, MUT), a="c"), wrap=False, check=False)


# ════════════════════════════════════════════════════════════════════
# 04 · 07 · 11 챕터 간지
# ════════════════════════════════════════════════════════════════════
def chapter(rn, latin, kor, summary, pages, variant, plate_label, notes):
    s = new(LO_CH, notes)
    plate(s, 0, 0, 5.833, H, variant, plate_label)
    text(s, 6.78, 0.75, 3.5, 1.7, P(rn, S("bod", 110, GOLD), ls=1.0), wrap=False, check=False)
    cap(s, 6.85, 2.45, 5, f"CHAPITRE {rn}   —   {kor}".upper(), st=S("med", 7, MUT, spc=1.6))
    fill_tf(s.shapes.title.text_frame, P(latin, S("bod", 50, INK), ls=1.0))
    fill_tf(s.placeholders[1].text_frame, P(summary, S("nsl", 12.5, INK2), ls=1.6))
    _check_fit(P(summary, S("nsl", 12.5, INK2), ls=1.6), 4.9, 0.95, label="chapter body")
    ly = 5.0
    cols = 1 if len(pages) <= 4 else 2
    per = math.ceil(len(pages) / cols)
    cwid = (MR - 6.85 - (0.3 if cols == 2 else 0)) / cols
    line(s, 6.85, ly, MR, ly, INK, 0.5)
    for k, (pg, lab) in enumerate(pages):
        c, r = divmod(k, per)
        xx = 6.85 + c * (cwid + 0.3)
        yy = ly + r * 0.36
        text(s, xx, yy + 0.08, 0.45, 0.22, P(pg, S("bod", 10, GOLD)), wrap=False, check=False)
        text(s, xx + 0.45, yy + 0.07, cwid - 0.45, 0.24, P(lab, S("nsr", 9.5, INK)), check=False)
        line(s, xx, yy + 0.36, xx + cwid, yy + 0.36, RULE, 0.5)
    return s


chapter("I", "La Maison", "하우스", "2011년 성수동의 세 사람짜리 황동 공방에서 시작했다. 지금은 장인 41인이 해마다 한 번 컬렉션을 낸다.",
        [("05", "연혁 2011 — 2027"), ("06", "램프 한 점의 62시간")], 0,
        ("PL. I", "성수 아틀리에, 오전 7시의 작업대"),
        "[레이아웃 03 챕터 간지] 왼쪽 5.83in는 풀블리드 이미지 슬롯이다 — 슬롯 도형을 선택해 도형 서식 > 채우기 > 그림으로 사진을 넣으면 크기가 유지된다. "
        "오른쪽에 로마 숫자(Bodoni 110pt 골드)·라틴 장 제목·요지 2줄·포함 쪽 목록. 장마다 빛 조각 방향(variant)을 바꿔 리듬을 만든다.")

# ════════════════════════════════════════════════════════════════════
# 05 연혁 타임라인
# ════════════════════════════════════════════════════════════════════
s, ty = body("세 사람의 공방이 15년 만에 장인 41인의 아틀리에가 됐다", "I", "La Maison",
             "[레이아웃 02 본문 · 헤드라인 — 타임라인] 0.5pt 차콜 축 위 연도 비례 배치. 사건은 위·아래로 번갈아 놓고, 축과 글 블록을 0.3in 헤어라인으로 잇는다. "
             "마커는 골드 점 0.07in, 현재(또는 다음) 사건만 0.12in 점 + 골드 연도. 사건 6개를 넘기지 않는다.")
stand(s, ty + 0.12, "2021년부터 해마다 한 번 컬렉션을 내고, 같은 해 파트너 채널을 열었다. 장인 수는 3인에서 41인으로 늘었다.")
AX = 4.42
y_of = lambda yr: ML + (yr - 2011) / 16 * CW
line(s, ML, AX, MR, AX, INK, 0.5)
for yr in range(2011, 2028):
    line(s, y_of(yr), AX - 0.045, y_of(yr), AX + 0.045, MUTL, 0.5)
EV = [(2011, "성수동 황동 공방 설립", "주문 제작 조명  ·  장인 3인", "up"),
      (2015, "첫 호텔 로비 커미션", "높이 6m 황동 샹들리에  ·  장인 9인", "dn"),
      (2018, "성수 플래그십 아틀리에", "공방과 쇼룸을 한 건물에  ·  장인 17인", "up"),
      (2021, "컬렉션 01 「Première」", "연간 컬렉션·파트너 채널 시작  ·  장인 26인", "dn"),
      (2024, "도쿄·파리 첫 해외 파트너", "해외 파트너 4곳  ·  장인 34인", "up"),
      (2027, "컬렉션 07 「Lumière Lente」", "4월 파리 발표  ·  파트너 18곳  ·  장인 41인", "dn")]
for yr, head, sub, side in EV:
    x = y_of(yr)
    cur = yr == 2027
    dot(s, x, AX, 0.12 if cur else 0.075, GOLD)
    a = "r" if cur else "l"
    bx = x - 2.4 if cur else x
    if side == "up":
        line(s, x, AX - 0.08, x, AX - 0.36, GOLD if cur else MUTL, 0.5)
        yb = AX - 1.42
    else:
        line(s, x, AX + 0.08, x, AX + 0.36, GOLD if cur else MUTL, 0.5)
        yb = AX + 0.48
    text(s, bx, yb, 2.4, 0.45, P(str(yr), S("bod", 24, GOLD if cur else INK), a=a), wrap=False, check=False)
    text(s, bx, yb + 0.5, 2.4, 0.28, P(head, S("nsr", 11, INK), a=a), check=False)
    text(s, bx, yb + 0.8, 2.4, 0.22, P(sub, S("reg", 7.5, MUT, spc=0.2), a=a), wrap=False, check=False)
note(s, "주: 장인 수는 각 연도 말 정규직 공방 인력 기준. 2027년 행의 장인 수는 2026년 11월 현재\n출처: 메종 벨로르 인사·아카이브")

# ════════════════════════════════════════════════════════════════════
# 06 공정 62시간 (큰 숫자 + 비례 공정 자)
# ════════════════════════════════════════════════════════════════════
s, ty = body("램프 한 점에 62시간,\n그중 3분의 1은 손으로 닦는 시간이다", "I", "La Maison",
             "[레이아웃 02 본문 · 헤드라인 — 큰 숫자 + 공정 자] 왼쪽 Bodoni 150pt 숫자 하나가 슬라이드의 주인공이다. 아래 공정 자는 구간 길이가 시간에 비례하며, "
             "가장 긴 구간 하나만 골드 2pt로 덧그린다. 공정 시간을 바꾸면 STEPS 합계와 큰 숫자를 함께 고친다.")
text(s, ML - 0.06, 2.2, 3.6, 2.1, P("62", S("bod", 150, INK), ls=1.0), wrap=False, check=False)
cap(s, 4.35, 2.9, 5, "HOURS PER PIECE  —  HALO II PENDANT")
line(s, 4.35, 3.2, 4.35 + 0.45, 3.2, GOLD, 0.75)
text(s, 4.35, 3.34, 5.4, 1.0, P("Halo II 펜던트 한 점이 공방을 거치는 시간이다. 다섯 공정 중 수작업 연마가 22시간으로 가장 길다. "
                                "기계로 바꾸면 9시간이지만, 벨로르는 바꾸지 않는다.", T_BODYL, ls=1.75))
RY = 5.05
x = ML
line(s, ML, RY, MR, RY, INK, 0.75)
line(s, ML, RY - 0.1, ML, RY + 0.1, INK, 0.75)
cum = 0
for num, name, hrs, desc in STEPS:
    w = CW * hrs / 62
    key = hrs == 22
    if key:
        line(s, x, RY, x + w, RY, GOLD, 2.25)
    text(s, x, RY - 0.52, w, 0.4, P([(str(hrs), S("bod", 20, GOLD if key else INK)), (" 시간", S("nsl", 9, MUT))], a="c"),
         wrap=False, check=False)
    text(s, x + 0.0, RY + 0.22, 0.5, 0.22, P(num, S("bod", 10, GOLD)), wrap=False, check=False)
    text(s, x, RY + 0.46, w - 0.12, 0.28, P(name, S("nsr", 11, INK)), check=False)
    text(s, x, RY + 0.78, w - 0.15, 0.5, P(desc, S("reg", 7.5, MUT), ls=1.35))
    x += w
    cum += hrs
    line(s, x, RY - 0.1, x, RY + 0.1, INK, 0.75)
note(s, "주: 2026년 10월 Halo II 시제작 20점의 공정별 평균 작업 시간. 대기·건조 시간 제외\n출처: 메종 벨로르 성수 아틀리에 공정 기록")

# ════════════════════════════════════════════════════════════════════
# 07 챕터 II
# ════════════════════════════════════════════════════════════════════
chapter("II", "La Collection", "컬렉션 07", "느린 빛을 주제로 한 여덟 점. 가장 먼저 팔린 Halo의 후속작에서 시작해, 같은 황동과 같은 오크로 한 방을 채운다.",
        [("08", "Halo II — 플레이트 01"), ("09", "여덟 점의 오브제"), ("10", "다섯 가지 소재")], 1,
        ("PL. II", "Halo II 점등 테스트, 2700K"),
        "[레이아웃 03 챕터 간지] 챕터 I과 같은 구성 — 빛 조각 방향만 반대(variant 1). 포함 쪽 목록은 4개 이하면 1열, 5개 이상이면 2열로 자동 배치된다. "
        "요지는 2줄을 넘기지 않는다.")

# ════════════════════════════════════════════════════════════════════
# 08 히어로 플레이트
# ════════════════════════════════════════════════════════════════════
s = new(LO_FREE, "[레이아웃 04 빈 지면 — 히어로 플레이트] 오른쪽 절반은 풀블리드 이미지 슬롯(사진 4:5 세로 컷 권장), 왼쪽은 오브제명(Bodoni 64pt)·한글명·설명 3줄·사양 5행. "
                 "쪽 번호는 이 레이아웃만 왼쪽 아래로 옮겨 이미지와 겹치지 않는다. 사양 마지막 행(가격)만 디돈 수치로 둔다.")
plate(s, W / 2, 0, W / 2, H, 2, ("PL. 01", "Halo II 펜던트 — 성수 아틀리에, 2026년 11월"))
kicker(s, "II", "La Collection")
cap(s, ML, 1.2, 5, "N° 01   —   VL-07-01", st=T_CAPG)
text(s, ML - 0.03, 1.42, 5.3, 1.05, P("Halo II", S("bod", 64, INK), ls=1.0), wrap=False, check=False)
text(s, ML, 2.5, 5, 0.36, P("헤일로 II 펜던트", S("nsl", 16, INK2)), wrap=False, check=False)
line(s, ML, 3.04, ML + 0.45, 3.04, GOLD, 0.75)
text(s, ML, 3.22, 4.85, 1.1, P("컬렉션 06에서 가장 먼저 팔린 Halo(24주 셀스루 92%)의 후속작이다. 지름을 40cm에서 48cm로 키우고, "
                               "핸드블로운 유리 확산판으로 빛을 한 번 더 늦췄다.", T_BODY, ls=1.75))
SPEC = [("MATÉRIAU", "황동(C2600) · 핸드블로운 유리"), ("DIMENSIONS", "Ø48 × H32 cm · 4.2 kg"),
        ("LUMIÈRE", "LED 2700K · 1,100 lm · 디밍"), ("FABRICATION", "주문 후 6주 · 연 240점 한정")]
sy = 4.52
line(s, ML, sy, 5.9, sy, INK, 0.5)
for k, v in SPEC:
    cap(s, ML, sy + 0.12, 1.5, k)
    text(s, ML + 1.55, sy + 0.08, 3.3, 0.26, P(v, S("nsr", 10, INK)), check=False)
    sy += 0.38
    line(s, ML, sy, 5.9, sy, RULE, 0.5)
cap(s, ML, sy + 0.2, 1.5, "PRIX DE VENTE")
text(s, ML + 1.55, sy + 0.08, 3.0, 0.4, P([("720", S("bod", 20, INK)), ("  만 원 · 소비자가", S("nsl", 9.5, MUT))]), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 09 컬렉션 모자이크
# ════════════════════════════════════════════════════════════════════
s, ty = body("여덟 점의 오브제가 하나의 방을 이룬다", "II", "La Collection",
             "[레이아웃 02 본문 · 헤드라인 — 컬렉션 모자이크] 크기와 비율이 다른 이미지 슬롯 6개를 4열 비대칭으로 짠다(세로 2·가로 4). 캡션은 번호(골드)·라틴명+한글명·소재와 크기·소비자가 3줄. "
             "같은 크기 카드를 균등 나열하지 않는다 — 슬롯을 지우면 옆 슬롯을 늘려 빈칸을 메운다.")
stand(s, ty + 0.1, "Halo II 펜던트(p.08)를 뺀 일곱 점 중 여섯 점. Brume II 디퓨저는 라인시트(p.16)에 있다.")
MY = 2.42
TALL, CAPH, GAPM = 3.0, 0.62, 0.22
SM = (TALL - CAPH - GAPM) / 2
_cw = [2.75, 3.55, 2.0]
_cx = [ML, ML + 3.0, ML + 6.8]
col = [(x_, w_) for x_, w_ in zip(_cx, _cw)] + [(ML + 9.05, MR - (ML + 9.05))]


def mcap(s, x, y, w, r):
    no, lat, kor, mat, dim, price = r[0], r[1], r[2], r[3], r[4], r[5]
    text(s, x, y, w, 0.24, P([(no, S("bod", 9.5, GOLD)), ("   " + lat, S("bod", 11.5, INK)), ("  " + kor, S("nsl", 10, INK))]),
         wrap=False, check=False)
    text(s, x, y + 0.25, w, 0.2, P(f"{mat}  ·  {dim} cm", S("reg", 7.5, MUT)), check=False)
    text(s, x, y + 0.43, w, 0.22, P([(f"{price:,}", S("bod", 10.5, INK)), ("  만 원", S("nsl", 8, MUT))]), wrap=False, check=False)


R = {r[0]: r for r in C07}
# A: 04 체어(세로)  B: 05 사이드보드 / 06 거울  C: 03 플로어 램프(세로)  D: 02 테이블 램프 / 07 화병
plate(s, col[0][0], MY, col[0][1], TALL, 3)
mcap(s, col[0][0], MY + TALL + 0.12, col[0][1], R["04"])
plate(s, col[1][0], MY, col[1][1], SM, 1, horizon=0.68)
mcap(s, col[1][0], MY + SM + 0.08, col[1][1], R["05"])
y2 = MY + SM + CAPH + GAPM
plate(s, col[1][0], y2, col[1][1], SM, 0, horizon=0.68)
mcap(s, col[1][0], MY + TALL + 0.12, col[1][1], R["06"])
plate(s, col[2][0], MY, col[2][1], TALL, 2)
mcap(s, col[2][0], MY + TALL + 0.12, col[2][1], R["03"])
plate(s, col[3][0], MY, col[3][1], SM, 3, horizon=0.66)
mcap(s, col[3][0], MY + SM + 0.08, col[3][1], R["02"])
plate(s, col[3][0], y2, col[3][1], SM, 1, horizon=0.66)
mcap(s, col[3][0], MY + TALL + 0.12, col[3][1], R["07"])

# ════════════════════════════════════════════════════════════════════
# 10 소재 팔레트
# ════════════════════════════════════════════════════════════════════
s, ty = body("다섯 가지 소재만 쓴다. 원가의 55%가 황동이다", "II", "La Collection",
             "[레이아웃 02 본문 · 헤드라인 — 소재 팔레트] 왼쪽 4열은 헤드라인 보조 설명, 오른쪽 8열은 소재 행(스와치 0.56in 정사각 · 한글/프랑스어 이름 · 가공 · 원가 비중 막대). "
             "스와치 색은 팔레트의 명도 단계만 쓰고, 비중이 가장 큰 행 하나만 막대를 골드로 둔다. 비중 합은 100%.")
text(s, ML, 2.4, 3.7, 2.2, [P("소재 수를 늘리지 않는 것이 하우스의 규칙이다. 컬렉션 07의 여덟 점은 모두 아래 다섯 소재로만 만든다.", T_BODYL, ls=1.75, sa=10),
                                  P("황동은 성수 아틀리에가 직접 가공하고, 오크·트래버틴·리넨은 각각 한 곳의 공급처에서만 받는다.", T_BODY, ls=1.75)])
mx0, my0, mrh = 4.95, 2.42, 0.7
cap(s, mx0, my0 - 0.02, 2, "MATÉRIAU")
cap(s, 8.15, my0 - 0.02, 2, "FINITION")
cap(s, MR - 1.83, my0 - 0.02, 1.83, "PART DU COÛT", a="r")
line(s, mx0, my0 + 0.26, MR, my0 + 0.26, INK, 0.5)
for i, (kor, fr, spec, pct, col_) in enumerate(MATS):
    y = my0 + 0.26 + i * mrh
    box(s, mx0, y + 0.09, 0.52, 0.52, fill=col_, line=RULE if col_ in (LINEN, TRAV) else None, lw=0.5)
    text(s, mx0 + 0.78, y + 0.09, 2.3, 0.3, P(kor, S("nsr", 12, INK)), wrap=False, check=False)
    text(s, mx0 + 0.78, y + 0.38, 2.3, 0.26, P(fr, S("bod", 10.5, MUT)), wrap=False, check=False)
    text(s, 8.15, y + 0.25, 2.25, 0.24, P(spec, S("reg", 8, INK2), ls=1.3))
    bl = 1.05 * pct / 38
    line(s, 10.55, y + 0.35, 10.55 + bl, y + 0.35, GOLD if pct == 38 else INK, 2.0 if pct == 38 else 0.75)
    text(s, MR - 0.75, y + 0.17, 0.75, 0.36, P([(str(pct), S("bod", 17, GOLD if pct == 38 else INK)), ("%", S("bod", 10, MUT))], a="r"),
         wrap=False, check=False)
    line(s, mx0, y + mrh, MR, y + mrh, RULE, 0.5)
note(s, "주: 컬렉션 07 여덟 점 기준 소재 원가 비중(2026년 11월 견적가). 브러시드 브라스 38% + 에이지드 브라스 17% = 황동 55%\n출처: 메종 벨로르 구매팀")

# ════════════════════════════════════════════════════════════════════
# 11 챕터 III
# ════════════════════════════════════════════════════════════════════
chapter("III", "Partenariat", "파트너십", "숫자로 본 지난 다섯 해와, 2027년 파트너에게 제안하는 조건. 라인시트와 발주 일정이 이 장에 있다.",
        [("12", "매출과 채널"), ("13", "카테고리 구성"), ("14", "셀스루 곡선"), ("15", "가격과 판매 속도"),
         ("16", "라인시트"), ("17", "파트너 등급"), ("18", "2027 일정")], 3,
        ("PL. III", "파트너 매장 숍인숍, 서울"),
        "[레이아웃 03 챕터 간지] 포함 쪽이 5개 이상이라 목록이 2열로 배치됐다. 이미지 슬롯은 파트너 매장 설치 사진 자리 — 매장 사진이 없으면 아틀리에 디테일 컷을 쓴다. "
        "로마 숫자는 챕터 번호와 반드시 일치시킨다.")

# ════════════════════════════════════════════════════════════════════
# 12 매출 — 누적 니들 막대 (네이티브)
# ════════════════════════════════════════════════════════════════════
s, ty = body("매출은 5년 새 2.7배가 됐다. 늘어난 106억 원 중\n71억 원이 파트너 채널에서 나왔다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 누적 니들 막대] 네이티브 누적 막대(우클릭 > 데이터 편집). 간격 400%로 막대를 바늘처럼 가늘게 두고, 직영은 차콜·파트너는 골드, 추정 연도는 흰 채움 + 외곽선. "
             "합계 라벨·연평균 브래킷·계열 직접 라벨은 도형이라 값을 바꾸면 함께 옮긴다.")
cap(s, ML, 2.42, 5, "CHIFFRE D'AFFAIRES  —  2020 — 2026E")
text(s, ML, 2.62, 5, 0.26, P([("연 매출, 채널별", S("nsr", 10.5, INK)), ("   억 원", S("reg", 8, MUT))]), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = YRS
cd.add_series("직영", DIRECT)
cd.add_series("파트너", PARTNER)
CX, CY, CWd, CH = ML, 2.95, span(8) - 0.3, 3.3
PL = (0.0, 0.08, 0.9, 0.82)
GAP, VMAX = 400, 225
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8, MUT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VMAX, 0
axis_style(ch.category_axis, MUT, 8, line=INK, lw=0.5)
pl = ch.plots[0]
pl.gap_width, pl.overlap = GAP, 100
fill_of(pl.series[0].format, INK)
fill_of(pl.series[1].format, GOLD)
fill_of(pl.series[0].points[6].format, PAPER, line=INK, lw=0.75)
fill_of(pl.series[1].points[6].format, PAPER, line=GOLD, lw=0.75)
chart_fonts(ch)
cc, bw_, vy, (PX, PY, PW, PH) = bar_geom(CX, CY, CWd, CH, PL, 7, GAP, VMAX)
for i, t in enumerate(TOTAL):
    text(s, cc(i) - 0.5, vy(t) - 0.34, 1.0, 0.3, P(str(t), S("bod", 13, INK), a="c"), wrap=False, check=False)
by = vy(TOTAL[5]) - 0.62
line(s, cc(0), by, cc(5), by, MUTL, 0.5)
for xx in (cc(0), cc(5)):
    line(s, xx, by, xx, by + 0.07, MUTL, 0.5)
lab = "연평균 +22.1%"
lw_ = text_fit_w([P(lab, S("reg", 8, INK2))]) + 0.2
box(s, (cc(0) + cc(5)) / 2 - lw_ / 2, by - 0.12, lw_, 0.24, fill=PAPER, paras=P(lab, S("reg", 8, INK2), a="c"), inset=0.02, inset_tb=0, check=False)
xr = cc(6) + bw_ / 2 + 0.1
text(s, xr, vy(DIRECT[6] + PARTNER[6] / 2) - 0.1, 1.2, 0.2, P("PARTENAIRES", S("med", 6.5, GOLD, spc=1.2)), wrap=False, check=False)
text(s, xr, vy(DIRECT[6] / 2) - 0.1, 1.2, 0.2, P("DIRECT", S("med", 6.5, INK, spc=1.2)), wrap=False, check=False)
# 우측: 큰 숫자 + 근거
line(s, RX, 2.42, MR, 2.42, INK, 0.5)
text(s, RX - 0.03, 2.55, RW, 1.0, P([("71", S("bod", 60, GOLD)), (" 억 원", S("nsl", 13, MUT))], ls=1.0), wrap=False, check=False)
text(s, RX, 3.55, RW, 0.6, P("2020—2025년에 늘어난 매출 106억 원 가운데 파트너 채널의 몫. 증가분의 67%다.", T_BODY, ls=1.6))
line(s, RX, 4.32, MR, 4.32, RULE, 0.5)
for k, (big, small, desc) in enumerate([("22.1%", "", "연평균 성장률, 2020—2025 (62억 → 168억 원)"),
                                        ("45%", "", "파트너 채널 비중, 2026E (2025년 42%)")]):
    yy = 4.45 + k * 0.92
    text(s, RX, yy, RW, 0.5, P(big, S("bod", 26, INK)), wrap=False, check=False)
    text(s, RX, yy + 0.5, RW, 0.3, P(desc, S("reg", 8, MUT)), check=False)
note(s, "주: 2026E는 1–10월 실적과 11–12월 확정 주문 기준 추정. 파트너 채널 = 파트너 매장 공급 매출(공급가 기준)\n출처: 메종 벨로르 재무팀")

# ════════════════════════════════════════════════════════════════════
# 13 카테고리 — 도넛 (네이티브) + 표
# ════════════════════════════════════════════════════════════════════
s, ty = body("조명이 매출의 절반에 가깝지만,\n가장 빨리 크는 것은 7%짜리 향이다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 링 도넛 + 표] 네이티브 도넛(구멍 88%)으로 링을 가늘게 두고, 조각은 4개 이하. 차콜→웜그레이 명도 순으로 칠하고, 결론 조각 하나만 골드. "
             "가운데 합계와 바깥 % 라벨은 도형이다. 오른쪽 표의 2025 열 합계가 가운데 숫자와 같아야 한다.")
cap(s, ML, 2.42, 5, "RÉPARTITION  —  2025")
DD = 3.15
DX, DY = ML + 0.55, 2.95
cd = CategoryChartData()
cd.categories = [c[0] for c in CAT]
cd.add_series("2025 매출", [c[2] for c in CAT])
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DD), E(DD), cd)
ch = gf.chart
chart_base(ch, 8, MUT, plot_layout=(0.0, 0.0, 1.0, 1.0))
dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
for tag, val in (("c:firstSliceAng", 0), ("c:holeSize", 88)):
    e = dn.find(qn(tag))
    if e is None:
        e = etree.SubElement(dn, qn(tag))
    e.set("val", str(val))
SL = [INK, MUT, MUTL, GOLD]
ser = ch.plots[0].series[0]
for i, c in enumerate(SL):
    fill_of(ser.points[i].format, c, line=PAPER, lw=1.5)
chart_fonts(ch)
ccx, ccy = DX + DD / 2, DY + DD / 2
text(s, ccx - 1.2, ccy - 0.55, 2.4, 0.8, P("168", S("bod", 48, INK), a="c", ls=1.0), wrap=False, check=False)
text(s, ccx - 1.2, ccy + 0.25, 2.4, 0.25, P("억 원 · 2025년 매출", S("reg", 8, MUT), a="c"), wrap=False, check=False)
acc = 0
for (nm, v24, v25), c in zip(CAT, SL):
    mid = (acc + v25 / 2) / TOTAL[5] * 360
    acc += v25
    r = DD / 2 + 0.3
    lx, ly = ccx + r * math.sin(math.radians(mid)), ccy - r * math.cos(math.radians(mid))
    text(s, lx - 0.4, ly - 0.14, 0.8, 0.28, P(f"{v25 / TOTAL[5] * 100:.0f}%", S("bod", 12, GOLD if c == GOLD else INK), a="c"),
         wrap=False, check=False)
# 표
TX = 6.2
cws = [2.35, 0.94, 0.94, 0.94, MR - TX - 2.35 - 0.94 * 3]
tb = Table(s, TX, 2.42, cws, [0.42, 0.5, 0.5, 0.5, 0.5, 0.5])
hdr = ["카테고리", "2024", "2025", "비중", "전년 대비"]
for c, h_ in enumerate(hdr):
    tb.cell(0, c, P(h_, S("reg", 8, MUT, spc=0.3), a="l" if c == 0 else "r"), anchor="b", mb=0.06)
for r, ((nm, v24, v25), col_) in enumerate(zip(CAT, SL), 1):
    g = v25 / v24 - 1
    key = col_ == GOLD
    tb.cell(r, 0, P(nm, S("nsr", 10.5, INK)), ml=0.3)
    tb.cell(r, 1, P(str(v24), S("bodr", 12.5, MUT), a="r"))
    tb.cell(r, 2, P(str(v25), S("bodr", 12.5, INK), a="r"))
    tb.cell(r, 3, P(f"{v25 / TOTAL[5] * 100:.0f}%", S("bodr", 12.5, INK), a="r"))
    tb.cell(r, 4, P(f"+{g * 100:.0f}%", S("bodr", 12.5, GOLD if key else INK), a="r"))
    tb.hline(r, RULE, 0.5)
    _, yy, _, hh = tb.cell_xy(r, 0)
    box(s, TX + 0.06, yy + hh / 2 - 0.06, 0.12, 0.12, fill=col_, line=RULE if col_ == MUTL else None, lw=0.5)
tb.cell(5, 0, P("합계", S("nsm", 10.5, INK)))
tb.cell(5, 1, P(str(TOTAL[4]), S("bodr", 12.5, MUT), a="r"))
tb.cell(5, 2, P(str(TOTAL[5]), S("bodr", 12.5, INK), a="r"))
tb.cell(5, 3, P("100%", S("bodr", 12.5, INK), a="r"))
tb.cell(5, 4, P(f"+{(TOTAL[5] / TOTAL[4] - 1) * 100:.0f}%", S("bodr", 12.5, INK), a="r"))
tb.hline(0, INK, 0.5)
tb.hline(4, INK, 0.5)
tb.hline(5, INK, 0.5)
tb.finalize()
text(s, TX, 5.6, MR - TX, 0.7, P("홈 프래그런스는 2024년 6억 원에서 2025년 12억 원으로 두 배가 됐다. 컬렉션 07에서는 Brume II 디퓨저(26만 원)가 이 줄을 잇는다.",
                                T_BODY, ls=1.65))
note(s, "주: 2025년 확정 매출, 전 채널 합산. 단위 억 원, 비중은 반올림\n출처: 메종 벨로르 재무팀")

# ════════════════════════════════════════════════════════════════════
# 14 셀스루 — 라인 (네이티브)
# ════════════════════════════════════════════════════════════════════
s, ty = body("컬렉션 06은 24주 만에 78%가 팔렸다.\n직전 컬렉션보다 17%p 높다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 헤어라인 라인] 네이티브 꺾은선. 두 계열 모두 1pt 같은 굵기, 색만 다르다(비교 = 차콜, 주인공 = 골드). 격자선·범례 없음, 끝점에만 마커와 직접 라벨. "
             "주석 세로선은 도형이라 기준 주차를 바꾸면 옮긴다.")
cap(s, ML, 2.42, 5, "SELL-THROUGH  —  24 SEMAINES")
text(s, ML, 2.62, 6, 0.26, P([("누적 셀스루, 출시 후 경과 주", S("nsr", 10.5, INK)), ("   %, 금액 기준", S("reg", 8, MUT))]), wrap=False, check=False)
cd = CategoryChartData()
cd.categories = [str(w_) for w_ in WEEKS]
cd.add_series("컬렉션 05", ST05)
cd.add_series("컬렉션 06", ST06)
CX, CY, CWd, CH = ML, 2.98, span(8) - 0.1, 3.3
PL = (0.06, 0.06, 0.8, 0.8)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 8)
va.maximum_scale, va.minimum_scale, va.major_unit = 100, 0, 50
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '0"%"', False
ca = ch.category_axis
axis_style(ca, MUT, 8, line=INK, lw=0.5)
cax = ca._element
for tag in ("c:tickLblSkip", "c:tickMarkSkip"):
    e = etree.Element(qn(tag))
    e.set("val", "2")
    nm_ = cax.find(qn("c:noMultiLvlLbl"))
    (nm_.addprevious(e) if nm_ is not None else cax.append(e))
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "midCat")
for k, col_ in enumerate((INK, GOLD)):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col_)
    sr.format.line.width = Pt(1.0)
    sr.marker.style = XL_MARKER_STYLE.NONE
    lp = sr.points[12]
    lp.marker.style = XL_MARKER_STYLE.CIRCLE
    lp.marker.size = 5
    lp.marker.format.fill.solid()
    lp.marker.format.fill.fore_color.rgb = rgb(col_)
    lp.marker.format.line.fill.background()
chart_fonts(ch)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
px_ = lambda i: X0 + W0 * i / 12
py_ = lambda v: Y0 + H0 * (1 - v / 100)
text(s, px_(12) + 0.12, py_(78) - 0.16, 1.6, 0.3, P([("78%", S("bod", 15, GOLD)), ("   컬렉션 06", S("reg", 8, GOLD))]), wrap=False, check=False)
text(s, px_(12) + 0.12, py_(61) - 0.16, 1.6, 0.3, P([("61%", S("bod", 15, INK)), ("   컬렉션 05", S("reg", 8, INK2))]), wrap=False, check=False)
line(s, px_(6), py_(49) - 0.55, px_(6), Y0 + H0, MUTL, 0.5, dash="dash")
text(s, px_(6) - 2.5, py_(49) - 0.62, 2.42, 0.4, [P("12주차", S("nsr", 8.5, INK), a="r"),
                                                    P("06  49%   ·   05  35%", S("reg", 7.5, MUT), a="r")], check=False)
line(s, RX, 2.42, MR, 2.42, INK, 0.5)
for k, (rn, head, desc) in enumerate([
        ("i.", "출시 4주 전에 교육을 끝냈다", "컬렉션 06부터 파트너 매장 판매 직원 교육을 출시 4주 전에 마쳤다. 첫 4주 셀스루가 12%에서 18%로 올랐다."),
        ("ii.", "한정 수량을 처음부터 밝혔다", "펜던트와 사이드보드에 연간 제작 수량을 표기했다. 300만 원 이상 오브제 5종의 셀스루는 평균 85%다(p.15).")]):
    yy = 2.6 + k * 1.75
    text(s, RX, yy, 0.5, 0.3, P(rn, S("bod", 16, GOLD)), wrap=False, check=False)
    text(s, RX + 0.5, yy + 0.02, RW - 0.5, 0.3, P(head, S("nsr", 11, INK)), check=False)
    text(s, RX + 0.5, yy + 0.4, RW - 0.5, 1.1, P(desc, T_BODY, ls=1.65))
    if k == 0:
        line(s, RX, yy + 1.55, MR, yy + 1.55, RULE, 0.5)
note(s, "주: 파트너 매장 18곳 POS 합산, 배분 금액(소비자가) 대비 판매 금액. 컬렉션 05 = 2025년 9월, 컬렉션 06 = 2026년 4월 출시\n출처: 메종 벨로르 파트너 판매 데이터")

# ════════════════════════════════════════════════════════════════════
# 15 가격 × 셀스루 — 산점도 (네이티브, 로그 가로축)
# ════════════════════════════════════════════════════════════════════
s, ty = body("가장 비싼 오브제가 가장 먼저 팔렸다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 산점도] 네이티브 분산형(가로축 로그 10–3,000만 원). 점 지름 6pt 차콜, 주인공 하나만 9pt 골드. 가격대 구분선·평균선·오브제명은 도형이며 "
             "좌표는 로그 변환으로 계산했다. 값을 바꾸면 이름표를 옮긴다.")
stand(s, ty + 0.1, "컬렉션 06 오브제 열 점의 가격과 24주 셀스루. 300만 원 이상 다섯 점은 평균 85%, 100만 원 미만 네 점은 66%가 팔렸다.")
cd = XyChartData()
sr_ = cd.add_series("컬렉션 06 오브제")
for nm, p, st, u in OBJ06:
    sr_.add_data_point(p, st)
CX, CY, CWd, CH = ML, 2.85, span(8) - 0.1, 3.42
PL = (0.07, 0.1, 0.9, 0.78)
XMIN, XMAX = 10, 3000
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(CX), E(CY), E(CWd), E(CH), cd)
ch = gf.chart
chart_base(ch, 8, MUT, plot_layout=PL)
xa, ya = ch.category_axis, ch.value_axis
axis_style(xa, MUT, 8, line=INK, lw=0.5)
xa.minimum_scale, xa.maximum_scale = XMIN, XMAX
sc_ = xa._element.find(qn("c:scaling"))
lb = etree.Element(qn("c:logBase"))
lb.set("val", "10")
sc_.insert(0, lb)
xa.tick_labels.number_format, xa.tick_labels.number_format_is_linked = '#,##0"만"', False
axis_style(ya, MUT, 8)
ya.minimum_scale, ya.maximum_scale, ya.major_unit = 0, 100, 50
ya.tick_labels.number_format, ya.tick_labels.number_format_is_linked = '0"%"', False
ser = ch.plots[0].series[0]
ser.format.line.fill.background()
ser.marker.style = XL_MARKER_STYLE.CIRCLE
ser.marker.size = 6
ser.marker.format.fill.solid()
ser.marker.format.fill.fore_color.rgb = rgb(INK)
ser.marker.format.line.fill.background()
hp = ser.points[0]
hp.marker.style = XL_MARKER_STYLE.CIRCLE
hp.marker.size = 9
hp.marker.format.fill.solid()
hp.marker.format.fill.fore_color.rgb = rgb(GOLD)
hp.marker.format.line.fill.background()
chart_fonts(ch)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CH, PL[2] * CWd, PL[3] * CH
lx_ = lambda v: X0 + W0 * (math.log10(v) - math.log10(XMIN)) / (math.log10(XMAX) - math.log10(XMIN))
ly_ = lambda v: Y0 + H0 * (1 - v / 100)
for xv in (100, 300):
    line(s, lx_(xv), Y0 - 0.05, lx_(xv), Y0 + H0, MUTL, 0.5, dash="dash")
line(s, X0, ly_(78), X0 + W0, ly_(78), GOLDL, 0.75, dash="dash")
text(s, X0 + 0.05, ly_(78) - 0.24, 2.2, 0.2, P("컬렉션 평균 78%", S("reg", 7.5, GOLDD)), wrap=False, check=False)
text(s, X0, Y0 - 0.3, lx_(100) - X0 - 0.08, 0.2, P("100만 원 미만  ·  평균 66%", S("reg", 7.5, MUT), a="r"), wrap=False, check=False)
text(s, lx_(300) + 0.08, Y0 - 0.3, 2.6, 0.2, P("300만 원 이상  ·  평균 85%", S("med", 7.5, GOLDD)), wrap=False, check=False)
# 이름표는 핵심 네 점만 — 주인공·최고가·최저가·중간대 단독(절제)
OFF = {"Halo 펜던트": (-0.14, -0.24, "r"), "Sillage 사이드보드": (0.12, -0.11, "l"),
       "Arc 벽거울": (-0.12, -0.1, "r"), "Brume 디퓨저": (0.0, 0.1, "c")}
for nm, p, st, u in OBJ06:
    if nm not in OFF:
        continue
    dx, dy, a = OFF[nm]
    xx, yy = lx_(p), ly_(st)
    key = nm == "Halo 펜던트"
    tw = 1.7
    bx = {"l": xx + dx, "r": xx + dx - tw, "c": xx - tw / 2}[a]
    text(s, bx, yy + dy - 0.02, tw, 0.2, P([(nm, S("nsr", 8, GOLDD if key else INK2)), (f"  {st}%", S("bod", 9, GOLDD if key else MUT))], a=a),
         wrap=False, check=False)
line(s, RX, 2.42, MR, 2.42, INK, 0.5)
text(s, RX - 0.03, 2.55, RW, 0.95, P([("85", S("bod", 56, GOLD)), ("%", S("bod", 22, GOLD))], ls=1.0), wrap=False, check=False)
text(s, RX, 3.5, RW, 0.3, P("300만 원 이상 다섯 점의 평균 셀스루", S("reg", 8, MUT)), check=False)
text(s, RX - 0.02, 3.85, RW, 0.6, P([("66", S("bod", 30, INK)), ("%", S("bod", 13, INK))], ls=1.0), wrap=False, check=False)
text(s, RX, 4.4, RW, 0.3, P("100만 원 미만 네 점", S("reg", 8, MUT)), check=False)
line(s, RX, 4.82, MR, 4.82, RULE, 0.5)
text(s, RX, 4.95, RW, 1.3, P("그래서 컬렉션 07은 보급형을 늘리지 않고 300만 원 이상 오브제를 다섯 점에서 여섯 점으로 늘렸다.", T_BODY, ls=1.65))
note(s, "주: 셀스루 = 24주 누적 판매 금액 ÷ 배분 금액(소비자가). 가로축은 로그 눈금, 단위 만 원. 컬렉션 평균은 금액 가중\n출처: 메종 벨로르 파트너 판매 데이터(18개 매장)")

# ════════════════════════════════════════════════════════════════════
# 16 라인시트 — 네이티브 표
# ════════════════════════════════════════════════════════════════════
s, ty = body("여덟 점 모두 소비자가의 58%에 공급한다.\n첫 발주는 3월 19일에 마감한다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 라인시트 표] 네이티브 표, 세로선 없이 0.5pt 헤어라인만. 머리행은 7.5pt 캡션, 오브제명은 Bodoni 라틴 + 한글, 금액은 Bodoni 오른쪽 정렬. "
             "마지막 행은 '최소 수량 기준 첫 발주 합계' — 행을 바꾸면 합계를 다시 계산한다.")
cols = [0.5, 2.55, 2.1, 1.75, 1.15, 1.15, 0.95, MR - ML - (0.5 + 2.55 + 2.1 + 1.75 + 1.15 + 1.15 + 0.95)]
rows = [0.36] + [0.41] * 8 + [0.46]
tb = Table(s, ML, 2.2, cols, rows)
HD = ["N°", "오브제", "소재", "크기 (cm)", "소비자가", "공급가", "최소 발주", "리드타임"]
for c, h_ in enumerate(HD):
    tb.cell(0, c, P(h_, S("reg", 7.5, MUT, spc=0.3), a="r" if c >= 4 else "l"), anchor="b", mb=0.06)
for r, (row, wv) in enumerate(zip(C07, WHOLE), 1):
    no, lat, kor, mat, dim, price, moq, lead = row
    key = no == "01"
    tb.cell(r, 0, P(no, S("bod", 10.5, GOLD if key else MUT)))
    tb.cell(r, 1, P([(lat, S("bod", 12.5, INK)), ("  " + kor, S("nsl", 9.5, INK2))]))
    tb.cell(r, 2, P(mat, S("nsr", 9, INK2)))
    tb.cell(r, 3, P(dim, S("nsr", 9, INK2)))
    tb.cell(r, 4, P(f"{price:,}", S("bodr", 12.5, INK), a="r"))
    tb.cell(r, 5, P(f"{wv:,}", S("bodr", 12.5, GOLD if key else INK), a="r"))
    tb.cell(r, 6, P(f"{moq}점", S("nsr", 9.5, INK2), a="r"))
    tb.cell(r, 7, P(f"{lead}주", S("nsr", 9.5, INK2), a="r"))
    tb.hline(r, RULE, 0.5)
tb.cell(9, 1, P("최소 수량 기준 첫 발주 합계", S("nsm", 9.5, INK)))
tb.cell(9, 4, P(f"{OPEN_R:,}", S("bodr", 13, INK), a="r"))
tb.cell(9, 5, P(f"{OPEN_W:,}", S("bodr", 13, INK), a="r"))
tb.cell(9, 7, P("만 원", S("reg", 7.5, MUT), a="r"))
tb.hline(0, INK, 0.5)
tb.hline(8, INK, 0.5)
tb.hline(9, INK, 0.5)
tb.finalize()
note(s, "주: 금액 단위 만 원, 부가세 포함 소비자가. 공급가 = 소비자가 × 58%(메종 파트너, 마진 42%). 아틀리에 파트너는 52%(p.17)\n출처: 메종 벨로르 2027 라인시트 v1.2 (2026.12)", y=6.48)

# ════════════════════════════════════════════════════════════════════
# 17 파트너 등급 비교 — 대칭 2열
# ════════════════════════════════════════════════════════════════════
s, ty = body("아틀리에 파트너는 마진 6%p를 더 받는 대신,\n연 6억 원 이상을 발주한다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 대칭 비교] 가운데 축을 기준으로 왼쪽 값은 오른쪽 정렬, 오른쪽 값은 왼쪽 정렬, 기준 이름은 가운데 캡션. 2열만 쓴다(3열 금지). "
             "제안하는 쪽(오른쪽) 헤드라인 아래에만 골드 룰. 기준 행은 7개 이하.")
CXc = W / 2
LW_, GAPc = 3.2, 1.0
lx1, rx0 = CXc - GAPc - LW_, CXc + GAPc
CY0 = 2.42
text(s, CXc - GAPc - LW_, CY0, LW_, 0.75, P("Maison", S("bod", 38, INK), a="r", ls=1.0), wrap=False, check=False)
text(s, rx0, CY0, LW_, 0.75, P("Atelier", S("bod", 38, INK), ls=1.0), wrap=False, check=False)
text(s, CXc - 0.6, CY0 + 0.23, 1.2, 0.3, P("versus", S("bod", 12, MUT), a="c"), wrap=False, check=False)
text(s, CXc - GAPc - LW_, CY0 + 0.74, LW_, 0.25, P("메종 파트너  ·  현재 13곳", S("reg", 8.5, MUT), a="r"), wrap=False, check=False)
text(s, rx0, CY0 + 0.74, LW_, 0.25, P("아틀리에 파트너  ·  현재 5곳", S("reg", 8.5, GOLDD)), wrap=False, check=False)
line(s, rx0, CY0 + 1.08, rx0 + 0.45, CY0 + 1.08, GOLD, 0.75)
CMP = [("공급 마진", ("42", "%"), ("48", "%")),
       ("연간 최소 발주", ("2.4", " 억 원"), ("6", " 억 원")),
       ("공급가율", ("58", "%"), ("52", "%")),
       ("독점 오브제", "없음", "지역 독점 에디션 2종"),
       ("매장 연출", "VM 가이드북 · 집기 대여", "아틀리에 설계 숍인숍 · 시공비 50%"),
       ("신제품 공개", "공식 출시일 9월 1일", "4주 선공개 8월 4일"),
       ("교육", "연 1회 온라인", "분기 1회 · 성수 아틀리에 연수")]
yy = CY0 + 1.3
line(s, lx1, yy, rx0 + LW_, yy, INK, 0.5)
for k, (crit, a_, b_) in enumerate(CMP):
    rh_ = 0.37
    text(s, CXc - GAPc + 0.1, yy + 0.095, 2 * GAPc - 0.2, 0.2, P(crit, S("reg", 8, MUT, spc=0.3), a="c"), wrap=False, check=False)
    for val, xx, a, side in ((a_, lx1, "r", 0), (b_, rx0, "l", 1)):
        if isinstance(val, tuple):
            text(s, xx, yy + 0.015, LW_, 0.36, P([(val[0], S("bod", 17, GOLD if side else INK)), (val[1], S("nsl", 9, MUT))], a=a),
                 wrap=False, check=False)
        else:
            text(s, xx, yy + 0.075, LW_, 0.26, P(val, S("nsr", 10, INK if side else INK2), a=a), check=False)
    yy += rh_
    line(s, lx1, yy, rx0 + LW_, yy, RULE if k < len(CMP) - 1 else INK, 0.5)
note(s, "주: 2027년 1월 1일 계약분부터 적용. 연간 최소 발주는 공급가 기준. 아틀리에 파트너 지역 독점은 반경 3km\n출처: 메종 벨로르 파트너십 정책 2027")

# ════════════════════════════════════════════════════════════════════
# 18 2027 일정 — 헤어라인 간트
# ════════════════════════════════════════════════════════════════════
s, ty = body("3월 19일에 발주를 마감하면,\n9월 1일 모든 매장에 동시에 놓인다", "III", "Partenariat",
             "[레이아웃 02 본문 · 헤드라인 — 헤어라인 로드맵] 월 12칸, 날짜는 일 단위 비례 좌표(1월 1일 = 0). 기간은 막대가 아니라 1.5pt 선, 시점은 골드 점. 임계 경로(발주→생산→입고→출시)만 차콜, 나머지는 웜그레이. "
             "공식 출시 하나만 큰 골드 점 + 세로 점선.")
GX0, GX1 = 3.55, MR
GY0 = 2.45
cap(s, ML, GY0, 2, "2027")
MON = ["JAN", "FÉV", "MAR", "AVR", "MAI", "JUIN", "JUIL", "AOÛT", "SEPT", "OCT", "NOV", "DÉC"]
dx_ = lambda doy: GX0 + (GX1 - GX0) * doy / 365
MDAY = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 365]
for m in range(12):
    cap(s, dx_(MDAY[m]) + 0.04, GY0, 0.8, MON[m])
    line(s, dx_(MDAY[m]), GY0 + 0.2, dx_(MDAY[m]), GY0 + 0.28, INK, 0.5)
line(s, dx_(365), GY0 + 0.2, dx_(365), GY0 + 0.28, INK, 0.5)
line(s, ML, GY0 + 0.28, MR, GY0 + 0.28, INK, 0.5)
doy = lambda m, d: MDAY[m - 1] + d - 1
GANTT = [("라인시트·가격 공개", "1.12", ("m", doy(1, 12)), False),
         ("첫 발주 창", "1.12 — 3.19", ("b", doy(1, 12), doy(3, 19)), True),
         ("성수 아틀리에 프리뷰", "2.16 — 2.27", ("b", doy(2, 16), doy(2, 27)), False),
         ("파리 프레젠테이션", "4.14", ("m", doy(4, 14)), False),
         ("생산", "3.22 — 6.25", ("b", doy(3, 22), doy(6, 25)), True),
         ("파트너 매장 입고", "7.5 — 7.30", ("b", doy(7, 5), doy(7, 30)), True),
         ("아틀리에 파트너 선공개", "8.4", ("m", doy(8, 4)), False),
         ("공식 출시 — 전 매장", "9.1", ("k", doy(9, 1)), True),
         ("홀리데이 에디션 공개", "11.2", ("m", doy(11, 2)), False)]
for i, (nm, dt, g, crit) in enumerate(GANTT):
    y = GY0 + 0.28 + i * 0.4
    cy_ = y + 0.2
    key = g[0] == "k"
    text(s, ML, y + 0.08, 1.9, 0.26, P(nm, S("nsm" if key else "nsr", 9.5, INK if crit else INK2)), check=False)
    text(s, ML + 1.9, y + 0.1, 0.65, 0.22, P(dt, S("bod", 9.5, GOLD if key else MUT), a="r"), wrap=False, check=False)
    if g[0] == "b":
        line(s, dx_(g[1]), cy_, dx_(g[2] + 1), cy_, INK if crit else MUTL, 1.5)
        for e_ in (g[1], g[2] + 1):
            line(s, dx_(e_), cy_ - 0.05, dx_(e_), cy_ + 0.05, INK if crit else MUTL, 0.75)
    elif key:
        dot(s, dx_(g[1]), cy_, 0.15, GOLD)
    else:
        dot(s, dx_(g[1]), cy_, 0.085, GOLD)
    line(s, ML, y + 0.4, MR, y + 0.4, RULE, 0.5)
kx = dx_(doy(9, 1))
line(s, kx, GY0 + 0.3, kx, GY0 + 0.28 + 7 * 0.4 + 0.12, GOLD, 0.5, dash="dash")
text(s, kx + 0.12, GY0 + 0.28 + 7 * 0.4 + 0.08, 2.2, 0.26, P("8.4 선공개에서 4주 뒤", S("reg", 7.5, GOLDD)), wrap=False, check=False)
note(s, "주: 날짜는 2027년 기준, 가로 위치는 일 단위 비례. 생산 기간은 리드타임이 가장 긴 Strate 사이드보드(12주) 기준\n출처: 메종 벨로르 2027 운영 일정 v1.0", y=6.45)

# ════════════════════════════════════════════════════════════════════
# 19 파트너 인용 (임팩트)
# ════════════════════════════════════════════════════════════════════
s = new(LO_FREE, "[레이아웃 04 빈 지면 — 풀쿼트] 골드 따옴표(Bodoni 200pt)를 왼쪽 여백에 걸고, 인용문은 Noto Serif KR Light 30pt 두 줄. 서명은 골드 룰 아래 이름·직함. "
                 "오른쪽 아래 큰 숫자 하나가 인용을 받쳐 준다 — 숫자 출처를 각주로 단다.")
kicker(s, "III", "Partenariat")
text(s, ML - 0.1, 1.1, 1.6, 1.8, P("“", S("bod", 170, GOLD), ls=1.0), wrap=False, check=False)
text(s, 2.35, 2.05, 9.0, 1.7, [P("벨로르 조명은 우리 매장에서", S("nsl", 30, INK), ls=1.45),
                               P("할인 없이 팔리는 유일한 조명이다.", S("nsl", 30, INK), ls=1.45)])
line(s, 2.35, 4.1, 2.8, 4.1, GOLD, 0.75)
text(s, 2.35, 4.28, 5, 0.3, P("한서진", S("nsr", 12, INK)), wrap=False, check=False)
text(s, 2.35, 4.62, 6, 0.25, P("리빙 편집 매장 수석 바이어  ·  서울  ·  2021년부터 메종 파트너", S("reg", 8, MUT, spc=0.3)), wrap=False, check=False)
line(s, 9.3, 5.05, MR, 5.05, INK, 0.5)
text(s, 9.27, 5.12, 3.0, 1.0, P("0", S("bod", 60, GOLD), ls=1.0), wrap=False, check=False)
text(s, 10.2, 5.42, 2.13, 0.6, P("2021년 이후 파트너 매장의 할인 판매 건수", S("reg", 8, MUT), ls=1.45))
text(s, 9.3, 6.42, 3.03, 0.36, P("출처: 메종 벨로르 정가 정책 감사, 2026.11", T_NOTE), check=False)

# ════════════════════════════════════════════════════════════════════
# 20 콜로폰 (뒤표지 · 인버스)
# ════════════════════════════════════════════════════════════════════
s = new(LO_INV, "[레이아웃 05 인버스 · 차콜 — 뒤표지] 제목 플레이스홀더를 지우고 워드마크·연락처·문서 정보만 둔다. 하단 세 칸(문의·아틀리에·문서)과 서체 표기(콜로폰)는 "
                "브랜드 북의 관습이다 — 실제 연락처로 바꾼다.")
for p in list(s.placeholders):
    p._element.getparent().remove(p._element)
text(s, W / 2 - 4 + 0.08, 2.55, 8, 0.7, P("VELLAURE", S("bod", 34, PAPER, spc=16), a="c"), wrap=False, check=False)
cap(s, W / 2 - 3, 3.38, 6, "MAISON DE LUMIÈRE  —  SÉOUL, DEPUIS 2011", st=T_CAPG, a="c")
line(s, W / 2 - 0.3, 3.85, W / 2 + 0.3, 3.85, GOLD, 0.75)
text(s, W / 2 - 4, 4.08, 8, 0.6, P("본 자료는 메종 벨로르 파트너 전용이다. 2026년 수치는 11월까지의 실적에 기초한 추정치다.", S("nsl", 11, MUTL), a="c", ls=1.6))
BK = [("PARTENARIATS", "partners@vellaure.example\n+82 2 0000 0000"), ("ATELIER", "서울 성동구 · 방문 예약제\n화—토 10:00—18:00"),
      ("DOCUMENT", "VL-PB-2027-01\n2026년 12월 · 제1판")]
for i, (k, v) in enumerate(BK):
    cw3 = (CW - 0.8) / 3
    bx = ML + i * (cw3 + 0.4)
    line(s, bx, 5.55, bx + cw3, 5.55, INKR, 0.5)
    cap(s, bx, 5.7, 3, k, st=T_CAPG)
    text(s, bx, 5.95, cw3, 0.5, P(v, S("reg", 8.5, MUTL), ls=1.5), check=False)
cap(s, ML, 6.95, 8, "COMPOSÉ EN BODONI MODA, NOTO SERIF KR & PRETENDARD", st=S("med", 6.5, MUT, spc=1.4))
cap(s, MR - 3, 6.95, 3, "N° 07", st=S("bod", 10, GOLD), a="r")

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("palette", {k: v for k, v in [("INK2", INK2), ("MUTL", MUTL), ("RULE", RULE), ("TONE_HI", TONE_HI), ("TONE_LO", TONE_LO),
                                     ("FLOOR_HI", FLOOR_HI), ("GOLDL", GOLDL), ("GOLDD", GOLDD), ("INKR", INKR), ("TRAV", TRAV), ("LINEN", LINEN)]})
print("\n".join(WARN) if WARN else "no overflow warnings")
