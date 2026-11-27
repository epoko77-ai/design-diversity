# -*- coding: utf-8 -*-
"""ppt-korea-policy-navy — renewal v5 네이티브 템플릿 (20장).
장르: 정부·공공기관 정책 추진계획 브리핑 (가상 기관 '디지털산업진흥청').
실행: python3 build.py  → template.pptx
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "scripts", "pptx_kit"))
from kit import *  # noqa
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# ── 팔레트 (원본 팩 hex 그대로 + 같은 계열 명도 단계) ─────────────────────
NAVY, BLUE, RED, GREEN = "0B2C5C", "1B66C9", "E03B3B", "1F9D57"
TINT, INK, MUT, RUL = "E8F1FB", "1A1A1A", "5C6470", "C5D2E3"
SUB, GRID, WHT = "9DB4CE", "E3EAF3", "FFFFFF"
# 명도 단계(같은 계열): 블루 틴트 · 네이비 틴트
TINT2 = "F3F7FC"      # 더 옅은 블루 틴트 — 계획 기간·합계 행
BLUE_L = "76A3DE"     # 블루 중간 틴트 — 누적 막대 3계열
BLUE_XL = "C9DBF2"    # 블루 옅은 틴트 — 누적 막대 4계열
N_TXT = "D6E2F1"      # 네이비 위 본문 텍스트
N_DIM = "7F98BC"      # 네이비 위 보조 텍스트
N_LINE = "34557F"     # 네이비 위 헤어라인

THEME = {
    "name": "Korea Policy Navy",
    "colors": {"dk1": INK, "lt1": WHT, "dk2": NAVY, "lt2": TINT, "accent1": BLUE, "accent2": NAVY,
               "accent3": SUB, "accent4": GREEN, "accent5": RED, "accent6": MUT,
               "hlink": BLUE, "folHlink": MUT},
    "major": "Pretendard", "minor": "Pretendard",
}

# ── 그리드: 13.333 × 7.5in, 좌우 0.7in, 12열, 거터 0.2in ──────────────────
W, H = 13.333, 7.5
ML, CW = 0.7, 11.933
CR = ML + CW
GUT = 0.2
COLW = (CW - 11 * GUT) / 12
BAR_H = 0.9            # 헤더바 = 캔버스 높이의 12%


def cx(i):
    return ML + i * (COLW + GUT)


def span(n):
    return n * COLW + (n - 1) * GUT


# ── 타입 스케일 ───────────────────────────────────────────────────────
T_TITLE = S("bold", 22, WHT, spc=-0.4)
T_HEAD = S("semi", 14, NAVY, spc=-0.2)
T_SRC = S("reg", 8, MUT)
T_SRCB = S("semi", 8, MUT)
T_LBL = S("med", 9, MUT)
ROMAN = face("notoserifkr", 300, ea="notoserifkr")   # 로마숫자 전용 세리프(Pretendard Ⅰ은 막대로 보임)
LATIN_ROMAN = {"Ⅰ": "I", "Ⅱ": "II", "Ⅲ": "III", "Ⅳ": "IV", "Ⅴ": "V", "Ⅵ": "VI"}  # 비례폭 라틴 문자 — 좌측 정렬이 맞음

DOC = "중소 제조 AI 전환(AX) 가속화 3개년 추진계획(2027~2029)"
AGENCY = "디지털산업진흥청"
CHAPTERS = [("Ⅰ", "추진 배경 및 현황"), ("Ⅱ", "비전 및 추진 전략"), ("Ⅲ", "세부 추진 과제"),
            ("Ⅳ", "재원 및 추진 일정"), ("Ⅴ", "추진 체계 및 기대 효과"), ("Ⅵ", "향후 계획")]

D = Deck(THEME)
D.prs.core_properties.title = "한국 정책보고서 네이비 — 정책 추진계획 브리핑 템플릿"
D.prs.core_properties.author = "design-diversity"
L_COVER, L_BODY, L_DIV, L_FULL, L_DENSE = ("01 표지", "02 본문 · 헤더바+헤드메시지", "03 간지",
                                           "04 전면 · 네이비", "05 본문 · 헤더바")
D.keep_layouts({0: L_COVER, 1: L_BODY, 2: L_DIV, 5: L_DENSE, 6: L_FULL})

for el in D.prs.part._element.iter(qn("a:defRPr")):
    el.set("sz", "1200")


# ── 로컬 헬퍼 (kit 제안 대상) ─────────────────────────────────────────
def _ph(lo, *types):
    return [p for p in lo.placeholders if p.placeholder_format.type in types]


def _rpr(st):
    face_, bold, _, eak = FACE[st["f"]]
    ea = FACE[st.get("ea", eak)][0]
    return (f'<a:rPr lang="ko-KR" altLang="en-US" sz="{int(st["s"]*100)}" b="{1 if bold else 0}" spc="{int(st.get("spc",0)*100)}">'
            f'<a:solidFill><a:srgbClr val="{st["c"]}"/></a:solidFill>'
            f'<a:latin typeface="{face_}"/><a:ea typeface="{ea}"/><a:cs typeface="{ea}"/></a:rPr>')


def pagenum_box(target_shapes, x, y, w, h, st):
    """공문서식 쪽 번호 '- N -' (슬라이드 번호 필드 + 앞뒤 대시)."""
    tb = target_shapes.add_textbox(E(x), E(y), E(w), E(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    txBody = tf._txBody
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    r = _rpr(st)
    xml = (f'<a:p xmlns:a="{A_NS}"><a:pPr algn="ctr"/><a:r>{r}<a:t>- </a:t></a:r>'
           f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{r}<a:t>‹#›</a:t></a:fld>'
           f'<a:r>{r}<a:t> -</a:t></a:r></a:p>')
    txBody.append(etree.fromstring(xml))
    return tb


def emblem(sl, x, y, u=0.085, g=0.025, dark=True):
    """가상 기관 심벌 — 2×2 정사각, 우하단 1칸만 블루."""
    base = WHT if dark else NAVY
    out = []
    for i in range(2):
        for j in range(2):
            out.append(box(sl, x + j * (u + g), y + i * (u + g), u, u, fill=BLUE if (i, j) == (1, 1) else base))
    return out


def wordmark(sl, xr, ycen, size=10, dark=True, u=0.085, xl=None):
    st = S("bold", size, WHT if dark else NAVY, spc=-0.1)
    tw = text_fit_w([P(AGENCY, st)])
    ew = 2 * u + 0.025
    x0 = xl if xl is not None else xr - tw - ew - 0.1
    shapes = emblem(sl, x0, ycen - ew / 2, u=u, dark=dark)
    t = text(sl, x0 + ew + 0.1, ycen - size / 72 * 0.75, tw + 0.05, size / 72 * 1.5, P(AGENCY, st), wrap=False, check=False)
    return shapes + [t]


def emph_runs(txt, st):
    """'**강조**' → 블루 Bold, '[[키워드]]' → 네이비 SemiBold."""
    out = []
    import re
    for tok in re.split(r"(\*\*.+?\*\*|\[\[.+?\]\])", txt):
        if not tok:
            continue
        if tok.startswith("**"):
            out.append((tok[2:-2], dict(st, f="bold", c=BLUE)))
        elif tok.startswith("[["):
            out.append((tok[2:-2], dict(st, f="semi", c=NAVY)))
        else:
            out.append((tok, st))
    return out


GLYPH = {1: "□", 2: "○", 3: "-", 4: "※"}


def gae(items, base=11, ls=1.32, gap1=8, gap2=2.5):
    """한국 공공보고서 개조식 위계 □ → ○ → - → ※ (내어쓰기 정렬)."""
    paras = []
    for k, (lv, txt) in enumerate(items):
        if lv == 1:
            st, ind, li, bc = S("bold", base + 1.5, NAVY), 0.0, 0.26, NAVY
        elif lv == 2:
            st, ind, li, bc = S("reg", base, INK), 0.08, 0.22, BLUE
        elif lv == 3:
            st, ind, li, bc = S("reg", base - 1, MUT), 0.30, 0.15, MUT
        else:
            st, ind, li, bc = S("reg", base - 1.5, MUT), 0.08, 0.22, MUT
        sb = 0 if k == 0 else (gap1 if lv == 1 else gap2)
        p = P(emph_runs(txt, st), ls=ls, sb=sb, bullet=GLYPH[lv], indent=ind, lvl_indent=li)
        p["bullet_color"] = bc
        paras.append(p)
    return paras


def chrome(s, chip, label):
    """헤더바 좌측: 장 번호 칩 + 장 이름(헤더 타이틀은 플레이스홀더)."""
    st = S("bold", 16, WHT) if len(chip) == 1 else S("bold", 9.5, WHT, spc=-0.2)
    box(s, ML, 0.22, 0.46, 0.46, fill=BLUE, paras=P(chip, st, a="c"), inset=0, inset_tb=0, check=False)
    text(s, ML + 0.62, 0.135, 7, 0.2, P(label, S("med", 9, SUB, spc=0.2)), wrap=False, check=False)


def source(s, src, y=6.6, w=None, dark=False):
    paras = []
    a_, b_ = (S("reg", 8, N_DIM), S("semi", 8, N_DIM)) if dark else (T_SRC, T_SRCB)
    for ln in src.split("\n"):
        for key in ("주:", "자료:", "※"):
            if ln.startswith(key):
                paras.append(P([(key, b_), (ln[len(key):], a_)], ls=1.2))
                break
        else:
            paras.append(P(ln, a_, ls=1.2))
    text(s, ML, y, w or span(9), 0.36, paras)


# ── 시그니처: 추진 체계 격자(4대 전략 × 12대 과제) ─────────────────────
def grid_xy(x0, y0, c, g, rows=4, cols=3):
    """격자 칸 좌상단 좌표 (i=행, j=열)."""
    return [(i, j, x0 + j * (c + g), y0 + i * (c + g)) for i in range(rows) for j in range(cols)]


def line_field(s, x0, y0, c, g, rows, cols, hx=(0, None), vy=(0, None), alpha=0.85):
    """격자 칸 경계를 화면 끝까지 연장한 헤어라인 — 추진 체계의 '작도선'."""
    hx1 = W if hx[1] is None else hx[1]
    vy1 = H if vy[1] is None else vy[1]
    for j in range(cols):
        for d in (0, c):
            ln_ = line(s, x0 + j * (c + g) + d, vy[0], x0 + j * (c + g) + d, vy1, N_LINE, 0.5)
            line_alpha(ln_, alpha)
    for i in range(rows):
        for d in (0, c):
            ln_ = line(s, hx[0], y0 + i * (c + g) + d, hx1, y0 + i * (c + g) + d, N_LINE, 0.5)
            line_alpha(ln_, alpha)


def ghost(s, x, y, w, h, a=0.3):
    """네이비 위 반투명 칸(헤어라인 색 30%) — 그라디언트 대신 쓰는 투명 겹침."""
    b = box(s, x, y, w, h, fill=N_LINE)
    set_fill(b, N_LINE, alpha=a)
    return b


def _title(s, title):
    fill_tf(s.shapes.title.text_frame, P(title, T_TITLE, ls=1.0))
    _check_fit(P(title, T_TITLE, ls=1.0), 9.05, 0.46, label="title")


def body(title, chip, label, head=None, src=None, notes=None):
    """head가 있으면 레이아웃 02(헤드 메시지), 없으면 05(헤더바만)."""
    s = D.slide(L_BODY if head else L_DENSE, notes)
    chrome(s, chip, label)
    _title(s, title)
    if head:
        hp = P(head, T_HEAD, ls=1.28)
        fill_tf(s.placeholders[1].text_frame, hp)
        _check_fit(hp, CW, 0.64, label="head")
    if src:
        source(s, src)
    return s


def tbl_head(tb, r, labels, aligns, st=None, fill=TINT, top=NAVY):
    st = st or S("semi", 9.5, NAVY)
    for c, (lab, al) in enumerate(zip(labels, aligns)):
        tb.cell(r, c, P(lab, st, a=al, ls=1.1))
        tb.fill(r, c, fill)
    tb.hline(r, top, 1.5, side="T")
    tb.hline(r, NAVY, 0.75)


def legend_sq(s, x, y, items, size=8.5):
    for label, fill, ln in items:
        box(s, x, y + 0.04, 0.11, 0.11, fill=fill, line=ln, lw=0.75)
        st = S("reg", size, MUT)
        w = text_fit_w([P(label, st)])
        text(s, x + 0.17, y, w + 0.05, 0.19, P(label, st), wrap=False, check=False)
        x += 0.17 + w + 0.26
    return x


def diamond(s, cxx, cyy, d, fill, line_c=None):
    return box(s, cxx - d / 2, cyy - d / 2, d, d, fill=fill, line=line_c, lw=0.75, shape="diamond")


def arrow_line(s, pts, color=BLUE, w=1.25, dash=None, head=True):
    """직교 커넥터(꺾은선) — 마지막 구간에만 화살촉."""
    for i in range(len(pts) - 1):
        (x1, y1), (x2, y2) = pts[i], pts[i + 1]
        last = i == len(pts) - 2
        line(s, x1, y1, x2, y2, color, w, dash=dash, tail="triangle" if (last and head) else None)


N0 = lambda v: f"{v:,.0f}"

# ════════════════════════════════════════════════════════════════════
# 레이아웃 구성
# ════════════════════════════════════════════════════════════════════
lo_cover = D.layouts[L_COVER]
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)[0],
                  ML, 1.5, 6.3, 1.5, 40, "bold", WHT, spc=-1.2, ls=1.15, prompt="보고서 제목 (2줄 이내)")
style_placeholder(_ph(lo_cover, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)[0],
                  ML, 3.42, 6.3, 0.66, 13.5, "reg", N_TXT, ls=1.4, prompt="기간 · 전략 체계 · 총사업비 한 줄")
lo_body = D.layouts[L_BODY]
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.TITLE)[0], ML + 0.62, 0.35, 9.05, 0.46, 22, "bold", WHT,
                  spc=-0.4, ls=1.0, prompt="짧은 결론형 헤드라인 (한 줄)")
style_placeholder(_ph(lo_body, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY)[0], ML, 1.1, CW, 0.64, 14, "semi", NAVY,
                  spc=-0.2, ls=1.28, anchor="m", prompt="헤드 메시지 — 이 장의 결론을 수치와 함께 1~2문장으로")
lo_dense = D.layouts[L_DENSE]
style_placeholder(_ph(lo_dense, PP_PLACEHOLDER.TITLE)[0], ML + 0.62, 0.35, 9.05, 0.46, 22, "bold", WHT,
                  spc=-0.4, ls=1.0, prompt="짧은 결론형 헤드라인 (한 줄)")
lo_div = D.layouts[L_DIV]
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.TITLE)[0], 2.6, 4.2, 5.1, 0.8, 40, "bold", WHT,
                  spc=-1.2, ls=1.0, prompt="장 제목")
style_placeholder(_ph(lo_div, PP_PLACEHOLDER.BODY)[0], 2.6, 5.42, 4.8, 1.0, 13, "reg", N_TXT,
                  ls=1.5, prompt="이 장의 결론 1~2문장")
bg(D.layouts[L_FULL], NAVY)

sc = D.scratch()
# 헤더바 + 블루 키라인 + 워드마크 + 바닥글 (본문 레이아웃 2종)
for lname in (L_BODY, L_DENSE):
    D.move_to_layout(box(sc, 0, 0, W, BAR_H, fill=NAVY, name="헤더바"), lname)
    D.move_to_layout(box(sc, 0, BAR_H, W, 0.035, fill=BLUE, name="키라인"), lname)
    for shp in wordmark(sc, CR, 0.45, 10, dark=True):
        D.move_to_layout(shp, lname)
    D.move_to_layout(line(sc, ML, 7.0, CR, 7.0, RUL, 0.5), lname)
    D.move_to_layout(text(sc, ML, 7.08, 6, 0.2, P(DOC, S("reg", 8, MUT)), wrap=False, check=False), lname)
    D.move_to_layout(pagenum_box(sc.shapes, W / 2 - 0.5, 7.07, 1.0, 0.22, S("med", 9, INK)), lname)
    D.move_to_layout(text(sc, CR - 3, 7.08, 3, 0.2, P(AGENCY + "  ·  2026. 12.", S("reg", 8, MUT), a="r"),
                          wrap=False, check=False), lname)
# 헤드 메시지 아래 룰(레이아웃 02만): 회색 헤어라인 + 네이비 짧은 굵은 선
D.move_to_layout(line(sc, ML, 1.86, CR, 1.86, RUL, 0.75), L_BODY)
D.move_to_layout(box(sc, ML, 1.845, 0.62, 0.03, fill=NAVY), L_BODY)
# 표지: 전면 네이비 색면
D.move_to_layout(box(sc, 0, 0, W, H, fill=NAVY, name="표지 색면"), L_COVER)
D.move_to_layout(box(sc, ML, 3.18, 0.9, 0.06, fill=BLUE, name="표지 키라인"), L_COVER)
# 간지: 좌측 60% 네이비 패널
D.move_to_layout(box(sc, 0, 0, 8.0, H, fill=NAVY, name="간지 패널"), L_DIV)
D.move_to_layout(box(sc, 2.6, 5.2, 0.6, 0.05, fill=BLUE), L_DIV)

# ════════════════════════════════════════════════════════════════════
# 숫자 SSOT (모든 장이 이 값을 공유)
# ════════════════════════════════════════════════════════════════════
YRS = ["2027", "2028", "2029"]
STRATS = [("1", "도입 장벽 해소"), ("2", "실증·확산 거점"), ("3", "데이터·인력 기반"), ("4", "제도·거버넌스")]
TASKS = [  # code, 과제명, 주관, 협조, 2027, 2028, 2029
    ("1-1", "AI 도입 진단 바우처", "AX진단지원과", "지역 AX혁신센터", 320, 380, 400),
    ("1-2", "AX 정책자금·보증 확대", "금융지원과", "정책금융기관", 600, 700, 800),
    ("1-3", "표준 AI 솔루션 구독 지원", "솔루션보급과", "AI 공급기업", 260, 340, 400),
    ("2-1", "업종별 AI 실증 팩토리 100곳", "제조AX실증과", "광역지자체", 500, 600, 500),
    ("2-2", "권역별 AX 혁신센터 5곳", "지역혁신과", "광역지자체", 300, 350, 350),
    ("2-3", "대·중소 공급망 동반 확산", "공급망협력과", "대·중견기업", 150, 200, 250),
    ("3-1", "제조 데이터 공유 플랫폼", "데이터정책과", "업종별 협회", 200, 220, 180),
    ("3-2", "현장 AI 인력 3만 명 양성", "인재양성과", "직업훈련기관", 300, 350, 350),
    ("3-3", "제조 AI 공급기업 육성", "AI산업육성과", "전문기관", 120, 150, 130),
    ("4-1", "제조AX 촉진법(가칭) 제정", "법무혁신담당관", "관계부처", 10, 15, 15),
    ("4-2", "제조 AI 품질 인증 도입", "AI품질인증과", "시험인증기관", 60, 80, 80),
    ("4-3", "성과 관리·환류 체계", "기획조정관", "성과평가단", 40, 50, 50),
]
YEAR_TOT = [sum(t[4 + k] for t in TASKS) for k in range(3)]          # 2,860 / 3,435 / 3,505
TOTAL = sum(YEAR_TOT)                                                  # 9,800
STRAT_TOT = [sum(sum(t[4:7]) for t in TASKS[i * 3:(i + 1) * 3]) for i in range(4)]  # 4,200/3,200/2,000/400
STRAT_YR = [[sum(t[4 + k] for t in TASKS[i * 3:(i + 1) * 3]) for k in range(3)] for i in range(4)]
assert YEAR_TOT == [2860, 3435, 3505] and TOTAL == 9800 and STRAT_TOT == [4200, 3200, 2000, 400]
FUND = [("국비", 6860), ("지방비", 1470), ("민간", 1470)]
assert sum(v for _, v in FUND) == TOTAL
ADOPT_SME = [3.1, 4.0, 5.2, 6.6, 8.1, 9.8]
ADOPT_LG = [14.5, 17.9, 21.6, 25.0, 28.3, 31.2]
TARGET = [9.8, 12.0, 16.0, 23.0, 30.0]          # 2025~2029
TREND = [round(9.8 + 1.34 * k, 1) for k in range(5)]   # 9.8 11.1 12.5 13.8 15.2
POP = 62000
FIRMS = [round(POP * r / 100, -2) for r in (9.8, 16.0, 23.0, 30.0)]   # 6,100 / 9,900 / 14,300 / 18,600

# ════════════════════════════════════════════════════════════════════
# 01 표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_COVER, notes="[레이아웃 01 표지 — 시그니처 '추진 체계 격자'] 전면 네이비 색면 위 우측 4×3 격자가 '4대 전략 × 12대 과제'입니다(행 = 전략, 칸 = 과제 코드·과제명). 블루 칸 1개는 과제 정의서로 상세히 다룬 대표 과제입니다. 칸 경계를 화면 끝까지 연장한 헤어라인(작도선)은 격자와 함께 움직이세요. 전략·과제 수가 바뀌면 TASKS 표와 칸 수만 고칩니다. 좌하단 2×2는 보고 기관·일자·안건 번호·공개 구분입니다.")
fill_tf(s.shapes.title.text_frame, P("중소 제조 AI 전환(AX)\n가속화 3개년 추진계획", S("bold", 40, WHT, spc=-1.2), ls=1.15))
fill_tf(s.placeholders[1].text_frame, P("2027~2029  |  4대 전략 · 12대 과제 · 총사업비 9,800억 원", S("reg", 13.5, N_TXT), ls=1.4))
text(s, ML, 0.62, 7, 0.24, P([("제3차 제조AX전략회의", S("semi", 10, N_TXT)), ("   ·   안건 제1호", S("reg", 10, N_DIM))]),
     wrap=False, check=False)
GC, GG = 1.22, 0.12
GW, GH = 3 * GC + 2 * GG, 4 * GC + 3 * GG
gx0, gy0 = CR - GW, 1.12
line_field(s, gx0, gy0, GC, GG, 4, 3, hx=(gx0 - 1.78, W))
box(s, CR - 1.02, 0.5, 1.02, 0.3, fill=NAVY, line=N_DIM, lw=0.75, paras=P("의결 안건", S("med", 9, WHT), a="c"), inset=0, inset_tb=0)
for i, j, x, y in grid_xy(gx0, gy0, GC, GG):
    code, tname = TASKS[i * 3 + j][0], TASKS[i * 3 + j][1]
    on = code == "2-1"
    if on:
        box(s, x, y, GC, GC, fill=BLUE)
    else:
        ghost(s, x, y, GC, GC, 0.26)
    text(s, x + 0.11, y + 0.06, GC - 0.2, 0.46, P(code, S("light" if on else "thin", 26, WHT if on else N_TXT, spc=-0.6)), wrap=False, check=False)
    text(s, x + 0.12, y + GC - 0.44, GC - 0.2, 0.36, P(tname, S("reg", 8, TINT if on else N_DIM), ls=1.15), anchor="b", check=False)
for i, (sn, sname) in enumerate(STRATS):
    y = gy0 + i * (GC + GG)
    text(s, gx0 - 1.78, y + GC / 2 - 0.22, 1.6, 0.44, [P(f"전략 {sn}", S("semi", 9, N_TXT), a="r", ls=1.2),
                                                       P(sname, S("reg", 9, N_DIM), a="r", ls=1.2)], check=False)
text(s, gx0 - 1.78, gy0 + GH + 0.12, 1.6, 0.2, P("4대 전략 × 12대 과제", S("med", 8.5, N_DIM, spc=0.4), a="r"), wrap=False, check=False)
meta = [("보고 기관", "디지털산업진흥청 제조AX정책국"), ("보고 일자", "2026. 12. 9.(수)"),
        ("안건 번호", "제2026-3-1호"), ("공개 구분", "공개 — 회의 후 배포")]
line(s, ML, 4.42, 6.6, 4.42, N_LINE, 0.75)
for k, (lab, v) in enumerate(meta):
    xx, yy = ML + (k % 2) * 3.05, 4.6 + (k // 2) * 0.72
    text(s, xx, yy, 2.9, 0.2, P(lab, S("med", 9, N_DIM)), wrap=False, check=False)
    text(s, xx, yy + 0.23, 2.95, 0.3, P(v, S("semi", 12, WHT)), check=False)
wordmark(s, None, 6.72, 13, dark=True, u=0.1, xl=ML)
text(s, ML + 2.45, 6.64, 4, 0.2, P("DIGITAL INDUSTRY PROMOTION AGENCY", S("med", 8, N_DIM, spc=1.2)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 02 순서
# ════════════════════════════════════════════════════════════════════
s = body("순서", "순서", "CONTENTS",
         notes="[레이아웃 05 순서] 장 번호(로마숫자)·장 제목·포함 내용·시작 쪽. 제목과 쪽 번호 사이 점선은 공문서 목차의 리더선입니다. 참고·붙임 행은 회색으로 낮추고, 장이 7개를 넘으면 행 높이를 0.62in로 줄이세요.")
rows = CHAPTERS + [("참고", "참고 자료")]
subs = ["대·중소 도입 격차 · 미도입 사유 · 정책 진단", "정책 목표 · 비전 체계도 · 성과지표",
        "과제 정의서 · 지원 절차 · 과제별 소관·예산", "연도별 사업비 · 재원 구성 · 추진 로드맵",
        "거버넌스 · 정량·정성 효과", "일정별 조치 · 협조 요청", "용어 정의 · 수치 산출 근거"]
pages = ["4", "8", "11", "14", "16", "18", "19"]
y0, rh = 1.3, 0.72
line(s, ML, y0, CR, y0, NAVY, 1.5)
for i, ((rn, rt), sb_, pg) in enumerate(zip(rows, subs, pages)):
    y = y0 + i * rh
    last = rn == "참고"
    col = MUT if last else NAVY
    text(s, ML, y + (0.13 if not last else 0.24), 0.62, 0.46, P(LATIN_ROMAN.get(rn, rn), S(ROMAN, 23, BLUE) if not last else S("med", 12, MUT), a="c"),
         wrap=False, check=False)
    tst = S("bold", 17, col, spc=-0.3)
    text(s, cx(1), y + 0.2, span(4), 0.36, P(rt, tst), check=False)
    tw = text_fit_w([P(rt, tst)])
    sst = S("reg", 10.5, MUT)
    text(s, cx(5), y + 0.25, span(5), 0.28, P(sb_, sst), check=False)
    sw2 = text_fit_w([P(sb_, sst)])
    line(s, cx(5) + sw2 + 0.15, y + 0.44, CR - 0.5, y + 0.44, SUB, 1.0, dash="dot")
    text(s, CR - 0.4, y + 0.24, 0.4, 0.3, P(pg, S("semi", 13, col), a="r"), wrap=False, check=False)
    line(s, ML, y + rh, CR, y + rh, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 03 보고 요지
# ════════════════════════════════════════════════════════════════════
s = body("2029년까지 도입률 30%, 3년간 9,800억 원을 투입한다", "요지", "보고 요지",
         src="자료: 디지털산업진흥청, 「2025 제조AX 실태조사」(상시근로자 10인 이상 중소 제조기업 62,000개사), 재정 소요는 2027년 예산안 기준",
         notes="[레이아웃 05 보고 요지] 상단 요약 박스(연한 블루 + 네이비 상하 선 + '요약' 칩)에 결론 2문장. 좌측은 □ ○ - 개조식, 괄호 키워드 (도입)(확산)은 네이비 SemiBold. 우측 수치 열은 덱 전체에서 같은 값이어야 합니다.")
# 요약 박스
by, bh = 1.28, 0.98
box(s, ML, by, CW, bh, fill=TINT)
line(s, ML, by, CR, by, NAVY, 1.5)
line(s, ML, by + bh, CR, by + bh, NAVY, 1.5)
box(s, ML, by - 0.0, 0.62, 0.27, fill=NAVY, paras=P("요약", S("bold", 9.5, WHT), a="c"), inset=0, inset_tb=0)
text(s, ML + 0.85, by + 0.13, CW - 1.1, 0.75, P("중소 제조기업 AI 도입률을 2025년 9.8%에서 2029년 30%로 높인다. 4대 전략 12대 과제에 3년간 9,800억 원을 투입하고, 2027년 제조AX 촉진법(가칭)을 제정해 지원 근거를 하나로 묶는다.",
                                                 S("semi", 13.5, NAVY, spc=-0.2), ls=1.38), anchor="m")
lx, lw_ = ML, span(7) + 0.1
text(s, lx, 2.52, lw_, 4.0, gae([
    (1, "추진 배경"),
    (2, "중소 제조기업 AI 도입률 **9.8%**, 대기업(31.2%)의 3분의 1 수준"),
    (3, "대·중소 격차는 2020년 11.4%p에서 2025년 21.4%p로 확대"),
    (2, "미도입 사유 1·2위는 비용 부담(61.3%)과 전문 인력 부재(54.8%)"),
    (1, "주요 내용"),
    (2, "[[(도입)]] 진단 바우처·정책자금·솔루션 구독으로 초기 비용 경감"),
    (2, "[[(확산)]] 업종별 실증 팩토리 **100곳**, 권역별 AX 혁신센터 5곳"),
    (2, "[[(기반)]] 제조 데이터 공유 플랫폼, 현장 AI 인력 3만 명 양성"),
    (2, "[[(제도)]] 제조AX 촉진법(가칭) 제정, 제조 AI 품질 인증 도입"),
    (1, "향후 계획"),
    (2, "2027년 1월 시행계획 공고, 매년 12월 성과지표 공개"),
], base=11.5, ls=1.36, gap1=13))
rx = cx(8) - 0.1
rw = CR - rx
text(s, rx, 2.52, rw, 0.2, P("숫자로 보는 계획", S("bold", 10, NAVY)), wrap=False, check=False)
line(s, rx, 2.82, CR, 2.82, NAVY, 0.75)
figs = [("30%", "2029년 중소 제조기업 AI 도입률", "2025년 9.8%"),
        ("9,800억 원", "3년 총사업비", "국비 6,860억 원 · 지방비 · 민간"),
        ("100곳", "업종별 AI 실증 팩토리(누적)", "2025년 12곳"),
        ("3.4조 원", "2029년 연간 부가가치 증가", "총사업비의 3.4배")]
for i, (v, k, sub) in enumerate(figs):
    y = 2.9 + i * 0.9
    text(s, rx, y + 0.08, 1.75, 0.55, P(v, S("semi", 21, BLUE if i == 0 else NAVY, spc=-0.5)), anchor="m", check=False)
    text(s, rx + 1.8, y + 0.14, rw - 1.8, 0.26, P(k, S("semi", 10.5, INK)), check=False)
    text(s, rx + 1.8, y + 0.42, rw - 1.8, 0.24, P(sub, S("reg", 9, MUT)), check=False)
    if i < 3:
        line(s, rx, y + 0.86, CR, y + 0.86, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 04 간지 Ⅰ
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_DIV, notes="[레이아웃 03 간지] 좌측 60% 네이비 패널: 세리프 로마숫자 320pt, 장 타일 2×3(현재 장만 블루 채움 — 추진 체계 격자의 변주), 타일 위로 화면 끝까지 오르는 작도선, CHAPTER 표기, 장 제목·결론(플레이스홀더). 우측 흰 면: 이 장의 구성(쪽 번호 + 제목). 다른 장 간지는 로마숫자·블루 타일 위치·CHAPTER n / 6·구성 목록만 바꾸세요.")
fill_tf(s.shapes.title.text_frame, P("추진 배경 및 현황", S("bold", 40, WHT, spc=-1.2)))
fill_tf(s.placeholders[1].text_frame, P("중소 제조기업의 AI 도입률은 대기업의 3분의 1이고, 격차는 5년 새 두 배 가까이 벌어졌다. 비용과 인력이 가장 큰 장벽이다.",
                                        S("reg", 13, N_TXT), ls=1.5))
text(s, 0.36, 0.0, 2.0, 5.0, P("I", S(ROMAN, 320, WHT)), wrap=False, check=False)   # 글리프 윗선 = 타일 윗선(1.35in)
TX0, TY0, TGp, THt = 2.6, 1.35, 0.1, 0.92
TWd = (4.8 - 2 * TGp) / 3
line(s, TX0, 3.62, 8.0, 3.62, N_LINE, 0.5)
text(s, 8.6, 0.62, CR - 8.6, 0.2, P(DOC, S("reg", 8, MUT)), wrap=False, check=False)
line(s, 8.6, 0.9, CR, 0.9, RUL, 0.5)
for k, (rn, rt) in enumerate(CHAPTERS):
    x, y = TX0 + (k % 3) * (TWd + TGp), TY0 + (k // 3) * (THt + TGp)
    on = k == 0
    if on:
        box(s, x, y, TWd, THt, fill=BLUE)
    else:
        ghost(s, x, y, TWd, THt, 0.3)
    text(s, x + 0.13, y + 0.08, 0.9, 0.32, P(LATIN_ROMAN[rn], S(ROMAN, 15, WHT if on else N_TXT)), wrap=False, check=False)
    text(s, x + 0.13, y + THt - 0.44, TWd - 0.22, 0.36, P(rt, S("semi" if on else "reg", 9.5, WHT if on else N_DIM), ls=1.15),
         anchor="b", check=False)
text(s, TX0, 3.86, 4, 0.2, P("CHAPTER 1 / 6", S("med", 8.5, N_DIM, spc=1.6)), wrap=False, check=False)
text(s, 8.6, 4.06, 3.9, 0.22, P("이 장의 구성", S("bold", 10, NAVY)), wrap=False, check=False)
line(s, 8.6, 4.36, CR, 4.36, NAVY, 1.0)
for i, (pg, t) in enumerate([("05", "대·중소 AI 도입률 격차와 2029년 목표 경로"), ("06", "중소 제조기업이 AI를 도입하지 않는 이유"),
                             ("07", "현황·문제점·정책 방향 진단")]):
    y = 4.36 + i * 0.66
    text(s, 8.6, y + 0.12, 0.6, 0.42, P(pg, S("light", 20, BLUE, spc=-0.5)), anchor="m", wrap=False, check=False)
    text(s, 9.3, y + 0.1, CR - 9.3, 0.46, P(t, S("reg", 11.5, INK), ls=1.2), anchor="m")
    line(s, 8.6, y + 0.66, CR, y + 0.66, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 05 라인 차트 — 도입률 격차와 목표 경로
# ════════════════════════════════════════════════════════════════════
s = body("대·중소 AI 도입 격차, 5년 새 1.9배로 벌어졌다", "Ⅰ", "추진 배경 및 현황",
         head="중소 제조기업 AI 도입률은 2025년 9.8%로 대기업(31.2%)의 3분의 1이다. 2020~2025년 추세(연 1.3%p)로는 2029년에도 15% 수준에 머문다.",
         src="주: 상시근로자 10인 이상 제조기업. 생산·품질·설비·물류 중 1개 이상 공정에 AI 솔루션을 6개월 이상 운영한 기업 비율. 2026~2029년은 계획 목표와 추세 연장값\n자료: 디지털산업진흥청, 「제조AX 실태조사」(2020~2025)",
         notes="[레이아웃 02 라인 차트 8 + 해석 4] 네이티브 꺾은선 — 우클릭 > 데이터 편집. 중소 실적 블루 2.5pt, 목표 블루 점선, 대기업 청회색, 현 추세 회색 점선. 계획 기간 음영·격차 브래킷(레드 = 악화)·끝 라벨은 도형이므로 값을 바꾸면 위치를 함께 옮기세요.")
text(s, ML, 2.02, span(8), 0.26, P([("제조기업 규모별 AI 도입률, 2020~2029", S("semi", 12, INK)), ("  (%)", S("reg", 10, MUT))]),
     wrap=False, check=False)
CX, CY, CWd, CHh = ML, 2.36, span(8), 4.12
PL = (0.055, 0.04, 0.80, 0.86)
X0, Y0, W0, H0 = CX + PL[0] * CWd, CY + PL[1] * CHh, PL[2] * CWd, PL[3] * CHh
VMAX = 35
px_ = lambda i: X0 + W0 / 10 * (i + 0.5)
py_ = lambda v: Y0 + H0 * (1 - v / VMAX)
xb = X0 + W0 / 10 * 6 - W0 / 20
box(s, xb, Y0, X0 + W0 - xb, H0, fill=TINT2)
text(s, xb + 0.08, Y0 + 0.05, 2.4, 0.2, P("계획 기간 2026~2029", S("med", 8, BLUE)), wrap=False, check=False)
cats = [str(y) for y in range(2020, 2030)]
cd = CategoryChartData()
cd.categories = cats
nn = [None] * 4
cd.add_series("대기업", ADOPT_LG + nn)
cd.add_series("중소기업(실적)", ADOPT_SME + nn)
cd.add_series("중소기업(목표)", [None] * 5 + TARGET)
cd.add_series("현 추세", [None] * 5 + TREND)
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 9, MUT, plot_layout=PL)
va = ch.value_axis
axis_style(va, MUT, 8.5)
va.maximum_scale, va.minimum_scale, va.major_unit = VMAX, 0, 10
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb(GRID)
va.major_gridlines.format.line.width = Pt(0.5)
axis_style(ch.category_axis, MUT, 9, line=RUL, lw=0.75)
spec = [(SUB, 1.75, None, [5]), (BLUE, 2.5, None, [5]), (BLUE, 2.0, MSO_LINE_DASH_STYLE.DASH, [7, 8, 9]),
        (MUT, 1.25, MSO_LINE_DASH_STYLE.ROUND_DOT, [9])]
for k, (col, w, dash, marks) in enumerate(spec):
    sr = ch.plots[0].series[k]
    sr.smooth = False
    sr.format.line.color.rgb = rgb(col)
    sr.format.line.width = Pt(w)
    if dash:
        sr.format.line.dash_style = dash
    sr.marker.style = XL_MARKER_STYLE.NONE
    for i in marks:
        mp = sr.points[i]
        mp.marker.style = XL_MARKER_STYLE.SQUARE if k == 2 else XL_MARKER_STYLE.CIRCLE
        mp.marker.size = 6
        mp.marker.format.fill.solid()
        mp.marker.format.fill.fore_color.rgb = rgb(WHT if (k == 2 and i < 9) else col)
        mp.marker.format.line.color.rgb = rgb(col)
for vax in ch._chartSpace.iter(qn("c:valAx")):
    cb = vax.find(qn("c:crossBetween"))
    if cb is not None:
        cb.set("val", "between")
chart_fonts(ch)
# 끝 라벨
text(s, px_(5) - 1.6, py_(31.2) - 0.32, 1.5, 0.22, P([("대기업  ", S("semi", 9.5, MUT)), ("31.2", S("bold", 10, MUT))], a="r"), wrap=False, check=False)
text(s, px_(5) + 0.06, py_(9.8) + 0.1, 1.5, 0.22, P([("중소기업  ", S("semi", 9.5, BLUE)), ("9.8", S("bold", 10, BLUE))]), wrap=False, check=False)
text(s, px_(9) + 0.12, py_(30.0) - 0.11, 1.2, 0.22, P([("목표  ", S("semi", 9.5, BLUE)), ("30.0", S("bold", 10, BLUE))]), wrap=False, check=False)
text(s, px_(9) + 0.12, py_(15.2) - 0.11, 1.3, 0.22, P([("현 추세  ", S("semi", 9.5, MUT)), ("15.2", S("bold", 10, MUT))]), wrap=False, check=False)
# 격차 브래킷 (2025, 레드 = 악화)
bx = px_(5) + 0.32
line(s, bx, py_(31.2), bx, py_(9.8), RED, 1.0)
line(s, bx - 0.06, py_(31.2), bx, py_(31.2), RED, 1.0)
line(s, bx - 0.06, py_(9.8), bx, py_(9.8), RED, 1.0)
text(s, bx + 0.1, py_(25.5) - 0.2, 1.9, 0.42, [P("격차 21.4%p", S("bold", 10.5, RED)), P("2020년 11.4%p의 1.9배", S("reg", 8.5, MUT))], check=False)
# 2020 격차
line(s, px_(0) + 0.0, py_(14.5) + 0.07, px_(0) + 0.0, py_(3.1) - 0.07, SUB, 0.75, dash="dash")
text(s, px_(0) + 0.08, py_(8.8) - 0.1, 0.8, 0.2, P("11.4%p", S("semi", 8.5, MUT)), wrap=False, check=False)
rx, rw = cx(8) + 0.2, CR - cx(8) - 0.2
text(s, rx, 2.02, rw, 4.4, gae([
    (1, "격차 확대"),
    (2, "연평균 상승폭 대기업 **3.3%p**, 중소 1.3%p"),
    (2, "격차 11.4%p → 21.4%p, 5년 새 1.9배"),
    (1, "목표 경로"),
    (2, "2029년 30% 달성에는 연 **5.1%p** 상승 필요"),
    (3, "현 추세의 3.8배 속도"),
    (2, "2027년 16%를 거쳐 2028년부터 매년 7%p씩 상승"),
    (4, "목표 미달 시 2028년 시행계획에서 지원 규모 재조정"),
], base=11, ls=1.36, gap1=16))

# ════════════════════════════════════════════════════════════════════
# 06 가로 막대 — 미도입 사유
# ════════════════════════════════════════════════════════════════════
s = body("미도입 사유 1·2위는 비용과 인력, 절반 넘게 꼽았다", "Ⅰ", "추진 배경 및 현황",
         head="AI를 도입하지 않은 중소 제조기업의 61.3%가 초기 비용을, 54.8%가 전문 인력 부재를 이유로 들었다. 여섯 가지 사유마다 대응 전략을 짝지었다.",
         src="주: AI 미도입 중소 제조기업(n=1,200), 복수 응답. 표본오차 ±2.8%p(95% 신뢰수준)\n자료: 디지털산업진흥청, 「2025 제조AX 실태조사」",
         notes="[레이아웃 02 가로 막대 + 대응 전략 열] 네이티브 가로 막대(내림차순, 위가 1위). 응답률 50% 이상 2개만 블루, 나머지 청회색. 오른쪽 '전략' 칩은 막대 중심에 맞춘 도형이라 항목 수가 바뀌면 bar_geom 좌표로 다시 맞추세요.")
text(s, ML, 2.02, span(7), 0.26, P([("AI 미도입 사유", S("semi", 12, INK)), ("  (복수 응답, %)", S("reg", 10, MUT))]), wrap=False, check=False)
box(s, ML + text_fit_w([P([("AI 미도입 사유", S("semi", 12, INK)), ("  (복수 응답, %)", S("reg", 10, MUT))])]) + 0.2, 2.05, 0.78, 0.22, line=NAVY, lw=0.75, paras=P("n=1,200", S("med", 8, NAVY), a="c"), inset=0, inset_tb=0)
reasons = [("초기 도입 비용 부담", 61.3, "1"), ("전문 인력 부재", 54.8, "3"), ("적용 분야·효과 불확실", 47.2, "2"),
           ("데이터 미축적·미표준화", 38.5, "3"), ("적합한 솔루션 부족", 29.7, "1"), ("보안·기술 유출 우려", 18.4, "4")]
cd = CategoryChartData()
cd.categories = [r[0] for r in reasons]
cd.add_series("응답 비율", [r[1] for r in reasons])
CX, CY, CWd, CHh = ML, 2.42, span(7), 3.95
PL = (0.33, 0.02, 0.55, 0.96)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 10, INK, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = 75, 0
axis_style(ch.category_axis, INK, 10.5, line=RUL, lw=0.75)
ch.category_axis.reverse_order = True
pl = ch.plots[0]
pl.gap_width = 70
ser = pl.series[0]
fill_of(ser.format, SUB)
for i in (0, 1):
    fill_of(ser.points[i].format, BLUE)
dl = ser.data_labels
dl.show_value = True
dl.number_format, dl.number_format_is_linked = '0.0', False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size, dl.font.color.rgb, dl.font.bold = Pt(10), rgb(INK), True
for i in (0, 1):
    d1 = ser.points[i].data_label
    d1.font.size, d1.font.bold, d1.font.color.rgb = Pt(10.5), True, rgb(BLUE)
    d1.position = XL_LABEL_POSITION.OUTSIDE_END
chart_fonts(ch)
cc, bh_, vx, _ = bar_geom(CX, CY, CWd, CHh, PL, 6, 70, 75, horizontal=True)
mx = cx(7) - 0.05
text(s, mx, 2.06, 0.9, 0.2, P("대응 전략", S("semi", 8.5, MUT), a="c"), wrap=False, check=False)
line(s, mx - 0.02, 2.36, mx + 0.92, 2.36, RUL, 0.5)
for i, (nm, v, st_) in enumerate(reasons):
    yc = cc(i)
    hot = i < 2
    box(s, mx + 0.11, yc - 0.13, 0.68, 0.26, fill=BLUE if hot else TINT,
        paras=P(f"전략 {st_}", S("semi", 9, WHT if hot else BLUE), a="c"), inset=0, inset_tb=0, check=False)
rx, rw = cx(8) + 0.35, CR - cx(8) - 0.35
text(s, rx, 2.02, rw, 2.9, gae([
    (1, "비용·인력이 1차 장벽"),
    (2, "상위 2개 사유 모두 응답률 50% 이상"),
    (3, "매출 100억 원 미만 기업은 비용 응답 68.9%"),
    (1, "‘효과 불확실’은 실증으로"),
    (2, "같은 업종 사례를 본 기업의 도입 의향 **2.3배**"),
    (3, "실증 팩토리 100곳으로 업종 공백 해소(전략 2)"),
    (1, "데이터·보안은 기반과 제도로"),
    (2, "데이터 미표준화 38.5% → 공유 플랫폼(전략 3)"),
    (2, "보안 우려 18.4% → 품질 인증(전략 4)"),
], base=11, ls=1.34, gap1=13))
# 우측 하단: 규모별 도입률 미니 막대(여백 해소 — 개조식 □ 제목 + 두 막대 + ※)
by_, bh_ = 4.98, 1.44
box(s, rx, by_, rw, bh_, fill=TINT2)
line(s, rx, by_, CR, by_, NAVY, 1.0)
text(s, rx + 0.14, by_ + 0.12, rw - 0.28, 0.3, gae([(1, "작은 기업일수록 도입이 늦다")], base=11), check=False)
bx0, bmx = rx + 0.95, rw - 0.95 - 0.62
for k, (lab, v, col) in enumerate((("10~49인", 6.9, BLUE), ("50~299인", 18.6, SUB))):
    yy = by_ + 0.5 + k * 0.3
    text(s, rx + 0.14, yy, 0.8, 0.22, P(lab, S("med", 9, INK)), wrap=False, check=False)
    box(s, bx0, yy + 0.04, bmx * v / 20, 0.15, fill=col)
    text(s, bx0 + bmx * v / 20 + 0.06, yy, 0.6, 0.22, P(f"{v}%", S("bold", 9.5, BLUE if k == 0 else INK)), wrap=False, check=False)
text(s, rx + 0.14, by_ + 1.12, rw - 0.28, 0.24, gae([(4, "10~49인 기업이 모집단의 75%")], base=10.5), check=False)

# ════════════════════════════════════════════════════════════════════
# 07 진단표 — 현황·문제점·정책 방향
# ════════════════════════════════════════════════════════════════════
s = body("네 갈래 병목을 4대 전략으로 하나씩 푼다", "Ⅰ", "추진 배경 및 현황",
         src="주: 도입비는 2023~2025년 스마트공장 AI 고도화 사업 112건 평균, 영업이익은 10인 이상 중소 제조기업 평균(2024년)\n자료: 디지털산업진흥청, 「2025 제조AX 실태조사」, 사업 관리 시스템",
         notes="[레이아웃 05 진단표] 네이티브 표 — 구분 · 현황 · 문제점 · 정책 방향 · 대응 전략. 셀 안은 ○ 개조식 2줄 이내. 머리 행의 ▶ 표시는 표 위 도형으로 논리 흐름(현황→문제점→정책 방향)을 보여 줍니다. 문제점 머리의 레드 사각은 '위험' 의미색이므로 다른 곳에 쓰지 마세요.")
cols = [1.45, 3.25, 3.25, 2.93, 1.053]
rows_h = [0.46] + [1.08] * 4
tb = Table(s, ML, 1.3, cols, rows_h)
tbl_head(tb, 0, ["구분", "현황", "문제점", "정책 방향", "대응 전략"], ["c", "l", "l", "l", "c"], st=S("bold", 10.5, NAVY))
for c in (1, 2, 3):
    tb.cell(0, c, P(["현황", "문제점", "정책 방향"][c - 1], S("bold", 10.5, RED if c == 2 else NAVY)), ml=0.36)
diag = [
    ("도입 비용", ["AI 도입비 1곳당 평균 1.9억 원", "중소 제조 평균 영업이익(8.7억 원)의 22%"],
     ["초기 비용이 미도입 사유 1위(61.3%)", "성과 확인 전 투자 결정 부담"],
     ["진단은 무상, 구축비는 이차보전·보증", "구독형 솔루션으로 비용 분산"], "1"),
    ("실증·확산", ["AI 실증 팩토리 12곳, 수도권 7곳 집중", "뿌리·식품 업종 실증 0곳"],
     ["업종·지역별 성공 사례 부족", "‘효과 불확실’ 응답 47.2%"],
     ["업종별 실증 팩토리 누적 100곳", "권역별 AX 혁신센터 5곳"], "2"),
    ("데이터·인력", ["공개 제조 데이터셋 140종", "현장 AI 인력 양성 연 4,200명"],
     ["데이터 미표준화(38.5%)", "전문 인력 부재(54.8%)"],
     ["데이터 공유 플랫폼 1,000종", "현장 AI 인력 3만 명 양성"], "3"),
    ("제도", ["지원 근거가 개별 사업 지침 7종에 분산", "성과 지표·공개 의무 없음"],
     ["사업 간 중복·단절, 환류 부재", "보안·품질 기준 부재(우려 18.4%)"],
     ["제조AX 촉진법(가칭) 제정", "제조 AI 품질 인증·성과 공개"], "4"),
]
cst = S("reg", 10.5, INK)
for r, (k, a, b, c, st_) in enumerate(diag, 1):
    tb.cell(r, 0, P(k, S("bold", 12, NAVY), a="c"))
    tb.fill(r, 0, TINT2)
    for ci, items in ((1, a), (2, b), (3, c)):
        tb.cell(r, ci, gae([(2, t) for t in items], base=10.5, ls=1.3, gap2=4), ml=0.14, mr=0.1)
    tb.cell(r, 4, P("", cst))
    tb.hline(r, RUL, 0.5)
for c in range(1, 4):
    for r in range(1, 5):
        tb.border(r, c, "L", RUL, 0.5)
tb.hline(4, NAVY, 1.0)
tb.finalize()
# 머리 행 흐름 화살(▶)과 문제점 레드 표시
hx = ML + cols[0] + cols[1]
for k in (1, 2):
    xx = ML + sum(cols[:k + 1])
    box(s, xx - 0.07, 1.3 + 0.23 - 0.07, 0.14, 0.14, fill=BLUE, shape="tri", rot=90)
for r, d in enumerate(diag, 1):
    x, y, w, h = tb.cell_xy(r, 4)
    box(s, x + (w - 0.7) / 2, y + (h - 0.3) / 2, 0.7, 0.3, fill=BLUE,
        paras=P(f"전략 {d[4]}", S("semi", 9.5, WHT), a="c"), inset=0, inset_tb=0, check=False)
text(s, ML, 6.2, CW, 0.26, P([("※ ", S("reg", 9.5, MUT)), ("응답률 50%를 넘는 비용·인력 문제를 먼저 푼다. 전략 1·3에 3년 사업비의 63%(6,200억 원)를 배정했다.", S("reg", 9.5, MUT))]),
     check=False)

# ════════════════════════════════════════════════════════════════════
# 08 정책 목표 — 한 문장 + 큰 숫자 (임팩트)
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[레이아웃 04 전면 네이비 — 쇼피스] 정책 목표 한 문장과 핵심 수치 1개만 둡니다. 큰 숫자는 Pretendard Thin 250pt, 옆 9pt 캡션으로 스케일 대비를 만듭니다. 우측 10칸은 추진 체계 격자의 변주로 '열 곳 중 세 곳'을 칸 수로 보여 줍니다(목표 칸만 블루). 하단 경로선의 정사각 마커는 연도별 목표값이며 최종 목표만 블루로 채웁니다.")
text(s, ML, 0.5, 8, 0.24, P([("Ⅱ  비전 및 추진 전략", S("semi", 10, N_TXT)), ("   ·   정책 목표", S("reg", 10, N_DIM))]), wrap=False, check=False)
text(s, ML - 0.16, 0.62, 7.4, 3.7, P("30%", S("thin", 250, WHT, spc=-8)), wrap=False, check=False)
text(s, 7.0, 1.06, 0.9, 0.5, [P("2029", S("semi", 9, WHT), ls=1.2), P("목표", S("reg", 9, N_DIM), ls=1.2)], check=False)
QX0, QY0, QC, QG = 8.05, 1.1, 0.82, 0.1
QW = 5 * QC + 4 * QG
text(s, QX0, QY0 - 0.02, QW, 0.2, P("TEN FIRMS, THREE ON AI", S("med", 8, N_DIM, spc=1.6)), wrap=False, check=False)
for k in range(10):
    x, y = QX0 + (k % 5) * (QC + QG), QY0 + 0.32 + (k // 5) * (QC + QG)
    if k < 3:
        box(s, x, y, QC, QC, fill=BLUE)
    else:
        ghost(s, x, y, QC, QC, 0.3)
    text(s, x + 0.08, y + 0.05, 0.4, 0.2, P(f"{k + 1:02d}", S("med", 7.5, WHT if k < 3 else N_DIM)), wrap=False, check=False)
qy1 = QY0 + 0.32 + 2 * QC + QG
line(s, QX0, qy1 + 0.2, QX0 + QW, qy1 + 0.2, N_LINE, 0.75)
text(s, QX0, qy1 + 0.32, QW, 0.6, [
    P("상시근로자 10인 이상 중소 제조기업 62,000개사 가운데", S("reg", 11, N_TXT), ls=1.45),
    P("18,600개사가 생산 공정에 AI를 쓰는 상태", S("semi", 11, WHT), ls=1.45)], check=False)
text(s, ML, 4.3, 11, 1.3, P("2029년까지 중소 제조기업 열 곳 중 세 곳이\nAI로 일하게 한다", S("semi", 30, WHT, spc=-0.8), ls=1.22))
ly = 6.3
line(s, ML, ly, ML + 8.0, ly, N_LINE, 1.0)
steps = [(2025, "9.8%", "현재"), (2027, "16.0%", ""), (2028, "23.0%", ""), (2029, "30.0%", "목표")]
for yr, v, tag_ in steps:
    x = ML + (yr - 2025) / 4 * 8.0
    fin = yr == 2029
    box(s, x - 0.07, ly - 0.07, 0.14, 0.14, fill=BLUE if fin else NAVY, line=BLUE if fin else N_DIM, lw=1.0)
    al = "l" if yr == 2025 else ("r" if fin else "c")
    tx = x - (0 if al == "l" else (1.4 if al == "r" else 0.7))
    text(s, tx, ly - 0.42, 1.4, 0.22, P(f"{yr}" + (f"  {tag_}" if tag_ else ""), S("med", 9, N_DIM), a=al), wrap=False, check=False)
    text(s, tx, ly + 0.15, 1.4, 0.36, P(v, S("semi", 17, WHT if not fin else WHT, spc=-0.3), a=al), wrap=False, check=False)
text(s, cx(9), ly - 0.42, span(3), 0.22, P("AI 도입 기업 수", S("med", 9, N_DIM), a="r"), wrap=False, check=False)
text(s, cx(8), ly + 0.13, span(4), 0.4, P([("6,100", S("semi", 17, N_TXT)), ("  →  ", S("reg", 14, N_DIM)), ("18,600개사", S("semi", 17, WHT))], a="r"),
     wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 09 비전 체계도 (비전 → 목표 → 전략 → 과제 → 기반)
# ════════════════════════════════════════════════════════════════════
s = body("4대 전략 12대 과제로 3대 목표를 달성한다", "Ⅱ", "비전 및 추진 전략",
         src="주: 목표 기준값은 2025년 실태조사. 노동생산성 증가율은 도입 전후 1년 비교(표본 600개사)\n자료: 디지털산업진흥청",
         notes="[레이아웃 05 비전 체계도] 비전(네이비 띠) → 목표(한 테두리 안 3칸) → 추진 전략(블루) → 중점 과제(코드+과제명) → 추진 기반. 모든 블록은 도형이므로 전략 수가 바뀌면 열 폭 = (콘텐츠 폭 − 간격)/전략 수로 다시 나누세요. 과제 코드는 과제표·예산표·로드맵과 같아야 합니다.")
LW = 1.12
X0 = ML + LW + 0.16
WW = CR - X0
tiers = [("비전", 1.24, 0.6), ("목표", 2.06, 0.84), ("추진 전략", 3.12, 0.64), ("중점 과제", 3.76, 1.98), ("추진 기반", 5.92, 0.54)]
for lab, ty, th in tiers:
    box(s, ML, ty, LW, th, fill=TINT, paras=P(lab, S("bold", 11.5, NAVY), a="c"), inset=0.02, inset_tb=0)
box(s, X0, 1.24, WW, 0.6, fill=NAVY, paras=P("AI로 다시 뛰는 중소 제조, 생산성 선도 국가", S("bold", 17, WHT, spc=-0.3), a="c"))
for ty in (1.89, 2.95):
    box(s, X0 + WW / 2 - 0.13, ty, 0.26, 0.12, fill=NAVY, shape="tri", rot=180)
# 목표 3칸 — 하나의 테두리
gy, gh = 2.06, 0.84
box(s, X0, gy, WW, gh, fill=WHT, line=NAVY, lw=1.0)
goals = [("30%", "중소 제조기업 AI 도입률", "2025년 9.8%"), ("3만 명", "현장 AI 인력 양성(누적)", "2025년 연 4,200명"),
         ("+15%", "도입기업 노동생산성", "2025년 +8.4%")]
gw = WW / 3
for i, (v, k, b0) in enumerate(goals):
    gx = X0 + i * gw
    if i:
        line(s, gx, gy + 0.14, gx, gy + gh - 0.14, RUL, 0.75)
    text(s, gx + 0.3, gy, 1.35, gh, P(v, S("bold", 23, BLUE, spc=-0.5)), anchor="m", check=False)
    text(s, gx + 1.7, gy + 0.17, gw - 1.8, 0.28, P(k, S("semi", 11.5, INK)), check=False)
    text(s, gx + 1.7, gy + 0.46, gw - 1.8, 0.24, P(b0, S("reg", 9.5, MUT)), check=False)
# 전략 + 과제
sg = 0.14
sw = (WW - 3 * sg) / 4
for i, (sn, sname) in enumerate(STRATS):
    sx = X0 + i * (sw + sg)
    box(s, sx, 3.12, sw, 0.64, fill=BLUE, anchor="m", inset=0.16, paras=[
        P(f"전략 {sn}", S("med", 9, TINT), ls=1.1), P(sname, S("bold", 14, WHT, spc=-0.3), ls=1.15)])
    box(s, sx, 3.76, sw, 1.98, fill=WHT, line=RUL, lw=0.75)
    for j in range(3):
        code, tname = TASKS[i * 3 + j][0], TASKS[i * 3 + j][1]
        ry = 3.76 + j * 0.66
        if j:
            line(s, sx + 0.14, ry, sx + sw - 0.14, ry, RUL, 0.5)
        if code == "2-1":   # 대표 과제 = 시그니처 격자의 블루 칸
            box(s, sx + 0.05, ry + 0.05, sw - 0.1, 0.56, fill=TINT)
        text(s, sx + 0.14, ry, 0.42, 0.66, P(code, S("bold", 10, BLUE)), anchor="m", check=False)
        text(s, sx + 0.58, ry + 0.06, sw - 0.68, 0.54, P(tname, S("med", 11, INK), ls=1.2), anchor="m")
box(s, X0, 5.92, WW, 0.54, fill=TINT2, line=RUL, lw=0.75, paras=P([
    ("제조AX 촉진법(가칭) 제정", S("semi", 11.5, NAVY)), ("    ·    ", S("reg", 11.5, SUB)),
    ("범부처 제조AX 추진단", S("semi", 11.5, NAVY)), ("    ·    ", S("reg", 11.5, SUB)),
    ("3년 총사업비 9,800억 원(국비 6,860억 원)", S("semi", 11.5, NAVY))], a="c"))

# ════════════════════════════════════════════════════════════════════
# 10 성과지표 표
# ════════════════════════════════════════════════════════════════════
s = body("6대 성과지표로 목표 달성을 매년 점검한다", "Ⅱ", "비전 및 추진 전략",
         head="핵심 지표인 AI 도입률은 2027년 16.0%를 거쳐 매년 7%p씩 높여 2029년 30.0%에 이른다. 지표는 매년 12월 공개한다.",
         src="주: 도입 기업 수 = 모집단 62,000개사 × 도입률(백 단위 반올림). 인력 양성은 2027년부터 누적, 2025년은 연간 실적\n자료: 디지털산업진흥청, 「제조AX 실태조사」, 사업 관리 시스템",
         notes="[레이아웃 02 성과지표 표] 네이티브 표. 최종 목표 열(2029)만 연한 블루 음영, 증감은 시그널 그린 ▲(긍정)으로만 표시합니다. 목표값을 바꾸면 비전 체계도·기대효과 표의 같은 값도 함께 고치세요.")
cols = [1.0, 2.95, 1.2, 1.05, 1.05, 1.2, 1.3]
cols.append(CW - sum(cols))
rows_h = [0.5] + [0.6] * 6
tb = Table(s, ML, 2.04, cols, rows_h)
tbl_head(tb, 0, ["구분", "성과지표", "기준(2025)", "2027", "2028", "2029 목표", "증감", "산출 방식"],
         ["c", "l", "r", "r", "r", "r", "r", "l"])
kpis = [("핵심", "중소 제조기업 AI 도입률", "9.8%", "16.0%", "23.0%", "30.0%", "20.2%p", "실태조사, 10인 이상 62,000개사"),
        ("핵심", "AI 도입 중소 제조기업 수", "6,100개사", "9,900", "14,300", "18,600", "12,500", "모집단 × 도입률"),
        ("전략 2", "업종별 AI 실증 팩토리(누적)", "12곳", "40", "75", "100", "88", "지정 고시 기준"),
        ("전략 3", "현장 AI 인력 양성(누적)", "연 4,200명", "8,000", "18,000", "30,000", "신규", "수료자 기준"),
        ("전략 3", "제조 데이터셋 공개(누적)", "140종", "400", "700", "1,000", "860", "플랫폼 등록 기준"),
        ("성과", "도입기업 노동생산성 증가율", "+8.4%", "+10.0%", "+12.5%", "+15.0%", "6.6%p", "도입 전후 1년, 표본 600개사")]
for r, row in enumerate(kpis, 1):
    core = row[0] == "핵심"
    tb.cell(r, 0, P(row[0], S("semi", 9.5, BLUE if core else MUT), a="c"))
    tb.cell(r, 1, P(row[1], S("semi" if core else "reg", 11, INK)), ml=0.1)
    tb.cell(r, 2, P(row[2], S("reg", 10.5, MUT), a="r"))
    tb.cell(r, 3, P(row[3], S("reg", 10.5, INK), a="r"))
    tb.cell(r, 4, P(row[4], S("reg", 10.5, INK), a="r"))
    tb.cell(r, 5, P(row[5], S("bold", 12, NAVY), a="r"), mr=0.12)
    tb.fill(r, 5, TINT)
    if row[6] == "신규":
        tb.cell(r, 6, P("신규", S("semi", 10, GREEN), a="r"), mr=0.12)
    else:
        tb.cell(r, 6, P([("▲ ", S("reg", 8, GREEN)), (row[6], S("semi", 10.5, GREEN))], a="r"), mr=0.12)
    tb.cell(r, 7, P(row[7], S("reg", 9, MUT)), ml=0.18)
    tb.hline(r, RUL, 0.5)
tb.fill(0, 5, BLUE)
tb.cell(0, 5, P("2029 목표", S("bold", 9.5, WHT), a="r"), mr=0.12)
tb.cell(0, 6, P("증감", S("semi", 9.5, NAVY), a="r"), mr=0.12)
tb.cell(0, 7, P("산출 방식", S("semi", 9.5, NAVY)), ml=0.18)
tb.hline(6, NAVY, 1.0)
tb.finalize()
text(s, ML, 6.24, CW, 0.26, P([("※ ", S("reg", 9.5, MUT)), ("2년 연속 목표에 못 미친 과제는 다음 연도 시행계획에서 사업 구조를 다시 설계한다.", S("reg", 9.5, MUT))]), check=False)

# ════════════════════════════════════════════════════════════════════
# 11 과제 정의서
# ════════════════════════════════════════════════════════════════════
s = body("실증 팩토리 100곳을 2029년까지 업종별로 짓는다", "Ⅲ", "세부 추진 과제  ·  과제 2-1",
         src="주: 2025년 실증 팩토리 12곳은 시범사업 지정분. 1곳당 지원 한도는 국비·지방비 합계 기준\n자료: 디지털산업진흥청 제조AX실증과",
         notes="[레이아웃 05 과제 정의서] 과제 1개를 한 장에 — 좌측 개조식(현황 및 문제점 · 추진 내용 · 추진 일정), 우측 과제 개요 표(소관·협조·기간·사업비·지표·근거)와 누적 목표 막대. 다른 과제는 이 장을 복제해 코드·표 값만 바꾸고, 사업비는 과제별 예산표와 맞추세요.")
text(s, ML, 1.22, 1.0, 0.36, P("과제 2-1", S("bold", 13, BLUE)), anchor="m", check=False)
text(s, ML + 1.05, 1.18, 6.5, 0.44, P("업종별 AI 실증 팩토리 구축", S("bold", 19, NAVY, spc=-0.5)), anchor="m", check=False)
PX = cx(8) - 0.05
box(s, PX, BAR_H + 0.035, W - PX, 6.9 - BAR_H - 0.035, fill=NAVY)
line(s, ML, 1.72, PX - 0.3, 1.72, NAVY, 1.5)
text(s, ML, 1.92, span(8) - 0.1, 4.6, gae([
    (1, "현황 및 문제점"),
    (2, "실증 팩토리 12곳 중 7곳이 수도권, 뿌리·식품 업종은 1곳도 없음"),
    (2, "같은 업종 사례를 본 기업의 도입 의향은 그렇지 않은 기업의 **2.3배**"),
    (1, "추진 내용"),
    (2, "[[(지정)]] 업종·권역별 공모로 2029년까지 누적 **100곳** 지정"),
    (3, "2027년 28곳 → 2028년 35곳 → 2029년 25곳 신규 지정"),
    (2, "[[(운영)]] 팩토리당 3년간 공개 실증 라인 운영, 연 20회 이상 현장 공개"),
    (3, "방문 기업은 진단 바우처(과제 1-1)와 자동 연계"),
    (2, "[[(지원)]] 1곳당 최대 20억 원 — 국비 70% · 지방비 15% · 기업 15%"),
    (1, "추진 일정"),
    (2, "2027. 3. 1차 공모 → 2027. 5. 지정(28곳) → 2027. 12. 첫 현장 공개"),
    (1, "기대 효과"),
    (2, "2029년 현장 방문 기업 연 6,000개사(100곳 × 연 60개사)"),
    (2, "비수도권 실증 팩토리 비중 42% → 60%"),
], base=11, ls=1.3, gap1=11))
rx = PX + 0.28
rw = CR - rx
# 위치 표시: 4×3 추진 체계 격자 축소판 — 2-1 칸만 블루
mc, mg = 0.105, 0.03
for i, j, x, y in grid_xy(rx, 1.18, mc, mg):
    if (i, j) == (1, 0):
        box(s, x, y, mc, mc, fill=BLUE)
    else:
        ghost(s, x, y, mc, mc, 0.55)
text(s, rx + 0.5, 1.17, rw - 0.5, 0.5, [P([("전략 2  ", S("semi", 9.5, BLUE_L)), ("실증·확산 거점", S("semi", 9.5, WHT))], ls=1.2),
                                        P("4대 전략 · 12대 과제 중 과제 2-1", S("reg", 8.5, N_DIM), ls=1.3)], check=False)
text(s, rx, 1.92, rw, 0.22, P("과제 개요", S("bold", 10.5, WHT)), wrap=False, check=False)
kv = [("소관", "제조AX실증과"), ("협조", "광역지자체, 업종별 협회"), ("기간", "2027~2029 (3년)"),
      ("총사업비", "1,600억 원"), ("연도별", "2027년 500 · 2028년 600 · 2029년 500"),
      ("성과지표", "실증 팩토리 누적 100곳"), ("근거", "제조AX 촉진법(가칭) 제12조")]
tb = Table(s, rx, 2.22, [0.8, rw - 0.8], [0.37] * len(kv))
for r, (k, v) in enumerate(kv):
    tb.cell(r, 0, P(k, S("semi", 9.5, N_DIM)), ml=0.02)
    hot = k == "총사업비"
    tb.cell(r, 1, P(v, S("bold" if hot else "reg", 10.5 if hot else 9.5, BLUE_L if hot else WHT)), ml=0.08)
    tb.hline(r, N_LINE, 0.5)
tb.hline(0, N_TXT, 1.25, side="T")
tb.hline(len(kv) - 1, N_TXT, 0.75)
tb.finalize()
text(s, rx, 5.0, rw, 0.22, P("누적 지정 목표", S("bold", 10.5, WHT)), wrap=False, check=False)
line(s, rx, 5.28, CR, 5.28, N_LINE, 0.5)
bars = [("2025", 12), ("2027", 40), ("2028", 75), ("2029", 100)]
bmax = rw - 1.15
for i, (yr, v) in enumerate(bars):
    yy = 5.4 + i * 0.29
    fin = yr == "2029"
    text(s, rx, yy, 0.5, 0.22, P(yr, S("med", 9, N_DIM)), wrap=False, check=False)
    box(s, rx + 0.5, yy + 0.04, bmax * v / 100, 0.15, fill=BLUE_L if fin else N_LINE)
    text(s, rx + 0.56 + bmax * v / 100, yy, 0.6, 0.22, P(f"{v}곳", S("bold" if fin else "med", 9, WHT if fin else N_TXT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 12 지원 절차 — 스윔레인
# ════════════════════════════════════════════════════════════════════
s = body("신청부터 구축 완료까지 최장 10개월, 한 창구로 처리한다", "Ⅲ", "세부 추진 과제  ·  지원 절차",
         src="주: 진단 바우처 1회 최대 2천만 원(과제 1-1). 구축비는 AX 정책자금(과제 1-2)과 연계하며 기업 자부담 15%\n자료: 디지털산업진흥청, 「2027년 제조AX 지원사업 통합공고(안)」",
         notes="[레이아웃 05 스윔레인 절차] 행 = 수행 주체, 열 = 단계(소요 기간). 의사결정 노드 1개만 연한 블루 + 블루 테두리. 실선 화살 = 업무 흐름, 점선 = 협업·점검. 커넥터는 직선 도형 묶음이라 노드를 옮기면 꺾이는 지점(단계 경계)도 함께 옮기세요.")
LANES = ["중소 제조기업", "AI 공급기업", "지역 AX혁신센터", "디지털산업진흥청"]
STAGES = [("신청·접수", "2주"), ("현장 진단", "4주"), ("공급기업 매칭", "2주"), ("구축·실증", "최장 8개월"), ("성과 관리", "사후 12개월")]
SW_ = [1.75, 2.05, 1.9, 2.55]
SW_.append(CR - (ML + 1.55) - sum(SW_))
LX = ML + 1.55
sx = [LX + sum(SW_[:i]) for i in range(5)]
HY, HH = 1.22, 0.62
LY0 = HY + HH
LH = (6.18 - LY0) / 4
line(s, ML, HY, CR, HY, NAVY, 1.5)
for i, (nm, du) in enumerate(STAGES):
    text(s, sx[i] + 0.14, HY + 0.1, SW_[i] - 0.2, 0.26, P(nm, S("bold", 11, NAVY)), check=False)
    text(s, sx[i] + 0.14, HY + 0.36, SW_[i] - 0.2, 0.2, P(du, S("reg", 9, MUT)), check=False)
    if i:
        box(s, sx[i] - 0.05, HY + 0.24, 0.1, 0.13, fill=BLUE, shape="tri", rot=90)
text(s, ML + 0.1, HY + 0.22, 1.4, 0.22, P("수행 주체", S("semi", 9, MUT)), check=False)
line(s, ML, LY0, CR, LY0, NAVY, 0.75)
for li, nm in enumerate(LANES):
    ly_ = LY0 + li * LH
    box(s, ML, ly_ + 0.02, 1.42, LH - 0.04, fill=TINT2, paras=P(nm, S("bold", 10.5, NAVY), a="c", ls=1.2), inset=0.06, inset_tb=0)
    line(s, ML, ly_ + LH, CR, ly_ + LH, RUL, 0.5)
for i in range(1, 5):
    line(s, sx[i], LY0, sx[i], LY0 + 4 * LH, GRID, 0.5, dash="dash")
NB_H = 0.56


def node(stage, lane, label, sub=None, hot=False, wfrac=0.8):
    w = SW_[stage] * wfrac
    x = sx[stage] + (SW_[stage] - w) / 2
    y = LY0 + lane * LH + (LH - NB_H) / 2
    paras = [P(label, S("semi" if hot else "med", 10, NAVY if hot else INK), a="c", ls=1.15)]
    if sub:
        paras.append(P(sub, S("reg", 8.5, BLUE if hot else MUT), a="c", ls=1.1))
    box(s, x, y, w, NB_H, fill=TINT if hot else WHT, line=BLUE if hot else RUL, lw=1.25 if hot else 0.75,
        paras=paras, inset=0.05, inset_tb=0.02)
    return {"l": x, "r": x + w, "t": y, "b": y + NB_H, "cx": x + w / 2, "cy": y + NB_H / 2}


n1 = node(0, 0, "온라인 신청", "통합 창구")
n2 = node(0, 2, "접수·서류 검토", "5일 이내")
n3 = node(1, 2, "현장 진단", "AI 성숙도 5단계")
n4 = node(1, 3, "진단 바우처 발급", "최대 2천만 원")
n5 = node(2, 1, "구축 제안서 제출", "복수 공급기업")
n6 = node(2, 3, "매칭 심의·확정", "외부위원 5인", hot=True)
n7 = node(3, 1, "솔루션 구축·실증", "공정 1개 이상", wfrac=0.72)
n8 = node(3, 0, "현장 적용", "자부담 15%", wfrac=0.72)
n9 = node(3, 2, "중간 점검", "착수 3개월 차", wfrac=0.72)
n10 = node(4, 3, "성과 측정·공개", "매년 12월")
n11 = node(4, 0, "생산성 변화 보고", "도입 1년 후")
arrow_line(s, [(n1["cx"], n1["b"]), (n2["cx"], n2["t"])])
arrow_line(s, [(n2["r"], n2["cy"]), (n3["l"], n3["cy"])])
arrow_line(s, [(n3["cx"], n3["b"]), (n4["cx"], n4["t"])])
xm = sx[2] + 0.12
arrow_line(s, [(n4["r"], n4["cy"]), (xm, n4["cy"]), (xm, n5["cy"]), (n5["l"], n5["cy"])])
arrow_line(s, [(n5["cx"], n5["b"]), (n6["cx"], n6["t"])])
xm = sx[3] + 0.12
arrow_line(s, [(n6["r"], n6["cy"]), (xm, n6["cy"]), (xm, n7["cy"]), (n7["l"], n7["cy"])])
line(s, n7["cx"], n7["t"], n8["cx"], n8["b"], MUT, 0.75, dash="dash")
line(s, n7["cx"], n7["b"], n9["cx"], n9["t"], MUT, 0.75, dash="dash")
xm = sx[4] + 0.12
arrow_line(s, [(n7["r"], n7["cy"]), (xm, n7["cy"]), (xm, n10["cy"]), (n10["l"], n10["cy"])])
arrow_line(s, [(n11["cx"], n11["b"]), (n10["cx"], n10["t"])], dash="dash", color=MUT, w=0.75)
# 하단 기간 브래킷
by_ = 6.3
for x1, x2, lab, col in ((sx[0] + 0.08, sx[4] - 0.08, "신청 → 구축 완료  최장 10개월", NAVY), (sx[4] + 0.08, CR - 0.04, "사후 관리 12개월", MUT)):
    line(s, x1, by_, x2, by_, col, 0.75)
    line(s, x1, by_ - 0.06, x1, by_, col, 0.75)
    line(s, x2, by_ - 0.06, x2, by_, col, 0.75)
    st = S("semi", 9, col)
    w = text_fit_w([P(lab, st)]) + 0.16
    box(s, (x1 + x2) / 2 - w / 2, by_ - 0.1, w, 0.2, fill=WHT, paras=P(lab, st, a="c"), inset=0.02, inset_tb=0, check=False)

# ════════════════════════════════════════════════════════════════════
# 13 과제별 소관·예산 표
# ════════════════════════════════════════════════════════════════════
s = body("12대 과제의 소관과 3년 사업비 9,800억 원을 확정했다", "Ⅲ", "세부 추진 과제  ·  소관·예산",
         src="주: 총사업비(국비·지방비·민간 합계) 기준, 2028~2029년은 중기재정계획 반영 전 계획값. 비중은 반올림으로 합계가 100%와 다를 수 있음\n자료: 디지털산업진흥청 기획조정관",
         notes="[레이아웃 05 과제별 소관·예산 표] 네이티브 표, 전략 열은 세로 병합(전략명 + 소계). 가장 큰 과제 1개만 블루 굵게. 금액을 바꾸면 합계 행·전략 소계·예산 차트(14쪽)·과제 정의서를 함께 고치세요.")
text(s, CR - 2, 1.08, 2, 0.2, P("(단위: 억 원)", S("reg", 8.5, MUT), a="r"), wrap=False, check=False)
cols = [1.5, 3.05, 1.45, 1.55, 0.9, 0.9, 0.9, 0.98]
cols.append(CW - sum(cols))
rows_h = [0.4] + [0.335] * 12 + [0.4]
tb = Table(s, ML, 1.3, cols, rows_h)
tbl_head(tb, 0, ["추진 전략", "과제", "주관", "협조", "2027", "2028", "2029", "합계", "비중"],
         ["l", "l", "l", "l", "r", "r", "r", "r", "r"])
for i, (sn, sname) in enumerate(STRATS):
    r0 = 1 + i * 3
    tb.tbl.cell(r0, 0).merge(tb.tbl.cell(r0 + 2, 0))
    tb.cell(r0, 0, [P(f"전략 {sn}", S("semi", 9, BLUE)), P(sname, S("bold", 10.5, NAVY), ls=1.15),
                    P(f"소계 {N0(STRAT_TOT[i])}", S("med", 9, MUT), sb=2)], anchor="m", ml=0.1, check=False)
    tb.fill(r0, 0, TINT2)
mx_task = max(TASKS, key=lambda t: sum(t[4:7]))
for r, t in enumerate(TASKS, 1):
    tot = sum(t[4:7])
    hot = t is mx_task
    tb.cell(r, 1, P([(t[0] + "  ", S("semi", 9, BLUE)), (t[1], S("reg", 10, INK))]), ml=0.12)
    tb.cell(r, 2, P(t[2], S("reg", 9.5, INK)))
    tb.cell(r, 3, P(t[3], S("reg", 9.5, MUT)))
    for k in range(3):
        tb.cell(r, 4 + k, P(N0(t[4 + k]), S("reg", 10, INK), a="r"))
    tb.cell(r, 7, P(N0(tot), S("bold" if hot else "semi", 10, BLUE if hot else INK), a="r"))
    tb.cell(r, 8, P(f"{tot / TOTAL * 100:.1f}%", S("bold" if hot else "reg", 9.5, BLUE if hot else MUT), a="r"), mr=0.1)
    if r % 3 == 0 and r < 12:
        tb.hline(r, NAVY, 0.5, cols=range(0, 9))
    else:
        tb.hline(r, RUL, 0.5, cols=range(1, 9))
tr = 13
tb.cell(tr, 0, P("합계", S("bold", 10.5, NAVY)), ml=0.1)
tb.cell(tr, 1, P("4대 전략 12대 과제", S("med", 9.5, MUT)), ml=0.12)
tb.cell(tr, 2, P("", T_SRC))
tb.cell(tr, 3, P("", T_SRC))
for k in range(3):
    tb.cell(tr, 4 + k, P(N0(YEAR_TOT[k]), S("bold", 10.5, NAVY), a="r"))
tb.cell(tr, 7, P(N0(TOTAL), S("bold", 11, NAVY), a="r"))
tb.cell(tr, 8, P("100.0%", S("semi", 9.5, NAVY), a="r"), mr=0.1)
for c in range(9):
    tb.fill(tr, c, TINT)
tb.hline(tr, NAVY, 0.75, side="T")
tb.hline(tr, NAVY, 1.5)
tb.finalize()
# 회계연도 구분 — 합계 열 왼쪽 세로선
x7 = ML + sum(cols[:7])
line(s, x7, 1.3, x7, 1.3 + sum(rows_h), RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 14 사업비 — 누적 막대 + 도넛
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[레이아웃 04 전면 네이비 — 쇼피스 + 누적 막대 + 도넛] 총사업비를 Thin 175pt로 크게 두고, 오른쪽 네이티브 누적 막대(전략 4계열), 왼쪽 아래 네이티브 도넛(재원)을 둡니다. 네이비 위에서는 명도 단계를 뒤집어 전략 1이 가장 밝습니다(#C9DBF2 → #76A3DE → 블루 → #34557F). 막대 위 합계·2029 막대 옆 직접 라벨·도넛 가운데 값은 도형이라 데이터가 바뀌면 함께 고칩니다.")
box(s, ML, 0.5, 0.36, 0.36, fill=BLUE, paras=P("Ⅳ", S("bold", 13, WHT), a="c"), inset=0, inset_tb=0, check=False)
text(s, ML + 0.5, 0.58, 6, 0.22, P([("재원 및 추진 일정", S("semi", 10, N_TXT)), ("   ·   사업비", S("reg", 10, N_DIM))]), wrap=False, check=False)
wordmark(s, CR, 0.68, 10, dark=True)
text(s, ML, 1.02, 10.5, 0.5, P("3년 총사업비 9,800억 원, 43%를 도입 장벽 해소에 쓴다", S("bold", 22, WHT, spc=-0.5)), wrap=False, check=False)
line(s, ML, 1.7, CR, 1.7, N_LINE, 0.75)
text(s, ML, 1.95, 6, 0.22, P([("3년 총사업비", S("semi", 10, N_TXT)), ("   2027~2029", S("reg", 9, N_DIM))]), wrap=False, check=False)
text(s, ML - 0.14, 1.68, 6.9, 2.7, P([("9,800", S("thin", 175, WHT, spc=-7)), ("억 원", S("semi", 26, N_TXT, spc=-0.5))]), wrap=False, check=False)
# 재원 도넛
text(s, ML, 4.76, 6, 0.22, P([("재원 구성", S("semi", 10, N_TXT)), ("   3년 합계", S("reg", 9, N_DIM))]), wrap=False, check=False)
line(s, ML, 5.04, 6.85, 5.04, N_LINE, 0.75)
cd = CategoryChartData()
cd.categories = [f[0] for f in FUND]
cd.add_series("재원", [f[1] for f in FUND])
DD = 1.62
DX, DY = ML - 0.05, 5.13
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, E(DX), E(DY), E(DD), E(DD), cd)
ch = gf.chart
chart_base(ch, 9, N_TXT, plot_layout=(0.02, 0.02, 0.96, 0.96))
FC = [WHT, BLUE_L, N_LINE]
for i in range(3):
    fill_of(ch.plots[0].series[0].points[i].format, FC[i], line=NAVY, lw=1.5)
for e in ch._chartSpace.iter(qn("c:holeSize")):
    e.set("val", "64")
for e in ch._chartSpace.iter(qn("c:varyColors")):
    e.set("val", "1")
chart_fonts(ch)
text(s, DX, DY + DD / 2 - 0.27, DD, 0.54, [P("70%", S("semi", 15, WHT, spc=-0.3), a="c", ls=1.0),
                                          P("국비", S("reg", 8.5, N_DIM), a="c")], check=False)
fx0 = ML + 1.95
for i, (nm, v) in enumerate(FUND):
    y = 5.27 + i * 0.44
    box(s, fx0, y + 0.08, 0.13, 0.13, fill=FC[i], line=N_DIM if i == 2 else None, lw=0.5)
    text(s, fx0 + 0.24, y + 0.02, 1.0, 0.26, P(nm, S("semi", 10.5, WHT)), check=False)
    text(s, fx0 + 1.1, y + 0.02, 1.6, 0.26, P(f"{N0(v)}억 원", S("reg", 10.5, N_TXT), a="r"), check=False)
    text(s, 6.85 - 0.7, y + 0.02, 0.7, 0.26, P(f"{v / TOTAL * 100:.0f}%", S("bold", 10.5, WHT if i == 0 else N_DIM), a="r"), check=False)
    line(s, fx0, y + 0.38, 6.85, y + 0.38, N_LINE, 0.5)
# 누적 막대 (히어로)
line(s, 7.2, 1.95, 7.2, 6.55, N_LINE, 0.5)
text(s, 7.45, 1.95, 5, 0.22, P([("연도별·전략별 사업비", S("semi", 10, N_TXT)), ("   억 원", S("reg", 9, N_DIM))]), wrap=False, check=False)
SCOL = [BLUE_XL, BLUE_L, BLUE, N_LINE]
cd = CategoryChartData()
cd.categories = YRS
for i, (sn, sname) in enumerate(STRATS):
    cd.add_series(f"전략 {sn} {sname}", STRAT_YR[i])
CX, CY, CWd, CHh = 7.4, 2.3, 3.1, 4.3
PL = (0.02, 0.1, 0.96, 0.82)
VM = 3800
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, E(CX), E(CY), E(CWd), E(CHh), cd)
ch = gf.chart
chart_base(ch, 9, N_TXT, plot_layout=PL)
axis_style(ch.value_axis, visible=False)
ch.value_axis.maximum_scale, ch.value_axis.minimum_scale = VM, 0
axis_style(ch.category_axis, N_TXT, 10.5, line=N_LINE, lw=0.75)
pl = ch.plots[0]
pl.gap_width, pl.overlap = 62, 100
for i in range(4):
    sr = pl.series[i]
    fill_of(sr.format, SCOL[i], line=NAVY, lw=0.75)
    if i < 3:
        dl = sr.data_labels
        dl.show_value = True
        dl.number_format, dl.number_format_is_linked = '#,##0', False
        dl.position = XL_LABEL_POSITION.CENTER
        dl.font.size, dl.font.color.rgb = Pt(9.5), rgb(NAVY if i < 2 else WHT)
        dl.font.bold = i == 0
chart_fonts(ch)
cc, bw_, vy, _ = bar_geom(CX, CY, CWd, CHh, PL, 3, 62, VM)
for k in range(3):
    text(s, cc(k) - 0.7, vy(YEAR_TOT[k]) - 0.32, 1.4, 0.26, P(N0(YEAR_TOT[k]), S("bold", 12, WHT), a="c"), wrap=False, check=False)
lxx = cc(2) + bw_ / 2 + 0.14
acc = 0
for i, (sn, sname) in enumerate(STRATS):
    v = STRAT_YR[i][2]
    mid = vy(acc + v / 2)
    acc += v
    ty_ = mid - 0.19 if i < 3 else vy(acc) - 0.42
    line(s, cc(2) + bw_ / 2 + 0.02, mid, lxx - 0.02, ty_ + 0.19, N_LINE, 0.5)
    hot = i == 0
    text(s, lxx, ty_, CR - lxx, 0.4, [P([(f"전략 {sn}  ", S("semi", 9, BLUE_XL if hot else N_DIM)), (sname, S("bold" if hot else "semi", 9.5, WHT))]),
                                     P(f"3년 {N0(STRAT_TOT[i])}억 원 · {STRAT_TOT[i] / TOTAL * 100:.1f}%", S("semi" if hot else "reg", 8.5, BLUE_XL if hot else N_DIM))], check=False)
source(s, "주: 총사업비 기준, 민간은 실증 팩토리·솔루션 구독 기업 자부담과 공급망 선도기업 매칭\n자료: 디지털산업진흥청 기획조정관, 2027년 예산안 및 중기 사업계획", y=6.82, w=CW, dark=True)

# ════════════════════════════════════════════════════════════════════
# 15 추진 일정 로드맵
# ════════════════════════════════════════════════════════════════════
s = body("2027년 기반 구축, 2028년 확산, 2029년 자립 단계로 간다", "Ⅳ", "재원 및 추진 일정",
         src="※ 촉진법 국회 의결이 2028년으로 늦어지면 품질 인증(과제 4-2) 개시는 6개월 순연된다.\n자료: 디지털산업진흥청 기획조정관, 「제조AX 3개년 추진 일정(안)」",
         notes="[레이아웃 05 추진 일정 로드맵] 단계 띠(옅은 블루→블루→네이비 = 성숙도) + 분기 12칸. 막대: 블루 = 핵심 경로, 청회색 = 상시 운영. 마름모: 네이비 = 마일스톤, 레드 = 일정 리스크. 연말 점선은 성과 공개 게이트. 모두 도형이므로 분기 폭(Q) 기준으로 위치를 다시 계산합니다.")
SLW, TLW = 1.3, 2.05
TX0 = ML + SLW + TLW
Q = (CR - TX0) / 12
qx = lambda q: TX0 + q * Q
PH_Y, PH_H = 1.22, 0.42
phases = [("2027", "1단계 · 기반 구축", TINT, NAVY), ("2028", "2단계 · 확산", BLUE, WHT), ("2029", "3단계 · 자립", NAVY, WHT)]
for k, (yr, nm, f, tc) in enumerate(phases):
    box(s, qx(4 * k) + (0.02 if k else 0), PH_Y, 4 * Q - 0.02, PH_H, fill=f,
        paras=P([(yr + "   ", S("bold", 11, tc)), (nm, S("med", 10, tc))], a="l"), inset=0.14, inset_tb=0)
text(s, ML, PH_Y + 0.1, SLW, 0.24, P("추진 전략", S("semi", 9, MUT)), check=False)
text(s, ML + SLW, PH_Y + 0.1, TLW, 0.24, P("핵심 과제", S("semi", 9, MUT)), check=False)
for q in range(12):
    text(s, qx(q), PH_Y + PH_H + 0.05, Q, 0.22, P(f"{q % 4 + 1}Q", S("reg", 8.5, MUT), a="c"), wrap=False, check=False)
RY0, RH = 2.0, 0.5
NR = 8
line(s, ML, RY0, CR, RY0, NAVY, 0.75)
for q in range(1, 12):
    line(s, qx(q), RY0, qx(q), RY0 + NR * RH, RUL if q % 4 == 0 else GRID, 0.75 if q % 4 == 0 else 0.5)
rlabels = [("AI 도입 진단 바우처", "1-1"), ("AX 정책자금·보증", "1-2"), ("업종별 AI 실증 팩토리", "2-1"), ("권역별 AX 혁신센터", "2-2"),
           ("제조 데이터 공유 플랫폼", "3-1"), ("현장 AI 인력 양성", "3-2"), ("제조AX 촉진법(가칭)", "4-1"), ("제조 AI 품질 인증", "4-2")]
for i, (sn, sname) in enumerate(STRATS):
    y = RY0 + i * 2 * RH
    text(s, ML, y + 0.12, SLW - 0.1, 0.76, [P(f"전략 {sn}", S("semi", 8.5, BLUE)), P(sname, S("bold", 10, NAVY), ls=1.15)], check=False)
    line(s, ML, y + 2 * RH, CR, y + 2 * RH, NAVY if i == 3 else RUL, 0.75 if i == 3 else 0.75)
for r, (nm, code) in enumerate(rlabels):
    y = RY0 + r * RH
    text(s, ML + SLW, y + 0.14, TLW - 0.05, 0.24, P([(code + "  ", S("semi", 8.5, BLUE)), (nm, S("reg", 10, INK))]), check=False)
    if r % 2 == 0:
        line(s, ML + SLW, y + RH, CR, y + RH, GRID, 0.5)
BH = 0.13


def gbar(r, q0, q1, col, lab=None, lab_col=None, at="above-l"):
    y = RY0 + r * RH + 0.29
    x0, x1 = qx(q0) + 0.04, qx(q1 + 1) - 0.04
    box(s, x0, y, x1 - x0, BH, fill=col)
    if lab:
        st = S("med", 8, lab_col or MUT)
        if at == "above-l":
            text(s, x0, y - 0.21, x1 - x0 + 1.0, 0.19, P(lab, st), wrap=False, check=False)
        elif at == "r":
            text(s, x0, y - 0.21, x1 - x0, 0.19, P(lab, st, a="r"), wrap=False, check=False)
        else:
            text(s, x0, y - 0.21, x1 - x0, 0.19, P(lab, st, a="c"), wrap=False, check=False)


def ms(r, q, col, lab=None, side="r", frac=0.5):
    y = RY0 + r * RH + 0.29 + BH / 2
    x = qx(q) + Q * frac
    diamond(s, x, y, 0.19, col, WHT)
    if lab:
        st = S("semi", 8, RED if col == RED else NAVY)
        w = text_fit_w([P(lab, st)]) + 0.05
        if side == "r":
            text(s, x + 0.12, y - 0.31, w, 0.19, P(lab, st), wrap=False, check=False)
        else:
            text(s, x - 0.12 - w, y - 0.31, w, 0.19, P(lab, st, a="r"), wrap=False, check=False)


# 막대 먼저, 마일스톤(마름모)은 나중에 — 마름모가 막대 위에 오게
gbar(0, 0, 11, SUB, "상시 접수 · 3년 5,500개사 진단(연 1,800개사 내외)")
gbar(1, 1, 11, SUB, "이차보전·보증  2027년 600억 원 → 2029년 800억 원")
gbar(2, 1, 3, BLUE, "신규 28곳", BLUE, at="c")
gbar(2, 4, 7, BLUE, "신규 35곳", BLUE, at="c")
gbar(2, 8, 11, BLUE, "신규 25곳 · 누적 100곳", BLUE, at="c")
gbar(3, 0, 2, SUB)
gbar(3, 3, 7, SUB)
gbar(4, 0, 3, BLUE, "구축", BLUE)
gbar(4, 4, 11, SUB, "운영 · 데이터셋 누적 1,000종", at="r")
gbar(5, 0, 11, SUB)
gbar(6, 0, 3, NAVY)
gbar(6, 4, 5, SUB)
gbar(7, 3, 5, SUB, "인증 기준 마련")
gbar(7, 6, 11, SUB)
ms(2, 1, NAVY, "1차 지정(5월)", side="l", frac=0.15)
ms(3, 2, NAVY, "2곳 개소(9월)", side="l", frac=0.66)
ms(3, 7, NAVY, "5곳 완성", side="l", frac=0.85)
ms(4, 3, NAVY, "베타 개통(12월)", side="l", frac=0.85)
ms(4, 5, NAVY, "정식 개통", side="l", frac=0.5)
for q, lab in ((3, "8,000명"), (7, "18,000명"), (11, "30,000명")):
    y = RY0 + 5 * RH + 0.29
    box(s, qx(q + 1) - 0.06, y - 0.03, 0.02, BH + 0.06, fill=NAVY)
    text(s, qx(q + 1) - 1.0, y - 0.22, 0.92, 0.19, P(lab, S("semi", 8, NAVY), a="r"), wrap=False, check=False)
ms(6, 0, NAVY, None, frac=0.15)
text(s, qx(0) + 0.06, RY0 + 6 * RH + 0.06, 1.4, 0.19, P("국회 제출(3월)", S("semi", 8, NAVY)), wrap=False, check=False)
ms(6, 3, RED, "국회 의결 목표(12월)", side="l", frac=0.85)
ms(6, 5, NAVY, "시행(6월)", side="r", frac=0.9)
ms(7, 6, NAVY, "인증 개시", side="r", frac=0.3)
# 성과 공개 게이트
for g in (4, 8, 12):
    xg = qx(g) - (0.0 if g < 12 else 0.02)
    line(s, xg, RY0 - 0.02, xg, RY0 + NR * RH + 0.1, NAVY, 0.75, dash="dash")
    st = S("semi", 8, WHT)
    box(s, xg - 0.62, RY0 + NR * RH + 0.1, 0.62, 0.22, fill=NAVY, paras=P("성과 공개", st, a="c"), inset=0, inset_tb=0, check=False)
lx_ = ML
lx_ = legend_sq(s, lx_, RY0 + NR * RH + 0.12, [("핵심 경로", BLUE, None), ("상시 운영", SUB, None)])
diamond(s, lx_ + 0.06, RY0 + NR * RH + 0.215, 0.15, NAVY)
text(s, lx_ + 0.2, RY0 + NR * RH + 0.12, 0.8, 0.19, P("마일스톤", S("reg", 8.5, MUT)), wrap=False, check=False)
diamond(s, lx_ + 1.06, RY0 + NR * RH + 0.215, 0.15, RED)
text(s, lx_ + 1.2, RY0 + NR * RH + 0.12, 1.0, 0.19, P("일정 리스크", S("reg", 8.5, MUT)), wrap=False, check=False)

# ════════════════════════════════════════════════════════════════════
# 16 추진 체계 (거버넌스)
# ════════════════════════════════════════════════════════════════════
s = body("민관 공동 전략회의가 결정하고, 진흥청 추진단이 집행한다", "Ⅴ", "추진 체계 및 기대 효과",
         src="주: 추진단은 2027년 1월 한시 조직(3년)으로 설치, 과제별 PM은 과장급\n자료: 디지털산업진흥청, 「제조AX 추진단 설치·운영 규정(안)」",
         notes="[레이아웃 05 거버넌스 조직도] 의결(네이비 채움) → 총괄(블루 채움) → 팀(흰 바탕+네이비 테두리) → 집행 기관(연한 블루 띠). 실선 = 지휘, 점선 = 협의·자문. 팀 이름 아래 전략·과제·예산은 과제표와 같은 값입니다.")
OX0, OX1 = ML, cx(8) - 0.2
OW = OX1 - OX0
xc = OX0 + OW / 2
top = (xc - 1.55, 1.3, 3.1, 0.74)
box(s, *top, fill=NAVY, paras=[P("제조AX 전략회의", S("bold", 13.5, WHT), a="c"), P("민관 공동위원장 · 반기 1회 · 의결", S("reg", 9, N_TXT), a="c", sb=1)])
sn_w = 1.95
box(s, OX0, 1.37, sn_w, 0.6, fill=WHT, line=NAVY, lw=0.75, paras=[P("관계부처 협의회", S("semi", 10.5, NAVY), a="c"), P("분기 1회 · 재원 협의", S("reg", 8.5, MUT), a="c")])
box(s, OX1 - sn_w, 1.37, sn_w, 0.6, fill=WHT, line=NAVY, lw=0.75, paras=[P("민간 자문단", S("semi", 10.5, NAVY), a="c"), P("30인 · 업종·기술 자문", S("reg", 8.5, MUT), a="c")])
line(s, OX0 + sn_w, 1.67, top[0], 1.67, MUT, 0.75, dash="dash")
line(s, top[0] + top[2], 1.67, OX1 - sn_w, 1.67, MUT, 0.75, dash="dash")
line(s, xc, 2.04, xc, 2.4, BLUE, 1.25)
box(s, xc - 2.0, 2.4, 4.0, 0.74, fill=BLUE, paras=[P("디지털산업진흥청 제조AX 추진단", S("bold", 13.5, WHT), a="c"),
                                                    P("총괄·사무국 · 단장 차장 · 과제 PM 12명", S("reg", 9, TINT), a="c", sb=1)])
TG = 0.14
TW = (OW - 3 * TG) / 4
teams = [("도입지원팀", "1"), ("실증확산팀", "2"), ("기반조성팀", "3"), ("제도성과팀", "4")]
bus_y = 3.42
line(s, xc, 3.14, xc, bus_y, BLUE, 1.25)
tcx = [OX0 + i * (TW + TG) + TW / 2 for i in range(4)]
line(s, tcx[0], bus_y, tcx[3], bus_y, BLUE, 1.25)
for i, (tn, sn) in enumerate(teams):
    tx = OX0 + i * (TW + TG)
    line(s, tcx[i], bus_y, tcx[i], 3.62, BLUE, 1.25)
    box(s, tx, 3.62, TW, 1.02, fill=WHT, line=NAVY, lw=0.75, anchor="m", inset=0.06, paras=[
        P(tn, S("bold", 11.5, NAVY), a="c"),
        P(f"전략 {sn} · 과제 {sn}-1~{sn}-3", S("reg", 8.5, MUT), a="c", sb=2),
        P(f"{N0(STRAT_TOT[i])}억 원", S("semi", 10, BLUE), a="c", sb=2)])
    line(s, tcx[i], 4.64, tcx[i], 4.86, MUT, 0.75)
line(s, tcx[0], 4.86, tcx[3], 4.86, MUT, 0.75)
line(s, xc, 4.86, xc, 5.06, MUT, 0.75)
EY, EH = 5.06, 1.3
box(s, OX0, EY, OW, EH, fill=TINT2, line=RUL, lw=0.75)
text(s, OX0 + 0.16, EY + 0.1, 3, 0.22, P("집행·협업 기관", S("bold", 10, NAVY)), check=False)
execs = [("지역 AX혁신센터", "5곳 · 접수·진단 전담"), ("광역지자체", "17곳 · 지방비 1,470억 원"),
         ("정책금융기관", "이차보전·보증 집행"), ("시험인증기관", "AI 품질 인증 시험")]
ew = OW / 4
for i, (en, ed) in enumerate(execs):
    ex = OX0 + i * ew
    if i:
        line(s, ex, EY + 0.48, ex, EY + EH - 0.14, RUL, 0.75)
    text(s, ex + 0.16, EY + 0.48, ew - 0.24, 0.26, P(en, S("semi", 10.5, INK)), check=False)
    text(s, ex + 0.16, EY + 0.76, ew - 0.24, 0.4, P(ed, S("reg", 9, MUT), ls=1.25))
rx, rw = cx(8) + 0.2, CR - cx(8) - 0.2
text(s, rx, 1.3, rw, 0.22, P("운영 원칙", S("bold", 11, NAVY)), check=False)
line(s, rx, 1.6, CR, 1.6, NAVY, 0.75)
text(s, rx, 1.74, rw, 3.36, gae([
    (1, "결정"),
    (2, "전략회의가 연도별 시행계획과 예산 조정을 의결"),
    (1, "집행"),
    (2, "추진단이 과제별 PM 12명을 두고 월 1회 점검"),
    (1, "현장"),
    (2, "혁신센터 5곳이 기업 접수·진단을 전담"),
    (3, "신청 기업은 창구 한 곳만 상대"),
    (1, "환류"),
    (2, "매년 12월 성과지표 공개"),
    (2, "2년 연속 미달 과제는 **사업 구조 재설계**"),
], base=11, ls=1.34, gap1=12))
# 우측 하단: 과제 PM 배치 — 추진 체계 격자(4팀 × 3과제) 변주, 대표 과제 2-1만 블루
gy_ = 4.98
text(s, rx, gy_, rw, 0.24, P([("과제 PM 배치", S("bold", 11, NAVY)), ("   4개 팀 × 3개 과제 = 12명", S("reg", 9, MUT))]), check=False)
line(s, rx, gy_ + 0.31, CR, gy_ + 0.31, NAVY, 0.75)
pg_ = 0.08
pw_ = (rw - 3 * pg_) / 4
for i, (tn, sn) in enumerate(teams):
    x = rx + i * (pw_ + pg_)
    text(s, x, gy_ + 0.38, pw_, 0.2, P(tn[:-1], S("semi", 8.5, NAVY), a="c"), wrap=False, check=False)
    for j in range(3):
        code = f"{sn}-{j + 1}"
        on = code == "2-1"
        box(s, x, gy_ + 0.63 + j * 0.29, pw_, 0.25, fill=BLUE if on else TINT,
            paras=P(code, S("semi" if on else "med", 9, WHT if on else NAVY), a="c"), inset=0, inset_tb=0, check=False)

# ════════════════════════════════════════════════════════════════════
# 17 기대 효과
# ════════════════════════════════════════════════════════════════════
s = body("2029년 부가가치 3.4조 원, 사업비의 3.4배를 만든다", "Ⅴ", "추진 체계 및 기대 효과",
         head="AI를 새로 도입하는 12,500개사가 기업당 연 2.7억 원의 부가가치를 더하면 2029년 한 해에만 3.4조 원이 늘어난다.",
         src="주: 기업당 부가가치 증가 2.7억 원은 2023~2025년 AI 도입 중소 제조기업 패널(600개사)의 도입 전후 1년 비교 중앙값. 2029년 연간 효과\n자료: 디지털산업진흥청, 「제조AX 실태조사」 패널 분석",
         notes="[레이아웃 02 기대 효과 — 쇼피스] 왼쪽 네이비 패널에 큰 숫자 1개(Thin 185pt)와 그 산식을 한 줄로 보여 주고, 투입 대비 효과는 두 막대(사업비 청회색 / 효과 그린)로 비교합니다. 우측 표의 증감은 시그널 그린 ▲만 씁니다. 산식의 곱이 큰 숫자와 맞아야 합니다.")
lw_ = span(5)
# 좌측 네이비 쇼피스 패널 — Thin 185pt '3.4'와 9pt 라벨의 스케일 대비
box(s, 0, 1.98, cx(5) + 0.1, 4.5, fill=NAVY)
text(s, ML - 0.12, 1.6, lw_ + 0.2, 2.6, P([("3.4", S("thin", 172, WHT, spc=-6)), (" 조 원", S("semi", 28, N_TXT, spc=-0.5))]), wrap=False, check=False)
text(s, 3.95, 2.26, 1.75, 0.5, [P("2029년 연간", S("semi", 9, N_TXT), ls=1.25), P("부가가치 증가", S("reg", 9, N_DIM), ls=1.25)], check=False)
fy = 4.34
fx = ML
items = [("12,500개사", "신규 AI 도입 기업", 1.42), ("×", None, 0.28), ("2.7억 원", "기업당 부가가치 증가", 1.25), ("=", None, 0.28), ("3조 3,750억 원", "연간 증가분", 1.6)]
for v, k, w in items:
    if k is None:
        text(s, fx, fy, w, 0.44, P(v, S("light", 18, N_DIM), a="c"), anchor="m", check=False)
    else:
        last = v.startswith("3조")
        box(s, fx, fy, w, 0.44, fill=BLUE if last else None, line=BLUE if last else N_DIM, lw=0.75,
            paras=P(v, S("bold", 12, WHT), a="c"), inset=0.02, inset_tb=0)
        text(s, fx, fy + 0.5, w, 0.2, P(k, S("reg", 8.5, N_DIM), a="c"), check=False)
    fx += w
bmax = 4.83
for i, (lab, v, col) in enumerate((("3년 총사업비", 9800, SUB), ("2029년 부가가치 증가", 33750, GREEN))):
    y = 5.3 + i * 0.48
    text(s, ML, y, 3.2, 0.2, P([(lab + "  ", S("med", 9, N_TXT)), (f"{N0(v)}억 원", S("semi", 9, col if i else SUB))]), wrap=False, check=False)
    box(s, ML, y + 0.23, bmax * v / 33750, 0.17, fill=col)
text(s, ML + bmax * 9800 / 33750 + 0.12, 5.3 + 0.16, 1.5, 0.3, P("3.4배 ▲", S("bold", 13, GREEN)), wrap=False, check=False)
rx = cx(5) + 0.35
rw = CR - rx
text(s, rx, 2.04, rw, 0.22, P("정량 효과", S("bold", 10.5, NAVY)), check=False)
cols = [2.45, 1.25, 1.42]
cols.append(rw - sum(cols))
tb = Table(s, rx, 2.34, cols, [0.42] + [0.5] * 5)
tbl_head(tb, 0, ["지표", "2025", "2029", "변화"], ["l", "r", "r", "r"])
eff = [("중소 제조기업 AI 도입률", "9.8%", "30.0%", "20.2%p"), ("AI 도입 중소 제조기업", "6,100개사", "18,600개사", "12,500개사"),
       ("도입기업 노동생산성 증가율", "+8.4%", "+15.0%", "6.6%p"), ("현장 AI 인력(누적)", "—", "30,000명", "신규"),
       ("비수도권 실증 팩토리 비중", "42%", "60%", "18%p")]
for r, (k, a, b, d) in enumerate(eff, 1):
    tb.cell(r, 0, P(k, S("reg", 10.5, INK)), ml=0.08)
    tb.cell(r, 1, P(a, S("reg", 10.5, MUT), a="r"))
    tb.cell(r, 2, P(b, S("bold", 11.5, NAVY), a="r"))
    if d == "신규":
        tb.cell(r, 3, P(d, S("semi", 10, GREEN), a="r"), mr=0.08)
    else:
        tb.cell(r, 3, P([("▲ ", S("reg", 8, GREEN)), (d, S("semi", 10.5, GREEN))], a="r"), mr=0.08)
    tb.hline(r, RUL, 0.5)
tb.hline(5, NAVY, 1.0)
tb.finalize()
text(s, rx, 5.48, rw, 0.95, gae([
    (2, "[[(지역)]] 권역 혁신센터 5곳으로 비수도권 기업의 진단 대기 4주 이내"),
    (2, "[[(공급망)]] 선도기업 협력사 동반 전환으로 납품 품질 데이터 표준화"),
], base=10.5, ls=1.3, gap2=5))

# ════════════════════════════════════════════════════════════════════
# 18 향후 계획 + 협조 요청
# ════════════════════════════════════════════════════════════════════
s = body("2027년 1월 시행계획 공고로 첫 사업을 연다", "Ⅵ", "향후 계획",
         head="계획 확정 후 1분기에 시행계획 공고와 법안 제출을 마치고, 5월 실증 팩토리 1차 지정으로 현장 사업을 시작한다.",
         src="주: 일정은 계획 기준이며 국회·예산 일정에 따라 조정될 수 있음\n자료: 디지털산업진흥청 기획조정관",
         notes="[레이아웃 02 향후 계획 + 협조 요청] 좌측 네이티브 표(일정·조치 사항·소관·비고), 이번 안건 행만 연한 블루. 우측 협조 요청은 요청 대상(블루 라벨)과 요청 내용 — 금액·시한을 반드시 적습니다. 카드로 만들지 말고 헤어라인으로 구분하세요.")
cols = [1.0, 3.95, 1.85]
cols.append(span(8) - sum(cols))
tb = Table(s, ML, 2.04, cols, [0.4] + [0.6] * 6)
tbl_head(tb, 0, ["일정", "조치 사항", "소관", "비고"], ["l", "l", "l", "l"])
plan = [("2026. 12.", "추진계획 확정·발표", "기획조정관", "본 안건"),
        ("2027. 1.", "2027년 시행계획 공고, 진단 바우처 접수 개시", "AX진단지원과", "2,860억 원"),
        ("2027. 3.", "제조AX 촉진법(가칭) 정부안 국회 제출, 실증 팩토리 1차 공모", "법무혁신담당관\n제조AX실증과", ""),
        ("2027. 5.", "실증 팩토리 1차 지정(28곳)", "제조AX실증과", ""),
        ("2027. 9.", "권역 AX 혁신센터 2곳 개소", "지역혁신과", "5곳 중 2곳"),
        ("2027. 12.", "첫 성과지표 공개, 제조 데이터 플랫폼 베타 개통", "기획조정관\n데이터정책과", "")]
for r, (d, a, o, n) in enumerate(plan, 1):
    now = r == 1
    tb.cell(r, 0, P(d, S("semi", 10.5, BLUE if now else NAVY)), ml=0.08)
    tb.cell(r, 1, P(a, S("semi" if now else "reg", 10.5, INK), ls=1.25))
    tb.cell(r, 2, P(o, S("reg", 9, MUT), ls=1.2))
    tb.cell(r, 3, P(n, S("med", 9, BLUE if now else MUT)))
    tb.hline(r, RUL, 0.5)
    if now:
        for c in range(4):
            tb.fill(r, c, TINT)
tb.hline(6, NAVY, 1.0)
tb.finalize()
rx, rw = cx(8) + 0.2, CR - cx(8) - 0.2
text(s, rx, 2.04, rw, 0.24, P("협조 요청", S("bold", 11, NAVY)), check=False)
line(s, rx, 2.4, CR, 2.4, NAVY, 1.5)
asks = [("관계부처", "정책자금 이차보전 재원 2027년 600억 원 예산 반영 협의", "2027. 5. 예산안 편성 전"),
        ("광역지자체", "지방비 매칭 3년 1,470억 원, 혁신센터 부지 제공", "2027. 3. 1차 공모 신청 시"),
        ("국회", "제조AX 촉진법(가칭) 2027년 정기국회 처리", "2027. 12. 정기국회 회기 내")]
yy = 2.56
for who, req, due in asks:
    text(s, rx, yy, rw, 0.22, P(who, S("bold", 10, BLUE)), check=False)
    rp = P(req, S("med", 11, INK), ls=1.35)
    h_ = _check_fit(rp, rw, 5) / 72
    text(s, rx, yy + 0.28, rw, h_ + 0.04, rp)
    text(s, rx, yy + 0.34 + h_, rw, 0.22, P([("시한  ", S("semi", 9, MUT)), (due, S("reg", 9, MUT))]), check=False)
    yy += 0.34 + h_ + 0.22 + 0.28
    line(s, rx, yy - 0.14, CR, yy - 0.14, RUL, 0.5)

# ════════════════════════════════════════════════════════════════════
# 19 참고
# ════════════════════════════════════════════════════════════════════
s = body("참고 — 용어 정의와 수치 산출 근거", "참고", "참고 자료",
         src="자료: 디지털산업진흥청, 「2025 제조AX 실태조사」 조사 설계서",
         notes="[레이아웃 05 참고 2단] 참고 1 용어 정의(키-값), 참고 2 산출 근거(산식 박스 + 개조식). 본문 각주에서 '참고 2'처럼 번호로 부릅니다. 9.5~10pt, 2단 균등.")
c1, c2 = ML, cx(6)
cw2 = span(6)
for x, code, head in ((c1, "참고 1", "용어 정의"), (c2, "참고 2", "수치 산출 근거")):
    box(s, x, 1.3, 0.62, 0.28, fill=NAVY, paras=P(code, S("bold", 9, WHT), a="c"), inset=0, inset_tb=0)
    text(s, x + 0.76, 1.27, cw2 - 0.8, 0.34, P(head, S("bold", 14, NAVY)), check=False)
    line(s, x, 1.72, x + cw2, 1.72, NAVY, 1.0)
terms = [("AX", "AI 전환(AI Transformation). 생산·품질·설비·물류 공정에 AI를 적용해 일하는 방식을 바꾸는 것"),
         ("AI 도입 기업", "1개 이상 공정에 머신러닝 기반 솔루션을 6개월 이상 운영 중인 기업"),
         ("실증 팩토리", "같은 업종 기업이 방문해 AI 적용 공정을 직접 보는 공개 실증 라인(지정 고시)"),
         ("AX 혁신센터", "권역별 접수·진단·매칭 전담 기관. 2029년까지 5곳"),
         ("현장 AI 인력", "AI 솔루션을 운영·개선하는 생산 현장 인력. 40시간 이상 과정 수료자"),
         ("이차보전", "정책자금 대출 금리의 일부를 정부가 보전하는 지원 방식(과제 1-2)"),
         ("총사업비", "국비·지방비·민간 부담을 합한 사업비. 2027~2029년 9,800억 원")]
yy = 1.86
for k, v in terms:
    text(s, c1, yy, 1.4, 0.24, P(k, S("semi", 10, NAVY)), check=False)
    h_ = _check_fit(P(v, S("reg", 10, INK), ls=1.38), cw2 - 1.5, 5) / 72
    text(s, c1 + 1.5, yy, cw2 - 1.5, h_ + 0.04, P(v, S("reg", 10, INK), ls=1.38))
    yy += max(h_, 0.26) + 0.2
    line(s, c1, yy - 0.1, c1 + cw2, yy - 0.1, GRID, 0.5)
yy = 1.86
for formula, notes_ in (("도입률 = AI 도입 기업 ÷ 10인 이상 중소 제조기업(62,000개사)", ["2025년 6,100개사 ÷ 62,000개사 = 9.8%", "2029년 목표 18,600개사 = 62,000개사 × 30%"]),
                        ("부가가치 증가 = 신규 도입 기업 × 기업당 증가분", ["12,500개사 × 2.7억 원 = 3조 3,750억 원(약 3.4조 원)", "총사업비 9,800억 원 대비 3.4배"])):
    box(s, c2, yy, cw2, 0.5, fill=TINT, paras=P(formula, S("semi", 10.5, NAVY), ls=1.25), inset=0.14, anchor="m")
    yy += 0.62
    ps = gae([(2, t) for t in notes_], base=10, ls=1.35, gap2=3)
    hh = _check_fit(ps, cw2, 5) / 72
    text(s, c2, yy, cw2, hh + 0.05, ps)
    yy += hh + 0.3
text(s, c2, yy, cw2, 1.1, gae([
    (1, "조사 개요"),
    (2, "2025년 7~9월, 10인 이상 중소 제조기업 3,000개사 표본(응답률 81%)"),
    (2, "미도입 사유 문항은 미도입 기업 1,200개사 대상, 복수 응답"),
], base=10, ls=1.32, gap1=6))

# ════════════════════════════════════════════════════════════════════
# 20 뒤표지
# ════════════════════════════════════════════════════════════════════
s = D.slide(L_FULL, notes="[레이아웃 04 뒤표지 — 시그니처 격자 완결] 표지 격자를 좌우 반전해 왼쪽에 두고, 12칸을 모두 채웁니다. 칸의 블루 농도는 과제별 3년 사업비에 비례합니다(가장 큰 과제 = 불투명 블루). 오른쪽에 기관 워드마크, 담당 부서·문의처·기준일, 하단 고지 문구. 연락처는 실제 담당 부서 정보로 바꾸세요.")
GC, GG = 1.22, 0.12
GW, GH = 3 * GC + 2 * GG, 4 * GC + 3 * GG
gx0, gy0 = ML, 1.12
line_field(s, gx0, gy0, GC, GG, 4, 3, hx=(0, gx0 + GW + 0.5))
tmax = max(sum(t[4:7]) for t in TASKS)
for i, j, x, y in grid_xy(gx0, gy0, GC, GG):
    t = TASKS[i * 3 + j]
    v = sum(t[4:7])
    b_ = box(s, x, y, GC, GC, fill=BLUE)
    set_fill(b_, BLUE, alpha=round(0.18 + 0.82 * v / tmax, 2))
    text(s, x + 0.11, y + 0.06, GC - 0.2, 0.46, P(t[0], S("thin", 26, WHT, spc=-0.6)), wrap=False, check=False)
    text(s, x + 0.12, y + GC - 0.34, GC - 0.2, 0.24, P(f"{N0(v)}억 원", S("semi", 8.5, WHT)), anchor="b", wrap=False, check=False)
text(s, gx0, gy0 + GH + 0.12, GW, 0.2, P("12대 과제 · 3년 사업비 — 짙을수록 큰 과제", S("med", 8.5, N_DIM, spc=0.3)), wrap=False, check=False)
RX0 = 5.9
emblem(s, RX0, 2.42, u=0.2, g=0.05, dark=True)
text(s, RX0 + 0.62, 2.32, 6, 0.6, P(AGENCY, S("bold", 30, WHT, spc=-0.8)), wrap=False, check=False)
text(s, RX0 + 0.64, 2.9, 6, 0.22, P("DIGITAL INDUSTRY PROMOTION AGENCY", S("med", 9, N_DIM, spc=1.4)), wrap=False, check=False)
line(s, RX0, 4.1, W, 4.1, N_LINE, 0.75)
back = [("담당 부서", "제조AX정책국\n정책기획과"), ("문의", "044-000-0000\nax-policy@dipa.example"),
        ("기준일", "수치는 2026년\n11월 30일 기준")]
cw3 = (CR - RX0) / 3
for i, (k, v) in enumerate(back):
    text(s, RX0 + i * cw3, 4.3, cw3 - 0.15, 0.2, P(k, S("med", 9, SUB)), wrap=False, check=False)
    text(s, RX0 + i * cw3, 4.56, cw3 - 0.15, 0.7, P(v, S("reg", 12.5, N_TXT), ls=1.4), check=False)
text(s, RX0, 6.5, CR - RX0, 0.5, P("본 자료는 제3차 제조AX전략회의 안건입니다. 회의 의결 전 자료이므로 외부 인용을 삼가 주십시오.", S("reg", 9.5, N_DIM), ls=1.4), check=False)

# ── 저장 ──────────────────────────────────────────────────────────────
out = os.path.join(HERE, "template.pptx")
D.save(out)
print("saved", out, "slides:", len(D.prs.slides))
print("\n".join(WARN) if WARN else "no overflow warnings")
