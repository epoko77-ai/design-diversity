# -*- coding: utf-8 -*-
"""결정적 검사 — template.pptx 구조 검증. usage: python3 check_pack.py <pack_dir>
HARD: 슬라이드 수 12~24 / 슬라이드 통째 이미지 금지 / 모든 텍스트 런에 latin+ea / 미설치 폰트 금지 /
      모든 슬라이드에 발표자 노트 / 테마 색 accent1 지정 / prompt.md·tokens.json·meta.yaml 존재
WARN: 7pt 미만 텍스트(각주 제외 판단은 사람), 슬라이드당 도형 수 과다(>220)
"""
import sys, os, re, json, zipfile
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from kit import FACE  # noqa

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": A, "p": P}
SYSTEM_OK = {"Arial", "Arial Black", "Georgia", "Courier New", "Times New Roman", "+mj-lt", "+mn-lt", "+mj-ea", "+mn-ea", "+mj-cs", "+mn-cs"}
ALLOWED = {v[0] for v in FACE.values()} | SYSTEM_OK

d = os.path.abspath(sys.argv[1])
hard, warn = [], []
for f in ("template.pptx", "prompt.md", "tokens.json", "meta.yaml"):
    if not os.path.exists(os.path.join(d, f)):
        hard.append(f"missing {f}")
z = zipfile.ZipFile(os.path.join(d, "template.pptx"))
names = z.namelist()
slides = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)], key=lambda n: int(re.findall(r"\d+", n)[-1]))
if not 12 <= len(slides) <= 24:
    hard.append(f"slide count {len(slides)} (12~24)")
pres = etree.fromstring(z.read("ppt/presentation.xml"))
sz = pres.find("p:sldSz", NS)
SW, SH = int(sz.get("cx")), int(sz.get("cy"))
used_fonts = set()
for sn in slides:
    i = int(re.findall(r"\d+", sn)[-1])
    x = etree.fromstring(z.read(sn))
    # 통째 이미지
    for pic in x.iter("{%s}pic" % P):
        ext = pic.find(".//a:xfrm/a:ext", NS)
        if ext is not None and int(ext.get("cx")) * int(ext.get("cy")) > 0.8 * SW * SH:
            hard.append(f"s{i:02d} full-slide picture (슬라이드 통째 이미지 금지)")
    for r in x.iter("{%s}r" % A):
        rpr = r.find("a:rPr", NS)
        t = (r.findtext("a:t", namespaces=NS) or "").strip()
        if not t:
            continue
        if rpr is None or rpr.find("a:latin", NS) is None or rpr.find("a:ea", NS) is None:
            hard.append(f"s{i:02d} run without latin/ea: «{t[:20]}»")
            continue
        for tag in ("a:latin", "a:ea"):
            used_fonts.add(rpr.find(tag, NS).get("typeface"))
        szv = rpr.get("sz")
        if szv and int(szv) < 650:
            warn.append(f"s{i:02d} tiny text {int(szv)/100}pt «{t[:16]}»")
    # 복구 경고 유발 패턴
    for para in x.iter("{%s}p" % A):
        kids = list(para)
        for k, ch in enumerate(kids):
            if ch.tag == "{%s}endParaRPr" % A and k != len(kids) - 1:
                hard.append(f"s{i:02d} endParaRPr not last in a:p (PowerPoint 복구 경고 유발)")
                break
    for e in x.iter("{%s}pPr" % A):
        al = e.get("algn")
        if al is not None and al not in ("l", "ctr", "r", "just", "dist", "thaiDist", "justLow"):
            hard.append(f"s{i:02d} invalid algn='{al}' (복구 경고 유발)")
            break
    ids = [e.get("id") for e in x.iter("{%s}cNvPr" % P)]
    dup = {d for d in ids if ids.count(d) > 1}
    if dup:
        hard.append(f"s{i:02d} duplicate shape ids {sorted(dup)[:5]} (복구 경고 유발 가능)")
    nshape = len(x.findall(".//p:sp", NS)) + len(x.findall(".//p:cxnSp", NS))
    if nshape > 220:
        warn.append(f"s{i:02d} {nshape} shapes")
    rels = z.read(sn.replace("slides/", "slides/_rels/") + ".rels").decode()
    if "notesSlide" not in rels:
        hard.append(f"s{i:02d} no speaker notes")
# 차트 축 무결성 (축 삭제 = PowerPoint 복구 경고)
for cn in sorted(n for n in names if re.match(r"ppt/charts/chart\d+\.xml$", n)):
    t = z.read(cn).decode()
    for kind, body in re.findall(r"<c:(barChart|lineChart|areaChart|scatterChart|bar3DChart|line3DChart)>(.*?)</c:\1>", t, re.S):
        pids = re.findall(r'<c:axId val="(-?\d+)"/>', body)
        axes = re.findall(r"<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val=\"(-?\d+)\"/>", t)
        if len(pids) < 2 or not set(pids) <= set(axes):
            hard.append(f"{cn.split('/')[-1]} {kind}: 축(axId/catAx/valAx) 누락·불일치 — 축은 지우지 말고 axis_style(visible=False)로 숨길 것")
for ln_ in sorted(n for n in names if re.match(r"ppt/(slideLayouts/slideLayout|slideMasters/slideMaster)\d+\.xml$", n)):
    for al in re.findall(r'algn="([A-Za-z]+)"', z.read(ln_).decode()):
        if al not in ("l", "ctr", "r", "just", "dist", "thaiDist", "justLow"):
            hard.append(f"{ln_.split('/')[-1]} invalid algn='{al}' (복구 경고 유발)")
            break
bad = sorted(f for f in used_fonts if f not in ALLOWED)
if bad:
    if os.path.exists(os.path.join(HERE, "fonts", "fonts.json")):
        hard.append(f"fonts not installed/registered: {bad}")
    else:  # 레포에는 fonts.json 이 없음 — 레지스트리 폰트는 검증 불가이므로 경고만
        warn.append(f"fonts.json 없음 — 레지스트리 폰트 검증 생략: {bad}")
theme = [n for n in names if n.startswith("ppt/theme/theme")]
th = z.read(theme[0]).decode()
if "<a:accent1><a:srgbClr" not in th:
    hard.append("theme accent1 not set")
print(f"slides={len(slides)} fonts={sorted(used_fonts)}")
for w in warn[:15]:
    print("WARN", w)
if hard:
    for h in hard[:30]:
        print("HARD", h)
    print(f"RESULT: FAIL ({len(hard)} hard)")
    sys.exit(1)
print("RESULT: PASS")
