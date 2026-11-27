# -*- coding: utf-8 -*-
"""가변 폰트 → PowerPoint 호환 정적 인스턴스 + 레지스트리(fonts.json).
명명 규칙(Pretendard와 동일): ID1 = 'Family Weight'(Regular/Bold 제외), ID2 = Regular|Bold,
ID16 = Family, ID17 = Weight. PowerPoint 타입페이스명 = ID1, Bold는 ID1=Family + bold 플래그.
usage: python3 -I make_fonts.py <src_dir> <out_dir>
"""
import sys, os, json, glob, re
from fontTools.ttLib import TTFont
from fontTools.varLib import instancer

SRC, OUT = sys.argv[1], sys.argv[2]
os.makedirs(OUT, exist_ok=True)
WNAME = {100: "Thin", 200: "ExtraLight", 300: "Light", 400: "Regular", 500: "Medium", 600: "SemiBold",
         700: "Bold", 800: "ExtraBold", 900: "Black"}
WANT = [300, 400, 500, 600, 700, 800, 900]


def nm(font, i):
    r = font["name"].getName(i, 3, 1, 0x409) or font["name"].getName(i, 1, 0, 0)
    return str(r) if r else None


def set_names(font, family, weight):
    style = WNAME[weight]
    name = font["name"]
    for i in (1, 2, 3, 4, 6, 16, 17, 21, 22, 25):
        name.removeNames(nameID=i)
    # 굵기마다 고유 legacy family — PowerPoint가 Regular/Bold를 혼동하는 문제 회피
    if style == "Regular":
        id1, id2 = family, "Regular"
    else:
        id1, id2 = f"{family} {style}", "Regular"
    full = f"{family} {style}"
    ps = re.sub(r"[^A-Za-z0-9]", "", family) + "-" + style
    for pid, eid, lid in ((3, 1, 0x409), (1, 0, 0)):
        name.setName(id1, 1, pid, eid, lid)
        name.setName(id2, 2, pid, eid, lid)
        name.setName(f"{ps};dd-v5", 3, pid, eid, lid)
        name.setName(full, 4, pid, eid, lid)
        name.setName(ps, 6, pid, eid, lid)
        name.setName(family, 16, pid, eid, lid)
        name.setName(style, 17, pid, eid, lid)
    os2 = font["OS/2"]
    os2.usWeightClass = weight
    sel = os2.fsSelection & ~(1 | 32 | 64)
    sel |= 64
    os2.fsSelection = sel
    font["head"].macStyle = 0
    return id1, False, ps


reg = {}


def register(family, weight, typeface, bold, path):
    key = re.sub(r"[^a-z0-9]", "", family.lower()) + f"-{weight}"
    reg[key] = {"family": family, "weight": weight, "typeface": typeface, "bold": bold, "file": os.path.abspath(path)}


for src in sorted(glob.glob(os.path.join(SRC, "*.ttf"))):
    f = TTFont(src)
    if "fvar" in f:
        axes = {a.axisTag: a for a in f["fvar"].axes}
        family = nm(f, 16) or nm(f, 1)
        family = re.sub(r"\s+(Thin|Light|Regular|Medium)$", "", family)
        w = axes["wght"]
        for wt in WANT:
            if wt < w.minValue or wt > w.maxValue:
                continue
            loc = {t: a.defaultValue for t, a in axes.items()}
            loc["wght"] = wt
            if "wdth" in loc:
                loc["wdth"] = 100 if axes["wdth"].minValue <= 100 <= axes["wdth"].maxValue else axes["wdth"].defaultValue
            inst = instancer.instantiateVariableFont(TTFont(src), loc)
            tf, bold, ps = set_names(inst, family, wt)
            out = os.path.join(OUT, f"DD5-{ps}.ttf")
            inst.save(out)
            register(family, wt, tf, bold, out)
            print("inst", family, wt, "->", tf, "bold" if bold else "")
    else:
        family = nm(f, 16) or nm(f, 1)
        sub = nm(f, 17) or nm(f, 2) or "Regular"
        wt = f["OS/2"].usWeightClass
        wt = min(WNAME, key=lambda k: abs(k - wt))
        family = re.sub(r"\s+(Thin|ExtraLight|Light|Regular|Medium|SemiBold|Bold|ExtraBold|Black)$", "", family)
        if family.startswith("PT Serif"):
            family = "PT Serif"
        tf, bold, ps = set_names(f, family, wt)
        out = os.path.join(OUT, f"DD5-{ps}.ttf")
        f.save(out)
        register(family, wt, tf, bold, out)
        print("static", family, wt, "->", tf, "bold" if bold else "")

json.dump(reg, open(os.path.join(OUT, "fonts.json"), "w"), ensure_ascii=False, indent=1)
print(len(reg), "faces")
