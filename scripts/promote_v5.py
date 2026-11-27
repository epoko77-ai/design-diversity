#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v5 리뉴얼 팩 발행 — _workspace/renewal_v5/{slug} -> design-packs/{slug} + catalog.json 갱신 (멱등).

usage: python3 scripts/promote_v5.py <slug> [<slug> ...]
  --src DIR   원본 작업 루트(기본 _workspace/renewal_v5)
  --dry-run   쓰기 없이 검사만

하는 일
  1. template.pptx / prompt.md / tokens.json / meta.yaml / build.py 교체 (build.py 의 sys.path 는 scripts/pptx_kit 로 치환)
  2. pages/ 비우고 1600x900 WebP(q80)로 재생성, preview.png -> preview.webp(가로 1400)
  3. meta.yaml status: pass + qa 블록 추가 (reference_mode: exact_document 팩은 건너뜀)
  4. catalog.json 해당 항목만 갱신(spec_version·template·slide_count·pages·preview·summary·status)
이후 `cd site && npm run build` 가 site/data, site/public 을 동기화한다.
"""
import argparse, json, os, re, shutil, sys, datetime
from PIL import Image
import yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKS = os.path.join(ROOT, "design-packs")
CATALOG = os.path.join(ROOT, "catalog.json")
PAGE_SIZE, PAGE_Q = (1600, 900), 80
PREVIEW_W, PREVIEW_Q = 1400, 80
QA_BLOCK = "qa: {check_pack: pass, powerpoint_open: pass, visual_review: pass}\n"
SYSPATH_NEW = ('sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '
               '"..", "..", "scripts", "pptx_kit"))')
SYSPATH_RE = re.compile(r'sys\.path\.insert\(0,\s*os\.path\.join\(os\.path\.dirname\(os\.path\.abspath\(__file__\)\),\s*"\.\."\)\)')

SYSPATH_HERE_NEW = 'sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts", "pptx_kit"))'
SYSPATH_HERE_RE = re.compile(r'sys\.path\.insert\(0,\s*os\.path\.join\(HERE,\s*"\.\."\)\)')


def label_of(stem):
    return re.sub(r"^\d+-", "", stem).replace("-", " ")


def fidelity_record(slug, verdicts_path):
    """verdicts.json 에서 slug 의 verdict==pass 근거를 찾아 qa 블록 문자열 반환. pass 가 아니면 SystemExit."""
    if not verdicts_path or not os.path.exists(verdicts_path):
        raise SystemExit(f"[{slug}] exact_document 발행에는 --verdicts 필요")
    d = json.load(open(verdicts_path, encoding="utf-8"))
    p = next((v for v in d["packs"].values() if v.get("slug") == slug), None)
    if p is None or p.get("verdict") != "pass":
        raise SystemExit(f"[{slug}] fidelity verdict != pass — 발행 불가")
    ref = os.path.relpath(verdicts_path, ROOT)
    return ("qa: {check_pack: pass, powerpoint_open: pass, visual_review: pass, fidelity: pass, "
            f"fidelity_score: {p['total_adopted']}, verdicts_ref: \"{ref}\"}}\n")


def promote(slug, src_root, dry, verdicts=None):
    src = os.path.join(src_root, slug)
    dst = os.path.join(PACKS, slug)
    if not os.path.isdir(src):
        raise SystemExit(f"[{slug}] 원본 없음: {src}")
    meta_text = open(os.path.join(src, "meta.yaml"), encoding="utf-8").read()
    meta = yaml.safe_load(meta_text)
    if meta.get("reference_mode") == "exact_document":
        qa_block = fidelity_record(slug, verdicts)
    else:
        qa_block = QA_BLOCK
    for f in ("template.pptx", "prompt.md", "tokens.json", "meta.yaml", "build.py"):
        if not os.path.exists(os.path.join(src, f)):
            raise SystemExit(f"[{slug}] 필수 파일 없음: {f}")
    pngs = sorted(f for f in os.listdir(os.path.join(src, "pages")) if f.endswith(".png"))
    if not pngs or not os.path.exists(os.path.join(src, "preview.png")):
        raise SystemExit(f"[{slug}] pages/preview 없음")
    with open(CATALOG, encoding="utf-8") as fh:
        cat = json.load(fh)
    entry = next((p for p in cat["packs"] if p["slug"] == slug), None)
    if entry is None:
        raise SystemExit(f"[{slug}] catalog.json 에 항목 없음")
    if dry:
        print(f"[{slug}] dry-run OK — {len(pngs)} pages")
        return None

    os.makedirs(dst, exist_ok=True)
    for f in ("template.pptx", "prompt.md", "tokens.json"):
        shutil.copyfile(os.path.join(src, f), os.path.join(dst, f))
    # build.py: sys.path 치환
    b = open(os.path.join(src, "build.py"), encoding="utf-8").read()
    b, n = SYSPATH_RE.subn(SYSPATH_NEW, b)
    if n == 0:  # HERE 변수를 쓰는 변형
        b, n = SYSPATH_HERE_RE.subn(SYSPATH_HERE_NEW, b)
    if n != 1:
        raise SystemExit(f"[{slug}] build.py sys.path 줄을 찾지 못함")
    open(os.path.join(dst, "build.py"), "w", encoding="utf-8").write(b)
    # meta.yaml
    m = re.sub(r"(?m)^status:.*$", "status: pass", meta_text)
    m = re.sub(r"(?m)^qa:.*\n", "", m)
    if not m.endswith("\n"):
        m += "\n"
    open(os.path.join(dst, "meta.yaml"), "w", encoding="utf-8").write(m + qa_block)
    # pages
    pd = os.path.join(dst, "pages")
    shutil.rmtree(pd, ignore_errors=True)
    os.makedirs(pd)
    pages = []
    for f in pngs:
        stem = f[:-4]
        Image.open(os.path.join(src, "pages", f)).convert("RGB").resize(PAGE_SIZE, Image.LANCZOS).save(
            os.path.join(pd, stem + ".webp"), "WEBP", quality=PAGE_Q, method=6)
        pages.append({"id": re.sub(r"^\d+-", "", stem), "label": label_of(stem),
                      "img": f"design-packs/{slug}/pages/{stem}.webp"})
    # preview
    im = Image.open(os.path.join(src, "preview.png")).convert("RGB")
    im = im.resize((PREVIEW_W, round(PREVIEW_W * im.size[1] / im.size[0])), Image.LANCZOS)
    im.save(os.path.join(dst, "preview.webp"), "WEBP", quality=PREVIEW_Q, method=6)
    old = os.path.join(dst, "preview.png")
    if os.path.exists(old):
        os.remove(old)
    # catalog (해당 항목만)
    entry.update({
        "summary": meta["summary"], "status": "pass", "spec_version": "v5",
        "template": f"design-packs/{slug}/template.pptx",
        "slide_count": len(pages), "preview": f"design-packs/{slug}/preview.webp", "pages": pages,
    })
    return cat


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("slugs", nargs="+")
    ap.add_argument("--src", default=os.path.join(ROOT, "_workspace", "renewal_v5"))
    ap.add_argument("--verdicts", default=None, help="fidelity verdicts.json (exact_document 팩 발행 근거)")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    done = []
    for s in a.slugs:
        cat = promote(s, a.src, a.dry_run, a.verdicts)
        if cat is not None:
            cat["updated"] = datetime.date.today().isoformat()
            with open(CATALOG, "w", encoding="utf-8") as fh:
                json.dump(cat, fh, ensure_ascii=False, indent=2)
            done.append(s)
            print(f"[{s}] promoted")
    print(f"promoted {len(done)}/{len(a.slugs)}")


if __name__ == "__main__":
    main()
