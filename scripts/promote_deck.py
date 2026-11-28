#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""HTML 발표(deck) 팩 발행 — _workspace/html_deck/{slug} -> design-packs/{slug} + catalog.json 갱신 (멱등).

usage: python3 -I scripts/promote_deck.py <slug> [<slug> ...] [--src DIR] [--dry-run]

하는 일
  1. prompt.md / tokens.json / meta.yaml / template/index.html 복사
  2. pages/NN.png(1600x900) -> pages/NN.webp(폭 1200, q80)
  3. preview.png -> preview.webp(가로 1400)
  4. meta.yaml status: pass + qa 블록(check_deck/render/visual_review)
  5. catalog.json 항목 갱신(없으면 추가): track deck, spec_version v5, template, slide_count, pages
이후 `cd site && npm run build` 가 site/data, site/public/templates/deck 를 동기화한다.
"""
import argparse, json, os, re, shutil, datetime
from PIL import Image
import yaml

Image.MAX_IMAGE_PIXELS = None
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKS = os.path.join(ROOT, "design-packs")
CATALOG = os.path.join(ROOT, "catalog.json")
PAGE_W, PAGE_Q, PREVIEW_W, PREVIEW_Q = 1200, 80, 1400, 80
QA_BLOCK = "qa: {check_deck: pass, render: pass, visual_review: pass}\n"


def load_meta(text, slug):
    try:
        return yaml.safe_load(text), text
    except yaml.YAMLError:
        print(f"[{slug}] WARN meta.yaml YAML 파싱 실패 — 필드 정규식 추출")
        def g(k):
            mm = re.search(rf"(?m)^{k}:\s*(.+)$", text)
            return mm.group(1).strip().strip("\"'") if mm else ""
        meta = {k: g(k) for k in ("display_name", "family", "summary")}
        meta["axes"] = {}
        fixed = re.sub(r"(?m)^summary:\s*(.+)$", lambda x: "summary: " + json.dumps(meta["summary"], ensure_ascii=False), text)
        return meta, fixed


def to_webp(src, dst, width, q):
    im = Image.open(src).convert("RGB")
    im = im.resize((width, round(width * im.size[1] / im.size[0])), Image.LANCZOS)
    im.save(dst, "WEBP", quality=q, method=6)


def promote(slug, src_root, cat, dry):
    src, dst = os.path.join(src_root, slug), os.path.join(PACKS, slug)
    if not os.path.isdir(src):
        print(f"[{slug}] WARN 원본 없음 — 건너뜀"); return False
    tpl = os.path.join(src, "template", "index.html")
    pdir = os.path.join(src, "pages")
    pngs = sorted(f for f in os.listdir(pdir) if re.fullmatch(r"\d+\.png", f)) if os.path.isdir(pdir) else []
    if not os.path.exists(tpl) or not pngs:
        print(f"[{slug}] WARN pages/ 또는 template/index.html 없음 — 건너뜀"); return False
    for f in ("prompt.md", "tokens.json", "meta.yaml", "preview.png"):
        if not os.path.exists(os.path.join(src, f)):
            print(f"[{slug}] WARN 필수 파일 없음: {f} — 건너뜀"); return False
    meta, meta_text = load_meta(open(os.path.join(src, "meta.yaml"), encoding="utf-8").read(), slug)
    if meta.get("track") not in (None, "deck"):
        print(f"[{slug}] WARN track != deck — 건너뜀"); return False
    n = len(pngs)
    if dry:
        print(f"[{slug}] dry-run OK — {n} slides, slide_count(meta)={meta.get('slide_count')}"); return False

    os.makedirs(os.path.join(dst, "template"), exist_ok=True)
    for f in ("prompt.md", "tokens.json"):
        shutil.copyfile(os.path.join(src, f), os.path.join(dst, f))
    shutil.copyfile(tpl, os.path.join(dst, "template", "index.html"))
    m = re.sub(r"(?m)^status:.*$", "status: pass", meta_text)
    m = re.sub(r"(?m)^qa:.*\n", "", m)
    if not m.endswith("\n"): m += "\n"
    open(os.path.join(dst, "meta.yaml"), "w", encoding="utf-8").write(m + QA_BLOCK)

    pd = os.path.join(dst, "pages")
    shutil.rmtree(pd, ignore_errors=True); os.makedirs(pd)
    pages = []
    for f in pngs:
        stem = f[:-4]
        to_webp(os.path.join(pdir, f), os.path.join(pd, stem + ".webp"), PAGE_W, PAGE_Q)
        pages.append({"id": f"s{stem}", "label": f"{int(stem)}장", "img": f"design-packs/{slug}/pages/{stem}.webp"})
    to_webp(os.path.join(src, "preview.png"), os.path.join(dst, "preview.webp"), PREVIEW_W, PREVIEW_Q)
    old = os.path.join(dst, "preview.png")
    if os.path.exists(old): os.remove(old)

    fields = {"slug": slug, "track": "deck", "family": meta.get("family", ""),
              "display_name": meta.get("display_name", slug), "summary": meta.get("summary", ""),
              "axes": meta.get("axes") or {},
              "preview": f"design-packs/{slug}/preview.webp", "status": "pass", "category": "standard",
              "spec_version": "v5", "template": f"design-packs/{slug}/template/index.html",
              "slide_count": n, "pages": pages}
    entry = next((p for p in cat["packs"] if p["slug"] == slug), None)
    if entry is None:
        cat["packs"].append(fields)
    else:
        entry.update(fields)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("slugs", nargs="+")
    ap.add_argument("--src", default=os.path.join(ROOT, "_workspace", "html_deck"))
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    cat = json.load(open(CATALOG, encoding="utf-8"))
    done = 0
    for s in a.slugs:
        if promote(s, a.src, cat, a.dry_run):
            done += 1; print(f"[{s}] promoted")
    if done:
        cat["updated"] = datetime.date.today().isoformat()
        json.dump(cat, open(CATALOG, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"promoted {done}/{len(a.slugs)}")

if __name__ == "__main__":
    main()
