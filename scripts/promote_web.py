#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""웹 v5 팩 발행 — _workspace/renewal_web/{slug} -> design-packs/{slug} + catalog.json 갱신 (멱등).

usage: python3 scripts/promote_web.py <slug> [<slug> ...] [--src DIR] [--dry-run]

하는 일
  1. prompt.md / tokens.json / meta.yaml / template/index.html 교체
  2. pages/*.png -> WebP. 폭 축소(desktop 1200 / tablet 834 / mobile 585) 후 세로가 12000px 초과면
     NN-id-p1.webp, -p2.webp ... 로 분할(WebP 한계 16383px 회피). catalog pages[].imgs 에 조각 목록 기록
  3. preview.png -> preview.webp(가로 1400)
  4. meta.yaml status: pass + qa 블록(check_web/render/visual_review)
  5. catalog.json 해당 항목만 갱신. pages/ 또는 template/index.html 없는 팩은 경고 후 건너뜀
이후 `cd site && npm run build` 가 site/data, site/public(templates/web 포함)을 동기화한다.
"""
import argparse, json, os, re, shutil, datetime
from PIL import Image
import yaml

Image.MAX_IMAGE_PIXELS = None
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKS = os.path.join(ROOT, "design-packs")
CATALOG = os.path.join(ROOT, "catalog.json")
PAGE_Q, PREVIEW_W, PREVIEW_Q = 80, 1400, 80
MAX_CHUNK_H = 12000
# 캡처 이름 -> (출력 폭, 라벨)
WIDTHS = {"desktop": (1200, "데스크톱"), "tablet": (834, "태블릿"), "mobile": (585, "모바일")}
QA_BLOCK = "qa: {check_web: pass, render: pass, visual_review: pass}\n"


def page_info(stem):
    pid = re.sub(r"^\d+-", "", stem)
    w, label = WIDTHS.get(pid, (1200, pid))
    return pid, w, label


def save_page(im, dst_dir, stem, width):
    im = im.convert("RGB")
    h = round(im.size[1] * width / im.size[0])
    im = im.resize((width, h), Image.LANCZOS)
    names = []
    n = max(1, -(-h // MAX_CHUNK_H))
    step = -(-h // n)
    for i in range(n):
        crop = im.crop((0, i * step, width, min(h, (i + 1) * step)))
        name = f"{stem}.webp" if n == 1 else f"{stem}-p{i + 1}.webp"
        crop.save(os.path.join(dst_dir, name), "WEBP", quality=PAGE_Q, method=6)
        names.append(name)
    return names


def promote(slug, src_root, dry):
    src, dst = os.path.join(src_root, slug), os.path.join(PACKS, slug)
    if not os.path.isdir(src):
        print(f"[{slug}] WARN 원본 없음 — 건너뜀"); return None
    tpl = os.path.join(src, "template", "index.html")
    pdir = os.path.join(src, "pages")
    pngs = sorted(f for f in os.listdir(pdir) if f.endswith(".png")) if os.path.isdir(pdir) else []
    if not os.path.exists(tpl) or not pngs:
        print(f"[{slug}] WARN pages/ 또는 template/index.html 없음 — 건너뜀"); return None
    for f in ("prompt.md", "tokens.json", "meta.yaml", "preview.png"):
        if not os.path.exists(os.path.join(src, f)):
            print(f"[{slug}] WARN 필수 파일 없음: {f} — 건너뜀"); return None
    meta_text = open(os.path.join(src, "meta.yaml"), encoding="utf-8").read()
    try:
        meta = yaml.safe_load(meta_text)
    except yaml.YAMLError:  # 원본 meta.yaml 의 비인용 콜론 등 — summary 만 정규식으로 추출
        mm = re.search(r"(?m)^summary:\s*(.+)$", meta_text)
        meta = {"summary": mm.group(1).strip().strip("\"'") if mm else ""}
        print(f"[{slug}] WARN meta.yaml YAML 파싱 실패 — summary 정규식 추출")
    cat = json.load(open(CATALOG, encoding="utf-8"))
    entry = next((p for p in cat["packs"] if p["slug"] == slug), None)
    if entry is None:
        print(f"[{slug}] WARN catalog.json 에 항목 없음 — 건너뜀"); return None
    if dry:
        print(f"[{slug}] dry-run OK — {len(pngs)} captures: {pngs}"); return None

    os.makedirs(os.path.join(dst, "template"), exist_ok=True)
    for f in ("prompt.md", "tokens.json"):
        shutil.copyfile(os.path.join(src, f), os.path.join(dst, f))
    shutil.copyfile(tpl, os.path.join(dst, "template", "index.html"))
    try: yaml.safe_load(meta_text)
    except yaml.YAMLError:  # 발행본 meta.yaml 은 유효 YAML 이어야 하므로 summary 를 따옴표로 감쌈
        meta_text = re.sub(r"(?m)^summary:\s*(.+)$", lambda x: "summary: " + json.dumps(meta["summary"], ensure_ascii=False), meta_text)
    m = re.sub(r"(?m)^status:.*$", "status: pass", meta_text)
    m = re.sub(r"(?m)^qa:.*\n", "", m)
    if not m.endswith("\n"): m += "\n"
    open(os.path.join(dst, "meta.yaml"), "w", encoding="utf-8").write(m + QA_BLOCK)

    pd = os.path.join(dst, "pages")
    shutil.rmtree(pd, ignore_errors=True); os.makedirs(pd)
    pages = []
    for f in pngs:
        stem = f[:-4]
        pid, w, label = page_info(stem)
        names = save_page(Image.open(os.path.join(pdir, f)), pd, stem, w)
        pg = {"id": pid, "label": label, "img": f"design-packs/{slug}/pages/{names[0]}"}
        if len(names) > 1:
            pg["imgs"] = [f"design-packs/{slug}/pages/{n}" for n in names]
        pages.append(pg)
    im = Image.open(os.path.join(src, "preview.png")).convert("RGB")
    im = im.resize((PREVIEW_W, round(PREVIEW_W * im.size[1] / im.size[0])), Image.LANCZOS)
    im.save(os.path.join(dst, "preview.webp"), "WEBP", quality=PREVIEW_Q, method=6)
    old = os.path.join(dst, "preview.png")
    if os.path.exists(old): os.remove(old)

    entry.update({"summary": meta["summary"], "status": "pass", "spec_version": "v5",
                  "template": f"design-packs/{slug}/template/index.html",
                  "preview": f"design-packs/{slug}/preview.webp", "pages": pages})
    entry.pop("slide_count", None)
    return cat


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("slugs", nargs="+")
    ap.add_argument("--src", default=os.path.join(ROOT, "_workspace", "renewal_web"))
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    done = 0
    for s in a.slugs:
        cat = promote(s, a.src, a.dry_run)
        if cat is not None:
            cat["updated"] = datetime.date.today().isoformat()
            json.dump(cat, open(CATALOG, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            done += 1; print(f"[{s}] promoted")
    print(f"promoted {done}/{len(a.slugs)}")

if __name__ == "__main__":
    main()
