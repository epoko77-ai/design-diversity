#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""design-pick 스킬을 catalog.json 기준으로 재생성(멱등).

- references/{slug}.md  ← design-packs/{slug}/prompt.md (v5 명세) + 머리말(템플릿·미리보기 링크)
- SKILL.md 카탈로그 절  ← catalog.json 의 팩 목록(트랙별·등급별), 개수 자동
- catalog 에 없는 references/*.md 는 제거
usage: python3 scripts/build_design_pick.py [--dry-run]
"""
import json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL = os.path.join(ROOT, "skills", "design-pick")
REFS = os.path.join(SKILL, "references")
SITE = "https://design-diversity.vercel.app"
RAW = "https://raw.githubusercontent.com/epoko77-ai/design-diversity/main"
DRY = "--dry-run" in sys.argv

cat = json.load(open(os.path.join(ROOT, "catalog.json")))
packs = cat["packs"]
ppt = [p for p in packs if p["track"] == "ppt"]
web = [p for p in packs if p["track"] == "web"]
deck = [p for p in packs if p["track"] == "deck"]


def axes_str(p):
    a = p.get("axes") or {}
    return "/".join(str(a.get(k, "")) for k in ("color", "type", "layout", "space", "motion"))


def short(s, n=78):
    s = re.sub(r"\s+", " ", (s or "")).strip()
    return s if len(s) <= n else s[: n - 1].rstrip() + "…"


def header(p):
    slug = p["slug"]
    lines = [f"<!-- design-pick reference · {slug} · spec {p.get('spec_version', 'v4')} · generated from design-packs/{slug}/prompt.md -->", ""]
    lines.append(f"> **{p['display_name']}** — {short(p.get('summary', ''), 200)}")
    lines.append(f"> 미리보기: {SITE}/pack/{slug}/")
    if p["track"] == "ppt" and p.get("template"):
        lines.append(f"> **네이티브 .pptx 템플릿**: {SITE}/templates/{slug}.pptx  (저장소 `{p['template']}`)")
        lines.append("> 템플릿이 있으면 아래 0절 '모드 A(템플릿으로 만들기)'를 우선한다 — 원형 슬라이드를 골라 텍스트·차트 데이터만 교체.")
    if p["track"] == "web" and str(p.get("spec_version", "")).startswith("v5"):
        lines.append(f"> **HTML 템플릿(단일 파일)**: {SITE}/templates/web/{slug}/  (저장소 `design-packs/{slug}/template/index.html`)")
        lines.append("> 템플릿이 있으면 그 HTML을 출발점으로 텍스트·`:root` 토큰·이미지 슬롯만 교체한다.")
    if p["track"] == "deck":
        lines.append(f"> **HTML 발표 덱(단일 파일)**: {SITE}/templates/deck/{slug}/  (저장소 `design-packs/{slug}/template/index.html`)")
        lines.append("> 브라우저에서 바로 발표한다(←→ 넘김 · F 전체화면 · S 발표자 보기 · `?export` 인쇄). 덱을 복사해 장·노트·`:root` 토큰·차트 데이터만 교체한다.")
    lines += ["", "---", ""]
    return "\n".join(lines)


os.makedirs(REFS, exist_ok=True)
written, missing = 0, []
keep = set()
for p in packs:
    src = os.path.join(ROOT, "design-packs", p["slug"], "prompt.md")
    if not os.path.exists(src):
        missing.append(p["slug"]); continue
    body = open(src, encoding="utf-8").read()
    out = os.path.join(REFS, f"{p['slug']}.md")
    keep.add(os.path.basename(out))
    if not DRY:
        open(out, "w", encoding="utf-8").write(header(p) + body)
    written += 1
removed = [f for f in os.listdir(REFS) if f.endswith(".md") and f not in keep]
if not DRY:
    for f in removed:
        os.remove(os.path.join(REFS, f))


def cat_lines(lst):
    out = []
    for p in lst:
        tag = " ★" if p.get("category") == "premium" else ""
        tpl = " · .pptx" if p.get("template") and p["track"] == "ppt" else (" · HTML" if p["track"] == "web" and str(p.get("spec_version", "")).startswith("v5") else (" · 발표덱" if p["track"] == "deck" else ""))
        out.append(f"- `{p['slug']}`{tag} — {p['display_name']}: {short(p.get('summary', ''))}  · {axes_str(p)}{tpl}")
    return "\n".join(out)


sk_path = os.path.join(SKILL, "SKILL.md")
sk = open(sk_path, encoding="utf-8").read()
n, np_, nw, nd = len(packs), len(ppt), len(web), len(deck)
sk = re.sub(r"\d+가지 검증된 디자인 스타일 팩", f"{n}가지 검증된 디자인 스타일 팩", sk)
trk = f"PPT {np_} + 웹 {nw}" + (f" + HTML 발표 {nd}" if nd else "")
sk = re.sub(r"\*\*\d+가지 디자인 팩\*\*\(PPT \d+ \+ 웹 \d+( \+ HTML 발표 \d+)?\)", f"**{n}가지 디자인 팩**({trk})", sk)
sk = re.sub(r"절대 \d+개를 나열하지 않는다", f"절대 {n}개를 나열하지 않는다", sk)
cat_block = (f"## 카탈로그 — 프레젠테이션 (PPT {np_})\n\n"
             f"★ = 프리미엄(상세 페이지·레퍼런스 미러) · `.pptx` = 편집 가능한 네이티브 템플릿 포함(references 머리말에 다운로드 링크)\n\n"
             f"{cat_lines(ppt)}\n\n"
             f"## 카탈로그 — 웹사이트 (웹 {nw})\n\n"
             f"`HTML` = 바로 쓰는 단일 파일 원페이지 템플릿 포함(라이브 데모·다운로드)\n\n"
             f"{cat_lines(web)}\n\n"
             + (f"## 카탈로그 — HTML 발표 (발표 {nd})\n\n`발표덱` = 브라우저에서 바로 발표하는 단일 파일 HTML 덱(16~20장, 단계 빌드·발표자 보기·인쇄)\n\n{cat_lines(deck)}\n\n" if nd else ""))
sk = re.sub(r"## 카탈로그 — 프레젠테이션.*?(?=## 출처·라이선스)", cat_block, sk, flags=re.S)
# 템플릿 우선 안내(없으면 동작 방식 3단계 뒤에 추가)
if "템플릿이 있는 팩" not in sk:
    sk = sk.replace("3. **명세 로드** — 고른 팩의 명세 파일 `references/{slug}.md` 를 읽는다.",
                    "3. **명세 로드** — 고른 팩의 명세 파일 `references/{slug}.md` 를 읽는다.\n"
                    "   **템플릿이 있는 팩**(카탈로그의 `.pptx`/`HTML` 표시)은 references 머리말의 템플릿을 내려받아\n"
                    "   출발점으로 삼는다 — PPT는 원형 슬라이드를 골라 텍스트·차트 데이터만 교체, 웹은 HTML의 텍스트·`:root` 토큰·이미지 슬롯만 교체.")
sk = sk.replace("한글 본문은 한글 글꼴(Pretendard 등), 영문 라벨 글꼴은 `.pptx` 에 임베딩해 어느 PC에서도\n  깨지지 않게 한다.",
                "한글 본문은 Pretendard 등 무료(OFL) 글꼴을 쓰고, 팩 meta.yaml 의 `fonts` 목록을 사용자에게\n  안내해 설치하게 한다(미설치 시 대체 글꼴로 레이아웃이 어긋남).")
if not DRY:
    open(sk_path, "w", encoding="utf-8").write(sk)
print(f"packs {n} (ppt {np_}, web {nw}, deck {nd}) · references written {written} · removed {len(removed)} · missing {missing}")
