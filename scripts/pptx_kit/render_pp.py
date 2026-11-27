# -*- coding: utf-8 -*-
"""PowerPoint 렌더 큐 — 여러 에이전트가 동시에 호출해도 PowerPoint는 한 번에 한 파일만 처리(파일 락).
usage:
  python3 render_pp.py <pack_dir>            # 검수용: _pp/p-NN.png (1280px) + _pp/contact.png
  python3 render_pp.py <pack_dir> --final    # 최종: pages/NN-<name>.png (2560x1440) + preview.png
names: <pack_dir>/_names.json = ["cover", "agenda", ...] (슬라이드 순서대로, 선택)
preview: <pack_dir>/_preview.json = [1, 3, 6, 9, 12, 15] (미리보기에 쓸 슬라이드 번호 6개, 선택)
"""
import sys, os, json, glob, shutil, subprocess, fcntl, time

HERE = os.path.dirname(os.path.abspath(__file__))
CONT = os.path.expanduser("~/Library/Containers/com.microsoft.Powerpoint/Data/dd_render")
LOCK = os.path.join(HERE, ".pp.lock")


def _kill_pp():
    subprocess.run(["pkill", "-x", "Microsoft PowerPoint"])
    time.sleep(3)


def export_pdf(pptx, slug):
    """PowerPoint로 PDF 내보내기.
    - 열기 단계가 40초 안에 끝나지 않으면 = '복구' 대화상자(파일 XML 결함)로 판단 → PowerPoint 정리 후 즉시 실패(재시도 안 함).
    - 그 밖의 오류(-9074 등)는 PowerPoint 재시작 후 1회 재시도.
    """
    os.makedirs(CONT, exist_ok=True)
    src = os.path.join(CONT, f"{slug}.pptx")
    out = os.path.join(CONT, f"{slug}.pdf")
    shutil.copy(pptx, src)
    if os.path.exists(out):
        os.remove(out)
    script = f'''
tell application "Microsoft PowerPoint"
  with timeout of 40 seconds
    open (POSIX file "{src}")
  end timeout
end tell
delay 2
with timeout of 200 seconds
tell application "Microsoft PowerPoint"
  set p to active presentation
  save p in (POSIX file "{out}") as save as PDF
  close p saving no
end tell
end timeout'''
    with open(LOCK, "w") as lk:
        t0 = time.time()
        fcntl.flock(lk, fcntl.LOCK_EX)
        waited = time.time() - t0
        try:
            err = ""
            for attempt in range(2):
                try:
                    r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=280)
                    err = r.stderr.strip()
                except subprocess.TimeoutExpired:
                    err = "osascript timeout"
                if os.path.exists(out):
                    break
                if "-1712" in err or "timed out" in err or "시간 초과" in err:
                    _kill_pp()
                    sys.exit("REPAIR DIALOG: PowerPoint가 이 파일을 '내용 문제(복구 필요)'로 판단했다 — pptx XML 결함. "
                             "최근 추가한 커스텀 XML(자유형 도형·효과·전환·차트 dLbl·요소 순서)을 점검하라. 재시도하지 않음.")
                print(f"render attempt {attempt+1} failed: {err[:120]} → restarting PowerPoint")
                subprocess.run(["osascript", "-e", 'tell application "Microsoft PowerPoint" to quit'], capture_output=True, timeout=60)
                time.sleep(2)
                if subprocess.run(["pgrep", "-x", "Microsoft PowerPoint"], capture_output=True).returncode == 0:
                    _kill_pp()
                subprocess.run(["open", "-g", "-a", "Microsoft PowerPoint"])
                time.sleep(12)
        finally:
            fcntl.flock(lk, fcntl.LOCK_UN)
    if not os.path.exists(out):
        sys.exit(f"RENDER FAILED: {err[:300]}")
    print(f"pdf ok (queue wait {waited:.0f}s)")
    return out


def raster(pdf, outprefix, dpi):
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, outprefix], check=True)


def main():
    d = os.path.abspath(sys.argv[1])
    final = "--final" in sys.argv
    slug = os.path.basename(d)
    pptx = os.path.join(d, "template.pptx")
    pdf = export_pdf(pptx, slug)
    from PIL import Image
    pp = os.path.join(d, "_pp")
    os.makedirs(pp, exist_ok=True)
    for f in glob.glob(os.path.join(pp, "*.png")):
        os.remove(f)
    shutil.copy(pdf, os.path.join(pp, "template.pdf"))
    if not final:
        raster(pdf, os.path.join(pp, "p"), 96)
        fs = sorted(glob.glob(os.path.join(pp, "p-*.png")))
        ims = [Image.open(f) for f in fs]
        w, h = ims[0].size
        cols, pad = 4, 16
        rows = (len(ims) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * w + (cols + 1) * pad, rows * h + (rows + 1) * pad), (214, 217, 222))
        for i, im in enumerate(ims):
            sheet.paste(im, (pad + (i % cols) * (w + pad), pad + (i // cols) * (h + pad)))
        sheet.thumbnail((2400, 2400))
        sheet.save(os.path.join(pp, "contact.png"))
        print(f"{len(fs)} pages -> {pp}/p-NN.png, contact.png")
        return
    raster(pdf, os.path.join(pp, "hi"), 192)
    fs = sorted(glob.glob(os.path.join(pp, "hi-*.png")))
    names_f = os.path.join(d, "_names.json")
    names = json.load(open(names_f)) if os.path.exists(names_f) else [f"slide-{i:02d}" for i in range(1, len(fs) + 1)]
    pages = os.path.join(d, "pages")
    if os.path.isdir(pages):
        for f in glob.glob(os.path.join(pages, "*.png")):
            os.remove(f)
    os.makedirs(pages, exist_ok=True)
    outs = []
    for i, f in enumerate(fs, 1):
        nm = names[i - 1] if i - 1 < len(names) else f"slide-{i:02d}"
        im = Image.open(f).convert("RGB").resize((2560, 1440), Image.LANCZOS)
        o = os.path.join(pages, f"{i:02d}-{nm}.png")
        im.save(o, optimize=True)
        outs.append(o)
    pv_f = os.path.join(d, "_preview.json")
    pick = json.load(open(pv_f)) if os.path.exists(pv_f) else list(range(1, min(6, len(outs)) + 1))
    w, h, pad = 1280, 720, 24
    sheet = Image.new("RGB", (2 * w + 3 * pad, 3 * h + 4 * pad), (226, 229, 233))
    for k, i in enumerate(pick[:6]):
        im = Image.open(outs[i - 1]).resize((w, h), Image.LANCZOS)
        sheet.paste(im, (pad + (k % 2) * (w + pad), pad + (k // 2) * (h + pad)))
    sheet.save(os.path.join(d, "preview.png"), optimize=True)
    for f in fs:
        os.remove(f)
    print(f"final: {len(outs)} pages -> pages/, preview.png")


if __name__ == "__main__":
    main()
