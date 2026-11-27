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


def _pp_running():
    return subprocess.run(["pgrep", "-x", "Microsoft PowerPoint"], capture_output=True).returncode == 0


def _kill_pp():
    subprocess.run(["osascript", "-e", 'tell application "Microsoft PowerPoint" to quit saving no'], capture_output=True, timeout=30)
    for _ in range(10):
        if not _pp_running():
            break
        time.sleep(1)
    if _pp_running():
        subprocess.run(["pkill", "-9", "-x", "Microsoft PowerPoint"])
        time.sleep(3)
    for f in glob.glob(os.path.join(CONT, "~$*")):   # 강제 종료로 남은 잠금 파일
        try:
            os.remove(f)
        except OSError:
            pass


def _ensure_pp_ready(limit=120):
    """PowerPoint를 띄우고 AppleScript에 응답할 때까지 대기(열기 제한시간과 분리)."""
    if not _pp_running():
        subprocess.run(["open", "-g", "-a", "Microsoft PowerPoint"])
    t0 = time.time()
    while time.time() - t0 < limit:
        r = subprocess.run(["osascript", "-e", 'with timeout of 10 seconds\ntell application "Microsoft PowerPoint" to count presentations\nend timeout'],
                           capture_output=True, text=True)
        if r.returncode == 0:
            return True
        time.sleep(3)
    return False


def export_pdf(pptx, slug):
    """PowerPoint로 PDF 내보내기.
    - 매 렌더 고유 파일명(잠금 파일 충돌 방지), PowerPoint 기동 대기 후 열기 40초 제한.
    - 열기 시간 초과 → 깨끗이 재시작 후 1회 재시도 → 또 초과면 '복구 대화상자(XML 결함)'로 판정.
    """
    os.makedirs(CONT, exist_ok=True)
    tag = f"{slug}-{int(time.time())}"
    src = os.path.join(CONT, f"{tag}.pptx")
    out = os.path.join(CONT, f"{tag}.pdf")
    shutil.copy(pptx, src)
    script = f'''
tell application "Microsoft PowerPoint"
  with timeout of 40 seconds
    open (POSIX file "{src}")
  end timeout
end tell
delay 2
with timeout of 200 seconds
tell application "Microsoft PowerPoint"
  save active presentation in (POSIX file "{out}") as save as PDF
end tell
end timeout'''
    close_script = 'with timeout of 60 seconds\ntell application "Microsoft PowerPoint" to close active presentation saving no\nend timeout'

    def _wait_pdf(limit=75):
        """무거운 덱은 PDF 내보내기가 비동기로 늦게 끝난다 → 파일 크기가 안정될 때까지 대기 후 닫기."""
        t0, last = time.time(), -1
        while time.time() - t0 < limit:
            if os.path.exists(out):
                sz = os.path.getsize(out)
                if sz > 0 and sz == last:
                    return True
                last = sz
            time.sleep(2)
        return os.path.exists(out)

    with open(LOCK, "w") as lk:
        t0 = time.time()
        fcntl.flock(lk, fcntl.LOCK_EX)
        waited = time.time() - t0
        try:
            err, timeouts = "", 0
            for attempt in range(3):
                if not _ensure_pp_ready():
                    _kill_pp()
                    continue
                try:
                    r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=280)
                    err = r.stderr.strip()
                except subprocess.TimeoutExpired:
                    err = "osascript timeout"
                ok = _wait_pdf() if not err else os.path.exists(out)
                subprocess.run(["osascript", "-e", close_script], capture_output=True, text=True, timeout=90)
                if ok and os.path.exists(out):
                    break
                if not err:
                    timeouts += 1   # 저장은 '성공'인데 PDF 없음 = 열린 뒤 복구 경고가 뜬 경우
                    if timeouts >= 2:
                        _kill_pp()
                        sys.exit("REPAIR DIALOG(비동기): 파일은 열렸지만 PDF가 생성되지 않았다 — 열린 직후 '복구' 경고가 뜨는 XML 결함. 큐를 막지 않도록 중단한다.")
                is_to = ("-1712" in err) or ("timed out" in err) or ("시간 초과" in err) or (err == "osascript timeout")
                print(f"render attempt {attempt+1} failed: {err[:120]} → clean restart")
                _kill_pp()
                if is_to:
                    timeouts += 1
                    if timeouts >= 2:
                        sys.exit("REPAIR DIALOG: 깨끗한 재시작 후에도 열기가 40초를 넘겼다 — PowerPoint '복구' 대화상자(pptx XML 결함) 가능성이 높다. "
                                 "커스텀 XML(자유형·효과·전환·차트 dLbl·요소 순서)을 정적으로 점검하라.")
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
        sheet.thumbnail((1500, 1500))   # 검수용은 작게 — 이미지 토큰 절약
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
