"""Renders animated HTML (a page that defines render(t)) to an optimized GIF via ffmpeg."""
import pathlib, shutil, subprocess, sys, tempfile
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).parent
sys.path.insert(0, str(HERE))
import ko_util
KO = "--ko" in sys.argv   # --ko: flow only -> flow.ko.gif (Korean text from ko_texts.py)
SUF = ".ko" if KO else ""
GIFS = {"flow": (960, 540, 9.0), "terminal": (960, 600, 16.0)}
FPS = 15
FFMPEG = shutil.which("ffmpeg") or "ffmpeg"

def make(name):
    w, h, dur = GIFS[name]
    with tempfile.TemporaryDirectory() as tmp, sync_playwright() as p:
        b = p.chromium.launch(); page = b.new_page(viewport={"width": w, "height": h}, device_scale_factor=1)
        src = HERE / f"{name}.html"
        if KO:
            import ko_texts
            src = HERE / f"_{name}.ko.html"
            src.write_text(ko_util.localize((HERE / f"{name}.html").read_text(encoding="utf-8"), ko_texts.PAIRS[name]), encoding="utf-8")
        page.goto(src.as_uri()); page.wait_for_load_state("networkidle"); page.evaluate("document.fonts.ready")
        for i in range(int(dur * FPS)):
            page.evaluate(f"render({i / FPS})")
            page.screenshot(path=f"{tmp}/f{i:04d}.png")
        b.close()
        out = HERE.parent / f"{name}{SUF}.gif"
        subprocess.run([FFMPEG, "-y", "-loglevel", "error", "-framerate", str(FPS), "-i", f"{tmp}/f%04d.png",
                        "-vf", "split[a][b];[a]palettegen=max_colors=192:stats_mode=diff[p];[b][p]paletteuse=dither=sierra2_4a:diff_mode=rectangle",
                        "-loop", "0", str(out)], check=True)
        if KO:
            src.unlink(); (HERE / ko_util.CSS).unlink(missing_ok=True)
        print("wrote", out, out.stat().st_size // 1024, "KB")

if __name__ == "__main__":
    for n in [a for a in sys.argv[1:] if a != "--ko"] or (["flow"] if KO else GIFS):
        make(n)
