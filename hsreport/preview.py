"""최신 HTML 리포트의 표지·요약 두 쪽을 캡처해 docs/preview.png(README·프로필 미리보기)를 만듭니다.

Pretendard가 실제로 적용된 화면일 때만 저장합니다. 폰트가 없으면 npm의 pretendard 패키지로 설치하고,
그래도 확인되지 않으면 기존 이미지를 그대로 두고 오류로 끝냅니다.
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tarfile
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "preview.png"
BACKGROUND = (233, 235, 239)


def ensure_pretendard() -> None:
    listed = subprocess.run(["fc-list"], capture_output=True, text=True).stdout
    if "Pretendard" in listed:
        return
    fonts = Path.home() / ".fonts"
    fonts.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["npm", "pack", "pretendard@1.3.9", "--silent"], cwd=tmp, check=True,
                       capture_output=True)
        archive = next(Path(tmp).glob("pretendard-*.tgz"))
        with tarfile.open(archive) as tar:
            members = [m for m in tar.getmembers()
                       if m.name.startswith("package/dist/public/static/Pretendard-") and m.name.endswith(".otf")]
            for member in members:
                member.name = Path(member.name).name
                tar.extract(member, fonts)
    subprocess.run(["fc-cache", "-f"], check=False, capture_output=True)


def latest_report() -> Path:
    pages = sorted((ROOT / "reports").glob("*/*/*_HS_Daily.html"))
    if not pages:
        raise SystemExit("reports/ 아래 HTML 리포트가 없습니다")
    return pages[-1]


def capture(page_path: Path, directory: Path) -> list[Path]:
    from playwright.sync_api import sync_playwright

    chrome = next((p for p in ("/usr/bin/google-chrome", shutil.which("chromium") or "",
                               shutil.which("chromium-browser") or "") if p and Path(p).exists()), None)
    with sync_playwright() as p:
        browser = p.chromium.launch(executable_path=chrome) if chrome else p.chromium.launch()
        tab = browser.new_page(viewport={"width": 900, "height": 1200}, device_scale_factor=2)
        tab.goto(page_path.as_uri())
        tab.wait_for_timeout(800)
        if not tab.evaluate("document.fonts.check('12px Pretendard')"):
            browser.close()
            raise SystemExit("Pretendard가 적용되지 않아 미리보기를 갱신하지 않았습니다")
        shots = []
        for index, element in enumerate(tab.query_selector_all(".page")[:2]):
            path = directory / f"page{index}.png"
            element.screenshot(path=str(path))
            shots.append(path)
        browser.close()
    return shots


def compose(shots: list[Path]) -> Image.Image:
    pages = [Image.open(path).convert("RGB") for path in shots]
    w, h = pages[0].size
    pad, gap = int(w * 0.06), int(w * 0.05)
    canvas = Image.new("RGB", (w * len(pages) + gap * (len(pages) - 1) + pad * 2, h + pad * 2), BACKGROUND)
    for index, page in enumerate(pages):
        x, y = pad + index * (w + gap), pad
        shadow = Image.new("RGBA", (w + 40, h + 40), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).rectangle((20, 24, w + 20, h + 24), fill=(0, 0, 0, 60))
        shadow = shadow.filter(ImageFilter.GaussianBlur(10))
        canvas.paste(shadow, (x - 20, y - 20), shadow)
        canvas.paste(page, (x, y))
    width = 1600
    return canvas.resize((width, int(canvas.height * width / canvas.width)), Image.LANCZOS)


def main() -> None:
    ensure_pretendard()
    report = latest_report()
    with tempfile.TemporaryDirectory() as tmp:
        image = compose(capture(report, Path(tmp)))
    OUT.parent.mkdir(exist_ok=True)
    temporary = OUT.with_suffix(".tmp.png")
    image.save(temporary, optimize=True)
    temporary.replace(OUT)
    print(f"{OUT.relative_to(ROOT)} ← {report.relative_to(ROOT)}")


if __name__ == "__main__":
    sys.exit(main())
