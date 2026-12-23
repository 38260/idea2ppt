#!/usr/bin/env python3
from __future__ import annotations

import argparse
import shutil
import subprocess
from pathlib import Path


def _browser_candidates() -> list[str]:
    candidates: list[str] = []
    for executable in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge"):
        found = shutil.which(executable)
        if found:
            candidates.append(found)
    fixed_paths = [
        "C:/Program Files/Google/Chrome/Application/chrome.exe",
        "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
        "C:/Program Files/Microsoft/Edge/Application/msedge.exe",
        "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    ]
    for candidate in fixed_paths:
        if Path(candidate).exists() and candidate not in candidates:
            candidates.append(candidate)
    return candidates


def _render_with_playwright(files: list[Path], output_dir: Path, width: int, height: int, scale: float) -> bool:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return False
    with sync_playwright() as playwright:
        browser = None
        errors: list[str] = []
        for launch_options in ({"channel": "chrome", "headless": True}, {"headless": True}):
            try:
                browser = playwright.chromium.launch(**launch_options)
                break
            except Exception as error:
                errors.append(str(error))
        if browser is None:
            raise RuntimeError("Playwright could not launch Chrome or bundled Chromium. " + " | ".join(errors))
        try:
            context = browser.new_context(
                viewport={"width": width, "height": height},
                device_scale_factor=scale,
            )
            for html_file in files:
                page = context.new_page()
                page.goto(html_file.resolve().as_uri(), wait_until="load")
                page.evaluate("() => document.fonts.ready")
                failed_images = page.evaluate(
                    "() => Array.from(document.images).filter(img => !img.complete || img.naturalWidth === 0).map(img => img.src)"
                )
                if failed_images:
                    raise RuntimeError(f"Unloaded images in {html_file.name}: {failed_images}")
                page.screenshot(path=str(output_dir / f"{html_file.stem}.png"), full_page=False)
                page.close()
        finally:
            browser.close()
    return True


def _render_with_cli(files: list[Path], output_dir: Path, width: int, height: int, scale: float) -> None:
    candidates = _browser_candidates()
    if not candidates:
        raise RuntimeError("No Playwright Python package and no Chrome/Edge executable were found.")
    browser = candidates[0]
    for html_file in files:
        output = output_dir / f"{html_file.stem}.png"
        command = [
            browser,
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            "--allow-file-access-from-files",
            f"--force-device-scale-factor={scale}",
            f"--window-size={width},{height}",
            f"--screenshot={output}",
            html_file.resolve().as_uri(),
        ]
        result = subprocess.run(command, capture_output=True, text=True)
        if result.returncode != 0 or not output.exists():
            raise RuntimeError(f"Browser screenshot failed for {html_file.name}: {result.stderr}")


def _make_contact_sheet(output_dir: Path, files: list[Path], target: Path, columns: int = 3) -> None:
    from PIL import Image, ImageDraw

    images = [Image.open(output_dir / f"{html_file.stem}.png").convert("RGB") for html_file in files]
    cell_width = 640
    cell_height = 360
    margin = 20
    label_height = 35
    rows = (len(images) + columns - 1) // columns
    sheet_width = columns * cell_width + (columns + 1) * margin
    sheet_height = rows * (cell_height + label_height) + (rows + 1) * margin
    sheet = Image.new("RGB", (sheet_width, sheet_height), "#D6DFE9")
    draw = ImageDraw.Draw(sheet)
    for index, (html_file, image) in enumerate(zip(files, images)):
        thumbnail = image.resize((cell_width, cell_height), Image.Resampling.LANCZOS)
        left = margin + (index % columns) * (cell_width + margin)
        top = margin + (index // columns) * (cell_height + label_height + margin)
        sheet.paste(thumbnail, (left, top))
        draw.text((left + 4, top + cell_height + 8), html_file.stem, fill="#003690")
    target.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(target)


def main() -> None:
    parser = argparse.ArgumentParser(description="Render one HTML file per slide as PNG previews.")
    parser.add_argument("--html-dir", type=Path, required=True)
    parser.add_argument("--out-dir", type=Path, required=True)
    parser.add_argument("--width", type=int, default=1280)
    parser.add_argument("--height", type=int, default=720)
    parser.add_argument("--scale", type=float, default=1.5)
    parser.add_argument("--pattern", default="*.html")
    parser.add_argument("--contact-sheet", type=Path)
    arguments = parser.parse_args()
    files = sorted(arguments.html_dir.glob(arguments.pattern))
    if not files:
        raise SystemExit(f"No HTML files found in {arguments.html_dir}")
    arguments.out_dir.mkdir(parents=True, exist_ok=True)
    if _render_with_playwright(files, arguments.out_dir, arguments.width, arguments.height, arguments.scale):
        engine = "Playwright"
    else:
        _render_with_cli(files, arguments.out_dir, arguments.width, arguments.height, arguments.scale)
        engine = "Chrome/Edge CLI"
    for html_file in files:
        output = arguments.out_dir / f"{html_file.stem}.png"
        if not output.exists():
            raise RuntimeError(f"Missing expected screenshot: {output}")
        print(f"{html_file.name} -> {output}")
    if arguments.contact_sheet:
        _make_contact_sheet(arguments.out_dir, files, arguments.contact_sheet)
        print(f"contact sheet -> {arguments.contact_sheet}")
    print(f"rendered {len(files)} previews with {engine}")


if __name__ == "__main__":
    main()
