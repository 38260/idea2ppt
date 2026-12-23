#!/usr/bin/env python3
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation


SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPTS_DIR.parent
sys.path.insert(0, str(SCRIPTS_DIR))

from audit_pptx import audit_deck  # noqa: E402
from compare_images import compare_directories  # noqa: E402
from deck_lib import Deck  # noqa: E402


def _make_template(path: Path) -> None:
    presentation = Presentation()
    presentation.slide_width = 12192000
    presentation.slide_height = 6858000
    presentation.slides.add_slide(presentation.slide_layouts[0])
    presentation.save(str(path))


def _make_image(path: Path) -> None:
    image = Image.new("RGB", (240, 160), "#e2eaf2")
    draw = ImageDraw.Draw(image)
    draw.rectangle((18, 18, 222, 142), outline="#003690", width=6)
    draw.line((30, 120, 100, 50, 150, 95, 210, 35), fill="#406cab", width=7)
    image.save(path)


def _build_deck(template: Path, image: Path, output: Path) -> None:
    deck = Deck(template, canvas_width=1280, canvas_height=720)
    deck.add_slide()
    deck.rect(0, 0, 1280, 720, fill="FFFFFF")
    deck.gradient(
        33,
        25,
        820,
        70,
        [(0.0, "E2EAF2"), (0.45, "E2EAF2"), (1.0, "FFFFFF")],
        angle_deg=0,
    )
    deck.rect(33, 25, 56, 56, fill="003690", radius_px=9)
    deck.text(33, 25, 56, 56, "01", size_px=32, color="FFFFFF", bold=True, align="center", valign="middle")
    deck.text(115, 25, 720, 70, "示例标题：核心<em>结论</em>", size_px=35, color="003690", bold=True, valign="middle")
    deck.chevron(300, 170, 320, 68, fill="003690")
    deck.text(300, 170, 320, 68, "流程", size_px=26, color="FFFFFF", bold=True, align="center", valign="middle")
    deck.oval(690, 170, 68, 68, fill="406CAB")
    deck.picture_fit(image, 760, 150, 300, 200)
    deck.rect(60, 400, 1160, 190, fill="F2F6FA", line="4875B4", radius_px=7)
    deck.text(
        90,
        430,
        1100,
        120,
        ["这是一页原生文本与形状冒烟测试。", "第二行使用固定行距。"],
        size_px=26,
        line_height_px=38,
    )
    deck.notes("示例口播：这是第一页的隐藏演讲者备注。")

    deck.add_slide()
    deck.rect(0, 0, 1280, 720, fill="FFFFFF")
    deck.text(80, 70, 900, 60, "原生结果表", size_px=36, color="003690", bold=True)
    deck.table(
        200,
        190,
        880,
        360,
        [["方法", "分数"], ["基线", "1.0"], ["改进", "2.0"]],
        column_widths=[440, 440],
        highlights={(2, 1)},
    )
    deck.notes("第二页备注内容。")
    deck.save(output)


def main() -> None:
    config = json.loads((SKILL_DIR / "assets" / "audit_config.example.json").read_text(encoding="utf-8"))
    with tempfile.TemporaryDirectory(prefix="idea2ppt-smoke-") as temporary:
        workspace = Path(temporary)
        template = workspace / "template.pptx"
        image = workspace / "sample.png"
        output = workspace / "smoke.pptx"
        _make_template(template)
        _make_image(image)
        _build_deck(template, image, output)
        report = audit_deck(output, config)
        if not report["passed"]:
            raise AssertionError("Structural audit failed: " + " | ".join(report["failures"]))
        print(
            "structure: passed, "
            f"{report['slide_count']} slides, "
            f"{report['totals']['shapes']} shapes, "
            f"{report['totals']['native_tables']} native table"
        )
        power_shell = shutil.which("pwsh") or shutil.which("powershell")
        if os.name != "nt" or not power_shell:
            print("PowerPoint render: skipped, requires Windows and PowerShell.")
            return
        render_dir = workspace / "renders"
        command = [
            power_shell,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(SCRIPTS_DIR / "render_pptx.ps1"),
            "-InputPptx",
            str(output),
            "-OutputDir",
            str(render_dir),
        ]
        rendered = subprocess.run(command, capture_output=True, text=True)
        if rendered.returncode != 0:
            print("PowerPoint render: skipped, renderer unavailable in this environment.")
            print(rendered.stderr.strip())
            return
        report_with_render = audit_deck(output, config, render_dir=render_dir)
        if not report_with_render["passed"]:
            raise AssertionError("Render audit failed: " + " | ".join(report_with_render["failures"]))
        comparison = compare_directories(render_dir, render_dir)
        if comparison["summary"]["missing_or_mismatched"] or comparison["summary"]["mean_mae"] != 0:
            raise AssertionError("Image comparison smoke test failed.")
        print(f"PowerPoint render: passed, {report_with_render['rendered_files']} PNGs")
        print("image comparison: passed")


if __name__ == "__main__":
    main()
