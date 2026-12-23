#!/usr/bin/env python3
from __future__ import annotations

import argparse
import hashlib
import json
import zipfile
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from compare_images import compare_directories


def _iter_run_fonts(frame):
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            if run.text.strip():
                yield run


def audit_deck(
    pptx_path: Path,
    config: dict,
    render_dir: Path | None = None,
    reference_dir: Path | None = None,
) -> dict:
    failures: list[str] = []
    warnings: list[str] = []
    report: dict = {
        "file": str(pptx_path.resolve()),
        "sha256": hashlib.sha256(pptx_path.read_bytes()).hexdigest(),
        "passed": False,
        "failures": failures,
        "warnings": warnings,
    }
    try:
        with zipfile.ZipFile(pptx_path) as archive:
            integrity = archive.testzip() is None
    except zipfile.BadZipFile:
        integrity = False
    if not integrity:
        failures.append("PPTX ZIP package failed integrity check.")
        return report
    presentation = Presentation(str(pptx_path))
    slide_count = len(presentation.slides)
    report["slide_count"] = slide_count
    report["slide_size_emu"] = [int(presentation.slide_width), int(presentation.slide_height)]
    if config.get("slide_count") is not None and slide_count != config["slide_count"]:
        failures.append(f"Expected {config['slide_count']} slides, found {slide_count}.")
    expected_size = config.get("slide_size_emu")
    if expected_size is not None and [int(presentation.slide_width), int(presentation.slide_height)] != list(expected_size):
        failures.append(f"Expected slide size {expected_size}, found {report['slide_size_emu']}.")
    tolerance = int(config.get("bounds_tolerance_emu", 12700))
    expected_font = config.get("font")
    forbidden = config.get("forbidden_markers", ["XXXX", "请插入图片", "<em>", "</em>"])
    slide_rules = {int(rule["index"]): rule for rule in config.get("slides", [])}
    totals = {
        "shapes": 0,
        "native_text_boxes": 0,
        "pictures": 0,
        "native_tables": 0,
        "notes": 0,
    }
    slide_reports = []
    for index, slide in enumerate(presentation.slides, 1):
        text_values: list[str] = []
        text_box_count = 0
        picture_count = 0
        tables: list[list[list[str]]] = []
        out_of_bounds: list[dict] = []
        missing_fonts: list[dict] = []
        for shape in slide.shapes:
            totals["shapes"] += 1
            if (
                shape.left < -tolerance
                or shape.top < -tolerance
                or shape.left + shape.width > presentation.slide_width + tolerance
                or shape.top + shape.height > presentation.slide_height + tolerance
            ):
                out_of_bounds.append(
                    {
                        "name": shape.name,
                        "left_emu": int(shape.left),
                        "top_emu": int(shape.top),
                        "right_emu": int(shape.left + shape.width),
                        "bottom_emu": int(shape.top + shape.height),
                    }
                )
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                picture_count += 1
            if shape.has_text_frame and shape.text.strip():
                text_box_count += 1
                text_values.append(shape.text.strip())
                if expected_font:
                    for run in _iter_run_fonts(shape.text_frame):
                        if run.font.name != expected_font or run.font.size is None:
                            missing_fonts.append(
                                {"shape": shape.name, "text": run.text[:30], "font": run.font.name, "size_pt": None if run.font.size is None else round(run.font.size.pt, 2)}
                            )
            if shape.has_table:
                table_data = [[cell.text for cell in row.cells] for row in shape.table.rows]
                tables.append(table_data)
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            text_values.append(cell.text.strip())
                        if expected_font:
                            for run in _iter_run_fonts(cell.text_frame):
                                if run.font.name != expected_font or run.font.size is None:
                                    missing_fonts.append(
                                        {"shape": shape.name, "text": run.text[:30], "font": run.font.name, "size_pt": None if run.font.size is None else round(run.font.size.pt, 2)}
                                    )
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if notes:
            totals["notes"] += 1
        joined_text = "\n".join(text_values)
        for marker in forbidden:
            if marker in joined_text or marker in notes:
                failures.append(f"Slide {index:02d} contains forbidden marker: {marker!r}.")
        if out_of_bounds:
            failures.append(f"Slide {index:02d} has {len(out_of_bounds)} shapes outside slide bounds.")
        if missing_fonts:
            failures.append(f"Slide {index:02d} has {len(missing_fonts)} runs without the expected font or explicit size.")
        rule = slide_rules.get(index, {})
        for required_text in rule.get("required_text", []):
            if required_text not in joined_text:
                failures.append(f"Slide {index:02d} is missing required text: {required_text!r}.")
        if rule.get("native_tables") is not None and len(tables) != rule["native_tables"]:
            failures.append(f"Slide {index:02d} expected {rule['native_tables']} native tables, found {len(tables)}.")
        for table_index, expected_table in enumerate(rule.get("tables", [])):
            if table_index >= len(tables) or tables[table_index] != expected_table.get("data"):
                failures.append(f"Slide {index:02d} table {table_index + 1} does not match expected data.")
        if rule.get("min_text_boxes") is not None and text_box_count < rule["min_text_boxes"]:
            failures.append(f"Slide {index:02d} expected at least {rule['min_text_boxes']} text boxes, found {text_box_count}.")
        if rule.get("notes_min_chars") is not None and len(notes) < rule["notes_min_chars"]:
            failures.append(f"Slide {index:02d} note is shorter than {rule['notes_min_chars']} characters.")
        for phrase in rule.get("notes_contains", []):
            if phrase not in notes:
                failures.append(f"Slide {index:02d} notes are missing required phrase: {phrase!r}.")
        if (config.get("notes_required") or rule.get("notes_required")) and not notes:
            failures.append(f"Slide {index:02d} has no speaker note.")
        totals["native_text_boxes"] += text_box_count
        totals["pictures"] += picture_count
        totals["native_tables"] += len(tables)
        slide_reports.append(
            {
                "index": index,
                "shapes": len(slide.shapes),
                "native_text_boxes": text_box_count,
                "pictures": picture_count,
                "native_tables": len(tables),
                "note_chars": len(notes),
                "out_of_bounds": out_of_bounds,
                "missing_fonts": missing_fonts,
            }
        )
    report["totals"] = totals
    report["slides"] = slide_reports
    for total_key in ("native_text_boxes", "pictures", "native_tables"):
        minimum_key = f"min_total_{total_key}"
        if config.get(minimum_key) is not None and totals[total_key] < config[minimum_key]:
            failures.append(f"Expected at least {config[minimum_key]} {total_key}, found {totals[total_key]}.")
    if config.get("min_total_shapes") is not None and totals["shapes"] < config["min_total_shapes"]:
        failures.append(f"Expected at least {config['min_total_shapes']} shapes, found {totals['shapes']}.")
    if render_dir is not None:
        rendered_files = sorted(render_dir.glob("slide*.png"))
        report["rendered_files"] = len(rendered_files)
        if len(rendered_files) != slide_count:
            failures.append(f"Expected {slide_count} rendered PNGs, found {len(rendered_files)} in {render_dir}.")
        expected_render_size = config.get("render_size", [1920, 1080])
        render_sizes = {}
        for rendered_file in rendered_files:
            with Image.open(rendered_file) as image:
                render_sizes[rendered_file.name] = list(image.size)
                if expected_render_size is not None and list(image.size) != list(expected_render_size):
                    failures.append(f"Rendered {rendered_file.name} size is {list(image.size)}, expected {expected_render_size}.")
        report["render_sizes"] = render_sizes
    if render_dir is not None and reference_dir is not None:
        comparison = compare_directories(render_dir, reference_dir)
        report["comparison"] = comparison
        if comparison["summary"]["missing_or_mismatched"]:
            failures.append("Some rendered slides are missing a matching reference or have different dimensions.")
    report["passed"] = not failures
    return report


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit PPTX structure, editability, notes, bounds and renders.")
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--config", type=Path)
    parser.add_argument("--render-dir", type=Path)
    parser.add_argument("--reference-dir", type=Path)
    parser.add_argument("--json", type=Path, dest="json_path")
    arguments = parser.parse_args()
    config = json.loads(arguments.config.read_text(encoding="utf-8")) if arguments.config else {}
    report = audit_deck(arguments.pptx, config, arguments.render_dir, arguments.reference_dir)
    rendered = json.dumps(report, ensure_ascii=False, indent=2)
    if arguments.json_path:
        arguments.json_path.parent.mkdir(parents=True, exist_ok=True)
        arguments.json_path.write_text(rendered + "\n", encoding="utf-8")
    print(rendered)
    if not report["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
