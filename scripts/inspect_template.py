#!/usr/bin/env python3
from __future__ import annotations

import argparse
import hashlib
import json
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree
from pptx import Presentation


NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def _shape_type_name(shape) -> str:
    shape_type = shape.shape_type
    return getattr(shape_type, "name", str(shape_type))


def inspect_presentation(path: Path, export_media: Path | None = None) -> dict:
    presentation = Presentation(str(path))
    width_emu = int(presentation.slide_width)
    height_emu = int(presentation.slide_height)
    info: dict = {
        "file": str(path.resolve()),
        "bytes": path.stat().st_size,
        "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
        "slide_count": len(presentation.slides),
        "slide_width_emu": width_emu,
        "slide_height_emu": height_emu,
        "slide_width_pt": round(width_emu / 12700, 3),
        "slide_height_pt": round(height_emu / 12700, 3),
        "aspect_ratio": round(width_emu / height_emu, 6),
        "layouts": [],
        "slides": [],
        "media": [],
        "fonts": {},
        "colors": {},
    }
    for master in presentation.slide_masters:
        for index, layout in enumerate(master.slide_layouts):
            info["layouts"].append(
                {
                    "index": index,
                    "name": layout.name,
                    "placeholder_count": len(layout.placeholders),
                    "shape_count": len(layout.shapes),
                }
            )
    for index, slide in enumerate(presentation.slides, 1):
        shape_types = Counter(_shape_type_name(shape) for shape in slide.shapes)
        text_excerpts = [
            shape.text.strip().replace("\n", " ")[:100]
            for shape in slide.shapes
            if shape.has_text_frame and shape.text.strip()
        ]
        info["slides"].append(
            {
                "index": index,
                "shape_count": len(slide.shapes),
                "shape_types": dict(sorted(shape_types.items())),
                "text_excerpts": text_excerpts[:4],
            }
        )
    with zipfile.ZipFile(path) as archive:
        bad_member = archive.testzip()
        info["zip_integrity"] = bad_member is None
        font_counts: Counter[str] = Counter()
        color_counts: Counter[str] = Counter()
        for member in archive.namelist():
            if not member.endswith(".xml"):
                continue
            if not (
                member.startswith("ppt/slides/")
                or member.startswith("ppt/slideLayouts/")
                or member.startswith("ppt/slideMasters/")
                or member.startswith("ppt/theme/")
            ):
                continue
            try:
                root = etree.fromstring(archive.read(member))
            except etree.XMLSyntaxError:
                continue
            for element in root.xpath(".//a:latin | .//a:ea | .//a:cs", namespaces=NS):
                typeface = element.get("typeface")
                if typeface and not typeface.startswith("+"):
                    font_counts[typeface] += 1
            for element in root.xpath(".//a:srgbClr", namespaces=NS):
                value = element.get("val")
                if value:
                    color_counts[value.upper()] += 1
        info["fonts"] = dict(font_counts.most_common())
        info["colors"] = dict(color_counts.most_common(24))
        for member in archive.namelist():
            if not member.startswith("ppt/media/") or member.endswith("/"):
                continue
            payload = archive.read(member)
            item = {
                "member": member,
                "name": Path(member).name,
                "bytes": len(payload),
                "sha256": hashlib.sha256(payload).hexdigest(),
            }
            info["media"].append(item)
            if export_media is not None:
                export_media.mkdir(parents=True, exist_ok=True)
                safe_name = Path(member).name
                (export_media / safe_name).write_bytes(payload)
    return info


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect a PPTX template and optionally export its media.")
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--json", type=Path, dest="json_path")
    parser.add_argument("--export-media", type=Path)
    arguments = parser.parse_args()
    info = inspect_presentation(arguments.pptx, arguments.export_media)
    rendered = json.dumps(info, ensure_ascii=False, indent=2)
    if arguments.json_path:
        arguments.json_path.parent.mkdir(parents=True, exist_ok=True)
        arguments.json_path.write_text(rendered + "\n", encoding="utf-8")
    print(rendered)


if __name__ == "__main__":
    main()
