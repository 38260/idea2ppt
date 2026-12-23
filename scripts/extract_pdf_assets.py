#!/usr/bin/env python3
from __future__ import annotations

import argparse
import io
import json
from pathlib import Path

import fitz
from PIL import Image


def _parse_box(value: str) -> tuple[float, float, float, float]:
    parts = [float(part.strip()) for part in value.split(",")]
    if len(parts) != 4:
        raise argparse.ArgumentTypeError("Expected four comma-separated numbers.")
    return parts[0], parts[1], parts[2], parts[3]


def list_images(pdf_path: Path, page_number: int | None) -> list[dict]:
    document = fitz.open(pdf_path)
    page_numbers = [page_number] if page_number is not None else list(range(1, len(document) + 1))
    results: list[dict] = []
    for current_page in page_numbers:
        page = document[current_page - 1]
        for image in page.get_images(full=True):
            xref = int(image[0])
            extracted = document.extract_image(xref)
            rects = page.get_image_rects(xref)
            results.append(
                {
                    "page": current_page,
                    "xref": xref,
                    "width": extracted.get("width"),
                    "height": extracted.get("height"),
                    "extension": extracted.get("ext"),
                    "colorspace": extracted.get("colorspace"),
                    "bbox_points": [[round(rect.x0, 2), round(rect.y0, 2), round(rect.x1, 2), round(rect.y1, 2)] for rect in rects],
                }
            )
    return results


def extract_image(
    pdf_path: Path,
    xref: int,
    output_path: Path,
    crop: tuple[float, float, float, float] | None = None,
) -> None:
    document = fitz.open(pdf_path)
    extracted = document.extract_image(xref)
    image = Image.open(io.BytesIO(extracted["image"])).convert("RGB")
    if crop is not None:
        image = image.crop(tuple(round(value) for value in crop))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(output_path)
    print(f"saved {output_path} {image.size[0]}x{image.size[1]}")


def render_region(
    pdf_path: Path,
    page_number: int,
    output_path: Path,
    clip: tuple[float, float, float, float] | None,
    zoom: float,
) -> None:
    document = fitz.open(pdf_path)
    page = document[page_number - 1]
    clip_rect = fitz.Rect(*clip) if clip is not None else None
    pixmap = page.get_pixmap(clip=clip_rect, matrix=fitz.Matrix(zoom, zoom), alpha=False)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    pixmap.save(output_path)
    print(f"saved {output_path} {pixmap.width}x{pixmap.height}")


def main() -> None:
    parser = argparse.ArgumentParser(description="List or extract raster assets from a PDF.")
    subparsers = parser.add_subparsers(dest="command", required=True)

    list_parser = subparsers.add_parser("list", help="List embedded images and their xrefs.")
    list_parser.add_argument("pdf", type=Path)
    list_parser.add_argument("--page", type=int)
    list_parser.add_argument("--json", type=Path, dest="json_path")

    image_parser = subparsers.add_parser("image", help="Extract an embedded image by xref.")
    image_parser.add_argument("pdf", type=Path)
    image_parser.add_argument("--xref", type=int, required=True)
    image_parser.add_argument("--out", type=Path, required=True)
    image_parser.add_argument("--crop", type=_parse_box, help="Native image pixels: x0,y0,x1,y1.")

    render_parser = subparsers.add_parser("render", help="Render a page or clipped region at a chosen zoom.")
    render_parser.add_argument("pdf", type=Path)
    render_parser.add_argument("--page", type=int, required=True)
    render_parser.add_argument("--out", type=Path, required=True)
    render_parser.add_argument("--clip", type=_parse_box, help="PDF points: x0,y0,x1,y1.")
    render_parser.add_argument("--zoom", type=float, default=3.0)

    arguments = parser.parse_args()
    if arguments.command == "list":
        results = list_images(arguments.pdf, arguments.page)
        rendered = json.dumps(results, ensure_ascii=False, indent=2)
        if arguments.json_path:
            arguments.json_path.parent.mkdir(parents=True, exist_ok=True)
            arguments.json_path.write_text(rendered + "\n", encoding="utf-8")
        print(rendered)
    elif arguments.command == "image":
        extract_image(arguments.pdf, arguments.xref, arguments.out, arguments.crop)
    elif arguments.command == "render":
        render_region(arguments.pdf, arguments.page, arguments.out, arguments.clip, arguments.zoom)


if __name__ == "__main__":
    main()
