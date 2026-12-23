#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops


def _reference_for(actual_file: Path, reference_dir: Path) -> Path | None:
    same_name = reference_dir / actual_file.name
    if same_name.exists():
        return same_name
    match = re.search(r"(\d+)$", actual_file.stem)
    if match:
        number = int(match.group(1))
        candidate = reference_dir / f"{number:02d}.png"
        if candidate.exists():
            return candidate
    return None


def compare_directories(
    actual_dir: Path,
    reference_dir: Path,
    diff_dir: Path | None = None,
    near_threshold: int = 8,
) -> dict:
    actual_files = sorted(actual_dir.glob("*.png"), key=lambda path: [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", path.stem)])
    if not actual_files:
        raise FileNotFoundError(f"No PNG files found in {actual_dir}")
    results = []
    for actual_file in actual_files:
        reference_file = _reference_for(actual_file, reference_dir)
        if reference_file is None:
            results.append({"actual": actual_file.name, "reference": None, "status": "missing_reference"})
            continue
        actual_image = Image.open(actual_file).convert("RGB")
        reference_image = Image.open(reference_file).convert("RGB")
        if actual_image.size != reference_image.size:
            results.append(
                {
                    "actual": actual_file.name,
                    "reference": reference_file.name,
                    "status": "size_mismatch",
                    "actual_size": list(actual_image.size),
                    "reference_size": list(reference_image.size),
                }
            )
            continue
        actual_pixels = np.asarray(actual_image, dtype=np.int16)
        reference_pixels = np.asarray(reference_image, dtype=np.int16)
        absolute = np.abs(actual_pixels - reference_pixels)
        maximum = absolute.max(axis=2)
        result = {
            "actual": actual_file.name,
            "reference": reference_file.name,
            "status": "ok",
            "size": list(actual_image.size),
            "mae": round(float(absolute.mean()), 4),
            "exact_fraction": round(float((maximum == 0).mean()), 6),
            "near_fraction": round(float((maximum <= near_threshold).mean()), 6),
        }
        results.append(result)
        if diff_dir is not None:
            diff_dir.mkdir(parents=True, exist_ok=True)
            difference = ImageChops.difference(actual_image, reference_image)
            difference = difference.point(lambda value: min(255, value * 3))
            difference.save(diff_dir / actual_file.name)
    valid = [item for item in results if item["status"] == "ok"]
    summary = {
        "pairs_compared": len(valid),
        "missing_or_mismatched": len(results) - len(valid),
        "mean_mae": round(float(np.mean([item["mae"] for item in valid])), 4) if valid else None,
        "max_mae": max((item["mae"] for item in valid), default=None),
    }
    return {"summary": summary, "results": results}


def main() -> None:
    parser = argparse.ArgumentParser(description="Compare rendered slide PNGs with reference PNGs.")
    parser.add_argument("--actual-dir", type=Path, required=True)
    parser.add_argument("--reference-dir", type=Path, required=True)
    parser.add_argument("--json", type=Path, dest="json_path")
    parser.add_argument("--diff-dir", type=Path)
    parser.add_argument("--near-threshold", type=int, default=8)
    arguments = parser.parse_args()
    report = compare_directories(
        arguments.actual_dir,
        arguments.reference_dir,
        arguments.diff_dir,
        arguments.near_threshold,
    )
    rendered = json.dumps(report, ensure_ascii=False, indent=2)
    if arguments.json_path:
        arguments.json_path.parent.mkdir(parents=True, exist_ok=True)
        arguments.json_path.write_text(rendered + "\n", encoding="utf-8")
    print(rendered)
    if report["summary"]["missing_or_mismatched"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
