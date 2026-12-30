"""Module 4a: Extract scenario operation figures (fig3_10..fig3_15) from briefing PPTX files."""
from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from .config import BRIEFING_DIR, FIGURES_DIR

PPTX_FIG_MAP = [
    ("第1報", "fig3_10.png"),
    ("第2報", "fig3_11.png"),
    ("第3報", "fig3_12.png"),
    ("第4報", "fig3_13.png"),
    ("第5報", "fig3_14.png"),
    ("第6報", "fig3_15.png"),
]


def _find_scenario_png_in_pptx(pptx_path: Path) -> bytes:
    """Locate the slide containing '情境' with a PNG image and return its raw bytes."""
    with zipfile.ZipFile(pptx_path, "r") as zf:
        slide_names = sorted(
            n for n in zf.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")
        )
        for slide_name in slide_names:
            text = "".join(ET.fromstring(zf.read(slide_name)).itertext())
            if "情境" not in text:
                continue
            rels_name = slide_name.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            if rels_name not in zf.namelist():
                continue
            rels_root = ET.fromstring(zf.read(rels_name))
            png_targets = []
            for rel in rels_root:
                target = rel.attrib.get("Target", "")
                if target.lower().endswith(".png") and "media/" in target:
                    media_path = "ppt/" + target.lstrip("../")
                    if media_path in zf.namelist():
                        png_targets.append(media_path)
            if len(png_targets) == 1:
                return zf.read(png_targets[0])
            if png_targets:
                # Pick largest PNG if multiple exist on the slide
                best = max(png_targets, key=lambda m: zf.getinfo(m).file_size)
                return zf.read(best)
    raise FileNotFoundError(f"No '情境' slide with PNG image found in {pptx_path}")


def extract_all_briefing_figures(
    briefing_dir: Path = BRIEFING_DIR,
    out_dir: Path = FIGURES_DIR,
) -> list[Path]:
    """Extract fig3_10.png .. fig3_15.png from 第1報..第6報 PPTX files."""
    out_dir.mkdir(parents=True, exist_ok=True)
    extracted: list[Path] = []
    pptx_files = sorted(briefing_dir.glob("*.pptx"))

    for prefix, out_name in PPTX_FIG_MAP:
        matches = [p for p in pptx_files if p.name.startswith(prefix)]
        if not matches:
            raise FileNotFoundError(f"Missing PPTX starting with '{prefix}' in {briefing_dir}")
        img_bytes = _find_scenario_png_in_pptx(matches[0])
        out_path = out_dir / out_name
        out_path.write_bytes(img_bytes)
        extracted.append(out_path)
    return extracted


if __name__ == "__main__":
    paths = extract_all_briefing_figures()
    for p in paths:
        print(f"Extracted: {p} ({p.stat().st_size} bytes)")
