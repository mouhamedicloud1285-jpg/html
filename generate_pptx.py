#!/usr/bin/env python3
"""
CLI entry point for the PPTX Agent Builder.

Usage:
  python generate_pptx.py "Your topic" [--palette savanna] [--slides 10]
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Cm

from palettes import PALETTES, auto_select_palette
from shapes import build_slide
from content_generator import generate_content


def slugify(text: str) -> str:
    text = text.lower()
    text = re.sub(r"[^\w\s-]", "", text)
    text = re.sub(r"[\s_]+", "-", text)
    text = re.sub(r"-+", "-", text)
    return text.strip("-")[:80]


def make_presentation(data: dict, palette_name: str) -> Presentation:
    pal = PALETTES[palette_name]

    prs = Presentation()
    prs.slide_width = Cm(25.4)
    prs.slide_height = Cm(14.29)

    blank_layout = prs.slide_layouts[6]  # completely blank layout

    for slide_data in data.get("slides", []):
        slide = prs.slides.add_slide(blank_layout)
        try:
            build_slide(slide, pal, slide_data)
        except Exception as e:
            print(f"  Warning: slide {slide_data.get('index', '?')} "
                  f"(archetype {slide_data.get('archetype', '?')}) "
                  f"render error: {e}", file=sys.stderr)

    return prs


def main():
    parser = argparse.ArgumentParser(description="Generate a PowerPoint from a topic.")
    parser.add_argument("topic", help="Presentation topic")
    parser.add_argument("--palette",
                        choices=list(PALETTES.keys()),
                        default=None,
                        help="Colour palette (auto-selected if omitted)")
    parser.add_argument("--slides", type=int, default=10,
                        help="Number of slides (6–15, default 10)")
    parser.add_argument("--dump-json", action="store_true",
                        help="Also save the raw JSON to output/")
    parser.add_argument("--json-file", default=None,
                        help="Skip API call — load content from this JSON file instead")
    args = parser.parse_args()

    slide_count = max(6, min(15, args.slides))
    topic = args.topic

    print(f"Topic: {topic}")
    print(f"Slides: {slide_count}")

    # ── palette ──────────────────────────────────────────────────────────────
    if args.palette:
        palette_name = args.palette
        palette_hint = args.palette
    else:
        palette_name = auto_select_palette(topic)
        palette_hint = None
    print(f"Palette: {palette_name}")

    # ── generate content ─────────────────────────────────────────────────────
    if args.json_file:
        print(f"Loading content from {args.json_file}…")
        data = json.loads(Path(args.json_file).read_text())
    else:
        print("Generating content via Anthropic API…")
        data = generate_content(topic, slide_count=slide_count, palette_hint=palette_hint)

    # honour the palette the model chose if we didn't force one
    if not args.palette:
        model_palette = (data.get("palette") or "").lower()
        if model_palette in PALETTES:
            palette_name = model_palette
            print(f"Model selected palette: {palette_name}")

    archetypes = [s.get("archetype", "?") for s in data.get("slides", [])]
    print(f"Archetypes: {archetypes}")

    # ── build pptx ───────────────────────────────────────────────────────────
    print("Rendering slides…")
    prs = make_presentation(data, palette_name)

    # ── save ─────────────────────────────────────────────────────────────────
    out_dir = Path("output")
    out_dir.mkdir(exist_ok=True)

    slug = slugify(topic)
    out_path = out_dir / f"{slug}.pptx"
    prs.save(out_path)
    print(f"Saved: {out_path}")

    if args.dump_json:
        json_path = out_dir / f"{slug}.json"
        json_path.write_text(json.dumps(data, indent=2, ensure_ascii=False))
        print(f"JSON:  {json_path}")

    return str(out_path)


if __name__ == "__main__":
    main()
