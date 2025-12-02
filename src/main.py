# src/main.py

import argparse
import glob
import json
import os
from pathlib import Path
from typing import Dict, Any, List

from .ppt_generator import build_presentation_from_text_and_images

def load_outline(outline_path: str) -> Dict[str, Any]:
    with open(outline_path, "r", encoding="utf-8") as f:
        return json.load(f)

def collect_images(images_dir: str) -> List[str]:
    patterns = ["*.png", "*.jpg", "*.jpeg"]
    paths = []
    for p in patterns:
        paths.extend(glob.glob(os.path.join(images_dir, p)))
    return sorted(paths)

def main():
    parser = argparse.ArgumentParser(description="Create a PPT from text outline and images.")
    parser.add_argument("--images-dir", type=str, default="images", help="Directory of input images.")
    parser.add_argument("--outline", type=str, required=True, help="Path to outline JSON file.")
    parser.add_argument("--output", type=str, default="output/presentation.pptx", help="Output PPTX path.")
    parser.add_argument("--template", type=str, default=None, help="Optional PPTX template path.")
    parser.add_argument("--no-images", action="store_true", help="Create text-only slides without images.")
    args = parser.parse_args()

    images = collect_images(args.images_dir) if not args.no_images else []
    if not images and not args.no_images:
        raise SystemExit(f"No images found in {args.images_dir}")

    outline = load_outline(args.outline)

    out_path = build_presentation_from_text_and_images(
        image_paths=images,
        outline=outline,
        output_path=args.output,
        template_path=args.template,
        include_images=not args.no_images,
    )
    print(f"Created presentation at: {out_path}")

if __name__ == "__main__":
    main()
