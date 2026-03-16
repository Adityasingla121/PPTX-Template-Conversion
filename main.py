import argparse
import sys
from pathlib import Path

from src.extractor import extract_content
from src.analyzer import analyze_templates
from src.selector import select_template
from src.generator import generate_presentation


def parse_args():
    parser = argparse.ArgumentParser(description="PPTX content extraction and template-based generation")
    parser.add_argument("--input", required=True, help="Path to source PPTX")
    parser.add_argument("--templates", default="templates/", help="Folder of candidate template PPTX files")
    parser.add_argument("--output", default="output/final_presentation.pptx", help="Output PPTX path")
    parser.add_argument("--extracted-out", default="extracted.json", help="Where to save extracted JSON")
    parser.add_argument("--scores-out", default="template_scores.json", help="Where to save score breakdown")
    return parser.parse_args()


def main():
    args = parse_args()

    input_path     = Path(args.input)
    templates_dir  = Path(args.templates)
    output_path    = Path(args.output)
    extracted_path = Path(args.extracted_out)
    scores_path    = Path(args.scores_out)

    if not input_path.exists():
        print(f"Input file not found: {input_path}")
        sys.exit(1)

    if not templates_dir.exists() or not any(templates_dir.glob("*.pptx")):
        print(f"No .pptx templates found in: {templates_dir}")
        sys.exit(1)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    print(f"\nExtracting content from {input_path.name}...")
    slides = extract_content(input_path, output_json=extracted_path)
    print(f"  {len(slides)} slide(s) extracted → {extracted_path}")

    print(f"\nAnalyzing templates in {templates_dir}...")
    profiles = analyze_templates(templates_dir)

    print("\nScoring templates...")
    best_path, scores = select_template(slides, profiles, scores_output=scores_path)
    print(f"  Winner: {best_path.stem}")

    print(f"\nGenerating presentation...")
    generate_presentation(slides, best_path, output_path)
    print(f"  Saved → {output_path}\n")


if __name__ == "__main__":
    main()
