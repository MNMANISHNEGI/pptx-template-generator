import json
import os
from pathlib import Path

from extractor import extract_pptx_content
from generator import create_single_slide
from layout_selector import select_best_layout
from template_analyzer import analyze_template


INPUT = "input.pptx"
TEMPLATE = "template.pptx"
OUTPUT_DIR = "output"


def save_presentation(prs, output_path):
    candidate_paths = [Path(output_path)]
    output = Path(output_path)
    candidate_paths.extend(
        output.with_name(f"{output.stem}_{index}{output.suffix}")
        for index in range(1, 20)
    )

    for candidate_path in candidate_paths:
        try:
            prs.save(str(candidate_path))
            return str(candidate_path)
        except PermissionError:
            continue

    raise PermissionError(f"Could not save presentation to any output path based on {output_path}")


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    extracted = extract_pptx_content(INPUT)

    with open(os.path.join(OUTPUT_DIR, "content.json"), "w") as file_obj:
        json.dump(extracted, file_obj, indent=2)

    template_slides = analyze_template(TEMPLATE)
    prs = create_single_slide(
        TEMPLATE,
        extracted,
        template_slides,
        select_best_layout,
    )

    output_path = os.path.join(OUTPUT_DIR, "final_presentation.pptx")
    saved_path = save_presentation(prs, output_path)
    print("Done! Output saved at:", saved_path)


if __name__ == "__main__":
    main()
