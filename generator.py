from pptx import Presentation


def clean_text(value):
    return (value or "").replace("\x0b", " ").replace("\xa0", " ").strip()


def is_decorative_text(shape, text):
    if text.isdigit() and int(shape.width) < 500000:
        return True
    return False


def merge_content(extracted_data):
    merged = {
        "title": "",
        "body_items": [],
    }

    for slide in extracted_data:
        if not merged["title"] and slide["title"]:
            merged["title"] = slide["title"]

        merged["body_items"].extend(slide["body_items"])

    merged["body_items"].sort(key=lambda item: (item["top"], item["left"]))
    return merged


def remove_slide(prs, index):
    slide_id = prs.slides._sldIdLst[index]
    rel_id = slide_id.rId
    prs.part.drop_rel(rel_id)
    del prs.slides._sldIdLst[index]


def set_shape_text(shape, text):
    text = clean_text(text)
    text_frame = shape.text_frame

    if not text_frame.paragraphs:
        shape.text = text
        return

    first_paragraph = text_frame.paragraphs[0]
    if first_paragraph.runs:
        first_paragraph.runs[0].text = text
    else:
        first_paragraph.add_run().text = text

    for run in first_paragraph.runs[1:]:
        run.text = ""

    for paragraph in text_frame.paragraphs[1:]:
        for run in paragraph.runs:
            run.text = ""


def cluster_by_position(items, key, tolerance):
    groups = []

    for item in sorted(items, key=lambda current: current[key]):
        if not groups or abs(item[key] - groups[-1][0][key]) > tolerance:
            groups.append([item])
        else:
            groups[-1].append(item)

    return groups


def classify_text_items(items):
    if not items:
        return {"headers": [], "row_labels": [], "cells": []}

    top_groups = cluster_by_position(items, "top", 500000)
    headers = sorted(top_groups[0], key=lambda item: item["left"])
    remaining = [item for group in top_groups[1:] for item in group]

    if not remaining:
        return {"headers": headers, "row_labels": [], "cells": []}

    left_groups = cluster_by_position(remaining, "left", 700000)
    row_labels = sorted(left_groups[0], key=lambda item: item["top"])
    cells = [item for group in left_groups[1:] for item in group]

    cell_rows = cluster_by_position(cells, "top", 700000)
    ordered_cells = []
    for row in cell_rows:
        ordered_cells.extend(sorted(row, key=lambda item: item["left"]))

    return {
        "headers": headers,
        "row_labels": row_labels,
        "cells": ordered_cells,
    }


def create_single_slide(template_path, extracted_data, layouts_info, selector_fn):
    prs = Presentation(template_path)
    merged_content = merge_content(extracted_data)
    best_layout = selector_fn(layouts_info, merged_content)
    selected_index = best_layout["slide_index"]

    for index in range(len(prs.slides) - 1, -1, -1):
        if index != selected_index:
            remove_slide(prs, index)

    slide = prs.slides[0]
    title_shape = slide.shapes.title if slide.shapes.title else None

    if title_shape is not None and merged_content["title"]:
        set_shape_text(title_shape, merged_content["title"])

    body_shapes = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue

        text = clean_text(shape.text)
        if not text:
            continue

        if title_shape is not None and shape == title_shape:
            continue

        if is_decorative_text(shape, text):
            continue

        body_shapes.append(
            {
                "shape": shape,
                "text": text,
                "left": int(shape.left),
                "top": int(shape.top),
                "width": int(shape.width),
                "height": int(shape.height),
            }
        )

    template_groups = classify_text_items(body_shapes)
    content_groups = classify_text_items(merged_content["body_items"])

    for template_item, content_item in zip(template_groups["headers"], content_groups["headers"]):
        set_shape_text(template_item["shape"], content_item["text"])

    for template_item, content_item in zip(template_groups["row_labels"], content_groups["row_labels"]):
        set_shape_text(template_item["shape"], content_item["text"])

    for template_item, content_item in zip(template_groups["cells"], content_groups["cells"]):
        set_shape_text(template_item["shape"], content_item["text"])

    used_shapes = (
        [item["shape"] for item in template_groups["headers"][: len(content_groups["headers"])]]
        + [item["shape"] for item in template_groups["row_labels"][: len(content_groups["row_labels"])]]
        + [item["shape"] for item in template_groups["cells"][: len(content_groups["cells"])]]
    )

    for template_item in body_shapes:
        if template_item["shape"] not in used_shapes:
            set_shape_text(template_item["shape"], "")

    return prs
