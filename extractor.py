from pptx import Presentation


def clean_text(value):
    return (value or "").replace("\x0b", " ").replace("\xa0", " ").strip()


def extract_pptx_content(file_path):
    prs = Presentation(file_path)
    slides_data = []

    for slide_idx, slide in enumerate(prs.slides):
        title_shape = slide.shapes.title if slide.shapes.title else None
        slide_data = {
            "slide_index": slide_idx,
            "title": "",
            "body_items": [],
            "raw_shapes": [],
        }

        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue

            text = clean_text(shape.text)
            if not text:
                continue

            shape_info = {
                "text": text,
                "left": int(shape.left),
                "top": int(shape.top),
                "width": int(shape.width),
                "height": int(shape.height),
            }
            slide_data["raw_shapes"].append(shape_info)

            if title_shape is not None and shape == title_shape:
                slide_data["title"] = text
            else:
                slide_data["body_items"].append(shape_info)

        slide_data["body_items"].sort(key=lambda item: (item["top"], item["left"]))
        slide_data["raw_shapes"].sort(key=lambda item: (item["top"], item["left"]))
        slides_data.append(slide_data)

    return slides_data
