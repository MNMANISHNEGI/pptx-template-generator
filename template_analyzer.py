from pptx import Presentation


def clean_text(value):
    return (value or "").replace("\x0b", " ").replace("\xa0", " ").strip()


def is_decorative_text(shape, text):
    if text.isdigit() and int(shape.width) < 500000:
        return True
    return False


def analyze_template(template_path):
    prs = Presentation(template_path)
    slides_info = []

    for slide_index, slide in enumerate(prs.slides):
        title_shape = slide.shapes.title if slide.shapes.title else None
        body_slots = []

        for shape_index, shape in enumerate(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue

            text = clean_text(shape.text)
            if not text:
                continue

            if title_shape is not None and shape == title_shape:
                continue

            if is_decorative_text(shape, text):
                continue

            body_slots.append(
                {
                    "shape_index": shape_index,
                    "text": text,
                    "left": int(shape.left),
                    "top": int(shape.top),
                    "width": int(shape.width),
                    "height": int(shape.height),
                }
            )

        body_slots.sort(key=lambda item: (item["top"], item["left"]))
        slides_info.append(
            {
                "slide_index": slide_index,
                "has_title": title_shape is not None,
                "body_slot_count": len(body_slots),
                "body_area": sum(slot["width"] * slot["height"] for slot in body_slots),
                "body_slots": body_slots,
            }
        )

    return slides_info
