def score_layout(layout, slide_content):
    score = 0

    if slide_content["title"] and layout["has_title"]:
        score += 10

    slot_diff = abs(layout["body_slot_count"] - len(slide_content["body_items"]))
    score -= slot_diff * 6

    if layout["body_slot_count"] >= len(slide_content["body_items"]):
        score += 8

    score += layout["body_area"] // 100000000000
    return score


def select_best_layout(layouts, slide_content):
    return max(layouts, key=lambda layout: score_layout(layout, slide_content))
