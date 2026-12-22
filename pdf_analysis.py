import math


SIZES = {
    "A0": (841, 1189, 16),
    "A1": (594, 841, 8),
    "A2": (420, 594, 4),
    "A3": (297, 420, 2),
    "A4": (210, 297, 1)
}

def page_dimensions_mm(page):
    box = None
    for box_name in ("mediabox", "cropbox", "trimbox", "artbox", "bleedbox"):
        box = getattr(page, box_name, None)
        if box is not None:
            break
    if box is None:
        raise ValueError("Page does not define any usable media box")
    unit = float(getattr(page, "user_unit", 1))
    width = abs(float(box.width) * unit * 25.4 / 72)
    height = abs(float(box.height) * unit * 25.4 / 72)
    if not math.isfinite(width) or not math.isfinite(height) or width <= 0 or height <= 0:
        raise ValueError("MediaBox dimensions must be finite and greater than zero")
    return width, height


def classify_area_ratio(area_ratio, transition_percent):
    if not math.isfinite(area_ratio) or area_ratio < 0:
        raise ValueError("Page area ratio must be finite and non-negative")
    if not math.isfinite(transition_percent) or transition_percent < 0:
        raise ValueError("Transition percentage must be finite and non-negative")

    multiplier = 1 + transition_percent / 100
    for name, base_ratio in (
        ("A0", 8),
        ("A1", 4),
        ("A2", 2),
        ("A3", 1),
    ):
        if area_ratio >= base_ratio * multiplier:
            return name
    return "A4"


def detect_size(page, transition_percent):
    width, height = page_dimensions_mm(page)
    return classify_area_ratio(width * height / (210 * 297), transition_percent)


def analyze_page(page, page_number, transition_percent):
    width, height = page_dimensions_mm(page)
    return analyze_page_dimensions_mm(
        width,
        height,
        page_number,
        transition_percent,
    )


def analyze_page_dimensions_mm(width, height, page_number, transition_percent):
    if not math.isfinite(width) or not math.isfinite(height) or width <= 0 or height <= 0:
        raise ValueError("Page dimensions must be finite and greater than zero")
    area_ratio = width * height / (210 * 297)
    size = classify_area_ratio(area_ratio, transition_percent)
    return {
        "page_number": page_number,
        "width_mm": width,
        "height_mm": height,
        "area_ratio": area_ratio,
        "detected_size": size,
        "size": size,
    }


def set_page_size(page, size):
    if size not in SIZES:
        raise ValueError(f"Unsupported paper size: {size}")
    page["size"] = size
