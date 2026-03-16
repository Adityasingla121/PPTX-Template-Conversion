from pathlib import Path

from pptx import Presentation


def _emu_to_cm(emu) -> float:
    return round((emu or 0) / 914400 * 2.54, 2)


def _ph_type(ph) -> str:
    try:
        return ph.placeholder_format.type.name
    except Exception:
        return "UNKNOWN"


def _are_side_by_side(placeholders) -> bool:
    if len(placeholders) < 2:
        return False
    tops = [ph.top or 0 for ph in placeholders]
    threshold = 2.0 * 914400 / 2.54
    return (max(tops) - min(tops)) < threshold


def _label_layout(layout) -> str:
    phs   = list(layout.placeholders)
    types = [_ph_type(ph) for ph in phs]

    if not phs:
        return "blank"

    has_title    = any(t in ("TITLE", "CENTER_TITLE") for t in types)
    has_subtitle = any(t == "SUBTITLE" for t in types)
    has_picture  = any(t == "PICTURE" for t in types)
    body_phs     = [ph for ph, t in zip(phs, types) if t in ("BODY", "OBJECT", "TEXT")]

    if has_title and has_subtitle and len(phs) <= 3:
        return "title_slide"
    if has_title and len(body_phs) >= 2:
        return "two_column" if _are_side_by_side(body_phs) else "multi_content"
    if has_title and len(body_phs) == 1 and not has_picture:
        return "title_and_content"
    if has_title and has_picture:
        return "title_and_image"
    if has_title and len(phs) == 1:
        return "title_only"
    if len(phs) >= 4:
        return "multi_content"

    return "other"


def _analyze_layout(idx: int, layout) -> dict:
    phs   = list(layout.placeholders)
    types = [_ph_type(ph) for ph in phs]

    body_phs    = [ph for ph, t in zip(phs, types) if t in ("BODY", "OBJECT", "TEXT")]
    has_title   = any(t in ("TITLE", "CENTER_TITLE", "SUBTITLE") for t in types)
    has_picture = any(t == "PICTURE" for t in types)
    has_table   = any(t == "TABLE" for t in types)
    label       = _label_layout(layout)

    return {
        "index":             idx,
        "name":              layout.name,
        "label":             label,
        "placeholder_count": len(phs),
        "placeholders": [
            {
                "idx":    ph.placeholder_format.idx,
                "type":   _ph_type(ph),
                "left":   _emu_to_cm(ph.left),
                "top":    _emu_to_cm(ph.top),
                "width":  _emu_to_cm(ph.width),
                "height": _emu_to_cm(ph.height),
            }
            for ph in phs
        ],
        "supports_title":      has_title,
        "supports_body":       len(body_phs) >= 1,
        "supports_two_column": label == "two_column",
        "supports_table":      has_table,
        "supports_image":      has_picture,
    }




def _analyze_content_slides(prs) -> dict:
    """
    When a template uses blank layouts with all design in content slides,
    inspect the actual slides to infer capabilities.
    """
    caps = {
        "layout_count": len(prs.slides),
        "supports_two_column": False,
        "supports_table": False,
        "supports_image": False,
        "unique_labels": [],
    }
    labels = []
    for slide in prs.slides:
        shapes = slide.shapes
        has_text  = any(s.has_text_frame for s in shapes)
        has_pic   = any(s.shape_type == 13 for s in shapes)  
        has_table = any(hasattr(s, "table") for s in shapes)
        text_boxes = [s for s in shapes if s.has_text_frame]

        if has_table:
            labels.append("title_and_content")
            caps["supports_table"] = True
        elif has_pic:
            labels.append("title_and_image")
            caps["supports_image"] = True
        elif len(text_boxes) >= 4:
            labels.append("two_column")
            caps["supports_two_column"] = True
        elif len(text_boxes) >= 2:
            labels.append("title_and_content")
        elif len(text_boxes) == 1:
            labels.append("title_only")
        else:
            labels.append("blank")

    caps["unique_labels"] = sorted(set(labels))
    return caps

def analyze_template(pptx_path: Path) -> dict:
    prs     = Presentation(str(pptx_path))
    layouts = [_analyze_layout(i, l) for i, l in enumerate(prs.slide_layouts)]
    labels  = sorted(set(l["label"] for l in layouts))

    use_content_slides = len(layouts) <= 2 and len(prs.slides) >= 3
    if use_content_slides:
        caps = _analyze_content_slides(prs)
        return {
            "path":              str(pptx_path),
            "name":              pptx_path.stem,
            "slide_width_cm":    _emu_to_cm(prs.slide_width),
            "slide_height_cm":   _emu_to_cm(prs.slide_height),
            "layout_count":      caps["layout_count"],
            "layouts":           layouts,
            "supports_two_column": caps["supports_two_column"],
            "supports_table":      caps["supports_table"],
            "supports_image":      caps["supports_image"],
            "unique_labels":       caps["unique_labels"],
            "content_slide_based": True,
        }

    return {
        "path":              str(pptx_path),
        "name":              pptx_path.stem,
        "slide_width_cm":    _emu_to_cm(prs.slide_width),
        "slide_height_cm":   _emu_to_cm(prs.slide_height),
        "layout_count":      len(layouts),
        "layouts":           layouts,
        "supports_two_column": any(l["supports_two_column"] for l in layouts),
        "supports_table":      any(l["supports_table"] for l in layouts),
        "supports_image":      any(l["supports_image"] for l in layouts),
        "unique_labels":       labels,
    }


def analyze_templates(templates_dir: Path) -> list[dict]:
    templates_dir = Path(templates_dir)
    profiles = []
    for path in sorted(templates_dir.glob("*.pptx")):
        profile = analyze_template(path)
        profiles.append(profile)
        print(f"  {path.name}: {profile['layout_count']} layouts, labels: {profile['unique_labels']}")
    return profiles