import json
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def _emu_to_cm(emu) -> float:
    return round((emu or 0) / 914400 * 2.54, 2)


def _ph_type(shape) -> str:
    try:
        return shape.placeholder_format.type.name
    except Exception:
        return "UNKNOWN"


def _parse_text_frame(text_frame):
    body, bullets = [], []
    for para in text_frame.paragraphs:
        text = para.text.strip()
        if text:
            body.append(text)
            bullets.append({"level": para.level, "text": text})
    return body, bullets


def _parse_table(table) -> dict:
    return {
        "rows": len(table.rows),
        "cols": len(table.columns),
        "data": [[cell.text.strip() for cell in row.cells] for row in table.rows],
    }


def extract_content(pptx_path: Path, output_json: Path = None) -> list[dict]:
    prs = Presentation(str(pptx_path))
    slides = []

    for idx, slide in enumerate(prs.slides):
        entry = {
            "slide_index":  idx,
            "slide_title":  "",
            "body_text":    [],
            "bullets":      [],
            "tables":       [],
            "images":       [],
            "layout_name":  slide.slide_layout.name if slide.slide_layout else "",
            "placeholders": [],
            "text_boxes":   [],
        }

        off_slide = [sh for sh in slide.shapes
                     if sh.has_text_frame and (sh.left or 0) < 0 and sh.text_frame.text.strip()]
        if off_slide:
            for shape in off_slide:
                body, bullets = _parse_text_frame(shape.text_frame)
                entry["body_text"].extend(body)
                entry["bullets"].extend(bullets)
            slides.append(entry)
            continue

        for shape in slide.shapes:
            if shape.is_placeholder:
                ph_type = _ph_type(shape)
                ph_text = shape.text_frame.text.strip() if shape.has_text_frame else ""

                entry["placeholders"].append({
                    "idx":    shape.placeholder_format.idx,
                    "type":   ph_type,
                    "text":   ph_text,
                    "left":   _emu_to_cm(shape.left),
                    "top":    _emu_to_cm(shape.top),
                    "width":  _emu_to_cm(shape.width),
                    "height": _emu_to_cm(shape.height),
                })

                if ph_type in ("TITLE", "CENTER_TITLE", "SUBTITLE") and not entry["slide_title"]:
                    entry["slide_title"] = ph_text
                elif shape.has_text_frame and ph_text:
                    body, bullets = _parse_text_frame(shape.text_frame)
                    entry["body_text"].extend(body)
                    entry["bullets"].extend(bullets)

            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                entry["tables"].append(_parse_table(shape.table))

            elif shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    body, bullets = _parse_text_frame(shape.text_frame)
                    entry["text_boxes"].append({
                        "text":   text,
                        "left":   _emu_to_cm(shape.left),
                        "top":    _emu_to_cm(shape.top),
                        "width":  _emu_to_cm(shape.width),
                        "height": _emu_to_cm(shape.height),
                    })
                    entry["body_text"].extend(body)
                    entry["bullets"].extend(bullets)

            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                entry["images"].append({
                    "index":      len(entry["images"]),
                    "width_emu":  shape.width,
                    "height_emu": shape.height,
                    "left_emu":   shape.left,
                    "top_emu":    shape.top,
                })

        title = entry["slide_title"]
        entry["body_text"] = [t for t in entry["body_text"] if t != title]
        entry["bullets"]   = [b for b in entry["bullets"] if b["text"] != title]

        slides.append(entry)

    if output_json:
        output_json = Path(output_json)
        output_json.parent.mkdir(parents=True, exist_ok=True)
        with open(output_json, "w", encoding="utf-8") as f:
            json.dump(slides, f, indent=2, ensure_ascii=False)

    return slides