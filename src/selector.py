import json
from pathlib import Path


_LAYOUT_FALLBACKS = {
    "title_only":        {"title_and_content", "title_slide"},
    "two_column":        {"multi_content", "title_and_content"},
    "table":             {"title_and_content", "multi_content"},
    "title_and_image":   {"title_and_content"},
    "title_and_content": {"multi_content"},
}


def _detect_slide_type(slide: dict) -> str:
    has_title = bool(slide.get("slide_title", "").strip())
    has_body  = bool(slide.get("body_text"))
    bullets   = len(slide.get("bullets", []))
    textboxes = len(slide.get("text_boxes", []))

    if slide.get("tables"):
        return "table"
    if slide.get("images") and has_title:
        return "title_and_image"
    if textboxes >= 2 or bullets >= 8:
        return "two_column"
    if has_title and has_body:
        return "title_and_content"
    if has_title:
        return "title_only"
    return "blank"


def _score_layout_coverage(slides, profile) -> float:
    available = set(profile["unique_labels"])
    matched = 0
    for slide in slides:
        needed     = _detect_slide_type(slide)
        candidates = {needed} | _LAYOUT_FALLBACKS.get(needed, set())
        if candidates & available:
            matched += 1
    return 30.0 * (matched / len(slides)) if slides else 0.0


def _score_content_capacity(slides, profile) -> float:
    content_labels = {"title_and_content", "two_column", "multi_content"}
    body_layouts   = [l for l in profile["layouts"] if l["label"] in content_labels]

    if not body_layouts:
        return 0.0

    heights = [
        ph["height"]
        for layout in body_layouts
        for ph in layout["placeholders"]
        if ph["type"] in ("BODY", "OBJECT", "TEXT")
    ]

    if not heights:
        return 0.0

    avg_height  = sum(heights) / len(heights)
    max_bullets = max((len(s.get("bullets", [])) for s in slides), default=0)
    ratio       = min(avg_height / 15.0, 1.0)

    if max_bullets > 6 and avg_height < 8:
        ratio *= 0.5

    return 25.0 * ratio


def _score_feature_support(slides, profile) -> float:
    score = 20.0

    if any(s.get("tables") for s in slides) and not profile["supports_table"]:
        score -= 8.0
    if any(s.get("images") for s in slides) and not profile["supports_image"]:
        score -= 6.0
    if any(_detect_slide_type(s) == "two_column" for s in slides) and not profile["supports_two_column"]:
        score -= 6.0

    return max(score, 0.0)


def _score_layout_variety(profile) -> float:
    useful   = {"title_slide", "title_and_content", "two_column", "multi_content", "title_and_image", "title_only"}
    matched  = len(useful & set(profile["unique_labels"]))
    return 15.0 * (matched / len(useful))


def _score_placeholder_fidelity(slides, profile) -> float:
    score, checked = 0.0, 0
    for slide in slides:
        needed = _detect_slide_type(slide)
        for layout in profile["layouts"]:
            if layout["label"] == needed:
                score   += 5.0 * layout["supports_title"]
                score   += 5.0 * layout["supports_body"]
                checked += 1
                break
    return min(10.0, score / checked) if checked else 10.0


def select_template(
    slides: list[dict],
    profiles: list[dict],
    scores_output: Path = None,
) -> tuple[Path, list[dict]]:
    results = []

    for profile in profiles:
        breakdown = {
            "layout_coverage":      _score_layout_coverage(slides, profile),
            "content_capacity":     _score_content_capacity(slides, profile),
            "feature_support":      _score_feature_support(slides, profile),
            "layout_variety":       _score_layout_variety(profile),
            "placeholder_fidelity": _score_placeholder_fidelity(slides, profile),
        }
        total = sum(breakdown.values())

        results.append({
            "template":     profile["name"],
            "path":         profile["path"],
            "total":        round(total, 2),
            "breakdown":    {k: round(v, 2) for k, v in breakdown.items()},
            "layout_count": profile["layout_count"],
            "unique_labels": profile["unique_labels"],
        })

        print(f"  {profile['name']}: {total:.1f}/100")
        for k, v in breakdown.items():
            print(f"    {k}: {v:.1f}")

    results.sort(key=lambda x: x["total"], reverse=True)
    winner = results[0]

    if scores_output:
        with open(Path(scores_output), "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2)

    with open("best_template.txt", "w", encoding="utf-8") as f:
        f.write(winner["path"])

    return Path(winner["path"]), results
