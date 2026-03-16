# PPTX Template Conversion Pipeline

A tool that reads a source PowerPoint, scores a folder of candidate templates against it, picks the best one, and rebuilds the presentation inside that template automatically.

## How to Run

```bash
pip install -r requirements.txt
python main.py --input input/source.pptx
```

---

## Approach

The pipeline has four stages that run in sequence.

**Extraction** reads every slide in the source file and pulls out titles, body text, bullet points, tables, and image presence. The source presentation stores structured content in shapes pushed off-slide at a negative x-coordinate — invisible in PowerPoint but readable by the parser. The extractor checks for these first, which means decorative text like headers, footers, and icon labels never pollutes the extracted content. If no hidden layer exists it falls back to reading all visible shapes normally.

**Analysis** scans each template in the templates folder and builds a profile. It classifies every slide layout by type — title slide, single content, two-column, image-with-text, and so on — and records what placeholders each layout has. Templates that use blank layouts with all design baked into content slides are handled separately: the analyzer inspects the actual slides and infers layout types from shape count and composition.

**Scoring** gives each template a score out of 100 across five dimensions:

- *Layout Coverage (30 pts)* — for each source slide, checks whether the template has a matching layout type. Score is the percentage of slides covered.
- *Content Capacity (25 pts)* — looks at the average height of body placeholders. If the source has dense slides but the template has cramped placeholders, the score is penalised.
- *Feature Support (20 pts)* — penalty check. If the source needs tables and the template has no table layout, points are deducted. Same logic for images and two-column slides.
- *Layout Variety (15 pts)* — counts how many of the six useful layout categories the template covers. More variety means fewer edge cases break.
- *Placeholder Fidelity (10 pts)* — for matched layouts, confirms the right placeholders actually exist rather than just being named correctly.

The template with the highest total is selected.

**Generation** rebuilds the presentation slide by slide. Each layout type has its own builder function that knows where to place the title, headings, and body for that specific layout. All positions are stored as fractions of slide dimensions (0.0–1.0) rather than fixed inches, then multiplied by the actual template size at runtime. This matters because templates can have different physical sizes — a position stored as 0.465 × slide_width resolves correctly whether the template is 13.3 inches wide or 20 inches wide. Hardcoded coordinates broke whenever a template was not the expected size.

The generator copies the template's visual background first, wipes all text from the copied shapes, then injects actual content as fresh text boxes at the computed positions. Template artwork and colours are preserved exactly while content is placed cleanly.

---

## Why No AI

The main reason is that python-pptx gives direct programmatic access to everything needed — slide dimensions, placeholder positions, shape coordinates, text content. Once you have that, the mapping problem is geometry and classification, not language. Using an LLM to figure out where to place a title that already has a known position in both source and target would be adding complexity where none is needed.

There is also a cost argument. Running an API call per slide per template candidate during scoring would make the selection step slow and expensive for no real gain. The scoring logic runs locally in milliseconds.

The one area where AI might genuinely help is semantic layout matching — deciding that a "four features" slide should map to a "four pillars" layout even when names do not match. That kind of fuzzy matching is outside what rule-based code handles well. But for a pipeline built around a defined set of layout types, explicit rules cover the problem cleanly without the overhead.