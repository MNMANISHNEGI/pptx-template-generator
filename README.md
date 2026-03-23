# PPTX Content Extraction & Template-Based Presentation Generation

## Overview

This project implements an end-to-end pipeline to:

1. Extract structured content from a source PowerPoint file (`input.pptx`)
2. Analyze candidate slide designs from a template presentation (`template.pptx`)
3. Select the most suitable design based on scoring logic
4. Generate a final presentation with correctly mapped content

The output is a **single-slide presentation** that best represents the input content using the most appropriate template layout.

---

## Important Clarification

The original assessment mentions analyzing multiple templates.

In this implementation:

* A single file `template.pptx` is used
* It contains **multiple candidate slide designs**
* Each slide is treated as a **template option**

Therefore, the selection problem is modeled as:

> Selecting the best slide within a template file rather than across multiple files

---

## Overall Approach

The pipeline is divided into four major stages:

---

### 1. Content Extraction

The source presentation is processed using `python-pptx`.

For each slide, the system extracts:

* Title text
* Body text (including bullet hierarchy)
* Text grouped by paragraphs
* Shape metadata (position and size)

Text is normalized to remove:

* Non-breaking spaces
* Vertical tabs
* Formatting artifacts

The extracted structure is saved as:

```
output/content.json
```

This allows debugging and verification of intermediate results.

---

### 2. Template Analysis

Instead of relying only on PowerPoint layouts, the system analyzes **actual slides inside `template.pptx`**.

Each slide is treated as a candidate template.

For every candidate slide, the system extracts:

* Presence of a title region
* Number of usable text slots
* Position and dimensions of text boxes
* Total usable text area
* Structural grouping of shapes

Heuristics are used to filter:

* Decorative text
* Footnotes
* Non-content elements

This ensures only meaningful placeholders are considered.

---

### 3. Template Selection (Scoring Logic)

Each candidate slide is scored against the extracted content.

### Scoring Factors

* **Title Compatibility (+ve)**

  * If input has a title and template supports it

* **Slot Count Matching**

  * Penalizes mismatch between content blocks and available placeholders

* **Capacity Bonus**

  * Rewards layouts that can fit all content

* **Text Area Bonus**

  * Prefers layouts with sufficient space

---

### Scoring Philosophy

The scoring is:

* Deterministic
* Explainable
* Easy to extend

It avoids hardcoding layout indices and instead selects the best match dynamically.

---

## Why the Selected Template Was Chosen

For the given input, the content naturally forms:

* 1 Title
* 5 Column Headers
* 2 Row Labels (Point 1, Point 2)
* 10 Content Cells (2 × 5 grid)

The selected template slide best matches this structure by providing:

* A title region
* A row of 5 header placeholders
* Left-aligned row labels
* A grid-like structure for content

This results in minimal distortion and clean visual alignment.

---

## 4. Final Presentation Generation

Once the best template slide is selected:

1. The template presentation is loaded
2. All non-selected slides are removed
3. Only the selected slide is retained
4. Extracted content is mapped into the template

---

### Structured Content Mapping

Instead of inserting text linearly, content is classified into:

* Column Headers
* Row Labels
* Body Cells

These groups are mapped independently to avoid misplacement.

---

### Formatting Preservation

Text is updated carefully:

* Existing text runs are reused when possible
* Template styles (fonts, colors, emphasis) are preserved

---

## Project Structure

```
project/
│
├── input.pptx
├── template.pptx
│
├── output/
│   ├── content.json
│   └── final_presentation.pptx
│
├── extractor.py
├── template_analyzer.py
├── layout_selector.py
├── generator.py
└── main.py
```

---

## How to Run

### Requirements

* Python 3.8+
* Install dependency:

```
pip install python-pptx
```

---

### Execution

```
python main.py
```

---

### Output

Generated files:

* `output/content.json`
* `output/final_presentation.pptx`

If the file is locked, a fallback file is created:

```
final_presentation.pptx
```

---

## Libraries Used

### python-pptx

Used for:

* Reading PPTX files
* Accessing shapes and text frames
* Extracting layout and geometry
* Writing final presentations

---

### Python Standard Library

* `json` → intermediate storage
* `os` / `pathlib` → file handling

---

## Evaluation Criteria Mapping

### 1. Quality of Extraction

* Extracts structured content (not just raw text)
* Preserves hierarchy and spatial metadata

---

### 2. Depth of Template Analysis

* Analyzes real slides instead of relying only on layouts
* Identifies usable content regions

---

### 3. Template Selection Logic

* Uses scoring-based selection
* Avoids hardcoding
* Adapts to different templates

---

### 4. Accuracy of Final PPTX

* Produces a single-slide output
* Preserves template styling
* Maps content based on structure, not order

---

### 5. Code Structure & Documentation

* Modular design:

  * extraction
  * analysis
  * selection
  * generation
* Clear separation of responsibilities

---

## Assumptions

* The template file contains multiple candidate slide designs
* Input content follows semi-structured format (headers + rows)
* Text-based content is prioritized over images and charts
* Template placeholders are reasonably aligned with intended usage

---

## Limitations

* Heuristic-based classification (not ML-based)
* Limited support for:

  * Tables
  * Images
  * Complex layouts
* May require tuning for highly unstructured slides
* Font resizing and overflow handling are basic

---

## Future Improvements

* Table detection and rendering
* Image-aware placement
* ML-based layout classification
* Adaptive font scaling
* Better semantic grouping of content

---

## Conclusion

This solution provides a structured and explainable pipeline for transforming PPT content into a template-based format.

It balances:

* Practical implementation
* Clear scoring logic
* Structured mapping

While improvements are possible, the current system successfully meets the core requirements of the assessment and demonstrates a scalable approach to automated presentation generation.
