---
name: ppt-to-editable
description: Convert a single slide image, PNG, JPG, or screenshot into a one-page editable PPTX. Use when Codex needs to reconstruct a slide screenshot into editable PowerPoint text boxes, shapes, and images; create a layout JSON from visual inspection or OCR; generate the PPTX; and report editability coverage.
---

# PPT to Editable

Convert one slide image into a one-slide PPTX with editable PowerPoint elements.

## Workflow

1. Inspect the input image and identify slide aspect ratio, background, major blocks, text, chart/table structures, and image/logo regions.
2. Create a layout JSON using `references/layout-schema.md`.
3. Resolve this skill's installed directory and run `scripts/single_image_to_editable_pptx.py` with the input image and layout JSON.
4. Open or render the PPTX preview when possible and compare it against the source image.
5. Iterate the layout until the slide is visually close and the main text/shapes are editable. Save numbered outputs and previews for meaningful iterations, for example `v4`, `v5`, and `preview-v5`, so regressions are easy to compare.
6. Deliver the PPTX plus the generated `editability_report.json`.

## Command

Prefer the Python generator because it is validated with PowerPoint. Set `$skillDir` to the directory containing this `SKILL.md`. Use the bundled Codex Python runtime when available; otherwise use any Python environment with `pillow` and `python-pptx` installed.

```powershell
$skillDir = "C:\path\to\ppt-to-editable"
$python = "python"
& $python `
  (Join-Path $skillDir "scripts\single_image_to_editable_pptx.py") `
  "C:\path\to\slide.png" `
  --layout "C:\path\to\layout.json" `
  --output "C:\path\to\editable-slide.pptx" `
  --report "C:\path\to\editability_report.json" `
  --no-reference-image
```

Use the Node generator only as a fallback:

```powershell
$skillDir = "C:\path\to\ppt-to-editable"
$node = "node"
& $node `
  (Join-Path $skillDir "scripts\single_image_to_editable_pptx.cjs") `
  "C:\path\to\slide.png" `
  --layout "C:\path\to\layout.json" `
  --output "C:\path\to\editable-slide.pptx" `
  --report "C:\path\to\editability_report.json"
```

If no layout JSON is available, the script creates a reference-only PPTX and a report explaining that true editability requires a layout pass.

## Reconstruction Guidance

- Prefer editable text boxes for all legible text.
- Prefer editable rectangles, rounded rectangles, lines, and ovals for simple diagram and UI shapes.
- Use cropped image regions only for photos, complex logos, dense icons, or visual content that is not worth redrawing.
- For icons and simple pictograms, prefer isolated transparent PNG/SVG assets or clean redrawn vector-like PNGs instead of tight screenshot crops. If extracting from a screenshot, include generous padding, remove card backgrounds/shadows, and verify the rendered icon is complete.
- Do not trust transparentized screenshot crops for icons if any stroke touches the crop edge, shadow, card border, or neighboring text. Re-crop with padding or redraw/export a clean icon asset instead.
- Do not put editable text on top of the same visible text in a full-slide reference image. Prefer cropped image regions for complex artwork plus editable text/shapes around them.
- Keep the original full-slide image as a visible reference layer only for reference-only output or explicit user request; the report must say whether a reference layer is present.
- Use the source screenshot dimensions as `layout.units: "px"` when placing elements from visual inspection. The script scales pixel coordinates to the final slide size.
- For consulting slides, rebuild titles, subtitles, section headers, cards, tables, axes, labels, callouts, and footnotes as editable text and shapes whenever readable.
- Define text hierarchy tokens before fitting: title, subtitle, card headline, card body, callout, and footnote. Keep font size, weight, and color consistent within each hierarchy; solve overflow by widening boxes, shifting elements, or splitting lines before changing only one item in a peer group.
- Preserve peer-group rhythm. Repeated cards, metric blocks, right-rail callouts, and bottom banners should use shared geometry and shared typography unless the source clearly differs.

## Quality Bar

The generated deck is acceptable when:

- The slide has one page and matches the source aspect ratio unless the user requests 16:9 or 4:3.
- Main text is editable PowerPoint text, not only raster image pixels.
- Major visual blocks are editable shapes or clearly declared image regions.
- Text boxes must be validated against a PowerPoint-rendered preview: no visible overflow beyond cards, buttons, banners, or slide bounds; reduce font size, widen boxes, or split lines until the preview fits.
- Repeated elements must be checked as a group: same-level titles, card labels, metric numbers, body copy, and footnotes should have consistent typography across the group after every fit pass.
- The report includes element counts, reference image status, warnings, and an editability score.
