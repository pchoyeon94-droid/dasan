---
name: ppt
description: Analyze existing PPTX files thoroughly and create, redesign, or edit professional PowerPoint decks. Use for presentations, sales meeting materials, campaign proposals, Korean business decks, and pharmaceutical marketing. Includes editable slide creation, rendering, visual QA, and compliance review.
---

# PPT Skill

Create the presentation file, not only an outline. Treat source decks as evidence, extract their contents thoroughly, and deliver an editable `.pptx` that has been visually reviewed.

## Core Rules

1. Inspect the source before designing.
2. Separate source facts, user-provided facts, strategic interpretation, and unverified claims.
3. Preserve editability with native PowerPoint text, shapes, tables, and charts.
4. Do not overwrite the source unless explicitly requested.
5. Render every finished slide and inspect it before delivery.
6. Save the deliverable to a user-accessible location and report its exact path.

## Workflow

### 1. Establish The Deliverable

Infer the purpose and audience from the conversation when clear. Ask one concise question only if the intended output is genuinely ambiguous.

Identify:

- Purpose and audience
- New deck, redesign, edit, summary, or template
- Language and tone
- Source and output paths

### 2. Mine The Source PPTX

On Windows, use Microsoft PowerPoint COM automation when available.

Extract:

- Slide count, dimensions, layouts, masters, and theme
- Titles and all text-bearing shapes
- Tables and cell values
- Charts, labels, and series when material
- Pictures and recurring visual assets
- Speaker notes when material
- Dates, metrics, launch timing, product names, and claims

Open read-only for analysis. Release COM objects and quit PowerPoint afterward.

```powershell
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($pptPath, -1, -1, 0)
foreach ($slide in $pres.Slides) {
    foreach ($shape in $slide.Shapes) {
        if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
            $shape.TextFrame.TextRange.Text
        }
    }
}
$pres.Close()
$app.Quit()
```

Export representative source slides to PNG and inspect the design language. Text extraction alone is insufficient.

### 3. Build An Evidence Matrix

Organize findings into:

- Confirmed facts with source slide numbers
- User-provided facts not present in the source
- Strategic interpretation
- Time-sensitive or unverified claims
- Missing information that must not be invented

Use compact source footers on fact-heavy slides.

### 4. Build The Story

Do not copy the source slide order blindly. Use a narrative.

Recommended proposal structure:

1. Cover
2. Why now
3. Communication challenge
4. Portfolio or audience map
5. Options and evaluation
6. Recommended big idea
7. Message architecture
8. Channel journey
9. Content examples
10. Visual system or mock-up
11. Roadmap and KPIs
12. Risks, compliance, and next step

Each slide should communicate one primary idea.

### 5. Design And Construct

Default to 16:9 widescreen.

- Reuse source brand colors and logo language.
- Improve hierarchy and spacing instead of reproducing clutter.
- Use consistent margins, grids, card radii, and footers.
- Use charts for comparisons and trends, tables for exact values.
- Keep product images replaceable with approved pack shots.
- Use a Korean-capable font. `맑은 고딕` is the safe fallback.
- Prefer reusable PowerPoint COM helpers for text, cards, lines, pills, headers, and footers.

PowerPoint COM transparency uses `0.0` to `1.0`, not `0` to `100`. Verify rendered colors because COM color integers can use BGR ordering.

### 6. Handle PowerShell Encoding

Windows PowerShell 5.1 can misread UTF-8 scripts without a BOM. Load explicitly as UTF-8 when required:

```powershell
& ([ScriptBlock]::Create(
  [System.IO.File]::ReadAllText($scriptPath, [System.Text.Encoding]::UTF8)
))
```

Use double-quoted strings for newlines:

```powershell
"첫째 줄`n둘째 줄"
```

Do not use literal `\n`; it will appear in the slide. Single-quoted strings do not expand the backtick newline.

### 7. Render And Review

Export every slide to PNG, normally at `1600x900`, and check:

- Overflow, clipping, tiny text, and awkward Korean wrapping
- Literal `\n`, malformed characters, or encoding corruption
- Alignment, spacing, contrast, and visual consistency
- Incorrect dates, metrics, units, totals, and slide numbers
- Unsupported claims and missing source notes
- Empty or duplicate objects

Fix problems and rebuild before delivery.

### 8. Validate

- Confirm the output exists and reopens in PowerPoint.
- Confirm slide count and editability.
- Confirm the source was not modified.
- Keep temporary scripts and previews away from the final deliverable folder.

## Pharmaceutical Presentation Rules

- Do not invent efficacy, safety, superiority, age coverage, adherence, or outcome claims.
- Keep product copy within the latest approved labeling.
- Treat `유일`, `최초`, `Only ONE`, superiority, and market-leading claims as time-sensitive and require evidence verification.
- Identify whether the audience is healthcare professionals, internal staff, partners, or the public.
- For prescription products, flag audience and channel restrictions.
- Review event rewards, personal information collection, and promotional mechanics.
- Include medical, RA, legal, compliance, product-image, and comparative-claim checks before external use.
- State that a planning draft is not an approved pharmaceutical advertisement.

## Completion Report

Report concisely:

- Exact `.pptx` path
- Slide count
- Source material used
- Major narrative and design decisions
- Claims or assets requiring approval
- Validation performed

The presentation file is the primary deliverable.
