---
name: academic-ppt-template-adapter
description: Use when asked to create, migrate, or edit an editable academic presentation from research material and a provided PPTX template or starting deck. Reads /input/case.json, preserves real master/layout/placeholder inheritance and original-slide provenance, writes /app/output/result.json plus PPTX and rendered previews. Not for standalone illustrations or decks without a supplied template.
---

## Workflow
1. Read `/input/case.json` and `/input/task.md`. Copy filenames, slide-count, audience,
   timing, language, font limits, and every `output_contract` key verbatim; never guess them.
2. Run `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --prepare-only`.
   Read `/app/work/outline_requirements.json`, `source_pages.json`, and `outline.draft.json`.
   Inspect source/starting-deck previews and `/app/output/layout-preview.png`; the latter is
   actual placeholder geometry, not a PPTX render. Use source content, not filename labels.
3. Revise the draft into `/app/work/outline.json`; validate against
   `/skills/weekly-skill/schema/outline.schema.json`. An unchanged draft is not completion.
   Preserve `source_slides` as original starting-deck page numbers; use several when merging.
   If the required output count differs, deliberately merge, split, or reorder original slides.
   Retain original speaker notes when useful and write the final speaking sequence explicitly.
4. Follow the required slide count and narrative: cover, problem, method, supported results,
   limitations, and conclusion. For short decks, declare combined `roles` on a slide.
   Give each slide one claim, concise bullets, useful notes, and an explicit layout name from
   `/app/output/layout_map.json`. Do not paste paragraphs or merely restate a figure caption.
5. Every factual claim and number needs `{source_id,page,quote}` copied verbatim from that
   source page. Read the source to confirm semantic support; numeric/lexical screens are guards.
   Cite figures/tables by their source labels. Do not invent missing results or limitations.
6. When a substantive figure/table supports a slide, include it rather than only describing it.
   Set `visual.source_id`, `visual.page`, the listed point-coordinate `rect`, and `shape_index`
   when listed; add a concise visible `caption`. Original pictures are reused directly. Native PPTX charts/tables/groups
   use real rendered source-page crops and are labeled as rasterized, not falsely editable.
   For a deliberately omitted substantive original visual, record `visual_exclusions` with a reason.
   Never synthesize scientific imagery or crop away axes, units, or legends.
7. Run `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work`.
   The runner writes mapped placeholders, contain-scales figures, disables auto-fit, exports,
   renders, audits the saved PPTX, and writes `source_deck_map.json` plus `quality_metrics.json`.
8. Read `verification.json`, `result.json`, and the actual page PNGs. Repair failures; review
   warnings and uncertainty. Shorten or reorganize text before reducing font size or adding pages.
   Finish only when required contract keys are populated and PPTX/PDF/page PNGs are non-blank.
   A degraded or partial delivery must state its precise limits; keep the latest valid artifacts.
## Validation
- `result.json` mirrors every `output_contract` key at the root and includes `case_id`.
- Saved slides retain layout relationships; title/body slots map to actual placeholder indices.
- `source_slides` resolve to original slides; omitted original content and rasterized graphics
  are visible in `source_deck_map.json`, `change_log.json`, and uncertainty records.
- No auto-fit; fitting uses at most four 1 pt steps, never below the stated/template minimum.
- Figure scales are equal; title/footer/page-number geometry differs by at most 2 px.
- Evidence quotes and numbers resolve to the cited source; limitations and uncertainty remain.
- PPTX/PDF page counts and text agree; captions, expected images, fonts and page bounds are checked.
- `verification.json`, `template.json`, and measured runtime checks support independent reproduction.

## Failure modes
| Symptom | Action |
|---|---|
| required field, source, or template missing | record `missing_information`; set `case_status=blocked` |
| layout or placeholder missing | select a real alternative or use a recorded bounded fallback |
| text/caption still overflows at minimum size | split substantive content when allowed; otherwise revise and mark incomplete |
| font missing | use metric-compatible measurement fallback; record renderer substitution |
| native source graphic has no real source render | retain text/extracted pictures; remove unsupported visual or mark incomplete |
| Office renderer missing | save PPTX plus labeled structural preview; never claim a real export |
| budget nearly exhausted | keep the latest valid partial result and existing artifacts |
## Budget
900 seconds and 64 model calls per case. Prepare and save the draft first, then author, render, and repair.
