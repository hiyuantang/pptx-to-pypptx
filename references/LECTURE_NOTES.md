# Lecture Notes

Create learner-facing notes that can replace watching the lecture and opening the slides. This is not a summary: preserve the explanations, reasoning, examples, caveats, equations, comparisons, and conclusions taught in the speaker notes and visuals.

## Deliverables

- `lecture-notes.md` as the canonical document, including a detailed description after every retained image.
- `lecture-notes-assets/` containing only final teaching visuals.
- `lecture-notes.html` when requested, with a white page and the final image bytes embedded so it works offline.

Do not change the source deck or its speaker notes. Do not run `autosync.py`, scaffold, build, repair, rewrite, or create a modified PPTX copy for this workflow.

## Workflow

1. Resolve the named source PPTX or an existing generated project's current `out/<name>.pptx`. Record its SHA-256 before work and use that file as-is. If it does not exist, stop instead of creating or repairing a deck.
2. Extract all speaker notes:

   ```bash
   uv run python <skill-dir>/scripts/extract_notes.py \
     --target "<deck.pptx>" --slides <range-or-all> \
     --output <scratch>/speaker-notes.md
   ```

3. Read every extracted note and inspect the matching slide in Microsoft PowerPoint itself. Do not export a full-deck PDF or slide-image set for review.
4. Write a concept-organized draft. Preserve the lecture's teaching order unless a small reordering clearly improves reading without changing meaning.
5. Account for every source slide in a scratch content ledger and every substantive visual or progressive build family in a scratch visual ledger.
6. Use Markdown for prose, lists, tables, code, and math. Use an extracted PowerPoint visual for anything whose meaning depends on an image, diagram, arrows, layout, sequence, grouping, annotation, chart, screenshot, or visual comparison. Give every retained image concise alt text and a separate, self-contained detailed description.
7. Finalize the Markdown, generate the embedded HTML if requested, and run the mechanical validator. Then inspect every final image on the white page at its delivered size, compare it with its source slide, and fix anything visibly wrong before delivery.

## Content rules

- Speaker notes are the primary narrative source. Slide text and visuals clarify references, notation, and examples.
- Preserve definitions, motivations, reasoning steps, examples, counterexamples, interpretations, caveats, limitations, and conclusions.
- Remove only lecturer performance language, quiz mechanics, transcription artifacts, exact repetition, and structural slide labels.
- Begin from the complete extracted speaker narrative. Reorganize and lightly edit it for reading, but do not summarize or compress it. Delete only lecturer performance language, quiz mechanics, transcription artifacts, exact repetition, and structural slide labels.
- Judge completeness claim by claim, not by word count. Raw source/final word counts are diagnostic only: padding cannot repair a missing explanation, and concise wording does not prove one.
- Do not replace a source enumeration or example with plausible outside knowledge. Preserve the actual named items, numbers, equations, contrasts, and model examples taught in the source. Do not expand a citation, attribution, or claim beyond what the notes and slide state.
- Do not organize the final document as `Slide 1`, `Slide 2`, and so on. Use meaningful `##` and `###` headings plus a complete nested Table of Contents. Put the Table of Contents immediately after the title and at most one opening paragraph.
- Do not add outside facts or silently correct substantive claims unless the user asks.

Build the scratch content ledger from the extracted speaker notes before drafting. Use one row per source slide or contiguous teaching unit:

| Source slide(s) | Teaching unit | Source teaching points | Destination | Disposition | Reason |
|---|---|---|---|---|---|
| 12-14 | Why bidirectional context matters | 12: motivation and setup<br>13: limitation of one-way context<br>14: bidirectional resolution and conclusion | Bidirectional representations | `retain` | Every teaching point is present. |

For every slide that has speaker narrative after stage directions are removed, record its complete set of teaching points as `<slide>: <teaching points covered>`; separate entries with `<br>`. This includes welcomes, roadmaps, transitions, recaps, and conclusions: reorganize them for the learner, but do not drop them. Account for every source-specific named item, enumeration member, numerical value, equation, example, contrast, causal explanation, caveat, and concluding claim. Then compare that slide's speaker notes directly with the destination prose. The validator checks that each narrative slide has an account; the agent's source-to-final review determines semantic completeness. Only a slide with no narrative may be omitted from the content ledger.

## Visual rules

The visual question is: would prose, a real Markdown list/table, code, or math preserve the teaching equally well? If not, keep the source visual.

Keep:

- photographs, screenshots, charts, timelines, architectures, pipelines, arrows, spatial relationships, model outputs, annotated states, and worked visual examples;
- concrete scenes, illustrations, and analogies when the visual makes the example or mapping easier to understand;
- distinct directional process states, including a forward computation and its reverse feedback or gradient path;
- a high-level input-to-output overview when it answers a different teaching question from a detailed internal-mechanism diagram;
- the final state of a progressive build; and
- any earlier state that teaches a distinct case, contrast, error, result, or referenced intermediate step.

A concrete scene remains instructional when it instantiates or disambiguates the
example, even if its sentence is also transcribed. Do not relabel that scene as
decoration. The same rule applies to a concrete illustration used as an analogy:
a later equation or textual recap does not replace the illustration. For every
progressive family, compare the speaker notes with each
state before choosing the final frame alone. Split limitation/error and
remedy/result states into separate ledger rows and assets. One final asset is
enough only when no earlier or intermediate state teaches a distinct point; say
that explicitly in the ledger.

Write as Markdown instead:

- ordinary paragraphs, bullet lists, tables, code, and equations; and
- text-only callouts whose placement carries no meaning.

Omit decorative backgrounds, logos, divider slides, quiz-only material, and exact visual duplicates. Do not redraw source diagrams in HTML, CSS, SVG, Pillow, or a plotting library.

Use a scratch visual ledger with one row per source slide or exact progressive-build family:

| Teaching claim | Source slide(s) / build family | Candidate | Disposition | Reason / result |
|---|---|---|---|---|
| Two pretraining objectives | 34-36 | Branching objective diagram | `keep` | Final state retained as `bert-objectives.png`. |

The source-slide/build-family column is mandatory, and the ledger rows together must account for every selected source slide. Record text-only or decorative slides explicitly as `omit`; group multiple slides only when they are an exact duplicate or one progressive-build family. The ledger is the agent's review record. The validator checks its structure and asset links but does not interpret the wording or decide whether the visual decision was correct.

An exact-repeat omission must name another retained visual asset that is actually the same or near-identical visual. Reused layout is not repetition when labels, example words, annotations, or results differ. Markdown, prose, a table, an equation, or a list never counts as the retained visual. Forward and reverse arrows are different states, and an overview is not a duplicate of a detailed mechanism merely because both describe the same system.

Review every slide and build family. Asset count is not a target. A `retry` remains unresolved until the source visual is faithful or a genuine content-based omission is justified. Never turn a required teaching visual into an omission because extraction is difficult. Make this decision by looking at the slide and the lecture context, not by matching words in the ledger or applying color, area, canvas, or opacity thresholds.

## Extract visuals

For an existing picture, extract the original candidate:

```bash
uv run python <skill-dir>/scripts/extract_lecture_assets.py \
  "<deck.pptx>" --slides <selected-slides> \
  --output-dir <scratch>/candidates \
  --manifest <scratch>/lecture-assets.json
```

For a diagram or composite, inspect the source slide's object IDs:

```bash
uv run python <skill-dir>/scripts/extract_slide.py \
  "<deck.pptx>" <slide-number> --json --verbose
```

Then export the exact PowerPoint objects:

```bash
uv run python <skill-dir>/scripts/prepare_lecture_asset.py \
  --target "<deck.pptx>" --slide <slide-number> \
  --shape-ids <id,id,...> \
  --output lecture-notes-assets/<semantic-name>.png \
  --padding 20
```

Use top-level object IDs; when an object is nested, select its containing group ID. Select only the teaching object and its attached labels, arrows, highlights, callouts, and any intentional panel required to make them readable. Compare every output with the source slide in PowerPoint. Check font, line breaks, geometry, z-order, crop, effects, and completeness. Then view it on the actual white notes page at the source-relative delivered size.

If visual comparison shows that the selection captured an irrelevant exterior backdrop behind a cutout subject, rerun the same selection with `--remove-flat-backdrop "#RRGGBB"`. This removes only a large connected backdrop component; it does not globally key out matching text or details. Never use it on a photograph, screenshot, gray contrast panel, dark equation panel, or any other purposeful part of the visual.

Use the supplied PowerPoint selection helper directly. It copies the exact
selection and stores PowerPoint's native transparent PNG bytes; do not insert a PDF,
LibreOffice, full-slide rendering, or an ad hoc renderer into this path.
A helper failure is an unresolved fidelity failure, not permission to change
the rendering path. Treat the source deck as immutable: do not repair, rewrite,
save, or create a modified PPTX copy.

Native-shape diagrams should have a transparent exterior. Preserve meaningful internal fills, including gray or dark contrast panels and white-filled objects such as clock faces. On the white notes page, otherwise-unbacked white or near-white text must become solid black. It must not remain white inside a black contour, and the helper must not add an outline, halo, or replacement background. White text on an intentional gray, dark, or colored panel stays white. `prepare_lecture_asset.py` applies this white-page conversion while preserving the source alpha mask, geometry, antialiasing, font rendering, and supported light fills. A photograph, screenshot, or purposeful internal panel may remain opaque. Judge the result by sight; never add CSS backing to conceal a bad extraction.

The white-page conversion runs only for native PowerPoint selections that contain text. Existing raster images are not recolored automatically; preserve their source pixels unless the agent explicitly invokes a documented background-removal option after visual inspection.

If a single selected PowerPoint object does not expose PNG bytes on the clipboard, the helper automatically retries with PowerPoint's native Save as Picture command and normalizes that exact raster to the required PNG container. This remains the supported native-object path. Do not substitute PDF, LibreOffice, a full-slide export, or a custom conversion script.

Keep the source-relative display size. `prepare_lecture_asset.py` prints the selected objects' recommended percentage width. Use raw HTML with an explicit percentage width for every lecture visual; plain Markdown image syntax discards this sizing information:

```html
<img src="lecture-notes-assets/model-flow.png"
     alt="Tokens flowing through the model to the output distribution"
     width="63.50%"
     style="display: block; width: 63.50%; max-width: 100%; height: auto; margin: 1.6rem auto;" />

<details class="image-description">
<summary>Image description</summary>
<p>The diagram runs from left to right. Token embeddings enter the model block, arrows connect the processing stages in order, and the final arrow points to the labeled output distribution.</p>
</details>
```

Use semantic filenames and concise alt text. Then describe the visible image independently for a learner who cannot see it: name meaningful labels, reading order, arrows, grouping, axes, values, annotations, progressive state, and visual contrasts. The description may overlap with the surrounding teaching prose; that overlap is intentional accessibility support. Do not merely restate the alt text, transcribe decorative details, or add claims that are absent from the source slide and speaker notes.

Use the raw `<details class="image-description">` block shown above directly after every image. Keep it closed by default by omitting the `open` attribute. It remains readable in the canonical Markdown and is expandable in compatible Markdown renderers; `build_lecture_html.py` preserves and styles it as an expandable disclosure in the standalone HTML. The validator checks one nonempty block per image but does not judge the description's accuracy or completeness; compare the description with the source slide yourself. Final image links must be relative and point only into `lecture-notes-assets/`.

## Finalize and validate

Remove source-only slide markers and refuse an unedited slide-by-slide draft:

```bash
uv run python <skill-dir>/scripts/finalize_lecture_notes.py \
  <scratch>/lecture-notes.draft.md --output lecture-notes.md
```

When HTML is requested, build it from the final Markdown without changing content or creating new visuals:

```bash
uv run python <skill-dir>/scripts/build_lecture_html.py \
  lecture-notes.md --assets-dir lecture-notes-assets \
  --output lecture-notes.html --overwrite
```

The page must remain white. The builder embeds every image and verifies that each decoded payload is byte-identical to its final asset.

Run:

```bash
uv run python <skill-dir>/scripts/validate_lecture_notes.py \
  lecture-notes.md --assets-dir lecture-notes-assets \
  --source-pptx "<deck.pptx>" \
  --source-slides <range-or-all> \
  --source-notes <scratch>/speaker-notes.md \
  --content-ledger <scratch>/content-coverage-ledger.md \
  --visual-ledger <scratch>/visual-coverage-ledger.md \
  --report-json <scratch>/validation-report.json
```

Resolve every mechanical error. Warnings are factual diagnostics for the agent to inspect, not automated visual verdicts. Passing the validator never replaces looking at the images.

Before delivery, confirm:

- all source slides are covered, and every slide with non-stage speaker narrative has a complete teaching-point account and destination;
- every teaching claim in each source-note section is present in the destination prose, with no invented replacement details, compression, or unsupported expansion;
- the visual ledger accounts for every selected source slide and keeps every visually distinct teaching example;
- the Table of Contents matches the final headings;
- notation, examples, contrasts, and numerical claims match the source;
- every substantive visual family is retained or specifically justified;
- every asset is source-faithful, uses an explicit source-relative percentage width, and has concise alt text plus a self-contained detailed image description;
- every final image has been viewed on the white page at that delivered size and compared with its source slide;
- the transparent exterior has no unintended canvas, purposeful internal panels remain, unbacked light text is solid black with no contour or halo, and panel-backed white text remains white;
- Markdown links resolve and HTML has a white page with byte-identical embedded images and expandable image descriptions; and
- the notes read as a complete course text for someone who has neither the video nor the slides.
