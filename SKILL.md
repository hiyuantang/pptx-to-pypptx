---
name: pptx-to-pypptx
description: "Use when the user wants to migrate, edit, inspect, round-trip, or upgrade a PowerPoint deck through python-pptx code, or turn its speaker notes and slide visuals into learner-facing lecture notes. Triggers on 'migrate pptx to python', 'python-pptx project', 'pptx to python-pptx', 'turn deck into code', 'sync pptx changes to code', 'inspect slide', 'what is on this slide', 'generate lecture notes', 'turn speaker notes into lecture notes', 'lecture notes Markdown', 'extract slide visuals', 'upgrade the pptx-to-pypptx skill', or any request to recreate, inspect, maintain, or derive lecture materials from a .pptx."
---

# PPTX ⇄ python-pptx Round-Trip Skill

Turn an existing `.pptx` into a maintainable `python-pptx` project, edit the code, and regenerate the deck. The generated code recreates all common PowerPoint features, so the workflow is a single round-trip loop.

Replace `<pptx-to-pypptx-dir>` below with the directory that contains this `SKILL.md`.

## Rules

- **Target & iteration.** The **initial target** is the `.pptx` the user gave you; it is **read-only** — never overwrite, modify, or move it. After the first build the working target becomes **`out/<filename>.pptx`** (unless the user names a different file). Every successful build is archived to `backup/`, so you can edit the `out/` file freely and roll back.
- **Run the scripts; don't hand-craft XML.** The scripts handle extraction, codegen, and rebuilding. Your job is to pick the right one and act on its reported status. Run them as documented — don't pre-emptively edit, move, rename, or delete files.
- **Lecture notes are a core output.** For any lecture-note request, read [`references/LECTURE_NOTES.md`](./references/LECTURE_NOTES.md) completely before acting. Follow its source-to-notes content audit, concept-based Markdown structure, complete instructional-visual coverage, PowerPoint-native fidelity, source-relative sizing, concise alt text plus a detailed description for every retained image, `lecture-notes-assets/` contract, optional standalone HTML workflow, and quality gate. The target is a stand-alone replacement for studying the lecture, never a generic summary.
- **Lecture-note work is read-only.** Use the named PPTX or an existing generated project's current `out/<name>.pptx` exactly as it is. Do not run `autosync.py`, scaffold, build, repair, rewrite, or create a modified deck copy merely to produce notes.
- **Execute deterministic steps decisively — don't overthink them.** These scripts are deterministic and print an explicit status. Run the right one and act on that line; do **not** re-run "to be sure", re-verify its work, or inspect slides unless the status or the user asks. Trust these success signals and move on:
  - `autosync.py` → `OK` (nothing to do — proceed) · `SYNCED` (code updated — proceed) · `SKIPPED` (do what the message says).
  - `build_deck.py` → `Wrote …` followed by `Validator passed …` and `Recorded round-trip sync state …`.
  - `generate_slides.py` → one `Generated …` line per requested slide.
  - `sync_slide_numbers.py` → the printed rename/delete/reserve plan (add `--apply` to act).
  - `detect_project.py` → the JSON `projects` array (exit 1 only means "none found").
- **Slide-number sync.** Always use `sync_slide_numbers.py` to add, remove, or reorder slides. Never manually rename or delete `slides/s*.py`.
- **Skill core is off-limits.** Don't edit anything under `<pptx-to-pypptx-dir>/` (templates, scripts, helpers) — including `lib/shapes.py` — unless the user explicitly asks you to fix or upgrade the skill itself. For deck work, only edit generated project files (`slides/*.py`, `lib/design.py`, etc.).
- **Preserve human files.** `scaffold.py` only overwrites its own generated files (`build_deck.py`, `slides/*.py`, `lib/*.py`, `lib/base.pptx`, `assets/`, `backup/`). Never delete a `.pptx` a human placed in the project root or `out/` unless the user asks.
- **Backups.** `backup/` keeps the last 10 successful builds (`backup_YYYYMMDD_HHMMSS.pptx`). You may copy one back into `out/` or the project root if the user wants to restore a version.

## What you need

- The **target** `.pptx` to recreate or keep in sync.
- Python with `uv`.
- These packages in the **project-root** environment (add to `pyproject.toml`/`requirements.txt`, then `uv sync` from the project root):
  - `python-pptx>=1.0.0`, `cairosvg>=2.0`, `pillow>=10.0`, `pillow-heif>=1.0`
- Microsoft PowerPoint on macOS for direct transparent-PNG lecture-note object exports; Pandoc for standalone lecture-note HTML.

## Project layout this skill produces

```
my-deck/
├── build_deck.py              # orchestrator: imports slides/ in filename order
├── backup/                    # last 10 successful builds for rollback
├── assets/                    # media + freeform SVGs extracted from the target
├── lib/
│   ├── design.py              # colors, fonts, layout constants (edit to match deck)
│   ├── shapes.py              # add_box, add_shape, add_image, add_connector, add_chart, ...
│   ├── authors.json           # comment author identities (only if the deck has comments)
│   ├── comments.py            # compiles shapes.add_comment() calls into comment parts
│   ├── roundtrip_state.py     # shared sync-state helper (auto-sync + build_deck)
│   └── base.pptx              # template shell (masters/layouts/theme, no slides); build input
├── slides/
│   ├── s01_title.py           # one file per slide; deck number = filename order
│   └── s02_outline.py
├── out/
│   └── my-deck.pptx
├── lecture-notes.md          # optional learner-facing notes, created when requested
├── lecture-notes.html        # optional self-contained companion, when requested
├── lecture-notes-assets/     # optional final visuals linked from lecture-notes.md
└── .roundtrip_state.json      # marks the deck version the code is in sync with (auto-sync)
```

- **One file per slide**, imported by `build_deck.py` in sorted filename order (that order assigns deck numbers).
- **Chrome is normal shapes** — title bars, footers, separators, and slide numbers are drawn inside each slide file via `shapes.py`; there is no separate chrome module.

## Commands

`scripts/*.py` are the tools you run (`uv run python <pptx-to-pypptx-dir>/scripts/<name> ...`). `scripts/helpers/` holds their shared internals — never run or edit those.

| Command | What it does |
|---|---|
| `scaffold.py` | Create the project structure, copy assets, capture the base deck (`lib/base.pptx`: masters/layouts/theme, no slides), capture comment authors into `lib/authors.json`, and auto-detect the footer into `lib/design.py` (`FOOTER_TEXT`). The built deck is named after `<output-dir>`. Does **not** generate slide code or a `pyproject.toml`. |
| `autosync.py` | **Run this first** on deck editing and round-trip tasks, but never for read-only lecture-note generation (see **Auto-sync** below). Detects whether `out/<name>.pptx` changed since the last build/sync and, if a human edited it, regenerates the affected `slides/*.py`. Deck→code only (never rebuilds), mechanical (no TODO review), auto-detects changed slides, and never errors out — a cheap no-op when nothing changed. |
| `generate_slides.py` | Fully overwrite selected `slides/sNN_*.py` from the target. `--slides` is required (`4` \| `2-5` \| `3,7,9`); there is no `all`. |
| `sync_slide_numbers.py` | Reserve slots (`--add`) or close gaps (`--delete`) by renaming `slides/s*.py`. Run **before** `generate_slides.py`; only renames/deletes files. Add `--apply` to act (default is a dry run). |
| `extract_slide.py` | Dump a slide's shape IDs, names, hierarchy, position, size, text, fill, font, z-order, and `[HIDDEN]` state, plus any **PowerPoint comments**. Use `--verbose` for detail and `--json` for machine output. Accepts `all`. |
| `extract_notes.py` | Export slide-numbered speaker notes directly from a `.pptx` (`--target`) or generated `slides/*.py` (`--project-dir`). Review the corresponding source slides in Microsoft PowerPoint. |
| `extract_lecture_assets.py` | Extract Markdown-compatible embedded visual candidates from selected slides without flattening existing transparency. Deduplicate them and write a provenance manifest with slide usage, transforms, exact repeats, composite render candidates, and unresolved media. |
| `prepare_lecture_asset.py` | Prepare one PNG from an extracted raster or selected native objects (`--shape-ids`). It opens the deck in PowerPoint, temporarily isolates and copies the requested objects only in memory, stores PowerPoint's native transparent PNG representation, and closes without saving. When a single PowerPoint object does not advertise PNG on the clipboard, PowerPoint's own Save as Picture command supplies the exact raster, which the helper normalizes to the required PNG container without redrawing it. It then trims the transparent exterior, can remove an explicitly identified flat cutout backdrop, and, for native selections containing text, changes otherwise-unbacked light foreground to solid black for the white notes page while preserving light content on intentional panels and enclosed white-filled illustrations. It prints the source-relative percentage width, never adds an outline, halo, or background, and never rewrites the PPTX package; close the deck before running it. |
| `finalize_lecture_notes.py` | Remove marked temporary slide previews and internal source-slide provenance from an edited draft. Refuse unedited `# Speaker Notes:` or `## Slide N` structure. |
| `validate_lecture_notes.py` | Check mechanical completeness: every selected source slide and every slide with speaker narrative has a content-ledger account, every selected slide has a visual-ledger decision, kept asset filenames match the Markdown, image links and source-relative widths are valid, every retained image has a nonempty detailed description block, the nested Table of Contents is complete, math delimiters are supported, and source files plus ledgers are hashed into the JSON report. Source/final word counts and opaque-raster counts are diagnostics only. The validator does not decide whether a visual is useful, faithful, sufficiently transparent, well selected, or well described; the agent decides those questions by viewing the source and final images. It exits nonzero only for mechanical errors. |
| `build_lecture_html.py` | Build the final Markdown into deterministic white-background standalone HTML, preserve every detailed image description as an expandable disclosure, embed every final asset, and byte-verify each embedded payload. |
| `add_comment.py` | Leave a **Claude-authored** comment on a slide (`--project-dir`, `--slide`, `--text`). Adds a `shapes.add_comment(...)` call to the slide's file so it attaches on the next `build_deck.py`. Use it when your edit is substantial, fixes a perceived error, or addresses an existing comment — see **Annotating your own changes** below. |
| `migrate_comments.py` | One-time: move a pre-existing project's `comments/` XML store into its slide files (`--project-dir`, `--apply`). Reads the built deck as the source of truth. Only needed for projects scaffolded before comments moved into `slides/*.py`. |
| `list_layouts.py` | List layout indices in a deck (for a slide's `LAYOUT` constant). |
| `detect_project.py` | List existing projects (current dir or one level down) with each one's slides, backups, and output path. Run before a partial update. Returns a `projects` array (`count` 0 → exit 1). |
| `build_deck.py` | *(inside the project)* Build `slides/` into `out/<name>.pptx`, archiving the prior build to `backup/`. Self-contained and takes no arguments — it uses the bundled `lib/base.pptx` for masters/layouts/theme. On success it stamps `.roundtrip_state.json` so auto-sync never mistakes this build for a human edit. **Refuses to run while the deck is open in PowerPoint** (detects the `~$<name>.pptx` owner-lock; an open deck's next Save would clobber the build). Close the deck first, or `PPTX_FORCE_BUILD=1` for a stale lock. |
| `recapture_base.py` | Refresh a project's `lib/base.pptx` from an edited deck (default source: its `out/<name>.pptx`) after you change masters/layouts/theme in PowerPoint. Non-destructive — only rewrites `lib/base.pptx`, never touches `slides/`. |

Canonical invocations:

```bash
# Scaffold a new project from the target deck (the built deck is named after <output-dir>)
uv run python <pptx-to-pypptx-dir>/scripts/scaffold.py \
  --target "<target.pptx>" --output-dir <output-dir>

# Generate slide code (accepts 14 | 8-12 | 4,5,9 — no "all")
uv run python <pptx-to-pypptx-dir>/scripts/generate_slides.py \
  --target "<target.pptx>" --project-dir <output-dir> --slides 1-5

# Build (self-contained; uses lib/base.pptx). Run with --directory so
# build_deck.py's relative imports resolve; uv resolves the env from the root.
uv run --directory <output-dir> python build_deck.py

# Auto-sync code from a PowerPoint edit — run first on any deck task (cheap
# no-op when nothing changed). Auto-detects and regenerates only changed slides.
uv run --directory <output-dir> python <pptx-to-pypptx-dir>/scripts/autosync.py \
  --project-dir <output-dir>

# Recapture lib/base.pptx after editing masters/layouts/theme in PowerPoint
uv run python <pptx-to-pypptx-dir>/scripts/recapture_base.py --project-dir <output-dir>

# Reserve slots 3 and 6 (or --delete 2,5 to close gaps); default is a dry run
uv run python <pptx-to-pypptx-dir>/scripts/sync_slide_numbers.py \
  --project-dir <output-dir> --add 3,6 --apply

# Inspect a slide without a screenshot
uv run python <pptx-to-pypptx-dir>/scripts/extract_slide.py "<target.pptx>" 7 --verbose

# Extract lecture-note source material directly from a deck
uv run python <pptx-to-pypptx-dir>/scripts/extract_notes.py \
  --target "<target.pptx>" --slides all \
  --output /tmp/lecture-source/speaker-notes.md
uv run python <pptx-to-pypptx-dir>/scripts/extract_lecture_assets.py \
  "<target.pptx>" --slides 1-20 --output-dir /tmp/lecture-candidates \
  --manifest /tmp/lecture-assets.json

# Export a diagram assembled from native shapes, arrows, text, and callouts.
uv run python <pptx-to-pypptx-dir>/scripts/extract_slide.py \
  "<target.pptx>" 12 --json --verbose
uv run python <pptx-to-pypptx-dir>/scripts/prepare_lecture_asset.py \
  --target "<target.pptx>" --slide 12 --shape-ids 7,9,10,12 \
  --output lecture-notes-assets/model-flow.png --padding 20

uv run python <pptx-to-pypptx-dir>/scripts/finalize_lecture_notes.py \
  /tmp/lecture-notes.draft.md --output lecture-notes.md
uv run python <pptx-to-pypptx-dir>/scripts/validate_lecture_notes.py \
  lecture-notes.md --assets-dir lecture-notes-assets \
  --source-pptx "<working-deck.pptx>" \
  --source-notes /tmp/lecture-source/speaker-notes.md \
  --content-ledger /tmp/lecture-source/content-coverage-ledger.md \
  --visual-ledger /tmp/lecture-source/visual-coverage-ledger.md \
  --report-json /tmp/lecture-source/validation-report.json
uv run python <pptx-to-pypptx-dir>/scripts/build_lecture_html.py \
  lecture-notes.md --assets-dir lecture-notes-assets \
  --output lecture-notes.html --overwrite

# Leave a concise Claude-authored comment on slide 71 (attaches on next build)
uv run python <pptx-to-pypptx-dir>/scripts/add_comment.py \
  --project-dir <output-dir> --slide 71 \
  --text "Corrected data-size figure per reviewer note: ~20-33 GB, not 40 TB."
```

## Workflow

### Generate lecture notes

Lecture notes are a first-class derivative of the deck, not slide-by-slide speaker-note extraction. Read and follow [`references/LECTURE_NOTES.md`](./references/LECTURE_NOTES.md) in full. It defines how to:

- preserve all teaching content instead of summarizing it;
- inspect the actual slides in Microsoft PowerPoint and retain every useful visual relationship through exact object selection;
- keep concrete teaching scenes and every pedagogically distinct progressive state, rather than dismissing them as decoration or retaining only a later solution state;
- use Markdown for prose, lists, tables, code, and math;
- preserve transparent exteriors, intentional internal panels, and source-relative image sizes;
- render unbacked light text as solid black on the white page, never as white text with a dark contour;
- give every retained image concise alt text and a self-contained detailed description that remains expandable in HTML;
- review every final asset by sight at its delivered size against the source slide; and
- deliver validated Markdown plus white-background, byte-embedded standalone HTML when requested.

Do not edit, autosync, scaffold, rebuild, repair, or copy the deck merely to create lecture notes. If a generated project is the source, work directly from its existing current output. Use the deterministic source-extraction and validation scripts defined in the reference workflow; reserve agent judgment for prose transformation and teaching-purpose visual selection.

### New project (initial migration)

1. **Inspect** the current directory with `detect_project.py`. If a project already exists, ask the user whether to use it or scaffold a new folder — multiple projects can coexist, so only scaffold when the target location is confirmed.
2. **Scaffold** from the target (`scaffold.py`).
3. **Generate** code for **all** slides (`generate_slides.py --slides 1-N`).
4. **Build once** (`build_deck.py`). Don't build again until there are edits or a regeneration. This first build stamps `.roundtrip_state.json`, the baseline for auto-sync.
5. **Check for TODOs** in the generated `slides/s*.py`. No `# TODO` → the deck is done. TODOs → implement them, improve the skill, or flag them to the user.
6. **Tell the user** they can now edit `out/<name>.pptx` in PowerPoint; next time they ask you to work on the deck you'll run `autosync.py` and pull those edits back into code automatically (they don't have to say which slides changed).

### Auto-sync a PowerPoint edit (run this first for deck edits, never lecture notes)

The user may edit `out/<name>.pptx` in PowerPoint between turns. **At the start of a deck editing or round-trip task — before you read or regenerate slide code — run `autosync.py`** so the code reflects those edits. Lecture-note generation is read-only and does not run it.

```bash
uv run --directory <output-dir> python <pptx-to-pypptx-dir>/scripts/autosync.py \
  --project-dir <output-dir>
```

It compares the deck against `.roundtrip_state.json` and, if the user edited it, regenerates the affected `slides/*.py` (or all slides on an add/delete/reorder) and re-stamps the marker. It **auto-detects which slides changed**, so the user never has to say. It always prints exactly one status line — act on it and continue, don't re-check:

- `autosync: <name>: OK — …` → nothing changed; the code already matches the deck. **Proceed.**
- `autosync: <name>: SYNCED — N slide(s) [..]; code now matches the deck.` → code updated. **Proceed** (no need to inspect the synced slides).
- `autosync: <name>: SKIPPED — …` → couldn't sync; do what the message says (usually re-scaffold, or the deck is broken).

A status line may end with `(comments synced on slide(s) [..])`: auto-sync also mirrors the deck's **modern comments** back into the affected `slides/*.py` files, so a human reply or deletion made in PowerPoint sticks and the next build no longer resurrects a removed comment. This runs even when no slide changed — comments live in their own part, so a reply leaves every slide hash untouched. Only the fenced comment region of each file is rewritten; hand-written slide code is never touched. `comment patch FAILED on slide(s) [..] — will retry` means a file was left as-is and the marker was not advanced, so the next run tries again.

What auto-sync deliberately does **not** do — handle these yourself:

- It never rebuilds the deck, never reviews `# TODO`s, and never runs `recapture_base.py`. After a sync, check the regenerated files for new `# TODO`s if the user cares.
- If the user changed **masters/layouts/theme** in PowerPoint, auto-sync only refreshes slide code — run `recapture_base.py` to bake in the new layouts.
- Pure inspection (`extract_slide.py`) reads the live deck directly, so you don't need auto-sync just to answer "what's on slide N?" — only before editing or building **code**.

> Auto-sync is the fast path for "the human edited the deck." The **Partial update** steps below are the manual equivalent for finer control (choosing slides, TODO review, structural changes).

### Partial update (human edited a `.pptx`)

By default, assume the human edited the working deck at `out/<filename>.pptx`. Treat the original target as the source only if the user explicitly says they edited it.

1. **Detect** the project with `detect_project.py` to confirm its structure (`build_deck.py`, `slides/`, `lib/`, `assets/`) and locate `slides/`.
2. **If slides were added or deleted**, run `sync_slide_numbers.py` (`--add` / `--delete`, see Commands) to reserve slots or close gaps first.
3. **Generate** only the affected slides (`generate_slides.py --slides 3,7,12`). Do **not** run `scaffold.py` again.
4. **Build** with `build_deck.py`. (If the human changed masters/layouts/theme in PowerPoint, first run `recapture_base.py --project-dir <output-dir>` to bake the new layouts into `lib/base.pptx`.)
5. **Check for TODOs** in the regenerated files. (Optionally spot-check the output.)

> **Agent rule:** No need to visually inspect slides unless the user asks. Use `extract_slide.py` to see what is on a slide without screenshots. Success = the requested slides regenerate with no unexpected `# TODO` comments.

### Upgrade the skill

Triggered by "upgrade the pptx-to-pypptx skill." Update the skill, review what changed, then migrate projects only when required.

1. **Identify the installation type.** Treat the skill as a standalone checkout only when its directory is the Git repository root. If Git resolves to a parent project—or no repository—treat it as a project-scoped vendored install; do not pull the parent project.
2. **Update and diff.** Pull a standalone checkout. For a vendored install, clone the canonical upstream in scratch space, compare it with the installed folder, and apply the upstream changes without copying `.git/` or overwriting local customizations. No diff means it is already current.
3. **Re-read `SKILL.md` if it changed** — your loaded copy is now stale.
4. **Decide.** Migrate only if the diff touched **`scripts/`** or **`template/`**. Docs-only (`*.md`, `LICENSE`, `references/`) → report "no migration needed" and stop.
5. **Re-baseline each project** (`detect_project.py`) from its own `out/<name>.pptx`:
   1. **Build** (`build_deck.py`), then **commit** the project — re-scaffolding resets `lib/design.py`, re-syncs `assets/`, and empties `slides/`.
   2. **Re-scaffold in place** (`scaffold.py --target <output-dir>/out/<name>.pptx --output-dir <output-dir>`).
   3. **Regenerate all slides** (`generate_slides.py --slides 1-N`).
   4. **Build** (`build_deck.py`) and check for new `# TODO`s.

### Direct code edits / free inspection

You can edit the generated Python directly without touching the target. See [`references/SLIDE_FORMAT.md`](./references/SLIDE_FORMAT.md) for the required file layout and helper conventions.

Canonical round-trip:

1. **Edit** `slides/s*.py` (or `lib/shapes.py`).
2. **If you add or remove slide files**, run `sync_slide_numbers.py` to keep indices contiguous.
3. **Build** with `build_deck.py`.
4. **Canonicalize** each edited slide by regenerating it from the freshly built output, so the code matches what `python-pptx` actually serialized:
   ```bash
   uv run python <pptx-to-pypptx-dir>/scripts/generate_slides.py \
     --target "<output-dir>/out/my-deck.pptx" --project-dir <output-dir> --slides 7
   ```
5. **Build again** to verify.

Use `extract_slide.py` (text or `--json`) whenever you need the facts about a slide — positions, sizes, text, fills. Work in small batches: **3–5 slides at a time**, or **one at a time** for complex diagram slides.

### Annotating your own changes (leave a comment)

When you change a slide, leave a concise comment on it — authored as **Claude** — so the human reviewers can see what you did and why. Do this **only** when the change is worth a reviewer's attention:

- **Substantial** — you rewrote/restructured content or notes, not just reformatted or fixed a typo.
- **Corrected a perceived error** — say what was wrong and what you changed it to (e.g. a wrong figure, a contradiction with the on-slide text, a broken example). This is your judgment, so flag it for a human to confirm.
- **Addressed an existing comment** — reference the reviewer's point and describe how the edit resolves it.

Do **not** comment on routine passes (spelling out contractions, teleprompter reformatting, adding an end marker, etc.) — that would just add noise.

Keep it to one or two sentences, factual, no preamble. Run it after editing and before the build (the comment attaches on the next `build_deck.py`):

```bash
uv run python <pptx-to-pypptx-dir>/scripts/add_comment.py \
  --project-dir <output-dir> --slide 71 \
  --text "Corrected data-size figure: BooksCorpus + Wikipedia is ~20-33 GB, not 40 TB (addresses reviewer note)."
```

The comment is pinned at slide level and rides the round-trip like any other. Notes:

- It appears in `out/<name>.pptx` only after the next build.
- Until then the call carries `pending=True`, which tells the deck→code mirror the comment is unbuilt rather than deleted. The flag clears itself on the first auto-sync after a build; don't hand-edit it.
- It behaves like a **normal** PowerPoint comment: a human reviewer can reply to it or delete it in PowerPoint, and `autosync.py` mirrors that change back into the slide file on the next deck task (so a deleted comment is not resurrected, and replies are kept).

## Supported features

The generator and `lib/shapes.py` round-trip all commonly used PowerPoint constructs:

- Preset shapes (rectangles, rounded rectangles, ovals, triangles, arrows, chevrons, parallelograms, stars, …); non-listed presets are preserved rather than downgraded to rectangles.
- Lines and straight/elbow/curved connectors with color, width, dash, heads, cap, compound style, rotation, and shape connections.
- Solid, theme, gradient, and pattern fills; no-fill; and style references (`lnRef`/`fillRef`/`effectRef`).
- Rich text: multiple paragraphs and runs; font, size, color, bold/italic/underline/strike, super/subscript, highlight, hyperlinks; paragraph alignment, indentation, bullets (char and auto-numbered), and spacing.
- Shape effects — shadow, glow, reflection, soft edge.
- Images with cropping and luminance adjustments. Native: PNG/JPEG/GIF/BMP/TIFF/WMF/EMF (EMF is embedded as `image/x-emf`, not the `image/x-wmf` Pillow would infer, so it renders instead of showing a blank box). SVG is rasterized; WebP/HEIC/HEIF convert via Pillow (`pillow-heif` for HEIC); WDP/JPEG-XR needs ImageMagick. Freeform/custom shapes are exported as SVG assets and placed via `add_image`, so arbitrary vector artwork survives.
- "Sketch"/hand-drawn line style (`ask:lineSketchStyleProps`): PowerPoint rewrites the shape's geometry into a wavy `custGeom` but stashes the real preset in the sketch extension. That preset is recovered so the shape round-trips as a crisp native preset (rect, arrow, …) with its dashed line intact, rather than a rasterized freeform with broken edges. The decorative hand-drawn wobble is dropped.
- Tables with per-cell fills, borders, alignment, margins, row/column sizes, and merged cells.
- True group shapes with group-relative child positioning.
- Charts — preserved as verbatim chart-part XML when the part is relationship-free (`c:externalData` is stripped; rendering uses cached values), so multi-group charts, per-point colors, and styling survive; otherwise rebuilt from parsed categories/series.
- Embedded video/movie shapes with poster frames.
- Slide backgrounds (solid and gradient) and speaker notes.
- Hidden slides — re-emitted as `shapes.set_slide_hidden(slide)`; `extract_slide.py` reports them.
- Native Office Math (`m:oMath` / `a14:m`) in text runs, preserved as editable equations.
- Modern threaded comments — emitted into each slide file as `shapes.add_comment(...)` calls, so reviewer feedback is visible right where the slide is edited, and compiled back into real comment parts on every build (author, timestamp, text, thread replies, and resolved state survive). `extract_slide.py` prints them. Comment edits made later in PowerPoint (replies, deletions, resolutions) are mirrored back into the slide files by `autosync.py` at the start of a deck task, so they round-trip like slide edits. Every thread is pinned at **slide level**: shape and text-range anchors reference source-deck shape ids and character offsets that don't survive regeneration, so they are dropped rather than kept as dangling anchors. Claude can also **add its own** comments via `add_comment.py` (author "Claude") to annotate the changes it makes — see **Annotating your own changes**.

Anything truly exotic (custom geometry that can't be vectorized, SmartArt, animations, transitions) becomes a `# TODO` comment in the generated slide file.

## Tips

- Always use the actual deck slide number (`slideN.xml`), not the descriptive function names inside `slides/`.
- Implement the hardest slides first (usually diagram slides); title, outline, and divider slides are quick.
- Lean on `extract_slide.py` for diagram slides where exact positions matter.
- Keep shared drawing code in `lib/shapes.py` so slide files stay focused on layout.
