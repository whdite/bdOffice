# BigDogOffice command reference

Run commands on the agent's execution host. Examples use `bigdogoffice` as shorthand for the verified launcher. Use paths relative to the task workspace or quoted absolute paths. Keep working files in the task folder. Run `bigdogoffice --help` to check for features added after your build.

## Read first

- `bigdogoffice capabilities --json` reports configuration. A configured service may be untested. `--probe` sends real requests and is only for an authorized connectivity check.
- `bigdogoffice info "input.docx" --json` reports file structure. `bigdogoffice selection "input.docx" --json` asks the live editor for its current selection. Do not assume unsaved edits are on disk.
- `bigdogoffice guide docs --index --json` lists operations. Narrow a query with the operation name, for example `bigdogoffice guide sheets format_range --json`. `--fingerprint` checks for schema changes. Use the installed guide to resolve an uncertain field.
- `--ops` and `--cells` accept a UTF-8 JSON file or `-` for standard input where supported. Prefer a file to inline shell quoting. A dry run does not count as a save. Use a new `--out` for a copy and leave `--force` off unless replacement was authorized. Do not try to force an open editor's file.

## Word

```sh
bigdogoffice create --type docx --from brief.md --out report.docx --json
bigdogoffice docs read report.docx --range 0-8 --full --json
bigdogoffice docs read report.docx --styles --sections --header-footer --json
bigdogoffice docs apply report.docx --ops edit.json --dry-run --json
bigdogoffice docs apply report.docx --ops edit.json --out revised.docx --json
bigdogoffice docs check revised.docx --json
bigdogoffice docs read revised.docx --full --json
```

Write headings, lists and tables structurally. For an edit, use the original block indexes and styles. A simple insertion after the first block is `[{"op":"insert_content","afterBlockIndex":0,"html":"<p>Approved.</p>"}]`. Use `--html` for a structured excerpt, `--max-chars` to bound previews, or `--comments`, `--revisions`, `--fields`, `--notes` and `--properties` to inspect specific parts. Check header, footer, fields, styles and section changes through their matching read modes.

Some builds accept `--word-brief brief.txt` or `--no-generator-fields` when creating a document. Use `docs tool` only for a native call described by the installed help. `--track --author "Reviewer"` requests tracked edits. For redlines use `bigdogoffice docs compare old.docx new.docx --out review.docx --granularity word --json`. Optional comparison settings include `--ignore whitespace,case` and `--date` with an ISO timestamp. Preserve provenance and don't invent a reviewer.

## Spreadsheets

```sh
bigdogoffice create --type xlsx --from table.json --out budget.xlsx --json
bigdogoffice sheet read budget.xlsx --sheet Budget --range A1:D20 --formats --json
bigdogoffice sheet apply budget.xlsx --cells cells.json --dry-run --json
bigdogoffice sheet apply budget.xlsx --cells cells.json --out updated.xlsx --json
bigdogoffice sheet check updated.xlsx --json
```

Use `{"sheets":[{"name":"Budget","rows":[["Item","Qty","Price","Amount"],["Apples",2,3,"=B2*C2"]]}]}` as a table input and `[{"sheet":"Budget","cell":"B2","value":4}]` for an edit. Read the resulting values and formulas. For charts, filters or formatting use `sheet apply --ops` and the sheets guide. CSV and TSV retain date text, identifiers and strings starting with `=`. Set `--infer-dates` on create only when ISO date cells are requested. Use JSON to supply formulas. Check `--header` and `--decimal` against the data. Inspect `formulaAudit` after binary import and address any `stale_cache` or missing relationship findings before reporting totals. Read large sheets selectively with `--cols A,C:E`, `--where formula`, `--max-rows` or `--stats` where supported. Check the truncation indicator. Preserve identifiers and leading zeros.

`bigdogoffice sheet links budget.xlsx --json` lists external references. Only use `--update` when access to the linked files is intended. `--break` permanently substitutes cached values for the specified one-based link indexes. For an output CSV use `--neutralize-formulas` when required for untrusted cell contents.

## Presentations

For a new deck, read `bigdogoffice guide slides design` and `bigdogoffice guide slides spec`. Use the user's source material, branding, aspect ratio and assets. Build a coherent outline with an intended claim and evidence per page. Keep a short `deck/style.md` alongside the outline. Use separate, ordered page files. Ask for an outline review only when requested or blocked by an essential choice.

```sh
bigdogoffice slides check deck/outline.json --json
bigdogoffice slides check deck/pages/01.json --page 0 --json
bigdogoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck.pptx --json
bigdogoffice slides audit deck.pptx --json
bigdogoffice render deck.pptx --out shots --grid --json
```

Inspect the generated slides. Check clipping, unintended overlap, titles and key numbers. Rebuild one designed slide with `bigdogoffice slides replace deck.pptx --slide 0 --spec deck/pages/01.json --json`. Some builds support `--render` and `--audit` during creation. For an existing presentation use `bigdogoffice slides read source.pptx --slide 0 --full --layouts --units px --json`, then `slides apply --ops` with the current element IDs. Read IDs again after editing. Preserve other slides. `slides render` accepts `--scale`.

When supported, find layouts with `bigdogoffice slides templates --query report --layout comparison --limit 3 --json` or `bigdogoffice slides resources --query overview --kind layout --json`. Use a returned `--template-id` or `--resource-id` with `template-page` or `resource-page` and `--draft page.json`. `--include-source` requests the source illustration where available. Do not invent template IDs or silently substitute a template for a user-provided file.

## PDF, Markdown and HTML

```sh
bigdogoffice pdf read review.pdf --page 1 --json
bigdogoffice pdf apply review.pdf --ops notes.json --out annotated.pdf --json
bigdogoffice md read brief.md --range 1-10 --json
bigdogoffice md apply brief.md --ops edit.json --out new.md --json
bigdogoffice html read page.html --full --json
bigdogoffice html apply page.html --ops edit.json --out revised.html --json
```

Use these edits only if the installed command advertises them. Markdown supports `replace_text` with `find` and `replace` or a one-based `startLine` and `endLine`. HTML uses fresh element IDs, for example `[{"op":"set_text","sid":3,"text":"Summary"}]`. For a PDF, `[{"op":"annotate","type":"note","page":1,"contents":"Reviewed"}]` adds a note. PDF pages start at one. An image-only scan may have no readable text layer. For encrypted files, only use `--password` through an authorized secure input path and keep secrets out of transcripts and shared files.

## Conversion, templates and multi-file work

```sh
bigdogoffice convert input.docx --to md --out source.md --json
bigdogoffice convert budget.xlsx --to csv --sheet Budget --out budget.csv --json
bigdogoffice convert report.docx --to pdf --out report.pdf --json
bigdogoffice merge template.docx --data values.json --strict --out filled.docx --json
bigdogoffice office read budget.xlsx --range A1:D20 --json
bigdogoffice office apply report.docx --ops patch.json --dry-run --json
bigdogoffice office run --ops plan.json --json
```

Use `convert --help` for available pairs. Convert old formats to a supported working copy first. A Markdown export is a text source and does not preserve all layout or media. `merge` fills named `{{key}}` placeholders. Use `create --type pdf --from` or `convert --to pdf` for a rendered output. Some conversions and all page renders require the installed desktop on that host.

For WPS compatibility, prefer standard DOCX, XLSX and PPTX. When the user explicitly requests a WPS extension, check `convert --help` first. Windows with local WPS Office supports DOCX/Markdown/HTML → `wps`, XLSX → `et`, PPTX → `dps` and PDF → `wps`, `et` or `dps`. Use a new output path and check `detail.verified`. If WPS is unavailable, explain the requirement and offer the corresponding standard format. Never just rename the file.

`office run` accepts an ordered JSON array of argument arrays. Use paths for inputs, omit the executable and the per-step `--json`. Example `[["create","--type","docx","--from","brief.md","--out","report.docx"],["docs","read","report.docx","--full"]]`. Earlier writes remain if a later step fails. Read `detail.completed`, `failedStep` and `unstarted` before continuing. Older builds can run the equivalent commands separately.

## Verification and recovery

For `docs check`, `sheet check` and `slides audit` inspect `detail.issues` even when exit code is zero. Verify affected content and the saved output, not only the existence of a file. For visual work, `bigdogoffice render report.docx --out pages --grid --cols 3 --tile 320 --json` produces a contact sheet where supported. Inspect a specific page with `--page` or an element with `--el` and `--pad`. Use `bigdogoffice open report.docx --block 0` only to show the result when asked. Other navigation targets include `--range`, `--slide` and `--page`.

Exit 1 indicates a usage or operation problem. Re-read the target and repair the operation. Exit 2 covers file and path problems. Respect allowed roots, check paths and choose a new output where appropriate. Exit 3 covers failed conversion or execution. Exit 4 means the required application is unavailable. Inspect `error`, `detail`, `suggestion` and `warnings`. Prefer atomic batches. `--best-effort`, `--stop-on-error` and slide `--isolation per_op` can produce partial writes. Do not replay successful operations.

## Optional online and integration commands

- `bigdogoffice search "query" --max 5 --json` returns sources. Use `--images` for pictures and `bigdogoffice search "https://example.org/" --fetch --json` for page text when supported. Inspect returned evidence.
- `bigdogoffice image "prompt" --aspect 16:9 --size 1k --out cover.png --json` uses the image provider. `--model` selects a supported model. The prompt-only route rejects `--ref`. `bigdogoffice media "clip.mp4" --ask "Describe the chart" --json` may send the file to the configured provider.
- For a requested integration check use `bigdogoffice skill list --json` or, on newer builds, `bigdogoffice skill doctor orca --json`. Add `--verify` only to check the running local Orca catalog. A tool loading a Skill may still need permission to run local commands. Custom installation uses `--dir`. An exported ZIP contains instructions, not an office engine.
- When explicitly asked to set up a host on a recent build, preview `bigdogoffice skill setup codex --mode both --dry-run --json`. The modes are `skill` (Skill and user CLI), `mcp` (local stdio server only) and `both`. See `bigdogoffice mcp list --json` for registration status. Check the exact plugin and permissions with the user before providing an Orca `--orca-approval` fingerprint. Never grant it automatically.
- `bigdogoffice mcp` serves a tool catalog. `--compact-schemas` reduces schema size. `--http`, `--host` and `--token` relate to the separate network service. No HTTP server or credentials are needed for local stdio.
