<p align="center">
  <img src="assets/mascot.webp" width="106" alt="">
</p>

<h1 align="center">BigDogOffice · 大狗Office</h1>

<p align="center">
  <strong>An open-source office suite with AI that edits your files</strong><br>
  Read a PDF, check the numbers in Excel, and turn the results into editable PowerPoint slides.
</p>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img alt="Latest Windows release" src="https://img.shields.io/github/v/release/whdite/bdOffice?label=Windows%20x64&amp;color=225c49&amp;style=flat-square"></a>
  <a href="LICENSE"><img alt="Apache License 2.0" src="https://img.shields.io/badge/license-Apache_2.0-d69b35?style=flat-square"></a>
  <a href="README.md"><img alt="简体中文" src="https://img.shields.io/badge/README-%E4%B8%AD%E6%96%87-376698?style=flat-square"></a>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/api/download/windows"><strong>Download for Windows</strong></a> ·
  <a href="https://bdoffice.deepthink-x.com/">Website</a> ·
  <a href="https://bdoffice.deepthink-x.com/#watch">Demos</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">Tutorial</a> ·
  <a href="https://github.com/whdite/bdOffice/releases/latest">GitHub Releases</a>
</p>

[![BigDogOffice showing the AI conversation next to an editable slide comparing three venue quotes.](assets/showcase/slides.webp)](https://bdoffice.deepthink-x.com/guide#edit-slides)

<p align="center"><sub>Open day planning · Three source files, one budget workbook and two slides. <a href="https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip">Download sample files (ZIP)</a></sub></p>

**Major release** · [Windows 1.3.0 and Android 0.2.0](https://github.com/whdite/bdOffice/releases/tag/v1.3.0) add editable outlines, resumable slide generation, per-model reasoning controls, embedded media, assistant setup and mobile attachments. [Release notes](CHANGELOG.md)

## Try it with three files

1. **Open the desktop app.** You can edit files without setting up a model. To use AI, connect a provider under **Settings → AI Models**. [Configuration guide](docs/CONFIGURATION.md)
2. **Add the files.** Extract the sample ZIP and drop the Word brief, the Excel attendee list and the PDF venue quotes into the same conversation. The sample files are in Chinese and contain fictional data.
3. **Give the assistant a task.** Try changing the budget or headcount after your first run.

> We're expecting 36 people for our open day. The budget is CNY 7,500. Compare the capacity and cost of all three venues against the brief. Create an Excel workbook with formulas for the total and remaining budget. Create two PowerPoint slides, one recommending a venue and the other listing open questions. Save the results as `开放日测算.xlsx` and `开放日碰头会.pptx`. Keep the originals.

**Check the result.** For 澄明厅, the total should be `4,620 + 36 × 67 = 7,032`, leaving **CNY 468**. Change the headcount to check that the formulas recalculate. Then compare the slide recommendation with the workbook. [Follow the screenshots](https://bdoffice.deepthink-x.com/guide#add-files).

<details>
<summary><strong>See the workspace, PDF quote and workbook</strong></summary>

| Add the brief and files | Check the source |
| --- | --- |
| ![Three files attached to the same conversation](assets/showcase/workspace.webp) | ![Checking the venue quote in the original PDF](assets/showcase/pdf.webp) |

![Budget workbook showing the recalculated total and remaining budget](assets/showcase/sheet.webp)

</details>

## What you can do

| Files | Example task |
| --- | --- |
| **Word drafts and review notes** | Select a passage, ask for a revision in the sidebar and check the result in the document. |
| **Excel workbooks and replies** | Reconcile figures across files, keep formulas editable and create charts. Import CSV and TSV data. |
| **PowerPoint templates and outlines** | Import a PPTX or POTX template, use its slide size and branding, then refine individual slides. |
| **PDF contracts and scans** | Find the page behind a claim, ask about a selected region or convert the file for editing. |
| **Markdown and HTML** | Edit and preview source files, then export the finished content. |

[Watch four recorded workflows](https://bdoffice.deepthink-x.com/#watch) · [Explore the editors](https://bdoffice.deepthink-x.com/features)

## Downloads and data handling

| Option | What you get |
| --- | --- |
| [Windows x64](https://github.com/whdite/bdOffice/releases/latest) | The desktop app. See the [changelog](CHANGELOG.md). |
| [Android companion](https://bdoffice.deepthink-x.com/api/download/android) | Pair with the desktop to review conversations, tasks and files. The desktop calls your model provider and runs the file tools. [Pairing and self-hosting](docs/REMOTE.md) |
| [Build from source](docs/BUILD.md) | Build the desktop suite yourself. See the [Android build instructions](docs/MOBILE.md) for mobile. |

- **Files and models.** Files open and save locally. If you choose a hosted model, relevant task content goes to that provider and its charges may apply. Check your data-sharing requirements first. [Privacy](PRIVACY.md)
- **Review and recovery.** Choose automatic execution or confirm individual actions. Review the task history and undo supported changes. For important files, check the layout and formulas on a copy first.
- **Verify a download.** Official releases include SHA-256 checksums and Minisign signatures. [Verification steps](DOWNLOADS.md) · [Signing keys](SIGNING-KEYS.md)

## Automation and development

Choose **Skill + CLI**, **MCP** or **Both** under **Settings → Integrations** for Claude Code, Codex, Orca, OpenCode and WorkBuddy. Configure a single assistant or the detected group. Local stdio requires no network port. Review Orca's permission request when adding the plugin. Other assistants can import the [Office skill](skills/bigdogoffice/SKILL.md) or a ZIP. See [one-click setup and MCP](packages/cli/README.md#one-click-setup-and-mcp).

To use commands directly, follow the CLI setup in Integrations and open a terminal in the folder containing your files.

```sh
bigdogoffice info "参会名单.xlsx" --json
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI reference](packages/cli/README.md) · [Agent skill](skills/bigdogoffice/SKILL.md) · [Architecture and data flow](docs/ARCHITECTURE.md)

<details>
<summary><strong>Build instructions and repository map</strong></summary>

Install Node.js 24.14 or later in the 24.x line, npm 10+, stable Rust with edition 2024 support, and the [native dependencies for your platform](docs/BUILD.md).

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

| Directory | Responsibility |
| --- | --- |
| [apps/shell](apps/shell) | Desktop shell, workspaces, task execution and file permissions |
| [apps](apps) | Six editors, Android companion and remote service |
| [packages/agent-core](packages/agent-core) · [packages/ai-provider](packages/ai-provider) | Agent loop, tool calls and model adapters |
| [packages](packages) | File engines, conversion, rendering and the CLI |

</details>

## Contributing

[Open an issue](https://github.com/whdite/bdOffice/issues/new) or [submit a pull request](https://github.com/whdite/bdOffice/pulls). For layout or formula issues, include the app version, reproduction steps, expected result and a minimal redacted example. Follow the [security policy](SECURITY.md) for security reports.

BigDogOffice builds on [GenOffice](https://github.com/genspark-ai/genoffice) and is licensed under [Apache 2.0](LICENSE). Thank you to the upstream projects and contributors.

[Contributing guide](CONTRIBUTING.md) · [Notice](NOTICE) · [Acknowledgements](ACKNOWLEDGEMENTS.md)
