<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="BigDogOffice — Warm, Local-First Open-Source AI Office Suite" src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&label=Release&color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engines-TypeScript_%2B_Rust_%2B_WASM-2E6E4E?style=flat-square&labelColor=1C1916" alt="Engines"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&labelColor=1C1916" alt="Minisign"></a>
</p>

<p align="center">
  <b>Leave the heavy paperwork to BigDog. Keep your files and authority on your own machine.</b><br>
  <sub>Native DOCX · XLSX · PPTX · PDF · Markdown · HTML ｜ Byte-Preserving Round Trips ｜ Evidence-Backed Local AI Agent</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/">Website</a> ·
  <a href="https://github.com/whdite/bdOffice/releases/latest">Releases</a> ·
  <a href="https://bdoffice.deepthink-x.com/#watch">Workflow Films</a> ·
  <a href="DOWNLOADS.md">Verification</a> ·
  <a href="docs/ARCHITECTURE.md">Architecture</a> ·
  <a href="README.md"><b>简体中文</b></a>
</p>

---

## Why BigDogOffice?

**BigDogOffice (大狗Office)** is an open-source, local-first AI Office workspace. Instead of bolting a chat sidebar onto a destructive file converter, BigDogOffice hosts **six native document editors** alongside an **evidence-backed local Agent execution ledger** inside one cohesive desktop runtime.

| Pillar | Engineering & Product Guarantee |
| :--- | :--- |
| **01 · Native 6-in-1 & Byte-Preserving Craft** | Edit real **Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), PDF (`.pdf`), Markdown (`.md`), and HTML (`.html`)** in a single tabbed Electron shell. Original packages are archived by hash on open; edits compile into narrow patches while untouched styles, formulas, comments, and ZIP entries survive **byte-for-byte** for clean round trips with Microsoft Office. True PDF content-stream text reflow runs locally on **PDFium WASM** with on-device OCR conversion. |
| **02 · Evidence-Backed Local Agent** | No mandatory workspace setup—drag files straight into **Home AI BigDog** for cross-file tasks, or ask inside any editor's document-scoped assistant with frozen context identity. Supported AI file mutations are recorded with structured `ChangeEvidence` (exact paragraph block, sheet range, or slide index) backed by a durable local SQLite task ledger (`tasks.sqlite`) supporting per-action approval, crash recovery, and undo. |
| **03 · Always-On Bot & Encrypted Mobile Companion** | An optional two-tier desktop `BotHost` (consuming **zero model tokens while idle**) turns inbound task clues and reminders into local triage cards (*Do it myself / Collaborate / Delegate to Bot*). Pair the lightweight Android client over an adaptive **Noise IK end-to-end encrypted channel** (`LAN/P2P → TURN → Relay`) to review artifacts and approve decisions remotely while the desktop retains execution and file ownership. |
| **04 · Model-Agnostic, CLI & Agent Skill** | Zero vendor lock-in: connect **OpenAI (including Responses), DeepSeek, Anthropic, Gemini**, or any local Ollama / vLLM / compatible gateway. Use the bundled headless `bigdogoffice` CLI and `skills/bigdogoffice` specification to drive document creation, inspection, and pixel-identical PDF exports from scripts or external coding agents. |

---

## Architecture at a Glance

```text
open file ─► archive original package by hash (immutable source of truth)
          ─► pure-TS engine parses top-level blocks anchored by index + raw XML slice
          ─► live editor (manual + AI edits) tracks dirty blocks only
save file ─► dirty blocks ─► narrow OOXML fragments referencing existing styles
          ─► splice into original XML; repack ZIP copying untouched entries byte-for-byte
```

See [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) for the full ownership model across `Session` (conversation & outcome memory), `Task` (durable goal, budget, checkpoints & receipts), `Live` vs. `Headless` document coordination, and remote fencing.

---

## Headless CLI & Automation

```sh
# Create a native Word document from Markdown and inspect structured blocks as JSON
bigdogoffice create --type docx --from "notes.md" --out "notes.docx"
bigdogoffice docs read "notes.docx" --full --json

# Headless PDF export sharing the exact renderer export pipeline as the GUI
bigdogoffice convert "quarterly-deck.pptx" --to pdf --out "quarterly-deck.pdf" --json
```

Full CLI reference: [`packages/cli/README.md`](packages/cli/README.md) · Bundled Agent Skill: [`skills/bigdogoffice`](skills/bigdogoffice).

---

## Download & Cryptographic Verification

The official Windows 1.2.2 release uses a single installer. See the [1.2.2 release notes](https://github.com/whdite/bdOffice/releases/tag/v1.2.2) for independent installer identity, legacy migration, localized skill labels, and native menu hit testing. This repository maintains the public source independently; source builds below use the public tree, not the private release source.

Download signed installers from **[GitHub Releases](https://github.com/whdite/bdOffice/releases/latest)** or the **[Download Portal](https://bdoffice.deepthink-x.com/updates#downloads)**. Every official artifact ships with `SHA256SUMS.txt`, `release-manifest.json`, and `.minisig` detached signatures signed by the pinned Minisign public key:

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm <downloaded-installer-file> -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

See [`DOWNLOADS.md`](DOWNLOADS.md) and [`SIGNING-KEYS.md`](SIGNING-KEYS.md) for verification details, [`docs/CONFIGURATION.md`](docs/CONFIGURATION.md) for provider setup, and [`docs/MOBILE.md`](docs/MOBILE.md) / [`docs/REMOTE.md`](docs/REMOTE.md) for mobile pairing and self-hosted relay deployment.

---

## Build from Source

Prerequisites: **Node.js 24.14+**, **npm 10+**, **Rust stable** (2024 Edition) for the native `.xlsx` sidecar, and platform C++ build tools (see [`docs/BUILD.md`](docs/BUILD.md)).

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

After the initial build, run `npm run dev` for hot-reloading development or `npm test` for engine and app unit tests.

---

## Governance, Privacy & License

- **Contributing & Security**: Issues and PRs are welcome—please read [`CONTRIBUTING.md`](CONTRIBUTING.md). Report vulnerabilities privately per [`SECURITY.md`](SECURITY.md).
- **Privacy**: Document editing is local and offline-capable, without uploading files to BigDogOffice. When you use AI, selected task context and requests are sent to the configured model or tool provider. Packaged telemetry uses a strict schema allowlist with zero collection of document contents, filenames, paths, prompts, API keys, IPs, or hardware serials—see [`PRIVACY.md`](PRIVACY.md).
- **License & Acknowledgements**: Licensed under the **[Apache License 2.0](LICENSE)**. Built with gratitude upon [GenOffice](https://github.com/genspark-ai/genoffice), Electron, Univer, PDFium, pdf.js, pdf-lib, Tiptap, Konva, HarfBuzz, calamine, and IronCalc (see [`NOTICE`](NOTICE) and [`ACKNOWLEDGEMENTS.md`](ACKNOWLEDGEMENTS.md)).
