<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="BigDogOffice — Hand the paperwork to BigDog. Keep your files and the final say." src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&amp;label=Release&amp;color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&amp;labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engine-Unified_Office_Pipeline-2E6E4E?style=flat-square&amp;labelColor=1C1916" alt="Unified Office Pipeline"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&amp;labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&amp;labelColor=1C1916" alt="Minisign Verified"></a>
</p>

<p align="center">
  <b>Hand the paperwork to BigDog. Keep your files and the final say.</b><br>
  <sub>Native Word · Excel · PowerPoint · PDF · Markdown · HTML in One Window ｜ Native Office Agent ｜ Unified Document Pipeline</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/"><b>Website &amp; Flagship Film</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.5/BigDogOffice-1.3.5-windows-x64.exe"><b>Windows Installer</b></a> ·
  <a href="https://bdoffice.deepthink-x.com/updates#macos"><b>macOS Preview · Apple Silicon</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.5/AI-BigDog-1.3.5-android.apk"><b>Android Companion</b></a><br>
  <sub><a href="https://bdoffice.deepthink-x.com/#watch">Live Demos</a> ·
  <a href="https://bdoffice.deepthink-x.com/features">Features</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">User Guide</a> ·
  <a href="DOWNLOADS.md">Verify</a> ·
  <a href="CHANGELOG.md">Changelog</a> ·
  <a href="README.md"><b>简体中文</b></a></sub>
</p>

> **[Major update · 1.3.5](https://github.com/whdite/bdOffice/releases/tag/v1.3.5)** brings Android pairing, the desktop companion and improved document compatibility.

Official installers include personal space and account-based relay. Community builds support local Wi-Fi and self-hosted connections. Hosted cloud implementations are kept separate.

---

## Why BigDogOffice?

Most "AI office tools" just bolt a chat sidebar next to your files—leaving you to copy-paste answers, fix broken formatting, and double-check every number yourself.

**BigDogOffice (大狗Office)** is an open-source, local-first AI office suite built differently. It brings **six native document editors**, a **Native Office Agent**, and a **Unified Document Pipeline** together in one calm workspace—so you can drop in raw source files, compare figures, build live spreadsheets and presentations, edit PDFs, sync to your personal cloud, and collaborate with friends from start to finish.

- **A Native Office Agent, Not a Glued-On Chatbot**: BigDog reads across multiple Word, Excel, PowerPoint, PDF, Markdown, and HTML files at once—and understands the exact paragraph, cell range, or slide you have selected. Every step streams live and can be paused or redirected anytime. Before any file is created or overwritten, a docked approval card shows the proposed change and waits for your go-ahead, with full task history and one-click undo afterward.
- **One Unified Pipeline Engine Everywhere**: Document reading, layout-preserving editing, formula recalculation, format conversion, verification, and approval gates all run through one shared pipeline. Whether you start from the Home prompt bar, an editor sidebar, the always-ready Desktop Pet, Desktop Bot, your Android phone, or coding assistants like Claude Code, Codex, and Orca, every entry point shares the exact same trustworthy engines and safety controls.
- **Local-First, Open-Source & Free**: Edit all six formats offline with zero account required. When you want AI, bring your own API key, supported account, or local model—your documents stay on your machine by default.

---

## Core Capabilities

<table>
  <thead>
    <tr>
      <th align="left" width="26%">Capability</th>
      <th align="left">What It Does for You</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td valign="top"><b>01 · Native Office Agent</b></td>
      <td>Type a task on the Home screen or drag an entire folder straight into a conversation. BigDog reads and cross-checks Word, Excel, PowerPoint, PDF, Markdown, and HTML files together, streams live progress, pauses at a docked approval bar before writing any file, and keeps a clear activity log with undo support.</td>
    </tr>
    <tr>
      <td valign="top"><b>02 · Six Native Editors<br>Office &amp; WPS Ready</b></td>
      <td>Open and edit six document formats in one tabbed workspace, engineered for clean round-trip compatibility with both <b>Microsoft Office</b> and <b>WPS</b>:<br>• <b>Word</b>: Preserves complex layouts, table pagination, styles, headings, and tracked revisions cleanly.<br>• <b>Excel</b>: Handles live formula recalculation, multi-sheet budget checks, and native charts seamlessly.<br>• <b>PowerPoint</b>: Import your own <code>.pptx / .potx</code> team templates, review and reorder outlines before generation, embed audio/video and rich native animations, and resume paused decks right where you left off.<br>• <b>PDF</b>: Edit text and images directly on the page, annotate or fill forms, convert locally to Word / Excel / PPT without losing layout, and run OCR on scanned pages.<br>• <b>Markdown &amp; HTML</b>: Switch between visual editing and source view, and export polished office files in one click.<br>• <b>WPS Export</b>: Export verified <code>.wps / .et / .dps</code> copies ready to share with WPS users.</td>
    </tr>
    <tr>
      <td valign="top"><b>03 · Desktop Pet Companion</b></td>
      <td>A friendly AI companion resting quietly on your desktop with a 4-step greeting setup and 26 lively poses. Select text in any app and press <code>Ctrl + Alt + G</code> to ask BigDog instantly, share clipboard items on demand, dictate locally offline on Windows, get zero-token proactive reminders, and jump back into the full workspace in one click.</td>
    </tr>
    <tr>
      <td valign="top"><b>04 · Personal Cloud Space<br>&amp; Friend Co-Editing</b></td>
      <td>Edit locally while keeping copies safely synced to your personal cloud—so even when your computer is turned off, you can preview and download originals from any browser anywhere. Share projects, single files, or spaces by user handle or short-lived invite link; invited friends can edit together locally in their own BigDogOffice without overwriting each other, backed by full version logs and one-click restore.</td>
    </tr>
    <tr>
      <td valign="top"><b>05 · Desktop Bot &amp;<br>Android Companion</b></td>
      <td>Desktop Bot organizes incoming local WeChat items into tasks and scheduled reminders in read-only mode (it never sends messages on your behalf). Pair the Android app by QR code to continue chats across networks, upload attachments, review and approve document edits on the go, and download verified original files while your computer does the heavy lifting.</td>
    </tr>
    <tr>
      <td valign="top"><b>06 · Bring Any Model &amp;<br>Coding Assistant Ecosystem</b></td>
      <td>Connect DeepSeek, OpenAI, Anthropic, Gemini, local Ollama, or compatible providers, picking preferred models and reasoning effort per connection. Under <b>Settings → Integrations</b>, equip <b>Claude Code, Codex, Orca, OpenCode, and WorkBuddy</b> with BigDog's native document tools in one click.</td>
    </tr>
  </tbody>
</table>

> Newer capabilities such as the Desktop Pet, Personal Cloud Space, and refactored Office/WPS-compatible engines are showcased live on the [official website and user guide](https://bdoffice.deepthink-x.com/) and are rolling out in upcoming official releases.

---

## Inside the Workspace

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/home-1.3.5.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/home-1.3.5.webp" width="100%" alt="BigDogOffice Unified Home Workspace"></a><br>
      <b>Unified Home · Start Right Away</b><br>
      <sub>Describe a task or drop a folder on the Home bar, create all six file types in one click, and browse recent files cleanly.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/paper-approval.webp"><img src="https://bdoffice.deepthink-x.com/showcase/paper-approval.webp" width="100%" alt="Native Office Agent with Docked Approval Bar"></a><br>
      <b>Native Agent · Approve Before Writing</b><br>
      <sub>Cross-check multiple source files, review the exact draft in the bottom approval card, and allow or reject every write.</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/desktop-pet.webp"><img src="https://bdoffice.deepthink-x.com/showcase/desktop-pet.webp" width="100%" alt="BigDog Desktop Pet Companion"></a><br>
      <b>Desktop Pet · Always Within Reach</b><br>
      <sub>26 expressive poses, select-to-ask anywhere on desktop, on-demand clipboard reading, offline voice dictation, and proactive reminders.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/personal-cloud.webp"><img src="https://bdoffice.deepthink-x.com/showcase/personal-cloud.webp" width="100%" alt="Personal Cloud Space and Friend Collaboration"></a><br>
      <b>Personal Cloud · Share &amp; Co-Edit Anywhere</b><br>
      <sub>Download originals from any browser even when your PC is off, invite friends to edit locally together, and roll back any version from history.</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/docs.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/docs.webp" width="100%" alt="Word Editor with AI Sidebar"></a><br>
      <b>Word · Clean Layout for Office &amp; WPS</b><br>
      <sub>Preserve styles, table splits, and tracked revisions while refining or expanding selected passages in the AI sidebar.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/sheet.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/sheet.webp" width="100%" alt="Excel Live Formula Recalculation and Charts"></a><br>
      <b>Excel · Live Formulas &amp; Native Charts</b><br>
      <sub>Reconcile multi-sheet budgets with live recalculating formulas and native charts side by side.</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/slides.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/slides.webp" width="100%" alt="PowerPoint Multi-Motion Charts and Slides"></a><br>
      <b>PowerPoint · Templates &amp; Rich Motion</b><br>
      <sub>Follow your brand template, refine the outline first, and fine-tune every slide, animated chart, and media clip.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/pdf.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/pdf.webp" width="100%" alt="PDF Direct Page Editing and Office Conversion"></a><br>
      <b>PDF · Direct Editing &amp; Local Conversion</b><br>
      <sub>Edit text directly on the page, add highlights and annotations, or convert locally to Word, Excel, or PowerPoint.</sub>
    </td>
  </tr>
</table>

> **Watch the live walkthrough & try it yourself** · [Watch the Flagship Film](https://bdoffice.deepthink-x.com/) · [More Feature Clips](https://bdoffice.deepthink-x.com/#watch) · [Download Sample Files (ZIP)](https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip) · [Step-by-Step Guide](https://bdoffice.deepthink-x.com/guide)

<details>
<summary><b>Try the 3-minute hands-on sample prompt</b></summary>

Extract `活动需求.docx`, `参会名单.xlsx`, and `场地报价.pdf` from the sample pack and drop them into one AI BigDog conversation (the sample files are in Chinese with fictional data):

> We're expecting 36 people for our open day. The budget is CNY 7,500. Compare the capacity and cost of all three venues against the brief. Use Excel formulas to calculate the total and remaining budget. Make two PowerPoint slides, one recommending a venue and one listing open questions. Save the results as `开放日测算.xlsx` and `开放日碰头会.pptx`. Keep the originals.

For 澄明厅, the total should equal `4,620 + 36 × 67 = 7,032`, leaving **CNY 468**. Change the headcount in Excel to watch the totals recalculate automatically.

</details>

---

## How the Unified Pipeline Works

No matter where you give an instruction, BigDogOffice routes it through one **Unified Document Pipeline**—so every entry point stays consistent, safe, and verifiable:

```mermaid
flowchart LR
  subgraph Entry["Start from Anywhere"]
    A["Home Bar · Editor Sidebar"]
    B["Desktop Pet · Desktop Bot"]
    C["Android Phone · External Agents"]
  end

  subgraph Pipeline["Unified Document Pipeline"]
    P1["Native Office Agent<br/>Cross-File Reading · Planning · Verification"]
    P2["Write Approval Gate<br/>Preview Draft · Confirm Before Saving"]
  end

  subgraph Output["Six Native Engines & Deliverables"]
    O1["Word · Excel · PowerPoint<br/>PDF · Markdown · HTML"]
    O2["Local Files · Undo History<br/>Personal Cloud &amp; Friend Co-Editing"]
  end

  A --> P1
  B --> P1
  C --> P1
  P1 --> P2
  P2 --> O1
  O1 --> O2
```

- **Review Before Saving**: Whether a task starts from your desktop, Desktop Pet, or phone, file creations and edits pause at your approval gate so nothing changes behind your back.
- **Safe Originals & Easy Rollback**: Formatting, formulas, and layout stay intact with a clear task log for one-click undo—and Personal Cloud keeps version history you can restore anytime.
- **One Engine for Humans and Agents**: The exact same document pipeline powers both the desktop UI and external CLI/MCP workflows ([read the developer architecture guide](docs/ARCHITECTURE.md)).

---

## Works with Your Coding Assistants (CLI & Local MCP)

Use **Claude Code, Codex, Orca, OpenCode, or WorkBuddy**? Open **Settings → Integrations** in BigDogOffice to connect Skill + CLI and local MCP in one click—running strictly on your computer with no open network port required.

```sh
# Read spreadsheet cells, inspect slides, or export a PDF copy
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice slides read "开放日碰头会.pptx" --full --json
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI Reference](packages/cli/README.md) · [One-Click Setup & MCP](packages/cli/README.md#one-click-setup-and-mcp) · [BigDogOffice Skill](skills/bigdogoffice/SKILL.md)

---

## Download & Quick Start

1. **Install on Desktop**: Download the official [Windows 1.3.5 (x64) installer](https://github.com/whdite/bdOffice/releases/download/v1.3.5/BigDogOffice-1.3.5-windows-x64.exe) or browse available builds in the [website download center](https://bdoffice.deepthink-x.com/updates#downloads). Existing users can check for updates under **Settings → About**.
2. **Connect a Model When You Need AI**: Skip setup for pure offline editing, or add any compatible API key / supported account under **Settings → AI Model**. [Configuration Guide](docs/CONFIGURATION.md)
3. **Optional Phone Pairing**: Install [Android 1.3.5 Companion](https://github.com/whdite/bdOffice/releases/download/v1.3.5/AI-BigDog-1.3.5-android.apk) and scan the pairing code under **Settings → Phone Collaboration** to continue tasks and approve edits from your phone. [Android Guide](docs/MOBILE.md) · [Self-Host Remote](docs/REMOTE.md)

<details>
<summary><b>Installer Signature Verification (Minisign) &amp; Building from Source</b></summary>

### Verify Official Releases

Official releases include `SHA256SUMS.txt` and detached `.minisig` signatures. Verify with the release public key:

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm BigDogOffice-1.3.5-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

See [Download Verification](DOWNLOADS.md) and [Signing Keys](SIGNING-KEYS.md).

### Build from Source & Repository Map

Requires **Node.js 24.14+ (24.x)**, **npm 10+**, **stable Rust** (edition 2024), and native build tools. See the [build guide](docs/BUILD.md) for platform prerequisites.

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

| Path | Role |
| :--- | :--- |
| [`apps/shell`](apps/shell) | Desktop shell, tabs, Home Agent, Desktop Bot, and settings |
| [`docs`](apps/docs) · [`sheets`](apps/sheets) · [`slides`](apps/slides) · [`pdf`](apps/pdf) · [`markdown`](apps/markdown) · [`html`](apps/html) | Native editors for all six formats |
| [`apps/mobile`](apps/mobile) · [`apps/remote-server`](apps/remote-server) | Android companion app and self-hosted Remote server |
| [`packages`](packages) | Document engines, converters, [Agent core](packages/agent-core), [AI providers](packages/ai-provider), [task store](packages/project-store), [remote core](packages/remote-core), and [CLI](packages/cli) |

</details>

---

## Privacy, Contributing & License

- **Privacy & Security**: Your documents open and save locally by default. Online models, web search, image generation, and Personal Cloud sync are always opt-in and under your control. [Privacy](PRIVACY.md) · [Security](SECURITY.md)
- **Contributing**: Found a layout bug, formula quirk, or feature idea? Open an [Issue](https://github.com/whdite/bdOffice/issues/new) or [Pull Request](https://github.com/whdite/bdOffice/pulls). [Contributing Guide](CONTRIBUTING.md)
- **License & Credits**: BigDogOffice builds upon [GenOffice](https://github.com/genspark-ai/genoffice) under the [Apache License 2.0](LICENSE). Thank you to the upstream team and every community contributor. [Notice](NOTICE) · [Acknowledgements](ACKNOWLEDGEMENTS.md)
