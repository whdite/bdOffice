<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="BigDogOffice — Warm, Local-First Open-Source AI Office Suite" src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&amp;label=Release&amp;color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&amp;labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engines-TypeScript_%2B_Rust_%2B_WASM-2E6E4E?style=flat-square&amp;labelColor=1C1916" alt="Engines"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&amp;labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&amp;labelColor=1C1916" alt="Minisign"></a>
</p>

<p align="center">
  <b>Let BigDog handle the paperwork. Keep your files and the final say.</b><br>
  <sub>DOCX · XLSX · PPTX · PDF · Markdown · HTML</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/">Site</a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.1/BigDogOffice-1.3.1-windows-x64.exe"><b>Windows&nbsp;1.3.1</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.1/AI-BigDog-0.2.0-android.apk"><b>Android&nbsp;0.2.0</b></a><br>
  <sub><a href="https://bdoffice.deepthink-x.com/#watch">Demos</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">Guide</a> ·
  <a href="DOWNLOADS.md">Verify</a> ·
  <a href="docs/ARCHITECTURE.md">Architecture</a> ·
  <a href="README.md"><b>简体中文</b></a></sub>
</p>

---

## Why BigDogOffice?

**BigDogOffice (大狗Office)** is an open-source, local-first office suite. Compare a PDF quote with an attendee list, calculate the budget in Excel and turn the result into editable PowerPoint slides, all in one window. You can edit files without a model account. When you use online AI, the app sends the content needed for the task to your chosen provider.

> **[Release 1.3.1](https://github.com/whdite/bdOffice/releases/tag/v1.3.1)** · Resize chat, choose models by connection and open verified files from the conversation. [Full changelog](CHANGELOG.md)

<table>
  <thead>
    <tr>
      <th align="left" width="26%">Capability</th>
      <th align="left">How it works</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td valign="top"><b>01 · Six editors</b></td>
      <td>Work with Word, Excel, PowerPoint, PDF, Markdown and HTML in tabs. Drop files into AI BigDog for a comparison, a summary or a draft. Use the editor sidebar to work on a specific paragraph, cell range or slide.</td>
    </tr>
    <tr>
      <td valign="top"><b>02 · Slide design</b></td>
      <td>Import a PPTX or POTX template to reuse its proportions and brand elements. Change titles, reorder slides or switch templates after approving the outline. Assign images, audio, video and animations by slide number. Resume in the original conversation to fill in missing slides.</td>
    </tr>
    <tr>
      <td valign="top"><b>03 · Models and tools</b></td>
      <td>Connect DeepSeek, OpenAI, Anthropic, Gemini or a compatible endpoint. Pick the models shown in chat for each API or ChatGPT connection. Turn off automatic API discovery or adjust reasoning effort for supported models. Use the same office tools with Codex, Claude Code and other assistants.</td>
    </tr>
    <tr>
      <td valign="top"><b>04 · Bot and phone</b></td>
      <td>The experimental desktop Bot can turn incoming WeChat messages and scheduled reminders into tasks. From a paired phone, follow progress, add attachments, preview documents and save the original files. The computer runs the tasks.</td>
    </tr>
  </tbody>
</table>

---

## Inside the workspace

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="assets/showcase/workspace.webp"><img src="assets/showcase/workspace.webp" width="100%" alt="AI BigDog conversation with the event brief, guest list and venue quotes"></a><br>
      <b>AI BigDog · Files</b><br>
      <sub>Attach the brief, guest list and venue quotes. Ask for a budget and a meeting deck in one request.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="assets/showcase/sheet.webp"><img src="assets/showcase/sheet.webp" width="100%" alt="Spreadsheet calculating the venue cost and budget left for 36 people"></a><br>
      <b>Sheets · Costs</b><br>
      <sub>Change the headcount to 36. The formulas put the venue cost at CNY 7,032, leaving CNY 468.</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="assets/showcase/slides.webp"><img src="assets/showcase/slides.webp" width="100%" alt="A presentation slide comparing the capacities and prices of three venues"></a><br>
      <b>Slides · Briefing</b><br>
      <sub>Explain the choice on slide one and list open questions on slide two. Edit either slide before the meeting.</sub>
    </td>
    <td width="50%" valign="top">
      <a href="assets/showcase/pdf.webp"><img src="assets/showcase/pdf.webp" width="100%" alt="PDF venue quotes shown beside the assistant's answer"></a><br>
      <b>PDF · Quotes</b><br>
      <sub>Verify capacity, fixed costs and per-person fees against the original quote. Flag dates that need confirmation.</sub>
    </td>
  </tr>
</table>

> **Try the example** · [Download the sample files (ZIP)](https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip) · [Step-by-step screenshots](https://bdoffice.deepthink-x.com/guide#add-files) · [Watch the demos](https://bdoffice.deepthink-x.com/#watch)

<details>
<summary><b>Show the sample prompt and check the totals</b></summary>

Extract `活动需求.docx`, `参会名单.xlsx` and `场地报价.pdf` and drop them into one AI BigDog conversation. The files are in Chinese and contain fictional data.

> We're expecting 36 people for our open day. The budget is CNY 7,500. Compare the capacity and cost of all three venues against the brief. Use Excel formulas to calculate the total and remaining budget. Make two PowerPoint slides, one recommending a venue and one listing open questions. Save the results as `开放日测算.xlsx` and `开放日碰头会.pptx`. Keep the originals.

For 澄明厅, the total should be `4,620 + 36 × 67 = 7,032`, leaving **CNY 468**. Change the headcount to check that both values update. Compare the slide figures with the workbook.

</details>

---

## Architecture at a glance

### 1. Preserving document formatting

For a local edit in Word, the editor tracks which paragraphs and tables changed so it can reuse existing styles and untouched XML where possible.

```text
Open DOCX  → Read the package and locate paragraphs, tables and styles
Edit       → Track changed blocks and their original XML
Save       → Patch the affected blocks and reuse unchanged content
Review     → Check the target and confirm the saved version
```

Each format has its own save path. For important files, unusual fonts or complex templates, save a copy and check pagination, formulas and layout.

### 2. Following a task across devices

```mermaid
flowchart LR
  Home["Home and editors"] --> Task["Task history"]
  Bot["Desktop Bot"] --> Task
  Phone["Android"] --> Remote["Encrypted link"] --> Task
  Task --> Loop["AgentLoop and permissions"]
  Loop --> Live["Open document"]
  Loop --> Headless["Working copy"]
  Live --> Engine["Document engines"]
  Headless --> Engine
  Engine --> Receipt["Save and change records"]
```

- **File ownership**  The editor owns the current state of an open document. Background edits must be saved before a file is handed to the editor.
- **Resuming a deck**  Edit only unfinished slides to retain completed work. Changing a completed slide, the slide count or the template prompts you to confirm a rebuild.
- **Recovery**  Task history records tool results and available undo actions. You can reopen a reviewed outline from chat history and confirm it before writing again. [Architecture guide](docs/ARCHITECTURE.md)

---

## Headless CLI and external agents

Under **Settings → Integrations**, set up Skill + CLI, local MCP or both for **Claude Code, Codex, Orca, OpenCode and WorkBuddy**. MCP uses local standard input and output by default. You do not need to open a network port. Orca asks for plugin approval on first use.

Once the CLI is on your path, run these examples from the folder with the sample files and generated deck.

```sh
# Inspect the attendee list and the meeting slides
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice slides read "开放日碰头会.pptx" --full --json

# Export a PDF copy
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI reference](packages/cli/README.md) · [One-click setup and MCP](packages/cli/README.md#one-click-setup-and-mcp) · [BigDogOffice Skill](skills/bigdogoffice/SKILL.md)

---

## Download and verification

1. **Install the desktop app.** Get [Windows 1.3.1 for x64](https://github.com/whdite/bdOffice/releases/download/v1.3.1/BigDogOffice-1.3.1-windows-x64.exe) or check the version listed on the [website](https://bdoffice.deepthink-x.com/updates#downloads). Existing users can check for updates in Settings → About.
2. **Connect a model when you need AI.** Skip setup or configure an API or supported account under Settings → AI Model. The app remembers effort for each connection and model. Choose Default to clear the override. [Configuration guide](docs/CONFIGURATION.md)
3. **Pair your phone.** Open Settings → Phone collaboration on the desktop to generate a pairing code. Across networks, both devices need access to the same HTTPS Remote service. Keep the computer online while sending attachments. [Android guide](docs/MOBILE.md) · [Self-host Remote](docs/REMOTE.md)

Official releases include `SHA256SUMS.txt`, `release-manifest.json` and detached Minisign signatures. Put the installer and its matching `.minisig` file in the same folder and verify the installer with the release public key.

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm BigDogOffice-1.3.1-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

[Download verification](DOWNLOADS.md) · [Keys and rotation history](SIGNING-KEYS.md)

---

## Repository layout and source builds

### Source map

| Path | Responsibility |
| :--- | :--- |
| [`apps/shell`](apps/shell) | Desktop shell, tabs, Agent, Bot and settings |
| [`docs`](apps/docs) · [`sheets`](apps/sheets) · [`slides`](apps/slides) · [`pdf`](apps/pdf) · [`markdown`](apps/markdown) · [`html`](apps/html) | Editors for Word, spreadsheets, presentations, PDF, Markdown and HTML |
| [`apps/mobile`](apps/mobile) · [`apps/remote-server`](apps/remote-server) | Android companion and self-hosted Remote service |
| [`packages/*-engine`](packages) · [`pdf2docx`](packages/pdf2docx) · [`odf2ooxml`](packages/odf2ooxml) · [`doc2docx`](packages/doc2docx) | File parsing, conversion and saving |
| [`agent-core`](packages/agent-core) · [`ai-provider`](packages/ai-provider) · [`project-store`](packages/project-store) | Agent loop, model protocols, conversations and task history |
| [`remote-core`](packages/remote-core) · [`computer-use`](packages/computer-use) · [`cli`](packages/cli) | Device connections, desktop controls and command-line tools |

### Build from source

Use **Node.js 24.14 or later in the 24.x line**, **npm 10+**, **stable Rust** with edition 2024 support and a native compiler. See the [build guide](docs/BUILD.md) for platform dependencies.

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

After the first build, run `npm run dev` for development. Source builds use the public code in this repository.

---

## Contributing, privacy and license

- **Contributing**  Open an [issue](https://github.com/whdite/bdOffice/issues/new) or a [pull request](https://github.com/whdite/bdOffice/pulls). For formatting or formula issues, include the app version, reproduction steps and a minimal anonymized example. [Contributing guide](CONTRIBUTING.md)
- **Privacy and security**  Files open and save locally by default. Review what may be sent to an online model, search or image service before use. The experience improvement program is optional. [Privacy](PRIVACY.md) · [Report a security issue](SECURITY.md)
- **License and credits**  BigDogOffice builds on [GenOffice](https://github.com/genspark-ai/genoffice) and is distributed under the [Apache License 2.0](LICENSE). Thanks to the upstream project and all contributors. [Notice](NOTICE) · [Acknowledgements](ACKNOWLEDGEMENTS.md)
