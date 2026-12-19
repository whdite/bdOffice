<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="大狗Office · BigDogOffice — 有温度的本地 AI 办公工作台，生而开源" src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&amp;label=Release&amp;color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&amp;labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engines-TypeScript_%2B_Rust_%2B_WASM-2E6E4E?style=flat-square&amp;labelColor=1C1916" alt="Engines"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&amp;labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&amp;labelColor=1C1916" alt="Minisign"></a>
</p>

<p align="center">
  <b>把繁杂案头交给大狗，把决定权留给你。</b><br>
  <sub>DOCX · XLSX · PPTX · PDF · Markdown · HTML</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/">官网</a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.1/BigDogOffice-1.3.1-windows-x64.exe"><b>Windows&nbsp;1.3.1</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.1/AI-BigDog-0.2.0-android.apk"><b>Android&nbsp;0.2.0</b></a><br>
  <sub><a href="https://bdoffice.deepthink-x.com/#watch">实机演示</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">上手指南</a> ·
  <a href="DOWNLOADS.md">签名校验</a> ·
  <a href="docs/ARCHITECTURE.md">架构设计</a> ·
  <a href="README.en.md"><b>English</b></a></sub>
</p>

---

## 为什么选择大狗Office？

**大狗Office（BigDogOffice）** 是一款开源、本地优先的 AI 办公套件。在同一个窗口里，你可以对照 PDF 报价和参会名单，用 Excel 公式算出预算，再把结论做成能逐页编辑的 PPT。普通编辑无需配置模型。使用在线 AI 时，应用会把任务所需的内容发送给你选择的服务商。

> **[1.3.1 更新](https://github.com/whdite/bdOffice/releases/tag/v1.3.1)** ｜ 流式对话随窗口调整，可按连接勾选模型，直接从对话查看已保存的文件。[完整更新日志](CHANGELOG.md)

<table>
  <thead>
    <tr>
      <th align="left" width="26%">功能</th>
      <th align="left">如何使用</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td valign="top"><b>01 · 多文件协作</b></td>
      <td>把 Word、Excel、PPT、PDF、Markdown 和 HTML 拖入首页「AI 大狗」，让它跨文件比对、汇总或撰稿。要精修一段话、一组单元格或一张幻灯片，在编辑器侧栏直接说。</td>
    </tr>
    <tr>
      <td valign="top"><b>02 · PPT 创作</b></td>
      <td>导入 PPTX 或 POTX 模板，沿用原比例和品牌元素。大纲确认后可改标题、调页序或换模板，也能按页指定图片、音视频和动效。暂停后点「继续生成」补齐缺页。</td>
    </tr>
    <tr>
      <td valign="top"><b>03 · 模型选择</b></td>
      <td>连接 DeepSeek、OpenAI、Anthropic、Gemini 或兼容服务。按 API 或 ChatGPT 账号勾选聊天菜单中的常用模型。可关闭 API 自动获取，也能为支持的模型调整思考强度。还可以把同一套办公工具接入 Codex、Claude Code 等助手。</td>
    </tr>
    <tr>
      <td valign="top"><b>04 · 手机与 Bot</b></td>
      <td>实验性大狗 Bot 可将微信收件和定时提醒整理为待办。配对 Android 后，可在手机上查看进度、添加附件、预览文档并保存原件。文件处理仍由电脑完成。</td>
    </tr>
  </tbody>
</table>

---

## 工作台实景一览

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="assets/showcase/workspace.webp"><img src="assets/showcase/workspace.webp" width="100%" alt="首页 AI 大狗会话中的活动需求、参会名单和场地报价"></a><br>
      <b>AI 大狗 · 交代任务</b><br>
      <sub>将三份资料放进同一条对话，一次交代预算表和会议简报的要求。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="assets/showcase/sheet.webp"><img src="assets/showcase/sheet.webp" width="100%" alt="表格中按 36 人计算的场地总价与预算余量"></a><br>
      <b>表格 · 测算预算</b><br>
      <sub>人数改为 36 人，公式自动重算。澄明厅总价为 7,032 元，余量为 468 元。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="assets/showcase/slides.webp"><img src="assets/showcase/slides.webp" width="100%" alt="演示稿中并排展示三个场地的容量、价格和推荐理由"></a><br>
      <b>PPT · 会议简报</b><br>
      <sub>第一页说明推荐澄明厅的理由，第二页列出待确认事项。会前还能逐页修改。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="assets/showcase/pdf.webp"><img src="assets/showcase/pdf.webp" width="100%" alt="在 PDF 原页核对场地报价和档期说明"></a><br>
      <b>PDF · 核对报价</b><br>
      <sub>对照报价原页检查座位数、固定费用和人均价格，再标出待确认的档期。</sub>
    </td>
  </tr>
</table>

> **跟着实机演示做一遍**　[下载开放日练习资料（ZIP）](https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip) · [图文步骤](https://bdoffice.deepthink-x.com/guide#add-files) · [更多实机视频](https://bdoffice.deepthink-x.com/#watch)

<details>
<summary><b>展开查看同款提示词和预算核对方法</b></summary>

解压练习包，把 `活动需求.docx`、`参会名单.xlsx` 和 `场地报价.pdf` 一起拖进「AI 大狗」。示例使用虚构数据。

> 开放日改成 36 人，预算上限 7,500 元。请对照需求和报价，比较三个场地的座位和费用。在 Excel 里用公式计算总价和预算余量，再做两页 PPT。第一页给出推荐理由，第二页列出还要确认的事。分别另存为《开放日测算.xlsx》和《开放日碰头会.pptx》，保留原件。

澄明厅总价应为 `4,620 + 36 × 67 = 7,032 元`，预算余量为 **468 元**。改动人数，观察两个数是否一起变化，再核对简报中的数字。

</details>

---

## 核心工程架构

### 1. 文档如何保留原有格式

以 Word 局部修改为例，编辑器会跟踪发生变化的段落和表格，写回时尽量复用原有样式和未修改的 XML。

```text
打开 DOCX ─► 读取原始文档包，定位段落、表格与样式
编辑内容  ─► 记录修改过的块，保留它们与原始 XML 的对应关系
保存文件  ─► 生成局部补丁，复用未改动的内容和资源，重新打包
核对结果  ─► 对照目标段落、表格或样式，确认当前版本已经保存
```

不同格式各有写回方式。处理复杂模板、特殊字体或重要文件时，建议先另存副本，核对分页、公式和版式。

### 2. Agent 如何接续任务

```mermaid
flowchart LR
  Home["首页与编辑器"] --> Task["任务与工作记录"]
  Bot["大狗 Bot"] --> Task
  Phone["Android"] --> Remote["加密连接"] --> Task
  Task --> Loop["AgentLoop 与工具权限"]
  Loop --> Live["已打开的文稿"]
  Loop --> Headless["后台工作副本"]
  Live --> Engine["文档引擎"]
  Headless --> Engine
  Engine --> Receipt["保存回执与变更记录"]
```

- **文件状态**　已打开的文稿以编辑器里的当前内容为准。后台修改需要先保存，才能交给编辑器继续处理。
- **暂停与改稿**　在原文稿和原对话中，只改待生成的页面，会保留已完成页。改动已完成页、总页数或模板时，界面会提示重新生成。
- **历史与恢复**　工作记录保留工具结果和可用的撤销入口。重新打开历史会话可以找回已确认的大纲，写入前需要重新核对。详见[架构说明](docs/ARCHITECTURE.md)。

---

## 命令行（CLI）与外部 Agent 自动化

打开「设置 → 集成」，可为 **Claude Code、Codex、Orca、OpenCode 和 WorkBuddy** 配置 Skill + CLI、本地 MCP 或两者。MCP 默认使用本机标准输入输出，无需开放网络端口。Orca 首次接入需确认插件权限。

配置好命令行入口后，在文件所在目录运行以下示例。

```sh
# 读取参会名单，核对会议稿
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice slides read "开放日碰头会.pptx" --full --json

# 把会议稿另存为 PDF
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI 命令手册](packages/cli/README.md) · [一键集成与 MCP](packages/cli/README.md#one-click-setup-and-mcp) · [大狗 Office Skill](skills/bigdogoffice/SKILL.md)

---

## 安装下载与签名校验

1. **安装桌面版**　下载 [Windows 1.3.1 x64 安装包](https://github.com/whdite/bdOffice/releases/download/v1.3.1/BigDogOffice-1.3.1-windows-x64.exe)，或在[官网下载中心](https://bdoffice.deepthink-x.com/updates#downloads)核对可用版本。已安装用户可在「设置 → 关于」检查更新。
2. **连接模型**　首次引导可以跳过。需要 AI 时，在「设置 → AI 模型」配置 API 或连接支持的账号。思考强度按接入方式和模型记忆，选择「默认」可恢复服务原有设置。[配置说明](docs/CONFIGURATION.md)
3. **配对手机**　在桌面端「设置 → 手机协作」中生成配对码。跨网使用时，手机和电脑需能访问同一个 HTTPS Remote 服务。发送附件时电脑需在线。[Android 指南](docs/MOBILE.md) · [Remote 自部署](docs/REMOTE.md)

官方发行版附带 `SHA256SUMS.txt`、`release-manifest.json` 和 Minisign 签名。将安装包与同名 `.minisig` 文件放在同一目录，即可用发布公钥校验。

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm BigDogOffice-1.3.1-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

[下载与完整性校验](DOWNLOADS.md) · [签名公钥与轮换记录](SIGNING-KEYS.md)

---

## Monorepo 工程结构与源码构建

### 源码目录地图

| 路径 | 模块职责 |
| :--- | :--- |
| [`apps/shell`](apps/shell) | 桌面外壳、多标签窗口、首页 Agent、大狗 Bot 和设置 |
| [`docs`](apps/docs) · [`sheets`](apps/sheets) · [`slides`](apps/slides) · [`pdf`](apps/pdf) · [`markdown`](apps/markdown) · [`html`](apps/html) | Word、表格、演示文稿、PDF、Markdown 和 HTML 编辑器 |
| [`apps/mobile`](apps/mobile) · [`apps/remote-server`](apps/remote-server) | Android 协同端与自部署 Remote 服务 |
| [`packages/*-engine`](packages) · [`pdf2docx`](packages/pdf2docx) · [`odf2ooxml`](packages/odf2ooxml) · [`doc2docx`](packages/doc2docx) | 文档解析、格式转换和保存 |
| [`agent-core`](packages/agent-core) · [`ai-provider`](packages/ai-provider) · [`project-store`](packages/project-store) | Agent 循环、模型协议、会话与任务记录 |
| [`remote-core`](packages/remote-core) · [`computer-use`](packages/computer-use) · [`cli`](packages/cli) | 手机连接、电脑操作和命令行工具 |

### 从源码运行

准备 **Node.js 24.14+（24.x）**、**npm 10+**、支持 2024 Edition 的 **Rust stable** 及系统编译工具。各平台依赖见[构建指南](docs/BUILD.md)。

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

首次构建完成后，可用 `npm run dev` 启动开发环境。源码构建使用本仓库的公开代码。

---

## 参与贡献、隐私与许可证

- **参与贡献**　欢迎提交 [Issue](https://github.com/whdite/bdOffice/issues/new) 或 [Pull Request](https://github.com/whdite/bdOffice/pulls)。遇到格式或公式问题时，请附版本、复现步骤和最小脱敏样例。[贡献指南](CONTRIBUTING.md)
- **隐私与安全**　文件默认在本机打开和保存。使用在线模型、搜索或图片服务前，请确认所选资料可以发送。你可以在设置中管理体验改善计划。[隐私说明](PRIVACY.md) · [安全问题反馈](SECURITY.md)
- **开源许可与致谢**　大狗Office 基于 [GenOffice](https://github.com/genspark-ai/genoffice) 开发，采用 [Apache License 2.0](LICENSE)。感谢上游项目及所有贡献者。[版权声明](NOTICE) · [第三方致谢](ACKNOWLEDGEMENTS.md)
