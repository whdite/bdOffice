<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="大狗Office · BigDogOffice — 有温度的本地 AI 办公工作台，生而开源" src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&label=Release&color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engines-TypeScript_%2B_Rust_%2B_WASM-2E6E4E?style=flat-square&labelColor=1C1916" alt="Engines"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&labelColor=1C1916" alt="Minisign"></a>
</p>

<p align="center">
  <b>把繁杂案头交给大狗，把文件与掌控留在本地。</b><br>
  <sub>原生读写 DOCX · XLSX · PPTX · PDF · Markdown · HTML ｜ 字节级无损往返保存 ｜ 证据驱动的本地 AI Agent</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/">官方网站</a> ·
  <a href="https://bdoffice.deepthink-x.com/updates#downloads">下载安装包</a> ·
  <a href="https://bdoffice.deepthink-x.com/#watch">实录演示</a> ·
  <a href="DOWNLOADS.md">签名校验</a> ·
  <a href="docs/ARCHITECTURE.md">架构设计</a> ·
  <a href="README.en.md"><b>English</b></a>
</p>

---

## 为什么选择大狗Office？

**大狗Office（BigDogOffice）** 是一款开源、本地优先（Local-First）的 AI 原生办公套件。我们不把 AI 做成附着在旧软件角落里的聊天弹窗，也不通过“抽干文档格式再重新生成”的粗暴方式破坏你的原文件——而是将**六类原生格式引擎**与**讲证据、懂分寸的本地 Agent 执行栈**融合在同一桌面进程中。

| 核心维度 | 工程设计与体验边界 |
| :--- | :--- |
| **01 · 原生六合一与字节级保真** | 单一多标签窗口原生承载 **Word (`.docx`)、Excel (`.xlsx`)、PowerPoint (`.pptx`)、PDF (`.pdf`)、Markdown (`.md`) 与 HTML (`.html`)**。采用**原包哈希归档 + 脏块窄补丁（Narrow Patch）**机制：未触碰的段落、样式、批注与公式逐字节原样保留，与 Microsoft Office 无缝往返；PDF 基于 **PDFium WASM** 直接重写内容流并保留原字体，支持本地离线（含系统 OCR）转换为可编辑三件套。 |
| **02 · 讲证据的本地 AI 大狗** | 无需预先创建项目或配置工作目录，拖入文件即可开始。首页「AI 大狗」负责多文件检索、比对与交付，编辑器侧栏自动冻结当前文档身份与选区。支持的 Agent 文件修改生成结构化成果证据（`ChangeEvidence`），精确记录段落块、单元格区间或幻灯片页码，依托本机 `tasks.sqlite` 持久任务账本支持**逐次审批、断点续跑与一键回滚**。 |
| **03 · 常驻大狗 Bot 与手机随行** | 实验大狗 Bot 采用双层调度循环（空闲期 **0 模型调用**），可将本机微信只读入站消息或定时提醒整理为本地待办卡，按「我来做 / 一起做 / 交给 Bot / 稍后提醒」从容分工。配对 Android 轻客户端后，经 **Noise IK 端到端加密通道**（`LAN/P2P → TURN → Relay`）在外查看进度、拍板确认与预览文件，执行权威与原文件始终留在你的电脑上。 |
| **04 · 模型自由与 CLI / Skill 编程** | 零订阅捆绑。直连 **DeepSeek、OpenAI（含 Responses 协议）、Anthropic、Gemini**，或接入本地 Ollama / vLLM 及任意兼容网关。随附 `bigdogoffice` 无界面命令行与 `skills/bigdogoffice` 自动化规范，外部 Coding Agent 与脚本可直接调用同一套无损引擎读写或导出像素级一致的 PDF。 |

---

## 工作台实景一览

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="assets/showcase/workspace.webp" alt="首页 AI 大狗跨文件任务工作台"><br>
      <b>首页 AI 大狗 · 跨文件编排</b><br>
      <sub>直接拖入多份 DOCX、XLSX 与 PDF 作为任务上下文，随时在输入栏旁切换「每次审批」与「自动执行」。</sub>
    </td>
    <td width="50%" valign="top">
      <img src="assets/showcase/sheet.webp" alt="大狗Office Sheets 表格动态公式测算"><br>
      <b>大狗Office Sheets · Rust 侧车与公式核验</b><br>
      <sub>内置 Rust（calamine + IronCalc）引擎高速读写工作簿，修改参数后保留原公式链路并在侧栏提供回滚入口。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="assets/showcase/slides.webp" alt="大狗Office Slides 幻灯片大纲与单页精修"><br>
      <b>大狗Office Slides · 视觉模板与单页精修</b><br>
      <sub>基于已保存数据表生成原生演示稿，结合分层视觉模板库与侧栏子对话精准修订指定页标题与版式。</sub>
    </td>
    <td width="50%" valign="top">
      <img src="assets/showcase/pdf.webp" alt="大狗Office PDF 原页引用问答与内容流编辑"><br>
      <b>大狗Office PDF · 原页重排与页码溯源</b><br>
      <sub>同屏对照原表追问条款细节并附带精确页码引用（如 p.1），支持内容流级真文本编辑与本地离线格式转换。</sub>
    </td>
  </tr>
</table>

> 在线观看 4 支完整实机工作流视频（32 份资料跨文件撰稿、论文模板精排、季度多表汇总汇报、本机微信收件填表）：**[bdoffice.deepthink-x.com/#watch](https://bdoffice.deepthink-x.com/#watch)**

---

## 核心工程架构

### 1. 字节级无损往返管线（Byte-Preserving Round Trip）

```text
打开文档 ─► 按内容哈希只读归档原始包（Source of Truth，绝不直接覆写）
         ─► 纯 TS 引擎解析顶层结构（如 word/document.xml 的 w:p / w:tbl）
         ─► 构建带位置锚点（docxIndex + 原始 XML 字节切片）的块树
         ─► 实时编辑器手动/AI 协同编辑，细粒度追踪脏块（Dirty Tracking）
保存写回 ─► 仅将脏块编译为引用既有样式的最小 OOXML 片段（Narrow Patch）
         ─► 精确拼接回原 XML（未触碰块保留 100% 原始字节）
         ─► 重新打包 ZIP，所有其他包内资源逐字节原样复制
```

### 2. Local-First Agent、持久任务账本与跨端协同边界

```mermaid
flowchart LR
  Home["首页 AI 大狗 / 六类文件子对话"] --> Task["AssistantTaskService<br/>(tasks.sqlite 持久账本)"]
  Bot["本机 BotHost / 微信只读入站<br/>(bot.sqlite 双层循环)"] --> Task
  Phone["Android 轻客户端"] --> Remote["Noise IK 加密自适应通道<br/>(LAN/P2P → TURN → Relay)"]
  Remote --> Task
  Task --> Loop["共享 AgentLoop & 工具审批门禁"]
  Loop --> Live["已打开文档：Live 编辑器适配器"]
  Loop --> Headless["未打开文档：Headless 会话"]
  Live --> Engines["纯 TS 文档引擎 + Rust 表格侧车 + PDFium WASM"]
  Headless --> Engines
  Engines --> Evidence["保存回执 / 位置差异 ChangeEvidence / 撤销栈"]
  Evidence --> Memory["Session 摘要 MD + 结构化成果记忆"]
```

- **清晰的状态所有权**：`Session` 拥有对话与记忆；`Task` 拥有目标、预算与步骤回执；`Attempt` 代表当前主机的单次租约执行。已打开文档由编辑器实时内存模型独占，未保存的 Headless 修改必须先通过标准保存校验再移交编辑器。详见 [架构说明](docs/ARCHITECTURE.md)。

---

## 命令行（CLI）与外部 Agent 自动化

所有核心文件读写与「导出为 PDF」管线均可在无可见窗口模式下运行（与 GUI 复用同一渲染导出函数，且不抢占桌面单实例锁）：

```sh
# 1. 由 Markdown 文稿直接生成原生 Word 文档并读取段落结构 JSON
bigdogoffice create --type docx --from "会议纪要.md" --out "会议纪要.docx"
bigdogoffice docs read "会议纪要.docx" --full --json

# 2. 无界面将 DOCX / XLSX / PPTX / MD / HTML 导出为版面一致的 PDF（输出单行 JSON 回执）
bigdogoffice convert "季度汇报.pptx" --to pdf --out "季度汇报.pdf" --json
```

- 完整命令语法与退出码契约见 [CLI 文档](packages/cli/README.md)。
- 仓库内置 [`skills/bigdogoffice`](skills/bigdogoffice) 办公自动化技能规范，可直接挂载至支持本地工具调用的外部开发 Agent。

---

## 安装下载与签名校验

1. **获取安装包**：前往 **[GitHub Releases 最新版本](https://github.com/whdite/bdOffice/releases/latest)** 或国内镜像 **[官方网站下载中心](https://bdoffice.deepthink-x.com/updates#downloads)** 下载对应系统架构的安装包与配套 Android APK。
2. **连接模型（可选）**：纯本地文档编辑开箱即用、完全离线；启用 AI 时在「设置 → AI 模型」填入你自有的服务商密钥或本地网关地址（详见 [模型与本地数据配置](docs/CONFIGURATION.md)）。
3. **Minisign 数字签名校验**：每个官方发行包均附带 `SHA256SUMS.txt`、`release-manifest.json` 及 `.minisig` 签名文件。固定发布公钥：

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm <下载的安装包文件名> -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

详细校验规程与历史公钥轮换记录见 [下载与完整性校验](DOWNLOADS.md) 及 [SIGNING-KEYS.md](SIGNING-KEYS.md)。Android 配对与中继服务自部署见 [Android 指南](docs/MOBILE.md) 与 [Remote 自部署](docs/REMOTE.md)。

---

## Monorepo 工程结构与源码构建

### 源码目录地图

| 路径 | 模块职责 |
| :--- | :--- |
| [`apps/shell`](apps/shell) | Electron 桌面外壳、`WebContentsView` 多标签管理、全局 AI 大狗、实验 Bot、持久任务调度与设置 |
| [`apps/docs`](apps/docs) · [`sheets`](apps/sheets) · [`slides`](apps/slides) · [`pdf`](apps/pdf) · [`markdown`](apps/markdown) · [`html`](apps/html) | 六类专业文档编辑器应用（其中 `apps/sheets/native/xlsx-engine` 为 Rust `.xlsx` 原生侧车） |
| [`apps/mobile`](apps/mobile) · [`apps/remote-server`](apps/remote-server) | Android 轻客户端（uni-app + 原生容器）与单账号自部署认证/信令/加密离线收发箱服务 |
| [`packages/*-engine`](packages) · [`pdf2docx`](packages/pdf2docx) · [`odf2ooxml`](packages/odf2ooxml) · [`doc2docx`](packages/doc2docx) | 纯 TypeScript 文档解析、版面几何重建、格式转换与窄补丁写回引擎（无 Electron 依赖） |
| [`packages/agent-core`](packages/agent-core) · [`ai-provider`](packages/ai-provider) · [`project-store`](packages/project-store) | 共享 Agent 循环、多协议流式模型适配、Session 成果记忆与回收站生命周期管理 |
| [`packages/remote-*`](packages/remote-core) · [`computer-use`](packages/computer-use) · [`cli`](packages/cli) | 自适应加密远程传输协议、独立辅助进程电脑操作工具与无界面命令行工具 |

### 从源码运行

官方 Windows 1.2.3 安装包统一分发。本次修复 ChatGPT / Codex 账户桥接，并新增 Windows 应用内签名更新，详见 [1.2.3 发行说明](https://github.com/whdite/bdOffice/releases/tag/v1.2.3)。本仓库独立维护公开源码；下方源码构建以当前公开源码为准，不包含私有发行源码。

环境要求：**Node.js 24.14+**、**npm 10+**、支持 2024 Edition 的 **Rust stable** 工具链及对应系统原生 C++ 构建工具（详见 [各平台构建说明](docs/BUILD.md)）。

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

首次全量构建（含 Rust 表格侧车与编辑器 Preload）完成后，日常开发可执行 `npm run dev` 启动热重载工作区，或运行 `npm test` 执行引擎与应用单测套件。

---

## 参与贡献、隐私与许可证

- **参与贡献**：欢迎通过 [GitHub Issues](https://github.com/whdite/bdOffice/issues) 反馈缺陷或提交 Pull Request，提交前请阅读 [贡献指南](CONTRIBUTING.md)。安全漏洞请遵循 [安全报告说明](SECURITY.md) 私密披露。
- **隐私透明**：本地编辑可离线完成，不需要上传文件到大狗Office；启用 AI 时，所选任务资料和请求按配置发送至对应模型或工具服务商。官方发行版的基础版本统计采用严格字段白名单，绝不收集任何文档内容、文件名、路径、提示词、密钥或硬件序列号，详见 [隐私说明](PRIVACY.md)。
- **开源许可与致谢**：本项目源码基于 **[Apache License 2.0](LICENSE)** 开源分发。衷心感谢 [GenOffice](https://github.com/genspark-ai/genoffice)、Electron、Univer、PDFium、pdf.js、pdf-lib、Tiptap/ProseMirror、Konva、HarfBuzz、calamine 与 IronCalc 等优秀开源项目奠定的坚实基石（详见 [NOTICE](NOTICE) 与 [ACKNOWLEDGEMENTS.md](ACKNOWLEDGEMENTS.md)）。
