<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/readme-hero-dark.webp">
  <img alt="大狗Office · BigDogOffice — 今天，把工作交给大狗" src="assets/readme-hero-light.webp" width="100%">
</picture>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img src="https://img.shields.io/github/v/release/whdite/bdOffice?style=flat-square&amp;label=Release&amp;color=1C1916" alt="Latest Release"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Apache_2.0-E8AF3F?style=flat-square&amp;labelColor=1C1916" alt="Apache-2.0 License"></a>
  <a href="docs/ARCHITECTURE.md"><img src="https://img.shields.io/badge/Engine-Unified_Office_Pipeline-2E6E4E?style=flat-square&amp;labelColor=1C1916" alt="Unified Office Pipeline"></a>
  <a href="PRIVACY.md"><img src="https://img.shields.io/badge/Privacy-Local--First-B8562E?style=flat-square&amp;labelColor=1C1916" alt="Local-First"></a>
  <a href="SIGNING-KEYS.md"><img src="https://img.shields.io/badge/Signing-Minisign_Verified-2D5B88?style=flat-square&amp;labelColor=1C1916" alt="Minisign Verified"></a>
</p>

<p align="center">
  <b>今天，把工作交给大狗 —— 把繁杂案头交出去，把文件与决定权留在自己手里。</b><br>
  <sub>一个窗口原生编辑 Word · Excel · PPT · PDF · Markdown · HTML ｜ 原生办公 Agent ｜ 统一文档管线引擎</sub>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/"><b>官网与主宣传片</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.8/BigDogOffice-1.3.8-windows-x64.exe"><b>Windows 安装包</b></a> ·
  <a href="https://bdoffice.deepthink-x.com/updates#macos"><b>macOS 预览版 · Apple 芯片</b></a> ·
  <a href="https://github.com/whdite/bdOffice/releases/download/v1.3.8/AI-BigDog-1.3.8-android.apk"><b>Android 协同端</b></a><br>
  <sub><a href="https://bdoffice.deepthink-x.com/#watch">实机演示</a> ·
  <a href="https://bdoffice.deepthink-x.com/features">完整能力</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">使用指南</a> ·
  <a href="DOWNLOADS.md">签名校验</a> ·
  <a href="CHANGELOG.md">更新记录</a> ·
  <a href="README.en.md"><b>English</b></a></sub>
</p>

> **[1.3.8 更新](https://github.com/whdite/bdOffice/releases/tag/v1.3.8)** ｜ 性能模式、散点图趋势线和 Word、PPT 操作改进。[完整更新日志](CHANGELOG.md)

官方安装包支持个人空间和账号跨网中转。社区源码支持免登录局域网协作和自部署连接，未包含托管云服务的实现。

---

## 为什么是大狗Office？

大多数 AI 办公工具只是在文档旁边贴了一个聊天窗口——问完还得自己复制粘贴、重调格式、来回核对数字。

**大狗Office（BigDogOffice）** 是一款开源、本地优先的 AI 原生办公套件。它把 **六类原生文档编辑器**、**原生办公 Agent** 和 **强大的统一文档管线引擎** 揉进同一个工作台：从拖入一叠原始资料，到跨文件核对、公式测算、成稿排版、云端留存与多人共编，一整件事都能在本地稳稳走完。

- **原生办公 Agent，不是外挂聊天框**：大狗能直接读懂你拖进来的多份资料，也看懂你正在文档里选中的段落、单元格或幻灯片。执行过程实时可见、支持随时打断与改指令；任何新建或改写都会先停靠在底部审批栏等你确认后才真正保存，事后还能按工作记录逐项回看与一键撤销。
- **强大的统一管线引擎，一套底座通吃全场景**：我们把文档解析、版式编辑、公式计算、格式互转、审校核验与权限把关统一到同一条管线里。无论你是从首页指令栏、编辑器侧栏、桌面常驻的大狗桌宠、大狗 Bot、Android 手机端，还是通过 Claude Code、Codex、Orca 等外部助手发号施令，背后都共享同一套可靠引擎、同一套审批底线与同一份清晰回执。
- **本地优先，开源免费**：离线编辑六类文档无需账号、不强制接入模型；需要 AI 时自带你信任的模型服务商或本地模型，文件始终保存在你自己的电脑上。

---

## 核心功能全景

<table>
  <thead>
    <tr>
      <th align="left" width="26%">核心能力</th>
      <th align="left">能为你做什么</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td valign="top"><b>01 · 原生办公 Agent</b></td>
      <td>在首页直接输入任务，或把整个文件夹拖进对话框即可开工。大狗自动阅读并交叉比对 Word、表格、PPT、PDF、Markdown 与 HTML 资料，流式展示每一步进度；写盘前先在底部审批栏呈现拟改内容，点「仅允许本次」才真正落地，改完可对照工作记录随时回退。</td>
    </tr>
    <tr>
      <td valign="top"><b>02 · 六端原生引擎<br>兼容 Office 与 WPS</b></td>
      <td>同一窗口多标签原生编辑六类文档，全面兼顾 <b>Microsoft Office</b> 与 <b>WPS</b> 的版式与打开体验：<br>• <b>Word</b>：精准保留复杂排版、表格分页、样式目录与修订批注，改完交稿不跑版。<br>• <b>Excel</b>：流畅处理公式重算、多表跨区核对与原生图表，改一个参数全表联动。<br>• <b>PPT</b>：支持导入团队 <code>.pptx / .potx</code> 模板，先审大纲再成稿，支持改标题调页序、嵌入音视频与多维原生动效，暂停后还能「继续生成」补齐缺页。<br>• <b>PDF</b>：原页直接改字改图、批注签章，支持本地无损转 Word / Excel / PPT 及扫描件 OCR 识别。<br>• <b>Markdown &amp; HTML</b>：所见即所得与源码双模式切换，一键导出正式文档。<br>• <b>WPS 副本导出</b>：支持一键导出带回读核验的 <code>.wps / .et / .dps</code> 副本。</td>
    </tr>
    <tr>
      <td valign="top"><b>03 · 大狗桌宠助手</b></td>
      <td>常驻桌面角落的轻量 AI 伙伴。初次见面通过四步引导记住彼此称呼，自带 26 种生动姿态；任意软件里选中文字按 <code>Ctrl + Alt + G</code> 即可划词直问，支持按需读取剪贴板、Windows 本地离线语音听写与零消耗主动提醒，随时接住灵感并一键切回完整工作区。</td>
    </tr>
    <tr>
      <td valign="top"><b>04 · 个人云空间<br>随时下载与好友共编</b></td>
      <td>本地编辑、云端留存——即使原电脑已经关机，出门在外用任意浏览器也能随时预览和下载最新原件。支持通过用户号精准分享，或生成短期单次邀请链接，把项目、单文件或协作组发给好友；好友在各自的大狗里即可本地共同编辑，并发保存不覆盖，每版变更日志清晰可追溯、一键恢复。</td>
    </tr>
    <tr>
      <td valign="top"><b>05 · 大狗 Bot 与<br>Android 跨网协同</b></td>
      <td>桌面大狗 Bot 可在本机只读整理微信来件并转为待办与定时提醒（绝不代发消息）。扫码配对 Android 协同端后，外出时也能跨网续聊、传附件、在手机上预览文档与审批改动，并直接下载校验完整的原件；繁重的文档处理仍由电脑本地执行。</td>
    </tr>
    <tr>
      <td valign="top"><b>06 · 自由模型与<br>外部助手集成</b></td>
      <td>支持接入 DeepSeek、OpenAI、Anthropic、Gemini、本地 Ollama 及兼容服务，按连接勾选常用模型与思考强度。打开「设置 → 集成」，还能一键把大狗的统一文档能力接入 <b>Claude Code、Codex、Orca、OpenCode、WorkBuddy</b>，让你的编程助手也能直接读写和转换真实办公文档。</td>
    </tr>
  </tbody>
</table>

> 部分前沿功能（如大狗桌宠、个人云空间与重构后的兼容引擎）已在[官网主宣传片与指南](https://bdoffice.deepthink-x.com/)公开实机演示，并将在后续正式版陆续面向全部用户推送。

---

## 工作台实景一览

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/home-1.3.5.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/home-1.3.5.webp" width="100%" alt="大狗Office 统一工作台首页"></a><br>
      <b>统一工作台 · 首页直接开工</b><br>
      <sub>在首页直接输入任务或拖入文件夹，六类文档一键新建，最近文件与侧栏清晰归位。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/paper-approval.webp"><img src="https://bdoffice.deepthink-x.com/showcase/paper-approval.webp" width="100%" alt="原生办公 Agent 与底部确认审批栏"></a><br>
      <b>原生 Agent · 落盘前先审批</b><br>
      <sub>跨多份资料核对结论，真正写回文件前先在底部置顶卡片等你点「仅允许本次」。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/desktop-pet.webp"><img src="https://bdoffice.deepthink-x.com/showcase/desktop-pet.webp" width="100%" alt="大狗桌宠助手：四步初次见面与桌面常驻待命"></a><br>
      <b>大狗桌宠 · 桌面常驻轻陪伴</b><br>
      <sub>26 种生动姿态随时待命，支持划词直问、按需剪贴板、本地离线语音听写与主动提醒。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/showcase/personal-cloud.webp"><img src="https://bdoffice.deepthink-x.com/showcase/personal-cloud.webp" width="100%" alt="个人云空间：项目留存、网页取用与好友协同"></a><br>
      <b>个人云空间 · 随时分享与好友共编</b><br>
      <sub>电脑关机也能网页下载原件，通过用户号或邀请链接拉好友本地一起改，变更日志可回溯。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/docs.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/docs.webp" width="100%" alt="Word 文档原生编辑与 AI 侧栏润色"></a><br>
      <b>Word · 复杂版式兼容 Office / WPS</b><br>
      <sub>清晰保留标题样式、表格分页与修订批注，在侧栏选中段落即可定向润色、续写或校对。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/sheet.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/sheet.webp" width="100%" alt="Excel 表格公式自动重算与原生图表"></a><br>
      <b>Excel · 公式重算与原生图表</b><br>
      <sub>多表预算核对、公式联动重算与原生图表一屏呈现，数值变化结果即时同步。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/slides.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/slides.webp" width="100%" alt="PPT 多维原生动效与图表演示"></a><br>
      <b>PPT · 模板创作与多维动效</b><br>
      <sub>沿用团队模板，先定大纲再生成，支持逐页精修、图表动画与嵌入音视频。</sub>
    </td>
    <td width="50%" valign="top">
      <a href="https://bdoffice.deepthink-x.com/guide-media/pdf.webp"><img src="https://bdoffice.deepthink-x.com/guide-media/pdf.webp" width="100%" alt="PDF 原页直改文字、批注与无损转 Office"></a><br>
      <b>PDF · 原页真改字与一键转 Office</b><br>
      <sub>对照原页直接修改文字、添加高亮批注，并可本地无损转换为 Word、Excel 或 PPT。</sub>
    </td>
  </tr>
</table>

> **观看完整实机演示并跟着做一遍**　[去官网直接看主宣传片](https://bdoffice.deepthink-x.com/) · [更多分主题短片](https://bdoffice.deepthink-x.com/#watch) · [下载开放日练习包（ZIP）](https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip) · [图文操作指南](https://bdoffice.deepthink-x.com/guide)

<details>
<summary><b>展开查看 3 分钟体验同款提示词</b></summary>

解压开放日练习包，把 `活动需求.docx`、`参会名单.xlsx` 和 `场地报价.pdf` 一起拖进「AI 大狗」（示例均使用虚构数据）：

> 开放日改成 36 人，预算上限 7,500 元。请对照需求和报价，比较三个场地的座位和费用。在 Excel 里用公式计算总价和预算余量，再做两页 PPT。第一页给出推荐理由，第二页列出还要确认的事。分别另存为《开放日测算.xlsx》和《开放日碰头会.pptx》，保留原件。

澄明厅总价应为 `4,620 + 36 × 67 = 7,032 元`，预算余量为 **468 元**。在表格里把人数改成其他数字，公式结果会立即联动更新。

</details>

---

## 统一管线如何把一件事稳稳做完

在大狗Office 里，你不用操心“从哪里发指令、会不会改乱原件、不同入口能力一不一样”。所有入口都接入同一套 **统一文档管线引擎**：

```mermaid
flowchart LR
  subgraph Entry["任意入口发起任务"]
    A["首页指令栏 · 编辑器侧栏"]
    B["大狗桌宠 · 大狗 Bot"]
    C["Android 手机 · 外部编程助手"]
  end

  subgraph Pipeline["统一文档管线引擎"]
    P1["原生办公 Agent<br/>跨文件理解 · 规划 · 核对"]
    P2["写入审批闸门<br/>预览拟改内容 · 确认后落盘"]
  end

  subgraph Output["六类原生引擎与交付"]
    O1["Word · Excel · PPT<br/>PDF · Markdown · HTML"]
    O2["本地原件 · 工作记录回退<br/>个人云同步与好友共编"]
  end

  A --> P1
  B --> P1
  C --> P1
  P1 --> P2
  P2 --> O1
  O1 --> O2
```

- **改前看得见**：无论任务来自桌面、桌宠还是手机，涉及新建或改动本地文件时，都按你的审批规则先确认再写盘，避免“黑盒乱改”。
- **原件有保护**：尽量保留原文档的样式、公式与页面结构，并完整记录每一步变更；做错方向时随时从工作记录回退，个人云空间也保留逐版历史可一键恢复。
- **能力不割裂**：同一套文档引擎既服务图形界面，也通过 CLI 与本地 MCP 服务外部编程助手（[查看面向开发者的架构说明](docs/ARCHITECTURE.md)）。

---

## 接入外部 AI 编程助手（CLI 与 MCP）

如果你平时也在使用 **Claude Code、Codex、Orca、OpenCode 或 WorkBuddy**，只需打开大狗Office 的「设置 → 集成」，即可一键为它们装上大狗的文档读写与格式转换能力，全程在本机运行，无需开放网络端口。

```sh
# 读取表格数据、检查演示文稿，或一键导出 PDF
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice slides read "开放日碰头会.pptx" --full --json
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI 命令手册](packages/cli/README.md) · [一键集成说明](packages/cli/README.md#one-click-setup-and-mcp) · [大狗 Office Skill](skills/bigdogoffice/SKILL.md)

---

## 下载安装与快速上手

1. **下载桌面版**：获取当前正式版 [Windows 1.3.8 安装包（x64）](https://github.com/whdite/bdOffice/releases/download/v1.3.8/BigDogOffice-1.3.8-windows-x64.exe)，或在[官网下载中心](https://bdoffice.deepthink-x.com/updates#downloads)查看所有版本。已安装用户可在「设置 → 关于」检查更新。
2. **按需配置模型**：只想离线看改文档可直接跳过引导；需要使用 AI 时，在「设置 → AI 模型」填入任意兼容 API 或连接支持的账号即可。[模型配置指南](docs/CONFIGURATION.md)
3. **可选配对手机**：安装 [Android 1.3.8 协同端](https://github.com/whdite/bdOffice/releases/download/v1.3.8/AI-BigDog-1.3.8-android.apk)，在桌面「设置 → 手机协作」扫码配对即可跨网续聊、收发原件与处理审批。[手机协同指南](docs/MOBILE.md) · [自部署 Remote](docs/REMOTE.md)

<details>
<summary><b>安装包签名校验（Minisign）与开发者源码构建</b></summary>

### 官方安装包签名校验

正式发行版均附带 `SHA256SUMS.txt` 与 `.minisig` 签名文件，可用以下发布公钥核验安装包完整性：

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

```sh
minisign -Vm BigDogOffice-1.3.8-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

详见 [下载与完整性校验](DOWNLOADS.md) · [签名公钥与轮换记录](SIGNING-KEYS.md)。

### 从源码构建与目录一览

环境要求：**Node.js 24.14+（24.x）**、**npm 10+**、支持 2024 Edition 的 **Rust stable** 及系统编译工具（详见 [构建指南](docs/BUILD.md)）。

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

| 路径 | 说明 |
| :--- | :--- |
| [`apps/shell`](apps/shell) | 桌面工作台、多标签窗口、首页 Agent、大狗 Bot 与设置 |
| [`docs`](apps/docs) · [`sheets`](apps/sheets) · [`slides`](apps/slides) · [`pdf`](apps/pdf) · [`markdown`](apps/markdown) · [`html`](apps/html) | 六类原生文档编辑器 |
| [`apps/mobile`](apps/mobile) · [`apps/remote-server`](apps/remote-server) | Android 协同端与自部署 Remote 服务 |
| [`packages`](packages) | 文档引擎、格式转换、[Agent 核心](packages/agent-core)、[模型协议](packages/ai-provider)、[任务存储](packages/project-store)、[跨端连接](packages/remote-core)与 [CLI](packages/cli) |

</details>

---

## 隐私、参与贡献与开源许可

- **隐私与安全**：文档默认在本机打开与保存；调用在线模型、联网检索、图片服务或开启个人云空间时，均由你主动选择与控制。[隐私说明](PRIVACY.md) · [安全反馈](SECURITY.md)
- **欢迎参与贡献**：遇到排版、公式或使用体验问题，欢迎提交 [Issue](https://github.com/whdite/bdOffice/issues/new) 或 [Pull Request](https://github.com/whdite/bdOffice/pulls)。[贡献指南](CONTRIBUTING.md)
- **开源许可与致谢**：大狗Office 基于 [GenOffice](https://github.com/genspark-ai/genoffice) 演进开发，采用 [Apache License 2.0](LICENSE) 开源许可。感谢上游项目及每一位社区贡献者。[版权声明](NOTICE) · [第三方致谢](ACKNOWLEDGEMENTS.md)
