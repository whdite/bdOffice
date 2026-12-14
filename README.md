<p align="center">
  <img src="assets/mascot.webp" width="106" alt="">
</p>

<h1 align="center">大狗Office · BigDogOffice</h1>

<p align="center">
  <strong>一款能直接编辑文件的开源 AI 办公套件</strong><br>
  在一个窗口读 PDF、写文档、核对表格，再把结果做成可编辑的 PPT。
</p>

<p align="center">
  <a href="https://github.com/whdite/bdOffice/releases/latest"><img alt="Windows 最新版本" src="https://img.shields.io/github/v/release/whdite/bdOffice?label=Windows%20x64&amp;color=225c49&amp;style=flat-square"></a>
  <a href="LICENSE"><img alt="Apache License 2.0" src="https://img.shields.io/badge/license-Apache_2.0-d69b35?style=flat-square"></a>
  <a href="README.en.md"><img alt="Read in English" src="https://img.shields.io/badge/README-English-376698?style=flat-square"></a>
</p>

<p align="center">
  <a href="https://bdoffice.deepthink-x.com/api/download/windows"><strong>下载 Windows 版</strong></a> ·
  <a href="https://bdoffice.deepthink-x.com/">官网</a> ·
  <a href="https://bdoffice.deepthink-x.com/#watch">实机演示</a> ·
  <a href="https://bdoffice.deepthink-x.com/guide">上手指南</a> ·
  <a href="https://github.com/whdite/bdOffice/releases/latest">GitHub Releases</a>
</p>

[![大狗Office 实机界面。左栏是修改要求，右侧是根据预算表生成的场地比选简报，三个方案的报价和座位数可以直接编辑。](assets/showcase/slides.webp)](https://bdoffice.deepthink-x.com/guide#edit-slides)

<p align="center"><sub>开放日场地比选 · 从三份资料到一张预算表和两页简报　<a href="https://bdoffice.deepthink-x.com/guide-media/open-day-inputs.zip">下载同款练习资料（ZIP）</a></sub></p>

**1.3.0 重要更新** · [Windows 1.3.0 与 Android 0.2.0](https://github.com/whdite/bdOffice/releases/tag/v1.3.0) 新增 PPT 大纲改稿与断点续写、模型思考强度设置、动效与指定媒体、助手一键集成和手机附件传输。[完整更新日志](CHANGELOG.md)

## 用三份文件试一次

1. **打开桌面版。** 普通编辑可以直接使用。要让 AI 处理文件，在「设置 → AI 模型」里连接模型服务。[查看配置方法](docs/CONFIGURATION.md)
2. **拖入资料。** 解压上面的练习包，将 `活动需求.docx`、`参会名单.xlsx` 和 `场地报价.pdf` 一起拖进「AI 大狗」。
3. **试试这条指令。** 练习材料使用虚构数据，你可以更改人数和预算，比较推荐结果。

> 开放日改成 36 人，预算上限 7,500 元。请对照需求和报价，比较三个场地的座位和费用。在 Excel 里用公式计算总价和预算余量，再做两页 PPT。第一页给出推荐理由，第二页列出还要确认的事。分别另存为《开放日测算.xlsx》和《开放日碰头会.pptx》，保留原件。

**怎样验收？** 打开预算表，澄明厅的总价应为 `4,620 + 36 × 67 = 7,032 元`，余量为 **468 元**。改动人数，检查总价和余量是否随公式重算。再打开 PPT，核对推荐理由和预算表是否一致。[逐步对照实机截图](https://bdoffice.deepthink-x.com/guide#add-files)

<details>
<summary><strong>查看工作台、原始报价和预算公式</strong></summary>

| 交代任务 | 对照报价 |
| --- | --- |
| ![将三份资料添加到同一会话](assets/showcase/workspace.webp) | ![在 PDF 原页核对场地报价](assets/showcase/pdf.webp) |

![修改人数和预算后，Excel 中的总价和余量重新计算](assets/showcase/sheet.webp)

</details>

## 可以交给大狗的工作

| 你手上的资料 | 可以怎样处理 |
| --- | --- |
| **Word 稿件和审阅意见** | 选中要改的段落，在侧栏说明要求。调整标题、段落和表格后，回到原文核对。 |
| **Excel 台账和多份回函** | 按指定口径汇总数据，保留计算公式，生成图表。也能导入 CSV 和 TSV。 |
| **公司模板和汇报提纲** | 导入 PPTX 或 POTX 模板，沿用模板比例和品牌元素，再逐页修改文字、图表和版式。 |
| **PDF 合同或扫描件** | 对照页码查找条款，框选文字或图片提问，按需转换为可编辑文档。 |
| **Markdown 和 HTML** | 编辑源码、预览内容，把整理好的材料导出为文档或 PDF。 |

[看跨文件写作、论文排版、季度汇报和微信收件实录](https://bdoffice.deepthink-x.com/#watch) · [浏览全部功能](https://bdoffice.deepthink-x.com/features)

## 下载与使用边界

| 入口 | 用途 |
| --- | --- |
| [Windows x64](https://github.com/whdite/bdOffice/releases/latest) | 完整桌面应用。版本变化见 [更新日志](CHANGELOG.md)。 |
| [Android 协同端](https://bdoffice.deepthink-x.com/api/download/android) | 与电脑配对后查看会话、任务和文件。由桌面端调用模型并处理文件。[配对说明](docs/REMOTE.md) |
| [源码构建](docs/BUILD.md) | 自行构建桌面应用。[Android 构建说明](docs/MOBILE.md) |

- **文件与模型**　文件默认在本机打开和保存。使用在线模型时，任务所需的内容会发给所选服务商，按其规则计费。请先确认资料可以发送。[隐私说明](PRIVACY.md)
- **改动与恢复**　可选择逐项确认或自动执行。在工作记录里查看结果，对支持撤销的修改执行回退。处理复杂模板或重要文件时，建议先用副本核对排版和公式。
- **下载校验**　正式版本提供 SHA-256 清单和 Minisign 签名。[校验步骤](DOWNLOADS.md) · [签名公钥](SIGNING-KEYS.md)

## 开发与自动化

在「设置 → 集成」中选择 **Skill + CLI、MCP 或全部**，即可为 Claude Code、Codex、Orca、OpenCode 和 WorkBuddy 配置大狗 Office。也可以批量配置已检测的助手。MCP 默认使用本机 stdio，无需开放端口。Orca 首次接入需确认插件权限。其他助手可导入[办公 Skill](skills/bigdogoffice/SKILL.md) 或 ZIP。详见[接入说明](packages/cli/README.md#one-click-setup-and-mcp)。

在终端直接使用命令时，先按集成页提示配置命令行入口，再进入文件所在目录。

```sh
bigdogoffice info "参会名单.xlsx" --json
bigdogoffice sheet read "参会名单.xlsx" --range A1:D10 --json
bigdogoffice convert "开放日碰头会.pptx" --to pdf --out "开放日碰头会.pdf" --json
```

[CLI 参考](packages/cli/README.md) · [办公 Agent Skill](skills/bigdogoffice/SKILL.md) · [架构与数据流](docs/ARCHITECTURE.md)

<details>
<summary><strong>从源码运行与代码目录</strong></summary>

准备 Node.js 24.14+（24.x）、npm 10+、支持 2024 Edition 的 Rust 稳定版和系统编译工具。请先按 [构建指南](docs/BUILD.md) 安装对应平台的依赖。

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

| 目录 | 职责 |
| --- | --- |
| [apps/shell](apps/shell) | 桌面窗口、工作区、任务执行和文件权限 |
| [apps](apps) | 六个编辑器、Android 协同端与远程服务 |
| [packages/agent-core](packages/agent-core) · [packages/ai-provider](packages/ai-provider) | AI 对话循环、工具调用和模型适配 |
| [packages](packages) | 文档引擎、格式转换、渲染与 CLI |

</details>

## 参与项目

欢迎提交 [Issue](https://github.com/whdite/bdOffice/issues/new) 或 [Pull Request](https://github.com/whdite/bdOffice/pulls)。报告排版或公式问题时，请附应用版本、复现步骤、预期结果和最小脱敏样例。安全问题按 [安全策略](SECURITY.md) 反馈。

项目基于 [GenOffice](https://github.com/genspark-ai/genoffice) 开发，采用 [Apache License 2.0](LICENSE)。感谢上游项目和所有贡献者。

[贡献指南](CONTRIBUTING.md) · [版权声明](NOTICE) · [第三方致谢](ACKNOWLEDGEMENTS.md)
