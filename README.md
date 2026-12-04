<p align="center"><img src="assets/bigdog-office.png" width="112" alt="大狗Office 标志"></p>

# 大狗Office · BigDogOffice

大狗Office 是一款本地优先的开源办公套件。你可以在同一个桌面工作区编辑文档、表格和幻灯片，让 AI 修改选中的内容，也可以把涉及多份文件的任务交给首页的「AI 大狗」。配对的 Android 手机可以查看待办、继续办理并取回电脑保存的成果。

[下载最新版本](https://github.com/whdite/bdOffice/releases/latest) · [官方网站](https://bdoffice.deepthink-x.com/) · [更新日志](CHANGELOG.md) · [Apache-2.0 许可证](LICENSE)

## 主要功能

| 场景 | 可以做什么 |
| --- | --- |
| 编辑文件 | 为 DOCX 排版和修订，在 XLSX 中处理公式与数据，制作 PPTX 幻灯片，为 PDF 添加批注，以及编辑 Markdown 和 HTML。 |
| 使用 AI 办公 | 文件侧栏可以按选区改写段落，首页「AI 大狗」可以跨文件查找和比对资料。涉及写入的任务会记录修改位置、保存状态和核验结果。 |
| 跟进待办 | 在「设置 → 实验功能」启用大狗 Bot 后，可以登记待办、设置提醒或安排每日汇总。Windows 的微信收件支持已打开会话中新增的消息，也支持本机桥接上报。办理选择和提醒都在大狗内完成。 |
| 手机协作 | Android 配对后可以查看同一份待办与通知、继续办公会话，预览或下载桌面生成的文件。文件处理由电脑执行。 |
| 脚本自动化 | 使用 `bigdogoffice` CLI 创建、读取、转换或渲染 Office 文件，按需输出 JSON 供脚本处理。 |

## 安装与快速开始

1. 从官网下载 Windows x64 安装包并安装。需要手机协作时，再安装配套的 Android APK。[官网下载](https://bdoffice.deepthink-x.com/updates) · [下载与签名校验](DOWNLOADS.md)
2. 打开文件即可开始普通编辑。使用 AI 时，在桌面设置中选择模型服务并配置连接。编辑和保存都在本机进行，AI 指令和完成任务所需的内容会发送给你配置的服务。[模型配置](docs/CONFIGURATION.md) · [隐私说明](PRIVACY.md)
3. 打开一份会议纪要（`.docx`），选中需要整理的几段文字，在文件侧栏输入下面的指令。

   > 把选中的内容整理成编号行动项，保留原有的负责人和截止日期。保存文档，并列出改动的位置。

手机协作需先连接桌面与自部署的 Remote 服务，再从桌面「设置 → 手机协作」生成邀请并在手机上配对。[Android 使用指南](docs/MOBILE.md) · [Remote 自部署](docs/REMOTE.md)

## 命令行示例

在桌面设置的集成页启用命令行访问，打开一个新终端。假设当前目录已有 `会议纪要.md`，下面两条命令会生成 Word 文档，再读回其内容和段落结构。

```sh
bigdogoffice create --type docx --from "会议纪要.md" --out "会议纪要.docx"
bigdogoffice docs read "会议纪要.docx" --full --json
```

表格范围读取、幻灯片渲染和其他文件操作见 [CLI 文档](packages/cli/README.md)。

## 从源码运行

准备 Node.js 24.x（24.14.0 起）、npm 10 或更高版本，以及支持 Rust 2024 Edition 的稳定工具链。Windows 还需要 Visual Studio Build Tools 的 C++ 构建工具和 Windows SDK。[各平台构建要求](docs/BUILD.md)

```sh
git clone https://github.com/whdite/bdOffice.git
cd bdOffice
npm ci
npm run typecheck
npm run build:all
npm exec -- electron apps/shell
```

首次构建完成后，使用 `npm run dev` 启动开发环境。桌面打包、Android 和 Remote 的构建步骤见[构建指南](docs/BUILD.md)。

## 项目结构

| 目录 | 职责 |
| --- | --- |
| [apps/shell](apps/shell) | Electron 桌面外壳、文件标签、AI 工作区、Bot 与任务调度 |
| [apps](apps) 下的 `docs`、`sheets`、`slides`、`pdf`、`markdown`、`html` | 六个编辑器及其桌面视图 |
| [packages](packages) | 文档引擎、Agent 循环、模型适配、会话存储和命令行工具 |
| [apps/mobile](apps/mobile) · [apps/remote-server](apps/remote-server) | Android 客户端，以及配对、连接中继与离线投递服务 |
| [skills](skills) | 随项目提供的办公自动化指引 |

桌面负责执行任务并保存文件，编辑器持有打开文档的实时状态。会话、任务和保存回执之间的关系见[架构说明](docs/ARCHITECTURE.md)。

## 参与贡献

欢迎提交问题和 Pull Request。报告缺陷时，请附上系统、应用版本、复现步骤和预期结果。提交代码时，请说明改动影响的编辑器或模块，以及验证方式。[Issues](https://github.com/whdite/bdOffice/issues) · [贡献指南](CONTRIBUTING.md)

安全问题请通过维护者的私密报告渠道反馈。[安全报告说明](SECURITY.md)

## 许可证与致谢

项目源码采用 Apache License 2.0。上游编辑引擎、字体和随附的第三方组件保留各自的版权与许可声明。[LICENSE](LICENSE) · [NOTICE](NOTICE) · [上游与第三方致谢](ACKNOWLEDGEMENTS.md)
