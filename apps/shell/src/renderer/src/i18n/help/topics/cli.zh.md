# 命令行与代理

每个安装版本都带一个 `bigdogoffice` 命令，它驱动的是窗口所用的同一套引擎——同样的解析器、同样的写入器、同样的渲染器。应用保存的文件和命令写出的文件是同一个文件；应用 AI 面板能通过的检查，命令也能通过。

```sh
bigdogoffice --help          # every command
bigdogoffice guide slides    # the op reference, for writing your own
```

整个界面就在这一屏里——每个命令后面都有一行说明它是做什么的，然后是全局选项和退出码：

## 连接常用助手

在「设置 → 集成」选择 Skill + CLI、MCP 或全部，再点击对应助手。也可一键安装已检测到的助手。只有 Skill + CLI 和全部会配置用户 PATH，重新打开终端后生效。选择 MCP 时，助手通过本机 stdio 启动服务。

```sh
bigdogoffice skill setup codex --mode both --dry-run --json
bigdogoffice skill setup claude-code codex orca opencode workbuddy --mode both --json
bigdogoffice skill setup all --mode mcp --json
bigdogoffice mcp list --json
bigdogoffice skill doctor orca --verify --json
bigdogoffice skill pack --out bigdogoffice-skill.zip --json
```

`--dry-run` 只预览。选择 `--mode mcp` 或 `both` 时，`all` 仅包含已检测到的五类常用助手。指定名称可提前配置。Orca 首次注册需要确认本机插件权限。其他兼容助手可导入 ZIP 或指定技能目录。远程环境需要在执行主机上单独配置。完成后请新开对话，试试「用大狗 Office 将这份提纲整理成 Word 报告并核对排版」。

## 值得记住的命令

| 命令              | 作用                                                                                                                                   |
| ----------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `open`            | 在应用里打开文档；应用没在运行时会先启动。                                                                                             |
| `selection`       | 应用正在运行时，用户此刻在该文件里选中的内容——也就是“这个”“这里”的指针。按文件所在的编辑器，返回块范围、工作表范围、幻灯片元素或页面。 |
| `convert`         | 用应用自己的引擎在格式之间转换。                                                                                                       |
| `create`          | 从结构化内容创建文档。                                                                                                                 |
| `render`          | 每页一张 PNG，按渲染器排出的版式输出。                                                                                                 |
| `pdf`             | 逐页读取 PDF 的文字层，不需要启动应用进程。                                                                                            |
| `info`            | 文档的元数据与结构摘要。                                                                                                               |
| `search`          | 通过应用里配置的提供方做网页或图片搜索。                                                                                               |
| `image` / `media` | 生成图片，或描述图片、视频、音频文件并向它们提问。                                                                                     |
| `merge`           | 填充 `.docx`、`.pptx` 或 `.xlsx` 模板里的 `{{key}}` 占位符。                                                                           |
| `capabilities`    | 报告本机配置了哪些云端功能。                                                                                                           |
| `guide`           | 操作参考与设计指南，由执行器校验所依据的同一份定义生成，因此不会与 `apply` 接受的内容产生偏差。`--json` 会带上每个操作的 schema 返回。 |
| `install-cli`     | 把 `bigdogoffice` 放进 `PATH`。                                                                                                        |
| `skill`           | 列出本机找到的编程代理，并在其中安装或更新 大狗Office 技能。                                                                           |
| `mcp`             | 提供本地 Model Context Protocol 文档工具。                                                                   |

## 编辑：docs、sheets、slides

`bigdogoffice docs`、`bigdogoffice sheet` 和 `bigdogoffice slides` 都要先接一个子命令——`read`、`apply`、`check`，slides 另有 `audit`、`render`、`replace`——然后通过应用所用的同一条写入路径读写。它们共享一套词汇：一个 **op** 就是一次编辑，一个 **spec** 就是按顺序应用的一组 op。

```sh
bigdogoffice sheet read report.xlsx
bigdogoffice slides apply deck.pptx --ops ops.json --dry-run
bigdogoffice docs apply brief.docx --ops ops.json
```

`--dry-run` 只报告一批操作会做什么，不写入任何内容，这是让一份 spec 落地前先自查最省事的办法。应用里的 AI 面板跑的就是这些 op，所以凡是你能让它做的事，都能写成脚本。

## Model Context Protocol

`bigdogoffice mcp` 提供本机 MCP 工具。`bigdogoffice mcp list --json` 可检查注册情况。

## 命令不会做的事

它只负责读写文件。它不是应用：没有窗口，应用内的更新对话框也不适用。凡是需要窗口的事——AI 面板、对渲染后幻灯片的 QC 检查——都得等你打开文件。`bigdogoffice render` 可以在没有窗口的情况下拿到像素，`bigdogoffice slides` 也能自己检查一份演示文稿的版面。
