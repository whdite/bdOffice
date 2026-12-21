# 导出给 WPS Office

在大狗 Office 中打开文件并保存当前版本，右键单击文档标签，选择 **导出 WPS 副本**。选择目标格式和新的文件名。完成后会在文件管理器中定位副本。原件不会被替换。

| 来源 | 跨平台通用格式 | Windows 本机 WPS 另存 |
| --- | --- | --- |
| 文字文档 DOCX | DOCX | WPS 文字 `.wps` |
| 电子表格 XLSX | XLSX | WPS 表格 `.et` |
| 演示文稿 PPTX | PPTX | WPS 演示 `.dps` |
| PDF | DOCX、XLSX、PPTX | `.wps`、`.et`、`.dps` |
| Markdown | DOCX | `.wps` |
| HTML | DOCX | `.wps` |

**选择格式。** 对方只要求能用 WPS 编辑时，优先选通用格式。现有 DOCX、XLSX、PPTX 可直接复制，保留原有结构。PDF 的三种转换分别适合编辑文字、提取表格、按页演示。需要固定版式时保留原 PDF。Markdown 和 HTML 先通过对应引擎转为 DOCX。

**本机另存。** 选择 WPS 专用扩展名需要 Windows 和已安装、已注册桌面自动化组件的 WPS Office。程序只将临时副本交给本机 WPS，另存后重新打开并检查对应的文字与表格数量、工作表名称与范围，或演示的页数、尺寸、文本、表格、图片、备注和动画数量。含视频或音频的演示请保留 PPTX。旧版 DPS 可能只留下封面图，工具会在写入前停止并说明原因。导出器不上传文档。受保护内容、宏、嵌入对象和外部数据连接可能导致转换被拒绝。保留复杂公式、动画、视频和精确排版时建议优先使用通用格式，并在接收端核对。

**文件安全。** 尚未保存的更改、转换期间变化的源文件或同名目标都可能阻止写入。请先保存当前版本，选择新的目标文件名后重试。没有 WPS 桌面组件时直接使用通用格式。请勿通过改扩展名伪装成其他格式。

## 命令行

```powershell
bigdogoffice convert report.docx --to wps --out report-copy.wps --json
bigdogoffice convert budget.xlsx --to et --out budget-copy.et --json
bigdogoffice convert deck.pptx --to dps --out deck-copy.dps --json
bigdogoffice convert report.pdf --to et --out extracted.et --json
bigdogoffice convert notes.md --to wps --out notes-copy.wps --json
bigdogoffice convert page.html --to wps --out page-copy.wps --json
```

工作区 Agent 通过 `office.export` 调用同一转换器。请明确指定目标扩展名。该工具只读取保存后已关闭的文件，并沿用工作区的读写权限。以上说明对应当前开发源码，已发布的 1.3.1 安装包不包含这个新增入口。
