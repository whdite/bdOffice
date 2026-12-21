# 跨端文档兼容与导出 WPS 副本

大狗Office 直接读写标准 `.docx`、`.xlsx`、`.pptx`、`.pdf`、`.md` 和 `.html`，并持续对齐 Microsoft Office 与 WPS Office 的排版、公式与演示行为。

## 各格式互通要点

- **Word（DOCX / DOC / ODT）**：统一新建文档的主题、字体与兼容设置，改进中英文混排、行距、网格继承与表格列宽分配，局部修改尽量保留未改动段落与包内原始结构。
- **Excel（XLSX / XLS / XLSB / CSV / TSV）**：修复旧版 XLS/XLSB 跨表引用、区域公式与部分查找公式，保留隐藏工作表；表格自检可提示公式缓存不一致与越界引用；CSV/TSV 默认保留日期文本、长编号前导零及 `=` 开头原文。
- **PowerPoint（PPTX / POTX / PPT / ODP）**：支持导入自定义模板、独立备注母版与原生切换/动画/嵌入音视频，导出前检查备注、转场、动画与可编辑对象。
- **PDF 转三件套与本地 OCR**：可在完全离线环境下将 PDF 转为可编辑 Word、Excel 或 PowerPoint；表格提取更好区分列、合计与签收区，无文本层的扫描页可调用系统 OCR（Windows / macOS）。OCR 识别的金额、日期、编号与勾选框建议对照原图复核。

## Windows 一键导出 WPS 副本（`.wps` / `.et` / `.dps`）

当对方明确要求 WPS 专用格式时，在已安装 WPS Office 的 Windows 电脑上：

1. 先保存当前文档的最新版本。
2. 右键单击顶部文档标签，选择 **「导出 WPS 副本」**。
3. 选择目标格式（通用 OOXML 或 `.wps` / `.et` / `.dps`）与新文件名，完成后自动在文件管理器定位副本，**不会覆盖原件**。

| 来源格式 | 跨平台通用副本 | Windows 本机 WPS 专用副本 |
| --- | --- | --- |
| Word（.docx） | `.docx` | `.wps` |
| Excel（.xlsx） | `.xlsx` | `.et` |
| PowerPoint（.pptx） | `.pptx` | `.dps` |
| PDF（.pdf） | `.docx` / `.xlsx` / `.pptx` | `.wps` / `.et` / `.dps` |
| Markdown / HTML | `.docx` | `.wps` |

## 导出核验与注意事项

- **自动回读核验**：本机另存 WPS 副本不上传云端，程序会重新打开副本检查段落/表格数、工作表范围或幻灯片页数/备注/动画数量。
- **含音视频的演示文稿**：请优先保留 `.pptx` 通用格式。旧版 `.dps` 可能只留下静态封面图，工具会在写入前主动提醒并阻止有损导出。
- **命令行同样支持**：在终端可直接运行 `bigdogoffice convert report.docx --to wps --out report-copy.wps --json`（同样支持 `--to et`、`--to dps`）。

## 相关章节

- 批量转换与命令行参数见[命令行与智能体](help://cli)。
- 各编辑器详细操作见[Docs](help://docs)、[Sheets](help://sheets)、[Slides](help://slides)与[PDF](help://pdf)。
