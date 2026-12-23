// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese: Section[] = [
  [
    "文档批处理、AI 排版与手机续传",
    "打开文件就能处理，或让 AI 一次完成一批任务。",
    [
      "新增 9 个 AI 工具。可以直接说「按部门拆分这份表，每个部门单独保存一份」。",
      "默认先核对结果再保存副本，保留原件。需要先看效果时，可以要求「只预演，不保存」。",
      "工作记录按文件保留保存回执。右键单条记录可标记已读、删除或撤销删除。"
    ]
  ],
  [
    "Word 和 WPS 文档",
    "在「布局 → 范文排版」选择范文，或套用公文、论文、合同版式。",
    [
      "排版后回读正文、样式和对象结构。保存后可继续撤销、重做，改善中文输入、表格选区与混合字号分页。",
      "可直接打开或拖入兼容的 WPS、ET、DPS 文件，自动创建可编辑副本。加密或无法识别的旧格式仍需在原应用中另存。"
    ]
  ],
  [
    "表格汇总与拆分",
    "在「数据」中按表头合并多份明细，也能按列值拆成多个文件。",
    [
      "可指定工作表和表头行，统一不同列名并保留数据来源。无法可靠迁移的公式会先提示。",
      "修复中文跨表引用、WPS 行高和部分旧版 XLS 编码问题，改善 CSV 分隔符识别、大表重算与分页打印。"
    ]
  ],
  [
    "PPT 美化与个人模板",
    "在「设计 → 整套美化」统一风格，可指定参考稿和跳过的页面。",
    [
      "简单页面自动重排，含图表、媒体或动画的复杂页面优先保留布局。修复复制图表后原图可能跟着变化的问题。",
      "Word、表格和演示均可从「我的模板」导入模板并创建新文档。演示支持导出 POTX。"
    ]
  ],
  [
    "PDF、打印与引用",
    "批量转换文件，按指定顺序生成可核对页码的合订 PDF。",
    [
      "PDF 可批量转为 Word、表格或演示。打印前仍由你确认。Markdown 和 HTML 可从文件菜单发起转换。",
      "改善大 PDF 加载、文本框调宽和重叠提示。首页 Agent 与演示侧栏可点击带页码的 PDF 引用返回原文。"
    ]
  ],
  [
    "安卓协同 1.3.6",
    "换网络、回到前台或传输中断后，更容易接着上次的工作。",
    [
      "会话支持按未读、进行中和待确认筛选。历史消息按需加载，草稿和待发内容分开保留。",
      "增加连接检测与省电同步。文件分块传输，支持在原配对电脑上续传，下载后核对文件摘要。建议电脑和手机一起升级。"
    ]
  ]
]
const english: Section[] = [
  [
    "Batch work, AI formatting and mobile transfers",
    "Use the tools inside your editor or ask the assistant to process a batch.",
    [
      "Nine new tools support requests such as “Split this sheet by department and save one workbook per group.”",
      "The assistant checks each output before saving a new copy. Ask for a preview to skip saving.",
      "Work records track individual copies. Right-click a record to mark it read, delete it or undo deletion."
    ]
  ],
  [
    "Word and WPS documents",
    "Use Layout to match a reference document or choose a professional layout.",
    [
      "Check text, styles and objects after formatting. Keep undo history across saves. Improved Chinese input, tables and pagination.",
      "Open compatible WPS, ET and DPS files as editable copies. Encrypted and unsupported files may require conversion in the original app."
    ]
  ],
  [
    "Consolidate and split spreadsheets",
    "Use Data to align headers across files or split rows by column value.",
    [
      "Select sheets, map headers and keep sources. The app warns when formulas cannot be moved reliably.",
      "Improved Chinese sheet references, WPS row heights, XLS decoding, CSV detection, recalculation and printing."
    ]
  ],
  [
    "Slide design and templates",
    "Restyle a deck from Design. Choose a reference deck or exclude specific slides.",
    [
      "Reflow simple slides while preserving layouts with media, charts or animation. Copied charts now have independent parts.",
      "Import personal templates for Word, spreadsheets and slides. Export a presentation as a POTX template."
    ]
  ],
  [
    "PDF conversion and printing",
    "Combine files in order and review the resulting PDF before printing.",
    [
      "Convert PDFs to Word, spreadsheets or slides. Markdown and HTML also have conversion actions in the File menu. Printing needs confirmation.",
      "Improved large PDF handling and text box resizing. Follow page citations in the workspace or slides sidebar."
    ]
  ],
  [
    "Android companion 1.3.6",
    "Resume work after switching networks or returning to the app.",
    [
      "Filter conversations by status, load older messages on demand and keep drafts separate from the outbox.",
      "Check connection latency, choose low-power sync and resume file transfers with the same computer. Update both devices."
    ]
  ]
]
export function releaseHighlights(zh: boolean): Section[] {
  return zh ? chinese : english
}
