// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese: Section[] = [
  [
    "文件交付核验、右键快捷任务与中文排版",
    "把常用操作放到文件右键菜单，AI 完成任务后再核对交付结果。",
    [
      "Windows 资源管理器可新建 Word、Excel 和 PPT 文件，对已有文件执行转换等快捷操作。",
      "可管理菜单总开关、各项操作、输出目录与自定义任务。普通文件转换无需调用模型。",
      "通过右键发起的 AI 任务可在工作记录中查看进度，完成后从通知打开或定位文件。"
    ]
  ],
  [
    "AI 任务与恢复",
    "识别交付要求，接着已确认的进度继续工作。",
    [
      "按任务提供工具，缺少能力时可在原会话加载。多文件任务保留目标和回执，减少重复读取与无效调用。",
      "写入前核对明确指定的单元格和演示页数，交付时检查文件格式、数量和保存结果。",
      "校验失败与执行结果未知分别处理。未找到目标时可重新定位，已确认的步骤优先回读。"
    ]
  ],
  [
    "Word 与打印",
    "改善中文输入、公文排版和长文档阅读。",
    [
      "新建中文文档默认使用宋体。改进仿宋、OPPO Sans 等字体识别及中英文混排，修复部分缩放比例下的标点重叠。",
      "补充段落标记及段落操作，改善大表格文档滚动。点击打印窗口外部不再意外关闭打印设置。"
    ]
  ],
  [
    "表格、演示与 Markdown",
    "改善多种文件在后台编辑和撤销时的表现。",
    [
      "表格格式调整与 CLI 共用规则，改进后台工作表、排序、筛选和图表操作。",
      "演示文稿可按页读取，页码越界或替换未命中时保留上一次编辑的撤销点。",
      "修复 Markdown 多行替换时的 Windows 换行差异，保留文件头和未编辑部分。失败时只返回必要的说明。"
    ]
  ],
  [
    "更新与模型连接",
    "更新异常和模型连接失败时提供更具体的处理提示。",
    [
      "改善已签名更新清单的获取和异常恢复。",
      "区分模型认证、访问权限、额度和限流问题。改进流式响应的用量统计与连接恢复。"
    ]
  ]
]
const english: Section[] = [
  [
    "Verified files, Explorer actions and Chinese typography",
    "Start common operations from a file and check what the assistant delivered.",
    [
      "Create Word, Excel and PowerPoint files in Windows Explorer or convert existing files from the context menu.",
      "Manage menu items, the output location and custom tasks. Standard conversions run without a model.",
      "Follow AI tasks in Activity and use the completion notification to open the result or its folder."
    ]
  ],
  [
    "Task execution and recovery",
    "Resume from confirmed results and check the requested output.",
    [
      "The assistant selects tools for each task and can load additional tools during the conversation.",
      "Check explicit cell destinations and slide counts before writing, then verify formats, file counts and save receipts.",
      "Invalid inputs and uncertain writes are handled separately. The assistant can locate a stale target again before continuing."
    ]
  ],
  [
    "Word and printing",
    "Improved Chinese text, official documents and navigation.",
    [
      "New Chinese documents use SimSun. Improved FangSong, OPPO Sans and mixed-script font selection and fixed punctuation overlap at fractional scaling.",
      "Added paragraph controls and improved scrolling in table-heavy files. Clicking outside the print dialog keeps its settings open."
    ]
  ],
  [
    "Sheets, slides and Markdown",
    "More reliable background editing and undo.",
    [
      "Spreadsheet formatting shares rules with the CLI. Improved background sheet, sort, filter and chart operations.",
      "Read selected slide ranges and keep the previous undo point after a failed text lookup or invalid slide number.",
      "Fixed multiline replacements across Windows line endings. Preserve the byte order mark and return compact failure details."
    ]
  ],
  [
    "Updates and model connections",
    "More specific guidance for update and connection failures.",
    [
      "Improved signed update manifest retrieval and recovery.",
      "Distinguish authentication, permissions, quotas and rate limits. Improved usage reporting for streamed responses and connection recovery."
    ]
  ]
]
export function releaseHighlights(zh: boolean): Section[] {
  return zh ? chinese : english
}
