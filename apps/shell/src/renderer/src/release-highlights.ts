// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese: Section[] = [
  [
    "性能模式与多文件办公",
    "同时开着表格和多份文档时，给正在编辑的文件留出更多内存。",
    [
      "新增「设置 → 通用 → 性能模式」，默认自动选择，也可以手动切换「节省内存」或「响应优先」。低配置电脑会减少预读，连续打开多份表格时按需预热。",
      "闲置标签可释放内存，点回来会重新加载。已固定、未保存、正在加载和有在途任务的文档受到保护，标签休眠可以单独关闭。",
      "首页被编辑器遮住或最小化时停止装饰动效。Word 和表格按需加载语言资源，减少每个窗口的启动开销。"
    ]
  ],
  [
    "Word 表格选择和中文排版",
    "拖选一列时，编辑和字数统计都跟随实际选区。",
    [
      "修复跨行选择一列或矩形区域时误选相邻单元格的问题，正向、反向拖选均可使用。删除只清空选中的单元格，可以撤销。",
      "状态栏和 AI 侧栏按选中的所有单元格统计。开启「仅选区」后，AI 按单元格范围读取和修改，标记为对 AI 隐藏的文字继续保密。",
      "修复部分中文标点在行末、分页和不同缩放比例下的重叠。重新换行时会复核标点位置，保留文档内容和原始字距。"
    ]
  ],
  [
    "散点图支持趋势线",
    "选中散点图，从「图表设计 → 趋势线」或右键菜单为数据系列添加拟合线。",
    [
      "支持线性、对数、指数、幂函数、多项式和移动平均。可分别设置系列、显示公式与 R²，并在保存后重新打开和编辑。",
      "按实际 X 数值拟合，区分空白、错误值和真正的零，无需在原表添加辅助列。首页 AI、表格侧栏和 CLI 也能操作趋势线。",
      "大工作簿优先索引当前表和公式依赖。节省内存模式下，首次打开尚未读取的工作表可能多等片刻。"
    ]
  ],
  [
    "PPT 放映和长稿预览",
    "全屏放映可以用滚轮前进和后退。",
    [
      "向下滚动与单击一致，先推进动画或按点击顺序播放的视频，再切到下一页。向上滚动返回上一页。保留菜单和演讲者备注区域的滚动操作。",
      "放映前优先读取当前页和相邻页。缩略图、放映总览和演讲者视图按可见区域绘制，减少长稿打开时的等待。",
      "打印和导出按页补齐图片，未预览过的页面也会加载所需资源。"
    ]
  ],
  [
    "AI 文件任务与 Rust 内核",
    "多文件任务减少常驻副本，保存前保留必要的版本核对。",
    [
      "已完成的只读任务可释放文件内容和解析缓存。重新使用时核对版本，未保存修改、进行中的读取和撤销数据继续保留。",
      "工作副本分块送检，减少大文件校验时的额外复制。Rust 公共内核参与文档结构检查、范围读取和任务规则对照。",
      "优化批量表格处理和文档摘录。改进 PPT 部件的 XML 命名空间处理，减少保存后出现的解析异常。"
    ]
  ],
  [
    "内置命令行和安卓协同",
    "改善运行环境检查的准确性，桌面和移动端同步版本。",
    [
      "修复内置 CLI 实际可执行却被报告为启动失败的问题。检查时直接使用随安装包提供的程序，区分组件缺失、版本不符和运行失败。",
      "Android 协同端更新至 1.3.8，沿用原签名与配对方式。同一网络可直接连接，登录后可使用账号中转。"
    ]
  ]
]
const english: Section[] = [
  [
    "Performance modes and multiple files",
    "Leave more memory for the document you are working on.",
    [
      "Choose Automatic, Memory saver or Faster switching in Settings → General. Automatic adjusts read-ahead for the available resources and warms another workbook view during successive opens.",
      "Idle tabs can release memory and reload on demand. Pinned, unsaved, loading and busy documents stay open. Tab sleeping has its own switch.",
      "Home decorations stop while an editor covers the page or the window is minimized. Word and Sheets load language packs on demand."
    ]
  ],
  [
    "Word table selection and Chinese layout",
    "Actions and word counts now follow the selected cells.",
    [
      "Select a column or rectangle in either direction without including adjacent cells. Delete clears the selected cells and Undo restores them.",
      "Word counts cover the entire selection. Selection-only AI requests read and edit the selected cells while respecting hidden text.",
      "Improved punctuation placement at line and page breaks across display scales without changing the document text or its original spacing."
    ]
  ],
  [
    "Trendlines for scatter charts",
    "Select a scatter chart, then choose Trendline from Chart Design or the context menu.",
    [
      "Choose linear, logarithmic, exponential, power, polynomial or moving average per series. Show equations and R² where supported and edit the result after reopening.",
      "Fitting uses numeric X values, distinguishes blanks and errors from zeros, and needs no helper column. Home AI, the Sheets sidebar and the CLI can manage trendlines.",
      "Large workbooks index the active sheet and formula dependencies first. The first visit to another sheet can take a little longer in Memory saver."
    ]
  ],
  [
    "Slide shows and long decks",
    "Use the mouse wheel to navigate a full-screen presentation.",
    [
      "Scroll down to advance the next animation or click-triggered video before changing slides. Scroll up for the previous slide. Menus and presenter notes keep their scrolling behavior.",
      "Slide shows prioritize the current page and its neighbors. The thumbnail pane, slide grid and presenter filmstrip draw pages near the viewport.",
      "Printing and export fetch the images needed for each page, including unvisited slides."
    ]
  ],
  [
    "AI file tasks and Rust components",
    "Keep fewer redundant file copies and retain version checks.",
    [
      "Finished read-only tasks release file contents and parsed data. Reopening checks the file version. Unsaved edits, undo data and active operations keep their buffers.",
      "Large staged packages use bounded transfers. Shared Rust components check package structure, read text ranges and compare task decisions.",
      "Improved batch spreadsheet processing, document excerpts and XML namespace handling for saved presentation parts."
    ]
  ],
  [
    "Bundled CLI and Android companion",
    "Improve runtime checks and align the desktop and mobile versions.",
    [
      "Fixed a false startup failure for a working bundled CLI. The check uses the bundled executable and distinguishes missing files, version mismatches and execution errors.",
      "Android 1.3.8 retains the existing signing identity and pairing flow, with local connections and optional account relay."
    ]
  ]
]
export function releaseHighlights(zh: boolean): Section[] {
  return zh ? chinese : english
}
