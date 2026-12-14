// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese:Section[] = [
  [
    "PPT 改稿、续写与动效",
    "重开大纲、换模板或从缺页继续，保留已经完成的页面。",
    [
      "大纲确认后，仍可在 PPT 侧栏选择「编辑大纲」或「更换模板」。取消修改会保留原方案，重新打开历史会话也能找回已确认的文字。",
      "页面按顺序写入。停止后，在原文稿、原对话点「继续生成」即可补齐缺页。只改待生成页时保留已完成页，改动已完成页、总页数或模板前会提示重新生成。",
      "修复重试后反复要求确认大纲的问题。写入前核对文稿版本，避免覆盖手工修改。封面和尾页即使同名，也可以按页码分别设置版式或图片。",
      "可选搜图服务拒绝请求或限流时，优先使用已有素材和原生图形继续制作。明确指定的图片、视频和音频仍按要求处理。",
      "生成或修改 PPT 时，可指定页面切换、元素动画、播放顺序、时长与延迟。可选择静态、商务、演示或发布会风格。",
      "指定某一页使用已添加的图片、音频或视频，设定位置、尺寸及播放时机。支持点击播放、与上一动画同时播放或在上一动画结束后播放。",
      "将媒体嵌入 PPTX，追加页面时保留已有资源与动效。保存后可以重新读取动画、切换和媒体信息，检查指定素材是否到位。",
      "在 1.2.5 引入的自定义模板基础上，改进内容槽、版面检查和用户模板与媒体的配合。实际播放还取决于设备和播放器的解码支持。"
    ]
  ],
  [
    "调整模型思考强度，跨文件接续工作",
    "在 API、账号、Agent 和 PPT 侧栏设置思考强度。",
    [
      "在「设置 → AI 模型」的「对话 API」或「账号登录」里调整思考强度，也可在首页 Agent 和 PPT 侧栏直接切换，下次请求生效。",
      "按接入方式和模型分别记忆选择。ChatGPT 账号按当前模型支持的档位显示，选「默认」即可恢复原设置。更高强度可能增加等待时间和用量。",
      "精简模型反复收到的网页摘录和模板说明，保留来源链接与资源编号。已确认大纲可直接复用，支持只向指定页补充排版要求。",
      "首页 Agent 根据文件类型和当前打开状态选择 Word、表格、演示、PDF、Markdown 或 HTML 的可用工具。打开的文档优先使用编辑器中的当前内容。",
      "补齐 Markdown 和 HTML 的创建、读取与修改，以及 PDF 批注等操作。对只读、尚未保存及已落盘的状态分别处理，减少把内存中的编辑误报为文件已交付。",
      "命令行新增 office read、office apply 和 office run。多文件计划按顺序执行。中途出错会保留已完成的结果，并报告失败步骤和剩余工作。",
      "加强桌面、Bot 与手机委托任务的成果核对，按本次任务的工作区和文件回执关联结果，便于从原会话继续查看。"
    ]
  ],
  [
    "把大狗 Office 接到常用助手",
    "在「设置 → 集成」配置 Skill、CLI 和本地 MCP。",
    [
      "「设置 → 集成」提供 Claude Code、Codex、Orca、OpenCode 和 WorkBuddy 的独立入口。可一次配置已检测到的助手，也可以按名称提前准备。",
      "可选 Skill + CLI、本地 MCP 或全部。共享目录只安装一次技能，MCP 按助手分别注册。仅注册 MCP 不改用户 PATH，也不需要打开 HTTP 端口。",
      "注册前会检查服务能否启动并返回文档工具。保留已有同名服务、自定义配置和用户修改的技能。Orca 首次注册需确认插件权限。",
      "Skill 更新到 2.70.0，可导出 ZIP。优先使用助手已经提供的 MCP 工具，缺少对应能力时再走本机 CLI。写入结果不明确时先检查目标文件，避免重复执行。"
    ]
  ],
  [
    "首页、工作台和首次上手全面更新",
    "六套桌面配色、五步快速上手和两个工作台的任务示例。",
    [
      "首页将打开文件和 AI 创作放到常用位置，六种文件格式使用独立图标。重整设置页导航、选择菜单、输入框和按钮，改善窄窗口与键盘操作。",
      "海湾蓝、松石青、鸢尾紫、琥珀橙、玫瑰红和石墨灰可搭配浅色、深色或跟随系统。桌面配色不会改写文档内容和编辑器颜色。",
      "首次引导可以直接配置 API、连接支持的账号、试用 Agent、启用大狗 Bot 和浏览 Skill。任一步均可跳过，以后可从首页指南针再次进入。",
      "Agent 和 Bot 分别提供报告、演示、表格以及待办、提醒、工作小结示例。点击只会填入草稿，已有内容可保留，再由你决定是否发送。",
      "升级后首次回到首页展示本版更新日志。以后可从「设置 → 关于」重新查看。"
    ]
  ],
  [
    "连接、搜索与运行稳定性",
    "跨网配对、搜索设置、电脑操作与故障诊断改进。",
    [
      "手机协作设置整合服务地址、传输方式、启动与配对二维码。支持跨网使用同一个 HTTPS 服务，直连受限时可以选择加密中继。",
      "修复首页文件搜索设置跳转，恢复本地文件排序的独立测试和保存入口。语义排序默认关闭，开启前可查看会向所选服务发送哪些内容。",
      "改进电脑工具在网页和桌面控件之间的选择。文件上传、下载和下拉选择增加目标核对，写入超时后避免换一个执行器再次提交。",
      "改进界面无响应时的检测与恢复、故障原因分类和诊断摘要。可选改善计划按用户选择生效，可在设置中查看统计与隐私说明。",
      "官网重做首页、功能演示和下载入口，更新日志分别列出 Windows 和 Android 的改动。",
      "移除旧的 Mingle 接入和独立调度链路，保留首页 Agent、大狗 Bot 和手机协作的现有入口。"
    ]
  ],
  [
    "Android 0.2.0 · 手机协作",
    "在手机上提交附件、预览结果、保存原件。",
    [
      "简化扫码、相册识别和粘贴配对码的流程，明确当前电脑与连接状态。手机和电脑可以处于不同网络，需能访问同一个 HTTPS Remote 服务。",
      "自动连接遇到网络故障时，保留原服务和目标电脑，尝试加密中继。可在设置里选择「仅加密中继」，已配对设备会记住传输偏好。",
      "可在可写的办公对话中添加文件，一次最多 4 个，单个不超过 16 MB，合计不超过 24 MB。传送附件时电脑需要在线。",
      "附件按块传输，重连后先核对任务回执。未完成的分块最多暂存 15 分钟。附件内容不会进入离线文字待发队列。",
      "「成果与文件」支持按文件名和类型筛选。CSV、TSV 可按表格查看，Markdown 和 JSON 可切换格式视图与原文，HTML 以源码显示。",
      "PDF 与 Office 预览支持翻页和缩放。可以通过 Android 系统文件选择器保存原件。改进窄屏导航、宽屏布局和文件状态提示。",
      "保留原应用身份，支持从 0.1.8 直接覆盖升级。建议同时升级电脑端，以使用新的附件和文件预览能力。"
    ]
  ]
]
const english:Section[] = [
  [
    "Revise and resume presentations",
    "Reopen the outline, switch templates or continue from the missing slides.",
    [
      "Edit a confirmed outline without starting over. Cancelling a revision keeps the previous plan.",
      "Resume in the same document and conversation to fill missing slides. Changes to unfinished slides preserve completed work. The editor checks for manual edits before each write.",
      "An optional image search outage no longer interrupts slide creation. Use existing assets or native graphics while keeping explicitly requested media.",
      "Choose static, business, presentation or launch styling and set slide transitions and animation timing.",
      "Use selected images, video and audio. Set an object’s position, size and playback trigger.",
      "Reopen the PPTX to inspect media, transitions and animations. Playback depends on the codecs available on the device.",
      "Continue a deck with a custom template and retain the original media and effects."
    ]
  ],
  [
    "Model reasoning and cross-file tasks",
    "Adjust reasoning effort in API settings, account settings, Agent or the presentation sidebar.",
    [
      "Choose a level for each supported model or reset to Default. Higher effort may take more time and tokens.",
      "Reuse the approved outline, target slides by number and send shorter source excerpts while retaining links.",
      "Open documents use the current editor where supported. Saved output and in-memory changes have distinct status.",
      "Use office read, office apply and office run to route local files. Multi-file plans retain completed steps when interrupted.",
      "Check task deliverables in the original conversation on desktop, Bot or phone."
    ]
  ],
  [
    "Set up your assistants",
    "Choose Skill + CLI, local MCP or both in Settings → Integrations.",
    [
      "Configure Claude Code, Codex, Orca, OpenCode and WorkBuddy. Shared skills install once and MCP registers per client.",
      "Verify the local service and keep custom entries intact. Orca asks you to approve its local plugin.",
      "Export Skill 2.70.0 as a ZIP. After an uncertain write, check the output before switching tools."
    ]
  ],
  [
    "Your workspace",
    "Six desktop palettes, a guided setup and separate starting points for Agent and Bot.",
    [
      "Choose a palette independent of editor colors. Get started with an API or account, then try Agent, Bot and Skills. Skip any step.",
      "Examples fill your draft without sending it. Review this changelog in Settings → About."
    ]
  ],
  [
    "Connections and stability",
    "Easier pairing, local file search and more informative diagnostics.",
    [
      "Use a shared HTTPS Remote service across networks. Encrypted relay mode is available if direct connections fail.",
      "Optional file ranking has separate settings. Review which data is sent before enabling it.",
      "Desktop and browser tools recheck targets and avoid duplicating actions after timeouts.",
      "The improvement program follows your preferences. The website includes new demos and download pages."
    ]
  ],
  [
    "Android 0.2.0",
    "Transfer files from your phone and review the results.",
    [
      "Reconnect with your paired identity and preferred transport. Upload up to four files to an online computer, up to 16 MB each and 24 MB in total.",
      "Find a file by type or name. View tabular CSV and TSV, formatted Markdown and JSON or HTML source. Zoom Office and PDF previews and save originals.",
      "Upgrade from 0.1.8 without uninstalling. Update the desktop alongside your phone."
    ]
  ]
]
export function releaseHighlights(zh:boolean): Section[]{return zh?chinese:english}
