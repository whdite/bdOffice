// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese: Section[] = [
  [
    "重要更新 · 手机协作、个人空间与大狗桌宠",
    "桌面端和安卓端同步升级到 1.3.5。在手机上接着做，回到电脑继续改。",
    [
      "在「设置 → 手机协作」生成二维码。同一局域网无需登录，跨网时在电脑登录大狗云个人账号，手机扫码后核对电脑名称。配对码 5 分钟内有效，仅限一次。",
      "在手机上继续原对话，补传资料、回答任务提问、核对待确认的文件改动，在「成果与文件」里预览或保存原件。可一次添加 4 份附件，单份最多 16 MB，合计最多 24 MB。",
      "远程处理任务需要电脑开机并运行大狗 Office。可随时在电脑上撤销授权。旧版安卓端请一起升级，避免无法识别新二维码。"
    ]
  ],
  [
    "个人空间，随时从浏览器取文件",
    "在电脑上编辑和提交，浏览器可预览、下载、管理项目。电脑关机后仍能取用已上传的版本。",
    [
      "从「最近」、文件夹或文档标签右键上传。也可以将文件或文件夹拖入个人空间，或按 Ctrl + V 粘贴后确认上传。支持多选和 AI 批量上传前检查。",
      "列表看版本与提交人，网格看文件类型，看板按同步状态分组。可搜索、收藏、添加标签。在变更日志中查看提交人、时间和来源，恢复旧内容会生成新版本。",
      "共享项目时可选择只读或本地编辑。有效邀请可在项目内反复复制或撤销，每条限 1 人在 24 小时内加入。协作者在本地修改后提交，浏览器暂不支持共同编辑。"
    ]
  ],
  [
    "桌宠助手，选中文本就能处理",
    "在「设置 → 实验功能」开启大狗桌宠。选中文字按 Ctrl + Alt + G，直接提要、润色或翻译。",
    [
      "第一次见面可给大狗起名、设置称呼，也可跳过，以后在「记忆与会话 → 我的助手」调整。",
      "点击「处理剪贴板」只读取一次纯文本。Windows 支持本地听写，确认转写后再发送。",
      "在桌面读短回复、清单和长回答摘要，点击「查看完整回复」回到原会话。可选择开启未保存文档、中断任务和待办提醒。"
    ]
  ],
  [
    "AI 大狗，对话、文件与工作记录",
    "切换侧栏保留草稿和选择。需要你确认的操作固定在输入框上方。",
    [
      "把文件拖入对话只添加引用，拖入文件夹可从原目录开始办公。文件树支持复制、剪切、粘贴和重命名，拖动文件移动位置时可处理重名。",
      "标题、表格与列表随回复逐步显示。点击状态查看处理过程，按需选择「允许本次」「允许本轮」或拒绝。",
      "在工作记录筛选未读任务，返回原对话继续处理，或直接打开这次生成的文件。"
    ]
  ],
  [
    "大狗 Bot，从收到资料到交付文件",
    "在实验功能中开启 Bot，把收到的消息或附件转成待办。",
    [
      "开启微信收件后可搜索消息和附件，选择「我来做」「一起做」或「交给 Bot」。微信收件只接收，不代发。",
      "附件晚到时可以补交原件继续原任务，子任务的问题可以直接在主聊天回答。",
      "排队、执行和保存分别记录。已核验成果可从待办或「最近交付」打开，缺少保存记录或文件被外部修改时会提示核对。"
    ]
  ],
  [
    "文档兼容与编辑修复",
    "改进 Word、Excel、PPT 与 WPS 的互开效果，优化 PDF 表格识别。",
    [
      "DOCX 统一字体、主题、兼容设置和表格宽度，改善中文标点、混排、行距与分页。修复连续标点、隐藏文字和修订边界附近删不掉内容的问题。",
      "修复部分 XLS、XLSB 公式及跨表引用，保留隐藏工作表并检查重算结果。CSV、TSV 转换默认保留日期文本、长编号和等号开头的内容。",
      "修复部分 PPTX 首次添加备注后无法打开的问题，加强备注母版、转场、动画与可编辑对象的导出检查。",
      "PDF 改善清单和无边框表格的列识别，减少合计行、签收区混入数据。无文本层页面可尝试本地 OCR，金额和编号请对照原图核对。",
      "在装有 WPS 及其自动化组件的 Windows 电脑上，右键已保存的文档标签可「导出 WPS 副本」，保留原件。含音视频的演示建议保留 PPTX。"
    ]
  ],
  [
    "主题、账号与稳定性",
    "首页与工作台适配七套配色和深浅模式，切换主题不改变文档颜色。",
    [
      "改进窄窗口下的控件布局。首页 GitHub 支持提示每 3 天最多显示一次，可勾选「不再显示」。",
      "注册、登录和找回密码使用独立邮件模板。修复重复点击登录标签清空密码、重发验证码返回上一步的问题。",
      "修复云服务尚未就绪时工作区文件列表和右键菜单可能无法显示的问题。"
    ]
  ]
]
const english: Section[] = [
  [
    "Major update · Phone collaboration, personal space and desktop companion",
    "Update both desktop and Android to 1.3.5. Pick up a conversation on your phone and keep editing on your computer.",
    [
      "In Settings → Phone collaboration, pair on the same LAN without signing in. For other networks, sign in to BigDog Cloud on the computer and confirm the computer name on your phone. Pairing codes are single-use and expire in five minutes.",
      "Continue chats, provide missing files, review changes and save original results. Attach up to four files, 16 MB each and 24 MB in total.",
      "Keep BigDog Office running on your computer for remote tasks. Revoke access from the desktop. Update older Android clients to read the new QR codes."
    ]
  ],
  [
    "Personal space, available in your browser",
    "Edit and submit locally. Preview and download uploaded files from a browser even when the original computer is offline.",
    [
      "Upload from Recent, folders or open document tabs. Drop files and folders or paste with Ctrl + V. Ask the assistant to check a batch for duplicates before submitting.",
      "Switch between list, grid and sync board. Search, tag and favorite files. Review contributors and submission times. Restoring a file creates a new version.",
      "Grant read-only or local editing access. Copy or revoke project invitations any time before redemption. Each accepts one person within 24 hours. Collaborators submit local edits. Browser editing is unavailable."
    ]
  ],
  [
    "Desktop companion for selected text",
    "Enable the companion under Experiments. Select text and press Ctrl + Alt + G to summarize, rewrite or translate.",
    [
      "Set names during setup or return later under Memory and sessions.",
      "Read clipboard text once on request. Windows supports local dictation with a transcript preview.",
      "Read short replies and summaries on the desktop or open the full conversation. Optional reminders cover unsaved files, interrupted tasks and upcoming to-dos."
    ]
  ],
  [
    "AI workspace, files and activity",
    "Keep drafts and selections when switching tabs. Pending approvals stay above the composer.",
    [
      "Drop a file to reference it or a folder to start a workspace. Copy, cut, paste and rename files in the tree and handle duplicate names when moving files.",
      "Read tables and lists as they arrive. Inspect steps, approve a single action or this turn, or decline.",
      "Filter unread tasks, return to the original conversation or open its results directly."
    ]
  ],
  [
    "BigDog Bot, from inbox to delivery",
    "Turn messages or attachments into tasks after enabling Bot in Experiments.",
    [
      "The optional WeChat inbox only receives messages. Search attachments, handle tasks yourself, collaborate or delegate.",
      "Resume when missing attachments arrive and answer subtask questions in the main conversation.",
      "Track queued work, execution and saving separately. Open verified results or review missing saves and external changes."
    ]
  ],
  [
    "Document compatibility and editing fixes",
    "Improved Office and WPS interoperability and PDF table recognition.",
    [
      "DOCX improves fonts, mixed scripts, spacing, table widths and pagination. Fixed deletion around consecutive punctuation, hidden text and tracked edits.",
      "Improved XLS and XLSB formulas, sheet references and recalculation checks. Preserve long IDs, dates as text and leading equals signs in CSV and TSV conversions.",
      "Fixed PPTX opening failures after adding speaker notes and improved export checks for transitions, animations and editable objects.",
      "Better PDF table detection separates totals and signatures. Try local OCR for scanned pages and double-check amounts and IDs.",
      "On Windows with WPS automation installed, right-click a saved document tab to export a WPS copy. Keep PPTX originals for presentations with audio or video."
    ]
  ],
  [
    "Themes, account access and stability",
    "Home and workspace now follow all seven palettes in light and dark modes without changing document colors.",
    [
      "Improved controls in narrow windows. GitHub reminders appear at most once every three days and can be disabled.",
      "Separate sign-up, sign-in and reset messages. Reopening the current tab preserves your password and resending codes keeps you on the same step.",
      "Workspace file lists and context menus remain available when cloud services are unavailable."
    ]
  ]
]
export function releaseHighlights(zh: boolean): Section[] {
  return zh ? chinese : english
}
