// Bundled release copy. The running desktop version comes from the application manifest.
type Section = [title: string, summary: string, changes: string[]]
const chinese: Section[] = [
  [
    "流式对话随窗口调整",
    "生成时先显示一行进度，点击可展开完整过程。",
    [
      "拖动窗口或收起历史侧栏时，回复、表格和输入框会随可用空间调整。窄窗口下操作按钮自动分行。",
      "短回复直接显示，长回复可展开全文。计划、工具调用和已处理的审批收进过程记录，需要你确认或回答的问题仍直接显示。"
    ]
  ],
  [
    "选择常用模型",
    "在「设置 → AI 模型」里分别管理 API 和已连接的 ChatGPT 账号。",
    [
      "可以关闭自动获取，手动刷新上游模型列表，按名称搜索和批量勾选。刷新不会自动启用新模型。",
      "聊天菜单按来源区分同名模型。思考强度优先使用当前模型公布的档位，已失效的偏好不会随请求发送。"
    ]
  ],
  [
    "核对任务成果",
    "对话、工作记录和文件交付状态使用同一份任务结果。",
    [
      "区分工具执行、内容变更和文件保存。缺少保存依据、输出截断或传输中断时，会保留已有进度并提示核对。",
      "已保存的单个文件可从对话直接打开。点击「查看详情」可检查保存记录、审阅 Word 修订或撤销支持回退的操作。"
    ]
  ]
]
const english: Section[] = [
  [
    "Responsive conversations",
    "Follow a live reply in one line, then expand the steps when needed.",
    [
      "Replies, tables and the composer resize with the window and history pane. Controls wrap in narrow spaces.",
      "Read short replies directly and expand long answers in place. Plans, tool calls and resolved approvals stay together. Questions and pending approvals remain visible."
    ]
  ],
  [
    "Choose your models",
    "Manage each API and connected ChatGPT account in AI Model settings.",
    [
      "Turn off automatic discovery, refresh a model list manually and select matching models in bulk. New models stay off until selected.",
      "The chat menu groups models by connection. Reasoning controls prefer the levels each model reports and omit unsupported preferences from requests."
    ]
  ],
  [
    "Check task results",
    "Chat, work records and file status use the same task outcome.",
    [
      "Tool execution, content changes and saved files have separate checks. Missing save receipts, output limits and interrupted transfers leave a visible record for review.",
      "Open a saved file directly from the conversation. Expand details to check the save record, review Word revisions or undo supported changes."
    ]
  ]
]
export function releaseHighlights(zh: boolean): Section[] {
  return zh ? chinese : english
}
