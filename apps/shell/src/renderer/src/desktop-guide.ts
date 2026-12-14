export const OFFER_DESKTOP_ACTION = 'bigdog:guide-target'
export type GuideTarget = 'agent' | 'bot' | 'experiments' | 'skills' | 'integrations' | 'aiModel'
export interface GuideAction {
  target: GuideTarget
  prompt?: string
}
export function openGuideTarget(target: GuideTarget, prompt?: string) {
  window.dispatchEvent(
    new CustomEvent<GuideAction>(OFFER_DESKTOP_ACTION, { detail: { target, prompt } }),
  )
}

export function starterTasks(zh: boolean, bot: boolean) {
  if (bot)
    return zh
      ? ([
          ['整理待办', '把我今天需要跟进的事项按紧急程度分组，列出下一步。'],
          ['安排提醒', '帮我安排一个明天上午 9 点的提醒，跟进项目进度。'],
          ['写工作小结', '根据本工作区已完成的事项，整理一份简短的工作小结。'],
        ] as const)
      : ([
          ['Review tasks', 'Group my outstanding work by urgency and suggest my next steps.'],
          ['Set a reminder', 'Remind me tomorrow at 9 AM to check on the project.'],
          ['Daily recap', 'Use completed tasks in this workspace to draft a short daily recap.'],
        ] as const)
  return zh
    ? ([
        [
          '写一份报告',
          '帮我写一份项目周报，按本周进展、风险与下周计划分节，生成 Word 文档并检查排版。',
        ],
        [
          '制作演示',
          '制作一份 6 页的产品介绍 PPT，包含用户需求、核心功能、使用示例和下一步行动，完成后检查每页布局。',
        ],
        [
          '创建表格',
          '创建一份项目预算表，按人力、采购、差旅分类，包含预算、实际支出、差额和汇总公式。',
        ],
      ] as const)
    : ([
        [
          'Draft a report',
          'Create a Word project report with progress, risks and plans for next week. Check the layout.',
        ],
        [
          'Make slides',
          'Make a six-slide product introduction covering the need, features, a use case and next steps. Check every slide.',
        ],
        [
          'Build a budget',
          'Create a project budget sheet for staff, purchases and travel with planned costs, actuals, variance and totals.',
        ],
      ] as const)
}
