import { useEffect, useState } from 'react'
import {
  ArrowRight16Regular,
  Dismiss16Regular,
  Clock16Regular,
  Document16Regular,
  Alert16Regular,
} from '@fluentui/react-icons'
import type { PetMaterial, PetSuggestion, PetPose } from '../../../shared/desktop-pet-api'

export const idleRoutine: ReadonlyArray<[PetPose, number]> = [
  ['idle', 11000],
  ['peek', 3100],
  ['idle', 13500],
  ['stretch', 2850],
  ['idle', 16000],
  ['scratch', 2450],
  ['idle', 14000],
  ['walk', 5200],
  ['idle', 14000],
  ['coffee', 4500],
  ['idle', 8000],
  ['lie', 14000],
  ['sleep', 42000],
  ['lie', 3800],
  ['stretch', 2850],
  ['idle', 20000],
  ['walk', 5200],
  ['lie', 9000],
  ['sleep', 65000],
]
export function useCompanionIdle(enabled: boolean, walking: boolean) {
  const [pose, setPose] = useState<PetPose>('idle')
  useEffect(() => {
    const motion = window.matchMedia('(prefers-reduced-motion: reduce)')
    let timer: number | undefined
    const start = () => {
      window.clearTimeout(timer)
      setPose('idle')
      if (!enabled) return
      if (motion.matches) {
        timer = window.setTimeout(() => setPose('sleep'), 75000)
        return
      }
      let index = 0
      const step = () => {
        const [planned, ms] = idleRoutine[index % idleRoutine.length]!
        let next = planned
        index++
        if (next === 'walk' && !walking) next = 'peek'
        setPose(next)
        timer = window.setTimeout(
          step,
          next === 'idle' ? Math.round(ms * (0.84 + Math.random() * 0.32)) : ms,
        )
      }
      step()
    }
    start()
    motion.addEventListener('change', start)
    return () => {
      window.clearTimeout(timer)
      motion.removeEventListener('change', start)
    }
  }, [enabled, walking])
  return enabled ? pose : 'idle'
}
export function suggestionLabel(hint: PetSuggestion, zh: boolean) {
  switch (hint.kind) {
    case 'document':
      return zh ? '文档还有未保存的修改' : 'Unsaved changes'
    case 'due':
      return zh ? '待办快到时间了' : 'Upcoming to-do'
    case 'followUp':
      return zh ? '有一项工作待跟进' : 'Follow-up available'
  }
}
export function Suggestion({
  hint,
  zh,
  disabled,
  accept,
  dismiss,
}: {
  hint: PetSuggestion
  zh: boolean
  disabled: boolean
  accept: () => void
  dismiss: () => void
}) {
  const Icon =
    hint.kind === 'due'
      ? Clock16Regular
      : hint.kind === 'document'
        ? Document16Regular
        : Alert16Regular
  const label =
    hint.kind === 'document'
      ? zh
        ? '准备检查'
        : 'Prepare review'
      : hint.kind === 'due'
        ? zh
          ? '查看待办'
          : 'To-dos'
        : zh
          ? '去核对'
          : 'Review'
  return (
    <div className="pet-suggestion">
      <Icon />
      <div>
        <strong>{suggestionLabel(hint, zh)}</strong>
        <span>
          {hint.dueAt
            ? new Date(hint.dueAt).toLocaleTimeString(zh ? 'zh-CN' : undefined, {
                hour: '2-digit',
                minute: '2-digit',
              }) + ' · '
            : ''}
          {hint.label}
        </span>
      </div>
      <button type="button" onClick={accept} disabled={disabled}>
        {label}
        <ArrowRight16Regular />
      </button>
      <button
        type="button"
        disabled={disabled}
        onClick={dismiss}
        aria-label={zh ? '暂不提醒' : 'Dismiss suggestion'}
      >
        <Dismiss16Regular />
      </button>
    </div>
  )
}
export function SourceCard({
  source,
  zh,
  disabled,
  remove,
  fill,
}: {
  source: PetMaterial
  zh: boolean
  disabled: boolean
  remove: () => void
  fill: (text: string) => void
}) {
  const actions =
    source.kind === 'document'
      ? [
          [
            '检查',
            '检查这份文档的错漏和未完成内容，列出需要我确认的事项，先不改动。',
            'Review',
            'Review the open document for omissions. Do not edit it.',
          ],
          [
            '提要',
            '整理文档的要点和待办。',
            'Summarize',
            'Summarize the document and action items.',
          ],
        ]
      : [
          [
            '提要',
            '概括所附内容的关键结论和待办。',
            'Summarize',
            'Summarize the attached material and action items.',
          ],
          [
            '润色',
            '润色所附内容，保留事实与数字，给出修改稿。',
            'Polish',
            'Polish the excerpt, keeping facts and figures. Return the draft.',
          ],
          [
            '翻译',
            '把所附内容翻译成中文，若原文为中文则翻译成英文。',
            'Translate',
            'Translate the excerpt into English.',
          ],
        ]
  return (
    <div className="pet-source">
      <div>
        <strong>{source.label}</strong>
        <span>{source.excerpt}</span>
        <button
          aria-label={zh ? '移除引用' : 'Remove reference'}
          type="button"
          onClick={remove}
          disabled={disabled}
        >
          <Dismiss16Regular />
        </button>
      </div>
      <div className="pet-source-actions">
        {actions.map((a) => (
          <button key={a[0]} type="button" disabled={disabled} onClick={() => fill(a[zh ? 1 : 3]!)}>
            {a[zh ? 0 : 2]}
          </button>
        ))}
      </div>
    </div>
  )
}
