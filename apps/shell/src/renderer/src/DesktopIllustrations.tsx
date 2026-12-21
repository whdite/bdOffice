import type { CSSProperties } from 'react'
import {
  DocumentText20Regular,
  Table20Regular,
  SlideText20Regular,
  ClipboardTask20Regular,
  Clock20Regular,
  Notepad20Regular,
} from '@fluentui/react-icons'
import { DogIllustration } from './DogIllustration'
import { starterTasks } from './desktop-guide'

const formats: Record<string, [string, string]> = {
  docx: ['W', '#2664cc'],
  xlsx: ['X', '#1b7f4d'],
  pptx: ['P', '#cf4a24'],
  md: ['M', '#6f4cc3'],
  html: ['<>', '#08888f'],
  pdf: ['PDF', '#c93645'],
}
export function DocumentGlyph({ ext }: { ext: string }) {
  const [name, color] = formats[ext] ?? ['•', '#4d637b']
  return (
    <svg
      className="desk-file-icon"
      viewBox="0 0 44 46"
      width="44"
      height="46"
      aria-hidden="true"
      style={{ '--file-hue': color } as CSSProperties}
    >
      <path
        d="M10 7a5 5 0 0 1 5-5h15l11 11v25a5 5 0 0 1-5 5H15a5 5 0 0 1-5-5Z"
        fill="currentColor"
        fillOpacity=".13"
        stroke="currentColor"
        strokeOpacity=".35"
      />
      <path d="M29 2v7a5 5 0 0 0 5 5h7" fill="currentColor" opacity=".4" />
      <g stroke="currentColor" strokeWidth="2.3" strokeLinecap="round" opacity=".65">
        {ext === 'xlsx' ? (
          <path d="M22 19h13v15H22zm0 5h13m-13 5h13m-6-10v15" />
        ) : ext === 'pptx' ? (
          <>
            <path d="M26 22v7h7a7 7 0 1 1-7-7Z" fill="currentColor" stroke="none" />
            <path d="M28 19v7h7A7 7 0 0 0 28 19Z" stroke="none" fill="currentColor" />
          </>
        ) : ext === 'html' ? (
          <path d="m29 21 5 5-5 5" />
        ) : ext === 'md' ? (
          <path d="M31 19v14m-4-4 4 4 4-4" />
        ) : (
          <path d="M22 20h12m-12 6h12m-12 6h9" />
        )}
      </g>
      <rect x="1.5" y="15" width="23" height="23" rx="5" fill="currentColor" />
      <text
        x="13"
        y="30.9"
        fontSize={ext === 'pdf' ? 9 : 13}
        fontWeight="750"
        textAnchor="middle"
        fill="white"
        fontFamily="Segoe UI, sans-serif"
      >
        {name}
      </text>
    </svg>
  )
}

/** Local brand art framed with small paper outlines. Purely decorative. */
export function WelcomeArt({ hidden = false }: { hidden?: boolean }) {
  return (
    <div className={'desk-hero-art' + (hidden ? ' home-hero-dog-hidden' : '')} aria-hidden="true">
      <svg viewBox="0 0 300 164" fill="none">
        <path
          d="M10 129Q34 76 102 88T207 60t73-16"
          stroke="currentColor"
          strokeWidth="1.4"
          strokeDasharray="3 6"
          strokeLinecap="round"
        />
        <g stroke="currentColor" strokeWidth="1.7" strokeLinecap="round">
          <path d="M68 26v14m-7-7h14M256 100v16m-8-8h16M216 27v6m-3-3h6" />
          <circle cx="54" cy="120" r="4" />
          <circle cx="240" cy="51" r="3" />
        </g>
        <ellipse cx="156" cy="151" rx="68" ry="5" fill="currentColor" opacity=".09" />
      </svg>
      <DogIllustration scene="welcome" className="home-hero-dog" />
    </div>
  )
}
export function WorkspaceWelcome({
  zh,
  bot,
  title,
  description,
  insert,
  canInsert,
}: {
  zh: boolean
  bot: boolean
  title: string
  description: string
  insert: (text: string) => void
  canInsert: boolean
}) {
  const icons = bot
    ? [ClipboardTask20Regular, Clock20Regular, Notepad20Regular]
    : [DocumentText20Regular, SlideText20Regular, Table20Regular]
  return (
    <div className="workspace-chat-welcome desk-welcome" data-workspace={bot ? 'bot' : 'agent'}>
      <DogIllustration
        scene={bot ? 'memory' : 'welcome'}
        className="workspace-chat-welcome-mascot"
      />
      <div className="workspace-chat-welcome-title">
        {bot ? (zh ? '今天要跟进什么？' : 'What needs your attention?') : title}
      </div>
      <p>
        {bot
          ? zh
            ? '整理待办、安排提醒，或回顾今天的工作。'
            : 'Organize tasks, plan reminders or review your day.'
          : description}
      </p>
      {canInsert && (
        <div className="desk-starters" aria-label={zh ? '示例指令' : 'Starter prompts'}>
          {starterTasks(zh, bot).map(([label, prompt], index) => {
            const Icon = icons[index]!
            return (
              <button key={label} type="button" title={prompt} onClick={() => insert(prompt)}>
                <Icon aria-hidden="true" />
                {label}
              </button>
            )
          })}
        </div>
      )}
    </div>
  )
}
