import { useState } from 'react'
import { Checkmark16Filled, Person16Regular, Sparkle16Filled } from '@fluentui/react-icons'
import {
  DEFAULT_ASSISTANT_NAME,
  MAX_NAME_LENGTH,
  validName,
  type AssistantProfile,
} from '../../../shared/assistant-memory'
import { useAssistantProfile } from './useAssistantProfile'
import { PetSettings } from './PetSettings'
import './assistant-preferences.css'

function Names({
  profile,
  zh,
  saved,
  onSaved,
}: {
  profile: AssistantProfile
  zh: boolean
  saved: boolean
  onSaved: (id: string) => void
}) {
  const [assistant, setAssistant] = useState(profile.assistantName)
  const [user, setUser] = useState(profile.userName)
  const [pending, setPending] = useState(false)
  const [failed, setFailed] = useState(false)
  const t = (cn: string, en: string) => (zh ? cn : en)
  const assistantName = assistant.trim() || DEFAULT_ASSISTANT_NAME
  const userName = user.trim()
  const valid = validName(assistant.trim()) && validName(userName)
  const changed = assistantName !== profile.assistantName || userName !== profile.userName
  const submit = async () => {
    if (!valid || pending || !changed) return
    setPending(true)
    setFailed(false)
    try {
      const profileAfter = await window.desktopPetSettings!.saveProfile({
        assistantName,
        userName,
        revision: profile.revision,
      })
      onSaved(profileAfter.revision)
    } catch {
      setFailed(true)
    } finally {
      setPending(false)
    }
  }
  return (
    <form
      className="assistant-names"
      onSubmit={(e) => {
        e.preventDefault()
        void submit()
      }}
    >
      <h3>{t('我们的称呼', 'How we address each other')}</h3>
      <p>
        {t(
          '称呼保存在本机，对话时会随指令发送给当前模型。',
          'Names are stored locally and included in requests to the selected model.',
        )}
      </p>
      <div className="assistant-names-fields">
        <label>
          <span>
            <Sparkle16Filled />
            {t('助手的名字', 'Assistant name')}
          </span>
          <input
            maxLength={MAX_NAME_LENGTH}
            value={assistant}
            disabled={pending}
            placeholder={DEFAULT_ASSISTANT_NAME}
            onChange={(e) => setAssistant(e.currentTarget.value)}
          />
        </label>
        <label>
          <span>
            <Person16Regular />
            {t('如何称呼您', 'Your preferred name')}
          </span>
          <input
            maxLength={MAX_NAME_LENGTH}
            value={user}
            disabled={pending}
            placeholder={t('可留空', 'Optional')}
            onChange={(e) => setUser(e.currentTarget.value)}
          />
        </label>
      </div>
      <div className="assistant-names-actions">
        <span role="status">
          {!valid ? (
            t('请使用简短的称呼，去掉特殊符号。', 'Use a short name without special symbols.')
          ) : failed ? (
            t('保存失败，请重试。', 'Save failed. Try again.')
          ) : saved && !changed ? (
            <>
              <Checkmark16Filled />
              {t('已记住，下次回复生效。', 'Saved for future replies.')}
            </>
          ) : null}
        </span>
        <button
          type="button"
          disabled={pending}
          onClick={() => {
            setAssistant(DEFAULT_ASSISTANT_NAME)
            setUser('')
          }}
        >
          {t('恢复默认', 'Reset')}
        </button>
        <button type="submit" className="managed-primary" disabled={!valid || !changed || pending}>
          {t('保存称呼', 'Save names')}
        </button>
      </div>
    </form>
  )
}

export function AssistantPreferences({ zh }: { zh: boolean }) {
  const profile = useAssistantProfile()
  const [saved, setSaved] = useState('')
  return (
    <div
      className="assistant-preferences"
      role="tabpanel"
      aria-label={zh ? '我的助手' : 'My assistant'}
    >
      <div>
        {profile ? (
          <Names
            key={profile.revision}
            zh={zh}
            profile={profile}
            saved={saved === profile.revision}
            onSaved={setSaved}
          />
        ) : profile === null ? (
          <p role="alert">{zh ? '无法读取称呼设置。' : 'Could not read names.'}</p>
        ) : null}
        <PetSettings zh={zh} />
      </div>
    </div>
  )
}
