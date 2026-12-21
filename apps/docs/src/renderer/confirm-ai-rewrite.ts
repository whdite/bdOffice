import { t } from './i18n/locale'

const ACK = 'docs-ai-rewrite-ack'

/** One acknowledgement for the ribbon, menu and keyboard. A dismissed dialog
 * must neither start an AI request nor suppress the next prompt. */
export function confirmAiRewrite(accept: () => void): void {
  if (localStorage.getItem(ACK) === '1') return accept()
  if (document.querySelector('dialog.ai-rewrite-confirm')) return
  const dialog = document.createElement('dialog')
  dialog.className = 'ai-rewrite-confirm'
  dialog.setAttribute('aria-labelledby', 'ai-rewrite-message')
  const message = document.createElement('p')
  message.id = 'ai-rewrite-message'
  message.textContent = t('ribbonAiRewriteConfirm')
  const actions = document.createElement('div')
  const cancel = document.createElement('button')
  cancel.type = 'button'
  cancel.textContent = t('ribbonCancel')
  cancel.autofocus = true
  cancel.onclick = () => dialog.close()
  const confirm = document.createElement('button')
  confirm.type = 'button'
  confirm.textContent = t('ribbonOk')
  confirm.onclick = () => dialog.close('confirm')
  actions.append(cancel, confirm)
  dialog.append(message, actions)
  dialog.onclose = () => {
    dialog.remove()
    if (dialog.returnValue !== 'confirm') return
    localStorage.setItem(ACK, '1')
    accept()
  }
  document.body.append(dialog)
  dialog.showModal()
}
