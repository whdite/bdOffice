import type { ExplorerNoticeAction } from '../../shared/explorer'

const api = window.bigDogExplorerNotice!
const list = document.querySelector('main')!
const choices = new Map<string, number>()
api.subscribe((rows) => {
  const nodes = rows.map((row) => {
    const t = (zh: string, en: string) => (row.zh ? zh : en)
    const box = document.createElement('article')
    box.className = row.state
    const head = document.createElement('header')
    const brand = document.createElement('b')
    brand.textContent = t('大狗 Office', 'BigDogOffice')
    const label = {
      working: t('处理中', 'Working'),
      ready: t('已完成', 'Complete'),
      attention: t('需要确认', 'Attention'),
      error: t('未完成', 'Incomplete'),
    }
    head.append(brand, label[row.state])
    const button = (text: string, action: ExplorerNoticeAction) => {
      const el = document.createElement('button')
      el.textContent = text
      el.onclick = () => api.act(row.id, action, choices.get(row.id) ?? 0)
      return el
    }
    const close = button('×', 'close')
    close.setAttribute('aria-label', t('关闭通知', 'Dismiss'))
    head.append(close)
    const title = document.createElement('strong')
    title.textContent = title.title = row.title
    const desc = document.createElement('span')
    desc.textContent = desc.title = row.text
    box.append(head, title, desc)
    if (row.files.length === 1) {
      const name = document.createElement('span')
      name.textContent = name.title = row.files[0]
      name.className = 'single-file'
      choices.delete(row.id)
      box.append(name)
    } else if (row.files.length > 1) {
      const picker = document.createElement('select')
      picker.setAttribute('aria-label', t('输出文件', 'Output file'))
      row.files.forEach((name, i) => picker.add(new Option(name, String(i))))
      picker.selectedIndex = Math.min(choices.get(row.id) ?? 0, row.files.length - 1)
      picker.onchange = () => choices.set(row.id, picker.selectedIndex)
      box.append(picker)
    } else choices.delete(row.id)
    const foot = document.createElement('footer')
    if (row.files.length)
      foot.append(button(t('打开文件', 'Open'), 'open'), button(t('定位', 'Locate'), 'reveal'))
    if (row.session) foot.append(button(t('查看任务', 'View task'), 'session'))
    if (row.cancel) foot.append(button(t('取消任务', 'Cancel'), 'cancel'))
    box.append(foot)
    return box
  })
  for (const id of choices.keys()) if (!rows.some((row) => row.id === id)) choices.delete(id)
  list.replaceChildren(...nodes)
})
