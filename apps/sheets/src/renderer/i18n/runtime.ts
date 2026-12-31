import { createEditorI18n } from '@genoffice/i18n'
import { zh as appZh } from './app/zh'
import { zh as dialogsZh } from './dialogs/zh'
import { zh as aiZh } from './ai/zh'
import { en as appEn } from './app/en'
import { en as dialogsEn } from './dialogs/en'
import { en as aiEn } from './ai/en'

export const {
  translate,
  ensure: prepareLanguage,
  follow: followLanguage,
} = createEditorI18n(
  {
    zh: { ...appZh, ...dialogsZh, ...aiZh },
    en: { ...appEn, ...dialogsEn, ...aiEn },
  },
  async (lang) => {
    const name = lang === 'zh-TW' ? 'zhTW' : lang
    const [app, controls, ai] = await Promise.all([
      import(`./app/${lang}.ts`),
      import(`./dialogs/${lang}.ts`),
      import(`./ai/${lang}.ts`),
    ])
    if (!app[name] || !controls[name] || !ai[name]) throw Error('Incomplete language pack')
    return { ...app[name], ...controls[name], ...ai[name] }
  },
)
