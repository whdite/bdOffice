import { createEditorI18n } from '@genoffice/i18n'
import { editorStrings } from './strings-editor'
import { tableStrings } from './strings-table'
import { zoteroStrings } from './strings-zotero'
import { zh as appZh } from './app/zh'
import { zh as ribbonZh } from './ribbon/zh'
import { zh as aiZh } from './ai/zh'
import { en as appEn } from './app/en'
import { en as ribbonEn } from './ribbon/en'
import { en as aiEn } from './ai/en'

export const {
  translate,
  ensure: prepareLanguage,
  follow: followLanguage,
} = createEditorI18n(
  {
    zh: {
      ...appZh,
      ...ribbonZh,
      ...tableStrings.zh,
      ...editorStrings.zh,
      ...aiZh,
      ...zoteroStrings.zh,
    },
    en: {
      ...appEn,
      ...ribbonEn,
      ...tableStrings.en,
      ...editorStrings.en,
      ...aiEn,
      ...zoteroStrings.en,
    },
  },
  async (lang) => {
    const name = lang === 'zh-TW' ? 'zhTW' : lang
    const [app, controls, ai] = await Promise.all([
      import(`./app/${lang}.ts`),
      import(`./ribbon/${lang}.ts`),
      import(`./ai/${lang}.ts`),
    ])
    if (!app[name] || !controls[name] || !ai[name]) throw Error('Incomplete language pack')
    return {
      ...app[name],
      ...controls[name],
      ...tableStrings[lang],
      ...editorStrings[lang],
      ...ai[name],
      ...zoteroStrings[lang],
    }
  },
)
