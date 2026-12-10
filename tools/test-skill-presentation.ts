/**
 * Shared installed-skill presentation contract. Run with:
 *   node --import tsx tools/test-skill-presentation.ts
 *
 * No provider/model requests; uses a temporary installed skills directory.
 */
import assert from 'node:assert/strict'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { setUiLang } from '@genoffice/i18n'
import {
  skillDisplayDescription,
  skillDisplayTitle,
  type InstalledSkillEntry,
} from '@genoffice/agent-core'
import {
  installedSkillEntries,
  installRecommendedSkill,
  readSkillBody,
  recommendedSkills,
  usableSkills,
} from '../apps/shell/src/main/imported-skills'
import { installedSkillPresentation } from '../apps/shell/src/shared/found-skill'

const repo = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const recommendedDir = join(repo, 'skills/recommended')
const profile = mkdtempSync(join(tmpdir(), 'bigdog-skill-presentation-'))
assert(basename(profile).startsWith('bigdog-skill-presentation-'))
function byId(rows: readonly InstalledSkillEntry[], id: string) {
  const entry = rows.find((row) => row.name === id)
  assert(entry, 'Missing skill ID: ' + id)
  assert.equal('path' in entry, false)
  return entry
}

async function main() {
  setUiLang('zh')
  const installed = installRecommendedSkill('business-plan', recommendedDir, profile)
  const rawSkill = (await usableSkills(profile)).find((s) => s.name === installed.name)!
  const body = readSkillBody(installed.path)
  const catalog = (await recommendedSkills(recommendedDir, profile)).find(
    (s) => s.name === installed.name,
  )!
  assert.equal(catalog.matchesInstalled, true)
  const entry = byId(await installedSkillEntries(profile, recommendedDir), installed.name)
  const settings = installedSkillPresentation(rawSkill, catalog)
  assert.equal(entry.name, 'business-plan')
  assert.equal(entry.description, rawSkill.description)
  assert.equal(entry.relevant, rawSkill.relevance.relevant)
  assert.equal(skillDisplayTitle(entry), '商业计划书')
  assert.equal(skillDisplayTitle(entry), settings.title)
  assert.equal(skillDisplayDescription(entry), settings.description)
  assert.equal(readSkillBody(installed.path), body)
  console.log(
    'PASS: actual Chinese recommended title/description agree with Settings and preserve execution metadata.',
  )

  setUiLang('en')
  const english = byId(await installedSkillEntries(profile, recommendedDir), installed.name)
  assert.equal(english.name, entry.name)
  assert.equal(english.description, entry.description)
  assert.notEqual(skillDisplayTitle(english), skillDisplayTitle(entry))
  console.log('PASS: locale change refreshes display metadata without changing IDs or prompts.')

  setUiLang('zh')
  mkdirSync(join(profile, 'skills/custom-note'), { recursive: true })
  writeFileSync(
    join(profile, 'skills/custom-note/SKILL.md'),
    '---\nname: custom-note\ndescription: My own document instructions\n---\nWrite a note.\n',
  )
  writeFileSync(
    installed.path,
    readFileSync(installed.path, 'utf8') + '\nUser-customized instructions.\n',
  )
  const afterEdit = await installedSkillEntries(profile, recommendedDir)
  assert.equal(skillDisplayTitle(byId(afterEdit, 'business-plan')), 'business-plan')
  assert.equal(skillDisplayTitle(byId(afterEdit, 'custom-note')), 'custom-note')
  assert.equal(
    skillDisplayDescription(byId(afterEdit, 'custom-note')),
    'My own document instructions',
  )
  assert(readSkillBody(installed.path).includes('User-customized instructions.'))
  console.log(
    'PASS: third-party or user-edited skills retain their original names and instructions.',
  )
}

main()
  .finally(() => {
    if (
      resolve(dirname(profile)) === resolve(tmpdir()) &&
      basename(profile).startsWith('bigdog-skill-presentation-')
    )
      rmSync(profile, { recursive: true, force: true })
  })
  .catch((error) => {
    console.error(error)
    process.exitCode = 1
  })
