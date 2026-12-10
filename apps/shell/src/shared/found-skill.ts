/**
 * The shape of a SKILL.md GenOffice found on this machine, shared by the main
 * process that reads the files and the renderer that lists them.
 *
 * It lives here rather than beside the reader (`main/imported-skills.ts`) so the
 * renderer never has to name a main-process module: the reader reaches for
 * `node:fs`, and a `import type` across that boundary is erased today but reads
 * like a bundling mistake tomorrow.
 */

import type { SkillRelevance } from '@genoffice/agent-core'

/** one SKILL.md we found, with everything the palette needs to show it */
export interface FoundSkill {
  /** the directory name, which is what `skills/<name>/` is keyed on */
  name: string
  description: string
  /** absolute path of the SKILL.md, read when the user picks it */
  path: string
  /** whether it talks about a format GenOffice opens, and on what */
  relevance: SkillRelevance
}

/** a skill GenOffice ships as a suggestion, with where the user stands on it */
export interface RecommendedSkill extends FoundSkill {
  /** Optional catalog display title. Installation is always keyed by name. */
  title?: string
  /** The installed instructions still match the bundled file and can use its catalog labels. */
  matchesInstalled?: boolean
  version: string
  /** the frontmatter's `category`; groups the Recommended list (office, finance, ...) */
  category: string
  /** missing: not installed; installed: same version in our folder; outdated: ours is older */
  state: 'missing' | 'installed' | 'outdated'
}

/** Do not give a user-edited or third-party skill a misleading built-in label. */
export function installedSkillPresentation(
  skill: Pick<FoundSkill, 'name' | 'description'>,
  catalog: RecommendedSkill | undefined,
): { title: string; description: string } {
  return {
    title: catalog?.matchesInstalled ? catalog.title || skill.name : skill.name,
    description: catalog?.matchesInstalled ? catalog.description : skill.description,
  }
}
