/** Installed skill metadata across the shell, editors and composer.
 * name remains the stable execution/storage ID; title and displayDescription
 * are optional localized labels. description is the original instruction
 * metadata and must not be changed for the model.
 */
export interface InstalledSkillEntry {
  name: string
  description: string
  relevant: boolean
  title?: string
  displayDescription?: string
}
export type SkillPresentationEntry = Pick<
  InstalledSkillEntry,
  'name' | 'description' | 'title' | 'displayDescription'
>
export function skillDisplayTitle(skill: SkillPresentationEntry): string {
  return skill.title?.trim() || skill.name
}
export function skillDisplayDescription(skill: SkillPresentationEntry): string {
  return skill.displayDescription?.trim() || skill.description
}
