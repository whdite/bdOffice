/// Entries of a styles.xml list section (fonts, fills, borders, cellXfs,
/// dxfs, numFmts) as a markup-compatibility-aware consumer counts them.
///
/// Hancom Cell wraps individual entries in mc:AlternateContent (ECMA-376
/// Part 3) and binds its extension prefix on mc:Choice only:
///   <dxfs count="12"><mc:AlternateContent xmlns:mc="…">
///     <mc:Choice xmlns:hs="…" Requires="hs"><dxf hs:applyExtension="1">…</dxf></mc:Choice>
///     <mc:Fallback><dxf>…</dxf></mc:Fallback></mc:AlternateContent>…
/// Such a block is one entry. Pulling both branches out as two entries
/// shifted every later id and left hs: unbound once the section was
/// rewritten. The resolution rule matches the sidecar's mc_children
/// (visuals.rs): mc:Fallback, else the first mc:Choice.

import { childElements, localName, type ChildElement } from './xlsx-xml-children'

function isAlternateContent(name: string): boolean {
  return localName(name) === 'AlternateContent'
}

/// The branch a core-only consumer reads: mc:Fallback, else the first
/// mc:Choice; null when the block offers neither.
function chosenBranch(alternateContentInner: string): ChildElement | null {
  const branches = childElements(alternateContentInner)
  return (
    branches.find((branch) => localName(branch.name) === 'Fallback') ??
    branches.find((branch) => localName(branch.name) === 'Choice') ??
    null
  )
}

/// The section's entries as written: each is a plain `<tag>` element or a
/// whole AlternateContent block, kept verbatim so a rewrite of the section
/// leaves them (and the namespace bindings inside them) byte for byte.
/// Other children are not entries and are dropped, as before.
export function styleEntrySlots(sectionInner: string, tag: string): string[] {
  return childElements(sectionInner)
    .filter((child) => child.name === tag || isAlternateContent(child.name))
    .map((child) => child.xml)
}

/// The `<tag>` elements a core-only consumer reads from a section, in index
/// order — what the sidecar reports and what ids in the workbook point at.
export function resolvedStyleEntries(sectionInner: string, tag: string): string[] {
  return childElements(sectionInner).flatMap((child) => {
    if (child.name === tag) return [child.xml]
    if (!isAlternateContent(child.name)) return []
    const branch = chosenBranch(child.inner)
    return branch === null ? [] : resolvedStyleEntries(branch.inner, tag)
  })
}

/// The element a slot stands for. An AlternateContent block must resolve to
/// exactly one `<tag>`, or every later id would mean something else to a
/// reader than to this editor — such a stylesheet is refused, not guessed at.
export function resolveStyleEntry(slot: string, tag: string): string {
  if (!slot.startsWith('<') || !isAlternateContent(/^<([^\s/>]+)/.exec(slot)?.[1] ?? '')) {
    return slot
  }
  const [block] = childElements(slot)
  const branch = block === undefined ? null : chosenBranch(block.inner)
  const entries = branch === null ? [] : resolvedStyleEntries(branch.inner, tag)
  if (entries.length !== 1) {
    throw new Error(
      `The workbook stylesheet wraps a ${tag} entry in a compatibility block it cannot read — ` +
        'style edits cannot be saved.',
    )
  }
  return entries[0]!
}
