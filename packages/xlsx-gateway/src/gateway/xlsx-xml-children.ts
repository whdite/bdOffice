export interface ChildElement {
  readonly start: number
  readonly openSize: number
  /// qualified name as written
  readonly name: string
  /// the element's full markup
  readonly xml: string
  /// markup between the start and end tags; '' for a self-closing element
  readonly inner: string
}

/// Tags, comments, CDATA and processing instructions; the quote alternation
/// keeps '>' inside attribute values from ending a tag early.
const MARKUP =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/>!?]+)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g

/// Top-level child elements of an element's inner markup, matched by depth so
/// nested blocks (an AlternateContent inside a Choice) stay whole.
export function childElements(inner: string): ChildElement[] {
  const children: ChildElement[] = []
  let depth = 0
  let open: { name: string; start: number; innerStart: number } | null = null
  for (const match of inner.matchAll(MARKUP)) {
    const [markup, closing, name, selfClosing] = match
    if (name === undefined) continue
    const at = match.index
    if (closing) {
      depth -= 1
      if (depth === 0 && open !== null) {
        children.push({
          name: open.name,
          start: open.start,
          openSize: open.innerStart - open.start,
          xml: inner.slice(open.start, at + markup.length),
          inner: inner.slice(open.innerStart, at),
        })
        open = null
      }
      if (depth < 0) return children
      continue
    }
    if (selfClosing) {
      if (depth === 0)
        children.push({ name, start: at, openSize: markup.length, xml: markup, inner: '' })
      continue
    }
    if (depth === 0) open = { name, start: at, innerStart: at + markup.length }
    depth += 1
  }
  return children
}

export function localName(name: string): string {
  return name.slice(name.indexOf(':') + 1)
}
