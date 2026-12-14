import { isDeepStrictEqual } from 'node:util'
import {
  applyEdits,
  modify,
  parseTree,
  findNodeAtLocation,
  getNodeValue,
  type ParseError,
  type Node as JsonNode,
} from 'jsonc-parser/lib/esm/main.js'
import { parse as parseToml } from 'smol-toml'
import type { McpLaunch } from './mcp-launch'

export const SERVER = 'bigdogoffice'
const OLD_NAME = 'genoffice'
type Shape = 'mcp' | 'mcpServers' | 'mcp_servers'
type MapValue = Record<string, unknown>
const record = (value: unknown): value is MapValue =>
  typeof value === 'object' && value !== null && !Array.isArray(value)
const invalid = (): never => {
  throw new Error('MCP configuration requires a manual edit.')
}

// Some earlier BigDogOffice releases used a different server key. Recognize
// it only if it actually launches BigDogOffice. Never adopt the other product.
function legacyBigDog(entry: unknown) {
  if (!record(entry)) return false
  const line = Array.isArray(entry.command)
    ? entry.command
    : [entry.command, ...(Array.isArray(entry.args) ? entry.args : [])]
  return (
    line.length >= 2 &&
    line.at(-1) === 'mcp' &&
    line
      .slice(0, -1)
      .some((v) => typeof v === 'string' && /(^|[\\/])bigdogoffice(?:\.exe|\.cmd|\.cjs)?$/i.test(v))
  )
}

function uniqueKeys(node: JsonNode | undefined) {
  if (!node) return
  if (node.type !== 'object') invalid()
  const keys = node.children?.map((prop) => prop.children?.[0]?.value) ?? []
  if (new Set(keys).size !== keys.length) invalid()
}

function parse(body: string, key: Shape, comments: boolean) {
  if (!body.trim()) return { map: {} as MapValue, doc: {} as MapValue }
  let doc: MapValue
  if (key === 'mcp_servers') {
    try {
      doc = parseToml(body) as MapValue
    } catch {
      return invalid()
    }
  } else {
    const errors: ParseError[] = []
    const root = parseTree(body, errors, {
      disallowComments: !comments,
      allowTrailingComma: comments,
    })
    if (!root || errors.length || root.type !== 'object') return invalid()
    uniqueKeys(root)
    const mapNode = findNodeAtLocation(root, [key])
    uniqueKeys(mapNode)
    if (mapNode)
      for (const name of [SERVER, OLD_NAME]) {
        const entry = findNodeAtLocation(mapNode, [name])
        if (entry?.type === 'object') {
          uniqueKeys(entry)
          for (const env of ['env', 'environment']) {
            const vars = findNodeAtLocation(entry, [env])
            if (vars?.type === 'object') uniqueKeys(vars)
          }
        }
      }
    // Parse strict JSON with the native implementation. Rewriting below
    // touches only the requested subtree, never unrelated numbers or keys.
    doc = comments ? getNodeValue(root) : JSON.parse(body)
  }
  const map = doc[key]
  if (map === undefined) return { doc, map: {} as MapValue }
  if (!record(map)) return invalid()
  return { doc, map }
}

export function serverRecord(text: string, key: Shape, comments: boolean) {
  const bom = text.startsWith('\ufeff') ? '\ufeff' : ''
  const body = text.slice(bom.length)
  const { map, doc } = parse(body, key, comments)
  const name = map[SERVER] === undefined && legacyBigDog(map[OLD_NAME]) ? OLD_NAME : SERVER
  const entry = map[name]
  return { entry, name, body, bom, doc, map }
}

export function tomlTable(launch: McpLaunch, name: string = SERVER): string {
  const head = `[mcp_servers.${name}]\ncommand = ${JSON.stringify(launch.command)}\nargs = ${JSON.stringify(launch.args)}\n`
  const env = Object.entries(launch.env ?? {})
  if (!env.length) return head
  const body = env.map(([k, v]) => `${k} = ${JSON.stringify(v)}`).join('\n')
  return `${head}\n[mcp_servers.${name}.env]\n${body}\n`
}

function withoutTable(text: string, name: string) {
  // This edit handles only ordinary tables. Quoted, inline, multi-line or
  // dotted variants are checked AGAIN by the parser and semantic diff below.
  const header = new RegExp(
    `^\\s*\\[\\s*mcp_servers\\s*\\.\\s*(?:"${name}"|'${name}'|${name})\\s*(?:\\.[^\\]]*)?\\]`,
  )
  // Keep the exact terminator of each surviving line, including Windows CRLF.
  const lines = text.match(/[^\n]*\n|[^\n]+$/g) ?? []
  const keep: string[] = []
  let dropping = false
  for (const line of lines) {
    if (/^\s*\[/.test(line)) dropping = header.test(line)
    if (!dropping || /^\s*#/.test(line)) keep.push(line)
  }
  return keep.join('')
}

function jsonValue(value: unknown): unknown {
  return value === undefined ? undefined : JSON.parse(JSON.stringify(value))
}

export function sameEntry(value: unknown, expected: unknown): boolean {
  return isDeepStrictEqual(jsonValue(value), jsonValue(expected))
}

/** Return only edits that parse, contain the requested value, and preserve
 * everything outside the selected server. This also protects e.g. TOML
 * multi-line strings containing text that resembles an MCP table heading. */
export function editServer(
  text: string,
  key: Shape,
  comments: boolean,
  entry: MapValue | undefined,
) {
  const { body, bom, doc, map, name } = serverRecord(text, key, comments)
  const eol = body.includes('\r\n') ? '\r\n' : '\n'
  if (!entry && map[name] === undefined) return text
  let next: string
  if (key === 'mcp_servers') {
    next = map[name] === undefined ? body : withoutTable(body, name)
    if (entry) {
      if (next && !next.endsWith('\n')) next += eol
      if (next.trim() && !next.endsWith(eol + eol)) next += eol
      next += tomlTable(entry as unknown as McpLaunch, name).replaceAll('\n', eol)
    }
  } else {
    const before = body.trim() ? body : '{}'
    const tabs = /^\t+"/m.test(before)
    const edits = modify(before, [key, name], entry, {
      formattingOptions: { insertSpaces: !tabs, tabSize: /^ {4}"/m.test(before) ? 4 : 2, eol },
    })
    next = applyEdits(before, edits)
    if (!next.endsWith('\n')) next += eol
  }
  const updated = parse(next, key, comments)
  const expectedMap = { ...map }
  if (entry) expectedMap[name] = entry
  else delete expectedMap[name]
  // Strip object prototypes (jsonc-parser uses null-prototype maps), keep
  // dates, integers and every other server intact.
  if (!sameEntry(updated.doc, { ...doc, [key]: expectedMap })) return invalid()
  return bom + next
}
