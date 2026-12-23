import katex from 'katex'
import 'katex/dist/katex.min.css'

// Math spans, tried at the same position as the markdown tokens below so that
// `*` and `_` inside a formula are never emphasis. A `\$` is a literal dollar.
// `$…$` follows the pandoc rule that keeps prices like `$5 and $10` text: the
// opening `$` is not followed by whitespace, the closing `$` is not preceded
// by whitespace and not followed by a word character; the opening `$` is not
// preceded by one either (a `\$` escape is its own token). That keeps shell
// variables like `$HOME/bin:$PATH` and `$a$b` text. Bodies are length-capped so a long run of unclosed openers
// cannot make the scan quadratic. A `\\` pair is its own token so that the
// backslash before a `$` is only an escape when it is not itself escaped.
export const MATH = [
  /\\\\/,
  /\\\$/,
  /\$\$.{1,2000}?\$\$/,
  /\\\[.{1,2000}?\\\]/,
  /\\\(.{1,2000}?\\\)/,
  /(?<!\w)\$(?![\s$])(?:\\.|[^$\\\n]){1,2000}?(?<!\s)\$(?!\w)/,
]
  .map((r) => r.source)
  .join('|')
/**
 * KaTeX markup for a formula, or null when KaTeX rejects it (caller keeps the
 * source). `maxSize` and `maxExpand` keep a reply from typesetting a box wider
 * than the bubble or expanding macros without end.
 */
export function typeset(tex: string, displayMode: boolean): string | null {
  try {
    return katex.renderToString(tex, {
      throwOnError: true,
      trust: false,
      displayMode,
      strict: 'ignore',
      maxSize: 20,
      maxExpand: 1000,
    })
  } catch {
    return null
  }
}
