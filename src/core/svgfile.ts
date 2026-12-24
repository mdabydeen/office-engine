/**
 * An SVG file as the picture of a document: its size read from the root element (width / height in any unit, else
 * the viewBox), the root given the SVG namespace when the file leaves it out (an <img> of image/svg+xml shows
 * nothing without it). The drawing itself is kept as it is: an <img> runs no script and loads nothing external.
 */
import type { ImportImage } from './convert'
import { decodeEntities } from './html'
import { dict } from './dict'

const SVG_NS = 'http://www.w3.org/2000/svg'
const XLINK_NS = 'http://www.w3.org/1999/xlink'

/** past the comment or processing instruction at i; i when there is none, -1 when it does not end */
function skipMisc(text: string, i: number): number {
  const close = text.startsWith('<!--', i) ? '-->' : text.startsWith('<?', i) ? '?>' : ''
  if (!close) return i
  const e = text.indexOf(close, i + (close === '-->' ? 4 : 2))
  return e < 0 ? -1 : e + close.length
}

/** past the doctype at i: its quotes, comments and internal subset [ … ] may hold ">"; -1 when it does not end */
function skipDoctype(text: string, i: number): number {
  let q = ''
  let depth = 0
  for (i += 9; i < text.length; i++) {
    const c = text[i]
    if (q) {
      if (c === q) q = ''
      continue
    }
    const e = skipMisc(text, i)
    if (e < 0) return -1
    if (e > i) i = e - 1
    else if (c === '"' || c === "'") q = c
    else if (c === '[') depth++
    else if (c === ']') depth--
    else if (c === '>' && depth <= 0) return i + 1
  }
  return -1
}

/** where the root element starts: after a byte order mark, processing instructions, comments and a doctype (an SVG one unless told otherwise); -1 when one of them does not end */
function rootAt(text: string, doctype = /<!DOCTYPE\s+svg(?=[\s[>])/iy): number {
  const space = /[\s\uFEFF]*/y
  let i = 0
  for (;;) {
    space.lastIndex = i
    space.test(text)
    i = doctype.lastIndex = space.lastIndex
    const e = doctype.test(text) ? skipDoctype(text, i) : skipMisc(text, i)
    if (e < 0 || e === i) return e
    i = e
  }
}

/** the text is an SVG document: processing instructions, comments and a doctype may come before the root */
export const isSvg = (text: string): boolean => {
  const at = rootAt(text)
  return at >= 0 && /^<svg[\s/>]/i.test(text.slice(at, at + 5))
}

/** the root <svg …> tag: where its attributes are (quotes may hold ">"); the first <svg when something else comes before it */
function rootTag(text: string): { at: number; attrs: string } | null {
  const start = Math.max(rootAt(text, /<!DOCTYPE\s/iy), 0)
  const m = /<svg(?=[\s/>])/i.exec(text.slice(start))
  if (!m) return null
  const at = start + m.index + 4
  let q = ''
  let i = at
  for (; i < text.length; i++) {
    const c = text[i]
    if (q) {
      if (c === q) q = ''
    } else if (c === '"' || c === "'") q = c
    else if (c === '>') break
  }
  if (i >= text.length) return null
  return { at, attrs: text.slice(at, text[i - 1] === '/' ? i - 1 : i) }
}

/** an attribute's value (stroke-width is not width) */
function attr(attrs: string, name: string): string | undefined {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s"'>]+))`, 'i').exec(attrs)
  return m ? (m[1] ?? m[2] ?? m[3]) : undefined
}

/** CSS / SVG units in px (1/96 in); em and ex at the default 16 px font */
const UNIT: Record<string, number> = dict({ '': 1, px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, q: 96 / 101.6, em: 16, ex: 8 })

/** a positive length in px, or undefined (a percentage, 0, or not a length) */
function px(v: string | undefined): number | undefined {
  if (v === undefined) return
  const m = /^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\s*([a-z%]*)\s*$/i.exec(v)
  if (!m) return
  const k = UNIT[m[2].toLowerCase()]
  if (k === undefined) return
  const n = +m[1] * k
  return n > 0 && isFinite(n) ? n : undefined
}

/** the viewBox's width and height, when both are positive */
function viewBox(v: string | undefined): { w: number; h: number } | undefined {
  const n = (v ?? '').trim().split(/[\s,]+/).map(Number)
  return n.length === 4 && n.every(isFinite) && n[2] > 0 && n[3] > 0 ? { w: n[2], h: n[3] } : undefined
}

/**
 * The picture an SVG file is: its size in px (width / height; one of them with the viewBox's ratio; the viewBox;
 * else 300 × 150, a browser's default), its <title> as alt text, its root declaring the namespaces it uses. Throws
 * when the text has no <svg> element.
 */
export function svgImage(text: string): ImportImage {
  const root = rootTag(text)
  if (!root) throw new Error('no <svg> element')
  const vb = viewBox(attr(root.attrs, 'viewBox'))
  let w = px(attr(root.attrs, 'width'))
  let h = px(attr(root.attrs, 'height'))
  if (vb) {
    if (w && !h) h = (w * vb.h) / vb.w
    else if (h && !w) w = (h * vb.w) / vb.h
    else if (!w && !h) ({ w, h } = vb)
  }
  let ns = ''
  if (!/(?:^|\s)xmlns\s*=/.test(root.attrs)) ns += ` xmlns="${SVG_NS}"`
  if (/\bxlink:/.test(text) && !/(?:^|\s)xmlns:xlink\s*=/.test(root.attrs)) ns += ` xmlns:xlink="${XLINK_NS}"`
  const svg = ns ? text.slice(0, root.at) + ns + text.slice(root.at) : text
  const title = /<title\b[^>]*>([\s\S]*?)<\/title>/i.exec(text.slice(root.at))?.[1]
  const alt = title ? decodeEntities(title.replace(/<[^>]+>/g, '')).replace(/\s+/g, ' ').trim() : ''
  return { svg, w: w ?? 300, h: h ?? 150, alt: alt || 'SVG picture' }
}

/**
 * A URL to show a picture of a file in an <img>. An SVG gets a data: URL, never a blob: one: a blob: URL carries the
 * page's origin, so "Open image in new tab" (or dragging the image out) would run the SVG's script as the host
 * application; a data: document has an opaque origin and reaches nothing of it.
 */
export async function pictureUrl(blob: Blob): Promise<string> {
  if (!/^image\/svg/i.test(blob.type)) return URL.createObjectURL(blob)
  const bytes = new Uint8Array(await blob.arrayBuffer())
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return `data:image/svg+xml;base64,${btoa(bin)}`
}
