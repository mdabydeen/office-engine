/**
 * Two people change the same paragraphs at the same time: one's edit takes a paragraph away (joins it to the one before
 * it), the other's, sequenced after it, brings it back (joins the next one to it). The first one's undo then has the
 * paragraph as it was before their edit, and the document has it as the other left it. Whether the text of the first is
 * all accounted for in the second cannot be told by comparing them: the same characters may stand in both for another
 * reason. It is told from the ops: which characters of the paragraph the other's edit was made from.
 */
import { runsText, textDiff, type RRun } from '../react/edit/rich'
import type { Known } from '../react/docx/DocxEditor'
import type { DocxOp } from './docx'

/** `text` of which nothing is known to have been there for the edit */
const none = (text: string): Known => ({ text, had: Array<boolean>(text.length).fill(false) })

/**
 * `old` once its text is `text`: what was put in it the edit did not have, unless `put` says so. The texts do not say
 * where the change was when equal characters stand next to it (`ta` put before or after `ta`, the first or the second
 * `ta` taken out): a character that may be one the edit did not have counts as one. `over`: more was replaced than they
 * say, it may be any.
 */
function flow(old: Known, text: string, over = false, put = false): Known {
  if (over) return none(text)
  const d = textDiff(old.text, text)
  if (!d) return old
  const had = [...old.had.slice(0, d.at), ...Array<boolean>(d.ins).fill(put), ...old.had.slice(d.at + d.del)]
  // the change moved back one character at a time, while the texts are the same with it there (`textDiff` has it at the last)
  if (!d.ins || !d.del) {
    const [long, n] = d.ins ? [text, d.ins] : [old.text, d.del]
    for (let i = d.at - 1; i >= 0 && long[i] === long[i + n]; i--) {
      if (d.ins) {
        had[i + n] &&= old.had[i]
        had[i] &&= put
      } else had[i] &&= old.had[i + n]
    }
  }
  return { text, had }
}

/** consecutive entries of one paragraph (the parts a page break cuts) as one: its id and its text */
function lines(pids: (number | undefined)[], texts: string[]): { pid: number | undefined; text: string }[] {
  const out: { pid: number | undefined; text: string }[] = []
  pids.forEach((pid, i) => {
    const last = out[out.length - 1]
    if (last && last.pid === pid) last.text += '\n' + texts[i]
    else out.push({ pid, text: texts[i] })
  })
  return out
}

/**
 * Which of the text paragraph `pid` held when the changes of `prior` took it away `ops[i]`, a change of paragraphs that
 * brings it back, was made from: a character counts only when that is certain. Undefined: nothing is known; null: `prior`
 * did not take it away. `prior`: the changes the author had not seen, in the order they were sequenced. `ops`: the
 * author's batch as it was sent (not moved past `prior`), each op made after the ones before it. `prior` may lack some:
 * ops made while a batch of theirs was on its way, or offline, are moved past what came meanwhile before they are sent,
 * and say which paragraphs that concerns (`missed`).
 */
export function hadOf(ops: readonly DocxOp[], i: number, prior: readonly DocxOp[], pid: number): Known | null | undefined {
  const op = ops[i]
  if (op?.t !== 'paras') return undefined
  // the paragraphs whose text went into the op, by way of the author's edits before it too
  const from = new Set(op.before)
  // (typing in a paragraph the op has once is made in the op too, see `parasOverText`)
  const twice = new Set<number>()
  // (with the typing of `prior` in it, as that comes)
  const found = new Map<number, string>()
  const typed = new Set<number>()
  for (let k = i; k >= 0; k--) {
    const o = ops[k]
    if (o.t === 'text') typed.add(o.pid)
    if (o.t !== 'paras' || (k < i && !o.next.some((p) => from.has(p.pid!)))) continue
    for (const p of o.before) from.add(p)
    for (const p of o.before) if (!o.next.length || o.base?.length !== o.before.length || o.before.indexOf(p) !== o.before.lastIndexOf(p)) twice.add(p)
    if (o.base?.length === o.before.length) for (const { pid: p, text } of lines(o.before, o.base)) found.set(p!, text)
  }
  const missed = new Set(ops.flatMap((o) => (o.t === 'paras' && Array.isArray(o.missed) ? o.missed : [])))
  // a paragraph no change of paragraphs of `prior` was made in yet: the op has its text. Not when it says it found another
  // in it, one its author did not make in the ops before it (a client that does not tell what it missed)
  const first = (p: number, text: string): Known =>
    from.has(p) && !missed.has(p) && (found.get(p) === text || typed.has(p)) ? { text, had: Array<boolean>(text.length).fill(true) } : none(text)
  const now = new Map<number, Known>()
  const unsure = new Set<number>()
  // those a change of paragraphs wrote other text in: the op does not have it, typing after it is at another place there
  const moved = new Set<number>()
  let held: Known | null | undefined = null
  const gone = (p: number) => {
    if (p !== pid) return
    const k = now.get(p)
    const sure = from.has(p) && !missed.has(p) && !unsure.has(p) && (held === null || held?.had.every(Boolean))
    // (no change of its text: all of it, whatever it is)
    held = sure ? (k ?? none('')) : k && none(k.text)
  }
  for (const c of prior) {
    if (c.t === 'text') {
      const merged = from.has(c.pid) && !twice.has(c.pid)
      const k = now.get(c.pid)
      const ins = runsText(c.ins as RRun[])
      // (typing over the same characters: what is typed is in the op, as far as the change says it was)
      if (c.over || (!k && !merged && ins) || moved.has(c.pid)) unsure.add(c.pid)
      const f = found.get(c.pid)
      if (!k && f !== undefined) found.set(c.pid, f.slice(0, c.at) + ins + f.slice(c.at + c.del))
      if (k) now.set(c.pid, flow(k, k.text.slice(0, c.at) + ins + k.text.slice(c.at + c.del), false, merged))
    } else if (c.t === 'paras') {
      const { base } = c
      if (base?.length !== c.before.length) {
        // (an older version's: what it put where is not said)
        for (const p of c.next) unsure.add(p.pid!)
      } else {
        // the text of the paragraphs as one, what the change replaced of it, and who has what of it now
        const was = lines(c.before, base).map(({ pid: p, text }) => {
          const k = now.get(p!)
          const known = (Array.isArray(c.missed) && c.missed.includes(p!)) || (k && k.text !== text) ? none(text) : (k ?? first(p!, text))
          now.set(p!, known)
          return known
        })
        const next = lines(c.next.map((p) => p.pid), c.next.map((p) => runsText(p.runs as RRun[])))
        const joined = flow({ text: was.map((k) => k.text).join('\n'), had: was.flatMap((k, j) => (j ? [true, ...k.had] : k.had)) }, next.map((x) => x.text).join('\n'), !!c.over)
        // (a paragraph that was doubtful makes doubtful what it went into)
        const doubt = c.before.some((p) => unsure.has(p))
        let at = 0
        for (const { pid: p, text } of next) {
          if (now.get(p!)?.text !== text) moved.add(p!)
          now.set(p!, { text, had: joined.had.slice(at, at + text.length) })
          if (doubt) unsure.add(p!)
          at += text.length + 1
        }
      }
      for (const p of new Set(c.before)) if (!c.next.some((x) => x.pid === p)) gone(p)
    } else if (c.t === 'blocks') {
      const kept = new Set(c.next.map((b) => (b.t === 'p' ? b.pid : undefined)))
      const had = new Set(c.before.flatMap((k) => ('p' in k ? [k.p] : [])))
      // what it wrote in a paragraph it kept is not told from what was there; one it puts in is new
      for (const b of c.next) if (b.t === 'p' && b.pid !== undefined && (!had.has(b.pid) || (Array.isArray(c.set) && c.set.includes(b.pid)))) unsure.add(b.pid)
      for (const p of had) if (!kept.has(p)) gone(p)
    }
  }
  return held
}
