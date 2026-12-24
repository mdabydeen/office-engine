/**
 * Two people change the same paragraphs at the same time: one's edit takes a paragraph away (joins it to the one before
 * it), the other's, sequenced after it, brings it back (joins the next one to it). The first one's undo then has the
 * paragraph as it was before their edit, and the document has it as the other left it. Whether the text of the first is
 * all accounted for in the second cannot be told by comparing them: the same characters may stand in both for another
 * reason. It is told from the ops: which characters of the paragraph the other's edit was made from.
 */
import { runsText, textDiff, type RRun } from '../react/edit/rich'
import type { DocxOp } from './docx'

/** a paragraph's text (its page-break parts as lines), and which of its characters the edit was made from */
interface Known {
  text: string
  had: boolean[]
}

/** `old` once its text is `text`: what was put in it the edit did not have */
function flow(old: Known, text: string, had = false): Known {
  const d = textDiff(old.text, text)
  if (!d) return old
  return { text, had: [...old.had.slice(0, d.at), ...Array<boolean>(d.ins).fill(had), ...old.had.slice(d.at + d.del)] }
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
 * Whether `ops[i]`, a change of paragraphs that brings back paragraph `pid`, was made from all the text the paragraph
 * held when the changes of `prior` took it away: those its author had not seen, in the order they were sequenced. False
 * when that is not certain. `ops`: the author's batch, each op made after the ones before it. `prior` may lack changes
 * the author had not seen: ops made while a batch of theirs was on its way are moved past what came meanwhile before
 * they are sent, and say they were made after it (`late`: this batch may be one of those). So what the op says it found
 * in a paragraph counts too.
 */
export function hadAllOf(ops: readonly DocxOp[], i: number, prior: readonly DocxOp[], pid: number, late: boolean): boolean {
  const op = ops[i]
  if (op?.t !== 'paras') return false
  // the paragraphs whose text went into the op, by way of the author's edits before it too
  const from = new Set(op.before)
  // (typing in a paragraph the op has once is made in the op too, see `parasOverText`)
  const twice = new Set<number>()
  const found = new Map<number, string>()
  const cut = new Set<number>()
  for (let k = i; k >= 0; k--) {
    const o = ops[k]
    if (o.t === 'text' && o.del) cut.add(o.pid)
    if (o.t !== 'paras' || (k < i && !o.next.some((p) => from.has(p.pid!)))) continue
    for (const p of o.before) from.add(p)
    for (const p of o.before) if (!o.next.length || o.base?.length !== o.before.length || o.before.indexOf(p) !== o.before.lastIndexOf(p)) twice.add(p)
    if (o.base?.length === o.before.length) for (const { pid: p, text } of lines(o.before, o.base)) found.set(p!, text)
  }
  // a paragraph no change of `prior` was made in yet: the op has its text, unless it says it found less in it (without what
  // its author deleted themselves in the ops before it, which cannot be told from that)
  const first = (p: number, text: string): Known => {
    const all = (had: boolean) => ({ text, had: Array<boolean>(text.length).fill(had) })
    const f = found.get(p)
    if (!from.has(p) || f === undefined) return all(false)
    return f === text || (cut.has(p) && !late) ? all(true) : flow({ text: f, had: Array<boolean>(f.length).fill(true) }, text)
  }
  const now = new Map<number, Known>()
  const unsure = new Set<number>()
  let went = false
  let all = true
  const gone = (p: number) => {
    if (p !== pid) return
    went = true
    const k = now.get(p)
    all &&= from.has(p) && !unsure.has(p) && (k ? k.had.every(Boolean) : !late)
  }
  for (const c of prior) {
    if (c.t === 'text') {
      const merged = from.has(c.pid) && !twice.has(c.pid)
      const k = now.get(c.pid)
      if (k) now.set(c.pid, { text: k.text.slice(0, c.at) + runsText(c.ins as RRun[]) + k.text.slice(c.at + c.del), had: [...k.had.slice(0, c.at), ...Array<boolean>(runsText(c.ins as RRun[]).length).fill(merged), ...k.had.slice(c.at + c.del)] })
      else if (!merged && c.ins.length) unsure.add(c.pid)
    } else if (c.t === 'paras') {
      const { base } = c
      if (base?.length !== c.before.length) {
        // (an older version's: what it put where is not said)
        for (const p of c.next) unsure.add(p.pid!)
      } else {
        // the text of the paragraphs as one, what the change replaced of it, and who has what of it now
        const was = lines(c.before, base).map(({ pid: p, text }) => {
          const k = now.get(p!)
          const known = k ? flow(k, text) : first(p!, text)
          now.set(p!, known)
          return known
        })
        const next = lines(c.next.map((p) => p.pid), c.next.map((p) => runsText(p.runs as RRun[])))
        const joined = flow({ text: was.map((k) => k.text).join('\n'), had: was.flatMap((k, j) => (j ? [true, ...k.had] : k.had)) }, next.map((x) => x.text).join('\n'))
        // (a paragraph that was doubtful makes doubtful what it went into)
        const doubt = c.before.some((p) => unsure.has(p))
        let at = 0
        for (const { pid: p, text } of next) {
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
  return went && all
}
