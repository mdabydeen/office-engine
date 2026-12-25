/**
 * Undo and redo of steps that write a paragraph in parts (a table pasted into it, a deletion across that table), with
 * and without the worker's answer in between: it converts the paragraphs again, and the history must know them after.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

const open: { destroy(): void }[] = []
afterEach(() => open.splice(0).forEach((x) => x.destroy()))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  open.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  // (no page to select on: the selection is the one last set)
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
type Doc = Awaited<ReturnType<typeof load>>

const settle = async (ed: DocxEditor) => {
  while (ed.busy) await Bun.sleep(0)
}
const text = (b: Block): string => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(text).join('/')).join('|')).join(';')}]` : '§')
const order = (x: { st: DocState }) => x.st.blocks.map(text)
/** what a reader sees of each paragraph besides its text */
const looks = (x: { st: DocState }) => x.st.blocks.map((b) => (b.t === 'p' ? `${b.sid ?? ''}/${b.marker?.text ?? ''}` : b.t))

const at = (bi: number, o: number, bj = bi, p = o): Sel => ({ a: { pa: String(bi), o }, f: { pa: String(bj), o: p } })
const inCell = (bi: number): Sel => ({ a: { pa: `${bi}.0.0.0`, o: 0 }, f: { pa: `${bi}.0.0.0`, o: 0 } })
type Pasted = { runs: Inline[]; list?: 'bullet' }
const line = (t: string): Pasted => ({ runs: [{ t: 'text', text: t, s: {} } as Inline] })
/** (the paste of a page's table or lines, past the clipboard) */
const paster = (ed: DocxEditor) => ed as unknown as { pasteTable(s: Sel, rows: { paras: Pasted[]; colSpan: number; rowSpan: number }[][]): Sel | null; pasteParas(s: Sel, p: Pasted[]): void }
const pasteTable = (ed: DocxEditor, s: Sel, t: string) => paster(ed).pasteTable(s, [[{ paras: [line(t)], colSpan: 1, rowSpan: 1 }]])

/** the file saved twice (the same bytes), and what it holds opened again */
async function saved(x: Doc) {
  await settle(x.ed)
  const xml = async (b: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(b))).bytes('word/document.xml'))
  const one = await x.client.call('save')
  expect(await xml(await x.client.call('save'))).toBe(await xml(one))
  return order(await load(one))
}

for (const wait of [true, false]) {
  describe(wait ? 'the worker answers after each step' : 'the steps follow each other at once', () => {
    const next = async (x: Doc) => {
      if (wait) await settle(x.ed)
    }
    const repeat = async (x: Doc, what: 'undo' | 'redo', n: number) => {
      for (let i = 0; i < n; i++) {
        x.ed[what]()
        await next(x)
      }
    }

    test('a table pasted into a paragraph, and a deletion across it', async () => {
      const x = await load(await bareDocx(para('One') + para('Two') + para('End')))
      pasteTable(x.ed, at(1, 1), 't')
      await next(x)
      expect(order(x)).toEqual(['One', 'T', '[t]', 'wo', 'End'])
      opDelete(x.ed, at(0, 1, 3, 1))
      await next(x)
      for (let round = 0; round < 6; round++) {
        await repeat(x, 'undo', 2)
        expect(order(x)).toEqual(['One', 'Two', 'End'])
        if (round % 3 === 1) expect(await saved(x)).toEqual(['One', 'Two', 'End'])
        await repeat(x, 'redo', 2)
        expect(order(x)).toEqual(['Oo', 'End'])
        if (round % 3 === 1) expect(await saved(x)).toEqual(['Oo', 'End'])
      }
    })

    test('several tables pasted into one paragraph', async () => {
      const x = await load(await bareDocx(para('One') + para('abcdef') + para('End')))
      const steps = [order(x)]
      const did = async () => {
        await next(x)
        steps.push(order(x))
      }
      pasteTable(x.ed, at(1, 4), '1')
      await did()
      pasteTable(x.ed, at(1, 2), '2')
      await did()
      pasteTable(x.ed, at(1, 1), '3')
      await did()
      opDelete(x.ed, at(0, 1, 5, 1))
      await did()
      expect(steps.at(-1)).toEqual(['Od', '[1]', 'ef', 'End'])
      for (let round = 0; round < 4; round++) {
        for (let i = steps.length - 2; i >= 0; i--) {
          await repeat(x, 'undo', 1)
          expect(order(x)).toEqual(steps[i])
        }
        for (let i = 1; i < steps.length; i++) {
          await repeat(x, 'redo', 1)
          expect(order(x)).toEqual(steps[i])
        }
      }
      await repeat(x, 'undo', 4)
      expect(await saved(x)).toEqual(['One', 'abcdef', 'End'])
    })

    test('a table put after the second part of a paragraph a page break cuts', async () => {
      const cut = '<w:p><w:r><w:t>ab</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>cd</w:t></w:r></w:p>'
      const x = await load(await bareDocx(para('One') + cut + para('End')))
      expect(order(x)).toEqual(['One', 'ab', 'cd', 'End'])
      x.ed.input.lastSel = at(1, 0, 2, 2)
      x.ed.format({ b: true }, { b: true })
      await next(x)
      x.ed.input.lastSel = at(2, 0)
      x.ed.insertTable(1, 1)
      await next(x)
      for (let round = 0; round < 3; round++) {
        expect(order(x)).toEqual(['One', 'ab', 'cd', '[]', 'End'])
        await repeat(x, 'undo', 2)
        expect(order(x)).toEqual(['One', 'ab', 'cd', 'End'])
        await repeat(x, 'redo', 2)
      }
      expect(await saved(x)).toEqual(['One', 'ab', 'cd', '[]', 'End'])
    })
  })
}

// ---------------------------------------------------------------- random steps

const random = (a: number) => () => {
  a = (a + 0x6d2b79f5) | 0
  let t = Math.imul(a ^ (a >>> 15), 1 | a)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

function step({ st, ed }: Doc, rnd: () => number, i: number) {
  const n = (k: number) => Math.floor(rnd() * k)
  // (letters typed one after the other are one undo step for a while: how long is not left to the clock)
  const last = (ed as unknown as { history: { t: number }[] }).history.at(-1)
  if (last && rnd() < 0.6) last.t = 0
  const paras = st.blocks.flatMap((b, k) => (b.t === 'p' ? [k] : []))
  const tables = st.blocks.flatMap((b, k) => (b.t === 'tbl' ? [k] : []))
  const len = (k: number) => plen((st.blocks[k] as Paragraph).runs as RRun[])
  const p = paras[n(paras.length)]
  const o = n(len(p) + 1)
  const r = rnd()
  if (r < 0.2) pasteTable(ed, at(p, o), `t${i}`)
  else if (r < 0.36) {
    const q = paras[Math.min(paras.length - 1, paras.indexOf(p) + 1 + n(3))]
    if (q !== p) opDelete(ed, at(p, o, q, n(len(q) + 1)))
  } else if (r < 0.44) opInsert(ed, at(p, o), 'x')
  else if (r < 0.49) opEnter(ed, at(p, o))
  else if (r < 0.54) paster(ed).pasteParas(at(p, o), [line('m'), { ...line('n'), ...(rnd() < 0.4 ? { list: 'bullet' as const } : {}) }])
  else if (r < 0.57) ed.setPara(rnd() < 0.6 ? { list: 'number' } : { style: 'H' }, {}, at(p, o))
  else if (r < 0.65 && tables.length) {
    ed.input.lastSel = inCell(tables[n(tables.length)])
    ed.tableOp(rnd() < 0.6 ? 'delTable' : 'rowBelow')
  } else if (r < 0.67 && tables.length) opInsert(ed, inCell(tables[n(tables.length)]), 'z')
  else for (let k = 1 + n(4), undo = r < 0.86; k > 0; k--) undo ? ed.undo() : ed.redo()
}

test('the same steps give the same document whether the worker answered in between or not', async () => {
  const H = '<w:style w:type="paragraph" w:styleId="H"><w:name w:val="heading 1"/><w:rPr><w:b/></w:rPr></w:style>'
  const src = await bareDocx(para('One') + para('Two', '<w:pStyle w:val="H"/>') + para('Three') + para('End'), { styles: H })
  for (let seed = 1; seed <= 60; seed++) {
    const run = async (wait: boolean) => {
      const x = await load(src)
      const rnd = random(seed)
      const start = [order(x), looks(x)]
      const seen: string[] = []
      const did = async () => {
        if (wait) await settle(x.ed)
        seen.push(order(x).join(' '))
      }
      for (let i = 0; i < 16; i++) {
        step(x, rnd, i)
        await did()
      }
      const file = await saved(x)
      expect(file).toEqual(order(x))
      for (let round = 0; round < 2; round++) {
        while (x.ed.canUndo) {
          x.ed.undo()
          await did()
        }
        await settle(x.ed)
        expect([seed, order(x), looks(x)]).toEqual([seed, ...start])
        if (!round) expect(await saved(x)).toEqual(start[0])
        while (x.ed.canRedo) {
          x.ed.redo()
          await did()
        }
      }
      await settle(x.ed)
      open.splice(0).forEach((c) => c.destroy())
      return { seen, looks: looks(x), file }
    }
    expect([seed, await run(true)]).toEqual([seed, await run(false)])
  }
}, 60000)

// ---------------------------------------------------------------- with a collaborator

describe('with a collaborator', () => {
  const join = async (hub: CollabHub, name: string, src: Blob) => {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
  }
  type Peer = Awaited<ReturnType<typeof join>>
  const idle = async (xs: Peer[]) => {
    for (let i = 0; i < 400; i++) {
      await Bun.sleep(4)
      await Promise.all(xs.map((x) => x.collab.session.idle()))
      if (xs.every((x) => x.collab.pending === 0 && x.collab.status === 'live' && !x.ed.busy) && new Set(xs.map((x) => x.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const same = async (a: Peer, b: Peer) => {
    await idle([a, b])
    expect(order(b)).toEqual(order(a))
    expect(await saved(a)).toEqual(order(a))
    expect(await saved(b)).toEqual(order(a))
    expect(await b.client.direct('collab.digest')).toBe((await a.client.direct('collab.digest'))!)
  }
  const pair = async () => {
    const src = await bareDocx(para('One') + para('Two') + para('End') + table([['c']]) + para('Last'))
    const hub = new CollabHub()
    const xs = [await join(hub, 'A', src), await join(hub, 'B', src)] as const
    await idle([...xs])
    return xs
  }

  test('both have the paragraph whole again', async () => {
    const [a, b] = await pair()
    const all = [a, b]
    pasteTable(a.ed, at(1, 1), 't')
    await idle(all)
    opDelete(a.ed, at(0, 1, 3, 1))
    await idle(all)
    for (const [k, t] of [['undo', ['One', 'Two']], ['redo', ['Oo']], ['undo', ['One', 'Two']]] as const) {
      for (let i = 0; i < 2; i++) {
        a.ed[k]()
        await idle(all)
      }
      expect(order(a)).toEqual([...t, 'End', '[c]', 'Last'])
      await same(a, b)
    }
  })

  test('what the collaborator typed in the first half stays', async () => {
    const [a, b] = await pair()
    const all = [a, b]
    pasteTable(a.ed, at(1, 1), 't')
    await idle(all)
    for (const k of ['undo', 'redo'] as const) {
      a.ed[k]()
      await idle(all)
    }
    opInsert(b.ed, at(1, 1), 'YOU')
    await idle(all)
    opDelete(a.ed, at(0, 1, 3, 1))
    await idle(all)
    expect(order(a)[0]).toBe('Oo')
    for (const k of ['undo', 'redo', 'undo', 'undo'] as const) {
      a.ed[k]()
      await idle(all)
    }
    expect(order(a)[1]).toBe('TYOU')
    await same(a, b)
    // (the other half is gone with the undo of the paste, and back with its redo)
    a.ed.redo()
    expect(order(a)).toEqual(['One', 'TYOU', '[t]', 'wo', 'End', '[c]', 'Last'])
    await same(a, b)
  })
})
