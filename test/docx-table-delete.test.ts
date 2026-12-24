/**
 * Rows and columns taken out of a table with merged cells (#133): the grid that is left, the text, the caret, the saved
 * file, and a collaborator's copy.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { startCollab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { deleteCol, deleteRow, gridOf, mergeCells, newTable, rectOf } from '../src/react/docx/tables'
import { runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Open = Awaited<ReturnType<typeof load>>

const letters = (rows: number, cols: number) => Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => String.fromCharCode(97 + r * cols + c)))
const fileOf = (cells: string[][], opts?: Parameters<typeof table>[1]) => bareDocx(para('top') + table(cells, opts) + para('end'))
const tableOf = (st: DocState) => st.blocks.find((b): b is Table => b.t === 'tbl')!
const textOf = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : '?')).join('')

/** what stands at each place of the grid: the text of the cell there. Throws where cells overlap or pass the last row; '.' is a hole */
function grid(t: Table): string[] {
  const n = t.cols.length
  const at: string[][] = t.rows.map(() => new Array<string>(n).fill('.'))
  t.rows.forEach((row, ri) => {
    let g = 0
    for (const c of row.cells) {
      while (at[ri][g] !== undefined && at[ri][g] !== '.') g++
      if (ri + c.rowSpan > t.rows.length) throw new Error(`a cell passes the last row: ${textOf(c.blocks)}`)
      for (let r = ri; r < ri + c.rowSpan; r++)
        for (let k = g; k < g + c.colSpan; k++) {
          if (at[r][k] !== '.') throw new Error(`no free place for ${textOf(c.blocks)} at ${r},${k}`)
          at[r][k] = textOf(c.blocks)
        }
      g += c.colSpan
    }
  })
  return at.map((r) => r.join(' '))
}

/** the same edits on the grid alone (no cell's text is another's): what the table must look like after them */
const without = {
  col: (m: string[], g: number) => m.map((r) => r.split(' ').filter((_, k) => k !== g).join(' ')).filter((r, i, all) => {
    // (a row stays when a cell starts in it)
    return i === 0 || r.split(' ').some((x, k) => all[i - 1].split(' ')[k] !== x)
  }),
  row: (m: string[], ri: number) => m.filter((_, i) => i !== ri),
}

const pos = (g: ReturnType<typeof gridOf>['cells'], text: string) => g.find((c) => textOf(c.cell.blocks) === text)!

/** the caret in the cell holding `text`, or the selection from it to the cell holding `to` */
function select(x: Open, text: string, to = text) {
  const cells = gridOf(tableOf(x.st)).cells
  const [a, f] = [pos(cells, text), pos(cells, to)]
  const bi = x.st.blocks.indexOf(tableOf(x.st))
  x.ed.input.lastSel = { a: { pa: `${bi}.${a.ri}.${a.ci}.0`, o: 0 }, f: { pa: `${bi}.${f.ri}.${f.ci}.0`, o: 0 } }
}

/** the text of the cell the last edit put the caret in (undefined: no such cell) */
function caret(x: Open) {
  const [bi, ri, ci] = x.ed.pendingSel!.f.pa.split('.').map(Number)
  x.ed.input.lastSel = x.ed.pendingSel
  const c = (x.st.blocks[bi] as Table).rows[ri]?.cells[ci]
  return c && textOf(c.blocks)
}

async function idle(x: Open) {
  for (let i = 0; x.ed.busy && i < 1000; i++) await Bun.sleep(1)
  expect(x.ed.busy).toBe(false)
}

/** the table of the file as saved now */
async function saved(x: Open) {
  await idle(x)
  return tableOf((await load(await x.client.call('save'))).st)
}

describe('deleting a row after a merge down and a deleted column (#133)', () => {
  test('the steps of the issue: the row goes, the merged cell with it; undo, redo, saved twice', async () => {
    const x = await load(await fileOf(letters(3, 2)))
    select(x, 'c', 'e')
    expect(x.ed.mergeCells()).toBe(true)
    select(x, 'b')
    x.ed.tableOp('delCol')
    // the third row had no cell but the one deleted: it goes, and the merged cell is one row high
    expect(grid(tableOf(x.st))).toEqual(['a', 'ce'])
    expect(grid(await saved(x))).toEqual(['a', 'ce'])
    select(x, 'ce')
    x.ed.tableOp('delRow')
    expect(grid(tableOf(x.st))).toEqual(['a'])
    expect(caret(x)).toBe('a')
    expect(grid(await saved(x))).toEqual(['a'])
    expect(grid(await saved(x))).toEqual(['a'])
    x.ed.undo()
    expect(grid(await saved(x))).toEqual(['a', 'ce'])
    x.ed.undo()
    expect(grid(await saved(x))).toEqual(['a b', 'ce d', 'ce f'])
    x.ed.redo()
    x.ed.redo()
    expect(grid(tableOf(x.st))).toEqual(['a'])
    expect(grid(await saved(x))).toEqual(['a'])
  })

  test('several rows dropped, at the end and in the middle, under one merged cell and under two', async () => {
    const cases: { size: [number, number]; merges: [string, string][]; del: string; left: string[]; caret: string; then: Record<string, string[]> }[] = [
      { size: [4, 2], merges: [['a', 'g']], del: 'b', left: ['aceg'], caret: 'aceg', then: {} },
      { size: [4, 2], merges: [['c', 'g']], del: 'h', left: ['a', 'ceg'], caret: 'ceg', then: { ceg: ['a'], a: ['ceg'] } },
      { size: [4, 2], merges: [['a', 'e']], del: 'f', left: ['ace', 'g'], caret: 'ace', then: { ace: ['g'], g: ['ace'] } },
      // two cells over the same rows
      { size: [4, 3], merges: [['d', 'g'], ['e', 'h']], del: 'i', left: ['a b', 'dg eh', 'j k'], caret: 'eh', then: { dg: ['a b', 'j k'], a: ['dg eh', 'j k'], k: ['a b', 'dg eh'] } },
      // two that share one row only: that row goes, those with text stay
      { size: [3, 3], merges: [['a', 'd'], ['e', 'h']], del: 'c', left: ['ad b', 'ad eh', 'g eh'], caret: 'b', then: { ad: ['ad eh', 'g eh'], eh: ['ad b', 'g eh'], g: ['ad b', 'ad eh'] } },
      { size: [4, 3], merges: [['a', 'g'], ['e', 'k']], del: 'i', left: ['adg b', 'adg ehk', 'j ehk'], caret: 'ehk', then: { ehk: ['adg b', 'j ehk'] } },
    ]
    for (const c of cases) {
      for (const [then, after] of [[undefined, c.left] as const, ...Object.entries(c.then)]) {
        const x = await load(await fileOf(letters(...c.size)))
        for (const [from, to] of c.merges) {
          select(x, from, to)
          expect(x.ed.mergeCells()).toBe(true)
        }
        select(x, c.del)
        x.ed.tableOp('delCol')
        expect(grid(tableOf(x.st))).toEqual(c.left)
        expect(caret(x)).toBe(c.caret)
        if (then) {
          select(x, then)
          x.ed.tableOp('delRow')
          expect(grid(tableOf(x.st))).toEqual(after)
          expect(after.join(' ').split(' ')).toContain(caret(x)!)
        }
        expect(grid(await saved(x))).toEqual(after)
      }
    }
  })

  test('the caret is in a cell when the row above has none of its own', async () => {
    const x = await load(await fileOf(letters(3, 2)))
    select(x, 'a', 'd')
    x.ed.mergeCells()
    // the second row is covered whole by the merged cell; the last one is deleted
    select(x, 'e')
    x.ed.tableOp('delRow')
    expect(grid(tableOf(x.st))).toEqual(['abcd abcd', 'abcd abcd'])
    expect(caret(x)).toBe('abcd')
    expect(grid(await saved(x))).toEqual(['abcd abcd', 'abcd abcd'])
  })

  test('a cell that starts with a table: the caret is in its first paragraph, and what is typed there is saved', async () => {
    // [size, a merge, the cell with the table, the cell of the caret, what is deleted]
    const cases: [[number, number], [string, string] | null, string, string, 'delCol' | 'delRow'][] = [
      [[2, 2], null, 'a', 'b', 'delCol'],
      [[2, 2], null, 'a', 'c', 'delRow'],
      [[3, 3], ['b', 'e'], 'f', 'd', 'delCol'],
    ]
    for (const [size, merge, into, del, kind] of cases) {
      const x = await load(await bareDocx(para('top') + table(letters(...size)).replace(para(into), table([['in']]) + para(into)) + para('end')))
      const at = (text: string) => gridOf(tableOf(x.st)).cells.find((c) => c.cell.blocks.some((b) => b.t === 'p' && runsText(b.runs as RRun[]) === text))!
      const caretIn = (text: string) => {
        const c = at(text)
        const pa = `1.${c.ri}.${c.ci}.${c.cell.blocks.findIndex((b) => b.t === 'p')}`
        return { a: { pa, o: 0 }, f: { pa, o: 0 } }
      }
      if (merge) {
        x.ed.input.lastSel = { a: caretIn(merge[0]).a, f: caretIn(merge[1]).f }
        expect(x.ed.mergeCells()).toBe(true)
      }
      x.ed.input.lastSel = caretIn(del)
      x.ed.tableOp(kind)
      const to = x.ed.pendingSel!
      expect(x.ed.para(to.f.pa)).toBeDefined()
      if (!merge) expect(to).toEqual(caretIn(into))
      x.ed.input.lastSel = to
      opInsert(x.ed, to, 'typed')
      const xml = JSON.stringify(gridOf(await saved(x)).cells)
      expect(xml).toContain('typed')
      expect(xml).toContain('"in"')
    }
  })

  test('short rows, the only column with cells deleted: no table without rows is left', async () => {
    const x = await load(await fileOf([['a'], ['b']], { widths: [4000] }))
    const t = { ...tableOf(x.st), cols: [200, 200] }
    expect(deleteCol(t, 0)).toBeNull()
    expect(grid(deleteCol(t, 1)!)).toEqual(['a', 'b'])
  })

  test('a span past the last row (an older client left it): each row of the table can be deleted', async () => {
    const stale = (at: number): Table => {
      const t = newTable(3, 2, 200, () => ({ t: 'p', ps: {}, runs: [] }) as Paragraph)
      t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => ((c.blocks[0] as Paragraph).runs = [{ t: 'text', text: letters(3, 2)[ri][ci], s: {} }])))
      t.rows[at].cells[0].rowSpan = 9
      for (const r of t.rows.slice(at + 1)) r.cells.shift()
      return t
    }
    expect([0, 1, 2].map((ri) => grid(deleteRow(stale(0), ri)!))).toEqual([['a d', 'a f'], ['a b', 'a f'], ['a b', 'a d']])
    expect([1, 2].map((ri) => grid(deleteRow(stale(1), ri)!))).toEqual([['a b', 'c f'], ['a b', 'c d']])
    expect(grid(deleteRow(stale(2), 2)!)).toEqual(['a b', 'c d'])
    // deleting a column puts it right too
    expect(grid(deleteCol(stale(1), 1)!)).toEqual(['a', 'c'])
    expect(grid(deleteCol(stale(2), 1)!)).toEqual(['a', 'c', 'e'])
  })
})

describe('every small table: merge, delete columns, delete rows', () => {
  /** every merge of two cells of the table (each rectangle once), and none */
  function* merges(t: Table): Generator<Table> {
    yield t
    const { cells } = gridOf(t)
    const seen = new Set<string>()
    for (const a of cells)
      for (const b of cells) {
        const r = rectOf(t, [a.ri, a.ci], [b.ri, b.ci])!
        const m = mergeCells(t, r)
        if (!m || seen.has(JSON.stringify(r))) continue
        seen.add(JSON.stringify(r))
        yield m
      }
  }
  const model = (rows: number, cols: number) => {
    const t = newTable(rows, cols, 300, () => ({ t: 'p', ps: {}, runs: [] }) as Paragraph)
    t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => ((c.blocks[0] as Paragraph).runs = [{ t: 'text', text: letters(rows, cols)[ri][ci], s: {} }])))
    return t
  }

  test('two merges, then up to three deletions in any order: the grid less that row or column, no hole, no overlap, no text lost', () => {
    let n = 0
    const bad: string[] = []
    const walk = (t: Table, m: string[], left: number, log: string) => {
      n++
      let now: string[] | string
      try {
        now = grid(t)
      } catch (e) {
        now = String(e)
      }
      if (JSON.stringify(now) !== JSON.stringify(m)) return void bad.push(`${log}: ${now} instead of ${m}`)
      if (!left) return
      for (let g = 0; g < t.cols.length && t.cols.length > 1; g++) walk(deleteCol(t, g)!, without.col(m, g), left - 1, `${log}, column ${g}`)
      for (let ri = 0; ri < t.rows.length && t.rows.length > 1; ri++) walk(deleteRow(t, ri)!, without.row(m, ri), left - 1, `${log}, row ${ri}`)
    }
    for (const [rows, cols] of [[2, 2], [3, 2], [2, 3], [3, 3], [4, 2]])
      for (const one of merges(model(rows, cols))) for (const two of merges(one)) walk(two, grid(two), 3, grid(two).join('/'))
    expect(bad.slice(0, 5)).toEqual([])
    expect(n).toBeGreaterThan(50_000)
  }, 60_000)

  test('through the editor: nothing throws, the caret is in a cell, the file saved and opened again holds the same table', async () => {
    let n = 0
    for (const [rows, cols] of [[3, 2], [2, 3], [3, 3]]) {
      const src = await fileOf(letters(rows, cols))
      const names = letters(rows, cols).flat()
      const rects = names.flatMap((a, i) => names.slice(i + 1).filter((_, k) => (i + 1 + k) % cols >= i % cols).map((b) => [a, b]))
      for (const [a, b] of rects)
        for (let g = 0; g < cols; g++) {
          const x = await load(src)
          const at = () => tableOf(x.st)
          select(x, a, b)
          x.ed.mergeCells()
          const run = async (kind: 'delCol' | 'delRow', text: string) => {
            const before = grid(at())
            const c = pos(gridOf(at()).cells, text)
            const want = kind === 'delCol' ? (at().cols.length > 1 ? without.col(before, c.g) : []) : at().rows.length > 1 ? without.row(before, c.ri) : []
            select(x, text)
            x.ed.tableOp(kind)
            if (!want.length) return expect(at()).toBeUndefined()
            const log = `${before.join('/')} ${kind} ${text}`
            expect([log, ...grid(at())]).toEqual([log, ...want])
            expect([log, want.join(' ').split(' ').includes(caret(x)!)]).toEqual([log, true])
            expect([log, ...grid(await saved(x))]).toEqual([log, ...want])
            n++
          }
          // the column of the first cell that starts in it
          const first = gridOf(at()).cells.find((c) => c.g === g)
          if (!first) continue
          await run('delCol', textOf(first.cell.blocks))
          // each of the cells left: its row goes, and is brought back; then once more from where the caret is left
          for (const c of gridOf(at()).cells) {
            await run('delRow', textOf(c.cell.blocks))
            if (at() && at().rows.length > 1) {
              await run('delRow', caret(x)!)
              x.ed.undo()
            }
            x.ed.undo()
          }
          for (const c of clients.splice(0)) c.destroy()
        }
    }
    expect(n).toBeGreaterThan(500)
  }, 120_000)
})

describe('a shared table (#133)', () => {
  async function room() {
    const hub = new CollabHub()
    const src = await fileOf(letters(3, 2))
    const join = async (name: string) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
    }
    const a = await join('A')
    const b = await join('B')
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(10)
        await Promise.all([a, b].map((x) => x.collab.session.idle()))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const same = async (want: string[]) => {
      await settle()
      for (const x of [a, b]) {
        expect(grid(tableOf(x.st))).toEqual(want)
        expect(grid(await saved(x))).toEqual(want)
      }
      expect(await a.client.call('collab.digest')).toEqual(await b.client.call('collab.digest'))
    }
    await settle()
    return { a, b, settle, same, end: () => [a, b].forEach((x) => x.collab.close()) }
  }

  test('one deletes the column, the other the row of the merged cell: both hold the same table', async () => {
    const r = await room()
    select(r.a, 'c', 'e')
    r.a.ed.mergeCells()
    await r.settle()
    select(r.b, 'b')
    r.b.ed.tableOp('delCol')
    await r.same(['a', 'ce'])
    select(r.a, 'ce')
    r.a.ed.tableOp('delRow')
    await r.same(['a'])
    r.a.ed.undo()
    await r.same(['a', 'ce'])
    r.end()
  })

  test('a span an older client left past the last row: the other copy deletes the row', async () => {
    const r = await room()
    // what the older `deleteCol` made of the table
    const t = tableOf(r.b.st)
    const bi = r.b.st.blocks.indexOf(t)
    const [one, two, three] = t.rows
    const old: Table = { ...t, tid: 9_000_001, cols: [468], rows: [{ ...one, cells: [one.cells[0]] }, { ...two, cells: [{ ...two.cells[0], rowSpan: 2, blocks: [...two.cells[0].blocks, ...three.cells[0].blocks] }] }] }
    r.b.ed.replaceBlocks(bi, 1, [old], null)
    await r.settle()
    expect(tableOf(r.a.st).rows[1].cells[0].rowSpan).toBe(2)
    select(r.a, 'ce')
    r.a.ed.tableOp('delRow')
    await r.same(['a'])
    r.end()
  })
})
