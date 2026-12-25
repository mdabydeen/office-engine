/**
 * A save is of the document as it is, whatever was saved before (#131): each case runs in two copies of a document,
 * one that is also saved after every step, and their last files must be the same, part by part.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { MemoryTransport } from '../src/collab/transport'
import { threadsOf, type DocComment } from '../src/core/comments'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  /** every write made is in the document (`busy` does not count an undo's page, header or style change: this waits for its turn) */
  const settle = async () => {
    for (let i = 0; ed.busy && i < 1000; i++) await Bun.sleep(1)
    expect(ed.busy).toBe(false)
    await client.call('docx.convert', [])
  }
  const texts = () => st.blocks.filter((b): b is Paragraph => b.t === 'p').map((p) => runsText(p.runs as RRun[]))
  const list = () => client.call('comments.list') as Promise<DocComment[]>
  const select = (pa: number, o: number, to: number, end = pa) => (ed.input.lastSel = { a: { pa: String(pa), o }, f: { pa: String(end), o: to } })
  const comment = async (id: string, c: Partial<DocComment> | null) => {
    const was = (await list()).find((x) => x.id === id)
    await client.call('comments.set', id, c && { id, author: { name: 'Eve' }, time: '2026-12-01T09:00:00Z', text: '', ...was, ...c })
  }
  return { client, ed, st, settle, texts, list, select, comment, save: async () => (await client.call('save')) as Blob }
}
type Copy = Awaited<ReturnType<typeof open>>
type Step = (x: Copy) => unknown

async function partsOf(file: Blob): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const out: Record<string, string> = {}
  for (const { name } of zip.list()) out[name] = new TextDecoder().decode(await zip.bytes(name))
  return out
}

/** runs `steps` in a copy saved after each one and in a copy saved once, at the end: one file. Returns it. */
async function sameFile(src: Blob, steps: Step[]) {
  const [often, once] = [await open(src), await open(src)]
  for (const step of steps) {
    for (const x of [often, once]) {
      await step(x)
      await x.settle()
    }
    // (twice: the second save is that of a document nothing was done to since the first)
    const first = await often.save()
    expect(await partsOf(await often.save())).toEqual(await partsOf(first))
  }
  const file = await once.save()
  const parts = await partsOf(file)
  expect(await partsOf(await often.save())).toEqual(parts)
  expect(await often.client.call('collab.digest')).toBe(await once.client.call('collab.digest'))
  return { file, parts, often, once }
}

const count = (xml: string, tag: string) => (xml.match(new RegExp(`<w:${tag}\\b`, 'g')) ?? []).length
const undo: Step = (x) => x.ed.undo()
const redo: Step = (x) => x.ed.redo()
const type = (pa: number, text: string): Step => (x) => {
  x.select(pa, 0, 0)
  x.ed.insertText(text)
}
/** deletes the characters `o` to `to` of paragraph `pa` (up to paragraph `end`) */
const cut = (pa: number, o: number, to: number, end = pa): Step => (x) => {
  x.select(pa, o, to, end)
  x.ed.deleteSelection()
}

describe('DOCX comments saved, undone and saved again (#131)', () => {
  test('text deleted with its comments, saved, brought back by undo: the next save has the comments', async () => {
    const src = await wordDocx()
    const x = await open(src)
    const all = await x.list()
    await cut(0, 0, 6, 1)(x)
    await x.settle()
    const without = await partsOf(await x.save())
    expect(count(without['word/comments.xml'], 'comment')).toBe(0)
    x.ed.undo()
    await x.settle()
    expect(x.texts()).toEqual(['Hello brave new world', 'Second line', 'Third'])

    const file = await x.save()
    const parts = await partsOf(file)
    expect(count(parts['word/document.xml'], 'commentReference')).toBe(4)
    expect(count(parts['word/comments.xml'], 'comment')).toBe(4)
    // nothing differs from the file opened
    expect(parts).toEqual(await partsOf(src))
    expect(threadsOf(await (await open(file)).list())).toEqual(threadsOf(all))

    // and redo, undo, with saves between
    x.ed.redo()
    await x.settle()
    expect(await partsOf(await x.save())).toEqual(without)
    x.ed.undo()
    await x.settle()
    expect(await partsOf(await x.save())).toEqual(parts)
  })

  const CASES: [string, Step[], number][] = [
    ['one thread of three', [cut(0, 6, 15), undo], 4],
    ['the end of a range over two paragraphs', [cut(1, 0, 6), undo], 4],
    ['a deletion undone, redone and undone', [cut(0, 0, 6, 1), undo, redo, undo], 4],
    ['a deletion undone, then other text typed', [cut(0, 0, 6, 1), undo, type(2, 'The ')], 4],
    ['a deletion redone', [cut(0, 0, 6, 1), undo, redo], 0],
    ['a thread added, its text deleted and brought back', [async (x) => {
      await x.comment('0000BEEF', { text: 'New' })
      x.select(2, 0, 5)
      expect(x.ed.markComment('0000BEEF', x.ed.commentRange()!)).toBe(true)
    }, cut(2, 0, 5), undo], 5],
    ['a thread added and taken back', [async (x) => {
      await x.comment('0000BEEF', { text: 'New' })
      x.select(2, 0, 5)
      x.ed.markComment('0000BEEF', x.ed.commentRange()!)
    }, async (x) => {
      x.ed.undo()
      await x.comment('0000BEEF', null)
    }], 4],
    ['a reply added, its thread deleted and brought back', [(x) => x.comment('0000FEED', { parent: '1A2B3C01', text: 'No' }), cut(0, 0, 21), undo], 5],
    ['a thread resolved, its text deleted and brought back', [(x) => x.comment('1A2B3C01', { done: true }), cut(0, 0, 21), undo, (x) => x.comment('1A2B3C01', { done: undefined })], 4],
  ]
  for (const [name, steps, left] of CASES)
    test(`${name}: as a copy never saved`, async () => {
      const { file, parts } = await sameFile(await wordDocx(), steps)
      expect(count(parts['word/comments.xml'], 'comment')).toBe(left)
      expect(count(parts['word/document.xml'], 'commentReference')).toBe(left)
      expect(await (await open(file)).list()).toHaveLength(left)
    })

  test('a comment deleted and put back: as a copy never saved', async () => {
    const was = new Map<Copy, DocComment>()
    const { parts } = await sameFile(await wordDocx(), [
      async (x) => {
        was.set(x, (await x.list()).find((c) => c.id === '1A2B3C04')!)
        await x.comment('1A2B3C04', null)
      },
      (x) => x.client.call('comments.set', '1A2B3C04', was.get(x)!),
    ])
    expect(count(parts['word/comments.xml'], 'comment')).toBe(4)
  })

  test('a reply deleted while its paragraph is written anew for a neighbour, and put back: the paragraph is still the file’s', async () => {
    const src = await wordDocx()
    const was = new Map<Copy, DocComment>()
    const { parts } = await sameFile(src, [
      async (x) => {
        was.set(x, (await x.list()).find((c) => c.id === '1A2B3C02')!)
        await x.comment('1A2B3C02', null)
      },
      // the end of the range that starts in the first paragraph goes: that paragraph is written from its model
      cut(1, 0, 6),
      undo,
      (x) => x.client.call('comments.set', '1A2B3C02', was.get(x)!),
      // edited, and set back by hand
      type(0, 'x'),
      cut(0, 0, 1),
    ])
    expect(parts['word/document.xml']).toBe((await partsOf(src))['word/document.xml'])
  })

  test('comments without the parts of newer versions of Word: none are left by a save', async () => {
    const src = await wordDocx({ extended: false })
    const { parts } = await sameFile(src, [cut(0, 0, 6, 1), undo])
    expect(parts).toEqual(await partsOf(src))
  })

  test('in a shared document the copy that saved meanwhile stays in step', async () => {
    const src = await wordDocx()
    const hub = new CollabHub()
    const copies: (Copy & { collab: Collab })[] = []
    for (const name of ['A', 'B']) {
      const x = await open(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      copies.push({ ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) })
    }
    const [a, b] = copies
    const synced = async () => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(10)
        await Promise.all(copies.map((x) => x.collab.session.idle()))
        if (copies.every((x) => x.collab.status === 'live' && !x.collab.pending && !x.ed.busy) && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await synced()
    await cut(0, 0, 6, 1)(a)
    await synced()
    expect(b.texts()).toEqual(a.texts())
    // B's host saves by itself
    await b.save()
    a.ed.undo()
    await synced()
    expect(b.texts()).toEqual(['Hello brave new world', 'Second line', 'Third'])
    expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    expect(await partsOf(await b.save())).toEqual(await partsOf(await a.save()))
    for (const x of copies) x.collab.close()
  })
})

describe('DOCX parts other than comments: a save leaves nothing for the next one', () => {
  const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
  const body = para('One') + para('Two') + para('Three')
  const CASES: [string, Step[]][] = [
    ['text typed and undone', [type(0, 'x'), undo]],
    ['page setup set and undone', [(x) => x.ed.setPage({ w: 400, h: 500, cols: 2 }), undo]],
    ['page setup undone and redone', [(x) => x.ed.setPage({ mt: 20 }), undo, redo]],
    ['a header and a first page set and undone', [(x) => x.ed.setHeaderFooter({ parts: { header: [{ text: 'Head' }], firstFooter: [{ text: 'Foot' }] }, titlePg: true }), undo]],
    ['a header set, undone, then a footer', [(x) => x.ed.setHeaderFooter({ parts: { header: [{ text: 'Head' }] } }), undo, (x) => x.ed.setHeaderFooter({ parts: { footer: [{ text: 'Foot' }] } })]],
    ['a list made and undone, then another', [(x) => {
      x.select(1, 0, 3)
      x.ed.toggleList('bullet')
    }, undo, (x) => {
      x.select(2, 0, 3)
      x.ed.toggleList('number')
    }]],
    ['a style changed and undone', [(x) => x.client.call('docx.styleSet', 'Normal', { b: true, sz: 20 }), type(0, 'x'), (x) => x.client.call('docx.styleSet', 'Normal', { b: false, sz: 11 })]],
    ['a picture added, undone and redone', [async (x) => {
      const { rid, path } = await x.client.call('docx.image', PNG.slice().buffer, 'png')
      opInsertRuns(x.ed, x.select(1, 3, 3), [[{ t: 'img', target: path, w: 10, h: 10, rid } as RRun]], { label: 'image' })
    }, undo, redo]],
    ['a comment, then a link, a header and a list after the save that wrote it', [async (x) => {
      await x.comment('0000BEEF', { text: 'New' })
      x.select(2, 0, 5)
      x.ed.markComment('0000BEEF', x.ed.commentRange()!)
    }, (x) => {
      x.select(0, 0, 3)
      return x.ed.setLink('https://example.com/')
    }, (x) => x.ed.setHeaderFooter({ parts: { header: [{ text: 'Head' }] } }), (x) => {
      x.select(1, 0, 3)
      x.ed.toggleList('bullet')
    }]],
  ]
  for (const [name, steps] of CASES) test(name, async () => void (await sameFile(await bareDocx(body), steps)))

  test('a package without content types: the fingerprint and the parts are those of a copy never saved', async () => {
    const full = await partsOf(await bareDocx(body))
    delete full['[Content_Types].xml']
    const src = await rebuildZip(null, new Map(Object.entries(full)), 'application/zip')
    const { parts } = await sameFile(src, [() => {}, type(0, 'x'), undo])
    expect(parts['[Content_Types].xml']).toContain('/word/document.xml')
  })

  test('saving a document nothing was done to does not make it changed', async () => {
    const full = await partsOf(await bareDocx(body))
    delete full['[Content_Types].xml']
    const x = await open(await rebuildZip(null, new Map(Object.entries(full)), 'application/zip'))
    await x.save()
    expect(await x.client.call('dirty')).toBe(false)
    await type(0, 'x')(x)
    await x.settle()
    await x.save()
    expect(await x.client.call('dirty')).toBe(true)
  })
})
