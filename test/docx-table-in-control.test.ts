import { afterEach, describe, expect, test } from 'bun:test'
import { refsIn } from '../src/core/docx/comments'
import type { Block, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { compact, startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para, table, wordPart } from './docx-builder'

/**
 * A table that shares a body item with other blocks (a content control, w:customXml, controls in controls): whatever is
 * done to it, the saved file keeps the control and everything else in it, in the editor's order (#140).
 */

const clients: DocumentClient[] = []
const rooms: Collab[] = []
afterEach(() => {
  for (const c of rooms.splice(0)) c.close()
  for (const c of clients.splice(0)) c.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Open = Awaited<ReturnType<typeof editor>>

async function settle(ed: DocxEditor) {
  for (let i = 0; ed.busy && i < 2000; i++) await Bun.sleep(1)
  expect(ed.busy).toBe(false)
}

const words = (b: Block): string => (b.t === 'p' ? (b.marker?.text ?? '') + runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(words).join('/')).join('|')).join(';')}]` : '')
const order = (blocks: Block[]): string => blocks.filter((b) => b.t !== 'sect').map(words).join(' ')

const bodyOf = async (saved: Blob) =>
  new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(saved))).bytes('word/document.xml')).replace(/^[^]*<w:body>|<\/w:body>[^]*$/g, '')

/** the body as saved: `{…}` a content control, `<…>` a w:customXml, `[…]` a table, the text of the paragraphs, `*` a bookmark mark */
const shape = (xml: string): string =>
  (xml.match(/<\/?w:(?:sdt|customXml|tbl|p|bookmarkStart|bookmarkEnd)(?=[ >/])|<w:t(?: [^>]*)?>[^<]*/g) ?? [])
    .map((t) => ({ '<w:sdt': '{', '</w:sdt': '}', '<w:customXml': '<', '</w:customXml': '>', '<w:tbl': '[', '</w:tbl': ']', '<w:p': ' ', '<w:bookmarkStart': '*', '<w:bookmarkEnd': '*' })[t] ?? (t.startsWith('</') ? '' : t.replace(/<[^>]*>/, '')))
    .join('')
    .replace(/ *([{}<>[\]]) */g, '$1')
    .trim()

/** saves; the file opened again must show what the editor shows (`anyOrder`: the same blocks). The shape of its body */
async function check(x: Open, anyOrder = false): Promise<string> {
  await settle(x.ed)
  const saved = await x.client.call('save')
  const again = await editor(saved)
  const shown = (st: DocState) => (anyOrder ? st.blocks.map(words).sort().join('\n') : order(st.blocks))
  expect(shown(again.st)).toBe(shown(x.st))
  again.client.destroy()
  return shape(await bodyOf(saved))
}

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
/** the start of the first paragraph */
const at0 = (x: Open) => at(x.st.blocks.findIndex((b) => b.t === 'p'), 0)
/** the caret goes into table `bi` (there is no page to have it) */
function inTable(x: Open, bi: number, o = 0): Sel {
  const sel = { a: { pa: `${bi}.0.0.0`, o }, f: { pa: `${bi}.0.0.0`, o } }
  x.ed.input.sel = () => sel
  return sel
}
function op(x: Open, bi: number, kind: Parameters<DocxEditor['tableOp']>[0]) {
  inTable(x, bi)
  x.ed.tableOp(kind)
}
const control = (xml: string, tag = 'c') => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const custom = (xml: string) => `<w:customXml w:element="e"><w:customXmlPr><w:attr w:name="n" w:val="v"/></w:customXmlPr>${xml}</w:customXml>`
const mark = (n: number) => `<w:bookmarkStart w:id="${n}" w:name="b${n}"/><w:bookmarkEnd w:id="${n}"/>`
const T = (...cells: string[]) => table(cells.map((c) => [c]))

/** the prefixes used where nothing declares them (w: is the document's, xml: is always) */
function undeclared(xml: string): string[] {
  const out: string[] = []
  const open = [new Set(['w', 'xml', 'xmlns'])]
  for (const [, end, name, attrs, self] of xml.matchAll(/<(\/?)([\w:]+)((?:\s+[\w:]+="[^"]*")*)\s*(\/?)>/g)) {
    if (end) {
      open.pop()
      continue
    }
    const known = new Set([...open.at(-1)!, ...[...attrs.matchAll(/\sxmlns:(\w+)=/g)].map((m) => m[1])])
    for (const [, p] of ` ${name}${attrs}`.matchAll(/\s(\w+):\w+/g)) if (!known.has(p)) out.push(`${p}: in <${name}>`)
    if (!self) open.push(known)
  }
  return out
}

describe('a table beside paragraphs in a content control (#140)', () => {
  const src = () => bareDocx(para('One') + control(para('In') + T('t') + para('Out')) + para('Two'))

  test('a row added, undone, redone; saved in between', async () => {
    const x = await editor(await src())
    expect(await check(x)).toBe('One{In[t]Out}Two')
    op(x, 2, 'rowBelow')
    expect(await check(x)).toBe('One{In[t]Out}Two')
    opInsert(x.ed, inTable(x, 2), 'X')
    expect(await check(x)).toBe('One{In[Xt]Out}Two')
    x.ed.undo()
    x.ed.undo()
    expect(await check(x)).toBe('One{In[t]Out}Two')
    x.ed.redo()
    x.ed.redo()
    expect(await check(x)).toBe('One{In[Xt]Out}Two')
    expect(order(x.st.blocks)).toBe('One In [Xt;] Out Two')
    const body = await bodyOf(await x.client.call('save'))
    expect(body).toContain('<w:sdtPr><w:tag w:val="c"/></w:sdtPr>')
    expect(await bodyOf(await x.client.call('save'))).toBe(body)
  })

  test('the table deleted, undone, redone', async () => {
    const x = await editor(await src())
    op(x, 2, 'delTable')
    expect(await check(x)).toBe('One{In Out}Two')
    x.ed.undo()
    expect(await check(x)).toBe('One{In[t]Out}Two')
    x.ed.redo()
    expect(await check(x)).toBe('One{In Out}Two')
    x.ed.undo()
    x.ed.redo()
    x.ed.undo()
    expect(await check(x)).toBe('One{In[t]Out}Two')
  })

  for (const wait of [true, false])
    test(`the paragraphs beside it edited before and after it${wait ? '' : ', no answer waited for'}`, async () => {
      const x = await editor(await src())
      const step = async () => { if (wait) await settle(x.ed) }
      opInsert(x.ed, at(1, 0), 'a')
      await step()
      opEnter(x.ed, at(3, 1))
      await step()
      op(x, 2, 'rowBelow')
      await step()
      opInsert(x.ed, at(4, 2), 'z')
      await step()
      opEnter(x.ed, at(1, 1))
      expect(await check(x)).toBe('One{a In[t]O utz}Two')
      op(x, 3, 'delTable')
      await step()
      opDelete(x.ed, at(3, 1, 4, 0))
      expect(await check(x)).toBe('One{a In Outz}Two')
      for (let i = 0; i < 7; i++) {
        x.ed.undo()
        await step()
      }
      expect(await check(x)).toBe('One{In[t]Out}Two')
      expect(order(x.st.blocks)).toBe('One In [t] Out Two')
    })

  test('everything in the control deleted: it goes too, and comes back with undo', async () => {
    const x = await editor(await src())
    op(x, 2, 'delTable')
    opDelete(x.ed, at(0, 3, 3, 0))
    expect(await check(x)).toBe('OneTwo')
    x.ed.undo()
    await check(x)
    expect(order(x.st.blocks)).toBe('One In Out Two')
  })

  test('one deletion across the table and the edge of the control', async () => {
    const x = await editor(await src())
    x.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '3', o: 1 })
    await check(x)
    expect(order(x.st.blocks)).toBe('Out Two')
    x.ed.undo()
    await settle(x.ed)
    expect(order(x.st.blocks)).toBe('One In [t] Out Two')
  })
})

describe('what else shares the item with the table', () => {
  test('a table alone in a control keeps the control', async () => {
    const x = await editor(await bareDocx(para('One') + control(control(T('t'), 'inner')) + para('Two')))
    op(x, 1, 'rowBelow')
    expect(await check(x)).toBe('One{{[t]}}Two')
    op(x, 1, 'delTable')
    expect(await check(x)).toBe('One Two')
    x.ed.undo()
    expect(await check(x)).toBe('One{{[t]}}Two')
  })

  test('two tables in one control, each edited, deleted and brought back', async () => {
    const x = await editor(await bareDocx(para('One') + control(T('a') + para('In') + T('b') + T('c')) + para('Two')))
    op(x, 3, 'rowBelow')
    expect(order(x.st.blocks)).toBe('One [a] In [b;] [c] Two')
    expect(await check(x)).toBe('One{[a]In[b][c]}Two')
    op(x, 1, 'rowAbove')
    opInsert(x.ed, inTable(x, 4), 'X')
    expect(await check(x)).toBe('One{[a]In[b][Xc]}Two')
    op(x, 4, 'colRight')
    op(x, 3, 'delTable')
    expect(await check(x)).toBe('One{[a]In[Xc]}Two')
    op(x, 1, 'delTable')
    expect(await check(x)).toBe('One{In[Xc]}Two')
    x.ed.undo()
    x.ed.undo()
    expect(await check(x)).toBe('One{[a]In[b][Xc]}Two')
    while (x.ed.canUndo) x.ed.undo()
    expect(order(x.st.blocks)).toBe('One [a] In [b] [c] Two')
    expect(await check(x)).toBe('One{[a]In[b][c]}Two')
    while (x.ed.canRedo) x.ed.redo()
    expect(await check(x)).toBe('One{In[Xc]}Two')
  })

  test('controls in controls, w:customXml: those left empty go, the others stay', async () => {
    const x = await editor(await bareDocx(control(para('A') + custom(control(T('t')) + para('B')) + custom(T('u'))) + para('Two')))
    expect(await check(x)).toBe('{A<{[t]}B><[u]>}Two')
    op(x, 1, 'rowBelow')
    op(x, 3, 'rowBelow')
    expect(await check(x)).toBe('{A<{[t]}B><[u]>}Two')
    op(x, 3, 'delTable')
    op(x, 1, 'delTable')
    expect(await check(x)).toBe('{A<B>}Two')
    x.ed.undo()
    x.ed.undo()
    expect(await check(x)).toBe('{A<{[t]}B><[u]>}Two')
  })

  test('bookmarks in the control stay, also when nothing else does', async () => {
    const x = await editor(await bareDocx(para('One') + control(mark(1) + T('t') + mark(2)) + control(mark(3) + para('In') + T('u')) + para('Two')))
    op(x, 1, 'rowBelow')
    op(x, 3, 'rowBelow')
    expect(await check(x)).toBe('One{**[t]**}{** In[u]}Two')
    op(x, 1, 'delTable')
    expect(await check(x)).toBe('One****{** In[u]}Two')
    op(x, 2, 'delTable')
    expect(await check(x)).toBe('One****{** In}Two')
  })

  test('a comment or a processing instruction is no block: the control a deleted table leaves empty goes', async () => {
    const x = await editor(await bareDocx(para('One') + control('<!--c-->' + T('t') + '<?p i?>') + control(control(T('u')) + '<!--c-->' + mark(1)) + control('<!--c-->' + para('In') + T('v'))))
    op(x, 3, 'rowBelow')
    op(x, 2, 'delTable')
    op(x, 1, 'delTable')
    expect(await check(x)).toBe('One**{In[v]}')
    expect(await bodyOf(await x.client.call('save'))).toContain('<!--c--><w:p>')
  })

  test('what is taken out of an element keeps the namespaces declared there', async () => {
    const ns = (p: string) => ` xmlns:${p}="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`
    const other = ' xmlns:v1="urn:v1"'
    const as = (p: string, xml: string) => xml.replaceAll('w:', `${p}:`)
    // (z: declared on both, the inner one counts; y: on w:sdtContent; v1: used by an attribute alone; q: by nothing)
    const held = control(as('z', mark(1)) + as('y', mark(2)).replace(' y:name', ' v1:n="1" y:name') + T('t'))
      .replace('<w:sdt>', `<w:sdt${ns('z')}${other} xmlns:q="urn:q">`)
      .replace('<w:sdtContent>', `<w:sdtContent${ns('y')}>`)
    const outer = custom(held + mark(3)).replace('<w:customXml ', '<w:customXml xmlns:z="urn:other" ')
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc${ns('y')}><w:tcPr/>${control(para('x') + as('z', T('n')).replace('<z:tcPr', '<y:tcPr').replace('</z:tcPr', '</y:tcPr')).replace('<w:sdt>', `<w:sdt${ns('z')}>`)}${para('y')}</w:tc></w:tr></w:tbl>`
    const x = await editor(await bareDocx(para('One') + outer + cell))
    op(x, 2, 'rowBelow')
    op(x, 1, 'delTable')
    await check(x)
    const body = await bodyOf(await x.client.call('save'))
    expect(undeclared(body)).toEqual([])
    expect(body).toContain(`<z:bookmarkStart${ns('z')} z:id="1" z:name="b1"/><z:bookmarkEnd${ns('z')} z:id="1"/>`)
    expect(body).toContain(`<y:bookmarkStart${other}${ns('y')} y:id="2" v1:n="1" y:name="b2"/><y:bookmarkEnd${ns('y')} y:id="2"/>${mark(3)}`)
    expect(body).toMatch(/<z:tbl xmlns:/)
  })

  test('a table with nothing in its cells, and one an unknown reader takes otherwise', async () => {
    const none = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc/></w:tr></w:tbl>'
    const alt = (xml: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps">${xml}</mc:Choice><mc:Fallback>${T('old')}</mc:Fallback></mc:AlternateContent>`
    const x = await editor(await bareDocx(control(para('A') + none + para('B')) + control(para('C') + alt(T('t')) + T('u') + control(mark(5) + alt(T('v'))))))
    expect(order(x.st.blocks)).toBe('A [] B C [t] [u] [v]')
    x.ed.setColumnWidths(1, [50])
    op(x, 5, 'rowBelow')
    await check(x)
    op(x, 4, 'rowBelow')
    await check(x)
    op(x, 6, 'delTable')
    op(x, 4, 'delTable')
    expect(await check(x)).toBe('{A[]B}{C[u]**}')
  })

  test('a table in a control inside a table cell keeps the control, a text box its table', async () => {
    const box = `<w:p><w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${T('box')}${para('text')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('x')}${control(T('nested'))}${para('y')}</w:tc></w:tr></w:tbl>`
    const x = await editor(await bareDocx(control(box + cell + para('In') + T('t')) + para('Two')))
    const bi = x.st.blocks.findIndex((b) => b.t === 'tbl')
    op(x, bi, 'rowBelow')
    op(x, bi + 2, 'rowBelow')
    await settle(x.ed)
    expect(await check(x)).toBe('{[box]text[x{[nested]}y]In[t]}Two')
    op(x, bi, 'delTable')
    expect(await check(x)).toBe('{[box]text In[t]}Two')
  })
})

/** a part of the document beside its main one */
const part = (name: string, xml: string) => ({
  files: { [`word/${name}.xml`]: xml },
  rels: `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${name}" Target="${name}.xml"/>`,
  types: `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`,
})
const NUMBERING = wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>')
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'

test('a list that runs through the control and its tables keeps its numbers', async () => {
  const tbl = (t: string) => table([['@']]).replace(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/, para(t, NUM))
  const x = await editor(await bareDocx(para('a', NUM) + control(para('b', NUM) + tbl('c') + para('d', NUM) + tbl('e')) + para('f', NUM), part('numbering', NUMBERING)))
  const all = '1.a 2.b [3.c] 4.d [5.e] 6.f'
  expect(order(x.st.blocks)).toBe(all)
  op(x, 4, 'colRight')
  await check(x)
  op(x, 2, 'delTable')
  await check(x)
  expect(order(x.st.blocks)).toStartWith('1.a 2.b 3.d [4.e')
  opEnter(x.ed, at(1, 1))
  await check(x)
  while (x.ed.canUndo) x.ed.undo()
  await check(x)
  expect(order(x.st.blocks)).toBe(all)
})

test('comment marks taken out of a control keep the namespaces declared there, written again too', async () => {
  const comments = wordPart('comments', '<w:comment w:id="3" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>')
  const ref = '<w:r><w:commentReference w:id="3"/></w:r>'
  const held = control('<z:commentRangeStart z:id="3"/>' + T('t') + '<z:commentRangeEnd z:id="3"/>').replace('<w:sdt>', '<w:sdt xmlns:z="http://schemas.openxmlformats.org/wordprocessingml/2006/main">')
  // (two references: the marks are not those of one range as the file has it, the save writes them again)
  for (const refs of [ref, ref + ref]) {
    const x = await editor(await bareDocx(held + `<w:p>${refs}</w:p>` + para('Two'), part('comments', comments)))
    op(x, 0, 'delTable')
    await check(x)
    const body = await bodyOf(await x.client.call('save'))
    expect(body.match(/<z:commentRange/g)).toHaveLength(2)
    expect(undeclared(body)).toEqual([])
  }
})

describe('a comment whose range stands around a table, its reference in it', () => {
  /** a table whose last paragraph has the references of the threads 0 (with its reply 1) and 3 */
  const src = (around: (table: string, start: string, end: string) => string) =>
    wordDocx({
      body: (ref) =>
        para('One') +
        around(T('t').replace('</w:p>', `${ref(0)}${ref(1)}${ref(3)}</w:p>`), '<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="3"/>', '<w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/><w:commentRangeEnd w:id="3"/>') +
        para('Two'),
    })
  /** the body and the comments saved (2 is in the comments alone, before too); no run stands between blocks, every comment of the file has its marks */
  async function saved(x: Open) {
    await check(x)
    const blob = await x.client.call('save')
    const body = await bodyOf(blob)
    expect(body.replace(/<w:p(?: [^>]*)?>.*?<\/w:p>/g, '')).not.toMatch(/<w:r[ >]/)
    const zip = await ZipArchive.open(new BlobSource(blob))
    const ids = [...(await zip.text('word/comments.xml')).matchAll(/<w:comment w:id="(\d+)"/g)].map((m) => m[1]).filter((id) => id !== '2')
    for (const id of ids) for (const l of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) expect(body.split(`<w:${l} w:id="${id}"/>`)).toHaveLength(2)
    expect(body.match(/<w:commentReference /g) ?? []).toHaveLength(ids.length)
    expect((await zip.text('word/commentsExtended.xml')).match(/<w15:commentEx /g) ?? []).toHaveLength(ids.length + 1)
    return { body, ids }
  }
  const marks = (ids: string[], l: string) => ids.map((id) => `<w:${l} w:id="${id}"/>`).join('')
  const refs = (ids: string[]) => ids.map((id) => `<w:r><w:commentReference w:id="${id}"/></w:r>`).join('')

  for (const [name, wrap] of [['in a control', control], ['without a control', (xml: string) => xml]] as const) {
    test(`${name}: the table deleted, the comments and their replies go with it`, async () => {
      for (const beside of ['', para('In')]) {
        const x = await editor(await src((t, s, e) => wrap(s + t + e + beside)))
        op(x, 1, 'delTable')
        const { body, ids } = await saved(x)
        expect(ids).toEqual([])
        expect(body).not.toContain('commentRange')
      }
    })

    test(`${name}: the deletion undone, and done again`, async () => {
      const x = await editor(await src((t, s, e) => wrap(s + t + e)))
      const was = await x.client.call('collab.digest')
      op(x, 1, 'delTable')
      await settle(x.ed)
      const gone = await x.client.call('collab.digest')
      x.ed.undo()
      expect((await saved(x)).ids).toEqual(['0', '1', '3'])
      // (and the reference is in the table again)
      expect((await saved(x)).body).toMatch(/<w:tbl>.*commentReference.*<\/w:tbl>/)
      x.ed.redo()
      await settle(x.ed)
      expect(await x.client.call('collab.digest')).toBe(gone)
      expect(gone).not.toBe(was)
      expect((await saved(x)).ids).toEqual([])
    })

    test(`${name}: the references go to the last paragraph of the range that is still there`, async () => {
      const ids = ['0', '1', '3']
      // (the last paragraph has text, none, is an empty element; only one before the table is left; one in another table)
      for (const [before, after] of [['', para('In')], ['', '<w:p><w:pPr/></w:p>'], ['', `${para('In')}<w:p/>`], ['<w:p/>', ''], ['', T('u') + '<w:p/>']]) {
        const x = await editor(await src((t, s, e) => wrap(s + before + t + after + e)))
        op(x, before ? 2 : 1, 'delTable')
        const { body, ids: kept } = await saved(x)
        expect(kept).toEqual(ids)
        expect(body.indexOf(marks(ids, 'commentRangeStart'))).toBeGreaterThan(0)
        const at = body.indexOf('<w:commentReference ')
        expect(body.slice(at, at + body.slice(at).indexOf('</w:p>'))).toMatch(/w:id="3"\/><\/w:r>$/)
        // (saved from the file read again, the same)
        const again = await editor(await x.client.call('save'))
        opInsert(again.ed, at0(again), 'y')
        again.ed.undo()
        expect((await saved(again)).body).toBe(body)
      }
      const x = await editor(await src((t, s, e) => wrap(s + t + '<w:p/>' + e)))
      op(x, 1, 'delTable')
      expect((await saved(x)).body).toContain(`${marks(ids, 'commentRangeStart')}<w:p>${refs(ids)}</w:p>${marks(ids, 'commentRangeEnd')}`)
    })
  }

  test('a range left with its start or its end alone goes; one with its reference elsewhere stays as it was', async () => {
    const x = await editor(await src((t, s, e) => s + t.replace('</w:p>', `${e}</w:p>`)))
    op(x, 1, 'delTable')
    expect((await saved(x)).ids).toEqual([])
    const y = await editor(await src((t, s, e) => t.replace('<w:r>', `${s}<w:r>`) + e))
    op(y, 1, 'delTable')
    expect((await saved(y)).ids).toEqual([])
    const elsewhere = (ref: (id: number) => string) => para('One') + T('t') + `<w:commentRangeStart w:id="3"/>${T('u')}<w:commentRangeEnd w:id="3"/><w:p>${ref(3)}</w:p>`
    const z = await editor(await wordDocx({ body: elsewhere }))
    op(z, 1, 'delTable')
    await check(z)
    expect(await bodyOf(await z.client.call('save'))).toContain('<w:commentRangeEnd w:id="3"/><w:p><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="3"/></w:r></w:p>')
  })

  /** a document of `beside` the table with the reference of comment 3, in its range or after it, without the table: the body and whether the comment is there */
  async function without(beside: string, after = '', refs = true) {
    const x = await editor(await wordDocx({ body: (ref) => para('One') + '<w:commentRangeStart w:id="3"/>' + beside + T('t').replace('</w:p>', `${refs ? ref(3) : ''}</w:p>`) + '<w:commentRangeEnd w:id="3"/>' + after + para('Two') }))
    op(x, x.st.blocks.findIndex((b) => b.t === 'tbl'), 'delTable')
    await check(x)
    const blob = await x.client.call('save')
    const body = (await bodyOf(blob)).replaceAll(' xml:space="preserve"', '')
    return { body, kept: (await (await ZipArchive.open(new BlobSource(blob))).text('word/comments.xml')).includes('Spans two') }
  }
  const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const refRun = (p: string) => `<${p}:r><${p}:commentReference ${p}:id="3"/></${p}:r>`

  test('the reference is written with the prefix of its paragraph, any legal one', async () => {
    for (const p of ['word-x', 'word.x', 'z']) {
      const { body, kept } = await without(`<${p}:p xmlns:${p}="${WML}"/>`)
      expect(kept).toBe(true)
      expect(body).toContain(`<${p}:p xmlns:${p}="${WML}">${refRun(p)}</${p}:p><w:commentRangeEnd w:id="3"/>`)
    }
  })

  test('a reference that is still there keeps its comment: the second of a run, one with another prefix than its run', async () => {
    for (const run of ['<w:r><w:commentReference w:id="2"/><w:commentReference w:id="3"/></w:r>', `<w:r><z:commentReference xmlns:z="${WML}" z:id="3"/></w:r>`]) {
      const { body, kept } = await without('', `<w:p>${run}</w:p>`)
      expect(kept).toBe(true)
      expect(body).toContain(`<w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/><w:p>${run}</w:p>`)
      expect(body.match(/commentReference [^>]*:id="3"/g)).toHaveLength(1)
    }
  })

  test('the reference goes into a paragraph the reader takes; with none left, the comment goes', async () => {
    const alt = (choice: string, fallback: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:u="urn:u" Requires="u">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
    const del = `<w:del w:id="55" w:author="D">${para('gone')}</w:del>`
    const merged = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>top</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'
    const box = '<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
    const holds: [string, string][] = [
      [alt(para('unsupported'), para('taken')), `<w:t>taken</w:t></w:r>${refRun('w')}</w:p></mc:Fallback>`],
      [alt(para('unsupported'), '<w:p/>'), `<mc:Fallback><w:p>${refRun('w')}</w:p></mc:Fallback>`],
      [para('good') + del, `<w:t>good</w:t></w:r>${refRun('w')}</w:p><w:del `],
      [box, `</w:pict></w:r>${refRun('w')}</w:p>`],
      ['<w:p><w:r><w:t><![CDATA[</w:p>]]></w:t></w:r></w:p>', `${refRun('w')}</w:p><w:commentRangeEnd`],
    ]
    for (const [beside, want] of holds) {
      const { body, kept } = await without(beside)
      expect(kept).toBe(true)
      expect(body).toContain(want)
      expect(body.match(/<w:commentReference /g)).toHaveLength(1)
    }
    const { body, kept } = await without(del)
    expect(kept).toBe(false)
    expect(body).toContain(del.replace(' xml:space="preserve"', ''))
    expect(body).not.toContain('<w:comment')
    // (one that has a reference still, in what the reader does not take, stays)
    const other = await without(alt(`<w:p><w:r><z:commentReference xmlns:z="${WML}" z:id="3"/></w:r></w:p>`, '<w:p/>'))
    expect(other.kept).toBe(true)
    expect(other.body.match(/:commentReference /g)).toHaveLength(1)
    // (the first table is the one deleted: the merged one stays)
    const x = await editor(await wordDocx({ body: (ref) => para('One') + '<w:commentRangeStart w:id="3"/>' + T('t').replace('</w:p>', `${ref(3)}</w:p>`) + merged.replace('<w:t>top</w:t>', '') + '<w:commentRangeEnd w:id="3"/>' + para('Two') }))
    op(x, 1, 'delTable')
    await check(x)
    expect(await bodyOf(await x.client.call('save'))).toMatch(/<w:commentReference w:id="3"\/><\/w:r><\/w:p><\/w:tc><\/w:tr>.*<w:vMerge\/><\/w:tcPr><w:p\/>/)
  })

  test('the references of the file are its elements: not text that looks like one, any quotes', async () => {
    const look = refRun('w')
    expect(refsIn([`<w:p><!--${look}--><w:r><w:t><![CDATA[${look}]]></w:t></w:r></w:p>`])).toEqual(new Set())
    expect(refsIn([`<w:p><w:r><w:commentReference w:id="2"/><w:commentReference w:id='3'/></w:r></w:p>`, `<x-y:commentReference x-y:id="4"/>`])).toEqual(new Set([2, 3, 4]))
    const single = await editor(await wordDocx({ body: () => `${para('One')}<w:commentRangeStart w:id="3"/>${T('t').replace('</w:p>', `${look.replace('"3"', "'3'")}</w:p>`)}<w:commentRangeEnd w:id="3"/>${para('Two')}` }))
    op(single, 1, 'delTable')
    expect(await check(single)).toBe('One Two')
    expect(await bodyOf(await single.client.call('save'))).not.toContain('<w:comment')
    // (it never had one: the marks stay)
    expect(await without('', '', false)).toMatchObject({ kept: true, body: expect.stringContaining('<w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/>') })
  })

  test('the references of many comments deleted at once: the time a save takes grows as the file does', async () => {
    const save = async (n: number) => {
      const all = (f: (i: number) => string) => Array.from({ length: n }, (_, i) => f(i)).join('')
      const comments = wordPart('comments', all((i) => `<w:comment w:id="${i}" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>`))
      const body = para('One') + all((i) => `<w:commentRangeStart w:id="${i}"/>`) + T('t').replace('</w:p>', `${all((i) => `<w:r><w:commentReference w:id="${i}"/></w:r>`)}</w:p>`) + all((i) => `<w:commentRangeEnd w:id="${i}"/>`) + para('Two')
      const x = await editor(await bareDocx(body, part('comments', comments)))
      op(x, 1, 'delTable')
      await settle(x.ed)
      let best = Infinity
      for (let i = 0; i < 3; i++) {
        const from = performance.now()
        const saved = await x.client.call('save')
        best = Math.min(best, performance.now() - from)
        expect(await bodyOf(saved)).not.toContain('<w:comment')
      }
      return best
    }
    await save(500)
    expect(await save(8000)).toBeLessThan(20 * (await save(1000)) + 50)
  }, 60_000)

  test('a comment that never had a reference is not lost by an edit elsewhere', async () => {
    const x = await editor(await wordDocx({ body: () => para('One') + '<w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/>' + para('Two') }))
    opInsert(x.ed, at(1, 0), 'y')
    await check(x)
    const blob = await x.client.call('save')
    expect(await bodyOf(blob)).toContain('<w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/><w:p>')
    expect(await (await ZipArchive.open(new BlobSource(blob))).text('word/comments.xml')).toContain('Spans two')
  })
})

test('a document streamed again: its tables have the numbers they had, and are saved', async () => {
  const none = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc/></w:tr></w:tbl>'
  const x = await editor(await bareDocx(para('One') + T('a') + control(para('In') + none + T('b') + para('Out')) + para('Two')))
  const items = () => x.st.blocks.flatMap((b) => (b.t === 'tbl' ? [b.item] : []))
  const was = items()
  // (once cut off on the way, once whole)
  x.st.blocks.length = 0
  await Promise.allSettled([x.client.call('docx.start'), x.client.call('docx.start')])
  x.st.blocks.length = 0
  await x.client.call('docx.start')
  expect(items()).toEqual(was)
  op(x, 1, 'rowBelow')
  op(x, 4, 'delTable')
  opInsert(x.ed, at(2, 0), 'x')
  expect(await check(x)).toBe('One[a]{xIn[]Out}Two')
  expect(order(x.st.blocks)).toBe('One [a;] xIn [] Out Two')
})

test('many tables of one control deleted: the time a save takes grows as the file does', async () => {
  const save = async (n: number) => {
    const x = await editor(await bareDocx(control(T('t').repeat(n) + para('after'))))
    for (const b of x.st.blocks) if (b.t === 'tbl') await x.client.call('docx.table', { item: b.item, tid: -1, spec: null, want: [] })
    let best = Infinity
    for (let i = 0; i < 3; i++) {
      const from = performance.now()
      const saved = await x.client.call('save')
      best = Math.min(best, performance.now() - from)
      if (!i) expect(shape(await bodyOf(saved))).toBe('{after}')
    }
    return best
  }
  await save(500)
  // (8 times the tables: 64 times the time were each looked for among all)
  expect(await save(8000)).toBeLessThan(15 * (await save(1000)) + 50)
}, 60_000)

test('a tracked change and a comment range across the table stay', async () => {
  const ins = '<w:p><w:ins w:id="7" w:author="A"><w:r><w:t>In</w:t></w:r></w:ins></w:p>'
  const comments = wordPart('comments', '<w:comment w:id="3" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>')
  const from = '<w:p><w:commentRangeStart w:id="3"/><w:r><w:t>B</w:t></w:r></w:p>'
  const to = '<w:p><w:r><w:t>C</w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>'
  const x = await editor(await bareDocx(control(ins + from + T('t') + to) + para('Two'), part('comments', comments)))
  const cut = async () => (await bodyOf(await x.client.call('save'))).match(/<w:(?:ins|commentRangeStart|commentRangeEnd|commentReference|tbl)[ >][^>]*|<w:t[ >][^<]*/g)!.map((t) => t.replace(/<w:t[ >]([^>]*>)?/, '').replace(/ w:author="A"|>$/g, ''))
  const was = await cut()
  op(x, 2, 'rowBelow')
  await check(x)
  expect(await cut()).toEqual(was)
  op(x, 2, 'delTable')
  await check(x)
  expect(await cut()).toEqual(was.filter((t) => !t.startsWith('<w:tbl') && t !== 't'))
  opInsert(x.ed, at(1, 0), 'x')
  x.ed.undo()
  x.ed.undo()
  await check(x)
  expect(await cut()).toEqual(was)
})

/** a number from 0 to 1, the same ones for a seed */
const random = (a: number) => () => {
  a = (a + 0x6d2b79f5) | 0
  let t = Math.imul(a ^ (a >>> 15), 1 | a)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

function randomBody(rnd: () => number): string {
  let c = 0
  const name = (kind: string) => kind + String.fromCharCode(65 + c++)
  const some = (depth: number): string => {
    let xml = ''
    for (let i = 1 + Math.floor(rnd() * 4); i > 0; i--) {
      const r = rnd()
      xml += r < 0.35 || depth > 2 ? para(name('P')) : r < 0.75 ? T(name('T')) : r < 0.9 ? control(some(depth + 1)) : r < 0.95 ? custom(some(depth + 1)) : mark(c)
    }
    return xml
  }
  return para(name('P')) + control(some(1)) + some(0) + para(name('P'))
}

/** one edit, by the numbers drawn; what it was. `tables`: how many the file has (-1: no paragraphs are joined) */
function randomStep(x: Open, rnd: () => number, tables: number): string {
  const pick = <T>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  const ps = x.st.blocks.flatMap((b, i) => (b.t === 'p' ? [i] : []))
  const ts = x.st.blocks.flatMap((b, i) => (b.t === 'tbl' ? [i] : []))
  const r = rnd()
  if (r < 0.55 && ts.length) {
    const bi = pick(ts)
    if (r < 0.15) opInsert(x.ed, inTable(x, bi), 'x')
    else op(x, bi, r < 0.3 ? 'rowBelow' : r < 0.35 ? 'colLeft' : 'delTable')
    return `table ${bi}: ${r}`
  }
  if (r < 0.75 && ps.length) {
    const bi = pick(ps)
    const n = runsText((x.st.blocks[bi] as Paragraph).runs as RRun[]).length
    const next = x.st.blocks[bi + 1]
    // (joined only while every table is there: one brought back into joined paragraphs is another matter, #132)
    if (r < 0.62 && next?.t === 'p' && ts.length === tables) {
      opDelete(x.ed, at(bi, n, bi + 1, 0))
      return `join ${bi}`
    }
    if (r < 0.7) opEnter(x.ed, at(bi, Math.floor(rnd() * (n + 1))))
    else opInsert(x.ed, at(bi, 0), 'y')
    return `paragraph ${bi}: ${r}`
  }
  for (let i = Math.floor(rnd() * 4); i >= 0; i--) if (r < 0.92) x.ed.undo(); else x.ed.redo()
  return r < 0.92 ? 'undo' : 'redo'
}

const tablesOf = (x: Open) => x.st.blocks.filter((b) => b.t === 'tbl').length

// (`CONTROL_SEEDS=2000 bun test test/docx-table-in-control.test.ts -t random` tries more)
test('random edits, undo and redo: the file has the editor\'s blocks, and its controls again once all is undone', async () => {
  for (let seed = 1; seed <= Number(process.env.CONTROL_SEEDS ?? 60); seed++) {
    const rnd = random(seed)
    const x = await editor(await bareDocx(randomBody(rnd)))
    const steps = [`seed ${seed}: ${order(x.st.blocks)}`]
    const tables = tablesOf(x)
    try {
      const was = await check(x)
      let joined = false
      for (let i = 0; i < 12; i++) {
        steps.push(`${randomStep(x, rnd, tables)} → ${order(x.st.blocks)}`)
        joined ||= steps[steps.length - 1].startsWith('join')
        if (rnd() < 0.5) await settle(x.ed)
        if (rnd() < 0.4) await check(x)
      }
      while (x.ed.canUndo) x.ed.undo()
      steps.push('all undone')
      const now = await check(x)
      // (paragraphs joined over the edge of a control and split again are both on the one side of it, #132)
      if (!joined) expect(now).toBe(was)
    } catch (e) {
      throw new Error(`${steps.join('\n')}\n${(e as Error).message}`)
    }
    x.client.destroy()
  }
}, 120_000)

describe('shared', () => {
  async function join(hub: CollabHub, src: Blob, name: string, latency = () => 0, base = 0) {
    const x = await editor(src)
    x.ed.input.readSel = () => null
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    const collab = startCollab(x.client, { transport: new MemoryTransport(hub, latency), room: 'r', user: { name }, base })
    rooms.push(collab)
    return { ...x, collab }
  }
  type Copy = Awaited<ReturnType<typeof join>>

  async function idle(...copies: Copy[]) {
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(2)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  /** every copy holds, saves and fingerprints the same document */
  async function same(copies: Copy[], anyOrder = false): Promise<string> {
    await idle(...copies)
    const now = await check(copies[0], anyOrder)
    const digest = await copies[0].client.call('collab.digest')
    const xml = await bodyOf(await copies[0].client.call('save'))
    for (const c of copies.slice(1)) {
      expect(order(c.st.blocks)).toBe(order(copies[0].st.blocks))
      expect(await check(c, anyOrder)).toBe(now)
      expect(await c.client.call('collab.digest')).toBe(digest)
      expect(await bodyOf(await c.client.call('save'))).toBe(xml)
    }
    return now
  }

  /** the room's snapshot, as a server takes it: made and joined from, it is the document the copies have */
  async function snapshot(hub: CollabHub, src: Blob, copy: Copy) {
    const open = () => DocumentClient.open(src, { worker: false })
    const server = await open()
    clients.push(server)
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log, fresh: open })
    expect(await server.call('collab.digest')).toBe(await copy.client.call('collab.digest'))
    return snap
  }

  test('two tables of one control edited by two: one document, for one who joins from a snapshot too', async () => {
    const src = await bareDocx(para('One') + control(para('In') + T('a') + T('b') + para('Out')) + para('Two'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    op(a, 2, 'rowBelow')
    op(b, 3, 'rowBelow')
    opInsert(b.ed, at(4, 0), 'z')
    expect(await same([a, b])).toBe('One{In[a][b]zOut}Two')
    expect(order(a.st.blocks)).toBe('One In [a;] [b;] zOut Two')
    op(a, 3, 'delTable')
    expect(await same([a, b])).toBe('One{In[a]zOut}Two')
    a.ed.undo()
    op(b, 2, 'colRight')
    expect(await same([a, b, await join(hub, src, 'c')])).toBe('One{In[a][b]zOut}Two')
    const snap = await snapshot(hub, src, a)
    expect(hub.snapshot('r', snap)).toBe(true)
    op(a, 3, 'rowAbove')
    expect(await same([a, b, await join(hub, src, 'd', () => 0, snap.seq)])).toBe('One{In[a][b]zOut}Two')
  })

  test('a table deleted with the references of the comments around it: the same for both, undone too', async () => {
    for (const wrap of [control, (xml: string) => xml])
      for (const after of ['', '<w:p/>', para('Out')]) {
        const mark = (l: string) => [0, 1, 3].map((id) => `<w:commentRange${l} w:id="${id}"/>`).join('')
        const src = await wordDocx({ body: (ref) => para('One') + wrap(mark('Start') + T('t').replace('</w:p>', `${ref(0)}${ref(1)}${ref(3)}</w:p>`) + after + mark('End')) + para('Two') })
        const hub = new CollabHub()
        const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
        await idle(a, b)
        op(a, 1, 'delTable')
        opInsert(b.ed, at(0, 0), 'z')
        await idle(a, b)
        a.ed.undo()
        // (nothing saved yet: what an undo after a save leaves of the comments is another matter)
        await same([a, b, await join(hub, src, 'c')])
        expect((await bodyOf(await b.client.call('save'))).match(/<w:commentReference /g)).toHaveLength(3)
        a.ed.redo()
        await same([a, b, await join(hub, src, 'd')])
        await snapshot(hub, src, a)
        expect((await bodyOf(await b.client.call('save'))).match(/<w:commentReference /g) ?? []).toHaveLength(after ? 3 : 0)
        for (const c of rooms.splice(0)) c.close()
      }
  })

  test('random edits of two at once: both save the same file, as one who joins later does', async () => {
    for (let seed = 1; seed <= Number(process.env.CONTROL_SEEDS ?? 10); seed++) {
      const rnd = random(seed)
      const slow = random(seed + 99)
      const src = await bareDocx(randomBody(rnd))
      const hub = new CollabHub()
      const [a, b] = [await join(hub, src, 'a', () => slow() * 6), await join(hub, src, 'b', () => slow() * 6)]
      await idle(a, b)
      const steps = [`seed ${seed}: ${order(a.st.blocks)}`]
      for (let i = 0; i < 10; i++) {
        const x = rnd() < 0.5 ? a : b
        steps.push(`${x === a ? 'a' : 'b'}: ${randomStep(x, rnd, -1)} → ${order(x.st.blocks)}`)
        if (rnd() < 0.5) await Bun.sleep(rnd() * 8)
      }
      try {
        // (a table one brings back while the other takes away what stood before it is shown elsewhere than saved: #132)
        await same([a, b, await join(hub, src, 'c')], true)
      } catch (e) {
        throw new Error(`${steps.join('\n')}\n${(e as Error).message}`)
      }
      for (const c of rooms.splice(0)) c.close()
    }
  }, 120_000)
})
