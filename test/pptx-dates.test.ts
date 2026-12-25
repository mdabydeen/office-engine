/**
 * Automatic dates on slides: the file holds a text that does not depend on when it was opened, the slide shows the
 * date it is shown on. A PPT or ODP file is converted by each copy of a shared room itself.
 */
import { afterEach, describe, expect, setSystemTime, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { startCollab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { convertCfb, convertFlatOdf } from '../src/core/legacy'
import { Cfb, savedDate } from '../src/core/legacy/cfb'
import { dateFieldText, dateText } from '../src/core/pptx/date'
import type { SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { inTimeZone } from '../src/core/draw/zone'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { DocumentClient } from '../src/core/worker/client'
import { writeCfb } from './cfb-writer'
import { defaultMaster, PptBuilder, shape, TX } from './ppt-builder'

afterEach(() => setSystemTime())

const texts = (s: SlideModel) => s.els.flatMap((e) => (e.t === 'shape' && e.text ? [e.text.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n')] : [])).filter(Boolean)
const slideXml = async (file: Blob) => (await ZipArchive.open(new BlobSource(file))).text('ppt/slides/slide1.xml')

/** the summary information of a compound file: last saved at `ms` */
function summary(ms: number): Uint8Array {
  const v = new DataView(new ArrayBuffer(48 + 8 + 16 + 24))
  v.setUint16(0, 0xfffe, true)
  v.setUint32(24, 1, true)
  v.setUint32(44, 48, true)
  v.setUint32(48, 48, true)
  v.setUint32(52, 2, true)
  // (a property before it: the code page)
  v.setUint32(56, 1, true)
  v.setUint32(60, 24, true)
  v.setUint32(64, 13, true)
  v.setUint32(68, 32, true)
  v.setUint32(72, 2, true)
  v.setUint32(76, 1252, true)
  v.setUint32(80, 0x40, true)
  const t = BigInt(ms + 11644473600000) * 10000n
  v.setUint32(84, Number(t & 0xffffffffn), true)
  v.setUint32(88, Number(t >> 32n), true)
  return new Uint8Array(v.buffer)
}

/** a deck of one slide with a footer's date (`flags`: 2 automatic, 4 fixed) and a date in the slide's text */
function deck(o: { flags: number; format?: number; date?: string; info?: Uint8Array; ownText?: boolean }): Uint8Array<ArrayBuffer> {
  const b = new PptBuilder()
  const m = defaultMaster()
  // (a master whose date placeholder has a text, not a field)
  if (o.ownText) m.shapes[2] = shape({ spt: 1, at: [432, 3936, 1344, 288], ph: [7, 2], text: { type: TX.other, paras: ['<date/time>'] } })
  b.master(m)
  b.headersFooters = { flags: 1 | o.flags, format: o.format, ...(o.date ? { date: o.date } : {}) }
  b.slide({ layout: 16, shapes: [shape({ spt: 1, at: [432, 1008, 2000, 500], text: { type: TX.other, paras: [{ runs: [{ text: 'On ' }, { text: '*', field: 'date' }] }] } })] })
  const cfb = Cfb.open(b.build())
  const streams = Object.fromEntries(cfb.list().filter((e) => e.type === 'stream').map((e) => [e.path, cfb.stream(e.path)!]))
  return writeCfb({ ...streams, ...(o.info ? { '\u0005SummaryInformation': o.info } : {}) })
}

const OFFICE = ['office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"', 'style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"', 'text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"', 'draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"', 'fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"', 'svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"', 'presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"', 'dc="http://purl.org/dc/elements/1.1/"'].map((n) => 'xmlns:' + n).join(' ')
/** a flat ODP file of one slide showing its master's date */
const odp = (decl: string, o: { saved?: string; lang?: string } = {}) =>
  `<office:document ${OFFICE} office:mimetype="application/vnd.oasis.opendocument.presentation">` +
  (o.saved ? `<office:meta><dc:date>${o.saved}</dc:date></office:meta>` : '') +
  '<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="25.4cm" fo:page-height="19.05cm"/></style:page-layout>' +
  `<style:style style:name="T1" style:family="text"><style:text-properties${o.lang ? ` fo:language="${o.lang.split('-')[0]}" fo:country="${o.lang.split('-')[1] ?? 'none'}"` : ''}/></style:style></office:automatic-styles>` +
  '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1"><draw:frame svg:x="1cm" svg:y="17cm" svg:width="6cm" svg:height="1cm" presentation:class="date-time"><draw:text-box><text:p><text:span text:style-name="T1"><presentation:date-time/></text:span></text:p></draw:text-box></draw:frame></style:master-page></office:master-styles>' +
  `<office:body><office:presentation>${decl}<draw:page draw:master-page-name="Default" presentation:use-date-time-name="d"/></office:presentation></office:body></office:document>`
const AUTO = '<presentation:date-time-decl presentation:name="d" presentation:source="current-date"/>'

async function shown(bytes: Uint8Array | string, name: string): Promise<string[]> {
  const engine = new Engine(() => {})
  await engine.open(new Blob([bytes as BlobPart]), { name })
  return texts((await engine.call('pptx.slide', [0])) as SlideModel)
}
const digest = async (bytes: Uint8Array | string) => {
  const client = await DocumentClient.open(new Blob([bytes as BlobPart]), { worker: false })
  try {
    return await client.call('collab.digest')
  } finally {
    client.destroy()
  }
}

describe('automatic dates on slides', () => {
  const saved = Date.UTC(2004, 1, 3, 23, 59, 58)

  test('a .ppt: the file says when it was saved, the slide the day it is shown', async () => {
    const bytes = deck({ flags: 2, info: summary(saved) })
    setSystemTime(new Date(2026, 0, 15, 12))
    const first = (await convertCfb(bytes)).file
    expect((await slideXml(first)).match(/type="datetime1">.*?<a:t>2\/3\/2004<\/a:t><\/a:fld>/g)).toHaveLength(2)
    expect(await shown(bytes, 'deck.ppt')).toEqual(['On 1/15/2026', '1/15/2026'])
    const print = await digest(bytes)
    expect(print).toMatch(/^[0-9a-f]{16}$/)

    // opened another day: another date shown, the same document
    setSystemTime(new Date(2026, 0, 16, 9, 30, 5))
    expect(await slideXml((await convertCfb(bytes)).file)).toBe(await slideXml(first))
    expect(await shown(bytes, 'deck.ppt')).toEqual(['On 1/16/2026', '1/16/2026'])
    expect(await digest(bytes)).toBe(print)
  })

  test('a .ppt whose date has the time: the same document at another minute', async () => {
    const bytes = deck({ flags: 2, format: 8, info: summary(saved) })
    setSystemTime(new Date(2026, 0, 15, 12, 0, 1))
    const first = await slideXml((await convertCfb(bytes)).file)
    expect(first.match(/type="datetime9">.*?<a:t>2\/3\/2004 11:59:58 PM<\/a:t>/g)).toHaveLength(2)
    setSystemTime(new Date(2026, 0, 15, 12, 1, 2))
    expect(await slideXml((await convertCfb(bytes)).file)).toBe(first)
    expect((await shown(bytes, 'deck.ppt'))[1]).toBe('1/15/2026 12:01:02 PM')
  })

  test('a .ppt that does not say when it was saved, or whose summary is damaged: the field is empty, the date is shown', async () => {
    setSystemTime(new Date(2026, 0, 15, 12))
    const info = summary(saved)
    info.set([0xff, 0xff, 0xff, 0x7f], 68)
    // (a property set that ends before the date, one longer than its stream)
    const [short, long] = [32, 4000].map((size) => {
      const b = summary(saved)
      new DataView(b.buffer).setUint32(48, size, true)
      return b
    })
    for (const bytes of [deck({ flags: 2 }), deck({ flags: 2, info }), deck({ flags: 2, info: short }), deck({ flags: 2, info: long }), deck({ flags: 2, info: new Uint8Array(10) }), deck({ flags: 2, info: summary(-11644473600000) })]) {
      expect((await slideXml((await convertCfb(bytes)).file)).match(/type="datetime1">.*?<a:t><\/a:t><\/a:fld>/g)).toHaveLength(2)
      expect(await shown(bytes, 'deck.ppt')).toEqual(['On 1/15/2026', '1/15/2026'])
    }
  })

  test('a .ppt whose master has a text in place of the date field; a fixed date stays text', async () => {
    setSystemTime(new Date(2026, 0, 15, 12))
    const auto = deck({ flags: 2, info: summary(saved), ownText: true })
    expect((await shown(auto, 'deck.ppt'))[1]).toBe('1/15/2026')
    expect(await slideXml((await convertCfb(auto)).file)).not.toContain('2026')
    for (const ownText of [false, true]) {
      const fixed = deck({ flags: 4, date: 'May 2004', ownText })
      expect((await shown(fixed, 'deck.ppt'))[1]).toBe('May 2004')
      expect(await slideXml((await convertCfb(fixed)).file)).toContain('<a:t>May 2004</a:t></a:r>')
    }
  })

  test('the date a compound file was last saved reads the same in every time zone', () => {
    const d = savedDate(Cfb.open(deck({ flags: 2, info: summary(saved) })))!
    expect(dateText(8, d)).toBe('2/3/2004 11:59:58 PM')
    // (100 ns before midnight is still the day before)
    const late = summary(Date.UTC(2004, 1, 4))
    const v = new DataView(late.buffer)
    v.setBigUint64(84, v.getBigUint64(84, true) - 1n, true)
    expect(dateText(8, savedDate(Cfb.open(deck({ flags: 2, info: late })))!)).toBe('2/3/2004 11:59:59 PM')
    expect(savedDate(Cfb.open(deck({ flags: 2 })))).toBeUndefined()
  })

  test('an .odp: a current date is a field, a fixed one text', async () => {
    const src = odp(AUTO, { saved: '2024-11-05T10:00:00' })
    setSystemTime(new Date(2026, 0, 15, 12))
    const first = await slideXml((await convertFlatOdf(new TextEncoder().encode(src))).file)
    expect(first).toMatch(/type="datetime1">.*?<a:t>11\/5\/2024<\/a:t><\/a:fld>/)
    expect(await shown(src, 'deck.fodp')).toEqual(['1/15/2026'])
    const print = await digest(src)
    setSystemTime(new Date(2026, 0, 16, 12))
    expect(await digest(src)).toBe(print)
    expect(await shown(src, 'deck.fodp')).toEqual(['1/16/2026'])
    // no date in the file; the date in the language of its text
    expect(await shown(odp(AUTO), 'deck.fodp')).toEqual(['1/16/2026'])
    expect(await shown(odp(AUTO, { lang: 'de-DE' }), 'deck.fodp')).toEqual(['16.01.2026'])
    expect(await shown(odp(AUTO, { lang: 'zxx' }), 'deck.fodp')).toEqual(['1/16/2026'])
    const fixed = odp('<presentation:date-time-decl presentation:name="d" presentation:source="fixed">12/24/2020</presentation:date-time-decl>')
    expect(await shown(fixed, 'deck.fodp')).toEqual(['12/24/2020'])
    expect(await slideXml((await convertFlatOdf(new TextEncoder().encode(fixed))).file)).not.toContain('<a:fld')
  })

  test('the text beside a date can be edited: the field stays, and its date stays out of the file', async () => {
    setSystemTime(new Date(2026, 0, 15, 12))
    const engine = new Engine(() => {})
    await engine.open(new Blob([deck({ flags: 2, info: summary(saved) })]), { name: 'deck.ppt' })
    const slide = (await engine.call('pptx.slide', [0])) as SlideModel
    const el = slide.els.find((e) => e.t === 'shape' && e.text?.paras[0].runs[0]?.text === 'On ')! as Extract<SlideModel['els'][number], { t: 'shape' }>
    const [a, date] = el.text!.paras[0].runs
    await engine.call('pptx.setText', [0, el.sid, [{ k: 0, runs: [{ text: 'Shown on ', src: a.src }, { text: '', src: date.src, fld: true }] }]])
    expect(texts((await engine.call('pptx.slide', [0])) as SlideModel)[0]).toBe('Shown on 1/15/2026')
    const xml = await slideXml((await engine.call('save', [])) as Blob)
    expect(xml).toContain('Shown on ')
    expect(xml.match(/<a:t>2\/3\/2004<\/a:t>/g)).toHaveLength(2)
    expect(xml).not.toContain('2026')
  })

  test('a date in a title and in the notes, also of a PPTX file', async () => {
    const b = new PptBuilder()
    const m = defaultMaster()
    b.master(m)
    const date = [{ runs: [{ text: 'As of ' }, { text: '*', field: 'date' as const }] }]
    b.slide({
      layout: 7,
      shapes: [shape({ spt: 1, at: [432, 173, 4896, 720], ph: [13, 0], master: m.ph.title, text: { type: TX.title, paras: date } })],
      notes: { type: TX.notes, paras: date },
    })
    setSystemTime(new Date(2026, 0, 15, 12))
    const { file } = await convertCfb(b.build())
    for (const [bytes, name] of [[new Uint8Array(await file.arrayBuffer()), 'deck.pptx'], [b.build(), 'deck.ppt']] as const) {
      const engine = new Engine(() => {})
      await engine.open(new Blob([bytes as BlobPart]), { name })
      expect(await engine.call('pptx.titles', [])).toEqual(['As of 1/15/2026'])
      expect((await engine.call('pptx.slide', [0])) as SlideModel).toMatchObject({ title: 'As of 1/15/2026', notes: 'As of 1/15/2026' })
    }
  })

  test('two copies whose clocks differ edit the same text: one document', async () => {
    const bytes = deck({ flags: 2, info: summary(saved) })
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(new Blob([bytes]), { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
    }
    const until = async (ok: () => boolean) => {
      for (let i = 0; i < 400 && !ok(); i++) await new Promise((r) => setTimeout(r, 5))
      expect(ok()).toBe(true)
    }
    // (each types into the text as it sees it: one on the 9th, the other on the 10th, whose text is longer)
    const edit = async (c: DocumentClient, day: number, word: string) => {
      setSystemTime(new Date(2026, 0, day, 12))
      const slide = await c.call('pptx.slide', 0)
      const el = slide.els.find((e) => e.t === 'shape' && e.text?.paras[0].runs[0]?.text.includes('On ')) as Extract<SlideModel['els'][number], { t: 'shape' }>
      const [t, date] = el.text!.paras[0].runs
      expect(date.text).toBe(`1/${day}/2026`)
      await c.call('pptx.setText', 0, el.sid!, [{ k: 0, runs: [{ text: word + t.text, src: t.src }, { text: '', src: date.src, fld: true }] }])
    }
    setSystemTime(new Date(2026, 0, 9, 12))
    const a = await join('a')
    setSystemTime(new Date(2026, 0, 10, 12))
    const b = await join('b')
    await until(() => a.collab.status === 'live' && b.collab.status === 'live')
    await Promise.all([edit(a.client, 9, 'A: '), edit(b.client, 10, 'B: ')])
    await until(() => [a, b].every((x) => x.collab.session.rev === 2 && !x.collab.session.pending))
    const [da, db] = [await a.client.direct('collab.digest'), await b.client.direct('collab.digest')]
    expect(da).toMatch(/^[0-9a-f]{16}$/)
    expect(db).toBe(da)
    const xml = await slideXml(await a.client.call('save'))
    expect(xml).toMatch(/[AB]: /)
    expect(xml).not.toContain('2026')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('the formats, in English; the short date in other languages, else the text in the file', () => {
    const d = new Date(2026, 2, 4, 15, 6, 7)
    expect(Array.from({ length: 13 }, (_, i) => dateFieldText(`datetime${i + 1}`, 'en-US', d))).toEqual([
      '3/4/2026', 'Wednesday, March 04, 2026', '4 March 2026', 'March 4, 2026', '4-Mar-26', 'March 26', 'Mar-26',
      '3/4/2026 3:06 PM', '3/4/2026 3:06:07 PM', '15:06', '15:06:07', '3:06 PM', '3:06:07 PM',
    ])
    expect(dateFieldText('datetime1', 'de-DE', d)).toBe('04.03.2026')
    expect(dateFieldText('datetime1', 'en-GB', d)).toBe('04/03/2026')
    // (late in the evening in Berlin: the day there)
    expect(dateFieldText('datetime1', 'de-DE', inTimeZone(new Date('2026-03-04T23:30:00Z'), 'Europe/Berlin'))).toBe('05.03.2026')
    for (const [type, lang] of [['datetime2', 'de-DE'], ['datetime1', 'not a language'], ['datetime1', 'zxx'], ['datetime1', undefined], ['datetime2', undefined], ['datetime14', 'en-US'], ['datetime0', 'en-US'], ['datetimeFigureOut', 'en-US'], ['slidenum', 'en-US'], [undefined, 'en-US']] as const) {
      expect(dateFieldText(type, lang, d)).toBeUndefined()
    }
  })

  test('a PDF of slides says the date of the time zone asked for', async () => {
    setSystemTime(new Date('2026-01-15T12:00:00Z'))
    const engine = new Engine(() => {})
    await engine.open(new Blob([deck({ flags: 2 })]), { name: 'deck.ppt' })
    const text = async (timeZone: string) => {
      const { pages } = (await engine.call('pages', [{ timeZone }])) as { pages: unknown[] }
      return JSON.stringify(pages)
    }
    const [west, east] = [await text('Pacific/Pago_Pago'), await text('Pacific/Kiritimati')]
    expect([west.includes('1/15/2026'), west.includes('1/16/2026')]).toEqual([true, false])
    expect([east.includes('1/15/2026'), east.includes('1/16/2026')]).toEqual([false, true])
  })
})
