import { describe, expect, test } from 'bun:test'
import { blankPptx, parasToDocx, rowsToXlsx, textToParas } from '../src/core/convert'
import { imageLoader } from '../src/core/draw/image'
import { openIwork } from '../src/core/iwork'
import { convertCfb, convertOdfZip, convertRtf } from '../src/core/legacy'
import { OoxmlPack, Part, xlsxPack } from '../src/core/ooxml'
import { BufferSource } from '../src/core/source'
import { visioToPptx } from '../src/core/visio/convert'
import { ZipArchive } from '../src/core/zip'
import { shape, STYLE, VisioBuilder } from './visio-builder'

const TYPES = '[Content_Types].xml'
const unzip = async (b: Blob | Uint8Array<ArrayBuffer>) => ZipArchive.open(new BufferSource(b instanceof Blob ? new Uint8Array(await b.arrayBuffer()) : b))
/** the parts `[Content_Types].xml` lists, in its order: numbers left out, and one name for a run of the same */
async function listed(zip: ZipArchive): Promise<string> {
  const names = [...(await zip.text(TYPES)).matchAll(/PartName="\/(?:word|xl|ppt)\/([^"]*)"/g)].map((m) => m[1].replace(/^.*\//, '').replace(/\d*\.xml$/, ''))
  return names.filter((n, i) => n !== names[i - 1]).join(' ')
}
const sample = async (path: string) => new Uint8Array(await Bun.file(new URL(`../${path}`, import.meta.url)).arrayBuffer())

describe('OoxmlPack', () => {
  test('the package opens with its content types and root relationships; the main part is listed first, declared parts next', async () => {
    const pack = new OoxmlPack('ppt/presentation.xml', 'application/x.presentation')
    pack.declare('ppt/theme/theme1.xml', 'application/theme+xml')
    const slide = new Part('ppt/slides/slide1.xml')
    const main = new Part('ppt/presentation.xml')
    main.rel('slide', 'slides/slide1.xml')
    pack.addPart(slide, '<slide/>', 'application/slide+xml')
    pack.add('ppt/theme/theme1.xml', '<theme/>')
    pack.addMedia('ppt/media/image1.PNG', new Uint8Array([1]))
    pack.addMedia('ppt/media/image2.png', new Uint8Array([2]))
    pack.addMain(main, '<main/>')
    const zip = await unzip(await pack.pack())
    expect(zip.list().map((e) => e.name)).toEqual([
      TYPES, '_rels/.rels', 'ppt/slides/slide1.xml', 'ppt/theme/theme1.xml', 'ppt/media/image1.PNG', 'ppt/media/image2.png', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels',
    ])
    expect((await zip.text(TYPES)).replace(/^.*?ContentType="application\/xml"\/>/s, '')).toBe(
      '<Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/ppt/presentation.xml" ContentType="application/x.presentation.main+xml"/>' +
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/theme+xml"/>' +
        '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/slide+xml"/></Types>',
    )
    expect(await zip.text('_rels/.rels')).toContain('Target="ppt/presentation.xml"')
  })

  test('content types of pictures: metafiles, QuickDraw and TIFF by their type, an unknown extension as binary data', async () => {
    const pack = xlsxPack(0)
    for (const ext of ['pict', 'emf', 'wmf', 'tiff', 'xyz']) pack.addMedia(`word/media/a.${ext}`, new Uint8Array([1]))
    const xml = await (await unzip(await pack.pack())).text(TYPES)
    expect([...xml.matchAll(/Extension="(\w+)" ContentType="([^"]*)"/g)].slice(2).map((m) => `${m[1]} ${m[2]}`)).toEqual([
      'pict image/pict', 'emf image/x-emf', 'wmf image/x-wmf', 'tiff image/tiff', 'xyz application/octet-stream',
    ])
  })

  test('addWebMedia (Keynote, Pages, Visio): only the pictures a browser shows by their type', async () => {
    const pack = xlsxPack(0)
    for (const ext of ['PNG', 'jpe', 'ico', 'tif', 'emf', 'pict', 'vml']) pack.addWebMedia(`ppt/media/a.${ext}`, new Uint8Array([1]))
    const xml = await (await unzip(await pack.pack())).text(TYPES)
    expect([...xml.matchAll(/Extension="(\w+)" ContentType="([^"]*)"/g)].slice(2).map((m) => `${m[1]} ${m[2]}`)).toEqual([
      'png image/png', 'jpe image/jpeg', 'ico image/x-icon', ...['tif', 'emf', 'pict', 'vml'].map((e) => `${e} application/octet-stream`),
    ])
  })

  test('relationships: `rel` gives a target one id, `addRel` a new one each time', () => {
    const part = new Part('xl/worksheets/sheet1.xml')
    expect([part.rel('image', 'a'), part.rel('image', 'a'), part.addRel('image', 'a'), part.rel('image', 'a'), part.rel('image', 'b')]).toEqual(['rId1', 'rId1', 'rId2', 'rId1', 'rId3'])
  })
})

// A document's fingerprint is made of the bytes of its parts, `[Content_Types].xml` among them: the same file converted by
// another version of the engine has to give the same bytes, so the order of its list is not free to change.
describe('the parts a converter lists in [Content_Types].xml keep their order', () => {
  test.each([
    ['doc', 'document header footer footnotes styles numbering settings fontTable', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.doc'))).file)],
    ['rtf', 'document styles numbering settings footnotes header footer', async () => unzip((await convertRtf(await sample('test/fixtures/legacy/sample.rtf'))).file)],
    ['odt', 'document styles settings numbering footnotes header footer', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.odt'))))!.file)],
    ['xls', 'workbook styles sharedStrings sheet', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.xls'))).file)],
    ['ods', 'workbook styles sharedStrings sheet comments', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.ods'))))!.file)],
    ['ppt', 'presentation slide comment slide slideMaster theme slideMaster theme slideLayout theme notesMaster notesSlide commentAuthors', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.ppt'))).file)],
    ['odp', 'presentation slideLayout slide slideLayout slide theme slideMaster theme notesMaster notesSlide', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.odp'))))!.file)],
    ['pages', 'document styles numbering header footer', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.pages')))).zip],
    ['numbers', 'workbook styles sharedStrings sheet', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.numbers')))).zip],
    ['key', 'presentation slideMaster theme slideLayout slide', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.key')))).zip],
    ['vsdx', 'presentation slideMaster slideLayout theme slide', async () => unzip(await visioToPptx(await unzip(await sample('playground/public/samples/sample.vsdx'))))],
    ['csv', 'workbook sheet styles', async () => unzip(await rowsToXlsx([['a', 'b']]))],
    ['txt', 'document styles numbering', async () => unzip(await parasToDocx(textToParas('text')))],
    ['blank presentation', 'presentation slideMaster slideLayout slide theme', async () => unzip(await blankPptx())],
  ])('%s', async (_, order, convert) => {
    expect(await listed(await convert())).toBe(order)
  })
})

test('a metafile in a Visio drawing is listed as binary data, a PNG picture as one', async () => {
  const b = new VisioBuilder()
  b.image('a.emf', new Uint8Array([1, 2, 3]))
  b.image('b.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47]))
  const pic = (id: number, rel: string) => shape({ id, type: 'Foreign', style: STYLE.NORMAL, box: [id, 3, 1, 1], foreign: rel })
  b.page('Page-1', pic(1, 'rId1') + pic(2, 'rId2'), { images: ['a.emf', 'b.png'] })
  const xml = await (await unzip(await visioToPptx(await unzip(await b.zip())))).text(TYPES)
  expect(xml).toContain('<Default Extension="emf" ContentType="application/octet-stream"/><Default Extension="png" ContentType="image/png"/>')
})

test('imageLoader: a picture is read once; one that cannot be read is null, with a warning in words whatever was thrown', async () => {
  const warnings: string[] = []
  const thrown: Record<string, unknown> = { error: new Error('gone'), like: { message: 'bad CRC' }, text: 'no', none: undefined, bare: Object.create(null) }
  let reads = 0
  const load = imageLoader(
    async (name) => {
      reads++
      if (name in thrown) throw thrown[name]
      return name === 'missing' ? null : new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    },
    (w) => warnings.push(w.replace('A picture could not be read: ', '')),
  )
  expect(await load('a.png')).toMatchObject({ type: 'image/png', key: 'a.png' })
  expect(await load('a.png')).toBe(await load('a.png'))
  expect(reads).toBe(1)
  expect(await load('missing')).toBeNull()
  for (const name of Object.keys(thrown)) expect(await load(name)).toBeNull()
  expect(warnings).toEqual(['gone', 'bad CRC', 'no', 'undefined', 'an error'])
})
