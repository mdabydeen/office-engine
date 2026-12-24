import { beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { docxParas, openFile, paraText, SAMPLES, useBrowser, viewer, type Params, type Viewer } from './harness'
import { encryptAgile, encryptStandard } from '../test/encrypt'

useBrowser()

const PASSWORD = 'Grüße 123'
const sample = (name: string) => new Uint8Array(readFileSync(`${SAMPLES}/${name}`))
const files: Record<string, Uint8Array> = {}
beforeAll(() => {
  files['plan.docx'] = encryptAgile(sample('sample.docx'), PASSWORD)
  files['sales.xlsx'] = encryptStandard(sample('sample.xlsx'), PASSWORD)
  files['deck.pptx'] = encryptAgile(sample('sample.pptx'), PASSWORD)
  // (seconds to check its password)
  files['slow.xlsx'] = encryptAgile(sample('sample.xlsx'), PASSWORD, { spinCount: 2_000_000 })
})

/** the viewer on a protected file, at its dialog */
async function locked(name: string, params: Params = {}) {
  const v = await viewer({ src: `locked/${name}`, controller: 1, ...params }, { wait: false, setup: (v) => v.page.route('**/locked/*', (r) => r.fulfill({ body: Buffer.from(files[r.request().url().split('/').pop()!]) })) })
  await dialog(v).waitFor()
  return v
}
const dialog = (v: Viewer) => v.page.locator('.de-dialog')
const heading = (v: Viewer) => v.page.locator('.de-dialog-title').innerText()
const field = (v: Viewer) => dialog(v).locator('input')
/** a password typed and entered; resolves once that dialog is gone (another may follow) */
async function enter(v: Viewer, password: string) {
  const el = await dialog(v).elementHandle()
  await field(v).fill(password)
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction((d) => !d!.isConnected, el)
}
const chosen = (name: string) => ({ name, mimeType: '', buffer: Buffer.from(files[name]) })

describe('a protected file', () => {
  test('asks for its password, again after a wrong one, and opens with the right one', async () => {
    const v = await locked('plan.docx')
    expect(await heading(v)).toBe('This file is protected by a password.')
    expect(await field(v).getAttribute('type')).toBe('password')
    expect(await field(v).evaluate((el) => el === document.activeElement)).toBe(true)
    // not open yet, and no error either: the host hears of one only when the question is given up
    expect(await v.page.evaluate(() => window.__ctl.snapshot())).toMatchObject({ kind: null, loading: true })
    await enter(v, 'Not this one')
    await dialog(v).waitFor()
    expect(await heading(v)).toBe('That password is not this file’s: try again.')
    expect(await field(v).inputValue()).toBe('')
    expect(await v.events('error')).toEqual([])
    await enter(v, PASSWORD)
    await v.ready('docx')
    expect(await dialog(v).count()).toBe(0)
    expect(await v.pagesText()).toContain('Highlights')
    expect(await v.title()).toBe('plan.docx')
    expect(await v.events('load')).toMatchObject([{ kind: 'docx', name: 'plan.docx', encrypted: true }])
    expect(await v.events('error')).toEqual([])
    // the password is nowhere on the page, nor kept by it
    expect(await v.page.evaluate(() => document.documentElement.outerHTML + JSON.stringify({ ...localStorage, ...sessionStorage }) + location.href)).not.toContain(PASSWORD)
    expect(v.errors).toEqual([])
  })

  test('cancelled, it says that a password is needed; the host gets the code', async () => {
    const v = await locked('sales.xlsx')
    await v.page.keyboard.press('Escape')
    const error = v.page.locator('.de-error')
    await error.waitFor()
    expect(await error.innerText()).toContain('This file is protected by a password.')
    expect(await dialog(v).count()).toBe(0)
    // the same after a wrong one
    const w = await locked('sales.xlsx', { texts: 'de' })
    expect(await heading(w)).toBe('Diese Datei ist durch ein Kennwort geschützt.')
    await enter(w, 'x')
    await dialog(w).waitFor()
    expect(await heading(w)).toBe('Das Kennwort ist falsch. Versuchen Sie es erneut.')
    await dialog(w).getByText('Abbrechen').click()
    await w.page.locator('.de-error').waitFor()
    expect(await w.page.locator('.de-error').innerText()).toContain('Diese Datei ist durch ein Kennwort geschützt.')
    for (const x of [v, w]) expect(await x.events('error')).toMatchObject([{ code: 'password-required' }])
  })

  test('is saved without its password: said when it opens, after the save and in its details', async () => {
    const v = await locked('plan.docx', { editable: true, onSave: true })
    await enter(v, PASSWORD)
    await v.ready('docx')
    expect(await v.toast()).toBe('This file is protected by a password. What is saved from here has none.')
    await v.menu('Document details')
    await dialog(v).waitFor()
    expect(await dialog(v).innerText()).toContain('saved files have none')
    await v.page.keyboard.press('Escape')
    await v.selectText('Highlights', 'end')
    await v.page.keyboard.type(' of the year')
    const saved = await v.save()
    expect(saved.name).toBe('plan.docx')
    await v.page.locator('.de-toast', { hasText: 'Saved without a password' }).waitFor()
    expect((await openFile(saved.bytes)).info.encrypted).toBeUndefined()
    expect((await docxParas(saved.bytes)).map(paraText)).toContain('1. Highlights of the year')
  })

  test('a viewer that cannot save says nothing of saving', async () => {
    const v = await locked('deck.pptx', { allowSave: false })
    await enter(v, PASSWORD)
    await v.ready('pptx')
    expect(await v.page.locator('.de-toast').count()).toBe(0)
  })

  test('headless, and with the host’s own dialog', async () => {
    const v = await locked('sales.xlsx', { headless: true })
    await enter(v, PASSWORD)
    await v.ready('xlsx')
    const host = await viewer({ src: 'locked/sales.xlsx', components: true }, { wait: false, setup: (v) => v.page.route('**/locked/*', (r) => r.fulfill({ body: Buffer.from(files['sales.xlsx']) })) })
    const own = host.page.locator('[data-host-dialog]')
    await own.waitFor()
    await own.locator('input').fill(PASSWORD)
    await host.page.keyboard.press('Enter')
    await host.ready('xlsx')
  })
})

describe('a protected file and the document shown', () => {
  test('File → Open with unsaved changes asks before it replaces the document; cancelled, that one stays', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, controller: 1 })
    await v.selectText('Highlights', 'end')
    await v.page.keyboard.type(' kept')
    const open = async () => {
      await v.chooseFile(async () => {
        await v.menu('Open…')
      }, chosen('sales.xlsx'))
      await dialog(v).waitFor()
      // (unsaved changes are asked about first)
      await dialog(v).getByText('Continue').click()
      await v.page.locator('.de-dialog input[type=password]').waitFor()
    }
    await open()
    await v.page.keyboard.press('Escape')
    expect(await v.toast()).toBe('This file is protected by a password.')
    expect(await v.pagesText()).toContain('Highlights kept')
    expect(await v.events('error')).toEqual([])
    await open()
    await enter(v, PASSWORD)
    // asked for once: the password that opened it is the one it is shown with
    await v.waitEvent('load', 2)
    await v.ready('xlsx')
    expect(await dialog(v).count()).toBe(0)
    expect(await v.title()).toBe('sales.xlsx')
  })

  test('edits made while the file chosen is opened are not lost without a question', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, controller: 1 })
    await v.selectText('Highlights', 'end')
    await v.page.keyboard.type(' one')
    const open = async () => {
      await v.chooseFile(async () => {
        await v.menu('Open…')
      }, chosen('slow.xlsx'))
      await dialog(v).getByText('Continue').click()
      await v.page.locator('.de-dialog input[type=password]').waitFor()
      await enter(v, PASSWORD)
      // the document is still there to be edited
      await v.selectText('Highlights', 'end')
      await v.page.keyboard.type(' two')
      await dialog(v).getByText('Continue').waitFor()
    }
    await open()
    await dialog(v).getByText('Cancel').click()
    expect(await v.pagesText()).toContain('Highlights two one')
    expect(await v.events('load')).toHaveLength(1)
    await open()
    await dialog(v).getByText('Continue').click()
    await v.waitEvent('load', 2)
    await v.ready('xlsx')
  })

  test('a source saved and edited again while the file chosen is opened is unsaved again', async () => {
    const v = await viewer({ src: 'samples/sample.md', editable: true, onSave: true })
    await v.page.getByTestId('de-code-toggle').click()
    const input = v.page.getByTestId('de-source-input')
    await input.fill('# One\n')
    await v.chooseFile(async () => {
      await v.menu('Open…')
    }, chosen('slow.xlsx'))
    await dialog(v).getByText('Continue').click()
    await v.page.locator('.de-dialog input[type=password]').waitFor()
    await enter(v, PASSWORD)
    await v.save()
    // (typed on without a pause: the document is not built again from it before the file is open)
    for (let i = 0; i < 300 && !(await dialog(v).count()) && (await input.count()); i++) {
      await input.pressSequentially('x').catch(() => {})
      await v.page.waitForTimeout(30)
    }
    await dialog(v).getByText('Cancel').click()
    expect(await input.inputValue()).toContain('xxx')
  })

  test('another file passed while it is asked whether to lose the edits: the question goes with the document', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, controller: 1 })
    await v.selectText('Highlights', 'end')
    await v.page.keyboard.type(' one')
    await v.chooseFile(async () => {
      await v.menu('Open…')
    }, chosen('slow.xlsx'))
    await dialog(v).getByText('Continue').click()
    await v.page.locator('.de-dialog input[type=password]').waitFor()
    await enter(v, PASSWORD)
    await v.selectText('Highlights', 'end')
    await v.page.keyboard.type(' two')
    await dialog(v).getByText('Continue').waitFor()
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pptx' }))
    await v.ready('pptx')
    expect(await dialog(v).count()).toBe(0)
  })

  test('cancelled, and another file passed with another onError: that one hears nothing of the first', async () => {
    const v = await locked('plan.docx')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-error').waitFor()
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.xlsx', onError: (e) => void window.__events.push({ type: 'other', message: e.message }) }))
    await v.waitEvent('load')
    expect(await v.events('error')).toHaveLength(1)
    expect(await v.events('other')).toEqual([])
  })

  test('useDocument: a password the host takes back is not used again', async () => {
    const v = await viewer({ src: 'samples/sample.docx' }, { setup: (v) => v.page.route('**/locked/*', (r) => r.fulfill({ body: Buffer.from(files['sales.xlsx']) })) })
    await v.page.evaluate((password) => window.__hook('locked/sales.xlsx', { password }), PASSWORD)
    await v.waitEvent('hook')
    await v.page.evaluate(() => window.__hook('locked/sales.xlsx', {}))
    await v.waitEvent('hook', 2)
    expect(await v.events('hook')).toMatchObject([{ kind: 'xlsx' }, { code: 'password-required' }])
    // one typed in place of the host's wrong one is used again, however often the file is opened again
    for (const [n, typed] of [[1, PASSWORD], [2], [3]] as const) {
      await v.page.evaluate(([n, typed]) => window.__hook('locked/sales.xlsx', { password: 'wrong', headers: { 'X-Token': String(n) } }, typed), [n, typed] as const)
      await v.waitEvent('hook', 2 + n)
    }
    expect((await v.events('hook')).slice(2)).toMatchObject([{ kind: 'xlsx' }, { kind: 'xlsx' }, { kind: 'xlsx' }])
  })

  test('another file passed while it asks: the question goes with the file', async () => {
    const v = await locked('plan.docx')
    await field(v).fill('typed for the first')
    await v.page.evaluate(() => window.__setProps({ src: 'locked/deck.pptx' }))
    await v.page.waitForFunction(() => document.querySelector<HTMLInputElement>('.de-dialog input')?.value === '')
    await enter(v, PASSWORD)
    await v.ready('pptx')
    // and to a file that is not protected
    await v.page.evaluate(() => window.__setProps({ src: 'locked/plan.docx' }))
    await dialog(v).waitFor()
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.docx' }))
    await v.waitEvent('load', 2)
    expect(await dialog(v).count()).toBe(0)
    expect(await v.events('error')).toEqual([])
  })

  test('the same file opened again (other headers) does not ask again; as bytes, it can be opened again', async () => {
    const v = await locked('plan.docx')
    await enter(v, PASSWORD)
    await v.ready('docx')
    await v.page.evaluate(() => window.__setProps({ headers: { 'X-Token': '2' } }))
    await v.waitEvent('load', 2)
    expect(await dialog(v).count()).toBe(0)
    // an ArrayBuffer moves to the worker that reads it: the second try needs it too
    await v.page.evaluate(async () => window.__setProps({ src: await (await fetch('locked/deck.pptx')).arrayBuffer(), name: 'deck.pptx' }))
    await dialog(v).waitFor()
    await enter(v, PASSWORD)
    await v.waitEvent('load', 3)
    await v.ready('pptx')
    expect(await v.events('error')).toEqual([])
  })

  test('protection no password opens here is an error, not a question', async () => {
    // a compound file with an encryption this engine does not read (extensible: version 4.3)
    const file = Buffer.from(encryptAgile(sample('sample.docx'), PASSWORD))
    const info = file.indexOf(Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]))
    file[info + 2] = 3
    const v = await viewer({ src: 'locked/other.docx' }, { wait: false, setup: (v) => v.page.route('**/locked/*', (r) => r.fulfill({ body: file })) })
    await v.page.locator('.de-error').waitFor()
    expect(await v.page.locator('.de-error').innerText()).toContain('password-protected')
    expect(await dialog(v).count()).toBe(0)
    expect((await v.events('error'))[0].code).toBeUndefined()
  })
})
