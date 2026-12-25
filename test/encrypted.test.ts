/**
 * Office files with a password to open (src/core/crypto/office.ts): files of other programs (test/fixtures/encrypted),
 * files encrypted here with node:crypto (test/encrypt.ts), and damaged and hostile ones.
 */
import { describe, expect, test } from 'bun:test'
import { createHash, randomBytes } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { decryptPackage } from '../src/core/crypto/office'
import { PASSWORD_MESSAGE, PasswordError } from '../src/core/filetype'
import { DocumentClient, type OpenOptions } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { writeCfb } from './cfb-writer'
import { agileInfo, encryptAgile, encryptedFile, encryptStandard, type AgileOptions } from './encrypt'

const fixture = (n: string) => new Uint8Array(readFileSync(`${import.meta.dir}/fixtures/encrypted/${n}`))
const sample = (n: string) => new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/${n}`))
const PASSWORD = 'Password1234_'
const small = (n: number) => new Uint8Array(randomBytes(n))

/**
 * The worker's own code (worker.ts) on this thread, every message copied as between threads (Bun's test runner does not
 * survive real ones being ended; the browser tests open these files in one)
 */
async function workerHere(): Promise<() => Worker> {
  const scope = globalThis as unknown as { onmessage: ((e: { data: unknown }) => void) | null; postMessage: (m: unknown) => void }
  const was = { onmessage: scope.onmessage, postMessage: scope.postMessage }
  await import('../src/core/worker/worker')
  const handler = scope.onmessage!
  scope.onmessage = was.onmessage
  return () => {
    const worker = {
      onmessage: null as ((e: { data: unknown }) => void) | null,
      postMessage: (m: unknown) => handler({ data: structuredClone(m) }),
      terminate: () => void (scope.postMessage = was.postMessage),
    }
    scope.postMessage = (m) => worker.onmessage?.({ data: structuredClone(m) })
    return worker as unknown as Worker
  }
}

/** how an open fails: its code (undefined when it has none) and its message */
async function failure(open: Promise<unknown>): Promise<{ code?: string; message: string }> {
  const e = await open.then(
    () => {
      throw new Error('opened')
    },
    (e: Error & { code?: string }) => e,
  )
  expect(e).toBeInstanceOf(Error)
  return { code: e.code, message: e.message }
}
const REQUIRED = { code: 'password-required', message: PASSWORD_MESSAGE }
const WRONG = { code: 'wrong-password', message: 'The password is wrong: it does not open this file' }

describe('files of other programs', () => {
  test('agile (SHA-512 and SHA-1) and standard encryption open with their password, to the very bytes msoffcrypto-tool gives', async () => {
    for (const [name, sha256] of [
      ['agile-sha512-word.docx', '8c8212db6e624bfc69286e94d09b7e68c753ee86b6826e51427a33c841f133d1'],
      ['agile-sha1.xlsx', '4dd9dd0ccbfc7fb8769f1f3307830d3cc4c5042e32d619f4b2835fada89d13c6'],
      ['standard-aes128.docx', 'ca1c0ebb465553361b9034e696d4081df0a2d41918f820060325b3ca634eb69b'],
    ]) {
      const file = fixture(name)
      const before = file.slice()
      expect(createHash('sha256').update((await decryptPackage(file, PASSWORD))!).digest('hex'), name).toBe(sha256)
      // the file given is as it was: it is opened again with another password
      expect(file).toEqual(before)
      expect(await failure(decryptPackage(file, undefined)), name).toEqual(REQUIRED)
      expect(await failure(decryptPackage(file, 'password1234_')), name).toEqual(WRONG)
      expect(await failure(decryptPackage(file, '')), name).toEqual(WRONG)
    }
  })

  test('the document inside is shown, whatever the name says', async () => {
    const texts: string[] = []
    const engine = new Engine((event, data) => event === 'docx:blocks' && texts.push(JSON.stringify(data)))
    const info = await engine.open(fixture('agile-sha512-word.docx'), { name: 'report.doc', password: PASSWORD })
    expect(info).toMatchObject({ kind: 'docx', name: 'report.doc', size: 18432, encrypted: true })
    expect(info.converted).toBeUndefined()
    await engine.call('docx.start', [])
    expect(texts.join('')).toContain('Lorem ipsum')
  })
})

describe('files encrypted by the test encryptor', () => {
  const opens = async (file: Uint8Array, password: string, pkg: Uint8Array) => expect(Buffer.compare(Buffer.from((await decryptPackage(file, password))!), Buffer.from(pkg))).toBe(0)

  test('agile: every hash with every key size, salts of other sizes, a password key of another length', async () => {
    const pkg = small(9000)
    for (const hash of ['SHA1', 'SHA256', 'SHA384', 'SHA512']) for (const keyBits of [128, 192, 256]) await opens(encryptAgile(pkg, 'secret', { hash, keyBits }), 'secret', pkg)
    // (the spec writes SHA-1 with a hyphen)
    await opens(encryptAgile(pkg, 'secret', { hash: 'SHA-1' }), 'secret', pkg)
    for (const saltSize of [1, 8, 20, 300]) await opens(encryptAgile(pkg, 'secret', { saltSize }), 'secret', pkg)
    // the key of the integrity check as long as the salt, as the spec has it: past a block of the hash, its padding counts
    for (const hash of ['SHA1', 'SHA512']) for (const saltSize of [16, 20, 63, 65, 127, 129, 144, 300]) await opens(encryptAgile(pkg, 'secret', { hash, saltSize, hmacKeySize: saltSize }), 'secret', pkg)
    await opens(encryptAgile(pkg, 'secret', { keyBits: 256, passwordKeyBits: 128 }), 'secret', pkg)
    await opens(encryptAgile(pkg, 'secret', { hash: 'SHA1', keyBits: 128, passwordKeyBits: 256 }), 'secret', pkg)
    await opens(encryptAgile(pkg, 'secret', { spinCount: 0 }), 'secret', pkg)
  })

  test('standard: every key size, both versions', async () => {
    const pkg = small(9000)
    for (const keyBits of [128, 192, 256] as const) await opens(encryptStandard(pkg, 'secret', { keyBits }), 'secret', pkg)
    await opens(encryptStandard(pkg, 'secret', { major: 3 }), 'secret', pkg)
    expect(await failure(decryptPackage(encryptStandard(pkg, 'secret'), 'Secret'))).toEqual(WRONG)
    expect(await failure(decryptPackage(encryptStandard(pkg, 'secret'), undefined))).toEqual(REQUIRED)
  })

  test('packages of every length around a block and a segment', async () => {
    for (const n of [1, 15, 16, 17, 4095, 4096, 4097, 8192, 12_300]) {
      const pkg = small(n)
      await opens(encryptAgile(pkg, 'x', { spinCount: 1 }), 'x', pkg)
    }
    for (const n of [1, 16, 4097]) {
      const pkg = small(n)
      await opens(encryptStandard(pkg, 'x'), 'x', pkg)
    }
  })

  test('a package larger than what is worked through at once', async () => {
    // (4 MB at a time; the compound files of the tests end at 6.8 MB)
    const pkg = new Uint8Array(6_000_005).map((_, i) => (i * 31) ^ (i >> 12))
    await opens(encryptAgile(pkg, 'x', { spinCount: 1 }), 'x', pkg)
    await opens(encryptStandard(pkg, 'x'), 'x', pkg)
  })

  test('passwords in other scripts, with emoji, spaces and of any length', async () => {
    const pkg = small(100)
    for (const pw of ['Grüße', 'mật khẩu', '密码', 'пароль', '🔑 key', ' leading and trailing ', 'x'.repeat(255), 'é', 'e\u0301', '\ud800']) {
      const file = encryptAgile(pkg, pw, { spinCount: 10 })
      // (a lone surrogate is no text node:crypto takes: the bytes differ, and it is a wrong password, not a crash)
      if (pw === '\ud800') await decryptPackage(file, pw).catch((e) => expect(e.code).toBe('wrong-password'))
      else await opens(file, pw, pkg)
      expect((await failure(decryptPackage(file, pw + ' '))).code).toBe('wrong-password')
    }
    // é as one character is not é as two: Office does not make them one
    expect((await failure(decryptPackage(encryptAgile(pkg, 'é', { spinCount: 10 }), 'e\u0301'))).code).toBe('wrong-password')
  })

  test('the descriptor may hold keys for certificates too, and may leave out the integrity check', async () => {
    const pkg = small(5000)
    const cert = '<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><c:encryptedKey xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate" encryptedKeyValue="AAAA" X509Certificate="AAAA" certVerifier="AAAA"/></keyEncryptor>'
    await opens(encryptAgile(pkg, 'x', { descriptor: (s) => s.replace('<keyEncryptors>', `<keyEncryptors>${cert}`) }), 'x', pkg)
    await opens(encryptAgile(pkg, 'x', { integrity: false }), 'x', pkg)
    // for certificates only: no password opens it, none is asked for
    const only = encryptAgile(pkg, 'x', { descriptor: (s) => s.replace(/<keyEncryptors>.*<\/keyEncryptors>/, `<keyEncryptors>${cert}</keyEncryptors>`) })
    for (const pw of [undefined, 'x']) expect(await failure(decryptPackage(only, pw))).toEqual({ code: undefined, message: PASSWORD_MESSAGE })
  })
})

describe('opening', () => {
  const FILES = [['sample.docx', 'docx'], ['sample.xlsx', 'xlsx'], ['sample.pptx', 'pptx']] as const

  test('.docx, .xlsx and .pptx open with the password; what is saved has none', async () => {
    for (const [name, kind] of FILES) {
      const file = encryptAgile(sample(name), 'secret')
      const doc = await DocumentClient.open(new Blob([file]), { name, password: 'secret', worker: false })
      expect(doc.info).toMatchObject({ kind, name, size: file.length, encrypted: true })
      if (kind === 'docx') await doc.call('docx.start')
      const saved = await doc.call('save')
      const again = await DocumentClient.open(saved, { name, worker: false })
      expect(again.kind).toBe(kind)
      expect(again.info.encrypted).toBeUndefined()
    }
  })

  test('a password given for a file that needs none changes nothing', async () => {
    for (const name of ['sample.docx', 'sample.doc', 'sample.csv', 'sample.pdf']) {
      const doc = await DocumentClient.open(sample(name), { name, password: 'secret', worker: false })
      expect(doc.info.encrypted).toBeUndefined()
    }
  })

  test('the code and the message are the same from a worker as on this thread', async () => {
    const file = encryptAgile(sample('sample.docx'), 'secret')
    for (const w of [false, await workerHere()] as OpenOptions['worker'][]) {
      const open = (password?: string) => DocumentClient.open(file, { name: 'a.docx', worker: w, ...(password === undefined ? {} : { password }) })
      expect(await failure(open())).toEqual(REQUIRED)
      expect(await failure(open('Not This One'))).toEqual(WRONG)
      await open().catch((e) => expect(e).toBeInstanceOf(PasswordError))
      const doc = await open('secret')
      expect(doc.info.encrypted).toBe(true)
      doc.destroy()
      // any other error has no code
      expect((await failure(DocumentClient.open(new Uint8Array(0), { worker: w }))).code).toBeUndefined()
    }
  })

  test('an open given up while the password is hashed ends, also without a worker', async () => {
    const slow = encryptAgile(small(100), 'secret', { spinCount: 1, descriptor: (s) => s.replace('spinCount="1"', 'spinCount="10000000"') })
    const stop = new AbortController()
    const opening = failure(DocumentClient.open(slow, { password: 'secret', worker: false, signal: stop.signal }))
    const start = performance.now()
    // (the hashing lets the thread do this)
    setTimeout(() => stop.abort(), 20)
    expect((await opening).code).toBeUndefined()
    expect(performance.now() - start).toBeLessThan(5000)
  })
})

describe('protection no password typed here opens', () => {
  const NO_CODE = { code: undefined, message: PASSWORD_MESSAGE }

  test('another provider (extensible), rights management, ciphers and hashes Office does not write: protected, and no password asked for', async () => {
    const pkg = small(100)
    const files: Record<string, Uint8Array> = {
      extensible33: encryptedFile(Uint8Array.of(3, 0, 3, 0, ...small(60)), small(200)),
      extensible43: encryptedFile(Uint8Array.of(4, 0, 3, 0, ...small(60)), small(200)),
      irm: writeCfb({ EncryptedPackage: small(200), '\u0006DataSpaces/Version': small(20) }),
      rc4: encryptStandard(pkg, 'x', { info: (b) => patch(b, 20, 0x6801) }),
      external: encryptStandard(pkg, 'x', { info: (b) => patch(b, 12, 0x34) }),
    }
    const agile = (from: string | RegExp, to: string) => encryptAgile(pkg, 'x', { spinCount: 1, descriptor: (s) => replaced(s, from, to) })
    for (const c of ['RC4', 'DES', '3DES']) files[c] = agile(/cipherAlgorithm="AES"/g, `cipherAlgorithm="${c}"`)
    files.cfb = agile(/ChainingModeCBC/g, 'ChainingModeCFB')
    for (const h of ['MD5', 'WHIRLPOOL', 'constructor', '__proto__']) files[h] = agile(/hashAlgorithm="SHA512"/g, `hashAlgorithm="${h}"`)
    for (const [what, file] of Object.entries(files)) for (const pw of [undefined, 'x']) expect(await failure(decryptPackage(file, pw)), what).toEqual(NO_CODE)
  })

  test('.ppt with a password says what it said, with a password given too', async () => {
    const ppt = writeCfb({ 'PowerPoint Document': small(100), 'Current User': small(40), EncryptedSummary: new Uint8Array(8) })
    for (const password of [undefined, 'x']) expect(await failure(new Engine(() => {}).open(ppt, { name: 'a.ppt', password }))).toEqual({ code: undefined, message: 'Password-protected PowerPoint presentations are not supported' })
  })
})

/** `b` with the 32-bit number at `o` changed */
function patch(b: Uint8Array, o: number, v: number): Uint8Array {
  const out = b.slice()
  new DataView(out.buffer).setUint32(o, v, true)
  return out
}
function replaced(s: string, from: string | RegExp, to: string): string {
  const out = s.replace(from, to)
  if (out === s) throw new Error(`nothing to change: ${from}`)
  return out
}

describe('damaged and hostile files', () => {
  const pkg = small(9000)
  /** the error is the file's, whether a password was given or not, and it comes at once */
  const damagedAlways = async (file: Uint8Array, what: string) => {
    for (const pw of [undefined, 'secret']) {
      const start = performance.now()
      const f = await failure(decryptPackage(file, pw))
      expect(f.code, what).toBeUndefined()
      expect(f.message, what).toStartWith('The file is damaged: ')
      expect(performance.now() - start, what).toBeLessThan(1000)
    }
  }

  test('content changed after it was encrypted is a damaged file, not a wrong password', async () => {
    const flip = (at: (n: number) => number) => (b: Uint8Array) => {
      const out = b.slice()
      out[at(out.length)] ^= 1
      return out
    }
    // the first byte of the content, one in the middle, its last (padding), and the size field
    for (const at of [() => 8, (n: number) => n >> 1, (n: number) => n - 1, () => 0]) {
      const file = encryptAgile(pkg, 'secret', { tamper: flip(at) })
      expect(await failure(decryptPackage(file, 'secret'))).toEqual({ code: undefined, message: 'The file is damaged: its encrypted content was changed or cut short after it was saved (an incomplete download or copy?)' })
      // (the password is told first)
      expect((await failure(decryptPackage(file, 'other'))).code).toBe('wrong-password')
    }
    const mac = encryptAgile(pkg, 'secret', { descriptor: (s) => replaced(s, /encryptedHmacValue="...../, 'encryptedHmacValue="AAAAA') })
    expect((await failure(decryptPackage(mac, 'secret'))).message).toContain('changed or cut short')
  })

  test('a descriptor with sizes no such file has', async () => {
    const CASES: [string | RegExp, string][] = [
      ['spinCount="1"', 'spinCount="10000001"'],
      ['spinCount="1"', 'spinCount="4294967295"'],
      ['spinCount="1"', 'spinCount="99999999999999999999"'],
      ['spinCount="1"', 'spinCount="-1"'],
      ['spinCount="1"', 'spinCount="1e9"'],
      ['spinCount="1"', 'spinCount=""'],
      ['spinCount="1"', ''],
      [/saltSize="16"/g, 'saltSize="0"'],
      [/saltSize="16"/g, 'saltSize="17"'],
      [/saltSize="16"/g, 'saltSize="4294967295"'],
      [/blockSize="16"/g, 'blockSize="8"'],
      [/blockSize="16"/g, 'blockSize="4096"'],
      [/blockSize="16"/g, 'blockSize="0"'],
      [/keyBits="256"/g, 'keyBits="8"'],
      [/keyBits="256"/g, 'keyBits="200"'],
      [/keyBits="256"/g, 'keyBits="4294967288"'],
      [/hashSize="64"/g, 'hashSize="20"'],
      [/hashSize="64"/g, 'hashSize="65536"'],
      [/hashAlgorithm="SHA512"/g, 'hashAlgorithm="SHA256"'],
      [/hashAlgorithm="SHA512"/g, ''],
      [/saltValue="[^"]*"/g, 'saltValue=""'],
      [/saltValue="[^"]*"/g, 'saltValue="*not base64*"'],
      [/saltValue="[^"]*"/g, `saltValue="${'A'.repeat(200_000)}"`],
      [/encryptedVerifierHashInput="[^"]*"/, 'encryptedVerifierHashInput="AAAA"'],
      [/encryptedVerifierHashValue="[^"]*"/, 'encryptedVerifierHashValue="AAAAAAAAAAAAAAAAAAAAAA=="'],
      [/encryptedKeyValue="[^"]*"/, 'encryptedKeyValue="AAAAAAAAAAAAAAAAAAAAAA=="'],
      [/encryptedKeyValue="[^"]*"/, ''],
      [/encryptedHmacKey="[^"]*"/, 'encryptedHmacKey=""'],
      [/encryptedHmacValue="[^"]*"/, 'encryptedHmacValue="AAAAAAAAAAAAAAAAAAAAAA=="'],
      [/<keyData[^>]*>/, ''],
      [/<keyEncryptors>.*<\/keyEncryptors>/, ''],
      [/<p:encryptedKey[^>]*>/, ''],
      [/<\/?encryption/g, '<nothing'],
      [/<keyData.*/, ''],
      [/^.*$/s, ''],
      [/^.*$/s, 'not XML'],
      [/^.*$/s, '<a>'.repeat(5000)],
      [/^.*$/s, `<encryption>${' '.repeat(1024 * 1024)}</encryption>`],
    ]
    for (const [from, to] of CASES) await damagedAlways(encryptAgile(pkg, 'secret', { spinCount: 1, descriptor: (s) => replaced(s, from, to) }), `${from} → ${to.slice(0, 60)}`)
  })

  test('standard encryption with sizes no such file has', async () => {
    const at = 12 + 32 + ('Microsoft Enhanced RSA and AES Cryptographic Provider'.length + 1) * 2
    for (const [what, info] of Object.entries<(b: Uint8Array) => Uint8Array>({
      'no header': (b) => b.slice(0, 8),
      'header size 0': (b) => patch(b, 8, 0),
      'header size past the end': (b) => patch(b, 8, 0xffffffff),
      'verifier cut off': (b) => b.slice(0, -1),
      'key of 64 bits': (b) => patch(b, 28, 64),
      'key of another size than its cipher': (b) => patch(b, 28, 256),
      'salt size': (b) => patch(b, at, 0xffffffff),
      'verifier hash size': (b) => patch(b, at + 36, 0xffffffff),
    }))
      await damagedAlways(encryptStandard(pkg, 'secret', { info }), what)
  })

  test('a package said to be larger than the file, or empty', async () => {
    for (const encrypt of [encryptAgile, encryptStandard])
      for (const [what, tamper] of Object.entries<(b: Uint8Array) => Uint8Array>({
        'one block more': (b) => patch(b, 0, b.length + 8),
        '4 GB': (b) => patch(b, 0, 0xffffffff),
        '2^63': (b) => patch(b, 4, 0x80000000),
        'nothing': (b) => patch(b, 0, 0),
        'only the size': (b) => b.slice(0, 8),
        'less than the size': (b) => b.slice(0, 5),
        'empty stream': () => new Uint8Array(0),
        'cut short': (b) => b.slice(0, 5000),
      }))
        await damagedAlways(encrypt(pkg, 'secret', { tamper }), `${encrypt.name}: ${what}`)
  })

  test('cut off or changed anywhere, a file opens, or fails with an error in words', async () => {
    const doc = sample('sample.docx')
    const files = [encryptAgile(doc, 'secret', { spinCount: 1 }), encryptedFile(agileInfo('<encryption/>'), small(100))]
    let seed = 7
    const next = (n: number) => (seed = (seed * 1103515245 + 12345) % 2 ** 31) % n
    for (const file of files)
      for (let i = 0; i < 150; i++) {
        let bad: Uint8Array = file.slice()
        if (i % 3 === 0) bad = bad.subarray(0, 512 + next(bad.length - 512))
        // (the header, the directory and the descriptor are at the start and in the mini stream: changed most often)
        else for (let k = 0; k < 4; k++) bad[8 + next(i % 3 === 1 ? 6000 : bad.length - 8)] = next(256)
        // a spin count made high by a changed digit is legal, and slow: given up
        const engine = new Engine(() => {})
        const timer = setTimeout(() => engine.dispose(), 500)
        const e = await engine.open(new Blob([bad as BlobPart]), { name: 'a.docx', password: 'secret' }).then(() => null, (e: Error) => e)
        clearTimeout(timer)
        for (const bug of [RangeError, TypeError, SyntaxError]) expect(e, `${i}: ${e?.stack}`).not.toBeInstanceOf(bug)
      }
  })
})

describe('the password is not told', () => {
  test('in an error, an event or the opened document', async () => {
    const secret = 'correct horse battery staple'
    const events: unknown[] = []
    const logged: unknown[] = []
    const was = { log: console.log, warn: console.warn, error: console.error }
    console.log = console.warn = console.error = (...a: unknown[]) => void logged.push(a)
    try {
      const file = encryptAgile(sample('sample.xlsx'), secret)
      const engine = new Engine((event, data) => events.push([event, data]))
      const info = await engine.open(file, { name: 'a.xlsx', password: secret })
      const wrong = await failure(engine.open(encryptAgile(sample('sample.xlsx'), 'other'), { password: secret }))
      const broken: AgileOptions = { spinCount: 1, tamper: (b) => b.map((x, i) => (i > 100 ? x ^ 1 : x)) }
      const damaged = await failure(engine.open(encryptAgile(small(500), secret, broken), { password: secret }))
      expect(JSON.stringify([info, events, wrong, damaged, logged])).not.toContain(secret)
    } finally {
      Object.assign(console, was)
    }
  })

  test('nor kept by a document read from its address as it is shown', async () => {
    const secret = 'correct horse battery staple'
    const file = sample('sample.xlsx')
    const was = globalThis.fetch
    const asked: unknown[] = []
    globalThis.fetch = (async (_url: string, init: RequestInit) => {
      asked.push(init.headers, init.credentials)
      const [, from, to] = /bytes=(\d+)-(\d+)/.exec((init.headers as Record<string, string>).Range)!
      return new Response(file.slice(Number(from), Number(to) + 1), { status: 206, headers: { 'Content-Range': `bytes ${from}-${to}/${file.length}` } })
    }) as unknown as typeof fetch
    try {
      const client = await DocumentClient.open('https://files.test/a.xlsx', { worker: false, password: secret, headers: { 'X-Token': '1' }, credentials: 'include' })
      expect(client.kind).toBe('xlsx')
      // (what the address needs still goes with every request)
      expect(asked).toContainEqual(expect.objectContaining({ 'X-Token': '1' }))
      expect(asked).toContain('include')
      expect(Bun.inspect(client, { depth: 20 })).toContain('X-Token')
      expect(Bun.inspect(client, { depth: 20 })).not.toContain(secret)
      client.destroy()
    } finally {
      globalThis.fetch = was
    }
  })
})
