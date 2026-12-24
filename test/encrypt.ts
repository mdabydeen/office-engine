/**
 * Test helper: encrypts an Office package with a password as Office does ([MS-OFFCRYPTO] 2.3.4), for the engine to
 * open. The ciphers and hashes are node:crypto's, not the engine's own, so a mistake in those is not made twice; that
 * the files are what Office means is checked against files of other programs (test/fixtures/encrypted) and, by hand,
 * with msoffcrypto-tool (docs/development.md).
 */
import { createCipheriv, createHash, createHmac, randomBytes } from 'node:crypto'
import { writeCfb } from './cfb-writer'

type Bytes = Uint8Array
const cat = (...parts: Bytes[]) => new Uint8Array(Buffer.concat(parts))
const u32 = (...n: number[]) => new Uint8Array(Uint32Array.from(n).buffer)
const utf16 = (s: string) => new Uint8Array(Buffer.from(s, 'utf16le'))
const b64 = (b: Bytes) => Buffer.from(b).toString('base64')
const padded = (b: Bytes, fill = 0) => cat(b, new Uint8Array((16 - (b.length % 16)) % 16).fill(fill))
const fit = (b: Bytes, n: number) => cat(b.subarray(0, n), new Uint8Array(Math.max(0, n - b.length)).fill(0x36))

function aes(mode: 'cbc' | 'ecb', key: Bytes, iv: Bytes | null, data: Bytes): Bytes {
  const c = createCipheriv(`aes-${key.length * 8}-${mode}`, key, iv)
  c.setAutoPadding(false)
  return cat(c.update(data), c.final())
}

/** the stream: the size of the package, then its bytes encrypted */
const sized = (size: number, data: Bytes) => cat(u32(size % 2 ** 32, Math.floor(size / 2 ** 32)), data)

export interface AgileOptions {
  /** as the descriptor names it: SHA1, SHA256, SHA384, SHA512 */
  hash?: string
  keyBits?: number
  /** the key of the password, when it is not as long as the package's */
  passwordKeyBits?: number
  spinCount?: number
  saltSize?: number
  /** bytes of the HMAC's key: the hash's, as Office writes it; the spec says the salt's */
  hmacKeySize?: number
  /** without the integrity element, which the schema lets be left out */
  integrity?: boolean
  /** changes the descriptor (its XML) before it is written: a damaged or hostile one */
  descriptor?: (xml: string) => string
  /** changes the EncryptedPackage stream after it was signed */
  tamper?: (stream: Bytes) => Bytes
}

export function encryptAgile(pkg: Bytes, password: string, opts: AgileOptions = {}): Uint8Array<ArrayBuffer> {
  const { hash = 'SHA512', keyBits = 256, passwordKeyBits = keyBits, spinCount = 1000, saltSize = 16, integrity = true } = opts
  const algo = hash.toLowerCase().replace('-', '')
  const H = (...parts: Bytes[]) => new Uint8Array(createHash(algo).update(cat(...parts)).digest())
  const hashSize = H().length

  const keySalt = new Uint8Array(randomBytes(saltSize))
  const key = new Uint8Array(randomBytes(keyBits / 8))
  const iv = (block: Bytes) => fit(H(keySalt, block), 16)
  const segments: Bytes[] = []
  for (let i = 0; i * 4096 < pkg.length; i++) segments.push(aes('cbc', key, iv(u32(i)), padded(pkg.subarray(i * 4096, (i + 1) * 4096), 0xaa)))
  const stream = sized(pkg.length, cat(...segments))

  const hmacKey = new Uint8Array(randomBytes(opts.hmacKeySize ?? hashSize))
  const mac = new Uint8Array(createHmac(algo, hmacKey).update(stream).digest())
  const hmac = (block: number[], v: Bytes) => b64(aes('cbc', key, iv(Uint8Array.from(block)), padded(v)))

  const salt = new Uint8Array(randomBytes(saltSize))
  let h = H(salt, utf16(password))
  for (let i = 0; i < spinCount; i++) h = H(u32(i), h)
  const forPassword = (block: number[], v: Bytes) => b64(aes('cbc', fit(H(h, Uint8Array.from(block)), passwordKeyBits / 8), fit(salt, 16), padded(v)))
  const verifier = new Uint8Array(randomBytes(saltSize))

  const cipher = (bits: number, s: Bytes) => `saltSize="${saltSize}" blockSize="16" keyBits="${bits}" hashSize="${hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hash}" saltValue="${b64(s)}"`
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<keyData ${cipher(keyBits, keySalt)}/>` +
    (integrity ? `<dataIntegrity encryptedHmacKey="${hmac([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], hmacKey)}" encryptedHmacValue="${hmac([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33], mac)}"/>` : '') +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<p:encryptedKey spinCount="${spinCount}" ${cipher(passwordKeyBits, salt)}` +
    ` encryptedVerifierHashInput="${forPassword([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], verifier)}"` +
    ` encryptedVerifierHashValue="${forPassword([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], H(verifier))}"` +
    ` encryptedKeyValue="${forPassword([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6], key)}"/>` +
    '</keyEncryptor></keyEncryptors></encryption>'
  return encryptedFile(agileInfo(opts.descriptor?.(xml) ?? xml), opts.tamper?.(stream) ?? stream)
}

/** the EncryptionInfo stream of an agile descriptor */
export const agileInfo = (xml: string): Bytes => cat(Uint8Array.of(4, 0, 4, 0, 0x40, 0, 0, 0), new TextEncoder().encode(xml))

export interface StandardOptions {
  keyBits?: 128 | 192 | 256
  /** Version.vMajor: 3 (Office 2007) or 4 (its service pack 2) */
  major?: number
  /** changes the EncryptionInfo stream before it is written */
  info?: (info: Bytes) => Bytes
  tamper?: (stream: Bytes) => Bytes
}

export function encryptStandard(pkg: Bytes, password: string, opts: StandardOptions = {}): Uint8Array<ArrayBuffer> {
  const { keyBits = 128, major = 4 } = opts
  const H = (...parts: Bytes[]) => new Uint8Array(createHash('sha1').update(cat(...parts)).digest())
  const salt = new Uint8Array(randomBytes(16))
  let h = H(salt, utf16(password))
  for (let i = 0; i < 50_000; i++) h = H(u32(i), h)
  const last = H(h, u32(0))
  const half = (fill: number) => H(new Uint8Array(64).fill(fill).map((x, i) => (i < 20 ? x ^ last[i] : x)))
  const key = cat(half(0x36), half(0x5c)).subarray(0, keyBits / 8)
  const verifier = new Uint8Array(randomBytes(16))
  const header = cat(u32(0x24, 0, { 128: 0x660e, 192: 0x660f, 256: 0x6610 }[keyBits], 0x8004, keyBits, 0x18, 0, 0), utf16('Microsoft Enhanced RSA and AES Cryptographic Provider\0'))
  const info = cat(
    Uint8Array.of(major, 0, 2, 0), u32(0x24, header.length), header,
    u32(16), salt, aes('ecb', key, null, verifier), u32(20), aes('ecb', key, null, padded(H(verifier))),
  )
  const stream = sized(pkg.length, aes('ecb', key, null, padded(pkg, 0xaa)))
  return encryptedFile(opts.info?.(info) ?? info, opts.tamper?.(stream) ?? stream)
}

/** the compound file of the two streams (Office's also has a storage saying which transform they went through) */
export const encryptedFile = (info: Bytes, stream: Bytes) => writeCfb({ EncryptionInfo: info, EncryptedPackage: stream })
