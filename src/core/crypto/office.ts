/**
 * Word, Excel and PowerPoint files (.docx, .xlsx, .pptx) with a password to open ([MS-OFFCRYPTO] 2.3.4): a compound
 * file holding the package encrypted (`EncryptedPackage`) and how it was (`EncryptionInfo`).
 * - Agile encryption (2.3.4.10), written by Office 2010 and later and by LibreOffice: AES-CBC in segments of 4096
 *   bytes, SHA-1 / SHA-256 / SHA-384 / SHA-512, and an HMAC over the encrypted package
 * - Standard encryption (2.3.4.5), written by Office 2007: AES-ECB, SHA-1
 *
 * Everything in the two streams is whatever the file's author wrote: each size is checked against what the spec allows
 * and what the file holds before it is used.
 */
import { dict } from '../dict'
import { PASSWORD_MESSAGE, PasswordError } from '../filetype'
import { Cfb } from '../legacy/cfb'
import { AbortedError, decodeXml, kid, kids, parseXml, type XEl } from '../xml'
import { AES_BLOCK, AesDecrypter } from './aes'
import { Hmac, newHash, type HashName } from './sha'

/** bytes of the agile descriptor: a kilobyte as Office writes it, more with certificates that open the file too */
const MAX_INFO = 1024 * 1024
/** spec (ST_SaltSize) */
const MAX_SALT = 65536
/**
 * The highest spin count the spec allows (ST_SpinCount); Office writes 100,000. All of the range is taken: a count is
 * the author's choice of how slow a guess is, and refusing a high one would keep the file from who knows its password.
 * Its cost is bounded, about 1.5 s a million in the worker, so 15-20 s at the most, and it can be given up meanwhile
 * (`signal`; closing the document ends the worker). A count past it is no file of Office's: refused.
 */
const MAX_SPIN = 10_000_000
/** the spin count of standard encryption, which has no field for it (2.3.4.7) */
const STANDARD_SPIN = 50_000
/** bytes of a segment of the package, each chained from an initialization vector of its own (2.3.4.15) */
const SEGMENT = 4096
/** hashes, and bytes, worked through before other work of the thread gets its turn (and a document closed is noticed) */
const SPINS_AT_ONCE = 1 << 16
const BYTES_AT_ONCE = 1 << 22

const HASHES: Record<string, HashName> = dict({ SHA1: 'SHA1', SHA256: 'SHA256', SHA384: 'SHA384', SHA512: 'SHA512' })
/** bits of the key, by the AlgID of standard encryption (2.3.2) */
const AES_ALG: Record<number, number> = dict({ 0x660e: 128, 0x660f: 192, 0x6610: 256 })
const SHA1_ALG = 0x8004
const KEY_BITS = [128, 192, 256]

/** what makes the hash of a password another key for each thing it encrypts (2.3.4.13, 2.3.4.14) */
const BLOCK_KEY = {
  verifierInput: Uint8Array.of(0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79),
  verifierValue: Uint8Array.of(0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e),
  key: Uint8Array.of(0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6),
  hmacKey: Uint8Array.of(0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6),
  hmacValue: Uint8Array.of(0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33),
}

const damaged = (what: string) => new Error(`The file is damaged: ${what}`)
const badInfo = () => damaged('the description of its encryption cannot be read')
/** protected, but not in a way a password typed here opens (see `PasswordError`) */
const unsupported = () => new Error(PASSWORD_MESSAGE)

/** the encryption of a file, as its descriptor says */
interface Scheme {
  /** decrypts, in place and once, the EncryptedPackage stream `data`: the `size` bytes (whole blocks) after its size field */
  open(data: Uint8Array, size: number, password: Uint8Array, signal?: AbortSignal): Promise<void>
}

/**
 * The Office package in a compound file, decrypted; null when the file is not an encrypted package. Fails with a
 * `PasswordError` when a password would open the file but none was given, or another one.
 */
export async function decryptPackage(bytes: Uint8Array, password: string | undefined, signal?: AbortSignal): Promise<Uint8Array | null> {
  let cfb: Cfb
  try {
    cfb = Cfb.open(bytes)
  } catch {
    // (a damaged compound file: what reads it next says so)
    return null
  }
  if (!cfb.has('EncryptedPackage') && !cfb.has('EncryptionInfo')) return null
  const info = cfb.stream('EncryptionInfo')
  // (a copy of the stream, never the file's own bytes: it is decrypted in place, so that a large file is not held once more)
  const data = cfb.stream('EncryptedPackage')
  // rights management (IRM) has the package without this descriptor: its key is a server's to give
  if (!info || !data) throw unsupported()
  const scheme = readInfo(info)
  if (data.length < 8) throw damaged('its encrypted content is missing')
  const head = new DataView(data.buffer, data.byteOffset, 8)
  const size = head.getUint32(0, true) + head.getUint32(4, true) * 2 ** 32
  if (!size || size > wholeBlocks(data.length - 8)) throw damaged('its encrypted content ends too soon (an incomplete download or copy?)')
  // told only now: a file no password opens is not one to ask a password for
  if (password === undefined) throw new PasswordError('password-required')
  // (the last block whole: what pads it is cut off below)
  await scheme.open(data, Math.ceil(size / AES_BLOCK) * AES_BLOCK, utf16(password), signal)
  return data.subarray(8, 8 + size)
}

function readInfo(b: Uint8Array): Scheme {
  if (b.length < 8) throw badInfo()
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength)
  const major = dv.getUint16(0, true)
  const minor = dv.getUint16(2, true)
  if (major === 4 && minor === 4) return readAgile(b.subarray(8))
  if (minor === 2 && major >= 2 && major <= 4) return readStandard(dv)
  // extensible encryption (x.3, 2.3.4.6) needs the add-in of who made it; any other version is not known
  throw unsupported()
}

// ---------------------------------------------------------------- standard encryption

function readStandard(dv: DataView): Scheme {
  const headerSize = dv.byteLength >= 12 ? dv.getUint32(8, true) : 0
  // the header's eight numbers, then its provider's name; the verifier after it: salt, 16 bytes and their hash, encrypted
  const at = 12 + headerSize
  if (headerSize < 32 || at + 72 > dv.byteLength) throw badInfo()
  const [flags, , alg, algHash, keyBits] = [0, 1, 2, 3, 4].map((i) => dv.getUint32(12 + i * 4, true))
  // fExternal: a provider of its own; not fAES: RC4, which is not a package's encryption
  if (flags & 0x10 || !(flags & 0x20) || !AES_ALG[alg] || algHash !== SHA1_ALG) throw unsupported()
  if (keyBits !== AES_ALG[alg] || dv.getUint32(at, true) !== 16 || dv.getUint32(at + 36, true) !== 20) throw badInfo()
  const bytes = (o: number, n: number) => new Uint8Array(dv.buffer, dv.byteOffset + o, n).slice()
  const salt = bytes(at + 4, 16)
  const verifier = bytes(at + 20, 16)
  const verifierHash = bytes(at + 40, 32)
  return {
    async open(data, size, password, signal) {
      const h = await spin('SHA1', salt, password, STANDARD_SPIN, signal)
      const sha = newHash('SHA1')
      const last = sha.update(h).update(new Uint8Array(4)).digest()
      // 2.3.4.7: the key is the hashes of the hash mixed into 64 bytes of 0x36, then of 0x5c
      const half = (pad: number) => sha.update(Uint8Array.from({ length: 64 }, (_, i) => (i < last.length ? last[i] ^ pad : pad))).digest()
      const aes = new AesDecrypter(concat(half(0x36), half(0x5c)).subarray(0, keyBits / 8))
      aes.ecb(verifier)
      aes.ecb(verifierHash)
      if (!same(sha.update(verifier).digest(), verifierHash.subarray(0, 20))) throw new PasswordError('wrong-password')
      await inSteps(size, signal, (from, to) => aes.ecb(data, 8 + from, 8 + to))
    },
  }
}

// ---------------------------------------------------------------- agile encryption

interface AgileCipher {
  hash: HashName
  salt: Uint8Array
  /** bytes of the key */
  keySize: number
}

function readAgile(b: Uint8Array): Scheme {
  if (b.length > MAX_INFO) throw badInfo()
  let root: XEl
  try {
    root = parseXml(decodeXml(b))
  } catch {
    throw badInfo()
  }
  const keyData = kid(root, 'keyData')
  const encryptors = kids(kid(root, 'keyEncryptors'), 'keyEncryptor')
  if (root.n !== 'encryption' || !keyData || !encryptors.length) throw badInfo()
  // the key of the package, encrypted for a password, for certificates, or for both: only a password can be typed
  const forPassword = encryptors.find((e) => e.a.uri === 'http://schemas.microsoft.com/office/2006/keyEncryptor/password' || kid(e, 'encryptedKey')?.a.spinCount !== undefined)
  if (!forPassword) throw unsupported()
  const key = kid(forPassword, 'encryptedKey')
  if (!key) throw badInfo()
  const pkg = readCipher(keyData)
  const pw = readCipher(key)
  const spins = int(key, 'spinCount', 0, MAX_SPIN)
  const verifierInput = encrypted(key, 'encryptedVerifierHashInput', pw.salt.length)
  const verifierValue = encrypted(key, 'encryptedVerifierHashValue', newHash(pw.hash).size)
  const keyValue = encrypted(key, 'encryptedKeyValue', pkg.keySize)
  // The schema lets it be left out, and a file without it is read as it is: it is a check against damage. Against who
  // means harm it is none, the element being theirs to take away.
  const integrity = kid(root, 'dataIntegrity')
  const hmacKey = integrity && encrypted(integrity, 'encryptedHmacKey', 1)
  const hmacValue = integrity && encrypted(integrity, 'encryptedHmacValue', newHash(pkg.hash).size)
  return {
    async open(data, size, password, signal) {
      const h = await spin(pw.hash, pw.salt, password, spins, signal)
      const sha = newHash(pw.hash)
      const pwIv = fit(pw.salt, AES_BLOCK)
      const decrypt = (value: Uint8Array, blockKey: Uint8Array) => new AesDecrypter(fit(sha.update(h).update(blockKey).digest(), pw.keySize)).cbc(pwIv, value)
      decrypt(verifierInput, BLOCK_KEY.verifierInput)
      decrypt(verifierValue, BLOCK_KEY.verifierValue)
      if (!same(sha.update(verifierInput.subarray(0, pw.salt.length)).digest(), verifierValue.subarray(0, sha.size))) throw new PasswordError('wrong-password')
      decrypt(keyValue, BLOCK_KEY.key)
      const aes = new AesDecrypter(keyValue.subarray(0, pkg.keySize))
      // the initialization vectors: the salt hashed with what is decrypted (the salt, up to 64 KB of it, once)
      const salted = newHash(pkg.hash).update(pkg.salt)
      const ivHash = newHash(pkg.hash)
      const ivBytes = new Uint8Array(ivHash.size)
      const iv = (blockKey: Uint8Array) => {
        ivHash.resume(salted).update(blockKey).digestInto(ivBytes)
        return ivBytes
      }
      if (hmacKey && hmacValue) {
        aes.cbc(iv(BLOCK_KEY.hmacKey), hmacKey)
        aes.cbc(iv(BLOCK_KEY.hmacValue), hmacValue)
        // The spec gives the key the length of the salt, Office that of the hash. Up to a block of the hash, the zeros
        // either is padded with change nothing (HMAC pads a key with zeros itself); a longer key is hashed first, so
        // its padding is cut off, and only a salt is that long
        const mac = new Hmac(pkg.hash, hmacKey.length > ivHash.block ? hmacKey.subarray(0, pkg.salt.length) : hmacKey)
        // (2.3.4.14: the whole stream, its size field and padding too)
        await inSteps(data.length, signal, (from, to) => mac.update(data.subarray(from, to)))
        // the password was right (its verifier says so): the content is not what was encrypted
        if (!same(mac.digest(), hmacValue.subarray(0, ivHash.size))) throw damaged('its encrypted content was changed or cut short after it was saved (an incomplete download or copy?)')
      }
      const segment = new Uint8Array(4)
      await inSteps(size, signal, (from, to) => {
        for (let o = from; o < to; o += SEGMENT) aes.cbc(iv(le32(segment, o / SEGMENT)), data, 8 + o, 8 + Math.min(o + SEGMENT, to))
      })
    },
  }
}

/** the cipher of a `keyData` or a password's `encryptedKey` */
function readCipher(el: XEl): AgileCipher {
  const { cipherAlgorithm, cipherChaining, hashAlgorithm } = el.a
  if (!cipherAlgorithm || !cipherChaining || !hashAlgorithm) throw badInfo()
  // (what else the spec names, RC2, DES, MD5, CFB…, Office reads for files of other programs, and none of them writes it.
  // SHA-1 is "SHA-1" in the spec and "SHA1" in Office's files.)
  const hash = HASHES[hashAlgorithm.toUpperCase().replace('-', '')]
  if (cipherAlgorithm !== 'AES' || cipherChaining !== 'ChainingModeCBC' || !hash) throw unsupported()
  const saltSize = int(el, 'saltSize', 1, MAX_SALT)
  const keyBits = int(el, 'keyBits', 128, 256)
  const salt = base64(el.a.saltValue)
  if (int(el, 'blockSize', 2, 4096) !== AES_BLOCK || !KEY_BITS.includes(keyBits) || int(el, 'hashSize', 1, 65536) !== newHash(hash).size || salt.length !== saltSize) throw badInfo()
  return { hash, salt, keySize: keyBits / 8 }
}

function int(el: XEl, name: string, min: number, max: number): number {
  const v = /^\s*\d{1,10}\s*$/.test(el.a[name] ?? '') ? Number(el.a[name]) : NaN
  if (!(v >= min && v <= max)) throw badInfo()
  return v
}

/** an encrypted value of the descriptor: whole blocks, holding at least the `size` bytes that are used of it */
function encrypted(el: XEl, name: string, size: number): Uint8Array {
  const v = base64(el.a[name])
  if (v.length < size || v.length % AES_BLOCK) throw badInfo()
  return v
}

function base64(s: string | undefined): Uint8Array {
  if (!s) throw badInfo()
  try {
    return Uint8Array.from(atob(s.replace(/\s+/g, '')), (c) => c.charCodeAt(0))
  } catch {
    throw badInfo()
  }
}

// ---------------------------------------------------------------- both

/** the password hashed `count` times over, the round's number before each (2.3.4.7, 2.3.4.11) */
async function spin(name: HashName, salt: Uint8Array, password: Uint8Array, count: number, signal?: AbortSignal): Promise<Uint8Array> {
  const sha = newHash(name)
  const h = sha.update(salt).update(password).digest()
  const round = new Uint8Array(4)
  for (let i = 0; i < count; i++) {
    if (i && i % SPINS_AT_ONCE === 0) await pause(signal)
    sha.update(le32(round, i)).update(h).digestInto(h)
  }
  return h
}

/** `work` on 0 to `size` in steps of whole segments (the last ends where `size` does) */
async function inSteps(size: number, signal: AbortSignal | undefined, work: (from: number, to: number) => void): Promise<void> {
  for (let from = 0; from < size; from += BYTES_AT_ONCE) {
    if (from) await pause(signal)
    work(from, Math.min(from + BYTES_AT_ONCE, size))
  }
}

/** lets the thread do what waits: without a worker it is the page's own */
async function pause(signal?: AbortSignal): Promise<void> {
  await new Promise((r) => setTimeout(r))
  if (signal?.aborted) throw new AbortedError()
}

/** bytes cut to `size`, or filled up with 0x36 (keys and initialization vectors, 2.3.4.11 and 2.3.4.12) */
function fit(b: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size).fill(0x36)
  out.set(b.subarray(0, size))
  return out
}

const wholeBlocks = (n: number) => n - (n % AES_BLOCK)

const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i])

function le32(out: Uint8Array, n: number): Uint8Array {
  out[0] = n
  out[1] = n >>> 8
  out[2] = n >>> 16
  out[3] = n >>> 24
  return out
}

function concat(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length)
  out.set(a)
  out.set(b, a.length)
  return out
}

/** the password as Office hashes it: UTF-16, little-endian, no mark and no end */
function utf16(s: string): Uint8Array {
  const out = new Uint8Array(s.length * 2)
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    out[i * 2] = c
    out[i * 2 + 1] = c >>> 8
  }
  return out
}
