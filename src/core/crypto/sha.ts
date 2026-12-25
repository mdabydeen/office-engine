/**
 * SHA-1, SHA-256, SHA-384 and SHA-512 (FIPS 180-4) and HMAC (RFC 2104), for the files Office encrypts. Not
 * `crypto.subtle`: a page on plain http:// has none, and it answers each hash with a promise, where a password is
 * hashed a hundred thousand times.
 */
import { dict } from '../dict'

export type HashName = 'SHA1' | 'SHA256' | 'SHA384' | 'SHA512'

/** the first `n` primes */
function primes(n: number): number[] {
  const out: number[] = []
  for (let p = 2; out.length < n; p++) if (out.every((q) => p % q)) out.push(p)
  return out
}

/** the first 64 bits of the fractional part of the `k`-th root of `p`, as two 32-bit halves: what the constants of SHA-2 are */
function rootBits(p: number, k: 2 | 3): [number, number] {
  const n = BigInt(p) << BigInt(64 * k)
  let lo = 0n
  let hi = 1n << 70n
  while (hi - lo > 1n) {
    const mid = (lo + hi) >> 1n
    if ((k === 2 ? mid * mid : mid * mid * mid) <= n) lo = mid
    else hi = mid
  }
  return [Number(BigInt.asIntN(32, lo >> 32n)), Number(BigInt.asIntN(32, lo))]
}

interface Tables {
  /** SHA-384 / SHA-512: the round constants, high and low half in turn; SHA-256's are the high halves of the first 64 */
  k512: Int32Array
  k256: Int32Array
  h256: Int32Array
  h384: Int32Array
  h512: Int32Array
}
let tables: Tables | undefined
/** worked out when first asked for: most documents are never decrypted */
function sha2(): Tables {
  if (tables) return tables
  const p = primes(80)
  const k = p.map((x) => rootBits(x, 3))
  const h = p.slice(0, 16).map((x) => rootBits(x, 2))
  tables = {
    k512: Int32Array.from(k.flat()),
    k256: Int32Array.from(k.slice(0, 64), (x) => x[0]),
    h256: Int32Array.from(h.slice(0, 8), (x) => x[0]),
    h384: Int32Array.from(h.slice(8).flat()),
    h512: Int32Array.from(h.slice(0, 8).flat()),
  }
  return tables
}

/** A hash being worked out: `update` with the bytes, `digest` gives it and starts over. */
export abstract class Hash {
  /** the state, in 32-bit words (big-endian halves for the 64-bit hashes) */
  protected readonly h: Int32Array
  /** the bytes of a block not yet full */
  private readonly buf: Uint8Array
  private used = 0
  private total = 0

  protected constructor(
    /** bytes of the hash */
    readonly size: number,
    /** bytes of a block */
    readonly block: number,
    private readonly init: Int32Array,
  ) {
    this.h = init.slice()
    this.buf = new Uint8Array(block)
  }

  /** mixes the block of `b` at `o` into the state */
  protected abstract compress(b: Uint8Array, o: number): void

  update(b: Uint8Array): this {
    const { block, buf } = this
    this.total += b.length
    let at = 0
    if (this.used) {
      const n = Math.min(block - this.used, b.length)
      for (let i = 0; i < n; i++) buf[this.used + i] = b[i]
      this.used += n
      at = n
      if (this.used < block) return this
      this.compress(buf, 0)
      this.used = 0
    }
    for (; at + block <= b.length; at += block) this.compress(b, at)
    // (byte by byte: a rest is a few bytes, and `set` with `subarray` costs more than they do)
    while (at < b.length) buf[this.used++] = b[at++]
    return this
  }

  /** the hash into the first `size` bytes of `out` (which may be what was hashed); the next `update` starts another */
  digestInto(out: Uint8Array): void {
    const { block, buf, h } = this
    let i = this.used
    buf[i++] = 0x80
    if (i > block - block / 8) {
      buf.fill(0, i)
      this.compress(buf, 0)
      i = 0
    }
    buf.fill(0, i)
    // the length in bits, big-endian (up to 2^53 bytes, as far as a number counts them)
    let bits = this.total * 8
    for (let k = block - 1; bits > 0; k--) {
      buf[k] = bits % 256
      bits = Math.floor(bits / 256)
    }
    this.compress(buf, 0)
    for (let k = 0; k < this.size; k++) out[k] = h[k >> 2] >>> (24 - (k & 3) * 8)
    this.reset()
  }

  digest(): Uint8Array {
    const out = new Uint8Array(this.size)
    this.digestInto(out)
    return out
  }

  /** goes on from where `other`, a hash of the same kind, is: what starts alike is hashed once */
  resume(other: Hash): this {
    this.h.set(other.h)
    this.buf.set(other.buf)
    this.used = other.used
    this.total = other.total
    return this
  }

  private reset() {
    this.h.set(this.init)
    this.used = this.total = 0
  }
}

class Sha1 extends Hash {
  private readonly w = new Int32Array(80)
  constructor() {
    super(20, 64, Int32Array.of(0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0))
  }
  protected compress(b: Uint8Array, o: number) {
    const { w, h } = this
    for (let i = 0; i < 16; i++, o += 4) w[i] = (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]
    for (let i = 16; i < 80; i++) {
      const x = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16]
      w[i] = (x << 1) | (x >>> 31)
    }
    let [v0, v1, v2, v3, v4] = [h[0], h[1], h[2], h[3], h[4]]
    for (let i = 0; i < 80; i++) {
      const f =
        i < 20 ? ((v1 & v2) | (~v1 & v3)) + 0x5a827999
        : i < 40 ? (v1 ^ v2 ^ v3) + 0x6ed9eba1
        : i < 60 ? ((v1 & v2) | (v1 & v3) | (v2 & v3)) + 0x8f1bbcdc
        : (v1 ^ v2 ^ v3) + 0xca62c1d6
      const t = (((v0 << 5) | (v0 >>> 27)) + f + v4 + w[i]) | 0
      v4 = v3
      v3 = v2
      v2 = (v1 << 30) | (v1 >>> 2)
      v1 = v0
      v0 = t
    }
    h[0] += v0
    h[1] += v1
    h[2] += v2
    h[3] += v3
    h[4] += v4
  }
}

class Sha256 extends Hash {
  private readonly w = new Int32Array(64)
  private readonly k = sha2().k256
  constructor() {
    super(32, 64, sha2().h256)
  }
  protected compress(b: Uint8Array, o: number) {
    const { w, k, h } = this
    for (let i = 0; i < 16; i++, o += 4) w[i] = (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]
    for (let i = 16; i < 64; i++) {
      const x = w[i - 15]
      const y = w[i - 2]
      const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3)
      const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10)
      w[i] = s0 + s1 + w[i - 7] + w[i - 16]
    }
    let [v0, v1, v2, v3, v4, v5, v6, v7] = [h[0], h[1], h[2], h[3], h[4], h[5], h[6], h[7]]
    for (let i = 0; i < 64; i++) {
      const s1 = ((v4 >>> 6) | (v4 << 26)) ^ ((v4 >>> 11) | (v4 << 21)) ^ ((v4 >>> 25) | (v4 << 7))
      const t1 = (v7 + s1 + ((v4 & v5) ^ (~v4 & v6)) + k[i] + w[i]) | 0
      const s0 = ((v0 >>> 2) | (v0 << 30)) ^ ((v0 >>> 13) | (v0 << 19)) ^ ((v0 >>> 22) | (v0 << 10))
      const t2 = (s0 + ((v0 & v1) ^ (v0 & v2) ^ (v1 & v2))) | 0
      v7 = v6
      v6 = v5
      v5 = v4
      v4 = (v3 + t1) | 0
      v3 = v2
      v2 = v1
      v1 = v0
      v0 = (t1 + t2) | 0
    }
    h[0] += v0
    h[1] += v1
    h[2] += v2
    h[3] += v3
    h[4] += v4
    h[5] += v5
    h[6] += v6
    h[7] += v7
  }
}

const TWO32 = 2 ** 32

/**
 * SHA-512, and SHA-384, which is SHA-512 cut short from another start. A 64-bit number is two 32-bit halves (`…h`,
 * `…l`): the low halves are added as doubles, exact far past the few there are, and what is over 32 bits carried
 * (BigInt would take some fifty times as long).
 */
class Sha512 extends Hash {
  private readonly w = new Int32Array(160)
  private readonly k = sha2().k512
  constructor(size: 48 | 64) {
    super(size, 128, size === 48 ? sha2().h384 : sha2().h512)
  }
  protected compress(b: Uint8Array, o: number) {
    const { w, k, h } = this
    for (let i = 0; i < 32; i++, o += 4) w[i] = (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]
    for (let i = 32; i < 160; i += 2) {
      const xh = w[i - 30]
      const xl = w[i - 29]
      const yh = w[i - 4]
      const yl = w[i - 3]
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7)
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25))
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6)
      const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26))
      const l = (s0l >>> 0) + (s1l >>> 0) + (w[i - 13] >>> 0) + (w[i - 31] >>> 0)
      w[i] = (s0h + s1h + w[i - 14] + w[i - 32] + ((l / TWO32) | 0)) | 0
      w[i + 1] = l | 0
    }
    let ah = h[0], al = h[1], bh = h[2], bl = h[3], ch = h[4], cl = h[5], dh = h[6], dl = h[7]
    let eh = h[8], el = h[9], fh = h[10], fl = h[11], gh = h[12], gl = h[13], hh = h[14], hl = h[15]
    for (let i = 0; i < 160; i += 2) {
      const s1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23))
      const s1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23))
      const t1 = (hl >>> 0) + (s1l >>> 0) + (((el & fl) ^ (~el & gl)) >>> 0) + (k[i + 1] >>> 0) + (w[i + 1] >>> 0)
      const t1h = (hh + s1h + ((eh & fh) ^ (~eh & gh)) + k[i] + w[i] + ((t1 / TWO32) | 0)) | 0
      const t1l = t1 | 0
      const s0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25))
      const s0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25))
      const sum = (t1l >>> 0) + (s0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0)
      const sumh = (t1h + s0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + ((sum / TWO32) | 0)) | 0
      hh = gh
      hl = gl
      gh = fh
      gl = fl
      fh = eh
      fl = el
      const e = (dl >>> 0) + (t1l >>> 0)
      eh = (dh + t1h + ((e / TWO32) | 0)) | 0
      el = e | 0
      dh = ch
      dl = cl
      ch = bh
      cl = bl
      bh = ah
      bl = al
      ah = sumh
      al = sum | 0
    }
    add(h, 0, ah, al)
    add(h, 2, bh, bl)
    add(h, 4, ch, cl)
    add(h, 6, dh, dl)
    add(h, 8, eh, el)
    add(h, 10, fh, fl)
    add(h, 12, gh, gl)
    add(h, 14, hh, hl)
  }
}

/** adds a 64-bit number to the one at `i` */
function add(h: Int32Array, i: number, hi: number, lo: number) {
  const l = (h[i + 1] >>> 0) + (lo >>> 0)
  h[i] = h[i] + hi + ((l / TWO32) | 0)
  h[i + 1] = l
}

const MAKE: Record<HashName, () => Hash> = dict({
  SHA1: () => new Sha1(),
  SHA256: () => new Sha256(),
  SHA384: () => new Sha512(48),
  SHA512: () => new Sha512(64),
})

export const newHash = (name: HashName): Hash => MAKE[name]()

/** An HMAC being worked out: `update` with the bytes, `digest` once. */
export class Hmac {
  private readonly inner: Hash
  private readonly outer: Hash

  constructor(name: HashName, key: Uint8Array) {
    this.inner = newHash(name)
    this.outer = newHash(name)
    const pad = new Uint8Array(this.inner.block)
    pad.set(key.length > pad.length ? newHash(name).update(key).digest() : key)
    this.inner.update(pad.map((x) => x ^ 0x36))
    this.outer.update(pad.map((x) => x ^ 0x5c))
  }

  update(b: Uint8Array): this {
    this.inner.update(b)
    return this
  }

  digest(): Uint8Array {
    return this.outer.update(this.inner.digest()).digest()
  }
}
