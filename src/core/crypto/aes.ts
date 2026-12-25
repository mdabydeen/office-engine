/**
 * AES decryption (FIPS 197) with 128, 192 and 256-bit keys, in ECB and CBC mode: what the files Office encrypts need
 * (nothing is encrypted here). In the engine's own code for the reason `sha.ts` gives.
 */

interface Tables {
  sbox: Uint8Array
  inv: Uint8Array
  /** the inverse S-box and InvMixColumns in one look-up, for each byte of a word */
  t0: Int32Array
  t1: Int32Array
  t2: Int32Array
  t3: Int32Array
}
let tables: Tables | undefined

const double = (x: number) => ((x << 1) ^ (x & 0x80 ? 0x11b : 0)) & 0xff

/** worked out when first asked for: most documents are never decrypted */
function aes(): Tables {
  if (tables) return tables
  const sbox = new Uint8Array(256)
  const inv = new Uint8Array(256)
  // p runs through the powers of 3, q through their inverses
  let p = 1
  let q = 1
  do {
    p = p ^ double(p)
    q ^= q << 1
    q ^= q << 2
    q ^= q << 4
    q &= 0xff
    if (q & 0x80) q ^= 0x09
    const s = q | (q << 8)
    sbox[p] = (s ^ (s >> 7) ^ (s >> 6) ^ (s >> 5) ^ (s >> 4) ^ 0x63) & 0xff
  } while (p !== 1)
  sbox[0] = 0x63
  sbox.forEach((s, i) => (inv[s] = i))
  const [t0, t1, t2, t3] = [0, 1, 2, 3].map(() => new Int32Array(256))
  for (let i = 0; i < 256; i++) {
    const x = inv[i]
    const x2 = double(x)
    const x4 = double(x2)
    const x8 = double(x4)
    // the column (14, 9, 13, 11) · x
    const w = ((x8 ^ x4 ^ x2) << 24) | ((x8 ^ x) << 16) | ((x8 ^ x4 ^ x) << 8) | (x8 ^ x2 ^ x)
    t0[i] = w
    t1[i] = (w >>> 8) | (w << 24)
    t2[i] = (w >>> 16) | (w << 16)
    t3[i] = (w >>> 24) | (w << 8)
  }
  return (tables = { sbox, inv, t0, t1, t2, t3 })
}

const word = (b: Uint8Array, o: number) => (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]

export const AES_BLOCK = 16

export class AesDecrypter {
  /** the round keys in the order they are used (FIPS 197, 5.3.5: the equivalent inverse cipher) */
  private readonly keys: Int32Array
  private readonly rounds: number

  constructor(key: Uint8Array) {
    const nk = key.length / 4
    if (nk !== 4 && nk !== 6 && nk !== 8) throw new Error('AES: a key has 128, 192 or 256 bits')
    const { sbox, t0, t1, t2, t3 } = aes()
    const sub = (w: number) => (sbox[w >>> 24] << 24) | (sbox[(w >>> 16) & 0xff] << 16) | (sbox[(w >>> 8) & 0xff] << 8) | sbox[w & 0xff]
    this.rounds = nk + 6
    const n = 4 * (this.rounds + 1)
    const w = new Int32Array(n)
    let rcon = 1
    for (let i = 0; i < n; i++) {
      if (i < nk) {
        w[i] = word(key, i * 4)
        continue
      }
      let t = w[i - 1]
      if (i % nk === 0) {
        t = sub((t << 8) | (t >>> 24)) ^ (rcon << 24)
        rcon = double(rcon)
      } else if (nk === 8 && i % nk === 4) t = sub(t)
      w[i] = w[i - nk] ^ t
    }
    this.keys = new Int32Array(n)
    for (let r = 0; r <= this.rounds; r++)
      for (let c = 0; c < 4; c++) {
        const x = w[(this.rounds - r) * 4 + c]
        // (the tables undo the S-box too: it is put on first)
        this.keys[r * 4 + c] = r === 0 || r === this.rounds ? x : t0[sbox[x >>> 24]] ^ t1[sbox[(x >>> 16) & 0xff]] ^ t2[sbox[(x >>> 8) & 0xff]] ^ t3[sbox[x & 0xff]]
      }
  }

  /** decrypts the whole blocks of `data` from `from` to `to` in place, each by itself */
  ecb(data: Uint8Array, from = 0, to = data.length): void {
    this.run(data, from, to, null)
  }

  /** decrypts the whole blocks of `data` from `from` to `to` in place, chained from `iv` (16 bytes) */
  cbc(iv: Uint8Array, data: Uint8Array, from = 0, to = data.length): void {
    this.run(data, from, to, iv)
  }

  private run(data: Uint8Array, from: number, to: number, iv: Uint8Array | null): void {
    const { inv, t0, t1, t2, t3 } = aes()
    const { keys, rounds } = this
    const last = rounds * 4
    // the encrypted block before, which a block is chained to
    let p0 = iv ? word(iv, 0) : 0
    let p1 = iv ? word(iv, 4) : 0
    let p2 = iv ? word(iv, 8) : 0
    let p3 = iv ? word(iv, 12) : 0
    for (let o = from; o + AES_BLOCK <= to; o += AES_BLOCK) {
      const c0 = word(data, o)
      const c1 = word(data, o + 4)
      const c2 = word(data, o + 8)
      const c3 = word(data, o + 12)
      let a = c0 ^ keys[0]
      let b = c1 ^ keys[1]
      let c = c2 ^ keys[2]
      let d = c3 ^ keys[3]
      for (let k = 4; k < last; k += 4) {
        const w = t0[a >>> 24] ^ t1[(d >>> 16) & 0xff] ^ t2[(c >>> 8) & 0xff] ^ t3[b & 0xff] ^ keys[k]
        const x = t0[b >>> 24] ^ t1[(a >>> 16) & 0xff] ^ t2[(d >>> 8) & 0xff] ^ t3[c & 0xff] ^ keys[k + 1]
        const y = t0[c >>> 24] ^ t1[(b >>> 16) & 0xff] ^ t2[(a >>> 8) & 0xff] ^ t3[d & 0xff] ^ keys[k + 2]
        d = t0[d >>> 24] ^ t1[(c >>> 16) & 0xff] ^ t2[(b >>> 8) & 0xff] ^ t3[a & 0xff] ^ keys[k + 3]
        a = w
        b = x
        c = y
      }
      put(data, o, ((inv[a >>> 24] << 24) | (inv[(d >>> 16) & 0xff] << 16) | (inv[(c >>> 8) & 0xff] << 8) | inv[b & 0xff]) ^ keys[last] ^ p0)
      put(data, o + 4, ((inv[b >>> 24] << 24) | (inv[(a >>> 16) & 0xff] << 16) | (inv[(d >>> 8) & 0xff] << 8) | inv[c & 0xff]) ^ keys[last + 1] ^ p1)
      put(data, o + 8, ((inv[c >>> 24] << 24) | (inv[(b >>> 16) & 0xff] << 16) | (inv[(a >>> 8) & 0xff] << 8) | inv[d & 0xff]) ^ keys[last + 2] ^ p2)
      put(data, o + 12, ((inv[d >>> 24] << 24) | (inv[(c >>> 16) & 0xff] << 16) | (inv[(b >>> 8) & 0xff] << 8) | inv[a & 0xff]) ^ keys[last + 3] ^ p3)
      if (iv) {
        p0 = c0
        p1 = c1
        p2 = c2
        p3 = c3
      }
    }
  }
}

function put(b: Uint8Array, o: number, w: number) {
  b[o] = w >>> 24
  b[o + 1] = w >>> 16
  b[o + 2] = w >>> 8
  b[o + 3] = w
}
