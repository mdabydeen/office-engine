/** The engine's own hashes, HMAC and AES (src/core/crypto) on the published examples, and on random input against node:crypto. */
import { describe, expect, test } from 'bun:test'
import { createCipheriv, createHash, createHmac, randomBytes } from 'node:crypto'
import { AesDecrypter } from '../src/core/crypto/aes'
import { Hmac, newHash, type HashName } from '../src/core/crypto/sha'

const hex = (b: Uint8Array) => Buffer.from(b).toString('hex')
const unhex = (s: string) => new Uint8Array(Buffer.from(s.replace(/\s/g, ''), 'hex'))
const ascii = (s: string) => new TextEncoder().encode(s)
const HASHES: HashName[] = ['SHA1', 'SHA256', 'SHA384', 'SHA512']

describe('SHA (FIPS 180-4 examples)', () => {
  const LONG = 'abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq'
  const LONGER = 'abcdefghbcdefghicdefghijdefghijkefghijklfghijklmghijklmnhijklmnoijklmnopjklmnopqklmnopqrlmnopqrsmnopqrstnopqrstu'
  const million = new Uint8Array(1_000_000).fill(0x61)
  const VECTORS: [HashName, string | Uint8Array, string][] = [
    ['SHA1', 'abc', 'a9993e364706816aba3e25717850c26c9cd0d89d'],
    ['SHA1', LONG, '84983e441c3bd26ebaae4aa1f95129e5e54670f1'],
    ['SHA1', million, '34aa973cd4c4daa4f61eeb2bdbad27316534016f'],
    ['SHA1', '', 'da39a3ee5e6b4b0d3255bfef95601890afd80709'],
    ['SHA256', 'abc', 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'],
    ['SHA256', LONG, '248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1'],
    ['SHA256', million, 'cdc76e5c9914fb9281a1c7e284d73e67f1809a48a497200e046d39ccc7112cd0'],
    ['SHA384', 'abc', 'cb00753f45a35e8bb5a03d699ac65007272c32ab0eded1631a8b605a43ff5bed8086072ba1e7cc2358baeca134c825a7'],
    ['SHA384', LONGER, '09330c33f71147e83d192fc782cd1b4753111b173b3b05d22fa08086e3b0f712fcc7c71a557e2db966c3e9fa91746039'],
    ['SHA512', 'abc', 'ddaf35a193617abacc417349ae20413112e6fa4e89a97ea20a9eeee64b55d39a2192992a274fc1a836ba3c23a3feebbd454d4423643ce80e2a9ac94fa54ca49f'],
    ['SHA512', LONGER, '8e959b75dae313da8cf4f72814fc143f8f7779c6eb9f7fa17299aeadb6889018501d289e4900f7e4331b99dec4b5433ac7d329eeb6dd26545e96e55b874be909'],
    ['SHA512', million, 'e718483d0ce769644e2e42c7bc15b4638e1f98b13b2044285632a803afa973ebde0ff244877ea60a4cb0432ce577c31beb009c5c2c49aa2e4eadb217ad8cc09b'],
  ]
  test('the examples', () => {
    for (const [name, message, digest] of VECTORS) expect(hex(newHash(name).update(typeof message === 'string' ? ascii(message) : message).digest()), name).toBe(digest)
  })

  test('every length across two blocks, in pieces, as node:crypto has it; a hash used again starts over', () => {
    for (const name of HASHES) {
      const h = newHash(name)
      for (let n = 0; n <= 260; n++) {
        const b = new Uint8Array(randomBytes(n))
        const cut = Math.floor(Math.random() * n)
        expect(hex(h.update(b.subarray(0, cut)).update(b.subarray(cut)).digest())).toBe(createHash(name.toLowerCase()).update(b).digest('hex'))
      }
    }
  })

  test('a hash goes on from where another is, which stays as it was', () => {
    for (const name of HASHES) {
      const start = newHash(name).update(ascii('a start of some length that is hashed once, '.repeat(4)))
      const h = newHash(name)
      for (const rest of ['one', 'two']) expect(hex(h.resume(start).update(ascii(rest)).digest())).toBe(createHash(name.toLowerCase()).update('a start of some length that is hashed once, '.repeat(4) + rest).digest('hex'))
    }
  })
})

describe('HMAC (RFC 2202, RFC 4231)', () => {
  const run = (name: HashName, key: Uint8Array, data: Uint8Array) => hex(new Hmac(name, key).update(data).digest())
  test('SHA-1: RFC 2202, cases 1, 2, 3, 6 and 7', () => {
    const big = new Uint8Array(80).fill(0xaa)
    expect(run('SHA1', new Uint8Array(20).fill(0x0b), ascii('Hi There'))).toBe('b617318655057264e28bc0b6fb378c8ef146be00')
    expect(run('SHA1', ascii('Jefe'), ascii('what do ya want for nothing?'))).toBe('effcdf6ae5eb2fa2d27416d5f184df9c259a7c79')
    expect(run('SHA1', new Uint8Array(20).fill(0xaa), new Uint8Array(50).fill(0xdd))).toBe('125d7342b9ac11cd91a39af48aa17b4f63f175d3')
    expect(run('SHA1', big, ascii('Test Using Larger Than Block-Size Key - Hash Key First'))).toBe('aa4ae5e15272d00e95705637ce8a3b55ed402112')
    expect(run('SHA1', big, ascii('Test Using Larger Than Block-Size Key and Larger Than One Block-Size Data'))).toBe('e8e99d0f45237d786d6bbaa7965c7808bbff1a91')
  })

  test('SHA-256, SHA-384, SHA-512: RFC 4231, cases 1, 2 and 6', () => {
    const CASES: [Uint8Array, Uint8Array, Partial<Record<HashName, string>>][] = [
      [new Uint8Array(20).fill(0x0b), ascii('Hi There'), {
        SHA256: 'b0344c61d8db38535ca8afceaf0bf12b881dc200c9833da726e9376c2e32cff7',
        SHA384: 'afd03944d84895626b0825f4ab46907f15f9dadbe4101ec682aa034c7cebc59cfaea9ea9076ede7f4af152e8b2fa9cb6',
        SHA512: '87aa7cdea5ef619d4ff0b4241a1d6cb02379f4e2ce4ec2787ad0b30545e17cdedaa833b7d6b8a702038b274eaea3f4e4be9d914eeb61f1702e696c203a126854',
      }],
      [ascii('Jefe'), ascii('what do ya want for nothing?'), {
        SHA256: '5bdcc146bf60754e6a042426089575c75a003f089d2739839dec58b964ec3843',
        SHA384: 'af45d2e376484031617f78d2b58a6b1b9c7ef464f5a01b47e42ec3736322445e8e2240ca5e69e2c78b3239ecfab21649',
        SHA512: '164b7a7bfcf819e2e395fbe73b56e0a387bd64222e831fd610270cd7ea2505549758bf75c05a994a6d034f65f8f0e6fdcaeab1a34d4a6b4b636e070a38bce737',
      }],
      [new Uint8Array(131).fill(0xaa), ascii('Test Using Larger Than Block-Size Key - Hash Key First'), {
        SHA256: '60e431591ee0b67f0d8a26aacbf5b77f8e0bc6213728c5140546040f0ee37f54',
        SHA384: '4ece084485813e9088d2c63a041bc5b44f9ef1012a2b588f3cd11f05033ac4c60c2ef6ab4030fe8296248df163f44952',
        SHA512: '80b24263c7c1a3ebb71493c1dd7be8b49b46d1f41b4aeec1121b013783f8f3526b56d037e05f2598bd0fd2215d6a1e5295e64f73f63f0aec8b915a985d786598',
      }],
    ]
    for (const [key, data, want] of CASES) for (const [name, mac] of Object.entries(want)) expect(run(name as HashName, key, data), name).toBe(mac)
  })

  test('random keys and messages, as node:crypto has them', () => {
    for (const name of HASHES)
      for (let i = 0; i < 40; i++) {
        const key = new Uint8Array(randomBytes(i * 5))
        const data = new Uint8Array(randomBytes(i * 37))
        expect(run(name, key, data)).toBe(createHmac(name.toLowerCase(), key).update(data).digest('hex'))
      }
  })
})

describe('AES', () => {
  const PLAIN = '00112233445566778899aabbccddeeff'
  const KEY = '000102030405060708090a0b0c0d0e0f101112131415161718191a1b1c1d1e1f'

  test('FIPS 197, appendix C: 128, 192 and 256-bit keys', () => {
    for (const [bytes, cipher] of [[16, '69c4e0d86a7b0430d8cdb78070b4c55a'], [24, 'dda97ca4864cdfe06eaf70a0ec0d7191'], [32, '8ea2b7ca516745bfeafc49904b496089']] as const) {
      const block = unhex(cipher)
      new AesDecrypter(unhex(KEY).subarray(0, bytes)).ecb(block)
      expect(hex(block)).toBe(PLAIN)
    }
  })

  test('SP 800-38A, F.2.2: AES-128 in CBC mode', () => {
    const data = unhex('7649abac8119b246cee98e9b12e9197d 5086cb9b507219ee95db113a917678b2 73bed6b8e3c1743b7116e69e22229516 3ff1caa1681fac09120eca307586e1a7')
    new AesDecrypter(unhex('2b7e151628aed2a6abf7158809cf4f3c')).cbc(unhex('000102030405060708090a0b0c0d0e0f'), data)
    expect(hex(data)).toBe('6bc1bee22e409f96e93d7e117393172aae2d8a571e03ac9c9eb76fac45af8e5130c81c46a35ce411e5fbc1191a0a52eff69f2445df4f9b17ad2b417be66c3710')
  })

  test('what node:crypto encrypts, in both modes; only the whole blocks asked for are touched', () => {
    for (const bits of [128, 192, 256])
      for (const mode of ['ecb', 'cbc'])
        for (let n = 1; n < 20; n++) {
          const key = new Uint8Array(randomBytes(bits / 8))
          const iv = new Uint8Array(randomBytes(16))
          const plain = randomBytes(n * 16)
          const c = createCipheriv(`aes-${bits}-${mode}`, key, mode === 'cbc' ? iv : null).setAutoPadding(false)
          const data = new Uint8Array(Buffer.concat([Buffer.alloc(3, 7), c.update(plain), c.final(), Buffer.alloc(5, 7)]))
          const aes = new AesDecrypter(key)
          if (mode === 'cbc') aes.cbc(iv, data, 3, data.length - 5)
          else aes.ecb(data, 3, data.length - 5)
          expect(hex(data)).toBe('070707' + plain.toString('hex') + '0707070707')
        }
  })

  test('a key of another length is refused', () => {
    for (const n of [0, 5, 8, 20, 64]) expect(() => new AesDecrypter(new Uint8Array(n))).toThrow('128, 192 or 256')
  })
})
