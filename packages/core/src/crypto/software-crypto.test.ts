import { createCipheriv, createHash } from 'node:crypto';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { encryptedDocxSpin0 } from '../testing/encrypted-fixture';
import { BLOCK_KEY, deriveAgileKey } from './agile';
import { decryptOoxml } from './decrypt-ooxml';
import { aesCbcDecrypt, digest } from './software-crypto';

const hex = (bytes: Uint8Array) => Buffer.from(bytes).toString('hex');
const sample = (length: number, seed: number) =>
  Uint8Array.from({ length }, (_, i) => (i * 131 + seed) & 0xff);

describe('software crypto', () => {
  it.each(['SHA-1', 'SHA-256', 'SHA-384', 'SHA-512'] as const)(
    '%s matches the platform digest across every padding boundary',
    (hash) => {
      // 0..260 covers one, two and three blocks of 64 and of 128 bytes.
      for (let length = 0; length <= 260; length++) {
        const bytes = sample(length, length);
        expect(hex(digest(hash, bytes)), `length ${length}`)
          .toBe(createHash(hash.replace('-', '')).update(bytes).digest('hex'));
      }
    },
  );

  it.each([128, 192, 256])('decrypts what the platform encrypted with AES-%i-CBC', (bits) => {
    const plain = sample(4096, bits);
    const key = sample(bits / 8, 7);
    const iv = sample(16, 99);
    const cipher = createCipheriv(`aes-${bits}-cbc`, key, iv).setAutoPadding(false);
    const encrypted = Buffer.concat([cipher.update(plain), cipher.final()]);
    expect(hex(aesCbcDecrypt(key, iv, encrypted))).toBe(hex(plain));
  });

  it('rejects a key, an IV and data of a wrong length', () => {
    const ok = new Uint8Array(16);
    expect(() => aesCbcDecrypt(new Uint8Array(15), ok, ok)).toThrow(RangeError);
    expect(() => aesCbcDecrypt(ok, new Uint8Array(8), ok)).toThrow(RangeError);
    expect(() => aesCbcDecrypt(ok, ok, new Uint8Array(17))).toThrow(RangeError);
  });
});

describe('Agile decryption on an ordinary HTTP origin (no crypto.subtle)', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('gives the same package, password check and spun key as with WebCrypto', async () => {
    const secure = await decryptOoxml(encryptedDocxSpin0(), 'test');
    vi.stubGlobal('crypto', { getRandomValues: () => {} });
    expect(secure.ok).toBe(true);
    expect(await decryptOoxml(encryptedDocxSpin0(), 'test')).toEqual(secure);
    expect(await decryptOoxml(encryptedDocxSpin0(), 'WRONG')).toEqual({ ok: false, reason: 'invalid-password' });

    // The pinned vector of agile.test.ts at the spin count Office writes.
    const key = await deriveAgileKey('test', {
      saltSize: 16,
      blockSize: 16,
      keyBits: 256,
      hashSize: 64,
      cipherAlgorithm: 'AES',
      cipherChaining: 'ChainingModeCBC',
      hashAlgorithm: 'SHA512',
      saltValue: Uint8Array.from({ length: 16 }, (_, i) => i + 16),
    }, 100_000, BLOCK_KEY.keyValue);
    expect(hex(key)).toBe('e68661b7e2a2d211e6a0ecad75de1ac49fc02c7db6ddeb882d5379e32fcee03c');
  }, 20_000);
});
