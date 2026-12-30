/**
 * The hashes and the AES-CBC decryption of `agile.ts` in plain JavaScript, for
 * where `crypto.subtle` is absent: browsers offer it only in secure contexts, so
 * a page on an ordinary HTTP origin has none. Carried because a supported file
 * cannot be opened there without it, and it is small. Loaded on demand, so a page
 * that has WebCrypto never fetches it.
 *
 * SHA-1, SHA-384 and SHA-512 follow FIPS 180-4, AES follows FIPS 197 (the
 * equivalent inverse cipher of §5.3.5, with lookup tables). Both decrypt a file
 * with a password the user typed: they are not hardened against timing attacks.
 */
import type { Bytes } from './encryption-info';
import { sha256 } from './sha256';

export type HashName = 'SHA-1' | 'SHA-256' | 'SHA-384' | 'SHA-512';

/** The digest `crypto.subtle.digest(hash, data)` resolves to. */
export function digest(hash: HashName, data: Uint8Array): Bytes {
  switch (hash) {
    case 'SHA-1':
      return sha1(data);
    case 'SHA-256':
      return new Uint8Array(sha256(data));
    case 'SHA-384':
      return sha512(data, SHA384_INITIAL).slice(0, 48);
    case 'SHA-512':
      return sha512(data, SHA512_INITIAL);
    default:
      hash satisfies never;
      throw new TypeError('Unknown hash');
  }
}

/** The message with its padding (FIPS 180-4 §5.1): 0x80, zeros, the length in bits. */
function padded(data: Uint8Array, blockSize: 64 | 128): DataView {
  // The length field takes an eighth of a block. A message is far below 2^53
  // bits, so only the last 8 bytes of it are ever set.
  const out = new Uint8Array(Math.ceil((data.length + 1 + blockSize / 8) / blockSize) * blockSize);
  out.set(data);
  out[data.length] = 0x80;
  const view = new DataView(out.buffer);
  view.setUint32(out.length - 8, Math.floor(data.length / 0x20000000));
  view.setUint32(out.length - 4, data.length << 3);
  return view;
}

function bigEndian(words: Uint32Array): Bytes {
  const out = new Uint8Array(words.length * 4);
  const view = new DataView(out.buffer);
  for (let i = 0; i < words.length; i++) view.setUint32(i * 4, words[i]);
  return out;
}

const rotl = (x: number, n: number) => (x << n) | (x >>> (32 - n));

function sha1(data: Uint8Array): Bytes {
  const message = padded(data, 64);
  const h = new Uint32Array([0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0]);
  const w = new Int32Array(80);
  for (let offset = 0; offset < message.byteLength; offset += 64) {
    for (let t = 0; t < 16; t++) w[t] = message.getInt32(offset + t * 4);
    for (let t = 16; t < 80; t++) w[t] = rotl(w[t - 3] ^ w[t - 8] ^ w[t - 14] ^ w[t - 16], 1);
    let [a, b, c, d, e] = h;
    for (let t = 0; t < 80; t++) {
      const f =
        t < 20 ? ((b & c) ^ (~b & d)) + 0x5a827999
        : t < 40 ? (b ^ c ^ d) + 0x6ed9eba1
        : t < 60 ? ((b & c) ^ (b & d) ^ (c & d)) + 0x8f1bbcdc
        : (b ^ c ^ d) + 0xca62c1d6;
      const next = (rotl(a, 5) + f + e + w[t]) | 0;
      e = d;
      d = c;
      c = rotl(b, 30);
      b = a;
      a = next;
    }
    h[0] += a;
    h[1] += b;
    h[2] += c;
    h[3] += d;
    h[4] += e;
  }
  return bigEndian(h);
}

// The 64-bit words of SHA-384 and SHA-512, each as its high and its low half.
const SHA512_K = new Uint32Array([
  0x428a2f98, 0xd728ae22, 0x71374491, 0x23ef65cd, 0xb5c0fbcf, 0xec4d3b2f,
  0xe9b5dba5, 0x8189dbbc, 0x3956c25b, 0xf348b538, 0x59f111f1, 0xb605d019,
  0x923f82a4, 0xaf194f9b, 0xab1c5ed5, 0xda6d8118, 0xd807aa98, 0xa3030242,
  0x12835b01, 0x45706fbe, 0x243185be, 0x4ee4b28c, 0x550c7dc3, 0xd5ffb4e2,
  0x72be5d74, 0xf27b896f, 0x80deb1fe, 0x3b1696b1, 0x9bdc06a7, 0x25c71235,
  0xc19bf174, 0xcf692694, 0xe49b69c1, 0x9ef14ad2, 0xefbe4786, 0x384f25e3,
  0x0fc19dc6, 0x8b8cd5b5, 0x240ca1cc, 0x77ac9c65, 0x2de92c6f, 0x592b0275,
  0x4a7484aa, 0x6ea6e483, 0x5cb0a9dc, 0xbd41fbd4, 0x76f988da, 0x831153b5,
  0x983e5152, 0xee66dfab, 0xa831c66d, 0x2db43210, 0xb00327c8, 0x98fb213f,
  0xbf597fc7, 0xbeef0ee4, 0xc6e00bf3, 0x3da88fc2, 0xd5a79147, 0x930aa725,
  0x06ca6351, 0xe003826f, 0x14292967, 0x0a0e6e70, 0x27b70a85, 0x46d22ffc,
  0x2e1b2138, 0x5c26c926, 0x4d2c6dfc, 0x5ac42aed, 0x53380d13, 0x9d95b3df,
  0x650a7354, 0x8baf63de, 0x766a0abb, 0x3c77b2a8, 0x81c2c92e, 0x47edaee6,
  0x92722c85, 0x1482353b, 0xa2bfe8a1, 0x4cf10364, 0xa81a664b, 0xbc423001,
  0xc24b8b70, 0xd0f89791, 0xc76c51a3, 0x0654be30, 0xd192e819, 0xd6ef5218,
  0xd6990624, 0x5565a910, 0xf40e3585, 0x5771202a, 0x106aa070, 0x32bbd1b8,
  0x19a4c116, 0xb8d2d0c8, 0x1e376c08, 0x5141ab53, 0x2748774c, 0xdf8eeb99,
  0x34b0bcb5, 0xe19b48a8, 0x391c0cb3, 0xc5c95a63, 0x4ed8aa4a, 0xe3418acb,
  0x5b9cca4f, 0x7763e373, 0x682e6ff3, 0xd6b2b8a3, 0x748f82ee, 0x5defb2fc,
  0x78a5636f, 0x43172f60, 0x84c87814, 0xa1f0ab72, 0x8cc70208, 0x1a6439ec,
  0x90befffa, 0x23631e28, 0xa4506ceb, 0xde82bde9, 0xbef9a3f7, 0xb2c67915,
  0xc67178f2, 0xe372532b, 0xca273ece, 0xea26619c, 0xd186b8c7, 0x21c0c207,
  0xeada7dd6, 0xcde0eb1e, 0xf57d4f7f, 0xee6ed178, 0x06f067aa, 0x72176fba,
  0x0a637dc5, 0xa2c898a6, 0x113f9804, 0xbef90dae, 0x1b710b35, 0x131c471b,
  0x28db77f5, 0x23047d84, 0x32caab7b, 0x40c72493, 0x3c9ebe0a, 0x15c9bebc,
  0x431d67c4, 0x9c100d4c, 0x4cc5d4be, 0xcb3e42b6, 0x597f299c, 0xfc657e2a,
  0x5fcb6fab, 0x3ad6faec, 0x6c44198c, 0x4a475817,
]);
const SHA384_INITIAL = new Uint32Array([
  0xcbbb9d5d, 0xc1059ed8, 0x629a292a, 0x367cd507,
  0x9159015a, 0x3070dd17, 0x152fecd8, 0xf70e5939,
  0x67332667, 0xffc00b31, 0x8eb44a87, 0x68581511,
  0xdb0c2e0d, 0x64f98fa7, 0x47b5481d, 0xbefa4fa4,
]);
const SHA512_INITIAL = new Uint32Array([
  0x6a09e667, 0xf3bcc908, 0xbb67ae85, 0x84caa73b,
  0x3c6ef372, 0xfe94f82b, 0xa54ff53a, 0x5f1d36f1,
  0x510e527f, 0xade682d1, 0x9b05688c, 0x2b3e6c1f,
  0x1f83d9ab, 0xfb41bd6b, 0x5be0cd19, 0x137e2179,
]);

function sha512(data: Uint8Array, initial: Uint32Array): Bytes {
  const message = padded(data, 128);
  const h = initial.slice();
  const w = new Int32Array(160);
  for (let offset = 0; offset < message.byteLength; offset += 128) {
    for (let i = 0; i < 32; i++) w[i] = message.getInt32(offset + i * 4);
    for (let i = 32; i < 160; i += 2) {
      // w[t] = σ1(w[t-2]) + w[t-7] + σ0(w[t-15]) + w[t-16]
      const xh = w[i - 30];
      const xl = w[i - 29];
      const yh = w[i - 4];
      const yl = w[i - 3];
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
      const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));
      const low = (s1l >>> 0) + (w[i - 13] >>> 0) + (s0l >>> 0) + (w[i - 31] >>> 0);
      w[i] = s1h + w[i - 14] + s0h + w[i - 32] + ((low / 0x100000000) | 0);
      w[i + 1] = low;
    }
    let ah = h[0] | 0;
    let al = h[1] | 0;
    let bh = h[2] | 0;
    let bl = h[3] | 0;
    let ch = h[4] | 0;
    let cl = h[5] | 0;
    let dh = h[6] | 0;
    let dl = h[7] | 0;
    let eh = h[8] | 0;
    let el = h[9] | 0;
    let fh = h[10] | 0;
    let fl = h[11] | 0;
    let gh = h[12] | 0;
    let gl = h[13] | 0;
    let jh = h[14] | 0;
    let jl = h[15] | 0;
    for (let i = 0; i < 160; i += 2) {
      const s1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
      const s1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const low1 =
        (jl >>> 0) + (s1l >>> 0) + (((el & fl) ^ (~el & gl)) >>> 0) + SHA512_K[i + 1] + (w[i + 1] >>> 0);
      const high1 =
        (jh + s1h + ((eh & fh) ^ (~eh & gh)) + SHA512_K[i] + w[i] + ((low1 / 0x100000000) | 0)) | 0;
      const s0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
      const s0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const low2 = (low1 >>> 0) + (s0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0);
      const high2 = high1 + s0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + ((low2 / 0x100000000) | 0);
      jh = gh;
      jl = gl;
      gh = fh;
      gl = fl;
      fh = eh;
      fl = el;
      const lowE = (dl >>> 0) + (low1 >>> 0);
      eh = (dh + high1 + ((lowE / 0x100000000) | 0)) | 0;
      el = lowE | 0;
      dh = ch;
      dl = cl;
      ch = bh;
      cl = bl;
      bh = ah;
      bl = al;
      ah = high2 | 0;
      al = low2 | 0;
    }
    const sums = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, jh, jl];
    for (let i = 0; i < 16; i += 2) {
      const low = h[i + 1] + (sums[i + 1] >>> 0);
      h[i] += sums[i] + ((low / 0x100000000) | 0);
      h[i + 1] = low;
    }
  }
  return bigEndian(h);
}

/** The S-box, its inverse, and InvSubBytes with InvMixColumns of a column's first byte. */
interface AesTables {
  readonly sbox: Uint8Array;
  readonly inverse: Uint8Array;
  readonly columns: Uint32Array;
}

let tables: AesTables | undefined;

function aesTables(): AesTables {
  if (tables) return tables;
  // Powers and logarithms of 3, a generator of GF(2^8) (FIPS 197 §4.2).
  const power = new Uint8Array(255);
  const log = new Uint8Array(256);
  for (let i = 0, x = 1; i < 255; i++) {
    power[i] = x;
    log[x] = i;
    x ^= (x << 1) ^ (x & 0x80 ? 0x11b : 0);
  }
  const sbox = new Uint8Array(256);
  const inverse = new Uint8Array(256);
  const columns = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    const x = i === 0 ? 0 : power[(255 - log[i]) % 255];
    sbox[i] = x ^ (x << 1) ^ (x >> 7) ^ (x << 2) ^ (x >> 6) ^ (x << 3) ^ (x >> 5) ^ (x << 4) ^ (x >> 4) ^ 0x63;
    inverse[sbox[i]] = i;
  }
  for (let i = 1; i < 256; i++) {
    const times = (factor: number) => power[(log[i] + log[factor]) % 255];
    columns[sbox[i]] = (times(14) << 24) | (times(9) << 16) | (times(13) << 8) | times(11);
  }
  return (tables = { sbox, inverse, columns });
}

/** The round keys in the order decryption uses them (FIPS 197 §5.2, §5.3.5). */
function decryptionKeys(key: Uint8Array, { sbox, columns }: AesTables): Uint32Array {
  const size = key.length / 4;
  const w = new Uint32Array((size + 7) * 4);
  const view = new DataView(key.buffer, key.byteOffset, key.byteLength);
  const subWord = (x: number) =>
    (sbox[x >>> 24] << 24) | (sbox[(x >>> 16) & 255] << 16) | (sbox[(x >>> 8) & 255] << 8) | sbox[x & 255];
  for (let i = 0, rcon = 1; i < w.length; i++) {
    if (i < size) {
      w[i] = view.getUint32(i * 4);
      continue;
    }
    let x = w[i - 1];
    if (i % size === 0) {
      x = subWord(rotl(x, 8)) ^ (rcon << 24);
      rcon = (rcon << 1) ^ (rcon & 0x80 ? 0x11b : 0);
    } else if (size > 6 && i % size === 4) {
      x = subWord(x);
    }
    w[i] = w[i - size] ^ x;
  }
  const last = w.length - 4;
  return w.map((_, i) => {
    const x = w[last - (i & ~3) + (i & 3)];
    if (i < 4 || i >= last) return x;
    return (
      columns[sbox[x >>> 24]] ^
      rotl(columns[sbox[(x >>> 16) & 255]], 24) ^
      rotl(columns[sbox[(x >>> 8) & 255]], 16) ^
      rotl(columns[sbox[x & 255]], 8)
    );
  });
}

/**
 * AES-CBC decryption without padding. Like WebCrypto, rejects a key or an IV of
 * another length than AES has.
 */
export function aesCbcDecrypt(key: Uint8Array, iv: Uint8Array, ciphertext: Uint8Array): Bytes {
  if (![16, 24, 32].includes(key.length) || iv.length !== 16 || ciphertext.length % 16 !== 0) {
    throw new RangeError('AES-CBC: wrong key, IV or data length');
  }
  const aes = aesTables();
  const { inverse, columns } = aes;
  const keys = decryptionKeys(key, aes);
  const last = keys.length - 4;
  const input = new DataView(ciphertext.buffer, ciphertext.byteOffset, ciphertext.byteLength);
  const out = new Uint8Array(ciphertext.length);
  const output = new DataView(out.buffer);
  const ivView = new DataView(iv.buffer, iv.byteOffset, iv.byteLength);
  const chain = Int32Array.from({ length: 4 }, (_, i) => ivView.getInt32(i * 4));
  const state = new Int32Array(4);
  const next = new Int32Array(4);
  for (let offset = 0; offset < ciphertext.length; offset += 16) {
    for (let i = 0; i < 4; i++) state[i] = input.getInt32(offset + i * 4) ^ keys[i];
    for (let round = 4; round < last; round += 4) {
      for (let i = 0; i < 4; i++) {
        next[i] =
          columns[state[i] >>> 24] ^
          rotl(columns[(state[(i + 3) & 3] >>> 16) & 255], 24) ^
          rotl(columns[(state[(i + 2) & 3] >>> 8) & 255], 16) ^
          rotl(columns[state[(i + 1) & 3] & 255], 8) ^
          keys[round + i];
      }
      state.set(next);
    }
    for (let i = 0; i < 4; i++) {
      const x =
        (inverse[state[i] >>> 24] << 24) |
        (inverse[(state[(i + 3) & 3] >>> 16) & 255] << 16) |
        (inverse[(state[(i + 2) & 3] >>> 8) & 255] << 8) |
        inverse[state[(i + 1) & 3] & 255];
      output.setInt32(offset + i * 4, x ^ keys[last + i] ^ chain[i]);
      next[i] = input.getInt32(offset + i * 4);
    }
    chain.set(next);
  }
  return out;
}

/**
 * Lets the page paint and answer input during long work, which here runs on the
 * main thread. (A message, as the timers of a hidden tab are slowed down.)
 */
export function yieldToPage(): Promise<void> {
  return new Promise((resolve) => {
    const { port1, port2 } = new MessageChannel();
    port1.onmessage = () => {
      port1.close();
      resolve();
    };
    port2.postMessage(null);
  });
}
