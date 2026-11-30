/**
 * Password-to-open workbooks (MS-OFFCRYPTO): decrypt Agile (Excel 2010+) and Standard (Excel 2007)
 * encryption, encrypt with Agile AES-256 / SHA-512. WebCrypto only (Node 20+ and browsers).
 */
import { isCfb, openCfb, writeCfb, type CfbEntry } from '../cfb/index';
import { InvalidFileError, InvalidValueError, LimitExceededError, UnsupportedFeatureError } from '../core/errors';
import { concatBytes, utf8Decode, utf8Encode } from '../platform/bytes';
import { spin } from './spin';

type Bytes = Uint8Array<ArrayBuffer>;
type Attrs = Map<string, string>;

const subtle = (): SubtleCrypto => globalThis.crypto.subtle;
const random = (n: number): Bytes => globalThis.crypto.getRandomValues(new Uint8Array(n));
const cat = (parts: readonly Uint8Array[]): Bytes => concatBytes(parts) as Bytes;
const view = (b: Uint8Array): DataView => new DataView(b.buffer, b.byteOffset, b.byteLength);
const hex = (s: string): Bytes => Uint8Array.from(s.match(/../g) ?? [], (h) => parseInt(h, 16));
const le32 = (n: number): Bytes => {
  const b = new Uint8Array(4);
  view(b).setUint32(0, n, true);
  return b;
};
const align = (n: number): number => Math.ceil(n / 16) * 16;
const digest = async (alg: string, parts: readonly Uint8Array[]): Promise<Bytes> => new Uint8Array(await subtle().digest(alg, cat(parts)));
const bad = (why: string): never => {
  throw new InvalidFileError(`Invalid encrypted workbook: ${why}`);
};
const wrongPassword = (): never => {
  throw new InvalidValueError('Wrong password: the workbook could not be decrypted');
};

/** Truncate, or pad with 0x36 (MS-OFFCRYPTO 2.3.4.11 / 2.3.4.12). */
function fit(b: Uint8Array, n: number, pad = 0x36): Bytes {
  const out = new Uint8Array(n).fill(pad);
  out.set(b.subarray(0, n));
  return out;
}

function equal(a: Uint8Array, b: Uint8Array): boolean {
  let diff = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) diff |= a[i]! ^ (b[i] ?? 0);
  return diff === 0;
}

function base64(b: Uint8Array): string {
  let s = '';
  for (const x of b) s += String.fromCharCode(x);
  return btoa(s);
}

function unbase64(s: string | undefined): Bytes {
  try {
    return Uint8Array.from(atob(s ?? '?'), (c) => c.charCodeAt(0));
  } catch {
    return bad('bad base64 value');
  }
}

// --- AES-CBC without padding on top of WebCrypto (which always uses PKCS#7) ---

const aesKey = (raw: Uint8Array): Promise<CryptoKey> => subtle().importKey('raw', raw as Bytes, 'AES-CBC', false, ['encrypt', 'decrypt']);

/** Encrypt block-aligned data: WebCrypto appends one full padding block, which is dropped. */
async function encrypt(key: CryptoKey, iv: Uint8Array, data: Uint8Array): Promise<Bytes> {
  return new Uint8Array(await subtle().encrypt({ name: 'AES-CBC', iv: iv as Bytes }, key, data as Bytes), 0, data.length);
}

/** Decrypt block-aligned data: append E(pad ⊕ lastBlock) so WebCrypto finds valid PKCS#7 padding. */
async function decrypt(key: CryptoKey, iv: Uint8Array, data: Uint8Array): Promise<Bytes> {
  if (data.length % 16) bad('ciphertext is not block aligned');
  if (!data.length) return new Uint8Array(0);
  const pad = await encrypt(key, data.subarray(-16), new Uint8Array(16).fill(16));
  return new Uint8Array(await subtle().decrypt({ name: 'AES-CBC', iv: iv as Bytes }, key, cat([data, pad])));
}

/** AES-ECB decrypt = CBC decrypt (IV 0), then undo the chaining XOR. */
async function decryptEcb(key: CryptoKey, data: Uint8Array): Promise<Bytes> {
  const out = await decrypt(key, new Uint8Array(16), data);
  for (let i = 16; i < out.length; i++) out[i]! ^= data[i - 16]!;
  return out;
}

function utf16(s: string): Bytes {
  const out = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) view(out).setUint16(i * 2, s.charCodeAt(i), true);
  return out;
}

/** H(salt + password), spun `count` times. */
async function passwordHash(alg: string, salt: Uint8Array, password: string, count: number): Promise<Uint8Array> {
  if (count > 10_000_000) throw new LimitExceededError(`Encryption spin count ${count} exceeds 10000000`);
  return spin(alg, await digest(alg, [salt, utf16(password)]), count);
}

/** Agile password keys: H(Hn + blockKey) fitted to the key size, one per block key. */
async function agileKeys(alg: string, salt: Uint8Array, password: string, count: number, bytes: number): Promise<CryptoKey[]> {
  const h = await passwordHash(alg, salt, password, count);
  return Promise.all(['fea7d2763b4b9e79', 'd7aa0f6d3061344e', '146e0be7abacd0d6'].map(async (b) => aesKey(fit(await digest(alg, [h, hex(b)]), bytes))));
}

/** The encrypted package: LE64 size, then ciphertext. */
function packageSize(pkg: Uint8Array): number {
  if (pkg.length < 8) bad('EncryptedPackage too short');
  const size = view(pkg).getUint32(0, true) + view(pkg).getUint32(4, true) * 0x100000000;
  if (8 + align(size) > pkg.length) bad('EncryptedPackage is truncated');
  return size;
}

// --- Agile (EncryptionInfo 4.4, XML) ---

function elements(xml: string, tag: string): Attrs[] {
  return [...xml.matchAll(new RegExp(`<(?:[\\w.-]+:)?${tag}\\s([^>]*)>`, 'g'))].map(
    (m) => new Map([...m[1]!.matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)].map((a) => [a[1]!, a[2]!])),
  );
}

function int(a: Attrs, name: string): number {
  const n = Number(a.get(name));
  return Number.isInteger(n) && n > 0 ? n : bad(`missing or invalid ${name}`);
}

/** Validated cipher parameters of a keyData / encryptedKey element. */
function params(a: Attrs): { alg: string; keyBytes: number; salt: Bytes } {
  const hash = a.get('hashAlgorithm') ?? '';
  const keyBits = int(a, 'keyBits');
  if (
    a.get('cipherAlgorithm') !== 'AES' ||
    a.get('cipherChaining') !== 'ChainingModeCBC' ||
    int(a, 'blockSize') !== 16 ||
    ![128, 192, 256].includes(keyBits) ||
    !/^SHA(1|256|384|512)$/.test(hash)
  ) {
    throw new UnsupportedFeatureError(`Unsupported workbook encryption (${a.get('cipherAlgorithm')}-${keyBits} ${a.get('cipherChaining')} ${hash})`);
  }
  return { alg: `SHA-${hash.slice(3)}`, keyBytes: keyBits / 8, salt: unbase64(a.get('saltValue')) };
}

async function decryptAgile(info: Uint8Array, pkg: Uint8Array, password: string): Promise<Uint8Array> {
  const xml = utf8Decode(info.subarray(8));
  const kd = elements(xml, 'keyData')[0];
  const ek = elements(xml, 'encryptedKey').find((a) => a.has('spinCount'));
  if (!kd || !ek) bad('no password key encryptor');
  const p = params(ek!);
  const iv = fit(p.salt, 16);
  const [kInput, kValue, kKey] = await agileKeys(p.alg, p.salt, password, int(ek!, 'spinCount'), p.keyBytes);
  const input = (await decrypt(kInput!, iv, unbase64(ek!.get('encryptedVerifierHashInput')))).subarray(0, p.salt.length);
  const expected = await decrypt(kValue!, iv, unbase64(ek!.get('encryptedVerifierHashValue')));
  const actual = await digest(p.alg, [input]);
  if (!equal(actual, expected.subarray(0, actual.length))) wrongPassword();

  const d = params(kd!);
  const key = await aesKey((await decrypt(kKey!, iv, unbase64(ek!.get('encryptedKeyValue')))).subarray(0, d.keyBytes));
  const size = packageSize(pkg);
  const end = 8 + align(size);
  const parts = await Promise.all(
    Array.from({ length: Math.ceil(size / 4096) }, async (_, i) =>
      decrypt(key, fit(await digest(d.alg, [d.salt, le32(i)]), 16), pkg.subarray(8 + i * 4096, Math.min(end, 8 + (i + 1) * 4096))),
    ),
  );
  return cat(parts).subarray(0, size);
}

// --- Standard (EncryptionInfo 2.2 / 3.2 / 4.2, binary, AES-ECB + SHA-1) ---

async function decryptStandard(info: Uint8Array, pkg: Uint8Array, password: string): Promise<Uint8Array> {
  const dv = view(info);
  if (info.length < 32) bad('EncryptionInfo too short');
  const h = 12;
  const flags = dv.getUint32(h, true);
  const alg = dv.getUint32(h + 8, true);
  const hash = dv.getUint32(h + 12, true);
  const keyBits = dv.getUint32(h + 16, true) || 128;
  if (!(flags & 0x20) || (alg && (alg < 0x660e || alg > 0x6610)) || (hash && hash !== 0x8004) || ![128, 192, 256].includes(keyBits)) {
    throw new UnsupportedFeatureError('Unsupported Standard encryption: only AES with SHA-1 is supported');
  }
  const v = h + dv.getUint32(8, true);
  if (v + 4 > info.length) bad('EncryptionVerifier missing');
  const saltSize = dv.getUint32(v, true);
  if (v + 24 + saltSize + 32 > info.length) bad('EncryptionVerifier truncated');
  const salt = info.subarray(v + 4, v + 4 + saltSize);

  const hn = await digest('SHA-1', [await passwordHash('SHA-1', salt, password, 50000), le32(0)]);
  const derive = (b: number): Promise<Bytes> => digest('SHA-1', [fit(hn, 64, b).map((x, i) => (i < 20 ? x ^ b : x))]);
  const key = await aesKey(cat([await derive(0x36), await derive(0x5c)]).subarray(0, keyBits / 8));
  const verifier = await decryptEcb(key, info.subarray(v + 4 + saltSize, v + 20 + saltSize));
  const expected = await decryptEcb(key, info.subarray(v + 24 + saltSize, v + 56 + saltSize));
  if (!equal(await digest('SHA-1', [verifier]), expected.subarray(0, 20))) wrongPassword();
  const size = packageSize(pkg);
  return (await decryptEcb(key, pkg.subarray(8, 8 + align(size)))).subarray(0, size);
}

// --- Public API ---

/** True when `bytes` is a password-protected OOXML workbook (CFB with EncryptionInfo + EncryptedPackage). */
export function isEncrypted(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) return false;
  try {
    const dir = openCfb(bytes);
    return dir.has('EncryptionInfo') && dir.has('EncryptedPackage');
  } catch {
    return false;
  }
}

/**
 * Decrypt a password-protected workbook to its plain .xlsx (ZIP) bytes, ready for `readXlsx`.
 * Throws InvalidValueError on a wrong password.
 */
export async function decryptWorkbook(bytes: Uint8Array, password: string): Promise<Uint8Array> {
  const dir = openCfb(bytes);
  const info = dir.get('EncryptionInfo')?.();
  const pkg = dir.get('EncryptedPackage')?.();
  if (!info || !pkg || info.length < 8) bad('no EncryptionInfo / EncryptedPackage streams');
  const major = view(info!).getUint16(0, true);
  const minor = view(info!).getUint16(2, true);
  if (major === 4 && minor === 4) return decryptAgile(info!, pkg!, password);
  if (minor === 2 && major >= 2 && major <= 4) return decryptStandard(info!, pkg!, password);
  throw new UnsupportedFeatureError(`Unsupported workbook encryption version ${major}.${minor}`);
}

const NS = 'http://schemas.microsoft.com/office/2006/';

/** Data spaces streams Excel expects next to the encrypted package (MS-OFFCRYPTO 2.1, 2.3.4.1). */
function dataSpaces(): CfbEntry[] {
  // u32 numbers and length-prefixed UTF-16 strings padded to 4 bytes.
  const build = (parts: readonly (number | string)[]): Uint8Array => {
    const out: number[] = [];
    const u32 = (n: number): void => void out.push(n & 255, (n >> 8) & 255, (n >> 16) & 255, n >>> 24);
    for (const p of parts) {
      if (typeof p === 'number') u32(p);
      else {
        u32(p.length * 2);
        for (let i = 0; i < p.length; i++) out.push(p.charCodeAt(i), 0);
        while (out.length % 4) out.push(0);
      }
    }
    return new Uint8Array(out);
  };
  const ds = '\u0006DataSpaces/';
  return [
    { name: `${ds}Version`, data: build(['Microsoft.Container.DataSpaces', 1, 1, 1]) },
    { name: `${ds}DataSpaceMap`, data: build([8, 1, 104, 1, 0, 'EncryptedPackage', 'StrongEncryptionDataSpace']) },
    { name: `${ds}DataSpaceInfo/StrongEncryptionDataSpace`, data: build([8, 1, 'StrongEncryptionTransform']) },
    {
      name: `${ds}TransformInfo/StrongEncryptionTransform/\u0006Primary`,
      data: build([88, 1, '{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}', 'Microsoft.Container.EncryptionTransform', 1, 1, 1, 0, 0, 0, 4]),
    },
  ];
}

/**
 * Encrypt plain .xlsx bytes with a password (Agile encryption: AES-256-CBC, SHA-512, spin count 100 000,
 * HMAC data integrity), producing a compound file Excel opens with that password.
 */
export async function encryptWorkbook(xlsx: Uint8Array, password: string): Promise<Uint8Array> {
  if (!password || password.length > 255) throw new InvalidValueError('Password must be 1 to 255 characters long');
  const alg = 'SHA-512';
  const [secret, keySalt, pwSalt, input, hmacKey] = [32, 16, 16, 16, 64].map(random) as [Bytes, Bytes, Bytes, Bytes, Bytes];
  const key = await aesKey(secret);
  const iv = async (block: Uint8Array): Promise<Bytes> => fit(await digest(alg, [keySalt, block]), 16);

  const size = new Uint8Array(8);
  view(size).setUint32(0, xlsx.length, true);
  view(size).setUint32(4, Math.floor(xlsx.length / 0x100000000), true);
  const segments = await Promise.all(
    Array.from({ length: Math.ceil(xlsx.length / 4096) }, async (_, i) => {
      const seg = xlsx.subarray(i * 4096, (i + 1) * 4096);
      return encrypt(key, await iv(le32(i)), fit(seg, align(seg.length), 0));
    }),
  );
  const pkg = cat([size].concat(segments));

  const [kInput, kValue, kKey] = await agileKeys(alg, pwSalt, password, 100000, 32);
  const hmac = await subtle().sign('HMAC', await subtle().importKey('raw', hmacKey, { name: 'HMAC', hash: alg }, false, ['sign']), pkg);
  const b64 = async (k: CryptoKey, ivBytes: Uint8Array, data: Uint8Array): Promise<string> => base64(await encrypt(k, ivBytes, data));
  const common = `saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="`;
  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="${NS}encryption" xmlns:p="${NS}keyEncryptor/password" xmlns:c="${NS}keyEncryptor/certificate">` +
    `<keyData ${common}${base64(keySalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${await b64(key, await iv(hex('5fb2ad010cb9e1f6')), hmacKey)}" encryptedHmacValue="${await b64(key, await iv(hex('a0677f02b22c8433')), new Uint8Array(hmac))}"/>` +
    `<keyEncryptors><keyEncryptor uri="${NS}keyEncryptor/password"><p:encryptedKey spinCount="100000" ${common}${base64(pwSalt)}"` +
    ` encryptedVerifierHashInput="${await b64(kInput!, pwSalt, input)}"` +
    ` encryptedVerifierHashValue="${await b64(kValue!, pwSalt, await digest(alg, [input]))}"` +
    ` encryptedKeyValue="${await b64(kKey!, pwSalt, secret)}"/></keyEncryptor></keyEncryptors></encryption>`;
  return writeCfb([
    ...dataSpaces(),
    { name: 'EncryptionInfo', data: cat([hex('0400040040000000'), utf8Encode(xml)]) },
    { name: 'EncryptedPackage', data: pkg },
  ]);
}
