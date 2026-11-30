import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as SheetCfb from 'cfb';
import { Workbook } from 'excel-forge';
import { decryptWorkbook, encryptWorkbook, isEncrypted } from 'excel-forge/crypto';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { readCfb, writeCfb } from '../src/lib/cfb/index';
import { EncryptedWorkbookError, InvalidValueError } from '../src/lib/core/errors';

const excelFile = new Uint8Array(readFileSync(new URL('./fixtures/enc-agile-excel.xlsx', import.meta.url)));

interface SheetJsCfbApi {
  utils: { cfb_new(): unknown; cfb_add(cfb: unknown, path: string, data: Uint8Array): void };
  write(cfb: unknown, opts: { type: 'buffer' }): Uint8Array;
}
const CFB = SheetCfb as unknown as SheetJsCfbApi;

async function sampleXlsx(rows = 1): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 42;
  for (let r = 2; r <= rows; r++) ws.getCell(`B${r}`).value = `row ${r} ${'x'.repeat(r % 40)}`;
  return writeXlsx(wb);
}

/** Independent Standard (Excel 2007, AES-128-ECB / SHA-1) encryptor built on node:crypto + SheetJS CFB. */
function standardEncrypt(zip: Uint8Array, password: string): Uint8Array {
  const sha1 = (...b: Uint8Array[]): Buffer => createHash('sha1').update(Buffer.concat(b)).digest();
  const u32 = (n: number): Buffer => {
    const b = Buffer.alloc(4);
    b.writeUInt32LE(n);
    return b;
  };
  const salt = randomBytes(16);
  let h = sha1(salt, Buffer.from(password, 'utf16le'));
  for (let i = 0; i < 50000; i++) h = sha1(u32(i), h);
  const hf = sha1(h, u32(0));
  const x = (b: number): Buffer => sha1(Buffer.alloc(64, b).map((v, i) => (i < 20 ? v ^ hf[i]! : v)));
  const key = Buffer.concat([x(0x36), x(0x5c)]).subarray(0, 16);
  const ecb = (d: Uint8Array): Buffer => {
    const c = createCipheriv('aes-128-ecb', key, null).setAutoPadding(false);
    return Buffer.concat([c.update(d), c.final()]);
  };
  const verifier = randomBytes(16);
  const csp = Buffer.from('Microsoft Enhanced RSA and AES Cryptographic Provider\0', 'utf16le');
  const header = Buffer.concat([u32(0x24), u32(0), u32(0x660e), u32(0x8004), u32(128), u32(0x18), u32(0), u32(0), csp]);
  const info = Buffer.concat([Buffer.from([3, 0, 2, 0]), u32(0x24), u32(header.length), header, u32(16), salt, ecb(verifier), u32(20), ecb(Buffer.concat([sha1(verifier), Buffer.alloc(12)]))]);
  const padded = Buffer.concat([zip, Buffer.alloc(Math.ceil(zip.length / 16) * 16 - zip.length)]);
  const pkg = Buffer.concat([u32(zip.length), u32(0), ecb(padded)]);
  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, '/EncryptionInfo', info);
  CFB.utils.cfb_add(cfb, '/EncryptedPackage', pkg);
  return new Uint8Array(CFB.write(cfb, { type: 'buffer' }));
}

describe('isEncrypted', () => {
  it('detects encrypted workbooks only', async () => {
    expect(isEncrypted(excelFile)).toBe(true);
    expect(isEncrypted(await sampleXlsx())).toBe(false);
    expect(isEncrypted(new Uint8Array(1000))).toBe(false);
    expect(isEncrypted(writeCfb([{ name: 'Workbook', data: new Uint8Array(10) }]))).toBe(false);
  });
});

describe('decryptWorkbook', () => {
  it('decrypts a workbook saved with a password by Excel (Agile, AES-256 / SHA-512)', async () => {
    const wb = await readXlsx(await decryptWorkbook(excelFile, 'secret'));
    const ws = wb.getWorksheet('Data')!;
    expect(ws.getCell('A1').value).toBe(42);
    expect(ws.getCell('B1').value).toBe('hello');
    expect(ws.getCell('A2').value).toBe(3.5);
  });

  it('rejects a wrong password with a typed error', async () => {
    await expect(decryptWorkbook(excelFile, 'Secret')).rejects.toThrow(InvalidValueError);
    await expect(decryptWorkbook(excelFile, '')).rejects.toThrow(/Wrong password/);
  });

  it('decrypts Standard encryption (Excel 2007, AES-128 / SHA-1)', async () => {
    const zip = await sampleXlsx(300);
    const file = standardEncrypt(zip, 'pässwörd');
    expect(isEncrypted(file)).toBe(true);
    expect(await decryptWorkbook(file, 'pässwörd')).toEqual(zip);
    await expect(decryptWorkbook(file, 'password')).rejects.toThrow(InvalidValueError);
  });

  it('the plain reader still refuses encrypted input', async () => {
    await expect(readXlsx(excelFile)).rejects.toThrow(EncryptedWorkbookError);
  });
});

describe('encryptWorkbook', () => {
  it('round-trips a workbook: write → encrypt → decrypt → read', async () => {
    const zip = await sampleXlsx();
    const enc = await encryptWorkbook(zip, 'secret');
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/enc-ours.xlsx', import.meta.url), enc);
    expect(isEncrypted(enc)).toBe(true);
    const plain = await decryptWorkbook(enc, 'secret');
    expect(plain).toEqual(zip);
    expect((await readXlsx(plain)).getWorksheet('S')!.getCell('A1').value).toBe(42);
    await expect(decryptWorkbook(enc, 'wrong')).rejects.toThrow(InvalidValueError);
  });

  it('handles multi-segment packages of any length', async () => {
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    for (const n of [1, 4095, 4096, 4097, 3 * 4096 + 17, 300_000]) {
      const data = new Uint8Array(randomBytes(n));
      expect(await decryptWorkbook(await encryptWorkbook(data, 'k'), 'k')).toEqual(data);
    }
    const zip = await sampleXlsx(2000);
    const enc = await encryptWorkbook(zip, 'p');
    writeFileSync(new URL('./output/enc-ours-big.xlsx', import.meta.url), enc);
    const back = await readXlsx(await decryptWorkbook(enc, 'p'));
    expect(back.getWorksheet('S')!.getCell('B1999').value).toBe(`row 1999 ${'x'.repeat(1999 % 40)}`);
  });

  it('writes the same DataSpaces streams as Excel and a valid HMAC (checked with node:crypto)', async () => {
    const enc = readCfb(await encryptWorkbook(await sampleXlsx(), 'secret'));
    const excel = readCfb(excelFile);
    for (const [path, data] of excel) if (path.startsWith('\u0006DataSpaces/')) expect(enc.get(path), path).toEqual(data);

    // Independently derive the secret key and verify dataIntegrity (MS-OFFCRYPTO 2.3.4.14).
    const xml = new TextDecoder().decode(enc.get('EncryptionInfo')!.subarray(8));
    const attr = (tag: string, name: string): Buffer => Buffer.from(new RegExp(`<${tag} [^>]*${name}="([^"]+)"`).exec(xml)![1]!, 'base64');
    const sha512 = (...b: Uint8Array[]): Buffer => createHash('sha512').update(Buffer.concat(b)).digest();
    const aes = (key: Uint8Array, iv: Uint8Array, data: Uint8Array): Buffer => {
      const d = createDecipheriv('aes-256-cbc', key, iv.subarray(0, 16)).setAutoPadding(false);
      return Buffer.concat([d.update(data), d.final()]);
    };
    const pwSalt = attr('p:encryptedKey', 'saltValue');
    let h = sha512(pwSalt, Buffer.from('secret', 'utf16le'));
    for (let i = 0; i < 100000; i++) {
      const it = Buffer.alloc(4);
      it.writeUInt32LE(i);
      h = sha512(it, h);
    }
    const kKey = sha512(h, Buffer.from('146e0be7abacd0d6', 'hex')).subarray(0, 32);
    const secret = aes(kKey, pwSalt, attr('p:encryptedKey', 'encryptedKeyValue'));
    const keySalt = attr('keyData', 'saltValue');
    const hmacKey = aes(secret, sha512(keySalt, Buffer.from('5fb2ad010cb9e1f6', 'hex')), attr('dataIntegrity', 'encryptedHmacKey'));
    const hmac = aes(secret, sha512(keySalt, Buffer.from('a0677f02b22c8433', 'hex')), attr('dataIntegrity', 'encryptedHmacValue'));
    expect(createHmac('sha512', hmacKey).update(enc.get('EncryptedPackage')!).digest()).toEqual(hmac);
  });

  it('validates the password', async () => {
    await expect(encryptWorkbook(new Uint8Array(10), '')).rejects.toThrow(InvalidValueError);
  });
});
