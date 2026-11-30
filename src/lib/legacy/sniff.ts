/** `readSpreadsheet(bytes)` — detect XLSX / XLSB / ODS / XLS from the bytes and read with the matching reader. */
import { EncryptedWorkbookError, InvalidFileError } from '../core/errors';
import type { Workbook } from '../core/workbook';
import { readXlsx } from '../reader/index';
import { utf8Decode } from '../platform/bytes';
import { resolveLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import type { LegacyReadOptions } from './common';
import { ODS_MIME, readOdsZip } from './ods';
import { parseBiff8 } from './xls';
import { readXlsbZip } from './xlsb';
import { readCfb } from '../cfb/index';

export type SpreadsheetFormat = 'xlsx' | 'xlsb' | 'ods' | 'xls' | 'encrypted' | 'unknown';

const CFB = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const isCfb = (b: Uint8Array): boolean => b.length >= 8 && CFB.every((x, i) => b[i] === x);
const isZip = (b: Uint8Array): boolean => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b && (b[2] === 3 || b[2] === 5) && (b[3] === 4 || b[3] === 6);

/** Format of a spreadsheet file, from its signature and (for ZIP packages) its part names. */
export async function sniffSpreadsheet(bytes: Uint8Array): Promise<SpreadsheetFormat> {
  if (isCfb(bytes)) {
    const names = [...readCfb(bytes).keys()].map((n) => n.toLowerCase());
    if (names.includes('encryptedpackage')) return 'encrypted';
    return names.includes('workbook') || names.includes('book') ? 'xls' : 'unknown';
  }
  if (!isZip(bytes)) return 'unknown';
  const zip = await openZip(bytes, resolveLimits());
  if (zip.has('xl/workbook.xml') || (zip.has('[Content_Types].xml') && !zip.has('xl/workbook.bin'))) return 'xlsx';
  if (zip.has('xl/workbook.bin')) return 'xlsb';
  if (zip.has('mimetype') && utf8Decode(await zip.read('mimetype')).trim().startsWith(ODS_MIME)) return 'ods';
  return zip.has('content.xml') ? 'ods' : 'unknown';
}

/** Read any supported spreadsheet: .xlsx / .xlsm (via `readXlsx`), .xlsb, .ods or .xls. */
export async function readSpreadsheet(bytes: Uint8Array, options: LegacyReadOptions = {}): Promise<Workbook> {
  if (isCfb(bytes)) {
    let stream: Uint8Array | undefined;
    for (const [name, data] of readCfb(bytes)) {
      const n = name.toLowerCase();
      if (n === 'encryptedpackage' || n === 'encryptioninfo') throw new EncryptedWorkbookError();
      if (n === 'workbook' || (n === 'book' && !stream)) stream = data;
    }
    if (!stream) throw new InvalidFileError('Compound file without a Workbook stream: not an Excel workbook');
    return parseBiff8(stream, options);
  }
  if (!isZip(bytes)) throw new InvalidFileError('Unrecognised spreadsheet format (neither a ZIP package nor a compound file)');
  const limits = resolveLimits(options.limits);
  const zip = await openZip(bytes, limits);
  if (zip.has('xl/workbook.bin') && !zip.has('xl/workbook.xml')) return readXlsbZip(zip, limits, options);
  if (!zip.has('[Content_Types].xml') && (zip.has('mimetype') || zip.has('content.xml'))) return readOdsZip(zip, limits, options);
  return readXlsx(bytes, {
    ...(options.limits ? { limits: options.limits } : {}),
    ...(options.dateMode ? { dateMode: options.dateMode } : {}),
    ...(options.cellDates !== undefined ? { cellDates: options.cellDates } : {}),
  });
}
