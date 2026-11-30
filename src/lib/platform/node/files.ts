/** Node-only helpers (`excel-forge/node`). The only place allowed to import `node:*`. */
import { readFile, writeFile } from 'node:fs/promises';
import type { Workbook } from '../../core/workbook';
import { readXlsx } from '../../reader/index';
import type { ReadOptions } from '../../reader/index';
import { writeXlsx } from '../../writer/index';
import type { WriteOptions } from '../../writer/index';

export async function readXlsxFile(path: string, options?: ReadOptions): Promise<Workbook> {
  return readXlsx(await readFile(path), options);
}

export async function writeXlsxFile(workbook: Workbook, path: string, options?: WriteOptions): Promise<void> {
  await writeFile(path, await writeXlsx(workbook, options));
}
