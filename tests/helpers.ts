import { DEFAULT_LIMITS } from '../src/lib/zip/limits';
import { openZip } from '../src/lib/zip/reader';

/** Text of one part of an XLSX package. */
export async function partText(bytes: Uint8Array, name: string): Promise<string> {
  const zip = await openZip(bytes, DEFAULT_LIMITS);
  return new TextDecoder().decode(await zip.read(name));
}

export async function partNames(bytes: Uint8Array): Promise<readonly string[]> {
  return (await openZip(bytes, DEFAULT_LIMITS)).names;
}
