/** `xl/sharedStrings.xml` parser. Phonetic runs (`rPh`) are ignored, `_xHHHH_` decoded. */
import { LimitExceededError } from '../core/errors';
import type { RichTextRun, RichTextValue } from '../core/types';
import { decodeXstring } from '../xml/escape';
import { END, OPEN, XmlTokenizer, forEachChild } from '../xml/tokenizer';
import type { TokenizerLimits } from '../xml/tokenizer';
import { parseFont } from './styles-part';
import { streamSharedStringsXml } from './xml-stream';

export type SharedString = string | RichTextValue;

/** Parse the children of an `<si>` / `<is>` element (current OPEN token). */
export function parseStringItem(tok: XmlTokenizer): SharedString {
  let plain = '';
  const runs: RichTextRun[] = [];
  forEachChild(tok, (name) => {
    if (name === 't') plain += decodeXstring(tok.readText());
    else if (name === 'r') {
      let text = '';
      let font: RichTextRun['font'];
      forEachChild(tok, (child) => {
        if (child === 't') text += decodeXstring(tok.readText());
        else if (child === 'rPr') font = parseFont(tok);
      });
      runs.push(font && Object.keys(font).length ? { text, font } : { text });
    }
    // rPh / phoneticPr: skipped
  });
  if (runs.length === 0) return plain;
  if (plain) runs.unshift({ text: plain });
  return { richText: runs };
}

export function parseSharedStrings(text: string, limits: TokenizerLimits & { readonly maxSharedStrings: number }): SharedString[] {
  const tok = new XmlTokenizer(text, limits);
  const out: SharedString[] = [];
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.name !== 'si') continue;
    if (out.length >= limits.maxSharedStrings) {
      throw new LimitExceededError(`More than ${limits.maxSharedStrings} shared strings`);
    }
    out.push(parseStringItem(tok));
  }
  return out;
}

/** Same result as `parseSharedStrings`, but from a chunk stream: the part is never held as one string. */
export async function readSharedStringsStream(
  chunks: AsyncIterable<Uint8Array>,
  limits: TokenizerLimits & { readonly maxSharedStrings: number },
): Promise<SharedString[]> {
  const out: SharedString[] = [];
  await streamSharedStringsXml(chunks, (xml) => {
    const tok = new XmlTokenizer(xml, limits);
    for (let t = tok.next(); t !== END; t = tok.next()) {
      if (t !== OPEN || tok.name !== 'si') continue;
      if (out.length >= limits.maxSharedStrings) throw new LimitExceededError(`More than ${limits.maxSharedStrings} shared strings`);
      out.push(parseStringItem(tok));
    }
  });
  return out;
}
