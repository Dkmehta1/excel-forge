/** Shared strings table (`xl/sharedStrings.xml`): plain strings and rich text, deduplicated. */
import { stableKey } from '../styles/intern';
import { fontXml } from '../styles/serialize';
import { MAIN_NS } from '../styles/serialize';
import { textElement } from '../xml/escape';
import { XmlSink } from '../xml/writer';
import type { RichTextValue } from '../core/types';

export function richTextXml(v: RichTextValue): string {
  let x = '';
  for (const run of v.richText) {
    x += `<r>${run.font ? fontXml(run.font, 'rPr', 'rFont') : ''}${textElement('t', run.text)}</r>`;
  }
  return x;
}

export class SharedStrings {
  private readonly index = new Map<string, number>();
  private readonly entries: string[] = [];
  /** Total number of cell references (the `count` attribute). */
  private refs = 0;

  add(text: string): number {
    this.refs++;
    let i = this.index.get(text);
    if (i === undefined) {
      i = this.entries.length;
      this.index.set(text, i);
      this.entries.push(textElement('t', text));
    }
    return i;
  }

  addRich(value: RichTextValue): number {
    this.refs++;
    const key = `\u0000rich${stableKey(value.richText)}`;
    let i = this.index.get(key);
    if (i === undefined) {
      i = this.entries.length;
      this.index.set(key, i);
      this.entries.push(richTextXml(value));
    }
    return i;
  }

  get size(): number {
    return this.entries.length;
  }

  toBytes(): Uint8Array {
    const sink = new XmlSink();
    sink.raw(`<sst xmlns="${MAIN_NS}" count="${this.refs}" uniqueCount="${this.entries.length}">`);
    for (const e of this.entries) sink.raw(`<si>${e}</si>`);
    sink.raw('</sst>');
    return sink.finish();
  }
}
