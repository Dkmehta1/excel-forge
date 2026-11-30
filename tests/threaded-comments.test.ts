import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addNote, addThreadedComment, getNotes, getThreadedComments, notesReader, replyToComment } from 'excel-forge/comments';
import { partNames, partText } from './helpers';

describe('threaded comments', () => {
  it('writes threadedComments + persons + legacy fallback and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Review');
    const ws2 = wb.addWorksheet('Second');
    ws.getCell('B2').value = 1200;
    addThreadedComment(ws, 'B2', { author: 'Asha', text: 'Is this the final number?', date: new Date('2026-01-05T09:30:00Z'), replies: [{ author: 'Ben', text: 'Yes — approved.' }] });
    replyToComment(ws, 'B2', { author: 'Asha', text: 'Thanks!' });
    addThreadedComment(ws, 'C4', { author: 'Ben', text: 'Resolved one', done: true });
    addNote(ws, 'A1', { text: 'Plain note', author: 'Ops' });
    addThreadedComment(ws2, 'A1', { author: 'Chen', text: 'Other sheet' });

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/threaded-comments.xlsx', import.meta.url), out);

    const names = await partNames(out);
    expect(names).toContain('xl/threadedComments/threadedComment1.xml');
    expect(names).toContain('xl/threadedComments/threadedComment2.xml');
    expect(names.filter((n) => n === 'xl/persons/person.xml')).toHaveLength(1);
    const persons = await partText(out, 'xl/persons/person.xml');
    for (const p of ['Asha', 'Ben', 'Chen']) expect(persons).toContain(`displayName="${p}"`);
    const tc = await partText(out, 'xl/threadedComments/threadedComment1.xml');
    expect(tc).toContain('dT="2026-01-05T09:30:00.00"');
    expect(tc.match(/parentId=/g)).toHaveLength(2);
    expect(tc).toContain('done="1"');
    const legacy = await partText(out, 'xl/comments1.xml');
    expect(legacy).toMatch(/<author>tc=\{[0-9A-F-]{36}\}<\/author>/);
    expect(legacy).toContain('Reply:');
    expect(await partText(out, 'xl/_rels/workbook.xml.rels')).toContain('relationships/person');

    const back = await readXlsx(out, { features: [notesReader] });
    const threads = getThreadedComments(back.getWorksheet('Review')!);
    expect(threads).toHaveLength(2);
    const b2 = threads.find((t) => t.address === 'B2')!;
    expect(b2.thread!.map((e) => `${e.author}: ${e.text}`)).toEqual(['Asha: Is this the final number?', 'Ben: Yes — approved.', 'Asha: Thanks!']);
    expect(b2.thread![0]!.date!.toISOString()).toBe('2026-01-05T09:30:00.000Z');
    expect(threads.find((t) => t.address === 'C4')!.done).toBe(true);
    expect(getNotes(back.getWorksheet('Review')!).find((n) => n.address === 'A1')!.text).toBe('Plain note');
    expect(getThreadedComments(back.getWorksheet('Second')!)[0]!.thread![0]!.author).toBe('Chen');

    // write → read → write keeps the ids
    const again = await partText(await writeXlsx(back), 'xl/threadedComments/threadedComment1.xml');
    expect(again).toBe(tc);
  });

  it('output is reproducible', async () => {
    const make = async (): Promise<Uint8Array> => {
      const wb = new Workbook();
      addThreadedComment(wb.addWorksheet('S'), 'A1', { author: 'X', text: 'hi', date: new Date('2026-02-01T00:00:00Z') });
      return writeXlsx(wb);
    };
    expect(await make()).toEqual(await make());
  });
});
