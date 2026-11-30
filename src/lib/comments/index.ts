/**
 * Cell notes / comments (`excel-forge/comments`): the classic yellow notes, with author, rich text,
 * box size and visibility. Written as a comments part plus the legacy VML drawing Excel uses to
 * render the boxes; read back from the comments part.
 */
import { formatAddress, parseAddress } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import type { RichTextRun } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { R_NS } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { MAIN_NS, fontXml } from '../styles/serialize';
import { decodeXstring, escapeAttr, textElement } from '../xml/escape';
import { END, OPEN, XmlTokenizer, forEachChild } from '../xml/tokenizer';
import { XML_DECLARATION } from '../xml/writer';
import { parseFont } from '../reader/styles-part';

export interface NoteOptions {
  /** Plain text or rich text runs. */
  readonly text: string | readonly RichTextRun[];
  readonly author?: string;
  /** Box size in points (default 108 × 59.25, Excel's default). */
  readonly width?: number;
  readonly height?: number;
  /** Always show the box (default: show on hover). */
  readonly visible?: boolean;
}

export interface Note extends NoteOptions {
  readonly address: string;
  /** Present when the note is a threaded comment (first entry = the comment, the rest = replies). */
  readonly thread?: readonly ThreadEntry[];
  /** Threaded comment marked resolved. */
  readonly done?: boolean;
}

export interface ThreadEntry {
  readonly text: string;
  readonly author: string;
  readonly date?: Date;
  /** GUID "{…}"; generated deterministically when omitted. */
  readonly id?: string;
}

export interface ThreadedCommentOptions extends ThreadEntry {
  readonly replies?: readonly ThreadEntry[];
  readonly done?: boolean;
}

type Notes = Map<string, Note>;

const COMMENTS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const TC_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const PERSON_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
const PERSON_PART = 'xl/persons/person.xml';
const LEGACY_HINT =
  '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ';

/** Deterministic GUID from a seed (FNV-1a based) — reproducible output, no crypto needed. */
function guid(seed: string): string {
  let hex = '';
  for (let round = 0; hex.length < 32; round++) {
    let h = 0x811c9dc5 ^ round;
    for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 0x01000193);
    hex += (h >>> 0).toString(16).padStart(8, '0');
  }
  const x = hex.toUpperCase();
  return `{${x.slice(0, 8)}-${x.slice(8, 12)}-4${x.slice(13, 16)}-A${x.slice(17, 20)}-${x.slice(20, 32)}}`;
}

const isoDate = (d: Date): string => `${d.toISOString().slice(0, 22)}`;

/** Persons collected across all sheets of one write (the persons part is workbook-wide). */
const personsByWrite = new WeakMap<object, Map<string, string>>();
const VML_CT = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

function plain(n: NoteOptions): string {
  return typeof n.text === 'string' ? n.text : n.text.map((r) => r.text).join('');
}

export const notesHandler: FeatureHandler<Notes> = {
  key: 'comments',
  slot: 'legacyDrawing',
  create: (): Notes => new Map(),
  isEmpty: (d: Notes): boolean => d.size === 0,
  writeSheet(ctx, notes: Notes): void {
    const commentsPart = ctx.parts.allocate('xl/comments', '.xml');
    const n = commentsPart.slice('xl/comments'.length, -4);
    const vmlPart = `xl/drawings/vmlDrawing${n}.vml`;

    const authors: string[] = [];
    const authorId = (a: string): number => {
      let i = authors.indexOf(a);
      if (i < 0) i = authors.push(a) - 1;
      return i;
    };
    const list = [...notes.values()].sort((x, y) => {
      const a = parseAddress(x.address);
      const b = parseAddress(y.address);
      return a.row - b.row || a.col - b.col;
    });
    let items = '';
    let threaded = '';
    let persons = personsByWrite.get(ctx.parts);
    for (const note of list) {
      if (note.thread?.length) {
        if (!persons) personsByWrite.set(ctx.parts, (persons = new Map()));
        const people = persons;
        const ids = note.thread.map((e, i) => e.id ?? guid(`${ctx.sheetIndex}:${note.address}:${i}:${e.author}:${e.text}`));
        const rootId = ids[0] as string;
        note.thread.forEach((e, i) => {
          let personId = people.get(e.author);
          if (!personId) people.set(e.author, (personId = guid(`person:${e.author}`)));
          threaded +=
            `<threadedComment ref="${note.address}"${e.date ? ` dT="${isoDate(e.date)}"` : ''} personId="${personId}" id="${ids[i]}"` +
            `${i > 0 ? ` parentId="${rootId}"` : note.done ? ' done="1"' : ''}>${textElement('text', e.text)}</threadedComment>`;
        });
        // Legacy fallback that older Excel versions (and other apps) show as a plain note.
        const [first, ...replies] = note.thread as [ThreadEntry, ...ThreadEntry[]];
        const legacy = LEGACY_HINT + first.text + replies.map((r) => `\nReply:\n    ${r.text}`).join('');
        items += `<comment ref="${note.address}" authorId="${authorId(`tc=${rootId}`)}"><text>${textElement('t', legacy)}</text></comment>`;
        continue;
      }
      const id = authorId(note.author ?? '');
      // Plain text is written as one run in Excel's default note font, like Excel itself does.
      const runs = typeof note.text === 'string'
        ? `<r><rPr><sz val="9"/><rFont val="Tahoma"/><family val="2"/></rPr>${textElement('t', note.text)}</r>`
        : note.text.map((r) => `<r>${r.font ? fontXml(r.font, 'rPr', 'rFont') : ''}${textElement('t', r.text)}</r>`).join('');
      items += `<comment ref="${note.address}" authorId="${id}"><text>${runs}</text></comment>`;
    }
    const comments =
      `${XML_DECLARATION}<comments xmlns="${MAIN_NS}"><authors>${authors.map((a) => `<author>${escapeAttr(a)}</author>`).join('')}</authors>` +
      `<commentList>${items}</commentList></comments>`;

    const idBase = 1024 * (ctx.sheetIndex + 1);
    let shapes = '';
    list.forEach((note, i) => {
      const { row, col } = parseAddress(note.address);
      const w = note.width ?? 108;
      const h = note.height ?? 59.25;
      // Anchor: LeftCol, LeftOff, TopRow, TopOff, RightCol, RightOff, BottomRow, BottomOff (0-based).
      const top = Math.max(0, row - 2);
      const anchor = `${col}, 15, ${top}, 10, ${col + Math.max(1, Math.round(w / 48))}, 15, ${top + Math.max(2, Math.round(h / 15))}, 4`;
      shapes +=
        `<v:shape id="_x0000_s${idBase + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:${w}pt;height:${h}pt;z-index:${i + 1};visibility:${note.visible ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">` +
        '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
        '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill>` +
        `<x:Row>${row - 1}</x:Row><x:Column>${col - 1}</x:Column>${note.visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`;
    });
    const vml =
      '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
      `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${ctx.sheetIndex + 1}"/></o:shapelayout>` +
      '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
      `${shapes}</xml>`;

    ctx.parts.add(commentsPart, utf8Encode(comments));
    ctx.parts.add(vmlPart, utf8Encode(vml));
    ctx.contentTypes.addOverride(commentsPart, COMMENTS_CT);
    ctx.contentTypes.addDefault('vml', VML_CT);
    ctx.rels.add(`${R_NS}/comments`, `../comments${n}.xml`);
    if (threaded && persons) {
      const tcPart = `xl/threadedComments/threadedComment${n}.xml`;
      ctx.parts.add(tcPart, utf8Encode(`${XML_DECLARATION}<ThreadedComments xmlns="${TC_NS}" xmlns:x="${MAIN_NS}">${threaded}</ThreadedComments>`));
      ctx.contentTypes.addOverride(tcPart, 'application/vnd.ms-excel.threadedcomments+xml');
      ctx.rels.add(TC_REL, `../threadedComments/threadedComment${n}.xml`);
      const people = [...persons].map(([name, id]) => `<person displayName="${escapeAttr(name)}" id="${id}" userId="${escapeAttr(name)}" providerId="None"/>`).join('');
      ctx.parts.set(PERSON_PART, utf8Encode(`${XML_DECLARATION}<personList xmlns="${TC_NS}" xmlns:x="${MAIN_NS}">${people}</personList>`));
      ctx.contentTypes.addOverride(PERSON_PART, 'application/vnd.ms-excel.person+xml');
      ctx.parts.addWorkbookRel(PERSON_REL, 'persons/person.xml');
    }
    const vmlId = ctx.rels.add(`${R_NS}/vmlDrawing`, `../drawings/vmlDrawing${n}.vml`);
    ctx.xml.raw(`<legacyDrawing r:id="${vmlId}"/>`);
  },
};

/** Attach a note to a cell ("B2"). Replaces an existing note on that cell. */
export function addNote(sheet: Worksheet, address: string, note: NoteOptions | string): Note {
  const { row, col } = parseAddress(address);
  const opts: NoteOptions = typeof note === 'string' ? { text: note } : note;
  if (plain(opts).length > 32_767) throw new InvalidValueError('Note text longer than 32,767 characters');
  const stored: Note = { ...opts, address: formatAddress(row, col) };
  sheet.extension(notesHandler).set(stored.address, stored);
  return stored;
}

export function removeNote(sheet: Worksheet, address: string): void {
  const { row, col } = parseAddress(address);
  sheet.extension(notesHandler).delete(formatAddress(row, col));
}

export function getNotes(sheet: Worksheet): readonly Note[] {
  return [...sheet.extension(notesHandler).values()];
}

/**
 * Add a threaded comment (Excel 365 "New Comment") with optional replies. Older Excel versions and
 * other apps show it as a plain note. Replaces any note on that cell.
 */
export function addThreadedComment(sheet: Worksheet, address: string, comment: ThreadedCommentOptions): Note {
  const { row, col } = parseAddress(address);
  const { replies = [], done, ...first } = comment;
  const now = new Date();
  const thread: ThreadEntry[] = [first, ...replies].map((e) => (e.date ? e : { ...e, date: now }));
  if (thread.some((e) => e.text.length > 32_767 || !e.author)) throw new InvalidValueError('Threaded comments need an author and at most 32,767 characters');
  const stored: Note = { text: first.text, author: first.author, address: formatAddress(row, col), thread, ...(done ? { done } : {}) };
  sheet.extension(notesHandler).set(stored.address, stored);
  return stored;
}

/** Add a reply to an existing threaded comment. */
export function replyToComment(sheet: Worksheet, address: string, reply: ThreadEntry): Note {
  const { row, col } = parseAddress(address);
  const key = formatAddress(row, col);
  const note = sheet.extension(notesHandler).get(key);
  if (!note?.thread) throw new InvalidValueError(`No threaded comment at ${key}`);
  const next: Note = { ...note, thread: [...note.thread, reply.date ? reply : { ...reply, date: new Date() }] };
  sheet.extension(notesHandler).set(key, next);
  return next;
}

/** Threaded comments of a sheet (notes without a thread are left out). */
export function getThreadedComments(sheet: Worksheet): readonly Note[] {
  return getNotes(sheet).filter((n) => n.thread);
}

/** Reader feature: `readXlsx(bytes, { features: [notesReader] })`. */
export const notesReader: ReaderFeature = {
  key: 'comments',
  elements: ['legacyDrawing'],
  readSheet(ctx): void {
    const rel = [...ctx.rels.values()].find((r) => !r.external && r.type.endsWith('/comments'));
    if (!rel) return;
    ctx.defer(async () => {
      const tok = new XmlTokenizer(await ctx.readPart(rel.target), { maxXmlDepth: 64, maxAttributes: 100, maxTextLength: 1 << 24 });
      const authors: string[] = [];
      for (let t = tok.next(); t !== END; t = tok.next()) {
        if (t !== OPEN) continue;
        if (tok.name === 'author') authors.push(tok.readText());
        else if (tok.name === 'comment') {
          const ref = tok.attrs['ref'];
          const author = authors[parseIntOr0(tok.attrs['authorId'])];
          const runs: RichTextRun[] = [];
          let plainText = '';
          forEachChild(tok, (n) => {
            if (n !== 'text') return;
            forEachChild(tok, (part) => {
              if (part === 't') plainText += decodeXstring(tok.readText());
              else if (part === 'r') {
                let text = '';
                let font: RichTextRun['font'];
                forEachChild(tok, (rc) => {
                  if (rc === 't') text += decodeXstring(tok.readText());
                  else if (rc === 'rPr') font = parseFont(tok);
                });
                runs.push(font && Object.keys(font).length ? { text, font } : { text });
              }
            });
          });
          if (!ref) continue;
          const isDefaultFont = (f: RichTextRun['font']): boolean =>
            !f || (f.name === 'Tahoma' && f.size === 9 && Object.keys(f).every((k) => k === 'name' || k === 'size' || k === 'family'));
          const single = runs.length === 1 && !plainText && isDefaultFont(runs[0]?.font);
          const text: NoteOptions['text'] = single ? (runs[0] as RichTextRun).text : runs.length ? (plainText ? [{ text: plainText }, ...runs] : runs) : plainText;
          addNote(ctx.sheet, ref, author ? { text, author } : { text });
        }
      }
      const tcRel = [...ctx.rels.values()].find((r) => !r.external && r.type === TC_REL);
      if (tcRel) await readThreads(ctx.sheet, await ctx.readPart(tcRel.target), ctx.readPart);
    });
  },
};

async function readThreads(sheet: Worksheet, xml: string, readPart: (path: string) => Promise<string>): Promise<void> {
  const limits = { maxXmlDepth: 64, maxAttributes: 100, maxTextLength: 1 << 24 };
  const people = new Map<string, string>();
  try {
    const tok = new XmlTokenizer(await readPart(PERSON_PART), limits);
    for (let t = tok.next(); t !== END; t = tok.next()) {
      if (t === OPEN && tok.name === 'person' && tok.attrs['id']) people.set(tok.attrs['id'], tok.attrs['displayName'] ?? '');
    }
  } catch {
    /* no persons part: authors stay empty */
  }
  const roots = new Map<string, { address: string; done: boolean; thread: ThreadEntry[] }>();
  const tok = new XmlTokenizer(xml, limits);
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.name !== 'threadedComment') continue;
    const a = tok.attrs;
    const ref = a['ref'];
    const id = a['id'];
    const parent = a['parentId'];
    const dT = a['dT'];
    const author = people.get(a['personId'] ?? '') ?? '';
    const done = a['done'] === '1' || a['done'] === 'true';
    let text = '';
    forEachChild(tok, (n) => {
      if (n === 'text') text = decodeXstring(tok.readText());
    });
    if (!ref || !id) continue;
    const date = dT ? new Date(/[zZ]|[+-]\d\d:?\d\d$/.test(dT) ? dT : `${dT}Z`) : undefined;
    const entry: ThreadEntry = { text, author, id, ...(date && !Number.isNaN(date.getTime()) ? { date } : {}) };
    const root = parent ? roots.get(parent) : undefined;
    if (root) root.thread.push(entry);
    else roots.set(id, { address: ref, done, thread: [entry] });
  }
  for (const r of roots.values()) {
    const [first, ...replies] = r.thread as [ThreadEntry, ...ThreadEntry[]];
    addThreadedComment(sheet, r.address, { ...first, replies, ...(r.done ? { done: true } : {}) });
  }
}

function parseIntOr0(v: string | undefined): number {
  const n = Number(v);
  return Number.isInteger(n) && n >= 0 ? n : -1;
}
