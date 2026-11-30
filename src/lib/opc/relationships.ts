/** OPC relationships: unique rId allocation, serialization and safe target resolution. */
import { SecurityError } from '../core/errors';
import { XML_DECLARATION, formatAttrs } from '../xml/writer';

export const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const RelType: Readonly<Record<
  'officeDocument' | 'worksheet' | 'styles' | 'sharedStrings' | 'theme' | 'hyperlink' | 'extendedProperties' | 'coreProperties',
  string
>> = {
  officeDocument: `${R_NS}/officeDocument`,
  worksheet: `${R_NS}/worksheet`,
  styles: `${R_NS}/styles`,
  sharedStrings: `${R_NS}/sharedStrings`,
  theme: `${R_NS}/theme`,
  hyperlink: `${R_NS}/hyperlink`,
  extendedProperties: `${R_NS}/extended-properties`,
  coreProperties: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
} as const;

export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external?: boolean;
}

/** Relationships of one part. Ids are allocated sequentially and never collide. */
export class RelationshipSet {
  private readonly items: Relationship[] = [];
  private nextId = 1;

  add(type: string, target: string, external = false): string {
    let id = `rId${this.nextId++}`;
    while (this.items.some((r) => r.id === id)) id = `rId${this.nextId++}`;
    this.items.push(external ? { id, type, target, external } : { id, type, target });
    return id;
  }

  get size(): number {
    return this.items.length;
  }

  toXml(): string {
    let xml = `${XML_DECLARATION}<Relationships xmlns="${REL_NS}">`;
    for (const r of this.items) {
      xml += `<Relationship${formatAttrs({
        Id: r.id,
        Type: r.type,
        Target: r.target,
        TargetMode: r.external ? 'External' : undefined,
      })}/>`;
    }
    return `${xml}</Relationships>`;
  }
}

/** Relationship type match that also accepts ISO 29500 Strict URIs (match by last segment). */
export function isRelType(type: string, known: string): boolean {
  if (type === known) return true;
  const a = type.slice(type.lastIndexOf('/') + 1);
  const b = known.slice(known.lastIndexOf('/') + 1);
  return a === b;
}

/** `_rels` part for a given part name, e.g. `xl/workbook.xml` → `xl/_rels/workbook.xml.rels`. */
export function relsPathFor(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return `${partName.slice(0, slash + 1)}_rels/${partName.slice(slash + 1)}.rels`;
}

/**
 * Resolve a relationship target against its source part. The result must stay inside the
 * package, otherwise a SecurityError is thrown.
 */
export function resolveTarget(sourcePart: string, target: string): string {
  let path: string;
  if (target.startsWith('/')) path = target.slice(1);
  else {
    const slash = sourcePart.lastIndexOf('/');
    path = sourcePart.slice(0, slash + 1) + target;
  }
  const out: string[] = [];
  for (const seg of path.split('/')) {
    if (seg === '' || seg === '.') continue;
    if (seg === '..') {
      if (out.length === 0) throw new SecurityError(`Relationship target escapes the package: ${target}`);
      out.pop();
    } else out.push(seg);
  }
  return out.join('/');
}
