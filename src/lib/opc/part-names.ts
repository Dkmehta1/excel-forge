/**
 * Package part registry used while writing. Part names are allocated by counter, never derived
 * from user-facing names (sheet names, table names…).
 */
export interface PackagePart {
  readonly name: string;
  readonly data: Uint8Array;
}

export class PartRegistry {
  private readonly parts: PackagePart[] = [];
  /** Relationships from the workbook part requested by features (e.g. persons, metadata). */
  readonly workbookRels: { readonly type: string; readonly target: string }[] = [];

  /** Add a workbook relationship once (deduplicated by type + target). */
  addWorkbookRel(type: string, target: string): void {
    if (!this.workbookRels.some((r) => r.type === type && r.target === target)) this.workbookRels.push({ type, target });
  }

  has(name: string): boolean {
    return this.parts.some((p) => p.name === name);
  }
  private readonly counters = new Map<string, number>();

  /** Next free name for a pattern, e.g. allocate('xl/tables/table', '.xml') → xl/tables/table1.xml. */
  allocate(prefix: string, suffix: string): string {
    let n = this.counters.get(prefix) ?? 0;
    let name: string;
    do name = `${prefix}${++n}${suffix}`;
    while (this.reserved.has(name.toLowerCase()));
    this.counters.set(prefix, n);
    return name;
  }

  private readonly reserved = new Set<string>();

  /** Keep a name out of `allocate` (parts copied from a read file, e.g. preserved pivot caches). */
  reserve(name: string): void {
    this.reserved.add(name.toLowerCase());
  }

  add(name: string, data: Uint8Array): void {
    this.parts.push({ name, data });
  }

  /** Add or replace a part (for workbook-wide parts that several sheets contribute to). */
  set(name: string, data: Uint8Array): void {
    const i = this.parts.findIndex((p) => p.name === name);
    if (i < 0) this.parts.push({ name, data });
    else this.parts[i] = { name, data };
  }

  list(): readonly PackagePart[] {
    return this.parts;
  }
}
