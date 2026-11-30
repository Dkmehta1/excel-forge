/**
 * Optional safety limits for reading packages. By default nothing is limited (like Excel, SheetJS,
 * ExcelJS, openpyxl): a file is read as long as the platform has memory for it. Pass `SAFE_LIMITS`
 * (or your own values) when reading untrusted uploads on a server.
 */
export interface ReaderLimits {
  /** Maximum number of entries in the ZIP central directory. */
  readonly maxEntries: number;
  /** Maximum total uncompressed bytes read from the package. */
  readonly maxUncompressedBytes: number;
  /** Maximum uncompressed size of a single entry. */
  readonly maxEntryBytes: number;
  /** Maximum compression ratio for entries larger than `ratioThresholdBytes`. */
  readonly maxCompressionRatio: number;
  readonly ratioThresholdBytes: number;
  /** XML element nesting depth. */
  readonly maxXmlDepth: number;
  /** Attributes per XML element. */
  readonly maxAttributes: number;
  /** Characters in one text node or attribute value. */
  readonly maxTextLength: number;
  /** Entries in the shared strings table. */
  readonly maxSharedStrings: number;
}

/** No limits at all (the default). Integrity checks (CRC, declared sizes, path safety, no DTD) still apply. */
export const NO_LIMITS: ReaderLimits = Object.freeze({
  maxEntries: Infinity,
  maxUncompressedBytes: Infinity,
  maxEntryBytes: Infinity,
  maxCompressionRatio: Infinity,
  ratioThresholdBytes: 0,
  maxXmlDepth: Infinity,
  maxAttributes: Infinity,
  maxTextLength: Infinity,
  maxSharedStrings: Infinity,
});

/** Conservative preset for untrusted input (zip bombs, oversized XML). Opt-in. */
export const SAFE_LIMITS: ReaderLimits = Object.freeze({
  maxEntries: 10_000,
  maxUncompressedBytes: 1024 * 1024 * 1024,
  maxEntryBytes: 256 * 1024 * 1024,
  maxCompressionRatio: 1000,
  ratioThresholdBytes: 1024 * 1024,
  maxXmlDepth: 256,
  maxAttributes: 1000,
  maxTextLength: 32 * 1024 * 1024,
  maxSharedStrings: 10_000_000,
});

/** Limits used when none are passed. */
export const DEFAULT_LIMITS: ReaderLimits = NO_LIMITS;

/** Missing fields fall back to "no limit"; `undefined` / non-positive values also mean "no limit". */
export function resolveLimits(partial?: Partial<ReaderLimits>): ReaderLimits {
  if (!partial) return DEFAULT_LIMITS;
  const out: Record<string, number> = { ...DEFAULT_LIMITS };
  for (const [k, v] of Object.entries(partial)) {
    if (typeof v === 'number' && !Number.isNaN(v)) out[k] = k === 'ratioThresholdBytes' ? Math.max(0, v) : v > 0 ? v : Infinity;
  }
  return out as unknown as ReaderLimits;
}
