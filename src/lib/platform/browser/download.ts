/** Browser-only helpers (`excel-forge/browser`). */

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export interface DownloadOptions {
  /** Prefer the Web Share sheet when available (useful on iOS). Default false. */
  readonly share?: boolean;
}

function ensureExtension(name: string): string {
  return /\.xlsx$/i.test(name) ? name : `${name}.xlsx`;
}

/**
 * Save workbook bytes as a file. Uses a Blob + object URL with the correct MIME type; with
 * `share: true` uses `navigator.share` first where files can be shared (iOS Safari).
 */
export async function downloadWorkbook(bytes: Uint8Array, fileName: string, options: DownloadOptions = {}): Promise<void> {
  const name = ensureExtension(fileName);
  const blob = new Blob([bytes as Uint8Array<ArrayBuffer>], { type: XLSX_MIME });

  if (options.share && typeof navigator !== 'undefined' && typeof navigator.canShare === 'function') {
    const file = new File([blob], name, { type: XLSX_MIME });
    if (navigator.canShare({ files: [file] })) {
      try {
        await navigator.share({ files: [file], title: name });
        return;
      } catch (e) {
        if (e instanceof DOMException && e.name === 'AbortError') return; // user cancelled
      }
    }
  }

  const url = URL.createObjectURL(blob);
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    a.remove();
  } finally {
    // Revoke later: some browsers start the download asynchronously.
    setTimeout(() => URL.revokeObjectURL(url), 30_000);
  }
}

/** Read a File / Blob from an `<input type="file">` or drag-and-drop as bytes. */
export async function readFileBytes(file: Blob): Promise<Uint8Array> {
  return new Uint8Array(await file.arrayBuffer());
}
