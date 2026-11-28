export interface SaveBinaryFileOptions {
  bytes: Uint8Array;
  fileName: string;
  mimeType: string;
  filterName?: string;
  extensions?: string[];
}

export interface SaveBinaryFileResult {
  saved: boolean;
  path?: string;
  via: 'tauri' | 'web';
}

interface TauriCore {
  invoke?: <T = unknown>(cmd: string, args?: Record<string, unknown>) => Promise<T>;
}

interface TauriGlobal {
  core?: TauriCore;
}

const TAURI_GLOBAL_KEY = '__TAURI__';
const TAURI_INTERNALS_KEY = '__TAURI_INTERNALS__';

function getTauriInvoke():
  | (<T = unknown>(cmd: string, args?: Record<string, unknown>) => Promise<T>)
  | null {
  if (typeof window === 'undefined') return null;
  const win = window as unknown as Record<string, unknown>;
  const tauriGlobal = win[TAURI_GLOBAL_KEY] as TauriGlobal | undefined;
  if (typeof tauriGlobal?.core?.invoke === 'function') {
    return tauriGlobal.core.invoke.bind(tauriGlobal.core);
  }
  const tauriInternals = win[TAURI_INTERNALS_KEY] as TauriCore | undefined;
  if (typeof tauriInternals?.invoke === 'function') {
    return tauriInternals.invoke.bind(tauriInternals);
  }
  return null;
}

/**
 * Returns true when running inside the Tauri desktop shell (Windows WebView2).
 */
export function isTauriDesktop(): boolean {
  return getTauriInvoke() !== null;
}

/**
 * Encodes a Uint8Array to a standard Base64 string without overflowing call stacks on large files.
 */
export function uint8ArrayToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

/**
 * Saves binary output (PDF report or sample DOCX) cleanly in both environments:
 * - Tauri Desktop: invokes native Windows "Save As" dialog via Rust command `save_binary_file`
 * - Web Browser: triggers standard Blob anchor download
 */
export async function saveBinaryFile(
  options: SaveBinaryFileOptions,
): Promise<SaveBinaryFileResult> {
  const invoke = getTauriInvoke();
  if (invoke) {
    const savedPath = await invoke<string | null>('save_binary_file', {
      defaultName: options.fileName,
      filterName: options.filterName ?? 'Dokumen',
      extensions: options.extensions ?? [],
      base64Data: uint8ArrayToBase64(options.bytes),
    });
    if (!savedPath) {
      return { saved: false, via: 'tauri' };
    }
    return { saved: true, path: savedPath, via: 'tauri' };
  }

  const copy = new ArrayBuffer(options.bytes.byteLength);
  new Uint8Array(copy).set(options.bytes);
  const blob = new Blob([copy], { type: options.mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = options.fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { saved: true, via: 'web' };
}
