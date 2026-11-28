import { test } from 'vitest';
import assert from 'node:assert/strict';
import { isTauriDesktop, saveBinaryFile, uint8ArrayToBase64 } from './desktopBridge';

test('isTauriDesktop returns false in non-Tauri environments', () => {
  assert.equal(isTauriDesktop(), false);
});

test('uint8ArrayToBase64 encodes arbitrary binary bytes accurately', () => {
  const bytes = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]);
  assert.equal(uint8ArrayToBase64(bytes), 'JVBERi0xLjc=');
});

test('saveBinaryFile delegates to Tauri native command when __TAURI__ global is present', async () => {
  const calls: Array<{ cmd: string; args?: Record<string, unknown> }> = [];
  const originalWindow = (globalThis as Record<string, unknown>).window;

  try {
    (globalThis as Record<string, unknown>).window = {
      __TAURI__: {
        core: {
          invoke: async (cmd: string, args?: Record<string, unknown>) => {
            calls.push({ cmd, args });
            return args?.defaultName === 'cancel.pdf' ? null : 'C:\\Users\\Demo\\laporan.pdf';
          },
        },
      },
    };

    assert.equal(isTauriDesktop(), true);

    const saved = await saveBinaryFile({
      bytes: new Uint8Array([1, 2, 3]),
      fileName: 'laporan.pdf',
      mimeType: 'application/pdf',
      filterName: 'Dokumen PDF',
      extensions: ['pdf'],
    });
    assert.deepEqual(saved, {
      saved: true,
      path: 'C:\\Users\\Demo\\laporan.pdf',
      via: 'tauri',
    });
    assert.equal(calls.length, 1);
    assert.equal(calls[0].cmd, 'save_binary_file');
    assert.equal(calls[0].args?.base64Data, 'AQID');

    const cancelled = await saveBinaryFile({
      bytes: new Uint8Array([1, 2, 3]),
      fileName: 'cancel.pdf',
      mimeType: 'application/pdf',
    });
    assert.deepEqual(cancelled, { saved: false, via: 'tauri' });
  } finally {
    if (originalWindow === undefined) {
      delete (globalThis as Record<string, unknown>).window;
    } else {
      (globalThis as Record<string, unknown>).window = originalWindow;
    }
  }
});
