import { test } from 'vitest';
import assert from 'node:assert/strict';
import { buildEmbeddedFontFaceRule, inferEmbeddedFontMimeAndFormat } from './embeddedFontLoader';
import {
  buildBlockInlineStyle,
  buildDocumentFontStack,
  buildEmbeddedFontFamilyAlias,
  computeClampedFontSizePx,
} from './fontStyle';

test('buildDocumentFontStack prioritizes local font, then embedded fallback alias, then metric-compatible & generic family', () => {
  assert.equal(
    buildDocumentFontStack('Times New Roman'),
    '"Times New Roman", "__docdiff_embed_times new roman", "Liberation Serif", "Tinos", "Times", Georgia, "Times New Roman", serif',
  );
  assert.equal(
    buildDocumentFontStack('Courier New'),
    '"Courier New", "__docdiff_embed_courier new", "Liberation Mono", "Cousine", "Courier", ui-monospace, "Courier New", monospace',
  );
  assert.ok(
    buildDocumentFontStack('Calibri')?.startsWith(
      '"Calibri", "__docdiff_embed_calibri", "Carlito", "Liberation Sans"',
    ),
  );
  assert.equal(
    buildDocumentFontStack('Arial"; color: red;'),
    '"Arial color: red", "__docdiff_embed_arial color: red", var(--font-sans), -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif',
  );
  assert.equal(buildDocumentFontStack('   '), undefined);
});

test('buildEmbeddedFontFaceRule builds valid CSS @font-face rule for custom fonts with digits/dots', () => {
  const rule = buildEmbeddedFontFaceRule(
    'Parnumation 3.0',
    'blob:https://example.test/1234',
    'normal',
    'normal',
    'truetype',
  );
  assert.ok(rule.includes(`font-family: "${buildEmbeddedFontFamilyAlias('Parnumation 3.0')}";`));
  assert.ok(rule.includes('src: url("blob:https://example.test/1234") format("truetype");'));
  assert.ok(rule.includes('font-display: swap;'));

  assert.deepEqual(
    inferEmbeddedFontMimeAndFormat(new Uint8Array([0x00, 0x01, 0x00, 0x00])),
    { mime: 'font/ttf', format: 'truetype' },
  );
  assert.deepEqual(
    inferEmbeddedFontMimeAndFormat(new Uint8Array([0x4f, 0x54, 0x54, 0x4f])),
    { mime: 'font/otf', format: 'opentype' },
  );
});

test('computeClampedFontSizePx converts Word pt to readable clamped px range', () => {
  assert.equal(computeClampedFontSizePx(12), 16);
  assert.equal(computeClampedFontSizePx(4), 11);
  assert.equal(computeClampedFontSizePx(48), 26);
  assert.equal(computeClampedFontSizePx(0), undefined);
});

test('buildBlockInlineStyle applies fontFamily, fontSize, and optional color only when enabled', () => {
  const style = { fontFamily: 'Georgia', fontSizePt: 12, color: '#1E293B' };
  assert.equal(buildBlockInlineStyle(style, false), undefined);

  const full = buildBlockInlineStyle(style, true, true);
  assert.ok(full?.fontFamily?.includes('"Georgia"'));
  assert.ok(full?.fontFamily?.includes('"__docdiff_embed_georgia"'));
  assert.equal(full?.fontSize, '16px');
  assert.equal(full?.color, '#1E293B');

  const withoutColor = buildBlockInlineStyle(style, true, false);
  assert.equal(withoutColor?.color, undefined);
  assert.ok(withoutColor?.fontFamily?.includes('"Georgia"'));

  const highlighted = buildBlockInlineStyle({ highlight: 'yellow' }, true, true);
  assert.equal(highlighted?.backgroundColor, '#fef08a');
  const hexHighlight = buildBlockInlineStyle({ highlight: '#FFF2CC' }, true, true);
  assert.equal(hexHighlight?.backgroundColor, '#FFF2CC');
  const suppressedHighlight = buildBlockInlineStyle({ highlight: 'yellow' }, true, false);
  assert.equal(suppressedHighlight?.backgroundColor, undefined);
});

