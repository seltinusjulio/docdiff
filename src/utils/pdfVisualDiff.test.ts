import assert from 'node:assert/strict';
import { test } from 'vitest';
import { computePagePixelDiff } from './pdfVisualDiff';

function createBlankPage(width: number, height: number, fill = 255): Uint8ClampedArray {
  const buf = new Uint8ClampedArray(width * height * 4);
  for (let i = 0; i < buf.length; i += 4) {
    buf[i] = fill;
    buf[i + 1] = fill;
    buf[i + 2] = fill;
    buf[i + 3] = 255;
  }
  return buf;
}

function paintRect(
  buf: Uint8ClampedArray,
  width: number,
  x0: number,
  y0: number,
  w: number,
  h: number,
  r: number,
  g: number,
  b: number,
): void {
  for (let y = y0; y < y0 + h; y++) {
    for (let x = x0; x < x0 + w; x++) {
      const idx = (y * width + x) * 4;
      buf[idx] = r;
      buf[idx + 1] = g;
      buf[idx + 2] = b;
      buf[idx + 3] = 255;
    }
  }
}

test('computePagePixelDiff reports no visual diff for identical pages and ignores minor noise', () => {
  const pageA = createBlankPage(120, 120);
  const pageB = createBlankPage(120, 120);
  paintRect(pageA, 120, 10, 10, 40, 12, 20, 20, 20);
  paintRect(pageB, 120, 10, 10, 40, 12, 25, 25, 25); // within channelTolerance=22

  const res = computePagePixelDiff(pageA, pageB, 120, 120, 120, 120);
  assert.equal(res.hasDiff, false);
  assert.equal(res.changedPixelCount, 0);
  assert.equal(res.regions.length, 0);

  // Pure white unchanged pixels remain crisp white in overlay buffer
  assert.equal(res.diffPixels[0], 255);
  assert.equal(res.diffPixels[1], 255);
  assert.equal(res.diffPixels[2], 255);
  assert.equal(res.diffPixels[3], 255);

  // Dark unchanged pixels are softly muted to light neutral gray
  const inkIdx = (12 * 120 + 15) * 4;
  assert.ok(res.diffPixels[inkIdx] >= 165 && res.diffPixels[inkIdx] <= 185);
  assert.equal(res.diffPixels[inkIdx], res.diffPixels[inkIdx + 1]);
  assert.equal(res.diffPixels[inkIdx], res.diffPixels[inkIdx + 2]);
});

test('computePagePixelDiff detects added and removed regions with normalized bounding boxes', () => {
  const pageA = createBlankPage(200, 200);
  const pageB = createBlankPage(200, 200);

  // Removed block near top-left (present only on A)
  paintRect(pageA, 200, 16, 20, 48, 12, 15, 15, 15);
  // Added block near bottom-right (present only on B)
  paintRect(pageB, 200, 110, 140, 60, 14, 15, 15, 15);

  const res = computePagePixelDiff(pageA, pageB, 200, 200, 200, 200);
  assert.equal(res.hasDiff, true);
  assert.ok(res.changedPixelCount >= 48 * 12 + 60 * 14);
  assert.equal(res.regions.length, 2);

  const removedRegion = res.regions.find((r) => r.kind === 'removed');
  const addedRegion = res.regions.find((r) => r.kind === 'added');
  assert.ok(removedRegion, 'should classify removed region');
  assert.ok(addedRegion, 'should classify added region');

  // Verify normalized 0..1 coordinates align with painted areas
  assert.ok(removedRegion.x >= 0 && removedRegion.x <= 0.1);
  assert.ok(removedRegion.y >= 0.05 && removedRegion.y <= 0.15);
  assert.ok(addedRegion.x >= 0.5 && addedRegion.x <= 0.6);
  assert.ok(addedRegion.y >= 0.65 && addedRegion.y <= 0.75);

  // Verify overlay buffer painted rose on removed pixel & emerald on added pixel
  const remPxIdx = (24 * 200 + 24) * 4;
  assert.equal(res.diffPixels[remPxIdx], 225);
  assert.equal(res.diffPixels[remPxIdx + 1], 29);

  const addPxIdx = (145 * 200 + 120) * 4;
  assert.equal(res.diffPixels[addPxIdx], 5);
  assert.equal(res.diffPixels[addPxIdx + 1], 150);
});

test('computePagePixelDiff handles missing pages (null vs page) and mismatched page sizes safely', () => {
  const pageB = createBlankPage(100, 140);
  paintRect(pageB, 100, 20, 30, 50, 16, 10, 10, 10);

  const res = computePagePixelDiff(null, pageB, 0, 0, 100, 140);
  assert.equal(res.width, 100);
  assert.equal(res.height, 140);
  assert.equal(res.hasDiff, true);
  assert.ok(res.regions.some((r) => r.kind === 'added'));
});

test('computePagePixelDiff supports generateOverlayPixels=false without altering region detection', () => {
  const pageA = createBlankPage(200, 200);
  const pageB = createBlankPage(200, 200);
  paintRect(pageA, 200, 16, 20, 48, 12, 15, 15, 15);
  paintRect(pageB, 200, 110, 140, 60, 14, 15, 15, 15);

  const full = computePagePixelDiff(pageA, pageB, 200, 200, 200, 200);
  const regionsOnly = computePagePixelDiff(pageA, pageB, 200, 200, 200, 200, {
    generateOverlayPixels: false,
  });

  assert.equal(regionsOnly.diffPixels.length, 0);
  assert.equal(regionsOnly.hasDiff, full.hasDiff);
  assert.equal(regionsOnly.changedPixelCount, full.changedPixelCount);
  assert.equal(regionsOnly.changedPercent, full.changedPercent);
  assert.deepEqual(regionsOnly.regions, full.regions);
});

test('computePagePixelDiff clusters dense full-page A4 changes in linear time without stalling', () => {
  const width = 600;
  const height = 840;
  const pageA = createBlankPage(width, height, 255);
  // Simulate a worst-case 100%-changed page with alternating ink bands across the entire A4 sheet
  const pageB = createBlankPage(width, height, 30);

  const t0 = performance.now();
  const res = computePagePixelDiff(pageA, pageB, width, height, width, height);
  const elapsedMs = performance.now() - t0;

  assert.equal(res.hasDiff, true);
  assert.equal(res.changedPixelCount, width * height);
  assert.equal(res.regions.length, 1);
  assert.equal(res.regions[0].kind, 'added');
  assert.ok(elapsedMs < 250, `Expected linear-time A4 full-page diff (<250ms), took ${elapsedMs.toFixed(1)}ms`);
});
