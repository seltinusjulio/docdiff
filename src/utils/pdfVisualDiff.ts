export type VisualDiffRegionKind = 'added' | 'removed' | 'modified';

/**
 * Normalized bounding box (0..1 relative to page canvas width/height)
 * representing a clustered visual change region on a rendered PDF page.
 */
export interface VisualDiffRegion {
  x: number;
  y: number;
  width: number;
  height: number;
  kind: VisualDiffRegionKind;
}

export interface PageVisualDiffResult {
  width: number;
  height: number;
  /** Composited RGBA overlay buffer highlighting additions (emerald), removals (rose), and edits (amber) */
  diffPixels: Uint8ClampedArray;
  changedPixelCount: number;
  totalPixelCount: number;
  changedPercent: number;
  hasDiff: boolean;
  regions: VisualDiffRegion[];
}

export interface PagePixelDiffOptions {
  /** Minimum per-channel RGBA delta (0..255) to count a pixel as changed */
  channelTolerance?: number;
  /** Coarse grid cell size (in px) for clustering highlight bounding boxes */
  gridSize?: number;
  /** Minimum changed pixels required for a page to be considered visually different */
  minChangedPixels?: number;
  /**
   * Whether to generate the full RGBA diff overlay pixel buffer.
   * Pass `false` when only `hasDiff`, `changedPercent`, and `regions` are needed
   * (e.g., side-by-side highlights or PDF export) to skip buffer allocation and pixel writes.
   * Defaults to `true`.
   */
  generateOverlayPixels?: boolean;
}

interface RawBox {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
  addedCount: number;
  removedCount: number;
  modifiedCount: number;
}

// Detect system endianness once for zero-overhead 32-bit RGBA packing
const IS_LITTLE_ENDIAN = (() => {
  const probe = new Uint32Array([0x01020304]);
  return new Uint8Array(probe.buffer)[0] === 0x04;
})();

function packRgba32(r: number, g: number, b: number, a = 255): number {
  if (IS_LITTLE_ENDIAN) {
    return ((a << 24) | (b << 16) | (g << 8) | r) >>> 0;
  }
  return ((r << 24) | (g << 16) | (b << 8) | a) >>> 0;
}

const WHITE_PIXEL_32 = packRgba32(255, 255, 255, 255);
const EMERALD_PIXEL_32 = packRgba32(5, 150, 105, 255);
const ROSE_PIXEL_32 = packRgba32(225, 29, 72, 255);
const AMBER_PIXEL_32 = packRgba32(217, 119, 6, 255);

// Precomputed 256-entry LUT for muted grayscale overlay background:
// faded = Math.round(255 - (255 - luma) * 0.35)
const FADED_GRAY_LUT_32 = new Uint32Array(256);
for (let luma = 0; luma < 256; luma++) {
  const faded = Math.round(255 - (255 - luma) * 0.35);
  FADED_GRAY_LUT_32[luma] = packRgba32(faded, faded, faded, 255);
}

function classifyBoxKind(box: RawBox): VisualDiffRegionKind {
  const total = box.addedCount + box.removedCount + box.modifiedCount;
  if (total === 0) return 'modified';
  if (box.addedCount / total >= 0.72) return 'added';
  if (box.removedCount / total >= 0.72) return 'removed';
  return 'modified';
}

function boxesOverlapOrTouch(a: RawBox, b: RawBox, padX: number, padY: number): boolean {
  return (
    a.minX - padX <= b.maxX &&
    a.maxX + padX >= b.minX &&
    a.minY - padY <= b.maxY &&
    a.maxY + padY >= b.minY
  );
}

function ufFind(parent: Int32Array, x: number): number {
  let root = x;
  while (parent[root] !== root) {
    root = parent[root];
  }
  let curr = x;
  while (curr !== root) {
    const next = parent[curr];
    parent[curr] = root;
    curr = next;
  }
  return root;
}

function ufUnion(parent: Int32Array, a: number, b: number): void {
  const ra = ufFind(parent, a);
  const rb = ufFind(parent, b);
  if (ra !== rb) {
    parent[rb] = ra;
  }
}

/**
 * Linear-time O(gridCols * gridRows) grid connected-component clustering using Union-Find.
 * Replaces O(N^2) pairwise box merging so even 100%-changed A4 pages cluster in < 0.5 ms.
 */
function clusterActiveGridCells(
  cellAdded: Uint16Array,
  cellRemoved: Uint16Array,
  cellModified: Uint16Array,
  gridCols: number,
  gridRows: number,
  gridSize: number,
  width: number,
  height: number,
): VisualDiffRegion[] {
  const cellCount = gridCols * gridRows;
  const mergePadX = Math.max(gridSize * 2, 14);
  const mergePadY = Math.max(Math.round(gridSize * 0.75), 5);

  // Exact cell distance whose pixel gap <= mergePad
  const reachX = Math.floor(mergePadX / gridSize) + 1;
  const reachY = Math.floor(mergePadY / gridSize) + 1;

  // parent[i] === -1 means inactive cell; >= 0 means active cell in Union-Find forest
  const parent = new Int32Array(cellCount);
  parent.fill(-1);

  for (let gy = 0; gy < gridRows; gy++) {
    const rowOffset = gy * gridCols;
    const minNy = Math.max(0, gy - reachY);

    for (let gx = 0; gx < gridCols; gx++) {
      const idx = rowOffset + gx;
      if ((cellAdded[idx] | cellRemoved[idx] | cellModified[idx]) === 0) {
        continue;
      }
      parent[idx] = idx;

      // Union with already-visited active neighbors in previous rows [gy - reachY .. gy - 1]
      const minNx = Math.max(0, gx - reachX);
      const maxNx = Math.min(gridCols - 1, gx + reachX);
      for (let ny = minNy; ny < gy; ny++) {
        const nRow = ny * gridCols;
        for (let nx = minNx; nx <= maxNx; nx++) {
          const nIdx = nRow + nx;
          if (parent[nIdx] !== -1) {
            ufUnion(parent, idx, nIdx);
          }
        }
      }

      // Union with already-visited active neighbors on same row [gx - reachX .. gx - 1]
      for (let nx = minNx; nx < gx; nx++) {
        const nIdx = rowOffset + nx;
        if (parent[nIdx] !== -1) {
          ufUnion(parent, idx, nIdx);
        }
      }
    }
  }

  // Aggregate bounding box & class counts per Union-Find component root in O(cellCount)
  const componentMap = new Map<number, RawBox>();
  for (let gy = 0; gy < gridRows; gy++) {
    const rowOffset = gy * gridCols;
    const py0 = gy * gridSize;
    const py1 = Math.min(height, py0 + gridSize);

    for (let gx = 0; gx < gridCols; gx++) {
      const idx = rowOffset + gx;
      if (parent[idx] === -1) continue;

      const root = ufFind(parent, idx);
      const px0 = gx * gridSize;
      const px1 = Math.min(width, px0 + gridSize);
      const a = cellAdded[idx];
      const r = cellRemoved[idx];
      const m = cellModified[idx];

      const existing = componentMap.get(root);
      if (!existing) {
        componentMap.set(root, {
          minX: px0,
          minY: py0,
          maxX: px1,
          maxY: py1,
          addedCount: a,
          removedCount: r,
          modifiedCount: m,
        });
      } else {
        if (px0 < existing.minX) existing.minX = px0;
        if (py0 < existing.minY) existing.minY = py0;
        if (px1 > existing.maxX) existing.maxX = px1;
        if (py1 > existing.maxY) existing.maxY = py1;
        existing.addedCount += a;
        existing.removedCount += r;
        existing.modifiedCount += m;
      }
    }
  }

  let merged = Array.from(componentMap.values());

  // Quick secondary pass ONLY if aggregated bounding boxes of concave components overlap
  // (at this stage merged.length is tiny — typically 1..40 instead of thousands of cells)
  if (merged.length > 1 && merged.length <= 256) {
    let didMerge = true;
    let passes = 0;
    while (didMerge && passes < 3) {
      didMerge = false;
      passes++;
      const next: RawBox[] = [];
      for (const box of merged) {
        let combined = false;
        for (const target of next) {
          if (boxesOverlapOrTouch(target, box, mergePadX, mergePadY)) {
            if (box.minX < target.minX) target.minX = box.minX;
            if (box.minY < target.minY) target.minY = box.minY;
            if (box.maxX > target.maxX) target.maxX = box.maxX;
            if (box.maxY > target.maxY) target.maxY = box.maxY;
            target.addedCount += box.addedCount;
            target.removedCount += box.removedCount;
            target.modifiedCount += box.modifiedCount;
            combined = true;
            didMerge = true;
            break;
          }
        }
        if (!combined) {
          next.push(box);
        }
      }
      merged = next;
    }
  }

  // Convert pixel boxes to padded normalized 0..1 regions
  const visualPad = 3;
  const invW = 1 / width;
  const invH = 1 / height;
  const regions: VisualDiffRegion[] = [];

  for (const b of merged) {
    if (b.addedCount + b.removedCount + b.modifiedCount < 2) continue;
    const x0 = Math.max(0, b.minX - visualPad);
    const y0 = Math.max(0, b.minY - visualPad);
    const x1 = Math.min(width, b.maxX + visualPad);
    const y1 = Math.min(height, b.maxY + visualPad);
    regions.push({
      x: x0 * invW,
      y: y0 * invH,
      width: Math.max(0.005, (x1 - x0) * invW),
      height: Math.max(0.005, (y1 - y0) * invH),
      kind: classifyBoxKind(b),
    });
  }

  return regions;
}

/**
 * Compares two rendered RGBA page buffers (even if dimensions differ slightly),
 * produces a clean visual overlay diff buffer, and clusters differing pixels
 * into normalized bounding-box highlight regions for side-by-side inspection.
 *
 * Uses a 32-bit Uint32 fast path for identical/white paper pixels, a precomputed
 * 256-entry grayscale fade LUT, and O(N) Union-Find grid clustering so even
 * fully-changed A4 pages complete in a few milliseconds.
 */
export function computePagePixelDiff(
  oldData: Uint8ClampedArray | null,
  newData: Uint8ClampedArray | null,
  oldWidth: number,
  oldHeight: number,
  newWidth: number,
  newHeight: number,
  options: PagePixelDiffOptions = {},
): PageVisualDiffResult {
  const channelTolerance = options.channelTolerance ?? 22;
  const gridSize = Math.max(4, options.gridSize ?? 8);
  const minChangedPixels = options.minChangedPixels ?? 4;
  const generateOverlay = options.generateOverlayPixels ?? true;

  const width = Math.max(oldWidth, newWidth, 1);
  const height = Math.max(oldHeight, newHeight, 1);
  const totalPixelCount = width * height;

  const diffPixels = generateOverlay
    ? new Uint8ClampedArray(totalPixelCount * 4)
    : new Uint8ClampedArray(0);
  const out32 = generateOverlay ? new Uint32Array(diffPixels.buffer) : null;

  const gridCols = Math.ceil(width / gridSize);
  const gridRows = Math.ceil(height / gridSize);
  const cellCount = gridCols * gridRows;
  const cellAdded = new Uint16Array(cellCount);
  const cellRemoved = new Uint16Array(cellCount);
  const cellModified = new Uint16Array(cellCount);

  let changedPixelCount = 0;

  // Fast path: both pages exist with identical dimensions and 4-byte aligned buffers
  const canUseFastPath =
    oldData !== null &&
    newData !== null &&
    oldWidth === width &&
    oldHeight === height &&
    newWidth === width &&
    newHeight === height &&
    (oldData.byteOffset & 3) === 0 &&
    (newData.byteOffset & 3) === 0 &&
    oldData.byteLength >= totalPixelCount * 4 &&
    newData.byteLength >= totalPixelCount * 4;

  if (canUseFastPath) {
    const old32 = new Uint32Array(oldData.buffer, oldData.byteOffset, totalPixelCount);
    const new32 = new Uint32Array(newData.buffer, newData.byteOffset, totalPixelCount);

    let pxIndex = 0;
    for (let y = 0; y < height; y++) {
      const gyRowOffset = ((y / gridSize) | 0) * gridCols;

      for (let x = 0; x < width; x++, pxIndex++) {
        const p1 = old32[pxIndex];
        const p2 = new32[pxIndex];

        // Ultra-fast path: exact 32-bit match (~85–95% of pixels on a typical PDF page)
        if (p1 === p2) {
          if (out32 !== null) {
            if (p2 === WHITE_PIXEL_32) {
              out32[pxIndex] = WHITE_PIXEL_32;
            } else {
              let r2: number;
              let g2: number;
              let b2: number;
              let a2: number;
              if (IS_LITTLE_ENDIAN) {
                r2 = p2 & 0xff;
                g2 = (p2 >>> 8) & 0xff;
                b2 = (p2 >>> 16) & 0xff;
                a2 = p2 >>> 24;
              } else {
                r2 = p2 >>> 24;
                g2 = (p2 >>> 16) & 0xff;
                b2 = (p2 >>> 8) & 0xff;
                a2 = p2 & 0xff;
              }
              if (a2 !== 255) {
                const inv = 255 - a2;
                r2 = ((r2 * a2 + 255 * inv + 127) / 255) | 0;
                g2 = ((g2 * a2 + 255 * inv + 127) / 255) | 0;
                b2 = ((b2 * a2 + 255 * inv + 127) / 255) | 0;
              }
              const luma = (77 * r2 + 150 * g2 + 29 * b2 + 128) >> 8;
              out32[pxIndex] = FADED_GRAY_LUT_32[luma];
            }
          }
          continue;
        }

        let r1: number;
        let g1: number;
        let b1: number;
        let a1: number;
        let r2: number;
        let g2: number;
        let b2: number;
        let a2: number;

        if (IS_LITTLE_ENDIAN) {
          r1 = p1 & 0xff;
          g1 = (p1 >>> 8) & 0xff;
          b1 = (p1 >>> 16) & 0xff;
          a1 = p1 >>> 24;
          r2 = p2 & 0xff;
          g2 = (p2 >>> 8) & 0xff;
          b2 = (p2 >>> 16) & 0xff;
          a2 = p2 >>> 24;
        } else {
          r1 = p1 >>> 24;
          g1 = (p1 >>> 16) & 0xff;
          b1 = (p1 >>> 8) & 0xff;
          a1 = p1 & 0xff;
          r2 = p2 >>> 24;
          g2 = (p2 >>> 16) & 0xff;
          b2 = (p2 >>> 8) & 0xff;
          a2 = p2 & 0xff;
        }

        if (a1 !== 255) {
          const inv1 = 255 - a1;
          r1 = ((r1 * a1 + 255 * inv1 + 127) / 255) | 0;
          g1 = ((g1 * a1 + 255 * inv1 + 127) / 255) | 0;
          b1 = ((b1 * a1 + 255 * inv1 + 127) / 255) | 0;
        }
        if (a2 !== 255) {
          const inv2 = 255 - a2;
          r2 = ((r2 * a2 + 255 * inv2 + 127) / 255) | 0;
          g2 = ((g2 * a2 + 255 * inv2 + 127) / 255) | 0;
          b2 = ((b2 * a2 + 255 * inv2 + 127) / 255) | 0;
        }

        const dr = r1 > r2 ? r1 - r2 : r2 - r1;
        const dg = g1 > g2 ? g1 - g2 : g2 - g1;
        const db = b1 > b2 ? b1 - b2 : b2 - b1;

        if (dr > channelTolerance || dg > channelTolerance || db > channelTolerance) {
          changedPixelCount++;
          const luma1 = (77 * r1 + 150 * g1 + 29 * b1 + 128) >> 8;
          const luma2 = (77 * r2 + 150 * g2 + 29 * b2 + 128) >> 8;
          const cellIdx = gyRowOffset + ((x / gridSize) | 0);

          if (luma2 < luma1 - 18) {
            if (out32 !== null) out32[pxIndex] = EMERALD_PIXEL_32;
            cellAdded[cellIdx]++;
          } else if (luma1 < luma2 - 18) {
            if (out32 !== null) out32[pxIndex] = ROSE_PIXEL_32;
            cellRemoved[cellIdx]++;
          } else {
            if (out32 !== null) out32[pxIndex] = AMBER_PIXEL_32;
            cellModified[cellIdx]++;
          }
        } else if (out32 !== null) {
          const luma = (77 * r2 + 150 * g2 + 29 * b2 + 128) >> 8;
          out32[pxIndex] = FADED_GRAY_LUT_32[luma];
        }
      }
    }
  } else {
    // General path: handles missing page (null) or slightly mismatched dimensions
    for (let y = 0; y < height; y++) {
      const inOldY = oldData !== null && y < oldHeight;
      const inNewY = newData !== null && y < newHeight;
      const gyRowOffset = ((y / gridSize) | 0) * gridCols;
      const outRowOffset = y * width;
      const oldRowOffset = y * oldWidth;
      const newRowOffset = y * newWidth;

      for (let x = 0; x < width; x++) {
        const pxIndex = outRowOffset + x;

        let r1 = 255;
        let g1 = 255;
        let b1 = 255;
        if (inOldY && x < oldWidth) {
          const idx1 = (oldRowOffset + x) << 2;
          const a1 = oldData[idx1 + 3];
          if (a1 === 255) {
            r1 = oldData[idx1];
            g1 = oldData[idx1 + 1];
            b1 = oldData[idx1 + 2];
          } else {
            const inv1 = 255 - a1;
            r1 = ((oldData[idx1] * a1 + 255 * inv1 + 127) / 255) | 0;
            g1 = ((oldData[idx1 + 1] * a1 + 255 * inv1 + 127) / 255) | 0;
            b1 = ((oldData[idx1 + 2] * a1 + 255 * inv1 + 127) / 255) | 0;
          }
        }

        let r2 = 255;
        let g2 = 255;
        let b2 = 255;
        if (inNewY && x < newWidth) {
          const idx2 = (newRowOffset + x) << 2;
          const a2 = newData[idx2 + 3];
          if (a2 === 255) {
            r2 = newData[idx2];
            g2 = newData[idx2 + 1];
            b2 = newData[idx2 + 2];
          } else {
            const inv2 = 255 - a2;
            r2 = ((newData[idx2] * a2 + 255 * inv2 + 127) / 255) | 0;
            g2 = ((newData[idx2 + 1] * a2 + 255 * inv2 + 127) / 255) | 0;
            b2 = ((newData[idx2 + 2] * a2 + 255 * inv2 + 127) / 255) | 0;
          }
        }

        const dr = r1 > r2 ? r1 - r2 : r2 - r1;
        const dg = g1 > g2 ? g1 - g2 : g2 - g1;
        const db = b1 > b2 ? b1 - b2 : b2 - b1;

        if (dr > channelTolerance || dg > channelTolerance || db > channelTolerance) {
          changedPixelCount++;
          const luma1 = (77 * r1 + 150 * g1 + 29 * b1 + 128) >> 8;
          const luma2 = (77 * r2 + 150 * g2 + 29 * b2 + 128) >> 8;
          const cellIdx = gyRowOffset + ((x / gridSize) | 0);

          if (luma2 < luma1 - 18) {
            if (out32 !== null) out32[pxIndex] = EMERALD_PIXEL_32;
            cellAdded[cellIdx]++;
          } else if (luma1 < luma2 - 18) {
            if (out32 !== null) out32[pxIndex] = ROSE_PIXEL_32;
            cellRemoved[cellIdx]++;
          } else {
            if (out32 !== null) out32[pxIndex] = AMBER_PIXEL_32;
            cellModified[cellIdx]++;
          }
        } else if (out32 !== null) {
          if (r2 === 255 && g2 === 255 && b2 === 255) {
            out32[pxIndex] = WHITE_PIXEL_32;
          } else {
            const luma = (77 * r2 + 150 * g2 + 29 * b2 + 128) >> 8;
            out32[pxIndex] = FADED_GRAY_LUT_32[luma];
          }
        }
      }
    }
  }

  const hasDiff = changedPixelCount >= minChangedPixels;
  const changedPercent =
    totalPixelCount > 0 ? Math.round((changedPixelCount / totalPixelCount) * 10000) / 100 : 0;

  if (!hasDiff) {
    return {
      width,
      height,
      diffPixels,
      changedPixelCount: 0,
      totalPixelCount,
      changedPercent: 0,
      hasDiff: false,
      regions: [],
    };
  }

  const regions = clusterActiveGridCells(
    cellAdded,
    cellRemoved,
    cellModified,
    gridCols,
    gridRows,
    gridSize,
    width,
    height,
  );

  return {
    width,
    height,
    diffPixels,
    changedPixelCount,
    totalPixelCount,
    changedPercent,
    hasDiff,
    regions,
  };
}
