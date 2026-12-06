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

/**
 * Compares two rendered RGBA page buffers (even if dimensions differ slightly),
 * produces a clean visual overlay diff buffer, and clusters differing pixels
 * into normalized bounding-box highlight regions for side-by-side inspection.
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

  const width = Math.max(oldWidth, newWidth, 1);
  const height = Math.max(oldHeight, newHeight, 1);
  const totalPixelCount = width * height;
  const diffPixels = new Uint8ClampedArray(totalPixelCount * 4);

  const gridCols = Math.ceil(width / gridSize);
  const gridRows = Math.ceil(height / gridSize);
  const cellAdded = new Uint16Array(gridCols * gridRows);
  const cellRemoved = new Uint16Array(gridCols * gridRows);
  const cellModified = new Uint16Array(gridCols * gridRows);

  let changedPixelCount = 0;

  for (let y = 0; y < height; y++) {
    const inOldY = oldData !== null && y < oldHeight;
    const inNewY = newData !== null && y < newHeight;
    const gy = Math.floor(y / gridSize);

    for (let x = 0; x < width; x++) {
      const outIdx = (y * width + x) * 4;

      // Default missing area outside a smaller page to clean white paper
      let r1 = 255;
      let g1 = 255;
      let b1 = 255;
      if (inOldY && x < oldWidth) {
        const idx1 = (y * oldWidth + x) * 4;
        const a1 = oldData[idx1 + 3] / 255;
        r1 = Math.round(oldData[idx1] * a1 + 255 * (1 - a1));
        g1 = Math.round(oldData[idx1 + 1] * a1 + 255 * (1 - a1));
        b1 = Math.round(oldData[idx1 + 2] * a1 + 255 * (1 - a1));
      }

      let r2 = 255;
      let g2 = 255;
      let b2 = 255;
      if (inNewY && x < newWidth) {
        const idx2 = (y * newWidth + x) * 4;
        const a2 = newData[idx2 + 3] / 255;
        r2 = Math.round(newData[idx2] * a2 + 255 * (1 - a2));
        g2 = Math.round(newData[idx2 + 1] * a2 + 255 * (1 - a2));
        b2 = Math.round(newData[idx2 + 2] * a2 + 255 * (1 - a2));
      }

      const dr = Math.abs(r1 - r2);
      const dg = Math.abs(g1 - g2);
      const db = Math.abs(b1 - b2);

      if (dr > channelTolerance || dg > channelTolerance || db > channelTolerance) {
        changedPixelCount++;
        const luma1 = 0.299 * r1 + 0.587 * g1 + 0.114 * b1;
        const luma2 = 0.299 * r2 + 0.587 * g2 + 0.114 * b2;
        const cellIdx = gy * gridCols + Math.floor(x / gridSize);

        if (luma2 < luma1 - 18) {
          // Ink added in revised page -> crisp emerald
          diffPixels[outIdx] = 5;
          diffPixels[outIdx + 1] = 150;
          diffPixels[outIdx + 2] = 105;
          diffPixels[outIdx + 3] = 255;
          cellAdded[cellIdx]++;
        } else if (luma1 < luma2 - 18) {
          // Ink removed from original page -> crisp rose
          diffPixels[outIdx] = 225;
          diffPixels[outIdx + 1] = 29;
          diffPixels[outIdx + 2] = 72;
          diffPixels[outIdx + 3] = 255;
          cellRemoved[cellIdx]++;
        } else {
          // Changed color / density -> warm amber
          diffPixels[outIdx] = 217;
          diffPixels[outIdx + 1] = 119;
          diffPixels[outIdx + 2] = 6;
          diffPixels[outIdx + 3] = 255;
          cellModified[cellIdx]++;
        }
      } else {
        // Softly muted neutral grayscale background so unchanged context stays readable
        const luma = Math.round(0.299 * r2 + 0.587 * g2 + 0.114 * b2);
        const faded = Math.round(255 - (255 - luma) * 0.35);
        diffPixels[outIdx] = faded;
        diffPixels[outIdx + 1] = faded;
        diffPixels[outIdx + 2] = faded;
        diffPixels[outIdx + 3] = 255;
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

  // Build initial boxes from active grid cells
  const rawBoxes: RawBox[] = [];
  for (let gy = 0; gy < gridRows; gy++) {
    for (let gx = 0; gx < gridCols; gx++) {
      const idx = gy * gridCols + gx;
      const a = cellAdded[idx];
      const r = cellRemoved[idx];
      const m = cellModified[idx];
      if (a + r + m === 0) continue;
      rawBoxes.push({
        minX: gx * gridSize,
        minY: gy * gridSize,
        maxX: Math.min(width, (gx + 1) * gridSize),
        maxY: Math.min(height, (gy + 1) * gridSize),
        addedCount: a,
        removedCount: r,
        modifiedCount: m,
      });
    }
  }

  // Iteratively merge adjacent/nearby boxes (wider horizontal padding to group words on same line)
  const mergePadX = Math.max(gridSize * 2, 14);
  const mergePadY = Math.max(Math.round(gridSize * 0.75), 5);
  let merged = rawBoxes;
  let didMerge = true;
  let passes = 0;

  while (didMerge && passes < 6) {
    didMerge = false;
    passes++;
    const next: RawBox[] = [];
    for (const box of merged) {
      let combined = false;
      for (const target of next) {
        if (boxesOverlapOrTouch(target, box, mergePadX, mergePadY)) {
          target.minX = Math.min(target.minX, box.minX);
          target.minY = Math.min(target.minY, box.minY);
          target.maxX = Math.max(target.maxX, box.maxX);
          target.maxY = Math.max(target.maxY, box.maxY);
          target.addedCount += box.addedCount;
          target.removedCount += box.removedCount;
          target.modifiedCount += box.modifiedCount;
          combined = true;
          didMerge = true;
          break;
        }
      }
      if (!combined) {
        next.push({ ...box });
      }
    }
    merged = next;
  }

  // Convert pixel boxes to padded normalized 0..1 regions
  const visualPad = 3;
  const regions: VisualDiffRegion[] = merged
    .filter((b) => b.addedCount + b.removedCount + b.modifiedCount >= 2)
    .map((b) => {
      const x0 = Math.max(0, b.minX - visualPad);
      const y0 = Math.max(0, b.minY - visualPad);
      const x1 = Math.min(width, b.maxX + visualPad);
      const y1 = Math.min(height, b.maxY + visualPad);
      return {
        x: x0 / width,
        y: y0 / height,
        width: Math.max(0.005, (x1 - x0) / width),
        height: Math.max(0.005, (y1 - y0) / height),
        kind: classifyBoxKind(b),
      };
    });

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
