/**
 * Decide whether a background-removal matte kept the subject.
 * Pure: no DOM. Yellow walls and paper texture are background; the drawn
 * subject is ink. A head-sized piece of that ink is a fragment, not a finished cutout.
 */

export const FOREGROUND_ALPHA = 24;

const MIN_INK_SHARE = 0.01;
const MIN_INK_KEPT = 0.45;
const MIN_BOX_HEIGHT = 0.58;
const MIN_BOX_AREA = 0.33;
const MIN_CROP_AREA = 0.05;

function median(values) {
  if (!values.length) return 0;
  const sorted = values.slice().sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

function colorDistance(r, g, b, bg) {
  const dr = r - bg.r;
  const dg = g - bg.g;
  const db = b - bg.b;
  return Math.sqrt(dr * dr + dg * dg + db * db);
}

/**
 * Background color from the middle of each edge, plus a distance cutoff
 * wide enough that paper grain stays background.
 * @param {Uint8ClampedArray|Uint8Array|number[]} rgba
 * @param {number} width
 * @param {number} height
 */
export function sampleCropBackground(rgba, width, height) {
  const rs = [];
  const gs = [];
  const bs = [];
  const pixels = [];
  const x0 = Math.floor(width * 0.28);
  const x1 = Math.max(x0 + 1, Math.ceil(width * 0.72));
  const y0 = Math.floor(height * 0.28);
  const y1 = Math.max(y0 + 1, Math.ceil(height * 0.72));
  const insets = [1, 4, 10, 18].filter((value) => value < width / 6 && value < height / 6);
  const bands = insets.length ? insets : [0];

  const consider = (x, y) => {
    if (x < 0 || y < 0 || x >= width || y >= height) return;
    const i = (y * width + x) * 4;
    if (rgba[i + 3] < 16) return;
    rs.push(rgba[i]);
    gs.push(rgba[i + 1]);
    bs.push(rgba[i + 2]);
    pixels.push([rgba[i], rgba[i + 1], rgba[i + 2]]);
  };

  for (const inset of bands) {
    for (let x = x0; x < x1; x += 3) {
      consider(x, inset);
      consider(x, height - 1 - inset);
    }
    for (let y = y0; y < y1; y += 3) {
      consider(inset, y);
      consider(width - 1 - inset, y);
    }
  }

  const bg = {
    r: median(rs.length ? rs : [255]),
    g: median(gs.length ? gs : [255]),
    b: median(bs.length ? bs : [255])
  };
  const distances = pixels.map((pixel) => colorDistance(pixel[0], pixel[1], pixel[2], bg)).sort((a, b) => a - b);
  const p90 = distances.length ? distances[Math.min(distances.length - 1, Math.floor(distances.length * 0.9))] : 0;
  const threshold = Math.max(42, Math.min(110, p90 * 2.6 + 18));
  return { bg, threshold };
}

/**
 * @param {Uint8ClampedArray|Uint8Array|number[]} sourceRgba
 * @param {Uint8ClampedArray|Uint8Array|number[]} cutoutRgba same width and height
 * @param {number} width
 * @param {number} height
 * @returns {{ accept: boolean, reason: "ok"|"empty"|"fragment", inkKept: number }}
 */
export function judgeCutoutAgainstSource(sourceRgba, cutoutRgba, width, height) {
  const empty = { accept: false, reason: "empty", inkKept: 0 };
  if (!width || !height) return empty;
  const { bg, threshold } = sampleCropBackground(sourceRgba, width, height);
  let ink = 0;
  let kept = 0;
  let foreground = 0;
  let inkMinX = width;
  let inkMinY = height;
  let inkMaxX = -1;
  let inkMaxY = -1;
  let fgMinX = width;
  let fgMinY = height;
  let fgMaxX = -1;
  let fgMaxY = -1;

  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const i = (y * width + x) * 4;
      const sourceAlpha = sourceRgba[i + 3];
      const isInk = sourceAlpha >= 16 && colorDistance(sourceRgba[i], sourceRgba[i + 1], sourceRgba[i + 2], bg) > threshold;
      const isFg = cutoutRgba[i + 3] > FOREGROUND_ALPHA;
      if (isFg) {
        foreground += 1;
        if (x < fgMinX) fgMinX = x;
        if (y < fgMinY) fgMinY = y;
        if (x > fgMaxX) fgMaxX = x;
        if (y > fgMaxY) fgMaxY = y;
      }
      if (!isInk) continue;
      ink += 1;
      if (x < inkMinX) inkMinX = x;
      if (y < inkMinY) inkMinY = y;
      if (x > inkMaxX) inkMaxX = x;
      if (y > inkMaxY) inkMaxY = y;
      if (isFg) kept += 1;
    }
  }

  const cropArea = width * height;
  if (!foreground || foreground / cropArea < 0.01) return empty;
  if (ink < cropArea * MIN_INK_SHARE || inkMaxX < inkMinX) {
    return { accept: true, reason: "ok", inkKept: 1 };
  }

  const inkKept = kept / ink;
  const inkBoxW = inkMaxX - inkMinX + 1;
  const inkBoxH = inkMaxY - inkMinY + 1;
  const fgBoxW = fgMaxX - fgMinX + 1;
  const fgBoxH = fgMaxY - fgMinY + 1;
  const inkBoxArea = inkBoxW * inkBoxH;
  const fgBoxArea = fgBoxW * fgBoxH;
  const shortBox = fgBoxH < inkBoxH * MIN_BOX_HEIGHT;
  const smallBox = fgBoxArea < inkBoxArea * MIN_BOX_AREA;
  const lostInk = inkKept < MIN_INK_KEPT;
  const smallPiece = fgBoxArea < cropArea * MIN_CROP_AREA && fgBoxArea < inkBoxArea * 0.75;
  if (lostInk || shortBox || smallBox || smallPiece) {
    return { accept: false, reason: "fragment", inkKept };
  }
  return { accept: true, reason: "ok", inkKept };
}
