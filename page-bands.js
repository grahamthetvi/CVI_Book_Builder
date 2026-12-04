/**
 * Find caption or title bands on a digitized page from row/column ink.
 * Pure: no DOM. Callers pass pixel data or projections.
 *
 * Dark pixels (luma below LUMA_MAX) are ink. Flat yellow and the light card
 * under a drawing are not, so a one-line caption separates from the picture
 * even when the gap is only a few rows. A text card has no tall picture
 * block, so the caller OCRs the whole page.
 */

const LUMA_MAX = 145;
const INK_ROW = 0.018;
const TALL_FRAC = 0.2;
const MAX_BAND_FRAC = 0.34;
const CLEAR_GAP_FRAC = 0.028;
const NARROW_SPAN = 0.15;

/**
 * @param {Uint8ClampedArray|Uint8Array|number[]} rgba
 * @param {number} width
 * @param {number} height
 * @returns {Float64Array}
 */
export function projectDarkInk(rgba, width, height) {
  const rowInk = new Float64Array(height);
  const step = width >= 400 ? 2 : 1;
  const samples = Math.max(1, Math.ceil(width / step));
  for (let y = 0; y < height; y += 1) {
    let count = 0;
    const base = y * width * 4;
    for (let x = 0; x < width; x += step) {
      const i = base + x * 4;
      const luma = 0.299 * rgba[i] + 0.587 * rgba[i + 1] + 0.114 * rgba[i + 2];
      if (luma < LUMA_MAX) count += 1;
    }
    rowInk[y] = count / samples;
  }
  return rowInk;
}

/**
 * Dark-pixel fraction per column inside [y0, y1] inclusive.
 * @param {Uint8ClampedArray|Uint8Array|number[]} rgba
 * @param {number} width
 * @param {number} height
 * @param {number} y0
 * @param {number} y1
 * @returns {Float64Array}
 */
export function projectColumnInk(rgba, width, height, y0, y1) {
  const col = new Float64Array(width);
  const top = Math.max(0, y0);
  const bottom = Math.min(height - 1, y1);
  const rows = Math.max(1, bottom - top + 1);
  for (let y = top; y <= bottom; y += 1) {
    const base = y * width * 4;
    for (let x = 0; x < width; x += 1) {
      const i = base + x * 4;
      const luma = 0.299 * rgba[i] + 0.587 * rgba[i + 1] + 0.114 * rgba[i + 2];
      if (luma < LUMA_MAX) col[x] += 1;
    }
  }
  for (let x = 0; x < width; x += 1) col[x] /= rows;
  return col;
}

/**
 * @param {Float64Array|number[]} colInk
 * @returns {{ x0: number, x1: number }|null}
 */
export function inkColumnSpan(colInk) {
  const width = colInk.length;
  if (!width) return null;
  let x0 = -1;
  let x1 = -1;
  for (let x = 0; x < width; x += 1) {
    if (colInk[x] >= 0.04) {
      if (x0 < 0) x0 = x;
      x1 = x;
    }
  }
  if (x0 < 0) return null;
  if (x1 - x0 + 1 < width * NARROW_SPAN) return null;
  const pad = Math.max(2, Math.round(width * 0.01));
  return {
    x0: Math.max(0, x0 - pad),
    x1: Math.min(width - 1, x1 + pad)
  };
}

/**
 * @param {"above"|"below"} side
 * @param {number} y0
 * @param {number} y1
 * @param {number} height
 */
function padBand(side, y0, y1, height) {
  const into = Math.max(2, Math.round(height * 0.004));
  const away = Math.max(4, Math.round(height * 0.012));
  switch (side) {
    case "above":
      return {
        y0: Math.max(0, y0 - away),
        y1: Math.min(height - 1, y1 + into)
      };
    case "below":
      return {
        y0: Math.max(0, y0 - into),
        y1: Math.min(height - 1, y1 + away)
      };
    default: {
      /** @type {never} */
      const unexpected = side;
      throw new Error(`Unhandled caption side: ${unexpected}`);
    }
  }
}

/**
 * Text bands separated from a tall picture by a gap.
 * Returns null when the page should be OCR'd whole (text card, picture only,
 * or a layout that is not one picture plus caption/title bands).
 * @param {Float64Array|number[]} rowInk
 * @returns {{ y0: number, y1: number }[]|null}
 */
export function findCaptionBands(rowInk) {
  const height = rowInk.length;
  if (!height) return null;
  const minRun = Math.max(3, Math.round(height * 0.004));
  /** @type {{ y0: number, y1: number }[]} */
  const runs = [];
  let y = 0;
  while (y < height) {
    if (rowInk[y] < INK_ROW) {
      y += 1;
      continue;
    }
    let end = y + 1;
    while (end < height && rowInk[end] >= INK_ROW) end += 1;
    if (end - y >= minRun) runs.push({ y0: y, y1: end - 1 });
    y = end;
  }
  if (!runs.length) return null;

  const tallMin = height * TALL_FRAC;
  const clearGap = Math.max(4, Math.round(height * CLEAR_GAP_FRAC));
  const isTall = (run) => run.y1 - run.y0 + 1 >= tallMin;

  let guard = 0;
  while (guard < runs.length + 2) {
    guard += 1;
    const tall = runs.filter(isTall);
    if (!tall.length) break;
    const ill0 = Math.min(...tall.map((run) => run.y0));
    const above = runs.filter((run) => run.y1 < ill0);
    if (!above.length) break;
    const prev = above[above.length - 1];
    if (ill0 - prev.y1 - 1 >= clearGap) break;
    const target = tall.reduce((best, run) => (run.y0 < best.y0 ? run : best));
    target.y0 = prev.y0;
    const index = runs.indexOf(prev);
    if (index >= 0) runs.splice(index, 1);
  }

  const tall = runs.filter(isTall);
  if (!tall.length) return null;
  const ill0 = Math.min(...tall.map((run) => run.y0));
  const ill1 = Math.max(...tall.map((run) => run.y1));
  const above = runs.filter((run) => run.y1 < ill0);
  const below = runs.filter((run) => run.y0 > ill1);

  /**
   * @param {{ y0: number, y1: number }[]} list
   * @param {"above"|"below"} side
   * @returns {{ y0: number, y1: number }|"too-big"|null}
   */
  function group(list, side) {
    if (!list.length) return null;
    if (side === "above" && ill0 - list[list.length - 1].y1 - 1 < clearGap) return null;
    const y0 = list[0].y0;
    const y1 = list[list.length - 1].y1;
    if (y1 - y0 + 1 > height * MAX_BAND_FRAC) return "too-big";
    return padBand(side, y0, y1, height);
  }

  const top = group(above, "above");
  const bottom = group(below, "below");
  if (top === "too-big" || bottom === "too-big") return null;
  const bands = [top, bottom].filter((band) => band && band !== "too-big");
  return bands.length ? bands : null;
}
