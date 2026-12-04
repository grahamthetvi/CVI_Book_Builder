/**
 * Pure checks for caption bands and fragment cutouts.
 * Run: node tests/digitize-decisions.mjs
 */
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { findCaptionBands, inkColumnSpan, projectDarkInk } from "../page-bands.js";
import { judgeCutoutAgainstSource } from "../cutout-judge.js";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const pdfPath = "/home/ubuntu/.cursor/projects/agent-repos-CVI-Book-Builder/uploads/2611-when_I_feel_sad-Mr-Mark-FKB_7af6.pdf";
let failed = 0;

function assert(cond, message) {
  if (!cond) {
    failed += 1;
    console.error("FAIL", message);
  }
}

function fill(rgba, width, x, y, w, h, color) {
  const [r, g, b, a] = color;
  for (let yy = y; yy < y + h; yy += 1) {
    for (let xx = x; xx < x + w; xx += 1) {
      if (xx < 0 || yy < 0 || xx >= width) continue;
      const i = (yy * width + xx) * 4;
      rgba[i] = r;
      rgba[i + 1] = g;
      rgba[i + 2] = b;
      rgba[i + 3] = a;
    }
  }
}

function blank(width, height, color) {
  const rgba = new Uint8ClampedArray(width * height * 4);
  fill(rgba, width, 0, 0, width, height, color);
  return rgba;
}

function rowFractions(height, runs) {
  const row = new Float64Array(height);
  for (const [y0, y1, value] of runs) {
    for (let y = y0; y <= y1; y += 1) row[y] = value;
  }
  return row;
}

function syntheticBands() {
  const caption = findCaptionBands(rowFractions(400, [[20, 300, 0.4], [306, 322, 0.16]]));
  assert(caption && caption.length === 1 && caption[0].y0 > 290, "caption under a tall picture");

  const card = findCaptionBands(rowFractions(400, [[80, 100, 0.2], [112, 132, 0.2], [144, 164, 0.2]]));
  assert(card === null, "text card with no tall picture is a full page");

  const pictureOnly = findCaptionBands(rowFractions(400, [[30, 340, 0.5]]));
  assert(pictureOnly === null, "picture with no text band is a full page");

  const cover = findCaptionBands(rowFractions(800, [
    [40, 90, 0.2],
    [180, 520, 0.3],
    [640, 700, 0.16]
  ]));
  assert(cover && cover.length === 2, "cover keeps a title band and a byline band");
  assert(cover[0].y1 < 160 && cover[1].y0 > 600, "cover bands sit above and below the portrait");

  const absorbed = findCaptionBands(rowFractions(400, [
    [12, 28, 0.2],
    [34, 300, 0.45],
    [304, 320, 0.15]
  ]));
  assert(absorbed && absorbed.length === 1 && absorbed[0].y0 > 280, "a mark just above the picture is not a caption");

  const wide = new Float64Array(200);
  for (let x = 20; x < 160; x += 1) wide[x] = 0.2;
  const span = inkColumnSpan(wide);
  assert(span && span.x0 <= 20 && span.x1 >= 159, "a caption line spans the words");
  const speck = new Float64Array(200);
  speck[180] = 0.4;
  speck[181] = 0.4;
  assert(inkColumnSpan(speck) === null, "a narrow mark is not a text band");
}

function paintChild(width, height) {
  const rgba = blank(width, height, [245, 220, 70, 255]);
  fill(rgba, width, 46, 18, 36, 118, [32, 28, 26, 255]);
  return rgba;
}

function alphaFrom(width, height, keep) {
  const rgba = new Uint8ClampedArray(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      rgba[(y * width + x) * 4 + 3] = keep(x, y) ? 255 : 0;
    }
  }
  return rgba;
}

function syntheticCutouts() {
  const width = 140;
  const height = 180;
  const source = paintChild(width, height);
  const full = alphaFrom(width, height, (x, y) => x >= 46 && x < 82 && y >= 18 && y < 136);
  const head = alphaFrom(width, height, (x, y) => x >= 46 && x < 82 && y >= 18 && y < 58);
  const empty = alphaFrom(width, height, () => false);
  const fullDecision = judgeCutoutAgainstSource(source, full, width, height);
  const headDecision = judgeCutoutAgainstSource(source, head, width, height);
  const emptyDecision = judgeCutoutAgainstSource(source, empty, width, height);
  assert(fullDecision.accept && fullDecision.reason === "ok", `full child on yellow accepted (${fullDecision.reason} kept ${fullDecision.inkKept.toFixed(2)})`);
  assert(!headDecision.accept && headDecision.reason === "fragment", `head-only cutout rejected (${headDecision.reason} kept ${headDecision.inkKept.toFixed(2)})`);
  assert(!emptyDecision.accept && emptyDecision.reason === "empty", "empty matte rejected");

  const pw = 160;
  const ph = 200;
  const paper = blank(pw, ph, [230, 224, 210, 255]);
  for (let y = 0; y < ph; y += 1) {
    for (let x = 0; x < pw; x += 1) {
      const n = ((x * 17 + y * 13) % 31) - 15;
      const i = (y * pw + x) * 4;
      paper[i] = Math.max(0, Math.min(255, paper[i] + n));
      paper[i + 1] = Math.max(0, Math.min(255, paper[i + 1] + n));
      paper[i + 2] = Math.max(0, Math.min(255, paper[i + 2] + ((n * 3) % 11) - 5));
    }
  }
  const portrait = [];
  for (let y = 0; y < ph; y += 1) {
    for (let x = 0; x < pw; x += 1) {
      const dx = (x - 80) / 42;
      const dy = (y - 96) / 58;
      if (dx * dx + dy * dy <= 1) {
        const i = (y * pw + x) * 4;
        paper[i] = 112;
        paper[i + 1] = 74;
        paper[i + 2] = 54;
        portrait.push([x, y]);
      }
    }
  }
  const keptPortrait = alphaFrom(pw, ph, (x, y) => portrait.some((p) => p[0] === x && p[1] === y));
  const chip = alphaFrom(pw, ph, (x, y) => x >= 70 && x < 92 && y >= 70 && y < 96);
  const portraitDecision = judgeCutoutAgainstSource(paper, keptPortrait, pw, ph);
  const chipDecision = judgeCutoutAgainstSource(paper, chip, pw, ph);
  assert(portraitDecision.accept && portraitDecision.reason === "ok", `portrait on textured paper accepted (${portraitDecision.reason} kept ${portraitDecision.inkKept.toFixed(2)})`);
  assert(!chipDecision.accept && chipDecision.reason === "fragment", `portrait fragment rejected (${chipDecision.reason})`);
}

function parsePpm(buf) {
  let i = 2;
  const tokens = [];
  while (tokens.length < 3) {
    while (i < buf.length && buf[i] <= 32) i += 1;
    if (buf[i] === 35) {
      while (i < buf.length && buf[i] !== 10) i += 1;
      continue;
    }
    let token = "";
    while (i < buf.length && buf[i] > 32) {
      token += String.fromCharCode(buf[i]);
      i += 1;
    }
    tokens.push(token);
  }
  if (buf[i] <= 32) i += 1;
  const width = Number(tokens[0]);
  const height = Number(tokens[1]);
  const rgb = buf.subarray(i);
  const rgba = new Uint8ClampedArray(width * height * 4);
  for (let p = 0, q = 0; p < width * height; p += 1, q += 3) {
    rgba[p * 4] = rgb[q];
    rgba[p * 4 + 1] = rgb[q + 1];
    rgba[p * 4 + 2] = rgb[q + 2];
    rgba[p * 4 + 3] = 255;
  }
  return { width, height, rgba };
}

function realBookPages() {
  if (!fs.existsSync(pdfPath)) {
    console.log("skip real PDF (file not present)");
    return;
  }
  const dir = "/tmp/sad-pages/ppm";
  fs.mkdirSync(dir, { recursive: true });
  const py = spawnSync("python3", ["-c", `
import pymupdf, pathlib
doc = pymupdf.open(${JSON.stringify(pdfPath)})
out = pathlib.Path(${JSON.stringify(dir)})
for i, page in enumerate(doc):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(1, 1), alpha=False, colorspace=pymupdf.csRGB)
    header = f"P6\\n{pix.width} {pix.height}\\n255\\n".encode()
    (out / f"p{i+1:02d}.ppm").write_bytes(header + bytes(pix.samples))
print(doc.page_count)
`], { encoding: "utf8" });
  if (py.status !== 0) {
    console.log("skip real PDF raster:", py.stderr || py.stdout);
    return;
  }
  const expect = {
    1: (bands, h) => bands && bands.length === 2 && bands[0].y1 < h * 0.25 && bands[1].y0 > h * 0.55,
    10: (bands) => bands === null
  };
  for (let n = 2; n <= 9; n += 1) {
    expect[n] = (bands, h) => bands && bands.length === 1 && bands[0].y0 > h * 0.35 && (bands[0].y1 - bands[0].y0) < h * 0.12;
  }
  expect[11] = (bands, h) => bands && bands.length === 1 && bands[0].y0 > h * 0.28;
  expect[12] = (bands, h) => bands && bands.length === 1 && bands[0].y0 > h * 0.3;
  expect[13] = (bands, h) => bands && bands.length === 2 && bands[0].y0 < h * 0.2 && bands[1].y0 > h * 0.45;

  for (let n = 1; n <= 13; n += 1) {
    const { width, height, rgba } = parsePpm(fs.readFileSync(path.join(dir, `p${String(n).padStart(2, "0")}.ppm`)));
    const bands = findCaptionBands(projectDarkInk(rgba, width, height));
    const label = bands ? bands.map((b) => `${b.y0}-${b.y1}`).join(", ") : "FULL";
    console.log(`page ${n}: ${label}`);
    assert(expect[n](bands, height), `page ${n} bands ${label}`);
  }
}

syntheticBands();
syntheticCutouts();
realBookPages();

if (failed) {
  console.error(`${failed} check(s) failed`);
  process.exit(1);
}
console.log("digitize decision checks passed");
