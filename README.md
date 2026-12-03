# CVI Book Builder (V2)

Static GitHub Pages app that builds a downloadable `.pptx` CVI story book.

## V2 features

- Letter landscape PowerPoint output (`11 x 8.5`)
- **Digitize Book** — Choose **Normal book** (PDF, EPUB, or page photos + PaddleOCR) or **CVI Book Nook** (auto-import a Ready-to-Print PDF)
- **Light / dark UI theme** — toggle in the header; preference is saved in this browser (`localStorage`)
- **Export progress** — full-screen message and spinner while images are encoded and the PowerPoint file is built (large books can take a while)
- **Drafts** — auto-saves when you parse spreads or export PowerPoint (requires a book title; matching titles overwrite); open the **Drafts** popup from the header to load, snapshot, or delete drafts
- Title slide
- Alternating spread export:
  - odd slide: accessible high-contrast text + 1 to 4 images
  - even slide: story text rotated 180 degrees
- **Salient Features** — per-spread CVI salient feature descriptions on even pages
- **TVI Session Notes export** — Copy FVA/LMA Summary to clipboard with book metadata, visual presentation details, and blank tracking fields for latency and viewing distance
- **High Support visual complexity** — increased spacing between images on odd slides for reduced visual clutter
- **Automated Activity Extensions slide** — optional final slide with standard CVI activities plus a story-specific activity from the AI prompt
- User controls for:
  - odd-page text color (book default, overridable per spread)
  - odd-page text size (book-wide)
  - odd-page border color (book default, overridable per spread)
  - odd-page border size (book-wide)
  - odd-page background color (book default, overridable per spread; default black)
  - story text color (book default, overridable per spread)
  - odd-page text position (top, bottom, left, right)
- **Page colors** on each spread — follow the Style palette, or set that picture page and story page on their own. The cover and activity slide keep the book defaults. Text size and border thickness stay book-wide.
- AI formatted text parsing + manual spread editing
- Live preview refresh button before export

## Digitize Book

Choose a **book type** at the top of the Digitize Book panel.

### Normal book (OCR)

1. Keep **Normal book** selected (the default). Upload a **PDF**, **EPUB**, and/or **page photos** (up to 120 pages). EPUB text is extracted from the file; DRM-encrypted EPUBs cannot be opened. Reflowable EPUBs become one page per chapter file.
2. Choose an OCR model (default **PP-OCRv6 Small**; English and Arabic PP-OCRv5 options available).
3. For PDF and photos, click **Run OCR on all pages**. Models download once into the browser (first run can take a minute). EPUB already has text; OCR is optional.
4. Select each page and **edit the page text** to fix mistakes.
5. Drag a box around a character or object and click **Crop & remove background**, or click **Remove backgrounds from all pages**. When **Add object outline** is on, each kept object gets its own ring. Isolation uses the Image Isolator settings.
6. Optionally **Copy all pages for AI review**, paste the tagged reply, and apply (isolated crops stay on matching pages).
7. Click **Build book from pages** to create one spread per page with corrected text and isolated crops.
8. Refine spreads, preview, and download PowerPoint as usual.

OCR and background removal run entirely in the browser. No book images are uploaded to a server. The Image Isolator uses [BiRefNet-lite 512](https://huggingface.co/studioludens/birefnet-lite-512) (MIT) on WebGPU when the GPU supports 16-bit shaders, and on CPU (WASM) otherwise. If that model cannot run, removal falls back to IMG.LY. The first run downloads the model; the photo stays on the device.

### CVI Book Nook print PDF

1. Select **CVI Book Nook**.
2. Upload a Ready-to-Print PDF from [CVI Book Nook](https://www.cvibooks.com/) (cover page, then story pages that include `Salient Features:` each followed by a photo page).
3. Optionally check **Remove backgrounds from photos** to run the Image Isolator on each photo (off by default). Check **Process all photos at once** to run that removal on every photo together. Photos are cropped to the picture, skipping a page border or page number.
4. The app sets the **Book title** from the cover, pairs each story page with the following photo, fills salient features and odd-page keywords, and replaces the current spreads. Review and export as usual.

## Drafts and autosave

- The app auto-saves when you **Parse Into Spreads** or **Download PowerPoint (.pptx)**. Auto-saves only happen when the **Book title** field is filled in.
- If an existing auto-save has the same book title, it is **overwritten** instead of creating a duplicate.
- Click the **Drafts** button in the top-right header to open the drafts popup where you can load, delete, or create a named snapshot.
- Use **Save snapshot now** to pin the current book with an optional name. Snapshots are never overwritten by auto-saves.
- Up to **25** drafts are kept (oldest dropped). Drafts live in **this browser on this device only** (`localStorage`).
- Books with **many large images** may hit browser storage limits; the app shows an error if a save fails. Export a `.pptx` as a backup for important work.
- **Load** replaces the current book (you are asked to confirm). **Delete** removes only that draft.

## Use

1. Open `index.html` (or deploy root to GitHub Pages).
2. Set title and style options.
3. Add spreads manually, or use **Write with AI**: describe the book, set the number of pages, choose whether the AI picks a color theme, copy the prompt, paste the reply, and click **Build spreads from reply**.
4. For each spread, optionally upload 1 to 4 odd-page images.
5. Click **Refresh Preview** to check layout.
6. Click **Download PowerPoint (.pptx)**.
7. Use **Copy FVA/LMA Summary** to copy session notes for the TVI.

### Print / Save as PDF (currently disabled in the UI)

The in-app **Print / Save as PDF** control is commented out in `index.html` and `app.js` so it can be restored later. The `@media print` rules in `styles.css` and the `afterprint`-based cleanup in the commented handler are still there for that path.

## Write with AI

On **Write with AI**, describe the book, set **Number of pages** (story pages and picture pages come in pairs, plus a cover), and choose a **color theme**. **Let the AI choose a theme** asks for one high-contrast palette and applies it to the book colors when the reply includes the theme tags. **Keep the colors I already set** leaves Style colors alone. Optional color notes and “anything else” lines are included in the copied prompt. If the book already has spreads, the prompt includes that text so a later copy can ask for changes.

Paste the copied prompt into any assistant (Gemini, ChatGPT, Claude, and so on). Paste the tagged reply back and click **Build spreads from reply**.

### Tag reference

| Tag | Description |
|-----|-------------|
| `TITLE:` | Book title (one line) |
| `ECC_AREA:` | ECC area focus (one line) |
| `ACTIVITY_PROMPT:` | One-sentence sensory activity for the Activity Extensions slide |
| `THEME_NAME:` | Short name for the AI-chosen palette (only when the AI chooses colors) |
| `PICTURE_BG:` | Picture page background, `#RRGGBB` |
| `PICTURE_TEXT:` | Picture page text, `#RRGGBB`, strong contrast against the background |
| `PICTURE_BORDER:` | Outline around the picture page text, `#RRGGBB` |
| `STORY_TEXT:` | Story text on the white story page, `#RRGGBB` |
| `SPREAD:` | Marks the start of a new spread |
| `STORY:` | Story text for the story page |
| `ODD_TEXT:` | Keyword or short phrase for the picture page |
| `SALIENT_FEATURES:` | Comma-separated salient features for CVI |
| `IMAGE_PROMPT:` | Short prompt for an external image generator |

Low-contrast theme colors are ignored so a CVI book does not pick up an unreadable palette. After building spreads, add images in each spread before export.

## Privacy

CVI Book Builder is free. Book text, photos, and the PowerPoint file are processed in the browser and are not uploaded to this site. Drafts stay in `localStorage` on that device. The [privacy policy](privacy.html) also covers the third parties your browser contacts for libraries, OCR models, background removal, optional Wikimedia search, and the optional tip link.

## License

**This repository (CVI Book Builder code written here)** is under the [MIT License](LICENSE).

### Third-party software

The static web app loads additional libraries from CDNs at runtime. Notable terms:

| Component | Use | License |
|-----------|-----|---------|
| [heic-to](https://github.com/hoppergee/heic-to) | HEIC/HEIF → JPEG in the browser (primary converter) | [LGPL-3.0](https://www.gnu.org/licenses/lgpl-3.0.html) |
| [heic2any](https://github.com/alexcorvi/heic2any) | HEIC fallback conversion | MIT |
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | PowerPoint (`.pptx`) generation | MIT |
| [@huggingface/transformers](https://github.com/huggingface/transformers.js) | Loads the BiRefNet background-removal model in the browser | Apache-2.0 |
| [BiRefNet-lite 512](https://huggingface.co/studioludens/birefnet-lite-512) | Image Isolator / digitize crop background removal | MIT |
| [@imgly/background-removal](https://github.com/imgly/background-removal-js) | Fallback background removal if BiRefNet cannot run | AGPL-3.0 / commercial (see vendor terms) |
| [pdf.js](https://github.com/mozilla/pdf.js) | Digitize Book PDF page rendering | Apache-2.0 |
| [JSZip](https://github.com/Stuk/jszip) | Digitize Book EPUB unzip | MIT or GPLv3 |
| [html2canvas](https://github.com/niklasvh/html2canvas) | Digitize Book EPUB HTML page rasterization | MIT |
| [ppu-paddle-ocr](https://github.com/PT-Perkasa-Pilar-Utama/ppu-paddle-ocr) | Digitize Book PaddleOCR (PP-OCRv6) in the browser | MIT |
| [onnxruntime-web](https://github.com/microsoft/onnxruntime) | ONNX Runtime WASM used by PaddleOCR | MIT |

Copies of **LGPL-3.0** and **GPL-3.0** (the LGPL refers to the GPL) are in the [`licenses/`](licenses/) folder for anyone who receives this project. Source for LGPL components: [heic-to on GitHub](https://github.com/hoppergee/heic-to).

*This is not legal advice.* If you redistribute the app or change how libraries are bundled, double-check LGPL-3.0 obligations for your situation (for example, how the library is linked or loaded).
