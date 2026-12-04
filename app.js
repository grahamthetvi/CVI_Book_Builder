import { t, getLocale, applyDomTranslations } from "./i18n.js";
import { initDigitizeBook, refreshDigitizeLocale, setDigitizeMode, setDigitizeTypeLocked } from "./digitize.js";
import { EmptyCutoutError, outlineCutoutBlob, removeBackgroundFromBlob } from "./background-removal.js";

const spreadsContainer = document.getElementById("spreadsContainer");
const spreadTemplate = document.getElementById("spreadTemplate");
const addSpreadButton = document.getElementById("addSpreadButton");
const parseAiButton = document.getElementById("parseAiButton");
const exportPptxButton = document.getElementById("exportPptxButton");
const refreshPreviewButton = document.getElementById("refreshPreviewButton");
// const printPdfButton = document.getElementById("printPdfButton"); // PDF export disabled (see HTML comment + block below)
const statusMessage = document.getElementById("statusMessage");
const previewContainer = document.getElementById("previewContainer");

const bookTitleInput = document.getElementById("bookTitle");
const oddTextPositionInput = document.getElementById("oddTextPosition");
const oddTextColorInput = document.getElementById("oddTextColor");
const oddTextSizeInput = document.getElementById("oddTextSize");
const oddBorderColorInput = document.getElementById("oddBorderColor");
const oddBorderSizeInput = document.getElementById("oddBorderSize");
const oddBgColorInput = document.getElementById("oddBgColor");
const storyTextColorInput = document.getElementById("storyTextColor");
const visualComplexityInput = document.getElementById("visualComplexity");
const includeTeachingActivitiesInput = document.getElementById("includeTeachingActivities");
const eccAreaInput = document.getElementById("eccArea");
const activityPromptInput = document.getElementById("activityPrompt");
const studentCviTipsInput = document.getElementById("studentCviTips");
const copyFvaLmaButton = document.getElementById("copyFvaLmaButton");
const copyAiPromptButton = document.getElementById("copyAiPromptButton");
const presetMaxContrastButton = document.getElementById("presetMaxContrast");
const presetHighContrastButton = document.getElementById("presetHighContrast");
const presetStandardPrintButton = document.getElementById("presetStandardPrint");
const aiInput = document.getElementById("aiInput");
const aiIdeaInput = document.getElementById("aiIdea");
const aiAudienceInput = document.getElementById("aiAudience");
const aiPageCountInput = document.getElementById("aiPageCount");
const aiColorNotesInput = document.getElementById("aiColorNotes");
const aiNotesInput = document.getElementById("aiNotes");
const aiThemeMineInput = document.getElementById("aiThemeMine");
const aiFlowStatus = document.getElementById("aiFlowStatus");
const localImageInput = document.getElementById("local-image-input");
const wikimediaQueryInput = document.getElementById("wikimedia-query");
const wikimediaSearchButton = document.getElementById("wikimedia-search-btn");
const wikimediaResults = document.getElementById("wikimedia-results");
const outlineEnabledInput = document.getElementById("outline-enabled");
const outlineColorInput = document.getElementById("outline-color");
const outlineThicknessInput = document.getElementById("outline-thickness");
const outlineThicknessValue = document.getElementById("outline-thickness-value");
const processImageButton = document.getElementById("process-image-btn");
const downloadProcessedButton = document.getElementById("download-processed-btn");
const imageToolStatus = document.getElementById("image-tool-status");
const sourcePreviewImage = document.getElementById("source-preview");
const sourcePlaceholder = document.getElementById("source-placeholder");
const processedPreviewImage = document.getElementById("processed-preview");
const processedPlaceholder = document.getElementById("processed-placeholder");
const helpModal = document.getElementById("helpModal");
const helpButton = document.getElementById("helpButton");
const closeHelpButton = document.getElementById("closeHelpButton");
const userGuideModal = document.getElementById("userGuideModal");
const userGuideButton = document.getElementById("userGuideButton");
const closeUserGuideButton = document.getElementById("closeUserGuideButton");
const draftsModal = document.getElementById("draftsModal");
const draftsButton = document.getElementById("draftsButton");
const closeDraftsButton = document.getElementById("closeDraftsButton");
// const printablePreviewSection = previewContainer.closest(".panel"); // used only for Print / Save as PDF
const themeToggleButton = document.getElementById("themeToggleButton");
const THEME_STORAGE_KEY = "cviBookBuilderTheme";
const exportProgressOverlay = document.getElementById("exportProgressOverlay");
const exportProgressMessage = document.getElementById("exportProgressMessage");
const draftsListEl = document.getElementById("draftsList");
const saveSnapshotButton = document.getElementById("saveSnapshotButton");
const draftStatusMessage = document.getElementById("draftStatusMessage");

let livePreviewTimer = null;
let currentSourceUrl = "";
let currentSourceObjectUrl = null;
let currentSourceName = "";
let processedResultObjectUrl = null;

function scheduleLivePreview(immediate = false) {
  if (immediate) {
    if (livePreviewTimer) clearTimeout(livePreviewTimer);
    livePreviewTimer = null;
    renderPreview();
    return;
  }
  if (livePreviewTimer) clearTimeout(livePreviewTimer);
  livePreviewTimer = setTimeout(() => {
    livePreviewTimer = null;
    renderPreview();
  }, 200);
}

/* Hex → i18n key under javascriptStrings.colorHelper (fallback when not matching a preset option) */
const HEX_COLOR_KEYS = {
  "#FFFFFF": "white", "#FFF": "white", "#000000": "black", "#000": "black",
  "#FFFF00": "yellow", "#FF0": "yellow", "#FF0000": "red", "#F00": "red",
  "#00FF00": "green", "#0F0": "green", "#0000FF": "blue", "#00F": "blue",
  "#FF00FF": "magenta", "#F0F": "magenta", "#00FFFF": "cyan", "#0FF": "cyan",
  "#111111": "veryDarkGray", "#222222": "darkGray", "#333333": "gray",
  "#666666": "mediumGray", "#999999": "lightGray", "#CCCCCC": "lightGray",
  "#C6D0DD": "lightGrayBlue", "#FF9E9E": "lightRed", "#B9C2CE": "grayBlue",
  "#2D5BD1": "blue", "#4C5D75": "slate", "#384353": "darkSlate"
};

function hexToColorName(hex) {
  if (!hex) return t("javascriptStrings.colorHelper.unknown");
  let h = hex.toUpperCase().trim();
  if (!h.startsWith("#")) h = "#" + h;
  if (h.length === 4) h = "#" + h.slice(1).split("").map((c) => c + c).join("");
  const colorKey = HEX_COLOR_KEYS[h];
  if (colorKey) return t(`javascriptStrings.colorHelper.${colorKey}`);
  return `${t("javascriptStrings.colorHelper.customPrefix")} (${h})`;
}

function syncColorDisplayElements(colorInput, presetSelect, nameSpan) {
  if (!colorInput || !nameSpan) return;
  const hex = colorInput.value.toUpperCase();
  const withHash = hex.startsWith("#") ? hex : "#" + hex;
  let label = hexToColorName(withHash);

  if (presetSelect) {
    const exactOption = Array.from(presetSelect.options).find((opt) => opt.value.toUpperCase() === withHash);
    if (exactOption) {
      presetSelect.value = exactOption.value;
      if (exactOption.value !== "custom") {
        label = exactOption.textContent;
      }
    } else {
      presetSelect.value = "custom";
    }
  }

  if (nameSpan.textContent !== label) nameSpan.textContent = label;
  const nameAria = `${t("javascriptStrings.colorHelper.colorNameAria")} ${label}`;
  if (nameSpan.getAttribute("aria-label") !== nameAria) nameSpan.setAttribute("aria-label", nameAria);
}

function syncColorDisplay(colorInputId) {
  syncColorDisplayElements(
    document.getElementById(colorInputId),
    document.getElementById(colorInputId + "Preset"),
    document.getElementById(colorInputId + "-name")
  );
}

const SPREAD_COLOR_FIELDS = [
  {
    key: "oddTextColor",
    preset: ".spread-odd-text-preset",
    input: ".spread-odd-text-color",
    name: ".spread-odd-text-name",
    label: ".spread-odd-text-label",
    fallback: "#000000"
  },
  {
    key: "oddBorderColor",
    preset: ".spread-odd-border-preset",
    input: ".spread-odd-border-color",
    name: ".spread-odd-border-name",
    label: ".spread-odd-border-label",
    fallback: "#FF0000"
  },
  {
    key: "oddBgColor",
    preset: ".spread-odd-bg-preset",
    input: ".spread-odd-bg-color",
    name: ".spread-odd-bg-name",
    label: ".spread-odd-bg-label",
    fallback: "#000000"
  },
  {
    key: "storyTextColor",
    preset: ".spread-story-text-preset",
    input: ".spread-story-text-color",
    name: ".spread-story-text-name",
    label: ".spread-story-text-label",
    fallback: "#111111"
  }
];

const SPREAD_SWATCH_KEYS = {
  oddBg: "oddBgColor",
  oddText: "oddTextColor",
  oddBorder: "oddBorderColor",
  storyText: "storyTextColor"
};

let spreadColorUid = 0;

const AI_PAGE_MIN = 2;
const AI_PAGE_MAX = 40;
const AI_TEXT_CONTRAST_MIN = 4.5;
const AI_BORDER_CONTRAST_MIN = 3;
const STORY_PAGE_BG = "#FFFFFF";
const AI_NAMED_COLORS = {
  black: "#000000",
  white: "#FFFFFF",
  yellow: "#FFFF00",
  red: "#FF0000",
  green: "#00FF00",
  "dark green": "#003300",
  blue: "#0000FF",
  "dark blue": "#000066",
  cyan: "#00FFFF",
  magenta: "#FF00FF",
  "very dark gray": "#111111",
  "dark gray": "#222222",
  gray: "#333333",
  grey: "#333333"
};

let lastAppliedAiTheme = null;

function normalizeAiPageCount(value) {
  let n = Number(value);
  if (!Number.isFinite(n)) n = 8;
  n = Math.round(n);
  if (n < AI_PAGE_MIN) n = AI_PAGE_MIN;
  if (n > AI_PAGE_MAX) n = AI_PAGE_MAX;
  if (n % 2 === 1) n = Math.min(AI_PAGE_MAX, n + 1);
  if (n % 2 === 1) n -= 1;
  return n;
}

function updateAiPageCountSummary({ snap = false } = {}) {
  if (!aiPageCountInput) return 8;
  const raw = aiPageCountInput.value.trim();
  const normalized = normalizeAiPageCount(raw === "" ? 8 : raw);
  const rawNumber = Number(raw);
  const adjusted = raw !== "" && Number.isFinite(rawNumber) && rawNumber !== normalized;
  if (snap) aiPageCountInput.value = String(normalized);
  const summary = document.getElementById("aiPageCountSummary");
  if (summary) {
    summary.textContent = t(!snap && adjusted ? "storyInput.pageCountAdjusted" : "storyInput.pageCountSummary", {
      pages: normalized,
      spreads: normalized / 2
    });
  }
  document.querySelectorAll("[data-ai-pages]").forEach((btn) => {
    const pages = btn.getAttribute("data-ai-pages");
    btn.setAttribute("aria-pressed", Number(pages) === normalized ? "true" : "false");
    btn.setAttribute("aria-label", t("storyInput.pageChipAria", { n: pages }));
  });
  return normalized;
}

function aiThemeMode() {
  return aiThemeMineInput?.checked ? "mine" : "ai";
}

function syncAiThemeChoice() {
  const aiChooses = aiThemeMode() === "ai";
  const notes = document.getElementById("aiColorNotesLabel");
  if (notes) notes.hidden = !aiChooses;
  const hint = document.getElementById("aiThemeHint");
  if (hint) hint.textContent = t(aiChooses ? "storyInput.themeHint" : "storyInput.themeHintMine");
  if (aiInput) aiInput.placeholder = t(aiChooses ? "storyInput.aiPlaceholderTheme" : "storyInput.aiPlaceholder");
}

function setAiFlowStatus(text, isError = false) {
  if (!aiFlowStatus) return;
  aiFlowStatus.textContent = text || "";
  aiFlowStatus.classList.toggle("ai-flow-status-error", Boolean(isError) && Boolean(text));
}

function initAiBrief() {
  if (aiPageCountInput) {
    aiPageCountInput.addEventListener("input", () => updateAiPageCountSummary({ snap: false }));
    aiPageCountInput.addEventListener("change", () => updateAiPageCountSummary({ snap: true }));
  }
  document.querySelectorAll("[data-ai-pages]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (!aiPageCountInput) return;
      aiPageCountInput.value = btn.getAttribute("data-ai-pages") || "8";
      updateAiPageCountSummary({ snap: true });
    });
  });
  document.querySelectorAll('input[name="aiColorTheme"]').forEach((el) => {
    el.addEventListener("change", syncAiThemeChoice);
  });
  updateAiPageCountSummary({ snap: true });
  syncAiThemeChoice();
}

function parseAiColorToken(raw) {
  if (!raw) return "";
  const text = String(raw).trim();
  const hexMatch = text.match(/#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})\b/);
  const bareMatch = hexMatch ? null : text.match(/(?:^|\s)([0-9a-fA-F]{6})(?:\s|$)/);
  let h = "";
  if (hexMatch) h = `#${hexMatch[1]}`;
  else if (bareMatch) h = `#${bareMatch[1]}`;
  if (h) {
    if (/^#[0-9a-fA-F]{3}$/.test(h)) h = `#${h[1]}${h[1]}${h[2]}${h[2]}${h[3]}${h[3]}`;
    if (/^#[0-9a-fA-F]{6}$/.test(h)) return h.toUpperCase();
  }
  return AI_NAMED_COLORS[text.toLowerCase()] || "";
}

function hexToRgbBytes(hex) {
  const h = parseAiColorToken(hex);
  if (!h) return null;
  return {
    r: parseInt(h.slice(1, 3), 16),
    g: parseInt(h.slice(3, 5), 16),
    b: parseInt(h.slice(5, 7), 16)
  };
}

function channelLuminance(channel) {
  const s = channel / 255;
  return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
}

function contrastRatio(hexA, hexB) {
  const a = hexToRgbBytes(hexA);
  const b = hexToRgbBytes(hexB);
  if (!a || !b) return 1;
  const l1 = 0.2126 * channelLuminance(a.r) + 0.7152 * channelLuminance(a.g) + 0.0722 * channelLuminance(a.b);
  const l2 = 0.2126 * channelLuminance(b.r) + 0.7152 * channelLuminance(b.g) + 0.0722 * channelLuminance(b.b);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

function normalizeHex(hex, fallback = "#000000") {
  let h = (hex || "").trim();
  if (!h) h = fallback;
  if (!h.startsWith("#")) h = `#${h}`;
  if (/^#[0-9a-fA-F]{3}$/.test(h)) {
    h = `#${h[1]}${h[1]}${h[2]}${h[2]}${h[3]}${h[3]}`;
  }
  if (!/^#[0-9a-fA-F]{6}$/.test(h)) return fallback.toUpperCase();
  return h.toUpperCase();
}

function getBookColors() {
  return {
    oddTextColor: normalizeHex(oddTextColorInput?.value, "#FFFF00"),
    oddBorderColor: normalizeHex(oddBorderColorInput?.value, "#FF0000"),
    oddBgColor: normalizeHex(oddBgColorInput?.value, "#000000"),
    storyTextColor: normalizeHex(storyTextColorInput?.value, "#111111")
  };
}

function readSpreadColorInputs(card) {
  const book = getBookColors();
  const colors = {};
  for (const field of SPREAD_COLOR_FIELDS) {
    const input = card.querySelector(field.input);
    colors[field.key] = normalizeHex(input?.value, book[field.key] || field.fallback);
  }
  return colors;
}

function colorsDifferFromBook(colors) {
  const book = getBookColors();
  return SPREAD_COLOR_FIELDS.some((field) => {
    if (typeof colors[field.key] !== "string" || !colors[field.key].trim()) return false;
    return normalizeHex(colors[field.key], field.fallback) !== normalizeHex(book[field.key], field.fallback);
  });
}

function mirrorBookColorsOntoCard(card) {
  const book = getBookColors();
  for (const field of SPREAD_COLOR_FIELDS) {
    const input = card.querySelector(field.input);
    const preset = card.querySelector(field.preset);
    const name = card.querySelector(field.name);
    if (!input) continue;
    input.value = normalizeHex(book[field.key], field.fallback);
    syncColorDisplayElements(input, preset, name);
  }
}

function syncFollowingSpreadColorsFromBook() {
  if (!spreadsContainer) return;
  spreadsContainer.querySelectorAll(".spread-card").forEach((card) => {
    const useBook = card.querySelector(".use-book-colors");
    if (!useBook || !useBook.checked) return;
    if (card.dataset.colorsDirty === "1") return;
    mirrorBookColorsOntoCard(card);
  });
}

function resolveSpreadColors(card) {
  const useBookColors = card.querySelector(".use-book-colors")?.checked !== false;
  if (useBookColors) return { useBookColors: true, ...getBookColors() };
  return { useBookColors: false, ...readSpreadColorInputs(card) };
}

function refreshSpreadColorNames(card) {
  for (const field of SPREAD_COLOR_FIELDS) {
    syncColorDisplayElements(
      card.querySelector(field.input),
      card.querySelector(field.preset),
      card.querySelector(field.name)
    );
  }
}

function updateSpreadColorSummary(card) {
  const colors = resolveSpreadColors(card);
  const status = colors.useBookColors
    ? t("spreadCard.usingBookColors")
    : t("spreadCard.usingCustomColors");
  const statusEl = card.querySelector(".spread-color-status");
  if (statusEl && statusEl.textContent !== status) statusEl.textContent = status;
  card.querySelectorAll(".spread-color-swatch").forEach((swatch) => {
    const key = SPREAD_SWATCH_KEYS[swatch.dataset.swatch];
    if (!key) return;
    const next = colors[key];
    const name = hexToColorName(next);
    if (swatch.dataset.hex !== next) {
      swatch.style.background = next;
      swatch.dataset.hex = next;
    }
    if (swatch.title !== name) swatch.title = name;
  });
  const summary = card.querySelector(".spread-colors summary");
  if (summary) {
    const summaryLabel = t("spreadCard.colorsSummaryAria", {
      status,
      bg: hexToColorName(colors.oddBgColor),
      text: hexToColorName(colors.oddTextColor),
      border: hexToColorName(colors.oddBorderColor),
      story: hexToColorName(colors.storyTextColor)
    });
    if (summary.getAttribute("aria-label") !== summaryLabel) summary.setAttribute("aria-label", summaryLabel);
  }
}

function wireSpreadColors(card, initial = {}) {
  const useBookInput = card.querySelector(".use-book-colors");
  const fields = card.querySelector(".spread-color-fields");
  const details = card.querySelector(".spread-colors");
  if (!useBookInput || !fields) return;

  spreadColorUid += 1;
  const uid = `spread-color-${spreadColorUid}`;
  const book = getBookColors();
  const stored = {};
  let hasStored = false;
  for (const field of SPREAD_COLOR_FIELDS) {
    if (typeof initial[field.key] === "string" && initial[field.key].trim()) {
      stored[field.key] = initial[field.key];
      hasStored = true;
    }
  }
  const useCustom = initial.useBookColors === false;

  for (const field of SPREAD_COLOR_FIELDS) {
    const input = card.querySelector(field.input);
    const preset = card.querySelector(field.preset);
    const name = card.querySelector(field.name);
    const label = card.querySelector(field.label);
    if (!input || !preset || !name) continue;
    input.id = `${uid}-${field.key}`;
    preset.id = `${uid}-${field.key}-preset`;
    name.id = `${uid}-${field.key}-name`;
    preset.setAttribute("aria-describedby", name.id);
    input.setAttribute("aria-describedby", name.id);
    if (label) label.setAttribute("for", preset.id);

    const sourceHex = hasStored ? stored[field.key] || book[field.key] : book[field.key];
    input.value = normalizeHex(sourceHex, field.fallback);
    syncColorDisplayElements(input, preset, name);

    input.addEventListener("input", () => {
      card.dataset.colorsDirty = "1";
      syncColorDisplayElements(input, preset, name);
      updateSpreadColorSummary(card);
      scheduleLivePreview(true);
    });
    preset.addEventListener("change", () => {
      if (preset.value !== "custom") input.value = preset.value;
      card.dataset.colorsDirty = "1";
      syncColorDisplayElements(input, preset, name);
      if (preset.value === "custom") input.focus();
      updateSpreadColorSummary(card);
      scheduleLivePreview(true);
    });
  }

  const differs = hasStored && colorsDifferFromBook(stored);
  if (useCustom || differs) card.dataset.colorsDirty = "1";
  else delete card.dataset.colorsDirty;

  useBookInput.checked = !useCustom;
  fields.hidden = !useCustom;
  if (details && useCustom) details.open = true;

  useBookInput.addEventListener("change", () => {
    if (!useBookInput.checked && card.dataset.colorsDirty !== "1") {
      mirrorBookColorsOntoCard(card);
    }
    fields.hidden = useBookInput.checked;
    updateSpreadColorSummary(card);
    scheduleLivePreview(true);
  });

  updateSpreadColorSummary(card);
}

function initColorPickers() {
  const colorIds = ["oddTextColor", "oddBorderColor", "oddBgColor", "storyTextColor"];
  colorIds.forEach((id) => {
    const colorInput = document.getElementById(id);
    const presetSelect = document.getElementById(id + "Preset");
    if (!colorInput) return;

    colorInput.addEventListener("input", () => {
      syncColorDisplay(id);
      scheduleLivePreview(true);
    });

    if (presetSelect) {
      presetSelect.addEventListener("change", () => {
        if (presetSelect.value !== "custom") {
          colorInput.value = presetSelect.value;
        }
        syncColorDisplay(id);
        if (presetSelect.value === "custom") {
          colorInput.focus();
        }
        scheduleLivePreview(true);
      });
    }

    syncColorDisplay(id);
  });
}

function setStatus(text, isError = false) {
  if (!statusMessage) return;
  statusMessage.textContent = text;
  statusMessage.style.color = isError ? "#ff9e9e" : "#c6d0dd";
}

function closeHeaderMoreMenu() {
  const menu = document.getElementById("headerMoreMenu");
  if (menu) menu.open = false;
}

function showHelpModal() {
  if (!helpModal) return;
  closeHeaderMoreMenu();
  hideUserGuideModal();
  hideDraftsModal();
  helpModal.hidden = false;
  helpModal.style.display = "flex";
  helpModal.setAttribute("aria-hidden", "false");
  if (closeHelpButton) closeHelpButton.focus();
}

function hideHelpModal() {
  if (!helpModal) return;
  helpModal.hidden = true;
  helpModal.style.display = "none";
  helpModal.setAttribute("aria-hidden", "true");
}

function showUserGuideModal() {
  if (!userGuideModal) return;
  closeHeaderMoreMenu();
  hideHelpModal();
  hideDraftsModal();
  userGuideModal.hidden = false;
  userGuideModal.style.display = "flex";
  userGuideModal.setAttribute("aria-hidden", "false");
  if (closeUserGuideButton) closeUserGuideButton.focus();
}

function hideUserGuideModal() {
  if (!userGuideModal) return;
  userGuideModal.hidden = true;
  userGuideModal.style.display = "none";
  userGuideModal.setAttribute("aria-hidden", "true");
}

function showDraftsModal() {
  if (!draftsModal) return;
  closeHeaderMoreMenu();
  hideHelpModal();
  hideUserGuideModal();
  renderDraftsList();
  draftsModal.hidden = false;
  draftsModal.style.display = "flex";
  draftsModal.setAttribute("aria-hidden", "false");
  if (closeDraftsButton) closeDraftsButton.focus();
}

function hideDraftsModal() {
  if (!draftsModal) return;
  draftsModal.hidden = true;
  draftsModal.style.display = "none";
  draftsModal.setAttribute("aria-hidden", "true");
}

const SEEN_START_KEY = "cviBookBuilderSeenStart";
const DRAWER_META = {
  style: { title: "workspace.style", hint: "drawers.styleHint", guide: "ug-presets" },
  images: { title: "workspace.images", hint: "drawers.imagesHint", guide: "ug-images" },
  digitize: { title: "workspace.digitize", hint: "drawers.digitizeHint", guide: "ug-digitize" },
  bookDetails: { title: "workspace.bookDetails", hint: "drawers.bookDetailsHint", guide: "ug-book-setup" },
  notes: { title: "workspace.notes", hint: "drawers.notesHint", guide: "ug-tvi" },
  addContent: { title: "workspace.addContent", hint: "drawers.addContentHint", guide: "ug-story" }
};

let appView = "start";
let appPath = null;
let openDrawerName = null;

function markStartSeen() {
  try {
    localStorage.setItem(SEEN_START_KEY, "1");
  } catch (e) {
    /* ignore */
  }
}

function placeNode(node, slot) {
  if (!node || !slot) return;
  if (node.parentElement !== slot) slot.appendChild(node);
}

function refreshPathCopy() {
  const titleEl = document.getElementById("pathViewTitle");
  const leadEl = document.getElementById("pathViewLead");
  if (!appPath || appPath === "blank") return;
  if (titleEl) titleEl.textContent = t(`startScreen.paths.${appPath}.title`);
  if (leadEl) leadEl.textContent = t(`startScreen.paths.${appPath}.blurb`);
}

function placeShellPanels() {
  const titleField = document.getElementById("bookTitleField");
  const bookDetails = document.getElementById("bookDetailsFields");
  const activityField = document.getElementById("activityPromptField");
  const storyPanel = document.getElementById("storyInputPanel");
  const digitizePanel = document.getElementById("digitizeBookPanel");
  placeNode(
    activityField,
    document.getElementById(appView === "path" ? "pathActivitySlot" : "activityPromptHome")
  );

  if (appView === "path") {
    placeNode(titleField, document.getElementById("pathTitleSlot"));
    placeNode(bookDetails, document.getElementById("pathBookDetailsSlot"));
    if (appPath === "ai") {
      placeNode(storyPanel, document.getElementById("pathToolSlot"));
      placeNode(digitizePanel, document.getElementById("drawerDigitizeBody"));
      setDigitizeTypeLocked(false);
    } else if (appPath === "digitize" || appPath === "nook") {
      placeNode(digitizePanel, document.getElementById("pathToolSlot"));
      placeNode(storyPanel, document.getElementById("drawerAddContentBody"));
      setDigitizeMode(appPath === "nook" ? "nook" : "normal");
      setDigitizeTypeLocked(true);
    } else {
      placeNode(storyPanel, document.getElementById("drawerAddContentBody"));
      placeNode(digitizePanel, document.getElementById("drawerDigitizeBody"));
      setDigitizeTypeLocked(false);
    }
  } else {
    placeNode(titleField, document.getElementById("workspaceTitleSlot"));
    placeNode(bookDetails, document.getElementById("drawerBookDetailsBody"));
    placeNode(storyPanel, document.getElementById("drawerAddContentBody"));
    placeNode(digitizePanel, document.getElementById("drawerDigitizeBody"));
    setDigitizeTypeLocked(false);
  }
}

function setAppView(view, path = appPath) {
  appView = view;
  appPath = path;
  document.body.dataset.appView = view;
  if (appPath) document.body.dataset.appPath = appPath;
  else delete document.body.dataset.appPath;

  const startView = document.getElementById("startView");
  const pathView = document.getElementById("pathView");
  const workspaceView = document.getElementById("workspaceView");
  if (startView) startView.hidden = view !== "start";
  if (pathView) pathView.hidden = view !== "path";
  if (workspaceView) workspaceView.hidden = view !== "workspace";

  placeShellPanels();
  refreshPathCopy();
  if (view === "start") renderStartDrafts();
  if (view === "workspace") scheduleLivePreview(true);
}

function chooseStartPath(path) {
  markStartSeen();
  closeDrawer();
  if (path === "blank") {
    setAppView("workspace", "blank");
    return;
  }
  setAppView("path", path);
  const titleInput = document.getElementById("bookTitle");
  if (titleInput) titleInput.focus();
}

function enterWorkspace() {
  markStartSeen();
  closeDrawer();
  setAppView("workspace", appPath || "blank");
}

function currentBookIsEmpty() {
  const title = (bookTitleInput?.value || "").trim();
  if (title) return false;
  const cards = Array.from(spreadsContainer?.querySelectorAll(".spread-card") || []);
  return cards.every((card) => {
    const story = (card.querySelector(".story-text")?.value || "").trim();
    const odd = (card.querySelector(".odd-text")?.value || "").trim();
    const salient = (card.querySelector(".salient-features")?.value || "").trim();
    const prompt = (card.querySelector(".image-prompt")?.value || "").trim();
    const files = card.currentFiles?.length || 0;
    return !story && !odd && !salient && !prompt && !files;
  });
}

function renderStartDrafts() {
  const section = document.getElementById("startContinueSection");
  const list = document.getElementById("startDraftsList");
  if (!section || !list) return;
  const drafts = loadDraftsFromStorage();
  if (!drafts.length) {
    section.hidden = true;
    list.innerHTML = "";
    return;
  }
  section.hidden = false;
  list.innerHTML = "";
  drafts.slice(0, 3).forEach((d, index) => {
    const row = document.createElement("div");
    row.className = "start-draft-row";
    const label = document.createElement("span");
    const title = d.state?.bookTitle || d.name || t("javascriptStrings.drafts.draftFallbackTitle", { n: index + 1 });
    label.textContent = t("startScreen.continueLatest", { title });
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "primary";
    btn.textContent = t("javascriptStrings.drafts.loadBtn");
    btn.addEventListener("click", () => loadDraftById(d.id, { confirm: !currentBookIsEmpty() }));
    row.appendChild(label);
    row.appendChild(btn);
    list.appendChild(row);
  });
}

function closeDrawer() {
  const overlay = document.getElementById("appDrawerOverlay");
  if (overlay) overlay.hidden = true;
  openDrawerName = null;
  document.querySelectorAll(".drawer-panel").forEach((panel) => {
    panel.hidden = true;
  });
}

function openDrawer(name) {
  const meta = DRAWER_META[name];
  const overlay = document.getElementById("appDrawerOverlay");
  const titleEl = document.getElementById("appDrawerTitle");
  const hintEl = document.getElementById("appDrawerHint");
  if (!meta || !overlay) return;
  if (appView !== "workspace") setAppView("workspace", appPath || "blank");
  placeShellPanels();
  openDrawerName = name;
  overlay.hidden = false;
  if (titleEl) titleEl.textContent = t(meta.title);
  if (hintEl) hintEl.textContent = t(meta.hint);
  document.querySelectorAll(".drawer-panel").forEach((panel) => {
    panel.hidden = true;
  });
  const body = document.getElementById(
    name === "style"
      ? "drawerStyleBody"
      : name === "images"
        ? "drawerImagesBody"
        : name === "digitize"
          ? "drawerDigitizeBody"
          : name === "bookDetails"
            ? "drawerBookDetailsBody"
            : name === "notes"
              ? "drawerNotesBody"
              : "drawerAddContentBody"
  );
  if (body) body.hidden = false;
  const closeBtn = document.getElementById("appDrawerClose");
  if (closeBtn) closeBtn.focus();
  if (name === "digitize") {
    window.dispatchEvent(new Event("resize"));
  }
}

function openUserGuideSection(sectionId) {
  showUserGuideModal();
  requestAnimationFrame(() => {
    const target = document.getElementById(sectionId);
    if (target) target.scrollIntoView({ behavior: "smooth", block: "start" });
  });
}

function initAppShell() {
  document.querySelectorAll("[data-start-path]").forEach((btn) => {
    btn.addEventListener("click", () => chooseStartPath(btn.getAttribute("data-start-path")));
  });

  const skipBtn = document.getElementById("skipToWorkspaceButton");
  if (skipBtn) skipBtn.addEventListener("click", () => chooseStartPath("blank"));

  const backBtn = document.getElementById("pathBackButton");
  if (backBtn) backBtn.addEventListener("click", () => setAppView("start", null));

  const continueBtn = document.getElementById("pathContinueButton");
  if (continueBtn) continueBtn.addEventListener("click", () => enterWorkspace());

  const allDraftsBtn = document.getElementById("startAllDraftsButton");
  if (allDraftsBtn) allDraftsBtn.addEventListener("click", showDraftsModal);

  document.querySelectorAll("[data-open-drawer]").forEach((btn) => {
    btn.addEventListener("click", () => openDrawer(btn.getAttribute("data-open-drawer")));
  });

  const overlay = document.getElementById("appDrawerOverlay");
  const closeBtn = document.getElementById("appDrawerClose");
  if (closeBtn) closeBtn.addEventListener("click", closeDrawer);
  if (overlay) {
    overlay.addEventListener("click", (e) => {
      if (e.target === overlay) closeDrawer();
    });
  }

  const learnMore = document.getElementById("appDrawerLearnMore");
  if (learnMore) {
    learnMore.addEventListener("click", () => {
      const sectionId = DRAWER_META[openDrawerName]?.guide;
      if (sectionId) openUserGuideSection(sectionId);
    });
  }

  const addContentDigitize = document.getElementById("addContentOpenDigitize");
  if (addContentDigitize) {
    addContentDigitize.addEventListener("click", () => openDrawer("digitize"));
  }

  document.addEventListener("click", (e) => {
    const menu = document.getElementById("headerMoreMenu");
    if (!menu || !menu.open) return;
    if (!(e.target instanceof Node) || menu.contains(e.target)) return;
    menu.open = false;
  });
}

function safePptColor(hex) {
  if (!hex) return "000000";
  return hex.replace("#", "").toUpperCase();
}

/** Body copy has no outline, so pick a candidate that can be read on the background. */
function readablePptColor(background, candidates) {
  for (const candidate of candidates) {
    if (contrastRatio(candidate, background) >= AI_TEXT_CONTRAST_MIN) return safePptColor(candidate);
  }
  return "FFFFFF";
}

function isHeicLikeFile(file) {
  if (!file || !file.name) return false;
  const lower = file.name.toLowerCase();
  const t = (file.type || "").toLowerCase();
  return (
    lower.endsWith(".heic") ||
    lower.endsWith(".heif") ||
    t === "image/heic" ||
    t === "image/heif" ||
    t === "image/heif-sequence"
  );
}

/** Newer libheif (tracks upstream); handles many iPhone HEICs that fail in heic2any. */
const HEIC_TO_CDN = "https://cdn.jsdelivr.net/npm/heic-to@1.4.2/+esm";

let heicToLoadPromise = null;
function loadHeicTo() {
  if (!heicToLoadPromise) {
    heicToLoadPromise = import(HEIC_TO_CDN).then((mod) => {
      const fn = mod.heicTo;
      if (typeof fn !== "function") {
        throw new Error("HEIC converter (heic-to) did not load correctly.");
      }
      return fn;
    });
  }
  return heicToLoadPromise;
}

let heic2anyLoadPromise = null;
function loadHeic2any() {
  if (!heic2anyLoadPromise) {
    heic2anyLoadPromise = import("https://cdn.jsdelivr.net/npm/heic2any@0.0.4/+esm").then((mod) => {
      const fn = mod.default;
      if (typeof fn !== "function") {
        throw new Error("HEIC converter (heic2any) did not load correctly.");
      }
      return fn;
    });
  }
  return heic2anyLoadPromise;
}

async function convertHeicLikeToJpegFile(file) {
  const base = file.name.replace(/\.[^/.]+$/i, "") || "image";
  const toJpegFile = (blob) => {
    if (!blob || !(blob instanceof Blob)) {
      throw new Error("HEIC conversion produced no image data.");
    }
    return new File([blob], `${base}.jpg`, { type: "image/jpeg", lastModified: Date.now() });
  };

  const attempts = [];

  try {
    const heicTo = await loadHeicTo();
    const blob = await heicTo({ blob: file, type: "image/jpeg", quality: 0.92 });
    return toJpegFile(blob);
  } catch (e) {
    attempts.push(e);
    console.warn("heic-to conversion failed:", e);
  }

  try {
    const heic2any = await loadHeic2any();
    const result = await heic2any({
      blob: file,
      toType: "image/jpeg",
      quality: 0.92
    });
    const blob = Array.isArray(result) ? result[0] : result;
    return toJpegFile(blob);
  } catch (e) {
    attempts.push(e);
    console.warn("heic2any conversion failed:", e);
  }

  const detail = attempts
    .map((e) => (e && e.message ? e.message : String(e)))
    .filter(Boolean)
    .join(" · ");
  throw new Error(
    `${detail || t("javascriptStrings.errors.heicConversionFailed")}${t("javascriptStrings.errors.heicHelpSuffix")}`
  );
}

async function ensureBrowserCompatibleImageFile(file) {
  if (!isHeicLikeFile(file)) return file;
  return convertHeicLikeToJpegFile(file);
}

function setImageToolStatus(text, isError = false) {
  if (!imageToolStatus) return;
  imageToolStatus.textContent = text;
  imageToolStatus.style.color = isError ? "#ff9e9e" : "#b9c2ce";
}

function revokeCurrentSourceObjectUrl() {
  if (currentSourceObjectUrl) {
    URL.revokeObjectURL(currentSourceObjectUrl);
    currentSourceObjectUrl = null;
  }
}

function revokeProcessedResultUrl() {
  if (processedResultObjectUrl) {
    URL.revokeObjectURL(processedResultObjectUrl);
    processedResultObjectUrl = null;
  }
}

function resetProcessedPreview() {
  revokeProcessedResultUrl();
  if (processedPreviewImage) {
    processedPreviewImage.removeAttribute("src");
    processedPreviewImage.hidden = true;
  }
  if (processedPlaceholder) {
    processedPlaceholder.hidden = false;
  }
  if (downloadProcessedButton) {
    downloadProcessedButton.setAttribute("href", "#");
    downloadProcessedButton.setAttribute("aria-disabled", "true");
    downloadProcessedButton.classList.add("disabled");
  }
}

function setSourcePreview(url, options = {}) {
  const { isObjectUrl = false, statusText = "", sourceName = "" } = options;
  if (!url) return;

  revokeCurrentSourceObjectUrl();
  currentSourceUrl = url;
  currentSourceName = sourceName;
  if (isObjectUrl) {
    currentSourceObjectUrl = url;
  }

  if (sourcePreviewImage) {
    sourcePreviewImage.src = url;
    sourcePreviewImage.hidden = false;
  }
  if (sourcePlaceholder) {
    sourcePlaceholder.hidden = true;
  }

  resetProcessedPreview();
  if (statusText) setImageToolStatus(statusText);
}


function renderWikimediaResults(items) {
  if (!wikimediaResults) return;
  wikimediaResults.innerHTML = "";

  if (!items.length) {
    wikimediaResults.innerHTML = `<p class="hint">${t("javascriptStrings.imageTool.noWikiResults")}</p>`;
    return;
  }

  items.forEach((item) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "wikimedia-result-card";
    const img = document.createElement("img");
    img.src = item.thumbUrl;
    img.alt = item.title;
    const title = document.createElement("div");
    title.className = "wikimedia-title";
    title.textContent = item.title;
    button.appendChild(img);
    button.appendChild(title);
    button.addEventListener("click", () => {
      setSourcePreview(item.fullUrl, {
        statusText: `${t("javascriptStrings.imageTool.selectedWikiImage")} ${item.title}`,
        sourceName: item.title
      });
    });
    wikimediaResults.appendChild(button);
  });
}

async function searchWikimediaCommons() {
  if (!wikimediaQueryInput || !wikimediaSearchButton) return;
  const query = (wikimediaQueryInput.value || "").trim();
  if (!query) {
    setImageToolStatus(t("javascriptStrings.imageTool.enterWikiTerm"), true);
    return;
  }

  wikimediaSearchButton.disabled = true;
  setImageToolStatus(t("javascriptStrings.imageTool.searchingWiki"));
  if (wikimediaResults) {
    wikimediaResults.innerHTML = "";
  }

  try {
    const url = `https://commons.wikimedia.org/w/api.php?action=query&format=json&origin=*&generator=search&gsrnamespace=6&gsrlimit=12&gsrsearch=${encodeURIComponent(query)}&prop=imageinfo&iiprop=url|mime|thumburl&iiurlwidth=320`;
    const res = await fetch(url);
    if (!res.ok) {
      throw new Error(`Wikimedia request failed (${res.status}).`);
    }
    const data = await res.json();
    const pages = Object.values(data.query?.pages || {});
    const items = pages
      .map((page) => {
        const info = page.imageinfo && page.imageinfo[0];
        if (!info || !info.url) return null;
        return {
          title: (page.title || "").replace(/^File:/i, ""),
          fullUrl: info.url,
          thumbUrl: info.thumburl || info.url
        };
      })
      .filter(Boolean);

    renderWikimediaResults(items);
    setImageToolStatus(t("javascriptStrings.imageTool.foundWikiImages", { n: items.length }));
  } catch (err) {
    console.error(err);
    setImageToolStatus(
      `${t("javascriptStrings.imageTool.wikiSearchFailed")}${err.message || t("javascriptStrings.errors.unknownFallback")}`,
      true
    );
  } finally {
    wikimediaSearchButton.disabled = false;
  }
}

async function loadCurrentSourceBlob() {
  if (!currentSourceUrl) throw new Error(t("javascriptStrings.imageTool.chooseImageSource"));
  const sourceResponse = await fetch(currentSourceUrl);
  if (!sourceResponse.ok) {
    throw new Error(`Failed to load source image (${sourceResponse.status}).`);
  }
  return sourceResponse.blob();
}

function showProcessedBlob(finalBlob, downloadSuffix) {
  revokeProcessedResultUrl();
  processedResultObjectUrl = URL.createObjectURL(finalBlob);

  if (processedPreviewImage) {
    processedPreviewImage.src = processedResultObjectUrl;
    processedPreviewImage.hidden = false;
  }
  if (processedPlaceholder) {
    processedPlaceholder.hidden = true;
  }
  if (downloadProcessedButton) {
    downloadProcessedButton.href = processedResultObjectUrl;
    const baseName = currentSourceName ? currentSourceName.replace(/\.[^/.]+$/, "") : "isolated-object";
    downloadProcessedButton.download = `${baseName}-${downloadSuffix}.png`;
    downloadProcessedButton.setAttribute("aria-disabled", "false");
    downloadProcessedButton.classList.remove("disabled");
  }
}

async function processCurrentImage() {
  if (!currentSourceUrl) {
    setImageToolStatus(t("javascriptStrings.imageTool.chooseImageSource"), true);
    return;
  }

  if (!processImageButton) return;
  processImageButton.disabled = true;
  setImageToolStatus(t("javascriptStrings.imageTool.processingImage"));

  try {
    const sourceBlob = await loadCurrentSourceBlob();
    const finalBlob = await isolateImageBlob(sourceBlob, (stage) => {
      if (stage === "loading-model") setImageToolStatus(t("javascriptStrings.imageTool.loadingBackgroundModel"));
    });
    showProcessedBlob(finalBlob, "isolated");
    setImageToolStatus(t("javascriptStrings.imageTool.processingDone"));
  } catch (err) {
    console.error(err);
    if (err instanceof EmptyCutoutError || err?.name === "EmptyCutoutError") {
      setImageToolStatus(t("javascriptStrings.imageTool.cutoutRejected"), true);
    } else {
      setImageToolStatus(
        `${t("javascriptStrings.imageTool.processingFailed")}${err.message || t("javascriptStrings.errors.unknownFallback")}`,
        true
      );
    }
  } finally {
    processImageButton.disabled = false;
  }
}

/** Remove background (and optional per-object outline) — shared with Digitize Book. */
async function isolateImageBlob(sourceBlob, onStage) {
  const cutout = await removeBackgroundFromBlob(sourceBlob, { onStage });
  if (outlineEnabledInput && outlineEnabledInput.checked) {
    const color = outlineColorInput ? outlineColorInput.value : "#FFFF00";
    const thickness = outlineThicknessInput ? Number(outlineThicknessInput.value) : 6;
    return outlineCutoutBlob(cutout, color, thickness);
  }
  return cutout;
}

function rebuildSpreadsFromDigitized(spreads) {
  releaseAllSpreadImages();
  spreadsContainer.innerHTML = "";
  if (!spreads.length) {
    addSpread();
    scheduleLivePreview(true);
    enterWorkspace();
    return;
  }
  for (const spread of spreads) {
    addSpread({
      storyText: spread.storyText || "",
      oddText: spread.oddText || "",
      salientFeatures: spread.salientFeatures || "",
      imagePrompt: spread.imagePrompt || "",
      imageFiles: Array.isArray(spread.imageFiles) ? spread.imageFiles.slice(0, 4) : []
    });
  }
  renumberSpreads();
  scheduleLivePreview(true);
  performAutosaveDraft();
  enterWorkspace();
}

function initImageIsolator() {
  if (!localImageInput || !processImageButton) return;

  localImageInput.addEventListener("change", async () => {
    const file = localImageInput.files && localImageInput.files[0];
    if (!file) return;
    try {
      if (isHeicLikeFile(file)) {
        setImageToolStatus(t("javascriptStrings.imageTool.convertingHeic"));
      }
      const readyFile = await ensureBrowserCompatibleImageFile(file);
      const objectUrl = URL.createObjectURL(readyFile);
      const note = readyFile !== file ? ` ${t("javascriptStrings.imageTool.convertedFromHeic")}` : "";
      setSourcePreview(objectUrl, {
        isObjectUrl: true,
        statusText: `${t("javascriptStrings.imageTool.selectedLocalImage")} ${readyFile.name}${note}`,
        sourceName: readyFile.name
      });
    } catch (err) {
      console.error(err);
      setImageToolStatus(
        `${t("javascriptStrings.imageTool.couldNotLoadImage")} ${err.message || t("javascriptStrings.errors.unknownFallback")}`,
        true
      );
    }
  });

  if (wikimediaSearchButton) {
    wikimediaSearchButton.addEventListener("click", searchWikimediaCommons);
  }

  if (wikimediaQueryInput) {
    wikimediaQueryInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        searchWikimediaCommons();
      }
    });
  }

  if (outlineThicknessInput && outlineThicknessValue) {
    outlineThicknessValue.textContent = `${outlineThicknessInput.value}px`;
    outlineThicknessInput.addEventListener("input", () => {
      outlineThicknessValue.textContent = `${outlineThicknessInput.value}px`;
    });
  }

  processImageButton.addEventListener("click", processCurrentImage);
}

// Screen copies only. Original files stay intact for PowerPoint export.
// A phone photo decoded at full size is tens of megabytes, and the spread
// thumbnail plus the live preview each decoded one.
const DISPLAY_THUMB_EDGE = Math.min(512, Math.round(160 * Math.min(window.devicePixelRatio || 1, 2)));
const DISPLAY_PREVIEW_EDGE = Math.min(2048, Math.round(1100 * Math.min(window.devicePixelRatio || 1, 2)));
const displayImageJobs = new Map();
const resolvedDisplayImages = new Map();
const displayWorkQueue = [];
let displayWorkActive = 0;

function enqueueDisplayWork(task) {
  return new Promise((resolve, reject) => {
    displayWorkQueue.push({ task, resolve, reject });
    pumpDisplayWork();
  });
}

function pumpDisplayWork() {
  while (displayWorkActive < 2 && displayWorkQueue.length) {
    const job = displayWorkQueue.shift();
    displayWorkActive += 1;
    job.task().then(job.resolve, job.reject).finally(() => {
      displayWorkActive -= 1;
      pumpDisplayWork();
    });
  }
}

function displayImageMime(file) {
  const type = (file.type || "").toLowerCase();
  if (type === "image/png" || type === "image/webp") return type;
  const name = (file.name || "").toLowerCase();
  if (name.endsWith(".png")) return "image/png";
  if (name.endsWith(".webp")) return "image/webp";
  return "image/jpeg";
}

function canvasToBlob(canvas, type, quality) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (!blob) {
        reject(new Error("Could not encode a display image."));
        return;
      }
      resolve(blob);
    }, type, quality);
  });
}

async function scaledBitmapUrl(bitmap, mime, maxEdge) {
  const longest = Math.max(bitmap.width, bitmap.height);
  if (longest <= maxEdge) return null;
  const scale = maxEdge / longest;
  const width = Math.max(1, Math.round(bitmap.width * scale));
  const height = Math.max(1, Math.round(bitmap.height * scale));
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext("2d");
  ctx.drawImage(bitmap, 0, 0, width, height);
  const quality = mime === "image/jpeg" || mime === "image/webp" ? 0.85 : undefined;
  const blob = await canvasToBlob(canvas, mime, quality);
  return URL.createObjectURL(blob);
}

async function buildDisplayImages(file) {
  if (typeof createImageBitmap !== "function") {
    const url = URL.createObjectURL(file);
    return { thumbUrl: url, previewUrl: url };
  }
  const bitmap = await createImageBitmap(file);
  try {
    const mime = displayImageMime(file);
    const thumbUrl = await scaledBitmapUrl(bitmap, mime, DISPLAY_THUMB_EDGE);
    const previewUrl = await scaledBitmapUrl(bitmap, mime, DISPLAY_PREVIEW_EDGE);
    if (!thumbUrl && !previewUrl) {
      const url = URL.createObjectURL(file);
      return { thumbUrl: url, previewUrl: url };
    }
    if (!previewUrl) {
      return { thumbUrl, previewUrl: URL.createObjectURL(file) };
    }
    if (!thumbUrl) {
      return { thumbUrl: previewUrl, previewUrl };
    }
    return { thumbUrl, previewUrl };
  } finally {
    bitmap.close();
  }
}

function ensureDisplayImages(file) {
  let pending = displayImageJobs.get(file);
  if (!pending) {
    pending = enqueueDisplayWork(() => buildDisplayImages(file));
    displayImageJobs.set(file, pending);
    pending.then((urls) => {
      if (displayImageJobs.get(file) === pending) resolvedDisplayImages.set(file, urls);
    }).catch(() => {
      if (displayImageJobs.get(file) === pending) displayImageJobs.delete(file);
    });
  }
  return pending;
}

function releaseDisplayImage(file) {
  const pending = displayImageJobs.get(file);
  if (!pending) return;
  displayImageJobs.delete(file);
  resolvedDisplayImages.delete(file);
  pending.then((urls) => {
    const seen = new Set();
    for (const url of [urls.thumbUrl, urls.previewUrl]) {
      if (!url || seen.has(url)) continue;
      seen.add(url);
      URL.revokeObjectURL(url);
    }
  }).catch(() => {});
}

function releaseAllSpreadImages() {
  spreadsContainer.querySelectorAll(".spread-card").forEach((card) => {
    for (const file of card.currentFiles || []) releaseDisplayImage(file);
  });
}

function assignDisplayImage(img, file, kind) {
  const generation = (Number(img.dataset.displayGen) || 0) + 1;
  img.dataset.displayGen = String(generation);
  img.decoding = "async";

  // Thumbnails and the live preview are created detached and inserted by the
  // caller. A cached photo used to be applied immediately, see a disconnected
  // image, and leave it with no src. The next edit (or Refresh Preview) then
  // showed the filename as a broken image while the old thumbnail stayed up.
  const paintWhenInserted = (paint) => {
    if (img.dataset.displayGen !== String(generation)) return;
    if (img.isConnected) {
      paint();
      return;
    }
    queueMicrotask(() => {
      if (img.dataset.displayGen !== String(generation)) return;
      if (img.isConnected) {
        paint();
        return;
      }
      requestAnimationFrame(() => {
        if (img.dataset.displayGen !== String(generation) || !img.isConnected) return;
        paint();
      });
    });
  };

  const apply = (urls) => {
    const url = kind === "thumb" ? urls.thumbUrl : urls.previewUrl;
    if (!url) return;
    paintWhenInserted(() => {
      img.src = url;
    });
  };

  const ready = resolvedDisplayImages.get(file);
  if (ready) {
    apply(ready);
    return;
  }
  ensureDisplayImages(file).then(apply).catch((err) => {
    console.error(err);
    paintWhenInserted(() => {
      const fallback = URL.createObjectURL(file);
      const revoke = () => URL.revokeObjectURL(fallback);
      img.onload = revoke;
      img.onerror = revoke;
      img.src = fallback;
    });
  });
}

function addSpread(initial = {}) {
  const fragment = spreadTemplate.content.cloneNode(true);
  const card = fragment.querySelector(".spread-card");
  const storyText = fragment.querySelector(".story-text");
  const salientFeatures = fragment.querySelector(".salient-features");
  const oddText = fragment.querySelector(".odd-text");
  const imagePromptEl = fragment.querySelector(".image-prompt");
  const imageInput = fragment.querySelector(".odd-images");
  const selectedImagesText = fragment.querySelector(".selected-images");
  const imagePreviewList = fragment.querySelector(".image-preview-list");
  const removeButton = fragment.querySelector(".remove-spread");

  card.currentFiles = [];

  storyText.value = initial.storyText || "";
  salientFeatures.value = initial.salientFeatures || "";
  oddText.value = initial.oddText || "";
  if (imagePromptEl) imagePromptEl.value = initial.imagePrompt || "";

  const renderImageList = () => {
    imagePreviewList.innerHTML = "";
    card.currentFiles.forEach((file, index) => {
      const item = document.createElement("div");
      item.className = "image-preview-item";

      const img = document.createElement("img");
      img.alt = file.name || "";
      assignDisplayImage(img, file, "thumb");

      const controls = document.createElement("div");
      controls.className = "image-preview-controls";

      const leftBtn = document.createElement("button");
      leftBtn.type = "button";
      leftBtn.textContent = "◀";
      leftBtn.disabled = index === 0;
      leftBtn.onclick = () => {
        if (index > 0) {
          [card.currentFiles[index - 1], card.currentFiles[index]] = [card.currentFiles[index], card.currentFiles[index - 1]];
          renderImageList();
          scheduleLivePreview(true);
        }
      };

      const rightBtn = document.createElement("button");
      rightBtn.type = "button";
      rightBtn.textContent = "▶";
      rightBtn.disabled = index === card.currentFiles.length - 1;
      rightBtn.onclick = () => {
        if (index < card.currentFiles.length - 1) {
          [card.currentFiles[index + 1], card.currentFiles[index]] = [card.currentFiles[index], card.currentFiles[index + 1]];
          renderImageList();
          scheduleLivePreview(true);
        }
      };

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.textContent = "✖";
      removeBtn.className = "danger";
      removeBtn.onclick = () => {
        const [removed] = card.currentFiles.splice(index, 1);
        if (removed) releaseDisplayImage(removed);
        renderImageList();
        updateSelectedImagesText();
        scheduleLivePreview(true);
      };

      controls.appendChild(leftBtn);
      controls.appendChild(removeBtn);
      controls.appendChild(rightBtn);

      item.appendChild(img);
      item.appendChild(controls);
      imagePreviewList.appendChild(item);
    });
  };

  const updateSelectedImagesText = () => {
    selectedImagesText.textContent = card.currentFiles.length
      ? t("javascriptStrings.spreadsClipboard.imagesSelected", { n: card.currentFiles.length })
      : t("javascriptStrings.spreadsClipboard.noImagesSelected");
  };

  imageInput.addEventListener("change", async () => {
    const newFiles = Array.from(imageInput.files || []);
    const showHeicWait = newFiles.some(isHeicLikeFile);
    if (showHeicWait) {
      setStatus(t("javascriptStrings.spreadsClipboard.convertingHeic"), false);
    }

    let added = 0;
    let hadError = false;

    for (const file of newFiles) {
      if (card.currentFiles.length >= 4) {
        setStatus(t("javascriptStrings.spreadsClipboard.maxImagesAllowed"), true);
        hadError = true;
        break;
      }
      try {
        const readyFile = await ensureBrowserCompatibleImageFile(file);
        card.currentFiles.push(readyFile);
        added += 1;
      } catch (err) {
        console.error(err);
        hadError = true;
        setStatus(
          `${t("javascriptStrings.spreadsClipboard.couldNotAdd")} ${file.name}: ${err.message || t("javascriptStrings.errors.unknownFallback")}`,
          true
        );
      }
    }

    imageInput.value = "";

    if (showHeicWait && !hadError) {
      setStatus("", false);
    }

    if (added > 0) {
      renderImageList();
      updateSelectedImagesText();
      scheduleLivePreview(true);
    }
  });

  updateSelectedImagesText();

  if (initial.imageDataUrls && initial.imageDataUrls.length) {
    initial.imageDataUrls.forEach(({ name, dataUrl }) => {
      if (card.currentFiles.length >= 4) return;
      try {
        card.currentFiles.push(dataUrlToFile(dataUrl, name || "image.png"));
      } catch (e) {
        console.warn("Draft image restore failed", e);
      }
    });
    renderImageList();
    updateSelectedImagesText();
  }

  if (initial.imageFiles && initial.imageFiles.length) {
    for (const file of initial.imageFiles) {
      if (card.currentFiles.length >= 4) break;
      if (file) card.currentFiles.push(file);
    }
    renderImageList();
    updateSelectedImagesText();
  }

  removeButton.addEventListener("click", () => {
    for (const file of card.currentFiles || []) releaseDisplayImage(file);
    card.remove();
    renumberSpreads();
    scheduleLivePreview(true);
  });

  const copyImagePromptBtn = fragment.querySelector(".copy-image-prompt");
  if (copyImagePromptBtn && imagePromptEl) {
    copyImagePromptBtn.addEventListener("click", () => {
      const text = imagePromptEl.value.trim();
      if (!text) {
        setStatus(t("javascriptStrings.spreadsClipboard.noPromptToCopy"), true);
        return;
      }
      const toCopy = `${t("javascriptStrings.spreadsClipboard.generateImagePrefix")} ${text}`;
      copyToClipboardFallback(
        toCopy,
        t("javascriptStrings.spreadsClipboard.promptCopied"),
        t("javascriptStrings.spreadsClipboard.promptCopyFailed")
      );
    });
  }

  const prepareImageBtn = fragment.querySelector(".prepare-image-btn");
  if (prepareImageBtn) {
    prepareImageBtn.addEventListener("click", () => openDrawer("images"));
  }

  spreadsContainer.appendChild(fragment);
  applyDomTranslations(card);
  wireSpreadColors(card, initial);
  renumberSpreads();
  scheduleLivePreview(true);
}

function renumberSpreads() {
  Array.from(spreadsContainer.querySelectorAll(".spread-card")).forEach((card, idx) => {
    const num = card.querySelector(".spread-number");
    num.textContent = String(idx + 1);
  });
}

function parseAiFormattedText(raw) {
  const titleMatch = raw.match(/^\s*TITLE:\s*(.+)\s*$/im);
  const title = titleMatch ? titleMatch[1].trim() : "";

  const eccMatch = raw.match(/^\s*ECC_AREA:\s*(.+)\s*$/im);
  const eccArea = eccMatch ? eccMatch[1].trim() : "";

  const activityMatch = raw.match(/^\s*ACTIVITY_PROMPT:\s*(.+)\s*$/im);
  const activityPrompt = activityMatch ? activityMatch[1].trim() : "";

  const chunks = raw.split(/^\s*SPREAD:\s*$/gim).map((c) => c.trim()).filter(Boolean);
  const spreads = [];

  for (const chunk of chunks) {
    const storyMatch = chunk.match(/^\s*STORY:\s*([\s\S]*?)(?=^\s*SALIENT_FEATURES:|^\s*ODD_TEXT:|^\s*IMAGE_PROMPT:|\s*$)/im);
    const salientMatch = chunk.match(/^\s*SALIENT_FEATURES:\s*([\s\S]*?)(?=^\s*ODD_TEXT:|^\s*IMAGE_PROMPT:|\s*$)/im);
    const oddMatch = chunk.match(/^\s*ODD_TEXT:\s*(.+)\s*$/im);
    const imagePromptMatch = chunk.match(/^\s*IMAGE_PROMPT:\s*([\s\S]*?)(?=^\s*SPREAD:|\s*$)/im);
    const storyText = storyMatch ? storyMatch[1].trim() : "";
    const salientFeatures = salientMatch ? salientMatch[1].trim() : "";
    const oddText = oddMatch ? oddMatch[1].trim() : "";
    const imagePrompt = imagePromptMatch ? imagePromptMatch[1].trim() : "";
    if (storyText || oddText || salientFeatures || imagePrompt) {
      spreads.push({ storyText, salientFeatures, oddText, imagePrompt });
    }
  }

  return { title, eccArea, activityPrompt, spreads, theme: parseAiTheme(raw) };
}

function aiTaggedLine(raw, tag) {
  const match = raw.match(new RegExp(`^\\s*${tag}:\\s*(.+)\\s*$`, "im"));
  return match ? match[1].trim() : "";
}

function parseAiTheme(raw) {
  const nameLine = aiTaggedLine(raw, "THEME_NAME").split("\n")[0].trim();
  const name = !nameLine || nameLine.startsWith("[") ? "" : nameLine.slice(0, 80);
  const pictureBg = parseAiColorToken(aiTaggedLine(raw, "PICTURE_BG"));
  const pictureText = parseAiColorToken(aiTaggedLine(raw, "PICTURE_TEXT"));
  const pictureBorder = parseAiColorToken(aiTaggedLine(raw, "PICTURE_BORDER"));
  const storyText = parseAiColorToken(aiTaggedLine(raw, "STORY_TEXT"));
  if (!pictureBg && !pictureText && !pictureBorder && !storyText) return null;
  return { name, pictureBg, pictureText, pictureBorder, storyText };
}

function renderAppliedAiTheme(theme) {
  lastAppliedAiTheme = theme;
  const box = document.getElementById("aiAppliedTheme");
  const nameEl = document.getElementById("aiAppliedThemeName");
  const list = document.getElementById("aiAppliedThemeSwatches");
  if (!box || !nameEl || !list) return;
  if (!theme) {
    box.hidden = true;
    nameEl.textContent = "";
    list.replaceChildren();
    return;
  }
  box.hidden = false;
  nameEl.textContent = theme.name
    ? t("storyInput.themeApplied", { name: theme.name })
    : t("storyInput.themeAppliedUntitled");
  const items = [
    ["pictureBg", "storyInput.swatchPictureBg"],
    ["pictureText", "storyInput.swatchPictureText"],
    ["pictureBorder", "storyInput.swatchPictureBorder"],
    ["storyText", "storyInput.swatchStoryText"]
  ];
  list.replaceChildren();
  items.forEach(([key, labelKey]) => {
    const color = theme[key];
    if (!color) return;
    const li = document.createElement("li");
    const swatch = document.createElement("span");
    swatch.className = "ai-swatch";
    swatch.style.background = color;
    swatch.setAttribute("aria-hidden", "true");
    const label = document.createElement("span");
    label.textContent = `${t(labelKey)} ${hexToColorName(color)}`;
    li.append(swatch, label);
    list.appendChild(li);
  });
}

function applyParsedAiTheme(theme) {
  if (!theme) {
    renderAppliedAiTheme(null);
    return "missing";
  }
  const applied = { name: theme.name || "" };
  let any = false;
  if (
    theme.pictureBg &&
    theme.pictureText &&
    contrastRatio(theme.pictureBg, theme.pictureText) >= AI_TEXT_CONTRAST_MIN
  ) {
    applyPresetAndColor("oddBgColorPreset", "oddBgColor", theme.pictureBg);
    applyPresetAndColor("oddTextColorPreset", "oddTextColor", theme.pictureText);
    applied.pictureBg = normalizeHex(theme.pictureBg, "#000000");
    applied.pictureText = normalizeHex(theme.pictureText, "#FFFFFF");
    const borderSource =
      theme.pictureBorder && contrastRatio(theme.pictureBg, theme.pictureBorder) >= AI_BORDER_CONTRAST_MIN
        ? theme.pictureBorder
        : theme.pictureText;
    applyPresetAndColor("oddBorderColorPreset", "oddBorderColor", borderSource);
    applied.pictureBorder = normalizeHex(borderSource, applied.pictureText);
    any = true;
  }
  if (theme.storyText && contrastRatio(theme.storyText, STORY_PAGE_BG) >= AI_TEXT_CONTRAST_MIN) {
    applyPresetAndColor("storyTextColorPreset", "storyTextColor", theme.storyText);
    applied.storyText = normalizeHex(theme.storyText, "#111111");
    any = true;
  }
  if (!any) {
    renderAppliedAiTheme(null);
    return "weak";
  }
  syncFollowingSpreadColorsFromBook();
  spreadsContainer?.querySelectorAll(".spread-card").forEach((card) => updateSpreadColorSummary(card));
  renderAppliedAiTheme(applied);
  return "applied";
}

function aiParseStatusMessage(result, n, name) {
  switch (result) {
    case "applied":
      return t("javascriptStrings.exportStatus.parsedSpreadsTheme", {
        n,
        name: name ? t("javascriptStrings.exportStatus.themeNameBit", { name }) : ""
      });
    case "weak":
      return t("javascriptStrings.exportStatus.parsedSpreadsThemeWeak", { n });
    case "missing":
      return t("javascriptStrings.exportStatus.parsedSpreadsThemeMissing", { n });
    case "skipped":
      return t("javascriptStrings.exportStatus.parsedSpreads", { n });
    default:
      return t("javascriptStrings.exportStatus.parsedSpreads", { n });
  }
}

function collectSpreadsFromForm() {
  const cards = Array.from(spreadsContainer.querySelectorAll(".spread-card"));
  return cards.map((card, index) => {
    const storyText = card.querySelector(".story-text").value.trim();
    const salientFeatures = card.querySelector(".salient-features").value.trim();
    const oddText = card.querySelector(".odd-text").value.trim();
    const imagePromptEl = card.querySelector(".image-prompt");
    const imagePrompt = imagePromptEl ? imagePromptEl.value.trim() : "";
    const imageFiles = card.currentFiles || [];
    const colors = resolveSpreadColors(card);
    return {
      index,
      storyText,
      salientFeatures,
      oddText,
      imagePrompt,
      imageFiles,
      useBookColors: colors.useBookColors,
      oddTextColor: colors.oddTextColor,
      oddBorderColor: colors.oddBorderColor,
      oddBgColor: colors.oddBgColor,
      storyTextColor: colors.storyTextColor
    };
  });
}

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
    reader.readAsDataURL(file);
  });
}

const DRAFTS_STORAGE_KEY = "cviBookDraftsV1";
const MAX_DRAFTS = 25;
let suppressAutosave = false;

function loadDraftsFromStorage() {
  try {
    const raw = localStorage.getItem(DRAFTS_STORAGE_KEY);
    if (!raw) return [];
    const arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch {
    return [];
  }
}

function saveDraftsToStorage(drafts) {
  localStorage.setItem(DRAFTS_STORAGE_KEY, JSON.stringify(drafts));
}

function newDraftId() {
  if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
  return `draft-${Date.now()}-${Math.floor(Math.random() * 1e9)}`;
}

function dataUrlToFile(dataUrl, filename) {
  const parts = dataUrl.split(",");
  const header = parts[0];
  const mimeMatch = header.match(/data:(.*?);base64/);
  const mime = mimeMatch ? mimeMatch[1] : "image/png";
  const raw = atob(parts[1]);
  const arr = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i += 1) arr[i] = raw.charCodeAt(i);
  return new File([arr], filename || "image.png", { type: mime });
}

async function collectBookState() {
  const spreads = [];
  const cards = Array.from(spreadsContainer.querySelectorAll(".spread-card"));
  for (const card of cards) {
    const imageDataUrls = [];
    for (const file of card.currentFiles || []) {
      const dataUrl = await readFileAsDataUrl(file);
      imageDataUrls.push({ name: file.name, dataUrl });
    }
    const picked = readSpreadColorInputs(card);
    spreads.push({
      storyText: card.querySelector(".story-text")?.value ?? "",
      salientFeatures: card.querySelector(".salient-features")?.value ?? "",
      oddText: card.querySelector(".odd-text")?.value ?? "",
      imagePrompt: card.querySelector(".image-prompt")?.value ?? "",
      useBookColors: card.querySelector(".use-book-colors")?.checked !== false,
      oddTextColor: picked.oddTextColor,
      oddBorderColor: picked.oddBorderColor,
      oddBgColor: picked.oddBgColor,
      storyTextColor: picked.storyTextColor,
      imageDataUrls
    });
  }

  return {
    v: 1,
    bookTitle: bookTitleInput?.value ?? "",
    eccArea: eccAreaInput?.value ?? "",
    activityPrompt: activityPromptInput?.value ?? "",
    studentCviTips: studentCviTipsInput?.value ?? "",
    aiInput: aiInput?.value ?? "",
    aiIdea: aiIdeaInput?.value ?? "",
    aiAudience: aiAudienceInput?.value ?? "",
    aiPageCount: normalizeAiPageCount(aiPageCountInput?.value || 8),
    aiColorTheme: aiThemeMode(),
    aiColorNotes: aiColorNotesInput?.value ?? "",
    aiNotes: aiNotesInput?.value ?? "",
    oddTextPosition: oddTextPositionInput?.value ?? "top",
    visualComplexity: visualComplexityInput?.value ?? "normal",
    includeTeachingActivities: includeTeachingActivitiesInput?.checked ?? false,
    oddTextColor: oddTextColorInput?.value ?? "#FFFF00",
    oddBorderColor: oddBorderColorInput?.value ?? "#FF0000",
    oddBgColor: oddBgColorInput?.value ?? "#000000",
    storyTextColor: storyTextColorInput?.value ?? "#111111",
    oddTextSize: oddTextSizeInput?.value ?? "75",
    oddBorderSize: oddBorderSizeInput?.value ?? "3",
    spreads
  };
}

function applyPresetAndColor(presetId, colorInputId, hex) {
  const preset = document.getElementById(presetId);
  const input = document.getElementById(colorInputId);
  if (!input) return;
  const h = (hex || "").startsWith("#") ? hex : `#${hex}`;
  input.value = h;
  if (preset) {
    const match = Array.from(preset.options).find((o) => o.value.toUpperCase() === h.toUpperCase());
    preset.value = match ? match.value : "custom";
  }
  syncColorDisplay(colorInputId);
}

async function applyBookState(state) {
  if (!state || state.v !== 1) return;

  suppressAutosave = true;
  try {
    if (bookTitleInput) bookTitleInput.value = state.bookTitle ?? "";
    if (eccAreaInput) eccAreaInput.value = state.eccArea ?? "";
    if (activityPromptInput) activityPromptInput.value = state.activityPrompt ?? "";
    if (studentCviTipsInput) studentCviTipsInput.value = state.studentCviTips ?? "";
    if (aiInput) aiInput.value = state.aiInput ?? "";
    if (aiIdeaInput) aiIdeaInput.value = state.aiIdea ?? "";
    if (aiAudienceInput) aiAudienceInput.value = state.aiAudience ?? "";
    if (aiPageCountInput && state.aiPageCount) aiPageCountInput.value = String(state.aiPageCount);
    const themeChoice = state.aiColorTheme === "ai" || state.aiColorTheme === "mine" ? state.aiColorTheme : "mine";
    const themeRadio = document.querySelector(`input[name="aiColorTheme"][value="${themeChoice}"]`);
    if (themeRadio) themeRadio.checked = true;
    if (aiColorNotesInput) aiColorNotesInput.value = state.aiColorNotes ?? "";
    if (aiNotesInput) aiNotesInput.value = state.aiNotes ?? "";
    updateAiPageCountSummary({ snap: true });
    syncAiThemeChoice();

    if (oddTextPositionInput) oddTextPositionInput.value = state.oddTextPosition ?? "top";
    if (visualComplexityInput) visualComplexityInput.value = state.visualComplexity ?? "normal";
    if (includeTeachingActivitiesInput) includeTeachingActivitiesInput.checked = !!state.includeTeachingActivities;

    applyPresetAndColor("oddTextColorPreset", "oddTextColor", state.oddTextColor ?? "#FFFF00");
    applyPresetAndColor("oddBorderColorPreset", "oddBorderColor", state.oddBorderColor ?? "#FF0000");
    applyPresetAndColor("oddBgColorPreset", "oddBgColor", state.oddBgColor ?? "#000000");
    applyPresetAndColor("storyTextColorPreset", "storyTextColor", state.storyTextColor ?? "#111111");

    if (oddTextSizeInput) oddTextSizeInput.value = state.oddTextSize ?? "75";
    if (oddBorderSizeInput) oddBorderSizeInput.value = state.oddBorderSize ?? "3";

    releaseAllSpreadImages();
    spreadsContainer.innerHTML = "";
    const spreadRows = state.spreads && state.spreads.length ? state.spreads : [{}];
    spreadRows.forEach((s) => {
      addSpread({
        storyText: s.storyText,
        salientFeatures: s.salientFeatures,
        oddText: s.oddText,
        imagePrompt: s.imagePrompt,
        imageDataUrls: s.imageDataUrls || [],
        useBookColors: s.useBookColors,
        oddTextColor: s.oddTextColor,
        oddBorderColor: s.oddBorderColor,
        oddBgColor: s.oddBgColor,
        storyTextColor: s.storyTextColor
      });
    });
    renderPreview();
    setDraftStatus(t("draftsModal.status.bookLoaded"), false);
    hideDraftsModal();
    enterWorkspace();
  } finally {
    setTimeout(() => {
      suppressAutosave = false;
    }, 400);
  }
}

async function performAutosaveDraft() {
  if (suppressAutosave) return;

  const title = (bookTitleInput?.value || "").trim();
  if (!title) return;

  let state;
  try {
    state = await collectBookState();
  } catch (e) {
    console.error(e);
    return;
  }

  const drafts = loadDraftsFromStorage();
  const iso = new Date().toISOString();
  const label = `${t("javascriptStrings.drafts.autoSavePrefix")} ${new Date().toLocaleString(getLocale())}`;

  const newEntry = {
    id: newDraftId(),
    savedAt: iso,
    name: label,
    auto: true,
    state
  };

  const titleLower = title.toLowerCase();
  const existingIdx = drafts.findIndex(
    (d) => d.auto && (d.state?.bookTitle || "").trim().toLowerCase() === titleLower
  );

  if (existingIdx >= 0) {
    newEntry.id = drafts[existingIdx].id;
    drafts[existingIdx] = newEntry;
  } else {
    drafts.unshift(newEntry);
  }
  while (drafts.length > MAX_DRAFTS) drafts.pop();

  try {
    saveDraftsToStorage(drafts);
    renderDraftsList();
    renderStartDrafts();
    setDraftStatus(`${t("draftsModal.status.autosaved")} ${new Date().toLocaleTimeString(getLocale())}`, false);
  } catch (e) {
    if (e && (e.name === "QuotaExceededError" || e.code === 22)) {
      setDraftStatus(t("draftsModal.status.autosaveFailedFull"), true);
    } else {
      setDraftStatus(`${t("draftsModal.status.autosaveFailedUnknown")} ${e.message || t("javascriptStrings.errors.unknownFallback")}`, true);
    }
  }
}

function setDraftStatus(msg, isError) {
  if (!draftStatusMessage) return;
  draftStatusMessage.textContent = msg;
  draftStatusMessage.style.color = isError ? "#ff9e9e" : "#b9c2ce";
}

function renderDraftsList() {
  if (!draftsListEl) return;
  const drafts = loadDraftsFromStorage();
  draftsListEl.innerHTML = "";
  if (!drafts.length) {
    draftsListEl.innerHTML = `<p class="hint">${t("draftsModal.emptyState")}</p>`;
    renderStartDrafts();
    return;
  }
  drafts.forEach((d, index) => {
    const row = document.createElement("div");
    row.className = "draft-row";
    const info = document.createElement("div");
    info.className = "draft-row-info";
    const title = d.name || t("javascriptStrings.drafts.draftFallbackTitle", { n: index + 1 });
    const short = d.state?.bookTitle ? ` — ${d.state.bookTitle}` : "";
    info.textContent = `${title}${short}`;
    info.title = d.savedAt || "";

    const actions = document.createElement("div");
    actions.className = "draft-row-actions";

    const loadBtn = document.createElement("button");
    loadBtn.type = "button";
    loadBtn.textContent = t("javascriptStrings.drafts.loadBtn");
    loadBtn.addEventListener("click", () => loadDraftById(d.id));

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.textContent = t("javascriptStrings.drafts.deleteBtn");
    delBtn.className = "danger";
    delBtn.addEventListener("click", () => deleteDraftById(d.id));

    actions.appendChild(loadBtn);
    actions.appendChild(delBtn);
    row.appendChild(info);
    row.appendChild(actions);
    draftsListEl.appendChild(row);
  });
  renderStartDrafts();
}

function loadDraftById(id, options = {}) {
  const drafts = loadDraftsFromStorage();
  const d = drafts.find((x) => x.id === id);
  if (!d || !d.state) return;
  const shouldConfirm = options.confirm !== false;
  if (shouldConfirm && !window.confirm(t("javascriptStrings.drafts.replaceConfirm"))) return;
  applyBookState(d.state);
}

function deleteDraftById(id) {
  const next = loadDraftsFromStorage().filter((x) => x.id !== id);
  saveDraftsToStorage(next);
  renderDraftsList();
  setDraftStatus(t("draftsModal.status.draftDeleted"), false);
}

async function saveSnapshotManual() {
  let state;
  try {
    state = await collectBookState();
  } catch (e) {
    setDraftStatus(`${t("draftsModal.status.couldNotSave")} ${e.message}`, true);
    return;
  }
  const name = window.prompt(
    t("javascriptStrings.drafts.snapshotNamePrompt"),
    (state.bookTitle || "").trim() || t("javascriptStrings.drafts.defaultSnapshotName")
  );
  if (name === null) return;

  const drafts = loadDraftsFromStorage();
  drafts.unshift({
    id: newDraftId(),
    savedAt: new Date().toISOString(),
    name: name.trim() || `${t("javascriptStrings.drafts.fallbackSnapshotName")} ${new Date().toLocaleString(getLocale())}`,
    auto: false,
    state
  });
  while (drafts.length > MAX_DRAFTS) drafts.pop();
  try {
    saveDraftsToStorage(drafts);
    renderDraftsList();
    setDraftStatus(t("draftsModal.status.snapshotSaved"), false);
  } catch (e) {
    if (e && (e.name === "QuotaExceededError" || e.code === 22)) {
      setDraftStatus(t("draftsModal.status.saveFailedFull"), true);
    } else {
      setDraftStatus(`${t("draftsModal.status.saveFailedUnknown")} ${e.message || t("javascriptStrings.errors.unknownFallback")}`, true);
    }
  }
}

function showExportProgress(message) {
  if (exportProgressMessage) exportProgressMessage.textContent = message;
  if (exportProgressOverlay) exportProgressOverlay.hidden = false;
}

function hideExportProgress() {
  if (exportProgressOverlay) exportProgressOverlay.hidden = true;
}

/** Maps border-size control (0–12) to preview text-shadow radius (px) for CVI salience. */
function oddBorderToCssPx(borderSize) {
  const n = Math.max(0, Number(borderSize) || 0);
  if (!n) return 0;
  return Math.max(1, Math.round(n * 1.4));
}

/** Maps border-size control to PowerPoint outline pt (matches preview intent). */
function oddBorderToOutlinePt(borderSize) {
  const n = Math.max(0, Number(borderSize) || 0);
  if (!n) return 0;
  return Math.max(2, Math.round(n * 1.25));
}

function getTextOutlineCss(borderSize, borderColor) {
  const size = oddBorderToCssPx(borderSize);
  if (!size) return "none";
  const shadows = [];
  for (let x = -size; x <= size; x += 1) {
    for (let y = -size; y <= size; y += 1) {
      if (x === 0 && y === 0) continue;
      shadows.push(`${x}px ${y}px 0 ${borderColor}`);
    }
  }
  return shadows.join(", ");
}

function distributeImagesInRect(count, area, options = {}) {
  const imagePadding = 0.18;
  const paddedArea = {
    x: area.x + imagePadding,
    y: area.y + imagePadding,
    w: Math.max(0, area.w - imagePadding * 2),
    h: Math.max(0, area.h - imagePadding * 2)
  };
  const gap = options.highSupport
    ? Math.min(paddedArea.w, paddedArea.h) * 0.20
    : 0.12;
  const rects = [];

  if (count <= 0) return rects;
  if (count === 1) return [{ ...paddedArea }];

  if (count === 2) {
    const w = (paddedArea.w - gap) / 2;
    rects.push({ x: paddedArea.x, y: paddedArea.y, w, h: paddedArea.h });
    rects.push({ x: paddedArea.x + w + gap, y: paddedArea.y, w, h: paddedArea.h });
    return rects;
  }

  if (count === 3) {
    const topH = paddedArea.h * 0.54;
    const bottomH = paddedArea.h - topH - gap;
    rects.push({ x: paddedArea.x, y: paddedArea.y, w: paddedArea.w, h: topH });
    const bottomW = (paddedArea.w - gap) / 2;
    rects.push({ x: paddedArea.x, y: paddedArea.y + topH + gap, w: bottomW, h: bottomH });
    rects.push({ x: paddedArea.x + bottomW + gap, y: paddedArea.y + topH + gap, w: bottomW, h: bottomH });
    return rects;
  }

  const w = (paddedArea.w - gap) / 2;
  const h = (paddedArea.h - gap) / 2;
  rects.push({ x: paddedArea.x, y: paddedArea.y, w, h });
  rects.push({ x: paddedArea.x + w + gap, y: paddedArea.y, w, h });
  rects.push({ x: paddedArea.x, y: paddedArea.y + h + gap, w, h });
  rects.push({ x: paddedArea.x + w + gap, y: paddedArea.y + h + gap, w, h });
  return rects;
}

function getOddRegions(position) {
  const slide = { w: 11, h: 8.5 };
  const margin = 0.55;
  const gap = 0.22;
  const textRatio = 0.3;
  const textMin = 2.0;

  if (position === "left" || position === "right") {
    const textW = Math.max(textMin, (slide.w - margin * 2) * textRatio);
    if (position === "left") {
      return {
        textRect: { x: margin, y: margin, w: textW, h: slide.h - margin * 2 },
        imageRect: {
          x: margin + textW + gap,
          y: margin,
          w: slide.w - margin * 2 - textW - gap,
          h: slide.h - margin * 2
        }
      };
    }
    return {
      textRect: { x: slide.w - margin - textW, y: margin, w: textW, h: slide.h - margin * 2 },
      imageRect: {
        x: margin,
        y: margin,
        w: slide.w - margin * 2 - textW - gap,
        h: slide.h - margin * 2
      }
    };
  }

  const textH = Math.max(textMin, (slide.h - margin * 2) * textRatio);
  if (position === "top") {
    return {
      textRect: { x: margin, y: margin, w: slide.w - margin * 2, h: textH },
      imageRect: {
        x: margin,
        y: margin + textH + gap,
        w: slide.w - margin * 2,
        h: slide.h - margin * 2 - textH - gap
      }
    };
  }

  return {
    textRect: { x: margin, y: slide.h - margin - textH, w: slide.w - margin * 2, h: textH },
    imageRect: {
      x: margin,
      y: margin,
      w: slide.w - margin * 2,
      h: slide.h - margin * 2 - textH - gap
    }
  };
}

function toPercentRect(rect) {
  const slide = { w: 11, h: 8.5 };
  return {
    left: `${(rect.x / slide.w) * 100}%`,
    top: `${(rect.y / slide.h) * 100}%`,
    width: `${(rect.w / slide.w) * 100}%`,
    height: `${(rect.h / slide.h) * 100}%`
  };
}

const EVEN_PAGE_MIN_FONT_PX = 12;
const EVEN_PAGE_INITIAL_FONT_PX = 34;
const ODD_TEXT_MIN_FONT_PX = 16;

/**
 * Reduces odd-page keyword font size until it fits its band (matches PPTX fit: "shrink" behavior).
 * @param {HTMLElement} oddTextZone - The .preview-odd-text element
 */
function shrinkOddPageTextToFit(oddTextZone) {
  if (!oddTextZone || !oddTextZone.parentElement) return;
  let fontSize = Math.max(ODD_TEXT_MIN_FONT_PX, parseFloat(oddTextZone.style.fontSize) || 72);
  oddTextZone.style.fontSize = `${fontSize}px`;
  while (fontSize > ODD_TEXT_MIN_FONT_PX) {
    if (oddTextZone.scrollHeight <= oddTextZone.clientHeight) break;
    fontSize -= 2;
    oddTextZone.style.fontSize = `${fontSize}px`;
  }
}

/**
 * Reduces even-page story font size until content fits within the page (no overflow).
 * @param {HTMLElement} storyWrapper - The .preview-story container for the even page
 */
function shrinkEvenPageStoryToFit(storyWrapper) {
  if (!storyWrapper || !storyWrapper.parentElement) return;
  const salient = storyWrapper.querySelector(".preview-salient-features");
  let fontSize = EVEN_PAGE_INITIAL_FONT_PX;
  storyWrapper.style.fontSize = `${fontSize}px`;
  if (salient) salient.style.fontSize = `${fontSize}px`;

  while (fontSize > EVEN_PAGE_MIN_FONT_PX) {
    if (storyWrapper.scrollHeight <= storyWrapper.clientHeight) break;
    fontSize -= 2;
    storyWrapper.style.fontSize = `${fontSize}px`;
    if (salient) salient.style.fontSize = `${fontSize}px`;
  }
}

function renderPreview() {
  syncFollowingSpreadColorsFromBook();
  if (spreadsContainer) {
    spreadsContainer.querySelectorAll(".spread-card").forEach((card) => updateSpreadColorSummary(card));
  }

  previewContainer.innerHTML = "";

  const spreads = collectSpreadsFromForm();
  if (!spreads.length) {
    return;
  }

  const title = (bookTitleInput.value || t("javascriptStrings.previewLabels.defaultTitle")).trim();
  const oddTextPosition = oddTextPositionInput.value;
  const oddTextSize = Math.max(18, Number(oddTextSizeInput.value) || 72);
  const oddTextColor = oddTextColorInput.value;
  const oddBorderColor = oddBorderColorInput.value;
  const oddBgColor = oddBgColorInput.value;
  const oddBorderSize = Math.max(0, Number(oddBorderSizeInput.value) || 0);
  const outline = getTextOutlineCss(oddBorderSize, oddBorderColor);

  const titlePage = document.createElement("div");
  titlePage.className = "preview-page odd";
  titlePage.style.background = oddBgColor;
  const titleStory = document.createElement("div");
  titleStory.className = "preview-story";
  titleStory.style.transform = "none";
  titleStory.style.color = oddTextColor;
  titleStory.style.textShadow = outline;
  titleStory.style.fontSize = "52px";
  titleStory.textContent = title;
  titlePage.appendChild(titleStory);
  previewContainer.appendChild(titlePage);

  spreads.forEach((spread, spreadIndex) => {
    const spreadOutline = getTextOutlineCss(oddBorderSize, spread.oddBorderColor);
    const evenPage = document.createElement("div");
    evenPage.className = "preview-page";
    evenPage.style.background = "#FFFFFF";
    const storyWrapper = document.createElement("div");
    storyWrapper.className = "preview-story";
    storyWrapper.style.flexDirection = "column";
    storyWrapper.style.gap = "0.5em";
    storyWrapper.style.fontSize = "34px";
    const storyText = document.createElement("span");
    storyText.style.color = spread.storyTextColor;
    storyText.textContent = spread.storyText || "";
    storyWrapper.appendChild(storyText);
    if (spread.salientFeatures) {
      const salient = document.createElement("div");
      salient.className = "preview-salient-features";
      salient.style.color = "#CC0000";
      salient.style.fontSize = "34px";
      salient.textContent = spread.salientFeatures;
      storyWrapper.appendChild(salient);
    }
    evenPage.appendChild(storyWrapper);
    previewContainer.appendChild(evenPage);

    requestAnimationFrame(() => shrinkEvenPageStoryToFit(storyWrapper));

    const evenLabel = document.createElement("p");
    evenLabel.className = "preview-label";
    evenLabel.textContent = t("javascriptStrings.previewLabels.evenPage", { n: spreadIndex + 1 });
    previewContainer.appendChild(evenLabel);

    const oddPage = document.createElement("div");
    oddPage.className = "preview-page odd";
    oddPage.style.background = spread.oddBgColor;

    const regions = getOddRegions(oddTextPosition);
    const textRect = toPercentRect(regions.textRect);
    const imageRect = toPercentRect(regions.imageRect);

    const oddTextZone = document.createElement("div");
    oddTextZone.className = "preview-zone preview-odd-text";
    oddTextZone.style.left = textRect.left;
    oddTextZone.style.top = textRect.top;
    oddTextZone.style.width = textRect.width;
    oddTextZone.style.height = textRect.height;
    oddTextZone.style.fontSize = `${oddTextSize}px`;
    oddTextZone.style.color = spread.oddTextColor;
    oddTextZone.style.textShadow = spreadOutline;
    oddTextZone.textContent = spread.oddText || "";

    const oddImagesZone = document.createElement("div");
    oddImagesZone.className = "preview-zone preview-odd-images";
    oddImagesZone.style.left = imageRect.left;
    oddImagesZone.style.top = imageRect.top;
    oddImagesZone.style.width = imageRect.width;
    oddImagesZone.style.height = imageRect.height;

    const imageFiles = spread.imageFiles.slice(0, 4);
    oddImagesZone.classList.add(`count-${Math.max(1, imageFiles.length)}`);
    if (visualComplexityInput.value === "highSupport") {
      oddImagesZone.classList.add("high-support");
    }
    imageFiles.forEach((file) => {
      const wrap = document.createElement("div");
      wrap.className = "preview-img-wrap";
      const img = document.createElement("img");
      img.alt = file.name;
      assignDisplayImage(img, file, "preview");
      wrap.appendChild(img);
      oddImagesZone.appendChild(wrap);
    });

    oddPage.appendChild(oddTextZone);
    oddPage.appendChild(oddImagesZone);
    previewContainer.appendChild(oddPage);

    requestAnimationFrame(() => shrinkOddPageTextToFit(oddTextZone));

    const oddLabel = document.createElement("p");
    oddLabel.className = "preview-label";
    oddLabel.textContent = t("javascriptStrings.previewLabels.oddPage", { n: spreadIndex + 1 });
    previewContainer.appendChild(oddLabel);
  });
}

/**
 * Appends a final slide with standard CVI teaching activity extensions.
 * @param {PptxGenJS} pptx - The PptxGenJS instance
 * @param {Object} options - Styling options
 * @param {string} options.oddBgColor - Background color (hex without #)
 * @param {string} options.oddTextColor - Text color (hex without #)
 * @param {string} options.oddBorderColor - Text outline color (hex without #)
 * @param {number} options.oddBorderSize - Border size control (0–12; mapped to outline pt in export)
 * @param {string} [options.activityPrompt] - Optional story-specific activity from AI
 */
function addFinalActivitySlide(pptx, options) {
  const { oddBgColor, oddTextColor, oddBorderColor, oddBorderSize, activityPrompt } = options;
  const TITLE_FONT_SIZE = 44;
  const HEADING_FONT_SIZE = 28;
  const BODY_FONT_SIZE = 22;

  const slide = pptx.addSlide();
  slide.background = { color: oddBgColor };

  slide.addText(t("javascriptStrings.powerpointMetadata.activityExtensions"), {
    x: 0.5,
    y: 0.5,
    w: 10,
    h: 1,
    align: "center",
    valign: "mid",
    bold: true,
    fontSize: TITLE_FONT_SIZE,
    color: oddTextColor,
    outline: { color: oddBorderColor, size: oddBorderToOutlinePt(oddBorderSize) }
  });

  const activities = [
    {
      title: t("javascriptStrings.powerpointMetadata.gatherDiscussExplore"),
      body: t("javascriptStrings.powerpointMetadata.gatherDiscussBody")
    },
    {
      title: t("javascriptStrings.powerpointMetadata.createFeelyBox"),
      body: t("javascriptStrings.powerpointMetadata.createFeelyBody")
    }
  ];

  if (activityPrompt && activityPrompt.trim()) {
    activities.push({
      title: t("javascriptStrings.powerpointMetadata.storySpecificActivity"),
      body: activityPrompt.trim()
    });
  }

  const startY = 2;
  const availableHeight = 6;
  const gap = 0.25;
  const activityHeight = (availableHeight - gap * (activities.length - 1)) / activities.length;

  activities.forEach((activity, i) => {
    const y = startY + i * (activityHeight + gap);
    slide.addText(activity.title, {
      x: 0.6,
      y,
      w: 9.8,
      h: 0.45,
      bold: true,
      fontSize: HEADING_FONT_SIZE,
      color: oddTextColor,
      outline: { color: oddBorderColor, size: oddBorderToOutlinePt(Math.max(0, oddBorderSize - 1)) }
    });
    slide.addText(activity.body, {
      x: 0.6,
      y: y + 0.5,
      w: 9.8,
      h: Math.max(0.8, activityHeight - 0.5),
      fontSize: BODY_FONT_SIZE,
      color: readablePptColor(oddBgColor, [oddTextColor, oddBorderColor, "FFFF00", "FFFFFF"]),
      valign: "top",
      fit: "shrink"
    });
  });
}

async function exportPptx() {
  if (typeof PptxGenJS === "undefined") {
    setStatus(t("javascriptStrings.exportStatus.pptLibraryError"), true);
    hideExportProgress();
    return;
  }

  const spreads = collectSpreadsFromForm();
  if (!spreads.length) {
    setStatus(t("javascriptStrings.exportStatus.addSpreadFirst"), true);
    hideExportProgress();
    return;
  }

  const position = oddTextPositionInput.value;
  const oddTextColor = safePptColor(oddTextColorInput.value);
  const oddBorderColor = safePptColor(oddBorderColorInput.value);
  const oddBgColor = safePptColor(oddBgColorInput.value);
  const oddTextSize = Number(oddTextSizeInput.value) || 72;
  const oddBorderSize = Number(oddBorderSizeInput.value) || 0;
  const bookTitle = (bookTitleInput.value || t("javascriptStrings.previewLabels.defaultTitle")).trim();

  exportPptxButton.disabled = true;
  showExportProgress(t("javascriptStrings.exportStatus.startingExport"));
  setStatus(t("javascriptStrings.exportStatus.preparingImages"));

  try {
    const spreadsWithData = [];
    const n = spreads.length;
    for (let si = 0; si < spreads.length; si += 1) {
      const spread = spreads[si];
      showExportProgress(
        t("javascriptStrings.exportStatus.encodingImages", { current: si + 1, total: n })
      );
      setStatus(
        t("javascriptStrings.exportStatus.preparingImagesProgress", { current: si + 1, total: n })
      );
      const imageData = [];
      for (const file of spread.imageFiles) {
        const data = await readFileAsDataUrl(file);
        imageData.push(data);
      }
      spreadsWithData.push({ ...spread, imageData });
    }

    showExportProgress(t("javascriptStrings.exportStatus.buildingSlides"));
    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: "LETTER_LAND", width: 11, height: 8.5 });
    pptx.layout = "LETTER_LAND";
    pptx.author = t("javascriptStrings.powerpointMetadata.author");
    pptx.subject = t("javascriptStrings.powerpointMetadata.subject");
    pptx.title = bookTitle;

    setStatus(t("javascriptStrings.exportStatus.buildingPpt"));

    const TITLE_FONT_SIZE = 52;
    const STORY_FONT_SIZE = 34;
    const SALIENT_FEATURES_COLOR = "CC0000"; // High-contrast red on white
    const EVEN_PAGE_BG = "FFFFFF";

    const titleSlide = pptx.addSlide();
    titleSlide.background = { color: oddBgColor };
    titleSlide.addText(bookTitle, {
      x: 0.5,
      y: 2.8,
      w: 10,
      h: 2,
      align: "center",
      valign: "mid",
      bold: true,
      fontSize: TITLE_FONT_SIZE,
      color: oddTextColor,
      outline: { color: oddBorderColor, size: oddBorderToOutlinePt(oddBorderSize) }
    });

    for (const spread of spreadsWithData) {
      const spreadStoryColor = safePptColor(spread.storyTextColor);
      const spreadOddTextColor = safePptColor(spread.oddTextColor);
      const spreadOddBorderColor = safePptColor(spread.oddBorderColor);
      const spreadOddBgColor = safePptColor(spread.oddBgColor);
      const evenSlide = pptx.addSlide();
      evenSlide.background = { color: EVEN_PAGE_BG };

      const evenTextRuns = [];
      if (spread.storyText) {
        evenTextRuns.push({
          text: spread.storyText + (spread.salientFeatures ? "\n\n" : ""),
          options: { color: spreadStoryColor, fontSize: STORY_FONT_SIZE }
        });
      }
      if (spread.salientFeatures) {
        evenTextRuns.push({
          text: spread.salientFeatures,
          options: { color: SALIENT_FEATURES_COLOR, fontSize: STORY_FONT_SIZE }
        });
      }
      if (evenTextRuns.length === 0) {
        evenTextRuns.push({ text: " ", options: { color: spreadStoryColor, fontSize: STORY_FONT_SIZE } });
      }

      evenSlide.addText(evenTextRuns, {
        x: 0.55,
        y: 0.55,
        w: 9.9,
        h: 7.4,
        align: "center",
        valign: "mid",
        margin: 0.08,
        rotate: 180,
        fit: "shrink"
      });

      const oddSlide = pptx.addSlide();
      oddSlide.background = { color: spreadOddBgColor };
      const { textRect, imageRect } = getOddRegions(position);

      if (spread.oddText) {
        oddSlide.addText(spread.oddText, {
          x: textRect.x,
          y: textRect.y,
          w: textRect.w,
          h: textRect.h,
          align: "center",
          valign: "mid",
          bold: true,
          fontSize: oddTextSize,
          color: spreadOddTextColor,
          fit: "shrink",
          outline: { color: spreadOddBorderColor, size: oddBorderToOutlinePt(oddBorderSize) }
        });
      }

      const useImages = spread.imageData.slice(0, 4);
      const highSupport = visualComplexityInput.value === "highSupport";
      const imgRects = distributeImagesInRect(useImages.length, imageRect, { highSupport });
      useImages.forEach((img, i) => {
        const r = imgRects[i];
        oddSlide.addImage({
          data: img,
          x: r.x,
          y: r.y,
          w: r.w,
          h: r.h,
          sizing: { type: "contain", w: r.w, h: r.h }
        });
      });
    }

    if (includeTeachingActivitiesInput.checked) {
      addFinalActivitySlide(pptx, {
        oddBgColor,
        oddTextColor,
        oddBorderColor,
        oddBorderSize,
        activityPrompt: (activityPromptInput.value || "").trim()
      });
    }

    const fileName = `${bookTitle.replace(/[^a-z0-9-_ ]/gi, "").trim() || "cvi-book"}.pptx`;
    showExportProgress(t("javascriptStrings.exportStatus.writingFile"));
    await pptx.writeFile({ fileName });
    setStatus(t("javascriptStrings.exportStatus.downloadComplete", { fileName }));
    await performAutosaveDraft();
  } catch (err) {
    console.error(err);
    setStatus(`${t("javascriptStrings.exportStatus.exportFailed")} ${err.message || t("javascriptStrings.errors.unknownFallback")}`, true);
  } finally {
    hideExportProgress();
    exportPptxButton.disabled = false;
  }
}

function getSelectedOptionLabel(selectElement) {
  if (!selectElement) return "";
  const selected = selectElement.options[selectElement.selectedIndex];
  return selected ? selected.textContent : "";
}

function formatCurrentBookForAiPrompt() {
  if (!spreadsContainer) return "";
  const blocks = [];
  spreadsContainer.querySelectorAll(".spread-card").forEach((card) => {
    const story = card.querySelector(".story-text")?.value.trim() || "";
    const odd = card.querySelector(".odd-text")?.value.trim() || "";
    const salient = card.querySelector(".salient-features")?.value.trim() || "";
    const image = card.querySelector(".image-prompt")?.value.trim() || "";
    if (!story && !odd && !salient && !image) return;
    blocks.push(
      ["SPREAD:", `STORY: ${story}`, `ODD_TEXT: ${odd}`, `SALIENT_FEATURES: ${salient}`, `IMAGE_PROMPT: ${image}`].join(
        "\n"
      )
    );
  });
  if (!blocks.length) return "";
  const header = [];
  const title = (bookTitleInput?.value || "").trim();
  const ecc = (eccAreaInput?.value || "").trim();
  const activity = (activityPromptInput?.value || "").trim();
  if (title) header.push(`TITLE: ${title}`);
  if (ecc) header.push(`ECC_AREA: ${ecc}`);
  if (activity) header.push(`ACTIVITY_PROMPT: ${activity}`);
  return [...header, ...blocks].join("\n\n");
}

function buildAiFormattingPromptWithSetup() {
  const pages = updateAiPageCountSummary({ snap: true });
  const spreads = pages / 2;
  const bookTitle = (bookTitleInput.value || "").trim();
  const eccArea = (eccAreaInput.value || "").trim();
  const activityPrompt = (activityPromptInput.value || "").trim();
  const oddTextPosition = getSelectedOptionLabel(oddTextPositionInput) || oddTextPositionInput.value;
  const visualComplexity = getSelectedOptionLabel(visualComplexityInput) || visualComplexityInput.value;
  const includeActivities = includeTeachingActivitiesInput.checked
    ? t("javascriptStrings.aiCopyPrompt.yes")
    : t("javascriptStrings.aiCopyPrompt.no");
  const idea = (aiIdeaInput?.value || "").trim();
  const audience = (aiAudienceInput?.value || "").trim();
  const colorNotes = (aiColorNotesInput?.value || "").trim();
  const notes = (aiNotesInput?.value || "").trim();
  const themeMode = aiThemeMode();

  const lines = [
    t("javascriptStrings.aiCopyPrompt.role"),
    "",
    t("javascriptStrings.aiCopyPrompt.requestHeading"),
    `- ${t("javascriptStrings.aiCopyPrompt.ideaLabel")} ${idea || t("javascriptStrings.aiCopyPrompt.ideaMissing")}`
  ];
  if (audience) lines.push(`- ${t("javascriptStrings.aiCopyPrompt.audienceLabel")} ${audience}`);
  lines.push(
    `- ${t("javascriptStrings.aiCopyPrompt.lengthLine", { pages, spreads })}`,
    `- ${t("javascriptStrings.aiCopyPrompt.prefTitle")} ${bookTitle || "[Book title]"}`,
    `- ${t("javascriptStrings.aiCopyPrompt.prefEcc")} ${eccArea || "[ECC area]"}`,
    `- ${t("javascriptStrings.aiCopyPrompt.prefActivity")} ${activityPrompt || "[One-sentence sensory activity]"}`,
    `- ${t("javascriptStrings.aiCopyPrompt.oddPosition")} ${oddTextPosition}`,
    `- ${t("javascriptStrings.aiCopyPrompt.visualComplexity")} ${visualComplexity}`,
    `- ${t("javascriptStrings.aiCopyPrompt.includeActivities")} ${includeActivities}`
  );
  if (themeMode === "ai") {
    lines.push(`- ${t("javascriptStrings.aiCopyPrompt.themeAsk")}`);
    if (colorNotes) lines.push(`- ${t("javascriptStrings.aiCopyPrompt.colorNotesLabel")} ${colorNotes}`);
  } else {
    lines.push(`- ${t("javascriptStrings.aiCopyPrompt.themeSkip")}`);
  }
  if (notes) lines.push(`- ${t("javascriptStrings.aiCopyPrompt.notesLabel")} ${notes}`);

  const currentBook = formatCurrentBookForAiPrompt();
  if (currentBook) {
    lines.push("", t("javascriptStrings.aiCopyPrompt.currentBookHeading"), currentBook);
  }

  lines.push("", t("javascriptStrings.aiTemplateIntro"));
  if (themeMode === "ai") lines.push("", t("javascriptStrings.aiTemplateTheme"));
  lines.push(
    "",
    t("javascriptStrings.aiTemplateSpreads"),
    "",
    t("javascriptStrings.aiCopyPrompt.lengthReminder", { pages, spreads })
  );
  return lines.join("\n").trim();
}

function copyToClipboardFallback(text, successMsg, failMsg, onDone) {
  const finish = (ok) => {
    setStatus(ok ? successMsg : failMsg, !ok);
    if (typeof onDone === "function") onDone(ok);
  };
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(
      () => finish(true),
      () => finish(false)
    );
  } else {
    try {
      const textArea = document.createElement("textarea");
      textArea.value = text;
      textArea.style.top = "0";
      textArea.style.left = "0";
      textArea.style.position = "fixed";
      document.body.appendChild(textArea);
      textArea.focus();
      textArea.select();
      const successful = document.execCommand("copy");
      document.body.removeChild(textArea);
      finish(successful);
    } catch (err) {
      console.error("Fallback: Oops, unable to copy", err);
      finish(false);
    }
  }
}

function copyAiFormattingPrompt() {
  const prompt = buildAiFormattingPromptWithSetup();
  const idea = (aiIdeaInput?.value || "").trim();
  const success = idea
    ? t("javascriptStrings.aiCopyPrompt.success")
    : t("javascriptStrings.aiCopyPrompt.copiedNoIdea");
  const fail = t("javascriptStrings.aiCopyPrompt.fail");
  copyToClipboardFallback(prompt, success, fail, (ok) => setAiFlowStatus(ok ? success : fail, !ok));
}

function copyFvaLmaSummary() {
  const bookTitle = (bookTitleInput.value || t("javascriptStrings.previewLabels.defaultTitle")).trim();
  const eccArea = (eccAreaInput.value || "").trim();
  const activityPrompt = (activityPromptInput.value || "").trim();
  const studentTips = (studentCviTipsInput.value || "").trim();
  const spreadCount = spreadsContainer.querySelectorAll(".spread-card").length;
  const date = new Date().toLocaleDateString(getLocale());

  const textColor = oddTextColorInput.value || "#FFFFFF";
  const bgColor = oddBgColorInput.value || "#000000";
  const textSize = oddTextSizeInput.value || "72";
  const complexityValue = visualComplexityInput.value || "normal";
  const complexityLabel =
    complexityValue === "highSupport"
      ? t("javascriptStrings.fvaLmaSummary.complexityHighSupport")
      : t("javascriptStrings.fvaLmaSummary.complexityNormal");

  const parts = [
    `${t("javascriptStrings.fvaLmaSummary.book")} ${bookTitle}`,
    eccArea ? `${t("javascriptStrings.fvaLmaSummary.eccFocus")} ${eccArea}` : "",
    `${t("javascriptStrings.fvaLmaSummary.spreads")} ${spreadCount}`,
    `${t("javascriptStrings.fvaLmaSummary.date")} ${date}`
  ].filter(Boolean);

  parts.push(
    "",
    t("javascriptStrings.fvaLmaSummary.visualPresentation"),
    t("javascriptStrings.fvaLmaSummary.materialsPresented", {
      textColor,
      textSize,
      bgColor,
      complexity: complexityLabel
    })
  );

  const customColorLines = [];
  Array.from(spreadsContainer.querySelectorAll(".spread-card")).forEach((card, index) => {
    const colors = resolveSpreadColors(card);
    if (colors.useBookColors) return;
    customColorLines.push(
      t("javascriptStrings.fvaLmaSummary.spreadColorLine", {
        n: index + 1,
        textColor: colors.oddTextColor,
        borderColor: colors.oddBorderColor,
        bgColor: colors.oddBgColor,
        storyColor: colors.storyTextColor
      })
    );
  });
  if (customColorLines.length) {
    parts.push("", t("javascriptStrings.fvaLmaSummary.customPageColors"), ...customColorLines);
  }

  if (activityPrompt) {
    parts.push("", `${t("javascriptStrings.fvaLmaSummary.activity")} ${activityPrompt}`);
  }

  if (studentTips) {
    parts.push("", `${t("javascriptStrings.fvaLmaSummary.tips")}`, studentTips);
  }

  parts.push("", t("javascriptStrings.fvaLmaSummary.latency"), t("javascriptStrings.fvaLmaSummary.viewingDistance"));

  const summary = parts.join("\n");

  copyToClipboardFallback(
    summary,
    t("javascriptStrings.fvaLmaSummary.success"),
    t("javascriptStrings.fvaLmaSummary.fail")
  );
}

addSpreadButton.addEventListener("click", () => addSpread());

parseAiButton.addEventListener("click", () => {
  const raw = aiInput.value.trim();
  if (!raw) {
    const message = t("javascriptStrings.exportStatus.pasteTextFirst");
    setStatus(message, true);
    setAiFlowStatus(message, true);
    return;
  }

  const parsed = parseAiFormattedText(raw);
  if (parsed.title) bookTitleInput.value = parsed.title;
  if (parsed.eccArea) eccAreaInput.value = parsed.eccArea;
  if (parsed.activityPrompt) activityPromptInput.value = parsed.activityPrompt;

  const requestedPages = updateAiPageCountSummary({ snap: true });
  const requestedSpreads = requestedPages / 2;

  releaseAllSpreadImages();
  spreadsContainer.innerHTML = "";

  if (!parsed.spreads.length) {
    addSpread();
    const message = t("javascriptStrings.exportStatus.noSpreadsFound");
    setStatus(message, true);
    setAiFlowStatus(message, true);
    renderAppliedAiTheme(null);
    renderPreview();
    return;
  }

  const themeResult = aiThemeMode() === "ai" ? applyParsedAiTheme(parsed.theme) : "skipped";
  if (themeResult === "skipped") renderAppliedAiTheme(null);
  parsed.spreads.forEach((s) => addSpread(s));

  let message = aiParseStatusMessage(themeResult, parsed.spreads.length, parsed.theme?.name || "");
  if (parsed.spreads.length !== requestedSpreads) {
    message = `${message} ${t("javascriptStrings.exportStatus.pageCountMismatch", {
      pages: requestedPages,
      spreads: requestedSpreads
    })}`;
  }
  setStatus(message);
  setAiFlowStatus(message, false);
  renderPreview();
  performAutosaveDraft();
  enterWorkspace();
});

exportPptxButton.addEventListener("click", exportPptx);
copyFvaLmaButton.addEventListener("click", copyFvaLmaSummary);
copyAiPromptButton.addEventListener("click", copyAiFormattingPrompt);

presetMaxContrastButton.addEventListener("click", () => {
  oddTextColorInput.value = "#FFFF00";
  oddBgColorInput.value = "#000000";
  oddBorderColorInput.value = "#FFFF00";
  storyTextColorInput.value = "#111111";
  ["oddTextColor", "oddBorderColor", "oddBgColor", "storyTextColor"].forEach(syncColorDisplay);
  renderPreview();
});

presetHighContrastButton.addEventListener("click", () => {
  oddTextColorInput.value = "#FF0000";
  oddBgColorInput.value = "#000000";
  oddBorderColorInput.value = "#FF0000";
  storyTextColorInput.value = "#111111";
  ["oddTextColor", "oddBorderColor", "oddBgColor", "storyTextColor"].forEach(syncColorDisplay);
  renderPreview();
});

presetStandardPrintButton.addEventListener("click", () => {
  oddTextColorInput.value = "#000000";
  oddBgColorInput.value = "#FFFFFF";
  oddBorderColorInput.value = "#000000";
  storyTextColorInput.value = "#000000";
  ["oddTextColor", "oddBorderColor", "oddBgColor", "storyTextColor"].forEach(syncColorDisplay);
  renderPreview();
});

refreshPreviewButton.addEventListener("click", () => {
  renderPreview();
  setStatus(t("javascriptStrings.exportStatus.previewRefreshed"));
});

function applyUiTheme(theme) {
  if (theme === "light") {
    document.documentElement.dataset.theme = "light";
  } else {
    document.documentElement.removeAttribute("data-theme");
  }
}

function getStoredUiTheme() {
  try {
    const stored = localStorage.getItem(THEME_STORAGE_KEY);
    if (stored === "light" || stored === "dark") return stored;
  } catch (e) {
    /* ignore */
  }
  return "dark";
}

function syncThemeToggleButton() {
  if (!themeToggleButton) return;
  const isLight = document.documentElement.dataset.theme === "light";
  themeToggleButton.textContent = isLight ? t("header.themeDark") : t("header.themeLight");
  themeToggleButton.title = isLight ? t("header.switchToDark") : t("header.switchToLight");
  themeToggleButton.setAttribute(
    "aria-label",
    isLight ? t("header.switchToDark") : t("header.switchToLight")
  );
}

/* Print / Save as PDF — re-enable with the button in index.html
let printCleanupTimer = null;
printPdfButton.addEventListener("click", async () => {
  renderPreview();
  printablePreviewSection.classList.add("preview-printable");

  let finished = false;
  const cleanup = () => {
    if (finished) return;
    finished = true;
    if (printCleanupTimer) {
      clearTimeout(printCleanupTimer);
      printCleanupTimer = null;
    }
    window.removeEventListener("afterprint", cleanup);
    document.removeEventListener("afterprint", cleanup);
    printablePreviewSection.classList.remove("preview-printable");
  };

  window.addEventListener("afterprint", cleanup);
  document.addEventListener("afterprint", cleanup);
  printCleanupTimer = setTimeout(cleanup, 120000);
  await performAutosaveDraft();
  window.print();
});
*/

if (helpButton) {
  helpButton.addEventListener("click", showHelpModal);
}

if (closeHelpButton) {
  closeHelpButton.addEventListener("click", hideHelpModal);
}

if (userGuideButton) {
  userGuideButton.addEventListener("click", showUserGuideModal);
}

if (closeUserGuideButton) {
  closeUserGuideButton.addEventListener("click", hideUserGuideModal);
}

if (draftsButton) {
  draftsButton.addEventListener("click", showDraftsModal);
}

if (closeDraftsButton) {
  closeDraftsButton.addEventListener("click", hideDraftsModal);
}

if (draftsModal) {
  draftsModal.addEventListener("click", (e) => {
    const target = e.target;
    if (!(target instanceof Element)) return;
    if (target === draftsModal || target.closest("#closeDraftsButton")) {
      hideDraftsModal();
    }
  });
}

if (helpModal) {
  helpModal.addEventListener("click", (e) => {
    const target = e.target;
    if (!(target instanceof Element)) return;

    if (target === helpModal || target.closest("#closeHelpButton")) {
      hideHelpModal();
    }
  });
}

if (userGuideModal) {
  userGuideModal.addEventListener("click", (e) => {
    const target = e.target;
    if (!(target instanceof Element)) return;

    if (target === userGuideModal || target.closest("#closeUserGuideButton")) {
      hideUserGuideModal();
    }
  });
}

document.addEventListener("keydown", (e) => {
  if (e.key !== "Escape") return;
  if (openDrawerName) {
    closeDrawer();
    return;
  }
  const moreMenu = document.getElementById("headerMoreMenu");
  if (moreMenu && moreMenu.open) {
    moreMenu.open = false;
    return;
  }
  if (userGuideModal && !userGuideModal.hidden) {
    hideUserGuideModal();
    return;
  }
  if (draftsModal && !draftsModal.hidden) {
    hideDraftsModal();
    return;
  }
  if (helpModal && !helpModal.hidden) {
    hideHelpModal();
  }
});

if (saveSnapshotButton) {
  saveSnapshotButton.addEventListener("click", () => saveSnapshotManual());
}

/** After switching locale: theme labels, export overlay text, preview, drafts list, spread chrome. */
export function applyLocaleRefresh() {
  syncThemeToggleButton();
  if (exportProgressMessage) exportProgressMessage.textContent = t("document.initialExportOverlay");
  ["oddTextColor", "oddBorderColor", "oddBgColor", "storyTextColor"].forEach(syncColorDisplay);
  renderPreview();
  renderDraftsList();
  renderStartDrafts();
  refreshPathCopy();
  updateAiPageCountSummary({ snap: false });
  syncAiThemeChoice();
  if (lastAppliedAiTheme) renderAppliedAiTheme(lastAppliedAiTheme);
  if (openDrawerName && DRAWER_META[openDrawerName]) {
    const titleEl = document.getElementById("appDrawerTitle");
    const hintEl = document.getElementById("appDrawerHint");
    if (titleEl) titleEl.textContent = t(DRAWER_META[openDrawerName].title);
    if (hintEl) hintEl.textContent = t(DRAWER_META[openDrawerName].hint);
  }
  document.title = t("document.pageTitle");
  refreshDigitizeLocale();
  spreadsContainer.querySelectorAll(".spread-card").forEach((card) => {
    applyDomTranslations(card);
    const sel = card.querySelector(".selected-images");
    const n = card.currentFiles?.length || 0;
    if (sel) {
      sel.textContent = n
        ? t("javascriptStrings.spreadsClipboard.imagesSelected", { n })
        : t("javascriptStrings.spreadsClipboard.noImagesSelected");
    }
    const prefix = card.querySelector(".spread-title-row h3 [data-i18n]");
    if (prefix) prefix.textContent = t("spreadCard.titlePrefix");
    refreshSpreadColorNames(card);
    updateSpreadColorSummary(card);
  });
}

export function bootstrap() {
  initColorPickers();
  initImageIsolator();
  initDigitizeBook({
    isolateBlob: isolateImageBlob,
    rebuildSpreads: rebuildSpreadsFromDigitized,
    setStatus,
    ensureCompatibleImage: ensureBrowserCompatibleImageFile,
    setBookTitle: (title) => {
      if (!bookTitleInput || !title) return;
      bookTitleInput.value = title;
      scheduleLivePreview();
    }
  });

  function initLivePreview() {
    if (bookTitleInput) bookTitleInput.addEventListener("input", () => scheduleLivePreview());
    [eccAreaInput, activityPromptInput, studentCviTipsInput, aiInput].forEach((el) => {
      if (!el) return;
      el.addEventListener("input", () => scheduleLivePreview());
      el.addEventListener("change", () => scheduleLivePreview());
    });
    if (includeTeachingActivitiesInput) {
      includeTeachingActivitiesInput.addEventListener("change", () => scheduleLivePreview(true));
    }
    if (oddTextPositionInput) oddTextPositionInput.addEventListener("change", () => scheduleLivePreview(true));
    if (oddTextSizeInput) oddTextSizeInput.addEventListener("input", () => scheduleLivePreview(true));
    if (oddBorderSizeInput) oddBorderSizeInput.addEventListener("input", () => scheduleLivePreview(true));
    if (visualComplexityInput) visualComplexityInput.addEventListener("change", () => scheduleLivePreview(true));
    spreadsContainer.addEventListener("input", (e) => {
      if (e.target.matches(".story-text, .salient-features, .odd-text, .image-prompt")) scheduleLivePreview();
    });
  }

  initLivePreview();

  if (themeToggleButton) {
    applyUiTheme(getStoredUiTheme());
    syncThemeToggleButton();
    themeToggleButton.addEventListener("click", () => {
      const next = document.documentElement.dataset.theme === "light" ? "dark" : "light";
      applyUiTheme(next);
      try {
        localStorage.setItem(THEME_STORAGE_KEY, next);
      } catch (e) {
        /* ignore */
      }
      syncThemeToggleButton();
    });
  }

  document.body.addEventListener("click", (e) => {
    if (!(e.target instanceof Element)) return;
    const btn = e.target.closest("button");
    if (btn && !btn.disabled && !window.matchMedia("(prefers-reduced-motion: reduce)").matches) {
      btn.classList.add("animate-pop");
      btn.addEventListener("animationend", () => btn.classList.remove("animate-pop"), { once: true });
    }
  });

  addSpread();
  renderPreview();
  initAppShell();
  initAiBrief();
  setAppView("start");
  setStatus(t("javascriptStrings.exportStatus.ready"));

  window.addEventListener("beforeunload", () => {
    releaseAllSpreadImages();
    revokeCurrentSourceObjectUrl();
    revokeProcessedResultUrl();
  });
}
