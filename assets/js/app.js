import {
  DEFAULT_SEAT_MODE,
  DEFAULT_SEAT_START,
  DEFAULT_STAGE_SEAT_STARTS,
  MAX_SEAT_START,
  OUTPUT_ALL_STAGES_FILENAME,
  OUTPUT_FILENAME,
  STAGE_ORDER,
  STAGE_SHEET_DEFINITIONS,
  GuidanceInputError,
  analyzeWorkbook,
  buildAllStagesWorkbook,
  buildCorrectionWorkbook,
  buildStageWorkbook,
  hijriYearFor,
  nameMatchKey,
  observationFileName,
  observationGroupsFor,
  normalizeSeatMode,
  normalizeSeatStart,
  rollCallFileName,
  seatNumberSequence,
  stageOutputFileName,
} from "./engine.js?v=1.40.0";
import {
  createObservationPdf,
  createObservationPrintDocument,
  createRollCallPdf,
  drawObservationPage,
  ensureObservationFonts,
  loadImageAsset,
  paginateObservationGroups,
} from "./observation-sheets.js?v=1.40.0";
import {
  answerSheetFileName,
  answerSheetVersionForSubject,
  createAnswerSheetPdf,
  trialAnswerSheetFileName,
} from "./answer-sheets.js?v=1.40.0";
import {
  TRIAL_SHEET_COUNT,
  trialStudentsForGeneration,
} from "./trial-answers.js?v=1.40.0";
import {
  clearSavedWorkspace,
  hasCurrentSeatPreferences,
  loadSavedWorkspaceFile,
  markSeatPreferencesCurrent,
  readSavedSeatMode,
  readSavedStageSeatStarts,
  readSavedSeatStart,
  removeSavedSeatPreferences,
  saveWorkspaceFile,
  writeSavedSeatMode,
  writeSavedStageSeatStarts,
  writeSavedSeatStart,
} from "./browser-storage.js?v=1.40.0";

const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const MAX_FILE_BYTES = 25 * 1024 * 1024;
const OBSERVATION_LOGO_URL = new URL("./assets/img/moe-logo.png", window.location.href).href;
const OBSERVATION_PREVIEW_SCALE = 1.5;
const NUMBER_FORMAT = new Intl.NumberFormat("ar-SA-u-nu-latn");
const REDUCED_MOTION = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
const INITIAL_SEAT_MODE = "perStage";
const MANUAL_SUBJECT_VALUE = "__manual__";
const MANUAL_SUBJECT_LABEL = "تترك للتعبئة اليدوية";
const MANUAL_SUBJECT_FILE_LABEL = "تعبئة يدوية";
const MANUAL_SUBJECT_DOTS = "................";

const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));

const els = {
  header: $(".site-header"),
  workspace: $("#workspace"),
  uploadView: $("#uploadView"),
  reviewView: $("#reviewView"),
  reviewTitle: $("#reviewTitle"),
  fileInput: $("#fileInput"),
  dropzone: $("#dropzone"),
  dropTitle: $("#dropTitle"),
  dropSubtitle: $("#dropSubtitle"),
  errorBox: $("#errorBox"),
  errorTitle: $("#errorTitle"),
  errorSummary: $("#errorSummary"),
  errorDetails: $("#errorDetails"),
  errorRetryBtn: $("#errorRetryBtn"),
  loadDemoBtn: $("#loadDemoBtn"),
  loadDemoText: $("#loadDemoText"),
  fileExt: $(".file-ticket__ext"),
  fileName: $("#fileName"),
  fileMeta: $("#fileMeta"),
  changeFileBtn: $("#changeFileBtn"),
  removeFileBtn: $("#removeFileBtn"),
  blockingBox: $("#blockingBox"),
  blockingTitle: $("#blockingTitle"),
  blockingSummary: $("#blockingSummary"),
  blockingList: $("#blockingList"),
  warningsStat: $("#warningsStat"),
  statWarningsLabel: $("#statWarningsLabel"),
  statWarningsHint: $("#statWarningsHint"),
  statStudents: $("#statStudents"),
  statClasses: $("#statClasses"),
  statStages: $("#statStages"),
  statWarnings: $("#statWarnings"),
  distributionBars: $("#distributionBars"),
  stageDownloads: $("#stageDownloads"),
  stageDownloadButtons: $("#stageDownloadButtons"),
  warningsCard: $("#warningsCard"),
  warningsDetails: $("#warningsDetails"),
  warningCount: $("#warningCount"),
  warningGroups: $("#warningGroups"),
  cleanState: $("#cleanState"),
  previewBody: $("#previewBody"),
  previewTable: $(".preview-table"),
  previewSearch: $("#previewSearch"),
  seatStartInput: $("#seatStartInput"),
  seatStartField: $("#seatStartField"),
  seatStageStarts: $("#seatStageStarts"),
  seatStageStartFirst: $("#seatStageStartFirst"),
  seatStageStartSecond: $("#seatStageStartSecond"),
  seatStageStartThird: $("#seatStageStartThird"),
  seatStartError: $("#seatStartError"),
  seatModePerStage: $("#seatModePerStage"),
  seatModeContinuous: $("#seatModeContinuous"),
  previewCount: $("#previewCount"),
  noResults: $("#noResults"),
  generateSummary: $("#generateSummary"),
  generateCard: $(".generate-card"),
  generateTitle: $("#generateTitle"),
  generateDescription: $("#generateDescription"),
  generateNote: $("#generateNote"),
  generateBtn: $("#generateBtn"),
  generateBtnText: $("#generateBtnText"),
  generateAllStagesBtn: $("#generateAllStagesBtn"),
  generateAllStagesText: $("#generateAllStagesText"),
  resultBox: $("#resultBox"),
  resultMeta: $("#resultMeta"),
  downloadAgainBtn: $("#downloadAgainBtn"),
  openPreviewBtn: $("#openPreviewBtn"),
  toast: $("#toast"),
  liveRegion: $("#liveRegion"),
  year: $("#year"),
  observationSection: $("#reports"),
  observationPanel: $("#observationPanel"),
  observationEmpty: $("#observationEmpty"),
  observationBlocked: $("#observationBlocked"),
  observationBlockedTitle: $("#observationBlockedTitle"),
  observationBlockedText: $("#observationBlockedText"),
  observationBuilder: $("#observationBuilder"),
  observationYearChip: $("#observationYearChip"),
  observationYearText: $("#observationYearText"),
  observationForm: $("#observationForm"),
  observationStage: $("#observationStage"),
  observationClass: $("#observationClass"),
  observationSubject: $("#observationSubject"),
  observationPeriod: $("#observationPeriod"),
  observationDownloadBtn: $("#observationDownloadBtn"),
  observationDownloadText: $("#observationDownloadText"),
  rollCallDownloadBtn: $("#rollCallDownloadBtn"),
  rollCallDownloadText: $("#rollCallDownloadText"),
  observationPrintBtn: $("#observationPrintBtn"),
  observationPrintText: $("#observationPrintText"),
  observationButtonNote: $("#observationButtonNote"),
  observationPreview: $("#observationPreview"),
  observationPreviewMeta: $("#observationPreviewMeta"),
  reportResult: $("#reportResult"),
  reportResultTitle: $("#reportResultTitle"),
  reportResultMeta: $("#reportResultMeta"),
  answerSheetOpenBtn: $("#answerSheetOpenBtn"),
  answerSheetDialog: $("#answerSheetDialog"),
  answerSheetForm: $("#answerSheetForm"),
  answerSheetCloseBtn: $("#answerSheetCloseBtn"),
  answerSheetCancelBtn: $("#answerSheetCancelBtn"),
  answerSheetError: $("#answerSheetError"),
  answerSheetGenerateBtn: $("#answerSheetGenerateBtn"),
  answerSheetGenerateText: $("#answerSheetGenerateText"),
  answerSheetTemplateHint: $("#answerSheetTemplateHint"),
  answerSheetStage: $("#answerSheetStage"),
  answerSheetSubject: $("#answerSheetSubject"),
  trialAnswerOpenBtn: $("#trialAnswerOpenBtn"),
  trialAnswerDialog: $("#trialAnswerDialog"),
  trialAnswerForm: $("#trialAnswerForm"),
  trialAnswerCloseBtn: $("#trialAnswerCloseBtn"),
  trialAnswerCancelBtn: $("#trialAnswerCancelBtn"),
  trialAnswerError: $("#trialAnswerError"),
  trialAnswerGenerateBtn: $("#trialAnswerGenerateBtn"),
  trialAnswerGenerateText: $("#trialAnswerGenerateText"),
  trialAnswerTemplateHint: $("#trialAnswerTemplateHint"),
  trialAnswerClass: $("#trialAnswerClass"),
  trialAnswerSubject: $("#trialAnswerSubject"),
  trialAnswerSummary: $("#trialAnswerSummary"),
};

const SEAT_STAGE_START_FIELDS = STAGE_ORDER.map((stageName) => ({
  stageName,
  input: {
    "أول متوسط": els.seatStageStartFirst,
    "ثاني متوسط": els.seatStageStartSecond,
    "ثالث متوسط": els.seatStageStartThird,
  }[stageName],
}));

const DEFAULT_DROP = {
  title: els.dropTitle.textContent,
  subtitle: els.dropSubtitle.innerHTML,
};

const state = {
  reading: false,
  generating: false,
  demoLoading: false,
  file: null,
  analysis: null,
  generated: null,
  previewRows: [],
  seatStart: 1,
  seatStageStarts: { ...DEFAULT_STAGE_SEAT_STARTS },
  seatStageStartsCustomized: false,
  seatMode: INITIAL_SEAT_MODE,
  objectUrls: new Set(),
  dragDepth: 0,
  reportLogo: null,
  reportLogoPromise: null,
  reportBusy: false,
  reportAction: null,
  answerSheetBusy: false,
  restoring: false,
};

let toastTimer = null;

/* --------------------------------------------------------------------------
   Small DOM & formatting helpers
   -------------------------------------------------------------------------- */

function formatNumber(value) {
  return NUMBER_FORMAT.format(value);
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return "0 بايت";
  if (bytes < 1024) return `${formatNumber(bytes)} بايت`;
  if (bytes < 1024 * 1024) {
    return `${new Intl.NumberFormat("ar-SA-u-nu-latn", { maximumFractionDigits: 1 }).format(bytes / 1024)} ك.ب`;
  }
  return `${new Intl.NumberFormat("ar-SA-u-nu-latn", { maximumFractionDigits: 1 }).format(bytes / (1024 * 1024))} م.ب`;
}

function formatGeneratedTime(date) {
  try {
    return new Intl.DateTimeFormat("ar-SA-u-nu-latn", {
      dateStyle: "medium",
      timeStyle: "short",
    }).format(date);
  } catch {
    return date.toISOString();
  }
}

function formatDateTimeLong(date) {
  try {
    return new Intl.DateTimeFormat("ar-SA-u-nu-latn", {
      dateStyle: "long",
      timeStyle: "short",
    }).format(date);
  } catch {
    return date.toISOString();
  }
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) => {
    return {
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;",
    }[character];
  });
}

function nextPaint() {
  return new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
}

function announce(message) {
  els.liveRegion.textContent = "";
  window.setTimeout(() => {
    els.liveRegion.textContent = message;
  }, 30);
}

function showToast(message, duration = 3400) {
  window.clearTimeout(toastTimer);
  els.toast.textContent = message;
  els.toast.hidden = false;
  requestAnimationFrame(() => els.toast.classList.add("is-visible"));
  toastTimer = window.setTimeout(() => {
    els.toast.classList.remove("is-visible");
    window.setTimeout(() => {
      if (!els.toast.classList.contains("is-visible")) els.toast.hidden = true;
    }, 230);
  }, duration);
}

function setWorkspaceBusy(busy) {
  els.workspace.setAttribute("aria-busy", busy ? "true" : "false");
}

function setStepper(stage) {
  const active = stage === "done" ? null : stage;
  const done = stage === 1 ? [] : stage === 2 ? [1] : [1, 2];
  for (const item of $$(".stepper__item", els.workspace)) {
    const number = Number(item.dataset.step);
    item.classList.toggle("is-active", number === active);
    item.classList.toggle("is-done", done.includes(number));
  }
}

function releaseObjectUrls() {
  for (const url of state.objectUrls) URL.revokeObjectURL(url);
  state.objectUrls.clear();
}

function triggerDownload(url, filename) {
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  anchor.rel = "noopener";
  anchor.hidden = true;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

/* --------------------------------------------------------------------------
   Dropzone, error and loading states
   -------------------------------------------------------------------------- */

function setDropLoading(loading) {
  els.dropzone.classList.toggle("is-loading", loading);
  els.dropzone.disabled = loading;
  if (loading) {
    els.dropTitle.textContent = "جارٍ قراءة قاعدة الإرشاد…";
    els.dropSubtitle.textContent = "لحظات قليلة، تتم المعالجة على جهازك.";
  } else {
    els.dropTitle.textContent = DEFAULT_DROP.title;
    els.dropSubtitle.innerHTML = DEFAULT_DROP.subtitle;
  }
}

function hideErrorBox() {
  els.errorBox.hidden = true;
  els.errorSummary.textContent = "";
  els.errorDetails.replaceChildren();
}

function showFileError(title, summary, details = []) {
  els.errorTitle.textContent = title;
  els.errorSummary.textContent = summary;
  els.errorDetails.replaceChildren(
    ...details.map((detail) => {
      const item = document.createElement("li");
      item.textContent = detail;
      return item;
    }),
  );
  els.errorBox.hidden = false;
  els.errorBox.scrollIntoView({ behavior: REDUCED_MOTION ? "auto" : "smooth", block: "nearest" });
  els.errorRetryBtn.focus({ preventScroll: true });
  announce(`${title}. ${summary}`);
}

function hideBlockingBox() {
  els.blockingBox.hidden = true;
  delete els.blockingBox.dataset.kind;
  els.blockingSummary.textContent = "";
  els.blockingList.replaceChildren();
}

function enterUploadAttempt() {
  releaseObjectUrls();
  state.file = null;
  state.analysis = null;
  state.generated = null;
  state.previewRows = [];
  state.reportBusy = false;
  state.reportAction = null;

  els.uploadView.hidden = false;
  els.reviewView.hidden = true;
  els.workspace.dataset.view = "empty";
  els.resultBox.hidden = true;
  els.generateCard.classList.remove("is-busy");
  els.generateBtn.disabled = false;
  els.generateBtnText.textContent = "توليد القاعدة الشاملة";
  els.generateAllStagesBtn.classList.remove("is-busy");
  els.generateAllStagesBtn.disabled = false;
  els.generateAllStagesText.textContent = "توليد قاعدة لكل المرحلة";
  els.previewSearch.value = "";
  clearSeatStartError();
  setSeatStartValue(DEFAULT_SEAT_START);
  setSeatStageStartsValue(defaultStageSeatStarts());
  setSeatModeValue(INITIAL_SEAT_MODE);
  els.previewBody.replaceChildren();
  hideErrorBox();
  hideBlockingBox();
  setStepper(1);
  setDropLoading(false);
  els.reportResult.hidden = true;
  updateObservationReportUI();
}

function resetToEmpty({ focusDropzone = true } = {}) {
  enterUploadAttempt();
  els.fileInput.value = "";
  void clearSavedWorkspace().catch((error) => {
    console.warn("Could not clear the saved browser workspace:", error);
    showToast("تعذّر مسح النسخة المحفوظة من المتصفح. حاول مرة أخرى.", 3800);
  });
  setWorkspaceBusy(false);
  announce("تمت إزالة الملف. يمكنك رفع قاعدة إرشاد جديدة.");
  if (focusDropzone) els.dropzone.focus({ preventScroll: true });
}

/* --------------------------------------------------------------------------
   Analysis review
   -------------------------------------------------------------------------- */

function renderWarnings(analysis) {
  const warnings = analysis.warnings;
  const count = warnings.length;
  els.warningCount.textContent = formatNumber(count);
  els.warningsDetails.open = false;
  els.warningsDetails.hidden = count === 0;
  els.cleanState.hidden = count !== 0;
  els.warningsCard.classList.toggle("warnings-card--clean", count === 0);
  els.warningGroups.replaceChildren();

  if (!count) return;

  const meta = {
    atypical_student_id: {
      title: "أرقام طلاب غير قياسية",
      description: "بعد إزالة الحروف والشرطات والمسافات والرموز، ليست عشرة أرقام. حُفظت الأرقام فقط.",
    },
    short_name: {
      title: "أسماء أقل من أربعة مكوّنات",
      description: "بقيت كما هي دون إضافة أسماء من عندنا.",
    },
    sheet_count: {
      title: "عدد الأوراق غير معتاد",
      description: "الملف القياسي يحتوي على ثلاث أوراق، واستخدمنا الورقة الثانية فقط.",
    },
    header_offset: {
      title: "موضع مختلف لصف العناوين",
      description: "تم العثور على العناوين تلقائيًا بدل الاعتماد على الصف الرابع.",
    },
    missing_school_name: {
      title: "اسم المدرسة غير موجود في الورقة الأولى",
      description: "لن تتاح كشوف الرصد حتى يُعثر على اسم المدرسة.",
    },
  };
  const order = ["atypical_student_id", "short_name", "sheet_count", "header_offset", "missing_school_name"];
  const grouped = new Map();
  for (const warning of warnings) {
    const list = grouped.get(warning.code) || [];
    list.push(warning);
    grouped.set(warning.code, list);
  }
  const codes = [
    ...order.filter((code) => grouped.has(code)),
    ...Array.from(grouped.keys()).filter((code) => !order.includes(code)),
  ];

  for (const code of codes) {
    const items = grouped.get(code);
    const info = meta[code] || {
      title: items[0].message,
      description: "راجع هذه الملاحظة في ملف المصدر.",
    };
    const group = document.createElement("section");
    group.className = "warning-group";

    const heading = document.createElement("h5");
    heading.textContent = `${info.title} · ${formatNumber(items.length)}`;
    group.append(heading);

    const description = document.createElement("p");
    description.textContent = info.description;
    group.append(description);

    if (items.some((item) => item.value !== undefined || item.sheetCount !== undefined)) {
      const chips = document.createElement("div");
      chips.className = "warning-chips";
      for (const item of items) {
        const chip = document.createElement("span");
        chip.className = "warning-chip";

        const row = document.createElement("span");
        row.className = "warning-chip__row";
        row.textContent = item.row ? `الصف ${formatNumber(item.row)}` : "الملف";
        chip.append(row);

        const value = document.createElement("span");
        value.className = "warning-chip__val";
        if (item.value !== undefined) {
          value.textContent = item.value;
          if (code === "atypical_student_id") {
            value.dir = "ltr";
            if (item.originalValue !== undefined && item.originalValue !== item.value) {
              value.title = `القيمة الأصلية: ${item.originalValue}`;
            }
          }
        } else if (item.sheetCount !== undefined) {
          value.textContent = `${formatNumber(item.sheetCount)} أوراق`;
        } else {
          value.textContent = item.message;
        }
        chip.append(value);
        chips.append(chip);
      }
      group.append(chips);
    }
    els.warningGroups.append(group);
  }
}

function renderDistribution(analysis) {
  els.distributionBars.replaceChildren();
  const distribution = analysis.stats.stageDistribution;

  if (!distribution.length) {
    const empty = document.createElement("p");
    empty.textContent = "لا توجد صفوف صالحة لعرض توزيعها بعد.";
    empty.style.fontSize = "12px";
    empty.style.color = "var(--muted)";
    els.distributionBars.append(empty);
    return;
  }

  for (const stage of distribution) {
    const row = document.createElement("div");
    row.className = "stage-bar";

    const top = document.createElement("div");
    top.className = "stage-bar__top";
    const label = document.createElement("span");
    label.textContent = stage.name;
    const count = document.createElement("span");
    count.className = "stage-bar__count";
    count.textContent = `${formatNumber(stage.count)} طالب`;
    const percent = document.createElement("small");
    percent.textContent = `${formatNumber(stage.percentage)}%`;
    percent.dir = "ltr";
    count.append(percent);
    top.append(label, count);

    const track = document.createElement("div");
    track.className = "stage-bar__track";
    const fill = document.createElement("span");
    fill.className = "stage-bar__fill";
    track.append(fill);
    row.append(top, track);
    els.distributionBars.append(row);

    requestAnimationFrame(() => {
      fill.style.width = `${Math.max(3, stage.percentage)}%`;
    });
  }
}

function renderStageDownloads(analysis) {
  els.stageDownloadButtons.replaceChildren();
  const stages = analysis.stats.stageDistribution || [];
  if (!stages.length) {
    els.stageDownloads.hidden = true;
    return;
  }

  els.stageDownloads.hidden = false;
  for (const stage of stages) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "btn btn--generate-secondary btn--small stage-download-btn";
    button.dataset.stage = stage.name;
    button.title = `تنزيل قاعدة Excel لطلاب ${stage.name}`;
    button.disabled = !analysis.canGenerate;

    const spinner = document.createElement("span");
    spinner.className = "btn__spinner";
    spinner.setAttribute("aria-hidden", "true");
    const icon = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    icon.setAttribute("class", "icon btn__idle-icon");
    icon.setAttribute("aria-hidden", "true");
    const use = document.createElementNS("http://www.w3.org/2000/svg", "use");
    use.setAttribute("href", "#i-download");
    icon.append(use);
    const text = document.createElement("span");
    text.textContent = `توليد ${stage.name}`;
    button.append(spinner, icon, text);
    button.addEventListener("click", () => handleStageDownload(stage.name, button));
    els.stageDownloadButtons.append(button);
  }
}

function setStageDownloadButtonsDisabled(disabled) {
  for (const button of els.stageDownloadButtons.querySelectorAll(".stage-download-btn")) {
    button.disabled = disabled || !state.analysis?.canGenerate;
  }
}

function renderPreviewRows(records) {
  const fragment = document.createDocumentFragment();
  state.previewRows = [];
  const seatNumbers = seatNumbersForRecords(records) ?? [];

  for (let index = 0; index < records.length; index += 1) {
    const record = records[index];
    const seatNumber = seatNumbers[index] ?? null;
    const tr = document.createElement("tr");
    const idCell = document.createElement("td");
    idCell.textContent = record.studentId;

    const nameCell = document.createElement("td");
    nameCell.textContent = record.name;

    const classCell = document.createElement("td");
    const pill = document.createElement("span");
    const stageIndex = STAGE_ORDER.indexOf(record.stageName);
    pill.className =
      stageIndex === 1 ? "class-pill class-pill--second" : stageIndex === 2 ? "class-pill class-pill--third" : "class-pill";
    pill.textContent = record.classLabel;
    classCell.append(pill);

    const seatCell = document.createElement("td");
    seatCell.textContent = seatNumber === null ? "—" : String(seatNumber);

    tr.append(idCell, nameCell, classCell, seatCell);
    const searchIndex = nameMatchKey(
      `${record.studentId} ${record.name} ${record.classLabel}${seatNumber === null ? "" : ` ${seatNumber}`}`,
    );
    tr.dataset.search = searchIndex;
    state.previewRows.push({ element: tr, searchIndex, seatCell, record });
    fragment.append(tr);
  }

  els.previewBody.replaceChildren(fragment);
  els.previewSearch.value = "";
  els.previewTable.hidden = records.length === 0;
  els.noResults.hidden = records.length !== 0;
  els.previewCount.textContent = `عرض ${formatNumber(records.length)} من ${formatNumber(records.length)}`;
  els.previewTable.querySelector("caption").textContent = `معاينة ${formatNumber(records.length)} طالب بعد التحويل`;
}

function refreshPreviewSeatNumbers() {
  if (!state.analysis) return;
  const numbers = seatNumbersForRecords(state.analysis.records);
  state.previewRows.forEach((row, index) => {
    const seatNumber = numbers ? numbers[index] : null;
    row.seatCell.textContent = seatNumber === null ? "—" : String(seatNumber);
    row.searchIndex = nameMatchKey(
      `${row.record.studentId} ${row.record.name} ${row.record.classLabel}${seatNumber === null ? "" : ` ${seatNumber}`}`,
    );
  });
  if (els.previewSearch.value.trim()) filterPreview();
}

function defaultStageSeatStarts() {
  return Object.fromEntries(
    STAGE_ORDER.map((stageName) => [stageName, DEFAULT_STAGE_SEAT_STARTS[stageName] ?? DEFAULT_SEAT_START]),
  );
}

function clearSeatStartError() {
  els.seatStartError.hidden = true;
  els.seatStartError.textContent = "";
  els.seatStartInput.removeAttribute("aria-invalid");
  for (const { input } of SEAT_STAGE_START_FIELDS) input.removeAttribute("aria-invalid");
}

function syncSeatStartFieldsVisibility() {
  els.seatStartField.hidden = state.seatMode === "perStage";
  els.seatStageStarts.hidden = state.seatMode !== "perStage";
}

function setSeatStageStartsValue(values, { customized = false } = {}) {
  const next = {};
  for (const { stageName, input } of SEAT_STAGE_START_FIELDS) {
    const value = values?.[stageName] ?? DEFAULT_STAGE_SEAT_STARTS[stageName] ?? DEFAULT_SEAT_START;
    next[stageName] = value;
    input.value = String(value);
    input.removeAttribute("aria-invalid");
  }
  state.seatStageStarts = next;
  state.seatStageStartsCustomized = customized;
}

function readSeatStart() {
  try {
    const value = normalizeSeatStart(els.seatStartInput.value);
    state.seatStart = value;
    els.seatStartInput.removeAttribute("aria-invalid");
    els.seatStartError.hidden = true;
    els.seatStartError.textContent = "";
    return value;
  } catch (error) {
    state.seatStart = null;
    els.seatStartInput.setAttribute("aria-invalid", "true");
    els.seatStartError.textContent = error.message;
    els.seatStartError.hidden = false;
    return null;
  }
}

function setSeatStartValue(value) {
  state.seatStart = value;
  els.seatStartInput.value = String(value);
  els.seatStartInput.removeAttribute("aria-invalid");
  els.seatStartError.hidden = true;
  els.seatStartError.textContent = "";
}

function readSeatStageStarts() {
  const values = {};
  const invalidStages = [];
  for (const { stageName, input } of SEAT_STAGE_START_FIELDS) {
    try {
      values[stageName] = normalizeSeatStart(input.value);
      input.removeAttribute("aria-invalid");
    } catch {
      input.setAttribute("aria-invalid", "true");
      invalidStages.push(stageName);
    }
  }
  if (invalidStages.length) {
    state.seatStageStarts = null;
    els.seatStartInput.removeAttribute("aria-invalid");
    els.seatStartError.textContent = `بداية رقم الجلوس لـ«${invalidStages.join("، ")}» يجب أن تكون عددًا صحيحًا من 1 إلى ${MAX_SEAT_START}.`;
    els.seatStartError.hidden = false;
    return null;
  }
  state.seatStageStarts = values;
  els.seatStartError.hidden = true;
  els.seatStartError.textContent = "";
  return values;
}

function readSeatMode() {
  const value = els.seatModePerStage.checked ? "perStage" : "continuous";
  state.seatMode = normalizeSeatMode(value);
  syncSeatStartFieldsVisibility();
  return state.seatMode;
}

function setSeatModeValue(value) {
  const mode = normalizeSeatMode(value);
  state.seatMode = mode;
  els.seatModePerStage.checked = mode === "perStage";
  els.seatModeContinuous.checked = mode === "continuous";
  syncSeatStartFieldsVisibility();
}

function readSeatNumbering() {
  clearSeatStartError();
  const seatMode = readSeatMode();
  if (seatMode === "continuous") {
    const seatStart = readSeatStart();
    if (seatStart === null) return null;
    return { seatStart, seatMode, stageSeatStarts: state.seatStageStarts };
  }
  const stageSeatStarts = readSeatStageStarts();
  if (!stageSeatStarts) return null;
  return {
    seatStart: state.seatStart ?? DEFAULT_SEAT_START,
    seatMode,
    stageSeatStarts,
  };
}

function focusSeatStartField() {
  const invalid = [els.seatStartInput, ...SEAT_STAGE_START_FIELDS.map(({ input }) => input)].find(
    (input) => input.getAttribute("aria-invalid") === "true",
  );
  if (invalid) invalid.focus();
  else if (state.seatMode === "perStage") els.seatStageStartFirst.focus();
  else els.seatStartInput.focus();
}

function seatNumbersForRecords(records) {
  if (state.seatMode === "perStage") {
    if (!state.seatStageStarts) return null;
    return seatNumberSequence(
      records,
      state.seatStart ?? DEFAULT_SEAT_START,
      "perStage",
      state.seatStageStarts,
    );
  }
  if (state.seatStart === null) return null;
  return seatNumberSequence(records, state.seatStart, state.seatMode);
}

function filterPreview() {
  const query = nameMatchKey(els.previewSearch.value).trim().replace(/\s+/g, " ");
  const terms = query.split(" ").filter(Boolean);
  let visible = 0;

  for (const row of state.previewRows) {
    const matches = terms.every((term) => row.searchIndex.includes(term));
    row.element.hidden = !matches;
    if (matches) visible += 1;
  }

  const total = state.previewRows.length;
  els.previewTable.hidden = total > 0 && visible === 0;
  els.noResults.hidden = !(total > 0 && visible === 0);
  els.previewCount.textContent = `عرض ${formatNumber(visible)} من ${formatNumber(total)}`;
}

function renderBlockingIssues(analysis) {
  const issues = analysis.blockingIssues;
  if (!issues.length) {
    hideBlockingBox();
    return;
  }
  els.blockingBox.hidden = false;
  els.blockingBox.dataset.kind = "blocking";
  els.blockingTitle.textContent = `${formatNumber(issues.length)} ${
    issues.length === 1 ? "ملاحظة تمنع" : "ملاحظات تمنع"
  } توليد القاعدة`;
  els.blockingSummary.textContent =
    "أصلح هذه الصفوف في ملف نور ثم ارفع الملف مرة أخرى. لم نحذف أي صف تلقائيًا.";
  els.blockingList.replaceChildren(
    ...issues.map((item) => {
      const li = document.createElement("li");
      li.textContent = `${item.row ? `الصف ${formatNumber(item.row)}: ` : ""}${item.message}`;
      return li;
    }),
  );
}

function renderReview() {
  const { analysis, file } = state;
  if (!analysis || !file) return;
  const { stats, meta } = analysis;

  els.fileName.textContent = file.name;
  els.fileName.title = file.name;
  els.fileExt.textContent = file.name.toLowerCase().endsWith(".xlsx") ? "XLSX" : "XLS";
  els.fileMeta.textContent = `${formatBytes(file.size)} · ${formatNumber(meta.sheetCount ?? 3)} أوراق · ${formatNumber(
    stats.total,
  )} سجلًا`;

  els.statStudents.textContent = formatNumber(stats.total);
  els.statClasses.textContent = formatNumber(stats.classes);
  els.statStages.textContent = formatNumber(stats.stages);
  els.statWarnings.textContent = formatNumber(stats.warningCount);
  els.warningsStat.classList.toggle("stat--warn", stats.warningCount > 0);
  els.warningsStat.classList.toggle("stat--ok", stats.warningCount === 0);
  els.statWarningsHint.textContent = stats.warningCount > 0 ? "لا تؤثر على التوليد" : "لا توجد ملاحظات";

  renderDistribution(analysis);
  renderStageDownloads(analysis);
  renderWarnings(analysis);
  renderBlockingIssues(analysis);
  renderPreviewRows(analysis.records);

  els.generateSummary.textContent = `${formatNumber(stats.total)} سجلًا · ${formatNumber(stats.classes)} شعبة · ${formatNumber(
    stats.stages,
  )} مراحل`;
  els.generateTitle.textContent = analysis.canGenerate ? "القاعدة جاهزة للانطلاق." : "القاعدة ليست جاهزة بعد.";
  els.generateDescription.textContent = analysis.canGenerate
    ? "ملف Excel بأربعة أعمدة (منها رقم الجلوس)؛ يمكنك توليد القاعدة الشاملة، أو ملف مستقل لكل مرحلة، أو 3 شيتات."
    : "أصلح الملاحظات المانعة أعلاه ثم ارفع الملف مرة أخرى. لم نحذف أي صف من بياناتك.";
  els.generateNote.textContent = analysis.canGenerate
    ? "القاعدة الشاملة: ملف واحد بمعاينة. «قاعدة لكل المرحلة»: 3 شيتات للصفوف الثلاثة."
    : "لن يبدأ التنزيل قبل إصلاح الملاحظات المانعة.";
  els.generateCard.classList.toggle("generate-card--blocked", !analysis.canGenerate);
  els.generateBtn.disabled = !analysis.canGenerate;
  els.generateBtn.title = analysis.canGenerate ? "" : "أصلح الملاحظات المانعة أولًا";
  els.generateBtnText.textContent = analysis.canGenerate
    ? "توليد القاعدة الشاملة"
    : "أصلح الملاحظات المانعة أولًا";
  els.generateAllStagesBtn.disabled = !analysis.canGenerate;
  els.generateAllStagesBtn.title = analysis.canGenerate
    ? "ملف Excel بثلاثة شيتات: الصف الأول، الصف الثاني، الصف الثالث."
    : "أصلح الملاحظات المانعة أولًا";
  els.generateAllStagesBtn.classList.remove("is-busy");
  els.generateAllStagesText.textContent = "توليد قاعدة لكل المرحلة";
  els.generateCard.classList.remove("is-busy");
  els.resultBox.hidden = true;
  els.previewSearch.value = "";
  els.previewSearch.disabled = analysis.records.length === 0;
  updateObservationReportUI();
}

/* --------------------------------------------------------------------------
   Picking up and reading a file
   -------------------------------------------------------------------------- */

function validateFile(file) {
  const name = file?.name || "الملف";
  const lower = name.toLowerCase();
  if (!lower.endsWith(".xls") && !lower.endsWith(".xlsx")) {
    return {
      title: "نوع الملف غير مدعوم",
      summary: `الملف «${name}» ليس بصيغة Excel المدعومة.`,
      details: ["اختر ملف قاعدة الإرشاد الأصلي بصيغة XLS أو XLSX. ملفات CSV و PDF والصور غير مدعومة."],
    };
  }
  if (!file.size) {
    return {
      title: "الملف فارغ",
      summary: "تعذّرت قراءة ملف بحجم صفر بايت.",
      details: ["أعد تنزيل ملف قاعدة الإرشاد من نور ثم حاول مرة أخرى."],
    };
  }
  if (file.size > MAX_FILE_BYTES) {
    return {
      title: "حجم الملف كبير جدًا",
      summary: `حجم الملف ${formatBytes(file.size)}، والحد الأقصى 25 ميجابايت.`,
      details: ["تأكد من اختيار ملف قاعدة الإرشاد الصادر من نور، لا ملفًا آخر."],
    };
  }
  return null;
}

async function loadDemoFile() {
  if (state.reading || state.generating || state.demoLoading || state.restoring) return;
  state.demoLoading = true;
  const originalLabel = els.loadDemoText.textContent;
  els.loadDemoBtn.disabled = true;
  els.loadDemoText.textContent = "جارٍ تحميل النموذج…";

  try {
    const response = await fetch(new URL("./assets/demo/noor-guidance-demo.xlsx", window.location.href), {
      cache: "no-store",
    });
    if (!response.ok) throw new Error(`Demo file request failed with ${response.status}`);
    const demoBlob = await response.blob();
    const demoFile = new File([demoBlob], "نموذج-تجريبي-نور.xlsx", {
      type: XLSX_MIME,
      lastModified: Date.now(),
    });
    state.demoLoading = false;
    await handleFile(demoFile);
  } catch (error) {
    console.error("Could not load the bundled demo workbook:", error);
    enterUploadAttempt();
    showFileError(
      "تعذّر تحميل الملف التجريبي",
      "لم نتمكن من جلب النموذج المرفق مع الصفحة.",
      ["تحقق من اتصالك ثم أعد المحاولة، أو ارفع ملف قاعدة الإرشاد الخاص بك مباشرةً."],
    );
  } finally {
    state.demoLoading = false;
    els.loadDemoBtn.disabled = false;
    els.loadDemoText.textContent = originalLabel;
  }
}

async function handleFile(file, options = {}) {
  if (state.reportBusy) {
    showToast("انتظر حتى ينتهي تجهيز كشف الرصد ثم أعد المحاولة.", 3200);
    return;
  }
  if (!file || state.reading || state.generating) return;

  const validationError = validateFile(file);
  if (validationError) {
    enterUploadAttempt();
    setWorkspaceBusy(false);
    showFileError(validationError.title, validationError.summary, validationError.details);
    return;
  }

  state.reading = true;
  enterUploadAttempt();
  setDropLoading(true);
  setWorkspaceBusy(true);
  announce("جارٍ قراءة ملف قاعدة الإرشاد ومعالجته على جهازك.");

  try {
    const buffer = await file.arrayBuffer();
    // Let the loading state paint before SheetJS does its synchronous work.
    await nextPaint();
    const analysis = analyzeWorkbook(buffer, window.XLSX);
    state.file = {
      name: file.name || "قاعدة الإرشاد",
      size: file.size,
      lastModified: file.lastModified || null,
    };
    if (options.restoredSeatStart !== undefined) {
      try {
        setSeatStartValue(normalizeSeatStart(options.restoredSeatStart));
      } catch {
        // Keep the default start if a stored preference is ever invalid.
      }
    }
    if (options.restoredSeatMode !== undefined) {
      try {
        setSeatModeValue(normalizeSeatMode(options.restoredSeatMode));
      } catch {
        // Keep the default mode if a stored preference is ever invalid.
      }
    }
    if (options.restoredStageSeatStarts) {
      setSeatStageStartsValue(options.restoredStageSeatStarts, { customized: true });
    } else if (!state.seatStageStartsCustomized) {
      setSeatStageStartsValue(defaultStageSeatStarts());
    }
    state.analysis = analysis;
    renderReview();

    if (!options.fromRestore) {
      const seatStartAtSave = state.seatStart;
      const stageSeatStartsAtSave =
        state.seatStageStartsCustomized && state.seatStageStarts ? { ...state.seatStageStarts } : null;
      try {
        await saveWorkspaceFile({
          name: state.file.name,
          type: file.type,
          lastModified: file.lastModified,
          buffer,
        });
        if (state.seatStart === seatStartAtSave && seatStartAtSave !== null) {
          writeSavedSeatStart(seatStartAtSave);
        }
        if (stageSeatStartsAtSave) writeSavedStageSeatStarts(stageSeatStartsAtSave);
        writeSavedSeatMode(state.seatMode);
      } catch (storageError) {
        console.warn("Could not save the workbook in this browser:", storageError);
        showToast("تعذّر الحفظ التلقائي في هذا المتصفح. قد تكون مساحة التخزين ممتلئة.", 4600);
      }
    }

    els.uploadView.hidden = true;
    els.reviewView.hidden = false;
    els.workspace.dataset.view = "review";
    setStepper(2);
    announce(
      `تمت قراءة ${formatNumber(analysis.records.length)} سجلًا. ${
        analysis.canGenerate ? "القاعدة جاهزة للمراجعة والتوليد." : "توجد ملاحظات تمنع التوليد، راجعها قبل المتابعة."
      }`,
    );

    requestAnimationFrame(() => {
      els.workspace.scrollIntoView({ behavior: REDUCED_MOTION ? "auto" : "smooth", block: "start" });
      els.reviewTitle.focus({ preventScroll: true });
    });
  } catch (error) {
    enterUploadAttempt();
    if (error instanceof GuidanceInputError) {
      showFileError(error.message, "لم تتم معالجة أي بيانات.", error.details || []);
    } else {
      console.error("Noor conversion failed while reading the workbook:", error);
      showFileError(
        "تعذّرت قراءة الملف",
        "حدث خطأ غير متوقع. لم تُرسل بيانات الملف إلى أي جهة.",
        ["تأكد من أن الملف هو تصدير قاعدة الإرشاد من نور، ثم أعد المحاولة. إن استمرت المشكلة فتحقق من سلامة الملف."],
      );
    }
  } finally {
    state.reading = false;
    setDropLoading(false);
    setWorkspaceBusy(false);
  }
}

async function restoreSavedWorkspaceFile() {
  if (state.restoring || state.reading || state.generating || state.analysis) return;
  state.restoring = true;
  try {
    const record = await loadSavedWorkspaceFile();
    if (!record?.buffer) return;
    if (state.reading || state.generating || state.analysis) return;

    let file;
    try {
      file = new File([record.buffer], record.name || "قاعدة الإرشاد", {
        type: record.type || "",
        lastModified: Number.isFinite(record.lastModified) ? record.lastModified : Date.now(),
      });
    } catch (error) {
      console.warn("Could not rebuild the saved workbook:", error);
      await clearSavedWorkspace().catch(() => {});
      return;
    }

    if (validateFile(file)) {
      await clearSavedWorkspace().catch(() => {});
      showToast("الملف المحفوظ في هذا المتصفح لم يعد صالحًا؛ أعد رفع الملف.", 4400);
      return;
    }

    const savedSeatStart = readSavedSeatStart() ?? DEFAULT_SEAT_START;
    const savedSeatMode = readSavedSeatMode() ?? INITIAL_SEAT_MODE;
    const savedStageSeatStarts = readSavedStageSeatStarts();
    await handleFile(file, {
      fromRestore: true,
      restoredSeatStart: savedSeatStart,
      restoredSeatMode: savedSeatMode,
      restoredStageSeatStarts: savedStageSeatStarts,
    });
    if (state.analysis) {
      showToast("تم استرجاع آخر ملف محفوظ في هذا المتصفح.", 3800);
      announce("تم استرجاع آخر ملف محفوظ في هذا المتصفح.");
    } else {
      await clearSavedWorkspace().catch(() => {});
      showToast("تعذّر استرجاع الملف المحفوظ؛ أعد رفع الملف.", 4400);
    }
  } catch (error) {
    console.warn("Could not restore the saved browser workspace:", error);
  } finally {
    state.restoring = false;
  }
}

/* --------------------------------------------------------------------------
   Generating, downloading and the preview tab
   -------------------------------------------------------------------------- */

function showGenerationError(message) {
  els.blockingBox.hidden = false;
  els.blockingBox.dataset.kind = "generation";
  els.blockingTitle.textContent = "تعذّر توليد الملف";
  els.blockingSummary.textContent = `${message} لم يُفقد ملفك؛ يمكنك المحاولة مرة أخرى.`;
  els.blockingList.replaceChildren();
  els.blockingBox.scrollIntoView({ behavior: REDUCED_MOTION ? "auto" : "smooth", block: "nearest" });
}

function writePreviewPlaceholder(previewWindow) {
  if (!previewWindow) return;
  try {
    previewWindow.document.open();
    previewWindow.document.write(
      [
        "<!doctype html>",
        '<html lang="ar" dir="rtl"><head><meta charset="utf-8">',
        "<title>جارٍ تجهيز المعاينة…</title></head>",
        '<body style="margin:0;min-height:100vh;display:grid;place-items:center;background:#0b2b22;color:#ddf29a;font:600 18px Tahoma,Arial,sans-serif">',
        "<p>جارٍ تجهيز المعاينة…</p>",
        "</body></html>",
      ].join(""),
    );
    previewWindow.document.close();
  } catch {
    // Some browsers restrict writes to an about:blank popup. The real preview
    // is still navigated as soon as the workbook is ready.
  }
}

function buildPreviewDocument(
  analysis,
  generatedAt,
  excelUrl,
  seatStart = DEFAULT_SEAT_START,
  seatMode = DEFAULT_SEAT_MODE,
  stageSeatStarts = null,
) {
  const seatNumbers = seatNumberSequence(analysis.records, seatStart, seatMode, stageSeatStarts);
  const previewStyles = new URL("./assets/css/preview.css?v=1.40.0", window.location.href).href;
  const logoSvg = [
    '<svg viewBox="0 0 48 48" role="img" aria-hidden="true">',
    '<rect width="48" height="48" rx="14" fill="#ddf29a"/>',
    '<path d="M14 10h13l7 7v20H14z" fill="#103c2f"/>',
    '<path d="M27 10v7h7" fill="none" stroke="#f3e2ba" stroke-width="2.4" stroke-linejoin="round"/>',
    '<path d="M19 23h10M19 28h7" fill="none" stroke="#f9f4e7" stroke-width="2.2" stroke-linecap="round"/>',
    '<circle cx="34" cy="34" r="8.5" fill="#d8a54a" stroke="#103c2f" stroke-width="2.5"/>',
    '<path d="m30 34 2.8 2.8 4.8-5.6" fill="none" stroke="#103c2f" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"/>',
    "</svg>",
  ].join("");
  const downloadIcon =
    '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v12m0 0 4.5-4.5M12 16l-4.5-4.5"/><path d="M5 19.5h14"/></svg>';
  const lockIcon =
    '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V8a4 4 0 0 1 8 0v3M12 15v2"/></svg>';
  const alertIcon =
    '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4 3.5 19h17z"/><path d="M12 9v5m0 3h.01"/></svg>';
  const checkIcon = '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 4 4L19 6"/></svg>';

  const stageClass = (stageName) =>
    stageName === STAGE_ORDER[1] ? "class-pill class-pill--second" : stageName === STAGE_ORDER[2] ? "class-pill class-pill--third" : "class-pill";

  const rowsHtml = analysis.records
    .map((record, index) => {
      return [
        "<tr>",
        `<td>${escapeHtml(record.studentId)}</td>`,
        `<td>${escapeHtml(record.name)}</td>`,
        `<td><span class="${stageClass(record.stageName)}">${escapeHtml(record.classLabel)}</span></td>`,
        `<td>${seatNumbers[index]}</td>`,
        "</tr>",
      ].join("");
    })
    .join("");

  const stageChips = analysis.stats.stageDistribution
    .map(
      (stage) =>
        `<span class="preview-stage-chip">${escapeHtml(stage.name)} <strong>${formatNumber(stage.count)}</strong></span>`,
    )
    .join("");

  const warningCount = analysis.warnings.length;
  const warningNote =
    warningCount > 0
      ? `<div class="preview-note">${alertIcon}<span>توجد <strong>${formatNumber(
          warningCount,
        )}</strong> ملاحظة بيانات محفوظة في تقرير صفحة التحويل. لم نعدّل هذه القيم تلقائيًا؛ راجعها هناك إن أردت.</span></div>`
      : "";

  return [
    "<!doctype html>",
    '<html lang="ar" dir="rtl">',
    "<head>",
    '<meta charset="utf-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    '<meta name="color-scheme" content="light">',
    '<meta name="robots" content="noindex, nofollow">',
    `<title>معاينة ${escapeHtml(OUTPUT_FILENAME)} — مساند ريمارك omr</title>`,
    `<link rel="stylesheet" href="${escapeHtml(previewStyles)}">`,
    "</head>",
    "<body>",
    '<header class="preview-top">',
    '<div class="preview-top__inner">',
    '<div class="preview-brand">',
    `<span class="preview-brand__mark">${logoSvg}</span>`,
    '<span class="preview-brand__text"><span class="preview-brand__name">مساند ريمارك omr</span><span class="preview-brand__tag">من نور إلى ريمارك · معاينة القاعدة</span></span>',
    "</div>",
    '<div class="preview-top__actions">',
    `<span class="preview-local">${lockIcon} معالجة محلية · لا تُرفع بياناتك</span>`,
    `<a class="preview-download" href="${escapeHtml(excelUrl)}" download="${escapeHtml(OUTPUT_FILENAME)}">${downloadIcon} تنزيل ملف Excel</a>`,
    "</div>",
    "</div>",
    "</header>",
    '<main class="preview-main">',
    '<section class="preview-hero">',
    '<div class="preview-hero__copy">',
    '<p class="preview-eyebrow"><span class="preview-eyebrow__dot"></span> معاينة محلية · جاهزة للتصدير</p>',
    '<h1>قاعدة التصحيح الآلي</h1>',
    `<p>هذه معاينة للصفوف التي ستظهر في ملف Excel. الملف نفسه محفوظ في التنزيلات باسم «${escapeHtml(
      OUTPUT_FILENAME,
    )}»، ويمكنك تنزيل نسخة أخرى من الزر أعلى الصفحة.</p>`,
    "</div>",
    '<div class="preview-stats" aria-label="ملخص القاعدة">',
    `<div class="preview-stat"><strong>${formatNumber(analysis.stats.total)}</strong><span>سجل طالب</span></div>`,
    `<div class="preview-stat"><strong>${formatNumber(analysis.stats.classes)}</strong><span>شعبة دراسية</span></div>`,
    `<div class="preview-stat"><strong>${formatNumber(analysis.stats.stages)}</strong><span>مراحل دراسية</span></div>`,
    "</div>",
    "</section>",
    '<section class="preview-cols" aria-label="ترتيب الأعمدة">',
    '<div class="preview-cols__order"><strong>ترتيب الأعمدة من اليمين:</strong><span class="preview-col-chip">رقم الطالب</span><span aria-hidden="true">←</span><span class="preview-col-chip">الاسم</span><span aria-hidden="true">←</span><span class="preview-col-chip">الصف</span><span aria-hidden="true">←</span><span class="preview-col-chip">رقم الجلوس</span></div>',
    `<span class="preview-cols__file">${lockIcon} ${escapeHtml(OUTPUT_FILENAME)} · ${escapeHtml(
      formatDateTimeLong(generatedAt),
    )}</span>`,
    "</section>",
    warningNote,
    '<section class="preview-card" aria-labelledby="previewListTitle">',
    '<div class="preview-card__head">',
    '<div><h2 id="previewListTitle">قائمة الطلاب بعد التحويل</h2><p>مرتبة كما وردت في ملف نور، مع الأعمدة الأربعة النهائية فقط.</p></div>',
    `<div class="preview-stage-chips">${stageChips}</div>`,
    "</div>",
    '<div class="preview-table-wrap">',
    '<table class="preview-table">',
    `<caption class="sr-only">قاعدة التصحيح الآلي — ${formatNumber(analysis.records.length)} سجل طالب</caption>`,
    "<thead><tr><th scope=\"col\">رقم الطالب</th><th scope=\"col\">الاسم</th><th scope=\"col\">الصف</th><th scope=\"col\">رقم الجلوس</th></tr></thead>",
    `<tbody>${rowsHtml}</tbody>`,
    "</table>",
    "</div>",
    "</section>",
    '<footer class="preview-foot">',
    `<span class="preview-foot__brand">${checkIcon} تم التوليد بواسطة مساند ريمارك omr داخل متصفحك.</span>`,
    "<span>هذه صفحة معاينة فقط. للعمل على القاعدة داخل Excel افتح الملف المنزّل. للطباعة استخدم Ctrl+P.</span>",
    "</footer>",
    "</main>",
    "</body>",
    "</html>",
  ].join("");
}

function seatNumberingSummary({ seatStart, seatMode, stageSeatStarts }) {
  if (seatMode === "perStage") {
    const starts = STAGE_ORDER.map(
      (stageName) => `${stageName} ${formatNumber(stageSeatStarts?.[stageName] ?? seatStart ?? DEFAULT_SEAT_START)}`,
    ).join(" · ");
    return `بداية رقم الجلوس لكل مرحلة — ${starts}`;
  }
  return `رقم الجلوس من ${formatNumber(seatStart ?? DEFAULT_SEAT_START)} · متسلسل لكل المدرسة`;
}

function renderResult(analysis, generated) {
  const total = analysis.records.length;
  els.resultMeta.textContent = `${OUTPUT_FILENAME} · ${formatBytes(generated.blob.size)} · ${formatNumber(
    total,
  )} سجلًا · ${seatNumberingSummary(generated)} · ${formatGeneratedTime(generated.generatedAt)}${
    generated.previewBlocked ? " · استخدم زر «فتح المعاينة»" : ""
  }`;
  els.resultBox.hidden = false;
  els.resultBox.focus({ preventScroll: true });
}

async function handleStageDownload(stageName, button) {
  if (state.generating || state.reading || !state.analysis?.canGenerate) return;
  const numbering = readSeatNumbering();
  if (!numbering) {
    refreshPreviewSeatNumbers();
    showToast(els.seatStartError.textContent, 4200);
    focusSeatStartField();
    return;
  }
  const { seatStart, seatMode, stageSeatStarts } = numbering;
  const analysis = state.analysis;
  const count = analysis.records.filter((record) => record.stageName === stageName).length;
  if (!count) {
    showToast("لا يوجد طلاب في هذه المرحلة.", 3500);
    return;
  }

  state.generating = true;
  setWorkspaceBusy(true);
  els.generateBtn.disabled = true;
  els.generateAllStagesBtn.disabled = true;
  setStageDownloadButtonsDisabled(true);
  button.classList.add("is-busy");
  const label = button.querySelector("span:last-child");
  label.textContent = "جارٍ التوليد…";
  announce(`جارٍ توليد قاعدة ${stageName}.`);
  await nextPaint();

  try {
    const bytes = await buildStageWorkbook(analysis.records, window.ExcelJS, stageName, {
      seatStart,
      seatMode,
      stageSeatStarts,
    });
    const blob = new Blob([bytes], { type: XLSX_MIME });
    const url = URL.createObjectURL(blob);
    state.objectUrls.add(url);
    const fileName = stageOutputFileName(stageName);
    triggerDownload(url, fileName);
    setStepper("done");
    showToast(`تم توليد قاعدة ${stageName} (${studentCountPhrase(count)}) وبدأ تنزيلها.`, 4300);
    announce(`تم توليد ${fileName} وتنزيله.`);
  } catch (error) {
    console.error("Could not build the stage correction workbook:", error);
    showToast(`تعذّر توليد قاعدة ${stageName}. حاول مرة أخرى.`, 4200);
    announce(`تعذّر توليد قاعدة ${stageName}.`);
  } finally {
    state.generating = false;
    setWorkspaceBusy(false);
    els.generateBtn.disabled = !analysis.canGenerate;
    els.generateAllStagesBtn.disabled = !analysis.canGenerate;
    setStageDownloadButtonsDisabled(false);
    button.classList.remove("is-busy");
    label.textContent = `توليد ${stageName}`;
  }
}

async function generateAllStagesFile() {
  if (state.generating || state.reading || !state.analysis?.canGenerate) return;
  const numbering = readSeatNumbering();
  if (!numbering) {
    refreshPreviewSeatNumbers();
    showToast(els.seatStartError.textContent, 4200);
    focusSeatStartField();
    return;
  }
  const { seatStart, seatMode, stageSeatStarts } = numbering;

  state.generating = true;
  const analysis = state.analysis;

  if (els.blockingBox.dataset.kind === "generation") hideBlockingBox();
  els.generateCard.classList.remove("is-busy");
  els.generateBtn.disabled = true;
  els.generateAllStagesBtn.disabled = true;
  setStageDownloadButtonsDisabled(true);
  els.generateAllStagesBtn.classList.add("is-busy");
  els.generateAllStagesText.textContent = "جارٍ تجهيز 3 شيتات…";
  els.resultBox.hidden = true;
  setWorkspaceBusy(true);
  announce("جارٍ توليد قاعدة التصحيح الآلي لكل المراحل بثلاثة شيتات.");
  await nextPaint();

  let succeeded = false;
  try {
    const bytes = await buildAllStagesWorkbook(analysis.records, window.ExcelJS, {
      seatStart,
      seatMode,
      stageSeatStarts,
    });
    const blob = new Blob([bytes], { type: XLSX_MIME });
    const url = URL.createObjectURL(blob);
    state.objectUrls.add(url);
    triggerDownload(url, OUTPUT_ALL_STAGES_FILENAME);
    setStepper("done");
    succeeded = true;

    const stageSummary = STAGE_SHEET_DEFINITIONS.map((definition) => {
      const count = analysis.records.filter((record) => record.stageName === definition.stageName).length;
      return `${definition.sheetName} (${formatNumber(count)})`;
    }).join(" · ");
    showToast("تم توليد القاعدة لكل المرحلة: 3 شيتات — الصف الأول والثاني والثالث.", 4600);
    announce(`تم توليد ${OUTPUT_ALL_STAGES_FILENAME} وتنزيله. الشيتات: ${stageSummary}.`);
  } catch (error) {
    console.error("Could not build the all-stages correction workbook:", error);
    showGenerationError("حدث خطأ أثناء إنشاء قاعدة المراحل. حاول مرة أخرى.");
    showToast("تعذّر توليد القاعدة لكل المرحلة. حاول مرة أخرى.", 4400);
    announce("تعذّر توليد القاعدة لكل المرحلة. حاول مرة أخرى.");
  } finally {
    state.generating = false;
    setWorkspaceBusy(false);
    els.generateAllStagesBtn.classList.remove("is-busy");
    els.generateAllStagesBtn.disabled = !analysis.canGenerate;
    els.generateBtn.disabled = !analysis.canGenerate;
    setStageDownloadButtonsDisabled(false);
    els.generateCard.classList.remove("is-busy");
    els.generateAllStagesText.textContent = "توليد قاعدة لكل المرحلة";
    els.generateBtnText.textContent = state.generated ? "إعادة توليد القاعدة الشاملة" : "توليد القاعدة الشاملة";
    if (!succeeded && state.generated) setStepper("done");
  }
}

async function generateCorrectionFile() {
  if (state.generating || state.reading || !state.analysis?.canGenerate) return;
  const numbering = readSeatNumbering();
  if (!numbering) {
    refreshPreviewSeatNumbers();
    showToast(els.seatStartError.textContent, 4200);
    focusSeatStartField();
    return;
  }
  const { seatStart, seatMode, stageSeatStarts } = numbering;

  state.generating = true;
  const analysis = state.analysis;

  // Open the tab synchronously, before any await, so popup blockers treat it
  // as part of the user's click. It receives the real preview once ready.
  let previewWindow = null;
  try {
    previewWindow = window.open("", "_blank");
  } catch {
    previewWindow = null;
  }
  writePreviewPlaceholder(previewWindow);

  if (els.blockingBox.dataset.kind === "generation") hideBlockingBox();
  els.generateCard.classList.add("is-busy");
  els.generateBtn.disabled = true;
  els.generateAllStagesBtn.disabled = true;
  setStageDownloadButtonsDisabled(true);
  els.generateBtnText.textContent = "جارٍ تجهيز الملف…";
  els.resultBox.hidden = true;
  setWorkspaceBusy(true);
  setStepper(3);
  announce("جارٍ توليد ملف قاعدة التصحيح الآلي.");
  await nextPaint();

  let succeeded = false;
  try {
    const bytes = await buildCorrectionWorkbook(analysis.records, window.ExcelJS, {
      seatStart,
      seatMode,
      stageSeatStarts,
    });
    const blob = new Blob([bytes], { type: XLSX_MIME });
    const generatedAt = new Date();

    const excelUrl = URL.createObjectURL(blob);
    state.objectUrls.add(excelUrl);
    const previewHtml = buildPreviewDocument(analysis, generatedAt, excelUrl, seatStart, seatMode, stageSeatStarts);
    const previewUrl = URL.createObjectURL(new Blob([previewHtml], { type: "text/html;charset=utf-8" }));
    state.objectUrls.add(previewUrl);

    const generated = {
      blob,
      excelUrl,
      previewUrl,
      generatedAt,
      seatStart,
      seatMode,
      stageSeatStarts: { ...stageSeatStarts },
      fileName: OUTPUT_FILENAME,
      previewBlocked: !previewWindow || previewWindow.closed,
    };
    state.generated = generated;

    // 1) Start the download immediately.
    triggerDownload(excelUrl, OUTPUT_FILENAME);

    // 2) Open the formatted preview in the new tab. A web page cannot launch
    //    desktop Excel directly; this is the browser-safe equivalent.
    if (previewWindow && !previewWindow.closed) {
      try {
        previewWindow.location.replace(previewUrl);
        generated.previewBlocked = false;
      } catch {
        generated.previewBlocked = true;
        try {
          previewWindow.close();
        } catch {
          /* ignore */
        }
      }
    }

    renderResult(analysis, generated);
    setStepper("done");
    succeeded = true;
    const toastMessage = generated.previewBlocked
      ? "تم تجهيز القاعدة وبدأ تنزيلها. استخدم زر «فتح المعاينة» لرؤيتها."
      : "تم تجهيز القاعدة، وبدأ التنزيل، وفُتحت المعاينة.";
    showToast(toastMessage, 3800);
    announce(
      `تم توليد ${OUTPUT_FILENAME} وبدأ تنزيله. ${generated.previewBlocked ? "تعذّر فتح المعاينة تلقائيًا، استخدم زر فتح المعاينة." : "تم فتح المعاينة في تبويب جديد."}`,
    );
  } catch (error) {
    console.error("Noor conversion failed while generating the workbook:", error);
    if (previewWindow && !previewWindow.closed) {
      try {
        previewWindow.close();
      } catch {
        /* ignore */
      }
    }
    showGenerationError("حدث خطأ أثناء إنشاء ملف Excel. حاول مرة أخرى.");
    showToast("تعذّر توليد الملف. حاول مرة أخرى.", 4200);
    announce("تعذّر توليد الملف. حاول مرة أخرى.");
  } finally {
    state.generating = false;
    setWorkspaceBusy(false);
    els.generateCard.classList.remove("is-busy");
    els.generateBtn.disabled = !analysis.canGenerate;
    els.generateAllStagesBtn.disabled = !analysis.canGenerate;
    setStageDownloadButtonsDisabled(false);
    els.generateAllStagesBtn.classList.remove("is-busy");
    els.generateBtnText.textContent = succeeded ? "إعادة توليد القاعدة الشاملة" : "توليد القاعدة الشاملة";
    els.generateAllStagesText.textContent = "توليد قاعدة لكل المرحلة";
    if (!succeeded) setStepper(2);
  }
}

function downloadAgain() {
  if (!state.generated?.excelUrl) return;
  triggerDownload(state.generated.excelUrl, OUTPUT_FILENAME);
  showToast("بدأ تنزيل ملف قاعدة التصحيح الآلي مرة أخرى.");
}

function openGeneratedPreview() {
  if (!state.generated?.previewUrl) return;
  const previewWindow = window.open(state.generated.previewUrl, "_blank");
  if (!previewWindow) {
    showToast("لم يسمح المتصفح بفتح تبويب جديد. اسمح بالنوافذ المنبثقة ثم أعد المحاولة.", 4500);
  }
}

/* --------------------------------------------------------------------------
   Observation sheets (كشوف الرصد)
   -------------------------------------------------------------------------- */

function studentCountPhrase(count) {
  if (count === 1) return "طالب واحد";
  if (count === 2) return "طالبان";
  if (count >= 3 && count <= 10) return `${formatNumber(count)} طلاب`;
  return `${formatNumber(count)} طالبًا`;
}

function pagesCountPhrase(count) {
  if (count === 1) return "صفحة واحدة";
  if (count === 2) return "صفحتان";
  if (count >= 3 && count <= 10) return `${formatNumber(count)} صفحات`;
  return `${formatNumber(count)} صفحة`;
}

function refreshObservationYear() {
  const year = hijriYearFor(new Date());
  els.observationYearText.textContent = `العام الدراسي / ${year}هـ`;
  return year;
}

function getObservationLogo() {
  if (state.reportLogo?.complete) return Promise.resolve(state.reportLogo);
  if (!state.reportLogoPromise) {
    state.reportLogoPromise = loadImageAsset(OBSERVATION_LOGO_URL)
      .then((image) => {
        state.reportLogo = image;
        return image;
      })
      .catch((error) => {
        state.reportLogoPromise = null;
        throw error;
      });
  }
  return state.reportLogoPromise;
}

function observationSubjectValue() {
  return els.observationSubject.value;
}

function observationSubjectDocumentValue(subject) {
  return subject === MANUAL_SUBJECT_VALUE ? MANUAL_SUBJECT_DOTS : subject;
}

function observationSubjectName(subject) {
  return subject === MANUAL_SUBJECT_VALUE ? MANUAL_SUBJECT_LABEL : subject;
}

function observationSubjectFileNameValue(subject) {
  return subject === MANUAL_SUBJECT_VALUE ? MANUAL_SUBJECT_FILE_LABEL : subject;
}

function getObservationSelection() {
  const classNumber = els.observationClass.value;
  const stageName = els.observationStage.value;
  return {
    stageName,
    classNumber,
    allStages: stageName === "__all__",
    allClasses: classNumber === "__all__",
    subject: observationSubjectValue(),
    period: els.observationPeriod.value,
  };
}

function fillObservationClasses(preserveSelection = false) {
  const previous = els.observationClass.value;
  const stageName = els.observationStage.value;
  const groups = observationGroupsFor(state.analysis.records, {
    stageName,
    classNumber: "__all__",
  });

  const allOption = document.createElement("option");
  allOption.value = "__all__";
  allOption.textContent = "الكل";
  const options = [allOption];
  const seenClassNumbers = new Set();
  for (const group of groups) {
    if (stageName === "__all__") {
      if (seenClassNumbers.has(group.classNumber)) continue;
      seenClassNumbers.add(group.classNumber);
    }
    const option = document.createElement("option");
    option.value = group.classNumber;
    option.textContent = stageName === "__all__" ? `الفصل ${group.classNumber}` : group.classLabel;
    options.push(option);
  }
  if (!groups.length) {
    const emptyOption = document.createElement("option");
    emptyOption.value = "";
    emptyOption.textContent = "لا توجد فصول في هذه المرحلة";
    emptyOption.disabled = true;
    options.push(emptyOption);
  }
  els.observationClass.replaceChildren(...options);
  if (preserveSelection && Array.from(els.observationClass.options).some((option) => option.value === previous)) {
    els.observationClass.value = previous;
  } else {
    els.observationClass.value = "__all__";
  }
}

function fillObservationStages() {
  const stages = state.analysis.stats.stageDistribution.map((stage) => stage.name);
  const allOption = document.createElement("option");
  allOption.value = "__all__";
  allOption.textContent = "الكل";
  const options = [allOption, ...state.analysis.stats.stageDistribution.map((stage) => {
    const option = document.createElement("option");
    option.value = stage.name;
    option.textContent = `${stage.name} — ${studentCountPhrase(stage.count)}`;
    return option;
  })];
  els.observationStage.replaceChildren(...options);
  els.observationStage.value = stages.length ? "__all__" : "";
  els.observationStage.disabled = stages.length === 0;
  fillObservationClasses(false);
}

function observationPrintLabel(selection) {
  if (!selection.allClasses) return "طباعة الكشوف المحددة";
  return selection.allStages ? "طباعة جميع كشوف المراحل" : "طباعة جميع كشوف صفوف المرحلة";
}

function updateObservationButtonState() {
  if (!els.observationBuilder || els.observationBuilder.hidden) {
    els.observationDownloadBtn.disabled = true;
    els.rollCallDownloadBtn.disabled = true;
    els.observationPrintBtn.disabled = true;
    return;
  }
  const selection = getObservationSelection();
  const groups = observationGroupsFor(state.analysis.records, {
    stageName: selection.stageName,
    classNumber: selection.classNumber,
  });
  const hasGroups = groups.some((group) => group.students.length > 0);
  const hasPdfEngine = Boolean(window.jspdf?.jsPDF);
  const hasSchoolName = Boolean(state.analysis?.meta?.schoolName);
  const canUseSheets = Boolean(selection.subject && hasSchoolName && state.analysis?.canGenerate);
  const downloadReady = canUseSheets && hasGroups && hasPdfEngine;
  const printReady = canUseSheets && hasGroups;
  const busy = state.reportBusy;
  const downloadBusy = busy && state.reportAction === "download";
  const rollCallBusy = busy && state.reportAction === "rollcall";
  const printBusy = busy && state.reportAction === "print";

  els.observationDownloadBtn.disabled = busy || !downloadReady;
  els.rollCallDownloadBtn.disabled = busy || !downloadReady;
  els.observationPrintBtn.disabled = busy || !printReady;
  els.observationDownloadBtn.classList.toggle("is-busy", downloadBusy);
  els.rollCallDownloadBtn.classList.toggle("is-busy", rollCallBusy);
  els.observationPrintBtn.classList.toggle("is-busy", printBusy);
  els.observationDownloadBtn.setAttribute("aria-busy", downloadBusy ? "true" : "false");
  els.rollCallDownloadBtn.setAttribute("aria-busy", rollCallBusy ? "true" : "false");
  els.observationPrintBtn.setAttribute("aria-busy", printBusy ? "true" : "false");
  if (busy) return;

  els.observationDownloadText.textContent = "تنزيل كشوف الرصد";
  els.rollCallDownloadText.textContent = "تنزيل كشوف المناداة";
  els.observationPrintText.textContent = observationPrintLabel(selection);
  els.observationPrintBtn.title = selection.allStages
    ? "يطبع كشوف جميع المراحل المختارة بالمادة والفترة الحاليتين."
    : selection.allClasses
      ? "يطبع كشوف جميع فصول المرحلة المختارة بالمادة والفترة الحاليتين."
      : "يطبع الكشوف المحددة بالمادة والفترة الحاليتين.";

  let note;
  if (!selection.subject) {
    note = "اختر المادة أولًا لتفعيل التنزيل والطباعة.";
  } else if (!hasGroups) {
    note = "اختر الفصل أولًا لتفعيل التنزيل.";
  } else if (!hasPdfEngine) {
    note = "تعذّر تحميل مولّد ملفات PDF للتنزيل؛ يبقى بإمكانك طباعة الكشوف.";
  } else if (selection.allClasses && selection.allStages) {
    note = `سيُنزّل ملف PDF واحد يضم ${pagesCountPhrase(groups.length)} لجميع فصول المراحل، مرتبة حسب القاعدة.`;
  } else if (selection.allStages) {
    note = `سيُنزّل ملف PDF واحد يضم ${pagesCountPhrase(groups.length)} للفصل ${selection.classNumber} في جميع المراحل.`;
  } else if (selection.allClasses) {
    note = `سيُنزّل ملف PDF واحد يضم ${pagesCountPhrase(groups.length)} لجميع فصول المرحلة، مرتبة حسب القاعدة.`;
  } else {
    note = "سيُنزّل كشف الرصد بصيغة PDF جاهز للطباعة.";
  }
  els.observationDownloadBtn.title = !downloadReady
    ? hasPdfEngine
      ? "اختر المادة والفصل أولًا."
      : "مولّد PDF غير متاح."
    : "";
  els.rollCallDownloadBtn.title = !downloadReady
    ? "اختر المادة والفصل أولًا."
    : "كشوف المناداة: مسلسل، اسم الطالب، رقم الجلوس، التوقيع، ملاحظات، مع اسم الملاحظ والتوقيع مرتين في الأسفل.";
  els.observationButtonNote.textContent = note;
}

function refreshObservationPreviewAndButton() {
  if (els.observationBuilder.hidden || !state.analysis) return;
  const year = refreshObservationYear();
  const selection = getObservationSelection();
  const groups = observationGroupsFor(state.analysis.records, {
    stageName: selection.stageName,
    classNumber: selection.classNumber,
  });
  const pages = paginateObservationGroups(groups);

  if (pages.length) {
    const first = pages[0];
    drawObservationPage(els.observationPreview, first, {
      schoolName: state.analysis.meta.schoolName,
      subject: observationSubjectDocumentValue(selection.subject) || MANUAL_SUBJECT_DOTS,
      period: selection.period,
      academicYear: year,
      logo: state.reportLogo,
      scale: OBSERVATION_PREVIEW_SCALE,
    });
    els.observationPreview.setAttribute(
      "aria-label",
      `معاينة كشف الرصد — ${first.group.classLabel}${selection.subject ? ` — ${observationSubjectName(selection.subject)}` : ""}`,
    );
    const totalSelected = groups.reduce((sum, group) => sum + group.students.length, 0);
    els.observationPreviewMeta.textContent = selection.allClasses || selection.allStages
      ? `${groups.length === 1 ? "كشف واحد" : `${formatNumber(groups.length)} كشوف`} · ${studentCountPhrase(totalSelected)} · ${pagesCountPhrase(pages.length)}`
      : `${first.group.classLabel} · ${studentCountPhrase(first.group.students.length)}`;
  } else {
    els.observationPreviewMeta.textContent = "اختر الفصل لعرض المعاينة";
  }
  updateObservationButtonState();
}

function updateObservationReportUI() {
  refreshObservationYear();
  const analysis = state.analysis;
  const eligible = Boolean(analysis && analysis.canGenerate && analysis.meta?.schoolName);

  if (!analysis) {
    els.observationEmpty.hidden = false;
    els.observationBlocked.hidden = true;
    els.observationBuilder.hidden = true;
    els.observationPanel.dataset.state = "locked";
    els.reportResult.hidden = true;
    els.observationDownloadBtn.disabled = true;
    els.rollCallDownloadBtn.disabled = true;
    els.observationPrintBtn.disabled = true;
    return;
  }

  els.observationEmpty.hidden = true;
  if (!eligible) {
    els.observationBlocked.hidden = false;
    els.observationBuilder.hidden = true;
    els.observationPanel.dataset.state = "blocked";
    els.reportResult.hidden = true;
    els.observationDownloadBtn.disabled = true;
    els.rollCallDownloadBtn.disabled = true;
    els.observationPrintBtn.disabled = true;
    if (!analysis.meta?.schoolName) {
      els.observationBlockedTitle.textContent = "اسم المدرسة غير موجود";
      els.observationBlockedText.textContent =
        "لم نعثر على اسم المدرسة في الورقة الأولى من الملف. تحقّق من التصدير ثم ارفع القاعدة مرة أخرى لتظهر كشوف الرصد.";
    } else {
      els.observationBlockedTitle.textContent = "أكمل مراجعة البيانات أولًا";
      els.observationBlockedText.textContent =
        "توجد ملاحظات تمنع توليد القاعدة. أصلحها وارفع الملف مرة أخرى، ثم ستتاح كشوف الرصد.";
    }
    return;
  }

  els.observationBlocked.hidden = true;
  els.observationBuilder.hidden = false;
  els.observationPanel.dataset.state = "ready";
  fillObservationStages();
  els.observationSubject.value = "";
  els.observationPeriod.value = "";
  els.reportResult.hidden = true;
  refreshObservationPreviewAndButton();
}

function onObservationSelectionChange() {
  els.reportResult.hidden = true;
  refreshObservationPreviewAndButton();
}

async function handleObservationDownload(event) {
  event?.preventDefault();
  if (state.reportBusy || !state.analysis?.canGenerate || !state.analysis.meta?.schoolName) return;

  const selection = getObservationSelection();
  if (!selection.subject) {
    showToast("اختر المادة أولًا لإعداد كشف الرصد.", 3200);
    els.observationSubject.focus();
    return;
  }
  const groups = observationGroupsFor(state.analysis.records, {
    stageName: selection.stageName,
    classNumber: selection.classNumber,
  });
  if (!groups.length) {
    showToast("اختر الفصل أولًا لإعداد كشف الرصد.", 3200);
    els.observationClass.focus();
    return;
  }
  const isBundle = selection.allClasses || selection.allStages || groups.length > 1;
  const jsPDFClass = window.jspdf?.jsPDF;
  if (!jsPDFClass) {
    showToast("تعذّر تحميل مولّد ملفات PDF. أعد تحميل الصفحة ثم حاول مرة أخرى.", 4200);
    return;
  }

  state.reportBusy = true;
  state.reportAction = "download";
  els.reportResult.hidden = true;
  els.changeFileBtn.disabled = true;
  els.removeFileBtn.disabled = true;
  updateObservationButtonState();
  const pages = paginateObservationGroups(groups);
  els.observationDownloadText.textContent =
    pages.length > 1 ? `جارٍ تجهيز الصفحة 1 من ${formatNumber(pages.length)}…` : "جارٍ تجهيز كشف الرصد…";
  announce(isBundle ? "جارٍ تجهيز كشوف الرصد." : "جارٍ تجهيز كشف الرصد.");
  await nextPaint();

  try {
    const logo = await getObservationLogo();
    const academicYear = hijriYearFor(new Date());
    const fileName = observationFileName({
      stageName: selection.stageName,
      classLabel: groups[0].classLabel,
      classNumber: selection.classNumber,
      subject: observationSubjectFileNameValue(selection.subject),
      allClasses: selection.allClasses,
      allStages: selection.allStages,
    });
    const blob = await createObservationPdf({
      groups,
      schoolName: state.analysis.meta.schoolName,
      subject: observationSubjectDocumentValue(selection.subject),
      subjectLabel: observationSubjectName(selection.subject),
      period: selection.period,
      academicYear,
      logo,
      jsPDF: jsPDFClass,
      onProgress: (done, total) => {
        els.observationDownloadText.textContent =
          total > 1 ? `جارٍ تجهيز الصفحة ${formatNumber(done)} من ${formatNumber(total)}…` : "جارٍ تجهيز كشف الرصد…";
      },
    });

    const url = URL.createObjectURL(blob);
    state.objectUrls.add(url);
    triggerDownload(url, fileName);

    const totalStudents = groups.reduce((sum, group) => sum + group.students.length, 0);
    els.reportResultTitle.textContent = isBundle ? "تم تنزيل كشوف الرصد" : "تم تنزيل كشف الرصد";
    els.reportResultMeta.textContent = `${fileName} · ${studentCountPhrase(totalStudents)} · ${pagesCountPhrase(
      pages.length,
    )} · ${formatBytes(blob.size)}`;
    els.reportResult.hidden = false;
    showToast(isBundle ? "بدأ تنزيل كشوف الرصد." : "بدأ تنزيل كشف الرصد.", 3600);
    announce(
      `تم تجهيز ${isBundle ? "كشوف الرصد" : "كشف الرصد"} وبدأ تنزيله. ${
        isBundle ? formatNumber(groups.length) + " كشفًا" : groups[0].classLabel
      }.`,
    );
  } catch (error) {
    console.error("Could not create observation sheet PDF:", error);
    showToast("تعذّر تجهيز كشف الرصد. حاول مرة أخرى.", 4400);
    announce("تعذّر تجهيز كشف الرصد. حاول مرة أخرى.");
  } finally {
    state.reportBusy = false;
    state.reportAction = null;
    els.changeFileBtn.disabled = false;
    els.removeFileBtn.disabled = false;
    updateObservationButtonState();
  }
}

async function handleRollCallDownload() {
  if (state.reportBusy || !state.analysis?.canGenerate || !state.analysis.meta?.schoolName) return;

  const selection = getObservationSelection();
  if (!selection.subject) {
    showToast("اختر المادة أولًا لإعداد كشوف المناداة.", 3200);
    els.observationSubject.focus();
    return;
  }
  const groups = observationGroupsFor(state.analysis.records, {
    stageName: selection.stageName,
    classNumber: selection.classNumber,
  });
  if (!groups.length) {
    showToast("اختر الفصل أولًا لإعداد كشوف المناداة.", 3200);
    els.observationClass.focus();
    return;
  }
  const jsPDFClass = window.jspdf?.jsPDF;
  if (!jsPDFClass) {
    showToast("تعذّر تحميل مولّد ملفات PDF. أعد تحميل الصفحة ثم حاول مرة أخرى.", 4200);
    return;
  }
  const numbering = readSeatNumbering();
  if (!numbering) {
    showToast(els.seatStartError.textContent || "صحّح بداية رقم الجلوس أولًا.", 4200);
    focusSeatStartField();
    return;
  }

  const seatNumbers = seatNumberSequence(
    state.analysis.records,
    numbering.seatStart,
    numbering.seatMode,
    numbering.stageSeatStarts,
  );
  const seatByRecord = new Map(state.analysis.records.map((record, index) => [record, seatNumbers[index]]));
  const rollCallGroups = groups.map((group) => ({
    ...group,
    students: group.students.map((student) => ({ ...student, seatNumber: seatByRecord.get(student) })),
  }));
  const isBundle = selection.allClasses || selection.allStages || rollCallGroups.length > 1;
  const pages = paginateObservationGroups(rollCallGroups);

  state.reportBusy = true;
  state.reportAction = "rollcall";
  els.reportResult.hidden = true;
  els.changeFileBtn.disabled = true;
  els.removeFileBtn.disabled = true;
  updateObservationButtonState();
  els.rollCallDownloadText.textContent =
    pages.length > 1 ? `جارٍ تجهيز الصفحة 1 من ${formatNumber(pages.length)}…` : "جارٍ تجهيز كشف المناداة…";
  announce(isBundle ? "جارٍ تجهيز كشوف المناداة." : "جارٍ تجهيز كشف المناداة.");
  await nextPaint();

  try {
    const logo = await getObservationLogo();
    const academicYear = hijriYearFor(new Date());
    const fileName = rollCallFileName({
      stageName: selection.stageName,
      classLabel: groups[0].classLabel,
      classNumber: selection.classNumber,
      subject: observationSubjectFileNameValue(selection.subject),
      allClasses: selection.allClasses,
      allStages: selection.allStages,
    });
    const blob = await createRollCallPdf({
      groups: rollCallGroups,
      schoolName: state.analysis.meta.schoolName,
      subject: observationSubjectDocumentValue(selection.subject),
      subjectLabel: observationSubjectName(selection.subject),
      period: selection.period,
      academicYear,
      logo,
      jsPDF: jsPDFClass,
      onProgress: (done, total) => {
        els.rollCallDownloadText.textContent =
          total > 1 ? `جارٍ تجهيز الصفحة ${formatNumber(done)} من ${formatNumber(total)}…` : "جارٍ تجهيز كشف المناداة…";
      },
    });

    const url = URL.createObjectURL(blob);
    state.objectUrls.add(url);
    triggerDownload(url, fileName);

    const totalStudents = rollCallGroups.reduce((sum, group) => sum + group.students.length, 0);
    els.reportResultTitle.textContent = isBundle ? "تم تنزيل كشوف المناداة" : "تم تنزيل كشف المناداة";
    els.reportResultMeta.textContent = `${fileName} · ${studentCountPhrase(totalStudents)} · ${pagesCountPhrase(
      pages.length,
    )} · ${formatBytes(blob.size)}`;
    els.reportResult.hidden = false;
    showToast(isBundle ? "بدأ تنزيل كشوف المناداة." : "بدأ تنزيل كشف المناداة.", 3600);
    announce(
      `تم تجهيز ${isBundle ? "كشوف المناداة" : "كشف المناداة"} وبدأ تنزيله. ${
        isBundle ? formatNumber(rollCallGroups.length) + " كشفًا" : rollCallGroups[0].classLabel
      }.`,
    );
  } catch (error) {
    console.error("Could not create roll-call sheet PDF:", error);
    showToast("تعذّر تجهيز كشوف المناداة. حاول مرة أخرى.", 4400);
    announce("تعذّر تجهيز كشوف المناداة. حاول مرة أخرى.");
  } finally {
    state.reportBusy = false;
    state.reportAction = null;
    els.changeFileBtn.disabled = false;
    els.removeFileBtn.disabled = false;
    updateObservationButtonState();
  }
}

function writePrintPlaceholder(printWindow) {
  if (!printWindow) return;
  try {
    printWindow.document.open();
    printWindow.document.write(
      [
        '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8">',
        "<title>جارٍ تجهيز نسخة الطباعة…</title></head>",
        '<body style="margin:0;min-height:100vh;display:grid;place-items:center;background:#f4efe4;color:#103c2f;font:600 18px Tahoma,Arial,sans-serif">',
        "<p>جارٍ تجهيز كشوف الرصد للطباعة…</p>",
        "</body></html>",
      ].join(""),
    );
    printWindow.document.close();
  } catch {
    // The real print document is written as soon as it is ready.
  }
}

async function waitForPrintImages(printWindow) {
  const images = Array.from(printWindow.document.images || []);
  await Promise.all(
    images.map((image) => {
      if (image.complete) {
        return typeof image.decode === "function" ? image.decode().catch(() => {}) : Promise.resolve();
      }
      return new Promise((resolve) => {
        image.addEventListener("load", resolve, { once: true });
        image.addEventListener("error", resolve, { once: true });
      });
    }),
  );
  await new Promise((resolve) => window.setTimeout(resolve, 80));
}

async function handleObservationPrint() {
  if (state.reportBusy || !state.analysis?.canGenerate || !state.analysis.meta?.schoolName) return;
  const selection = getObservationSelection();
  if (!selection.subject) {
    showToast("اختر المادة أولًا لإعداد كشوف الرصد للطباعة.", 3200);
    els.observationSubject.focus();
    return;
  }
  const groups = observationGroupsFor(state.analysis.records, {
    stageName: selection.stageName,
    classNumber: selection.classNumber,
  });
  if (!groups.length) {
    showToast("اختر الفصل أولًا لإعداد كشوف الرصد للطباعة.", 3200);
    els.observationClass.focus();
    return;
  }
  const scopeLabel = selection.allStages
    ? selection.allClasses
      ? "كل المراحل"
      : `كل المراحل · الفصل ${selection.classNumber}`
    : selection.allClasses
      ? selection.stageName
      : groups[0].classLabel;

  let printWindow = null;
  try {
    printWindow = window.open("", "_blank");
  } catch {
    printWindow = null;
  }
  if (!printWindow || printWindow.closed) {
    showToast("لم يسمح المتصفح بفتح نافذة الطباعة. اسمح بالنوافذ المنبثقة ثم أعد المحاولة.", 4500);
    announce("لم يسمح المتصفح بفتح نافذة الطباعة.");
    return;
  }
  writePrintPlaceholder(printWindow);

  state.reportBusy = true;
  state.reportAction = "print";
  els.reportResult.hidden = true;
  els.changeFileBtn.disabled = true;
  els.removeFileBtn.disabled = true;
  updateObservationButtonState();
  const pages = paginateObservationGroups(groups);
  els.observationPrintText.textContent =
    pages.length > 1 ? `جارٍ تجهيز الصفحة 1 من ${formatNumber(pages.length)}…` : "جارٍ تجهيز نسخة الطباعة…";
  announce("جارٍ تجهيز كشوف الرصد للطباعة.");
  await nextPaint();

  try {
    const logo = await getObservationLogo();
    const academicYear = hijriYearFor(new Date());
    const html = await createObservationPrintDocument({
      groups,
      stageName: scopeLabel,
      schoolName: state.analysis.meta.schoolName,
      subject: observationSubjectDocumentValue(selection.subject),
      subjectLabel: observationSubjectName(selection.subject),
      period: selection.period,
      academicYear,
      logo,
      onProgress: (done, total) => {
        els.observationPrintText.textContent =
          total > 1 ? `جارٍ تجهيز الصفحة ${formatNumber(done)} من ${formatNumber(total)}…` : "جارٍ تجهيز نسخة الطباعة…";
      },
    });
    if (printWindow.closed) throw new Error("Print window was closed");
    printWindow.document.open();
    printWindow.document.write(html);
    printWindow.document.close();
    await waitForPrintImages(printWindow);

    const totalStudents = groups.reduce((sum, group) => sum + group.students.length, 0);
    els.reportResultTitle.textContent = "تم تجهيز نسخة الطباعة";
    els.reportResultMeta.textContent = `${formatNumber(groups.length)} ${
      groups.length === 1 ? "كشف" : "كشوف"
    } · ${scopeLabel} · ${observationSubjectName(selection.subject)} · ${studentCountPhrase(totalStudents)} · ${pagesCountPhrase(pages.length)}`;
    els.reportResult.hidden = false;

    printWindow.focus();
    try {
      printWindow.print();
    } catch {
      // Some browsers expose printing only from the print window itself; it
      // stays open with the ready-to-print sheets.
    }
    showToast(`فُتحت نافذة الطباعة — ${scopeLabel}.`, 4000);
    announce(`تم تجهيز ${formatNumber(groups.length)} ${groups.length === 1 ? "كشف" : "كشوف"} للطباعة في تبويب جديد — ${scopeLabel}.`);
  } catch (error) {
    console.error("Could not prepare observation sheets for printing:", error);
    if (printWindow && !printWindow.closed) {
      try {
        printWindow.close();
      } catch {
        /* ignore */
      }
    }
    showToast("تعذّر تجهيز نسخة الطباعة. حاول مرة أخرى.", 4400);
    announce("تعذّر تجهيز كشوف الرصد للطباعة.");
  } finally {
    state.reportBusy = false;
    state.reportAction = null;
    els.changeFileBtn.disabled = false;
    els.removeFileBtn.disabled = false;
    updateObservationButtonState();
  }
}

/* --------------------------------------------------------------------------
   Student answer sheets
   -------------------------------------------------------------------------- */

function answerSheetVersion() {
  return answerSheetVersionForSubject(els.answerSheetSubject.value);
}

function updateAnswerSheetTemplateHint() {
  const subject = els.answerSheetSubject.value;
  if (!subject) {
    els.answerSheetTemplateHint.textContent = "سيُحدَّد نموذج ورقة الإجابة تلقائيًا عند اختيار المادة.";
    delete els.answerSheetTemplateHint.dataset.version;
    return;
  }
  const version = answerSheetVersion();
  els.answerSheetTemplateHint.textContent =
    version === "en" ? "النموذج المستخدم تلقائيًا: إنجليزي 1448ف1" : "النموذج المستخدم تلقائيًا: جميع المواد 1448هـ";
  els.answerSheetTemplateHint.dataset.version = version;
}

function clearAnswerSheetError() {
  els.answerSheetError.hidden = true;
  els.answerSheetError.textContent = "";
}

function showAnswerSheetError(message) {
  els.answerSheetError.textContent = message;
  els.answerSheetError.hidden = false;
}

function populateAnswerSheetTargets() {
  const stages = state.analysis?.stats?.stageDistribution || [];
  const stageNames = stages.map((stage) => stage.name);
  const previousStage = els.answerSheetStage.value;
  const preferredStage = stageNames.includes(previousStage)
    ? previousStage
    : stageNames.includes(els.observationStage.value)
      ? els.observationStage.value
      : "";

  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "اختر المرحلة…";
  const stageOptions = [placeholder];
  for (const stage of stages) {
    const option = document.createElement("option");
    option.value = stage.name;
    option.textContent = stage.name;
    stageOptions.push(option);
  }
  els.answerSheetStage.replaceChildren(...stageOptions);
  els.answerSheetStage.value = preferredStage;

  const subjectValues = Array.from(els.answerSheetSubject.options)
    .map((option) => option.value)
    .filter(Boolean);
  const previousSubject = els.answerSheetSubject.value;
  els.answerSheetSubject.value = subjectValues.includes(previousSubject)
    ? previousSubject
    : subjectValues.includes(els.observationSubject.value)
      ? els.observationSubject.value
      : "";
  updateAnswerSheetTemplateHint();
}

function openAnswerSheetDialog() {
  if (state.answerSheetBusy) return;
  if (!state.analysis?.canGenerate || !state.analysis.records?.length) {
    showToast("ارفع ملف قاعدة الإرشاد أولًا ثم اختر المرحلة والمادة.", 4200);
    announce("ارفع ملف قاعدة الإرشاد أولًا لإعداد أوراق الإجابات.");
    return;
  }
  if (!state.analysis.meta?.schoolName) {
    showToast("لا يتوفر اسم المدرسة في الورقة الأولى؛ تعذّر تجهيز أوراق الإجابات.", 4600);
    announce("لا يتوفر اسم المدرسة في الورقة الأولى.");
    return;
  }
  if (!readSeatNumbering()) {
    refreshPreviewSeatNumbers();
    showToast(els.seatStartError.textContent, 4200);
    focusSeatStartField();
    return;
  }
  populateAnswerSheetTargets();
  clearAnswerSheetError();
  if (!els.answerSheetDialog.open) els.answerSheetDialog.showModal();
  window.requestAnimationFrame(() => {
    const first = els.answerSheetStage.value
      ? els.answerSheetSubject.value
        ? els.answerSheetGenerateBtn
        : els.answerSheetSubject
      : els.answerSheetStage;
    first.focus({ preventScroll: true });
  });
}

function closeAnswerSheetDialog() {
  if (state.answerSheetBusy) return;
  if (els.answerSheetDialog.open) els.answerSheetDialog.close();
}

async function handleAnswerSheetSubmit(event) {
  event?.preventDefault();
  if (state.answerSheetBusy) return;
  if (!state.analysis?.canGenerate || !state.analysis.records?.length) {
    showAnswerSheetError("ارفع ملف قاعدة الإرشاد أولًا لإعداد أوراق الإجابات.");
    return;
  }
  const schoolName = String(state.analysis.meta?.schoolName ?? "").replace(/\s+/gu, " ").trim();
  if (!schoolName) {
    showAnswerSheetError("اسم المدرسة غير موجود في الورقة الأولى؛ تعذّر تجهيز أوراق الإجابات.");
    return;
  }
  const version = answerSheetVersion();
  const stageName = els.answerSheetStage.value;
  const subject = els.answerSheetSubject.value;
  if (!stageName) {
    showAnswerSheetError("اختر المرحلة أولًا.");
    els.answerSheetStage.focus();
    return;
  }
  if (!subject) {
    showAnswerSheetError("اختر المادة أولًا.");
    els.answerSheetSubject.focus();
    return;
  }
  const numbering = readSeatNumbering();
  if (!numbering) {
    showAnswerSheetError(els.seatStartError.textContent || "صحّح بداية رقم الجلوس أولًا.");
    return;
  }
  const groups = observationGroupsFor(state.analysis.records, { stageName, classNumber: "__all__" });
  const students = groups.flatMap((group) => group.students);
  if (!students.length) {
    showAnswerSheetError("لا يوجد طلاب في المرحلة المختارة.");
    return;
  }
  const seatNumbers = seatNumberSequence(
    state.analysis.records,
    numbering.seatStart,
    numbering.seatMode,
    numbering.stageSeatStarts,
  );
  const answerStudents = students.map((student) => ({
    ...student,
    seatNumber: seatNumbers[state.analysis.records.indexOf(student)],
  }));
  const jsPDFClass = window.jspdf?.jsPDF;
  if (!jsPDFClass) {
    showAnswerSheetError("تعذّر تحميل مولّد ملفات PDF. أعد تحميل الصفحة ثم حاول مرة أخرى.");
    return;
  }

  state.answerSheetBusy = true;
  clearAnswerSheetError();
  const controls = [
    els.answerSheetStage,
    els.answerSheetSubject,
    els.answerSheetCloseBtn,
    els.answerSheetCancelBtn,
    els.answerSheetGenerateBtn,
  ];
  for (const control of controls) control.disabled = true;
  els.answerSheetGenerateBtn.classList.add("is-busy");
  els.answerSheetGenerateText.textContent = "جارٍ تجهيز أوراق الطلاب…";
  announce(`جارٍ تجهيز أوراق إجابات ${formatNumber(students.length)} طالبًا في ${stageName}.`);
  await nextPaint();

  try {
    const result = await createAnswerSheetPdf({
      version,
      students: answerStudents,
      stageName,
      subject,
      schoolName,
      jsPDF: jsPDFClass,
      onProgress: (done, total) => {
        els.answerSheetGenerateText.textContent = `جارٍ تجهيز ${formatNumber(done)} من ${formatNumber(total)}…`;
      },
    });
    const url = URL.createObjectURL(result.blob);
    state.objectUrls.add(url);
    const fileName = answerSheetFileName({ version, stageName, subject });
    triggerDownload(url, fileName);
    showToast(
      `تم توليد أوراق إجابات PDF — ${stageName} (${subject})، ${studentCountPhrase(result.students)}، ولكل طالب ورقة باسمه.`,
      5000,
    );
    announce(
      `تم توليد ${fileName} بصيغة PDF. يحتوي ${result.students} ورقة إجابة، ورقة مستقلة لكل طالب.`,
    );
    if (els.answerSheetDialog.open) els.answerSheetDialog.close();
  } catch (error) {
    console.error("Could not create the student answer sheets:", error);
    showAnswerSheetError("تعذّر تجهيز أوراق الإجابة. تحقّق من القيم وحاول مرة أخرى.");
    showToast("تعذّر تجهيز أوراق الإجابة. حاول مرة أخرى.", 4200);
    announce("تعذّر تجهيز أوراق إجابات الطلاب.");
  } finally {
    state.answerSheetBusy = false;
    for (const control of controls) control.disabled = false;
    els.answerSheetGenerateBtn.classList.remove("is-busy");
    els.answerSheetGenerateText.textContent = "توليد أوراق الإجابة";
  }
}

/* --------------------------------------------------------------------------
   Trial answer sheets (five random student sheets from one class)
   -------------------------------------------------------------------------- */

const TRIAL_ANSWER_BUTTON_TEXT = "توليد خمسة نماذج تجريبية";

function trialAnswerGroups() {
  return observationGroupsFor(state.analysis.records, {
    stageName: "__all__",
    classNumber: "__all__",
  });
}

function updateTrialAnswerTemplateHint() {
  const subject = els.trialAnswerSubject.value;
  if (!subject) {
    els.trialAnswerTemplateHint.textContent = "سيُحدَّد نموذج ورقة الإجابة تلقائيًا عند اختيار المادة.";
    delete els.trialAnswerTemplateHint.dataset.version;
    return;
  }
  const version = answerSheetVersionForSubject(subject);
  els.trialAnswerTemplateHint.textContent =
    version === "en" ? "النموذج المستخدم تلقائيًا: إنجليزي 1448ف1" : "النموذج المستخدم تلقائيًا: جميع المواد 1448هـ";
  els.trialAnswerTemplateHint.dataset.version = version;
}

function updateTrialAnswerSummary() {
  const groups = trialAnswerGroups();
  const selected = groups[Number(els.trialAnswerClass.value)];
  if (!selected) {
    els.trialAnswerSummary.textContent = "اختر الفصل لعرض عدد الأوراق التجريبية.";
    return;
  }
  els.trialAnswerSummary.textContent =
    selected.students.length >= TRIAL_SHEET_COUNT
      ? `سيُولَّد خمس أوراق لأول خمسة طلاب من ${selected.classLabel}.`
      : `عدد طلاب ${selected.classLabel}: ${formatNumber(selected.students.length)} فقط؛ ستُكرَّر أوراقهم بالتناوب لتكتمل خمس أوراق تجريبية.`;
}

function populateTrialAnswerTargets() {
  const groups = trialAnswerGroups();
  const previousClass = els.trialAnswerClass.value;

  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "اختر الفصل…";
  const options = [placeholder];
  const stages = [...new Set(groups.map((group) => group.stageName))];
  for (const stageName of stages) {
    const optgroup = document.createElement("optgroup");
    optgroup.label = stageName;
    groups.forEach((group, index) => {
      if (group.stageName !== stageName) return;
      const option = document.createElement("option");
      option.value = String(index);
      option.textContent = group.classLabel;
      optgroup.append(option);
    });
    options.push(optgroup);
  }
  els.trialAnswerClass.replaceChildren(...options);

  let preferredIndex = -1;
  if (previousClass !== "" && groups[Number(previousClass)]) {
    preferredIndex = Number(previousClass);
  } else if (els.observationStage.value !== "__all__") {
    const observationClass = els.observationClass.value;
    preferredIndex = groups.findIndex(
      (group) =>
        group.stageName === els.observationStage.value &&
        (observationClass === "__all__" || group.classNumber === observationClass),
    );
  }
  els.trialAnswerClass.value = preferredIndex >= 0 ? String(preferredIndex) : "";

  const subjectValues = Array.from(els.trialAnswerSubject.options)
    .map((option) => option.value)
    .filter(Boolean);
  const previousSubject = els.trialAnswerSubject.value;
  els.trialAnswerSubject.value = subjectValues.includes(previousSubject)
    ? previousSubject
    : subjectValues.includes(els.observationSubject.value)
      ? els.observationSubject.value
      : "";
  updateTrialAnswerTemplateHint();
  updateTrialAnswerSummary();
}

function clearTrialAnswerError() {
  els.trialAnswerError.hidden = true;
  els.trialAnswerError.textContent = "";
}

function showTrialAnswerError(message) {
  els.trialAnswerError.textContent = message;
  els.trialAnswerError.hidden = false;
}

function openTrialAnswerDialog() {
  if (state.answerSheetBusy) return;
  if (!state.analysis?.canGenerate || !state.analysis.records?.length) {
    showToast("ارفع ملف قاعدة الإرشاد أولًا ثم اختر الفصل والمادة.", 4200);
    announce("ارفع ملف قاعدة الإرشاد أولًا لإعداد الإجابات التجريبية.");
    return;
  }
  if (!state.analysis.meta?.schoolName) {
    showToast("لا يتوفر اسم المدرسة في الورقة الأولى؛ تعذّر تجهيز الإجابات التجريبية.", 4600);
    announce("لا يتوفر اسم المدرسة في الورقة الأولى.");
    return;
  }
  if (!readSeatNumbering()) {
    refreshPreviewSeatNumbers();
    showToast(els.seatStartError.textContent, 4200);
    focusSeatStartField();
    return;
  }
  populateTrialAnswerTargets();
  clearTrialAnswerError();
  if (!els.trialAnswerDialog.open) els.trialAnswerDialog.showModal();
  window.requestAnimationFrame(() => {
    const first = els.trialAnswerClass.value
      ? els.trialAnswerSubject.value
        ? els.trialAnswerGenerateBtn
        : els.trialAnswerSubject
      : els.trialAnswerClass;
    first.focus({ preventScroll: true });
  });
}

function closeTrialAnswerDialog() {
  if (state.answerSheetBusy) return;
  if (els.trialAnswerDialog.open) els.trialAnswerDialog.close();
}

async function handleTrialAnswerSubmit(event) {
  event?.preventDefault();
  if (state.answerSheetBusy) return;
  if (!state.analysis?.canGenerate || !state.analysis.records?.length) {
    showTrialAnswerError("ارفع ملف قاعدة الإرشاد أولًا لإعداد الإجابات التجريبية.");
    return;
  }
  const schoolName = String(state.analysis.meta?.schoolName ?? "").replace(/\s+/gu, " ").trim();
  if (!schoolName) {
    showTrialAnswerError("اسم المدرسة غير موجود في الورقة الأولى؛ تعذّر تجهيز الإجابات التجريبية.");
    return;
  }
  const groups = trialAnswerGroups();
  const selectedClass = groups[Number(els.trialAnswerClass.value)];
  if (!selectedClass) {
    showTrialAnswerError("اختر الفصل أولًا.");
    els.trialAnswerClass.focus();
    return;
  }
  const subject = els.trialAnswerSubject.value;
  if (!subject) {
    showTrialAnswerError("اختر المادة أولًا.");
    els.trialAnswerSubject.focus();
    return;
  }
  const numbering = readSeatNumbering();
  if (!numbering) {
    showTrialAnswerError(els.seatStartError.textContent || "صحّح بداية رقم الجلوس أولًا.");
    return;
  }
  const jsPDFClass = window.jspdf?.jsPDF;
  if (!jsPDFClass) {
    showTrialAnswerError("تعذّر تحميل مولّد ملفات PDF. أعد تحميل الصفحة ثم حاول مرة أخرى.");
    return;
  }

  const seatNumbers = seatNumberSequence(
    state.analysis.records,
    numbering.seatStart,
    numbering.seatMode,
    numbering.stageSeatStarts,
  );
  const roster = selectedClass.students.map((student) => ({
    ...student,
    seatNumber: seatNumbers[state.analysis.records.indexOf(student)],
  }));
  const trialStudents = trialStudentsForGeneration(roster);
  const version = answerSheetVersionForSubject(subject);

  state.answerSheetBusy = true;
  clearTrialAnswerError();
  const controls = [
    els.trialAnswerClass,
    els.trialAnswerSubject,
    els.trialAnswerCloseBtn,
    els.trialAnswerCancelBtn,
    els.trialAnswerGenerateBtn,
  ];
  for (const control of controls) control.disabled = true;
  els.trialAnswerGenerateBtn.classList.add("is-busy");
  els.trialAnswerGenerateText.textContent = "جارٍ تجهيز الأوراق التجريبية…";
  announce(`جارٍ تجهيز خمس أوراق تجريبية عشوائية من ${selectedClass.classLabel}.`);
  await nextPaint();

  try {
    const result = await createAnswerSheetPdf({
      version,
      students: trialStudents,
      stageName: selectedClass.stageName,
      classLabel: selectedClass.classLabel,
      subject,
      schoolName,
      jsPDF: jsPDFClass,
      trial: true,
      onProgress: (done, total) => {
        els.trialAnswerGenerateText.textContent = `جارٍ تجهيز ${formatNumber(done)} من ${formatNumber(total)}…`;
      },
    });
    const url = URL.createObjectURL(result.blob);
    state.objectUrls.add(url);
    const fileName = trialAnswerSheetFileName({ version, classLabel: selectedClass.classLabel, subject });
    triggerDownload(url, fileName);
    showToast(`تم توليد خمس أوراق تجريبية عشوائية — ${selectedClass.classLabel} (${subject}).`, 5000);
    announce(`تم توليد ${fileName} بخمس أوراق إجابة تجريبية بفقاعات مظللة عشوائيًا.`);
    if (els.trialAnswerDialog.open) els.trialAnswerDialog.close();
  } catch (error) {
    console.error("Could not create the trial answer sheets:", error);
    showTrialAnswerError("تعذّر تجهيز الإجابات التجريبية. تحقّق من القيم وحاول مرة أخرى.");
    showToast("تعذّر تجهيز الإجابات التجريبية. حاول مرة أخرى.", 4200);
    announce("تعذّر تجهيز الإجابات التجريبية.");
  } finally {
    state.answerSheetBusy = false;
    for (const control of controls) control.disabled = false;
    els.trialAnswerGenerateBtn.classList.remove("is-busy");
    els.trialAnswerGenerateText.textContent = TRIAL_ANSWER_BUTTON_TEXT;
  }
}

/* --------------------------------------------------------------------------
   Events
   -------------------------------------------------------------------------- */

function boot() {
  els.year.textContent = String(new Date().getFullYear());
  els.reviewTitle.setAttribute("tabindex", "-1");
  updateObservationReportUI();

  if (!window.XLSX || !window.ExcelJS) {
    showFileError(
      "تعذّر تحميل مكوّنات الأداة",
      "لم تكتمل ملفات المعالجة. أعد تحميل الصفحة ثم حاول مرة أخرى.",
      ["إن استمرت المشكلة فتحقق من اتصالك بالإنترنت أثناء تحميل الصفحة."],
    );
    return;
  }

  els.dropzone.addEventListener("click", () => {
    if (!state.reading && !state.generating) els.fileInput.click();
  });

  els.fileInput.addEventListener("change", () => {
    const file = els.fileInput.files?.[0];
    els.fileInput.value = "";
    if (file) handleFile(file);
  });

  els.errorRetryBtn.addEventListener("click", () => els.fileInput.click());
  els.loadDemoBtn.addEventListener("click", loadDemoFile);
  els.changeFileBtn.addEventListener("click", () => {
    if (!state.generating && !state.reportBusy && !state.reading) els.fileInput.click();
  });
  els.removeFileBtn.addEventListener("click", () => {
    if (!state.generating && !state.reportBusy && !state.reading) resetToEmpty();
  });

  els.previewSearch.addEventListener("input", filterPreview);
  els.seatStartInput.addEventListener("input", () => {
    const seatStart = readSeatStart();
    refreshPreviewSeatNumbers();
    if (seatStart !== null) writeSavedSeatStart(seatStart);
  });
  for (const { input } of SEAT_STAGE_START_FIELDS) {
    input.addEventListener("input", () => {
      state.seatStageStartsCustomized = true;
      const stageSeatStarts = readSeatStageStarts();
      refreshPreviewSeatNumbers();
      if (stageSeatStarts) writeSavedStageSeatStarts(stageSeatStarts);
    });
  }
  const onSeatModeChange = () => {
    if (state.generating || state.reading) {
      setSeatModeValue(state.seatMode);
      return;
    }
    readSeatMode();
    clearSeatStartError();
    if (state.seatMode === "perStage" && !state.seatStageStartsCustomized) {
      setSeatStageStartsValue(defaultStageSeatStarts());
    }
    readSeatNumbering();
    refreshPreviewSeatNumbers();
    writeSavedSeatMode(state.seatMode);
  };
  els.seatModePerStage.addEventListener("change", onSeatModeChange);
  els.seatModeContinuous.addEventListener("change", onSeatModeChange);
  els.generateBtn.addEventListener("click", generateCorrectionFile);
  els.generateAllStagesBtn.addEventListener("click", generateAllStagesFile);
  els.downloadAgainBtn.addEventListener("click", downloadAgain);
  els.openPreviewBtn.addEventListener("click", openGeneratedPreview);

  els.observationStage.addEventListener("change", () => {
    fillObservationClasses(els.observationStage.value !== "__all__");
    onObservationSelectionChange();
  });
  els.observationClass.addEventListener("change", () => onObservationSelectionChange());
  els.observationSubject.addEventListener("change", () => onObservationSelectionChange());
  els.observationPeriod.addEventListener("change", () => onObservationSelectionChange());
  els.observationForm.addEventListener("submit", handleObservationDownload);
  els.rollCallDownloadBtn.addEventListener("click", handleRollCallDownload);
  els.observationPrintBtn.addEventListener("click", handleObservationPrint);

  els.answerSheetOpenBtn.addEventListener("click", openAnswerSheetDialog);
  els.answerSheetForm.addEventListener("submit", handleAnswerSheetSubmit);
  els.answerSheetForm.addEventListener("input", () => {
    if (!state.answerSheetBusy) clearAnswerSheetError();
  });
  els.answerSheetCloseBtn.addEventListener("click", closeAnswerSheetDialog);
  els.answerSheetCancelBtn.addEventListener("click", closeAnswerSheetDialog);
  els.answerSheetSubject.addEventListener("change", updateAnswerSheetTemplateHint);
  els.answerSheetDialog.addEventListener("cancel", (event) => {
    if (state.answerSheetBusy) event.preventDefault();
  });
  els.answerSheetDialog.addEventListener("click", (event) => {
    if (event.target === els.answerSheetDialog) closeAnswerSheetDialog();
  });

  els.trialAnswerOpenBtn.addEventListener("click", openTrialAnswerDialog);
  els.trialAnswerForm.addEventListener("submit", handleTrialAnswerSubmit);
  els.trialAnswerForm.addEventListener("input", () => {
    if (!state.answerSheetBusy) clearTrialAnswerError();
  });
  els.trialAnswerCloseBtn.addEventListener("click", closeTrialAnswerDialog);
  els.trialAnswerCancelBtn.addEventListener("click", closeTrialAnswerDialog);
  els.trialAnswerSubject.addEventListener("change", updateTrialAnswerTemplateHint);
  els.trialAnswerClass.addEventListener("change", updateTrialAnswerSummary);
  els.trialAnswerDialog.addEventListener("cancel", (event) => {
    if (state.answerSheetBusy) event.preventDefault();
  });
  els.trialAnswerDialog.addEventListener("click", (event) => {
    if (event.target === els.trialAnswerDialog) closeTrialAnswerDialog();
  });

  // Drag anywhere on the page; files are handled locally and never fetched.
  const dragHasFiles = (event) => {
    const types = event.dataTransfer?.types;
    return Boolean(
      (types && Array.from(types).includes("Files")) || (event.dataTransfer?.files && event.dataTransfer.files.length > 0),
    );
  };
  const clearDragState = () => {
    state.dragDepth = 0;
    document.body.classList.remove("is-dragging");
    els.workspace.classList.remove("is-dragging");
    els.dropzone.classList.remove("is-over");
  };

  window.addEventListener("dragenter", (event) => {
    if (!dragHasFiles(event)) return;
    event.preventDefault();
    state.dragDepth += 1;
    document.body.classList.add("is-dragging");
    els.workspace.classList.add("is-dragging");
    els.dropzone.classList.add("is-over");
  });
  window.addEventListener("dragover", (event) => {
    if (!dragHasFiles(event)) return;
    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = "copy";
  });
  window.addEventListener("dragleave", (event) => {
    if (!dragHasFiles(event)) return;
    event.preventDefault();
    if (!event.relatedTarget) {
      clearDragState();
      return;
    }
    state.dragDepth = Math.max(0, state.dragDepth - 1);
    if (state.dragDepth === 0) clearDragState();
  });
  window.addEventListener("drop", (event) => {
    if (!dragHasFiles(event)) return;
    event.preventDefault();
    clearDragState();
    const files = event.dataTransfer?.files;
    if (!files || !files.length) return;
    if (files.length > 1) showToast("اختر ملفًا واحدًا فقط؛ استخدمنا الملف الأول.", 3500);
    handleFile(files[0]);
  });

  // Only one FAQ item stays open at a time (the `name` attribute does this
  // natively in modern browsers; this also covers slightly older ones).
  const faqItems = $$(".faq-item");
  for (const item of faqItems) {
    item.addEventListener("toggle", () => {
      if (!item.open) return;
      for (const other of faqItems) {
        if (other !== item && other.open) other.open = false;
      }
    });
  }

  const syncHeader = () => els.header.classList.toggle("is-scrolled", window.scrollY > 8);
  window.addEventListener("scroll", syncHeader, { passive: true });
  syncHeader();

  window.addEventListener("beforeunload", releaseObjectUrls);
  // One-time migration for the new automatic per-stage seat numbering.
  // Older saved mode/start preferences are discarded once so every stage gets
  // its new default (10001 / 20001 / 30001); later user edits persist normally.
  if (!hasCurrentSeatPreferences()) {
    removeSavedSeatPreferences();
    markSeatPreferencesCurrent();
  }
  void restoreSavedWorkspaceFile();

  // Preload the report fonts/logo so the first live preview is immediate.
  ensureObservationFonts().catch(() => {});
  getObservationLogo()
    .then(() => {
      if (state.analysis && !els.observationBuilder.hidden) refreshObservationPreviewAndButton();
    })
    .catch(() => {
      // The PDF action shows a clear error if the logo remains unavailable.
    });

  // Warm up the fonts so the review and preview feel instant.
  if (document.fonts?.ready) {
    document.fonts.ready.catch(() => {});
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", boot, { once: true });
} else {
  boot();
}
