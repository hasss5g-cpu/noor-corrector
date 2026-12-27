/**
 * Conversion engine for the Noor guidance workbook.
 *
 * This module is deliberately independent of the DOM. `app.js` passes in the
 * vendored SheetJS and ExcelJS instances, while the Node test suite passes the
 * same libraries from disk. All student data stays inside this process.
 */

export const OUTPUT_FILENAME = "قاعدة التصحيح الآلي.xlsx";
export const OUTPUT_SHEET_NAME = "قاعدة التصحيح الآلي";
export const OUTPUT_HEADERS = ["رقم الطالب", "الاسم", "الصف", "رقم الجلوس"];
export const DEFAULT_SEAT_START = 1;
export const DEFAULT_SEAT_MODE = "continuous";
export const DEFAULT_STAGE_SEAT_STARTS = Object.freeze({
  "أول متوسط": 10001,
  "ثاني متوسط": 20001,
  "ثالث متوسط": 30001,
});
export const SEAT_NUMBERING_MODES = Object.freeze(["continuous", "perStage"]);
export const MAX_SEAT_START = 999999;
export const OUTPUT_ALL_STAGES_FILENAME = "قاعدة التصحيح الآلي - كل المراحل.xlsx";
export const STAGE_SHEET_DEFINITIONS = Object.freeze([
  { stageName: "أول متوسط", sheetName: "الصف الأول", tabColor: "FF124C3B" },
  { stageName: "ثاني متوسط", sheetName: "الصف الثاني", tabColor: "FFD5A34D" },
  { stageName: "ثالث متوسط", sheetName: "الصف الثالث", tabColor: "FF527B9D" },
]);

export const STAGE_ORDER = ["أول متوسط", "ثاني متوسط", "ثالث متوسط"];
export const EDUCATION_ADMINISTRATION = "الإدارة العامة للتعليم بمنطقة مكة المكرمة";
export const EDUCATION_UNIT = "وحدة المرحلة المتوسطة";
export const ACADEMIC_TIME_ZONE = "Asia/Riyadh";

export function normalizeSeatStart(value = DEFAULT_SEAT_START) {
  const text = String(value ?? "").trim();
  const parsed = Number(text);
  if (!/^\d+$/.test(text) || !Number.isSafeInteger(parsed) || parsed < 1 || parsed > MAX_SEAT_START) {
    throw new RangeError(`بداية رقم الجلوس يجب أن تكون عددًا صحيحًا من 1 إلى ${MAX_SEAT_START}.`);
  }
  return parsed;
}

export function normalizeSeatMode(value = DEFAULT_SEAT_MODE) {
  if (!SEAT_NUMBERING_MODES.includes(value)) {
    throw new RangeError("طريقة ترقيم الجلوس غير معروفة.");
  }
  return value;
}

/**
 * Seat numbers in record order. `continuous` keeps counting across the whole
 * school; `perStage` restarts at each stage from its own `stageSeatStarts`
 * value when supplied, otherwise from the common `seatStart`.
 */
export function seatNumberSequence(
  records,
  seatStart = DEFAULT_SEAT_START,
  mode = DEFAULT_SEAT_MODE,
  stageSeatStarts = null,
) {
  const start = normalizeSeatStart(seatStart);
  const seatMode = normalizeSeatMode(mode);
  if (seatMode === "continuous") return (records || []).map((_, index) => start + index);
  const startsByStage =
    stageSeatStarts && typeof stageSeatStarts === "object" && !Array.isArray(stageSeatStarts)
      ? Object.fromEntries(
          Object.entries(stageSeatStarts).map(([stageName, value]) => [stageName, normalizeSeatStart(value)]),
        )
      : null;
  const nextByStage = new Map();
  return (records || []).map((record) => {
    const stageKey = record?.stageName || "";
    if (!nextByStage.has(stageKey)) {
      const stageStart = startsByStage && Object.hasOwn(startsByStage, stageKey) ? startsByStage[stageKey] : start;
      nextByStage.set(stageKey, stageStart);
    }
    const seatNumber = nextByStage.get(stageKey);
    nextByStage.set(stageKey, seatNumber + 1);
    return seatNumber;
  });
}

const STAGE_RULES = [
  { pattern: /^0?7(?:\d{2})?$/, name: "أول متوسط" },
  { pattern: /^0?8(?:\d{2})?$/, name: "ثاني متوسط" },
  { pattern: /^0?9(?:\d{2})?$/, name: "ثالث متوسط" },
];

const CONNECTOR_KEYS = new Set(["بن", "بنت", "ابن", "ابنه"]);
const ABU_KEYS = new Set(["ابو", "ابي", "ابا", "ام"]);
const FAMILY_PREFIX_KEYS = new Set(["ال", "ذوي"]);
const THEOPHORIC_NEXT_KEYS = new Set([
  "الله",
  "الدين",
  "الاسلام",
  "الرحمن",
  "الرحيم",
  "الحق",
]);

const HYPHEN_LIKE =
  /[\u002D\u058A\u05BE\u1400\u1806\u2010-\u2015\u2E17\u2E1A\u2E3A\u2E3B\u2E40\u2E5D\u301C\u3030\u30A0\uFE31\uFE32\uFE58\uFE63\uFF0D_]/g;
const INVISIBLE_CHARS = /[\u00AD\u061C\u180E\u200B\u200E\u200F\u202A-\u202E\u2060-\u2064\u2066-\u2069\uFEFF]/g;
const TATWEEL = /\u0640/g;
const ARABIC_DIACRITICS = /[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06DC\u06DF-\u06E4\u06E7\u06E8\u06EA-\u06ED]/g;

export class GuidanceInputError extends Error {
  constructor(message, details = []) {
    super(message);
    this.name = "GuidanceInputError";
    this.details = details;
  }
}

/** Convert Arabic-Indic and Extended Arabic-Indic digits to ASCII digits. */
export function toLatinDigits(value) {
  return String(value ?? "")
    .replace(/[\u0660-\u0669]/g, (d) => String(d.charCodeAt(0) - 0x0660))
    .replace(/[\u06F0-\u06F9]/g, (d) => String(d.charCodeAt(0) - 0x06F0));
}

/**
 * Current Hijri year in Umm al-Qura, using the system clock and Riyadh time.
 * The generated observation sheets read this value at generation time.
 */
export function hijriYearFor(date = new Date(), timeZone = ACADEMIC_TIME_ZONE) {
  const moment = date instanceof Date ? date : new Date(date);
  if (Number.isNaN(moment.getTime())) {
    throw new RangeError("Invalid date");
  }
  try {
    const formatter = new Intl.DateTimeFormat("en-US-u-ca-islamic-umalqura", {
      year: "numeric",
      timeZone,
    });
    const yearPart = formatter.formatToParts(moment).find((part) => part.type === "year");
    const year = Number(toLatinDigits(yearPart?.value || "").replace(/[^\d]/g, ""));
    if (Number.isFinite(year) && year > 1000) return year;
  } catch {
    // Fall through to the arithmetic approximation on engines without Umm al-Qura.
  }
  const elapsedDays = (moment.getTime() - Date.UTC(622, 6, 16)) / 86400000;
  return Math.floor(elapsedDays / 354.367) + 1;
}

/**
 * Read the school name from Sheet1. The normal Noor export has a label such as
 * "اسم المدرسة" with its value in the next cell to the right; inline "label:
 * value" and a value directly below the label are also tolerated.
 */
export function extractSchoolInfo(rows) {
  if (!Array.isArray(rows)) return { schoolName: "" };
  const needle = "اسمالمدرسه";

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
      const raw = asText(row[columnIndex]).replace(INVISIBLE_CHARS, " ").trim();
      if (!raw) continue;
      const key = headerMatchKey(raw);
      let value = "";

      if (key === needle) {
        for (let k = columnIndex + 1; k < row.length; k += 1) {
          const candidate = asText(row[k]).replace(INVISIBLE_CHARS, " ").replace(/\s+/gu, " ").trim();
          if (candidate) {
            value = candidate;
            break;
          }
        }
        if (!value) {
          for (let r = rowIndex + 1; r < Math.min(rows.length, rowIndex + 4); r += 1) {
            const below = rows[r]?.[columnIndex];
            const candidate = asText(below).replace(INVISIBLE_CHARS, " ").replace(/\s+/gu, " ").trim();
            if (candidate) {
              value = candidate;
              break;
            }
          }
        }
      } else if (key.startsWith(needle) && /[:：]/.test(raw)) {
        const inline = raw.split(/[:：]/).slice(1).join(":");
        value = inline.replace(INVISIBLE_CHARS, " ").replace(/\s+/gu, " ").trim();
      }

      if (value) return { schoolName: value };
    }
  }

  return { schoolName: "" };
}

/**
 * Build the roster groups for observation sheets. Students keep their base
 * order; groups follow the first occurrence of each class in the base.
 * `stageName === "__all__"` returns every stage in grade order, and
 * `classNumber === "__all__"` returns every class in the selected stage(s).
 */
export function observationGroupsFor(records, { stageName, classNumber = "__all__" }) {
  const stages = stageName === "__all__" ? STAGE_ORDER : [stageName];
  const allRecords = records || [];
  const groups = [];
  for (const stage of stages) {
    const stageRecords = allRecords.filter((record) => record.stageName === stage);
    const classOrder = [];
    for (const record of stageRecords) {
      if (!classOrder.includes(record.classNumber)) classOrder.push(record.classNumber);
    }
    const selected =
      classNumber === "__all__" || classNumber === undefined || classNumber === null
        ? classOrder
        : [String(classNumber)];

    for (const number of selected) {
      const students = stageRecords.filter((record) => record.classNumber === String(number));
      if (!students.length) continue;
      groups.push({
        stageName: stage,
        classNumber: String(number),
        classLabel: students[0]?.classLabel || `${stage} - ${number}`,
        students,
      });
    }
  }
  return groups;
}

/** A conservative file-name fragment for generated PDF names. */
export function safeFileNamePart(value, fallback = "") {
  const cleaned = asText(value)
    .replace(INVISIBLE_CHARS, " ")
    .replace(/[\u0000-\u001F\u007F]/g, " ")
    .replace(/[\\/:*?"<>|]/g, " - ")
    .replace(/\s+/gu, " ")
    .replace(/\s*-\s*/g, " - ")
    .replace(/(?:\s*-\s*){2,}/g, " - ")
    .replace(/^[\s.-]+|[\s.-]+$/g, "")
    .trim();
  return (cleaned || fallback).slice(0, 70);
}

export function observationFileName({
  stageName,
  classLabel = "",
  classNumber = "",
  subject,
  allClasses = false,
  allStages = false,
}) {
  const safeSubject = safeFileNamePart(subject, "مادة");
  if (allStages) {
    const scope = allClasses
      ? "كل المراحل"
      : `كل المراحل - الفصل ${safeFileNamePart(classNumber, "غير محدد")}`;
    return `كشوف الرصد - ${scope} - ${safeSubject}.pdf`;
  }
  const safeStage = safeFileNamePart(stageName, "مرحلة");
  const safeClass = safeFileNamePart(classLabel, "صف");
  return allClasses
    ? `كشوف الرصد - ${safeStage} - ${safeSubject}.pdf`
    : `كشف الرصد - ${safeClass} - ${safeSubject}.pdf`;
}

export function rollCallFileName({
  stageName,
  classLabel = "",
  classNumber = "",
  subject,
  allClasses = false,
  allStages = false,
}) {
  const safeSubject = safeFileNamePart(subject, "مادة");
  if (allStages) {
    const scope = allClasses
      ? "كل المراحل"
      : `كل المراحل - الفصل ${safeFileNamePart(classNumber, "غير محدد")}`;
    return `كشوف المناداة - ${scope} - ${safeSubject}.pdf`;
  }
  const safeStage = safeFileNamePart(stageName, "مرحلة");
  const safeClass = safeFileNamePart(classLabel, "صف");
  return allClasses
    ? `كشوف المناداة - ${safeStage} - ${safeSubject}.pdf`
    : `كشف المناداة - ${safeClass} - ${safeSubject}.pdf`;
}

/** A comparison-only key: it never changes the value written to the output. */
export function nameMatchKey(value) {
  return String(value ?? "")
    .normalize("NFC")
    .replace(ARABIC_DIACRITICS, "")
    .replace(TATWEEL, "")
    .replace(/[أإآٱ]/g, "ا")
    .replace(/ى/g, "ي")
    .replace(/ة/g, "ه")
    .replace(/ؤ/g, "و")
    .replace(/ئ/g, "ي")
    .toLowerCase();
}

function headerMatchKey(value) {
  return nameMatchKey(value).replace(/[^\p{L}\p{N}]+/gu, "");
}

function asText(value) {
  if (value === null || value === undefined) return "";
  return String(value).normalize("NFC");
}

/**
 * Remove dash-like characters (including underscores and repeated marks) and
 * replace them with a word boundary. This also turns "عبد-الله" into a
 * compound name that the component grouper can recognise.
 */
function cleanTokens(raw) {
  const text = asText(raw)
    .replace(INVISIBLE_CHARS, " ")
    .replace(TATWEEL, "")
    .replace(HYPHEN_LIKE, " ");

  return text
    .split(/\s+/u)
    .map((token) => token.trim())
    .filter(Boolean);
}

/**
 * Group words that are a single Arabic name component even when they are
 * written with a space. The original spelling is always preserved.
 *
 * Examples: عبد الله، عبد الرحمن، أبو بكر، آل ياسين، شمس الدين، ضيف الله.
 */
export function groupNameComponents(tokens) {
  const components = [];
  let i = 0;

  while (i < tokens.length) {
    const token = tokens[i];
    const key = nameMatchKey(token);
    const hasNext = i + 1 < tokens.length;
    const next = hasNext ? tokens[i + 1] : "";
    const nextKey = hasNext ? nameMatchKey(next) : "";

    // "عبد" is always the first half of a compound name.
    if (key === "عبد" && hasNext) {
      components.push(`${token} ${next}`);
      i += 2;
      continue;
    }

    // Kunyas and common two-word compounds: أبو بكر، أم كلثوم.
    if (ABU_KEYS.has(key) && hasNext) {
      components.push(`${token} ${next}`);
      i += 2;
      continue;
    }

    // Family prefixes: آل ياسين، ذوي شنبر (the bare "ال" is a common typo
    // for "آل" in exported files, so it is accepted as a prefix as well).
    if (FAMILY_PREFIX_KEYS.has(key) && hasNext) {
      components.push(`${token} ${next}`);
      i += 2;
      continue;
    }

    // Theophoric compounds: ضيف الله، شمس الدين، نور الإسلام، فيض الرحمن.
    if (hasNext && THEOPHORIC_NEXT_KEYS.has(nextKey)) {
      components.push(`${token} ${next}`);
      i += 2;
      continue;
    }

    components.push(token);
    i += 1;
  }

  return components;
}

/**
 * Clean a student name and keep exactly four name components when possible:
 * first name, father's name, grandfather's name, and family name (the last
 * component). Connectors (بن/بنت/ابن/ابنة) are dropped before grouping, so a
 * connector never consumes one of the four places.
 *
 * @returns {{
 *   name: string,
 *   components: string[],
 *   componentCount: number,
 *   originalComponentCount: number,
 *   removedConnectors: number,
 *   hadHyphen: boolean
 * }}
 */
export function cleanStudentName(raw) {
  const tokens = cleanTokens(raw);
  const hadHyphen = HYPHEN_LIKE.test(asText(raw));
  HYPHEN_LIKE.lastIndex = 0;

  let removedConnectors = 0;
  const meaningful = tokens.filter((token) => {
    if (CONNECTOR_KEYS.has(nameMatchKey(token))) {
      removedConnectors += 1;
      return false;
    }
    return true;
  });

  const allComponents = groupNameComponents(meaningful);
  const components =
    allComponents.length > 4
      ? [allComponents[0], allComponents[1], allComponents[2], allComponents[allComponents.length - 1]]
      : allComponents;

  return {
    name: components.join(" "),
    components,
    componentCount: components.length,
    originalComponentCount: allComponents.length,
    removedConnectors,
    hadHyphen,
  };
}

/** Student number digits only: drop letters, separators, spaces and slashes. */
export function cleanStudentId(raw) {
  return toLatinDigits(asText(raw)).replace(/\D/g, "");
}

/** Trim and tidy the class number. Arabic-Indic digits become ASCII digits. */
export function cleanClassNumber(raw) {
  let value = toLatinDigits(asText(raw))
    .replace(INVISIBLE_CHARS, "")
    .replace(TATWEEL, "")
    .replace(/\s+/gu, " ")
    .trim();
  value = value.replace(/^(\d+)\.0+$/, "$1");
  return value;
}

/**
 * Map a Noor stage code to the intermediate-stage name.
 * Both exports seen in the wild are accepted: 07xx (0720/0730) → first,
 * 08xx → second, 09xx → third.
 */
export function stageNameFromCode(raw) {
  let code = toLatinDigits(asText(raw))
    .replace(INVISIBLE_CHARS, "")
    .replace(TATWEEL, "")
    .replace(/\s+/gu, "")
    .trim();
  code = code.replace(/^(\d+)\.0+$/, "$1");
  if (!code) return null;
  const rule = STAGE_RULES.find(({ pattern }) => pattern.test(code));
  return rule ? rule.name : null;
}

function getCell(row, index) {
  if (index === undefined || index === null || !row) return "";
  const value = row[index];
  return value === null || value === undefined ? "" : asText(value).trim();
}

const HEADER_ALIASES = {
  studentId: ["رقم الطالب", "رقم الطالبة", "رقم الطالب / الطالبة", "الرقم الجامعي"],
  name: ["اسم الطالب", "اسم الطالبة", "الاسم", "اسم الطالب / الطالبة"],
  stage: ["رقم الصف", "المرحلة", "رقم المرحلة", "رمز المرحلة", "الصف"],
  classNo: ["الفصل", "رقم الفصل", "الشعبة", "رقم الشعبة"],
};

const NORMALIZED_HEADER_ALIASES = Object.fromEntries(
  Object.entries(HEADER_ALIASES).map(([field, aliases]) => [
    field,
    new Set(aliases.map(headerMatchKey)),
  ]),
);

/**
 * Find the header row in the second sheet. The standard export has it on
 * Excel row 4, but a small offset is tolerated for slightly different Noor
 * exports.
 */
export function findHeaderRow(rows) {
  let best = { index: -1, columns: {}, matched: 0 };

  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 30); rowIndex += 1) {
    const columns = {};
    const row = rows[rowIndex] || [];
    for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
      const key = headerMatchKey(row[columnIndex]);
      if (!key) continue;
      for (const [field, aliases] of Object.entries(NORMALIZED_HEADER_ALIASES)) {
        if (columns[field] === undefined && aliases.has(key)) columns[field] = columnIndex;
      }
    }
    const matched = Object.keys(columns).length;
    if (matched > best.matched) best = { index: rowIndex, columns, matched };
  }

  return best;
}

function issue(code, severity, row, message, extra = {}) {
  return { code, severity, row, message, ...extra };
}

/**
 * Transform a two-dimensional array of formatted cell values into the final
 * records. `options` describes where the array came from.
 */
export function parseGuidanceRows(rows, options = {}) {
  const header =
    options.headerRowIndex !== undefined
      ? { index: options.headerRowIndex, columns: options.columns }
      : findHeaderRow(rows);

  if (!header || header.index < 0 || !header.columns) {
    throw new GuidanceInputError(
      "تعذّر العثور على صف عناوين الأعمدة في الورقة الثانية.",
      ["تأكد من أن الملف هو تصدير قاعدة إرشاد من نور، وأن عناوين الأعمدة موجودة في الورقة الثانية."],
    );
  }

  const missingHeaders = ["studentId", "name", "stage", "classNo"].filter(
    (field) => header.columns[field] === undefined,
  );

  if (missingHeaders.length) {
    const labels = {
      studentId: "رقم الطالب",
      name: "اسم الطالب",
      stage: "رقم الصف / المرحلة",
      classNo: "الفصل",
    };
    throw new GuidanceInputError(
      "الورقة الثانية لا تحتوي على كل الأعمدة المطلوبة.",
      [
        `الأعمدة الناقصة: ${missingHeaders.map((field) => labels[field]).join("، ")}.`,
        "الأعمدة المتوقعة: رقم الطالب، اسم الطالب، رقم الصف (أو المرحلة)، الفصل.",
      ],
    );
  }

  const firstSourceRow = options.firstSourceRow ?? 1;
  const headerSourceRow = firstSourceRow + header.index;
  const warnings = [];
  const blockingIssues = [];
  const records = [];
  let blankRowsSkipped = 0;
  let dataRowsSeen = 0;

  const columns = header.columns;

  for (let rowIndex = header.index + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    const sourceRow = firstSourceRow + rowIndex;

    const rawId = getCell(row, columns.studentId);
    const rawName = getCell(row, columns.name);
    const rawStage = getCell(row, columns.stage);
    const rawClass = getCell(row, columns.classNo);

    if (!rawId && !rawName && !rawStage && !rawClass) {
      blankRowsSkipped += 1;
      continue;
    }
    dataRowsSeen += 1;

    const studentId = cleanStudentId(rawId);
    const classNumber = cleanClassNumber(rawClass);
    const stageName = stageNameFromCode(rawStage);
    const nameResult = cleanStudentName(rawName);

    let rowHasBlockingIssue = false;
    const block = (code, message) => {
      blockingIssues.push(issue(code, "blocking", sourceRow, message, { studentId, rawName }));
      rowHasBlockingIssue = true;
    };

    if (!studentId) block("missing_student_id", "رقم الطالب مفقود أو لا يحتوي على أرقام.");
    if (!nameResult.name) block("missing_name", "اسم الطالب مفقود أو فارغ بعد التنظيف.");
    if (!classNumber) block("missing_class", "الفصل مفقود.");
    if (!rawStage) block("missing_stage", "رمز المرحلة مفقود.");
    else if (!stageName) {
      block("unknown_stage", `رمز المرحلة «${rawStage}» غير معروف. الرموز المتوقعة تبدأ بـ 07 أو 08 أو 09.`);
    }

    if (rowHasBlockingIssue) continue;

    records.push({
      row: sourceRow,
      studentId,
      originalStudentId: rawId,
      name: nameResult.name,
      classNumber,
      stageName,
      classLabel: `${stageName} - ${classNumber}`,
      originalName: rawName,
      originalStageCode: rawStage,
      nameComponentCount: nameResult.componentCount,
      originalNameComponentCount: nameResult.originalComponentCount,
      removedConnectors: nameResult.removedConnectors,
      hadHyphen: nameResult.hadHyphen,
    });

    if (!/^\d{10}$/.test(studentId)) {
      warnings.push(
        issue(
          "atypical_student_id",
          "warning",
          sourceRow,
          "رقم الطالب بعد إزالة الحروف والرموز والمسافات ليس عشرة أرقام. حُفظت أرقامه فقط.",
          { studentId, value: studentId, originalValue: rawId },
        ),
      );
    }

    if (nameResult.componentCount < 4) {
      warnings.push(
        issue(
          "short_name",
          "warning",
          sourceRow,
          "الاسم أقل من أربعة مكوّنات. بقي كما هو دون إضافة أسماء من عندنا.",
          { studentId, value: nameResult.name, componentCount: nameResult.componentCount },
        ),
      );
    }
  }

  if (!dataRowsSeen) {
    blockingIssues.push(
      issue("no_data_rows", "blocking", null, "لا توجد صفوف طلاب تحت صف العناوين في الورقة الثانية."),
    );
  }

  // Duplicate student numbers are blocking: importing them into Remarque would
  // make two different students share one identity.
  const recordsById = new Map();
  for (const record of records) {
    const list = recordsById.get(record.studentId) || [];
    list.push(record);
    recordsById.set(record.studentId, list);
  }
  for (const [studentId, list] of recordsById) {
    if (list.length > 1) {
      blockingIssues.push(
        issue(
          "duplicate_student_id",
          "blocking",
          list[0].row,
          `رقم الطالب ${studentId} مكرر في الصفوف: ${list.map((item) => item.row).join("، ")}.`,
          { studentId, rows: list.map((item) => item.row) },
        ),
      );
    }
  }

  const sheetCount = options.sheetCount ?? 3;
  const sheetNames = options.sheetNames ?? [];
  if (sheetCount !== 3) {
    warnings.push(
      issue(
        "sheet_count",
        "warning",
        null,
        `الملف يحتوي على ${sheetCount} ${sheetCount === 1 ? "ورقة" : "أوراق"} بدل 3. استخدمنا الورقة الثانية فقط.`,
        { sheetCount },
      ),
    );
  }
  if (headerSourceRow !== 4) {
    warnings.push(
      issue(
        "header_offset",
        "warning",
        headerSourceRow,
        `موضع العناوين في الصف ${headerSourceRow} بدل الصف 4 في التصدير القياسي. تم اكتشافه تلقائيًا.`,
      ),
    );
  }

  const stageCounts = Object.fromEntries(STAGE_ORDER.map((name) => [name, 0]));
  for (const record of records) stageCounts[record.stageName] += 1;
  const stageDistribution = STAGE_ORDER.map((name) => ({
    name,
    count: stageCounts[name],
    percentage: records.length ? Math.round((stageCounts[name] / records.length) * 100) : 0,
  })).filter((entry) => entry.count > 0);

  const classes = new Set(records.map((record) => record.classLabel));
  const stages = STAGE_ORDER.filter((name) => stageCounts[name] > 0);

  warnings.sort((a, b) => {
    const aRow = a.row ?? Number.MAX_SAFE_INTEGER;
    const bRow = b.row ?? Number.MAX_SAFE_INTEGER;
    return aRow - bRow || a.code.localeCompare(b.code);
  });
  blockingIssues.sort((a, b) => {
    const aRow = a.row ?? Number.MAX_SAFE_INTEGER;
    const bRow = b.row ?? Number.MAX_SAFE_INTEGER;
    return aRow - bRow || a.code.localeCompare(b.code);
  });

  return {
    records,
    warnings,
    blockingIssues,
    canGenerate: blockingIssues.length === 0 && records.length > 0,
    stats: {
      total: records.length,
      classes: classes.size,
      stages: stages.length,
      warningCount: warnings.length,
      blockingCount: blockingIssues.length,
      stageCounts,
      stageDistribution,
    },
    meta: {
      sheetCount: options.sheetCount ?? null,
      sheetNames,
      usedSheetName: options.usedSheetName ?? sheetNames[1] ?? null,
      schoolName: options.schoolName ?? "",
      headerSourceRow,
      standardHeaderRow: headerSourceRow === 4,
      dataRowsSeen,
      blankRowsSkipped,
    },
  };
}

/**
 * Read a legacy XLS or modern XLSX buffer with SheetJS, pick the second sheet,
 * and return the fully analysed guidance data.
 *
 * @param {ArrayBuffer|Uint8Array|Buffer} input
 * @param {typeof import("../vendor/xlsx.full.min.js")} XLSX
 */
export function analyzeWorkbook(input, XLSX) {
  if (!XLSX || typeof XLSX.read !== "function" || !XLSX.utils) {
    throw new GuidanceInputError("تعذّر تهيئة قارئ ملفات Excel.");
  }
  if (!input || typeof input.byteLength !== "number" || input.byteLength === 0) {
    throw new GuidanceInputError("الملف فارغ أو تعذّر قراءته.");
  }

  let workbook;
  try {
    const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
    // Signature check before parsing gives a clearer message for renamed files.
    const isZip = bytes.length > 3 && bytes[0] === 0x50 && bytes[1] === 0x4b;
    const isCfb = bytes.length > 7 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
    if (!isZip && !isCfb) {
      throw new GuidanceInputError("الملف ليس بصيغة Excel صالحة.", [
        "اختر ملف قاعدة الإرشاد الأصلي بصيغة XLS أو XLSX. ملفات CSV و PDF والصور غير مدعومة.",
      ]);
    }
    workbook = XLSX.read(bytes, { type: "array", cellText: true, cellDates: false });
  } catch (error) {
    if (error instanceof GuidanceInputError) throw error;
    throw new GuidanceInputError("تعذّر فتح الملف. قد يكون تالفًا أو محميًا بكلمة مرور.", [
      "أعد تنزيل ملف قاعدة الإرشاد من نور ثم حاول مرة أخرى.",
    ]);
  }

  if (!Array.isArray(workbook.SheetNames) || workbook.SheetNames.length < 2) {
    throw new GuidanceInputError("الملف لا يحتوي على الورقة الثانية المطلوبة.", [
      "قاعدة الإرشاد القياسية تتكوّن من ثلاثة أوراق، والبيانات المطلوبة في الورقة الثانية.",
    ]);
  }

  const usedSheetName = workbook.SheetNames[1];
  const worksheet = workbook.Sheets[usedSheetName];
  if (!worksheet || !worksheet["!ref"]) {
    throw new GuidanceInputError("الورقة الثانية فارغة أو غير قابلة للقراءة.");
  }

  const range = XLSX.utils.decode_range(worksheet["!ref"]);
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: false,
    defval: "",
    blankrows: true,
  });

  const header = findHeaderRow(rows);
  if (header.index < 0) {
    throw new GuidanceInputError("تعذّر العثور على صف عناوين الأعمدة في الورقة الثانية.", [
      "تأكد من أن الملف صادر عن نظام نور وأن عناوين الأعمدة موجودة في أول 30 صفًا من الورقة الثانية.",
    ]);
  }

  let schoolName = "";
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  if (firstSheet && firstSheet["!ref"]) {
    try {
      const firstRows = XLSX.utils.sheet_to_json(firstSheet, {
        header: 1,
        raw: false,
        defval: "",
        blankrows: true,
      });
      schoolName = extractSchoolInfo(firstRows).schoolName;
    } catch {
      schoolName = "";
    }
  }

  const result = parseGuidanceRows(rows, {
    headerRowIndex: header.index,
    columns: header.columns,
    firstSourceRow: range.s.r + 1,
    sheetCount: workbook.SheetNames.length,
    sheetNames: workbook.SheetNames,
    usedSheetName,
    schoolName,
  });

  if (!schoolName) {
    result.warnings.push({
      code: "missing_school_name",
      severity: "warning",
      row: null,
      message: "لم يُعثر على اسم المدرسة في الورقة الأولى؛ سيبقى اسم المدرسة فارغًا في كشوف الرصد.",
    });
    result.stats.warningCount = result.warnings.length;
  }

  return result;
}

function applySolidFill(cell, argb) {
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb } };
}

function applyThinBorder(cell, color = "FFDCE7E1") {
  cell.border = {
    top: { style: "thin", color: { argb: color } },
    left: { style: "thin", color: { argb: color } },
    bottom: { style: "thin", color: { argb: color } },
    right: { style: "thin", color: { argb: color } },
  };
}

/**
 * Build the final, styled, right-to-left XLSX from cleaned records.
 *
 * @param {ReturnType<typeof parseGuidanceRows>["records"]} records
 * @param {typeof import("exceljs")} ExcelJS
 * @param {{ now?: Date, seatStart?: number, seatMode?: string, seatNumbers?: number[] }} [options]
 * @returns {Promise<Uint8Array>}
 */
export async function buildCorrectionWorkbook(records, ExcelJS, options = {}) {
  if (!ExcelJS || typeof ExcelJS.Workbook !== "function") {
    throw new Error("ExcelJS is not available");
  }
  if (!Array.isArray(records) || records.length === 0) {
    throw new Error("No records to export");
  }

  const now = options.now instanceof Date ? options.now : new Date();
  const seatStart = normalizeSeatStart(options.seatStart ?? DEFAULT_SEAT_START);
  const seatMode = normalizeSeatMode(options.seatMode ?? DEFAULT_SEAT_MODE);
  const seatNumbers = Array.isArray(options.seatNumbers)
    ? options.seatNumbers
    : seatNumberSequence(records, seatStart, seatMode, options.stageSeatStarts ?? null);
  if (seatNumbers.length !== records.length) throw new Error("Seat number count does not match records");
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "مساند ريمارك omr — مولّد قاعدة التصحيح الآلي";
  workbook.lastModifiedBy = "مساند ريمارك omr";
  workbook.created = now;
  workbook.modified = now;
  workbook.title = "قاعدة التصحيح الآلي";
  workbook.subject = "قاعدة طلاب جاهزة للتصحيح الآلي";
  workbook.description = "ناتج تحويل قاعدة الإرشاد من نظام نور";
  workbook.keywords = "قاعدة التصحيح الآلي, ريمارك, نور";
  workbook.category = "قاعدة طلاب";
  workbook.company = "مساند ريمارك omr";
  workbook.manager = "";

  const worksheet = workbook.addWorksheet(OUTPUT_SHEET_NAME, {
    properties: { tabColor: { argb: "FF124C3B" }, defaultRowHeight: 24 },
    views: [
      {
        rightToLeft: true,
        state: "frozen",
        ySplit: 1,
        showGridLines: false,
        activeCell: "A2",
        zoomScale: 100,
      },
    ],
    pageSetup: {
      paperSize: 9,
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
      verticalCentered: false,
      printTitlesRow: "1:1",
      margins: {
        left: 0.35,
        right: 0.35,
        top: 0.55,
        bottom: 0.55,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  worksheet.columns = [
    { key: "studentId", width: 19 },
    { key: "name", width: 44 },
    { key: "classLabel", width: 23 },
    { key: "seatNumber", width: 16 },
  ];

  const headerRow = worksheet.addRow(OUTPUT_HEADERS);
  headerRow.height = 36;

  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    applySolidFill(cell, "FF123D33");
    applyThinBorder(cell, "FF123D33");
    cell.font = { name: "Tahoma", size: 12, bold: true, color: { argb: "FFFFFFFF" } };
    cell.alignment = {
      horizontal: "center",
      vertical: "middle",
      readingOrder: "rtl",
      wrapText: false,
    };
    cell.border = {
      ...cell.border,
      bottom: { style: "medium", color: { argb: "FFD4A24C" } },
    };
  });

  const stageTints = {
    "أول متوسط": "FFEAF4EE",
    "ثاني متوسط": "FFFFF6E3",
    "ثالث متوسط": "FFEAF1F8",
  };

  records.forEach((record, index) => {
    const row = worksheet.addRow([cleanStudentId(record.studentId), record.name, record.classLabel, seatNumbers[index]]);
    row.height = 24;
    const zebraFill = index % 2 === 1 ? "FFF7FAF8" : "FFFFFFFF";
    const cells = [row.getCell(1), row.getCell(2), row.getCell(3), row.getCell(4)];

    cells.forEach((cell, cellIndex) => {
      applySolidFill(cell, cellIndex === 2 ? stageTints[record.stageName] || "FFEAF4EE" : zebraFill);
      applyThinBorder(cell);
      cell.font = {
        name: "Tahoma",
        size: 11,
        bold: cellIndex === 2,
        color: { argb: cellIndex === 2 ? "FF124C3B" : "FF1B2F29" },
      };
      cell.alignment = {
        horizontal: cellIndex === 1 ? "right" : "center",
        vertical: "middle",
        readingOrder: "rtl",
        wrapText: false,
      };
      cell.numFmt = cellIndex === 3 ? "0" : "@";
    });

    // Identifiers must remain exact text (leading zeros, slashes, etc.).
    row.getCell(1).numFmt = "@";
  });

  const lastRow = records.length + 1;
  worksheet.autoFilter = `A1:D${lastRow}`;
  worksheet.pageSetup.printArea = `A1:D${lastRow}`;
  worksheet.headerFooter.oddFooter = `&C&"Tahoma,Regular"صفحة &P من &N`;
  worksheet.headerFooter.evenFooter = worksheet.headerFooter.oddFooter;
  worksheet.headerFooter.firstFooter = worksheet.headerFooter.oddFooter;

  const buffer = await workbook.xlsx.writeBuffer();
  return buffer instanceof Uint8Array ? new Uint8Array(buffer) : new Uint8Array(buffer);
}

export function stageOutputFileName(stageName) {
  return `قاعدة التصحيح الآلي - ${stageName}.xlsx`;
}

/**
 * Build a single-sheet correction workbook for one stage only, keeping the
 * same seat numbers the students have in the current full-school numbering.
 */
export async function buildStageWorkbook(records, ExcelJS, stageName, options = {}) {
  if (!Array.isArray(records) || !records.length) throw new Error("No records to export");
  const stageRecords = [];
  const stageIndexes = [];
  records.forEach((record, index) => {
    if (record.stageName === stageName) {
      stageRecords.push(record);
      stageIndexes.push(index);
    }
  });
  if (!stageRecords.length) throw new Error("No records in the selected stage");

  const allSeatNumbers = seatNumberSequence(
    records,
    options.seatStart ?? DEFAULT_SEAT_START,
    options.seatMode ?? DEFAULT_SEAT_MODE,
    options.stageSeatStarts ?? null,
  );
  const seatNumbers = stageIndexes.map((index) => allSeatNumbers[index]);
  return buildCorrectionWorkbook(stageRecords, ExcelJS, { ...options, seatNumbers });
}

const STAGE_SHEET_TINTS = {
  "أول متوسط": "FFEAF4EE",
  "ثاني متوسط": "FFFFF6E3",
  "ثالث متوسط": "FFEAF1F8",
};

function addCorrectionStageSheet(workbook, entries, definition) {
  const worksheet = workbook.addWorksheet(definition.sheetName, {
    properties: { tabColor: { argb: definition.tabColor }, defaultRowHeight: 24 },
    views: [
      {
        rightToLeft: true,
        state: "frozen",
        ySplit: 1,
        showGridLines: false,
        activeCell: "A2",
        zoomScale: 100,
      },
    ],
    pageSetup: {
      paperSize: 9,
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
      verticalCentered: false,
      printTitlesRow: "1:1",
      margins: {
        left: 0.35,
        right: 0.35,
        top: 0.55,
        bottom: 0.55,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  worksheet.columns = [
    { key: "studentId", width: 19 },
    { key: "name", width: 44 },
    { key: "classLabel", width: 23 },
    { key: "seatNumber", width: 16 },
  ];

  const headerRow = worksheet.addRow(OUTPUT_HEADERS);
  headerRow.height = 36;
  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    applySolidFill(cell, "FF123D33");
    applyThinBorder(cell, "FF123D33");
    cell.font = { name: "Tahoma", size: 12, bold: true, color: { argb: "FFFFFFFF" } };
    cell.alignment = {
      horizontal: "center",
      vertical: "middle",
      readingOrder: "rtl",
      wrapText: false,
    };
    cell.border = {
      ...cell.border,
      bottom: { style: "medium", color: { argb: "FFD4A24C" } },
    };
  });

  entries.forEach(({ record, seatNumber }, index) => {
    const row = worksheet.addRow([cleanStudentId(record.studentId), record.name, record.classLabel, seatNumber]);
    row.height = 24;
    const zebraFill = index % 2 === 1 ? "FFF7FAF8" : "FFFFFFFF";
    const cells = [row.getCell(1), row.getCell(2), row.getCell(3), row.getCell(4)];

    cells.forEach((cell, cellIndex) => {
      applySolidFill(cell, cellIndex === 2 ? STAGE_SHEET_TINTS[record.stageName] || "FFEAF4EE" : zebraFill);
      applyThinBorder(cell);
      cell.font = {
        name: "Tahoma",
        size: 11,
        bold: cellIndex === 2,
        color: { argb: cellIndex === 2 ? "FF124C3B" : "FF1B2F29" },
      };
      cell.alignment = {
        horizontal: cellIndex === 1 ? "right" : "center",
        vertical: "middle",
        readingOrder: "rtl",
        wrapText: false,
      };
      cell.numFmt = cellIndex === 3 ? "0" : "@";
    });
    row.getCell(1).numFmt = "@";
  });

  const lastRow = entries.length + 1;
  if (entries.length) worksheet.autoFilter = `A1:D${lastRow}`;
  worksheet.pageSetup.printArea = `A1:D${lastRow}`;
  worksheet.headerFooter.oddFooter = `&C&"Tahoma,Regular"صفحة &P من &N`;
  worksheet.headerFooter.evenFooter = worksheet.headerFooter.oddFooter;
  worksheet.headerFooter.firstFooter = worksheet.headerFooter.oddFooter;
  return worksheet;
}

/**
 * Build the alternate workbook: one worksheet per intermediate stage, named
 * الصف الأول / الصف الثاني / الصف الثالث. Each sheet contains only that
 * stage's students with the same styled RTL columns as the single-sheet base.
 *
 * @param {ReturnType<typeof parseGuidanceRows>["records"]} records
 * @param {typeof import("exceljs")} ExcelJS
 * @param {{ now?: Date, seatStart?: number, seatMode?: string }} [options]
 * @returns {Promise<Uint8Array>}
 */
export async function buildAllStagesWorkbook(records, ExcelJS, options = {}) {
  if (!ExcelJS || typeof ExcelJS.Workbook !== "function") {
    throw new Error("ExcelJS is not available");
  }
  if (!Array.isArray(records) || records.length === 0) {
    throw new Error("No records to export");
  }

  const now = options.now instanceof Date ? options.now : new Date();
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "مساند ريمارك omr — مولّد قاعدة التصحيح الآلي";
  workbook.lastModifiedBy = "مساند ريمارك omr";
  workbook.created = now;
  workbook.modified = now;
  workbook.title = "قاعدة التصحيح الآلي - كل المراحل";
  workbook.subject = "قاعدة طلاب لكل مراحل المدرسة";
  workbook.description = "ثلاثة شيتات: الصف الأول، الصف الثاني، الصف الثالث";
  workbook.keywords = "قاعدة التصحيح الآلي, كل المراحل, ريمارك, نور";
  workbook.category = "قاعدة طلاب";
  workbook.company = "مساند ريمارك omr";
  workbook.manager = "";

  const seatNumbers = seatNumberSequence(
    records,
    options.seatStart ?? DEFAULT_SEAT_START,
    options.seatMode ?? DEFAULT_SEAT_MODE,
    options.stageSeatStarts ?? null,
  );
  for (const definition of STAGE_SHEET_DEFINITIONS) {
    const entries = records
      .map((record, index) => ({ record, seatNumber: seatNumbers[index] }))
      .filter(({ record }) => record.stageName === definition.stageName);
    addCorrectionStageSheet(workbook, entries, definition);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return buffer instanceof Uint8Array ? new Uint8Array(buffer) : new Uint8Array(buffer);
}
