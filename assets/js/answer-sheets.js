/**
 * Student answer-sheet generator.
 *
 * The two DOCX files in assets/templates are the supplied central-exam
 * templates with their second table switched from an absolutely-positioned
 * table to a normal flowing table (so varying row counts can paginate
 * correctly). Everything else is edited in the browser with JSZip: bubble
 * fonts, sizes, headers, instructions and barcodes stay untouched.
 */

export const ANSWER_SHEET_DEFAULTS = Object.freeze({
  ar: Object.freeze({ essay: 1, trueFalse: 20, matching: 10 }),
  en: Object.freeze({ essay: 1, trueFalse: 10, matching: 10 }),
});

export const ANSWER_SHEET_LIMITS = Object.freeze({
  essay: Object.freeze({ min: 1, max: 10 }),
  trueFalse: Object.freeze({ min: 1, max: 20 }),
  matching: Object.freeze({ min: 1, max: 20 }),
});

const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const ARABIC_BUBBLES = ["أ", "ب", "ج", "د", "هـ", "و", "ز", "ح", "ط", "ي", "ك"];
const ENGLISH_BUBBLES = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"];
const ENGLISH_MCQ_OPTIONS = ["D", "C", "B", "A"];

function column(element, localName) {
  return Array.from(element.children).filter((child) => child.localName === localName);
}

function rowsOf(table) {
  return column(table, "tr");
}

function cellsOf(row) {
  return column(row, "tc");
}

function setCellText(cell, value) {
  const texts = cell.getElementsByTagNameNS(WORD_NS, "t");
  if (!texts.length) return false;
  texts[0].textContent = value;
  for (let index = 1; index < texts.length; index += 1) texts[index].textContent = "";
  return true;
}

function clearCellText(cell) {
  const texts = cell.getElementsByTagNameNS(WORD_NS, "t");
  for (const text of Array.from(texts)) text.textContent = "";
}

function appendTextNode(doc, parent, value, runPrototype) {
  const paragraph = parent.getElementsByTagNameNS(WORD_NS, "p")[0];
  if (!paragraph) throw new Error("Answer sheet cell has no paragraph");
  const run = runPrototype
    ? runPrototype.cloneNode(true)
    : doc.createElementNS(WORD_NS, "w:r");
  let textNode = run.getElementsByTagNameNS(WORD_NS, "t")[0];
  if (!textNode) {
    textNode = doc.createElementNS(WORD_NS, "w:t");
    run.appendChild(textNode);
  }
  textNode.textContent = value;
  paragraph.appendChild(run);
  return run;
}

function insertRowsBefore(table, cursor, rows) {
  for (const row of rows) table.insertBefore(row, cursor);
}

function validateVersion(version) {
  if (version !== "ar" && version !== "en") throw new Error("نسخة ورقة الإجابة غير معروفة.");
}

export function normalizeAnswerSheetCounts(counts, version = "ar") {
  validateVersion(version);
  const normalized = {
    essay: Number(counts?.essay),
    trueFalse: Number(counts?.trueFalse),
    matching: Number(counts?.matching),
  };
  for (const key of Object.keys(ANSWER_SHEET_LIMITS)) {
    const limit = ANSWER_SHEET_LIMITS[key];
    if (!Number.isInteger(normalized[key]) || normalized[key] < limit.min || normalized[key] > limit.max) {
      const label = { essay: "فقرات السؤال المقالي", trueFalse: "فقرات السؤال صح وخطأ", matching: "فقرات سؤال المزاوجة" }[key];
      throw new RangeError(`عدد ${label} يجب أن يكون بين ${limit.min} و${limit.max}.`);
    }
  }
  return normalized;
}

export function answerSheetFileName(version, counts) {
  validateVersion(version);
  const label = version === "en" ? "إنجليزي" : "عربي";
  return `ورقة إجابات الطلاب - ${label} - مقالي ${counts.essay} - صح وخطأ ${counts.trueFalse} - مزاوجة ${counts.matching}.docx`;
}

function mutateArabic(table, rows, counts) {
  const { essay, trueFalse, matching } = counts;
  const prototype = rows[15];
  const labelPrototype = cellsOf(prototype)[0].cloneNode(true);

  // T/F uses two columns of up to ten items. Matching has one column.
  const tfRows = trueFalse <= 10 ? trueFalse : Math.max(10, trueFalse - 10);
  const combinedRowCount = Math.max(tfRows, matching);
  const combinedRows = [];
  for (let index = 0; index < combinedRowCount; index += 1) {
    const row = prototype.cloneNode(true);
    const cells = cellsOf(row);
    for (const cell of cells) clearCellText(cell);
    if (index < Math.min(10, trueFalse)) {
      setCellText(cells[0], `${index + 1}-`);
      setCellText(cells[1], "ص");
      setCellText(cells[2], "خ");
    }
    if (10 + index < trueFalse) {
      setCellText(cells[4], `${11 + index}-`);
      setCellText(cells[5], "ص");
      setCellText(cells[6], "خ");
    }
    if (index < matching) {
      setCellText(cells[8], `${index + 1}-`);
      ARABIC_BUBBLES.forEach((bubble, bubbleIndex) => setCellText(cells[9 + bubbleIndex], bubble));
    }
    combinedRows.push(row);
  }
  const combinedAnchor = rows[14];
  for (const old of rows.slice(15, 25)) table.removeChild(old);
  insertRowsBefore(table, combinedAnchor.nextSibling, combinedRows);

  const bubblePrototype = rows[27];
  const labelRowPrototype = rows[28];
  const essayCursor = labelRowPrototype.nextSibling;
  for (const old of [bubblePrototype, labelRowPrototype]) table.removeChild(old);
  const essayRows = [];
  for (let index = 0; index < essay; index += 1) {
    const bubbleRow = bubblePrototype.cloneNode(true);
    if (essay > 1) {
      const labelCell = labelPrototype.cloneNode(true);
      setCellText(labelCell, `${index + 1}-`);
      bubbleRow.replaceChild(labelCell, cellsOf(bubbleRow)[0]);
    }
    essayRows.push(bubbleRow, labelRowPrototype.cloneNode(true));
  }
  insertRowsBefore(table, essayCursor, essayRows);
}

function mutateEnglish(doc, table, rows, counts) {
  const { essay, trueFalse, matching } = counts;

  // The supplied English template shows B in the fourth bubble for rows 4+.
  // Restore the intended D option while keeping every glyph size/position.
  for (let index = 5; index <= 14; index += 1) {
    const cells = cellsOf(rows[index]);
    for (const cellIndex of [1, 8, 15]) setCellText(cells[cellIndex], "D");
  }

  const prototype = rows[18];
  const lowerLabelCell = cellsOf(prototype)[18].cloneNode(true);
  const runPrototype = lowerLabelCell.getElementsByTagNameNS(WORD_NS, "r")[0]?.cloneNode(true) || null;
  const combinedRowCount = Math.max(trueFalse, matching);
  const combinedRows = [];
  for (let index = 0; index < combinedRowCount; index += 1) {
    const row = prototype.cloneNode(true);
    const cells = cellsOf(row);
    for (const cell of cells) clearCellText(cell);
    if (index < trueFalse) {
      setCellText(cells[18], `${index + 1}-`);
      setCellText(cells[17], "T");
      setCellText(cells[16], "F");
    }
    if (index < matching) {
      setCellText(cells[12], `${index + 1}-`);
      ENGLISH_BUBBLES.forEach((bubble, bubbleIndex) => {
        setCellText(cells[11 - bubbleIndex], bubble);
      });
    }
    combinedRows.push(row);
  }
  for (const old of rows.slice(18, 28)) table.removeChild(old);
  const combinedCursor = rows[17].nextSibling;
  insertRowsBefore(table, combinedCursor, combinedRows);

  const bubblePrototype = rows[1];
  const labelPrototype = rows[2];
  const essayCursor = labelPrototype.nextSibling;
  for (const old of [bubblePrototype, labelPrototype]) table.removeChild(old);
  const essayRows = [];
  for (let index = 0; index < essay; index += 1) {
    const bubbleRow = bubblePrototype.cloneNode(true);
    if (essay > 1) {
      const labelCell = cellsOf(prototype)[18].cloneNode(true);
      clearCellText(labelCell);
      appendTextNode(doc, labelCell, `${index + 1}-`, runPrototype);
      bubbleRow.replaceChild(labelCell, cellsOf(bubbleRow)[2]);
    }
    essayRows.push(bubbleRow, labelPrototype.cloneNode(true));
  }
  insertRowsBefore(table, essayCursor, essayRows);
}

/**
 * Build one printable blank answer sheet DOCX from the supplied template.
 * @param {"ar"|"en"} version
 * @param {{essay:number,trueFalse:number,matching:number}} rawCounts
 * @returns {Promise<{blob: Blob, fileName: string, counts: object}>}
 */
export async function buildAnswerSheetDocx({ version = "ar", counts } = {}) {
  validateVersion(version);
  const normalized = normalizeAnswerSheetCounts(counts, version);
  if (!window.JSZip) throw new Error("تعذّر تحميل أداة إنشاء ملفات Word.");

  const templateUrl = new URL(`../templates/answer-sheet-${version}.docx`, import.meta.url);
  const response = await fetch(templateUrl, { cache: "no-store" });
  if (!response.ok) throw new Error("تعذّر تحميل قالب ورقة الإجابة.");
  const zip = await window.JSZip.loadAsync(await response.arrayBuffer());
  const documentEntry = zip.file("word/document.xml");
  if (!documentEntry) throw new Error("قالب ورقة الإجابة غير صالح.");
  const xml = await documentEntry.async("string");
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("تعذّر قراءة قالب ورقة الإجابة.");
  const table = doc.getElementsByTagNameNS(WORD_NS, "tbl")[1];
  if (!table) throw new Error("قالب ورقة الإجابة غير مكتمل.");
  const rows = rowsOf(table);
  if (version === "ar") mutateArabic(table, rows, normalized);
  else mutateEnglish(doc, table, rows, normalized);

  const serialized = new XMLSerializer().serializeToString(doc);
  const bodyXml = serialized.replace(/^<\?xml[^>]*>\s*/, "");
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${bodyXml}`);
  const blob = await zip.generateAsync({ type: "blob", mimeType: DOCX_MIME, compression: "DEFLATE" });
  return { blob, fileName: answerSheetFileName(version, normalized), counts: normalized };
}
