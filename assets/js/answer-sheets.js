/**
 * OMR student answer-sheet generator (Canvas → PDF).
 *
 * The fixed header is a high-resolution crop of the supplied Word template
 * (same header in its Arabic and English versions); every dynamic section is
 * drawn with the same Calibri point sizes and the same AbuBttal Wael bubble
 * glyph size as the template. One A4 page is produced for each student, with
 * the student name, class and chosen subject printed in the header fields.
 */

export const ANSWER_SHEET_DEFAULTS = Object.freeze({
  ar: Object.freeze({ mcq: 30, essay: 1, trueFalse: 20, matching: 10 }),
  en: Object.freeze({ mcq: 30, essay: 1, trueFalse: 10, matching: 10 }),
});

export const ANSWER_SHEET_LIMITS = Object.freeze({
  mcq: Object.freeze({ min: 1, max: 30 }),
  essay: Object.freeze({ min: 1, max: 10 }),
  trueFalse: Object.freeze({ min: 1, max: 20 }),
  matching: Object.freeze({ min: 1, max: 20 }),
});

export const ANSWER_SHEET_RENDER_SCALE = 1.8;

const PAGE = Object.freeze({ width: 794, height: 1123, headerHeight: 321.45, bottom: 1110 });
const HEADER_SOURCE_SCALE = PAGE.width / 1722;
const TWIP = 1 / 15; // one twentieth of a point, expressed in 96-dpi CSS pixels
const PT = 4 / 3; // points → CSS pixels
const BODY_FONT = 'Calibri, "IBM Plex Sans Arabic", Tahoma, sans-serif';
const BUBBLE_FONT = '"AbuBttal Wael", "IBM Plex Sans Arabic", Tahoma, sans-serif';
const FONT_HEADING = `700 ${14 * PT}px ${BODY_FONT}`;
const FONT_LABEL = `400 ${12 * PT}px ${BODY_FONT}`;
const FONT_SCORE = `400 ${10 * PT}px ${BODY_FONT}`;
const FONT_BUBBLE = `400 ${12 * PT}px ${BUBBLE_FONT}`;
const FONT_HEADER_VALUE = `400 16px ${BODY_FONT}`;
const FONT_STUDENT_ID = `400 ${22 * PT}px ${BODY_FONT}`;
const FONT_BUBBLE_FALLBACK = `600 10.5px "IBM Plex Sans Arabic", Tahoma, sans-serif`;
const ANSWER_HEADER_URL = new URL("../img/answer-sheets/header-ar.png?v=1.16.0", import.meta.url).href;

const ARABIC_OPTIONS = ["أ", "ب", "ج", "د"];
const ENGLISH_OPTIONS = ["A", "B", "C", "D"];
const ARABIC_MATCH = ["أ", "ب", "ج", "د", "هـ", "و", "ز", "ح", "ط", "ي", "ك"];
const ENGLISH_MATCH = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"];
const SCORE_LABELS = ["20", "10", "9", "8", "7", "6", "5", "4", "3", "2", "1", "0.75", "0.50", "0.25", "0"];

// Code 39 module patterns for the ten digits, plus the * start/stop delimiter.
// Each digit character is followed by a narrow (single-module) space.
const CODE39_DIGIT_BITS = [
  "101000111011101",
  "111010001010111",
  "101110001010111",
  "111011100010101",
  "101000111010111",
  "111010001110101",
  "101110001110101",
  "101000101110111",
  "111010001011101",
  "101110001011101",
];
const CODE39_STAR_BITS = "1000101110111010";

export function code39Bits(value) {
  const digits = String(value ?? "").trim();
  if (!/^\d+$/.test(digits)) throw new Error("Code 39 barcode supports digits only.");
  let bits = CODE39_STAR_BITS;
  for (const digit of digits) bits += CODE39_DIGIT_BITS[Number(digit)] + "0";
  return bits + CODE39_STAR_BITS;
}

// Column widths in twips, in Word XML order. The tables in both supplied
// templates are right-to-left, so column 0 is the right-most column on paper.
const GRID_WIDTHS = {
  ar: [540, 540, 504, 507, 540, 506, 507, 540, 540, 509, 508, 508, 507, 531, 606, 606, 606, 511, 511, 511, 441],
  en: [404, 470, 470, 470, 505, 576, 490, 523, 506, 506, 506, 507, 564, 495, 507, 529, 529, 528, 501, 596, 284],
};

function columnCenters(widths) {
  const centers = new Array(widths.length);
  let x = (PAGE.width - widths.reduce((sum, width) => sum + width, 0) * TWIP) / 2;
  for (let index = widths.length - 1; index >= 0; index -= 1) {
    const width = widths[index] * TWIP;
    centers[index] = x + width / 2;
    x += width;
  }
  return centers;
}

const CENTERS = { ar: columnCenters(GRID_WIDTHS.ar), en: columnCenters(GRID_WIDTHS.en) };

// Reading-order groups: Arabic right→left, English left→right, exactly as the
// two supplied templates lay their 30 multiple-choice questions out.
const MCQ_GROUPS = {
  ar: [
    { label: 1, options: [2, 3, 4, 5] },
    { label: 8, options: [9, 10, 11, 12] },
    { label: 15, options: [16, 17, 18, 19] },
  ],
  en: [
    { label: 19, options: [18, 17, 16, 15] },
    { label: 12, options: [11, 10, 9, 8] },
    { label: 5, options: [4, 3, 2, 1] },
  ],
};

// The two true/false columns in the Arabic template and the single T/F column
// in the English template. Matching bubbles are stored in reading order.
const LOWER_GROUPS = {
  ar: {
    tf: [
      { label: 0, bubbles: [1, 2] },
      { label: 4, bubbles: [5, 6] },
    ],
    tfChars: ["ص", "خ"],
    tfCols: 10,
    match: { label: 8, bubbles: [9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19] },
    matchChars: ARABIC_MATCH,
    headingCenters: [644.3, 271.8],
  },
  en: {
    tf: [{ label: 18, bubbles: [17, 16] }],
    tfChars: ["T", "F"],
    tfCols: 1,
    match: { label: 12, bubbles: [11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1] },
    matchChars: ENGLISH_MATCH,
    headingCenters: [158.3, 517.4],
  },
};

const ROW_HEIGHTS = {
  ar: {
    mcqHeading: 316 * TWIP,
    mcqGap: 316 * TWIP,
    mcqRows: Array(10).fill(397 * TWIP),
    lowerHeading: 397 * TWIP,
    lowerGap: 397 * TWIP,
    lowerRows: Array(20).fill(397 * TWIP),
    essayHeading: 397 * TWIP,
    essayBubble: 397 * TWIP,
    essayLabel: 397 * TWIP,
  },
  en: {
    subjectiveHeading: 362 * TWIP,
    subjectiveBubble: 500 * TWIP,
    subjectiveLabel: 550 * TWIP,
    mcqHeading: 362 * TWIP,
    mcqGap: 362 * TWIP,
    mcqRows: [362, 362, 362, 362, 362, 362, 393, 393, 362, 362].map((twips) => twips * TWIP),
    lowerHeading: 362 * TWIP,
    lowerGap: 362 * TWIP,
    lowerRows: [362, 393, 393, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362, 362].map(
      (twips) => twips * TWIP,
    ),
  },
};

let headerImagePromise = null;
let bubbleFontReady = false;
let bubbleFontChecked = false;

function validateVersion(version) {
  if (version !== "ar" && version !== "en") throw new Error("نسخة ورقة الإجابة غير معروفة.");
}

export function normalizeAnswerSheetCounts(counts, version = "ar") {
  validateVersion(version);
  const normalized = {};
  const names = {
    mcq: "فقرات الاختيار من متعدد",
    essay: "فقرات السؤال المقالي",
    trueFalse: "فقرات السؤال صح وخطأ",
    matching: "فقرات سؤال المزاوجة",
  };
  for (const key of Object.keys(ANSWER_SHEET_LIMITS)) {
    const limit = ANSWER_SHEET_LIMITS[key];
    const value = Number(counts?.[key]);
    if (!Number.isInteger(value) || value < limit.min || value > limit.max) {
      throw new RangeError(`عدد ${names[key]} يجب أن يكون بين ${limit.min} و${limit.max}.`);
    }
    normalized[key] = value;
  }
  return normalized;
}

function safeFilePart(value, fallback) {
  return String(value ?? "")
    .replace(/[\\/:*?"<>|]/g, " - ")
    .replace(/\s+/gu, " ")
    .trim()
    .slice(0, 70) || fallback;
}

export function answerSheetFileName({ version = "ar", stageName, subject }) {
  validateVersion(version);
  const suffix = version === "en" ? " - النسخة الإنجليزية" : "";
  return `أوراق إجابات الطلاب - ${safeFilePart(stageName, "المرحلة")} - ${safeFilePart(subject, "المادة")}${suffix}.pdf`;
}

function loadImage(url) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.decoding = "async";
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("Could not load the answer-sheet header"));
    image.src = url;
  });
}

function getHeaderImage() {
  if (!headerImagePromise) {
    headerImagePromise = loadImage(ANSWER_HEADER_URL).catch((error) => {
      headerImagePromise = null;
      throw error;
    });
  }
  return headerImagePromise;
}

async function prepareFonts() {
  if (!bubbleFontChecked) {
    bubbleFontChecked = true;
    try {
      await document.fonts.load(`${12 * PT}px "AbuBttal Wael"`, "أ ب ج د ص خ A B C D {");
      const loaded = Array.from(document.fonts).some(
        (face) => face.family.replace(/["']/g, "") === "AbuBttal Wael" && face.status === "loaded",
      );
      bubbleFontReady = loaded;
    } catch {
      bubbleFontReady = false;
    }
  }
  if (document.fonts.ready) await document.fonts.ready;
}

function questionLabel(number) {
  return `${number}-`;
}

function setText(ctx, text, x, y, options = {}) {
  const { font = FONT_LABEL, align = "center", direction = "ltr", color = "#000000" } = options;
  ctx.save();
  ctx.font = font;
  ctx.textAlign = align;
  ctx.textBaseline = "middle";
  ctx.direction = direction;
  ctx.fillStyle = color;
  ctx.fillText(text, x, y);
  ctx.restore();
}

function drawHeading(ctx, text, x, y, direction, underline) {
  ctx.save();
  ctx.font = FONT_HEADING;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.direction = direction;
  ctx.fillStyle = "#000000";
  ctx.fillText(text, x, y);
  if (underline) {
    const width = ctx.measureText(text).width;
    ctx.strokeStyle = "#000000";
    ctx.lineWidth = 1.25;
    ctx.beginPath();
    ctx.moveTo(x - width / 2, y + 9.2);
    ctx.lineTo(x + width / 2, y + 9.2);
    ctx.stroke();
  }
  ctx.restore();
}

function drawFallbackBubble(ctx, char, x, y) {
  ctx.save();
  ctx.beginPath();
  ctx.arc(x, y, 7.55, 0, Math.PI * 2);
  ctx.fillStyle = "#ffffff";
  ctx.fill();
  ctx.strokeStyle = "#000000";
  ctx.lineWidth = 1.15;
  ctx.stroke();
  if (char !== "{") {
    setText(ctx, char, x, y + 0.55, {
      font: FONT_BUBBLE_FALLBACK,
      direction: "ltr",
    });
  }
  ctx.restore();
}

function drawBubble(ctx, char, x, y) {
  if (bubbleFontReady && char !== "{") {
    setText(ctx, char, x, y, { font: FONT_BUBBLE, direction: "ltr" });
    return;
  }
  drawFallbackBubble(ctx, char, x, y);
}

function fitTextSize(ctx, text, maxWidth, startSize, minSize, family = BODY_FONT, weight = 400) {
  let size = startSize;
  while (size > minSize) {
    ctx.font = `${weight} ${size}px ${family}`;
    if (ctx.measureText(text).width <= maxWidth) break;
    size -= 0.25;
  }
  return size;
}

function drawHeaderValue(ctx, text, right, baseline, maxWidth, startSize, minSize) {
  const value = String(text || "").trim();
  if (!value) return;
  ctx.save();
  ctx.direction = "rtl";
  ctx.textAlign = "right";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";
  const size = fitTextSize(ctx, value, maxWidth, startSize, minSize);
  ctx.font = `400 ${size}px ${BODY_FONT}`;
  ctx.fillText(value, right, baseline);
  ctx.restore();
}

function clearHeaderRect(ctx, sourceX, sourceY, sourceWidth, sourceHeight) {
  ctx.save();
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(
    sourceX * HEADER_SOURCE_SCALE,
    sourceY * HEADER_SOURCE_SCALE,
    sourceWidth * HEADER_SOURCE_SCALE,
    sourceHeight * HEADER_SOURCE_SCALE,
  );
  ctx.restore();
}

function wrapCanvasWords(ctx, text, maxWidth) {
  const lines = [];
  let line = "";
  for (const word of text.split(/\s+/).filter(Boolean)) {
    const candidate = line ? `${line} ${word}` : word;
    if (line && ctx.measureText(candidate).width > maxWidth) {
      lines.push(line);
      line = word;
    } else {
      line = candidate;
    }
  }
  if (line) lines.push(line);
  return lines;
}

function drawSchoolName(ctx, rawSchoolName) {
  const schoolName = String(rawSchoolName ?? "").replace(/\s+/gu, " ").trim();
  clearHeaderRect(ctx, 1382, 430, 252, 70);
  if (!schoolName) return;

  const centerX = 1508 * HEADER_SOURCE_SCALE;
  const maxWidth = 111;
  ctx.save();
  ctx.direction = "rtl";
  ctx.textAlign = "center";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";

  ctx.font = `700 ${10 * PT}px ${BODY_FONT}`;
  if (ctx.measureText(schoolName).width <= maxWidth) {
    ctx.fillText(schoolName, centerX, 212.1);
    ctx.restore();
    return;
  }

  let chosen = null;
  for (const size of [12, 11.5, 11, 10.5, 10, 9.5, 9]) {
    ctx.font = `700 ${size}px ${BODY_FONT}`;
    const lines = wrapCanvasWords(ctx, schoolName, maxWidth);
    if (lines.length <= 2 && lines.every((line) => ctx.measureText(line).width <= maxWidth + 0.5)) {
      chosen = { size, lines };
      break;
    }
  }
  if (!chosen) {
    chosen = { size: 9, lines: wrapCanvasWords(ctx, schoolName, maxWidth).slice(0, 2) };
  }

  ctx.font = `700 ${chosen.size}px ${BODY_FONT}`;
  if (chosen.lines.length === 1) {
    ctx.fillText(chosen.lines[0], centerX, 212.1);
    ctx.restore();
    return;
  }

  const [firstLine, secondLine] = chosen.lines;
  const ascent = Math.max(
    ctx.measureText(firstLine).actualBoundingBoxAscent || chosen.size * 0.8,
    ctx.measureText(secondLine).actualBoundingBoxAscent || chosen.size * 0.8,
  );
  const descent = Math.max(
    ctx.measureText(firstLine).actualBoundingBoxDescent || chosen.size * 0.2,
    ctx.measureText(secondLine).actualBoundingBoxDescent || chosen.size * 0.2,
  );
  const lineHeight = Math.max(chosen.size + 3.2, 14);
  const minimumBaseline = 198.5 + ascent;
  const maximumBaseline = 230.2 - lineHeight - descent;
  const baseline = Math.min(
    Math.max(212.1 - (lineHeight + descent - ascent) / 2, minimumBaseline),
    maximumBaseline,
  );
  ctx.fillText(firstLine, centerX, baseline);
  ctx.fillText(secondLine, centerX, baseline + lineHeight);
  ctx.restore();
}

function drawStudentIdText(ctx, rawStudentId) {
  const studentId = String(rawStudentId ?? "").replace(/\D/g, "");
  clearHeaderRect(ctx, 300, 288, 450, 80);
  if (!studentId) return;

  ctx.save();
  const size = fitTextSize(ctx, studentId, 195, 22 * PT, 14, BODY_FONT, 400);
  ctx.font = `400 ${size}px ${BODY_FONT}`;
  ctx.direction = "ltr";
  ctx.textAlign = "center";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";
  ctx.fillText(studentId, 522.5 * HEADER_SOURCE_SCALE, 346.6 * HEADER_SOURCE_SCALE);
  ctx.restore();
}

function drawStudentBarcode(ctx, rawStudentId) {
  const studentId = String(rawStudentId ?? "").replace(/\D/g, "");
  clearHeaderRect(ctx, 130, 85, 770, 160);
  if (!studentId) return;

  const bits = code39Bits(studentId);
  const maxWidth = 308;
  const moduleWidth = Math.min(1.65, maxWidth / bits.length);
  const left = 522.5 * HEADER_SOURCE_SCALE - (moduleWidth * bits.length) / 2;
  const top = 117 * HEADER_SOURCE_SCALE;
  const height = 84 * HEADER_SOURCE_SCALE;
  ctx.save();
  ctx.fillStyle = "#000000";
  let index = 0;
  while (index < bits.length) {
    if (bits[index] !== "1") {
      index += 1;
      continue;
    }
    let end = index + 1;
    while (end < bits.length && bits[end] === "1") end += 1;
    ctx.fillRect(left + index * moduleWidth, top, (end - index) * moduleWidth + 0.02, height);
    index = end;
  }
  ctx.restore();
}

function drawStudentHeader(ctx, student, subject, schoolName) {
  // Baselines and right-hand edges were measured from the Word-rendered
  // template header. The printed labels stay untouched; we only add values.
  drawSchoolName(ctx, schoolName);
  drawStudentIdText(ctx, student.studentId);
  drawStudentBarcode(ctx, student.studentId);
  if (student.seatNumber !== undefined && student.seatNumber !== null) {
    drawHeaderValue(ctx, String(student.seatNumber), 325.1, 234.5, 184, 18.66, 13.3);
  }
  drawHeaderValue(ctx, student.name, 390.6, 199.3, 250, 16, 12);
  drawHeaderValue(ctx, student.classLabel, 355.5, 268.4, 214, 18.66, 13.3);
  drawHeaderValue(ctx, subject, 368.5, 304.9, 224, 18.66, 13.3);
}

function mcqRowHeights(version) {
  return ROW_HEIGHTS[version].mcqRows;
}

function mcqRowCount(counts) {
  return Math.min(10, counts.mcq);
}

function mcqSectionHeight(version, counts) {
  const geometry = ROW_HEIGHTS[version];
  const rows = mcqRowCount(counts);
  const heights = mcqRowHeights(version);
  return (
    geometry.mcqHeading +
    geometry.mcqGap +
    heights.slice(0, rows).reduce((sum, height) => sum + height, 0) +
    geometry.mcqHeading
  );
}

function drawMcqSection(ctx, version, counts, top) {
  const geometry = ROW_HEIGHTS[version];
  const centers = CENTERS[version];
  const rows = mcqRowCount(counts);
  const heights = mcqRowHeights(version);
  const direction = version === "ar" ? "rtl" : "ltr";
  const options = version === "ar" ? ARABIC_OPTIONS : ENGLISH_OPTIONS;

  drawHeading(
    ctx,
    version === "ar" ? "اختياري من متعدد" : "Multiple Choice",
    PAGE.width / 2,
    top + geometry.mcqHeading / 2,
    direction,
    version === "en",
  );

  let rowTop = top + geometry.mcqHeading + geometry.mcqGap;
  for (let row = 0; row < rows; row += 1) {
    const rowHeight = heights[row];
    const centerY = rowTop + rowHeight / 2;
    MCQ_GROUPS[version].forEach((group, groupIndex) => {
      const number = groupIndex * 10 + row + 1;
      if (number > counts.mcq) return;
      setText(ctx, questionLabel(number), centers[group.label], centerY, {
        font: FONT_LABEL,
        direction,
      });
      group.options.forEach((column, optionIndex) => {
        drawBubble(ctx, options[optionIndex], centers[column], centerY);
      });
    });
    rowTop += rowHeight;
  }
}

function lowerRowHeights(version, count) {
  const geometry = ROW_HEIGHTS[version];
  const heights = [];
  for (let index = 0; index < count; index += 1) {
    if (index < geometry.lowerRows.length) heights.push(geometry.lowerRows[index]);
    else heights.push(geometry.lowerRows[geometry.lowerRows.length - 1]);
  }
  return heights;
}

function lowerRowCount(version, counts) {
  if (version === "en") return Math.max(counts.trueFalse, counts.matching);
  const tfRows = counts.trueFalse <= 10 ? counts.trueFalse : Math.max(10, counts.trueFalse - 10);
  return Math.max(tfRows, counts.matching);
}

function lowerSectionHeight(version, counts) {
  const geometry = ROW_HEIGHTS[version];
  const rows = lowerRowHeights(version, lowerRowCount(version, counts));
  return (
    geometry.lowerHeading +
    geometry.lowerGap +
    rows.reduce((sum, height) => sum + height, 0) +
    geometry.lowerHeading
  );
}

function drawLowerSection(ctx, version, counts, top) {
  const geometry = ROW_HEIGHTS[version];
  const centers = CENTERS[version];
  const groups = LOWER_GROUPS[version];
  const direction = version === "ar" ? "rtl" : "ltr";

  drawHeading(
    ctx,
    version === "ar" ? "الصواب والخطأ" : "True / False",
    groups.headingCenters[0],
    top + geometry.lowerHeading / 2,
    direction,
    true,
  );
  drawHeading(
    ctx,
    version === "ar" ? "المزاوجة" : "Match",
    groups.headingCenters[1],
    top + geometry.lowerHeading / 2,
    direction,
    true,
  );

  const rows = lowerRowHeights(version, lowerRowCount(version, counts));
  let rowTop = top + geometry.lowerHeading + geometry.lowerGap;
  for (let row = 0; row < rows.length; row += 1) {
    const centerY = rowTop + rows[row] / 2;

    groups.tf.forEach((group, columnIndex) => {
      const number = row + 1 + columnIndex * groups.tfCols;
      if (number > counts.trueFalse) return;
      setText(ctx, questionLabel(number), centers[group.label], centerY, {
        font: FONT_LABEL,
        direction,
      });
      group.bubbles.forEach((column, bubbleIndex) => {
        drawBubble(ctx, groups.tfChars[bubbleIndex], centers[column], centerY);
      });
    });

    if (row < counts.matching) {
      setText(ctx, questionLabel(row + 1), centers[groups.match.label], centerY, {
        font: FONT_LABEL,
        direction,
      });
      groups.match.bubbles.forEach((column, bubbleIndex) => {
        drawBubble(ctx, groups.matchChars[bubbleIndex], centers[column], centerY);
      });
    }
    rowTop += rows[row];
  }
}

function essaySectionHeight(version, counts) {
  const geometry = ROW_HEIGHTS[version];
  if (version === "ar") {
    return geometry.essayHeading + counts.essay * (geometry.essayBubble + geometry.essayLabel);
  }
  return geometry.subjectiveHeading + counts.essay * (geometry.subjectiveBubble + geometry.subjectiveLabel);
}

function drawEssaySection(ctx, version, counts, top) {
  const geometry = ROW_HEIGHTS[version];
  const centers = CENTERS[version];
  const direction = version === "ar" ? "rtl" : "ltr";
  const headingHeight = version === "ar" ? geometry.essayHeading : geometry.subjectiveHeading;
  const bubbleHeight = version === "ar" ? geometry.essayBubble : geometry.subjectiveBubble;
  const labelHeight = version === "ar" ? geometry.essayLabel : geometry.subjectiveLabel;
  const bubbleColumns = version === "ar" ? [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17] : [4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18];
  const itemLabelColumn = version === "ar" ? 0 : 2;

  drawHeading(
    ctx,
    version === "ar" ? "خاص بالمعلمة : السؤال المقالي" : "Subjective",
    PAGE.width / 2,
    top + headingHeight / 2,
    direction,
    true,
  );

  for (let item = 0; item < counts.essay; item += 1) {
    const pairTop = top + headingHeight + item * (bubbleHeight + labelHeight);
    const bubbleCenter = pairTop + bubbleHeight / 2;
    if (counts.essay > 1) {
      setText(ctx, questionLabel(item + 1), centers[itemLabelColumn], bubbleCenter, {
        font: FONT_LABEL,
        direction,
      });
    }
    bubbleColumns.forEach((column) => drawBubble(ctx, "{", centers[column], bubbleCenter));

    const labelCenter = pairTop + bubbleHeight + labelHeight / 2;
    bubbleColumns.forEach((column, scoreIndex) => {
      setText(ctx, SCORE_LABELS[scoreIndex], centers[column], labelCenter, {
        font: FONT_SCORE,
        direction,
      });
    });
  }
}

function buildSections(version, counts) {
  const mcq = {
    height: mcqSectionHeight(version, counts),
    draw: (ctx, top) => drawMcqSection(ctx, version, counts, top),
  };
  const lower = {
    height: lowerSectionHeight(version, counts),
    draw: (ctx, top) => drawLowerSection(ctx, version, counts, top),
  };
  const essay = {
    height: essaySectionHeight(version, counts),
    draw: (ctx, top) => drawEssaySection(ctx, version, counts, top),
  };
  return version === "ar" ? [mcq, lower, essay] : [essay, mcq, lower];
}

function layoutStudentPages(version, counts) {
  const available = PAGE.bottom - PAGE.headerHeight;
  const pages = [];
  let current = [];
  let y = PAGE.headerHeight;
  for (const section of buildSections(version, counts)) {
    if (section.height > available + 0.01) {
      throw new Error("الأعداد المختارة أكبر من سعة ورقة الإجابة.");
    }
    if (current.length && y + section.height > PAGE.bottom) {
      pages.push(current);
      current = [];
      y = PAGE.headerHeight;
    }
    current.push({ section, y });
    y += section.height;
  }
  if (current.length) pages.push(current);
  return pages;
}

function drawAnswerSheetPage(canvas, headerImage, version, counts, layout, student, subject, schoolName, scale) {
  const width = Math.round(PAGE.width * scale);
  const height = Math.round(PAGE.height * scale);
  if (canvas.width !== width) canvas.width = width;
  if (canvas.height !== height) canvas.height = height;
  const ctx = canvas.getContext("2d");
  ctx.setTransform(scale, 0, 0, scale, 0, 0);
  ctx.clearRect(0, 0, PAGE.width, PAGE.height);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, PAGE.width, PAGE.height);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = "high";
  ctx.drawImage(headerImage, 0, 0, PAGE.width, PAGE.headerHeight);
  drawStudentHeader(ctx, student, subject, schoolName);
  for (const item of layout) item.section.draw(ctx, item.y);
}

/**
 * Render all students of the chosen stage into one PDF: one independent
 * answer sheet per student, with the student name printed on every page of
 * that student's sheet.
 *
 * @param {object} options
 * @param {"ar"|"en"} [options.version]
 * @param {{mcq:number,essay:number,trueFalse:number,matching:number}} options.counts
 * @param {Array<{name:string,classLabel:string}>} options.students
 * @param {string} options.stageName
 * @param {string} options.subject
 * @param {string} options.schoolName
 * @param {typeof import("../vendor/jspdf.umd.min.js").jsPDF} options.jsPDF
 * @param {(done:number,total:number)=>void} [options.onProgress]
 */
export async function createAnswerSheetPdf(options) {
  const version = options.version || "ar";
  validateVersion(version);
  const counts = normalizeAnswerSheetCounts(options.counts, version);
  const students = options.students || [];
  if (!students.length) throw new Error("لا يوجد طلاب في المرحلة المختارة.");
  if (!options.jsPDF) throw new Error("jsPDF is not available");
  if (!options.subject) throw new Error("اختر المادة أولًا.");
  const schoolName = String(options.schoolName ?? "").replace(/\s+/gu, " ").trim();
  if (!schoolName) throw new Error("اسم المدرسة غير موجود في الورقة الأولى.");

  await prepareFonts();
  const headerImage = await getHeaderImage();
  const pages = layoutStudentPages(version, counts);
  const pdf = new options.jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: "a4",
    compress: true,
  });
  pdf.setProperties({
    title: `أوراق إجابات الطلاب - ${options.stageName} - ${options.subject}`,
    subject: `أوراق إجابات OMR لطلاب ${options.stageName} - ${options.subject} — ${schoolName}`,
    author: "مساند ريمارك omr",
    creator: "مساند ريمارك omr — مولّد أوراق إجابات الطلاب",
    keywords: "OMR, ريمارك, أوراق إجابات, مساند ريمارك omr",
  });

  const canvas = document.createElement("canvas");
  const scale = options.scale || ANSWER_SHEET_RENDER_SCALE;
  const imageType = options.imageType || "image/jpeg";
  const quality = options.quality ?? 0.82;
  let pageIndex = 0;
  for (let studentIndex = 0; studentIndex < students.length; studentIndex += 1) {
    options.onProgress?.(studentIndex + 1, students.length);
    await new Promise((resolve) => setTimeout(resolve, 0));
    const student = students[studentIndex];
    for (const layout of pages) {
      drawAnswerSheetPage(canvas, headerImage, version, counts, layout, student, options.subject, schoolName, scale);
      const imageData = canvas.toDataURL(imageType, quality);
      const format = imageType === "image/png" ? "PNG" : "JPEG";
      if (pageIndex === 0) pdf.addImage(imageData, format, 0, 0, 210, 297, undefined, "FAST");
      else {
        pdf.addPage("a4", "portrait");
        pdf.addImage(imageData, format, 0, 0, 210, 297, undefined, "FAST");
      }
      pageIndex += 1;
    }
  }
  canvas.width = 1;
  canvas.height = 1;
  return { blob: pdf.output("blob"), pageCount: pageIndex, students: students.length };
}
