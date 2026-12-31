/**
 * OMR student answer-sheet generator (Canvas → PDF).
 *
 * The two supplied 1448 exam forms are used as complete high-resolution A4
 * backgrounds — "all subjects" in Arabic and the English form. The complete
 * English page is fitted slightly inside A4 so Q5 Writing and its score
 * bubbles remain visible. In the Arabic form the question block is moved
 * 40px upward, the Q1 item numbers are centered on the bubble rows, and the
 * Q1–Q3 answer rows are moved 20px down to balance their top and bottom gaps.
 * Every border of the top student-data table is removed so it cannot interfere
 * with scanning, and the civil-record label is printed without its colon.
 * In the English form the Q1–Q4 answer blocks are moved 4, 15, 2 and 14px
 * downward respectively, and the irregular B.Match columns are aligned to
 * their normal row grids, balancing the gaps under the shaded headings; Q3
 * later receives 8px more clear space above and below, and Q4 is rebuilt as
 * two centered columns of five. Every English question number is placed at a
 * uniform small gap from its A bubble. Q1 finally gains 7px more on top and
 * 13px below, giving it 18px clear space in both directions. Its civil-record
 * colon is removed too. In the Arabic form the + separator is removed from the
 * essay grade column and its enclosing box is extended 30px downward; the
 * 0–10 circles are then raised 10px within that box, and the large written-
 * answer rectangle is extended downward to the same bottom edge. Its 13
 * dotted lines move down 28px to centre them vertically in the enlarged box.
 * All Arabic bubble labels ج/ح/خ use regular-weight contextual word-initial
 * forms; no tatweel is appended, so the correction does not add a stroke.
 * In both forms the seat-number barcode is enlarged slightly and lifted, and
 * the غائب/غاش labels move down together with their circles. The English top
 * header also drops the two table frames around those labels and the question
 * model row.
 * Only the student identity fields and the school name are printed over the
 * remaining template; its questions, bubbles and instructions stay intact.
 */

import { TRIAL_ANSWER_LAYOUTS, pickTrialAnswerIndexes } from "./trial-answers.js?v=1.49.0";

// A 210mm-wide A4 page is about 794 CSS pixels wide (96 dpi), so 3.125
// produces a 2481×3509 px sheet: 300 dpi at print size.
export const ANSWER_SHEET_RENDER_SCALE = 3.125;
export const ANSWER_SHEET_JPEG_QUALITY = 0.95;
export const CIVIL_RECORD_NUMBER_FONT_SIZE = 17;
export const TRIAL_ANSWER_FILL_COLOR = "#4a4a4a";

const PAGE = Object.freeze({ width: 794, height: 1123 });
const TEMPLATE_WIDTH = 1654;
const TEMPLATE_HEIGHT = 2339;
// The corrected English page is 1654×2339 at 200 dpi. It is fitted to
// 1600×2263 inside the A4 canvas with 27px side margins and moved 30px upward
// to reduce the top whitespace while keeping Q5 Writing and its score bubbles
// on the page. Dynamic fields use the same transform.
const EN_TEMPLATE_SCALE = 1600 / TEMPLATE_WIDTH;
const EN_TEMPLATE_X_OFFSET = (27 * PAGE.width) / TEMPLATE_WIDTH;
const EN_TEMPLATE_Y_OFFSET = (-30 * PAGE.height) / TEMPLATE_HEIGHT;
const BODY_FONT = 'Calibri, "IBM Plex Sans Arabic", Tahoma, sans-serif';
const ANSWER_TEMPLATE_URLS = Object.freeze({
  ar: new URL("../img/answer-sheets/template-all-1448.png?v=1.49.0", import.meta.url).href,
  en: new URL("../img/answer-sheets/template-en-1448.png?v=1.49.0", import.meta.url).href,
});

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

function validateVersion(version) {
  if (version !== "ar" && version !== "en") throw new Error("نسخة ورقة الإجابة غير معروفة.");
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

export function trialAnswerSheetFileName({ version = "ar", classLabel, subject }) {
  validateVersion(version);
  const suffix = version === "en" ? " - النسخة الإنجليزية" : "";
  return `إجابات تجريبية - ${safeFilePart(classLabel, "الفصل")} - ${safeFilePart(subject, "المادة")}${suffix}.pdf`;
}

export function answerSheetVersionForSubject(subject) {
  return String(subject ?? "").trim() === "إنجليزي" ? "en" : "ar";
}

function x(sourceX) {
  return (sourceX * PAGE.width) / TEMPLATE_WIDTH;
}

function y(sourceY) {
  return (sourceY * PAGE.height) / TEMPLATE_HEIGHT;
}

const LABEL_FONT = '700 14px Arial, "IBM Plex Sans Arabic", Tahoma, sans-serif';
const STRIP_BASELINES = Object.freeze({ ar: 395.8, en: 400 });
const ESSAY_LINE_COUNT = 13;
// The Arabic background moves Q1–Q4 up 40px to close the gap below the header.
const AR_QUESTION_BLOCK_SHIFT = 40;
// The Arabic answer area is cleared from this source row downward, then bounded
// by a bottom edge that lines up with the teacher-grade box bottom at 2260–2263.
const AR_ESSAY_CLEAR_TOP = 2195;
const AR_ESSAY_BOX_BOTTOM = 2262;
// Downward shift of the 13 dotted answer lines: equalises the blank space
// above the first line and below the last line inside the extended box.
const AR_ESSAY_LINES_DOWN_SHIFT = 28;

function drawDottedRule(ctx, startSourceX, endSourceX, centerYSource, count) {
  const startX = x(startSourceX);
  const endX = x(endSourceX);
  const centerY = y(centerYSource);
  ctx.save();
  ctx.fillStyle = "#000000";
  for (let index = 0; index < count; index += 1) {
    const dotX = startX + ((endX - startX) * index) / (count - 1);
    ctx.beginPath();
    ctx.arc(dotX, centerY, 0.55, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}

function drawSignatureStrip(ctx, version) {
  // Redraw the labels and dotted rulers as one aligned row. In the supplied
  // Arabic form the name label was 16px lower and the signed colon wrapped.
  ctx.save();
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(x(60), y(360), x(920) - x(60), y(445) - y(360));
  ctx.restore();

  const baselineSource = STRIP_BASELINES[version];
  ctx.save();
  ctx.font = LABEL_FONT;
  ctx.direction = "rtl";
  ctx.textAlign = "center";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";
  ctx.fillText("اسم الطالب:", x(838.5), y(baselineSource));
  ctx.fillText("التوقيع:", x(version === "en" ? 267.5 : 271.5), y(baselineSource));
  ctx.restore();

  drawDottedRule(ctx, 321, 763, baselineSource - 1, 107);
  drawDottedRule(ctx, 79, 212, baselineSource - 1, 33);
}

function drawEssayWritingLines(ctx, version) {
  if (version !== "ar") return;

  // The supplied Word file anchors its 13-line dotted text box below the
  // essay table, so most of it falls beyond the page edge. Remove that
  // overflow and print the same 13 writing lines inside the essay answer box.
  // Leave the left “teacher only” grade column untouched so its bottom border
  // stays closed; only the answer area to its right needs clearing. The clear
  // starts above the old short bottom border so it can be replaced below.
  ctx.save();
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(
    x(246),
    y(AR_ESSAY_CLEAR_TOP),
    PAGE.width - x(246),
    PAGE.height - y(AR_ESSAY_CLEAR_TOP),
  );
  ctx.restore();

  const firstLineSource = 1592 - AR_QUESTION_BLOCK_SHIFT + AR_ESSAY_LINES_DOWN_SHIFT;
  const lastLineSource = 2206 - AR_QUESTION_BLOCK_SHIFT + AR_ESSAY_LINES_DOWN_SHIFT;
  for (let line = 0; line < ESSAY_LINE_COUNT; line += 1) {
    const lineSource = firstLineSource + (line * (lastLineSource - firstLineSource)) / (ESSAY_LINE_COUNT - 1);
    drawDottedRule(ctx, 309, 1558, lineSource, 203);
  }

  // Extend the large answer rectangle downward so its bottom edge matches the
  // teacher-grade rectangle, whose bottom occupies source rows 2260–2263.
  // These proportions reproduce the 2.8px source stroke of the template border.
  ctx.save();
  ctx.strokeStyle = "#000000";
  ctx.lineWidth = x(2.8);
  ctx.lineCap = "butt";
  ctx.lineJoin = "miter";
  ctx.beginPath();
  ctx.moveTo(x(276.9), y(2195));
  ctx.lineTo(x(276.9), y(AR_ESSAY_BOX_BOTTOM));
  ctx.lineTo(x(1587.1), y(AR_ESSAY_BOX_BOTTOM));
  ctx.lineTo(x(1587.1), y(2195));
  ctx.stroke();
  ctx.restore();
}

const TRIAL_BUBBLE_RADIUS = Object.freeze({ ar: 15, en: 14 });

function drawTrialAnswers(ctx, version, random) {
  const groups = TRIAL_ANSWER_LAYOUTS[version];
  const choices = pickTrialAnswerIndexes(groups, random);
  ctx.save();
  ctx.fillStyle = TRIAL_ANSWER_FILL_COLOR;
  for (let questionIndex = 0; questionIndex < groups.length; questionIndex += 1) {
    const [centerX, centerY] = groups[questionIndex][choices[questionIndex]];
    ctx.beginPath();
    ctx.arc(x(centerX), y(centerY), x(TRIAL_BUBBLE_RADIUS[version]), 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}

function loadImage(url) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.decoding = "async";
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("Could not load the answer-sheet template"));
    image.src = url;
  });
}

const templateImagePromises = new Map();

function getTemplateImage(version) {
  if (!templateImagePromises.has(version)) {
    templateImagePromises.set(
      version,
      loadImage(ANSWER_TEMPLATE_URLS[version]).catch((error) => {
        templateImagePromises.delete(version);
        throw error;
      }),
    );
  }
  return templateImagePromises.get(version);
}

async function prepareFonts() {
  if (document.fonts?.load) {
    const sample = "أول متوسط - 1 اسم الطالب 0123456789";
    await Promise.all(
      [`400 16px ${BODY_FONT}`, `600 16px ${BODY_FONT}`, `700 12px ${BODY_FONT}`].map((font) =>
        document.fonts.load(font, sample).catch(() => []),
      ),
    );
  }
  if (document.fonts?.ready) await document.fonts.ready;
}

function fitTextSize(ctx, text, maxWidth, startSize, minSize, weight = 400) {
  let size = startSize;
  while (size > minSize) {
    ctx.font = `${weight} ${size}px ${BODY_FONT}`;
    if (ctx.measureText(text).width <= maxWidth) break;
    size -= 0.25;
  }
  return Math.max(minSize, size);
}

function drawHeaderField(ctx, value, centerYSource, { startSize = 16.5, minSize = 10.2 } = {}) {
  const text = String(value ?? "").trim();
  if (!text) return;
  ctx.save();
  ctx.direction = "rtl";
  ctx.textAlign = "right";
  ctx.textBaseline = "middle";
  ctx.fillStyle = "#000000";
  const maxWidth = x(521 - 90);
  const size = fitTextSize(ctx, text, maxWidth, startSize, minSize);
  ctx.font = `400 ${size}px ${BODY_FONT}`;
  ctx.fillText(text, x(521), y(centerYSource));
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

function drawSchoolName(ctx, rawSchoolName, version) {
  const schoolName = String(rawSchoolName ?? "").replace(/\s+/gu, " ").trim();

  // The supplied forms have a fixed sample school name in the centre block.
  // Remove that printed sample and write the first-sheet school name instead.
  ctx.save();
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(x(990), y(229), x(1285) - x(990), y(287) - y(229));
  ctx.restore();
  if (!schoolName) return;

  const centerX = x((987 + 1288) / 2);
  const baselineSource = version === "en" ? 259 : 272.5;
  const maxWidth = x(282);
  ctx.save();
  ctx.direction = "rtl";
  ctx.textAlign = "center";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";

  let size = fitTextSize(ctx, schoolName, maxWidth, 9.333, 7);
  ctx.font = `700 ${size}px ${BODY_FONT}`;
  if (ctx.measureText(schoolName).width <= maxWidth + 0.5) {
    ctx.fillText(schoolName, centerX, y(baselineSource));
    ctx.restore();
    return;
  }

  // Extremely long official names may wrap into two compact lines.
  size = 8.4;
  ctx.font = `700 ${size}px ${BODY_FONT}`;
  const lines = wrapCanvasWords(ctx, schoolName, maxWidth).slice(0, 2);
  const lineHeight = size + 2.3;
  const firstBaseline = y(baselineSource) - ((lines.length - 1) * lineHeight) / 2;
  lines.forEach((line, index) => ctx.fillText(line, centerX, firstBaseline + index * lineHeight));
  ctx.restore();
}

function drawSeatBarcode(ctx, rawSeatNumber) {
  const seatNumber = String(rawSeatNumber ?? "").replace(/\D/g, "");
  if (!seatNumber) return;

  const bits = code39Bits(seatNumber);
  const maxWidth = 206;
  // Both forms: widen modules by ~9% and enlarge the 55px-high bars to 60px.
  const moduleWidth = Math.min(1.2, maxWidth / bits.length);
  const centerX = x(303.5);
  const left = centerX - (moduleWidth * bits.length) / 2;
  // Move the enlarged barcode's centre up ~8 source-pixels in both forms.
  const top = y(81);
  const bottom = y(141);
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
    ctx.fillRect(left + index * moduleWidth, top, (end - index) * moduleWidth + 0.02, bottom - top);
    index = end;
  }
  ctx.restore();
}

function drawSeatNumberUnderLabel(ctx, rawSeatNumber) {
  const seatNumber = String(rawSeatNumber ?? "").replace(/\D/g, "");
  if (!seatNumber) return;
  ctx.save();
  ctx.direction = "ltr";
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillStyle = "#000000";
  const size = fitTextSize(ctx, seatNumber, x(145), 17, 11, 600);
  ctx.font = `600 ${size}px ${BODY_FONT}`;
  ctx.fillText(seatNumber, x(614.5), y(151));
  ctx.restore();
}

function drawCivilRecordNumber(ctx, rawStudentId, version) {
  const studentId = String(rawStudentId ?? "").replace(/\D/g, "");
  if (!studentId) return;
  ctx.save();
  ctx.direction = "ltr";
  ctx.textAlign = "right";
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = "#000000";
  const maxWidth = x(version === "en" ? 490 : 410);
  const size = fitTextSize(ctx, studentId, maxWidth, CIVIL_RECORD_NUMBER_FONT_SIZE, 10, 500);
  ctx.font = `500 ${size}px ${BODY_FONT}`;
  ctx.fillText(studentId, x(version === "en" ? 1470 : 1390), y(395.8));
  ctx.restore();
}

function drawStudentHeader(ctx, student, subject, schoolName, version) {
  drawSignatureStrip(ctx, version);
  drawSchoolName(ctx, schoolName, version);
  drawSeatBarcode(ctx, student.seatNumber);
  drawSeatNumberUnderLabel(ctx, student.seatNumber);
  drawCivilRecordNumber(ctx, student.studentId, version);
  drawHeaderField(ctx, student.name, 194, { startSize: 16.5, minSize: 10.2 });
  drawHeaderField(ctx, student.classLabel, 240, { startSize: 16.5, minSize: 11 });
  drawHeaderField(ctx, subject, 298.5, { startSize: 16.5, minSize: 11 });
}

function drawAnswerSheetPage(canvas, templateImage, version, student, subject, schoolName, scale, trialRandom = null) {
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
  ctx.drawImage(templateImage, 0, 0, PAGE.width, PAGE.height);
  if (version === "en") {
    ctx.save();
    ctx.translate(EN_TEMPLATE_X_OFFSET, EN_TEMPLATE_Y_OFFSET);
    ctx.scale(EN_TEMPLATE_SCALE, EN_TEMPLATE_SCALE);
  }
  drawStudentHeader(ctx, student, subject, schoolName, version);
  if (version === "en") ctx.restore();
  drawEssayWritingLines(ctx, version);
  if (trialRandom) drawTrialAnswers(ctx, version, trialRandom);
}

/**
 * Render all students of the chosen stage into one PDF: one independent A4
 * answer sheet per student, using the supplied all-subjects or English 1448
 * template. Student number, name, class, subject and school are printed over
 * the form; the seat-number Code 39 barcode is added to its top-left box and
 * the base student number is printed in the civil-record field.
 *
 * @param {object} options
 * @param {"ar"|"en"} [options.version]
 * @param {Array<{name:string,studentId:string,seatNumber:number,classLabel:string}>} options.students
 * @param {string} options.stageName
 * @param {string} options.subject
 * @param {string} options.schoolName
 * @param {typeof import("../vendor/jspdf.umd.min.js").jsPDF} options.jsPDF
 * @param {(done:number,total:number)=>void} [options.onProgress]
 * @param {boolean} [options.trial] Shade one random bubble per question.
 * @param {() => number} [options.random] Random source for trial bubbles.
 * @param {string} [options.classLabel] Selected class, for trial metadata.
 */
export async function createAnswerSheetPdf(options) {
  const version = options.version || "ar";
  validateVersion(version);
  const students = options.students || [];
  if (!students.length) throw new Error("لا يوجد طلاب في المرحلة المختارة.");
  if (!options.jsPDF) throw new Error("jsPDF is not available");
  if (!options.subject) throw new Error("اختر المادة أولًا.");
  const schoolName = String(options.schoolName ?? "").replace(/\s+/gu, " ").trim();
  if (!schoolName) throw new Error("اسم المدرسة غير موجود في الورقة الأولى.");

  await prepareFonts();
  const templateImage = await getTemplateImage(version);
  const isTrial = Boolean(options.trial);
  const scopeLabel = isTrial ? String(options.classLabel ?? options.stageName ?? "").trim() : options.stageName;
  const pdf = new options.jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: "a4",
    compress: true,
  });
  pdf.setProperties({
    title: isTrial
      ? `إجابات تجريبية عشوائية - ${scopeLabel} - ${options.subject}`
      : `أوراق إجابات الطلاب - ${options.stageName} - ${options.subject}`,
    subject: isTrial
      ? `إجابات تجريبية عشوائية من ${scopeLabel} - ${options.subject} — ${schoolName}`
      : `أوراق إجابات OMR لطلاب ${options.stageName} - ${options.subject} — ${schoolName}`,
    author: "مساند ريمارك omr",
    creator: isTrial ? "مساند ريمارك omr — مولّد الإجابات التجريبية" : "مساند ريمارك omr — مولّد أوراق إجابات الطلاب",
    keywords: isTrial ? "OMR, ريمارك, إجابات تجريبية, مساند ريمارك omr" : "OMR, ريمارك, أوراق إجابات, مساند ريمارك omr",
  });

  const canvas = document.createElement("canvas");
  const scale = options.scale || ANSWER_SHEET_RENDER_SCALE;
  const imageType = options.imageType || "image/jpeg";
  const quality = options.quality ?? ANSWER_SHEET_JPEG_QUALITY;
  for (let studentIndex = 0; studentIndex < students.length; studentIndex += 1) {
    options.onProgress?.(studentIndex + 1, students.length);
    await new Promise((resolve) => setTimeout(resolve, 0));
    drawAnswerSheetPage(
      canvas,
      templateImage,
      version,
      students[studentIndex],
      options.subject,
      schoolName,
      scale,
      isTrial ? options.random || Math.random : null,
    );
    const imageData = canvas.toDataURL(imageType, quality);
    const format = imageType === "image/png" ? "PNG" : "JPEG";
    if (studentIndex === 0) pdf.addImage(imageData, format, 0, 0, 210, 297, undefined, "FAST");
    else {
      pdf.addPage("a4", "portrait");
      pdf.addImage(imageData, format, 0, 0, 210, 297, undefined, "FAST");
    }
  }
  canvas.width = 1;
  canvas.height = 1;
  return { blob: pdf.output("blob"), pageCount: students.length, students: students.length, trial: isTrial };
}
