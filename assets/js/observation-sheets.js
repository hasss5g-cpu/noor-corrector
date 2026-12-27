/**
 * Print-ready observation sheets.
 *
 * The sheet is drawn with the browser's own Canvas text engine, which shapes
 * Arabic and mixed Arabic/Latin text correctly. Each page is then embedded as
 * a high-resolution image in a real A4 PDF using the vendored jsPDF library.
 * No student data leaves the browser.
 */

import { EDUCATION_ADMINISTRATION, EDUCATION_UNIT } from "./engine.js?v=1.20.0";

export const REPORT_PAGE = Object.freeze({
  width: 794,
  height: 1123,
  margin: 44,
  tableTop: 236,
  headerHeight: 31,
  baseRowHeight: 22.8,
  maxTableBottom: 1000,
  signatureBaselines: Object.freeze([1017, 1035, 1053]),
  footerRule: 1076,
  footerBaseline: 1096,
});

export const REPORT_RENDER_SCALE = 3;
export const SIGNATURE_DOT_COUNT = 25;
export const SIGNATURE_DOT_GAP = 4.8;
export const SIGNATURE_ROLES = Object.freeze(["رصده", "أملاه", "راجعه"]);

const BODY_FONT = '"IBM Plex Sans Arabic", Tahoma, sans-serif';
const DISPLAY_FONT = 'Alexandria, "IBM Plex Sans Arabic", Tahoma, sans-serif';
const SAMPLE_TEXT = "كشف الرصد للصف الأول متوسط 1448هـ 0123456789";

const COLORS = Object.freeze({
  ink: "#142e25",
  inkSoft: "#38554b",
  muted: "#576c63",
  pine: "#103c2f",
  pineDeep: "#0b2b22",
  gold: "#d5a34d",
  line: "#c9d9ce",
  rowLine: "#d8e4dd",
  rowAlt: "#f6faf8",
  headerText: "#ffffff",
});

/**
 * Each class always occupies exactly one page, regardless of its roll size.
 * The table on that page shrinks its rows automatically to contain everyone.
 */
export function paginateObservationGroups(groups) {
  const pages = (groups || [])
    .filter((group) => (group.students?.length || 0) > 0)
    .map((group) => ({
      group,
      students: group.students,
      startSerial: 1,
    }));
  return pages.map((page, index) => ({
    ...page,
    pageNumber: index + 1,
    totalPages: pages.length,
  }));
}

export async function ensureObservationFonts() {
  if (!document.fonts?.load) return;
  const loads = [
    document.fonts.load(`500 13px ${BODY_FONT}`, SAMPLE_TEXT),
    document.fonts.load(`600 13px ${BODY_FONT}`, SAMPLE_TEXT),
    document.fonts.load(`700 13px ${BODY_FONT}`, SAMPLE_TEXT),
    document.fonts.load(`700 28px ${DISPLAY_FONT}`, SAMPLE_TEXT),
  ];
  await Promise.all(loads.map((promise) => promise.catch(() => [])));
  if (document.fonts.ready) await document.fonts.ready;
}

export function loadImageAsset(url) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.decoding = "async";
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("Could not load image"));
    image.src = url;
  });
}

function setFont(ctx, weight, size, family = BODY_FONT) {
  ctx.font = `${weight} ${size}px ${family}`;
}

function fitFont(ctx, text, maxWidth, weight, startSize, minSize, family = BODY_FONT) {
  let size = startSize;
  setFont(ctx, weight, size, family);
  while (size > minSize && ctx.measureText(text).width > maxWidth) {
    size = Math.max(minSize, size - 0.25);
    setFont(ctx, weight, size, family);
  }
  return size;
}

function drawText(ctx, text, x, y, options = {}) {
  const {
    weight = 500,
    size = 13,
    color = COLORS.ink,
    align = "right",
    family = BODY_FONT,
    direction = "rtl",
    maxWidth = 0,
    minSize = 10.5,
  } = options;
  ctx.save();
  ctx.direction = direction;
  ctx.textAlign = align;
  ctx.textBaseline = "alphabetic";
  ctx.fillStyle = color;
  const finalSize =
    maxWidth > 0 ? fitFont(ctx, text, maxWidth, weight, size, minSize, family) : (setFont(ctx, weight, size, family), size);
  setFont(ctx, weight, finalSize, family);
  ctx.fillText(text, x, y);
  ctx.restore();
  return finalSize;
}

function drawSchoolName(ctx, name, rightX, maxWidth, firstBaseline) {
  const text = name || "اسم المدرسة";
  const singleSize = fitFont(ctx, text, maxWidth, 700, 15.6, 11.4, BODY_FONT);
  setFont(ctx, 700, singleSize);
  if (ctx.measureText(text).width <= maxWidth + 0.5 || singleSize > 11.4) {
    drawText(ctx, text, rightX, firstBaseline, {
      weight: 700,
      size: singleSize,
      color: COLORS.pineDeep,
      align: "right",
    });
    return;
  }

  // Very long official school names may wrap onto a second line.
  setFont(ctx, 700, 11.4);
  const words = text.split(/\s+/);
  const lines = [];
  let current = "";
  for (const word of words) {
    const candidate = current ? `${current} ${word}` : word;
    if (current && ctx.measureText(candidate).width > maxWidth) {
      lines.push(current);
      current = word;
    } else {
      current = candidate;
    }
  }
  if (current) lines.push(current);
  const visible = lines.slice(0, 2);
  if (lines.length > 2) visible[1] = `${visible[1].replace(/\s+\S+$/, "")} …`;
  visible.forEach((line, index) => {
    drawText(ctx, line, rightX, firstBaseline + index * 17, {
      weight: 700,
      size: 11.4,
      color: COLORS.pineDeep,
      align: "right",
    });
  });
}

function drawHeader(ctx, page, options) {
  const { width, margin } = REPORT_PAGE;
  const rightX = width - margin;
  const leftX = margin;

  // Right block: ministry, education administration, intermediate unit, school.
  drawText(ctx, "المملكة العربية السعودية", rightX, 54, {
    weight: 500,
    size: 11.2,
    color: "#65796f",
    maxWidth: 252,
  });
  drawText(ctx, "وزارة التعليم", rightX, 75, {
    weight: 600,
    size: 12.3,
    color: "#496158",
    maxWidth: 252,
  });
  drawText(ctx, EDUCATION_ADMINISTRATION, rightX, 100, {
    weight: 700,
    size: 12.8,
    color: COLORS.ink,
    maxWidth: 254,
    minSize: 10.2,
  });
  drawText(ctx, EDUCATION_UNIT, rightX, 123, {
    weight: 600,
    size: 12.8,
    color: COLORS.ink,
    maxWidth: 252,
  });
  drawSchoolName(ctx, options.schoolName, rightX, 250, 154);

  // Centre: the official Ministry of Education logo.
  if (options.logo?.complete) {
    const logoWidth = 146;
    const logoHeight = 75;
    ctx.save();
    ctx.drawImage(options.logo, width / 2 - logoWidth / 2, 42, logoWidth, logoHeight);
    ctx.restore();
  } else {
    drawText(ctx, "وزارة التعليم", width / 2, 91, {
      weight: 700,
      size: 17,
      color: COLORS.pine,
      align: "center",
    });
  }

  // Left block: subject first, then academic year and period.
  drawText(ctx, `المادة / ${options.subject || "................"}`, leftX, 57, {
    weight: 700,
    size: 15.6,
    color: COLORS.pineDeep,
    align: "left",
    maxWidth: 258,
    minSize: 10.8,
  });
  const periodLabel = options.period ? ` / ${options.period}` : " / ................";
  drawText(ctx, `العام الدراسي / ${options.academicYear}هـ`, leftX, 85, {
    weight: 600,
    size: 12.7,
    color: COLORS.inkSoft,
    align: "left",
    maxWidth: 258,
  });
  drawText(ctx, `الفترة الدراسية${periodLabel}`, leftX, 109, {
    weight: 600,
    size: 12.7,
    color: COLORS.inkSoft,
    align: "left",
    maxWidth: 258,
  });

  // Divider rule, then title and class/subject/student-count subtitle.
  ctx.save();
  ctx.strokeStyle = COLORS.line;
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(margin, 165);
  ctx.lineTo(width - margin, 165);
  ctx.stroke();
  ctx.strokeStyle = COLORS.gold;
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.moveTo(width / 2 - 35, 165);
  ctx.lineTo(width / 2 + 35, 165);
  ctx.stroke();
  ctx.restore();

  drawText(ctx, options.title || "كشف الرصد", width / 2, 200, {
    weight: 700,
    size: 27,
    color: COLORS.pineDeep,
    align: "center",
    family: DISPLAY_FONT,
  });

  const subtitle = `الصف / ${page.group.classLabel}    •    المادة / ${options.subject || "................"}    •    عدد الطلاب / ${page.group.students.length}`;
  drawText(ctx, subtitle, width / 2, 222, {
    weight: 500,
    size: 12,
    color: COLORS.muted,
    align: "center",
    maxWidth: width - margin * 2,
    minSize: 9.6,
  });
}

const COLUMN_BOUNDS = (() => {
  const left = REPORT_PAGE.margin;
  const right = REPORT_PAGE.width - REPORT_PAGE.margin;
  const notesRight = left + 144;
  const scoreRight = notesRight + 72;
  const nameRight = scoreRight + 304;
  const idRight = nameRight + 126;
  return { left, right, notesRight, scoreRight, nameRight, idRight };
})();

function drawTable(ctx, page) {
  const { tableTop, headerHeight, baseRowHeight, maxTableBottom, margin, width } = REPORT_PAGE;
  const bounds = COLUMN_BOUNDS;
  const rows = page.students;
  const bodyTop = tableTop + headerHeight;
  const availableHeight = maxTableBottom - bodyTop;
  const rowHeight = Math.min(baseRowHeight, availableHeight / Math.max(rows.length, 1));
  const tableBottom = bodyTop + rows.length * rowHeight;
  const tableWidth = width - margin * 2;

  // Header band.
  ctx.save();
  ctx.fillStyle = COLORS.pine;
  ctx.fillRect(bounds.left, tableTop, tableWidth, headerHeight);
  ctx.restore();

  const headerY = tableTop + headerHeight / 2 + 4.2;
  drawText(ctx, "رقم مسلسل", (bounds.idRight + bounds.right) / 2, headerY, {
    weight: 600,
    size: 10.6,
    color: COLORS.headerText,
    align: "center",
    maxWidth: bounds.right - bounds.idRight - 6,
    minSize: 8.6,
  });
  drawText(ctx, "رقم الطالب", (bounds.nameRight + bounds.idRight) / 2, headerY, {
    weight: 600,
    size: 11.8,
    color: COLORS.headerText,
    align: "center",
    maxWidth: bounds.idRight - bounds.nameRight - 6,
    minSize: 9.2,
  });
  drawText(ctx, "اسم الطالب", (bounds.scoreRight + bounds.nameRight) / 2, headerY, {
    weight: 600,
    size: 12.2,
    color: COLORS.headerText,
    align: "center",
  });
  drawText(ctx, "درجة الاختبار", (bounds.notesRight + bounds.scoreRight) / 2, headerY, {
    weight: 600,
    size: 11.3,
    color: COLORS.headerText,
    align: "center",
    maxWidth: bounds.scoreRight - bounds.notesRight - 6,
    minSize: 8.6,
  });
  drawText(ctx, "ملاحظات", (bounds.left + bounds.notesRight) / 2, headerY, {
    weight: 600,
    size: 12.2,
    color: COLORS.headerText,
    align: "center",
    maxWidth: bounds.notesRight - bounds.left - 8,
    minSize: 9.6,
  });

  // Rows.
  const nameSize = Math.max(4.4, Math.min(13.1, rowHeight * 0.575));
  const idSize = Math.max(4.2, Math.min(11.3, rowHeight * 0.496));
  const serialSize = Math.max(4.2, Math.min(11.2, rowHeight * 0.492));
  const namePad = Math.max(4, Math.min(11, rowHeight * 0.42));
  for (let index = 0; index < rows.length; index += 1) {
    const record = rows[index];
    const top = bodyTop + index * rowHeight;
    if (index % 2 === 1) {
      ctx.save();
      ctx.fillStyle = COLORS.rowAlt;
      ctx.fillRect(bounds.left, top, tableWidth, rowHeight);
      ctx.restore();
    }

    const serialBaseline = top + rowHeight / 2 + serialSize * 0.34;
    const nameBaseline = top + rowHeight / 2 + nameSize * 0.33;
    drawText(ctx, String(page.startSerial + index), (bounds.idRight + bounds.right) / 2, serialBaseline, {
      weight: 600,
      size: serialSize,
      color: COLORS.inkSoft,
      align: "center",
      direction: "ltr",
    });
    drawText(ctx, record.studentId, (bounds.nameRight + bounds.idRight) / 2, serialBaseline, {
      weight: 500,
      size: idSize,
      color: "#2f4d42",
      align: "center",
      direction: "ltr",
    });
    drawText(ctx, record.name, bounds.nameRight - namePad, nameBaseline, {
      weight: 500,
      size: nameSize,
      color: COLORS.ink,
      align: "right",
      direction: "rtl",
      maxWidth: bounds.nameRight - bounds.scoreRight - namePad * 2,
      minSize: 4.2,
    });
    // "درجة الاختبار" and "ملاحظات" stay empty for hand marking.
  }

  // Grid lines.
  ctx.save();
  ctx.strokeStyle = COLORS.rowLine;
  ctx.lineWidth = 0.8;
  for (let index = 0; index <= rows.length; index += 1) {
    const y = bodyTop + index * rowHeight;
    ctx.beginPath();
    ctx.moveTo(bounds.left, y);
    ctx.lineTo(bounds.right, y);
    ctx.stroke();
  }
  ctx.beginPath();
  for (const x of [bounds.notesRight, bounds.scoreRight, bounds.nameRight, bounds.idRight]) {
    ctx.moveTo(x, tableTop);
    ctx.lineTo(x, tableBottom);
  }
  ctx.stroke();

  ctx.strokeStyle = "#aebfb6";
  ctx.lineWidth = 1;
  ctx.strokeRect(bounds.left, tableTop, tableWidth, headerHeight + rows.length * rowHeight);
  ctx.strokeStyle = COLORS.gold;
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.moveTo(bounds.left, bodyTop);
  ctx.lineTo(bounds.right, bodyTop);
  ctx.stroke();
  ctx.restore();
}

function drawSignatureLine(ctx, role, baseline) {
  const { margin, width } = REPORT_PAGE;
  const right = width - margin;
  const roleText = `${role} /`;
  const signText = "التوقيع";
  const fontSize = 10.5;

  ctx.save();
  setFont(ctx, 600, fontSize);
  ctx.direction = "rtl";
  const roleWidth = ctx.measureText(roleText).width;
  ctx.restore();

  // Exactly 25 dots follow each role label, with "التوقيع" directly after
  // the last dot. Keep the whole phrase right-aligned like the rest of the form.
  const dotCenters = signatureDotCenters(right - roleWidth - 9);
  const signRightX = dotCenters[dotCenters.length - 1] - 10;

  drawText(ctx, roleText, right, baseline, {
    weight: 600,
    size: fontSize,
    color: COLORS.inkSoft,
    align: "right",
  });
  drawText(ctx, signText, signRightX, baseline, {
    weight: 600,
    size: fontSize,
    color: COLORS.inkSoft,
    align: "right",
  });

  ctx.save();
  ctx.fillStyle = "#73877d";
  for (const x of dotCenters) {
    ctx.beginPath();
    ctx.arc(x, baseline - 3.25, 0.92, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}

/** Center positions of the exact number of signature dots, in RTL order. */
export function signatureDotCenters(startX) {
  return Array.from({ length: SIGNATURE_DOT_COUNT }, (_, index) => startX - index * SIGNATURE_DOT_GAP);
}

function drawSignatures(ctx) {
  SIGNATURE_ROLES.forEach((role, index) => {
    drawSignatureLine(ctx, role, REPORT_PAGE.signatureBaselines[index]);
  });
}

function drawFooter(ctx, page, label = "كشف الرصد") {
  const { margin, width, footerRule, footerBaseline } = REPORT_PAGE;
  const left = margin;
  const right = width - margin;
  ctx.save();
  ctx.strokeStyle = COLORS.rowLine;
  ctx.lineWidth = 0.8;
  ctx.beginPath();
  ctx.moveTo(left, footerRule);
  ctx.lineTo(right, footerRule);
  ctx.stroke();
  ctx.restore();

  drawText(ctx, `عدد الطلاب / ${page.group.students.length}`, left, footerBaseline, {
    weight: 500,
    size: 11.2,
    color: COLORS.muted,
    align: "left",
  });
  drawText(ctx, `صفحة ${page.pageNumber} من ${page.totalPages}`, width / 2, footerBaseline, {
    weight: 500,
    size: 11.2,
    color: COLORS.muted,
    align: "center",
  });
  drawText(ctx, label, right, footerBaseline, {
    weight: 500,
    size: 11.2,
    color: COLORS.muted,
    align: "right",
  });
}

/**
 * Draw one A4 page into the supplied canvas. This is reused for the live
 * preview (small scale) and final images (scale 3).
 */
export function drawObservationPage(canvas, page, options) {
  const scale = options.scale || REPORT_RENDER_SCALE;
  canvas.width = Math.round(REPORT_PAGE.width * scale);
  canvas.height = Math.round(REPORT_PAGE.height * scale);
  const ctx = canvas.getContext("2d");
  ctx.setTransform(scale, 0, 0, scale, 0, 0);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = "high";
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, REPORT_PAGE.width, REPORT_PAGE.height);
  drawHeader(ctx, page, options);
  drawTable(ctx, page);
  drawSignatures(ctx);
  drawFooter(ctx, page, options.title || "كشف الرصد");
  return canvas;
}

const ROLL_CALL_MAX_TABLE_BOTTOM = 930;
const ROLL_CALL_BOUNDS = Object.freeze({
  left: REPORT_PAGE.margin,
  right: REPORT_PAGE.width - REPORT_PAGE.margin,
  serialLeft: REPORT_PAGE.width - REPORT_PAGE.margin - 60,
  nameLeft: REPORT_PAGE.width - REPORT_PAGE.margin - 360,
  seatLeft: REPORT_PAGE.width - REPORT_PAGE.margin - 432,
  signLeft: REPORT_PAGE.width - REPORT_PAGE.margin - 560,
});

function drawRollCallTable(ctx, page) {
  const { tableTop, headerHeight, margin, width } = REPORT_PAGE;
  const bounds = ROLL_CALL_BOUNDS;
  const rows = page.students;
  const bodyTop = tableTop + headerHeight;
  const rowHeight = Math.min(24, (ROLL_CALL_MAX_TABLE_BOTTOM - bodyTop) / Math.max(rows.length, 1));
  const tableBottom = bodyTop + rows.length * rowHeight;
  const tableWidth = width - margin * 2;

  ctx.save();
  ctx.fillStyle = COLORS.pine;
  ctx.fillRect(bounds.left, tableTop, tableWidth, headerHeight);
  ctx.restore();

  const headerY = tableTop + headerHeight / 2 + 4.2;
  const headers = [
    ["مسلسل", (bounds.serialLeft + bounds.right) / 2],
    ["اسم الطالب", (bounds.nameLeft + bounds.serialLeft) / 2],
    ["رقم الجلوس", (bounds.seatLeft + bounds.nameLeft) / 2],
    ["التوقيع", (bounds.signLeft + bounds.seatLeft) / 2],
    ["ملاحظات", (bounds.left + bounds.signLeft) / 2],
  ];
  for (const [label, centerX] of headers) {
    drawText(ctx, label, centerX, headerY, {
      weight: 600,
      size: 12.2,
      color: COLORS.headerText,
      align: "center",
      maxWidth: 125,
      minSize: 9.4,
    });
  }

  const nameSizeBase = Math.max(4.6, Math.min(13.1, rowHeight * 0.57));
  const smallSize = Math.max(4.4, Math.min(11.4, rowHeight * 0.49));
  const namePad = Math.max(4, Math.min(11, rowHeight * 0.42));
  for (let index = 0; index < rows.length; index += 1) {
    const record = rows[index];
    const top = bodyTop + index * rowHeight;
    if (index % 2 === 1) {
      ctx.save();
      ctx.fillStyle = COLORS.rowAlt;
      ctx.fillRect(bounds.left, top, tableWidth, rowHeight);
      ctx.restore();
    }

    const smallBaseline = top + rowHeight / 2 + smallSize * 0.34;
    const nameBaseline = top + rowHeight / 2 + nameSizeBase * 0.33;
    drawText(ctx, String(page.startSerial + index), (bounds.serialLeft + bounds.right) / 2, smallBaseline, {
      weight: 600,
      size: smallSize,
      color: COLORS.inkSoft,
      align: "center",
      direction: "ltr",
    });
    drawText(ctx, record.name, bounds.serialLeft - namePad, nameBaseline, {
      weight: 500,
      size: nameSizeBase,
      color: COLORS.ink,
      align: "right",
      direction: "rtl",
      maxWidth: bounds.serialLeft - bounds.nameLeft - namePad * 2,
      minSize: 4.4,
    });
    drawText(ctx, String(record.seatNumber ?? ""), (bounds.seatLeft + bounds.nameLeft) / 2, smallBaseline, {
      weight: 600,
      size: smallSize,
      color: COLORS.inkSoft,
      align: "center",
      direction: "ltr",
    });
    // "التوقيع" and "ملاحظات" stay blank for handwriting.
  }

  ctx.save();
  ctx.strokeStyle = COLORS.rowLine;
  ctx.lineWidth = 0.8;
  for (let index = 0; index <= rows.length; index += 1) {
    const y = bodyTop + index * rowHeight;
    ctx.beginPath();
    ctx.moveTo(bounds.left, y);
    ctx.lineTo(bounds.right, y);
    ctx.stroke();
  }
  ctx.beginPath();
  for (const x of [bounds.signLeft, bounds.seatLeft, bounds.nameLeft, bounds.serialLeft]) {
    ctx.moveTo(x, tableTop);
    ctx.lineTo(x, tableBottom);
  }
  ctx.stroke();

  ctx.strokeStyle = "#aebfb6";
  ctx.lineWidth = 1;
  ctx.strokeRect(bounds.left, tableTop, tableWidth, headerHeight + rows.length * rowHeight);
  ctx.strokeStyle = COLORS.gold;
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.moveTo(bounds.left, bodyTop);
  ctx.lineTo(bounds.right, bodyTop);
  ctx.stroke();
  ctx.restore();
}

function drawDottedField(ctx, label, rightX, endX, baseline) {
  drawText(ctx, label, rightX, baseline, {
    weight: 600,
    size: 12.3,
    color: COLORS.inkSoft,
    align: "right",
  });
  ctx.save();
  setFont(ctx, 600, 12.3);
  const labelWidth = ctx.measureText(label).width;
  ctx.fillStyle = "#73877d";
  for (let x = rightX - labelWidth - 8; x >= endX; x -= 4.4) {
    ctx.beginPath();
    ctx.arc(x, baseline - 3.15, 0.82, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}

function drawRollCallSignatures(ctx) {
  for (const baseline of [977, 1018]) {
    drawDottedField(ctx, "اسم الملاحظ /", 750, 372, baseline);
    drawDottedField(ctx, "التوقيع /", 360, 44, baseline);
  }
}

/**
 * Draw a roll-call sheet page. One page covers one class and has columns:
 * serial, student name, seat number, signature, notes — plus two observer
 * name/signature blocks at the bottom.
 */
export function drawRollCallPage(canvas, page, options) {
  const scale = options.scale || REPORT_RENDER_SCALE;
  canvas.width = Math.round(REPORT_PAGE.width * scale);
  canvas.height = Math.round(REPORT_PAGE.height * scale);
  const ctx = canvas.getContext("2d");
  ctx.setTransform(scale, 0, 0, scale, 0, 0);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = "high";
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, REPORT_PAGE.width, REPORT_PAGE.height);
  drawHeader(ctx, page, { ...options, title: "كشف المناداة" });
  drawRollCallTable(ctx, page);
  drawRollCallSignatures(ctx);
  drawFooter(ctx, page, "كشف المناداة");
  return canvas;
}

export async function createRollCallPdf(options) {
  if (!options.jsPDF) throw new Error("jsPDF is not available");
  await ensureObservationFonts();
  const pages = paginateObservationGroups(options.groups);
  if (!pages.length) throw new Error("No students to draw");

  const pdf = new options.jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: "a4",
    compress: true,
  });
  const first = pages[0];
  pdf.setProperties({
    title: `كشف المناداة - ${first.group.classLabel} - ${options.subjectLabel || options.subject}`,
    subject: `كشوف المناداة للعام الدراسي ${options.academicYear}هـ`,
    author: "مساند ريمارك omr",
    creator: "مساند ريمارك omr — مولّد كشوف المناداة",
    keywords: "كشف المناداة, الحضور, التوقيع, مساند ريمارك omr",
  });

  const canvas = document.createElement("canvas");
  for (let index = 0; index < pages.length; index += 1) {
    const page = pages[index];
    options.onProgress?.(index + 1, pages.length);
    await new Promise((resolve) => setTimeout(resolve, 0));
    drawRollCallPage(canvas, page, { ...options, scale: REPORT_RENDER_SCALE });
    const imageData = canvas.toDataURL("image/jpeg", 0.95);
    if (index === 0) {
      pdf.addImage(imageData, "JPEG", 0, 0, 210, 297, undefined, "FAST");
    } else {
      pdf.addPage("a4", "portrait");
      pdf.addImage(imageData, "JPEG", 0, 0, 210, 297, undefined, "FAST");
    }
  }
  canvas.width = 1;
  canvas.height = 1;
  return pdf.output("blob");
}

/**
 * Build a full PDF from groups of students: exactly one A4 page per class.
 *
 * @param {object} options
 * @param {Array} options.groups Groups returned by observationGroupsFor()
 * @param {string} options.schoolName
 * @param {string} options.subject
 * @param {string} [options.subjectLabel] Display name for metadata when the printed subject is left blank
 * @param {string} options.period
 * @param {number} options.academicYear
 * @param {HTMLImageElement} options.logo Loaded ministry logo image
 * @param {typeof import("jspdf").jsPDF} options.jsPDF
 * @param {(done:number,total:number)=>void} [options.onProgress]
 */
export async function createObservationPdf(options) {
  if (!options.jsPDF) throw new Error("jsPDF is not available");
  await ensureObservationFonts();
  const pages = paginateObservationGroups(options.groups);
  if (!pages.length) throw new Error("No students to draw");

  const pdf = new options.jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: "a4",
    compress: true,
  });
  const first = pages[0];
  pdf.setProperties({
    title: `كشف الرصد - ${first.group.classLabel} - ${options.subjectLabel || options.subject}`,
    subject: `كشف الرصد للعام الدراسي ${options.academicYear}هـ`,
    author: "مساند ريمارك omr",
    creator: "مساند ريمارك omr — مولّد كشوف الرصد",
    keywords: "كشف الرصد, نور, ريمارك",
  });

  const canvas = document.createElement("canvas");
  for (let index = 0; index < pages.length; index += 1) {
    const page = pages[index];
    options.onProgress?.(index + 1, pages.length);
    // Let the progress text paint before the next big canvas conversion.
    await new Promise((resolve) => setTimeout(resolve, 0));
    drawObservationPage(canvas, page, { ...options, scale: REPORT_RENDER_SCALE });
    const imageData = canvas.toDataURL("image/jpeg", 0.95);
    if (index === 0) {
      pdf.addImage(imageData, "JPEG", 0, 0, 210, 297, undefined, "FAST");
    } else {
      pdf.addPage("a4", "portrait");
      pdf.addImage(imageData, "JPEG", 0, 0, 210, 297, undefined, "FAST");
    }
  }
  canvas.width = 1;
  canvas.height = 1;
  return pdf.output("blob");
}

function escapePrintText(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) => {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character];
  });
}

/**
 * Build a standalone HTML print document for all classes of a stage. Each
 * class is one full A4 page image with its own page break. The caller opens
 * this document in a new window and invokes print() after images are loaded.
 */
export async function createObservationPrintDocument(options) {
  await ensureObservationFonts();
  const pages = paginateObservationGroups(options.groups);
  if (!pages.length) throw new Error("No students to print");
  const scale = options.scale || 2.4;
  const canvas = document.createElement("canvas");
  const images = [];

  for (let index = 0; index < pages.length; index += 1) {
    const page = pages[index];
    options.onProgress?.(index + 1, pages.length);
    await new Promise((resolve) => setTimeout(resolve, 0));
    drawObservationPage(canvas, page, { ...options, scale });
    images.push(canvas.toDataURL("image/jpeg", 0.93));
  }
  canvas.width = 1;
  canvas.height = 1;

  const subjectLabel = options.subjectLabel || options.subject || "";
  const title = `طباعة كشوف الرصد - ${options.stageName || ""} - ${subjectLabel}`;
  const pageImages = images
    .map(
      (source, index) =>
        `<img class="sheet" src="${source}" alt="كشف الرصد — صفحة ${index + 1} من ${images.length}">`,
    )
    .join("");

  return [
    "<!doctype html>",
    '<html lang="ar" dir="rtl">',
    "<head>",
    '<meta charset="utf-8">',
    `<title>${escapePrintText(title)}</title>`,
    "<style>",
    "@page { size: A4 portrait; margin: 0; }",
    "* { box-sizing: border-box; }",
    "html, body { margin: 0; padding: 0; background: #e9ece8; }",
    ".print-sheets { display: block; padding: 16px 0; }",
    ".sheet { display: block; width: 210mm; height: 297mm; margin: 0 auto 14px; background: #fff; object-fit: contain; box-shadow: 0 10px 28px rgba(11, 43, 34, 0.18); page-break-after: always; break-after: page; }",
    ".sheet:last-child { page-break-after: auto; break-after: auto; }",
    "@media print { html, body { background: #fff; } .print-sheets { padding: 0; } .sheet { margin: 0; box-shadow: none; } }",
    "</style>",
    "</head>",
    "<body>",
    `<main class="print-sheets" aria-label="كشوف الرصد — ${escapePrintText(options.stageName || "")} — ${escapePrintText(subjectLabel)}">${pageImages}</main>`,
    "</body>",
    "</html>",
  ].join("");
}
