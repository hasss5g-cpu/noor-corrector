/**
 * Print-ready observation sheets.
 *
 * The sheet is drawn with the browser's own Canvas text engine, which shapes
 * Arabic and mixed Arabic/Latin text correctly. Each page is then embedded as
 * a high-resolution image in a real A4 PDF using the vendored jsPDF library.
 * No student data leaves the browser.
 */

import {
  ACADEMIC_TIME_ZONE,
  EDUCATION_ADMINISTRATION,
  EDUCATION_UNIT,
  OBSERVATION_ROWS_PER_PAGE,
} from "./engine.js";

export const REPORT_PAGE = Object.freeze({
  width: 794,
  height: 1123,
  margin: 44,
  tableTop: 248,
  headerHeight: 33,
  rowHeight: 22.8,
  footerRule: 1074,
});

export const REPORT_RENDER_SCALE = 3;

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

export function paginateObservationGroups(groups, rowsPerPage = OBSERVATION_ROWS_PER_PAGE) {
  const pages = [];
  for (const group of groups || []) {
    const total = group.students?.length || 0;
    if (!total) continue;
    const classPageCount = Math.ceil(total / rowsPerPage);
    for (let index = 0; index < classPageCount; index += 1) {
      pages.push({
        group,
        students: group.students.slice(index * rowsPerPage, (index + 1) * rowsPerPage),
        startSerial: index * rowsPerPage + 1,
        classPageIndex: index,
        classPageCount,
      });
    }
  }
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
  ctx.moveTo(margin, 170);
  ctx.lineTo(width - margin, 170);
  ctx.stroke();
  ctx.strokeStyle = COLORS.gold;
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.moveTo(width / 2 - 35, 170);
  ctx.lineTo(width / 2 + 35, 170);
  ctx.stroke();
  ctx.restore();

  const title = page.classPageIndex > 0 ? "كشف الرصد (تابع)" : "كشف الرصد";
  drawText(ctx, title, width / 2, 211, {
    weight: 700,
    size: 27,
    color: COLORS.pineDeep,
    align: "center",
    family: DISPLAY_FONT,
  });

  const subtitle = `الصف / ${page.group.classLabel}    •    المادة / ${options.subject || "................"}    •    عدد الطلاب / ${page.group.students.length}`;
  drawText(ctx, subtitle, width / 2, 235, {
    weight: 500,
    size: 12.2,
    color: COLORS.muted,
    align: "center",
    maxWidth: width - margin * 2,
    minSize: 9.6,
  });
}

const COLUMN_BOUNDS = (() => {
  const left = REPORT_PAGE.margin;
  const right = REPORT_PAGE.width - REPORT_PAGE.margin;
  const score = 166;
  const name = 338;
  const studentId = 132;
  const serial = right - left - score - name - studentId;
  const scoreRight = left + score;
  const nameRight = scoreRight + name;
  const idRight = nameRight + studentId;
  return { left, right, scoreRight, nameRight, idRight, serial };
})();

function drawTable(ctx, page) {
  const { tableTop, headerHeight, rowHeight, margin, width } = REPORT_PAGE;
  const bounds = COLUMN_BOUNDS;
  const rows = page.students;
  const bodyTop = tableTop + headerHeight;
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
  });
  drawText(ctx, "رقم الطالب", (bounds.nameRight + bounds.idRight) / 2, headerY, {
    weight: 600,
    size: 12.2,
    color: COLORS.headerText,
    align: "center",
  });
  drawText(ctx, "اسم الطالب", (bounds.scoreRight + bounds.nameRight) / 2, headerY, {
    weight: 600,
    size: 12.2,
    color: COLORS.headerText,
    align: "center",
  });
  drawText(ctx, "درجة الاختبار", (bounds.left + bounds.scoreRight) / 2, headerY, {
    weight: 600,
    size: 12.2,
    color: COLORS.headerText,
    align: "center",
  });

  // Rows.
  for (let index = 0; index < rows.length; index += 1) {
    const record = rows[index];
    const top = bodyTop + index * rowHeight;
    if (index % 2 === 1) {
      ctx.save();
      ctx.fillStyle = COLORS.rowAlt;
      ctx.fillRect(bounds.left, top, tableWidth, rowHeight);
      ctx.restore();
    }

    const baseline = top + rowHeight / 2 + 4.3;
    drawText(ctx, String(page.startSerial + index), (bounds.idRight + bounds.right) / 2, baseline, {
      weight: 600,
      size: 11.2,
      color: COLORS.inkSoft,
      align: "center",
      direction: "ltr",
    });
    drawText(ctx, record.studentId, (bounds.nameRight + bounds.idRight) / 2, baseline, {
      weight: 500,
      size: 11.3,
      color: "#2f4d42",
      align: "center",
      direction: "ltr",
    });
    drawText(ctx, record.name, bounds.nameRight - 11, baseline, {
      weight: 500,
      size: 13.1,
      color: COLORS.ink,
      align: "right",
      direction: "rtl",
      maxWidth: bounds.nameRight - bounds.scoreRight - 23,
      minSize: 10.2,
    });
    // The "درجة الاختبار" cell is intentionally empty for hand marking.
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
  for (const x of [bounds.scoreRight, bounds.nameRight, bounds.idRight]) {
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

function drawFooter(ctx, page) {
  const { margin, width, footerRule } = REPORT_PAGE;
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

  drawText(ctx, `عدد الطلاب / ${page.group.students.length}`, left, footerRule + 22, {
    weight: 500,
    size: 11.2,
    color: COLORS.muted,
    align: "left",
  });
  drawText(ctx, `صفحة ${page.pageNumber} من ${page.totalPages}`, width / 2, footerRule + 22, {
    weight: 500,
    size: 11.2,
    color: COLORS.muted,
    align: "center",
  });
  drawText(ctx, "كشف الرصد", right, footerRule + 22, {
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
  drawFooter(ctx, page);
  return canvas;
}

/**
 * Build a full PDF from groups of students, one or more A4 pages per class.
 *
 * @param {object} options
 * @param {Array} options.groups Groups returned by observationGroupsFor()
 * @param {string} options.schoolName
 * @param {string} options.subject
 * @param {string} options.period
 * @param {number} options.academicYear
 * @param {HTMLImageElement} options.logo Loaded ministry logo image
 * @param {typeof import("jspdf").jsPDF} options.jsPDF
 * @param {(done:number,total:number)=>void} [options.onProgress]
 * @param {boolean} [options.embeddedMetadata] Schedule metadata title.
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
    title: `كشف الرصد - ${first.group.classLabel} - ${options.subject}`,
    subject: `كشف الرصد للعام الدراسي ${options.academicYear}هـ`,
    author: "عُبور",
    creator: "عُبور — مولّد كشوف الرصد",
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

export { ACADEMIC_TIME_ZONE };
