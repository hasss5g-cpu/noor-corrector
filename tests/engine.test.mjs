import test from "node:test";
import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { createRequire } from "node:module";
import {
  DEFAULT_SEAT_MODE,
  DEFAULT_SEAT_START,
  DEFAULT_STAGE_SEAT_STARTS,
  GuidanceInputError,
  MAX_SEAT_START,
  OUTPUT_ALL_STAGES_FILENAME,
  OUTPUT_FILENAME,
  OUTPUT_HEADERS,
  OUTPUT_SHEET_NAME,
  STAGE_SHEET_DEFINITIONS,
  analyzeWorkbook,
  buildAllStagesWorkbook,
  buildCorrectionWorkbook,
  buildStageWorkbook,
  cleanClassNumber,
  cleanStudentId,
  cleanStudentName,
  extractSchoolInfo,
  findHeaderRow,
  hijriYearFor,
  observationFileName,
  observationGroupsFor,
  parseGuidanceRows,
  normalizeSeatMode,
  normalizeSeatStart,
  rollCallFileName,
  seatNumberSequence,
  stageOutputFileName,
  stageNameFromCode,
  toLatinDigits,
} from "../assets/js/engine.js";
import {
  SIGNATURE_DOT_COUNT,
  SIGNATURE_ROLES,
  paginateObservationGroups,
  signatureDotCenters,
} from "../assets/js/observation-sheets.js";
import {
  ANSWER_SHEET_JPEG_QUALITY,
  ANSWER_SHEET_RENDER_SCALE,
  CIVIL_RECORD_NUMBER_FONT_SIZE,
  TRIAL_ANSWER_FILL_COLOR,
  answerSheetFileName,
  answerSheetVersionForSubject,
  code39Bits,
  trialAnswerSheetFileName,
} from "../assets/js/answer-sheets.js";
import {
  TRIAL_ANSWER_LAYOUTS,
  TRIAL_SHEET_COUNT,
  pickTrialAnswerIndexes,
  trialStudentsForGeneration,
} from "../assets/js/trial-answers.js";

const require = createRequire(import.meta.url);
const XLSX = require("../vendor/xlsx.full.min.js");
const ExcelJS = require("../vendor/exceljs.min.js");

const HEADERS = ["الجوال", "الفصل", "رقم الصف", "اسم الطالب", "رقم الطالب"];

function aoa(headers = HEADERS, records = []) {
  return [
    ["", "", "", "", ""],
    ["", "", "", "", ""],
    ["", "Student  Info Table", "", "", ""],
    headers,
    ...records.map((record) => ["", record.classNo, record.stage, record.name, record.studentId]),
  ];
}

function makeXlsxWorkbook(rows, options = {}) {
  const workbook = XLSX.utils.book_new();
  const first = XLSX.utils.aoa_to_sheet([["School Info"], ["اسم المدرسة", "مدرسة اختبار"]]);
  const second = XLSX.utils.aoa_to_sheet(rows, { cellDates: false });
  const third = XLSX.utils.aoa_to_sheet([[""]]);
  XLSX.utils.book_append_sheet(workbook, first, "Sheet1");
  XLSX.utils.book_append_sheet(workbook, second, "Sheet2");
  if (options.withThird !== false) XLSX.utils.book_append_sheet(workbook, third, "Sheet3");
  return XLSX.write(workbook, { type: "buffer", bookType: "xlsx" });
}

/* --------------------------------------------------------------------------
   Stage and class normalisation
   -------------------------------------------------------------------------- */

test("toLatinDigits converts Arabic-Indic and Extended Arabic-Indic digits", () => {
  assert.equal(toLatinDigits("٠١٢٣٤٥٦٧٨٩"), "0123456789");
  assert.equal(toLatinDigits("۰۱۲۳۴۵۶۷۸۹"), "0123456789");
  assert.equal(toLatinDigits("رقم ١٢٣"), "رقم 123");
});

test("stageNameFromCode accepts both 0720/0730 style codes", () => {
  for (const code of ["0720", "0730", "720", "730", "07", "0700", "٠٧٢٠"]) {
    assert.equal(stageNameFromCode(code), "أول متوسط", `first stage code: ${code}`);
  }
  for (const code of ["0820", "0830", "820", "830", "08", "٠٨٢٠"]) {
    assert.equal(stageNameFromCode(code), "ثاني متوسط", `second stage code: ${code}`);
  }
  for (const code of ["0920", "0930", "920", "930", "09", "٠٩٢٠"]) {
    assert.equal(stageNameFromCode(code), "ثالث متوسط", `third stage code: ${code}`);
  }
  assert.equal(stageNameFromCode("0730.0"), "أول متوسط");
  for (const code of ["", "0620", "1020", "abc", "07x0"]) {
    assert.equal(stageNameFromCode(code), null, `unknown stage code: ${code}`);
  }
});

test("class cleanup is conservative and student IDs keep digits only", () => {
  assert.equal(cleanClassNumber(" ١ "), "1");
  assert.equal(cleanClassNumber("08.0"), "08");
  assert.equal(cleanClassNumber(""), "");
  assert.equal(cleanStudentId(" ٠٠٨٥٨٣٦٢ "), "00858362");
  assert.equal(cleanStudentId("11/127592"), "11127592");
  assert.equal(cleanStudentId("127581marh"), "127581");
  assert.equal(cleanStudentId("100 000-0001"), "1000000001");
  assert.equal(cleanStudentId("١٢٣/٤٥"), "12345");
  assert.equal(cleanStudentId("abc / --"), "");
});

/* --------------------------------------------------------------------------
   Name engine
   -------------------------------------------------------------------------- */

test("cleanStudentName trims, collapses spaces, removes connectors and hyphens", () => {
  const result = cleanStudentName("  امجاد   بنت حسن بن زايد - الفهمي  ");
  assert.equal(result.name, "امجاد حسن زايد الفهمي");
  assert.equal(result.componentCount, 4);
  assert.equal(result.removedConnectors, 2);
  assert.equal(result.hadHyphen, true);
});

test("connectors are removed only as whole words", () => {
  assert.equal(cleanStudentName("بندر بن بنان").name, "بندر بنان");
  assert.equal(cleanStudentName("محمد بِنْ علي").name, "محمد علي");
  assert.equal(cleanStudentName("محمد ابن علي").name, "محمد علي");
  assert.equal(cleanStudentName("محمد ابنة علي").name, "محمد علي");
  assert.equal(cleanStudentName("محمد أبنت علي").name, "محمد أبنت علي");
});

test("all dash-like marks and underscores are removed to word boundaries", () => {
  assert.equal(cleanStudentName("نورة -- محمد _ بنت - علي").name, "نورة محمد علي");
  assert.equal(cleanStudentName("نورة ـ محمد").name, "نورة محمد");
  assert.equal(cleanStudentName("محمد-علي-حسن-فهد").name, "محمد علي حسن فهد");
});

test("four-part name keeps first, father, grandfather and last surname", () => {
  const result = cleanStudentName("تاله طلال شبير أحمد كالو");
  assert.equal(result.name, "تاله طلال شبير كالو");
  assert.equal(result.originalComponentCount, 5);
  assert.equal(result.componentCount, 4);
});

test("spaced عبد compounds count as one name component and stay intact", () => {
  const first = cleanStudentName("عبد الوهاب محمد علي القحطاني");
  assert.equal(first.name, "عبد الوهاب محمد علي القحطاني");
  assert.equal(first.componentCount, 4);

  const nested = cleanStudentName("نورة بنت محمد بن عبد الله - الشهري");
  assert.equal(nested.name, "نورة محمد عبد الله الشهري");
  assert.equal(nested.componentCount, 4);

  const father = cleanStudentName("أرام بنت عبد الرحمن بن مسفر الزهراني");
  assert.equal(father.name, "أرام عبد الرحمن مسفر الزهراني");
  assert.equal(father.componentCount, 4);

  const attached = cleanStudentName("عبدالرحمن عبدالعزيز محمد الشهري");
  assert.equal(attached.name, "عبدالرحمن عبدالعزيز محمد الشهري");
  assert.equal(attached.componentCount, 4);
});

test("other Arabic compound names are counted as one component", () => {
  assert.equal(cleanStudentName("عهد بنت ضيف الله بن محمد خبراني").name, "عهد ضيف الله محمد خبراني");
  assert.equal(cleanStudentName("غزل بنت علي بن محي الدين مليباري").name, "غزل علي محي الدين مليباري");
  assert.equal(cleanStudentName("ولاء احمد موتان آل ياسين").name, "ولاء احمد موتان آل ياسين");
  assert.equal(cleanStudentName("فاطمة محمد أبو بكر الصديق").name, "فاطمة محمد أبو بكر الصديق");
  assert.equal(cleanStudentName("وصايف حامد حسين ذوي شنبر الشنبري").name, "وصايف حامد حسين الشنبري");
  assert.equal(cleanStudentName("ايلاف ابراهيم نور الاسلام محمد").name, "ايلاف ابراهيم نور الاسلام محمد");
});

test("more-than-four compound names keep the first three and the final surname", () => {
  const result = cleanStudentName("نورة فاطمة بنت عبد الله بن محمد بن سعد - الشهري");
  assert.equal(result.name, "نورة فاطمة عبد الله الشهري");
  assert.equal(result.componentCount, 4);
  assert.ok(result.originalComponentCount > 4);
});

test("repeated or missing connectors never consume a name slot", () => {
  assert.equal(cleanStudentName("ريماس صالح بن بن معوض القارحي").name, "ريماس صالح معوض القارحي");
  assert.equal(cleanStudentName("عبدالله محمد علي").componentCount, 3);
  assert.equal(cleanStudentName("عبدالله محمد علي").name, "عبدالله محمد علي");
});

test("short names stay short and report their real component count", () => {
  const three = cleanStudentName("شروق عبدالله عثمان");
  assert.equal(three.name, "شروق عبدالله عثمان");
  assert.equal(three.componentCount, 3);

  const two = cleanStudentName("WAFA - - ABDULHAFIZ");
  assert.equal(two.name, "WAFA ABDULHAFIZ");
  assert.equal(two.componentCount, 2);

  assert.equal(cleanStudentName("").name, "");
  assert.equal(cleanStudentName(" -- بن ").name, "");
});

/* --------------------------------------------------------------------------
   Header discovery and row analysis
   -------------------------------------------------------------------------- */

test("findHeaderRow locates the standard fourth row and tolerates a shifted header", () => {
  const standard = aoa();
  const found = findHeaderRow(standard);
  assert.equal(found.index, 3);
  assert.deepEqual(Object.keys(found.columns).sort(), ["classNo", "name", "stage", "studentId"]);

  const shifted = [["ملف تجريبي"], ...standard];
  const foundShifted = findHeaderRow(shifted);
  assert.equal(foundShifted.index, 4);
  assert.equal(foundShifted.matched, 4);
});

test("parseGuidanceRows maps each student and keeps leading-zero ID digits", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "  امجاد بنت حسن بن زايد الفهمي ", studentId: "1171443383" },
    { classNo: "٢", stage: "0820", name: "نورة بنت محمد بن عبد الله - الشهري", studentId: "0012345678" },
    { classNo: "4", stage: "0930", name: "عبد الرحمن خالد فهد الزهراني", studentId: "9000000004" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });

  assert.equal(result.canGenerate, true);
  assert.equal(result.blockingIssues.length, 0);
  assert.equal(result.records.length, 3);
  assert.deepEqual(
    result.records.map((record) => record.name),
    ["امجاد حسن زايد الفهمي", "نورة محمد عبد الله الشهري", "عبد الرحمن خالد فهد الزهراني"],
  );
  assert.deepEqual(
    result.records.map((record) => record.classLabel),
    ["أول متوسط - 1", "ثاني متوسط - 2", "ثالث متوسط - 4"],
  );
  assert.equal(result.records[1].studentId, "0012345678");
  assert.equal(result.warnings.filter((warning) => warning.code === "atypical_student_id").length, 0);
  assert.equal(result.warnings.filter((warning) => warning.code === "short_name").length, 0);
  assert.equal(result.stats.total, 3);
  assert.equal(result.stats.classes, 3);
  assert.equal(result.stats.stages, 3);
  assert.deepEqual(result.stats.stageCounts, { "أول متوسط": 1, "ثاني متوسط": 1, "ثالث متوسط": 1 });
});

test("blank rows are skipped without becoming warnings", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "نورة محمد علي الشهري", studentId: "1000000001" },
    { classNo: "", stage: "", name: "", studentId: "" },
    { classNo: "2", stage: "0730", name: "ليان أحمد سعد القحطاني", studentId: "1000000002" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.records.length, 2);
  assert.equal(result.meta.blankRowsSkipped, 1);
  assert.equal(result.stats.warningCount, 0);
  assert.equal(result.meta.dataRowsSeen, 2);
});

test("atypical IDs after digits-only cleanup and short names are warnings", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "شروق عبدالله عثمان", studentId: "11/127592" },
    { classNo: "2", stage: "0730", name: "نورة محمد علي الشهري", studentId: "1000000002" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.canGenerate, true);
  assert.equal(result.records[0].studentId, "11127592");
  assert.equal(result.records[0].originalStudentId, "11/127592");
  assert.equal(result.records[0].name, "شروق عبدالله عثمان");
  assert.equal(result.warnings.length, 2);
  assert.deepEqual(result.warnings.map((warning) => warning.code).sort(), ["atypical_student_id", "short_name"]);
  assert.equal(result.stats.warningCount, 2);
});

test("IDs with no digits are blocking after digits-only cleanup", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "نورة محمد علي الشهري", studentId: "ABC / --" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.canGenerate, false);
  assert.equal(result.records.length, 0);
  assert.ok(result.blockingIssues.some((item) => item.code === "missing_student_id"));
});

test("missing fields and unknown stages are blocking, not dropped", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "", studentId: "1000000001" },
    { classNo: "1", stage: "9999", name: "نورة محمد علي الشهري", studentId: "1000000002" },
    { classNo: "", stage: "0820", name: "ليان أحمد سعد القحطاني", studentId: "1000000003" },
    { classNo: "1", stage: "0730", name: "سارة محمد أحمد الزهراني", studentId: "1000000004" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.canGenerate, false);
  const codes = result.blockingIssues.map((item) => item.code);
  assert.ok(codes.includes("missing_name"));
  assert.ok(codes.includes("unknown_stage"));
  assert.ok(codes.includes("missing_class"));
  assert.equal(result.records.length, 1);
  assert.equal(result.records[0].studentId, "1000000004");
  assert.equal(result.meta.dataRowsSeen, 4);
});

test("duplicate student numbers block generation", () => {
  const rows = aoa(HEADERS, [
    { classNo: "1", stage: "0730", name: "نورة محمد علي الشهري", studentId: "1000000001" },
    { classNo: "2", stage: "0730", name: "ليان أحمد سعد القحطاني", studentId: "1000000001" },
  ]);
  const result = parseGuidanceRows(rows, { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.canGenerate, false);
  assert.equal(result.blockingIssues[0].code, "duplicate_student_id");
  assert.deepEqual(result.blockingIssues[0].rows, [5, 6]);
});

test("fewer than three sheets and a shifted header are non-blocking notes", () => {
  const rows = [HEADERS, ["", "1", "0730", "نورة محمد علي الشهري", "1000000001"]];
  const result = parseGuidanceRows(rows, { sheetCount: 2, sheetNames: ["Sheet1", "Sheet2"] });
  assert.equal(result.canGenerate, true);
  const codes = result.warnings.map((item) => item.code);
  assert.ok(codes.includes("sheet_count"));
  assert.ok(codes.includes("header_offset"));
  assert.equal(result.meta.headerSourceRow, 1);
});

test("no data rows is a blocking issue", () => {
  const result = parseGuidanceRows(aoa(), { headerRowIndex: 3, columns: { studentId: 4, name: 3, stage: 2, classNo: 1 }, sheetCount: 3 });
  assert.equal(result.canGenerate, false);
  assert.equal(result.blockingIssues[0].code, "no_data_rows");
});

/* --------------------------------------------------------------------------
   Workbook-level integration (SheetJS in, ExcelJS out)
   -------------------------------------------------------------------------- */

test("analyzeWorkbook reads an XLSX, takes the second sheet, and applies 0720/0820/0920", () => {
  const buffer = makeXlsxWorkbook(
    aoa(HEADERS, [
      { classNo: "1", stage: "0720", name: "نورة بنت محمد بن عبد الله - الشهري", studentId: "1000000001" },
      { classNo: "2", stage: "0820", name: "ليان أحمد عبدالرحمن القحطاني", studentId: "1000000002" },
      { classNo: "4", stage: "0920", name: "عبد الرحمن خالد فهد الزهراني", studentId: "1000000003" },
    ]),
  );
  const result = analyzeWorkbook(buffer, XLSX);
  assert.equal(result.records.length, 3);
  assert.equal(result.meta.usedSheetName, "Sheet2");
  assert.deepEqual(result.records.map((record) => record.classLabel), ["أول متوسط - 1", "ثاني متوسط - 2", "ثالث متوسط - 4"]);
  assert.equal(result.meta.standardHeaderRow, true);
  assert.equal(result.blockingIssues.length, 0);
});

test("analyzeWorkbook rejects corrupt, one-sheet and header-poor files with GuidanceInputError", () => {
  assert.throws(
    () => analyzeWorkbook(Uint8Array.from([1, 2, 3, 4, 5, 6, 7, 8]), XLSX),
    (error) => error instanceof GuidanceInputError && /Excel/.test(error.message),
  );

  const oneSheet = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(oneSheet, XLSX.utils.aoa_to_sheet([["x"]]), "Sheet1");
  const oneSheetBuffer = XLSX.write(oneSheet, { type: "buffer", bookType: "xlsx" });
  assert.throws(
    () => analyzeWorkbook(oneSheetBuffer, XLSX),
    (error) => error instanceof GuidanceInputError && /الورقة الثانية/.test(error.message),
  );

  const badHeaders = makeXlsxWorkbook([["x", "y"], ["", "اسم الطالب"], ["", "نورة محمد علي الشهري"]]);
  assert.throws(
    () => analyzeWorkbook(badHeaders, XLSX),
    (error) => error instanceof GuidanceInputError && /عناوين|الأعمدة/.test(error.message),
  );
});

test("buildCorrectionWorkbook writes one styled RTL sheet with the exact requested columns", async () => {
  const records = [
    { studentId: "0012345678", name: "نورة محمد عبد الله الشهري", classLabel: "أول متوسط - 1", stageName: "أول متوسط" },
    { studentId: "1000000002", name: "ليان أحمد عبدالرحمن القحطاني", classLabel: "ثاني متوسط - 2", stageName: "ثاني متوسط" },
    { studentId: "11/127592", name: "شروق عبدالله عثمان", classLabel: "ثالث متوسط - 4", stageName: "ثالث متوسط" },
  ];
  const bytes = await buildCorrectionWorkbook(records, ExcelJS, {
    now: new Date("2026-01-01T00:00:00Z"),
    seatStart: 500,
  });
  assert.ok(bytes instanceof Uint8Array);
  assert.ok(bytes.byteLength > 5000);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(bytes));
  assert.equal(workbook.worksheets.length, 1);
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.name, OUTPUT_SHEET_NAME);
  assert.equal(sheet.views[0].rightToLeft, true);
  assert.equal(sheet.views[0].state, "frozen");
  assert.equal(sheet.views[0].ySplit, 1);
  assert.equal(String(sheet.autoFilter), `A1:D${records.length + 1}`);
  assert.equal(sheet.columns[0].width, 19);
  assert.equal(sheet.columns[1].width, 44);
  assert.equal(sheet.columns[2].width, 23);
  assert.equal(sheet.columns[3].width, 16);
  assert.deepEqual(OUTPUT_HEADERS, ["رقم الطالب", "الاسم", "الصف", "رقم الجلوس"]);

  for (let row = 1; row <= 4; row += 1) {
    assert.equal(sheet.getRow(row).cellCount, 4);
  }
  assert.deepEqual(sheet.getRow(1).values.slice(1), OUTPUT_HEADERS);
  assert.equal(sheet.getRow(1).getCell(1).fill.fgColor.argb, "FF123D33");
  assert.equal(sheet.getRow(1).getCell(1).font.bold, true);
  assert.equal(sheet.getRow(2).getCell(1).value, "0012345678");
  assert.equal(sheet.getRow(2).getCell(1).numFmt, "@");
  assert.equal(sheet.getRow(2).getCell(2).value, "نورة محمد عبد الله الشهري");
  assert.equal(sheet.getRow(2).getCell(3).value, "أول متوسط - 1");
  assert.equal(sheet.getRow(2).getCell(4).value, 500);
  assert.equal(sheet.getRow(2).getCell(4).numFmt, "0");
  assert.equal(sheet.getRow(3).getCell(4).value, 501);
  assert.equal(sheet.getRow(4).getCell(1).value, "11127592");
  assert.equal(sheet.getRow(4).getCell(2).value, "شروق عبدالله عثمان");
  assert.equal(sheet.getRow(4).getCell(4).value, 502);
  assert.equal(sheet.pageSetup.printArea, `A1:D${records.length + 1}`);
  assert.equal(sheet.rowCount, 4);
});

test("seat numbering defaults, modes, and invalid values are validated", () => {
  assert.equal(DEFAULT_SEAT_MODE, "continuous");
  assert.equal(DEFAULT_SEAT_START, 1);
  assert.deepEqual(DEFAULT_STAGE_SEAT_STARTS, {
    "أول متوسط": 10001,
    "ثاني متوسط": 20001,
    "ثالث متوسط": 30001,
  });
  assert.equal(MAX_SEAT_START, 999999);
  assert.equal(normalizeSeatStart(), 1);
  assert.equal(normalizeSeatStart("1001"), 1001);
  assert.deepEqual(seatNumberSequence([{}, {}, {}], 17), [17, 18, 19]);
  assert.deepEqual(seatNumberSequence([], 17), []);
  assert.equal(normalizeSeatMode(), "continuous");
  assert.equal(normalizeSeatMode("perStage"), "perStage");
  assert.throws(() => normalizeSeatMode("unknown"), /طريقة ترقيم الجلوس/);
  const stages = [
    { stageName: "أول متوسط" },
    { stageName: "ثاني متوسط" },
    { stageName: "أول متوسط" },
    { stageName: "ثالث متوسط" },
    { stageName: "ثاني متوسط" },
  ];
  assert.deepEqual(seatNumberSequence(stages, 17, "perStage"), [17, 17, 18, 17, 18]);
  assert.deepEqual(seatNumberSequence(stages, 17, "continuous"), [17, 18, 19, 20, 21]);
  assert.deepEqual(seatNumberSequence(stages, 1, "perStage", DEFAULT_STAGE_SEAT_STARTS), [
    10001,
    20001,
    10002,
    30001,
    20002,
  ]);
  assert.throws(() => normalizeSeatStart("0"), /عددًا صحيحًا/);
  assert.throws(() => normalizeSeatStart("1.5"), /عددًا صحيحًا/);
  assert.throws(() => normalizeSeatStart("abc"), /عددًا صحيحًا/);
  assert.throws(() => normalizeSeatStart("1000000"), /عددًا صحيحًا/);
});

test("per-stage seat numbering restarts at the chosen start in both workbook builders", async () => {
  const records = [
    { studentId: "1000000001", name: "نورة محمد علي الشهري", classLabel: "أول متوسط - 1", stageName: "أول متوسط" },
    { studentId: "1000000002", name: "ليان أحمد سعد القحطاني", classLabel: "ثاني متوسط - 2", stageName: "ثاني متوسط" },
    { studentId: "1000000003", name: "شروق عبدالله عثمان", classLabel: "أول متوسط - 2", stageName: "أول متوسط" },
    { studentId: "1000000004", name: "سارة محمد أحمد الزهراني", classLabel: "ثاني متوسط - 1", stageName: "ثاني متوسط" },
    { studentId: "1000000005", name: "عبد الرحمن خالد فهد الزهراني", classLabel: "ثالث متوسط - 1", stageName: "ثالث متوسط" },
  ];
  const options = { now: new Date("2026-01-01T00:00:00Z"), seatStart: 10, seatMode: "perStage" };

  const single = new ExcelJS.Workbook();
  await single.xlsx.load(Buffer.from(await buildCorrectionWorkbook(records, ExcelJS, options)));
  assert.deepEqual(
    [2, 3, 4, 5, 6].map((row) => single.worksheets[0].getRow(row).getCell(4).value),
    [10, 10, 11, 11, 10],
  );

  const staged = new ExcelJS.Workbook();
  await staged.xlsx.load(Buffer.from(await buildAllStagesWorkbook(records, ExcelJS, options)));
  const [first, second, third] = staged.worksheets;
  assert.deepEqual([first.getRow(2).getCell(4).value, first.getRow(3).getCell(4).value], [10, 11]);
  assert.deepEqual([second.getRow(2).getCell(4).value, second.getRow(3).getCell(4).value], [10, 11]);
  assert.equal(third.getRow(2).getCell(4).value, 10);
});

test("each stage uses its own seat start in the sequence, the base workbook, and all-stages workbook", async () => {
  const records = [
    { studentId: "1000000001", name: "نورة محمد علي الشهري", classLabel: "أول متوسط - 1", stageName: "أول متوسط" },
    { studentId: "1000000002", name: "ليان أحمد سعد القحطاني", classLabel: "ثاني متوسط - 2", stageName: "ثاني متوسط" },
    { studentId: "1000000003", name: "شروق عبدالله عثمان", classLabel: "أول متوسط - 2", stageName: "أول متوسط" },
    { studentId: "1000000004", name: "سارة محمد أحمد الزهراني", classLabel: "ثاني متوسط - 1", stageName: "ثاني متوسط" },
    { studentId: "1000000005", name: "عبد الرحمن خالد فهد الزهراني", classLabel: "ثالث متوسط - 1", stageName: "ثالث متوسط" },
  ];
  const stageSeatStarts = { "أول متوسط": 5, "ثاني متوسط": 50, "ثالث متوسط": 500 };
  const options = {
    now: new Date("2026-01-01T00:00:00Z"),
    seatStart: 77,
    seatMode: "perStage",
    stageSeatStarts,
  };
  assert.deepEqual(seatNumberSequence(records, 77, "perStage", stageSeatStarts), [5, 50, 6, 51, 500]);
  assert.deepEqual(seatNumberSequence(records, 77, "perStage", { "أول متوسط": 5 }), [5, 77, 6, 78, 77]);
  assert.throws(() => seatNumberSequence(records, 77, "perStage", { "أول متوسط": 0 }), /عددًا صحيحًا/);

  const single = new ExcelJS.Workbook();
  await single.xlsx.load(Buffer.from(await buildCorrectionWorkbook(records, ExcelJS, options)));
  assert.deepEqual(
    [2, 3, 4, 5, 6].map((row) => single.worksheets[0].getRow(row).getCell(4).value),
    [5, 50, 6, 51, 500],
  );

  const staged = new ExcelJS.Workbook();
  await staged.xlsx.load(Buffer.from(await buildAllStagesWorkbook(records, ExcelJS, options)));
  const [first, second, third] = staged.worksheets;
  assert.deepEqual([first.getRow(2).getCell(4).value, first.getRow(3).getCell(4).value], [5, 6]);
  assert.deepEqual([second.getRow(2).getCell(4).value, second.getRow(3).getCell(4).value], [50, 51]);
  assert.equal(third.getRow(2).getCell(4).value, 500);

  const stageBytes = await buildStageWorkbook(records, ExcelJS, "ثاني متوسط", options);
  const stageWorkbook = new ExcelJS.Workbook();
  await stageWorkbook.xlsx.load(Buffer.from(stageBytes));
  assert.deepEqual(
    [stageWorkbook.worksheets[0].getRow(2).getCell(4).value, stageWorkbook.worksheets[0].getRow(3).getCell(4).value],
    [50, 51],
  );
});

test("buildStageWorkbook exports one filtered sheet and keeps the full-school seat numbers", async () => {
  const records = [
    { studentId: "1000000001", name: "نورة محمد علي الشهري", classLabel: "أول متوسط - 1", stageName: "أول متوسط" },
    { studentId: "1000000002", name: "ليان أحمد سعد القحطاني", classLabel: "ثاني متوسط - 2", stageName: "ثاني متوسط" },
    { studentId: "1000000003", name: "شروق عبدالله عثمان", classLabel: "أول متوسط - 2", stageName: "أول متوسط" },
    { studentId: "1000000004", name: "سارة محمد أحمد الزهراني", classLabel: "ثالث متوسط - 1", stageName: "ثالث متوسط" },
  ];
  const now = new Date("2026-01-01T00:00:00Z");
  const bytes = await buildStageWorkbook(records, ExcelJS, "أول متوسط", {
    now,
    seatStart: 101,
    seatMode: "continuous",
  });
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(bytes));
  assert.equal(workbook.worksheets.length, 1);
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.rowCount, 3);
  assert.equal(String(sheet.autoFilter), "A1:D3");
  assert.deepEqual([sheet.getRow(2).getCell(1).value, sheet.getRow(3).getCell(1).value], ["1000000001", "1000000003"]);
  assert.deepEqual([sheet.getRow(2).getCell(4).value, sheet.getRow(3).getCell(4).value], [101, 103]);
  assert.deepEqual(sheet.getRow(1).values.slice(1), OUTPUT_HEADERS);
  assert.equal(stageOutputFileName("أول متوسط"), "قاعدة التصحيح الآلي - أول متوسط.xlsx");

  const perStageBytes = await buildStageWorkbook(records, ExcelJS, "أول متوسط", {
    now,
    seatStart: 101,
    seatMode: "perStage",
  });
  const perStage = new ExcelJS.Workbook();
  await perStage.xlsx.load(Buffer.from(perStageBytes));
  assert.deepEqual(
    [perStage.worksheets[0].getRow(2).getCell(4).value, perStage.worksheets[0].getRow(3).getCell(4).value],
    [101, 102],
  );
  await assert.rejects(buildStageWorkbook(records, ExcelJS, "غير موجود", { now }), /No records in the selected stage/);
});

test("output filename is the Arabic base name requested by the user", () => {
  assert.equal(OUTPUT_FILENAME, "قاعدة التصحيح الآلي.xlsx");
});

test("buildAllStagesWorkbook writes الصف الأول/الثاني/الثالث sheets with only each stage's records", async () => {
  const records = [
    { studentId: "0012345678", name: "نورة محمد عبد الله الشهري", classLabel: "أول متوسط - 1", stageName: "أول متوسط" },
    { studentId: "11/127592", name: "شروق عبدالله عثمان", classLabel: "أول متوسط - 2", stageName: "أول متوسط" },
    { studentId: "1000000002", name: "ليان أحمد عبدالرحمن القحطاني", classLabel: "ثالث متوسط - 2", stageName: "ثالث متوسط" },
  ];
  const bytes = await buildAllStagesWorkbook(records, ExcelJS, {
    now: new Date("2026-01-01T00:00:00Z"),
    seatStart: 101,
  });
  assert.ok(bytes instanceof Uint8Array);
  assert.ok(bytes.byteLength > 5000);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(bytes));
  assert.deepEqual(
    STAGE_SHEET_DEFINITIONS.map((definition) => definition.sheetName),
    ["الصف الأول", "الصف الثاني", "الصف الثالث"],
  );
  assert.deepEqual(
    workbook.worksheets.map((sheet) => sheet.name),
    ["الصف الأول", "الصف الثاني", "الصف الثالث"],
  );
  assert.equal(OUTPUT_ALL_STAGES_FILENAME, "قاعدة التصحيح الآلي - كل المراحل.xlsx");

  const [first, second, third] = workbook.worksheets;
  assert.equal(first.rowCount, 3);
  assert.equal(second.rowCount, 1);
  assert.equal(third.rowCount, 2);
  assert.deepEqual(first.getRow(1).values.slice(1), OUTPUT_HEADERS);
  assert.deepEqual(second.getRow(1).values.slice(1), OUTPUT_HEADERS);
  assert.deepEqual(third.getRow(1).values.slice(1), OUTPUT_HEADERS);

  assert.equal(first.getRow(2).getCell(1).value, "0012345678");
  assert.equal(first.getRow(2).getCell(1).numFmt, "@");
  assert.equal(first.getRow(2).getCell(2).value, "نورة محمد عبد الله الشهري");
  assert.equal(first.getRow(2).getCell(3).value, "أول متوسط - 1");
  assert.equal(first.getRow(2).getCell(4).value, 101);
  assert.equal(first.getRow(3).getCell(1).value, "11127592");
  assert.equal(first.getRow(3).getCell(3).value, "أول متوسط - 2");
  assert.equal(first.getRow(3).getCell(4).value, 102);
  assert.equal(third.getRow(2).getCell(2).value, "ليان أحمد عبدالرحمن القحطاني");
  assert.equal(third.getRow(2).getCell(3).value, "ثالث متوسط - 2");
  assert.equal(third.getRow(2).getCell(4).value, 103);

  for (const sheet of workbook.worksheets) {
    assert.equal(sheet.views[0].rightToLeft, true);
    assert.equal(sheet.views[0].state, "frozen");
    assert.equal(sheet.views[0].ySplit, 1);
    assert.equal(sheet.getRow(1).getCell(1).fill.fgColor.argb, "FF123D33");
    assert.equal(sheet.getRow(1).getCell(1).font.bold, true);
    assert.deepEqual(
      sheet.columns.map((column) => column.width),
      [19, 44, 23, 16],
    );
  }
  assert.equal(String(first.autoFilter), "A1:D3");
  assert.equal(second.autoFilter, undefined);
  assert.equal(String(third.autoFilter), "A1:D2");
  assert.equal(first.pageSetup.printArea, "A1:D3");
  assert.equal(second.pageSetup.printArea, "A1:D1");
  assert.equal(first.properties.tabColor.argb, "FF124C3B");
  assert.equal(second.properties.tabColor.argb, "FFD5A34D");
  assert.equal(third.properties.tabColor.argb, "FF527B9D");
});

/* --------------------------------------------------------------------------
   Observation sheets: school info, year, grouping, pagination and file name
   -------------------------------------------------------------------------- */

test("hijriYearFor follows the Umm al-Qura year for the current system date", () => {
  assert.equal(hijriYearFor(new Date("2026-12-25T12:00:00Z")), 1448);
  assert.equal(hijriYearFor(new Date("2025-12-25T12:00:00Z")), 1447);
  assert.equal(hijriYearFor(new Date("2027-01-05T12:00:00Z")), 1448);
  assert.throws(() => hijriYearFor(new Date("not-a-date")), RangeError);
});

test("extractSchoolInfo reads name from the adjacent Sheet1 cell", () => {
  assert.deepEqual(
    extractSchoolInfo([
      ["School Info"],
      ["", "اسم المدرسة", "المتوسطة النموذجية"],
      ["", "مرحلة المدرسة", "2"],
    ]),
    { schoolName: "المتوسطة النموذجية" },
  );
});

test("extractSchoolInfo tolerates inline labels, value below, and missing names", () => {
  assert.equal(extractSchoolInfo([["اسم المدرسة: مدرسة الفرضية"]]).schoolName, "مدرسة الفرضية");
  assert.equal(extractSchoolInfo([["اسم المدرسة"], ["مدرسة الفرضية"]]).schoolName, "مدرسة الفرضية");
  assert.equal(extractSchoolInfo([["School Info"], ["x", "y"]]).schoolName, "");
  assert.equal(extractSchoolInfo(null).schoolName, "");
});

test("analyzeWorkbook copies the school name from Sheet1 into meta", () => {
  const buffer = makeXlsxWorkbook(
    aoa(HEADERS, [{ classNo: "1", stage: "0720", name: "ريماز فيصل عبد الله الرشيدي", studentId: "1000000001" }]),
  );
  const result = analyzeWorkbook(buffer, XLSX);
  assert.equal(result.meta.schoolName, "مدرسة اختبار");
  assert.equal(result.warnings.some((warning) => warning.code === "missing_school_name"), false);
});

test("a missing school name is a warning and leaves reports unavailable", () => {
  const rows = aoa(HEADERS, [{ classNo: "1", stage: "0720", name: "ريماز فيصل عبد الله الرشيدي", studentId: "1000000001" }]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["School Info"]]), "Sheet1");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Sheet2");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[""]]), "Sheet3");
  const buffer = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  const result = analyzeWorkbook(buffer, XLSX);
  assert.equal(result.meta.schoolName, "");
  const warning = result.warnings.find((item) => item.code === "missing_school_name");
  assert.ok(warning);
  assert.equal(result.stats.warningCount, result.warnings.length);
  assert.equal(result.canGenerate, true); // base generation still works; only reports are blocked in the UI.
});

test("observationGroupsFor preserves base order and groups per class", () => {
  const records = [
    { stageName: "أول متوسط", classNumber: "2", classLabel: "أول متوسط - 2", studentId: "A", name: "طالب أ" },
    { stageName: "أول متوسط", classNumber: "1", classLabel: "أول متوسط - 1", studentId: "B", name: "طالب ب" },
    { stageName: "أول متوسط", classNumber: "2", classLabel: "أول متوسط - 2", studentId: "C", name: "طالب ج" },
    { stageName: "ثاني متوسط", classNumber: "1", classLabel: "ثاني متوسط - 1", studentId: "X", name: "طالب س" },
  ];
  const all = observationGroupsFor(records, { stageName: "أول متوسط", classNumber: "__all__" });
  assert.deepEqual(all.map((group) => group.classNumber), ["2", "1"]);
  assert.deepEqual(all[0].students.map((student) => student.studentId), ["A", "C"]);
  assert.deepEqual(all[1].students.map((student) => student.studentId), ["B"]);

  const single = observationGroupsFor(records, { stageName: "أول متوسط", classNumber: "2" });
  assert.equal(single.length, 1);
  assert.deepEqual(single[0].students.map((student) => student.studentId), ["A", "C"]);
  assert.deepEqual(observationGroupsFor(records, { stageName: "ثالث متوسط", classNumber: "__all__" }), []);

  const allStages = observationGroupsFor(records, { stageName: "__all__", classNumber: "__all__" });
  assert.deepEqual(
    allStages.map((group) => group.classLabel),
    ["أول متوسط - 2", "أول متوسط - 1", "ثاني متوسط - 1"],
  );
  assert.deepEqual(allStages[2].students.map((student) => student.studentId), ["X"]);

  const firstClassEverywhere = observationGroupsFor(records, { stageName: "__all__", classNumber: "1" });
  assert.deepEqual(
    firstClassEverywhere.map((group) => group.classLabel),
    ["أول متوسط - 1", "ثاني متوسط - 1"],
  );
  assert.deepEqual(firstClassEverywhere[0].students.map((student) => student.studentId), ["B"]);
});

test("paginateObservationGroups fits every class on exactly one page and filters empty groups", () => {
  const students = Array.from({ length: 70 }, (_, index) => ({ studentId: String(index + 1), name: `طالب ${index + 1}` }));
  const groups = [
    { stageName: "أول متوسط", classNumber: "1", classLabel: "أول متوسط - 1", students },
    {
      stageName: "أول متوسط",
      classNumber: "2",
      classLabel: "أول متوسط - 2",
      students: students.slice(0, 5),
    },
    { stageName: "أول متوسط", classNumber: "3", classLabel: "أول متوسط - 3", students: [] },
  ];
  const pages = paginateObservationGroups(groups);
  assert.equal(pages.length, 2);
  assert.deepEqual(pages.map((page) => page.students.length), [70, 5]);
  assert.deepEqual(pages.map((page) => page.startSerial), [1, 1]);
  assert.deepEqual(pages.map((page) => page.pageNumber), [1, 2]);
  assert.deepEqual(pages.map((page) => page.totalPages), [2, 2]);
  assert.equal(pages[1].group.classLabel, "أول متوسط - 2");
  assert.equal(pages[0].students.length, 70);
});

test("observationFileName produces safe Arabic names for single and combined sheets", () => {
  assert.equal(
    observationFileName({ stageName: "أول متوسط", classLabel: "أول متوسط - 1", subject: "الرياضيات" }),
    "كشف الرصد - أول متوسط - 1 - الرياضيات.pdf",
  );
  assert.equal(
    observationFileName({ stageName: "أول متوسط", subject: "اللغة العربية", allClasses: true }),
    "كشوف الرصد - أول متوسط - اللغة العربية.pdf",
  );
  assert.equal(
    observationFileName({ stageName: "ثاني متوسط", classLabel: "ثاني متوسط - 2", subject: 'رياضيات/إضافية: "أ"' }),
    "كشف الرصد - ثاني متوسط - 2 - رياضيات - إضافية - أ.pdf",
  );
  assert.equal(
    observationFileName({ stageName: "__all__", subject: "رياضيات", allClasses: true, allStages: true }),
    "كشوف الرصد - كل المراحل - رياضيات.pdf",
  );
  assert.equal(
    observationFileName({ stageName: "__all__", classNumber: "1", subject: "علوم", allStages: true }),
    "كشوف الرصد - كل المراحل - الفصل 1 - علوم.pdf",
  );
});

test("rollCallFileName mirrors the observation-sheet scopes and uses roll-call wording", () => {
  assert.equal(
    rollCallFileName({ stageName: "أول متوسط", classLabel: "أول متوسط - 1", subject: "رياضيات" }),
    "كشف المناداة - أول متوسط - 1 - رياضيات.pdf",
  );
  assert.equal(
    rollCallFileName({ stageName: "أول متوسط", subject: "رياضيات", allClasses: true }),
    "كشوف المناداة - أول متوسط - رياضيات.pdf",
  );
  assert.equal(
    rollCallFileName({ stageName: "__all__", subject: "رياضيات", allClasses: true, allStages: true }),
    "كشوف المناداة - كل المراحل - رياضيات.pdf",
  );
  assert.equal(
    rollCallFileName({ stageName: "__all__", classNumber: "1", subject: "علوم", allStages: true }),
    "كشوف المناداة - كل المراحل - الفصل 1 - علوم.pdf",
  );
});

test("signature lines use exactly 25 dots after each role and before التوقيع", () => {
  assert.equal(SIGNATURE_DOT_COUNT, 25);
  assert.deepEqual(SIGNATURE_ROLES, ["رصده", "أملاه", "راجعه"]);
  const centers = signatureDotCenters(500);
  assert.equal(centers.length, 25);
  assert.equal(centers[0], 500);
  assert.ok(Math.abs(centers[24] - (500 - 24 * 4.8)) < 1e-9);
  for (let index = 1; index < centers.length; index += 1) {
    assert.ok(Math.abs(centers[index - 1] - centers[index] - 4.8) < 1e-9);
  }
});

test("answer-sheet file names match both template editions and the new 1448 template assets exist", () => {
  assert.equal(
    answerSheetFileName({ version: "ar", stageName: "أول متوسط", subject: "رياضيات" }),
    "أوراق إجابات الطلاب - أول متوسط - رياضيات.pdf",
  );
  assert.equal(
    answerSheetFileName({ version: "en", stageName: "ثاني متوسط", subject: "إنجليزي" }),
    "أوراق إجابات الطلاب - ثاني متوسط - إنجليزي - النسخة الإنجليزية.pdf",
  );
  assert.ok(existsSync(new URL("../assets/img/answer-sheets/template-all-1448.png", import.meta.url)));
  assert.ok(existsSync(new URL("../assets/img/answer-sheets/template-en-1448.png", import.meta.url)));
});

test("Code 39 barcode bits include start/stop delimiters and preserve every digit", () => {
  assert.equal(code39Bits("0"), "1000101110111010" + "101000111011101" + "0" + "1000101110111010");
  const bits = code39Bits("0123456789");
  assert.equal(bits.length, 16 + 10 * 16 + 16);
  assert.ok(bits.startsWith("1000101110111010"));
  assert.ok(bits.endsWith("1000101110111010"));
  assert.match(bits, /^[01]+$/);
  assert.equal(code39Bits("0000").length, 16 + 4 * 16 + 16);
  assert.throws(() => code39Bits("12A"), /digits only/);
  assert.throws(() => code39Bits(""), /digits only/);
});

test("English subject automatically selects the English answer-sheet template", () => {
  assert.equal(answerSheetVersionForSubject("إنجليزي"), "en");
  for (const subject of ["رياضيات", "علوم", "لغة عربية", "تترك للتعبئة اليدوية", ""]) {
    assert.equal(answerSheetVersionForSubject(subject), "ar");
  }
});

test("answer-sheet PDF export defaults to a 300 dpi print raster and high JPEG quality", () => {
  assert.equal(Math.round(ANSWER_SHEET_RENDER_SCALE * 96), 300);
  assert.equal(Math.round(794 * ANSWER_SHEET_RENDER_SCALE), 2481);
  assert.equal(Math.round(1123 * ANSWER_SHEET_RENDER_SCALE), 3509);
  assert.ok(ANSWER_SHEET_JPEG_QUALITY >= 0.95);
  assert.equal(CIVIL_RECORD_NUMBER_FONT_SIZE, 17);
  assert.equal(TRIAL_ANSWER_FILL_COLOR, "#4a4a4a");
});

test("trial answer layouts cover every multiple-choice question in both templates", () => {
  assert.equal(TRIAL_SHEET_COUNT, 5);
  const ar = TRIAL_ANSWER_LAYOUTS.ar;
  const en = TRIAL_ANSWER_LAYOUTS.en;
  assert.equal(ar.length, 56);
  assert.equal(en.length, 64);
  assert.ok(ar.slice(0, 40).every((group) => group.length === 4));
  assert.ok(ar.slice(40, 50).every((group) => group.length === 2));
  assert.ok(ar.slice(50).every((group) => group.length === 8));
  assert.ok(en.slice(0, 60).every((group) => [2, 3, 6].includes(group.length)));
  assert.ok(en.slice(60).every((group) => group.length === 3));
  assert.equal(ar.reduce((sum, group) => sum + group.length, 0), 228);
  assert.equal(en.reduce((sum, group) => sum + group.length, 0), 240);
  for (const group of [...ar, ...en]) {
    assert.ok(group.every(([x, y]) => Number.isFinite(x) && Number.isFinite(y) && x > 0 && y > 0));
    assert.equal(new Set(group.map((bubble) => bubble.join(","))).size, group.length);
  }
});

test("trial generator picks one bubble per question and always prepares five student pages", () => {
  const ar = TRIAL_ANSWER_LAYOUTS.ar;
  assert.deepEqual(pickTrialAnswerIndexes(ar, () => 0), ar.map(() => 0));
  assert.deepEqual(pickTrialAnswerIndexes(ar, () => 0.999999), ar.map((group) => group.length - 1));
  assert.ok(pickTrialAnswerIndexes(ar, () => 0.5).every((index, i) => index === Math.floor(ar[i].length * 0.5)));
  const students = ["a", "b", "c", "d", "e", "f"];
  assert.deepEqual(trialStudentsForGeneration(students), ["a", "b", "c", "d", "e"]);
  assert.deepEqual(trialStudentsForGeneration(["a", "b"]), ["a", "b", "a", "b", "a"]);
  assert.deepEqual(trialStudentsForGeneration([]), []);
  assert.equal(trialAnswerSheetFileName({ version: "ar", classLabel: "أول متوسط - 1", subject: "رياضيات" }), "إجابات تجريبية - أول متوسط - 1 - رياضيات.pdf");
  assert.equal(trialAnswerSheetFileName({ version: "en", classLabel: "أول متوسط - 1", subject: "إنجليزي" }), "إجابات تجريبية - أول متوسط - 1 - إنجليزي - النسخة الإنجليزية.pdf");
});
