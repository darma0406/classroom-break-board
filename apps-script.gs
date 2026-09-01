const STATUS_SHEET_NAME = "_break_board_status";
const CLASSROOM_OS_MIRROR_SHEET_NAME = "_ClassroomOS_BreakBoard";
const SEAT_COLUMN = 1;
const NAME_COLUMN = 2;
const HEADER_ROW = 1;
const FIRST_STUDENT_ROW = 2;
const FIRST_ASSIGNMENT_COLUMN = 3;
const RED_COLORS = ["#ff0000", "#f4cccc", "#ea9999", "#e06666", "#ea4335", "rgb(255, 0, 0)"];
const YELLOW_COLORS = ["#ffff00"];
const DEFAULT_HOMEWORK_SHEET_NAMES = ["國語", "數學", "閱讀筆記", "其他", "國語2", "數學2"];
const HOMEWORK_SOURCES = ["classroomOS", "spreadsheet", "combined"];

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const result = handleAction(params.action || "getStatus", params);
  return outputJson(result, params.callback);
}

function doPost(e) {
  let body = {};
  try {
    body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
  } catch (error) {
    return outputJson({ ok: false, error: "POST_JSON_ERROR", message: "POST body is not valid JSON." });
  }
  return outputJson(handleAction(body.action || "getStatus", body));
}

function handleAction(action, params) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    if (action === "getStatus") return getStatus(params);
    if (action === "getHomeworkSheets") return getHomeworkSheets();
    if (action === "updateStatus") return updateStatus(params);
    if (action === "updateAllStatus") return updateAllStatus(params);
    return { ok: false, error: "UNKNOWN_ACTION", message: "Unknown action: " + action };
  } finally {
    lock.releaseLock();
  }
}

function getStatus(params) {
  const manual = readStatusStore();
  const homeworkSource = normalizeHomeworkSource(params && params.homeworkSource);
  const availableHomeworkSheetNames = listAvailableHomeworkSheetNames();
  const requestedSheetNames = parseHomeworkSheetNames(params && params.homeworkSheetNames);
  const homeworkSheetNames = requestedSheetNames.length
    ? requestedSheetNames.filter(name => availableHomeworkSheetNames.includes(name))
    : defaultHomeworkSheetNames(availableHomeworkSheetNames);
  const classroomOsResult = readHomeworkSource(readClassroomOSHomework);
  const spreadsheetResult = homeworkSource === "classroomOS"
    ? { ok: false, data: { students: [], debugColors: [] }, error: "" }
    : readHomeworkSource(() => scanSpreadsheetHomework(homeworkSheetNames));
  const classroomOsAvailable = classroomOsResult.ok && classroomOsResult.data.students.length > 0;
  const sourceStatus = {
    classroomOS: homeworkSource !== "spreadsheet" && classroomOsAvailable,
    spreadsheet: homeworkSource !== "classroomOS" && spreadsheetResult.ok
  };
  let scanned;

  if (homeworkSource === "spreadsheet") {
    const roster = classroomOsAvailable ? classroomOsResult.data.students : spreadsheetResult.data.students;
    scanned = applyHomeworkToRoster(roster, spreadsheetResult.data.students, false);
    scanned.debugColors = spreadsheetResult.data.debugColors || [];
  } else if (homeworkSource === "combined") {
    scanned = mergeHomeworkSources(
      classroomOsAvailable ? classroomOsResult.data : { students: [], debugColors: [] },
      spreadsheetResult.ok ? spreadsheetResult.data : { students: [], debugColors: [] }
    );
  } else {
    scanned = classroomOsAvailable ? classroomOsResult.data : { students: [], debugColors: [] };
  }
  const classCalm = manual.classCalm === true;

  const students = scanned.students.map(student => {
    const manualStatus = manual.students[student.seat] || "auto";
    return {
      seat: student.seat,
      name: student.name,
      manualStatus,
      missingAssignments: student.missingAssignments,
      missingCorrections: student.missingCorrections,
      incompleteAssignments: student.incompleteAssignments || [],
      canBreak: student.canBreak,
      tabletBlocked: student.tabletBlocked === true,
      missing: student.missingAssignments,
      calm: manualStatus === "calm"
    };
  });

  return {
    ok: true,
    action: "getStatus",
    updatedAt: new Date().toISOString(),
    source: homeworkSource === "classroomOS" ? "classroomOSMirror" : homeworkSource,
    homeworkSource,
    homeworkSheetNames,
    availableHomeworkSheetNames,
    sourceStatus,
    sourceErrors: {
      classroomOS: classroomOsResult.error,
      spreadsheet: spreadsheetResult.error
    },
    classroomOSMirror: classroomOsAvailable,
    classCalm,
    students,
    debugColors: scanned.debugColors
  };
}

function getHomeworkSheets() {
  const availableHomeworkSheetNames = listAvailableHomeworkSheetNames();
  return {
    ok: true,
    action: "getHomeworkSheets",
    sheets: availableHomeworkSheetNames,
    availableHomeworkSheetNames,
    defaultHomeworkSheetNames: defaultHomeworkSheetNames(availableHomeworkSheetNames)
  };
}

function normalizeHomeworkSource(value) {
  const source = String(value || "classroomOS").trim();
  return HOMEWORK_SOURCES.includes(source) ? source : "classroomOS";
}

function parseHomeworkSheetNames(value) {
  if (Array.isArray(value)) return uniqueStrings(value);
  const text = String(value || "").trim();
  if (!text) return [];
  try {
    const parsed = JSON.parse(text);
    if (Array.isArray(parsed)) return uniqueStrings(parsed);
  } catch (error) {}
  return uniqueStrings(text.split(","));
}

function uniqueStrings(values) {
  return [...new Set((values || []).map(value => String(value || "").trim()).filter(Boolean))];
}

function listAvailableHomeworkSheetNames() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()
    .map(sheet => sheet.getName())
    .filter(name => name && name.charAt(0) !== "_");
}

function defaultHomeworkSheetNames(availableNames) {
  return DEFAULT_HOMEWORK_SHEET_NAMES.filter(name => availableNames.includes(name));
}

function readHomeworkSource(reader) {
  try {
    return { ok: true, data: reader(), error: "" };
  } catch (error) {
    return {
      ok: false,
      data: { students: [], debugColors: [] },
      error: String(error && error.message ? error.message : error)
    };
  }
}

function applyHomeworkToRoster(roster, homeworkStudents, preserveClassroomFields) {
  const homeworkBySeat = {};
  (homeworkStudents || []).forEach(student => { homeworkBySeat[String(student.seat)] = student; });
  const baseRoster = (roster || []).slice();
  const rosterSeats = new Set(baseRoster.map(student => String(student.seat)));
  (homeworkStudents || []).forEach(student => {
    if (!rosterSeats.has(String(student.seat))) baseRoster.push(student);
  });
  return {
    students: baseRoster.map(student => {
      const homework = homeworkBySeat[String(student.seat)] || {};
      return {
        seat: String(student.seat),
        studentNumber: Number(student.seat),
        name: student.name,
        missingAssignments: uniqueStrings(homework.missingAssignments),
        missingCorrections: uniqueStrings(homework.missingCorrections),
        incompleteAssignments: preserveClassroomFields ? uniqueStrings(student.incompleteAssignments) : [],
        canBreak: preserveClassroomFields ? student.canBreak : true,
        tabletBlocked: student.tabletBlocked === true
      };
    }),
    debugColors: []
  };
}

function mergeHomeworkSources(classroomOsData, spreadsheetData) {
  const bySeat = {};
  const addStudents = (students, isClassroomOs) => {
    (students || []).forEach(student => {
      const seat = String(student.seat);
      if (!bySeat[seat]) {
        bySeat[seat] = {
          seat,
          studentNumber: Number(seat),
          name: student.name,
          missingAssignments: [],
          missingCorrections: [],
          incompleteAssignments: [],
          canBreak: true,
          tabletBlocked: false
        };
      }
      const current = bySeat[seat];
      if (isClassroomOs) {
        current.name = student.name || current.name;
        current.incompleteAssignments = uniqueStrings(student.incompleteAssignments);
        current.canBreak = student.canBreak !== false;
        current.tabletBlocked = student.tabletBlocked === true;
      } else if (!current.name) {
        current.name = student.name;
      }
      current.missingAssignments = uniqueStrings(current.missingAssignments.concat(student.missingAssignments || []));
      current.missingCorrections = uniqueStrings(current.missingCorrections.concat(student.missingCorrections || []));
    });
  };

  addStudents(classroomOsData.students, true);
  addStudents(spreadsheetData.students, false);
  return {
    students: Object.values(bySeat).sort((a, b) => a.studentNumber - b.studentNumber),
    debugColors: (classroomOsData.debugColors || []).concat(spreadsheetData.debugColors || [])
  };
}

function updateStatus(params) {
  const seat = String(params.seat || "").trim();
  const status = normalizeManualStatus(params.status);
  if (!isStudentSeat(seat)) {
    return { ok: false, error: "BAD_SEAT", message: "seat must be a number." };
  }

  const sheet = ensureStatusSheet();
  const row = findSeatRow(sheet, seat);
  if (row) {
    sheet.getRange(row, 1, 1, 3).setValues([[seat, status, new Date()]]);
  } else {
    sheet.appendRow([seat, status, new Date()]);
  }
  removeDuplicateSeatRows(sheet, seat, row || sheet.getLastRow());
  return getStatus();
}

function updateAllStatus(params) {
  const classCalm = parseBoolean(params.classCalm);
  const props = PropertiesService.getDocumentProperties();
  props.setProperty("classCalm", classCalm ? "true" : "false");
  props.setProperty("classCalmUpdatedAt", new Date().toISOString());
  return getStatus();
}

function readStatusStore() {
  const sheet = ensureStatusSheet();
  const values = sheet.getDataRange().getDisplayValues();
  const props = PropertiesService.getDocumentProperties();
  const store = { classCalm: parseBoolean(props.getProperty("classCalm")), students: {} };

  for (let r = 1; r < values.length; r++) {
    const first = values[r][0];
    const second = values[r][1];
    const third = values[r][2];

    if (first === "meta" && second === "classCalm") {
      store.classCalm = parseBoolean(third);
      continue;
    }
    if (first === "student" && isStudentSeat(second)) {
      store.students[second] = normalizeManualStatus(third);
      continue;
    }
    if (isStudentSeat(first)) store.students[first] = normalizeManualStatus(second);
  }
  return store;
}

function ensureStatusSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(STATUS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STATUS_SHEET_NAME);
    sheet.hideSheet();
    sheet.appendRow(["seat", "status", "updatedAt"]);
  } else {
    normalizeStatusSheetHeader(sheet);
  }
  return sheet;
}

function normalizeStatusSheetHeader(sheet) {
  const header = sheet.getRange(1, 1, 1, Math.max(3, sheet.getLastColumn())).getDisplayValues()[0];
  if (header[0] === "seat" && header[1] === "status" && header[2] === "updatedAt") return;
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["seat", "status", "updatedAt"]);
    return;
  }
  sheet.getRange(1, 1, 1, 3).setValues([["seat", "status", "updatedAt"]]);
}

function findSeatRow(sheet, seat) {
  const values = sheet.getDataRange().getDisplayValues();
  for (let r = 1; r < values.length; r++) {
    if (values[r][0] === seat) return r + 1;
    if (values[r][0] === "student" && values[r][1] === seat) return r + 1;
  }
  return 0;
}

function removeDuplicateSeatRows(sheet, seat, keepRow) {
  const values = sheet.getDataRange().getDisplayValues();
  for (let r = values.length - 1; r >= 1; r--) {
    const row = r + 1;
    const currentSeat = values[r][0] === "student" ? values[r][1] : values[r][0];
    if (row !== keepRow && currentSeat === seat) sheet.deleteRow(row);
  }
}

function scanStudentsAndMissing() {
  return scanSpreadsheetHomework(defaultHomeworkSheetNames(listAvailableHomeworkSheetNames()));
}

function scanSpreadsheetHomework(sheetNames) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bySeat = {};
  const debugColors = [];
  const selectedNames = new Set(parseHomeworkSheetNames(sheetNames));

  ss.getSheets().forEach(sheet => {
    const sheetName = sheet.getName();
    if (sheetName.charAt(0) === "_" || !selectedNames.has(sheetName)) return;

    const range = sheet.getDataRange();
    const values = range.getDisplayValues();
    const backgrounds = range.getBackgrounds();
    if (!values.length) return;

    const headers = values[HEADER_ROW - 1] || [];
    for (let r = FIRST_STUDENT_ROW - 1; r < values.length; r++) {
      const seat = String(values[r][SEAT_COLUMN - 1] || "").trim();
      const rawName = String(values[r][NAME_COLUMN - 1] || "").trim();
      if (!isStudentSeat(seat) || !rawName) continue;

      if (!bySeat[seat]) {
        bySeat[seat] = {
          seat,
          studentNumber: Number(seat),
          name: seat + "號 " + rawName,
          missingAssignments: [],
          missingCorrections: []
        };
      }

      for (let c = FIRST_ASSIGNMENT_COLUMN - 1; c < backgrounds[r].length; c++) {
        const color = backgrounds[r][c];
        const title = titleForCell(headers, c, sheetName);
        if (isDebuggableColor(color)) {
          debugColors.push({
            sheetName,
            row: r + 1,
            column: c + 1,
            title,
            color
          });
        }
        if (isRedLikeColor(color)) bySeat[seat].missingAssignments.push(title);
        else if (isYellowLikeColor(color)) bySeat[seat].missingCorrections.push(title);
      }
    }
  });

  const students = Object.values(bySeat)
    .sort((a, b) => a.studentNumber - b.studentNumber)
    .map(student => ({
      seat: student.seat,
      name: student.name,
      missingAssignments: [...new Set(student.missingAssignments)],
      missingCorrections: [...new Set(student.missingCorrections)]
    }));

  return { students, debugColors };
}

function readClassroomOSHomework() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CLASSROOM_OS_MIRROR_SHEET_NAME);
  if (!sheet) return { students: [], debugColors: [] };

  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  if (values.length < 2) return { students: [], debugColors: [] };

  const headers = buildHeaderIndex(values[0]);
  const seatIndex = findHeaderIndex(headers, ["座號", "seat", "seatNumber"]);
  const nameIndex = findHeaderIndex(headers, ["姓名", "name"]);
  const missingIndex = findHeaderIndex(headers, ["未交", "missing"]);
  const revisionIndex = findHeaderIndex(headers, ["訂正", "revision", "needsRevision", "needs_correction"]);
  const incompleteIndex = findHeaderIndex(headers, ["未完成", "incomplete", "pending"]);
  const canBreakIndex = findHeaderIndex(headers, ["可下課", "canBreak"]);
  const tabletBlockedIndex = findHeaderIndex(headers, ["禁用平板", "tabletBlocked"]);

  if (seatIndex < 0 || nameIndex < 0) return { students: [], debugColors: [] };

  const students = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const seat = String(row[seatIndex] || "").trim();
    const rawName = String(row[nameIndex] || "").trim();
    if (!isStudentSeat(seat) || !rawName) continue;

    const missingAssignments = splitMirrorList(missingIndex >= 0 ? row[missingIndex] : "");
    const missingCorrections = splitMirrorList(revisionIndex >= 0 ? row[revisionIndex] : "");
    const incompleteAssignments = splitMirrorList(incompleteIndex >= 0 ? row[incompleteIndex] : "");
    const canBreak = parseSheetBoolean(canBreakIndex >= 0 ? row[canBreakIndex] : "", true);
    const tabletBlocked = parseSheetBoolean(tabletBlockedIndex >= 0 ? row[tabletBlockedIndex] : "", false);

    students.push({
      seat,
      studentNumber: Number(seat),
      name: seat + "號 " + rawName.replace(/^\d+\s*號\s*/, ""),
      missingAssignments,
      missingCorrections,
      incompleteAssignments,
      canBreak,
      tabletBlocked
    });
  }

  students.sort((a, b) => a.studentNumber - b.studentNumber);
  return { students, debugColors: [] };
}

function readClassroomOsMirrorSheet() {
  return readClassroomOSHomework();
}

function buildHeaderIndex(headerRow) {
  const map = {};
  headerRow.forEach((header, index) => {
    const key = normalizeHeaderName(header);
    if (key) map[key] = index;
  });
  return map;
}

function findHeaderIndex(headers, names) {
  for (let i = 0; i < names.length; i++) {
    const key = normalizeHeaderName(names[i]);
    if (Object.prototype.hasOwnProperty.call(headers, key)) return headers[key];
  }
  return -1;
}

function normalizeHeaderName(value) {
  return String(value || "").trim().toLowerCase().replace(/\s+/g, "");
}

function splitMirrorList(value) {
  return String(value || "")
    .split(/\r?\n|[、，,]/)
    .map(item => item.trim())
    .filter(Boolean);
}

function parseSheetBoolean(value, fallback) {
  const text = String(value || "").trim().toLowerCase();
  if (value === true || text === "true" || text === "是" || text === "1" || text === "yes" || text === "y") return true;
  if (value === false || text === "false" || text === "否" || text === "0" || text === "no" || text === "n") return false;
  return fallback;
}

function titleForCell(headers, col, sheetName) {
  const header = String(headers[col] || "").trim();
  return sheetName + "｜" + (header || "未命名作業");
}

function isRedLikeColor(color) {
  const value = String(color || "").trim().toLowerCase();
  if (RED_COLORS.includes(value)) return true;
  const rgb = parseColorToRgb(value);
  if (!rgb) return false;
  return isStrictRed(rgb.r, rgb.g, rgb.b);
}

function isYellowLikeColor(color) {
  const value = String(color || "").trim().toLowerCase();
  return YELLOW_COLORS.includes(value);
}

function parseColorToRgb(value) {
  const hex = String(value || "").match(/^#([0-9a-f]{6})$/i);
  if (hex) return { r: parseInt(hex[1].slice(0,2),16), g: parseInt(hex[1].slice(2,4),16), b: parseInt(hex[1].slice(4,6),16) };
  const rgb = String(value || "").match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgb) return { r: Number(rgb[1]), g: Number(rgb[2]), b: Number(rgb[3]) };
  return null;
}

function isStrictRed(r, g, b) {
  if (r >= 220 && g <= 110 && b <= 110) return true;
  if (r >= 180 && g <= 140 && b <= 140 && r - g >= 50 && r - b >= 50) return true;
  return false;
}

function isStrictYellow(r, g, b) {
  return r === 255 && g === 255 && b === 0;
}

function isDebuggableColor(color) {
  const value = String(color || "").trim().toLowerCase();
  if (!value) return false;
  if (value === "#ffffff" || value === "white" || value === "rgb(255, 255, 255)" || value === "rgba(255, 255, 255, 1)") return false;
  return true;
}

function isRedCellColor(color) { return isRedLikeColor(color); }
function isYellowCellColor(color) { return isYellowLikeColor(color); }

function isStudentSeat(value) {
  return /^\d+$/.test(String(value || "").trim());
}

function normalizeManualStatus(value) {
  const status = String(value || "auto").trim();
  if (status === "ok") return "free";
  if (status === "free" || status === "calm" || status === "auto") return status;
  return "auto";
}

function parseBoolean(value) {
  return String(value || "").toLowerCase() === "true" || value === true;
}

function outputJson(data, callback) {
  const json = JSON.stringify(data);
  if (callback) {
    return ContentService
      .createTextOutput(String(callback).replace(/[^\w.$]/g, "") + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}


