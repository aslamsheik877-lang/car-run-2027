import React, { useState, useEffect } from "react";
import AsyncStorage from "@react-native-async-storage/async-storage";
import * as XLSX from "xlsx-js-style";
import JSZip from "jszip";
import * as FileSystem from "expo-file-system/legacy";
import * as DocumentPicker from "expo-document-picker";
import * as Sharing from "expo-sharing";

import {
  SafeAreaView,
  View,
  Text,
  TextInput,
  ScrollView,
  TouchableOpacity,
  StyleSheet,
  StatusBar,
  Alert,
  KeyboardAvoidingView,
  Platform,
  ImageBackground,
  ActivityIndicator
} from "react-native";

const STORAGE_KEY = "car_run_cases";
const STORAGE_SCHEMA_VERSION = 3;
// Stable local workspace id. Future sign-in can map this field to an authenticated supervisor id.
const LOCAL_PROFILE_ID = "local-supervisor";
const BACKUP_KEY = "car_run_cases_backup";
const TEMPLATE_KEY = "car_run_company_template_base64";
const TEMPLATE_NAME_KEY = "car_run_company_template_name";
const APP_YEAR = "2027";

const MONTH_NAMES = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"
];

const COLORS = {
  deep: "#073D43",
  deep2: "#0B5257",
  teal: "#087F83",
  tealLight: "#E5F4F1",
  green: "#79B83A",
  greenDark: "#16845C",
  blue: "#1475C9",
  background: "#F3F7F8",
  card: "#FFFFFF",
  text: "#173B45",
  muted: "#70838A",
  line: "#E2EAEC",
  red: "#C9364B",
  orange: "#D98620",
  purple: "#6257B8"
};

/* ------------------------ date and data helpers ------------------------ */

const formatLocalDate = (date) => {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
};

const isValidIsoDate = (value) => {
  const match = String(value ?? "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return false;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCFullYear() === year &&
    date.getUTCMonth() === month - 1 &&
    date.getUTCDate() === day;
};

const normalizeHeader = (value) => String(value ?? "")
  .toLowerCase()
  .replace(/[^a-z0-9\u0600-\u06ff]/g, "");

const numberValue = (value) => {
  if (value === null || value === undefined || value === "") return 0;
  const arabicDigits = String(value)
    .replace(/[٠-٩]/g, digit => String("٠١٢٣٤٥٦٧٨٩".indexOf(digit)))
    .replace(/[۰-۹]/g, digit => String("۰۱۲۳۴۵۶۷۸۹".indexOf(digit)));
  const normalized = arabicDigits
    .replace(/[٬,]/g, "")
    .replace(/[٫]/g, ".")
    .replace(/[^0-9.\-]/g, "")
    .trim();
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : 0;
};

const parseExcelDate = (value) => {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatLocalDate(value);
  }

  if (typeof value === "number") {
    const parts = XLSX.SSF.parse_date_code(value);
    if (parts && parts.y && parts.m && parts.d) {
      const result = `${parts.y}-${String(parts.m).padStart(2, "0")}-${String(parts.d).padStart(2, "0")}`;
      return isValidIsoDate(result) ? result : "";
    }
  }

  const raw = toLatinDigits(value).replace(/[٫٬]/g, "").trim();
  if (!raw) return "";

  const iso = raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (iso) {
    const result = `${iso[1]}-${String(iso[2]).padStart(2, "0")}-${String(iso[3]).padStart(2, "0")}`;
    return isValidIsoDate(result) ? result : "";
  }

  const dmy = raw.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (dmy) {
    const result = `${dmy[3]}-${String(dmy[2]).padStart(2, "0")}-${String(dmy[1]).padStart(2, "0")}`;
    return isValidIsoDate(result) ? result : "";
  }

  const parsed = new Date(raw);
  if (Number.isNaN(parsed.getTime())) return "";
  const result = formatLocalDate(parsed);
  return isValidIsoDate(result) ? result : "";
};

const toLatinDigits = (value) => String(value ?? "")
  .replace(/[٠-٩]/g, digit => String("٠١٢٣٤٥٦٧٨٩".indexOf(digit)))
  .replace(/[۰-۹]/g, digit => String("۰۱۲۳۴۵۶۷۸۹".indexOf(digit)));

const remainingFormula = (excelRow) => `IF(COUNTA(F${excelRow}:G${excelRow})=0,"",MAX(0,F${excelRow}-G${excelRow}))`;

const getCaseStatus = (shortage, paid) => {
  if (shortage <= 0) return "Unpaid";
  const remaining = shortage - paid;
  if (remaining <= 0) return "Paid";
  return paid > 0 ? "Partially Paid" : "Unpaid";
};

const normalizeSavedCase = (item, index) => {
  const shortage = numberValue(item?.shortage);
  const paid = numberValue(item?.paid);
  return {
    id: Number.isFinite(Number(item?.id)) && Number(item.id) > 0 ? Number(item.id) : index + 1,
    ownerId: String(item?.ownerId || LOCAL_PROFILE_ID),
    date: String(item?.date ?? ""),
    station: String(item?.station ?? ""),
    plate: String(item?.plate ?? ""),
    letters: String(item?.letters ?? "").toUpperCase(),
    shortage,
    paid,
    remaining: Math.max(0, shortage - paid),
    status: getCaseStatus(shortage, paid),
    report: String(item?.report ?? ""),
    notes: String(item?.notes ?? ""),
    supervisor: String(item?.supervisor ?? ""),
    emId: String(item?.emId ?? "")
  };
};

const nextCaseId = (items) => items.reduce(
  (highest, item) => Math.max(highest, Number(item?.id) || 0), 0
) + 1;

const excelSerialFromIso = (isoDate) => {
  const [year, month, day] = isoDate.split("-").map(Number);
  return Date.UTC(year, month - 1, day) / 86400000 + 25569;
};

const money = (n) => Number(n || 0).toLocaleString("en-US", {
  minimumFractionDigits: 2,
  maximumFractionDigits: 2
});

const displayDate = (iso) => {
  if (!isValidIsoDate(iso)) return String(iso || "—");
  const [year, month, day] = iso.split("-");
  return `${day}/${month}/${year}`;
};

/* ------------------------ company workbook helpers ------------------------ */

const HEADER_ALIASES = {
  caseNo: ["caseno", "casenumber", "case", "serialno", "serialnumber", "sno", "slno", "#"],
  date: ["rundate", "date", "carundate", "transactiondate", "التاريخ", "تاريخالهروب"],
  station: ["stationnumber", "stationno", "station", "stationid", "رقمالمحطة", "المحطة"],
  plate: ["platenumber", "plateno", "plate", "vehiclenumber", "رقماللوحة", "رقمالمركبة"],
  letters: ["plateletters", "plateletter", "letters", "حروفاللوحة"],
  shortage: ["shortageamount", "shortage", "shortagevalue", "قيمةالعجز", "مبلغالهروب"],
  paid: ["paidamount", "amountpaid", "paid", "المبلغالمسدد", "المبلغالمدفوع"],
  remaining: ["remainingamount", "remaining", "balance", "المتبقي"],
  status: ["paymentstatus", "status", "حالةالسداد"],
  report: ["reportnumber", "reportno", "report", "رقمالبلاغ"],
  notes: ["notes", "remarks", "ملاحظات"],
  supervisor: ["supervisor", "المشرف"],
  emId: ["emid", "employeeid", "employeeno", "em id"]
};

const findHeaderInfo = (rows) => {
  let best = { index: -1, score: 0, headers: [] };
  const maxRows = Math.min(rows.length, 30);
  for (let index = 0; index < maxRows; index += 1) {
    const headers = (rows[index] || []).map(normalizeHeader);
    const groups = ["date", "station", "plate", "shortage"];
    const score = groups.reduce((total, key) => total + (
      headers.some(header => HEADER_ALIASES[key].some(alias =>
        header === alias || (alias.length > 4 && header.includes(alias))
      )) ? 1 : 0
    ), 0);
    if (score > best.score) best = { index, score, headers };
  }
  return best.score >= 3 ? best : { index: -1, score: 0, headers: [] };
};

const getColumnMap = (headers) => {
  const findCol = (key, fallback = -1) => {
    const aliases = HEADER_ALIASES[key];
    const exact = headers.findIndex(header => aliases.includes(header));
    if (exact >= 0) return exact;
    const partial = headers.findIndex(header => aliases.some(alias => alias.length > 4 && header.includes(alias)));
    return partial >= 0 ? partial : fallback;
  };
  return {
    caseNo: findCol("caseNo", 0),
    date: findCol("date", 1),
    station: findCol("station", 2),
    plate: findCol("plate", 3),
    letters: findCol("letters", 4),
    shortage: findCol("shortage", 5),
    paid: findCol("paid", 6),
    remaining: findCol("remaining", 7),
    status: findCol("status", 8),
    report: findCol("report", 9),
    notes: findCol("notes", 10),
    // Do not guess L/M while importing a legacy template: M/N contains the summary.
    supervisor: findCol("supervisor", -1),
    emId: findCol("emId", -1)
  };
};

const hasMeaningfulRowData = (row, cols) => {
  const keys = ["date", "station", "plate", "letters", "shortage", "paid", "report", "notes", "supervisor", "emId"];
  return keys.some(key => {
    const column = cols[key];
    if (!Number.isInteger(column) || column < 0) return false;
    const value = row?.[column];
    if (value === null || value === undefined) return false;
    const text = String(value).trim();
    return text !== "" && text !== "0" && text !== "0.00";
  });
};

const getMonthIndexFromSheetName = (sheetName) => {
  const name = normalizeHeader(sheetName);
  return MONTH_NAMES.findIndex(month => {
    const full = normalizeHeader(month);
    const short = full.slice(0, 3);
    return name === full || name === short || name.includes(full) || name.startsWith(short);
  });
};

const setExcelCell = (worksheet, rowIndex, columnIndex, value, type, numberFormat) => {
  if (!Number.isInteger(columnIndex) || columnIndex < 0) return;
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
  const existing = worksheet[address] || {};
  const cell = { ...existing, v: value, t: type };
  delete cell.f;
  delete cell.w;
  if (numberFormat) {
    cell.z = numberFormat;
    cell.s = { ...(cell.s || {}), numFmt: numberFormat };
  }
  worksheet[address] = cell;
};

const setExcelFormula = (worksheet, rowIndex, columnIndex, formula, cachedValue, numberFormat, resultType = "n") => {
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
  const existing = worksheet[address] || {};
  const cell = { ...existing, t: resultType, f: formula, v: cachedValue };
  delete cell.w;
  if (numberFormat) {
    cell.z = numberFormat;
    cell.s = { ...(cell.s || {}), numFmt: numberFormat };
  }
  worksheet[address] = cell;
};

const cloneStyledCell = (worksheet, sourceAddress, targetAddress) => {
  const source = worksheet[sourceAddress];
  if (!source) return;
  const target = { ...source, v: "", t: "s" };
  delete target.f;
  delete target.w;
  worksheet[targetAddress] = target;
};

const moveSummaryRight = (worksheet) => {
  const range = worksheet["!ref"] ? XLSX.utils.decode_range(worksheet["!ref"]) : { s: { r: 0, c: 0 }, e: { r: 8, c: 13 } };
  // Legacy company template has summary in M:N. Move it to O:P to make room for L:M.
  for (let row = 0; row <= range.e.r; row += 1) {
    for (let col = 12; col <= 13; col += 1) {
      const from = XLSX.utils.encode_cell({ r: row, c: col });
      const to = XLSX.utils.encode_cell({ r: row, c: col + 2 });
      if (worksheet[from] && !worksheet[to]) worksheet[to] = { ...worksheet[from] };
      delete worksheet[from];
    }
  }
  if (Array.isArray(worksheet["!merges"])) {
    worksheet["!merges"] = worksheet["!merges"].map(merge => {
      const next = { s: { ...merge.s }, e: { ...merge.e } };
      if (next.s.c >= 12) next.s.c += 2;
      if (next.e.c >= 12) next.e.c += 2;
      return next;
    });
  }
  if (Array.isArray(worksheet["!cols"])) {
    const old = worksheet["!cols"];
    const shifted = [];
    old.forEach((col, index) => { shifted[index >= 12 ? index + 2 : index] = col; });
    shifted[11] = { ...(shifted[11] || {}), wch: 18 };
    shifted[12] = { ...(shifted[12] || {}), wch: 14 };
    shifted[13] = { ...(shifted[13] || {}), wch: 3 };
    worksheet["!cols"] = shifted;
  }
  range.e.c = Math.max(range.e.c + 2, 15);
  worksheet["!ref"] = XLSX.utils.encode_range(range);
};

const prepareMasterColumns = (worksheet, rows, headerRow) => {
  const headerCells = (rows[headerRow] || []).map(normalizeHeader);
  const hasSupervisor = headerCells.includes("supervisor") || headerCells.includes("المشرف");
  const hasEmId = headerCells.some(value => HEADER_ALIASES.emId.includes(value));
  const hasSummaryAtM = Boolean(worksheet["M2"] || worksheet["M3"] || worksheet["N3"]);
  const alreadyAtOP = Boolean(worksheet["O2"] || worksheet["O3"] || worksheet["P3"]);

  if (!hasSupervisor && !hasEmId && hasSummaryAtM && !alreadyAtOP) moveSummaryRight(worksheet);

  // Keep the two new fields fixed at L and M, matching the final approved template.
  cloneStyledCell(worksheet, XLSX.utils.encode_cell({ r: headerRow, c: 10 }), XLSX.utils.encode_cell({ r: headerRow, c: 11 }));
  cloneStyledCell(worksheet, XLSX.utils.encode_cell({ r: headerRow, c: 10 }), XLSX.utils.encode_cell({ r: headerRow, c: 12 }));
  setExcelCell(worksheet, headerRow, 11, "Supervisor", "s");
  setExcelCell(worksheet, headerRow, 12, "EM ID", "s");

  if (Array.isArray(worksheet["!merges"])) {
    worksheet["!merges"] = worksheet["!merges"].map(merge => {
      if (merge.s.r === 0 && merge.s.c === 0 && merge.e.c === 10) return { s: { ...merge.s }, e: { ...merge.e, c: 12 } };
      return merge;
    });
  }
  if (Array.isArray(worksheet["!cols"])) {
    worksheet["!cols"][11] = { ...(worksheet["!cols"][11] || {}), wch: 18 };
    worksheet["!cols"][12] = { ...(worksheet["!cols"][12] || {}), wch: 14 };
    worksheet["!cols"][13] = { ...(worksheet["!cols"][13] || {}), wch: 3 };
  }
  return { supervisor: 11, emId: 12 };
};

// xlsx-js-style does not write freeze panes, so the header rows are frozen in the generated sheet XML.
const addFreezePane = async (base64, frozenRows, sheetIndex = 0) => {
  try {
    const zip = await JSZip.loadAsync(base64, { base64: true });
    // XLSX worksheet XML files are written in workbook sheet order by xlsx-js-style.
    // Target the selected month instead of always freezing the first worksheet.
    const path = `xl/worksheets/sheet${Math.max(0, Number(sheetIndex) || 0) + 1}.xml`;
    if (!zip.file(path)) return base64;
    const xml = await zip.file(path).async("string");
    const paneXml = `<pane ySplit="${frozenRows}" topLeftCell="A${frozenRows + 1}" activePane="bottomLeft" state="frozen"/>`;
    const selectionXml = `<selection pane="bottomLeft" activeCell="A${frozenRows + 1}" sqref="A${frozenRows + 1}"/>`;
    let next = xml;
    if (/<pane\b[^>]*\/>/.test(next)) {
      next = next.replace(/<pane\b[^>]*\/>/, paneXml);
    } else if (/<sheetView([^>]*?)\/>/.test(next)) {
      next = next.replace(/<sheetView([^>]*?)\/>/, `<sheetView$1>${paneXml}${selectionXml}</sheetView>`);
    } else if (/<sheetView\b[^>]*>/.test(next)) {
      next = next.replace(/(<sheetView\b[^>]*>)/, `$1${paneXml}${selectionXml}`);
    } else {
      return base64;
    }
    if (!next.includes(selectionXml)) {
      if (/<selection\b[^>]*\/>/.test(next)) {
        next = next.replace(/<selection\b[^>]*\/>/, selectionXml);
      } else {
        next = next.replace(paneXml, `${paneXml}${selectionXml}`);
      }
    }
    if (next === xml) return base64;
    zip.file(path, next);
    return await zip.generateAsync({ type: "base64", compression: "DEFLATE" });
  } catch (error) {
    return base64;
  }
};

const COLUMN_FORMATS = ["0", "dd/mm/yyyy", "@", "@", "@", "#,##0.00", "#,##0.00", "#,##0.00", "General", "General", "General", "General", "General"];
const SUMMARY_FORMATS = { 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 7: "0", 8: "0", 9: "0" };

// Re-assert number formats after generic styling so they survive the export.
const applyNumberFormats = (worksheet, headerRow, lastRow) => {
  const force = (address, format) => {
    const cell = worksheet[address];
    if (!cell) return;
    cell.z = format;
    cell.s = { ...(cell.s || {}), numFmt: format };
  };
  for (let col = 0; col <= 12; col += 1) force(XLSX.utils.encode_cell({ r: headerRow, c: col }), "General");
  for (let row = headerRow + 1; row <= lastRow; row += 1) {
    COLUMN_FORMATS.forEach((format, col) => force(XLSX.utils.encode_cell({ r: row, c: col }), format));
  }
  Object.keys(SUMMARY_FORMATS).forEach(excelRow => force(`P${excelRow}`, SUMMARY_FORMATS[excelRow]));
};

const updateMonthlySummary = (worksheet, monthRecords, dataStartRow) => {
  const firstExcelDataRow = dataStartRow + 1;
  const finalExcelRow = 10003;
  const sumShortage = monthRecords.reduce((sum, item) => sum + numberValue(item.shortage), 0);
  const sumPaid = monthRecords.reduce((sum, item) => sum + numberValue(item.paid), 0);
  const sumRemaining = monthRecords.reduce((sum, item) => sum + Math.max(0, numberValue(item.shortage) - numberValue(item.paid)), 0);
  const paidCases = monthRecords.filter(item => getCaseStatus(numberValue(item.shortage), numberValue(item.paid)) === "Paid").length;
  const partialCases = monthRecords.filter(item => getCaseStatus(numberValue(item.shortage), numberValue(item.paid)) === "Partially Paid").length;
  const unpaidCases = monthRecords.filter(item => getCaseStatus(numberValue(item.shortage), numberValue(item.paid)) === "Unpaid").length;

  const summary = [
    ["MONTH SUMMARY", String(APP_YEAR)],
    ["Total Shortage", `SUM(F${firstExcelDataRow}:F${finalExcelRow})`, sumShortage],
    ["Total Paid", `SUM(G${firstExcelDataRow}:G${finalExcelRow})`, sumPaid],
    ["Remaining", `SUM(H${firstExcelDataRow}:H${finalExcelRow})`, sumRemaining],
    ["Recovery %", `IF(P3=0,0,P4/P3)`, sumShortage > 0 ? sumPaid / sumShortage : 0],
    ["Paid Cases", `COUNTIF(I${firstExcelDataRow}:I${finalExcelRow},"Paid")`, paidCases],
    ["Partial Cases", `COUNTIF(I${firstExcelDataRow}:I${finalExcelRow},"Partially Paid")`, partialCases],
    ["Unpaid Cases", `COUNTIF(I${firstExcelDataRow}:I${finalExcelRow},"Unpaid")`, unpaidCases]
  ];
  summary.forEach((entry, index) => {
    const row = index + 1; // Excel row 2 through 9.
    setExcelCell(worksheet, row, 14, entry[0], "s");
    if (index === 0) {
      setExcelCell(worksheet, row, 15, entry[1], "s");
    } else {
      setExcelFormula(worksheet, row, 15, entry[1], entry[2], index === 4 ? "0.0%" : (index <= 3 ? "#,##0.00" : "0"));
    }
  });
};

const updateImportedCompanyMonth = (workbook, records, monthIndex) => {
  if (!workbook?.SheetNames?.length) throw new Error("The imported company workbook has no worksheets.");
  let sheetName = workbook.SheetNames.find(name => getMonthIndexFromSheetName(name) === monthIndex);
  if (!sheetName && workbook.SheetNames.length === 1) sheetName = workbook.SheetNames[0];
  if (!sheetName || !workbook.Sheets[sheetName]) throw new Error(`The imported template does not contain a ${MONTH_NAMES[monthIndex]} worksheet.`);

  const sourceSheetIndex = workbook.SheetNames.indexOf(sheetName);
  const selectedSheetMetadata = Array.isArray(workbook.Workbook?.Sheets) ? workbook.Workbook.Sheets[sourceSheetIndex] : null;
  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: true });
  const headerInfo = findHeaderInfo(rows);
  if (headerInfo.index < 0) throw new Error("The selected monthly sheet does not contain the required company headings.");
  const headerRow = headerInfo.index;
  const nextHeader = (rows[headerRow + 1] || []).map(normalizeHeader);
  const hasSecondHeader = ["التاريخ", "المحطة", "رقماللوحة", "قيمةالعجز"].filter(alias => nextHeader.includes(alias)).length >= 2;
  const dataStartRow = headerRow + (hasSecondHeader ? 2 : 1);
  prepareMasterColumns(worksheet, rows, headerRow);
  const bodyStyleSource = XLSX.utils.encode_cell({ r: dataStartRow, c: 10 });
  cloneStyledCell(worksheet, bodyStyleSource, XLSX.utils.encode_cell({ r: dataStartRow, c: 11 }));
  cloneStyledCell(worksheet, bodyStyleSource, XLSX.utils.encode_cell({ r: dataStartRow, c: 12 }));

  const monthRecords = records
    .filter(item => isValidIsoDate(item.date) && item.date.startsWith(`${APP_YEAR}-`) && Number(item.date.slice(5, 7)) === monthIndex + 1)
    .map(normalizeSavedCase)
    .sort((a, b) => a.date.localeCompare(b.date) || a.id - b.id);

  const oldRange = worksheet["!ref"] ? XLSX.utils.decode_range(worksheet["!ref"]) : { s: { r: 0, c: 0 }, e: { r: dataStartRow, c: 15 } };
  const lastRowToClear = Math.max(oldRange.e.r, dataStartRow + monthRecords.length - 1);
  const styleSourceRow = dataStartRow;

  for (let rowIndex = dataStartRow; rowIndex <= lastRowToClear; rowIndex += 1) {
    for (let col = 0; col <= 12; col += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
      if (!worksheet[address] && rowIndex > styleSourceRow) {
        const source = XLSX.utils.encode_cell({ r: styleSourceRow, c: col });
        cloneStyledCell(worksheet, source, address);
      }
      const cell = worksheet[address];
      if (!cell) continue;
      const cleared = { ...cell, v: "", t: "s" };
      delete cleared.f;
      delete cleared.w;
      worksheet[address] = cleared;
    }
  }

  monthRecords.forEach((record, index) => {
    const rowIndex = dataStartRow + index;
    const excelRow = rowIndex + 1;
    setExcelCell(worksheet, rowIndex, 0, index + 1, "n", "0");
    setExcelCell(worksheet, rowIndex, 1, excelSerialFromIso(record.date), "n", "dd/mm/yyyy");
    setExcelCell(worksheet, rowIndex, 2, record.station, "s");
    setExcelCell(worksheet, rowIndex, 3, record.plate, "s");
    setExcelCell(worksheet, rowIndex, 4, record.letters || "", "s");
    setExcelCell(worksheet, rowIndex, 5, numberValue(record.shortage), "n", "#,##0.00");
    setExcelCell(worksheet, rowIndex, 6, numberValue(record.paid), "n", "#,##0.00");
    setExcelFormula(worksheet, rowIndex, 7, remainingFormula(excelRow), Math.max(0, numberValue(record.shortage) - numberValue(record.paid)), "#,##0.00");
    setExcelFormula(worksheet, rowIndex, 8, `IF(COUNTA(A${excelRow}:G${excelRow},J${excelRow}:M${excelRow})=0,\"\",IF(F${excelRow}<=0,\"Unpaid\",IF(H${excelRow}<=0,\"Paid\",IF(G${excelRow}>0,\"Partially Paid\",\"Unpaid\"))))`, getCaseStatus(numberValue(record.shortage), numberValue(record.paid)), undefined, "str");
    setExcelCell(worksheet, rowIndex, 9, record.report || "", "s");
    setExcelCell(worksheet, rowIndex, 10, record.notes || "", "s");
    setExcelCell(worksheet, rowIndex, 11, record.supervisor || "", "s");
    setExcelCell(worksheet, rowIndex, 12, record.emId || "", "s");
  });

  // Keep the company-style report readable on mobile and desktop.
  const titleStyle = { font: { name: "Arial", sz: 16, bold: true, color: { rgb: "FFFFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "FF073451" } }, alignment: { horizontal: "center", vertical: "center" } };
  const headerBorder = { top: { style: "thin", color: { rgb: "FFD8E4E3" } }, bottom: { style: "thin", color: { rgb: "FFD8E4E3" } }, left: { style: "thin", color: { rgb: "FFD8E4E3" } }, right: { style: "thin", color: { rgb: "FFD8E4E3" } } };
  const dataBorder = headerBorder;
  const titleCell = worksheet.A1 || { t: "s", v: "" };
  titleCell.v = "SASCO FUEL STATION CAR RUN REPORT"; titleCell.t = "s"; titleCell.s = titleStyle; worksheet.A1 = titleCell;
  if (Array.isArray(worksheet["!merges"])) worksheet["!merges"] = worksheet["!merges"].map(merge => merge.s.r === 0 && merge.s.c === 0 ? { s: { ...merge.s }, e: { ...merge.e, c: 12 } } : merge);
  const headerPalette = ["FF087F83", "FF087F83", "FF087F83", "FF1475C9", "FF1475C9", "FF1475C9", "FF1475C9", "FF1475C9", "FF1475C9", "FF1475C9", "FF087F83", "FF087F83", "FF087F83"];
  for (let col = 0; col <= 12; col += 1) {
    const address = XLSX.utils.encode_cell({ r: headerRow, c: col });
    const cell = worksheet[address] || { t: "s", v: "" };
    cell.s = { font: { name: "Arial", sz: 10, bold: true, color: { rgb: "FFFFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: headerPalette[col] } }, alignment: { horizontal: "center", vertical: "center", wrapText: true }, border: headerBorder };
    worksheet[address] = cell;
  }
  const visibleLastRow = Math.max(dataStartRow + monthRecords.length + 12, oldRange.e.r);
  for (let rowIndex = dataStartRow; rowIndex <= visibleLastRow; rowIndex += 1) {
    const excelRow = rowIndex + 1;
    for (let col = 0; col <= 12; col += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
      const cell = worksheet[address] || { t: "s", v: "" };
      cell.s = { font: { name: "Arial", sz: 10, color: { rgb: "FF173B45" } }, alignment: { vertical: "center", wrapText: true }, border: dataBorder };
      worksheet[address] = cell;
    }
    if (rowIndex >= dataStartRow + monthRecords.length) {
      setExcelFormula(worksheet, rowIndex, 7, remainingFormula(excelRow), "", "#,##0.00", "str");
      setExcelFormula(worksheet, rowIndex, 8, `IF(COUNTA(A${excelRow}:G${excelRow},J${excelRow}:M${excelRow})=0,\"\",IF(F${excelRow}<=0,\"Unpaid\",IF(H${excelRow}<=0,\"Paid\",IF(G${excelRow}>0,\"Partially Paid\",\"Unpaid\"))))`, "", undefined, "str");
    }
  }
  if (worksheet["!cols"]) {
    const widths = [10, 14, 13, 15, 15, 13, 12, 14, 19, 18, 28, 20, 16];
    widths.forEach((wch, index) => { worksheet["!cols"][index] = { ...(worksheet["!cols"][index] || {}), wch }; });
    worksheet["!cols"][13] = { ...(worksheet["!cols"][13] || {}), wch: 3 };
    worksheet["!cols"][14] = { ...(worksheet["!cols"][14] || {}), wch: 22 };
    worksheet["!cols"][15] = { ...(worksheet["!cols"][15] || {}), wch: 15 };
  }
  worksheet["!rows"] = worksheet["!rows"] || [];
  worksheet["!rows"][0] = { ...(worksheet["!rows"][0] || {}), hpt: 34 };
  worksheet["!rows"][headerRow] = { ...(worksheet["!rows"][headerRow] || {}), hpt: 36 };
  for (let rowIndex = dataStartRow; rowIndex <= visibleLastRow; rowIndex += 1) worksheet["!rows"][rowIndex] = { ...(worksheet["!rows"][rowIndex] || {}), hpt: 27 };

  updateMonthlySummary(worksheet, monthRecords, dataStartRow);
  applyNumberFormats(worksheet, headerRow, visibleLastRow);
  const lastDataRow = Math.max(dataStartRow + monthRecords.length - 1, dataStartRow);
  worksheet["!autofilter"] = { ref: `A${headerRow + 1}:M${lastDataRow + 1}` };
  const finalRange = worksheet["!ref"] ? XLSX.utils.decode_range(worksheet["!ref"]) : { s: { r: 0, c: 0 }, e: { r: 8, c: 15 } };
  finalRange.e.r = Math.max(finalRange.e.r, 8, lastDataRow);
  finalRange.e.c = Math.max(finalRange.e.c, 15);
  finalRange.s.r = 0;
  finalRange.s.c = 0;
  worksheet["!ref"] = XLSX.utils.encode_range(finalRange);

  // Only the month selected by the supervisor is retained in the exported file.
  workbook.SheetNames = [sheetName];
  Object.keys(workbook.Sheets).forEach(name => { if (name !== sheetName) delete workbook.Sheets[name]; });
  workbook.Workbook = workbook.Workbook || {};
  if (Array.isArray(workbook.Workbook.Sheets)) workbook.Workbook.Sheets = [selectedSheetMetadata || {}];
  workbook.Workbook.CalcPr = { calcMode: "auto", fullCalcOnLoad: true, forceFullCalc: true };
  return { workbook, sheetName, recordCount: monthRecords.length, freezeRows: dataStartRow };
};

const createFreshMonthlyWorkbook = (monthIndex, records) => {
  const month = MONTH_NAMES[monthIndex];
  const workbook = XLSX.utils.book_new();
  const monthRecords = records
    .filter(item => isValidIsoDate(item.date) && item.date.startsWith(`${APP_YEAR}-`) && Number(item.date.slice(5, 7)) === monthIndex + 1)
    .map(normalizeSavedCase)
    .sort((a, b) => a.date.localeCompare(b.date) || a.id - b.id);
  const rows = [
    [`CAR RUN REPORT - ${APP_YEAR} - ${month}`], [],
    ["Case #", "Run Date", "Station", "Plate Number", "Plate Letters", "Shortage", "Paid", "Remaining", "Payment Status", "Report Number", "Notes", "Supervisor", "EM ID"]
  ];
  monthRecords.forEach((record, index) => rows.push([
    index + 1, excelSerialFromIso(record.date), record.station, record.plate, record.letters,
    numberValue(record.shortage), numberValue(record.paid), Math.max(0, numberValue(record.shortage) - numberValue(record.paid)),
    getCaseStatus(numberValue(record.shortage), numberValue(record.paid)), record.report || "", record.notes || "", record.supervisor || "", record.emId || ""
  ]));
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 12 } }];
  worksheet["!cols"] = [
    { wch: 9 }, { wch: 13 }, { wch: 13 }, { wch: 16 }, { wch: 15 }, { wch: 14 }, { wch: 14 },
    { wch: 14 }, { wch: 19 }, { wch: 18 }, { wch: 30 }, { wch: 18 }, { wch: 14 }, { wch: 3 }, { wch: 20 }, { wch: 14 }
  ];
  worksheet["!autofilter"] = { ref: `A3:M${Math.max(3, monthRecords.length + 3)}` };
  worksheet["!freeze"] = { xSplit: 0, ySplit: 3, topLeftCell: "A4", activePane: "bottomLeft", state: "frozen" };
  const borderColor = "D8E4E3";
  const border = { top: { style: "thin", color: { rgb: borderColor } }, bottom: { style: "thin", color: { rgb: borderColor } }, left: { style: "thin", color: { rgb: borderColor } }, right: { style: "thin", color: { rgb: borderColor } } };
  const titleStyle = { font: { name: "Arial", sz: 16, bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "075157" } }, alignment: { horizontal: "center", vertical: "center" }, border };
  const headerStyle = { font: { name: "Arial", sz: 10, bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "078486" } }, alignment: { horizontal: "center", vertical: "center", wrapText: true }, border };
  const dataStyle = { font: { name: "Arial", sz: 10, color: { rgb: "24434A" } }, alignment: { vertical: "center" }, border };
  for (let col = 0; col <= 12; col += 1) {
    const title = XLSX.utils.encode_cell({ r: 0, c: col });
    worksheet[title] = { ...(worksheet[title] || {}), s: titleStyle };
    const header = XLSX.utils.encode_cell({ r: 2, c: col });
    worksheet[header] = { ...(worksheet[header] || {}), s: headerStyle };
  }
  for (let i = 0; i < monthRecords.length; i += 1) {
    const rowIndex = i + 3;
    for (let col = 0; col <= 12; col += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
      worksheet[address] = { ...(worksheet[address] || {}), s: dataStyle };
    }
    if (worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: 1 })]) worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: 1 })].z = "dd/mm/yyyy";
    if (worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: 0 })]) worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: 0 })].z = "0";
    ["F", "G"].forEach((letter, k) => { const c = worksheet[`${letter}${rowIndex + 1}`]; if (c) c.z = "#,##0.00"; });
    setExcelFormula(worksheet, rowIndex, 7, remainingFormula(rowIndex + 1), Math.max(0, numberValue(monthRecords[i].shortage) - numberValue(monthRecords[i].paid)), "#,##0.00");
    setExcelFormula(worksheet, rowIndex, 8, `IF(COUNTA(A${rowIndex + 1}:G${rowIndex + 1},J${rowIndex + 1}:M${rowIndex + 1})=0,\"\",IF(F${rowIndex + 1}<=0,\"Unpaid\",IF(H${rowIndex + 1}<=0,\"Paid\",IF(G${rowIndex + 1}>0,\"Partially Paid\",\"Unpaid\"))))`, getCaseStatus(monthRecords[i].shortage, monthRecords[i].paid), undefined, "str");
  }
  const summaryRows = [
    ["MONTH SUMMARY", String(APP_YEAR)], ["Total Shortage", null], ["Total Paid", null], ["Remaining", null],
    ["Recovery %", null], ["Paid Cases", null], ["Partial Cases", null], ["Unpaid Cases", null]
  ];
  summaryRows.forEach((row, index) => {
    const rowIndex = index + 1;
    setExcelCell(worksheet, rowIndex, 14, row[0], "s");
    setExcelCell(worksheet, rowIndex, 15, row[1] || "", "s");
  });
  for (let spare = 0; spare < 12; spare += 1) {
    const rowIndex = monthRecords.length + 3 + spare;
    const excelRow = rowIndex + 1;
    for (let col = 0; col <= 12; col += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
      worksheet[address] = { ...(worksheet[address] || { t: "s", v: "" }), s: dataStyle };
    }
    setExcelFormula(worksheet, rowIndex, 7, remainingFormula(excelRow), "", "#,##0.00", "str");
    setExcelFormula(worksheet, rowIndex, 8, `IF(COUNTA(A${excelRow}:G${excelRow},J${excelRow}:M${excelRow})=0,"",IF(F${excelRow}<=0,"Unpaid",IF(H${excelRow}<=0,"Paid",IF(G${excelRow}>0,"Partially Paid","Unpaid"))))`, "", undefined, "str");
  }
  updateMonthlySummary(worksheet, monthRecords, 3);
  const summaryBorder = { top: { style: "thin", color: { rgb: "FFD8E4E3" } }, bottom: { style: "thin", color: { rgb: "FFD8E4E3" } }, left: { style: "thin", color: { rgb: "FFD8E4E3" } }, right: { style: "thin", color: { rgb: "FFD8E4E3" } } };
  for (let rowIndex = 1; rowIndex <= 8; rowIndex += 1) {
    for (let col = 14; col <= 15; col += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
      const cell = worksheet[address] || { t: "s", v: "" };
      cell.s = { font: { name: "Arial", sz: rowIndex === 1 ? 11 : 10, bold: rowIndex === 1 || col === 14, color: { rgb: rowIndex === 1 ? "FFFFFFFF" : "FF102B46" } }, fill: { patternType: "solid", fgColor: { rgb: rowIndex === 1 ? "FF073451" : (col === 14 ? "FFEAF2F8" : "FFFFFFFF") } }, alignment: { horizontal: rowIndex === 1 ? "center" : (col === 14 ? "left" : "right"), vertical: "center", wrapText: true }, border: summaryBorder };
      worksheet[address] = cell;
    }
  }
  applyNumberFormats(worksheet, 2, monthRecords.length + 14);
  worksheet["!ref"] = `A1:P${Math.max(9, monthRecords.length + 15)}`;
  XLSX.utils.book_append_sheet(workbook, worksheet, month);
  workbook.Workbook = { CalcPr: { calcMode: "auto", fullCalcOnLoad: true, forceFullCalc: true } };
  return workbook;
};

/* ------------------------ reusable UI components ------------------------ */

const BrandMark = () => (
  <View style={styles.brandMark}>
    <Text style={styles.brandArabic}>ساسكو</Text>
    <View style={styles.brandDivider} />
    <Text style={styles.brandEnglish}>SASCO</Text>
  </View>
);

const Field = ({ label, value, onChangeText, keyboardType, placeholder, multiline }) => (
  <View style={styles.field}>
    <Text style={styles.label}>{label}</Text>
    <TextInput
      style={[styles.input, multiline && styles.multilineInput]}
      value={value}
      onChangeText={onChangeText}
      keyboardType={keyboardType || "default"}
      placeholder={placeholder || `Enter ${label}`}
      placeholderTextColor="#9AA9AD"
      multiline={Boolean(multiline)}
      textAlignVertical={multiline ? "top" : "center"}
      autoCapitalize={label.toLowerCase().includes("letter") ? "characters" : "none"}
    />
  </View>
);

const StatCard = ({ label, value, accent, symbol, count }) => (
  <View style={styles.statCard}>
    <View style={[styles.statIcon, { backgroundColor: accent + "18" }]}>
      <Text style={[styles.statSymbol, { color: accent }]}>{symbol}</Text>
    </View>
    <View style={styles.statCopy}>
      <Text style={styles.statLabel}>{label}</Text>
      <Text style={[styles.statValue, { color: accent }]}>{count ? String(value) : money(value)}</Text>
    </View>
    <View style={[styles.statAccent, { backgroundColor: accent }]} />
  </View>
);

const SectionHeading = ({ title, action, onAction }) => (
  <View style={styles.sectionHeadingRow}>
    <View style={styles.sectionAccent} />
    <Text style={styles.sectionHeading}>{title}</Text>
    {action ? (
      <TouchableOpacity onPress={onAction} style={styles.sectionAction}>
        <Text style={styles.sectionActionText}>{action} ›</Text>
      </TouchableOpacity>
    ) : null}
  </View>
);

/* ------------------------------ main app ------------------------------ */

export default function App() {
  const [tab, setTab] = useState("Dashboard");
  const [cases, setCases] = useState([]);
  const [storageReady, setStorageReady] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [search, setSearch] = useState("");
  const [companyTemplateBase64, setCompanyTemplateBase64] = useState("");
  const [companyTemplateName, setCompanyTemplateName] = useState("");
  const [busyAction, setBusyAction] = useState("");
  const [selectedExportMonth, setSelectedExportMonth] = useState(() => {
    const now = new Date();
    return String(now.getFullYear()) === APP_YEAR ? now.getMonth() : 0;
  });
  const [additionalDetailsExpanded, setAdditionalDetailsExpanded] = useState(false);

  const today = formatLocalDate(new Date());
  const emptyForm = {
    date: today.startsWith(`${APP_YEAR}-`) ? today : `${APP_YEAR}-01-01`,
    station: "",
    plate: "",
    letters: "",
    shortage: "",
    paid: "",
    report: "",
    notes: "",
    supervisor: "",
    emId: ""
  };
  const [form, setForm] = useState(emptyForm);

  useEffect(() => {
    const loadSavedData = async () => {
      let saved = null;
      try {
        saved = await AsyncStorage.getItem(STORAGE_KEY);
      } catch (error) {
        Alert.alert("Storage Error", "Saved records could not be read. Please restart the app.");
        return;
      }

      try {
        if (saved) {
          const parsed = JSON.parse(saved);
          // Migrate legacy array storage and accept the versioned local-first record envelope.
          const legacyRecords = Array.isArray(parsed) ? parsed : (parsed?.records || []);
          if (Array.isArray(legacyRecords)) {
            setCases(legacyRecords.map(normalizeSavedCase));
            AsyncStorage.setItem(BACKUP_KEY, saved).catch(() => {});
          }
        }
      } catch (error) {
        try { await AsyncStorage.setItem(BACKUP_KEY, saved); } catch (backupError) { /* preserve best effort */ }
        Alert.alert("Storage Error", "Saved records were damaged. A backup copy was kept.");
      }

      try {
        const template = await AsyncStorage.getItem(TEMPLATE_KEY);
        const templateName = await AsyncStorage.getItem(TEMPLATE_NAME_KEY);
        if (template) setCompanyTemplateBase64(template);
        if (templateName) setCompanyTemplateName(templateName);
      } catch (error) {
        Alert.alert("Template Notice", "The saved company Excel template could not be loaded. You can import it again.");
      }
      setStorageReady(true);
    };
    loadSavedData();
  }, []);

  useEffect(() => {
    if (!storageReady) return;
    AsyncStorage.setItem(STORAGE_KEY, JSON.stringify({
      schemaVersion: STORAGE_SCHEMA_VERSION,
      workspaceId: LOCAL_PROFILE_ID,
      records: cases.map(item => ({ ...item, ownerId: item.ownerId || LOCAL_PROFILE_ID }))
    }))
      .catch(() => Alert.alert("Storage Error", "Records could not be saved."));
  }, [cases, storageReady]);

  const shortage = numberValue(form.shortage);
  const paid = numberValue(form.paid);
  const remaining = Math.max(0, shortage - paid);
  const status = getCaseStatus(shortage, paid);
  const totalShortage = cases.reduce((sum, item) => sum + numberValue(item.shortage), 0);
  const totalPaid = cases.reduce((sum, item) => sum + numberValue(item.paid), 0);
  const totalRemaining = cases.reduce((sum, item) => sum + Math.max(0, numberValue(item.shortage) - numberValue(item.paid)), 0);

  const updateField = (key, value) => setForm(previous => ({ ...previous, [key]: value }));

  const goToTab = (nextTab) => {
    if (nextTab === "Add Case") {
      if (!editingId) setForm({ ...emptyForm });
      setAdditionalDetailsExpanded(false);
    } else if (editingId) {
      setEditingId(null);
      setForm({ ...emptyForm });
    }
    setTab(nextTab);
  };

  const saveCase = () => {
    if (!form.station.trim() || !form.plate.trim() || !form.shortage.trim()) {
      Alert.alert("Missing information", "Please enter Station, Plate Number and Shortage Amount.");
      return;
    }
    if (!String(form.date || "").startsWith(`${APP_YEAR}-`) || !isValidIsoDate(form.date)) {
      Alert.alert(`${APP_YEAR} records only`, `Please enter a valid date between 1 January and 31 December ${APP_YEAR}.`);
      return;
    }
    if (shortage <= 0 || paid < 0) {
      Alert.alert("Invalid amount", "Shortage must be greater than 0 and Paid cannot be negative.");
      return;
    }

    const record = {
      id: editingId ?? nextCaseId(cases),
      ownerId: editingId ? (cases.find(item => item.id === editingId)?.ownerId || LOCAL_PROFILE_ID) : LOCAL_PROFILE_ID,
      date: form.date,
      station: form.station.trim(),
      plate: form.plate.trim(),
      letters: form.letters.trim().toUpperCase(),
      shortage,
      paid,
      remaining,
      status,
      report: form.report.trim(),
      notes: form.notes.trim(),
      supervisor: form.supervisor.trim(),
      emId: form.emId.trim()
    };

    if (editingId) {
      setCases(previous => previous.map(item => item.id === editingId ? record : item));
      Alert.alert("Updated", "Car Run case updated successfully.");
    } else {
      setCases(previous => [...previous, record]);
      Alert.alert("Saved", `New ${APP_YEAR} Car Run case added successfully.`);
    }
    setForm({ ...emptyForm });
    setAdditionalDetailsExpanded(false);
    setEditingId(null);
    setTab("Cases");
  };

  const deleteCase = () => {
    if (!editingId) return;
    Alert.alert("Delete case", `Delete Case #${editingId}? This cannot be undone.`, [
      { text: "Cancel", style: "cancel" },
      {
        text: "Delete",
        style: "destructive",
        onPress: () => {
          setCases(previous => previous.filter(item => item.id !== editingId));
          setEditingId(null);
          setForm({ ...emptyForm });
          setAdditionalDetailsExpanded(false);
          setTab("Cases");
        }
      }
    ]);
  };

  const editCase = (item) => {
    setForm({
      date: item.date,
      station: item.station || "",
      plate: item.plate || "",
      letters: item.letters || "",
      shortage: String(item.shortage),
      paid: String(item.paid),
      report: item.report || "",
      notes: item.notes || "",
      supervisor: item.supervisor || "",
      emId: item.emId || ""
    });
    setEditingId(item.id);
    setAdditionalDetailsExpanded(Boolean(item.supervisor || item.emId || item.notes));
    setTab("Add Case");
  };

  /* ------------------------------ import ------------------------------ */

  const importExcel = async () => {
    if (!storageReady || busyAction) return;
    setBusyAction("import");
    try {
      const result = await DocumentPicker.getDocumentAsync({
        type: [
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "application/vnd.ms-excel",
          "text/csv",
          "application/octet-stream"
        ],
        copyToCacheDirectory: true,
        multiple: false
      });
      if (result.canceled || !result.assets?.length) return;

      const file = result.assets[0];
      const base64 = await FileSystem.readAsStringAsync(file.uri, {
        encoding: FileSystem.EncodingType.Base64
      });
      const workbook = XLSX.read(base64, { type: "base64", cellStyles: true });
      const imported = [];
      let outsideYear = 0;
      let invalidAmounts = 0;
      let invalidRows = 0;
      let recognizedSheets = 0;

      workbook.SheetNames.forEach(sheetName => {
        const worksheet = workbook.Sheets[sheetName];
        if (!worksheet) return;
        const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: true });
        if (!rows.length) return;
        const headerInfo = findHeaderInfo(rows);
        if (headerInfo.index < 0) return;
        recognizedSheets += 1;
        const cols = getColumnMap(headerInfo.headers);

        rows.slice(headerInfo.index + 1).forEach(row => {
          // Ignore truly empty/formatted template rows, including rows that only contain a serial placeholder.
          if (!hasMeaningfulRowData(row, cols)) return;

          const rawDate = row[cols.date];
          const date = parseExcelDate(rawDate);
          const station = String(row[cols.station] ?? "").trim();
          const plate = String(row[cols.plate] ?? "").trim();
          const shortageRaw = row[cols.shortage];
          const shortageAmount = numberValue(shortageRaw);

          if (!date || !station || !plate || shortageAmount <= 0) {
            invalidRows += 1;
            return;
          }


          if (!date.startsWith(`${APP_YEAR}-`)) {
            outsideYear += 1;
            return;
          }
          const paidAmount = numberValue(row[cols.paid]);
          if (paidAmount < 0) {
            invalidAmounts += 1;
            return;
          }

          imported.push({
            date,
            station,
            plate,
            letters: String(row[cols.letters] ?? "").trim().toUpperCase(),
            shortage: shortageAmount,
            paid: paidAmount,
            remaining: Math.max(0, shortageAmount - paidAmount),
            status: getCaseStatus(shortageAmount, paidAmount),
            report: String(row[cols.report] ?? "").trim(),
            notes: String(row[cols.notes] ?? "").trim(),
            supervisor: cols.supervisor >= 0 ? String(row[cols.supervisor] ?? "").trim() : "",
            emId: cols.emId >= 0 ? String(row[cols.emId] ?? "").trim() : ""
          });
        });
      });

      if (recognizedSheets === 0) {
        Alert.alert("Excel format not recognized", "I could not find the Run Date, Station, Plate and Shortage headings. Please choose the original company Car Run workbook.");
        return;
      }

      // Save the selected company workbook even when it is an empty template. Future exports update this same template.
      await AsyncStorage.setItem(TEMPLATE_KEY, base64);
      await AsyncStorage.setItem(TEMPLATE_NAME_KEY, file.name || "Company Excel Template.xlsx");
      setCompanyTemplateBase64(base64);
      setCompanyTemplateName(file.name || "Company Excel Template.xlsx");

      const recordKey = item => [
        item.date,
        item.station,
        item.plate,
        item.letters,
        numberValue(item.shortage),
        item.report
      ].map(value => String(value ?? "").trim().toLowerCase()).join("|");

      const seen = new Set(cases.map(recordKey));
      const additions = [];
      let duplicates = 0;
      imported.forEach(record => {
        const key = recordKey(record);
        if (seen.has(key)) {
          duplicates += 1;
          return;
        }
        seen.add(key);
        additions.push(record);
      });

      if (additions.length) {
        const firstId = nextCaseId(cases);
        const savedRecords = additions.map((record, index) => ({ ...record, id: firstId + index, ownerId: LOCAL_PROFILE_ID }));
        setCases(previous => [...previous, ...savedRecords]);
      }

      if (additions.length === 0 && imported.length === 0) {
        Alert.alert(
          "Company Excel template saved",
          `${file.name || "The company workbook"} is now linked to the app. No existing case records were found. New cases will be added to the correct monthly sheet when you export.`
        );
      } else {
        Alert.alert(
          "Import finished",
          `${additions.length} new ${APP_YEAR} records added. Duplicates skipped: ${duplicates}. Outside ${APP_YEAR}: ${outsideYear}. Invalid amounts: ${invalidAmounts}. Incomplete rows skipped: ${invalidRows}.\n\nCompany template saved: ${file.name || "Company Excel"}`
        );
      }
    } catch (error) {
      Alert.alert("Import Error", String(error?.message || error));
    } finally {
      setBusyAction("");
    }
  };

  /* ------------------------------ monthly export ------------------------------ */

  const exportMonthlyExcel = async () => {
    if (busyAction) return;
    setBusyAction("monthly-export");
    try {
      const monthName = MONTH_NAMES[selectedExportMonth];
      const monthRecords = cases
        .filter(item => isValidIsoDate(item.date) && item.date.startsWith(`${APP_YEAR}-`) && Number(item.date.slice(5, 7)) === selectedExportMonth + 1)
        .map(normalizeSavedCase);

      let workbook;
      let freezeRows = 3;
      let freezeSheetIndex = 0;
      if (companyTemplateBase64) {
        workbook = XLSX.read(companyTemplateBase64, { type: "base64", cellStyles: true });
        const result = updateImportedCompanyMonth(workbook, monthRecords, selectedExportMonth);
        workbook = result.workbook;
        freezeRows = result.freezeRows;
        freezeSheetIndex = Math.max(0, workbook.SheetNames.indexOf(result.sheetName));
      } else {
        workbook = createFreshMonthlyWorkbook(selectedExportMonth, monthRecords);
      }

      let base64 = XLSX.write(workbook, {
        bookType: "xlsx",
        type: "base64",
        cellStyles: true,
        compression: true
      });
      base64 = await addFreezePane(base64, freezeRows, freezeSheetIndex);
      const fileName = `SASCO_Car_Run_${monthName}_${APP_YEAR}.xlsx`;
      const fileUri = `${FileSystem.cacheDirectory}${fileName}`;
      await FileSystem.writeAsStringAsync(fileUri, base64, {
        encoding: FileSystem.EncodingType.Base64
      });
      if (await Sharing.isAvailableAsync()) {
        await Sharing.shareAsync(fileUri, {
          mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          dialogTitle: `Export ${monthName} ${APP_YEAR} Car Run Report`
        });
      } else {
        Alert.alert("Monthly report ready", `Saved ${fileName} at ${fileUri}`);
      }
    } catch (error) {
      Alert.alert("Monthly Export Error", String(error?.message || error));
    } finally {
      setBusyAction("");
    }
  };

  /* ------------------------------ search ------------------------------ */

  const query = search.trim().toLowerCase();
  const filteredCases = cases
    .filter(item => [item.plate, item.letters, item.station, item.report, String(item.id)]
      .some(value => String(value ?? "").toLowerCase().includes(query)))
    .sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
  const recentCases = [...cases].sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id).slice(0, 4);
  const paidCount = cases.filter(item => item.status === "Paid").length;
  const partialCount = cases.filter(item => item.status === "Partially Paid").length;
  const unpaidCount = cases.filter(item => item.status === "Unpaid").length;

  /* ------------------------------ render ------------------------------ */

  return (
    <SafeAreaView style={styles.container}>
      <StatusBar backgroundColor={COLORS.deep} barStyle="light-content" />

      <ImageBackground
        source={require("./assets/sasco_station_banner.jpg")}
        style={styles.hero}
        imageStyle={styles.heroImage}
        resizeMode="cover"
      >
        <View style={styles.heroOverlay} />
        <BrandMark />
        <View style={styles.heroTextWrap}>
          <Text style={styles.heroTitle}>CAR RUN MANAGEMENT</Text>
          <Text style={styles.heroSubtitle}>RUN CAR • CASE RECORD SYSTEM</Text>
          <Text style={styles.heroBrandLine}>SASCO STATION OPERATIONS</Text>
        </View>
      </ImageBackground>

      <View style={styles.actionsWrap}>
        <TouchableOpacity
          style={[styles.actionButton, styles.importButton]}
          onPress={importExcel}
          disabled={Boolean(busyAction)}
          activeOpacity={0.86}
        >
          {busyAction === "import" ? <ActivityIndicator color="#FFFFFF" /> : <Text style={styles.actionIcon}>⇧</Text>}
          <View style={styles.actionDivider} />
          <Text style={styles.actionLabel}>IMPORT COMPANY EXCEL</Text>
          <Text style={styles.actionArrow}>›</Text>
        </TouchableOpacity>
        <View style={styles.monthExportWrap}>
          <Text style={styles.monthExportTitle}>CHOOSE MONTH TO EXPORT · {APP_YEAR}</Text>
          <Text style={styles.monthExportHint}>{MONTH_NAMES[selectedExportMonth]} {APP_YEAR} · {cases.filter(item => isValidIsoDate(item.date) && item.date.startsWith(`${APP_YEAR}-`) && Number(item.date.slice(5, 7)) === selectedExportMonth + 1).length} saved cases</Text>
          <ScrollView horizontal showsHorizontalScrollIndicator={false} contentContainerStyle={styles.monthPickerRow}>
            {MONTH_NAMES.map((month, index) => (
              <TouchableOpacity
                key={month}
                style={[styles.monthChip, selectedExportMonth === index && styles.monthChipActive]}
                onPress={() => setSelectedExportMonth(index)}
                disabled={Boolean(busyAction)}
              >
                <Text style={[styles.monthChipText, selectedExportMonth === index && styles.monthChipTextActive]}>{month.slice(0, 3)}</Text>
              </TouchableOpacity>
            ))}
          </ScrollView>
          <TouchableOpacity
            style={[styles.actionButton, styles.monthExportButton]}
            onPress={exportMonthlyExcel}
            disabled={Boolean(busyAction)}
            activeOpacity={0.86}
          >
            {busyAction === "monthly-export" ? <ActivityIndicator color="#FFFFFF" /> : <Text style={styles.actionIcon}>⇩</Text>}
            <View style={styles.actionDivider} />
            <Text style={styles.actionLabel}>EXPORT SELECTED MONTH</Text>
            <Text style={styles.actionArrow}>›</Text>
          </TouchableOpacity>
        </View>
        {companyTemplateName ? (
          <Text style={styles.templateHint}>Linked template: {companyTemplateName}</Text>
        ) : (
          <Text style={styles.templateHint}>Import your company workbook once to preserve its Excel format</Text>
        )}
      </View>

      <View style={styles.screenArea}>
        {tab === "Dashboard" && (
          <ScrollView contentContainerStyle={styles.content} showsVerticalScrollIndicator={false}>
            <View style={styles.dashboardTitleRow}>
              <View>
                <Text style={styles.pageTitle}>Dashboard</Text>
                <Text style={styles.pageSubtitle}>{APP_YEAR} • Station case overview</Text>
              </View>
              <View style={styles.yearPill}>
                <Text style={styles.yearPillText}>▦  {APP_YEAR}</Text>
              </View>
            </View>

            <View style={styles.statsGrid}>
              <StatCard label="Total Shortages" value={totalShortage} accent={COLORS.teal} symbol="▣" />
              <StatCard label="Total Paid" value={totalPaid} accent={COLORS.greenDark} symbol="▤" />
              <StatCard label="Total Remaining" value={totalRemaining} accent={COLORS.red} symbol="◷" />
              <StatCard label="Total Cases" value={cases.length} accent={COLORS.purple} symbol="✓" count />
            </View>

            <View style={styles.panel}>
              <SectionHeading title="CASE STATUS" />
              <View style={styles.statusLine}>
                <View style={[styles.statusIcon, { backgroundColor: "#E0F4E8" }]}><Text style={{ color: COLORS.greenDark, fontWeight: "900" }}>✓</Text></View>
                <Text style={styles.statusName}>Paid</Text>
                <Text style={[styles.statusValue, { color: COLORS.greenDark }]}>{paidCount}</Text>
              </View>
              <View style={styles.statusLine}>
                <View style={[styles.statusIcon, { backgroundColor: "#FFF0D8" }]}><Text style={{ color: COLORS.orange, fontWeight: "900" }}>◷</Text></View>
                <Text style={styles.statusName}>Partially Paid</Text>
                <Text style={[styles.statusValue, { color: COLORS.orange }]}>{partialCount}</Text>
              </View>
              <View style={[styles.statusLine, styles.lastStatusLine]}>
                <View style={[styles.statusIcon, { backgroundColor: "#FCE5E8" }]}><Text style={{ color: COLORS.red, fontWeight: "900" }}>!</Text></View>
                <Text style={styles.statusName}>Unpaid</Text>
                <Text style={[styles.statusValue, { color: COLORS.red }]}>{unpaidCount}</Text>
              </View>
            </View>

            <View style={styles.panel}>
              <SectionHeading title="RECENT CASES" action="View All" onAction={() => goToTab("Cases")} />
              {recentCases.length === 0 ? (
                <Text style={styles.emptyRecent}>No cases yet. Add your first car run case.</Text>
              ) : (
                <View style={styles.recentTable}>
                  <View style={styles.recentHeader}>
                    <Text style={[styles.recentHeaderText, { flex: 1.05 }]}>Date</Text>
                    <Text style={[styles.recentHeaderText, { flex: 0.95 }]}>Plate</Text>
                    <Text style={[styles.recentHeaderText, { flex: 0.9, textAlign: "right" }]}>Shortage</Text>
                    <Text style={[styles.recentHeaderText, { flex: 1.05, textAlign: "right" }]}>Status</Text>
                  </View>
                  {recentCases.map(item => {
                    const statusColor = item.status === "Paid" ? COLORS.greenDark : item.status === "Unpaid" ? COLORS.red : COLORS.orange;
                    return (
                      <TouchableOpacity key={item.id} style={styles.recentRow} onPress={() => editCase(item)}>
                        <Text style={[styles.recentCell, { flex: 1.05 }]}>{displayDate(item.date)}</Text>
                        <Text style={[styles.recentCell, { flex: 0.95 }]} numberOfLines={1}>{item.plate}</Text>
                        <Text style={[styles.recentCell, { flex: 0.9, textAlign: "right" }]}>{money(item.shortage)}</Text>
                        <View style={{ flex: 1.05, alignItems: "flex-end" }}>
                          <Text style={[styles.statusChip, { color: statusColor, backgroundColor: statusColor + "18" }]}>{item.status}</Text>
                        </View>
                      </TouchableOpacity>
                    );
                  })}
                </View>
              )}
            </View>

            <TouchableOpacity style={styles.addNewButton} onPress={() => goToTab("Add Case")} activeOpacity={0.88}>
              <Text style={styles.addNewSymbol}>＋</Text>
              <Text style={styles.addNewText}>ADD NEW CAR RUN CASE</Text>
            </TouchableOpacity>
          </ScrollView>
        )}

        {tab === "Add Case" && (
          <KeyboardAvoidingView
            style={{ flex: 1 }}
            behavior={Platform.OS === "ios" ? "padding" : undefined}
          >
            <ScrollView contentContainerStyle={styles.content} keyboardShouldPersistTaps="handled" showsVerticalScrollIndicator={false}>
              <Text style={styles.pageTitle}>{editingId ? `Edit Case #${editingId}` : "Add New Case"}</Text>
              <Text style={styles.pageSubtitle}>Enter the case details below</Text>
              <View style={styles.formPanel}>
                <Field label="Run Date (YYYY-MM-DD)" value={form.date} onChangeText={value => updateField("date", value)} placeholder="YYYY-MM-DD" />
                <Field label="Station Number" value={form.station} onChangeText={value => updateField("station", value)} keyboardType="numeric" />
                <View style={styles.formTwoColumns}>
                  <View style={{ flex: 1 }}><Field label="Plate Number" value={form.plate} onChangeText={value => updateField("plate", value)} keyboardType="numeric" /></View>
                  <View style={{ flex: 1 }}><Field label="Plate Letters" value={form.letters} onChangeText={value => updateField("letters", value)} /></View>
                </View>
                <View style={styles.formTwoColumns}>
                  <View style={{ flex: 1 }}><Field label="Shortage Amount" value={form.shortage} onChangeText={value => updateField("shortage", value)} keyboardType="decimal-pad" /></View>
                  <View style={{ flex: 1 }}><Field label="Paid Amount" value={form.paid} onChangeText={value => updateField("paid", value)} keyboardType="decimal-pad" /></View>
                </View>
                <View style={styles.calculationPanel}>
                  <View>
                    <Text style={styles.calcCaption}>REMAINING AMOUNT</Text>
                    <Text style={styles.calcAmount}>{money(remaining)}</Text>
                  </View>
                  <View style={styles.calculationDivider} />
                  <View style={{ flex: 1 }}>
                    <Text style={styles.calcCaption}>PAYMENT STATUS</Text>
                    <Text style={[styles.calcStatus, { color: status === "Paid" ? COLORS.greenDark : status === "Unpaid" ? COLORS.red : COLORS.orange }]}>{status}</Text>
                  </View>
                </View>
                <Field label="Report Number" value={form.report} onChangeText={value => updateField("report", value)} />
                <TouchableOpacity
                  style={styles.additionalDetailsToggle}
                  onPress={() => setAdditionalDetailsExpanded(value => !value)}
                  activeOpacity={0.82}
                  accessibilityRole="button"
                  accessibilityState={{ expanded: additionalDetailsExpanded }}
                >
                  <Text style={styles.sectionLabel}>ADDITIONAL DETAILS (OPTIONAL)</Text>
                  <Text style={styles.additionalDetailsArrow}>{additionalDetailsExpanded ? "−" : "+"}</Text>
                </TouchableOpacity>
                {additionalDetailsExpanded ? (
                  <View style={styles.additionalDetailsPanel}>
                    <Field label="Supervisor" value={form.supervisor} onChangeText={value => updateField("supervisor", value)} />
                    <Field label="EM ID" value={form.emId} onChangeText={value => updateField("emId", value)} />
                    <Field label="Notes" value={form.notes} onChangeText={value => updateField("notes", value)} multiline />
                  </View>
                ) : null}
                <TouchableOpacity style={styles.saveButton} onPress={saveCase}>
                  <Text style={styles.saveButtonText}>{editingId ? "UPDATE CASE" : "SAVE CASE"}</Text>
                </TouchableOpacity>
                {editingId ? (
                  <TouchableOpacity style={styles.deleteButton} onPress={deleteCase}>
                    <Text style={styles.deleteButtonText}>DELETE CASE</Text>
                  </TouchableOpacity>
                ) : null}
                <TouchableOpacity style={styles.cancelButton} onPress={() => { setEditingId(null); setForm({ ...emptyForm }); setAdditionalDetailsExpanded(false); setTab("Cases"); }}>
                  <Text style={styles.cancelButtonText}>CANCEL</Text>
                </TouchableOpacity>
              </View>
            </ScrollView>
          </KeyboardAvoidingView>
        )}

        {tab === "Cases" && (
          <ScrollView contentContainerStyle={styles.content} keyboardShouldPersistTaps="handled" showsVerticalScrollIndicator={false}>
            <Text style={styles.pageTitle}>Car Run Cases</Text>
            <Text style={styles.pageSubtitle}>{cases.length} saved case records</Text>
            <TextInput
              style={styles.searchInput}
              value={search}
              onChangeText={setSearch}
              placeholder="Search plate, station, report or case number"
              placeholderTextColor="#9AA9AD"
            />
            {filteredCases.length === 0 ? (
              <View style={styles.emptyPanel}>
                <Text style={styles.emptyIcon}>▤</Text>
                <Text style={styles.emptyTitle}>No cases found</Text>
                <Text style={styles.emptyText}>Add a new case or try a different search.</Text>
              </View>
            ) : filteredCases.map(item => {
              const statusColor = item.status === "Paid" ? COLORS.greenDark : item.status === "Unpaid" ? COLORS.red : COLORS.orange;
              return (
                <TouchableOpacity key={item.id} style={styles.caseCard} onPress={() => editCase(item)} activeOpacity={0.88}>
                  <View style={styles.caseCardTop}>
                    <View>
                      <Text style={styles.caseNumber}>CASE #{item.id}</Text>
                      <Text style={styles.caseDate}>{displayDate(item.date)}</Text>
                    </View>
                    <Text style={[styles.statusChip, { color: statusColor, backgroundColor: statusColor + "18" }]}>{item.status}</Text>
                  </View>
                  <View style={styles.caseInfoGrid}>
                    <View style={styles.caseInfoBlock}><Text style={styles.caseInfoLabel}>STATION</Text><Text style={styles.caseInfoValue}>{item.station}</Text></View>
                    <View style={styles.caseInfoBlock}><Text style={styles.caseInfoLabel}>PLATE NUMBER</Text><Text style={styles.caseInfoValue}>{item.plate} {item.letters}</Text></View>
                  </View>
                  <View style={styles.caseAmountRow}>
                    <View><Text style={styles.caseInfoLabel}>SHORTAGE</Text><Text style={styles.caseAmountValue}>{money(item.shortage)}</Text></View>
                    <View><Text style={styles.caseInfoLabel}>PAID</Text><Text style={[styles.caseAmountValue, { color: COLORS.greenDark }]}>{money(item.paid)}</Text></View>
                    <View><Text style={styles.caseInfoLabel}>REMAINING</Text><Text style={[styles.caseAmountValue, { color: COLORS.red }]}>{money(item.remaining)}</Text></View>
                  </View>
                  {item.report ? <Text style={styles.caseReport}>Report No: {item.report}</Text> : null}
                  <Text style={styles.editHint}>Tap to view, edit or delete ›</Text>
                </TouchableOpacity>
              );
            })}
          </ScrollView>
        )}
      </View>

      <View style={styles.bottomNav}>
        <TouchableOpacity style={styles.navItem} onPress={() => goToTab("Dashboard")}>
          <Text style={[styles.navIcon, tab === "Dashboard" && styles.navActive]}>⌂</Text>
          <Text style={[styles.navLabel, tab === "Dashboard" && styles.navActive]}>Dashboard</Text>
          {tab === "Dashboard" ? <View style={styles.navUnderline} /> : null}
        </TouchableOpacity>
        <TouchableOpacity style={styles.navItem} onPress={() => goToTab("Cases")}>
          <Text style={[styles.navIcon, tab === "Cases" && styles.navActive]}>▤</Text>
          <Text style={[styles.navLabel, tab === "Cases" && styles.navActive]}>Cases</Text>
          {tab === "Cases" ? <View style={styles.navUnderline} /> : null}
        </TouchableOpacity>
        <TouchableOpacity style={styles.navItem} onPress={() => goToTab("Add Case")}>
          <Text style={[styles.navIcon, tab === "Add Case" && styles.navActive]}>⊕</Text>
          <Text style={[styles.navLabel, tab === "Add Case" && styles.navActive]}>Add Case</Text>
          {tab === "Add Case" ? <View style={styles.navUnderline} /> : null}
        </TouchableOpacity>
      </View>
    </SafeAreaView>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    backgroundColor: COLORS.background,
    paddingTop: Platform.OS === "android" ? StatusBar.currentHeight || 0 : 0
  },
  hero: {
    minHeight: 132,
    paddingHorizontal: 17,
    paddingVertical: 20,
    flexDirection: "row",
    alignItems: "center",
    overflow: "hidden",
    backgroundColor: COLORS.deep
  },
  heroImage: { opacity: 1 },
  heroOverlay: {
    ...StyleSheet.absoluteFillObject,
    backgroundColor: "rgba(4, 48, 54, 0.78)"
  },
  brandMark: {
    width: 68,
    height: 68,
    borderRadius: 34,
    backgroundColor: "#FFFFFF",
    alignItems: "center",
    justifyContent: "center",
    borderWidth: 3,
    borderColor: "rgba(255,255,255,0.65)"
  },
  brandArabic: { color: COLORS.deep, fontSize: 17, fontWeight: "900", marginBottom: -1 },
  brandDivider: { width: 36, height: 1, backgroundColor: "#C8D9D4", marginVertical: 2 },
  brandEnglish: { color: COLORS.deep, fontSize: 11, fontWeight: "900", letterSpacing: 1.2 },
  heroTextWrap: { flex: 1, marginLeft: 14, borderLeftWidth: 1.5, borderLeftColor: "rgba(255,255,255,0.7)", paddingLeft: 13 },
  heroTitle: { color: "#FFFFFF", fontSize: 18, fontWeight: "900", letterSpacing: 0.25 },
  heroSubtitle: { color: "#E3F0EF", fontSize: 10, fontWeight: "700", marginTop: 5, letterSpacing: 0.45 },
  heroBrandLine: { color: "#BDE6D1", fontSize: 8, fontWeight: "800", marginTop: 7, letterSpacing: 1.25 },
  actionsWrap: { backgroundColor: "#FFFFFF", paddingHorizontal: 13, paddingTop: 11, paddingBottom: 8, borderBottomWidth: 1, borderBottomColor: COLORS.line },
  actionButton: { minHeight: 49, borderRadius: 11, flexDirection: "row", alignItems: "center", paddingHorizontal: 17, marginBottom: 8, elevation: 2 },
  importButton: { backgroundColor: COLORS.teal },
  exportButton: { backgroundColor: COLORS.greenDark },
  actionIcon: { color: "#FFFFFF", fontSize: 26, fontWeight: "700", width: 34, textAlign: "center" },
  actionDivider: { height: 27, width: 1, backgroundColor: "rgba(255,255,255,0.5)", marginHorizontal: 14 },
  actionLabel: { color: "#FFFFFF", fontSize: 13, fontWeight: "900", flex: 1, letterSpacing: 0.25 },
  actionArrow: { color: "#FFFFFF", fontSize: 28, fontWeight: "400", marginLeft: 8, marginTop: -2 },
  templateHint: { color: COLORS.muted, fontSize: 9, textAlign: "center", marginBottom: 1 },
  monthExportWrap: { paddingTop: 2, paddingBottom: 2 },
  monthExportHint: { color: COLORS.muted, fontSize: 11, fontWeight: "700", marginTop: 3, marginBottom: 8 },
  monthExportTitle: { color: COLORS.deep2, fontSize: 9, fontWeight: "900", letterSpacing: 0.7, marginBottom: 6 },
  monthPickerRow: { alignItems: "center", paddingBottom: 7, gap: 6 },
  monthChip: { paddingHorizontal: 12, paddingVertical: 7, borderRadius: 18, backgroundColor: "#EDF3F2", borderWidth: 1, borderColor: COLORS.line },
  monthChipActive: { backgroundColor: COLORS.deep2, borderColor: COLORS.deep2 },
  monthChipText: { color: COLORS.deep2, fontSize: 10, fontWeight: "800" },
  monthChipTextActive: { color: "#FFFFFF" },
  monthExportButton: { backgroundColor: COLORS.blue, marginBottom: 6 },
  screenArea: { flex: 1 },
  content: { padding: 15, paddingBottom: 22 },
  dashboardTitleRow: { flexDirection: "row", justifyContent: "space-between", alignItems: "center", marginBottom: 13 },
  pageTitle: { color: COLORS.deep, fontSize: 23, fontWeight: "900", letterSpacing: -0.3 },
  pageSubtitle: { color: COLORS.muted, fontSize: 11, marginTop: 3, fontWeight: "600" },
  yearPill: { backgroundColor: COLORS.tealLight, paddingHorizontal: 12, paddingVertical: 8, borderRadius: 20, borderWidth: 1, borderColor: "#CEE6E1" },
  yearPillText: { color: COLORS.deep2, fontSize: 11, fontWeight: "800" },
  statsGrid: { flexDirection: "row", flexWrap: "wrap", justifyContent: "space-between", marginBottom: 4 },
  statCard: { width: "48.4%", minHeight: 93, backgroundColor: COLORS.card, borderRadius: 15, padding: 12, marginBottom: 11, flexDirection: "row", alignItems: "center", overflow: "hidden", borderWidth: 1, borderColor: "#E8EEEE", elevation: 1 },
  statIcon: { height: 43, width: 43, borderRadius: 22, justifyContent: "center", alignItems: "center", marginRight: 9 },
  statSymbol: { fontSize: 22, fontWeight: "900" },
  statCopy: { flex: 1 },
  statLabel: { color: COLORS.muted, fontSize: 10, fontWeight: "800" },
  statValue: { fontSize: 18, fontWeight: "900", marginTop: 5 },
  statAccent: { position: "absolute", bottom: 0, left: 0, right: 0, height: 4 },
  panel: { backgroundColor: COLORS.card, borderRadius: 15, paddingHorizontal: 13, paddingTop: 12, paddingBottom: 7, marginTop: 9, marginBottom: 4, borderWidth: 1, borderColor: "#E7EEEE", elevation: 1 },
  sectionHeadingRow: { flexDirection: "row", alignItems: "center", marginBottom: 8, minHeight: 25 },
  sectionAccent: { width: 5, height: 21, borderRadius: 4, backgroundColor: COLORS.green, marginRight: 9 },
  sectionHeading: { color: COLORS.deep, fontSize: 14, fontWeight: "900", letterSpacing: 0.25, flex: 1 },
  sectionAction: { paddingHorizontal: 4, paddingVertical: 3 },
  sectionActionText: { color: COLORS.teal, fontSize: 11, fontWeight: "800" },
  statusLine: { minHeight: 46, flexDirection: "row", alignItems: "center", borderTopWidth: 1, borderTopColor: COLORS.line, paddingHorizontal: 3 },
  lastStatusLine: { borderBottomWidth: 0 },
  statusIcon: { height: 27, width: 27, borderRadius: 14, justifyContent: "center", alignItems: "center", marginRight: 11 },
  statusName: { color: COLORS.text, fontSize: 13, fontWeight: "700", flex: 1 },
  statusValue: { fontSize: 16, fontWeight: "900", paddingHorizontal: 5 },
  recentTable: { borderWidth: 1, borderColor: COLORS.line, borderRadius: 9, overflow: "hidden" },
  recentHeader: { flexDirection: "row", backgroundColor: "#EDF4F3", minHeight: 31, alignItems: "center", paddingHorizontal: 7 },
  recentHeaderText: { color: COLORS.deep2, fontSize: 9, fontWeight: "900" },
  recentRow: { minHeight: 42, flexDirection: "row", alignItems: "center", paddingHorizontal: 7, borderTopWidth: 1, borderTopColor: COLORS.line },
  recentCell: { color: COLORS.text, fontSize: 9, fontWeight: "700" },
  statusChip: { borderRadius: 16, paddingHorizontal: 7, paddingVertical: 4, fontSize: 8, fontWeight: "900", overflow: "hidden", textAlign: "center" },
  emptyRecent: { paddingVertical: 20, color: COLORS.muted, textAlign: "center", fontSize: 12 },
  addNewButton: { minHeight: 55, backgroundColor: COLORS.teal, borderRadius: 12, marginTop: 16, marginBottom: 5, flexDirection: "row", alignItems: "center", justifyContent: "center", elevation: 2 },
  addNewSymbol: { color: "#FFFFFF", fontSize: 25, fontWeight: "700", marginRight: 9 },
  addNewText: { color: "#FFFFFF", fontSize: 13, fontWeight: "900", letterSpacing: 0.35 },
  bottomNav: { minHeight: 59, flexDirection: "row", backgroundColor: "#FFFFFF", borderTopWidth: 1, borderTopColor: COLORS.line, paddingTop: 5, paddingBottom: Platform.OS === "android" ? 4 : 8 },
  navItem: { flex: 1, alignItems: "center", justifyContent: "center", position: "relative" },
  navIcon: { color: "#64777D", fontSize: 22, fontWeight: "800", lineHeight: 25 },
  navLabel: { color: "#64777D", fontSize: 9, fontWeight: "700", marginTop: 1 },
  navActive: { color: COLORS.teal },
  navUnderline: { height: 3, backgroundColor: COLORS.teal, borderTopLeftRadius: 3, borderTopRightRadius: 3, position: "absolute", bottom: -4, left: 13, right: 13 },
  additionalDetailsToggle: {
    minHeight: 48,
    marginTop: 5,
    marginBottom: 8,
    paddingHorizontal: 12,
    borderRadius: 12,
    borderWidth: 1,
    borderColor: COLORS.line,
    backgroundColor: "#F7FBFA",
    flexDirection: "row",
    alignItems: "center",
    justifyContent: "space-between"
  },
  additionalDetailsArrow: { color: COLORS.teal, fontSize: 24, fontWeight: "700", paddingHorizontal: 5 },
  additionalDetailsPanel: { paddingTop: 4, paddingBottom: 8 },
  sectionLabel: { color: COLORS.teal, fontSize: 11, fontWeight: "900", marginTop: 14, marginBottom: 4, letterSpacing: 0.7 },
  formPanel: { backgroundColor: COLORS.card, borderRadius: 15, padding: 14, marginTop: 14, borderWidth: 1, borderColor: COLORS.line },
  field: { marginBottom: 13 },
  label: { color: COLORS.deep2, fontSize: 11, fontWeight: "800", marginBottom: 6 },
  input: { minHeight: 46, backgroundColor: "#FBFDFD", borderWidth: 1, borderColor: "#DCE7E6", borderRadius: 9, paddingHorizontal: 12, paddingVertical: 10, color: COLORS.text, fontSize: 13 },
  multilineInput: { minHeight: 88, paddingTop: 12 },
  formTwoColumns: { flexDirection: "row", gap: 10 },
  calculationPanel: { backgroundColor: COLORS.tealLight, borderRadius: 10, padding: 13, flexDirection: "row", alignItems: "center", marginBottom: 14, borderWidth: 1, borderColor: "#D1E9E3" },
  calcCaption: { color: COLORS.muted, fontSize: 8, fontWeight: "900", letterSpacing: 0.5 },
  calcAmount: { color: COLORS.red, fontSize: 17, fontWeight: "900", marginTop: 4 },
  calcStatus: { fontSize: 13, fontWeight: "900", marginTop: 5 },
  calculationDivider: { width: 1, height: 35, backgroundColor: "#C3DCD6", marginHorizontal: 15 },
  saveButton: { backgroundColor: COLORS.teal, borderRadius: 10, minHeight: 49, alignItems: "center", justifyContent: "center", marginTop: 4 },
  saveButtonText: { color: "#FFFFFF", fontSize: 13, fontWeight: "900" },
  deleteButton: { backgroundColor: COLORS.red, borderRadius: 10, minHeight: 45, alignItems: "center", justifyContent: "center", marginTop: 10 },
  deleteButtonText: { color: "#FFFFFF", fontSize: 12, fontWeight: "900" },
  cancelButton: { padding: 14, alignItems: "center" },
  cancelButtonText: { color: COLORS.muted, fontSize: 11, fontWeight: "900" },
  searchInput: { backgroundColor: "#FFFFFF", borderWidth: 1, borderColor: COLORS.line, borderRadius: 10, paddingHorizontal: 13, paddingVertical: 13, color: COLORS.text, fontSize: 12, marginTop: 15, marginBottom: 5 },
  emptyPanel: { backgroundColor: "#FFFFFF", borderRadius: 14, padding: 28, alignItems: "center", marginTop: 15, borderWidth: 1, borderColor: COLORS.line },
  emptyIcon: { color: COLORS.teal, fontSize: 35, fontWeight: "900" },
  emptyTitle: { color: COLORS.deep, fontSize: 15, fontWeight: "900", marginTop: 8 },
  emptyText: { color: COLORS.muted, fontSize: 11, marginTop: 5, textAlign: "center" },
  caseCard: { backgroundColor: "#FFFFFF", borderRadius: 14, padding: 14, marginTop: 11, borderWidth: 1, borderColor: COLORS.line, elevation: 1 },
  caseCardTop: { flexDirection: "row", justifyContent: "space-between", alignItems: "center", paddingBottom: 10, borderBottomWidth: 1, borderBottomColor: COLORS.line },
  caseNumber: { color: COLORS.deep, fontSize: 13, fontWeight: "900" },
  caseDate: { color: COLORS.muted, fontSize: 10, marginTop: 3, fontWeight: "600" },
  caseInfoGrid: { flexDirection: "row", marginTop: 11 },
  caseInfoBlock: { flex: 1 },
  caseInfoLabel: { color: COLORS.muted, fontSize: 8, fontWeight: "900", letterSpacing: 0.5 },
  caseInfoValue: { color: COLORS.text, fontSize: 12, fontWeight: "800", marginTop: 4 },
  caseAmountRow: { flexDirection: "row", justifyContent: "space-between", borderTopWidth: 1, borderTopColor: COLORS.line, paddingTop: 10, marginTop: 11 },
  caseAmountValue: { color: COLORS.text, fontSize: 11, fontWeight: "900", marginTop: 4 },
  caseReport: { color: COLORS.muted, fontSize: 10, marginTop: 10 },
  editHint: { color: COLORS.teal, fontSize: 9, fontWeight: "800", marginTop: 11, textAlign: "right" }
});
