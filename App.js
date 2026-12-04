import React, { useState, useEffect } from "react";
import AsyncStorage from "@react-native-async-storage/async-storage";
import * as XLSX from "xlsx-js-style";
import * as FileSystem from "expo-file-system/legacy";
import * as DocumentPicker from "expo-document-picker";
import * as Sharing from "expo-sharing";

import {
  SafeAreaView, View, Text, TextInput, ScrollView, TouchableOpacity,
  StyleSheet, StatusBar, Alert, KeyboardAvoidingView, Platform
} from "react-native";

const STORAGE_KEY = "car_run_cases";
const BACKUP_KEY = "car_run_cases_backup";

const MONTH_NAMES = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"
];

/* ---------- helpers ---------- */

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
    if (parts) {
      return `${parts.y}-${String(parts.m).padStart(2, "0")}-${String(parts.d).padStart(2, "0")}`;
    }
  }

  const raw = String(value ?? "").trim();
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
    date: String(item?.date ?? ""),
    station: String(item?.station ?? ""),
    plate: String(item?.plate ?? ""),
    letters: String(item?.letters ?? "").toUpperCase(),
    shortage,
    paid,
    remaining: shortage - paid,
    status: getCaseStatus(shortage, paid),
    report: String(item?.report ?? ""),
    notes: String(item?.notes ?? "")
  };
};

const nextCaseId = (items) => items.reduce(
  (highest, item) => Math.max(highest, Number(item?.id) || 0), 0
) + 1;

const excelSerialFromIso = (isoDate) => {
  const [year, month, day] = isoDate.split("-").map(Number);
  return Date.UTC(year, month - 1, day) / 86400000 + 25569;
};

const money = (n) => Number(n).toFixed(2);

/* ---------- small components (kept OUTSIDE App so inputs keep focus) ---------- */

const Field = ({ label, value, onChangeText, keyboardType }) => (
  <View style={styles.field}>
    <Text style={styles.label}>{label}</Text>
    <TextInput
      style={styles.input}
      value={value}
      onChangeText={onChangeText}
      keyboardType={keyboardType || "default"}
      placeholder={"Enter " + label}
      placeholderTextColor="#8b98a8"
    />
  </View>
);

const Stat = ({ label, value, color, count }) => (
  <View style={styles.stat}>
    <Text style={styles.statLabel}>{label}</Text>
    <Text style={[styles.statValue, { color: color || "#172b4d" }]}>
      {count ? String(value) : money(value)}
    </Text>
  </View>
);

/* ---------- main app ---------- */

export default function App() {
  const [tab, setTab] = useState("Dashboard");
  const [cases, setCases] = useState([]);
  const [storageReady, setStorageReady] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [search, setSearch] = useState("");

  const today = formatLocalDate(new Date());
  const emptyForm = {
    date: today.startsWith("2027-") ? today : "2027-01-01",
    station: "",
    plate: "",
    letters: "",
    shortage: "",
    paid: "",
    report: "",
    notes: ""
  };
  const [form, setForm] = useState(emptyForm);

  /* load saved records once */
  useEffect(() => {
    const loadCases = async () => {
      let saved = null;
      try {
        saved = await AsyncStorage.getItem(STORAGE_KEY);
      } catch (error) {
        // Could not read storage at all: do NOT enable saving, so old data is never overwritten.
        Alert.alert("Storage Error", "Saved records could not be read. Please restart the app.");
        return;
      }

      try {
        if (saved) {
          const parsed = JSON.parse(saved);
          if (Array.isArray(parsed)) setCases(parsed.map(normalizeSavedCase));
        }
      } catch (error) {
        // Corrupt data: keep a backup copy before starting fresh.
        try { await AsyncStorage.setItem(BACKUP_KEY, saved); } catch (e) { /* ignore */ }
        Alert.alert("Storage Error", "Saved records were damaged. A backup copy was kept and a fresh list will be used.");
      }
      setStorageReady(true);
    };

    loadCases();
  }, []);

  /* save on every change (only after loading finished) */
  useEffect(() => {
    if (!storageReady) return;
    AsyncStorage.setItem(STORAGE_KEY, JSON.stringify(cases))
      .catch(() => Alert.alert("Storage Error", "Records could not be saved."));
  }, [cases, storageReady]);

  const shortage = numberValue(form.shortage);
  const paid = numberValue(form.paid);
  const remaining = shortage - paid;
  const status = getCaseStatus(shortage, paid);

  const totalShortage = cases.reduce((sum, item) => sum + numberValue(item.shortage), 0);
  const totalPaid = cases.reduce((sum, item) => sum + numberValue(item.paid), 0);
  const totalRemaining = totalShortage - totalPaid;

  const updateField = (key, value) => {
    setForm(prev => ({ ...prev, [key]: value }));
  };

  const goToTab = (t) => {
    if (t === "Add Case") {
      if (!editingId) setForm(emptyForm);
    } else if (editingId) {
      setEditingId(null);
      setForm(emptyForm);
    }
    setTab(t);
  };

  const saveCase = () => {
    if (!form.station.trim() || !form.plate.trim() || !form.shortage.trim()) {
      Alert.alert("Missing information", "Please enter Station, Plate Number and Shortage Amount.");
      return;
    }
    if (!String(form.date || "").startsWith("2027-") || !isValidIsoDate(form.date)) {
      Alert.alert("2027 records only", "Please enter a valid date between 1 January and 31 December 2027.");
      return;
    }
    if (shortage <= 0 || paid < 0 || paid > shortage) {
      Alert.alert("Invalid amount", "Paid amount must be between 0 and the shortage amount.");
      return;
    }

    const record = {
      id: editingId ?? nextCaseId(cases),
      date: form.date,
      station: form.station.trim(),
      plate: form.plate.trim(),
      letters: form.letters.trim().toUpperCase(),
      shortage,
      paid,
      remaining,
      status,
      report: form.report.trim(),
      notes: form.notes.trim()
    };

    if (editingId) {
      setCases(prev => prev.map(c => c.id === editingId ? record : c));
      Alert.alert("Updated", "Car Run case updated successfully.");
    } else {
      setCases(prev => [...prev, record]);
      Alert.alert("Saved", "New 2027 Car Run case added successfully.");
    }
    setForm(emptyForm);
    setEditingId(null);
    setTab("Cases");
  };

  const deleteCase = () => {
    if (!editingId) return;
    Alert.alert(
      "Delete case",
      `Delete Case #${editingId}? This cannot be undone.`,
      [
        { text: "Cancel", style: "cancel" },
        {
          text: "Delete",
          style: "destructive",
          onPress: () => {
            setCases(prev => prev.filter(c => c.id !== editingId));
            setEditingId(null);
            setForm(emptyForm);
            setTab("Cases");
          }
        }
      ]
    );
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
      notes: item.notes || ""
    });
    setEditingId(item.id);
    setTab("Add Case");
  };

  /* ---------- import ---------- */

  const importExcel = async () => {
    if (!storageReady) {
      Alert.alert("Please wait", "Records are still loading.");
      return;
    }
    try {
      const result = await DocumentPicker.getDocumentAsync({
        type: [
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "application/vnd.ms-excel",
          "text/csv"
        ],
        copyToCacheDirectory: true
      });
      if (result.canceled || !result.assets?.length) return;

      const file = result.assets[0];
      const base64 = await FileSystem.readAsStringAsync(file.uri, {
        encoding: FileSystem.EncodingType.Base64
      });
      const workbook = XLSX.read(base64, { type: "base64", cellDates: true });
      const imported = [];
      let outsideYear = 0;
      let invalidAmounts = 0;
      let invalidRows = 0;

      workbook.SheetNames.forEach(sheetName => {
        const worksheet = workbook.Sheets[sheetName];
        if (!worksheet) return;
        const rows = XLSX.utils.sheet_to_json(worksheet, {
          header: 1,
          defval: "",
          raw: true
        });
        if (!rows.length) return;

        let headerRow = rows.findIndex((row, index) => index < 25 && row.some(cell => {
          const header = normalizeHeader(cell);
          return header === "date" || header.includes("rundate") || header.includes("التاريخ");
        }));
        if (headerRow < 0) headerRow = rows.length > 1 ? 1 : 0;

        const headers = (rows[headerRow] || []).map(normalizeHeader);
        const findCol = (aliases, fallback) => {
          const exact = headers.findIndex(header => aliases.includes(header));
          if (exact >= 0) return exact;
          const partial = headers.findIndex(header => aliases.some(alias => alias.length > 3 && header.includes(alias)));
          return partial >= 0 ? partial : fallback;
        };
        const cols = {
          date: findCol(["rundate", "date", "التاريخ"], 1),
          station: findCol(["stationnumber", "station", "رقمالمحطة", "المحطة"], 2),
          plate: findCol(["platenumber", "plate", "رقماللوحة", "رقمالمركبة"], 3),
          letters: findCol(["plateletters", "letters", "حروفاللوحة"], 4),
          shortage: findCol(["shortageamount", "shortage", "قيمةالعجز"], 5),
          paid: findCol(["paidamount", "paid", "المبلغالمسدد"], 6),
          report: findCol(["reportnumber", "report", "رقمالبلاغ"], 9),
          notes: findCol(["notes", "ملاحظات"], 10)
        };

        rows.slice(headerRow + 1).forEach(row => {
          const date = parseExcelDate(row[cols.date]);
          const station = String(row[cols.station] ?? "").trim();
          const plate = String(row[cols.plate] ?? "").trim();
          const shortageAmount = numberValue(row[cols.shortage]);

          if (!date || !station || !plate || shortageAmount <= 0) {
            if (row.some(cell => String(cell ?? "").trim() !== "")) invalidRows += 1;
            return;
          }
          if (!date.startsWith("2027-")) {
            outsideYear += 1;
            return;
          }

          const paidAmount = numberValue(row[cols.paid]);
          if (paidAmount < 0 || paidAmount > shortageAmount) {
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
            remaining: shortageAmount - paidAmount,
            status: getCaseStatus(shortageAmount, paidAmount),
            report: String(row[cols.report] ?? "").trim(),
            notes: String(row[cols.notes] ?? "").trim()
          });
        });
      });

      const recordKey = item => [
        item.date, item.station, item.plate, item.letters,
        numberValue(item.shortage), item.report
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

      if (!additions.length) {
        Alert.alert(
          "Import finished",
          `No new 2027 records found. Duplicates: ${duplicates}. Outside 2027: ${outsideYear}. Invalid amounts: ${invalidAmounts}. Invalid/blank rows: ${invalidRows}.`
        );
        return;
      }

      const firstId = nextCaseId(cases);
      const savedRecords = additions.map((record, index) => ({
        ...record,
        id: firstId + index
      }));
      setCases(previous => [...previous, ...savedRecords]);
      Alert.alert(
        "Import complete",
        `${savedRecords.length} new records added. Duplicates skipped: ${duplicates}. Outside 2027 skipped: ${outsideYear}. Invalid amounts: ${invalidAmounts}. Invalid/blank rows: ${invalidRows}. Records export to their matching month sheet.`
      );
    } catch (error) {
      Alert.alert("Import Error", String(error?.message || error));
    }
  };

  /* ---------- export ---------- */

  const exportExcel = async () => {
    try {
      const workbook = XLSX.utils.book_new();
      const records2027 = cases
        .filter(item => String(item.date || "").startsWith("2027-") && isValidIsoDate(item.date))
        .map(normalizeSavedCase)
        .sort((a, b) => a.date.localeCompare(b.date));

      const navy = "102B46";
      const blue = "1675BD";
      const paleBlue = "EAF2F8";
      const borderColor = "D7E0EA";
      const border = {
        top: { style: "thin", color: { rgb: borderColor } },
        bottom: { style: "thin", color: { rgb: borderColor } },
        left: { style: "thin", color: { rgb: borderColor } },
        right: { style: "thin", color: { rgb: borderColor } }
      };

      MONTH_NAMES.forEach((month, monthIndex) => {
        const monthRecords = records2027.filter(item => Number(item.date.slice(5, 7)) === monthIndex + 1);
        const rows = [
          [`CAR RUN REPORT - 2027 - ${month}`],
          [],
          ["Case #", "Run Date", "Station", "Plate Number", "Plate Letters", "Shortage", "Paid", "Remaining", "Payment Status", "Report Number", "Notes"]
        ];

        monthRecords.forEach((record, index) => {
          rows.push([
            index + 1,
            excelSerialFromIso(record.date),
            record.station,
            record.plate,
            record.letters,
            numberValue(record.shortage),
            numberValue(record.paid),
            numberValue(record.shortage) - numberValue(record.paid),
            getCaseStatus(numberValue(record.shortage), numberValue(record.paid)),
            record.report || "",
            record.notes || ""
          ]);
        });

        const worksheet = XLSX.utils.aoa_to_sheet(rows);
        const lastDataRow = 3 + monthRecords.length;
        const formulaLastRow = Math.max(4, lastDataRow);
        worksheet["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 10 } }];
        worksheet["!cols"] = [
          { wch: 9 }, { wch: 13 }, { wch: 13 }, { wch: 16 }, { wch: 15 },
          { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 19 }, { wch: 18 }, { wch: 30 },
          { wch: 3 }, { wch: 20 }, { wch: 16 }
        ];
        worksheet["!rows"] = [{ hpt: 30 }, { hpt: 24 }, { hpt: 24 }];
        worksheet["!autofilter"] = { ref: `A3:K${formulaLastRow}` };
        worksheet["!freeze"] = {
          xSplit: 0,
          ySplit: 3,
          topLeftCell: "A4",
          activePane: "bottomLeft",
          state: "frozen"
        };

        const titleStyle = {
          font: { name: "Arial", sz: 16, bold: true, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: navy } },
          alignment: { horizontal: "center", vertical: "center" },
          border
        };
        const headerStyle = {
          font: { name: "Arial", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: blue } },
          alignment: { horizontal: "center", vertical: "center", wrapText: true },
          border
        };
        const dataStyle = {
          font: { name: "Arial", sz: 10, color: { rgb: "26384B" } },
          alignment: { vertical: "center" },
          border
        };
        const moneyStyle = { ...dataStyle, alignment: { horizontal: "right", vertical: "center" }, numFmt: "#,##0.00" };

        for (let column = 0; column <= 10; column += 1) {
          const titleCell = XLSX.utils.encode_cell({ r: 0, c: column });
          worksheet[titleCell] = { ...(worksheet[titleCell] || {}), s: titleStyle };
          const headerCell = XLSX.utils.encode_cell({ r: 2, c: column });
          worksheet[headerCell] = { ...(worksheet[headerCell] || {}), s: headerStyle };
        }

        for (let rowNumber = 4; rowNumber <= lastDataRow; rowNumber += 1) {
          const record = monthRecords[rowNumber - 4];
          for (let column = 0; column <= 10; column += 1) {
            const address = XLSX.utils.encode_cell({ r: rowNumber - 1, c: column });
            const cell = worksheet[address] || {};
            cell.s = column >= 5 && column <= 7 ? moneyStyle : dataStyle;
            if (column === 1) {
              cell.t = "n";
              cell.z = "dd/mm/yyyy";
            }
            worksheet[address] = cell;
          }

          const rowRemaining = numberValue(record.shortage) - numberValue(record.paid);
          worksheet[`H${rowNumber}`] = {
            ...(worksheet[`H${rowNumber}`] || {}),
            t: "n",
            v: rowRemaining,
            f: `F${rowNumber}-G${rowNumber}`,
            z: "#,##0.00",
            s: moneyStyle
          };
          const paymentStatus = getCaseStatus(numberValue(record.shortage), numberValue(record.paid));
          const statusColor = paymentStatus === "Paid" ? "16834A" : paymentStatus === "Unpaid" ? "C0392B" : "D97706";
          worksheet[`I${rowNumber}`] = {
            ...(worksheet[`I${rowNumber}`] || {}),
            t: "str",
            v: paymentStatus,
            f: `IF(H${rowNumber}<=0,"Paid",IF(G${rowNumber}<=0,"Unpaid",
