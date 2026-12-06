// Run with: npm test   (Node 18+). Uses only in-memory fake storage; real user data is never touched.
import { createRequire } from "module";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const require = createRequire(path.join(root, "package.json"));
const XLSX = require("xlsx-js-style");
const JSZip = require("jszip");
const src = fs.readFileSync(path.join(root, "App.js"), "utf8");
const code = src.slice(src.indexOf("const STORAGE_KEY"), src.indexOf("/* ------------------------ reusable UI components"));
const api = new Function("XLSX", "JSZip", `${code}
return { STORAGE_KEY, BACKUP_KEY, DAMAGED_KEY, BACKUP_KEEP_KEY, persistRecords, loadStoredRecords, preserveRecoveryCopies, describeBackup, parseStoredRecords, normalizeSavedCase, createFreshMonthlyWorkbook, addFreezePane };`)(XLSX, JSZip);
const { STORAGE_KEY: MAIN, BACKUP_KEY: BK, DAMAGED_KEY: DMG, BACKUP_KEEP_KEY: KEEP, persistRecords, loadStoredRecords, preserveRecoveryCopies, describeBackup, parseStoredRecords, normalizeSavedCase, createFreshMonthlyWorkbook, addFreezePane } = api;

let failed = 0;
const check = (name, ok, extra = "") => { if (!ok) failed += 1; console.log(`${ok ? "PASS" : "FAIL"} ${name}${ok ? "" : " " + extra}`); };

const fake = (initial = {}) => {
  const s = { data: { ...initial }, failSet: new Set(), failGet: new Set(), failRemove: false, writes: [] };
  s.getItem = async k => { if (s.failGet.has(k)) throw new Error("read fail"); return k in s.data ? s.data[k] : null; };
  s.setItem = async (k, v) => { if (s.failSet.has(k)) throw new Error("write fail"); s.writes.push(k); s.data[k] = v; };
  s.removeItem = async k => { if (s.failRemove) throw new Error("remove fail"); delete s.data[k]; };
  return s;
};
const rec = (id, extra = {}) => ({ id, date: "2027-03-0" + id, station: "S" + id, plate: String(id), letters: "AB", shortage: 100, paid: 10, ...extra });
const ids = raw => parseStoredRecords(raw).map(r => r.id).join(",");

// ---------- load ----------
{
  let st = fake(); let r = await loadStoredRecords(st);
  check("load: first run is empty and writes nothing", r.status === "empty" && st.writes.length === 0);
  st = fake({ [MAIN]: JSON.stringify([{ id: 1, date: "2027-01-02", station: "A", plate: "1", shortage: 5, paid: 0 }]) });
  r = await loadStoredRecords(st);
  check("load: legacy array migrates", r.status === "ok" && r.records.length === 1);
  await persistRecords(st, r.records);
  check("load: after migration main is a versioned envelope with savedAt", /"schemaVersion":3/.test(st.data[MAIN]) && /"savedAt"/.test(st.data[MAIN]));
  st = fake({ [MAIN]: "ok" }); st.failGet.add(MAIN);
  r = await loadStoredRecords(st);
  check("load: read failure blocks and writes nothing", r.status === "read-error" && st.writes.length === 0);
  for (const [name, bad] of [["corrupt JSON", "{bad"], ["null", "null"], ["records not array", '{"records":"x"}']]) {
    st = fake({ [MAIN]: bad, [BK]: "GOOD" }); r = await loadStoredRecords(st);
    check(`load: ${name} is blocked, main untouched, backup untouched`, r.status === "damaged" && st.data[MAIN] === bad && st.data[BK] === "GOOD" && st.data[DMG] === bad && !st.writes.includes(MAIN));
  }
  const good = (await (async () => { const t = fake(); await persistRecords(t, [rec(1), rec(2)]); return t.data[MAIN]; })());
  st = fake({ [BK]: good }); r = await loadStoredRecords(st);
  check("load: main missing but backup has records is blocked (backup not erased)", r.status === "damaged" && r.reason === "missing" && st.data[BK] === good && st.writes.length === 0);
}

// ---------- save / update / delete keep backup fresh ----------
{
  const st = fake(); let list = [];
  list = [rec(1)]; let r = await persistRecords(st, list);
  check("save: main and backup written", r.saved && r.backup && ids(st.data[MAIN]) === "1" && st.data[BK] === st.data[MAIN]);
  list = [...list, rec(2)]; await persistRecords(st, list);
  check("add second: backup has both", ids(st.data[BK]) === "1,2" && st.data[BK] === st.data[MAIN]);
  list = list.map(x => x.id === 2 ? { ...x, paid: 100, station: "Edited" } : x); await persistRecords(st, list);
  check("update: backup holds updated values", parseStoredRecords(st.data[BK]).find(x => x.id === 2).paid === 100 && st.data[BK] === st.data[MAIN]);
  list = list.filter(x => x.id !== 1); await persistRecords(st, list);
  check("delete: backup no longer has deleted record", ids(st.data[BK]) === "2" && st.data[BK] === st.data[MAIN]);
  list = []; await persistRecords(st, list);
  check("delete last record: empty list saved and mirrored", ids(st.data[MAIN]) === "" && st.data[BK] === st.data[MAIN]);
}

// ---------- restart ----------
{
  const st = fake(); await persistRecords(st, [rec(1), rec(2), rec(3)]);
  const r = await loadStoredRecords(st);
  check("restart: all records come back and equal what was saved", r.status === "ok" && r.records.map(x => x.id).join() === "1,2,3");
  st.data[BK] = JSON.stringify({ records: [rec(1)] }); // backup left one save behind (crash between the two writes)
  const r2 = await loadStoredRecords(st);
  check("restart: stale backup is healed from main", r2.status === "ok" && st.data[BK] === st.data[MAIN]);
}

// ---------- failures ----------
{
  let st = fake(); await persistRecords(st, [rec(1)]);
  const before = { main: st.data[MAIN], bk: st.data[BK] };
  st.failSet.add(MAIN);
  let r = await persistRecords(st, [rec(1), rec(2)]);
  check("main write failure: reported, main and backup unchanged", !r.saved && st.data[MAIN] === before.main && st.data[BK] === before.bk);

  st = fake(); await persistRecords(st, [rec(1)]);
  st.failSet.add(BK);
  r = await persistRecords(st, [rec(1), rec(2)]);
  check("backup write failure: records saved, stale backup removed", r.saved && !r.backup && ids(st.data[MAIN]) === "1,2" && !(BK in st.data));
  st.failSet.delete(BK);
  r = await persistRecords(st, [rec(1), rec(2), rec(3)]);
  check("backup recovers on the next save", r.saved && r.backup && st.data[BK] === st.data[MAIN]);

  st = fake(); await persistRecords(st, [rec(1)]);
  const oldBackup = st.data[BK];
  await new Promise(res => setTimeout(res, 5));
  st.failSet.add(BK); st.failRemove = true;
  r = await persistRecords(st, [rec(1), rec(2)]);
  const info = describeBackup(st.data[BK], st.data[MAIN]);
  check("backup write AND remove failure: stale backup is detected as older than main", !r.backup && st.data[BK] === oldBackup && info.olderThanCurrent === true && info.count === 1);
}

// ---------- restore / start empty ----------
{
  const st = fake(); await persistRecords(st, [rec(1), rec(2)]);
  const goodBackup = st.data[BK];
  st.data[MAIN] = '{"records":[{"id":1'; // truncated write
  const r = await loadStoredRecords(st);
  check("restore: damaged main detected", r.status === "damaged");
  const info = describeBackup(st.data[BK], st.data[MAIN]);
  check("restore: dialog info shows record count", info.count === 2 && !!info.savedAt);
  await preserveRecoveryCopies(st);
  check("restore: damaged copy and backup copy preserved", st.data[DMG] === '{"records":[{"id":1' && st.data[KEEP] === goodBackup);
  await persistRecords(st, parseStoredRecords(goodBackup));
  const again = await loadStoredRecords(st);
  check("restore: records back after restart", again.status === "ok" && again.records.length === 2);
}
{
  const st = fake(); await persistRecords(st, [rec(1), rec(2)]);
  const goodBackup = st.data[BK]; st.data[MAIN] = "garbage";
  await preserveRecoveryCopies(st);
  await persistRecords(st, []); // user chose Start Empty
  check("start empty: earlier good backup still recoverable from the recovery copy", ids(st.data[KEEP]) === "1,2" && st.data[KEEP] === goodBackup && st.data[DMG] === "garbage");
  const bad = fake({ [MAIN]: "garbage" }); bad.failSet.add(DMG);
  let threw = false; try { await preserveRecoveryCopies(bad); } catch { threw = true; }
  check("start empty/restore abort when the damaged copy cannot be saved", threw && bad.data[MAIN] === "garbage");
}

// ---------- Excel export ----------
{
  const recs = [
    { id: 1, date: "2027-03-05", station: "A1", plate: "0123", letters: "ABC", shortage: "100.50", paid: "40" },
    { id: 2, date: "2027-03-06", station: "B2", plate: "999", letters: "XYZ", shortage: "200", paid: "250" },
    { id: 3, date: "2027-02-30", station: "bad", plate: "1", letters: "Q", shortage: "5", paid: "0" },
    { id: 5, date: "2027-03-09", station: "D", plate: "7", letters: "L", shortage: "abc", paid: "-5" }
  ];
  const wb = createFreshMonthlyWorkbook(2, recs);
  let b64 = XLSX.write(wb, { bookType: "xlsx", type: "base64", cellStyles: true, compression: true });
  b64 = await addFreezePane(b64, 3, 0);
  const z = await JSZip.loadAsync(b64, { base64: true });
  const xml = await z.file("xl/worksheets/sheet1.xml").async("string");
  const ws = XLSX.read(b64, { type: "base64" }).Sheets.March;
  check("excel: freeze pane A4", /<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"\/>/.test(xml));
  check("excel: partial payment", ws.H4.v === 60.5 && ws.I4.v === "Partially Paid");
  check("excel: overpayment -> Remaining 0, Paid", ws.H5.v === 0 && ws.I5.v === "Paid");
  check("excel: negative paid clamped", ws.G6.v === 0 && ws.H6.v === 0 && ws.I6.v === "Unpaid");
  check("excel: invalid date excluded, spare rows blank", (!ws.A7 || ws.A7.v === "" || ws.A7.v === undefined) && ws.H7.v === "" && ws.I7.v === "");
  check("excel: summary totals and formulas", ws.P3.v === 300.5 && ws.P4.v === 290 && ws.P5.v === 60.5 && /SUM\(F4:F10003\)/.test(ws.P3.f) && /MAX\(0/.test(ws.H4.f));
  check("excel: plate keeps leading zero", ws.D4.v === "0123");
  const styles = await z.file("xl/styles.xml").async("string");
  check("excel: center alignment present", (styles.match(/horizontal="center"/g) || []).length >= 3);
}

console.log(failed ? `\n${failed} TEST(S) FAILED` : "\nALL TESTS PASSED");
process.exit(failed ? 1 : 0);