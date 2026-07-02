import React, { useState, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  Camera,
  Upload,
  Check,
  X,
  Trash2,
  FileSpreadsheet,
  Loader2,
  PenLine,
  AlertTriangle,
  Receipt,
  FileUp,
  Settings2,
} from "lucide-react";

const FIELDS = [
  { key: "store_name", label: "Business Name", type: "text" },
  { key: "address", label: "Address", type: "text" },
  { key: "tin", label: "TIN", type: "text" },
  { key: "date", label: "Date", type: "text" },
  { key: "or_number", label: "OR / SI No.", type: "text" },
  { key: "vatable_sales", label: "VATable Sales", type: "number" },
  { key: "vat_amount", label: "VAT (12%)", type: "number" },
  { key: "vat_exempt_sales", label: "VAT-Exempt Sales", type: "number" },
  { key: "zero_rated_sales", label: "Zero-Rated Sales", type: "number" },
  { key: "total_amount", label: "Total Amount", type: "number" },
];

const BLANK_RECORD = FIELDS.reduce((acc, f) => {
  acc[f.key] = f.type === "number" ? 0 : "";
  return acc;
}, { targetSheet: "" });

function peso(n) {
  const v = Number(n) || 0;
  return "\u20B1" + v.toLocaleString("en-PH", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(new Error("Could not read file"));
    r.readAsDataURL(file);
  });
}

// Best-guess keywords for matching an imported spreadsheet's column headers
// to our internal fields. Order matters — first match wins.
const GUESS_KEYWORDS = {
  store_name: ["business name", "payee", "vendor", "merchant", "store", "supplier", "name"],
  address: ["address"],
  tin: ["tin"],
  date: ["date"],
  or_number: ["or/si", "or no", "or number", "invoice no", "si no", "receipt no", "or#"],
  vatable_sales: ["vatable"],
  vat_amount: ["vat amount", "vat (12", "vat12", "output vat"],
  vat_exempt_sales: ["exempt"],
  zero_rated_sales: ["zero"],
  total_amount: ["total"],
};

function guessColumnMap(headers) {
  const lower = headers.map((h) => String(h).toLowerCase());
  const map = {};
  FIELDS.forEach((f) => {
    const keywords = GUESS_KEYWORDS[f.key] || [];
    let found = "";
    for (const kw of keywords) {
      const idx = lower.findIndex((h) => h.includes(kw));
      if (idx !== -1) {
        found = headers[idx];
        break;
      }
    }
    map[f.key] = found;
  });
  return map;
}

const DEFAULT_SHEET_NAME = "VAT Ledger";

function monthYearLabel(dateStr) {
  if (!dateStr) return "";
  const d = new Date(dateStr);
  if (isNaN(d.getTime())) return "";
  return d.toLocaleString("en-US", { month: "long", year: "numeric" });
}

// Finds an existing tab name that matches a receipt's month, e.g. matches
// "January 2026", "Jan-26", "01/2026" against a date of 2026-01-15.
function guessSheetForDate(dateStr, sheetNames) {
  if (!dateStr || !sheetNames || !sheetNames.length) return "";
  const d = new Date(dateStr);
  if (isNaN(d.getTime())) return "";
  const monthLong = d.toLocaleString("en-US", { month: "long" }).toLowerCase();
  const monthShort = d.toLocaleString("en-US", { month: "short" }).toLowerCase();
  const year = String(d.getFullYear());
  const yearShort = year.slice(2);
  let match = sheetNames.find((s) => {
    const low = String(s).toLowerCase();
    return (low.includes(monthLong) || low.includes(monthShort)) && (low.includes(year) || low.includes(yearShort));
  });
  if (!match) {
    match = sheetNames.find((s) => {
      const low = String(s).toLowerCase();
      return low.includes(monthLong) || low.includes(monthShort);
    });
  }
  return match || "";
}

export default function VATReceiptLedger() {
  const [records, setRecords] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [imagePreview, setImagePreview] = useState(null);
  const [extracting, setExtracting] = useState(false);
  const [draft, setDraft] = useState(null);
  const [error, setError] = useState(null);
  const [confirmDelete, setConfirmDelete] = useState(null);
  const [importData, setImportData] = useState(null); // { fileName, sheetOrder: [], sheets: { name: {headers, rows} }, refSheet }
  const [columnMap, setColumnMap] = useState({});
  const [showMapper, setShowMapper] = useState(false);
  const [importError, setImportError] = useState(null);
  const [monthMode, setMonthMode] = useState("single"); // "single" | "perMonth"
  const fileInputRef = useRef(null);
  const importInputRef = useRef(null);

  useEffect(() => {
    (async () => {
      try {
        const res = await window.storage.get("vat_ledger_records", false);
        if (res && res.value) setRecords(JSON.parse(res.value));
      } catch (e) {
        // no saved records yet
      }
      try {
        const res2 = await window.storage.get("vat_ledger_import", false);
        if (res2 && res2.value) {
          const parsed = JSON.parse(res2.value);
          let migrated = null;
          if (parsed && Array.isArray(parsed.sheetOrder) && parsed.sheets) {
            // current shape
            migrated = { fileName: parsed.fileName, sheetOrder: parsed.sheetOrder, sheets: parsed.sheets, refSheet: parsed.refSheet || parsed.sheetOrder[0] };
          } else if (parsed && Array.isArray(parsed.headers) && Array.isArray(parsed.rows)) {
            // old single-sheet shape saved before tabs support — migrate it
            const name = DEFAULT_SHEET_NAME;
            migrated = { fileName: parsed.fileName || "ledger.xlsx", sheetOrder: [name], sheets: { [name]: { headers: parsed.headers, rows: parsed.rows } }, refSheet: name };
          }
          if (migrated && migrated.sheetOrder.length && migrated.sheets[migrated.refSheet]) {
            setImportData(migrated);
            setColumnMap(parsed.columnMap || {});
            // re-save immediately in the new shape so this migration only happens once
            await persistImport(migrated, parsed.columnMap || {});
          } else {
            await window.storage.delete("vat_ledger_import", false);
          }
        }
      } catch (e) {
        // no imported file yet, or it was unreadable — start clean
      }
      try {
        const res3 = await window.storage.get("vat_ledger_settings", false);
        if (res3 && res3.value) {
          const s = JSON.parse(res3.value);
          if (s.monthMode) setMonthMode(s.monthMode);
        }
      } catch (e) {
        // no saved settings yet
      } finally {
        setLoaded(true);
      }
    })();
  }, []);

  const persist = useCallback(async (next) => {
    try {
      await window.storage.set("vat_ledger_records", JSON.stringify(next), false);
    } catch (e) {
      console.error("Storage error", e);
    }
  }, []);

  const persistImport = useCallback(async (data, map) => {
    try {
      if (data) {
        await window.storage.set(
          "vat_ledger_import",
          JSON.stringify({ fileName: data.fileName, sheetOrder: data.sheetOrder, sheets: data.sheets, refSheet: data.refSheet, columnMap: map }),
          false
        );
      } else {
        await window.storage.delete("vat_ledger_import", false);
      }
    } catch (e) {
      console.error("Storage error", e);
    }
  }, []);

  const persistSettings = useCallback(async (mode) => {
    try {
      await window.storage.set("vat_ledger_settings", JSON.stringify({ monthMode: mode }), false);
    } catch (e) {
      console.error("Storage error", e);
    }
  }, []);

  function changeMonthMode(mode) {
    setMonthMode(mode);
    persistSettings(mode);
  }

  async function handleFile(file) {
    if (!file) return;
    setError(null);
    setDraft(null);
    const dataUrl = await fileToBase64(file);
    setImagePreview(dataUrl);
    setExtracting(true);
    try {
      const mediaType = file.type || "image/jpeg";
      const base64Data = dataUrl.split(",")[1];
      const prompt =
        "This is a Philippine BIR official receipt or sales invoice. Read it carefully and extract these fields. " +
        "Respond with ONLY raw JSON, no markdown fences, no commentary. Use this exact shape:\n" +
        '{"store_name":"","address":"","tin":"","date":"YYYY-MM-DD","or_number":"","vatable_sales":0,"vat_amount":0,"vat_exempt_sales":0,"zero_rated_sales":0,"total_amount":0}\n' +
        "Rules: numeric fields must be plain numbers (no currency symbols, no commas). " +
        "If VAT amount is not printed but VATable Sales is, compute vat_amount = round(vatable_sales * 0.12, 2). " +
        "If a field is not present on the receipt, use empty string for text fields and 0 for numeric fields. " +
        "Never guess a business name or TIN that isn't legible \u2014 leave it blank instead.";

      const response = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6",
          max_tokens: 1000,
          messages: [
            {
              role: "user",
              content: [
                { type: "image", source: { type: "base64", media_type: mediaType, data: base64Data } },
                { type: "text", text: prompt },
              ],
            },
          ],
        }),
      });

      const data = await response.json();
      const textBlock = (data.content || []).map((b) => b.text || "").join("\n");
      const clean = textBlock.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      const guessedSheet = importData
        ? guessSheetForDate(parsed.date, importData.sheetOrder) || monthYearLabel(parsed.date)
        : monthYearLabel(parsed.date);
      setDraft({ ...BLANK_RECORD, ...parsed, targetSheet: guessedSheet || "" });
    } catch (e) {
      console.error(e);
      setError("Couldn't read that receipt clearly. Try a sharper photo, or enter the details manually below.");
      setDraft({ ...BLANK_RECORD });
    } finally {
      setExtracting(false);
    }
  }

  function updateDraft(key, value) {
    setDraft((d) => ({ ...d, [key]: value }));
  }

  async function saveDraft() {
    const record = { ...draft, id: Date.now().toString(36) + Math.random().toString(36).slice(2, 7) };
    const next = [record, ...records];
    setRecords(next);
    await persist(next);
    setDraft(null);
    setImagePreview(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
  }

  function cancelDraft() {
    setDraft(null);
    setImagePreview(null);
    setError(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
  }

  async function deleteRecord(id) {
    const next = records.filter((r) => r.id !== id);
    setRecords(next);
    await persist(next);
    setConfirmDelete(null);
  }

  async function handleImportFile(file) {
    if (!file) return;
    setImportError(null);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const sheetOrder = wb.SheetNames;
      if (!sheetOrder.length) throw new Error("No sheets found");
      const sheets = {};
      sheetOrder.forEach((name) => {
        const sheet = wb.Sheets[name];
        const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
        const headers = (grid[0] || []).map((h) => String(h).trim()).filter((h) => h !== "");
        const dataRows = grid
          .slice(1)
          .filter((r) => r.some((c) => String(c).trim() !== ""))
          .map((r) => {
            const o = {};
            headers.forEach((h, i) => { o[h] = r[i] !== undefined ? r[i] : ""; });
            return o;
          });
        sheets[name] = { headers, rows: dataRows };
      });
      const refSheet = sheetOrder[0];
      const data = { fileName: file.name, sheetOrder, sheets, refSheet };
      const map = guessColumnMap(sheets[refSheet].headers);
      setImportData(data);
      setColumnMap(map);
      setShowMapper(true);
      if (sheetOrder.length > 1 && monthMode === "single") changeMonthMode("perMonth");
      await persistImport(data, map);
    } catch (e) {
      console.error(e);
      setImportError("Couldn't read that file. Make sure it's a .xlsx, .xls, or .csv with a header row.");
    }
    if (importInputRef.current) importInputRef.current.value = "";
  }

  function updateColumnMap(fieldKey, header) {
    setColumnMap((m) => {
      const next = { ...m, [fieldKey]: header };
      persistImport(importData, next);
      return next;
    });
  }

  function changeRefSheet(name) {
    if (!importData || !importData.sheets[name]) return;
    const newMap = guessColumnMap(importData.sheets[name].headers);
    const nd = { ...importData, refSheet: name };
    setImportData(nd);
    setColumnMap(newMap);
    persistImport(nd, newMap);
  }

  async function removeImport() {
    setImportData(null);
    setColumnMap({});
    setShowMapper(false);
    await persistImport(null, {});
  }

  function targetSheetFor(rec) {
    if (monthMode !== "perMonth") return importData ? importData.refSheet : DEFAULT_SHEET_NAME;
    const explicit = rec.targetSheet && rec.targetSheet.trim();
    if (explicit) return explicit;
    const guess = importData ? guessSheetForDate(rec.date, importData.sheetOrder) : "";
    return guess || monthYearLabel(rec.date) || "Undated";
  }

  function exportToExcel() {
    const today = new Date().toISOString().slice(0, 10);

    const allHeaders = importData && importData.sheets[importData.refSheet]
      ? [
          ...importData.sheets[importData.refSheet].headers,
          ...FIELDS.filter((f) => !columnMap[f.key])
            .map((f) => f.label)
            .filter((h) => !importData.sheets[importData.refSheet].headers.includes(h)),
        ]
      : FIELDS.map((f) => f.label);

    function fieldHeader(fkey) {
      const f = FIELDS.find((x) => x.key === fkey);
      return importData ? (columnMap[fkey] || f.label) : f.label;
    }

    function recordToRow(rec) {
      const row = {};
      allHeaders.forEach((h) => { row[h] = ""; });
      FIELDS.forEach((f) => {
        const h = fieldHeader(f.key);
        if (allHeaders.includes(h)) row[h] = f.type === "number" ? (Number(rec[f.key]) || 0) : (rec[f.key] || "");
      });
      return row;
    }

    const numericHeaders = FIELDS.filter((f) => f.type === "number").map((f) => fieldHeader(f.key));

    const sheetRowsMap = {};
    const sheetNamesOrder = [];
    if (importData) {
      importData.sheetOrder.forEach((name) => {
        sheetNamesOrder.push(name);
        sheetRowsMap[name] = importData.sheets[name].rows.map((r) => {
          const row = {};
          allHeaders.forEach((h) => { row[h] = r[h] !== undefined ? r[h] : ""; });
          return row;
        });
      });
    }
    records.forEach((rec) => {
      const target = targetSheetFor(rec);
      if (!sheetRowsMap[target]) {
        sheetRowsMap[target] = [];
        sheetNamesOrder.push(target);
      }
      sheetRowsMap[target].push(recordToRow(rec));
    });

    const wb = XLSX.utils.book_new();
    const usedNames = new Set();
    sheetNamesOrder.forEach((name) => {
      const rows = sheetRowsMap[name] || [];
      const totalRow = {};
      allHeaders.forEach((h) => { totalRow[h] = ""; });
      totalRow[allHeaders[0]] = "TOTAL";
      numericHeaders.forEach((h) => { totalRow[h] = rows.reduce((s, r) => s + (Number(r[h]) || 0), 0); });
      const ws = XLSX.utils.json_to_sheet([...rows, totalRow], { header: allHeaders });
      let safeName = String(name).substring(0, 31) || "Sheet1";
      let i = 1;
      while (usedNames.has(safeName)) {
        safeName = String(name).substring(0, 28) + "_" + (i++);
      }
      usedNames.add(safeName);
      XLSX.utils.book_append_sheet(wb, ws, safeName);
    });

    const base = importData ? importData.fileName.replace(/\.(xlsx|xls|csv)$/i, "") : "VAT-Cashback-Ledger";
    XLSX.writeFile(wb, `${base}-updated-${today}.xlsx`);
  }

  const totalVat = records.reduce((s, r) => s + (Number(r.vat_amount) || 0), 0);

  return (
    <div className="ledger-root">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Courier+Prime:wght@400;700&family=Inter:wght@400;500;600;700&display=swap');

        .ledger-root {
          --paper: #EAE0C6;
          --paper-deep: #DED0A9;
          --rule: #B8A56E;
          --ink: #2B2118;
          --ink-soft: #5C5140;
          --green: #1F3D2F;
          --green-light: #2E5341;
          --brass: #9C7A2E;
          --stamp: #9C3B2E;
          --stamp-light: #C15A45;
          font-family: 'Inter', sans-serif;
          background: var(--paper);
          color: var(--ink);
          border-radius: 10px;
          overflow: hidden;
          max-width: 100%;
        }
        .lg-header {
          background: var(--green);
          color: var(--paper);
          padding: 22px 24px;
          display: flex;
          align-items: center;
          justify-content: space-between;
          border-bottom: 3px solid var(--brass);
        }
        .lg-title {
          font-family: 'Courier Prime', monospace;
          font-weight: 700;
          font-size: 20px;
          letter-spacing: 2px;
          text-transform: uppercase;
        }
        .lg-sub {
          font-size: 11px;
          color: #C9C2A8;
          letter-spacing: 1px;
          margin-top: 2px;
        }
        .lg-total-badge {
          font-family: 'Courier Prime', monospace;
          text-align: right;
        }
        .lg-total-badge .amt {
          font-size: 22px;
          font-weight: 700;
          color: #E9CB6B;
        }
        .lg-total-badge .lbl {
          font-size: 10px;
          letter-spacing: 1.5px;
          color: #C9C2A8;
        }
        .lg-body {
          padding: 20px;
        }
        .lg-scan-zone {
          border: 2px dashed var(--rule);
          border-radius: 8px;
          padding: 28px 18px;
          text-align: center;
          cursor: pointer;
          background: repeating-linear-gradient(0deg, var(--paper), var(--paper) 27px, var(--paper-deep) 28px);
          transition: border-color 0.15s ease;
        }
        .lg-scan-zone:hover { border-color: var(--brass); }
        .lg-scan-zone svg { color: var(--brass); margin-bottom: 8px; }
        .lg-scan-zone .main { font-weight: 600; font-size: 14px; }
        .lg-scan-zone .sub { font-size: 12px; color: var(--ink-soft); margin-top: 4px; }
        .lg-error {
          margin-top: 12px;
          background: #F3DCD5;
          border: 1px solid var(--stamp-light);
          color: var(--stamp);
          padding: 10px 14px;
          border-radius: 6px;
          font-size: 13px;
          display: flex;
          gap: 8px;
          align-items: flex-start;
        }
        .lg-draft {
          margin-top: 16px;
          background: #fff;
          border: 1px solid var(--rule);
          border-radius: 8px;
          padding: 18px;
          display: grid;
          grid-template-columns: minmax(120px, 220px) 1fr;
          gap: 16px;
        }
        @media (max-width: 560px) {
          .lg-draft { grid-template-columns: 1fr; }
        }
        .lg-draft img {
          width: 100%;
          border-radius: 6px;
          border: 1px solid var(--rule);
          object-fit: cover;
        }
        .lg-form-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 10px;
        }
        .lg-form-grid .full { grid-column: 1 / -1; }
        .lg-field label {
          display: block;
          font-size: 10px;
          text-transform: uppercase;
          letter-spacing: 0.6px;
          color: var(--ink-soft);
          margin-bottom: 3px;
          font-weight: 600;
        }
        .lg-field input {
          width: 100%;
          border: 1px solid var(--rule);
          border-radius: 5px;
          padding: 7px 9px;
          font-family: 'Courier Prime', monospace;
          font-size: 13px;
          background: #FBF8F0;
          color: var(--ink);
        }
        .lg-field input:focus {
          outline: none;
          border-color: var(--brass);
        }
        .lg-draft-actions {
          grid-column: 1 / -1;
          display: flex;
          gap: 10px;
          justify-content: flex-end;
          margin-top: 4px;
        }
        .lg-btn {
          font-family: 'Inter', sans-serif;
          font-weight: 600;
          font-size: 13px;
          border: none;
          border-radius: 6px;
          padding: 9px 16px;
          cursor: pointer;
          display: inline-flex;
          align-items: center;
          gap: 6px;
        }
        .lg-btn-primary { background: var(--green); color: var(--paper); }
        .lg-btn-primary:hover { background: var(--green-light); }
        .lg-btn-ghost { background: transparent; color: var(--ink-soft); border: 1px solid var(--rule); }
        .lg-btn-ghost:hover { background: var(--paper-deep); }
        .lg-manual {
          margin-top: 10px;
          font-size: 12px;
          color: var(--ink-soft);
          text-decoration: underline;
          cursor: pointer;
          background: none;
          border: none;
          display: inline-flex;
          align-items: center;
          gap: 5px;
        }
        .lg-extracting {
          margin-top: 12px;
          display: flex;
          align-items: center;
          gap: 8px;
          font-size: 13px;
          color: var(--ink-soft);
        }
        .lg-section-title {
          font-family: 'Courier Prime', monospace;
          font-size: 12px;
          letter-spacing: 1.5px;
          text-transform: uppercase;
          color: var(--ink-soft);
          margin: 24px 0 10px;
          display: flex;
          align-items: center;
          justify-content: space-between;
        }
        .lg-export-btn {
          background: var(--brass);
          color: #fff;
        }
        .lg-export-btn:hover { background: #86691f; }
        .lg-table-wrap {
          border: 1px solid var(--rule);
          border-radius: 8px;
          overflow: hidden;
          background: #FBF8F0;
        }
        table.lg-table {
          width: 100%;
          border-collapse: collapse;
          font-size: 12px;
        }
        table.lg-table th {
          background: var(--green);
          color: var(--paper);
          text-align: left;
          padding: 8px 10px;
          font-weight: 600;
          font-size: 10.5px;
          letter-spacing: 0.5px;
          text-transform: uppercase;
        }
        table.lg-table td {
          padding: 8px 10px;
          border-top: 1px solid var(--paper-deep);
          font-family: 'Courier Prime', monospace;
          white-space: nowrap;
        }
        table.lg-table tr:nth-child(even) td { background: #F4EFDD; }
        .lg-num { text-align: right; }
        .lg-del {
          background: none;
          border: none;
          cursor: pointer;
          color: var(--stamp);
          padding: 4px;
        }
        .lg-empty {
          padding: 30px 20px;
          text-align: center;
          color: var(--ink-soft);
          font-size: 13px;
        }
        .lg-confirm-row td {
          background: #F3DCD5 !important;
        }
        .lg-confirm-inline {
          display: flex;
          gap: 8px;
          align-items: center;
        }
        .lg-import-bar {
          display: flex;
          align-items: center;
          justify-content: space-between;
          gap: 12px;
          flex-wrap: wrap;
          background: #F4EFDD;
          border: 1px solid var(--rule);
          border-radius: 8px;
          padding: 10px 14px;
          margin-bottom: 16px;
        }
        .lg-import-info {
          display: flex;
          align-items: center;
          gap: 8px;
          font-size: 12.5px;
          color: var(--ink-soft);
        }
        .lg-import-info svg { color: var(--brass); flex-shrink: 0; }
        .lg-import-actions { display: flex; gap: 8px; }
        .lg-mapper {
          background: #fff;
          border: 1px solid var(--rule);
          border-radius: 8px;
          padding: 16px 18px;
          margin-bottom: 16px;
        }
        .lg-mapper-title {
          font-family: 'Courier Prime', monospace;
          font-weight: 700;
          font-size: 13px;
          margin-bottom: 3px;
        }
        .lg-mapper-sub {
          font-size: 12px;
          color: var(--ink-soft);
          margin-bottom: 12px;
        }
        .lg-mapper-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 10px 16px;
        }
        @media (max-width: 560px) {
          .lg-mapper-grid { grid-template-columns: 1fr; }
        }
        .lg-mapper-row label {
          display: block;
          font-size: 10px;
          text-transform: uppercase;
          letter-spacing: 0.6px;
          color: var(--ink-soft);
          margin-bottom: 3px;
          font-weight: 600;
        }
        .lg-mapper-row select {
          width: 100%;
          border: 1px solid var(--rule);
          border-radius: 5px;
          padding: 7px 9px;
          font-size: 13px;
          background: #FBF8F0;
          color: var(--ink);
        }
        .lg-mode-bar {
          display: flex;
          align-items: center;
          gap: 12px;
          flex-wrap: wrap;
          margin-bottom: 16px;
        }
        .lg-mode-label {
          font-size: 12px;
          color: var(--ink-soft);
          font-weight: 600;
        }
        .lg-mode-toggle {
          display: inline-flex;
          border: 1px solid var(--rule);
          border-radius: 6px;
          overflow: hidden;
        }
        .lg-mode-toggle button {
          background: #FBF8F0;
          border: none;
          padding: 7px 12px;
          font-size: 12px;
          font-weight: 600;
          color: var(--ink-soft);
          cursor: pointer;
          border-right: 1px solid var(--rule);
        }
        .lg-mode-toggle button:last-child { border-right: none; }
        .lg-mode-toggle button.active {
          background: var(--green);
          color: var(--paper);
        }
      `}</style>

      <div className="lg-header">
        <div>
          <div className="lg-title"><Receipt size={18} style={{ display: "inline", marginRight: 8, verticalAlign: -3 }} />VAT Cashback Ledger</div>
          <div className="lg-sub">Scan &middot; verify &middot; export</div>
        </div>
        <div className="lg-total-badge">
          <div className="amt">{peso(totalVat)}</div>
          <div className="lbl">TOTAL VAT &middot; {records.length} {records.length === 1 ? "receipt" : "receipts"}</div>
        </div>
      </div>

      <div className="lg-body">
        <div className="lg-import-bar">
          {importData ? (
            <>
              <div className="lg-import-info">
                <FileSpreadsheet size={14} />
                <span>
                  <strong>{importData.fileName}</strong> &middot; {importData.sheetOrder.length} {importData.sheetOrder.length === 1 ? "tab" : "tabs"} ({importData.sheetOrder.join(", ")})
                </span>
              </div>
              <div className="lg-import-actions">
                <button className="lg-btn lg-btn-ghost" style={{ padding: "5px 10px" }} onClick={() => setShowMapper((s) => !s)}>
                  <Settings2 size={13} /> {showMapper ? "Hide mapping" : "Edit mapping"}
                </button>
                <button className="lg-btn lg-btn-ghost" style={{ padding: "5px 10px" }} onClick={removeImport}>
                  <X size={13} /> Remove
                </button>
              </div>
            </>
          ) : (
            <>
              <div className="lg-import-info">
                <FileUp size={14} />
                <span>Have an existing Excel file? Import it and I'll match its columns (and tabs) and add new scans to it.</span>
              </div>
              <button className="lg-btn lg-btn-ghost" style={{ padding: "5px 10px" }} onClick={() => importInputRef.current && importInputRef.current.click()}>
                <Upload size={13} /> Import Excel
              </button>
            </>
          )}
          <input
            ref={importInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            style={{ display: "none" }}
            onChange={(e) => handleImportFile(e.target.files && e.target.files[0])}
          />
        </div>

        <div className="lg-mode-bar">
          <span className="lg-mode-label">New receipts go to:</span>
          <div className="lg-mode-toggle">
            <button
              className={monthMode === "single" ? "active" : ""}
              onClick={() => changeMonthMode("single")}
            >
              One sheet{importData ? ` (${importData.refSheet})` : ""}
            </button>
            <button
              className={monthMode === "perMonth" ? "active" : ""}
              onClick={() => changeMonthMode("perMonth")}
            >
              A separate tab per month
            </button>
          </div>
        </div>

        {importError && (
          <div className="lg-error">
            <AlertTriangle size={16} style={{ flexShrink: 0, marginTop: 1 }} />
            <span>{importError}</span>
          </div>
        )}

        {importData && showMapper && (
          <div className="lg-mapper">
            <div className="lg-mapper-title">Match your columns</div>
            <div className="lg-mapper-sub">Tell me which column in your file each field belongs to. Leave blank to add it as a new column.</div>
            {importData.sheetOrder.length > 1 && (
              <div className="lg-mapper-row" style={{ marginBottom: 14, maxWidth: 320 }}>
                <label>Use column layout from tab</label>
                <select value={importData.refSheet} onChange={(e) => changeRefSheet(e.target.value)}>
                  {importData.sheetOrder.map((name) => (
                    <option key={name} value={name}>{name}</option>
                  ))}
                </select>
              </div>
            )}
            <div className="lg-mapper-grid">
              {FIELDS.map((f) => (
                <div className="lg-mapper-row" key={f.key}>
                  <label>{f.label}</label>
                  <select value={columnMap[f.key] || ""} onChange={(e) => updateColumnMap(f.key, e.target.value)}>
                    <option value="">+ New column ("{f.label}")</option>
                    {(importData.sheets[importData.refSheet]?.headers || []).map((h) => (
                      <option key={h} value={h}>{h}</option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </div>
        )}

        {!draft && (
          <div
            className="lg-scan-zone"
            onClick={() => fileInputRef.current && fileInputRef.current.click()}
          >
            <Camera size={26} />
            <div className="main">Tap to scan a receipt</div>
            <div className="sub">Take a photo or upload an image &mdash; I'll read the VAT details for you</div>
            <input
              ref={fileInputRef}
              type="file"
              accept="image/*"
              capture="environment"
              style={{ display: "none" }}
              onChange={(e) => handleFile(e.target.files && e.target.files[0])}
            />
          </div>
        )}

        {extracting && (
          <div className="lg-extracting">
            <Loader2 size={16} className="lg-spin" style={{ animation: "spin 1s linear infinite" }} />
            Reading the receipt&hellip;
          </div>
        )}

        {error && (
          <div className="lg-error">
            <AlertTriangle size={16} style={{ flexShrink: 0, marginTop: 1 }} />
            <span>{error}</span>
          </div>
        )}

        {!draft && !extracting && (
          <button className="lg-manual" onClick={() => { setDraft({ ...BLANK_RECORD }); setImagePreview(null); setError(null); }}>
            <PenLine size={13} /> Enter a receipt manually instead
          </button>
        )}

        {draft && (
          <div className="lg-draft">
            {imagePreview ? (
              <img src={imagePreview} alt="Receipt preview" />
            ) : (
              <div style={{ display: "flex", alignItems: "center", justifyContent: "center", background: "#F4EFDD", borderRadius: 6, border: "1px dashed var(--rule)", minHeight: 140, color: "var(--ink-soft)", fontSize: 12 }}>
                No photo &mdash; manual entry
              </div>
            )}
            <div>
              <div className="lg-form-grid">
                {monthMode === "perMonth" && (
                  <div className="lg-field full">
                    <label>Save to tab</label>
                    <input
                      list="lg-sheet-options"
                      value={draft.targetSheet || ""}
                      onChange={(e) => updateDraft("targetSheet", e.target.value)}
                      placeholder="e.g. January 2026"
                    />
                    <datalist id="lg-sheet-options">
                      {(importData ? importData.sheetOrder : []).map((name) => (
                        <option key={name} value={name} />
                      ))}
                    </datalist>
                  </div>
                )}
                {FIELDS.map((f) => (
                  <div className={`lg-field ${f.key === "store_name" || f.key === "address" ? "full" : ""}`} key={f.key}>
                    <label>{f.label}</label>
                    <input
                      type={f.type === "number" ? "number" : "text"}
                      step="0.01"
                      value={draft[f.key]}
                      onChange={(e) => updateDraft(f.key, f.type === "number" ? e.target.value : e.target.value)}
                    />
                  </div>
                ))}
              </div>
              <div className="lg-draft-actions">
                <button className="lg-btn lg-btn-ghost" onClick={cancelDraft}><X size={14} /> Discard</button>
                <button className="lg-btn lg-btn-primary" onClick={saveDraft}><Check size={14} /> Add to ledger</button>
              </div>
            </div>
          </div>
        )}

        <div className="lg-section-title">
          <span>Ledger ({records.length})</span>
          {records.length > 0 && (
            <button className="lg-btn lg-export-btn" onClick={exportToExcel}>
              <FileSpreadsheet size={14} /> Export to Excel
            </button>
          )}
        </div>

        <div className="lg-table-wrap">
          {!loaded ? (
            <div className="lg-empty">Loading your ledger&hellip;</div>
          ) : records.length === 0 ? (
            <div className="lg-empty">No receipts logged yet. Scan your first one above.</div>
          ) : (
            <table className="lg-table">
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Business</th>
                  <th>TIN</th>
                  <th>OR/SI No.</th>
                  <th className="lg-num">VATable</th>
                  <th className="lg-num">VAT</th>
                  <th className="lg-num">Total</th>
                  {monthMode === "perMonth" && <th>Tab</th>}
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {records.map((r) =>
                  confirmDelete === r.id ? (
                    <tr key={r.id} className="lg-confirm-row">
                      <td colSpan={monthMode === "perMonth" ? 9 : 8}>
                        <div className="lg-confirm-inline">
                          Delete this receipt entry?
                          <button className="lg-btn lg-btn-primary" style={{ padding: "5px 10px" }} onClick={() => deleteRecord(r.id)}>Yes, delete</button>
                          <button className="lg-btn lg-btn-ghost" style={{ padding: "5px 10px" }} onClick={() => setConfirmDelete(null)}>Cancel</button>
                        </div>
                      </td>
                    </tr>
                  ) : (
                    <tr key={r.id}>
                      <td>{r.date || "\u2014"}</td>
                      <td style={{ whiteSpace: "normal" }}>{r.store_name || "\u2014"}</td>
                      <td>{r.tin || "\u2014"}</td>
                      <td>{r.or_number || "\u2014"}</td>
                      <td className="lg-num">{peso(r.vatable_sales)}</td>
                      <td className="lg-num">{peso(r.vat_amount)}</td>
                      <td className="lg-num">{peso(r.total_amount)}</td>
                      {monthMode === "perMonth" && <td>{targetSheetFor(r)}</td>}
                      <td>
                        <button className="lg-del" onClick={() => setConfirmDelete(r.id)}>
                          <Trash2 size={14} />
                        </button>
                      </td>
                    </tr>
                  )
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>
      <style>{`@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }`}</style>
    </div>
  );
}
