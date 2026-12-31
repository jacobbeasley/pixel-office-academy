/**
 * Multi-Format Dataset Import & Export Helpers for Pixel Base
 * Supports CSV/TSV, JSON, multi-sheet .xlsx workbooks, and .sql scripts (zero dependencies).
 */
import { importXlsxWorkbook, exportXlsx } from "./ooxml/xlsx.js";

/** RFC-4180 CSV/TSV parser supporting quoted fields, embedded commas, and escaped quotes. */
export function parseDelimitedText(text, delimiter = null) {
  const clean = String(text || "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (!clean.trim()) return [];
  if (!delimiter) {
    const firstLine = clean.split("\n")[0] || "";
    const tabs = (firstLine.match(/\t/g) || []).length;
    const commas = (firstLine.match(/,/g) || []).length;
    delimiter = tabs > commas ? "\t" : ",";
  }
  const rows = [];
  let row = [], cur = "", inQ = false;
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQ) {
      if (ch === '"' && clean[i + 1] === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else if (ch === '"') {
      inQ = true;
    } else if (ch === delimiter) {
      row.push(cur.trim());
      cur = "";
    } else if (ch === "\n") {
      row.push(cur.trim());
      if (row.some((cell) => cell !== "")) rows.push(row);
      row = [];
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur !== "" || row.length > 0) {
    row.push(cur.trim());
    if (row.some((cell) => cell !== "")) rows.push(row);
  }
  return rows;
}

export function sanitizeIdentifier(raw, fallback = "col") {
  const s = String(raw || "").trim().toLowerCase().replace(/[^a-z0-9_]+/g, "_").replace(/^_+|_+$/g, "");
  if (!s) return fallback;
  return /^\d/.test(s) ? `c_${s}` : s;
}

/** Infer column SQL type (INTEGER, REAL, BOOLEAN, DATE, TEXT) from sample values. */
export function inferColumnType(values) {
  const nonEmpty = values.map((v) => String(v ?? "").trim()).filter((v) => v !== "");
  if (nonEmpty.length === 0) return "TEXT";
  if (nonEmpty.every((v) => /^-?\d+$/.test(v))) return "INTEGER";
  if (nonEmpty.every((v) => /^-?\d+(\.\d+)?$/.test(v))) return "REAL";
  if (nonEmpty.every((v) => /^(true|false)$/i.test(v))) return "BOOLEAN";
  if (nonEmpty.every((v) => /^\d{4}-\d{2}-\d{2}$/.test(v))) return "DATE";
  return "TEXT";
}

export function coerceCellValue(raw, type) {
  const s = String(raw ?? "").trim();
  if (s === "") return type === "INTEGER" || type === "REAL" ? null : "";
  if (type === "INTEGER") {
    const n = parseInt(s, 10);
    return Number.isFinite(n) ? n : 0;
  }
  if (type === "REAL") {
    const n = Number(s);
    return Number.isFinite(n) ? n : 0;
  }
  if (type === "BOOLEAN") return /^(true|1|yes)$/i.test(s) ? "true" : "false";
  return s;
}

/** Convert a 2D array (from CSV or XLSX sheet) into a wizard preview draft { columns, rawRows }. */
export function buildDraftFromMatrix(matrix, hasHeader = true) {
  if (!matrix || matrix.length === 0) return { columns: [], rawRows: [] };
  const maxCols = Math.max(...matrix.map((r) => r.length));
  const headerRow = hasHeader ? matrix[0] : Array.from({ length: maxCols }, (_, i) => `col_${i + 1}`);
  const dataRows = hasHeader ? matrix.slice(1) : matrix;
  const usedNames = new Set();
  const columns = Array.from({ length: maxCols }, (_, idx) => {
    let base = sanitizeIdentifier(headerRow[idx], `col_${idx + 1}`);
    let name = base, suffix = 2;
    while (usedNames.has(name)) { name = `${base}_${suffix++}`; }
    usedNames.add(name);
    const colVals = dataRows.slice(0, 50).map((r) => r[idx] ?? "");
    const type = inferColumnType(colVals);
    return { name, type, include: true, pk: idx === 0 && (name === "id" || type === "INTEGER") };
  });
  return { columns, rawRows: dataRows };
}

/** Parse a JSON dataset (array of objects) into a wizard draft { columns, rawRows }. */
export function buildDraftFromJson(jsonText) {
  const parsed = JSON.parse(jsonText);
  const arr = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.rows) ? parsed.rows : null;
  if (!arr || arr.length === 0 || typeof arr[0] !== "object") {
    throw new Error("JSON must be a non-empty array of row objects.");
  }
  const keySet = new Set();
  arr.slice(0, 100).forEach((obj) => Object.keys(obj || {}).forEach((k) => keySet.add(k)));
  const keys = Array.from(keySet);
  const matrix = [keys, ...arr.map((obj) => keys.map((k) => obj?.[k] ?? ""))];
  return buildDraftFromMatrix(matrix, true);
}

/** Parse a .xlsx workbook ArrayBuffer into selectable sheets of 2D matrices. */
export async function parseXlsxToMatrices(arrayBuffer) {
  const sheets = await importXlsxWorkbook(arrayBuffer);
  return sheets.map((sh) => {
    const coords = Object.keys(sh.cells || {});
    if (coords.length === 0) return { name: sh.name, matrix: [] };
    let maxR = 1, maxC = 1;
    for (const ref of coords) {
      const m = /^([A-Z]+)(\d+)$/i.exec(ref);
      if (!m) continue;
      let c = 0;
      for (const ch of m[1].toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64);
      maxC = Math.max(maxC, c);
      maxR = Math.max(maxR, Number(m[2]));
    }
    const colLetter = (n) => {
      let s = "";
      while (n > 0) { const rem = (n - 1) % 26; s = String.fromCharCode(65 + rem) + s; n = Math.floor((n - 1) / 26); }
      return s;
    };
    const matrix = [];
    for (let r = 1; r <= maxR; r++) {
      const row = [];
      for (let c = 1; c <= maxC; c++) {
        row.push(sh.cells[`${colLetter(c)}${r}`] ?? "");
      }
      if (row.some((v) => String(v).trim() !== "")) matrix.push(row);
    }
    return { name: sh.name, matrix };
  });
}

/** Convert wizard draft columns + rawRows into a finalized Pixel Base table { columns, rows }. */
export function materializeImportedTable(columns, rawRows) {
  const activeCols = columns
    .map((c, origIdx) => ({ ...c, origIdx }))
    .filter((c) => c.include !== false);
  const schemaCols = activeCols.map((c) => {
    const out = { name: sanitizeIdentifier(c.name, `col_${c.origIdx + 1}`), type: c.type || "TEXT" };
    if (c.pk) out.pk = true;
    return out;
  });
  const rows = rawRows.map((r) => {
    const obj = {};
    activeCols.forEach((c, i) => {
      obj[schemaCols[i].name] = coerceCellValue(r[c.origIdx], schemaCols[i].type);
    });
    return obj;
  });
  return { columns: schemaCols, rows };
}

/** Export one table or an entire Pixel Base database to a multi-sheet .xlsx Uint8Array! */
export function exportDatabaseToXlsx(db, onlyTableName = null) {
  const entries = onlyTableName && db.tables[onlyTableName]
    ? [[onlyTableName, db.tables[onlyTableName]]]
    : Object.entries(db.tables || {});
  const colLetter = (idx) => {
    let n = idx + 1, s = "";
    while (n > 0) { const rem = (n - 1) % 26; s = String.fromCharCode(65 + rem) + s; n = Math.floor((n - 1) / 26); }
    return s;
  };
  const sheets = entries.map(([name, tbl]) => {
    const cells = {};
    tbl.columns.forEach((c, ci) => { cells[`${colLetter(ci)}1`] = c.name; });
    tbl.rows.forEach((r, ri) => {
      tbl.columns.forEach((c, ci) => {
        const v = r[c.name];
        cells[`${colLetter(ci)}${ri + 2}`] = v === null || v === undefined ? "" : String(v);
      });
    });
    return { name: name.slice(0, 31), cells };
  });
  return exportXlsx(sheets, (ref, raw) => raw);
}

/** Compute aggregated dashboard data for KPI, Bar, Line, Pie, or Top-N Table widgets. */
export function computeDashboardMetric(tbl, { agg = "COUNT", groupCol = "", valueCol = "" }) {
  if (!tbl || !Array.isArray(tbl.rows)) return { scalar: 0, groups: [] };
  const aggUpper = String(agg || "COUNT").toUpperCase();
  const calc = (rows) => {
    if (aggUpper === "COUNT") return rows.length;
    const nums = rows.map((r) => Number(r[valueCol])).filter((n) => Number.isFinite(n));
    if (nums.length === 0) return 0;
    if (aggUpper === "SUM") return Math.round(nums.reduce((a, b) => a + b, 0) * 100) / 100;
    if (aggUpper === "AVG") return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100;
    if (aggUpper === "MIN") return Math.min(...nums);
    if (aggUpper === "MAX") return Math.max(...nums);
    return rows.length;
  };
  if (!groupCol) return { scalar: calc(tbl.rows), groups: [] };
  const map = new Map();
  for (const r of tbl.rows) {
    const k = String(r[groupCol] ?? "(empty)").trim() || "(empty)";
    if (!map.has(k)) map.set(k, []);
    map.get(k).push(r);
  }
  const groups = Array.from(map.entries()).map(([label, rows]) => ({ label, value: calc(rows), count: rows.length }));
  return { scalar: calc(tbl.rows), groups };
}
