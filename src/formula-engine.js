/**
 * Zero-Dependency Multi-Sheet Spreadsheet Formula & Pivot Engine (32+ Functions!)
 * Math/Stats: SUM, AVERAGE/AVG, MIN, MAX, COUNT, COUNTA, MEDIAN, PRODUCT, ROUND, ROUNDUP, ROUNDDOWN, ABS, SQRT, POWER, MOD, INT, PI
 * Conditional: SUMIF, COUNTIF, AVERAGEIF, IF, AND, OR, NOT, IFERROR
 * Text: CONCAT, UPPER, LOWER, TRIM, LEN, LEFT, RIGHT, MID
 * Lookup & Finance: VLOOKUP, INDEX, MATCH, PMT, FV
 * Cross-sheet references: Sheet2!B2, Sheet2!B2:B5
 */

function colToIdx(col) {
  let n = 0;
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
  return n - 1;
}
function idxToCol(idx) {
  let s = "", n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function expandRange(startRef, endRef) {
  const m1 = /^([A-Z]+)(\d+)$/i.exec(startRef);
  const m2 = /^([A-Z]+)(\d+)$/i.exec(endRef);
  if (!m1 || !m2) return [];
  const c1 = colToIdx(m1[1].toUpperCase()), r1 = Number(m1[2]);
  const c2 = colToIdx(m2[1].toUpperCase()), r2 = Number(m2[2]);
  const refs = [];
  for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
    for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) refs.push(`${idxToCol(c)}${r}`);
  }
  return refs;
}

function splitTopArgs(str) {
  const args = [];
  let cur = "", depth = 0, inQ = null;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (inQ) {
      cur += ch;
      if (ch === inQ) inQ = null;
    } else if (ch === '"' || ch === "'") {
      inQ = ch;
      cur += ch;
    } else if (ch === "(") {
      depth++;
      cur += ch;
    } else if (ch === ")") {
      depth--;
      cur += ch;
    } else if (ch === "," && depth === 0) {
      args.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur.trim() !== "") args.push(cur.trim());
  return args;
}

function getSheetCells(sheetName, defaultCells, allSheets) {
  if (!sheetName || !allSheets) return defaultCells || {};
  const found = allSheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
  return found ? found.cells || {} : {};
}

function collectRangeRaw(argStr, defaultCells, allSheets, visited) {
  const out = [];
  for (const part of splitTopArgs(argStr)) {
    const p = part.trim();
    const rangeM = /^(?:([A-Za-z0-9_]+)!)?([A-Z]+\d+)\s*:\s*(?:[A-Za-z0-9_]+!)?([A-Z]+\d+)$/i.exec(p);
    if (rangeM) {
      const sName = rangeM[1] || null;
      const targetCells = getSheetCells(sName, defaultCells, allSheets);
      for (const r of expandRange(rangeM[2], rangeM[3])) {
        out.push(evaluateCell(r, targetCells, visited, allSheets, sName || "__cur__"));
      }
    } else {
      out.push(evalScalarArg(p, defaultCells, allSheets, visited));
    }
  }
  return out;
}

function evalScalarArg(arg, cells, allSheets, visited) {
  const s = String(arg ?? "").trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) return s.slice(1, -1);
  if (/^TRUE$/i.test(s)) return "TRUE";
  if (/^FALSE$/i.test(s)) return "FALSE";
  const cellM = /^(?:([A-Za-z0-9_]+)!)?([A-Z]+\d+)$/i.exec(s);
  if (cellM) {
    const sName = cellM[1] || null;
    return evaluateCell(cellM[2].toUpperCase(), getSheetCells(sName, cells, allSheets), visited, allSheets, sName || "__cur__");
  }
  return evaluateFormula(s, cells, visited, allSheets);
}

function matchCriterion(val, critRaw) {
  const crit = String(critRaw ?? "").trim().replace(/^["']|["']$/g, "");
  const cmp = /^(>=|<=|!=|<>|=|>|<)\s*(-?\d+(?:\.\d+)?)$/.exec(crit);
  if (cmp) {
    const a = Number(val), op = cmp[1], b = Number(cmp[2]);
    if (!Number.isFinite(a)) return false;
    if (op === ">") return a > b;
    if (op === "<") return a < b;
    if (op === ">=") return a >= b;
    if (op === "<=") return a <= b;
    if (op === "=") return a === b;
    return a !== b;
  }
  return String(val ?? "").toLowerCase() === crit.toLowerCase();
}

function evalCondition(condStr, cells, allSheets, visited) {
  const resolved = condStr.trim();
  if (/^TRUE$/i.test(resolved)) return true;
  if (/^FALSE$/i.test(resolved)) return false;
  if (/^(AND|OR|NOT)\s*\(/i.test(resolved)) {
    return evaluateFormula(resolved, cells, visited, allSheets) === "TRUE";
  }
  const m = /^(.+?)(>=|<=|!=|<>|=|>|<)(.+)$/.exec(resolved);
  if (!m) {
    const v = evalScalarArg(resolved, cells, allSheets, visited);
    return v !== "" && v !== "0" && v !== "FALSE";
  }
  const lv = evalScalarArg(m[1], cells, allSheets, visited);
  const rv = evalScalarArg(m[3], cells, allSheets, visited);
  const op = m[2];
  const ln = Number(lv), rn = Number(rv);
  const bothNum = lv !== "" && rv !== "" && Number.isFinite(ln) && Number.isFinite(rn);
  if (op === "=") return bothNum ? ln === rn : String(lv).toLowerCase() === String(rv).toLowerCase();
  if (op === "<>" || op === "!=") return bothNum ? ln !== rn : String(lv).toLowerCase() !== String(rv).toLowerCase();
  if (op === ">") return ln > rn;
  if (op === "<") return ln < rn;
  if (op === ">=") return ln >= rn;
  if (op === "<=") return ln <= rn;
  return false;
}

function callFunction(fnName, rawArgStr, cells, allSheets, visited) {
  const fn = fnName.toUpperCase();
  const args = splitTopArgs(rawArgStr);

  if (fn === "PI") return String(Math.PI);
  if (fn === "IF") {
    const truth = evalCondition(args[0] || "", cells, allSheets, visited);
    return evalScalarArg(truth ? (args[1] ?? "TRUE") : (args[2] ?? "FALSE"), cells, allSheets, visited);
  }
  if (fn === "AND") return args.every((a) => evalCondition(a, cells, allSheets, visited)) ? "TRUE" : "FALSE";
  if (fn === "OR") return args.some((a) => evalCondition(a, cells, allSheets, visited)) ? "TRUE" : "FALSE";
  if (fn === "NOT") return evalCondition(args[0] || "", cells, allSheets, visited) ? "FALSE" : "TRUE";
  if (fn === "IFERROR") {
    const v = evalScalarArg(args[0] || "", cells, allSheets, visited);
    return String(v).startsWith("#") ? evalScalarArg(args[1] ?? "", cells, allSheets, visited) : v;
  }

  // Text functions
  if (fn === "CONCAT") return collectRangeRaw(rawArgStr, cells, allSheets, visited).join("");
  if (fn === "UPPER") return String(evalScalarArg(args[0] ?? "", cells, allSheets, visited)).toUpperCase();
  if (fn === "LOWER") return String(evalScalarArg(args[0] ?? "", cells, allSheets, visited)).toLowerCase();
  if (fn === "TRIM") return String(evalScalarArg(args[0] ?? "", cells, allSheets, visited)).trim().replace(/\s+/g, " ");
  if (fn === "LEN") return String(String(evalScalarArg(args[0] ?? "", cells, allSheets, visited)).length);
  if (fn === "LEFT") {
    const t = String(evalScalarArg(args[0] ?? "", cells, allSheets, visited));
    const n = Number(evalScalarArg(args[1] ?? "1", cells, allSheets, visited));
    return t.slice(0, Math.max(0, n));
  }
  if (fn === "RIGHT") {
    const t = String(evalScalarArg(args[0] ?? "", cells, allSheets, visited));
    const n = Number(evalScalarArg(args[1] ?? "1", cells, allSheets, visited));
    return n <= 0 ? "" : t.slice(-n);
  }
  if (fn === "MID") {
    const t = String(evalScalarArg(args[0] ?? "", cells, allSheets, visited));
    const start = Math.max(1, Number(evalScalarArg(args[1] ?? "1", cells, allSheets, visited))) - 1;
    const len = Math.max(0, Number(evalScalarArg(args[2] ?? "1", cells, allSheets, visited)));
    return t.slice(start, start + len);
  }

  // Conditional aggregates
  if (fn === "COUNTIF") {
    const vals = collectRangeRaw(args[0] || "", cells, allSheets, visited);
    const crit = evalScalarArg(args[1] || "", cells, allSheets, visited);
    return String(vals.filter((v) => matchCriterion(v, crit)).length);
  }
  if (fn === "SUMIF" || fn === "AVERAGEIF") {
    const checkVals = collectRangeRaw(args[0] || "", cells, allSheets, visited);
    const crit = evalScalarArg(args[1] || "", cells, allSheets, visited);
    const sumVals = args[2] ? collectRangeRaw(args[2], cells, allSheets, visited) : checkVals;
    const matched = [];
    checkVals.forEach((v, i) => {
      if (matchCriterion(v, crit)) {
        const n = Number(sumVals[i]);
        if (sumVals[i] !== "" && Number.isFinite(n)) matched.push(n);
      }
    });
    if (matched.length === 0) return "0";
    const total = matched.reduce((a, b) => a + b, 0);
    return fn === "AVERAGEIF" ? String(Math.round((total / matched.length) * 1000) / 1000) : String(Math.round(total * 1000) / 1000);
  }

  // Lookup
  if (fn === "VLOOKUP") {
    const needle = String(evalScalarArg(args[0] || "", cells, allSheets, visited));
    const rangeM = /^(?:([A-Za-z0-9_]+)!)?([A-Z]+\d+)\s*:\s*(?:[A-Za-z0-9_]+!)?([A-Z]+\d+)$/i.exec(args[1] || "");
    if (!rangeM) return "#REF!";
    const targetCells = getSheetCells(rangeM[1] || null, cells, allSheets);
    const m1 = /^([A-Z]+)(\d+)$/i.exec(rangeM[2]), m2 = /^([A-Z]+)(\d+)$/i.exec(rangeM[3]);
    const c1 = colToIdx(m1[1].toUpperCase()), r1 = Number(m1[2]), r2 = Number(m2[2]);
    const colOffset = Math.max(1, Number(evalScalarArg(args[2] || "1", cells, allSheets, visited))) - 1;
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
      const k = evaluateCell(`${idxToCol(c1)}${r}`, targetCells, visited, allSheets, rangeM[1] || "__cur__");
      if (String(k).toLowerCase() === needle.toLowerCase()) {
        return evaluateCell(`${idxToCol(c1 + colOffset)}${r}`, targetCells, visited, allSheets, rangeM[1] || "__cur__");
      }
    }
    return "#N/A";
  }
  if (fn === "MATCH") {
    const needle = String(evalScalarArg(args[0] || "", cells, allSheets, visited)).toLowerCase();
    const vals = collectRangeRaw(args[1] || "", cells, allSheets, visited);
    const idx = vals.findIndex((v) => String(v).toLowerCase() === needle);
    return idx >= 0 ? String(idx + 1) : "#N/A";
  }
  if (fn === "INDEX") {
    const vals = collectRangeRaw(args[0] || "", cells, allSheets, visited);
    const pos = Math.max(1, Number(evalScalarArg(args[1] || "1", cells, allSheets, visited))) - 1;
    return vals[pos] !== undefined ? String(vals[pos]) : "#REF!";
  }

  // Financial (PMT, FV)
  if (fn === "PMT") {
    const rate = Number(evalScalarArg(args[0] || "0", cells, allSheets, visited));
    const nper = Number(evalScalarArg(args[1] || "1", cells, allSheets, visited));
    const pv = Number(evalScalarArg(args[2] || "0", cells, allSheets, visited));
    if (rate === 0) return String(Math.round((-pv / nper) * 100) / 100);
    const pmt = (-pv * rate) / (1 - Math.pow(1 + rate, -nper));
    return String(Math.round(pmt * 100) / 100);
  }
  if (fn === "FV") {
    const rate = Number(evalScalarArg(args[0] || "0", cells, allSheets, visited));
    const nper = Number(evalScalarArg(args[1] || "0", cells, allSheets, visited));
    const pmt = Number(evalScalarArg(args[2] || "0", cells, allSheets, visited));
    const pv = Number(evalScalarArg(args[3] || "0", cells, allSheets, visited));
    const fv = rate === 0
      ? -(pv + pmt * nper)
      : -(pv * Math.pow(1 + rate, nper) + pmt * ((Math.pow(1 + rate, nper) - 1) / rate));
    return String(Math.round(fv * 100) / 100);
  }

  // Single/Pair Math
  if (fn === "ABS") return String(Math.abs(Number(evalScalarArg(args[0] || "0", cells, allSheets, visited))));
  if (fn === "SQRT") return String(Math.round(Math.sqrt(Math.max(0, Number(evalScalarArg(args[0] || "0", cells, allSheets, visited)))) * 1000) / 1000);
  if (fn === "INT") return String(Math.floor(Number(evalScalarArg(args[0] || "0", cells, allSheets, visited))));
  if (fn === "POWER") {
    const a = Number(evalScalarArg(args[0] || "0", cells, allSheets, visited));
    const b = Number(evalScalarArg(args[1] || "1", cells, allSheets, visited));
    return String(Math.round(Math.pow(a, b) * 1000) / 1000);
  }
  if (fn === "MOD") {
    const a = Number(evalScalarArg(args[0] || "0", cells, allSheets, visited));
    const b = Number(evalScalarArg(args[1] || "1", cells, allSheets, visited));
    return b === 0 ? "#DIV/0!" : String(a % b);
  }
  if (fn === "ROUND" || fn === "ROUNDUP" || fn === "ROUNDDOWN") {
    const n = Number(evalScalarArg(args[0] || "0", cells, allSheets, visited));
    const d = Number(evalScalarArg(args[1] || "0", cells, allSheets, visited));
    const f = Math.pow(10, d);
    if (fn === "ROUNDUP") return String(Math.ceil(n * f) / f);
    if (fn === "ROUNDDOWN") return String(Math.floor(n * f) / f);
    return String(Math.round(n * f) / f);
  }

  // Range Aggregates
  const rawVals = collectRangeRaw(rawArgStr, cells, allSheets, visited);
  if (fn === "COUNTA") return String(rawVals.filter((v) => String(v).trim() !== "").length);
  const nums = rawVals.filter((v) => String(v).trim() !== "" && Number.isFinite(Number(v))).map(Number);
  if (fn === "COUNT") return String(nums.length);
  if (nums.length === 0) return "0";
  if (fn === "SUM") return String(Math.round(nums.reduce((a, b) => a + b, 0) * 1000) / 1000);
  if (fn === "AVERAGE" || fn === "AVG") return String(Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 1000) / 1000);
  if (fn === "MIN") return String(Math.min(...nums));
  if (fn === "MAX") return String(Math.max(...nums));
  if (fn === "PRODUCT") return String(Math.round(nums.reduce((a, b) => a * b, 1) * 1000) / 1000);
  if (fn === "MEDIAN") {
    const sorted = [...nums].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return String(sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2);
  }
  return "#NAME?";
}

export function evaluateCell(ref, cells, visited = new Set(), allSheets = null, sheetTag = "__cur__") {
  const key = String(ref || "").toUpperCase();
  const raw = String(cells?.[key] ?? "").trim();
  if (!raw) return "";
  if (!raw.startsWith("=")) return raw;
  const vKey = `${sheetTag}!${key}`;
  if (visited.has(vKey)) return "#CYCLE!";
  const nextVisited = new Set(visited);
  nextVisited.add(vKey);
  return evaluateFormula(raw, cells, nextVisited, allSheets);
}

export function evaluateFormula(formula, cells, visited = new Set(), allSheets = null) {
  try {
    let expr = String(formula || "").trim();
    if (expr.startsWith("=")) expr = expr.slice(1).trim();
    if (!expr) return "";

    // Whole expression is a single function call: FN(...)
    const wholeFn = /^([A-Z]+)\s*\(([\s\S]*)\)$/i.exec(expr);
    if (wholeFn) {
      // Verify parentheses match at the very end
      let depth = 0, closedEarly = false, inQ = null;
      const startIdx = expr.indexOf("(");
      for (let i = startIdx; i < expr.length; i++) {
        const ch = expr[i];
        if (inQ) { if (ch === inQ) inQ = null; continue; }
        if (ch === '"' || ch === "'") { inQ = ch; continue; }
        if (ch === "(") depth++;
        else if (ch === ")") { depth--; if (depth === 0 && i < expr.length - 1) { closedEarly = true; break; } }
      }
      if (!closedEarly && depth === 0) {
        return callFunction(wholeFn[1], wholeFn[2], cells, allSheets, visited);
      }
    }

    // Replace nested inner function calls bottom-up
    let guard = 0;
    while (/\b[A-Z]+\s*\([^()]*\)/i.test(expr) && guard < 16) {
      guard++;
      expr = expr.replace(/\b([A-Z]+)\s*\(([^()]*)\)/i, (_, fn, argStr) => {
        const res = callFunction(fn, argStr, cells, allSheets, visited);
        return Number.isFinite(Number(res)) && res !== "" ? res : `"${res}"`;
      });
    }

    // Resolve cell references (including Sheet2!B2)
    expr = expr.replace(/\b(?:([A-Za-z0-9_]+)!)?([A-Z]+\d+)\b/gi, (_, sName, r) => {
      const targetCells = getSheetCells(sName || null, cells, allSheets);
      const v = evaluateCell(r.toUpperCase(), targetCells, visited, allSheets, sName || "__cur__");
      const n = Number(v);
      return Number.isFinite(n) && v !== "" ? String(n) : `"${v}"`;
    });

    // String concatenation with &
    if (expr.includes("&") && !/^[\d\s+\-*/().^]+$/.test(expr)) {
      return expr.split("&").map((p) => p.trim().replace(/^["']|["']$/g, "")).join("");
    }

    // Support ^ exponentiation
    expr = expr.replace(/\^/g, "**");
    if (!/^[\d\s+\-*/().]+$/.test(expr)) return expr.replace(/^["']|["']$/g, "");
    const val = Function(`"use strict"; return (${expr});`)();
    if (!Number.isFinite(val)) return "#DIV/0!";
    return String(Math.round(val * 1000) / 1000);
  } catch {
    return "#ERR!";
  }
}

export function computePivotTable(cells, groupCol = "A", valueCol = "B", agg = "SUM", maxRow = 20, allSheets = null) {
  const groups = new Map();
  for (let r = 2; r <= maxRow; r++) {
    const gVal = String(evaluateCell(`${groupCol}${r}`, cells, new Set(), allSheets) || "").trim();
    if (!gVal || gVal.toLowerCase() === "total") continue;
    const rawV = evaluateCell(`${valueCol}${r}`, cells, new Set(), allSheets);
    const num = Number(rawV);
    if (!groups.has(gVal)) groups.set(gVal, []);
    if (rawV !== "" && Number.isFinite(num)) groups.get(gVal).push(num);
    else if (agg === "COUNT") groups.get(gVal).push(1);
  }
  const rows = [];
  for (const [label, nums] of groups.entries()) {
    let val = 0;
    if (agg === "COUNT") val = nums.length;
    else if (agg === "AVG") val = nums.length ? Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100 : 0;
    else val = Math.round(nums.reduce((a, b) => a + b, 0) * 100) / 100;
    rows.push({ label, count: nums.length, value: val });
  }
  rows.sort((a, b) => b.value - a.value);
  return rows;
}
