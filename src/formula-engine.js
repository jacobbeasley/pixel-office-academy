/**
 * Zero-Dependency Spreadsheet Formula Engine
 * Supports =SUM(A1:A5), =AVERAGE(...), =MIN(...), =MAX(...), =COUNT(...), =IF(A1>10,"Yes","No"),
 * cell references (A1, B2), and safe arithmetic (+, -, *, /, parentheses) with cycle detection!
 */

function colToIdx(col) {
  let n = 0;
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
  return n - 1;
}
function idxToCol(idx) {
  let s = "";
  let n = idx + 1;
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
    for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
      refs.push(`${idxToCol(c)}${r}`);
    }
  }
  return refs;
}

export function evaluateCell(ref, cells, visited = new Set()) {
  const key = String(ref || "").toUpperCase();
  const raw = String(cells?.[key] ?? "").trim();
  if (!raw) return "";
  if (!raw.startsWith("=")) return raw;
  if (visited.has(key)) return "#CYCLE!";
  const nextVisited = new Set(visited);
  nextVisited.add(key);
  return evaluateFormula(raw, cells, nextVisited);
}

export function evaluateFormula(formula, cells, visited = new Set()) {
  try {
    let expr = String(formula || "").trim();
    if (expr.startsWith("=")) expr = expr.slice(1).trim();

    // Handle =IF(cond, trueVal, falseVal)
    const ifMatch = /^IF\s*\(([^,]+),([^,]+),([^)]+)\)$/i.exec(expr);
    if (ifMatch) {
      const condRaw = resolveTokens(ifMatch[1].trim(), cells, visited);
      const cmp = /^(-?\d+(?:\.\d+)?)\s*(>=|<=|!=|<>|=|>|<)\s*(-?\d+(?:\.\d+)?)$/.exec(condRaw.trim());
      let truth = false;
      if (cmp) {
        const a = Number(cmp[1]), op = cmp[2], b = Number(cmp[3]);
        if (op === ">") truth = a > b;
        else if (op === "<") truth = a < b;
        else if (op === ">=") truth = a >= b;
        else if (op === "<=") truth = a <= b;
        else if (op === "=") truth = a === b;
        else truth = a !== b;
      }
      const chosen = (truth ? ifMatch[2] : ifMatch[3]).trim();
      return chosen.replace(/^["']|["']$/g, "");
    }

    // Handle aggregate functions: SUM, AVERAGE, MIN, MAX, COUNT
    expr = expr.replace(/\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^)]+)\)/gi, (_, fn, argStr) => {
      const nums = [];
      for (const part of argStr.split(",")) {
        const p = part.trim();
        const rangeM = /^([A-Z]+\d+)\s*:\s*([A-Z]+\d+)$/i.exec(p);
        const refs = rangeM ? expandRange(rangeM[1], rangeM[2]) : [p];
        for (const r of refs) {
          const val = /^[A-Z]+\d+$/i.test(r) ? evaluateCell(r, cells, visited) : r;
          const n = Number(val);
          if (val !== "" && Number.isFinite(n)) nums.push(n);
        }
      }
      const f = fn.toUpperCase();
      if (f === "COUNT") return String(nums.length);
      if (nums.length === 0) return "0";
      if (f === "SUM") return String(nums.reduce((a, b) => a + b, 0));
      if (f === "AVERAGE" || f === "AVG") return String(Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100);
      if (f === "MIN") return String(Math.min(...nums));
      if (f === "MAX") return String(Math.max(...nums));
      return "0";
    });

    expr = resolveTokens(expr, cells, visited);
    if (!/^[\d\s+\-*/().]+$/.test(expr)) return "#ERR!";
    const val = Function(`"use strict"; return (${expr});`)();
    if (!Number.isFinite(val)) return "#DIV/0!";
    return String(Math.round(val * 1000) / 1000);
  } catch {
    return "#ERR!";
  }
}

function resolveTokens(expr, cells, visited) {
  return expr.replace(/\b([A-Z]+\d+)\b/gi, (_, r) => {
    const v = evaluateCell(r.toUpperCase(), cells, visited);
    const n = Number(v);
    return Number.isFinite(n) && v !== "" ? String(n) : "0";
  });
}
