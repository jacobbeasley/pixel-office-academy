/**
 * Zero-Dependency Offline Relational SQL Engine + Open .sql Script Exporter/Importer
 * Supports CREATE TABLE, INSERT INTO, SELECT, WHERE, INNER JOIN, GROUP BY (COUNT/SUM/AVG/MIN/MAX),
 * ORDER BY, LIMIT, UPDATE, DELETE — plus optional on-demand Pyodide sqlite3 execution!
 */

export function createStarterDatabase() {
  return {
    tables: {
      heroes: {
        columns: [
          { name: "id", type: "INTEGER", pk: true, notNull: true },
          { name: "name", type: "TEXT", notNull: true },
          { name: "specialty", type: "TEXT" },
          { name: "level", type: "INTEGER" }
        ],
        rows: [
          { id: 1, name: "Erica", specialty: "Speed Typing", level: 7 },
          { id: 2, name: "June", specialty: "Lab Science", level: 6 },
          { id: 3, name: "William", specialty: "Mental Math", level: 5 },
          { id: 4, name: "Jacob", specialty: "Block Coding", level: 8 }
        ]
      },
      quests: {
        columns: [
          { name: "id", type: "INTEGER", pk: true, notNull: true },
          { name: "hero_id", type: "INTEGER", notNull: true, fk: { table: "heroes", column: "id" } },
          { name: "world", type: "TEXT", notNull: true },
          { name: "stars", type: "INTEGER" }
        ],
        rows: [
          { id: 101, hero_id: 1, world: "Nursery Maze", stars: 3 },
          { id: 102, hero_id: 1, world: "Vampire Dungeon", stars: 5 },
          { id: 103, hero_id: 2, world: "Kitchen Lab", stars: 4 },
          { id: 104, hero_id: 3, world: "Coin Corner", stars: 3 },
          { id: 105, hero_id: 4, world: "Function Forge", stars: 5 }
        ]
      }
    }
  };
}

function parseValue(raw) {
  const s = String(raw ?? "").trim();
  if (/^NULL$/i.test(s)) return null;
  if ((s.startsWith("'") && s.endsWith("'")) || (s.startsWith('"') && s.endsWith('"'))) {
    return s.slice(1, -1).replace(/''/g, "'");
  }
  const n = Number(s);
  return s !== "" && Number.isFinite(n) ? n : s;
}

function splitCsvArgs(str) {
  const out = [];
  let cur = "", inQ = null;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (inQ) {
      if (ch === inQ && str[i + 1] === inQ) { cur += ch; i++; }
      else if (ch === inQ) { inQ = null; cur += ch; }
      else cur += ch;
    } else if (ch === "'" || ch === '"') {
      inQ = ch;
      cur += ch;
    } else if (ch === ",") {
      out.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur.trim() !== "") out.push(cur.trim());
  return out;
}

function resolveField(row, field) {
  const key = field.trim();
  if (key in row) return row[key];
  const short = key.includes(".") ? key.split(".").pop() : key;
  if (short in row) return row[short];
  const lower = short.toLowerCase();
  const found = Object.keys(row).find((k) => k.toLowerCase() === lower || k.toLowerCase().endsWith("." + lower));
  return found ? row[found] : undefined;
}

function evalWhere(row, whereClause) {
  if (!whereClause || !whereClause.trim()) return true;
  const orParts = whereClause.split(/\s+OR\s+/i);
  return orParts.some((orPart) => {
    const andParts = orPart.split(/\s+AND\s+/i);
    return andParts.every((cond) => {
      const m = /^([a-zA-Z0-9_.]+)\s*(>=|<=|!=|<>|=|>|<|LIKE)\s*(.+)$/i.exec(cond.trim());
      if (!m) return true;
      const lhs = resolveField(row, m[1]);
      const op = m[2].toUpperCase();
      const rhs = parseValue(m[3]);
      if (op === "LIKE") {
        const rx = new RegExp("^" + String(rhs).replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/%/g, ".*").replace(/_/g, ".") + "$", "i");
        return rx.test(String(lhs ?? ""));
      }
      if (op === "=") return String(lhs) === String(rhs) || Number(lhs) === Number(rhs);
      if (op === "!=" || op === "<>") return String(lhs) !== String(rhs);
      const ln = Number(lhs), rn = Number(rhs);
      if (op === ">") return ln > rn;
      if (op === "<") return ln < rn;
      if (op === ">=") return ln >= rn;
      if (op === "<=") return ln <= rn;
      return true;
    });
  });
}

export function runSql(db, sqlText) {
  const statements = String(sqlText || "")
    .replace(/^--.*$/gm, "")
    .split(";")
    .map((s) => s.trim())
    .filter(Boolean);
  if (statements.length === 0) return { columns: [], rows: [], message: "Enter a SQL statement to run!" };

  let lastResult = { columns: [], rows: [], message: "OK" };
  for (const stmt of statements) {
    lastResult = runSingleStatement(db, stmt);
  }
  return lastResult;
}

function parseColumnDef(def) {
  const parts = def.trim().split(/\s+/);
  const col = { name: parts[0], type: (parts[1] || "TEXT").toUpperCase() };
  if (/\bPRIMARY\s+KEY\b/i.test(def)) col.pk = true;
  if (/\bNOT\s+NULL\b/i.test(def)) col.notNull = true;
  const fkM = /\bREFERENCES\s+([a-zA-Z_][a-zA-Z0-9_]*)\s*\(\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*\)/i.exec(def);
  if (fkM) col.fk = { table: fkM[1].toLowerCase(), column: fkM[2] };
  return col;
}

function runSingleStatement(db, stmt) {
  // DROP TABLE [IF EXISTS] name
  const dropM = /^DROP\s+TABLE\s+(?:IF\s+EXISTS\s+)?([a-zA-Z_][a-zA-Z0-9_]*)$/i.exec(stmt);
  if (dropM) {
    const tName = dropM[1].toLowerCase();
    delete db.tables[tName];
    return { columns: [], rows: [], message: `Dropped table "${tName}".` };
  }

  // ALTER TABLE name ADD COLUMN colDef
  const alterAddM = /^ALTER\s+TABLE\s+([a-zA-Z_][a-zA-Z0-9_]*)\s+ADD\s+(?:COLUMN\s+)?([\s\S]+)$/i.exec(stmt);
  if (alterAddM) {
    const tName = alterAddM[1].toLowerCase();
    const tbl = db.tables[tName];
    if (!tbl) throw new Error(`Table "${tName}" does not exist.`);
    const col = parseColumnDef(alterAddM[2]);
    if (!tbl.columns.some((c) => c.name.toLowerCase() === col.name.toLowerCase())) {
      tbl.columns.push(col);
      tbl.rows.forEach((r) => { r[col.name] = null; });
    }
    return { columns: [], rows: [], message: `Added column "${col.name}" (${col.type}) to "${tName}".` };
  }

  // CREATE TABLE name (col1 TYPE [PRIMARY KEY] [NOT NULL] [REFERENCES t(c)], ...)
  const createM = /^CREATE\s+TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?([a-zA-Z_][a-zA-Z0-9_]*)\s*\(([\s\S]+)\)$/i.exec(stmt);
  if (createM) {
    const tName = createM[1].toLowerCase();
    const cols = splitCsvArgs(createM[2]).map(parseColumnDef);
    if (!db.tables[tName]) db.tables[tName] = { columns: cols, rows: [] };
    return { columns: [], rows: [], message: `Created table "${tName}" (${cols.length} columns).` };
  }

  // INSERT INTO name (c1, c2) VALUES (v1, v2)
  const insM = /^INSERT\s+INTO\s+([a-zA-Z_][a-zA-Z0-9_]*)\s*(?:\(([^)]+)\))?\s*VALUES\s*\(([\s\S]+)\)$/i.exec(stmt);
  if (insM) {
    const tName = insM[1].toLowerCase();
    const tbl = db.tables[tName];
    if (!tbl) throw new Error(`Table "${tName}" does not exist.`);
    const colNames = insM[2] ? splitCsvArgs(insM[2]) : tbl.columns.map((c) => c.name);
    const vals = splitCsvArgs(insM[3]).map(parseValue);
    const row = {};
    tbl.columns.forEach((c) => { row[c.name] = null; });
    colNames.forEach((c, i) => { row[c.trim()] = vals[i] ?? null; });
    tbl.rows.push(row);
    return { columns: tbl.columns.map((c) => c.name), rows: [row], message: `Inserted 1 row into "${tName}".` };
  }

  // UPDATE name SET col=val WHERE cond
  const updM = /^UPDATE\s+([a-zA-Z_][a-zA-Z0-9_]*)\s+SET\s+([\s\S]+?)(?:\s+WHERE\s+([\s\S]+))?$/i.exec(stmt);
  if (updM) {
    const tName = updM[1].toLowerCase();
    const tbl = db.tables[tName];
    if (!tbl) throw new Error(`Table "${tName}" does not exist.`);
    const assigns = splitCsvArgs(updM[2]).map((a) => {
      const idx = a.indexOf("=");
      return [a.slice(0, idx).trim(), parseValue(a.slice(idx + 1))];
    });
    let count = 0;
    for (const r of tbl.rows) {
      if (evalWhere(r, updM[3])) {
        assigns.forEach(([k, v]) => { r[k] = v; });
        count++;
      }
    }
    return { columns: [], rows: [], message: `Updated ${count} row(s) in "${tName}".` };
  }

  // DELETE FROM name WHERE cond
  const delM = /^DELETE\s+FROM\s+([a-zA-Z_][a-zA-Z0-9_]*)(?:\s+WHERE\s+([\s\S]+))?$/i.exec(stmt);
  if (delM) {
    const tName = delM[1].toLowerCase();
    const tbl = db.tables[tName];
    if (!tbl) throw new Error(`Table "${tName}" does not exist.`);
    const before = tbl.rows.length;
    tbl.rows = tbl.rows.filter((r) => !evalWhere(r, delM[2]));
    return { columns: [], rows: [], message: `Deleted ${before - tbl.rows.length} row(s) from "${tName}".` };
  }

  // SELECT cols FROM t1 [INNER JOIN t2 ON a=b] [WHERE ...] [GROUP BY ...] [ORDER BY ...] [LIMIT n]
  const selM = /^SELECT\s+([\s\S]+?)\s+FROM\s+([a-zA-Z_][a-zA-Z0-9_]*)(?:\s+(?:INNER\s+)?JOIN\s+([a-zA-Z_][a-zA-Z0-9_]*)\s+ON\s+([a-zA-Z0-9_.]+)\s*=\s*([a-zA-Z0-9_.]+))?(?:\s+WHERE\s+([\s\S]+?))?(?:\s+GROUP\s+BY\s+([a-zA-Z0-9_.]+))?(?:\s+ORDER\s+BY\s+([a-zA-Z0-9_.()]+)(?:\s+(ASC|DESC))?)?(?:\s+LIMIT\s+(\d+))?$/i.exec(stmt);
  if (!selM) throw new Error("Unsupported SQL syntax. Try SELECT, INSERT, UPDATE, DELETE, or CREATE TABLE!");

  const [, rawCols, t1NameRaw, t2NameRaw, joinL, joinR, whereClause, groupCol, orderCol, orderDir, limitRaw] = selM;
  const t1Name = t1NameRaw.toLowerCase();
  const t1 = db.tables[t1Name];
  if (!t1) throw new Error(`Table "${t1Name}" not found.`);

  let working = t1.rows.map((r) => {
    const obj = { ...r };
    for (const [k, v] of Object.entries(r)) obj[`${t1Name}.${k}`] = v;
    return obj;
  });

  if (t2NameRaw) {
    const t2Name = t2NameRaw.toLowerCase();
    const t2 = db.tables[t2Name];
    if (!t2) throw new Error(`Joined table "${t2Name}" not found.`);
    const joined = [];
    for (const r1 of working) {
      for (const r2 of t2.rows) {
        const merged = { ...r1 };
        for (const [k, v] of Object.entries(r2)) {
          merged[`${t2Name}.${k}`] = v;
          if (!(k in merged)) merged[k] = v;
        }
        const lv = resolveField(merged, joinL);
        const rv = resolveField(merged, joinR);
        if (lv !== undefined && String(lv) === String(rv)) joined.push(merged);
      }
    }
    working = joined;
  }

  working = working.filter((r) => evalWhere(r, whereClause));

  const colSpecs = rawCols.trim() === "*"
    ? (t2NameRaw ? [...t1.columns.map((c) => `${t1Name}.${c.name}`), ...db.tables[t2NameRaw.toLowerCase()].columns.map((c) => `${t2NameRaw.toLowerCase()}.${c.name}`)] : t1.columns.map((c) => c.name))
    : splitCsvArgs(rawCols);

  const hasAgg = colSpecs.some((c) => /\b(COUNT|SUM|AVG|MIN|MAX)\s*\(/i.test(c));
  let outRows = [];
  let outCols = [];

  if (groupCol || hasAgg) {
    const groups = new Map();
    for (const r of working) {
      const gKey = groupCol ? String(resolveField(r, groupCol) ?? "") : "__all__";
      if (!groups.has(gKey)) groups.set(gKey, []);
      groups.get(gKey).push(r);
    }
    for (const [, grpRows] of groups.entries()) {
      const rowOut = {};
      for (const spec of colSpecs) {
        const asM = /^([\s\S]+?)\s+AS\s+([a-zA-Z_][a-zA-Z0-9_]*)$/i.exec(spec.trim());
        const expr = asM ? asM[1].trim() : spec.trim();
        const label = asM ? asM[2].trim() : expr;
        const aggM = /^(COUNT|SUM|AVG|MIN|MAX)\s*\(([^)]+)\)$/i.exec(expr);
        if (aggM) {
          const fn = aggM[1].toUpperCase(), fld = aggM[2].trim();
          if (fn === "COUNT") rowOut[label] = grpRows.length;
          else {
            const nums = grpRows.map((x) => Number(resolveField(x, fld))).filter((n) => Number.isFinite(n));
            if (fn === "SUM") rowOut[label] = nums.reduce((a, b) => a + b, 0);
            else if (fn === "AVG") rowOut[label] = nums.length ? Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100 : 0;
            else if (fn === "MIN") rowOut[label] = nums.length ? Math.min(...nums) : 0;
            else if (fn === "MAX") rowOut[label] = nums.length ? Math.max(...nums) : 0;
          }
        } else {
          rowOut[label] = resolveField(grpRows[0], expr);
        }
      }
      outRows.push(rowOut);
    }
    outCols = outRows.length ? Object.keys(outRows[0]) : colSpecs;
  } else {
    outRows = working.map((r) => {
      const rowOut = {};
      for (const spec of colSpecs) {
        const asM = /^([\s\S]+?)\s+AS\s+([a-zA-Z_][a-zA-Z0-9_]*)$/i.exec(spec.trim());
        const expr = asM ? asM[1].trim() : spec.trim();
        const label = asM ? asM[2].trim() : expr;
        rowOut[label] = resolveField(r, expr);
      }
      return rowOut;
    });
    outCols = colSpecs.map((spec) => {
      const asM = /^([\s\S]+?)\s+AS\s+([a-zA-Z_][a-zA-Z0-9_]*)$/i.exec(spec.trim());
      return asM ? asM[2].trim() : spec.trim();
    });
  }

  if (orderCol) {
    const dir = (orderDir || "ASC").toUpperCase() === "DESC" ? -1 : 1;
    outRows.sort((a, b) => {
      const av = resolveField(a, orderCol), bv = resolveField(b, orderCol);
      const an = Number(av), bn = Number(bv);
      if (Number.isFinite(an) && Number.isFinite(bn)) return (an - bn) * dir;
      return String(av ?? "").localeCompare(String(bv ?? "")) * dir;
    });
  }
  if (limitRaw) outRows = outRows.slice(0, Number(limitRaw));

  return { columns: outCols, rows: outRows, message: `Returned ${outRows.length} row(s).` };
}

export function exportSqlScript(db) {
  const lines = ["-- Pixel Base Open SQL Database Export"];
  for (const [tName, tbl] of Object.entries(db.tables || {})) {
    const colsDef = tbl.columns.map((c) => {
      let s = `${c.name} ${c.type}`;
      if (c.pk) s += " PRIMARY KEY";
      if (c.notNull) s += " NOT NULL";
      if (c.fk?.table && c.fk?.column) s += ` REFERENCES ${c.fk.table}(${c.fk.column})`;
      return s;
    }).join(", ");
    lines.push(`CREATE TABLE ${tName} (${colsDef});`);
    for (const r of tbl.rows) {
      const vals = tbl.columns.map((c) => {
        const v = r[c.name];
        if (v === null || v === undefined) return "NULL";
        if (typeof v === "number") return String(v);
        return `'${String(v).replace(/'/g, "''")}'`;
      });
      lines.push(`INSERT INTO ${tName} (${tbl.columns.map((c) => c.name).join(", ")}) VALUES (${vals.join(", ")});`);
    }
    lines.push("");
  }
  return lines.join("\n");
}

export function exportTableCsv(tbl) {
  const escCsv = (v) => {
    const s = v === null || v === undefined ? "" : String(v);
    return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const header = tbl.columns.map((c) => escCsv(c.name)).join(",");
  const rows = (tbl.rows || []).map((r) => tbl.columns.map((c) => escCsv(r[c.name])).join(","));
  return [header, ...rows].join("\n");
}

export function importSqlScript(sqlText) {
  const db = { tables: {} };
  runSql(db, sqlText);
  return db;
}
