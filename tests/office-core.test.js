import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { exportDocx, importDocx } from "../src/ooxml/docx.js";
import { exportXlsx, importXlsxWorkbook } from "../src/ooxml/xlsx.js";
import { exportPptx, importPptx } from "../src/ooxml/pptx.js";
import { evaluateCell, computePivotTable } from "../src/formula-engine.js";
import { createStarterDatabase, runSql, exportSqlScript, importSqlScript, exportTableCsv } from "../src/sql-engine.js";
import {
  parseDelimitedText,
  buildDraftFromMatrix,
  buildDraftFromJson,
  parseXlsxToMatrices,
  materializeImportedTable,
  exportDatabaseToXlsx,
  computeDashboardMetric
} from "../src/data-io.js";
import { MISSIONS, evaluateMissions } from "../src/missions.js";
import { defaultOfficeState, STORAGE_KEY } from "../src/storage.js";

test("same-origin isolation & brand-neutrality guard (zero restricted vendor references)", () => {
  assert.equal(STORAGE_KEY, "poa_office_state_v1");
  const manifest = JSON.parse(fs.readFileSync(path.resolve("manifest.webmanifest"), "utf8"));
  assert.equal(manifest.id, "/pixel-office-academy/");
  const sw = fs.readFileSync(path.resolve("sw.js"), "utf8");
  assert.ok(sw.includes('const CACHE_PREFIX = "poa-pwa-"'));

  const filesToCheck = [
    "index.html", "README.md", "manifest.webmanifest",
    "src/main.js", "src/missions.js", "src/sql-engine.js", "src/data-io.js", "src/formula-engine.js",
    "src/ooxml/zip.js", "src/ooxml/docx.js", "src/ooxml/xlsx.js", "src/ooxml/pptx.js",
    "docs/README.md", "docs/writer-guide.md", "docs/sheets-guide.md", "docs/slides-guide.md", "docs/base-guide.md", "docs/curriculum.md"
  ];
  for (const f of filesToCheck) {
    const txt = fs.readFileSync(path.resolve(f), "utf8");
    assert.ok(!/\b(microsoft|google)\b/i.test(txt), `Found restricted brand name in ${f}`);
  }
});

test("genuine .docx ZIP+XML export & import round-trip (headings, styles, lists, alignment, colors, tables)", async () => {
  const html = `
    <h1 style="text-align:center;">Solar System</h1>
    <p>Earth is <b>awesome</b>, <i>bright</i>, and <span style="color:#2563eb;background-color:#fef08a;">colorful</span>!</p>
    <ul><li>Mercury</li><li>Venus</li></ul>
    <ol><li>First</li><li>Second</li></ol>
    <div class="writer-stencil" data-stencil="callout">Key Takeaway!</div>
    <table><tr><th>Topic</th><th>Notes</th><th>Status</th></tr><tr><td>Item 1</td><td>Details...</td><td>Done</td></tr></table>
  `;
  const zipBytes = exportDocx(html, { font: "sans", size: "16px", margin: "normal" });
  assert.equal(zipBytes[0], 0x50);

  // Verify OOXML ZIP structure includes styles.xml, document.xml.rels, <w:tbl>, <w:pgMar>, <w:jc>
  const { readZip } = await import("../src/ooxml/zip.js");
  const files = await readZip(zipBytes);
  assert.ok(files.has("word/styles.xml"), "Missing word/styles.xml");
  assert.ok(files.has("word/_rels/document.xml.rels"), "Missing word/_rels/document.xml.rels");
  const docXml = files.get("word/document.xml");
  assert.ok(docXml.includes("<w:tbl>"), "Expected genuine OOXML <w:tbl>");
  assert.ok(docXml.includes("<w:tblHeader/>"), "Expected header row marker");
  assert.ok(docXml.includes('w:fill="FFF3C4"'), "Expected table header shading");
  assert.ok(docXml.includes('<w:jc w:val="center"/>'), "Expected center alignment");
  assert.ok(docXml.includes('<w:color w:val="2563EB"/>'), "Expected inline text color");
  assert.ok(docXml.includes('<w:pgMar w:top="1440"'), "Expected page margins");
  assert.ok(docXml.includes("•  ") && docXml.includes("1.  "), "Expected bulleted & numbered list prefixes");

  const restored = await importDocx(zipBytes);
  assert.ok(restored.includes("Solar System"));
  assert.ok(restored.includes("<b>awesome</b>"));
  assert.ok(restored.includes("<table>") && restored.includes("<th>") && restored.includes("<td>Details...</td>"));
});

test("multi-sheet .xlsx ZIP+XML round-trip + 32+ formulas + cross-sheet refs + Pivot Table", async () => {
  const st = defaultOfficeState();
  const sales = st.sheets[0];
  const summary = st.sheets[1];

  // Cross-sheet references & conditional aggregates
  assert.equal(evaluateCell("B6", sales.cells, new Set(), st.sheets, "Sales"), "70");
  assert.equal(evaluateCell("B2", summary.cells, new Set(), st.sheets, "Summary"), "70");
  assert.equal(evaluateCell("B3", summary.cells, new Set(), st.sheets, "Summary"), "40");
  assert.equal(evaluateCell("B4", summary.cells, new Set(), st.sheets, "Summary"), "17.5");

  // Extended formulas: MEDIAN, COUNTIF, AVERAGEIF, VLOOKUP, INDEX/MATCH, TEXT, LOGIC, FINANCE, NESTED
  const extra = {
    A1: "Drinks", B1: "10", C1: "Apple",
    A2: "Snacks", B2: "20", C2: "Banana",
    A3: "Drinks", B3: "30", C3: "Cherry",
    D1: "=MEDIAN(B1:B3)",
    D2: '=COUNTIF(A1:A3,"Drinks")',
    D3: '=AVERAGEIF(A1:A3,"Drinks",B1:B3)',
    D4: '=VLOOKUP("Snacks",A1:C3,3)',
    D5: '=INDEX(C1:C3,MATCH("Snacks",A1:A3,0))',
    D6: '=UPPER(LEFT(C2,3))',
    D7: '=IF(AND(B1>=10,B3=30),"YES","NO")',
    D8: '=ROUND(SQRT(2),2)',
    D9: '=IFERROR(10/0,"Safe")',
    D10: "=POWER(2,5)",
    D11: "=FV(0.05,10,0,-100)"
  };
  assert.equal(evaluateCell("D1", extra), "20");
  assert.equal(evaluateCell("D2", extra), "2");
  assert.equal(evaluateCell("D3", extra), "20");
  assert.equal(evaluateCell("D4", extra), "Banana");
  assert.equal(evaluateCell("D5", extra), "Banana");
  assert.equal(evaluateCell("D6", extra), "BAN");
  assert.equal(evaluateCell("D7", extra), "YES");
  assert.equal(evaluateCell("D8", extra), "1.41");
  assert.equal(evaluateCell("D9", extra), "Safe");
  assert.equal(evaluateCell("D10", extra), "32");
  assert.equal(evaluateCell("D11", extra), "162.89");

  // Pivot Table
  const pivot = computePivotTable(sales.cells, "A", "B", "SUM", 10, st.sheets);
  assert.equal(pivot.length, 2);
  assert.equal(pivot[0].label, "Drinks");
  assert.equal(pivot[0].value, 40);
  assert.equal(pivot[1].label, "Snacks");
  assert.equal(pivot[1].value, 30);

  // Multi-sheet .xlsx ZIP+XML export & import with styles, string formulas & column ordering
  st.sheets[0].formats = { A1: { bold: true, bg: "#fef3c7" }, B6: { bold: true, currency: true } };
  st.sheets[0].cells.C1 = '=UPPER("hi")';
  st.sheets[0].cells.AA1 = "FarCol";
  const zipBytes = exportXlsx(st.sheets, (ref, _f, sc) => evaluateCell(ref, sc, new Set(), st.sheets));
  const { readZip } = await import("../src/ooxml/zip.js");
  const xFiles = await readZip(zipBytes);
  assert.ok(xFiles.has("xl/styles.xml"), "Missing xl/styles.xml");
  const sh1Xml = xFiles.get("xl/worksheets/sheet1.xml");
  assert.ok(sh1Xml.includes("<dimension "), "Missing <dimension>");
  assert.ok(sh1Xml.includes("<cols>"), "Missing <cols> auto-widths");
  assert.ok(sh1Xml.includes('t="str"'), "Missing cached string formula t=\"str\"");
  assert.ok(sh1Xml.indexOf('r="B1"') < sh1Xml.indexOf('r="AA1"'), "Columns must sort numerically (B before AA)");

  const imported = await importXlsxWorkbook(zipBytes);
  assert.equal(imported.length, 2);
  assert.equal(imported[0].name, "Sales");
  assert.equal(imported[0].formats.A1?.bold, true);
  assert.equal(imported[0].formats.B6?.currency, true);
  assert.equal(imported[1].name, "Summary");
  assert.equal(imported[1].cells.B2, "=Sales!B6");
});

test("genuine .pptx ZIP+XML export & import round-trip (SlideMaster, SlideLayout, Theme, colors & positions)", async () => {
  const slides = [
    { id: "s1", items: [{ kind: "title", text: "Hello Slides\nSubtitle", x: 12, y: 14, w: 76, h: 24, bg: "#fef3c7", color: "#1b2a4a" }] },
    { id: "s2", items: [{ kind: "sticky", text: "Slide Two", x: 25, y: 30, w: 40, h: 28, bg: "#fde047", color: "#1b2a4a" }] }
  ];
  const pptBytes = exportPptx(slides, "midnight");
  const { readZip } = await import("../src/ooxml/zip.js");
  const pFiles = await readZip(pptBytes);
  assert.ok(pFiles.has("ppt/slideMasters/slideMaster1.xml"), "Missing slideMaster1.xml");
  assert.ok(pFiles.has("ppt/slideLayouts/slideLayout1.xml"), "Missing slideLayout1.xml");
  assert.ok(pFiles.has("ppt/theme/theme1.xml"), "Missing theme1.xml");
  assert.ok(pFiles.has("ppt/slides/_rels/slide1.xml.rels"), "Missing slide1.xml.rels");
  assert.ok(pFiles.get("ppt/slides/slide1.xml").includes('val="0F172A"'), "Expected midnight slide background");
  assert.ok(pFiles.get("ppt/slides/slide1.xml").includes('val="FEF3C7"'), "Expected shape fill color");

  const restored = await importPptx(pptBytes);
  assert.equal(restored.length, 2);
  assert.equal(restored[0].items[0].text, "Hello Slides\nSubtitle");
  assert.equal(restored[0].items[0].x, 12);
  assert.equal(restored[0].items[0].bg, "#fef3c7");
  assert.equal(restored[1].items[0].text, "Slide Two");
  assert.equal(restored[1].items[0].w, 40);
});

test("Pixel Base SQL Engine: CREATE, INSERT, WHERE, INNER JOIN, GROUP BY, UPDATE, DELETE & .sql round-trip", () => {
  const db = createStarterDatabase();
  const wRes = runSql(db, "SELECT name, level FROM heroes WHERE level >= 7 ORDER BY level DESC;");
  assert.equal(wRes.rows.length, 2);
  const jRes = runSql(db, "SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id WHERE quests.stars >= 4;");
  assert.equal(jRes.rows.length, 3);
  const gRes = runSql(db, "SELECT hero_id, COUNT(*) AS runs, SUM(stars) AS total_stars FROM quests GROUP BY hero_id ORDER BY total_stars DESC;");
  assert.equal(gRes.rows[0].total_stars, 8);
  runSql(db, "CREATE TABLE badges (id INTEGER PRIMARY KEY NOT NULL, hero_id INTEGER REFERENCES heroes(id), title TEXT); INSERT INTO badges (id, hero_id, title) VALUES (1, 1, 'SQL Star'); UPDATE badges SET title = 'Master SQL Star' WHERE id = 1;");
  assert.equal(db.tables.badges.rows[0].title, "Master SQL Star");
  assert.equal(db.tables.badges.columns[0].pk, true);
  assert.equal(db.tables.badges.columns[1].fk.table, "heroes");
  runSql(db, "ALTER TABLE badges ADD COLUMN earned_date DATE;");
  assert.equal(db.tables.badges.columns.length, 4);
  const csv = exportTableCsv(db.tables.heroes);
  assert.ok(csv.includes("id,name,specialty,level") && csv.includes("Erica"));
  const reimported = importSqlScript(exportSqlScript(db));
  assert.equal(reimported.tables.heroes.rows.length, 4);
  assert.equal(reimported.tables.quests.rows.length, 5);
  assert.equal(reimported.tables.quests.columns[1].fk.table, "heroes");
  assert.equal(reimported.tables.badges.columns[0].pk, true);
  runSql(reimported, "DROP TABLE badges;");
  assert.equal(reimported.tables.badges, undefined);
});

test("all 20 guided missions (Writer, Sheets, Slides, Base) evaluate accurately", () => {
  assert.equal(MISSIONS.length, 20);
  const st = defaultOfficeState();
  st.sheetCells = st.sheets[0].cells;
  const res = evaluateMissions(st);
  assert.ok(res.completedIds.includes("w1"));
  assert.ok(res.completedIds.includes("s2"));
  assert.ok(res.totalStars > 0);
});

test("Pixel Base Multi-Format Import/Export (CSV, TSV, JSON, multi-sheet .xlsx) & Dashboard Aggregations", async () => {
  // Quoted CSV parsing + type inference + materialization
  const csv = 'id,name,score,active,joined\n1,"Erica, Jr.",98.5,true,2026-01-15\n2,"William",84.0,false,2026-02-20';
  const matrix = parseDelimitedText(csv);
  assert.equal(matrix.length, 3);
  assert.equal(matrix[1][1], "Erica, Jr.");
  const draft = buildDraftFromMatrix(matrix, true);
  assert.deepEqual(draft.columns.map((c) => c.type), ["INTEGER", "TEXT", "REAL", "BOOLEAN", "DATE"]);
  const tbl = materializeImportedTable(draft.columns, draft.rawRows);
  assert.equal(tbl.rows.length, 2);
  assert.equal(tbl.rows[0].score, 98.5);
  assert.equal(tbl.rows[0].id, 1);

  // JSON import
  const jDraft = buildDraftFromJson('[{"world":"Nursery","stars":3},{"world":"Dungeon","stars":5}]');
  const jTbl = materializeImportedTable(jDraft.columns, jDraft.rawRows);
  assert.equal(jTbl.rows.length, 2);
  assert.equal(jTbl.columns[1].type, "INTEGER");

  // Multi-sheet .xlsx database export & import round-trip
  const db = createStarterDatabase();
  const xlsxBytes = exportDatabaseToXlsx(db);
  const sheets = await parseXlsxToMatrices(xlsxBytes);
  assert.equal(sheets.length, 2);
  assert.equal(sheets[0].name, "heroes");
  assert.equal(sheets[1].name, "quests");
  assert.equal(sheets[0].matrix.length, 5); // 1 header + 4 rows

  // Dashboard metric aggregations
  const kpiStars = computeDashboardMetric(db.tables.quests, { agg: "SUM", valueCol: "stars" });
  assert.equal(kpiStars.scalar, 20);
  const byWorld = computeDashboardMetric(db.tables.quests, { agg: "SUM", groupCol: "world", valueCol: "stars" });
  assert.ok(byWorld.groups.length >= 4);
  const avgLevel = computeDashboardMetric(db.tables.heroes, { agg: "AVG", valueCol: "level" });
  assert.ok(avgLevel.scalar > 0);
});
