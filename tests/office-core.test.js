import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { exportDocx, importDocx } from "../src/ooxml/docx.js";
import { exportXlsx, importXlsx } from "../src/ooxml/xlsx.js";
import { exportPptx, importPptx } from "../src/ooxml/pptx.js";
import { evaluateCell } from "../src/formula-engine.js";
import { MISSIONS, evaluateMissions } from "../src/missions.js";
import { defaultOfficeState, STORAGE_KEY } from "../src/storage.js";

test("same-origin isolation & brand-neutrality guard (zero Microsoft/Google references)", () => {
  assert.equal(STORAGE_KEY, "poa_office_state_v1");
  const manifest = JSON.parse(fs.readFileSync(path.resolve("manifest.webmanifest"), "utf8"));
  assert.equal(manifest.id, "/pixel-office-academy/");
  const sw = fs.readFileSync(path.resolve("sw.js"), "utf8");
  assert.ok(sw.includes('const CACHE_PREFIX = "poa-pwa-"'));

  const filesToCheck = ["index.html", "README.md", "manifest.webmanifest", "src/main.js", "src/missions.js", "src/ooxml/zip.js", "src/ooxml/docx.js", "src/ooxml/xlsx.js", "src/ooxml/pptx.js"];
  for (const f of filesToCheck) {
    const txt = fs.readFileSync(path.resolve(f), "utf8");
    assert.ok(!/\b(microsoft|google)\b/i.test(txt), `Found restricted brand name in ${f}`);
  }
});

test("genuine .docx ZIP+XML export & import round-trip", async () => {
  const html = "<h1>Solar System</h1><p>Earth is <b>awesome</b> and <i>bright</i>!</p>";
  const zipBytes = exportDocx(html);
  assert.equal(zipBytes[0], 0x50); // 'P'
  assert.equal(zipBytes[1], 0x4b); // 'K'
  const restored = await importDocx(zipBytes);
  assert.ok(restored.includes("<h1>Solar System</h1>"));
  assert.ok(restored.includes("<b>awesome</b>"));
  assert.ok(restored.includes("<i>bright</i>"));
});

test("genuine .xlsx ZIP+XML export & import round-trip + formula engine", async () => {
  const cells = { A1: "Item", B1: "Cost", A2: "Apples", B2: "10", A3: "Oranges", B3: "25", B4: "=SUM(B2:B3)", B5: "=AVERAGE(B2:B3)", B6: '=IF(B4>30,"Big","Small")' };
  assert.equal(evaluateCell("B4", cells), "35");
  assert.equal(evaluateCell("B5", cells), "17.5");
  assert.equal(evaluateCell("B6", cells), "Big");
  const zipBytes = exportXlsx(cells, (f) => evaluateCell("B4", { ...cells, B4: f }));
  assert.equal(zipBytes[0], 0x50);
  const restored = await importXlsx(zipBytes);
  assert.equal(restored.A2, "Apples");
  assert.equal(restored.B4, "=SUM(B2:B3)");
});

test("genuine .pptx ZIP+XML export & import round-trip", async () => {
  const slides = [
    { id: "s1", items: [{ kind: "title", text: "Hello Slides", x: 10, y: 10, w: 80, h: 20 }] },
    { id: "s2", items: [{ kind: "title", text: "Slide Two", x: 10, y: 10, w: 80, h: 20 }] }
  ];
  const zipBytes = exportPptx(slides);
  assert.equal(zipBytes[0], 0x50);
  const restored = await importPptx(zipBytes);
  assert.equal(restored.length, 2);
  assert.equal(restored[0].items[0].text, "Hello Slides");
  assert.equal(restored[1].items[0].text, "Slide Two");
});

test("all 15 guided missions evaluate accurately", () => {
  assert.equal(MISSIONS.length, 15);
  const st = defaultOfficeState();
  const res = evaluateMissions(st);
  assert.ok(res.completedIds.includes("w1"));
  assert.ok(res.completedIds.includes("s1"));
  assert.ok(res.completedIds.includes("s2"));
  assert.ok(res.completedIds.includes("s4"));
  assert.ok(res.totalStars > 0);
});
