import { createZip, readZip } from "./zip.js";

function xmlEsc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function xmlUnesc(s) {
  return String(s ?? "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
}

function buildSheetXml(cells, evalFn) {
  const byRow = new Map();
  for (const [ref, raw] of Object.entries(cells || {})) {
    const val = String(raw ?? "").trim();
    if (!val) continue;
    const m = /^([A-Z]+)(\d+)$/i.exec(ref);
    if (!m) continue;
    const r = Number(m[2]);
    if (!byRow.has(r)) byRow.set(r, []);
    byRow.get(r).push({ ref: ref.toUpperCase(), col: m[1].toUpperCase(), raw: val });
  }
  const rowsXml = Array.from(byRow.keys())
    .sort((a, b) => a - b)
    .map((r) => {
      const cols = byRow.get(r).sort((a, b) => a.col.localeCompare(b.col));
      const cellsXml = cols
        .map(({ ref, raw }) => {
          if (raw.startsWith("=")) {
            const evaluated = evalFn ? evalFn(ref, raw) : "";
            const num = Number(evaluated);
            const vTag = evaluated !== "" && Number.isFinite(num) ? `<v>${num}</v>` : "";
            return `<c r="${ref}"><f>${xmlEsc(raw.slice(1))}</f>${vTag}</c>`;
          }
          const num = Number(raw);
          if (raw !== "" && Number.isFinite(num)) return `<c r="${ref}"><v>${num}</v></c>`;
          return `<c r="${ref}" t="inlineStr"><is><t>${xmlEsc(raw)}</t></is></c>`;
        })
        .join("");
      return `<row r="${r}">${cellsXml}</row>`;
    })
    .join("");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
}

/**
 * Exports single-sheet ({ A1: ... }) OR multi-sheet ([{ name: "Sheet1", cells: {...} }, ...])
 * into a genuine open-standard .xlsx ZIP+XML workbook!
 */
export function exportXlsx(sheetsOrCells, evalFn = null) {
  const sheets = Array.isArray(sheetsOrCells)
    ? sheetsOrCells
    : [{ name: "Sheet1", cells: sheetsOrCells || {} }];

  const files = [];
  const overrides = [];
  const wbRels = [];
  const sheetTags = [];

  sheets.forEach((sh, idx) => {
    const n = idx + 1;
    const safeName = String(sh.name || `Sheet${n}`).slice(0, 31);
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    wbRels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/>`);
    sheetTags.push(`<sheet name="${xmlEsc(safeName)}" sheetId="${n}" r:id="rId${n}"/>`);
    files.push({
      name: `xl/worksheets/sheet${n}.xml`,
      data: buildSheetXml(sh.cells, evalFn ? (ref, f) => evalFn(ref, f, sh.cells) : null)
    });
  });

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  ${overrides.join("\n  ")}
</Types>`
  });
  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  });
  files.push({
    name: "xl/_rels/workbook.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels.join("\n  ")}
</Relationships>`
  });
  files.push({
    name: "xl/workbook.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${sheetTags.join("")}</sheets>
</workbook>`
  });

  return createZip(files);
}

function parseSheetXml(sheetXml, shared) {
  const cells = {};
  const cMatches = sheetXml.match(/<c\s+[^>]*>[\s\S]*?<\/c>/g) || [];
  for (const cXml of cMatches) {
    const refM = /r="([A-Z]+\d+)"/i.exec(cXml);
    if (!refM) continue;
    const ref = refM[1].toUpperCase();
    const fM = /<f[^>]*>([\s\S]*?)<\/f>/.exec(cXml);
    if (fM) { cells[ref] = `=${xmlUnesc(fM[1])}`; continue; }
    const typeM = /t="([^"]+)"/.exec(cXml);
    const t = typeM ? typeM[1] : "";
    if (t === "inlineStr") {
      const tM = /<t[^>]*>([\s\S]*?)<\/t>/.exec(cXml);
      if (tM) cells[ref] = xmlUnesc(tM[1]);
    } else if (t === "s") {
      const vM = /<v>(\d+)<\/v>/.exec(cXml);
      if (vM && shared[Number(vM[1])] !== undefined) cells[ref] = shared[Number(vM[1])];
    } else {
      const vM = /<v>([\s\S]*?)<\/v>/.exec(cXml);
      if (vM) cells[ref] = xmlUnesc(vM[1]);
    }
  }
  return cells;
}

/**
 * Imports all sheets from an open-standard .xlsx workbook!
 * Returns Array<{ name: string, cells: Record<string, string> }>
 */
export async function importXlsxWorkbook(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const shared = [];
  const ssXml = files.get("xl/sharedStrings.xml");
  if (ssXml) {
    const sis = ssXml.match(/<si[\s>][\s\S]*?<\/si>/g) || [];
    for (const si of sis) {
      const ts = si.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || [];
      shared.push(ts.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join(""));
    }
  }

  const wbXml = files.get("xl/workbook.xml") || "";
  const sheetNames = [];
  const sRe = /<sheet[^>]*name="([^"]+)"/gi;
  let sm;
  while ((sm = sRe.exec(wbXml)) !== null) sheetNames.push(xmlUnesc(sm[1]));

  const sheetPaths = Array.from(files.keys())
    .filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
    .sort((a, b) => Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0]));

  if (sheetPaths.length === 0) throw new Error("Not a valid .xlsx file (no worksheets found)");
  return sheetPaths.map((p, idx) => ({
    name: sheetNames[idx] || `Sheet${idx + 1}`,
    cells: parseSheetXml(files.get(p), shared),
    formats: {}
  }));
}

export async function importXlsx(arrayBuffer) {
  const sheets = await importXlsxWorkbook(arrayBuffer);
  return sheets[0].cells;
}
