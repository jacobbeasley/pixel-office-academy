import { createZip, readZip } from "./zip.js";

function xmlEsc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function xmlUnesc(s) {
  return String(s ?? "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
}

/**
 * Exports a cells map ({ A1: "Item", B1: "Cost", B5: "=SUM(B2:B4)" }) into an open-standard .xlsx file!
 */
export function exportXlsx(cells, evalFn = (v) => v) {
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
            const evaluated = evalFn(raw);
            const num = Number(evaluated);
            const vTag = Number.isFinite(num) ? `<v>${num}</v>` : "";
            return `<c r="${ref}"><f>${xmlEsc(raw.slice(1))}</f>${vTag}</c>`;
          }
          const num = Number(raw);
          if (raw !== "" && Number.isFinite(num)) {
            return `<c r="${ref}"><v>${num}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"><is><t>${xmlEsc(raw)}</t></is></c>`;
        })
        .join("");
      return `<row r="${r}">${cellsXml}</row>`;
    })
    .join("");

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;

  const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`;

  const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;

  return createZip([
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: rels },
    { name: "xl/_rels/workbook.xml.rels", data: wbRels },
    { name: "xl/workbook.xml", data: workbook },
    { name: "xl/worksheets/sheet1.xml", data: sheet1 }
  ]);
}

/**
 * Imports an open-standard .xlsx file (including sharedStrings, inlineStr, numbers & formulas!)
 */
export async function importXlsx(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const sheetXml = files.get("xl/worksheets/sheet1.xml");
  if (!sheetXml) throw new Error("Not a valid .xlsx file (missing xl/worksheets/sheet1.xml)");

  const shared = [];
  const ssXml = files.get("xl/sharedStrings.xml");
  if (ssXml) {
    const sis = ssXml.match(/<si[\s>][\s\S]*?<\/si>/g) || [];
    for (const si of sis) {
      const ts = si.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || [];
      shared.push(ts.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join(""));
    }
  }

  const cells = {};
  const cMatches = sheetXml.match(/<c\s+[^>]*>[\s\S]*?<\/c>/g) || [];
  for (const cXml of cMatches) {
    const refM = /r="([A-Z]+\d+)"/i.exec(cXml);
    if (!refM) continue;
    const ref = refM[1].toUpperCase();
    const fM = /<f[^>]*>([\s\S]*?)<\/f>/.exec(cXml);
    if (fM) {
      cells[ref] = `=${xmlUnesc(fM[1])}`;
      continue;
    }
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
