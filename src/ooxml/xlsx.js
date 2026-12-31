import { createZip, readZip } from "./zip.js";

function xmlEsc(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function xmlUnesc(s) {
  return String(s ?? "")
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, "&");
}

function colToIndex(colLetters) {
  let n = 0;
  for (const ch of String(colLetters || "").toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n;
}

function indexToCol(n) {
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function sanitizeSheetName(raw, fallback) {
  const cleaned = String(raw || fallback)
    .replace(/[\[\]:*?\/\\]/g, "_")
    .trim()
    .slice(0, 31);
  return cleaned || fallback;
}

/**
 * Style index mapping matching xl/styles.xml cellXfs:
 * 0: Normal (Calibri 11pt)
 * 1: Bold
 * 2: Currency ($#,##0.00)
 * 3: Bold + Currency
 * 4: Percent (0.0%)
 * 5: Bold + Percent
 * 6: Fill (#FEF3C7)
 * 7: Bold + Fill (#FEF3C7)
 * 8: Currency + Fill
 * 9: Percent + Fill
 */
function styleIndexForFormat(fmt) {
  if (!fmt) return 0;
  const b = Boolean(fmt.bold);
  const c = Boolean(fmt.currency);
  const p = Boolean(fmt.percent);
  const f = Boolean(fmt.bg);
  if (f && c) return 8;
  if (f && p) return 9;
  if (f && b) return 7;
  if (f) return 6;
  if (c && b) return 3;
  if (c) return 2;
  if (p && b) return 5;
  if (p) return 4;
  if (b) return 1;
  return 0;
}

function formatFromStyleIndex(sIdx) {
  const out = {};
  if ([1, 3, 5, 7].includes(sIdx)) out.bold = true;
  if ([2, 3, 8].includes(sIdx)) out.currency = true;
  if ([4, 5, 9].includes(sIdx)) out.percent = true;
  if ([6, 7, 8, 9].includes(sIdx)) out.bg = "#fef3c7";
  return Object.keys(out).length ? out : null;
}

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="$#,##0.00"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><color rgb="FF1B2A4A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1B2A4A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>
    <xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="164" fontId="0" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>
    <xf numFmtId="165" fontId="0" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
}

function buildSheetXml(cells, formats, evalFn) {
  const byRow = new Map();
  const colWidths = new Map();
  let maxRow = 1, maxCol = 1;

  for (const [ref, raw] of Object.entries(cells || {})) {
    const val = String(raw ?? "").trim();
    if (!val) continue;
    const m = /^([A-Z]+)(\d+)$/i.exec(ref);
    if (!m) continue;
    const r = Number(m[2]);
    const colStr = m[1].toUpperCase();
    const colIdx = colToIndex(colStr);
    maxRow = Math.max(maxRow, r);
    maxCol = Math.max(maxCol, colIdx);
    if (!byRow.has(r)) byRow.set(r, []);
    byRow.get(r).push({ ref: `${colStr}${r}`, colIdx, raw: val });
  }

  const rowsXml = Array.from(byRow.keys())
    .sort((a, b) => a - b)
    .map((r) => {
      const cols = byRow.get(r).sort((a, b) => a.colIdx - b.colIdx);
      const cellsXml = cols
        .map(({ ref, colIdx, raw }) => {
          const sIdx = styleIndexForFormat(formats?.[ref]);
          const sAttr = sIdx > 0 ? ` s="${sIdx}"` : "";
          if (raw.startsWith("=")) {
            const evaluated = evalFn ? evalFn(ref, raw) : "";
            const strEval = String(evaluated ?? "");
            colWidths.set(colIdx, Math.max(colWidths.get(colIdx) || 12, Math.min(36, strEval.length + 4)));
            const num = Number(strEval);
            if (strEval !== "" && Number.isFinite(num)) {
              return `<c r="${ref}"${sAttr}><f>${xmlEsc(raw.slice(1))}</f><v>${num}</v></c>`;
            }
            if (strEval !== "") {
              return `<c r="${ref}"${sAttr} t="str"><f>${xmlEsc(raw.slice(1))}</f><v>${xmlEsc(strEval)}</v></c>`;
            }
            return `<c r="${ref}"${sAttr}><f>${xmlEsc(raw.slice(1))}</f></c>`;
          }
          colWidths.set(colIdx, Math.max(colWidths.get(colIdx) || 12, Math.min(36, raw.length + 4)));
          const num = Number(raw);
          if (raw !== "" && Number.isFinite(num)) {
            return `<c r="${ref}"${sAttr}><v>${num}</v></c>`;
          }
          return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(raw)}</t></is></c>`;
        })
        .join("");
      return `<row r="${r}">${cellsXml}</row>`;
    })
    .join("");

  const colsXml = colWidths.size > 0
    ? `<cols>${Array.from(colWidths.entries()).sort((a, b) => a[0] - b[0]).map(([idx, w]) => `<col min="${idx}" max="${idx}" width="${w}" customWidth="1"/>`).join("")}</cols>`
    : "";

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:${indexToCol(maxCol)}${maxRow}"/>
  ${colsXml}
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
}

/**
 * Exports single-sheet ({ A1: ... }) OR multi-sheet ([{ name: "Sheet1", cells: {...}, formats: {...} }, ...])
 * into a standards-compliant .xlsx ZIP+XML workbook with xl/styles.xml, auto-widths, and cached formula values!
 */
export function exportXlsx(sheetsOrCells, evalFn = null) {
  const sheets = Array.isArray(sheetsOrCells)
    ? sheetsOrCells
    : [{ name: "Sheet1", cells: sheetsOrCells || {}, formats: {} }];

  const files = [];
  const overrides = [];
  const wbRels = [];
  const sheetTags = [];

  sheets.forEach((sh, idx) => {
    const n = idx + 1;
    const safeName = sanitizeSheetName(sh.name, `Sheet${n}`);
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    wbRels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/>`);
    sheetTags.push(`<sheet name="${xmlEsc(safeName)}" sheetId="${n}" r:id="rId${n}"/>`);
    files.push({
      name: `xl/worksheets/sheet${n}.xml`,
      data: buildSheetXml(sh.cells, sh.formats, evalFn ? (ref, f) => evalFn(ref, f, sh.cells) : null)
    });
  });

  const styleRelId = `rId${sheets.length + 1}`;
  wbRels.push(`<Relationship Id="${styleRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`);
  overrides.push(`<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`);

  files.push({ name: "xl/styles.xml", data: buildStylesXml() });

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
  const formats = {};
  const cMatches = sheetXml.match(/<c\s+[^>]*>[\s\S]*?<\/c>/g) || [];
  for (const cXml of cMatches) {
    const refM = /r="([A-Z]+\d+)"/i.exec(cXml);
    if (!refM) continue;
    const ref = refM[1].toUpperCase();
    const sM = /\bs="(\d+)"/.exec(cXml);
    if (sM) {
      const fmt = formatFromStyleIndex(Number(sM[1]));
      if (fmt) formats[ref] = fmt;
    }
    const fM = /<f[^>]*>([\s\S]*?)<\/f>/.exec(cXml);
    if (fM) { cells[ref] = `=${xmlUnesc(fM[1])}`; continue; }
    const typeM = /t="([^"]+)"/.exec(cXml);
    const t = typeM ? typeM[1] : "";
    if (t === "inlineStr") {
      const tMatches = cXml.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || [];
      if (tMatches.length) cells[ref] = tMatches.map((x) => xmlUnesc(x.replace(/<[^>]+>/g, ""))).join("");
    } else if (t === "s") {
      const vM = /<v>(\d+)<\/v>/.exec(cXml);
      if (vM && shared[Number(vM[1])] !== undefined) cells[ref] = shared[Number(vM[1])];
    } else {
      const vM = /<v>([\s\S]*?)<\/v>/.exec(cXml);
      if (vM) cells[ref] = xmlUnesc(vM[1]);
    }
  }
  return { cells, formats };
}

/**
 * Imports all sheets from an open-standard .xlsx workbook!
 * Returns Array<{ name: string, cells: Record<string, string>, formats: Record<string, object> }>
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
  return sheetPaths.map((p, idx) => {
    const parsed = parseSheetXml(files.get(p), shared);
    return {
      name: sheetNames[idx] || `Sheet${idx + 1}`,
      cells: parsed.cells,
      formats: parsed.formats
    };
  });
}

export async function importXlsx(arrayBuffer) {
  const sheets = await importXlsxWorkbook(arrayBuffer);
  return sheets[0].cells;
}
