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
    .replace(/&nbsp;/gi, " ")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, "&");
}

function cssColorToHex(raw) {
  if (!raw) return null;
  const s = String(raw).trim().toLowerCase();
  const hex6 = /^#([0-9a-f]{6})$/.exec(s);
  if (hex6) return hex6[1].toUpperCase();
  const hex3 = /^#([0-9a-f]{3})$/.exec(s);
  if (hex3) return hex3[1].split("").map((c) => c + c).join("").toUpperCase();
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(s);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  }
  const named = {
    black: "000000", white: "FFFFFF", red: "DC2626", blue: "2563EB",
    green: "15803D", yellow: "FEF08A", orange: "EA580C", purple: "7C3AED", gray: "475569"
  };
  return named[s] || null;
}

function extractAttr(tagHtml, attrName) {
  const re = new RegExp(`\\b${attrName}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, "i");
  const m = re.exec(tagHtml || "");
  return m ? (m[1] ?? m[2] ?? m[3] ?? "") : "";
}

function extractStyleProp(styleStr, prop) {
  if (!styleStr) return "";
  const re = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, "i");
  const m = re.exec(styleStr);
  return m ? m[1].trim() : "";
}

function extractAlign(tagHtml) {
  const style = extractAttr(tagHtml, "style");
  const ta = (extractStyleProp(style, "text-align") || extractAttr(tagHtml, "align")).toLowerCase();
  if (ta === "center") return "center";
  if (ta === "right") return "right";
  if (ta === "justify") return "both";
  return "";
}

/**
 * Exports HTML document content (headings, paragraphs, bold/italic/underline, colors, highlights,
 * alignment, bulleted & numbered lists, styled callout boxes, and genuine OOXML tables)
 * into a standards-compliant .docx ZIP+XML archive with word/styles.xml and page margins.
 */
export function exportDocx(htmlContent, options = {}) {
  const fontMap = { sans: "Calibri", serif: "Georgia", mono: "Consolas" };
  const fontName = fontMap[options.font] || "Calibri";
  const sizePx = parseInt(String(options.size || "16"), 10) || 16;
  const baseHalfPts = Math.max(18, Math.min(48, Math.round(sizePx * 1.5))); // 16px -> 24 (12pt)
  const marginMap = { narrow: 720, normal: 1440, wide: 2160 };
  const mar = marginMap[options.margin] || 1440;
  const contentWidthDxa = 12240 - mar * 2; // US Letter (8.5in = 12240 dxa) minus left+right margins

  const blocks = htmlToBlocks(htmlContent);
  const bodyXml = blocks
    .map((b) => {
      if (b.kind === "table") return renderTableXml(b, contentWidthDxa, fontName, baseHalfPts);
      return renderParagraphXml(b, fontName, baseHalfPts);
    })
    .join("");

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}" w:cs="${fontName}"/>
        <w:color w:val="1B2A4A"/>
        <w:sz w:val="${baseHalfPts}"/>
        <w:szCs w:val="${baseHalfPts}"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="160" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1B2A4A"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1E3A8A"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="0F766E"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
  </w:style>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="1B2A4A"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="1B2A4A"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="1B2A4A"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="1B2A4A"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
</w:styles>`;

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${bodyXml || "<w:p><w:r><w:t></w:t></w:r></w:p>"}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="${mar}" w:right="${mar}" w:bottom="${mar}" w:left="${mar}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body>
</w:document>`;

  return createZip([
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: rootRels },
    { name: "word/_rels/document.xml.rels", data: docRels },
    { name: "word/styles.xml", data: stylesXml },
    { name: "word/document.xml", data: docXml }
  ]);
}

function renderRunsXml(runs, { heading = 0, fontName = "Calibri", baseHalfPts = 24, prefix = "", forceBold = false } = {}) {
  const out = [];
  if (prefix) {
    out.push(`<w:r><w:rPr><w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}"/><w:b/><w:sz w:val="${baseHalfPts}"/><w:szCs w:val="${baseHalfPts}"/></w:rPr><w:t xml:space="preserve">${xmlEsc(prefix)}</w:t></w:r>`);
  }
  for (const r of runs) {
    if (r.br) {
      out.push("<w:r><w:br/></w:r>");
      continue;
    }
    if (!r.text) continue;
    const rPr = [`<w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}" w:cs="${fontName}"/>`];
    if (r.bold || heading || forceBold) rPr.push("<w:b/>");
    if (r.italic) rPr.push("<w:i/>");
    if (r.underline) rPr.push('<w:u w:val="single"/>');
    if (r.color) rPr.push(`<w:color w:val="${r.color}"/>`);
    if (r.bg) rPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${r.bg}"/>`);
    const sz = heading === 1 ? 40 : heading === 2 ? 32 : heading === 3 ? 26 : baseHalfPts;
    rPr.push(`<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`);
    out.push(`<w:r><w:rPr>${rPr.join("")}</w:rPr><w:t xml:space="preserve">${xmlEsc(r.text)}</w:t></w:r>`);
  }
  return out.join("");
}

function renderParagraphXml(b, fontName, baseHalfPts) {
  const pPr = [];
  if (b.heading) pPr.push(`<w:pStyle w:val="Heading${b.heading}"/>`);
  if (b.callout) {
    const fill = b.calloutBg || "EFF6FF";
    const borderCol = b.calloutBorder || "2563EB";
    pPr.push(`<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="${borderCol}"/><w:left w:val="single" w:sz="18" w:space="10" w:color="${borderCol}"/><w:bottom w:val="single" w:sz="6" w:space="6" w:color="${borderCol}"/><w:right w:val="single" w:sz="6" w:space="6" w:color="${borderCol}"/></w:pBdr>`);
    pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`);
    pPr.push(`<w:spacing w:before="140" w:after="160" w:line="276" w:lineRule="auto"/>`);
    pPr.push(`<w:ind w:left="180" w:right="180"/>`);
  } else if (b.listType) {
    pPr.push(`<w:ind w:left="720" w:hanging="360"/>`);
    pPr.push(`<w:spacing w:after="80" w:line="276" w:lineRule="auto"/>`);
  } else if (b.heading) {
    pPr.push(`<w:spacing w:before="${b.heading === 1 ? 240 : 180}" w:after="100"/>`);
  } else {
    pPr.push(`<w:spacing w:after="140" w:line="276" w:lineRule="auto"/>`);
  }
  if (b.align) pPr.push(`<w:jc w:val="${b.align}"/>`);

  const prefix = b.listType === "ul" ? "•  " : b.listType === "ol" ? `${b.listIndex}.  ` : "";
  const runsXml = renderRunsXml(b.runs, { heading: b.heading, fontName, baseHalfPts, prefix });
  return `<w:p>${pPr.length ? `<w:pPr>${pPr.join("")}</w:pPr>` : ""}${runsXml}</w:p>`;
}

function renderTableXml(tbl, contentWidthDxa, fontName, baseHalfPts) {
  const maxCols = Math.max(1, ...tbl.rows.map((r) => r.length));
  const colW = Math.floor(contentWidthDxa / maxCols);
  const gridCols = Array.from({ length: maxCols }, () => `<w:gridCol w:w="${colW}"/>`).join("");
  const trXml = tbl.rows
    .map((cells) => {
      const isHeaderRow = cells.length > 0 && cells.every((c) => c.isHeader);
      const tcXml = Array.from({ length: maxCols }, (_, idx) => {
        const cell = cells[idx] || { isHeader: false, runs: [], align: "" };
        const fill = cell.isHeader ? "FFF3C4" : null;
        const tcPr = [
          `<w:tcW w:w="${colW}" w:type="dxa"/>`,
          fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : "",
          `<w:vAlign w:val="center"/>`
        ].join("");
        const align = cell.align || (cell.isHeader ? "center" : "");
        const pPr = `<w:pPr><w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/>${align ? `<w:jc w:val="${align}"/>` : ""}</w:pPr>`;
        const runs = renderRunsXml(cell.runs, { fontName, baseHalfPts, forceBold: cell.isHeader });
        return `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p>${pPr}${runs}</w:p></w:tc>`;
      }).join("");
      return `<w:tr>${isHeaderRow ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${tcXml}</w:tr>`;
    })
    .join("");

  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${contentWidthDxa}" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="1B2A4A"/><w:left w:val="single" w:sz="8" w:space="0" w:color="1B2A4A"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="1B2A4A"/><w:right w:val="single" w:sz="8" w:space="0" w:color="1B2A4A"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/></w:tblBorders><w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:left w:w="130" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="130" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${gridCols}</w:tblGrid>${trXml}</w:tbl><w:p><w:pPr><w:spacing w:after="100"/></w:pPr></w:p>`;
}

function parseTableHtml(tableInner) {
  const rows = [];
  const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
  let trM;
  while ((trM = trRe.exec(tableInner)) !== null) {
    const cells = [];
    const cellRe = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
    let cM;
    while ((cM = cellRe.exec(trM[1])) !== null) {
      cells.push({
        isHeader: cM[1].toLowerCase() === "th",
        align: extractAlign(cM[2]),
        runs: parseInlineRuns(cM[3])
      });
    }
    if (cells.length > 0) rows.push(cells);
  }
  return rows;
}

function htmlToBlocks(html) {
  const clean = String(html || "").replace(/\r?\n/g, " ");
  const blocks = [];
  const topRe = /<(table|ul|ol|h1|h2|h3|p|div)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
  let m;
  while ((m = topRe.exec(clean)) !== null) {
    const tag = m[1].toLowerCase();
    const attrs = m[2] || "";
    const inner = m[3] || "";

    if (tag === "table") {
      const rows = parseTableHtml(inner);
      if (rows.length > 0) blocks.push({ kind: "table", rows });
      continue;
    }
    if (tag === "ul" || tag === "ol") {
      const liRe = /<li\b([^>]*)>([\s\S]*?)<\/li>/gi;
      let liM, idx = 1;
      while ((liM = liRe.exec(inner)) !== null) {
        const runs = parseInlineRuns(liM[2]);
        if (runs.some((r) => r.text?.trim())) {
          blocks.push({ kind: "p", heading: 0, listType: tag, listIndex: idx++, align: extractAlign(liM[1]), runs });
        }
      }
      continue;
    }
    // Skip wrapper <div> that contains another block element like <table>/<ul>/<p>
    if (tag === "div" && /<(table|ul|ol|h1|h2|h3|p)\b/i.test(inner)) {
      blocks.push(...htmlToBlocks(inner));
      continue;
    }
    const heading = tag === "h1" ? 1 : tag === "h2" ? 2 : tag === "h3" ? 3 : 0;
    const isCallout = tag === "div" && /writer-stencil|data-stencil/i.test(attrs);
    const style = extractAttr(attrs, "style");
    const calloutBg = cssColorToHex(extractStyleProp(style, "background") || extractStyleProp(style, "background-color"));
    const calloutBorder = cssColorToHex(extractStyleProp(style, "border-color"));
    const runs = parseInlineRuns(inner);
    if (runs.some((r) => r.text?.trim())) {
      blocks.push({
        kind: "p",
        heading,
        listType: null,
        align: extractAlign(attrs),
        callout: isCallout,
        calloutBg,
        calloutBorder,
        runs
      });
    }
  }

  if (blocks.length === 0) {
    const plain = xmlUnesc(clean.replace(/<[^>]+>/g, "")).trim();
    if (plain) blocks.push({ kind: "p", heading: 0, listType: null, align: "", runs: [{ text: plain }] });
  }
  return blocks;
}

function parseInlineRuns(inner) {
  const runs = [];
  const tokens = String(inner || "").split(/(<\/?[a-z0-9]+(?:\s[^>]*)?>)/gi);
  const stack = [{ bold: false, italic: false, underline: false, color: null, bg: null }];

  for (const tok of tokens) {
    if (!tok) continue;
    if (/^<br\s*\/?>$/i.test(tok)) {
      runs.push({ br: true });
      continue;
    }
    if (tok.startsWith("</")) {
      if (stack.length > 1) stack.pop();
      continue;
    }
    if (tok.startsWith("<")) {
      if (tok.endsWith("/>") || /^<(img|hr|input)\b/i.test(tok)) continue;
      const tagM = /^<([a-z0-9]+)/i.exec(tok);
      const tag = tagM ? tagM[1].toLowerCase() : "";
      const prev = stack[stack.length - 1];
      const next = { ...prev };
      if (tag === "b" || tag === "strong") next.bold = true;
      if (tag === "i" || tag === "em") next.italic = true;
      if (tag === "u") next.underline = true;
      const style = extractAttr(tok, "style");
      const fg = cssColorToHex(extractStyleProp(style, "color") || (tag === "font" ? extractAttr(tok, "color") : ""));
      const bg = cssColorToHex(extractStyleProp(style, "background-color") || extractStyleProp(style, "background"));
      if (fg) next.color = fg;
      if (bg) next.bg = bg;
      if (/font-weight\s*:\s*(bold|[6-9]00)/i.test(style)) next.bold = true;
      if (/font-style\s*:\s*italic/i.test(style)) next.italic = true;
      if (/text-decoration[^;]*underline/i.test(style)) next.underline = true;
      stack.push(next);
      continue;
    }
    const text = xmlUnesc(tok);
    if (text) {
      const cur = stack[stack.length - 1];
      runs.push({ text, bold: cur.bold, italic: cur.italic, underline: cur.underline, color: cur.color, bg: cur.bg });
    }
  }
  return runs;
}

function parseWordParagraphXml(pXml) {
  const isH1 = /Heading1/i.test(pXml);
  const isH2 = /Heading2/i.test(pXml);
  const isH3 = /Heading3/i.test(pXml);
  const jcM = /<w:jc\s+w:val="(center|right|both)"/i.exec(pXml);
  const alignAttr = jcM ? ` style="text-align:${jcM[1] === "both" ? "justify" : jcM[1]};"` : "";

  const rMatches = pXml.match(/<w:r[\s>][\s\S]*?<\/w:r>/g) || [];
  let lineHtml = "";
  for (const rXml of rMatches) {
    if (/<w:br\b/.test(rXml)) { lineHtml += "<br/>"; continue; }
    const tMatches = rXml.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [];
    let text = tMatches.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join("");
    if (!text) continue;
    text = xmlEsc(text);
    const colM = /<w:color\s+w:val="([0-9A-F]{6})"/i.exec(rXml);
    const bgM = /<w:shd[^>]+w:fill="([0-9A-F]{6})"/i.exec(rXml);
    if (/<w:b\b/.test(rXml) && !isH1 && !isH2 && !isH3) text = `<b>${text}</b>`;
    if (/<w:i\b/.test(rXml)) text = `<i>${text}</i>`;
    if (/<w:u\b/.test(rXml)) text = `<u>${text}</u>`;
    if (colM && colM[1].toUpperCase() !== "1B2A4A") text = `<span style="color:#${colM[1]}">${text}</span>`;
    if (bgM) text = `<span style="background-color:#${bgM[1]}">${text}</span>`;
    lineHtml += text;
  }
  return { isH1, isH2, isH3, alignAttr, lineHtml };
}

/**
 * Imports an open-standard .docx file (including headings, paragraphs, inline formatting,
 * lists, and tables) back into rich HTML!
 */
export async function importDocx(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const docXml = files.get("word/document.xml");
  if (!docXml) throw new Error("Not a valid .docx file (missing word/document.xml)");

  const bodyM = /<w:body[^>]*>([\s\S]*?)<\/w:body>/i.exec(docXml);
  const body = bodyM ? bodyM[1] : docXml;

  // Walk top-level <w:tbl> and <w:p> in document order (avoiding double-parsing <w:p> inside <w:tbl>)
  const htmlParts = [];
  let pos = 0;
  while (pos < body.length) {
    const nextTbl = body.indexOf("<w:tbl", pos);
    const nextP = body.indexOf("<w:p", pos);
    if (nextTbl === -1 && nextP === -1) break;

    if (nextTbl !== -1 && (nextP === -1 || nextTbl < nextP)) {
      const endTbl = body.indexOf("</w:tbl>", nextTbl);
      if (endTbl === -1) break;
      const tblXml = body.slice(nextTbl, endTbl + 8);
      pos = endTbl + 8;

      const trMatches = tblXml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g) || [];
      const rowsHtml = trMatches.map((trXml, rIdx) => {
        const isHdr = /<w:tblHeader\b/.test(trXml) || (rIdx === 0 && /w:fill="FFF3C4"/i.test(trXml));
        const tcMatches = trXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) || [];
        const cellsHtml = tcMatches.map((tcXml) => {
          const ps = tcXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [];
          const cellText = ps.map((p) => parseWordParagraphXml(p).lineHtml).filter(Boolean).join("<br/>");
          return isHdr ? `<th>${cellText}</th>` : `<td>${cellText}</td>`;
        }).join("");
        return `<tr>${cellsHtml}</tr>`;
      }).join("");
      if (rowsHtml) htmlParts.push(`<table>${rowsHtml}</table>`);
    } else {
      // Ensure it's <w:p> or <w:p ...>, not <w:pPr>
      const chAfter = body[nextP + 4];
      if (chAfter !== ">" && chAfter !== " ") {
        pos = nextP + 4;
        continue;
      }
      const endP = body.indexOf("</w:p>", nextP);
      if (endP === -1) break;
      const pXml = body.slice(nextP, endP + 6);
      pos = endP + 6;

      const { isH1, isH2, isH3, alignAttr, lineHtml } = parseWordParagraphXml(pXml);
      if (!lineHtml.trim()) continue;
      if (isH1) htmlParts.push(`<h1${alignAttr}>${lineHtml}</h1>`);
      else if (isH2) htmlParts.push(`<h2${alignAttr}>${lineHtml}</h2>`);
      else if (isH3) htmlParts.push(`<h3${alignAttr}>${lineHtml}</h3>`);
      else htmlParts.push(`<p${alignAttr}>${lineHtml}</p>`);
    }
  }
  return htmlParts.join("\n") || "<p></p>";
}
