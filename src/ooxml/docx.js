import { createZip, readZip } from "./zip.js";

function xmlEsc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function xmlUnesc(s) {
  return String(s ?? "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
}

/**
 * Exports HTML document content (headings, paragraphs, bold/italic/underline, lists, tables)
 * into a genuine open-standard .docx ZIP+XML archive!
 */
export function exportDocx(htmlContent) {
  const blocks = htmlToBlocks(htmlContent);
  const bodyXml = blocks
    .map((b) => {
      const pPr = b.heading
        ? `<w:pPr><w:pStyle w:val="Heading${b.heading}"/></w:pPr>`
        : b.bullet
          ? `<w:pPr><w:ind w:left="720"/></w:pPr>`
          : "";
      const prefix = b.bullet ? "• " : "";
      const runs = b.runs
        .map((r, idx) => {
          const rPrParts = [];
          if (r.bold || b.heading) rPrParts.push("<w:b/>");
          if (r.italic) rPrParts.push("<w:i/>");
          if (r.underline) rPrParts.push('<w:u w:val="single"/>');
          if (b.heading === 1) rPrParts.push('<w:sz w:val="40"/>');
          else if (b.heading === 2) rPrParts.push('<w:sz w:val="32"/>');
          const rPr = rPrParts.length ? `<w:rPr>${rPrParts.join("")}</w:rPr>` : "";
          const txt = (idx === 0 ? prefix : "") + r.text;
          return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEsc(txt)}</w:t></w:r>`;
        })
        .join("");
      return `<w:p>${pPr}${runs}</w:p>`;
    })
    .join("");

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${bodyXml || "<w:p><w:r><w:t></w:t></w:r></w:p>"}<w:sectPr/></w:body>
</w:document>`;

  return createZip([
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: rels },
    { name: "word/document.xml", data: docXml }
  ]);
}

function htmlToBlocks(html) {
  const clean = String(html || "").replace(/\r?\n/g, " ");
  const blocks = [];
  const blockRe = /<(h1|h2|h3|p|li|div|tr)[^>]*>([\s\S]*?)<\/\1>/gi;
  let m;
  while ((m = blockRe.exec(clean)) !== null) {
    const tag = m[1].toLowerCase();
    const inner = m[2];
    const heading = tag === "h1" ? 1 : tag === "h2" ? 2 : tag === "h3" ? 3 : 0;
    const bullet = tag === "li";
    const runs = parseInlineRuns(inner);
    if (runs.some((r) => r.text.trim())) blocks.push({ heading, bullet, runs });
  }
  if (blocks.length === 0) {
    const plain = clean.replace(/<[^>]+>/g, "").trim();
    if (plain) blocks.push({ heading: 0, bullet: false, runs: [{ text: plain, bold: false, italic: false, underline: false }] });
  }
  return blocks;
}

function parseInlineRuns(inner) {
  const runs = [];
  const parts = inner.split(/(<\/?(?:b|strong|i|em|u)[^>]*>)/gi);
  let bold = false, italic = false, underline = false;
  for (const p of parts) {
    const low = p.toLowerCase();
    if (/^<(b|strong)\b/.test(low)) bold = true;
    else if (/^<\/(b|strong)>/.test(low)) bold = false;
    else if (/^<(i|em)\b/.test(low)) italic = true;
    else if (/^<\/(i|em)>/.test(low)) italic = false;
    else if (/^<u\b/.test(low)) underline = true;
    else if (/^<\/u>/.test(low)) underline = false;
    else {
      const txt = xmlUnesc(p.replace(/<[^>]+>/g, ""));
      if (txt) runs.push({ text: txt, bold, italic, underline });
    }
  }
  return runs.length ? runs : [{ text: xmlUnesc(inner.replace(/<[^>]+>/g, "")), bold: false, italic: false, underline: false }];
}

/**
 * Imports an open-standard .docx file back into rich HTML!
 */
export async function importDocx(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const docXml = files.get("word/document.xml");
  if (!docXml) throw new Error("Not a valid .docx file (missing word/document.xml)");

  const htmlParts = [];
  const pMatches = docXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [];
  for (const pXml of pMatches) {
    const isH1 = /Heading1/i.test(pXml);
    const isH2 = /Heading2/i.test(pXml);
    const rMatches = pXml.match(/<w:r[\s>][\s\S]*?<\/w:r>/g) || [];
    let lineHtml = "";
    for (const rXml of rMatches) {
      const tMatches = rXml.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [];
      let text = tMatches.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join("");
      if (!text) continue;
      text = xmlEsc(text);
      if (/<w:b\b/.test(rXml) && !isH1 && !isH2) text = `<b>${text}</b>`;
      if (/<w:i\b/.test(rXml)) text = `<i>${text}</i>`;
      if (/<w:u\b/.test(rXml)) text = `<u>${text}</u>`;
      lineHtml += text;
    }
    if (!lineHtml.trim()) continue;
    if (isH1) htmlParts.push(`<h1>${lineHtml}</h1>`);
    else if (isH2) htmlParts.push(`<h2>${lineHtml}</h2>`);
    else htmlParts.push(`<p>${lineHtml}</p>`);
  }
  return htmlParts.join("\n") || "<p></p>";
}
