import { createZip, readZip } from "./zip.js";

function xmlEsc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function xmlUnesc(s) {
  return String(s ?? "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
}

/**
 * Exports a deck of slides ({ items: [{ text, x, y, w, h, kind }] }) into an open-standard .pptx file!
 */
export function exportPptx(slides) {
  const safeSlides = slides && slides.length ? slides : [{ items: [{ text: "My Presentation", x: 10, y: 20, w: 80, h: 20 }] }];
  const EMU_W = 9144000; // 10 in (16:9 widescreen)
  const EMU_H = 5143500; // 5.625 in

  const files = [];
  const slideOverrides = [];
  const presRels = [];
  const sldIdLst = [];

  safeSlides.forEach((slide, idx) => {
    const n = idx + 1;
    slideOverrides.push(`<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);
    presRels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`);
    sldIdLst.push(`<p:sldId id="${255 + n}" r:id="rId${n}"/>`);

    const shapesXml = (slide.items || [])
      .map((it, sIdx) => {
        const x = Math.round(((it.x ?? 10) / 100) * EMU_W);
        const y = Math.round(((it.y ?? 15) / 100) * EMU_H);
        const cx = Math.round(((it.w ?? 35) / 100) * EMU_W);
        const cy = Math.round(((it.h ?? 18) / 100) * EMU_H);
        const fontSz = it.kind === "title" ? 3200 : 1800;
        const lines = String(it.text || it.label || "").split(/\r?\n/);
        const paras = lines.map((ln) => `<a:p><a:r><a:rPr lang="en-US" sz="${fontSz}"/><a:t>${xmlEsc(ln)}</a:t></a:r></a:p>`).join("");
        return `<p:sp>
          <p:nvSpPr><p:cNvPr id="${sIdx + 2}" name="Item ${sIdx + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
          <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras}</p:txBody>
        </p:sp>`;
      })
      .join("");

    files.push({
      name: `ppt/slides/slide${n}.xml`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${shapesXml}
  </p:spTree></p:cSld>
</p:sld>`
    });
  });

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  ${slideOverrides.join("\n  ")}
</Types>`
  });

  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  });

  files.push({
    name: "ppt/_rels/presentation.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join("\n  ")}
</Relationships>`
  });

  files.push({
    name: "ppt/presentation.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>${sldIdLst.join("")}</p:sldIdLst>
  <p:sldSz cx="${EMU_W}" cy="${EMU_H}"/>
</p:presentation>`
  });

  return createZip(files);
}

/**
 * Imports an open-standard .pptx file into Pixel Slides!
 */
export async function importPptx(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const slideNames = Array.from(files.keys())
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0]));
  if (slideNames.length === 0) throw new Error("Not a valid .pptx file (no slides found)");

  return slideNames.map((name, idx) => {
    const xml = files.get(name);
    const spMatches = xml.match(/<p:sp[\s>][\s\S]*?<\/p:sp>/g) || [];
    const items = [];
    spMatches.forEach((sp, i) => {
      const ts = sp.match(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g) || [];
      const text = ts.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join(" ").trim();
      if (!text) return;
      items.push({
        id: `imp_${idx}_${i}`,
        kind: i === 0 ? "title" : "card",
        text,
        x: 10,
        y: Math.min(72, 12 + i * 24),
        w: 80,
        h: 20,
        bg: i === 0 ? "#fef3c7" : "#ffffff"
      });
    });
    return { id: `slide_imp_${idx + 1}`, theme: "cream", items };
  });
}
