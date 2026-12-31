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

function hex6(raw, fallback) {
  if (!raw || raw === "transparent") return fallback;
  const s = String(raw).trim();
  const m6 = /^#([0-9a-f]{6})$/i.exec(s);
  if (m6) return m6[1].toUpperCase();
  const m3 = /^#([0-9a-f]{3})$/i.exec(s);
  if (m3) return m3[1].split("").map((c) => c + c).join("").toUpperCase();
  return fallback;
}

const DECK_THEME_BG = {
  cream: { bg: "FFFDF7", ink: "1B2A4A" },
  midnight: { bg: "0F172A", ink: "F8FAFC" },
  emerald: { bg: "ECFDF5", ink: "064E3B" },
  plum: { bg: "FAF5FF", ink: "3B0764" }
};

function buildThemeXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Pixel Office">
  <a:themeElements>
    <a:clrScheme name="Pixel Office">
      <a:dk1><a:srgbClr val="1B2A4A"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFDF7"/></a:lt1>
      <a:dk2><a:srgbClr val="334155"/></a:dk2>
      <a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="0D9488"/></a:accent2>
      <a:accent3><a:srgbClr val="F59E0B"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="DC2626"/></a:accent5>
      <a:accent6><a:srgbClr val="059669"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Pixel Office">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Pixel Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}

function buildSlideMasterXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFDF7"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;
}

function buildSlideLayoutXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;
}

/**
 * Exports a deck of slides ({ items: [{ text, x, y, w, h, kind, bg, color }] })
 * into a standards-compliant .pptx ZIP+XML presentation with SlideMaster, SlideLayout,
 * Theme, slide backgrounds, colored rounded cards, and centered typography!
 */
export function exportPptx(slides, themeKey = "cream") {
  const safeSlides = slides && slides.length ? slides : [{ items: [{ text: "My Presentation", x: 10, y: 20, w: 80, h: 20, kind: "title", bg: "#fef3c7" }] }];
  const deckTheme = DECK_THEME_BG[themeKey] || DECK_THEME_BG.cream;
  const EMU_W = 9144000; // 10 in (16:9 widescreen)
  const EMU_H = 5143500; // 5.625 in

  const files = [];
  const slideOverrides = [];
  const presRels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`
  ];
  const sldIdLst = [];

  safeSlides.forEach((slide, idx) => {
    const n = idx + 1;
    const rId = `rId${n + 1}`;
    slideOverrides.push(`<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);
    presRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`);
    sldIdLst.push(`<p:sldId id="${255 + n}" r:id="${rId}"/>`);

    const shapesXml = (slide.items || [])
      .map((it, sIdx) => {
        const textVal = String(it.text || it.label || (it.img ? "★ Hero Sprite" : "")).trim();
        if (!textVal) return "";
        const x = Math.round(((it.x ?? 10) / 100) * EMU_W);
        const y = Math.round(((it.y ?? 15) / 100) * EMU_H);
        const cx = Math.round(((it.w ?? 35) / 100) * EMU_W);
        const cy = Math.round(((it.h ?? 18) / 100) * EMU_H);
        const fontSz = it.kind === "title" ? 2800 : it.kind === "star" ? 2200 : 1600;
        const fillHex = hex6(it.bg, null);
        const inkHex = hex6(it.color, deckTheme.ink);
        const fillXml = fillHex ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="1B2A4A"/></a:solidFill></a:ln>` : `<a:noFill/>`;
        const lines = textVal.split(/\r?\n/);
        const paras = lines
          .map(
            (ln) => `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${fontSz}" b="1"><a:solidFill><a:srgbClr val="${inkHex}"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>${xmlEsc(ln)}</a:t></a:r></a:p>`
          )
          .join("");
        return `<p:sp>
          <p:nvSpPr><p:cNvPr id="${sIdx + 2}" name="Item ${sIdx + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>${fillXml}</p:spPr>
          <p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/>${paras}</p:txBody>
        </p:sp>`;
      })
      .filter(Boolean)
      .join("");

    files.push({
      name: `ppt/slides/slide${n}.xml`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${deckTheme.bg}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${shapesXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`
    });

    files.push({
      name: `ppt/slides/_rels/slide${n}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`
    });
  });

  files.push({ name: "ppt/theme/theme1.xml", data: buildThemeXml() });
  files.push({ name: "ppt/slideMasters/slideMaster1.xml", data: buildSlideMasterXml() });
  files.push({
    name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`
  });
  files.push({ name: "ppt/slideLayouts/slideLayout1.xml", data: buildSlideLayoutXml() });
  files.push({
    name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`
  });

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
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
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst.join("")}</p:sldIdLst>
  <p:sldSz cx="${EMU_W}" cy="${EMU_H}"/>
  <p:notesSz cx="${EMU_H}" cy="${EMU_W}"/>
</p:presentation>`
  });

  return createZip(files);
}

/**
 * Imports an open-standard .pptx file into Pixel Slides, preserving shape positions,
 * sizes, fill colors, text colors, and multi-line paragraphs!
 */
export async function importPptx(arrayBuffer) {
  const files = await readZip(arrayBuffer);
  const presXml = files.get("ppt/presentation.xml") || "";
  const szM = /<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i.exec(presXml);
  const emuW = szM ? Number(szM[1]) : 9144000;
  const emuH = szM ? Number(szM[2]) : 5143500;

  const slideNames = Array.from(files.keys())
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0]));
  if (slideNames.length === 0) throw new Error("Not a valid .pptx file (no slides found)");

  return slideNames.map((name, idx) => {
    const xml = files.get(name);
    const spMatches = xml.match(/<p:sp[\s>][\s\S]*?<\/p:sp>/g) || [];
    const items = [];
    spMatches.forEach((sp, i) => {
      const pMatches = sp.match(/<a:p[\s>][\s\S]*?<\/a:p>/g) || [];
      const lines = pMatches
        .map((p) => {
          const ts = p.match(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g) || [];
          return ts.map((t) => xmlUnesc(t.replace(/<[^>]+>/g, ""))).join("");
        })
        .filter((ln) => ln.trim() !== "");
      const text = lines.join("\n").trim();
      if (!text) return;

      const offM = /<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/i.exec(sp);
      const extM = /<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/i.exec(sp);
      const x = offM ? Math.max(0, Math.min(90, Math.round((Number(offM[1]) / emuW) * 100))) : 10;
      const y = offM ? Math.max(0, Math.min(85, Math.round((Number(offM[2]) / emuH) * 100))) : Math.min(72, 12 + i * 24);
      const w = extM ? Math.max(12, Math.min(96, Math.round((Number(extM[1]) / emuW) * 100))) : 80;
      const h = extM ? Math.max(10, Math.min(85, Math.round((Number(extM[2]) / emuH) * 100))) : 20;

      const spPrM = /<p:spPr[\s>][\s\S]*?<\/p:spPr>/i.exec(sp);
      const fillM = spPrM ? /<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-F]{6})"/i.exec(spPrM[0]) : null;
      const txBodyM = /<p:txBody[\s>][\s\S]*?<\/p:txBody>/i.exec(sp);
      const colorM = txBodyM ? /<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-F]{6})"/i.exec(txBodyM[0]) : null;

      items.push({
        id: `imp_${idx}_${i}`,
        kind: i === 0 ? "title" : "card",
        text,
        x,
        y,
        w,
        h,
        bg: fillM ? `#${fillM[1].toLowerCase()}` : i === 0 ? "#fef3c7" : "#ffffff",
        color: colorM ? `#${colorM[1].toLowerCase()}` : "#1b2a4a"
      });
    });
    return { id: `slide_imp_${idx + 1}`, theme: "cream", items };
  });
}
